/**
 * 한입배달 · Google Apps Script 백엔드 (v1.1)
 * ------------------------------------------------------------
 * 배달기사·배차용 앱의 백엔드입니다. 구글 시트에 Orders / Drivers 시트를
 * 자동으로 만들고, 웹앱(JSON / JSONP) API로 배달 건을 읽고 씁니다.
 * 금액은 모두 미국 달러(USD) 숫자로 저장됩니다.
 *
 * [배포]  배포 → 새 배포 → 유형: 웹 앱
 *         실행 계정: 나 / 액세스 권한: 모든 사용자  ← 반드시 "모든 사용자"
 *         → 배포 후 나오는 https://script.google.com/macros/s/.../exec 주소를
 *           index.html 설정(⚙)에 붙여넣습니다.
 *
 * [API]
 *   GET  ?action=ping                서버 상태
 *   GET  ?action=list                주문·기사 전체 목록
 *   GET  ?action=create&payload={}   주문 생성
 *   GET  ?action=update&id=..&patch={}  주문 수정(상태·기사·메모)
 *   GET  ?action=driver.add&name=..  기사 추가
 *   GET  ?action=driver.remove&name=.. 기사 삭제
 *   * callback=함수명 을 붙이면 JSONP로 응답 (브라우저 앱이 사용)
 *   POST 본문 JSON {action, payload, id, patch, name} 로도 동일하게 동작
 */

var VERSION = '1.1.0';

var SHEET_ORDERS  = 'Orders';
var SHEET_DRIVERS = 'Drivers';

var ORDER_HEADERS = [
  'id', 'createdAt', 'updatedAt', 'type', 'customerName', 'phone', 'address',
  'items', 'requests', 'payment', 'subtotal', 'deliveryFee', 'total',
  'status', 'driver', 'memo',
  /* v1.1 추가: 기존 시트에는 아래 3칸만 자동으로 덧붙습니다 */
  'pickedupAt', 'deliveredAt', 'bundleId'
];
var DRIVER_HEADERS = ['name', 'addedAt'];

/* 스프레드시트에 연결되지 않은 독립 스크립트라면 시트 ID를 여기에 넣으세요.
   (시트 → 확장 프로그램 → Apps Script 로 열었다면 비워 두면 됩니다.) */
var SPREADSHEET_ID = '';

/* 앱(HTML)까지 같은 주소에서 서빙하려면: 이 프로젝트에 'app' 이라는 이름의
   HTML 파일을 추가하면 자동으로 그 파일을 첫 화면으로 보여 줍니다. (선택) */
var APP_HTML_FILE = 'app';

var VALID_STATUS = ['received', 'assigned', 'pickedup', 'delivered', 'canceled'];
var VALID_PAYMENT = ['cash', 'zelle', 'card'];

/* ============================================================
 *  진입점
 * ============================================================ */
function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  var action = p.action || '';
  var callback = p.callback || '';

  try {
    if (!action) {
      if (callback) return jsonOut_({ ok: false, error: 'action 파라미터가 필요합니다' }, callback);
      return serveApp_();
    }
    switch (action) {
      case 'ping':
        var orders0 = readOrders_();
        var drivers0 = readDrivers_();
        return jsonOut_({
          ok: true, version: VERSION,
          orderCount: orders0.length, driverCount: drivers0.length,
          serverTime: new Date().toISOString()
        }, callback);

      case 'list':
        return jsonOut_(listAll_(), callback);

      case 'create':
        return jsonOut_(createOrder_(parsePayload_(p.payload, 'payload')), callback);

      case 'update':
        if (!p.id) throw new Error('id가 필요합니다');
        return jsonOut_(updateOrder_(p.id, parsePayload_(p.patch, 'patch')), callback);

      case 'driver.add':
        return jsonOut_(addDriver_(p.name), callback);

      case 'driver.remove':
        return jsonOut_(removeDriver_(p.name), callback);

      default:
        throw new Error('알 수 없는 action: ' + action);
    }
  } catch (err) {
    return jsonOut_({ ok: false, error: errText_(err) }, callback);
  }
}

function doPost(e) {
  var body = {};
  var p = (e && e.parameter) ? e.parameter : {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    body = {};
  }
  var action = body.action || p.action || '';
  try {
    switch (action) {
      case 'ping':
        return jsonOut_({ ok: true, version: VERSION, orderCount: readOrders_().length, driverCount: readDrivers_().length, serverTime: new Date().toISOString() }, '');
      case 'list':
        return jsonOut_(listAll_(), '');
      case 'create':
        return jsonOut_(createOrder_(body.payload || body.order || {}), '');
      case 'update':
        return jsonOut_(updateOrder_(body.id || p.id, body.patch || {}), '');
      case 'driver.add':
        return jsonOut_(addDriver_(body.name || p.name), '');
      case 'driver.remove':
        return jsonOut_(removeDriver_(body.name || p.name), '');
      default:
        throw new Error('알 수 없는 action: ' + (action || '(없음)'));
    }
  } catch (err) {
    return jsonOut_({ ok: false, error: errText_(err) }, '');
  }
}

/* ============================================================
 *  응답
 * ============================================================ */
function jsonOut_(obj, callback) {
  var json = JSON.stringify(obj);
  if (callback) {
    // JSONP: 브라우저의 CORS 제약을 피하려고 script 태그 방식으로 응답
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function serveApp_() {
  try {
    return HtmlService.createHtmlOutputFromFile(APP_HTML_FILE)
      .setTitle('한입배달')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return ContentService
      .createTextOutput(statusHtml_())
      .setMimeType(ContentService.MimeType.HTML);
  }
}

function statusHtml_() {
  var counts = { orders: 0, drivers: 0, error: '' };
  try {
    counts.orders = readOrders_().length;
    counts.drivers = readDrivers_().length;
  } catch (err) {
    counts.error = errText_(err);
  }
  var html = '<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">' +
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<title>한입배달 서버</title><style>' +
    'body{font-family:-apple-system,"Apple SD Gothic Neo","Malgun Gothic",sans-serif;background:#F4F5F7;margin:0;padding:32px 20px;color:#111827;line-height:1.6}' +
    '.card{max-width:440px;margin:0 auto;background:#fff;border:1px solid #E7E9EE;border-radius:18px;padding:22px;box-shadow:0 8px 24px rgba(16,24,40,.06)}' +
    'h1{font-size:19px;margin:0 0 6px}.ok{color:#0E9F6E;font-weight:800}.err{color:#DC2626;font-weight:800}' +
    'code{background:#F3F4F6;padding:2px 6px;border-radius:6px;font-size:13px;word-break:break-all}' +
    '.k{color:#6B7280;font-size:13px;margin-top:14px}table{width:100%;font-size:14px;border-collapse:collapse;margin-top:6px}td{padding:5px 0;border-bottom:1px solid #F2F3F6}' +
    '.r{text-align:right;font-weight:800}</style></head><body><div class="card">' +
    '<h1>🛵 한입배달 서버 v' + VERSION + '</h1>';
  if (counts.error) {
    html += '<p class="err">시트에 연결하지 못했습니다</p><p style="font-size:13px;color:#6B7280">' + clean_(counts.error) + '</p>';
  } else {
    html += '<p class="ok">정상 작동 중입니다</p>' +
      '<table><tr><td>주문</td><td class="r">' + counts.orders + '건</td></tr>' +
      '<tr><td>기사</td><td class="r">' + counts.drivers + '명</td></tr></table>';
  }
  html += '<div class="k">이 주소를 앱 설정(⚙)에 붙여넣으면 연결됩니다.<br><code>' +
    '?action=list</code> 로 데이터를 확인할 수 있습니다.</div>' +
    '</div></body></html>';
  return html;
}

/* ============================================================
 *  시트
 * ============================================================ */
function ss_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('스프레드시트를 찾을 수 없습니다. 시트에서 [확장 프로그램 → Apps Script]로 열거나 SPREADSHEET_ID를 설정하세요.');
}

function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  var created = false;
  if (!sh) {
    sh = ss.insertSheet(name);
    created = true;
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#FFF1E9')
      .setFontColor('#B33A0E');
    sh.setFrozenRows(1);
    sh.setRowHeight(1, 30);
    created = true;
  } else if (!created) {
    // 기존 시트에 없는 칸(예: pickedupAt, deliveredAt, bundleId)만 오른쪽에 덧붙인다
    var lastCol = Math.max(sh.getLastColumn(), 1);
    if (lastCol < headers.length) {
      var have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
      var add = headers.slice(lastCol);
      sh.getRange(1, lastCol + 1, 1, add.length).setValues([add]);
      sh.getRange(1, lastCol + 1, 1, add.length)
        .setFontWeight('bold')
        .setBackground('#FFF1E9')
        .setFontColor('#B33A0E');
    }
  }
  return sh;
}

function listAll_() {
  return {
    ok: true,
    version: VERSION,
    orders: readOrders_(),
    drivers: readDrivers_(),
    serverTime: new Date().toISOString()
  };
}

/* ============================================================
 *  주문 읽기 / 쓰기
 * ============================================================ */
function readOrders_() {
  var sh = sheet_(SHEET_ORDERS, ORDER_HEADERS);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(1, 1, last, ORDER_HEADERS.length).getValues();
  var head = values[0].map(function (h) { return String(h).trim(); });
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (!row || !row[0]) continue;
    var o = {};
    for (var c = 0; c < head.length; c++) {
      o[head[c]] = row[c];
    }
    o.id = String(o.id || '');
    o.items = parseItems_(o.items);
    o.subtotal = num_(o.subtotal);
    o.deliveryFee = num_(o.deliveryFee);
    o.total = num_(o.total);
    o.createdAt = iso_(o.createdAt);
    o.updatedAt = iso_(o.updatedAt);
    o.type = o.type === 'pickup' ? 'pickup' : 'delivery';
    o.status = VALID_STATUS.indexOf(String(o.status)) >= 0 ? String(o.status) : 'received';
    o.payment = VALID_PAYMENT.indexOf(String(o.payment)) >= 0 ? String(o.payment) : 'cash';
    o.customerName = String(o.customerName || '');
    o.phone = String(o.phone || '');
    o.address = String(o.address || '');
    o.requests = String(o.requests || '');
    o.driver = String(o.driver || '');
    o.memo = String(o.memo || '');
    o.pickedupAt = iso_(o.pickedupAt);
    o.deliveredAt = iso_(o.deliveredAt);
    o.bundleId = String(o.bundleId || '');
    out.push(o);
  }
  out.sort(function (a, b) {
    return new Date(a.createdAt).getTime() - new Date(b.createdAt).getTime();
  });
  return out;
}

function createOrder_(payload) {
  var data = payload || {};
  if (typeof data === 'string') data = parsePayload_(data, 'payload');

  var lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (e) { throw new Error('다른 저장이 진행 중입니다. 잠시 후 다시 시도해 주세요.'); }

  try {
    var sh = sheet_(SHEET_ORDERS, ORDER_HEADERS);
    var orders = readOrders_();
    var now = new Date().toISOString();
    var items = normalizeItems_(data.items);
    if (!items.length) throw new Error('주문 항목이 비어 있습니다');

    var subtotal = 0;
    for (var i = 0; i < items.length; i++) subtotal += items[i].price * items[i].qty;
    var fee = num_(data.deliveryFee);

    var order = {
      id: data.id ? clean_(data.id) : nextId_(orders, new Date()),
      createdAt: iso_(data.createdAt) || now,
      updatedAt: now,
      type: data.type === 'pickup' ? 'pickup' : 'delivery',
      customerName: clean_(data.customerName),
      phone: clean_(data.phone),
      address: data.type === 'pickup' ? '' : clean_(data.address),
      items: items,
      requests: clean_(data.requests),
      payment: VALID_PAYMENT.indexOf(data.payment) >= 0 ? data.payment : 'cash',
      subtotal: subtotal,
      deliveryFee: fee,
      total: subtotal + fee,
      status: 'received',
      driver: '',
      memo: '',
      pickedupAt: '',
      deliveredAt: '',
      bundleId: clean_(data.bundleId)
    };

    // 혹시 같은 번호가 이미 있으면 뒤에 숫자를 붙여 중복을 피한다
    var exists = true;
    var tries = 0;
    while (exists && tries < 5) {
      exists = false;
      for (var k = 0; k < orders.length; k++) {
        if (orders[k].id === order.id) { exists = true; break; }
      }
      if (exists) {
        order.id = nextId_(orders, new Date()) + '-' + Math.floor(Math.random() * 89 + 10);
        tries++;
      }
    }

    sh.appendRow(orderToRow_(order));
    return { ok: true, order: order };
  } finally {
    lock.releaseLock();
  }
}

function updateOrder_(id, patch) {
  id = clean_(id);
  if (!id) throw new Error('id가 필요합니다');
  if (!patch || typeof patch !== 'object') throw new Error('patch가 필요합니다');

  var lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (e) { throw new Error('다른 저장이 진행 중입니다. 잠시 후 다시 시도해 주세요.'); }

  try {
    var sh = sheet_(SHEET_ORDERS, ORDER_HEADERS);
    var last = sh.getLastRow();
    if (last < 2) throw new Error('주문을 찾을 수 없습니다: ' + id);
    var values = sh.getRange(1, 1, last, ORDER_HEADERS.length).getValues();
    var head = values[0].map(function (h) { return String(h).trim(); });
    var idCol = head.indexOf('id');

    for (var r = 1; r < values.length; r++) {
      if (String(values[r][idCol]) !== id) continue;

      var row = values[r].slice();
      var keys = Object.keys(patch);
      for (var i = 0; i < keys.length; i++) {
        var key = keys[i];
        var col = head.indexOf(key);
        if (col < 0) continue;
        if (key === 'id' || key === 'createdAt') continue;

        var value = patch[key];
        if (key === 'status') {
          if (VALID_STATUS.indexOf(value) < 0) throw new Error('허용되지 않은 상태: ' + value);
          // 상태가 바뀌면 픽업·배달 완료 시각을 기록 (따로 보낸 값이 있으면 그 값을 쓴다)
          var pcol = head.indexOf('pickedupAt');
          var dcol = head.indexOf('deliveredAt');
          if (value === 'pickedup' && pcol >= 0 && !(patch.pickedupAt)) {
            row[pcol] = new Date().toISOString();
          }
          if (value === 'delivered' && dcol >= 0 && !(patch.deliveredAt)) {
            row[dcol] = new Date().toISOString();
          }
        } else if (key === 'payment') {
          if (VALID_PAYMENT.indexOf(value) < 0) value = 'cash';
        } else if (key === 'items') {
          value = JSON.stringify(normalizeItems_(value));
        } else if (key === 'total' || key === 'subtotal' || key === 'deliveryFee') {
          value = num_(value);
        } else if (key === 'driver') {
          value = clean_(value);
          // 기사 목록에 없으면 자동 등록
          if (value) ensureDriver_(value);
        } else {
          value = clean_(value);
        }
        row[col] = value;
      }

      var ucol = head.indexOf('updatedAt');
      if (ucol >= 0) row[ucol] = new Date().toISOString();

      // 항목이 바뀌면 금액도 다시 계산
      var icol = head.indexOf('items');
      if (icol >= 0 && patch.items) {
        var its = parseItems_(row[icol]);
        var sub = 0;
        for (var j = 0; j < its.length; j++) sub += its[j].price * its[j].qty;
        var fcol = head.indexOf('deliveryFee');
        var fee = fcol >= 0 ? num_(row[fcol]) : 0;
        if (head.indexOf('subtotal') >= 0) row[head.indexOf('subtotal')] = sub;
        if (head.indexOf('total') >= 0) row[head.indexOf('total')] = sub + fee;
      }

      sh.getRange(r + 1, 1, 1, head.length).setValues([row]);
      return { ok: true, id: id, updatedAt: row[ucol] };
    }
    throw new Error('주문을 찾을 수 없습니다: ' + id);
  } finally {
    lock.releaseLock();
  }
}

function orderToRow_(o) {
  var row = [];
  for (var i = 0; i < ORDER_HEADERS.length; i++) {
    var key = ORDER_HEADERS[i];
    var v = o[key];
    if (key === 'items') v = JSON.stringify(v || []);
    if (v === undefined || v === null) v = '';
    row.push(v);
  }
  return row;
}

function nextId_(orders, date) {
  var pre = pad2_(date.getMonth() + 1) + pad2_(date.getDate());
  var max = 0;
  for (var i = 0; i < orders.length; i++) {
    var id = String(orders[i].id || '');
    if (id.indexOf(pre + '-') === 0) {
      var n = parseInt(id.slice(pre.length + 1), 10);
      if (!isNaN(n) && n > max) max = n;
    }
  }
  return pre + '-' + pad2_(max + 1);
}

/* ============================================================
 *  기사
 * ============================================================ */
function readDrivers_() {
  var sh = sheet_(SHEET_DRIVERS, DRIVER_HEADERS);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, 1).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var name = clean_(values[i][0]);
    if (name && out.indexOf(name) < 0) out.push(name);
  }
  return out;
}

function addDriver_(name) {
  name = clean_(name);
  if (!name) throw new Error('기사 이름이 필요합니다');

  var lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (e) { throw new Error('잠시 후 다시 시도해 주세요.'); }
  try {
    var sh = sheet_(SHEET_DRIVERS, DRIVER_HEADERS);
    var list = readDrivers_();
    if (list.indexOf(name) < 0) {
      sh.appendRow([name, new Date().toISOString()]);
    }
    return { ok: true, drivers: readDrivers_() };
  } finally {
    lock.releaseLock();
  }
}

function ensureDriver_(name) {
  try {
    var list = readDrivers_();
    if (list.indexOf(name) < 0) {
      sheet_(SHEET_DRIVERS, DRIVER_HEADERS).appendRow([name, new Date().toISOString()]);
    }
  } catch (e) {
    // 기사 등록 실패가 주문 저장을 막지 않게 한다
  }
}

function removeDriver_(name) {
  name = clean_(name);
  if (!name) throw new Error('기사 이름이 필요합니다');

  var lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (e) { throw new Error('잠시 후 다시 시도해 주세요.'); }
  try {
    var sh = sheet_(SHEET_DRIVERS, DRIVER_HEADERS);
    var last = sh.getLastRow();
    if (last >= 2) {
      var values = sh.getRange(2, 1, last - 1, 1).getValues();
      for (var i = values.length - 1; i >= 0; i--) {
        if (clean_(values[i][0]) === name) {
          sh.deleteRow(i + 2);
        }
      }
    }
    return { ok: true, drivers: readDrivers_() };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================
 *  값 정리
 * ============================================================ */
function parsePayload_(raw, label) {
  if (raw === undefined || raw === null || raw === '') return {};
  if (typeof raw === 'object') return raw;
  try {
    return JSON.parse(String(raw));
  } catch (e) {
    throw new Error((label || 'payload') + ' 형식이 올바르지 않습니다');
  }
}

function parseItems_(raw) {
  if (typeof raw === 'string') {
    try { raw = JSON.parse(raw || '[]'); } catch (e) { raw = []; }
  }
  return normalizeItems_(raw);
}

function normalizeItems_(raw) {
  if (!raw || !raw.length) return [];
  var out = [];
  for (var i = 0; i < raw.length && i < 50; i++) {
    var it = raw[i] || {};
    var price = num_(it.price);
    var qty = Math.floor(num_(it.qty));
    if (qty < 1) qty = 1;
    if (qty > 99) qty = 99;
    var name = clean_(it.name);
    if (!name) continue;
    out.push({
      id: clean_(it.id),
      name: name,
      price: price,
      qty: qty
    });
  }
  return out;
}

function clean_(v) {
  if (v === undefined || v === null) return '';
  return String(v).replace(/\s+/g, ' ').trim().slice(0, 300);
}

function num_(v) {
  var n = Number(v);
  return isFinite(n) ? n : 0;
}

function pad2_(n) {
  return ('0' + n).slice(-2);
}

function iso_(v) {
  if (!v) return '';
  if (v instanceof Date) return v.toISOString();
  var s = String(v).trim();
  var d = new Date(s);
  if (!isNaN(d.getTime()) && /^\d{4}-\d{2}-\d{2}T/.test(s)) return d.toISOString();
  return s;
}

function errText_(err) {
  return (err && err.message) ? String(err.message) : String(err);
}

/* ============================================================
 *  최초 1회용: 샘플 확인 (편집기에서 직접 실행)
 * ============================================================ */
function testSetup() {
  var orders = readOrders_();
  var drivers = readDrivers_();
  Logger.log('주문 ' + orders.length + '건 / 기사 ' + drivers.length + '명');
  Logger.log(JSON.stringify(orderToRow_({ items: [] }).slice(0, 3)));
}
