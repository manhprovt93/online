/** MDC ONLINE 1.3 · Cancel checkout + faster data loading. See HUONG-DAN.md. */
const CFG = Object.freeze({
  SPREADSHEET_ID: '1Iyu_CwWPsn3bdUh6ugK9HUsTD230ea0aKhRsvSYI6Z8',
  PAYMENT_SPREADSHEET_ID: '', // Blank = same workbook. Source is read only.
  PAYMENT_SHEET: 'VIetQR', PAYMENT_FIRST_ROW: 2,
  BANK_BIN: '970422', BANK_NAME: 'MB Bank', ACCOUNT: '254868686',
  ACCOUNT_NAME: '', // Optional: actual account holder, exactly as the bank records it.
  QR_TEMPLATE: 'qr_only',
  TZ: 'Asia/Ho_Chi_Minh', PAYMENT_MS: 300000, PREPARE_MS: 120000,
  MAX_QUANTITY: 10, MAX_ACTIVE_ORDERS: 100, MAX_CREATES_PER_MINUTE: 30,
  MAX_ROWS: 30000, POLL_MS: 10000,
  CENTERS: 'Trung tâm', STOCK: 'Mã', HISTORY: 'Lịch sử', ORDERS: 'Đơn hàng', AUDIT: 'Đối soát', REFERRAL: 'Mã giới thiệu'
});

const HEADERS = Object.freeze({
  STOCK: ['Mã vé', 'Số ngày áp dụng', 'Đã xuất'],
  HISTORY: ['Trung tâm áp dụng', 'Loại vé', 'Mã vé', 'Số ngày áp dụng', 'Thời gian áp dụng', 'Hạn sử dụng', 'Giá bán', 'Thời gian sử dụng', 'Mã đơn hàng', 'Nội dung thanh toán', 'Mã giới thiệu', 'Tên nhân viên'],
  ORDERS: ['Mã đơn hàng', 'Khóa yêu cầu', 'Mã băm truy cập', 'Trung tâm', 'Loại vé', 'Số lượng', 'Đơn giá', 'Tổng tiền', 'Nội dung thanh toán', 'Thời gian tạo', 'Thời gian hiện QR', 'Hết hạn thanh toán', 'Trạng thái', 'Vé giữ chỗ JSON', 'Mã đối soát', 'Thời gian xác nhận', 'Vé đã xuất JSON', 'Ghi chú', 'Email nhận vé', 'Trạng thái email', 'Thời gian gửi email', 'Lỗi email', 'Mã giới thiệu', 'Tên nhân viên'],
  AUDIT: ['Mã đối soát', 'Lần đầu phát hiện', 'Dòng VIetQR', 'Thời gian nguồn (A)', 'Số tiền (D)', 'Nội dung (L)', 'Mã đơn hàng', 'Kết quả', 'Thời gian xử lý', 'Ghi chú']
});
const O = Object.freeze({id:0, request:1, tokenHash:2, center:3, type:4, qty:5, price:6, total:7, ref:8, created:9, started:10, expires:11, status:12, held:13, payment:14, paid:15, tickets:16, note:17, email:18, emailStatus:19, emailSent:20, emailError:21, refCode:22, staff:23});
const A = Object.freeze({key:0, seen:1, sourceRow:2, sourceTime:3, amount:4, content:5, order:6, result:7, processed:8, note:9});

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Funny Kids · Đặt vé trực tuyến')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('MDC Online')
    .addItem('Khởi tạo / kiểm tra hệ thống', 'setup_')
    .addItem('Bật đối soát tự động mỗi phút', 'installTrigger_')
    .addItem('Đối soát ngay', 'reconcile_')
    .addItem('Gửi email vé đang chờ', 'sendTicketEmails_')
    .addItem('Kiểm tra gửi email', 'diagnoseEmail_')
    .addItem('Kiểm tra dữ liệu bán vé', 'diagnose_').addToUi();
}

// All administration/helper functions end in _: inaccessible through google.script.run.
function setup_() {
  return locked_(function () {
    const ss = book_();
    ensureSheet_(ss, CFG.CENTERS, ['Trung tâm', 'Loại', 'Giá bán áp dụng']);
    ['STOCK','HISTORY','ORDERS','AUDIT'].forEach(k => ensureSheet_(ss, CFG[k], HEADERS[k]));
    sourceSheet_(); // Never create/overwrite a bank feed by accident.
    SpreadsheetApp.flush();
    sheetsApi_('?fields=spreadsheetId');
    console.log('Cấu trúc sẵn sàng. Chạy installTrigger_ rồi triển khai Web app.');
    return 'OK';
  });
}

// Manual editor entry point: checks mail permission only; sends no messages.
// A name without trailing underscore makes this easy to find in the Run dropdown.
function CapQuyenEmail() {
  const quota=MailApp.getRemainingDailyQuota();
  console.log('Đã có quyền gửi email. Hạn mức người nhận còn lại hôm nay: '+quota);
  return quota;
}

function installTrigger_() {
  // Request mail authorization before creating background jobs.
  const quota=MailApp.getRemainingDailyQuota();
  // Keeps other projects' or other functions' triggers intact.
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'reconcile_')) {
    ScriptApp.newTrigger('reconcile_').timeBased().everyMinutes(1).create();
  }
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'sendTicketEmails_')) {
    ScriptApp.newTrigger('sendTicketEmails_').timeBased().everyMinutes(1).create();
  }
  console.log('Đã bật đối soát và gửi email mỗi phút. Hạn mức email còn lại: '+quota);
}

function diagnose_() {
  const c = catalog_();
  const stock = inventory_();
  const report = {products:c.products.length, catalogIssues:c.issues, availableCodes:stock.filter(x => !x.used).length,
    source:sourceSheet_().getName(), bank:CFG.BANK_NAME, account:CFG.ACCOUNT};
  console.log(JSON.stringify(report, null, 2));
  return report;
}

function getCatalog() {
  const key = 'mdc.catalog.v1.' + CFG.SPREADSHEET_ID;
  try {
    const cached = CacheService.getScriptCache().get(key);
    if (cached) return JSON.parse(cached);
  } catch (_) {} // Cache is optional; always fall back to Sheets.
  const c = catalog_();
  const result = {products:c.products, unavailableCount:c.issues.length, maxQuantity:CFG.MAX_QUANTITY,
    bank:CFG.BANK_NAME, account:CFG.ACCOUNT, accountName:CFG.ACCOUNT_NAME, pollMs:CFG.POLL_MS};
  try { CacheService.getScriptCache().put(key, JSON.stringify(result), 60); } catch (_) {}
  return result;
}

function createOrder(input) {
  validateRequest_(input);
  return locked_(function () {
    ensureRuntime_();
    const orders = reconcileLocked_();
    const prior = orders.find(x => x.v[O.request] === input.requestKey);
    if (prior) {
      authorize_(prior, input.accessToken);
      if (prior.v[O.center] !== text_(input.center) || prior.v[O.type] !== text_(input.type) || prior.v[O.qty] !== input.quantity || text_(prior.v[O.email]) !== email_(input.email) || text_(prior.v[O.refCode]).toLowerCase() !== text_(input.referral).toLowerCase()) {
        throw new Error('Yêu cầu đã được dùng cho đơn khác. Hãy khôi phục đơn đang chờ.');
      }
      return publicOrder_(prior);
    }
    const product = catalog_().products.find(p => p.center === text_(input.center) && p.type === text_(input.type));
    if (!product) throw new Error('Trung tâm / loại vé chưa có giá hợp lệ duy nhất. Vui lòng liên hệ trung tâm.');
    const referral = text_(input.referral) ? findReferral_(input.referral) : {code:'', name:''};
    if (!referral) throw new Error('Mã giới thiệu không đúng. Hãy kiểm tra lại hoặc để trống.');
    const active = orders.filter(x => holds_(x));
    if (active.length >= CFG.MAX_ACTIVE_ORDERS) throw new Error('Hệ thống đang đông khách. Vui lòng thử lại sau ít phút.');
    throttleCreate_();
    const held = new Set();
    active.forEach(x => json_(x.v[O.held]).forEach(t => held.add(t.code)));
    const previouslyIssued = historyCodes_();
    const stock = inventory_().filter(x => !x.used && !held.has(x.code) && !previouslyIssued.has(x.code));
    if (stock.length < input.quantity) throw new Error('Hiện không đủ mã vé cho số lượng này. Vui lòng giảm số lượng hoặc liên hệ trung tâm.');
    const chosen = stock.slice(0,input.quantity).map(x => ({code:x.code, days:x.days}));
    const total = product.price * input.quantity;
    if (!Number.isSafeInteger(total) || total <= 0) throw new Error('Tổng tiền không hợp lệ.');
    const refs = new Set(orders.map(x => x.v[O.ref]));
    let ref;
    do { ref = 'MDCONLINE1' + Utilities.getUuid().replace(/-/g,'').slice(0,14).toUpperCase(); } while (refs.has(ref));
    const now = Date.now();
    const v = [ref, input.requestKey, hash_(input.accessToken), product.center, product.type, input.quantity,
      product.price, total, ref, iso_(now), '', '', 'CREATED', JSON.stringify(chosen), '', '', '', '', email_(input.email), '', '', '', referral.code, referral.name];
    batch_([append_(sheet_(CFG.ORDERS), [v])]);
    return publicOrder_({v:v});
  });
}

// Mã giới thiệu: tên nhân viên hiện dưới ô nhập.
function getReferral(code) {
  if (typeof code !== 'string' || !text_(code) || code.length > 50) return null;
  return findReferral_(code);
}
function findReferral_(code) {
  const key = text_(code).toLowerCase(), cache = CacheService.getScriptCache();
  let list;
  try { list = JSON.parse(cache.get('mdc.referrals') || 'null'); } catch (_) {}
  if (!list) {
    const sh = book_().getSheetByName(CFG.REFERRAL);
    const last = sh ? sh.getLastRow() : 0;
    list = last < 2 ? [] : sh.getRange(2,1,last-1,2).getDisplayValues()
      .map(r => [text_(r[0]), text_(r[1])]).filter(r => r[0]);
    try { cache.put('mdc.referrals', JSON.stringify(list), 60); } catch (_) {}
  }
  const found = list.find(r => r[0].toLowerCase() === key);
  return found ? {code:found[0], name:found[1]} : null;
}

// Called only after the browser has successfully loaded the QR image.
function activateOrder(orderId, accessToken) {
  return locked_(function () {
    ensureRuntime_();
    const order = findOrder_(orderId, accessToken);
    if (order.v[O.status] === 'CREATED') {
      const now = Date.now();
      if (now > millis_(order.v[O.created]) + CFG.PREPARE_MS) {
        order.v[O.status] = 'EXPIRED';
        order.v[O.note] = 'Không hiển thị được QR trong 2 phút.';
      } else {
        order.v[O.started] = iso_(now);
        order.v[O.expires] = iso_(now + CFG.PAYMENT_MS);
        order.v[O.status] = 'PENDING';
      }
      batch_([update_(sheet_(CFG.ORDERS),order.row,0,[order.v])]);
    }
    return publicOrder_(order);
  });
}

function getOrder(orderId, accessToken) {
  // Đường nhanh: chỉ đọc, không khóa. Phần lớn lượt kiểm tra là "chưa thấy tiền".
  const snapshot=findOrder_(orderId,accessToken);
  if(['PAID','CANCELLED','REVIEW'].includes(snapshot.v[O.status]))return publicOrder_(snapshot);
  if(snapshot.v[O.status]==='PENDING'&&Date.now()<millis_(snapshot.v[O.expires])&&!hasPayment_(snapshot.v[O.ref]))return publicOrder_(snapshot);
  return locked_(function () {
    ensureRuntime_();
    const orders=readOrders_(), order=findOrder_(orderId,accessToken,orders);
    if(!['PAID','CANCELLED'].includes(order.v[O.status]))reconcileLocked_(orders,canonicalRef_(order.v[O.ref]));
    return publicOrder_(order);
  });
}

// Chỉ đọc cột L của nguồn VIetQR.
function hasPayment_(ref) {
  const sh=sourceSheet_(), count=sh.getLastRow()-CFG.PAYMENT_FIRST_ROW+1;
  if(count<1)return false;
  const needle=String(ref).replace(/^MDC/,'');
  return sh.getRange(CFG.PAYMENT_FIRST_ROW,12,count,1).getValues()
    .some(r=>String(r[0]).toUpperCase().replace(/[^A-Z0-9]/g,'').indexOf(needle)>=0);
}

// Gửi email tách riêng, trang gọi sau khi đã hiện vé.
function deliverEmail(orderId, accessToken) {
  const order=findOrder_(orderId,accessToken);
  try{syncEcode_();}catch(e){console.error('Ecode: '+String(e.message||e));}
  if(order.v[O.status]==='PAID'&&order.v[O.email]&&(!order.v[O.emailStatus]||order.v[O.emailStatus]==='QUEUED')){
    sendTicketEmails_(orderId);
    return publicOrder_(findOrder_(orderId,accessToken));
  }
  return publicOrder_(order);
}

function cancelOrder(orderId, accessToken) {
  return locked_(function () {
    ensureRuntime_();
    const orders = readOrders_();
    const order = findOrder_(orderId, accessToken, orders);
    if (!['CREATED','PENDING'].includes(order.v[O.status])) return publicOrder_(order);
    // A payment already in the feed wins over cancellation, under the same lock.
    reconcileLocked_(orders);
    if (['CREATED','PENDING'].includes(order.v[O.status])) {
      order.v[O.status] = 'CANCELLED';
      order.v[O.note] = 'Khách hủy thanh toán lúc ' + iso_(Date.now()) + '.';
      batch_([update_(sheet_(CFG.ORDERS),order.row,0,[order.v])]);
    }
    return publicOrder_(order);
  });
}

function getRequestOrder(requestKey, accessToken) {
  if (typeof requestKey!=='string' || !/^[a-f0-9]{32}$/.test(requestKey) || typeof accessToken!=='string' || !/^[a-f0-9]{64}$/.test(accessToken)) throw new Error('Thông tin tra cứu không hợp lệ.');
  return locked_(function () {
    ensureRuntime_();
    const order=readOrders_().find(x=>x.v[O.request]===requestKey);
    if (!order) return null;
    authorize_(order,accessToken);
    return publicOrder_(order);
  });
}

/**
 * "Vé của tôi": cho phép khách dán lại NỘI DUNG CHUYỂN KHOẢN.
 * Chấp nhận cả:
 *   MDCONLINE1F1ED451A4C0449
 *   ONLINE1F1ED451A4C0449
 *   KJNH.ONLINE1F1ED451A4C0449.JSKN
 * và trả vé chỉ khi đơn đã được đối soát thành công (PAID).
 *
 * Hàm này là public để Index.html gọi bằng google.script.run.getMyTickets(...)
 */
function getMyTickets(paymentContent) {
  if (typeof paymentContent !== 'string' || !paymentContent.trim() || paymentContent.length > 500) {
    throw new Error('Hãy dán đúng nội dung chuyển khoản.');
  }
  const refs = extractRefs_(paymentContent);
  if (refs.length !== 1) {
    throw new Error(refs.length ? 'Nội dung có nhiều mã thanh toán. Hãy dán đúng một giao dịch.' :
      'Không tìm thấy mã ONLINE1 trong nội dung chuyển khoản.');
  }

  return locked_(function () {
    ensureRuntime_();
    // Luôn đối soát lại trước khi trả kết quả để giao dịch mới về VIetQR được ghi nhận ngay.
    const orders = reconcileLocked_();

    const ref = refs[0];
    const order = orders.find(x => canonicalRef_(x.v[O.ref]) === ref);
    if (!order) {
      return {found:false, paid:false, status:'NOT_FOUND',
        message:'Chưa tìm thấy đơn hàng tương ứng với nội dung chuyển khoản này.'};
    }

    const v = order.v;
    if (v[O.status] !== 'PAID') {
      const message = v[O.status] === 'PENDING' ? 'Đã tìm thấy đơn nhưng chưa ghi nhận thanh toán. Vui lòng thử lại sau ít giây.' :
        v[O.status] === 'REVIEW' ? 'Đã thấy giao dịch nhưng đơn cần quản trị kiểm tra.' :
        v[O.status] === 'EXPIRED' ? 'Đơn đã hết thời gian chờ và chưa được xác nhận thanh toán hợp lệ.' :
        v[O.status] === 'CANCELLED' ? 'Đơn đã hủy. Không chuyển tiền theo mã này. Nếu đã chuyển, vui lòng liên hệ trung tâm kèm nội dung thanh toán.' :
        'Đã tìm thấy đơn nhưng chưa hoàn tất thanh toán.';
      return {found:true, paid:false, status:v[O.status], id:v[O.id], ref:v[O.ref],
        center:v[O.center], type:v[O.type], quantity:v[O.qty], total:v[O.total], message:message};
    }

    let tickets = json_(v[O.tickets]);
    // Fallback cho dữ liệu cũ: nếu đơn đã PAID nhưng JSON vé trống, dựng lại từ sheet Lịch sử.
    if (!tickets.length) tickets = historyTicketsForOrder_(v[O.id], ref);

    return {found:true, paid:true, status:'PAID', id:v[O.id], ref:v[O.ref],
      center:v[O.center], type:v[O.type], quantity:v[O.qty], total:v[O.total],
      paidAt:millis_(v[O.paid]), tickets:tickets,
      message:tickets.length ? 'Thanh toán thành công.' : 'Thanh toán thành công nhưng chưa đọc được mã vé; vui lòng liên hệ quản trị.'};
  });
}

function getPaymentQr(orderId, accessToken) {
  const order=locked_(function(){ensureRuntime_();return findOrder_(orderId,accessToken);});
  assertQrActive_(order);
  // The URL and all payment fields come only from the saved order, never from the browser.
  const response=UrlFetchApp.fetch(qrUrl_(order.v[O.total],order.v[O.ref]),{muteHttpExceptions:true});
  if(response.getResponseCode()!==200) throw new Error('Chưa tải được ảnh VietQR. Vui lòng thử lại.');
  const asset=paymentQrAsset_(response), bytes=asset.bytes;
  if(bytes.length<8 || bytes.length>1000000) throw new Error('Ảnh VietQR trả về không hợp lệ.');
  const signature=bytes.slice(0,8).map(b=>(b+256)%256);
  // VietQR may return JPEG content even for a .png URL, so inspect actual bytes.
  const jpeg=signature[0]===255 && signature[1]===216 && signature[2]===255;
  const png=signature.join(',')==='137,80,78,71,13,10,26,10';
  if(!jpeg&&!png&&asset.mimeType!=='image/svg+xml') throw new Error('VietQR chưa trả về ảnh hợp lệ. Vui lòng tải lại mã.');
  assertQrActive_(findOrder_(orderId,accessToken)); // A payment/expiry may occur while fetching.
  return {orderId:orderId,mimeType:asset.mimeType,
    fileName:orderId+'-VietQR.'+(jpeg?'jpg':png?'png':'svg'),base64:Utilities.base64Encode(bytes)};
}

// Preserve the complete SVG: its embedded PNG can be only a blank background.
// Only static drawing elements and embedded raster images may reach the browser.
function paymentQrAsset_(response) {
  const blob=response.getBlob(),bytes=blob.getBytes();
  if(bytes.length<8||bytes.length>1000000)throw new Error('Dung lượng ảnh VietQR không hợp lệ.');
  const sig=bytes.slice(0,8).map(b=>(b+256)%256);
  if(sig[0]===255&&sig[1]===216&&sig[2]===255)return {bytes:bytes,mimeType:'image/jpeg'};
  if(sig.join(',')==='137,80,78,71,13,10,26,10')return {bytes:bytes,mimeType:'image/png'};
  try{
    const text=blob.getDataAsString('UTF-8');
    if(/<!DOCTYPE|<!ENTITY|<\?/i.test(text))throw new Error('Unsupported XML');
    const root=XmlService.parse(text).getRootElement();
    if(root.getName()!=='svg'||root.getNamespace().getURI()!=='http://www.w3.org/2000/svg')throw new Error('Not SVG');
    const tags=['svg','g','rect','path','circle','ellipse','line','polyline','polygon','image','title','desc'];
    const attrs=['width','height','viewBox','role','x','y','x1','x2','y1','y2','cx','cy','r','rx','ry','d','points','fill','stroke','stroke-width','transform','shape-rendering','preserveAspectRatio','id','href','opacity','fill-rule'];
    let count=0,paths=0;
    function verify(element){
      if(++count>20000||!tags.includes(element.getName())||element.getNamespace().getURI()!=='http://www.w3.org/2000/svg')throw new Error('Unsupported SVG element');
      if(element.getName()==='path')paths++;
      element.getAttributes().forEach(a=>{
        const name=a.getName(),value=a.getValue();
        if(!attrs.includes(name)||/url\s*\(|javascript:|expression\s*\(/i.test(value))throw new Error('Unsupported SVG attribute');
        if(name==='href'&&(element.getName()!=='image'||!/^data:image\/(png|jpeg);base64,[A-Za-z0-9+/=\s]+$/.test(value)))throw new Error('External SVG image');
      });
      element.getChildren().forEach(verify);
    }
    verify(root);
    if(!paths)throw new Error('Missing QR drawing');
    return {bytes:bytes,mimeType:'image/svg+xml'};
  }catch(e){throw new Error('Ảnh VietQR thiếu nét mã QR hoặc có định dạng không hỗ trợ. Vui lòng tải lại.');}
}

function assertQrActive_(order) {
  const v=order.v, now=Date.now();
  if(v[O.status]==='CREATED' && now<=millis_(v[O.created])+CFG.PREPARE_MS) return;
  if(v[O.status]==='PENDING' && now<millis_(v[O.expires])) return;
  throw new Error('Đơn đã hoàn tất hoặc QR đã hết hạn. Vui lòng kiểm tra trạng thái đơn.');
}

function reconcile_() {
  const orders=locked_(function(){ensureRuntime_();return reconcileLocked_();});
  try{syncEcode_();}catch(e){console.error('Ecode: '+String(e.message||e));}
  try{sendTicketEmails_();}catch(e){console.error('Email worker: '+String(e.message||e));}
  return orders;
}

function reconcileLocked_(orders, onlyRef) {
  orders = orders || readOrders_();
  if (!orders.length) return orders;
  const byRef = new Map();
  orders.forEach(x => {
    const ref = canonicalRef_(x.v[O.ref]);
    if (ref) byRef.set(ref,x);
  });
  const auditSheet = sheet_(CFG.AUDIT);
  const auditRows = rows_(auditSheet,HEADERS.AUDIT.length);
  const audits = new Map(auditRows.map((v,i) => [v[A.key], {v:v,row:i+2}]));
  const source = sourceSheet_();
  const raw = rows_(source,12,CFG.PAYMENT_FIRST_ROW);
  const now = Date.now(); // First observation time is after reading the source snapshot.
  const changedOrders = new Set();
  const requests = [];
  const transactions = new Map();
  raw.forEach((v,i) => {
    const content = text_(v[11]);
    const refs = extractRefs_(content);
    if (!refs.length || (onlyRef && !refs.includes(onlyRef))) return;
    const amount = money_(v[3]);
    // J (values_0_8) thường là thời gian giao dịch thật; A là thời gian webhook tới.
    // Ưu tiên J để không loại nhầm giao dịch trả đúng hạn nhưng webhook về chậm.
    const sourceStamp = sourceDate_(v[0]);
    const stamp = sourceDate_(v[9]) || sourceStamp;
    const stampText = sourceStamp ? iso_(sourceStamp.getTime()) : text_(v[0]);
    const key = hash_([stampText,Number.isNaN(amount)?text_(v[3]):amount,content.toUpperCase()].join('|'));
    if (transactions.has(key)) return; // Same A/D/L imported twice = same payment.
    let audit = audits.get(key);
    if (!audit) {
      audit = {v:[key,iso_(now),i+CFG.PAYMENT_FIRST_ROW,stampText,Number.isNaN(amount)?text_(v[3]):amount,content,'','', '', ''],row:0};
      audits.set(key,audit);
    }
    const order = refs.length === 1 ? byRef.get(refs[0]) : null;
    transactions.set(key,{key:key,refs:refs,order:order,amount:amount,stamp:stamp,audit:audit});
  });

  // Inventory/history are loaded only if there is a possible payable order.
  let stock, historyCodes;
  const claimed = new Set(orders.filter(x => x.v[O.payment]).map(x => x.v[O.payment]));
  transactions.forEach(tx => {
    const audit = tx.audit;
    if (audit.v[A.result] === 'ĐÃ XUẤT VÉ') return;
    const order = tx.order;
    let result = '', note = '';
    if (tx.refs.length !== 1) result = 'NHIỀU MÃ TRONG NỘI DUNG';
    else if (!order) result = 'KHÔNG CÓ ĐƠN';
    else {
      const v = order.v;
      audit.v[A.order] = v[O.id];
      const paidMs = tx.stamp ? tx.stamp.getTime() : 0;
      const startedMs = millis_(v[O.started]);
      const expiresMs = millis_(v[O.expires]);
      if (claimed.has(tx.key)) result = 'ĐÃ ĐỐI SOÁT';
      else if (v[O.status] === 'PAID') { result = 'THANH TOÁN LẶP'; note = 'Đơn đã xuất vé; kiểm tra khoản chuyển thêm.'; }
      else if (v[O.status] === 'CANCELLED') { result = 'ĐƠN ĐÃ HỦY'; note = 'Tiền về đơn đã hủy; quản trị kiểm tra / hoàn tiền thủ công, không tự xuất vé.'; }
      else if (!v[O.started]) result = 'CHƯA HIỆN QR';
      else if (!paidMs) { result = 'CẦN KIỂM TRA'; note = 'Không đọc được thời gian giao dịch từ VIetQR.'; }
      else if (tx.amount !== v[O.total]) result = 'SAI SỐ TIỀN';
      else if (paidMs < startedMs) result = 'PHÁT HIỆN TRƯỚC QR';
      else if (expiresMs && paidMs > expiresMs) {
        result = 'QUÁ HẠN'; note = 'Giao dịch được ghi nhận sau thời hạn thanh toán; kiểm tra / hoàn tiền thủ công, không tự xuất vé.';
      } else if (v[O.status] === 'REVIEW') result = 'CẦN KIỂM TRA';
      // Cho phép khôi phục đơn EXPIRED nếu thời gian giao dịch thực tế vẫn nằm trong cửa sổ thanh toán.
      // Trường hợp này xảy ra khi webhook/trigger về chậm hoặc khách đã đóng trang web.
      else if (v[O.status] === 'PENDING' || v[O.status] === 'EXPIRED') {
        if (!stock) {
          stock = inventory_();
          historyCodes = historyCodes_();
        }
        const allocation = json_(v[O.held]);
        const selected = allocation.map(t => stock.find(s => s.code === t.code && s.days === t.days && !s.used && !historyCodes.has(s.code)));
        if (selected.length !== v[O.qty] || selected.some(s => !s) || new Set(allocation.map(t=>t.code)).size !== v[O.qty]) {
          v[O.status] = 'REVIEW'; v[O.note] = 'Đã thấy tiền phù hợp nhưng kho mã bị thay đổi; cần quản trị xử lý.';
          changedOrders.add(order); result = 'CẦN KIỂM TRA'; note = v[O.note];
        } else {
          const tickets = selected.map(s => ({code:s.code, days:s.days, center:v[O.center], type:v[O.type],
            appliedAt:iso_(now), expiresAt:iso_(now + s.days * 86400000), price:v[O.price]}));
          selected.forEach(s => {
            requests.push(update_(sheet_(CFG.STOCK),s.row,2,[[v[O.center]]]));
            s.used = v[O.center]; historyCodes.add(s.code);
          });
          const history = tickets.map(t => [t.center,t.type,t.code,t.days,dateValue_(now),dateValue_(Date.parse(t.expiresAt)),t.price,'',v[O.id],v[O.ref],v[O.refCode],v[O.staff]]);
          requests.push(append_(sheet_(CFG.HISTORY),history));
          v[O.status] = 'PAID'; v[O.payment] = tx.key; v[O.paid] = iso_(now); v[O.tickets] = JSON.stringify(tickets);
          v[O.note] = '';
          changedOrders.add(order); claimed.add(tx.key);
          queueEcode_(v[O.id]);
          result = 'ĐÃ XUẤT VÉ';
        }
      } else result = 'CẦN KIỂM TRA';
    }
    if (audit.v[A.result] !== result || audit.v[A.note] !== note || !audit.row) {
      audit.v[A.result] = result; audit.v[A.processed] = iso_(now); audit.v[A.note] = note;
      requests.push(audit.row ? update_(auditSheet,audit.row,0,[audit.v]) : append_(auditSheet,[audit.v]));
    }
  });

  orders.forEach(order => {
    const v = order.v;
    if ((v[O.status] === 'PENDING' && now >= millis_(v[O.expires])) ||
        (v[O.status] === 'CREATED' && now > millis_(v[O.created]) + CFG.PREPARE_MS)) {
      v[O.status] = 'EXPIRED'; v[O.note] = 'Hết thời gian chờ thanh toán.'; changedOrders.add(order);
    }
  });
  changedOrders.forEach(order => requests.push(update_(sheet_(CFG.ORDERS),order.row,0,[order.v])));
  // One atomic Sheets API request: stock, history, order state and reconciliation ledger.
  // A failed request writes none of these. Repeating after a lost response reads PAID.
  if (requests.length) batch_(requests);
  return orders;
}

// Separate email worker: payment transactions commit before email is sent.
// SENDING is persisted before MailApp to prevent duplicates after interrupted executions.
function sendTicketEmails_(targetOrderId) {
  targetOrderId=typeof targetOrderId==='string'?targetOrderId:'';
  return locked_(function(){
    ensureRuntime_();
    const pending=readOrders_().filter(x=>(!targetOrderId||x.v[O.id]===targetOrderId)&&x.v[O.status]==='PAID'&&x.v[O.email]&&
      (!x.v[O.emailStatus]||x.v[O.emailStatus]==='QUEUED')).slice(0,5);
    for(let i=0;i<pending.length;i++){
      const order=pending[i];
      let blocked='';
      try{if(MailApp.getRemainingDailyQuota()<1)blocked='Hết hạn mức gửi email trong ngày của tài khoản triển khai.';}
      catch(e){blocked='Chưa kiểm tra được quyền MailApp: '+String(e.message||e);}
      if(blocked){
        pending.slice(i).forEach(x=>{x.v[O.emailStatus]='QUEUED';x.v[O.emailError]=blocked.slice(0,500);});
        batch_(pending.slice(i).map(x=>update_(sheet_(CFG.ORDERS),x.row,0,[x.v])));
        console.error(blocked);break;
      }
      const v=order.v;
      let message;
      try{message=ticketEmail_(v);}catch(e){
        v[O.emailStatus]='ERROR';v[O.emailError]=String(e.message||e).slice(0,500);
        batch_([update_(sheet_(CFG.ORDERS),order.row,0,[v])]);continue;
      }
      v[O.emailStatus]='SENDING';v[O.emailError]='';
      batch_([update_(sheet_(CFG.ORDERS),order.row,0,[v])]);
      try{MailApp.sendEmail(message);}catch(e){
        // The provider might have accepted a message before an exception. Require review.
        v[O.emailStatus]='ERROR';v[O.emailError]=String(e.message||e).slice(0,500);
        batch_([update_(sheet_(CFG.ORDERS),order.row,0,[v])]);continue;
      }
      v[O.emailStatus]='SENT';v[O.emailSent]=iso_(Date.now());
      // If this write fails, leave SENDING for manual review; never automatically resend.
      batch_([update_(sheet_(CFG.ORDERS),order.row,0,[v])]);
    }
  });
}
// Run manually in Apps Script as the deployment owner; never exposed to customers.
function diagnoseEmail_(){
  const report={quota:null,permissionError:'',triggers:[],paidWithoutEmail:0,states:{},issues:[]};
  try{report.quota=MailApp.getRemainingDailyQuota();}catch(e){report.permissionError=String(e.message||e);}
  try{report.triggers=ScriptApp.getProjectTriggers().map(t=>t.getHandlerFunction());}catch(e){report.triggerError=String(e.message||e);}
  locked_(function(){ensureRuntime_();readOrders_().filter(x=>x.v[O.status]==='PAID').forEach(x=>{
    const v=x.v;if(!v[O.email]){report.paidWithoutEmail++;return;}
    const status=v[O.emailStatus]||'QUEUED';report.states[status]=(report.states[status]||0)+1;
    if(status!=='SENT')report.issues.push({orderId:v[O.id],status:status,error:v[O.emailError]||''});
  });});
  report.issues=report.issues.slice(-20);
  console.log(JSON.stringify(report,null,2));return report;
}

function ticketEmail_(v) {
  const tickets=json_(v[O.tickets]);
  if(!tickets.length)throw new Error('Đơn đã thanh toán nhưng chưa có mã vé để gửi.');
  const esc=value=>String(value==null?'':value).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const formatDate=value=>Utilities.formatDate(new Date(value),CFG.TZ,'dd/MM/yyyy HH:mm');
  const total=String(v[O.total]).replace(/\B(?=(\d{3})+(?!\d))/g,'.')+'đ';
  const subject='Vé vui chơi - '+text_(v[O.center]).replace(/[\r\n]+/g,' ');
  const lines=['FUNNY KIDS & PLAY MORE — VÉ VUI CHƠI','Thanh toán thành công. Vé của bạn đã sẵn sàng!',
    'Trung tâm: '+v[O.center],'Loại vé: '+v[O.type],'Số lượng: '+v[O.qty]+' vé',
    'Tổng thanh toán: '+total,'Mã đơn hàng: '+v[O.id],''];
  const inlineImages={};
  const cards=tickets.map((t,i)=>{
    const cid='ticketBarcode'+i, barcode=ticketBarcode_(t.code);
    inlineImages[cid]=barcode.blob;
    const applied=formatDate(t.appliedAt),expires=formatDate(t.expiresAt);
    lines.push('VÉ '+(i+1)+' / '+tickets.length,'Mã vé: '+t.code,'Ngày áp dụng: '+applied,
      'Hạn sử dụng: '+expires,'Thời hạn: '+t.days+' ngày','');
    return '<tr><td style="padding:0 24px 14px"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border:1px solid #dfe7f3;border-radius:12px;border-collapse:separate">'+
      '<tr><td style="padding:14px 16px 10px;color:#68758b;font-size:11px;font-weight:bold;letter-spacing:1px">VÉ '+(i+1)+' / '+tickets.length+'</td></tr>'+
      '<tr><td align="center" style="padding:0 12px 6px;background:#ffffff"><img src="cid:'+cid+'" width="'+Math.min(432,barcode.width)+'" alt="Mã vạch vé '+esc(t.code)+'" style="display:block;width:100%;max-width:'+Math.min(432,barcode.width)+'px;height:auto;border:0"></td></tr>'+
      '<tr><td style="padding:0 16px 14px;font-family:Consolas,monospace;font-size:24px;line-height:1.4;font-weight:bold;color:#204b96;word-break:break-all">'+esc(t.code)+'</td></tr>'+
      '<tr><td style="padding:12px 16px;background:#f5f7fc;border-top:1px dashed #dfe7f3;font-size:12px;line-height:1.8;color:#68758b">Ngày áp dụng: <strong style="color:#263953">'+esc(applied)+'</strong><br>Hạn sử dụng: <strong style="color:#263953">'+esc(expires)+'</strong><br>Thời hạn: '+esc(t.days)+' ngày</td></tr></table></td></tr>';
  }).join('');
  lines.push('Xuất trình mã vé khi đến trung tâm. Giữ email này để sử dụng và tra cứu vé.',
    'Bạn có thể nhập mã đơn hàng tại mục Vé của tôi trên trang đặt vé.','Funny Kids & Playmore — Mỗi ngày một niềm vui.');
  const html='<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>'+
    '<body style="margin:0;padding:0;background:#f3f6fc;font-family:Arial,Helvetica,sans-serif;color:#263953">'+
    '<div style="display:none;max-height:0;overflow:hidden;opacity:0">Vé vui chơi tại '+esc(v[O.center])+' đã sẵn sàng. Xuất trình mã vé khi đến trung tâm.</div>'+
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#f3f6fc"><tr><td align="center" style="padding:24px 12px">'+
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:520px;background:#ffffff;border:1px solid #e4eaf4;border-radius:16px;border-collapse:separate">'+
    '<tr><td style="padding:24px 24px 18px;border-bottom:1px solid #edf0f6"><table role="presentation" cellspacing="0" cellpadding="0"><tr><td width="56"><img src="https://huggingface.co/datasets/tienmanh93/MDC/resolve/main/logo.png" width="46" height="46" alt="Funny Kids & Playmore" style="display:block;border:0"></td><td style="font-size:18px;font-weight:bold;color:#204b96">FUNNY KIDS & PLAYMORE<br><span style="font-size:10px;font-weight:normal;letter-spacing:1px;color:#68758b">VÉ VUI CHƠI</span></td></tr></table></td></tr>'+
    '<tr><td style="padding:24px 24px 8px;font-size:11px;font-weight:bold;letter-spacing:1px;color:#21835b">THANH TOÁN THÀNH CÔNG</td></tr>'+
    '<tr><td style="padding:0 24px 8px;font-size:25px;font-weight:bold;line-height:1.3;color:#204b96">Hẹn bé một ngày thật vui!</td></tr>'+
    '<tr><td style="padding:0 24px 20px;font-size:13px;line-height:1.7;color:#68758b">Vé của bạn đã sẵn sàng. Xuất trình mã vé bên dưới khi đến trung tâm.</td></tr>'+
    '<tr><td style="padding:0 24px 20px"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#f5f7fc;border-radius:10px"><tr><td style="padding:15px 16px;font-size:13px;line-height:1.8">'+
    '<strong style="font-size:16px;color:#204b96">'+esc(v[O.center])+'</strong><br>'+esc(v[O.type])+' · '+esc(v[O.qty])+' vé'+
    '<br><span style="color:#68758b">Tổng thanh toán</span> <strong>'+esc(total)+'</strong></td></tr></table></td></tr>'+
    cards+
    '<tr><td style="padding:4px 24px 20px;font-size:12px;line-height:1.7;color:#68758b">Giữ email này để sử dụng vé. Để tra cứu, nhập mã đơn hàng tại mục <strong>Vé của tôi</strong> trên trang đặt vé.<br>Mã đơn: <span style="color:#263953;word-break:break-all">'+esc(v[O.id])+'</span></td></tr>'+
    '<tr><td align="center" style="padding:18px 24px;border-top:1px solid #edf0f6;font-size:11px;line-height:1.8;color:#8792a5">Cảm ơn gia đình đã chọn Funny Kids & Playmore!<br>Mỗi ngày một niềm vui.</td></tr>'+
    '</table></td></tr></table></body></html>';
  return {to:email_(v[O.email]),subject:subject,body:lines.join('\n'),htmlBody:html,inlineImages:inlineImages,name:'Funny Kids & Playmore'};
}

function catalog_() {
  const groups = new Map(); const issues = [];
  rows_(sheet_(CFG.CENTERS),3).forEach((r,i) => {
    if (!r.some(x => text_(x))) return;
    const center=text_(r[0]), type=text_(r[1]), price=money_(r[2]);
    const key=JSON.stringify([center,type]);
    if (!groups.has(key)) groups.set(key,[]);
    groups.get(key).push({center:center,type:type,price:price,row:i+2});
  });
  const products=[];
  groups.forEach(group => {
    if (group.some(p => !p.center || !p.type || !Number.isSafeInteger(p.price) || p.price <= 0) || new Set(group.map(p=>p.price)).size !== 1) {
      issues.push({rows:group.map(p=>p.row), reason:'Trống/sai giá hoặc trùng trung tâm + loại với giá khác nhau.'});
    } else { const p=group[0]; products.push({center:p.center,type:p.type,price:p.price}); }
  });
  return {products:products,issues:issues};
}

function inventory_() {
  const sh=sheet_(CFG.STOCK), raw=rows_(sh,3);
  // Displayed strings preserve leading zeros in existing ticket codes.
  const display=raw.length ? sh.getRange(2,1,raw.length,1).getDisplayValues() : [];
  const seen=new Set(); const result=[];
  raw.forEach((r,i) => {
    const code=text_(display[i][0]);
    if (!code) return;
    if (seen.has(code)) throw new Error('Kho mã có mã vé trùng. Quản trị cần kiểm tra sheet Mã.');
    seen.add(code);
    const days=Number(r[1]);
    if (!/^[\x20-\x7E]{1,80}$/.test(code) || !Number.isInteger(days) || days<1 || days>3650) {
      if (!text_(r[2])) throw new Error('Kho mã có mã / số ngày không hợp lệ. Mã cần ký tự không dấu, số ngày là số nguyên dương.');
      return;
    }
    result.push({code:code,days:days,used:text_(r[2]),row:i+2});
  });
  return result;
}

function readOrders_() {
  return rows_(sheet_(CFG.ORDERS),HEADERS.ORDERS.length).map((v,i)=>({v:v,row:i+2})).filter(x=>x.v[O.id]);
}
function historyCodes_() {
  const sh=sheet_(CFG.HISTORY), last=sh.getLastRow();
  if (last>CFG.MAX_ROWS) throw new Error('Lịch sử vượt ngưỡng xử lý. Cần nâng cấp hệ thống trước khi tiếp tục bán.');
  return new Set(last<2 ? [] : sh.getRange(2,3,last-1,1).getDisplayValues().map(r=>text_(r[0])).filter(Boolean));
}

function historyTicketsForOrder_(orderId, ref) {
  const raw = rows_(sheet_(CFG.HISTORY),HEADERS.HISTORY.length);
  return raw.filter(r => text_(r[8]) === text_(orderId) || canonicalRef_(r[9]) === ref).map(r => ({
    center:text_(r[0]), type:text_(r[1]), code:text_(r[2]), days:Number(r[3]) || 0,
    appliedAt:millis_(r[4]) ? iso_(millis_(r[4])) : text_(r[4]),
    expiresAt:millis_(r[5]) ? iso_(millis_(r[5])) : text_(r[5]),
    price:money_(r[6])
  }));
}
function findOrder_(id, token, orders) {
  if (typeof id !== 'string' || !/^MDCONLINE1[A-F0-9]{14}$/.test(id)) throw new Error('Không tìm thấy đơn hàng.');
  const order=(orders || readOrders_()).find(x=>x.v[O.id]===id);
  if (!order) throw new Error('Không tìm thấy đơn hàng.');
  authorize_(order,token); return order;
}
function authorize_(order,token) {
  if (typeof token !== 'string' || !/^[a-f0-9]{64}$/.test(token) || hash_(token)!==order.v[O.tokenHash]) throw new Error('Không có quyền xem đơn này.');
}
function email_(value) {
  const email=text_(value);
  if(email.length>254||! /^[A-Za-z0-9][A-Za-z0-9.!#$%&'*+\/=?^_`{|}~-]*@[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?)+$/.test(email))throw new Error('Vui lòng nhập email nhận vé hợp lệ.');
  return email;
}
function validateRequest_(v) {
  email_(v && v.email);
  if (!v || typeof v!=='object' || typeof v.requestKey!=='string' || !/^[a-f0-9]{32}$/.test(v.requestKey) ||
      typeof v.accessToken!=='string' || !/^[a-f0-9]{64}$/.test(v.accessToken) ||
      typeof v.center!=='string' || typeof v.type!=='string' || v.center.length>200 || v.type.length>200 ||
      !Number.isInteger(v.quantity) || v.quantity<1 || v.quantity>CFG.MAX_QUANTITY ||
      (v.referral!=null && (typeof v.referral!=='string' || v.referral.length>50))) throw new Error('Thông tin đặt vé không hợp lệ.');
}
function publicOrder_(order) {
  const v=order.v;
  const active=v[O.status]==='CREATED' || v[O.status]==='PENDING';
  return {id:v[O.id],center:v[O.center],type:v[O.type],quantity:v[O.qty],price:v[O.price],total:v[O.total],ref:v[O.ref],
    createdAt:millis_(v[O.created]),startedAt:millis_(v[O.started]),expiresAt:millis_(v[O.expires]),status:v[O.status],
    serverNow:Date.now(), bank:CFG.BANK_NAME,account:CFG.ACCOUNT,accountName:CFG.ACCOUNT_NAME,
    qrUrl:active ? qrUrl_(v[O.total],v[O.ref]) : '',
    email:v[O.email]||'',emailStatus:v[O.emailStatus]||'',
    tickets:v[O.status]==='PAID' ? json_(v[O.tickets]) : []};
}
function qrUrl_(amount,ref) {
  return 'https://img.vietqr.io/image/'+CFG.BANK_BIN+'-'+CFG.ACCOUNT+'-'+encodeURIComponent(CFG.QR_TEMPLATE)+'.png?amount='+amount+
    '&addInfo='+encodeURIComponent(ref)+(CFG.ACCOUNT_NAME?'&accountName='+encodeURIComponent(CFG.ACCOUNT_NAME):'');
}
function holds_(x) { return ['CREATED','PENDING','REVIEW'].indexOf(x.v[O.status])>=0; }
function throttleCreate_() {
  const props=PropertiesService.getScriptProperties(), minute=String(Math.floor(Date.now()/60000));
  const old=JSON.parse(props.getProperty('MDC_CREATE_RATE') || '{}');
  const count=old.minute===minute ? Number(old.count)||0 : 0;
  if (count>=CFG.MAX_CREATES_PER_MINUTE) throw new Error('Có nhiều yêu cầu đặt vé. Vui lòng thử lại sau một phút.');
  props.setProperty('MDC_CREATE_RATE',JSON.stringify({minute:minute,count:count+1}));
}
function locked_(fn) {
  const lock=LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Hệ thống đang xử lý thanh toán. Vui lòng thử lại sau vài giây.');
  try { return fn(); } finally { lock.releaseLock(); }
}
// Only spreadsheet handles are reused within one execution; never cache balances or orders.
let runtimeBook_, runtimeSheets_ = Object.create(null);
function book_() { return runtimeBook_ || (runtimeBook_ = SpreadsheetApp.openById(CFG.SPREADSHEET_ID)); }
function sheet_(name) {
  if (runtimeSheets_[name]) return runtimeSheets_[name];
  const s=book_().getSheetByName(name);
  if (!s) throw new Error('Thiếu sheet '+name+'. Quản trị cần chạy setup_.');
  runtimeSheets_[name] = s;
  return s;
}
function sourceSheet_() {
  const ss=CFG.PAYMENT_SPREADSHEET_ID ? SpreadsheetApp.openById(CFG.PAYMENT_SPREADSHEET_ID) : book_();
  const s=ss.getSheetByName(CFG.PAYMENT_SHEET);
  if (!s || s.getMaxColumns()<12) throw new Error('Không tìm thấy nguồn VIetQR có đủ cột A–L.');
  return s;
}
function rows_(sh,width,start) {
  start=start || 2;
  const last=sh.getLastRow();
  if (last>CFG.MAX_ROWS) throw new Error('Dữ liệu vượt ngưỡng xử lý; quản trị cần lưu trữ nguồn cũ hoặc nâng cấp hệ thống.');
  return last<start ? [] : sh.getRange(start,1,last-start+1,width).getValues();
}
function ensureRuntime_() {
  // Tiêu đề sheet hiếm khi đổi: chỉ kiểm tra lại sau mỗi 10 phút.
  const cache=CacheService.getScriptCache(), key='mdc.runtime.v2.'+CFG.SPREADSHEET_ID;
  if(cache.get(key))return;
  const ss=book_();
  ['ORDERS','HISTORY','AUDIT'].forEach(k=>ensureSheet_(ss,CFG[k],HEADERS[k],false));
  SpreadsheetApp.flush();
  cache.put(key,'1',600);
}
function ensureSheet_(ss,name,headers,format) {
  let sh=ss.getSheetByName(name);
  if (!sh) sh=ss.insertSheet(name);
  if(sh.getMaxColumns()<headers.length)sh.insertColumnsAfter(sh.getMaxColumns(),headers.length-sh.getMaxColumns());
  let current=sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
  const compatible=current.every((h,i)=> !h || text_(h)===text_(headers[i]));
  if (!compatible) {
    if(!looksLikeDataRow_(name,current))throw new Error('Tiêu đề sheet '+name+' khác cấu trúc. Không ghi đè; hãy kiểm tra trước.');
    // Older installs could append the first order at row 1 before setup was run.
    // Insert a new header row, preserving the existing order, token hash and reservation.
    sh.insertRowsBefore(1,1);
    current=headers.map(()=> '');
  }
  const changed=current.some(h=>!h);
  headers.forEach((h,i)=> { if (!current[i]) sh.getRange(1,i+1).setValue(h); });
  if(format===false&&!changed)return sh;
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,headers.length).setBackground('#183d35').setFontColor('#ffffff').setFontFamily('Lexend').setFontWeight('bold').setWrap(true);
  sh.setRowHeight(1,44);
  if (name===CFG.STOCK) sh.getRange(2,1,sh.getMaxRows()-1,1).setNumberFormat('@');
  if (name===CFG.HISTORY) {
    sh.getRange(2,3,sh.getMaxRows()-1,1).setNumberFormat('@');
    sh.getRange(2,5,sh.getMaxRows()-1,2).setNumberFormat('dd/MM/yyyy HH:mm:ss');
    sh.getRange(2,8,sh.getMaxRows()-1,1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  }
  return sh;
}
function looksLikeDataRow_(name,r) {
  if(name===CFG.ORDERS)return /^MDCONLINE1[A-F0-9]{14}$/.test(text_(r[O.id])) && /^[a-f0-9]{32}$/.test(r[O.request]) && /^[a-f0-9]{64}$/.test(r[O.tokenHash]) && ['CREATED','PENDING','PAID','EXPIRED','REVIEW','CANCELLED'].indexOf(r[O.status])>=0;
  if(name===CFG.AUDIT)return /^[a-f0-9]{64}$/.test(text_(r[A.key])) && !!sourceDate_(r[A.seen]);
  if(name===CFG.HISTORY)return !!text_(r[0]) && !!text_(r[1]) && !!text_(r[2]) && Number.isInteger(Number(r[3])) && Number(r[3])>0;
  if(name===CFG.STOCK)return !!text_(r[0]) && Number.isInteger(Number(r[1])) && Number(r[1])>0;
  if(name===CFG.CENTERS)return !!text_(r[0]) && !!text_(r[1]) && !Number.isNaN(money_(r[2]));
  return false;
}
function cell_(v) {
  if (v && typeof v==='object' && v.__date!==undefined) return {userEnteredValue:{numberValue:v.__date},userEnteredFormat:{numberFormat:{type:'DATE_TIME',pattern:'dd/MM/yyyy HH:mm:ss'}}};
  return {userEnteredValue:typeof v==='number' ? {numberValue:v} : {stringValue:String(v==null?'':v)}};
}
function append_(sh,values) { return {appendCells:{sheetId:sh.getSheetId(),rows:values.map(r=>({values:r.map(cell_)})),fields:'userEnteredValue,userEnteredFormat.numberFormat'}}; }
function update_(sh,row,col,values) { return {updateCells:{start:{sheetId:sh.getSheetId(),rowIndex:row-1,columnIndex:col},rows:values.map(r=>({values:r.map(cell_)})),fields:'userEnteredValue'}}; }
function batch_(requests) { return sheetsApi_(':batchUpdate',{requests:requests}); }
function sheetsApi_(suffix,payload) {
  // Keep atomic writes without relying on the optional global Advanced Service symbol `Sheets`.
  const url='https://sheets.googleapis.com/v4/spreadsheets/'+encodeURIComponent(CFG.SPREADSHEET_ID)+suffix;
  const options={method:payload?'post':'get',headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true};
  if(payload){options.contentType='application/json';options.payload=JSON.stringify(payload);}
  const response=UrlFetchApp.fetch(url,options);
  const status=response.getResponseCode();
  let data;
  try{data=JSON.parse(response.getContentText());}catch{throw new Error('Google Sheets chưa trả về dữ liệu hợp lệ. Vui lòng thử lại.');}
  if(status>=200&&status<300)return data;
  const apiError=data.error||{};
  const disabled=(apiError.details||[]).some(d=>d.reason==='SERVICE_DISABLED') || /has not been used|is disabled/i.test(apiError.message||'');
  if(disabled)throw new Error('Chưa bật Google Sheets API. Trong Apps Script: Services → + → Google Sheets API → Add. Sau đó chạy setup_ và cập nhật New version.');
  if(status===401 || /insufficient.*scope/i.test(apiError.message||''))throw new Error('Thiếu quyền Google. Cập nhật appsscript.json, chạy setup_ để cấp lại quyền rồi triển khai New version.');
  if(status===403)throw new Error('Google từ chối truy cập Sheet. Kiểm tra tài khoản có quyền sửa file, quyền trong appsscript.json và Web app chạy dưới Execute as: Me.');
  if(status===429 || status>=500)throw new Error('Google Sheets đang bận. Vui lòng thử lại sau vài giây; không chuyển tiền lần nữa.');
  throw new Error('Google Sheets API báo lỗi '+status+'. Quản trị cần kiểm tra cấu trúc các sheet.');
}
function text_(v) { return String(v==null?'':v).normalize('NFC').trim(); }
function json_(v) { return JSON.parse(v || '[]'); }
function iso_(n) { return new Date(n).toISOString(); }
function millis_(v) { return v ? (v instanceof Date ? v.getTime() : Date.parse(v)) : 0; }
function day_(n) { return Utilities.formatDate(new Date(n),CFG.TZ,'yyyy-MM-dd'); }
function hash_(v) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(v),Utilities.Charset.UTF_8).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join(''); }
function dateValue_(ms) {
  // Native Sheets serial in Vietnam local time, workbook time zone is Asia/Saigon.
  return {__date:(ms + 7*3600000)/86400000 + 25569};
}
function money_(value) {
  if (typeof value==='number') return Number.isSafeInteger(value) && value>0 ? value : NaN;
  let s=text_(value).replace(/\s/g,'').replace(/(?:VND|VNĐ|₫|đ)$/i,'');
  if (/^\+?\d+$/.test(s)) return safeMoney_(Number(s));
  if (/^\d{1,3}([.,])\d{3}(?:\1\d{3})*$/.test(s)) return safeMoney_(Number(s.replace(/[.,]/g,'')));
  if (/^\d+[.,]00$/.test(s)) return safeMoney_(Number(s.slice(0,-3)));
  if (/^\d{1,3}(?:\.\d{3})+,00$/.test(s) || /^\d{1,3}(?:,\d{3})+\.00$/.test(s)) return safeMoney_(Number(s.slice(0,-3).replace(/[.,]/g,'')));
  return NaN;
}
function safeMoney_(n) { return Number.isSafeInteger(n) && n>0 ? n : NaN; }
function sourceDate_(v) {
  if (v instanceof Date) return Number.isNaN(v.getTime()) ? null : v;
  if (typeof v==='number' && v>20000 && v<100000) return new Date((v-25569)*86400000-7*3600000);
  const s=text_(v);
  let m=s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) return localDate_(+m[3],+m[2],+m[1],+(m[4]||0),+(m[5]||0),+(m[6]||0));
  m=s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) return localDate_(+m[1],+m[2],+m[3],+(m[4]||0),+(m[5]||0),+(m[6]||0));
  if (/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)$/.test(s)) {
    const d=new Date(s); return Number.isNaN(d.getTime()) ? null : d;
  }
  return null;
}
function localDate_(y,m,d,h,min,sec) {
  const check=new Date(Date.UTC(y,m-1,d,h,min,sec));
  if (check.getUTCFullYear()!==y || check.getUTCMonth()!==m-1 || check.getUTCDate()!==d || h>23 || min>59 || sec>59) return null;
  return new Date(check.getTime()-7*3600000);
}
function canonicalRef_(value) {
  const refs=extractRefs_(value);
  return refs.length===1 ? refs[0] : '';
}
function extractRefs_(content) {
  const s=text_(content).toUpperCase();
  const result=new Set();

  // VIetQR/bank có thể giữ nguyên MDCONLINE1... hoặc chỉ còn ONLINE1...
  // Ví dụ thực tế: KJNH.ONLINE1F1ED451A4C0449.JSKN
  const scan = function(value) {
    const re=/(?:MDC)?ONLINE1([A-F0-9]{14})/g;
    let m;
    while ((m=re.exec(value))!==null) result.add('MDCONLINE1'+m[1]);
  };

  scan(s);
  // Một số app ngân hàng có thể chèn dấu cách / dấu chấm / dấu gạch giữa mã.
  if (!result.size) scan(s.replace(/[^A-Z0-9]/g,''));
  return Array.from(result);
}


// PNG barcode generation: local CODE128 encoder, no external barcode service.
let runtimeBarcode_;
function ticketBarcode_(code){
  code=String(code);
  if(!code||code.length>200)throw new Error('Mã vé không hợp lệ để tạo mã vạch.');
  if(!runtimeBarcode_)runtimeBarcode_=barcodeEncoder_();
  const output={};runtimeBarcode_(output,code,{format:'CODE128',displayValue:false});
  const bits=output.encodings.map(e=>e.data).join(''),scale=2,quiet=24,height=112,width=bits.length*scale+quiet*2;
  if(width>5000)throw new Error('Mã vé quá dài để tạo mã vạch email.');
  const stride=Math.ceil(width/8),row=Array(stride).fill(255);
  for(let x=quiet;x<width-quiet;x++)if(bits[Math.floor((x-quiet)/scale)]==='1')row[x>>3]&=~(128>>(x&7));
  const raw=[];for(let y=0;y<height;y++){raw.push(0);for(let x=0;x<stride;x++)raw.push(y<8||y>=height-8?255:row[x]);}
  const u32=n=>[(n>>>24)&255,(n>>>16)&255,(n>>>8)&255,n&255];
  function crc(bytes){let c=0xffffffff;for(const b of bytes){c^=b;for(let k=0;k<8;k++)c=(c>>>1)^((c&1)?0xedb88320:0);}return (c^0xffffffff)>>>0;}
  function chunk(name,data){const b=Array.from(name,c=>c.charCodeAt(0)).concat(data);return u32(data.length).concat(b,u32(crc(b)));}
  const z=[120,1];for(let p=0;p<raw.length;p+=65535){const block=raw.slice(p,p+65535),n=block.length;z.push(p+n===raw.length?1:0,n&255,n>>>8,(~n)&255,((~n)>>>8)&255);for(const b of block)z.push(b);}
  let a=1,b=0;for(const x of raw){a=(a+x)%65521;b=(b+a)%65521;}z.push(...u32(((b<<16)|a)>>>0));
  const png=[137,80,78,71,13,10,26,10].concat(chunk('IHDR',u32(width).concat(u32(height),[1,0,0,0,0])),chunk('IDAT',z),chunk('IEND',[]));
  return {width:width,blob:Utilities.newBlob(png.map(b=>b>127?b-256:b),'image/png','ve-'+code.replace(/[^A-Za-z0-9_-]/g,'_')+'.png')};
}
function barcodeEncoder_(){
  const window={};

/*! JsBarcode v3.12.1 | (c) Johan Lindell | MIT license */
!function(t){var e={};function n(r){if(e[r])return e[r].exports;var o=e[r]={i:r,l:!1,exports:{}};return t[r].call(o.exports,o,o.exports,n),o.l=!0,o.exports}n.m=t,n.c=e,n.d=function(t,e,r){n.o(t,e)||Object.defineProperty(t,e,{enumerable:!0,get:r})},n.r=function(t){"undefined"!=typeof Symbol&&Symbol.toStringTag&&Object.defineProperty(t,Symbol.toStringTag,{value:"Module"}),Object.defineProperty(t,"__esModule",{value:!0})},n.t=function(t,e){if(1&e&&(t=n(t)),8&e)return t;if(4&e&&"object"==typeof t&&t&&t.__esModule)return t;var r=Object.create(null);if(n.r(r),Object.defineProperty(r,"default",{enumerable:!0,value:t}),2&e&&"string"!=typeof t)for(var o in t)n.d(r,o,function(e){return t[e]}.bind(null,o));return r},n.n=function(t){var e=t&&t.__esModule?function(){return t.default}:function(){return t};return n.d(e,"a",e),e},n.o=function(t,e){return Object.prototype.hasOwnProperty.call(t,e)},n.p="",n(n.s=7)}([function(t,e,n){"use strict";var r;function o(t,e,n){return e in t?Object.defineProperty(t,e,{value:n,enumerable:!0,configurable:!0,writable:!0}):t[e]=n,t}Object.defineProperty(e,"__esModule",{value:!0});var i=e.SET_A=0,a=e.SET_B=1,u=e.SET_C=2,s=(e.SHIFT=98,e.START_A=103),f=e.START_B=104,c=e.START_C=105;e.MODULO=103,e.STOP=106,e.FNC1=207,e.SET_BY_CODE=(o(r={},s,i),o(r,f,a),o(r,c,u),r),e.SWAP={101:i,100:a,99:u},e.A_START_CHAR=String.fromCharCode(208),e.B_START_CHAR=String.fromCharCode(209),e.C_START_CHAR=String.fromCharCode(210),e.A_CHARS="[\0-_È-Ï]",e.B_CHARS="[ -È-Ï]",e.C_CHARS="(Ï*[0-9]{2}Ï*)",e.BARS=[11011001100,11001101100,11001100110,10010011e3,10010001100,10001001100,10011001e3,10011000100,10001100100,11001001e3,11001000100,11000100100,10110011100,10011011100,10011001110,10111001100,10011101100,10011100110,11001110010,11001011100,11001001110,11011100100,11001110100,11101101110,11101001100,11100101100,11100100110,11101100100,11100110100,11100110010,11011011e3,11011000110,11000110110,10100011e3,10001011e3,10001000110,10110001e3,10001101e3,10001100010,11010001e3,11000101e3,11000100010,10110111e3,10110001110,10001101110,10111011e3,10111000110,10001110110,11101110110,11010001110,11000101110,11011101e3,11011100010,11011101110,11101011e3,11101000110,11100010110,11101101e3,11101100010,11100011010,11101111010,11001000010,11110001010,1010011e4,10100001100,1001011e4,10010000110,10000101100,10000100110,1011001e4,10110000100,1001101e4,10011000010,10000110100,10000110010,11000010010,1100101e4,11110111010,11000010100,10001111010,10100111100,10010111100,10010011110,10111100100,10011110100,10011110010,11110100100,11110010100,11110010010,11011011110,11011110110,11110110110,10101111e3,10100011110,10001011110,10111101e3,10111100010,11110101e3,11110100010,10111011110,10111101110,11101011110,11110101110,11010000100,1101001e4,11010011100,1100011101011]},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(11),a=(r=i)&&r.__esModule?r:{default:r},u=n(0);var s=function(t){function e(t,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e);var r=function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t.substring(1),n));return r.bytes=t.split("").map((function(t){return t.charCodeAt(0)})),r}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return/^[\x00-\x7F\xC8-\xD3]+$/.test(this.data)}},{key:"encode",value:function(){var t=this.bytes,n=t.shift()-105,r=u.SET_BY_CODE[n];if(void 0===r)throw new RangeError("The encoding does not start with a start character.");!0===this.shouldEncodeAsEan128()&&t.unshift(u.FNC1);var o=e.next(t,1,r);return{text:this.text===this.data?this.text.replace(/[^\x20-\x7E]/g,""):this.text,data:e.getBar(n)+o.result+e.getBar((o.checksum+n)%u.MODULO)+e.getBar(u.STOP)}}},{key:"shouldEncodeAsEan128",value:function(){var t=this.options.ean128||!1;return"string"==typeof t&&(t="true"===t.toLowerCase()),t}}],[{key:"getBar",value:function(t){return u.BARS[t]?u.BARS[t].toString():""}},{key:"correctIndex",value:function(t,e){if(e===u.SET_A){var n=t.shift();return n<32?n+64:n-32}return e===u.SET_B?t.shift()-32:10*(t.shift()-48)+t.shift()-48}},{key:"next",value:function(t,n,r){if(!t.length)return{result:"",checksum:0};var o=void 0,i=void 0;if(t[0]>=200){i=t.shift()-105;var a=u.SWAP[i];void 0!==a?o=e.next(t,n+1,a):(r!==u.SET_A&&r!==u.SET_B||i!==u.SHIFT||(t[0]=r===u.SET_A?t[0]>95?t[0]-96:t[0]:t[0]<32?t[0]+96:t[0]),o=e.next(t,n+1,r))}else i=e.correctIndex(t,r),o=e.next(t,n+1,r);var s=i*n;return{result:e.getBar(i)+o.result,checksum:s+o.checksum}}}]),e}(a.default);e.default=s},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=Object.assign||function(t){for(var e=1;e<arguments.length;e++){var n=arguments[e];for(var r in n)Object.prototype.hasOwnProperty.call(n,r)&&(t[r]=n[r])}return t};e.default=function(t,e){return r({},t,e)}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.default=function(t){var e=["width","height","textMargin","fontSize","margin","marginTop","marginBottom","marginLeft","marginRight"];for(var n in e)e.hasOwnProperty(n)&&(n=e[n],"string"==typeof t[n]&&(t[n]=parseInt(t[n],10)));"string"==typeof t.displayValue&&(t.displayValue="false"!=t.displayValue);return t}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r={width:2,height:100,format:"auto",displayValue:!0,fontOptions:"",font:"monospace",text:void 0,textAlign:"center",textPosition:"bottom",textMargin:2,fontSize:20,background:"#ffffff",lineColor:"#000000",margin:10,marginTop:void 0,marginBottom:void 0,marginLeft:void 0,marginRight:void 0,valid:function(){}};e.default=r},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.getTotalWidthOfEncodings=e.calculateEncodingAttributes=e.getBarcodePadding=e.getEncodingHeight=e.getMaximumHeightOfEncodings=void 0;var r,o=n(2),i=(r=o)&&r.__esModule?r:{default:r};function a(t,e){return e.height+(e.displayValue&&t.text.length>0?e.fontSize+e.textMargin:0)+e.marginTop+e.marginBottom}function u(t,e,n){if(n.displayValue&&e<t){if("center"==n.textAlign)return Math.floor((t-e)/2);if("left"==n.textAlign)return 0;if("right"==n.textAlign)return Math.floor(t-e)}return 0}function s(t,e,n){var r;if(n)r=n;else{if("undefined"==typeof document)return 0;r=document.createElement("canvas").getContext("2d")}r.font=e.fontOptions+" "+e.fontSize+"px "+e.font;var o=r.measureText(t);return o?o.width:0}e.getMaximumHeightOfEncodings=function(t){for(var e=0,n=0;n<t.length;n++)t[n].height>e&&(e=t[n].height);return e},e.getEncodingHeight=a,e.getBarcodePadding=u,e.calculateEncodingAttributes=function(t,e,n){for(var r=0;r<t.length;r++){var o,f=t[r],c=(0,i.default)(e,f.options);o=c.displayValue?s(f.text,c,n):0;var l=f.data.length*c.width;f.width=Math.ceil(Math.max(o,l)),f.height=a(f,c),f.barcodePadding=u(o,l,c)}},e.getTotalWidthOfEncodings=function(t){for(var e=0,n=0;n<t.length;n++)e+=t[n].width;return e}},function(t,e,n){"use strict";function r(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}function o(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}function i(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}Object.defineProperty(e,"__esModule",{value:!0});var a=function(t){function e(t,n){r(this,e);var i=o(this,(e.__proto__||Object.getPrototypeOf(e)).call(this));return i.name="InvalidInputException",i.symbology=t,i.input=n,i.message='"'+i.input+'" is not a valid input for '+i.symbology,i}return i(e,Error),e}(),u=function(t){function e(){r(this,e);var t=o(this,(e.__proto__||Object.getPrototypeOf(e)).call(this));return t.name="InvalidElementException",t.message="Not supported type to render on",t}return i(e,Error),e}(),s=function(t){function e(){r(this,e);var t=o(this,(e.__proto__||Object.getPrototypeOf(e)).call(this));return t.name="NoElementException",t.message="No element to render on.",t}return i(e,Error),e}();e.InvalidInputException=a,e.InvalidElementException=u,e.NoElementException=s},function(t,e,n){"use strict";var r=d(n(8)),o=d(n(2)),i=d(n(16)),a=d(n(17)),u=d(n(18)),s=d(n(3)),f=d(n(24)),c=n(6),l=d(n(4));function d(t){return t&&t.__esModule?t:{default:t}}var p=function(){},h=function(t,e,n){var r=new p;if(void 0===t)throw Error("No element to render on was provided.");return r._renderProperties=(0,u.default)(t),r._encodings=[],r._options=l.default,r._errorHandler=new f.default(r),void 0!==e&&((n=n||{}).format||(n.format=b()),r.options(n)[n.format](e,n).render()),r};for(var v in h.getModule=function(t){return r.default[t]},r.default)r.default.hasOwnProperty(v)&&g(r.default,v);function g(t,e){p.prototype[e]=p.prototype[e.toUpperCase()]=p.prototype[e.toLowerCase()]=function(n,r){var i=this;return i._errorHandler.wrapBarcodeCall((function(){r.text=void 0===r.text?void 0:""+r.text;var a=(0,o.default)(i._options,r);a=(0,s.default)(a);var u=t[e],f=y(n,u,a);return i._encodings.push(f),i}))}}function y(t,e,n){var r=new e(t=""+t,n);if(!r.valid())throw new c.InvalidInputException(r.constructor.name,t);var a=r.encode();a=(0,i.default)(a);for(var u=0;u<a.length;u++)a[u].options=(0,o.default)(n,a[u].options);return a}function b(){return r.default.CODE128?"CODE128":Object.keys(r.default)[0]}function _(t,e,n){e=(0,i.default)(e);for(var r=0;r<e.length;r++)e[r].options=(0,o.default)(n,e[r].options),(0,a.default)(e[r].options);(0,a.default)(n),new(0,t.renderer)(t.element,e,n).render(),t.afterRender&&t.afterRender()}p.prototype.options=function(t){return this._options=(0,o.default)(this._options,t),this},p.prototype.blank=function(t){var e=new Array(t+1).join("0");return this._encodings.push({data:e}),this},p.prototype.init=function(){var t;if(this._renderProperties)for(var e in Array.isArray(this._renderProperties)||(this._renderProperties=[this._renderProperties]),this._renderProperties){t=this._renderProperties[e];var n=(0,o.default)(this._options,t.options);"auto"==n.format&&(n.format=b()),this._errorHandler.wrapBarcodeCall((function(){var e=y(n.value,r.default[n.format.toUpperCase()],n);_(t,e,n)}))}},p.prototype.render=function(){if(!this._renderProperties)throw new c.NoElementException;if(Array.isArray(this._renderProperties))for(var t=0;t<this._renderProperties.length;t++)_(this._renderProperties[t],this._encodings,this._options);else _(this._renderProperties,this._encodings,this._options);return this},p.prototype._defaults=l.default,"undefined"!=typeof window&&(window.JsBarcode=h),"undefined"!=typeof jQuery&&(jQuery.fn.JsBarcode=function(t,e){var n=[];return jQuery(this).each((function(){n.push(this)})),h(n,t,e)}),t.exports=h},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=n(9);e.default={CODE128:r.CODE128,CODE128A:r.CODE128A,CODE128B:r.CODE128B,CODE128C:r.CODE128C}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.CODE128C=e.CODE128B=e.CODE128A=e.CODE128=void 0;var r=u(n(10)),o=u(n(13)),i=u(n(14)),a=u(n(15));function u(t){return t&&t.__esModule?t:{default:t}}e.CODE128=r.default,e.CODE128A=o.default,e.CODE128B=i.default,e.CODE128C=a.default},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=i(n(1)),o=i(n(12));function i(t){return t&&t.__esModule?t:{default:t}}function a(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}var u=function(t){function e(t,n){if(function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),/^[\x00-\x7F\xC8-\xD3]+$/.test(t))var r=a(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,(0,o.default)(t),n));else r=a(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,t,n));return a(r)}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),e}(r.default);e.default=u},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});e.default=function t(e,n){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.data=e,this.text=n.text||e,this.options=n}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=n(0),o=function(t){return t.match(new RegExp("^"+r.A_CHARS+"*"))[0].length},i=function(t){return t.match(new RegExp("^"+r.B_CHARS+"*"))[0].length},a=function(t){return t.match(new RegExp("^"+r.C_CHARS+"*"))[0]};function u(t,e){var n=e?r.A_CHARS:r.B_CHARS,o=t.match(new RegExp("^("+n+"+?)(([0-9]{2}){2,})([^0-9]|$)"));if(o)return o[1]+String.fromCharCode(204)+s(t.substring(o[1].length));var i=t.match(new RegExp("^"+n+"+"))[0];return i.length===t.length?t:i+String.fromCharCode(e?205:206)+u(t.substring(i.length),!e)}function s(t){var e=a(t),n=e.length;if(n===t.length)return t;t=t.substring(n);var r=o(t)>=i(t);return e+String.fromCharCode(r?206:205)+u(t,r)}e.default=function(t){var e=void 0;if(a(t).length>=2)e=r.C_START_CHAR+s(t);else{var n=o(t)>i(t);e=(n?r.A_START_CHAR:r.B_START_CHAR)+u(t,n)}return e.replace(/[\xCD\xCE]([^])[\xCD\xCE]/,(function(t,e){return String.fromCharCode(203)+e}))}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(1),a=(r=i)&&r.__esModule?r:{default:r},u=n(0);var s=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,u.A_START_CHAR+t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return new RegExp("^"+u.A_CHARS+"+$").test(this.data)}}]),e}(a.default);e.default=s},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(1),a=(r=i)&&r.__esModule?r:{default:r},u=n(0);var s=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,u.B_START_CHAR+t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return new RegExp("^"+u.B_CHARS+"+$").test(this.data)}}]),e}(a.default);e.default=s},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(1),a=(r=i)&&r.__esModule?r:{default:r},u=n(0);var s=function(t){function e(t,n){return function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,e),function(t,e){if(!t)throw new ReferenceError("this hasn't been initialised - super() hasn't been called");return!e||"object"!=typeof e&&"function"!=typeof e?t:e}(this,(e.__proto__||Object.getPrototypeOf(e)).call(this,u.C_START_CHAR+t,n))}return function(t,e){if("function"!=typeof e&&null!==e)throw new TypeError("Super expression must either be null or a function, not "+typeof e);t.prototype=Object.create(e&&e.prototype,{constructor:{value:t,enumerable:!1,writable:!0,configurable:!0}}),e&&(Object.setPrototypeOf?Object.setPrototypeOf(t,e):t.__proto__=e)}(e,t),o(e,[{key:"valid",value:function(){return new RegExp("^"+u.C_CHARS+"+$").test(this.data)}}]),e}(a.default);e.default=s},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.default=function(t){var e=[];return function t(n){if(Array.isArray(n))for(var r=0;r<n.length;r++)t(n[r]);else n.text=n.text||"",n.data=n.data||"",e.push(n)}(t),e}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0}),e.default=function(t){return t.marginTop=t.marginTop||t.margin,t.marginBottom=t.marginBottom||t.margin,t.marginRight=t.marginRight||t.margin,t.marginLeft=t.marginLeft||t.margin,t}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r="function"==typeof Symbol&&"symbol"==typeof Symbol.iterator?function(t){return typeof t}:function(t){return t&&"function"==typeof Symbol&&t.constructor===Symbol&&t!==Symbol.prototype?"symbol":typeof t},o=u(n(19)),i=u(n(20)),a=n(6);function u(t){return t&&t.__esModule?t:{default:t}}function s(t){if("string"==typeof t)return function(t){var e=document.querySelectorAll(t);if(0===e.length)return;for(var n=[],r=0;r<e.length;r++)n.push(s(e[r]));return n}(t);if(Array.isArray(t)){for(var e=[],n=0;n<t.length;n++)e.push(s(t[n]));return e}if("undefined"!=typeof HTMLCanvasElement&&t instanceof HTMLImageElement)return u=t,{element:f=document.createElement("canvas"),options:(0,o.default)(u),renderer:i.default.CanvasRenderer,afterRender:function(){u.setAttribute("src",f.toDataURL())}};if(t&&t.nodeName&&"svg"===t.nodeName.toLowerCase()||"undefined"!=typeof SVGElement&&t instanceof SVGElement)return{element:t,options:(0,o.default)(t),renderer:i.default.SVGRenderer};if("undefined"!=typeof HTMLCanvasElement&&t instanceof HTMLCanvasElement)return{element:t,options:(0,o.default)(t),renderer:i.default.CanvasRenderer};if(t&&t.getContext)return{element:t,renderer:i.default.CanvasRenderer};if(t&&"object"===(void 0===t?"undefined":r(t))&&!t.nodeName)return{element:t,renderer:i.default.ObjectRenderer};throw new a.InvalidElementException;var u,f}e.default=s},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=i(n(3)),o=i(n(4));function i(t){return t&&t.__esModule?t:{default:t}}e.default=function(t){var e={};for(var n in o.default)o.default.hasOwnProperty(n)&&(t.hasAttribute("jsbarcode-"+n.toLowerCase())&&(e[n]=t.getAttribute("jsbarcode-"+n.toLowerCase())),t.hasAttribute("data-"+n.toLowerCase())&&(e[n]=t.getAttribute("data-"+n.toLowerCase())));return e.value=t.getAttribute("jsbarcode-value")||t.getAttribute("data-value"),e=(0,r.default)(e)}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=a(n(21)),o=a(n(22)),i=a(n(23));function a(t){return t&&t.__esModule?t:{default:t}}e.default={CanvasRenderer:r.default,SVGRenderer:o.default,ObjectRenderer:i.default}},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(2),a=(r=i)&&r.__esModule?r:{default:r},u=n(5);var s=function(){function t(e,n,r){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.canvas=e,this.encodings=n,this.options=r}return o(t,[{key:"render",value:function(){if(!this.canvas.getContext)throw new Error("The browser does not support canvas.");this.prepareCanvas();for(var t=0;t<this.encodings.length;t++){var e=(0,a.default)(this.options,this.encodings[t].options);this.drawCanvasBarcode(e,this.encodings[t]),this.drawCanvasText(e,this.encodings[t]),this.moveCanvasDrawing(this.encodings[t])}this.restoreCanvas()}},{key:"prepareCanvas",value:function(){var t=this.canvas.getContext("2d");t.save(),(0,u.calculateEncodingAttributes)(this.encodings,this.options,t);var e=(0,u.getTotalWidthOfEncodings)(this.encodings),n=(0,u.getMaximumHeightOfEncodings)(this.encodings);this.canvas.width=e+this.options.marginLeft+this.options.marginRight,this.canvas.height=n,t.clearRect(0,0,this.canvas.width,this.canvas.height),this.options.background&&(t.fillStyle=this.options.background,t.fillRect(0,0,this.canvas.width,this.canvas.height)),t.translate(this.options.marginLeft,0)}},{key:"drawCanvasBarcode",value:function(t,e){var n,r=this.canvas.getContext("2d"),o=e.data;n="top"==t.textPosition?t.marginTop+t.fontSize+t.textMargin:t.marginTop,r.fillStyle=t.lineColor;for(var i=0;i<o.length;i++){var a=i*t.width+e.barcodePadding;"1"===o[i]?r.fillRect(a,n,t.width,t.height):o[i]&&r.fillRect(a,n,t.width,t.height*o[i])}}},{key:"drawCanvasText",value:function(t,e){var n,r,o=this.canvas.getContext("2d"),i=t.fontOptions+" "+t.fontSize+"px "+t.font;t.displayValue&&(r="top"==t.textPosition?t.marginTop+t.fontSize-t.textMargin:t.height+t.textMargin+t.marginTop+t.fontSize,o.font=i,"left"==t.textAlign||e.barcodePadding>0?(n=0,o.textAlign="left"):"right"==t.textAlign?(n=e.width-1,o.textAlign="right"):(n=e.width/2,o.textAlign="center"),o.fillText(e.text,n,r))}},{key:"moveCanvasDrawing",value:function(t){this.canvas.getContext("2d").translate(t.width,0)}},{key:"restoreCanvas",value:function(){this.canvas.getContext("2d").restore()}}]),t}();e.default=s},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r,o=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}(),i=n(2),a=(r=i)&&r.__esModule?r:{default:r},u=n(5);var s="http://www.w3.org/2000/svg",f=function(){function t(e,n,r){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.svg=e,this.encodings=n,this.options=r,this.document=r.xmlDocument||document}return o(t,[{key:"render",value:function(){var t=this.options.marginLeft;this.prepareSVG();for(var e=0;e<this.encodings.length;e++){var n=this.encodings[e],r=(0,a.default)(this.options,n.options),o=this.createGroup(t,r.marginTop,this.svg);this.setGroupOptions(o,r),this.drawSvgBarcode(o,r,n),this.drawSVGText(o,r,n),t+=n.width}}},{key:"prepareSVG",value:function(){for(;this.svg.firstChild;)this.svg.removeChild(this.svg.firstChild);(0,u.calculateEncodingAttributes)(this.encodings,this.options);var t=(0,u.getTotalWidthOfEncodings)(this.encodings),e=(0,u.getMaximumHeightOfEncodings)(this.encodings),n=t+this.options.marginLeft+this.options.marginRight;this.setSvgAttributes(n,e),this.options.background&&this.drawRect(0,0,n,e,this.svg).setAttribute("style","fill:"+this.options.background+";")}},{key:"drawSvgBarcode",value:function(t,e,n){var r,o=n.data;r="top"==e.textPosition?e.fontSize+e.textMargin:0;for(var i=0,a=0,u=0;u<o.length;u++)a=u*e.width+n.barcodePadding,"1"===o[u]?i++:i>0&&(this.drawRect(a-e.width*i,r,e.width*i,e.height,t),i=0);i>0&&this.drawRect(a-e.width*(i-1),r,e.width*i,e.height,t)}},{key:"drawSVGText",value:function(t,e,n){var r,o,i=this.document.createElementNS(s,"text");e.displayValue&&(i.setAttribute("style","font:"+e.fontOptions+" "+e.fontSize+"px "+e.font),o="top"==e.textPosition?e.fontSize-e.textMargin:e.height+e.textMargin+e.fontSize,"left"==e.textAlign||n.barcodePadding>0?(r=0,i.setAttribute("text-anchor","start")):"right"==e.textAlign?(r=n.width-1,i.setAttribute("text-anchor","end")):(r=n.width/2,i.setAttribute("text-anchor","middle")),i.setAttribute("x",r),i.setAttribute("y",o),i.appendChild(this.document.createTextNode(n.text)),t.appendChild(i))}},{key:"setSvgAttributes",value:function(t,e){var n=this.svg;n.setAttribute("width",t+"px"),n.setAttribute("height",e+"px"),n.setAttribute("x","0px"),n.setAttribute("y","0px"),n.setAttribute("viewBox","0 0 "+t+" "+e),n.setAttribute("xmlns",s),n.setAttribute("version","1.1"),n.setAttribute("style","transform: translate(0,0)")}},{key:"createGroup",value:function(t,e,n){var r=this.document.createElementNS(s,"g");return r.setAttribute("transform","translate("+t+", "+e+")"),n.appendChild(r),r}},{key:"setGroupOptions",value:function(t,e){t.setAttribute("style","fill:"+e.lineColor+";")}},{key:"drawRect",value:function(t,e,n,r,o){var i=this.document.createElementNS(s,"rect");return i.setAttribute("x",t),i.setAttribute("y",e),i.setAttribute("width",n),i.setAttribute("height",r),o.appendChild(i),i}}]),t}();e.default=f},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}();var o=function(){function t(e,n,r){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.object=e,this.encodings=n,this.options=r}return r(t,[{key:"render",value:function(){this.object.encodings=this.encodings}}]),t}();e.default=o},function(t,e,n){"use strict";Object.defineProperty(e,"__esModule",{value:!0});var r=function(){function t(t,e){for(var n=0;n<e.length;n++){var r=e[n];r.enumerable=r.enumerable||!1,r.configurable=!0,"value"in r&&(r.writable=!0),Object.defineProperty(t,r.key,r)}}return function(e,n,r){return n&&t(e.prototype,n),r&&t(e,r),e}}();var o=function(){function t(e){!function(t,e){if(!(t instanceof e))throw new TypeError("Cannot call a class as a function")}(this,t),this.api=e}return r(t,[{key:"handleCatch",value:function(t){if("InvalidInputException"!==t.name)throw t;if(this.api._options.valid===this.api._defaults.valid)throw t.message;this.api._options.valid(!1),this.api.render=function(){}}},{key:"wrapBarcodeCall",value:function(t){try{var e=t.apply(void 0,arguments);return this.api._options.valid(!0),e}catch(t){return this.handleCatch(t),this.api}}}]),t}();e.default=o}]);

  return window.JsBarcode;
}
