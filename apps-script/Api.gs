/** Cổng API cho Cloudflare Worker. Đặt cạnh Code.gs trong cùng dự án Apps Script. */
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (_) { return apiReply_({ok:false, error:'Dữ liệu không hợp lệ.'}); }
  const secret = PropertiesService.getScriptProperties().getProperty('API_SECRET');
  if (!secret || !body || body.secret !== secret) return apiReply_({ok:false, error:'Không có quyền truy cập.'});
  const functions = {
    getCatalog:getCatalog, createOrder:createOrder, activateOrder:activateOrder, getOrder:getOrder,
    cancelOrder:cancelOrder, getRequestOrder:getRequestOrder, getMyTickets:getMyTickets, getPaymentQr:getPaymentQr, deliverEmail:deliverEmail, getReferral:getReferral
  };
  if (!Object.prototype.hasOwnProperty.call(functions, body.fn) || !Array.isArray(body.args)) {
    return apiReply_({ok:false, error:'Yêu cầu không được hỗ trợ.'});
  }
  try {
    return apiReply_({ok:true, result:functions[body.fn].apply(null, body.args)});
  } catch (err) {
    console.error(body.fn + ': ' + String(err && err.message || err));
    return apiReply_({ok:false, error:String(err && err.message || 'Có lỗi xảy ra.')});
  }
}
function apiReply_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
