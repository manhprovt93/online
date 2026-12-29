// Worker: nhận yêu cầu từ trang đặt vé và chuyển tiếp sang Apps Script.
// Số tham số của từng hàm được phép gọi.
const FUNCTIONS = {
  getCatalog: 0, createOrder: 1, activateOrder: 2, getOrder: 2,
  cancelOrder: 2, getRequestOrder: 2, getMyTickets: 1, getPaymentQr: 2,
};
const MAX_BODY = 4096;

function reply(status, body) {
  return new Response(JSON.stringify(body), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store',
      'X-Content-Type-Options': 'nosniff',
    },
  });
}
const fail = (status, error) => reply(status, { ok: false, error });

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (url.pathname !== '/api/rpc') return env.ASSETS.fetch(request);
    if (request.method !== 'POST') return fail(405, 'Phương thức không được hỗ trợ.');
    const origin = request.headers.get('Origin');
    if (origin && origin !== url.origin) return fail(403, 'Nguồn truy cập không hợp lệ.');
    if (!(request.headers.get('Content-Type') || '').startsWith('application/json')) return fail(415, 'Dữ liệu không hợp lệ.');
    if (!env.APPS_SCRIPT_URL || !env.API_SECRET) return fail(500, 'Máy chủ chưa được cấu hình.');

    let input;
    try {
      const text = await request.text();
      if (text.length > MAX_BODY) return fail(413, 'Dữ liệu quá lớn.');
      input = JSON.parse(text);
    } catch {
      return fail(400, 'Dữ liệu không hợp lệ.');
    }
    const { fn, args } = input || {};
    if (!Object.hasOwn(FUNCTIONS, fn) || !Array.isArray(args) || args.length !== FUNCTIONS[fn]) {
      return fail(400, 'Yêu cầu không được hỗ trợ.');
    }

    try {
      // Apps Script trả 302 sang googleusercontent.com; fetch tự đi theo.
      const upstream = await fetch(env.APPS_SCRIPT_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ secret: env.API_SECRET, fn, args }),
        redirect: 'follow',
        signal: AbortSignal.timeout(70000),
      });
      const data = await upstream.json(); // Trang lỗi/đăng nhập là HTML, sẽ rơi xuống catch.
      if (!upstream.ok || typeof data.ok !== 'boolean') throw new Error('bad upstream');
      return reply(200, data);
    } catch (error) {
      console.error('Apps Script:', fn, String((error && error.message) || error));
      return fail(502, 'Chưa kết nối được hệ thống đặt vé. Vui lòng thử lại.');
    }
  },
};
