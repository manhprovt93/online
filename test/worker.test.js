import test from 'node:test';
import assert from 'node:assert/strict';
import worker from '../src/index.js';

const env = { APPS_SCRIPT_URL: 'https://example.test/exec', API_SECRET: 's3cret', ASSETS: { fetch: async () => new Response('page') } };
const call = (body, headers = {}) => worker.fetch(new Request('https://online.test/api/rpc', {
  method: 'POST', headers: { 'Content-Type': 'application/json', ...headers }, body: JSON.stringify(body),
}), env);

test('chuyển tiếp hàm hợp lệ kèm bí mật', async (t) => {
  t.mock.method(globalThis, 'fetch', async (url, init) => {
    assert.deepEqual(JSON.parse(init.body), { secret: 's3cret', fn: 'getCatalog', args: [] });
    return Response.json({ ok: true, result: { products: [] } });
  });
  const res = await call({ fn: 'getCatalog', args: [] });
  assert.deepEqual(await res.json(), { ok: true, result: { products: [] } });
});

test('chặn hàm lạ, sai số tham số, nguồn khác', async (t) => {
  const upstream = t.mock.method(globalThis, 'fetch', async () => Response.json({ ok: true }));
  assert.equal((await call({ fn: 'setup_', args: [] })).status, 400);
  assert.equal((await call({ fn: 'getOrder', args: [] })).status, 400);
  assert.equal((await call({ fn: 'getCatalog', args: [] }, { Origin: 'https://evil.test' })).status, 403);
  assert.equal(upstream.mock.callCount(), 0);
});

test('trang HTML từ Google thành lỗi 502', async (t) => {
  t.mock.method(globalThis, 'fetch', async () => new Response('<html>Sign in</html>'));
  t.mock.method(console, 'error', () => {});
  assert.equal((await call({ fn: 'getCatalog', args: [] })).status, 502);
});
