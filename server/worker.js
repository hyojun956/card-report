// 모바일 연동 중계 서버(Cloudflare Worker + D1). 암호문만 보관하고, 푸는 열쇠는 받지 않는다
const MAX = 1000000; // shortcut: D1 한 칸은 2MB까지, 여러 카드사를 받게 되면 달마다 나눠 저장한다
const LIMIT = 1000; // shortcut: 무료 용량을 지키는 전체 연동 수, 이용자가 늘면 올린다
const HEAD = { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Methods': 'GET, PUT, DELETE', 'Access-Control-Allow-Headers': 'Authorization, X-Ver', 'Access-Control-Expose-Headers': 'X-Ver', 'Access-Control-Max-Age': '86400', 'Cache-Control': 'no-store' };
const reply = (status, ver, body = null) => new Response(body, { status, headers: ver ? { ...HEAD, 'X-Ver': String(ver), 'Content-Type': 'application/octet-stream' } : HEAD });

export default {
  async fetch(req, env) {
    if (req.method === 'OPTIONS') return reply(204);
    if (new URL(req.url).pathname !== '/doc') return reply(404);
    const token = /^Bearer ([\w-]{43})$/.exec(req.headers.get('Authorization') || '')?.[1], ver = Number(req.headers.get('X-Ver') || 0);
    if (!token || !Number.isSafeInteger(ver) || ver < 0) return reply(400);
    const id = [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(token)))].map((b) => b.toString(16).padStart(2, '0')).join('');
    const find = () => env.DB.prepare('SELECT ver FROM docs WHERE id = ?').bind(id).first();
    if (req.method === 'GET') {
      const row = await find();
      if (!row) return reply(410);
      if (row.ver === ver) return reply(204, ver);
      const full = await env.DB.prepare('SELECT ver, data FROM docs WHERE id = ?').bind(id).first();
      return full ? reply(200, full.ver, new Uint8Array(full.data)) : reply(410);
    }
    if (req.method === 'PUT') {
      if (Number(req.headers.get('Content-Length') || 0) > MAX) return reply(413);
      const data = await req.arrayBuffer();
      if (!data.byteLength) return reply(400);
      if (data.byteLength > MAX) return reply(413);
      // 그사이 다른 기기가 바꿨으면 쓰지 않는다
      const done = ver
        ? await env.DB.prepare('UPDATE docs SET ver = ver + 1, data = ?, at = ? WHERE id = ? AND ver = ?').bind(data, Date.now(), id, ver).run()
        : await env.DB.prepare('INSERT OR IGNORE INTO docs SELECT ?, 1, ?, ? WHERE (SELECT count(*) FROM docs) < ?').bind(id, data, Date.now(), LIMIT).run();
      if (done.meta.changes) return reply(204, ver + 1);
      return (await find()) ? reply(412) : reply(ver ? 410 : 507);
    }
    if (req.method === 'DELETE') { await env.DB.prepare('DELETE FROM docs WHERE id = ?').bind(id).run(); return reply(204); }
    return reply(405);
  },
};
