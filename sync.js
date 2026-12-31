// PC와 휴대폰 맞추기. 두 기기가 같은 코드를 쓰고, 저장과 화면은 host가 맡는다
// 값마다 [바꾼 시각, 값]을 두고 나중에 바꾼 것을 따른다. 지운 값은 null로 남긴다
const SYNC_URL = 'https://card-report-sync.cardreport.workers.dev';
const LINK = 'https://hyojun956.github.io/card-report/web/#link=';
const linkOf = (text) => (text.startsWith(LINK) && /^[\w-]{43}$/.exec(text.slice(LINK.length))?.[0]) || '';
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const flatten = ({ files, cats, moved, out, off }) => Object.fromEntries([
  ...files.map((f) => ['f:' + f.ym, [f.name, f.fee, f.rows.map((r) => [r.md, r.name, r.kind, r.amt, r.ben, r.chk ? 1 : 0, r.no])]]),
  ...cats.map((c) => ['c:' + c.id, [c.name, c.fixed ? 1 : 0]]), ...Object.entries(moved).map(([k, v]) => ['m:' + k, v]),
  ...Object.entries(out).map(([k, v]) => ['o:' + k, v ? 1 : 0]), ...off.map((ym) => ['x:' + ym, 1])]);
// 지난번과 달라진 값에 시각을 붙인다
const stamp = (doc, now, t) => {
  const next = { ...doc }, put = (k, v) => { next[k] = [Math.max(t, (doc[k]?.[0] || 0) + 1), v]; }, gone = Object.keys(doc).filter((k) => doc[k][1] !== null && !(k in now));
  for (const k in now) if (!same(doc[k]?.[1], now[k])) put(k, now[k]);
  // 명세서와 가맹점 분류는 앱에서 지우는 기능이 없다. 까닭 없이 사라졌으면 저장 파일이 상한 것이라 상대 기기에서 지우지 않고 되살린다
  const lost = gone.some((k) => /^[mo]:/.test(k));
  for (const k of gone) if (k.startsWith('f:') ? Object.keys(now).some((x) => x.startsWith('f:') && !same(doc[x]?.[1], now[x]) && same(now[x][2], doc[k][1][2])) : /^[cx]:/.test(k) && !lost) put(k, null);
  return next;
};
const mergeDocs = (a, b) => { const out = { ...a }; for (const k in b) if (!a[k] || b[k][0] > a[k][0] || (b[k][0] === a[k][0] && JSON.stringify(b[k][1]) > JSON.stringify(a[k][1]))) out[k] = b[k]; return out; };
// 처음 연결할 때 두 기기에 따로 만든 같은 이름의 분류를 하나로 합친다
const joinCats = (doc) => {
  const out = { ...doc }, keep = {}, bump = (k, v) => { out[k] = [out[k][0] + 1, v]; };
  for (const k of Object.keys(doc).filter((k) => k.startsWith('c:') && doc[k][1]).sort((a, b) => doc[b][0] - doc[a][0] || (a < b ? -1 : 1))) {
    const name = doc[k][1][0].trim(); if (!keep[name]) { keep[name] = k; continue; }
    bump(k, null); for (const m in doc) if (m.startsWith('m:') && doc[m][1] === k.slice(2)) bump(m, keep[name].slice(2));
  }
  return out;
};
const goodDoc = (doc) => {
  const str = (v) => typeof v === 'string', num = Number.isFinite, ym = (k) => /^20\d\d-(0[1-9]|1[0-2])$/.test(k), bit = (v) => v === 0 || v === 1;
  const row = (r) => Array.isArray(r) && /^\d\d-\d\d$/.test(r[0]) && str(r[1]) && str(r[2]) && num(r[3]) && num(r[4]) && bit(r[5]) && num(r[6]);
  const ok = { f: (k, v) => ym(k) && Array.isArray(v) && str(v[0]) && num(v[1]) && Array.isArray(v[2]) && v[2].length > 0 && v[2].every(row), c: (k, v) => k && Array.isArray(v) && str(v[0]) && bit(v[1]), m: (k, v) => str(v), o: (k, v) => bit(v), x: (k, v) => ym(k) && bit(v) };
  return doc && typeof doc === 'object' && Object.entries(doc).every(([k, e]) => Array.isArray(e) && num(e[0]) && (!ok[k[0]] || k[1] !== ':' || e[1] === null || ok[k[0]](k.slice(2), e[1])));
};
// 맞춘 결과에서 이 기기와 다른 값만 골라 원래 모양으로 바꾼다
const changes = (doc, now) => {
  const p = { files: {}, cats: {}, moved: {}, out: {}, off: {} }, to = { f: 'files', c: 'cats', m: 'moved', o: 'out', x: 'off' }; let n = 0;
  for (const k in doc) {
    const v = doc[k][1], kind = to[k[0]]; if (!kind || k[1] !== ':' || (v === null ? !(k in now) : same(v, now[k]))) continue;
    p[kind][k.slice(2)] = v === null || kind === 'moved' ? v : kind === 'files' ? { name: v[0], fee: v[1], rows: v[2].map(([md, name, kind, amt, ben, chk, no]) => ({ md, name, kind, amt, ben, chk: !!chk, no })) } : kind === 'cats' ? { name: v[0], fixed: !!v[1] } : !!v; n++;
  }
  return n ? p : null;
};
const patchSettings = (s, p) => {
  const moved = { ...s.moved, ...p.moved }, out = { ...s.out, ...p.out }; for (const k in p.moved) if (p.moved[k] === null) delete moved[k]; for (const k in p.out) if (p.out[k] === null) delete out[k];
  const cats = s.cats.filter((c) => p.cats[c.id] !== null).map((c) => (p.cats[c.id] ? { ...c, ...p.cats[c.id] } : c)), fresh = Object.keys(p.cats).filter((id) => p.cats[id] && !s.cats.some((c) => c.id === id)).sort();
  return { cats: [...cats, ...fresh.map((id) => ({ id, ...p.cats[id] }))], moved, out, off: [...new Set([...s.off.filter((m) => !(m in p.off)), ...Object.keys(p.off).filter((m) => p.off[m])])] };
};
const b64 = (u) => btoa(String.fromCharCode(...u)).replaceAll('+', '-').replaceAll('/', '_').replace(/=+$/, ''), unb64 = (t) => Uint8Array.from(atob(t.replaceAll('-', '+').replaceAll('_', '/')), (c) => c.charCodeAt(0));
const keysOf = async (secret) => {
  const base = await crypto.subtle.importKey('raw', unb64(secret), 'HKDF', false, ['deriveBits', 'deriveKey']), how = (info) => ({ name: 'HKDF', hash: 'SHA-256', salt: new Uint8Array(), info: new TextEncoder().encode(info) });
  return { token: b64(new Uint8Array(await crypto.subtle.deriveBits(how('auth'), base, 256))), aes: await crypto.subtle.deriveKey(how('data'), base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']) };
};
const OFFLINE = '서버에 연결하지 못했습니다. 인터넷이 되면 다시 맞춥니다.';
class SyncError extends Error {}
// host: read() 이 기기의 값, apply(바뀐 값) 저장되면 true, load()/store(rec) 연동 정보, show() 화면 다시 그리기, gone 끊겼을 때 안내
class Sync {
  rec = null; note = ''; busy = false; line = Promise.resolve(); fastTo = 0;
  constructor(host) { this.host = host; }
  get phase() { return !this.rec ? 'off' : this.rec.wait ? 'wait' : 'on'; }
  async start() {
    this.rec = await this.host.load(); this.host.show(); this.sync();
    addEventListener('online', () => this.sync()); document.addEventListener('visibilitychange', () => document.hidden || this.sync()); addEventListener('focus', () => this.sync());
  }
  // 저장과 통신이 겹치지 않게 한 줄로 세운다
  queue(work) { return (this.line = this.line.then(work).catch((e) => { this.busy = false; this.note = e instanceof SyncError ? e.message : `맞추지 못했습니다. (${e.message || e})`; this.host.show(); })); }
  async set(rec) { await this.host.store(rec); this.rec = rec; if (!rec) this.keys = null; this.host.show(); }
  // 이 기기에서 바꾼 때를 바로 적어 둔다. 인터넷이 없어도 시각이 남는다
  touch() { if (this.phase !== 'on') return; this.queue(() => this.mark()); clearTimeout(this.soon); this.soon = setTimeout(() => this.sync(), 1500); }
  async mark() { if (this.phase !== 'on') return; const doc = stamp(this.rec.doc, flatten(await this.host.read()), Date.now()); if (!same(doc, this.rec.doc)) await this.set({ ...this.rec, doc, dirty: true }); }
  async ask(method, ver, doc) {
    this.keys ||= await keysOf(this.rec.secret); let body, res;
    if (doc) { const iv = crypto.getRandomValues(new Uint8Array(12)), text = new TextEncoder().encode(JSON.stringify(doc)); body = new Blob([iv, await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, this.keys.aes, text)]); }
    try { res = await fetch(SYNC_URL + '/doc', { method, body, cache: 'no-store', signal: AbortSignal.timeout(20000), headers: { Authorization: 'Bearer ' + this.keys.token, 'X-Ver': String(ver) } }); if (res.status === 200) res.data = new Uint8Array(await res.arrayBuffer()); } catch { throw new SyncError(OFFLINE); }
    if (res.status === 413) throw new SyncError('내역이 너무 많아 연동할 수 있는 크기를 넘었습니다.');
    if (res.status === 507) throw new SyncError('연동 서버의 자리가 꽉 차 새로 연결할 수 없습니다.');
    if (![200, 204, 410, 412].includes(res.status)) throw new SyncError(`연동 서버가 응답하지 않습니다. (${res.status})`);
    if (res.data) { let d; try { d = JSON.parse(new TextDecoder().decode(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: res.data.slice(0, 12) }, this.keys.aes, res.data.slice(12)))); } catch { d = null; } if (!goodDoc(d)) throw new SyncError('받은 내용이 올바르지 않아 적용하지 않았습니다.'); res.doc = d; }
    return res;
  }
  sync() { clearTimeout(this.timer); return this.queue(() => this.step()).then(() => { clearTimeout(this.timer); if (this.rec) this.timer = setTimeout(() => (document.hidden ? 0 : this.sync()), Date.now() < this.fastTo ? 3000 : 60000); }); }
  async step() {
    if (!this.rec) return;
    this.busy = true; this.host.show();
    for (let i = 0; i < 6; i++) {
      await this.mark(); const got = await this.ask('GET', this.rec.ver);
      if (got.status === 410) { this.busy = false; await this.set(null); this.note = this.host.gone; return this.host.show(); }
      if (got.doc || !this.rec.wait) await this.take(got.doc, +got.headers.get('X-Ver'));
      if (this.rec.wait || !this.rec.dirty) break;
      const put = await this.ask('PUT', this.rec.ver, this.rec.doc);
      if (put.status === 204) { await this.set({ ...this.rec, ver: +put.headers.get('X-Ver'), dirty: false }); break; }
      if (i === 5) throw new SyncError('다른 기기와 동시에 바뀌어 잠시 뒤 다시 맞춥니다.');
    }
    this.busy = false; this.note = ''; if (this.phase === 'on') this.at = new Date(); this.host.show();
  }
  async take(remote, ver) {
    const now = flatten(await this.host.read()), first = this.rec.first; let mine = first ? {} : stamp(this.rec.doc, now, Date.now());
    // 처음 맞출 때 PC는 지금 시각, 휴대폰은 가장 오래된 시각이라 겹치면 PC 것을 따른다. 지운 기본 분류도 알린다
    if (first) { const t = this.rec.wait ? Date.now() : 1; mine = stamp({}, now, t); for (const c of CATS) if (!('c:' + c.id in now)) mine['c:' + c.id] = [t, null]; }
    let doc = remote ? mergeDocs(mine, remote) : mine; if (first) doc = joinCats(doc);
    const p = changes(doc, now); if (p && !(await this.host.apply(p))) throw new SyncError('이 기기에 저장하지 못해 맞추지 않았습니다.');
    const next = { secret: this.rec.secret, ver, doc, dirty: remote ? !same(mergeDocs(remote, doc), remote) : !!this.rec.dirty || !same(doc, this.rec.doc) };
    if (!same(next, this.rec)) await this.set(next);
  }
  fast() { this.fastTo = Date.now() + 180000; if (this.rec) this.sync(); }
  // PC: 빈 자리만 만든다. 내역은 휴대폰이 연결된 뒤에 보낸다
  offer() { return this.queue(async () => { this.note = ''; if (this.rec) return; const secret = b64(crypto.getRandomValues(new Uint8Array(32))); this.rec = { secret }; this.keys = null; let made; try { made = await this.ask('PUT', 0, {}); if (made.status !== 204) throw new SyncError('QR을 만들지 못했습니다. 다시 누르세요.'); } catch (e) { this.rec = null; throw e; } await this.set({ secret, ver: 1, doc: {}, wait: true, first: true }); }).then(() => this.fast()); }
  join(secret) { return this.queue(async () => { this.note = ''; const old = this.rec; this.rec = { secret, ver: 0, doc: {}, first: true }; this.keys = null; try { const got = await this.ask('GET', 0); if (got.status !== 200) throw new SyncError('쓸 수 없는 QR입니다. PC에서 모바일 연동을 다시 열어 새 QR을 찍으세요.'); await this.take(got.doc, +got.headers.get('X-Ver')); } catch (e) { this.rec = old; this.keys = null; throw e; } }).then(() => this.fast()); }
  // everywhere: PC에서 끊으면 서버의 암호문도 지운다
  leave(everywhere) { return this.queue(async () => { if (this.rec && everywhere) await this.ask('DELETE', 0); await this.set(null); this.note = ''; this.host.show(); }); }
  get text() { return this.busy ? '맞추는 중' : this.note || (this.at ? `${this.at.toLocaleTimeString('ko-KR', { hour: 'numeric', minute: '2-digit' })}에 맞췄습니다` : ''); }
}
