// 카드분석 휴대폰 웹앱. 명세서는 이 기기에서만 읽고 저장한다. 저장 형식은 PC 프로그램(card.py)과 같다
const $ = (id) => document.getElementById(id);
class Unreadable extends Error { constructor(state, text) { super(text); this.state = state; } }

// ---------- 명세서 읽기: card.py의 같은 이름 함수와 결과가 같아야 한다 ----------
const norm = (v) => String(v ?? '').replace(/\s+/g, '').toLowerCase();
const money = (v) => {
  if (typeof v === 'number') return Math.round(v);
  const s = String(v ?? '').trim(); if (!s) return 0;
  const m = /^([-−]?)\s*([\d,]+(?:\.\d+)?)(?=\s|\\n|$)/.exec(s); if (!m) throw new RangeError(s);
  return (m[1] ? -1 : 1) * Math.round(+m[2].replaceAll(',', '')) || 0;
};
const two = (n) => String(+n).padStart(2, '0');
const WANT = { day: '이용일자', kind: '매출구분', name: '이용가맹점', used: '이용금액', months: '할부개월', no: '회차', amt: '원금', ben: '혜택금액', fee: '수수료' };
const findColumns = (rows) => {
  for (const [i, row] of rows.slice(0, 40).entries()) {
    const cols = {};
    for (const names of [row, rows[i + 1] || []]) names.forEach((v, c) => { for (const key in WANT) if (!(key in cols) && norm(v).startsWith(WANT[key])) cols[key] = c; });
    if ('day' in cols && norm(row[cols.day]).startsWith(WANT.day) && Object.keys(WANT).every((k) => k in cols)) return [i + 1, cols];
  }
  throw new Unreadable('양식 다름', '이용일자, 이용가맹점, 원금 열을 찾지 못했습니다. 우리카드 이용대금명세서인지 확인하세요.');
};
const parseRows = (rows) => {
  const [start, cols] = findColumns(rows), out = []; let fee = 0, total = null;
  rows.slice(start).forEach((row, n) => {
    const get = (k) => row[cols[k]] ?? '', kind = norm(get('kind')), day = String(get('day')).trim(), m = /^(?:\d{2,4}\.)?(\d{1,2})\.(\d{1,2})$/.exec(day);
    let amt, ben, f, used, no, months;
    try {
      if (!m) { if (kind === '합계') total = [money(get('amt')), money(get('fee'))]; else if (day && kind) throw new RangeError(day); return; }
      [amt, ben, f, used, no, months] = ['amt', 'ben', 'fee', 'used', 'no', 'months'].map((k) => money(get(k)));
    } catch (e) { if (!(e instanceof RangeError)) throw e; throw new Unreadable('값을 읽지 못함', `${start + n + 1}번째 줄의 '${e.message}'를 읽지 못했습니다. 합계가 틀릴 수 있어 넣지 않았습니다.`); }
    if (!(m[1] >= 1 && m[1] <= 12 && m[2] >= 1 && m[2] <= 31)) throw new Unreadable('값을 읽지 못함', `${start + n + 1}번째 줄의 날짜 '${day}'가 올바르지 않습니다.`);
    fee += f; if (!(amt || ben || used)) return; // 면제된 수수료 안내 줄
    const chk = kind.includes('체크'), part = kind.includes('할부'), abroad = /([A-Z]{3})\s*([\d,.]+)/.exec(String(get('amt')));
    out.push({ md: two(m[1]) + '-' + two(m[2]), name: String(get('name')).trim().split(/\s+/).join(' '), kind: chk ? '체크' : part ? `할부 ${no}/${months}회` : abroad ? `해외 ${abroad[1]} ${abroad[2]}` : kind.includes('국외') ? '해외' : kind.replace(/^국내/, ''), amt: chk ? used : amt, ben, chk, no: part ? no : 0 });
  });
  if (!out.length) throw new Unreadable('내역 없음', '명세서에서 사용 내역을 찾지 못했습니다.');
  return { rows: out, fee, total };
};
const readBook = (bytes) => {
  const zip = bytes[0] === 0x50 && bytes[1] === 0x4b, ole = bytes[0] === 0xd0 && bytes[1] === 0xcf;
  if (!zip && !ole) throw new Unreadable('엑셀 파일 아님', '엑셀에서 열어 .xlsx로 저장한 뒤 다시 추가하세요.');
  let book; try { book = XLSX.read(bytes, { type: 'array' }); } catch (e) { if (/password|encrypt/i.test(e.message)) throw new Unreadable('암호 걸림', '엑셀에서 암호를 풀고 저장한 뒤 다시 추가하세요.'); throw e; }
  let error = new Unreadable('내역 없음', '빈 파일입니다.');
  for (const name of book.SheetNames) try { return parseRows(XLSX.utils.sheet_to_json(book.Sheets[name], { header: 1, raw: true, defval: '', blankrows: true })); } catch (e) { if (!(e instanceof Unreadable)) throw e; error = e; if (e.state !== '양식 다름') break; }
  throw error;
};
const guessYm = (rows, filename, made) => {
  let m = /(?<!\d)(20\d\d)\s*[년.\-_ ]?\s*(1[0-2]|0?[1-9])(?!\d)/.exec(filename); if (m) return m[1] + '-' + two(m[2]);
  m = /(?<!\d)(1[0-2]|0?[1-9])\s*월/.exec(filename); let month;
  if (m) month = +m[1];
  else {
    const some = rows.filter((r) => !r.no), days = (some.length ? some : rows).map((r) => r.md), count = new Map(); for (const d of days) count.set(+d.slice(0, 2), (count.get(+d.slice(0, 2)) || 0) + 1);
    const ends = [...count.keys()].filter((k) => !count.has((k % 12) + 1)), last = ends.length ? ends.reduce((a, k) => (count.get(k) > count.get(a) ? k : a)) : Math.max(...count.keys());
    const day = Math.max(...days.filter((d) => +d.slice(0, 2) === last).map((d) => +d.slice(3)));
    month = new Date(2025, last - 1, Math.min(day, 28) + 15 + Math.max(0, day - 28)).getMonth() + 1; // 결제일은 마감 약 보름 뒤
  }
  const limit = new Date(made.getFullYear(), made.getMonth(), made.getDate() + 31);
  return (month <= limit.getMonth() + 1 ? limit.getFullYear() : limit.getFullYear() - 1) + '-' + two(month);
};
// 연도가 없는 이용일에 연도를 붙인다. 할부는 회차만큼 거슬러 올라간다
const fullDate = (row, ym) => {
  const base = row.no ? shift(ym, -row.no) : ym, month = +row.md.slice(0, 2), at = +base.slice(0, 4) * 12 + +base.slice(5); let y = +base.slice(0, 4);
  if (row.no) y = [y - 1, y, y + 1].reduce((a, v) => (Math.abs(v * 12 + month - at) < Math.abs(a * 12 + month - at) ? v : a)); else if (month > +base.slice(5)) y--;
  return y + '-' + row.md;
};

// ---------- 저장 ----------
// shortcut: localStorage는 약 5MB라 수백 달 치까지, 여러 카드사를 받게 되면 IndexedDB로 옮긴다
const load = (key, empty) => { try { return JSON.parse(localStorage.getItem(key)) ?? empty; } catch { localStorage.setItem(key + '.bad', localStorage.getItem(key)); return empty; } };
const save = (key, value) => { try { localStorage.setItem(key, JSON.stringify(value)); return true; } catch { alert('휴대폰에 저장하지 못했습니다. 저장 공간을 비우거나 개인정보 보호(시크릿) 창이 아닌지 확인하세요.'); return false; } };
const YM = /^20\d\d-(0[1-9]|1[0-2])$/;
let RULES = [];
const view = (files) => [...files].sort((a, b) => b.ym.localeCompare(a.ym)).flatMap((f) => {
  const seen = {};
  return f.rows.map((r) => { const key = `${f.ym}|${r.md}|${r.name}|${r.amt}`; seen[key] = (seen[key] || 0) + 1; return { ...r, id: `${key}|${seen[key]}`, ym: f.ym, date: fullDate(r, f.ym), cat: RULES.find(([w]) => norm(r.name).includes(w))?.[1] || NONE }; }).sort((a, b) => b.date.localeCompare(a.date));
});
// PC에서 저장한 파일. 모르는 값은 버린다
const readBackup = (text) => {
  const bad = new Unreadable('파일 다름', 'PC 프로그램의 설정 > 파일 > 휴대폰용 파일 저장으로 만든 파일이 아닙니다.'); let d; try { d = JSON.parse(text); } catch { throw bad; }
  const str = (v) => typeof v === 'string', num = Number.isFinite, obj = (v) => (v && typeof v === 'object' && !Array.isArray(v) ? v : {}), list = (v) => (Array.isArray(v) ? v : []);
  if (d?.app !== 'CardReport' || !list(d.files).length || !d.files.every((f) => YM.test(f?.ym) && num(f.fee) && list(f.rows).length && f.rows.every((r) => r && str(r.name) && str(r.kind) && /^\d\d-\d\d$/.test(r.md) && num(r.amt) && num(r.ben) && num(r.no)))) throw bad;
  const s = obj(d.settings), only = (o, ok) => Object.fromEntries(Object.entries(obj(o)).filter(([, v]) => ok(v)));
  return { files: d.files.map((f) => ({ ym: f.ym, name: String(f.name), fee: f.fee, rows: f.rows.map(({ md, name, kind, amt, ben, chk, no }) => ({ md, name, kind, amt, ben, chk: !!chk, no })) })), cats: list(s.cats).filter((c) => str(c?.id) && str(c.name)).map((c) => ({ id: c.id, name: c.name, fixed: !!c.fixed })), moved: only(s.moved, str), out: only(s.out, (v) => typeof v === 'boolean'), off: list(s.off).filter((m) => YM.test(m)), brand: str(s.brand?.ini) && str(s.brand?.name) ? { ini: s.brand.ini.slice(0, 3), name: s.brand.name } : null };
};

// ---------- 화면 ----------
const LIGHT = { bg: '#ffffff', panel: '#f1f2f6', line: '#dcdee5', edge: '#a4a9b5', ink: '#1b1d23', dim: '#5b606c', soft: '#d3d6e2', main: '#4a4ad0', up: '#c8232c', down: '#1d5fc4' };
const DARK = { bg: '#16181d', panel: '#23262e', line: '#2f343d', edge: '#5a606d', ink: '#e8eaed', dim: '#a3a8b3', soft: '#3a3f4b', main: '#8a8af2', up: '#ff7a7c', down: '#7dabff' };
const CATS = ['관리비', '통신·구독', '식비', '카페', '편의점·마트', '의류', '쇼핑', '교통·차량', '의료'].map((name) => ({ id: name, name, fixed: name === '관리비' || name === '통신·구독' }));
const KEEP = ['theme', 'chart', 'cats', 'moved', 'out', 'off', 'brand', 'loose'];
const night = matchMedia('(prefers-color-scheme: dark)'), calm = matchMedia('(prefers-reduced-motion: reduce)'), installed = matchMedia('(display-mode: standalone)').matches || navigator.standalone;
class App {
  chart = { current: null }; sheetRef = { current: null };
  constructor(files, set) {
    this.state = { files, theme: null, chart: 'bar', cats: CATS, moved: {}, out: {}, off: [], brand: { ini: '카드', name: '카드분석' }, loose: {}, ...set, tab: 0, page: '', month: '', sheet: '', code: '', linkNote: '', cam: false, group: 0, outTab: 0, q: '', only: '', sort: 0, picking: false, picked: [], target: [], newCat: '', span: '전체', item: '', added: [], more: false, ini: '', nm: '', err: '' };
    this.state.month = this.months()[0] || '';
  }
  months() { return this.state.files.map((f) => f.ym).filter((m) => !this.state.off.includes(m)).sort().reverse(); }
  setState(p) {
    const prev = this.state; this.state = { ...prev, ...p };
    if (KEEP.some((k) => prev[k] !== this.state[k])) { save('settings', Object.fromEntries(KEEP.map((k) => [k, this.state[k]]))); this.sync.touch(); }
    if (this.state.cam && (this.state.sheet !== 'link' || this.state.code)) this.state.cam = false;
    draw(this); if (!this.state.cam) this.stopCam(); const s = this.state, deep = s.sheet || s.page || s.tab;
    if (['month', 'tab', 'page', 'only', 'span'].some((k) => prev[k] !== s[k])) document.querySelector('main')?.scrollTo(0, 0);
    if (prev.month !== s.month || prev.tab !== s.tab || prev.files !== s.files) this.reveal();
    if (s.sheet && prev.sheet !== s.sheet) this.sheetRef.current?.focus();
    if (deep && !history.state) history.pushState(1, ''); // 휴대폰의 뒤로 가기로 창과 화면을 닫는다
  }
  back() { const s = this.state; this.setState(s.sheet ? { sheet: s.sheet === 'cat' && s.item ? 'item' : '', ...(s.sheet === 'cat' ? {} : { item: '' }), newCat: '' } : s.page ? { page: '' } : { tab: 0, picking: false, picked: [] }); }
  // 고른 달이 그래프에 보이게 옮긴다
  reveal() { const el = this.chart.current, on = el?.querySelector('[aria-pressed=true]'); if (on) el.scrollLeft = on.offsetLeft - el.clientWidth / 2 + 30; }
  // 명세서를 저장한 뒤에만 화면을 바꾼다
  take(files, p = {}) {
    if (!save('files', files)) return false;
    const have = files.map((f) => f.ym), off = (p.off || this.state.off).filter((m) => have.includes(m) && m !== p.month), month = p.month || (have.includes(this.state.month) ? this.state.month : [...have].sort().at(-1));
    this.setState({ files, ...p, off: off.length < have.length ? off : [], month }); this.sync.touch(); navigator.storage?.persist?.(); return true;
  }
  sync = new Sync({
    gone: 'PC에서 연동을 끊었거나 QR이 바뀌었습니다. 내역은 이 휴대폰에 그대로 있습니다.', load: () => load('sync', null), store: (rec) => { if (!save('sync', rec)) throw new SyncError('휴대폰에 저장하지 못했습니다.'); }, show: () => draw(this), read: () => this.state,
    apply: (p) => {
      const s = this.state, next = patchSettings(s, p), files = [...s.files.filter((f) => !(f.ym in p.files)), ...Object.entries(p.files).filter(([, f]) => f).map(([ym, f]) => ({ ym, ...f }))];
      if (!files.length) { this.setState({ ...next, off: [] }); return true; }
      const live = files.map((f) => f.ym).filter((m) => !next.off.includes(m)).sort(); return this.take(files, { ...next, month: live.includes(s.month) ? s.month : live.at(-1) });
    },
  });
  video = { current: null };
  stopCam() { this.stream?.getTracks().forEach((t) => t.stop()); this.stream = null; }
  async reader() { if (!window.jsQR) await new Promise((ok, no) => { const el = document.createElement('script'); el.src = 'jsqr.min.js'; el.onload = ok; el.onerror = no; document.head.append(el); }); }
  // 카메라에 비춘 QR을 읽을 때까지 가운데를 되풀이해 본다
  async live() {
    this.setState({ cam: true, linkNote: '' }); let stream;
    try { await this.reader(); stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: 'environment', width: { ideal: 1280 }, height: { ideal: 1280 } } }); }
    catch (e) { return this.setState({ cam: false, linkNote: e.name === 'NotAllowedError' ? '카메라 사용이 막혀 있습니다. 휴대폰 설정에서 이 앱이나 브라우저의 카메라를 허용하거나, 사진으로 찍으세요.' : '카메라를 열지 못했습니다. 사진으로 찍으세요.' }); }
    this.stopCam(); this.stream = stream; if (!this.state.cam) return this.stopCam(); // 기다리는 사이 닫았다
    const v = this.video.current, cv = document.createElement('canvas'), g = cv.getContext('2d', { willReadFrequently: true }); v.srcObject = stream; v.play().catch(() => {}); let n = 0;
    while (this.stream === stream) {
      const side = Math.min(v.videoWidth, v.videoHeight);
      if (side) { const cut = side * (n++ % 2 ? 0.6 : 1), size = cv.width = cv.height = Math.min(800, Math.round(cut)); g.drawImage(v, (v.videoWidth - cut) / 2, (v.videoHeight - cut) / 2, cut, cut, 0, 0, size, size); const got = jsQR(g.getImageData(0, 0, size, size).data, size, size)?.data, code = linkOf(got || ''); if (code) return this.setState({ code, linkNote: '' }); if (got && !this.state.linkNote) this.setState({ linkNote: '카드분석의 모바일 연동 QR이 아닙니다.' }); }
      await new Promise((r) => setTimeout(r, 120));
    }
  }
  // 사진 크기에 따라 못 읽을 때가 있어 몇 가지 크기로 다시 본다
  async scan(file) {
    this.setState({ sheet: 'link', code: '', cam: false, linkNote: 'QR을 읽는 중' }); let code = '';
    try {
      await this.reader(); const im = await createImageBitmap(file), cv = document.createElement('canvas'), g = cv.getContext('2d', { willReadFrequently: true });
      for (const size of [1000, 1600, 600]) { const k = Math.min(1, size / Math.max(im.width, im.height)); cv.width = im.width * k; cv.height = im.height * k; g.drawImage(im, 0, 0, cv.width, cv.height); code = linkOf(jsQR(g.getImageData(0, 0, cv.width, cv.height).data, cv.width, cv.height)?.data || ''); if (code) break; }
    } catch { return this.setState({ linkNote: '사진을 읽지 못했습니다. 인터넷 연결을 확인하고 다시 찍으세요.' }); }
    this.setState(code ? { code, linkNote: '' } : { linkNote: '모바일 연동 QR을 찾지 못했습니다. QR이 화면에 크게 나오도록 다시 찍으세요.' });
  }
  async open(list) {
    const added = [];
    for (const file of list) {
      const base = { name: file.name, ym: '', ok: false };
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        if (bytes[0] === 0x7b) { added.push({ ...base, ...this.merge(readBackup(new TextDecoder().decode(bytes))) }); continue; }
        added.push({ ...base, ...this.add(readBook(bytes), file) });
      } catch (e) { added.push({ ...base, state: e.state || '읽지 못함', text: e.state ? e.message : `파일이 손상되었을 수 있습니다. (${e.name})` }); }
    }
    const read = added.filter((a) => a.ok && a.ym).map((a) => a.ym).sort();
    if (added.length) this.setState({ sheet: 'added', added, ...(read.length ? { month: read.at(-1) } : {}) });
  }
  add(got, file) {
    const files = this.state.files, ym = guessYm(got.rows, file.name, new Date(file.lastModified)), one = { ym, name: file.name, rows: got.rows, fee: got.fee }, n = got.rows.length;
    const paid = [got.rows.reduce((a, r) => a + (r.chk ? 0 : r.amt), 0), got.fee], t = got.total;
    const text = !t ? `${n}건, 명세서에 합계 줄이 없어 금액을 대조하지 못했습니다.` : paid[0] === t[0] && paid[1] === t[1] ? `${n}건, 청구 합계가 명세서와 같습니다.` : `${n}건, 명세서 합계와 ${won(Math.abs(paid[0] + paid[1] - t[0] - t[1]))}원 다릅니다. 내역을 확인하세요.`;
    const same = files.find((f) => f.fee === one.fee && JSON.stringify(f.rows) === JSON.stringify(one.rows));
    if (same) { this.setState({ off: this.state.off.filter((m) => m !== same.ym), month: same.ym }); return { ok: true, ym: same.ym, state: '이미 있음', text: '같은 내역이 이미 있어 새로 넣지 않았습니다.' }; }
    if (files.some((f) => f.ym === ym)) return { wait: one, ym, state: '결제월 겹침', text: text + ' 이 결제월의 명세서가 이미 있습니다. 결제월을 바꾸거나 기존 내역을 바꾸세요.' };
    return this.take([...files, one], { month: ym }) ? { ok: true, ym, state: '읽음', text } : { state: '저장 못함', text: '휴대폰에 저장하지 못했습니다.' };
  }
  merge(d) {
    const s = this.state, have = new Set(d.files.map((f) => f.ym)), n = s.files.filter((f) => have.has(f.ym)).length;
    if (s.files.length && !confirm(`${n ? `같은 달 ${n}개의 내역을 PC 내용으로 바꾸고, ` : ''}분류와 제외한 내역은 PC에서 정한 것을 먼저 따릅니다. 불러올까요?`)) return { state: '취소함', text: '불러오지 않았습니다.' };
    const mine = Object.entries(s.out).filter(([id]) => !have.has(id.slice(0, 7))), cats = d.cats.length ? [...d.cats, ...s.cats.filter((c) => !d.cats.some((x) => x.id === c.id || x.name.trim() === c.name.trim()) && Object.values(s.moved).includes(c.id))] : s.cats;
    const done = this.take([...s.files.filter((f) => !have.has(f.ym)), ...d.files], { cats, moved: { ...s.moved, ...d.moved }, out: { ...Object.fromEntries(mine), ...d.out }, off: [...s.off.filter((m) => !have.has(m)), ...d.off], brand: d.brand || s.brand, month: [...have].filter((m) => !d.off.includes(m)).sort().at(-1) });
    return done ? { ok: true, state: '불러옴', text: `${d.files.length}개월 내역과 분류를 옮겼습니다.` } : { state: '저장 못함', text: '휴대폰에 저장하지 못했습니다.' };
  }
  // 겹쳐서 미뤄 둔 명세서를 넣거나, 이미 넣은 명세서의 결제월을 고친다
  place(i, ym) {
    const a = this.state.added[i], put = (p) => this.setState({ added: this.state.added.map((x, n) => (n === i ? { ...x, ...p } : x)) }), files = this.state.files;
    if (a.wait && ym) return put({ ym });
    if (a.wait) { if (this.take([...files.filter((f) => f.ym !== a.ym), { ...a.wait, ym: a.ym }], { month: a.ym })) put({ ok: true, wait: null, state: '읽음', text: monthName(a.ym) + ' 명세서로 넣었습니다.' }); return; }
    if (files.some((f) => f.ym === ym)) { alert(monthName(ym) + ' 명세서가 이미 있어 옮기지 않았습니다.'); return this.setState({}); }
    if (this.take(files.map((f) => (f.ym === a.ym ? { ...f, ym } : f)), { month: ym })) put({ ym, state: '읽음' });
  }
  async share(name, sheets) {
    const book = XLSX.utils.book_new(); for (const [title, rows] of sheets) { const ws = XLSX.utils.aoa_to_sheet(rows); ws['!cols'] = rows[0].map((_, i) => ({ wch: i < 2 ? 28 : 16 })); for (const c in ws) if (ws[c].t === 'n') ws[c].z = '#,##0'; XLSX.utils.book_append_sheet(book, ws, title); }
    const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', file = new File([XLSX.write(book, { type: 'array', bookType: 'xlsx' })], name, { type });
    if (matchMedia('(pointer: coarse)').matches && navigator.canShare?.({ files: [file] })) try { return await navigator.share({ files: [file] }); } catch (e) { if (e.name === 'AbortError') return; }
    const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }
  renderVals() {
    const s = this.state, set = (p) => this.setState(p), dark = s.theme ? s.theme === 'dark' : night.matches, c = dark ? DARK : LIGHT, months = this.months(), start = !months.length;
    const tone = (n) => (n > 0 ? c.up : n < 0 ? c.down : c.dim), short = (ym) => +ym.slice(5) + '월', ini = s.ini.trim().toUpperCase();
    const chip = (on) => ({ on, edge: on ? c.main : c.edge, bg: on ? c.soft : 'transparent' });
    const base = {
      c, scheme: dark ? 'dark' : 'light', isStart: start, isApp: !start, needInstall: start && !installed, icon: icon(s.brand.ini), pickXls: () => $('xls').click(), pickPc: () => $('pc').click(), dialog: this.sheetRef,
      openLink: () => set({ sheet: 'link', code: '', linkNote: '' }), isLink: s.sheet === 'link',
      link: { ask: !!s.code, cam: s.cam, video: this.video, scan: () => this.live(), stop: () => set({ cam: false, linkNote: '' }), photo: !!s.linkNote, off: !s.code && !s.cam && this.sync.phase === 'off', on: !s.code && this.sync.phase === 'on', text: s.linkNote || this.sync.text, browser: /iPhone|iPad/.test(navigator.userAgent) && !installed, shoot: () => $('qr').click(), now: () => this.sync.fast(), leave: () => confirm('이 휴대폰의 연동을 끊을까요? 내역은 그대로 남습니다.') && this.sync.leave(false), join: () => { const code = s.code; set({ code: '', linkNote: '' }); this.sync.join(code); } },
      closeSheet: () => set({ sheet: '', code: '', newCat: '', item: '', added: [] }), sheet: s.sheet, isOut: false, isCat: false, isItem: false, isAdd: s.sheet === 'add', isAdded: s.sheet === 'added', isBrand: s.sheet === 'brand', sheetTitle: s.sheet === 'link' ? 'PC 연동' : s.sheet === 'add' ? '파일 추가' : s.sheet === 'brand' ? '앱 이름과 아이콘' : '파일 추가 결과',
      openBrand: () => set({ sheet: 'brand', ini: s.brand.ini, nm: s.brand.name, err: '' }), draft: icon(ini), ini: s.ini, nm: s.nm, err: s.err, setIni: (e) => set({ ini: e.target.value, err: '' }), setNm: (e) => set({ nm: e.target.value }), saveBrand: () => (/^[A-Z0-9가-힣]{1,3}$/.test(ini) ? set({ sheet: '', brand: { set: true, ini, name: s.nm.trim() || ini + "'s 카드분석" } }) : set({ err: '아이콘 글자는 영문·숫자·한글 1~3자로 입력하세요' })),
      addRows: s.added.map((a, i) => ({ name: a.name, state: a.state, text: a.text, ink: a.ok ? c.ink : c.up, ym: a.ym, wait: !!a.wait, can: !!a.ym, aria: a.name + ' 결제월', putText: s.files.some((f) => f.ym === a.ym) ? '기존 내역 바꾸기' : '이 달로 넣기', put: () => this.place(i), set: (e) => this.place(i, e.target.value), pays: a.ym ? [...new Set([a.ym, ...Array.from({ length: 25 }, (_, n) => shift(a.wait?.ym || a.ym, 12 - n))])].sort().reverse().map((id) => ({ id, name: monthName(id) })) : [] })),
    };
    if (start) return base;
    const FEE = Object.fromEntries(s.files.map((f) => [f.ym, f.fee])), find = (id) => (id === NONE ? NONE : (s.cats.find((x) => x.id === id) || s.cats.find((x) => x.name.trim() === id))?.id), taught = learn(s.moved, find), label = (id) => (id === NONE ? NONE : s.cats.find((x) => x.id === id)?.name.trim() || '이름 없음');
    if (this.from !== s.files) { this.from = s.files; this.rows = view(s.files); }
    const all = this.rows.filter((t) => months.includes(t.ym)).map((t) => { const mine = s.moved[t.name] ?? taught(t.name), out = !!s.out[t.id]; return { ...t, cat: find(mine ?? t.cat) || NONE, own: !!mine, out, skip: t.chk || out, day: t.date.slice(5).replace('-', '.') }; }), live = all.filter((t) => !t.skip);
    const sum = (l) => l.reduce((a, t) => a + t.amt, 0), of = (ym) => live.filter((t) => t.ym === ym), tot = (ym) => sum(of(ym)) + FEE[ym];
    const prevM = shift(s.month, -1), has = months.includes(prevM), at = months.indexOf(s.month), older = months[at + 1], cur = of(s.month), old = has ? of(prevM) : [], now = tot(s.month), d = has ? now - tot(prevM) : 0;
    const by = (l, key) => [...new Set(l.map((t) => t[key]))].map((id) => ({ id, list: l.filter((t) => t[key] === id) })).map((g) => ({ ...g, n: sum(g.list) })).sort((a, b) => b.n - a.n), share = (n, w) => (w > 0 ? ((n / w) * 100).toFixed(1) + '%' : '–'), nameOf = (key, id) => (key === 'cat' ? label(id) : id);
    const seg = (names, on, key) => names.map((name, i) => ({ name, on: on === i, line: on === i ? c.main : 'transparent', ink: on === i ? c.ink : c.dim, pick: () => set({ [key]: i }) }));
    const mark = (some, every) => ({ on: every ? 'true' : some ? 'mixed' : 'false', edge: some ? '#4a4ad0' : c.edge, box: some ? '#4a4ad0' : 'transparent', tick: some ? '#ffffff' : 'transparent', mark: some && !every ? 'M1 5h10' : 'M1 5l3.5 3.5L11 1' });
    const go = (month) => set({ month, picked: [], only: s.only === NONE ? NONE : '', more: false });

    const key = s.group === 0 ? 'cat' : 'name', fixed = new Set(s.cats.filter((x) => x.fixed).map((x) => x.id)), part = (l) => (s.group === 2 ? l.filter((t) => fixed.has(t.cat)) : l), src = part(cur), was = part(old), g = by(src, key), top = Math.max(1, ...g.map((r) => r.n));
    const rows = g.map((r) => { const x = r.n - sum(was.filter((t) => t[key] === r.id)); return { name: nameOf(key, r.id), now: won(r.n), pct: Math.max(0, r.n / top) * 100 + '%', note: `${r.list.length}건, ${share(r.n, now)}`, diff: has ? (x ? '전월보다 ' + signed(x) : '전월과 같음') : '–', ink: has ? tone(x) : c.dim, open: () => set({ tab: 1, q: '', only: key + ':' + r.id, picking: false }) }; });
    const past = months.filter((m) => m < s.month && m >= shift(s.month, -6)), gap = past.length ? Math.round(now - past.reduce((a, m) => a + tot(m), 0) / past.length) : 0;
    const line = [...months].reverse(), tots = Object.fromEntries(line.map((m) => [m, tot(m)])), max = Math.max(1, ...Object.values(tots)), H = (m) => Math.max(0, Math.round((tots[m] / max) * 80)), isLine = s.chart === 'line';
    const notes = s.tab === 0 ? opinion(all, s.month, months, FEE, label) : [];

    const mine = all.filter((t) => t.ym === s.month), un = mine.filter((t) => t.cat === NONE && !t.out).length, words = s.q.trim().toLowerCase().split(/\s+/).filter(Boolean), [oKeyOnly, idOnly] = s.only.includes(':') ? [s.only.slice(0, s.only.indexOf(':')), s.only.slice(s.only.indexOf(':') + 1)] : [];
    const shown = mine.filter((t) => (!s.only || (oKeyOnly ? t[oKeyOnly] === idOnly : t.cat === NONE && !t.out)) && words.every((w) => [t.name, label(t.cat), t.day, t.kind, won(t.amt), t.amt, t.out ? '제외' : ''].join('\n').toLowerCase().includes(w))); if (s.sort) shown.sort((a, b) => b.amt - a.amt);
    const picked = s.picked.filter((n) => shown.some((t) => t.name === n)), chosen = shown.filter((t) => picked.includes(t.name)).length;
    const toCat = (id, extra = {}) => set({ moved: { ...s.moved, ...Object.fromEntries(s.target.map((n) => [n, id])) }, sheet: s.item ? 'item' : '', picked: [], picking: false, newCat: '', ...extra });

    const years = [...new Set(months.map((m) => m.slice(0, 4)))], spanOn = years.includes(s.span) ? s.span : '전체', span = spanOn === '전체' ? months : months.filter((m) => m.startsWith(spanOn)), whole = span.reduce((a, m) => a + tots[m], 0), pool = live.filter((t) => span.includes(t.ym));
    const hi = span.reduce((a, m) => (tots[m] > tots[a] ? m : a)), lo = span.reduce((a, m) => (tots[m] < tots[a] ? m : a)), feeSum = span.reduce((a, m) => a + FEE[m], 0), cats = [...by(pool, 'cat').map((r) => ({ name: label(r.id), n: r.n })), ...(feeSum ? [{ name: '수수료', n: feeSum }] : [])], catTop = Math.max(1, ...cats.map((r) => r.n));
    const oKey = ['id', 'cat', 'name'][s.outTab], bill = mine.filter((t) => !t.chk), gone = bill.filter((t) => t.out), oGroups = [...new Set(bill.map((t) => t[oKey]))].map((id) => bill.filter((t) => t[oKey] === id)); if (s.outTab) oGroups.sort((a, b) => sum(b) - sum(a));
    const t = all.find((x) => x.id === s.item), it = t ? { ...about(t, all, months, label), name: t.name, amount: won(t.amt), cat: label(t.cat), catInk: t.cat === NONE ? c.up : c.ink, change: () => set({ sheet: 'cat', target: [t.name] }) } : { facts: [] };
    const excel = () => { const sheet = (title, k) => [title + '별', [[title, '건수', '당월', '전월', '증감'], ...[...new Set([...by(cur, k), ...by(old, k)].map((r) => r.id))].map((id) => { const l = cur.filter((x) => x[k] === id), n = sum(l), b = sum(old.filter((x) => x[k] === id)); return [nameOf(k, id), l.length, n, has ? b : null, has ? n - b : null]; }), ['수수료', null, FEE[s.month], has ? FEE[prevM] : null, has ? FEE[s.month] - FEE[prevM] : null], ['합계', cur.length, now, has ? tot(prevM) : null, has ? d : null]]]; return this.share(monthName(s.month) + ' 카드분석.xlsx', [sheet('분류', 'cat'), sheet('가맹점', 'name'), ['사용건별', [['이용일', '가맹점', '분류', '결제 방식', '할인', '금액', '비고'], ...mine.map((x) => [x.date, x.name, label(x.cat), x.kind, x.ben, x.amt, x.out ? '제외' : x.chk ? '체크카드 별도' : '']), ['수수료', null, null, null, null, FEE[s.month], null], ['결제금액', null, null, null, null, now, null]]]]); };
    const link = (name, note, value, pick) => ({ name, note, value, pick, link: true, slide: false });
    return {
      ...base, sheetTitle: s.sheet === 'item' ? it.name : s.sheet === 'out' ? monthName(s.month) + ' 결제금액에서 제외' : s.sheet === 'cat' ? (s.target.length > 1 ? `${s.target[0]} 외 ${s.target.length - 1}곳 분류` : `${s.target[0]} 분류`) : base.sheetTitle,
      isHome: s.tab === 0, isList: s.tab === 1, isAll: s.tab === 2, isSet: s.tab === 3 && !s.page, isFiles: s.tab === 3 && s.page === 'files', isCats: s.tab === 3 && s.page === 'cats', isSub: s.tab === 3 && !!s.page, titleGap: s.page ? '4px' : s.tab === 3 ? '16px' : '12px', backSet: () => set({ page: '' }), hasMonth: s.tab < 2, noMonth: s.tab > 1, title: s.tab === 2 ? '전체 분석' : s.page === 'files' ? '명세서 파일' : s.page === 'cats' ? '분류' : '설정',
      pin: (() => { const on = !s.loose[s.tab]; return { on, css: on ? 'sticky' : 'relative', text: on ? '고정됨' : '고정', ink: on ? c.main : c.dim, fill: on ? c.main : 'none', weight: on ? 700 : 400, flip: () => set({ loose: { ...s.loose, [s.tab]: on } }) }; })(),
      month: monthName(s.month), prev: () => older && go(older), next: () => at > 0 && go(months[at - 1]), prevInk: older ? c.ink : c.edge, nextInk: at > 0 ? c.ink : c.edge,
      openAdd: () => set({ sheet: 'add' }), openOut: () => set({ sheet: 'out', outTab: 0 }),
      total: won(now), count: cur.length, benefit: won(cur.reduce((a, x) => a + x.ben, 0)), diffInk: has ? tone(d) : c.dim, diffText: has ? (d ? `전월보다 ${won(Math.abs(d))}원 ${d > 0 ? '늘었습니다' : '줄었습니다'}` : '전월과 같습니다') : '전월 파일이 없어 비교할 수 없습니다', avgText: past.length > 1 ? `직전 ${past.length}개월 평균보다 ${signed(gap)}원` : '',
      kinds: [['bar', '막대'], ['line', '선']].map(([id, name]) => ({ name, on: s.chart === id, bg: s.chart === id ? c.soft : 'transparent', ink: s.chart === id ? c.ink : c.dim, weight: s.chart === id ? 700 : 400, pick: () => set({ chart: id }) })),
      chartRef: this.chart, isLine, lineW: line.length * 60, chartW: line.length * 60 + 'px', line: line.map((m, i) => `${i * 60 + 30},${90 - H(m)}`).join(' '),
      trend: line.map((m) => { const on = m === s.month; return { aria: monthName(m) + ' ' + won(tots[m]) + '원', on, text: Math.round(tots[m] / 10000) + '만', label: (m.endsWith('-01') ? m.slice(2, 4) + '.' : '') + short(m), h: H(m) + 'px', bar: isLine ? 'transparent' : on ? '#4a4ad0' : c.soft, dot: isLine ? (on ? '12px' : '8px') : '0px', ink: on ? c.ink : c.dim, weight: on ? 700 : 400, pick: () => go(m) }; }),
      notes: s.more ? notes : notes.slice(0, 2), hasMore: notes.length > 2, moreText: s.more ? '접기' : `의견 ${notes.length - 2}개 더 보기`, flipMore: () => set({ more: !s.more }),
      groups: seg(['분류별', '가맹점별', '고정 지출'], s.group, 'group'), rows, sumNote: s.group === 2 ? '고정 지출 합계' : '수수료 ' + won(FEE[s.month]) + ' 포함 합계', sumText: won(s.group === 2 ? sum(src) : now) + '원',
      tops: [...cur].sort((a, b) => b.amt - a.amt).slice(0, 5).map((x, i) => ({ no: i + 1, name: x.name, day: x.day, amount: won(x.amt), open: () => set({ sheet: 'item', item: x.id }) })),
      q: s.q, setQ: (e) => set({ q: e.target.value }), found: `${shown.length}건, ${won(sum(shown.filter((x) => !x.skip)))}원`, flipSort: () => set({ sort: s.sort ? 0 : 1 }), sortText: s.sort ? '금액 큰 순' : '최신순',
      chips: [['모든 내역', ''], [`미분류 ${un}`, NONE], ...(oKeyOnly ? [[nameOf(oKeyOnly, idOnly), s.only]] : [])].map(([name, v]) => ({ name, ...chip(s.only === v), pick: () => set({ only: v, picked: [] }) })),
      picking: s.picking, pickText: s.picking ? '선택 취소' : '여러 건 선택', flipPick: () => set({ picking: !s.picking, picked: [] }), bulkBar: s.tab === 1 && s.picking, bulkText: chosen ? `${chosen}건 선택` : '내역을 고르세요', openBulk: () => picked.length && set({ sheet: 'cat', target: picked, item: '' }),
      items: shown.map((x) => { const on = picked.includes(x.name), m = mark(on, on), cat = label(x.cat); return { name: x.name, day: x.day, cat, kind: x.kind, amount: (x.out ? '제외 ' : '') + won(x.amt), ink: x.skip ? c.dim : c.ink, catInk: x.cat === NONE ? c.up : c.dim, bg: on ? c.panel : 'transparent', edge: m.edge, box: m.box, tick: m.tick, aria: `${x.name} ${won(x.amt)}원, ${cat}${on ? ', 선택됨' : ''}`, open: () => (s.picking ? set({ picked: on ? picked.filter((n) => n !== x.name) : [...picked, x.name] }) : set({ sheet: 'item', item: x.id })) }; }),
      spans: ['전체', ...years].map((y) => ({ name: y === '전체' ? y : y + '년', ...chip(spanOn === y), pick: () => set({ span: y }) })),
      facts: [['총 결제금액', whole, `${pool.length}건`], ['월평균', Math.round(whole / span.length), `${span.length}개월 기준`], ['가장 많이 쓴 달', tots[hi], monthName(hi)], ['가장 적게 쓴 달', tots[lo], monthName(lo)]].map(([name, n, note]) => ({ name, value: won(n) + '원', note })),
      months: span.map((m) => { const b = tots[shift(m, -1)], x = tots[m] - b; return { name: m.slice(2, 4) + '년 ' + short(m), total: won(tots[m]), pct: Math.max(0, tots[m] / Math.max(1, tots[hi])) * 100 + '%', bar: m === s.month ? '#4a4ad0' : c.soft, diff: b === undefined ? '비교할 달 없음' : signed(x) + (b > 0 ? ` (${x > 0 ? '+' : x < 0 ? '−' : ''}${Math.abs((x / b) * 100).toFixed(1)}%)` : ''), ink: b === undefined ? c.dim : tone(x) }; }),
      allCats: cats.map((r) => ({ name: r.name, total: won(r.n), pct: Math.max(0.5, (r.n / catTop) * 100) + '%', share: share(r.n, whole), avg: won(Math.round(r.n / span.length)) })), allShops: by(pool, 'name').slice(0, 10).map((r, i) => ({ no: i + 1, name: r.id, total: won(r.n) })),
      fileYears: [...new Set(s.files.map((f) => f.ym.slice(0, 4)))].sort().reverse().map((y) => ({ name: y + '년', files: s.files.filter((f) => f.ym.startsWith(y)).sort((a, b) => b.ym.localeCompare(a.ym)).map((f) => { const off = s.off.includes(f.ym); return { name: short(f.ym), info: off ? '뺌' : f.rows.length + '건', ink: off ? c.dim : c.ink, can: off || months.length > 1, btn: off ? '다시 넣기' : '빼기', aria: monthName(f.ym) + (off ? ' 파일 다시 넣기' : ' 파일 빼기'), flip: () => { const list = off ? s.off.filter((m) => m !== f.ym) : [...s.off, f.ym]; set({ off: list, month: s.month === f.ym && !off ? months.find((m) => m !== f.ym) : s.month }); } }; }) })),
      setCats: s.cats.map((x) => ({ name: x.name, on: x.fixed, aria: x.name + ' 고정 지출', side: x.fixed ? 'flex-end' : 'flex-start', bg: x.fixed ? '#4a4ad0' : c.edge, flip: () => set({ cats: s.cats.map((y) => (y.id === x.id ? { ...y, fixed: !y.fixed } : y)) }) })),
      setGroups: [{ name: '내역', rows: [link('명세서 파일', '추가하거나 뺍니다', `${months.length}개월`, () => set({ page: 'files' })), link('분류', '고정 지출로 볼 분류를 고릅니다', `${s.cats.length}개`, () => set({ page: 'cats' })), link('엑셀로 내보내기', monthName(s.month) + ' 내역', '', excel)] }, { name: '연동', rows: [link('PC 연동', 'PC 프로그램과 내역을 맞춥니다', this.sync.phase === 'on' ? '연동 중' : '꺼짐', base.openLink)] }, { name: '앱', rows: [{ name: '화면', slide: true, link: false }, link('앱 이름과 아이콘', s.brand.name, '', base.openBrand)] }],
      night: dark, flipNight: () => set({ theme: dark ? 'light' : 'dark' }), thumb: dark ? '30px' : '3px', glide: calm.matches ? 'none' : 'left 0.2s',
      tabs: [['이번 달', 'M4 20V10M10 20V4M16 20v-7M21 20H3'], ['내역', 'M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01'], ['전체', 'M3 17l6-6 4 4 8-9M15 6h6v6'], ['설정', 'M4 7h10M18 7h2M4 17h2M10 17h10M16 5v4M8 15v4']].map(([name, path], i) => ({ name, icon: path, on: s.tab === i, ink: s.tab === i ? c.main : c.dim, weight: s.tab === i ? 700 : 400, pick: () => set({ tab: i, page: '', q: '', only: '', picking: false, picked: [] }) })),
      isOut: s.sheet === 'out', isCat: s.sheet === 'cat', isItem: s.sheet === 'item' && !!t, it,
      outTabs: seg(['건별', '분류별', '가맹점별'], s.outTab, 'outTab'), outText: gone.length ? `제외 ${gone.length}건` : '제외', outInfo: `${gone.length}건, ${won(sum(gone))}원`, outClear: () => set({ out: { ...s.out, ...Object.fromEntries(gone.map((x) => [x.id, false])) } }),
      outRows: oGroups.map((l) => { const n = l.filter((x) => x.out).length, every = n === l.length; return { ...mark(n > 0, every), name: s.outTab === 1 ? label(l[0].cat) : l[0].name, note: s.outTab === 0 ? `${l[0].day} · ${l[0].kind}` : n && !every ? `${l.length}건 중 ${n}건 제외` : `${l.length}건`, amount: won(sum(l)), flip: () => set({ out: { ...s.out, ...Object.fromEntries(l.map((x) => [x.id, !every])) } }) }; }),
      catPicks: [...s.cats, { id: NONE, name: NONE }].map((x) => ({ name: x.name, ...chip(s.target.length > 0 && s.target.every((n) => mine.find((y) => y.name === n)?.cat === x.id)), pick: () => toCat(x.id) })), newCat: s.newCat, setNew: (e) => set({ newCat: e.target.value }), addCat: () => { const v = s.newCat.trim(), same = s.cats.find((x) => x.name.trim() === v), id = same?.id || 'c' + Date.now(); if (v && v !== NONE) toCat(id, same ? {} : { cats: [...s.cats, { id, name: v, fixed: false }] }); },
    };
  }
}
// 아이폰은 홈 화면에 추가할 때의 이름과 아이콘을 여기서 읽는다
const brandHead = ({ ini, name }) => {
  document.title = name; $('atitle').content = name; const cv = document.createElement('canvas'), g = cv.getContext('2d'), { size } = icon(ini); cv.width = cv.height = 180;
  g.fillStyle = '#3333A8'; g.fillRect(0, 0, 180, 180); g.fillStyle = '#fff'; g.font = `700 ${size * 2.6}px Arial, sans-serif`; g.textAlign = 'center'; g.textBaseline = 'middle'; g.fillText(ini, 90, 95); $('aicon').href = cv.toDataURL();
};
let branded;
const draw = (a) => { const v = a.renderVals(); patch($('app'), TREE, v); if (branded !== a.state.brand) brandHead((branded = a.state.brand)); $('color').content = v.c.bg; };

let app;
(async () => {
  try { const text = await (await fetch('../분류규칙.csv')).text(); RULES = text.replace(/^\ufeff/, '').trim().split(/\r?\n/).slice(1).map((l) => l.split(',')).filter((r) => r[0] && r[1]).map(([w, cat]) => [norm(w), cat.trim()]); } catch { alert('분류 규칙을 받지 못했습니다. 인터넷에 연결한 뒤 다시 여세요.'); }
  app = new App(load('files', []), load('settings', {})); draw(app); app.reveal();
  $('qr').onchange = async (e) => { const [file] = e.target.files; e.target.value = ''; if (file) await app.scan(file); };
  // PC의 QR을 카메라로 찍어 들어온 경우. 열쇠가 방문 기록에 남지 않게 주소에서 지운다
  const byLink = () => { const code = linkOf(LINK + location.hash.replace('#link=', '')); if (!location.hash) return; history.replaceState(null, '', location.pathname); if (code) app.setState({ sheet: 'link', code, linkNote: '' }); };
  byLink(); addEventListener('hashchange', byLink); app.sync.start();
  for (const id of ['xls', 'pc']) $(id).onchange = async (e) => { const list = [...e.target.files]; e.target.value = ''; await app.open(list); };
  night.onchange = () => draw(app);
  addEventListener('popstate', () => { const s = app.state; if (s.sheet || s.page || s.tab) app.back(); });
  addEventListener('storage', () => location.reload()); // 다른 창에서 바꾼 내용을 덮어쓰지 않게
  addEventListener('keydown', (e) => { if (e.isComposing) return; if (e.key === 'Escape' && app.state.sheet) app.back(); });
  // 밝게·어둡게 스위치는 밀어서도 바꾼다
  let x0 = null; addEventListener('touchstart', (e) => { x0 = e.target.closest('[role=switch][data-slide]') ? e.touches[0].clientX : null; }, { passive: true });
  addEventListener('touchend', (e) => { const dx = x0 === null ? 0 : e.changedTouches[0].clientX - x0; x0 = null; if (Math.abs(dx) > 10) { e.preventDefault(); app.setState({ theme: dx > 0 ? 'dark' : 'light' }); } }, { passive: false });
  navigator.serviceWorker?.register('sw.js');
})();
