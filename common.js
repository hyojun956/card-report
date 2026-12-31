// PC 화면(ui.html)과 휴대폰 웹앱(web/)이 함께 쓴다
const NONE = '미분류';
const shift = (ym, n) => { const k = +ym.slice(0, 4) * 12 + +ym.slice(5) - 1 + n; return Math.floor(k / 12) + '-' + String((k % 12) + 1).padStart(2, '0'); };
const monthName = (ym) => ym.slice(0, 4) + '년 ' + +ym.slice(5) + '월';
const won = (n) => n.toLocaleString('ko-KR');
const signed = (n) => (n > 0 ? '+' : n < 0 ? '−' : '') + won(Math.abs(n));
const icon = (t) => { const size = t.length >= 3 ? 24 : t.length === 2 ? 31 : 38; return { text: t || '?', size, y: 32 + size * 0.36 }; };
const initials = (n) => { const w = n.split(/\s+/).map((x) => x.replace(/[^A-Za-z0-9가-힣]/g, '')).filter(Boolean); return (w.length === 1 ? w[0].slice(0, 2) : w.map((x) => x[0]).join('').slice(0, 3)).toUpperCase(); };
// 직접 정한 분류를 배운다. 지점 이름과 달마다 바뀌는 건수를 뗀 이름이 같거나, 배운 이름 뒤에 말이 더 붙은 가맹점은 같은 분류로 본다. 서로 다르게 정한 이름은 쓰지 않는다
const plain = (name) => { const w = name.normalize('NFKC').toUpperCase().replace(/^(\(주\)|주식회사)\s*/, '').replace(/\s*\d+건$/, '').trim().split(/\s+/); if (w.length > 1 && /점$/.test(w.at(-1)) && !/(상|서|백화|음식|편의|반|주|면세|전문|할인|매)점$/.test(w.at(-1))) w.pop(); return w; };
const learn = (moved, find) => { const map = new Map(); for (const [name, id] of Object.entries(moved)) { const key = plain(name).join(' '), cat = find(id); if (key.length < 2 || !cat || cat === NONE) continue; map.set(key, map.has(key) && map.get(key) !== cat ? null : cat); } return (name) => { const w = plain(name); for (let i = w.length; i; i--) { const key = w.slice(0, i).join(' '); if (map.has(key)) return map.get(key); } return null; }; };

// ---------- 분석 의견: 기기 안에서 정해진 규칙으로만 만든다. 어디에도 보내지 않는다 ----------
// all의 항목은 { id, ym, date, name, cat, amt, kind, skip, own }. own은 직접 정했거나 배운 분류
const sumOf = (l) => l.reduce((a, t) => a + (t.skip ? 0 : t.amt), 0);
const HINTS = [
[/주유소|칼텍스|오일뱅크|에쓰오일|S-?OIL|SK에너지/i, '차에 기름을 넣은 것으로 보입니다.', '높음'], [/충전소/, '차를 충전한 것으로 보입니다.', '보통'], [/주차|파킹/, '주차 요금으로 보입니다.', '높음'], [/하이패스|고속도로|통행/, '고속도로 통행료로 보입니다.', '높음'], [/세차/, '세차 비용으로 보입니다.', '높음'],
[/택시|카카오 ?T\b|모빌리티/i, '택시를 탄 것으로 보입니다.', '보통'], [/고속버스|코레일|\bSRT\b/i, '버스나 기차표를 산 것으로 보입니다.', '높음'], [/티머니|지하철|버스/, '대중교통을 이용한 것으로 보입니다.', '높음'], [/항공|DAEHANHANGGONG|아시아나|진에어|티웨이/i, '항공권을 산 것으로 보입니다.', '보통'],
[/약국/, '약을 산 것으로 보입니다.', '높음'], [/병원|의원|의료원|치과|안과|내과|피부과|한방/, '진료를 받은 것으로 보입니다.', '높음'],
[/관리비|아파트아이/, '아파트 관리비를 낸 것으로 보입니다.', '높음'], [/한국전력|도시가스|수도요금/, '전기, 가스, 수도 요금으로 보입니다.', '높음'],
[/배달의민족|우아한형제들|요기요|쿠팡이츠/, '음식을 배달시킨 것으로 보입니다.', '높음'], [/GS25|\bCU\b|씨유|세븐일레븐|편의점/i, '편의점에서 간단한 먹거리나 생활용품을 산 것으로 보입니다.', '높음'],
[/ANTHROPIC|OPENAI|CHATGPT|CLAUDE/i, 'AI 서비스 이용료로 보입니다.', '높음'], [/VERCEL|GITHUB|CLOUDFLARE|ADOBE|MICROSOFT|NOTION/i, '프로그램이나 서버 이용료로 보입니다.', '높음'], [/넷플릭스|티빙|웨이브|왓챠|디즈니플러스|멜론|유튜브|SPOTIFY/i, '영상이나 음악 구독료로 보입니다.', '높음'], [/SKT|SK텔레콤|KT통신|LG유플러스/i, '휴대폰이나 인터넷 요금으로 보입니다.', '높음'],
[/이니시스|나이스페이|\bKCP\b|토스페이|네이버페이|카카오페이|페이코/i, '결제를 대신해 주는 회사 이름이라, 실제로 어디서 샀는지는 알 수 없습니다.', '낮음'],
];
const WHY = { 관리비: '집 관리비나 공과금으로 보입니다.', '통신·구독': '통신 요금이나 구독료로 보입니다.', 식비: '식사나 간식을 사 먹은 것으로 보입니다.', 카페: '커피나 음료를 산 것으로 보입니다.', '편의점·마트': '먹거리나 생활용품을 산 것으로 보입니다.', 의류: '옷이나 신발을 산 것으로 보입니다.', 쇼핑: '물건을 산 것으로 보입니다.', '교통·차량': '이동이나 차량에 쓴 것으로 보입니다.', 의료: '진료나 약에 쓴 것으로 보입니다.' };
// 석 달 이상 이어서 한 달에 한 번, 비슷한 날에 비슷한 금액으로 나간 결제인지 본다
const steady = (t, all, gap = 0.1) => { if (t.amt <= 0 || t.kind.startsWith('할부')) return 0; const day = (x) => +x.date.slice(8), near = (x) => { const d = Math.abs(day(x) - day(t)); return Math.min(d, 30 - d) <= 4; }; const ok = (ym) => { const l = all.filter((x) => x.ym === ym && x.name === t.name && !x.skip); return l.length === 1 && Math.abs(l[0].amt - t.amt) <= t.amt * gap && near(l[0]); }; if (!ok(t.ym)) return 0; let n = 1; for (const d of [-1, 1]) for (let k = d; ok(shift(t.ym, k)); k += d) n++; return n >= 3 ? n : 0; };
// 한 건의 상세 내용과 왜 썼는지에 대한 추정
const about = (t, all, months, label) => {
const same = all.filter((x) => x.name === t.name), here = same.filter((x) => x.ym === t.ym), used = new Set(same.map((x) => x.ym)).size, cat = label(t.cat), others = same.filter((x) => x.id !== t.id && x.amt > 0), usual = others.reduce((a, x) => a + x.amt, 0) / others.length, n = steady(t, all), hit = HINTS.find(([re]) => re.test(t.name)), [y, m, d] = t.date.split('-').map(Number), left = /^할부 (\d+)\/(\d+)회/.exec(t.kind);
let guess, basis, sure;
if (t.amt < 0) [guess, basis, sure] = ['취소했거나 돌려받은 금액으로 보입니다.', '금액이 0보다 작음', '높음'];
else if (t.own && t.cat !== NONE) [guess, basis, sure] = [WHY[cat] || `${cat}에 쓴 것으로 보입니다.`, '직접 정하신 분류', '높음'];
else if (hit) [guess, basis, sure] = [hit[1], `이름에 '${hit[0].exec(t.name)[0]}' 글자가 있음`, hit[2]];
else if (t.cat !== NONE) [guess, basis, sure] = [WHY[cat] || `${cat}에 쓴 것으로 보입니다.`, '가맹점 이름으로 정한 분류', '보통'];
else [guess, basis, sure] = ['이름만으로는 이유를 알기 어렵습니다. 분류를 정해 주시면 다음부터 참고합니다.', '업종을 알 수 있는 말이 없음', '낮음'];
if (n) { guess += ` ${n}개월 이어서 비슷한 금액이 나가는 정기 결제로 보입니다.`; basis += ', 매달 비슷한 날 비슷한 금액'; }
else if (others.length >= 3 && t.amt >= usual * 2 && t.amt - usual >= 10000) guess += ` 이곳에서 평소 쓰던 금액(평균 ${won(Math.round(usual))}원)보다 많습니다.`;
if (left) guess += +left[1] < +left[2] ? ` 나눠 내는 금액이고 ${left[2] - left[1]}번 더 남았습니다.` : ' 나눠 내던 금액이고 이번이 마지막입니다.';
return { guess, basis, sure: '확실한 정도: ' + sure, facts: [['언제', `${y}년 ${m}월 ${d}일 ${'일월화수목금토'[new Date(y, m - 1, d).getDay()]}요일`], ['어디서', t.name], ['결제 방식', t.chk ? t.kind + ', 결제금액에 넣지 않음' : t.kind], ['할인', t.ben ? won(t.ben) + '원' : '없음'], ['이 달 이곳에서', `${here.length}건, ${won(here.reduce((a, x) => a + x.amt, 0))}원`], ['그동안', `${months.length}개월 중 ${used}개월, 평균 ${won(Math.round(same.reduce((a, x) => a + x.amt, 0) / same.length))}원`]].map(([name, value]) => ({ name, value })) };
};
// 한 달 내역에 대한 의견. 중요한 것부터
const opinion = (all, ym, months, fee, label) => {
const of = (m) => all.filter((t) => t.ym === m && !t.skip), cur = of(ym), prev = shift(ym, -1), has = months.includes(prev), old = has ? of(prev) : [], tot = (m) => sumOf(of(m)) + (fee[m] || 0), now = tot(ym), out = [], add = (title, text) => out.push({ title, text });
const group = (l, key) => l.reduce((m, t) => m.set(t[key], (m.get(t[key]) || 0) + t.amt), new Map());
const gap = (key, a, b) => { const x = group(a, key), y = group(b, key); return [...new Set([...x.keys(), ...y.keys()])].map((id) => ({ id, d: (x.get(id) || 0) - (y.get(id) || 0) })); };
if (has) {
const d = now - tot(prev), up = d > 0, rate = tot(prev) > 0 ? Math.abs(d / tot(prev)) : 1;
if (rate < 0.03) add('전월과 비슷합니다', `차이가 ${won(Math.abs(d))}원입니다.`);
else {
const far = (l) => l.filter((r) => (up ? r.d > 0 : r.d < 0)).sort((a, b) => Math.abs(b.d) - Math.abs(a.d))[0], c = far(gap('cat', cur, old)), shop = c && far(gap('name', cur.filter((t) => t.cat === c.id), old.filter((t) => t.cat === c.id)));
add(`전월보다 ${won(Math.abs(d))}원 ${up ? '늘었습니다' : '줄었습니다'}`, c ? `가장 크게 ${up ? '늘어난' : '줄어든'} 분류는 ${label(c.id)}(${signed(c.d)}원)이고, 그중 ${shop.id}의 차이가 ${signed(shop.d)}원입니다.` : '수수료가 달라졌습니다.');
}
}
const twice = new Map(); for (const t of cur) if (t.amt >= 1000 && !t.kind.startsWith('할부')) { const k = `${t.date}|${t.name}|${t.amt}`; twice.set(k, [...(twice.get(k) || []), t]); }
for (const l of [...twice.values()].filter((l) => l.length > 1).sort((a, b) => b[0].amt - a[0].amt).slice(0, 2)) add('같은 결제가 두 번 이상 있습니다', `${l[0].date.slice(5).replace('-', '.')} ${l[0].name} ${won(l[0].amt)}원이 ${l.length}건입니다. 잘못 결제된 것이 아닌지 확인해 보세요.`);
const past = months.filter((m) => m < ym && m >= shift(ym, -6));
if (past.length >= 2) {
const more = [...group(cur, 'cat')].filter(([id]) => id !== NONE).map(([id, n]) => ({ id, n, avg: sumOf(all.filter((t) => past.includes(t.ym) && t.cat === id)) / past.length })).filter((r) => r.n >= r.avg * 1.5 && r.n - r.avg >= 30000).sort((a, b) => b.n - b.avg - (a.n - a.avg)).slice(0, 2);
for (const r of more) add(`${label(r.id)} 지출이 평소보다 많습니다`, r.avg > 0 ? `이번 달 ${won(r.n)}원으로, 직전 ${past.length}개월 평균 ${won(Math.round(r.avg))}원보다 ${won(Math.round(r.n - r.avg))}원 많습니다.` : `이번 달 ${won(r.n)}원이고, 직전 ${past.length}개월에는 없었습니다.`);
}
for (const t of cur) { const b = of(prev).filter((x) => x.name === t.name), n = b.length === 1 && cur.filter((x) => x.name === t.name).length === 1 ? steady(b[0], all.filter((x) => x.ym < ym), 0) : 0; if (n && b[0].amt !== t.amt && Math.abs(t.amt - b[0].amt) >= 500) add('정기 결제 금액이 바뀌었습니다', `${t.name}: ${won(b[0].amt)}원에서 ${won(t.amt)}원으로 ${t.amt > b[0].amt ? '올랐습니다' : '내렸습니다'}.`); }
const fixed = cur.filter((t) => steady(t, all)), fixedSum = sumOf(fixed);
if (fixed.length) add(`매달 나가는 결제가 ${fixed.length}건입니다`, `합계 ${won(fixedSum)}원${now > 0 ? `으로, 이번 결제금액의 ${Math.round((fixedSum / now) * 100)}%입니다` : '입니다'}. 쓰지 않는 것이 있는지 확인해 보세요.`);
const small = [...new Set(cur.map((t) => t.cat))].filter((id) => id !== NONE).map((id) => cur.filter((t) => t.cat === id && t.amt > 0 && t.amt < 15000)).filter((l) => l.length >= 8).sort((a, b) => sumOf(b) - sumOf(a))[0];
if (small) add(`${label(small[0].cat)}에서 작은 결제가 잦습니다`, `15,000원 미만 결제가 ${small.length}건이고, 모두 더하면 ${won(sumOf(small))}원입니다.`);
const plan = cur.map((t) => ({ t, m: /^할부 (\d+)\/(\d+)회/.exec(t.kind) })).filter((x) => x.m && +x.m[1] < +x.m[2]);
if (plan.length) add(`다음 달에도 할부가 ${plan.length}건 남아 있습니다`, `이번 달과 같은 금액이면 다음 달에 ${won(plan.reduce((a, x) => a + x.t.amt, 0))}원이 나갑니다.`);
const un = cur.filter((t) => t.cat === NONE);
if (un.length && sumOf(un) >= now * 0.1) add(`미분류가 ${un.length}건 있습니다`, `합계 ${won(sumOf(un))}원입니다. 분류를 정하면 의견이 더 정확해집니다.`);
if (!out.length) add('눈에 띄는 변화가 없습니다', has ? '' : '전월 명세서를 추가하면 비교한 의견도 나옵니다.');
return out;
};

// ---------- 화면 그리기: {{ }}, sc-if, sc-for 템플릿을 DOM으로 옮긴다 ----------
const EVENTS = { onclick: 'click', onscroll: 'scroll', onmouseenter: 'mouseenter', onmouseleave: 'mouseleave' };
const read = (path, s) => path.split('.').reduce((o, k) => (o == null ? o : o[k]), s);
const text = (t, s) => t.replace(/\{\{\s*([\w.]+)\s*\}\}/g, (_, p) => read(p, s) ?? '');
const only = (t) => /^\{\{\s*([\w.]+)\s*\}\}$/.exec(t)?.[1];
let serial = 0;
// 표 안에서는 모르는 태그가 밀려나므로 주석으로 바꿔 읽는다
const source = document.createElement('template');
source.innerHTML = document.getElementById('view').textContent.replace(/<sc-if value="\{\{ ([\w.]+) \}\}">/g, '<!--if $1-->').replace(/<sc-for list="\{\{ ([\w.]+) \}\}" as="(\w+)">/g, '<!--for $1 $2-->').replace(/<\/sc-(?:if|for)>/g, '<!--end-->');
const compile = (nodes) => { const root = [], stack = [root]; for (const n of nodes) { const top = stack.at(-1); if (n.nodeType === 8) { if (n.data === 'end') { stack.pop(); continue; } const [type, path, as] = n.data.split(' '), kids = []; top.push({ type, path, as, kids, id: ++serial }); stack.push(kids); } else if (n.nodeType === 3) { if (n.data.trim()) top.push({ type: 'text', data: n.data, id: ++serial }); } else top.push({ type: 'el', node: n, attrs: [...n.attributes].map((a) => [a.name, a.value, only(a.value)]), kids: compile(n.childNodes), id: ++serial }); } return root; };
const TREE = compile(source.content.childNodes);
const flat = (list, s, key, out) => { for (const t of list) { if (t.type === 'if') { if (read(t.path, s)) flat(t.kids, s, key, out); } else if (t.type === 'for') read(t.path, s).forEach((x, i) => flat(t.kids, { ...s, [t.as]: x }, key + '.' + i, out)); else out.push([t.id + key, t, s]); } return out; };
const patch = (parent, list, s) => {
const old = parent._kids || new Map(), kids = new Map(); let at = parent.firstChild;
for (const [key, t, scope] of flat(list, s, '', [])) {
const el = old.get(key) || (t.type === 'text' ? document.createTextNode('') : t.node.cloneNode(false)), fresh = !old.has(key); kids.set(key, el);
if (at === el) at = el.nextSibling; else parent.insertBefore(el, at);
if (t.type === 'text') { const v = text(t.data, scope); if (el.data !== v) el.data = v; continue; }
let value;
for (const [name, raw, path] of t.attrs) {
if (!raw.includes('{{')) continue;
if (fresh) el.removeAttribute(name);
if (name === 'ref') read(path, scope).current = el;
else if (name === 'onchange') el[el.tagName === 'SELECT' ? 'onchange' : 'oninput'] = read(path, scope);
else if (EVENTS[name]) el['on' + EVENTS[name]] = read(path, scope);
else if (name === 'value' && el.tagName !== 'OPTION') value = String(read(path, scope) ?? '');
else { const v = text(raw, scope); if (el.getAttribute(name) !== v) el.setAttribute(name, v); }
}
patch(el, t.kids, scope);
if (value !== undefined && el.value !== value) el.value = value;
}
for (const [key, el] of old) if (!kids.has(key)) el.remove();
parent._kids = kids;
};
