// 통합보고서 만들기 — 엑셀 읽기·계산·PPT 만들기 (리틀박)
// 네비의 build.py / merge.py (스타라이크 11월 통합리포트)를 브라우저로 옮긴 것. 화면은 관리자.html(네디), 여기는 계산과 PPT만.
// 필요: SheetJS(XLSX), PptxGenJS. 서버 호출은 관리자.html의 api() 를 씀.
(function () {
'use strict';

// ───────── 공통 도우미 ─────────
const PPTX_SRC = 'https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js';
function loadPptx() {
  if (window.PptxGenJS) return Promise.resolve();
  return new Promise((ok, no) => {
    const s = document.createElement('script'); s.src = PPTX_SRC;
    s.onload = ok; s.onerror = () => no(new Error('PPT 만드는 프로그램을 못 불러왔어요. 인터넷 연결을 확인하고 새로고침해 주세요.'));
    document.head.appendChild(s);
  });
}
const fmt = n => Math.round(n).toLocaleString('en-US');
const won = v => v.toLocaleString('en-US', {minimumFractionDigits: 1, maximumFractionDigits: 1}) + '원';
const f1 = v => v.toLocaleString('en-US', {minimumFractionDigits: 1, maximumFractionDigits: 1});
const priceText = p => p % 10000 === 0 ? `${p / 10000}만원` : `${fmt(p)}원`;
const pct = (a, b) => b ? Math.round(a / b * 100) : 0;
const clean = v => String(v ?? '').trim();
const pad = n => String(n).padStart(2, '0');

// '1.5만' → 15000, '숨김' → 'H', 빈칸·글자 → null  (merge.py num()과 같음)
function num(v) {
  if (v == null) return null;
  if (typeof v === 'number') return Math.round(v);
  const t = String(v).trim().replace(/,/g, '');
  if (!t) return null;
  if (t.includes('숨김')) return 'H';
  const m = t.match(/^([\d.]+)\s*(만|천|[KkMm])?$/);
  if (!m) return null;
  return Math.round(parseFloat(m[1]) * ({'만': 1e4, '천': 1e3, K: 1e3, k: 1e3, M: 1e6, m: 1e6}[m[2]] || 1));
}
function userOf(s) {
  const t = clean(s);
  const m = t.match(/tiktok\.com\/@([\w.]+)/) || t.match(/instagram\.com\/(?!p\/|reels?\/)([\w.]+)/);
  return (m ? m[1] : t.replace(/^@/, '')).replace(/\/$/, '');
}
function toDate(v) {
  if (v instanceof Date) return v;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 864e5));  // 엑셀 날짜 숫자
  const m = clean(v).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}
function readBook(file) {
  return file.arrayBuffer().then(b => XLSX.read(b, {type: 'array', cellDates: true}));
}
function rowsOf(ws) { return XLSX.utils.sheet_to_json(ws, {header: 1, raw: true, defval: ''}); }
function findHead(rows, must) {  // must: 머리글에 꼭 있어야 하는 글자
  for (let i = 0; i < Math.min(rows.length, 15); i++)
    if (rows[i].some(c => clean(c).replace(/\s/g, '').includes(must))) return i;
  return -1;
}
function colOf(head, ...names) {
  const h = head.map(c => clean(c).replace(/\s/g, ''));
  for (const n of names) { const i = h.findIndex(x => x.startsWith(n)); if (i >= 0) return i; }
  return -1;
}

// ───────── 입력 양식 ─────────
const RULES = [
  '숫자는 그대로 적어도 되고 1.5만, 3천처럼 적어도 숫자로 바뀌어요.',
  '좋아요·조회수·댓글을 숨긴 게시물은 "숨김"이라고 적어요. 표에는 "숨김"으로 나오고 합계·평균·TOP 5에서는 빠져요.',
  '비고에 "누락" 또는 "삭제"라고 적은 건은 보고서에서 빠져요. 친구공개 게시물도 "누락"으로 적어요.',
  '비고에 "중복"이라고 적은 줄은 섭외 인원에서도 빠져요.',
  '비고에 "블랙리스트"라고 적은 사람 자리는 빈자리 채움에 쓰지 않아요.',
  '구분에 "미국 여분"(또는 "여분")이라고 적은 줄은 빈자리 채움을 켰을 때만 미업로드 자리를 채워요. 보고서에는 그 자리 사람 아이디만 나와요.',
  '아직 안 올린 사람도 한 줄씩 적어요(영상 링크 빈칸). 섭외 인원과 미업로드 수가 여기서 나와요.',
  '사진 게시물은 조회수 집계에서 빠져요.',
  '2차 활용 칸은 O 또는 6개월이면 동의로 쳐요.',
  '광고주 보고서에는 아이디만 들어가요. 메일·이름·주소·전화번호는 이 엑셀에 적지 마세요.',
];
const SEED_HEAD = ['번호', '구분', '아이디', '채널', '영상 링크', '형태', '조회수', '좋아요', '댓글', '2차 활용', '비고'];
function template() {
  const wb = XLSX.utils.book_new();
  const ex = [
    [1, '국내', 'example_kr', '인스타', 'https://www.instagram.com/reel/XXXX/', '릴스', '1.5만', '숨김', 22, 'O', ''],
    [2, '국내', 'example_photo', '인스타', 'https://www.instagram.com/p/YYYY/', '사진', '', 35, 4, '6개월', ''],
    [3, '국내', 'not_yet', '인스타', '', '', '', '', '', '', ''],
    [4, '미국', 'example_us', '틱톡', 'https://www.tiktok.com/@example_us/video/123', '영상', 2830, 35, 10, '', ''],
    [5, '미국', 'gone_user', '틱톡', 'https://www.tiktok.com/@gone_user/video/456', '영상', '', '', '', '', '삭제'],
    [6, '미국 여분', 'example_us', '인스타', 'https://www.instagram.com/reel/ZZZZ/', '영상', 274, 39, 21, '', ''],
  ];
  const ws = XLSX.utils.aoa_to_sheet([SEED_HEAD, ...ex]);
  ws['!cols'] = [6, 10, 18, 8, 46, 8, 10, 10, 8, 9, 16].map(w => ({wch: w}));
  XLSX.utils.book_append_sheet(wb, ws, '수치 입력');
  const how = XLSX.utils.aoa_to_sheet([['수치 엑셀 적는 법'], [''], ...RULES.map((r, i) => [`${i + 1}. ${r}`]),
    [''], ['구분: 국내 / 미국 / 미국 여분'], ['채널: 인스타 / 틱톡 (비우면 영상 링크로 알아봐요)'], ['형태: 릴스 / 사진 / 영상'],
    [''], ['예시 줄(1~6번)은 지우고 적어 주세요.']]);
  how['!cols'] = [{wch: 110}];
  XLSX.utils.book_append_sheet(wb, how, '작성 방법');
  XLSX.writeFile(wb, '통합보고서_시딩수치_입력양식.xlsx');
}

// ───────── 시딩 수치 엑셀 읽기 ─────────
async function readSeeding(file) {
  const wb = await readBook(file);
  const warnings = [];
  let rows = null, h = -1;
  for (const n of wb.SheetNames) { const r = rowsOf(wb.Sheets[n]); const i = findHead(r, '아이디'); if (i >= 0) { rows = r; h = i; break; } }
  if (!rows) throw new Error("'아이디' 칸이 있는 시트를 못 찾았어요. 입력 양식을 받아서 적어 주세요.");
  const head = rows[h];
  const C = {g: colOf(head, '구분'), u: colOf(head, '아이디'), ch: colOf(head, '채널'), url: colOf(head, '영상링크', '게시물링크', '협찬링크', '업로드링크'),
    kind: colOf(head, '형태'), v: colOf(head, '조회수'), l: colOf(head, '좋아요'), c: colOf(head, '댓글'), re: colOf(head, '2차'), note: colOf(head, '비고', '메모')};
  if (C.url < 0) throw new Error("'영상 링크' 칸을 못 찾았어요. 입력 양식을 받아서 적어 주세요.");
  const out = {kr: [], us: []};
  rows.slice(h + 1).forEach((r, i) => {
    const user = userOf(r[C.u]); const url = clean(r[C.url]).split('?')[0];
    if (!user && !url) return;
    const g = clean(C.g >= 0 ? r[C.g] : '');
    const note = clean(C.note >= 0 ? r[C.note] : ''), kind = clean(C.kind >= 0 ? r[C.kind] : '');
    const tiktok = /tiktok/i.test(clean(r[C.ch])) || /tiktok\.com/.test(url);
    const grp = /미국|us/i.test(g) ? 'us' : /국내|kr/i.test(g) ? 'kr' : (tiktok ? 'us' : 'kr');
    if (!g) warnings.push(`${i + h + 2}번째 줄(@${user}): 구분이 비어서 ${grp === 'us' ? '미국' : '국내'}으로 넣었어요.`);
    const image = /사진|이미지|캐러셀/.test(kind);
    const V = num(C.v >= 0 ? r[C.v] : null), L = num(C.l >= 0 ? r[C.l] : null), Cm = num(C.c >= 0 ? r[C.c] : null);
    out[grp].push({line: i + h + 2, user, url, extra: g.includes('여분'),
      platform: tiktok ? 'TikTok' : 'Instagram', type: grp === 'kr' ? (image ? 'image' : 'reel') : 'video',
      views: image || V === 'H' ? null : V, views_hidden: !image && V === 'H', likes: L === 'H' ? null : L, comments: Cm === 'H' ? null : Cm,
      reuse_ok: ['O', 'o', '6개월'].includes(clean(C.re >= 0 ? r[C.re] : '')), reuse_6m: clean(C.re >= 0 ? r[C.re] : '') === '6개월',
      drop: /누락|삭제/.test(note) || kind.includes('삭제'), dup: note.includes('중복'), black: note.includes('블랙리스트'), posted: !!url});
  });
  const sum = (list, fill) => {
    const base = list.filter(x => !x.extra && !x.dup);
    const posts = base.filter(x => x.posted && !x.drop);
    const dropped = base.filter(x => x.posted && x.drop).map(x => ({user: x.user, why: '누락·삭제로 빠짐'}));
    const empty = base.filter(x => !x.posted || x.drop);
    const extras = list.filter(x => x.extra && x.posted && !x.drop);
    return {target: base.length, posts: posts.length, views_n: posts.filter(x => x.views != null).length,
      hidden_n: posts.filter(x => x.views_hidden || x.likes == null || x.comments == null).length,
      not_up: empty.length, extras: extras.length, dup_n: list.filter(x => x.dup).length,
      fillable: Math.min(extras.length, empty.filter(x => !x.black).length), dropped, rows: list};
  };
  // 빈 수치 알림
  for (const g of ['kr', 'us']) out[g].filter(x => x.posted && !x.drop && x.views == null && !x.views_hidden && x.type !== 'image')
    .forEach(x => warnings.push(`@${x.user}: 조회수가 비어 있어요. 숨긴 거면 "숨김"이라고 적어 주세요.`));
  return {kr: sum(out.kr), us: sum(out.us), warnings};
}

// 국내/미국 게시물 목록 확정 (빈자리 채움 포함)
function seedPosts(sec, fill, group) {
  const base = sec.rows.filter(x => !x.extra && !x.dup);
  const strip = x => ({user: x.user, url: x.url, platform: x.platform, type: x.type, views: x.views, views_hidden: x.views_hidden,
    likes: x.likes, comments: x.comments, reuse_ok: x.reuse_ok});
  const slots = base.map(x => x.posted && !x.drop ? strip(x) : null);
  if (fill && group === 'us') {
    const extras = sec.rows.filter(x => x.extra && x.posted && !x.drop);
    let k = 0;
    base.forEach((x, i) => { if (!slots[i] && !x.black && k < extras.length) slots[i] = {...strip(extras[k++]), user: x.user}; });
  }
  return {posts: slots.filter(Boolean), target: base.length, reuse_6m: sec.rows.some(x => x.reuse_6m)};
}

// ───────── 블로그 보고서 엑셀 읽기 ─────────
// 시트 = 상품. 머리글에 '발행링크'가 있는 시트만. 칸: 블로그명 / 발행링크 / 발행날짜 (+ 있으면 제목·좋아요(공감)·댓글)
async function readBlog(file) {
  const wb = await readBook(file);
  const products = [], warnings = [];
  for (const name of wb.SheetNames) {
    const rows = rowsOf(wb.Sheets[name]); const h = findHead(rows, '발행링크');
    if (h < 0) continue;
    const head = rows[h];
    const C = {bn: colOf(head, '블로그명'), url: colOf(head, '발행링크'), d: colOf(head, '발행날짜', '발행일'),
      t: colOf(head, '제목'), l: colOf(head, '좋아요', '공감'), c: colOf(head, '댓글')};
    const items = [];
    rows.slice(h + 1).forEach(r => {
      const url = clean(r[C.url]); if (!/blog\.naver\.com/.test(url)) return;
      const d = toDate(r[C.d]);
      items.push({no: items.length + 1, blogname: clean(r[C.bn]), url: url.split('?')[0], dateObj: d, date: d ? `${pad(d.getMonth() + 1)}.${pad(d.getDate())}` : '',
        title: C.t >= 0 ? clean(r[C.t]) : '', likes: C.l >= 0 ? num(r[C.l]) : null, comments: C.c >= 0 ? num(r[C.c]) : null});
    });
    if (!items.length) continue;
    const ds = items.map(x => x.dateObj).filter(Boolean).sort((a, b) => a - b);
    const period = ds.length ? `${ds[0].getFullYear()}.${pad(ds[0].getMonth() + 1)}.${pad(ds[0].getDate())} ~ ${pad(ds.at(-1).getMonth() + 1)}.${pad(ds.at(-1).getDate())}` : '';
    const [pre, post] = name.includes(')') ? name.split(')') : ['', name];
    products.push({sheet: name, kind: (pre || '인플루언서') + ' 블로그', short: post.trim(), items: items.map(({dateObj, ...x}) => x), period});
  }
  if (!products.length) throw new Error("'발행링크' 칸이 있는 시트를 못 찾았어요. 블로그 체험단 보고서 엑셀이 맞는지 확인해 주세요.");
  const need = products.flatMap(p => p.items).filter(x => !x.title || x.likes == null || x.comments == null);
  if (need.length) await fillBlog(need, warnings);
  return {products, warnings};
}
// 제목·좋아요·댓글이 빈 글: 구글 서버가 공개 페이지를 읽어서 채움. 못 읽으면 알림만 (엑셀 칸에 적어 올리면 됨)
async function fillBlog(items, warnings) {
  for (let i = 0; i < items.length; i += 20) {
    const part = items.slice(i, i + 20);
    let r = null;
    try { r = await api({action: 'report_link_stats', urls: part.map(x => x.url)}); } catch (e) {}
    const got = (r && r.items) || [];
    part.forEach((x, k) => {
      const g = got[k] || {};
      if (!x.title && g.title) x.title = g.title;
      if (!x.blogname && g.blogname) x.blogname = g.blogname;
      if (x.likes == null && g.likes != null) x.likes = g.likes;
      if (x.comments == null && g.comments != null) x.comments = g.comments;
      if (!x.title || x.likes == null || x.comments == null) warnings.push(`${x.blogname || x.url}: 제목·좋아요·댓글을 자동으로 못 읽었어요. 엑셀에 '제목', '좋아요', '댓글' 칸을 만들어 적어 주세요.`);
    });
  }
}

// ───────── 화면 값(spec) → 보고서 데이터 ─────────
// spec = {client, month, baseDate, ae, email, phone, coverSub, price:{kr, us}, parts:{blog, kr, us},
//         blog:[{sheet, kind, short, product, keywords, target, items, period, shots:[{file, cap}]}],
//         seeding (readSeeding 결과), fill, krProduct, usProduct}
function dateKo(v) { const d = toDate(v); return d ? `${d.getFullYear()}년 ${d.getMonth() + 1}월 ${d.getDate()}일` : clean(v); }
// 관리자.html(네디 화면)이 넘기는 spec 이름을 여기 이름으로 맞춤
function normSpec(s) {
  if (!s || s._norm) return s;
  const sd = s.seeding || {};
  const kindOf = sheet => { const pre = String(sheet || '').split(')'); return pre.length > 1 && pre[0].trim() ? pre[0].trim() + ' 블로그' : '인플루언서 블로그'; };
  return {_norm: true, client: s.adv ?? s.client, month: s.month, baseDate: s.base_date ?? s.baseDate, ae: s.ae, email: s.email, phone: s.phone,
    coverSub: s.subtitle ?? s.coverSub, price: s.price, parts: s.parts,
    blog: (s.blog || []).map(b => ({sheet: b.sheet, kind: b.kind || kindOf(b.sheet), short: b.short, product: b.full || b.product || b.short,
      keywords: String(b.keyword ?? b.keywords ?? '').split(/\s*[,·]\s*/).filter(Boolean).join(' · '), target: b.goal ?? b.target,
      items: b.items || [], period: b.period || '', shots: (b.shots || []).map(x => ({file: x.file, cap: x.caption ?? x.cap ?? ''}))})),
    seeding: (sd.kr || sd.us) ? {kr: sd.kr, us: sd.us} : null, fill: sd.fill_empty ?? s.fill,
    krProduct: s.kr_product ?? s.krProduct, usProduct: s.us_product ?? s.usProduct};
}
function toData(spec) {
  spec = normSpec(spec);
  const P = spec.parts || {};
  const blog = P.blog ? (spec.blog || []).map(b => ({kind: b.kind || '인플루언서 블로그', product_short: b.short, product: b.product || b.short,
    keywords: b.keywords || '', target: +b.target || b.items.length, done: b.items.length, period: b.period, items: b.items})) : [];
  const kw = P.blog ? (spec.blog || []).filter(b => (b.shots || []).length).map(b => ({product_short: b.short, shots: b.shots})) : [];
  const kr = P.kr && spec.seeding && spec.seeding.kr ? seedPosts(spec.seeding.kr, false, 'kr') : null;
  const us = P.us && spec.seeding && spec.seeding.us ? seedPosts(spec.seeding.us, !!spec.fill, 'us') : null;
  const items = blog.flatMap(c => c.items);
  const contents = blog.map(c => ({kind: c.kind, sub: c.product_short, done: c.done, target: c.target}));
  if (kr) contents.push({kind: '인스타그램 시딩', sub: '국내 · ' + (spec.krProduct || ''), done: kr.posts.length, target: kr.target});
  if (us) contents.push({kind: usChannelName(us.posts) + ' 시딩', sub: '미국 · ' + (spec.usProduct || ''), done: us.posts.length, target: us.target});
  const bar = [];
  if (blog.length) bar.push(['블로그 발행', `${items.length}/${blog.reduce((a, c) => a + c.target, 0)}건`],
    ['블로그 좋아요', fmt(items.reduce((a, x) => a + (+x.likes || 0), 0))], ['블로그 댓글', fmt(items.reduce((a, x) => a + (+x.comments || 0), 0))]);
  if (kr || us) bar.push(['시딩 게시', `${(kr ? kr.posts.length : 0) + (us ? us.posts.length : 0)}건`]);
  return {client: spec.client, month_label: spec.month, base_date: dateKo(spec.baseDate), cover_sub: spec.coverSub || coverSub(spec), year: coverYear(spec), usKinds: usKinds(spec),
    month: clean(spec.month).replace(/\D/g, ''), brand: clean(spec.client),  // 네비 build.py 표지가 읽는 이름
    media: media(spec), ae: spec.ae, email: spec.email, phone: spec.phone, price: {kr: +(spec.price || {}).kr || 50000, us: +(spec.price || {}).us || 50000},
    contents, contents_bar: bar, blog, kw, kr, us, krProduct: spec.krProduct || '', usProduct: spec.usProduct || ''};
}
function usChannelName(posts) { const tt = posts.some(p => p.platform === 'TikTok'), ig = posts.some(p => p.platform !== 'TikTok'); return tt && ig ? '인스타, 틱톡' : tt || !ig ? '틱톡' : '인스타그램'; }
function media(spec) {
  const P = spec.parts || {}, m = [];
  if (P.blog) m.push('네이버 블로그');
  const us = P.us && spec.seeding && spec.seeding.us ? spec.seeding.us.rows : [];
  if (P.kr || us.some(x => x.platform !== 'TikTok')) m.push('인스타그램');
  if (us.some(x => x.platform === 'TikTok')) m.push('틱톡');
  return m.join(' · ');
}
// 미국 쪽 채널 이름: 올린 줄의 채널로 정함 (둘 다면 '인스타그램 · 틱톡')
function usKinds(spec) {
  const rows = spec.seeding && spec.seeding.us ? spec.seeding.us.rows.filter(x => x.posted && !x.drop && !x.dup && (!x.extra || spec.fill)) : [];
  return {tt: rows.some(x => x.platform === 'TikTok'), ig: rows.some(x => x.platform !== 'TikTok')};
}
// 표지 '마케팅 리포트' 아래 한 줄 (최종본: "인플루언서 블로그 · 국내 인스타그램 시딩 · 미국 인스타그램 · 틱톡 시딩")
function coverSub(spec) {
  spec = normSpec(spec);
  const P = spec.parts || {}, k = usKinds(spec), parts = [];
  if (P.blog) parts.push('인플루언서 블로그');
  if (P.kr) parts.push('국내 인스타그램 시딩');
  if (P.us) parts.push(`미국 ${k.tt && k.ig ? '인스타그램 · 틱톡' : k.ig ? '인스타그램' : '틱톡'} 시딩`);
  return parts.join(' · ');
}
// 표지 큰 숫자의 연도: 보고 월이 기준일 월보다 뒤면 작년 (12월 보고를 1월에 만들 때)
function coverYear(spec) {
  const d = toDate(spec.baseDate), m = +clean(spec.month).replace(/\D/g, '');
  if (!d) return new Date().getFullYear();
  return m > d.getMonth() + 1 ? d.getFullYear() - 1 : d.getFullYear();
}

// ───────── 몇 쪽인지 ─────────
function kwGroups(shots) { const per = shots.length % 4 === 0 || shots.length <= 4 ? 4 : 3; const g = []; for (let i = 0; i < shots.length; i += per) g.push(shots.slice(i, i + per)); return g; }
function pageCount(spec) {
  const D = toData(spec);
  return 2 + D.blog.reduce((a, c) => a + Math.max(1, Math.ceil(c.items.length / 10)), 0) + D.kw.reduce((a, k) => a + kwGroups(k.shots).length, 0)
    + (D.kr ? 6 : 0) + (D.us ? 6 : 0);
}

// ───────── PPT 그리기 (build.py 그대로) ─────────
const PUR = '5B6BBF', PUR_L = 'D8DCF0', PANEL = 'EDEDF5', GRAY = '8A8A95', DARK = '111111', ORG = 'FF7417', BLK = '121212';
const F_XB = 'Pretendard ExtraBold', F_R = 'Pretendard', F_M = 'Pretendard Medium', F_SB = 'Pretendard SemiBold';
const IN = v => v / 96;  // build.py 좌표(1280×720 픽셀) → 인치
let CLEAR = null;  // 링크용 투명 그림 (글자 위에 겹쳐 눌리게)
function clearPng() { if (!CLEAR) { const c = document.createElement('canvas'); c.width = c.height = 4; CLEAR = c.toDataURL('image/png'); } return CLEAR; }

function estLines(t, widthPx, sizePt) {
  let w = 0;
  for (const ch of String(t)) w += sizePt * (ch.codePointAt(0) > 0x2E80 ? 1.0 : 0.55) * 96 / 72;
  return Math.max(1, Math.ceil(w / widthPx));
}
function makeDeck() {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  const S = {
    slide(bg) { const s = pptx.addSlide(); if (bg) s.background = {color: bg}; return s; },
    rect(s, x, y, w, h, fill, shape, line, radius) {
      const o = {x: IN(x), y: IN(y), w: IN(w), h: IN(h), line: line ? {color: line, width: 0.75} : {type: 'none'}};
      if (fill) o.fill = {color: fill}; else o.fill = {type: 'none'};
      if (radius) o.rectRadius = radius;
      s.addShape(shape || pptx.ShapeType.rect, o);
    },
    // runs: 문자열 또는 줄 목록. 줄은 문자열 또는 [글자, {옵션}] 조각 목록
    text(s, x, y, w, h, runs, size = 12, color = DARK, font = F_R, o = {}) {
      const lines = Array.isArray(runs) ? runs : [runs];
      const out = [];
      lines.forEach((line, li) => {
        const segs = Array.isArray(line) ? line : [[line, {}]];
        segs.forEach(([t, so], si) => {
          const f = so.font || font;
          const ro = {fontFace: f, fontSize: so.size || size, color: so.color || color, bold: so.bold ?? o.bold ?? false};
          if (so.underline ?? o.underline) ro.underline = {style: 'sng'};
          if (so.link) ro.hyperlink = {url: so.link};
          if (si === segs.length - 1 && li < lines.length - 1) ro.breakLine = true;
          out.push({text: t, options: ro});
        });
      });
      s.addText(out, {x: IN(x), y: IN(y), w: IN(w), h: IN(h), margin: 0, wrap: o.wrap !== false, valign: {t: 'top', m: 'middle', b: 'bottom'}[o.anchor || 't'],
        align: {l: 'left', c: 'center', r: 'right'}[o.align || 'l'], lineSpacingMultiple: o.spacing, fontFace: font, fontSize: size, color, autoFit: false});
    },
    link(s, x, y, w, h, url) { if (url) s.addImage({data: clearPng(), x: IN(x), y: IN(y), w: IN(w), h: IN(h), hyperlink: {url}}); },
    vline(s, x, y1, y2, color, width, dash) { s.addShape(pptx.ShapeType.line, {x: IN(x), y: IN(y1), w: 0, h: IN(y2 - y1), line: {color, width, dashType: dash || 'solid'}}); },
    donut(s, x, y, d, vals, colors, hole = 50) {
      s.addChart(pptx.ChartType.doughnut, [{name: 's', labels: vals.map((_, i) => String(i)), values: vals}],
        {x: IN(x), y: IN(y), w: IN(d), h: IN(d), holeSize: hole, firstSliceAng: 0, chartColors: colors, showLegend: false, showTitle: false,
          showLabel: false, showValue: false, showPercent: false, dataBorder: {pt: 0, color: 'FFFFFF'}});
    },
  };
  return {pptx, S};
}
function segLabelPos(cx, cy, r, vals, idx) {
  const tot = vals.reduce((a, b) => a + b, 0), a0 = vals.slice(0, idx).reduce((a, b) => a + b, 0) / tot, a1 = vals.slice(0, idx + 1).reduce((a, b) => a + b, 0) / tot;
  const ang = (a0 + a1) / 2 * 2 * Math.PI;
  return [cx + r * Math.sin(ang), cy - r * Math.cos(ang)];
}
function imgOf(file) {
  return new Promise((ok, no) => {
    const rd = new FileReader();
    rd.onload = () => { const im = new Image(); im.onload = () => ok({data: rd.result, w: im.naturalWidth, h: im.naturalHeight}); im.onerror = () => no(new Error(file.name + ' 그림을 못 읽었어요.')); im.src = rd.result; };
    rd.onerror = () => no(new Error(file.name + ' 그림을 못 읽었어요.'));
    rd.readAsDataURL(file);
  });
}

async function draw(D) {
  await loadPptx();
  const {pptx, S} = makeDeck();
  const {text, rect} = S;
  // 표지
  {
    // 최종본(스타라이크_11월_통합리포트_표지수정) 표지: 왼쪽 파란 면에 연도·큰 월, 오른쪽에 제목·건수. 담당자·연락처 줄은 없음
    const s = S.slide();
    rect(s, 0, 0, 452, 720, PUR);
    text(s, 64, 64, 300, 24, String(D.year), 16, 'D6DAF2', F_SB, {wrap: false});
    text(s, 52, 300, 380, 230, clean(D.month_label).replace(/\D/g, ''), 190, 'FFFFFF', F_XB, {anchor: 'b', wrap: false, spacing: 0.8});
    text(s, 66, 498, 300, 40, '월 결과 보고', 22, 'FFFFFF', F_SB, {wrap: false});
    text(s, 532, 132, 640, 24, `${clean(D.client)} 인플루언서 캠페인`.trim(), 15, PUR, F_SB, {wrap: false});
    text(s, 532, 164, 700, 100, '마케팅 리포트', 58, DARK, F_XB, {wrap: false});
    text(s, 532, 262, 700, 26, D.cover_sub, 14, '555555', F_M, {wrap: false});
    rect(s, 532, 352, 684, 2, 'DADDEB');
    const k = D.usKinds || {}, stats = [];
    if (D.blog.length) stats.push([D.blog.reduce((a, c) => a + c.done, 0), '블로그 발행']);
    if (D.kr) stats.push([D.kr.posts.length, '국내 인스타그램 게시']);
    if (D.us) stats.push([D.us.posts.length, `미국 ${k.tt && k.ig ? '인스타 · 틱톡' : k.ig ? '인스타그램' : '틱톡'} 게시`]);
    stats.forEach(([n, lab], i) => {
      const x = 532 + i * 228;
      if (i) rect(s, x - 22, 392, 1, 100, 'E3E5EF');
      text(s, x, 384, 200, 70, [[[fmt(n), {}], [' 건', {size: 18, font: F_SB}]]], 44, PUR, F_XB, {anchor: 'b', wrap: false});
      text(s, x, 464, 210, 22, lab, 13, DARK, F_SB, {wrap: false});
    });
  }
  // 목차
  {
    const s = S.slide();
    text(s, 56, 52, 600, 60, D.month_label + ' 내용', 33, PUR, F_XB, {wrap: false});
    const cols = [[86, 120, 333], [468, 509, 715], [851, 893, 1098]];
    D.contents.forEach((it, i) => {
      const c = cols[i % 3], ry = Math.floor(i / 3) * 152;
      text(s, c[0], 199 + ry, 50, 48, String(i + 1), 30, PUR, F_XB, {wrap: false});
      text(s, c[1], 187 + ry, 220, 26, it.kind, 16, PUR, F_XB, {wrap: false});
      text(s, c[1], 214 + ry, 220, 20, it.sub, 12, '555555', F_R, {bold: true, wrap: false});
      text(s, c[1], 239 + ry, 220, 20, `${it.done}/${it.target}(${pct(it.done, it.target)}%)`, 12, DARK, F_R, {wrap: false});
      S.donut(s, c[2], 174 + ry, 96, [it.done || 0.0001, Math.max(it.target - it.done, 0) || 0.0001], [PUR, PUR_L], 50);
    });
    rect(s, 56, 607, 1168, 56, PANEL, pptx.ShapeType.roundRect, null, 0.08);
    const segs = [];
    D.contents_bar.forEach(([a, b], j) => { if (j) segs.push(['          ', {}]); segs.push([a + ' ', {color: '555555'}]); segs.push([b, {font: F_XB, color: PUR}]); });
    if (segs.length) text(s, 56, 607, 1168, 56, [segs], 13.5, '555555', F_M, {align: 'c', anchor: 'm'});
  }
  // 블로그 목록
  let side = 'r';
  for (const camp of D.blog) {
    const pages = Math.max(1, Math.ceil(camp.items.length / 10));
    for (let pg = 1; pg <= pages; pg++) {
      const items = camp.items.slice((pg - 1) * 10, pg * 10);
      const s = S.slide();
      rect(s, side === 'r' ? 1254 : 0, 0, 26, 720, PUR);
      side = side === 'r' ? 'l' : 'r';
      text(s, 56, 50, 340, 46, camp.kind, 28.5, PUR, F_XB, {wrap: false});
      text(s, 56, 101, 340, 30, camp.product_short + (pages > 1 ? ` (${pg}/${pages})` : ''), 18, PUR, F_XB, {wrap: false});
      rect(s, 384, 52, 830, 98, 'F0F0F7');
      const lab = (x, y, t) => text(s, x, y, 120, 18, t, 11, PUR, F_XB, {wrap: false});
      const val = (x, y, t, sz = 11, f = F_R) => text(s, x, y, 700, 18, t, sz, GRAY, f, {wrap: false});
      lab(406, 66, '진행 체험단'); val(488, 66, `${camp.done}/${camp.target} (${pct(camp.done, camp.target)}%)`);
      lab(652, 66, '체험단 진행 기간'); val(764, 66, camp.period);
      lab(406, 92, '진행 제품'); val(475, 92, camp.product, 10.5, F_SB);
      lab(406, 118, '진행 키워드'); val(488, 118, camp.keywords, 10.5, F_SB);
      S.vline(s, 632, 180, 650, '9A9AA5', 1.25, 'sysDot');
      items.forEach((it, k) => {
        const col = Math.floor(k / 5), row = k % 5;
        const [nx, tx, rx] = col === 0 ? [78, 112, 608] : [654, 689, 1185];
        const y = 180 + row * 94;
        text(s, nx - 4, y + 1, 30, 22, String((pg - 1) * 10 + k + 1), 13, DARK, F_R, {wrap: false});
        let t = it.title || '(제목 없음)'; if (t.length > 62) t = t.slice(0, 61) + '…';
        const nl = Math.min(2, estLines(t, 362, 12.5));
        text(s, tx, y, 362, 25 * nl, t, 12.5, DARK, F_R, {underline: true, spacing: 1.0});
        text(s, tx, y + 25 * nl + 2, 360, 16, it.blogname, 9.5, GRAY, F_R, {wrap: false});
        S.link(s, tx, y, 362, 25 * nl, it.url);
        text(s, rx - 140, y + 1, 140, 20, `좋아요 ${it.likes ?? '-'} 댓글 ${it.comments ?? '-'}`, 11.5, DARK, F_R, {align: 'r', wrap: false});
      });
    }
  }
  // 키워드 노출 캡처
  for (const kw of D.kw) {
    for (const group of kwGroups(kw.shots)) {
      const s = S.slide();
      text(s, 56, 52, 1100, 60, [[['핵심키워드 노출', {}], ['  ' + kw.product_short, {size: 18, font: F_M, color: GRAY}]]], 33, PUR, F_XB, {wrap: false});
      const centers = [190, 488, 788, 1088], BW = 280, BH = 330, CY = 380;
      for (let i = 0; i < group.length; i++) {
        const im = await imgOf(group[i].file);
        const sc = Math.min(BW / im.w, BH / im.h), iw = im.w * sc, ih = im.h * sc, x = centers[i] - iw / 2, y = CY - ih / 2;
        s.addImage({data: im.data, x: IN(x), y: IN(y), w: IN(iw), h: IN(ih)});
        rect(s, x, y, iw, ih, null, null, 'D9D9D9');
        text(s, centers[i] - 150, 633, 300, 20, group[i].cap || '', 11.5, DARK, F_R, {align: 'c', wrap: false});
      }
    }
  }
  // 시딩
  for (const sec of sections(D)) seeding(S, pptx, D, sec);
  return pptx;
}

function footer(S, s, n) {
  S.text(s, 1150, 674, 72, 14, String(n), 9, '444444', F_R, {align: 'r', wrap: false});
}
function head(S, s, tag, title, desc) {
  S.text(s, 58, 48, 600, 18, tag, 11, ORG, F_R, {bold: true, wrap: false});
  S.text(s, 58, 74, 1150, 50, title, 31.5, DARK, F_XB, {wrap: false});
  if (desc) S.text(s, 58, 137, 1150, 22, desc, 13, '444444', F_R, {wrap: false});
}
const median = a => { if (!a.length) return 0; const b = [...a].sort((x, y) => x - y), m = b.length >> 1; return b.length % 2 ? b[m] : (b[m - 1] + b[m]) / 2; };

function seeding(S, pptx, D, sec) {
  const {text, rect} = S;
  const P = sec.posts, n = P.length, cost = sec.price, cT = priceText(cost);
  const vposts = P.filter(p => p.views != null), lposts = P.filter(p => p.likes != null);
  const tv = vposts.reduce((a, p) => a + p.views, 0), tl = lposts.reduce((a, p) => a + p.likes, 0), tc = P.reduce((a, p) => a + (p.comments || 0), 0);
  const nv = vposts.length, avg = nv ? tv / nv : 0, med = median(vposts.map(p => p.views));
  const cpv = tv ? cost * nv / tv : 0, cpvAll = tv ? cost * n / tv : 0;
  P.forEach(p => { p.cpv = p.views ? cost / p.views : null; });
  const [A, B] = sec.split;
  // 표지
  {
    const s = S.slide(BLK);
    text(s, 64, 200, 600, 26, sec.eyebrow, 15, 'DDDDDD', F_R, {wrap: false});
    text(s, 64, 240, 700, 140, sec.cover_title, 39, 'FFFFFF', F_XB, {spacing: 1.05});
    [`집계 기준일 : ${D.base_date}`, '캠페인 유형 : 제품 제공 협찬 시딩 (Gifted)', `제품 : ${sec.product}`, `채널 : ${sec.channel}`,
      `게시 완료 : ${n}건 (${A[0]} ${A[1]} · ${B[0]} ${B[1]})`].forEach((t, i) => text(s, 64, 424 + i * 29, 600, 20, t, 12.5, 'DDDDDD', F_R, {wrap: false}));
    rect(s, 798, 150, 400, 400, ORG, pptx.ShapeType.ellipse);
    text(s, 798, 268, 400, 125, `${n}건`, 78, DARK, F_XB, {align: 'c', wrap: false});
    text(s, 798, 396, 400, 26, '게시 완료', 16, DARK, F_R, {bold: true, align: 'c', wrap: false});
  }
  // 요약
  {
    const s = S.slide(); head(S, s, 'SUMMARY', '캠페인 전체 요약');
    const cNull = P.some(p => p.comments == null);
    const cards = [[`${n}`, '건', '게시 완료', `${A[0]} ${A[1]}건 · ${B[0]} ${B[1]}건`],
      [fmt(tv), '회', '총 조회수', `${sec.view_basis} ${nv}건 기준`],
      [fmt(tl), '건', '총 좋아요', lposts.length < n ? `좋아요 공개 ${lposts.length}건 기준` : `게시 ${n}건 기준`],
      [fmt(tc), '건', '총 댓글', cNull ? `댓글 공개 ${P.filter(p => p.comments != null).length}건 기준` : `게시 ${n}건 기준`],
      [fmt(Math.round(avg)), '회', '게시물당 평균 조회', `중앙값 ${fmt(Math.round(med))}회`],
      [f1(cpv), '원', '평균 CPV', `건당 ${cT} ÷ 조회수 기준`]];
    cards.forEach(([big, unit, lab, sub], i) => {
      const x = 58 + (i % 3) * 248, y = 158 + Math.floor(i / 3) * 214, hi = i === 5;
      rect(s, x, y, 230, 196, hi ? ORG : 'F4F4F4');
      text(s, x + 22, y + 26, 210, 46, [[[big, {}], ['  ' + unit, {size: 15, font: F_R, bold: true}]]], 28.5, DARK, F_XB, {wrap: false});
      text(s, x + 22, y + 92, 200, 22, lab, 13.5, DARK, F_R, {bold: true, wrap: false});
      text(s, x + 22, y + 128, 200, 18, sub, 10, hi ? '222222' : '555555', F_R, {wrap: false});
    });
    rect(s, 812, 158, 410, 410, DARK);
    text(s, 840, 186, 360, 24, '이번 리포트에서 짚는 세 가지', 14, ORG, F_R, {bold: true, wrap: false});
    const lines = [];
    sec.points(n, tv, nv, avg, cpv, P).forEach(([a, b], j) => {
      if (j) lines.push([['', {size: 6}]]);
      lines.push([[`${j + 1}. ${a} `, {font: F_SB, bold: true, color: 'FFFFFF'}], [b, {color: 'E8E8E8'}]]);
    });
    text(s, 840, 226, 356, 320, lines, 11.5, 'E8E8E8', F_R, {spacing: 1.25});
    text(s, 58, 626, 1170, 18, sec.sum_note(n, nv, lposts.length), 10, '555555', F_R, {wrap: false});
    footer(S, s, 2);
  }
  // 진행 현황
  {
    const s = S.slide(); head(S, s, '01  진행 현황', `진행 현황: ${n}건 게시 완료`, sec.status_desc);
    sec.donuts.forEach(([title, vals, labs, cols], ci) => {
      const x0 = 58 + ci * 382;
      text(s, x0, 192, 340, 22, title, 13.5, DARK, F_R, {bold: true, wrap: false});
      const cx = x0 + 176, cy = 354, d = 240;
      S.donut(s, cx - d / 2, cy - d / 2, d, vals.map(v => v || 0.0001), cols, 50);
      vals.forEach((v, k) => {
        if (!v) return;
        const [lx, ly] = segLabelPos(cx, cy, 90, vals, k);
        text(s, lx - 40, ly - 11, 80, 22, `${v}건`, 13.5, DARK, F_R, {bold: true, align: 'c', wrap: false});
      });
      const lg = [];
      labs.forEach((l, k) => { lg.push(['■ ', {color: cols[k], size: 12}]); lg.push([l + (k < labs.length - 1 ? '     ' : ''), {color: '333333'}]); });
      text(s, cx - 170, 491, 340, 20, [lg], 12, '333333', F_R, {align: 'c', wrap: false});
      text(s, cx - 170, 527, 340, 18, labs.map((l, k) => `${l} ${vals[k]}건`).join(' · '), 10.5, '666666', F_R, {align: 'c', wrap: false});
    });
    rect(s, 822, 192, 400, 420, 'F0F0F0');
    let y = 218;
    for (const blk of sec.panel) {
      text(s, 848, y, 350, 22, blk[0], 13.5, DARK, F_R, {bold: true, wrap: false}); y += 30;
      if (blk[1]) { text(s, 848, y, 350, 48, [[[blk[1], {}], [blk[2], {size: 14, font: F_R, bold: true, color: '666666'}]]], 30, DARK, F_XB, {wrap: false}); y += 58; }
      text(s, 848, y, 350, 120, blk[3], 10.5, '333333', F_R, {spacing: 1.35});
      y += 26 * estLines(blk[3], 350, 10.5) + 28;
    }
    footer(S, s, 3);
  }
  // CPV
  {
    const s = S.slide(); head(S, s, '02  CPV', `평균 CPV는 ${f1(cpv)}원입니다`, `건당 진행 단가 ${cT} ÷ 조회수 기준으로 계산했습니다.`);
    [['집행 비용', `${sec.view_basis} ${nv}건 × ${fmt(cost)}원`, `${fmt(cost * nv)}원`, 'F0F0F0'],
     ['총 조회수', `${sec.view_basis} ${nv}건 합계`, `${fmt(tv)}회`, 'F0F0F0'],
     ['평균 CPV', '집행 비용 ÷ 총 조회수', `${f1(cpv)}원`, ORG]].forEach(([a, b, c, bg], i) => {
      const y = 196 + i * 118;
      rect(s, 58, y, 400, 100, bg);
      text(s, 84, y + 26, 200, 24, a, 15, DARK, F_R, {bold: true, wrap: false});
      text(s, 84, y + 58, 260, 16, b, 8.5, '555555', F_R, {wrap: false});
      text(s, 250, y + 26, 190, 50, c, 25, DARK, F_XB, {align: 'r', wrap: false});
    });
    const top = [...vposts].sort((a, b) => b.views - a.views).slice(0, 5);
    text(s, 674, 192, 300, 22, '조회수 TOP 5 계정의 CPV', 13.5, DARK, F_R, {bold: true, wrap: false});
    const mx = top.length ? Math.max(...top.map(p => p.cpv)) : 1;
    top.forEach((p, i) => {
      const y = 244 + i * 56;
      text(s, 674, y + 6, 130, 20, '@' + p.user, 10.5, '333333', F_R, {align: 'r', wrap: false});
      const bw = 330 * p.cpv / mx;
      rect(s, 818, y, bw, 38, i === 0 ? ORG : BLK);
      text(s, 818 + bw + 8, y + 9, 90, 20, won(p.cpv), 11, DARK, F_R, {bold: true, wrap: false});
    });
    S.vline(s, 815, 236, 530, '999999', 1.5);
    if (top.length) text(s, 58, 584, 1150, 20, `조회수 상위 5개 계정의 CPV는 ${f1(top[0].cpv)}~${f1(Math.max(...top.map(p => p.cpv)))}원으로, 전체 평균(${f1(cpv)}원)보다 크게 낮습니다.`, 12.5, DARK, F_R, {bold: true, wrap: false});
    if (nv < n) text(s, 58, 626, 1170, 16, `조회수가 표시되지 않는 ${sec.noview_label} ${n - nv}건의 비용까지 포함해 ${n}건 전체(${fmt(cost * n)}원)로 계산하면 평균 CPV는 ${f1(cpvAll)}원입니다.`, 10, '555555', F_R, {wrap: false});
    footer(S, s, 4);
  }
  // TOP 5
  const topSlide = (key, tag, title, desc, unit, heads, pg) => {
    const s = S.slide(); head(S, s, tag, title, desc);
    const top = P.filter(p => p[key] != null).sort((a, b) => b[key] - a[key]).slice(0, 5);
    text(s, 58, 192, 200, 22, key === 'views' ? '조회수' : '댓글 수', 13.5, DARK, F_R, {bold: true, wrap: false});
    const mxv = top.length ? top[0][key] || 1 : 1;
    top.forEach((p, i) => {
      const y = 244 + i * 56;
      text(s, 58, y + 9, 138, 20, '@' + p.user, 10.5, '333333', F_R, {align: 'r', wrap: false});
      const bw = 250 * p[key] / mxv;
      rect(s, 210, y, bw, 38, i === 0 ? ORG : BLK);
      text(s, 210 + bw + 10, y + 9, 100, 20, `${fmt(p[key])}${unit}`, 11, DARK, F_R, {bold: true, wrap: false});
    });
    S.vline(s, 207, 236, 514, '999999', 1.5);
    text(s, 58, 538, 400, 22, `TOP 5 합계 ${fmt(top.reduce((a, p) => a + p[key], 0))}${unit}`, 13, DARK, F_XB, {wrap: false});
    const X = [577, 648, 862, 960, 1060, 1150, 1222];
    rect(s, 577, 192, 645, 46, DARK);
    heads.forEach((h, j) => text(s, X[j] + (j === 1 ? 16 : 0), 192, X[j + 1] - X[j] - (j === 1 ? 16 : 0), 46, h, 11.5, 'FFFFFF', F_R, {bold: true, align: j === 1 ? 'l' : 'c', anchor: 'm', wrap: false}));
    top.forEach((p, i) => {
      const y = 238 + i * 53;
      rect(s, 577, y, 645, 53, 'FFFFFF', null, 'E2E2E2');
      const vals = {'순위': String(i + 1), '계정': '@' + p.user, '조회수': p.views != null ? fmt(p.views) : (p.views_hidden ? '숨김' : '-'),
        CPV: p.cpv ? won(p.cpv) : '-', '좋아요': p.likes != null ? fmt(p.likes) : '숨김', '댓글': p.comments != null ? fmt(p.comments) : '숨김'};
      heads.forEach((h, j) => {
        const acc = h === '계정';
        text(s, X[j] + (j === 1 ? 16 : 0), y, X[j + 1] - X[j] - (j === 1 ? 16 : 0), 53, vals[h], 11.5, acc ? '1A4FD6' : DARK, acc ? F_XB : F_R,
          {bold: h === heads[2], align: j === 1 ? 'l' : 'c', anchor: 'm', wrap: false, underline: acc});
      });
      for (let j = 1; j < 6; j++) S.vline(s, X[j], y, y + 53, 'E2E2E2', 0.75);
      S.link(s, X[1] + 16, y + 14, X[2] - X[1] - 30, 26, p.url);
    });
    text(s, 577, 516, 645, 16, sec.top_note[key](top), 10, '555555', F_R, {wrap: false});
    footer(S, s, pg);
  };
  topSlide('views', '03  조회수 TOP 5', '조회수가 가장 높은 계정 TOP 5', `조회수가 확인된 ${sec.view_basis} ${nv}건 중 상위 5개 계정입니다. 계정명을 누르면 해당 게시물로 이동합니다.`, '회',
    ['순위', '계정', '조회수', 'CPV', '좋아요', '댓글'], 5);
  topSlide('comments', '04  댓글 TOP 5', '댓글이 가장 많은 계정 TOP 5', `게시 ${n}건 중 댓글 수 상위 5개 계정입니다. 계정명을 누르면 해당 게시물로 이동합니다.`, '건',
    ['순위', '계정', '댓글', '조회수', 'CPV', '좋아요'], 6);
}

function topRange(P, cost) {
  const v = P.filter(p => p.views).sort((a, b) => b.views - a.views).slice(0, 5).map(p => cost / p.views);
  return v.length ? [Math.min(...v), Math.max(...v)] : [0, 0];
}
function bothNote(P, top) {
  const tvUsers = new Set(P.filter(p => p.views).sort((a, b) => b.views - a.views).slice(0, 5).map(p => p.user));
  return top.filter(p => tvUsers.has(p.user)).map(p => p.user);
}
function sections(D) {
  const out = [];
  const month = D.month_label;
  if (D.kr) {
    const P = D.kr.posts.map(p => ({...p})), n = P.length, cost = D.price.kr, cT = priceText(cost);
    const reels = P.filter(p => p.type === 'reel').length, imgs = n - reels;
    const pub = P.filter(p => p.likes != null).length, hid = n - pub;
    const agree = P.filter(p => p.reuse_ok).length, tgt = D.kr.target;
    const vh = P.filter(p => p.views_hidden).length, ch = P.filter(p => p.comments == null).length;
    out.push({posts: P, price: cost, eyebrow: '인플루언서 협찬 시딩 · 국내', cover_title: ['Instagram 협찬 시딩', `${month} 캠페인 결과 리포트`],
      product: D.krProduct, channel: 'Instagram (릴스 · 피드)', split: [['릴스', reels], ['이미지', imgs]], view_basis: '릴스', noview_label: '게시물',
      points: (n, tv, nv, avg, cpv, P) => { const [lo, hi] = topRange(P, cost);
        return [[`${n}건 게시를 마쳤습니다.`, `릴스 ${reels}건, 이미지 ${imgs}건이며 ${agree}명(${pct(agree, n)}%)이 2차 활용에 동의했습니다.`],
          [`총 ${fmt(tv)}회가 조회됐습니다.`, `릴스 ${nv}건 기준으로, 게시물당 평균 조회는 ${fmt(Math.round(avg))}회입니다.`],
          [`평균 CPV는 ${f1(cpv)}원입니다.`, `조회수 TOP 5 계정은 ${f1(lo)}~${f1(hi)}원으로 평균보다 크게 낮습니다.`]]; },
      sum_note: (n, nv, nl) => `조회수는 이미지 ${imgs}건과 조회수를 숨긴 릴스 ${vh}건을 제외한 ${nv}건 기준입니다. CPV = (건당 ${cT} × ${nv}건) ÷ 총 조회수. 좋아요는 숨김 ${n - nl}건 제외 ${nl}건, 댓글은 숨김 ${ch}건 제외 ${n - ch}건 기준입니다.`,
      status_desc: '게시 형태와 좋아요 공개 여부, 2차 활용 동의 현황을 정리했습니다.',
      donuts: [[`게시 형태 (${n}건)`, [reels, imgs], ['릴스', '이미지 · 캐러셀'], [ORG, 'D9D9D9']], [`좋아요 공개 여부 (${n}건)`, [pub, hid], ['공개', '숨김'], [ORG, 'D9D9D9']]],
      panel: [['2차 활용 동의', `${agree}명`, ` / ${n}명`, `동의 ${agree}명 · 미동의 ${n - agree}명. 동의한 콘텐츠는 광고 소재 등으로 다시 쓸 수 있습니다.` + (D.kr.reuse_6m ? ' (6개월 기한 동의 포함)' : '')],
        [`좋아요 숨김 ${hid}건`, '', '', `좋아요 집계에서만 뺐습니다. 조회수는 이미지 ${imgs}건과 조회수 숨김 릴스 ${vh}건을 빼고 계산했습니다.`],
        [`미업로드 ${tgt - n}명`, '', '', `섭외 ${tgt}명 중 ${n}명이 게시를 마쳤습니다. 나머지 ${tgt - n}명은 업로드 일정을 계속 확인하고 있습니다.`]],
      top_note: {views: () => `CPV = 건당 ${cT} ÷ 조회수입니다.`,
        // 최종본: 국내 댓글 TOP 5 아래 '둘 다 포함' 문장은 뺌. 좋아요 숨김이 표에 있을 때만 설명
        comments: top => top.some(p => p.likes == null) ? '좋아요 "숨김"은 크리에이터가 좋아요 수를 숨긴 게시물입니다.' : ''}});
  }
  if (D.us) {
    const P = D.us.posts.map(p => ({...p})), n = P.length, cost = D.price.us, cT = priceText(cost);
    const tt = P.filter(p => p.platform === 'TikTok').length, ig = n - tt, tgt = D.us.target;
    const chName = tt && ig ? 'TikTok · Instagram 릴스' : tt ? 'TikTok' : 'Instagram 릴스';
    out.push({posts: P, price: cost, eyebrow: '인플루언서 협찬 시딩 · 미국', cover_title: [`미국 ${tt && ig ? '인스타, 틱톡' : tt || !ig ? 'TikTok' : 'Instagram'} 협찬 시딩`, `${month} 캠페인 결과 리포트`],
      product: D.usProduct, channel: chName, split: [['틱톡', tt], ['인스타 릴스', ig]], view_basis: '영상', noview_label: '게시물',
      points: (n, tv, nv, avg, cpv, P) => { const [lo, hi] = topRange(P, cost);
        return [[`${n}건 게시를 마쳤습니다.`, `틱톡 ${tt}건, 인스타 릴스 ${ig}건이며 섭외 ${tgt}명 중 ${pct(n, tgt)}%가 업로드했습니다.`],
          [`총 ${fmt(tv)}회가 조회됐습니다.`, `영상 ${nv}건 기준으로, 게시물당 평균 조회는 ${fmt(Math.round(avg))}회입니다.`],
          [`평균 CPV는 ${f1(cpv)}원입니다.`, `조회수 TOP 5 계정은 ${f1(lo)}~${f1(hi)}원으로 평균보다 크게 낮습니다.`]]; },
      sum_note: (n, nv) => `조회수·좋아요·댓글은 ${D.base_date} 기준입니다. 조회수는 조회수를 숨긴 ${n - nv}건을 제외한 ${nv}건 기준입니다. CPV = (건당 ${cT} × ${nv}건) ÷ 총 조회수.`,
      status_desc: '게시 채널과 업로드 현황을 정리했습니다.',
      donuts: [[`게시 채널 (${n}건)`, [tt, ig], ['틱톡', '인스타 릴스'], [ORG, 'D9D9D9']], [`업로드 현황 (${tgt}명)`, [n, tgt - n], ['업로드', '미업로드'], [ORG, 'D9D9D9']]],
      panel: [['업로드 완료', `${n}명`, ` / ${tgt}명`, `섭외 ${tgt}명 중 ${n}명이 업로드했습니다. 틱톡 ${tt}건, 인스타그램 릴스 ${ig}건입니다.`],
        [`미업로드 ${tgt - n}명`, '', '', '업로드 일정을 계속 확인하고 있습니다. 제품 미수령을 주장하거나 연락이 끊긴 인원은 블랙리스트로 관리합니다.']],
      top_note: {views: () => `CPV = 건당 ${cT} ÷ 조회수입니다.`,
        comments: top => { const both = bothNote(P, top); return both.length ? both.map(u => '@' + u).join(', ') + '은 조회수·댓글 TOP 5에 모두 포함됐습니다.' : ''; }}});
  }
  return out;
}

async function build(spec) {
  spec = normSpec(spec);
  const D = toData(spec);
  const pptx = await draw(D);
  const name = `${clean(spec.client) || '광고주'}_${clean(spec.month)}_통합리포트.pptx`.replace(/[\\/:*?"<>|]/g, '_');
  await pptx.writeFile({fileName: name});
  return name;
}

// ───────── 네비에게 점검 요청 ─────────
// 화면 값 + 캡처 + 자동으로 만든 초안 PPT를 구글 드라이브 '통합보고서 요청' 폴더에 넣음. 네비가 PC에서 꺼내 점검·수정.
const b64of = buf => { const u = new Uint8Array(buf); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
async function apiOk(body) { const r = await api(body); if (!r) throw new Error('관리자 키를 다시 넣어 주세요.'); if (r.error) throw new Error(r.error); return r; }
async function sendRequest(spec, text, onStep) {
  text = clean(text);
  if (!text) throw new Error('네비에게 부탁할 내용을 적어 주세요.');
  const step = t => { if (onStep) onStep(t); };
  const s = normSpec(spec);
  const shots = [];
  const light = {...spec, blog: (spec.blog || []).map((b, i) => ({...b, shots: (b.shots || []).map((x, j) => {
    const name = `캡처_${i + 1}_${String(j + 1).padStart(2, '0')}_${(x.file && x.file.name || 'img.png').replace(/[\\/:*?"<>|]/g, '_')}`;
    shots.push({name, file: x.file}); return {name, caption: x.caption ?? x.cap ?? ''};
  })}))};
  step('요청 글을 보내는 중…');
  const r = await apiOk({action: 'report_req_new', client: s.client, month: s.month, text, spec: light});
  // 네비 build.py가 바로 읽는 모양(final.json과 같음). 캡처는 파일 이름으로
  const D = toData(s); let n = 0;
  D.kw = D.kw.map(k => ({product_short: k.product_short, shots: k.shots.map(x => ({file: shots[n++].name, cap: x.cap}))}));
  await apiOk({action: 'report_req_file', id: r.id, name: 'data.json', mime: 'application/json', b64: b64of(new TextEncoder().encode(JSON.stringify(D, null, 1)))});
  for (let k = 0; k < shots.length; k++) {
    step(`캡처 올리는 중… (${k + 1}/${shots.length})`);
    await apiOk({action: 'report_req_file', id: r.id, name: shots[k].name, mime: shots[k].file.type || 'image/png', b64: b64of(await shots[k].file.arrayBuffer())});
  }
  try {
    step('초안 PPT 만드는 중…');
    const pptx = await draw(toData(s));
    const b64 = await pptx.write({outputType: 'base64'});
    step('초안 PPT 올리는 중…');
    await apiOk({action: 'report_req_file', id: r.id, name: '초안_자동.pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', b64});
  } catch (e) { /* 초안이 안 만들어져도 요청은 감 (네비가 spec으로 다시 만듦) */ }
  return {id: r.id};
}
async function listRequests() { return (await apiOk({action: 'report_req_list'})).items || []; }

window.REPORT = {RULES, template, readBlog, readSeeding, pageCount, build, num, sendRequest, listRequests, coverSub,
  _draw: draw, _toData: toData};  // _ 로 시작하는 건 시험용
})();
