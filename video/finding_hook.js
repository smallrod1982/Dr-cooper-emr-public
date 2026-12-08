// finding_hook.js -- for the doctors' video on the X-ray finding page only
// (video\build_video.ps1 -Video finding). Puts a made-up server inside a copy of
// finding_form.html: made-up patients, drawn placeholders instead of real films,
// and a write that goes nowhere. Nothing leaves the page, no real patient data
// is used, Cooper and the film databases are not touched.
//
// The copy is built as  <FINDING_API stub + DEMO_BACKEND>  ...page...  <DEMO_SCENE>
// and opened as finding_demo.html#s=<scene>.

// ---------------------------------------------------------------- DEMO_BACKEND
//__BACKEND__
const FINDING_API = { token: 'demo' };
(function () {
  try { localStorage.clear(); } catch (e) {}
  window.alert = () => {}; window.confirm = () => true;
  // The clinic's templates as Cooper brings them into the chart.
  const PERIO = 'periodontal condition : []healthy \r\n                        []Gingivitis \r\n                        []Periodontitis';
  const PANO = 'took pano film\r\nx-ray finding :\r\nmissing : \r\ncrown and bridge:\r\nimpaction :\r\n' + PERIO;
  const PA = 'Taking X-ray Periapical FILM \r\nx ray finding \r\nMissing :\r\nCrown and bridge :\r\nimpaction :\r\ncaries : \r\nresidual root :\r\n' + PERIO;
  const BW = 'Taking X-ray  \r\nX-ray finding :';
  const row = (id, name, date, doctor, code, codeName, tooth, tpl, films) => ({ id: String(id), pid: String(id).padStart(9, '0'), visitNo: 1, name, date, today: false, doctor,
    code, codeName, tooth, state: '只有範本，還沒填', elsewhere: false, inList: false, sign: '', text: tpl, template: tpl, films });
  const rows = [
    row(1, '示範病患', '2026/11/10', '陳醫師', '012711', '初診診察費-Panoramic radiography齒顎全景X光片攝影', 'FM', PANO, ['pano']),
    row(2, '王小明', '2026/11/13', '陳醫師', '012711', '初診診察費-Panoramic radiography齒顎全景X光片攝影', 'FM', PANO, ['pano']),
    row(3, '李小華', '2026/11/20', '陳醫師', '34001C', '根尖周X光攝影', 'UA', PA, ['pa1', 'pa2', 'pa3']),
    row(4, '張大同', '2026/11/20', '陳醫師', '34002C', '咬翼式X光攝影', 'DD', BW, ['bw1', 'bw2']),
    row(5, '林美玲', '2026/11/27', '陳醫師', '012711', '初診診察費-Panoramic radiography齒顎全景X光片攝影', 'FM', PANO, ['pano']),
    row(6, '周志明', '2026/12/03', '陳醫師', '34001C', '根尖周X光攝影', 'LL LR', PA, ['pa2', 'pa1']),
    row(7, '吳淑芬', '2026/11/12', '林醫師', '34002C', '咬翼式X光攝影', 'DD', BW, ['bw1', 'bw2']),
    row(8, '黃建國', '2026/11/26', '林醫師', '012711', '初診診察費-Panoramic radiography齒顎全景X光片攝影', 'FM', PANO, ['pano']),
  ];
  // Drawn placeholders: shapes that say "a film goes here", nothing from a real patient.
  const uri = svg => 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
  const tooth = (x, y, w, h, up) => `<rect x="${x}" y="${up ? y : y + h * .45}" width="${w}" height="${h * .55}" rx="${w * .28}" fill="#d5d8dc"/>` +
    `<path d="M${x + w * .18} ${up ? y + h * .5 : y + h * .5} L${x + w * .5} ${up ? y + h * 1.25 : y - h * .25} L${x + w * .82} ${up ? y + h * .5 : y + h * .5} Z" fill="#aeb3b9"/>`;
  const film = (w, h, body, label) => uri(`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}"><defs><radialGradient id="g" cx="50%" cy="50%" r="70%"><stop offset="0" stop-color="#565b62"/><stop offset="1" stop-color="#101214"/></radialGradient></defs>` +
    `<rect width="${w}" height="${h}" rx="${Math.round(h * .09)}" fill="url(#g)"/>${body}<text x="${w / 2}" y="${h - 26}" text-anchor="middle" font-family="Microsoft JhengHei" font-size="${Math.round(h * .05)}" fill="#e6e8eb">（示意圖）${label}</text></svg>`);
  const rowOf = (n, x0, y, w, gap, h, up) => Array.from({ length: n }, (_, i) => tooth(x0 + i * (w + gap), y, w, h, up)).join('');
  const FILMS = {
    'pano.png': film(1600, 800, '<ellipse cx="800" cy="380" rx="640" ry="250" fill="none" stroke="#7b8088" stroke-width="60" opacity=".45"/>' + rowOf(14, 290, 250, 62, 11, 110, false) + rowOf(14, 290, 400, 62, 11, 110, true), '這裡會顯示這次就診的環口片'),
    'pa1.png': film(900, 700, rowOf(4, 150, 210, 130, 24, 210, true), '根尖片 1'),
    'pa2.png': film(900, 700, rowOf(3, 190, 200, 150, 30, 230, true), '根尖片 2'),
    'pa3.png': film(700, 900, rowOf(3, 120, 330, 130, 30, 230, false), '根尖片 3'),
    'bw1.png': film(900, 700, rowOf(4, 140, 60, 135, 22, 200, false) + '<rect x="90" y="322" width="720" height="56" rx="10" fill="#c9ccd1" opacity=".8"/>' + rowOf(4, 140, 400, 135, 22, 200, true), '咬翼片（右）'),
    'bw2.png': film(900, 700, rowOf(4, 160, 60, 130, 22, 200, false) + '<rect x="90" y="322" width="720" height="56" rx="10" fill="#c9ccd1" opacity=".8"/>' + rowOf(4, 160, 400, 130, 22, 200, true), '咬翼片（左）'),
  };
  const kind = n => n === 'pano' ? '環口片' : '根尖片／咬翼片';
  let live = false;
  // The page's own request function (declared further down in this script, so it exists already).
  api = async (path, body) => {
    const u = new URL(path, 'http://demo/'), p = u.pathname, id = u.searchParams.get('id');
    await new Promise(r => setTimeout(r, 30));
    if (p === '/api/list') return { rows: rows.map(r => Object.assign({}, r)), total: 46, live };
    if (p === '/api/films') { const r = rows.find(x => x.id === id); return { films: r.films.map(n => ({ file: n + '.png', kind: kind(n), date: r.date, source: n === 'pano' ? 'EzDent-i' : 'Dimaxis' })), notes: [] }; }
    if (p === '/api/write') { window.demoWrites = (window.demoWrites || []).concat([body]); return { ok: true, live }; }
    if (p === '/api/mode') { live = !!body.live; return { live }; }
    // AI drafts: a fixed, made-up reading per kind of film. No AI service is called.
    if (p === '/api/ai/info') return { provider: 'demo', label: '示範用的 AI', model: '示範模型', hasKey: true };
    if (p === '/api/ai/draft') {
      const r = rows.find(x => x.id === body.id);
      if (r.name === '林美玲') throw new Error('找不到這次就診的 X 光片');
      if (r.code !== '012711') throw new Error('AI 只判讀環口片，這一筆不是環口片的代碼');    // as the real server answers
      const second = r.name === '王小明';
      const fields = second ? { missing: '38 48', crown_bridge: '', impaction: '18 28', residual_root: '' } : { missing: '18 28 38 48', crown_bridge: '16 26 crown, 44-46 bridge', impaction: '', residual_root: '36' };
      r.ai = { version: 2, lineIkey: +r.id, code: r.code, at: '2026-12-08T09:30:00', pc: 'DEMO', model: '示範模型', filmDate: r.date, olderFilm: '', fields,
        boneLoss: second ? 'none' : 'moderate', periodontal: second ? 'gingivitis' : 'periodontitis', notes: second ? [] : ['下顎前牙區影像重疊，看不清楚'] };
      return Object.assign({}, r.ai);
    }
    throw new Error('demo');
  };
  // Film addresses (/api/film?...&f=name) become the drawn placeholders.
  const map = v => { const m = String(v).match(/^\/api\/film.*[?&]f=([^&]+)/); return m ? (FILMS[decodeURIComponent(m[1])] || v) : v; };
  const d = Object.getOwnPropertyDescriptor(HTMLImageElement.prototype, 'src');
  Object.defineProperty(HTMLImageElement.prototype, 'src', { configurable: true, get() { return d.get.call(this); }, set(v) { d.set.call(this, map(v)); } });
  const fix = img => { const s = img.getAttribute('src') || ''; if (s.startsWith('/api/film')) img.src = s; };
  new MutationObserver(ms => { for (const m of ms) for (const n of m.addedNodes) { if (n.tagName === 'IMG') fix(n); else if (n.querySelectorAll) n.querySelectorAll('img').forEach(fix); } }).observe(document.documentElement, { childList: true, subtree: true });
})();
//__END_BACKEND__

// ---------------------------------------------------------------- DEMO_SCENE
//__SCENE__
(async function () {
  const s = new URLSearchParams(location.hash.slice(1)).get('s') || 'list';
  const wait = ms => new Promise(r => setTimeout(r, ms));
  const mark = e => { if (e) { e.style.outline = '5px solid #f59e0b'; e.style.outlineOffset = '3px'; e.style.borderRadius = '8px'; } return e; };
  const field = label => { const r = [...document.querySelectorAll('#fields .frow')].find(x => (x.querySelector('.lb') || {}).textContent && x.querySelector('.lb').textContent.trim().toLowerCase().startsWith(label)); return r && r.querySelector('input[type=text]'); };
  const type = (label, v) => { const i = field(label); if (i) { i.value = v; i.oninput(); } return i; };
  const tick = word => { const l = [...document.querySelectorAll('#fields .opt')].find(x => x.textContent.trim().toLowerCase() === word); if (l) { const c = l.querySelector('input'); c.checked = true; c.onchange(); } return l; };
  for (let i = 0; i < 60 && !rows.length; i++) await wait(100);
  $('doctor').value = '陳醫師'; $('doctor').onchange(); await wait(700);
  if (s === 'list') { mark($('doctor')); $('list').style.boxShadow = 'inset 0 0 0 5px #f59e0b'; document.activeElement.blur(); return; }

  // A pano: the template as boxes and ticks.
  type('missing', '18 28 38 48'); type('crown', '14-16 bridge'); type('residual', '46'); tick('periodontitis');
  if (s === 'fill') { mark($('fields')); mark($('preview')); document.activeElement.blur(); return; }

  await write(); await wait(700);
  if (s === 'written') { toast('練習寫入完成（Cooper 沒有變）：示範病患'); clearTimeout(toast.h); mark(document.querySelector('#list .pt.done')); mark($('writeBtn')); document.activeElement.blur(); return; }

  // Periapicals: every film of the day side by side.
  select('3'); await wait(900);
  if (s === 'grid') { mark($('tools')); document.activeElement.blur(); return; }
  document.querySelector('#grid .tile').click(); await wait(500);
  if (s === 'grid_hide') { mark($('thumbs')); mark($('filmInfo')); document.activeElement.blur(); return; }

  // Leaving with something filled in and not written: the question.
  type('caries', '11 21 M'); move(1); await wait(300);
  if (s === 'ask') return;
  $('askStay').onclick(); await wait(200);
  $('modeBtn').onclick(); await wait(400);
  if (s === 'live') { mark($('mode')); mark($('writeBtn')); document.activeElement.blur(); return; }
})();
//__END_SCENE__
