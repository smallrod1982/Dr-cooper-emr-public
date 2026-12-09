// perio_guide_hook.js -- for the doctors' guide only (docs/build_perio_guide.ps1).
// Puts a copy of perio_form.html into clinic mode with a made-up server
// inside the page: made-up patients, a drawn placeholder instead of a real
// panoramic film, and a fixed "AI reading". Nothing leaves this page, no
// real patient data is used, and no AI service is called.
//
// The copy is built as  <PERIO_API stub + DEMO_BACKEND>  ...page...  <DEMO_SCENE>
// and opened as perio_guide_demo.html#s=<scene>.

// ---------------------------------------------------------------- DEMO_BACKEND
//__BACKEND__
const PERIO_API = { token: 'demo' };
(function () {
  document.documentElement.setAttribute('data-theme', 'light');
  try { localStorage.clear(); } catch (e) {}
  window.alert = () => {}; window.confirm = () => true; window.prompt = () => null;
  const v = (codes, date) => ({ codes, date });
  const courses = [
    { key: 'a_1150902', pid: '000000001', name: '示範病患', sex: '女', age: 62, doctor: '陳醫師', idNo: 'A200000001', visits: [v(['91021C'], '2026/09/02'), v(['91022C'], '2026/09/16'), v(['91023C'], '2026/11/25')] },
    { key: 'b_1151020', pid: '000000002', name: '王小明', sex: '男', age: 55, doctor: '陳醫師', idNo: 'A100000002', visits: [v(['91021C'], '2026/10/20'), v(['91022C'], '2026/11/03')] },
    { key: 'c_1151124', pid: '000000003', name: '李小華', sex: '女', age: 47, doctor: '陳醫師', idNo: 'A200000003', visits: [v(['91021C'], '2026/11/24')] },
    { key: 'd_1150812', pid: '000000004', name: '張大同', sex: '男', age: 58, doctor: '陳醫師', idNo: 'A100000004', visits: [v(['91021C'], '2026/08/12'), v(['91022C'], '2026/08/26'), v(['91023C'], '2026/10/07')] },
  ];
  const records = {};
  window.__demoRecords = records;
  const now = () => { const d = new Date(2026, 10, 28, 10, 32, 0); return d.getFullYear() + '-11-28T10:32:00'; };
  // What the AI layer would return: film facts only (status + bone-loss grades).
  const deep = [17, 16, 26, 27, 36, 37, 47, 11, 21, 31, 41];
  const reading = { schema: 'perio-pano-v2', film_ok: true, note: '（示範資料）下顎前牙區與左右大臼齒有些重疊，骨高度以最可能的判讀為準。', teeth: {}, at: '2026-11-28T10:30:00', ai: { provider: 'claude', label: 'Claude（Anthropic）', model: 'claude-sonnet-5-5' } };
  for (const t of [18,17,16,15,14,13,12,11,21,22,23,24,25,26,27,28,48,47,46,45,44,43,42,41,31,32,33,34,35,36,37,38]) {
    const st = [18, 28, 38, 48].includes(t) ? 'missing' : (t === 46 ? 'implant' : 'natural');
    const g = st !== 'natural' ? null : (deep.includes(t) ? (t % 10 >= 6 ? 'severe' : 'moderate') : (t % 10 >= 4 ? 'mild' : 'none'));
    reading.teeth[t] = { status: st, bone_loss_mesial: g, bone_loss_distal: g === 'severe' ? 'moderate' : g };
  }
  const pano = '<svg xmlns="http://www.w3.org/2000/svg" width="1600" height="640"><defs><radialGradient id="g" cx="50%" cy="55%" r="65%"><stop offset="0" stop-color="#5a5f66"/><stop offset="1" stop-color="#0c0e10"/></radialGradient></defs><rect width="1600" height="640" fill="url(#g)"/>' +
    '<path d="M260 250 Q800 120 1340 250" stroke="#c9ccd1" stroke-width="46" fill="none" stroke-dasharray="40 14" opacity=".75"/><path d="M280 420 Q800 560 1320 420" stroke="#c9ccd1" stroke-width="46" fill="none" stroke-dasharray="40 14" opacity=".75"/>' +
    '<text x="800" y="345" text-anchor="middle" font-family="Microsoft JhengHei" font-size="40" fill="#e6e8eb">（示意圖）這裡會顯示病患在 EzDent-i 的環口片</text></svg>';
  const json = (o, st) => new Response(JSON.stringify(o), { status: st || 200, headers: { 'Content-Type': 'application/json' } });
  const statusOf = k => { const r = records[k]; return r ? { savedAt: r.savedAt, finishedAt: r.finishedAt, finishedSummary: r.finishedSummary, summary: r.summary } : null; };
  window.fetch = async (url, opt) => {
    const u = new URL(url, 'http://demo/'), p = u.pathname, key = u.searchParams.get('key');
    const c = courses.find(x => x.key === key);
    if (p === '/api/courses') return json({ courses: courses.map(x => Object.assign({}, x, { status: statusOf(x.key) })), store: '\\\\ClinicNAS\\共用\\perio_forms', storeLocal: false });
    if (p === '/api/record' && !(opt && opt.body)) return json({ course: c, record: records[key] ? { savedAt: records[key].savedAt, finishedAt: records[key].finishedAt, state: records[key].state } : null });
    if (p === '/api/record' || p === '/api/finish') {
      const b = JSON.parse(opt.body), prev = records[key] || {}, t = now(), fin = p === '/api/finish';
      records[key] = { savedAt: t, finishedAt: fin ? t : (prev.finishedAt || null), summary: b.summary, finishedSummary: fin ? b.summary : prev.finishedSummary, state: JSON.parse(b.stateText) };
      return json({ savedAt: t, finishedAt: records[key].finishedAt });
    }
    if (p === '/api/ai/info') return json(reading.ai);
    if (p === '/api/ai/pano') return json({ reading: JSON.parse(JSON.stringify(reading)), panoDate: '20260902' });
    if (p === '/api/pano') return new Response(new Blob([pano], { type: 'image/svg+xml' }), { headers: { 'X-Pano-Date': '20260902' } });
    return json({ error: 'demo' }, 404);
  };
})();
//__END_BACKEND__

// ---------------------------------------------------------------- DEMO_SCENE
//__SCENE__
(async function () {
  const s = new URLSearchParams(location.hash.slice(1)).get('s') || 'list';
  const wait = ms => new Promise(r => setTimeout(r, ms));
  const mark = e => { if (e) { e.style.outline = '5px solid #f59e0b'; e.style.outlineOffset = '3px'; e.style.borderRadius = '8px'; } return e; };
  document.documentElement.setAttribute('data-theme', 'light');
  document.getElementById('eyeToggle').checked = false;
  setPanoSize('s');
  // Made-up probing results, the same every time.
  let seed = 11;
  const rnd = () => { seed = (seed * 16807) % 2147483647; return (seed - 1) / 2147483646; };
  const pick = (lo, hi) => lo + Math.floor(rnd() * (hi - lo + 1));
  const typeSome = (ex, teeth) => { for (const t of teeth) if (present(t)) for (const sd of ['b','l']) for (const i of [0,1,2]) { const d = pdOf(ex, t, sd)[i]; setPd(ex, t, sd, i, Math.max(2, (d || 3) + pick(-1, 1))); } };
  const deepPre = () => ALL.filter(present).filter(t => Math.max(...['b','l'].flatMap(sd => pdOf('pre', t, sd)).map(x => x || 0)) >= 5);

  // The list only shows visits between its two dates (the page starts them at the first of
  // last month ~ today): fixed here, so the made-up visits are on it whenever this is built.
  document.getElementById('maintFrom').value = '2026-08-01'; document.getElementById('maintTo').value = '2026-11-30';
  await loadCourses(false);
  document.getElementById('docSel').value = '陳醫師'; document.getElementById('onlyOpen').checked = true; drawList();
  if (s === 'list') { selectAll(true); mark(document.getElementById('batchBtn')); mark(document.getElementById('selAll').closest('th')); return; }

  // The batch: drafts for three patients, as an assistant would run it the day before.
  selectAll(true); batchSel.delete('d_1150812'); drawList();
  await batchDraft(); await wait(50);
  if (s === 'batch') { for (const r of document.querySelectorAll('#courseRows tr')) { const h = r.querySelector('td:nth-child(4) .hint'); if (h) mark(h); } return; }

  await openCourse('a_1150902'); await wait(50);
  document.querySelector('main').style.paddingBottom = '0';
  if (s === 'pre_ai') { mark(document.querySelector('#panel .aiBox')); mark(document.querySelector('#panel .lockBar')); return; }

  // The dentist probes and types over the drafts (tooth by tooth).
  typeSome('pre', [17, 16, 15, 14, 13, 12, 11, 21, 22, 23]);
  if (s === 'pre_edit') {
    draw(); const el = document.querySelector('#panel input.pd.draft[data-t="24"][data-s="b"][data-i="0"]'); mark(el && el.closest('td')); if (el) el.focus();
    mark(document.querySelector('#panel .lockBar')); return;
  }
  typeSome('pre', ALL);
  lockSec('pre');
  if (s === 'pre_lock') { mark(document.querySelector('#panel .lockBar')); return; }

  go('plaque'); plaqueIdx = 0; draw();
  if (s === 'plaque') {
    for (const t of [17, 16, 15]) setPl(0, t, 'b', 1, 1);
    draw(); mark(document.querySelector('#panel .meta .bar')); mark(document.querySelector('#panel .lockBar')); return;
  }
  for (const t of ALL.filter(present)) for (const sd of ['b','l']) for (const i of [0,1,2]) setPl(0, t, sd, i, rnd() < .55 ? 1 : 0);
  lockSec('pl0');

  go('post'); copyBaseline();
  // Measured three months later: the deep teeth came down, entered tooth by tooth.
  for (const t of deepPre().slice(0, 7)) { for (const k of toothKeys(t)) siteSel.add(k); }
  postSetSel(3);
  for (const t of deepPre().slice(7, 9)) for (const k of toothKeys(t)) siteSel.add(k);
  draw();
  if (s === 'post') { mark(document.querySelector('#panel .aiBox')); return; }

  // The dentist confirms the post-op drafts, locks, and records the second plaque score.
  for (const t of ALL.filter(present)) for (const sd of ['b','l']) for (const i of [0,1,2]) if (isDraft('post', t, sd, i)) setPd('post', t, sd, i, pdOf('post', t, sd)[i]);
  lockSec('post');
  go('plaque'); plaqueIdx = 1; draw(); S.plaque[1].date = '2026-11-25'; S.plaque[1].doctor = '陳醫師';
  for (const t of ALL.filter(present)) for (const sd of ['b','l']) for (const i of [0,1,2]) setPl(1, t, sd, i, rnd() < .18 ? 1 : 0);
  lockSec('pl1');
  dirty = true; await saveNow(); await wait(50);

  // Back on the list: this patient is locked and can be sent; the two others still hold drafts.
  showList(); await wait(300);
  selectAll(true); batchSel.delete('d_1150812'); drawList();
  if (s === 'send_ready') { mark(document.getElementById('sendBtn')); for (const c of document.querySelectorAll('#courseRows .chip.ok')) if (/可以送出/.test(c.textContent)) mark(c); return; }
  await batchSend(); await wait(300);
  if (s === 'send_done') { for (const r of document.querySelectorAll('#courseRows tr')) { const h = r.querySelector('td:nth-child(4) .hint'); if (h) mark(h); } return; }
})();
//__END_SCENE__
