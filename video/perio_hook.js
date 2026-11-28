// perio_hook.js -- appended to a copy of perio_form.html for the how-to video
// only (build_video.ps1). Fills the form with a made-up chart and puts the page
// into a named state from the address, e.g. perio_demo.html#s=plaque.
(function () {
  const s = new URLSearchParams(location.hash.slice(1)).get('s');
  if (!s) return;
  // Light pictures whatever this PC's Windows colour setting is (not saved).
  document.documentElement.setAttribute('data-theme', 'light');
  document.getElementById('eyeToggle').checked = false;
  // Repeatable made-up numbers.
  let seed = 7;
  const rnd = () => { seed = (seed * 16807) % 2147483647; return (seed - 1) / 2147483646; };
  const pick = (lo, hi) => lo + Math.floor(rnd() * (hi - lo + 1));

  const fresh = blank();
  fresh.teeth = { 18: 'missing', 28: 'missing', 38: 'missing', 48: 'missing', 46: 'implant' };
  S = fresh;
  const deepTooth = t => [17, 16, 26, 27, 36, 37, 47, 11, 21, 31, 41].includes(t);
  const preVal = {};
  for (const t of ALL.filter(present)) for (const side of ['b', 'l']) for (let i = 0; i < 3; i++) {
    const v = deepTooth(t) ? pick(4, 7) : pick(2, 4);
    setPd('pre', t, side, i, v); preVal[`${t}${side}${i}`] = v;
  }
  S.exam.pre.date = '2026-09-02'; S.exam.pre.doctor = '陳醫師';
  const fillPost = upto => {
    let n = 0;
    for (const t of ALL.filter(present)) for (const side of ['b', 'l']) for (let i = 0; i < 3; i++) {
      if (n++ >= upto) return;
      const v = preVal[`${t}${side}${i}`];
      setPd('post', t, side, i, Math.max(2, v >= 5 ? v - pick(2, 3) : v - pick(0, 1)));
    }
  };
  S.exam.post.date = '2026-11-25'; S.exam.post.doctor = '陳醫師';
  S.exam.pre.mob = { 17: 1, 41: 2, 31: 1 }; S.exam.pre.furc = { 16: { B: 2, M: 1 }, 26: { B: 1 }, 36: { B: 2 }, 37: { L: 1 } };
  const rates = [0.55, 0.3, 0.14], dates = ['2026-09-02', '2026-10-07', '2026-11-25'];
  for (let k = 0; k < 3; k++) {
    S.plaque[k].date = dates[k]; S.plaque[k].doctor = '陳醫師';
    for (const t of ALL.filter(present)) for (const side of ['b', 'l']) for (let i = 0; i < 3; i++) setPl(k, t, side, i, rnd() < rates[k] ? 1 : 0);
  }

  const mark = e => { if (e) { e.style.outline = '6px solid #f59e0b'; e.style.outlineOffset = '4px'; e.style.borderRadius = '8px'; } return e; };
  // Headless Edge does not paint a scrolled page, so shift the content instead.
  const top = e => { const m = document.querySelector('main'); m.style.transform = ''; const y = e.getBoundingClientRect().top - 80; if (y > 0) m.style.transform = `translateY(${-y}px)`; };

  document.querySelector('.tag').style.display = 'none';
  // One column, so the whole chart fits at video size; the panoramic film and
  // the help text move below it.
  document.querySelector('main').style.gridTemplateColumns = '1fr';

  // The clinic-mode screens (patient list, pano, finish button) need the
  // server; here they are shown with made-up patients.
  const showForm = () => { for (const id of ['formView', 'backBtn', 'ptBar']) document.getElementById(id).classList.remove('hide'); document.getElementById('listView').classList.add('hide'); };
  document.getElementById('backBtn').classList.remove('hide');
  if (s === 'list') {
    const st = (pre, post, pl, fin) => ({ finishedAt: fin, summary: { preFilled: pre, postFilled: post, sites: 162, plaqueDone: pl } });
    const v = (codes, date) => ({ codes, date });
    courses = [
      { key: 'a', pid: '000000000', name: '示範病患', sex: '女', age: 62, doctor: '陳醫師', visits: [v(['91021C'], '2026/09/02'), v(['91022C'], '2026/09/16'), v(['91023C'], '2026/11/25')], status: st(162, 40, 2, null) },
      { key: 'b', pid: '000045678', name: '張淑芬', sex: '女', age: 55, doctor: '陳醫師', visits: [v(['91021C'], '2026/10/20'), v(['91022C'], '2026/11/03')], status: st(162, 0, 1, null) },
      { key: 'c', pid: '000023456', name: '陳美華', sex: '女', age: 47, doctor: '陳醫師', visits: [v(['91021C'], '2026/11/24')], status: null },
      { key: 'd', pid: '000034567', name: '林志豪', sex: '男', age: 58, doctor: '陳醫師', visits: [v(['91021C'], '2026/08/12'), v(['91022C'], '2026/08/26'), v(['91023C'], '2026/10/07')], status: st(162, 162, 2, '2026-10-07T18:20:00') },
    ];
    document.getElementById('docSel').innerHTML = '<option value="">全部醫師</option><option selected>陳醫師</option><option>林醫師</option>';
    document.getElementById('onlyOpen').checked = false;
    document.getElementById('listHint').textContent = '最近的療程 4 個。填表內容存在診所的共用資料夾';
    for (const id of ['formView', 'ptBar']) document.getElementById(id).classList.add('hide');
    document.getElementById('backBtn').classList.add('hide');
    document.getElementById('listView').classList.remove('hide');
    drawList(); mark(document.querySelector('.listBar')); mark(document.querySelector('#courseRows tr'));
    return;
  }
  showForm();
  document.getElementById('saveState').textContent = '已儲存 10:32';
  const pano = document.getElementById('panoBox');
  pano.innerHTML = '<img src="perio_pano.jpg" alt="">'; pano.classList.add('has');
  document.getElementById('panoNote').textContent = '拍攝日期 2026/09/02。點圖片放大，放大後再點一下看原尺寸。';

  if (s === 'pano') {
    tab = 'pre'; draw(); const box = document.querySelector('.pano .card'); top(box); mark(box);
  } else if (s === 'pre' || s === 'teeth' || s === 'more') {
    tab = 'pre'; showMore = s === 'more'; draw();
    const firstTable = document.querySelector('#panel table.arch');
    if (s === 'pre') { mark(firstTable); document.querySelector('#panel input.pd[data-t="16"][data-s="b"][data-i="1"]').focus(); }
    if (s === 'teeth') { for (const b of document.querySelectorAll('#panel .toothBtn.missing, #panel .toothBtn.implant')) mark(b); }
    if (s === 'more') { mark(firstTable); }
  } else if (s === 'post') {
    fillPost(40); tab = 'post'; draw(); mark(document.querySelector('#panel .card'));
    const list = focusables(); list[40].focus();
  } else if (s === 'stats') {
    fillPost(1e9); tab = 'post'; draw(); const box = document.getElementById('stats').closest('.card'); top(box); mark(box);
  } else if (s === 'plaque') {
    fillPost(1e9); tab = 'plaque'; plaqueIdx = 0; draw(); mark(document.querySelector('#panel .card'));
  } else if (s === 'out') {
    fillPost(1e9); tab = 'out'; draw(); const c = document.getElementById('sheet1'); top(c); mark(c);
  } else if (s === 'finish') {
    fillPost(1e9); tab = 'out'; draw();
    // The sheets were shown in the scene before; here only the button and the result.
    for (const c of document.querySelectorAll('canvas.out')) c.style.display = 'none';
    const bar = document.querySelector('#panel .bar');
    bar.insertAdjacentHTML('afterbegin', '<button class="primary">完成，交給健保附件工具上傳</button>');
    mark(bar.firstElementChild);
    banner('已完成。下次執行健保附件工具、處理到這個療程 91022C／91023C 那次就診時，這兩張表會出現在審核頁面，確認後上傳到 Cooper。', 'ok');
  }
})();
