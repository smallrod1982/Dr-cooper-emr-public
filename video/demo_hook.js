// demo_hook.js -- appended to the DEMO review page only (video\demo_review.ps1).
// Puts the page into a named state from the address, e.g. http://localhost:8799/#s=viewer,
// so build_video.ps1 can photograph each step of the how-to video.
(function () {
  const s = new URLSearchParams(location.hash.slice(1)).get('s');
  if (!s) return;
  // Light pictures whatever this PC's Windows colour setting is; the "eye"
  // state shows 護眼模式. (Set directly, not saved, so other shots stay light.)
  document.documentElement.setAttribute('data-theme', s === 'eye' ? 'eye' : 'light');
  const eye = document.getElementById('eyeToggle'); if (eye) eye.checked = s === 'eye';
  const mark = sel => {
    const e = typeof sel === 'string' ? document.querySelector(sel) : sel;
    if (e) { e.style.outline = '6px solid #f59e0b'; e.style.outlineOffset = '5px'; e.style.borderRadius = '10px'; }
    return e;
  };
  // Headless Edge does not paint a scrolled page in its screenshot, so the
  // content is shifted up instead of scrolled.
  const top = e => {
    if (!e) return;
    const wrap = document.querySelector('.wrap');
    wrap.style.transform = '';
    const y = e.getBoundingClientRect().top - 24;
    if (y > 0) wrap.style.transform = `translateY(${-y}px)`;
  };
  const card = n => document.querySelectorAll('#matchList > .card')[n];
  const ids = () => pendingItems().map(x => x.id);
  const set = (id, val) => { decisions[dkey(id)] = val; };
  const decideAll = () => { for (const id of ids()) set(id, /_g[13]$/.test(id) ? 'rejected' : 'confirmed'); draw(); };
  const run = () => {
    document.body.style.zoom = '1';
    if (s === 'notices') { mark('#notices'); }
    else if (s === 'cards') { top(card(0)); mark(card(0)); }
    else if (s === 'eye') { top(card(0)); mark(document.querySelector('.eyeSwitch')); }
    else if (s === 'viewer') { openViewer(ids()[0], 'pending'); }
    else if (s === 'viewer2') { set(ids()[0], 'confirmed'); draw(); openViewer(ids()[1], 'pending'); mark('#vBtns'); }
    else if (s === 'low') { top(card(2)); mark(card(2)); }
    else if (s === 'docs') { top(card(3)); mark(card(3)); }
    else if (s === 'pick') { top(card(2)); mark(card(2).querySelector('.pick')); }
    else if (s === 'picked') { top(card(2)); mark(card(2).querySelector('.b-manual').closest('.tile')); }
    else if (s === 'ready') { decideAll(); mark('#uploadBtn'); }
    else if (s === 'uploaded') { top(document.getElementById('uploadedSection')); mark(document.querySelector('#uploadedList .tile button.no')); }
    else if (s === 'gaps') { top(document.getElementById('gapSection')); mark('#gapSection .card'); }
    else if (s === 'history') { const h = document.getElementById('historyBox'); h.open = true; top(h); mark(h); }
  };
  // Wait for the first status poll (notices, gaps, history) before posing.
  let tries = 0;
  const wait = setInterval(() => { tries++; if (dynVersion >= 0 && document.getElementById('gapSection').style.display !== 'none' || tries > 40) { clearInterval(wait); setTimeout(run, 150); } }, 100);
})();
