// Prohlížeč prezentací: PDF (PDF.js), animovaná prezentace (vložený odkaz) a video
const Viewer = (() => {
  const $ = id => document.getElementById(id);
  const ext = f => (f.split('?')[0].split('.').pop() || '').toLowerCase();
  // PPTX přes Office web viewer od Microsoftu: jen na veřejně nasazeném webu (ne lokálně)
  const online = /^https?:$/.test(location.protocol) && !/^(localhost|127\.|10\.|192\.168\.|\[::1\])/.test(location.hostname);
  const officeUrl = p => 'https://view.officeapps.live.com/op/embed.aspx?src=' + encodeURIComponent(new URL(p, location.href).href);
  const safe = u => /^https:\/\//i.test(u) || !/^[a-z][a-z0-9+.-]*:/i.test(u); // https nebo relativní cesta
  let item = null, avail = [], pdf = null, cur = 1, busy = false, queued = 0, active = false;
  let io = null, presenting = false, idleT = null;

  pdfjsLib.GlobalWorkerOptions.workerSrc = 'scripts/vendor/pdf.worker.min.js';

  async function draw(n) {
    if (!pdf || $('stage').hidden) return;
    if (busy) { queued = n; return; }
    busy = true;
    cur = Math.min(Math.max(1, n || 1), pdf.numPages);
    try {
      const pg = await pdf.getPage(cur);
      const view = $('view'), base = pg.getViewport({ scale: 1 }), pad = presenting ? 0 : 12;
      const k = Math.min((view.clientWidth - pad) / base.width, (view.clientHeight - pad) / base.height);
      const q = Math.min(Math.max(window.devicePixelRatio || 1, 2), 4096 / (base.width * k));
      const vp = pg.getViewport({ scale: k * q });
      const c = $('canvas');
      c.width = vp.width; c.height = vp.height;
      c.style.width = base.width * k + 'px';
      c.style.height = base.height * k + 'px';
      await pg.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
      $('pageIn').value = cur;
      $('pos').textContent = '/ ' + pdf.numPages;
      $('cPos').textContent = cur + ' / ' + pdf.numPages;
      document.querySelectorAll('.thumb').forEach(t => {
        const on = +t.dataset.n === cur;
        t.classList.toggle('on', on);
        if (on && !presenting) t.scrollIntoView({ block: 'nearest' });
      });
    } finally {
      busy = false;
      if (queued) { const q = queued; queued = 0; draw(q); }
    }
  }

  function buildThumbs(doc) {
    const box = $('thumbs');
    box.replaceChildren();
    if (io) io.disconnect();
    io = new IntersectionObserver(entries => entries.forEach(async e => {
      if (!e.isIntersecting) return;
      io.unobserve(e.target);
      const pg = await doc.getPage(+e.target.dataset.n);
      if (pdf !== doc) return;
      const b = pg.getViewport({ scale: 1 }), vp = pg.getViewport({ scale: 224 / b.width });
      const c = e.target.firstChild;
      c.width = vp.width; c.height = vp.height;
      pg.render({ canvasContext: c.getContext('2d'), viewport: vp });
    }));
    for (let i = 1; i <= doc.numPages; i++) {
      const b = document.createElement('button');
      b.type = 'button'; b.className = 'thumb'; b.dataset.n = i;
      b.append(document.createElement('canvas'), document.createTextNode(i));
      b.onclick = () => draw(i);
      box.append(b);
      io.observe(b);
    }
  }

  function loadPdf() {
    $('thumbs').replaceChildren();
    $('pos').textContent = '/ …';
    pdfjsLib.getDocument(item.file).promise
      .then(doc => { if (!active) return; pdf = doc; buildThumbs(doc); draw(1); })
      .catch(() => { $('pos').textContent = 'Soubor se nepodařilo načíst (' + item.file + ')'; });
  }

  // PowerPoint přímo v prohlížeči (knihovna PPTXjs, načte se až při prvním použití)
  let pv = null;
  const libs = {};
  const loadScript = src => libs[src] || (libs[src] = new Promise((ok, fail) => {
    const s = document.createElement('script');
    s.src = src; s.onload = ok; s.onerror = () => fail(new Error(src));
    document.head.append(s);
  }));
  function killPptx() {
    try { pv?.destroy(); } catch (e) { /* nic */ }
    pv = null;
    $('media').classList.remove('pptx');
  }
  function showPptx(media) {
    const host = document.createElement('div');
    host.className = 'pptx-host';
    host.textContent = 'Načítám prezentaci…';
    media.classList.add('pptx');
    media.append(host);
    const src = item.pptx, hasPdf = avail.some(a => a[0] === 'pdf');
    const tag = (kind, msg) => Object.assign(new Error(msg), { kind });
    const fail = err => {
      console.error('PPTX:', err);
      if (!media.contains(host)) return;
      const k = err.kind;
      const text = k === 'lib' ? 'Nepodařilo se načíst knihovnu pro zobrazení PowerPointu (scripts/vendor/pptxjs.umd.js). Zkontrolujte, že je nahraná na GitHubu.'
        : k === '404' ? 'Soubor ' + src + ' nebyl nalezen. Zkontrolujte název, velikost písmen a že je nahraný ve složce files.'
        : k === 'http' ? 'Soubor ' + src + ' se nepodařilo stáhnout (' + err.message + ').'
        : 'Prezentaci se nepodařilo vykreslit, soubor může být poškozený nebo obsahovat nepodporované prvky.';
      const box = document.createElement('div');
      box.className = 'pptx-err';
      box.append(text + (hasPdf ? ' Zkuste záložku PDF.' : k === '404' || k === 'lib' ? '' : ' Můžete si ji stáhnout.'));
      if (!k) { const sm = document.createElement('small'); sm.textContent = err.message || String(err); box.append(document.createElement('br'), sm); }
      host.replaceChildren(box);
    };
    Promise.all([
      loadScript('scripts/vendor/pptxjs.umd.js').catch(() => { throw tag('lib', 'lib'); }),
      fetch(src).then(r => {
        if (r.status === 404) throw tag('404', '404');
        if (!r.ok) throw tag('http', 'HTTP ' + r.status);
        return r.arrayBuffer();
      }, () => { throw tag('http', 'síťová chyba'); })
    ]).then(([, buf]) => {
      if (!media.contains(host)) return;
      host.textContent = '';
      pv = new PPTXjs.PptxViewer(host, { mode: 'slideshow', scale: 'contain', keyboard: 'global',
        slideshow: { nav: true, transition: 'fade', background: '#000' },
        onWarning: w => console.warn('PPTX warning:', w) });
      // v celoobrazovkovém režimu skrýt panel i z výpočtu velikosti, ať slide zabere celou obrazovku
      pv.on('fullscreenchange', e => pv.setOptions({ slideshow: { nav: !(e?.fullscreen ?? !!document.fullscreenElement) } }));
      return pv.load(buf);
    }).catch(fail);
  }

  function setMode(m) {
    if (presenting) present(false);
    const media = $('media');
    killPptx();
    media.replaceChildren();
    $('stage').hidden = m !== 'pdf';
    media.hidden = m === 'pdf';
    $('mFull').hidden = m === 'pdf';
    $('modes').hidden = !(avail.length > 1 || m !== 'pdf');
    document.querySelectorAll('#modeBtns button').forEach(b => b.classList.toggle('on', b.dataset.m === m));
    if (m === 'pptxjs') showPptx(media);
    else if (m === 'embed' || m === 'pptx') {
      const f = document.createElement('iframe');
      f.src = m === 'pptx' ? officeUrl(item.pptx) : item.embed; f.title = item.title; f.allowFullscreen = true;
      f.setAttribute('allow', 'fullscreen; autoplay');
      media.append(f);
    } else if (m === 'video') {
      const v = document.createElement('video');
      v.src = item.video; v.controls = true; v.preload = 'metadata';
      media.append(v);
    } else if (pdf) draw(cur);
    else loadPdf();
  }

  function wake() {
    const st = $('stage');
    st.classList.remove('idle');
    clearTimeout(idleT);
    if (presenting) idleT = setTimeout(() => st.classList.add('idle'), 2500);
  }

  // Prezentační režim: celá obrazovka bez lišt (na zařízeních bez Fullscreen API jako překryv okna)
  function present(on, withCtl) {
    if (on === presenting) return;
    presenting = on;
    const st = $('stage');
    st.classList.toggle('present', on);
    // bez Fullscreen API (např. iPhone) se panel ukáže vždy, aby šlo režim ukončit
    st.classList.toggle('ctlon', on && (!!withCtl || !st.requestFullscreen));
    document.documentElement.classList.toggle('lock', on);
    if (on) { st.requestFullscreen?.().catch(() => {}); wake(); }
    else {
      clearTimeout(idleT); st.classList.remove('idle');
      if (document.fullscreenElement) document.exitFullscreen();
    }
    draw(cur);
  }

  function open(it, onTag) {
    active = true; pdf = null; cur = 1; item = it;
    $('dTitle').textContent = it.title;
    const date = DateUtil.format(it.date);
    $('dMeta').textContent = [date, (it.category || '').replaceAll('/', ' › ')].filter(Boolean).join(' – ');
    linkify($('dDesc'), it.description);
    $('dTags').replaceChildren(...(it.tags || []).map(t => {
      const b = document.createElement('button');
      b.className = 'tag'; b.type = 'button'; b.textContent = t;
      b.onclick = () => onTag(t);
      return b;
    }));
    const dl = it.file || it.pptx, f = $('dFile'); f.hidden = !dl;
    if (dl) { f.href = dl; f.setAttribute('download', ''); }
    const l = $('dLink'); l.hidden = !it.link;
    if (it.link) l.href = it.link;

    avail = [];
    if (it.embed && safe(it.embed)) avail.push(['embed', 'Animovaná prezentace']);
    if (it.pptx && ext(it.pptx) === 'pptx' && safe(it.pptx)) avail.push(['pptxjs', 'PowerPoint']);
    if (it.pptx && online) avail.push(['pptx', 'PowerPoint (Microsoft)']);
    if (it.video && safe(it.video)) avail.push(['video', 'Video']);
    if (it.file && ext(it.file) === 'pdf') avail.push(['pdf', 'PDF']);
    $('modeBtns').replaceChildren(...(avail.length > 1 ? avail : []).map(([k, label]) => {
      const b = document.createElement('button');
      b.type = 'button'; b.dataset.m = k; b.textContent = label;
      b.onclick = () => setMode(k);
      return b;
    }));
    $('stage').hidden = true; $('media').hidden = true; $('modes').hidden = true;
    $('note').hidden = avail.length > 0;
    $('note').textContent = it.pptx && !avail.length ? 'Náhled PowerPointu funguje jen na veřejně nasazeném webu. Soubor si můžete stáhnout.' : it.file || it.pptx ? 'Pro tento formát není náhled k dispozici, soubor si stáhněte.' : 'K této položce není připojen soubor.';
    if (avail.length) setMode(avail[0][0]);
  }

  function close() {
    active = false; pdf = null;
    present(false);
    killPptx();
    $('media').replaceChildren();
    if (io) io.disconnect();
  }

  $('first').onclick = () => draw(1);
  $('prev').onclick = $('cPrev').onclick = () => draw(cur - 1);
  $('next').onclick = $('cNext').onclick = () => draw(cur + 1);
  $('last').onclick = () => pdf && draw(pdf.numPages);
  $('pageIn').onchange = e => draw(+e.target.value);
  $('thumbBtn').onclick = () => { $('thumbs').classList.toggle('off'); draw(cur); };
  $('full').onclick = () => present(true);
  $('fullCtl').onclick = () => present(true, true);
  $('cExit').onclick = () => present(false);
  $('mFull').onclick = () => pv ? pv.enterFullscreen() : $('media').requestFullscreen?.();
  // v celoobrazovkovém PowerPointu: klik = další slide (levá třetina = zpět)
  $('media').addEventListener('click', e => {
    if (!pv || !document.fullscreenElement || e.target.closest('.pptxjs-toolbar')) return;
    const r = $('media').getBoundingClientRect();
    e.clientX < r.left + r.width / 3 ? pv.prev() : pv.next();
  });

  // klik: levá třetina zpět, jinak vpřed (v prezentačním režimu kdekoli na obrazovce)
  $('view').addEventListener('click', e => {
    if (!presenting && e.target !== $('canvas')) return;
    const r = $('view').getBoundingClientRect();
    draw(e.clientX < r.left + r.width / 3 ? cur - 1 : cur + 1);
  });
  // dotyk: tažení vlevo/vpravo listuje, tažení dolů v prezentaci ji ukončí
  let x0 = null, y0 = 0;
  $('view').addEventListener('touchstart', e => { x0 = e.touches[0].clientX; y0 = e.touches[0].clientY; }, { passive: true });
  $('view').addEventListener('touchend', e => {
    if (x0 == null) return;
    const dx = e.changedTouches[0].clientX - x0, dy = e.changedTouches[0].clientY - y0; x0 = null;
    if (Math.abs(dx) > 50 && Math.abs(dx) > Math.abs(dy)) draw(cur + (dx < 0 ? 1 : -1));
    else if (presenting && dy > 80) present(false);
  });
  $('stage').addEventListener('mousemove', wake);
  document.addEventListener('keydown', e => {
    if (!active || !pdf || $('stage').hidden || /INPUT|SELECT|TEXTAREA/.test(e.target.tagName)) return;
    const k = e.key;
    if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(k)) { e.preventDefault(); draw(cur + 1); }
    else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(k)) { e.preventDefault(); draw(cur - 1); }
    else if (k === 'Home') draw(1);
    else if (k === 'End') draw(pdf.numPages);
    else if (k === 'F5' || k === 'f' || k === 'F') { e.preventDefault(); present(!presenting); }
    else if (k === 'Escape' && presenting) present(false);
    wake();
  });
  window.addEventListener('resize', () => active && draw(cur));
  document.addEventListener('fullscreenchange', () => {
    if (!document.fullscreenElement && presenting) present(false);
    else if (active) draw(cur);
  });

  return { open, close };
})();