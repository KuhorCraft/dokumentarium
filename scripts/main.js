// Seznam, kategorie, hledání a přepínání mezi seznamem a náhledem
(() => {
  const $ = id => document.getElementById(id);
  const norm = s => (s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  const slug = s => norm(s).replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  const state = { q: '', cat: '', tag: '' };
  const byPath = new Map(), byName = new Map();
  let items = [], root = { kids: [], path: '' };

  function el(tag, cls, text) {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }
  const fmtDate = DateUtil.format;
  const crumb = c => (c || '').replaceAll('/', ' › ');
  const refresh = () => location.hash ? (location.hash = '') : list();

  // --- kategorie: data/categories.txt, odsazení = úroveň ---
  function parseCats(txt) {
    const r = { kids: [], path: '' }, stack = [{ lvl: -1, node: r }];
    txt.split(/\r?\n/).forEach(line => {
      const name = line.trim();
      if (!name || name.startsWith('#')) return;
      const lvl = line.match(/^\s*/)[0].replace(/\t/g, '  ').length;
      while (stack[stack.length - 1].lvl >= lvl) stack.pop();
      const parent = stack[stack.length - 1].node;
      const node = { name, path: parent.path ? parent.path + '/' + name : name, kids: [], n: 0 };
      parent.kids.push(node);
      stack.push({ lvl, node });
    });
    return r;
  }
  function reindex(node = root, top = true) {
    if (top) { byPath.clear(); byName.clear(); }
    node.kids.forEach(k => {
      byPath.set(k.path, k);
      if (!byName.has(k.name)) byName.set(k.name, k.path);
      reindex(k, false);
    });
  }
  function ensure(path) {
    let node = root, p = '';
    path.split('/').forEach(part => {
      p = p ? p + '/' + part : part;
      let k = node.kids.find(x => x.name === part);
      if (!k) { k = { name: part, path: p, kids: [], n: 0 }; node.kids.push(k); }
      node = k;
    });
    reindex();
  }
  // položka může uvést celou cestu, nebo jen název kategorie z categories.txt
  function resolveCat(c) {
    c = (c || '').split('/').map(s => s.trim()).filter(Boolean).join('/');
    if (!c || byPath.has(c)) return c;
    if (!c.includes('/') && byName.has(c)) return byName.get(c);
    ensure(c);
    return c;
  }

  function matches(it) {
    const c = it.category;
    if (state.cat && c !== state.cat && !c.startsWith(state.cat + '/')) return false;
    if (state.tag && !(it.tags || []).includes(state.tag)) return false;
    if (!state.q) return true;
    const hay = norm([it.title, it.description, c, (it.tags || []).join(' ')].join(' '));
    return state.q.split(/\s+/).every(w => hay.includes(w));
  }

  function treeList(node) {
    const ul = el('ul');
    node.kids.forEach(k => {
      const li = el('li');
      const b = el('button', state.cat === k.path ? 'on' : '', k.name + ' (' + k.n + ')');
      b.type = 'button';
      b.onclick = () => { state.cat = state.cat === k.path ? '' : k.path; refresh(); };
      li.append(b);
      if (k.kids.length) li.append(treeList(k));
      ul.append(li);
    });
    return ul;
  }

  function setTag(t) { state.tag = state.tag === t ? '' : t; refresh(); }

  function card(it) {
    const box = el('article', 'card');
    const h = el('h3'), a = el('a', '', it.title);
    a.href = '#' + it.id;
    h.append(a);
    const p = el('p');
    linkify(p, it.description);
    box.append(h, el('div', 'meta', [it.date ? fmtDate(it.date) : '', crumb(it.category)].filter(Boolean).join(' – ')), p);
    if ((it.tags || []).length) {
      const t = el('div', 'tags');
      it.tags.forEach(x => { const b = el('button', 'tag', x); b.type = 'button'; b.onclick = () => setTag(x); t.append(b); });
      box.append(t);
    }
    return box;
  }

  function list() {
    const all = el('button', state.cat ? '' : 'on', 'Všechny položky (' + items.length + ')');
    all.type = 'button';
    all.onclick = () => { state.cat = ''; refresh(); };
    $('tree').replaceChildren(all, treeList(root));

    const shown = items.filter(matches).sort((a, b) => DateUtil.key(b.date).localeCompare(DateUtil.key(a.date)) || a.title.localeCompare(b.title, 'cs'));
    $('results').replaceChildren(...shown.map(card));
    $('empty').hidden = shown.length > 0;
    $('count').textContent = 'Nalezeno: ' + shown.length;

    const bar = $('active');
    bar.replaceChildren();
    [['Kategorie', crumb(state.cat), () => state.cat = ''], ['Štítek', state.tag, () => state.tag = '']].forEach(([l, v, clear]) => {
      if (!v) return;
      const b = el('button', '', l + ': ' + v + ' ×');
      b.type = 'button';
      b.onclick = () => { clear(); refresh(); };
      bar.append(b);
    });
    bar.hidden = !bar.children.length;
  }

  function route() {
    const id = decodeURIComponent(location.hash.slice(1));
    const it = items.find(i => i.id === id);
    $('listView').hidden = !!it;
    $('detail').hidden = !it;
    list(); // strom kategorií vlevo je vidět i v detailu
    if (it) {
      document.title = it.title + ' – Dokumentárium Lukáše Horáka';
      Viewer.open(it, setTag);
      window.scrollTo(0, 0);
    } else {
      document.title = 'Dokumentárium Lukáše Horáka';
      Viewer.close();
    }
  }

  $('search').addEventListener('input', e => { state.q = norm(e.target.value.trim()); refresh(); });
  window.addEventListener('hashchange', route);

  Promise.all([
    fetch('data/items.json').then(r => { if (!r.ok) throw new Error(r.status); return r.json(); }),
    fetch('data/categories.txt').then(r => r.ok ? r.text() : '').catch(() => '')
  ]).then(([data, cats]) => {
    root = parseCats(cats);
    reindex();
    items = data.map(it => ({
      ...it,
      category: resolveCat(it.category),
      id: it.id || slug((it.file || it.title).split('/').pop().replace(/\.[^.]+$/, ''))
    }));
    items.forEach(it => {
      let p = '';
      it.category.split('/').filter(Boolean).forEach(part => { p = p ? p + '/' + part : part; byPath.get(p).n++; });
    });
    route();
  }).catch(() => {
    $('empty').textContent = 'Nepodařilo se načíst data/items.json. Lokálně stránku spusťte přes server (python -m http.server).';
    $('empty').hidden = false;
  });
})();