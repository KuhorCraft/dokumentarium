// Datum položky: "2026-12-11", "2026-12", "2026" nebo libovolný text (např. "Starší").
// Bez data se nezobrazí nic. Položky bez přesného data se řadí na konec seznamu.
const DateUtil = {
  format(d) {
    d = String(d || '').trim();
    let m;
    if ((m = d.match(/^(\d{4})-(\d{2})-(\d{2})$/)))
      return new Date(+m[1], +m[2] - 1, +m[3]).toLocaleDateString('cs-CZ', { year: 'numeric', month: 'long', day: 'numeric' });
    if ((m = d.match(/^(\d{4})-(\d{2})$/)))
      return new Date(+m[1], +m[2] - 1, 1).toLocaleDateString('cs-CZ', { year: 'numeric', month: 'long' });
    return d;
  },
  key(d) {
    d = String(d || '').trim();
    return /^\d{4}(-\d{2}){0,2}$/.test(d) ? d : '';
  }
};

// Vloží text do prvku a udělá z odkazů klikací (bezpečně, bez innerHTML).
// Umí holou URL i zápis [text odkazu](https://...)
function linkify(box, text) {
  text = String(text || '');
  const re = /\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)|https?:\/\/[^\s]*[^\s.,;:!?)\]]/g;
  let last = 0;
  box.textContent = '';
  for (const m of text.matchAll(re)) {
    const a = document.createElement('a');
    a.href = m[2] || m[0];
    a.textContent = m[1] || m[0];
    a.target = '_blank';
    a.rel = 'noopener';
    box.append(text.slice(last, m.index), a);
    last = m.index + m[0].length;
  }
  box.append(text.slice(last));
}