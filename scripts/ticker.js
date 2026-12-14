// Projíždějící textová reklama: zdvojí text a nastaví rychlost podle jeho délky
(() => {
  const track = document.querySelector('.ad .track');
  if (!track) return;
  const item = track.firstElementChild;
  const copy = item.cloneNode(true);
  copy.setAttribute('aria-hidden', 'true');
  track.append(copy);
  track.style.animationDuration = Math.max(15, item.offsetWidth / 80) + 's';
})();
