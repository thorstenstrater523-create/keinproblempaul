// Theme toggle with localStorage persistence
(function(){
  const root = document.documentElement;
  const btn = document.getElementById('theme-toggle');
  const stored = localStorage.getItem('theme');
  if (stored === 'light') root.classList.add('light');
  const isLight = () => root.classList.contains('light');
  function updateAria(){ btn && btn.setAttribute('aria-pressed', String(isLight())); }
  updateAria();
  btn && btn.addEventListener('click', () => {
    root.classList.toggle('light');
    localStorage.setItem('theme', isLight() ? 'light' : 'dark');
    updateAria();
  });
})();

// Mobile menu toggle
(function(){
  const toggle = document.querySelector('.menu-toggle');
  const list = document.getElementById('nav-list');
  if(!toggle || !list) return;
  toggle.addEventListener('click', () => {
    const expanded = toggle.getAttribute('aria-expanded') === 'true';
    toggle.setAttribute('aria-expanded', String(!expanded));
    list.style.display = expanded ? 'none' : 'flex';
  });
})();

// Current year in footer
(function(){
  const y = document.getElementById('year');
  if (y) y.textContent = new Date().getFullYear().toString();
})();
