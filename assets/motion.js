// Decorative movement is optional. All the content remains available without it.
(() => {
  const hero = document.querySelector('#hero');
  const pause = hero.querySelector('.pause');
  const reduced = matchMedia('(prefers-reduced-motion: reduce)');
  const landscape = hero.querySelector('.landscape');
  const art = document.querySelector('.sculpture');
  const cards = document.querySelectorAll('.service-card');
  const navLinks = document.querySelectorAll('.nav-links a');
  const areas = Array.from(navLinks, link => document.querySelector(link.hash));
  const scenes = document.querySelectorAll('.scene');
  const progress = document.createElement('div');
  progress.className = 'progress';
  document.querySelector('#main-nav').append(progress);

  const entrances = new IntersectionObserver(entries => {
    for (const entry of entries) {
      if (entry.isIntersecting) {
        entry.target.classList.add('visible');
        entrances.unobserve(entry.target);
      }
    }
  }, { rootMargin: '0px 0px -5% 0px' });
  document.querySelectorAll('.reveal, .rates, .to-top').forEach(node => {
    node.classList.add('waiting');
    entrances.observe(node);
  });
  const playing = new IntersectionObserver(entries => {
    for (const entry of entries) entry.target.classList.toggle('on-screen', entry.isIntersecting);
  });
  playing.observe(hero);
  playing.observe(art.parentNode);

  pause.hidden = false;
  pause.addEventListener('click', () => {
    const paused = hero.classList.toggle('paused');
    pause.title = paused ? 'Play animation' : 'Pause animation';
    pause.setAttribute('aria-label', pause.title);
    if (paused) landscape.style.translate = '';
  });

  // One line sculpture per service, each built from a family of ellipses.
  function drawService(id) {
    const group = document.createElementNS(art.namespaceURI, 'g');
    for (let i = 0; i < 48; i++) {
      const t = i / 48;
      const a = Math.PI * 2 * t;
      const shapes = {
        software: [95 * Math.cos(a), 67 * Math.sin(a), 87, 55, 360 * t + 34],
        automation: [0, 0, 165, 55 + 28 * Math.sin(3 * a), 180 * t],
        crm: [112 * Math.cos(a), 63 * Math.sin(2 * a), 58, 69, 360 * t],
        web: [50 * Math.sin(a), 0, 104, 144, 37 * Math.cos(a)]
      };
      const [x, y, rx, ry, angle] = shapes[id];
      const line = document.createElementNS(art.namespaceURI, 'ellipse');
      line.setAttribute('rx', rx);
      line.setAttribute('ry', ry);
      line.setAttribute('transform', 'translate(' + x + ' ' + y + ') rotate(' + angle + ')');
      line.style.animationDelay = i * 9 + 'ms';
      line.setAttribute('pathLength', '1');
      group.append(line);
    }
    art.replaceChildren(group);
  }
  drawService('software');
  cards.forEach(card => card.addEventListener('toggle', () => {
    if (!card.open) return;
    drawService(card.id);
    const button = hero.querySelector('[data-target="' + card.id + '"]');
    if (button.getAttribute('aria-pressed') === 'false') button.click();
  }));

  function syncHash() {
    const section = document.getElementById(location.hash.slice(1));
    if (section instanceof HTMLDetailsElement) section.open = true;
  }
  syncHash();
  window.addEventListener('hashchange', syncHash);

  // Only read geometry once per frame while scrolling.
  let pending = false;
  function update() {
    pending = false;
    const height = window.innerHeight;
    const extent = document.documentElement.scrollHeight - height;
    const active = areas.findIndex(section => {
      const rect = section.getBoundingClientRect();
      return rect.top <= height * .35 && rect.bottom > height * .35;
    });
    const offsets = Array.from(scenes, scene => {
      const box = scene.getBoundingClientRect();
      return (height - box.top) / (height + box.height);
    });
    const scroll = Math.max(0, window.scrollY);
    const fraction = Math.min(1, scroll / hero.offsetHeight);
    progress.style.transform = 'scaleX(' + Math.min(1, scroll / Math.max(1, extent)) + ')';
    navLinks.forEach((link, index) => {
      if (index === active) link.setAttribute('aria-current', 'location');
      else link.removeAttribute('aria-current');
    });
    if (reduced.matches) return;
    landscape.style.setProperty('--travel', fraction * 14 + '%');
    scenes.forEach((scene, index) => {
      const t = offsets[index];
      if (t >= 0 && t <= 1) scene.style.setProperty('--drift', (t - .5) * 12 + '%');
    });
  }
  function schedule() {
    if (!pending) requestAnimationFrame(update);
    pending = true;
  }
  window.addEventListener('scroll', schedule, { passive: true });
  window.addEventListener('resize', schedule);
  reduced.addEventListener('change', schedule);
  new ResizeObserver(schedule).observe(document.body);
  update();
})();

// Portfolio player. Without this script each project still opens its own video.
(() => {
  const video = document.querySelector('#work-video');
  if (!video) return;
  const links = document.querySelectorAll('.work-list a');
  const [name, text, note, site] = ['name', 'text', 'note', 'link'].map(id => document.querySelector('#work-' + id));
  links.forEach(link => link.addEventListener('click', event => {
    if (event.ctrlKey || event.metaKey || event.shiftKey) return;
    event.preventDefault();
    links.forEach(other => other.removeAttribute('aria-current'));
    link.setAttribute('aria-current', 'true');
    name.textContent = link.textContent;
    text.textContent = link.dataset.text;
    note.textContent = link.dataset.note || '';
    note.hidden = !link.dataset.note;
    site.hidden = !link.dataset.site;
    if (link.dataset.site) site.href = link.dataset.site;
    video.poster = link.getAttribute('href').replace('.mp4', '.webp');
    video.src = link.getAttribute('href');
    video.play().catch(() => {});
    const calm = matchMedia('(prefers-reduced-motion: reduce)').matches;
    video.parentNode.scrollIntoView({ behavior: calm ? 'auto' : 'smooth', block: 'start' });
  }));
  // Stop the sound once the player has left the screen.
  new IntersectionObserver(([entry]) => { if (!entry.isIntersecting) video.pause(); }).observe(video);
})();
