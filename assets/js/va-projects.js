(function () {
  const deck = document.querySelector('.project-deck');
  if (!deck) return;

  const sticky = deck.querySelector('.project-sticky');
  const track = deck.querySelector('.proj-grid');
  const slides = Array.from(track.children);
  const [previous, next] = deck.querySelectorAll('.project-controls button');
  const position = deck.querySelector('.project-position span');
  const progress = deck.querySelector('progress');
  const motion = window.matchMedia('(prefers-reduced-motion: no-preference)');
  const last = slides.length - 1;
  let current = -1;
  let distance = 0;
  let frame = 0;

  function restingPosition(index) {
    return index + 0.5;
  }

  function render() {
    frame = 0;
    const top = parseFloat(getComputedStyle(sticky).top);
    const scrolled = (top - deck.getBoundingClientRect().top) / distance;
    const step = Math.min(last, Math.max(0, Math.floor(scrolled)));
    const transition = Math.min(1, Math.max(0, (scrolled - step - 0.55) / 0.45));
    const slidePosition = step === last ? last : step + transition;
    track.style.setProperty('--deck-offset', (-slidePosition * 100) + '%');

    const index = Math.round(slidePosition);
    if (index === current) return;

    const focusedSlide = slides[current];
    const restoreFocus = focusedSlide && focusedSlide.contains(document.activeElement);
    current = index;
    slides.forEach((slide, slideIndex) => {
      slide.inert = slideIndex !== current;
    });
    previous.disabled = index === 0;
    next.disabled = index === last;
    progress.value = index + 1;
    position.textContent = (index + 1) + ' / ' + slides.length + ' · ' + slides[index].querySelector('h3').textContent;
    if (restoreFocus) slides[index].focus({ preventScroll: true });
  }

  function scheduleRender() {
    if (distance && !frame) frame = requestAnimationFrame(render);
  }

  function layout() {
    if (frame) cancelAnimationFrame(frame);
    frame = 0;
    deck.classList.toggle('is-active', motion.matches);
    if (motion.matches) {
      const top = parseFloat(getComputedStyle(sticky).top);
      if (sticky.offsetHeight + top + 12 <= window.innerHeight) {
        distance = Math.max(300, Math.round(window.innerHeight * 0.62));
        deck.style.minHeight = (sticky.offsetHeight + distance * slides.length) + 'px';
        render();
        return;
      }
    }
    distance = 0;
    current = -1;
    deck.classList.remove('is-active');
    deck.style.removeProperty('min-height');
    track.style.removeProperty('--deck-offset');
    slides.forEach(slide => { slide.inert = false; });
  }

  function move(direction) {
    const index = Math.min(last, Math.max(0, current + direction));
    const top = parseFloat(getComputedStyle(sticky).top);
    window.scrollTo({
      top: window.scrollY + deck.getBoundingClientRect().top - top + distance * restingPosition(index),
      behavior: 'instant'
    });
    render();
    const button = direction > 0 ? next : previous;
    if (button.disabled) slides[index].focus({ preventScroll: true });
  }

  progress.max = slides.length;
  previous.addEventListener('click', () => move(-1));
  next.addEventListener('click', () => move(1));
  window.addEventListener('scroll', scheduleRender, { passive: true });
  window.addEventListener('resize', layout);
  motion.addEventListener('change', layout);
  if (document.fonts) document.fonts.ready.then(layout);
  layout();
})();
