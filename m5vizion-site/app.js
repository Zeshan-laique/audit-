// ── Mobile nav toggle ──────────────────────────────────────────────────────
const navToggle = document.getElementById('navToggle');
const mainNav = document.getElementById('mainNav');

navToggle.addEventListener('click', () => {
  mainNav.classList.toggle('open');
});

mainNav.querySelectorAll('a').forEach((link) => {
  link.addEventListener('click', () => mainNav.classList.remove('open'));
});

// ── Contact form (client-side only, no backend) ────────────────────────────
const contactForm = document.getElementById('contactForm');
const successToast = document.getElementById('successToast');

contactForm.addEventListener('submit', (e) => {
  e.preventDefault();
  if (!contactForm.checkValidity()) {
    contactForm.reportValidity();
    return;
  }
  contactForm.reset();
  successToast.classList.remove('hidden');
  requestAnimationFrame(() => successToast.classList.add('visible'));
  setTimeout(() => {
    successToast.classList.remove('visible');
    setTimeout(() => successToast.classList.add('hidden'), 300);
  }, 3200);
});
