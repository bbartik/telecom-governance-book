/* ── Nav: scroll state ─────────────────────────────────────────────────────── */
const nav = document.getElementById('nav');
window.addEventListener('scroll', () => {
  nav.classList.toggle('scrolled', window.scrollY > 40);
}, { passive: true });

/* ── Nav: mobile toggle ────────────────────────────────────────────────────── */
const toggle   = document.querySelector('.nav-toggle');
const navLinks = document.getElementById('nav-links');

toggle?.addEventListener('click', () => {
  const open = navLinks.classList.toggle('open');
  toggle.setAttribute('aria-expanded', String(open));
});

// Close when any nav link is clicked
navLinks?.querySelectorAll('a').forEach(link => {
  link.addEventListener('click', () => {
    navLinks.classList.remove('open');
    toggle.setAttribute('aria-expanded', 'false');
  });
});

// Close on outside click
document.addEventListener('click', e => {
  if (!nav.contains(e.target)) {
    navLinks?.classList.remove('open');
    toggle?.setAttribute('aria-expanded', 'false');
  }
});

/* ── Smooth scroll with fixed-nav offset ───────────────────────────────────── */
document.querySelectorAll('a[href^="#"]').forEach(anchor => {
  anchor.addEventListener('click', e => {
    const id     = anchor.getAttribute('href');
    const target = document.querySelector(id);
    if (!target) return;
    e.preventDefault();
    const offset = 80;
    const top    = target.getBoundingClientRect().top + window.scrollY - offset;
    window.scrollTo({ top, behavior: 'smooth' });
  });
});

/* ── Fade-in on scroll ─────────────────────────────────────────────────────── */
const observer = new IntersectionObserver(entries => {
  entries.forEach((entry, i) => {
    if (entry.isIntersecting) {
      // Stagger siblings for a cascade effect
      const siblings = [...entry.target.parentElement.querySelectorAll('.fade-in')];
      const delay    = siblings.indexOf(entry.target) * 80;
      setTimeout(() => entry.target.classList.add('visible'), delay);
      observer.unobserve(entry.target);
    }
  });
}, { threshold: 0.12 });

document.querySelectorAll('.fade-in').forEach(el => observer.observe(el));

/* ── Contact form: AJAX via Formspree ──────────────────────────────────────── */
const form      = document.getElementById('contact-form');
const formWrap  = document.getElementById('form-wrap');
const submitBtn = document.getElementById('submit-btn');

form?.addEventListener('submit', async e => {
  e.preventDefault();

  submitBtn.textContent = 'Sending\u2026';
  submitBtn.disabled    = true;

  try {
    const res = await fetch(form.action, {
      method:  'POST',
      body:    new FormData(form),
      headers: { 'Accept': 'application/json' }
    });

    if (res.ok) {
      formWrap.innerHTML = `
        <div class="form-success">
          <div class="form-success-icon">&check;</div>
          <h3>Message Received</h3>
          <p>Thank you. You will be notified as soon as the book is available on Amazon, and we will follow up on any consulting inquiries shortly.</p>
        </div>
      `;
    } else {
      const data = await res.json().catch(() => ({}));
      const msg  = data?.errors?.[0]?.message || 'Something went wrong. Please try again.';
      alert(msg);
      submitBtn.textContent = 'Send Message';
      submitBtn.disabled    = false;
    }
  } catch {
    alert('Network error. Please check your connection and try again.');
    submitBtn.textContent = 'Send Message';
    submitBtn.disabled    = false;
  }
});
