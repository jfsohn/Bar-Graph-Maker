/* ============================================
   Dr. Jason B. Diamond — Site Interactions
   ============================================ */

(function () {
  'use strict';

  // --- Preloader ---
  window.addEventListener('load', function () {
    var preloader = document.getElementById('preloader');
    if (preloader) {
      setTimeout(function () {
        preloader.classList.add('loaded');
      }, 800);
    }
  });

  // --- Header scroll effect ---
  var header = document.getElementById('header');
  var lastScroll = 0;

  function onScroll() {
    var scrollY = window.pageYOffset;
    if (header) {
      if (scrollY > 80) {
        header.classList.add('scrolled');
      } else {
        header.classList.remove('scrolled');
      }
    }
    lastScroll = scrollY;
  }

  window.addEventListener('scroll', onScroll, { passive: true });

  // --- Mobile Navigation ---
  var navToggle = document.getElementById('navToggle');
  var navLinks = document.getElementById('navLinks');

  if (navToggle && navLinks) {
    navToggle.addEventListener('click', function () {
      var isOpen = navLinks.classList.toggle('open');
      navToggle.classList.toggle('active');
      navToggle.setAttribute('aria-expanded', isOpen);
    });

    // Close on link click
    navLinks.querySelectorAll('a').forEach(function (link) {
      link.addEventListener('click', function () {
        navLinks.classList.remove('open');
        navToggle.classList.remove('active');
        navToggle.setAttribute('aria-expanded', 'false');
      });
    });
  }

  // --- Smooth Scroll for anchor links ---
  document.querySelectorAll('a[href^="#"]').forEach(function (anchor) {
    anchor.addEventListener('click', function (e) {
      var targetId = this.getAttribute('href');
      if (targetId === '#') return;
      var target = document.querySelector(targetId);
      if (target) {
        e.preventDefault();
        target.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    });
  });

  // --- Scroll Animations (Intersection Observer) ---
  function initAnimations() {
    var elements = document.querySelectorAll('[data-animate]');
    if (!('IntersectionObserver' in window)) {
      // Fallback: show everything
      elements.forEach(function (el) {
        el.classList.add('animated');
      });
      return;
    }

    var observer = new IntersectionObserver(
      function (entries) {
        entries.forEach(function (entry) {
          if (entry.isIntersecting) {
            var delay = parseInt(entry.target.getAttribute('data-delay')) || 0;
            setTimeout(function () {
              entry.target.classList.add('animated');
            }, delay);
            observer.unobserve(entry.target);
          }
        });
      },
      { threshold: 0.1, rootMargin: '0px 0px -50px 0px' }
    );

    elements.forEach(function (el) {
      observer.observe(el);
    });
  }

  // --- Counter Animation ---
  function animateCounters() {
    var counters = document.querySelectorAll('[data-count]');
    if (!('IntersectionObserver' in window)) {
      counters.forEach(function (counter) {
        counter.textContent = counter.getAttribute('data-count');
      });
      return;
    }

    var observer = new IntersectionObserver(
      function (entries) {
        entries.forEach(function (entry) {
          if (entry.isIntersecting) {
            var el = entry.target;
            var target = parseInt(el.getAttribute('data-count'));
            var duration = 2000;
            var start = 0;
            var startTime = null;

            function step(timestamp) {
              if (!startTime) startTime = timestamp;
              var progress = Math.min((timestamp - startTime) / duration, 1);
              // Ease out cubic
              var eased = 1 - Math.pow(1 - progress, 3);
              el.textContent = Math.floor(eased * target).toLocaleString();
              if (progress < 1) {
                requestAnimationFrame(step);
              } else {
                el.textContent = target.toLocaleString();
              }
            }

            requestAnimationFrame(step);
            observer.unobserve(el);
          }
        });
      },
      { threshold: 0.5 }
    );

    counters.forEach(function (counter) {
      observer.observe(counter);
    });
  }

  // --- Procedures Tab Switching ---
  function initTabs() {
    var tabBtns = document.querySelectorAll('.tab-btn');
    var cards = document.querySelectorAll('.procedure-card');

    tabBtns.forEach(function (btn) {
      btn.addEventListener('click', function () {
        var tab = this.getAttribute('data-tab');

        // Update active tab
        tabBtns.forEach(function (b) {
          b.classList.remove('active');
        });
        this.classList.add('active');

        // Show/hide cards with staggered animation
        cards.forEach(function (card, index) {
          if (card.getAttribute('data-category') === tab) {
            card.style.display = '';
            card.classList.remove('animated');
            setTimeout(function () {
              card.classList.add('animated');
            }, index * 50);
          } else {
            card.style.display = 'none';
          }
        });
      });
    });
  }

  // --- Contact Form ---
  function initForm() {
    var form = document.getElementById('contactForm');
    if (!form) return;

    form.addEventListener('submit', function (e) {
      e.preventDefault();

      var name = form.querySelector('#name');
      var email = form.querySelector('#email');
      var valid = true;

      // Simple validation
      if (!name.value.trim()) {
        name.style.borderColor = '#c0392b';
        valid = false;
      } else {
        name.style.borderColor = '';
      }

      if (!email.value.trim() || !email.value.includes('@')) {
        email.style.borderColor = '#c0392b';
        valid = false;
      } else {
        email.style.borderColor = '';
      }

      if (!valid) return;

      // Show success state
      var btn = form.querySelector('button[type="submit"]');
      var originalText = btn.textContent;
      btn.textContent = 'Thank You!';
      btn.style.background = '#27ae60';
      btn.disabled = true;

      setTimeout(function () {
        btn.textContent = originalText;
        btn.style.background = '';
        btn.disabled = false;
        form.reset();
      }, 3000);
    });
  }

  // --- Parallax-like hero background movement ---
  function initHeroParallax() {
    var heroBg = document.querySelector('.hero-bg');
    if (!heroBg) return;

    window.addEventListener('mousemove', function (e) {
      var x = (e.clientX / window.innerWidth - 0.5) * 20;
      var y = (e.clientY / window.innerHeight - 0.5) * 20;
      heroBg.style.transform = 'translate(' + x + 'px, ' + y + 'px) scale(1.05)';
    }, { passive: true });
  }

  // --- Initialize ---
  document.addEventListener('DOMContentLoaded', function () {
    initAnimations();
    animateCounters();
    initTabs();
    initForm();
    initHeroParallax();
  });
})();
