(function () {
  var button = document.querySelector('.menu-button[popovertarget="site-menu"]');
  var menu = document.getElementById('site-menu');
  if (!button || !menu) return;

  var supportsPopover = Object.hasOwn(HTMLElement.prototype, 'popover');

  if (supportsPopover) {
    menu.addEventListener('toggle', function (event) {
      button.setAttribute('aria-expanded', String(event.newState === 'open'));
    });
    return;
  }

  // Lightweight offline fallback for older browsers without native Popover API.
  function closeMenu(restoreFocus) {
    if (!menu.classList.contains('is-open')) return;
    menu.classList.remove('is-open');
    button.setAttribute('aria-expanded', 'false');
    if (restoreFocus) button.focus();
  }

  button.addEventListener('click', function (event) {
    event.stopPropagation();
    var willOpen = !menu.classList.contains('is-open');
    menu.classList.toggle('is-open', willOpen);
    button.setAttribute('aria-expanded', String(willOpen));
  });

  document.addEventListener('click', function (event) {
    if (!menu.contains(event.target) && !button.contains(event.target)) {
      closeMenu(false);
    }
  });

  document.addEventListener('keydown', function (event) {
    if (event.key === 'Escape') {
      closeMenu(true);
    }
  });
})();
