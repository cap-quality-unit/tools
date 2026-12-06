/* Keyboard and screen-reader help on every generator and review page (UX review, 6 Dec 2026):
   a "Skip to content" link, and the items of the check list reachable with Tab and usable with Enter or Space. */
(function () {
  var m = document.querySelector('main');
  if (m) {
    if (!m.id) m.id = 'main';
    if (!document.querySelector('.skip')) { var s = document.createElement('a'); s.className = 'skip'; s.href = '#' + m.id; s.textContent = 'Skip to content'; document.body.insertBefore(s, document.body.firstChild); }
  }
  function fix(root) {
    [].forEach.call(root.querySelectorAll('a:not([href])'), function (a) {
      if (a.dataset.kb) return; a.dataset.kb = '1'; a.setAttribute('role', 'button'); a.tabIndex = 0;
      a.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); a.click(); } });
    });
  }
  [].forEach.call(document.querySelectorAll('.checks'), function (ul) { fix(ul); new MutationObserver(function () { fix(ul); }).observe(ul, { childList: true, subtree: true }); });
})();
