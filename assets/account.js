/* Signed-in account menu (10 Dec 2026).
   Behind the sign-in lock, the page asks who signed in (/cdn-cgi/access/get-identity),
   finds the colleague in faculty.json and shows an account button in the menu bar:
   initials, name, email, a few links and Sign out. Where there is no sign-in
   (an old link, a local copy) nothing is shown and nothing changes.
   It also offers the official name and email to the generators, only where the
   colleague has not typed them yet. */
(function () {
  'use strict';
  var KEY = 'dqu_id';
  var TITLES = /^(prof|dr|eng|ar|arch|mr|mrs|ms|miss)\.?$/i;

  function initials(name, email) {
    var w = String(name || '').replace(/[,.]/g, ' ').split(/\s+/).filter(function (x) { return x && !TITLES.test(x); });
    if (w.length >= 2) return (w[0][0] + w[w.length - 1][0]).toUpperCase();
    if (w.length === 1) return w[0].slice(0, 2).toUpperCase();
    return String(email || '?').slice(0, 2).toUpperCase();
  }
  function shortName(name) {
    var w = String(name || '').split(/\s+/).filter(Boolean);
    if (!w.length) return '';
    var t = TITLES.test(w[0]) ? w.shift() + ' ' : '';
    return t + (w[0] || '') + (w.length > 1 ? ' ' + w[w.length - 1] : '');
  }
  function el(tag, cls, html) { var e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; }
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

  var ICON = {
    home: '<path d="M3 10.5 12 3l9 7.5V20a1 1 0 0 1-1 1h-5v-6h-6v6H4a1 1 0 0 1-1-1z"/>',
    streams: '<path d="M4 5h16M4 12h16M4 19h10"/>',
    guide: '<path d="M6 3h9l4 4v14H6z"/><path d="M14 3v5h5M9 13h6M9 17h6"/>',
    mail: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m4 7 8 6 8-6"/>',
    out: '<path d="M15 4h3a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2h-3"/><path d="M10 17l-5-5 5-5M5 12h11"/>',
    chev: '<path d="m6 9 6 6 6-6"/>'
  };
  function svg(name, cls) {
    return '<svg class="' + (cls || 'ai') + '" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' + ICON[name] + '</svg>';
  }

  function render(id) {
    var bar = document.querySelector('.hA2 .in');
    if (!bar || bar.querySelector('.acct')) return;
    var name = id.name || id.email, ini = initials(id.name, id.email);
    var wrap = el('div', 'acct');
    var btn = el('button', 'acct-btn');
    btn.type = 'button';
    btn.setAttribute('aria-haspopup', 'menu');
    btn.setAttribute('aria-expanded', 'false');
    btn.setAttribute('aria-controls', 'acctMenu');
    btn.setAttribute('aria-label', 'Account: ' + name);
    btn.innerHTML = '<span class="acct-av" aria-hidden="true">' + esc(ini) + '</span><span class="acct-nm">' + esc(shortName(name)) + '</span>' + svg('chev', 'acct-chev');
    var menu = el('div', 'acct-menu');
    menu.id = 'acctMenu';
    menu.setAttribute('role', 'menu');
    menu.setAttribute('aria-label', 'Account');
    menu.hidden = true;
    menu.innerHTML =
      '<div class="acct-head"><span class="acct-av lg" aria-hidden="true">' + esc(ini) + '</span><div class="acct-who">' +
      '<b>' + esc(name) + '</b><span class="acct-mail">' + esc(id.email) + '</span>' +
      '<span class="acct-role">' + (id.known ? 'Teaching staff · College of Architecture and Planning' : 'Signed in') + '</span></div></div>' +
      '<div class="acct-sep" role="separator"></div>' +
      '<a role="menuitem" href="index.html">' + svg('home') + '<span>Course files home</span></a>' +
      '<a role="menuitem" href="streams.html">' + svg('streams') + '<span>Stream reviews</span></a>' +
      '<a role="menuitem" href="assets/guide.pdf" target="_blank" rel="noopener">' + svg('guide') + '<span>Download the guide (PDF)</span></a>' +
      '<a role="menuitem" href="mailto:cap_quality@qu.edu.sa">' + svg('mail') + '<span>Contact the Development and Quality Unit</span></a>' +
      '<div class="acct-sep" role="separator"></div>' +
      '<a role="menuitem" class="acct-out" href="/cdn-cgi/access/logout">' + svg('out') + '<span>Sign out</span></a>';
    wrap.appendChild(btn);
    wrap.appendChild(menu);
    bar.appendChild(wrap);
    bar.classList.add('hasacct');

    var items = function () { return [].slice.call(menu.querySelectorAll('[role=menuitem]')); };
    function open(focusFirst) {
      menu.hidden = false;
      btn.setAttribute('aria-expanded', 'true');
      requestAnimationFrame(function () { wrap.classList.add('open'); });
      if (focusFirst) items()[0].focus();
    }
    function close(back) {
      wrap.classList.remove('open');
      btn.setAttribute('aria-expanded', 'false');
      menu.hidden = true;
      if (back) btn.focus();
    }
    btn.addEventListener('click', function () { if (menu.hidden) open(false); else close(false); });
    btn.addEventListener('keydown', function (e) {
      if (e.key === 'ArrowDown' || e.key === 'Enter' || e.key === ' ') { e.preventDefault(); open(true); }
    });
    menu.addEventListener('keydown', function (e) {
      var list = items(), i = list.indexOf(document.activeElement);
      if (e.key === 'Escape') { e.preventDefault(); close(true); }
      else if (e.key === 'ArrowDown') { e.preventDefault(); list[(i + 1) % list.length].focus(); }
      else if (e.key === 'ArrowUp') { e.preventDefault(); list[(i - 1 + list.length) % list.length].focus(); }
      else if (e.key === 'Home') { e.preventDefault(); list[0].focus(); }
      else if (e.key === 'End') { e.preventDefault(); list[list.length - 1].focus(); }
      else if (e.key === 'Tab') { close(false); }
    });
    document.addEventListener('click', function (e) { if (!wrap.contains(e.target) && !menu.hidden) close(false); });
    /* sign out: end the session of this site, then the sign-in of the team, and come back to our own page */
    menu.querySelector('.acct-out').addEventListener('click', function (e) {
      try { sessionStorage.removeItem(KEY); } catch (x) {}
      e.preventDefault();
      var back = location.origin + '/signed-out',
          team = 'https://cap-quality.cloudflareaccess.com/cdn-cgi/access/logout?returnTo=' + encodeURIComponent(back),
          go = function () { location.href = team; };
      try { fetch('/cdn-cgi/access/logout', { credentials: 'same-origin', redirect: 'manual', cache: 'no-store' }).then(go, go); }
      catch (x) { go(); }
      setTimeout(go, 2500);
    });
  }

  /* the official name and email, offered to the generators where nothing was typed yet */
  function offer(id) {
    if (!id.known) return;
    try {
      var me = JSON.parse(localStorage.getItem('dqu_me') || '{}'), ch = false;
      if (!me.instructor) { me.instructor = id.name; ch = true; }
      if (!me.email) { me.email = id.email; ch = true; }
      if (ch) localStorage.setItem('dqu_me', JSON.stringify(me));
    } catch (x) {}
    /* the boxes are filled on the FDM page only: on the Course Report and Form 5 the names come from the FDM of the same
       section (a name typed there counts as written by hand and would stop that), so they are never filled from the sign-in */
    if (!/(^|\/)fdm(\.html)?$/.test(location.pathname)) return;
    [['instructor', id.name], ['email', id.email]].forEach(function (p) {
      var f = document.getElementById(p[0]);
      if (!f || f.tagName !== 'INPUT' || f.value || f.disabled || f.readOnly || !f.offsetParent) return;
      if (p[0] === 'email' && f.type !== 'email') return;
      f.value = p[1];
      f.dispatchEvent(new Event('input', { bubbles: true }));
    });
  }

  function lookup(email) {
    return fetch('faculty.json', { cache: 'no-cache' }).then(function (r) { return r.ok ? r.json() : []; }, function () { return []; })
      .then(function (list) {
        var e = email.toLowerCase(), f = (list || []).filter(function (x) { return String(x.email || '').toLowerCase() === e; })[0];
        return { email: email, name: f ? f.en : '', known: !!f };
      });
  }

  function who() {
    var local = /^(localhost|127\.0\.0\.1|\[::1\])$/.test(location.hostname);
    if (local && window.DQU_TEST_EMAIL) return Promise.resolve(window.DQU_TEST_EMAIL);
    if (location.protocol !== 'https:' || /github\.io$/.test(location.hostname)) return Promise.resolve('');
    return fetch('/cdn-cgi/access/get-identity', { credentials: 'include', cache: 'no-store' })
      .then(function (r) { return r.ok ? r.json() : {}; }, function () { return {}; })
      .then(function (j) { return (j && j.email) || ''; }, function () { return ''; });
  }

  function start() {
    var cached = null;
    try { cached = JSON.parse(sessionStorage.getItem(KEY) || 'null'); } catch (x) {}
    if (cached && cached.email) { render(cached); offer(cached); }
    who().then(function (email) {
      if (!email) return;
      if (cached && cached.email === email) return;
      return lookup(email).then(function (id) {
        try { sessionStorage.setItem(KEY, JSON.stringify(id)); } catch (x) {}
        var old = document.querySelector('.hA2 .acct');
        if (old) old.parentNode.removeChild(old);
        render(id); offer(id);
      });
    });
    /* fields that appear later (after a course is chosen) */
    document.addEventListener('change', function () {
      var id = null; try { id = JSON.parse(sessionStorage.getItem(KEY) || 'null'); } catch (x) {}
      if (id) setTimeout(function () { offer(id); }, 400);
    }, true);
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
