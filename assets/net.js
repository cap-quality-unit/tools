/* Network safety for the signed-in site (10 Dec 2026).
   Sign-in lasts 24 hours. A page left open past that cannot download anything from
   the site any more: the request is sent to the sign-in page instead. So:
   1. each page downloads its Word templates as soon as it opens and keeps them in
      memory; generating a file then works even after the sign-in has ended;
   2. if a download still fails, the message says what to do (reload, sign in again,
      entries are kept) instead of a technical error. */
(function () {
  'use strict';
  if (!window.fetch || window.__dquNet) return;
  window.__dquNet = 1;
  var real = window.fetch.bind(window), mem = {};
  var MSG = 'The page could not reach the site. Your sign-in may have ended (it lasts 24 hours) or the connection dropped. ' +
            'Reload the page and sign in again if asked: everything you entered is kept in this browser.';
  function key(u) {
    try { var x = new URL(u, location.href); if (x.origin !== location.origin) return null; return x.pathname.replace(/^.*\/assets\//, 'assets/'); }
    catch (e) { return null; }
  }
  function cacheable(k) { return k && /^assets\/templates\/[^?]+\.(docx|xlsx)$/i.test(k); }
  function stale(r) {
    if (!r) return true;
    if (r.type === 'opaqueredirect') return true;
    if (r.redirected) { try { if (new URL(r.url).origin !== location.origin) return true; } catch (e) {} }
    return false;
  }
  window.fetch = function (input, init) {
    var url = typeof input === 'string' ? input : (input && input.url) || '';
    var k = key(url), method = ((init && init.method) || (input && input.method) || 'GET').toUpperCase();
    if (!k || method !== 'GET') return real(input, init);
    return real(input, init).then(function (r) {
      if (stale(r)) throw new TypeError('signin');
      if (r.ok && cacheable(k)) { r.clone().arrayBuffer().then(function (b) { mem[k] = b; }, function () {}); }
      return r;
    }).catch(function (err) {
      if (cacheable(k) && mem[k]) return new Response(mem[k].slice(0), { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
      var e = new Error(MSG); e.cause = err; throw e;
    });
  };
  /* templates each page needs, downloaded once the page has opened */
  var PAGE = {
    'fdm': ['fdm_studio.docx', 'fdm_theoretical.docx'],
    'report': ['tp154.docx', 'tp156.docx'],
    'assess': ['assessment_record.docx', 'student_work.docx'],
    'activities': ['activities.docx'],
    'form5': ['form5.docx'],
    'semester': ['stream_form1.docx', 'stream_form2.docx', 'stream_form3.docx'],
    'yearly': ['stream_form4.docx']
  };
  var page = (location.pathname.split('/').pop() || 'index').replace(/\.html$/, '');
  var list = PAGE[page];
  if (!list) return;
  function preload() {
    list.forEach(function (f, i) {
      setTimeout(function () { window.fetch('assets/templates/' + f, { cache: 'no-cache' }).catch(function () {}); }, 400 * i);
    });
  }
  if (document.readyState === 'complete') setTimeout(preload, 800);
  else window.addEventListener('load', function () { setTimeout(preload, 800); });
})();
