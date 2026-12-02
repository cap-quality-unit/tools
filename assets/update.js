/* A newer version of the site: the page asks the site every two minutes, and when the tab is shown again.
   When the site has changed, a bar offers to load the new version. Entries are kept: the pages save them as you type. */
(function () {
  var s = document.currentScript, m = s && s.src.match(/[?&]v=(\d+)/), V = m ? m[1] : '';
  if (!V) return;
  var shown = false;
  function bar(nv) {
    if (shown) return; shown = true;
    var b = document.createElement('div'); b.className = 'upd'; b.setAttribute('role', 'status');
    b.innerHTML = '<span><b>A newer version of this page is on the site.</b> What you entered is kept.</span><button type="button">Update now</button>';
    b.querySelector('button').addEventListener('click', function () {
      var u = new URL(location.href); u.searchParams.set('r', nv);
      setTimeout(function () { location.replace(u.toString()); }, 500); /* lets the last typing be saved */
    });
    document.body.appendChild(b);
  }
  function check() {
    fetch('version.json?t=' + Date.now(), { cache: 'no-store' }).then(function (r) { return r.json(); })
      .then(function (d) { if (d && d.v && String(d.v) > V) bar(String(d.v)); }).catch(function () { });
  }
  check(); setInterval(check, 120000);
  document.addEventListener('visibilitychange', function () { if (!document.hidden) check(); });
  window.addEventListener('pageshow', function (e) { if (e.persisted) check(); });
})();
