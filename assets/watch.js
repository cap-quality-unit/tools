/* Video player for the "Watch how" buttons: any element with data-video="name" opens assets/video/name.mp4 */
(function () {
  var css = '.wbtn{display:inline-flex;align-items:center;gap:8px;border:1.5px solid #C9A227;background:#fff;color:#1B2E4B;font:700 14px Inter,Arial,sans-serif;padding:8px 14px;cursor:pointer;text-decoration:none;margin-top:8px}' +
    '.wbtn:hover{background:#C9A227;color:#1B2E4B}.wbtn i{font-style:normal;width:22px;height:22px;border-radius:11px;background:#1B2E4B;color:#C9A227;display:inline-flex;align-items:center;justify-content:center;font-size:10px}' +
    '.wdlg{border:0;padding:0;background:transparent;max-width:min(1200px,94vw);width:94vw}.wdlg::backdrop{background:rgba(15,25,45,.82)}' +
    '.wdlg .wbox{background:#1B2E4B;border-top:4px solid #C9A227;padding:12px}.wdlg video{width:100%;display:block;aspect-ratio:16/9;background:#000}' +
    '.wdlg .whead{display:flex;justify-content:space-between;align-items:center;color:#E2CB8C;font:700 16px Inter,Arial,sans-serif;padding:2px 4px 10px}.wdlg button{background:none;border:0;color:#fff;font-size:26px;cursor:pointer;line-height:1}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
  var d;
  function open(name, title) {
    if (!d) {
      d = document.createElement('dialog'); d.className = 'wdlg';
      d.innerHTML = '<div class="wbox"><div class="whead"><span></span><button type="button" aria-label="Close">×</button></div><video controls playsinline preload="metadata"></video></div>';
      document.body.appendChild(d);
      d.querySelector('button').addEventListener('click', function () { d.close(); });
      d.addEventListener('close', function () { d.querySelector('video').pause(); });
      d.addEventListener('click', function (e) { if (e.target === d) d.close(); });
    }
    var v = d.querySelector('video'); v.poster = 'assets/video/' + name + '.jpg'; v.src = 'assets/video/' + name + '.mp4';
    d.querySelector('.whead span').textContent = title || 'Watch how';
    d.showModal(); v.play().catch(function () {});
  }
  document.addEventListener('click', function (e) {
    var b = e.target.closest && e.target.closest('[data-video]');
    if (!b) return; e.preventDefault(); open(b.dataset.video, b.dataset.title);
  });
})();
