/* Site-wide interaction layer (10 Dec 2026): cursor spotlight and gentle tilt on cards. */
(function(){
  'use strict';
  if(!window.matchMedia||!matchMedia('(hover:hover) and (pointer:fine)').matches) return;
  var still=matchMedia('(prefers-reduced-motion: reduce)').matches;
  var SPOT='.tool,.next a,.vcard,.subbox,.paths>.path,.loadbox,.drop,.prefill';
  var TILT='.tool,.paths>.path';
  function setup(root){
    [].forEach.call((root||document).querySelectorAll(SPOT),function(el){
      if(el.__spot) return; el.__spot=1;
      if(getComputedStyle(el).position==='static') el.style.position='relative';
      el.classList.add('spot-host');
      var s=document.createElement('span'); s.className='spot'; s.setAttribute('aria-hidden','true'); el.insertBefore(s,el.firstChild);
      var tilt=!still&&el.matches(TILT); if(tilt) el.classList.add('tilt');
      var raf=0;
      el.addEventListener('pointermove',function(e){
        var r=el.getBoundingClientRect(), x=e.clientX-r.left, y=e.clientY-r.top;
        if(raf) cancelAnimationFrame(raf);
        raf=requestAnimationFrame(function(){
          el.style.setProperty('--mx',x+'px'); el.style.setProperty('--my',y+'px');
          if(tilt){ el.style.setProperty('--ry',((x/r.width)-.5)*5+'deg'); el.style.setProperty('--rx',(.5-(y/r.height))*5+'deg'); }
        });
      });
      el.addEventListener('pointerleave',function(){ el.style.setProperty('--rx','0deg'); el.style.setProperty('--ry','0deg'); });
    });
  }
  function go(){ setup(); new MutationObserver(function(m){ m.forEach(function(x){ [].forEach.call(x.addedNodes,function(n){ if(n.nodeType===1) setup(n.parentNode||n); }); }); }).observe(document.body,{childList:true,subtree:true}); }
  if(document.readyState==='loading') document.addEventListener('DOMContentLoaded',go); else go();
})();
