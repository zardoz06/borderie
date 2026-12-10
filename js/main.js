
document.documentElement.classList.add('js');
(function(){
  var pages = Array.prototype.slice.call(document.querySelectorAll('.page'));
  if(!pages.length) return;
  var cur = 0;
  var info = document.getElementById('pageinfo');
  var sel  = document.getElementById('jump');
  var prev = document.getElementById('prev');
  var next = document.getElementById('next');
  function show(i, scroll){
    i = Math.max(0, Math.min(pages.length-1, i));
    pages[cur].classList.remove('active');
    cur = i;
    pages[cur].classList.add('active');
    var n = cur+1;
    info.textContent = 'Page ' + n + ' / ' + pages.length;
    if(sel) sel.value = String(n);
    prev.disabled = (cur===0);
    next.disabled = (cur===pages.length-1);
    if(scroll!==false) window.scrollTo({top:0});
    if(history.replaceState) history.replaceState(null,'','#page-'+n);
  }
  function target(){
    var m = location.hash.match(/^#page-(\d+)$/);
    return m ? Math.min(pages.length, Math.max(1, parseInt(m[1],10))) - 1 : 0;
  }
  prev.addEventListener('click', function(){ show(cur-1); });
  next.addEventListener('click', function(){ show(cur+1); });
  if(sel){
    pages.forEach(function(_, idx){
      var o = document.createElement('option');
      o.value = String(idx+1); o.textContent = 'Page ' + (idx+1);
      sel.appendChild(o);
    });
    sel.addEventListener('change', function(){ show(parseInt(sel.value,10)-1); });
  }
  document.addEventListener('keydown', function(e){
    if(e.key==='ArrowRight' || e.key==='PageDown' || e.key===' '){ e.preventDefault(); show(cur+1); }
    if(e.key==='ArrowLeft'  || e.key==='PageUp'){ e.preventDefault(); show(cur-1); }
    if(e.key==='Home'){ e.preventDefault(); show(0); }
    if(e.key==='End'){ e.preventDefault(); show(pages.length-1); }
  });
  window.addEventListener('hashchange', function(){ show(target()); });
  show(target(), false);
})();
