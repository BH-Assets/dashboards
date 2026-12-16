/* bh-shell.js — side menu for every Bailey-Harris desk. Spec: claude/bh-ui-spec.md.
   1. Below 960px: opens and closes the slide-out menu. Needs a .bh-menu-btn in the header, a .bh-side-close
      inside .bh-side, and a <button class="bh-scrim"> after .bh-side.
   2. Icon rail, only on <body class="bh-page bh-has-rail">: draws the icon named in data-icon="..." into each
      .bh-side-item, wraps its text in .bh-side-label, and runs the Desks pop-out (.bh-desks-btn + .bh-rail-flyout).
      An empty .bh-rail-flyout is filled from DESKS below. Pages without bh-has-rail are left exactly as before.
   Pages that build their menu in script can call window.bhShell.paint() after rendering; a watcher also does it. */
(function(){
  var MQ='(max-width:960px)';
  /* 24x24 line icons, 2px stroke, square ends where it reads well. Drawn for BH (Equipment app style), no library. */
  var ICONS={
    home:'<path d="M3 11 12 4l9 7"/><path d="M5 10v10h14V10"/><path d="M10 20v-5h4v5"/>',
    dashboard:'<rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/>',
    list:'<path d="M9 6h12M9 12h12M9 18h12M4 6h1M4 12h1M4 18h1"/>',
    board:'<rect x="3" y="4" width="18" height="16"/><path d="M9 4v16M15 4v16"/>',
    calendar:'<rect x="3" y="5" width="18" height="16"/><path d="M3 10h18M8 3v4M16 3v4"/>',
    clock:'<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
    history:'<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5M12 7v5l3 2"/>',
    chart:'<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
    trend:'<path d="m3 17 6-6 4 4 8-8"/><path d="M15 7h6v6"/>',
    pulse:'<path d="M3 12h4l3-8 4 16 3-8h4"/>',
    money:'<rect x="2" y="6" width="20" height="12"/><circle cx="12" cy="12" r="2.5"/><path d="M6 12h.01M18 12h.01"/>',
    calculator:'<rect x="5" y="3" width="14" height="18"/><path d="M8 7h8v3H8zM8 14h.01M12 14h.01M16 14h.01M8 18h.01M12 18h.01M16 18h.01"/>',
    receipt:'<path d="M5 3h14v18l-3-2-2 2-2-2-2 2-2-2-3 2z"/><path d="M9 8h6M9 12h6"/>',
    doc:'<path d="M14 3H6v18h12V7z"/><path d="M14 3v4h4M9 13h6M9 17h6"/>',
    contract:'<path d="M14 3H6v18h12V7z"/><path d="M14 3v4h4"/><path d="M8 17c1.5-2 2.5-2 3 0s1.5 1 2.5-1 2 0 2.5 1"/>',
    library:'<path d="M4 4h6a2 2 0 0 1 2 2v14a2 2 0 0 0-2-2H4zM20 4h-6a2 2 0 0 0-2 2v14a2 2 0 0 1 2-2h6z"/>',
    news:'<rect x="3" y="4" width="14" height="16"/><path d="M17 8h4v10a2 2 0 0 1-4 0M7 8h6M7 12h6M7 16h4"/>',
    mail:'<rect x="3" y="5" width="18" height="14"/><path d="m3 6 9 7 9-7"/>',
    inbox:'<path d="M3 13h5l2 3h4l2-3h5"/><path d="M5 5h14l2 8v6H3v-6z"/>',
    upload:'<path d="M12 16V4M7 9l5-5 5 5M5 20h14"/>',
    shield:'<path d="M12 3 4 6v6c0 5 3.5 8 8 9 4.5-1 8-4 8-9V6z"/><path d="m9 12 2 2 4-4"/>',
    check:'<path d="m4 6 1.5 1.5L8 5M4 12l1.5 1.5L8 11M4 18l1.5 1.5L8 17M11 6h9M11 12h9M11 18h9"/>',
    alert:'<path d="M12 3 2 20h20z"/><path d="M12 10v4M12 17h.01"/>',
    flag:'<path d="M5 21V4M5 4h12l-2 4 2 4H5"/>',
    milestone:'<path d="m12 3 6 9-6 9-6-9z"/>',
    path:'<circle cx="5" cy="6" r="2"/><circle cx="19" cy="18" r="2"/><path d="M7 6h6a3 3 0 0 1 0 6h-2a3 3 0 0 0 0 6h6"/>',
    compare:'<path d="M8 3v18M16 3v18M4 7l4-4 4 4M12 17l4 4 4-4"/>',
    layers:'<path d="m12 2 9 5-9 5-9-5z"/><path d="m3 12 9 5 9-5M3 17l9 5 9-5"/>',
    user:'<circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/>',
    users:'<circle cx="9" cy="8" r="3.5"/><path d="M2 20a7 7 0 0 1 14 0M16 4.5a3.5 3.5 0 0 1 0 7M18 13.5a7 7 0 0 1 4 6.5"/>',
    globe:'<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/>',
    building:'<path d="M4 21V3h11v18M15 9h5v12M2 21h20M8 7h3M8 11h3M8 15h3"/>',
    tool:'<path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L3 18l3 3 6.3-6.3a4 4 0 0 0 5.4-5.4l-2.5 2.5-2.4-.6-.6-2.4z"/>',
    truck:'<path d="M2 6h12v10H2zM14 10h4l3 3v3h-7"/><circle cx="6" cy="18" r="2"/><circle cx="17" cy="18" r="2"/>',
    box:'<path d="M21 8 12 3 3 8l9 5zM3 8v8l9 5 9-5V8M12 13v8"/>',
    pin:'<path d="M12 21s7-6.2 7-12a7 7 0 1 0-14 0c0 5.8 7 12 7 12z"/><circle cx="12" cy="9" r="2.5"/>',
    laptop:'<rect x="5" y="5" width="14" height="10"/><path d="M2 19h20"/>',
    star:'<path d="m12 3 2.8 5.7 6.2.9-4.5 4.4 1 6.2-5.5-2.9-5.5 2.9 1-6.2L3 9.6l6.2-.9z"/>',
    search:'<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/>',
    sync:'<path d="M20 11a8 8 0 0 0-14.3-4.9L4 8M4 3v5h5M4 13a8 8 0 0 0 14.3 4.9L20 16M20 21v-5h-5"/>',
    help:'<circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.5 2.5 0 0 1 4.9.7c0 1.8-2.4 2.3-2.4 3.8M12 17h.01"/>',
    setup:'<path d="M4 6h10M18 6h2M4 12h4M12 12h8M4 18h12M20 18h0"/><circle cx="16" cy="6" r="2"/><circle cx="10" cy="12" r="2"/><circle cx="18" cy="18" r="2"/>',
    desks:'<g fill="currentColor" stroke="none"><rect x="3.5" y="3.5" width="3" height="3"/><rect x="10.5" y="3.5" width="3" height="3"/><rect x="17.5" y="3.5" width="3" height="3"/><rect x="3.5" y="10.5" width="3" height="3"/><rect x="10.5" y="10.5" width="3" height="3"/><rect x="17.5" y="10.5" width="3" height="3"/><rect x="3.5" y="17.5" width="3" height="3"/><rect x="10.5" y="17.5" width="3" height="3"/><rect x="17.5" y="17.5" width="3" height="3"/></g>'
  };
  /* The Desks pop-out. Same set and order as the launcher's All desks line (site/index.html DESK_LINKS); keep in step. */
  var D='https://dashboard.baileyharris.com';
  var DESKS=[
    ['All desks',D+'/','home'],
    ['Job Page',D+'/job/','building'],
    ['AP Desk',D+'/ap/','receipt'],
    ['Compliance Desk','https://compliance.baileyharris.com/','shield'],
    ['Project Information','https://projects.baileyharris.com/','chart'],
    ['Precon Desk',D+'/precon/','calculator'],
    ['Prequal & Sub Rating',D+'/prequal/','star'],
    ['Task Desk',D+'/tasks/','check'],
    ['AI roadmap',D+'/roadmap/','flag']
  ];
  function esc(s){return String(s).replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
  function svg(n){var p=ICONS[n];return p?'<svg class="bh-ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">'+p+'</svg>':'';}
  function isHere(href){
    try{var u=new URL(href,location.href);if(u.origin!==location.origin)return false;
      return u.pathname==='/'?location.pathname==='/'||location.pathname==='/index.html':location.pathname.indexOf(u.pathname)===0;}catch(e){return false;}
  }
  function rail(){return document.body&&document.body.classList.contains('bh-has-rail');}
  function paint(root){
    if(!rail())return;
    root=root||document;
    root.querySelectorAll('.bh-rail-flyout').forEach(function(f){
      if(f.querySelector('.bh-side-item'))return;
      var h=f.querySelector('.bh-side-h')?'':'<div class="bh-side-h">Other desks</div>';
      f.insertAdjacentHTML('beforeend',h+DESKS.filter(function(d){return!isHere(d[1]);}).map(function(d){
        return'<a class="bh-side-item" data-icon="'+d[2]+'" href="'+esc(d[1])+'">'+esc(d[0])+'</a>';}).join(''));
    });
    root.querySelectorAll('.bh-side .bh-side-item').forEach(function(it){
      if(!it.querySelector('.bh-side-label')){
        var t=[];it.childNodes.forEach(function(n){if(n.nodeType===3&&n.nodeValue.trim())t.push(n);});
        if(t.length){var s=document.createElement('span');s.className='bh-side-label';it.insertBefore(s,t[0]);t.forEach(function(n){s.appendChild(n);});}
      }
      var ic=it.getAttribute('data-icon');
      if(ic&&!it.querySelector('.bh-ico'))it.insertAdjacentHTML('afterbegin',svg(ic));
    });
  }
  function setMenu(open){
    document.body.classList.toggle('bh-menu-open',open);
    var b=document.querySelector('.bh-menu-btn');if(b)b.setAttribute('aria-expanded',open?'true':'false');
    if(open){var f=document.querySelector('.bh-side .bh-side-close');if(f)f.focus();}
  }
  function setDesks(open,focusBtn){
    var b=document.querySelector('.bh-desks-btn');if(!b)return;
    var f=document.getElementById(b.getAttribute('aria-controls'))||document.querySelector('.bh-rail-flyout');if(!f)return;
    f.hidden=!open;b.setAttribute('aria-expanded',open?'true':'false');
    if(open){var a=f.querySelector('.bh-side-item');if(a)a.focus();}else if(focusBtn)b.focus();
  }
  function desksOpen(){var b=document.querySelector('.bh-desks-btn');return!!b&&b.getAttribute('aria-expanded')==='true';}
  document.addEventListener('click',function(e){
    var t=e.target;
    if(t.closest('.bh-desks-btn')){setDesks(!desksOpen());return;}
    if(desksOpen()&&!t.closest('.bh-rail-flyout'))setDesks(false);
    if(t.closest('.bh-menu-btn'))setMenu(true);
    else if(t.closest('.bh-side-close, .bh-scrim'))setMenu(false);
    else if(t.closest('.bh-side .bh-side-item')&&matchMedia(MQ).matches)setMenu(false);
  });
  document.addEventListener('keydown',function(e){
    if(e.key!=='Escape')return;
    if(desksOpen())setDesks(false,true);
    else if(document.body.classList.contains('bh-menu-open'))setMenu(false);
  });
  function start(){
    if(!rail())return;
    paint();
    var q=0;new MutationObserver(function(){if(!q){q=requestAnimationFrame(function(){q=0;paint();});}})
      .observe(document.body,{childList:true,subtree:true});
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',start);else start();
  window.bhShell={paint:paint,icons:ICONS,desks:DESKS,svg:svg};
})();
