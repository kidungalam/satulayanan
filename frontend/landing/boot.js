window.LANDING_DEFAULT=/*@DEFAULT*/;
window.SIMRAPAT_API_URL=/*@API*/;
window.APP_ASET=/*@ASET*/;
(function(){try{var c=JSON.parse(localStorage.getItem('lp_cache')||'null'),p=localStorage.getItem('lp_tema'),t=p||(c&&c.landing&&c.landing.tema)||'auto';
document.documentElement.setAttribute('data-t',t==='gelap'||(t==='auto'&&window.matchMedia&&matchMedia('(prefers-color-scheme: dark)').matches)?'dark':'light');}catch(e){}})();
