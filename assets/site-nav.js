// The ONE menu for every public page (2026-12-30). Put this where the menu goes:
//   <script src="/assets/site-nav.js"></script>
// It runs in place, so the menu is there before the page paints. Change a link here only.
// Logo: Site Editor -> Brand & logo (site_content brand.logo) wins over the default file.
(function () {
  var ITEMS = [
    ['Upcoming', '/#events'],
    ['Watch', '/watch.html'],
    ['Radio', '/radio.html'],
    ['Dance Infusion', '/danceinfusion'],
    ['Book us', '/#book']
  ];
  // Follow links: small icons in the menu, a row at the top of every footer, and any
  // [data-follow] slot in a page. Dance Infusion has its own Instagram; the rest is shared.
  var DI = /^\/danceinfusion/.test(location.pathname);
  var FOLLOW = [
    ['Instagram', DI ? 'https://instagram.com/danceinfusionnyc' : 'https://instagram.com/comewithnyc', '<rect x="2.5" y="2.5" width="19" height="19" rx="5.5"/><circle cx="12" cy="12" r="4.2"/><circle cx="17.4" cy="6.6" r="1.1" fill="currentColor" stroke="none"/>'],
    ['YouTube', 'https://www.youtube.com/@comewithnyc', '<rect x="2" y="4.5" width="20" height="15" rx="4.5"/><path d="M10 8.8v6.4l5.4-3.2z" fill="currentColor" stroke="none"/>'],
    ['SoundCloud', 'https://soundcloud.com/comewithnyc', '<path d="M3 17v-5M6 17v-7M9 17V8M12 17V6.5"/><path d="M15 17V7.5a4.5 4.5 0 0 1 8.3 2.4"/><path d="M15 17h5.6a2.7 2.7 0 0 0 0-5.4"/>']
  ];
  function follow(where, words) {
    return FOLLOW.map(function (f) {
      return '<a href="' + f[1] + '" target="_blank" rel="noopener" data-track="follow-' + f[0].toLowerCase() + '-' + where + '"' + (words ? '' : ' aria-label="Follow on ' + f[0] + '" title="' + f[0] + '"') + '>' +
        '<svg viewBox="0 0 26 24" width="22" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + f[2] + '</svg>' + (words ? f[0] : '') + '</a>';
    }).join('');
  }
  var DEFAULT_LOGO = '/assets/come-with-logo.svg';
  var TINTS = { cream: '#EDE4D3', lime: '#a7e02e', white: '#ffffff', plum: '#5b2746' };
  var clean = function (p) { return p.replace(/\/index\.html$/, '/').replace(/\.html$/, ''); };
  var here = clean(location.pathname), home = here === '/';

  var css = '.cwnav{position:sticky;top:0;z-index:50;background:rgba(20,10,23,.9);backdrop-filter:blur(12px);border-bottom:1px solid #3a2640}' +
    '.cwnav .in{max-width:1180px;margin:0 auto;padding:0 24px;height:64px;display:flex;align-items:center;justify-content:space-between}' +
    '.cwnav .logo{display:flex;align-items:center;min-height:48px}.cwnav .logo img,.cwnav .logo span{height:30px;width:auto;display:block}' +
    '.cwnav .ls{display:flex;gap:26px;align-items:center;font-family:"DM Mono",monospace;font-size:.84rem;color:#b9aebe}' +
    '.cwnav .ls a{color:inherit;text-decoration:none;min-height:44px;display:flex;align-items:center}' +
    '.cwnav .ls a:hover,.cwnav .ls a[aria-current]{color:#EDE4D3}.cwnav .ls a[aria-current]{box-shadow:inset 0 -2px #a7e02e}' +
    '.cwnav .tg{display:none;background:none;border:0;color:#EDE4D3;font-size:1.5rem;width:48px;height:48px;margin-right:-12px;cursor:pointer}' +
    '.cwnav .fw{display:flex;gap:2px;margin-left:-6px;padding-left:12px;border-left:1px solid #3a2640}.cwnav .fw a{width:38px;justify-content:center}' +
    '.cwfollow{display:flex;flex-wrap:wrap;gap:4px 24px;align-items:center;font-family:"DM Mono",monospace;font-size:.84rem;color:#b9aebe}' +
    '.cwfollow a{display:inline-flex;gap:8px;align-items:center;min-height:44px;color:inherit;text-decoration:none}.cwfollow a:hover{color:#EDE4D3}.cwfollow a:focus-visible{outline:3px solid #e9b949;outline-offset:3px}' +
    '.cwfollow.foot{justify-content:center;max-width:1180px;margin:0 auto 26px;padding:0 24px}' +
    '.cwnav a:focus-visible,.cwnav button:focus-visible{outline:3px solid #e9b949;outline-offset:3px}' +
    '@media(max-width:860px){.cwnav .tg{display:block}' +
    '.cwnav .ls{display:none;position:absolute;top:64px;left:0;right:0;flex-direction:column;align-items:stretch;gap:0;background:#1d0f22;border-bottom:1px solid #3a2640;padding:8px 24px 16px;font-size:.95rem}' +
    '.cwnav .fw{border:0;margin:8px 0 0 -12px;padding:0;gap:6px}.cwnav .fw a{width:48px}.cwfollow,.cwfollow.foot{gap:4px 16px;font-size:.8rem}.cwnav .ls.open{display:flex}.cwnav .ls a{min-height:48px}.cwnav .ls a[aria-current]{box-shadow:none;color:#a7e02e}}';

  var links = ITEMS.map(function (i) {
    var href = home && i[1].slice(0, 2) === '/#' ? i[1].slice(1) : i[1];
    return '<a href="' + href + '"' + (clean(i[1]) === here ? ' aria-current="page"' : '') + '>' + i[0] + '</a>';
  }).join('');
  document.currentScript.insertAdjacentHTML('afterend', '<style>' + css + '</style>' +
    '<nav class="cwnav" aria-label="Main"><div class="in"><a class="logo" href="/" aria-label="Come With home"><img src="' + DEFAULT_LOGO + '" width="206" height="30" alt="Come With"></a>' +
    '<button class="tg" type="button" aria-label="Menu" aria-expanded="false">☰</button><div class="ls">' + links + '<div class="fw">' + follow('menu') + '</div></div></div></nav>');

  var nav = document.querySelector('.cwnav'), ls = nav.querySelector('.ls'), tg = nav.querySelector('.tg');
  function open(o) { ls.classList.toggle('open', o); tg.setAttribute('aria-expanded', o); }
  tg.addEventListener('click', function () { open(!ls.classList.contains('open')); });
  ls.addEventListener('click', function () { open(false); });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') open(false); });

  // Any [data-logo] slot on the page (footers) and the menu get the same logo.
  function setLogo(url, tint) {
    [].concat(nav.querySelector('.logo'), [].slice.call(document.querySelectorAll('[data-logo]'))).forEach(function (slot) {
      var img = new Image();
      img.alt = 'Come With';
      img.onload = function () {
        img.style.cssText = 'height:30px;width:auto;display:block';
        var col = TINTS[tint];
        if (!col) { slot.replaceChildren(img); return; }
        var s = document.createElement('span'), m = 'url("' + url + '") left center/contain no-repeat';
        s.style.cssText = 'display:block;height:30px;width:' + Math.round(30 * img.naturalWidth / img.naturalHeight) + 'px;background:' + col;
        s.style.webkitMask = m; s.style.mask = m; slot.replaceChildren(s);
      };
      img.src = url;
    });
  }
  var KEY = 'sb_publishable_IkigzWOTU3ZSMK9DxqwwJw_AaQkShCi';
  document.addEventListener('DOMContentLoaded', function () {
    document.querySelectorAll('[data-follow]').forEach(function (el) { el.classList.add('cwfollow'); el.innerHTML = follow('page', true); });
    var foot = document.querySelector('footer');
    if (foot) foot.insertAdjacentHTML('afterbegin', '<div class="cwfollow foot">' + follow('footer', true) + '</div>');
    fetch('https://yaytdosxfhcqatmhctzk.supabase.co/rest/v1/site_content?select=key,value&key=in.(brand.logo,brand.logo_tint)', { headers: { apikey: KEY, Authorization: 'Bearer ' + KEY } })
      .then(function (r) { return r.ok ? r.json() : []; })
      .then(function (rows) {
        var c = {}; rows.forEach(function (r) { c[r.key] = r.value; });
        var url = /^https:\/\//.test(c['brand.logo'] || '') ? c['brand.logo'] : DEFAULT_LOGO;
        setLogo(url, url === DEFAULT_LOGO ? 'none' : (c['brand.logo_tint'] || 'cream'));
      }).catch(function () { setLogo(DEFAULT_LOGO, 'none'); });
  });
})();
