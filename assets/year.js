/* 가전팀 대시보드 — 연도 선택 (2026 · 2027 …)
 * 구조: 사이트 루트 = 진행 중인 연도, archive/<연도>/ = 마감된 연도의 확정본(읽기 전용)
 * years.json 의 current / archived / upcoming 으로 버튼을 만든다.
 * 다른 페이지 스크립트가 쓸 수 있게 window.YEAR_CTX 를 남긴다(전년 비교용 데이터 경로 등).
 */
(function () {
  var me = document.currentScript;
  var ROOT = new URL('..', me.src).href;                    // 사이트 루트 (assets/ 의 상위)
  var here = location.href.split('#')[0].split('?')[0];
  var file = here.substring(here.lastIndexOf('/') + 1) || 'appliance-dashboard-77ac0c66.html';
  var m = here.match(/\/archive\/(\d{4})\//);
  var pageYear = m ? +m[1] : null;                          // 아카이브 페이지면 그 연도
  var YEAR_FALLBACK = +(me.getAttribute('data-year') || 0);  // years.json 을 못 읽을 때 대비
  var _ready; window.YEAR_READY = new Promise(function (res) { _ready = res; });   // 페이지 스크립트가 연도 정보를 기다릴 때 사용

  function urlFor(y, cfg) {
    return (y === cfg.current) ? ROOT + file : ROOT + 'archive/' + y + '/' + file;
  }
  function dataPathFor(y, cfg) {                             // 연도별 data 폴더(전년 비교용)
    if (y === cfg.current) return ROOT + 'data/';
    if ((cfg.archived || []).indexOf(y) >= 0) return ROOT + 'archive/' + y + '/data/';
    return null;
  }

  var css = '' +
    '.yr-switch{display:flex;gap:4px;margin:0 16px 12px;padding:3px;background:rgba(255,255,255,0.06);border-radius:8px;font-family:"IBM Plex Mono",monospace;}' +
    '.yr-switch a,.yr-switch span{flex:1;text-align:center;font-size:11px;font-weight:600;padding:5px 0;border-radius:6px;color:#8A97B0;text-decoration:none;border:none!important;display:block!important;}' +
    '.yr-switch a:hover{color:#fff;background:rgba(255,255,255,0.08);}' +
    '.yr-switch .on{background:#2563EB;color:#fff;}' +
    '.yr-switch .soon{opacity:.45;cursor:not-allowed;}' +
    '.yr-archive-bar{position:sticky;top:0;z-index:800;background:#FFF7E6;color:#8A5A00;border-bottom:1px solid #F3D9A4;font-size:12px;padding:7px 16px;font-family:"Noto Sans KR",sans-serif;}' +
    '.yr-archive-bar a{color:#2563EB;font-weight:600;margin-left:6px;}' +
    '@media (max-width:900px){.yr-switch{margin:0 6px 0 0;flex:0 0 auto;align-self:center;}.yr-switch a,.yr-switch span{padding:5px 8px;}}';

  function render(cfg) {
    var cur = cfg.current;
    var year = pageYear || cur;
    var years = [].concat(cfg.upcoming ? [cfg.upcoming] : [], [cur], (cfg.archived || []).slice().sort().reverse());
    years = years.filter(function (y, i) { return years.indexOf(y) === i; }).sort(function (a, b) { return b - a; });

    window.YEAR_CTX = {
      year: year, current: cur, isArchive: !!pageYear, root: ROOT,
      prevYear: year - 1, prevDataPath: dataPathFor(year - 1, cfg)
    };

    _ready(window.YEAR_CTX); document.dispatchEvent(new CustomEvent('yearready', { detail: window.YEAR_CTX }));
    var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);

    var box = document.createElement('div'); box.className = 'yr-switch';
    years.forEach(function (y) {
      var el;
      if (y === year) { el = document.createElement('span'); el.className = 'on'; }
      else if (y === cfg.upcoming && y > cur) { el = document.createElement('span'); el.className = 'soon'; el.title = cfg.upcomingNote || ''; }
      else { el = document.createElement('a'); el.href = urlFor(y, cfg); }
      el.textContent = y;
      box.appendChild(el);
    });
    var nav = document.querySelector('.side-nav');
    var brand = nav && nav.querySelector('.sn-brand');
    if (brand) {
      brand.parentNode.insertBefore(box, brand.nextSibling);
      var sm = brand.querySelector('small'); if (sm) sm.textContent = 'SK스토아 · ' + year;
    } else if (nav) nav.insertBefore(box, nav.firstChild);

    if (pageYear) {                                          // 아카이브 안내 띠
      var bar = document.createElement('div'); bar.className = 'yr-archive-bar';
      bar.innerHTML = '📦 ' + year + '년 확정 실적(보관본)입니다. 수치는 더 이상 바뀌지 않습니다.' +
        '<a href="' + urlFor(cur, cfg) + '">' + cur + '년 보기 →</a>';
      var main = document.querySelector('.main-wrap') || document.body;
      main.insertBefore(bar, main.firstChild);
    }
  }

  function go() {
    fetch(ROOT + 'years.json', { cache: 'no-store' })
      .then(function (r) { return r.json(); })
      .then(render)
      .catch(function () { render({ current: pageYear || YEAR_FALLBACK || new Date().getFullYear(), archived: [] }); });
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', go); else go();
})();
