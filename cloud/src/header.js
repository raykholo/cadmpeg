// The one header of progress.dutchmancad.xyz (Designs, Gallery, Fixtures, Scoreboard, Why): one row on a desktop, two on a phone.
// Identical to src/progress-header.mjs in dutchman-discord-bot (the Scoreboard); change both together.
const escAttr = (s) => String(s).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const TABS = [['/', 'Designs', 'designs'], ['/gallery', 'Gallery', 'gallery'], ['/fixtures', 'Fixtures', 'fixtures'], ['/scoreboard/', 'Scoreboard', 'scoreboard'], ['/scoreboard/why/', 'Why', 'why']];

// info is the page's one-sentence description (HTML allowed); it opens from a small "i" button and is its title too.
export function headerHtml(current, info = '') {
  const plain = info.replace(/<[^>]+>/g, '');
  const i = info ? `<details class="pg-info"><summary aria-label="About this page" title="${escAttr(plain)}"><span aria-hidden="true">i</span></summary><p>${info}</p></details>` : '';
  const tabs = TABS.map(([href, name, id]) => `<a href="${href}"${current === id ? ' aria-current="page"' : ''}>${name}</a>`).join('');
  return `<header class="top"><a class="brand" href="/">Dutchman / Progress</a><nav class="tabs" aria-label="Pages">${tabs}</nav><div class="hdr-r">${i}<div class="theme-switch" role="group" aria-label="Colour theme"><button type="button" data-theme-choice="auto" aria-pressed="true">Auto</button><button type="button" data-theme-choice="light" aria-pressed="false">Day</button><button type="button" data-theme-choice="dark" aria-pressed="false">Night</button></div></div></header>`;
}

// Uses each page's own tokens: --bg --panel --fg --muted --line --accent.
export const HEADER_CSS = `.top{position:sticky;top:0;z-index:6;display:flex;flex-wrap:wrap;align-items:center;gap:0 18px;background:var(--bg);border-bottom:1px solid var(--line);padding:4px 0;margin:0 0 10px;min-height:var(--navh,44px)}
.brand{font-weight:750;text-decoration:none;font-size:16px;white-space:nowrap}.brand,.tabs a{display:inline-flex;align-items:center;min-height:36px}.tabs{display:flex;gap:16px;flex-wrap:nowrap}.tabs a{font-size:15px;white-space:nowrap}.tabs a[aria-current]{font-weight:700;text-decoration:none;border-bottom:2px solid var(--accent)}
.hdr-r{position:relative;display:flex;align-items:center;gap:8px;margin-left:auto}
.theme-switch{display:inline-flex;border:1px solid var(--line);border-radius:99px;overflow:hidden;background:var(--panel)}.theme-switch button{font:inherit;font-size:12px;line-height:1;border:0;background:none;color:var(--fg);padding:0 11px;min-height:28px;cursor:pointer;touch-action:manipulation}.theme-switch button[aria-pressed="true"]{background:var(--accent);color:var(--bg);font-weight:700}.theme-switch button:focus-visible,.pg-info>summary:focus-visible{outline-offset:-2px}
.pg-info>summary{list-style:none;cursor:pointer;width:28px;height:28px;border:1px solid var(--line);border-radius:50%;display:inline-flex;align-items:center;justify-content:center;font:italic 700 14px Georgia,serif;color:var(--muted);background:var(--panel)}.pg-info>summary::-webkit-details-marker{display:none}.pg-info[open]>summary{color:var(--accent);border-color:var(--accent)}
.pg-info>p{position:absolute;right:0;top:100%;z-index:8;width:min(380px,calc(100vw - 24px));margin:6px 0 0;padding:10px 12px;background:var(--panel);border:1px solid var(--line);border-radius:8px;font-size:14px;line-height:1.4;color:var(--fg);box-shadow:0 6px 20px rgba(0,0,0,.25)}
.pg-title{position:absolute;width:1px;height:1px;margin:0;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap}
@media(max-width:720px){.top{position:static;column-gap:8px}.theme-switch button{padding:0 9px}.brand{order:1}.hdr-r{order:2}.tabs{order:3;flex:0 0 100%;gap:14px}.theme-switch button{min-height:32px}.pg-info>summary{width:30px;height:30px}}
@media(max-height:520px){.top{position:static}}`;

// Applies the saved choice (or none = follow the system) and wires the buttons and the info popover.
export const HEADER_JS = "(function(){var r=document.documentElement,k='sc-theme',bs=document.querySelectorAll('[data-theme-choice]');function a(c){if(c==='light'||c==='dark')r.dataset.theme=c;else delete r.dataset.theme;bs.forEach(function(b){b.setAttribute('aria-pressed',String(b.dataset.themeChoice===c))})}var s='auto';try{s=localStorage.getItem(k)||'auto'}catch(e){}a(s);bs.forEach(function(b){b.onclick=function(){try{localStorage.setItem(k,b.dataset.themeChoice)}catch(e){}a(b.dataset.themeChoice)}});var d=document.querySelectorAll('.pg-info');function c(e){d.forEach(function(x){if(!e||!x.contains(e.target))x.open=false})}document.addEventListener('click',c);document.addEventListener('keydown',function(e){if(e.key==='Escape')c()})})();";

// Colour tokens that follow the system unless the header's Day/Night switch set data-theme on <html>.
export const themeCss = (light, dark) => `:root{color-scheme:light dark;${light}}@media(prefers-color-scheme:dark){:root:not([data-theme="light"]){${dark}}}:root[data-theme="light"]{color-scheme:light;${light}}:root[data-theme="dark"]{color-scheme:dark;${dark}}`;
