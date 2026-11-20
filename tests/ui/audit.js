// Loaded into the preview page. window.runAudit() visits every page and key modal at the current viewport and reports
// anything that sticks out horizontally, is clipped, or overlaps. Scrollable containers (tables) are allowed to scroll.
window.runAudit = async function () {
  const wait = ms => new Promise(r => setTimeout(r, ms));
  const vw = document.documentElement.clientWidth, findings = [];
  if (!document.getElementById('auditNoMotion')) document.head.insertAdjacentHTML('beforeend', '<style id="auditNoMotion">*,*::before,*::after{transition:none!important;animation:none!important}</style>');
  const scroller = el => { for (let p = el.parentElement; p && p !== document.body; p = p.parentElement) { const ox = getComputedStyle(p).overflowX; if (ox === 'auto' || ox === 'scroll' || ox === 'hidden' || ox === 'clip') return p; } return null; };
  const name = el => el.tagName.toLowerCase() + (el.id ? '#' + el.id : '') + (el.className && typeof el.className === 'string' ? '.' + el.className.trim().split(/\s+/).slice(0, 2).join('.') : '');
  const visible = el => { const s = getComputedStyle(el); if (s.display === 'none' || s.visibility === 'hidden') return false; const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
  const check = (label, root) => {
    const vw = document.documentElement.clientWidth;
    if (document.documentElement.scrollWidth > vw + 1) findings.push(`${label}: page scrolls sideways by ${document.documentElement.scrollWidth - vw}px`);
    const seen = new Set();
    root.querySelectorAll('*').forEach(el => {
      if (!visible(el) || el.closest('svg') || el.closest('.sidebar:not(.open)') || el.closest('.swal2-container')) return;
      const r = el.getBoundingClientRect(), sc = scroller(el);
      if (r.left < -5000) return;
      const bound = sc ? sc.getBoundingClientRect() : { left: 0, right: vw };
      if (!sc && (r.right > vw + 1 || r.left < -1)) { const k = name(el); if (!seen.has(k)) { seen.add(k); findings.push(`${label}: ${k} outside viewport (${Math.round(r.left)}..${Math.round(r.right)} of ${vw})`); } }
      if (sc && getComputedStyle(sc).overflowX === 'hidden' && r.right > bound.right + 2 && el.children.length === 0 && el.textContent.trim()) { const k = 'clip ' + name(el); if (!seen.has(k)) { seen.add(k); findings.push(`${label}: ${name(el)} text cut by ${name(sc)}`); } }
      if (el.children.length === 0 && el.textContent.trim() && ['hidden', 'clip'].includes(getComputedStyle(el).overflowX) && el.scrollWidth > el.clientWidth + 2 && getComputedStyle(el).textOverflow !== 'ellipsis') { const k = 'tx ' + name(el); if (!seen.has(k)) { seen.add(k); findings.push(`${label}: ${name(el)} text overflows its box`); } }
    });
  };
  const go = async (page, settle = 350) => { state.page = page; renderPage(); await wait(settle); };
  const pages = state.user.role === 'User' ? ['dashboard', 'new', 'myrepairs', 'profile'] : ['dashboard', 'repairs', ...(['Admin', 'Officer'].includes(state.user.role) ? ['new'] : []), 'calendar', 'assets', 'pm', 'users', 'categories', 'branches', 'reports', 'profile'];
  for (const page of pages) {
    await go(page, page === 'calendar' ? 2500 : 400);
    check(page, document.getElementById('appShell'));
    if (page === 'reports') for (const t of ['pm', 'assets']) { document.querySelector(`[data-report-tab=${t}]`).click(); await wait(300); check('reports/' + t, document.getElementById('appShell')); }
    if (page === 'pm') { document.querySelector('[data-pm-tab=types]').click(); await wait(200); check('pm/types', document.getElementById('appShell')); state.pmTab = 'plans'; }
  }
  if (state.user.role !== 'User') {
    const shown = [], real = window.errorAlert; window.errorAlert = e => shown.push(String(e && e.message || e)); window.stubLatency = 400;
    await go('calendar', 100); await go('dashboard', 800);
    window.errorAlert = real; window.stubLatency = 0; shown.forEach(m => findings.push('calendar left before its data arrived: ' + m));
  }
  const reachable = async label => { const sb = document.getElementById('sidebar'), out = document.querySelector('.logout-button'); sb.scrollTop = sb.scrollHeight; await wait(50); if (out.getBoundingClientRect().bottom > innerHeight + 1) findings.push(label + ': logout button below the screen and the menu cannot scroll to it'); sb.scrollTop = 0; };
  if (innerWidth > 950) await reachable('sidebar');
  const modals = state.user.role === 'User' ? [['repair detail', () => { viewRepair('r1'); }], ['reopen form', async () => { const r = state.data.repairs.find(x => x.canRespond); if (!r) { findings.push('stub has no job awaiting confirmation'); return; } viewRepair(r.repairId); await wait(100); document.querySelector('[data-action="completion-reopen"]').click(); }]] : [
    ['repair detail', () => viewRepair('r1')], ['asset modal', async () => { state.page = 'assets'; renderPage(); await wait(300); assetModal(state.assets[0]); await wait(300); }],
    ['plan modal', async () => { state.page = 'pm'; renderPage(); await wait(300); planModal(state.pm.plans[0]); await wait(300); }], ['user modal', () => userModal(state.data.users[2])],
    ['pm record', async () => { state.page = 'calendar'; renderPage(); await wait(2500); pmOccurrenceModal(state.calData.pm[0]); await wait(200); const f = document.querySelector('#inspectForm'); if (f) { f.elements.r1.click(); await wait(50); } }],
    ['pm done', async () => { pmOccurrenceModal(state.calData.pm.find(o => o.status === 'done')); }]];
  for (const [label, open] of modals) { closeModal(); await wait(100); await open(); await wait(400); check('modal ' + label, document.getElementById('modalRoot')); }
  closeModal();
  if (innerWidth <= 950) { document.querySelector('[data-action="sidebar-toggle"]')?.click(); await wait(400); check('drawer open', document.getElementById('sidebar')); await reachable('drawer open'); document.querySelector('[data-action="sidebar-close"]')?.click(); await wait(300); }
  return { vw, findings };
};
