// Lists text colours in Styles.html that fall below WCAG AA contrast (4.5:1) on white, and font sizes under the 11px floor.
// Run: node tools/check-contrast.js   (exit 1 when anything fails)
const fs = require('fs'), path = require('path');
const css = fs.readFileSync(path.join(__dirname, '..', 'Styles.html'), 'utf8');
const lum = hex => { const v = hex.replace('#', ''), full = v.length === 3 ? [...v].map(c => c + c).join('') : v.slice(0, 6); return [0, 2, 4].map(i => parseInt(full.slice(i, i + 2), 16) / 255).map(c => c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4).reduce((s, c, i) => s + c * [0.2126, 0.7152, 0.0722][i], 0); };
const ratio = hex => (1.05) / (lum(hex) + 0.05);
const vars = Object.fromEntries([...css.matchAll(/--([\w-]+):\s*(#[0-9a-fA-F]{3,6})\b/g)].map(m => [m[1], m[2]]));
// Not text on white: sidebar items sit on the dark navy panel; icons need only 3:1 as non-text graphics; the active
// calendar button and the login art are light-on-colour; the required asterisk is a marker beside a label.
const EXEMPT = [/(^|[\s>,])i(\b|$)/, /\.nav-|\.help-icon|\.side-|\.logout-button|\.close-sidebar/, /\.stat-icon|\.table-icon|\.required/, /fc-button-active/, /login-art|art-|eyebrow\.light/, /^\.input-icon$|eye-toggle/];
const problems = new Map();
for (const rule of css.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
  const selector = rule[1].trim().split('\n').pop().trim(), body = rule[2];
  if (/@media print/.test(selector) || EXEMPT.some(re => re.test(selector))) continue;
  const bg = body.match(/background(?:-color)?:\s*(#[0-9a-fA-F]{3,6})\b/);
  if (bg && lum(bg[1]) < 0.5) continue; // light-on-dark rules are not on white
  for (const m of body.matchAll(/(?:^|[;\s])color:\s*(#[0-9a-fA-F]{3,6}|var\(--([\w-]+)\))/g)) {
    const hex = m[2] ? vars[m[2]] : m[1];
    if (hex && ratio(hex) < 4.5) problems.set(`${selector} color ${m[1]}`, ratio(hex).toFixed(2));
  }
  for (const m of body.matchAll(/font-size:\s*(\d+(?:\.\d+)?)px/g)) if (Number(m[1]) < 11) problems.set(`${selector} font-size ${m[1]}px`, 'below 11px');
}
for (const [k, v] of problems) console.log(v.padEnd(10), k);
console.log(problems.size ? `${problems.size} findings` : 'contrast and size OK');
process.exit(problems.size ? 1 : 0);
