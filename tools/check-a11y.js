// Fails when a <button> or link shows only an icon and has no aria-label, so screen readers would announce nothing useful.
// Run: node tools/check-a11y.js
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..'), problems = [];
for (const file of ['Index.html', 'Client.html']) {
  const html = fs.readFileSync(path.join(root, file), 'utf8');
  for (const m of html.matchAll(/<(button|a)\b([^>]*)>([\s\S]*?)<\/\1>/g)) {
    const [whole, tag, attrs, inner] = m;
    const text = inner.replace(/<[^>]*>/g, '').replace(/\$\{[^}]*\}/g, 'x').trim();
    if (!text && !/aria-label=/.test(attrs)) problems.push(`${file}:${html.slice(0, m.index).split('\n').length} <${tag}${attrs.slice(0, 80)}>`);
  }
}
if (problems.length) { console.error('Icon-only controls without aria-label:\n' + problems.join('\n')); process.exit(1); }
console.log('a11y labels OK');
