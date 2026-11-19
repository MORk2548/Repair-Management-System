// Apps Script HtmlService rewrites inline <script> text before serving it: it has dropped everything after a "/*"
// and the rest of a line after a "//" inside a string, and decoded "\u" escapes. Either broke the whole page.
// Run before pasting into Apps Script: node tools/check-inline-scripts.js
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const problems = [];
for (const file of fs.readdirSync(root).filter(f => f.endsWith('.html'))) {
  const html = fs.readFileSync(path.join(root, file), 'utf8');
  for (const m of html.matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g)) {
    const start = html.slice(0, m.index).split('\n').length;
    m[1].split('\n').forEach((line, i) => {
      const code = line.trim().startsWith('//') ? '' : line;
      const hit = ['/*', '*/', '//', '\\u'].find(t => code.includes(t));
      if (hit) problems.push(`${file}:${start + i} contains "${hit}": ${line.trim().slice(0, 100)}`);
    });
  }
}
if (problems.length) { console.error(problems.join('\n')); process.exit(1); }
console.log('inline scripts OK');
