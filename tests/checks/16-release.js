// Release checks: every file the panel loads carries the version in version.json, so
// PowerPoint fetches fresh copies after an update, and the changelog leads with it.
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..', '..');
const read = f => fs.readFileSync(path.join(ROOT, f), 'utf8');

module.exports = [
  {
    name: 'every loaded file carries the panel version',
    async run(t) {
      const version = JSON.parse(read('version.json')).panel;
      // The panel, and the assembly builder that opens in its own dialog
      const html = read('taskpane.html') + read('assembly.html');
      const local = [...html.matchAll(/(?:src|href)="((?:js|css)\/[^"]+)"/g)].map(m => m[1]);
      const wrong = local.filter(u => !u.endsWith('?v=' + version));
      t.eq(wrong, [], 'files without ?v=' + version);
      const loaded = local.map(u => u.split('?')[0]);
      const files = ['js', 'js/tools'].flatMap(d => fs.readdirSync(path.join(ROOT, d)).filter(f => f.endsWith('.js')).map(f => d + '/' + f));
      t.eq(files.filter(f => loaded.indexOf(f) < 0), [], 'scripts in js/ that neither page loads');
      const top = (read('CHANGELOG.md').match(/^## \[([^\]]+)\]/m) || [])[1];
      t.eq(top, version, 'newest changelog entry');
    }
  }
];
