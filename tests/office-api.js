// Checks the add-in's PowerPoint calls against Microsoft's own list (@types/office-js), which the simulated
// PowerPoint can't do: a name that does not exist, a wrong kind of value, or a call that is still in preview.
// It follows calls from PowerPoint.run, ST.run, ST.withSelection and any parameter named context. A shape passed on
// under another name is only checked where load() names its properties. Runs with npm run lint.
const fs = require('fs');
const path = require('path');
const ts = require('typescript');

const ROOT = path.join(__dirname, '..');
const TYPES = `/// <reference types="office-js" />
  declare var JSZip: any;
  interface SlideTools { [k: string]: any;
    run(task: (context: PowerPoint.RequestContext) => any): Promise<any>;
    withSelection(props: string[], task: (context: PowerPoint.RequestContext, shapes: PowerPoint.Shape[]) => any, empty?: string): any; }
  interface Window { [k: string]: any; ST: SlideTools }`;

// files is { "js/name.js": text }. Gives the problems, and the PowerPoint names it could follow.
module.exports = function check(files) {
  const shim = path.join(ROOT, 'office-types.d.ts'), text = { [shim]: TYPES };
  Object.keys(files).forEach(f => { text[path.join(ROOT, f)] = files[f].replace(/(function\s*\w*\([^)]*?)\bcontext\b(?=[^)]*\))/g, '$1/** @type {PowerPoint.RequestContext} */ context'); });
  const options = { allowJs: true, checkJs: true, noEmit: true, strict: false, target: ts.ScriptTarget.ES2020, types: ['office-js'] };
  const host = ts.createCompilerHost(options), read = host.readFile, exists = host.fileExists;
  host.getCurrentDirectory = () => ROOT;
  host.fileExists = f => path.normalize(f) in text || exists(f);
  host.readFile = f => path.normalize(f) in text ? text[path.normalize(f)] : read(f);
  const program = ts.createProgram(Object.keys(text), options, host), checker = program.getTypeChecker();

  const office = s => !!s && (s.declarations || []).some(d => /@types[\\/]office-js/.test(d.getSourceFile().fileName));
  // Every property of every PowerPoint object, for a load() on something whose type is not known
  const known = new Set();
  checker.getExportsOfModule(checker.resolveName('PowerPoint', undefined, ts.SymbolFlags.Namespace, false)).filter(s => s.flags & ts.SymbolFlags.Class)
    .forEach(s => checker.getDeclaredTypeOfSymbol(s).getProperties().forEach(p => known.add(p.name)));

  const problems = [], seen = new Set();
  for (const file of Object.keys(files).map(f => path.join(ROOT, f))) {
    const src = program.getSourceFile(file);
    const say = (node, msg) => problems.push(path.relative(ROOT, file).replace(/\\/g, '/') + ':' + (src.getLineAndCharacterOfPosition(node.getStart()).line + 1) + '  ' + msg);
    const props = (node, list, type) => list.split(',').forEach(p => {
      let at = type;
      for (const part of p.trim().split('/')) {
        const has = at ? at.getProperty(part) : known.has(part);
        if (!has) { say(node, 'load asks for "' + p.trim() + '", which PowerPoint does not have'); return; }
        at = at && checker.getTypeOfSymbol(has);
        if (at && part === 'items') at = checker.getIndexTypeOfType(at, ts.IndexKind.Number);
      }
    });
    (function walk(node) {
      if (ts.isPropertyAccessExpression(node)) {
        const type = checker.getTypeAtLocation(node.expression), sym = checker.getSymbolAtLocation(node.name);
        if (office(type.symbol)) {
          const name = checker.typeToString(type).replace('typeof ', '') + '.' + node.name.text;
          if (!sym) say(node.name, name + ' does not exist');
          else if (office(sym)) {
            seen.add(name);
            if (/Api set: PowerPointApi BETA/.test(ts.getJSDocCommentsAndTags(sym.declarations[0]).map(d => d.getText()).join())) say(node.name, name + ' is still in preview');
          }
        }
      }
      if (ts.isCallExpression(node) && ts.isPropertyAccessExpression(node.expression)) {
        const on = checker.getTypeAtLocation(node.expression.expression), [first] = node.arguments;
        if (node.expression.name.text === 'load' && first && ts.isStringLiteral(first)) props(first, first.text, office(on.symbol) ? on : null);
        if (node.expression.name.text === 'withSelection' && first && ts.isArrayLiteralExpression(first)) first.elements.filter(ts.isStringLiteral).forEach(e => props(e, e.text, null));
      }
      ts.forEachChild(node, walk);
    })(src);
    // A value of the wrong kind given to PowerPoint
    for (const d of program.getSemanticDiagnostics(src).filter(d => [2322, 2345, 2554].includes(d.code))) {
      let node = ts.getTokenAtPosition(src, d.start);
      while (node && !ts.isCallExpression(node) && !ts.isBinaryExpression(node)) node = node.parent;
      const msg = ts.flattenDiagnosticMessageText(d.messageText, ' '), target = node && (ts.isCallExpression(node) ? node.expression : node.left);
      if (target && ts.isPropertyAccessExpression(target) && office(checker.getSymbolAtLocation(target.name)) && !/type '.* \| /.test(msg)) say(node, target.getText() + ': ' + msg); // a mixed list ("a | b") says nothing about one value
    }
  }
  return { problems, seen };
};

if (require.main === module) {
  const files = {};
  for (const d of ['js', 'js/tools']) for (const f of fs.readdirSync(path.join(ROOT, d))) if (f.endsWith('.js')) files[d + '/' + f] = fs.readFileSync(path.join(ROOT, d, f), 'utf8');
  const { problems, seen } = module.exports(files);
  console.log(problems.concat(seen.size + ' PowerPoint names followed, ' + problems.length + ' problems').join('\n'));
  process.exit(problems.length ? 1 : 0);
}
