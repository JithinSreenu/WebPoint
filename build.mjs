import fs from 'node:fs';
import path from 'node:path';

const root = process.cwd();
const srcDir = path.join(root, 'src');

const tpl = fs.readFileSync(path.join(srcDir, 'index.template.html'), 'utf8');
const css = fs.readFileSync(path.join(srcDir, 'styles.css'), 'utf8');

const jsOrder = [
  'state.js',
  'themes.js',
  'shapes.js',
  'charts.js',
  'pptx.js',
  'templates.js',
  'canvas.js',
  'ribbon.js',
  'slideshow.js',
  'app.js'
];

const jsBundle = jsOrder
  .map(f => `/* === ${f} === */\n` + fs.readFileSync(path.join(srcDir, f), 'utf8'))
  .join('\n\n')
  .replace(/<\/script>/gi, '<\\/script>');

const out = tpl
  .replace('/* __INLINE_CSS__ */', () => css)
  .replace('/* __INLINE_JS__ */', () => jsBundle);

const outPath = path.join(root, 'WebPoint.html');
fs.writeFileSync(outPath, out, 'utf8');
console.log(`Built ${outPath} (${(Buffer.byteLength(out, 'utf8') / 1024).toFixed(1)} KB)`);
