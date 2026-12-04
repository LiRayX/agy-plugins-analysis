import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const distDir = path.join(__dirname, 'dist');
fs.mkdirSync(distDir, { recursive: true });

const result = await esbuild.build({
  entryPoints: [path.join(__dirname, 'src', 'app.js')],
  bundle: true,
  format: 'iife',
  minify: true,
  write: false,
  target: ['es2022'],
});

const js = result.outputFiles[0].text.replace(/<\/script>/gi, '<\\/script>');
const tpl = fs.readFileSync(path.join(__dirname, 'src', 'template.html'), 'utf-8');
const html = tpl.replace('<!--__BUNDLE_SCRIPT__-->', () => `<script>${js}</script>`);
const outPath = path.join(distDir, 'app.html');
fs.writeFileSync(outPath, html, 'utf-8');
console.log(`Built ${outPath} (${(Buffer.byteLength(html, 'utf-8') / 1024).toFixed(1)} KB)`);
