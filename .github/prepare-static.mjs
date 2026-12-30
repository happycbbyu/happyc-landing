// Stage only public files. Never deploy the repository root or change GitHub Pages.
import { copyFileSync, existsSync, lstatSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';

const output = '.wrangler/happyc-static';
rmSync(output, { recursive: true, force: true });
mkdirSync(output, { recursive: true });

function stage(path) {
  const source = path;
  if (!lstatSync(source).isFile()) throw new Error('Expected regular file: ' + source);
  const dest = join(output, path);
  mkdirSync(dirname(dest), { recursive: true });
  copyFileSync(source, dest);
}

// Preserve the existing fallback icon when the optional quiz thumbnail is absent.
const html = readFileSync('index.html', 'utf8');
const thumb = 'images/99_test.png';
const files = new Set(Array.from(html.matchAll(/<img\b[^>]*?\bsrc=["'](images\/[^"']+)["']/gi), m => m[1]));
for (const file of files) {
  if (!/^images\/[a-zA-Z0-9_ .가-힣-]+\.(png|jpe?g|webp|gif|avif)$/i.test(file)) {
    throw new Error('Check image path: ' + file);
  }
  if (file !== thumb || existsSync(thumb)) stage(file);
}
if (!existsSync(thumb)) {
  const fallback = html.replace(/<img\b[^>]*?src="images\/99_test\.png"[^>]*>/i, '');
  writeFileSync(join(output, 'index.html'), fallback);
} else {
  stage('index.html');
}
stage('calculator/index.html');

// Snapshot of happycbbyu/happyc-tax @ 37eebfae49b88f7c3383db79c4ffab8922b67d6f.
// Refresh the calculator and both linked PDFs together when publishing a revision.
stage('baby-tax/index.html');
stage('baby-tax/files/happyc-2026-checklist.pdf');
stage('baby-tax/files/happyc-2026-note.pdf');

writeFileSync(join(output, '_headers'), `/*
  X-Content-Type-Options: nosniff
  Referrer-Policy: no-referrer
`);
