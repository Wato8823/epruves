// OCR par lots de ocr/pages/*.png -> ocr/txt/*.txt (tesseract.js, local, français)
// Reprise possible : les fichiers .txt déjà présents et non vides sont sautés.
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import pkg from 'tesseract.js';
const { createScheduler, createWorker } = pkg;

const here = path.dirname(fileURLToPath(import.meta.url));
const pagesDir = path.join(here, 'pages');
const txtDir = path.join(here, 'txt');
const langPath = path.join(here, '..', 'tessdata');
fs.mkdirSync(txtDir, { recursive: true });

const files = fs.readdirSync(pagesDir).filter(f => f.endsWith('.png')).sort();
const todo = files.filter(f => {
  const t = path.join(txtDir, f.replace(/\.png$/, '.txt'));
  return !(fs.existsSync(t) && fs.statSync(t).size > 0);
});
console.log(`pages=${files.length} a_traiter=${todo.length} deja_fait=${files.length - todo.length}`);

const NB_WORKERS = 2;
const scheduler = createScheduler();
for (let i = 0; i < NB_WORKERS; i++) {
  const w = await createWorker('fra', 1, { langPath, gzip: true, cacheMethod: 'none' });
  scheduler.addWorker(w);
  console.log(`worker ${i} pret`);
}

const t0 = Date.now();
let done = 0;
await Promise.all(todo.map(async (f) => {
  const img = path.join(pagesDir, f);
  const out = path.join(txtDir, f.replace(/\.png$/, '.txt'));
  const { data } = await scheduler.addJob('recognize', img, { tessedit_pageseg_mode: '6', user_defined_dpi: '300' }, { text: true });
  fs.writeFileSync(out, data.text, 'utf8');
  done++;
  const el = ((Date.now() - t0) / 1000).toFixed(0);
  console.log(`[${done}/${todo.length}] ${f} (${data.text.length} car, ${el}s)`);
}));

await scheduler.terminate();
console.log('OCR_TERMINE');
