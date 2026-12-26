// OCR one image with tesseract.js (local core + local traineddata)
import pkg from 'tesseract.js';
const { createWorker } = pkg;

const img = process.argv[2];
const out = process.argv[3];
const langPath = '/home/user/epruves/tessdata';

const worker = await createWorker('fra', 1, {
  langPath,
  gzip: true,
  logger: (m) => {
    if (m.status === 'recognizing text') {
      process.stderr.write(`\r${m.status} ${Math.round(m.progress * 100)}%`);
    }
  },
});
const { data } = await worker.recognize(img, { tessedit_pageseg_mode: '6', user_defined_dpi: '300' });
await worker.terminate();
const fs = await import('fs');
fs.writeFileSync(out, data.text, 'utf8');
process.stderr.write(`\nOK chars=${data.text.length}\n`);
