
import { readdirSync, readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { evaluateWorkbook } from './sheet.mjs';

const I = process.env.MAKEFUN_INPUT_DIR ?? '/input';
const O = process.env.MAKEFUN_OUTPUT_DIR ?? '/output';

for (const id of readdirSync(I).sort()) {
  if (id.startsWith('.')) continue;
  const workbookText = readFileSync(join(I, id, 'workbook.txt'), 'utf8');
  const results = evaluateWorkbook(workbookText);
  
  mkdirSync(join(O, id), { recursive: true });
  writeFileSync(join(O, id, 'values.txt'), results.map(([ref, val]) => `${ref}\t${val}\n`).join(''));
}
