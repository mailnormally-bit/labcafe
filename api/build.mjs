// node build.mjs <path to Code.gs> → dist/worker.js
import fs from 'fs';
const gas = process.argv[2] || '../labcafe/apps-script/Code.gs';
const outFile = process.argv[3] || 'dist/worker.js';
let code = fs.readFileSync(gas, 'utf8');
for (const f of ['ensureHeaders_', 'out_', 'folder_', 'houseFolder_', 'slipFolder_']) {
  const re = new RegExp('\\bfunction ' + f + '\\(');
  if (!re.test(code)) throw new Error('missing ' + f);
  code = code.replace(re, 'function ' + f + 'orig_(');
}
fs.mkdirSync(outFile.replace(/\/[^/]+$/, ''), { recursive: true });
fs.writeFileSync(outFile,
  fs.readFileSync('src/shim.js', 'utf8') + '\n// ===== Code.gs =====\n' + code + '\n' + fs.readFileSync('src/handler.js', 'utf8'));
console.log('built', outFile, fs.statSync(outFile).size, 'bytes');
