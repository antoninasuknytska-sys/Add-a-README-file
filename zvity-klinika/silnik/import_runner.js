// Import plików miesięcznych do skoroszytu (ta sama logika co skrypt Google: Import.gs + Kod.gs).
// node import_runner.js <skoroszyt.json> <pliki.json> <RRRR-MM> <wynik.json>
const fs = require('fs');
const { createRuntime } = require('./sheets_mock.js');
const [wbPath, filesPath, month, outPath] = process.argv.slice(2);
const { ctx, sheets, revive } = createRuntime(JSON.parse(fs.readFileSync(wbPath, 'utf8')));
const [y, m] = month.split('-').map(Number);
const monthDate = new Date(y, m - 1, 1);
const files = JSON.parse(fs.readFileSync(filesPath, 'utf8'));
const log = [];
files.forEach(f => {
  try {
    const sh = f.csv !== undefined
      ? [{ name: f.file, rows: ctx.parseCsvText(f.csv) }]
      : f.sheets.map(s => ({ name: s.name, rows: s.rows.map(r => r.map(revive)) }));
    log.push(ctx.importujArkusze_(f.file, sh, f.type || 'AUTO', monthDate));
  } catch (e) {
    const nieznany = /жодної таблиці|розпізнати тип|не знайдено обов/i.test(e.message);
    log.push((nieznany ? 'ℹ pominięto (ten raport nie jest używany): ' : '❌ ') + f.file + (nieznany ? '' : ': ' + e.message));
  }
});
try { log.push('Należności: ' + ctx.listaNaleznosci_() + ' pozycji'); } catch (e) { log.push('❌ Należności: ' + e.message); }
try { log.push('Koszty z Felgdent bez faktury: ' + ctx.sprawdzKosztyFelgdent_() + ' pozycji'); } catch (e) { log.push('❌ Koszty bez faktury: ' + e.message); }
const out = {};
Object.keys(sheets).forEach(n => { out[n] = sheets[n].data; });
fs.writeFileSync(outPath, JSON.stringify({ sheets: out, log }));
console.log(log.join('\n'));
