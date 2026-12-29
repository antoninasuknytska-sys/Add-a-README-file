// Перевірка Kod.gs на імітації Google Таблиць (без Google).
// Підготовка: python3 tests/export_wb.py Zvity_kliniki.xlsx /tmp/wb.json ; node tests/test_kod_mock.js /tmp/wb.json
const fs = require('fs'), path = require('path'), assert = require('assert');
const { createRuntime } = require('../silnik/sheets_mock.js');
const { ctx, sheets, revive } = createRuntime(JSON.parse(fs.readFileSync(process.argv[2], 'utf8')));
function blob(file) {
  const buf = fs.readFileSync(path.join(__dirname, 'samples', file));
  return { getName: () => file, getContentType: () => 'text/csv', getDataAsString: cs => new TextDecoder(cs === 'windows-1250' ? 'windows-1250' : 'utf-8').decode(buf) };
}
const V = sheets['Візити'].data, B = sheets['Банк'].data, F = sheets['Фактури'].data;
const lastRow = d => { let l = 0; d.forEach((r, i) => { if (i && r[0] !== '' && r[0] !== undefined) l = i; }); return l; };
let n = 0; const ok = (c, m) => { assert(c, m); n++; };

const v0 = lastRow(V), b0 = lastRow(B), f0 = lastRow(F);
console.log(ctx.importujBlob(blob('booksy_rezerwacje.csv'), 'AUTO', null));
console.log(ctx.importujBlob(blob('felgdent_wizyty.csv'), 'AUTO', null));
ok(lastRow(V) === v0 + 3, 'visits added ' + (lastRow(V) - v0));
const anna = V[v0 + 1];
ok(anna[2] === 'Kowalska Anna' && anna[6] === 'Endodoncja' && anna[8] === 1650 && anna[12] === 'Виконано' && anna[13] === 1.5, 'anna row ' + JSON.stringify(anna.slice(0, 14)));
ok(anna[3] === 'Так' && anna[4] === 'Booksy', 'anna new+source from Booksy: ' + anna[3] + '/' + anna[4]);
ok(V[v0 + 2][12] === 'Неявка', 'noshow');
ok(sheets['Послуги'].data.some(r => r[0] === 'Higienizacja'), 'new service added to Послуги');
ok(sheets['Довідники'].data.some(r => r[0] === 'Lekarz 9') === false, 'skipped planned visit doctor not added');
// повторний імпорт — без дублів
console.log(ctx.importujBlob(blob('felgdent_wizyty.csv'), 'AUTO', null));
ok(lastRow(V) === v0 + 3, 'no duplicates on re-import');

console.log(ctx.importujBlob(blob('mbank_wyciag.csv'), 'AUTO', null));
ok(lastRow(B) === b0 + 7, 'bank added ' + (lastRow(B) - b0));
const newB = B.slice(b0 + 1, b0 + 8);
ok(newB.find(r => String(r[4]).includes('GOOGLE'))[5] === 'Google Ads', 'bank autocat');
console.log(ctx.importujBlob(blob('ksef_faktury.csv'), 'AUTO', null));
ok(lastRow(F) === f0 + 2, 'invoices added');
const hs = F.slice(f0 + 1).find(r => r[0] === '2026/10/118');
ok(hs && hs[7] instanceof Date && hs[6] === 'Materiały i narzędzia (zakupy)', 'invoice paid via bank + category: ' + JSON.stringify(hs));
console.log(ctx.importujBlob(blob('google_ads_kampanie.csv'), 'AUTO', null));
ok(sheets['Google Ads'].data.filter(r => r[2] === 'Implanty').length >= 3, 'ads rows');
ok(sheets['Журнал імпорту'].data.length >= 7, 'journal rows');

// Felgdent з реальними статусами: «Brak informacji» → без джерела, напрям з префікса лікаря
const v1 = lastRow(V);
console.log(ctx.importujBlob(blob('felgdent_wizyty_pl.csv'), 'VISITS', null));
const endo = V.slice(v1 + 1).find(r => r[2] === 'Testowa Maria'), hig = V.slice(v1 + 1).find(r => r[2] === 'Próbna Ewa');
ok(endo[6] === 'Endodoncja' && endo[4] === 'ZnanyLekarz' && endo[12] === 'Виконано', 'endo row ' + JSON.stringify(endo.slice(0, 14)));
ok(hig[4] === '' && hig[6] === 'Profilaktyka' && hig[12] === 'Неявка', 'brak informacji -> empty source');
ok(lastRow(V) === v1 + 3, 'przesunieta/niepotwierdzona skipped');

// Звіти Felgdent (знеособлені копії реальних форматів), у т.ч. файл з кількома аркушами
const rep = JSON.parse(fs.readFileSync(path.join(__dirname, 'samples', 'felgdent_raporty.json'), 'utf8'));
const order = ['Srednia', 'Raport_pozyskania', 'Koszty_i_wplaty', 'Status_wizyt', 'Raport_przesuniec'];
const Ex = sheets['Витрати'].data, e0 = lastRow(Ex), v2 = lastRow(V);
order.forEach(pref => {
  const f = rep.find(x => x.file.startsWith(pref));
  const shs = f.sheets.map(sh => ({ name: sh.name, rows: sh.rows.map(r => r.map(revive)) }));
  console.log(ctx.importujArkusze_(f.file, shs, 'AUTO', new Date(2026, 9, 1)));
});
const docsNow = sheets['Довідники'].data.slice(3, 20).map(r => r[0]);
ok(docsNow.includes('Lekarz Testowy') && docsNow.includes('Nowy Lekarz'), 'FDUR adds doctors ' + docsNow);
ok(sheets['Довідники'].data[3 + docsNow.indexOf('Lekarz Testowy')][3] === 1.25, 'FDUR hours');
const W = sheets['Wpłaty Felgdent'].data;
ok(lastRow(V) === v2 && W.filter(r => r[2] === 'Anna Próbna' && r[5] === 2000).length === 1, 'wplaty -> Wpłaty Felgdent (not visits)');
ok(lastRow(Ex) === e0 + 1 && Ex[e0 + 1][2] === 'Koszty z Felgdent (kontrola)' && Ex[e0 + 1][7] === 'Lekarz Testowy' && Ex[e0 + 1][5] === 300, 'koszty -> Витрати ' + JSON.stringify(Ex[e0 + 1]));
const FS = sheets['Felgdent статуси'].data;
ok(FS.filter(r => r[2] === 'Неявка' && r[3] === 12).length === 1 && FS[1][0] instanceof Date, 'status wizyt stored');
const Z = sheets['Записи Felgdent'].data;
ok(Z.filter(r => r[3] === 'Перенесено').length === 1 && Z.filter(r => r[3] === 'Неявка').length === 1, 'zapisy stored');
// повторний імпорт — без дублів
const f2 = rep.find(x => x.file.startsWith('Koszty'));
ctx.importujArkusze_(f2.file, f2.sheets.map(sh => ({ name: sh.name, rows: sh.rows.map(r => r.map(revive)) })), 'WPLATY', null);
ok(lastRow(V) === v2 && lastRow(Ex) === e0 + 1 && W.filter(r => r[2] === 'Anna Próbna').length === 1, 'no duplicates (forced WPLATY imports both sheets)');
// Status wizyt oraz wpłat → Візити
const fwf = rep.find(x => x.file.startsWith('Status_wizyt_oraz'));
console.log(ctx.importujArkusze_(fwf.file, fwf.sheets.map(sh => ({ name: sh.name, rows: sh.rows.map(r => r.map(revive)) })), 'AUTO', null));
const fv = V.slice(v2 + 1, v2 + 6);
ok(lastRow(V) === v2 + 5, 'fwizyty -> 5 visit rows');
ok(fv[0][6] === 'Endodoncja' && fv[0][13] === 1.25 && fv[0][18] === 1900 && fv[0][19] === '' && fv[1][19] === 'dodatkowa' && fv[1][13] === 0, 'fwizyty row data ' + JSON.stringify(fv[1]));
ok(fv[3][3] === 'Так' && fv[3][6] === 'Profilaktyka' && fv[3][4] === 'Znajomy' && fv[4][12] === 'Скасовано' && fv[4][6] === 'Chirurgia', 'fwizyty new patient / direction from type');
// Реєстр фактур (аркуш «102026»): лікар за назвою з «Довідників», лабораторія за правилом
const Dd = sheets['Довідники'].data; Dd[3 + docsNow.indexOf('Lekarz Testowy')][1] = 'KRZYSZTOF';
const F0 = lastRow(F), rf = rep.find(x => x.file.startsWith('Rejestr'));
console.log(ctx.importujArkusze_(rf.file, rf.sheets.map(sh => ({ name: sh.name, rows: sh.rows.map(r => r.map(revive)) })), 'AUTO', null));
const nf = F.slice(F0 + 1, F0 + 6);
ok(lastRow(F) === F0 + 5, 'register -> 5 invoices');
ok(nf.find(r => r[2] === 'KRZYSZTOF')[6] === 'Wynagrodzenie lekarza / higienistki (faktura)', 'doctor invoice category');
ok(nf.find(r => r[2] === 'ANDREZJ TECHNIK')[6] === 'Laboratorium – płatność (звірка)' && nf.find(r => r[2] === 'POLENERGIA')[6] === 'Faktura na firmę – płacił szef prywatnie', 'register categories');
ok(nf.find(r => r[2] === 'ZUS')[1] instanceof Date && nf.find(r => r[2] === 'ZUS')[4] === 3994.14 && nf.find(r => r[2] === 'WYNAJEM TEST')[7] instanceof Date, 'register dates / paid');
console.log(ctx.importujArkusze_(rf.file, rf.sheets.map(sh => ({ name: sh.name, rows: sh.rows.map(r => r.map(revive)) })), 'AUTO', null));
ok(lastRow(F) === F0 + 5, 'register re-import without duplicates');

console.log('OK — ' + n + ' перевірок Kod.gs на імітації пройдено');
