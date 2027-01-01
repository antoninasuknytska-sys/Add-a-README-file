/**
 * МЕНЮ, ЗАВАНТАЖЕННЯ ФАЙЛІВ І ЗАПИС У ТАБЛИЦЮ.
 * Логіка розбору файлів — у Import.gs, розсилка звіту — у Raport.gs.
 */

var FOLDER_IMPORT = 'Звіти клініки – Імпорт';
var FOLDER_DONE = 'Оброблено';

var UKLAD = {
  VISITS:   { sheet: 'Візити', last: 6001, keyCol: 18,
              cols: { date: 1, patient: 3, isNew: 4, source: 5, doctor: 6, direction: 7, service: 8, amount: 9, lab: 10, prep: 11, payment: 12, status: 13, duration: 14, paid: 19, pos: 20 } },
  BANK:     { sheet: 'Банк', last: 3001, keyCol: 11,
              cols: { date: 1, amount: 3, counterparty: 4, description: 5, autoCat: 6, manualCat: 7, account: 10, balance: 12 } },
  INVOICES: { sheet: 'Фактури', last: 3001, keyCol: 11,
              cols: { number: 1, date: 2, seller: 3, nip: 4, gross: 5, due: 6, category: 7, paidDate: 8, notes: 14 } },
  WPLATY:   { sheet: 'Wpłaty Felgdent', last: 3001, keyCol: 8, cols: { date: 1, patient: 3, service: 4, payment: 5, amount: 6, addedBy: 7 } },
  PATIENTS: { sheet: 'Пацієнти', last: 3001, keyCol: 4, cols: { patient: 1, regDate: 2, source: 3 } },
  ONLINE:   { sheet: 'Онлайн-записи', last: 3001, keyCol: 8,
              cols: { date: 1, platform: 3, patient: 4, doctor: 5, service: 6, status: 7 } },
  ADS:      { sheet: 'Google Ads', last: 3001, keyCol: 8,
              cols: { date: 1, campaign: 3, impressions: 4, clicks: 5, cost: 6, conversions: 7 } },
  EXPENSES: { sheet: 'Витрати', last: 3001, keyCol: 9, cols: { date: 1, category: 3, description: 5, amount: 6, payment: 7, doctor: 8 } },
  FSTATUS:  { sheet: 'Felgdent статуси', last: 500, keyCol: 5, cols: { month: 1, raw: 2, status: 3, count: 4 } },
  ZAPISY:   { sheet: 'Записи Felgdent', last: 5001, keyCol: 8, cols: { date: 1, patient: 3, status: 4, raw: 5, moved: 6, changedBy: 7 } },
  STAFF:    { sheet: 'Персонал', last: 500, keyCol: 6, cols: { date: 1, name: 3, role: 4, hours: 5, rate: 6 } }
};

// ------------------------------------------------------------------ меню
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🦷 Звіти клініки / Raporty kliniki')
    .addItem('Завантажити файли… / Wczytaj pliki…', 'pokazDialog')
    .addItem('Імпорт з папки Google Drive / Import z folderu Drive', 'importZFolderuMenu')
    .addItem('Оновити фактури з реєстру / Odśwież faktury z rejestru', 'importujRejestrFakturMenu')
    .addSeparator()
    .addItem('Перерахувати категорії банку / Przelicz kategorie banku', 'przeliczKategorieMenu')
    .addItem('Звірити фактури з банком / Uzgodnij faktury z bankiem', 'zestawFakturyMenu')
    .addItem('Оновити джерела пацієнтів / Uzupełnij źródła pacjentów', 'uzupelnijZrodlaMenu')
    .addSeparator()
    .addItem('Надіслати звіт зараз / Wyślij raport teraz', 'wyslijRaport')
    .addItem('Увімкнути автоматику / Włącz automatyzację', 'ustawHarmonogram')
    .addItem('Захистити автоматичні клітинки / Chroń komórki automatyczne', 'zabezpieczMenu')
    .addSeparator()
    .addItem('Очистити демо-дані / Usuń dane demo', 'wyczyscDemo')
    .addToUi();
}

function pokazDialog() {
  var html = HtmlService.createHtmlOutputFromFile('Dialog').setWidth(560).setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'Завантаження файлів / Wczytywanie plików');
}

function alert_(msg) { try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); } }

// ------------------------------------------------------------------ імпорт
/** Викликається з вікна завантаження: {name, mime, b64, type, month: 'yyyy-mm'} */
function importujPlik(p) {
  var blob = Utilities.newBlob(Utilities.base64Decode(p.b64), p.mime || 'application/octet-stream', p.name);
  return importujBlob(blob, p.type, p.month ? parseDate(p.month) : null);
}

function importujBlob(blob, forcedType, month) {
  var name = blob.getName();
  var lock = LockService.getDocumentLock();
  lock.waitLock(60000);
  try {
    return importujArkusze_(name, czytajArkusze(blob), forcedType, month);
  } catch (e) {
    dziennik_(name, '—', 0, 0, 0, 'ПОМИЛКА: ' + e.message);
    throw new Error(name + ': ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** Імпорт усіх розпізнаних аркушів файлу (у Felgdent «Koszty i wpłaty» — це аркуші «Wpłaty» і «Koszty»). */
function importujArkusze_(name, sheets, forcedType, month) {
  var cfg = wczytajKonfig();
  var out = [], multi = sheets.length > 1;
  sheets.forEach(function (sh) {
    var rows = sh.rows, type, hdr;
    var label = multi ? name + ' [' + sh.name + ']' : name;
    if (forcedType && forcedType !== 'AUTO') {
      // «Koszty i wpłaty» з Felgdent: аркуш оплат + аркуш витрат
      var tryTypes = forcedType === 'WPLATY' ? ['WPLATY', 'FKOSZTY'] : [forcedType];
      for (var k = 0; k < tryTypes.length && !hdr; k++) { type = tryTypes[k]; hdr = findHeader(rows, cfg.fields[type]); }
      if (tryTypes.length > 1 && !hdr) type = forcedType;
      if (!hdr) {
        if (multi) return;
        throw new Error('У файлі не знайдено обов\'язкових колонок для типу «' + TYPY[type] + '». Очікувані назви: ' +
          cfg.fields[type].filter(function (f) { return f.required !== 'ні'; }).map(function (f) { return f.aliases.slice(0, 3).join(' / '); }).join('; '));
      }
    } else {
      var det = detectType(rows, cfg.fields, cfg.hints, (multi ? sh.name + ' | ' : '') + name);
      if (det.error) { if (multi) return; throw new Error(det.error); }
      type = det.type; hdr = det.header;
    }
    var sm = String(sh.name).match(/^(\d{1,2})[ ._\-]?(20\d{2})$/);   // аркуш «102026» = жовтень 2026
    var sheetMonth = sm ? new Date(+sm[2], +sm[1] - 1, 1) : null;
    var res = mapRecords(type, rows, hdr, { statusRules: cfg.statuses, month: sheetMonth || month || null });
    var st = zapisz_(type, res.records, cfg);
    if (type === 'BANK') { przeliczKategorie_(cfg); zestawFaktury_(); }
    if (type === 'INVOICES') { kategorieFaktur_(cfg); zestawFaktury_(); sprawdzKosztyFelgdent_(); }
    if (type === 'FKOSZTY') sprawdzKosztyFelgdent_();
    if (['ZL', 'BOOKSY', 'PATIENTS', 'FSOURCES'].indexOf(type) >= 0) uzupelnijZrodla_();
    var warn = res.warnings.concat(st.warnings || []);
    dziennik_(label, TYPY[type], st.added, st.updated, res.skipped, warn.join(' | '));
    out.push('✅ ' + label + ' → ' + TYPY[type] + ': додано ' + st.added + ', оновлено ' + st.updated + ', пропущено ' + res.skipped +
      (warn.length ? '\n⚠ ' + warn.join('\n⚠ ') : ''));
  });
  if (!out.length) throw new Error('У файлі не знайдено жодної таблиці, яку можна імпортувати.');
  return out.join('\n');
}

/** Файл → [{name, rows}]. CSV/TXT читаємо напряму (UTF-8 або Windows-1250), XLSX/XLS/ODS конвертуємо через Drive (усі аркуші). */
function czytajArkusze(blob) {
  var name = (blob.getName() || '').toLowerCase();
  var mime = blob.getContentType() || '';
  if (/\.pdf$/.test(name) || mime === 'application/pdf') throw new Error('PDF не підтримується. Вивантажте з банку / програми файл CSV або XLSX.');
  if (/\.(csv|txt)$/.test(name) || /text\//.test(mime)) {
    var t = blob.getDataAsString('UTF-8');
    if (t.indexOf('\uFFFD') >= 0) t = blob.getDataAsString('windows-1250');
    return [{ name: blob.getName(), rows: parseCsvText(t) }];
  }
  if (/\.(xlsx|xls|ods)$/.test(name) || /spreadsheet|excel/.test(mime)) {
    var f = Drive.Files.create({ name: 'tmp_import_' + name, mimeType: MimeType.GOOGLE_SHEETS }, blob);
    try {
      return SpreadsheetApp.openById(f.id).getSheets().map(function (sh) {
        return { name: sh.getName(), rows: sh.getDataRange().getValues().map(function (r) { return r.map(function (c) { return typeof c === 'string' ? c.trim() : c; }); }) };
      });
    } finally {
      DriveApp.getFileById(f.id).setTrashed(true);
    }
  }
  throw new Error('Невідомий формат файлу. Підтримуються CSV, TXT, XLSX, XLS, ODS.');
}

/** Налаштування з аркушів «Імпорт-налаштування» та «Правила банку». */
function wczytajKonfig() {
  var ss = SpreadsheetApp.getActive();
  var ic = ss.getSheetByName('Імпорт-налаштування');
  var fields = {};
  ic.getRange('A4:D200').getValues().forEach(function (r) {
    if (!r[0] || !r[1]) return;
    var t = String(r[0]).trim();
    (fields[t] = fields[t] || []).push({ name: String(r[1]).trim(), required: norm(r[2]) === 'так' ? 'так' : (norm(r[2]) === 'один із' ? 'один із' : 'ні'),
      aliases: String(r[3]).split(';').map(norm).filter(String) });
  });
  var statuses = ic.getRange('G4:H40').getValues().filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    return { fragments: String(r[0]).split(';').map(norm).filter(String), status: String(r[1]).trim() };
  });
  var hints = ic.getRange('J4:K30').getValues().filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    return { type: String(r[0]).trim(), fragments: String(r[1]).split(';').map(norm).filter(String) };
  });
  var rules = ss.getSheetByName('Правила банку').getRange('A4:C400').getValues().filter(function (r) { return r[0] && r[2]; }).map(function (r) {
    return { kw: norm(r[0]), dir: dirFromText(r[1]), category: String(r[2]).trim() };
  });
  return { fields: fields, statuses: statuses, hints: hints, rules: rules };
}

// ------------------------------------------------------------------ робота з аркушами
function Tabela_(kind) {
  var u = UKLAD[kind];
  var sh = SpreadsheetApp.getActive().getSheetByName(u.sheet);
  var n = u.last - 1;
  var width = Math.max.apply(null, [u.keyCol].concat(Object.keys(u.cols).map(function (f) { return u.cols[f]; })));
  var data = sh.getRange(2, 1, n, width).getValues();
  var keys = {}, next = 0;
  for (var i = 0; i < n; i++) {
    var k = data[i][u.keyCol - 1];
    if (k) keys[k] = i;
    if (data[i][0] !== '' && data[i][0] !== null) next = i + 1;
  }
  var dirty = {};
  return {
    data: data, u: u, keys: keys,
    get: function (i, f) { return data[i][u.cols[f] - 1]; },
    set: function (i, f, v) { data[i][u.cols[f] - 1] = (v === null || v === undefined) ? '' : v; dirty[u.cols[f]] = true; },
    rows: function () { return next; },
    upsert: function (key, rec, fieldsNew, fieldsUpdate) {
      var i = keys[key], isNew = i === undefined;
      if (isNew) {
        if (next >= n) throw new Error('Аркуш «' + u.sheet + '» заповнений. Зробіть копію файлу на новий рік або додайте рядки з формулами.');
        i = next++; keys[key] = i;
        data[i][u.keyCol - 1] = key; dirty[u.keyCol] = true;
      }
      (isNew ? fieldsNew : fieldsUpdate).forEach(function (f) {
        if (rec[f] === undefined || (!isNew && (rec[f] === null || rec[f] === ''))) return;
        data[i][u.cols[f] - 1] = rec[f] === null ? '' : rec[f]; dirty[u.cols[f]] = true;
      });
      return { index: i, isNew: isNew };
    },
    save: function () {
      var len = Math.max(next, 1);
      Object.keys(dirty).forEach(function (c) {
        c = +c;
        sh.getRange(2, c, len, 1).setValues(data.slice(0, len).map(function (r) { return [r[c - 1]]; }));
      });
    }
  };
}

function zapisz_(type, recs, cfg) {
  var added = 0, updated = 0, warnings = [];
  function count(r) { if (r.isNew) added++; else updated++; }

  if (type === 'BANK') {
    var t = Tabela_('BANK');
    recs.forEach(function (r) {
      r.autoCat = categorize(r.counterparty, r.description, r.amount, cfg.rules);
      count(t.upsert(r.key, r, ['date', 'amount', 'counterparty', 'description', 'autoCat', 'account', 'balance'], ['balance']));
    });
    t.save();

  } else if (type === 'INVOICES') {
    var f = Tabela_('INVOICES');
    var aliasy = SpreadsheetApp.getActive().getSheetByName('Довідники').getRange('B4:B20').getValues()
      .map(function (r) { return norm(r[0]); }).filter(String);
    recs.forEach(function (r) {
      if (!r.category && aliasy.indexOf(norm(r.seller)) >= 0) r.category = 'Wynagrodzenie lekarza / higienistki (faktura)';
      // «SZEF» у способі оплати: фактура на фірму, але заплатив власник приватно → без впливу на звіт
      if (!r.category && /(^|[^a-z])(szef|sz)([^a-z]|$)/.test(norm(r.notes))) r.category = 'Faktura na firmę – płacił szef prywatnie';
      if (!r.category) r.category = categorize(r.seller, r.notes, -1, cfg.rules);
      count(f.upsert(r.key, r, ['number', 'date', 'seller', 'nip', 'gross', 'due', 'category', 'paidDate', 'notes'], ['gross', 'due', 'paidDate', 'notes']));
    });
    f.save();

  } else if (type === 'PATIENTS') {
    var p = Tabela_('PATIENTS');
    recs.forEach(function (r) { count(p.upsert(r.key, r, ['patient', 'regDate', 'source'], ['regDate', 'source'])); });
    p.save();

  } else if (type === 'ZL' || type === 'BOOKSY') {
    var o = Tabela_('ONLINE');
    recs.forEach(function (r) { count(o.upsert(r.key, r, ['date', 'platform', 'patient', 'doctor', 'service', 'status'], ['status', 'doctor'])); });
    o.save();

  } else if (type === 'ADS') {
    var a = Tabela_('ADS');
    recs.forEach(function (r) { count(a.upsert(r.key, r, ['date', 'campaign', 'impressions', 'clicks', 'cost', 'conversions'], ['impressions', 'clicks', 'cost', 'conversions'])); });
    a.save();

  } else if (type === 'FKOSZTY') {
    var e = Tabela_('EXPENSES'), docs = lekarze_();
    recs.forEach(function (r) {
      r.doctor = znajdzLekarza_(r.doctor, docs) || r.doctor;
      r.description = r.description + (r.doctor ? ' — ' + r.doctor : '');
      count(e.upsert(r.key, r, ['date', 'category', 'description', 'amount', 'payment', 'doctor'], ['amount']));
    });
    e.save();

  } else if (type === 'FSOURCES') {
    var ps = Tabela_('PATIENTS');
    recs.forEach(function (r) { count(ps.upsert(r.key, r, ['patient', 'source'], ['source'])); });
    ps.save();

  } else if (type === 'FSTATUS') {
    var fs = Tabela_('FSTATUS');
    recs.forEach(function (r) { count(fs.upsert(r.key, r, ['month', 'raw', 'status', 'count'], ['status', 'count'])); });
    fs.save();

  } else if (type === 'ZAPISY' || type === 'FZAPISY') {
    var z = Tabela_('ZAPISY');
    recs.forEach(function (r) { count(z.upsert(r.key, r, ['date', 'patient', 'status', 'raw', 'moved', 'changedBy'], ['date', 'status', 'raw', 'moved', 'changedBy'])); });
    z.save();

  } else if (type === 'FDUR') {
    var shD = SpreadsheetApp.getActive().getSheetByName('Довідники');
    var rng = shD.getRange('A4:D20'), vals = rng.getValues(), list = vals.map(function (r) { return r[0]; });
    recs.forEach(function (r) {
      var nm = znajdzLekarza_(r.doctor, list), i = nm ? list.indexOf(nm) : list.indexOf('');
      if (i < 0) { warnings.push('Brak miejsca w «Słownikach» dla ' + r.doctor); return; }
      if (!nm) { vals[i][0] = r.doctor; list[i] = r.doctor; added++; } else updated++;
      vals[i][3] = r.hours;
    });
    rng.setValues(vals);

  } else if (type === 'WPLATY') {
    var wp = Tabela_('WPLATY');
    recs.forEach(function (r) { count(wp.upsert(r.key, r, ['date', 'patient', 'service', 'payment', 'amount', 'addedBy'], ['amount', 'payment'])); });
    wp.save();

  } else if (type === 'VISITS' || type === 'FWIZYTY') {
    var res = zapiszWizyty_(recs);
    listaNaleznosci_();
    added = res.added; updated = res.updated; warnings = res.warnings;
  }
  return { added: added, updated: updated, warnings: warnings };
}

/** Лікарі з «Довідників» (A4:A20). */
function lekarze_() {
  return SpreadsheetApp.getActive().getSheetByName('Довідники').getRange('A4:A20').getValues().map(function (r) { return r[0]; });
}
/** «Jan Kowalski» ↔ «ENDODONTA Jan Kowalski»: точний збіг, або одна назва містить іншу. */
function znajdzLekarza_(name, docs) {
  var n = norm(name);
  if (!n) return '';
  var exact = docs.filter(function (d) { return d && norm(d) === n; })[0];
  if (exact) return exact;
  if (n.length < 6) return '';
  var part = docs.filter(function (d) { var x = norm(d); return d && x.length >= 6 && (x.indexOf(n) >= 0 || n.indexOf(x) >= 0); });
  return part.length === 1 ? part[0] : '';
}

/** Візити: напрям з «Послуг», нові лікарі/послуги в довідники, джерело та «новий пацієнт». */
function zapiszWizyty_(recs) {
  var ss = SpreadsheetApp.getActive();
  var warnings = [];
  // послуги
  var shS = ss.getSheetByName('Послуги');
  var serv = shS.getRange(2, 1, 499, 3).getValues();
  var servMap = {}, servNext = 0;
  serv.forEach(function (r, i) { if (r[0]) { servMap[norm(r[0])] = { dir: r[1], dur: r[2] }; servNext = i + 1; } });
  var newServ = [];
  function usluga(name) {   // напрям і тривалість однієї послуги; нові послуги — на аркуш «Послуги» з підказаним напрямом
    var k = norm(name);
    if (!k) return {};
    if (!servMap[k]) { servMap[k] = { dir: directionFromService(name), dur: '' }; newServ.push([name, servMap[k].dir, '', rodzajUslugi(name)]); }
    return servMap[k];
  }
  // лікарі: назва, % і середня тривалість (D) з «Довідників»
  var shD = ss.getSheetByName('Довідники');
  var docRows = shD.getRange('A4:D20').getValues();
  var docs = docRows.map(function (r) { return r[0]; });
  var docDur = {}; docRows.forEach(function (r) { if (r[0] && Number(r[3]) > 0) docDur[r[0]] = Number(r[3]); });
  var newDocs = [];
  var defDur = Number(ss.getSheetByName('Налаштування').getRange('B7').getValue()) || '';
  // джерела
  var srcNames = shD.getRange('J4:J19').getValues().map(function (r) { return r[0]; }).filter(String);
  function mapSource(s) {
    var n = norm(s); if (!n || n === 'brak informacji' || n === 'brak') return '';
    for (var i = 0; i < srcNames.length; i++) if (norm(srcNames[i]) === n) return srcNames[i];
    for (i = 0; i < srcNames.length; i++) { var sn = norm(srcNames[i]).split(/[ /(]/)[0]; if (sn.length >= 4 && n.indexOf(sn) >= 0) return srcNames[i]; }
    if (/polec|znajom|rodzin/.test(n)) return srcNames.filter(function (x) { return /znajom/i.test(x); })[0] || s;
    return s;
  }
  var ctx = kontekstPacjentow_();
  var t = Tabela_('VISITS');
  var first = {};
  for (var i = 0; i < t.rows(); i++) {
    var p = norm(t.get(i, 'patient')), d = t.get(i, 'date');
    if (p && d instanceof Date && (!first[p] || d < first[p])) first[p] = d;
  }
  recs.forEach(function (r) { var p = norm(r.patient); if (!first[p] || r.date < first[p]) first[p] = r.date; });
  var usedFirstSeen = false, added = 0, updated = 0, noDoctor = 0;

  recs.forEach(function (r) {
    // лікар: з файлу, або (оплати Felgdent) — хто вніс оплату, якщо це лікар з довідника
    if (r.doctor) {
      var found = znajdzLekarza_(r.doctor, docs);
      if (found) r.doctor = found;
      else if (newDocs.indexOf(r.doctor) < 0) newDocs.push(r.doctor);
    } else if (r.addedBy) {
      r.doctor = znajdzLekarza_(r.addedBy, docs);
    }
    if (!r.doctor) noDoctor++;
    // напрям і тривалість: з послуг (кілька послуг в оплаті → найважливіший напрям), потім з префікса лікаря
    var lines = r.lines || (r.service ? [r.service] : []);
    var dirs = lines.map(function (l) { return usluga(l).dir; }).filter(String);
    if (!r.direction) {
      dirs.sort(function (a, b) { return PRIORYTET_NAPRAMKU.indexOf(a) - PRIORYTET_NAPRAMKU.indexOf(b); });
      r.direction = dirs[0] || r.typeDirection || directionFromDoctor(r.doctor);
    }
    if (r.duration === null) {
      var durs = lines.map(function (l) { return Number(usluga(l).dur) || 0; });
      var sum = durs.reduce(function (a, b) { return a + b; }, 0);
      r.duration = sum || docDur[r.doctor] || defDur;
    }
    var pk = norm(r.patient);
    if (r.isNew === null) {
      var reg = ctx.reg[pk];
      if (reg) r.isNew = (reg.getFullYear() === r.date.getFullYear() && reg.getMonth() === r.date.getMonth()) ? 'Так' : 'Ні';
      else { r.isNew = first[pk] && first[pk].getTime() === r.date.getTime() ? 'Так' : 'Ні'; usedFirstSeen = true; }
    }
    r.source = mapSource(r.source) || mapSource(ctx.src[pk]) || ctx.online[pk + '|' + ymd(r.date)] || ctx.onlineAny[pk] || ctx.visitSrc[pk] || '';
    if (r.lab === null) delete r.lab;
    if (r.prep === null) delete r.prep;
    var res = t.upsert(r.key, r,
      ['date', 'patient', 'isNew', 'source', 'doctor', 'direction', 'service', 'amount', 'lab', 'prep', 'payment', 'status', 'duration', 'paid', 'pos'],
      ['amount', 'status', 'payment', 'lab', 'prep', 'paid']);
    if (res.isNew) added++; else updated++;
    if (!res.isNew) {   // напрям / лікар / джерело дописуємо лише в порожні клітинки — ручні правки не затираються
      ['source', 'direction', 'doctor', 'duration'].forEach(function (f) { if (!t.get(res.index, f) && r[f]) t.set(res.index, f, r[f]); });
    }
  });
  t.save();
  if (newServ.length) {
    shS.getRange(servNext + 2, 1, newServ.length, 4).setValues(newServ);
    var bez = newServ.filter(function (x) { return !x[1]; }).length;
    warnings.push('Nowe usługi w arkuszu «Słownik usług»: ' + newServ.length + (bez ? ' (bez specjalizacji — czerwone: ' + bez + ')' : ' — specjalizacja wpisana automatycznie, proszę sprawdzić'));
  }
  if (newDocs.length) {
    var free = docs.map(function (d, i) { return d ? -1 : i; }).filter(function (i) { return i >= 0; });
    newDocs.slice(0, free.length).forEach(function (d, k) { shD.getRange(4 + free[k], 1).setValue(d); });
    warnings.push('Nowi lekarze dopisani do «Słowników» — proszę wpisać ich %: ' + newDocs.join(', '));
  }
  if (noDoctor) warnings.push('Wizyty bez lekarza: ' + noDoctor + ' (w płatnościach Felgdent brak lekarza — arkusz «Wizyty», kolumna «Lekarz»).');
  if (usedFirstSeen) warnings.push('«Nowy pacjent» ustalony wg pierwszej wizyty w tabeli. Dla dokładności proszę dodać Raport pozyskania pacjenta z Felgdent.');
  return { added: added, updated: updated, warnings: warnings };
}

/** Аркуш «Należności»: усі неоплачені (або частково оплачені) візити з «Візитів», найновіші зверху. */
function listaNaleznosci_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Należności');
  if (!sh) return 0;
  var t = Tabela_('VISITS'), out = [], today = new Date();
  for (var i = 0; i < t.rows(); i++) {
    var d = t.get(i, 'date'), val = Number(t.get(i, 'amount')), paid = t.get(i, 'paid');
    if (!(d instanceof Date) || t.get(i, 'status') !== 'Виконано' || paid === '' || paid === null || isNaN(Number(paid))) continue;
    if (val - Number(paid) <= 0.009) continue;
    out.push([d, t.get(i, 'patient'), t.get(i, 'doctor'), t.get(i, 'service'), val, Number(paid), Math.round((val - Number(paid)) * 100) / 100,
      Math.floor((today - d) / 86400000)]);
  }
  out.sort(function (a, b) { return b[0] - a[0]; });
  sh.getRange(2, 1, 2999, 8).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, 8).setValues(out);
  return out.length;
}

/**
 * Аркуш «Koszty bez faktury»: витрати з Felgdent (категорія «Koszty z Felgdent (kontrola)» на аркуші «Витрати»),
 * для яких у реєстрі фактур немає відповідника (номер фактури в описі; або та сама сума ±45 днів).
 */
function sprawdzKosztyFelgdent_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Koszty bez faktury');
  if (!sh) return 0;
  var e = Tabela_('EXPENSES'), f = Tabela_('INVOICES');
  var inv = [], used = {}, out = [], DAY = 86400000;
  for (var j = 0; j < f.rows(); j++) {
    var d = f.get(j, 'date'), g = Number(f.get(j, 'gross'));
    if (!(d instanceof Date) || !g) continue;
    var groups = (String(f.get(j, 'number')).match(/\d{3,}/g) || []).filter(function (x) { return !/^20\d\d$/.test(x); });
    inv.push({ i: j, date: d, gross: g, num: norm(f.get(j, 'number')).replace(/[^a-z0-9]/g, ''), digits: groups, seller: norm(f.get(j, 'seller')) });
  }
  for (var i = 0; i < e.rows(); i++) {
    if (e.get(i, 'category') !== 'Koszty z Felgdent (kontrola)') continue;
    var dt = e.get(i, 'date'), amt = Number(e.get(i, 'amount')), desc = String(e.get(i, 'description') || '');
    if (!(dt instanceof Date)) continue;
    var flat = norm(desc).replace(/[^a-z0-9]/g, ''), words = norm(desc).split(/[^a-z0-9]+/).filter(function (w) { return w.length >= 4; });
    var hit = null;
    inv.forEach(function (x) { if (!hit && !used[x.i] && x.num.length >= 4 && flat.indexOf(x.num) >= 0) hit = x; });
    var descDigits = desc.match(/\d{3,}/g) || [];   // «JD … 2365/10/2026» ↔ faktura «FS-2365-10-2026»
    inv.forEach(function (x) { if (!hit && !used[x.i] && x.digits.some(function (g) { return descDigits.indexOf(g) >= 0; }) && Math.abs(x.date - dt) <= 45 * DAY) hit = x; });
    var near = inv.filter(function (x) { return !used[x.i] && Math.abs(x.gross - amt) <= 0.01 && Math.abs(x.date - dt) <= 45 * DAY; });
    if (!hit) near.forEach(function (x) { if (!hit && words.some(function (w) { return x.seller.indexOf(w) >= 0; })) hit = x; });
    if (!hit && near.length === 1) hit = near[0];
    if (hit) { used[hit.i] = true; continue; }
    out.push([dt, new Date(dt.getFullYear(), dt.getMonth(), 1), desc.replace(/ — .*$/, ''), amt, e.get(i, 'doctor') || '', e.get(i, 'payment') || '']);
  }
  out.sort(function (a, b) { return b[0] - a[0]; });
  sh.getRange(2, 1, 1999, 6).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, 6).setValues(out);
  return out.length;
}

/** Довідкові дані про пацієнтів: дата реєстрації, джерело, онлайн-записи, джерело з попередніх візитів. */
function kontekstPacjentow_() {
  var ss = SpreadsheetApp.getActive();
  var reg = {}, src = {}, online = {}, onlineAny = {}, visitSrc = {};
  ss.getSheetByName('Пацієнти').getRange(2, 1, 3000, 3).getValues().forEach(function (r) {
    if (!r[0]) return;
    var k = norm(r[0]);
    if (r[1] instanceof Date) reg[k] = r[1];
    if (r[2] && norm(r[2]) !== 'brak informacji') src[k] = r[2];
  });
  ss.getSheetByName('Онлайн-записи').getRange(2, 1, 3000, 4).getValues().forEach(function (r) {
    if (!r[3] || !(r[0] instanceof Date)) return;
    var k = norm(r[3]);
    online[k + '|' + ymd(r[0])] = r[2];
    if (!onlineAny[k]) onlineAny[k] = r[2];
  });
  ss.getSheetByName('Візити').getRange(2, 3, 3000, 3).getValues().forEach(function (r) {
    if (r[0] && r[2] && !visitSrc[norm(r[0])]) visitSrc[norm(r[0])] = r[2];
  });
  return { reg: reg, src: src, online: online, onlineAny: onlineAny, visitSrc: visitSrc };
}

/** Після імпорту пацієнтів / онлайн-записів: заповнити порожні джерела та уточнити «новий пацієнт». */
function uzupelnijZrodla_() {
  var ctx = kontekstPacjentow_();
  var t = Tabela_('VISITS');
  for (var i = 0; i < t.rows(); i++) {
    var p = norm(t.get(i, 'patient')), d = t.get(i, 'date');
    if (!p || !(d instanceof Date)) continue;
    if (!t.get(i, 'source')) {
      var s = ctx.src[p] || ctx.online[p + '|' + ymd(d)] || ctx.onlineAny[p] || ctx.visitSrc[p];
      if (s) t.set(i, 'source', s);
    }
    var reg = ctx.reg[p];
    if (reg) t.set(i, 'isNew', reg.getFullYear() === d.getFullYear() && reg.getMonth() === d.getMonth() ? 'Так' : 'Ні');
  }
  t.save();
}

function przeliczKategorie_(cfg) {
  cfg = cfg || wczytajKonfig();
  var t = Tabela_('BANK');
  for (var i = 0; i < t.rows(); i++) {
    if (!(t.get(i, 'date') instanceof Date)) continue;
    t.set(i, 'autoCat', categorize(t.get(i, 'counterparty'), t.get(i, 'description'), Number(t.get(i, 'amount')), cfg.rules));
  }
  t.save();
}

function kategorieFaktur_(cfg) {
  var f = Tabela_('INVOICES');
  for (var i = 0; i < f.rows(); i++) {
    if (f.get(i, 'number') && !f.get(i, 'category')) {
      var c = categorize(f.get(i, 'seller'), '', -1, cfg.rules);
      if (c) f.set(i, 'category', c);
    }
  }
  f.save();
}

function zestawFaktury_() {
  var f = Tabela_('INVOICES'), b = Tabela_('BANK');
  var inv = [], bank = [];
  for (var i = 0; i < f.rows(); i++) {
    if (f.get(i, 'number') && !f.get(i, 'paidDate') && f.get(i, 'date') instanceof Date) {
      inv.push({ idx: i, number: String(f.get(i, 'number')), gross: Number(f.get(i, 'gross')), date: f.get(i, 'date'),
        seller: String(f.get(i, 'seller') || ''), nip: String(f.get(i, 'nip') || '').replace(/\D/g, '') });
    }
  }
  for (var j = 0; j < b.rows(); j++) {
    if (b.get(j, 'date') instanceof Date) bank.push({ idx: j, date: b.get(j, 'date'), amount: Number(b.get(j, 'amount')),
      counterparty: String(b.get(j, 'counterparty') || ''), description: String(b.get(j, 'description') || '') });
  }
  var matches = matchInvoices(inv, bank, []);
  matches.forEach(function (m) { f.set(m.invIdx, 'paidDate', m.date); });
  if (matches.length) f.save();
  return matches.length;
}

function dziennik_(file, type, added, updated, skipped, msg) {
  var sh = SpreadsheetApp.getActive().getSheetByName('Журнал імпорту');
  sh.insertRowAfter(1);
  sh.getRange(2, 1, 1, 7).setValues([[new Date(), file, type, added, updated, skipped, msg || '']]);
}

// ------------------------------------------------------------------ команди меню
function przeliczKategorieMenu() { przeliczKategorie_(); alert_('Категорії банку перераховано.'); }
function zestawFakturyMenu() { alert_('Знайдено оплат фактур: ' + zestawFaktury_()); }
function uzupelnijZrodlaMenu() { uzupelnijZrodla_(); alert_('Джерела та «новий пацієнт» оновлено.'); }

/** Імпорт усіх файлів з папки Drive «Звіти клініки – Імпорт». Оброблені → підпапка «Оброблено». */
function importZFolderu() {
  try { importujRejestrFaktur(); } catch (e) { Logger.log('Реєстр фактур: ' + e.message); }
  var it = DriveApp.getFoldersByName(FOLDER_IMPORT);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_IMPORT);
  var di = folder.getFoldersByName(FOLDER_DONE);
  var done = di.hasNext() ? di.next() : folder.createFolder(FOLDER_DONE);
  var files = folder.getFiles(), out = [];
  var now = new Date(), prevMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  while (files.hasNext()) {
    var file = files.next();
    if (file.getMimeType() === MimeType.GOOGLE_SHEETS && file.getName().indexOf('tmp_import_') === 0) continue;
    try {
      var blob = file.getMimeType() === MimeType.GOOGLE_SHEETS
        ? file.getAs('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').setName(file.getName() + '.xlsx')
        : file.getBlob();
      out.push(importujBlob(blob, 'AUTO', prevMonth));
      file.moveTo(done);
    } catch (e) {
      out.push('❌ ' + e.message);
    }
  }
  return out;
}

function importZFolderuMenu() {
  var r = importZFolderu();
  alert_(r.length ? r.join('\n\n') : 'Папка «' + FOLDER_IMPORT + '» порожня. Скиньте туди файли й повторіть.');
}

/** Реєстр фактур з Google Таблиці (посилання в «Налаштування»!B10): усі аркуші-місяці («102026», «112026»…). */
function importujRejestrFaktur() {
  var url = String(SpreadsheetApp.getActive().getSheetByName('Налаштування').getRange('B10').getValue() || '').trim();
  if (!url) return 'Посилання на реєстр фактур не вказано (Налаштування, B10).';
  var src = SpreadsheetApp.openByUrl(url);
  var sheets = src.getSheets().map(function (sh) { return { name: sh.getName(), rows: sh.getDataRange().getValues() }; });
  var lock = LockService.getDocumentLock(); lock.waitLock(60000);
  try { return importujArkusze_('Реєстр фактур: ' + src.getName(), sheets, 'INVOICES', null); }
  finally { lock.releaseLock(); }
}
function importujRejestrFakturMenu() { alert_(importujRejestrFaktur()); }

/** Нічний імпорт + звіт 15-го о 21:00 (за Варшавою). */
function ustawHarmonogram() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['wyslijRaport', 'importZFolderu'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('importZFolderu').timeBased().everyDays(1).atHour(5).inTimezone('Europe/Warsaw').create();
  ScriptApp.newTrigger('wyslijRaport').timeBased().onMonthDay(15).atHour(21).inTimezone('Europe/Warsaw').create();
  zabezpiecz();
  alert_('Готово: імпорт з папки «' + FOLDER_IMPORT + '» щоночі о 5:00, звіт на пошту 15-го числа між 21:00 і 22:00. Автоматичні клітинки захищено.');
}

/** Очищення демо-даних: лише колонки вводу, формули залишаються. */
function wyczyscDemo() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('Видалити всі дані з аркушів Візити, Банк, Фактури, Витрати, Персонал, Онлайн-записи, Google Ads, Пацієнти, Журнал? Довідники й правила залишаться.',
    ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  Object.keys(UKLAD).forEach(function (k) {
    var u = UKLAD[k];
    var sh = SpreadsheetApp.getActive().getSheetByName(u.sheet);
    var cols = Object.keys(u.cols).map(function (f) { return u.cols[f]; }).concat([u.keyCol]);
    cols.forEach(function (c) { sh.getRange(2, c, u.last - 1, 1).clearContent(); });
  });
  var j = SpreadsheetApp.getActive().getSheetByName('Журнал імпорту');
  if (j.getLastRow() > 1) j.getRange(2, 1, j.getLastRow() - 1, 7).clearContent();
  ui.alert('Демо-дані видалено. Тепер завантажте свої файли: меню 🦷 → «Завантажити файли…».');
}

// ------------------------------------------------------------------ захист від випадкового редагування
/** Колонки з формулами: редагувати може лише власник (адміністратор — ні). */
var AUTO_KOLUMNY = { 'Візити': ['B', 'O', 'P', 'Q'], 'Банк': ['B', 'H', 'I'], 'Фактури': ['I', 'J', 'L', 'M'], 'Wpłaty Felgdent': ['B'], 'Витрати': ['B', 'D'], 'Записи Felgdent': ['B'],
  'Персонал': ['B', 'G'], 'Онлайн-записи': ['B'], 'Google Ads': ['B'] };
/** Колонки, які заповнює скрипт: попередження при ручній зміні (скрипт пише вільно). */
var SKRYPT_KOLUMNY = { 'Візити': ['R', 'S', 'T'], 'Wpłaty Felgdent': ['H'], 'Банк': ['F', 'K'], 'Фактури': ['K'], 'Онлайн-записи': ['H'], 'Google Ads': ['H'], 'Пацієнти': ['D'],
  'Витрати': ['I'], 'Felgdent статуси': ['E'], 'Записи Felgdent': ['H'] };
var CALE_ARKUSZE = ['Raport', 'Rok', 'Інструкція', 'Instrukcja'];

function zabezpiecz() {
  var ss = SpreadsheetApp.getActive();
  var me = Session.getEffectiveUser();
  var nasze = CALE_ARKUSZE.concat(Object.keys(AUTO_KOLUMNY), Object.keys(SKRYPT_KOLUMNY), ['Налаштування', 'Журнал імпорту']);
  // прибрати старий захист (зокрема перенесений з Excel), щоб не було конфліктів
  ss.getProtections(SpreadsheetApp.ProtectionType.SHEET).concat(ss.getProtections(SpreadsheetApp.ProtectionType.RANGE)).forEach(function (p) {
    var r = p.getRange();
    if (r && nasze.indexOf(r.getSheet().getName()) >= 0 && p.canEdit()) p.remove();
  });
  function strict(p, opis) {
    p.setDescription('АВТО: ' + opis);
    p.addEditor(me);
    p.removeEditors(p.getEditors().filter(function (e) { return e.getEmail() !== me.getEmail(); }));
    if (p.canDomainEdit()) p.setDomainEdit(false);
  }
  CALE_ARKUSZE.forEach(function (n) { strict(ss.getSheetByName(n).protect(), 'аркуш рахується сам'); });
  Object.keys(AUTO_KOLUMNY).forEach(function (n) {
    var sh = ss.getSheetByName(n);
    strict(sh.getRange('1:1').protect(), 'заголовки');
    AUTO_KOLUMNY[n].forEach(function (c) { strict(sh.getRange(c + '2:' + c).protect(), 'формули'); });
  });
  Object.keys(SKRYPT_KOLUMNY).forEach(function (n) {
    var sh = ss.getSheetByName(n);
    SKRYPT_KOLUMNY[n].forEach(function (c) { sh.getRange(c + '2:' + c).protect().setDescription('АВТО: заповнює скрипт').setWarningOnly(true); });
  });
  var st = ss.getSheetByName('Налаштування');
  strict(st.getRange('A1:A40').protect(), 'підписи');
  strict(st.getRange('B8:B9').protect(), 'формули');
  ss.getSheetByName('Журнал імпорту').protect().setDescription('АВТО: журнал').setWarningOnly(true);
}

function zabezpieczMenu() {
  zabezpiecz();
  alert_('Готово. Сірі клітинки з формулами та звіт «Raport» захищено: змінювати їх може лише власник таблиці. Жовті клітинки — вільні для введення.');
}
