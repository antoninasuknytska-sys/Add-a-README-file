// Імітація Google Таблиць для запуску Import.gs + Kod.gs поза Google (тести та silnik/raport).
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');

function createRuntime(wbJson) {
  function revive(v) { return v && typeof v === 'object' && v.$d ? new Date(v.$d) : v; }
  function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
  function makeSheet(name, rows) {
    const data = rows.map(r => r.map(revive));
    function ensure(r, c) { while (data.length < r) data.push([]); for (let i = 0; i < r; i++) while (data[i].length < c) data[i].push(''); }
    function range(r, c, nr, nc) {
      return {
        getValues() { ensure(r + nr - 1, c + nc - 1); return data.slice(r - 1, r - 1 + nr).map(x => x.slice(c - 1, c - 1 + nc)); },
        getValue() { return this.getValues()[0][0]; },
        getDisplayValues() { return this.getValues().map(x => x.map(String)); },
        setValues(v) { ensure(r + nr - 1, c + nc - 1); assert(v.length === nr && v[0].length === nc, 'setValues size ' + name); v.forEach((row, i) => row.forEach((x, j) => { data[r - 1 + i][c - 1 + j] = x; })); },
        setValue(x) { ensure(r, c); data[r - 1][c - 1] = x; },
        clearContent() { ensure(r + nr - 1, c + nc - 1); for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) data[r - 1 + i][c - 1 + j] = ''; }
      };
    }
    return {
      data, getName: () => name,
      getRange(a, b, c, d) {
        if (typeof a === 'string') {
          const m = a.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
          const c1 = colNum(m[1]), r1 = +m[2], c2 = m[3] ? colNum(m[3]) : c1, r2 = m[4] ? +m[4] : r1;
          return range(r1, c1, r2 - r1 + 1, c2 - c1 + 1);
        }
        return range(a, b, c || 1, d || 1);
      },
      insertRowAfter(r) { data.splice(r, 0, []); },
      getLastRow() { let l = 0; data.forEach((row, i) => { if (row.some(x => x !== '')) l = i + 1; }); return l; }
    };
  }
  const sheets = {}; Object.keys(wbJson).forEach(n => { sheets[n] = makeSheet(n, wbJson[n]); });
  const ctx = {
    console, Date, Math, JSON, Object, String, Number, Array, RegExp, Error, isNaN, isFinite, parseFloat,
    SpreadsheetApp: { getActive: () => ({ getSheetByName: n => sheets[n] }), getActiveSpreadsheet: () => ({ getSheetByName: n => sheets[n] }), getUi: () => { throw new Error('no ui'); } },
    LockService: { getDocumentLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Logger: { log() {} }, module: { exports: {} }
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../apps-script/Import.gs'), 'utf8'), ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../apps-script/Kod.gs'), 'utf8'), ctx);

  return { ctx, sheets, revive };
}
module.exports = { createRuntime };
