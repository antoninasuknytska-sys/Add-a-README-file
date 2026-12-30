/**
 * „Tablica spraw recepcji” — przekazywanie zmiany bez gubienia pacjentów.
 * Google Apps Script podpięty do Arkusza Google.
 *
 * Arkusze tworzone przez setup():
 *   Sprawy      — wszystkie sprawy (jedna sprawa = jeden wiersz)
 *   Zmiany      — dziennik przekazania zmian
 *   Lekarze     — lekarze i ich numery WhatsApp
 *   Ustawienia  — recepcjonistki, e-mail właściciela, filtr maili z tomografią itd.
 */

/** Wersja kodu — ta sama musi być w Index.html (tablica ostrzeże, jeśli się różnią). */
const APP_VERSION = '2026-12-30.8';

const SHEET_TASKS = 'Sprawy';
const SHEET_SHIFTS = 'Zmiany';
const SHEET_DOCTORS = 'Lekarze';
const SHEET_SETTINGS = 'Ustawienia';
const SHEET_INBOX = 'Skrzynka';
const SHEET_DEBTS = 'Potrącenia';
const DEBT_COLS = ['id', 'date', 'person', 'category', 'patient', 'description', 'amount', 'status', 'addedBy', 'addedAt', 'settledBy', 'settledAt', 'taskId', 'kind', 'phone', 'dueAt'];
const DEBT_HEADERS = ['ID', 'Data zdarzenia', 'Kogo dotyczy', 'Kategoria', 'Pacjent', 'Opis', 'Kwota (zł)', 'Status', 'Kto dodał', 'Dodano', 'Kto rozliczył', 'Rozliczono', 'ID sprawy', 'Rodzaj (pracownik / pacjent)', 'Telefon pacjenta', 'Termin zapłaty'];
const KT_LABEL = 'CRM-KT-done';
const BOT = '🤖 Automat';

const TASK_COLS = [
  'id', 'createdAt', 'createdBy', 'type', 'patient', 'phone', 'channel', 'doctor',
  'purpose', 'stage', 'dueAt', 'status', 'updatedAt', 'updatedBy', 'closedAt',
  'source', 'history'
];
const TASK_HEADERS = [
  'ID', 'Utworzono', 'Kto utworzył', 'Typ', 'Pacjent', 'Telefon', 'Kanał', 'Lekarz',
  'O co chodzi', 'Etap', 'Termin', 'Status', 'Zaktualizowano', 'Kto zaktualizował', 'Zamknięto',
  'Źródło', 'Historia (JSON)'
];
const SHIFT_COLS = ['id', 'at', 'from', 'note', 'openCount', 'overdueCount', 'acceptedBy', 'acceptedAt'];
const INBOX_COLS = ['id', 'msgId', 'receivedAt', 'source', 'kind', 'name', 'phone', 'email', 'subject', 'text', 'link', 'mailbox', 'urgent', 'status', 'handledBy', 'handledAt', 'note', 'taskId', 'when', 'service', 'doctor', 'tags'];
const INBOX_HEADERS = ['ID', 'ID maila', 'Otrzymano', 'Źródło', 'Rodzaj', 'Imię i nazwisko', 'Telefon', 'E-mail', 'Temat', 'Treść', 'Link', 'Skrzynka', 'Pilne', 'Status', 'Kto obsłużył', 'Kiedy obsłużono', 'Notatka', 'ID sprawy', 'Termin wizyty', 'Usługa', 'Do kogo', 'Powód / wynik rozmowy'];
const SHIFT_HEADERS = ['ID', 'Przekazano', 'Kto przekazał', 'Notatka', 'Otwartych spraw', 'Zaległych', 'Kto przejął', 'Przejęto'];

/**
 * Typy spraw i ich etapy.
 *   due   — po ilu godzinach od przejścia na etap sprawa staje się zaległa;
 *   next  — „naturalny” następny etap (domyślnie kolejny na liście);
 *   retry — etap „nie odebrał”, na który przenosi przycisk 📵;
 *   nag   — etap czekania na odpowiedź lekarza (przycisk 🔔 „Przypomnij lekarzowi”);
 *   ask   — pytanie, na które trzeba odpowiedzieć przy przejściu na etap;
 *   done  — etap końcowy, sprawa się zamyka.
 */
const TYPES = {
  lead: {
    label: 'Nowe zapytanie (strona, mail, SMS, Instagram)', icon: '🙋',
    stages: [
      { n: 'Oddzwonić / odpisać', due: 1 },
      { n: 'Nie odebrał — ponowić', due: 3, retry: true },
      { n: 'Pacjent się zastanawia', due: 72 },
      { n: 'Umówiony', done: true }
    ]
  },
  fb: {
    label: 'Ogłoszenia FB', icon: '📣',
    stages: [
      { n: 'Oddzwonić / odpisać', due: 1 },
      { n: 'Nie odebrał — ponowić', due: 3, retry: true },
      { n: 'Pacjent się zastanawia', due: 72 },
      { n: 'Umówiony', done: true }
    ]
  },
  kt: {
    label: 'Tomografia', icon: '🦷',
    stages: [
      { n: 'Skierowanie na tomografię wysłane', due: 72 },
      { n: 'Tomografia gotowa — pokazać lekarzowi', due: 2 },
      { n: 'Czekamy na odpowiedź lekarza', due: 4, nag: true },
      { n: 'Lekarz odpowiedział — umówić pacjenta', due: 4, ask: 'Co powiedział lekarz: kiedy i na ile czasu umówić?' },
      { n: 'Pacjent umówiony', done: true }
    ]
  },
  rtg: {
    label: 'RTG', icon: '🩻',
    stages: [
      { n: 'Czekamy na RTG od pacjenta', due: 72 },
      { n: 'RTG otrzymane — pokazać lekarzowi', due: 2 },
      { n: 'Czekamy na odpowiedź lekarza', due: 4, nag: true },
      { n: 'Lekarz odpowiedział — umówić pacjenta', due: 4, ask: 'Co powiedział lekarz: kiedy i na ile czasu umówić?' },
      { n: 'Pacjent umówiony', done: true }
    ]
  },
  plan: {
    label: 'Plan leczenia', icon: '📋',
    stages: [
      { n: 'Lekarz przygotowuje plan / wycenę', due: 48, nag: true },
      { n: 'Plan gotowy — przekazać pacjentowi', due: 24, next: 3 },
      { n: 'Nie odebrał — ponowić', due: 24, retry: true, next: 3 },
      { n: 'Pacjent się zastanawia', due: 72, next: 4 },
      { n: 'Pacjent zaakceptował — umówiony', done: true }
    ]
  },
  call_after: {
    label: 'Telefon po zabiegu', icon: '📞',
    stages: [
      { n: 'Zadzwonić', due: 24, next: 3 },
      { n: 'Nie odebrał — oddzwonić', due: 3, retry: true, next: 3 },
      { n: 'Są dolegliwości — przekazano lekarzowi', due: 4, nag: true, next: 3, ask: 'Jakie dolegliwości? Co przekazano lekarzowi?' },
      { n: 'Rozmowa — wszystko dobrze', done: true }
    ]
  },
  lab: {
    label: 'Laboratorium (korony, licówki)', icon: '🧪',
    stages: [
      { n: 'Wysłano do laboratorium', due: 120 },
      { n: 'Praca gotowa — umówić na osadzenie', due: 24, next: 3 },
      { n: 'Nie odebrał — oddzwonić', due: 3, retry: true, next: 3 },
      { n: 'Umówiony na osadzenie', done: true }
    ]
  },
  confirm: {
    label: 'Potwierdzenie wizyty', icon: '✅',
    stages: [
      { n: 'Potwierdzić wizytę', due: 24, next: 2 },
      { n: 'Nie odebrał — ponowić', due: 3, retry: true, next: 2 },
      { n: 'Potwierdzone', done: true }
    ]
  },
  revisit: {
    label: 'Wizyta kontrolna', icon: '🔁',
    stages: [
      { n: 'Zaprosić na wizytę', due: 24, next: 2 },
      { n: 'Nie odebrał — ponowić', due: 24, retry: true, next: 2 },
      { n: 'Umówiony', done: true }
    ]
  },
  internal: {
    label: 'Przypomnienie dla recepcji (bez pacjenta)', icon: '📝', internal: true,
    stages: [
      { n: 'Do zrobienia', due: 24 },
      { n: 'W trakcie', due: 24 },
      { n: 'Zrobione', done: true }
    ]
  },
  other: {
    label: 'Bieżące zadania', icon: '📌',
    stages: [
      { n: 'Do zrobienia', due: 8 },
      { n: 'W trakcie', due: 8 },
      { n: 'Zrobione', done: true }
    ]
  }
};

/**
 * Zawsze pomijane w „Skrzynce” (nadawca lub temat zawiera): powiadomienia systemów, nie pacjenci.
 * Własne dopiski: „Ustawienia” → inboxIgnore albo przycisk „🚫 Ignoruj nadawcę” na tablicy.
 */
const BUILTIN_IGNORE = ['wordpress@', 'drive-shares', 'udostępniono ci', 'openai.com', 'felg', 'mailer-daemon',
  'accounts.google.com', 'no-reply@google', 'noreply@google', 'diagdent', 'portal lekarza', 'alert bezpieczeństwa', 'security alert'];

/** Sekcje raportu miesięcznego (listy pacjentów). */
const REPORT_GROUPS = [
  { title: '🦷 Tomografia i 🩻 RTG', types: ['kt', 'rtg'] },
  { title: '📋 Plan leczenia', types: ['plan'] },
  { title: '📞 Telefony po zabiegu', types: ['call_after'] },
  { title: '🧪 Laboratorium', types: ['lab'] },
  { title: '✅ Potwierdzenia wizyt', types: ['confirm'] },
  { title: '📌 Bieżące zadania', types: ['other'] },
  { title: '📝 Przypomnienia dla recepcji', types: ['internal'] },
  { title: '📣 Ogłoszenia FB', types: ['fb'] }
];

/** Lekarze i higienistki: [nazwa na tablicy, WhatsApp, inne nazwy w Booksy / ZnanyLekarz]. */
const DEFAULT_DOCTORS = [
  ['Krzysztof Dragun', '', 'Krzysztof, dr Dragun'],
  ['Andrzej Kulpa', '', 'Andrzej, dr Kulpa'],
  ['Stanisław Tsydzik', '', 'Stanisław, dr Tsydzik'],
  ['Ewa Winiarska', '', 'Ewa, dr Winiarska'],
  ['Piotr Wereski', '', 'Piotr, dr Wereski'],
  ['Vasyl Kuz', '', 'Vasyl, dr Kuz'],
  ['Kornelia Borska', '', 'Kornelia, dr Borska'],
  ['Artur', '', 'Artur'],
  ['Oliwia (higienistka)', '', 'Oliwia'],
  ['Antonina (higienistka)', '', 'Antonina, Tosia']
];

const DEFAULT_SETTINGS = [
  ['clinicName', 'Gabinet stomatologiczny', 'Nazwa wyświetlana u góry'],
  ['admins', 'Nadia N, Nadia R, Tosia, Właściciel', 'Kto pracuje z tablicą: rejestratorki + właściciel (po przecinku)'],
  ['ownerEmail', 'dentonia.pl@gmail.com', 'E-mail właściciela (recepcja nie ma do niego dostępu): poranny raport, odpowiedzi na pytania, miesięczne podsumowanie potrąceń'],
  ['reportTime', '20:30', 'Godzina raportu dziennego (codziennie) i miesięcznego (ostatniego dnia miesiąca), np. 20:30. Po zmianie uruchom ponownie „1. Konfiguracja początkowa”'],
  ['staleHours', '48', 'Po ilu godzinach bez ruchu (po terminie) sprawa jest „zawieszona”'],
  ['mailboxes', 'polishdent.pl@gmail.com=PL', 'Skrzynka recepcji (adres=znaczek). Maile wysłane z niej nie trafiają do „Skrzynki”. Przy kilku skrzynkach (po przecinku) na wiadomościach pojawia się znaczek'],
  ['ownerName', 'Właściciel', 'Imię właściciela z listy admins (nie pojawia się na liście osób do potrąceń)'],
  ['staff', '', 'Personel pomocniczy do zakładki „Potrącenia” (asystentki, sprzątanie itp.) — imiona po przecinku. Lekarze, recepcja i ogólna pozycja „Personel pomocniczy” są dodawani automatycznie'],
  ['notifyAnswers', 'nie', 'tak = e-mail do właściciela, gdy recepcja odpowie na jego pytanie (domyślnie nie — odpowiedzi są na tablicy)'],
  ['debtsSheetUrl', '', 'Link do arkusza „Potrącenia” na koncie właściciela (dentonia.pl), udostępnionego dla polishdent.pl@gmail.com jako Edytor. Puste = potrącenia w tym arkuszu'],
  ['ownerPin', '', 'Opcjonalny PIN do zakładki „Potrącenia”. Puste = recepcja też widzi listę (domyślnie)'],
  ['inboxIgnore', 'diagdent, portal lekarza, mailer-daemon, accounts.google.com', 'Pomijaj maile, których nadawca lub temat zawiera te słowa (po przecinku)'],
  ['callTags', 'Umówiony / zapisał się, Zastanowi się, Oddzwonić, Za drogo, Szuka NFZ, Pomyłka (inna klinika), Pytanie o cenę, Promocja / akcja, Zmiana lub odwołanie wizyty, Pytanie o wizytę / wynik, Nie odebrał, Firma / dostawca / reklama, Inne',
    'Powody i wyniki rozmów do zaznaczania przy telefonach i SMS (po przecinku). Można dopisywać własne'],
  ['inboxAlertMinutes', '30', 'Po ilu minutach nieobsłużona wiadomość w skrzynce robi się czerwona'],
  ['describeDays', '3', 'Ile dni rozmowa czeka w „Rozmowy do opisania” (starsze znikają z listy, w statystykach zostają jako „bez opisu”)'],
  ['ktMaxAgeDays', '3', 'Maile Diagdent starsze niż tyle dni nie tworzą spraw (i są zamykane przez „🧹 Porządki”)'],
  ['ktEmailQuery', '"Portal Lekarza" "Nowe badanie"', 'Zapytanie Gmail dla maili Diagdent o gotowej tomografii. Puste = automatyzacja wyłączona']
];

/* ===================== Instalacja ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🦷 Tablica spraw')
    .addItem('1. Konfiguracja początkowa', 'setup')
    .addItem('Sprawdź teraz pocztę (skrzynka + tomografie)', 'checkMail')
    .addItem('Wyślij teraz raport dzienny', 'dailyReport')
    .addItem('🧹 Porządki: zamknij stare tomografie z maili', 'cleanupOldKt')
    .addItem('🧹 Porządki: zamknij sprawy utworzone z opisu rozmów (nieruszane)', 'cleanupCallTasks')
    .addItem('🔎 Diagnostyka telefonów', 'diagnoseCalls')
    .addItem('Wyślij teraz raport miesięczny (poprzedni miesiąc)', 'monthlyReport')
    .addToUi();
}

/** Uruchom raz: tworzy arkusze i automatyczne wyzwalacze. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  // Wyzwalacze czytają pocztę konta, które uruchomiło setup — musi to być skrzynka recepcji
  const box = receptionEmail_();
  const runner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (box && runner && runner !== box) {
    throw new Error('Uruchom „setup” zalogowana na koncie ' + box + ' (teraz: ' + runner + '). Wyzwalacze czytają pocztę konta, które je utworzyło.');
  }
  ensureSheet_(ss, SHEET_TASKS, TASK_HEADERS);
  ensureSheet_(ss, SHEET_SHIFTS, SHIFT_HEADERS);
  ensureSheet_(ss, SHEET_INBOX, INBOX_HEADERS);
  const doctors = ensureSheet_(ss, SHEET_DOCTORS, ['Lekarz (jak ma być widoczny na tablicy)', 'WhatsApp (48XXXXXXXXX)', 'Inne nazwy: jak jest zapisany w Booksy i ZnanyLekarz (po przecinku)']);
  if (doctors.getLastRow() < 2) {
    doctors.getRange(2, 1, DEFAULT_DOCTORS.length, 3).setValues(DEFAULT_DOCTORS);
  }
  doctors.setColumnWidth(1, 260).setColumnWidth(3, 420);
  const settings = ensureSheet_(ss, SHEET_SETTINGS, ['Klucz', 'Wartość', 'Opis']);
  const existing = settings.getLastRow() > 1
    ? settings.getRange(2, 1, settings.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
  DEFAULT_SETTINGS.forEach(row => { if (existing.indexOf(row[0]) < 0) settings.appendRow(row); });
  settings.setColumnWidth(2, 320).setColumnWidth(3, 520);

  ScriptApp.getProjectTriggers().forEach(t => {
    if (['checkKtEmails', 'checkMail', 'dailyReport'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkMail').timeBased().everyMinutes(5).create();
  const tm = String(getSettings_().reportTime || '20:30').match(/(\d{1,2})(?::(\d{2}))?/) || [0, 20, 30];
  ScriptApp.newTrigger('dailyReport').timeBased().everyDays(1)
    .atHour(Math.min(23, Number(tm[1]))).nearMinute(Number(tm[2] || 0)).create(); // strefa czasowa projektu: Europe/Warsaw
  if (getSettings_().debtsSheetUrl) debtSheet_(); // sprawdź dostęp do arkusza właściciela

  try {
    SpreadsheetApp.getUi().alert('Gotowe! Uzupełnij arkusze „Ustawienia” i „Lekarze”, a potem opublikuj aplikację internetową (patrz instrukcja).');
  } catch (e) { /* uruchomione nie z arkusza */ }
}

/** Dopisz brakujące nagłówki (gdy nowa wersja dodaje kolumny do istniejącego arkusza). */
function ensureHeaders_(sh, headers) {
  const cur = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  if (cur.some((v, i) => v !== headers[i])) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e8f0fe');
  }
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e8f0fe');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ===================== Aplikacja internetowa ===================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Tablica spraw recepcji')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Wszystko, czego potrzebuje interfejs: ustawienia, otwarte sprawy, zamknięte z 30 dni, dziennik zmian. */
function getData() {
  const s = getSettings_();
  const monthAgo = Date.now() - 30 * 864e5;
  const tasks = readTasks_().filter(t => t.status === 'open' || (t.closedAt || 0) > monthAgo);
  const twoWeeks = Date.now() - 14 * 864e5;
  // Nie dociągamy starych „nieopisanych” rozmów: opis mógł być przy innej rozmowie z tym numerem (starszej niż 14 dni),
  // której tablica już nie widzi — wtedy stare rozmowy wracały jako „bez opisu”. Pełne liczby są w statystykach (getStatsData).
  const inbox = readInbox_().filter(i => i.status !== 'dup').filter(i => i.status === 'new' || (i.receivedAt || 0) > twoWeeks);
  return {
    now: Date.now(),
    config: {
      types: TYPES,
      clinicName: s.clinicName || 'Gabinet stomatologiczny',
      admins: String(s.admins || '').split(',').map(x => x.trim()).filter(Boolean),
      staleHours: Number(s.staleHours) || 48,
      doctors: readDoctors_(),
      ktAutomation: !!s.ktEmailQuery,
      multiBox: mailboxes_(s).length > 1,
      ownerName: String(s.ownerName || 'Właściciel').trim(),
      staff: String(s.staff || '').split(',').map(x => x.trim()).filter(Boolean),
      hasPin: !!String(s.ownerPin || '').trim(),
      viewer: activeEmail_(),
      viewerIsOwner: !!activeEmail_() && activeEmail_() === String(s.ownerEmail || '').toLowerCase().trim(),
      debtsUrl: String(s.debtsSheetUrl || '').trim(),
      version: APP_VERSION,
      mail: (function () {
        const pr = PropertiesService.getScriptProperties();
        return { okAt: Number(pr.getProperty('mailOkAt')) || 0, errAt: Number(pr.getProperty('lastErrorAt')) || 0, err: pr.getProperty('lastError') || '' };
      })(),
      inboxAlertMinutes: Number(s.inboxAlertMinutes) || 30,
      describeDays: Number(s.describeDays) || 3,
      callTags: String(s.callTags || DEFAULT_SETTINGS.filter(r => r[0] === 'callTags')[0][1]).split(',').map(x => x.trim()).filter(Boolean)
    },
    tasks: tasks,
    inbox: inbox,
    shifts: readShifts_().slice(-15)
  };
}

/** Utwórz lub zaktualizuj sprawę. Historię scalamy, żeby dwie osoby nie nadpisały sobie wpisów. */
function saveTask(task) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { upsertTask_(task); } finally { lock.releaseLock(); }
  return getData();
}

function upsertTask_(task, replaceHistory) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_TASKS);
  const rowIdx = findRow_(sh, task.id);
  if (rowIdx > 0) {
    const current = rowToTask_(sh.getRange(rowIdx, 1, 1, TASK_COLS.length).getValues()[0]);
    if (!replaceHistory) task.history = mergeHistory_(current.history, task.history);
    try { if (/^(tak|yes|1)$/i.test(String(getSettings_().notifyAnswers || '').trim())) notifyAnswers_(current.history, task); } catch (e) { /* e-mail nie może zablokować zapisu */ }
    sh.getRange(rowIdx, 1, 1, TASK_COLS.length).setValues([taskToRow_(task)]);
  } else {
    sh.appendRow(taskToRow_(task));
  }
}

/** Zapisz element skrzynki; opcjonalnie razem ze sprawą (utworzoną z niego lub uzupełnioną). payload = {item, task?} */
function saveInbox(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (payload.task) upsertTask_(payload.task);
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_INBOX);
    ensureHeaders_(sh, INBOX_HEADERS);
    writeInboxRow_(sh, payload.item, payload.base);
    // inne nieobsłużone wiadomości / telefony od tej samej osoby — zamykane jednym opisem
    (payload.also || []).forEach(a => { if (a && a.item) writeInboxRow_(sh, a.item, a.base); });
  } finally {
    lock.releaseLock();
  }
  return getData();
}

/** „Na zmianie”: kto i od kiedy siedzi przy tablicy (arkusz „Dyżury”) — do przypisania telefonów osobom w statystykach. */
function logDuty(p) {
  const who = String(p && p.who || '').trim();
  if (!who) return {};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), 'Dyżury', ['Od kiedy', 'Kto']);
    const n = sh.getLastRow();
    const last = n > 1 ? sh.getRange(n, 1, 1, 2).getValues()[0] : null;
    const lastAt = last ? (last[0] instanceof Date ? last[0].getTime() : Number(last[0])) : 0;
    // ta sama osoba tego samego dnia — bez nowego wpisu
    if (last && last[1] === who && new Date(lastAt).toDateString() === new Date().toDateString()) return {};
    sh.appendRow([new Date(), who]);
  } finally { lock.releaseLock(); }
  return {};
}
function readDuty_(from, to) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Dyżury');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(r => ({ t: r[0] instanceof Date ? r[0].getTime() : Number(r[0]), who: String(r[1] || '') }))
    .filter(x => x.t && x.who && x.t >= from && x.t <= to);
}

/**
 * Statystyki za dowolny okres. p = {from, to} (ms). Zwraca sprawy, które w tym okresie istniały,
 * i wpisy skrzynki z tego okresu (bez treści — tylko to, co potrzebne do liczenia).
 */
function getStatsData(p) {
  const from = Number(p && p.from) || 0, to = Number(p && p.to) || Date.now();
  const tasks = readTasks_().filter(t => (t.createdAt || 0) <= to && (t.status === 'open' || (t.closedAt || 0) >= from));
  const inbox = readInbox_().filter(i => i.status !== 'dup' && i.receivedAt >= from - 12 * 36e5 && i.receivedAt <= to + 12 * 36e5)
    .map(i => ({ id: i.id, source: i.source, status: i.status, tags: i.tags || '', receivedAt: i.receivedAt, handledAt: i.handledAt,
      handledBy: i.handledBy || '', taskId: i.taskId || '', note: /oddzwoniono|dodzwoni|^Opisane razem z:/i.test(i.note || '') ? i.note : '', phone: digits_(i.phone).slice(-9) }));
  const shifts = readShifts_().filter(x => x.acceptedBy && x.acceptedAt >= from - 864e5 && x.acceptedAt <= to)
    .map(x => ({ t: x.acceptedAt, who: x.acceptedBy }));
  return { from: from, to: to, tasks: tasks, inbox: inbox, duty: readDuty_(from - 864e5, to).concat(shifts) };
}

/** Dodaj nadawcę do listy ignorowanych (inboxIgnore) i zamknij element. payload = {email, item} */
function ignoreSender(payload) {
  const email = String(payload.email || '').toLowerCase().trim();
  if (email) {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_SETTINGS);
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (vals[i][0] === 'inboxIgnore') {
        const cur = String(vals[i][1] || '');
        if (cur.toLowerCase().indexOf(email) < 0) sh.getRange(i + 2, 2).setValue(cur ? cur + ', ' + email : email);
      }
    }
  }
  return saveInbox({ item: payload.item, base: payload.base });
}

/** Przekazanie zmiany (wpis bez acceptedBy) lub przejęcie (wpis z id i acceptedBy). */
function saveShift(entry) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_SHIFTS);
    const rowIdx = findRow_(sh, entry.id);
    const row = SHIFT_COLS.map(c => {
      const v = entry[c];
      if ((c === 'at' || c === 'acceptedAt') && v) return new Date(v);
      return v === undefined || v === null ? '' : v;
    });
    if (rowIdx > 0) sh.getRange(rowIdx, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return getData();
}

/* ===================== Potrącenia (reklamacje, koszty do pokrycia) ===================== */

/** E-mail osoby, która otworzyła tablicę (gdy aplikacja działa jako „użytkownik uzyskujący dostęp”). */
function activeEmail_() {
  try { return String(Session.getActiveUser().getEmail() || '').toLowerCase().trim(); } catch (e) { return ''; }
}

/** Adres skrzynki recepcji: z „Ustawień” (mailboxes), a przed pierwszym setup — wartość domyślna. */
function receptionEmail_() {
  const s = getSettings_();
  const def = DEFAULT_SETTINGS.filter(r => r[0] === 'mailboxes')[0][1];
  const first = mailboxes_({ mailboxes: s.mailboxes || def })[0];
  return first ? first.email : '';
}

/** Czy skrypt działa na koncie recepcji. Uruchomienie ręczne z menu też musi być z tego konta. */
function runningAsReception_() {
  const box = receptionEmail_();
  let runner = '';
  try { runner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { /* brak */ }
  return !box || !runner || runner === box;
}

function checkPin_(pin) {
  const p = String(getSettings_().ownerPin || '').trim();
  if (p && String(pin || '').trim() !== p) throw new Error('Nieprawidłowy PIN');
}

/** Lista potrąceń — tylko z PIN-em właściciela (jeśli ustawiony). */
function getDebts(pin) {
  checkPin_(pin);
  return readDebts_();
}

/** Nowy wpis może dodać każdy; zmiana istniejącego (rozliczenie, edycja) wymaga PIN-u. payload = {pin, debt} */
function saveDebt(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = debtSheet_();
    const rowIdx = findRow_(sh, payload.debt.id);
    const row = DEBT_COLS.map(c => {
      const v = payload.debt[c];
      if (['date', 'addedAt', 'settledAt', 'dueAt'].indexOf(c) >= 0) return v ? new Date(v) : '';
      if (c === 'amount') return Math.round(Number(String(v).replace(',', '.')) * 100) / 100 || 0;
      return v === undefined || v === null ? '' : v;
    });
    if (rowIdx > 0) {
      const oldKind = sh.getRange(rowIdx, DEBT_COLS.indexOf('kind') + 1).getValue();
      const patientDebt = oldKind === 'patient';
      if (!patientDebt) checkPin_(payload.pin); // długi pacjentów obsługuje recepcja — bez PIN-u
      const oldStatus = sh.getRange(rowIdx, DEBT_COLS.indexOf('status') + 1).getValue();
      const viewer = activeEmail_(), owner = String(getSettings_().ownerEmail || '').toLowerCase().trim();
      const changed = String(payload.debt.status) !== String(oldStatus);
      // potrącenia pracowników: rozlicza i usuwa tylko właściciel; dług pacjenta: „zapłacone” może zaznaczyć recepcja, usuwa tylko właściciel
      if (viewer && owner && viewer !== owner && changed && (!patientDebt || payload.debt.status === 'cancelled' || oldStatus === 'cancelled')) {
        throw new Error(patientDebt ? 'Tylko właściciel może usuwać długi pacjentów.' : 'Tylko właściciel może oznaczać potrącenia jako rozliczone i je usuwać.');
      }
      if (patientDebt) row[DEBT_COLS.indexOf('kind')] = 'patient'; // rodzaju nie da się zmienić z tablicy
      sh.getRange(rowIdx, 1, 1, row.length).setValues([row]);
    } else {
      sh.appendRow(row);
    }
  } finally {
    lock.releaseLock();
  }
  try { checkPin_(payload.pin); return readDebts_(); } catch (e) { return payload.debt.kind === 'patient' ? readDebts_().filter(d => d.kind === 'patient') : null; }
}

/** Długi pacjentów (za wykonane usługi) — widzi i obsługuje recepcja, bez PIN-u. */
function getPatientDebts() {
  return readDebts_().filter(d => d.kind === 'patient');
}

/**
 * Arkusz potrąceń: na koncie właściciela (debtsSheetUrl), a jeśli link pusty — w tym arkuszu.
 * Plik właściciela musi być udostępniony dla polishdent.pl@gmail.com jako Edytor.
 */
function debtSheet_() {
  const url = String(getSettings_().debtsSheetUrl || '').trim();
  let ss;
  if (url) {
    try { ss = SpreadsheetApp.openByUrl(url); }
    catch (e) { throw new Error('Brak dostępu do arkusza potrąceń właściciela. Sprawdź, czy jest udostępniony dla konta recepcji jako Edytor.'); }
  } else {
    ss = SpreadsheetApp.getActive();
  }
  const sh = ensureSheet_(ss, SHEET_DEBTS, DEBT_HEADERS);
  ensureHeaders_(sh, DEBT_HEADERS); // nowe kolumny (rodzaj, telefon, termin) w starszym arkuszu
  return sh;
}

function readDebts_() {
  const sh = debtSheet_();
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, DEBT_COLS.length).getValues()
    .filter(r => r[0])
    .map(r => {
      const o = {};
      DEBT_COLS.forEach((c, i) => { o[c] = r[i] instanceof Date ? r[i].getTime() : r[i]; });
      o.amount = Number(o.amount) || 0;
      return o;
    });
}

/** Podsumowanie potrąceń za poprzedni miesiąc (do raportu z 1. dnia miesiąca). */
/** Okres raportu miesięcznego: ostatniego dnia miesiąca — bieżący miesiąc, w inne dni — poprzedni. */
function reportPeriod_() {
  const d = new Date();
  const last = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1).getDate() === 1;
  const m = last ? d.getMonth() : d.getMonth() - 1;
  return { from: new Date(d.getFullYear(), m, 1).getTime(), to: new Date(d.getFullYear(), m + 1, 1).getTime() };
}

function isLastDayOfMonth_() {
  const d = new Date();
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1).getDate() === 1;
}

function debtsMonthHtml_() {
  const per0 = reportPeriod_();
  const from = per0.from, to = per0.to;
  const list = readDebts_().filter(x => x.status !== 'cancelled' && ((x.date >= from && x.date < to) || (x.status === 'open' && x.date < from)));
  if (!list.length) return '<h3>💰 Potrącenia w tym okresie — brak</h3>';
  const per = {};
  list.forEach(x => { const p = per[x.person] = per[x.person] || { sum: 0, open: 0, n: 0 }; p.sum += x.amount; p.n++; if (x.status === 'open') p.open += x.amount; });
  const zl = n => n.toFixed(2).replace('.', ',') + ' zł';
  const fd = ts => Utilities.formatDate(new Date(ts), Session.getScriptTimeZone(), 'dd.MM.yyyy');
  return '<h3>💰 Potrącenia: ' + Utilities.formatDate(new Date(from), Session.getScriptTimeZone(), 'MM.yyyy') + ' (+ nierozliczone wcześniejsze)</h3>' +
    '<table border="1" cellpadding="6" style="border-collapse:collapse;font-size:13px"><tr><th>Kto</th><th>Pozycji</th><th>Razem</th><th>Do potrącenia</th></tr>' +
    Object.keys(per).sort((a, b) => per[b].open - per[a].open).map(k => '<tr><td>' + esc_(k) + '</td><td>' + per[k].n + '</td><td>' + zl(per[k].sum) + '</td><td><b>' + zl(per[k].open) + '</b></td></tr>').join('') + '</table>' +
    '<p><b>Szczegóły:</b></p><table border="1" cellpadding="6" style="border-collapse:collapse;font-size:13px"><tr><th>Data</th><th>Kto</th><th>Kategoria</th><th>Pacjent</th><th>Opis</th><th>Kwota</th><th>Status</th></tr>' +
    list.sort((a, b) => (a.person > b.person ? 1 : a.person < b.person ? -1 : a.date - b.date)).map(x => '<tr><td>' + fd(x.date) + '</td><td>' + esc_(x.person) + '</td><td>' + esc_(x.category) + '</td><td>' + esc_(x.patient) +
      '</td><td>' + esc_(x.description) + '</td><td>' + zl(x.amount) + '</td><td>' + (x.status === 'settled' ? '✅ potrącono' : '<b>do potrącenia</b>') + '</td></tr>').join('') + '</table>';
}

/* ===================== Automatyzacja ===================== */

/** Wyzwalacz co 5 min: najpierw tomografie (Diagdent), potem skrzynka. */
function checkMail() {
  if (!runningAsReception_()) return; // wyzwalacz utworzony z innego konta (np. właściciela) — nie czytamy cudzej poczty
  // tylko jedno sprawdzanie naraz (wyzwalacz co 5 min + otwarta tablica co minutę)
  let lock = null;
  try { lock = LockService.getDocumentLock(); } catch (e) { /* brak */ }
  if (lock && !lock.tryLock(1000)) return;
  const props = PropertiesService.getScriptProperties();
  try {
    try { checkKtEmails(); } catch (e) { logError_('Tomografie (Diagdent)', e); }
    checkInbox();
    props.setProperty('mailOkAt', String(Date.now()));
  } catch (e) {
    logError_('Sprawdzanie poczty', e); // np. dzienny limit Google — widać to na tablicy i w Diagnostyce
  } finally { if (lock) lock.releaseLock(); }
}

/**
 * Wołane przez otwartą tablicę co ok. minutę: na koncie recepcji sprawdza pocztę i telefon
 * (nie częściej niż co 50 s, bez względu na liczbę otwartych ekranów) i zwraca świeże dane.
 */
function checkNow() {
  try {
    const last = Number(PropertiesService.getScriptProperties().getProperty('inboxLastCheck')) || 0;
    if (runningAsReception_() && Date.now() - last > 80 * 1000) checkMail();
  } catch (e) { logError_('checkNow', e); }
  return getData();
}

/**
 * Skrzynka: zbiera nowe wiadomości od pacjentów i systemów rezerwacji do zakładki „📥 Skrzynka”.
 * Źródła: Booksy, ZnanyLekarz, formularz i wiadomości ze strony, maile pacjentów,
 * SMS-y i nieodebrane połączenia z telefonu (MacroDroid wysyła je mailem z tematem „CRM SMS …” / „CRM NIEODEBRANE …”).
 */
function checkInbox() {
  const s = getSettings_();
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  const last = Number(props.getProperty('inboxLastCheck')) || (now - 24 * 36e5);
  const since = last - 10 * 6e4; // zapas na opóźnienia Gmaila / telefonu bez internetu (i na odłożony „Koniec rozmowy”)
  const after = ' after:' + Math.floor(since / 1000);
  const queries = [
    'in:inbox category:primary' + after,
    // bez „in:inbox”: maile CRM z telefonu i systemów liczą się także zarchiwizowane albo przefiltrowane poza Odebrane
    after.trim() + ' (booksy OR znanylekarz OR docplanner OR "Twoje imię" OR "New message from" OR "Nowa wiadomość od" OR subject:CRM)'
  ];
  const boxes = mailboxes_(s);
  const doctors = readDoctors_();
  const ignore = list_(s.inboxIgnore);
  const seen = {};
  readInbox_().forEach(i => { seen[i.msgId] = 1; });
  const fresh = [];
  // jedno wywołanie getMessagesForThreads na wszystkie wątki zamiast osobnego na każdy (dzienny limit Gmaila!)
  const threadsById = {};
  queries.forEach(q => GmailApp.search(q, 0, 50).forEach(th => { threadsById[th.getId()] = th; }));
  const threads = Object.keys(threadsById).map(k => threadsById[k]);
  const msgsPerThread = threads.length ? GmailApp.getMessagesForThreads(threads) : [];
  threads.forEach((th, ti) => (msgsPerThread[ti] || []).forEach(msg => {
    const id = msg.getId();
    if (seen[id]) return;
    seen[id] = 1;
    if (msg.getDate().getTime() < since) return;
    let item = null;
    try { item = classifyMail_(msg, boxes, ignore, doctors); }
    catch (e) { logError_('classify ' + (msg.getSubject() || ''), e); return; } // jeden dziwny mail nie zatrzymuje reszty
    if (!item) return;
    // MacroDroid przy nieodebranym wysyła też „Koniec rozmowy”, czasem kilka sekund PRZED „Nieodebrane”.
    // Świeży koniec rozmowy bierzemy dopiero w następnym sprawdzeniu, gdy wiadomo, czy było nieodebrane.
    if (item.source === 'call_end' && Date.now() - msg.getDate().getTime() < 150 * 1000) return;
    item.id = newId_();
    item.msgId = id;
    item.receivedAt = msg.getDate().getTime();
    item.link = mailLink_(th.getId());
    item.status = 'new';
    fresh.push(item);
  }));

  fresh.sort((a, b) => a.receivedAt - b.receivedAt);
  let changed = { inbox: [], tasks: [] };
  try { changed = processCalls_(fresh); }
  catch (e) {
    // błąd w łączeniu połączeń nie może zablokować zapisu: zapisujemy surowe wpisy
    logError_('processCalls', e);
    fresh.forEach(i => {
      if (i.source === 'call_end') { i.source = 'call_in'; i.kind = 'Rozmowa przychodząca'; }
      if (i.source === 'call_in' || i.source === 'call_out') { i.status = 'log'; i.handledBy = BOT; i.handledAt = i.receivedAt; }
    });
  }

  if (fresh.length || changed.inbox.length || changed.tasks.length) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_INBOX);
      ensureHeaders_(sh, INBOX_HEADERS);
      changed.inbox.forEach(i => writeInboxRow_(sh, i, (changed.orig || {})[i.id], true));
      // pominięte (duplikaty / koniec naszego wychodzącego) zapisujemy jako „dup” — ukryte, ale już nigdy nie przetwarzane ponownie
      fresh.forEach(i => { if (i.drop) i.status = 'dup'; sh.appendRow(inboxToRow_(i)); });
      changed.tasks.forEach(t => upsertTask_(t));
    } finally { lock.releaseLock(); }
  }
  props.setProperty('inboxLastCheck', String(now));
}

/**
 * Rejestr połączeń (MacroDroid: CRM ODEBRANE / CRM WYCHODZĄCE):
 *  - odebrane i wychodzące trafiają do skrzynki jako wpis „log” (nie trzeba ich klikać);
 *  - numer pacjenta z otwartą sprawą → wpis w historii sprawy;
 *  - oddzwonienie lub ponowny dodzwoniony telefon zamyka wcześniejsze „nieodebrane” z tego numeru.
 */
function processCalls_(fresh) {
  const out = { inbox: [], tasks: [] };
  const old = readInbox_();
  out.orig = {}; // wersje sprzed zmian — do scalania przy zapisie (recepcja mogła w tym czasie coś opisać)
  old.forEach(x => { out.orig[x.id] = Object.assign({}, x); });
  const open = readTasks_().filter(t => t.status === 'open');
  const hm = ts => Utilities.formatDate(new Date(ts), Session.getScriptTimeZone(), 'HH:mm');
  const taskMap = {};
  const near = (a, b) => Math.abs(a.receivedAt - b.receivedAt) < 2 * 6e4;
  const same = (a, b) => { const p = digits_(a.phone).slice(-9); return p.length === 9 && p === digits_(b.phone).slice(-9); };
  // Nieodebrane: „Koniec rozmowy”, który MacroDroid wysłał przy tym samym dzwonieniu (czasem kilka sekund WCZEŚNIEJ),
  // zapisany już jako rozmowa przychodząca w poprzednim sprawdzeniu — ukrywamy jako duplikat
  const touch = x => { if (old.indexOf(x) >= 0 && out.inbox.indexOf(x) < 0) out.inbox.push(x); };
  fresh.filter(i => i.source === 'call').forEach(mc => {
    old.filter(x => x.source === 'call_in' && x.status === 'log' && !x.tags && same(x, mc) && near(x, mc)).forEach(x => {
      x.status = 'dup';
      touch(x);
      // ta „rozmowa” była fałszywa — nieodebrane, które zamknęła jako „dodzwonił się”, wracają do oddzwonienia
      old.filter(y => y.source === 'call' && y.status === 'done' && y.handledBy === BOT && y.handledAt === x.receivedAt).forEach(y => {
        y.status = 'new'; y.handledBy = ''; y.handledAt = ''; y.note = '';
        touch(y);
      });
    });
  });
  // Wychodzące, którego mail przyszedł PÓŹNIEJ niż „Koniec rozmowy” (MacroDroid czasem się spóźnia): wcześniej zapisany
  // „Koniec rozmowy” był jako rozmowa przychodząca — to w rzeczywistości koniec tego wychodzącego, ukrywamy duplikat
  fresh.filter(i => i.source === 'call_out').forEach(oc => {
    old.filter(x => x.source === 'call_in' && x.status === 'log' && !x.tags && /^CRM\s+(ROZMOWA|KONIEC)/i.test(x.subject || '') && same(x, oc) &&
      x.receivedAt >= oc.receivedAt - 2 * 6e4 && x.receivedAt <= oc.receivedAt + 3 * 36e5 &&
      // między nimi nie było innego telefonu (połączenia się nie nakładają)
      !old.concat(fresh).some(y => y !== x && y !== oc && /^call/.test(y.source) && y.status !== 'dup' &&
        y.receivedAt > Math.min(oc.receivedAt, x.receivedAt) && y.receivedAt < Math.max(oc.receivedAt, x.receivedAt)))
      .forEach(x => {
        x.status = 'dup';
        touch(x);
        oc.text = 'Połączenie zakończone o ' + hm(Math.max(x.receivedAt, oc.receivedAt));
        // „rozmowa przychodząca” mogła zamknąć nieodebrane jako „dodzwonił się” — teraz zamknie je to wychodzące
        old.filter(y => y.source === 'call' && y.status === 'done' && y.handledBy === BOT && y.handledAt === x.receivedAt).forEach(y => {
          y.status = 'new'; y.handledBy = ''; y.handledAt = ''; y.note = '';
          touch(y);
        });
      });
  });
  // ---- Korespondencja: kolejne maile od jednej osoby (7 dni) i SMS-y z jednego numeru (12 godz.) = JEDNA pozycja
  const fmtD = ts => Utilities.formatDate(new Date(ts), Session.getScriptTimeZone(), 'dd.MM HH:mm');
  const CONV = {
    email: { key: x => String(x.email || '').toLowerCase(), win: 7 * 864e5, stamp: fmtD, max: 2500,
      kind: (head, x, n) => String(x.kind || head.kind).replace(/\s*\(\d+\)$/, '') + ' (' + n + ')' },
    sms: { key: x => (last9_(x).length === 9 ? last9_(x) : ''), win: 12 * 36e5, stamp: hm, max: 1500,
      kind: (head, x, n) => 'SMS od pacjenta (' + n + ')' }
  };
  /** Dopisz wiadomość x do korespondencji head (head = najstarsza pozycja tej osoby). */
  const appendConv = (head, x, c) => {
    const isConv = /^\[[^\]\n]{4,12}\]/.test(head.text || '');
    const n = isConv ? (String(head.text).match(/^\[[^\]\n]{4,12}\]/gm) || []).length : 1;
    head.text = ((isConv ? head.text : '[' + c.stamp(head.receivedAt) + '] ' + (head.text || '')) + '\n[' + c.stamp(x.receivedAt) + '] ' + (x.text || '')).slice(-c.max);
    head.kind = c.kind(head, x, n + 1);
    if (x.subject) head.subject = x.subject;
    if (x.link) head.link = x.link;
    if (x.receivedAt > head.receivedAt) head.receivedAt = x.receivedAt; // „czeka” liczy się od ostatniej wiadomości
    if (!head.phone && x.phone) head.phone = x.phone;
    if (!head.name && x.name) head.name = x.name;
  };
  Object.keys(CONV).forEach(srcName => {
    const c = CONV[srcName];
    // a) porządki: kilka NIEOBSŁUŻONYCH pozycji tej samej osoby, które już są w skrzynce (np. sprzed tej wersji) → jedna
    const groups = {};
    old.filter(x => x.source === srcName && x.status === 'new' && c.key(x)).forEach(x => { (groups[c.key(x)] = groups[c.key(x)] || []).push(x); });
    Object.keys(groups).forEach(k => {
      const list = groups[k].sort((p1, p2) => p1.receivedAt - p2.receivedAt);
      let head = list[0];
      list.slice(1).forEach(x => {
        if (x.receivedAt - head.receivedAt > c.win) { head = x; return; }
        appendConv(head, x, c);
        x.status = 'dup';
        touch(x); touch(head);
      });
    });
    // b) nowe wiadomości dopisują się do ostatniej korespondencji tej osoby; „załatwiona” wraca jako nowa (opis zostaje)
    fresh.filter(i => i.source === srcName && c.key(i)).forEach(x => {
      const prev = old.concat(fresh).filter(y => y !== x && !y.drop && y.status !== 'dup' && y.source === srcName && c.key(y) === c.key(x) &&
        y.receivedAt <= x.receivedAt && x.receivedAt - y.receivedAt < c.win).sort((p1, p2) => p2.receivedAt - p1.receivedAt)[0];
      if (!prev) return;
      appendConv(prev, x, c);
      if (prev.status !== 'new') { prev.status = 'new'; prev.handledBy = ''; prev.handledAt = ''; }
      touch(prev);
      x.drop = true;
    });
  });
  // Kolejne nieodebrane z tego samego numeru (do 12 godz.), zanim ktoś oddzwonił = JEDNA pozycja „Dzwonił(a) 3×: …”
  fresh.filter(i => i.source === 'call' && last9_(i).length === 9).forEach(mc => {
    const prev = old.concat(fresh).filter(x => x !== mc && !x.drop && x.source === 'call' && x.status === 'new' && same(x, mc) &&
      x.receivedAt <= mc.receivedAt && mc.receivedAt - x.receivedAt < 12 * 36e5).sort((a, b) => b.receivedAt - a.receivedAt)[0];
    if (!prev) return;
    const m = String(prev.text || '').match(/(\d+)×:\s*(.*)$/);
    prev.text = 'Dzwonił(a) ' + ((m ? Number(m[1]) : 1) + 1) + '×: ' + (m ? m[2] : hm(prev.receivedAt)) + ', ' + hm(mc.receivedAt);
    prev.urgent = '1';
    touch(prev);
    mc.drop = true;
  });
  fresh.forEach(i => {
    if (i.source === 'call_end') {
      // Koniec rozmowy: jeśli wcześniej (do 3 godz.) było „wychodzące” na ten numer bez zakończenia — to jego koniec
      const e9 = digits_(i.phone).slice(-9);
      const outOpen = e9.length !== 9 ? null : old.concat(fresh).filter(x => x !== i && !x.drop && x.source === 'call_out' &&
        digits_(x.phone).slice(-9) === e9 && x.receivedAt <= i.receivedAt + 2 * 6e4 && x.receivedAt > i.receivedAt - 3 * 36e5 &&
        !/zakończon/i.test(x.text || '')).sort((a, b) => b.receivedAt - a.receivedAt)[0];
      if (outOpen) {
        outOpen.text = 'Połączenie zakończone o ' + hm(i.receivedAt);
        if (old.indexOf(outOpen) >= 0 && out.inbox.indexOf(outOpen) < 0) out.inbox.push(outOpen);
        i.drop = true;
        return;
      }
      i.source = 'call_in'; i.kind = 'Rozmowa przychodząca'; // w przeciwnym razie: odebrana rozmowa przychodząca
    }
    if (i.source !== 'call_in' && i.source !== 'call_out') return;
    i.status = 'log'; i.handledBy = BOT; i.handledAt = i.receivedAt;
    const p9 = digits_(i.phone).slice(-9);
    if (p9.length !== 9) return;
    // „odebrane” / „koniec rozmowy” w ciągu 2 min (przed lub po) od „nieodebranego” z tego numeru to ten sam telefon — pomijamy
    if (i.source === 'call_in' && old.concat(fresh).some(x => x.source === 'call' && same(x, i) && near(x, i))) { i.drop = true; return; }
    const missedAll = old.concat(fresh).filter(x => x.source === 'call' && digits_(x.phone).slice(-9) === p9 && x.receivedAt <= i.receivedAt);
    missedAll.filter(x => x.status === 'new').forEach(x => {
      x.status = 'done'; x.handledBy = BOT; x.handledAt = i.receivedAt;
      x.note = i.source === 'call_out' ? 'Oddzwoniono (połączenie wychodzące ' + hm(i.receivedAt) + ')' : 'Pacjent dodzwonił się ponownie (' + hm(i.receivedAt) + ')';
      if (old.indexOf(x) >= 0) out.inbox.push(x);
    });
    const t = taskMap[p9] || open.filter(x => digits_(x.phone).slice(-9) === p9)[0];
    if (t) {
      taskMap[p9] = t;
      t.history.push({ t: i.receivedAt, who: BOT, text: (i.source === 'call_in' ? '📲 Rozmowa przychodząca' : '📤 Połączenie wychodzące') + ' o ' + hm(i.receivedAt) });
      i.taskId = t.id;
    }
  });
  out.tasks = Object.keys(taskMap).map(k => taskMap[k]);
  return out;
}

/** Tylko nowa część maila — bez cytowanej wcześniejszej korespondencji. */
function stripQuoted_(raw) {
  const t = String(raw || '').replace(/\r/g, '');
  const marks = [
    /\n\s*_{8,}/,                                         // Outlook: linia ________
    /\n\s*-{3,}\s*(Original Message|Wiadomość oryginalna|Oryginalna wiadomość)/i,
    /\n\s*(Od|From):\s.+\n\s*(Wysłane|Wysłano|Sent|Data|Date):/i, // nagłówek cytatu Outlooka
    /\n[^\n]{0,160}(napisał\(a\)|napisał|napisała|pisze|wrote):\s*(\n|$)/i, // Gmail: „… napisał(a):”, „On … wrote:”
    /\n\s*>/                                              // linie cytatu „>”
  ];
  let cut = t.length;
  marks.forEach(re => { const m = t.match(re); if (m && m.index < cut) cut = m.index; });
  const out = t.slice(0, cut).trim();
  return out || t.trim();
}

function last9_(i) { return digits_(i.phone).slice(-9); }

function logError_(where, e) {
  const msg = new Date().toISOString() + ' ' + where + ': ' + (e && e.message ? e.message : e);
  try {
    const pr = PropertiesService.getScriptProperties();
    pr.setProperty('lastError', msg.slice(0, 500));
    pr.setProperty('lastErrorAt', String(Date.now()));
  } catch (x) { /* brak */ }
  try { console.error(msg); } catch (x) { /* brak */ }
}

/**
 * Menu „🔎 Diagnostyka telefonów”: czy maile CRM z MacroDroid docierają i czy tablica je zapisała.
 * Wynik (okienko) można sfotografować i wysłać.
 */
function diagnoseCalls() {
  const props = PropertiesService.getScriptProperties();
  const last = Number(props.getProperty('inboxLastCheck')) || 0;
  const fmtD = ts => ts ? Utilities.formatDate(new Date(ts), Session.getScriptTimeZone(), 'dd.MM HH:mm:ss') : '—';
  const lines = [];
  let runner = '';
  try { runner = Session.getEffectiveUser().getEmail(); } catch (e) { /* brak */ }
  lines.push('Wersja Kod.gs: ' + APP_VERSION);
  lines.push('Konto: ' + runner + (runningAsReception_() ? ' (OK, recepcja)' : ' (UWAGA: to nie konto recepcji!)'));
  lines.push('Ostatnie sprawdzenie poczty: ' + fmtD(last) + ' · ostatnie UDANE: ' + fmtD(Number(props.getProperty('mailOkAt')) || 0));
  const trig = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  lines.push('Wyzwalacze tego konta: ' + (trig.length ? trig.join(', ') : 'BRAK — uruchom setup z konta recepcji'));
  lines.push('Ostatni błąd: ' + (props.getProperty('lastError') || 'brak'));
  const saved = {};
  readInbox_().forEach(i => { saved[i.msgId] = i; });
  const msgs = [];
  GmailApp.search('subject:CRM newer_than:2d', 0, 30).forEach(th => th.getMessages().forEach(m => {
    if (/^CRM\s/i.test(m.getSubject() || '')) msgs.push(m);
  }));
  msgs.sort((a, b) => b.getDate() - a.getDate());
  lines.push('');
  lines.push('Maile CRM z telefonu (2 dni): ' + msgs.length);
  msgs.slice(0, 15).forEach(m => {
    const it = saved[m.getId()];
    lines.push('• ' + fmtD(m.getDate().getTime()) + '  ' + m.getSubject() + '  →  ' +
      (it ? (it.status === 'dup' ? 'pominięty (duplikat / połączony z innym)' : 'na tablicy (' + it.source + ', ' + it.status + ')') : (m.getDate().getTime() > last ? 'czeka na następne sprawdzenie' : 'pominięty (duplikat / połączony)')));
  });
  if (!msgs.length) lines.push('Brak maili „CRM” w Gmailu → problem po stronie telefonu (MacroDroid, bateria, konto e-mail).');
  const msg = lines.join('\n');
  try { SpreadsheetApp.getUi().alert('Diagnostyka telefonów', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { Logger.log(msg); }
  return msg;
}

/** Rozpoznaj, skąd jest wiadomość, i wyciągnij pacjenta, telefon i najważniejsze informacje. null = pomiń. */
function classifyMail_(msg, boxes, ignore, doctors) {
  const it = classifyRaw_(msg, boxes, ignore);
  if (it && doctors && doctors.length && it.source !== 'sms' && it.source !== 'call') {
    it.doctor = resolveDoctor_(it.doctor, (msg.getSubject() || '') + ' ' + (msg.getPlainBody() || htmlToText_(msg.getBody())), doctors);
  }
  return it;
}

/** Normalizacja do porównań: małe litery, bez polskich znaków i interpunkcji. */
function normText_(s) {
  return ' ' + String(s || '').toLowerCase().replace(/ł/g, 'l').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, ' ').trim() + ' ';
}

/**
 * Do którego lekarza jest wizyta. Szukamy nazw z arkusza „Lekarze” (kolumna A i „Inne nazwy”):
 * najpierw w polu znalezionym w mailu (np. „pracownik: Oliwia”), potem w całej treści maila.
 */
function resolveDoctor_(found, text, doctors) {
  const names = d => [d.name].concat(d.aliases || [])
    .map(a => normText_(a).replace(/ (dr|lek|dent|n|med|stom|hig|mgr) /g, ' ').replace(/\s+/g, ' '))
    .filter(a => a.trim().length >= 4);
  if (found) {
    const f = normText_(found);
    const d = doctors.filter(x => names(x).some(a => f === a || f.indexOf(a) >= 0 || a.indexOf(f) >= 0))[0];
    if (d) return d.name;
  }
  // W całej treści szukamy tylko pełnych nazw (min. 2 słowa), żeby „Piotr” pacjenta nie dał lekarza Piotra
  const t = normText_(text);
  const d = doctors.filter(x => names(x).some(a => a.trim().split(' ').length >= 2 && t.indexOf(a) >= 0))[0];
  return d ? d.name : (found || '');
}

function classifyRaw_(msg, boxes, ignore) {
  const clinic = boxes.map(b => b.email);
  const from = msg.getFrom() || '';
  const fromL = from.toLowerCase();
  const subject = msg.getSubject() || '';
  const subjL = subject.toLowerCase();
  const raw = String(msg.getPlainBody() || htmlToText_(msg.getBody()) || '').replace(/\r/g, '');
  const flat = raw.replace(/\s+/g, ' ').trim();
  const to = ((msg.getTo() || '') + ' ' + (msg.getCc() || '')).toLowerCase();
  const box = boxes.filter(b => to.indexOf(b.email) >= 0)[0];
  const it = {
    source: 'email', kind: '', name: '', phone: '', email: '', subject: subject, text: '', urgent: '',
    mailbox: box ? box.label : '', when: '', service: '', doctor: ''
  };

  // SMS i połączenia z telefonu (MacroDroid)
  let m = subject.match(/^CRM\s+(SMS|NIEODEBRANE|ODEBRANE|ROZMOWA|KONIEC|WYCHODZ\S*)\s*(.*)$/i);
  if (m) {
    const rest = m[2].trim();
    const ph = rest.match(/\+?[\d\s-]{6,}/);
    it.phone = ph ? ph[0].trim() : '';
    it.name = (ph ? rest.replace(ph[0], '') : rest).replace(/[\[\]()]/g, '').trim();
    const kind = m[1].toUpperCase();
    if (kind === 'SMS') {
      if (digits_(it.phone).length < 9) return null; // SMS-y serwisowe (Play, kody, reklamy)
      it.source = 'sms'; it.kind = 'SMS od pacjenta';
      let body = /^\s*(\[?sms_message\]?|przychodząca wiadomość sms)\s*$/i.test(flat) ? '' : flat;
      // w temacie zamiast nazwy kontaktu jest treść SMS-a (długi tekst, zdanie) → to jest wiadomość, nie imię
      if (it.name && (it.name.split(/\s+/).length > 4 || /[?!.,:;]/.test(it.name))) {
        body = body ? it.name + ' ' + body : it.name;
        it.name = '';
      }
      it.text = body.slice(0, 1000);
    } else if (kind === 'ROZMOWA' || kind === 'KONIEC') {
      // „Koniec rozmowy” bez kierunku — processCalls_ rozpozna: koniec wychodzącego albo rozmowa przychodząca
      it.source = 'call_end'; it.kind = 'Koniec rozmowy';
    } else if (kind === 'ODEBRANE') {
      it.source = 'call_in'; it.kind = 'Rozmowa przychodząca';
    } else if (kind.indexOf('WYCHODZ') === 0) {
      it.source = 'call_out'; it.kind = 'Połączenie wychodzące';
    } else {
      it.source = 'call'; it.kind = 'Nieodebrane połączenie — oddzwonić'; it.urgent = '1';
      if (!digits_(it.phone)) it.name = it.name || 'Numer zastrzeżony';
    }
    return it;
  }

  if (clinic.some(e => fromL.indexOf(e) >= 0)) return null; // nasze własne wysłane maile
  if (ignore.some(w => fromL.indexOf(w) >= 0 || subjL.indexOf(w) >= 0)) return null;

  // Booksy: „Anna Kowalska: nowa rezerwacja piątek, 27 listopada 2026 16:15”
  if (fromL.indexOf('booksy') >= 0 || /booksy/i.test(flat)) {
    it.source = 'booksy';
    // opinie / recenzje i inne powiadomienia Booksy dla firmy — informacja, nie pacjent do obsłużenia
    if (/recenzj|opini|ocen[aęy]|review/i.test(subjL)) {
      it.kind = 'Booksy: nowa opinia o gabinecie';
      it.name = (raw.match(/(?:[Kk]lient|[Aa]utor|[Oo]d)\s*:?\s*([A-ZĄĆĘŁŃÓŚŹŻ][^\n,]{2,40})/) || [])[1] || 'Booksy — opinia';
      it.text = flat.slice(0, 500);
      return it;
    }
    it.name = subject.indexOf(':') > 0 ? subject.split(':')[0].trim() : displayName_(from);
    const when = subject.split(':').slice(1).join(':').replace(/^\s*(nowa\s+)?\S*\s*/i, '').trim();
    const pending = /oczekuje na potwierdzenie/i.test(flat);
    if (/odwoła|anulowa/i.test(subjL)) it.kind = 'Booksy: odwołanie wizyty';
    else if (/zmian|przełoż|przesun/i.test(subjL)) it.kind = 'Booksy: zmiana terminu';
    else if (/rezerwacj/i.test(subjL)) it.kind = pending ? 'Booksy: nowa rezerwacja — POTWIERDŹ' : 'Booksy: nowa rezerwacja';
    else it.kind = 'Booksy: ' + subject;
    if (pending) it.urgent = '1';
    it.phone = findPhone_(flat);
    it.email = findEmail_(flat, ['booksy']);
    const service = flat.match(/([A-ZĄĆĘŁŃÓŚŹŻ][^.!?]{3,90}?)\s+(\d+,\d{2}\s*zł)/);
    const worker = raw.match(/pracownik:\s*([^\n,]+)/i);
    const range = flat.match(/\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2}/);
    it.when = (when || (subject.match(/\d{1,2}\s+\S+\s+\d{4}\s+\d{1,2}:\d{2}/) || [''])[0]) + (range ? ' (' + range[0].replace(/\s/g, '') + ')' : '');
    it.service = service ? service[1].trim() + ', ' + service[2] : '';
    it.doctor = worker ? worker[1].trim() : '';
    return it;
  }

  // ZnanyLekarz: „❌ Julia Kowalczyk odwołał(a) wizytę umówioną na sobota 14.11.2026 o 10:00”
  if (/znanylekarz|docplanner/i.test(fromL) || /znanylekarz/i.test(flat)) {
    it.source = 'znanylekarz';
    const clean = subject.replace(/^[^A-Za-zĄĆĘŁŃÓŚŹŻąćęłńóśźż]+/, '');
    // Imię: najpierw z bloku „Pacjent” w treści, potem z tematu („… umówiona przez Jan Kowalski …” albo „Jan Kowalski odwołał(a) …”)
    const fromBody = raw.match(/Pacjent\s*\n\s*([^\n(+]+?)\s*(\(|\n|\+)/);
    const viaPrzez = subject.match(/przez\s+([A-ZĄĆĘŁŃÓŚŹŻ][^\s,]*(?:\s+[A-ZĄĆĘŁŃÓŚŹŻ][^\s,]*){0,3}?)(?=\s+(?:na|w|dnia|o)\s|\s*[,(–-]|$)/);
    it.name = (fromBody && fromBody[1].trim()) || (viaPrzez && viaPrzez[1].trim()) ||
      clean.split(/\s+(odwołał|umówił|zmienił|przełożył|przesunął|wysłał|napisał|zostawił|dodał|ma pytanie|zadał)/i)[0].trim();
    if (/odwoła/i.test(subjL)) it.kind = 'ZnanyLekarz: odwołanie wizyty';
    else if (/umówił|nowa wizyta|zarezerwowa/i.test(subjL)) it.kind = 'ZnanyLekarz: nowa wizyta';
    else if (/zmienił|przełożył|przesun/i.test(subjL)) it.kind = 'ZnanyLekarz: zmiana terminu';
    else if (/wiadomoś|pytani/i.test(subjL)) { it.kind = 'ZnanyLekarz: wiadomość od pacjenta'; it.urgent = '1'; }
    else it.kind = 'ZnanyLekarz: ' + subject.replace(/^[^A-Za-zĄĆĘŁŃÓŚŹŻ]+/, '');
    it.phone = findPhone_(flat);
    it.email = findEmail_(flat, ['znanylekarz', 'docplanner']);
    const when = subject.match(/\d{1,2}\.\d{1,2}\.\d{4}\s+o\s+\d{1,2}:\d{2}/) || flat.match(/\d{1,2}\s+\S+\s+\d{4}\s+o\s+\d{1,2}:\d{2}/);
    const service = raw.match(/([A-ZĄĆĘŁŃÓŚŹŻ][^()\n]{3,90}?\(\d+\s*min\))/);
    it.when = when ? when[0] : '';
    it.service = service ? service[1].trim() : '';
    it.doctor = findDoctor_(flat);
    if (/wiadomoś|pytani/i.test(it.kind)) it.text = flat.slice(0, 1000);
    return it;
  }

  // Formularz na stronie: „Twoje imię: Anna / Twój numer telefonu: 888…”
  m = flat.match(/Twoje imię:\s*(.+?)\s+Twój numer telefonu:\s*([+\d][\d\s-]{6,})/i);
  if (m) {
    it.source = 'www_form'; it.kind = 'Formularz na stronie — oddzwonić'; it.urgent = '1';
    it.name = m[1].trim(); it.phone = m[2].trim();
    formFields_(it, raw);
    it.text = flat.replace(m[0], '').trim().slice(0, 500);
    return it;
  }

  // Wiadomość ze strony: „New message from Anna (Nowa wiadomość od Anny)” / „-Anna ( 888… )”
  if (/new message from|nowa wiadomość od/i.test(subject)) {
    it.source = 'www_msg'; it.kind = 'Wiadomość ze strony — oddzwonić'; it.urgent = '1';
    const n = subject.match(/new message from\s+(.+?)(\s*\(|$)/i);
    it.name = n ? n[1].trim() : displayName_(from);
    it.phone = findPhone_(flat);
    it.email = findEmail_(flat, clinic);
    formFields_(it, raw);
    it.text = flat.slice(0, 1000);
    return it;
  }

  // WeTransfer: pacjent przesyła zdjęcia RTG / tomografię (link wygasa po kilku dniach!)
  if (/wetransfer/i.test(fromL) || /we\.tl\//i.test(flat)) {
    // potwierdzenia pobrania i przypomnienia o NASZYCH wysłanych transferach — pomijamy
    if (/pobran|downloaded|został[oa]? pobrane|wygas|expire|you sent|wysłan[ey] przez ciebie|twój transfer/i.test(subjL)) return null;
    it.source = 'wetransfer'; it.urgent = '1';
    it.kind = 'WeTransfer: pacjent przesłał pliki (RTG / tomografia) — pobrać';
    const title = subject.replace(/\s+(sent successfully to|sent you|przesłał\(a\)|przesłał|przesłała|wysłał|wysłała).*$/i, '').replace(/^\W+/, '').trim();
    it.name = title.replace(/\s+(rtg|kt|ct|cbct|tomografi\S*|zdj[eę]ci\S*|pantomogram\S*|pliki?)$/i, '').trim() || displayName_(from);
    it.email = findEmail_(subject + ' ' + flat, ['wetransfer'].concat(clinic));
    const link = flat.match(/https?:\/\/we\.tl\/\S+/i);
    const exp = flat.match(/(Wygasa|Expires(?: on)?|Link wygaśnie)\s*:?\s*([^.·]{4,40}\d{4})/i);
    const size = flat.match(/\d+\s*(element|plik|item|file)\S*,?\s*(łącznie\s*)?[\d,.]+\s*[MGK]B/i);
    it.when = exp ? 'link ważny do: ' + exp[2].trim() : '';
    it.service = size ? size[0] : '';
    it.text = link ? 'Link: ' + link[0] : flat.slice(0, 300);
    return it;
  }

  // Zwykły mail (pacjent pisze bezpośrednio). Pomijamy newslettery, reklamy i powiadomienia systemów.
  if (BUILTIN_IGNORE.some(w => fromL.indexOf(w) >= 0 || subjL.indexOf(w) >= 0)) return null;
  let unsub = '';
  try { unsub = msg.getHeader('List-Unsubscribe') || ''; } catch (e) { /* brak nagłówka */ }
  if (unsub) return null; // ma link „wypisz się” = mailing / reklama, nie pacjent

  it.kind = 'E-mail: ' + (subject || '(bez tematu)');
  it.name = displayName_(from);
  it.email = (from.match(/[^\s<>"]+@[^\s<>"]+/) || [''])[0].toLowerCase();
  it.phone = findPhone_(flat);
  it.text = stripQuoted_(raw).replace(/\s+/g, ' ').trim().slice(0, 1000);
  return it;
}

/** Pola z formularza strony, jeśli formularz je ma (termin, usługa, lekarz). */
function formFields_(it, raw) {
  const f = re => { const m = String(raw).match(re); return m ? m[1].trim() : ''; };
  it.service = it.service || f(/(?:Usługa|Zabieg|Rodzaj wizyty|Temat)\s*:\s*(.+)/i);
  it.when = it.when || f(/(?:Termin|Data wizyty|Preferowany termin|Data)\s*:\s*(.+)/i);
  it.doctor = it.doctor || f(/(?:Lekarz|Specjalista|Do kogo)\s*:\s*(.+)/i);
}

/** „lek. dent. Anna Nowak”, „dr n. med. Jan Kowalski”, „Lekarz: …” */
function findDoctor_(text) {
  const m = String(text).match(/(?:lek\.\s*dent\.|lek\.|dr\.?\s*(?:n\.\s*med\.)?|lekarz:|specjalista:)\s*([A-ZĄĆĘŁŃÓŚŹŻ][a-ząćęłńóśźż]+(?:[\s-]+[A-ZĄĆĘŁŃÓŚŹŻ][a-ząćęłńóśźż]+)?)/);
  return m ? m[1].trim() : '';
}

/** „polishdent.pl@gmail.com=PL, dentonia.pl@gmail.com=WRO” → [{email, label}] */
function mailboxes_(s) {
  return list_(s.mailboxes || s.clinicEmails).map(x => {
    const p = x.split('=');
    return { email: p[0].trim(), label: (p[1] || p[0].split('@')[0]).trim().toUpperCase() };
  });
}

function displayName_(from) {
  const m = String(from).match(/^\s*"?([^"<]+?)"?\s*</);
  return m ? m[1].trim() : String(from).replace(/[<>]/g, '').trim();
}

function findPhone_(text) {
  // bez linków, adresów e-mail i długich numerów (ID rezerwacji / firmy w Booksy, numery zamówień)
  const t = String(text).replace(/(https?:\/\/|www\.)\S+/gi, ' ').replace(/\S+@\S+/g, ' ')
    .replace(/\b(id|nr rezerwacji|numer rezerwacji|rezerwacja nr|nip|regon|krs|kod)\s*[:#]?\s*\d+/gi, ' ');
  const re = /(\+48[\s-]?)?(?<![\d\/=#-])\d{3}[\s-]?\d{3}[\s-]?\d{3}(?![\d\/])/;
  // najpierw numer z opisem („tel.”, „telefon”, „nr tel”) albo z +48, dopiero potem dowolny 9-cyfrowy
  const lab = t.match(new RegExp('(?:tel\\.?|telefon\\S*|numer telefonu|nr tel\\.?|kom\\.?)\\s*:?\\s*(' + re.source + ')', 'i'));
  if (lab) return lab[1].trim();
  const plus = t.match(/\+48[\s-]?\d{3}[\s-]?\d{3}[\s-]?\d{3}(?!\d)/);
  if (plus) return plus[0].trim();
  const m = t.match(re);
  return m ? m[0].trim() : '';
}

function findEmail_(text, skip) {
  const all = String(text).match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g) || [];
  return (all.filter(e => !(skip || []).some(w => e.toLowerCase().indexOf(w) >= 0))[0] || '').toLowerCase();
}

function digits_(s) { return String(s || '').replace(/\D/g, ''); }

function list_(s) { return String(s || '').toLowerCase().split(',').map(x => x.trim()).filter(Boolean); }

function mailLink_(threadId) {
  let user = '';
  try { user = Session.getEffectiveUser().getEmail(); } catch (e) { /* brak */ }
  return 'https://mail.google.com/mail/' + (user ? '?authuser=' + encodeURIComponent(user) : 'u/0/') + '#all/' + threadId;
}

/**
 * Co 15 min: szuka nowych maili Diagdent „Nowe badanie w systemie Portal Lekarza”.
 * Z treści „…pojawiło się już badanie <BADANIE> dla pacjenta <IMIĘ NAZWISKO> (<DATA UR.>).”
 * wyciąga pacjenta. Jeśli jest otwarta sprawa tomografii tego pacjenta — przenosi ją na etap
 * „Tomografia gotowa — pokazać lekarzowi”. Jeśli nie — tworzy nową sprawę z imieniem z maila.
 */
function checkKtEmails() {
  const s = getSettings_();
  if (!s.ktEmailQuery) return;
  const label = GmailApp.getUserLabelByName(KT_LABEL) || GmailApp.createLabel(KT_LABEL);
  const threads = GmailApp.search('(' + s.ktEmailQuery + ') -label:' + KT_LABEL, 0, 30);

  const maxAge = (Number(s.ktMaxAgeDays) || 3) * 864e5;
  const ktMsgs = threads.length ? GmailApp.getMessagesForThreads(threads) : [];
  threads.forEach((th, ti) => {
    (ktMsgs[ti] || []).forEach(msg => {
      // stare powiadomienia (sprzed uruchomienia tablicy) pomijamy — inaczej zasypałyby tablicę
      if (Date.now() - msg.getDate().getTime() > maxAge) return;
      const subject = msg.getSubject() || '';
      const body = msg.getPlainBody() || '';
      const info = parseStudyEmail_(body) || parseStudyEmail_(htmlToText_(msg.getBody()));
      const link = mailLink_(th.getId());
      const now = Date.now();
      const stageIdx = 1; // „Tomografia gotowa — pokazać lekarzowi”
      const openKt = readTasks_().filter(t => t.status === 'open' && t.type === 'kt');
      const match = info ? matchPatient_(openKt, info.name) : matchPatientInText_(openKt, subject + ' ' + body);
      const what = info ? info.study + (info.birth ? ' (ur. ' + info.birth + ')' : '') : '„' + subject + '”';

      if (match) {
        match.stage = stageIdx;
        match.dueAt = now + TYPES.kt.stages[stageIdx].due * 36e5;
        match.updatedAt = now;
        match.updatedBy = BOT;
        match.history.push({ t: now, who: BOT, text: '📩 Przyszedł mail: badanie gotowe — ' + what + '. Pokaż lekarzowi. ' + link });
        lockedUpsert_(match);
      } else {
        lockedUpsert_({
          id: newId_(), createdAt: msg.getDate().getTime(), createdBy: BOT, type: 'kt',
          patient: info ? info.name : '❓ Ustalić pacjenta', phone: '', channel: 'E-mail', doctor: '',
          purpose: 'Gotowe badanie w Portalu Lekarza: ' + what + '. Pokazać lekarzowi i uzyskać odpowiedź: kiedy i na ile czasu umówić pacjenta.' +
            (info ? ' Uzupełnij telefon i lekarza.' : ' Nie udało się odczytać pacjenta z maila — sprawdź mail.'),
          stage: stageIdx, dueAt: now + 2 * 36e5, status: 'open', updatedAt: now, updatedBy: BOT,
          closedAt: '', source: 'email',
          history: [{ t: now, who: BOT, text: '📩 Utworzono z maila: ' + what + ' ' + link }]
        });
      }
    });
    th.addLabel(label);
  });
}

function lockedUpsert_(task) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { upsertTask_(task); } finally { lock.releaseLock(); }
}

/**
 * Porządki (menu): zamyka sprawy tomografii utworzone automatycznie ze STARYCH maili Diagdent
 * (mail starszy niż ktMaxAgeDays dni) i nieruszane przez recepcję. Sprawy, w których ktoś coś zrobił, zostają.
 */
function cleanupOldKt() {
  const s = getSettings_();
  const maxAge = (Number(s.ktMaxAgeDays) || 3) * 864e5;
  const now = Date.now();
  let closed = 0, kept = 0, fixed = 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    readTasks_().forEach(t => {
      // poprawka opisów z wcześniejszej wersji („w systemie Portal Lekarza DIAGDENT [image…] Szanowni Państwo…”)
      if (t.type === 'kt' && t.createdBy === BOT) {
        const tidy = x => String(x || '').replace(/(:|—)\s*w systemie Portal Lekarza[\s\S]*?pojawiło się już badanie\s+/i, '$1 ');
        const p0 = t.purpose, h0 = JSON.stringify(t.history);
        t.purpose = tidy(t.purpose);
        (t.history || []).forEach(h => { h.text = tidy(h.text); });
        if (t.purpose !== p0 || JSON.stringify(t.history) !== h0) { upsertTask_(t, true); fixed++; }
      }
      if (t.status !== 'open' || t.type !== 'kt' || t.createdBy !== BOT) return;
      if ((t.history || []).some(h => h.who && h.who !== BOT)) { kept++; return; }
      const m = (t.history || []).map(h => String(h.text).match(/#all\/([0-9a-zA-Z]+)/)).filter(Boolean)[0];
      let mailDate = 0;
      try { if (m) mailDate = GmailApp.getThreadById(m[1]).getLastMessageDate().getTime(); } catch (e) { /* mail usunięty */ }
      if (mailDate && now - mailDate <= maxAge) { kept++; return; }
      t.status = 'cancelled'; t.closedAt = now; t.dueAt = '';
      t.history.push({ t: now, who: BOT, text: '🧹 Zamknięto automatycznie: stare powiadomienie Diagdent sprzed uruchomienia tablicy' +
        (mailDate ? ' (mail z ' + Utilities.formatDate(new Date(mailDate), Session.getScriptTimeZone(), 'dd.MM.yyyy') + ')' : '') });
      upsertTask_(t);
      closed++;
    });
  } finally { lock.releaseLock(); }
  const msg = 'Poprawiono opisy: ' + fixed + '. Zamknięto ' + closed + ' starych spraw tomografii z maili. Zostawiono ' + kept + ' (nowe albo już ruszone przez recepcję). Zamknięte są w „Archiwum” na tablicy.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return msg;
}

/**
 * Porządki: sprawy „Nowe zapytanie”, które powstały z opisu rozmowy (wcześniej przypomnienie zaznaczało się samo
 * przy „Oddzwonić” / „Zastanowi się”), i których nikt potem nie ruszał. Zamykamy je jako „bez realizacji” —
 * są w „Archiwum” i można je przywrócić przyciskiem „♻️ Przywróć do pracy”.
 */
function cleanupCallTasks() {
  const now = Date.now();
  const isAuto = h => h.who === BOT || /^📅 Przypomnienie/.test(String(h.text)) || /^🆕 Utworzono z rozmowy/.test(String(h.text));
  const list = readTasks_().filter(t => t.status === 'open' && t.type === 'lead' && (t.history || []).length &&
    /^🆕 Utworzono z rozmowy/.test(String(t.history[0].text)) && (t.history || []).every(isAuto));
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { /* bez okienek */ }
  if (!list.length) { const m0 = 'Brak takich spraw — nic do zamknięcia.'; if (ui) ui.alert(m0); return m0; }
  if (ui) {
    const names = list.slice(0, 25).map(t => '• ' + t.patient + ' — ' + String(t.purpose || '').slice(0, 60)).join('\n');
    const ans = ui.alert('Zamknąć ' + list.length + ' spraw z opisu rozmów?',
      'Sprawy, które powstały z opisu rozmowy i których nikt potem nie ruszał:\n\n' + names + (list.length > 25 ? '\n… i ' + (list.length - 25) + ' więcej' : '') +
      '\n\nTrafią do „Archiwum” (można je przywrócić).', ui.ButtonSet.YES_NO);
    if (ans !== ui.Button.YES) return 'Anulowano';
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    list.forEach(t => {
      t.status = 'cancelled'; t.closedAt = now; t.dueAt = '';
      t.history.push({ t: now, who: BOT, text: '🧹 Zamknięto porządkowaniem: sprawa utworzona z opisu rozmowy, bez dalszych działań' });
      upsertTask_(t);
    });
  } finally { lock.releaseLock(); }
  const msg = 'Zamknięto ' + list.length + ' spraw. Są w „Archiwum” na tablicy — w razie potrzeby „♻️ Przywróć do pracy”.';
  if (ui) ui.alert(msg);
  return msg;
}

/** „…badanie Tomografia szczęki i żuchwy dla pacjenta Jan Kowalski (02.10.1969).” */
function parseStudyEmail_(text) {
  const t = String(text || '').replace(/[*_]/g, '').replace(/\s+/g, ' ');
  // ostatnie „badanie …” przed „dla pacjenta” (temat „Nowe badanie w systemie…” też zawiera słowo „badanie”)
  const m = t.match(/badanie\s+((?:(?!badanie)[\s\S]){3,120}?)\s+dla pacjent(?:a|ki)\s+(.+?)\s*\((\d{1,2}[.\-\/]\d{1,2}[.\-\/]\d{2,4})\)/i);
  if (!m) return null;
  return { study: m[1].trim(), name: m[2].trim(), birth: m[3] };
}

function htmlToText_(html) {
  return String(html || '').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&');
}

/** Normalizacja: małe litery, bez polskich znaków (Łukasz = lukasz). */
function tokens_(s) {
  return String(s || '').toLowerCase().replace(/ł/g, 'l').normalize('NFD').replace(/[̀-ͯ]/g, '')
    .split(/[^a-zа-яіїєґ0-9]+/i).filter(w => w.length >= 3);
}

/** Dopasuj sprawę po imieniu i nazwisku z maila (kolejność słów dowolna). Tylko jednoznaczne trafienie. */
function matchPatient_(tasks, name) {
  const nt = tokens_(name);
  let c = tasks.filter(t => { const pt = tokens_(t.patient); return pt.length && pt.every(p => nt.indexOf(p) >= 0); });
  if (c.length === 1) return c[0];
  if (!c.length) {
    c = tasks.filter(t => tokens_(t.patient).some(p => nt.indexOf(p) >= 0));
    if (c.length === 1) return c[0];
  }
  return null;
}

/** Zapasowe dopasowanie, gdy format maila się zmieni: wszystkie słowa nazwiska pacjenta są w treści. */
function matchPatientInText_(tasks, text) {
  const tt = tokens_(text);
  const c = tasks.filter(t => { const pt = tokens_(t.patient); return pt.length && pt.every(p => tt.indexOf(p) >= 0); });
  return c.length === 1 ? c[0] : null;
}

/** Codziennie rano: raport dla właściciela o zaległych i „zawieszonych” sprawach. */
/** Raport: długi pacjentów (niezapłacone), najpierw po terminie. */
function patientDebtsHtml_(now) {
  let list = [];
  try { list = readDebts_().filter(d => d.kind === 'patient' && d.status === 'open'); } catch (e) { return ''; }
  if (!list.length) return '<h3>🧾 Długi pacjentów — brak 👍</h3>';
  const fmtD = ts => ts ? Utilities.formatDate(new Date(ts), Session.getScriptTimeZone(), 'dd.MM.yyyy') : '—';
  list.sort((a, b) => (a.dueAt || 9e15) - (b.dueAt || 9e15));
  const sum = list.reduce((x, d) => x + d.amount, 0), late = list.filter(d => d.dueAt && d.dueAt < now);
  return '<h3>🧾 Długi pacjentów — ' + list.length + ' (razem ' + sum.toFixed(2).replace('.', ',') + ' zł' + (late.length ? ', po terminie: <span style="color:#c62828">' + late.length + '</span>' : '') + ')</h3>' +
    '<table border="1" cellpadding="6" style="border-collapse:collapse;font-size:13px"><tr><th>Pacjent</th><th>Telefon</th><th>Za co</th><th>Lekarz</th><th>Kwota</th><th>Termin</th></tr>' +
    list.map(d => '<tr><td><b>' + esc_(d.patient) + '</b></td><td>' + esc_(d.phone) + '</td><td>' + esc_(d.description) + '</td><td>' + esc_(d.person) + '</td><td>' +
      d.amount.toFixed(2).replace('.', ',') + ' zł</td><td' + (d.dueAt && d.dueAt < now ? ' style="color:#c62828"' : '') + '>' + fmtD(d.dueAt) + '</td></tr>').join('') + '</table>';
}

function dailyReport() {
  if (!runningAsReception_()) return; // raport wysyła tylko wyzwalacz konta recepcji (bez duplikatów)
  const s = getSettings_();
  if (!s.ownerEmail) return;
  const now = Date.now();
  const staleMs = (Number(s.staleHours) || 48) * 36e5;
  const all = readTasks_();
  const open = all.filter(t => t.status === 'open');
  const overdue = open.filter(t => t.dueAt && t.dueAt < now);
  const stale = open.filter(t => (!t.dueAt || t.dueAt < now) && now - (t.updatedAt || t.createdAt) > staleMs);
  const weekAgo = now - 7 * 864e5;
  const closedWeek = all.filter(t => t.status !== 'open' && (t.closedAt || 0) > weekAgo);

  const row = t => '<tr><td>' + esc_(TYPES[t.type] ? TYPES[t.type].icon + ' ' + TYPES[t.type].label : t.type) +
    '</td><td><b>' + esc_(t.patient) + '</b></td><td>' + esc_(stageName_(t)) + '</td><td>' + esc_(t.purpose) +
    '</td><td>' + Math.floor((now - (t.updatedAt || t.createdAt)) / 36e5) + ' godz. temu (' + esc_(t.updatedBy || t.createdBy) + ')</td></tr>';
  const table = (title, list) => list.length
    ? '<h3>' + title + ' — ' + list.length + '</h3><table border="1" cellpadding="6" style="border-collapse:collapse;font-size:13px">' +
      '<tr><th>Typ</th><th>Pacjent</th><th>Etap</th><th>O co chodzi</th><th>Ostatni ruch</th></tr>' + list.map(row).join('') + '</table>'
    : '<h3>' + title + ' — brak 👍</h3>';

  const html = '<div style="font-family:Arial,sans-serif">' +
    '<p>Otwartych spraw: <b>' + open.length + '</b>, zaległych: <b style="color:#c62828">' + overdue.length +
    '</b>, bez ruchu ponad ' + (s.staleHours || 48) + ' godz.: <b>' + stale.length + '</b>, zamknięto w 7 dni: <b>' + closedWeek.length + '</b>.</p>' +
    table('⏰ Zaległe', overdue) + table('🧊 Zawieszone bez ruchu', stale) +
    questionsHtml_(open) + patientDebtsHtml_(now) +
    '<p><a href="' + ScriptApp.getService().getUrl() + '">Otwórz tablicę</a></p></div>';

  MailApp.sendEmail({
    to: s.ownerEmail,
    subject: (s.clinicName || 'Gabinet') + ': ' + overdue.length + ' zaległych, ' + stale.length + ' zawieszonych spraw',
    htmlBody: html
  });
  if (isLastDayOfMonth_()) monthlyReport();
}

/**
 * Raport miesięczny (ostatniego dnia miesiąca o 20:30, za bieżący miesiąc; uruchomiony ręcznie w innym dniu — za poprzedni): sprawy, skrzynka, praca recepcji,
 * przypomnienia lekarzom, pytania i potrącenia na osobę.
 */
function monthlyReport() {
  const s = getSettings_();
  if (!s.ownerEmail) return;
  const per0 = reportPeriod_();
  const from = per0.from, to = per0.to;
  const inM = ts => ts >= from && ts < to;
  const MONTHS = ['styczeń', 'luty', 'marzec', 'kwiecień', 'maj', 'czerwiec', 'lipiec', 'sierpień', 'wrzesień', 'październik', 'listopad', 'grudzień'];
  const label = MONTHS[new Date(from).getMonth()] + ' ' + new Date(from).getFullYear();
  const tbl = (head, rows) => rows.length
    ? '<table border="1" cellpadding="6" style="border-collapse:collapse;font-size:13px"><tr>' + head.map(h => '<th>' + h + '</th>').join('') + '</tr>' +
      rows.map(r => '<tr>' + r.map(c => '<td>' + c + '</td>').join('') + '</tr>').join('') + '</table>'
    : '<p style="color:#666">brak danych</p>';
  const avg = (arr, unit) => arr.length ? (arr.reduce((a, b) => a + b, 0) / arr.length / unit).toFixed(1).replace('.', ',') : '—';

  const tasks = readTasks_();
  const created = tasks.filter(t => inM(t.createdAt));
  const done = tasks.filter(t => t.status === 'done' && inM(t.closedAt));
  const cancelled = tasks.filter(t => t.status === 'cancelled' && inM(t.closedAt));
  const open = tasks.filter(t => t.status === 'open');
  const now = Date.now();

  // Sprawy według typów
  const typeRows = Object.keys(TYPES).map(k => {
    const c = created.filter(t => t.type === k).length, dn = done.filter(t => t.type === k);
    const cn = cancelled.filter(t => t.type === k).length, op = open.filter(t => t.type === k).length;
    if (!c && !dn.length && !cn && !op) return null;
    return [TYPES[k].icon + ' ' + esc_(TYPES[k].label), c, dn.length, cn, op, avg(dn.map(t => t.closedAt - t.createdAt), 864e5)];
  }).filter(Boolean);

  // Praca recepcji (z historii spraw)
  const people = {};
  const P = n => (people[n] = people[n] || { actions: 0, created: 0, closed: 0, calls: 0, nags: 0, answers: 0 });
  const nagsByDoctor = {};
  const qAsked = [], qAnswered = [];
  tasks.forEach(t => (t.history || []).forEach(h => {
    if (h.q) {
      if (inM(h.t)) qAsked.push(h);
      if (h.a && inM(h.a.t)) { qAnswered.push(h.a.t - h.t); P(h.a.who).answers++; }
      return;
    }
    if (!inM(h.t) || !h.who || h.who === '🤖 Automat') return;
    const p = P(h.who);
    p.actions++;
    if (h.text.indexOf('🆕') === 0) p.created++;
    if (h.text.indexOf('📵') === 0) p.calls++;
    if (h.text.indexOf('🔔') === 0) { p.nags++; const doc = t.doctor || '(bez lekarza)'; nagsByDoctor[doc] = (nagsByDoctor[doc] || 0) + 1; }
  }));
  done.concat(cancelled).forEach(t => { if (t.updatedBy && t.updatedBy !== '🤖 Automat') P(t.updatedBy).closed++; });
  const owner = String(s.ownerName || 'Właściciel').trim();
  const peopleRows = Object.keys(people).filter(n => n !== owner).map(n => {
    const p = people[n]; return [esc_(n), p.actions, p.created, p.closed, p.calls, p.nags, p.answers];
  });

  // Skrzynka
  const SRC = { call_in: '📲 Rozmowy przychodzące', call_out: '📤 Połączenia wychodzące', booksy: '📅 Booksy', znanylekarz: '🩺 ZnanyLekarz', www_form: '🌐 Formularz na stronie', www_msg: '💬 Wiadomość ze strony',
    wetransfer: '📦 WeTransfer', email: '✉️ E-mail', sms: '📱 SMS', call: '📞 Nieodebrane połączenia' };
  const inbox = readInbox_().filter(i => inM(i.receivedAt));
  const inboxRows = Object.keys(SRC).map(k => {
    const l = inbox.filter(i => i.source === k);
    if (!l.length) return null;
    if (k === 'call_in' || k === 'call_out') return [SRC[k], l.length, '—', l.filter(i => i.taskId).length + ' (dopisane do sprawy)', '—'];
    const h = l.filter(i => i.status !== 'new' && i.handledAt);
    return [SRC[k], l.length, h.length, l.filter(i => i.taskId).length, (h.length ? avg(h.map(i => i.handledAt - i.receivedAt), 6e4) + ' min' : '—')];
  }).filter(Boolean);
  const handledBy = {};
  inbox.forEach(i => { if (i.handledBy && i.handledBy !== BOT) handledBy[i.handledBy] = (handledBy[i.handledBy] || 0) + 1; });

  const html = '<div style="font-family:Arial,sans-serif;font-size:14px">' +
    '<h2>📅 Raport miesięczny: ' + label + '</h2>' +
    '<p>Nowych spraw: <b>' + created.length + '</b> · zrobionych: <b>' + done.length + '</b> · zamkniętych bez realizacji: <b>' + cancelled.length +
    '</b> · średnio dni do realizacji: <b>' + avg(done.map(t => t.closedAt - t.createdAt), 864e5) + '</b></p>' +
    '<p>Stan na dziś: otwartych <b>' + open.length + '</b>, zaległych <b style="color:#c62828">' + open.filter(t => t.dueAt && t.dueAt < now).length + '</b>.</p>' +
    '<h3>Sprawy według typów</h3>' + tbl(['Typ', 'Nowe', 'Zrobione', 'Bez realizacji', 'Otwarte teraz', 'Śr. dni'], typeRows) +
    REPORT_GROUPS.map(g => {
      const l = tasks.filter(t => g.types.indexOf(t.type) >= 0 && (inM(t.createdAt) || inM(t.closedAt || 0) || t.status === 'open'))
        .sort((a, b) => a.createdAt - b.createdAt);
      const st = t => t.status === 'done' ? '✅ ' + esc_(stageName_(t)) : t.status === 'cancelled' ? '✖️ bez realizacji' : '⏳ ' + esc_(stageName_(t)) + (t.dueAt && t.dueAt < now ? ' <b style="color:#c62828">(zaległe)</b>' : '');
      const head = ['Pacjent', 'Lekarz', 'O co chodzi', 'Status', 'Utworzono'].concat(g.types.length > 1 ? ['Typ'] : []);
      return '<h3>' + g.title + ' — ' + l.length + ' <span style="font-weight:normal;color:#666">(zrobione: ' + l.filter(t => t.status === 'done').length +
        ', otwarte: ' + l.filter(t => t.status === 'open').length + ')</span></h3>' +
        tbl(head, l.map(t => [
          '<b>' + esc_(t.patient) + '</b>', esc_(t.doctor || ''), esc_(String(t.purpose || '').slice(0, 140)), st(t),
          Utilities.formatDate(new Date(t.createdAt), Session.getScriptTimeZone(), 'dd.MM')].concat(g.types.length > 1 ? [TYPES[t.type].icon + ' ' + TYPES[t.type].label] : [])));
    }).join('') +
    phoneReportHtml_(inbox, tbl) +
    '<h3>📥 Skrzynka: ' + inbox.length + ' wiadomości</h3>' + tbl(['Źródło', 'Wiadomości', 'Obsłużone', 'Zrobiono sprawę', 'Śr. czas reakcji'], inboxRows) +
    '<h3>👩‍💼 Praca recepcji</h3>' + tbl(['Kto', 'Działań', 'Utworzone sprawy', 'Zamknięte', 'Nieodebrane telefony', 'Przypomnienia lekarzom', 'Odpowiedzi na pytania'],
      peopleRows) +
    (Object.keys(handledBy).length ? '<p>Obsłużone wiadomości w skrzynce: ' + Object.keys(handledBy).map(n => esc_(n) + ' — ' + handledBy[n]).join(', ') + '</p>' : '') +
    '<h3>👨‍⚕️ Przypomnienia lekarzom (ile razy recepcja musiała przypominać)</h3>' +
    tbl(['Lekarz', 'Przypomnień'], Object.keys(nagsByDoctor).sort((a, b) => nagsByDoctor[b] - nagsByDoctor[a]).map(k => [esc_(k), nagsByDoctor[k]])) +
    '<h3>❓ Pytania</h3><p>Zadanych: <b>' + qAsked.length + '</b> · odpowiedzianych: <b>' + qAnswered.length + '</b> · średni czas odpowiedzi: <b>' +
    avg(qAnswered, 36e5) + ' godz.</b></p>' +
    debtsMonthHtml_() +
    '<p><a href="' + ScriptApp.getService().getUrl() + '">Otwórz tablicę</a></p></div>';

  MailApp.sendEmail({ to: s.ownerEmail, subject: (s.clinicName || 'Gabinet') + ': raport miesięczny — ' + label, htmlBody: html });
}

/* ===================== Pomocnicze ===================== */

/** Raport: telefony i SMS — ile, oddzwonienia, powody / wyniki rozmów, kto opisywał. */
function phoneReportHtml_(inbox, tbl) {
  const by = k => inbox.filter(i => i.source === k);
  const missed = by('call');
  const back = missed.filter(i => /oddzwoniono|dodzwonił/i.test(i.note || ''));
  const backMin = back.filter(i => i.handledAt).map(i => (i.handledAt - i.receivedAt) / 6e4);
  const talks = by('call_in').concat(by('call_out'));
  // rozmowa jest opisana także wtedy, gdy opis (albo sprawa) jest przy innej rozmowie / SMS-ie z tym numerem w ciągu 12 godz.
  const counts = x => x.tags || (x.status === 'done' && x.taskId && x.handledBy && x.handledBy !== BOT);
  const noDesc = talks.filter(i => !i.tags && !(last9_(i).length === 9 && inbox.some(x => x !== i && counts(x) && last9_(x) === last9_(i) &&
    Math.abs(x.receivedAt - i.receivedAt) < 12 * 36e5))).length;
  const tags = {}, who = {};
  inbox.filter(i => i.tags && !/^Opisane razem z:/.test(i.note || '')).forEach(i => {
    String(i.tags).split(',').map(x => x.trim()).filter(Boolean).forEach(t => { tags[t] = (tags[t] || 0) + 1; });
    if (i.handledBy && i.handledBy !== BOT) who[i.handledBy] = (who[i.handledBy] || 0) + 1;
  });
  return '<h3>📞 Telefony i SMS</h3><p>Rozmowy przychodzące: <b>' + by('call_in').length + '</b> · wychodzące: <b>' + by('call_out').length +
    '</b> · nieodebrane: <b>' + missed.length + '</b> (oddzwoniono: <b>' + back.length + '</b>' +
    (backMin.length ? ', średnio po ' + Math.round(backMin.reduce((a, b) => a + b, 0) / backMin.length) + ' min' : '') +
    ') · SMS: <b>' + by('sms').length + '</b> · rozmów bez opisu: <b' + (noDesc ? ' style="color:#c62828"' : '') + '>' + noDesc + '</b></p>' +
    '<p><b>Powody i wyniki rozmów</b></p>' +
    tbl(['Powód / wynik', 'Ile razy'], Object.keys(tags).sort((a, b) => tags[b] - tags[a]).map(k => [esc_(k), tags[k]])) +
    (Object.keys(who).length ? '<p>Opisane rozmowy i wiadomości: ' + Object.keys(who).map(n => esc_(n) + ' — ' + who[n]).join(', ') + '</p>' : '');
}

function questionsHtml_(open) {
  const qs = [];
  open.forEach(t => (t.history || []).forEach(h => { if (h.q && !h.a) qs.push('<li><b>' + esc_(t.patient) + '</b>: ' + esc_(h.text.replace(/^❓\s*/, '')) + ' <i>(' + esc_(h.who) + (h.to ? ' → ' + esc_(h.to) : '') + ')</i></li>'); }));
  return '<h3>❓ Pytania bez odpowiedzi — ' + qs.length + '</h3>' + (qs.length ? '<ul>' + qs.join('') + '</ul>' : '');
}

function getSettings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_SETTINGS);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) out[r[0]] = String(r[1]).trim(); });
  return out;
}

function readDoctors_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_DOCTORS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(r => r[0])
    .map(r => ({ name: String(r[0]).trim(), phone: String(r[1]).replace(/\D/g, ''), aliases: list_(r[2]) }));
}

function readTasks_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_TASKS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, TASK_COLS.length).getValues()
    .filter(r => r[0]).map(rowToTask_);
}

function readShifts_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_SHIFTS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, SHIFT_COLS.length).getValues()
    .filter(r => r[0])
    .map(r => {
      const o = {};
      SHIFT_COLS.forEach((c, i) => { o[c] = r[i] instanceof Date ? r[i].getTime() : r[i]; });
      return o;
    });
}

function readInbox_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_INBOX);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, INBOX_COLS.length).getValues()
    .filter(r => r[0])
    .map(rowToInbox_);
}

function rowToInbox_(r) {
  const o = {};
  INBOX_COLS.forEach((c, i) => { o[c] = r[i] instanceof Date ? r[i].getTime() : r[i]; });
  o.msgId = String(o.msgId).replace(/^'/, ''); o.phone = String(o.phone).replace(/^'/, '');
  return o;
}

/**
 * Scalanie trójstronne: do aktualnego wiersza (cur) przenosimy tylko pola, które TEN zapis zmienił
 * względem wersji, od której zaczął (base). Dzięki temu opis recepcji i zmiany robione w tle
 * (łączenie z oddzwonieniem) nie nadpisują się nawzajem.
 */
function merge3_(cur, base, mine) {
  const out = Object.assign({}, cur);
  const v = x => (x === undefined || x === null) ? '' : String(x);
  INBOX_COLS.forEach(c => { if (v(mine[c]) !== v(base[c])) out[c] = mine[c]; });
  return out;
}

/** Zapis wiersza skrzynki: z base → scalanie z tym, co jest teraz w arkuszu; bez base → cały wiersz. */
function writeInboxRow_(sh, item, base, fromServer) {
  const r = findRow_(sh, item.id);
  if (r < 0) { sh.appendRow(inboxToRow_(item)); return; }
  let row = item;
  if (base) {
    const cur = rowToInbox_(sh.getRange(r, 1, 1, INBOX_COLS.length).getValues()[0]);
    row = merge3_(cur, base, item);
    // tło (łączenie z oddzwonieniem) nie kasuje tego, co recepcja w międzyczasie wpisała: notatki się sumują, osoba zostaje
    const human = cur.handledBy && cur.handledBy !== BOT && String(cur.handledBy) !== String(base.handledBy || '');
    if (fromServer && human) {
      row.handledBy = cur.handledBy;
      row.note = cur.note && String(cur.note) !== String(item.note) ? cur.note + ' · ' + item.note : item.note;
    }
  }
  sh.getRange(r, 1, 1, INBOX_COLS.length).setValues([inboxToRow_(row)]);
}

function inboxToRow_(i) {
  return INBOX_COLS.map(c => {
    const v = i[c];
    if ((c === 'receivedAt' || c === 'handledAt') && v) return new Date(v);
    if (c === 'phone' || c === 'msgId') return v ? "'" + String(v).replace(/^'/, '') : '';
    return v === undefined || v === null ? '' : v;
  });
}

function rowToTask_(r) {
  const t = {};
  TASK_COLS.forEach((c, i) => {
    let v = r[i];
    if (v instanceof Date) v = v.getTime();
    t[c] = v;
  });
  t.stage = Number(t.stage) || 0;
  t.phone = String(t.phone || '').replace(/^'/, '');
  try { t.history = t.history ? JSON.parse(t.history) : []; } catch (e) { t.history = []; }
  return t;
}

function taskToRow_(t) {
  return TASK_COLS.map(c => {
    const v = t[c];
    if (c === 'history') return JSON.stringify(v || []);
    if (c === 'phone') return v ? "'" + String(v).replace(/^'/, '') : ''; // „+48…” jako tekst, nie liczba
    if (['createdAt', 'dueAt', 'updatedAt', 'closedAt'].indexOf(c) >= 0) return v ? new Date(v) : '';
    return v === undefined || v === null ? '' : v;
  });
}

function findRow_(sh, id) {
  if (!id || sh.getLastRow() < 2) return -1;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

/** Scal historię z arkusza (a) i z przeglądarki (b). Ten sam wpis: wygrywa nowsza wersja, ale odpowiedź na pytanie nigdy nie ginie. */
function mergeHistory_(a, b) {
  const map = {};
  const order = [];
  (a || []).concat(b || []).forEach(h => {
    const k = h.t + '|' + h.who + '|' + h.text;
    if (!map[k]) { order.push(k); map[k] = h; return; }
    if (map[k].a && !h.a) return;
    map[k] = h;
  });
  return order.map(k => map[k]).sort((x, y) => x.t - y.t);
}

/** Nowe odpowiedzi na pytania właściciela → e-mail do właściciela. */
function notifyAnswers_(before, after) {
  const s = getSettings_();
  if (!s.ownerEmail) return;
  const owner = String(s.ownerName || 'Właściciel').trim();
  const old = {};
  (before || []).forEach(h => { if (h.q) old[h.t + '|' + h.who] = h; });
  (after.history || []).forEach(h => {
    if (!h.q || !h.a || h.who !== owner) return;
    const o = old[h.t + '|' + h.who];
    if (o && o.a) return;
    MailApp.sendEmail({
      to: s.ownerEmail,
      subject: '✅ Odpowiedź: ' + after.patient + ' — ' + h.a.who,
      htmlBody: '<div style="font-family:Arial,sans-serif"><p><b>Pytanie:</b> ' + esc_(h.text.replace(/^❓\s*/, '')) + '</p><p><b>' + esc_(h.a.who) + ':</b> ' + esc_(h.a.text) +
        '</p><p style="color:#666">Sprawa: ' + esc_(after.patient) + ' — ' + esc_(after.purpose) + '</p><p><a href="' + ScriptApp.getService().getUrl() + '">Otwórz tablicę</a></p></div>'
    });
  });
}

function stageName_(t) {
  const type = TYPES[t.type];
  return type && type.stages[t.stage] ? type.stages[t.stage].n : '';
}

function newId_() {
  return 'T' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}
