"""Miesięczny raport kliniki z plików: Felgdent (XLSX), wyciąg bankowy (PDF Erste / CSV / XLSX), rejestr faktur (XLSX).

Użycie:
  python3 raport_miesieczny.py --miesiac 2026-11 --pliki <folder z plikami> [--poprzedni Raport_kliniki_2026-10.xlsx] [--wyjscie <folder>]

--poprzedni  raport z poprzedniego miesiąca: z niego przechodzą ustawienia (lekarze, %, reguły, kategorie)
             i dane historyczne (porównanie z poprzednim miesiącem, arkusz «Rok»). Pierwszy raz: można pominąć.
Wynik: Raport_kliniki_RRRR-MM.xlsx (cały skoroszyt), Raport_kliniki_RRRR-MM.pdf (Raport + Należności + Koszty bez faktury), log importu.
Dane klientów nie trafiają do repozytorium — wszystko powstaje w folderze --wyjscie.
"""
import argparse, datetime, glob, json, os, shutil, subprocess, sys, tempfile
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, 'silnik'))
import bank_pdf  # noqa: E402
import booksy  # noqa: E402
import polonizacja  # noqa: E402
import unicodedata as _ud

AKCESORIA = ['zel do wybiel', 'szczotecz', 'pasta', 'nic dent', 'nici dent', 'irygator', 'plyn do plukania', 'plukanka', 'sprzedaz',
             'produkt', 'akcesori', 'gumki ortodont', 'wosk ortodont', 'pojemnik', 'etui', 'tabletki', 'spray', 'zestaw do wybiel']


def rodzaj(name):
    t = ''.join(ch for ch in _ud.normalize('NFD', str(name).lower().replace('ł', 'l')) if not _ud.combining(ch))
    return 'akcesoria' if any(w in t for w in AKCESORIA) else 'usługa'

BASE = getattr(sys, '_MEIPASS', HERE)   # w aplikacji (PyInstaller) pliki leżą w folderze aplikacji
TEMPLATE = os.path.join(BASE, 'Zvity_kliniki.xlsx')


def znajdz_node():
    cands = [os.environ.get('RAPORTY_NODE'), os.path.join(BASE, 'node', 'node.exe'), os.path.join(BASE, 'node', 'node'),
             shutil.which('node')]
    for c in cands:
        if c and os.path.exists(c):
            if os.name != 'nt' and not os.access(c, os.X_OK):
                try:
                    os.chmod(c, 0o755)
                except OSError:
                    pass
            return c
    raise RuntimeError('Nie znaleziono Node.js (powinien być w folderze aplikacji).')


def znajdz_soffice():
    cands = [os.environ.get('RAPORTY_SOFFICE'), shutil.which('soffice'), shutil.which('libreoffice'),
             r'C:\Program Files\LibreOffice\program\soffice.exe', r'C:\Program Files (x86)\LibreOffice\program\soffice.exe',
             '/Applications/LibreOffice.app/Contents/MacOS/soffice', '/usr/bin/soffice', '/usr/lib/libreoffice/program/soffice']
    for c in cands:
        if c and os.path.exists(c):
            return c
    return None


def lo_convert(src, fmt, outdir):
    """LibreOffice bez okna: konwersja (xlsx → xlsx przelicza formuły, xlsx → pdf drukuje). Osobny profil, by nie kolidować z otwartym LibreOffice."""
    soffice = znajdz_soffice()
    if not soffice:
        raise RuntimeError('Nie znaleziono LibreOffice. Proszę zainstalować bezpłatny LibreOffice: https://www.libreoffice.org/download/')
    profile = os.path.join(tempfile.gettempdir(), 'raporty_kliniki_lo_profile')
    prof_url = 'file:///' + profile.replace('\\', '/').lstrip('/')
    flags = 0x08000000 if os.name == 'nt' else 0   # CREATE_NO_WINDOW
    subprocess.run([soffice, f'-env:UserInstallation={prof_url}', '--headless', '--norestore', '--calc', '--convert-to', fmt, '--outdir', outdir, src],
                   capture_output=True, timeout=1800, creationflags=flags)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + '.' + fmt.split(':')[0])
    if not os.path.exists(out):
        raise RuntimeError('LibreOffice nie utworzył pliku ' + os.path.basename(out))
    return out


def przelicz_kopie(path_xlsx, outdir):
    """Kopia skoroszytu z policzonymi wartościami (do porównań i podglądu)."""
    tmp = tempfile.mkdtemp()
    src = os.path.join(tmp, 'wartosci.xlsx')
    shutil.copy(path_xlsx, src)
    out = lo_convert(src, 'xlsx', os.path.join(tmp, 'out'))
    os.makedirs(outdir, exist_ok=True)
    dst = os.path.join(outdir, os.path.basename(path_xlsx))
    shutil.move(out, dst)
    shutil.rmtree(tmp, ignore_errors=True)
    return dst
REPORT_SHEETS = ('Raport', 'Rok', 'Instrukcja', 'Інструкція', 'Należności')
# kolumny wprowadzania (czyszczone z danych demo w nowym szablonie)
INPUTS = {"Візити": "ACDEFGHIJKLMNRST", "Банк": "ACDEFGJKL", "Фактури": "ABCDEFGHKNO", "Витрати": "ACEFGHI", "Персонал": "ACDEF",
          "Онлайн-записи": "ACDEFGH", "Google Ads": "ACDEFGH", "Пацієнти": "ABCD", "Wpłaty Felgdent": "ACDEFGH",
          "Felgdent статуси": "ABCDE", "Записи Felgdent": "ACDEFGH", "Журнал імпорту": "ABCDEFG", "Booksy": "ABCEFGHIJKLM"}
MAXROW = 6001


def conv(v):
    if isinstance(v, (datetime.date, datetime.datetime)):
        return {'$d': v.isoformat() if isinstance(v, datetime.datetime) else v.isoformat() + 'T00:00:00'}
    if isinstance(v, datetime.timedelta):
        return round(v.total_seconds() / 3600, 2)
    if v is None:
        return ''
    return v.strip() if isinstance(v, str) else v


def is_formula(v):
    return isinstance(v, str) and v.startswith('=')


def prepare_workbook(previous, month, path_out, settings=None):
    """Nowy skoroszyt z aktualnego szablonu + ustawienia i dane z poprzedniego raportu."""
    wb = load_workbook(TEMPLATE)
    for name, cols in INPUTS.items():
        if name not in wb.sheetnames:
            continue
        for row in wb[name].iter_rows(min_row=2):
            for c in row:
                if c.column_letter in cols and not is_formula(c.value):
                    c.value = None
    if previous:
        old = load_workbook(previous)
        if not settings:
            copy_settings(old, wb)
        for ws in old.worksheets:   # dane historyczne: arkusze danych 1:1 (kolumny w szablonie tylko dochodzą na końcu)
            if ws.title not in INPUTS or ws.title not in wb.sheetnames:
                continue
            new = wb[ws.title]
            for row in ws.iter_rows(min_row=2, max_row=min(ws.max_row, MAXROW)):
                for c in row:
                    if c.value is None or is_formula(c.value):
                        continue
                    tgt = new.cell(row=c.row, column=c.column)
                    if not is_formula(tgt.value):
                        tgt.value = c.value
    elif not settings:   # pierwszy raz: bez demonstracyjnych lekarzy
        dv = wb['Довідники']
        for r in range(4, 21):
            for col in range(1, 5):
                dv.cell(row=r, column=col).value = None
    if settings:
        sw = load_workbook(settings)
        if polonizacja.jest_polski(sw):
            polonizacja.ukrainizuj(sw)
        copy_settings(sw, wb)
    wb['Налаштування']['B3'] = datetime.date(month.year, month.month, 1)
    wb.save(path_out)


def _norm(v):
    return str(v or '').strip().lower()


def _copy_range(src, dst, rng):
    for row in src[rng]:
        for c in row:
            if not is_formula(c.value):
                dst[c.coordinate].value = c.value


def _merge_rows(src, dst, cols, first_row, last_row, key):
    """Wiersze szablonu zostają; dopisujemy wiersze użytkownika, których w szablonie nie ma."""
    have = set()
    for r in range(first_row, last_row + 1):
        vals = [dst[f'{c}{r}'].value for c in cols]
        if vals[0] not in (None, ''):
            have.add(key(vals))
    free = [r for r in range(first_row, last_row + 1) if dst[f'{cols[0]}{r}'].value in (None, '')]
    for r in range(first_row, last_row + 1):
        vals = [src[f'{c}{r}'].value for c in cols]
        if vals[0] in (None, '') or key(vals) in have or not free:
            continue
        t = free.pop(0)
        for c, v in zip(cols, vals):
            dst[f'{c}{t}'].value = v
        have.add(key(vals))


def copy_settings(old, wb):
    """Ustawienia użytkownika z poprzedniego raportu → nowy szablon (odporne na zmiany szablonu)."""
    o, n = old['Довідники'], wb['Довідники']
    for rng in ('A4:D20', 'F4:F15', 'H4:H13', 'J4:K19', 'M4:O17', 'Z4:AB13'):
        _copy_range(o, n, rng)
    _merge_rows(o, n, ['Q', 'R'], 4, 63, key=lambda v: _norm(v[0]))
    for r in range(4, 64):   # kategorie użytkownika nadpisują grupę z szablonu
        q = o[f'Q{r}'].value
        if q in (None, ''):
            continue
        for t in range(4, 64):
            if _norm(n[f'Q{t}'].value) == _norm(q):
                if o[f'R{r}'].value not in (None, ''):
                    n[f'R{t}'].value = o[f'R{r}'].value
                break
    # grupy użyte w kategoriach, których nie ma w tabeli grup → wolne miejsca M16, M17 (inaczej koszty by zniknęły z P&L)
    znane = {_norm(n[f'M{r}'].value) for r in range(4, 18) if n[f'M{r}'].value}
    for r in range(4, 64):
        g = n[f'R{r}'].value
        if not g or _norm(g) in znane or str(g).startswith(('Не рахувати', 'Надходження', 'Nie liczyć', 'Wpływy')):
            continue
        for slot in (16, 17):
            if n[f'M{slot}'].value in (None, ''):
                n[f'M{slot}'].value = g
                znane.add(_norm(g))
                break
    _merge_rows(old['Правила банку'], wb['Правила банку'], ['A', 'B', 'C'], 4, 303, key=lambda v: (_norm(v[0]), _norm(v[1]), _norm(v[2])))
    o, n = old['Налаштування'], wb['Налаштування']
    for rng in ('B3:B7', 'B10:B10', 'B13:C24', 'G4:H27'):
        _copy_range(o, n, rng)
    _copy_range(old['Послуги'], wb['Послуги'], 'A2:D500')
    ps = wb['Послуги']   # starsze raporty bez kolumny «Rodzaj»: uzupełnij automatycznie
    for r in range(2, 501):
        if ps[f'A{r}'].value and not ps[f'D{r}'].value:
            ps[f'D{r}'].value = rodzaj(ps[f'A{r}'].value)
    # dodatkowe nazwy kolumn wpisane przez użytkownika (Імпорт-налаштування, kolumna D)
    o, n = old['Імпорт-налаштування'], wb['Імпорт-налаштування']
    extra = {}
    for r in range(4, 201):
        if o[f'A{r}'].value and o[f'B{r}'].value:
            extra[(o[f'A{r}'].value, o[f'B{r}'].value)] = [a.strip() for a in str(o[f'D{r}'].value or '').split(';') if a.strip()]
    for r in range(4, 201):
        k = (n[f'A{r}'].value, n[f'B{r}'].value)
        if k in extra:
            cur = [a.strip() for a in str(n[f'D{r}'].value or '').split(';') if a.strip()]
            add = [a for a in extra[k] if _norm(a) not in map(_norm, cur)]
            if add:
                n[f'D{r}'].value = '; '.join(cur + add)


def apply_korekty(path_xlsx, settings):
    """Arkusz «Korekty faktur» w pliku ustawień: miesiąc kosztu / kategoria dla wybranych faktur."""
    if not settings:
        return 0
    sw = load_workbook(settings, data_only=True)
    if 'Korekty faktur' not in sw.sheetnames:
        return 0
    kor = [r for r in sw['Korekty faktur'].iter_rows(min_row=2, values_only=True) if r and r[0]]
    if not kor:
        return 0
    wb = load_workbook(path_xlsx)
    f = wb['Фактури']
    n = 0
    for r in range(2, MAXROW):
        num = f.cell(r, 1).value
        if num is None:
            continue
        for k in kor:
            if _norm(k[0]) != _norm(num) or (len(k) > 1 and k[1] and _norm(k[1]) not in _norm(f.cell(r, 3).value)):
                continue
            if len(k) > 2 and k[2]:
                f.cell(r, 15).value = k[2]
            if len(k) > 3 and k[3]:
                f.cell(r, 7).value = k[3]
            if len(k) > 5 and isinstance(k[5], (datetime.date, datetime.datetime)):
                f.cell(r, 8).value = k[5]
            n += 1
    wb.save(path_xlsx)
    return n


def apply_znanylekarz(path_xlsx, settings):
    """Arkusz «ZnanyLekarz» w pliku ustawień (miesiąc, lekarz, umówione razem, online przez pacjentów) → arkusz raportu."""
    if not settings:
        return 0
    sw = load_workbook(settings, data_only=True)
    if 'ZnanyLekarz' not in sw.sheetnames:
        return 0
    rows = []
    for r in sw['ZnanyLekarz'].iter_rows(min_row=2, values_only=True):
        if r and isinstance(r[0], (datetime.date, datetime.datetime)) and r[1] and isinstance(r[2], (int, float)):
            rows.append((datetime.date(r[0].year, r[0].month, 1), str(r[1]).strip(), r[2], r[3] if isinstance(r[3], (int, float)) else 0))
    rows.sort(key=lambda x: (x[0], x[2]))   # w miesiącu od najmniejszej liczby (raport pokazuje od największej)
    wb = load_workbook(path_xlsx)
    ws = wb['ZnanyLekarz']
    for i in range(2, 501):
        for c in range(1, 5):
            ws.cell(i, c).value = None
    for i, x in enumerate(rows[:499], start=2):
        for c, v in enumerate(x, start=1):
            ws.cell(i, c).value = v
    wb.save(path_xlsx)
    return len(rows)


def export_json(path_xlsx):
    wb = load_workbook(path_xlsx)
    out = {}
    for ws in wb.worksheets:
        if ws.title in ('Raport', 'Rok', 'Instrukcja', 'Інструкція'):
            continue
        out[ws.title] = [[conv(v) for v in row] for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, MAXROW), max_col=min(ws.max_column, 26), values_only=True)]
    return out


def read_inputs(paths, booksy_dane=None):
    files, notes = [], []
    booksy_dane = [] if booksy_dane is None else booksy_dane
    for p in paths:
        name = os.path.basename(p)
        low = name.lower()
        try:
            if low.endswith('.pdf'):
                tx, opening, closing = bank_pdf.parse_pdf(p)
                files.append({'file': name, 'type': 'BANK', 'sheets': [{'name': 'wyciag', 'rows': bank_pdf.to_rows(tx)}]})
                notes.append(f'{name}: wyciąg PDF, {len(tx)} operacji, saldo {opening} → {closing}')
            elif low.endswith(('.xlsx', '.xlsm')):
                w = load_workbook(p, data_only=True)
                if booksy.jest_booksy(w):
                    mies, wsk, wiz = booksy.parsuj(w)
                    booksy_dane.append((mies, wsk, wiz))
                    notes.append(f'{name}: Booksy (raport zbiorczy) {mies:%m.%Y}, {len(wiz)} pozycji wizyt')
                    continue
                files.append({'file': name, 'sheets': [{'name': ws.title, 'rows': [[conv(v) for v in r] for r in ws.iter_rows(values_only=True)]} for ws in w.worksheets]})
            elif low.endswith(('.csv', '.txt')):
                raw = open(p, 'rb').read()
                try:
                    text = raw.decode('utf-8')
                except UnicodeDecodeError:
                    text = raw.decode('cp1250')
                files.append({'file': name, 'csv': text})
            else:
                notes.append(f'{name}: pominięto (nieobsługiwany format)')
        except Exception as e:  # noqa: BLE001
            notes.append(f'❌ {name}: {e}')
    # kolejność: najpierw słowniki (czas wizyt, źródła), potem wizyty i płatności, na końcu faktury i bank
    def rank(f):
        n = f['file'].lower()
        if 'dlugo' in n or 'ugo' in n and 'wizyty' in n: return 0
        if 'pozyskani' in n: return 1
        if f.get('type') == 'BANK' or n.endswith('.csv'): return 4
        return 2
    files.sort(key=rank)
    return files, notes


def write_back(path_xlsx, sheets):
    wb = load_workbook(path_xlsx)
    for name, rows in sheets.items():
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        for ri, row in enumerate(rows[1:], start=2):
            for ci, v in enumerate(row, start=1):
                c = ws.cell(row=ri, column=ci)
                if is_formula(c.value) or is_formula(v):
                    continue
                if v == '' and c.value is None:
                    continue
                if isinstance(v, str) and len(v) >= 19 and v[4] == '-' and v[10] == 'T':
                    v = datetime.datetime.fromisoformat(v.replace('Z', ''))
                c.value = None if v == '' else v
    wb.active = wb.sheetnames.index('Raport')
    wb.save(path_xlsx)


def recalc(path_xlsx):
    found = [] if getattr(sys, 'frozen', False) else glob.glob('/root/.claude/skills/**/xlsx/scripts/recalc.py', recursive=True)
    if not found:   # na laptopie: Excel / Google przeliczą formuły przy otwarciu; PDF liczy LibreOffice sam
        wb = load_workbook(path_xlsx)
        wb.calculation.fullCalcOnLoad = True
        wb.save(path_xlsx)
        return True
    res = subprocess.run([sys.executable, found[0], path_xlsx, '1200'], capture_output=True, text=True)
    print(res.stdout.strip()[:400])
    return True


def wersja_polska(path_xlsx, out_xlsx):
    """Kopia dla użytkownika: wszystkie arkusze i napisy po polsku (silnik pracuje na wersji wewnętrznej)."""
    wb = load_workbook(path_xlsx)
    zostalo = polonizacja.polonizuj(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.active = wb.sheetnames.index('Raport')
    wb.save(out_xlsx)
    return zostalo


def render_pdf(path_xlsx, out_pdf):
    tmp = tempfile.mkdtemp()
    copy = os.path.join(tmp, os.path.basename(out_pdf).replace('.pdf', '.xlsx'))
    wb = load_workbook(path_xlsx)
    for ws in wb.worksheets:
        if ws.title not in ('Raport', 'Zmiany', 'Należności', 'Koszty bez faktury') or (ws.title == 'Zmiany' and (ws.max_row < 3 or ws['A3'].value == 'Brak zmian.')):
            ws.sheet_state = 'hidden'
            ws.print_area = None
    wb.active = wb.sheetnames.index('Raport')
    wb.save(copy)
    shutil.move(lo_convert(copy, 'pdf', tmp), out_pdf)
    shutil.rmtree(tmp, ignore_errors=True)


def zbuduj(month, paths, previous, xlsx_out, settings=None):
    """Skoroszyt raportu za miesiąc (bez PDF). Zwraca listę komunikatów importu."""
    os.makedirs(os.path.dirname(os.path.abspath(xlsx_out)), exist_ok=True)
    work = tempfile.mkdtemp()
    try:
        prepare_workbook(previous, month, xlsx_out, settings)
        booksy_dane = []
        files, notes = read_inputs(paths, booksy_dane)
        json.dump(export_json(xlsx_out), open(os.path.join(work, 'wb.json'), 'w', encoding='utf-8'), ensure_ascii=False)
        json.dump(files, open(os.path.join(work, 'files.json'), 'w', encoding='utf-8'), ensure_ascii=False)
        flags = 0x08000000 if os.name == 'nt' else 0
        res = subprocess.run([znajdz_node(), os.path.join(BASE, 'silnik', 'import_runner.js'), os.path.join(work, 'wb.json'),
                              os.path.join(work, 'files.json'), month.strftime('%Y-%m'), os.path.join(work, 'out.json')],
                             capture_output=True, text=True, encoding='utf-8', creationflags=flags)
        if res.returncode:
            raise RuntimeError('Import nie powiódł się:\n' + res.stderr[-2000:])
        out = json.load(open(os.path.join(work, 'out.json'), encoding='utf-8'))
        write_back(xlsx_out, out['sheets'])
        if booksy_dane:
            wbk = load_workbook(xlsx_out)
            for mies, wsk, wiz in booksy_dane:
                booksy.zapisz(wbk['Booksy'], mies, wsk, wiz)
            wbk.save(xlsx_out)
        n_zl = apply_znanylekarz(xlsx_out, settings)
        n = apply_korekty(xlsx_out, settings)
        log = notes + out['log'] + ([f'Korekty faktur z ustawień: {n}'] if n else []) + \
            ([f'ZnanyLekarz (z ustawień): {n_zl} wierszy'] if n_zl else [])
        recalc(xlsx_out)
        return log
    finally:
        shutil.rmtree(work, ignore_errors=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--miesiac', required=True, help='RRRR-MM, np. 2026-11')
    ap.add_argument('--pliki', required=True, nargs='+', help='folder z plikami lub lista plików')
    ap.add_argument('--poprzedni', help='raport z poprzedniego miesiąca (XLSX)')
    ap.add_argument('--ustawienia', help='plik Ustawienia_kliniki.xlsx (lekarze, %, reguły, korekty faktur)')
    ap.add_argument('--wyjscie', default='.', help='folder wynikowy')
    a = ap.parse_args()
    month = datetime.date(*map(int, a.miesiac.split('-')), 1)
    paths = []
    for p in a.pliki:
        paths += sorted(glob.glob(os.path.join(p, '*'))) if os.path.isdir(p) else [p]
    base = os.path.join(a.wyjscie, '.wewnetrzne', f'Raport_kliniki_{a.miesiac}.xlsx')   # wersja robocza (do --poprzedni)
    log = zbuduj(month, paths, a.poprzedni, base, a.ustawienia)
    pl = os.path.join(a.wyjscie, f'Raport_kliniki_{a.miesiac}.xlsx')
    for t in wersja_polska(base, pl):
        log.append(f'⚠ tekst bez tłumaczenia: {t}')
    open(os.path.join(a.wyjscie, f'Log_importu_{a.miesiac}.txt'), 'w', encoding='utf-8').write('\n'.join(log))
    print('\n'.join(log))
    render_pdf(pl, os.path.join(a.wyjscie, f'Raport_kliniki_{a.miesiac}.pdf'))
    print('Gotowe:', pl)


if __name__ == '__main__':
    main()
