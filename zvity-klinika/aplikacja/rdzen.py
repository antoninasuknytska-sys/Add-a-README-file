r"""Rdzeń aplikacji «Raporty kliniki»: folder z plikami → raporty miesięczne (Excel + PDF), z ciągłością i zaznaczaniem zmian.

Folder (wybrany przez użytkownika):
  <folder>/                      tu wrzuca się wszystkie pliki: Felgdent (XLSX), wyciąg (PDF/CSV), tabela faktur (XLSX), zrzuty ekranu
  <folder>/Ustawienia_kliniki.xlsx   lekarze i %, reguły kategorii, dostawcy, korekty faktur (tworzony przy pierwszym uruchomieniu)
  <folder>/Raporty/              TYLKO Raport_kliniki_RRRR-MM.xlsx + .pdf (folder może być na Dysku Google)
  dane robocze aplikacji (stan, wartości do porównań, logi, archiwum 3 ostatnich wersji) leżą lokalnie,
  poza folderem: Windows %LOCALAPPDATA%\RaportyKliniki\<folder>, inne ~/.raporty_kliniki/<folder>
"""
import datetime, hashlib, json, os, re, shutil, sys, time
from collections import Counter

HERE = os.path.dirname(os.path.abspath(__file__))
ENGINE = os.path.abspath(os.path.join(HERE, '..'))
for p in (ENGINE, os.path.join(ENGINE, 'silnik')):
    if p not in sys.path:
        sys.path.insert(0, p)
import raport_miesieczny as R  # noqa: E402
import bank_pdf  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from openpyxl.styles import PatternFill, Border, Side, Font, Alignment  # noqa: E402

WERSJA = '1.1'   # zmiana wersji = przeliczenie wszystkich miesięcy
USTAWIENIA = 'Ustawienia_kliniki.xlsx'
FIOLET = PatternFill('solid', fgColor='E9DDF7', bgColor='E9DDF7')
FIOLET_RAMKA = Side(style='medium', color='8E44AD')
OBRAZY = ('.png', '.jpg', '.jpeg', '.heic', '.gif', '.bmp', '.webp')
DANE = ('.xlsx', '.xlsm', '.csv', '.txt', '.pdf')
STEMPEL = re.compile(r'(\d{2})-(\d{2})-(\d{4})_(\d{2})_(\d{2})')   # Felgdent: «…_19-11-2026_00_17.xlsx»
ARKUSZ_MIESIAC = re.compile(r'^(\d{1,2})[ ._-]?(20\d{2})$')         # rejestr faktur: arkusz «102026»
DATA_TXT = re.compile(r'(?<!\d)(\d{1,2})[./-](\d{1,2})[./-](20\d{2})(?!\d)|(?<!\d)(20\d{2})-(\d{1,2})-(\d{1,2})(?!\d)')


def mkey(d):
    return f'{d.year:04d}-{d.month:02d}'


def poprzedni(m):
    y, mm = map(int, m.split('-'))
    return f'{y - 1:04d}-12' if mm == 1 else f'{y:04d}-{mm - 1:02d}'


def sha1(path):
    h = hashlib.sha1()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


# ------------------------------------------------------------------ rozpoznawanie plików
def miesiace_pliku(path):
    """Zwraca (rodzaj, Counter miesięcy). rodzaj: 'rejestr' (arkusze-miesiące), 'dane', 'bez_dat', 'obraz', 'inne'."""
    low = path.lower()
    if low.endswith(OBRAZY):
        return 'obraz', Counter()
    if not low.endswith(DANE):
        return 'inne', Counter()
    c = Counter()
    try:
        if low.endswith('.pdf'):
            tx, _, _ = bank_pdf.parse_pdf(path)
            c.update(t['date'][:7] for t in tx)
            return 'dane', c
        if low.endswith(('.csv', '.txt')):
            raw = open(path, 'rb').read()
            text = raw.decode('utf-8', 'replace')
            for m in DATA_TXT.finditer(text[:400000]):
                y, mo = (m.group(3), m.group(2)) if m.group(1) else (m.group(4), m.group(5))
                if 1 <= int(mo) <= 12:
                    c[f'{int(y):04d}-{int(mo):02d}'] += 1
            return ('dane' if c else 'bez_dat'), c
        wb = load_workbook(path, read_only=True, data_only=True)
        if any(ARKUSZ_MIESIAC.match(ws.title.strip()) for ws in wb.worksheets):
            return 'rejestr', c
        head = ' '.join(str(v) for ws in wb.worksheets[:1] for row in ws.iter_rows(max_row=3, values_only=True) for v in row if v)
        if 'pozyskanie pacjenta' in head.lower():   # lista pacjentów i źródeł — wspólna dla wszystkich miesięcy
            return 'rejestr', c
        for ws in wb.worksheets:
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i > 5000:
                    break
                for v in row:
                    if isinstance(v, datetime.datetime) and 2000 < v.year < 2100:
                        c[mkey(v)] += 1
                    elif isinstance(v, str) and len(v) < 40:
                        m = DATA_TXT.search(v)
                        if m:
                            y, mo = (m.group(3), m.group(2)) if m.group(1) else (m.group(4), m.group(5))
                            if 1 <= int(mo) <= 12:
                                c[f'{int(y):04d}-{int(mo):02d}'] += 1
        wb.close()
    except Exception:   # noqa: BLE001 — plik nieczytelny: traktujemy jak bez dat
        return 'bez_dat', c
    return ('dane' if c else 'bez_dat'), c


def przypisz_miesiace(folder):
    """Pliki z folderu → {miesiąc: [pliki]}, pliki wspólne dla wszystkich miesięcy (rejestr faktur, lista pozyskania), pominięte."""
    pliki, pominiete = [], []
    for name in sorted(os.listdir(folder)):
        path = os.path.join(folder, name)
        if not os.path.isfile(path) or name.startswith(('.', '~$')) or name == USTAWIENIA:
            continue
        if name.startswith(('Raport_kliniki_', 'Log_')) or name.lower() == 'desktop.ini':   # własne wyniki aplikacji — nigdy jako dane
            continue
        if name.lower().endswith(('.crdownload', '.part', '.tmp', '.download')):
            continue
        if time.time() - os.path.getmtime(path) < 20:   # plik jeszcze się zapisuje — weźmiemy go przy następnym sprawdzeniu
            continue
        pliki.append(path)
    info = {p: miesiace_pliku(p) for p in pliki}
    rejestry = [p for p, (r, _) in info.items() if r == 'rejestr']
    przydzial = {}
    for p, (r, c) in info.items():
        if r == 'dane':
            przydzial[p] = c.most_common(1)[0][0]
    # pliki bez dat (np. «Raport pozyskania», «Średnia długość wizyty», «Status wizyt»): miesiąc plików z tego samego eksportu
    for p, (r, c) in info.items():
        if r == 'obraz':
            pominiete.append((p, 'zrzut ekranu — aplikacja nie odczytuje obrazów; proszę wyeksportować raport z Felgdent do Excela'))
        elif r == 'inne':
            pominiete.append((p, 'nieobsługiwany format'))
        elif r == 'bez_dat':
            st = STEMPEL.search(os.path.basename(p))
            mies = None
            if st:
                same = Counter(przydzial[q] for q in przydzial if STEMPEL.search(os.path.basename(q)) and
                               STEMPEL.search(os.path.basename(q)).group(0) == st.group(0))
                same_day = Counter(przydzial[q] for q in przydzial if STEMPEL.search(os.path.basename(q)) and
                                   STEMPEL.search(os.path.basename(q)).group(1, 2, 3) == st.group(1, 2, 3))
                if same:
                    mies = same.most_common(1)[0][0]
                elif same_day:
                    mies = same_day.most_common(1)[0][0]
                else:
                    mies = poprzedni(f'{st.group(3)}-{st.group(2)}')
            else:
                d = datetime.date.fromtimestamp(os.path.getmtime(p))
                mies = poprzedni(mkey(d))
            przydzial[p] = mies
    po_miesiacach = {}
    for p, m in przydzial.items():
        po_miesiacach.setdefault(m, []).append(p)
    return po_miesiacach, rejestry, pominiete


# ------------------------------------------------------------------ ustawienia
def utworz_ustawienia(path):
    """Nowy plik ustawień z szablonu: tylko arkusze ustawień + «Korekty faktur»."""
    tmp = path + '.tmp.xlsx'
    R.prepare_workbook(None, datetime.date.today().replace(day=1), tmp)
    wb = load_workbook(tmp)
    keep = ('Довідники', 'Правила банку', 'Налаштування', 'Послуги', 'Імпорт-налаштування')
    for ws in list(wb.worksheets):
        if ws.title not in keep:
            wb.remove(ws)
    dodaj_korekty(wb)
    dodaj_znanylekarz(wb)
    R.polonizacja.polonizuj(wb)
    wb.save(path)
    os.remove(tmp)


def spolszcz_ustawienia(path, kopia_dir):
    """Plik ustawień z ukraińskimi nazwami arkuszy (wersja 1.0) → polski; kopia starego pliku lokalnie."""
    try:
        wb = load_workbook(path)
        if 'Довідники' not in wb.sheetnames:
            return False
        os.makedirs(kopia_dir, exist_ok=True)
        shutil.copy(path, os.path.join(kopia_dir, 'Ustawienia_kliniki_przed_spolszczeniem.xlsx'))
        R.polonizacja.polonizuj(wb)
        wb.save(path)
        return True
    except (OSError, PermissionError):
        return False


def dodaj_znanylekarz(wb):
    if 'ZnanyLekarz' in wb.sheetnames:
        return
    ws = wb.create_sheet('ZnanyLekarz', 1)
    for col, (h, w) in enumerate((('Miesiąc (np. 01.10.2026)', 22), ('Lekarz', 26), ('Umówione wizyty razem', 20),
                                  ('Umówione online przez pacjentów', 26)), start=1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E5A')
        ws.column_dimensions[c.column_letter].width = w
    ws['F1'] = ('Przepisz co miesiąc z panelu ZnanyLekarz: Statystyki → Rezerwacje i reputacja, okres = cały miesiąc, '
                'tabela pod wykresem (jeden wiersz na lekarza). Tylko statystyka — nie zmienia przychodu.')
    ws['F1'].alignment = Alignment(wrap_text=True); ws.column_dimensions['F'].width = 60
    for r in range(2, 300):
        ws.cell(row=r, column=1).number_format = 'mm.yyyy'


def dodaj_korekty(wb):
    if 'Korekty faktur' in wb.sheetnames:
        return
    ws = wb.create_sheet('Korekty faktur', 0)
    for col, (h, w) in enumerate((('Numer faktury', 24), ('Firma (opcjonalnie)', 22), ('Miesiąc kosztu (np. 01.09.2026)', 22),
                                  ('Kategoria (opcjonalnie)', 40), ('Uwagi', 40), ('Data płatności (opcjonalnie)', 20)), start=1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E5A')
        ws.column_dimensions[c.column_letter].width = w
    ws['H1'] = ('Tu wpisuje się wyjątki: np. faktura lekarza za inny miesiąc (kolumna C) albo inna kategoria (kolumna D). '
                'Lekarze i %: arkusz «Довідники». Słowa → kategorie firm: arkusz «Правила банку».')
    ws['H1'].alignment = Alignment(wrap_text=True); ws.column_dimensions['H'].width = 70
    for r in range(2, 200):
        ws.cell(row=r, column=3).number_format = 'dd.mm.yyyy'
        ws.cell(row=r, column=6).number_format = 'dd.mm.yyyy'


# ------------------------------------------------------------------ porównanie wersji
ARKUSZE_PORownania = ('Raport', 'Usługi')
LISTY = {'Należności': (1, 2, 4), 'Koszty bez faktury': (1, 3, 4)}   # kolumny klucza (wiersz = pozycja listy)


def _rowna(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 0.005
    if isinstance(a, datetime.datetime) and isinstance(b, datetime.datetime):
        return a == b
    return (a if a not in ('', None) else None) == (b if b not in ('', None) else None)


def porownaj(stary_wart, nowy_wart):
    """Lista zmian: (arkusz, komórka, opis wiersza, było, jest)."""
    zmiany = []
    if not stary_wart or not os.path.exists(stary_wart):
        return zmiany
    a, b = load_workbook(stary_wart, data_only=True), load_workbook(nowy_wart, data_only=True)
    for name in ARKUSZE_PORownania:
        if name not in a.sheetnames or name not in b.sheetnames:
            continue
        wa, wb_ = a[name], b[name]
        maxr, maxc = max(wa.max_row, wb_.max_row), min(max(wa.max_column, wb_.max_column), 14)
        for r in range(4, maxr + 1):
            for c in range(2, maxc + 1):
                x, y = wa.cell(r, c).value, wb_.cell(r, c).value
                if isinstance(y, str) and y.startswith('='):
                    continue
                if not _rowna(x, y):
                    label = wb_.cell(r, 1).value
                    if c >= 6 and isinstance(wb_.cell(r, 5).value, str):   # tabele po prawej stronie raportu (kolumny E…)
                        label = wb_.cell(r, 5).value
                    zmiany.append((name, wb_.cell(r, c).coordinate, str(label or '')[:60], x, y))
    for name, key in LISTY.items():
        if name not in a.sheetnames or name not in b.sheetnames:
            continue
        def rows(ws):
            out = {}
            for r in range(2, ws.max_row + 1):
                vals = [ws.cell(r, c).value for c in range(1, 9)]
                if vals[0] is None:
                    continue
                out[tuple(str(vals[k - 1]) for k in key)] = (r, vals)
            return out
        ra, rb = rows(a[name]), rows(b[name])
        for k, (r, vals) in rb.items():
            if k not in ra:
                zmiany.append((name, f'A{r}', ' / '.join(k)[:60], None, 'nowa pozycja'))
            elif any(not _rowna(x, y) for x, y in zip(ra[k][1], vals)):
                zmiany.append((name, f'A{r}', ' / '.join(k)[:60], 'zmieniona', 'zmieniona'))
    return zmiany


def zaznacz_zmiany(path_xlsx, zmiany, kiedy):
    """Fioletowe tło + ramka na zmienionych komórkach i arkusz «Zmiany»."""
    wb = load_workbook(path_xlsx)
    ramka = Border(left=FIOLET_RAMKA, right=FIOLET_RAMKA, top=FIOLET_RAMKA, bottom=FIOLET_RAMKA)
    for name, coord, _, _, _ in zmiany:
        ws = wb[name]
        cells = [ws[coord]]
        if name in LISTY:   # cały wiersz listy
            r = ws[coord].row
            cells = [ws.cell(r, c) for c in range(1, 9)]
        for cell in cells:
            cell.fill = FIOLET
            cell.border = ramka
    if 'Zmiany' in wb.sheetnames:
        wb.remove(wb['Zmiany'])
    ws = wb.create_sheet('Zmiany', 1)
    ws.sheet_properties.tabColor = '8E44AD'
    ws['A1'] = f'ZMIANY WZGLĘDEM POPRZEDNIEJ WERSJI RAPORTU (przeliczono {kiedy})'
    ws['A1'].font = Font(bold=True, size=13, color='5B2C6F')
    heads = ('Arkusz', 'Komórka', 'Wiersz', 'Było', 'Jest')
    for i, h in enumerate(heads, start=1):
        c = ws.cell(row=2, column=i, value=h)
        c.font = Font(bold=True); c.fill = FIOLET
    for r, z in enumerate(zmiany, start=3):
        for i, v in enumerate(z, start=1):
            ws.cell(row=r, column=i, value=v.strftime('%d.%m.%Y') if isinstance(v, datetime.datetime) else v)
    if not zmiany:
        ws['A3'] = 'Brak zmian.'
    for col, w in zip('ABCDE', (18, 10, 60, 18, 18)):
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(path_xlsx)


# ------------------------------------------------------------------ przetwarzanie
class PlikOtwarty(Exception):
    pass


class Aplikacja:
    def __init__(self, folder, kopia=None, log=print):
        self.folder = os.path.abspath(folder)
        self.kopia = kopia
        self.log = log
        self.raporty = os.path.join(self.folder, 'Raporty')
        if self.kopia and os.path.abspath(self.kopia).rstrip('\\/') in (self.folder, self.raporty):
            self.kopia = None   # kopia w tym samym miejscu = pliki dublowałyby się
        root = os.environ.get('LOCALAPPDATA') or os.path.join(os.path.expanduser('~'), '.raporty_kliniki')
        tag = re.sub(r'[^A-Za-z0-9_-]+', '_', os.path.basename(self.folder))[:30] + '_' + hashlib.sha1(self.folder.encode()).hexdigest()[:8]
        self.dane = os.path.join(root, 'RaportyKliniki', tag)
        self.archiwum = os.path.join(self.dane, 'archiwum')
        self.logi = os.path.join(self.dane, 'logi')
        self._przenies_stare()
        self.stan_path = os.path.join(self.dane, 'stan.json')
        self.zgloszone = set()
        self.cicho = False

    def _przenies_stare(self):
        """Wersja 1.0 trzymała dane robocze w folderze «Raporty» (na Dysku Google) — przenosimy je lokalnie."""
        stare = os.path.join(self.raporty, '.dane')
        try:
            if os.path.isdir(stare) and not os.path.exists(self.stan_path_for()):
                os.makedirs(os.path.dirname(self.dane), exist_ok=True)
                shutil.copytree(stare, self.dane, dirs_exist_ok=True)
            if os.path.isdir(stare):
                shutil.rmtree(stare, ignore_errors=True)
            arch = os.path.join(self.raporty, 'archiwum')
            if os.path.isdir(arch):
                os.makedirs(self.archiwum, exist_ok=True)
                for n in os.listdir(arch):
                    shutil.move(os.path.join(arch, n), os.path.join(self.archiwum, n))
                os.rmdir(arch)
            if os.path.isdir(self.raporty):
                for n in os.listdir(self.raporty):
                    if n.startswith('Log_') and n.endswith('.txt'):
                        os.makedirs(self.logi, exist_ok=True)
                        shutil.move(os.path.join(self.raporty, n), os.path.join(self.logi, n))
            shutil.rmtree(os.path.join(self.dane, 'tmp_wart'), ignore_errors=True)
        except OSError:
            pass

    def stan_path_for(self):
        return os.path.join(self.dane, 'stan.json')

    def stan(self):
        try:
            return json.load(open(self.stan_path, encoding='utf-8'))
        except (OSError, ValueError):
            return {}

    def zapisz_stan(self, s):
        os.makedirs(self.dane, exist_ok=True)
        json.dump(s, open(self.stan_path, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

    def uruchom(self, wymus=False):
        """Jedno przejście: wykrywa nowe / zmienione pliki i przelicza potrzebne miesiące. Zwraca listę zbudowanych miesięcy."""
        os.makedirs(self.raporty, exist_ok=True)
        ust = os.path.join(self.folder, USTAWIENIA)
        if not os.path.exists(ust):
            self.log('Tworzę plik ustawień: ' + USTAWIENIA + ' (proszę uzupełnić lekarzy i % w arkuszu «Довідники»)')
            utworz_ustawienia(ust)
        try:   # nowe arkusze w starszym pliku ustawień
            wbu = load_workbook(ust)
            if 'ZnanyLekarz' not in wbu.sheetnames:
                dodaj_znanylekarz(wbu)
                wbu.save(ust)
                self.log('Do pliku ustawień dodano arkusz «ZnanyLekarz» (statystyki rezerwacji).')
        except OSError:
            pass
        if spolszcz_ustawienia(ust, self.dane):
            self.log('Plik ustawień przetłumaczony na polski (stara wersja zapisana w danych aplikacji).')
        po_mies, rejestry, pominiete = przypisz_miesiace(self.folder)
        for p, why in pominiete:
            if p not in self.zgloszone:
                self.zgloszone.add(p)
                self.log(f'Pominięto: {os.path.basename(p)} — {why}')
        if not po_mies:
            if not self.cicho:
                self.log('W folderze nie ma jeszcze plików z danymi.')
            self.cicho = True
            return []
        stan = self.stan()
        ust_hash = sha1(ust)
        rej_hash = [sha1(p) for p in rejestry]
        zbudowane, lancuch_zmieniony = [], False
        prev_fp = ''
        for m in sorted(po_mies):
            pliki = sorted(po_mies[m]) + [p for p in rejestry if p not in po_mies[m]]
            fp = hashlib.sha1(json.dumps([WERSJA, m, ust_hash, rej_hash, prev_fp,
                                          [(os.path.basename(p), sha1(p)) for p in pliki]]).encode()).hexdigest()
            xlsx = os.path.join(self.raporty, f'Raport_kliniki_{m}.xlsx')
            potrzebny = wymus or lancuch_zmieniony or stan.get(m, {}).get('fp') != fp or not os.path.exists(xlsx)
            if potrzebny:
                self.cicho = False
                try:
                    self.zbuduj_miesiac(m, pliki, stan)
                except PlikOtwarty as e:
                    self.log(f'   ⚠ {e} — proszę zamknąć ten plik w Excelu; spróbuję ponownie za minutę.')
                    return zbudowane
                stan[m] = {'fp': fp, 'pliki': [os.path.basename(p) for p in pliki], 'kiedy': time.strftime('%Y-%m-%d %H:%M')}
                self.zapisz_stan(stan)
                zbudowane.append(m)
                lancuch_zmieniony = True
            prev_fp = fp
        if not zbudowane and not self.cicho:
            self.log('Brak nowych plików — raporty są aktualne.')
        self.cicho = True
        return zbudowane

    def zbuduj_miesiac(self, m, pliki, stan):
        y, mm = map(int, m.split('-'))
        xlsx = os.path.join(self.raporty, f'Raport_kliniki_{m}.xlsx')
        pdf = xlsx[:-5] + '.pdf'
        wewn_dir = os.path.join(self.dane, 'wewnetrzne')   # wersje robocze silnika (ciągłość miesięcy)
        wewn = os.path.join(wewn_dir, f'Raport_kliniki_{m}.xlsx')
        prev = os.path.join(wewn_dir, f'Raport_kliniki_{poprzedni(m)}.xlsx')
        if not os.path.exists(prev):   # raporty z wersji 1.0 leżały tylko w «Raporty»
            stary = os.path.join(self.raporty, f'Raport_kliniki_{poprzedni(m)}.xlsx')
            if os.path.exists(stary) and 'Налаштування' in load_workbook(stary, read_only=True).sheetnames:
                prev = stary
        self.log(f'— {m}: przeliczam ({len(pliki)} plików)…')
        nowy_tmp = os.path.join(self.dane, f'nowy_{m}.xlsx')
        os.makedirs(self.dane, exist_ok=True)
        log = R.zbuduj(datetime.date(y, mm, 1), pliki, prev if os.path.exists(prev) else None, nowy_tmp,
                       os.path.join(self.folder, USTAWIENIA))
        os.makedirs(self.logi, exist_ok=True)
        open(os.path.join(self.logi, f'Log_{m}.txt'), 'w', encoding='utf-8').write('\n'.join(log))
        for line in log:
            if line.startswith(('❌', '⚠')):
                self.log('   ' + line)
        # porównanie z poprzednią wersją tego miesiąca
        wart_dir = os.path.join(self.dane, 'wartosci')
        stare = os.path.join(wart_dir, f'Raport_kliniki_{m}.xlsx')
        stare_kopia = None
        if os.path.exists(stare):
            stare_kopia = os.path.join(self.dane, f'stare_{m}.xlsx')
            shutil.copy(stare, stare_kopia)
        nowe_wart = R.przelicz_kopie(nowy_tmp, os.path.join(self.dane, 'tmp_wart'))
        zmiany = porownaj(stare_kopia, nowe_wart)
        kiedy = time.strftime('%d.%m.%Y %H:%M')
        if stare_kopia:
            zaznacz_zmiany(nowy_tmp, zmiany, kiedy)
            self.log(f'   zmian względem poprzedniej wersji: {len(zmiany)} (zaznaczone na fioletowo, arkusz «Zmiany»)' if zmiany
                     else '   liczby bez zmian względem poprzedniej wersji')
        # archiwum poprzedniej wersji, nowa wersja na miejsce
        for src in (xlsx, pdf):
            if os.path.exists(src):
                try:
                    with open(src, 'r+b'):
                        pass
                except OSError:
                    raise PlikOtwarty(f'Plik {os.path.basename(src)} jest otwarty')
        if os.path.exists(xlsx):
            os.makedirs(self.archiwum, exist_ok=True)
            stamp = time.strftime('%Y%m%d-%H%M')
            for src in (xlsx, pdf):
                if os.path.exists(src):
                    base, ext = os.path.splitext(os.path.basename(src))
                    shutil.move(src, os.path.join(self.archiwum, f'{base}_{stamp}{ext}'))
            stare_w = sorted(n for n in os.listdir(self.archiwum) if n.startswith(f'Raport_kliniki_{m}_'))
            for n in stare_w[:-6]:   # zostają 3 ostatnie wersje (xlsx + pdf)
                os.remove(os.path.join(self.archiwum, n))
        os.makedirs(wewn_dir, exist_ok=True)
        shutil.move(nowy_tmp, wewn)
        for t in R.wersja_polska(wewn, xlsx):
            self.log(f'   ⚠ tekst bez tłumaczenia: {t}')
        os.makedirs(wart_dir, exist_ok=True)
        shutil.move(nowe_wart, stare)
        if stare_kopia:
            os.remove(stare_kopia)
        shutil.rmtree(os.path.join(self.dane, 'tmp_wart'), ignore_errors=True)
        R.render_pdf(xlsx, pdf)
        self.log(f'   gotowe: {os.path.basename(pdf)}, {os.path.basename(xlsx)}')
        if self.kopia:
            try:
                os.makedirs(self.kopia, exist_ok=True)
                for src in (xlsx, pdf):
                    try:
                        shutil.copy(src, os.path.join(self.kopia, os.path.basename(src)))
                    except PermissionError:
                        self.log(f'   ⚠ {os.path.basename(src)} jest otwarty w kopii — zamknij go, skopiuję przy następnej zmianie')
                self.log(f'   kopia: {self.kopia}')
            except OSError as e:
                self.log(f'   ⚠ nie udało się skopiować do {self.kopia}: {e}')
