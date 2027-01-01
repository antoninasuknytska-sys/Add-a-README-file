"""Raport zbiorczy Booksy («business-performance-report.xlsx») → wiersze arkusza «Booksy».

Arkusz «Booksy»: A–C = miesiąc / wskaźnik / wartość (dla sekcji 16 raportu), E–M = lista wizyt.
"""
import datetime, re

OKRES = re.compile(r'od\s+(\d{1,2})\.(\d{1,2})\.(20\d{2})')


def jest_booksy(wb):
    names = set(wb.sheetnames)
    return 'Efektywność biznesu' in names or ('Lista wizyt' in names and 'Podsumowanie' in names)


def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(' ', '').replace(',', '.'))
    except (TypeError, ValueError):
        return None


def _godz(v):
    m = re.match(r'(\d+)h:(\d+)min', str(v or ''))
    return round(int(m.group(1)) + int(m.group(2)) / 60, 2) if m else None


def _rows(ws):
    return [[c for c in r] for r in ws.iter_rows(values_only=True)]


def _find(rows, label):
    """Pierwszy wiersz z komórką = label → liczby występujące po niej."""
    for r in rows:
        for i, v in enumerate(r):
            if isinstance(v, str) and v.strip() == label:
                return [x for x in r[i + 1:] if x is not None]
    return None


def parsuj(wb):
    """Zwraca (miesiąc: date, wskaźniki: [(nazwa, wartość)], wizyty: [wiersz E–M])."""
    mies = None
    for ws in wb.worksheets:
        for r in ws.iter_rows(max_row=8, values_only=True):
            for v in r:
                m = OKRES.search(str(v or ''))
                if m and not mies:
                    mies = datetime.date(int(m.group(3)), int(m.group(2)), 1)
    wsk = []
    if 'Efektywność biznesu' in wb.sheetnames:
        rows = _rows(wb['Efektywność biznesu'])
        for label, nazwa in (('Zakończone', 'Wizyty zakończone'), ('Anulowane', 'Wizyty anulowane'),
                             ('Nieobecności', 'Nieobecności'), ('Niezakończone', 'Wizyty niezakończone')):
            vals = _find(rows, label)
            if vals:
                wsk.append((nazwa, _num(vals[0]) or 0))
                if label == 'Zakończone':
                    liczby = [x for x in vals if isinstance(x, (int, float))]
                    if len(liczby) >= 3:   # ilość, %, [czas], wartość usług
                        wsk.append(('Wartość zakończonych wizyt, zł', float(liczby[2])))
        for label, nazwa in (('Nowi', 'Nowi klienci'), ('Powracający', 'Powracający klienci'), ('Nieaktywni', 'Nieaktywni klienci')):
            vals = _find(rows, label)
            if vals:
                wsk.append((nazwa, _num(vals[0]) or 0))
    if 'Nowi klienci z Boost' in wb.sheetnames:
        rows = _rows(wb['Nowi klienci z Boost'])
        for label, nazwa in (('Zakończone wizyty klientów pozyskanych przez Boost', 'Wizyty z Boost'),
                             ('Prowizja Booksy brutto', 'Prowizja Boost brutto, zł'),
                             ('Przychód brutto z pierwszych wizyt klientów pozyskanych przez Boost', 'Przychód z Boost, zł')):
            vals = _find(rows, label)
            if vals and _num(vals[0]) is not None:
                wsk.append((nazwa, _num(vals[0])))
    if 'Efektywność pracowników' in wb.sheetnames:
        rows = _rows(wb['Efektywność pracowników'])
        start = next((i for i, r in enumerate(rows) if 'Pracownik' in r and 'Wizyty' in r), None)
        if start is not None:
            hdr = rows[start]
            ip, iw = hdr.index('Pracownik'), hdr.index('Wizyty')
            for r in rows[start + 1:]:
                if len(r) <= iw or not isinstance(r[ip], str) or not isinstance(r[iw], (int, float)):
                    break
                if r[iw] > 0:
                    wsk.append(('Pracownik: ' + r[ip].strip(), float(r[iw])))
    wizyty = []
    if 'Lista wizyt' in wb.sheetnames:
        rows = _rows(wb['Lista wizyt'])
        start = next((i for i, r in enumerate(rows) if 'ID rezerwacji' in r), None)
        if start is not None:
            hdr = rows[start]
            ix = {h: hdr.index(h) for h in ('Data i godzina', 'ID rezerwacji', 'Kategoria główna', 'Usługa', 'Klient', 'Pracownik',
                                            'Czas trwania usługi', 'Wartość usług') if h in hdr}
            for r in rows[start + 1:]:
                d = r[ix['Data i godzina']] if 'Data i godzina' in ix else None
                m = re.match(r'(\d{1,2})\.(\d{1,2})\.(20\d{2})\s+(\d{1,2}):(\d{2})', str(d or ''))
                if not m:
                    continue
                dt = datetime.datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)), int(m.group(4)), int(m.group(5)))
                g = lambda k: r[ix[k]] if k in ix else None  # noqa: E731
                wizyty.append([dt, datetime.date(dt.year, dt.month, 1), g('Kategoria główna'), g('Usługa'), g('Klient'),
                               g('Pracownik'), _godz(g('Czas trwania usługi')), _num(g('Wartość usług')), g('ID rezerwacji')])
    if not mies and wizyty:
        mies = wizyty[0][1]
    # usługi: liczba rezerwacji na liście (od najmniejszej — raport bierze największe od końca)
    licz = {}
    for w in wizyty:
        if w[3]:
            licz[w[3]] = licz.get(w[3], 0) + 1
    prac = sorted([x for x in wsk if x[0].startswith('Pracownik: ')], key=lambda x: x[1])
    wsk = [x for x in wsk if not x[0].startswith('Pracownik: ')] + prac
    wsk += [('Usługa: ' + k, float(v)) for k, v in sorted(licz.items(), key=lambda x: x[1])]
    return mies, wsk, wizyty


def zapisz(ws, mies, wsk, wizyty):
    """Wstawia dane miesiąca do arkusza «Booksy» (zastępuje poprzednie dane tego miesiąca)."""
    def same(v):
        return isinstance(v, (datetime.date, datetime.datetime)) and v.year == mies.year and v.month == mies.month
    stare_a = [[ws.cell(r, c).value for c in range(1, 4)] for r in range(2, 1001) if ws.cell(r, 1).value is not None]
    stare_e = [[ws.cell(r, c).value for c in range(5, 14)] for r in range(2, 1001) if ws.cell(r, 5).value is not None]
    nowe_a = [x for x in stare_a if not same(x[0])] + [[mies, n, v] for n, v in wsk]
    nowe_e = [x for x in stare_e if not same(x[1])] + wizyty
    for r in range(2, 1001):
        for c in list(range(1, 4)) + list(range(5, 14)):
            ws.cell(r, c).value = None
    for i, x in enumerate(nowe_a[:999], start=2):
        for j, v in enumerate(x, start=1):
            ws.cell(i, j).value = v
    for i, x in enumerate(nowe_e[:999], start=2):
        for j, v in enumerate(x, start=5):
            ws.cell(i, j).value = v
    return len(wsk), len(wizyty)
