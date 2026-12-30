"""Wyciąg bankowy w PDF (Erste Bank Polska / dawny Santander, «Mini Firma») → wiersze tabeli.

Kwotę operacji liczymy jako różnicę sald (saldo po operacji − saldo poprzednie), więc nie trzeba
odgadywać, czy liczba stoi w kolumnie OBCIĄŻENIA czy UZNANIA. Wynik zgadza się z «Saldo końcowe».
Wymaga programu `pdftotext` (poppler-utils).
"""
import re
import subprocess
import sys

NUM = r'-?\d{1,3}(?:\.\d{3})*,\d{2}'


def _num(s):
    return float(s.replace('.', '').replace(',', '.'))


def parse_text(text):
    """Tekst z `pdftotext -layout` → (operacje, saldo_początkowe, saldo_końcowe)."""
    lines = text.replace('­', '-').split('\n')
    tx, cur, prev, opening, closing = [], None, None, None, None
    for line in lines:
        if 'Saldo początkowe' in line:
            found = re.findall(NUM, line)
            if found:
                prev = opening = _num(found[-1])
            continue
        if 'Saldo końcowe' in line:
            found = re.findall(NUM, line)
            if found:
                closing = _num(found[-1])
            cur = None
            continue
        m = re.match(r'\s{2,}(\d{4}-\d{2}-\d{2})\s+(\d{4}-\d{2}-\d{2})\s+(.*)$', line)
        if m and prev is not None:
            nums = re.findall(r'(?<![\d,])' + NUM + r'(?![\d,])', m.group(3))
            if not nums:
                continue
            saldo = _num(nums[-1])
            amount = round(saldo - prev, 2)
            prev = saldo
            desc = re.split(r'\s{3,}', m.group(3).strip())[0]
            cur = {'date': m.group(1), 'amount': amount, 'balance': saldo, 'desc': desc, 'more': []}
            tx.append(cur)
            continue
        if cur and re.match(r'\s{12,}\S', line) and 'Erste Bank' not in line and 'Dokument pochodzi' not in line and len(cur['more']) < 3:
            cur['more'].append(re.sub(r'\s{2,}', ' ', line.strip()))
    return tx, opening, closing


def parse_text_plain(text):
    """Tekst z pypdf (bez układu kolumn): opis w pierwszym wierszu, potem kontrahent, potem wiersz «kwota saldo»."""
    lines = [l.replace('\u00a0', ' ').replace('\u00ad', '-').rstrip() for l in text.split('\n')]
    tx, cur, prev, opening, closing = [], None, None, None, None
    only_nums = re.compile(r'^[\s\d.,\-]*\d,\d{2}\s*$')
    for line in lines:
        st = line.strip()
        if not st:
            continue
        if 'Saldo początkowe' in st:
            found = re.findall(NUM, st)
            if found:
                prev = opening = _num(found[-1])
            continue
        if 'Saldo końcowe' in st:
            found = re.findall(NUM, st)
            if found:
                closing = _num(found[-1])
            cur = None
            continue
        if 'Erste Bank' in st or 'Dokument pochodzi' in st or st.startswith('DATA '):
            continue
        m = re.match(r'^(\d{4}-\d{2}-\d{2})\s+(\d{4}-\d{2}-\d{2})\s+(.*)$', st)
        if m and prev is not None:
            cur = {'date': m.group(1), 'amount': None, 'balance': None, 'desc': m.group(3).strip(), 'more': []}
            tx.append(cur)
            continue
        if cur is None:
            continue
        if cur['balance'] is None and only_nums.match(st):
            nums = [_num(x) for x in re.findall(NUM, st)]
            # wiersz «kwota saldo»: pierwsza liczba = |saldo − poprzednie saldo| (inaczej to dalszy ciąg opisu, np. «3550,00 -42,09»)
            if len(nums) >= 2 and abs(abs(nums[0]) - abs(nums[-1] - prev)) < 0.005:
                cur['amount'], cur['balance'], prev = round(nums[-1] - prev, 2), nums[-1], nums[-1]
                continue
        if cur['balance'] is None and len(cur['more']) < 3:
            cur['more'].append(re.sub(r'\s{2,}', ' ', st))
    tx = [t for t in tx if t['balance'] is not None]
    for t in tx:   # opis: wiersz «58.50 PLN Allegro» to część opisu, kontrahent zostaje pierwszy
        t['desc'] = re.sub(r'\s{2,}', ' ', t['desc'])
    return tx, opening, closing


def _pdf_text_layout(path):
    try:
        return subprocess.run(['pdftotext', '-layout', path, '-'], capture_output=True, check=True).stdout.decode('utf-8', 'replace')
    except (OSError, subprocess.CalledProcessError):
        return None


def parse_pdf(path):
    tx, opening, closing = [], None, None
    text = _pdf_text_layout(path)
    if text:
        tx, opening, closing = parse_text(text)
    if not tx:   # bez programu pdftotext (np. w aplikacji na laptopie): czysty Python
        from pypdf import PdfReader
        text = '\n'.join(page.extract_text() or '' for page in PdfReader(path).pages)
        tx, opening, closing = parse_text_plain(text)
    if not tx:
        raise ValueError('Nie rozpoznano operacji w PDF (obsługiwany układ: Erste / Santander «Mini Firma»).')
    if closing is not None and abs(tx[-1]['balance'] - closing) > 0.01:
        raise ValueError(f'Saldo końcowe się nie zgadza: {tx[-1]["balance"]} ≠ {closing}')
    return tx, opening, closing


def to_rows(tx):
    """Operacje → wiersze w formacie importu banku (nagłówek + dane)."""
    rows = [['Data operacji', 'Kwota', 'Kontrahent', 'Opis', 'Saldo po operacji']]
    for t in tx:
        more = t['more']
        counterparty = more[0] if more else ''
        rows.append([{'$d': t['date'] + 'T00:00:00'}, t['amount'], counterparty, (t['desc'] + ' ' + ' '.join(more[1:])).strip(), t['balance']])
    return rows


if __name__ == '__main__':
    tx, o, c = parse_pdf(sys.argv[1])
    print(len(tx), 'operacji; saldo początkowe', o, 'końcowe', c,
          'wpływy', round(sum(t['amount'] for t in tx if t['amount'] > 0), 2),
          'wydatki', round(sum(t['amount'] for t in tx if t['amount'] < 0), 2))
