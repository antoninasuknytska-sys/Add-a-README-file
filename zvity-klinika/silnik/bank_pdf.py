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


def parse_pdf(path):
    text = subprocess.run(['pdftotext', '-layout', path, '-'], capture_output=True, check=True).stdout.decode('utf-8', 'replace')
    tx, opening, closing = parse_text(text)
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
