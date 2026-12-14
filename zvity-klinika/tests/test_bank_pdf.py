"""Test czytnika wyciągu PDF (układ Erste / Santander «Mini Firma») na sztucznym tekście z `pdftotext -layout`."""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', 'silnik'))
import bank_pdf

SAMPLE = """
  DATA          OPIS TRANSAKCJI                                                     OBCIĄŻENIA     UZNANIA          SALDO

 2026­10­01     Saldo początkowe:                                                                                  1.000,00

   2026­10­01   2026­10­01 UZNANIE /OPF/X/////1\\2\\986 93287,00 ­25,78                       2.500,00     3.500,00
                FISERV POLSKA SPÓŁKA AKCYJNA ALEJE JEROZOLIMSKIE 100
                WARSZAWA PL ELIXIR 01­10­2026
   2026­10­02   2026­10­02 PRZELEW ELIXIR ­ ONLINE FV 12/2026                    1.250,50                  2.249,50
                TESTOWA FIRMA SP. Z O.O. 12345678901234567890123456
Erste Bank Polska S.A.­10902529 Dokument pochodzi z naszego systemu i nie wymaga podpisu.
   2026­10­31   2026­10­31 OPŁATA/PROWIZJA Opłata za przelew                             9,50                  2.240,00
                Saldo końcowe:                                                      1.260,00       2.500,00      2.240,00
"""
tx, opening, closing = bank_pdf.parse_text(SAMPLE)
assert len(tx) == 3, tx
assert opening == 1000.0 and closing == 2240.0
assert [t['amount'] for t in tx] == [2500.0, -1250.5, -9.5], [t['amount'] for t in tx]
assert tx[0]['more'][0].startswith('FISERV') and tx[1]['more'][0].startswith('TESTOWA FIRMA')
assert tx[-1]['balance'] == closing
rows = bank_pdf.to_rows(tx)
assert rows[0] == ['Data operacji', 'Kwota', 'Kontrahent', 'Opis', 'Saldo po operacji'] and rows[2][1] == -1250.5 and rows[2][4] == 2249.5
print('OK — czytnik wyciągu PDF')
