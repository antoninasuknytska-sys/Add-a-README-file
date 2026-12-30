# Звіти стоматологічної клініки

| Файл | Що це |
|---|---|
| `Zvity_kliniki.xlsx` | Шаблон з демо-даними: звіти польською «Raport» і «Rok», аркуші даних, довідники. Кольори: зелений = добре, оранжевий = середньо, червоний = погано. |
| `apps-script/` | Скрипт для Google Таблиць: меню «🦷 Звіти клініки», завантаження файлів, імпорт з папки Drive, PDF (польською) і кольоровий лист 15-го о 21:00. |
| `raport_miesieczny.py` | **Raport miesięczny z plików** (Felgdent XLSX, wyciąg bankowy PDF/CSV, rejestr faktur XLSX) → Excel + PDF. Patrz niżej. |
| `aplikacja/` | **Aplikacja na laptopa «Raporty kliniki»**: pilnuje folderu z plikami, sama rozpoznaje miesiące, przelicza raporty (PDF + Excel), zaznacza zmiany na fioletowo. Instrukcja: `aplikacja/INSTRUKCJA.txt`. Paczki dla Windows/Mac buduje GitHub Actions (`.github/workflows/aplikacja-raporty.yml`). |
| `silnik/` | Czytnik wyciągu PDF (Erste / Santander «Mini Firma») i uruchamianie logiki importu poza Google. |
| `build_template.py` | Збирає шаблон заново: `python3 build_template.py Zvity_kliniki.xlsx tests/defaults.json` |
| `tests/` | Тести логіки імпорту на зразках файлів (mBank, PKO, Google Ads, KSeF, Felgdent, Booksy). |

## Встановлення скрипта
1. Google Drive → завантажити `Zvity_kliniki.xlsx` → Файл → Зберегти як Google Таблиці.
2. Розширення → Apps Script → створити файли `Import.gs`, `Kod.gs`, `Raport.gs`, `Dialog.html` і вставити код з `apps-script/`.
3. Налаштування проєкту → «Показувати файл маніфесту» → вставити `appsscript.json`.
4. У `Raport.gs` вписати пошту (`EMAIL`), зберегти, оновити таблицю.
5. Меню «🦷 Звіти клініки» → «Увімкнути автоматику».

## Тести
```
node tests/test_import.js
python3 tests/export_wb.py Zvity_kliniki.xlsx /tmp/wb.json && node tests/test_kod_mock.js /tmp/wb.json
```
`test_kod_mock.js` перевіряє `Kod.gs` на імітації Google Таблиць, а не в справжньому Google.

## Raport miesięczny z plików (bez Google)
```
python3 raport_miesieczny.py --miesiac 2026-11 --pliki <folder z plikami> --poprzedni Raport_kliniki_2026-10.xlsx --wyjscie <folder>
```
- **Pliki:** Felgdent (Status wizyt oraz wpłat, Koszty i wpłaty, Raport pozyskania pacjenta, Średnia długość wizyty, Raport przesunięć wizyt), wyciąg bankowy (PDF z Erste albo CSV/XLSX), rejestr faktur (XLSX, arkusz miesiąca np. «112026»).
- **`--poprzedni`:** raport z poprzedniego miesiąca. Z niego przechodzą ustawienia (lekarze i %, reguły kategorii, progi kolorów, usługi) oraz historia (porównanie miesięcy, arkusz «Rok»). Ustawienia żyją w pliku raportu, nie w kodzie.
- **Wynik:** `Raport_kliniki_RRRR-MM.xlsx` (cały skoroszyt), `Raport_kliniki_RRRR-MM.pdf` (Raport + Należności), `Log_importu_RRRR-MM.txt`.
- **Raport zawiera:** P&L, cashflow (saldo początkowe → wpływy → wydatki wg grup → saldo końcowe), TOP 15 kosztów, opłacalność lekarzy, TOP 10 najbardziej dochodowych i 10 najmniej opłacalnych usług (pełna lista w arkuszu «Usługi»), sprzedaż akcesoriów, średni czas wizyty i średni rachunek, obłożenie foteli, źródła pacjentów, faktury nieopłacone/przeterminowane, listę nieopłaconych wizyt.
- **Wymaga:** Python 3 + openpyxl, Node.js, LibreOffice, `pdftotext`.
- **Dane klientów** powstają tylko w folderze `--wyjscie` i nie trafiają do repozytorium.

Testy czytnika PDF: `python3 tests/test_bank_pdf.py`
