"""Polska wersja gotowego skoroszytu: nazwy arkuszy, nagłówki, listy, komunikaty — wszystko po polsku.

Silnik liczy na skoroszycie z ukraińskimi nazwami arkuszy (tak jest zbudowany szablon i import).
Ten moduł robi z gotowego skoroszytu kopię dla użytkownika: zamienia nazwy arkuszy we wszystkich
wzorach, listach wyboru, formatowaniu warunkowym i wykresach, a teksty — jednakowo w danych i we wzorach,
więc wyniki się nie zmieniają.
"""
import re

ARKUSZE = {
    'Візити': 'Wizyty', 'Банк': 'Bank', 'Фактури': 'Faktury', 'Витрати': 'Koszty gotówkowe', 'Персонал': 'Personel',
    'Онлайн-записи': 'Rezerwacje online', 'Пацієнти': 'Pacjenci', 'Felgdent статуси': 'Felgdent statusy',
    'Записи Felgdent': 'Przesunięcia Felgdent', 'Послуги': 'Słownik usług', 'Довідники': 'Słowniki',
    'Правила банку': 'Reguły kategorii', 'Імпорт-налаштування': 'Ustawienia importu', 'Налаштування': 'Ustawienia',
    'Журнал імпорту': 'Dziennik importu',
}
USUN = ('Інструкція',)   # ukraińska instrukcja — jest polska «Instrukcja»

TEKSTY = {
    # statusy, grupy, listy
    'Виконано': 'Wykonana', 'Неявка': 'Nieobecność', 'Скасовано': 'Odwołana', 'Перенесено': 'Przełożona',
    'Так': 'Tak', 'Ні': 'Nie', 'так': 'tak', 'ні': 'nie', 'один із': 'jedno z', 'Пропустити': 'Pominąć',
    'Оплачено': 'Opłacona', 'Не оплачено': 'Nieopłacona', 'Очікує оплати': 'Czeka na płatność', 'Прострочено': 'Po terminie',
    'Персонал погодинно': 'Personel godzinowy', 'Лабораторія (технік)': 'Laboratorium (technik)',
    'Спецпрепарати / імпланти': 'Implanty / preparaty specjalne', 'Лікарі і гігієністки': 'Lekarze i higienistki',
    'Матеріали': 'Materiały', 'Приміщення': 'Lokal', 'Обладнання': 'Sprzęt', 'Маркетинг': 'Marketing',
    'Адміністрування': 'Administracja', 'Фінансові витрати': 'Koszty finansowe', 'Податки і ZUS': 'Podatki i ZUS',
    'Власник (виплата собі)': 'Właściciel (wypłaty i wydatki prywatne)',
    'Надходження': 'Wpływy', 'Надходження: термінал': 'Wpływy: terminal', 'Надходження: PayU raty': 'Wpływy: PayU raty',
    'Надходження: Mediraty': 'Wpływy: Mediraty', 'Надходження: BLIK / перекази пацієнтів': 'Wpływy: BLIK / przelewy pacjentów',
    'Надходження: готівка на рахунок': 'Wpływy: wpłata gotówki na konto', 'Надходження: інше': 'Wpływy: inne',
    'Не рахувати: перекази': 'Nie liczyć: przelewy własne', 'Не рахувати: зарплати': 'Nie liczyć: wynagrodzenia',
    'Не рахувати: płacił szef': 'Nie liczyć: płacił szef', 'Не рахувати: Felgdent': 'Nie liczyć: Felgdent',
    'Laboratorium – płatność (звірка)': 'Laboratorium – płatność (kontrola)',
    'Implanty / preparaty – płatność (звірка)': 'Implanty / preparaty – płatność (kontrola)',
    'Wypłaty lekarzy i personelu (звірка)': 'Wypłaty lekarzy i personelu (kontrola)',
    '⚠ немає в довіднику': '⚠ brak w słowniku', '⚠ без категорії': '⚠ bez kategorii',
    'немає фактури за цей місяць — у звіті розрахунок за %': 'brak faktury za ten miesiąc — w raporcie wyliczenie wg %',
    'фактура, можливо, за інший місяць': 'faktura prawdopodobnie za inny miesiąc',
    'витрата': 'wydatek', 'надходження': 'wpływ', 'будь-яка': 'dowolna',
    'Виписка з банку': 'Wyciąg z banku', 'Фактури (реєстр)': 'Faktury (rejestr)', 'Felgdent – візити': 'Felgdent – wizyty',
    'Felgdent – пацієнти': 'Felgdent – pacjenci', 'ZnanyLekarz – записи': 'ZnanyLekarz – rezerwacje',
    'Booksy – записи': 'Booksy – rezerwacje', 'Google Ads – звіт': 'Google Ads – raport',
    'Видалено': 'Usunięta', 'Заплановано': 'Zaplanowana',
    'Felgdent – koszty (технік)': 'Felgdent – koszty (technik)', 'Felgdent – wpłaty (оплати)': 'Felgdent – wpłaty',
    'більше = краще': 'więcej = lepiej', 'менше = краще': 'mniej = lepiej',
    # nagłówki
    'Новий пацієнт? (Так/Ні)\nNowy pacjent? (Так=tak / Ні=nie)': 'Nowy pacjent? (Tak/Nie)',
    'Дата візиту': 'Data wizyty', 'Місяць (авто)': 'Miesiąc (auto)', 'Платформа': 'Platforma', 'Пацієнт': 'Pacjent',
    'Лікар': 'Lekarz', 'Послуга': 'Usługa', 'Статус': 'Status', 'Ключ імпорту': 'Klucz importu',
    'Дата (або 1-ше число місяця)': 'Data (lub 1. dzień miesiąca)', 'Кампанія': 'Kampania', 'Покази': 'Wyświetlenia',
    'Кліки': 'Kliknięcia', 'Вартість, zł': 'Koszt, zł', 'Конверсії (дзвінки / заявки)': 'Konwersje (telefony / zgłoszenia)',
    'Пацієнт (як у Felgdent)': 'Pacjent (jak w Felgdent)', 'Дата реєстрації / першого візиту': 'Data rejestracji / pierwszej wizyty',
    'Джерело': 'Źródło', 'Місяць (1-ше число)': 'Miesiąc (1. dzień)', 'Статус у Felgdent': 'Status w Felgdent',
    'Статус у звіті': 'Status w raporcie', 'Кількість візитів': 'Liczba wizyt', 'Термін візиту': 'Termin wizyty',
    'Перенесено?': 'Przełożona?', 'Хто змінив': 'Kto zmienił', 'Послуга (точно як у Felgdent)': 'Usługa (dokładnie jak w Felgdent)',
    'Напрям': 'Specjalizacja', 'Тривалість за замовчуванням, год': 'Domyślny czas, godz.',
    'Лікар / гігієністка (як у Felgdent)': 'Lekarz / higienistka (jak w Felgdent)', 'Назва в реєстрі фактур (FIRMA)': 'Nazwa w rejestrze faktur (FIRMA)',
    '% від (вартість − технік − спецпрепарати)': '% od (wartość − technik − preparaty)',
    'Сер. тривалість візиту, год (з Felgdent)': 'Śr. czas wizyty, godz. (z Felgdent)', 'Спосіб оплати': 'Sposób płatności',
    'Джерело пацієнта (як «Skąd pacjent» у Felgdent)': 'Źródło pacjenta (jak «Skąd pacjent» w Felgdent)',
    'Рекламна категорія витрат для джерела': 'Kategoria kosztów reklamy dla źródła', 'Група витрат (P&L)': 'Grupa kosztów (P&L)',
    'Норма min, % виручки': 'Norma min, % przychodu', 'Норма max, % виручки': 'Norma max, % przychodu',
    'Категорія витрат / операцій': 'Kategoria kosztów / operacji', 'Група': 'Grupa', 'Статус візиту': 'Status wizyty',
    'Так/Ні': 'Tak/Nie', 'Тип операції банку': 'Rodzaj operacji bankowej', 'Ключове слово': 'Słowo kluczowe',
    'Тип операції': 'Rodzaj operacji', 'Категорія': 'Kategoria', 'Тип файлу': 'Rodzaj pliku', 'Поле': 'Pole',
    "Обов'язкове": 'Obowiązkowe', 'Назви колонок у файлі (через ;)': 'Nazwy kolumn w pliku (oddzielone ;)',
    'Тип (опис)': 'Rodzaj (opis)', 'Фрагменти статусу у файлі (через ;) — перевіряються зверху вниз': 'Fragmenty statusu w pliku (oddzielone ;) — sprawdzane od góry',
    'Фрагменти назви файлу (через ;)': 'Fragmenty nazwy pliku (oddzielone ;)',
    'Дата і час': 'Data i godzina', 'Файл': 'Plik', 'Тип': 'Rodzaj', 'Додано': 'Dodano', 'Оновлено': 'Zaktualizowano',
    'Пропущено': 'Pominięto', 'Попередження / помилки': 'Ostrzeżenia / błędy',
    'data operacji; data transakcji; data ksiegowania; data; booking date; transaction date; date; дата': 'data operacji; data transakcji; data ksiegowania; data; booking date; transaction date; date',
    'kwota; kwota operacji; kwota transakcji; amount; сума': 'kwota; kwota operacji; kwota transakcji; amount',
    # ustawienia
    'НАЛАШТУВАННЯ': 'USTAWIENIA', 'Звітний місяць (будь-яка дата в місяці)': 'Miesiąc raportu (dowolna data w miesiącu)',
    'Від цієї клітинки рахується весь звіт «Raport». Скрипт розсилки 15-го числа сам ставить сюди попередній місяць.': 'Od tej komórki liczy się cały «Raport».',
    'Кількість крісел': 'Liczba foteli', 'Дані від власника': 'Dane od właściciela', 'Годин роботи клініки на день': 'Godziny pracy kliniki dziennie',
    'Графік 8:00–20:00 (дані від власника)': 'Grafik 8:00–20:00 (dane od właściciela)', 'Робочих субот у місяці': 'Pracujące soboty w miesiącu',
    'Будні рахуються автоматично (пн–пт, без свят).': 'Dni robocze liczą się automatycznie (pn–pt, bez świąt).',
    'Тривалість візиту за замовчуванням, год': 'Domyślny czas wizyty, godz.',
    'Якщо у файлі немає часу візиту і лікар невідомий. 0,7 год = 42 хв (середнє з Felgdent).': 'Gdy w pliku nie ma czasu wizyty i lekarz jest nieznany. 0,7 godz. = 42 min (średnia z Felgdent).',
    'Звітний місяць, 1-ше число (авто)': 'Miesiąc raportu, 1. dzień (auto)', 'Попередній місяць (авто)': 'Poprzedni miesiąc (auto)',
    'Посилання на реєстр фактур (Google Таблиця)': 'Link do rejestru faktur (Arkusz Google)',
    'Якщо вписати посилання на вашу Google-таблицю з фактурами, скрипт щоночі сам забиратиме з неї всі аркуші (напр. «102026», «112026»).': 'Link do Arkusza Google z fakturami (arkusze miesięcy, np. «102026», «112026»).',
    'ПОРОГИ КОЛЬОРІВ (зелений / оранжевий / червоний)': 'PROGI KOLORÓW (zielony / pomarańczowy / czerwony)',
    'Показник': 'Wskaźnik', 'ЗЕЛЕНИЙ (добре), якщо': 'ZIELONY (dobrze), jeśli', 'ОРАНЖЕВИЙ (середньо), якщо': 'POMARAŃCZOWY (średnio), jeśli',
    'Пояснення': 'Wyjaśnienie', 'Рентабельність (чистий прибуток / виручка)': 'Rentowność (zysk netto / przychód)',
    'Ціль для приватної стоматології 15–25%': 'Cel dla prywatnej stomatologii 15–25%', 'Завантаження крісел': 'Wykorzystanie foteli',
    'Ціль 75–85%': 'Cel 75–85%', 'Неявки + скасування': 'Nieobecności + odwołania',
    'Частка візитів повторних пацієнтів': 'Udział wizyt powracających pacjentów', 'Виручка на 1 zł реклами': 'Przychód na 1 zł reklamy',
    'Вартість 1 нового пацієнта з реклами, zł': 'Koszt 1 nowego pacjenta z reklamy, zł',
    'Зміна до минулого місяця, % (виручка, прибуток, візити, чек)': 'Zmiana do poprzedniego miesiąca, % (przychód, zysk, wizyty, rachunek)',
    'зелений: зростання понад 3%; оранжевий: майже без змін': 'zielony: wzrost ponad 3%; pomarańczowy: prawie bez zmian',
    'Зміна в процентних пунктах (рентабельність, завантаження)': 'Zmiana w punktach procentowych (rentowność, wykorzystanie)',
    '0,01 = 1 п.п.': '0,01 = 1 p.p.', 'Лікар / напрям: прибуток за год ÷ середнє по клініці': 'Lekarz / specjalizacja: zysk na godz. ÷ średnia kliniki',
    '1,10 = на 10% краще за середнє': '1,10 = o 10% lepiej od średniej', 'Маржа напряму, %': 'Marża specjalizacji, %',
    'Витрати: частка виручки ÷ верхня норма': 'Koszty: udział w przychodzie ÷ górna norma',
    'зелений: у межах норми; оранжевий: до +20% понад норму': 'zielony: w normie; pomarańczowy: do +20% ponad normę',
    'Звірка банку з візитами (розбіжність, %)': 'Kontrola banku z wizytami (rozbieżność, %)',
    'лабораторія, імпланти, зарплати, безготівкова виручка': 'laboratorium, implanty, wynagrodzenia, przychód bezgotówkowy',
    # opisy arkuszy
    'ГОЛОВНЕ ДЖЕРЕЛО ВИТРАТ. Сюди імпортується ваш реєстр фактур (DATA WYSTAWIENIA, FIRMA, NR FAKTURY, KWOTA, TERMIN, DATA OPŁ, ✓). Звіт рахує витрати за місяцем фактури. Банк — лише рух грошей і перевірка оплат.':
        'GŁÓWNE ŹRÓDŁO KOSZTÓW: rejestr faktur (DATA WYSTAWIENIA, FIRMA, NR FAKTURY, KWOTA, TERMIN, DATA OPŁ, ✓). Raport liczy koszty wg miesiąca faktury (lub kolumny «Miesiąc kosztu»). Bank — tylko przepływ pieniędzy i kontrola płatności.',
    'ТІЛЬКИ витрати, яких НЕМАЄ у виписці з банку (готівка, інша картка). Банківські витрати приходять автоматично з аркуша «Банк». Виплати лікарям рахуються з «Візитів», погодинний персонал — з «Персоналу». Витрати на техніка з Felgdent (Koszty) імпортуються сюди з лікарем.':
        'TYLKO koszty, których NIE MA w rejestrze faktur ani w banku (gotówka, inna karta). Koszty technika z Felgdent trafiają tu z nazwiskiem lekarza.',
    'Погодинний персонал (umowa zlecenie). Один рядок на людину на місяць. % гігієністок рахується з «Візитів».': 'Personel godzinowy (umowa zlecenie). Jeden wiersz na osobę na miesiąc.',
    "Необов'язково, але дуже корисно: список пацієнтів з Felgdent з датою реєстрації. Тоді «новий пацієнт» визначається точно, а не за першим візитом у цій таблиці.":
        'Lista pacjentów z Felgdent z datą rejestracji i źródłem (Raport pozyskania pacjenta).',
    'Звіт Felgdent «Status wizyt» за місяць (при завантаженні вкажіть місяць). Звідси звіт «Raport» бере неявки та скасування, якщо візити імпортовано з оплат (у них неявок немає).':
        'Raport Felgdent «Status wizyt» za miesiąc: stąd liczone są nieobecności i odwołania.',
    'Звіт Felgdent «Raport przesunięć wizyt»: перенесення, скасування й неявки за датою візиту.': 'Raport Felgdent «Raport przesunięć wizyt»: przełożenia, odwołania i nieobecności wg daty wizyty.',
    'Скрипт додає сюди нові послуги з Felgdent. Червоне = вкажіть напрям (один раз), далі він підставлятиметься автоматично.':
        'Nowe usługi z Felgdent dopisują się tu same. Czerwone = wskaż specjalizację (raz).',
    'ДОВІДНИКИ: заповніть один раз, далі вони підтягуються у випадаючі списки та звіти': 'SŁOWNIKI: wypełnia się raz, potem trafiają do list wyboru i raportów',
    'Жовті клітинки можна змінювати. Імена та % — приклад. Нових лікарів і послуги з Felgdent скрипт додає сам (порожній % підсвічується червоним).':
        'Żółte komórki można zmieniać. Nowych lekarzy i usługi z Felgdent import dopisuje sam (pusty % świeci na czerwono).',
    '«Не рахувати: …» — платежі, які вже пораховані з Візитів/Персоналу; вони йдуть лише у звірку, щоб не було подвійного обліку.':
        '«Nie liczyć: …» — płatności już policzone w innym miejscu; trafiają tylko do kontroli, żeby nie liczyć ich podwójnie.',
    'ПРАВИЛА АВТОКАТЕГОРІЙ ДЛЯ ВИПИСКИ З БАНКУ': 'REGUŁY AUTOMATYCZNYCH KATEGORII (bank i faktury)',
    "Скрипт шукає ключове слово в полях «Контрагент» та «Опис» (без різниці великі/малі літери та польські літери). Спрацьовує ПЕРШЕ правило зверху. Додайте своїх постачальників, лікарів (ім'я → «Wypłaty lekarzy…»), лабораторію. Після змін: меню 🦷 → «Перерахувати категорії банку».":
        'Słowo kluczowe szukane jest w nazwie kontrahenta i opisie (wielkość liter i polskie znaki bez znaczenia). Działa PIERWSZA pasująca reguła od góry.',
    'НАЛАШТУВАННЯ ІМПОРТУ: як скрипт впізнає колонки у файлах': 'USTAWIENIA IMPORTU: jak rozpoznawane są kolumny w plikach',
    "Якщо файл не розпізнається, додайте точну назву колонки з вашого файлу в колонку D (через крапку з комою). Регістр і польські літери не важливі. «так» — колонка обов'язкова; «один із» — потрібна хоча б одна з таких.":
        'Jeśli plik nie jest rozpoznawany, dopisz dokładną nazwę kolumny z pliku w kolumnie D (oddzielone średnikiem). «tak» — kolumna obowiązkowa; «jedno z» — potrzebna co najmniej jedna z nich.',
    # teksty w raporcie z nazwami arkuszy
    'Miesiąc zmienia się w arkuszu «Налаштування» (Ustawienia)': 'Miesiąc zmienia się w arkuszu «Ustawienia»',
    'Progi kolorów — w arkuszu «Налаштування» (Ustawienia)': 'Progi kolorów — w arkuszu «Ustawienia»',
    'Arkusze z danymi mają nazwy ukraińskie (np. «Візити» = Wizyty, «Банк» = Bank, «Витрати» = Koszty), nagłówki kolumn są dwujęzyczne.':
        'Arkusze z danymi: «Wizyty», «Bank», «Faktury», «Koszty gotówkowe», «Słowniki», «Ustawienia» i inne.',
    'JAK WCZYTYWAĆ DANE (Google Arkusze, menu «🦷 Звіти клініки / Raporty kliniki»)': 'JAK WCZYTYWAĆ DANE',
    'B: wrzuć pliki do folderu Google Drive «Звіти клініки – Імпорт». Co noc skrypt je wczytuje i przenosi do podfolderu «Оброблено».':
        'Wrzuć pliki do folderu aplikacji «Raporty kliniki» — raport przelicza się sam.',
}
CYR = re.compile('[А-Яа-яЇїІіЄєҐґ]')
# fragmenty w dłuższych tekstach (np. «Банк» w zdaniu po polsku)
FRAGMENTY = sorted([(f'«{k}»', f'«{v}»') for k, v in ARKUSZE.items()] +
                   [('Оплачено', 'Opłacona'), ('(звірка)', '(kontrola)')], key=lambda x: -len(x[0]))
# komunikaty dziennika importu (Kod.gs pisze po ukraińsku)
DZIENNIK = [
    (r'Нових послуг на аркуші «[^»]*»: (\d+) \(без напряму — червоні: (\d+)\)', r'Nowe usługi w arkuszu «Słownik usług»: \1 (bez specjalizacji — czerwone: \2)'),
    (r'Нових послуг на аркуші «[^»]*»: (\d+) — напрям підставлено автоматично, перевірте', r'Nowe usługi w arkuszu «Słownik usług»: \1 — specjalizacja wpisana automatycznie, proszę sprawdzić'),
    (r'Позицій з сумою, але статусом «niepotwierdzona/potwierdzona» \(пораховано як виконані\): (\d+)\. Варто оновлювати статус візиту у Felgdent\.',
     r'Pozycje z kwotą, ale statusem «niepotwierdzona/potwierdzona» (policzone jako wykonane): \1. Warto aktualizować status wizyty w Felgdent.'),
    (r'Додано', 'dodano'), (r'оновлено', 'zaktualizowano'), (r'пропущено', 'pominięto'), (r'рядків', 'wierszy'),
    (r'без категорії', 'bez kategorii'), (r'не знайдено', 'nie znaleziono'), (r'файл', 'plik'), (r'Файл', 'Plik'),
]


def _zamien_arkusze(f):
    for uk, pl in ARKUSZE.items():
        f = f.replace(f"'{uk}'!", f"'{pl}'!").replace(f"{uk}!", f"'{pl}'!")
    return f


def _tekst(v):
    if v in TEKSTY:
        return TEKSTY[v]
    if '\n' in v:
        uk, pl = v.split('\n', 1)
        if CYR.search(uk) and not CYR.search(pl):
            return pl
    for a, b in FRAGMENTY:
        v = v.replace(a, b)
    return v


def _wzor(f):
    f = _zamien_arkusze(f)
    return re.sub(r'"([^"]*)"', lambda m: '"' + (_tekst(m.group(1)) if CYR.search(m.group(1)) else m.group(1)) + '"', f)


def polonizuj(wb):
    """Zmienia skoroszyt w miejscu. Zwraca listę tekstów, które zostały z cyrylicą (do kontroli)."""
    for name in USUN:
        if name in wb.sheetnames:
            wb.remove(wb[name])
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and (CYR.search(v) or '!' in v):
                    c.value = _wzor(v) if v.startswith('=') else (_tekst(v) if CYR.search(v) else v)
        for dv in ws.data_validations.dataValidation:
            if dv.formula1:
                dv.formula1 = _wzor(dv.formula1)
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                rule.formula = [_wzor(x) for x in (rule.formula or [])]
        for ch in getattr(ws, '_charts', []):
            for s in ch.series:
                for ref in (s.val and s.val.numRef, s.cat and (s.cat.numRef or s.cat.strRef), s.tx and s.tx.strRef):
                    if ref is not None and ref.f:
                        ref.f = _zamien_arkusze(ref.f)
        if ws.print_area:
            ws.print_area = _zamien_arkusze(ws.print_area) if isinstance(ws.print_area, str) else ws.print_area
    for ws in wb.worksheets:
        if ws.title in ARKUSZE:
            ws.title = ARKUSZE[ws.title]
    if 'Dziennik importu' in wb.sheetnames:
        dz = wb['Dziennik importu']
        for row in dz.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, str) and CYR.search(c.value):
                    t = c.value
                    for a, b in DZIENNIK:
                        t = re.sub(a, b, t)
                    c.value = t
    zostalo = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and CYR.search(c.value):
                    zostalo.add((ws.title, c.value[:80]))
    return sorted(zostalo)


# ------------------------------------------------------------------ w drugą stronę (plik ustawień po polsku → silnik)
def _odwrotne():
    inv = {}
    for k, v in TEKSTY.items():
        inv.setdefault(v, k)
    return inv


def ukrainizuj(wb):
    """Polski plik ustawień → nazwy i wartości, których używa silnik (w pamięci, pliku użytkownika nie zmienia)."""
    inv = _odwrotne()
    inv_ark = {v: k for k, v in ARKUSZE.items()}

    def ark(f):
        for pl, uk in inv_ark.items():
            f = f.replace(f"'{pl}'!", f"'{uk}'!")
        return f
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str):
                    if v.startswith('='):
                        c.value = re.sub(r'"([^"]*)"', lambda m: '"' + inv.get(m.group(1), m.group(1)) + '"', ark(v))
                    elif v in inv:
                        c.value = inv[v]
        for dv in ws.data_validations.dataValidation:
            if dv.formula1:
                dv.formula1 = ark(dv.formula1)
    for ws in wb.worksheets:
        if ws.title in inv_ark:
            ws.title = inv_ark[ws.title]
    return wb


def jest_polski(wb):
    return 'Słowniki' in wb.sheetnames or 'Ustawienia' in wb.sheetnames
