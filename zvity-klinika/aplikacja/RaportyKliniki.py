"""Aplikacja «Raporty kliniki» — okno + automatyczne sprawdzanie folderu.

Uruchomienie bez okna (np. do testów):  python RaportyKliniki.py --folder <folder> [--kopia <folder Google Drive>] [--wymus]
"""
import argparse, json, os, queue, subprocess, sys, threading, time, traceback

if sys.stdout is None or sys.stderr is None:   # aplikacja okienkowa na Windows nie ma konsoli
    sys.stdout = sys.stderr = open(os.devnull, 'w', encoding='utf-8')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rdzen  # noqa: E402

KONFIG = os.path.join(os.path.expanduser('~'), '.raporty_kliniki.json')
CO_ILE_S = 60


def wczytaj_konfig():
    try:
        return json.load(open(KONFIG, encoding='utf-8'))
    except (OSError, ValueError):
        return {'folder': '', 'kopia': '', 'auto': True}


def zapisz_konfig(k):
    json.dump(k, open(KONFIG, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)


def otworz(path):
    if sys.platform.startswith('win'):
        os.startfile(path)  # noqa: S606
    elif sys.platform == 'darwin':
        subprocess.Popen(['open', path])
    else:
        subprocess.Popen(['xdg-open', path])


def okno():
    import tkinter as tk
    from tkinter import filedialog, scrolledtext

    k = wczytaj_konfig()
    kol = queue.Queue()
    praca = {'trwa': False}
    root = tk.Tk()
    root.title('Raporty kliniki')
    root.geometry('760x520')

    def log(msg):
        kol.put(time.strftime('%H:%M ') + str(msg))

    def pokaz_log():
        while not kol.empty():
            txt.insert('end', kol.get() + '\n')
            txt.see('end')
        root.after(300, pokaz_log)

    def wybierz(var, klucz):
        d = filedialog.askdirectory(initialdir=var.get() or os.path.expanduser('~'))
        if d:
            var.set(d)
            k[klucz] = d
            zapisz_konfig(k)

    def przetworz(wymus=False):
        if praca['trwa'] or not v_folder.get():
            if not v_folder.get():
                log('Najpierw proszę wybrać folder z plikami.')
            return
        praca['trwa'] = True
        status.set('Przeliczam…')

        def run():
            try:
                key = (v_folder.get(), v_kopia.get())
                if praca.get('key') != key:
                    praca['key'], praca['app'] = key, rdzen.Aplikacja(v_folder.get(), v_kopia.get() or None, log)
                if wymus:
                    praca['app'].cicho = False
                praca['app'].uruchom(wymus)
            except Exception as e:  # noqa: BLE001
                log('❌ Błąd: ' + str(e))
                log(traceback.format_exc(limit=3))
            finally:
                praca['trwa'] = False
                status.set('Gotowe — ' + time.strftime('%H:%M'))
        threading.Thread(target=run, daemon=True).start()

    def petla():
        if v_auto.get():
            przetworz()
        root.after(CO_ILE_S * 1000, petla)

    def zmiana_auto():
        k['auto'] = bool(v_auto.get())
        zapisz_konfig(k)

    v_folder, v_kopia, v_auto, status = tk.StringVar(value=k.get('folder', '')), tk.StringVar(value=k.get('kopia', '')), \
        tk.IntVar(value=1 if k.get('auto', True) else 0), tk.StringVar(value='')
    frm = tk.Frame(root, padx=12, pady=10)
    frm.pack(fill='x')
    tk.Label(frm, text='Folder z plikami (Felgdent, wyciąg, faktury):').grid(row=0, column=0, sticky='w')
    tk.Entry(frm, textvariable=v_folder, width=62).grid(row=1, column=0, sticky='we')
    tk.Button(frm, text='Wybierz…', command=lambda: wybierz(v_folder, 'folder')).grid(row=1, column=1, padx=6)
    tk.Label(frm, text='Kopia raportów, np. folder Google Drive (opcjonalnie):').grid(row=2, column=0, sticky='w', pady=(8, 0))
    tk.Entry(frm, textvariable=v_kopia, width=62).grid(row=3, column=0, sticky='we')
    tk.Button(frm, text='Wybierz…', command=lambda: wybierz(v_kopia, 'kopia')).grid(row=3, column=1, padx=6)
    tk.Checkbutton(frm, text='Sprawdzaj folder automatycznie co minutę', variable=v_auto, command=zmiana_auto).grid(row=4, column=0, sticky='w', pady=8)
    btn = tk.Frame(root, padx=12)
    btn.pack(fill='x')
    tk.Button(btn, text='Zrób raport teraz', bg='#1F4E5A', fg='white', command=przetworz).pack(side='left')
    tk.Button(btn, text='Przelicz wszystko od nowa', command=lambda: przetworz(True)).pack(side='left', padx=6)
    tk.Button(btn, text='Otwórz raporty', command=lambda: v_folder.get() and otworz(os.path.join(v_folder.get(), 'Raporty'))).pack(side='left')
    tk.Button(btn, text='Otwórz ustawienia', command=lambda: v_folder.get() and otworz(os.path.join(v_folder.get(), rdzen.USTAWIENIA))).pack(side='left', padx=6)
    tk.Label(btn, textvariable=status, fg='#555').pack(side='right')
    txt = scrolledtext.ScrolledText(root, height=20, padx=6, pady=6)
    txt.pack(fill='both', expand=True, padx=12, pady=10)
    log('Wrzucaj pliki do wybranego folderu — raport przeliczy się sam. Zmienione liczby są zaznaczone na fioletowo.')
    root.after(300, pokaz_log)
    root.after(1500, petla)
    root.mainloop()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--folder')
    ap.add_argument('--kopia')
    ap.add_argument('--wymus', action='store_true')
    a = ap.parse_args()
    if a.folder:
        rdzen.Aplikacja(a.folder, a.kopia).uruchom(a.wymus)
    else:
        okno()


if __name__ == '__main__':
    main()
