import urllib.request
import json
import os
import warnings
import tkinter as tk
from datetime import datetime, timedelta
from tkinter import filedialog

# Wyciszenie ostrzeżeń Excela
warnings.filterwarnings("ignore", category=UserWarning)

def pobierz_kurs_nbp(data_trans, waluta):
    if waluta == 'PLN' or not data_trans: return 1.0
    try:
        dt = datetime.strptime(data_trans.split()[0], '%Y-%m-%d') if isinstance(data_trans, str) else data_trans
        dt -= timedelta(days=1)
        for _ in range(10):
            fmt = dt.strftime('%Y-%m-%d')
            url = f"http://api.nbp.pl/api/exchangerates/rates/a/{waluta}/{fmt}/?format=json"
            try:
                with urllib.request.urlopen(url) as resp:
                    if resp.getcode() == 200: return json.loads(resp.read())['rates'][0]['mid']
            except: dt -= timedelta(days=1)
    except: return 1.0
    return 1.0

def znajdz_naglowki(ws, klucze):
    for i, wiersz in enumerate(ws.iter_rows(max_row=20, values_only=True), 1):
        vals = [str(c).strip() for c in wiersz if c]
        if any(k in vals for k in klucze):
            return {str(v).strip(): idx for idx, v in enumerate(wiersz) if v}, i + 1
    return None, 0

def uruchom_analize():
    import openpyxl
    
    # DYNAMICZNY INPUT - Zamiast wpisywać kwoty w kodzie, pytamy o nie
    print("--- KONFIGURACJA PORÓWNANIA (Opcjonalne) ---")
    try:
        pit_r_str = input("Podaj PRZYCHÓD widoczny obecnie w e-PIT (lub Enter jeśli 0): ")
        pit_k_str = input("Podaj KOSZTY widoczne obecnie w e-PIT (lub Enter jeśli 0): ")
        PIT_8C_REV = float(pit_r_str) if pit_r_str else 0.0
        PIT_8C_COST = float(pit_k_str) if pit_k_str else 0.0
    except ValueError:
        PIT_8C_REV, PIT_8C_COST = 0.0, 0.0
        print("Błędny format - przyjęto 0.0")

    root = tk.Tk(); root.withdraw(); root.attributes("-topmost", True)
    print("\n>>> WYBIERZ PLIKI EXCEL Z XTB (PLN, USD, EUR)...")
    sciezki = filedialog.askopenfilenames(title="Raporty XTB", filetypes=[("Excel", "*.xlsx")])
    if not sciezki: return

    stats = {'rev': 0.0, 'cost': 0.0, 'div_gross': 0.0, 'div_tax': 0.0}
    summaries = []

    for path in sciezki:
        nazwa = os.path.basename(path)
        waluta = 'USD' if 'USD' in nazwa else 'EUR' if 'EUR' in nazwa else 'PLN'
        wb = openpyxl.load_workbook(path, data_only=True)
        a_rev, a_cost = 0.0, 0.0

        if 'Closed Positions' in wb.sheetnames:
            ws = wb['Closed Positions']
            headers, start = znajdz_naglowki(ws, ['Purchase Value', 'Sale Value'])
            if headers:
                for r in ws.iter_rows(min_row=start, values_only=True):
                    if not r[headers.get('Ticker') or 0]: continue
                    r_o = pobierz_kurs_nbp(r[headers['Open Time (UTC)']], waluta)
                    r_c = pobierz_kurs_nbp(r[headers['Close Time (UTC)']], waluta)
                    a_cost += float(r[headers['Purchase Value']] or 0) * r_o
                    a_rev += float(r[headers['Sale Value']] or 0) * r_c

        if 'Cash Operations' in wb.sheetnames:
            ws = wb['Cash Operations']
            headers, start = znajdz_naglowki(ws, ['Amount', 'Type'])
            if headers:
                for r in ws.iter_rows(min_row=start, values_only=True):
                    if r[headers['Type']] not in ['Dividend', 'Withholding tax']: continue
                    instr = str(r[headers.get('Instrument') or 0])
                    if '.PL' in instr and not any(x in instr for x in ['ASB.PL', 'PCO.PL']): continue
                    
                    rate = pobierz_kurs_nbp(r[headers['Time']], waluta)
                    val = float(r[headers['Amount']] or 0) * rate
                    if r[headers['Type']] == 'Dividend': stats['div_gross'] += val
                    else: 
                        limit = (val / -0.15 * 0.15) if waluta != 'PLN' else abs(val)
                        stats['div_tax'] += min(abs(val), limit)

        roi = ((a_rev - a_cost) / a_cost * 100) if a_cost > 0 else 0
        summaries.append({'waluta': waluta, 'rev': a_rev, 'cost': a_cost, 'roi': roi})
        stats['rev'] += a_rev; stats['cost'] += a_cost

    total_profit = stats['rev'] - stats['cost']
    total_roi = (total_profit / stats['cost'] * 100) if stats['cost'] > 0 else 0
    
    # Analiza różnic względem tego, co podał użytkownik
    gap_rev = stats['rev'] - PIT_8C_REV
    gap_cost = stats['cost'] - PIT_8C_COST

    print("\n" + "═"*75)
    print("                KONSOLIDACYJNY RAPORT INWESTYCYJNY")
    print("═"*75)
    for s in summaries:
        print(f"Konto {s['waluta']:>3} | ROI: {s['roi']:7.2f}% | Zysk: {s['rev']-s['cost']:10.2f} zł")
    print("-" * 75)
    print(f"▶ ŁĄCZNY ZYSK: {total_profit:12.2f} PLN | ŁĄCZNY ROI: {total_roi:7.2f}%")

    if PIT_8C_REV > 0:
        print("\n" + "─"*75)
        print(" PORÓWNANIE Z AKTUALNYM STANEM E-PIT")
        print("─"*75)
        print(f"Brakujący przychód: {gap_rev:10.2f} zł")
        print(f"Brakujący koszt:    {gap_cost:10.2f} zł")
        print(f"Różnica w podatku:  {round(gap_rev * 0.19 - gap_cost * 0.19)} zł")

    print("\n" + "─"*75)
    print(" INSTRUKCJA FORMULARZA PIT-38 (KOREKTA)")
    print("─"*75)
    print(f"👉 POZ. 22 (Inne przychody): {round(gap_rev if PIT_8C_REV > 0 else stats['rev']):>8} zł")
    print(f"👉 POZ. 23 (Inne koszty):    {round(gap_cost if PIT_8C_COST > 0 else stats['cost']):>8} zł")
    print(f"👉 POZ. 47 (Dywidendy 19%):  {round(stats['div_gross'] * 0.19):>8} zł")
    print(f"👉 POZ. 48 (Zagr. Podatek):  {round(stats['div_tax']):>8} zł")
    print("═"*75)

if __name__ == "__main__":
    uruchom_analize()