# -*- coding: utf-8 -*-
"""
musteriler.xlsx -> ayarlar.json'daki kisilere ESIT bolerek ayri Excel uretir.
Her kisi icin onun adiyla bir dosya: Ahmet.xlsx, Mehmet.xlsx ...

KULLANIM:
  1) ayarlar.json icinde "dagitim_kisileri" listesine isimleri yaz.
  2) 3-DAGIT.bat'a cift tikla (ya da: python dagit.py).
"""

import os
import sys
import json
import re

KAYNAK = "musteriler.xlsx"  # scraper'in urettigi ana Excel

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

KLASOR = os.path.dirname(os.path.abspath(__file__))


def yol(ad):
    return os.path.join(KLASOR, ad)


def guvenli_ad(isim):
    """Dosya adinda gecersiz karakterleri temizle."""
    temiz = re.sub(r'[\\/:*?"<>|]', "_", str(isim)).strip()
    return temiz or "Kisi"


def main():
    try:
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("HATA: 'openpyxl' kurulu degil. Once 1-KURULUM.bat'i calistir.")
        return

    # Ayarlardan kisileri oku
    try:
        with open(yol("ayarlar.json"), "r", encoding="utf-8") as f:
            ayar = json.load(f)
    except Exception as e:
        print(f"HATA: ayarlar.json okunamadi: {e}")
        return

    kisiler = ayar.get("dagitim_kisileri") or []
    kisiler = [k for k in kisiler if str(k).strip()]
    if not kisiler:
        print("HATA: ayarlar.json icindeki 'dagitim_kisileri' bos. "
              "Oraya isimleri yazip tekrar calistir.")
        return

    kaynak_yol = yol(KAYNAK)
    if not os.path.exists(kaynak_yol):
        print(f"HATA: '{KAYNAK}' bulunamadi. Once scraper'i calistirip "
              "musteri toplaman gerek.")
        return

    wb_kaynak = load_workbook(kaynak_yol, read_only=True, data_only=True)
    ws_kaynak = wb_kaynak.active
    satirlar = list(ws_kaynak.iter_rows(values_only=True))
    if not satirlar:
        print("HATA: Kaynak dosya bos.")
        return

    basliklar = list(satirlar[0])
    veriler = [list(r) for r in satirlar[1:]
               if r and any(h is not None for h in r)]
    toplam = len(veriler)
    if toplam == 0:
        print("Kaynak dosyada hic musteri yok.")
        return

    n_kisi = len(kisiler)
    temel = toplam // n_kisi
    artan = toplam % n_kisi   # kalan: ilk dosyalara 1'er fazla dagit

    # Telefon sutununu bul (metin kalsin, bastaki 0 kaybolmasin)
    tel_sutun = None
    for i, b in enumerate(basliklar, 1):
        if b and "telefon" in str(b).lower():
            tel_sutun = i
            break

    print(f"Toplam {toplam} musteri -> {n_kisi} kisiye bolunuyor...\n")

    bas = 0
    olusan = 0
    for idx, isim in enumerate(kisiler):
        adet = temel + (1 if idx < artan else 0)
        parca = veriler[bas:bas + adet]
        bas += adet

        wb = Workbook()
        ws = wb.active
        ws.title = "Musteriler"
        ws.append(basliklar)
        for satir in parca:
            ws.append(satir)
            if tel_sutun:
                h = ws.cell(row=ws.max_row, column=tel_sutun)
                h.number_format = "@"
                if h.value is not None:
                    h.value = str(h.value)

        dolgu = PatternFill("solid", fgColor="2E7D32")
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = dolgu
            c.alignment = Alignment(vertical="center")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for i, w in enumerate([22, 14, 30, 18, 16, 7, 12, 42, 30, 22, 16], 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        ad = f"{guvenli_ad(isim)}.xlsx"
        try:
            wb.save(yol(ad))
            print(f"  OK  {ad}  ->  {len(parca)} musteri")
            olusan += 1
        except PermissionError:
            print(f"  HATA: '{ad}' acik oldugu icin kaydedilemedi. "
                  "Excel'de kapat, tekrar calistir.")

    print(f"\nBitti. {olusan} dosya olusturuldu (her biri ~{temel} musteri).")


if __name__ == "__main__":
    main()
    try:
        input("\nKapatmak icin Enter'a bas...")
    except EOFError:
        pass
