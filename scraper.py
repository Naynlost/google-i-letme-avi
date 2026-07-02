# -*- coding: utf-8 -*-
"""
Google Maps İşletme Avı — yeni açılan / yorumu az işletmeleri bulup
telefon + sektör vb. bilgileriyle CSV'ye yazar.

Çalıştırma:  python scraper.py
Ayarlar:     ayarlar.json
Bölgeler:    bolgeler.json
Çıktı:       musteriler.csv (Excel'de açılır)

İnsan gibi yavaş gezer ki banlanma riski düşük olsun.
Kaldığı yerden devam eder (ilerleme.json), istediğin zaman pencereyi kapatabilirsin.
"""

import csv
import json
import os
import random
import re
import sys
import time
from datetime import datetime

from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

# Windows konsolunda Türkçe karakter/emoji basabilmek için UTF-8'e zorla
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

KLASOR = os.path.dirname(os.path.abspath(__file__))


def yol(ad):
    return os.path.join(KLASOR, ad)


def yukle_json(ad):
    with open(yol(ad), "r", encoding="utf-8") as f:
        return json.load(f)


def bekle(ayar, carpan=1.0):
    """İnsan gibi rastgele bekleme."""
    sn = random.uniform(ayar["min_bekleme_sn"], ayar["max_bekleme_sn"]) * carpan
    time.sleep(sn)


def yorum_karttan(rev_aria):
    """Arama listesi kartındaki 'X,Y yıldızlı 1.234 Yorum' aria'sından yorum
    sayısını çıkar. Boşsa (hiç yorum yok = yeni işletme) 0 döner.
    Çözülemezse None (detayda kontrol edilir)."""
    if not rev_aria or not rev_aria.strip():
        return 0
    m = re.search(r"([\d.\s]+)\s*[Yy]orum", rev_aria)
    if not m:
        m = re.search(r"([\d.\s]+)\s*review", rev_aria, re.I)
    if m:
        return sayiya_cevir(m.group(1))
    return None


def sayiya_cevir(metin):
    """ '1.234 yorum' / '(1.234)' / '12' -> 1234 / 12. Bulunamazsa None."""
    if not metin:
        return None
    # Türkçe binlik ayıracı nokta; sadece rakam ve noktaları al, noktayı sil
    bulunan = re.findall(r"[\d.  ]+", metin)
    for parca in bulunan:
        temiz = parca.replace(".", "").replace(" ", "").replace(" ", "").strip()
        if temiz.isdigit():
            return int(temiz)
    return None


def cep_mi(telefon):
    """ Sadece direkt ulaşılabilen cep numaralarını (05XX...) kabul eder.
        0850 / 0212 / 0216 gibi servis ve sabit hatları eler.
        '+90 532 ...', '0532 ...', '0 (532) ...' gibi formatları normalize eder."""
    if not telefon:
        return False
    rakam = re.sub(r"\D", "", telefon)        # sadece rakamlar
    # Ülke kodunu (90) ayıkla
    if rakam.startswith("90") and len(rakam) == 12:
        rakam = rakam[2:]
    elif rakam.startswith("0"):
        rakam = rakam[1:]
    # Geriye 10 hane kalmalı ve cep operatör kodu 5 ile başlamalı (5XXXXXXXXX)
    return len(rakam) == 10 and rakam.startswith("5")


# ----------------------------------------------------------------------------
# İlerleme takibi (kaldığı yerden devam)
# ----------------------------------------------------------------------------
def ilerleme_yukle():
    p = yol("ilerleme.json")
    if os.path.exists(p):
        with open(p, "r", encoding="utf-8") as f:
            return set(json.load(f))
    return set()


def ilerleme_kaydet(tamamlananlar):
    with open(yol("ilerleme.json"), "w", encoding="utf-8") as f:
        json.dump(sorted(tamamlananlar), f, ensure_ascii=False, indent=0)


# ----------------------------------------------------------------------------
# CSV çıktı (dedup ile)
# ----------------------------------------------------------------------------
BASLIKLAR = ["il", "ilce", "sektor", "isim", "kategori", "telefon",
             "puan", "yorum_sayisi", "adres", "website", "maps_link", "tarih"]

# Türkçe Excel ayıraç olarak noktalı virgül bekler → ; kullanıyoruz ki
# CSV'yi açınca bilgiler ayrı sütunlara düzgün dağılsın.
DELIM = ";"

# Excel (.xlsx) başlıkları — Türkçe ve okunaklı.
# İl + İlçe tek sütunda birleşik: "Esenler / İstanbul" (karışmasın diye).
BASLIKLAR_TR = ["İlçe / İl", "Sektör", "İşletme Adı", "Kategori", "Telefon",
                "Puan", "Yorum Sayısı", "Adres", "Web Sitesi", "Maps Linki",
                "Tarih"]


def gorulenleri_yukle(cikti):
    """Daha önce yazılmış maps_link'leri topla (tekrar yazmamak için)."""
    gorulen = set()
    p = yol(cikti)
    if os.path.exists(p):
        with open(p, "r", encoding="utf-8-sig", newline="") as f:
            for satir in csv.DictReader(f, delimiter=DELIM):
                if satir.get("maps_link"):
                    gorulen.add(satir["maps_link"])
    return gorulen


def il_bazinda_say(cikti):
    """Çıktı CSV'sinde her ilden kaç kayıt olduğunu döndürür {il: adet}.
    İl başına hedefi kaldığı yerden sürdürmek için kullanılır."""
    say = {}
    p = yol(cikti)
    if os.path.exists(p):
        with open(p, "r", encoding="utf-8-sig", newline="") as f:
            for satir in csv.DictReader(f, delimiter=DELIM):
                il = (satir.get("il") or "").strip()
                if il:
                    say[il] = say.get(il, 0) + 1
    return say


def csv_hazirla(cikti):
    p = yol(cikti)
    os.makedirs(os.path.dirname(p), exist_ok=True)  # 'veri' klasörü yoksa oluştur
    if not os.path.exists(p):
        with open(p, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f, delimiter=DELIM).writerow(BASLIKLAR)


def csv_yaz(cikti, kayit):
    p = yol(cikti)
    with open(p, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=BASLIKLAR, delimiter=DELIM)
        w.writerow(kayit)


def excel_yap(cikti, xlsx_ad):
    """CSV'deki tüm kayıtları temiz bir Excel (.xlsx) dosyasına çevir:
    her bilgi ayrı sütunda, başlıklar kalın ve üstte sabit, telefon metin
    olarak (baştaki sıfır kaybolmaz)."""
    p = yol(cikti)
    if not os.path.exists(p):
        return
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("  (Not: 'openpyxl' kurulu değil, .xlsx oluşturulamadı. "
              "1-KURULUM.bat'ı tekrar çalıştır. CSV dosyan yine de hazır.)")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Müşteriler"
    ws.append(BASLIKLAR_TR)

    TEL_SUTUN = BASLIKLAR_TR.index("Telefon") + 1   # Telefon sütunu (metin kalmalı)
    YORUM_IDX = BASLIKLAR_TR.index("Yorum Sayısı")  # satır içi 0-tabanlı indeks
    with open(p, "r", encoding="utf-8-sig", newline="") as f:
        r = csv.reader(f, delimiter=DELIM)
        next(r, None)  # eski başlık satırını atla
        for row in r:
            if not row or len(row) < 12:
                continue
            # CSV: il(0), ilce(1), sektor(2)... → Excel'de il+ilce'yi birleştir
            il_, ilce_ = row[0], row[1]
            satir = [f"{ilce_} / {il_}"] + row[2:]  # "Esenler / İstanbul", sektor...
            # yorum sayısı sayı olsun ki Excel'de sıralanabilsin
            if len(satir) > YORUM_IDX and str(satir[YORUM_IDX]).isdigit():
                satir[YORUM_IDX] = int(satir[YORUM_IDX])
            ws.append(satir)
            # Telefonu metin yap → "5,32E+10" gibi bilimsel gösterimi önler,
            # baştaki 0 da kaybolmaz. (Hücreyi '@' = metin formatına çek.)
            tel_hucre = ws.cell(row=ws.max_row, column=TEL_SUTUN)
            tel_hucre.number_format = "@"
            if tel_hucre.value is not None:
                tel_hucre.value = str(tel_hucre.value)

    # Başlık satırı stili
    baslik_dolgu = PatternFill("solid", fgColor="2E7D32")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = baslik_dolgu
        c.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # Sütun genişlikleri (İlçe/İl, Sektör, İsim, Kategori, Tel, Puan, Yorum, Adres, Web, Link, Tarih)
    for i, w in enumerate([22, 14, 30, 18, 16, 7, 12, 42, 30, 22, 16], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    try:
        wb.save(yol(xlsx_ad))
    except PermissionError:
        print(f"  ⚠ '{xlsx_ad}' açık olduğu için kaydedilemedi. "
              "Excel'de kapat, tekrar çalıştır.")


# ----------------------------------------------------------------------------
# Google çerez onayı (ilk açılışta çıkabilir)
# ----------------------------------------------------------------------------
def sinirli_gorunum_mu(page):
    """Google bazen (özellikle gizli/headless modda) yorum sayısını gizleyen
    'sınırlı görünüm' sunar. Bu durumda filtre çalışmaz, uyarmamız şart."""
    try:
        return "sınırlı görünüm" in page.content().lower()
    except Exception:
        return False


def cerez_onayini_gec(page):
    try:
        for metin in ["Tümünü kabul et", "Accept all", "Tümünü reddet", "Reject all"]:
            btn = page.locator(f"button:has-text('{metin}')")
            if btn.count() > 0:
                btn.first.click(timeout=3000)
                page.wait_for_timeout(1500)
                return
    except Exception:
        pass


# ----------------------------------------------------------------------------
# Arama sonuç listesini kaydırıp tüm işletme linklerini topla
# ----------------------------------------------------------------------------
def linkleri_topla(page, ayar):
    try:
        page.wait_for_selector('a.hfpxzc', timeout=15000)
    except PWTimeout:
        return []  # hiç sonuç yok

    feed = 'div[role="feed"]'
    onceki = -1
    ayni_sayim = 0
    max_isletme = ayar["arama_basina_max_isletme"]

    while True:
        try:
            page.eval_on_selector(
                feed, "el => el.scrollTo(0, el.scrollHeight)")
        except Exception:
            page.mouse.wheel(0, 4000)
        page.wait_for_timeout(int(random.uniform(1200, 2400)))

        adet = page.locator('a.hfpxzc').count()

        # Listenin sonuna ulaştık mı?
        son_yazi = page.locator(
            "text=/Sonuçların sonuna|reached the end of the list/i").count()
        if son_yazi > 0:
            break
        if adet >= max_isletme:
            break
        if adet == onceki:
            ayni_sayim += 1
            if ayni_sayim >= 3:
                break
        else:
            ayni_sayim = 0
        onceki = adet

    # Her kart için: link + isim + yorum aria'sı (detaya girmeden filtrelemek için)
    js = ("els => els.map(a => {"
          " const card = a.closest('div[role=\"article\"]') || a.parentElement;"
          " const r = card ? card.querySelector('span[role=\"img\"][aria-label]') : null;"
          " return {href: a.href, name: a.getAttribute('aria-label') || '',"
          "         rev: r ? r.getAttribute('aria-label') : ''};"
          "})")
    kartlar = page.eval_on_selector_all('a.hfpxzc', js)
    # benzersiz (href'e göre)
    gorulen_href = set()
    sonuc = []
    for k in kartlar:
        if k["href"] in gorulen_href:
            continue
        gorulen_href.add(k["href"])
        sonuc.append(k)
    return sonuc[:max_isletme]


# ----------------------------------------------------------------------------
# Tek bir işletme detay sayfasından bilgileri çek
# ----------------------------------------------------------------------------
def metin_al(page, selector, attr=None):
    try:
        loc = page.locator(selector).first
        if loc.count() == 0:
            return ""
        if attr:
            return (loc.get_attribute(attr) or "").strip()
        return (loc.inner_text() or "").strip()
    except Exception:
        return ""


def isletme_detay(page, link, ayar):
    try:
        page.goto(link, timeout=30000, wait_until="domcontentloaded")
        page.wait_for_selector("h1", timeout=12000)
    except PWTimeout:
        return None
    except Exception:
        return None

    bekle(ayar, carpan=0.5)

    isim = metin_al(page, "h1")
    if not isim:
        return None

    # Puan ve yorum sayısı (div.F7nice içinde: "4,5  (123)")
    puan = ""
    yorum_sayisi = None
    blok = metin_al(page, "div.F7nice")
    if blok:
        puan_m = re.search(r"(\d+[.,]\d+)", blok)
        if puan_m:
            puan = puan_m.group(1)
        # parantez içindeki sayı = yorum sayısı
        par = re.search(r"\(([\d.  ]+)\)", blok)
        if par:
            yorum_sayisi = sayiya_cevir(par.group(1))
    if yorum_sayisi is None:
        # alternatif: yorum butonunun aria-label'ı
        al = metin_al(page, "button[aria-label*='yorum']", attr="aria-label")
        yorum_sayisi = sayiya_cevir(al)
    # Hiç yorum yoksa muhtemelen yeni açılmış -> 0 say
    if yorum_sayisi is None:
        yorum_sayisi = 0

    kategori = metin_al(page, "button[jsaction*='category']")

    telefon = ""
    tel_attr = metin_al(page, "button[data-item-id^='phone:tel:']",
                        attr="data-item-id")
    if tel_attr:
        telefon = tel_attr.replace("phone:tel:", "").strip()

    adres = metin_al(page, "button[data-item-id='address']", attr="aria-label")
    adres = re.sub(r"^Adres:\s*", "", adres).strip()

    website = metin_al(page, "a[data-item-id='authority']", attr="href")

    return {
        "isim": isim,
        "kategori": kategori,
        "telefon": telefon,
        "puan": puan,
        "yorum_sayisi": yorum_sayisi,
        "adres": adres,
        "website": website,
        "maps_link": page.url,
    }


# ----------------------------------------------------------------------------
# Ana akış
# ----------------------------------------------------------------------------
def main():
    ayar = yukle_json("ayarlar.json")
    bolgeler = yukle_json("bolgeler.json")

    cikti = ayar["cikti_dosyasi"]
    xlsx_ad = ayar.get("excel_dosyasi", "musteriler.xlsx")
    esik = ayar["yorum_esigi"]
    sor_esigi = ayar.get("her_kac_kayitta_sor", 0)  # 0 = hiç sorma
    il_basina = int(ayar.get("il_basina_hedef", 0) or 0)  # 0 = sınırsız

    csv_hazirla(cikti)
    gorulen = gorulenleri_yukle(cikti)
    tamamlanan = ilerleme_yukle()

    # İl başına sayaç: mevcut çıktıdaki o il kayıtları da dahil (kaldığı yerden
    # devam edelim ki toplam hedef doğru olsun). il_basina=0 ise hiç sayma.
    il_sayac = il_bazinda_say(cikti) if il_basina else {}
    il_doldu_bildirilen = set()

    # Taranacak iş listesini hazırla
    isler = []
    for il in ayar["iller"]:
        if il not in bolgeler:
            print(f"⚠ '{il}' bolgeler.json'da yok, atlanıyor.")
            continue
        ilceler = ayar["ilceler"] if ayar["ilceler"] else bolgeler[il]
        for ilce in ilceler:
            for sektor in ayar["sektorler"]:
                isler.append((il, ilce, sektor))

    toplam = len(isler)
    print(f"\n{'='*60}")
    print(f"  GOOGLE MAPS İŞLETME AVI")
    print(f"  Toplam {toplam} arama (il × ilçe × sektör)")
    print(f"  Yorum eşiği: {esik} ve altı | Çıktı: {cikti}")
    print(f"  Kaldığı yerden devam: {len(tamamlanan)} arama zaten yapılmış")
    print(f"{'='*60}\n")

    yeni_eklenen = 0

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            user_data_dir=yol("tarayici_verisi"),
            headless=not ayar["tarayici_gorunsun"],
            locale="tr-TR",
            viewport={"width": 1280, "height": 900},
            args=["--disable-blink-features=AutomationControlled"],
        )
        page = ctx.pages[0] if ctx.pages else ctx.new_page()

        for i, (il, ilce, sektor) in enumerate(isler, 1):
            anahtar = f"{il}|{ilce}|{sektor}"
            if anahtar in tamamlanan:
                continue

            # İl başına hedef doldu mu? Dolduysa bu ilin kalan tüm aramalarını
            # atla (sıradaki ile geç).
            if il_basina and il_sayac.get(il, 0) >= il_basina:
                if il not in il_doldu_bildirilen:
                    print(f"  ✅ {il} hedefe ulaştı "
                          f"({il_sayac.get(il, 0)}/{il_basina}) → sonraki ile geçiliyor.\n")
                    il_doldu_bildirilen.add(il)
                continue

            # "İlçe, İl" formatı → Google Maps konumu net anlar, başka ildeki
            # aynı isimli ilçeyle karışmaz (ör. "Esenler, İstanbul").
            if ilce.lower() == "merkez":
                sorgu = f"{sektor} {il} merkez, {il}"
            else:
                sorgu = f"{sektor} {ilce}, {il}"
            print(f"[{i}/{toplam}] 🔍 {sorgu}")

            url = (f"https://www.google.com/maps/search/"
                   f"{sorgu.replace(' ', '+')}/?hl=tr")
            try:
                page.goto(url, timeout=30000, wait_until="domcontentloaded")
            except Exception as e:
                print(f"    ✗ Sayfa açılamadı: {e}")
                continue

            cerez_onayini_gec(page)
            bekle(ayar)

            # İlk aramada 'sınırlı görünüm' kontrolü — yorum sayısı gizliyse
            # filtre anlamsız olur, kullanıcıyı durdurup uyar.
            if i == 1 and sinirli_gorunum_mu(page):
                print("\n" + "!"*60)
                print("  UYARI: Google 'sınırlı görünüm' veriyor, yorum")
                print("  sayıları gizli. Bu modda filtre ÇALIŞMAZ.")
                print("  ÇÖZÜM: ayarlar.json içinde 'tarayici_gorunsun' = true")
                print("  yap ve tekrar çalıştır.")
                print("!"*60 + "\n")
                ctx.close()
                return

            kartlar = linkleri_topla(page, ayar)

            # ÖN FİLTRE: listede yorumu eşikten ÇOK olanların detayına hiç girme.
            # (Boş aria = yorumsuz = yeni işletme = tut. None = emin değil = detayda bak.)
            adaylar = []
            for k in kartlar:
                if k["href"] in gorulen:
                    continue
                kart_yorum = yorum_karttan(k["rev"])
                if kart_yorum is not None and kart_yorum > esik:
                    continue  # yorumu çok, boşver
                adaylar.append(k)

            print(f"    {len(kartlar)} işletme bulundu → {len(adaylar)} aday "
                  f"(yorumu az), detayları alınıyor...")

            ekle_bu_arama = 0
            for k in adaylar:
                link = k["href"]
                d = isletme_detay(page, link, ayar)
                bekle(ayar, carpan=0.7)
                if not d:
                    continue
                gorulen.add(d["maps_link"])
                gorulen.add(link)

                # KESİN FİLTRE: detay sayfasındaki gerçek yorum sayısı
                if d["yorum_sayisi"] > esik:
                    continue

                # TELEFON ŞART: sadece direkt ulaşılabilen cep (05XX) numaraları.
                # 0850 / 0212 / 0216 gibi servis ve sabit hatları, numarasızları ele.
                if not cep_mi(d["telefon"]):
                    continue

                kayit = {
                    "il": il, "ilce": ilce, "sektor": sektor,
                    "tarih": datetime.now().strftime("%Y-%m-%d %H:%M"),
                    **d,
                }
                csv_yaz(cikti, kayit)
                yeni_eklenen += 1
                ekle_bu_arama += 1
                if il_basina:
                    il_sayac[il] = il_sayac.get(il, 0) + 1
                tel = d["telefon"] or "(telefon yok)"
                print(f"      ✓ {d['isim']} | {d['yorum_sayisi']} yorum | {tel}")

                # İl hedefi bu kayıtla doldu mu? Dolduysa bu aramanın kalan
                # adaylarını bırak (dış döngü sıradaki ile geçecek).
                if il_basina and il_sayac.get(il, 0) >= il_basina:
                    print(f"      ✅ {il} hedefi tamamlandı ({il_basina}).")
                    break

                # Her N kayıtta bir 'devam edeyim mi?' diye sor
                if sor_esigi and yeni_eklenen % sor_esigi == 0:
                    ilerleme_kaydet(tamamlanan)
                    print(f"\n  {'-'*50}")
                    print(f"  ⏸ Şu ana kadar {yeni_eklenen} işletme bulundu "
                          f"(hepsi {cikti} dosyasında).")
                    try:
                        cevap = input("  Devam edeyim mi?  [Enter = Evet] "
                                      "[h yazıp Enter = Hayır, dur]: ").strip().lower()
                    except EOFError:
                        cevap = ""
                    if cevap in ("h", "hayir", "hayır", "n", "no", "dur", "stop"):
                        excel_yap(cikti, xlsx_ad)
                        print("  ⏹ Durduruldu. İlerleme kaydedildi, "
                              "tekrar çalıştırınca kaldığı yerden devam eder.")
                        print(f"  📊 Excel hazır: {xlsx_ad}\n")
                        ctx.close()
                        return
                    print(f"  ▶ Devam ediliyor...\n  {'-'*50}\n")

            print(f"    → bu aramadan {ekle_bu_arama} müşteri eklendi "
                  f"(toplam {yeni_eklenen})\n")

            tamamlanan.add(anahtar)
            ilerleme_kaydet(tamamlanan)
            excel_yap(cikti, xlsx_ad)  # her aramadan sonra Excel'i tazele
            bekle(ayar, carpan=1.5)

        ctx.close()

    excel_yap(cikti, xlsx_ad)
    print(f"\n{'='*60}")
    print(f"  ✓ BİTTİ. Bu çalışmada {yeni_eklenen} yeni müşteri eklendi.")
    print(f"  📊 Excel dosyan: {yol(xlsx_ad)}")
    print(f"  (Yedek olarak CSV de var: {cikti})")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n⏸ Durduruldu. İlerleme kaydedildi, "
              "tekrar çalıştırınca kaldığı yerden devam eder.")
        sys.exit(0)
