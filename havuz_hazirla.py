# -*- coding: utf-8 -*-
"""musteriler.xlsx + veri/musteriler_yedek.csv -> HAVUZ_AKTAR.csv
HAVUZ kolon duzenine birebir uyar, telefona gore kopyalari ayiklar.
Il/Ilce GERCEK ADRESTEN cekilir (scraper'in arama bolgesi yanlis olabiliyor)."""
import csv, os, glob, re

HAVUZ_BASLIK = ['ID','İşletme Adı','Telefon','Kategori','Adres','Puan',
    'Yorum Sayısı','İl','İlçe','Durum','Atanan','Atanma Tarihi',
    'Arandı mı','Sonuç','Not','Geri Dönüş Tarihi']

def norm_tel(t):
    return ''.join(ch for ch in str(t) if ch.isdigit())

def low(s):
    # Turkce-guvenli kucultme: 'İ' duz 'i' olsun (birlesik nokta sorunu cozulur)
    return str(s).replace('İ', 'i').replace('I', 'i').strip().lower()

# İstanbul'un 39 ilçesi (gerçek yazımlarıyla). Adreste bunlardan hangisi
# geçiyorsa (en sondaki tercih) gerçek ilçe odur.
ISTANBUL_ILCE = ['Adalar','Arnavutköy','Ataşehir','Avcılar','Bağcılar',
 'Bahçelievler','Bakırköy','Başakşehir','Bayrampaşa','Beşiktaş','Beykoz',
 'Beylikdüzü','Beyoğlu','Büyükçekmece','Çatalca','Çekmeköy','Esenler',
 'Esenyurt','Eyüpsultan','Eyüp','Fatih','Gaziosmanpaşa','Güngören','Kadıköy',
 'Kağıthane','Kartal','Küçükçekmece','Maltepe','Pendik','Sancaktepe','Sarıyer',
 'Silivri','Sultanbeyli','Sultangazi','Şile','Şişli','Tuzla','Ümraniye',
 'Üsküdar','Zeytinburnu']

def istanbul_ilce_tara(la):
    """İstanbul ilçe adını adres içinde (küçük harfli 'la') tarar; en SONDA
    geçeni seçer. Bulamazsa ''. Sadece il İstanbul iken çağrılmalı."""
    en_iyi, en_idx = '', -1
    for ilce in ISTANBUL_ILCE:
        i = la.rfind(low(ilce))
        if i != -1 and (i > en_idx or (i == en_idx and len(ilce) > len(en_iyi))):
            en_iyi, en_idx = ilce, i
    return en_iyi

def adresten_il_ilce(adres):
    """Adresten (İl, İlçe) çıkarır. İL = son '/' sonrası (en güvenilir).
    İL İstanbul ise ilçeyi bilinen listeden alır; değilse '/' öncesi son
    parçadan (posta kodunu atarak) çıkarır. Bulamazsa ('','')."""
    adres = (adres or '').strip()
    if not adres:
        return ('', '')
    pos = adres.rfind('/')
    if pos != -1:
        sag = adres[pos + 1:]
        il = sag.split(',')[0].split('-')[0].strip()
        # İL İstanbul ise: ilçe yazımını bilinen listeden tara (yalnız burada!)
        if low(il) == low('İstanbul'):
            scan = istanbul_ilce_tara(low(adres))
            if scan:
                return ('İstanbul', scan)
            il = 'İstanbul'
        # '/' öncesi son virgül parçası = İlçe (baştaki posta kodunu at)
        parca = adres[:pos].strip().rstrip(',').split(',')[-1].strip()
        m = re.match(r'^\s*\d{4,5}\s+(.*)$', parca)
        ilce = (m.group(1) if m else parca).strip()
        if len(ilce) > 25 or any(ch.isdigit() for ch in ilce): ilce = ''
        if len(il) > 25 or any(ch.isdigit() for ch in il): il = ''
        if il or ilce:
            return (il, ilce)
    # '/' yoksa: İstanbul varsayımıyla ilçe taraması (yedek)
    s2 = istanbul_ilce_tara(low(adres))
    if s2:
        return ('İstanbul', s2)
    return ('', '')

# Basliklarin farkli yazimlarini ayni alana esle (kucuk harf):
ES = {
    'isim':         ['isim','işletme adı','isletme adi','ad','firma','firma adı'],
    'telefon':      ['telefon','tel','phone'],
    'kategori':     ['kategori','category'],
    'adres':        ['adres','address'],
    'puan':         ['puan','rating'],
    'yorum_sayisi': ['yorum_sayisi','yorum sayısı','yorum sayisi','yorum'],
    'il':           ['il','şehir','sehir','city'],
    'ilce':         ['ilce','ilçe','district'],
    'ilce_il':      ['ilçe / il','ilce / il','ilçe/il','ilce/il'],  # birlesik kolon
}

def satir_to_dict(row_by_header):
    """row_by_header: {baslik_kucuk: deger} -> standart alan sozlugu"""
    def bul(alan):
        for ad in ES[alan]:
            v = row_by_header.get(low(ad))
            if v and v.strip():
                return v.strip()
        return ''
    d = {k: bul(k) for k in ['isim','telefon','kategori','adres','puan','yorum_sayisi','il','ilce']}
    # Birlesik "İlçe / İl" kolonu varsa ayir
    birlesik = bul('ilce_il')
    if birlesik and ('/' in birlesik):
        parca = [p.strip() for p in birlesik.split('/')]
        if len(parca) >= 2:
            if not d['ilce']: d['ilce'] = parca[0]
            if not d['il']:   d['il']   = parca[1]
    return d

kayitlar = []
seen = set()

def ekle(d):
    tel = norm_tel(d.get('telefon',''))
    if tel and tel in seen:
        return
    if tel:
        seen.add(tel)
    kayitlar.append(d)

# 1) xlsx oku
try:
    import openpyxl
    for path in glob.glob('*.xlsx'):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        basliklar = [low(c) if c is not None else '' for c in next(rows)]
        for row in rows:
            if row is None or all(c is None for c in row):
                continue
            rbh = {basliklar[i]: ('' if v is None else str(v))
                   for i, v in enumerate(row) if i < len(basliklar)}
            ekle(satir_to_dict(rbh))
        print('xlsx okundu:', path)
except ImportError:
    print('openpyxl yok, xlsx atlandi')

# 2) yedek CSV oku (noktali virgul)
for path in glob.glob('veri/*.csv') + glob.glob('*.csv'):
    if os.path.basename(path).upper().startswith('HAVUZ_AKTAR'):
        continue
    try:
        with open(path, encoding='utf-8-sig') as f:
            r = csv.DictReader(f, delimiter=';')
            for row in r:
                rbh = {low(k): (v or '') for k, v in row.items()}
                ekle(satir_to_dict(rbh))
        print('csv okundu:', path)
    except Exception as e:
        print('csv atlandi:', path, e)

# 3) HAVUZ_AKTAR.csv yaz
# Dosya Excel'de/editorde ACIKSA Windows kilitler -> PermissionError.
# Kullaniciya net Turkce mesaj ver, cirkin traceback gosterme.
try:
    f = open('HAVUZ_AKTAR.csv', 'w', encoding='utf-8-sig', newline='')
except PermissionError:
    print('---')
    print('HATA: HAVUZ_AKTAR.csv su an ACIK oldugu icin yazilamadi.')
    print('Lutfen dosyayi Excel\'de / editorde KAPATIP bu programi tekrar calistirin.')
    raise SystemExit(1)

duzeltilen = 0
with f:
    w = csv.writer(f)
    w.writerow(HAVUZ_BASLIK)
    for i, d in enumerate(kayitlar, 1):
        il_a, ilce_a = adresten_il_ilce(d.get('adres', ''))
        il   = il_a   or d.get('il', '')
        ilce = ilce_a or d.get('ilce', '')
        # Scraper'in ilcesi adresle uyusmuyorsa say
        if ilce_a and d.get('ilce') and low(ilce_a) != low(d.get('ilce')):
            duzeltilen += 1
        w.writerow([
            'L%04d' % i, d.get('isim',''), d.get('telefon',''), d.get('kategori',''),
            d.get('adres',''), d.get('puan',''), d.get('yorum_sayisi',''),
            il, ilce, 'Boşta', '', '', '', '', '', ''
        ])

print('---')
print('TOPLAM benzersiz kayit:', len(kayitlar))
print('Adresten ilce duzeltilen (scraper ile uyusmayan):', duzeltilen)
print('Dosya: HAVUZ_AKTAR.csv')
