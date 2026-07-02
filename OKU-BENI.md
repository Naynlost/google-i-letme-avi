# 🎈 Google Maps İşletme Avı — Kullanım Kılavuzu

Yeni açılan / yorumu az işletmeleri Google Maps'ten bulup **telefon, sektör, adres**
bilgileriyle Excel'e yazan araç. Amaç: bu işletmeleri arayıp balon reklam satmak.

---

## 🚀 İlk Kurulum (sadece 1 kere)

**`1-KURULUM.bat`** dosyasına çift tıkla. Gerekli her şeyi otomatik kurar.
(Bittiğinde "KURULUM TAMAM" yazısını göreceksin, pencereyi kapatabilirsin.)

---

## ▶️ Çalıştırma

**`2-CALISTIR.bat`** dosyasına çift tıkla.

- Bir tarayıcı penceresi açılır ve kendi kendine arama yapar — **ona dokunma**, sadece izle.
- Bulduğu işletmeleri `musteriler.xlsx` dosyasına yazar (**sadece telefon numarası olanları**).
- İstediğin an pencereyi kapatabilirsin; **tekrar çalıştırınca kaldığı yerden devam eder.**

> ⚠️ Tarayıcı penceresini kapatma (işi o yapıyor). Bilgisayarını başka işin için
> kullanmaya devam edebilirsin, o arka planda çalışır.

---

## 📊 Sonuçlar

**`musteriler.xlsx`** → çift tıkla, Excel'de açılır. Her bilgi **ayrı sütunda**,
başlıklar üstte sabit, filtreli. Asıl kullanacağın dosya budur:

| İlçe / İl | Sektör | İşletme Adı | Kategori | **Telefon** | Puan | Yorum Sayısı | Adres | Web Sitesi | Maps Linki | Tarih |
|-----------|--------|------|----------|---------|------|--------------|-------|---------|-----------|-------|

(Konum tek sütunda birleşik yazılır: ör. **Esenler / İstanbul** — başka ildeki aynı isimli ilçeyle karışmaz.)

- Program her aramadan sonra Excel'i **kendiliğinden günceller**.
- Telefon numaraları baştaki sıfırı kaybetmez, "5,32E+10" gibi bozulmaz (metin olarak yazılır).
- Sadece **telefonu olan** işletmeler eklenir (numarasız = aranamaz = işe yaramaz).
- Programın bir iç yedeği `veri\` klasöründe durur — ona dokunma, sen sadece **xlsx'i** kullan.

> ⚠️ Program çalışırken `musteriler.xlsx`'i Excel'de **açık tutma** — açıkken
> güncelleyemez. Önce kapat, sonra çalıştır; bakmak isteyince durdurup aç.

---

## ⚙️ Ayarları Değiştirme — `ayarlar.json`

Not Defteri ile aç, değiştir, kaydet. Önemli ayarlar:

- **`yorum_esigi`** (varsayılan 15): Bu sayı ve altında yorumu olan işletmeler alınır.
  Daha taze/yeni isteğin varsa 5 yap; daha çok sonuç istersen 30 yap.
- **`sektorler`**: Aranacak sektörler. İstediğini ekle/çıkar.
- **`iller`**: Hangi iller taransın (`["İstanbul"]` gibi tek il de yazabilirsin).
- **`ilceler`**: Boş `[]` = ilin tüm ilçeleri. Belirli ilçe istersen:
  `["Kadıköy", "Beşiktaş"]`.
- **`her_kac_kayitta_sor`**: Her bu kadar işletme bulununca **"Devam edeyim mi?"**
  diye sorar (varsayılan 20). O an konsolda **Enter** = devam, **h + Enter** = dur.
  `0` yaparsan hiç sormaz, sonuna kadar gider.
- **`min_bekleme_sn` / `max_bekleme_sn`**: İşlemler arası bekleme. **DÜŞÜRME** —
  yavaş gitmek banlanmamak için şart.
- **`tarayici_gorunsun`**: `true` bırak. `false` yaparsan Google yorum sayılarını
  gizler ve filtre bozulur (program seni uyarır ve durur).

---

## 📍 Bölge / adres değiştirme (3 ili bitirince başka yere geçmek)

Tüm Türkiye (**81 il, 973 ilçe**) zaten hazır. Başka bir ile geçmek için sadece
`ayarlar.json` içindeki **`iller`** satırını değiştir:

```json
"iller": ["Antalya"],
"ilceler": [],
```

- `iller`: Hangi il(ler) taransın. Birden fazla yazabilirsin:
  `["Bursa", "Antalya", "Konya"]`.
- `ilceler`: Boş `[]` bırakırsan o ilin **tüm ilçeleri** taranır. Belirli ilçe
  istersen: `["Muratpaşa", "Kepez"]` (bu ilçeler yazdığın ilde olmalı).

> İl adlarını `bolgeler.json`'daki yazımıyla aynı yaz (örn. "Şanlıurfa",
> "Kahramanmaraş", "Afyonkarahisar"). 81 ilin hepsi orada mevcut.

İpucu: Aynı ili tekrar taratmak istersen (ör. yeni açılanları yakalamak için),
`ilerleme.json` dosyasını sil — böylece o bölgeyi baştan tarar. `veri\` klasöründeki
eski kayıtlar korunur, tekrar eklenmez (aynı işletme iki kez yazılmaz).

## 💡 Tavsiye edilen kullanım

1. Önce **tek bir ilçeyle** dene (ör. `iller: ["İstanbul"]`, `ilceler: ["Kadıköy"]`).
2. Çıkan listeyi ara, işe yarıyor mu gör.
3. İşe yarıyorsa ilçeleri/illeri yavaş yavaş genişlet.
4. Her gün bir miktar çalıştır — acele etme, banlanma riskini sıfıra yakın tutar.

---

## ❓ Sorun olursa

- **"Sınırlı görünüm" uyarısı çıktı:** `ayarlar.json` → `tarayici_gorunsun` = `true` yap.
- **CAPTCHA / robot doğrulaması çıktı:** Programı durdur, birkaç saat bekle, tekrar
  başlat. Bekleme sürelerini biraz artır.
- **Hiç sonuç gelmiyor / program çöküyor:** Google sayfa tasarımını değiştirmiş
  olabilir. Bana (yazılımcına) söyle, güncellerim.
- **Az sonuç geliyor:** Artık sadece telefonu olan işletmeler ekleniyor; telefonsuzlar
  atlanıyor (zaten aranamazlardı). Daha çok sonuç için `yorum_esigi`'ni artırabilirsin.
