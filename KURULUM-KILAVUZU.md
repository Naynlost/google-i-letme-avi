# 🎈 Balon Lead Dağıtım Sistemi — Kurulum Kılavuzu

Bu sistem, taradığın işletmeleri pazarlamacılara **ayrı ayrı, gizli** dağıtmanı sağlar.
Kurulum tek seferlik, yaklaşık 10 dakika. Kod bilmen gerekmiyor — sadece tıkla-yapıştır.

---

## Yapı (ne kuracağız?)

- **MASTER dosya** (sen + müdür görür): HAVUZ, DAĞITIM, RAPOR, AYARLAR, HAM sekmeleri
- **Her pazarlamacı için ayrı dosya**: sadece o kişiyle paylaşılır, sadece kendi işlerini görür
- Pazarlamacılar HAVUZ'u / müdür sayfasını / birbirini **göremez** ✅

---

## ADIM 1 — Boş MASTER dosyasını oluştur

1. [sheets.google.com](https://sheets.google.com) → **Boş elektronik tablo**
2. Sol üstten adını **`Balon MASTER`** yap.

## ADIM 2 — Kodu yapıştır

1. Üst menü: **Uzantılar → Apps Komut Dosyası** (= Apps Script, Türkçesi budur)
2. Açılan ekrandaki tüm yazıyı sil.
3. `BalonSistemi.gs` dosyasının **içeriğinin tamamını** kopyala, oraya yapıştır.
4. Üstteki **kaydet** ikonuna (💾) bas.
5. Google Sheets sekmesine dön ve **sayfayı yenile** (F5).
6. Birkaç saniye sonra üstte yeni bir menü çıkar: **🎈 Balon Sistemi**

## ADIM 3 — Sayfaları kur

1. Menü: **🎈 Balon Sistemi → 1) Sayfaları Kur**
2. İlk çalıştırmada Google **izin** ister:
   - "Yetkilendirme gerekli" → **İzinleri İncele** → kendi hesabını seç
   - "Google bu uygulamayı doğrulamadı" → **Gelişmiş → (proje adına) git** → **İzin Ver**
   - ⚠️ Bu uyarı normaldir — uygulama senin kendi kodun, dışarıdan değil.
3. Alt sekmelerde HAVUZ / DAĞITIM / RAPOR / AYARLAR / HAM görünür.

## ADIM 4 — Pazarlamacıları yaz

1. **AYARLAR** sekmesine git.
2. Her satıra bir pazarlamacının **Adı**nı yaz.
   - **E-postası (Gmail) varsa** B sütununa yaz → dosya sadece o kişiye davet edilir (en güvenli).
   - **E-postası yoksa B'yi boş bırak** → dosya "linki olan düzenleyebilir" olur. Linki sen WhatsApp'tan gönderirsin, kişi hesapsız doldurur. (Kişi linkini başkasına vermesin.)
   - Örnek satırı sil, fazla boş satırları temizle.
   - C ve D sütunlarına dokunma — onları sistem otomatik dolduracak.

## ADIM 5 — Pazarlamacı dosyalarını oluştur

1. Menü: **🎈 Balon Sistemi → 2) Pazarlamacı Dosyalarını Oluştur**
2. Sistem her pazarlamacı için ayrı bir Google Sheets açar, kişinin e-postasıyla paylaşır.
3. Bittiğinde AYARLAR'da her satırın yanında **dosya linki** belirir.
4. Pazarlamacılara Drive'dan davet maili otomatik gider (linki ayrıca da gönderebilirsin).

## ADIM 6 — Eski verilerini aktar (1224 işletme, hazır dosya)

Senin için tüm eski veriyi (musteriler.xlsx + yedek CSV) birleştirip, kopyaları ayıklayıp
HAVUZ'a birebir uyan **`HAVUZ_AKTAR.csv`** dosyasını hazırladım. Sadece içe aktar:

1. MASTER'da alt sekmelerden **HAVUZ**'a tıkla.
2. Üst menü: **Dosya → İçe aktar → Yükle** → bilgisayardan **`HAVUZ_AKTAR.csv`** seç.
3. "İçe aktarma konumu" → **Geçerli sayfayı değiştir** (Replace current sheet) seç.
   - Ayırıcıyı otomatik algılar, "Evet/İçe aktar"a bas.
4. HAVUZ artık 1224 işletmeyle dolu, hepsi Durum = "Boşta". ✅

> **Sonraki taramalar için:** Yeni `musteriler.xlsx`'i oluşturduktan sonra `havuz_hazirla.py`
> dosyasını tekrar çalıştır → güncel `HAVUZ_AKTAR.csv` çıkar. Bunu yeniden içe aktarırsan
> eski sonuçlar silinir! O yüzden ileride yeni veri eklerken **HAM yöntemini** kullan:
> yeni satırları HAM sekmesine başlık satırıyla yapıştır → menü "📥 HAM verisini HAVUZ'a aktar"
> (üstüne yazmaz, sadece yeni/kopyasızları ekler). İlk dolum için içe aktarma en hızlısı.

## ADIM 7 — Otomatik senkronu aç (1 kez)

1. Menü: **🎈 Balon Sistemi → ⏱️ Otomatik senkronu aç (10 dk)**
2. Artık pazarlamacılar sonuç girdikçe RAPOR otomatik güncellenir.

✅ **Kurulum bitti.**

---

## Günlük Kullanım

### Müdür — kişi dağıtmak için
1. MASTER → **DAĞITIM** sekmesi.
2. Her pazarlamacının yanına bugün kaç kişi vereceğini **Adet** sütununa yaz (örn. 50).
   - İstersen **İl** veya **Kategori** filtresi yaz (boş bırakırsan havuzdan rastgele uygun olanları verir).
3. Menü: **🎈 Balon Sistemi → 📤 Dağıtımı Uygula**
4. Seçilen kişiler otomatik ilgili pazarlamacının dosyasına düşer. Aynı kişi iki kişiye gitmez.

### Pazarlamacı — arama yapmak için
1. Kendi dosyasını açar (Drive'da "İşlerim - [Ad]").
2. Aradıkça: **Arandı mı** kutusunu işaretler, **Sonuç** açılır listesinden seçer (Olumlu/Olumsuz/Ulaşılamadı/Tekrar Aranacak), **Not** ve gerekiyorsa **Geri Dönüş Tarihi** yazar.
3. Başka bir şey yapmasına gerek yok — sonuçlar otomatik MASTER'a döner.

### Müdür/sen — sonuçları görmek için
- **RAPOR** sekmesi her 10 dakikada güncellenir.
- Hemen görmek istersen: Menü → **🔄 Sonuçları Topla + Raporu Güncelle**

---

## Sık Sorulanlar

**Yeni pazarlamacı eklersem?** AYARLAR'a ad+e-posta ekle → Menü "2) Pazarlamacı Dosyalarını Oluştur" (sadece yenisini kurar). DAĞITIM'a da satırını ekle.

**Pazarlamacı havuzu görebilir mi?** Hayır. Sadece kendi dosyasına erişimi var. HAVUZ ve müdür sayfası MASTER'da, MASTER ona paylaşılmadı.

**Bir kişiyi geri çekmek / yeniden dağıtmak?** HAVUZ'da o satırın Durum'unu "Boşta" yap, Atanan'ı sil → tekrar dağıtıma girer.

**Müdüre erişim:** MASTER dosyasında sağ üst **Paylaş** → müdürün e-postası → Düzenleyici. (Pazarlamacılara MASTER'ı ASLA paylaşma.)
