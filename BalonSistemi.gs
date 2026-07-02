/****************************************************************************
 *  🎈 BALON LEAD DAĞITIM SİSTEMİ  —  Google Apps Script
 *
 *  Bu kod, Google Sheets içinde çalışır ve şu yapıyı KENDİ KENDİNE kurar:
 *
 *    MASTER (bu dosya)              ← sadece SEN (yazılımcı) + MÜDÜR görür
 *      ├── HAVUZ      : taranan tüm işletmeler + durumları
 *      ├── DAĞITIM    : müdür buradan kişi atar
 *      ├── RAPOR      : kim kaç aradı, kaç olumlu (canlı)
 *      ├── AYARLAR    : pazarlamacı adı + e-posta listesi
 *      └── HAM        : eski/yeni CSV verisini buraya yapıştır → HAVUZ'a aktar
 *
 *    Her pazarlamacı için AYRI bir Google Sheets dosyası
 *      └── İŞLERİM    : sadece kendine atanan kişiler + sonuç sütunları
 *          (sadece o pazarlamacının e-postasıyla paylaşılır)
 *
 *  KURULUM: Bu kodu Sheets > Uzantılar > Apps Script içine yapıştır,
 *  kaydet, sayfayı yenile. Üstte "🎈 Balon Sistemi" menüsü çıkar.
 *  Kurulum sırası kılavuzdadır (KURULUM-KILAVUZU.md).
 ****************************************************************************/

// ----------------------- SABİTLER (kolon sıraları) -----------------------
// HAVUZ kolonları (1'den başlar)
const H = {
  ID: 1, ISLETME: 2, TELEFON: 3, KATEGORI: 4, ADRES: 5, PUAN: 6, YORUM: 7,
  IL: 8, ILCE: 9, DURUM: 10, ATANAN: 11, ATAMA_TARIHI: 12,
  ARANDI: 13, SONUC: 14, NOT: 15, DONUS_TARIHI: 16
};
const HAVUZ_BASLIK = ['ID','İşletme Adı','Telefon','Kategori','Adres','Puan',
  'Yorum Sayısı','İl','İlçe','Durum','Atanan','Atanma Tarihi',
  'Arandı mı','Sonuç','Not','Geri Dönüş Tarihi'];

// Pazarlamacı dosyasındaki İŞLERİM kolonları
const P = {
  ID: 1, ISLETME: 2, TELEFON: 3, KATEGORI: 4, ADRES: 5, IL: 6, ILCE: 7,
  ARANDI: 8, SONUC: 9, NOT: 10, DONUS_TARIHI: 11
};
const ISLERIM_BASLIK = ['ID(silme)','İşletme Adı','Telefon','Kategori','Adres',
  'İl','İlçe','Arandı mı','Sonuç','Not','Geri Dönüş Tarihi'];

const SONUC_SECENEKLERI = ['Olumlu','Olumsuz','Ulaşılamadı','Tekrar Aranacak'];
const DURUM_BOSTA = 'Boşta';
const DURUM_ATANDI = 'Atandı';
const DURUM_TAMAM  = 'Tamamlandı';

// ============================ MENÜ ============================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🎈 Balon Sistemi')
    .addItem('1) Sayfaları Kur (ilk kurulum)', 'ilkKurulum')
    .addItem('2) Pazarlamacı Dosyalarını Oluştur', 'pazarlamaciDosyalariniKur')
    .addItem('🔁 DAĞITIM listesini yenile (AYARLAR\'dan)', 'dagitimListesiniYenile')
    .addSeparator()
    .addItem('📥 HAM verisini HAVUZ\'a aktar', 'hamVeriyiAktar')
    .addItem('📍 İl/İlçe\'yi adresten düzelt', 'ilIlceyiAdrestenDuzelt')
    .addItem('📤 Dağıtımı Uygula', 'dagitimiUygula')
    .addItem('🔄 Sonuçları Topla + Raporu Güncelle', 'otomatikSenkron')
    .addSeparator()
    .addItem('📵 Cep olmayanları sil (0212/0850/444)', 'cepOlmayanlariSil')
    .addItem('🧹 Pazarlamacı sayfalarını temizle (onar)', 'pazarlamaciSayfalariniTemizle')
    .addItem('♻️ HAVUZ atamalarını sıfırla (test)', 'havuzAtamalariniSifirla')
    .addSeparator()
    .addItem('⏱️ Otomatik senkronu aç (10 dk)', 'triggerKur')
    .addItem('⏹️ Otomatik senkronu kapat', 'triggerKaldir')
    .addToUi();
}

// ===================== 1) İLK KURULUM =====================
function ilkKurulum() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  havuzKur_(ss);
  ayarlarKur_(ss);
  dagitimKur_(ss);
  raporKur_(ss);
  hamKur_(ss);
  // İlk sayfa "Sayfa1" boşsa silmeye çalışma riski — bırakıyoruz.
  SpreadsheetApp.getUi().alert('✅ Sayfalar kuruldu.\n\nŞimdi AYARLAR sekmesine pazarlamacıların adı + e-postasını yaz, sonra menüden "2) Pazarlamacı Dosyalarını Oluştur" çalıştır.');
}

function havuzKur_(ss) {
  let sh = ss.getSheetByName('HAVUZ') || ss.insertSheet('HAVUZ');
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HAVUZ_BASLIK.length).setValues([HAVUZ_BASLIK])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('white');
    sh.setFrozenRows(1);
    sh.getRange(1, H.DURUM).setNote('Boşta = kimseye atanmadı | Atandı | Tamamlandı');
  }
  havuzBoyamaKur_(ss); // Durum'a göre otomatik renklendirme
  sh.autoResizeColumns(1, HAVUZ_BASLIK.length);
}

// HAVUZ'da Durum sütununa (J) göre satırı otomatik renklendirir.
// Koşullu biçimlendirme => durum değişince renk de kendiliğinden güncellenir.
function havuzBoyamaKur_(ss) {
  const sh = ss.getSheetByName('HAVUZ');
  if (!sh) return;
  const son = Math.max(sh.getMaxRows(), 2);
  const aralik = sh.getRange('A2:P' + son); // tüm satır (16 kolon)
  // Durum = J sütunu (H.DURUM = 10). Formülde $J2 ile satır bazlı bakar.
  const kurallar = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$J2="' + DURUM_ATANDI + '"')
      .setBackground('#fce8b2')   // açık turuncu — Atandı
      .setRanges([aralik]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$J2="' + DURUM_TAMAM + '"')
      .setBackground('#b7e1cd')   // açık yeşil — Tamamlandı
      .setRanges([aralik]).build()
  ];
  sh.setConditionalFormatRules(kurallar);
}

function ayarlarKur_(ss) {
  let sh = ss.getSheetByName('AYARLAR') || ss.insertSheet('AYARLAR');
  if (sh.getLastRow() === 0) {
    sh.getRange('A1:D1').setValues([['Pazarlamacı Adı','E-posta','Dosya URL (otomatik)','Dosya ID (otomatik)']])
      .setFontWeight('bold').setBackground('#188038').setFontColor('white');
    sh.getRange('A2:B7').setValues([
      ['Örnek Ahmet','ahmet@gmail.com','',''].slice(0,2),
      ['',''],['',''],['',''],['',''],['','']
    ]);
    sh.setColumnWidth(3, 320);
    sh.getRange('A9').setValue('↑ İlk satırı örnek olarak doldurdum. Gerçek isim+e-postaları yaz, fazla satırları temizle.')
      .setFontColor('#999');
  }
}

function dagitimKur_(ss) {
  let sh = ss.getSheetByName('DAĞITIM') || ss.insertSheet('DAĞITIM');
  sh.clear();
  sh.getRange('A1').setValue('📤 BUGÜNKÜ DAĞITIM').setFontSize(14).setFontWeight('bold');
  sh.getRange('A2').setValue('Her pazarlamacı için "Adet" yaz (kaç kişi verilecek), istersen il/kategori filtrele, sonra menü > "Dağıtımı Uygula".')
    .setFontColor('#666');
  sh.getRange('A4:D4').setValues([['Pazarlamacı','Adet','İl filtre (boş=hepsi)','Kategori filtre (boş=hepsi)']])
    .setFontWeight('bold').setBackground('#e8710a').setFontColor('white');
  // Pazarlamacı isimlerini AYARLAR'dan çek
  const isimler = pazarlamacilariOku_(ss).map(p => [p.ad, '', '', '']);
  if (isimler.length) {
    sh.getRange(5, 1, isimler.length, 4).setValues(isimler);
  }
  sh.setColumnWidth(1, 160); sh.setColumnWidth(3, 160); sh.setColumnWidth(4, 200);
}

// Pazarlamacı isimlerini AYARLAR'dan DAĞITIM'a tazeler (girilen Adet/filtreyi korur)
function dagitimListesiniYenile() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dag = ss.getSheetByName('DAĞITIM');
  if (!dag) { dagitimKur_(ss); return; }
  // Mevcut değerleri isme göre sakla
  const eski = {};
  if (dag.getLastRow() >= 5) {
    dag.getRange(5, 1, dag.getLastRow()-4, 4).getValues().forEach(r => {
      if (r[0]) eski[(r[0]+'').trim()] = [r[1], r[2], r[3]];
    });
  }
  // Eski satırları temizle (başlıkları koru)
  if (dag.getLastRow() >= 5) dag.getRange(5, 1, dag.getLastRow()-4, 4).clearContent();
  const list = pazarlamacilariOku_(ss);
  if (!list.length) { SpreadsheetApp.getUi().alert('AYARLAR boş. Önce pazarlamacı adlarını yaz.'); return; }
  const satirlar = list.map(p => {
    const v = eski[p.ad] || ['', '', ''];
    return [p.ad, v[0], v[1], v[2]];
  });
  dag.getRange(5, 1, satirlar.length, 4).setValues(satirlar);
  SpreadsheetApp.getUi().alert('✅ DAĞITIM listesi güncellendi (' + satirlar.length + ' pazarlamacı).');
}

function raporKur_(ss) {
  let sh = ss.getSheetByName('RAPOR') || ss.insertSheet('RAPOR');
  sh.clear();
  sh.getRange('A1').setValue('📊 RAPOR').setFontSize(14).setFontWeight('bold');
  raporGuncelle_(ss); // ilk içerik
}

function hamKur_(ss) {
  let sh = ss.getSheetByName('HAM') || ss.insertSheet('HAM');
  if (sh.getLastRow() === 0) {
    sh.getRange('A1').setValue('⬇️ Eski/yeni CSV verini (scraper çıktısı) BAŞLIK SATIRIYLA birlikte buraya yapıştır, sonra menü > "HAM verisini HAVUZ\'a aktar".')
      .setFontColor('#c5221f').setFontWeight('bold');
    sh.getRange('A2').setValue('Beklenen başlıklar (yakın yazımlar da tanınır): İşletme/Ad, Telefon, Kategori, Adres, Puan, Yorum, İl, İlçe')
      .setFontColor('#666');
  }
}

// ===================== 2) PAZARLAMACI DOSYALARI =====================
function pazarlamaciDosyalariniKur() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ayar = ss.getSheetByName('AYARLAR');
  const list = pazarlamacilariOku_(ss);
  if (!list.length) { SpreadsheetApp.getUi().alert('AYARLAR boş. Önce ad + e-posta yaz.'); return; }

  // Düzenli dursun diye bir klasör
  const klasor = klasorBulVeyaOlustur_('Balon - Pazarlamacı Dosyaları');

  let kurulan = 0;
  for (let i = 0; i < list.length; i++) {
    const p = list[i];
    if (p.dosyaId) continue; // zaten var
    const yeni = SpreadsheetApp.create('İşlerim - ' + p.ad);
    const sh = yeni.getSheets()[0];
    sh.setName('İŞLERİM');
    sh.getRange(1, 1, 1, ISLERIM_BASLIK.length).setValues([ISLERIM_BASLIK])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('white');
    sh.setFrozenRows(1);
    // ID kolonunu gizle (pazarlamacı görmesin/bozmasın)
    sh.hideColumns(P.ID);
    // NOT: Onay kutusu + açılır liste, atama sırasında sadece veri eklenen
    // satırlara konur. Önceden 1000 satıra koymak "son satır"ı bozuyordu.
    sh.autoResizeColumns(1, ISLERIM_BASLIK.length);

    // Dosyayı klasöre taşı + paylaş
    const file = DriveApp.getFileById(yeni.getId());
    file.moveTo(klasor);
    if (p.email) {
      // E-posta varsa: sadece o kişiye davet (en güvenli)
      file.addEditor(p.email);
    } else {
      // E-posta yoksa: "linki olan düzenleyebilir" — hesapsız erişim
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
    }

    // AYARLAR'a URL + ID yaz
    ayar.getRange(p.satir, 3).setValue(yeni.getUrl());
    ayar.getRange(p.satir, 4).setValue(yeni.getId());
    kurulan++;
  }
  dagitimKur_(ss); // DAĞITIM listesini güncel isimlerle tazele
  SpreadsheetApp.getUi().alert('✅ ' + kurulan + ' pazarlamacı dosyası oluşturuldu ve paylaşıldı.\nDosya linkleri AYARLAR sekmesinde.\nDAĞITIM sekmesi isimlerle dolduruldu.');
}

// ===================== 📥 HAM → HAVUZ AKTAR =====================
function hamVeriyiAktar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ham = ss.getSheetByName('HAM');
  const havuz = ss.getSheetByName('HAVUZ');
  if (!ham || ham.getLastRow() < 2) { SpreadsheetApp.getUi().alert('HAM boş. Önce CSV verini yapıştır.'); return; }

  // HAM başlığını bul (ilk dolu satırı başlık say — açıklama satırlarını atla)
  const veri = ham.getDataRange().getValues();
  let basRow = -1;
  for (let r = 0; r < veri.length; r++) {
    const satir = veri[r].map(x => (x + '').toLowerCase());
    if (satir.some(c => c.includes('telefon')) ||
        satir.some(c => c.includes('işletme') || c.includes('isletme') || c === 'ad' || c.includes('ad '))) {
      basRow = r; break;
    }
  }
  if (basRow === -1) { SpreadsheetApp.getUi().alert('HAM içinde başlık satırı bulunamadı (Telefon / İşletme başlığı yok).'); return; }

  const baslik = veri[basRow].map(x => (x + '').toLowerCase().trim());
  const idx = (anahtarlar) => {
    for (let k = 0; k < anahtarlar.length; k++) {
      const j = baslik.findIndex(b => b.includes(anahtarlar[k]));
      if (j !== -1) return j;
    }
    return -1;
  };
  const map = {
    isletme: idx(['işletme','isletme','ad','isim','firma']),
    telefon: idx(['telefon','tel','phone']),
    kategori: idx(['kategori','sektör','sektor','category']),
    adres: idx(['adres','address']),
    puan: idx(['puan','rating','yıldız','yildiz']),
    yorum: idx(['yorum','review']),
    il: idx(['il','şehir','sehir','city']),
    ilce: idx(['ilçe','ilce','district'])
  };

  // Mevcut telefonları topla (kopya engelleme)
  const mevcut = new Set();
  if (havuz.getLastRow() > 1) {
    havuz.getRange(2, H.TELEFON, havuz.getLastRow() - 1, 1).getValues()
      .forEach(r => { const t = telNormalize_(r[0]); if (t) mevcut.add(t); });
  }
  let sonId = havuzSonId_(havuz);

  const ekle = [];
  for (let r = basRow + 1; r < veri.length; r++) {
    const row = veri[r];
    if (row.every(c => c === '' || c === null)) continue;
    const tel = map.telefon >= 0 ? row[map.telefon] : '';
    if (!cepMi_(tel)) continue; // sadece cep (05XX) — 0212/0850/444 atlanır
    const telN = telNormalize_(tel);
    if (telN && mevcut.has(telN)) continue; // kopya
    if (telN) mevcut.add(telN);
    sonId++;
    const yeni = new Array(HAVUZ_BASLIK.length).fill('');
    yeni[H.ID-1]       = 'L' + ('0000'+sonId).slice(-4);
    yeni[H.ISLETME-1]  = map.isletme >=0 ? row[map.isletme] : '';
    yeni[H.TELEFON-1]  = tel;
    yeni[H.KATEGORI-1] = map.kategori>=0 ? row[map.kategori]: '';
    yeni[H.ADRES-1]    = map.adres   >=0 ? row[map.adres]   : '';
    yeni[H.PUAN-1]     = map.puan    >=0 ? row[map.puan]    : '';
    yeni[H.YORUM-1]    = map.yorum   >=0 ? row[map.yorum]   : '';
    yeni[H.IL-1]       = map.il      >=0 ? row[map.il]      : '';
    yeni[H.ILCE-1]     = map.ilce    >=0 ? row[map.ilce]    : '';
    // İl/İlçe'yi gerçek adresten düzelt (scraper'ın arama bölgesi yanlış olabilir)
    const ilIlce = adrestenIlIlce_(yeni[H.ADRES-1]);
    if (ilIlce[1]) { yeni[H.ILCE-1] = ilIlce[1]; if (ilIlce[0]) yeni[H.IL-1] = ilIlce[0]; }
    yeni[H.DURUM-1]    = DURUM_BOSTA;
    ekle.push(yeni);
  }
  if (ekle.length) {
    havuz.getRange(havuz.getLastRow()+1, 1, ekle.length, HAVUZ_BASLIK.length).setValues(ekle);
  }
  raporGuncelle_(ss);
  SpreadsheetApp.getUi().alert('✅ ' + ekle.length + ' yeni işletme HAVUZ\'a eklendi. (Kopyalar atlandı.)');
}

// ===================== 📤 DAĞITIMI UYGULA =====================
function dagitimiUygula() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dag = ss.getSheetByName('DAĞITIM');
  const havuz = ss.getSheetByName('HAVUZ');
  havuzBoyamaKur_(ss); // renklendirme kuralları yoksa kur (var olanı bozmaz)
  const pazar = pazarlamacilariOku_(ss);
  const pazarMap = {};
  pazar.forEach(p => pazarMap[p.ad] = p);

  // DAĞITIM tablosunu oku (satır 5'ten itibaren)
  const son = dag.getLastRow();
  if (son < 5) { SpreadsheetApp.getUi().alert('DAĞITIM tablosu boş.'); return; }
  const istekler = dag.getRange(5, 1, son-4, 4).getValues()
    .filter(r => r[0] && Number(r[1]) > 0)
    .map(r => ({ ad: (r[0]+'').trim(), adet: Number(r[1]), il: (r[2]+'').trim(), kat: (r[3]+'').trim() }));
  if (!istekler.length) { SpreadsheetApp.getUi().alert('Hiç "Adet" girilmemiş.'); return; }

  // HAVUZ'u belleğe al
  const hv = havuz.getDataRange().getValues(); // [0]=başlık
  const tz = Session.getScriptTimeZone();
  const bugun = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  let toplamAtanan = 0;
  const ozet = [];

  for (const istek of istekler) {
    const p = pazarMap[istek.ad];
    if (!p || !p.dosyaId) { ozet.push(istek.ad + ': dosya yok, atlandı'); continue; }

    // Uygun boşta satırları seç
    const secilen = [];
    for (let r = 1; r < hv.length && secilen.length < istek.adet; r++) {
      if (hv[r][H.DURUM-1] !== DURUM_BOSTA) continue;
      if (istek.il  && (hv[r][H.IL-1]+'').toLowerCase()      !== istek.il.toLowerCase())  continue;
      if (istek.kat && !((hv[r][H.KATEGORI-1]+'').toLowerCase().includes(istek.kat.toLowerCase()))) continue;
      secilen.push(r);
    }
    if (!secilen.length) { ozet.push(istek.ad + ': uygun boşta kişi yok'); continue; }

    // HAVUZ'da işaretle
    secilen.forEach(r => {
      havuz.getRange(r+1, H.DURUM).setValue(DURUM_ATANDI);
      havuz.getRange(r+1, H.ATANAN).setValue(istek.ad);
      havuz.getRange(r+1, H.ATAMA_TARIHI).setValue(bugun);
      hv[r][H.DURUM-1] = DURUM_ATANDI; // bellekte de güncelle ki başka isteğe gitmesin
    });

    // Pazarlamacı dosyasına ekle
    const hedef = SpreadsheetApp.openById(p.dosyaId).getSheetByName('İŞLERİM');
    const eklenecek = secilen.map(r => {
      const row = new Array(ISLERIM_BASLIK.length).fill('');
      row[P.ID-1]       = hv[r][H.ID-1];
      row[P.ISLETME-1]  = hv[r][H.ISLETME-1];
      row[P.TELEFON-1]  = hv[r][H.TELEFON-1];
      row[P.KATEGORI-1] = hv[r][H.KATEGORI-1];
      row[P.ADRES-1]    = hv[r][H.ADRES-1];
      row[P.IL-1]       = hv[r][H.IL-1];
      row[P.ILCE-1]     = hv[r][H.ILCE-1];
      return row;
    });
    const basR = islerimEklemeSatiri_(hedef); // gerçek son veri satırı + 1 (kutulardan etkilenmez)
    hedef.getRange(basR, 1, eklenecek.length, ISLERIM_BASLIK.length).setValues(eklenecek);
    // yeni satırlara da onay kutusu + dropdown garanti
    hedef.getRange(basR, P.ARANDI, eklenecek.length).insertCheckboxes();
    const dv = SpreadsheetApp.newDataValidation().requireValueInList(SONUC_SECENEKLERI, true).build();
    hedef.getRange(basR, P.SONUC, eklenecek.length).setDataValidation(dv);

    toplamAtanan += secilen.length;
    ozet.push(istek.ad + ': ' + secilen.length + ' kişi atandı');
  }

  raporGuncelle_(ss);
  SpreadsheetApp.getUi().alert('✅ Dağıtım tamam (' + toplamAtanan + ' kişi):\n\n' + ozet.join('\n'));
}

// ===================== 🔄 SONUÇLARI TOPLA + RAPOR =====================
function otomatikSenkron() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  sonuclariTopla_(ss);
  raporGuncelle_(ss);
}

function sonuclariTopla_(ss) {
  const havuz = ss.getSheetByName('HAVUZ');
  if (havuz.getLastRow() < 2) return;
  const pazar = pazarlamacilariOku_(ss);

  // HAVUZ ID -> satır numarası haritası
  const ids = havuz.getRange(2, H.ID, havuz.getLastRow()-1, 1).getValues();
  const idSatir = {};
  ids.forEach((v, i) => { if (v[0]) idSatir[v[0]] = i + 2; });

  for (const p of pazar) {
    if (!p.dosyaId) continue;
    let sh;
    try { sh = SpreadsheetApp.openById(p.dosyaId).getSheetByName('İŞLERİM'); }
    catch (e) { continue; }
    if (!sh || sh.getLastRow() < 2) continue;
    const veri = sh.getRange(2, 1, sh.getLastRow()-1, ISLERIM_BASLIK.length).getValues();
    for (const row of veri) {
      const id = row[P.ID-1];
      if (!id || !idSatir[id]) continue;
      const r = idSatir[id];
      const arandi = row[P.ARANDI-1] === true || row[P.ARANDI-1] === 'TRUE';
      const sonuc  = row[P.SONUC-1];
      havuz.getRange(r, H.ARANDI).setValue(arandi ? '✓' : '');
      havuz.getRange(r, H.SONUC).setValue(sonuc);
      havuz.getRange(r, H.NOT).setValue(row[P.NOT-1]);
      havuz.getRange(r, H.DONUS_TARIHI).setValue(row[P.DONUS_TARIHI-1]);
      // Durum: olumlu/olumsuz/ulaşılamadı = Tamamlandı, tekrar aranacak = Atandı kalsın
      if (sonuc && sonuc !== 'Tekrar Aranacak') havuz.getRange(r, H.DURUM).setValue(DURUM_TAMAM);
      else if (arandi) havuz.getRange(r, H.DURUM).setValue(DURUM_TAMAM);
    }
  }
}

function raporGuncelle_(ss) {
  const havuz = ss.getSheetByName('HAVUZ');
  const rapor = ss.getSheetByName('RAPOR');
  if (!rapor) return;
  const pazar = pazarlamacilariOku_(ss);
  const data = havuz.getLastRow() > 1
    ? havuz.getRange(2, 1, havuz.getLastRow()-1, HAVUZ_BASLIK.length).getValues() : [];

  // Pazarlamacı bazında say
  const say = {};
  pazar.forEach(p => say[p.ad] = {atanan:0, arandi:0, olumlu:0, olumsuz:0, ulasilamadi:0, tekrar:0, bekleyen:0});
  let bosta = 0;
  data.forEach(row => {
    const durum = row[H.DURUM-1];
    if (durum === DURUM_BOSTA) { bosta++; return; }
    const ad = row[H.ATANAN-1];
    if (!say[ad]) return;
    say[ad].atanan++;
    if (row[H.ARANDI-1] === '✓' || row[H.ARANDI-1] === true) say[ad].arandi++;
    const s = row[H.SONUC-1];
    if (s === 'Olumlu') say[ad].olumlu++;
    else if (s === 'Olumsuz') say[ad].olumsuz++;
    else if (s === 'Ulaşılamadı') say[ad].ulasilamadi++;
    else if (s === 'Tekrar Aranacak') say[ad].tekrar++;
    if (durum === DURUM_ATANDI && !(row[H.ARANDI-1])) say[ad].bekleyen++;
  });

  rapor.clear();
  rapor.getRange('A1').setValue('📊 RAPOR  (' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm') + ')')
    .setFontSize(14).setFontWeight('bold');
  const basliklar = ['Pazarlamacı','Atanan','Arandı','Olumlu','Olumsuz','Ulaşılamadı','Tekrar Aranacak','Bekleyen (aranmadı)'];
  rapor.getRange(3, 1, 1, basliklar.length).setValues([basliklar])
    .setFontWeight('bold').setBackground('#1a73e8').setFontColor('white');
  const satirlar = pazar.map(p => {
    const s = say[p.ad];
    return [p.ad, s.atanan, s.arandi, s.olumlu, s.olumsuz, s.ulasilamadi, s.tekrar, s.bekleyen];
  });
  if (satirlar.length) {
    rapor.getRange(4, 1, satirlar.length, basliklar.length).setValues(satirlar);
  }
  const sonR = 4 + satirlar.length + 1;
  rapor.getRange(sonR, 1).setValue('HAVUZDA BOŞTA KALAN:').setFontWeight('bold');
  rapor.getRange(sonR, 2).setValue(bosta);
  rapor.getRange(sonR+1, 1).setValue('TOPLAM İŞLETME:').setFontWeight('bold');
  rapor.getRange(sonR+1, 2).setValue(data.length);
  rapor.autoResizeColumns(1, basliklar.length);
}

// ===================== ZAMANLANMIŞ TETİK =====================
function triggerKur() {
  triggerKaldir();
  ScriptApp.newTrigger('otomatikSenkron').timeBased().everyMinutes(10).create();
  SpreadsheetApp.getUi().alert('✅ Her 10 dakikada bir sonuçlar otomatik toplanacak.');
}
function triggerKaldir() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'otomatikSenkron') ScriptApp.deleteTrigger(t);
  });
}

// ===================== İL / İLÇE ADRESTEN ÇIKARMA =====================
// İstanbul'un 39 ilçesi (gerçek yazımlarıyla). Adreste hangisi geçiyorsa
// (en SONDA geçen tercih edilir) gerçek ilçe odur. Scraper'ın arama bölgesi
// yanlış olabildiği için (hepsine "Adalar" gibi) ilçeyi gerçek adresten alırız.
const ISTANBUL_ILCE = ['Adalar','Arnavutköy','Ataşehir','Avcılar','Bağcılar',
  'Bahçelievler','Bakırköy','Başakşehir','Bayrampaşa','Beşiktaş','Beykoz',
  'Beylikdüzü','Beyoğlu','Büyükçekmece','Çatalca','Çekmeköy','Esenler',
  'Esenyurt','Eyüpsultan','Eyüp','Fatih','Gaziosmanpaşa','Güngören','Kadıköy',
  'Kağıthane','Kartal','Küçükçekmece','Maltepe','Pendik','Sancaktepe','Sarıyer',
  'Silivri','Sultanbeyli','Sultangazi','Şile','Şişli','Tuzla','Ümraniye',
  'Üsküdar','Zeytinburnu'];

// Türkçe-güvenli küçültme: 'İ'/'I' düz 'i' olsun (birleşik nokta sorunu çözülür)
function low_(s) {
  return (s + '').replace(/İ/g, 'i').replace(/I/g, 'i').trim().toLowerCase();
}

// İstanbul ilçe adını adres içinde (küçük harfli 'la') tarar; en SONDA geçeni
// seçer. Bulamazsa '' döner. NOT: yalnızca il İstanbul iken çağrılmalı —
// aksi halde 'Fatih Sultan Mehmet Cd.' gibi sokak adları ilçe sanılır.
function istanbulIlceTara_(la) {
  let enIyi = '', enIdx = -1;
  for (let k = 0; k < ISTANBUL_ILCE.length; k++) {
    const ilce = ISTANBUL_ILCE[k];
    const i = la.lastIndexOf(low_(ilce));
    if (i !== -1 && (i > enIdx || (i === enIdx && ilce.length > enIyi.length))) {
      enIyi = ilce; enIdx = i;
    }
  }
  return enIyi;
}

// Adresten [İl, İlçe] çıkarır. Google formatı adres genelde
// "... 34240 Esenler/İstanbul" ile biter → İL, son "/" sonrasıdır (EN GÜVENİLİR).
// İL İstanbul ise ilçeyi bilinen listeden alır (scraper'ın yanlış ilçesini de
// düzeltir); değilse "/" öncesi son parçadan (posta kodunu atarak) çıkarır.
function adrestenIlIlce_(adres) {
  adres = (adres || '').trim();
  if (!adres) return ['', ''];
  const pos = adres.lastIndexOf('/');
  if (pos !== -1) {
    const sag = adres.substring(pos + 1);
    let il = sag.split(',')[0].split('-')[0].trim();
    // İL İstanbul ise: ilçe yazımını bilinen listeden tara (yalnız burada!)
    if (low_(il) === low_('İstanbul')) {
      const scan = istanbulIlceTara_(low_(adres));
      if (scan) return ['İstanbul', scan];
      il = 'İstanbul';
    }
    // "/" öncesi son virgül parçası = İlçe (baştaki posta kodunu at)
    const sol = adres.substring(0, pos).trim().replace(/,+$/, '');
    const solParts = sol.split(',');
    let parca = solParts[solParts.length - 1].trim();
    const m = parca.match(/^\s*\d{4,5}\s+(.*)$/);
    let ilce = (m ? m[1] : parca).trim();
    if (ilce.length > 25 || /\d/.test(ilce)) ilce = '';
    if (il.length > 25 || /\d/.test(il)) il = '';
    if (il || ilce) return [il, ilce];
  }
  // "/" yoksa: İstanbul varsayımıyla ilçe taraması (yedek)
  const s2 = istanbulIlceTara_(low_(adres));
  if (s2) return ['İstanbul', s2];
  return ['', ''];
}

// Açılır pencere editörden çalıştırınca patlamasın diye güvenli mesaj:
// UI varsa popup gösterir, yoksa (editörden Run) loglara yazar.
function mesajGoster_(metin) {
  try { SpreadsheetApp.getUi().alert(metin); }
  catch (e) { Logger.log(metin); }
}

// HAVUZ'daki TÜM satırların İl/İlçe'sini gerçek adresten yeniden hesaplar.
// Atamalara/sonuçlara dokunmaz; sadece İl (H) ve İlçe (I) sütunlarını düzeltir.
function ilIlceyiAdrestenDuzelt() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // Sayfa adı tam "HAVUZ" değilse (boşluk/yazım) ilk uygun sayfayı bul
    let havuz = ss.getSheetByName('HAVUZ');
    if (!havuz) {
      havuz = ss.getSheets().filter(function (s) {
        return (s.getName() + '').trim().toUpperCase() === 'HAVUZ';
      })[0];
    }
    if (!havuz) { mesajGoster_('HAVUZ sayfası bulunamadı. Sekme adının "HAVUZ" olduğundan emin ol.'); return; }
    if (havuz.getLastRow() < 2) { mesajGoster_('HAVUZ boş (veri satırı yok).'); return; }

    const n = havuz.getLastRow() - 1;
    const adresler = havuz.getRange(2, H.ADRES, n, 1).getValues();
    const ilCol   = havuz.getRange(2, H.IL,   n, 1).getValues();
    const ilceCol = havuz.getRange(2, H.ILCE, n, 1).getValues();
    let degisen = 0;
    for (let i = 0; i < n; i++) {
      const r = adrestenIlIlce_(adresler[i][0]);
      const il = r[0], ilce = r[1];
      if (ilce) {
        if ((ilceCol[i][0] + '') !== ilce) { ilceCol[i][0] = ilce; degisen++; }
        if (il && (ilCol[i][0] + '') !== il) ilCol[i][0] = il;
      }
    }
    havuz.getRange(2, H.IL,   n, 1).setValues(ilCol);
    havuz.getRange(2, H.ILCE, n, 1).setValues(ilceCol);
    mesajGoster_('✅ ' + degisen + ' satırda İlçe adrese göre düzeltildi. (Toplam ' + n + ' satır tarandı.)');
  } catch (e) {
    // Gerçek hatayı ekrana yaz ki sebebini görebilelim
    mesajGoster_('⚠️ HATA: ' + (e && e.message ? e.message : e));
    throw e; // editör loglarında da görünsün
  }
}

// ===================== YARDIMCILAR =====================
function pazarlamacilariOku_(ss) {
  const sh = ss.getSheetByName('AYARLAR');
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(2, 1, sh.getLastRow()-1, 4).getValues();
  const out = [];
  v.forEach((r, i) => {
    const ad = (r[0]+'').trim();
    if (!ad || ad.toLowerCase().startsWith('↑')) return;
    out.push({ ad: ad, email: (r[1]+'').trim(), url: (r[2]+'').trim(), dosyaId: (r[3]+'').trim(), satir: i+2 });
  });
  return out;
}

function havuzSonId_(havuz) {
  if (havuz.getLastRow() < 2) return 0;
  const ids = havuz.getRange(2, H.ID, havuz.getLastRow()-1, 1).getValues();
  let max = 0;
  ids.forEach(r => {
    const m = (r[0]+'').match(/(\d+)/);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return max;
}

function telNormalize_(t) {
  return (t + '').replace(/\D/g, ''); // sadece rakamlar
}

// Sadece direkt ulaşılabilen cep numarası mı? (05XX...)
// 0850 / 0212 / 0216 / 444 gibi servis ve sabit hatları eler.
function cepMi_(t) {
  let r = telNormalize_(t);
  if (!r) return false;
  if (r.length === 12 && r.indexOf('90') === 0) r = r.slice(2); // +90 ülke kodu
  else if (r.charAt(0) === '0') r = r.slice(1);                 // baştaki 0
  return r.length === 10 && r.charAt(0) === '5';
}

// HAVUZ'daki cep olmayan (0212/0850/444/numarasız) satırları siler.
// Cep numaralı satırlar — atamaları/durumları dahil — olduğu gibi kalır.
function cepOlmayanlariSil() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const havuz = ss.getSheetByName('HAVUZ');
  if (!havuz || havuz.getLastRow() < 2) { ui.alert('HAVUZ boş.'); return; }

  const son = havuz.getLastRow();
  const enSon = havuz.getLastColumn();
  // Tüm veriyi tek seferde belleğe al (satır satır silmek 6 dk sınırını aşar)
  const tum = havuz.getRange(2, 1, son - 1, enSon).getValues();
  const tutulan = tum.filter(r => cepMi_(r[H.TELEFON - 1]));
  const silinecekSayi = tum.length - tutulan.length;

  if (!silinecekSayi) {
    ui.alert('✅ HAVUZ zaten temiz — cep olmayan numara yok.');
    return;
  }

  const cevap = ui.alert(
    'Cep olmayanları sil',
    silinecekSayi + ' satır cep numarası değil (0212/0850/444 vb.).\n\n' +
    'Bunlar HAVUZ\'dan silinsin mi? (Cep numaralı ' +
    tutulan.length + ' kayıt korunur.)',
    ui.ButtonSet.YES_NO);
  if (cevap !== ui.Button.YES) { ui.alert('İptal edildi, hiçbir şey silinmedi.'); return; }

  // Eski veriyi (başlık hariç) tek seferde temizle, tutulanları tek seferde yaz
  havuz.getRange(2, 1, son - 1, enSon).clearContent();
  if (tutulan.length) {
    havuz.getRange(2, 1, tutulan.length, enSon).setValues(tutulan);
  }
  raporGuncelle_(ss);
  ui.alert('✅ ' + silinecekSayi + ' cep olmayan satır silindi. ' +
           tutulan.length + ' cep kaydı korundu.\n\n' +
           'Not: Bu satırlar daha önce pazarlamacılara dağıtıldıysa, onların ' +
           '"İşlerim" dosyalarından elle silmen gerekir (HAVUZ ile o dosyalar ayrıdır).');
}

// İŞLERİM'de veri eklenecek satır = İşletme kolonundaki son dolu satır + 1
// (Boş onay kutuları "son satır"ı şişirdiği için getLastRow'a güvenmiyoruz.)
function islerimEklemeSatiri_(sh) {
  const son = Math.max(sh.getLastRow(), 1);
  const vals = sh.getRange(1, P.ISLETME, son, 1).getValues();
  for (let i = vals.length - 1; i >= 1; i--) { // 0 = başlık
    if (vals[i][0] !== '' && vals[i][0] !== null) return i + 2;
  }
  return 2;
}

// Bozulan/eski pazarlamacı dosyalarını onarır: başlık altındaki her şeyi
// (kayıp veri + fazladan onay kutuları + açılır listeler) temizler.
function pazarlamaciSayfalariniTemizle() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const yanit = ui.alert('Onarım',
    'Tüm pazarlamacı dosyalarındaki İŞLERİM sayfası başlık hariç TEMİZLENECEK '
    + '(yanlış yere yazılmış test verisi ve fazla kutular silinir). Devam?',
    ui.ButtonSet.YES_NO);
  if (yanit !== ui.Button.YES) return;
  let n = 0;
  pazarlamacilariOku_(ss).forEach(p => {
    if (!p.dosyaId) return;
    let sh;
    try { sh = SpreadsheetApp.openById(p.dosyaId).getSheetByName('İŞLERİM'); } catch (e) { return; }
    if (!sh) return;
    const satir = sh.getMaxRows() - 1;
    if (satir > 0) {
      const rng = sh.getRange(2, 1, satir, sh.getMaxColumns());
      rng.removeCheckboxes();
      rng.clearDataValidations();
      rng.clearContent();
    }
    n++;
  });
  ui.alert('✅ ' + n + ' dosya temizlendi. Şimdi HAVUZ atamalarını sıfırlayıp tekrar dağıtabilirsin.');
}

// HAVUZ'daki tüm atamaları sıfırlar (test/yeniden dağıtım için):
// Durum -> Boşta, Atanan/tarih/sonuç kolonları boşalır. Veriler silinmez.
function havuzAtamalariniSifirla() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const yanit = ui.alert('Sıfırla',
    'HAVUZ\'daki TÜM kişiler "Boşta"ya döner; atama ve sonuç bilgileri silinir. '
    + '(İşletme verileri korunur.) Devam?', ui.ButtonSet.YES_NO);
  if (yanit !== ui.Button.YES) return;
  const havuz = ss.getSheetByName('HAVUZ');
  const n = havuz.getLastRow() - 1;
  if (n > 0) {
    havuz.getRange(2, H.DURUM, n, 1).setValue(DURUM_BOSTA);
    havuz.getRange(2, H.ATANAN, n, H.DONUS_TARIHI - H.ATANAN + 1).clearContent();
  }
  raporGuncelle_(ss);
  ui.alert('✅ HAVUZ sıfırlandı. ' + (n > 0 ? n : 0) + ' kişi tekrar "Boşta".');
}

function klasorBulVeyaOlustur_(ad) {
  const it = DriveApp.getFoldersByName(ad);
  return it.hasNext() ? it.next() : DriveApp.createFolder(ad);
}
