# 📊 Excel Fiş / Fatura Takip ve KDV Otomasyonu (VBA)

Bu proje, Excel üzerinde aylık fiş, fatura ve masraf girişlerini hızlandırmak, veri giriş hatalarını en aza indirmek ve tablo görünümünü dinamik olarak yönetmek amacıyla geliştirilmiş bir **Excel VBA (Makro)** otomasyonudur.

## ✨ Özellikler

* **📅 Akıllı Tarih Tamamlama:** `TARİH` sütununa yalnızca gün sayısını (örn. `15`) girdiğinizde, Excel dosya adındaki ay ve yıl bilgisini (örn. `KASIM 2026.xlsm`) otomatik algılar ve tarihi `15112026` formatında tamamlar. Dosya adında tarih yoksa güncel sistem ay ve yılını kullanır.
* **🏢 Türkçe Karakter Destekli Firma Otomatik Tamamlama:** `İŞLETME` sütununa en az 2 harf yazdığınızda, tanımlı firma havuzunda veya daha önce girdiğiniz satırlarda eşleşme arar ve Türkçe karakter kurallarına (`İ, I, Ğ, Ü, Ş, Ö, Ç`) tam uyumlu büyük harf dönüşümüyle firmayı otomatik tamamlar.
* **➕ Otomatik Satır Ekleme ve Biçimlendirme:** Tablonun en alt satırındaki KDV sütunlarından (`1 KDV`, `10 KDV`, `20 KDV`) herhangi birine veri girildiğinde:
  * Altına otomatik olarak yeni bir satır ekler.
  * Kenarlık stillerini (üst satırı kesikli çizgi, yeni satırı düz çizgi yapacak şekilde) ve `VERGİSİZ` sütunundaki formülleri yeni satıra kopyalar.
  * İmleci otomatik olarak yeni satırın `TARİH` hücresine taşır.
* **🧮 Dinamik Toplam Güncelleme:** Tabloya her veri girişinde veya yeni satır eklendiğinde `TOPLAM` satırındaki `=SUM(...)` formüllerini güncel aralığa göre otomatik yeniler.
* **🎯 Aktif Satır Vurgulama (Focus Mode):** Çalışma alanı içinde seçili olan satırı açık mavi (`RGB(221, 235, 247)`) renkle vurgulayarak veri takibini kolaylaştırır. Dosya kapanırken veya sayfa değiştirilirken vurguları temizler.
* **🖥️ Odaklanmış Ekran Görünümü:** Çalışma kitabı açıldığında veya sayfa değiştirildiğinde tablo dışındaki gereksiz satır ve sütunları gizler, kılavuz çizgilerini kapatarak sade bir arayüz sunar.
* **📖 Kılavuz Sekmesi Koruması:** Adında `KILAVUZ`, `KLAVUZ` veya `KULLANIM` geçen sekmeleri tespit eder ve bu sayfalarda tablo gizleme/vurgulama makrolarını devre dışı bırakır.

---

## 📋 Tablo Yapısı Gereksinimleri

Makronun sorunsuz çalışabilmesi için çalışma sayfanızda aşağıdaki sütun başlıklarının bulunması gerekir (başlıkların bulunduğu satır ve sütun konumları dinamik olarak algılanır):

| Başlık Adı | Açıklama |
| :--- | :--- |
| `TARİH` | Tablonun başlangıç sütunu. Veriler başlık satırının **2 satır altından** başlar. |
| `İŞLETME` | Firma / işletme adlarının girildiği sütun. |
| `TOPLAM TUTAR` | Fiş/fatura genel toplam sütunu. |
| `1 KDV` / `10 KDV` / `20 KDV` | KDV tutarlarının girildiği sütunlar (yeni satır tetikleyicisi). |
| `VERGİSİZ` | Tablonun bitiş sütunu (KDV hariç matrah formülünün bulunduğu sütun). |
| `TOPLAM` | Verilerin bittiği yerin **2 satır altında** yer alan genel toplam satırı etiketi. |

---

## 🚀 Kurulum

1. Excel dosyanızı açın ve **`Alt + F11`** tuşlarına basarak **VBA Düzenleyicisi'ni (VBE)** açın.
2. Sol taraftaki **Project Explorer** penceresinden kendi çalışma kitabınızın altındaki **`ThisWorkbook`** (veya Türkçe Excel'de `BuÇalışmaKitabı`) öğesine çift tıklayın.
3. Bu repodaki `ThisWorkbook.cls` dosyasının içeriğini (en üstteki `VERSION` ve `Attribute` satırları hariç `Option Explicit` satırından itibaren) kopyalayıp açılan pencereye yapıştırın.
4. Dosyanızı **Makro İçerebilen Excel Çalışma Kitabı (`.xlsm`)** formatında kaydedin.
5. Otomatik tarih tamamlama özelliğinin tam verimli çalışması için dosyanıza `AY YIL.xlsm` (Örn: `ARALIK 2026.xlsm`) şeklinde isim verin.

---

## 🛠️ Özelleştirme

### Firma Listesini Güncelleme
Kod içerisindeki `FirmaTamamla` fonksiyonunda yer alan `firmaMetni` değişkenine `|` (dikey çizgi) ile ayırarak yeni firma isimleri ekleyebilir veya mevcutları düzenleyebilirsiniz:

```vb
firmaMetni = "FİRMA A|FİRMA B|FİRMA C"
```

---

## 📄 Lisans

Bu proje açık kaynaklıdır ve kişisel/ticari projelerde serbestçe kullanılabilir ve geliştirilebilir.
