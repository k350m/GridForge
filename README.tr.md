<div align="center">

<img src="logo.png" width="130" alt="GridForge Logo" />

# ⚡ GridForge

**Büyük Excel Dosyaları İçin Hızlı Birleştirme, Görsel Filtreleme ve `.XLSB` Dönüştürme Aracı**

🌐 [English](README.md) | [Русский](README.ru.md) | **Türkçe**

[![Build Status](https://shields.io)](../../actions)
[![Latest Release](https://shields.io)](../../releases/latest)
[![.NET 8.0](https://shields.io)](https://microsoft.com)
[![License: MIT](https://shields.io)](LICENSE)

*Excel'in 1.048.576 satır sınırına takılmayın. Sütun isimlerini otomatik görün, Excel'deki gibi kutucukları işaretleyerek filtre yapın, gereksiz sütunları çıkarın ve milyonlarca satırı saniyeler içinde hafif `.xlsb` dosyasında birleştirin — kurulum ve yönetici izni gerekmez.*

[📥 Programı İndir (Windows x64)](../../releases/latest) • [📖 Adım Adım Kullanım Rehberi](#-adım-adım-kullanım-rehberi)

</div>

---

## 📋 Program Ne İşe Yarar?

**GridForge**, çok büyük ve çok sayfalı Excel tablolarıyla (`.xlsb`, `.xlsx`, `.xlsm`) çalışan mühendisler, proje kontrol uzmanları ve veri analistleri için hazırlanmış ücretsiz ve kurulumsuz bir Windows programıdır.

Büyük dosyalarda donan veya hata veren standart Excel işlemleri ve PowerQuery yerine, dosyaları seçtiğiniz anda tabloyu otomatik tarar: **hangi sütunların kalacağını kutucuklarla seçebilir**, **istediğiniz sütundaki verileri liste içinden işaretleyerek dahil edebilir veya çıkarabilir** ve **milyonlarca satırı otomatik sayfa bölme özelliğiyle tek bir `.xlsb` dosyasında** birleştirebilirsiniz.

<div align="center">
  <img src="screenshots/main_en.png" alt="GridForge Arayüzü" width="780" />
</div>

---

## 📖 Adım Adım Kullanım Rehberi

Programı indirip birleştirilmiş Excel dosyanızı almak için aşağıdaki 7 adımı takip edin. Bilgisayara kurulum yapmanıza veya yönetici iznine ihtiyacınız yoktur.

### Adım 1: Programı İndirin ve Çalıştırın
1. Bu GitHub sayfasının sağ tarafındaki **[Releases](../../releases/latest)** bölümüne tıklayın (veya yukarıdaki **[Programı İndir](../../releases/latest)** bağlantısına basın).
2. **`GridForge-Windows-x64.zip`** dosyasına tıklayarak arşivi bilgisayarınıza indirin.
3. İndirdiğiniz ZIP dosyasına sağ tıklayın ve **Tümünü Ayıkla...** seçeneğiyle Masaüstüne veya istediğiniz bir klasöre çıkartın.
4. Klasörü açın ve **`GridForge.exe`** dosyasına (yeşil ışınlı koyu renkli simge) çift tıklayın.
5. *(İsteğe bağlı)* Program arayüzünü İngilizce ve Rusça arasında değiştirmek için sağ üst köşedeki **`EN / RU`** butonunu kullanabilirsiniz.

---

### Adım 2: Excel Dosyalarını Seçin
Pencerenin en üstündeki **1. Source Workbooks** bölümünde şu yöntemlerden birini kullanın:
* **Yöntem A (Sürükle ve Bırak):** Klasördeki Excel dosyalarını (`.xlsb`, `.xlsx`, `.xlsm`) seçin ve fareyle doğrudan GridForge penceresinin içine sürükleyip bırakın.
* **Yöntem B (Dosya Seç):** Koyu mavi **`Select Files...`** butonuna basın, `Ctrl` tuşuna basılı tutarak birden fazla dosya seçin ve **Aç** butonuna tıklayın.
* **Yöntem C (Klasör Seç):** **`Select Folder...`** butonuna basarak bir klasördeki tüm Excel dosyalarını tek seferde yükleyin.

> **Sonra ne olur?** Program ilk dosyayı otomatik okur, içindeki sayfa isimlerini ve tüm sütun başlıklarını ekrana getirir.

---

### Adım 3: Sayfa ve Satır Bölme Ayarlarını Kontrol Edin
**2. Sheet & Split Settings** bölümünde:
1. **Sayfa Adı (`Sheet (blank=all)`):** Açılır listeden birleştirmek istediğiniz sayfanın adını seçin (örneğin `SteelStructureDATA`). Dosyalardaki tüm sayfaları birleştirmek istiyorsanız bu kutuyu boş bırakın.
2. **Başlık Satırı (`Header Row`):** Tablo başlıklarının bulunduğu satır numarasını yazın (varsayılan **`4`**). Bu satır ve üstündeki satırlar her yeni sayfada sabit başlık olarak korunur.
3. **Sayfa Başına Maksimum Satır (`Max Rows/Sheet`):** Varsayılan **`900,000`** değerinde bırakın. Excel tek sayfada 1.048.576 satırdan fazlasını açamadığı için GridForge her 900.000 satırda otomatik olarak yeni bir sekme (`SayfaAdi_1`, `SayfaAdi_2` vb.) oluşturur.
4. **`+ Source File` kutucuğu:** Her satırın en sağına, o verinin hangi dosyadan geldiğini gösteren ek bir sütun eklemek isterseniz bu kutuyu işaretleyin.

---

### Adım 4: Hangi Sütunların Kalacağını Seçin (Sol Panel)
Sol taraftaki **3A. Columns to Keep** kutusuna bakın:
* Dosyanızdaki tüm sütunları gerçek isimleriyle göreceksiniz (örneğin `[A] TITUL`, `[L] COMPONENT TAG`, `[V] DESCRIPTION`).
* Başlangıçta **tüm sütunlar işaretlidir**.
* Sonuç dosyasında istemediğiniz sütunların **işaretini kaldırın** (gereksiz sütunları çıkarmak dosyanın boyutunu ciddi oranda küçültür ve işlemi hızlandırır).
* Sadece birkaç sütun seçmek isterseniz alttaki **`Unselect All`** butonuna basıp listeyi temizleyin ve sadece istediklerinizi işaretleyin.

---

### Adım 5: Verileri Filtreleyin (Sağ Panel)
Sağ taraftaki **3B. Column Filter Rules** bölümüne bakın. İstenmeyen satırları (örneğin rötuş boya işlerini) silmek veya sadece belirli kalemleri almak için:

#### Kolay Yöntem (Excel Gibi Kutucuk İşaretleme):
1. Geniş mavi **`🔍 Scan Column & Pick Values to Include / Exclude...`** butonuna tıklayın.
2. Açılan küçük pencerede filtrelemek istediğiniz sütunu seçin ve **`Scan Column Values`** butonuna basın.
3. 1–2 saniye bekleyin; program tüm dosyaları tarayacak ve o sütundaki benzersiz değerleri satır sayılarıyla birlikte listeleyecektir.
4. Üstteki arama kutusunu kullanarak istediğiniz değeri hızlıca bulun ve yanındaki kutucukları işaretleyin.
5. Alttaki iki butondan birine basın:
   * Kırmızı **`EXCLUDE Checked`** — işaretlediğiniz değerleri içeren tüm satırları siler.
   * Yeşil **`INCLUDE Only Checked`** — *sadece* işaretlediğiniz değerleri içeren satırları bırakır, geri kalan her şeyi siler.
6. Kurallar tabloya otomatik eklenecektir. Başka sütunlar için de aynı işlemi tekrarlayabilirsiniz.

#### Manuel Yöntem (Metin Kuralı Yazma):
* Alttaki **`+ Add Rule`** butonuna basın, **Column** (Sütun) seçin, **Operator** (Kural: `ExcludeContains` — metni içerenleri çıkar, `IncludeStartsWith` — metinle başlayanları al, `NotEmpty` — boş olmayanlar, `IsEmpty` — boş olanlar) belirleyin ve metni yazın.
* Bir kuralı silmek için üzerine tıklayıp **`- Remove`** butonuna basın (tüm kuralları silmek için **`Clear`**).

---

### Adım 6: Ayarlarınızı Kaydedin (İsteğe Bağlı)
* Aynı sütun seçimlerini ve filtreleri sürekli kullanıyorsanız **`Save Preset`** butonuna basıp ayarları bilgisayarınıza `.json` dosyası olarak kaydedin.
* Programı bir sonraki açışınızda **`Load Preset`** butonuna basarak tüm ayarlarınızı 1 saniyede geri yükleyebilirsiniz.

---

### Adım 7: İşlemi Başlatın ve Dosyanızı Alın
1. Sol alt köşeden çıktı formatını seçin:
   * **`.XLSB (Binary / Fast)`** *(Önerilen)* — çok daha küçük boyutlu ve hızlı açılan Excel dosyası oluşturur.
   * **`.XLSX (Standard)`** — standart Excel dosyası oluşturur.
2. İşlem bittiğinde dosyanın Excel'de otomatik açılması için **`Open output workbook after completion`** kutucuğunu işaretli bırakın.
3. Büyük yeşil **`MERGE & EXPORT WORKBOOK`** butonuna basın.
4. İlerleme çubuğunu ve anlık `rows/sec` (saniyedeki satır) hızını takip edin. İşlem bittiğinde yeni dosyanız (`GridForge_Export_YYYY-AA-GG_SS-DD.xlsb`) **kaynak dosyalarınızla aynı klasöre** kaydedilecektir.

---

## 📄 Lisans

**MIT Lisansı** altında dağıtılmaktadır. Detaylar için [`LICENSE`](LICENSE) dosyasına bakın.
