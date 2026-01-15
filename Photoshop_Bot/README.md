# Photoshop Batch Product Recolor Automation (Python)

Bu proje, Python ve Photoshop COM arayüzünü kullanarak ürün görsellerini toplu olarak renklendirmek için geliştirilmiş bir otomasyon botudur. Özellikle e-ticaret siteleri için tek bir ürün fotoğrafından (örneğin ham bir model fotoğrafı) Excel tablosundaki verilere dayanarak sınırsız sayıda renk varyasyonu oluşturur.

## 🚀 Özellikler

* **Excel Entegrasyonu:** Renk adları, Hue (Ton), Saturation (Doygunluk) ve Lightness (Açıklık) değerlerini Excel'den okur.
* **Otomatik Maskeleme:** Script, Photoshop içinde aktif katmandaki şeffaf olmayan pikselleri otomatik seçer ve renklendirmeyi sadece ürüne uygular.
* **Çoklu Çıktı:** Her varyasyon için hem `.png` (web için şeffaf) hem de `.psd` (düzenlenebilir katmanlı) formatında çıktı alır.
* **Batch İşlem:** Klasördeki tüm `.psd` dosyalarını tarar ve her biri için Excel'deki tüm renkleri uygular.

## 🛠️ Gereksinimler

* Windows İşletim Sistemi (Photoshop COM arayüzü için gereklidir)
* Adobe Photoshop (Yüklü ve lisanslı)
* Python 3.x

### Gerekli Kütüphaneler

```bash
pip install pywin32 pandas openpyxl
⚙️ Kurulum ve Kullanım
Projeyi bilgisayarınıza indirin.

ps_batch_from_excel_filename_fix.py dosyasını açın ve KULLANICI AYARLARI bölümünü kendi dosya yollarınıza göre düzenleyin:

Python

FOLDER      = r"C:\path\to\your\psd_folder"       # Ham PSD dosyalarının olduğu klasör
EXCEL_PATH  = r"C:\path\to\your\colors.xlsx"      # Renk kodlarının olduğu Excel
OUTPUT_DIR  = r"C:\path\to\output_folder"         # Çıktıların kaydedileceği yer
Excel Formatı: Excel dosyanızda aşağıdaki sütun başlıklarının (veya benzerlerinin) olduğundan emin olun:

Renk Adı (Color Name)

Ton (Hue)

Doygunluk (Saturation)

Açıklık (Lightness)

Scripti çalıştırın:

Bash

python ps_batch_from_excel_filename_fix.py
📝 Nasıl Çalışır?
Script, Excel dosyasındaki renk verilerini okur.

Belirtilen klasördeki PSD dosyalarını sırayla açar.

Photoshop içine gömülü JavaScript (JSX) kodunu enjekte eder.

Bu JS kodu:

Arka planı katmana çevirir.

Ürünü seçer.

Hue/Saturation ayar katmanı ekler ve Colorize seçeneğini aktif eder.

Excel'den gelen H/S/L değerlerini uygular.

Sonuçları belirtilen klasöre ModelAdı RenkAdı.png formatında kaydeder.

⚠️ Notlar
Script çalışırken Photoshop açılacak ve işlemler ekranda hızlıca gerçekleşecektir. İşlem bitene kadar Photoshop'a müdahale etmeyin.

Bu script win32com kütüphanesini kullandığı için sadece Windows ortamında çalışır.