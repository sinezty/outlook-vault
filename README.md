<div align="center">

# Outlook Vault

**Outlook Classic için çevrimdışı ek arşivleme ve belge içi arama aracı**

🇹🇷 **Türkçe** · [🇬🇧 English](README.en.md)

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-0078D6?style=flat-square&logo=windows)](https://www.microsoft.com/windows)
[![Outlook](https://img.shields.io/badge/Outlook-Classic%20(MAPI%2FCOM)-0072C6?style=flat-square&logo=microsoftoutlook)](https://www.microsoft.com)
[![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?style=flat-square&logo=python&logoColor=white)](https://www.python.org)
[![Search](https://img.shields.io/badge/FTS5-SQLite-0F80CC?style=flat-square&logo=sqlite&logoColor=white)](https://www.sqlite.org/fts5.html)
[![Version](https://img.shields.io/badge/v2.3.0-2563EB?style=flat-square)](#)
[![License](https://img.shields.io/badge/Lisans-MIT-16A34A?style=flat-square)](LICENSE)

</div>

---

## Ne İşe Yarar?

Outlook'ta eski bir eki aramak çoğu zaman yavaş çalışır, alakasız onlarca mail getirir ve aranan dosya bulunamaz.

Outlook Vault, ilk çalıştırmada tüm posta kutunuzdaki ekleri yerel diske klasörleyerek indirir ve aynı dosyaları MD5 ile tekilleştirir. Sonrasında arka planda her gün yalnızca yeni gelen mailleri tarayıp arşivi günceller. İnternet veya Outlook açık olmadan tüm dosyaları ad, gönderen, alıcı, konu, not veya belge içi metne göre arayabilirsiniz.

Veriler dışarıya gönderilmez; her şey bilgisayarınızdaki yerel klasörde ve SQLite veritabanında tutulur.

---

## Ekran Görüntüleri

![Outlook Vault Ana Ekran](docs/screenshot-main.png)

![Arama ve Sağ Tık Menüsü](docs/screenshot-context.png)

---

## Özellikler

- İlk çalıştırmada tüm posta kutusunu indirir, sonraki çalışmalarda yalnızca yeni mailleri işler.
- Aynı ek birden fazla mailde geçiyorsa diskte tek kopya saklar, tüm mail kayıtlarını katalogda tutar.
- `.pdf`, `.docx`, `.doc`, `.xlsx`, `.xlsm`, `.xls`, `.pptx`, `.vsdx` ve `.csv` belgelerinin içeriğini SQLite FTS5 ile indeksler; arama sonuçlarında eşleşen bölümü gösterir.
- Türkçe karakter duyarsız ve çoklu sütun araması yapar (ör. `HLD Faruk` araması bir kelimeyi dosya adından, diğerini gönderenden bulur).
- Sistem tepsisinde çalışan web arayüzü (`OutlookVaultUI.exe`) ile Türkçe/İngilizce dil geçişi, sütun gizleme/sıralama/genişletme, aynı maildeki diğer ekleri görme, `#etiket` notları, toplu ZIP indirme ve `Farklı Kaydet` işlemleri sunar.
- Seçili ekin geldiği orijinal maili tek tıkla Outlook Classic'te açar.
- `--setup` kurulum sihirbazı ile indirilecek dosya türleri (Office/PDF, CAD, görsel, arşiv, özel uzantılar veya tümü), klasör yapısı ve hariç tutulacak klasörler seçilebilir.
- Her senkronizasyon öncesi veritabanını `.db.gz` olarak yedekler; diskten silinen dosyaları tespit edip Outlook'tan geri indirebilir.

---

## Kurulum ve Kullanım

### 1. Yapılandırma

```powershell
.\OutlookVaultSync.exe --setup
```

Sihirbaz çıktı klasörünü, klasörleme düzenini, indirilecek uzantıları, hariç tutulacak Outlook klasörlerini ve günlük zamanlayıcıyı sorarak `config.json` dosyasını oluşturur.

### 2. İlk İndirme ve Belge İçi İndeksleme

```powershell
.\OutlookVaultSync.exe
.\OutlookVaultSync.exe index
```

### 3. Arayüzü Açma

`OutlookVaultUI.exe` dosyasını çalıştırın. Sistem tepsisine yerleşir ve tarayıcıda arşivi açar. Sağ üstteki **Başlangıçta Aç** kutucuğu ile Windows açılışında otomatik başlatılabilir, tarayıcıdan PWA olarak kurulabilir.

---

## Komutlar (`OutlookVaultSync.exe`)

| Komut | Açıklama |
| --- | --- |
| `OutlookVaultSync.exe` | Yeni mailleri indirir, DB yedeği alır, FTS5 ve arayüzü günceller |
| `OutlookVaultSync.exe --setup` | Kurulum sihirbazını açar (`config.json` oluşturur) |
| `OutlookVaultSync.exe status` | DB ve disk tutarlılığını, eksik dosyaları ve dağılımı gösterir |
| `OutlookVaultSync.exe index` | Belge içi metinleri FTS5 ile indeksler (`--rebuild` ile sıfırdan) |
| `OutlookVaultSync.exe repair --sync` | Diskte eksik dosyaların kayıtlarını sıfırlayıp Outlook'tan geri indirir |
| `OutlookVaultSync.exe verify` | Diskteki tüm dosyalar için MD5 bütünlük kontrolü yapar |
| `OutlookVaultSync.exe backup` | Veritabanının sıkıştırılmış `.db.gz` yedeğini alır |
| `OutlookVaultSync.exe restore --list` | DB yedeklerini listeler (`--file <dosya>` ile geri yükler) |
| `OutlookVaultSync.exe ui` | `index.html` ve `archive_data.js` dosyalarını yeniden üretir |
| `OutlookVaultSync.exe folders` | Outlook klasör listesini ve dahil/hariç durumunu gösterir |

---

## Günlük Otomatik Güncelleme

- Kurmak için: `install_scheduler.bat` (varsayılan her gün `13:00`, bilgisayar kapalıysa açıldığında çalışır)
- Kaldırmak için: `remove_scheduler.bat`
- Log dosyası: `logs/last_run.log`

---

## Kaynak Koddan Derleme

Gereksinimler: Windows 10/11, Python 3.11+ ve kurulu Outlook Classic.

```powershell
pip install -r requirements.txt
.\dev\build_all.bat
```

---

## Lisans

[MIT](LICENSE) — Copyright © 2027 Barış Yiğit
