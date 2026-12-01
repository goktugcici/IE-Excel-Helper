# 📊 IE-Excel Pro — Endüstri Mühendisliği Excel Formül Asistanı

[![Version](https://img.shields.io/badge/version-3.6.0-blue.svg)](package.json)
[![Electron](https://img.shields.io/badge/Electron-28.2.0-47848F.svg?logo=electron&logoColor=white)](https://electronjs.org/)
[![Platform](https://img.shields.io/badge/platform-Windows-0078D6.svg?logo=windows&logoColor=white)](https://microsoft.com)

**IE-Excel Pro**, endüstri mühendisleri, üretim yöneticileri, kalite uzmanları ve analistler için özel olarak geliştirilmiş modern, yapay zeka destekli ve formül motorlu bir **Masaüstü Excel Asistanı**dır.

Excel'de formül yazma zahmetini ortadan kaldırır; 23'ten fazla analitik modül, gerçek zamanlı Canvas grafikleri, çift yönlü TR/EN formül çeviri motoru ve dinamik `.xlsx` rapor üretimi sunar.

## 📸 Uygulama Tanıtımı & Canlı Arayüz

![IE-Excel Pro Demo](docs/screenshots/ie_excel_demo.gif)

| OEE & IE Hesaplayıcıları | Değer Akışı Haritalama (VSM) | Monte Carlo Risk Simülasyonu (10k İterasyon) |
| :---: | :---: | :---: |
| ![IE Calcs](docs/screenshots/ie_calcs.png) | ![VSM](docs/screenshots/ie_vsm.png) | ![Monte Carlo](docs/screenshots/ie_montecarlo.png) |

---

---

## 🚀 Öne Çıkan Özellikler ve Modüller

### ⚙️ 1. Temel Endüstri Mühendisliği Hesaplayıcıları
* **OEE & 6 Büyük Kayıp Analizi:** Ekipman arızaları, ayar/hazırlık, hız kayıpları ve fireleri analiz eden yığılmış Canvas şeması ve OEE/Kullanılabilirlik/Performans/Kalite hesabı.
* **EOQ (Ekonomik Sipariş Miktarı):** Optimum parti büyüklüğü ($Q^*$) ve duyarlılık maliyet eğrileri grafiği.
* **Talep Tahminleme:** Basit Hareketli Ortalama (SMA), Üssel Düzeltme (ES) ve Doğrusal Regresyon projeksiyonları.
* **PERT / CPM Kritik Yol Analizi:** 3 zaman tahminli (o, m, p) proje varyansı ve dinamik Gantt şeması.
* **Kuyruk Teorisi ($M/M/c$):** Çoklu sunuculu servis yoğunluğu, kuyrukta bekleme süresi ve görsel doluluk simülatörü.
* **Zaman Etüdü:** Gözlem süreleri, tempo takdiri, tolerans payları ve $N'$ asgari örnek büyüklüğü analizi.
* **İş Sıralama & Çizelgeleme:** SPT, LPT, EDD ve çift makineli **Johnson Algoritması** optimizasyonu.

### 📉 2. Kalite ve İstatistiksel Süreç Kontrolü
* **Pareto / ABC Analizi (80/20):** Çift eksenli kümülatif bar/çizgi grafiği ve dinamik ABC sınıflandırması.
* **SPC Kontrol Grafikleri:** X-bar R, P (Kusurlu Oranı) ve C (Kusur Sayısı) kontrol limitleri (UCL, CL, LCL) ve Western Electric kural denetimi.
* **Proses Yetenek Analizi ($C_p / C_{pk}$):** Otomatik histogram, Bell Curve (Normal Dağılım Eğrisi), Z-skoru, PPM ve Six Sigma seviyesi hesaplayıcı.
* **Kabul Örneklemesi (ANSI/ASQ Z1.4 - ISO 2859-1):** Parti büyüklüğü, AQL eşleşmesi, $Ac/Re$ sınırları ve Poisson tabanlı **OC (Operating Characteristic) Eğrisi**.

### 🌿 3. Yalın Üretim & Karar Verme Araçları
* **Değer Akışı Haritalama (VSM):** Takt süresi, VA/NVA süreleri, Süreç Döngü Verimliliği (PCE) ve dinamik **Zaman Merdiveni (Time Ladder)** testere dişi Canvas grafiği.
* **Kaizen A3 Problem Çözme:** 5-Neden analizi, interaktif **6M Balık Kılçığı (Ishikawa)** şeması ve 5W1H aksiyon matrisi.
* **Ergonomik Risk Analizi (RULA & REBA):** Uluslararası resmi standart ampirik matris tabloları (Table A, B, C) ve kadran (Gauge) risk ibresi.
* **Çok Kriterli Karar Verme (AHP & TOPSIS):** Saaty ikili kıyaslama matrisi, Tutarlılık Oranı ($CR < 0.10$), Radar grafiği ve TOPSIS alternatif yakınlık sıralaması.
* **Kurumsal Karbon Ayak İzi:** GHG Protokolü uyumlu Scope 1 (Doğrudan), Scope 2 (Elektrik) ve Scope 3 (Lojistik/Atık) emisyon hesabı ve interaktif Donut grafik.

### 🧠 4. Akıllı Excel Asistan Araçları
* **AI Formül Sihirbazı:** Doğal dille yazılan istekleri hem yerel NLP kural motoruyla hem de Gemini API ile çalışan Excel formüllerine dönüştürme.
* **Çift Yönlü Formül Çeviri Motoru (TR ⇄ EN):** Tırnak içindeki metinleri ve ayırıcıları koruyan (`__STR_LITERAL_n__`), Türkçe Unicode uyumlu çeviri sistemi.
* **Veri Temizleyici (Data Cleaner):** Türkçe virgüllü ondalık dönüşümü, baştaki sıfırları (`05xx`) koruma, boşluk kırpma ve Proper Case.
* **Formül Denetçisi (Formula Audit):** Çok harfli sütun etiketleme, dairesel döngü tespiti ve hata kodları rehberi.
* **35+ Hazır Şablon Kütüphanesi:** OEE, Bakım, FMEA, 5S, SMED, Kanban, Heijunka ve daha fazlası.

---

## 🛠️ Kurulum ve Çalıştırma

### Gereksinimler
* [Node.js](https://nodejs.org/) (v16 veya üzeri önerilir)
* [npm](https://www.npmjs.com/)

### 1. Depoyu Klonlayın
```bash
git clone https://github.com/goktugcici/IE-Excel-Helper.git
cd IE-Excel-Helper
```

### 2. Bağımlılıkları Yükleyin
```bash
npm install
```

### 3. Geliştirici Modunda Başlatın
```bash
npm start
```

### 4. Masaüstü Kurulum Paketini (.exe) Derleyin
```bash
npm run dist
```
*Derleme tamamlandığında `dist/` klasöründe hem taşınabilir (Portable EXE) hem de kurulum sihirbazı (NSIS Setup EXE) oluşturulacaktır.*

---

## 🧪 Testler

Uygulamanın tüm matematik motorları ve dosya bütünlüğü kapsamlı testlerle korunmaktadır:

```bash
# Birim Matematik ve Formül Testleri (109/109 PASS)
node tests/test-suite.js

# Sistem Bütünlüğü ve Sözdizimi Testleri (67/67 PASS)
node tests/validate-all-system.js
```

---

## 🔑 Lisans Modeli

Uygulama **Freemium** modeli ile çalışır:
* Ücretsiz sürümde temel hesaplayıcılar ve şablonlar serbestçe kullanılabilir.
* Gelişmiş uzman analizler, tam şablon kütüphanesi ve sınırsız AI desteği için Premium lisanslama altyapısı mevcuttur.

---

## 👨‍💻 Geliştirici
* **Geliştirici:** Göktuğ Cici ([@goktugcici](https://github.com/goktugcici))
