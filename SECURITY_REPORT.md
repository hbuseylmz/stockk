# Security Analysis Report

## Kapsam

Bu rapor, proje için yapılan bir statik ve bir dinamik güvenlik analizini ve sonrasında uygulanan iyileştirmeleri özetler.

- **SAST:** `bandit`
- **DAST:** `sqlmap`
- **Doğrulama sırasında aktif uygulama adresi:** `http://localhost:8501`

## Yapılan Analizler

### 1) Statik Analiz (SAST - Bandit)

Kod tabanı Bandit ile tarandı ve aşağıdaki bulgular değerlendirildi:

- **B105 (hardcoded_password_string):** `db_config.py` içinde düz metin parola bulunuyordu.
- **B311 (random):** `init_db.py` örnek veri üretiminde `random` modülü kullanılıyordu.

### 2) Dinamik Analiz (DAST - sqlmap)

Uygulama `http://localhost:8501` üzerinde çalışırken sqlmap ile tarandı.

sqlmap çıktısı:

> no usable links found (with GET parameters)

Bu nedenle mevcut test koşulunda SQL injection bulgusu üretilemedi (informational).

## Uygulanan Düzeltmeler

### 1) Hardcoded parola kaldırıldı

- **Önce:** `db_config.py` dosyasında parola kod içinde düz metin olarak tutuluyordu.
- **Sonra:** `DB_PASSWORD` dahil tüm veritabanı ayarları environment variable üzerinden okunacak şekilde güncellendi.

### 2) Güvensiz random kullanımı kaldırıldı

- **Önce:** `init_db.py` içinde `random.*` çağrıları vardı.
- **Sonra:** Örnek veri üretimi `secrets` tabanlı yardımcı fonksiyonlara taşındı.

### 3) Çift script bloğu temizlendi

- `init_db.py` sonunda yanlışlıkla eklenmiş ikinci/eski script bloğu kaldırıldı.
- Bu temizlikle şema drift ve bakım riski azaltıldı.

## Doğrulama Sonuçları

- **Bandit tekrar taraması:** 0 bulgu (`results: []`)
  - Komut: `py -m bandit db.py db_config.py init_db.py interface.py -f json -o bandit-report-after.json`
- **sqlmap taraması:** Kullanılabilir GET parametresi bulunamadı, SQLi bulgusu üretilmedi
  - Komut: `py -m sqlmap.sqlmap -u "http://localhost:8501" --batch --crawl=1 --level=1 --risk=1`

## Değişen Dosyalar

- `db_config.py`
- `init_db.py`
- `README.md`
- `SECURITY_REPORT.md` (yeni)
