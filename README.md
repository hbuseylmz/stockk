# Wholesale Management System

PostgreSQL tabanlı toptan satış yönetim sistemi. Streamlit ile modern bir web arayüzü sunar.

## Özellikler

- 📦 **Stok Görüntüleme**: Mevcut stok durumunu görüntüleme
- ⚠️ **Düşük Stok Uyarıları**: Minimum stok seviyesinin altındaki ürünleri tespit etme
- 💰 **Aylık Kar Analizi**: Aylık bazda kar/zarar hesaplama
- 📈 **Envanter Değeri**: Toplam envanter değerini görüntüleme
- 📋 **İşlem Geçmişi**: Son işlemleri görüntüleme

## Kurulum

### 1. Gereksinimler

- Python 3.7+
- PostgreSQL 12+

### 2. Bağımlılıkları Yükle

```bash
pip install -r requirements.txt
```

### 3. Veritabanı Yapılandırması

Uygulama, veritabanı ayarlarını environment variable üzerinden okur. Güvenli öneri:
- `DB_HOST=localhost`
- `DB_NAME=wholesale_db`
- `DB_USER=app_user` (sınırlı yetkili uygulama kullanıcısı)
- `DB_PORT=5432`

Parola için `DB_PASSWORD` değişkenini ayarlayın.

PowerShell örneği:

```powershell
$env:DB_HOST="localhost"
$env:DB_NAME="wholesale_db"
$env:DB_USER="app_user"
$env:DB_PASSWORD="your_password_here"
$env:DB_PORT="5432"
```

Kalıcı kullanım için bu değişkenleri sistem environment variable olarak da tanımlayabilirsiniz.

> Not: Güvenlik politikası gereği uygulama varsayılan olarak `postgres` süper kullanıcı ile bağlantıyı reddeder.
> Sadece yerel geçici test için `ALLOW_POSTGRES_DB_USER=true` ayarlayabilirsiniz.

### 4. Veritabanını Başlat

Veritabanı tablolarını oluşturmak ve örnek verileri eklemek için:

```bash
python init_db.py
```

Bu komut:
- `stock` ve `transactions` tablolarını oluşturur
- Örnek stok verileri ekler
- Örnek işlem kayıtları oluşturur

### 5. Uygulamayı Çalıştır

```bash
streamlit run interface.py
```

Tarayıcınızda otomatik olarak açılacaktır (genellikle `http://localhost:8501`).

## Veritabanı Yapısı

### stock Tablosu
- `stock_id`: Benzersiz stok ID (Primary Key)
- `name`: Ürün adı
- `quantity`: Mevcut miktar
- `min_quantity`: Minimum stok seviyesi
- `unit_cost`: Birim maliyet
- `created_at`: Oluşturulma tarihi

### transactions Tablosu
- `transaction_id`: Benzersiz işlem ID (Primary Key)
- `stock_id`: Stok ID (Foreign Key)
- `transaction_type`: İşlem tipi ('IN' veya 'OUT')
- `quantity`: İşlem miktarı
- `unit_price`: Birim satış fiyatı
- `unit_cost`: Birim maliyet
- `transaction_date`: İşlem tarihi
- `notes`: Notlar

## Kullanım

1. **Stok Görüntüleme**: "📦 View Stock" butonuna tıklayarak mevcut stok durumunu görüntüleyin.

2. **Düşük Stok Uyarıları**: "⚠️ Low Stock Alert" butonuna tıklayarak minimum seviyenin altındaki ürünleri görüntüleyin.

3. **Aylık Kar Analizi**: "💰 Monthly Profit" butonuna tıklayarak aylık kar/zarar analizini görüntüleyin.

4. **Envanter Değeri**: "📈 Total Inventory Value" butonuna tıklayarak toplam envanter değerini görüntüleyin.

5. **Son İşlemler**: "📋 Recent Transactions" butonuna tıklayarak son 10 işlemi görüntüleyin.

## Dosya Yapısı

```
dbms/
├── db_config.py.example  # Veritabanı bağlantı ayarları örneği
├── db.py                 # Veritabanı bağlantı fonksiyonu
├── init_db.py            # Veritabanı başlatma scripti
├── interface.py          # Streamlit arayüzü
├── requirements.txt      # Python bağımlılıkları
├── .gitignore           # Git ignore dosyası
└── README.md            # Bu dosya
```

## Notlar

- İlk çalıştırmadan önce `init_db.py` scriptini çalıştırmayı unutmayın.
- Veritabanı bağlantı bilgileri environment variable ile yönetilir.
- Production ortamında şifreleri güvenli bir şekilde saklayın (environment variables kullanın).

## Güvenlik Raporu

SAST ve DAST çıktıları ile yapılan düzeltmelerin özeti için `SECURITY_REPORT.md` dosyasına bakabilirsiniz.

## Production Güvenlik Başlıkları (Nginx)

Production ortamında uygulamayı Nginx arkasında yayınlıyorsanız, güvenlik başlıklarını aktif etmek için:

- `security/nginx-security-headers.conf` dosyasını kullanın.
- Nginx `server` veya `location` bloğu içine `include` edin.

Örnek:

```nginx
server {
    listen 80;
    server_name example.com;

    include /path/to/security/nginx-security-headers.conf;

    location / {
        proxy_pass http://127.0.0.1:8501;
        proxy_set_header Host $host;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
    }
}
```

Bu konfigürasyon; `Content-Security-Policy`, `X-Frame-Options`, `X-Content-Type-Options` ve ek koruyucu başlıkları etkinleştirir.

## Lisans

Bu proje eğitim amaçlıdır.

