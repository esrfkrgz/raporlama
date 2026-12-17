# Raporlama

Windows üzerinde çalışan, kurulum gerektirmeyen bir raporlama ve rapor takip uygulaması. Python veya ek bir çalışma zamanı gerekmez; Windows 10/11 ile gelen **Windows PowerShell 5.1** yeterlidir.

## Özellikler

- Admin paneli: tüm raporları görüntüleme, kişiye göre filtreleme, rapor silme
- Kişi yönetimi: kişi ekleme, düzenleme, silme ve kişiye özel HTML raporlama dosyası oluşturma
- Kişi sayfası: tarih aralığı seçimi, rapor metni ve iş adedi girişi
- Hafta içi günler için eksik rapor uyarısı
- Program kapalıyken girilen raporları tarayıcıda geçici kuyruğa alma
- Outlook ile rapor hatırlatma ve güncel HTML dosyası gönderme
- Excel (`.xlsx`) ve CSV (`.csv`) dışa aktarma
- Sunucu IP'si değiştiğinde tüm HTML dosyalarını tek tuşla yenileme
- Tüm rapor kayıtlarını onaylı olarak sıfırlama

## Kurulum ve Çalıştırma

1. Bu depoyu indirin veya bilgisayarınıza kopyalayın.
2. `baslat.bat` dosyasına çift tıklayın.
3. Tarayıcıda admin ekranı açılır: `http://localhost:5000/admin`
4. Admin ekranından kişi ekleyip HTML raporlama dosyalarını oluşturun.

Program her zaman **5000** portunu kullanır. Port başka bir program tarafından kullanılıyorsa program hata mesajı gösterip kapanır; port kendiliğinden değişmez.

### Sunucu bilgisayar ayarları

- Aynı ağdaki diğer bilgisayarların erişebilmesi için sunucu bilgisayara sabit IP veya modem üzerinden DHCP rezervasyonu vermek en sağlıklısıdır.
- Windows Güvenlik Duvarı'nda 5000 portuna özel ağ izni verilmelidir.
- IP adresi yanlış algılanırsa programı başlatmadan önce `RAPORLAMA_HOST_IP` ortam değişkeni ile elle belirtilebilir.

## Yeni Bilgisayara Taşıma veya IP Değişikliği

1. Programı yeni sunucu bilgisayarda `baslat.bat` ile başlatın.
2. Admin ekranında **Kişileri düzenle** bölümünü açın.
3. **Sunucu IP'sini güncelle ve tüm HTML dosyalarını yenile** butonuna basın.
4. Program güncel IP adresini algılar ve `data/kisi_dosyalari` içindeki tüm HTML dosyalarını yeniden oluşturur.
5. Daha önce kişilere gönderilmiş HTML dosyalarının çalışmaya devam etmesi için bu dosyaları kişilere yeniden gönderin.

## Outlook Entegrasyonu

Otomatik mail gönderimi için:

- Sunucu bilgisayarda klasik Outlook kurulu olmalıdır.
- Outlook'ta bir hesap açık olmalıdır.
- Kişilerin e-posta adresleri admin ekranında girilmiş olmalıdır.

## Veri Dosyaları

Uygulama verilerini çalıştığı klasördeki `data` klasörüne yazar:

| Dosya | Açıklama |
| --- | --- |
| `data/reports.json` | Tüm rapor kayıtlarının ham verisi |
| `data/users.json` | Kişiler ve e-posta adresleri |
| `data/raporlar.xlsx` | Excel rapor dosyası |
| `data/raporlar.csv` | CSV yedek tablo dosyası |
| `data/kisi_dosyalari/` | Kişilere gönderilecek HTML dosyaları |
| `data/settings.json` | Yerel ayarlar |

> **Gizlilik:** `data` klasörü bu depoya dahil edilmez. Gerçek raporlar, kişisel bilgiler, e-posta adresleri ve varsa ayarlar/parolalar yalnızca çalıştığınız bilgisayarda kalır.

## Dosya Yapısı

```text
Raporlama/
├── baslat.bat          # Uygulamayı başlatan toplu iş dosyası
├── raporlama.ps1       # Ana uygulama (HTTP sunucu + API + dışa aktarma)
├── outlook_send.ps1    # Outlook üzerinden mail gönderim yardımcısı
├── sablonlar/
│   ├── admin.html      # Admin ekranı
│   └── kisi.html       # Kişi raporlama ekranı
└── README.md
```

## Notlar

- Kişi silme işlemi eski raporları silmez; yalnızca kişiyi listeden kaldırır.
- Kişi düzenleme işlemi eski raporlardaki kişi adını yeni ada taşır ve yeni HTML dosyası oluşturur.
- Admin ekranının altındaki **Tüm raporları sil** butonu tüm rapor kayıtlarını kalıcı olarak siler. Kişiler ve HTML dosyaları korunur.
- Outlook hatırlatma ve gönderim işlemleri sırasında sunucu diğer istekleri kısa süre bekletebilir.
