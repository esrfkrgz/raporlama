# Raporlama

Kişilerin günlük raporlarını kaydedip admin ekranından takip edebileceğiniz raporlama uygulaması. Depoda iki sürüm bulunur:

| Sürüm | Nerede? | Nasıl çalışır? |
| --- | --- | --- |
| **Bulut sürümü (yeni)** | `bulut/` | Merkezi bilgisayar gerekmez. Sayfalar tarayıcıda açılır, Microsoft 365 hesabıyla giriş yapılır ve rapor doğrudan ortak Excel dosyasına yazılır. |
| **Yerel sürüm** | kök klasör | Windows PowerShell 5.1 ile çalışan yerel sunucu (`http://localhost:5000`). Veriler `data/` klasöründe tutulur. |

## Bulut sürümü (yeni ve önerilen)

Sayfalar GitHub Pages üzerinde yayınlanır:

- Kişi rapor ekranı: `https://esrfkrgz.github.io/raporlama/bulut/`
- Admin ekranı: `https://esrfkrgz.github.io/raporlama/bulut/admin.html`

Kurulum adımları (ortak Excel dosyası, Microsoft Entra ID uygulama kaydı, izinler ve `config.js`) için [`bulut/KURULUM.md`](bulut/KURULUM.md) dosyasını izleyin.

`bulut/` klasöründeki dosyalar:

```text
bulut/
├── index.html      # Kişi rapor ekranı (herkese aynı link)
├── admin.html      # Admin ekranı
├── config.js       # Kurum ayarları (tenantId, clientId, excelUrl, adminEmails)
├── ortak.js        # Microsoft girişi + Graph ile Excel okuma/yazma
├── KURULUM.md      # Kurulum adımları
└── vendor/         # Microsoft giriş kütüphanesi (MSAL)
```

> `config.js` içindeki kimlikler parola değildir; erişim Microsoft girişi ve Excel dosyası izinleriyle korunur. Yine de depo herkese açık olduğu için Excel paylaşım linkini ve admin e-postalarınızı buna göre belirleyin.

## Yerel sürüm (PowerShell sunucu)

Windows üzerinde çalışan, kurulum gerektirmeyen bir raporlama ve rapor takip uygulaması. Python veya ek bir çalışma zamanı gerekmez; Windows 10/11 ile gelen **Windows PowerShell 5.1** yeterlidir.

### Özellikler

- Admin paneli: tüm raporları görüntüleme, kişiye göre filtreleme, rapor silme
- Kişi yönetimi: kişi ekleme, düzenleme, silme ve kişiye özel HTML raporlama dosyası oluşturma
- Kişi sayfası: tarih aralığı seçimi, rapor metni ve iş adedi girişi
- Hafta içi günler için eksik rapor uyarısı (cumartesi ve pazar eksik sayılmaz)
- Eksik rapor uyarısında **İzinliydim** butonu: o gün `[IZINLI]` olarak kaydedilir, eksik listesinden ve hatırlatmalardan düşer (bulut sürümünde de aynı)
- Program kapalıyken girilen raporları tarayıcıda geçici kuyruğa alma
- Outlook ile rapor hatırlatma ve güncel HTML dosyası gönderme
- Excel (`.xlsx`) ve CSV (`.csv`) dışa aktarma
- Sunucu IP'si değiştiğinde tüm HTML dosyalarını tek tuşla yenileme
- Tüm rapor kayıtlarını onaylı olarak sıfırlama

### Kurulum ve çalıştırma

1. Bu depoyu indirin veya bilgisayarınıza kopyalayın.
2. `baslat.bat` dosyasına çift tıklayın.
3. Tarayıcıda admin ekranı açılır: `http://localhost:5000/admin`
4. Admin ekranından kişi ekleyip HTML raporlama dosyalarını oluşturun.

Program her zaman **5000** portunu kullanır. Port başka bir program tarafından kullanılıyorsa program hata mesajı gösterip kapanır; port kendiliğinden değişmez.

#### Sunucu bilgisayar ayarları

- Aynı ağdaki diğer bilgisayarların erişebilmesi için sunucu bilgisayara sabit IP veya modem üzerinden DHCP rezervasyonu vermek en sağlıklısıdır.
- Windows Güvenlik Duvarı'nda 5000 portuna özel ağ izni verilmelidir.
- IP adresi yanlış algılanırsa programı başlatmadan önce `RAPORLAMA_HOST_IP` ortam değişkeni ile elle belirtilebilir.

### Yeni bilgisayara taşıma veya IP değişikliği

1. Programı yeni sunucu bilgisayarda `baslat.bat` ile başlatın.
2. Admin ekranında **Kişileri düzenle** bölümünü açın.
3. **Sunucu IP'sini güncelle ve tüm HTML dosyalarını yenile** butonuna basın.
4. Program güncel IP adresini algılar ve `data/kisi_dosyalari` içindeki tüm HTML dosyalarını yeniden oluşturur.
5. Daha önce kişilere gönderilmiş HTML dosyalarının çalışmaya devam etmesi için bu dosyaları kişilere yeniden gönderin.

### Outlook entegrasyonu

Otomatik mail gönderimi için:

- Sunucu bilgisayarda klasik Outlook kurulu olmalıdır.
- Outlook'ta bir hesap açık olmalıdır.
- Kişilerin e-posta adresleri admin ekranında girilmiş olmalıdır.

### Veri dosyaları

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

### Dosya yapısı

```text
Raporlama/
├── baslat.bat          # Yerel uygulamayı başlatan toplu iş dosyası
├── raporlama.ps1       # Yerel ana uygulama (HTTP sunucu + API + dışa aktarma)
├── outlook_send.ps1    # Outlook üzerinden mail gönderim yardımcısı
├── sablonlar/
│   ├── admin.html      # Yerel admin ekranı
│   └── kisi.html       # Kişi raporlama ekranı
├── bulut/              # Bulut sürümü (GitHub Pages + Microsoft Graph)
└── README.md
```

### Notlar

- Kişi silme işlemi eski raporları silmez; yalnızca kişiyi listeden kaldırır.
- Kişi düzenleme işlemi eski raporlardaki kişi adını yeni ada taşır ve yeni HTML dosyası oluşturur.
- Admin ekranının altındaki **Tüm raporları sil** butonu tüm rapor kayıtlarını kalıcı olarak siler. Kişiler ve HTML dosyaları korunur.
- Outlook hatırlatma ve gönderim işlemleri sırasında sunucu diğer istekleri kısa süre bekletebilir.
