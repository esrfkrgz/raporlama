# Raporlama (bulut sürümü) kurulum

Bu sürümde merkezi bir bilgisayar veya sunucu programı **yoktur**. Kişiler rapor sayfasını tarayıcıda açar, kurum (Microsoft 365) hesabıyla giriş yapar ve rapor doğrudan ortak Excel dosyasına yazılır. Sizin bilgisayarınızın açık olması gerekmez.

```text
bulut/
├── index.html      # Kişi rapor ekranı (herkese aynı link)
├── admin.html      # Admin ekranı
├── config.js       # Kurum ayarları (aşağıda doldurulacak)
├── ortak.js        # Microsoft girişi + Excel okuma/yazma
└── vendor/         # Microsoft giriş kütüphanesi (MSAL 4.30.0)
```

Kurulum bir kez yapılır, yaklaşık 20 dakika sürer.

## 1. Ortak Excel dosyası

1. OneDrive'da veya bir SharePoint sitesinde boş bir Excel dosyası açın (mevcut dosyanızı da kullanabilirsiniz).
2. **Paylaş** > rapor yazacak herkese **düzenleme** izni verin (ör. "Kuruluşunuzdaki kişiler, düzenleyebilir" ya da kişileri tek tek ekleyerek).
3. **Linki kopyala** ile aldığınız linki 4. adımda `config.js` içindeki `excelUrl` alanına yazacaksınız.

Tabloları elle oluşturmanız gerekmez; admin ekranındaki **Excel'i hazırla** butonu `Raporlar` ve `Kisiler` sayfalarını ve tablolarını kendisi oluşturur. Bu tabloların ve sütunlarının adını sonradan değiştirmeyin.

## 2. Uygulama kaydı (Microsoft Entra ID)

[Microsoft Entra yönetim merkezi](https://entra.microsoft.com) > **Uygulamalar** > **Uygulama kayıtları** > **Yeni kayıt**:

- **Ad:** Raporlama
- **Desteklenen hesap türleri:** Yalnızca bu kuruluş dizinindeki hesaplar
- **Yeniden yönlendirme URI'si:** platform olarak **Tek sayfalı uygulama (SPA)** seçin ve şu üç adresi ekleyin (GitHub Pages kullanıyorsanız):
  - `https://esrfkrgz.github.io/raporlama/bulut/`
  - `https://esrfkrgz.github.io/raporlama/bulut/index.html`
  - `https://esrfkrgz.github.io/raporlama/bulut/admin.html`

Kayıttan sonra:

1. **API izinleri** > **İzin ekle** > **Microsoft Graph** > **Temsilci izinleri**: `User.Read`, `Files.ReadWrite.All`, `Mail.Send` ekleyin.
2. **Yönetici onayı ver** butonuna basın (kişilere tek tek izin sorulmaz).
3. **Genel bakış** ekranındaki **Dizin (kiracı) kimliği** ve **Uygulama (istemci) kimliği** değerlerini not alın.

İstemci gizli anahtarı (secret) **gerekmez**.

## 3. Sayfaları yayınlama

Sayfaların bir https adresinde durması gerekir (Microsoft girişi, bilgisayardan açılan HTML dosyasında çalışmaz).

**GitHub Pages (ücretsiz):** depo > **Settings** > **Pages** > *Deploy from a branch* > `main` / `(root)` > **Save**. Birkaç dakika sonra adres `https://esrfkrgz.github.io/raporlama/bulut/` olur.

> Depo herkese açıksa `config.js` de herkese açıktır. İçindeki kimlikler parola değildir; Excel'e erişim yine kurum girişi ve dosya izniyle korunur. Yine de Excel linkinin görünmesini istemiyorsanız sayfaları kurum içinde (ör. Azure Static Web Apps) barındırabiliriz.

## 4. config.js

```js
window.RAPORLAMA_CONFIG = {
  tenantId: "<Dizin (kiracı) kimliği>",
  clientId: "<Uygulama (istemci) kimliği>",
  excelUrl: "<1. adımdaki paylaşım linki>",
  reportsTable: "Raporlar",
  usersTable: "Kisiler",
  adminEmails: ["sizin.adresiniz@kurum.com.tr"]
};
```

## 5. İlk çalıştırma

1. `.../bulut/admin.html` adresini açın ve kurum hesabınızla giriş yapın.
2. **Kişileri düzenle** > **Excel'i hazırla**.
3. Kişileri **kurum mail adresleriyle** ekleyin. Kişi rapor sayfasına bu adresle giriş yaptığında raporu bu isimle kaydedilir.
4. **Mail hatırlatma** > **Rapor sayfası linkini herkese mail ile gönder**.

## Eski sürümden farklar

| Eski (PowerShell sunucu) | Yeni (bulut) |
| --- | --- |
| Admin PC açık olmalıydı | Hiçbir PC'nin açık olması gerekmez |
| Kişiye özel HTML dosyası, IP değişince yeniden gönderme | Herkese tek link, kimlik Microsoft girişinden gelir |
| Program kapalıyken tarayıcı kuyruğu | Kuyruk yok, rapor anında Excel'e yazılır. Hata olursa metin sayfada kalır |
| Klasik Outlook ile mail | Microsoft 365 hesabınızdan Graph ile mail (Outlook açık olmasa da) |
| `data/raporlar.xlsx` | Ortak Excel dosyası (Excel'i aç / Excel indir butonları) |

## Bilinmesi gerekenler

- Rapor yazan herkesin Excel dosyasında düzenleme izni olduğu için, isterse dosyayı açıp diğer raporları görebilir. Admin ekranındaki `adminEmails` kısıtı yalnızca ekranı gizler.
- Aynı anda birden çok kişi kaydederse uygulama Excel kilidi açılana kadar otomatik tekrar dener ve çift kayıt oluşturmaz. Onlarca kişilik ekipler için sorun olmaz.
- Tarih ve rapor hücreleri metin olarak yazılır; Excel'de hücrenin başında görünmeyen bir `'` bulunur, bu normaldir.
