// Raporlama bulut ayarlari. KURULUM.md dosyasindaki adimlarla doldurun.
// Bu degerler gizli degildir (parola degildir); dosyaya erisim yine Microsoft girisi ve dosya izinleriyle korunur.
window.RAPORLAMA_CONFIG = {
  // Entra ID (Azure AD) > Uygulama kayitlari > Genel bakis ekranindaki degerler
  tenantId: "BURAYA-DIZIN-KIRACI-KIMLIGI",
  clientId: "BURAYA-UYGULAMA-ISTEMCI-KIMLIGI",

  // Ortak Excel dosyasinin paylasim linki (Paylas > Linki kopyala)
  excelUrl: "BURAYA-EXCEL-PAYLASIM-LINKI",

  // Excel icindeki tablo adlari (admin ekranindaki "Excel'i hazirla" butonu bu adlarla olusturur)
  reportsTable: "Raporlar",
  usersTable: "Kisiler",

  // Admin ekranini acabilecek hesaplar (bos birakilirsa herkes acabilir)
  adminEmails: ["admin@kurum.com.tr"]
};
