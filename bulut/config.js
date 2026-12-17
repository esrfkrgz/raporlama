// Raporlama bulut ayarlari. KURULUM.md dosyasindaki adimlarla doldurun.
// Bu degerler gizli degildir (parola degildir); dosyaya erisim yine Microsoft girisi ve dosya izinleriyle korunur.
window.RAPORLAMA_CONFIG = {
  // Entra ID (Azure AD) > Uygulama kayitlari > Genel bakis ekranindaki degerler
  tenantId: "c5442451-ba95-4844-9d75-81c0e833aef7",
  clientId: "BURAYA-UYGULAMA-ISTEMCI-KIMLIGI",

  // Ortak Excel dosyasinin paylasim linki (Paylas > Linki kopyala)
  excelUrl: "https://mesam-my.sharepoint.com/:x:/g/personal/esref_karagoz_mesam_org_tr/cQpbfRnnoM0bQqZUS1ojip8NEgUDbZLw78ODHeHF1N39kwY3xg",

  // Excel icindeki tablo adlari (admin ekranindaki "Excel'i hazirla" butonu bu adlarla olusturur)
  reportsTable: "Raporlar",
  usersTable: "Kisiler",

  // Admin ekranini acabilecek hesaplar (bos birakilirsa herkes acabilir)
  adminEmails: ["esref.karagoz@mesam.org.tr"]
};
