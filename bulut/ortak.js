// Raporlama ortak kod: Microsoft girisi (MSAL) + Microsoft Graph ile ortak Excel dosyasina okuma/yazma.
// Merkezi bir bilgisayar veya sunucu gerekmez; her kullanici kendi kurum hesabiyla dogrudan Excel'e yazar.
(function () {
  "use strict";

  const cfg = window.RAPORLAMA_CONFIG || {};
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const BASE_SCOPES = ["User.Read", "Files.ReadWrite.All"];
  const REPORT_HEADERS = ["ID", "Kayit Zamani", "Kisi", "Eposta", "Baslangic Tarihi", "Bitis Tarihi", "Rapor"];
  const USER_HEADERS = ["Ad", "Eposta"];
  // Kisi uyaridan "Izinliydim" dediginde Rapor sutununa yazilan sabit metin.
  const LEAVE_TEXT = "[IZINLI]";
  const RETRY_STATUS = [409, 423, 429, 500, 502, 503, 504];

  let pca = null;
  let account = null;
  let scopes = BASE_SCOPES.slice();
  let fileCache = null;

  const sleep = (ms) => new Promise(r => setTimeout(r, ms));
  const pad = (n, w = 2) => String(n).padStart(w, "0");

  function folderUrl() {
    return new URL(".", location.href).href;
  }

  function checkConfig() {
    const missing = ["tenantId", "clientId", "excelUrl"].filter(k => !cfg[k] || String(cfg[k]).startsWith("BURAYA"));
    if (missing.length) throw new Error("config.js doldurulmamis: " + missing.join(", "));
    if (!window.msal) throw new Error("vendor/msal-browser.min.js yuklenemedi.");
  }

  // Girisi baslatir. Kullanici giris yapmamissa Microsoft giris sayfasina yonlendirir ve null doner.
  async function signIn(extraScopes) {
    checkConfig();
    scopes = BASE_SCOPES.concat(extraScopes || []);
    pca = await msal.PublicClientApplication.createPublicClientApplication({
      auth: {
        clientId: cfg.clientId,
        authority: "https://login.microsoftonline.com/" + cfg.tenantId,
        // Her sayfa kendi adresine geri doner; bu adresler uygulama kaydinda tanimli olmalidir (KURULUM.md).
        redirectUri: location.origin + location.pathname,
        navigateToLoginRequestUrl: false
      },
      cache: { cacheLocation: "localStorage" }
    });
    const result = await pca.handleRedirectPromise();
    account = (result && result.account) || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
    if (!account) {
      await pca.loginRedirect({ scopes });
      return null;
    }
    pca.setActiveAccount(account);
    return { name: account.name || account.username, email: String(account.username || "").toLowerCase() };
  }

  async function signOut() {
    if (pca) await pca.logoutRedirect({ account, postLogoutRedirectUri: location.href });
  }

  async function getToken() {
    try {
      const res = await pca.acquireTokenSilent({ scopes, account });
      return res.accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) {
        await pca.acquireTokenRedirect({ scopes, account });
      }
      throw e;
    }
  }

  // Graph istegi. Gecici hatalarda (kilit, yogunluk, zaman asimi) bekleyip tekrar dener.
  async function graph(method, path, body, opts) {
    const retry = !opts || opts.retry !== false;
    for (let attempt = 0; ; attempt++) {
      const token = await getToken();
      const headers = { Authorization: "Bearer " + token };
      if (body !== undefined) headers["Content-Type"] = "application/json";
      let res;
      try {
        res = await fetch(GRAPH + path, { method, headers, body: body !== undefined ? JSON.stringify(body) : undefined });
      } catch (netErr) {
        if (retry && attempt < 4) { await sleep(1000 * (attempt + 1)); continue; }
        const err = new Error("Internet baglantisi yok veya Microsoft'a ulasilamiyor.");
        err.transient = true;
        throw err;
      }
      if (res.ok) {
        if (res.status === 204) return null;
        const text = await res.text();
        return text ? JSON.parse(text) : null;
      }
      if (retry && RETRY_STATUS.includes(res.status) && attempt < 5) {
        const after = Number(res.headers.get("Retry-After"));
        await sleep((after ? after * 1000 : 700 * Math.pow(2, attempt)) + Math.random() * 500);
        continue;
      }
      let message = "Hata " + res.status;
      try { const j = await res.json(); if (j.error && j.error.message) message = j.error.message; } catch (e) { }
      const err = new Error(message);
      err.status = res.status;
      err.transient = RETRY_STATUS.includes(res.status);
      throw err;
    }
  }

  function encodeShareUrl(url) {
    const b64 = btoa(unescape(encodeURIComponent(url)));
    return "u!" + b64.replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
  }

  // Paylasim linkinden Excel dosyasini bulur.
  async function file() {
    if (fileCache) return fileCache;
    let item;
    try {
      item = await graph("GET", "/shares/" + encodeShareUrl(cfg.excelUrl) + "/driveItem?$select=id,name,webUrl,parentReference");
    } catch (e) {
      if (e.status === 403 || e.status === 404) {
        throw new Error("Ortak Excel dosyasina erisiminiz yok. Dosya sahibinden duzenleme izni isteyin.");
      }
      throw e;
    }
    const driveId = item.parentReference.driveId;
    fileCache = {
      driveId,
      itemId: item.id,
      name: item.name,
      webUrl: item.webUrl,
      base: "/drives/" + driveId + "/items/" + item.id + "/workbook"
    };
    return fileCache;
  }

  // Excel tarihleri sayiya cevirebilir; burada tekrar yyyy-MM-dd metnine donusturulur.
  function cellText(value, withTime) {
    if (typeof value === "number") {
      const d = new Date(Date.UTC(1899, 11, 30) + Math.round(value * 86400000));
      const day = d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
      return withTime ? day + " " + pad(d.getUTCHours()) + ":" + pad(d.getUTCMinutes()) + ":" + pad(d.getUTCSeconds()) : day;
    }
    return String(value == null ? "" : value).replace(/^'/, "");
  }

  // Tum degerler metin olarak yazilir (basa ' eklenir): tarih bozulmasi ve formul calistirma onlenir.
  const asText = (v) => "'" + String(v == null ? "" : v);

  function parseAddress(address) {
    // Ornek: "Raporlar!A2:G40" veya "'Rapor Listesi'!A2:G40"
    const idx = address.lastIndexOf("!");
    let sheet = address.slice(0, idx);
    if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
    const range = address.slice(idx + 1);
    const m = range.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
    return { sheet, firstCol: m[1], firstRow: Number(m[2]), lastCol: m[3] || m[1], lastRow: Number(m[4] || m[2]) };
  }

  function sheetPath(base, sheet) {
    return base + "/worksheets/" + encodeURIComponent("'" + sheet.replace(/'/g, "''") + "'");
  }

  async function readTable(table) {
    const f = await file();
    let body;
    try {
      body = await graph("GET", f.base + "/tables/" + encodeURIComponent(table) + "/dataBodyRange?$select=address,values");
    } catch (e) {
      if (e.status === 404) throw new Error(`Excel'de "${table}" tablosu bulunamadi. Admin ekraninda "Kisileri duzenle" > "Excel'i hazirla" butonuna basin.`);
      throw e;
    }
    const addr = parseAddress(body.address);
    return {
      address: addr,
      rows: (body.values || []).map((values, i) => ({ values, excelRow: addr.firstRow + i }))
    };
  }

  function rowRange(addr, excelRow) {
    return addr.firstCol + excelRow + ":" + addr.lastCol + excelRow;
  }

  async function deleteExcelRow(addr, excelRow) {
    const f = await file();
    await graph("POST", sheetPath(f.base, addr.sheet) + "/range(address='" + rowRange(addr, excelRow) + "')/delete", { shift: "Up" });
  }

  async function patchCell(addr, col, excelRow, value) {
    const f = await file();
    await graph("PATCH", sheetPath(f.base, addr.sheet) + "/range(address='" + col + excelRow + "')", { values: [[asText(value)]] });
  }

  function toReport(row) {
    const v = row.values;
    return {
      id: cellText(v[0]),
      created_at: cellText(v[1], true),
      person: cellText(v[2]),
      email: cellText(v[3]).toLowerCase(),
      start_date: cellText(v[4]),
      end_date: cellText(v[5]),
      report: cellText(v[6]),
      excelRow: row.excelRow
    };
  }

  async function getReports() {
    const t = await readTable(cfg.reportsTable);
    return { address: t.address, items: t.rows.map(toReport).filter(r => r.id) };
  }

  async function getUsers() {
    const t = await readTable(cfg.usersTable);
    const items = t.rows
      .map(row => ({ name: cellText(row.values[0]).trim(), email: cellText(row.values[1]).trim().toLowerCase(), excelRow: row.excelRow }))
      .filter(u => u.name);
    return { address: t.address, items };
  }

  function nowText() {
    const d = new Date();
    return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()) + " " + pad(d.getHours()) + ":" + pad(d.getMinutes()) + ":" + pad(d.getSeconds());
  }

  function todayText() {
    const d = new Date();
    return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
  }

  function newId() {
    if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
    return Date.now().toString(36) + Math.random().toString(36).slice(2);
  }

  // Rapor ekler. Ayni anda yazan baska kullanici varsa Excel'in kilidi acilana kadar tekrar dener;
  // zaman asiminda kaydin gercekten yazilip yazilmadigini kontrol eder, boylece cift kayit olusmaz.
  async function addReport(report) {
    const f = await file();
    const item = {
      id: newId(),
      created_at: nowText(),
      person: report.person,
      email: report.email,
      start_date: report.start_date || todayText(),
      end_date: report.end_date || report.start_date || todayText(),
      report: String(report.report || "").trim()
    };
    const values = [[item.id, item.created_at, item.person, item.email, item.start_date, item.end_date, item.report].map(asText)];
    for (let attempt = 0; attempt < 6; attempt++) {
      try {
        await graph("POST", f.base + "/tables/" + encodeURIComponent(cfg.reportsTable) + "/rows/add", { values }, { retry: false });
        return item;
      } catch (e) {
        if (!e.transient) throw e;
        await sleep(700 * Math.pow(2, attempt) + Math.random() * 500);
        try {
          const current = await getReports();
          if (current.items.some(r => r.id === item.id)) return item;
        } catch (checkErr) { }
      }
    }
    throw new Error("Excel su an yogun, rapor kaydedilemedi. Biraz sonra tekrar deneyin.");
  }

  async function deleteReport(id) {
    const data = await getReports();
    const found = data.items.find(r => r.id === id);
    if (!found) throw new Error("Kayit bulunamadi.");
    await deleteExcelRow(data.address, found.excelRow);
  }

  async function resetReports() {
    const data = await getReports();
    const count = data.items.length;
    if (!count) return 0;
    const a = data.address;
    const f = await file();
    try {
      await graph("POST", sheetPath(f.base, a.sheet) + "/range(address='" + a.firstCol + a.firstRow + ":" + a.lastCol + a.lastRow + "')/delete", { shift: "Up" });
    } catch (e) {
      // Toplu silme reddedilirse alttan yukari tek tek silinir (satir numaralari kaymasin diye).
      const rows = data.items.map(r => r.excelRow).sort((x, y) => y - x);
      for (const r of rows) await deleteExcelRow(a, r);
    }
    return count;
  }

  async function addUser(name, email) {
    const f = await file();
    const users = await getUsers();
    const existing = users.items.find(u => u.name === name);
    if (existing) {
      if (email && email.toLowerCase() !== existing.email) await patchCell(users.address, colAt(users.address.firstCol, 1), existing.excelRow, email.toLowerCase());
      return;
    }
    await graph("POST", f.base + "/tables/" + encodeURIComponent(cfg.usersTable) + "/rows/add", { values: [[asText(name), asText((email || "").toLowerCase())]] });
  }

  function colAt(firstCol, offset) {
    let n = 0;
    for (const ch of firstCol) n = n * 26 + (ch.charCodeAt(0) - 64);
    n += offset;
    let s = "";
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  // Kisi adini ve mailini degistirir; eski raporlardaki adi da yeni ada tasir.
  async function renameUser(oldName, newName, email) {
    const users = await getUsers();
    const u = users.items.find(x => x.name === oldName);
    if (!u) throw new Error("Kisi bulunamadi.");
    const a = users.address;
    await patchCell(a, a.firstCol, u.excelRow, newName);
    await patchCell(a, colAt(a.firstCol, 1), u.excelRow, (email || "").toLowerCase());
    if (oldName !== newName) {
      const reports = await getReports();
      const personCol = colAt(reports.address.firstCol, 2);
      for (const r of reports.items.filter(x => x.person === oldName)) {
        await patchCell(reports.address, personCol, r.excelRow, newName);
      }
    }
  }

  async function deleteUser(name) {
    const users = await getUsers();
    const u = users.items.find(x => x.name === name);
    if (!u) return;
    await deleteExcelRow(users.address, u.excelRow);
  }

  // Admin: Excel icinde Raporlar ve Kisiler sayfalarini/tablolarini olusturur (yoksa).
  async function setupWorkbook() {
    const f = await file();
    const tables = await graph("GET", f.base + "/tables?$select=name");
    const names = (tables.value || []).map(t => t.name);
    const created = [];
    for (const [table, headers] of [[cfg.reportsTable, REPORT_HEADERS], [cfg.usersTable, USER_HEADERS]]) {
      if (names.includes(table)) continue;
      try { await graph("POST", f.base + "/worksheets/add", { name: table }); } catch (e) { if (e.status !== 400 && e.status !== 409) throw e; }
      const lastCol = colAt("A", headers.length - 1);
      await graph("PATCH", sheetPath(f.base, table) + "/range(address='A1:" + lastCol + "1')", { values: [headers] });
      const t = await graph("POST", f.base + "/tables/add", { address: table + "!A1:" + lastCol + "1", hasHeaders: true });
      await graph("PATCH", f.base + "/tables/" + encodeURIComponent(t.id || t.name), { name: table });
      created.push(table);
    }
    return created;
  }

  async function downloadUrl() {
    const f = await file();
    const item = await graph("GET", "/drives/" + f.driveId + "/items/" + f.itemId + "?$select=id,@microsoft.graph.downloadUrl");
    return item["@microsoft.graph.downloadUrl"];
  }

  // Admin: giris yapan hesap adina mail gonderir (Outlook programi gerekmez).
  async function sendMail(to, subject, text) {
    await graph("POST", "/me/sendMail", {
      message: { subject, body: { contentType: "Text", content: text }, toRecipients: [{ emailAddress: { address: to } }] },
      saveToSentItems: true
    });
  }

  // Tarih yardimcilari (eski sunucudaki mantigin aynisi)
  function dateInReport(item, day) {
    const start = item.start_date;
    const end = item.end_date || start;
    if (!start) return false;
    return start <= day && day <= end;
  }

  function isWeekday(day) {
    const p = day.split("-").map(Number);
    const wd = new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay();
    return wd !== 0 && wd !== 6;
  }

  function missingDates(items, upTo, days) {
    const p = (upTo || todayText()).split("-").map(Number);
    const cursor = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
    const result = [];
    for (let i = 0; i < (days || 21); i++) {
      const day = cursor.getUTCFullYear() + "-" + pad(cursor.getUTCMonth() + 1) + "-" + pad(cursor.getUTCDate());
      if (isWeekday(day) && !items.some(it => dateInReport(it, day))) result.push(day);
      cursor.setUTCDate(cursor.getUTCDate() - 1);
    }
    return result;
  }

  function missingUsers(reports, users, day) {
    if (!isWeekday(day)) return [];
    const reported = new Set();
    for (const r of reports) {
      if (dateInReport(r, day)) { reported.add(r.person); if (r.email) reported.add(r.email); }
    }
    return users.filter(u => !reported.has(u.name) && !(u.email && reported.has(u.email)));
  }

  function isAdmin(email) {
    const list = (cfg.adminEmails || []).map(x => String(x).toLowerCase()).filter(x => x && !x.endsWith("@kurum.com.tr"));
    return list.length === 0 || list.includes(String(email || "").toLowerCase());
  }

  window.Raporlama = {
    LEAVE_TEXT, cfg, signIn, signOut, file, getReports, getUsers, addReport, deleteReport, resetReports,
    addUser, renameUser, deleteUser, setupWorkbook, downloadUrl, sendMail,
    missingDates, missingUsers, todayText, isAdmin, reportPageUrl: () => folderUrl()
  };
})();
