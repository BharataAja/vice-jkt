const EVENT = "Sharp Night, 6 Februari 2027, Fyne Jakarta";
const TGL_EVENT = [2027, 1, 6]; // tahun, bulan (0 = Januari), tanggal
const H_PESANAN = ["Waktu","ID","Nama","Email","Jenis","Jumlah","Total","Bukti","Status","Sidik bukti","Catatan","Diproses oleh"];
const H_TIKET = ["Token","ID","Nama","Jenis","Batas masuk","Waktu masuk","Status","Denda","Denda lunas"];

const props_ = () => PropertiesService.getScriptProperties();
const ss_ = () => SpreadsheetApp.getActive();
const aman_ = (t) => (/^[=+\-@]/.test(t) ? "'" + t : t);
const esc_ = (t) => String(t).replace(/[&<>"']/g, (c) => "&#" + c.charCodeAt(0) + ";");
const json_ = (o) => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const tolak_ = (m) => { const e = new Error(m); e.publik = true; throw e; };

function log_(aksi, detail) {
  sheet_("Log", ["Waktu","Aksi","Detail"]).appendRow([new Date(), aksi, aman_(String(detail))]);
}
function sheet_(nama, head) {
  const s = ss_().getSheetByName(nama) || ss_().insertSheet(nama);
  if (head && !s.getLastRow()) s.appendRow(head);
  return s;
}
function data_(nama) {
  const s = ss_().getSheetByName(nama);
  return s ? s.getDataRange().getValues().slice(1) : [];
}
function jenis_() {
  return data_("Pengaturan").filter((r) => r[0]).map((r) => ({ nama: r[0], harga: Number(r[1]), kuota: Number(r[2]) }));
}

// Jalankan dari editor (aman dijalankan ulang)
function setup() {
  // Cegah orang luar memanggil fungsi ini lewat halaman web
  const aktif = Session.getActiveUser().getEmail();
  if (!aktif || aktif !== Session.getEffectiveUser().getEmail()) throw new Error("Ditolak");
  if (String(props_().getProperty("PIN") || "").length < 8) throw new Error("Isi Script Property PIN minimal 8 karakter");
  if (!props_().getProperty("URL")) throw new Error("Isi Script Property URL (.../exec)");
  ss_().setSpreadsheetTimeZone("Asia/Jakarta");

  const atur = sheet_("Pengaturan");
  if (!atur.getLastRow()) {
    atur.getRange("A1:D3").setValues([
      ["Jenis","Harga","Kuota","Batas masuk"],
      ["Early Bird", 75000, 100, new Date("2027-02-06T22:15:00+07:00")],
      ["Presale 1", 150000, 100, new Date("2027-02-06T23:15:00+07:00")],
    ]);
    atur.getRange("F1:G2").setValues([["Denda telat", 100000], ["Maks order per 10 menit", 30]]);
    atur.getRange("D2:D3").setNumberFormat("dd/MM/yyyy HH:mm");
  }

  const pesanan = sheet_("Pesanan", H_PESANAN);
  pesanan.getRange(1, 1, 1, H_PESANAN.length).setValues([H_PESANAN]);
  pesanan.getRange("I2:I2000").setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(["MENUNGGU","APPROVE","TERKIRIM","DITOLAK"]).setAllowInvalid(false).build());

  // Pindahkan tab Tiket versi lama supaya QR yang sudah terkirim tetap berlaku
  let lama = ss_().getSheetByName("Tiket");
  if (lama && lama.getRange("E1").getValue() === "Waktu masuk") lama.setName("Tiket_lama");
  else lama = null;
  const tiket = sheet_("Tiket", H_TIKET);
  if (lama) data_("Tiket_lama").forEach((r) => tambahTiket_(r[0], r[1], r[2], r[3], r[4]));

  const rentang = tiket.getRange("A2:I2000");
  const warna = (rumus, bg) => SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(rumus).setBackground(bg).setRanges([rentang]).build();
  tiket.setConditionalFormatRules([
    warna('=AND($G2="TELAT",$I2<>TRUE)', "#f4a6a6"), // merah: belum bayar denda
    warna('=AND($G2="TELAT",$I2=TRUE)', "#ffe2a8"),  // kuning: denda lunas
    warna('=$G2="TEPAT"', "#c9ecc9"),
  ]);

  const dash = sheet_("Dashboard");
  dash.clear();
  dash.appendRow(["Jenis","Kuota","Terjual","Menunggu","Sisa","Omzet tiket","Sudah masuk","Telat","Denda","Denda lunas"]);
  [2, 3].forEach((n) => {
    const a = "$A" + n;
    dash.appendRow([
      "=Pengaturan!A" + n,
      "=Pengaturan!C" + n,
      '=SUMIFS(Pesanan!F:F,Pesanan!E:E,' + a + ',Pesanan!I:I,"TERKIRIM")',
      '=SUMIFS(Pesanan!F:F,Pesanan!E:E,' + a + ',Pesanan!I:I,"MENUNGGU")+SUMIFS(Pesanan!F:F,Pesanan!E:E,' + a + ',Pesanan!I:I,"APPROVE")',
      "=B" + n + "-C" + n + "-D" + n,
      '=SUMIFS(Pesanan!G:G,Pesanan!E:E,' + a + ',Pesanan!I:I,"TERKIRIM")',
      '=COUNTIFS(Tiket!D:D,' + a + ',Tiket!F:F,"<>")',
      '=COUNTIFS(Tiket!D:D,' + a + ',Tiket!G:G,"TELAT")',
      "=SUMIFS(Tiket!H:H,Tiket!D:D," + a + ")",
      "=SUMIFS(Tiket!H:H,Tiket!D:D," + a + ",Tiket!I:I,TRUE)",
    ]);
  });
  [pesanan, tiket, dash, atur].forEach((s) => {
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, s.getLastColumn()).setFontWeight("bold");
  });

  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === "saatDiedit")
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("saatDiedit").forSpreadsheet(ss_()).onEdit().create();
}

function tambahTiket_(token, id, nama, jenis, masuk) {
  const s = sheet_("Tiket", H_TIKET), n = s.getLastRow() + 1;
  s.appendRow([token, id, aman_(String(nama)), jenis,
    "=IFERROR(VLOOKUP(D" + n + ",Pengaturan!$A$2:$D$10,4,FALSE),\"\")",
    masuk || "",
    '=IF(F' + n + '="","BELUM MASUK",IF(F' + n + '>E' + n + ',"TELAT","TEPAT"))',
    '=IF(G' + n + '="TELAT",Pengaturan!$G$1,0)',
  ]);
  s.getRange(n, 9).insertCheckboxes();
  s.getRange(n, 5, 1, 2).setNumberFormat("dd/MM HH:mm");
}

// Jenis file dibaca dari isinya, bukan dari pengakuan pengirim
function tipeGambar_(b) {
  const h = b.slice(0, 12).map((x) => ("0" + (x & 255).toString(16)).slice(-2)).join("");
  if (h.startsWith("ffd8ff")) return "image/jpeg";
  if (h.startsWith("89504e47")) return "image/png";
  if (h.startsWith("52494646") && h.slice(16) === "57454250") return "image/webp";
  return null;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!e || e.postData.contents.length > 6e6) tolak_("Data terlalu besar");
    const d = JSON.parse(e.postData.contents);
    const q = Number(d.jumlah), kode = Number(d.kode);
    const nama = String(d.nama || "").replace(/[\x00-\x1f]/g, " ").trim().slice(0, 80);
    const email = String(d.email || "").trim().toLowerCase();
    if (!nama || email.length > 100 || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[a-z]{2,}$/.test(email) ||
        !Number.isInteger(q) || q < 1 || q > 10 ||
        !Number.isInteger(kode) || kode < 1 || kode > 999 || typeof d.bukti !== "string")
      tolak_("Data tidak valid");
    const bytes = Utilities.base64Decode(d.bukti);
    const tipe = tipeGambar_(bytes);
    if (!tipe || bytes.length > 4e6) tolak_("Bukti harus JPG, PNG, atau WEBP maksimal 4 MB");
    const sidik = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes));

    lock.waitLock(20000);
    const j = jenis_().find((x) => x.nama === d.jenis);
    if (!j) tolak_("Jenis tiket tidak valid");
    const cache = CacheService.getScriptCache();
    const slot = "order" + Math.floor(Date.now() / 6e5);
    const ke = Number(cache.get(slot) || 0) + 1;
    if (ke > Number(sheet_("Pengaturan").getRange("G2").getValue())) tolak_("Lagi ramai, coba 10 menit lagi");

    const aktif = data_("Pesanan").filter((r) => r[8] !== "DITOLAK");
    if (aktif.some((r) => r[9] === sidik)) tolak_("Bukti ini sudah pernah dipakai");
    if (aktif.filter((r) => r[3] === email && r[8] === "MENUNGGU").length >= 2)
      tolak_("Masih ada pesananmu yang menunggu persetujuan");
    const terpakai = aktif.filter((r) => r[4] === j.nama).reduce((t, r) => t + Number(r[5]), 0);
    if (terpakai + q > j.kuota) tolak_("Kuota " + j.nama + " tidak cukup");

    cache.put(slot, String(ke), 900);
    const id = "VC-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const file = DriveApp.createFile(Utilities.newBlob(bytes, tipe, id));
    sheet_("Pesanan", H_PESANAN).appendRow([new Date(), id, aman_(nama), aman_(email), j.nama, q,
      j.harga * q + kode, file.getUrl(), "MENUNGGU", sidik, "", ""]);
    return json_({ ok: true, id: id });
  } catch (err) {
    if (!err.publik) console.error(err);
    return json_({ ok: false, error: err.publik ? err.message : "Gagal memproses" });
  } finally {
    lock.releaseLock();
  }
}

function saatDiedit(e) {
  if (!e || !e.range || typeof e.range.getSheet !== "function") return;
  const r = e.range, s = r.getSheet(), nama = s.getName();
  const kena = (k) => r.getColumn() <= k && r.getLastColumn() >= k;
  const oleh = (e.user && e.user.getEmail()) || "-";
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    for (let n = Math.max(2, r.getRow()); n <= r.getLastRow(); n++) {
      if (nama === "Pesanan" && kena(9)) prosesPesanan_(s, n, oleh);
      if (nama === "Tiket" && kena(6)) rapikanJam_(s, n, oleh);
    }
  } finally {
    lock.releaseLock();
  }
}

// Panitia boleh ketik jam saja (mis. 22:30); jam sebelum 12 siang dianggap lewat tengah malam
function rapikanJam_(s, n, oleh) {
  const sel = s.getRange(n, 6), v = sel.getValue();
  if (v instanceof Date && v.getFullYear() < 1900) {
    const [y, m, d] = TGL_EVENT;
    const teks = sel.getDisplayValue().match(/(\d{1,2})[:.](\d{2})/);
    if (teks) sel.setValue(new Date(y, m, Number(teks[1]) < 12 ? d + 1 : d, teks[1], teks[2]))
      .setNumberFormat("dd/MM HH:mm");
  }
  log_("Jam masuk diubah manual", "baris " + n + " oleh " + oleh);
}

function prosesPesanan_(s, n, oleh) {
  const [, id, nama, email, jenis, q, , , status] = s.getRange(n, 1, 1, 9).getValues()[0];
  if (!id) return;
  log_("Status " + status, id + " oleh " + oleh);
  if (status !== "APPROVE") return;
  try {
    if (MailApp.getRemainingDailyQuota() < 1) throw new Error("Kuota email harian habis");
    // Pakai token lama kalau sudah ada, supaya approve ulang tidak bikin tiket dobel
    const token = data_("Tiket").filter((r) => r[1] === id).map((r) => r[0]);
    while (token.length < q) {
      const t = Utilities.getUuid();
      tambahTiket_(t, id, nama, jenis, "");
      token.push(t);
    }
    const gambar = {};
    let html = "<p>Halo " + esc_(nama) + ", pembayaran sudah diterima. Ini tiket " + esc_(jenis) + " untuk " + EVENT + ".</p>";
    token.forEach((t, i) => {
      const url = props_().getProperty("URL") + "?t=" + t;
      gambar["qr" + i] = UrlFetchApp.fetch("https://quickchart.io/qr?size=300&text=" + encodeURIComponent(url))
        .getBlob().setName("tiket" + (i + 1) + ".png");
      html += "<p>Tiket " + (i + 1) + '<br><img src="cid:qr' + i + '"></p>';
    });
    MailApp.sendEmail({ to: email, name: "Vace JKT", subject: "Tiket " + EVENT + " (" + id + ")",
      body: "Tiket kamu untuk " + EVENT + ". ID pesanan: " + id, htmlBody: html, inlineImages: gambar });
    s.getRange(n, 9).setValue("TERKIRIM");
    s.getRange(n, 11, 1, 2).setValues([["", oleh]]);
  } catch (err) {
    s.getRange(n, 11).setValue("GAGAL: " + err.message + " (ubah ke MENUNGGU lalu APPROVE lagi)");
  }
}

function doGet(e) {
  const t = String((e.parameter || {}).t || "").replace(/[^a-f0-9-]/g, "");
  return HtmlService.createHtmlOutput(
    '<body style="font:18px sans-serif;text-align:center;padding:24px"><h2>Tiket Vace JKT</h2>' +
    '<input id="p" type="password" placeholder="PIN panitia"> <button onclick="cek()">Check in</button><h3 id="h"></h3>' +
    '<script>function cek(){h.textContent="Mengecek...";google.script.run.withSuccessHandler(function(x){h.textContent=x})' +
    '.withFailureHandler(function(){h.textContent="Gagal, coba lagi"}).checkIn("' + t + '",p.value)}</script>'
  ).addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function checkIn(token, pin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = data_("Tiket");
    const i = rows.findIndex((r) => r[0] === token);
    if (i < 0) return "❌ Tiket tidak dikenal";
    const cache = CacheService.getScriptCache(), kunci = "pin" + token;
    const salah = Number(cache.get(kunci) || 0);
    if (salah >= 5) return "⛔ Terlalu banyak PIN salah, tunggu 15 menit";
    if (pin !== props_().getProperty("PIN")) {
      cache.put(kunci, String(salah + 1), 900);
      log_("PIN salah", rows[i][1]);
      return "PIN salah";
    }
    const s = sheet_("Tiket"), n = i + 2;
    if (rows[i][5]) return "❌ SUDAH DIPAKAI";
    s.getRange(n, 6).setValue(new Date());
    SpreadsheetApp.flush();
    const [status, denda] = s.getRange(n, 7, 1, 2).getValues()[0];
    log_("Check in", rows[i][1] + " " + status);
    return "✅ " + rows[i][2] + " (" + rows[i][3] + ")" +
      (status === "TELAT" ? ", TELAT: denda Rp " + Number(denda).toLocaleString("id-ID") : "");
  } finally {
    lock.releaseLock();
  }
}
