// ===== PENGATURAN =====
const HARGA = { "Early Bird": 75000, "Presale 1": 150000 };
const BATAS = {
  "Early Bird": "2027-02-06T22:15:00+07:00",
  "Presale 1": "2027-02-06T23:15:00+07:00",
};
const EVENT = "Sharp Night, 6 Februari 2027, Fyne Jakarta";

// Jalankan SEKALI dari editor: bikin sheet dan trigger approve
// Script Properties yang wajib diisi: PIN (untuk panitia) dan URL (link web app .../exec)
function setup() {
  const ss = SpreadsheetApp.getActive();
  sheet_("Pesanan", [
    "Waktu",
    "ID",
    "Nama",
    "Email",
    "Jenis",
    "Jumlah",
    "Total",
    "Bukti",
    "Status",
  ]);
  sheet_("Tiket", ["Token", "ID", "Nama", "Jenis", "Waktu masuk"]);
  ss.getSheetByName("Pesanan")
    .getRange("I2:I2000")
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(["MENUNGGU", "APPROVE", "TERKIRIM", "DITOLAK"])
        .build(),
    );
  ScriptApp.newTrigger("saatDiedit").forSpreadsheet(ss).onEdit().create();
}
function sheet_(n, head) {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName(n) || ss.insertSheet(n);
  if (!s.getLastRow()) s.appendRow(head);
  return s;
}
const aman_ = (t) => (/^[=+\-@]/.test(t) ? "'" + t : t);
const esc_ = (t) =>
  String(t).replace(/[&<>"']/g, (c) => "&#" + c.charCodeAt(0) + ";");

// Terima pesanan dari web
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    const q = Number(d.jumlah),
      nama = String(d.nama || "")
        .trim()
        .slice(0, 80);
    const email = String(d.email || "").trim();
    if (
      !nama ||
      !/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email) ||
      !HARGA[d.jenis] ||
      !Number.isInteger(q) ||
      q < 1 ||
      q > 10 ||
      !/^image\//.test(d.tipe) ||
      d.bukti.length > 6e6
    )
      throw new Error("Data tidak valid");
    lock.waitLock(20000);
    const id = "VC-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const file = DriveApp.createFile(
      Utilities.newBlob(Utilities.base64Decode(d.bukti), d.tipe, id),
    );
    sheet_("Pesanan").appendRow([
      new Date(),
      id,
      aman_(nama),
      aman_(email),
      d.jenis,
      q,
      HARGA[d.jenis] * q,
      file.getUrl(),
      "MENUNGGU",
    ]);
    return json_({ ok: true, id: id });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
const json_ = (o) =>
  ContentService.createTextOutput(JSON.stringify(o)).setMimeType(
    ContentService.MimeType.JSON,
  );

// Saat status diubah jadi APPROVE, kirim QR ke email
function saatDiedit(e) {
  const r = e.range,
    s = r.getSheet();
  if (s.getName() !== "Pesanan" || r.getColumn() !== 9 || r.getRow() < 2)
    return;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (r.getValue() !== "APPROVE") return;
    const [, id, nama, email, jenis, q] = s
      .getRange(r.getRow(), 1, 1, 6)
      .getValues()[0];
    const tiket = sheet_("Tiket");
    const gambar = {};
    let html =
      "<p>Halo " +
      esc_(nama) +
      ", pembayaran sudah diterima. Ini tiket " +
      jenis +
      " untuk " +
      EVENT +
      ".</p>";
    for (let i = 0; i < q; i++) {
      const token = Utilities.getUuid();
      const url =
        PropertiesService.getScriptProperties().getProperty("URL") +
        "?t=" +
        token;
      gambar["qr" + i] = UrlFetchApp.fetch(
        "https://quickchart.io/qr?size=300&text=" + encodeURIComponent(url),
      )
        .getBlob()
        .setName("tiket" + (i + 1) + ".png");
      tiket.appendRow([token, id, nama, jenis, ""]);
      html += "<p>Tiket " + (i + 1) + '<br><img src="cid:qr' + i + '"></p>';
    }
    MailApp.sendEmail({
      to: email,
      subject: "Tiket " + EVENT + " (" + id + ")",
      htmlBody: html,
      inlineImages: gambar,
    });
    r.setValue("TERKIRIM");
  } finally {
    lock.releaseLock();
  }
}

// Halaman yang terbuka saat QR di-scan
function doGet(e) {
  const t = String((e.parameter || {}).t || "").replace(/[^a-f0-9-]/g, "");
  return HtmlService.createHtmlOutput(
    '<body style="font:18px sans-serif;text-align:center;padding:24px"><h2>Tiket Vice JKT</h2>' +
      '<input id="p" type="password" placeholder="PIN panitia"> <button onclick="cek()">Check in</button><h3 id="h"></h3>' +
      '<script>function cek(){h.textContent="Mengecek...";google.script.run.withSuccessHandler(function(x){h.textContent=x})' +
      '.checkIn("' +
      t +
      '",p.value)}</script>',
  ).addMetaTag("viewport", "width=device-width, initial-scale=1");
}
function checkIn(token, pin) {
  if (pin !== PropertiesService.getScriptProperties().getProperty("PIN"))
    return "PIN salah";
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_("Tiket"),
      rows = s.getDataRange().getValues();
    const i = rows.findIndex((r, n) => n > 0 && r[0] === token);
    if (i < 0) return "❌ Tiket tidak dikenal";
    if (rows[i][4]) return "❌ SUDAH DIPAKAI";
    s.getRange(i + 1, 5).setValue(new Date());
    const telat = new Date() > new Date(BATAS[rows[i][3]]);
    return (
      "✅ " +
      rows[i][2] +
      " (" +
      rows[i][3] +
      ")" +
      (telat ? ", TELAT: denda Rp 100.000" : "")
    );
  } finally {
    lock.releaseLock();
  }
}
