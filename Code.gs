const EVENT = "Back to Class, January 16, 2027, Fyne Jakarta";
const TGL_EVENT = [2027, 0, 16]; // tahun, bulan (0 = Januari), tanggal
const H_PESANAN = ["Waktu","ID","Nama","Email","Jenis","Jumlah","Total","Bukti","Status","Sidik bukti","Catatan","Diproses oleh"];
const H_GUEST = ["Waktu","ID","Nama","Email","Instagram","Pax","Sumber","Status","Catatan","Diproses oleh","Bukti follow","Bukti story","Sidik bukti"];
const H_TIKET = ["Token","ID","Nama","Jenis","Waktu masuk","Bayar denda","Denda lunas"];

// ===== PENGATURAN: ubah di sini, lalu Deploy > New version =====
const DENDA = 100000;           // denda kalau telat
const FDC_BIAYA = 0;            // nominal FDC guestlist (isi kalau sudah ada)
const MAKS_ORDER_10_MENIT = 30; // batas order masuk per 10 menit (anti-spam)
const TIKET = [
  { nama: "Early Bird", harga: 75000, kuota: 100, batas: [22, 15] },   // batas: [jam, menit]
  { nama: "Presale 1", harga: 150000, kuota: 100, batas: [23, 15] },
  { nama: "VIP", harga: 250000, kuota: 100, batas: null },             // null = bebas masuk, tanpa denda
  { nama: "Guestlist", harga: 0, kuota: 100, batas: [22, 30], fdc: [0, 0, 1] }, // fdc: lewat 00.00 (hari berikutnya)
];
// Tanpa deploy ulang, bisa diubah di Project Settings > Script properties:
// KUOTA_EARLY_BIRD, KUOTA_PRESALE_1, KUOTA_VIP, KUOTA_GUESTLIST, GUESTLIST_BUKA (YA atau TIDAK)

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
  return TIKET.map((t) => {
    const p = props_().getProperty("KUOTA_" + t.nama.toUpperCase().replace(/ /g, "_"));
    return Object.assign({}, t, { kuota: p ? Number(p) : t.kuota });
  });
}

// Waktu pada tanggal event (hari = 0) atau keesokan harinya (hari = 1), zona Jakarta
function jam_(h, m, hari) {
  const [y, mo, d] = TGL_EVENT;
  const tgl = Utilities.formatDate(new Date(Date.UTC(y, mo, d + hari)), "UTC", "yyyy-MM-dd");
  return Utilities.parseDate(tgl + " " + h + ":" + m, "Asia/Jakarta", "yyyy-MM-dd H:m");
}

// Mulai event baru dari nol: backup dulu, lalu hapus semua data pesanan, guestlist, tiket, dan log.
// Jalankan salah satu dari editor:
function resetEvent() { reset_(false); }               // data spreadsheet saja
function resetEventDanHapusBukti() { reset_(true); }   // plus foto bukti di Drive ke Sampah (bisa dipulihkan ~30 hari)

function jaga_() {
  const aktif = Session.getActiveUser().getEmail();
  if (!aktif || aktif !== Session.getEffectiveUser().getEmail()) throw new Error("Not allowed");
  return aktif;
}
function backup_(label) {
  DriveApp.getFileById(ss_().getId()).makeCopy(label + " " + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm"));
}

function reset_(hapusBukti) {
  const aktif = jaga_();
  backup_("Backup before reset");
  if (hapusBukti) {
    const urls = data_("Pesanan").map((r) => r[7]).concat(data_("Guestlist").flatMap((r) => [r[10], r[11]]));
    urls.forEach((u) => {
      const id = String(u || "").match(/\/d\/([\w-]+)/);
      try { if (id) DriveApp.getFileById(id[1]).setTrashed(true); } catch (err) { /* file sudah hilang */ }
    });
  }
  ["Pesanan", "Guestlist", "Tiket", "Log"].forEach((n) => {
    const s = ss_().getSheetByName(n);
    if (s && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, s.getMaxColumns()).clear();
  });
  setup_(true);
  log_("Reset event", "by " + aktif);
  console.log("Done. Ready for the new event: " + EVENT);
}

// Jalankan dari editor (aman dijalankan ulang)
function setup() { setup_(false); }

function setup_(sudahBackup) {
  jaga_();
  if (String(props_().getProperty("PIN") || "").length < 8) throw new Error("Set the PIN Script Property, at least 8 characters");
  if (!props_().getProperty("URL")) throw new Error("Set the URL Script Property (.../exec)");
  ss_().setSpreadsheetTimeZone("Asia/Jakarta");

  const tLama = ss_().getSheetByName("Tiket");
  const migrasi = !!tLama && tLama.getRange("E1").getValue() === "Batas masuk"; // tata letak lama
  const lamaTab = ["Dashboard", "Pengaturan"].map((n) => ss_().getSheetByName(n)).filter(Boolean);
  if (!sudahBackup && (migrasi || lamaTab.length)) backup_("Backup before system update");

  const status = SpreadsheetApp.newDataValidation()
    .requireValueInList(["MENUNGGU","APPROVE","TERKIRIM","DITOLAK"]).setAllowInvalid(false).build();
  const guest = sheet_("Guestlist", H_GUEST);
  guest.getRange(1, 1, 1, H_GUEST.length).setValues([H_GUEST]);
  guest.getRange("H2:H2000").setDataValidation(status);
  const pesanan = sheet_("Pesanan", H_PESANAN);
  pesanan.getRange(1, 1, 1, H_PESANAN.length).setValues([H_PESANAN]);
  pesanan.getRange("I2:I2000").setDataValidation(status);

  // Tiket: pindahkan data dari tata letak lama (Batas masuk, Status, Denda) ke yang baru
  const lama = migrasi ? data_("Tiket").map((r) => [r[0], r[1], r[2], r[3], r[5], r[6] === "TELAT" || r[6] === "FDC", r[8] === true]) : [];
  const tiket = sheet_("Tiket", H_TIKET);
  if (migrasi) tiket.clear();
  tiket.getRange(1, 1, 1, H_TIKET.length).setValues([H_TIKET]);
  if (lama.length) {
    tiket.getRange(2, 6, lama.length, 2).insertCheckboxes();
    tiket.getRange(2, 1, lama.length, 7).setValues(lama);
  }
  tiket.getRange("E2:E2000").setNumberFormat("dd/MM HH:mm");
  const rentang = tiket.getRange("A2:G2000");
  const warna = (rumus, bg) => SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(rumus).setBackground(bg).setRanges([rentang]).build();
  tiket.setConditionalFormatRules([
    warna("=AND($F2=TRUE,$G2<>TRUE)", "#f4a6a6"), // merah: harus bayar denda, belum lunas
    warna("=AND($F2=TRUE,$G2=TRUE)", "#ffe2a8"),  // kuning: denda sudah lunas
    warna('=AND($E2<>"",$F2<>TRUE)', "#c9ecc9"),  // hijau: masuk tepat waktu
  ]);

  lamaTab.forEach((t) => ss_().deleteSheet(t));
  [pesanan, guest, tiket].forEach((s) => {
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, s.getLastColumn()).setFontWeight("bold");
  });

  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === "saatDiedit")
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("saatDiedit").forSpreadsheet(ss_()).onEdit().create();
}

// Telat atau tidak (dan apakah kena FDC) berdasarkan jenis tiket dan jam masuk
function statusMasuk_(jenis, waktu) {
  const t = TIKET.find((x) => x.nama === jenis);
  if (!t || !t.batas) return { telat: false, fdc: false };
  const fdc = !!t.fdc && waktu >= jam_(t.fdc[0], t.fdc[1], t.fdc[2]);
  return { telat: fdc || waktu > jam_(t.batas[0], t.batas[1], 0), fdc: fdc };
}

function tambahTiket_(token, id, nama, jenis, masuk) {
  const s = sheet_("Tiket", H_TIKET), n = s.getLastRow() + 1;
  s.appendRow([token, id, aman_(String(nama)), jenis, masuk || ""]);
  s.getRange(n, 6, 1, 2).insertCheckboxes();
  s.getRange(n, 5).setNumberFormat("dd/MM HH:mm");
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
    if (!e || e.postData.contents.length > 6e6) tolak_("That data is too big");
    const d = JSON.parse(e.postData.contents);
    if (d.tipe === "guestlist") return guestlist_(d, e.postData.contents.length);
    const q = Number(d.jumlah);
    const nama = String(d.nama || "").replace(/[\x00-\x1f]/g, " ").trim().slice(0, 80);
    const email = String(d.email || "").trim().toLowerCase();
    if (!nama || email.length > 100 || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[a-z]{2,}$/.test(email) ||
        !Number.isInteger(q) || q < 1 || q > 10 ||
        typeof d.bukti !== "string")
      tolak_("Invalid data");
    const bytes = Utilities.base64Decode(d.bukti);
    const tipe = tipeGambar_(bytes);
    if (!tipe || bytes.length > 4e6) tolak_(tipe ? "Your payment proof is too big, try screenshotting again" : "We can't read your payment proof as an image");
    const sidik = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes));

    lock.waitLock(20000);
    const j = jenis_().find((x) => x.nama === d.jenis);
    if (!j || j.harga <= 0) tolak_("Invalid ticket type");
    const cache = CacheService.getScriptCache();
    const slot = "order" + Math.floor(Date.now() / 6e5);
    const ke = Number(cache.get(slot) || 0) + 1;
    if (ke > MAKS_ORDER_10_MENIT) tolak_("It's packed right now, try again in 10 minutes");

    const aktif = data_("Pesanan").filter((r) => r[8] !== "DITOLAK");
    if (aktif.some((r) => r[9] === sidik)) tolak_("This payment proof was already used");
    if (aktif.filter((r) => r[3] === email && r[8] === "MENUNGGU").length >= 2)
      tolak_("You still have an order waiting for approval");
    const terpakai = aktif.filter((r) => r[4] === j.nama).reduce((t, r) => t + Number(r[5]), 0);
    if (terpakai + q > j.kuota) tolak_("Not enough " + j.nama + " quota left");

    cache.put(slot, String(ke), 900);
    const id = "VC-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const file = DriveApp.createFile(Utilities.newBlob(bytes, tipe, id));
    sheet_("Pesanan", H_PESANAN).appendRow([new Date(), id, aman_(nama), aman_(email), j.nama, q,
      j.harga * q, file.getUrl(), "MENUNGGU", aman_(sidik), "", ""]);
    return json_({ ok: true, id: id });
  } catch (err) {
    if (!err.publik) console.error(err);
    return json_({ ok: false, error: err.publik ? err.message : "Something went wrong, try again" });
  } finally {
    lock.releaseLock();
  }
}

function guestlist_(d, ukuran) {
  const lock = LockService.getScriptLock();
  try {
    if (ukuran > 6e6) tolak_("That data is too big");
    const nama = String(d.nama || "").replace(/[\x00-\x1f]/g, " ").trim().slice(0, 80);
    const email = String(d.email || "").trim().toLowerCase();
    const ig = String(d.ig || "").trim().toLowerCase()
      .replace(/^(https?:\/\/)?(www\.)?instagram\.com\//, "").replace(/[\/?].*$/, "").replace(/^@/, "");
    const pax = 1, sumber = String(d.sumber || "").replace(/[^A-Za-z0-9 ._-]/g, "").trim().slice(0, 30).toUpperCase();
    if (!sumber) tolak_("Fill in the name of the PR who gave you the guestlist");
    if (!nama) tolak_("Fill in your full name");
    if (email.length > 100 || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[a-z]{2,}$/.test(email)) tolak_("That email doesn't look right");
    if (!/^[a-z0-9._]{1,30}$/.test(ig)) tolak_("That Instagram username doesn't look right (letters, numbers, dots, and underscores only)");
    if (typeof d.follow !== "string" || typeof d.story !== "string") tolak_("The screenshots didn't upload, try again");
    const bukti = [d.follow, d.story].map((b64) => {
      const b = Utilities.base64Decode(b64);
      if (!tipeGambar_(b)) tolak_("We can't read that screenshot as an image, try screenshotting again");
      if (b.length > 2.5e6) tolak_("That screenshot is too big, try screenshotting again");
      return { b: b, tipe: tipeGambar_(b),
        h: Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, b)) };
    });
    if (bukti[0].h === bukti[1].h) tolak_("The follow and story screenshots have to be different");

    lock.waitLock(20000);
    if (String(props_().getProperty("GUESTLIST_BUKA") || "YA").toUpperCase() !== "YA") tolak_("Guestlist registration is closed");
    const cache = CacheService.getScriptCache(), slot = "gl" + Math.floor(Date.now() / 6e5);
    const ke = Number(cache.get(slot) || 0) + 1;
    if (ke > MAKS_ORDER_10_MENIT) tolak_("It's packed right now, try again in 10 minutes");
    const kuota = (jenis_().find((x) => x.nama === "Guestlist") || {}).kuota || 0;
    const aktif = data_("Guestlist").filter((r) => r[7] !== "DITOLAK");
    if (aktif.some((r) => String(r[3]).toLowerCase() === email || String(r[4]).toLowerCase() === ig))
      tolak_("This email or Instagram is already registered");
    if (aktif.reduce((t, r) => t + Number(r[5]), 0) + pax > kuota) tolak_("The guestlist is full");

    const dipakai = aktif.map((r) => String(r[12] || "")).join("|").split("|");
    if (bukti.some((x) => dipakai.includes(x.h))) tolak_("One of these screenshots was already used");

    cache.put(slot, String(ke), 900);
    const id = "GL-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const url = bukti.map((x, i) => DriveApp.createFile(Utilities.newBlob(x.b, x.tipe, id + (i ? "-story" : "-follow"))).getUrl());
    sheet_("Guestlist", H_GUEST).appendRow([new Date(), id, aman_(nama), aman_(email), aman_(ig), pax, aman_(sumber), "MENUNGGU", "", "",
      url[0], url[1], aman_(bukti[0].h + "|" + bukti[1].h)]);
    return json_({ ok: true, id: id });
  } catch (err) {
    if (!err.publik) console.error(err);
    return json_({ ok: false, error: err.publik ? err.message : "Something went wrong, try again" });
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
      if (nama === "Guestlist" && kena(8)) prosesPesanan_(s, n, oleh, true);
      if (nama === "Tiket" && kena(5)) rapikanJam_(s, n, oleh);
    }
  } finally {
    lock.releaseLock();
  }
}

// Panitia boleh ketik jam saja (mis. 22:30); jam sebelum 12 siang dianggap lewat tengah malam
function rapikanJam_(s, n, oleh) {
  const sel = s.getRange(n, 5), v = sel.getValue();
  if (v instanceof Date && v.getFullYear() < 1900) {
    const teks = sel.getDisplayValue().match(/(\d{1,2})[:.](\d{2})/);
    if (teks) sel.setValue(jam_(Number(teks[1]), Number(teks[2]), Number(teks[1]) < 12 ? 1 : 0)).setNumberFormat("dd/MM HH:mm");
  }
  const w = sel.getValue();
  if (w instanceof Date) s.getRange(n, 6).setValue(statusMasuk_(s.getRange(n, 4).getValue(), w).telat); // centang Bayar denda otomatis
  log_("Entry time edited manually", "row " + n + " by " + oleh);
}

function prosesPesanan_(s, n, oleh, guest) {
  const v = s.getRange(n, 1, 1, 12).getValues()[0];
  const [id, nama, email] = [v[1], v[2], v[3]];
  const jenis = guest ? "Guestlist" : v[4], q = Number(v[5]), status = v[guest ? 7 : 8];
  const kStatus = guest ? 8 : 9, kCatatan = guest ? 9 : 11;
  if (!id) return;
  log_("Status " + status, id + " by " + oleh);
  if (guest && status === "DITOLAK") { // kabari pendaftar yang ditolak (sekali saja)
    if (String(v[8]).indexOf("Rejection sent") >= 0) return;
    try {
      if (MailApp.getRemainingDailyQuota() < 1) throw new Error("Daily email quota is used up");
      MailApp.sendEmail({ to: email, name: "Vace JKT", subject: "Guestlist " + EVENT + ": not approved",
        htmlBody: "<p>Hey " + esc_(nama) + ", thanks for signing up for the guestlist for " + esc_(EVENT) +
          ".</p><p>Sorry, we <b>can't approve your registration</b> this time (for example, your screenshots didn't meet the requirements). " +
          "You can register again through the guestlist link from your PR with the right details and screenshots, as long as spots are still open.</p>" });
      s.getRange(n, kCatatan).setValue((v[8] ? v[8] + " " : "") + "[Rejection sent]");
    } catch (err) {
      s.getRange(n, kCatatan).setValue("FAILED to send rejection email: " + err.message);
    }
    return;
  }
  if (status !== "APPROVE") return;
  try {
    if (MailApp.getRemainingDailyQuota() < 1) throw new Error("Daily email quota is used up");
    // Pakai token lama kalau sudah ada, supaya approve ulang tidak bikin tiket dobel
    const token = data_("Tiket").filter((r) => r[1] === id).map((r) => r[0]);
    while (token.length < q) {
      const t = Utilities.getUuid();
      tambahTiket_(t, id, nama, jenis, "");
      token.push(t);
    }
    const gambar = {};
    let html = "<p>Hey " + esc_(nama) + ", " + (guest
      ? "your guestlist invite is approved. Last entry is 10:30 PM; after that there is a late fee, and after midnight FDC applies."
      : "your payment is confirmed.") + " Here's your " + esc_(jenis) + " ticket for " + EVENT + ".</p>";
    token.forEach((t, i) => {
      const url = props_().getProperty("URL") + "?t=" + t;
      gambar["qr" + i] = UrlFetchApp.fetch("https://quickchart.io/qr?size=300&text=" + encodeURIComponent(url))
        .getBlob().setName("ticket" + (i + 1) + ".png");
      html += "<p>Ticket " + (i + 1) + '<br><img src="cid:qr' + i + '"></p>';
    });
    MailApp.sendEmail({ to: email, name: "Vace JKT", subject: "Your ticket for " + EVENT + " (" + id + ")",
      body: "Your ticket for " + EVENT + ". Order ID: " + id, htmlBody: html, inlineImages: gambar });
    s.getRange(n, kStatus).setValue("TERKIRIM");
    s.getRange(n, kCatatan, 1, 2).setValues([["", oleh]]);
  } catch (err) {
    s.getRange(n, kCatatan).setValue("FAILED: " + err.message + " (set it back to MENUNGGU, then APPROVE again)");
  }
}

function doGet(e) {
  const t = String((e.parameter || {}).t || "").replace(/[^a-f0-9-]/g, "");
  return HtmlService.createHtmlOutput(
    '<body style="font:18px sans-serif;text-align:center;padding:24px"><h2>Vace JKT Tickets</h2>' +
    '<input id="p" type="password" placeholder="Staff PIN"> <button onclick="cek()">Check in</button><h3 id="h"></h3>' +
    '<script>function cek(){h.textContent="Checking...";google.script.run.withSuccessHandler(function(x){h.textContent=x;h.style.color=/^✅/.test(x)?"#0a7d2c":/^⚠/.test(x)?"#b45309":"#c00"})' +
    '.withFailureHandler(function(){h.textContent="Failed, try again"}).checkIn("' + t + '",p.value)}</script>'
  ).addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function checkIn(token, pin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = data_("Tiket");
    const i = rows.findIndex((r) => r[0] === token);
    if (i < 0) return "❌ Ticket not found";
    const cache = CacheService.getScriptCache(), kunci = "pin" + token;
    const salah = Number(cache.get(kunci) || 0);
    if (salah >= 5) return "⛔ Too many wrong PINs, wait 15 minutes";
    if (pin !== props_().getProperty("PIN")) {
      cache.put(kunci, String(salah + 1), 900);
      log_("Wrong PIN", rows[i][1]);
      return "Wrong PIN";
    }
    const [, id, nama, jenis, lama] = rows[i], tag = nama + " [" + jenis.toUpperCase() + "]";
    if (lama) return "❌ ALREADY USED: " + tag + ", got in at " + Utilities.formatDate(new Date(lama), "Asia/Jakarta", "HH:mm");
    const sekarang = new Date(), st = statusMasuk_(jenis, sekarang), s = sheet_("Tiket"), n = i + 2;
    s.getRange(n, 5).setValue(sekarang).setNumberFormat("dd/MM HH:mm");
    s.getRange(n, 6).setValue(st.telat);
    log_("Check in", id + " " + jenis + (st.fdc ? " FDC" : st.telat ? " TELAT" : " TEPAT"));
    if (st.fdc) return "🔴 " + tag + ": PAST 12:00 AM, FDC REQUIRED" + (FDC_BIAYA > 0 ? " Rp " + FDC_BIAYA.toLocaleString("en-US") : "");
    if (st.telat) return "⚠️ " + tag + ": LATE, MUST PAY LATE FEE Rp " + DENDA.toLocaleString("en-US");
    return "✅ " + tag + (TIKET.find((x) => x.nama === jenis).batas ? ": on time, NO late fee" : ": enter anytime, NO late fee");
  } finally {
    lock.releaseLock();
  }
}
