function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allSheets = ss.getSheets();
    var resultSheets = {};
    var defaultSheet = '';

    // Membaca semua sheet bulanan (format YYYY-M atau YYYY-MM, misal 2026-11, 2026-12)
    for (var i = 0; i < allSheets.length; i++) {
      var sh = allSheets[i];
      var name = sh.getName();
      if (/^\d{4}-\d{1,2}$/.test(name)) {
        resultSheets[name] = parseMonthlySheet_(sh);
        defaultSheet = name;
      }
    }

    return ContentService
      .createTextOutput(JSON.stringify({
        ok: true,
        defaultSheet: defaultSheet,
        sheets: resultSheets,
        updatedAt: new Date().toISOString()
      }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    if (payload.action === 'add') {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sh = ss.getSheetByName(payload.sheetName);
      if (!sh) throw new Error('Sheet "' + payload.sheetName + '" tidak ditemukan.');

      var rows = payload.rows || [];
      for (var i = 0; i < rows.length; i++) {
        var r = rows[i];
        var rowValues = [
          r.tanggal ? new Date(r.tanggal) : new Date(), // Col A: Tanggal
          r.keterangan || '',                           // Col B: Keterangan
          Number(r.bulanan || 0) || '',                 // Col C: Bulanan
          Number(r.harian || 0) || '',                  // Col D: Harian
          Number(r.diskon || 0) || '',                  // Col E: Diskon / Uang Bebas
          Number(r.wajib || 0) || '',                   // Col F: Wajib
          Number(r.jajan || 0) || '',                   // Col G: Jajan
          Number(r.bayarHutang || 0) || '',             // Col H: Bayar Hutang
          Number(r.bayarTarget || 0) || '',             // Col I: Bayar Target
          Number(r.pinjamTraktir || 0) || '',           // Col J: Pinjamkan/Traktir
          Number(r.hutang || 0) || '',                  // Col K: Hutang
          Number(r.tabungan || 0) || '',                // Col L: Tabungan (15%)
          Number(r.skill || 0) || '',                   // Col M: Skill (10%)
          Number(r.cadangan || 0) || '',                // Col N: Cadangan (5%)
          Number(r.danaMsk || 0) || '',                 // Col O: Dana Msk
          Number(r.danaKlr || 0) || '',                 // Col P: Dana Klr
          Number(r.ovoMsk || 0) || '',                  // Col Q: Ovo Msk
          Number(r.ovoKlr || 0) || '',                  // Col R: Ovo Klr
          Number(r.shopeeMsk || 0) || '',               // Col S: Shopee Msk
          Number(r.shopeeKlr || 0) || '',               // Col T: Shopee Klr
          Number(r.briMsk || 0) || '',                  // Col U: BRI Msk
          Number(r.briKlr || 0) || '',                  // Col V: BRI Klr
          Number(r.bpdMsk || 0) || '',                  // Col W: BPD Msk
          Number(r.bpdKlr || 0) || '',                  // Col X: BPD Klr
          Number(r.indraMsk || 0) || '',                // Col Y: Indra Msk
          Number(r.seaMsk || 0) || '',                  // Col Z: SeaBank Msk
          Number(r.seaKlr || 0) || ''                   // Col AA: SeaBank Klr
        ];
        sh.appendRow(rowValues);
      }

      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, added: rows.length }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    throw new Error('Aksi tidak dikenali');
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function parseMonthlySheet_(sh) {
  var lastRow = sh.getLastRow();
  if (lastRow < 3) return [];
  var values = sh.getRange(3, 1, lastRow - 2, 27).getValues();
  var out = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var tgl = row[0];
    var ket = String(row[1] || '').trim();
    if (!tgl && !ket) continue;

    var tglStr = (tgl instanceof Date)
      ? Utilities.formatDate(tgl, Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(tgl || '');

    out.push({
      tanggal: tglStr,
      keterangan: ket,
      bulanan: Number(row[2] || 0),
      harian: Number(row[3] || 0),
      diskon: Number(row[4] || 0),
      wajib: Number(row[5] || 0),
      jajan: Number(row[6] || 0),
      bayarHutang: Number(row[7] || 0),
      bayarTarget: Number(row[8] || 0),
      pinjamTraktir: Number(row[9] || 0),
      hutang: Number(row[10] || 0),
      tabungan: Number(row[11] || 0),
      skill: Number(row[12] || 0),
      cadangan: Number(row[13] || 0),
      danaMsk: Number(row[14] || 0),
      danaKlr: Number(row[15] || 0),
      ovoMsk: Number(row[16] || 0),
      ovoKlr: Number(row[17] || 0),
      shopeeMsk: Number(row[18] || 0),
      shopeeKlr: Number(row[19] || 0),
      briMsk: Number(row[20] || 0),
      briKlr: Number(row[21] || 0),
      bpdMsk: Number(row[22] || 0),
      bpdKlr: Number(row[23] || 0),
      indraMsk: Number(row[24] || 0),
      seaMsk: Number(row[25] || 0),
      seaKlr: Number(row[26] || 0)
    });
  }
  return out;
}