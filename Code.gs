const SHEET_NAME = 'Transaksi';
const HEADERS = ['ID', 'Tanggal', 'Jenis', 'Kategori', 'Nominal', 'Metode', 'Catatan'];

// Fungsi otomatis mengecek dan membuat sheet + header jika belum ada
function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // Hapus Sheet1 bawaan jika masih kosong dan bukan satu-satunya sheet
    const defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
      ss.deleteSheet(defaultSheet);
    }
  }
  
  // Jika baris pertama kosong, buat header otomatis dan rapikan tampilannya
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#1e293b');
    headerRange.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  
  return sheet;
}

function doGet(e) {
  try {
    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();
    
    if (lastRow <= 1) {
      return createJsonResponse({ status: 'success', data: [] });
    }
    
    const data = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    const transactions = data.map(row => ({
      id: String(row[0]),
      tanggal: formatDateString(row[1]),
      jenis: String(row[2]),
      kategori: String(row[3]),
      nominal: Number(row[4]) || 0,
      metode: String(row[5] || 'Tunai'),
      catatan: String(row[6] || '')
    })).filter(item => item.id !== '');

    // Urutkan dari tanggal terbaru
    transactions.sort((a, b) => new Date(b.tanggal) - new Date(a.tanggal));
    
    return createJsonResponse({ status: 'success', data: transactions });
  } catch (err) {
    return createJsonResponse({ status: 'error', message: err.toString() });
  }
}

function doPost(e) {
  try {
    const sheet = getOrCreateSheet();
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action || 'create';

    if (action === 'create') {
      const id = 'TRX-' + new Date().getTime();
      const rowData = [
        id,
        payload.tanggal,
        payload.jenis,
        payload.kategori,
        Number(payload.nominal),
        payload.metode || 'Tunai',
        payload.catatan || ''
      ];
      sheet.appendRow(rowData);
      
      // Format kolom nominal menjadi angka ribuan
      const newRow = sheet.getLastRow();
      sheet.getRange(newRow, 5).setNumberFormat('#,##0');
      
      return createJsonResponse({ status: 'success', message: 'Transaksi tersimpan', id: id });
    } 
    
    if (action === 'delete') {
      const targetId = String(payload.id);
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0]) === targetId) {
            sheet.deleteRow(i + 2);
            return createJsonResponse({ status: 'success', message: 'Transaksi dihapus' });
          }
        }
      }
      return createJsonResponse({ status: 'error', message: 'Data tidak ditemukan' });
    }

    return createJsonResponse({ status: 'error', message: 'Aksi tidak valid' });
  } catch (err) {
    return createJsonResponse({ status: 'error', message: err.toString() });
  }
}

function formatDateString(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const tz = Session.getScriptTimeZone();
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val).split('T')[0];
}

function createJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}