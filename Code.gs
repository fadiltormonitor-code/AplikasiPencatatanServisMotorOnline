function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];
  const data = sheet.getDataRange().getValues();
  const headers = data.shift();
  
  const jsonResponse = data.map(row => {
    let obj = {};
    headers.forEach((header, i) => { 
      obj[header.toString().trim()] = row[i]; 
    });
    return obj;
  });

  return ContentService.createTextOutput(JSON.stringify(jsonResponse))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheets()[0];
    const data = JSON.parse(e.postData.contents);
    
    // Pastikan urutan kolom di Spreadsheet Anda: 
    // A: Nama Pelanggan, B: Jenis Motor, C: Keluhan, D: Tindakan, E: Biaya, F: Tanggal
    sheet.appendRow([
      data.nama,
      data.motor,
      data.keluhan,
      data.tindakan,
      data.biaya,
      data.tanggal
    ]);
    
    return ContentService.createTextOutput("Success")
      .setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    return ContentService.createTextOutput("Error: " + err)
      .setMimeType(ContentService.MimeType.TEXT);
  }
}

// Tambahan untuk menangani permintaan dari browser
function doOptions(e) {
  return ContentService.createTextOutput("")
    .setMimeType(ContentService.MimeType.TEXT);
}
