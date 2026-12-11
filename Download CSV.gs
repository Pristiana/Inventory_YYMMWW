function doGet(e) {
  try {
    // 1. Ambil parameter sheets dari URL
    const sheetsParam = e.parameter.sheets || e.parameter.sheet;
    if (!sheetsParam) {
      return ContentService.createTextOutput("❌ Error: Parameter 'sheets' wajib diisi!").setMimeType(ContentService.MimeType.TEXT);
    }

    // 2. Folder Target di Google Drive
    const FOLDER_ID = "1NcBCmrtwwI-sdQvmUeqJux0tJnBPNDHg";
    const targetFolder = DriveApp.getFolderById(FOLDER_ID);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 3. Hitung Otomatis Kode Cabang & Kalender Senin-Minggu (YYMMW#)
    const cabang = "3"; // Kode Cabang Emba 3
    const now = new Date();
    
    // Format YY & MM (WIB)
    const yy = Utilities.formatDate(now, "Asia/Jakarta", "yy");
    const mm = Utilities.formatDate(now, "Asia/Jakarta", "MM");
    
    // Hitung Minggu ke-berapa dalam bulan berjalan (Senin -> Minggu)
    const weekNum = getWeekSOEmba(now);
    
    // Format Prefix Baku: "Inventory 3_2609W3"
    const filePrefix = `Inventory ${cabang}_${yy}${mm}W${weekNum}`;

    // 4. Proses Ekspor Tiap Sheet
    const targetList = sheetsParam.split(",").map(s => s.trim());
    let results = [];

    targetList.forEach(sheetName => {
      const sheet = ss.getSheetByName(sheetName);
      if (sheet) {
        const data = sheet.getDataRange().getValues();
        if (data.length > 1) {
          let csvContent = data.map(row => {
  return row.map(cell => {
    if (cell === null || cell === undefined) return "";
    
    // 1. Ambil nilai asli dalam bentuk string tanpa spasi berlebih
    let str = cell.toString().trim();
    
    // 2. Cegah pemotongan Leading Zero (Barcode/Item Code berawalan 0)
    // Contoh: "01234" atau "08999..." -> Tetap string utuh, jangan di-cast ke number!
    if (/^0\d+/.test(str)) {
      // Jika barcode tidak mengandung karakter sensitif, keluarkan apa adanya tanpa kutip
      return str.includes(",") || str.includes('"') || str.includes("\n") || str.includes("\r")
        ? `"${str.replace(/"/g, '""')}"`
        : str;
    }
    
    // 3. Jika cell tipe aslinya number murni dari spreadsheet
    if (typeof cell === "number") {
      return cell;
    }
    
    // 4. Jika teks berupa angka desimal / integer biasa (misal "15000", "0", "4.5")
    if (!isNaN(str) && str !== "") {
      return str;
    }
    
    // 5. Teks normal: bungkus tanda kutip HANYA JIKA ada koma, petik, atau enter
    if (str.includes(",") || str.includes('"') || str.includes("\n") || str.includes("\r")) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    
    // 6. Teks biasa polos tanpa kutip
    return str;
  }).join(",");
}).join("\r\n");

          // Nama File Rapi: "Inventory 3_2609W3 - 1A_Penerimaan_Buah.csv"
          const fileName = `${filePrefix} - ${sheetName}.csv`;

          // Timpa file lama jika nama sama
          const existing = targetFolder.getFilesByName(fileName);
          while (existing.hasNext()) {
            existing.next().setTrashed(true);
          }

          targetFolder.createFile(fileName, csvContent, MimeType.CSV);
          results.push(fileName);
        }
      }
    });

    return ContentService.createTextOutput("✅ SUKSES: " + results.length + " file CSV siap impor POS:\n- " + results.join("\n- "))
      .setMimeType(ContentService.MimeType.TEXT);

  } catch (err) {
    return ContentService.createTextOutput("❌ ERROR: " + err.message)
      .setMimeType(ContentService.MimeType.TEXT);
  }
}

// Penentu Minggu Khusus Siklus SO Toko Emba (W1 = Senin Pertama Penuh)
function getWeekSOEmba(date) {
  const d = new Date(date);
  const day = d.getDate();
  
  // Cari tanggal Senin pertama di bulan ini
  const firstDay = new Date(d.getFullYear(), d.getMonth(), 1);
  const dayOfWeek = (firstDay.getDay() === 0) ? 7 : firstDay.getDay(); // 1=Senin..7=Minggu
  const firstMonday = (dayOfWeek === 1) ? 1 : (9 - dayOfWeek);
  
  // Tanggal 1 s.d sebelum Senin pertama (Masa gajian tgl 4 & transisi)
  if (day < firstMonday) {
    return "0"; 
  }
  
  // Hitung siklus 7 hari penuh SO dari Senin pertama
  return Math.floor((day - firstMonday) / 7) + 1;
}
