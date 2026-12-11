// =====================================================================
// 👑 GLOBAL VARIABLE & SETTINGS (SSOT DARI IREAP JSON & SESSION HUB)
// =====================================================================
var IREAP_JSON_ID = "1sZ6bS23b6pUR2jKhnG_BhZ3eZBT-hA4B9eF63D2VS2o"; // ID Sheet Ireap JSON_YYMM
var COOKIE_SAKTI = "";
var HEADERS_TOPENG = {};

// =====================================================================
// 🔐 1️⃣ ADAPTER LOGIN (CADANGAN UNTUK UPDATE / PRICE UPDATE)
// =====================================================================
function loginCentratireap() {
  var sesi = Ireap_Session_Hub.ambilSesiValid();
  COOKIE_SAKTI = sesi.cookie;
  Object.assign(HEADERS_TOPENG, sesi.headers);
}

// =====================================================================
// 📦 2️⃣ AMBIL MASTER DATA BARANG DARI 'Ireap JSON_YYMM' ➡️ 'Data Barang'
// =====================================================================
function fetchMasterDataBarang() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var srcSS = SpreadsheetApp.openById(IREAP_JSON_ID);
  var srcSheet = srcSS.getSheetByName("article");
  if (!srcSheet) throw new Error("❌ Tab 'article' tidak ditemukan di Ireap JSON_YYMM!");

  var lastRow = srcSheet.getLastRow();
  if (lastRow < 2) throw new Error("❌ Tab 'article' di Ireap JSON_YYMM masih kosong!");

  // Ambil 17 kolom utama (A:Q = System ID s/d Cost), abaikan kolom R (aksi)
  var rawData = srcSheet.getRange(2, 1, lastRow - 1, 17).getValues();
  var finalData = rawData.filter(function(row) {
    return row[0] !== "" || row[1] !== "";
  });

  if (finalData.length === 0) throw new Error("❌ Data barang di tab 'article' kosong!");

  // Urutkan abjad berdasarkan Description (kolom index 2) biar identik dengan versi lama
  finalData.sort(function(a, b) {
    return (a[2] || "").toString().toLowerCase().localeCompare((b[2] || "").toString().toLowerCase());
  });

  var headers = [
    "System ID", "Item Code", "Description", "Category",
    "Normal Price (IDR)", "Promo Price (IDR)", "Wholesale Price (IDR)", "Wholesale Promo Price (IDR)",
    "Unit of Measure", "Min Stock", "Tax (%)", "Non Stock",
    "Unsellable", "Open Selling Price", "Status", "Last Update", "Cost"
  ];

  var sheet = ss.getSheetByName("Data Barang") || ss.insertSheet("Data Barang");
  sheet.clear();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  sheet.getRange(2, 1, finalData.length, headers.length).setValues(finalData);
  SpreadsheetApp.flush();

  return finalData.length;
}
// =====================================================================
// 🪡 3️⃣ AUTO COPAS + RESET QC + AUTO-CENTANG JALUR VIP 
// =====================================================================
function copasDataBarangKeSO() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetSource = ss.getSheetByName("Data Barang");
  var sheetTarget = ss.getSheetByName("SO");

  var lastRowSrc = sheetSource.getLastRow();
  if (lastRowSrc < 2) throw new Error("Tab 'Data Barang' masih kosong melompong!");

  var numRows = lastRowSrc - 1;

  var dataCode = sheetSource.getRange(2, 2, numRows, 1).getValues();
  var dataCat  = sheetSource.getRange(2, 4, numRows, 1).getValues();
  var dataDesc = sheetSource.getRange(2, 3, numRows, 1).getValues();
  var dataPrce = sheetSource.getRange(2, 5, numRows, 1).getValues();
  var dataCost = sheetSource.getRange(2, 17, numRows, 1).getValues();

  var lastRowSO = Math.max(2, sheetTarget.getLastRow());
  var lastColSO = Math.max(33, sheetTarget.getLastColumn()); 

  // Bersihkan sisa baris di bawah kalau SO kepanjangan
  if (lastRowSO > numRows + 1) {
    sheetTarget.getRange(numRows + 2, 1, lastRowSO - (numRows + 1), lastColSO).clearContent();
  }

  var targetRange = sheetTarget.getRange(2, 1, numRows, lastColSO);
  var values = targetRange.getValues();
  var formulas = targetRange.getFormulas(); 
  var headers = sheetTarget.getRange(1, 1, 1, lastColSO).getValues()[0];

  for (var r = 0; r < numRows; r++) {
    // 💥 EKSTRAKSI NAMA BARANG BIAR GAMPANG DI-SCAN
    var itemNameClean = (dataDesc[r][0] || "").toString().trim().toLowerCase();

    for (var c = 0; c < lastColSO; c++) {
      
      // PERISAI RUMUS (Abaikan kalau ada rumus)
      if (formulas[r][c] !== "") {
        values[r][c] = formulas[r][c]; 
        continue; 
      }

      // INJEKSI DATA MASTER
      if (c === 0) { values[r][c] = dataCode[r][0]; continue; } 
      if (c === 1) { values[r][c] = dataCat[r][0]; continue; }  
      if (c === 2) { values[r][c] = dataDesc[r][0]; continue; } 
      if (c === 20) { values[r][c] = dataPrce[r][0]; continue; }
      if (c === 30) { values[r][c] = dataCost[r][0]; continue; }

      // LOGIKA RESET DEFAULT
      var headName = (headers[c] || "").toString().toLowerCase().trim();

      if (headName === "# rq" || headName === "# q") {
        values[r][c] = 0; 
      } 
      else if (headName === "update manual") {
        // 💥 JALUR VIP: OTOMATIS CENTANG TRUE BUAT BARANG GAIB! (BEBAS DIKLIK MANUAL DI APPSHEET)
        if (itemNameClean === "belum ada barcode" || 
            itemNameClean === "topup (gross only)" || 
            itemNameClean === "ongkos kirim") {
          values[r][c] = true;
        } else {
          values[r][c] = false;
        }
      }
      else if (headName === "aman" || 
               headName === "dekat kadaluarsa / tidak layak display" || 
               headName === "kadaluarsa / rusak" || 
               headName === "salah input") {
        values[r][c] = false; 
      } 
      else {
        values[r][c] = ""; 
      }
    }
  }

  targetRange.setValues(values);
  SpreadsheetApp.flush(); 
}



// =====================================================================
// 🚀 4️⃣ TOMBOL IMPORT UTAMA
// =====================================================================
function IMPORT_MINGGUAN_SO() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  try {
    ss.toast("⏳ 1/3 Login ke server iREAP...", "IMPORT DATA", 5);
    loginCentratireap();

    ss.toast("📦 2/3 Mengambil Data Barang...", "IMPORT DATA", 15);
    var total = fetchMasterDataBarang();

    ss.toast("🪡 3/3 Injeksi Data, Proteksi Rumus & Reset QC...", "IMPORT DATA", 10);
    copasDataBarangKeSO(); 

    ui.alert("✅ SUKSES BRUTAL!\n\nMaster Data: " + total + " item sukses diimpor.\nBarang gaib udah otomatis kecentang 'Update Manual', dan si kuli tetep bisa ngeklik bebas di AppSheet!");
  } catch (err) {
    ui.alert("❌ GAGAL IMPORT!\n\nPenyebab: " + err.message);
  }
}
