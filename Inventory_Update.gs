// =====================================================================
// 🟢 JALUR A: SYNC HARGA & ITEM BARU (AMANKAN AUDIT FISIK TYA!)
// =====================================================================
function SYNC_HARGA_DAN_ITEM_BARU_MIDWEEK() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  
  try {
    // 1. Scrape Ulang dari Server iREAP
    ss.toast("⏳ 1/3 Login ke server iREAP...", "SYNC HARGA", 5);
    loginCentratireap();
    
    ss.toast("📦 2/3 Mengambil data harga terbaru dari iREAP...", "SYNC HARGA", 15);
    var totalMaster = fetchMasterDataBarang();
    
    // 2. Eksekusi Sync Pintar Anti-Geser ke Tab SO
    ss.toast("🪡 3/3 Memperbarui harga & mendeteksi produk baru...", "SYNC HARGA", 10);
    var hasil = copasSyncAntiGeser();
    
    ui.alert(
      "✅ SINKRONISASI HARGA BERHASIL!\n\n" +
      "• Total Item di Master iREAP: " + totalMaster + "\n" +
      "• Harga & Cost Terupdate: " + hasil.updated + " item\n" +
      "• Produk Baru Ditemukan: " + hasil.appended + " item (ditambah ke baris paling bawah)\n\n" +
      "🛡️ Seluruh data fisik RQ, Q, dan QC Tya tetap aman 100% tanpa geser!"
    );
  } catch (err) {
    ui.alert("❌ GAGAL SYNC!\n\nPenyebab: " + err.message);
  }
}

// ---------------------------------------------------------------------
// ⚙️ MESIN SYNC ANTI-GESER (HANYA TIMPA HARGA & APPEND PRODUK BARU)
// ---------------------------------------------------------------------
function copasSyncAntiGeser() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetSO = ss.getSheetByName("SO");
  var sheetDB = ss.getSheetByName("Data Barang");
  
  if (!sheetSO || !sheetDB) throw new Error("Tab 'SO' atau 'Data Barang' tidak ditemukan!");

  var lastRowSO = sheetSO.getLastRow();
  var lastColSO = sheetSO.getLastColumn();
  var headersSO = sheetSO.getRange(1, 1, 1, lastColSO).getValues()[0];

  // Deteksi kolom dinamis di tab SO (Bebas dari jebolan hardcode index!)
  var colItemCode = headersSO.indexOf("Item Code") + 1;
  var colCat      = headersSO.indexOf("Category") + 1;
  var colDesc     = headersSO.indexOf("Description") + 1;
  var colPrice    = headersSO.indexOf("Normal Price (IDR)") + 1;
  var colCost     = headersSO.findIndex(h => /cost/i.test(h)) + 1;
  var colAman     = headersSO.indexOf("Aman") + 1;
  var colInstruksi= headersSO.indexOf("Instruksi") + 1;

  if (colItemCode === 0) throw new Error("Kolom 'Item Code' tidak ditemukan di tab SO!");
  if (colPrice === 0)    throw new Error("Kolom 'Normal Price (IDR)' tidak ditemukan di tab SO!");

  // 1. Petakan baris tiap Item Code yang sudah ada di tab SO
  var mapRowSO = new Map();
  if (lastRowSO >= 2) {
    var codesSO = sheetSO.getRange(2, colItemCode, lastRowSO - 1, 1).getValues();
    for (var r = 0; r < codesSO.length; r++) {
      var c = (codesSO[r][0] || "").toString().trim();
      if (c) mapRowSO.set(c, r + 2); // Simpan nomor baris spreadsheet
    }
  }

  // 2. Baca data dari tab Data Barang (Hasil Scrape iREAP)
  // Col B=Item Code(idx 1), Col C=Desc(idx 2), Col D=Category(idx 3), Col E=Price(idx 4), Col Q=Cost(idx 16)
  var dbValues = sheetDB.getDataRange().getValues();
  if (dbValues.length < 2) throw new Error("Tab Data Barang kosong!");

  var countUpdated = 0;
  var newRowsToAppend = [];

  for (var i = 1; i < dbValues.length; i++) {
    var itemCode = (dbValues[i][1] || "").toString().trim();
    if (!itemCode) continue;

    var desc     = dbValues[i][2];
    var category = dbValues[i][3];
    var price    = dbValues[i][4];
    var cost     = dbValues[i][16];

    if (mapRowSO.has(itemCode)) {
      // 🟢 BARANG LAMA: Update HANYA harga, cost, dan nama di baris aslinya!
      var targetRow = mapRowSO.get(itemCode);
      if (colPrice > 0) sheetSO.getRange(targetRow, colPrice).setValue(price);
      if (colCost > 0)  sheetSO.getRange(targetRow, colCost).setValue(cost);
      if (colDesc > 0)  sheetSO.getRange(targetRow, colDesc).setValue(desc);
      if (colCat > 0)   sheetSO.getRange(targetRow, colCat).setValue(category);
      countUpdated++;
    } else {
      // 🟡 BARANG BARU: Siapkan baris baru untuk di-append ke baris paling bawah tab SO
      var newRow = new Array(lastColSO).fill("");
      newRow[colItemCode - 1] = itemCode;
      if (colCat > 0)       newRow[colCat - 1] = category;
      if (colDesc > 0)      newRow[colDesc - 1] = desc;
      if (colPrice > 0)     newRow[colPrice - 1] = price;
      if (colCost > 0)      newRow[colCost - 1] = cost;
      if (colAman > 0)      newRow[colAman - 1] = false; // Default QC
      if (colInstruksi > 0) newRow[colInstruksi - 1] = "";

      newRowsToAppend.push(newRow);
    }
  }

  // 3. Deteksi baris terakhir yang BENAR-BENAR ada Item Code-nya (Biar gak ketipu rumus kosong!)
  var colACodes = sheetSO.getRange(1, colItemCode, sheetSO.getMaxRows(), 1).getValues();
  var realLastRow = 1;
  for (var k = colACodes.length - 1; k >= 0; k--) {
    if (colACodes[k][0] !== "" && colACodes[k][0] !== null && colACodes[k][0] !== undefined) {
      realLastRow = k + 1; // Ketemu baris 839 (Ongkos Kirim)!
      break;
    }
  }

  // 4. Jika ada produk baru, tempel LANGSUNG di bawah Item Code terakhir
  if (newRowsToAppend.length > 0) {
    var startRow = realLastRow + 1; // Mulai dari baris 840!
    var targetRange = sheetSO.getRange(startRow, 1, newRowsToAppend.length, lastColSO);
    var existingFormulas = targetRange.getFormulas();

    // 🛡️ AMANKAN FORMULA: Kalau di baris itu sudah ada rumus (misal rumus QS di kolom AD), pertahankan!
    for (var r = 0; r < newRowsToAppend.length; r++) {
      for (var c = 0; c < lastColSO; c++) {
        if (newRowsToAppend[r][c] === "" && existingFormulas[r] && existingFormulas[r][c] !== "") {
          newRowsToAppend[r][c] = existingFormulas[r][c];
        }
      }
    }

    targetRange.setValues(newRowsToAppend);
  }

  SpreadsheetApp.flush();
  return { updated: countUpdated, appended: newRowsToAppend.length };
}
