// =====================================================================
// ⏰ FUNGSI KHUSUS TRIGGER TENGAH MALAM (HEADLESS / TANPA POP-UP UI)
// =====================================================================
function TRIGGER_MIDNIGHT_SYNC_HARGA() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  try {
    Logger.log("⏰ [MIDNIGHT TRIGGER] Memulai sync otomatis jam 00:00...");
    
    // 1. Login & Scrape iREAP
    loginCentratireap();
    var totalMaster = fetchMasterDataBarang();
    
    // 2. Eksekusi Sync Pintar Anti-Geser (Item baru nempel di bawah Ongkos Kirim)
    var hasil = copasSyncAntiGeser();
    
    Logger.log("✅ [BERHASIL] Total Master: " + totalMaster + " | Terupdate: " + hasil.updated + " | Produk Baru: " + hasil.appended);
  } catch (err) {
    Logger.log("❌ [GAGAL TRIGGER] Error: " + err.message);
  }
}
