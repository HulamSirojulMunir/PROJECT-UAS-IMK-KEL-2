// 1. Fungsi untuk menampilkan halaman web utama & memproses URL Parameter
function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Index');
  
  var isAdmin = false;
  if (e && e.parameter && e.parameter.page) {
    if (e.parameter.page.trim().toLowerCase() === 'admin') {
      isAdmin = true;
    }
  }
  
  template.roleAdmin = isAdmin; 

  return template.evaluate()
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setTitle(isAdmin ? 'NERA.Cafe - Dashboard Admin' : 'NERA.Cafe - Pesan Instan');
}

// 2. Fungsi Ambil Data Menu dari Google Sheets untuk ditampilkan di Web
function getMenuData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Menu");
  if (!sheet) return [];
  
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  var headers = data[0].map(function(h) { return String(h).trim(); });
  var rows = data.slice(1);
  
  return rows.map(function(row) {
    var obj = {};
    headers.forEach(function(header, i) { 
      obj[header] = row[i] !== undefined ? row[i] : ""; 
    });
    return obj;
  });
}

// 3. Fungsi Ambil Data Transaksi (Untuk Fitur Riwayat & Admin Laporan)
function getTransaksiData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Transaksi");
  if (!sheet) return [];
  
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  var headers = data[0].map(function(h) { return String(h).trim(); });
  var rows = data.slice(1);
  
  return rows.map(function(row) {
    var obj = {};
    headers.forEach(function(header, i) { 
      if(row[i] instanceof Date) {
        obj[header] = Utilities.formatDate(row[i], Session.getScriptTimeZone(), "dd-MM-yyyy HH:mm");
      } else {
        obj[header] = row[i] !== undefined ? row[i] : ""; 
      }
    });
    return obj;
  }).reverse();
}

// 4. ROMBAK TOTAL: Fungsi Simpan Banyak Pesanan Sekaligus dari Keranjang Belanja
function prosesPesananLangsung(data) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetMenu = ss.getSheetByName("Menu");
    var sheetTransaksi = ss.getSheetByName("Transaksi");
    
    var menuData = sheetMenu.getDataRange().getValues();
    var headers = menuData[0].map(function(h) { return String(h).trim().toLowerCase(); });
    
    var idxNamaMenu = headers.indexOf("nama menu");
    var idxStok = headers.indexOf("stok");
    
    if (idxNamaMenu === -1 || idxStok === -1) {
      return { sukses: false, pesan: "Struktur kolom 'Nama Menu' atau 'Stok' di Sheets salah!" };
    }
    
    // data.items adalah array berisi list belanjaan dari keranjang HTML
    var listBelanjaan = data.items; 
    if (!listBelanjaan || listBelanjaan.length === 0) {
      return { sukses: false, pesan: "Keranjang belanja kamu kosong!" };
    }
    
    // LANGKAH 1: Validasi Cek Stok Semua Item Terlebih Dahulu (Gak Boleh Ada yang Bocor)
    for (var k = 0; k < listBelanjaan.length; k++) {
      var itemAkanDibeli = listBelanjaan[k];
      var namaWeb = String(itemAkanDibeli.nama).trim().toLowerCase();
      var qtyBeli = Number(itemAkanDibeli.qty) || 1;
      
      var ketemuMenu = false;
      for (var i = 1; i < menuData.length; i++) {
        var namaSheet = String(menuData[i][idxNamaMenu]).trim().toLowerCase();
        if (namaSheet === namaWeb) {
          ketemuMenu = true;
          var stokSekarang = Number(menuData[i][idxStok]) || 0;
          if (stokSekarang < qtyBeli) {
            return { sukses: false, pesan: "Maaf, stok [" + itemAkanDibeli.nama + "] sisa " + stokSekarang + ". Tidak cukup!" };
          }
          break;
        }
      }
      if (!ketemuMenu) {
        return { sukses: false, pesan: "Menu [" + itemAkanDibeli.nama + "] tidak ditemukan di Sheets!" };
      }
    }
    
    // LANGKAH 2: Potong Stok di Sheet Menu Secara Dinamis
    for (var k = 0; k < listBelanjaan.length; k++) {
      var itemAkanDibeli = listBelanjaan[k];
      var namaWeb = String(itemAkanDibeli.nama).trim().toLowerCase();
      var qtyBeli = Number(itemAkanDibeli.qty) || 1;
      
      for (var i = 1; i < menuData.length; i++) {
        var namaSheet = String(menuData[i][idxNamaMenu]).trim().toLowerCase();
        if (namaSheet === namaWeb) {
          var stokSekarang = Number(menuData[i][idxStok]) || 0;
          // Kurangi stok sesuai jumlah yang dibeli pelanggan
          sheetMenu.getRange(i + 1, idxStok + 1).setValue(stokSekarang - qtyBeli);
          break;
        }
      }
    }
    
    // LANGKAH 3: Gabungkan Teks Menu & Hitung Total Harga Bersih
    var teksRingkasanMenu = [];
    var totalHargaSemua = 0;
    
    listBelanjaan.forEach(function(item) {
      teksRingkasanMenu.push(item.qty + "x " + item.nama);
      var hargaBersih = Number(String(item.harga).replace(/[^0-9]/g, '')) || 0;
      totalHargaSemua += (hargaBersih * item.qty);
    });
    
    var stringGabunganMenu = teksRingkasanMenu.join(", "); // Hasilnya: "2x Americano, 1x Fries"
    
    // LANGKAH 4: Masukkan Data ke Sheet Transaksi
    sheetTransaksi.appendRow([
      new Date(),
      data.nama,
      stringGabunganMenu,
      totalHargaSemua, 
      data.tipe,          
      data.waktuAmbil,     
      data.metodeBayar,
      "Selesai"            
    ]);
    
    return { sukses: true, pesan: "Semua pesanan berhasil dicatat!" };
  } catch(err) {
    return { sukses: false, pesan: "Error Backend: " + err.message };
  }
}

// 5. Fungsi Admin: Edit Menu & Stok langsung dari Web
function updateMenuStok(idMenu, hargaBaru, stokBaru) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Menu");
  var menuData = sheet.getDataRange().getValues();
  var headers = menuData[0].map(function(h) { return String(h).trim().toLowerCase(); });
  
  var idxId = headers.indexOf("id");
  var idxHarga = headers.indexOf("harga");
  var idxStok = headers.indexOf("stok");
  
  if (idxId === -1 || idxHarga === -1 || idxStok === -1) {
    return "Struktur kolom ID/Harga/Stok di Sheets tidak sesuai.";
  }
  
  for (var i = 1; i < menuData.length; i++) {
    if (String(menuData[i][idxId]).trim() == String(idMenu).trim()) {
      sheet.getRange(i + 1, idxHarga + 1).setValue(Number(hargaBaru) || 0);
      sheet.getRange(i + 1, idxStok + 1).setValue(Number(stokBaru) || 0);
      return "Menu berhasil diperbarui!";
    }
  }
  return "Menu gagal diperbarui. ID tidak cocok.";
}