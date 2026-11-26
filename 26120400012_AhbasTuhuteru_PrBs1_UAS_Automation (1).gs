/**
 * UAS SI104 - Otomatisasi Laporan Penjualan Multi-Outlet (PT Nusantara Boga Sejahtera)
 *
 * Cara pakai:
 * 1. Buka Google Sheets hasil Python -> Extensions -> Apps Script.
 * 2. Hapus isi Code.gs, tempel seluruh file ini, simpan, lalu muat ulang Sheets.
 * 3. Muncul menu "Laporan NBS". Klik tiap item (izinkan akses saat diminta pertama kali).
 *
 * Nama sheet yang dibuat Python: data_bersih, ringkasan_outlet, ringkasan_kategori,
 * ringkasan_bulan_outlet, top10_produk, hari_kerja_vs_ramai, harian.
 */

var WARNA_TERENDAH = '#f8b4b4';
var WARNA_NORMAL = '#ffffff';

/** Membuat custom menu setiap kali Sheets dibuka. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Laporan NBS')
    .addItem('1. Format angka ke Rupiah', 'formatRupiah')
    .addItem('2. Sorot outlet penjualan terendah', 'sorotOutletTerendah')
    .addItem('3. Tulis ringkasan eksekutif ke sheet baru', 'tulisRingkasanEksekutif')
    .addItem('4. Buat grafik dashboard', 'buatDashboard')
    .addSeparator()
    .addItem('Jalankan semua (1-4)', 'jalankanSemua')
    .addItem('Pasang trigger harian jam 07.00', 'pasangTriggerHarian')
    .addToUi();
}

/** Menjalankan keempat langkah berurutan. */
function jalankanSemua() {
  formatRupiah();
  sorotOutletTerendah();
  tulisRingkasanEksekutif();
  buatDashboard();
  SpreadsheetApp.getActive().toast('Semua langkah selesai.', 'Laporan NBS', 5);
}

/** Mengambil sheet berdasarkan nama; memberi pesan jelas bila tidak ada. */
function ambilSheet_(nama) {
  var sh = SpreadsheetApp.getActive().getSheetByName(nama);
  if (!sh) {
    throw new Error('Sheet "' + nama + '" tidak ditemukan. Jalankan dulu notebook Python.');
  }
  return sh;
}

/** Mencari nomor kolom (mulai 1) dari baris header; 0 bila tidak ada. */
function kolom_(sheet, namaKolom) {
  var header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  return header.indexOf(namaKolom) + 1;
}

/**
 * 1) Memformat kolom uang menjadi Rupiah (contoh: Rp 104.041.000).
 *    Lokal diatur ke Indonesia supaya pemisah ribuan berupa titik.
 */
function formatRupiah() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetLocale('id_ID');
  var FORMAT = '"Rp" #,##0';
  var kolomUang = ['penjualan', 'hpp', 'laba_kotor', 'harga_satuan', 'harga_beli',
                   'Depok', 'Bekasi', 'Tangerang', 'total', 'rata2_harian'];
  var sheetTarget = ['data_bersih', 'ringkasan_outlet', 'ringkasan_kategori',
                     'ringkasan_bulan_outlet', 'top10_produk', 'hari_kerja_vs_ramai', 'harian'];
  var jumlah = 0;

  sheetTarget.forEach(function (nama) {
    var sh = ss.getSheetByName(nama);
    if (!sh || sh.getLastRow() < 2) return;
    kolomUang.forEach(function (k) {
      var c = kolom_(sh, k);
      if (c > 0) {
        sh.getRange(2, c, sh.getLastRow() - 1, 1).setNumberFormat(FORMAT);
        jumlah++;
      }
    });
    // kolom persen
    ['margin_pct', 'kontribusi_pct'].forEach(function (k) {
      var c = kolom_(sh, k);
      if (c > 0) sh.getRange(2, c, sh.getLastRow() - 1, 1).setNumberFormat('0.00"%"');
    });
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#e2e8f0');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, sh.getLastColumn());
  });
  ss.toast(jumlah + ' kolom diformat ke Rupiah.', 'Format Rupiah', 5);
}

/** 2) Menyorot baris outlet dengan penjualan terendah (merah muda) dan menebalkan tulisannya. */
function sorotOutletTerendah() {
  var sh = ambilSheet_('ringkasan_outlet');
  var cPenjualan = kolom_(sh, 'penjualan');
  var cOutlet = kolom_(sh, 'outlet');
  var n = sh.getLastRow() - 1;
  var lebar = sh.getLastColumn();
  var data = sh.getRange(2, 1, n, lebar).getValues();

  var idxMin = 0;
  for (var i = 1; i < n; i++) {
    if (Number(data[i][cPenjualan - 1]) < Number(data[idxMin][cPenjualan - 1])) idxMin = i;
  }
  // reset dulu semua baris, lalu sorot yang terendah
  sh.getRange(2, 1, n, lebar).setBackground(WARNA_NORMAL).setFontWeight('normal');
  sh.getRange(idxMin + 2, 1, 1, lebar).setBackground(WARNA_TERENDAH).setFontWeight('bold');

  var nama = data[idxMin][cOutlet - 1];
  SpreadsheetApp.getActive().toast('Outlet terendah: ' + nama, 'Sorot outlet', 5);
}

/** 3) Menulis ringkasan eksekutif (teks + angka) ke sheet baru "ringkasan_eksekutif". */
function tulisRingkasanEksekutif() {
  var ss = SpreadsheetApp.getActive();
  var data = ambilSheet_('data_bersih');
  var n = data.getLastRow() - 1;
  var h = data.getRange(1, 1, 1, data.getLastColumn()).getValues()[0];
  var baris = data.getRange(2, 1, n, h.length).getValues();
  var iOutlet = h.indexOf('outlet'), iKat = h.indexOf('kategori');
  var iJual = h.indexOf('penjualan'), iLaba = h.indexOf('laba_kotor');

  var perOutlet = {}, perKategori = {}, totalJual = 0, totalLaba = 0;
  baris.forEach(function (r) {
    var j = Number(r[iJual]), l = Number(r[iLaba]);
    totalJual += j;
    totalLaba += l;
    perOutlet[r[iOutlet]] = (perOutlet[r[iOutlet]] || 0) + j;
    perKategori[r[iKat]] = (perKategori[r[iKat]] || 0) + j;
  });

  function maks_(o) { return Object.keys(o).sort(function (a, b) { return o[b] - o[a]; }); }
  var urutOutlet = maks_(perOutlet);
  var urutKategori = maks_(perKategori);
  var terendah = urutOutlet[urutOutlet.length - 1];

  var sh = ss.getSheetByName('ringkasan_eksekutif') || ss.insertSheet('ringkasan_eksekutif');
  sh.clear();
  var tampil = [
    ['Ringkasan Eksekutif - PT Nusantara Boga Sejahtera', ''],
    ['Dibuat otomatis oleh Apps Script', new Date()],
    ['', ''],
    ['Total penjualan', totalJual],
    ['Total laba kotor', totalLaba],
    ['Margin laba kotor (%)', totalJual ? totalLaba / totalJual : 0],
    ['Jumlah transaksi', n],
    ['Outlet penjualan tertinggi', urutOutlet[0] + ' (' + Math.round(perOutlet[urutOutlet[0]]).toLocaleString('id-ID') + ')'],
    ['Outlet penjualan terendah', terendah + ' (' + Math.round(perOutlet[terendah]).toLocaleString('id-ID') + ')'],
    ['Kategori penjualan terbesar', urutKategori[0] + ' (' + Math.round(perKategori[urutKategori[0]]).toLocaleString('id-ID') + ')']
  ];
  sh.getRange(1, 1, tampil.length, 2).setValues(tampil);
  sh.getRange('A1').setFontSize(14).setFontWeight('bold');
  sh.getRange('A4:A10').setFontWeight('bold');
  sh.getRange('B2').setNumberFormat('dd mmm yyyy HH:mm');
  sh.getRange('B4:B5').setNumberFormat('"Rp" #,##0');
  sh.getRange('B6').setNumberFormat('0.00%');
  sh.getRange('B7').setNumberFormat('#,##0');
  sh.getRange('B1:B10').setHorizontalAlignment('left');
  sh.setColumnWidth(1, 240);
  sh.setColumnWidth(2, 320);
  ss.setActiveSheet(sh);
  ss.toast('Sheet ringkasan_eksekutif diperbarui.', 'Ringkasan', 5);
}

/** 4) Membuat sheet "dashboard" berisi 3 grafik dari sheet ringkasan. */
function buatDashboard() {
  var ss = SpreadsheetApp.getActive();
  var shOutlet = ambilSheet_('ringkasan_outlet');
  var shKat = ambilSheet_('ringkasan_kategori');
  var shBulan = ambilSheet_('ringkasan_bulan_outlet');

  var dash = ss.getSheetByName('dashboard');
  if (dash) {
    dash.getCharts().forEach(function (c) { dash.removeChart(c); });
  } else {
    dash = ss.insertSheet('dashboard');
  }
  dash.getRange('A1').setValue('Dashboard Penjualan Q3 2026 - PT Nusantara Boga Sejahtera')
      .setFontSize(16).setFontWeight('bold');

  var cOutlet = kolom_(shOutlet, 'outlet'), cJualO = kolom_(shOutlet, 'penjualan');
  var nO = shOutlet.getLastRow();
  var grafik1 = dash.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(shOutlet.getRange(1, cOutlet, nO, 1))
    .addRange(shOutlet.getRange(1, cJualO, nO, 1))
    .setNumHeaders(1)
    .setOption('title', 'Penjualan per outlet (Rp)')
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { title: 'Outlet' })
    .setOption('vAxis', { title: 'Penjualan (Rp)', format: 'short' })
    .setPosition(3, 1, 0, 0).build();

  var cKat = kolom_(shKat, 'kategori'), cJualK = kolom_(shKat, 'penjualan');
  var nK = shKat.getLastRow();
  var grafik2 = dash.newChart().setChartType(Charts.ChartType.BAR)
    .addRange(shKat.getRange(1, cKat, nK, 1))
    .addRange(shKat.getRange(1, cJualK, nK, 1))
    .setNumHeaders(1)
    .setOption('title', 'Penjualan per kategori (Rp)')
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { title: 'Penjualan (Rp)', format: 'short' })
    .setPosition(3, 8, 0, 0).build();

  var nB = shBulan.getLastRow(), lB = shBulan.getLastColumn();
  var grafik3 = dash.newChart().setChartType(Charts.ChartType.LINE)
    .addRange(shBulan.getRange(1, 1, nB, lB))
    .setNumHeaders(1)
    .setOption('title', 'Tren penjualan bulanan per outlet (Rp)')
    .setOption('hAxis', { title: 'Bulan' })
    .setOption('vAxis', { title: 'Penjualan (Rp)', format: 'short' })
    .setOption('legend', { position: 'bottom' })
    .setPosition(24, 1, 0, 0).build();

  dash.insertChart(grafik1);
  dash.insertChart(grafik2);
  dash.insertChart(grafik3);
  ss.setActiveSheet(dash);
  ss.toast('Dashboard dibuat dengan 3 grafik.', 'Dashboard', 5);
}

/** Memasang trigger agar ringkasan dan dashboard diperbarui otomatis setiap pagi. */
function pasangTriggerHarian() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'jalankanSemua') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('jalankanSemua').timeBased().everyDays(1).atHour(7).create();
  SpreadsheetApp.getActive().toast('Trigger harian jam 07.00 terpasang.', 'Trigger', 5);
}
