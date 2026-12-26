window.ExcelAcademyData = window.ExcelAcademyData || {};

window.ExcelAcademyData.ribbonTabs = [
  {
    id: 'file',
    name: 'File',
    tagline: 'Kelola dokumen, cetak PDF, proteksi file & pengaturan Excel',
    groups: [
      {
        name: 'Manajemen File & Ekspor',
        commands: [
          { icon: '📄', name: 'New / Open', shortcut: 'Ctrl+N / Ctrl+O', desc: 'Membuat workbook baru, memakai template siap pakai, atau membuka file Excel yang ada.', officeUse: 'Membuka template invoice, budget, atau laporan bulanan.' },
          { icon: '💾', name: 'Save / Save As', shortcut: 'Ctrl+S / F12', desc: 'Menyimpan file sebagai .xlsx, .xlsm (Macro), .csv (data mentah), atau langsung ekspor ke .pdf.', officeUse: 'Mengirim laporan versi PDF rapi ke klien atau atasan.' },
          { icon: '🖨️', name: 'Print', shortcut: 'Ctrl+P', desc: 'Pratinjau cetak, atur printer, orientasi kertas, serta Fit All Columns on One Page.', officeUse: 'Mengecek hasil halaman sebelum cetak fisik atau Save as PDF.' },
          { icon: '🔒', name: 'Info → Protect Workbook', shortcut: '-', desc: 'Mengunci file dengan password buka (Encrypt with Password) dan melihat riwayat versi.', officeUse: 'Mengamankan file gaji karyawan (Payroll) yang bersifat rahasia.' },
          { icon: '⚙️', name: 'Options', shortcut: '-', desc: 'Mengatur Quick Access Toolbar, mengaktifkan tab Developer, dan pengaturan formula/bahasa.', officeUse: 'Memunculkan tab Developer atau mengubah arah tombol Enter.' }
        ]
      }
    ]
  },
  {
    id: 'home',
    name: 'Home',
    tagline: 'Tab paling sering dipakai: salin, font, perataan, format angka & tabel',
    groups: [
      {
        name: 'Clipboard',
        commands: [
          { icon: '📋', name: 'Paste Special (Values / Transpose)', shortcut: 'Ctrl+Alt+V', desc: 'Menempelkan hanya angka hasil rumus (Values), formatnya saja, atau memutar baris jadi kolom (Transpose).', officeUse: 'Wajib dipakai saat mengirim laporan agar rumus tidak ikut berubah atau error.' },
          { icon: '🖌️', name: 'Format Painter', shortcut: 'Ctrl+Shift+C/V', desc: 'Menyalin seluruh gaya tampilan (warna, font, border, format Rp) dari satu sel ke sel lain.', officeUse: 'Merapikan tabel laporan baru dalam sekali sapu.' }
        ]
      },
      {
        name: 'Font & Alignment',
        commands: [
          { icon: '🔤', name: 'Font, Fill & Borders', shortcut: 'Ctrl+B / Ctrl+1', desc: 'Mengatur jenis huruf, warna latar sel, dan garis tepi tabel (All Borders / Outside Borders).', officeUse: 'Membuat header tabel tegas dan membedakan baris total.' },
          { icon: '↩️', name: 'Wrap Text', shortcut: 'Alt+H+W', desc: 'Melipat teks panjang ke baris bawah di dalam sel yang sama agar tidak terpotong.', officeUse: 'Untuk kolom Keterangan, Alamat, atau Judul Kolom panjang.' },
          { icon: '↔️', name: 'Merge & Center', shortcut: 'Alt+H+M+C', desc: 'Menggabungkan beberapa sel menjadi satu dan meratakannya di tengah.', officeUse: 'Hanya untuk judul besar paling atas laporan! JANGAN dipakai di tabel data yang akan di-Pivot.' }
        ]
      },
      {
        name: 'Number (Format Angka)',
        commands: [
          { icon: '💰', name: 'Accounting / Currency (Rp)', shortcut: 'Ctrl+Shift+4', desc: 'Menampilkan simbol mata uang dan pemisah ribuan tanpa merusak nilai angka aslinya.', officeUse: 'Kolom Harga, Omzet, Biaya, dan Gaji.' },
          { icon: '%', name: 'Percent Style & Comma', shortcut: 'Ctrl+Shift+5', desc: 'Mengubah desimal 0.25 menjadi 25%, serta memberi pemisah ribuan rapi.', officeUse: 'Menampilkan persentase pencapaian target dan diskon.' },
          { icon: '.00', name: 'Increase / Decrease Decimal', shortcut: '-', desc: 'Menambah atau mengurangi jumlah angka di belakang koma pada tampilan sel.', officeUse: 'Merapikan rata-rata nilai atau persentase.' }
        ]
      },
      {
        name: 'Styles, Cells & Editing',
        commands: [
          { icon: '🚦', name: 'Conditional Formatting', shortcut: 'Alt+H+L', desc: 'Mewarnai sel otomatis berdasarkan syarat (nilai < target, stok kritis, data duplikat, Data Bars).', officeUse: 'Mendeteksi invoice jatuh tempo, stok menipis, dan nomor ganda.' },
          { icon: '📊', name: 'Format as Table', shortcut: 'Ctrl+T', desc: 'Mengubah range biasa menjadi Excel Table dinamis lengkap dengan filter & warna selang-seling.', officeUse: 'Standar terbaik sebelum membuat rumus rekap atau PivotTable.' },
          { icon: '➕', name: 'Insert / Delete / Format', shortcut: 'Ctrl+Shift++', desc: 'Menambah atau menghapus baris/kolom/sheet, serta AutoFit Column Width.', officeUse: 'Melebarkan kolom yang muncul tanda #### secara otomatis.' },
          { icon: 'Σ', name: 'AutoSum & Clear', shortcut: 'Alt+=', desc: 'Menjumlahkan otomatis dan menghapus isi/format sel (Clear Formats / Clear All).', officeUse: 'Menjumlahkan kolom total dalam 1 detik.' },
          { icon: '🔍', name: 'Find & Select (Go To Special)', shortcut: 'Ctrl+F / Ctrl+H', desc: 'Mencari & mengganti teks massal (Find & Replace), atau memilih semua sel kosong (Blanks) sekaligus.', officeUse: 'Mengisi sel kosong massal atau memperbaiki typo ratusan baris.' }
        ]
      }
    ]
  },
  {
    id: 'insert',
    name: 'Insert',
    tagline: 'Membuat PivotTable, Grafik, Slicer, Gambar & Simbol',
    groups: [
      {
        name: 'Tables & Charts',
        commands: [
          { icon: '🧮', name: 'PivotTable', shortcut: 'Alt+N+V', desc: 'Meringkas ribuan baris data transaksi menjadi tabel rekap interaktif tanpa rumus manual.', officeUse: 'Laporan penjualan bulanan per cabang/produk untuk manajer.' },
          { icon: '📈', name: 'Charts (Column, Line, Bar, Pie)', shortcut: 'Alt+F1 / F11', desc: 'Mengubah angka tabel menjadi grafik visual (batang, garis tren, lingkaran).', officeUse: 'Presentasi performa penjualan, tren cashflow, dan komposisi biaya.' },
          { icon: '📉', name: 'Sparklines', shortcut: '-', desc: 'Grafik mini (garis/batang) yang muat di dalam 1 sel tunggal di samping baris angka.', officeUse: 'Menunjukkan tren bulanan tiap sales langsung di samping namanya.' }
        ]
      },
      {
        name: 'Filters, Links & Text',
        commands: [
          { icon: '🎛️', name: 'Slicer & Timeline', shortcut: '-', desc: 'Tombol filter interaktif untuk PivotTable dan Excel Table, serta filter rentang tanggal.', officeUse: 'Membuat Dashboard manajemen yang bisa diklik-klik.' },
          { icon: '🔗', name: 'Link (Hyperlink)', shortcut: 'Ctrl+K', desc: 'Menghubungkan sel ke sheet lain, file dokumen PDF, atau website.', officeUse: 'Membuat halaman Daftar Isi Dashboard agar mudah lompat antar sheet.' },
          { icon: '📑', name: 'Header & Footer', shortcut: '-', desc: 'Menambahkan nomor halaman, tanggal cetak, atau logo di bagian atas/bawah halaman print.', officeUse: 'Menampilkan "Halaman 1 dari 5" pada laporan resmi.' }
        ]
      }
    ]
  },
  {
    id: 'pagelayout',
    name: 'Page Layout',
    tagline: 'Mengatur ukuran kertas, margin, orientasi & Print Titles',
    groups: [
      {
        name: 'Page Setup & Scale to Fit',
        commands: [
          { icon: '📐', name: 'Margins & Orientation', shortcut: '-', desc: 'Mengatur batas tepi kertas (Normal/Narrow) dan arah kertas (Portrait tegak / Landscape melebar).', officeUse: 'Pilih Landscape + Narrow jika tabel memiliki banyak kolom.' },
          { icon: '📃', name: 'Size (A4 / Letter)', shortcut: '-', desc: 'Menentukan ukuran kertas standar cetak kantor (umumnya A4 di Indonesia).', officeUse: 'Menghindari layout bergeser saat dicetak di printer kantor.' },
          { icon: '✂️', name: 'Print Area', shortcut: '-', desc: 'Menentukan hanya area sel tertentu saja yang dicetak, mengabaikan coretan/hitungan di samping.', officeUse: 'Mencetak bagian invoice saja tanpa kolom catatan internal.' },
          { icon: '🔁', name: 'Print Titles', shortcut: '-', desc: 'Mengulang baris judul kolom (Rows to repeat at top) secara otomatis di setiap halaman cetak.', officeUse: 'Laporan ratusan baris tetap punya judul kolom di tiap lembar PDF.' },
          { icon: '📏', name: 'Scale to Fit (Width: 1 Page)', shortcut: '-', desc: 'Mengecilkan skala otomatis agar semua kolom pas dalam 1 lembar lebar kertas.', officeUse: 'Solusi paling ampuh agar tabel tidak terpotong ke halaman samping.' }
        ]
      }
    ]
  },
  {
    id: 'formulas',
    name: 'Formulas',
    tagline: 'Pustaka fungsi, Name Manager & alat melacak error rumus',
    groups: [
      {
        name: 'Function Library & Defined Names',
        commands: [
          { icon: 'fx', name: 'Insert Function & Categories', shortcut: 'Shift+F3', desc: 'Menjelajahi semua fungsi berdasarkan kategori: Financial, Logical, Text, Date & Time, Lookup.', officeUse: 'Mencari rumus yang lupa namanya beserta panduan tiap argumen.' },
          { icon: '🏷️', name: 'Name Manager', shortcut: 'Ctrl+F3', desc: 'Memberi nama khusus pada suatu range (misal: Daftar_Harga) agar rumus lebih mudah dibaca.', officeUse: 'Membuat rumus VLOOKUP dan Dropdown Data Validation lintas sheet lebih rapi.' }
        ]
      },
      {
        name: 'Formula Auditing & Calculation',
        commands: [
          { icon: '➡️', name: 'Trace Precedents / Dependents', shortcut: '-', desc: 'Memunculkan panah biru untuk melihat sel mana saja yang memengaruhi rumus ini.', officeUse: 'Audit laporan keuangan atau mencari sumber angka yang janggal.' },
          { icon: '🔎', name: 'Show Formulas', shortcut: 'Ctrl+`', desc: 'Menampilkan seluruh rumus asli di worksheet alih-alih hasilnya.', officeUse: 'Mengecek apakah ada baris yang rumusnya tertimpa angka ketikan manual.' },
          { icon: '🧪', name: 'Evaluate Formula', shortcut: '-', desc: 'Menjalankan perhitungan rumus rumit langkah demi langkah seperti slow-motion.', officeUse: 'Mencari bagian mana dari rumus panjang yang menghasilkan #N/A atau #VALUE!.' },
          { icon: '⚡', name: 'Calculation Options', shortcut: 'F9', desc: 'Memastikan mode perhitungan disetel Automatic (bukan Manual).', officeUse: 'Mengatasi masalah klasik "rumus sudah diubah tapi angkanya tidak berubah!".' }
        ]
      }
    ]
  },
  {
    id: 'data',
    name: 'Data',
    tagline: 'Tab spesialis pengolah data: Power Query, Filter, Validasi & Pembersihan',
    groups: [
      {
        name: 'Get & Transform (Power Query)',
        commands: [
          { icon: '🔄', name: 'Get Data (From File/Folder/Web)', shortcut: '-', desc: 'Menarik, membersihkan, dan menggabungkan data dari Excel lain, CSV, atau satu folder penuh secara otomatis.', officeUse: 'Menggabungkan laporan bulanan dari banyak cabang dalam 1 klik Refresh.' },
          { icon: '🔁', name: 'Refresh All', shortcut: 'Ctrl+Alt+F5', desc: 'Memperbarui seluruh koneksi Power Query dan PivotTable sekaligus.', officeUse: 'Update seluruh dashboard setelah file data mentah diganti.' }
        ]
      },
      {
        name: 'Sort, Filter & Data Tools',
        commands: [
          { icon: '↕️', name: 'Sort & Filter', shortcut: 'Ctrl+Shift+L', desc: 'Mengurutkan data multi-level dan menyaring baris berdasarkan nilai, teks, atau warna.', officeUse: 'Mencari Top 10 produk terlaris atau transaksi belum lunas.' },
          { icon: '🧱', name: 'Text to Columns', shortcut: 'Alt+A+E', desc: 'Memecah satu kolom berisi teks gabungan (misal CSV dipisah koma/strip) menjadi banyak kolom.', officeUse: 'Merapikan file export dari sistem POS/aplikasi kasir atau marketplace.' },
          { icon: '⚡', name: 'Flash Fill', shortcut: 'Ctrl+E', desc: 'Mengisi atau memisahkan pola teks otomatis berdasarkan 1 contoh ketikan Anda.', officeUse: 'Memisah nama depan/belakang atau memformat nomor HP.' },
          { icon: '🧹', name: 'Remove Duplicates', shortcut: 'Alt+A+M', desc: 'Menghapus baris data yang kembar berdasarkan kolom kunci pilihan.', officeUse: 'Membersihkan daftar email/pelanggan ganda sebelum kirim promo.' },
          { icon: '✅', name: 'Data Validation', shortcut: 'Alt+A+V+V', desc: 'Membuat Dropdown List di sel serta membatasi input angka/tanggal agar valid.', officeUse: 'Menyeragamkan input divisi, cabang, dan status pembayaran.' },
          { icon: '🎯', name: 'What-If Analysis (Goal Seek)', shortcut: '-', desc: 'Mencari nilai input yang dibutuhkan untuk mencapai target hasil tertentu.', officeUse: 'Menghitung berapa unit harus terjual untuk mencapai titik impas (BEP).' }
        ]
      }
    ]
  },
  {
    id: 'review',
    name: 'Review',
    tagline: 'Cek ejaan, catatan diskusi tim & proteksi keamanan sheet',
    groups: [
      {
        name: 'Comments & Protect',
        commands: [
          { icon: '💬', name: 'New Comment / Note', shortcut: 'Shift+F2', desc: 'Memberikan catatan penjelasan pada sel tanpa mengganggu isi data atau rumus.', officeUse: 'Memberi catatan alasan selisih biaya untuk bagian Finance/Auditor.' },
          { icon: '🛡️', name: 'Protect Sheet / Workbook', shortcut: '-', desc: 'Mengunci sel rumus agar tidak terhapus/diubah orang lain, serta mengunci struktur tab sheet.', officeUse: 'Membagikan template form input ke tim operasional dengan aman.' }
        ]
      }
    ]
  },
  {
    id: 'view',
    name: 'View',
    tagline: 'Mengatur kenyamanan tampilan layar, Freeze Panes & jendela kerja',
    groups: [
      {
        name: 'Workbook Views & Window',
        commands: [
          { icon: '📑', name: 'Page Break Preview', shortcut: '-', desc: 'Menampilkan batas pemotongan halaman cetak (garis biru) yang bisa digeser-geser.', officeUse: 'Merapikan posisi tabel sebelum di-print atau ekspor PDF.' },
          { icon: '❄️', name: 'Freeze Panes', shortcut: 'Alt+W+F', desc: 'Membekukan baris header atas atau kolom kiri agar tetap terlihat saat scroll ribuan data.', officeUse: 'Membaca tabel besar tanpa lupa ini angka kolom bulan apa.' },
          { icon: '🪟', name: 'New Window & Arrange All', shortcut: '-', desc: 'Membuka 2 jendela dari file Excel yang sama secara berdampingan (misal Sheet Data di kiri, Sheet Dashboard di kanan).', officeUse: 'Menulis rumus lintas sheet tanpa bolak-balik klik tab!' },
          { icon: '👁️', name: 'Gridlines & Headings', shortcut: '-', desc: 'Menyembunyikan garis kotak sel abu-abu agar tampilan terlihat bersih seperti aplikasi dashboard.', officeUse: 'Membuat tampilan Dashboard Eksekutif lebih estetik.' }
        ]
      }
    ]
  },
  {
    id: 'developer',
    name: 'Developer',
    tagline: 'Otomasi tingkat lanjut: Record Macro, tombol interaktif & VBA',
    groups: [
      {
        name: 'Code & Controls (Aktifkan via File → Options)',
        commands: [
          { icon: '⏺️', name: 'Record Macro', shortcut: '-', desc: 'Merekam urutan klik dan format Anda menjadi script otomatis yang bisa diputar ulang.', officeUse: 'Merapikan laporan harian dari sistem dalam 1 klik.' },
          { icon: '🔘', name: 'Insert Form Controls (Button/Checkbox)', shortcut: '-', desc: 'Menambahkan tombol klik untuk menjalankan Macro atau Checkbox interaktif di sheet.', officeUse: 'Membuat daftar checklist interaktif atau tombol "Reset Form".' },
          { icon: '💻', name: 'Visual Basic (VBA)', shortcut: 'Alt+F11', desc: 'Membuka editor kode VBA untuk membuat otomasi kompleks atau fungsi rumus kustom.', officeUse: 'Kirim ratusan slip gaji PDF otomatis atau membuat form input.' }
        ]
      }
    ]
  }
];
