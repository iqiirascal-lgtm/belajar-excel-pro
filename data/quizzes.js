window.ExcelAcademyData = window.ExcelAcademyData || {};

window.ExcelAcademyData.examQuestions = [
  {
    q: 'Simbol wajib yang harus diketik paling awal saat membuat rumus di Excel adalah...',
    opts: ['#', '@', '=', '$'],
    ans: 2,
    exp: 'Setiap rumus atau formula di Excel wajib diawali tanda sama dengan (=).'
  },
  {
    q: 'Jika angka yang Anda ketik otomatis rata KIRI di dalam sel, kemungkinan besar Excel membacanya sebagai...',
    opts: ['Angka desimal', 'Teks (String)', 'Tanggal valid', 'Persentase'],
    ans: 1,
    exp: 'Secara default, Teks rata kiri dan Angka/Tanggal rata kanan. Angka yang rata kiri tidak dapat dijumlahkan dengan SUM().'
  },
  {
    q: 'Tombol keyboard untuk menambahkan tanda dolar ($) pengunci sel secara otomatis saat mengedit rumus adalah...',
    opts: ['F2', 'F4', 'F5', 'F9'],
    ans: 1,
    exp: 'Menekan F4 saat kursor berada di referensi sel mengubah A1 → $A$1 → A$1 → $A1.'
  },
  {
    q: 'Anda ingin menghitung banyaknya karyawan yang SUDAH mengisi nama pada kolom A2:A50 (berisi teks). Rumus paling tepat adalah...',
    opts: ['=COUNT(A2:A50)', '=COUNTA(A2:A50)', '=SUM(A2:A50)', '=COUNTBLANK(A2:A50)'],
    ans: 1,
    exp: 'COUNT hanya menghitung angka, sedangkan COUNTA menghitung seluruh sel yang berisi teks maupun angka.'
  },
  {
    q: 'Sebuah sel berisi kode "SLS-JKT-2026". Rumus untuk mengambil kata "JKT" saja adalah...',
    opts: ['=LEFT(A1,3)', '=RIGHT(A1,3)', '=MID(A1,5,3)', '=MID(A1,4,3)'],
    ans: 2,
    exp: '"SLS-" memakan 4 karakter, sehingga "JKT" dimulai di karakter ke-5 sebanyak 3 huruf: =MID(A1,5,3).'
  },
  {
    q: 'Error #N/A pada rumus VLOOKUP hampir selalu berarti...',
    opts: [
      'Pembagian dengan nol',
      'Data kunci yang dicari tidak ditemukan di kolom pertama tabel referensi',
      'Kolom kurang lebar',
      'Nama fungsi salah ketik'
    ],
    ans: 1,
    exp: '#N/A (Not Available) berarti nilai pencarian tidak ada di tabel referensi (sering juga karena spasi tersembunyi atau beda format teks/angka).'
  },
  {
    q: 'Agar angka 0 di depan nomor HP "08123456789" tetap muncul saat diketik, cara tercepat adalah...',
    opts: [
      'Mengawali dengan tanda petik satu (\') atau mengubah format sel menjadi Text',
      'Mengubah format menjadi Currency',
      'Menggunakan Wrap Text',
      'Menekan Alt + Enter'
    ],
    ans: 0,
    exp: 'Tanda petik satu (\') di awal membuat Excel menyimpan isi sel sebagai teks persis apa adanya.'
  },
  {
    q: 'Manakah penulisan SUMIFS yang benar untuk menjumlahkan Kolom D jika Kolom A="Surabaya" dan Kolom B="Lunas"?',
    opts: [
      '=SUMIFS(A2:A20,"Surabaya",B2:B20,"Lunas",D2:D20)',
      '=SUMIFS(D2:D20,A2:A20,"Surabaya",B2:B20,"Lunas")',
      '=SUMIF(D2:D20,A2:A20,"Surabaya",B2:B20,"Lunas")',
      '=SUMIFS(A2:D20,"Surabaya","Lunas")'
    ],
    ans: 1,
    exp: 'Pada SUMIFS, argumen paling pertama selalu sum_range (kolom angka yang dijumlahkan: D2:D20), diikuti pasangan range kriteria dan kriterianya.'
  },
  {
    q: 'Keunggulan utama INDEX + MATCH dan XLOOKUP dibanding VLOOKUP adalah...',
    opts: [
      'Hanya bisa mencari ke kanan',
      'Bisa mengambil kolom hasil di sebelah KIRI kolom kunci dan tidak rusak jika sisip kolom',
      'Tidak memerlukan data kunci',
      'Otomatis membuat grafik'
    ],
    ans: 1,
    exp: 'VLOOKUP terkunci hanya bisa mencari dari kiri ke kanan, sedangkan INDEX+MATCH dan XLOOKUP bebas mencari ke kiri maupun kanan.'
  },
  {
    q: 'Shortcut untuk menempelkan hanya nilai hasil rumus tanpa membawa rumusnya (Paste Values) adalah...',
    opts: ['Ctrl + C lalu Ctrl + V', 'Ctrl + Alt + V lalu pilih Values', 'Ctrl + E', 'Ctrl + T'],
    ans: 1,
    exp: 'Ctrl + Alt + V membuka jendela Paste Special tempat Anda memilih Values (V).'
  },
  {
    q: 'Fitur di tab Data yang otomatis menebak pola pemisahan/penggabungan teks setelah Anda memberi 1 contoh ketikan adalah...',
    opts: ['Text to Columns', 'Flash Fill (Ctrl + E)', 'Data Validation', 'Consolidate'],
    ans: 1,
    exp: 'Flash Fill (Ctrl + E) membaca pola contoh Anda dan mengisi ribuan baris di bawahnya seketika.'
  },
  {
    q: 'Untuk membuat dropdown pilihan "Hadir, Izin, Sakit, Alpha" pada kolom absensi agar tidak ada typo, Anda memakai menu...',
    opts: [
      'Home → Conditional Formatting',
      'Data → Data Validation → Allow: List',
      'Insert → PivotTable',
      'Review → Protect Sheet'
    ],
    ans: 1,
    exp: 'Data Validation dengan Allow: List menghasilkan panah dropdown resmi di dalam sel.'
  },
  {
    q: 'Mengapa kita TIDAK disarankan memakai "Merge & Center" di dalam tabel data mentah?',
    opts: [
      'Warnanya jelek',
      'Mengganggu fungsi Sort, Filter, rumus blok kolom, dan PivotTable',
      'Membuat file tidak bisa disimpan',
      'Mengubah angka menjadi huruf'
    ],
    ans: 1,
    exp: 'Sel yang di-merge di tengah data membuat Sort, seleksi kolom, dan PivotTable gagal atau kacau. Gunakan Merge hanya untuk judul utama di atas tabel.'
  },
  {
    q: 'Jika data sumber sebuah PivotTable ditambah baris baru, agar angka PivotTable ikut terbarui Anda harus...',
    opts: [
      'Menutup dan membuka ulang Excel',
      'Klik kanan pada PivotTable lalu pilih Refresh',
      'Menghapus PivotTable dan bikin ulang',
      'Menekan Ctrl + S'
    ],
    ans: 1,
    exp: 'PivotTable menyimpan cache data; setelah data sumber diubah/ditambah, wajib klik kanan → Refresh (atau Alt + F5).'
  },
  {
    q: 'Fungsi Excel untuk menghapus spasi berlebih di awal, akhir, dan spasi ganda di tengah teks adalah...',
    opts: ['CLEAN', 'TRIM', 'PROPER', 'LEN'],
    ans: 1,
    exp: 'TRIM membersihkan spasi berlebih yang sering membuat VLOOKUP gagal menemukan kecocokan.'
  },
  {
    q: 'Untuk mencetak tabel lebar agar semua kolomnya pas masuk dalam 1 halaman tanpa terpotong ke samping, atur di...',
    opts: [
      'Page Layout → Scale to Fit → Width: 1 page',
      'View → Freeze Panes',
      'Home → Wrap Text',
      'Formulas → Evaluate Formula'
    ],
    ans: 0,
    exp: 'Scale to Fit → Width: 1 page mengecilkan skala cetak secara proporsional agar seluruh kolom muat dalam 1 lebar kertas.'
  },
  {
    q: 'Jika sel B2 berisi tanggal masuk kerja "01/03/2021", rumus untuk menghitung lama kerja dalam satuan TAHUN penuh hingga hari ini adalah...',
    opts: [
      '=TODAY()-B2',
      '=DATEDIF(B2, TODAY(), "Y")',
      '=NETWORKDAYS(B2, TODAY())',
      '=YEAR(B2)'
    ],
    ans: 1,
    exp: 'DATEDIF dengan parameter "Y" menghitung jumlah tahun penuh antara tanggal awal dan akhir.'
  },
  {
    q: 'Apa arti tampilan "######" pada sebuah sel berisi angka atau tanggal?',
    opts: [
      'Rumus mengandung error fatal',
      'Lebar kolom terlalu sempit untuk menampilkan isi angka/tanggal tersebut',
      'Sel terkunci password',
      'Angka bernilai negatif tak terhingga'
    ],
    ans: 1,
    exp: '###### bukan error perhitungan, cukup lebarkan kolom (double-click batas kanan header kolom).'
  },
  {
    q: 'Rumus =SUMPRODUCT(B2:B5, C2:C5) melakukan operasi apa?',
    opts: [
      'Menjumlahkan B2:B5 saja lalu mengalikannya dengan C2',
      'Mengalikan tiap pasangan (B2*C2 + B3*C3 + B4*C4 + B5*C5) lalu menjumlahkan semuanya',
      'Mencari nilai maksimum dari dua kolom',
      'Menghitung rata-rata gabungan'
    ],
    ans: 1,
    exp: 'SUMPRODUCT mengalikan elemen yang bersesuaian pada beberapa range lalu menjumlahkan hasilnya.'
  },
  {
    q: 'Fitur di tab View yang mengunci baris judul paling atas dan kolom nama di kiri agar tetap terlihat saat scroll adalah...',
    opts: ['Split', 'Freeze Panes', 'Page Break Preview', 'Hide'],
    ans: 1,
    exp: 'Freeze Panes membekukan baris atas dan/atau kolom kiri selama Anda menggulir layar.'
  }
];
