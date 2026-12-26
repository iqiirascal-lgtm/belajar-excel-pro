window.ExcelAcademyData = window.ExcelAcademyData || {};

window.ExcelAcademyData.formulas = [
  // Dasar
  { name: 'SUM', cat: 'Dasar', level: 'Wajib', syntax: '=SUM(number1, [number2], ...)', desc: 'Menjumlahkan seluruh angka dalam sel atau rentang sel.', example: '=SUM(B2:B10)', tip: 'Gunakan shortcut Alt + = untuk AutoSum instan.' },
  { name: 'AVERAGE', cat: 'Dasar', level: 'Wajib', syntax: '=AVERAGE(number1, ...)', desc: 'Menghitung nilai rata-rata aritmatika dari sel yang berisi angka.', example: '=AVERAGE(C2:C20)', tip: 'Sel kosong diabaikan, tapi sel berisi angka 0 ikut dihitung.' },
  { name: 'COUNT', cat: 'Dasar', level: 'Wajib', syntax: '=COUNT(value1, ...)', desc: 'Menghitung jumlah sel yang berisi ANGKA saja (termasuk tanggal).', example: '=COUNT(B2:B50)', tip: 'Gunakan COUNTA jika ingin menghitung teks juga.' },
  { name: 'COUNTA', cat: 'Dasar', level: 'Wajib', syntax: '=COUNTA(value1, ...)', desc: 'Menghitung semua sel yang TIDAK KOSONG (angka maupun teks).', example: '=COUNTA(A2:A50)', tip: 'Sangat pas menghitung jumlah karyawan atau item terdaftar.' },
  { name: 'COUNTBLANK', cat: 'Dasar', level: 'Sering', syntax: '=COUNTBLANK(range)', desc: 'Menghitung jumlah sel yang masih kosong dalam sebuah rentang.', example: '=COUNTBLANK(D2:D50)', tip: 'Berguna untuk audit data yang belum terisi.' },
  { name: 'MIN / MAX', cat: 'Dasar', level: 'Wajib', syntax: '=MIN(range) / =MAX(range)', desc: 'Mencari nilai paling kecil atau paling besar dalam rentang data.', example: '=MAX(E2:E100)', tip: 'Untuk mencari nilai terbesar ke-2 atau ke-3, gunakan LARGE(range, 2).' },
  { name: 'ROUND', cat: 'Dasar', level: 'Sering', syntax: '=ROUND(number, num_digits)', desc: 'Membulatkan angka secara matematis ke jumlah desimal tertentu.', example: '=ROUND(B2, 0)', tip: 'Isi -3 untuk membulatkan ke ribuan terdekat (misal 14.600 → 15.000).' },
  { name: 'SUMPRODUCT', cat: 'Dasar', level: 'Perusahaan', syntax: '=SUMPRODUCT(array1, [array2])', desc: 'Mengalikan pasangan kolom lalu langsung menjumlahkan hasilnya tanpa kolom bantu.', example: '=SUMPRODUCT(B2:B10, C2:C10)', tip: 'Sempurna untuk menghitung total omzet (Qty × Harga) dalam 1 sel.' },

  // Logika
  { name: 'IF', cat: 'Logika', level: 'Wajib', syntax: '=IF(logical_test, value_if_true, value_if_false)', desc: 'Menguji suatu syarat dan memberi hasil berbeda jika benar atau salah.', example: '=IF(C2>=75, "Lulus", "Remedial")', tip: 'Teks wajib pakai tanda kutip ganda "...".' },
  { name: 'IFS', cat: 'Logika', level: 'Sering', syntax: '=IFS(test1, val1, test2, val2, ...)', desc: 'Pengganti IF bertingkat yang jauh lebih bersih tanpa kurung menumpuk.', example: '=IFS(B2>=85,"A", B2>=75,"B", TRUE,"C")', tip: 'Tambahkan TRUE, "Nilai Default" di paling akhir sebagai opsi selain itu.' },
  { name: 'AND', cat: 'Logika', level: 'Wajib', syntax: '=AND(logical1, logical2, ...)', desc: 'Menghasilkan TRUE hanya jika SEMUA syarat terpenuhi.', example: '=IF(AND(B2>=80, C2>=90), "Bonus", "Tidak")', tip: 'Sering dipadukan di dalam argumen pertama IF.' },
  { name: 'OR', cat: 'Logika', level: 'Wajib', syntax: '=OR(logical1, logical2, ...)', desc: 'Menghasilkan TRUE jika MINIMAL SATU syarat terpenuhi.', example: '=IF(OR(A2="VIP", B2>500000), "Diskon", "Normal")', tip: 'Cocok untuk aturan kelonggaran atau pengecualian.' },
  { name: 'IFERROR', cat: 'Logika', level: 'Perusahaan', syntax: '=IFERROR(value, value_if_error)', desc: 'Mengganti tampilan error (#N/A, #DIV/0!) dengan nilai rapi pilihan kita.', example: '=IFERROR(VLOOKUP(A2,F2:G10,2,0), "Belum Ada")', tip: 'Wajib membungkus rumus pembagian dan VLOOKUP di laporan final.' },

  // Bersyarat & Lookup (Perusahaan)
  { name: 'SUMIF', cat: 'Perusahaan', level: 'Wajib', syntax: '=SUMIF(range, criteria, [sum_range])', desc: 'Menjumlahkan nilai berdasarkan 1 kriteria tertentu.', example: '=SUMIF(A2:A20, "Jakarta", C2:C20)', tip: 'Untuk lebih dari 1 syarat, gunakan SUMIFS.' },
  { name: 'SUMIFS', cat: 'Perusahaan', level: 'Perusahaan', syntax: '=SUMIFS(sum_range, crit_range1, crit1, ...)', desc: 'Menjumlahkan nilai berdasarkan banyak kriteria sekaligus.', example: '=SUMIFS(D2:D50, A2:A50, "Jakarta", B2:B50, "Laptop")', tip: 'Ingat: di SUMIFS, kolom yang dijumlahkan diletakkan PALING DEPAN!' },
  { name: 'COUNTIF', cat: 'Perusahaan', level: 'Wajib', syntax: '=COUNTIF(range, criteria)', desc: 'Menghitung jumlah sel yang memenuhi 1 syarat tertentu.', example: '=COUNTIF(C2:C50, "Hadir")', tip: 'Bisa dipakai untuk mendeteksi duplikat: =COUNTIF($A$2:$A$50, A2)>1.' },
  { name: 'COUNTIFS', cat: 'Perusahaan', level: 'Perusahaan', syntax: '=COUNTIFS(crit_range1, crit1, crit_range2, crit2)', desc: 'Menghitung jumlah baris yang memenuhi banyak kriteria sekaligus.', example: '=COUNTIFS(B2:B50, "HRD", D2:D50, "Tetap")', tip: 'Sangat sering dipakai di laporan rekap HRD & operasional.' },
  { name: 'VLOOKUP', cat: 'Lookup', level: 'Wajib', syntax: '=VLOOKUP(lookup_value, table_array, col_index, [FALSE])', desc: 'Mencari nilai secara vertikal di kolom paling kiri tabel lalu mengambil data di kanannya.', example: '=VLOOKUP(A2, $F$2:$H$20, 3, FALSE)', tip: 'Selalu kunci table_array dengan $ (F4) dan akhiri dengan FALSE atau 0!' },
  { name: 'HLOOKUP', cat: 'Lookup', level: 'Sering', syntax: '=HLOOKUP(lookup_value, table_array, row_index, [FALSE])', desc: 'Mencari nilai secara horizontal di baris paling atas tabel lalu mengambil data di bawahnya.', example: '=HLOOKUP(B1, $A$10:$F$12, 3, FALSE)', tip: 'Gunakan jika tabel referensi berbentuk melebar ke samping.' },
  { name: 'INDEX + MATCH', cat: 'Lookup', level: 'Perusahaan', syntax: '=INDEX(return_range, MATCH(key, key_range, 0))', desc: 'Kombinasi lookup fleksibel: bisa mencari ke kiri dan tahan terhadap sisip/hapus kolom.', example: '=INDEX($E$2:$E$50, MATCH(A2, $G$2:$G$50, 0))', tip: 'Standar profesional sebelum XLOOKUP hadir; wajib dikuasai untuk tes kerja!' },
  { name: 'XLOOKUP', cat: 'Lookup', level: 'Perusahaan', syntax: '=XLOOKUP(key, lookup_array, return_array, [not_found])', desc: 'Pengganti modern VLOOKUP/HLOOKUP yang lebih ringkas, bisa cari ke kiri, dan anti-#N/A.', example: '=XLOOKUP(A2, $G$2:$G$50, $E$2:$E$50, "Kosong")', tip: 'Tersedia di Excel 2021 & Microsoft 365.' },

  // Teks
  { name: 'LEFT / RIGHT', cat: 'Teks', level: 'Wajib', syntax: '=LEFT(text, num_chars) / =RIGHT(text, num_chars)', desc: 'Mengambil sejumlah karakter dari sisi kiri atau kanan sebuah teks.', example: '=LEFT(A2, 3)', tip: 'Bagus untuk mengambil kode cabang atau tahun dari nomor invoice.' },
  { name: 'MID', cat: 'Teks', level: 'Sering', syntax: '=MID(text, start_num, num_chars)', desc: 'Mengambil potongan karakter dari tengah teks mulai posisi tertentu.', example: '=MID(A2, 5, 4)', tip: 'Hitung posisi karakter pertama mulai dari angka 1.' },
  { name: 'TRIM', cat: 'Teks', level: 'Perusahaan', syntax: '=TRIM(text)', desc: 'Menghapus spasi berlebih di depan, belakang, dan spasi ganda di tengah teks.', example: '=TRIM(A2)', tip: 'Obat paling ampuh saat VLOOKUP gagal gara-gara spasi tak terlihat!' },
  { name: 'PROPER / UPPER / LOWER', cat: 'Teks', level: 'Sering', syntax: '=PROPER(text)', desc: 'Merapikan huruf kapital: Awal Kata Kapital (PROPER), KAPITAL SEMUA (UPPER), huruf kecil (LOWER).', example: '=PROPER(TRIM(A2))', tip: 'Gabungkan PROPER dan TRIM untuk membersihkan daftar nama.' },
  { name: 'TEXTJOIN', cat: 'Teks', level: 'Sering', syntax: '=TEXTJOIN(delimiter, ignore_empty, text1, ...)', desc: 'Menggabungkan banyak sel sekaligus dengan pemisah tertentu sambil melewati sel kosong.', example: '=TEXTJOIN(", ", TRUE, A2:C2)', tip: 'Jauh lebih praktis daripada CONCAT untuk rentang sel lebar.' },
  { name: 'TEXT', cat: 'Teks', level: 'Perusahaan', syntax: '=TEXT(value, format_text)', desc: 'Mengubah angka atau tanggal menjadi teks dengan format khusus (misal nama hari/bulan).', example: '=TEXT(A2, "dddd, dd mmmm yyyy")', tip: 'Contoh: mengubah tanggal menjadi nama hari ("Senin") atau bulan ("Januari").' },

  // Tanggal & Waktu
  { name: 'TODAY / NOW', cat: 'Tanggal', level: 'Wajib', syntax: '=TODAY() / =NOW()', desc: 'Menampilkan tanggal hari ini otomatis (TODAY) atau tanggal + jam sekarang (NOW).', example: '=TODAY()', tip: 'Jika ingin tanggal statis (tidak berubah besok), tekan Ctrl + ;.' },
  { name: 'DATEDIF', cat: 'Tanggal', level: 'Perusahaan', syntax: '=DATEDIF(start_date, end_date, unit)', desc: 'Menghitung selisih dua tanggal dalam tahun ("Y"), bulan ("M"), atau hari ("D").', example: '=DATEDIF(B2, TODAY(), "Y")', tip: 'Dipakai HRD menghitung usia & masa kerja karyawan.' },
  { name: 'NETWORKDAYS', cat: 'Tanggal', level: 'Perusahaan', syntax: '=NETWORKDAYS(start, end, [holidays])', desc: 'Menghitung jumlah hari kerja (Senin-Jumat) di antara dua tanggal, dikurangi hari libur.', example: '=NETWORKDAYS(B2, C2, $H$2:$H$10)', tip: 'Andalan HRD dan Tim Proyek untuk hitung SLA hari kerja.' },
  { name: 'EOMONTH / EDATE', cat: 'Tanggal', level: 'Sering', syntax: '=EOMONTH(start_date, months)', desc: 'Mencari tanggal akhir bulan (EOMONTH) atau menggeser tanggal sekian bulan ke depan (EDATE).', example: '=EOMONTH(A2, 0)', tip: 'Gunakan EDATE(Tgl_Masuk, 3) untuk cek tanggal habis masa percobaan 3 bulan.' },

  // Dynamic Array & Keuangan
  { name: 'FILTER', cat: 'Modern 365', level: 'Perusahaan', syntax: '=FILTER(array, include, [if_empty])', desc: 'Menyaring seluruh baris tabel secara dinamis ke area baru sesuai kondisi.', example: '=FILTER(A2:D50, C2:C50="Lunas", "Nihil")', tip: 'Gunakan tanda * untuk syarat AND dan + untuk syarat OR.' },
  { name: 'UNIQUE', cat: 'Modern 365', level: 'Sering', syntax: '=UNIQUE(array)', desc: 'Menghasilkan daftar item unik tanpa duplikat secara otomatis.', example: '=SORT(UNIQUE(B2:B100))', tip: 'Gabungkan dengan SORT untuk daftar dropdown dinamis yang terurut rapi.' },
  { name: 'TEXTSPLIT', cat: 'Modern 365', level: 'Sering', syntax: '=TEXTSPLIT(text, col_delimiter)', desc: 'Memecah satu sel teks ke beberapa kolom/baris langsung dengan rumus.', example: '=TEXTSPLIT(A2, ",")', tip: 'Alternatif dinamis dari menu Data → Text to Columns.' },
  { name: 'PMT', cat: 'Keuangan', level: 'Spesialis', syntax: '=PMT(rate, nper, pv)', desc: 'Menghitung besarnya angsuran tetap per periode (cicilan kredit/leasing).', example: '=PMT(10%/12, 36, -50000000)', tip: 'Jangan lupa membagi bunga tahunan dengan 12 untuk cicilan bulanan.' }
];

window.ExcelAcademyData.shortcuts = [
  { keys: 'Ctrl + C / V / X', action: 'Copy / Paste / Cut sel' },
  { keys: 'Ctrl + Alt + V', action: 'Buka menu Paste Special (Values, Transpose, Formats)' },
  { keys: 'Ctrl + Z / Ctrl + Y', action: 'Undo (Batalkan) / Redo (Ulangi)' },
  { keys: 'Ctrl + T', action: 'Ubah data menjadi Excel Table dinamis' },
  { keys: 'Ctrl + E', action: 'Flash Fill (pecah/gabung pola teks otomatis)' },
  { keys: 'Alt + =', action: 'AutoSum (jumlahkan angka di atas/kiri otomatis)' },
  { keys: 'F4', action: 'Kunci sel ($A$1) saat edit rumus / Ulangi aksi terakhir' },
  { keys: 'F2', action: 'Edit isi sel aktif langsung tanpa menghapus isinya' },
  { keys: 'Ctrl + Shift + L', action: 'Pasang atau lepas tombol Filter di header' },
  { keys: 'Ctrl + Panah', action: 'Lompat cepat ke ujung baris/kolom tabel' },
  { keys: 'Ctrl + Shift + Panah', action: 'Blok data sampai ujung baris/kolom' },
  { keys: 'Ctrl + 1', action: 'Buka jendela lengkap Format Cells' },
  { keys: 'Ctrl + Shift + 5', action: 'Format angka menjadi Persentase (%)' },
  { keys: 'Ctrl + ;', action: 'Ketik tanggal hari ini secara instan (statis)' },
  { keys: 'Alt + Enter', action: 'Buat baris baru di dalam 1 sel yang sama' },
  { keys: 'Ctrl + `', action: 'Tampilkan / sembunyikan semua rumus di sheet' }
];
