window.ExcelAcademyData = window.ExcelAcademyData || {};

window.ExcelAcademyData.cases = [
  {
    id: 'case-sales',
    dept: 'Sales & Marketing',
    difficulty: 'Menengah',
    title: 'Rekap Penjualan Cabang, Harga Otomatis & Komisi Sales',
    goal: 'Mengambil harga produk dari tabel master, menghitung omzet, menentukan komisi bertingkat, lalu merekap omzet per cabang.',
    table: {
      headers: ['A (Sales)', 'B (Cabang)', 'C (Kode)', 'D (Qty)', 'E (Harga)', 'F (Omzet)', 'G (Komisi)'],
      rows: [
        ['Rina', 'Jakarta', 'PRD-01', 12, '=VLOOKUP(...)', '=D2*E2', '=IF(...)'],
        ['Budi', 'Bandung', 'PRD-02', 8, '?', '?', '?'],
        ['Siti', 'Jakarta', 'PRD-01', 20, '?', '?', '?'],
        ['Andi', 'Surabaya', 'PRD-03', 5, '?', '?', '?']
      ]
    },
    masterTable: {
      headers: ['J (Kode)', 'K (Nama Produk)', 'L (Harga Satuan)'],
      rows: [
        ['PRD-01', 'Printer Laser', 2500000],
        ['PRD-02', 'Monitor 24"', 1800000],
        ['PRD-03', 'Router Pro', 950000]
      ]
    },
    steps: [
      {
        title: 'Langkah 1: Ambil Harga Satuan Otomatis (Kolom E)',
        desc: 'Gunakan VLOOKUP (atau XLOOKUP) dari Kode Produk di C2 terhadap tabel Master di J2:L4. Jangan lupa kunci range master dengan F4 ($)!',
        formula: '=IFERROR(VLOOKUP(C2, $J$2:$L$4, 3, FALSE), 0)'
      },
      {
        title: 'Langkah 2: Hitung Total Omzet (Kolom F)',
        desc: 'Kalikan Qty (D2) dengan Harga Satuan (E2), lalu tarik Fill Handle ke bawah.',
        formula: '=D2*E2'
      },
      {
        title: 'Langkah 3: Hitung Komisi Bertingkat (Kolom G)',
        desc: 'Aturan kantor: Omzet ≥ 30 juta dapat komisi 5%, omzet ≥ 15 juta dapat 3%, di bawah itu 1%.',
        formula: '=IF(F2>=30000000, F2*5%, IF(F2>=15000000, F2*3%, F2*1%))'
      },
      {
        title: 'Langkah 4: Rekap Total Omzet Khusus Cabang Jakarta (di Sel Ringkasan)',
        desc: 'Pakai SUMIF (atau buat PivotTable) agar manajer langsung melihat performa per cabang.',
        formula: '=SUMIF(B2:B5, "Jakarta", F2:F5)'
      }
    ],
    takeaway: 'Kombinasi VLOOKUP + IF + SUMIF adalah tulang punggung 80% pekerjaan admin sales di perusahaan.',
    quiz: {
      question: 'Mengapa pada VLOOKUP di Langkah 1 range tabel master ditulis $J$2:$L$4 bukan J2:L4?',
      options: [
        'Agar format angka berubah menjadi Rupiah',
        'Agar alamat tabel master tidak ikut bergeser ke bawah saat rumus ditarik ke baris 3 dan 4',
        'Agar VLOOKUP mencari dari kanan ke kiri',
        'Agar kolom harga otomatis dibulatkan'
      ],
      answerIndex: 1,
      explanation: 'Tanpa tanda $ (absolut), saat rumus ditarik ke baris 3 tabel referensi ikut bergeser menjadi J3:L5 sehingga baris atas tidak terbaca dan muncul #N/A!'
    }
  },
  {
    id: 'case-hrd',
    dept: 'HRD & Payroll',
    difficulty: 'Menengah',
    title: 'Rekap Kehadiran, Potongan Telat & Gaji Bersih Karyawan',
    goal: 'Menghitung jumlah hari hadir, status kedisiplinan, tunjangan jabatan, dan Take Home Pay karyawan.',
    table: {
      headers: ['A (Nama)', 'B (Jabatan)', 'C (Hadir)', 'D (Telat)', 'E (Gaji Pokok)', 'F (Bonus Disiplin)'],
      rows: [
        ['Dewi', 'Staff', 22, 0, 5500000, '?'],
        ['Hendra', 'Supervisor', 21, 3, 8500000, '?'],
        ['Tari', 'Staff', 19, 1, 5500000, '?']
      ]
    },
    steps: [
      {
        title: 'Langkah 1: Cek Syarat Bonus Disiplin Rp 500.000 (Kolom F)',
        desc: 'Aturan HRD: Bonus disiplin cair HANYA jika Hadir ≥ 21 hari DAN Jumlah Telat = 0.',
        formula: '=IF(AND(C2>=21, D2=0), 500000, 0)'
      },
      {
        title: 'Langkah 2: Hitung Potongan Keterlambatan (Misal Rp 50.000/telat)',
        desc: 'Jika telat di kolom D lebih dari 2 kali, seluruh keterlambatan dipotong Rp 50.000 per kejadian.',
        formula: '=IF(D2>2, D2*50000, 0)'
      },
      {
        title: 'Langkah 3: Hitung Masa Kerja Karyawan dari Tanggal Masuk',
        desc: 'Jika tanggal masuk karyawan ada di sheet Master Karyawan kolom G, hitung tahun masa kerja untuk kelayakan THR/bonus tahunan.',
        formula: '=DATEDIF(G2, TODAY(), "Y")'
      },
      {
        title: 'Langkah 4: Hitung Total Pengeluaran Gaji Divisi Staff Saja',
        desc: 'Finance meminta total gaji khusus jabatan Staff.',
        formula: '=SUMIF(B2:B4, "Staff", E2:E4)'
      }
    ],
    takeaway: 'HRD mengandalkan AND/OR untuk aturan kebijakan yang ketat, serta DATEDIF & NETWORKDAYS untuk masa kerja dan cuti.',
    quiz: {
      question: 'Untuk Hendra (Hadir=21, Telat=3), hasil rumus =IF(AND(C3>=21, D3=0), 500000, 0) adalah...',
      options: ['500000', '0', '3', '#VALUE!'],
      answerIndex: 1,
      explanation: 'Syarat AND menuntut KEDUA kondisi benar. Karena Telat=3 (tidak sama dengan 0), hasil AND adalah FALSE sehingga bonus = 0.'
    }
  },
  {
    id: 'case-inventory',
    dept: 'Gudang & Logistik',
    difficulty: 'Pemula - Menengah',
    title: 'Kartu Stok Gudang & Peringatan Otomatis Reorder Point',
    goal: 'Menghitung stok akhir real-time dari transaksi masuk-keluar, lalu memunculkan status Aman / Beli Lagi / Habis.',
    table: {
      headers: ['A (SKU)', 'B (Barang)', 'C (Stok Awal)', 'D (Masuk)', 'E (Keluar)', 'F (Stok Akhir)', 'G (Min Stok)', 'H (Status)'],
      rows: [
        ['SKU-01', 'Kertas A4', 50, 30, 65, '=C2+D2-E2', 20, '?'],
        ['SKU-02', 'Tinta Hitam', 15, 0, 15, 0, 5, '?'],
        ['SKU-03', 'Map Folder', 100, 20, 40, 80, 25, '?']
      ]
    },
    steps: [
      {
        title: 'Langkah 1: Tarik Total Barang Masuk & Keluar dari Sheet Log Transaksi',
        desc: 'Jika barang masuk dicatat di Sheet "Masuk" (SKU di kolom A, Qty di kolom C), pakai SUMIF agar tidak input manual:',
        formula: '=SUMIF(Masuk!$A$2:$A$500, A2, Masuk!$C$2:$C$500)'
      },
      {
        title: 'Langkah 2: Hitung Stok Akhir (Kolom F)',
        desc: 'Stok Awal ditambah Masuk dikurangi Keluar.',
        formula: '=C2+D2-E2'
      },
      {
        title: 'Langkah 3: Buat Status Peringatan Otomatis (Kolom H)',
        desc: 'Jika Stok Akhir = 0 tampilkan "HABIS", jika Stok Akhir ≤ Min Stok tampilkan "RESTOCK!", selain itu "AMAN".',
        formula: '=IFS(F2<=0, "HABIS", F2<=G2, "RESTOCK!", TRUE, "AMAN")'
      },
      {
        title: 'Langkah 4: Beri Warna Merah Otomatis via Conditional Formatting',
        desc: 'Blok kolom H → Home → Conditional Formatting → Highlight Cells Rules → Text that Contains → ketik "RESTOCK!" atau "HABIS" → pilih Red Fill.'
      }
    ],
    takeaway: 'Kombinasi SUMIF + IFS + Conditional Formatting mengubah Excel biasa menjadi sistem alarm stok gudang tanpa perlu software mahal!',
    quiz: {
      question: 'Untuk Kertas A4 (Stok Akhir = 15, Min Stok = 20), status apa yang muncul dari rumus IFS di atas?',
      options: ['HABIS', 'RESTOCK!', 'AMAN', 'ERROR'],
      answerIndex: 1,
      explanation: '15 tidak <= 0, namun 15 <= 20 (Min Stok) bernilai TRUE sehingga statusnya "RESTOCK!".'
    }
  },
  {
    id: 'case-finance',
    dept: 'Keuangan & Akuntansi',
    difficulty: 'Menengah',
    title: 'Laporan Budget vs Aktual (Variance) & Arus Kas',
    goal: 'Membandingkan anggaran vs realisasi biaya tiap divisi, menghitung selisih persentase aman dari error #DIV/0!, dan menandai pemborosan.',
    table: {
      headers: ['A (Pos Biaya)', 'B (Budget)', 'C (Aktual)', 'D (Selisih Rp)', 'E (Variance %)', 'F (Evaluasi)'],
      rows: [
        ['Iklan Digital', 20000000, 18500000, '=B2-C2', '?', '?'],
        ['Perjalanan Dinas', 10000000, 12500000, '=B3-C3', '?', '?'],
        ['Lain-lain', 0, 500000, '=B4-C4', '?', '?']
      ]
    },
    steps: [
      {
        title: 'Langkah 1: Hitung Selisih Budget vs Aktual (Kolom D)',
        desc: 'Untuk pos biaya, Budget minus Aktual positif berarti masih hemat (Under Budget), negatif berarti Over Budget.',
        formula: '=B2-C2'
      },
      {
        title: 'Langkah 2: Hitung Variance % Anti-#DIV/0! (Kolom E)',
        desc: 'Perhatikan baris ke-3 ("Lain-lain"): Budget = 0! Jika dibagi biasa (D4/B4) pasti muncul #DIV/0!. Bungkus dengan IFERROR!',
        formula: '=IFERROR((C2-B2)/B2, 0)'
      },
      {
        title: 'Langkah 3: Label Evaluasi Otomatis (Kolom F)',
        desc: 'Jika Aktual > Budget, tandai "Over Budget", jika pas/di bawah, "Sesuai / Hemat".',
        formula: '=IF(C2>B2, "Over Budget", "Aman / Hemat")'
      },
      {
        title: 'Langkah 4: Simulasi Cicilan Pinjaman Modal Kerja',
        desc: 'Jika perusahaan meminjam Rp 200 juta bunga 10%/tahun selama 24 bulan, cek beban angsuran bulanan di arus kas.',
        formula: '=PMT(10%/12, 24, -200000000)'
      }
    ],
    takeaway: 'Dalam laporan Finance, pembagian dengan nol hampir selalu terjadi pada pos baru yang budget-nya 0. Selalu amankan rasio persen dengan IFERROR.',
    quiz: {
      question: 'Apa yang terjadi jika Anda menulis =(C4-B4)/B4 pada baris "Lain-lain" (Budget B4 = 0) tanpa IFERROR?',
      options: ['Hasilnya 0%', 'Muncul error #N/A', 'Muncul error #DIV/0!', 'Muncul error #NAME?'],
      answerIndex: 2,
      explanation: 'Pembagian angka berapa pun dengan angka 0 di Excel selalu menghasilkan error #DIV/0!.'
    }
  },
  {
    id: 'case-cleaning',
    dept: 'E-Commerce / Admin Marketplace',
    difficulty: 'Pemula - Menengah',
    title: 'Membersihkan Data Export CSV Kotor dari Marketplace',
    goal: 'Merapikan nama pelanggan penuh spasi/huruf acak, memecah kode SKU-Kota-Tanggal, dan menghapus order duplikat.',
    table: {
      headers: ['A (Order Raw)', 'B (Nama Kotor)', 'C (Total Teks)', 'D (Nama Bersih)', 'E (Kode Kota)'],
      rows: [
        ['ORD-JKT-0012', '  budi   SANTOSO ', '150000', '=PROPER(TRIM(B2))', '=MID(A2,5,3)'],
        ['ORD-SBY-0013', 'siti aminah', '275000', '?', '?']
      ]
    },
    steps: [
      {
        title: 'Langkah 1: Bersihkan Spasi & Kapitalisasi Nama (Kolom D)',
        desc: 'Gabungkan TRIM untuk membuang spasi berlebih dan PROPER untuk membuat awal tiap kata kapital.',
        formula: '=PROPER(TRIM(B2))'
      },
      {
        title: 'Langkah 2: Ambil Kode Kota dari Nomor Order (Kolom E)',
        desc: 'Kode kota pada "ORD-JKT-0012" selalu dimulai dari huruf ke-5 sepanjang 3 karakter.',
        formula: '=MID(A2, 5, 3)'
      },
      {
        title: 'Langkah 3: Ubah Format Angka yang Terbaca Teks (Kolom C)',
        desc: 'Jika angka export CSV rata kiri dan tidak bisa di-SUM, ubah menjadi angka murni dengan VALUE() atau menu Data → Text to Columns → Finish.',
        formula: '=VALUE(TRIM(C2))'
      },
      {
        title: 'Langkah 4: Hapus Order Ganda',
        desc: 'Blok tabel → tab Data → Remove Duplicates → centang hanya kolom Nomor Order → OK.'
      }
    ],
    takeaway: '80% waktu analis data dihabiskan untuk membersihkan data kotor. Kombinasi TRIM + PROPER + MID + Text to Columns menghemat berjam-jam kerja manual!',
    quiz: {
      question: 'Apa hasil dari =PROPER(TRIM("  andi   WIJAYA "))?',
      options: ['"ANDI WIJAYA"', '"andi wijaya"', '"Andi Wijaya"', '"  Andi Wijaya"'],
      answerIndex: 2,
      explanation: 'TRIM menghapus spasi berlebih di awal/akhir/tengah menjadi 1 spasi, lalu PROPER mengubah tiap awal kata menjadi huruf kapital.'
    }
  },
  {
    id: 'case-purchasing',
    dept: 'Purchasing / Pengadaan',
    difficulty: 'Menengah - Mahir',
    title: 'Perbandingan Harga Supplier & Pilih Vendor Termurah Otomatis',
    goal: 'Menemukan harga penawaran terendah dari 4 vendor dan langsung memunculkan NAMA vendor pemenangnya.',
    table: {
      headers: ['A (Item)', 'B (PT Maju)', 'C (CV Jaya)', 'D (UD Karya)', 'E (PT Prima)', 'F (Harga Termurah)', 'G (Vendor Terbaik)'],
      rows: [
        ['Besi Beton', 95000, 91000, 93500, 92000, '=MIN(B2:E2)', '?'],
        ['Semen 50kg', 62000, 64000, 59500, 61000, '=MIN(B3:E3)', '?']
      ]
    },
    steps: [
      {
        title: 'Langkah 1: Cari Harga Paling Murah (Kolom F)',
        desc: 'Gunakan MIN untuk mengambil angka penawaran terendah di baris tersebut.',
        formula: '=MIN(B2:E2)'
      },
      {
        title: 'Langkah 2: Munculkan Nama Vendor Pemenang Secara Otomatis (Kolom G)',
        desc: 'VLOOKUP tidak bisa dipakai di sini karena pencarian berjalan ke samping dan judul vendor ada di baris 1 ($B$1:$E$1)! Gunakan INDEX + MATCH.',
        formula: '=INDEX($B$1:$E$1, MATCH(F2, B2:E2, 0))'
      },
      {
        title: 'Langkah 3: Hitung Selisih Penghematan dari Rata-rata Penawaran',
        desc: 'Tunjukkan kepada bos berapa persen perusahaan berhemat dibanding harga rata-rata vendor.',
        formula: '=(AVERAGE(B2:E2)-F2)/AVERAGE(B2:E2)'
      }
    ],
    takeaway: 'INDEX + MATCH tidak hanya bekerja secara vertikal, tapi juga horizontal untuk langsung menemukan judul kolom pemenang!',
    quiz: {
      question: 'Untuk baris "Besi Beton", fungsi MATCH(F2, B2:E2, 0) mencari angka 91.000 di B2:E2 dan mengembalikan posisi angka berapa?',
      options: ['1', '2', '3', '4'],
      answerIndex: 1,
      explanation: '91.000 ada di sel C2, yaitu posisi ke-2 dalam rentang B2:E2. INDEX($B$1:$E$1, 2) kemudian mengambil "CV Jaya".'
    }
  },
  {
    id: 'case-cs',
    dept: 'Customer Service / Operasional',
    difficulty: 'Menengah',
    title: 'Analisis SLA Tiket Komplain & Performa Agen',
    goal: 'Menghitung kecepatan penyelesaian komplain, menentukan apakah memenuhi SLA (≤ 2 hari kerja), dan menghitung % pencapaian per agen.',
    table: {
      headers: ['A (Tiket)', 'B (Agen)', 'C (Tgl Masuk)', 'D (Tgl Selesai)', 'E (Durasi Hari Kerja)', 'F (Status SLA)'],
      rows: [
        ['TK-101', 'Nadia', '02/03/2026', '03/03/2026', '=NETWORKDAYS(...)', '?'],
        ['TK-102', 'Rama', '02/03/2026', '06/03/2026', '?', '?']
      ]
    },
    steps: [
      {
        title: 'Langkah 1: Hitung Durasi Hari Kerja (Kolom E)',
        desc: 'Gunakan NETWORKDAYS agar akhir pekan Sabtu-Minggu tidak merusak penilaian SLA agen.',
        formula: '=NETWORKDAYS(C2, D2)'
      },
      {
        title: 'Langkah 2: Tentukan Memenuhi SLA (≤ 2 Hari) atau Tidak (Kolom F)',
        desc: 'Jika durasi di kolom E ≤ 2 hari, statusnya "Meet SLA", selain itu "Breach SLA".',
        formula: '=IF(E2<=2, "Meet SLA", "Breach SLA")'
      },
      {
        title: 'Langkah 3: Hitung % Pencapaian SLA Khusus Agen Nadia',
        desc: 'Bagi jumlah tiket Nadia yang "Meet SLA" (COUNTIFS) dengan total seluruh tiket Nadia (COUNTIF).',
        formula: '=COUNTIFS(B2:B100, "Nadia", F2:F100, "Meet SLA") / COUNTIF(B2:B100, "Nadia")'
      }
    ],
    takeaway: 'Kombinasi COUNTIFS dibagi COUNTIF adalah rumus standar industri untuk menghitung rasio keberhasilan per karyawan/tim!',
    quiz: {
      question: 'Untuk menghitung banyaknya tiket agen "Nadia" yang berstatus "Meet SLA" sekaligus, rumus yang tepat adalah...',
      options: ['COUNTIF', 'COUNTIFS', 'SUMIF', 'COUNTA'],
      answerIndex: 1,
      explanation: 'Karena ada 2 syarat (Agen = Nadia DAN Status = Meet SLA), kita wajib memakai COUNTIFS.'
    }
  },
  {
    id: 'case-kpi',
    dept: 'Manajemen & KPI',
    difficulty: 'Mahir',
    title: 'Penilaian KPI Karyawan Berbobot & Predikat Akhir',
    goal: 'Menghitung skor total KPI berdasarkan bobot tiap indikator (40%, 35%, 25%) dalam satu rumus elegan dan memberi predikat.',
    table: {
      headers: ['A (Karyawan)', 'B (Target 40%)', 'C (Kualitas 35%)', 'D (Disiplin 25%)', 'E (Skor Akhir)', 'F (Predikat)'],
      rows: [
        ['Bobot →', 0.40, 0.35, 0.25, '', ''],
        ['Fajar', 90, 85, 95, '=SUMPRODUCT(...)', '?'],
        ['Lina', 72, 78, 80, '?', '?']
      ]
    },
    steps: [
      {
        title: 'Langkah 1: Hitung Skor Berbobot dengan SUMPRODUCT (Kolom E)',
        desc: 'Kalikan nilai Fajar (B3:D3) dengan baris Bobot ($B$2:$D$2) yang dikunci pakai F4!',
        formula: '=SUMPRODUCT(B3:D3, $B$2:$D$2)'
      },
      {
        title: 'Langkah 2: Konversi Skor ke Predikat Menggunakan IFS (Kolom F)',
        desc: '≥90 = Istimewa, ≥80 = Baik, ≥70 = Cukup, <70 = Perlu Pembinaan.',
        formula: '=IFS(E3>=90, "Istimewa", E3>=80, "Baik", E3>=70, "Cukup", TRUE, "Perlu Pembinaan")'
      },
      {
        title: 'Langkah 3: Ranking Otomatis Karyawan Terbaik',
        desc: 'Gunakan RANK.EQ untuk mengetahui peringkat skor karyawan di dalam divisi.',
        formula: '=RANK.EQ(E3, $E$3:$E$20)'
      }
    ],
    takeaway: 'SUMPRODUCT dengan baris bobot terkunci ($) membuat rumus KPI tetap rapi meskipun Anda memiliki 10 atau 20 indikator penilaian.',
    quiz: {
      question: 'Untuk Fajar (90×40% + 85×35% + 95×25%), berapakah skor akhir yang dihitung oleh SUMPRODUCT?',
      options: ['88.5', '89.5', '90.0', '87.5'],
      answerIndex: 1,
      explanation: '36 + 29.75 + 23.75 = 89.5. Karena belum mencapai 90, predikatnya adalah "Baik".'
    }
  }
];
