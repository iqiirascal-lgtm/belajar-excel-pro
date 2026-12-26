window.ExcelAcademyData = window.ExcelAcademyData || {};

window.ExcelAcademyData.levels = [
  {
    id: 'lvl-0',
    number: 0,
    badge: 'Mulai dari 0',
    title: 'Fondasi Excel untuk Pemula Total',
    subtitle: 'Kenali layar, sel, input data, dan kunci $',
    color: 'green',
    lessons: [
      {
        id: 'l0-1',
        title: 'Anatomi Layar Excel & Konsep Sel',
        duration: '5 menit',
        xp: 20,
        summary: 'Pahami bagian utama Excel agar tidak bingung saat pertama kali membuka aplikasi.',
        sections: [
          {
            heading: '1. Workbook vs Worksheet',
            body: 'Bayangkan Excel seperti sebuah buku catatan kerja:',
            bullets: [
              '<strong>Workbook</strong>: File Excel itu sendiri (ekstensi <code>.xlsx</code>), ibarat satu buah buku.',
              '<strong>Worksheet (Sheet)</strong>: Halaman-halaman di dalam buku tersebut (misal: Sheet <code>Januari</code>, <code>Februari</code>, <code>Rekap</code>).',
              '<strong>Kolom (Column)</strong>: Garis tegak lurus berlabel huruf <code>A, B, C ... XFD</code> (total 16.384 kolom).',
              '<strong>Baris (Row)</strong>: Garis mendatar berlabel angka <code>1, 2, 3 ... 1.048.576</code>.',
              '<strong>Sel (Cell)</strong>: Kotak pertemuan Kolom dan Baris, misalnya <code>B3</code> berarti Kolom B, Baris 3.',
              '<strong>Range</strong>: Kumpulan beberapa sel sekaligus, ditulis dengan titik dua, contoh: <code>A1:C5</code>.'
            ]
          },
          {
            heading: '2. Bagian Layar yang Wajib Dikenali',
            bullets: [
              '<strong>Quick Access Toolbar</strong>: Tombol cepat di pojok kiri atas (Save, Undo, Redo).',
              '<strong>Ribbon & Tabs</strong>: Deretan menu utama (<code>Home</code>, <code>Insert</code>, <code>Formulas</code>, <code>Data</code>, dll).',
              '<strong>Name Box</strong>: Kotak di kiri atas tabel yang menampilkan alamat sel aktif (misal <code>C4</code>).',
              '<strong>Formula Bar (fx)</strong>: Tempat menulis dan melihat rumus asli di dalam sel.',
              '<strong>Status Bar</strong>: Pita paling bawah yang otomatis menghitung <em>Average</em>, <em>Count</em>, dan <em>Sum</em> saat Anda blok beberapa angka!'
            ]
          }
        ],
        tip: 'Klik kanan pada Status Bar di kanan bawah Excel untuk memunculkan statistik otomatis seperti Min, Max, dan Sum tanpa mengetik rumus apa pun.',
        quiz: {
          question: 'Penulisan range dari kolom A baris 2 sampai kolom C baris 10 yang benar adalah...',
          options: ['A2-C10', 'A2:C10', 'A2;C10', 'A2..C10'],
          answerIndex: 1,
          explanation: 'Di Excel, rentang sel (range) selalu dipisahkan dengan tanda titik dua (:), yaitu A2:C10.'
        }
      },
      {
        id: 'l0-2',
        title: 'Cara Input Data & Format Angka yang Benar',
        duration: '6 menit',
        xp: 25,
        summary: 'Hindari kesalahan fatal pemula: mengetik Rp atau titik manual sehingga angka tidak bisa dijumlahkan!',
        sections: [
          {
            heading: 'Aturan Emas Input Data di Excel',
            body: 'Excel membedakan tipe data secara otomatis berdasarkan posisi teks di dalam sel:',
            bullets: [
              '<strong>Teks (Text)</strong>: Otomatis rata <strong>Kiri</strong> (contoh: nama, kode barang, alamat).',
              '<strong>Angka & Tanggal (Number/Date)</strong>: Otomatis rata <strong>Kanan</strong>. Jika angka rata kiri, berarti Excel membacanya sebagai teks dan TIDAK bisa dijumlahkan!',
              '<strong>Rumus (Formula)</strong>: WAJIB diawali tanda sama dengan <code>=</code>.'
            ]
          },
          {
            heading: 'Jangan Ketik "Rp" atau Pemisah Ribuan Secara Manual!',
            body: 'Jika Anda mengetik <code>Rp 50.000</code> secara manual, Excel menganggapnya teks. Cara yang benar: ketik angka murni <code>50000</code>, lalu format dari menu <strong>Home → Number → Accounting / Currency</strong>.',
            table: {
              headers: ['Input Salah', 'Input Benar', 'Hasil Format Accounting'],
              rows: [
                ['Rp 50.000', '50000', 'Rp50.000'],
                ['15-Jan-26 (teks)', '15/01/2026', '15 Jan 2026'],
                ['08123456 (angka)', "'08123456", '08123456 (0 tidak hilang)']
              ]
            }
          }
        ],
        warning: 'Angka 0 di depan nomor HP atau NIK (seperti 0812...) akan hilang otomatis jika diketik biasa. Awali dengan tanda petik satu (\') misalnya \'08123456 atau ubah format sel ke Text terlebih dahulu.',
        quiz: {
          question: 'Agar angka 0 di depan nomor rekening "001245" tidak hilang saat diketik di Excel, apa yang harus dilakukan?',
          options: [
            'Ketik tanda sama dengan (=) di depan angka',
            'Ketik tanda petik satu (\') di depan angka atau ubah format ke Text',
            'Ketik spasi di depan angka',
            'Gunakan format Currency'
          ],
          answerIndex: 1,
          explanation: 'Tanda petik satu (\') atau format Text memberitahu Excel bahwa isi sel diperlakukan sebagai teks mentah sehingga angka 0 di depan tetap terjaga.'
        }
      },
      {
        id: 'l0-3',
        title: 'AutoFill, Flash Fill (Ctrl+E) & Paste Special',
        duration: '6 menit',
        xp: 25,
        summary: 'Kerja 10x lebih cepat mengisi nomor urut, tanggal, memisah nama, hingga menyalin hasil rumus saja.',
        sections: [
          {
            heading: '1. Fill Handle (Tarik Pojok Kanan Bawah Sel)',
            bullets: [
              'Ketik <code>1</code> di A1 dan <code>2</code> di A2, blok keduanya, lalu tarik kotak kecil di pojok kanan bawah ke bawah untuk membuat nomor urut otomatis.',
              'Ketik <code>Senin</code> atau <code>Januari</code> lalu tarik → otomatis berlanjut ke Selasa, Rabu / Februari, Maret.',
              'Klik dua kali (double-click) Fill Handle untuk mengisi rumus sampai baris paling bawah mengikuti kolom sebelahnya!'
            ]
          },
          {
            heading: '2. Flash Fill (Ctrl + E) — Fitur Ajaib!',
            body: 'Butuh memisahkan nama depan dari "Budi Santoso" atau menggabungkan email tanpa rumus? Ketik contoh 1-2 baris di kolom sebelah, lalu tekan <strong>Ctrl + E</strong>. Excel langsung menebak pola Anda untuk ribuan baris dalam 1 detik!'
          },
          {
            heading: '3. Paste Values (Ctrl + Alt + V → V)',
            body: 'Sering menyalin sel berisi rumus lalu hasilnya jadi error <code>#REF!</code> atau berubah angka? Gunakan <strong>Paste Values</strong> agar yang ditempel hanya angka/teks hasilnya saja, bukan rumusnya.'
          }
        ],
        tip: 'Gunakan shortcut Ctrl + D (Fill Down) untuk menyalin isi/rumus sel di atas ke sel yang diblok di bawahnya dalam sekejap.',
        quiz: {
          question: 'Shortcut keyboard untuk menjalankan Flash Fill guna memisahkan atau menggabungkan pola teks otomatis adalah...',
          options: ['Ctrl + F', 'Ctrl + E', 'Ctrl + T', 'Ctrl + Shift + L'],
          answerIndex: 1,
          explanation: 'Ctrl + E adalah shortcut untuk Flash Fill (juga tersedia di menu Data → Flash Fill).'
        }
      },
      {
        id: 'l0-4',
        title: 'Referensi Relatif vs Absolut ($A$1) — Wajib Paham!',
        duration: '7 menit',
        xp: 35,
        summary: 'Rahasia mengapa rumus sering rusak saat ditarik ke bawah, dan cara menguncinya dengan tombol F4.',
        sections: [
          {
            heading: 'Mengapa Tanda Dolar ($) Sangat Penting?',
            body: 'Secara default, saat rumus ditarik ke bawah, alamat sel ikut bergeser (disebut <strong>Referensi Relatif</strong>). Masalah muncul saat kita mengalikan banyak baris dengan <strong>satu sel patokan</strong> (misal tarif PPN 11% di sel <code>E1</code>).',
            table: {
              headers: ['Tipe Referensi', 'Contoh', 'Artinya Saat Ditarik'],
              rows: [
                ['Relatif', 'A2', 'Baris & kolom ikut bergeser'],
                ['Absolut Penuh', '$A$2', 'Kolom A & Baris 2 TERKUNCI mati'],
                ['Kunci Baris Saja', 'A$2', 'Kolom geser, Baris 2 terkunci'],
                ['Kunci Kolom Saja', '$A2', 'Kolom A terkunci, Baris geser']
              ]
            }
          },
          {
            heading: 'Contoh Kasus Tarif PPN 11% di Sel E1',
            body: 'Jika harga barang ada di kolom <code>B2:B10</code> dan tarif PPN 11% ada di <code>E1</code>:',
            formula: '=B2*$E$1',
            bullets: [
              'Letakkan kursor pada tulisan <code>E1</code> di Formula Bar, lalu tekan tombol <strong>F4</strong> (atau <strong>Fn + F4</strong> di beberapa laptop) untuk menambahkan tanda <code>$</code> secara otomatis.',
              'Saat ditarik ke baris 3, rumusnya menjadi <code>=B3*$E$1</code> — sel harga bergeser, tapi sel PPN tetap di <code>E1</code>!'
            ]
          }
        ],
        tip: 'Tekan tombol F4 berulang kali untuk berpindah mode: E1 → $E$1 → E$1 → $E1 → E1.',
        quiz: {
          question: 'Manakah penulisan rumus yang benar jika sel C2 dikalikan sel patokan H1 yang tidak boleh bergeser saat ditarik ke bawah maupun ke samping?',
          options: ['=C2*H1', '=C2*$H1', '=C2*H$1', '=C2*$H$1'],
          answerIndex: 3,
          explanation: 'Tanda $ di depan huruf kolom ($H) dan angka baris ($1) mengunci sel H1 secara absolut ke segala arah.'
        }
      }
    ]
  },
  {
    id: 'lvl-1',
    number: 1,
    badge: 'Rumus Dasar',
    title: 'Rumus Dasar Wajib Hafal Setiap Hari',
    subtitle: 'Matematika, Statistik Dasar, Teks & Tanggal',
    color: 'blue',
    lessons: [
      {
        id: 'l1-1',
        title: 'SUM, AVERAGE, COUNT, COUNTA, MIN & MAX',
        duration: '7 menit',
        xp: 30,
        summary: 'Enam rumus pondasi yang dipakai di hampir semua laporan penjualan, nilai, maupun keuangan.',
        sections: [
          {
            heading: 'Keluarga Rumus Agregasi Dasar',
            bullets: [
              '<code>=SUM(B2:B10)</code> → Menjumlahkan semua angka dalam range.',
              '<code>=AVERAGE(B2:B10)</code> → Menghitung rata-rata angka.',
              '<code>=COUNT(B2:B10)</code> → Menghitung banyaknya sel yang berisi <strong>angka saja</strong>.',
              '<code>=COUNTA(A2:A10)</code> → Menghitung semua sel yang <strong>tidak kosong</strong> (teks maupun angka). Sangat berguna menghitung jumlah karyawan/peserta!',
              '<code>=COUNTBLANK(B2:B10)</code> → Menghitung sel yang kosong (misal cek data belum diisi).',
              '<code>=MIN(B2:B10)</code> & <code>=MAX(B2:B10)</code> → Mencari nilai terendah & tertinggi.'
            ]
          },
          {
            heading: 'Shortcut AutoSum Super Cepat',
            body: 'Klik sel kosong tepat di bawah kolom angka, lalu tekan <strong>Alt + =</strong> (Windows) → Excel otomatis menuliskan <code>=SUM(...)</code> dan memblok seluruh angka di atasnya!',
            formula: '=SUM(B2:B6)'
          }
        ],
        tip: 'Perbedaan COUNT vs COUNTA sering keluar saat tes kerja! Ingat huruf "A" pada COUNTA = All (menghitung teks + angka), sedangkan COUNT hanya menghitung angka.',
        quiz: {
          question: 'Jika A1="Budi", A2=100, A3="" (kosong), A4="Siti", berapakah hasil =COUNTA(A1:A4)?',
          options: ['1', '2', '3', '4'],
          answerIndex: 2,
          explanation: 'COUNTA menghitung semua sel yang terisi (baik teks maupun angka). A1, A2, dan A4 terisi, sedangkan A3 kosong, jadi hasilnya 3.'
        }
      },
      {
        id: 'l1-2',
        title: 'Olah Teks: LEFT, RIGHT, MID, TRIM & PROPER',
        duration: '8 menit',
        xp: 35,
        summary: 'Membersihkan data berantakan dan mengambil kode produk/NIK secara otomatis.',
        sections: [
          {
            heading: 'Mengambil Sebagian Karakter Teks',
            body: 'Misalnya sel <code>A2</code> berisi kode barang <code>JKT-ELEC-045</code>:',
            bullets: [
              '<code>=LEFT(A2, 3)</code> → Mengambil 3 huruf dari kiri → hasil: <code>JKT</code>.',
              '<code>=RIGHT(A2, 3)</code> → Mengambil 3 huruf dari kanan → hasil: <code>045</code>.',
              '<code>=MID(A2, 5, 4)</code> → Mulai dari karakter ke-5, ambil 4 huruf → hasil: <code>ELEC</code>.',
              '<code>=LEN(A2)</code> → Menghitung total panjang karakter (termasuk spasi).'
            ]
          },
          {
            heading: 'Merapikan Teks Kotor & Menggabungkan Sel',
            bullets: [
              '<code>=TRIM(A2)</code> → Menghapus spasi berlebih di awal, akhir, dan spasi ganda di tengah teks. Wajib sebelum VLOOKUP!',
              '<code>=PROPER(A2)</code> → Mengubah huruf awal tiap kata jadi kapital (<code>budi santoso</code> → <code>Budi Santoso</code>).',
              '<code>=UPPER(A2)</code> / <code>=LOWER(A2)</code> → Semua huruf besar / semua kecil.',
              '<code>=A2 & " - " & B2</code> atau <code>=TEXTJOIN(", ", TRUE, A2:C2)</code> → Menggabungkan beberapa sel dengan pemisah.'
            ],
            formula: '=PROPER(TRIM(A2))'
          }
        ],
        warning: 'Hasil dari LEFT, RIGHT, dan MID selalu bertipe TEKS meskipun isinya angka (misal "045"). Jika ingin mengubahnya jadi angka untuk dihitung, bungkus dengan VALUE(), contoh: =VALUE(RIGHT(A2,3)).',
        quiz: {
          question: 'Jika sel A1 berisi "INV-2026-089", rumus untuk mengambil kata "2026" adalah...',
          options: ['=LEFT(A1,4)', '=MID(A1,5,4)', '=RIGHT(A1,4)', '=MID(A1,4,4)'],
          answerIndex: 1,
          explanation: 'Karakter ke-1 sampai ke-4 adalah "INV-". Angka "2026" dimulai di karakter ke-5 sepanjang 4 karakter: =MID(A1,5,4).'
        }
      },
      {
        id: 'l1-3',
        title: 'Rumus Tanggal, Masa Kerja & Hari Kerja',
        duration: '8 menit',
        xp: 35,
        summary: 'Hitung umur, masa kerja karyawan, tanggal jatuh tempo, dan jumlah hari kerja aktif.',
        sections: [
          {
            heading: 'Rumus Tanggal & Waktu Penting',
            bullets: [
              '<code>=TODAY()</code> → Tanggal hari ini otomatis (berubah tiap hari).',
              '<code>=NOW()</code> → Tanggal + jam saat ini.',
              '<code>=DAY(A2)</code>, <code>=MONTH(A2)</code>, <code>=YEAR(A2)</code> → Mengambil angka tanggal, bulan, atau tahun.',
              '<code>=EOMONTH(A2, 0)</code> → Mengambil tanggal terakhir di bulan tersebut (berguna untuk tanggal tutup buku/jatuh tempo).',
              '<code>=EDATE(A2, 3)</code> → Menambah 3 bulan dari tanggal di A2 (misal masa kontrak 3 bulan).'
            ]
          },
          {
            heading: 'Menghitung Umur / Lama Kerja & Hari Kerja Kantor',
            bullets: [
              '<code>=DATEDIF(Tgl_Masuk, TODAY(), "Y")</code> → Menghitung selisih tahun penuh (umur atau masa kerja dalam tahun). Ganti <code>"Y"</code> dengan <code>"M"</code> untuk bulan atau <code>"D"</code> untuk hari.',
              '<code>=NETWORKDAYS(Tgl_Mulai, Tgl_Selesai, Range_Libur)</code> → Menghitung jumlah hari kerja Senin–Jumat secara otomatis dikurangi daftar tanggal merah!'
            ],
            formula: '=DATEDIF(B2, TODAY(), "Y") & " Tahun"'
          }
        ],
        tip: 'Fungsi DATEDIF tidak muncul di daftar autocomplete Excel saat diketik, tapi tetap berfungsi 100% jika Anda mengetiknya lengkap dengan tanda kurung!',
        quiz: {
          question: 'Rumus yang paling tepat dipakai HRD untuk menghitung jumlah hari kerja aktif (tidak termasuk Sabtu & Minggu serta tanggal merah) antara B2 dan C2 adalah...',
          options: ['=C2-B2', '=DATEDIF(B2,C2,"D")', '=NETWORKDAYS(B2,C2,Libur)', '=WORKDAY(B2,C2)'],
          answerIndex: 2,
          explanation: 'NETWORKDAYS menghitung jumlah hari kerja Senin-Jumat antara dua tanggal dan otomatis memotong daftar hari libur nasional yang ditentukan.'
        }
      },
      {
        id: 'l1-4',
        title: 'Pemisah Argumen: Koma (,) vs Titik Koma (;)',
        duration: '4 menit',
        xp: 20,
        summary: 'Kenapa rumus dari internet sering error saat di-copy ke Excel Anda? Ini penyebab dan solusinya!',
        sections: [
          {
            heading: 'Perbedaan Pengaturan Regional Windows',
            body: 'Banyak pemula stres karena rumus benar tapi ditolak Excel dengan pesan <em>"There\'s a problem with this formula"</em>. Penyebab utamanya adalah pemisah argumen:',
            bullets: [
              '<strong>Regional Indonesia / Eropa</strong>: Memakai <strong>titik koma (<code>;</code>)</strong> → <code>=SUM(A1;B1)</code> dan koma untuk desimal (<code>12,5</code>).',
              '<strong>Regional English (US)</strong>: Memakai <strong>koma (<code>,</code>)</strong> → <code>=SUM(A1,B1)</code> dan titik untuk desimal (<code>12.5</code>).'
            ]
          },
          {
            heading: 'Cara Cepat Cek Pemisah di Laptop Anda',
            body: 'Ketik <code>=IF(</code> di sembarang sel lalu lihat kotak petunjuk kecil (tooltip) di bawahnya. Jika tertulis <code>IF(logical_test; [value_if_true]; ...)</code> maka Excel Anda memakai titik koma (<code>;</code>).'
          }
        ],
        tip: 'Selalu perhatikan tooltip sintaks yang muncul di bawah sel saat mengetik rumus — itu panduan paling akurat sesuai setting komputer Anda.',
        quiz: {
          question: 'Jika komputer menggunakan Regional Indonesia, penulisan rumus IF yang benar adalah...',
          options: [
            '=IF(A1>70, "Lulus", "Gagal")',
            '=IF(A1>70; "Lulus"; "Gagal")',
            '=IF(A1>70: "Lulus": "Gagal")',
            '=IF(A1>70 | "Lulus" | "Gagal")'
          ],
          answerIndex: 1,
          explanation: 'Regional Indonesia menggunakan titik koma (;) sebagai pemisah argumen dalam rumus Excel.'
        }
      }
    ]
  },
  {
    id: 'lvl-2',
    number: 2,
    badge: 'Logika & Error',
    title: 'Logika Keputusan & Penanganan Error',
    subtitle: 'IF, IFS, AND, OR, IFERROR & arti semua error',
    color: 'purple',
    lessons: [
      {
        id: 'l2-1',
        title: 'Logika IF Tunggal, IF Bertingkat & IFS',
        duration: '9 menit',
        xp: 40,
        summary: 'Buat keputusan otomatis: Lulus/Remedial, Bonus/Tidak, hingga Grade A/B/C/D.',
        sections: [
          {
            heading: 'Struktur Dasar IF',
            body: '<code>=IF(Syarat, Hasil_Jika_Benar, Hasil_Jika_Salah)</code>. Ingat: teks wajib diapit tanda kutip ganda <code>"..."</code>, sedangkan angka tidak perlu.',
            formula: '=IF(B2>=75, "Lulus", "Remedial")'
          },
          {
            heading: 'IF Bertingkat (Nested IF) vs IFS Modern',
            body: 'Untuk lebih dari 2 kondisi, misalnya Grade nilai (≥85 = A, ≥75 = B, ≥60 = C, selain itu D):',
            formula: '=IF(B2>=85, "A", IF(B2>=75, "B", IF(B2>=60, "C", "D")))',
            bullets: [
              '<strong>Cara Baru (Excel 2019/365) pakai IFS</strong> — lebih rapi tanpa kurung bertumpuk:',
              '<code>=IFS(B2>=85, "A", B2>=75, "B", B2>=60, "C", TRUE, "D")</code>',
              'Bagian <code>TRUE, "D"</code> di akhir berfungsi sebagai nilai default ("selain itu").'
            ]
          }
        ],
        warning: 'Saat membuat IF bertingkat dengan angka bertingkat (>=), mulai dari angka PALING BESAR ke kecil (85 → 75 → 60), atau dari paling kecil ke besar secara konsisten agar syarat tidak tertabrak.',
        quiz: {
          question: 'Jika C2 bernilai 80, apakah hasil rumus =IF(C2>=85,"A",IF(C2>=75,"B","C"))?',
          options: ['A', 'B', 'C', 'Error'],
          answerIndex: 1,
          explanation: 'C2=80 tidak memenuhi >=85, lalu dicek syarat kedua >=75 yang bernilai TRUE, sehingga hasilnya "B".'
        }
      },
      {
        id: 'l2-2',
        title: 'Kombinasi AND, OR & NOT di Dalam IF',
        duration: '8 menit',
        xp: 40,
        summary: 'Tangani syarat ganda di kantor, misalnya bonus cair jika target penjualan tercapai DAN absensi aman.',
        sections: [
          {
            heading: 'Kapan Pakai AND vs OR?',
            bullets: [
              '<strong>AND(syarat1, syarat2, ...)</strong>: Bernilai BENAR hanya jika <strong>SEMUA</strong> syarat terpenuhi.',
              '<strong>OR(syarat1, syarat2, ...)</strong>: Bernilai BENAR jika <strong>MINIMAL SATU</strong> syarat terpenuhi.',
              '<strong>NOT(syarat)</strong>: Membalik hasil logika (Benar jadi Salah).'
            ]
          },
          {
            heading: 'Contoh Nyata HRD & Sales',
            body: 'Karyawan mendapat Bonus jika Omzet (<code>B2</code>) ≥ 50 juta <strong>DAN</strong> Kehadiran (<code>C2</code>) ≥ 95%:',
            formula: '=IF(AND(B2>=50000000, C2>=0.95), "Dapat Bonus", "Belum")',
            bullets: [
              'Contoh <strong>OR</strong>: Diskon 10% diberikan jika pelanggan adalah Member (<code>D2="Ya"</code>) <strong>ATAU</strong> total belanja ≥ 500rb (<code>E2>=500000</code>):',
              '<code>=IF(OR(D2="Ya", E2>=500000), 0.1, 0)</code>'
            ]
          }
        ],
        tip: 'Di Excel, persentase 95% sama nilainya dengan angka desimal 0.95. Anda bisa menulis 95% langsung atau 0.95 di dalam rumus.',
        quiz: {
          question: 'Rumus untuk memberi label "Prioritas" jika Status="VIP" ATAU Belanja>1000000 adalah...',
          options: [
            '=IF(AND(A2="VIP", B2>1000000), "Prioritas", "Reguler")',
            '=IF(OR(A2="VIP", B2>1000000), "Prioritas", "Reguler")',
            '=OR(IF(A2="VIP", "Prioritas"), B2>1000000)',
            '=IF(A2="VIP" OR B2>1000000, "Prioritas", "Reguler")'
          ],
          answerIndex: 1,
          explanation: 'Fungsi OR membungkus kedua kondisi di dalam argumen pertama IF: OR(A2="VIP", B2>1000000).'
        }
      },
      {
        id: 'l2-3',
        title: 'Memahami Semua Kode Error & IFERROR',
        duration: '6 menit',
        xp: 30,
        summary: 'Jangan panik lihat #N/A atau #VALUE! Pahami artinya dan rapikan laporan dengan IFERROR.',
        sections: [
          {
            heading: 'Kamus 7 Error Paling Sering Muncul di Excel',
            table: {
              headers: ['Kode Error', 'Penyebab Utama', 'Cara Mengatasinya'],
              rows: [
                ['#DIV/0!', 'Membagi angka dengan 0 atau sel kosong', 'Bungkus dengan IFERROR(..., 0)'],
                ['#N/A', 'Data tidak ditemukan oleh VLOOKUP/XLOOKUP', 'Cek spasi (TRIM) atau format teks vs angka'],
                ['#VALUE!', 'Salah tipe data (misal teks dikali angka)', 'Pastikan tidak ada huruf/spasi di sel angka'],
                ['#REF!', 'Sel referensi terhapus / kolom didelete', 'Undo (Ctrl+Z) atau perbaiki range rumus'],
                ['#NAME?', 'Salah ketik nama rumus / lupa tanda kutip teks', 'Cek ejaan rumus (misal VLOKUP -> VLOOKUP)'],
                ['#NUM!', 'Angka tidak valid (misal akar minus)', 'Periksa input angka logis'],
                ['######', 'Kolom terlalu sempit untuk tampilkan angka', 'Double-click batas kanan header kolom']
              ]
            }
          },
          {
            heading: 'Membuat Laporan Bersih dengan IFERROR',
            body: 'Daripada membiarkan tulisan <code>#DIV/0!</code> atau <code>#N/A</code> merusak tampilan laporan bos, bungkus rumus utama dengan <code>IFERROR</code>:',
            formula: '=IFERROR(B2/C2, 0)'
          }
        ],
        warning: 'Jangan membungkus SEMUA rumus secara membabi buta dengan IFERROR saat masih tahap pembuatan, karena bisa menyembunyikan bug yang sebenarnya perlu diperbaiki!',
        quiz: {
          question: 'Error #NAME? muncul pada sel ketika Anda menulis rumus. Apa penyebab paling umum?',
          options: [
            'Membagi angka dengan nol',
            'Salah mengeja nama fungsi atau lupa tanda kutip pada teks',
            'Lebar kolom kurang lebar',
            'Sel tujuan terhapus'
          ],
          answerIndex: 1,
          explanation: '#NAME? berarti Excel tidak mengenali nama fungsi (typo) atau teks tanpa tanda kutip yang dikira nama range.'
        }
      }
    ]
  },
  {
    id: 'lvl-3',
    number: 3,
    badge: 'Wajib Perusahaan',
    title: 'Rumus Andalan Dunia Kerja & Perusahaan',
    subtitle: 'SUMIFS, VLOOKUP, INDEX+MATCH, XLOOKUP, SUMPRODUCT',
    color: 'amber',
    lessons: [
      {
        id: 'l3-1',
        title: 'SUMIF, SUMIFS, COUNTIF & COUNTIFS',
        duration: '9 menit',
        xp: 45,
        summary: 'Rumus nomor 1 untuk membuat rekap penjualan per cabang, per produk, atau menghitung absensi.',
        sections: [
          {
            heading: '1. Satu Syarat vs Banyak Syarat',
            bullets: [
              '<code>COUNTIF(range, kriteria)</code> → Menghitung frekuensi kemunculan data (misal berapa kali "Jakarta" muncul).',
              '<code>SUMIF(range_kriteria, kriteria, range_jumlah)</code> → Menjumlahkan nilai berdasarkan 1 syarat.',
              '<code>SUMIFS(range_jumlah, range_kriteria1, kriteria1, range_kriteria2, kriteria2)</code> → Menjumlahkan dengan <strong>banyak syarat</strong> sekaligus!'
            ]
          },
          {
            heading: 'Perhatikan Urutan Argumen SUMIF vs SUMIFS!',
            body: 'Pada <code>SUMIF</code>, kolom yang dijumlahkan ada di <strong>akhir</strong>. Pada <code>SUMIFS</code>, kolom yang dijumlahkan justru ada di <strong>paling depan</strong>!',
            formula: '=SUMIFS(D2:D100, A2:A100, "Jakarta", B2:B100, "Laptop")',
            bullets: [
              'Rumus di atas menghitung total omzet (<code>D2:D100</code>) khusus cabang <strong>Jakarta</strong> (<code>A2:A100</code>) untuk produk <strong>Laptop</strong> (<code>B2:B100</code>).',
              'Untuk kriteria perbandingan di dalam SUMIF/COUNTIF, gunakan tanda kutip: <code>">100000"</code> atau <code>">"&F1</code>.'
            ]
          }
        ],
        tip: 'Biasakan langsung memakai SUMIFS & COUNTIFS walaupun syaratnya baru satu. Kelebihannya: jika suatu saat atasan minta tambah syarat kedua, Anda tinggal menambahkannya di belakang tanpa mengubah struktur rumus!',
        quiz: {
          question: 'Pada rumus =SUMIFS(E2:E50, B2:B50, "Bandung", C2:C50, ">10"), range manakah yang nilainya dijumlahkan?',
          options: ['B2:B50', 'C2:C50', 'E2:E50', 'Tidak ada'],
          answerIndex: 2,
          explanation: 'Di SUMIFS, argumen paling pertama (sum_range) selalu merupakan range angka yang ingin dijumlahkan, yaitu E2:E50.'
        }
      },
      {
        id: 'l3-2',
        title: 'VLOOKUP & HLOOKUP — Senjata Utama Admin & HR',
        duration: '10 menit',
        xp: 50,
        summary: 'Gabungkan dua tabel berbeda secara otomatis tanpa copy-paste manual satu per satu.',
        sections: [
          {
            heading: 'Sintaks VLOOKUP yang Wajib Hafal',
            body: '<code>=VLOOKUP(Nilai_Kunci, Tabel_Referensi, Nomor_Kolom, [FALSE/0])</code>',
            formula: '=VLOOKUP(A2, $F$2:$H$20, 3, FALSE)',
            bullets: [
              '<strong>Nilai_Kunci (lookup_value)</strong>: Sel kode/ID yang sama-sama ada di kedua tabel.',
              '<strong>Tabel_Referensi (table_array)</strong>: Blok tabel sumber dan <strong>WAJIB kunci dengan F4 ($)</strong>! Kolom kunci harus berada di paling kiri tabel referensi.',
              '<strong>Nomor_Kolom (col_index_num)</strong>: Urutan kolom hasil yang ingin diambil (1, 2, 3...).',
              '<strong>FALSE atau 0</strong>: Pencarian sama persis (Exact Match). Gunakan ini untuk 99% kasus kerja!'
            ]
          },
          {
            heading: 'Apa bedanya dengan HLOOKUP?',
            body: 'VLOOKUP (Vertical) mencari data pada tabel yang judulnya menyamping (kolom), sedangkan HLOOKUP (Horizontal) dipakai jika tabel referensinya memanjang ke samping dan judul barisnya di sebelah kiri.'
          }
        ],
        warning: 'Kelemahan klasik VLOOKUP: tidak bisa mengambil data di sebelah KIRI kolom kunci, dan rumusnya rusak jika Anda menyisipkan kolom baru di tengah tabel referensi. Solusinya ada di pelajaran berikutnya: INDEX+MATCH atau XLOOKUP!',
        quiz: {
          question: 'Mengapa argumen ke-4 VLOOKUP hampir selalu diisi 0 atau FALSE saat mencari data karyawan atau produk?',
          options: [
            'Agar rumus berjalan lebih lambat tapi aman',
            'Agar Excel mencari kecocokan nilai yang sama persis (Exact Match)',
            'Agar VLOOKUP bisa mencari ke arah kiri',
            'Agar hasil otomatis dibulatkan'
          ],
          answerIndex: 1,
          explanation: 'FALSE (atau 0) memerintahkan Excel melakukan pencarian Exact Match sehingga tidak salah mengambil data terdekat.'
        }
      },
      {
        id: 'l3-3',
        title: 'INDEX + MATCH — Kombinasi Sakti Anti-Rusak',
        duration: '9 menit',
        xp: 50,
        summary: 'Melampaui batas VLOOKUP: bisa cari ke kiri, lebih cepat di file besar, dan aman saat sisip kolom.',
        sections: [
          {
            heading: 'Cara Kerja Dua Fungsi Ini',
            bullets: [
              '<strong>MATCH(kunci, range_kolom_kunci, 0)</strong> → Memberitahu di <em>baris ke berapa</em> kunci tersebut berada (menghasilkan angka posisi, misal <code>4</code>).',
              '<strong>INDEX(range_hasil, nomor_baris)</strong> → Mengambil isi sel dari kolom hasil pada baris ke-4 tersebut.'
            ]
          },
          {
            heading: 'Digabung Jadi Satu Rumus Super',
            formula: '=INDEX($E$2:$E$50, MATCH(A2, $G$2:$G$50, 0))',
            bullets: [
              'Kolom hasil (<code>E</code>) bahkan boleh berada di sebelah KIRI kolom kunci (<code>G</code>)!',
              'Jika Anda menambah/menghapus kolom di antara E dan G, referensi Excel otomatis ikut menyesuaikan sehingga rumus tidak rusak.'
            ]
          }
        ],
        tip: 'Di tes wawancara Data Analyst atau Finance, kandidat yang bisa menulis INDEX + MATCH (bahkan 2-way lookup baris & kolom) selalu mendapat nilai plus besar!',
        quiz: {
          question: 'Fungsi MATCH(..., ..., 0) menghasilkan output berupa...',
          options: [
            'Teks nama produk yang dicari',
            'Angka posisi urutan baris/kolom ditemukannya data',
            'Nilai TRUE atau FALSE',
            'Total penjumlahan data yang cocok'
          ],
          answerIndex: 1,
          explanation: 'MATCH mengembalikan angka posisi relatif (misalnya baris ke-5) tempat nilai kunci ditemukan dalam range.'
        }
      },
      {
        id: 'l3-4',
        title: 'XLOOKUP — Standar Modern Pengganti VLOOKUP',
        duration: '7 menit',
        xp: 45,
        summary: 'Lebih singkat, bisa cari ke kiri/kanan, dan sudah punya fitur anti-#N/A bawaan.',
        sections: [
          {
            heading: 'Kenapa XLOOKUP (Excel 2021/365) Jauh Lebih Mudah?',
            body: '<code>=XLOOKUP(Kunci, Kolom_Kunci, Kolom_Hasil, [Jika_Tidak_Ketemu])</code>',
            formula: '=XLOOKUP(A2, $G$2:$G$50, $E$2:$E$50, "Tidak Ada")',
            bullets: [
              'Tidak perlu menghitung nomor kolom (1, 2, 3...) seperti VLOOKUP.',
              'Default-nya sudah Exact Match (tidak perlu ketik <code>,0</code> atau <code>,FALSE</code> lagi).',
              'Argumen ke-4 langsung menggantikan <code>IFERROR</code> jika data tidak ditemukan!',
              'Bisa mencari dari bawah ke atas (mode <code>-1</code>) untuk mengambil transaksi terbaru.'
            ]
          }
        ],
        warning: 'Pastikan rekan kerja atau klien yang membuka file Anda menggunakan Excel 2021 atau Microsoft 365. Jika file dibuka di Excel 2016/2019 lama, XLOOKUP akan tampil sebagai _xlfn.XLOOKUP.',
        quiz: {
          question: 'Kelebihan argumen ke-4 pada XLOOKUP adalah...',
          options: [
            'Mengurutkan hasil dari Z ke A',
            'Menentukan teks/nilai alternatif jika data tidak ditemukan tanpa perlu IFERROR',
            'Menghitung jumlah data yang cocok',
            'Mengunci sel secara absolut'
          ],
          answerIndex: 1,
          explanation: 'Argumen ke-4 ([if_not_found]) pada XLOOKUP otomatis menggantikan pesan error #N/A dengan teks atau angka pilihan kita.'
        }
      },
      {
        id: 'l3-5',
        title: 'SUMPRODUCT & Pembulatan Keuangan (ROUND)',
        duration: '7 menit',
        xp: 35,
        summary: 'Hitung total omzet atau skor berbobot dalam 1 sel tanpa kolom bantuan, plus teknik pembulatan invoice.',
        sections: [
          {
            heading: '1. SUMPRODUCT untuk Omzet & Nilai Berbobot',
            body: 'Misal kolom Qty ada di <code>B2:B10</code> dan Harga Satuan di <code>C2:C10</code>. Daripada membuat kolom subtotal lalu di-SUM, cukup satu rumus:',
            formula: '=SUMPRODUCT(B2:B10, C2:C10)',
            bullets: [
              'Excel mengalikan <code>B2*C2 + B3*C3 + ... + B10*C10</code> lalu menjumlahkannya otomatis!'
            ]
          },
          {
            heading: '2. Pembulatan Asli vs Tampilan Saja',
            body: 'Mengklik tombol <em>Decrease Decimal</em> di menu Home hanya menyembunyikan angka di layar, tapi aslinya masih ada desimal tersembunyi (sering bikin selisih Rp 1 di laporan keuangan!). Gunakan rumus:',
            bullets: [
              '<code>=ROUND(A2, 0)</code> → Pembulatan normal ke bilangan bulat terdekat.',
              '<code>=ROUNDUP(A2, -3)</code> → Selalu bulatkan ke atas ke ribuan terdekat (misal <code>12.200</code> jadi <code>13.000</code>).',
              '<code>=ROUNDDOWN(A2, 0)</code> → Selalu bulatkan ke bawah.'
            ]
          }
        ],
        tip: 'Angka negatif pada jumlah digit ROUND (misal -2 atau -3) sangat berguna untuk membulatkan harga ke ratusan (-2) atau ribuan (-3) terdekat!',
        quiz: {
          question: 'Apakah hasil dari =ROUND(14650, -3)?',
          options: ['14.650', '14.000', '15.000', '14.700'],
          answerIndex: 2,
          explanation: 'Digit -3 membulatkan ke kelipatan 1.000 terdekat. Karena 650 >= 500, maka 14.650 dibulatkan menjadi 15.000.'
        }
      }
    ]
  },
  {
    id: 'lvl-4',
    number: 4,
    badge: 'Analisis & Visual',
    title: 'Tabel, Validasi, Conditional Formatting & PivotTable',
    subtitle: 'Ubah ribuan baris data menjadi dashboard eksekutif',
    color: 'green',
    lessons: [
      {
        id: 'l4-1',
        title: 'Excel Table (Ctrl + T) — Kebiasaan Para Profesional',
        duration: '6 menit',
        xp: 35,
        summary: 'Jangan biarkan data mentah hanya berupa range biasa. Ubah jadi Table resmi dalam 1 detik!',
        sections: [
          {
            heading: '5 Alasan Wajib Tekan Ctrl + T pada Tabel Data',
            bullets: [
              '<strong>Header Selalu Terlihat</strong>: Saat scroll ke bawah, nama kolom otomatis menggantikan huruf A, B, C di atas.',
              '<strong>Rumus Auto-Copy</strong>: Ketik rumus di satu baris, seluruh baris di kolom itu otomatis terisi.',
              '<strong>Otomatis Melebar (Dynamic Range)</strong>: Saat ada baris data baru di bawah, rumus SUMIFS maupun PivotTable yang terhubung ke Table langsung ikut update saat di-Refresh.',
              '<strong>Total Row</strong>: Centang <em>Total Row</em> di tab <em>Table Design</em> untuk memunculkan baris total instan.',
              '<strong>Bisa Pakai Slicer</strong>: Tombol filter visual warna-warni yang elegan.'
            ]
          }
        ],
        tip: 'Beri nama tabel yang jelas di tab Table Design → Table Name (misal: tbl_Penjualan), jangan biarkan bernama Table1 agar rumus mudah dibaca.',
        quiz: {
          question: 'Shortcut keyboard untuk mengubah rentang data biasa menjadi Excel Table resmi adalah...',
          options: ['Ctrl + L', 'Ctrl + T', 'Ctrl + Shift + T', 'Alt + T'],
          answerIndex: 1,
          explanation: 'Ctrl + T (Create Table) adalah shortcut tercepat untuk mengubah range data menjadi Excel Table.'
        }
      },
      {
        id: 'l4-2',
        title: 'Conditional Formatting: Penanda Warna Otomatis',
        duration: '7 menit',
        xp: 35,
        summary: 'Buat sel otomatis menyala merah jika stok kritis, jatuh tempo lewat, atau nilai di bawah target.',
        sections: [
          {
            heading: 'Fitur Favorit di Home → Conditional Formatting',
            bullets: [
              '<strong>Highlight Cells Rules</strong>: Warnai otomatis sel yang <em>Less Than</em> (misal stok < 10), <em>Duplicate Values</em> (cari data ganda instan!), atau <em>Text that Contains</em>.',
              '<strong>Data Bars & Color Scales</strong>: Menampilkan grafik batang mini langsung di dalam sel angka.',
              '<strong>New Rule → Use a Formula</strong>: Warnai satu baris penuh jika status di kolom F = "Terlambat" dengan rumus <code>=$F2="Terlambat"</code> (perhatikan tanda <code>$</code> hanya di huruf kolom!).'
            ]
          }
        ],
        warning: 'Untuk mencari nomor invoice atau NIK ganda dalam hitungan detik, blok kolom tersebut lalu klik Home → Conditional Formatting → Highlight Cells Rules → Duplicate Values!',
        quiz: {
          question: 'Menu tercepat untuk menandai sel yang isinya kembar/ganda dengan warna merah secara otomatis adalah...',
          options: [
            'Data → Text to Columns',
            'Home → Conditional Formatting → Highlight Cells Rules → Duplicate Values',
            'Review → Protect Sheet',
            'Formulas → Name Manager'
          ],
          answerIndex: 1,
          explanation: 'Conditional Formatting → Duplicate Values menandai semua nilai duplikat tanpa menghapus datanya terlebih dahulu.'
        }
      },
      {
        id: 'l4-3',
        title: 'Data Validation & Dropdown List Anti-Typo',
        duration: '7 menit',
        xp: 35,
        summary: 'Cegah kesalahan ketik staf dengan membuat pilihan dropdown dan batasan input.',
        sections: [
          {
            heading: 'Cara Membuat Dropdown List di Sel',
            bullets: [
              'Blok sel/kolom tujuan (misal kolom Status atau Cabang).',
              'Buka tab <strong>Data → Data Validation</strong>.',
              'Pada bagian <em>Allow</em>, pilih <strong>List</strong>.',
              'Pada kolom <em>Source</em>, ketik pilihan dipisah koma (misal: <code>Lunas,Belum Lunas,Batal</code>) ATAU pilih range daftar cabang di sheet lain (misal <code>=Master!$A$2:$A$10</code>).',
              'Klik OK — sekarang muncul panah dropdown rapi di setiap sel!'
            ]
          },
          {
            heading: 'Cegah Input Angka/Tanggal Ngawur',
            body: 'Anda juga bisa membatasi kolom Qty hanya boleh diisi <em>Whole Number</em> antara 1 sampai 1000, atau menampilkan pesan peringatan khusus di tab <em>Error Alert</em>.'
          }
        ],
        tip: 'Dropdown List sangat penting sebelum membuat SUMIFS atau PivotTable, karena perbedaan ketik "JKT" vs "Jakarta" vs "Jakarta " akan mengacaukan rekap laporan!',
        quiz: {
          question: 'Pada jendela Data Validation, opsi apa yang dipilih di kolom "Allow" untuk membuat menu pilihan dropdown?',
          options: ['Any Value', 'Whole Number', 'List', 'Custom'],
          answerIndex: 2,
          explanation: 'Memilih Allow: List memungkinkan kita menentukan daftar pilihan yang tampil sebagai dropdown di dalam sel.'
        }
      },
      {
        id: 'l4-4',
        title: 'Sort, Filter & Remove Duplicates dengan Aman',
        duration: '6 menit',
        xp: 30,
        summary: 'Urutkan peringkat penjualan, saring data cepat, dan bersihkan baris duplikat.',
        sections: [
          {
            heading: 'Aturan Penting Sebelum Mengurutkan (Sort)',
            bullets: [
              'Cukup klik <strong>1 sel saja</strong> di dalam tabel lalu tekan Sort/Filter. Jangan blok hanya 1 kolom saja lalu klik Sort, karena baris kolom lain bisa tidak ikut bergeser (data jadi tertukar!).',
              'Shortcut pasang/lepas Filter: <strong>Ctrl + Shift + L</strong>.',
              '<strong>Custom Sort (Data → Sort)</strong>: Urutkan berdasarkan 2 level sekaligus, misalnya urutkan per <em>Cabang (A-Z)</em> dulu, lalu di dalam tiap cabang urutkan <em>Omzet (Terbesar ke Terkecil)</em>.'
            ]
          },
          {
            heading: 'Hapus Duplikat (Data → Remove Duplicates)',
            body: 'Centang kolom yang menjadi kunci unik (misal Nomor Invoice atau Email). Excel akan menghapus baris kembar dan menyisakan data unik pertama.'
          }
        ],
        warning: 'Selalu duplikat (backup) sheet sebelum menjalankan Remove Duplicates karena tindakan ini langsung menghapus baris data!',
        quiz: {
          question: 'Shortcut keyboard untuk mengaktifkan atau menonaktifkan tombol Filter pada header tabel adalah...',
          options: ['Ctrl + F', 'Ctrl + Shift + L', 'Alt + F4', 'Ctrl + K'],
          answerIndex: 1,
          explanation: 'Ctrl + Shift + L adalah shortcut resmi untuk mengaktifkan/mematikan AutoFilter.'
        }
      },
      {
        id: 'l4-5',
        title: 'PivotTable & PivotChart: Laporan Manajer dalam 2 Menit',
        duration: '12 menit',
        xp: 60,
        summary: 'Skill paling dicari perusahaan! Rangkum puluhan ribu baris transaksi tanpa menulis satu rumus pun.',
        sections: [
          {
            heading: 'Syarat Data Sebelum Membuat PivotTable',
            bullets: [
              'Setiap kolom wajib punya judul (header) di baris pertama dan tidak boleh ada header kosong.',
              'Jangan ada sel yang di-<strong>Merge & Center</strong> di dalam tabel data mentah!',
              'Klik satu sel di tabel → tab <strong>Insert → PivotTable</strong> → OK.'
            ]
          },
          {
            heading: 'Memahami 4 Kotak Ajaib PivotTable Fields',
            bullets: [
              '<strong>Rows</strong>: Kategori yang ingin ditampilkan ke bawah (misal: Cabang / Nama Sales).',
              '<strong>Columns</strong>: Kategori menyamping (misal: Bulan / Kategori Produk).',
              '<strong>Values</strong>: Angka yang ingin dihitung (misal: Omzet, Qty). Bisa klik kanan → <em>Show Values As → % of Grand Total</em> untuk melihat kontribusi persen!',
              '<strong>Filters</strong>: Penyaring utama di atas laporan (misal Tahun).'
            ]
          },
          {
            heading: 'Bikin Dashboard Interaktif dengan Slicer & PivotChart',
            body: 'Klik di dalam PivotTable → buka tab <strong>PivotTable Analyze</strong> → klik <strong>Insert Slicer</strong> (pilih Cabang & Kategori) dan klik <strong>PivotChart</strong>. Kini atasan Anda cukup klik tombol Slicer untuk melihat grafik berubah real-time!'
          }
        ],
        tip: 'Jika data sumber bertambah/berubah, PivotTable tidak otomatis update sendiri. Wajib klik kanan pada PivotTable → Refresh (atau Alt + F5)!',
        quiz: {
          question: 'Di PivotTable Fields, kolom "Total Penjualan" (angka) paling tepat ditarik ke area mana?',
          options: ['Filters', 'Columns', 'Rows', 'Values'],
          answerIndex: 3,
          explanation: 'Area Values digunakan untuk field numerik yang akan dijumlahkan (Sum), dihitung (Count), atau dirata-rata (Average).'
        }
      }
    ]
  },
  {
    id: 'lvl-5',
    number: 5,
    badge: 'Level Pro',
    title: 'Dynamic Array, Keuangan & Power Query',
    subtitle: 'FILTER, UNIQUE, PMT, Power Query & Macro Dasar',
    color: 'purple',
    lessons: [
      {
        id: 'l5-1',
        title: 'Dynamic Array: UNIQUE, SORT, FILTER & TEXTSPLIT',
        duration: '9 menit',
        xp: 50,
        summary: 'Rumus generasi baru Excel 365 yang hasilnya otomatis tumpah (Spill) ke banyak sel sekaligus.',
        sections: [
          {
            heading: '4 Rumus Dynamic Array Paling Berguna',
            bullets: [
              '<code>=UNIQUE(A2:A100)</code> → Mengambil daftar unik tanpa duplikat secara dinamis (otomatis update jika ada data baru).',
              '<code>=SORT(A2:C20, 3, -1)</code> → Mengurutkan tabel berdasarkan kolom ke-3 secara menurun (-1 = Z-A / Terbesar).',
              '<code>=FILTER(A2:D50, C2:C50="Lunas", "Kosong")</code> → Menyaring dan menampilkan seluruh baris yang statusnya Lunas ke tabel baru secara otomatis!',
              '<code>=TEXTSPLIT(A2, ",")</code> → Memecah teks yang dipisah koma ke beberapa sel sekaligus.'
            ],
            formula: '=SORT(FILTER(A2:D50, (B2:B50="Jakarta")*(D2:D50>1000000)), 4, -1)'
          }
        ],
        warning: 'Jika muncul error #SPILL!, artinya di bawah atau di samping rumus ada sel berisi teks/angka yang menghalangi area tumpahan hasil rumus. Hapus sel penghalang tersebut.',
        quiz: {
          question: 'Error #SPILL! pada rumus FILTER atau UNIQUE terjadi karena...',
          options: [
            'Rumus salah ketik',
            'Ada sel berisi data yang menghalangi area hasil rumus yang otomatis melebar',
            'Data melebihi 100 baris',
            'Tipe data harus berupa tanggal'
          ],
          answerIndex: 1,
          explanation: 'Dynamic Array membutuhkan ruang kosong di bawah/kanannya untuk menumpahkan hasil; jika ada sel terisi, muncul #SPILL!.'
        }
      },
      {
        id: 'l5-2',
        title: 'Rumus Keuangan Kantor: PMT, FV & PV',
        duration: '8 menit',
        xp: 45,
        summary: 'Hitung cicilan kredit bulanan, target tabungan masa depan, dan nilai investasi.',
        sections: [
          {
            heading: 'Menghitung Cicilan Bulanan dengan PMT',
            body: 'Misal perusahaan mengambil kredit mesin Rp 120.000.000 dengan bunga 12% per tahun selama 3 tahun (36 bulan):',
            formula: '=PMT(12%/12, 3*12, -120000000)',
            bullets: [
              '<strong>rate</strong>: Bunga dibagi 12 karena cicilan bulanan (<code>12%/12</code>).',
              '<strong>nper</strong>: Total jumlah periode cicilan (<code>3*12 = 36</code> bulan).',
              '<strong>pv</strong>: Nilai pinjaman saat ini. Beri tanda minus <code>-</code> agar hasil angsuran tampil positif.',
              '<strong>FV(rate, nper, pmt)</strong>: Menghitung total tabungan/investasi di masa depan jika rutin setor tiap bulan.'
            ]
          }
        ],
        tip: 'Kesalahan paling sering saat memakai PMT adalah lupa membagi bunga tahunan dengan 12 dan mengalikan tahun dengan 12 ketika cicilannya per bulan!',
        quiz: {
          question: 'Jika bunga pinjaman adalah 9% per tahun dan dicicil bulanan selama 5 tahun, nilai argumen rate dan nper di PMT adalah...',
          options: [
            'rate = 9%, nper = 5',
            'rate = 9%/12, nper = 5*12',
            'rate = 9%*12, nper = 5/12',
            'rate = 9%, nper = 60'
          ],
          answerIndex: 1,
          explanation: 'Karena pembayaran per bulan, suku bunga tahunan harus dibagi 12 dan lama tahun dikalikan 12 (60 bulan).'
        }
      },
      {
        id: 'l5-3',
        title: 'Power Query (Get & Transform): Otomasi Tanpa Coding',
        duration: '10 menit',
        xp: 55,
        summary: 'Gabungkan puluhan file laporan cabang sekaligus dan bersihkan data otomatis dengan sekali klik Refresh!',
        sections: [
          {
            heading: 'Kapan Harus Pakai Power Query?',
            body: 'Jika setiap minggu/bulan Anda mengulang pekerjaan yang sama persis: buka file CSV, hapus 3 baris atas, rapikan kolom tanggal, lalu gabungkan 12 file cabang → hentikan cara manual! Pakai <strong>Data → Get Data</strong>.',
            bullets: [
              '<strong>From File → From Workbook / CSV</strong>: Tarik data dari file lain tanpa perlu membukanya.',
              '<strong>From Folder</strong>: Gabungkan semua file Excel di dalam 1 folder (misal laporan Jan–Des) otomatis jadi 1 tabel raksasa.',
              '<strong>Unpivot Columns</strong>: Mengubah tabel menyamping (kolom Jan, Feb, Mar...) menjadi format memanjang ke bawah agar siap dibuat PivotTable!',
              '<strong>Close & Load</strong>: Semua langkah terekam. Bulan depan ada data baru? Cukup klik <strong>Data → Refresh All</strong>!'
            ]
          }
        ],
        tip: 'Power Query sudah built-in gratis di Excel 2016 ke atas (di menu Data → Get & Transform Data). Ini adalah skill yang membedakan pengguna biasa dengan Senior Data Analyst!',
        quiz: {
          question: 'Fitur di Power Query yang mengubah kolom bulan menyamping (Jan, Feb, Mar) menjadi baris memanjang agar ideal untuk PivotTable adalah...',
          options: ['Transpose', 'Unpivot Columns', 'Merge Queries', 'Group By'],
          answerIndex: 1,
          explanation: 'Unpivot Columns mengubah header kolom berulang menjadi pasangan kolom Atribut & Nilai secara rapi.'
        }
      },
      {
        id: 'l5-4',
        title: 'What-If Analysis (Goal Seek) & Pengantar Macro',
        duration: '7 menit',
        xp: 40,
        summary: 'Cari harga jual untuk target laba lewat Goal Seek, dan rekam tugas berulang dengan Record Macro.',
        sections: [
          {
            heading: '1. Goal Seek (Data → What-If Analysis → Goal Seek)',
            body: 'Ingin tahu harus jual berapa unit agar Laba Bersih tepat Rp 50.000.000?',
            bullets: [
              '<strong>Set cell</strong>: Pilih sel rumus Laba Bersih.',
              '<strong>To value</strong>: Ketik target <code>50000000</code>.',
              '<strong>By changing cell</strong>: Pilih sel Jumlah Unit Terjual. Klik OK → Excel menghitung mundur otomatis!'
            ]
          },
          {
            heading: '2. Record Macro Tanpa Coding',
            body: 'Aktifkan tab <strong>Developer → Record Macro</strong>, lakukan serangkaian format tabel, lalu klik <strong>Stop Recording</strong>. Lain kali cukup tekan shortcut Macro atau klik tombol, seluruh format selesai dalam 0,5 detik! Simpan file sebagai <code>.xlsm</code> (Macro-Enabled Workbook).'
          }
        ],
        warning: 'File berisi Macro harus disimpan dalam format .xlsm, bukan .xlsx biasa, agar kode Macro tidak terhapus.',
        quiz: {
          question: 'Ekstensi file Excel yang benar saat menyimpan workbook berisi Macro/VBA adalah...',
          options: ['.xlsx', '.csv', '.xlsm', '.xlsb_txt'],
          answerIndex: 2,
          explanation: '.xlsm (Excel Macro-Enabled Workbook) mempertahankan kode Macro/VBA di dalam file.'
        }
      }
    ]
  },
  {
    id: 'lvl-6',
    number: 6,
    badge: 'Produktivitas',
    title: 'Shortcut Kilat, Audit Rumus & Proteksi File',
    subtitle: 'Kerja super cepat, bebas salah cetak, dan aman dibagikan',
    color: 'blue',
    lessons: [
      {
        id: 'l6-1',
        title: '25+ Shortcut Keyboard Paling Terpakai di Kantor',
        duration: '6 menit',
        xp: 35,
        summary: 'Kurangi penggunaan mouse dan selesaikan laporan 2x lebih cepat dengan kombinasi tombol ini.',
        sections: [
          {
            heading: 'Navigasi & Seleksi Kilat',
            bullets: [
              '<code>Ctrl + Panah</code> → Lompat ke ujung tabel.',
              '<code>Ctrl + Shift + Panah</code> → Blok sampai ujung data.',
              '<code>Ctrl + A</code> → Blok seluruh tabel aktif.',
              '<code>Ctrl + Space</code> / <code>Shift + Space</code> → Blok seluruh kolom / seluruh baris.'
            ]
          },
          {
            heading: 'Editing, Rumus & Format',
            bullets: [
              '<code>F2</code> → Edit isi sel / lihat warna sel referensi rumus.',
              '<code>Alt + =</code> → AutoSum instan.',
              '<code>Ctrl + ;</code> → Sisipkan tanggal hari ini (statis).',
              '<code>Alt + Enter</code> → Pindah baris baru di dalam satu sel yang sama.',
              '<code>Ctrl + 1</code> → Buka jendela lengkap Format Cells.',
              '<code>Ctrl + Shift + 1</code> → Format angka ribuan 2 desimal; <code>Ctrl + Shift + 5</code> → Format Persen (%).',
              '<code>F4</code> → Mengunci sel ($), atau mengulang aksi format terakhir!'
            ]
          }
        ],
        tip: 'Gunakan Alt + Enter saat ingin membuat judul kolom dua baris di dalam satu sel tanpa membuat baris tambahan.',
        quiz: {
          question: 'Kombinasi tombol untuk membuat baris baru (enter) di dalam satu sel Excel yang sama adalah...',
          options: ['Shift + Enter', 'Ctrl + Enter', 'Alt + Enter', 'Tab + Enter'],
          answerIndex: 2,
          explanation: 'Alt + Enter menyisipkan line break di dalam satu sel, sedangkan Enter biasa memindahkan kursor ke sel di bawahnya.'
        }
      },
      {
        id: 'l6-2',
        title: 'Print Setup Anti-Kepotong & Freeze Panes',
        duration: '6 menit',
        xp: 30,
        summary: 'Pastikan hasil cetak atau PDF rapi dalam 1 halaman lebar dan judul kolom muncul di setiap halaman.',
        sections: [
          {
            heading: '1. Freeze Panes (Tab View → Freeze Panes)',
            bullets: [
              '<strong>Freeze Top Row</strong>: Mengunci baris judul paling atas agar tetap terlihat saat scroll.',
              '<strong>Freeze Panes (Custom)</strong>: Klik sel tepat di bawah baris judul dan di sebelah kanan kolom yang ingin dikunci (misal klik <code>B2</code> untuk kunci baris 1 & kolom A).'
            ]
          },
          {
            heading: '2. Rahasia Print Rapi (Tab Page Layout)',
            bullets: [
              '<strong>Scale to Fit → Width: 1 page</strong>: Memaksa seluruh kolom muat dalam 1 halaman lebar (tidak terpotong ke kertas sebelah!).',
              '<strong>Print Titles → Rows to repeat at top</strong>: Pilih baris judul (<code>$1:$1</code>) agar header tabel otomatis muncul di halaman 2, 3, dst saat dicetak!',
              '<strong>Page Break Preview (Tab View)</strong>: Tarik garis biru putus-putus untuk mengatur batas potong halaman secara visual.'
            ]
          }
        ],
        tip: 'Selalu cek File → Print (Ctrl + P) sebelum mengekspor ke PDF untuk memastikan orientasi Portrait/Landscape sudah pas.',
        quiz: {
          question: 'Agar baris judul tabel (Baris 1) otomatis ikut tercetak di bagian atas halaman ke-2, ke-3, dan seterusnya saat di-print/PDF, fitur yang digunakan adalah...',
          options: ['Freeze Top Row', 'Page Layout → Print Titles', 'Home → Wrap Text', 'View → Gridlines'],
          answerIndex: 1,
          explanation: 'Freeze Top Row hanya untuk tampilan layar, sedangkan Print Titles (Rows to repeat at top) mengulang header saat dicetak/PDF.'
        }
      },
      {
        id: 'l6-3',
        title: 'Proteksi Rumus & Audit Kesalahan (F9 / Trace)',
        duration: '6 menit',
        xp: 35,
        summary: 'Cegah rekan kerja tidak sengaja menghapus rumus penting Anda, dan lacak alur rumus rumit.',
        sections: [
          {
            heading: '1. Cara Mengunci Rumus Saja (User Tetap Bisa Isi Input)',
            bullets: [
              'Blok hanya sel-sel yang boleh diisi user → tekan <code>Ctrl + 1</code> → tab <strong>Protection</strong> → hilangkan centang <strong>Locked</strong>.',
              'Lalu buka tab <strong>Review → Protect Sheet</strong> → masukkan password (opsional) → OK.',
              'Sekarang user bebas mengisi kolom input, tapi saat mencoba mengubah sel rumus, Excel akan menolak!'
            ]
          },
          {
            heading: '2. Melacak Sumber Rumus (Tab Formulas)',
            bullets: [
              '<strong>Trace Precedents</strong>: Memunculkan panah biru dari sel sumber ke rumus aktif.',
              '<strong>Evaluate Formula</strong>: Menjalankan rumus panjang langkah demi langkah untuk melihat di bagian mana error terjadi.',
              '<strong>Show Formulas (Ctrl + `)</strong>: Menampilkan semua rumus di seluruh sheet sekaligus.'
            ]
          }
        ],
        warning: 'Jangan sampai lupa password saat mengaktifkan Protect Sheet karena Excel tidak menyediakan tombol "Forgot Password".',
        quiz: {
          question: 'Jika ingin mengizinkan staf mengisi kolom A tapi mengunci kolom B yang berisi rumus agar tidak terhapus, langkah awal sebelum Protect Sheet adalah...',
          options: [
            'Sembunyikan kolom A',
            'Buka kunci (uncheck Locked) pada kolom A melalui Format Cells → Protection',
            'Ubah kolom B menjadi teks',
            'Aktifkan Track Changes'
          ],
          answerIndex: 1,
          explanation: 'Secara default seluruh sel di Excel berstatus Locked. Kita harus melepas centang Locked pada sel input (kolom A) terlebih dahulu sebelum Protect Sheet.'
        }
      }
    ]
  }
];
