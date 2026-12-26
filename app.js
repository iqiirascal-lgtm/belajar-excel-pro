(function () {
  'use strict';

  var DATA = window.ExcelAcademyData || {};
  var ENGINE = window.ExcelFormulaEngine;
  var STORAGE_KEY = 'excelku_academy_state_v1';

  var defaultState = {
    activeTab: 'home',
    selectedLessonId: null,
    selectedCaseId: null,
    selectedRibbonId: 'home',
    labSubTab: 'sim', // 'sim' | 'dict'
    formulaCategory: 'Semua',
    caseFilter: 'Semua',
    expandedLevels: { 'lvl-0': true, 'lvl-1': true },
    completedLessons: [],
    completedCases: [],
    passedLessonQuizzes: [],
    solvedChallenges: [],
    bookmarks: [],
    xp: 0,
    bestExamScore: null,
    theme: 'light',
    wideMode: false
  };

  function loadState() {
    try {
      var raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return JSON.parse(JSON.stringify(defaultState));
      var parsed = JSON.parse(raw);
      return Object.assign({}, JSON.parse(JSON.stringify(defaultState)), parsed);
    } catch (e) {
      return JSON.parse(JSON.stringify(defaultState));
    }
  }

  var state = loadState();

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) { /* ignore storage quota */ }
  }

  // Lab Datasets & Challenges
  var labDatasets = {
    sales: {
      name: 'Penjualan Cabang',
      headers: ['Kode', 'Cabang', 'Produk', 'Status', 'Omzet'],
      rows: [
        ['PRD-01', 'Jakarta', 'Laptop', 'Lunas', 15000000],
        ['PRD-02', 'Bandung', 'Printer', 'Lunas', 4500000],
        ['PRD-01', 'Jakarta', 'Laptop', 'Pending', 12000000],
        ['PRD-03', 'Surabaya', 'Monitor', 'Lunas', 7200000],
        ['PRD-02', 'Jakarta', 'Printer', 'Lunas', 6000000]
      ],
      presets: [
        '=SUM(E2:E6)',
        '=AVERAGE(E2:E6)',
        '=SUMIF(B2:B6, "Jakarta", E2:E6)',
        '=SUMIFS(E2:E6, B2:B6, "Jakarta", D2:D6, "Lunas")',
        '=COUNTIF(D2:D6, "Lunas")',
        '=VLOOKUP("PRD-03", A2:E6, 5, FALSE)',
        '=IF(E2>=10000000, "Target Tercapai", "Belum")'
      ]
    },
    hrd: {
      name: 'Absensi & Gaji',
      headers: ['Nama', 'Divisi', 'Hadir', 'Telat', 'Gaji'],
      rows: [
        ['Dewi', 'Finance', 22, 0, 6500000],
        ['Hendra', 'Sales', 21, 3, 5500000],
        ['Tari', 'HRD', 22, 0, 6000000],
        ['Budi', 'Sales', 18, 2, 5200000],
        ['Nadia', 'Finance', 20, 1, 6800000]
      ],
      presets: [
        '=SUM(E2:E6)',
        '=MAX(E2:E6)',
        '=SUMIF(B2:B6, "Sales", E2:E6)',
        '=COUNTIFS(B2:B6, "Finance", D2:D6, "<=1")',
        '=IF(AND(C2>=21, D2=0), "Dapat Bonus", "Tidak")',
        '=XLOOKUP("Tari", A2:A6, E2:E6, "N/A")'
      ]
    },
    teks: {
      name: 'Data Teks Kotor',
      headers: ['Kode SKU', 'Nama Kotor', 'Qty', 'Harga', 'Kota'],
      rows: [
        ['JKT-ELC-001', '  budi   santoso ', 4, 250000, 'Jakarta'],
        ['SBY-ATK-014', 'siti   AMINAH', 10, 45000, 'Surabaya'],
        ['BDG-ELC-009', ' ANDI wijaya ', 2, 800000, 'Bandung'],
        ['JKT-FRN-022', 'dewi lestari', 5, 150000, 'Jakarta'],
        ['MDN-ATK-005', ' rudi  hartono', 8, 30000, 'Medan']
      ],
      presets: [
        '=PROPER(TRIM(B2))',
        '=LEFT(A2, 3)',
        '=MID(A2, 5, 3)',
        '=RIGHT(A2, 3)',
        '=SUMPRODUCT(C2:C6, D2:D6)',
        '=TEXTJOIN(", ", TRUE, E2:E4)'
      ]
    }
  };

  var labChallenges = [
    {
      id: 'ch-1',
      dataset: 'sales',
      prompt: 'Hitung total omzet seluruh baris (E2:E6) menggunakan SUM.',
      expected: 44700000,
      hint: '=SUM(E2:E6)'
    },
    {
      id: 'ch-2',
      dataset: 'sales',
      prompt: 'Hitung total omzet khusus cabang "Jakarta" yang statusnya "Lunas" (pakai SUMIFS).',
      expected: 21000000,
      hint: '=SUMIFS(E2:E6, B2:B6, "Jakarta", D2:D6, "Lunas")'
    },
    {
      id: 'ch-3',
      dataset: 'hrd',
      prompt: 'Hitung berapa karyawan yang mendapat gaji di atas 6.000.000 (pakai COUNTIF).',
      expected: 2,
      hint: '=COUNTIF(E2:E6, ">6000000")'
    },
    {
      id: 'ch-4',
      dataset: 'teks',
      prompt: 'Bersihkan spasi & rapikan huruf kapital nama di B2 ("  budi   santoso ") menjadi "Budi Santoso".',
      expected: 'Budi Santoso',
      hint: '=PROPER(TRIM(B2))'
    },
    {
      id: 'ch-5',
      dataset: 'teks',
      prompt: 'Hitung total nilai barang (Qty C2:C6 × Harga D2:D6) dalam 1 rumus pakai SUMPRODUCT.',
      expected: 4040000,
      hint: '=SUMPRODUCT(C2:C6, D2:D6)'
    }
  ];

  var currentLabDatasetKey = 'sales';
  var currentLabFormula = '=SUMIFS(E2:E6, B2:B6, "Jakarta", D2:D6, "Lunas")';
  var currentChallengeIdx = 0;

  // Helpers
  function escapeHtml(str) {
    return String(str === undefined || str === null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatIdNumber(val) {
    if (typeof val === 'number') {
      return val.toLocaleString('id-ID');
    }
    if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
    return String(val);
  }

  function getAllLessons() {
    var list = [];
    (DATA.levels || []).forEach(function (lvl) {
      lvl.lessons.forEach(function (ls) {
        list.push({ level: lvl, lesson: ls });
      });
    });
    return list;
  }

  function getRankInfo(xp) {
    if (xp >= 700) return { title: 'Excel Master', badge: '🏆' };
    if (xp >= 450) return { title: 'Analis Pro', badge: '💎' };
    if (xp >= 250) return { title: 'Spesialis Kantor', badge: '⚡' };
    if (xp >= 100) return { title: 'Operator Andal', badge: '📈' };
    return { title: 'Pemula Semangat', badge: '🌱' };
  }

  function showToast(msg) {
    var t = document.getElementById('toast');
    t.textContent = msg;
    t.classList.remove('hidden');
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(function () {
      t.classList.add('hidden');
    }, 2400);
  }

  function copyText(text) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(function () {
        showToast('Rumus disalin ke clipboard!');
      }).catch(function () {
        fallbackCopy(text);
      });
    } else {
      fallbackCopy(text);
    }
  }

  function fallbackCopy(text) {
    var ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    try {
      document.execCommand('copy');
      showToast('Rumus disalin ke clipboard!');
    } catch (e) {
      showToast('Gagal menyalin otomatis');
    }
    document.body.removeChild(ta);
  }

  function addXP(amount) {
    state.xp += amount;
    saveState();
    updateHeader();
  }

  function isBookmarked(type, id) {
    return state.bookmarks.some(function (b) { return b.type === type && b.id === id; });
  }

  function toggleBookmark(type, id, title) {
    var idx = -1;
    for (var i = 0; i < state.bookmarks.length; i++) {
      if (state.bookmarks[i].type === type && state.bookmarks[i].id === id) {
        idx = i;
        break;
      }
    }
    if (idx >= 0) {
      state.bookmarks.splice(idx, 1);
      showToast('Dihapus dari Tersimpan');
    } else {
      state.bookmarks.push({ type: type, id: id, title: title });
      showToast('Disimpan ke Bookmark!');
    }
    saveState();
    updateHeader();
  }

  function updateHeader() {
    var rank = getRankInfo(state.xp);
    var lbl = document.getElementById('header-rank-label');
    if (lbl) lbl.textContent = rank.badge + ' ' + rank.title + ' • ' + state.xp + ' XP';

    var badge = document.getElementById('bookmark-badge');
    if (badge) {
      if (state.bookmarks.length > 0) badge.classList.remove('hidden');
      else badge.classList.add('hidden');
    }
  }

  function applyTheme() {
    document.documentElement.setAttribute('data-theme', state.theme);
    var moon = document.getElementById('theme-icon-moon');
    var sun = document.getElementById('theme-icon-sun');
    if (state.theme === 'dark') {
      moon.classList.add('hidden');
      sun.classList.remove('hidden');
    } else {
      moon.classList.remove('hidden');
      sun.classList.add('hidden');
    }
  }

  function applyWidthMode() {
    var shell = document.getElementById('app-shell');
    if (state.wideMode) shell.classList.add('wide-mode');
    else shell.classList.remove('wide-mode');
  }

  function setActiveNav(tab) {
    document.querySelectorAll('.nav-item').forEach(function (btn) {
      if (btn.getAttribute('data-tab') === tab) btn.classList.add('active');
      else btn.classList.remove('active');
    });
  }

  function navigateTo(tab, opts) {
    opts = opts || {};
    state.activeTab = tab;
    if (opts.lessonId !== undefined) state.selectedLessonId = opts.lessonId;
    else if (tab !== 'learn') state.selectedLessonId = null;

    if (opts.caseId !== undefined) state.selectedCaseId = opts.caseId;
    else if (tab !== 'cases') state.selectedCaseId = null;

    if (opts.labSubTab) state.labSubTab = opts.labSubTab;
    if (opts.formula) {
      currentLabFormula = opts.formula;
      state.labSubTab = 'sim';
    }

    saveState();
    setActiveNav(tab);
    render();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function renderTableHTML(tableData, useColumnLetters) {
    if (!tableData) return '';
    var colLetters = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'];
    var html = '<div class="sheet-wrap"><table class="excel-table">';
    if (useColumnLetters) {
      html += '<thead><tr><th class="corner-hdr"></th>';
      tableData.headers.forEach(function (_, idx) {
        html += '<th class="col-hdr">' + (colLetters[idx] || idx + 1) + '</th>';
      });
      html += '</tr></thead>';
    }
    html += '<tbody>';
    html += '<tr class="hdr-row">';
    if (useColumnLetters) html += '<td class="row-hdr">1</td>';
    tableData.headers.forEach(function (h) {
      html += '<td>' + escapeHtml(h) + '</td>';
    });
    html += '</tr>';

    tableData.rows.forEach(function (row, rIdx) {
      html += '<tr>';
      if (useColumnLetters) html += '<td class="row-hdr">' + (rIdx + 2) + '</td>';
      row.forEach(function (cell) {
        var isNum = typeof cell === 'number';
        html += '<td class="' + (isNum ? 'cell-num' : '') + '">' + escapeHtml(isNum ? cell.toLocaleString('id-ID') : cell) + '</td>';
      });
      html += '</tr>';
    });
    html += '</tbody></table></div>';
    return html;
  }

  function renderFormulaBox(formula) {
    var safe = escapeHtml(formula);
    return (
      '<div class="formula-box">' +
        '<code>' + safe + '</code>' +
        '<div style="display:flex;gap:6px;flex-shrink:0">' +
          '<button class="copy-btn" data-copy="' + safe + '">Salin</button>' +
          '<button class="copy-btn" data-try-formula="' + safe + '">Uji</button>' +
        '</div>' +
      '</div>'
    );
  }

  // =========================================================================
  // VIEW: HOME
  // =========================================================================
  function renderHome() {
    var all = getAllLessons();
    var totalLessons = all.length;
    var doneCount = state.completedLessons.length;
    var pct = totalLessons ? Math.round((doneCount / totalLessons) * 100) : 0;
    var rank = getRankInfo(state.xp);

    // Find next uncompleted lesson
    var nextItem = all.find(function (item) {
      return state.completedLessons.indexOf(item.lesson.id) === -1;
    }) || all[0];

    var html = '';

    // Hero Motivation Card
    html += '<section class="hero-card">' +
      '<div class="hero-top">' +
        '<span class="hero-pill">' + rank.badge + ' ' + escapeHtml(rank.title) + '</span>' +
        '<span class="xp-pill">★ ' + state.xp + ' XP</span>' +
      '</div>' +
      '<h1 class="hero-title">' + (doneCount === 0 ? 'Mulai Perjalanan Excel-mu dari Nol!' : doneCount === totalLessons ? 'Selamat! Semua Materi Tuntas!' : 'Teruskan Progres Belajar Excel-mu!') + '</h1>' +
      '<p class="hero-desc">Kuasai menu Ribbon, rumus wajib kerja di perusahaan, PivotTable, hingga studi kasus nyata.</p>' +
      '<div class="progress-wrap"><div class="progress-fill" style="width:' + pct + '%"></div></div>' +
      '<div class="hero-stats-row">' +
        '<span>' + doneCount + ' dari ' + totalLessons + ' materi selesai (' + pct + '%)</span>' +
        '<span>' + state.completedCases.length + '/' + (DATA.cases || []).length + ' kasus</span>' +
      '</div>' +
      '<div class="hero-cta-row">' +
        '<button class="btn btn-white" id="home-continue-btn">' +
          (doneCount === 0 ? '🚀 Mulai Level 0' : '▶ Lanjut: ' + escapeHtml(nextItem.lesson.title.slice(0, 22)) + '...') +
        '</button>' +
        '<button class="btn btn-glass" id="home-exam-btn">📝 Tes Kerja</button>' +
      '</div>' +
    '</section>';

    // Quick Menu Grid
    html += '<div class="section-header"><h2 class="section-title">Jelajahi Fitur Belajar</h2></div>';
    html += '<div class="quick-grid">' +
      '<div class="quick-tile" data-nav="learn">' +
        '<div class="tile-icon green">📚</div>' +
        '<div class="tile-title">Kurikulum 0 → Pro</div>' +
        '<div class="tile-sub">7 Level • ' + totalLessons + ' Pelajaran</div>' +
      '</div>' +
      '<div class="quick-tile" data-nav="menus">' +
        '<div class="tile-icon blue">🎛️</div>' +
        '<div class="tile-title">Peta Menu Ribbon</div>' +
        '<div class="tile-sub">9 Tab Excel Lengkap</div>' +
      '</div>' +
      '<div class="quick-tile" data-nav="lab">' +
        '<div class="tile-icon purple">🧪</div>' +
        '<div class="tile-title">Lab Rumus Live</div>' +
        '<div class="tile-sub">Ketik & uji rumus langsung</div>' +
      '</div>' +
      '<div class="quick-tile" data-nav="cases">' +
        '<div class="tile-icon amber">💼</div>' +
        '<div class="tile-title">Studi Kasus Kantor</div>' +
        '<div class="tile-sub">' + (DATA.cases || []).length + ' Kasus Perusahaan</div>' +
      '</div>' +
    '</div>';

    // Workplace Essential Spotlight
    html += '<div class="section-header">' +
      '<h2 class="section-title">Wajib Dikuasai di Perusahaan</h2>' +
      '<button class="section-link" id="home-all-formulas-btn">Lihat Semua →</button>' +
    '</div>';

    var spotlights = [
      { title: 'VLOOKUP & XLOOKUP', tag: 'Lookup', desc: 'Cocokkan kode barang atau NIK karyawan lintas tabel otomatis.', actionTab: 'learn', lessonId: 'l3-2' },
      { title: 'SUMIFS & COUNTIFS', tag: 'Rekap', desc: 'Rekap omzet per cabang & bulan atau absensi dengan banyak syarat.', actionTab: 'learn', lessonId: 'l3-1' },
      { title: 'PivotTable & Slicer', tag: 'Dashboard', desc: 'Ringkas 10.000 baris data menjadi laporan manajer dalam 2 menit.', actionTab: 'learn', lessonId: 'l4-5' },
      { title: 'Power Query', tag: 'Otomasi', desc: 'Gabungkan puluhan file cabang & bersihkan data hanya 1 klik Refresh.', actionTab: 'learn', lessonId: 'l5-3' }
    ];

    html += '<div style="display:flex;flex-direction:column;gap:8px">';
    spotlights.forEach(function (sp) {
      html += '<div class="card card-pressable" data-open-lesson="' + sp.lessonId + '" style="padding:13px 14px;display:flex;align-items:center;justify-content:space-between;gap:12px">' +
        '<div>' +
          '<div style="display:flex;align-items:center;gap:7px;margin-bottom:3px">' +
            '<strong style="font-size:14px">' + escapeHtml(sp.title) + '</strong>' +
            '<span class="tag tag-green">' + escapeHtml(sp.tag) + '</span>' +
          '</div>' +
          '<div style="font-size:12.5px;color:var(--text-secondary)">' + escapeHtml(sp.desc) + '</div>' +
        '</div>' +
        '<span style="color:var(--emerald-600);font-weight:800;font-size:16px">›</span>' +
      '</div>';
    });
    html += '</div>';

    // Exam Banner
    html += '<div class="card" style="background:var(--bg-soft);display:flex;align-items:center;justify-content:space-between;gap:12px">' +
      '<div>' +
        '<div style="font-weight:800;font-size:14.5px">🎓 Simulasi Tes Masuk Kerja Excel</div>' +
        '<div style="font-size:12.5px;color:var(--text-secondary);margin-top:2px">' +
          (state.bestExamScore !== null ? 'Skor terbaik kamu: <strong>' + state.bestExamScore + ' / 20</strong>' : '20 soal standar tes Admin, HRD, Finance & Data.') +
        '</div>' +
      '</div>' +
      '<button class="btn btn-primary btn-sm" id="home-exam-btn-2">Mulai Tes</button>' +
    '</div>';

    // Top Shortcuts Preview
    html += '<div class="section-header"><h2 class="section-title">Shortcut Kilat Favorit Kantor</h2></div>';
    html += '<div class="card" style="padding:12px">';
    (DATA.shortcuts || []).slice(0, 8).forEach(function (sc, i) {
      html += '<div style="display:flex;justify-content:space-between;align-items:center;gap:10px;padding:7px 4px;' + (i < 7 ? 'border-bottom:1px solid var(--border);' : '') + '">' +
        '<span style="font-size:12.8px;color:var(--text-secondary)">' + escapeHtml(sc.action) + '</span>' +
        '<span class="kbd" style="flex-shrink:0">' + escapeHtml(sc.keys) + '</span>' +
      '</div>';
    });
    html += '<button class="btn btn-soft btn-sm" style="width:100%;margin-top:10px" data-open-lesson="l6-1">Lihat Semua 25+ Shortcut →</button></div>';

    return html;
  }

  // =========================================================================
  // VIEW: LEARN (CURRICULUM & LESSON READER)
  // =========================================================================
  function renderLearn() {
    if (state.selectedLessonId) {
      return renderLessonReader(state.selectedLessonId);
    }

    var levels = DATA.levels || [];
    var html = '<div class="section-header"><h2 class="section-title">Kurikulum Lengkap (Level 0 – 6)</h2></div>';
    html += '<p style="margin:0;font-size:13px;color:var(--text-secondary)">Ikuti berurutan dari Level 0 jika belajar dari nol, atau lompat langsung ke materi perusahaan di Level 3–5.</p>';

    levels.forEach(function (lvl) {
      var doneInLvl = lvl.lessons.filter(function (ls) {
        return state.completedLessons.indexOf(ls.id) !== -1;
      }).length;
      var pct = Math.round((doneInLvl / lvl.lessons.length) * 100);
      var isOpen = !!state.expandedLevels[lvl.id];

      html += '<div class="level-card">' +
        '<button class="level-header" data-toggle-level="' + lvl.id + '">' +
          '<div class="level-num"><span>LVL</span><span style="font-size:15px">' + lvl.number + '</span></div>' +
          '<div class="level-meta">' +
            '<div style="display:flex;align-items:center;gap:6px;margin-bottom:2px">' +
              '<span class="tag tag-' + lvl.color + '">' + escapeHtml(lvl.badge) + '</span>' +
              '<span style="font-size:11.5px;color:var(--text-muted);font-weight:700">' + doneInLvl + '/' + lvl.lessons.length + ' selesai</span>' +
            '</div>' +
            '<div class="level-title">' + escapeHtml(lvl.title) + '</div>' +
            '<div class="level-sub">' + escapeHtml(lvl.subtitle) + '</div>' +
            '<div class="level-progress-bar"><div style="width:' + pct + '%"></div></div>' +
          '</div>' +
          '<span style="font-size:18px;color:var(--text-muted);transform:rotate(' + (isOpen ? '90deg' : '0deg') + ');transition:transform 0.15s">›</span>' +
        '</button>';

      if (isOpen) {
        html += '<div class="lesson-list">';
        lvl.lessons.forEach(function (ls, idx) {
          var isDone = state.completedLessons.indexOf(ls.id) !== -1;
          html += '<div class="lesson-item" data-open-lesson="' + ls.id + '">' +
            '<div class="lesson-check ' + (isDone ? 'done' : '') + '">' + (isDone ? '✓' : '') + '</div>' +
            '<div class="lesson-info">' +
              '<div class="lesson-name">' + (idx + 1) + '. ' + escapeHtml(ls.title) + '</div>' +
              '<div class="lesson-dur">⏱ ' + escapeHtml(ls.duration) + ' • +' + ls.xp + ' XP</div>' +
            '</div>' +
            '<span style="color:var(--text-muted);font-weight:800">›</span>' +
          '</div>';
        });
        html += '</div>';
      }
      html += '</div>';
    });

    return html;
  }

  function renderLessonReader(lessonId) {
    var all = getAllLessons();
    var idx = -1;
    for (var i = 0; i < all.length; i++) {
      if (all[i].lesson.id === lessonId) { idx = i; break; }
    }
    if (idx === -1) {
      state.selectedLessonId = null;
      return renderLearn();
    }

    var item = all[idx];
    var lvl = item.level;
    var ls = item.lesson;
    var isDone = state.completedLessons.indexOf(ls.id) !== -1;
    var saved = isBookmarked('lesson', ls.id);
    var quizPassed = state.passedLessonQuizzes.indexOf(ls.id) !== -1;
    var nextItem = all[idx + 1] || null;

    var html = '<div class="reader-topbar">' +
      '<button class="back-btn" id="lesson-back-btn">‹ Daftar Materi</button>' +
      '<button class="btn btn-outline btn-sm" id="lesson-bookmark-btn">' + (saved ? '🔖 Tersimpan' : '🔖 Simpan') + '</button>' +
    '</div>';

    html += '<article class="lesson-article">' +
      '<div>' +
        '<div style="display:flex;align-items:center;gap:8px;margin-bottom:6px">' +
          '<span class="tag tag-' + lvl.color + '">Level ' + lvl.number + ': ' + escapeHtml(lvl.badge) + '</span>' +
          '<span style="font-size:12px;color:var(--text-muted);font-weight:600">⏱ ' + escapeHtml(ls.duration) + '</span>' +
        '</div>' +
        '<h1>' + escapeHtml(ls.title) + '</h1>' +
        '<p style="margin:6px 0 0;font-size:13.8px;color:var(--text-secondary)">' + escapeHtml(ls.summary) + '</p>' +
      '</div>';

    ls.sections.forEach(function (sec) {
      html += '<div class="article-block">' +
        '<h3>' + escapeHtml(sec.heading) + '</h3>';
      if (sec.body) html += '<p>' + sec.body + '</p>';
      if (sec.formula) html += renderFormulaBox(sec.formula);
      if (sec.bullets && sec.bullets.length) {
        html += '<ul class="bullet-list">';
        sec.bullets.forEach(function (b) { html += '<li>' + b + '</li>'; });
        html += '</ul>';
      }
      if (sec.table) html += renderTableHTML(sec.table, false);
      html += '</div>';
    });

    if (ls.tip) {
      html += '<div class="callout callout-tip"><span style="font-size:18px">💡</span><div><strong>Tips Pro Kantor:</strong> ' + escapeHtml(ls.tip) + '</div></div>';
    }
    if (ls.warning) {
      html += '<div class="callout callout-warn"><span style="font-size:18px">⚠️</span><div><strong>Hati-hati Kesalahan Ini:</strong> ' + escapeHtml(ls.warning) + '</div></div>';
    }

    // Mini Quiz inside Lesson
    if (ls.quiz) {
      html += '<div class="article-block" id="lesson-quiz-box">' +
        '<h3>🎯 Cek Pemahaman (+15 XP)</h3>' +
        '<p style="font-weight:700;color:var(--text-primary)">' + escapeHtml(ls.quiz.question) + '</p>' +
        '<div class="quiz-options">';
      ls.quiz.options.forEach(function (opt, oIdx) {
        var extraCls = quizPassed && oIdx === ls.quiz.answerIndex ? ' correct' : '';
        html += '<button class="quiz-opt' + extraCls + '" data-lesson-quiz="' + ls.id + '" data-opt-idx="' + oIdx + '">' +
          String.fromCharCode(65 + oIdx) + '. ' + escapeHtml(opt) +
        '</button>';
      });
      html += '</div>' +
        '<div id="lesson-quiz-feedback" style="font-size:13px;color:var(--emerald-700);font-weight:600;' + (quizPassed ? '' : 'display:none') + '">' +
          (quizPassed ? '✅ Sudah terjawab benar! ' + escapeHtml(ls.quiz.explanation) : '') +
        '</div>' +
      '</div>';
    }

    // Completion & Next Action
    html += '<div style="display:flex;gap:8px;flex-wrap:wrap">' +
      '<button class="btn ' + (isDone ? 'btn-soft' : 'btn-primary') + '" style="flex:1" id="lesson-complete-btn">' +
        (isDone ? '✅ Materi Sudah Selesai' : '✓ Tandai Selesai (+' + ls.xp + ' XP)') +
      '</button>' +
      (nextItem ? '<button class="btn btn-outline" data-open-lesson="' + nextItem.lesson.id + '">Lanjut ›</button>' : '') +
    '</div>';

    html += '</article>';
    return html;
  }

  // =========================================================================
  // VIEW: MENUS (EXCEL RIBBON EXPLORER)
  // =========================================================================
  function renderMenus() {
    var tabs = DATA.ribbonTabs || [];
    var currentTab = tabs.find(function (t) { return t.id === state.selectedRibbonId; }) || tabs[1];
    var filterQuery = (renderMenus._query || '').toLowerCase().trim();

    var html = '<div class="section-header"><h2 class="section-title">Peta Lengkap Menu & Ribbon Excel</h2></div>';
    html += '<div class="search-input-wrap">' +
      '<span>🔍</span>' +
      '<input type="search" id="menu-search-input" placeholder="Cari menu (misal: Pivot, Freeze, Validasi, PDF)..." value="' + escapeHtml(renderMenus._query || '') + '" />' +
    '</div>';

    if (!filterQuery) {
      html += '<div class="ribbon-tabs">';
      tabs.forEach(function (t) {
        var cls = 'ribbon-tab-btn' + (t.id === 'file' ? ' file-tab' : '') + (t.id === currentTab.id ? ' active' : '');
        html += '<button class="' + cls + '" data-ribbon-tab="' + t.id + '">' + escapeHtml(t.name) + '</button>';
      });
      html += '</div>';

      html += '<div class="card" style="padding:12px 14px;background:var(--bg-soft)">' +
        '<div style="font-weight:800;font-size:15px">Tab ' + escapeHtml(currentTab.name) + '</div>' +
        '<div style="font-size:12.5px;color:var(--text-secondary)">' + escapeHtml(currentTab.tagline) + '</div>' +
      '</div>';

      currentTab.groups.forEach(function (grp) {
        html += '<div class="menu-group-card">' +
          '<div class="menu-group-title"><span>Group: ' + escapeHtml(grp.name) + '</span><span>' + grp.commands.length + ' menu</span></div>';
        grp.commands.forEach(function (cmd) {
          html += renderMenuCommandCard(cmd);
        });
        html += '</div>';
      });
    } else {
      var matches = [];
      tabs.forEach(function (t) {
        t.groups.forEach(function (grp) {
          grp.commands.forEach(function (cmd) {
            var hay = (t.name + ' ' + grp.name + ' ' + cmd.name + ' ' + cmd.desc + ' ' + cmd.officeUse).toLowerCase();
            if (hay.indexOf(filterQuery) !== -1) {
              matches.push({ tabName: t.name, groupName: grp.name, cmd: cmd });
            }
          });
        });
      });

      html += '<div style="font-size:12.5px;color:var(--text-muted);font-weight:700">Ditemukan ' + matches.length + ' menu cocok</div>';
      if (!matches.length) {
        html += '<div class="card" style="text-align:center;color:var(--text-muted)">Tidak ada menu yang cocok dengan kata "' + escapeHtml(filterQuery) + '".</div>';
      } else {
        html += '<div class="menu-group-card">';
        matches.forEach(function (m) {
          html += '<div style="font-size:11px;font-weight:800;color:var(--emerald-600);margin-bottom:-4px">Tab ' + escapeHtml(m.tabName) + ' → ' + escapeHtml(m.groupName) + '</div>';
          html += renderMenuCommandCard(m.cmd);
        });
        html += '</div>';
      }
    }

    return html;
  }

  function renderMenuCommandCard(cmd) {
    return (
      '<div class="menu-cmd-item">' +
        '<div class="menu-cmd-icon">' + escapeHtml(cmd.icon) + '</div>' +
        '<div class="menu-cmd-body">' +
          '<div class="menu-cmd-top">' +
            '<span class="menu-cmd-name">' + escapeHtml(cmd.name) + '</span>' +
            (cmd.shortcut && cmd.shortcut !== '-' ? '<span class="kbd">' + escapeHtml(cmd.shortcut) + '</span>' : '') +
          '</div>' +
          '<div class="menu-cmd-desc">' + escapeHtml(cmd.desc) + '</div>' +
          '<div class="menu-cmd-use">💼 Di kantor: ' + escapeHtml(cmd.officeUse) + '</div>' +
        '</div>' +
      '</div>'
    );
  }

  // =========================================================================
  // VIEW: LAB RUMUS (SIMULATOR + FORMULA DICTIONARY)
  // =========================================================================
  function renderLab() {
    var html = '<div style="display:flex;gap:8px">' +
      '<button class="btn ' + (state.labSubTab === 'sim' ? 'btn-primary' : 'btn-outline') + '" style="flex:1" data-lab-sub="sim">🧪 Simulator Live</button>' +
      '<button class="btn ' + (state.labSubTab === 'dict' ? 'btn-primary' : 'btn-outline') + '" style="flex:1" data-lab-sub="dict">📖 Kamus ' + (DATA.formulas || []).length + '+ Rumus</button>' +
    '</div>';

    if (state.labSubTab === 'sim') {
      html += renderFormulaSimulator();
    } else {
      html += renderFormulaDictionary();
    }
    return html;
  }

  function renderFormulaSimulator() {
    var ds = labDatasets[currentLabDatasetKey];
    var grid = [ds.headers].concat(ds.rows);
    var evalRes = ENGINE.evaluate(currentLabFormula, grid);
    var ch = labChallenges[currentChallengeIdx];
    var chSolved = state.solvedChallenges.indexOf(ch.id) !== -1;

    var html = '<div class="chips-scroll">';
    Object.keys(labDatasets).forEach(function (k) {
      html += '<button class="chip ' + (k === currentLabDatasetKey ? 'active' : '') + '" data-lab-ds="' + k + '">' + escapeHtml(labDatasets[k].name) + '</button>';
    });
    html += '</div>';

    // Editable Mini Spreadsheet
    var colLetters = ['A', 'B', 'C', 'D', 'E'];
    html += '<div class="sheet-wrap"><table class="excel-table">' +
      '<thead><tr><th class="corner-hdr"></th>';
    ds.headers.forEach(function (_, idx) {
      html += '<th class="col-hdr">' + colLetters[idx] + '</th>';
    });
    html += '</tr></thead><tbody>' +
      '<tr class="hdr-row"><td class="row-hdr">1</td>';
    ds.headers.forEach(function (h) {
      html += '<td>' + escapeHtml(h) + '</td>';
    });
    html += '</tr>';

    ds.rows.forEach(function (row, rIdx) {
      html += '<tr><td class="row-hdr">' + (rIdx + 2) + '</td>';
      row.forEach(function (cell, cIdx) {
        var isNum = typeof cell === 'number';
        html += '<td class="' + (isNum ? 'cell-num' : '') + '" data-edit-cell="' + rIdx + ',' + cIdx + '" title="Ketuk untuk ubah nilai sel" style="cursor:pointer">' +
          escapeHtml(isNum ? cell.toLocaleString('id-ID') : cell) +
        '</td>';
      });
      html += '</tr>';
    });
    html += '</tbody></table></div>';
    html += '<div style="font-size:11.5px;color:var(--text-muted);margin-top:-6px">💡 Ketuk angka atau teks di tabel untuk mengedit datanya langsung!</div>';

    // Formula Input Bar
    html += '<div class="fx-bar">' +
      '<span class="fx-label">fx</span>' +
      '<input class="fx-input" id="lab-formula-input" value="' + escapeHtml(currentLabFormula) + '" placeholder="Ketik rumus, misal =SUM(E2:E6)" spellcheck="false" />' +
      '<button class="btn btn-primary btn-sm" id="lab-eval-btn">Hitung</button>' +
    '</div>';

    // Result Banner
    html += '<div class="fx-result-banner ' + (evalRes.ok ? '' : 'error') + '" id="lab-result-banner">' +
      '<span style="font-size:12.5px;font-weight:700">' + (evalRes.ok ? 'Hasil Evaluasi Excel:' : 'Pesan Error:') + '</span>' +
      '<span class="fx-result-val">' + escapeHtml(evalRes.ok ? formatIdNumber(evalRes.value) : evalRes.error) + '</span>' +
    '</div>';

    // Quick Presets
    html += '<div><div style="font-size:12px;font-weight:800;color:var(--text-muted);margin-bottom:6px">COBA RUMUS INSTAN:</div>' +
      '<div class="chips-scroll">';
    ds.presets.forEach(function (p) {
      html += '<button class="chip" style="font-family:var(--font-mono);font-size:11.5px" data-preset-formula="' + escapeHtml(p) + '">' + escapeHtml(p) + '</button>';
    });
    html += '</div></div>';

    // Interactive Challenge Box
    html += '<div class="card" style="background:var(--bg-soft)">' +
      '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:6px">' +
        '<span class="tag tag-amber">🏆 Tantangan ' + (currentChallengeIdx + 1) + '/' + labChallenges.length + ' (+25 XP)</span>' +
        '<div style="display:flex;gap:6px">' +
          '<button class="btn btn-outline btn-sm" id="ch-prev-btn">‹</button>' +
          '<button class="btn btn-outline btn-sm" id="ch-next-btn">›</button>' +
        '</div>' +
      '</div>' +
      '<div style="font-weight:700;font-size:13.5px;margin-bottom:8px">' + escapeHtml(ch.prompt) + '</div>' +
      '<div style="display:flex;gap:8px;flex-wrap:wrap">' +
        '<button class="btn btn-primary btn-sm" id="ch-check-btn">Periksa Jawaban Saya</button>' +
        '<button class="btn btn-outline btn-sm" id="ch-hint-btn">Intip Contoh Rumus</button>' +
        (chSolved ? '<span class="tag tag-green">✅ Selesai</span>' : '') +
      '</div>' +
    '</div>';

    return html;
  }

  function renderFormulaDictionary() {
    var formulas = DATA.formulas || [];
    var cats = ['Semua', 'Dasar', 'Logika', 'Perusahaan', 'Lookup', 'Teks', 'Tanggal', 'Modern 365', 'Keuangan'];
    var q = (renderFormulaDictionary._query || '').toLowerCase().trim();

    var html = '<div class="search-input-wrap">' +
      '<span>🔍</span>' +
      '<input type="search" id="formula-search-input" placeholder="Cari rumus (misal: VLOOKUP, SUMIFS, tanggal)..." value="' + escapeHtml(renderFormulaDictionary._query || '') + '" />' +
    '</div>';

    html += '<div class="chips-scroll">';
    cats.forEach(function (c) {
      html += '<button class="chip ' + (state.formulaCategory === c ? 'active' : '') + '" data-formula-cat="' + c + '">' + escapeHtml(c) + '</button>';
    });
    html += '</div>';

    var filtered = formulas.filter(function (f) {
      var catOk = state.formulaCategory === 'Semua' || f.cat === state.formulaCategory;
      var qOk = !q || (f.name + ' ' + f.desc + ' ' + f.syntax + ' ' + f.tip).toLowerCase().indexOf(q) !== -1;
      return catOk && qOk;
    });

    html += '<div style="font-size:12px;color:var(--text-muted);font-weight:700">Menampilkan ' + filtered.length + ' rumus</div>';

    filtered.forEach(function (f) {
      var tagCls = f.level === 'Wajib' ? 'tag-green' : f.level === 'Perusahaan' ? 'tag-amber' : 'tag-blue';
      var saved = isBookmarked('formula', f.name);
      html += '<div class="card" style="display:flex;flex-direction:column;gap:8px">' +
        '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px">' +
          '<div style="display:flex;align-items:center;gap:7px;flex-wrap:wrap">' +
            '<strong style="font-size:16px;font-family:var(--font-mono)">' + escapeHtml(f.name) + '</strong>' +
            '<span class="tag ' + tagCls + '">' + escapeHtml(f.level) + '</span>' +
            '<span class="tag tag-purple">' + escapeHtml(f.cat) + '</span>' +
          '</div>' +
          '<button class="btn btn-outline btn-sm" data-bookmark-formula="' + escapeHtml(f.name) + '">' + (saved ? '🔖' : 'Simpan') + '</button>' +
        '</div>' +
        '<div style="font-family:var(--font-mono);font-size:12px;color:var(--emerald-700);font-weight:700">' + escapeHtml(f.syntax) + '</div>' +
        '<div style="font-size:13.5px;color:var(--text-secondary)">' + escapeHtml(f.desc) + '</div>' +
        renderFormulaBox(f.example) +
        '<div style="font-size:12.3px;color:var(--text-muted)">💡 ' + escapeHtml(f.tip) + '</div>' +
      '</div>';
    });

    return html;
  }

  // =========================================================================
  // VIEW: CASES (WORKPLACE CASE STUDIES)
  // =========================================================================
  function renderCases() {
    if (state.selectedCaseId) {
      return renderCaseDetail(state.selectedCaseId);
    }

    var cases = DATA.cases || [];
    var depts = ['Semua', 'Sales', 'HRD', 'Gudang', 'Keuangan', 'E-Commerce', 'Purchasing', 'Customer Service', 'Manajemen'];

    var html = '<div class="section-header"><h2 class="section-title">Studi Kasus Dunia Kerja & Perusahaan</h2></div>';
    html += '<p style="margin:0;font-size:13px;color:var(--text-secondary)">Pelajari masalah nyata yang sering muncul di berbagai divisi kantor beserta dataset dan rumus penyelesaiannya.</p>';

    html += '<div class="chips-scroll">';
    depts.forEach(function (d) {
      html += '<button class="chip ' + (state.caseFilter === d ? 'active' : '') + '" data-case-filter="' + d + '">' + escapeHtml(d) + '</button>';
    });
    html += '</div>';

    var filtered = cases.filter(function (c) {
      return state.caseFilter === 'Semua' || c.dept.indexOf(state.caseFilter) !== -1;
    });

    filtered.forEach(function (c) {
      var done = state.completedCases.indexOf(c.id) !== -1;
      html += '<div class="card card-pressable" data-open-case="' + c.id + '">' +
        '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:6px">' +
          '<div style="display:flex;gap:6px;flex-wrap:wrap">' +
            '<span class="tag tag-amber">' + escapeHtml(c.dept) + '</span>' +
            '<span class="tag tag-blue">' + escapeHtml(c.difficulty) + '</span>' +
          '</div>' +
          (done ? '<span class="tag tag-green">✅ Tuntas</span>' : '<span style="font-size:12px;color:var(--text-muted);font-weight:700">+30 XP</span>') +
        '</div>' +
        '<div style="font-weight:800;font-size:15px;line-height:1.3;margin-bottom:4px">' + escapeHtml(c.title) + '</div>' +
        '<div style="font-size:13px;color:var(--text-secondary)">' + escapeHtml(c.goal) + '</div>' +
      '</div>';
    });

    return html;
  }

  function renderCaseDetail(caseId) {
    var c = (DATA.cases || []).find(function (item) { return item.id === caseId; });
    if (!c) {
      state.selectedCaseId = null;
      return renderCases();
    }

    var done = state.completedCases.indexOf(c.id) !== -1;
    var saved = isBookmarked('case', c.id);

    var html = '<div class="reader-topbar">' +
      '<button class="back-btn" id="case-back-btn">‹ Daftar Kasus</button>' +
      '<button class="btn btn-outline btn-sm" id="case-bookmark-btn">' + (saved ? '🔖 Tersimpan' : '🔖 Simpan') + '</button>' +
    '</div>';

    html += '<article class="lesson-article">' +
      '<div>' +
        '<div style="display:flex;gap:7px;margin-bottom:6px">' +
          '<span class="tag tag-amber">' + escapeHtml(c.dept) + '</span>' +
          '<span class="tag tag-blue">' + escapeHtml(c.difficulty) + '</span>' +
        '</div>' +
        '<h1>' + escapeHtml(c.title) + '</h1>' +
        '<p style="margin:6px 0 0;font-size:13.8px;color:var(--text-secondary)"><strong>Tujuan:</strong> ' + escapeHtml(c.goal) + '</p>' +
      '</div>';

    html += '<div class="article-block">' +
      '<h3>📊 Contoh Tabel Kerja</h3>' +
      renderTableHTML(c.table, true);
    if (c.masterTable) {
      html += '<div style="font-size:12.5px;font-weight:700;color:var(--text-muted);margin-top:4px">Tabel Referensi Master (Kolom J–L):</div>' +
        renderTableHTML(c.masterTable, false);
    }
    html += '</div>';

    c.steps.forEach(function (st) {
      html += '<div class="article-block">' +
        '<h3>' + escapeHtml(st.title) + '</h3>' +
        '<p>' + escapeHtml(st.desc) + '</p>' +
        (st.formula ? renderFormulaBox(st.formula) : '') +
      '</div>';
    });

    html += '<div class="callout callout-tip"><span style="font-size:18px">💼</span><div><strong>Intisari Dunia Kerja:</strong> ' + escapeHtml(c.takeaway) + '</div></div>';

    if (c.quiz) {
      html += '<div class="article-block">' +
        '<h3>🧠 Uji Pemahaman Kasus</h3>' +
        '<p style="font-weight:700;color:var(--text-primary)">' + escapeHtml(c.quiz.question) + '</p>' +
        '<div class="quiz-options">';
      c.quiz.options.forEach(function (opt, idx) {
        html += '<button class="quiz-opt" data-case-quiz="' + c.id + '" data-opt-idx="' + idx + '">' +
          String.fromCharCode(65 + idx) + '. ' + escapeHtml(opt) +
        '</button>';
      });
      html += '</div>' +
        '<div id="case-quiz-feedback" style="font-size:13px;font-weight:600;display:none"></div>' +
      '</div>';
    }

    html += '<button class="btn ' + (done ? 'btn-soft' : 'btn-primary') + '" id="case-complete-btn">' +
      (done ? '✅ Studi Kasus Sudah Tuntas' : '✓ Tandai Kasus Dipahami (+30 XP)') +
    '</button></article>';

    return html;
  }

  // =========================================================================
  // MODALS: SEARCH, BOOKMARKS, SIMULASI TES KERJA
  // =========================================================================
  function openModal(title, bodyHtml) {
    document.getElementById('modal-title').textContent = title;
    document.getElementById('modal-body').innerHTML = bodyHtml;
    document.getElementById('modal-backdrop').classList.remove('hidden');
  }

  function closeModal() {
    document.getElementById('modal-backdrop').classList.add('hidden');
  }

  function openSearchModal() {
    var html = '<div class="search-input-wrap">' +
      '<span>🔍</span>' +
      '<input type="search" id="global-search-input" placeholder="Ketik kata kunci: VLOOKUP, PivotTable, Freeze, Gaji..." autofocus />' +
    '</div>' +
    '<div id="global-search-results" style="display:flex;flex-direction:column;gap:8px">' +
      '<div style="font-size:13px;color:var(--text-muted);text-align:center;padding:16px">Ketik untuk mencari di semua pelajaran, menu Ribbon, rumus, dan studi kasus.</div>' +
    '</div>';
    openModal('Cari Apa Saja', html);
    setTimeout(function () {
      var inp = document.getElementById('global-search-input');
      if (inp) inp.focus();
    }, 80);
  }

  function runGlobalSearch(query) {
    var box = document.getElementById('global-search-results');
    if (!box) return;
    var q = query.toLowerCase().trim();
    if (!q) {
      box.innerHTML = '<div style="font-size:13px;color:var(--text-muted);text-align:center;padding:16px">Ketik minimal 2 huruf untuk mulai mencari.</div>';
      return;
    }

    var results = [];
    getAllLessons().forEach(function (item) {
      var text = (item.lesson.title + ' ' + item.lesson.summary).toLowerCase();
      if (text.indexOf(q) !== -1) {
        results.push({ type: 'Materi', title: item.lesson.title, sub: 'Level ' + item.level.number + ' • ' + item.lesson.duration, action: 'lesson', id: item.lesson.id });
      }
    });
    (DATA.formulas || []).forEach(function (f) {
      if ((f.name + ' ' + f.desc).toLowerCase().indexOf(q) !== -1) {
        results.push({ type: 'Rumus', title: f.name, sub: f.desc, action: 'formula', id: f.example });
      }
    });
    (DATA.cases || []).forEach(function (c) {
      if ((c.title + ' ' + c.dept + ' ' + c.goal).toLowerCase().indexOf(q) !== -1) {
        results.push({ type: 'Kasus', title: c.title, sub: c.dept, action: 'case', id: c.id });
      }
    });
    (DATA.ribbonTabs || []).forEach(function (t) {
      t.groups.forEach(function (g) {
        g.commands.forEach(function (cmd) {
          if ((cmd.name + ' ' + cmd.desc).toLowerCase().indexOf(q) !== -1) {
            results.push({ type: 'Menu ' + t.name, title: cmd.name, sub: cmd.desc, action: 'menu', id: t.id });
          }
        });
      });
    });

    if (!results.length) {
      box.innerHTML = '<div style="font-size:13px;color:var(--text-muted);text-align:center;padding:16px">Tidak ditemukan hasil untuk "' + escapeHtml(query) + '".</div>';
      return;
    }

    var out = '';
    results.slice(0, 18).forEach(function (r) {
      out += '<div class="card card-pressable" style="padding:11px 13px" data-search-act="' + r.action + '" data-search-id="' + escapeHtml(r.id) + '">' +
        '<div style="display:flex;align-items:center;gap:6px;margin-bottom:2px">' +
          '<span class="tag tag-green">' + escapeHtml(r.type) + '</span>' +
          '<strong style="font-size:13.5px">' + escapeHtml(r.title) + '</strong>' +
        '</div>' +
        '<div style="font-size:12px;color:var(--text-secondary)">' + escapeHtml(r.sub) + '</div>' +
      '</div>';
    });
    box.innerHTML = out;
  }

  function openBookmarksModal() {
    if (!state.bookmarks.length) {
      openModal('Materi Tersimpan', '<div style="text-align:center;padding:24px;color:var(--text-muted)">Belum ada materi, rumus, atau kasus yang disimpan. Ketuk tombol 🔖 di dalam materi untuk menyimpannya di sini!</div>');
      return;
    }
    var html = '';
    state.bookmarks.forEach(function (b) {
      var label = b.type === 'lesson' ? 'Materi' : b.type === 'formula' ? 'Rumus' : 'Studi Kasus';
      html += '<div class="card card-pressable" style="padding:12px;display:flex;justify-content:space-between;align-items:center;gap:10px" data-open-bookmark="' + b.type + ':' + escapeHtml(b.id) + '">' +
        '<div>' +
          '<span class="tag tag-blue">' + label + '</span> ' +
          '<strong style="font-size:14px">' + escapeHtml(b.title) + '</strong>' +
        '</div>' +
        '<span style="font-weight:800;color:var(--emerald-600)">Buka ›</span>' +
      '</div>';
    });
    openModal('Materi Tersimpan (' + state.bookmarks.length + ')', html);
  }

  // Simulasi Tes Kerja State
  var examSession = { idx: 0, score: 0, answered: false };

  function openExamModal() {
    examSession = { idx: 0, score: 0, answered: false };
    renderExamQuestion();
  }

  function renderExamQuestion() {
    var qs = DATA.examQuestions || [];
    if (examSession.idx >= qs.length) {
      var prevBest = state.bestExamScore || 0;
      if (examSession.score > prevBest) state.bestExamScore = examSession.score;
      addXP(examSession.score * 5);
      saveState();

      var gradeMsg = examSession.score >= 17 ? '🏆 Luar Biasa! Kamu sangat siap tes kerja Admin/Analis Excel!' :
        examSession.score >= 13 ? '👏 Bagus! Perkuat bagian VLOOKUP/SUMIFS dan studi kasus.' :
        '💪 Terus semangat! Ulangi Level 0–3 lalu coba tes lagi.';

      var doneHtml = '<div style="text-align:center;padding:12px 4px;display:flex;flex-direction:column;gap:12px">' +
        '<div style="font-size:42px">' + (examSession.score >= 16 ? '🏆' : '🎯') + '</div>' +
        '<div style="font-size:22px;font-weight:800">Skor Akhir: ' + examSession.score + ' / ' + qs.length + '</div>' +
        '<p style="margin:0;color:var(--text-secondary)">' + gradeMsg + '</p>' +
        '<div class="tag tag-amber" style="margin:0 auto">Bonus +' + (examSession.score * 5) + ' XP didapat!</div>' +
        '<button class="btn btn-primary" id="exam-retry-btn">Ulangi Simulasi Tes</button>' +
      '</div>';
      openModal('Hasil Simulasi Tes Kerja', doneHtml);
      render();
      return;
    }

    var q = qs[examSession.idx];
    var html = '<div style="display:flex;justify-content:space-between;font-size:12px;font-weight:700;color:var(--text-muted)">' +
      '<span>Soal ' + (examSession.idx + 1) + ' dari ' + qs.length + '</span>' +
      '<span>Benar: ' + examSession.score + '</span>' +
    '</div>' +
    '<div style="font-weight:800;font-size:15px;line-height:1.4">' + escapeHtml(q.q) + '</div>' +
    '<div class="quiz-options">';
    q.opts.forEach(function (o, i) {
      html += '<button class="quiz-opt" data-exam-opt="' + i + '">' + String.fromCharCode(65 + i) + '. ' + escapeHtml(o) + '</button>';
    });
    html += '</div>' +
      '<div id="exam-feedback" style="display:none;font-size:13px;padding:10px;border-radius:10px;background:var(--bg-soft)"></div>' +
      '<button class="btn btn-primary hidden" id="exam-next-btn">' + (examSession.idx + 1 === qs.length ? 'Lihat Skor Akhir' : 'Soal Berikutnya ›') + '</button>';

    openModal('Simulasi Tes Kerja Excel', html);
  }

  // =========================================================================
  // MAIN RENDER & EVENT DELEGATION
  // =========================================================================
  function render() {
    var main = document.getElementById('main-content');
    if (state.activeTab === 'home') main.innerHTML = renderHome();
    else if (state.activeTab === 'learn') main.innerHTML = renderLearn();
    else if (state.activeTab === 'menus') main.innerHTML = renderMenus();
    else if (state.activeTab === 'lab') main.innerHTML = renderLab();
    else if (state.activeTab === 'cases') main.innerHTML = renderCases();
    updateHeader();
  }

  document.addEventListener('click', function (e) {
    var target = e.target;

    // Bottom Navigation
    var navBtn = target.closest('.nav-item');
    if (navBtn) {
      navigateTo(navBtn.getAttribute('data-tab'));
      return;
    }

    // Quick Tile Nav
    var qTile = target.closest('[data-nav]');
    if (qTile) {
      navigateTo(qTile.getAttribute('data-nav'));
      return;
    }

    // Copy Formula
    var copyBtn = target.closest('[data-copy]');
    if (copyBtn) {
      copyText(copyBtn.getAttribute('data-copy'));
      return;
    }

    // Try Formula in Lab
    var tryBtn = target.closest('[data-try-formula]');
    if (tryBtn) {
      var fStr = tryBtn.getAttribute('data-try-formula');
      navigateTo('lab', { labSubTab: 'sim', formula: fStr });
      showToast('Rumus dimuat ke Lab Simulator!');
      return;
    }

    // Open Lesson
    var openLs = target.closest('[data-open-lesson]');
    if (openLs) {
      navigateTo('learn', { lessonId: openLs.getAttribute('data-open-lesson') });
      return;
    }

    // Toggle Level Accordion
    var lvlBtn = target.closest('[data-toggle-level]');
    if (lvlBtn) {
      var lvlId = lvlBtn.getAttribute('data-toggle-level');
      state.expandedLevels[lvlId] = !state.expandedLevels[lvlId];
      saveState();
      render();
      return;
    }

    // Lesson Back
    if (target.closest('#lesson-back-btn')) {
      navigateTo('learn', { lessonId: null });
      return;
    }

    // Lesson Bookmark
    if (target.closest('#lesson-bookmark-btn')) {
      var found = getAllLessons().find(function (x) { return x.lesson.id === state.selectedLessonId; });
      if (found) {
        toggleBookmark('lesson', found.lesson.id, found.lesson.title);
        render();
      }
      return;
    }

    // Lesson Complete
    if (target.closest('#lesson-complete-btn')) {
      var cur = getAllLessons().find(function (x) { return x.lesson.id === state.selectedLessonId; });
      if (cur && state.completedLessons.indexOf(cur.lesson.id) === -1) {
        state.completedLessons.push(cur.lesson.id);
        addXP(cur.lesson.xp);
        showToast('Hebat! +' + cur.lesson.xp + ' XP didapat!');
        render();
      } else {
        showToast('Materi ini sudah kamu selesaikan!');
      }
      return;
    }

    // Lesson Mini Quiz
    var lqBtn = target.closest('[data-lesson-quiz]');
    if (lqBtn) {
      var lid = lqBtn.getAttribute('data-lesson-quiz');
      var oIdx = parseInt(lqBtn.getAttribute('data-opt-idx'), 10);
      var lObj = getAllLessons().find(function (x) { return x.lesson.id === lid; });
      if (!lObj || !lObj.lesson.quiz) return;
      var qz = lObj.lesson.quiz;
      var opts = lqBtn.parentElement.querySelectorAll('.quiz-opt');
      opts.forEach(function (b, idx) {
        b.classList.remove('correct', 'wrong');
        if (idx === qz.answerIndex) b.classList.add('correct');
        else if (idx === oIdx) b.classList.add('wrong');
      });
      var fb = document.getElementById('lesson-quiz-feedback');
      if (fb) {
        fb.style.display = 'block';
        if (oIdx === qz.answerIndex) {
          fb.style.color = 'var(--emerald-700)';
          fb.textContent = '✅ Tepat! ' + qz.explanation;
          if (state.passedLessonQuizzes.indexOf(lid) === -1) {
            state.passedLessonQuizzes.push(lid);
            addXP(15);
            showToast('Jawaban Benar! +15 XP');
          }
        } else {
          fb.style.color = 'var(--rose-600)';
          fb.textContent = '❌ Kurang tepat. ' + qz.explanation;
        }
      }
      return;
    }

    // Ribbon Tab Switch
    var ribBtn = target.closest('[data-ribbon-tab]');
    if (ribBtn) {
      state.selectedRibbonId = ribBtn.getAttribute('data-ribbon-tab');
      saveState();
      render();
      return;
    }

    // Lab Sub Tab
    var labSub = target.closest('[data-lab-sub]');
    if (labSub) {
      state.labSubTab = labSub.getAttribute('data-lab-sub');
      saveState();
      render();
      return;
    }

    // Lab Dataset Switch
    var labDs = target.closest('[data-lab-ds]');
    if (labDs) {
      currentLabDatasetKey = labDs.getAttribute('data-lab-ds');
      currentLabFormula = labDatasets[currentLabDatasetKey].presets[0];
      render();
      return;
    }

    // Lab Preset Formula
    var presetBtn = target.closest('[data-preset-formula]');
    if (presetBtn) {
      currentLabFormula = presetBtn.getAttribute('data-preset-formula');
      render();
      return;
    }

    // Lab Evaluate Button
    if (target.closest('#lab-eval-btn')) {
      var inp = document.getElementById('lab-formula-input');
      if (inp) {
        currentLabFormula = inp.value;
        render();
      }
      return;
    }

    // Edit Lab Cell
    var editCell = target.closest('[data-edit-cell]');
    if (editCell) {
      var coords = editCell.getAttribute('data-edit-cell').split(',');
      var rI = parseInt(coords[0], 10);
      var cI = parseInt(coords[1], 10);
      var curVal = labDatasets[currentLabDatasetKey].rows[rI][cI];
      var nextVal = prompt('Ubah nilai sel (Baris ' + (rI + 2) + ', Kolom ' + String.fromCharCode(65 + cI) + '):', curVal);
      if (nextVal !== null) {
        var num = Number(nextVal);
        labDatasets[currentLabDatasetKey].rows[rI][cI] = (nextVal.trim() !== '' && !isNaN(num)) ? num : nextVal;
        render();
      }
      return;
    }

    // Lab Challenge Navigation & Check
    if (target.closest('#ch-prev-btn')) {
      currentChallengeIdx = (currentChallengeIdx - 1 + labChallenges.length) % labChallenges.length;
      currentLabDatasetKey = labChallenges[currentChallengeIdx].dataset;
      render();
      return;
    }
    if (target.closest('#ch-next-btn')) {
      currentChallengeIdx = (currentChallengeIdx + 1) % labChallenges.length;
      currentLabDatasetKey = labChallenges[currentChallengeIdx].dataset;
      render();
      return;
    }
    if (target.closest('#ch-hint-btn')) {
      currentLabFormula = labChallenges[currentChallengeIdx].hint;
      currentLabDatasetKey = labChallenges[currentChallengeIdx].dataset;
      render();
      showToast('Contoh rumus dimasukkan ke fx!');
      return;
    }
    if (target.closest('#ch-check-btn')) {
      var inpEl = document.getElementById('lab-formula-input');
      if (inpEl) currentLabFormula = inpEl.value;
      var chObj = labChallenges[currentChallengeIdx];
      var dsObj = labDatasets[currentLabDatasetKey];
      var ev = ENGINE.evaluate(currentLabFormula, [dsObj.headers].concat(dsObj.rows));
      if (currentLabDatasetKey !== chObj.dataset) {
        showToast('Pindahkan dataset ke "' + labDatasets[chObj.dataset].name + '" dulu!');
        return;
      }
      if (ev.ok && String(ev.value).trim() === String(chObj.expected).trim() && currentLabFormula.trim().startsWith('=')) {
        if (state.solvedChallenges.indexOf(chObj.id) === -1) {
          state.solvedChallenges.push(chObj.id);
          addXP(25);
          showToast('🎉 Benar! Tantangan selesai (+25 XP)');
        } else {
          showToast('🎉 Benar sekali!');
        }
        render();
      } else {
        showToast('Belum cocok! Hasilmu: ' + (ev.ok ? ev.value : ev.error) + ' (Target: ' + chObj.expected + ')');
      }
      return;
    }

    // Formula Category Filter
    var fCat = target.closest('[data-formula-cat]');
    if (fCat) {
      state.formulaCategory = fCat.getAttribute('data-formula-cat');
      render();
      return;
    }

    // Bookmark Formula
    var bmFormula = target.closest('[data-bookmark-formula]');
    if (bmFormula) {
      var fName = bmFormula.getAttribute('data-bookmark-formula');
      toggleBookmark('formula', fName, 'Rumus ' + fName);
      render();
      return;
    }

    // Cases Filter & Open
    var cFilt = target.closest('[data-case-filter]');
    if (cFilt) {
      state.caseFilter = cFilt.getAttribute('data-case-filter');
      render();
      return;
    }
    var openCase = target.closest('[data-open-case]');
    if (openCase) {
      navigateTo('cases', { caseId: openCase.getAttribute('data-open-case') });
      return;
    }
    if (target.closest('#case-back-btn')) {
      navigateTo('cases', { caseId: null });
      return;
    }
    if (target.closest('#case-bookmark-btn')) {
      var csObj = (DATA.cases || []).find(function (x) { return x.id === state.selectedCaseId; });
      if (csObj) {
        toggleBookmark('case', csObj.id, csObj.title);
        render();
      }
      return;
    }
    if (target.closest('#case-complete-btn')) {
      if (state.completedCases.indexOf(state.selectedCaseId) === -1) {
        state.completedCases.push(state.selectedCaseId);
        addXP(30);
        showToast('Mantap! Studi kasus selesai (+30 XP)');
        render();
      } else {
        showToast('Studi kasus ini sudah tuntas!');
      }
      return;
    }

    // Case Quiz
    var cqBtn = target.closest('[data-case-quiz]');
    if (cqBtn) {
      var cid = cqBtn.getAttribute('data-case-quiz');
      var cOpt = parseInt(cqBtn.getAttribute('data-opt-idx'), 10);
      var caseObj = (DATA.cases || []).find(function (x) { return x.id === cid; });
      if (!caseObj || !caseObj.quiz) return;
      cqBtn.parentElement.querySelectorAll('.quiz-opt').forEach(function (b, i) {
        b.classList.remove('correct', 'wrong');
        if (i === caseObj.quiz.answerIndex) b.classList.add('correct');
        else if (i === cOpt) b.classList.add('wrong');
      });
      var cFb = document.getElementById('case-quiz-feedback');
      if (cFb) {
        cFb.style.display = 'block';
        cFb.style.color = cOpt === caseObj.quiz.answerIndex ? 'var(--emerald-700)' : 'var(--rose-600)';
        cFb.textContent = (cOpt === caseObj.quiz.answerIndex ? '✅ Benar! ' : '❌ Belum tepat. ') + caseObj.quiz.explanation;
      }
      return;
    }

    // Home Specific Buttons
    if (target.closest('#home-continue-btn')) {
      var allL = getAllLessons();
      var nextL = allL.find(function (x) { return state.completedLessons.indexOf(x.lesson.id) === -1; }) || allL[0];
      navigateTo('learn', { lessonId: nextL.lesson.id });
      return;
    }
    if (target.closest('#home-all-formulas-btn')) {
      navigateTo('lab', { labSubTab: 'dict' });
      return;
    }
    if (target.closest('#home-exam-btn') || target.closest('#home-exam-btn-2')) {
      openExamModal();
      return;
    }

    // Top Bar Actions
    if (target.closest('#brand-home-btn')) {
      navigateTo('home');
      return;
    }
    if (target.closest('#search-open-btn')) {
      openSearchModal();
      return;
    }
    if (target.closest('#bookmark-open-btn')) {
      openBookmarksModal();
      return;
    }
    if (target.closest('#theme-toggle-btn')) {
      state.theme = state.theme === 'dark' ? 'light' : 'dark';
      saveState();
      applyTheme();
      return;
    }
    if (target.closest('#width-toggle-btn')) {
      state.wideMode = !state.wideMode;
      saveState();
      applyWidthMode();
      showToast(state.wideMode ? 'Mode Layar Lebar aktif' : 'Mode HP (Mobile) aktif');
      return;
    }

    // Modal Controls
    if (target.closest('#modal-close-btn') || target.id === 'modal-backdrop') {
      closeModal();
      return;
    }

    var searchResult = target.closest('[data-search-act]');
    if (searchResult) {
      var act = searchResult.getAttribute('data-search-act');
      var sid = searchResult.getAttribute('data-search-id');
      closeModal();
      if (act === 'lesson') navigateTo('learn', { lessonId: sid });
      else if (act === 'formula') navigateTo('lab', { labSubTab: 'sim', formula: sid });
      else if (act === 'case') navigateTo('cases', { caseId: sid });
      else if (act === 'menu') {
        state.selectedRibbonId = sid;
        renderMenus._query = '';
        navigateTo('menus');
      }
      return;
    }

    var bmOpen = target.closest('[data-open-bookmark]');
    if (bmOpen) {
      var parts = bmOpen.getAttribute('data-open-bookmark').split(':');
      var bType = parts[0];
      var bId = parts.slice(1).join(':');
      closeModal();
      if (bType === 'lesson') navigateTo('learn', { lessonId: bId });
      else if (bType === 'case') navigateTo('cases', { caseId: bId });
      else if (bType === 'formula') {
        renderFormulaDictionary._query = bId;
        state.formulaCategory = 'Semua';
        navigateTo('lab', { labSubTab: 'dict' });
      }
      return;
    }

    // Exam Options
    var examOpt = target.closest('[data-exam-opt]');
    if (examOpt && !examSession.answered) {
      examSession.answered = true;
      var chosen = parseInt(examOpt.getAttribute('data-exam-opt'), 10);
      var curQ = DATA.examQuestions[examSession.idx];
      if (chosen === curQ.ans) examSession.score++;
      examOpt.parentElement.querySelectorAll('.quiz-opt').forEach(function (b, i) {
        if (i === curQ.ans) b.classList.add('correct');
        else if (i === chosen) b.classList.add('wrong');
      });
      var eFb = document.getElementById('exam-feedback');
      if (eFb) {
        eFb.style.display = 'block';
        eFb.innerHTML = (chosen === curQ.ans ? '<strong style="color:var(--emerald-700)">✅ Benar!</strong> ' : '<strong style="color:var(--rose-600)">❌ Kurang tepat.</strong> ') + escapeHtml(curQ.exp);
      }
      var nextBtn = document.getElementById('exam-next-btn');
      if (nextBtn) nextBtn.classList.remove('hidden');
      return;
    }

    if (target.closest('#exam-next-btn')) {
      examSession.idx++;
      examSession.answered = false;
      renderExamQuestion();
      return;
    }
    if (target.closest('#exam-retry-btn')) {
      openExamModal();
      return;
    }
  });

  // Live Input Listeners
  document.addEventListener('input', function (e) {
    if (e.target.id === 'menu-search-input') {
      renderMenus._query = e.target.value;
      var pos = e.target.selectionStart;
      render();
      var reEl = document.getElementById('menu-search-input');
      if (reEl) {
        reEl.focus();
        try { reEl.setSelectionRange(pos, pos); } catch (err) {}
      }
    } else if (e.target.id === 'formula-search-input') {
      renderFormulaDictionary._query = e.target.value;
      var fPos = e.target.selectionStart;
      render();
      var reF = document.getElementById('formula-search-input');
      if (reF) {
        reF.focus();
        try { reF.setSelectionRange(fPos, fPos); } catch (err) {}
      }
    } else if (e.target.id === 'global-search-input') {
      runGlobalSearch(e.target.value);
    }
  });

  document.addEventListener('keydown', function (e) {
    if (e.key === 'Enter' && e.target.id === 'lab-formula-input') {
      currentLabFormula = e.target.value;
      render();
    } else if (e.key === 'Escape') {
      closeModal();
    }
  });

  function ensurePngIcons() {
    if (location.protocol !== 'https:' && location.protocol !== 'http:') return;
    var testImg = new Image();
    testImg.onerror = function () {
      var svgMarkup = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512">' +
        '<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1">' +
        '<stop offset="0%" stop-color="#059669"/><stop offset="100%" stop-color="#0D9488"/>' +
        '</linearGradient></defs>' +
        '<rect width="512" height="512" fill="url(#g)"/>' +
        '<rect x="96" y="112" width="320" height="288" rx="44" fill="rgba(255,255,255,0.18)" stroke="#ffffff" stroke-width="14"/>' +
        '<line x1="96" y1="208" x2="416" y2="208" stroke="rgba(255,255,255,0.65)" stroke-width="10"/>' +
        '<line x1="96" y1="304" x2="416" y2="304" stroke="rgba(255,255,255,0.65)" stroke-width="10"/>' +
        '<line x1="256" y1="112" x2="256" y2="400" stroke="rgba(255,255,255,0.65)" stroke-width="10"/>' +
        '<path d="M144 344 L224 256 L288 288 L384 168" fill="none" stroke="#FDE047" stroke-width="26" stroke-linecap="round" stroke-linejoin="round"/>' +
        '<path d="M320 168 H384 V232" fill="none" stroke="#FFFFFF" stroke-width="24" stroke-linecap="round" stroke-linejoin="round"/>' +
        '<circle cx="392" cy="116" r="56" fill="#F59E0B" stroke="#FFFFFF" stroke-width="14"/>' +
        '<text x="392" y="136" text-anchor="middle" font-family="sans-serif" font-size="60" font-weight="800" font-style="italic" fill="#FFFFFF">fx</text>' +
        '</svg>';
      var svgImg = new Image();
      svgImg.onload = function () {
        try {
          var c = document.createElement('canvas');
          c.width = 192;
          c.height = 192;
          var ctx = c.getContext('2d');
          ctx.drawImage(svgImg, 0, 0, 192, 192);
          var pngUrl = c.toDataURL('image/png');
          var appleLink = document.querySelector('link[rel="apple-touch-icon"]');
          if (appleLink) appleLink.href = pngUrl;
          var icon192 = document.querySelector('link[rel="icon"][sizes="192x192"]');
          if (icon192) icon192.href = pngUrl;
        } catch (err) {}
      };
      svgImg.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgMarkup);
    };
    testImg.src = 'icons/icon-192.png';
  }

  // Initialize App
  applyTheme();
  applyWidthMode();
  setActiveNav(state.activeTab);
  render();
  ensurePngIcons();

  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.protocol === 'http:')) {
    navigator.serviceWorker.register('sw.js').catch(function () {});
  }
})();
