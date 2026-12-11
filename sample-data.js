/**
 * Built-in Sample Dataset matching "New Progress kapal Desember 2026.xlsx"
 * PT. Citra Bahari Shipyard - Tegal, Desember 2026
 */
(function (global) {
  'use strict';

  function buildRangeCols(groupsSpec) {
    const timelineCols = [];
    const timelineGroups = [];
    let idx = 0;
    for (const grp of groupsSpec) {
      timelineGroups.push({
        label: grp.label,
        startIdx: idx,
        span: grp.days.length,
      });
      for (const d of grp.days) {
        timelineCols.push({
          col: idx + 3,
          label: String(d),
          groupLabel: grp.label,
        });
        idx++;
      }
    }
    return { timelineCols, timelineGroups };
  }

  function range(start, end) {
    const arr = [];
    for (let i = start; i <= end; i++) arr.push(i);
    return arr;
  }

  // 1. SEMAR EMPAT PULUH
  const semarTimeline = buildRangeCols([
    { label: 'Desember 2026 (Tanggal)', days: range(2, 15) },
  ]);
  const semarItems = [
    { isCategory: true, no: 'A.', name: 'Bagian konstruksi', segments: [], progress: null },
    { isCategory: false, no: '1', name: 'Perbaikan konstruksi winch', segments: [{ startIdx: 0, endIdx: 8 }], progress: null },
    { isCategory: false, no: '2', name: 'Pemasangan sling, roll, dan pelindung jangkar', segments: [{ startIdx: 5, endIdx: 10 }], progress: null },
    { isCategory: false, no: '3', name: 'Pemasangan pelindung sling winch', segments: [{ startIdx: 6, endIdx: 13 }], progress: null },
    { isCategory: true, no: 'B.', name: 'Bagian interior', segments: [], progress: null },
    { isCategory: false, no: '1', name: 'Pemasangan AC ruangan', segments: [{ startIdx: 0, endIdx: 2 }], progress: null },
    { isCategory: false, no: '2', name: 'Pemasangan pintu kamar ABK', segments: [{ startIdx: 0, endIdx: 6 }], progress: null },
    { isCategory: false, no: '3', name: 'Penyemenan lantai tiap ruangan lantai 1', segments: [{ startIdx: 1, endIdx: 8 }], progress: null },
    { isCategory: false, no: '4', name: 'Penyemenan lantai tiap ruangan lantai 2', segments: [{ startIdx: 3, endIdx: 11 }], progress: null },
    { isCategory: false, no: '5', name: 'Penyemenan lantai tiap ruangan lantai 3', segments: [{ startIdx: 6, endIdx: 12 }], progress: null },
    { isCategory: false, no: '6', name: 'Pemasangan tempat tidur, lemari, dan meja lantai 1', segments: [{ startIdx: 0, endIdx: 4 }], progress: null },
    { isCategory: false, no: '7', name: 'Pemasangan tempat tidur, lemari, dan meja lantai 2', segments: [{ startIdx: 2, endIdx: 10 }], progress: null },
    { isCategory: false, no: '8', name: 'Pemasangan tempat tidur, lemari, dan meja lantai 3', segments: [{ startIdx: 6, endIdx: 12 }], progress: null },
    { isCategory: false, no: '9', name: 'Pemasangan vinyl lantai 1', segments: [{ startIdx: 0, endIdx: 7 }], progress: null },
    { isCategory: false, no: '10', name: 'Pemasangan vinyl lantai 2', segments: [{ startIdx: 3, endIdx: 9 }], progress: null },
    { isCategory: false, no: '11', name: 'Pemasangan vinyl lantai 3', segments: [{ startIdx: 8, endIdx: 13 }], progress: null },
    { isCategory: false, no: '12', name: 'Pemasangan keramik kamar mandi', segments: [{ startIdx: 0, endIdx: 2 }], progress: null },
    { isCategory: false, no: '13', name: 'Pemasangan kayu untuk landasan crane', segments: [{ startIdx: 2, endIdx: 10 }], progress: null },
    { isCategory: false, no: '14', name: 'Pemasangan balok kayu untuk landasan boom crane', segments: [{ startIdx: 8, endIdx: 11 }], progress: null },
    { isCategory: true, no: 'C.', name: 'Bagian listrik', segments: [], progress: null },
    { isCategory: false, no: '1', name: 'Penyambungan kabel ke MSB', segments: [{ startIdx: 0, endIdx: 6 }], progress: null },
    { isCategory: false, no: '2', name: 'Pemasangan stop kontak tiap ruangan', segments: [{ startIdx: 4, endIdx: 11 }], progress: null },
    { isCategory: true, no: 'D.', name: 'Bagian pipa', segments: [], progress: null },
    { isCategory: false, no: '1', name: 'Pemasangan pipa springkler', segments: [{ startIdx: 0, endIdx: 3 }], progress: null },
    { isCategory: false, no: '2', name: 'Pemasangan instalasi pipa ke pompa', segments: [{ startIdx: 3, endIdx: 7 }], progress: null },
    { isCategory: false, no: '3', name: 'Pemasangan instalasi pipa ke genset', segments: [{ startIdx: 7, endIdx: 13 }], progress: null },
    { isCategory: false, no: '4', name: 'Penutupan kotak seachest', segments: [{ startIdx: 6, endIdx: 9 }], progress: null },
    { isCategory: true, no: 'E.', name: 'Lain-lain', segments: [], progress: null },
    { isCategory: false, no: '1', name: 'Pengujian press kekedapan tangki', segments: [{ startIdx: 0, endIdx: 9 }], progress: null },
  ];

  // 2. HUBMAR 05
  const hubmarTimeline = buildRangeCols([
    { label: 'Dec-26', days: [1, 2, 3, 4] },
    { label: 'Jan-27', days: [1, 2, 3, 4] },
  ]);
  const hubmarItems = [
    { isCategory: false, no: '1', name: 'Pemanjangan kapal', segments: [{ startIdx: 0, endIdx: 1 }], progress: null },
    { isCategory: false, no: '2', name: 'Pembuatan konstruksi ceruk haluan', segments: [{ startIdx: 1, endIdx: 3 }], progress: null },
    { isCategory: false, no: '3', name: 'Pemasangan manhole', segments: [{ startIdx: 2, endIdx: 4 }], progress: null },
    { isCategory: false, no: '4', name: 'Pemasangan bullwark', segments: [{ startIdx: 3, endIdx: 5 }], progress: null },
    { isCategory: false, no: '5', name: 'Pemasangan instalasi pipa', segments: [{ startIdx: 3, endIdx: 6 }], progress: null },
    { isCategory: false, no: '6', name: 'Pemasangan instalasi listrik', segments: [{ startIdx: 5, endIdx: 7 }], progress: null },
  ];

  // 3. TB CHATAY 38 (Nov 10..30 = 21 cols, Des 1..12 = 12 cols => 33 cols)
  const chatayTimeline = buildRangeCols([
    { label: 'Nov-26', days: range(10, 30) },
    { label: 'Desember 2026', days: range(1, 12) },
  ]);
  // Nov 10 = idx 0, Nov 17 = idx 7, Nov 18 = idx 8, Des 1 = idx 21, Des 4 = idx 24, Des 6 = idx 26
  const chatayItems = [
    { isCategory: false, no: '5', name: 'Pondasi liferaft kiri', segments: [{ startIdx: 8, endIdx: 15 }], progress: 100 },
    { isCategory: false, no: '6', name: 'Tangga gangway (dari deck ke deck anjungan kiri)', segments: [{ startIdx: 8, endIdx: 12 }], progress: 100 },
    { isCategory: false, no: '7', name: 'Rekondisi pegangan release towinghook buritan', segments: [{ startIdx: 8, endIdx: 13 }], progress: 100 },
    { isCategory: false, no: '8', name: 'Tangga naik turun deck buritan ke deck steering room', segments: [{ startIdx: 8, endIdx: 14 }], progress: 100 },
    { isCategory: false, no: '9', name: 'Rekondisi pipa tali towing buritan', segments: [{ startIdx: 8, endIdx: 14 }], progress: 100 },
    { isCategory: false, no: '10', name: 'Bullwark kanan', segments: [{ startIdx: 8, endIdx: 17 }], progress: 100 },
    { isCategory: false, no: '11', name: 'Tangga naik deck haluan ke anjungan', segments: [{ startIdx: 8, endIdx: 13 }], progress: 100 },
    { isCategory: false, no: '12', name: 'Linggi haluan', segments: [{ startIdx: 8, endIdx: 14 }], progress: 100 },
    { isCategory: false, no: '13', name: 'Pipa hydrolik winch jangkar', segments: [{ startIdx: 8, endIdx: 15 }], progress: 100 },
    { isCategory: false, no: '14', name: 'Pipa udara chainlocker', segments: [{ startIdx: 8, endIdx: 16 }], progress: 100 },
    { isCategory: false, no: '15', name: 'Pipa udara forepeak', segments: [{ startIdx: 8, endIdx: 16 }], progress: 80 },
    { isCategory: false, no: '16', name: 'Pipa pendingin AE kiri', segments: [{ startIdx: 8, endIdx: 15 }, { startIdx: 21, endIdx: 23 }], progress: 80 },
    { isCategory: false, no: '17', name: 'Reposisi pipa pendingin shaftpropeller kanan kiri', segments: [{ startIdx: 8, endIdx: 19 }, { startIdx: 22, endIdx: 23 }], progress: 80 },
    { isCategory: false, no: '18', name: 'Rekondisi pipa jalur kabel', segments: [{ startIdx: 8, endIdx: 20 }], progress: 100 },
    { isCategory: false, no: '19', name: 'Rekondisi pipa quick close valve', segments: [{ startIdx: 8, endIdx: 19 }], progress: 100 },
    { isCategory: false, no: '20', name: 'Kupingan dapra', segments: [{ startIdx: 8, endIdx: 17 }, { startIdx: 22, endIdx: 23 }], progress: 80 },
    { isCategory: false, no: '21', name: 'Pengelasan limite suite steering room', segments: [{ startIdx: 21, endIdx: 23 }], progress: 80 },
  ];

  // 4. TK CSF 3008 (Okt 21..30 = 10 cols, Nov 1..30 = 30 cols, Des 1..14 = 14 cols => 54 cols)
  const csfTimeline = buildRangeCols([
    { label: 'Oktober 2026', days: range(21, 30) },
    { label: 'Nov-26', days: range(1, 30) },
    { label: 'Desember 2026', days: range(1, 14) },
  ]);
  // Okt 21 = 0, Okt 26 = 5, Okt 27 = 6, Nov 1 = 10, Des 1 = 40, Des 14 = 53
  const csfItems = [
    { isCategory: false, no: '1', name: 'Bottom kanan kiri', segments: [{ startIdx: 6, endIdx: 43 }], progress: 80 },
    { isCategory: false, no: '2', name: 'Lambung kanan kiri', segments: [{ startIdx: 13, endIdx: 43 }], progress: 80 },
    { isCategory: false, no: '3', name: 'Bilga kanan kiri', segments: [{ startIdx: 18, endIdx: 40 }], progress: 80 },
    { isCategory: false, no: '4', name: 'Internal tangki (Tangki forepeak, tangki 8S, tangki 7S, tangki 5S)', segments: [{ startIdx: 7, endIdx: 37 }], progress: 100 },
    { isCategory: false, no: '5', name: 'Fender kanan kiri depan belakang', segments: [{ startIdx: 8, endIdx: 46 }], progress: 75 },
    { isCategory: false, no: '6', name: 'Pintu emergency sideboard depan', segments: [{ startIdx: 9, endIdx: 14 }], progress: 100 },
    { isCategory: false, no: '7', name: 'Tutup bolder kanan kiri', segments: [{ startIdx: 38, endIdx: 44 }], progress: 50 },
    { isCategory: false, no: '8', name: 'Seluncur roller jangkar', segments: [{ startIdx: 38, endIdx: 44 }], progress: 50 },
    { isCategory: false, no: '9', name: 'Penggantian tutup manhole FP, 4CP, 4CS', segments: [{ startIdx: 30, endIdx: 41 }], progress: 80 },
    { isCategory: false, no: '10', name: 'Bongkar pasang zinc anode', segments: [{ startIdx: 49, endIdx: 52 }], progress: null },
    { isCategory: false, no: '11', name: 'Maindeck kiri', segments: [{ startIdx: 25, endIdx: 40 }], progress: 100 },
  ];

  global.SAMPLE_WORKBOOK_DATA = {
    fileName: 'New Progress kapal Desember 2026.xlsx (Data Contoh)',
    source: 'sample',
    loadedAt: new Date().toISOString(),
    company: 'PT. Citra Bahari Shipyard',
    reportDate: 'Tegal, 02 Desember 2026',
    projects: [
      {
        id: 'sample-semar-40',
        sheetName: 'SEMAR EMPAT PULUH',
        type: 'pembangunan',
        headerTitle: 'SCHEDULE PENYELESAIAN PEKERJAAN',
        subtitle: 'PEMBANGUNAN KAPAL SEMAR EMPAT PULUH',
        shipName: 'SEMAR EMPAT PULUH',
        company: 'PT. Citra Bahari Shipyard',
        reportDate: 'Tegal, 1 Desember 2026',
        projectManager: 'Sukyat',
        totalProgress: null,
        notes: [],
        timelineGroups: semarTimeline.timelineGroups,
        timelineCols: semarTimeline.timelineCols,
        milestones: [],
        items: semarItems,
        stats: {
          totalTasks: semarItems.filter((i) => !i.isCategory).length,
          completedTasks: 0,
          inProgressTasks: 0,
          hasPercentages: false,
        },
      },
      {
        id: 'sample-hubmar-05',
        sheetName: 'HUBMAR 05',
        type: 'pembangunan',
        headerTitle: 'TIME SCHEDULE PEKERJAAN',
        subtitle: 'PEMBANGUNAN KAPAL HUBMAR 05',
        shipName: 'HUBMAR 05',
        company: 'PT. Citra Bahari Shipyard',
        reportDate: 'Tegal, 1 Desember 2026',
        projectManager: 'Sukyat',
        totalProgress: null,
        notes: [],
        timelineGroups: hubmarTimeline.timelineGroups,
        timelineCols: hubmarTimeline.timelineCols,
        milestones: [],
        items: hubmarItems,
        stats: {
          totalTasks: hubmarItems.length,
          completedTasks: 0,
          inProgressTasks: 0,
          hasPercentages: false,
        },
      },
      {
        id: 'sample-tb-chatay-38',
        sheetName: 'TB CHATAY 38',
        type: 'docking',
        headerTitle: 'PROGRESS PEKERJAAN',
        subtitle: 'DOCKING KAPAL TB CHATAY 38',
        shipName: 'TB CHATAY 38',
        company: 'PT. Citra Bahari Shipyard',
        reportDate: 'Tegal, 02 Desember 2026',
        projectManager: 'Saefurohman',
        totalProgress: 90,
        notes: [
          'Untuk pemasangan zinc anode masih menunggu pekerjaan sandblasting dan material cat dari owner datang.',
        ],
        timelineGroups: chatayTimeline.timelineGroups,
        timelineCols: chatayTimeline.timelineCols,
        milestones: [
          { colIdx: 0, label: 'DOCKING', dateLabel: 'Nov-26 10', kind: 'docking' },
          { colIdx: 7, label: 'START PEKERJAAN', dateLabel: 'Nov-26 17', kind: 'start' },
          { colIdx: 24, label: 'FINISH PEKERJAAN', dateLabel: 'Des 4', kind: 'finish' },
          { colIdx: 26, label: 'UNDOCKING', dateLabel: 'Des 6', kind: 'undocking' },
        ],
        items: chatayItems,
        stats: {
          totalTasks: chatayItems.length,
          completedTasks: chatayItems.filter((i) => i.progress >= 100).length,
          inProgressTasks: chatayItems.filter((i) => i.progress > 0 && i.progress < 100).length,
          hasPercentages: true,
        },
      },
      {
        id: 'sample-tk-csf-3008',
        sheetName: 'TK CSF 3008',
        type: 'docking',
        headerTitle: 'PROGRESS PEKERJAAN',
        subtitle: 'DOCKING KAPAL TK CSF 3008',
        shipName: 'TK CSF 3008',
        company: 'PT. Citra Bahari Shipyard',
        reportDate: 'Tegal, 02 Desember 2026',
        projectManager: 'Jumanto',
        totalProgress: 80,
        notes: [],
        timelineGroups: csfTimeline.timelineGroups,
        timelineCols: csfTimeline.timelineCols,
        milestones: [
          { colIdx: 0, label: 'DOCKING', dateLabel: 'Okt 21', kind: 'docking' },
          { colIdx: 5, label: 'START PEKERJAAN', dateLabel: 'Okt 26', kind: 'start' },
          { colIdx: 53, label: 'UNDOCKING', dateLabel: 'Des 14', kind: 'undocking' },
        ],
        items: csfItems,
        stats: {
          totalTasks: csfItems.length,
          completedTasks: csfItems.filter((i) => i.progress >= 100).length,
          inProgressTasks: csfItems.filter((i) => i.progress > 0 && i.progress < 100).length,
          hasPercentages: true,
        },
      },
    ],
  };
})(window);
