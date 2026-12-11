/**
 * ShipDeck — Interactive Ship Progress Presentation Controller
 */
(function () {
  'use strict';

  const state = {
    data: null,
    slides: [],
    currentSlide: 0,
    totalSlides: 0,
    navHidden: false,
    zoom: 1,
    panX: 0,
    panY: 0,
    annotations: {},
    annoOpen: false,
    annoTool: 'select',
    annoColor: '#ef4444',
    annoSize: 4.5,
    annoLayerHidden: false,
    lastLink: localStorage.getItem('shipdeck_last_link') || '',
    serverOnline: false,
    activeMediaTab: 'photo',
    pendingPhotos: [],
    pendingPdfFile: null,
  };

  // DOM References
  const stage = document.getElementById('stage');
  const slidesContainer = document.getElementById('slidesContainer');
  const zoomPill = document.getElementById('zoomPill');
  const btnZoomIn = document.getElementById('btnZoomIn');
  const btnZoomOut = document.getElementById('btnZoomOut');
  const btnZoomReset = document.getElementById('btnZoomReset');
  const btnToggleAnnotate = document.getElementById('btnToggleAnnotate');
  const annoSidebar = document.getElementById('annoSidebar');
  const btnCloseAnno = document.getElementById('btnCloseAnno');
  const btnAnnoUndo = document.getElementById('btnAnnoUndo');
  const btnAnnoToggleLayer = document.getElementById('btnAnnoToggleLayer');
  const btnAnnoClear = document.getElementById('btnAnnoClear');
  const annoToolBtns = document.querySelectorAll('[data-anno-tool]');
  const annoColorBtns = document.querySelectorAll('[data-anno-color]');
  const annoSizeBtns = document.querySelectorAll('[data-anno-size]');
  const slideNav = document.getElementById('slideNav');
  const slidePills = document.getElementById('slidePills');
  const slideCounter = document.getElementById('slideCounter');
  const activeFileBadge = document.getElementById('activeFileBadge');
  const btnPrev = document.getElementById('btnPrev');
  const btnNext = document.getElementById('btnNext');
  const btnHideNav = document.getElementById('btnHideNav');
  const btnShowNav = document.getElementById('btnShowNav');
  const btnExitFs = document.getElementById('btnExitFs');
  const btnPresent = document.getElementById('btnPresent');
  const btnExportPdf = document.getElementById('btnExportPdf');
  const btnExportPptx = document.getElementById('btnExportPptx');
  const exportPptxLabel = document.getElementById('exportPptxLabel');
  const btnTheme = document.getElementById('btnTheme');
  const iconSun = document.getElementById('iconSun');
  const iconMoon = document.getElementById('iconMoon');
  const themeLabel = document.getElementById('themeLabel');
  const btnOpenImport = document.getElementById('btnOpenImport');
  const btnOpenMedia = document.getElementById('btnOpenMedia');
  const btnNewProject = document.getElementById('btnNewProject');
  const btnRefreshLink = document.getElementById('btnRefreshLink');
  const importModal = document.getElementById('importModal');
  const btnCloseModal = document.getElementById('btnCloseModal');
  const btnCancelModal = document.getElementById('btnCancelModal');
  const btnLoadSample = document.getElementById('btnLoadSample');
  const linkInput = document.getElementById('linkInput');
  const btnImportLink = document.getElementById('btnImportLink');
  const serverStatusPill = document.getElementById('serverStatusPill');
  const dropzone = document.getElementById('dropzone');
  const fileInput = document.getElementById('fileInput');
  const importStatus = document.getElementById('importStatus');
  const tooltip = document.getElementById('ganttTooltip');

  // Media Modal & Lightbox DOM References
  const mediaModal = document.getElementById('mediaModal');
  const btnCloseMediaModal = document.getElementById('btnCloseMediaModal');
  const btnCancelMediaModal = document.getElementById('btnCancelMediaModal');
  const btnAddMediaSlides = document.getElementById('btnAddMediaSlides');
  const mediaTabs = document.querySelectorAll('[data-media-tab]');
  const panePhoto = document.getElementById('panePhoto');
  const panePdf = document.getElementById('panePdf');
  const photoSlideTitle = document.getElementById('photoSlideTitle');
  const photoSlideSub = document.getElementById('photoSlideSub');
  const photoLayout = document.getElementById('photoLayout');
  const photoDropzone = document.getElementById('photoDropzone');
  const photoFileInput = document.getElementById('photoFileInput');
  const photoPreviewList = document.getElementById('photoPreviewList');
  const pdfSlideTitle = document.getElementById('pdfSlideTitle');
  const pdfSlideSub = document.getElementById('pdfSlideSub');
  const pdfPageRange = document.getElementById('pdfPageRange');
  const pdfDropzone = document.getElementById('pdfDropzone');
  const pdfFileInput = document.getElementById('pdfFileInput');
  const pdfDropzoneTitle = document.getElementById('pdfDropzoneTitle');
  const pdfDropzoneSub = document.getElementById('pdfDropzoneSub');
  const mediaStatus = document.getElementById('mediaStatus');
  const photoLightbox = document.getElementById('photoLightbox');
  const btnCloseLightbox = document.getElementById('btnCloseLightbox');
  const lightboxImg = document.getElementById('lightboxImg');
  const lightboxCaption = document.getElementById('lightboxCaption');
  const taskPopupModal = document.getElementById('taskPopupModal');
  const btnCloseTaskPopup = document.getElementById('btnCloseTaskPopup');
  const btnOkTaskPopup = document.getElementById('btnOkTaskPopup');
  const taskPopupShip = document.getElementById('taskPopupShip');
  const taskPopupNo = document.getElementById('taskPopupNo');
  const taskPopupTitle = document.getElementById('taskPopupTitle');
  const taskPopupPeriod = document.getElementById('taskPopupPeriod');
  const taskPopupStatus = document.getElementById('taskPopupStatus');
  const taskPopupProgressWrap = document.getElementById('taskPopupProgressWrap');
  const taskPopupProgressFill = document.getElementById('taskPopupProgressFill');

  // Utilities
  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function formatColPoint(colObj) {
    if (!colObj) return '';
    if (colObj.groupLabel && colObj.groupLabel !== colObj.label) {
      return `${colObj.groupLabel} (${colObj.label})`;
    }
    return colObj.label || colObj.groupLabel || '';
  }

  function formatDateSpan(project) {
    const cols = project.timelineCols;
    if (!cols || cols.length === 0) return '-';
    const first = cols[0];
    const last = cols[cols.length - 1];
    const startStr =
      first.groupLabel && first.groupLabel !== first.label
        ? `${first.groupLabel} ${first.label}`
        : first.label || first.groupLabel;
    const endStr =
      last.groupLabel && last.groupLabel !== last.label
        ? `${last.groupLabel} ${last.label}`
        : last.label || last.groupLabel;
    return `${startStr} – ${endStr}`;
  }

  function formatSegmentLabel(project, seg) {
    const cols = project.timelineCols;
    const s = cols[seg.startIdx];
    const e = cols[seg.endIdx];
    if (!s || !e) return '';
    const sLabel = formatColPoint(s);
    const eLabel = formatColPoint(e);
    const dur = seg.endIdx - seg.startIdx + 1;
    if (seg.startIdx === seg.endIdx) return `${sLabel} (1 hari)`;
    return `${sLabel} → ${eLabel} (${dur} hari)`;
  }

  function pctTier(val) {
    if (val === null || val === undefined) return 'mid';
    if (val >= 100) return 'high';
    if (val >= 75) return 'mid';
    return 'low';
  }

  // Theme Management
  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem('shipdeck_theme', theme);
    const isDark = theme === 'dark';
    iconSun.style.display = isDark ? 'block' : 'none';
    iconMoon.style.display = isDark ? 'none' : 'block';
    themeLabel.textContent = isDark ? 'Mode Terang' : 'Mode Gelap';
  }

  function initTheme() {
    const saved = localStorage.getItem('shipdeck_theme') || 'light';
    applyTheme(saved);
  }

  // Fetch helper with timeout so requests never hang indefinitely
  async function fetchWithTimeout(url, timeoutMs = 8000, options = {}) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    try {
      return await fetch(url, { ...options, signal: controller.signal });
    } finally {
      clearTimeout(timer);
    }
  }

  // Server Health Check (also auto-detects localhost:8765 even when opened via file://index.html)
  async function checkServerHealth() {
    const baseCandidates =
      window.location.protocol === 'file:'
        ? ['http://localhost:8765']
        : ['', 'http://localhost:8765'];

    for (const base of baseCandidates) {
      try {
        const resp = await fetchWithTimeout(`${base}/api/health`, 1500, { cache: 'no-store' });
        if (resp.ok) {
          state.serverOnline = true;
          state.serverBaseUrl = base;
          serverStatusPill.textContent = '● Server Lokal Aktif';
          serverStatusPill.className = 'server-pill online';
          return true;
        }
      } catch (_) {}
    }

    state.serverOnline = false;
    state.serverBaseUrl = '';
    serverStatusPill.textContent = 'Jalankan .bat untuk Import Link';
    serverStatusPill.className = 'server-pill offline';
    return false;
  }

  // Render Slide 1: Cover & Executive Summary
  function renderOverviewSlide(data) {
    const projects = data.projects || [];
    const dockingProjects = projects.filter((p) => p.type === 'docking');
    const buildProjects = projects.filter((p) => p.type !== 'docking');
    const totalTasks = projects.reduce((s, p) => s + (p.stats?.totalTasks || 0), 0);

    const ratedDocking = dockingProjects.filter((p) => p.totalProgress !== null && p.totalProgress !== undefined);
    const avgDocking =
      ratedDocking.length > 0
        ? Math.round(ratedDocking.reduce((s, p) => s + p.totalProgress, 0) / ratedDocking.length)
        : null;

    const shipCardsHtml = projects
      .map((p, idx) => {
        const isDocking = p.type === 'docking';
        const hasPct = p.totalProgress !== null && p.totalProgress !== undefined;
        const pct = hasPct ? p.totalProgress : null;
        const milestoneChips = (p.milestones || [])
          .filter((m) => m.kind === 'docking' || m.kind === 'undocking')
          .map((m) => `<span class="meta-chip milestone">${esc(m.label)}: ${esc(m.dateLabel)}</span>`)
          .join('');
        const noteChip =
          p.notes && p.notes.length > 0
            ? `<span class="meta-chip note">⚠ Ada Catatan</span>`
            : '';
        const slidePos = state.slides.findIndex((s) => s.kind === 'ship' && s.id === p.id);
        const jumpIdx = slidePos !== -1 ? slidePos + 1 : idx + 1;

        return `
          <div class="ship-card" data-jump-slide="${jumpIdx}" title="Klik untuk membuka slide ${esc(p.shipName)}">
            <button class="ship-card-delete no-print" data-delete-ship-id="${esc(p.id)}" title="Hapus data kapal ${esc(p.shipName)}">&times;</button>
            <div class="ship-card-top">
              <div>
                <span class="badge ${isDocking ? 'badge-docking' : 'badge-pembangunan'}">
                  ${isDocking ? 'Docking Kapal' : 'Pembangunan Kapal'}
                </span>
                <h3 class="ship-card-name">${esc(p.shipName)}</h3>
                <div class="ship-card-pm">
                  ${p.projectManager ? `Kepala Proyek: <strong>${esc(p.projectManager)}</strong>` : esc(p.subtitle)}
                </div>
              </div>
              <div class="ship-card-pct">
                ${
                  hasPct
                    ? `<div class="pct-big ${pct >= 100 ? 'done' : ''}">${pct}%</div>
                       <div class="pct-caption">Total Progress</div>`
                    : `<div class="pct-big">${p.stats.totalTasks}</div>
                       <div class="pct-caption">Item Pekerjaan</div>`
                }
              </div>
            </div>
            <div>
              ${
                hasPct
                  ? `<div class="progress-track"><div class="progress-fill" style="width:${Math.min(100, pct)}%"></div></div>`
                  : `<div class="progress-track"><div class="progress-fill pembangunan" style="width:100%;opacity:0.45"></div></div>`
              }
            </div>
            <div class="ship-card-meta">
              <span class="meta-chip">📋 ${p.stats.totalTasks} Pekerjaan</span>
              ${
                p.stats.hasPercentages
                  ? `<span class="meta-chip">✓ ${p.stats.completedTasks} Selesai (100%)</span>`
                  : `<span class="meta-chip">📅 ${esc(formatDateSpan(p))}</span>`
              }
              ${milestoneChips}
              ${noteChip}
            </div>
          </div>
        `;
      })
      .join('');

    return `
      <section class="slide" data-slide-index="0">
        <div class="cover-banner">
          <div>
            <div class="cover-eyebrow">Laporan Presentasi Proyek</div>
            <h1 class="cover-title">${esc(data.company || 'PT. Citra Bahari Shipyard')}</h1>
            <p class="cover-subtitle">Ringkasan Jadwal Pembangunan &amp; Progress Docking Kapal</p>
          </div>
          <div class="cover-meta-right">
            <div class="cover-date-pill">${esc(data.reportDate || 'Laporan Terbaru')}</div>
            <div class="cover-source">${esc(data.fileName)}</div>
          </div>
        </div>

        <div class="kpi-grid">
          <div class="kpi-card">
            <span class="kpi-label">Total Proyek Kapal</span>
            <span class="kpi-value">${projects.length}</span>
            <span class="kpi-sub">${buildProjects.length} Pembangunan · ${dockingProjects.length} Docking</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-label">Rata-rata Progress Docking</span>
            <span class="kpi-value accent">${avgDocking !== null ? avgDocking + '%' : '-'}</span>
            <span class="kpi-sub">Dari ${ratedDocking.length} kapal docking aktif</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-label">Total Item Pekerjaan</span>
            <span class="kpi-value">${totalTasks}</span>
            <span class="kpi-sub">Tersebar di ${projects.length} sheet jadwal</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-label">Status Laporan</span>
            <span class="kpi-value emerald">Siap Presentasi</span>
            <span class="kpi-sub">Klik kartu kapal untuk detail Gantt</span>
          </div>
        </div>

        ${
          projects.length === 0
            ? `<div class="empty-project-box">
                <div class="empty-project-icon" aria-hidden="true">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="12" y1="18" x2="12" y2="12"/><line x1="9" y1="15" x2="15" y2="15"/></svg>
                </div>
                <h2 class="empty-project-title">Proyek Presentasi Baru</h2>
                <p class="empty-project-desc">Belum ada data kapal. Mulai dengan menempelkan Link Google Drive/Sheets, mengupload file Excel (.xlsx), atau menambahkan slide Foto &amp; PDF.</p>
                <div class="empty-project-actions no-print">
                  <button class="btn btn-primary" data-empty-action="import">Import Link / Excel</button>
                  <button class="btn btn-ghost" data-empty-action="media">+ Tambah Foto / PDF</button>
                  <button class="btn btn-ghost" data-empty-action="sample">Muat Data Contoh</button>
                </div>
              </div>`
            : `<div class="section-heading">Daftar Proyek Kapal (Klik Kartu untuk Membuka Detail)</div>
              <div class="portfolio-grid">
                ${shipCardsHtml}
              </div>`
        }
      </section>
    `;
  }

  // Render Detail Slide for a Ship
  function renderShipSlide(project, slideIndex, deckIdx) {
    const isDocking = project.type === 'docking';
    const showPct = project.stats.hasPercentages;
    const cols = project.timelineCols;
    const totalCols = cols.length;

    // Map milestone by column index
    const msByCol = {};
    (project.milestones || []).forEach((m) => {
      msByCol[m.colIdx] = m;
    });

    // Determine density class so everything fits cleanly on one presentation slide
    const rowCount = project.items.length;
    let densityClass = '';
    if (rowCount >= 24) densityClass = 'ultra-compact';
    else if (rowCount >= 14) densityClass = 'compact';
    if (totalCols >= 30) densityClass += ' wide-timeline';

    // Header Row 1: Group headers (Months / Periods)
    const hasGroups = project.timelineGroups.some((g) => g.label);
    const groupHeaderCells = project.timelineGroups
      .map((g) => `<th class="th-group" colspan="${g.span}">${esc(g.label || 'Jadwal')}</th>`)
      .join('');

    // Header Row 2: Day/Week numbers
    const dayHeaderCells = cols
      .map((c, idx) => {
        const ms = msByCol[idx];
        const msClass = ms ? ` ms-col-${ms.kind}` : '';
        const titleAttr = ms ? ` title="${esc(ms.label)} (${esc(ms.dateLabel)})"` : '';
        return `<th class="th-day${msClass}"${titleAttr}>${esc(c.label)}</th>`;
      })
      .join('');

    // Reusable grid background columns for each task row
    const gridBgCells = cols
      .map((_, idx) => {
        const ms = msByCol[idx];
        const msClass = ms ? ` ms-${ms.kind}` : '';
        return `<div class="tg-cell${msClass}"></div>`;
      })
      .join('');

    // Build rows
    const bodyRowsHtml = project.items
      .map((item) => {
        if (item.isCategory) {
          const spanAll = totalCols + (showPct ? 3 : 2);
          return `
            <tr class="gantt-cat-row">
              <td colspan="${spanAll}">${esc(item.no)} ${esc(item.name)}</td>
            </tr>
          `;
        }

        const allSegLabels = (item.segments || []).map((s) => formatSegmentLabel(project, s)).filter(Boolean);
        const combinedPeriod = allSegLabels.length > 0 ? allSegLabels.join('  |  ') : 'Belum dijadwalkan';
        const pctStrRow = item.progress !== null && item.progress !== undefined ? `${item.progress}%` : 'Terjadwal';
        const pctNumAttr = item.progress !== null && item.progress !== undefined ? String(item.progress) : '';

        const barsHtml = (item.segments || [])
          .map((seg) => {
            const leftPct = (seg.startIdx / totalCols) * 100;
            const widthPct = ((seg.endIdx - seg.startIdx + 1) / totalCols) * 100;
            let barClass = isDocking ? 'gantt-bar' : 'gantt-bar pembangunan';
            if (item.progress !== null && item.progress >= 100) barClass += ' done';
            const segLabel = formatSegmentLabel(project, seg);
            return `<div class="${barClass}"
              style="left:calc(${leftPct.toFixed(4)}% + 1px);width:calc(${widthPct.toFixed(4)}% - 2px);"
              data-tt-ship="${esc(project.shipName)}"
              data-tt-no="${esc(item.no)}"
              data-tt-task="${esc(item.name)}"
              data-tt-period="${esc(segLabel)}"
              data-tt-pct="${esc(pctStrRow)}"
              data-tt-pct-num="${pctNumAttr}"></div>`;
          })
          .join('');

        let pctCellHtml = '';
        if (showPct) {
          if (item.progress !== null && item.progress !== undefined) {
            const tier = pctTier(item.progress);
            pctCellHtml = `
              <td class="cell-pct">
                <div class="pct-cell-inner">
                  <div class="mini-bar"><div class="mini-bar-fill ${tier}" style="width:${Math.min(100, item.progress)}%"></div></div>
                  <span class="pct-num ${tier}">${item.progress}%</span>
                </div>
              </td>
            `;
          } else {
            pctCellHtml = `<td class="cell-pct"><span class="pct-num" style="color:var(--text-muted)">—</span></td>`;
          }
        }

        return `
          <tr class="gantt-row">
            <td class="cell-no">${esc(item.no)}</td>
            <td class="cell-task" title="Klik untuk memperbesar detail: ${esc(item.name)}"
              data-tt-ship="${esc(project.shipName)}"
              data-tt-no="${esc(item.no)}"
              data-tt-task="${esc(item.name)}"
              data-tt-period="${esc(combinedPeriod)}"
              data-tt-pct="${esc(pctStrRow)}"
              data-tt-pct-num="${pctNumAttr}">${esc(item.name)}</td>
            <td class="cell-timeline-span" colspan="${totalCols}">
              <div class="timeline-grid-bg" style="grid-template-columns:repeat(${totalCols}, 1fr);">
                ${gridBgCells}
              </div>
              ${barsHtml}
            </td>
            ${pctCellHtml}
          </tr>
        `;
      })
      .join('');

    // Milestone Ribbon
    const milestoneRibbonHtml =
      project.milestones && project.milestones.length > 0
        ? `<div class="milestone-ribbon">
            ${project.milestones
              .map(
                (m) => `
                <span class="ms-pill ${esc(m.kind)}">
                  <span class="ms-dot"></span>
                  <span>${esc(m.label)}</span>
                  <span style="opacity:0.8">· ${esc(m.dateLabel)}</span>
                </span>
              `
              )
              .join('')}
           </div>`
        : '';

    // KPI boxes in slide header
    const kpiHtml =
      project.totalProgress !== null && project.totalProgress !== undefined
        ? `
          <div class="detail-kpi-box">
            <div class="dk-label">Selesai 100%</div>
            <div class="dk-val">${project.stats.completedTasks}/${project.stats.totalTasks}</div>
          </div>
          <div class="detail-kpi-box highlight">
            <div class="dk-label">Total Progress</div>
            <div class="dk-val">${project.totalProgress}%</div>
          </div>
        `
        : `
          <div class="detail-kpi-box">
            <div class="dk-label">Rentang Jadwal</div>
            <div class="dk-val" style="font-size:14px;padding-top:3px;">${esc(formatDateSpan(project))}</div>
          </div>
          <div class="detail-kpi-box highlight">
            <div class="dk-label">Total Item</div>
            <div class="dk-val">${project.stats.totalTasks}</div>
          </div>
        `;

    // Footer Note
    const noteHtml =
      project.notes && project.notes.length > 0
        ? `<div class="note-callout"><strong>Catatan:</strong> <span>${esc(project.notes.join(' | '))}</span></div>`
        : '';

    return `
      <section class="slide" data-slide-index="${slideIndex}">
        <div class="detail-header">
          <div class="detail-title-group">
            <div class="detail-badges">
              <span class="badge ${isDocking ? 'badge-docking' : 'badge-pembangunan'}">
                ${isDocking ? 'Progress Docking' : 'Schedule Pembangunan'}
              </span>
              ${project.reportDate ? `<span class="meta-chip">${esc(project.reportDate)}</span>` : ''}
            </div>
            <h2 class="detail-ship-name">${esc(project.shipName)}</h2>
            <div class="detail-subtitle">${esc(project.headerTitle)} — ${esc(project.subtitle)}</div>
          </div>
          <div class="detail-kpi-strip">
            ${kpiHtml}
            <button class="btn btn-danger-ghost ship-delete-btn no-print" data-delete-slide="${deckIdx}" title="Hapus slide kapal ini dari presentasi">Hapus</button>
          </div>
        </div>

        ${milestoneRibbonHtml}

        <div class="gantt-wrapper">
          <table class="gantt-table ${densityClass}">
            <thead>
              <tr>
                <th class="th-fixed center col-no" ${hasGroups ? 'rowspan="2"' : ''}>No</th>
                <th class="th-fixed col-task" ${hasGroups ? 'rowspan="2"' : ''}>Uraian Pekerjaan</th>
                ${hasGroups ? groupHeaderCells : dayHeaderCells}
                ${showPct ? `<th class="th-fixed center col-pct" ${hasGroups ? 'rowspan="2"' : ''}>Progress</th>` : ''}
              </tr>
              ${hasGroups ? `<tr>${dayHeaderCells}</tr>` : ''}
            </thead>
            <tbody>
              ${bodyRowsHtml}
            </tbody>
          </table>
        </div>

        <div class="slide-footer">
          ${noteHtml}
          <div class="footer-signoff">
            <span>${esc(project.company)}</span>
            ${project.projectManager ? `<span>Kepala Proyek: <span class="pm-tag">${esc(project.projectManager)}</span></span>` : ''}
          </div>
        </div>
      </section>
    `;
  }

  // Render Custom Photo / PDF Slide
  function renderCustomSlide(slideObj, slideIndex, deckIdx) {
    const isPdf = slideObj.kind === 'pdf';
    const company = state.data?.company || 'PT. Citra Bahari Shipyard';
    const reportDate = state.data?.reportDate || '';
    const controlsHtml = `
      <div class="custom-slide-controls no-print">
        <button class="btn btn-ghost btn-xs" data-move-slide="${deckIdx}" data-dir="-1" ${deckIdx === 0 ? 'disabled' : ''} title="Geser slide ke kiri">← Geser</button>
        <button class="btn btn-ghost btn-xs" data-move-slide="${deckIdx}" data-dir="1" ${deckIdx === state.slides.length - 1 ? 'disabled' : ''} title="Geser slide ke kanan">Geser →</button>
        <button class="btn btn-danger-ghost btn-xs" data-delete-slide="${deckIdx}" title="Hapus slide ini">Hapus</button>
      </div>
    `;

    let bodyHtml = '';
    if (isPdf) {
      bodyHtml = `
        <div class="pdf-slide-stage">
          <img class="pdf-page-img" src="${slideObj.imageDataUrl}" alt="${esc(slideObj.title)}" data-lightbox-src="${slideObj.imageDataUrl}" data-lightbox-caption="${esc(slideObj.title)}${slideObj.subtitle ? ' — ' + esc(slideObj.subtitle) : ''}" />
        </div>
      `;
    } else {
      const photos = slideObj.photos || [];
      const countClass = `count-${Math.min(4, Math.max(1, photos.length))}`;
      bodyHtml = `
        <div class="photo-gallery ${countClass}">
          ${photos
            .map(
              (ph) => `
              <figure class="photo-card" style="margin:0;" data-lightbox-src="${ph.dataUrl}" data-lightbox-caption="${esc(ph.caption || slideObj.title)}">
                <div class="photo-card-img-wrap">
                  <img class="photo-card-img" src="${ph.dataUrl}" alt="${esc(ph.caption || 'Foto Dokumentasi')}" />
                </div>
                ${ph.caption ? `<figcaption class="photo-card-caption">${esc(ph.caption)}</figcaption>` : ''}
              </figure>
            `
            )
            .join('')}
        </div>
      `;
    }

    return `
      <section class="slide" data-slide-index="${slideIndex}">
        <div class="detail-header">
          <div class="detail-title-group">
            <div class="detail-badges">
              <span class="badge ${isPdf ? 'badge-pdf' : 'badge-photo'}">
                ${isPdf ? 'Dokumen PDF' : 'Foto Dokumentasi'}
              </span>
              ${slideObj.pageBadge ? `<span class="meta-chip">${esc(slideObj.pageBadge)}</span>` : ''}
              ${reportDate ? `<span class="meta-chip">${esc(reportDate)}</span>` : ''}
            </div>
            <h2 class="detail-ship-name">${esc(slideObj.title)}</h2>
            ${slideObj.subtitle ? `<div class="detail-subtitle">${esc(slideObj.subtitle)}</div>` : ''}
          </div>
          ${controlsHtml}
        </div>

        ${bodyHtml}

        <div class="slide-footer">
          <div class="footer-signoff">
            <span>${esc(company)}</span>
            <span>Klik gambar untuk memperbesar (Zoom)</span>
          </div>
        </div>
      </section>
    `;
  }

  // Rebuild unified slide list when new Excel data is loaded (keeping custom Foto/PDF slides)
  function syncSlidesFromData(data) {
    const existingCustom = state.slides.filter((s) => s.kind !== 'ship');
    const shipSlides = (data.projects || []).map((p) => ({
      id: p.id,
      kind: 'ship',
      project: p,
    }));
    state.slides = [...shipSlides, ...existingCustom];
  }

  // Render All Slides & Navigation Pills
  function renderDeck(data, targetSlideIndex = 0, preserveOrder = false) {
    state.data = data;
    if (!preserveOrder) {
      syncSlidesFromData(data);
    }

    const projects = data.projects || [];
    const customCount = state.slides.filter((s) => s.kind !== 'ship').length;
    state.totalSlides = 1 + state.slides.length;

    const extraLabel = customCount > 0 ? ` + ${customCount} Media` : '';
    activeFileBadge.textContent = `${data.fileName} (${projects.length} Kapal${extraLabel})`;

    let html = renderOverviewSlide(data);
    state.slides.forEach((item, deckIdx) => {
      const slideNumber = deckIdx + 1;
      if (item.kind === 'ship') {
        html += renderShipSlide(item.project, slideNumber, deckIdx);
      } else {
        html += renderCustomSlide(item, slideNumber, deckIdx);
      }
    });
    slidesContainer.innerHTML = html;

    // Mount separate annotation overlay layer inside every slide
    mountAnnotationLayers();

    // Render navigation pills (Ringkasan pinned first; all other slides draggable!)
    const pills = [
      `<button class="slide-pill active" data-goto="0">Ringkasan</button>`,
      ...state.slides.map((item, deckIdx) => {
        const slideNum = deckIdx + 1;
        if (item.kind === 'ship') {
          return `<button class="slide-pill" draggable="true" data-deck-idx="${deckIdx}" data-goto="${slideNum}" title="Tahan klik kiri & geser kanan/kiri untuk memindah urutan">${esc(item.project.shipName)}</button>`;
        }
        const icon = item.kind === 'pdf' ? '📄' : '📷';
        const shortTitle = item.title.length > 22 ? item.title.slice(0, 20) + '…' : item.title;
        return `<button class="slide-pill" draggable="true" data-deck-idx="${deckIdx}" data-goto="${slideNum}" title="Tahan klik kiri & geser kanan/kiri untuk memindah urutan">${icon} ${esc(shortTitle)}</button>`;
      }),
    ];
    slidePills.innerHTML = pills.join('');

    // Wire click events for ship cards & pills
    slidesContainer.querySelectorAll('[data-jump-slide]').forEach((card) => {
      card.addEventListener('click', () => {
        goToSlide(parseInt(card.getAttribute('data-jump-slide'), 10));
      });
    });

    slidePills.querySelectorAll('[data-goto]').forEach((pill) => {
      pill.addEventListener('click', () => {
        goToSlide(parseInt(pill.getAttribute('data-goto'), 10));
      });
    });

    // Wire Drag-and-Drop Reorder on slide pills (left-click hold & drag left/right)
    bindPillDragReorder();

    // Wire empty-project quick actions
    slidesContainer.querySelectorAll('[data-empty-action]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const act = btn.getAttribute('data-empty-action');
        if (act === 'import') openModal();
        else if (act === 'media') openMediaModal();
        else if (act === 'sample') {
          btnRefreshLink.style.display = 'none';
          renderDeck(cloneWorkbook(window.SAMPLE_WORKBOOK_DATA));
        }
      });
    });

    // Wire ship-card quick delete button (on Ringkasan slide)
    slidesContainer.querySelectorAll('[data-delete-ship-id]').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const shipId = btn.getAttribute('data-delete-ship-id');
        const deckIdx = state.slides.findIndex((s) => s.kind === 'ship' && s.id === shipId);
        if (deckIdx !== -1) deleteSlideAt(deckIdx);
      });
    });

    // Wire slide delete / reorder / lightbox
    slidesContainer.querySelectorAll('[data-delete-slide]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const deckIdx = parseInt(btn.getAttribute('data-delete-slide'), 10);
        deleteSlideAt(deckIdx);
      });
    });

    slidesContainer.querySelectorAll('[data-move-slide]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const deckIdx = parseInt(btn.getAttribute('data-move-slide'), 10);
        const dir = parseInt(btn.getAttribute('data-dir'), 10);
        const target = deckIdx + dir;
        if (target < 0 || target >= state.slides.length) return;
        const temp = state.slides[deckIdx];
        state.slides[deckIdx] = state.slides[target];
        state.slides[target] = temp;
        renderDeck(state.data, target + 1, true);
      });
    });

    slidesContainer.querySelectorAll('[data-lightbox-src]').forEach((el) => {
      el.addEventListener('click', () => {
        openLightbox(el.getAttribute('data-lightbox-src'), el.getAttribute('data-lightbox-caption'));
      });
    });

    bindTooltips();
    goToSlide(targetSlideIndex);
  }

  // Drag-and-Drop Reordering for Ship & Media Slide Pills
  function bindPillDragReorder() {
    let draggedDeckIdx = null;
    const draggables = slidePills.querySelectorAll('.slide-pill[draggable="true"]');

    function clearIndicators() {
      draggables.forEach((p) => {
        p.classList.remove('drag-over-left', 'drag-over-right');
      });
    }

    draggables.forEach((pill) => {
      pill.addEventListener('dragstart', (e) => {
        draggedDeckIdx = parseInt(pill.getAttribute('data-deck-idx'), 10);
        pill.classList.add('is-dragging');
        e.dataTransfer.effectAllowed = 'move';
        e.dataTransfer.setData('text/plain', String(draggedDeckIdx));
      });

      pill.addEventListener('dragend', () => {
        draggedDeckIdx = null;
        pill.classList.remove('is-dragging');
        clearIndicators();
      });

      pill.addEventListener('dragover', (e) => {
        if (draggedDeckIdx === null) return;
        e.preventDefault();
        e.dataTransfer.dropEffect = 'move';

        // Auto-scroll pill strip near left/right edges
        const stripRect = slidePills.getBoundingClientRect();
        if (e.clientX < stripRect.left + 44) {
          slidePills.scrollLeft -= 14;
        } else if (e.clientX > stripRect.right - 44) {
          slidePills.scrollLeft += 14;
        }

        const targetDeckIdx = parseInt(pill.getAttribute('data-deck-idx'), 10);
        if (targetDeckIdx === draggedDeckIdx) {
          clearIndicators();
          return;
        }
        clearIndicators();
        const rect = pill.getBoundingClientRect();
        const isRightHalf = e.clientX > rect.left + rect.width / 2;
        pill.classList.add(isRightHalf ? 'drag-over-right' : 'drag-over-left');
      });

      pill.addEventListener('dragleave', () => {
        pill.classList.remove('drag-over-left', 'drag-over-right');
      });

      pill.addEventListener('drop', (e) => {
        if (draggedDeckIdx === null) return;
        e.preventDefault();
        const targetDeckIdx = parseInt(pill.getAttribute('data-deck-idx'), 10);
        clearIndicators();
        if (isNaN(targetDeckIdx) || targetDeckIdx === draggedDeckIdx) return;

        const rect = pill.getBoundingClientRect();
        const insertAfter = e.clientX > rect.left + rect.width / 2;

        const [movedItem] = state.slides.splice(draggedDeckIdx, 1);
        let newIdx = targetDeckIdx;
        if (draggedDeckIdx < targetDeckIdx) newIdx--;
        if (insertAfter) newIdx++;
        newIdx = Math.max(0, Math.min(state.slides.length, newIdx));

        state.slides.splice(newIdx, 0, movedItem);
        renderDeck(state.data, newIdx + 1, true);
      });
    });
  }

  // Smooth horizontal scroll on pill strip using mouse wheel
  slidePills.addEventListener(
    'wheel',
    (e) => {
      if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
        e.preventDefault();
        slidePills.scrollLeft += e.deltaY;
      }
    },
    { passive: false }
  );

  // Helper to clone workbook safely so deleting a ship never mutates SAMPLE_WORKBOOK_DATA
  function cloneWorkbook(wb) {
    return {
      ...wb,
      projects: (wb.projects || []).map((p) => ({ ...p })),
    };
  }

  // Delete a single slide (ship, photo, or PDF) with confirmation
  function deleteSlideAt(deckIdx) {
    const item = state.slides[deckIdx];
    if (!item) return;
    const label = item.kind === 'ship' ? `kapal "${item.project.shipName}"` : `slide "${item.title}"`;
    if (!window.confirm(`Hapus ${label} dari presentasi ini?`)) return;

    state.slides.splice(deckIdx, 1);
    if (item.kind === 'ship' && state.data && Array.isArray(state.data.projects)) {
      state.data.projects = state.data.projects.filter((p) => p.id !== item.id);
    }
    const nextIdx = Math.min(state.currentSlide, state.slides.length);
    renderDeck(state.data, nextIdx, true);
  }

  // Reset / Start a Fresh New Project
  function resetNewProject() {
    if (
      state.slides.length > 0 &&
      !window.confirm('Mulai proyek baru? Semua data kapal, foto, dan PDF yang sedang tampil akan dikosongkan.')
    ) {
      return;
    }
    state.slides = [];
    state.annotations = {};
    state.lastLink = '';
    localStorage.removeItem('shipdeck_last_link');
    linkInput.value = '';
    btnRefreshLink.style.display = 'none';

    const emptyData = {
      fileName: 'Proyek Baru (Kosong)',
      source: 'empty',
      loadedAt: new Date().toISOString(),
      company: state.data?.company || 'PT. Citra Bahari Shipyard',
      reportDate: new Date().toLocaleDateString('id-ID', {
        day: 'numeric',
        month: 'long',
        year: 'numeric',
      }),
      projects: [],
    };
    renderDeck(emptyData, 0, true);
  }

  btnNewProject.addEventListener('click', resetNewProject);

  // Hide / Show Floating Navigator Bar
  // showRestoreButton = false => 100% clean screen (used by H / N keyboard shortcuts)
  function setNavHidden(hidden, showRestoreButton = true) {
    state.navHidden = !!hidden;
    slideNav.classList.toggle('is-hidden', state.navHidden);
    btnShowNav.classList.toggle('visible', state.navHidden && showRestoreButton);
    document.body.classList.toggle('nav-hidden', state.navHidden);
  }

  btnHideNav.addEventListener('click', () => {
    btnHideNav.blur();
    setNavHidden(true, true);
  });
  btnShowNav.addEventListener('click', () => {
    btnShowNav.blur();
    setNavHidden(false, false);
  });

  function goToSlide(index) {
    const clamped = Math.max(0, Math.min(state.totalSlides - 1, index));
    state.currentSlide = clamped;

    const slides = slidesContainer.querySelectorAll('.slide');
    slides.forEach((el, i) => el.classList.toggle('active', i === clamped));

    const pills = slidePills.querySelectorAll('.slide-pill');
    pills.forEach((el, i) => {
      const isActive = i === clamped;
      el.classList.toggle('active', isActive);
      if (isActive) {
        el.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });
      }
    });

    slideCounter.textContent = `${clamped + 1} / ${state.totalSlides}`;
    btnPrev.disabled = clamped === 0;
    btnNext.disabled = clamped === state.totalSlides - 1;
    resetZoom(false);
  }

  // Large Task Detail Popup
  function openTaskPopup(el) {
    tooltip.classList.remove('visible');
    const ship = el.getAttribute('data-tt-ship') || '';
    const no = el.getAttribute('data-tt-no') || '';
    const task = el.getAttribute('data-tt-task') || '';
    const period = el.getAttribute('data-tt-period') || '-';
    const pctStr = el.getAttribute('data-tt-pct') || 'Terjadwal';
    const pctNumStr = el.getAttribute('data-tt-pct-num') || '';

    taskPopupShip.textContent = ship;
    taskPopupNo.textContent = no ? `Item #${no}` : 'Detail Pekerjaan';
    taskPopupTitle.textContent = task;
    taskPopupPeriod.textContent = period;
    taskPopupStatus.textContent = pctStr;

    if (pctNumStr !== '') {
      const num = parseInt(pctNumStr, 10);
      taskPopupProgressWrap.style.display = 'block';
      taskPopupProgressFill.style.width = `${Math.min(100, Math.max(0, num))}%`;
      taskPopupStatus.className = `tp-val ${num >= 100 ? 'done' : 'accent'}`;
    } else {
      taskPopupProgressWrap.style.display = 'none';
      taskPopupStatus.className = 'tp-val accent';
    }

    taskPopupModal.classList.add('open');
    taskPopupModal.setAttribute('aria-hidden', 'false');
  }

  function closeTaskPopup() {
    taskPopupModal.classList.remove('open');
    taskPopupModal.setAttribute('aria-hidden', 'true');
  }

  btnCloseTaskPopup.addEventListener('click', closeTaskPopup);
  btnOkTaskPopup.addEventListener('click', closeTaskPopup);
  taskPopupModal.addEventListener('click', (e) => {
    if (e.target === taskPopupModal) closeTaskPopup();
  });

  // Gantt Bar Hover Tooltips & Click-to-Popup
  function bindTooltips() {
    slidesContainer.querySelectorAll('.gantt-bar').forEach((bar) => {
      bar.addEventListener('mouseenter', (e) => {
        const task = bar.getAttribute('data-tt-task');
        const period = bar.getAttribute('data-tt-period');
        const pct = bar.getAttribute('data-tt-pct');
        tooltip.innerHTML = `
          <div class="tt-title">${esc(task)}</div>
          <div class="tt-meta">
            <span>📅 ${esc(period)}</span>
            <span>📊 Status: <strong>${esc(pct)}</strong></span>
            <span style="opacity:0.7;font-size:10.5px;">Klik untuk perbesar popup</span>
          </div>
        `;
        tooltip.classList.add('visible');
        positionTooltip(e);
      });
      bar.addEventListener('mousemove', positionTooltip);
      bar.addEventListener('mouseleave', () => {
        tooltip.classList.remove('visible');
      });
      bar.addEventListener('click', (e) => {
        e.stopPropagation();
        openTaskPopup(bar);
      });
    });

    slidesContainer.querySelectorAll('.cell-task[data-tt-task]').forEach((cell) => {
      cell.addEventListener('click', (e) => {
        e.stopPropagation();
        openTaskPopup(cell);
      });
    });
  }

  function positionTooltip(e) {
    const pad = 14;
    let x = e.clientX + pad;
    let y = e.clientY + pad;
    const rect = tooltip.getBoundingClientRect();
    if (x + rect.width > window.innerWidth - 10) {
      x = e.clientX - rect.width - pad;
    }
    if (y + rect.height > window.innerHeight - 10) {
      y = e.clientY - rect.height - pad;
    }
    tooltip.style.left = `${x}px`;
    tooltip.style.top = `${y}px`;
  }

  // Import Modal & Status Helpers
  function openModal() {
    if (state.lastLink && !linkInput.value) {
      linkInput.value = state.lastLink;
    }
    hideImportStatus();
    importModal.classList.add('open');
    importModal.setAttribute('aria-hidden', 'false');
    checkServerHealth();
    setTimeout(() => linkInput.focus(), 60);
  }

  function closeModal() {
    importModal.classList.remove('open');
    importModal.setAttribute('aria-hidden', 'true');
  }

  function showImportStatus(type, msg) {
    importStatus.style.display = 'block';
    importStatus.className = `import-status ${type}`;
    importStatus.textContent = msg;
  }

  function hideImportStatus() {
    importStatus.style.display = 'none';
    importStatus.textContent = '';
  }

  function buildCandidateDownloadUrls(inputUrl) {
    const trimmed = inputUrl.trim();
    const candidates = [];
    let match;

    if ((match = /docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/.exec(trimmed))) {
      const id = match[1];
      candidates.push(`https://docs.google.com/spreadsheets/d/${id}/export?format=xlsx`);
      candidates.push(`https://drive.google.com/uc?export=download&id=${id}`);
      candidates.push(`https://drive.usercontent.google.com/download?id=${id}&export=download&confirm=t`);
    } else if ((match = /drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/.exec(trimmed))) {
      const id = match[1];
      candidates.push(`https://drive.google.com/uc?export=download&id=${id}`);
      candidates.push(`https://drive.usercontent.google.com/download?id=${id}&export=download&confirm=t`);
      candidates.push(`https://docs.google.com/spreadsheets/d/${id}/export?format=xlsx`);
    } else if ((match = /drive\.google\.com\/(?:open|uc)\?[^#]*id=([a-zA-Z0-9_-]+)/.exec(trimmed))) {
      const id = match[1];
      candidates.push(`https://drive.google.com/uc?export=download&id=${id}`);
      candidates.push(`https://drive.usercontent.google.com/download?id=${id}&export=download&confirm=t`);
      candidates.push(`https://docs.google.com/spreadsheets/d/${id}/export?format=xlsx`);
    } else {
      candidates.push(trimmed);
    }
    return candidates;
  }

  function isValidXlsxBuffer(buf) {
    if (!buf || buf.byteLength < 100) return false;
    const bytes = new Uint8Array(buf, 0, 2);
    return bytes[0] === 0x50 && bytes[1] === 0x4b; // 'P' 'K'
  }

  async function fetchExcelDirectViaProxy(cleanUrl) {
    const candidates = buildCandidateDownloadUrls(cleanUrl).slice(0, 2);
    const proxies = [
      (u) => `https://api.allorigins.win/raw?url=${encodeURIComponent(u)}`,
      (u) => `https://api.codetabs.com/v1/proxy?quest=${encodeURIComponent(u)}`,
    ];

    for (const target of candidates) {
      for (const makeProxyUrl of proxies) {
        try {
          const resp = await fetchWithTimeout(makeProxyUrl(target), 5500);
          if (!resp.ok) continue;
          const buf = await resp.arrayBuffer();
          if (isValidXlsxBuffer(buf)) {
            return { arrayBuffer: buf, fileName: 'Progress Kapal (Link).xlsx' };
          }
        } catch (_) {
          // Try next proxy
        }
      }
    }

    throw new Error(
      'Browser memblokir unduhan langsung dari Google Drive saat dibuka dari file index.html (CORS) dan proxy publik tidak merespons. Untuk Import Link yang cepat & pasti berhasil, klik ganda "Jalankan Aplikasi.bat" di folder aplikasi (atau gunakan Upload File .xlsx di bawah).'
    );
  }

  // Import from Google Drive / Google Sheets Link
  async function importFromLink(url) {
    const cleanUrl = (url || '').trim();
    if (!cleanUrl) {
      showImportStatus('error', 'Silakan tempelkan link Google Drive atau Google Sheets terlebih dahulu.');
      return;
    }

    btnImportLink.disabled = true;
    showImportStatus('loading', 'Menghubungkan & mengunduh file Excel dari link...');

    try {
      if (!state.serverOnline) {
        await checkServerHealth();
      }

      let arrayBuffer;
      let fileName = 'Progress Kapal.xlsx';

      if (state.serverOnline) {
        const endpoint = `${state.serverBaseUrl || ''}/api/fetch-excel?url=${encodeURIComponent(cleanUrl)}`;
        const resp = await fetchWithTimeout(endpoint, 30000);

        if (!resp.ok) {
          let errMsg = `Gagal mengambil file (HTTP ${resp.status}).`;
          try {
            const errJson = await resp.json();
            if (errJson.error) errMsg = errJson.error;
          } catch (_) {}
          throw new Error(errMsg);
        }

        const fileNameHeader = resp.headers.get('X-File-Name');
        if (fileNameHeader) fileName = decodeURIComponent(fileNameHeader);
        arrayBuffer = await resp.arrayBuffer();
      } else {
        const directRes = await fetchExcelDirectViaProxy(cleanUrl);
        arrayBuffer = directRes.arrayBuffer;
        fileName = directRes.fileName;
      }

      const parsed = await window.ShipExcelParser.parseExcelArrayBuffer(arrayBuffer, fileName);
      state.lastLink = cleanUrl;
      localStorage.setItem('shipdeck_last_link', cleanUrl);
      btnRefreshLink.style.display = 'inline-flex';

      renderDeck(parsed);
      showImportStatus('success', `Berhasil memuat ${parsed.projects.length} sheet kapal dari "${fileName}"!`);
      setTimeout(closeModal, 700);
    } catch (err) {
      showImportStatus('error', err.message || 'Terjadi kesalahan saat memuat link.');
    } finally {
      btnImportLink.disabled = false;
    }
  }

  // Import from Local .xlsx File
  async function importFromFile(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      showImportStatus('error', 'Format file harus .xlsx (Excel).');
      return;
    }

    showImportStatus('loading', `Membaca file "${file.name}" dan mengekstrak jadwal...`);
    try {
      const arrayBuffer = await file.arrayBuffer();
      const parsed = await window.ShipExcelParser.parseExcelArrayBuffer(arrayBuffer, file.name);
      btnRefreshLink.style.display = 'none';
      renderDeck(parsed);
      showImportStatus('success', `Berhasil memuat ${parsed.projects.length} sheet kapal dari "${file.name}"!`);
      setTimeout(closeModal, 600);
    } catch (err) {
      showImportStatus('error', err.message || 'Gagal membaca file Excel.');
    }
  }

  // Fullscreen Presentation Mode
  function toggleFullscreen() {
    if (!document.fullscreenElement) {
      document.documentElement.requestFullscreen().catch(() => {
        document.body.classList.toggle('is-fullscreen');
      });
    } else {
      document.exitFullscreen().catch(() => {
        document.body.classList.remove('is-fullscreen');
      });
    }
  }

  document.addEventListener('fullscreenchange', () => {
    document.body.classList.toggle('is-fullscreen', !!document.fullscreenElement);
  });

  // Event Listeners
  btnPrev.addEventListener('click', () => goToSlide(state.currentSlide - 1));
  btnNext.addEventListener('click', () => goToSlide(state.currentSlide + 1));
  btnPresent.addEventListener('click', toggleFullscreen);
  btnExitFs.addEventListener('click', toggleFullscreen);
  btnExportPdf.addEventListener('click', () => window.print());

  btnExportPptx.addEventListener('click', async () => {
    if (!window.ShipPptxExporter) {
      window.alert('Modul Export PowerPoint belum termuat.');
      return;
    }
    btnExportPptx.disabled = true;
    const prevText = exportPptxLabel.textContent;
    exportPptxLabel.textContent = 'Menyusun PPTX...';
    try {
      await window.ShipPptxExporter.exportPresentationToPptx(state);
    } catch (err) {
      window.alert(`Gagal export PowerPoint: ${err.message || err}`);
    } finally {
      btnExportPptx.disabled = false;
      exportPptxLabel.textContent = prevText;
    }
  });

  btnTheme.addEventListener('click', () => {
    const cur = document.documentElement.getAttribute('data-theme');
    applyTheme(cur === 'dark' ? 'light' : 'dark');
  });

  btnOpenImport.addEventListener('click', openModal);
  btnCloseModal.addEventListener('click', closeModal);
  btnCancelModal.addEventListener('click', closeModal);
  importModal.addEventListener('click', (e) => {
    if (e.target === importModal) closeModal();
  });

  btnImportLink.addEventListener('click', () => importFromLink(linkInput.value));
  linkInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') importFromLink(linkInput.value);
  });

  btnRefreshLink.addEventListener('click', () => {
    if (state.lastLink) {
      openModal();
      importFromLink(state.lastLink);
    }
  });

  btnLoadSample.addEventListener('click', () => {
    btnRefreshLink.style.display = 'none';
    renderDeck(cloneWorkbook(window.SAMPLE_WORKBOOK_DATA));
    closeModal();
  });

  // Drag & Drop File Upload
  dropzone.addEventListener('click', () => fileInput.click());
  fileInput.addEventListener('change', (e) => {
    if (e.target.files && e.target.files[0]) {
      importFromFile(e.target.files[0]);
      fileInput.value = '';
    }
  });
  dropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropzone.classList.add('dragover');
  });
  dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
  dropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzone.classList.remove('dragover');
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      importFromFile(e.dataTransfer.files[0]);
    }
  });

  // Lightbox Zoom
  function openLightbox(src, caption) {
    if (!src) return;
    lightboxImg.src = src;
    lightboxCaption.textContent = caption || '';
    photoLightbox.classList.add('open');
    photoLightbox.setAttribute('aria-hidden', 'false');
  }

  function closeLightbox() {
    photoLightbox.classList.remove('open');
    photoLightbox.setAttribute('aria-hidden', 'true');
    lightboxImg.src = '';
  }

  btnCloseLightbox.addEventListener('click', closeLightbox);
  photoLightbox.addEventListener('click', (e) => {
    if (e.target === photoLightbox) closeLightbox();
  });

  // Media Modal (Photo & PDF Slides)
  function showMediaStatus(type, msg) {
    mediaStatus.style.display = 'block';
    mediaStatus.className = `import-status ${type}`;
    mediaStatus.textContent = msg;
  }

  function hideMediaStatus() {
    mediaStatus.style.display = 'none';
    mediaStatus.textContent = '';
  }

  function switchMediaTab(tab) {
    state.activeMediaTab = tab;
    mediaTabs.forEach((t) => t.classList.toggle('active', t.getAttribute('data-media-tab') === tab));
    panePhoto.classList.toggle('active', tab === 'photo');
    panePdf.classList.toggle('active', tab === 'pdf');
    hideMediaStatus();
  }

  function openMediaModal() {
    state.pendingPhotos = [];
    state.pendingPdfFile = null;
    photoSlideTitle.value = '';
    photoSlideSub.value = '';
    photoPreviewList.innerHTML = '';
    photoPreviewList.style.display = 'none';
    pdfSlideTitle.value = '';
    pdfSlideSub.value = '';
    pdfPageRange.value = '';
    pdfDropzoneTitle.innerHTML = 'Klik untuk pilih file <strong>.PDF</strong> atau tarik file ke sini';
    pdfDropzoneSub.textContent = 'Setiap halaman PDF akan otomatis diubah menjadi slide presentasi tajam';
    hideMediaStatus();
    mediaModal.classList.add('open');
    mediaModal.setAttribute('aria-hidden', 'false');
  }

  function closeMediaModal() {
    mediaModal.classList.remove('open');
    mediaModal.setAttribute('aria-hidden', 'true');
  }

  function renderPhotoPreviews() {
    if (state.pendingPhotos.length === 0) {
      photoPreviewList.style.display = 'none';
      photoPreviewList.innerHTML = '';
      return;
    }
    photoPreviewList.style.display = 'grid';
    photoPreviewList.innerHTML = state.pendingPhotos
      .map(
        (ph, idx) => `
        <div class="photo-preview-item">
          <img class="photo-preview-thumb" src="${ph.dataUrl}" alt="" />
          <div class="photo-preview-meta">
            <div class="photo-preview-name" title="${esc(ph.fileName)}">${esc(ph.fileName)}</div>
            <input type="text" class="photo-caption-input" data-photo-cap="${idx}" value="${esc(ph.caption)}" placeholder="Keterangan foto..." />
          </div>
          <button class="photo-remove-btn" data-photo-rem="${idx}" title="Hapus foto">&times;</button>
        </div>
      `
      )
      .join('');

    photoPreviewList.querySelectorAll('[data-photo-cap]').forEach((inp) => {
      inp.addEventListener('input', () => {
        const idx = parseInt(inp.getAttribute('data-photo-cap'), 10);
        if (state.pendingPhotos[idx]) state.pendingPhotos[idx].caption = inp.value;
      });
    });

    photoPreviewList.querySelectorAll('[data-photo-rem]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = parseInt(btn.getAttribute('data-photo-rem'), 10);
        state.pendingPhotos.splice(idx, 1);
        renderPhotoPreviews();
      });
    });
  }

  function readFileAsDataUrl(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(new Error(`Gagal membaca file ${file.name}`));
      reader.readAsDataURL(file);
    });
  }

  async function handlePhotoFiles(fileList) {
    const files = Array.from(fileList || []).filter((f) => f.type.startsWith('image/'));
    if (files.length === 0) {
      showMediaStatus('error', 'Pilih file gambar berformat JPG, PNG, atau WEBP.');
      return;
    }
    hideMediaStatus();
    for (const f of files) {
      const dataUrl = await readFileAsDataUrl(f);
      const defaultCaption = f.name.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ');
      state.pendingPhotos.push({
        fileName: f.name,
        caption: defaultCaption,
        dataUrl,
      });
    }
    renderPhotoPreviews();
  }

  function handlePdfFile(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.pdf') && file.type !== 'application/pdf') {
      showMediaStatus('error', 'File harus berformat .pdf');
      return;
    }
    hideMediaStatus();
    state.pendingPdfFile = file;
    pdfDropzoneTitle.innerHTML = `File terpilih: <strong>${esc(file.name)}</strong>`;
    pdfDropzoneSub.textContent = `Ukuran ${(file.size / 1024 / 1024).toFixed(2)} MB — siap dikonversi menjadi slide presentasi`;
    if (!pdfSlideTitle.value) {
      pdfSlideTitle.value = file.name.replace(/\.pdf$/i, '').replace(/[_-]+/g, ' ');
    }
  }

  function parsePageSelection(rangeStr, totalPages) {
    const cleaned = (rangeStr || '').trim();
    if (!cleaned) {
      return Array.from({ length: totalPages }, (_, i) => i + 1);
    }
    const pages = new Set();
    const parts = cleaned.split(',');
    for (const part of parts) {
      const mRange = /^(\d+)\s*-\s*(\d+)$/.exec(part.trim());
      if (mRange) {
        const a = Math.max(1, parseInt(mRange[1], 10));
        const b = Math.min(totalPages, parseInt(mRange[2], 10));
        for (let p = Math.min(a, b); p <= Math.max(a, b); p++) pages.add(p);
      } else if (/^\d+$/.test(part.trim())) {
        const p = parseInt(part.trim(), 10);
        if (p >= 1 && p <= totalPages) pages.add(p);
      }
    }
    return Array.from(pages).sort((a, b) => a - b);
  }

  async function addMediaSlidesToDeck() {
    if (state.activeMediaTab === 'photo') {
      if (state.pendingPhotos.length === 0) {
        showMediaStatus('error', 'Silakan pilih minimal 1 foto terlebih dahulu.');
        return;
      }
      const baseTitle = photoSlideTitle.value.trim() || 'Dokumentasi Lapangan';
      const sub = photoSlideSub.value.trim();
      const perSlide = photoLayout.value === 'single' ? 1 : 4;
      const chunks = [];
      for (let i = 0; i < state.pendingPhotos.length; i += perSlide) {
        chunks.push(state.pendingPhotos.slice(i, i + perSlide));
      }

      const firstNewSlideIndex = 1 + state.slides.length;
      chunks.forEach((chunk, idx) => {
        state.slides.push({
          id: `photo-${Date.now()}-${idx}`,
          kind: 'photo',
          title: chunks.length > 1 ? `${baseTitle} (${idx + 1}/${chunks.length})` : baseTitle,
          subtitle: sub,
          pageBadge: `${chunk.length} Foto`,
          photos: chunk.map((p) => ({ dataUrl: p.dataUrl, caption: p.caption })),
        });
      });

      renderDeck(state.data, firstNewSlideIndex, true);
      closeMediaModal();
      return;
    }

    // PDF Tab
    if (!state.pendingPdfFile) {
      showMediaStatus('error', 'Silakan pilih file PDF terlebih dahulu.');
      return;
    }
    if (typeof window.pdfjsLib === 'undefined') {
      showMediaStatus('error', 'Library PDF.js belum termuat. Pastikan file vendor/pdf.min.js tersedia.');
      return;
    }

    btnAddMediaSlides.disabled = true;
    showMediaStatus('loading', 'Memproses halaman PDF menjadi slide beresolusi tinggi...');

    try {
      const arrayBuf = await state.pendingPdfFile.arrayBuffer();
      const loadingTask = window.pdfjsLib.getDocument({
        data: new Uint8Array(arrayBuf),
        disableWorker: true,
      });
      const pdfDoc = await loadingTask.promise;
      const selectedPages = parsePageSelection(pdfPageRange.value, pdfDoc.numPages);

      if (selectedPages.length === 0) {
        throw new Error(`Rentang halaman tidak valid. Dokumen ini memiliki ${pdfDoc.numPages} halaman.`);
      }

      const baseTitle =
        pdfSlideTitle.value.trim() ||
        state.pendingPdfFile.name.replace(/\.pdf$/i, '').replace(/[_-]+/g, ' ');
      const sub = pdfSlideSub.value.trim();
      const firstNewSlideIndex = 1 + state.slides.length;

      for (let i = 0; i < selectedPages.length; i++) {
        const pageNum = selectedPages[i];
        showMediaStatus('loading', `Merender halaman PDF ${i + 1} dari ${selectedPages.length}...`);
        const page = await pdfDoc.getPage(pageNum);
        const viewport = page.getViewport({ scale: 1.8 });
        const canvas = document.createElement('canvas');
        const ctx = canvas.getContext('2d');
        canvas.width = viewport.width;
        canvas.height = viewport.height;

        await page.render({ canvasContext: ctx, viewport }).promise;
        const imageDataUrl = canvas.toDataURL('image/jpeg', 0.92);

        state.slides.push({
          id: `pdf-${Date.now()}-${pageNum}`,
          kind: 'pdf',
          title: selectedPages.length > 1 ? `${baseTitle} — Hal. ${pageNum}` : baseTitle,
          subtitle: sub,
          pageBadge: `Halaman ${pageNum} / ${pdfDoc.numPages}`,
          imageDataUrl,
        });
      }

      renderDeck(state.data, firstNewSlideIndex, true);
      closeMediaModal();
    } catch (err) {
      showMediaStatus('error', err.message || 'Gagal membaca file PDF.');
    } finally {
      btnAddMediaSlides.disabled = false;
    }
  }

  btnOpenMedia.addEventListener('click', openMediaModal);
  btnCloseMediaModal.addEventListener('click', closeMediaModal);
  btnCancelMediaModal.addEventListener('click', closeMediaModal);
  mediaModal.addEventListener('click', (e) => {
    if (e.target === mediaModal) closeMediaModal();
  });
  mediaTabs.forEach((tab) => {
    tab.addEventListener('click', () => switchMediaTab(tab.getAttribute('data-media-tab')));
  });
  btnAddMediaSlides.addEventListener('click', addMediaSlidesToDeck);

  // Photo Dropzone
  photoDropzone.addEventListener('click', () => photoFileInput.click());
  photoFileInput.addEventListener('change', (e) => {
    handlePhotoFiles(e.target.files);
    photoFileInput.value = '';
  });
  photoDropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    photoDropzone.classList.add('dragover');
  });
  photoDropzone.addEventListener('dragleave', () => photoDropzone.classList.remove('dragover'));
  photoDropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    photoDropzone.classList.remove('dragover');
    handlePhotoFiles(e.dataTransfer.files);
  });

  // PDF Dropzone
  pdfDropzone.addEventListener('click', () => pdfFileInput.click());
  pdfFileInput.addEventListener('change', (e) => {
    if (e.target.files && e.target.files[0]) {
      handlePdfFile(e.target.files[0]);
      pdfFileInput.value = '';
    }
  });
  pdfDropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    pdfDropzone.classList.add('dragover');
  });
  pdfDropzone.addEventListener('dragleave', () => pdfDropzone.classList.remove('dragover'));
  pdfDropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    pdfDropzone.classList.remove('dragover');
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handlePdfFile(e.dataTransfer.files[0]);
    }
  });

  // =========================================================================
  // Presentation Zoom In / Zoom Out (Middle-Click + Wheel, Ctrl + Wheel, Shortcuts) & Pan
  // =========================================================================
  const MIN_ZOOM = 0.5;
  const MAX_ZOOM = 2.5;
  let zoomHideTimer = null;
  let middleBtnDown = false;
  let isPanning = false;
  let panStartX = 0;
  let panStartY = 0;
  let panOriginX = 0;
  let panOriginY = 0;

  function applyZoomTransform(showFeedback = true) {
    if (state.zoom <= 1) {
      state.panX = 0;
      state.panY = 0;
    }
    slidesContainer.style.transform = `translate3d(${state.panX}px, ${state.panY}px, 0) scale(${state.zoom})`;
    stage.classList.toggle('is-zoomed', state.zoom > 1);
    btnZoomReset.textContent = `${Math.round(state.zoom * 100)}%`;

    if (showFeedback) {
      clearTimeout(zoomHideTimer);
      zoomPill.classList.add('visible');
      if (Math.abs(state.zoom - 1) < 0.01) {
        zoomHideTimer = setTimeout(() => {
          zoomPill.classList.remove('visible');
        }, 1400);
      }
    } else if (Math.abs(state.zoom - 1) < 0.01) {
      zoomPill.classList.remove('visible');
    }
  }

  function setZoom(nextZoom, showFeedback = true) {
    const clamped = Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, Math.round(nextZoom * 100) / 100));
    state.zoom = clamped;
    applyZoomTransform(showFeedback);
  }

  function stepZoom(delta) {
    setZoom(state.zoom + delta, true);
  }

  function resetZoom(showFeedback = true) {
    state.zoom = 1;
    state.panX = 0;
    state.panY = 0;
    applyZoomTransform(showFeedback);
  }

  btnZoomIn.addEventListener('click', () => stepZoom(0.15));
  btnZoomOut.addEventListener('click', () => stepZoom(-0.15));
  btnZoomReset.addEventListener('click', () => resetZoom(true));

  // Middle mouse press (disable browser autoscroll & enable Middle+Scroll zoom or Pan)
  stage.addEventListener('mousedown', (e) => {
    if (e.button === 1) {
      e.preventDefault();
      middleBtnDown = true;
      if (state.zoom > 1) {
        isPanning = true;
        panStartX = e.clientX;
        panStartY = e.clientY;
        panOriginX = state.panX;
        panOriginY = state.panY;
        stage.classList.add('is-panning');
        slidesContainer.classList.add('is-panning');
      }
      return;
    }

    // Left-click drag to pan when zoomed in
    if (e.button === 0 && state.zoom > 1) {
      const interactive = e.target.closest('button, a, input, select, [data-jump-slide], [data-lightbox-src]');
      if (interactive) return;
      isPanning = true;
      panStartX = e.clientX;
      panStartY = e.clientY;
      panOriginX = state.panX;
      panOriginY = state.panY;
      stage.classList.add('is-panning');
      slidesContainer.classList.add('is-panning');
    }
  });

  window.addEventListener('mousemove', (e) => {
    if (!isPanning) return;
    state.panX = panOriginX + (e.clientX - panStartX);
    state.panY = panOriginY + (e.clientY - panStartY);
    slidesContainer.style.transform = `translate3d(${state.panX}px, ${state.panY}px, 0) scale(${state.zoom})`;
  });

  window.addEventListener('mouseup', (e) => {
    if (e.button === 1) middleBtnDown = false;
    if (isPanning) {
      isPanning = false;
      stage.classList.remove('is-panning');
      slidesContainer.classList.remove('is-panning');
    }
  });

  // Prevent browser middle-click auxclick behavior on stage
  stage.addEventListener('auxclick', (e) => {
    if (e.button === 1) e.preventDefault();
  });

  // Zoom with Middle-Click Held + Scroll Wheel OR Ctrl + Scroll Wheel
  stage.addEventListener(
    'wheel',
    (e) => {
      const isMiddleHeld = middleBtnDown || (e.buttons & 4) !== 0;
      if (!isMiddleHeld && !e.ctrlKey) return;
      e.preventDefault();
      const step = e.deltaY < 0 ? 0.12 : -0.12;
      stepZoom(step);
    },
    { passive: false }
  );

  // =========================================================================
  // Separate Annotation Layer Engine (Pen, Highlighter, Arrow, Rect, Text, Eraser)
  // =========================================================================
  const SVG_NS = 'http://www.w3.org/2000/svg';
  const ANNO_VB_W = 1000;
  const ANNO_VB_H = 600;

  function getSlideKeyByIndex(slideIdx) {
    if (slideIdx === 0) return 'overview';
    const item = state.slides[slideIdx - 1];
    return item ? item.id : `slide-${slideIdx}`;
  }

  function getCurrentSlideKey() {
    return getSlideKeyByIndex(state.currentSlide);
  }

  function getSlideAnnotations(key) {
    if (!state.annotations[key]) state.annotations[key] = [];
    return state.annotations[key];
  }

  function setAnnoSidebarOpen(open) {
    state.annoOpen = !!open;
    annoSidebar.classList.toggle('open', state.annoOpen);
    btnToggleAnnotate.classList.toggle('is-hidden', state.annoOpen);
    if (!state.annoOpen && state.annoTool !== 'select') {
      setAnnoTool('select');
    }
  }

  function setAnnoTool(tool) {
    state.annoTool = tool;
    annoToolBtns.forEach((b) => b.classList.toggle('active', b.getAttribute('data-anno-tool') === tool));
    updateAnnotationLayerModes();
  }

  function updateAnnotationLayerModes() {
    const isDrawing = state.annoTool !== 'select';
    slidesContainer.querySelectorAll('.annotation-layer').forEach((layer) => {
      layer.classList.toggle('layer-hidden', state.annoLayerHidden);
      layer.classList.toggle('is-drawing', isDrawing);
      layer.classList.toggle('tool-text', state.annoTool === 'text');
      layer.classList.toggle('tool-eraser', state.annoTool === 'eraser');
    });
    btnAnnoToggleLayer.classList.toggle('active', state.annoLayerHidden);
    btnAnnoToggleLayer.textContent = state.annoLayerHidden ? '🚫 Tersembunyi' : '👁️ Layer';
  }

  function clientToSvgCoords(layer, clientX, clientY) {
    const rect = layer.getBoundingClientRect();
    const x = ((clientX - rect.left) / rect.width) * ANNO_VB_W;
    const y = ((clientY - rect.top) / rect.height) * ANNO_VB_H;
    return [Math.round(x * 10) / 10, Math.round(y * 10) / 10];
  }

  function buildSvgShapeElement(item) {
    const g = document.createElementNS(SVG_NS, 'g');
    g.setAttribute('class', 'anno-shape');
    g.setAttribute('data-anno-id', item.id);

    if (item.kind === 'pen' || item.kind === 'highlighter') {
      const poly = document.createElementNS(SVG_NS, 'polyline');
      poly.setAttribute('fill', 'none');
      poly.setAttribute('stroke', item.color);
      poly.setAttribute('stroke-linecap', 'round');
      poly.setAttribute('stroke-linejoin', 'round');
      poly.setAttribute('vector-effect', 'non-scaling-stroke');
      poly.setAttribute('stroke-width', item.kind === 'highlighter' ? String(item.size * 4.2) : String(item.size));
      if (item.kind === 'highlighter') poly.setAttribute('opacity', '0.36');
      poly.setAttribute('points', item.points.map((p) => `${p[0]},${p[1]}`).join(' '));
      g.appendChild(poly);
    } else if (item.kind === 'arrow') {
      const line = document.createElementNS(SVG_NS, 'line');
      line.setAttribute('x1', item.x1);
      line.setAttribute('y1', item.y1);
      line.setAttribute('x2', item.x2);
      line.setAttribute('y2', item.y2);
      line.setAttribute('stroke', item.color);
      line.setAttribute('stroke-width', String(item.size));
      line.setAttribute('stroke-linecap', 'round');
      line.setAttribute('vector-effect', 'non-scaling-stroke');
      g.appendChild(line);

      // Arrowhead
      const angle = Math.atan2(item.y2 - item.y1, item.x2 - item.x1);
      const headLen = 14 + item.size * 1.4;
      const a1 = angle - Math.PI / 6;
      const a2 = angle + Math.PI / 6;
      const hx1 = item.x2 - headLen * Math.cos(a1);
      const hy1 = item.y2 - headLen * Math.sin(a1);
      const hx2 = item.x2 - headLen * Math.cos(a2);
      const hy2 = item.y2 - headLen * Math.sin(a2);
      const head = document.createElementNS(SVG_NS, 'polygon');
      head.setAttribute('points', `${item.x2},${item.y2} ${hx1.toFixed(1)},${hy1.toFixed(1)} ${hx2.toFixed(1)},${hy2.toFixed(1)}`);
      head.setAttribute('fill', item.color);
      g.appendChild(head);
    } else if (item.kind === 'rect') {
      const rx = Math.min(item.x1, item.x2);
      const ry = Math.min(item.y1, item.y2);
      const rw = Math.abs(item.x2 - item.x1);
      const rh = Math.abs(item.y2 - item.y1);
      const rect = document.createElementNS(SVG_NS, 'rect');
      rect.setAttribute('x', rx);
      rect.setAttribute('y', ry);
      rect.setAttribute('width', rw);
      rect.setAttribute('height', rh);
      rect.setAttribute('rx', '6');
      rect.setAttribute('fill', item.color);
      rect.setAttribute('fill-opacity', '0.12');
      rect.setAttribute('stroke', item.color);
      rect.setAttribute('stroke-width', String(item.size));
      rect.setAttribute('vector-effect', 'non-scaling-stroke');
      g.appendChild(rect);
    }

    return g;
  }

  function renderAnnotationsForLayer(layer) {
    const key = layer.getAttribute('data-anno-key');
    const items = getSlideAnnotations(key);
    const svg = layer.querySelector('.anno-svg');
    const notesLayer = layer.querySelector('.anno-notes-layer');
    svg.innerHTML = '';
    notesLayer.innerHTML = '';

    for (const item of items) {
      if (item.kind === 'text') {
        const noteEl = document.createElement('div');
        noteEl.className = 'anno-note';
        noteEl.setAttribute('data-anno-id', item.id);
        noteEl.style.left = `${item.xPct}%`;
        noteEl.style.top = `${item.yPct}%`;
        noteEl.style.borderColor = item.color;

        const textSpan = document.createElement('span');
        textSpan.className = 'anno-note-text';
        textSpan.textContent = item.text || 'Catatan...';
        noteEl.appendChild(textSpan);

        const delBtn = document.createElement('button');
        delBtn.className = 'anno-note-del no-print';
        delBtn.innerHTML = '&times;';
        delBtn.title = 'Hapus catatan';
        delBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          removeAnnotationById(key, item.id, layer);
        });
        noteEl.appendChild(delBtn);

        // Click to erase when eraser tool is active
        noteEl.addEventListener('mousedown', (e) => {
          if (e.target === delBtn) return;
          if (state.annoTool === 'eraser') {
            e.stopPropagation();
            removeAnnotationById(key, item.id, layer);
            return;
          }
          if (noteEl.classList.contains('editing')) {
            e.stopPropagation();
            return;
          }
          // Drag to move note
          e.stopPropagation();
          const layerRect = layer.getBoundingClientRect();
          const startX = e.clientX;
          const startY = e.clientY;
          const origXPct = item.xPct;
          const origYPct = item.yPct;

          const onMove = (ev) => {
            const dxPct = ((ev.clientX - startX) / layerRect.width) * 100;
            const dyPct = ((ev.clientY - startY) / layerRect.height) * 100;
            item.xPct = Math.max(1, Math.min(92, origXPct + dxPct));
            item.yPct = Math.max(1, Math.min(92, origYPct + dyPct));
            noteEl.style.left = `${item.xPct}%`;
            noteEl.style.top = `${item.yPct}%`;
          };
          const onUp = () => {
            window.removeEventListener('mousemove', onMove);
            window.removeEventListener('mouseup', onUp);
          };
          window.addEventListener('mousemove', onMove);
          window.addEventListener('mouseup', onUp);
        });

        // Double-click to edit note text inline
        noteEl.addEventListener('dblclick', (e) => {
          e.stopPropagation();
          startEditingNote(noteEl, textSpan, item, key, layer);
        });

        notesLayer.appendChild(noteEl);
      } else {
        const shapeEl = buildSvgShapeElement(item);
        shapeEl.addEventListener('mousedown', (e) => {
          if (state.annoTool === 'eraser') {
            e.stopPropagation();
            removeAnnotationById(key, item.id, layer);
          }
        });
        svg.appendChild(shapeEl);
      }
    }
  }

  function startEditingNote(noteEl, textSpan, item, key, layer) {
    noteEl.classList.add('editing');
    textSpan.contentEditable = 'true';
    textSpan.focus();
    // Select all text for quick overwrite
    const range = document.createRange();
    range.selectNodeContents(textSpan);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);

    const finish = () => {
      textSpan.contentEditable = 'false';
      noteEl.classList.remove('editing');
      const val = textSpan.textContent.trim();
      if (!val) {
        removeAnnotationById(key, item.id, layer);
      } else {
        item.text = val;
      }
      textSpan.removeEventListener('blur', finish);
      textSpan.removeEventListener('keydown', onKey);
    };
    const onKey = (e) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        finish();
      } else if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault();
        finish();
      }
    };
    textSpan.addEventListener('blur', finish);
    textSpan.addEventListener('keydown', onKey);
  }

  function removeAnnotationById(key, id, layer) {
    const arr = getSlideAnnotations(key);
    const idx = arr.findIndex((x) => x.id === id);
    if (idx !== -1) {
      arr.splice(idx, 1);
      renderAnnotationsForLayer(layer);
    }
  }

  function mountAnnotationLayers() {
    const slideEls = slidesContainer.querySelectorAll('.slide');
    slideEls.forEach((slideEl, idx) => {
      const key = getSlideKeyByIndex(idx);
      const layer = document.createElement('div');
      layer.className = 'annotation-layer';
      layer.setAttribute('data-anno-key', key);

      const svg = document.createElementNS(SVG_NS, 'svg');
      svg.setAttribute('class', 'anno-svg');
      svg.setAttribute('viewBox', `0 0 ${ANNO_VB_W} ${ANNO_VB_H}`);
      svg.setAttribute('preserveAspectRatio', 'none');
      layer.appendChild(svg);

      const notesLayer = document.createElement('div');
      notesLayer.className = 'anno-notes-layer';
      layer.appendChild(notesLayer);

      bindLayerDrawingEvents(layer, key);
      slideEl.appendChild(layer);
      renderAnnotationsForLayer(layer);
    });
    updateAnnotationLayerModes();
  }

  function bindLayerDrawingEvents(layer, key) {
    layer.addEventListener('mousedown', (e) => {
      if (e.button !== 0) return;
      const tool = state.annoTool;
      if (tool === 'select' || tool === 'eraser') return;

      e.preventDefault();
      e.stopPropagation();

      if (tool === 'text') {
        const rect = layer.getBoundingClientRect();
        const xPct = Math.max(2, Math.min(82, ((e.clientX - rect.left) / rect.width) * 100));
        const yPct = Math.max(2, Math.min(88, ((e.clientY - rect.top) / rect.height) * 100));
        const newNote = {
          id: `anno-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          kind: 'text',
          color: state.annoColor,
          xPct,
          yPct,
          text: '',
        };
        getSlideAnnotations(key).push(newNote);
        renderAnnotationsForLayer(layer);
        const createdEl = layer.querySelector(`.anno-note[data-anno-id="${newNote.id}"]`);
        if (createdEl) {
          const span = createdEl.querySelector('.anno-note-text');
          span.textContent = '';
          startEditingNote(createdEl, span, newNote, key, layer);
        }
        return;
      }

      const [sx, sy] = clientToSvgCoords(layer, e.clientX, e.clientY);
      const item =
        tool === 'pen' || tool === 'highlighter'
          ? {
              id: `anno-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
              kind: tool,
              color: state.annoColor,
              size: state.annoSize,
              points: [[sx, sy]],
            }
          : {
              id: `anno-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
              kind: tool,
              color: state.annoColor,
              size: state.annoSize,
              x1: sx,
              y1: sy,
              x2: sx,
              y2: sy,
            };

      const arr = getSlideAnnotations(key);
      arr.push(item);
      const svg = layer.querySelector('.anno-svg');
      let liveEl = buildSvgShapeElement(item);
      svg.appendChild(liveEl);

      const onMove = (ev) => {
        const [cx, cy] = clientToSvgCoords(layer, ev.clientX, ev.clientY);
        if (item.kind === 'pen' || item.kind === 'highlighter') {
          const last = item.points[item.points.length - 1];
          if (Math.hypot(cx - last[0], cy - last[1]) >= 2.5) {
            item.points.push([cx, cy]);
            liveEl.querySelector('polyline').setAttribute('points', item.points.map((p) => `${p[0]},${p[1]}`).join(' '));
          }
        } else {
          item.x2 = cx;
          item.y2 = cy;
          const updated = buildSvgShapeElement(item);
          svg.replaceChild(updated, liveEl);
          liveEl = updated;
        }
      };

      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        // Remove accidental tiny clicks
        if (
          (item.kind === 'arrow' || item.kind === 'rect') &&
          Math.hypot(item.x2 - item.x1, item.y2 - item.y1) < 6
        ) {
          arr.pop();
        }
        renderAnnotationsForLayer(layer);
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    });
  }

  function undoCurrentSlideAnnotation() {
    const key = getCurrentSlideKey();
    const arr = getSlideAnnotations(key);
    if (arr.length === 0) return;
    arr.pop();
    const layer = slidesContainer.querySelector(`.annotation-layer[data-anno-key="${key}"]`);
    if (layer) renderAnnotationsForLayer(layer);
  }

  function clearCurrentSlideAnnotations() {
    const key = getCurrentSlideKey();
    const arr = getSlideAnnotations(key);
    if (arr.length === 0) return;
    if (!window.confirm('Hapus semua coretan & catatan pada slide ini?')) return;
    state.annotations[key] = [];
    const layer = slidesContainer.querySelector(`.annotation-layer[data-anno-key="${key}"]`);
    if (layer) renderAnnotationsForLayer(layer);
  }

  btnToggleAnnotate.addEventListener('click', () => setAnnoSidebarOpen(!state.annoOpen));
  btnCloseAnno.addEventListener('click', () => setAnnoSidebarOpen(false));
  annoToolBtns.forEach((btn) => {
    btn.addEventListener('click', () => setAnnoTool(btn.getAttribute('data-anno-tool')));
  });
  annoColorBtns.forEach((btn) => {
    btn.addEventListener('click', () => {
      state.annoColor = btn.getAttribute('data-anno-color');
      annoColorBtns.forEach((b) => b.classList.toggle('active', b === btn));
    });
  });
  annoSizeBtns.forEach((btn) => {
    btn.addEventListener('click', () => {
      state.annoSize = parseFloat(btn.getAttribute('data-anno-size'));
      annoSizeBtns.forEach((b) => b.classList.toggle('active', b === btn));
    });
  });
  btnAnnoUndo.addEventListener('click', undoCurrentSlideAnnotation);
  btnAnnoToggleLayer.addEventListener('click', () => {
    state.annoLayerHidden = !state.annoLayerHidden;
    updateAnnotationLayerModes();
  });
  btnAnnoClear.addEventListener('click', clearCurrentSlideAnnotations);

  // Keyboard Navigation & Zoom Shortcuts
  document.addEventListener('keydown', (e) => {
    if (taskPopupModal.classList.contains('open')) {
      if (e.key === 'Escape') closeTaskPopup();
      return;
    }
    if (photoLightbox.classList.contains('open')) {
      if (e.key === 'Escape') closeLightbox();
      return;
    }
    if (mediaModal.classList.contains('open')) {
      if (e.key === 'Escape') closeMediaModal();
      return;
    }
    if (importModal.classList.contains('open')) {
      if (e.key === 'Escape') closeModal();
      return;
    }
    if (
      e.target.tagName === 'INPUT' ||
      e.target.tagName === 'TEXTAREA' ||
      e.target.tagName === 'SELECT' ||
      e.target.isContentEditable
    ) {
      return;
    }

    // Undo annotation: Ctrl+Z
    if ((e.ctrlKey || e.metaKey) && (e.key === 'z' || e.key === 'Z')) {
      e.preventDefault();
      undoCurrentSlideAnnotation();
      return;
    }

    // Toggle Annotation Sidebar: A
    if (!e.ctrlKey && !e.metaKey && (e.key === 'a' || e.key === 'A')) {
      e.preventDefault();
      setAnnoSidebarOpen(!state.annoOpen);
      return;
    }

    // Zoom shortcuts: +, =, - , 0 (with or without Ctrl)
    if (e.key === '+' || e.key === '=' || e.code === 'NumpadAdd') {
      e.preventDefault();
      stepZoom(0.15);
      return;
    }
    if (e.key === '-' || e.key === '_' || e.code === 'NumpadSubtract') {
      e.preventDefault();
      stepZoom(-0.15);
      return;
    }
    if (e.key === '0' || e.code === 'Numpad0') {
      e.preventDefault();
      resetZoom(true);
      return;
    }

    if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
      e.preventDefault();
      goToSlide(state.currentSlide + 1);
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      e.preventDefault();
      goToSlide(state.currentSlide - 1);
    } else if (e.key === 'Home') {
      goToSlide(0);
    } else if (e.key === 'End') {
      goToSlide(state.totalSlides - 1);
    } else if (e.key === 'f' || e.key === 'F') {
      toggleFullscreen();
    } else if (e.key === 'h' || e.key === 'H' || e.key === 'n' || e.key === 'N') {
      e.preventDefault();
      setNavHidden(!state.navHidden, false);
    } else if (e.key === 'Escape') {
      if (state.annoTool !== 'select') {
        setAnnoTool('select');
      } else if (document.body.classList.contains('is-fullscreen')) {
        document.body.classList.remove('is-fullscreen');
      }
    }
  });

  // Initialize App
  initTheme();
  checkServerHealth();
  renderDeck(cloneWorkbook(window.SAMPLE_WORKBOOK_DATA));
})();
