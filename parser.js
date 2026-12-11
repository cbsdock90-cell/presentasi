/**
 * Smart Excel (.xlsx) Parser for Ship Construction & Docking Progress Schedules.
 * Uses ExcelJS to read cell fill colors (Gantt bars), vertical merged milestones,
 * grouped headers, percentages, notes, and project metadata.
 */
(function (global) {
  'use strict';

  const MONTH_NAMES_ID = [
    'Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun',
    'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'
  ];

  // Standard Office theme palette approximation for rendering Excel theme colors
  const OFFICE_THEME_COLORS = {
    0: '#FFFFFF', // lt1 (white)
    1: '#1E293B', // dk1 (dark)
    2: '#E2E8F0', // lt2
    3: '#334155', // dk2
    4: '#3B82F6', // accent1 (blue)
    5: '#F97316', // accent2 (orange)
    6: '#64748B', // accent3 (grey)
    7: '#EAB308', // accent4 (gold/yellow)
    8: '#0EA5E9', // accent5 (sky blue)
    9: '#22C55E', // accent6 (green)
  };

  function colLettersToNumber(letters) {
    let num = 0;
    for (let i = 0; i < letters.length; i++) {
      num = num * 26 + (letters.charCodeAt(i) - 64);
    }
    return num;
  }

  function parseRange(rangeStr) {
    const match = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(rangeStr.trim());
    if (!match) return null;
    return {
      startCol: colLettersToNumber(match[1].toUpperCase()),
      startRow: parseInt(match[2], 10),
      endCol: colLettersToNumber(match[3].toUpperCase()),
      endRow: parseInt(match[4], 10),
    };
  }

  function getCellRawValue(cell) {
    if (!cell) return null;
    let val = cell.value;
    if (val === null || val === undefined) return null;
    if (typeof val === 'object') {
      if (val instanceof Date) return val;
      if (Array.isArray(val.richText)) {
        return val.richText.map((t) => t.text || '').join('');
      }
      if ('result' in val) {
        return val.result !== undefined ? val.result : null;
      }
      if ('text' in val) return val.text;
      if ('hyperlink' in val) return val.text || val.hyperlink;
    }
    return val;
  }

  function formatHeaderValue(val) {
    if (val === null || val === undefined) return '';
    if (val instanceof Date && !isNaN(val.getTime())) {
      const m = MONTH_NAMES_ID[val.getUTCMonth()] || '';
      const y = val.getUTCFullYear();
      return `${m} ${y}`;
    }
    return String(val).replace(/\s+/g, ' ').trim();
  }

  function getCellText(cell) {
    const val = getCellRawValue(cell);
    if (val === null || val === undefined) return '';
    if (val instanceof Date && !isNaN(val.getTime())) {
      return formatHeaderValue(val);
    }
    return String(val).trim();
  }

  function normalizeVerticalText(str) {
    if (!str) return '';
    // Collapse vertical single-letter-per-line labels like "D\nO\nC\nK\nI\nN\nG"
    const lines = String(str).split(/\r?\n/).map((s) => s.trim());
    const singleCharCount = lines.filter((l) => l.length === 1).length;
    if (lines.length >= 4 && singleCharCount >= lines.length * 0.6) {
      return lines
        .map((l) => (l === '' ? ' ' : l))
        .join('')
        .replace(/\s+/g, ' ')
        .trim();
    }
    return lines.filter(Boolean).join(' ').replace(/\s+/g, ' ').trim();
  }

  function applyTint(hex, tint) {
    if (!tint || Math.abs(tint) < 0.01) return hex;
    const clean = hex.replace('#', '');
    let r = parseInt(clean.substring(0, 2), 16);
    let g = parseInt(clean.substring(2, 4), 16);
    let b = parseInt(clean.substring(4, 6), 16);
    if (tint < 0) {
      r = Math.round(r * (1 + tint));
      g = Math.round(g * (1 + tint));
      b = Math.round(b * (1 + tint));
    } else {
      r = Math.round(r + (255 - r) * tint);
      g = Math.round(g + (255 - g) * tint);
      b = Math.round(b + (255 - b) * tint);
    }
    const toHex = (n) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, '0');
    return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
  }

  function getCellFillColor(cell) {
    if (!cell || !cell.fill) return null;
    const fill = cell.fill;
    if (fill.type !== 'pattern' || !fill.pattern || fill.pattern === 'none') {
      return null;
    }
    const fg = fill.fgColor;
    if (!fg) return null;

    if (fg.argb) {
      const argb = String(fg.argb).toUpperCase();
      // Ignore fully transparent or pure white
      if (argb === '00000000' || argb === 'FFFFFFFF' || argb === '00FFFFFF' || argb === 'FFFFFF') {
        return null;
      }
      const hex = argb.length === 8 ? '#' + argb.slice(2) : '#' + argb;
      // Ignore near-white fills (#FDFDFD, #FEFEFE)
      const r = parseInt(hex.slice(1, 3), 16);
      const g = parseInt(hex.slice(3, 5), 16);
      const b = parseInt(hex.slice(5, 7), 16);
      if (r > 248 && g > 248 && b > 248) return null;
      return hex;
    }

    if (fg.theme !== undefined && fg.theme !== null) {
      const themeIdx = Number(fg.theme);
      const tint = Number(fg.tint || 0);
      // Theme 0 is white; only counts as a bar if darkened (negative tint)
      if (themeIdx === 0 && tint > -0.05) return null;
      const base = OFFICE_THEME_COLORS[themeIdx] || '#64748B';
      return applyTint(base, tint);
    }

    if (fg.indexed !== undefined && fg.indexed !== null) {
      const idx = Number(fg.indexed);
      if (idx === 64 || idx === 65 || idx === 9) return null;
      return '#64748B';
    }

    return null;
  }

  function parsePercentage(cell) {
    const raw = getCellRawValue(cell);
    if (raw === null || raw === undefined || raw === '') return null;
    if (typeof raw === 'number') {
      if (isNaN(raw)) return null;
      // Excel stores 80% as 0.8
      if (raw >= 0 && raw <= 1.0001) {
        return Math.round(raw * 100);
      }
      if (raw > 1 && raw <= 100) {
        return Math.round(raw);
      }
      return Math.round(raw);
    }
    const str = String(raw).trim();
    const match = /^(\d+(?:[.,]\d+)?)\s*%?$/.exec(str);
    if (match) {
      const num = parseFloat(match[1].replace(',', '.'));
      if (str.includes('%') || num > 1) return Math.round(num);
      return Math.round(num * 100);
    }
    return null;
  }

  function classifyMilestone(label, fillColor) {
    const upper = label.toUpperCase();
    if (upper.includes('UNDOCK')) return 'undocking';
    if (upper.includes('DOCK')) return 'docking';
    if (upper.includes('FINISH') || upper.includes('SELESAI')) return 'finish';
    if (upper.includes('START') || upper.includes('MULAI')) return 'start';
    if (fillColor) return 'docking';
    return 'info';
  }

  function parseWorksheet(ws) {
    const maxRow = ws.rowCount || 0;
    const maxCol = ws.columnCount || 0;
    if (maxRow < 4 || maxCol < 3) return null;

    // Parse all merged ranges
    const merges = [];
    const rawMerges = (ws.model && ws.model.merges) || [];
    for (const m of rawMerges) {
      const parsed = parseRange(m);
      if (parsed) merges.push(parsed);
    }

    // 1. Locate table header row ("No" / "No." + "URAIAN PEKERJAAN" / "Item Pekerjaan")
    let headerRow = -1;
    let noCol = 1;
    let taskCol = 2;

    for (let r = 1; r <= Math.min(18, maxRow); r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= Math.min(6, maxCol); c++) {
        const txt = getCellText(row.getCell(c)).toLowerCase();
        if (txt === 'no' || txt === 'no.') {
          // Check next 1-2 columns for task description header
          for (let tc = c + 1; tc <= Math.min(c + 3, maxCol); tc++) {
            const tTxt = getCellText(row.getCell(tc)).toLowerCase();
            if (
              tTxt.includes('pekerjaan') ||
              tTxt.includes('uraian') ||
              tTxt.includes('item') ||
              tTxt.includes('kegiatan') ||
              tTxt.includes('aktivitas')
            ) {
              headerRow = r;
              noCol = c;
              taskCol = tc;
              break;
            }
          }
        }
        if (headerRow !== -1) break;
      }
      if (headerRow !== -1) break;
    }

    if (headerRow === -1) return null;

    // 2. Extract Title & Subtitle from rows above headerRow
    const titleLines = [];
    for (let r = 1; r < headerRow; r++) {
      const row = ws.getRow(r);
      const rowTexts = [];
      for (let c = 1; c <= maxCol; c++) {
        const txt = getCellText(row.getCell(c));
        if (txt && !rowTexts.includes(txt)) {
          rowTexts.push(txt);
        }
      }
      if (rowTexts.length > 0) {
        titleLines.push(rowTexts.join(' '));
      }
    }

    const mainHeader = titleLines[0] || ws.name;
    const subHeader = titleLines[1] || '';

    // 3. Determine timeline header rows (1-row or 2-row header)
    const nextRow = headerRow + 1;
    let hasSubHeaderRow = false;
    let subNumericCount = 0;
    if (nextRow <= maxRow) {
      const rNext = ws.getRow(nextRow);
      for (let c = taskCol + 1; c <= maxCol; c++) {
        const txt = getCellText(rNext.getCell(c));
        if (/^\d{1,2}$/.test(txt) || /^w\d+$/i.test(txt)) {
          subNumericCount++;
        }
      }
      if (subNumericCount >= 3) {
        hasSubHeaderRow = true;
      }
    }

    const groupHeaderRow = headerRow;
    const subHeaderRow = hasSubHeaderRow ? nextRow : headerRow;
    const dataStartRow = hasSubHeaderRow ? headerRow + 2 : headerRow + 1;

    // 3b. Handle horizontally merged or multi-column "Item Pekerjaan" headers
    // (e.g. Col B has hidden/sub numbers and Col C holds the actual task descriptions)
    let taskSpanStart = taskCol;
    let taskSpanEnd = taskCol;
    for (const m of merges) {
      if (
        m.startRow <= subHeaderRow &&
        m.endRow >= groupHeaderRow &&
        m.startCol <= taskCol &&
        m.endCol >= taskCol
      ) {
        taskSpanStart = Math.min(taskSpanStart, m.startCol);
        taskSpanEnd = Math.max(taskSpanEnd, m.endCol);
      }
    }
    // Also absorb adjacent columns whose header still says Item/Uraian Pekerjaan
    while (taskSpanEnd + 1 <= maxCol) {
      const h1 = getCellText(ws.getRow(groupHeaderRow).getCell(taskSpanEnd + 1)).toLowerCase();
      const h2 = hasSubHeaderRow
        ? getCellText(ws.getRow(subHeaderRow).getCell(taskSpanEnd + 1)).toLowerCase()
        : '';
      const hBoth = `${h1} ${h2}`;
      if (
        hBoth.includes('pekerjaan') ||
        hBoth.includes('uraian') ||
        hBoth.includes('item')
      ) {
        taskSpanEnd++;
      } else {
        break;
      }
    }

    // Pick the best column inside [taskSpanStart .. taskSpanEnd] that actually holds task names
    if (taskSpanEnd > taskSpanStart) {
      let bestCol = taskCol;
      let bestScore = -1;
      for (let c = Math.max(noCol + 1, taskSpanStart); c <= taskSpanEnd; c++) {
        let score = 0;
        const colHidden = ws.getColumn(c) && ws.getColumn(c).hidden;
        let checked = 0;
        for (let r = dataStartRow; r <= maxRow && checked < 25; r++) {
          const row = ws.getRow(r);
          if (row.hidden) continue;
          const txt = getCellText(row.getCell(c));
          if (!txt) continue;
          checked++;
          // Reward real descriptive text; penalize pure numbers
          if (/^\d+(?:[.,]\d+)?$/.test(txt)) {
            score += 0.5;
          } else {
            score += 10 + Math.min(txt.length, 40);
          }
        }
        if (!colHidden) score += 5;
        if (score > bestScore) {
          bestScore = score;
          bestCol = c;
        }
      }
      taskCol = bestCol;
    }

    const timelineStartCol = taskSpanEnd + 1;

    // 4. Find Percentage column (if any) & Timeline columns
    let pctCol = -1;
    for (let c = timelineStartCol; c <= maxCol; c++) {
      const t1 = getCellText(ws.getRow(groupHeaderRow).getCell(c)).toLowerCase();
      const t2 = hasSubHeaderRow ? getCellText(ws.getRow(subHeaderRow).getCell(c)).toLowerCase() : '';
      const combined = `${t1} ${t2}`;
      if (
        combined.includes('presentase') ||
        combined.includes('persentase') ||
        combined.includes('progress') ||
        combined.includes('%')
      ) {
        pctCol = c;
        break;
      }
    }

    const timelineEndSearch = pctCol !== -1 ? pctCol - 1 : maxCol;
    const timelineCols = [];
    for (let c = timelineStartCol; c <= timelineEndSearch; c++) {
      if (ws.getColumn(c) && ws.getColumn(c).hidden) continue;
      const subLabel = formatHeaderValue(getCellRawValue(ws.getRow(subHeaderRow).getCell(c)));
      const grpLabel = formatHeaderValue(getCellRawValue(ws.getRow(groupHeaderRow).getCell(c)));
      const combinedLower = `${grpLabel} ${subLabel}`.toLowerCase();
      if (
        combinedLower.includes('item pekerjaan') ||
        combinedLower.includes('uraian pekerjaan')
      ) {
        continue;
      }
      if (subLabel !== '' || grpLabel !== '') {
        timelineCols.push({
          col: c,
          label: subLabel || grpLabel,
          groupLabel: hasSubHeaderRow ? grpLabel : '',
        });
      }
    }

    if (timelineCols.length === 0) return null;

    // Propagate merged group labels across columns in groupHeaderRow
    const groupMergeMap = {};
    for (const m of merges) {
      if (m.startRow <= groupHeaderRow && m.endRow >= groupHeaderRow && m.endCol > m.startCol) {
        const val = formatHeaderValue(getCellRawValue(ws.getRow(m.startRow).getCell(m.startCol)));
        if (val) {
          for (let c = m.startCol; c <= m.endCol; c++) {
            groupMergeMap[c] = val;
          }
        }
      }
    }

    // Build contiguous month/period groups for the Gantt header
    const timelineGroups = [];
    timelineCols.forEach((tc, idx) => {
      const grp = groupMergeMap[tc.col] || tc.groupLabel || '';
      tc.groupLabel = grp;
      const last = timelineGroups[timelineGroups.length - 1];
      if (last && last.label === grp) {
        last.span++;
      } else {
        timelineGroups.push({ label: grp, startIdx: idx, span: 1 });
      }
    });

    // 5. Detect vertical merged milestone columns (DOCKING, START PEKERJAAN, FINISH, UNDOCKING)
    const timelineColToIdx = {};
    timelineCols.forEach((tc, idx) => {
      timelineColToIdx[tc.col] = idx;
    });

    const milestones = [];
    const milestoneCellSet = new Set();

    for (const m of merges) {
      if (
        m.startCol === m.endCol &&
        m.endRow - m.startRow >= 3 &&
        m.startRow >= dataStartRow - 1 &&
        m.startCol in timelineColToIdx
      ) {
        const topCell = ws.getRow(m.startRow).getCell(m.startCol);
        const rawText = getCellText(topCell);
        const cleanLabel = normalizeVerticalText(rawText);
        const fillColor = getCellFillColor(topCell);
        if (cleanLabel || fillColor) {
          const colIdx = timelineColToIdx[m.startCol];
          milestones.push({
            colIdx,
            col: m.startCol,
            label: cleanLabel || 'MILESTONE',
            dateLabel: `${timelineCols[colIdx].groupLabel ? timelineCols[colIdx].groupLabel + ' ' : ''}${timelineCols[colIdx].label}`.trim(),
            kind: classifyMilestone(cleanLabel, fillColor),
            color: fillColor || null,
          });
          for (let r = m.startRow; r <= m.endRow; r++) {
            milestoneCellSet.add(`${r}:${m.startCol}`);
          }
        }
      }
    }
    milestones.sort((a, b) => a.colIdx - b.colIdx);

    // 6. Parse task rows, categories, total row, notes, and footer metadata
    const items = [];
    let totalProgress = null;
    const notes = [];
    let footerStartRow = maxRow + 1;
    let consecutiveEmpty = 0;

    for (let r = dataStartRow; r <= maxRow; r++) {
      const row = ws.getRow(r);
      if (row.hidden) continue;
      const noTxt = getCellText(row.getCell(noCol));
      let taskTxt = getCellText(row.getCell(taskCol));
      if (!taskTxt && taskSpanEnd > taskSpanStart) {
        for (let c = taskSpanStart; c <= taskSpanEnd; c++) {
          if (c === taskCol) continue;
          const alt = getCellText(row.getCell(c));
          if (alt && !/^\d+(?:[.,]\d+)?$/.test(alt)) {
            taskTxt = alt;
            break;
          }
        }
      }
      const pctVal = pctCol !== -1 ? parsePercentage(row.getCell(pctCol)) : null;

      // Check for total row
      const rowCombinedLower = `${noTxt} ${taskTxt}`.toLowerCase();
      if (
        rowCombinedLower.includes('total presentase') ||
        rowCombinedLower.includes('total persentase') ||
        rowCombinedLower.includes('total progress')
      ) {
        if (pctVal !== null) totalProgress = pctVal;
        footerStartRow = r + 1;
        break;
      }

      // Check for Note row
      if (/^(note|catatan)\s*[:\-]/i.test(taskTxt) || /^(note|catatan)\s*[:\-]/i.test(noTxt)) {
        footerStartRow = r;
        break;
      }

      // Check if row has any shaded bars
      const activeIndices = [];
      let barColor = null;
      for (let i = 0; i < timelineCols.length; i++) {
        const colNum = timelineCols[i].col;
        if (milestoneCellSet.has(`${r}:${colNum}`)) continue;
        const cell = row.getCell(colNum);
        const fill = getCellFillColor(cell);
        const cellTxt = getCellText(cell);
        if (fill || /^[xX■█v✓]$/.test(cellTxt)) {
          activeIndices.push(i);
          if (!barColor && fill) barColor = fill;
        }
      }

      if (!noTxt && !taskTxt && activeIndices.length === 0 && pctVal === null) {
        consecutiveEmpty++;
        if (consecutiveEmpty >= 2 && items.length > 0) {
          footerStartRow = r;
          break;
        }
        continue;
      }
      consecutiveEmpty = 0;

      // Detect category/group row (e.g., "A." | "Bagian konstruksi")
      const isCategory =
        (/^[A-Z]\.?$/i.test(noTxt) && taskTxt && activeIndices.length === 0) ||
        (!noTxt && taskTxt && activeIndices.length === 0 && pctVal === null && row.getCell(taskCol).font && row.getCell(taskCol).font.bold);

      if (isCategory) {
        items.push({
          isCategory: true,
          no: noTxt,
          name: taskTxt,
          segments: [],
          progress: null,
        });
        continue;
      }

      if (!taskTxt && activeIndices.length === 0) continue;

      // Merge contiguous activeIndices into bar segments
      const segments = [];
      for (const idx of activeIndices) {
        const prev = segments[segments.length - 1];
        if (prev && prev.endIdx === idx - 1) {
          prev.endIdx = idx;
        } else {
          segments.push({ startIdx: idx, endIdx: idx, color: barColor });
        }
      }

      items.push({
        isCategory: false,
        no: noTxt,
        name: taskTxt,
        segments,
        progress: pctVal,
        barColor,
      });
    }

    // 7. Extract footer metadata (notes, reportDate, company, projectManager)
    let reportDate = '';
    let company = '';
    let projectManager = '';
    const footerLines = [];

    for (let r = Math.min(footerStartRow, maxRow); r <= maxRow; r++) {
      const row = ws.getRow(r);
      const rowTexts = [];
      for (let c = 1; c <= maxCol; c++) {
        const txt = getCellText(row.getCell(c));
        if (txt && !rowTexts.includes(txt)) {
          rowTexts.push(txt);
        }
      }
      if (rowTexts.length === 0) continue;
      const line = rowTexts.join(' ').trim();
      footerLines.push(line);

      if (/^(note|catatan)\s*[:\-]/i.test(line)) {
        notes.push(line.replace(/^(note|catatan)\s*[:\-]\s*/i, '').trim());
      } else if (!company && /\bPT\.?\s+/i.test(line)) {
        company = line;
      } else if (
        !reportDate &&
        /\b(januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|jan|feb|mar|apr|jun|jul|agu|sep|okt|nov|des)\s+\d{4}/i.test(line)
      ) {
        reportDate = line;
      }
    }

    // Find Kepala Proyek name
    const kpIndex = footerLines.findIndex((l) => /kepala\s*proyek/i.test(l));
    if (kpIndex > 0) {
      for (let i = kpIndex - 1; i >= 0; i--) {
        const cand = footerLines[i];
        if (cand && !/\bPT\.?\s+/i.test(cand) && !/\d{4}/.test(cand) && !/^(note|catatan)/i.test(cand)) {
          projectManager = cand;
          break;
        }
      }
    } else if (company) {
      const compIdx = footerLines.indexOf(company);
      if (compIdx !== -1 && compIdx + 1 < footerLines.length) {
        const cand = footerLines[compIdx + 1];
        if (cand && cand.length <= 40 && !/^(note|catatan)/i.test(cand)) {
          projectManager = cand;
        }
      }
    }

    // Determine project type & clean ship name
    const combinedTitle = `${mainHeader} ${subHeader} ${ws.name}`.toUpperCase();
    const hasPercentages = pctCol !== -1 || items.some((it) => !it.isCategory && it.progress !== null);
    const type = combinedTitle.includes('DOCKING') || hasPercentages ? 'docking' : 'pembangunan';

    let shipName = subHeader || ws.name;
    shipName = shipName
      .replace(/^(PEMBANGUNAN|DOCKING)\s+KAPAL\s+/i, '')
      .trim() || ws.name;

    // Compute progress stats
    const taskItems = items.filter((it) => !it.isCategory);
    const ratedTasks = taskItems.filter((it) => it.progress !== null);
    if (totalProgress === null && ratedTasks.length > 0) {
      totalProgress = Math.round(
        ratedTasks.reduce((sum, it) => sum + it.progress, 0) / ratedTasks.length
      );
    }

    return {
      id: `sheet-${ws.id || ws.name.replace(/\W+/g, '-').toLowerCase()}`,
      sheetName: ws.name,
      type,
      headerTitle: mainHeader,
      subtitle: subHeader || mainHeader,
      shipName,
      company: company || 'PT. Citra Bahari Shipyard',
      reportDate: reportDate || '',
      projectManager: projectManager || '',
      totalProgress,
      notes,
      timelineGroups,
      timelineCols,
      milestones,
      items,
      stats: {
        totalTasks: taskItems.length,
        completedTasks: ratedTasks.filter((it) => it.progress >= 100).length,
        inProgressTasks: ratedTasks.filter((it) => it.progress > 0 && it.progress < 100).length,
        hasPercentages,
      },
    };
  }

  async function parseExcelArrayBuffer(arrayBuffer, fileName) {
    if (typeof global.ExcelJS === 'undefined') {
      throw new Error('Library ExcelJS belum termuat. Pastikan file vendor/exceljs.min.js tersedia.');
    }

    const workbook = new global.ExcelJS.Workbook();
    await workbook.xlsx.load(arrayBuffer);

    const projects = [];
    workbook.eachSheet((ws) => {
      try {
        const parsed = parseWorksheet(ws);
        if (parsed && parsed.items.length > 0) {
          projects.push(parsed);
        }
      } catch (err) {
        console.warn(`Gagal memproses sheet "${ws.name}":`, err);
      }
    });

    if (projects.length === 0) {
      throw new Error(
        'Tidak ditemukan tabel jadwal/progress yang valid di file Excel ini. Pastikan tabel memiliki kolom "No." dan "Uraian/Item Pekerjaan".'
      );
    }

    const company = projects.find((p) => p.company)?.company || 'PT. Citra Bahari Shipyard';
    const reportDate = projects.find((p) => p.reportDate)?.reportDate || '';

    return {
      fileName: fileName || 'Progress Kapal.xlsx',
      source: 'excel',
      loadedAt: new Date().toISOString(),
      company,
      reportDate,
      projects,
    };
  }

  global.ShipExcelParser = {
    parseExcelArrayBuffer,
  };
})(window);
