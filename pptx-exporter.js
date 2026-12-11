/**
 * ShipDeck — Native PowerPoint (.pptx) Exporter powered by PptxGenJS
 * Generates editable 16:9 widescreen slides matching the user's exact slide order & theme.
 */
(function (global) {
  'use strict';

  const SLIDE_W = 13.333;
  const SLIDE_H = 7.5;
  const FONT = 'Calibri';

  function getPalette(theme) {
    if (theme === 'dark') {
      return {
        bg: '0E1626',
        surface: '141F33',
        surface2: '1A2740',
        border: '2A3B59',
        gridLine: '23324D',
        text: 'F8FAFC',
        textSec: 'CBD5E1',
        muted: '94A3B8',
        navy: '0B192C',
        accent: '38BDF8',
        accentSoft: '13314A',
        barDocking: '38BDF8',
        barBuild: '6366F1',
        done: '10B981',
        catBg: '182742',
        catText: '7DD3FC',
        msDockBg: '422D09',
        msDockText: 'FDE68A',
        msStartBg: '0D2D45',
        msStartText: 'BAE6FD',
        msFinishBg: '093829',
        msFinishText: 'A7F3D0',
        noteBg: '3B2706',
        noteBorder: 'F59E0B',
        noteText: 'FDE68A',
      };
    }
    return {
      bg: 'FFFFFF',
      surface: 'F8FAFC',
      surface2: 'F1F5F9',
      border: 'CBD5E1',
      gridLine: 'E2E8F0',
      text: '0F172A',
      textSec: '475569',
      muted: '64748B',
      navy: '0F2942',
      accent: '0284C7',
      accentSoft: 'E0F2FE',
      barDocking: '0284C7',
      barBuild: '1E3A5F',
      done: '059669',
      catBg: 'EEF4FA',
      catText: '0F2942',
      msDockBg: 'FEF3C7',
      msDockText: '92400E',
      msStartBg: 'E0F2FE',
      msStartText: '075985',
      msFinishBg: 'D1FAE5',
      msFinishText: '065F46',
      noteBg: 'FFFBEB',
      noteBorder: 'F59E0B',
      noteText: '78350F',
    };
  }

  function cleanHex(hex, fallback) {
    if (!hex) return fallback;
    return String(hex).replace(/^#/, '').toUpperCase().slice(0, 6) || fallback;
  }

  function formatDateSpan(project) {
    const cols = project.timelineCols;
    if (!cols || cols.length === 0) return '-';
    const first = cols[0];
    const last = cols[cols.length - 1];
    const s = first.groupLabel && first.groupLabel !== first.label ? `${first.groupLabel} ${first.label}` : first.label;
    const e = last.groupLabel && last.groupLabel !== last.label ? `${last.groupLabel} ${last.label}` : last.label;
    return `${s} – ${e}`;
  }

  function addAnnotationsToSlide(pptx, slide, annotations, P) {
    if (!annotations || annotations.length === 0) return;
    for (const item of annotations) {
      if (item.kind === 'text' && item.text) {
        const x = (item.xPct / 100) * SLIDE_W;
        const y = (item.yPct / 100) * SLIDE_H;
        slide.addText(item.text, {
          x: Math.min(SLIDE_W - 2.6, Math.max(0.2, x)),
          y: Math.min(SLIDE_H - 0.8, Math.max(0.2, y)),
          w: 2.4,
          h: 0.55,
          fontFace: FONT,
          fontSize: 10,
          bold: true,
          color: '0F172A',
          fill: { color: 'FFFBEB' },
          line: { color: cleanHex(item.color, 'EF4444'), width: 1.5 },
          rectRadius: 0.08,
          margin: 4,
          valign: 'middle',
        });
      } else if (item.kind === 'rect') {
        const x = (Math.min(item.x1, item.x2) / 1000) * SLIDE_W;
        const y = (Math.min(item.y1, item.y2) / 600) * SLIDE_H;
        const w = (Math.abs(item.x2 - item.x1) / 1000) * SLIDE_W;
        const h = (Math.abs(item.y2 - item.y1) / 600) * SLIDE_H;
        if (w > 0.05 && h > 0.05) {
          slide.addShape(pptx.ShapeType.rect, {
            x,
            y,
            w,
            h,
            fill: { color: cleanHex(item.color, 'EF4444'), transparency: 86 },
            line: { color: cleanHex(item.color, 'EF4444'), width: 1.5 },
          });
        }
      } else if (item.kind === 'arrow') {
        const x1 = (item.x1 / 1000) * SLIDE_W;
        const y1 = (item.y1 / 600) * SLIDE_H;
        const x2 = (item.x2 / 1000) * SLIDE_W;
        const y2 = (item.y2 / 600) * SLIDE_H;
        slide.addShape(pptx.ShapeType.line, {
          x: Math.min(x1, x2),
          y: Math.min(y1, y2),
          w: Math.max(0.02, Math.abs(x2 - x1)),
          h: Math.max(0.02, Math.abs(y2 - y1)),
          flipH: x2 < x1,
          flipV: y2 < y1,
          line: {
            color: cleanHex(item.color, 'EF4444'),
            width: 2,
            endArrowType: 'triangle',
          },
        });
      }
    }
  }

  function buildOverviewSlide(pptx, data, annotations, P) {
    const slide = pptx.addSlide();
    slide.background = { color: P.bg };

    const projects = data.projects || [];
    const dockingProjects = projects.filter((p) => p.type === 'docking');
    const buildProjects = projects.filter((p) => p.type !== 'docking');
    const totalTasks = projects.reduce((s, p) => s + (p.stats?.totalTasks || 0), 0);
    const ratedDocking = dockingProjects.filter((p) => p.totalProgress !== null && p.totalProgress !== undefined);
    const avgDocking =
      ratedDocking.length > 0
        ? Math.round(ratedDocking.reduce((s, p) => s + p.totalProgress, 0) / ratedDocking.length)
        : null;

    // Top Banner
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.4,
      y: 0.3,
      w: 12.53,
      h: 1.2,
      rectRadius: 0.08,
      fill: { color: P.navy },
      line: { type: 'none' },
    });

    slide.addText('LAPORAN PRESENTASI PROYEK', {
      x: 0.65,
      y: 0.42,
      w: 7,
      h: 0.22,
      fontFace: FONT,
      fontSize: 9.5,
      bold: true,
      color: '7DD3FC',
    });
    slide.addText(data.company || 'PT. Citra Bahari Shipyard', {
      x: 0.65,
      y: 0.64,
      w: 8.2,
      h: 0.44,
      fontFace: FONT,
      fontSize: 22,
      bold: true,
      color: 'FFFFFF',
    });
    slide.addText('Ringkasan Jadwal Pembangunan & Progress Docking Kapal', {
      x: 0.65,
      y: 1.08,
      w: 8.2,
      h: 0.28,
      fontFace: FONT,
      fontSize: 11.5,
      color: 'E2E8F0',
    });

    slide.addText(data.reportDate || 'Laporan Terbaru', {
      x: 9.2,
      y: 0.56,
      w: 3.45,
      h: 0.34,
      align: 'right',
      fontFace: FONT,
      fontSize: 11,
      bold: true,
      color: 'FFFFFF',
    });
    slide.addText(data.fileName || '', {
      x: 9.0,
      y: 0.94,
      w: 3.65,
      h: 0.28,
      align: 'right',
      fontFace: FONT,
      fontSize: 9.5,
      color: 'CBD5E1',
    });

    // 4 KPI Cards
    const kpis = [
      {
        label: 'TOTAL PROYEK KAPAL',
        val: String(projects.length),
        sub: `${buildProjects.length} Pembangunan · ${dockingProjects.length} Docking`,
        valColor: P.text,
      },
      {
        label: 'RATA-RATA PROGRESS DOCKING',
        val: avgDocking !== null ? `${avgDocking}%` : '-',
        sub: `Dari ${ratedDocking.length} kapal docking aktif`,
        valColor: P.accent,
      },
      {
        label: 'TOTAL ITEM PEKERJAAN',
        val: String(totalTasks),
        sub: `Tersebar di ${projects.length} sheet jadwal`,
        valColor: P.text,
      },
      {
        label: 'STATUS LAPORAN',
        val: 'Siap Presentasi',
        sub: 'Data terintegrasi dari Excel',
        valColor: P.done,
      },
    ];

    const kpiW = 2.98;
    const kpiGap = 0.203;
    kpis.forEach((k, i) => {
      const kx = 0.4 + i * (kpiW + kpiGap);
      slide.addShape(pptx.ShapeType.roundRect, {
        x: kx,
        y: 1.66,
        w: kpiW,
        h: 0.95,
        rectRadius: 0.08,
        fill: { color: P.surface },
        line: { color: P.border, width: 0.75 },
      });
      slide.addText(k.label, {
        x: kx + 0.14,
        y: 1.74,
        w: kpiW - 0.28,
        h: 0.2,
        fontFace: FONT,
        fontSize: 8,
        bold: true,
        color: P.muted,
      });
      slide.addText(k.val, {
        x: kx + 0.14,
        y: 1.95,
        w: kpiW - 0.28,
        h: 0.36,
        fontFace: FONT,
        fontSize: 18,
        bold: true,
        color: k.valColor,
      });
      slide.addText(k.sub, {
        x: kx + 0.14,
        y: 2.33,
        w: kpiW - 0.28,
        h: 0.2,
        fontFace: FONT,
        fontSize: 8.5,
        color: P.textSec,
      });
    });

    // Portfolio Grid
    slide.addText('DAFTAR PROYEK KAPAL', {
      x: 0.4,
      y: 2.74,
      w: 6,
      h: 0.22,
      fontFace: FONT,
      fontSize: 9,
      bold: true,
      color: P.muted,
    });

    if (projects.length > 0) {
      const cols = projects.length <= 4 ? 2 : projects.length <= 9 ? 3 : 4;
      const rows = Math.ceil(projects.length / cols);
      const gapX = 0.18;
      const gapY = 0.15;
      const gridTop = 3.0;
      const gridH = 4.18;
      const cardW = (12.53 - gapX * (cols - 1)) / cols;
      const cardH = Math.min(1.9, (gridH - gapY * (rows - 1)) / rows);

      projects.forEach((p, idx) => {
        const c = idx % cols;
        const r = Math.floor(idx / cols);
        const cx = 0.4 + c * (cardW + gapX);
        const cy = gridTop + r * (cardH + gapY);
        const isDocking = p.type === 'docking';
        const hasPct = p.totalProgress !== null && p.totalProgress !== undefined;

        slide.addShape(pptx.ShapeType.roundRect, {
          x: cx,
          y: cy,
          w: cardW,
          h: cardH,
          rectRadius: 0.08,
          fill: { color: P.surface },
          line: { color: P.border, width: 0.75 },
        });

        // Badge
        slide.addText(isDocking ? 'DOCKING' : 'PEMBANGUNAN', {
          x: cx + 0.12,
          y: cy + 0.1,
          w: 1.3,
          h: 0.2,
          fontFace: FONT,
          fontSize: 7.5,
          bold: true,
          color: isDocking ? P.accent : P.barBuild,
        });

        // Ship Name
        slide.addText(p.shipName, {
          x: cx + 0.12,
          y: cy + 0.3,
          w: cardW - 1.15,
          h: 0.32,
          fontFace: FONT,
          fontSize: cols >= 4 ? 11.5 : 13.5,
          bold: true,
          color: P.text,
          ellipsis: true,
        });

        // Right KPI
        slide.addText(hasPct ? `${p.totalProgress}%` : `${p.stats.totalTasks}`, {
          x: cx + cardW - 1.05,
          y: cy + 0.16,
          w: 0.93,
          h: 0.36,
          align: 'right',
          fontFace: FONT,
          fontSize: cols >= 4 ? 15 : 18,
          bold: true,
          color: hasPct && p.totalProgress >= 100 ? P.done : P.accent,
        });
        slide.addText(hasPct ? 'Progress' : 'Item', {
          x: cx + cardW - 1.05,
          y: cy + 0.5,
          w: 0.93,
          h: 0.18,
          align: 'right',
          fontFace: FONT,
          fontSize: 7.5,
          color: P.muted,
        });

        // Progress Bar
        const barY = cy + cardH - 0.44;
        const barW = cardW - 0.24;
        slide.addShape(pptx.ShapeType.roundRect, {
          x: cx + 0.12,
          y: barY,
          w: barW,
          h: 0.08,
          rectRadius: 0.04,
          fill: { color: P.surface2 },
          line: { type: 'none' },
        });
        const fillRatio = hasPct ? Math.max(0.04, Math.min(1, p.totalProgress / 100)) : 0.45;
        slide.addShape(pptx.ShapeType.roundRect, {
          x: cx + 0.12,
          y: barY,
          w: barW * fillRatio,
          h: 0.08,
          rectRadius: 0.04,
          fill: { color: isDocking ? P.barDocking : P.barBuild },
          line: { type: 'none' },
        });

        // Footer meta
        const metaText = p.projectManager
          ? `Kepala Proyek: ${p.projectManager}  ·  ${p.stats.totalTasks} Pekerjaan`
          : `${p.stats.totalTasks} Pekerjaan  ·  ${formatDateSpan(p)}`;
        slide.addText(metaText, {
          x: cx + 0.12,
          y: cy + cardH - 0.3,
          w: barW,
          h: 0.22,
          fontFace: FONT,
          fontSize: 8,
          color: P.textSec,
          ellipsis: true,
        });
      });
    }

    addAnnotationsToSlide(pptx, slide, annotations, P);
  }

  function buildShipSlides(pptx, project, annotations, P) {
    const MAX_ROWS_PER_SLIDE = 26;
    const allItems = project.items || [];
    const chunks = [];
    if (allItems.length <= MAX_ROWS_PER_SLIDE) {
      chunks.push(allItems);
    } else {
      for (let i = 0; i < allItems.length; i += MAX_ROWS_PER_SLIDE) {
        chunks.push(allItems.slice(i, i + MAX_ROWS_PER_SLIDE));
      }
    }

    chunks.forEach((itemsChunk, partIdx) => {
      const slide = pptx.addSlide();
      slide.background = { color: P.bg };

      const isDocking = project.type === 'docking';
      const showPct = project.stats.hasPercentages;
      const cols = project.timelineCols || [];
      const totalCols = Math.max(1, cols.length);
      const partSuffix = chunks.length > 1 ? ` (Bagian ${partIdx + 1}/${chunks.length})` : '';

      // Header Badge
      slide.addShape(pptx.ShapeType.roundRect, {
        x: 0.38,
        y: 0.24,
        w: 1.9,
        h: 0.24,
        rectRadius: 0.12,
        fill: { color: P.accentSoft },
        line: { type: 'none' },
      });
      slide.addText(isDocking ? 'PROGRESS DOCKING' : 'SCHEDULE PEMBANGUNAN', {
        x: 0.38,
        y: 0.24,
        w: 1.9,
        h: 0.24,
        align: 'center',
        valign: 'middle',
        fontFace: FONT,
        fontSize: 8,
        bold: true,
        color: P.accent,
      });

      if (project.reportDate) {
        slide.addText(project.reportDate, {
          x: 2.38,
          y: 0.24,
          w: 3.0,
          h: 0.24,
          valign: 'middle',
          fontFace: FONT,
          fontSize: 8.5,
          color: P.muted,
        });
      }

      // Ship Name & Subtitle
      slide.addText(`${project.shipName}${partSuffix}`, {
        x: 0.38,
        y: 0.49,
        w: 8.6,
        h: 0.38,
        fontFace: FONT,
        fontSize: 20,
        bold: true,
        color: P.text,
      });
      slide.addText(`${project.headerTitle} — ${project.subtitle}`, {
        x: 0.38,
        y: 0.86,
        w: 8.8,
        h: 0.2,
        fontFace: FONT,
        fontSize: 9,
        color: P.muted,
      });

      // Right KPI boxes
      const hasTotalPct = project.totalProgress !== null && project.totalProgress !== undefined;
      slide.addShape(pptx.ShapeType.roundRect, {
        x: 9.75,
        y: 0.28,
        w: 1.55,
        h: 0.72,
        rectRadius: 0.08,
        fill: { color: P.surface },
        line: { color: P.border, width: 0.75 },
      });
      slide.addText(hasTotalPct ? 'SELESAI 100%' : 'RENTANG JADWAL', {
        x: 9.8,
        y: 0.33,
        w: 1.45,
        h: 0.18,
        align: 'center',
        fontFace: FONT,
        fontSize: 7.5,
        bold: true,
        color: P.muted,
      });
      slide.addText(
        hasTotalPct ? `${project.stats.completedTasks}/${project.stats.totalTasks}` : formatDateSpan(project),
        {
          x: 9.8,
          y: 0.52,
          w: 1.45,
          h: 0.4,
          align: 'center',
          valign: 'middle',
          fontFace: FONT,
          fontSize: hasTotalPct ? 15 : 9.5,
          bold: true,
          color: P.text,
        }
      );

      slide.addShape(pptx.ShapeType.roundRect, {
        x: 11.42,
        y: 0.28,
        w: 1.53,
        h: 0.72,
        rectRadius: 0.08,
        fill: { color: P.navy },
        line: { type: 'none' },
      });
      slide.addText(hasTotalPct ? 'TOTAL PROGRESS' : 'TOTAL ITEM', {
        x: 11.45,
        y: 0.33,
        w: 1.47,
        h: 0.18,
        align: 'center',
        fontFace: FONT,
        fontSize: 7.5,
        bold: true,
        color: 'BAE6FD',
      });
      slide.addText(hasTotalPct ? `${project.totalProgress}%` : String(project.stats.totalTasks), {
        x: 11.45,
        y: 0.52,
        w: 1.47,
        h: 0.4,
        align: 'center',
        valign: 'middle',
        fontFace: FONT,
        fontSize: 16,
        bold: true,
        color: 'FFFFFF',
      });

      // Milestone Ribbon
      const milestones = project.milestones || [];
      let chartTop = 1.14;
      if (milestones.length > 0) {
        let mx = 0.38;
        milestones.forEach((m) => {
          const text = `● ${m.label} · ${m.dateLabel}`;
          const mw = Math.min(2.8, Math.max(1.5, text.length * 0.072 + 0.25));
          const bg =
            m.kind === 'start' ? P.msStartBg : m.kind === 'finish' ? P.msFinishBg : P.msDockBg;
          const fg =
            m.kind === 'start' ? P.msStartText : m.kind === 'finish' ? P.msFinishText : P.msDockText;
          if (mx + mw <= 12.95) {
            slide.addShape(pptx.ShapeType.roundRect, {
              x: mx,
              y: 1.12,
              w: mw,
              h: 0.26,
              rectRadius: 0.06,
              fill: { color: bg },
              line: { color: fg, width: 0.5 },
            });
            slide.addText(text, {
              x: mx + 0.04,
              y: 1.12,
              w: mw - 0.08,
              h: 0.26,
              align: 'center',
              valign: 'middle',
              fontFace: FONT,
              fontSize: 8,
              bold: true,
              color: fg,
            });
            mx += mw + 0.1;
          }
        });
        chartTop = 1.46;
      }

      // Gantt Chart Frame
      const hasNotes = project.notes && project.notes.length > 0;
      const chartBottom = hasNotes ? 6.66 : 6.96;
      const chartX = 0.38;
      const chartW = 12.57;
      const noW = 0.36;
      const taskW = totalCols >= 30 ? 2.75 : 3.25;
      const pctW = showPct ? 0.72 : 0;
      const tlX = chartX + noW + taskW;
      const tlW = chartW - noW - taskW - pctW;
      const colW = tlW / totalCols;

      const hasGroups = (project.timelineGroups || []).some((g) => g.label);
      const headerH = hasGroups ? 0.44 : 0.28;
      const bodyTop = chartTop + headerH;
      const bodyH = chartBottom - bodyTop;
      const rowH = Math.min(0.32, bodyH / Math.max(1, itemsChunk.length));
      const actualBodyH = rowH * itemsChunk.length;

      // Outer border
      slide.addShape(pptx.ShapeType.rect, {
        x: chartX,
        y: chartTop,
        w: chartW,
        h: headerH + actualBodyH,
        fill: { color: P.bg },
        line: { color: P.border, width: 0.75 },
      });

      // Header Background
      slide.addShape(pptx.ShapeType.rect, {
        x: chartX,
        y: chartTop,
        w: chartW,
        h: headerH,
        fill: { color: P.surface },
        line: { color: P.border, width: 0.5 },
      });

      // Fixed Header Labels
      slide.addText('NO', {
        x: chartX,
        y: chartTop,
        w: noW,
        h: headerH,
        align: 'center',
        valign: 'middle',
        fontFace: FONT,
        fontSize: 7.5,
        bold: true,
        color: P.textSec,
      });
      slide.addText('URAIAN PEKERJAAN', {
        x: chartX + noW + 0.06,
        y: chartTop,
        w: taskW - 0.1,
        h: headerH,
        valign: 'middle',
        fontFace: FONT,
        fontSize: 8,
        bold: true,
        color: P.textSec,
      });
      if (showPct) {
        slide.addText('PROG', {
          x: tlX + tlW,
          y: chartTop,
          w: pctW,
          h: headerH,
          align: 'center',
          valign: 'middle',
          fontFace: FONT,
          fontSize: 7.5,
          bold: true,
          color: P.textSec,
        });
      }

      // Group Headers (Months)
      if (hasGroups) {
        (project.timelineGroups || []).forEach((g) => {
          const gx = tlX + g.startIdx * colW;
          const gw = g.span * colW;
          slide.addShape(pptx.ShapeType.rect, {
            x: gx,
            y: chartTop,
            w: gw,
            h: headerH / 2,
            fill: { color: P.surface },
            line: { color: P.border, width: 0.5 },
          });
          slide.addText(g.label || '', {
            x: gx,
            y: chartTop,
            w: gw,
            h: headerH / 2,
            align: 'center',
            valign: 'middle',
            fontFace: FONT,
            fontSize: 8,
            bold: true,
            color: P.text,
          });
        });
      }

      // Day Headers & Vertical Milestone Bands
      const msByCol = {};
      milestones.forEach((m) => {
        msByCol[m.colIdx] = m;
      });
      const dayY = hasGroups ? chartTop + headerH / 2 : chartTop;
      const dayH = hasGroups ? headerH / 2 : headerH;
      const dayFontSize = totalCols >= 45 ? 5.5 : totalCols >= 30 ? 6.5 : 8;

      cols.forEach((c, idx) => {
        const cx = tlX + idx * colW;
        const ms = msByCol[idx];
        if (ms) {
          const msBg =
            ms.kind === 'start' ? P.msStartBg : ms.kind === 'finish' ? P.msFinishBg : P.msDockBg;
          slide.addShape(pptx.ShapeType.rect, {
            x: cx,
            y: dayY,
            w: colW,
            h: dayH + actualBodyH,
            fill: { color: msBg },
            line: { type: 'none' },
          });
        }
        // Subtle vertical grid line
        slide.addShape(pptx.ShapeType.line, {
          x: cx,
          y: dayY,
          w: 0,
          h: dayH + actualBodyH,
          line: { color: P.gridLine, width: 0.35 },
        });
        slide.addText(String(c.label), {
          x: cx,
          y: dayY,
          w: colW,
          h: dayH,
          align: 'center',
          valign: 'middle',
          fontFace: FONT,
          fontSize: dayFontSize,
          bold: !!ms,
          color: ms ? P.text : P.muted,
          margin: 0,
        });
      });

      // Render Rows & Gantt Bars
      const taskFontSize = rowH < 0.2 ? 7 : rowH < 0.25 ? 8 : 8.5;
      itemsChunk.forEach((item, rIdx) => {
        const ry = bodyTop + rIdx * rowH;

        // Horizontal divider
        slide.addShape(pptx.ShapeType.line, {
          x: chartX,
          y: ry + rowH,
          w: chartW,
          h: 0,
          line: { color: P.gridLine, width: 0.35 },
        });

        if (item.isCategory) {
          slide.addShape(pptx.ShapeType.rect, {
            x: chartX,
            y: ry,
            w: chartW,
            h: rowH,
            fill: { color: P.catBg },
            line: { type: 'none' },
          });
          slide.addText(`${item.no} ${item.name}`, {
            x: chartX + 0.08,
            y: ry,
            w: chartW - 0.16,
            h: rowH,
            valign: 'middle',
            fontFace: FONT,
            fontSize: taskFontSize,
            bold: true,
            color: P.catText,
          });
          return;
        }

        // No & Task Name
        slide.addText(String(item.no || ''), {
          x: chartX,
          y: ry,
          w: noW,
          h: rowH,
          align: 'center',
          valign: 'middle',
          fontFace: FONT,
          fontSize: taskFontSize - 0.5,
          color: P.muted,
          margin: 0,
        });
        slide.addText(String(item.name || ''), {
          x: chartX + noW + 0.05,
          y: ry,
          w: taskW - 0.08,
          h: rowH,
          valign: 'middle',
          fontFace: FONT,
          fontSize: taskFontSize,
          color: P.text,
          margin: 0,
          ellipsis: true,
        });

        // Gantt Bars
        const barH = Math.max(0.09, rowH * 0.6);
        const barY = ry + (rowH - barH) / 2;
        const barColor =
          item.progress !== null && item.progress >= 100
            ? P.done
            : isDocking
            ? P.barDocking
            : P.barBuild;

        (item.segments || []).forEach((seg) => {
          const bx = tlX + seg.startIdx * colW + 0.01;
          const bw = Math.max(0.05, (seg.endIdx - seg.startIdx + 1) * colW - 0.02);
          slide.addShape(pptx.ShapeType.roundRect, {
            x: bx,
            y: barY,
            w: bw,
            h: barH,
            rectRadius: 0.04,
            fill: { color: barColor },
            line: { type: 'none' },
          });
        });

        // Percentage
        if (showPct) {
          const hasP = item.progress !== null && item.progress !== undefined;
          const pColor = !hasP
            ? P.muted
            : item.progress >= 100
            ? P.done
            : item.progress >= 75
            ? P.accent
            : 'D97706';
          slide.addText(hasP ? `${item.progress}%` : '—', {
            x: tlX + tlW,
            y: ry,
            w: pctW,
            h: rowH,
            align: 'center',
            valign: 'middle',
            fontFace: FONT,
            fontSize: taskFontSize,
            bold: true,
            color: pColor,
            margin: 0,
          });
        }
      });

      // Footer & Notes
      if (hasNotes) {
        slide.addShape(pptx.ShapeType.roundRect, {
          x: 0.38,
          y: 6.76,
          w: 8.6,
          h: 0.48,
          rectRadius: 0.06,
          fill: { color: P.noteBg },
          line: { color: P.noteBorder, width: 0.75 },
        });
        slide.addText(`Catatan: ${project.notes.join(' | ')}`, {
          x: 0.48,
          y: 6.78,
          w: 8.4,
          h: 0.44,
          valign: 'middle',
          fontFace: FONT,
          fontSize: 8.5,
          bold: true,
          color: P.noteText,
        });
      }

      const signOff = project.projectManager
        ? `${project.company}  ·  Kepala Proyek: ${project.projectManager}`
        : project.company;
      slide.addText(signOff, {
        x: 8.95,
        y: 6.96,
        w: 4.0,
        h: 0.28,
        align: 'right',
        valign: 'middle',
        fontFace: FONT,
        fontSize: 8.5,
        bold: true,
        color: P.muted,
      });

      if (partIdx === 0) {
        addAnnotationsToSlide(pptx, slide, annotations, P);
      }
    });
  }

  function buildMediaSlide(pptx, item, company, annotations, P) {
    const slide = pptx.addSlide();
    slide.background = { color: P.bg };

    const isPdf = item.kind === 'pdf';

    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.4,
      y: 0.28,
      w: 1.75,
      h: 0.24,
      rectRadius: 0.12,
      fill: { color: isPdf ? 'FEE2E2' : 'D1FAE5' },
      line: { type: 'none' },
    });
    slide.addText(isPdf ? 'DOKUMEN PDF' : 'FOTO DOKUMENTASI', {
      x: 0.4,
      y: 0.28,
      w: 1.75,
      h: 0.24,
      align: 'center',
      valign: 'middle',
      fontFace: FONT,
      fontSize: 8,
      bold: true,
      color: isPdf ? 'DC2626' : '059669',
    });

    if (item.pageBadge) {
      slide.addText(item.pageBadge, {
        x: 2.25,
        y: 0.28,
        w: 2.5,
        h: 0.24,
        valign: 'middle',
        fontFace: FONT,
        fontSize: 8.5,
        color: P.muted,
      });
    }

    slide.addText(item.title || 'Lampiran', {
      x: 0.4,
      y: 0.54,
      w: 12.5,
      h: 0.4,
      fontFace: FONT,
      fontSize: 20,
      bold: true,
      color: P.text,
    });
    if (item.subtitle) {
      slide.addText(item.subtitle, {
        x: 0.4,
        y: 0.94,
        w: 12.5,
        h: 0.24,
        fontFace: FONT,
        fontSize: 10,
        color: P.muted,
      });
    }

    const contentTop = item.subtitle ? 1.26 : 1.04;
    const contentH = 5.76 - (item.subtitle ? 0.22 : 0);

    if (isPdf && item.imageDataUrl) {
      slide.addImage({
        data: item.imageDataUrl,
        x: 0.5,
        y: contentTop,
        w: 12.33,
        h: contentH,
        sizing: { type: 'contain', w: 12.33, h: contentH },
      });
    } else if (item.photos && item.photos.length > 0) {
      const photos = item.photos;
      const count = photos.length;
      const cols = count === 1 ? 1 : 2;
      const rows = count <= 2 ? 1 : 2;
      const gap = 0.22;
      const cellW = (12.53 - gap * (cols - 1)) / cols;
      const cellH = (contentH - gap * (rows - 1)) / rows;

      photos.forEach((ph, idx) => {
        const c = idx % cols;
        const r = Math.floor(idx / cols);
        const cx = 0.4 + c * (cellW + gap);
        const cy = contentTop + r * (cellH + gap);
        const capH = ph.caption ? 0.34 : 0;
        const imgH = cellH - capH;

        slide.addShape(pptx.ShapeType.roundRect, {
          x: cx,
          y: cy,
          w: cellW,
          h: cellH,
          rectRadius: 0.08,
          fill: { color: P.surface },
          line: { color: P.border, width: 0.75 },
        });

        slide.addImage({
          data: ph.dataUrl,
          x: cx + 0.06,
          y: cy + 0.06,
          w: cellW - 0.12,
          h: imgH - 0.12,
          sizing: { type: 'contain', w: cellW - 0.12, h: imgH - 0.12 },
        });

        if (ph.caption) {
          slide.addText(ph.caption, {
            x: cx + 0.08,
            y: cy + imgH,
            w: cellW - 0.16,
            h: capH,
            align: 'center',
            valign: 'middle',
            fontFace: FONT,
            fontSize: 10,
            bold: true,
            color: P.text,
          });
        }
      });
    }

    slide.addText(company || 'PT. Citra Bahari Shipyard', {
      x: 8.95,
      y: 7.05,
      w: 4.0,
      h: 0.25,
      align: 'right',
      fontFace: FONT,
      fontSize: 8.5,
      bold: true,
      color: P.muted,
    });

    addAnnotationsToSlide(pptx, slide, annotations, P);
  }

  async function exportPresentationToPptx(state) {
    if (typeof global.PptxGenJS === 'undefined') {
      throw new Error('Library PptxGenJS belum termuat. Pastikan file vendor/pptxgen.bundle.js tersedia.');
    }

    const theme = document.documentElement.getAttribute('data-theme') || 'light';
    const P = getPalette(theme);
    const pptx = new global.PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    pptx.author = state.data?.company || 'PT. Citra Bahari Shipyard';
    pptx.company = state.data?.company || 'PT. Citra Bahari Shipyard';
    pptx.title = state.data?.fileName || 'Presentasi Progress Kapal';

    // Slide 1: Overview
    buildOverviewSlide(pptx, state.data, state.annotations?.overview || [], P);

    // Slides 2..N in exact user-ordered sequence
    for (const item of state.slides || []) {
      const annos = state.annotations?.[item.id] || [];
      if (item.kind === 'ship') {
        buildShipSlides(pptx, item.project, annos, P);
      } else {
        buildMediaSlide(pptx, item, state.data?.company, annos, P);
      }
    }

    const safeBase = (state.data?.fileName || 'Presentasi-Progress-Kapal')
      .replace(/\.xlsx$/i, '')
      .replace(/[^\w\s-]+/g, '')
      .trim()
      .replace(/\s+/g, '-') || 'Presentasi-Progress-Kapal';

    await pptx.writeFile({ fileName: `${safeBase}.pptx` });
  }

  global.ShipPptxExporter = {
    exportPresentationToPptx,
  };
})(window);
