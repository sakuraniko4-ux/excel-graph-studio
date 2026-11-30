// Vector SVG Chart Renderer & High-Res PNG/SVG Exporter
window.GraphStudio = window.GraphStudio || {};

(() => {
  const SVG_NS = 'http://www.w3.org/2000/svg';

  const RATIO_SIZES = {
    '16:10': { w: 960, h: 600 },
    '16:9': { w: 1024, h: 576 },
    '4:3': { w: 880, h: 660 },
    '1:1': { w: 720, h: 720 },
  };

  function el(tag, attrs = {}, text = null) {
    const node = document.createElementNS(SVG_NS, tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (v !== null && v !== undefined) {
        node.setAttribute(k, String(v));
      }
    }
    if (text !== null) node.textContent = text;
    return node;
  }

  function niceNumber(range, round) {
    if (range <= 0 || !Number.isFinite(range)) return 1;
    const exponent = Math.floor(Math.log10(range));
    const fraction = range / Math.pow(10, exponent);
    let niceFraction;
    if (round) {
      if (fraction < 1.5) niceFraction = 1;
      else if (fraction < 3) niceFraction = 2;
      else if (fraction < 7) niceFraction = 5;
      else niceFraction = 10;
    } else {
      if (fraction <= 1) niceFraction = 1;
      else if (fraction <= 2) niceFraction = 2;
      else if (fraction <= 5) niceFraction = 5;
      else niceFraction = 10;
    }
    return niceFraction * Math.pow(10, exponent);
  }

  function formatTick(val, step) {
    if (Math.abs(val) < 1e-12) return '0';
    const abs = Math.abs(val);
    if (abs >= 1e6 || (abs > 0 && abs < 1e-4)) {
      return val.toExponential(2);
    }
    const decimals = step > 0 && step < 1 ? Math.min(6, Math.max(0, Math.ceil(-Math.log10(step)) + 1)) : 4;
    return String(Number(val.toFixed(decimals)));
  }

  function computeAxisScale(dataMin, dataMax, fixedMin, fixedMax, fixedStep, maxTicks = 8) {
    let min = fixedMin !== null ? fixedMin : dataMin;
    let max = fixedMax !== null ? fixedMax : dataMax;

    if (!Number.isFinite(min) || !Number.isFinite(max)) {
      min = 0;
      max = 10;
    }

    if (fixedMin !== null && fixedMax !== null && fixedMin >= fixedMax) {
      return { error: '最小値 (Min) は最大値 (Max) より小さい値を指定してください。' };
    }

    if (min === max) {
      const pad = min === 0 ? 1 : Math.abs(min) * 0.1;
      if (fixedMin === null) min -= pad;
      if (fixedMax === null) max += pad;
    } else if (fixedMin === null && fixedMax === null) {
      // Slight 3% breathing room when both are auto
      const span = max - min;
      min -= span * 0.03;
      max += span * 0.03;
    } else if (fixedMin !== null && max <= fixedMin) {
      max = fixedMin + 1;
    } else if (fixedMax !== null && min >= fixedMax) {
      min = fixedMax - 1;
    }

    const span = max - min;
    let step;
    if (fixedStep !== null && fixedStep > 0) {
      step = fixedStep;
      // Cap tick count to keep rendering responsive
      if (span / step > 45) {
        step = niceNumber(span / maxTicks, true);
      }
    } else {
      const niceRange = niceNumber(span, false);
      step = niceNumber(niceRange / (maxTicks - 1), true);
    }

    if (fixedMin === null && fixedMax === null) {
      min = Math.floor(min / step) * step;
      max = Math.ceil(max / step) * step;
    }

    const ticks = [];
    const startTick = Math.ceil((min - step * 1e-9) / step) * step;
    for (let v = startTick; v <= max + step * 1e-6 && ticks.length < 60; v += step) {
      const clean = Math.abs(v) < step * 1e-9 ? 0 : Number(v.toPrecision(12));
      if (clean >= min - step * 1e-7 && clean <= max + step * 1e-7) {
        ticks.push(clean);
      }
    }

    return { min, max, step, ticks, error: null };
  }

  function dashArrayFor(style, width) {
    if (style === 'dashed') return `${Math.max(6, width * 3)},${Math.max(4, width * 2)}`;
    if (style === 'dotted') return `${Math.max(1.5, width * 0.8)},${Math.max(4, width * 2.2)}`;
    return null;
  }

  function drawMarker(parent, shape, cx, cy, r, color) {
    if (shape === 'circle') {
      parent.appendChild(el('circle', { cx, cy, r, fill: color, stroke: '#ffffff', 'stroke-width': 1.2 }));
    } else if (shape === 'square') {
      parent.appendChild(
        el('rect', {
          x: cx - r,
          y: cy - r,
          width: r * 2,
          height: r * 2,
          fill: color,
          stroke: '#ffffff',
          'stroke-width': 1.2,
        })
      );
    } else if (shape === 'triangle') {
      const h = r * 1.15;
      const pts = `${cx},${cy - h * 1.15} ${cx - h},${cy + h * 0.85} ${cx + h},${cy + h * 0.85}`;
      parent.appendChild(el('polygon', { points: pts, fill: color, stroke: '#ffffff', 'stroke-width': 1.2 }));
    }
  }

  function drawLegendItem(group, x, y, series, fontSize) {
    const lineAttrs = {
      x1: x,
      y1: y,
      x2: x + 24,
      y2: y,
      stroke: series.color,
      'stroke-width': Math.min(6, Math.max(1.5, series.lineWidth)),
      'stroke-linecap': 'round',
    };
    const dash = dashArrayFor(series.lineStyle, series.lineWidth);
    if (dash) lineAttrs['stroke-dasharray'] = dash;
    if (series.showLine) {
      group.appendChild(el('line', lineAttrs));
    }
    if (series.marker !== 'none') {
      drawMarker(group, series.marker, x + 12, y, Math.max(3.5, Math.min(5.5, series.lineWidth * 0.9 + 2)), series.color);
    }
    group.appendChild(
      el(
        'text',
        {
          x: x + 31,
          y: y + 4,
          'font-size': fontSize,
          'font-weight': '600',
          fill: '#1e293b',
        },
        series.label
      )
    );
  }

  function renderChart(container, tooltipEl, config) {
    const {
      seriesData, // [{ id, label, color, lineWidth, lineStyle, marker, showLine, points: [{x, y, rawX, rawY}] }]
      chartType,
      title,
      xAxis, // { label, min, max, step, grid, tickLabels }
      yAxis, // { label, min, max, step, grid, tickLabels }
      legendPos,
      aspectRatio,
      fontScale,
      bgColor,
    } = config;

    const dims = RATIO_SIZES[aspectRatio] || RATIO_SIZES['16:10'];
    const W = dims.w;
    const H = dims.h;

    const visibleSeries = seriesData.filter((s) => s.visible && s.points.length > 0);
    if (visibleSeries.length === 0) {
      container.innerHTML = `
        <div class="chart-placeholder">
          <div class="placeholder-icon">📈</div>
          <h3>表示できるデータがありません</h3>
          <p>系列を追加するか、数値データが含まれる列を選択してください。</p>
        </div>`;
      tooltipEl.hidden = true;
      return { error: null, svg: null, summary: 'データなし' };
    }

    // Determine data bounds
    let rawXMin = Infinity;
    let rawXMax = -Infinity;
    let rawYMin = Infinity;
    let rawYMax = -Infinity;
    let categoryLabels = [];

    if (chartType === 'category-line') {
      categoryLabels = visibleSeries[0].points.map((pt) => String(pt.rawX));
      const maxLen = Math.max(...visibleSeries.map((s) => s.points.length));
      rawXMin = 0;
      rawXMax = Math.max(1, maxLen - 1);
    } else {
      for (const s of visibleSeries) {
        for (const pt of s.points) {
          if (pt.x < rawXMin) rawXMin = pt.x;
          if (pt.x > rawXMax) rawXMax = pt.x;
        }
      }
    }

    for (const s of visibleSeries) {
      for (const pt of s.points) {
        if (pt.y < rawYMin) rawYMin = pt.y;
        if (pt.y > rawYMax) rawYMax = pt.y;
      }
    }

    const autoCatStep = Math.max(1, Math.ceil(categoryLabels.length / 10));
    const xScaleInfo =
      chartType === 'category-line'
        ? computeAxisScale(
            rawXMin,
            rawXMax,
            xAxis.min,
            xAxis.max,
            xAxis.step !== null ? xAxis.step : autoCatStep,
            Math.min(12, Math.max(2, categoryLabels.length))
          )
        : computeAxisScale(rawXMin, rawXMax, xAxis.min, xAxis.max, xAxis.step, 8);

    if (xScaleInfo.error) {
      return { error: `X軸: ${xScaleInfo.error}`, svg: null, summary: '' };
    }

    const yScaleInfo = computeAxisScale(rawYMin, rawYMax, yAxis.min, yAxis.max, yAxis.step, 7);
    if (yScaleInfo.error) {
      return { error: `Y軸: ${yScaleInfo.error}`, svg: null, summary: '' };
    }

    // Layout margins
    const baseFont = 12 * fontScale;
    const titleFont = 18 * fontScale;
    const axisLabelFont = 13.5 * fontScale;
    const legendFont = 12 * fontScale;

    let padTop = title ? 44 + titleFont * 0.7 : 26;
    const xTickLabelSpace = xAxis.tickLabels !== false ? baseFont * 1.6 : 0;
    const yTickLabelSpace = yAxis.tickLabels !== false ? baseFont * 1.5 : 0;
    let padBottom = (xAxis.label ? 48 + axisLabelFont * 0.6 : 26) + xTickLabelSpace;
    let padLeft = (yAxis.label ? 62 + axisLabelFont * 0.9 : 28) + yTickLabelSpace;
    let padRight = 28;

    const showLegend = legendPos !== 'none' && visibleSeries.length > 0;
    let legendRows = 1;
    let legendCols = 1;
    let maxLegendLabelWidth = 0;

    if (showLegend) {
      for (const s of visibleSeries) {
        maxLegendLabelWidth = Math.max(maxLegendLabelWidth, s.label.length * legendFont * 0.78 + 46);
      }
      if (legendPos === 'top' || legendPos === 'bottom') {
        const availW = W - padLeft - padRight;
        legendCols = Math.max(1, Math.floor(availW / Math.max(120, maxLegendLabelWidth)));
        legendRows = Math.ceil(visibleSeries.length / legendCols);
        const legendH = legendRows * (legendFont + 10) + 12;
        if (legendPos === 'top') padTop += legendH;
        else padBottom += legendH;
      } else if (legendPos === 'right') {
        padRight = Math.min(240, Math.max(135, maxLegendLabelWidth + 24));
      }
    }

    const plotX = padLeft;
    const plotY = padTop;
    const plotW = Math.max(120, W - padLeft - padRight);
    const plotH = Math.max(120, H - padTop - padBottom);

    const mapX = (xVal) => plotX + ((xVal - xScaleInfo.min) / (xScaleInfo.max - xScaleInfo.min)) * plotW;
    const mapY = (yVal) => plotY + plotH - ((yVal - yScaleInfo.min) / (yScaleInfo.max - yScaleInfo.min)) * plotH;

    const svg = el('svg', {
      xmlns: SVG_NS,
      viewBox: `0 0 ${W} ${H}`,
      width: W,
      height: H,
      style: 'font-family: "Segoe UI", "Hiragino Kaku Gothic ProN", "Yu Gothic UI", sans-serif;',
    });

    // Background
    if (bgColor !== 'transparent') {
      svg.appendChild(el('rect', { x: 0, y: 0, width: W, height: H, fill: bgColor }));
    }

    // Clip path for plot area
    const clipId = `plot-clip-${Math.random().toString(36).slice(2, 8)}`;
    const defs = el('defs');
    const clipPath = el('clipPath', { id: clipId });
    clipPath.appendChild(el('rect', { x: plotX, y: plotY, width: plotW, height: plotH }));
    defs.appendChild(clipPath);
    svg.appendChild(defs);

    // Title
    if (title) {
      svg.appendChild(
        el(
          'text',
          {
            x: plotX + plotW / 2,
            y: 26 + titleFont * 0.4,
            'text-anchor': 'middle',
            'font-size': titleFont,
            'font-weight': '700',
            fill: '#0f172a',
          },
          title
        )
      );
    }

    // Gridlines & Ticks
    const gridGroup = el('g');
    const axisGroup = el('g');

    // X ticks
    for (const tx of xScaleInfo.ticks) {
      const px = mapX(tx);
      if (px < plotX - 0.5 || px > plotX + plotW + 0.5) continue;

      if (xAxis.grid) {
        gridGroup.appendChild(
          el('line', {
            x1: px,
            y1: plotY,
            x2: px,
            y2: plotY + plotH,
            stroke: '#e2e8f0',
            'stroke-width': 1,
          })
        );
      }

      axisGroup.appendChild(
        el('line', {
          x1: px,
          y1: plotY + plotH,
          x2: px,
          y2: plotY + plotH + 5,
          stroke: '#334155',
          'stroke-width': 1.2,
        })
      );

      let tickText = formatTick(tx, xScaleInfo.step);
      if (chartType === 'category-line') {
        const idx = Math.round(tx);
        if (Math.abs(tx - idx) > 0.01 || idx < 0 || idx >= categoryLabels.length) continue;
        tickText = categoryLabels[idx];
      }

      if (xAxis.tickLabels !== false) {
        axisGroup.appendChild(
          el(
            'text',
            {
              x: px,
              y: plotY + plotH + 9 + baseFont,
              'text-anchor': 'middle',
              'font-size': baseFont,
              fill: '#334155',
            },
            tickText
          )
        );
      }
    }

    // Y ticks
    for (const ty of yScaleInfo.ticks) {
      const py = mapY(ty);
      if (py < plotY - 0.5 || py > plotY + plotH + 0.5) continue;

      if (yAxis.grid) {
        gridGroup.appendChild(
          el('line', {
            x1: plotX,
            y1: py,
            x2: plotX + plotW,
            y2: py,
            stroke: '#e2e8f0',
            'stroke-width': 1,
          })
        );
      }

      axisGroup.appendChild(
        el('line', {
          x1: plotX - 5,
          y1: py,
          x2: plotX,
          y2: py,
          stroke: '#334155',
          'stroke-width': 1.2,
        })
      );

      if (yAxis.tickLabels !== false) {
        axisGroup.appendChild(
          el(
            'text',
            {
              x: plotX - 9,
              y: py + baseFont * 0.35,
              'text-anchor': 'end',
              'font-size': baseFont,
              fill: '#334155',
            },
            formatTick(ty, yScaleInfo.step)
          )
        );
      }
    }

    svg.appendChild(gridGroup);

    // Plot border box
    svg.appendChild(
      el('rect', {
        x: plotX,
        y: plotY,
        width: plotW,
        height: plotH,
        fill: 'none',
        stroke: '#334155',
        'stroke-width': 1.5,
      })
    );
    svg.appendChild(axisGroup);

    // Axis Labels
    if (xAxis.label) {
      svg.appendChild(
        el(
          'text',
          {
            x: plotX + plotW / 2,
            y: plotY + plotH + baseFont + 30 + axisLabelFont * 0.4,
            'text-anchor': 'middle',
            'font-size': axisLabelFont,
            'font-weight': '700',
            fill: '#0f172a',
          },
          xAxis.label
        )
      );
    }

    if (yAxis.label) {
      const lx = Math.max(18, 16 + axisLabelFont * 0.5);
      const ly = plotY + plotH / 2;
      svg.appendChild(
        el(
          'text',
          {
            x: lx,
            y: ly,
            'text-anchor': 'middle',
            'font-size': axisLabelFont,
            'font-weight': '700',
            fill: '#0f172a',
            transform: `rotate(-90 ${lx} ${ly})`,
          },
          yAxis.label
        )
      );
    }

    // Plot data series (clipped)
    const dataGroup = el('g', { 'clip-path': `url(#${clipId})` });
    const screenPoints = [];

    for (const s of visibleSeries) {
      const coords = s.points.map((pt) => ({
        sx: mapX(pt.x),
        sy: mapY(pt.y),
        rawX: pt.rawX,
        rawY: pt.y,
        series: s,
      }));

      if (s.showLine && coords.length >= 2) {
        const d = coords.map((c, idx) => `${idx === 0 ? 'M' : 'L'}${c.sx.toFixed(2)},${c.sy.toFixed(2)}`).join(' ');
        const pathAttrs = {
          d,
          fill: 'none',
          stroke: s.color,
          'stroke-width': s.lineWidth,
          'stroke-linecap': 'round',
          'stroke-linejoin': 'round',
        };
        const dash = dashArrayFor(s.lineStyle, s.lineWidth);
        if (dash) pathAttrs['stroke-dasharray'] = dash;
        dataGroup.appendChild(el('path', pathAttrs));
      }

      if (s.marker !== 'none') {
        const radius = Math.max(3, Math.min(7, s.lineWidth * 0.8 + 2.2));
        for (const c of coords) {
          drawMarker(dataGroup, s.marker, c.sx, c.sy, radius, s.color);
          screenPoints.push(c);
        }
      } else {
        for (const c of coords) screenPoints.push(c);
      }
    }

    svg.appendChild(dataGroup);

    // Legend
    if (showLegend) {
      const legendGroup = el('g', {
        'data-role': 'legend',
        'data-legend-pos': legendPos,
      });

      if (legendPos === 'custom') {
        // Persisted custom coordinates are supplied through config.legendCustom.
        const c = config.legendCustom || {};
        const cx = Number.isFinite(Number(c.x)) ? Number(c.x) : plotX + plotW - 180;
        const cy = Number.isFinite(Number(c.y)) ? Number(c.y) : plotY + 12;
        const boxW = Math.min(plotW * 0.55, Math.max(130, maxLegendLabelWidth + 14));
        const boxH = visibleSeries.length * (legendFont + 10) + 14;

        legendGroup.setAttribute('transform', `translate(${cx} ${cy})`);
        legendGroup.setAttribute('data-custom-x', String(cx));
        legendGroup.setAttribute('data-custom-y', String(cy));

        legendGroup.appendChild(el('rect', {
          x: 0, y: 0, width: boxW, height: boxH, rx: 6,
          fill: '#ffffff', 'fill-opacity': '0.92',
          stroke: '#cbd5e1', 'stroke-width': 1
        }));

        visibleSeries.forEach((s, idx) => {
          drawLegendItem(
            legendGroup,
            10,
            15 + idx * (legendFont + 10),
            s,
            legendFont
          );
        });
      } else if (legendPos === 'top' || legendPos === 'bottom') {
        const itemW = Math.max(130, (plotW / legendCols));
        const startY =
          legendPos === 'top'
            ? (title ? 34 + titleFont * 0.8 : 16)
            : plotY + plotH + baseFont + (xAxis.label ? 44 + axisLabelFont * 0.6 : 26);

        visibleSeries.forEach((s, idx) => {
          const col = idx % legendCols;
          const row = Math.floor(idx / legendCols);
          drawLegendItem(legendGroup, plotX + col * itemW, startY + row * (legendFont + 10) + 6, s, legendFont);
        });
      } else if (legendPos === 'right') {
        const lx = plotX + plotW + 16;
        const ly = plotY + 12;
        visibleSeries.forEach((s, idx) => {
          drawLegendItem(legendGroup, lx, ly + idx * (legendFont + 12), s, legendFont);
        });
      } else if (legendPos === 'inside-tr') {
        const boxW = Math.min(plotW * 0.5, Math.max(130, maxLegendLabelWidth + 14));
        const boxH = visibleSeries.length * (legendFont + 10) + 14;
        const bx = plotX + plotW - boxW - 12;
        const by = plotY + 12;
        legendGroup.appendChild(
          el('rect', {
            x: bx,
            y: by,
            width: boxW,
            height: boxH,
            rx: 6,
            fill: '#ffffff',
            'fill-opacity': '0.92',
            stroke: '#cbd5e1',
            'stroke-width': 1,
          })
        );
        visibleSeries.forEach((s, idx) => {
          drawLegendItem(legendGroup, bx + 10, by + 15 + idx * (legendFont + 10), s, legendFont);
        });
      }
      svg.appendChild(legendGroup);

      // Pointer drag for custom legend placement.
      if (legendPos === 'custom') {
        let dragging = false;
        let startX = 0;
        let startY = 0;
        let originX = Number(legendGroup.getAttribute('data-custom-x')) || 0;
        let originY = Number(legendGroup.getAttribute('data-custom-y')) || 0;

        const toSvgPoint = (ev) => {
          const rect = svg.getBoundingClientRect();
          return {
            x: ((ev.clientX - rect.left) / rect.width) * W,
            y: ((ev.clientY - rect.top) / rect.height) * H,
          };
        };

        legendGroup.addEventListener('pointerdown', (ev) => {
          dragging = true;
          legendGroup.classList.add('is-dragging');
          const p = toSvgPoint(ev);
          startX = p.x;
          startY = p.y;
          originX = Number(legendGroup.getAttribute('data-custom-x')) || 0;
          originY = Number(legendGroup.getAttribute('data-custom-y')) || 0;
          legendGroup.setPointerCapture?.(ev.pointerId);
          ev.preventDefault();
          ev.stopPropagation();
        });

        legendGroup.addEventListener('pointermove', (ev) => {
          if (!dragging) return;
          const p = toSvgPoint(ev);
          const nx = Math.max(0, Math.min(W - 40, originX + p.x - startX));
          const ny = Math.max(0, Math.min(H - 40, originY + p.y - startY));
          legendGroup.setAttribute('transform', `translate(${nx} ${ny})`);
          legendGroup.setAttribute('data-custom-x', String(nx));
          legendGroup.setAttribute('data-custom-y', String(ny));
          window.dispatchEvent(new CustomEvent('graphstudio:legend-drag', {
            detail: { x: nx, y: ny }
          }));
        });

        const finishDrag = (ev) => {
          if (!dragging) return;
          dragging = false;
          legendGroup.classList.remove('is-dragging');
          try { legendGroup.releasePointerCapture?.(ev.pointerId); } catch {}
          const x = Number(legendGroup.getAttribute('data-custom-x')) || 0;
          const y = Number(legendGroup.getAttribute('data-custom-y')) || 0;
          window.dispatchEvent(new CustomEvent('graphstudio:legend-drag-end', {
            detail: { x, y }
          }));
        };

        legendGroup.addEventListener('pointerup', finishDrag);
        legendGroup.addEventListener('pointercancel', finishDrag);
      }
    }

    // Interactive hover layer (stripped on export)
    const hoverLayer = el('g', { 'data-ui-only': 'true', style: 'display:none;' });
    const vGuide = el('line', {
      x1: plotX,
      y1: plotY,
      x2: plotX,
      y2: plotY + plotH,
      stroke: '#94a3b8',
      'stroke-width': 1,
      'stroke-dasharray': '4,4',
    });
    const hGuide = el('line', {
      x1: plotX,
      y1: plotY,
      x2: plotX + plotW,
      y2: plotY,
      stroke: '#94a3b8',
      'stroke-width': 1,
      'stroke-dasharray': '4,4',
    });
    const focusRing = el('circle', {
      cx: 0,
      cy: 0,
      r: 6,
      fill: 'none',
      stroke: '#0f172a',
      'stroke-width': 2,
    });
    hoverLayer.appendChild(vGuide);
    hoverLayer.appendChild(hGuide);
    hoverLayer.appendChild(focusRing);
    svg.appendChild(hoverLayer);

    container.innerHTML = '';
    container.appendChild(svg);

    // Attach pointer tracking
    svg.addEventListener('mousemove', (ev) => {
      const rect = svg.getBoundingClientRect();
      if (rect.width === 0 || rect.height === 0) return;
      const mx = ((ev.clientX - rect.left) / rect.width) * W;
      const my = ((ev.clientY - rect.top) / rect.height) * H;

      if (mx < plotX || mx > plotX + plotW || my < plotY || my > plotY + plotH) {
        hoverLayer.style.display = 'none';
        tooltipEl.hidden = true;
        return;
      }

      let best = null;
      let bestDist = 36 * 36;
      for (const pt of screenPoints) {
        if (pt.sx < plotX || pt.sx > plotX + plotW || pt.sy < plotY || pt.sy > plotY + plotH) continue;
        const dx = pt.sx - mx;
        const dy = pt.sy - my;
        const d2 = dx * dx + dy * dy;
        if (d2 < bestDist) {
          bestDist = d2;
          best = pt;
        }
      }

      if (!best) {
        hoverLayer.style.display = 'none';
        tooltipEl.hidden = true;
        return;
      }

      hoverLayer.style.display = 'inline';
      vGuide.setAttribute('x1', best.sx);
      vGuide.setAttribute('x2', best.sx);
      hGuide.setAttribute('y1', best.sy);
      hGuide.setAttribute('y2', best.sy);
      focusRing.setAttribute('cx', best.sx);
      focusRing.setAttribute('cy', best.sy);

      const cardRect = container.parentElement.getBoundingClientRect();
      tooltipEl.innerHTML = `
        <div><span class="tooltip-dot" style="background:${best.series.color}"></span><strong>${escapeHtml(best.series.label)}</strong></div>
        <div>X: ${escapeHtml(String(best.rawX))}</div>
        <div>Y: ${best.rawY}</div>
      `;
      tooltipEl.hidden = false;
      const tx = Math.min(cardRect.width - tooltipEl.offsetWidth - 12, Math.max(12, ev.clientX - cardRect.left + 14));
      const ty = Math.max(12, ev.clientY - cardRect.top - tooltipEl.offsetHeight - 10);
      tooltipEl.style.left = `${tx}px`;
      tooltipEl.style.top = `${ty}px`;
    });

    svg.addEventListener('mouseleave', () => {
      hoverLayer.style.display = 'none';
      tooltipEl.hidden = true;
    });

    const totalPts = visibleSeries.reduce((acc, s) => acc + s.points.length, 0);
    return {
      error: null,
      svg,
      xRange: [xScaleInfo.min, xScaleInfo.max],
      yRange: [yScaleInfo.min, yScaleInfo.max],
      visibleCount: visibleSeries.length,
      totalPoints: totalPts,
    };
  }

  function escapeHtml(str) {
    return str.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function cloneCleanSvg(svgEl) {
    const clone = svgEl.cloneNode(true);
    clone.querySelectorAll('[data-ui-only="true"]').forEach((n) => n.remove());
    return clone;
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function exportSVG(svgEl, filename = 'graph.svg', projectState = null) {
    const clean = cloneCleanSvg(svgEl);
    if (projectState) {
      const metadata = document.createElementNS(SVG_NS, 'metadata');
      metadata.setAttribute('data-graphstudio-state', 'true');
      metadata.textContent = JSON.stringify(projectState);
      clean.insertBefore(metadata, clean.firstChild);
    }
    const xml = new XMLSerializer().serializeToString(clean);
    const blob = new Blob([`<?xml version="1.0" encoding="UTF-8"?>\n${xml}`], { type: 'image/svg+xml;charset=utf-8' });
    triggerDownload(blob, filename);
  }

  function exportPNG(svgEl, filename = 'graph.png', scale = 3, bgColor = '#ffffff') {
    const clean = cloneCleanSvg(svgEl);
    const w = Number(clean.getAttribute('width')) || 960;
    const h = Number(clean.getAttribute('height')) || 600;
    const xml = new XMLSerializer().serializeToString(clean);
    const svgBlob = new Blob([xml], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(svgBlob);

    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = w * scale;
      canvas.height = h * scale;
      const ctx = canvas.getContext('2d');
      if (bgColor !== 'transparent') {
        ctx.fillStyle = bgColor;
        ctx.fillRect(0, 0, canvas.width, canvas.height);
      }
      ctx.scale(scale, scale);
      ctx.drawImage(img, 0, 0, w, h);
      URL.revokeObjectURL(url);
      canvas.toBlob((pngBlob) => {
        if (pngBlob) triggerDownload(pngBlob, filename);
      }, 'image/png');
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      alert('PNGの書き出しに失敗しました。SVG保存をお試しください。');
    };
    img.src = url;
  }

  window.GraphStudio.renderChart = renderChart;
  window.GraphStudio.exportSVG = exportSVG;
  window.GraphStudio.exportPNG = exportPNG;
})();
