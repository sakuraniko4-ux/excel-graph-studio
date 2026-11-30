// Main application controller for Excel Graph Studio
(() => {
  const { parseSingleFile, toFiniteNumber, createSampleDataset, renderChart, exportSVG, exportPNG } =
    window.GraphStudio;

  const COLOR_PALETTE = [
    '#2563eb',
    '#dc2626',
    '#16a34a',
    '#d97706',
    '#9333ea',
    '#0891b2',
    '#db2777',
    '#4f46e5',
    '#65a30d',
    '#ea580c',
  ];

  const state = {
    datasets: [], // [{ id, fileName, sheets: [{name, headers, rows}], activeSheetIndex }]
    series: [], // [{ id, datasetId, xCol, yCol, label, color, lineWidth, lineStyle, marker, visible }]
    chartType: 'scatter-line',
    title: '',
    xAxis: { label: '', min: null, max: null, step: null, grid: true, tickLabels: true },
    yAxis: { label: '', min: null, max: null, step: null, grid: true, tickLabels: true },
    legendPos: 'top',
    legendCustom: { x: null, y: null },
    aspectRatio: '16:10',
    fontScale: 1,
    bgColor: '#ffffff',
    lastSvg: null,
  };

  // DOM refs
  const dropZone = document.getElementById('drop-zone');
  const fileInput = document.getElementById('file-input');
  const fileCountBadge = document.getElementById('file-count-badge');
  const datasetList = document.getElementById('dataset-list');
  const previewDetails = document.getElementById('preview-details');
  const previewSourceSelect = document.getElementById('preview-source-select');
  const previewTableWrap = document.getElementById('preview-table-wrap');

  const seriesList = document.getElementById('series-list');
  const btnAddSeries = document.getElementById('btn-add-series');
  const btnAddAllCols = document.getElementById('btn-add-all-cols');
  const bulkLineWidth = document.getElementById('bulk-line-width');
  const bulkLineWidthVal = document.getElementById('bulk-line-width-val');

  const xLabelInput = document.getElementById('x-label');
  const xMinInput = document.getElementById('x-min');
  const xMaxInput = document.getElementById('x-max');
  const xStepInput = document.getElementById('x-step');
  const xGridInput = document.getElementById('x-grid');
  const xTickLabelsInput = document.getElementById('x-tick-labels');
  const btnXAuto = document.getElementById('btn-x-auto');

  const yLabelInput = document.getElementById('y-label');
  const yMinInput = document.getElementById('y-min');
  const yMaxInput = document.getElementById('y-max');
  const yStepInput = document.getElementById('y-step');
  const yGridInput = document.getElementById('y-grid');
  const yTickLabelsInput = document.getElementById('y-tick-labels');
  const btnYAuto = document.getElementById('btn-y-auto');

  const chartTypeSelect = document.getElementById('chart-type');
  const chartTitleInput = document.getElementById('chart-title');
  const legendPosSelect = document.getElementById('legend-pos');
  const aspectRatioSelect = document.getElementById('aspect-ratio');
  const fontScaleSelect = document.getElementById('font-scale');
  const bgModeSelect = document.getElementById('bg-mode');

  const btnSample = document.getElementById('btn-sample');
  const btnReset = document.getElementById('btn-reset');
  const btnCopyImage = document.getElementById('btn-copy-image');
  const btnSaveProject = document.getElementById('btn-save-project');
  const btnExportSvg = document.getElementById('btn-export-svg');
  const btnExportPng = document.getElementById('btn-export-png');

  const warningBanner = document.getElementById('warning-banner');
  const chartContainer = document.getElementById('chart-container');
  const chartTooltip = document.getElementById('chart-tooltip');
  const statusRange = document.getElementById('status-range');
  const statusPoints = document.getElementById('status-points');

  function showWarning(msg) {
    if (!msg) {
      warningBanner.hidden = true;
      warningBanner.textContent = '';
    } else {
      warningBanner.hidden = false;
      warningBanner.textContent = `⚠ ${msg}`;
    }
  }

  function getActiveSheet(ds) {
    if (!ds || !ds.sheets || ds.sheets.length === 0) return null;
    return ds.sheets[ds.activeSheetIndex] || ds.sheets[0];
  }

  function findNumericColumns(sheet, excludeCol = 0) {
    if (!sheet || sheet.headers.length === 0) return [];
    const cols = [];
    for (let c = 0; c < sheet.headers.length; c++) {
      if (c === excludeCol) continue;
      let numCount = 0;
      const sampleRows = sheet.rows.slice(0, 20);
      for (const r of sampleRows) {
        if (toFiniteNumber(r[c]) !== null) numCount++;
      }
      if (numCount > 0) cols.push(c);
    }
    return cols;
  }

  function createSeriesObj(datasetId, xCol, yCol, label, idx) {
    return {
      id: `ser_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
      datasetId,
      xCol,
      yCol,
      label,
      color: COLOR_PALETTE[idx % COLOR_PALETTE.length],
      lineWidth: Number(bulkLineWidth.value) || 2.5,
      lineStyle: 'solid',
      marker: 'circle',
      visible: true,
    };
  }

  function addInitialSeriesForDataset(ds, maxAutoCols = 6) {
    const sheet = getActiveSheet(ds);
    if (!sheet || sheet.headers.length < 2) return;

    const xCol = 0;
    const numericYCols = findNumericColumns(sheet, xCol);
    const targetCols = numericYCols.length > 0 ? numericYCols.slice(0, maxAutoCols) : [1];

    targetCols.forEach((yCol) => {
      const label = sheet.headers[yCol] || `系列 ${state.series.length + 1}`;
      state.series.push(createSeriesObj(ds.id, xCol, yCol, label, state.series.length));
    });

    if (!state.xAxis.label && sheet.headers[xCol]) {
      state.xAxis.label = sheet.headers[xCol];
      xLabelInput.value = state.xAxis.label;
    }
    if (!state.yAxis.label && targetCols.length === 1 && sheet.headers[targetCols[0]]) {
      state.yAxis.label = sheet.headers[targetCols[0]];
      yLabelInput.value = state.yAxis.label;
    }

    // Auto switch to category-line if X column is non-numeric text
    const xNums = sheet.rows.slice(0, 20).filter((r) => toFiniteNumber(r[xCol]) !== null).length;
    if (sheet.rows.length > 0 && xNums === 0) {
      state.chartType = 'category-line';
      chartTypeSelect.value = 'category-line';
    }
  }

  async function handleFiles(files) {
    showWarning('');
    const hadDatasets = state.datasets.length > 0;
    for (const file of files) {
      try {
        const ext = (file.name.split('.').pop() || '').toLowerCase();
        if (ext === 'json') {
          const project = JSON.parse(await file.text());
          applyProjectState(project);
          continue;
        }
        if (ext === 'svg') {
          const svgText = await file.text();
          const doc = new DOMParser().parseFromString(svgText, 'image/svg+xml');
          const meta = doc.querySelector('metadata[data-graphstudio-state]');
          if (meta) {
            const project = JSON.parse(meta.textContent || '{}');
            applyProjectState(project);
            continue;
          }
          showWarning(`${file.name} にExcel Graph Studioの状態メタデータがありません。`);
          continue;
        }

        const ds = await parseSingleFile(file);
        const sheet = getActiveSheet(ds);
        if (!sheet || sheet.headers.length === 0) {
          showWarning(`${file.name} に有効なデータ行が見つかりませんでした。`);
          continue;
        }
        state.datasets.push(ds);
        addInitialSeriesForDataset(ds, hadDatasets ? 1 : 6);
      } catch (err) {
        console.error(err);
        showWarning(`${file.name} の読み込みエラー: ${err.message || err}`);
      }
    }
    refreshAll();
  }

  function renderDatasetsUI() {
    fileCountBadge.textContent = `${state.datasets.length} ファイル`;
    datasetList.innerHTML = '';

    const hasDs = state.datasets.length > 0;
    btnAddSeries.disabled = !hasDs;
    btnAddAllCols.disabled = !hasDs;
    previewDetails.hidden = !hasDs;

    state.datasets.forEach((ds) => {
      const sheet = getActiveSheet(ds);
      const item = document.createElement('div');
      item.className = 'dataset-item';

      const top = document.createElement('div');
      top.className = 'dataset-top';
      const nameSpan = document.createElement('span');
      nameSpan.className = 'dataset-name';
      nameSpan.title = ds.fileName;
      nameSpan.textContent = ds.fileName;

      const metaSpan = document.createElement('span');
      metaSpan.className = 'dataset-meta';
      metaSpan.textContent = sheet ? `${sheet.rows.length}行 × ${sheet.headers.length}列` : '空';

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'icon-btn';
      delBtn.title = 'このファイルを削除';
      delBtn.textContent = '✕';
      delBtn.addEventListener('click', () => {
        state.datasets = state.datasets.filter((d) => d.id !== ds.id);
        state.series = state.series.filter((s) => s.datasetId !== ds.id);
        refreshAll();
      });

      const rightWrap = document.createElement('div');
      rightWrap.style.display = 'flex';
      rightWrap.style.alignItems = 'center';
      rightWrap.style.gap = '4px';
      rightWrap.appendChild(metaSpan);
      rightWrap.appendChild(delBtn);

      top.appendChild(nameSpan);
      top.appendChild(rightWrap);
      item.appendChild(top);

      if (ds.sheets.length > 1) {
        const controls = document.createElement('div');
        controls.className = 'dataset-controls';
        const lbl = document.createElement('span');
        lbl.className = 'dataset-meta';
        lbl.textContent = 'シート:';
        const sel = document.createElement('select');
        ds.sheets.forEach((sh, idx) => {
          const opt = document.createElement('option');
          opt.value = String(idx);
          opt.textContent = sh.name;
          if (idx === ds.activeSheetIndex) opt.selected = true;
          sel.appendChild(opt);
        });
        sel.addEventListener('change', () => {
          ds.activeSheetIndex = Number(sel.value);
          // Clamp column indices for series using this dataset
          const nextSheet = getActiveSheet(ds);
          const maxCol = Math.max(0, (nextSheet?.headers.length || 1) - 1);
          state.series.forEach((s) => {
            if (s.datasetId === ds.id) {
              if (s.xCol > maxCol) s.xCol = 0;
              if (s.yCol > maxCol) s.yCol = Math.min(1, maxCol);
            }
          });
          refreshAll();
        });
        controls.appendChild(lbl);
        controls.appendChild(sel);
        item.appendChild(controls);
      }

      datasetList.appendChild(item);
    });

    // Update preview selector
    const prevSelected = previewSourceSelect.value;
    previewSourceSelect.innerHTML = '';
    state.datasets.forEach((ds) => {
      const opt = document.createElement('option');
      opt.value = ds.id;
      opt.textContent = ds.fileName;
      previewSourceSelect.appendChild(opt);
    });
    if (prevSelected && state.datasets.some((d) => d.id === prevSelected)) {
      previewSourceSelect.value = prevSelected;
    }
    renderPreviewTable();
  }

  function renderPreviewTable() {
    const ds = state.datasets.find((d) => d.id === previewSourceSelect.value) || state.datasets[0];
    const sheet = getActiveSheet(ds);
    if (!sheet || sheet.headers.length === 0) {
      previewTableWrap.innerHTML = '';
      return;
    }

    const table = document.createElement('table');
    table.className = 'preview-table';
    const thead = document.createElement('thead');
    const headTr = document.createElement('tr');
    sheet.headers.forEach((h) => {
      const th = document.createElement('th');
      th.textContent = h;
      headTr.appendChild(th);
    });
    thead.appendChild(headTr);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    sheet.rows.slice(0, 5).forEach((row) => {
      const tr = document.createElement('tr');
      sheet.headers.forEach((_, idx) => {
        const td = document.createElement('td');
        td.textContent = row[idx] !== undefined && row[idx] !== null ? String(row[idx]) : '';
        tr.appendChild(td);
      });
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);

    previewTableWrap.innerHTML = '';
    previewTableWrap.appendChild(table);
  }

  function renderSeriesUI() {
    seriesList.innerHTML = '';
    if (state.series.length === 0) {
      seriesList.innerHTML =
        '<div class="empty-hint">Excel / CSV を読み込むか「サンプルデータ読込」を押してください。</div>';
      return;
    }

    state.series.forEach((ser) => {
      const card = document.createElement('div');
      card.className = `series-card${ser.visible ? '' : ' is-hidden'}`;
      card.style.borderLeftColor = ser.color;

      // Head row: color, label, visible toggle, delete
      const head = document.createElement('div');
      head.className = 'series-card-head';

      const colorInput = document.createElement('input');
      colorInput.type = 'color';
      colorInput.value = ser.color;
      colorInput.title = '線の色';
      colorInput.addEventListener('input', () => {
        ser.color = colorInput.value;
        card.style.borderLeftColor = ser.color;
        updateChart();
      });

      const labelInput = document.createElement('input');
      labelInput.type = 'text';
      labelInput.value = ser.label;
      labelInput.placeholder = '凡例名';
      labelInput.addEventListener('input', () => {
        ser.label = labelInput.value;
        updateChart();
      });

      const visBtn = document.createElement('button');
      visBtn.type = 'button';
      visBtn.className = 'icon-btn';
      visBtn.title = ser.visible ? '非表示にする' : '表示する';
      visBtn.textContent = ser.visible ? '👁' : '🚫';
      visBtn.addEventListener('click', () => {
        ser.visible = !ser.visible;
        renderSeriesUI();
        updateChart();
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'icon-btn';
      delBtn.title = '系列を削除';
      delBtn.textContent = '✕';
      delBtn.addEventListener('click', () => {
        state.series = state.series.filter((s) => s.id !== ser.id);
        renderSeriesUI();
        updateChart();
      });

      head.appendChild(colorInput);
      head.appendChild(labelInput);
      head.appendChild(visBtn);
      head.appendChild(delBtn);
      card.appendChild(head);

      // Source dataset selector (if > 1 datasets)
      if (state.datasets.length > 1) {
        const dsField = document.createElement('div');
        dsField.className = 'field';
        const dsLbl = document.createElement('label');
        dsLbl.textContent = 'データ元ファイル';
        const dsSel = document.createElement('select');
        state.datasets.forEach((ds) => {
          const opt = document.createElement('option');
          opt.value = ds.id;
          opt.textContent = ds.fileName;
          if (ds.id === ser.datasetId) opt.selected = true;
          dsSel.appendChild(opt);
        });
        dsSel.addEventListener('change', () => {
          ser.datasetId = dsSel.value;
          const nextSheet = getActiveSheet(state.datasets.find((d) => d.id === ser.datasetId));
          ser.xCol = 0;
          ser.yCol = Math.min(1, Math.max(0, (nextSheet?.headers.length || 1) - 1));
          if (nextSheet?.headers[ser.yCol]) ser.label = nextSheet.headers[ser.yCol];
          renderSeriesUI();
          updateChart();
        });
        dsField.appendChild(dsLbl);
        dsField.appendChild(dsSel);
        card.appendChild(dsField);
      }

      // X and Y column selectors
      const ds = state.datasets.find((d) => d.id === ser.datasetId) || state.datasets[0];
      const sheet = getActiveSheet(ds);
      const headers = sheet ? sheet.headers : [];

      const colRow = document.createElement('div');
      colRow.className = 'field-row-2';

      const xField = document.createElement('div');
      xField.className = 'field';
      const xLbl = document.createElement('label');
      xLbl.textContent = 'X軸データ列';
      const xSel = document.createElement('select');
      headers.forEach((h, idx) => {
        const opt = document.createElement('option');
        opt.value = String(idx);
        opt.textContent = h;
        if (idx === ser.xCol) opt.selected = true;
        xSel.appendChild(opt);
      });
      xSel.addEventListener('change', () => {
        ser.xCol = Number(xSel.value);
        updateChart();
      });
      xField.appendChild(xLbl);
      xField.appendChild(xSel);

      const yField = document.createElement('div');
      yField.className = 'field';
      const yLbl = document.createElement('label');
      yLbl.textContent = 'Y軸データ列';
      const ySel = document.createElement('select');
      headers.forEach((h, idx) => {
        const opt = document.createElement('option');
        opt.value = String(idx);
        opt.textContent = h;
        if (idx === ser.yCol) opt.selected = true;
        ySel.appendChild(opt);
      });
      ySel.addEventListener('change', () => {
        const prevHeader = headers[ser.yCol];
        ser.yCol = Number(ySel.value);
        if (!ser.label || ser.label === prevHeader) {
          ser.label = headers[ser.yCol] || ser.label;
          labelInput.value = ser.label;
        }
        updateChart();
      });
      yField.appendChild(yLbl);
      yField.appendChild(ySel);

      colRow.appendChild(xField);
      colRow.appendChild(yField);
      card.appendChild(colRow);

      // Line width + line style + marker
      const widthField = document.createElement('div');
      widthField.className = 'field';
      const widthLbl = document.createElement('label');
      widthLbl.textContent = '線の太さ';
      const rangePair = document.createElement('div');
      rangePair.className = 'range-pair';
      const widthSlider = document.createElement('input');
      widthSlider.type = 'range';
      widthSlider.min = '1';
      widthSlider.max = '12';
      widthSlider.step = '0.5';
      widthSlider.value = String(ser.lineWidth);
      const widthVal = document.createElement('span');
      widthVal.className = 'mono-val';
      widthVal.textContent = `${ser.lineWidth}px`;
      widthSlider.addEventListener('input', () => {
        ser.lineWidth = Number(widthSlider.value);
        widthVal.textContent = `${ser.lineWidth}px`;
        updateChart();
      });
      rangePair.appendChild(widthSlider);
      rangePair.appendChild(widthVal);
      widthField.appendChild(widthLbl);
      widthField.appendChild(rangePair);
      card.appendChild(widthField);

      const styleRow = document.createElement('div');
      styleRow.className = 'field-row-2';

      const lsField = document.createElement('div');
      lsField.className = 'field';
      const lsLbl = document.createElement('label');
      lsLbl.textContent = '線種';
      const lsSel = document.createElement('select');
      [
        ['solid', '実線'],
        ['dashed', '破線'],
        ['dotted', '点線'],
      ].forEach(([val, txt]) => {
        const opt = document.createElement('option');
        opt.value = val;
        opt.textContent = txt;
        if (ser.lineStyle === val) opt.selected = true;
        lsSel.appendChild(opt);
      });
      lsSel.addEventListener('change', () => {
        ser.lineStyle = lsSel.value;
        updateChart();
      });
      lsField.appendChild(lsLbl);
      lsField.appendChild(lsSel);

      const mkField = document.createElement('div');
      mkField.className = 'field';
      const mkLbl = document.createElement('label');
      mkLbl.textContent = 'マーカー (点)';
      const mkSel = document.createElement('select');
      [
        ['circle', '丸 ●'],
        ['square', '四角 ■'],
        ['triangle', '三角 ▲'],
        ['none', 'なし'],
      ].forEach(([val, txt]) => {
        const opt = document.createElement('option');
        opt.value = val;
        opt.textContent = txt;
        if (ser.marker === val) opt.selected = true;
        mkSel.appendChild(opt);
      });
      mkSel.addEventListener('change', () => {
        ser.marker = mkSel.value;
        updateChart();
      });
      mkField.appendChild(mkLbl);
      mkField.appendChild(mkSel);

      styleRow.appendChild(lsField);
      styleRow.appendChild(mkField);
      card.appendChild(styleRow);

      seriesList.appendChild(card);
    });
  }

  function buildSeriesPoints() {
    let skippedCount = 0;
    const seriesData = state.series.map((ser) => {
      const ds = state.datasets.find((d) => d.id === ser.datasetId) || state.datasets[0];
      const sheet = getActiveSheet(ds);
      const points = [];

      if (sheet) {
        sheet.rows.forEach((row, rowIdx) => {
          const rawX = row[ser.xCol] ?? '';
          const rawY = row[ser.yCol] ?? '';
          const yNum = toFiniteNumber(rawY);
          if (yNum === null) {
            if (String(rawY).trim() !== '') skippedCount++;
            return;
          }
          if (state.chartType === 'category-line') {
            points.push({ x: points.length, y: yNum, rawX: rawX || `行${rowIdx + 1}` });
          } else {
            const xNum = toFiniteNumber(rawX);
            if (xNum === null) {
              if (String(rawX).trim() !== '') skippedCount++;
              return;
            }
            points.push({ x: xNum, y: yNum, rawX: xNum });
          }
        });
      }

      const showLine = state.chartType !== 'scatter';
      const marker = state.chartType === 'scatter' && ser.marker === 'none' ? 'circle' : ser.marker;
      return {
        ...ser,
        showLine,
        marker,
        points,
      };
    });

    return { seriesData, skippedCount };
  }

  function updateChart() {
    const { seriesData, skippedCount } = buildSeriesPoints();
    const res = renderChart(chartContainer, chartTooltip, {
      seriesData,
      chartType: state.chartType,
      title: state.title.trim(),
      xAxis: state.xAxis,
      yAxis: state.yAxis,
      legendPos: state.legendPos,
      legendCustom: state.legendCustom || { x: null, y: null },
      aspectRatio: state.aspectRatio,
      fontScale: state.fontScale,
      bgColor: state.bgColor,
    });

    state.lastSvg = res.svg;
    btnExportSvg.disabled = !res.svg;
    btnExportPng.disabled = !res.svg;
    if (btnCopyImage) btnCopyImage.disabled = !res.svg;

    if (res.error) {
      showWarning(res.error);
    } else if (skippedCount > 0) {
      showWarning(`数値として解釈できないセルを含む行（${skippedCount}件）はスキップして描画しました。`);
    } else {
      showWarning('');
    }

    if (res.svg) {
      statusRange.textContent = `表示範囲  X: [${res.xRange[0]} ～ ${res.xRange[1]}]  /  Y: [${res.yRange[0]} ～ ${res.yRange[1]}]`;
      statusPoints.textContent = `表示系列: ${res.visibleCount} | 総データ点: ${res.totalPoints}`;
    } else {
      statusRange.textContent = 'X: 自動 / Y: 自動';
      statusPoints.textContent = `系列数: ${state.series.length} | 総データ点: 0`;
    }
  }

  function refreshAll() {
    renderDatasetsUI();
    renderSeriesUI();
    updateChart();
  }

  function parseOptionalNumber(inputEl) {
    const v = inputEl.value.trim();
    if (v === '') return null;
    const n = Number(v);
    return Number.isFinite(n) ? n : null;
  }

  // Event wiring
  dropZone.addEventListener('click', () => fileInput.click());
  dropZone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      fileInput.click();
    }
  });
  fileInput.addEventListener('change', () => {
    if (fileInput.files && fileInput.files.length > 0) {
      handleFiles(Array.from(fileInput.files));
      fileInput.value = '';
    }
  });

  dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.classList.add('dragover');
  });
  dropZone.addEventListener('dragleave', () => {
    dropZone.classList.remove('dragover');
  });
  dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
    if (e.dataTransfer?.files && e.dataTransfer.files.length > 0) {
      handleFiles(Array.from(e.dataTransfer.files));
    }
  });

  previewSourceSelect.addEventListener('change', renderPreviewTable);

  btnAddSeries.addEventListener('click', () => {
    if (state.datasets.length === 0) return;
    const ds = state.datasets[0];
    const sheet = getActiveSheet(ds);
    const maxCol = Math.max(0, (sheet?.headers.length || 1) - 1);
    const nextY = Math.min(maxCol, (state.series.length % Math.max(1, maxCol)) + 1);
    const label = sheet?.headers[nextY] || `系列 ${state.series.length + 1}`;
    state.series.push(createSeriesObj(ds.id, 0, nextY, label, state.series.length));
    renderSeriesUI();
    updateChart();
  });

  btnAddAllCols.addEventListener('click', () => {
    if (state.datasets.length === 0) return;
    const ds = state.datasets[0];
    const sheet = getActiveSheet(ds);
    if (!sheet) return;
    const existingKeys = new Set(state.series.map((s) => `${s.datasetId}:${s.yCol}`));
    const numCols = findNumericColumns(sheet, 0);
    numCols.forEach((yCol) => {
      if (!existingKeys.has(`${ds.id}:${yCol}`)) {
        state.series.push(createSeriesObj(ds.id, 0, yCol, sheet.headers[yCol] || `列${yCol + 1}`, state.series.length));
      }
    });
    renderSeriesUI();
    updateChart();
  });

  bulkLineWidth.addEventListener('input', () => {
    const w = Number(bulkLineWidth.value);
    bulkLineWidthVal.textContent = `${w}px`;
    state.series.forEach((s) => {
      s.lineWidth = w;
    });
    renderSeriesUI();
    updateChart();
  });

  // Axis bindings
  xLabelInput.addEventListener('input', () => {
    state.xAxis.label = xLabelInput.value;
    updateChart();
  });
  [xMinInput, xMaxInput, xStepInput].forEach((inp) => {
    inp.addEventListener('input', () => {
      state.xAxis.min = parseOptionalNumber(xMinInput);
      state.xAxis.max = parseOptionalNumber(xMaxInput);
      state.xAxis.step = parseOptionalNumber(xStepInput);
      updateChart();
    });
  });
  xGridInput.addEventListener('change', () => {
    state.xAxis.grid = xGridInput.checked;
    updateChart();
  });
  xTickLabelsInput.addEventListener('change', () => {
    state.xAxis.tickLabels = xTickLabelsInput.checked;
    updateChart();
  });
  btnXAuto.addEventListener('click', () => {
    xMinInput.value = '';
    xMaxInput.value = '';
    xStepInput.value = '';
    state.xAxis.min = null;
    state.xAxis.max = null;
    state.xAxis.step = null;
    updateChart();
  });

  yLabelInput.addEventListener('input', () => {
    state.yAxis.label = yLabelInput.value;
    updateChart();
  });
  [yMinInput, yMaxInput, yStepInput].forEach((inp) => {
    inp.addEventListener('input', () => {
      state.yAxis.min = parseOptionalNumber(yMinInput);
      state.yAxis.max = parseOptionalNumber(yMaxInput);
      state.yAxis.step = parseOptionalNumber(yStepInput);
      updateChart();
    });
  });
  yGridInput.addEventListener('change', () => {
    state.yAxis.grid = yGridInput.checked;
    updateChart();
  });
  yTickLabelsInput.addEventListener('change', () => {
    state.yAxis.tickLabels = yTickLabelsInput.checked;
    updateChart();
  });
  btnYAuto.addEventListener('click', () => {
    yMinInput.value = '';
    yMaxInput.value = '';
    yStepInput.value = '';
    state.yAxis.min = null;
    state.yAxis.max = null;
    state.yAxis.step = null;
    updateChart();
  });

  // Chart options
  chartTypeSelect.addEventListener('change', () => {
    state.chartType = chartTypeSelect.value;
    updateChart();
  });
  chartTitleInput.addEventListener('input', () => {
    state.title = chartTitleInput.value;
    updateChart();
  });
  legendPosSelect.addEventListener('change', () => {
    state.legendPos = legendPosSelect.value;
    if (state.legendPos !== 'custom') {
      state.legendCustom = { x: null, y: null };
    }
    updateChart();
  });

  window.addEventListener('graphstudio:legend-drag-end', (ev) => {
    if (state.legendPos === 'custom' && ev.detail) {
      state.legendCustom = {
        x: Number(ev.detail.x),
        y: Number(ev.detail.y)
      };
    }
  });
  aspectRatioSelect.addEventListener('change', () => {
    state.aspectRatio = aspectRatioSelect.value;
    updateChart();
  });
  fontScaleSelect.addEventListener('change', () => {
    state.fontScale = Number(fontScaleSelect.value) || 1;
    updateChart();
  });
  bgModeSelect.addEventListener('change', () => {
    state.bgColor = bgModeSelect.value;
    updateChart();
  });

  // Sample & Reset & Export
  btnSample.addEventListener('click', () => {
    const sampleDs = createSampleDataset();
    state.datasets = [sampleDs];
    state.series = [];
    state.title = '温度変化実験の比較（サンプル）';
    chartTitleInput.value = state.title;
    state.xAxis = { label: '時間 [s]', min: 0, max: 20, step: 2, grid: true, tickLabels: true };
    state.yAxis = { label: '温度 [℃]', min: 20, max: 85, step: 10, grid: true, tickLabels: true };
    xTickLabelsInput.checked = true;
    yTickLabelsInput.checked = true;
    xLabelInput.value = '時間 [s]';
    xMinInput.value = '0';
    xMaxInput.value = '20';
    xStepInput.value = '2';
    yLabelInput.value = '温度 [℃]';
    yMinInput.value = '20';
    yMaxInput.value = '85';
    yStepInput.value = '10';
    state.chartType = 'scatter-line';
    chartTypeSelect.value = 'scatter-line';

    addInitialSeriesForDataset(sampleDs, 6);
    if (state.series[2]) {
      state.series[2].lineStyle = 'dashed';
      state.series[2].marker = 'none';
      state.series[2].lineWidth = 3;
    }
    refreshAll();
  });

  btnReset.addEventListener('click', () => {
    state.datasets = [];
    state.series = [];
    state.chartType = 'scatter-line';
    chartTypeSelect.value = 'scatter-line';
    state.title = '';
    chartTitleInput.value = '';
    state.xAxis = { label: '', min: null, max: null, step: null, grid: true, tickLabels: true };
    state.yAxis = { label: '', min: null, max: null, step: null, grid: true, tickLabels: true };
    xTickLabelsInput.checked = true;
    yTickLabelsInput.checked = true;
    xLabelInput.value = '';
    xMinInput.value = '';
    xMaxInput.value = '';
    xStepInput.value = '';
    xGridInput.checked = true;
    yLabelInput.value = '';
    yMinInput.value = '';
    yMaxInput.value = '';
    yStepInput.value = '';
    yGridInput.checked = true;
    showWarning('');
    refreshAll();
  });


  function getProjectState() {
    const copy = JSON.parse(JSON.stringify(state));
    delete copy.lastSvg;
    return {
      schemaVersion: 1,
      app: 'Excel Graph Studio',
      savedAt: new Date().toISOString(),
      ...copy,
    };
  }

  function applyProjectState(project) {
    if (!project || project.app !== 'Excel Graph Studio') {
      throw new Error('Excel Graph Studio の状態ファイルではありません。');
    }

    state.datasets = Array.isArray(project.datasets) ? project.datasets : [];
    state.series = Array.isArray(project.series) ? project.series : [];
    state.chartType = project.chartType || 'scatter-line';
    state.title = project.title || '';
    state.xAxis = {
      label: '',
      min: null,
      max: null,
      step: null,
      grid: true,
      tickLabels: true,
      ...(project.xAxis || {}),
    };
    state.yAxis = {
      label: '',
      min: null,
      max: null,
      step: null,
      grid: true,
      tickLabels: true,
      ...(project.yAxis || {}),
    };
    state.legendPos = project.legendPos || 'top';
    state.legendCustom = project.legendCustom || { x: null, y: null };
    state.aspectRatio = project.aspectRatio || '16:10';
    state.fontScale = Number(project.fontScale) || 1;
    state.bgColor = project.bgColor || '#ffffff';

    chartTypeSelect.value = state.chartType;
    chartTitleInput.value = state.title;
    xLabelInput.value = state.xAxis.label;
    xMinInput.value = state.xAxis.min ?? '';
    xMaxInput.value = state.xAxis.max ?? '';
    xStepInput.value = state.xAxis.step ?? '';
    xGridInput.checked = state.xAxis.grid !== false;
    xTickLabelsInput.checked = state.xAxis.tickLabels !== false;
    yLabelInput.value = state.yAxis.label;
    yMinInput.value = state.yAxis.min ?? '';
    yMaxInput.value = state.yAxis.max ?? '';
    yStepInput.value = state.yAxis.step ?? '';
    yGridInput.checked = state.yAxis.grid !== false;
    yTickLabelsInput.checked = state.yAxis.tickLabels !== false;
    legendPosSelect.value = state.legendPos;
    aspectRatioSelect.value = state.aspectRatio;
    fontScaleSelect.value = String(state.fontScale);
    bgModeSelect.value = state.bgColor;

    refreshAll();
  }

  function getLastSvg() {
    return state.lastSvg;
  }

  window.GraphStudio = window.GraphStudio || {};
  window.GraphStudio.getProjectState = getProjectState;
  window.GraphStudio.loadProjectState = applyProjectState;
  window.GraphStudio.getLastSvg = getLastSvg;

  function safeFileBase() {
    const base = (state.title || 'graph').trim().replace(/[\\/:*?"<>|]/g, '_');
    return base || 'graph';
  }

  if (btnSaveProject) {
    btnSaveProject.disabled = false;
    btnSaveProject.addEventListener('click', () => {
      const blob = new Blob([JSON.stringify(getProjectState(), null, 2)], {
        type: 'application/json;charset=utf-8'
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${safeFileBase()}.graphstudio.json`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    });
  }

  if (btnCopyImage) {
    btnCopyImage.addEventListener('click', async () => {
      if (!state.lastSvg) return;
      try {
        const clone = state.lastSvg.cloneNode(true);
        clone.querySelectorAll('[data-ui-only="true"]').forEach((n) => n.remove());
        const w = Number(clone.getAttribute('width')) || 960;
        const h = Number(clone.getAttribute('height')) || 600;
        const xml = new XMLSerializer().serializeToString(clone);
        const blob = new Blob([xml], { type: 'image/svg+xml;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const img = new Image();
        img.onload = async () => {
          const scale = 3;
          const canvas = document.createElement('canvas');
          canvas.width = w * scale;
          canvas.height = h * scale;
          const ctx = canvas.getContext('2d');
          if (state.bgColor !== 'transparent') {
            ctx.fillStyle = state.bgColor || '#ffffff';
            ctx.fillRect(0, 0, canvas.width, canvas.height);
          }
          ctx.scale(scale, scale);
          ctx.drawImage(img, 0, 0, w, h);
          URL.revokeObjectURL(url);
          canvas.toBlob(async (png) => {
            if (!png) throw new Error('PNG生成に失敗しました。');
            if (!navigator.clipboard || !window.ClipboardItem) {
              alert('このブラウザでは画像クリップボードが利用できません。');
              return;
            }
            await navigator.clipboard.write([
              new ClipboardItem({ 'image/png': png })
            ]);
            showWarning('Word / PowerPointへ貼り付ける画像をクリップボードへコピーしました。');
          }, 'image/png');
        };
        img.onerror = () => {
          URL.revokeObjectURL(url);
          showWarning('クリップボード用PNGの生成に失敗しました。');
        };
        img.src = url;
      } catch (err) {
        console.error(err);
        showWarning(`コピー失敗: ${err.message || err}`);
      }
    });
  }

  btnExportSvg.addEventListener('click', () => {
    if (state.lastSvg) exportSVG(state.lastSvg, `${safeFileBase()}.svg`, getProjectState());
  });

  btnExportPng.addEventListener('click', () => {
    if (state.lastSvg) exportPNG(state.lastSvg, `${safeFileBase()}.png`, 3, state.bgColor);
  });

  const officeInsert = document.getElementById('btn-office-insert');
  const officeUpdate = document.getElementById('btn-office-update');
  async function runOfficeAction(action) {
    try {
      if (!window.OfficeGraphBridge?.ready) throw new Error('Officeから起動してください。');
      await action();
      showWarning('Office側のグラフを更新しました。');
    } catch (err) {
      console.error(err);
      showWarning(`Office連携失敗: ${err.message || err}`);
    }
  }
  officeInsert?.addEventListener('click', () => runOfficeAction(() => window.OfficeGraphBridge.insertCurrentGraph()));
  officeUpdate?.addEventListener('click', () => runOfficeAction(() => window.OfficeGraphBridge.updateSelectedGraph()));

  refreshAll();
})();
