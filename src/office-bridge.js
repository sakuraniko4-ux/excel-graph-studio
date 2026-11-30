/* Excel Graph Studio — Office.js bridge
 * Production note: the page itself is static. Office only needs the HTTPS-hosted page.
 */
(function () {
  'use strict';

  const api = {
    isOffice: false,
    host: null,
    ready: false,
    lastOfficeObject: null,
    async insertCurrentGraph() {
      const svg = window.GraphStudio?.getLastSvg?.();
      const state = window.GraphStudio?.getProjectState?.();
      if (!svg || !state) throw new Error('グラフがまだ作成されていません。');
      const png = await svgToPngDataUrl(svg, 3, state.bgColor);
      if (this.host === 'PowerPoint') return insertPowerPoint(png, state);
      if (this.host === 'Word') return insertWord(png, state);
      throw new Error('Word / PowerPointから起動してください。');
    },
    async updateSelectedGraph() {
      const svg = window.GraphStudio?.getLastSvg?.();
      const state = window.GraphStudio?.getProjectState?.();
      if (!svg || !state) throw new Error('グラフがまだ作成されていません。');
      const png = await svgToPngDataUrl(svg, 3, state.bgColor);
      if (this.host === 'PowerPoint') return updatePowerPoint(png, state);
      if (this.host === 'Word') return updateWord(png, state);
      throw new Error('Word / PowerPointから起動してください。');
    }
  };

  window.OfficeGraphBridge = api;

  function notifyReady() {
    api.ready = true;
    document.body.classList.add('office-host');
    document.querySelectorAll('.office-only').forEach(el => { el.hidden = false; });
    window.dispatchEvent(new CustomEvent('graphstudio:office-ready', { detail: api }));
  }

  if (window.Office && typeof Office.onReady === 'function') {
    Office.onReady((info) => {
      api.isOffice = true;
      api.host = info?.host || null;
      notifyReady();
    });
  }

  async function svgToPngDataUrl(svg, scale, bg) {
    const clone = svg.cloneNode(true);
    clone.querySelectorAll('[data-ui-only="true"]').forEach(n => n.remove());
    const w = Number(clone.getAttribute('width')) || 960;
    const h = Number(clone.getAttribute('height')) || 600;
    const xml = new XMLSerializer().serializeToString(clone);
    const blob = new Blob([xml], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    try {
      const img = await new Promise((resolve, reject) => {
        const i = new Image();
        i.onload = () => resolve(i);
        i.onerror = reject;
        i.src = url;
      });
      const canvas = document.createElement('canvas');
      canvas.width = w * scale;
      canvas.height = h * scale;
      const ctx = canvas.getContext('2d');
      if (bg && bg !== 'transparent') {
        ctx.fillStyle = bg;
        ctx.fillRect(0, 0, canvas.width, canvas.height);
      }
      ctx.scale(scale, scale);
      ctx.drawImage(img, 0, 0, w, h);
      return canvas.toDataURL('image/png');
    } finally {
      URL.revokeObjectURL(url);
    }
  }

  function dataUrlToBase64(dataUrl) {
    return dataUrl.split(',')[1];
  }

  async function insertPowerPoint(png, state) {
    if (!(window.PowerPoint && PowerPoint.run)) throw new Error('PowerPoint APIを利用できません。');
    return PowerPoint.run(async context => {
      const slide = context.presentation.getSelectedSlides().getItemAt(0);
      const shapes = slide.shapes;
      const shape = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle);
      shape.left = 60; shape.top = 80; shape.width = 620; shape.height = 390;
      shape.fill.setImage(dataUrlToBase64(png));
      shape.lineFormat.transparency = 100;
      shape.altTextDescription = JSON.stringify({
        app: 'Excel Graph Studio', version: 1, projectState: state
      });
      await context.sync();
      api.lastOfficeObject = shape;
      return true;
    });
  }

  async function updatePowerPoint(png, state) {
    if (!(window.PowerPoint && PowerPoint.run)) throw new Error('PowerPoint APIを利用できません。');
    return PowerPoint.run(async context => {
      const selected = context.presentation.getSelectedSlides().getItemAt(0).shapes;
      selected.load('items');
      await context.sync();
      const candidates = selected.items;
      for (let i = candidates.length - 1; i >= 0; i--) {
        const shape = candidates[i];
        shape.load('altTextDescription');
      }
      await context.sync();
      const target = candidates.find(s => (s.altTextDescription || '').includes('"app":"Excel Graph Studio"'));
      if (!target) throw new Error('Excel Graph Studioで作成したグラフを選択してください。');
      target.fill.setImage(dataUrlToBase64(png));
      target.altTextDescription = JSON.stringify({ app: 'Excel Graph Studio', version: 1, projectState: state });
      await context.sync();
      return true;
    });
  }

  async function insertWord(png, state) {
    if (!(window.Word && Word.run)) throw new Error('Word APIを利用できません。');
    return Word.run(async context => {
      const body = context.document.body;
      const pic = body.insertInlinePictureFromBase64(dataUrlToBase64(png), Word.InsertLocation.end);
      pic.altTextDescription = JSON.stringify({ app: 'Excel Graph Studio', version: 1, projectState: state });
      await context.sync();
      api.lastOfficeObject = pic;
      return true;
    });
  }

  async function updateWord(png, state) {
    if (!(window.Word && Word.run)) throw new Error('Word APIを利用できません。');
    return Word.run(async context => {
      const pics = context.document.body.inlinePictures;
      pics.load('items');
      await context.sync();
      const items = pics.items;
      for (const pic of items) pic.load('altTextDescription');
      await context.sync();
      const target = items.find(p => (p.altTextDescription || '').includes('"app":"Excel Graph Studio"'));
      if (!target) throw new Error('Excel Graph Studioで作成したグラフを選択してください。');
      target.insertInlinePictureFromBase64(dataUrlToBase64(png), Word.InsertLocation.replace);
      await context.sync();
      return true;
    });
  }
})();
