// Bộ đọc & phân tích file Word (.docx) hoàn toàn trên trình duyệt (JSZip + DOMParser)
// Hỗ trợ:
// 1. Đọc Lý thuyết phân cấp (Bậc 1 / Bậc 2 / Bậc 3) + tự động sinh Sơ đồ tư duy (Mindmap) nhiều màu
// 2. Đọc Đề thi chuẩn 3 phần:
//    - Phần 1: 18 câu Trắc nghiệm nhiều phương án (4,5 điểm) -> nhận diện đáp án đúng GẠCH CHÂN (<w:u>)
//    - Phần 2: 4 câu Đúng / Sai (4,0 điểm) -> nhận diện ý đúng GẠCH CHÂN (<w:u>), còn lại Sai
//    - Phần 3: 6 câu Trả lời ngắn (1,5 điểm) -> nhận diện "Đáp án: 1,2" (tối đa 4 kí tự, chấp nhận 1.2)

window.DocxParser = (function () {
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  // Bộ kí hiệu biểu đồ đen trắng chuẩn in ấn môn Địa lí (gạch chéo, chấm tròn, gạch ngang, lưới ca-rô, trắng, gạch dọc, chéo trái, đen)
  function buildBwSvgPatternDefs(prefix) {
    return (
      `<defs>` +
        `<pattern id="${prefix}p0" width="8" height="8" patternUnits="userSpaceOnUse" patternTransform="rotate(45)">` +
          `<rect width="8" height="8" fill="#ffffff"/><line x1="0" y1="0" x2="0" y2="8" stroke="#000000" stroke-width="2.2"/>` +
        `</pattern>` +
        `<pattern id="${prefix}p1" width="7" height="7" patternUnits="userSpaceOnUse">` +
          `<rect width="7" height="7" fill="#ffffff"/><circle cx="3.5" cy="3.5" r="1.4" fill="#000000"/>` +
        `</pattern>` +
        `<pattern id="${prefix}p2" width="8" height="6" patternUnits="userSpaceOnUse">` +
          `<rect width="8" height="6" fill="#ffffff"/><line x1="0" y1="3" x2="8" y2="3" stroke="#000000" stroke-width="1.6"/>` +
        `</pattern>` +
        `<pattern id="${prefix}p3" width="8" height="8" patternUnits="userSpaceOnUse">` +
          `<rect width="8" height="8" fill="#ffffff"/><path d="M 0 4 L 8 4 M 4 0 L 4 8" stroke="#000000" stroke-width="1.2"/>` +
        `</pattern>` +
        `<pattern id="${prefix}p4" width="8" height="8" patternUnits="userSpaceOnUse">` +
          `<rect width="8" height="8" fill="#ffffff"/>` +
        `</pattern>` +
        `<pattern id="${prefix}p5" width="6" height="8" patternUnits="userSpaceOnUse">` +
          `<rect width="6" height="8" fill="#ffffff"/><line x1="3" y1="0" x2="3" y2="8" stroke="#000000" stroke-width="1.6"/>` +
        `</pattern>` +
        `<pattern id="${prefix}p6" width="8" height="8" patternUnits="userSpaceOnUse" patternTransform="rotate(-45)">` +
          `<rect width="8" height="8" fill="#ffffff"/><line x1="0" y1="0" x2="0" y2="8" stroke="#000000" stroke-width="2"/>` +
        `</pattern>` +
        `<pattern id="${prefix}p7" width="8" height="8" patternUnits="userSpaceOnUse">` +
          `<rect width="8" height="8" fill="#111111"/>` +
        `</pattern>` +
      `</defs>`
    );
  }

  const BW_LINE_DASHES = ['', '7,4', '2.5,3', '9,3,2,3', '12,4'];

  function renderBwMarkerSvg(cx, cy, styleIdx, r = 4.2) {
    const k = styleIdx % 5;
    const x = cx.toFixed(1);
    const y = cy.toFixed(1);
    if (k === 0) return `<circle cx="${x}" cy="${y}" r="${r}" fill="#ffffff" stroke="#000000" stroke-width="2"/>`;
    if (k === 1) return `<rect x="${(cx - r).toFixed(1)}" y="${(cy - r).toFixed(1)}" width="${(r * 2).toFixed(1)}" height="${(r * 2).toFixed(1)}" fill="#000000" stroke="#000000" stroke-width="1.2"/>`;
    if (k === 2) {
      const p1 = `${x},${(cy - r - 1).toFixed(1)}`;
      const p2 = `${(cx - r - 1).toFixed(1)},${(cy + r).toFixed(1)}`;
      const p3 = `${(cx + r + 1).toFixed(1)},${(cy + r).toFixed(1)}`;
      return `<polygon points="${p1} ${p2} ${p3}" fill="#ffffff" stroke="#000000" stroke-width="1.8"/>`;
    }
    if (k === 3) {
      const d = r + 1.2;
      const pts = `${x},${(cy - d).toFixed(1)} ${(cx + d).toFixed(1)},${y} ${x},${(cy + d).toFixed(1)} ${(cx - d).toFixed(1)},${y}`;
      return `<polygon points="${pts}" fill="#000000" stroke="#000000" stroke-width="1.2"/>`;
    }
    return `<g stroke="#000000" stroke-width="2"><line x1="${(cx - r).toFixed(1)}" y1="${(cy - r).toFixed(1)}" x2="${(cx + r).toFixed(1)}" y2="${(cy + r).toFixed(1)}"/><line x1="${(cx + r).toFixed(1)}" y1="${(cy - r).toFixed(1)}" x2="${(cx - r).toFixed(1)}" y2="${(cy + r).toFixed(1)}"/></g>`;
  }

  function stripAccents(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase()
      .trim();
  }

  function localTag(node) {
    if (!node || node.nodeType !== 1) return '';
    return String(node.localName || node.nodeName.replace(/^[^:]+:/, '')).toLowerCase();
  }

  function directChildrenByLocal(el, name) {
    if (!el || !el.childNodes) return [];
    const target = String(name || '').toLowerCase();
    const out = [];
    for (let i = 0; i < el.childNodes.length; i++) {
      const ch = el.childNodes[i];
      if (ch.nodeType === 1 && localTag(ch) === target) out.push(ch);
    }
    return out;
  }

  function findDescendantsByLocal(el, name) {
    if (!el) return [];
    const target = String(name || '').toLowerCase();
    const all = el.getElementsByTagName('*');
    const out = [];
    for (let i = 0; i < all.length; i++) {
      if (localTag(all[i]) === target) out.push(all[i]);
    }
    return out;
  }

  function getAttrAny(el, names) {
    if (!el || !el.attributes) return '';
    for (let i = 0; i < names.length; i++) {
      const v = el.getAttribute(names[i]);
      if (v !== null && v !== '') return v;
    }
    for (let i = 0; i < el.attributes.length; i++) {
      const attr = el.attributes[i];
      const ln = String(attr.localName || attr.name.replace(/^[^:]+:/, '')).toLowerCase();
      if (names.some((n) => n.toLowerCase().replace(/^[^:]+:/, '') === ln) && attr.value) {
        return attr.value;
      }
    }
    return '';
  }

  function hasUnderlinePr(rPr) {
    if (!rPr) return false;
    const uNodes = rPr.getElementsByTagNameNS(W_NS, 'u');
    const u = uNodes.length ? uNodes[0] : rPr.getElementsByTagName('w:u')[0];
    if (!u) return false;
    const val = (u.getAttribute('w:val') || u.getAttribute('val') || 'single').toLowerCase();
    return val !== 'none' && val !== 'false' && val !== '0';
  }

  function hasBoldPr(rPr) {
    if (!rPr) return false;
    const bNodes = rPr.getElementsByTagNameNS(W_NS, 'b');
    const b = bNodes.length ? bNodes[0] : rPr.getElementsByTagName('w:b')[0];
    if (!b) return false;
    const val = (b.getAttribute('w:val') || b.getAttribute('val') || 'true').toLowerCase();
    return val !== '0' && val !== 'false';
  }

  function getFirstByLocal(el, name) {
    const ns = el.getElementsByTagNameNS(W_NS, name);
    if (ns && ns.length) return ns[0];
    const tag = el.getElementsByTagName('w:' + name);
    return tag && tag.length ? tag[0] : null;
  }

  function getAllByLocal(el, name) {
    const ns = el.getElementsByTagNameNS(W_NS, name);
    if (ns && ns.length) return Array.from(ns);
    return Array.from(el.getElementsByTagName('w:' + name));
  }

  function normalizeZipTarget(target, baseDir = 'word/') {
    const raw = String(target || '').replace(/\\/g, '/').trim();
    if (!raw || /^https?:\/\//i.test(raw)) return '';
    if (raw.startsWith('/')) return raw.replace(/^\/+/, '');
    const parts = (baseDir + raw).split('/');
    const stack = [];
    parts.forEach((p) => {
      if (!p || p === '.') return;
      if (p === '..') stack.pop();
      else stack.push(p);
    });
    return stack.join('/');
  }

  async function loadDocxRels(zip, relsPath = 'word/_rels/document.xml.rels', baseDir = 'word/') {
    const map = {};
    const entry = zip.file(relsPath);
    if (!entry) return map;
    try {
      const xmlStr = await entry.async('string');
      const doc = new DOMParser().parseFromString(xmlStr, 'application/xml');
      findDescendantsByLocal(doc, 'relationship').forEach((rel) => {
        const id = getAttrAny(rel, ['Id', 'id']);
        const target = getAttrAny(rel, ['Target', 'target']);
        const type = getAttrAny(rel, ['Type', 'type']);
        if (id && target) {
          map[id] = {
            id,
            type,
            target: normalizeZipTarget(target, baseDir)
          };
        }
      });
    } catch (_) {}
    return map;
  }

  function mimeFromExt(path) {
    const ext = String(path || '').toLowerCase().split('.').pop();
    if (ext === 'png') return 'image/png';
    if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
    if (ext === 'gif') return 'image/gif';
    if (ext === 'webp') return 'image/webp';
    if (ext === 'bmp') return 'image/bmp';
    if (ext === 'svg') return 'image/svg+xml';
    return '';
  }

  function optimizeImageDataUrl(rawDataUrl, mime) {
    return new Promise((resolve) => {
      if (typeof document === 'undefined' || mime === 'image/svg+xml' || mime === 'image/gif') {
        return resolve(rawDataUrl);
      }
      let settled = false;
      const done = (res) => {
        if (settled) return;
        settled = true;
        resolve(res);
      };
      const timer = setTimeout(() => done(rawDataUrl), 3500);
      const img = new Image();
      img.onload = () => {
        clearTimeout(timer);
        try {
          const nw = img.naturalWidth || img.width || 0;
          const nh = img.naturalHeight || img.height || 0;
          if (!nw || !nh) return done(rawDataUrl);
          const MAX_W = 760;
          const MAX_H = 720;
          const scale = Math.min(1, MAX_W / nw, MAX_H / nh);
          if (scale >= 0.99 && rawDataUrl.length <= 58000) {
            return done(rawDataUrl);
          }
          const cw = Math.max(1, Math.round(nw * scale));
          const ch = Math.max(1, Math.round(nh * scale));
          const canvas = document.createElement('canvas');
          canvas.width = cw;
          canvas.height = ch;
          const ctx = canvas.getContext('2d');
          if (!ctx) return done(rawDataUrl);
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, cw, ch);
          ctx.imageSmoothingEnabled = true;
          ctx.imageSmoothingQuality = 'high';
          ctx.drawImage(img, 0, 0, cw, ch);
          const candidates = [rawDataUrl];
          try {
            const webp = canvas.toDataURL('image/webp', 0.86);
            if (webp && webp.startsWith('data:image/webp')) candidates.push(webp);
          } catch (_) {}
          try {
            const jpg = canvas.toDataURL('image/jpeg', 0.86);
            if (jpg && jpg.startsWith('data:image/jpeg')) candidates.push(jpg);
          } catch (_) {}
          if (scale < 0.98) {
            try {
              const png = canvas.toDataURL('image/png');
              if (png && png.startsWith('data:image/png')) candidates.push(png);
            } catch (_) {}
          }
          candidates.sort((a, b) => a.length - b.length);
          done(candidates[0] || rawDataUrl);
        } catch (_) {
          done(rawDataUrl);
        }
      };
      img.onerror = () => {
        clearTimeout(timer);
        done(rawDataUrl);
      };
      img.src = rawDataUrl;
    });
  }

  function escSvg(s) {
    return String(s ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function fmtChartNum(v) {
    if (!Number.isFinite(v)) return '';
    const abs = Math.abs(v);
    let s;
    if (abs >= 1000 && Math.abs(v - Math.round(v)) < 1e-6) {
      s = Math.round(v).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
    } else if (Math.abs(v - Math.round(v)) < 1e-6) {
      s = String(Math.round(v));
    } else if (abs >= 100) {
      s = v.toFixed(1).replace(/\.0$/, '');
    } else {
      s = v.toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
    }
    return s.replace('.', ',');
  }

  function niceAxisMax(rawMax) {
    if (!Number.isFinite(rawMax) || rawMax <= 0) return 10;
    const exp = Math.pow(10, Math.floor(Math.log10(rawMax)));
    const frac = rawMax / exp;
    let nice;
    if (frac <= 1) nice = 1;
    else if (frac <= 1.2) nice = 1.2;
    else if (frac <= 1.5) nice = 1.5;
    else if (frac <= 2) nice = 2;
    else if (frac <= 2.5) nice = 2.5;
    else if (frac <= 3) nice = 3;
    else if (frac <= 4) nice = 4;
    else if (frac <= 5) nice = 5;
    else if (frac <= 6) nice = 6;
    else if (frac <= 8) nice = 8;
    else nice = 10;
    return nice * exp;
  }

  function extractChartTitleText(titleNode) {
    if (!titleNode) return '';
    const tNodes = findDescendantsByLocal(titleNode, 't');
    const txt = tNodes.map((n) => n.textContent || '').join(' ').replace(/\s+/g, ' ').trim();
    if (txt) return txt;
    const vNodes = findDescendantsByLocal(titleNode, 'v');
    return vNodes.map((n) => n.textContent || '').join(' ').replace(/\s+/g, ' ').trim();
  }

  function readChartCacheArray(containerNode, isNumeric = false) {
    if (!containerNode) return [];
    const pts = findDescendantsByLocal(containerNode, 'pt');
    if (pts.length) {
      const pairs = [];
      pts.forEach((pt, i) => {
        const idxAttr = getAttrAny(pt, ['idx']);
        const idx = idxAttr !== '' ? parseInt(idxAttr, 10) : i;
        const vNode = findDescendantsByLocal(pt, 'v')[0];
        const raw = vNode ? String(vNode.textContent || '').trim() : '';
        if (isNumeric) {
          const num = parseFloat(raw.replace(',', '.'));
          pairs.push([idx, Number.isFinite(num) ? num : null]);
        } else {
          pairs.push([idx, raw]);
        }
      });
      pairs.sort((a, b) => a[0] - b[0]);
      const maxIdx = pairs.reduce((m, p) => Math.max(m, p[0]), -1);
      const out = new Array(maxIdx + 1).fill(isNumeric ? null : '');
      pairs.forEach(([idx, val]) => {
        if (idx >= 0) out[idx] = val;
      });
      return out;
    }
    const vNodes = findDescendantsByLocal(containerNode, 'v');
    return vNodes.map((v) => {
      const raw = String(v.textContent || '').trim();
      if (!isNumeric) return raw;
      const num = parseFloat(raw.replace(',', '.'));
      return Number.isFinite(num) ? num : null;
    });
  }

  function parseWordChartXmlToSvgDataUrl(chartXmlStr) {
    try {
      const doc = new DOMParser().parseFromString(chartXmlStr, 'application/xml');
      const chartNode = findDescendantsByLocal(doc, 'chart')[0];
      const plotArea = findDescendantsByLocal(doc, 'plotArea')[0];
      if (!plotArea) return null;

      const directTitle = chartNode ? directChildrenByLocal(chartNode, 'title')[0] : null;
      const chartTitle = extractChartTitleText(directTitle);

      // Đọc tiêu đề trục giá trị (Y1, Y2) theo axId
      const valAxMap = {};
      const valAxOrder = [];
      findDescendantsByLocal(plotArea, 'valAx').forEach((ax) => {
        const axIdNode = directChildrenByLocal(ax, 'axId')[0];
        const axId = axIdNode ? getAttrAny(axIdNode, ['val']) : '';
        const tNode = directChildrenByLocal(ax, 'title')[0];
        const posNode = directChildrenByLocal(ax, 'axPos')[0];
        const pos = posNode ? getAttrAny(posNode, ['val']) : '';
        if (axId) {
          valAxMap[axId] = { id: axId, title: extractChartTitleText(tNode), pos };
          valAxOrder.push(axId);
        }
      });

      const plotTypes = [
        'barchart',
        'bar3dchart',
        'linechart',
        'line3dchart',
        'areachart',
        'area3dchart',
        'piechart',
        'pie3dchart',
        'doughnutchart'
      ];
      const groups = [];
      for (let i = 0; i < plotArea.childNodes.length; i++) {
        const ch = plotArea.childNodes[i];
        const tag = localTag(ch);
        if (!plotTypes.includes(tag)) continue;

        const barDirNode = directChildrenByLocal(ch, 'barDir')[0];
        const barDir = barDirNode ? getAttrAny(barDirNode, ['val']) : 'col';
        const grpNode = directChildrenByLocal(ch, 'grouping')[0];
        const grouping = grpNode ? getAttrAny(grpNode, ['val']) : 'clustered';
        const axIds = directChildrenByLocal(ch, 'axId').map((n) => getAttrAny(n, ['val'])).filter(Boolean);
        const valAxId = axIds.find((id) => valAxMap[id]) || valAxOrder[groups.length] || '';

        const seriesList = directChildrenByLocal(ch, 'ser').map((ser, sIdx) => {
          const txNode = directChildrenByLocal(ser, 'tx')[0];
          const txArr = readChartCacheArray(txNode, false);
          const name = txArr.filter(Boolean).join(' ') || `Chuỗi ${sIdx + 1}`;
          const catNode = directChildrenByLocal(ser, 'cat')[0] || directChildrenByLocal(ser, 'xVal')[0];
          const valNode = directChildrenByLocal(ser, 'val')[0] || directChildrenByLocal(ser, 'yVal')[0];
          const categories = readChartCacheArray(catNode, false);
          const values = readChartCacheArray(valNode, true);
          return { name, categories, values };
        });
        if (seriesList.some((s) => s.values.some((v) => Number.isFinite(v)))) {
          groups.push({ tag, barDir, grouping, valAxId, seriesList });
        }
      }
      if (!groups.length) return null;

      // Trường hợp 1: Biểu đồ Tròn / Vành khuyên (Pie / Doughnut) — Đen trắng + kí hiệu kẻ gạch chuẩn Địa lí
      if (groups.length === 1 && (groups[0].tag.includes('pie') || groups[0].tag.includes('doughnut'))) {
        const ser = groups[0].seriesList[0];
        const isDoughnut = groups[0].tag.includes('doughnut');
        const items = ser.values
          .map((v, i) => ({ label: ser.categories[i] || `Mục ${i + 1}`, value: Number.isFinite(v) && v > 0 ? v : 0 }))
          .filter((x) => x.value > 0);
        if (!items.length) return null;
        const total = items.reduce((s, x) => s + x.value, 0);
        const W = 680;
        const H = 370;
        const cx = 215;
        const cy = chartTitle ? 202 : 185;
        const r = 128;
        const rIn = isDoughnut ? 56 : 0;
        const patPrefix = 'bwpie' + Math.floor(Math.random() * 9000 + 1000) + '_';
        let angle = -Math.PI / 2;
        const slices = [];
        const labels = [];
        const legends = [];

        items.forEach((it, idx) => {
          const patFill = `url(#${patPrefix}p${idx % 8})`;
          const pct = (it.value / total) * 100;
          const sweep = (it.value / total) * Math.PI * 2;
          const a1 = angle;
          const a2 = angle + sweep;
          const mid = (a1 + a2) / 2;
          angle = a2;

          if (items.length === 1) {
            slices.push(`<circle cx="${cx}" cy="${cy}" r="${r}" fill="${patFill}" stroke="#000000" stroke-width="1.6"/>`);
          } else {
            const x1 = cx + r * Math.cos(a1);
            const y1 = cy + r * Math.sin(a1);
            const x2 = cx + r * Math.cos(a2);
            const y2 = cy + r * Math.sin(a2);
            const large = sweep > Math.PI ? 1 : 0;
            let d;
            if (rIn > 0) {
              const ix1 = cx + rIn * Math.cos(a2);
              const iy1 = cy + rIn * Math.sin(a2);
              const ix2 = cx + rIn * Math.cos(a1);
              const iy2 = cy + rIn * Math.sin(a1);
              d = `M ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} L ${ix1.toFixed(1)} ${iy1.toFixed(1)} A ${rIn} ${rIn} 0 ${large} 0 ${ix2.toFixed(1)} ${iy2.toFixed(1)} Z`;
            } else {
              d = `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
            }
            slices.push(`<path d="${d}" fill="${patFill}" stroke="#000000" stroke-width="1.5"/>`);
          }

          if (pct >= 4.5) {
            const lr = rIn > 0 ? (r + rIn) / 2 : r * 0.65;
            const lx = cx + lr * Math.cos(mid);
            const ly = cy + lr * Math.sin(mid) + 4;
            labels.push(
              `<text x="${lx.toFixed(1)}" y="${ly.toFixed(1)}" text-anchor="middle" font-size="12" font-weight="700" fill="#000000" stroke="#ffffff" stroke-width="3.5" paint-order="stroke">${escSvg(fmtChartNum(pct))}%</text>`
            );
          }

          const legY = (chartTitle ? 88 : 66) + idx * 28;
          if (legY < H - 16) {
            const shortLbl = it.label.length > 26 ? it.label.slice(0, 25) + '…' : it.label;
            legends.push(
              `<rect x="386" y="${legY - 12}" width="20" height="14" fill="${patFill}" stroke="#000000" stroke-width="1.2"/>` +
              `<text x="414" y="${legY}" font-size="12.5" fill="#000000">${escSvg(shortLbl)} <tspan font-weight="700">(${escSvg(fmtChartNum(pct))}% · ${escSvg(fmtChartNum(it.value))})</tspan></text>`
            );
          }
        });

        const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" style="font-family:'Times New Roman',Times,serif;background:#ffffff;">` +
          buildBwSvgPatternDefs(patPrefix) +
          `<rect width="${W}" height="${H}" fill="#ffffff"/>` +
          (chartTitle ? `<text x="${W / 2}" y="30" text-anchor="middle" font-size="15" font-weight="700" fill="#000000">${escSvg(chartTitle)}</text>` : '') +
          slices.join('') + labels.join('') + legends.join('') +
          `</svg>`;
        return {
          src: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg),
          alt: chartTitle || 'Biểu đồ tròn Địa lí',
          caption: chartTitle || '',
          isChart: true
        };
      }

      // Trường hợp 2: Cột / Đường / Miền / Kết hợp Cột + Đường (Đen trắng + kí hiệu kẻ gạch & điểm nối chuẩn Địa lí)
      let categories = [];
      groups.forEach((g) => {
        g.seriesList.forEach((s) => {
          if (s.categories.length > categories.length) categories = s.categories;
        });
      });
      const nCat = Math.max(
        categories.length,
        ...groups.flatMap((g) => g.seriesList.map((s) => s.values.length))
      );
      if (!nCat) return null;
      while (categories.length < nCat) categories.push(String(categories.length + 1));

      // Xác định trục Y trái & trục Y phải (nếu là biểu đồ kết hợp 2 trục)
      const distinctAxes = [];
      groups.forEach((g) => {
        const aid = g.valAxId || '__primary__';
        if (!distinctAxes.includes(aid)) distinctAxes.push(aid);
      });
      const primaryAxId = distinctAxes[0] || '__primary__';
      const hasSecondary = distinctAxes.length > 1;
      const secondaryAxId = hasSecondary ? distinctAxes[1] : '';

      const calcAxisMax = (axId) => {
        let mx = 0;
        groups.forEach((g) => {
          const gid = g.valAxId || '__primary__';
          if (gid !== axId) return;
          if (g.grouping === 'percentStacked') {
            mx = Math.max(mx, 100);
          } else if (g.grouping === 'stacked') {
            for (let c = 0; c < nCat; c++) {
              const sum = g.seriesList.reduce((acc, s) => acc + (Number.isFinite(s.values[c]) && s.values[c] > 0 ? s.values[c] : 0), 0);
              mx = Math.max(mx, sum);
            }
          } else {
            g.seriesList.forEach((s) => {
              s.values.forEach((v) => {
                if (Number.isFinite(v) && v > mx) mx = v;
              });
            });
          }
        });
        return mx === 100 && groups.some((g) => (g.valAxId || '__primary__') === axId && g.grouping === 'percentStacked')
          ? 100
          : niceAxisMax(mx * 1.15);
      };

      const maxY1 = calcAxisMax(primaryAxId);
      const maxY2 = hasSecondary ? calcAxisMax(secondaryAxId) : 0;

      const W = 700;
      const padTop = chartTitle ? 54 : 30;
      const padLeft = 64;
      const padRight = hasSecondary ? 64 : 26;
      const allSeries = groups.flatMap((g) => g.seriesList);
      const legendRows = Math.max(1, Math.ceil(allSeries.length / 2));
      const padBottom = 48 + legendRows * 24;
      const plotW = W - padLeft - padRight;
      const plotH = 258;
      const H = padTop + plotH + padBottom;
      const patPrefix = 'bwch' + Math.floor(Math.random() * 9000 + 1000) + '_';

      const svgParts = [
        buildBwSvgPatternDefs(patPrefix),
        `<rect width="${W}" height="${H}" fill="#ffffff"/>`
      ];
      if (chartTitle) {
        svgParts.push(`<text x="${W / 2}" y="28" text-anchor="middle" font-size="14.5" font-weight="700" fill="#000000">${escSvg(chartTitle)}</text>`);
      }

      // Lưới ngang mảnh & nhãn trục Y đen trắng sắc nét
      const ticks = 5;
      for (let t = 0; t <= ticks; t++) {
        const y = padTop + plotH - (plotH * t) / ticks;
        const v1 = (maxY1 * t) / ticks;
        svgParts.push(
          t === 0
            ? `<line x1="${padLeft}" y1="${y.toFixed(1)}" x2="${padLeft + plotW}" y2="${y.toFixed(1)}" stroke="#000000" stroke-width="1.5"/>`
            : `<line x1="${padLeft}" y1="${y.toFixed(1)}" x2="${padLeft + plotW}" y2="${y.toFixed(1)}" stroke="#cbd5e1" stroke-dasharray="3,3" stroke-width="1"/>`
        );
        svgParts.push(`<line x1="${padLeft - 4}" y1="${y.toFixed(1)}" x2="${padLeft}" y2="${y.toFixed(1)}" stroke="#000000" stroke-width="1.2"/>`);
        svgParts.push(`<text x="${padLeft - 8}" y="${(y + 4).toFixed(1)}" text-anchor="end" font-size="11.5" fill="#000000">${escSvg(fmtChartNum(v1))}</text>`);
        if (hasSecondary) {
          const v2 = (maxY2 * t) / ticks;
          svgParts.push(`<line x1="${padLeft + plotW}" y1="${y.toFixed(1)}" x2="${padLeft + plotW + 4}" y2="${y.toFixed(1)}" stroke="#000000" stroke-width="1.2"/>`);
          svgParts.push(`<text x="${padLeft + plotW + 8}" y="${(y + 4).toFixed(1)}" text-anchor="start" font-size="11.5" fill="#000000">${escSvg(fmtChartNum(v2))}</text>`);
        }
      }
      svgParts.push(`<line x1="${padLeft}" y1="${padTop}" x2="${padLeft}" y2="${padTop + plotH}" stroke="#000000" stroke-width="1.5"/>`);
      if (hasSecondary) {
        svgParts.push(`<line x1="${padLeft + plotW}" y1="${padTop}" x2="${padLeft + plotW}" y2="${padTop + plotH}" stroke="#000000" stroke-width="1.5"/>`);
      }
      const y1Title = (valAxMap[primaryAxId] && valAxMap[primaryAxId].title) || '';
      const y2Title = hasSecondary && valAxMap[secondaryAxId] ? valAxMap[secondaryAxId].title : '';
      if (y1Title) {
        svgParts.push(`<text x="${padLeft - 4}" y="${padTop - 10}" text-anchor="start" font-size="11.5" font-style="italic" fill="#000000">${escSvg(y1Title)}</text>`);
      }
      if (y2Title) {
        svgParts.push(`<text x="${padLeft + plotW + 4}" y="${padTop - 10}" text-anchor="end" font-size="11.5" font-style="italic" fill="#000000">${escSvg(y2Title)}</text>`);
      }

      const stepX = plotW / nCat;
      const xCenter = (ci) => padLeft + stepX * (ci + 0.5);
      const yFor = (val, axId) => {
        const m = hasSecondary && axId === secondaryAxId ? maxY2 : maxY1;
        const clamped = Math.max(0, Number.isFinite(val) ? val : 0);
        return padTop + plotH - (clamped / (m || 1)) * plotH;
      };

      // Nhãn trục X
      const longCats = categories.some((c) => String(c).length > 9) && nCat > 6;
      categories.forEach((cat, ci) => {
        const cx = xCenter(ci);
        const lbl = String(cat || '').length > 16 ? String(cat).slice(0, 15) + '…' : String(cat || '');
        if (longCats) {
          svgParts.push(`<text x="${cx.toFixed(1)}" y="${padTop + plotH + 16}" text-anchor="end" transform="rotate(-25 ${cx.toFixed(1)} ${padTop + plotH + 16})" font-size="11.5" fill="#000000">${escSvg(lbl)}</text>`);
        } else {
          svgParts.push(`<text x="${cx.toFixed(1)}" y="${padTop + plotH + 19}" text-anchor="middle" font-size="12" font-weight="700" fill="#000000">${escSvg(lbl)}</text>`);
        }
      });

      // Vẽ từng nhóm biểu đồ (Area -> Bar -> Line) bằng họa tiết đen trắng & kí hiệu điểm
      const orderedGroups = [...groups].sort((a, b) => {
        const rank = (g) => (g.tag.includes('area') ? 0 : g.tag.includes('bar') ? 1 : 2);
        return rank(a) - rank(b);
      });

      const legendEntries = [];
      let patCursor = 0;
      let lineCursor = 0;

      orderedGroups.forEach((g) => {
        const axId = g.valAxId || '__primary__';
        const isStacked = g.grouping === 'stacked' || g.grouping === 'percentStacked';
        const isPct = g.grouping === 'percentStacked';

        if (g.tag.includes('bar')) {
          const sCount = g.seriesList.length;
          const groupW = Math.min(stepX * 0.72, isStacked ? 54 : Math.max(36, sCount * 30));
          const barW = isStacked ? groupW : Math.max(12, (groupW - (sCount - 1) * 4) / sCount);
          const baseTotals = new Array(nCat).fill(0);
          const colSums = new Array(nCat).fill(0);
          if (isPct) {
            for (let c = 0; c < nCat; c++) {
              colSums[c] = g.seriesList.reduce((acc, s) => acc + (Number.isFinite(s.values[c]) && s.values[c] > 0 ? s.values[c] : 0), 0) || 1;
            }
          }
          g.seriesList.forEach((s, si) => {
            const pIdx = patCursor++ % 8;
            const patFill = `url(#${patPrefix}p${pIdx})`;
            legendEntries.push({ name: s.name, patFill, kind: 'bar' });
            for (let c = 0; c < nCat; c++) {
              const rawV = s.values[c];
              if (!Number.isFinite(rawV) || rawV <= 0) continue;
              const plotV = isPct ? (rawV / colSums[c]) * 100 : rawV;
              const bx = isStacked
                ? xCenter(c) - barW / 2
                : xCenter(c) - groupW / 2 + si * (barW + 4);
              const yBottom = isStacked ? yFor(baseTotals[c], axId) : padTop + plotH;
              const yTop = isStacked ? yFor(baseTotals[c] + plotV, axId) : yFor(plotV, axId);
              const bh = Math.max(1, yBottom - yTop);
              if (isStacked) baseTotals[c] += plotV;
              svgParts.push(`<rect x="${bx.toFixed(1)}" y="${yTop.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" fill="${patFill}" stroke="#000000" stroke-width="1.3"/>`);
              if (isStacked) {
                if (bh >= 16) {
                  svgParts.push(`<text x="${(bx + barW / 2).toFixed(1)}" y="${(yTop + bh / 2 + 4).toFixed(1)}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#000000" stroke="#ffffff" stroke-width="3" paint-order="stroke">${escSvg(fmtChartNum(plotV))}</text>`);
                }
              } else if (nCat * sCount <= 20) {
                svgParts.push(`<text x="${(bx + barW / 2).toFixed(1)}" y="${(yTop - 5).toFixed(1)}" text-anchor="middle" font-size="10.5" font-weight="700" fill="#000000" stroke="#ffffff" stroke-width="3" paint-order="stroke">${escSvg(fmtChartNum(rawV))}</text>`);
              }
            }
          });
        } else if (g.tag.includes('area')) {
          const prevY = new Array(nCat).fill(0);
          const colSums = new Array(nCat).fill(0);
          if (isPct) {
            for (let c = 0; c < nCat; c++) {
              colSums[c] = g.seriesList.reduce((acc, s) => acc + (Number.isFinite(s.values[c]) && s.values[c] > 0 ? s.values[c] : 0), 0) || 1;
            }
          }
          g.seriesList.forEach((s) => {
            const pIdx = patCursor++ % 8;
            const patFill = `url(#${patPrefix}p${pIdx})`;
            legendEntries.push({ name: s.name, patFill, kind: 'bar' });
            const topPts = [];
            const botPts = [];
            for (let c = 0; c < nCat; c++) {
              const rawV = Number.isFinite(s.values[c]) && s.values[c] > 0 ? s.values[c] : 0;
              const plotV = isPct ? (rawV / colSums[c]) * 100 : rawV;
              const lowVal = isStacked ? prevY[c] : 0;
              const highVal = isStacked ? prevY[c] + plotV : plotV;
              if (isStacked) prevY[c] = highVal;
              topPts.push(`${xCenter(c).toFixed(1)},${yFor(highVal, axId).toFixed(1)}`);
              botPts.unshift(`${xCenter(c).toFixed(1)},${yFor(lowVal, axId).toFixed(1)}`);
            }
            svgParts.push(`<polygon points="${topPts.concat(botPts).join(' ')}" fill="${patFill}" stroke="#000000" stroke-width="1.4"/>`);
          });
        } else {
          // Biểu đồ Đường (Line) đen trắng: đường liền / nét đứt + kí hiệu hình học (○ ■ △ ◆ ✕)
          g.seriesList.forEach((s) => {
            const lIdx = lineCursor++;
            const dash = BW_LINE_DASHES[lIdx % BW_LINE_DASHES.length];
            legendEntries.push({ name: s.name, lineIdx: lIdx, dash, kind: 'line' });
            const pts = [];
            for (let c = 0; c < nCat; c++) {
              if (!Number.isFinite(s.values[c])) continue;
              pts.push({ x: xCenter(c), y: yFor(s.values[c], axId), v: s.values[c] });
            }
            if (pts.length >= 2) {
              const dashAttr = dash ? ` stroke-dasharray="${dash}"` : '';
              svgParts.push(`<polyline fill="none" stroke="#000000" stroke-width="2.2"${dashAttr} points="${pts.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ')}"/>`);
            }
            pts.forEach((p) => {
              svgParts.push(renderBwMarkerSvg(p.x, p.y, lIdx, 4.3));
              if (pts.length <= 10) {
                svgParts.push(`<text x="${p.x.toFixed(1)}" y="${(p.y - 9).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="700" fill="#000000" stroke="#ffffff" stroke-width="3.2" paint-order="stroke">${escSvg(fmtChartNum(p.v))}</text>`);
              }
            });
          });
        }
      });

      // Chú giải (Legend) bằng ô kí hiệu kẻ gạch & nét đường/điểm hình học chuẩn Địa lí
      const legStartY = padTop + plotH + (longCats ? 50 : 40);
      const legCols = Math.min(2, Math.max(1, legendEntries.length));
      const colW = (W - 60) / legCols;
      legendEntries.forEach((le, i) => {
        const row = Math.floor(i / legCols);
        const col = i % legCols;
        const lx = 36 + col * colW;
        const ly = legStartY + row * 22;
        const txt = le.name.length > 36 ? le.name.slice(0, 35) + '…' : le.name;
        if (le.kind === 'line') {
          const dashAttr = le.dash ? ` stroke-dasharray="${le.dash}"` : '';
          svgParts.push(`<line x1="${lx}" y1="${ly - 4}" x2="${lx + 26}" y2="${ly - 4}" stroke="#000000" stroke-width="2"${dashAttr}/>`);
          svgParts.push(renderBwMarkerSvg(lx + 13, ly - 4, le.lineIdx, 3.6));
          svgParts.push(`<text x="${lx + 34}" y="${ly}" font-size="12" fill="#000000">${escSvg(txt)}</text>`);
        } else {
          svgParts.push(`<rect x="${lx}" y="${ly - 12}" width="22" height="14" fill="${le.patFill}" stroke="#000000" stroke-width="1.2"/>`);
          svgParts.push(`<text x="${lx + 30}" y="${ly}" font-size="12" fill="#000000">${escSvg(txt)}</text>`);
        }
      });

      const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" style="font-family:'Times New Roman',Times,serif;background:#ffffff;">${svgParts.join('')}</svg>`;
      return {
        src: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg),
        alt: chartTitle || 'Biểu đồ Địa lí',
        caption: chartTitle || '',
        isChart: true
      };
    } catch (_) {
      return null;
    }
  }

  async function resolveMediaByRelId(rId, zip, relsMap, mediaCache) {
    if (!rId || !relsMap[rId]) return null;
    const rel = relsMap[rId];
    const target = rel.target;
    if (!target) return null;
    if (Object.prototype.hasOwnProperty.call(mediaCache, target)) {
      return mediaCache[target];
    }
    const entry = zip.file(target);
    if (!entry) {
      mediaCache[target] = null;
      return null;
    }
    try {
      // 1. Biểu đồ Word/Excel gốc (word/charts/chart*.xml)
      if (/charts\/chart\d+\.xml$/i.test(target) || String(rel.type || '').toLowerCase().includes('/chart')) {
        const xmlStr = await entry.async('string');
        const chartObj = parseWordChartXmlToSvgDataUrl(xmlStr);
        mediaCache[target] = chartObj;
        return chartObj;
      }
      // 2. Hình ảnh nhúng (word/media/image*.png|jpg|webp|gif|bmp|svg)
      const mime = mimeFromExt(target);
      if (!mime) {
        mediaCache[target] = null;
        return null;
      }
      if (mime === 'image/svg+xml') {
        const svgStr = await entry.async('string');
        const imgObj = {
          src: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgStr),
          alt: 'Biểu đồ / Hình minh họa Địa lí',
          caption: ''
        };
        mediaCache[target] = imgObj;
        return imgObj;
      }
      const b64 = await entry.async('base64');
      const rawUrl = `data:${mime};base64,${b64}`;
      const optUrl = await optimizeImageDataUrl(rawUrl, mime);
      const imgObj = {
        src: optUrl,
        alt: 'Biểu đồ / Hình minh họa Địa lí',
        caption: ''
      };
      mediaCache[target] = imgObj;
      return imgObj;
    } catch (_) {
      mediaCache[target] = null;
      return null;
    }
  }

  async function extractImagesFromNode(node, zip, relsMap, mediaCache) {
    const found = [];
    const seenTargets = new Set();

    const walk = async (el) => {
      if (!el || el.nodeType !== 1) return;
      const tag = localTag(el);

      // Tránh lấy trùng lặp trong <mc:AlternateContent>: ưu tiên Choice, chỉ dùng Fallback khi Choice không có hình/biểu đồ
      if (tag === 'alternatecontent') {
        const choice = directChildrenByLocal(el, 'choice')[0];
        const beforeCount = found.length;
        if (choice) await walk(choice);
        if (found.length === beforeCount) {
          const fallback = directChildrenByLocal(el, 'fallback')[0];
          if (fallback) await walk(fallback);
        }
        return;
      }

      if (tag === 'chart') {
        const rId = getAttrAny(el, ['r:id', 'id']);
        if (rId && relsMap[rId] && !seenTargets.has(relsMap[rId].target)) {
          const item = await resolveMediaByRelId(rId, zip, relsMap, mediaCache);
          if (item) {
            seenTargets.add(relsMap[rId].target);
            found.push(Object.assign({}, item));
          }
        }
        return;
      }

      if (tag === 'blip' || tag === 'imagedata' || tag === 'svgblip') {
        const rId = getAttrAny(el, ['r:embed', 'embed', 'r:id', 'id', 'o:relid', 'relid', 'r:link']);
        if (rId && relsMap[rId] && !seenTargets.has(relsMap[rId].target)) {
          const item = await resolveMediaByRelId(rId, zip, relsMap, mediaCache);
          if (item) {
            seenTargets.add(relsMap[rId].target);
            found.push(Object.assign({}, item));
            return;
          }
        }
        // Nếu <a:blip> trỏ tới định dạng không hiển thị trực tiếp (VD: .emf/.wmf), tiếp tục duyệt con (<a:extLst>/<asvg:svgBlip>) để tìm ảnh thay thế!
      }

      for (let i = 0; i < el.childNodes.length; i++) {
        const ch = el.childNodes[i];
        if (ch.nodeType === 1) await walk(ch);
      }
    };

    await walk(node);
    return found;
  }

  async function parseParagraphNode(p, zip, relsMap, mediaCache) {
    const pPr = directChildrenByLocal(p, 'pPr')[0] || null;
    let style = '';
    let ilvl = -1;
    let align = '';
    if (pPr) {
      const pStyle = getFirstByLocal(pPr, 'pStyle');
      if (pStyle) style = pStyle.getAttribute('w:val') || pStyle.getAttribute('val') || '';
      const ilvlNode = getFirstByLocal(pPr, 'ilvl');
      if (ilvlNode) ilvl = parseInt(ilvlNode.getAttribute('w:val') || ilvlNode.getAttribute('val') || '0', 10);
      const jcNode = getFirstByLocal(pPr, 'jc');
      if (jcNode) align = (jcNode.getAttribute('w:val') || jcNode.getAttribute('val') || '').toLowerCase();
    }

    const runs = [];
    let fullText = '';
    let boldChars = 0;
    let totalNonSpace = 0;
    let hasUnderline = false;

    const rNodes = getAllByLocal(p, 'r');
    rNodes.forEach((r) => {
      // Bỏ qua text bên trong <mc:Fallback> nếu đã có <mc:Choice> hoặc văn bản rác trong đồ họa
      let parentCheck = r.parentNode;
      while (parentCheck && parentCheck !== p) {
        const pt = localTag(parentCheck);
        if (pt === 'fallback' || pt === 'txbxcontent') return;
        parentCheck = parentCheck.parentNode;
      }
      const rPr = getFirstByLocal(r, 'rPr');
      const bold = hasBoldPr(rPr);
      const underline = hasUnderlinePr(rPr);
      let rText = '';
      Array.from(r.childNodes).forEach((ch) => {
        const ln = localTag(ch);
        if (ln === 't') rText += ch.textContent || '';
        else if (ln === 'tab') rText += '\t';
        else if (ln === 'br' || ln === 'cr') rText += '\n';
      });
      if (!rText) return;
      const start = fullText.length;
      fullText += rText;
      const end = fullText.length;
      const trimmedLen = rText.replace(/\s+/g, '').length;
      totalNonSpace += trimmedLen;
      if (bold) boldChars += trimmedLen;
      if (underline && trimmedLen > 0) hasUnderline = true;
      runs.push({ text: rText, start, end, bold, underline });
    });

    const images = await extractImagesFromNode(p, zip, relsMap, mediaCache);
    const cleanText = fullText.replace(/\u00A0/g, ' ').trim();
    if (!cleanText && !images.length) return null;

    return {
      kind: cleanText ? 'paragraph' : 'image',
      text: cleanText,
      rawText: fullText,
      style,
      ilvl,
      align,
      runs,
      hasUnderline,
      isAllBold: totalNonSpace > 0 && boldChars / totalNonSpace >= 0.72,
      images
    };
  }

  async function parseTableBlock(tbl, zip, relsMap, mediaCache) {
    const trNodes = directChildrenByLocal(tbl, 'tr');
    if (!trNodes.length) return null;

    const rawRows = [];
    const activeVMerge = []; // theo chỉ số cột logic -> cell gốc đang gộp dọc
    const allCellParas = [];
    const allImages = [];

    for (let rIdx = 0; rIdx < trNodes.length; rIdx++) {
      const tr = trNodes[rIdx];
      const tcNodes = directChildrenByLocal(tr, 'tc');
      const rowCells = [];
      let colCursor = 0;

      for (let cIdx = 0; cIdx < tcNodes.length; cIdx++) {
        const tc = tcNodes[cIdx];
        const tcPr = directChildrenByLocal(tc, 'tcPr')[0] || null;
        let colspan = 1;
        let vMergeState = 'none'; // 'none' | 'restart' | 'continue'
        if (tcPr) {
          const gs = getFirstByLocal(tcPr, 'gridSpan');
          if (gs) colspan = Math.max(1, parseInt(gs.getAttribute('w:val') || gs.getAttribute('val') || '1', 10));
          const vm = getFirstByLocal(tcPr, 'vMerge');
          if (vm) {
            const vVal = (vm.getAttribute('w:val') || vm.getAttribute('val') || '').toLowerCase();
            vMergeState = vVal === 'restart' ? 'restart' : 'continue';
          }
        }

        // Thu thập tất cả đoạn văn và hình/biểu đồ trong ô
        const cellPs = directChildrenByLocal(tc, 'p');
        const parsedCellPs = [];
        const cellImages = [];
        for (let pi = 0; pi < cellPs.length; pi++) {
          const parsedP = await parseParagraphNode(cellPs[pi], zip, relsMap, mediaCache);
          if (parsedP) {
            parsedCellPs.push(parsedP);
            if (parsedP.images && parsedP.images.length) {
              cellImages.push(...parsedP.images);
            }
          }
        }
        const cellText = parsedCellPs.map((x) => x.text).filter(Boolean).join('\n').trim();
        const isBold = parsedCellPs.length > 0 && parsedCellPs.every((x) => !x.text || x.isAllBold);
        const align = (parsedCellPs.find((x) => x.align) || {}).align || '';

        if (vMergeState === 'continue' && activeVMerge[colCursor]) {
          activeVMerge[colCursor].rowspan = (activeVMerge[colCursor].rowspan || 1) + 1;
          if (cellText && !activeVMerge[colCursor].text) {
            activeVMerge[colCursor].text = cellText;
          }
          colCursor += colspan;
          continue;
        }

        const cellObj = {
          text: cellText,
          colspan,
          rowspan: 1,
          bold: isBold,
          align
        };
        if (cellImages.length) {
          cellImages.forEach((im) => {
            if (!im.caption && cellText && cellText.length <= 120) im.caption = cellText;
            allImages.push(im);
          });
        }
        if (parsedCellPs.length) allCellParas.push(...parsedCellPs);

        rowCells.push(cellObj);
        for (let k = 0; k < colspan; k++) {
          activeVMerge[colCursor + k] = vMergeState === 'restart' ? cellObj : null;
        }
        colCursor += colspan;
      }

      if (rowCells.length) rawRows.push(rowCells);
    }

    // 1. Kiểm tra nếu là BẢNG DÀN TRANG ĐÁP ÁN (VD: bảng 2x2 hoặc 1x4 chứa A. B. C. D. hoặc a) b) c) d))
    const textParas = allCellParas.filter((p) => p.text);
    const optHits = textParas.filter((p) => /^(\*?\s*[A-Da-d])\s*[\.\)]\s+/.test(p.text)).length;
    if (!allImages.length && textParas.length >= 2 && optHits >= 2 && optHits >= textParas.length * 0.75) {
      return { kind: 'option_table', paragraphs: textParas };
    }

    // 2. Kiểm tra nếu là BẢNG KHUNG CHỨA BIỂU ĐỒ / HÌNH ẢNH (không phải bảng số liệu nhiều hàng)
    const nonEmptyTextCells = rawRows.flat().filter((c) => c.text).length;
    const numericCells = rawRows.flat().filter((c) => /\d/.test(c.text) && /^[\d\s.,%+\-–()]+$/.test(c.text)).length;
    if (allImages.length > 0 && rawRows.length <= 2 && numericCells < 3 && nonEmptyTextCells <= allImages.length * 2) {
      return { kind: 'image', text: '', images: allImages };
    }

    if (!rawRows.length) return null;

    // 3. Bảng số liệu chuẩn Địa lí (tự nhận diện 1 hay 2 hàng tiêu đề nếu hàng đầu có gộp cột/gộp dòng)
    const firstRowHasMerge = rawRows.length > 1 && rawRows[0].some((c) => c.colspan > 1 || c.rowspan > 1);
    const headerRows = firstRowHasMerge ? 2 : 1;

    return {
      kind: 'table',
      text: '',
      table: {
        caption: '',
        note: '',
        headerRows,
        rows: rawRows
      },
      images: allImages
    };
  }

  /**
   * Đọc file .docx theo đúng thứ tự tài liệu -> danh sách khối: đoạn văn, bảng số liệu (<w:tbl>) và hình/biểu đồ (<w:drawing>, <c:chart>)
   */
  async function readDocxFile(file) {
    if (typeof window.JSZip === 'undefined') {
      throw new Error('Thư viện đọc file Word (JSZip) chưa tải xong. Vui lòng kiểm tra kết nối mạng và thử lại.');
    }
    const buf = await file.arrayBuffer();
    const zip = await window.JSZip.loadAsync(buf);
    const docEntry = zip.file('word/document.xml');
    if (!docEntry) throw new Error('File .docx không hợp lệ (không tìm thấy word/document.xml).');
    const xmlStr = await docEntry.async('string');
    const parser = new DOMParser();
    const xml = parser.parseFromString(xmlStr, 'application/xml');
    const relsMap = await loadDocxRels(zip);
    const mediaCache = {};

    const body = getFirstByLocal(xml, 'body') || xml.documentElement;
    const blocks = [];

    const walkBodyChildren = async (container) => {
      if (!container || !container.childNodes) return;
      for (let i = 0; i < container.childNodes.length; i++) {
        const node = container.childNodes[i];
        if (node.nodeType !== 1) continue;
        const tag = localTag(node);
        if (tag === 'p') {
          const pBlock = await parseParagraphNode(node, zip, relsMap, mediaCache);
          if (pBlock) blocks.push(pBlock);
        } else if (tag === 'tbl') {
          const tblBlock = await parseTableBlock(node, zip, relsMap, mediaCache);
          if (!tblBlock) continue;
          if (tblBlock.kind === 'option_table') {
            blocks.push(...tblBlock.paragraphs);
          } else {
            blocks.push(tblBlock);
          }
        } else if (tag === 'sdt') {
          const sdtContent = directChildrenByLocal(node, 'sdtcontent')[0];
          if (sdtContent) await walkBodyChildren(sdtContent);
        } else if (tag === 'ins' || tag === 'smarttag' || tag === 'customxml') {
          await walkBodyChildren(node);
        }
      }
    };

    await walkBodyChildren(body);
    return blocks;
  }

  /**
   * Kiểm tra 1 khoảng ký tự [start, end) trong đoạn có chứa ký tự được gạch chân không
   */
  function spanHasUnderline(para, start, end) {
    if (!para || !para.runs) return false;
    return para.runs.some((r) => {
      if (!r.underline) return false;
      const overlapStart = Math.max(r.start, start);
      const overlapEnd = Math.min(r.end, end);
      if (overlapEnd <= overlapStart) return false;
      const slice = para.rawText.slice(overlapStart, overlapEnd);
      return slice.replace(/\s+/g, '').length > 0;
    });
  }

  // Trích các phương án A. B. C. D. nằm trên 1 dòng hoặc nhiều dòng (dùng chung cho Đề thi & Ngân hàng TN)
  function extractInlineMcqOptions(para) {
    const text = para.rawText || para.text || '';
    const regex = /(?:^|\s)\*?([A-D])[\.\)]\s+/g;
    const matches = [];
    let m;
    while ((m = regex.exec(text)) !== null) {
      const letterIdx = m.index + m[0].indexOf(m[1]);
      matches.push({ letter: m[1], start: letterIdx, contentStart: m.index + m[0].length, isStar: m[0].includes('*') });
    }
    if (!matches.length) return null;

    const results = [];
    for (let i = 0; i < matches.length; i++) {
      const cur = matches[i];
      const nextStart = i + 1 < matches.length ? matches[i + 1].start : text.length;
      const optText = text.slice(cur.contentStart, nextStart).trim();
      const isUnderlined = cur.isStar || spanHasUnderline(para, cur.start, nextStart);
      results.push({
        idx: 'ABCD'.indexOf(cur.letter),
        text: optText,
        underlined: isUnderlined
      });
    }
    return results;
  }

  // ==================== 1. PHÂN TÍCH BÀI LÝ THUYẾT TỪ WORD ====================
  function detectTheoryLevel(p, hasRomanHeadings) {
    const st = (p.style || '').toLowerCase();
    const t = p.text;
    if (st.includes('title') || st === 'heading1' || st === 'heading 1') return 1;
    if (st === 'heading2' || st === 'heading 2') return 2;
    if (st === 'heading3' || st === 'heading 3') return 3;

    // Bậc 1: Phần / Chương / Số La Mã; nếu bài không dùng số La Mã (kiểu SGK mới) thì 1., 2., 3. là Bậc 1
    if (/^(PHẦN|CHƯƠNG|BÀI)\s+[IVX0-9]+/i.test(t) || /^[IVX]+\.\s+/.test(t)) return 1;
    if (!hasRomanHeadings && /^\d+\.\s+/.test(t)) return 1;

    // Bậc 2: 1., 2. (khi có số La Mã), hoặc a), b), a., b., hoặc tiêu đề in đậm ngắn, hoặc dòng ngắn kết thúc bằng dấu ':'
    if (/^\d+\.\s+/.test(t) || /^\d+\.\d+[\.\)]\s+/.test(t)) return 2;
    if (/^[a-zA-Z]\)\s+|^[a-z]\.\s+/.test(t) && t.length < 110) return 2;
    if (p.isAllBold && t.length < 105 && !/^[-+•*–]/.test(t)) return 2;
    if (/^[^:]{4,68}:$/.test(t.replace(/^[-+•*–]\s+/, '').trim())) return 2;

    // Bậc 3 phụ (ý con lùi vào)
    if (/^[+•*◦▪=>→]\s*/.test(t) || p.ilvl >= 2) return 4;
    return 3;
  }

  function parseTheoryFromParagraphs(paragraphs, options = {}) {
    const grade = options.grade || '12';
    const topic = options.topic || 'Chuyên đề giáo viên tải lên';
    let title = options.title || '';

    const work = [...paragraphs];
    if (!title && work.length) {
      const firstTextIdx = work.findIndex((x) => x && x.text && x.kind !== 'table' && x.kind !== 'image');
      if (firstTextIdx >= 0) {
        title = work[firstTextIdx].text.replace(/^(BÀI\s+\d+[:.\s-]*)/i, '').trim() || work[firstTextIdx].text;
        if (work.length > 1) work.splice(firstTextIdx, 1);
      }
    }
    if (!title) title = 'Bài giảng Lý thuyết Địa lí ' + grade;

    const hasRomanHeadings = work.some((p) => p && p.text && (/^[IVX]+\.\s+/.test(p.text) || /^(PHẦN|CHƯƠNG)\s+[IVX0-9]+/i.test(p.text)));

    const sections = [];
    let curSec = null;
    let curSub = null;
    const keywordSet = new Set();

    const ensureSec = (heading) => {
      curSec = { heading: heading || '1. Nội dung trọng tâm', subgroups: [], bullets: [], tables: [], images: [] };
      sections.push(curSec);
      curSub = null;
    };

    work.forEach((p) => {
      if (!p) return;
      if (p.kind === 'table' && p.table) {
        if (!curSec) ensureSec('I. Kiến thức trọng tâm');
        curSec.tables.push(p.table);
        if (p.images && p.images.length) curSec.images.push(...p.images);
        return;
      }
      if (p.kind === 'image' || (!p.text && p.images && p.images.length)) {
        if (!curSec) ensureSec('I. Kiến thức trọng tâm');
        if (p.images && p.images.length) curSec.images.push(...p.images);
        return;
      }
      if (!p.text) return;

      (p.runs || []).forEach((r) => {
        const cleaned = r.text.trim().replace(/^[-+•*:,;.\s]+|[:,;.\s]+$/g, '');
        if ((r.bold || r.underline) && cleaned.length >= 3 && cleaned.length <= 36 && !/^(I+|V|X|\d+|[a-d])[\.\)]?$/i.test(cleaned)) {
          if (keywordSet.size < 10) keywordSet.add(cleaned);
        }
      });

      const lvl = detectTheoryLevel(p, hasRomanHeadings);
      const rawClean = p.text.trim();
      const cleanLine = rawClean.replace(/^[-–]\s+/, '').trim();

      if (lvl === 1) {
        ensureSec(cleanLine.replace(/^[+•*]\s+/, ''));
      } else if (lvl === 2) {
        if (!curSec) ensureSec('I. Kiến thức trọng tâm');
        curSub = { title: cleanLine.replace(/^[+•*]\s+/, ''), items: [] };
        curSec.subgroups.push(curSub);
      } else if (lvl === 4) {
        if (!curSec) ensureSec('I. Kiến thức trọng tâm');
        const subText = '+ ' + rawClean.replace(/^[+•*◦▪=>→\-–]\s*/, '').trim();
        if (curSub) curSub.items.push(subText);
        else curSec.bullets.push(subText);
      } else {
        if (!curSec) ensureSec('I. Kiến thức trọng tâm');
        if (curSub) {
          curSub.items.push(cleanLine);
        } else {
          curSec.bullets.push(cleanLine);
        }
      }
      if (p.images && p.images.length) {
        if (!curSec) ensureSec('I. Kiến thức trọng tâm');
        curSec.images.push(...p.images);
      }
    });

    if (!sections.length) {
      ensureSec('I. Nội dung bài học');
      curSec.bullets.push('Không tìm thấy đoạn nội dung chi tiết trong tài liệu.');
    }

    // Dựng Sơ đồ tư duy (Mindmap) phân cấp trực quan từ cấu trúc vừa phân tích
    const branches = sections.map((sec) => {
      const leaves = [];
      sec.subgroups.forEach((sg) => {
        leaves.push(sg.title.length > 52 ? sg.title.slice(0, 50) + '…' : sg.title);
      });
      if (!leaves.length) {
        sec.bullets.slice(0, 4).forEach((b) => {
          leaves.push(b.length > 50 ? b.slice(0, 48) + '…' : b);
        });
      }
      return {
        title: sec.heading.length > 42 ? sec.heading.slice(0, 40) + '…' : sec.heading,
        leaves: leaves.length ? leaves : ['Nội dung chi tiết']
      };
    });

    const keywords = Array.from(keywordSet);
    if (!keywords.length) {
      sections.slice(0, 5).forEach((s) => keywords.push(s.heading.replace(/^[IVX\d\.\s]+/, '').slice(0, 28)));
    }

    return {
      id: 'custom-th-' + Date.now(),
      isCustom: true,
      grade: String(grade),
      topic,
      title,
      duration: 'Bài giảng GV',
      summary: 'Nắm vững kiến thức lí thuyết.',
      sections,
      keywords,
      memoryTip: 'Ôn theo thứ tự: Đọc Mục lục nhanh để nhớ khung ý lớn (Bậc 1) → Ý chính (Bậc 2) → Dùng nút Highlight đánh dấu ý phụ dễ nhầm!',
      mindmap: {
        root: title.length > 36 ? title.slice(0, 34) + '…' : title,
        branches
      },
      videoSteps: sections.slice(0, 4).map((sec, i) => ({
        time: `Mục ${i + 1}`,
        title: sec.heading,
        script: (sec.subgroups[0]?.items[0] || sec.subgroups[0]?.title || sec.bullets[0] || sec.heading)
      }))
    };
  }

  function parseTheoryFromPlainText(text, options = {}) {
    const lines = String(text || '')
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    const paragraphs = lines.map((line) => ({
      text: line,
      rawText: line,
      style: '',
      ilvl: /^[-+•*–]/.test(line) ? 1 : 0,
      runs: [{ text: line, start: 0, end: line.length, bold: /^[IVX]+\.|^\d+\./.test(line), underline: false }],
      hasUnderline: false,
      isAllBold: /^[IVX]+\.|^\d+\./.test(line)
    }));
    return parseTheoryFromParagraphs(paragraphs, options);
  }

  // ==================== 2. PHÂN TÍCH ĐỀ THI 3 PHẦN (18 - 4 - 6) TỪ WORD ====================
  function isSourceOrUnitLine(text) {
    const t = String(text || '').trim();
    return /^\(?\s*(?:Nguồn|Theo|Đơn\s*vị|Ghi\s*chú|Chú\s*thích)\s*[:]/i.test(t);
  }

  function isSharedMediaLeadIn(text) {
    const norm = stripAccents(text);
    if (!norm) return false;
    const hasMediaWord = /(bang so lieu|bang thong ke|bieu do|luoc do|hinh ve|so do|hinh\s*\d)/.test(norm);
    const hasRefWord = /(dua vao|can cu vao|tra loi|dung cho|su dung|cho bang|cho bieu do|quan sat)/.test(norm);
    return hasMediaWord && hasRefWord;
  }

  function extractTargetQuestionNums(text) {
    const norm = stripAccents(text);
    const nums = new Set();
    const rangeM = norm.match(/cau\s*(\d+)\s*(?:den|toi|\-|–|~)\s*(?:cau\s*)?(\d+)/);
    if (rangeM) {
      const a = parseInt(rangeM[1], 10);
      const b = parseInt(rangeM[2], 10);
      if (a > 0 && b >= a && b - a <= 10) {
        for (let i = a; i <= b; i++) nums.add(i);
      }
    }
    const listM = norm.match(/(?:cac\s*)?cau\s*([0-9,\sva&]+)/);
    if (listM && !nums.size) {
      (listM[1].match(/\d+/g) || []).forEach((n) => {
        const v = parseInt(n, 10);
        if (v > 0 && v <= 120) nums.add(v);
      });
    }
    return Array.from(nums);
  }

  function cloneMediaPayload(src) {
    if (!src) return { tables: [], images: [], mediaBlocks: [] };
    return {
      tables: (src.tables || []).map((tb) => JSON.parse(JSON.stringify(tb))),
      images: (src.images || []).map((im) => Object.assign({}, im)),
      mediaBlocks: (src.mediaBlocks || []).map((mb) => JSON.parse(JSON.stringify(mb)))
    };
  }

  function pushMediaToTarget(target, block) {
    if (!target || !block) return;
    if (!target.tables) target.tables = [];
    if (!target.images) target.images = [];
    if (!target.mediaBlocks) target.mediaBlocks = [];
    if (block.kind === 'table' && block.table) {
      const tblCopy = JSON.parse(JSON.stringify(block.table));
      target.tables.push(tblCopy);
      target.mediaBlocks.push({ type: 'table', table: tblCopy });
      if (block.images && block.images.length) {
        block.images.forEach((im) => {
          const imCopy = Object.assign({}, im);
          target.images.push(imCopy);
          target.mediaBlocks.push({ type: 'image', image: imCopy });
        });
      }
      target.hasMedia = true;
    } else if (block.images && block.images.length) {
      block.images.forEach((im) => {
        const imCopy = Object.assign({}, im);
        target.images.push(imCopy);
        target.mediaBlocks.push({ type: 'image', image: imCopy });
      });
      target.hasMedia = true;
    }
  }

  function attachNoteToLastMedia(target, noteText) {
    if (!target || !target.mediaBlocks || !target.mediaBlocks.length) return false;
    const last = target.mediaBlocks[target.mediaBlocks.length - 1];
    if (last.type === 'table' && last.table) {
      last.table.note = last.table.note ? `${last.table.note} · ${noteText}` : noteText;
      if (target.tables && target.tables.length) {
        target.tables[target.tables.length - 1].note = last.table.note;
      }
      return true;
    }
    if (last.type === 'image' && last.image) {
      last.image.caption = last.image.caption ? `${last.image.caption} ${noteText}` : noteText;
      if (target.images && target.images.length) {
        target.images[target.images.length - 1].caption = last.image.caption;
      }
      return true;
    }
    return false;
  }

  function applyPendingSharedToQuestion(qObj, pendingShared, qNum) {
    if (!pendingShared || (!pendingShared.tables.length && !pendingShared.images.length)) return pendingShared;
    const targets = pendingShared.targetNums || [];
    const applies = targets.length ? targets.includes(qNum) : pendingShared.usedCount === 0;
    if (!applies) {
      if (targets.length && qNum > Math.max(...targets)) return null;
      return pendingShared;
    }
    const cloned = cloneMediaPayload(pendingShared);
    qObj.tables = [...cloned.tables, ...(qObj.tables || [])];
    qObj.images = [...cloned.images, ...(qObj.images || [])];
    qObj.mediaBlocks = [...cloned.mediaBlocks, ...(qObj.mediaBlocks || [])];
    qObj.hasMedia = qObj.mediaBlocks.length > 0;
    if (pendingShared.intro && !qObj.stem) {
      qObj.stem = pendingShared.intro;
    } else if (pendingShared.intro && qObj.stem && !stripAccents(qObj.stem).includes('bang') && !stripAccents(qObj.stem).includes('bieu do')) {
      qObj.stemAfter = qObj.stemAfter ? `${qObj.stem} ${qObj.stemAfter}` : qObj.stem;
      qObj.stem = pendingShared.intro;
    }
    pendingShared.usedCount = (pendingShared.usedCount || 0) + 1;
    if (!targets.length) return null;
    if (pendingShared.usedCount >= targets.length) return null;
    return pendingShared;
  }

  function buildMediaFields(cur) {
    const out = {};
    if (cur.tables && cur.tables.length) out.tables = cur.tables;
    if (cur.images && cur.images.length) out.images = cur.images;
    if (cur.mediaBlocks && cur.mediaBlocks.length) out.mediaBlocks = cur.mediaBlocks;
    if (cur.stemAfter && cur.stemAfter.trim()) out.stemAfter = cur.stemAfter.trim();
    return out;
  }

  function parseExamFromParagraphs(paragraphs, options = {}) {
    const title = options.title || 'Đề kiểm tra Địa lí chuẩn 3 phần (18 – 4 – 6)';
    const grade = String(options.grade || '12');

    let currentPart = 1; // 1 = TN 4 lựa chọn, 2 = Đúng/Sai, 3 = Trả lời ngắn
    const part1 = [];
    const part2 = [];
    const part3 = [];

    let curQ = null;
    let pendingShared = null;

    function flushQuestion() {
      if (!curQ) return;
      const mediaFields = buildMediaFields(curQ);
      if (curQ.part === 1) {
        if (curQ.options.length >= 2) {
          if (curQ.answer < 0) curQ.answer = 0; // fallback nếu chưa gạch chân
          part1.push(Object.assign({
            id: `up-p1-${part1.length + 1}`,
            grade,
            topic: title,
            level: 'Thông hiểu',
            stem: curQ.stem.trim(),
            options: curQ.options.slice(0, 4),
            answer: curQ.answer,
            hasDetectedUnderline: curQ.hasDetectedUnderline,
            explanation: `Đáp án đúng được nhận diện từ gạch chân trong file Word: ${['A', 'B', 'C', 'D'][curQ.answer]}.`
          }, mediaFields));
        }
      } else if (curQ.part === 2) {
        if (curQ.statements.length >= 1) {
          part2.push(Object.assign({
            id: `up-p2-${part2.length + 1}`,
            grade,
            topic: title,
            title: curQ.stem.trim(),
            context: curQ.context.trim(),
            statements: curQ.statements.slice(0, 4)
          }, mediaFields));
        }
      } else if (curQ.part === 3) {
        const cleanAns = String(curQ.shortAnswer || '').trim().slice(0, 4);
        const numParsed = parseFloat(cleanAns.replace(',', '.'));
        part3.push(Object.assign({
          id: `up-p3-${part3.length + 1}`,
          grade,
          category: 'Đề giáo viên',
          topic: title,
          stem: curQ.stem.trim(),
          placeholder: 'Tối đa 4 kí tự (VD: 1,2)',
          unit: '',
          numericAnswer: Number.isNaN(numParsed) ? null : numParsed,
          tolerance: 0.05,
          acceptedText: cleanAns ? [cleanAns, cleanAns.replace(',', '.'), cleanAns.replace('.', ',')] : [],
          displayAnswer: cleanAns || '(Chưa ghi đáp án)',
          steps: [`Đáp án chuẩn trong file Word: ${cleanAns || 'Chưa thiết lập'} (chấp nhận cả dấu phẩy và dấu chấm, tối đa 4 kí tự).`]
        }, mediaFields));
      }
      curQ = null;
    }

    const isCurQCompleted = () => {
      if (!curQ) return true;
      if (curQ.part === 1) return curQ.options.filter(Boolean).length >= 2;
      if (curQ.part === 2) return curQ.statements.length >= 2;
      if (curQ.part === 3) return Boolean(curQ.shortAnswer);
      return false;
    };

    (paragraphs || []).forEach((p) => {
      if (!p) return;

      // 1. Khối Bảng số liệu (<w:tbl>) hoặc Khối Biểu đồ / Hình ảnh độc lập
      if (p.kind === 'table' || p.kind === 'image') {
        if (curQ && !isCurQCompleted()) {
          pushMediaToTarget(curQ, p);
        } else {
          if (curQ && isCurQCompleted()) flushQuestion();
          if (!pendingShared) pendingShared = { intro: '', tables: [], images: [], mediaBlocks: [], targetNums: [], usedCount: 0 };
          pushMediaToTarget(pendingShared, p);
        }
        return;
      }

      const t = (p.text || '').trim();
      if (!t) {
        if (p.images && p.images.length) {
          if (curQ && !isCurQCompleted()) pushMediaToTarget(curQ, p);
          else {
            if (!pendingShared) pendingShared = { intro: '', tables: [], images: [], mediaBlocks: [], targetNums: [], usedCount: 0 };
            pushMediaToTarget(pendingShared, p);
          }
        }
        return;
      }
      const norm = stripAccents(t);

      // Phát hiện chuyển phần
      if (/^phan\s*(i|1)\b/.test(norm) || (norm.includes('phan') && norm.includes('nhieu phuong an'))) {
        flushQuestion();
        pendingShared = null;
        currentPart = 1;
        return;
      }
      if (/^phan\s*(ii|2)\b/.test(norm) || (norm.includes('phan') && norm.includes('dung') && norm.includes('sai'))) {
        flushQuestion();
        pendingShared = null;
        currentPart = 2;
        return;
      }
      if (/^phan\s*(iii|3)\b/.test(norm) || (norm.includes('phan') && norm.includes('tra loi ngan'))) {
        flushQuestion();
        pendingShared = null;
        currentPart = 3;
        return;
      }

      // Phát hiện câu mới: "Câu 1.", "Câu 1:", "Bài 1:"
      const qMatch = t.match(/^(?:Câu|Cau)\s*(\d+)\s*[:.\-–]?\s*(.*)$/i);
      if (qMatch) {
        flushQuestion();
        const qNum = parseInt(qMatch[1], 10);
        curQ = {
          part: currentPart,
          num: qNum,
          stem: qMatch[2] || '',
          stemAfter: '',
          context: '',
          options: [],
          answer: -1,
          hasDetectedUnderline: false,
          statements: [],
          shortAnswer: '',
          tables: [],
          images: [],
          mediaBlocks: [],
          hasMedia: false
        };
        pendingShared = applyPendingSharedToQuestion(curQ, pendingShared, qNum);
        if (p.images && p.images.length) {
          pushMediaToTarget(curQ, p);
        }
        // Kiểm tra trường hợp đáp án Phần 3 viết ngay cuối dòng Câu hỏi
        if (currentPart === 3) {
          const inlineAns = curQ.stem.match(/(?:Đáp\s*án|Đáp\s*số|Dap\s*an|DA)\s*[:=]\s*([^\s;]+)/i);
          if (inlineAns) {
            curQ.shortAnswer = inlineAns[1].trim();
            curQ.stem = curQ.stem.replace(inlineAns[0], '').trim();
          }
        }
        return;
      }

      // Phát hiện lời dẫn dùng chung cho bảng số liệu / biểu đồ nằm trước câu hỏi
      if ((!curQ || isCurQCompleted()) && isSharedMediaLeadIn(t)) {
        if (curQ) flushQuestion();
        pendingShared = {
          intro: t,
          tables: [],
          images: [],
          mediaBlocks: [],
          targetNums: extractTargetQuestionNums(t),
          usedCount: 0
        };
        if (p.images && p.images.length) pushMediaToTarget(pendingShared, p);
        return;
      }

      if (!curQ) {
        if (pendingShared) {
          if (isSourceOrUnitLine(t) && attachNoteToLastMedia(pendingShared, t)) return;
          if (!pendingShared.tables.length && !pendingShared.images.length) {
            pendingShared.intro += (pendingShared.intro ? ' ' : '') + t;
          }
          if (p.images && p.images.length) pushMediaToTarget(pendingShared, p);
        }
        return;
      }

      // Xử lý nội dung bên trong từng phần
      if (curQ.part === 1) {
        const opts = extractInlineMcqOptions(p);
        if (opts && opts.length) {
          opts.forEach((o) => {
            curQ.options[o.idx] = o.text;
            if (o.underlined) {
              curQ.answer = o.idx;
              curQ.hasDetectedUnderline = true;
            }
          });
        } else if (!curQ.options.length) {
          if (curQ.hasMedia && isSourceOrUnitLine(t) && attachNoteToLastMedia(curQ, t)) {
            // Đã gắn dòng (Nguồn: ...) vào bảng/biểu đồ
          } else if (curQ.hasMedia) {
            curQ.stemAfter += (curQ.stemAfter ? ' ' : '') + t;
          } else {
            curQ.stem += (curQ.stem ? ' ' : '') + t;
          }
        }
      } else if (curQ.part === 2) {
        const stMatch = t.match(/^([a-dA-D])\s*[\)\.]\s*(.+)$/);
        if (stMatch) {
          const key = stMatch[1].toLowerCase();
          const stText = stMatch[2].trim();
          const isTrue = p.hasUnderline;
          curQ.statements.push({
            key,
            text: stText,
            answer: isTrue,
            explain: isTrue
              ? 'Đúng (được đánh dấu gạch chân trong file đề Word).'
              : 'Sai (không gạch chân trong file đề Word).'
          });
        } else if (!curQ.statements.length) {
          if (curQ.hasMedia && isSourceOrUnitLine(t) && attachNoteToLastMedia(curQ, t)) {
            // Đã gắn nguồn vào bảng/biểu đồ
          } else if (curQ.hasMedia) {
            curQ.stemAfter += (curQ.stemAfter ? '\n' : '') + t;
          } else {
            curQ.context += (curQ.context ? '\n' : '') + t;
          }
        }
      } else if (curQ.part === 3) {
        const ansMatch = t.match(/(?:Đáp\s*án|Đáp\s*số|Dap\s*an|Dap\s*so|DA)\s*[:=]\s*([^\s;]+)/i);
        if (ansMatch) {
          curQ.shortAnswer = ansMatch[1].trim();
          const remain = t.replace(ansMatch[0], '').trim();
          if (remain) {
            if (curQ.hasMedia) curQ.stemAfter += (curQ.stemAfter ? ' ' : '') + remain;
            else curQ.stem += (curQ.stem ? ' ' : '') + remain;
          }
        } else if (curQ.hasMedia && isSourceOrUnitLine(t) && attachNoteToLastMedia(curQ, t)) {
          // Đã gắn nguồn vào bảng/biểu đồ
        } else if (curQ.hasMedia) {
          curQ.stemAfter += (curQ.stemAfter ? ' ' : '') + t;
        } else {
          curQ.stem += (curQ.stem ? ' ' : '') + t;
        }
      }

      // Nếu đoạn văn này vừa có chữ vừa có hình/biểu đồ đính kèm
      if (p.images && p.images.length) {
        pushMediaToTarget(curQ, p);
      }
    });

    flushQuestion();

    return {
      id: 'exam-' + Date.now(),
      title,
      grade,
      createdAt: new Date().toISOString().slice(0, 10),
      part1, // 18 câu × 0.25 = 4.5đ
      part2, // 4 câu × 1.0  = 4.0đ
      part3  // 6 câu × 0.25 = 1.5đ
    };
  }

  // ==================== 3. TẠO FILE WORD (.DOCX) MẪU THỰC TẾ ====================
  function escXml(s) {
    return String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function xmlRun(text, opts = {}) {
    let rPr = '';
    if (opts.bold) rPr += '<w:b/>';
    if (opts.underline) rPr += '<w:u w:val="single"/>';
    if (opts.size) rPr += `<w:sz w:val="${opts.size}"/>`;
    const rPrXml = rPr ? `<w:rPr>${rPr}</w:rPr>` : '';
    return `<w:r>${rPrXml}<w:t xml:space="preserve">${escXml(text)}</w:t></w:r>`;
  }

  function xmlPara(runsXml, style = '') {
    const pPr = style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : '';
    return `<w:p>${pPr}${runsXml}</w:p>`;
  }

  async function buildMinimalDocxBlob(bodyParagraphsXml) {
    if (typeof window.JSZip === 'undefined') {
      throw new Error('Cần kết nối mạng để tải thư viện tạo file .docx.');
    }
    const zip = new window.JSZip();
    zip.file(
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
    );
    zip.file(
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
    );
    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${bodyParagraphsXml}<w:sectPr/></w:body>
</w:document>`
    );
    return await zip.generateAsync({ type: 'blob' });
  }

  async function downloadSampleExamDocx() {
    const p = [];
    p.push(xmlPara(xmlRun('ĐỀ THI THỬ TỐT NGHIỆP THPT MÔN ĐỊA LÍ (MẪU CHUẨN 18-4-6)', { bold: true, size: 28 })));
    p.push(xmlPara(xmlRun('Phần 1. Trắc nghiệm nhiều phương án lựa chọn (18 câu - 4,5 điểm)', { bold: true })));

    const sampleP1 = [
      ['Điểm cực Bắc trên đất liền của nước ta thuộc tỉnh nào?', ['Hà Giang', 'Cao Bằng', 'Lào Cai', 'Điện Biên'], 0],
      ['Ranh giới tự nhiên phân hóa khí hậu Bắc – Nam nước ta là dãy:', ['Hoàng Liên Sơn', 'Bạch Mã', 'Hoành Sơn', 'Trường Sơn Nam'], 1],
      ['Vùng có mật độ dân số cao nhất cả nước là:', ['Đông Nam Bộ', 'Tây Nguyên', 'Đồng bằng sông Hồng', 'Bắc Trung Bộ'], 2],
      ['Vùng sản xuất lúa gạo lớn nhất nước ta là:', ['ĐB sông Hồng', 'Đông Nam Bộ', 'Duyên hải Nam Trung Bộ', 'ĐB sông Cửu Long'], 3],
      ['Tây Nguyên dẫn đầu cả nước về diện tích cây công nghiệp nào?', ['Cà phê', 'Chè', 'Đay', 'Cọ dầu'], 0],
      ['Quần đảo Hoàng Sa trực thuộc tỉnh/thành phố nào?', ['Khánh Hòa', 'TP. Đà Nẵng', 'Quảng Ngãi', 'Bình Định'], 1],
      ['Quần đảo Trường Sa trực thuộc tỉnh nào?', ['Kiên Giang', 'Bình Thuận', 'Khánh Hòa', 'Phú Yên'], 2],
      ['Đảo lớn nhất của nước ta là:', ['Cát Bà', 'Côn Đảo', 'Lý Sơn', 'Phú Quốc'], 3],
      ['Lãnh hải Việt Nam có chiều rộng tính từ đường cơ sở là:', ['12 hải lí', '24 hải lí', '100 hải lí', '200 hải lí'], 0],
      ['Gió mùa Đông Bắc hoạt động mạnh nhất ở miền nào?', ['Nam Bộ', 'Miền Bắc', 'Tây Nguyên', 'Duyên hải NTB'], 1],
      ['Đai ôn đới gió mùa trên núi (>2.600m) chỉ có ở dãy:', ['Bạch Mã', 'Trường Sơn Bắc', 'Hoàng Liên Sơn', 'Đông Triều'], 2],
      ['Vùng dẫn đầu cả nước về giá trị sản xuất công nghiệp là:', ['Tây Nguyên', 'Bắc Trung Bộ', 'TD & MN Bắc Bộ', 'Đông Nam Bộ'], 3],
      ['Nhà máy thủy điện Sơn La nằm trên dòng sông nào?', ['Sông Đà', 'Sông Hồng', 'Sông Mã', 'Sông Cả'], 0],
      ['Tỉnh tập trung trữ lượng than antraxit lớn nhất cả nước là:', ['Thái Nguyên', 'Quảng Ninh', 'Lạng Sơn', 'Lào Cai'], 1],
      ['Khu vực chiếm tỉ trọng cao nhất trong cơ cấu GDP nước ta hiện nay là:', ['Nông – lâm – thủy sản', 'Khai khoáng', 'Dịch vụ', 'Lâm nghiệp'], 2],
      ['Đông Nam Á gồm hai bộ phận là ĐNA lục địa và:', ['ĐNA núi cao', 'ĐNA hoang mạc', 'ĐNA ôn đới', 'ĐNA hải đảo'], 3],
      ['Việt Nam chính thức gia nhập ASEAN vào năm nào?', ['1995', '1990', '2000', '2007'], 0],
      ['Lực Cô-ri-ô-lit làm vật chuyển động ở bán cầu Bắc lệch về bên:', ['Trái', 'Phải', 'Xích đạo', 'Cực Nam'], 1]
    ];

    const letters = ['A', 'B', 'C', 'D'];
    sampleP1.forEach(([stem, opts, ans], idx) => {
      p.push(xmlPara(xmlRun(`Câu ${idx + 1}: ${stem}`, { bold: true })));
      opts.forEach((op, oi) => {
        const u = oi === ans;
        p.push(xmlPara(xmlRun(`${letters[oi]}. `, { bold: true, underline: u }) + xmlRun(op, { underline: u })));
      });
    });

    p.push(xmlPara(xmlRun('Phần 2. Trắc nghiệm đúng sai (4 câu - 4 điểm)', { bold: true })));
    const sampleP2 = [
      ['Cho thông tin về khí hậu Việt Nam:', [
        ['a) Miền Bắc có mùa đông lạnh do chịu ảnh hưởng của gió mùa Đông Bắc.', true],
        ['b) Miền Nam có biên độ nhiệt năm lớn hơn miền Bắc.', false],
        ['c) Dãy Bạch Mã là ranh giới phân hóa thiên nhiên Bắc – Nam.', true],
        ['d) Cân bằng ẩm của nước ta luôn âm quanh năm.', false]
      ]],
      ['Cho thông tin về dân cư nước ta:', [
        ['a) Việt Nam có quy mô dân số đông, hơn 100 triệu người.', true],
        ['b) Dân cư phân bố đồng đều giữa đồng bằng và miền núi.', false],
        ['c) Cơ cấu lao động đang chuyển dịch tăng tỉ trọng công nghiệp và dịch vụ.', true],
        ['d) Tỉ lệ dân thành thị ở nước ta hiện đã vượt 80%.', false]
      ]],
      ['Cho thông tin về các vùng kinh tế Việt Nam:', [
        ['a) Đồng bằng sông Cửu Long là vùng trọng điểm lúa gạo lớn nhất cả nước.', true],
        ['b) Đông Nam Bộ dẫn đầu cả nước về thu hút vốn đầu tư nước ngoài (FDI).', true],
        ['c) Tây Nguyên là vùng trồng lúa nước lớn nhất nước ta.', false],
        ['d) Trung du và miền núi Bắc Bộ có thế mạnh lớn về thủy điện và chè.', true]
      ]],
      ['Cho thông tin về Biển Đông và chủ quyền biển đảo:', [
        ['a) Vùng biển Việt Nam gồm 5 bộ phận theo Luật Biển Việt Nam.', true],
        ['b) Quần đảo Hoàng Sa thuộc TP. Đà Nẵng và Trường Sa thuộc tỉnh Khánh Hòa.', true],
        ['c) Đảo Phú Quốc nằm ở vịnh Bắc Bộ.', false],
        ['d) Biển Đông mang lại nguồn ẩm dồi dào cho khí hậu nước ta.', true]
      ]]
    ];
    sampleP2.forEach(([title, sts], idx) => {
      p.push(xmlPara(xmlRun(`Câu ${idx + 1}: ${title}`, { bold: true })));
      sts.forEach(([txt, isTrue]) => {
        p.push(xmlPara(xmlRun(txt, { underline: isTrue })));
      });
    });

    p.push(xmlPara(xmlRun('Phần 3. Trắc nghiệm trả lời ngắn (6 câu - 1,5 điểm)', { bold: true })));
    const sampleP3 = [
      ['Cho tổng sản lượng lúa năm 2023 là 43,5 triệu tấn, ĐB sông Cửu Long đạt 24,2 triệu tấn. Tính tỉ trọng lúa của ĐBSCL (%, làm tròn 1 chữ số thập phân).', '55,6'],
      ['Tại chân núi đón gió ẩm (0m) nhiệt độ là 28,5°C. Lên đỉnh cao 2.500m nhiệt độ là bao nhiêu °C?', '13,5'],
      ['Dân số Việt Nam 100,3 triệu người, diện tích 331,3 nghìn km². Tính mật độ dân số (người/km², làm tròn hàng đơn vị).', '303'],
      ['Một tỉnh có xuất khẩu năm 2018 là 16 tỉ USD, năm 2023 là 24 tỉ USD. Tính tốc độ tăng trưởng năm 2023 (lấy 2018 = 100%).', '150'],
      ['Hiệu số giữa nhiệt độ trung bình tháng cao nhất (29,4°C) và tháng thấp nhất (28,2°C) là bao nhiêu °C?', '1,2'],
      ['Đỉnh Phan-xi-păng (nóc nhà Đông Dương) có độ cao bao nhiêu mét?', '3143']
    ];
    sampleP3.forEach(([stem, ans], idx) => {
      p.push(xmlPara(xmlRun(`Câu ${idx + 1}: ${stem}`, { bold: true })));
      p.push(xmlPara(xmlRun(`Đáp án: ${ans}`, { bold: true })));
    });

    const blob = await buildMinimalDocxBlob(p.join(''));
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'Mau_De_Thi_Dia_Li_18_4_6.docx';
    a.click();
    URL.revokeObjectURL(url);
  }

  async function downloadSampleTheoryDocx() {
    const p = [
      xmlPara(xmlRun('BÀI 2: THIÊN NHIÊN NHIỆT ĐỚI ẨM GIÓ MÙA VIỆT NAM', { bold: true, size: 28 }), 'Heading1'),
      xmlPara(xmlRun('I. KHÍ HẬU NHIỆT ĐỚI ẨM GIÓ MÙA', { bold: true }), 'Heading1'),
      xmlPara(xmlRun('1. Tính chất nhiệt đới', { bold: true }), 'Heading2'),
      xmlPara(xmlRun('- Tổng bức xạ lớn, cân bằng bức xạ luôn dương quanh năm.')),
      xmlPara(xmlRun('- Nhiệt độ trung bình năm trên 20°C (trừ vùng núi cao), số giờ nắng 1.400 – 3.000 giờ/năm.')),
      xmlPara(xmlRun('2. Tính chất ẩm', { bold: true }), 'Heading2'),
      xmlPara(xmlRun('- Lượng mưa trung bình năm đạt 1.500 – 2.000 mm, độ ẩm không khí trên 80%.')),
      xmlPara(xmlRun('- Cân bằng ẩm luôn dương nhờ tiếp giáp Biển Đông rộng lớn.')),
      xmlPara(xmlRun('II. HOẠT ĐỘNG CỦA GIÓ MÙA', { bold: true }), 'Heading1'),
      xmlPara(xmlRun('1. Gió mùa mùa đông (Tháng 11 – Tháng 4)', { bold: true }), 'Heading2'),
      xmlPara(xmlRun('- Gió mùa Đông Bắc thổi từng đợt từ áp cao Xibia, tạo mùa đông lạnh ở miền Bắc.')),
      xmlPara(xmlRun('- Nửa đầu mùa đông lạnh khô, nửa sau mùa đông lạnh ẩm có mưa phùn.')),
      xmlPara(xmlRun('2. Gió mùa mùa hạ (Tháng 5 – Tháng 10)', { bold: true }), 'Heading2'),
      xmlPara(xmlRun('- Đầu mùa hạ gây mưa lớn cho Nam Bộ, Tây Nguyên và hiệu ứng Phơn khô nóng ở Trung Bộ.')),
      xmlPara(xmlRun('- Giữa và cuối mùa hạ kết hợp dải hội tụ nhiệt đới gây mưa trên phạm vi cả nước.'))
    ];
    const blob = await buildMinimalDocxBlob(p.join(''));
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'Mau_Bai_Ly_Thuyet_Dia_Li.docx';
    a.click();
    URL.revokeObjectURL(url);
  }

  // ==================== 4. PARSER NGÂN HÀNG CÂU HỎI RIÊNG TỪNG DẠNG & MA TRẬN ĐỀ ====================
  function paragraphsFromPlainText(rawText) {
    const rawLines = String(rawText || '')
      .split(/\r?\n/)
      .map((line) => line.replace(/\u00A0/g, ' ').replace(/\s+$/, ''));
    const blocks = [];
    let i = 0;

    const isPipeRow = (l) => {
      const s = l.trim();
      return s.includes('|') && s.split('|').filter((x) => x.trim() !== '').length >= 2;
    };
    const isTabRow = (l) => l.includes('\t') && l.split('\t').map((x) => x.trim()).filter(Boolean).length >= 2 && !/^\*?[A-D][\.\)]/.test(l.trim());

    while (i < rawLines.length) {
      const line = rawLines[i];
      const trimmed = line.trim();
      if (!trimmed) {
        i++;
        continue;
      }
      // Nhận diện bảng dán dạng Tab (\t) hoặc Markdown (|) gồm từ 2 dòng liên tiếp trở lên
      if (isTabRow(line) || isPipeRow(line)) {
        const usePipe = isPipeRow(line) && !isTabRow(line);
        const tblLines = [];
        let j = i;
        while (j < rawLines.length && rawLines[j].trim() && (usePipe ? isPipeRow(rawLines[j]) : isTabRow(rawLines[j]))) {
          tblLines.push(rawLines[j]);
          j++;
        }
        if (tblLines.length >= 2) {
          const rows = tblLines
            .filter((l) => !usePipe || !/^[\|\s\-:]+$/.test(l.trim()))
            .map((l, rIdx) => {
              const cells = usePipe
                ? l.trim().replace(/^\|/, '').replace(/\|$/, '').split('|')
                : l.split('\t');
              return cells.map((c) => ({
                text: c.trim(),
                colspan: 1,
                rowspan: 1,
                bold: rIdx === 0,
                align: ''
              }));
            });
          if (rows.length >= 2) {
            blocks.push({
              kind: 'table',
              text: '',
              table: { caption: '', note: '', headerRows: 1, rows },
              images: []
            });
            i = j;
            continue;
          }
        }
      }
      blocks.push({
        kind: 'paragraph',
        text: trimmed,
        rawText: trimmed,
        style: '',
        ilvl: -1,
        runs: [{ text: trimmed, start: 0, end: trimmed.length, bold: false, underline: false }],
        hasUnderline: false,
        isAllBold: false,
        images: []
      });
      i++;
    }
    return blocks;
  }

  function detectLevelTag(text, fallback = 'Thông hiểu') {
    const raw = String(text || '');
    const m = raw.match(/[\[\(]\s*(NB|TH|VD|VDC|Nhận\s*biết|Thông\s*hiểu|Vận\s*dụng(?:\s*cao)?)\s*[\]\)]/i);
    if (!m) return { level: fallback, clean: raw.trim() };
    const code = stripAccents(m[1]);
    let level = fallback;
    if (code === 'nb' || code.includes('nhan biet')) level = 'Nhận biết';
    else if (code === 'th' || code.includes('thong hieu')) level = 'Thông hiểu';
    else if (code === 'vd' || code === 'vdc' || code.includes('van dung')) level = 'Vận dụng';
    return { level, clean: raw.replace(m[0], '').replace(/\s{2,}/g, ' ').trim() };
  }

  function parseMcqBank(paragraphs, meta = {}) {
    const grade = String(meta.grade || '12');
    const topic = String(meta.topic || 'Ngân hàng giáo viên').trim();
    const defaultLevel = meta.level || 'Thông hiểu';
    const batchId = meta.batchId || 'bmcq-' + Date.now();
    const items = [];
    let cur = null;
    let pendingShared = null;

    const flush = () => {
      if (!cur) return;
      if ((cur.stem || cur.hasMedia) && cur.options.filter(Boolean).length >= 2) {
        while (cur.options.length < 4) cur.options.push('(Đang cập nhật)');
        items.push(Object.assign({
          id: `${batchId}-${items.length + 1}`,
          batchId,
          grade,
          topic,
          level: cur.level || defaultLevel,
          stem: (cur.stem || 'Quan sát bảng số liệu / biểu đồ dưới đây và trả lời câu hỏi:').trim(),
          options: cur.options.slice(0, 4).map((o) => String(o || '').trim()),
          answer: cur.answer >= 0 && cur.answer <= 3 ? cur.answer : 0,
          explanation: cur.explanation || 'Đáp án chuẩn theo bộ câu hỏi giáo viên tải lên.',
          source: 'teacher_bank'
        }, buildMediaFields(cur)));
      }
      cur = null;
    };

    (paragraphs || []).forEach((p) => {
      if (!p) return;
      if (p.kind === 'table' || p.kind === 'image') {
        if (cur && cur.options.filter(Boolean).length < 2) {
          pushMediaToTarget(cur, p);
        } else {
          if (cur && cur.options.filter(Boolean).length >= 2) flush();
          if (!pendingShared) pendingShared = { intro: '', tables: [], images: [], mediaBlocks: [], targetNums: [], usedCount: 0 };
          pushMediaToTarget(pendingShared, p);
        }
        return;
      }

      const t = (p.text || '').trim();
      if (!t) {
        if (p.images && p.images.length) {
          if (cur && cur.options.filter(Boolean).length < 2) pushMediaToTarget(cur, p);
          else {
            if (!pendingShared) pendingShared = { intro: '', tables: [], images: [], mediaBlocks: [], targetNums: [], usedCount: 0 };
            pushMediaToTarget(pendingShared, p);
          }
        }
        return;
      }

      const qMatch = t.match(/^(?:Câu|Cau|Bài|Bai)?\s*(\d+)\s*[\.\:\)]\s*(.*)$/i);
      const isOptLine = /^(\*?\s*[A-Da-d])\s*[\.\)]\s+/.test(t);
      if (qMatch && !isOptLine && !/^Đáp\s*án/i.test(t) && !/^Lời\s*giải/i.test(t)) {
        flush();
        const qNum = parseInt(qMatch[1], 10);
        const lv = detectLevelTag(qMatch[2] || '', defaultLevel);
        cur = { stem: lv.clean, stemAfter: '', options: [], answer: 0, level: lv.level, explanation: '', tables: [], images: [], mediaBlocks: [], hasMedia: false };
        pendingShared = applyPendingSharedToQuestion(cur, pendingShared, qNum);
        if (p.images && p.images.length) pushMediaToTarget(cur, p);
        // Kiểm tra nếu lựa chọn A/B/C/D nằm cùng dòng với câu hỏi
        const inlineOpts = extractInlineMcqOptions(p);
        if (inlineOpts && inlineOpts.length >= 2) {
          const firstPos = p.rawText.search(/\b[A-D]\s*[\.\)]\s+/);
          if (firstPos > 0) cur.stem = detectLevelTag(p.rawText.slice(0, firstPos).replace(/^(?:Câu|Cau)\s*\d+\s*[\.\:\)]\s*/i, ''), defaultLevel).clean;
          inlineOpts.forEach((o) => {
            cur.options[o.idx] = o.text.replace(/^\*\s*/, '').trim();
            if (o.underlined) cur.answer = o.idx;
          });
        }
        return;
      }

      if ((!cur || cur.options.filter(Boolean).length >= 2) && isSharedMediaLeadIn(t)) {
        if (cur) flush();
        pendingShared = { intro: t, tables: [], images: [], mediaBlocks: [], targetNums: extractTargetQuestionNums(t), usedCount: 0 };
        if (p.images && p.images.length) pushMediaToTarget(pendingShared, p);
        return;
      }

      if (!cur) {
        if (pendingShared) {
          if (isSourceOrUnitLine(t) && attachNoteToLastMedia(pendingShared, t)) return;
          if (!pendingShared.tables.length && !pendingShared.images.length) pendingShared.intro += (pendingShared.intro ? ' ' : '') + t;
          if (p.images && p.images.length) pushMediaToTarget(pendingShared, p);
        }
        return;
      }

      const ansLine = t.match(/^(?:Đáp\s*án|Dap\s*an|DA|Chọn)\s*[:=]\s*([A-D])/i);
      if (ansLine) {
        cur.answer = ['A', 'B', 'C', 'D'].indexOf(ansLine[1].toUpperCase());
        return;
      }
      const expLine = t.match(/^(?:Lời\s*giải|Giải\s*thích|HD|Hướng\s*dẫn)\s*[:\-]\s*(.+)$/i);
      if (expLine) {
        cur.explanation = expLine[1].trim();
        return;
      }

      // Kiểm tra lựa chọn đánh dấu *A. hoặc gạch chân
      const starMatch = t.match(/^\*\s*([A-D])\s*[\.\)]\s*(.+)$/i);
      if (starMatch) {
        const idx = ['A', 'B', 'C', 'D'].indexOf(starMatch[1].toUpperCase());
        if (idx >= 0) {
          cur.options[idx] = starMatch[2].trim();
          cur.answer = idx;
          return;
        }
      }

      const opts = extractInlineMcqOptions(p);
      if (opts && opts.length) {
        opts.forEach((o) => {
          const isStar = /^\*/.test(o.text) || new RegExp(`\\*\\s*${['A', 'B', 'C', 'D'][o.idx]}\\s*[\\.\\)]`, 'i').test(t);
          cur.options[o.idx] = o.text.replace(/^\*\s*/, '').trim();
          if (o.underlined || isStar) cur.answer = o.idx;
        });
      } else if (!cur.options.length) {
        if (cur.hasMedia && isSourceOrUnitLine(t) && attachNoteToLastMedia(cur, t)) {
          // gắn nguồn vào bảng/biểu đồ
        } else {
          const lv2 = detectLevelTag(t, cur.level);
          cur.level = lv2.level;
          if (cur.hasMedia) cur.stemAfter += (cur.stemAfter ? ' ' : '') + lv2.clean;
          else cur.stem += (cur.stem ? ' ' : '') + lv2.clean;
        }
      }
      if (p.images && p.images.length) pushMediaToTarget(cur, p);
    });
    flush();
    return items;
  }

  function parseTfBank(paragraphs, meta = {}) {
    const grade = String(meta.grade || '12');
    const topic = String(meta.topic || 'Ngân hàng Đúng – Sai').trim();
    const defaultLevel = meta.level || 'Thông hiểu';
    const batchId = meta.batchId || 'btf-' + Date.now();
    const items = [];
    let cur = null;
    let pendingShared = null;

    const flush = () => {
      if (!cur) return;
      if (cur.statements.length >= 2) {
        const keys = ['a', 'b', 'c', 'd'];
        while (cur.statements.length < 4) {
          cur.statements.push({ key: keys[cur.statements.length], text: '(Đang cập nhật)', answer: false, explain: '' });
        }
        items.push(Object.assign({
          id: `${batchId}-${items.length + 1}`,
          batchId,
          grade,
          topic,
          level: cur.level || defaultLevel,
          title: cur.title || `Câu ${items.length + 1}. ${topic}`,
          context: cur.context || cur.title || 'Đọc thông tin sau và chọn Đúng / Sai cho mỗi ý:',
          statements: cur.statements.slice(0, 4),
          source: 'teacher_bank'
        }, buildMediaFields(cur)));
      }
      cur = null;
    };

    (paragraphs || []).forEach((p) => {
      if (!p) return;
      if (p.kind === 'table' || p.kind === 'image') {
        if (cur && !cur.statements.length) {
          pushMediaToTarget(cur, p);
        } else {
          if (cur && cur.statements.length >= 2) flush();
          if (!pendingShared) pendingShared = { intro: '', tables: [], images: [], mediaBlocks: [], targetNums: [], usedCount: 0 };
          pushMediaToTarget(pendingShared, p);
        }
        return;
      }

      const t = (p.text || '').trim();
      if (!t) {
        if (p.images && p.images.length) {
          if (cur && !cur.statements.length) pushMediaToTarget(cur, p);
          else {
            if (!pendingShared) pendingShared = { intro: '', tables: [], images: [], mediaBlocks: [], targetNums: [], usedCount: 0 };
            pushMediaToTarget(pendingShared, p);
          }
        }
        return;
      }

      const qMatch = t.match(/^(?:Câu|Cau)\s*(\d+)\s*[\.\:\)]\s*(.*)$/i);
      if (qMatch) {
        flush();
        const qNum = parseInt(qMatch[1], 10);
        const lv = detectLevelTag(qMatch[2] || '', defaultLevel);
        cur = {
          title: lv.clean || `Câu ${qMatch[1]}`,
          context: lv.clean || '',
          stem: lv.clean || '',
          stemAfter: '',
          level: lv.level,
          statements: [],
          tables: [],
          images: [],
          mediaBlocks: [],
          hasMedia: false
        };
        pendingShared = applyPendingSharedToQuestion(cur, pendingShared, qNum);
        if (cur.stem && !cur.context) cur.context = cur.stem;
        if (p.images && p.images.length) pushMediaToTarget(cur, p);
        return;
      }

      if ((!cur || cur.statements.length >= 2) && isSharedMediaLeadIn(t)) {
        if (cur) flush();
        pendingShared = { intro: t, tables: [], images: [], mediaBlocks: [], targetNums: extractTargetQuestionNums(t), usedCount: 0 };
        if (p.images && p.images.length) pushMediaToTarget(pendingShared, p);
        return;
      }

      if (!cur) {
        if (pendingShared) {
          if (isSourceOrUnitLine(t) && attachNoteToLastMedia(pendingShared, t)) return;
          if (!pendingShared.tables.length && !pendingShared.images.length) pendingShared.intro += (pendingShared.intro ? ' ' : '') + t;
          if (p.images && p.images.length) pushMediaToTarget(pendingShared, p);
        }
        return;
      }

      const stMatch = t.match(/^(\*?\s*[a-dA-D])\s*[\)\.]\s*(.+)$/);
      if (stMatch) {
        const key = stMatch[1].replace(/^\*\s*/, '').toLowerCase();
        let stText = stMatch[2].trim();
        let isTrue = Boolean(p.hasUnderline) || /^\*/.test(stMatch[1].trim());
        const explicitTrue = stText.match(/[\[\(]\s*(Đ|Đúng|D|Dung|True|T)\s*[\]\)]\s*$/i);
        const explicitFalse = stText.match(/[\[\(]\s*(S|Sai|False|F)\s*[\]\)]\s*$/i);
        if (explicitTrue) {
          isTrue = true;
          stText = stText.replace(explicitTrue[0], '').trim();
        } else if (explicitFalse) {
          isTrue = false;
          stText = stText.replace(explicitFalse[0], '').trim();
        }
        cur.statements.push({
          key,
          text: stText,
          answer: isTrue,
          explain: isTrue ? 'Đúng (theo đáp án ngân hàng giáo viên).' : 'Sai (theo đáp án ngân hàng giáo viên).'
        });
      } else if (!cur.statements.length) {
        if (cur.hasMedia && isSourceOrUnitLine(t) && attachNoteToLastMedia(cur, t)) {
          // gắn nguồn vào bảng/biểu đồ
        } else if (cur.hasMedia) {
          cur.stemAfter += (cur.stemAfter ? '\n' : '') + t;
        } else {
          cur.context += (cur.context ? '\n' : '') + t;
        }
      }
      if (p.images && p.images.length) pushMediaToTarget(cur, p);
    });
    flush();
    return items;
  }

  function parseSaBank(paragraphs, meta = {}) {
    const grade = String(meta.grade || '12');
    const topic = String(meta.topic || 'Ngân hàng Trả lời ngắn').trim();
    const category = String(meta.category || 'Tính toán Địa lí').trim();
    const defaultLevel = meta.level || 'Vận dụng';
    const batchId = meta.batchId || 'bsa-' + Date.now();
    const items = [];
    let cur = null;
    let pendingShared = null;

    const flush = () => {
      if (!cur) return;
      if (cur.stem || cur.hasMedia) {
        const rawAns = String(cur.shortAnswer || '0').trim().replace(/\s+/g, '').slice(0, 4);
        const num = parseFloat(rawAns.replace(',', '.'));
        const disp = rawAns.replace('.', ',');
        const dotForm = rawAns.replace(',', '.');
        items.push(Object.assign({
          id: `${batchId}-${items.length + 1}`,
          batchId,
          grade,
          topic,
          category,
          level: cur.level || defaultLevel,
          stem: (cur.stem || 'Căn cứ vào bảng số liệu / biểu đồ dưới đây:').trim(),
          placeholder: 'Tối đa 4 kí tự (VD: 1,2)',
          unit: '',
          numericAnswer: Number.isFinite(num) ? num : null,
          tolerance: 0.05,
          acceptedText: [disp, dotForm, rawAns],
          displayAnswer: disp,
          steps: [cur.explanation || `Đáp án chuẩn ngân hàng giáo viên: ${disp} (tối đa 4 kí tự).`],
          source: 'teacher_bank'
        }, buildMediaFields(cur)));
      }
      cur = null;
    };

    (paragraphs || []).forEach((p) => {
      if (!p) return;
      if (p.kind === 'table' || p.kind === 'image') {
        if (cur && !cur.shortAnswer) {
          pushMediaToTarget(cur, p);
        } else {
          if (cur && cur.shortAnswer) flush();
          if (!pendingShared) pendingShared = { intro: '', tables: [], images: [], mediaBlocks: [], targetNums: [], usedCount: 0 };
          pushMediaToTarget(pendingShared, p);
        }
        return;
      }

      const t = (p.text || '').trim();
      if (!t) {
        if (p.images && p.images.length) {
          if (cur && !cur.shortAnswer) pushMediaToTarget(cur, p);
          else {
            if (!pendingShared) pendingShared = { intro: '', tables: [], images: [], mediaBlocks: [], targetNums: [], usedCount: 0 };
            pushMediaToTarget(pendingShared, p);
          }
        }
        return;
      }

      const qMatch = t.match(/^(?:Câu|Cau|Bài|Bai)\s*(\d+)\s*[\.\:\)]\s*(.*)$/i);
      if (qMatch) {
        flush();
        const qNum = parseInt(qMatch[1], 10);
        const lv = detectLevelTag(qMatch[2] || '', defaultLevel);
        cur = { stem: lv.clean, stemAfter: '', shortAnswer: '', explanation: '', level: lv.level, tables: [], images: [], mediaBlocks: [], hasMedia: false };
        pendingShared = applyPendingSharedToQuestion(cur, pendingShared, qNum);
        if (p.images && p.images.length) pushMediaToTarget(cur, p);
        const inlineAns = cur.stem.match(/(?:Đáp\s*án|Đáp\s*số|Dap\s*an|Dap\s*so|DA)\s*[:=]\s*([^\s;]+)/i);
        if (inlineAns) {
          cur.shortAnswer = inlineAns[1].trim();
          cur.stem = cur.stem.replace(inlineAns[0], '').trim();
        }
        return;
      }

      if ((!cur || cur.shortAnswer) && isSharedMediaLeadIn(t)) {
        if (cur) flush();
        pendingShared = { intro: t, tables: [], images: [], mediaBlocks: [], targetNums: extractTargetQuestionNums(t), usedCount: 0 };
        if (p.images && p.images.length) pushMediaToTarget(pendingShared, p);
        return;
      }

      if (!cur) {
        if (pendingShared) {
          if (isSourceOrUnitLine(t) && attachNoteToLastMedia(pendingShared, t)) return;
          if (!pendingShared.tables.length && !pendingShared.images.length) pendingShared.intro += (pendingShared.intro ? ' ' : '') + t;
          if (p.images && p.images.length) pushMediaToTarget(pendingShared, p);
        }
        return;
      }

      const ansMatch = t.match(/(?:Đáp\s*án|Đáp\s*số|Dap\s*an|Dap\s*so|DA)\s*[:=]\s*([^\s;]+)/i);
      if (ansMatch) {
        cur.shortAnswer = ansMatch[1].trim();
        const remain = t.replace(ansMatch[0], '').trim();
        if (remain) {
          if (cur.hasMedia) cur.stemAfter += (cur.stemAfter ? ' ' : '') + remain;
          else cur.stem += (cur.stem ? ' ' : '') + remain;
        }
        return;
      }
      const expMatch = t.match(/^(?:Lời\s*giải|Giải\s*thích|HD|Hướng\s*dẫn)\s*[:\-]\s*(.+)$/i);
      if (expMatch) {
        cur.explanation = expMatch[1].trim();
        return;
      }
      if (cur.hasMedia && isSourceOrUnitLine(t) && attachNoteToLastMedia(cur, t)) {
        // gắn nguồn vào bảng/biểu đồ
      } else if (cur.hasMedia) {
        cur.stemAfter += (cur.stemAfter ? ' ' : '') + t;
      } else {
        cur.stem += (cur.stem ? ' ' : '') + t;
      }
      if (p.images && p.images.length) pushMediaToTarget(cur, p);
    });
    flush();
    return items;
  }

  // Đọc bảng (<w:tbl>) từ file Word Ma trận (.docx)
  async function readDocxTables(file) {
    if (typeof window.JSZip === 'undefined') {
      throw new Error('Thư viện đọc file Word (JSZip) chưa tải xong.');
    }
    const buf = await file.arrayBuffer();
    const zip = await window.JSZip.loadAsync(buf);
    const docEntry = zip.file('word/document.xml');
    if (!docEntry) throw new Error('File .docx không hợp lệ.');
    const xmlStr = await docEntry.async('string');
    const xml = new DOMParser().parseFromString(xmlStr, 'application/xml');
    const tblNodes = getAllByLocal(xml, 'tbl');
    const tables = [];
    tblNodes.forEach((tbl) => {
      const trNodes = getAllByLocal(tbl, 'tr');
      const rows = trNodes.map((tr) => {
        const tcNodes = getAllByLocal(tr, 'tc');
        return tcNodes.map((tc) => {
          const ps = getAllByLocal(tc, 'p');
          return ps
            .map((p) =>
              getAllByLocal(p, 't')
                .map((n) => n.textContent || '')
                .join('')
                .replace(/\u00A0/g, ' ')
                .trim()
            )
            .filter(Boolean)
            .join(' ');
        });
      });
      if (rows.length) tables.push(rows);
    });
    return tables;
  }

  function toNonNegInt(val) {
    const m = String(val ?? '').match(/\d+/);
    return m ? Math.max(0, parseInt(m[0], 10)) : 0;
  }

  function parseMatrixFromRows(rawRows, meta = {}) {
    const title = String(meta.title || 'Ma trận đề thi Địa lí THPT').trim();
    const defaultGrade = String(meta.grade || '12');
    const parsedRows = [];

    (rawRows || []).forEach((cells) => {
      if (!Array.isArray(cells) || cells.length < 2) return;
      const clean = cells.map((c) => String(c ?? '').trim());
      const joined = stripAccents(clean.join(' '));
      if (!joined) return;
      // Bỏ qua dòng tiêu đề hoặc dòng tổng cộng
      if (
        /^(stt|tt)?\s*(chu de|chuyen de|noi dung|phan i|muc do|don vi kien thuc)/.test(joined) ||
        joined.includes('tong so cau') ||
        joined.includes('tong diem') ||
        joined.includes('ti le %') ||
        /^tong\b/.test(stripAccents(clean[0])) ||
        /^tong\b/.test(stripAccents(clean[1] || ''))
      ) {
        return;
      }

      // Tìm ô tên chuyên đề (ô chữ dài nhất trong 3 cột đầu)
      let topicIdx = 0;
      if (/^\d+$/.test(clean[0]) && clean[1] && !/^\d+$/.test(clean[1])) topicIdx = 1;
      const topic = clean[topicIdx] || '';
      if (!topic || /^\d+$/.test(topic)) return;

      // Lấy các số phía sau cột chuyên đề
      const rest = clean.slice(topicIdx + 1);
      // Nếu có cột Khối (10/11/12) ngay sau chuyên đề
      let rowGrade = defaultGrade;
      let numStart = 0;
      if (rest[0] && /^(10|11|12|khối\s*1[0-2]|lớp\s*1[0-2])$/i.test(rest[0])) {
        const gm = rest[0].match(/1[0-2]/);
        if (gm) rowGrade = gm[0];
        numStart = 1;
      }
      const nums = rest.slice(numStart).map((v) => {
        const s = v.replace(/\s+/g, '');
        if (!s || s === '-' || s === '—') return 0;
        const m = s.match(/^\d+$/);
        return m ? parseInt(m[0], 10) : null;
      });
      // Lọc giữ tối đa 9 cột số chuẩn (P1: NB,TH,VD | P2: NB,TH,VD | P3: NB,TH,VD)
      const pureNums = nums.filter((x) => x !== null);
      if (!pureNums.length) return;

      let rowObj;
      if (pureNums.length >= 9) {
        rowObj = {
          topic,
          grade: rowGrade,
          mcq_nb: pureNums[0], mcq_th: pureNums[1], mcq_vd: pureNums[2],
          tf_nb: pureNums[3], tf_th: pureNums[4], tf_vd: pureNums[5],
          sa_nb: pureNums[6], sa_th: pureNums[7], sa_vd: pureNums[8]
        };
      } else if (pureNums.length >= 3) {
        // Bảng rút gọn: [Chuyên đề, Số câu TN, Số câu Đ/S, Số câu TLN]
        const tn = pureNums[0] || 0;
        const ds = pureNums[1] || 0;
        const tln = pureNums[2] || 0;
        rowObj = {
          topic,
          grade: rowGrade,
          mcq_nb: Math.ceil(tn * 0.5),
          mcq_th: Math.floor(tn * 0.35),
          mcq_vd: Math.max(0, tn - Math.ceil(tn * 0.5) - Math.floor(tn * 0.35)),
          tf_nb: 0, tf_th: ds, tf_vd: 0,
          sa_nb: 0, sa_th: Math.floor(tln / 2), sa_vd: tln - Math.floor(tln / 2)
        };
      } else {
        rowObj = {
          topic,
          grade: rowGrade,
          mcq_nb: pureNums[0] || 0, mcq_th: pureNums[1] || 0, mcq_vd: 0,
          tf_nb: 0, tf_th: 0, tf_vd: 0,
          sa_nb: 0, sa_th: 0, sa_vd: 0
        };
      }

      const sumRow =
        rowObj.mcq_nb + rowObj.mcq_th + rowObj.mcq_vd +
        rowObj.tf_nb + rowObj.tf_th + rowObj.tf_vd +
        rowObj.sa_nb + rowObj.sa_th + rowObj.sa_vd;
      if (sumRow > 0) parsedRows.push(rowObj);
    });

    return {
      id: 'mx-' + Date.now(),
      title,
      grade: defaultGrade,
      createdAt: new Date().toISOString().slice(0, 10),
      rows: parsedRows
    };
  }

  function xmlTableFromGeoTable(tbl) {
    if (!tbl || !Array.isArray(tbl.rows) || !tbl.rows.length) return '';
    const hdrCount = Number(tbl.headerRows) || 1;
    const rowsXml = tbl.rows
      .map((row, rIdx) => {
        const isHdr = rIdx < hdrCount;
        const cellsXml = (row || [])
          .map((cell) => {
            const c = typeof cell === 'string' ? { text: cell, colspan: 1, rowspan: 1 } : cell || {};
            const tcPrParts = [];
            if (c.colspan && c.colspan > 1) tcPrParts.push(`<w:gridSpan w:val="${c.colspan}"/>`);
            const tcPr = tcPrParts.length ? `<w:tcPr>${tcPrParts.join('')}</w:tcPr>` : '';
            const lines = String(c.text || '').split('\n');
            const pXml = lines.map((ln) => xmlPara(xmlRun(ln, { bold: isHdr || Boolean(c.bold) }))).join('');
            return `<w:tc>${tcPr}${pXml || '<w:p/>'}</w:tc>`;
          })
          .join('');
        return `<w:tr>${cellsXml}</w:tr>`;
      })
      .join('');
    return `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>${rowsXml}</w:tbl>` +
      (tbl.note ? xmlPara(xmlRun(tbl.note)) : '');
  }

  async function exportExamToDocx(examObj) {
    const p = [];
    const title = (examObj && examObj.title) || 'ĐỀ KIỂM TRA ĐỊA LÍ THPT';
    const letters = ['A', 'B', 'C', 'D'];
    p.push(xmlPara(xmlRun(title.toUpperCase(), { bold: true, size: 28 })));
    p.push(xmlPara(xmlRun('Môn: Địa lí THPT · Thời gian làm bài: 35–50 phút (Đáp án đúng được gạch chân)', { bold: true })));

    const pushQuestionMediaDocx = (q) => {
      if (Array.isArray(q.tables) && q.tables.length) {
        q.tables.forEach((tb) => {
          const tXml = xmlTableFromGeoTable(tb);
          if (tXml) p.push(tXml);
        });
      }
      if (q.stemAfter) {
        p.push(xmlPara(xmlRun(q.stemAfter)));
      }
    };

    const p1 = (examObj && examObj.part1) || [];
    const p2 = (examObj && examObj.part2) || [];
    const p3 = (examObj && examObj.part3) || [];

    if (p1.length) {
      p.push(xmlPara(xmlRun(`PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (${p1.length} câu)`, { bold: true })));
      p1.forEach((q, idx) => {
        p.push(xmlPara(xmlRun(`Câu ${idx + 1}: ${q.stem}`, { bold: true })));
        pushQuestionMediaDocx(q);
        (q.options || []).forEach((op, oi) => {
          const u = oi === Number(q.answer);
          p.push(xmlPara(xmlRun(`${letters[oi]}. `, { bold: true, underline: u }) + xmlRun(op, { underline: u })));
        });
      });
    }
    if (p2.length) {
      p.push(xmlPara(xmlRun(`PHẦN II. Câu trắc nghiệm đúng sai (${p2.length} câu)`, { bold: true })));
      p2.forEach((q, idx) => {
        p.push(xmlPara(xmlRun(`Câu ${idx + 1}: ${q.context || q.title || ''}`, { bold: true })));
        pushQuestionMediaDocx(q);
        (q.statements || []).forEach((s) => {
          p.push(xmlPara(xmlRun(`${s.key}) ${s.text}`, { underline: Boolean(s.answer) })));
        });
      });
    }
    if (p3.length) {
      p.push(xmlPara(xmlRun(`PHẦN III. Câu trắc nghiệm trả lời ngắn (${p3.length} câu)`, { bold: true })));
      p3.forEach((q, idx) => {
        p.push(xmlPara(xmlRun(`Câu ${idx + 1}: ${q.stem}`, { bold: true })));
        pushQuestionMediaDocx(q);
        p.push(xmlPara(xmlRun(`Đáp án: ${q.displayAnswer || (q.acceptedText && q.acceptedText[0]) || ''}`, { bold: true })));
      });
    }

    const blob = await buildMinimalDocxBlob(p.join(''));
    const safeName = stripAccents(title).replace(/[^a-z0-9]+/gi, '_').slice(0, 42) || 'De_Thi_Dia_Li';
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${safeName}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  }

  async function downloadSampleBankDocx(kind) {
    const p = [];
    if (kind === 'mcq') {
      p.push(xmlPara(xmlRun('NGÂN HÀNG CÂU HỎI TRẮC NGHIỆM ĐỊA LÍ 12 (MẪU)', { bold: true, size: 28 })));
      p.push(xmlPara(xmlRun('Câu 1: [NB] Nước ta nằm ở múi giờ số mấy theo giờ quốc tế GMT?', { bold: true })));
      p.push(xmlPara(xmlRun('A. ', { bold: true }) + xmlRun('Múi giờ số 6')));
      p.push(xmlPara(xmlRun('B. ', { bold: true, underline: true }) + xmlRun('Múi giờ số 7', { underline: true })));
      p.push(xmlPara(xmlRun('C. ', { bold: true }) + xmlRun('Múi giờ số 8')));
      p.push(xmlPara(xmlRun('D. ', { bold: true }) + xmlRun('Múi giờ số 9')));
      p.push(xmlPara(xmlRun('Lời giải: Việt Nam nằm trọn trong múi giờ số 7 (UTC+7).')));
      p.push(xmlPara(xmlRun('Câu 2: [TH] Hệ quả của vị trí nằm hoàn toàn trong vùng nội chí tuyến bán cầu Bắc là:', { bold: true })));
      p.push(xmlPara(xmlRun('A. ', { bold: true, underline: true }) + xmlRun('Tổng bức xạ lớn, hai lần Mặt Trời lên thiên đỉnh trong năm', { underline: true })));
      p.push(xmlPara(xmlRun('B. ', { bold: true }) + xmlRun('Khí hậu ôn đới quanh năm')));
      p.push(xmlPara(xmlRun('C. ', { bold: true }) + xmlRun('Không chịu ảnh hưởng của bão nhiệt đới')));
      p.push(xmlPara(xmlRun('D. ', { bold: true }) + xmlRun('Chỉ có một mùa mưa kéo dài')));
    } else if (kind === 'tf') {
      p.push(xmlPara(xmlRun('NGÂN HÀNG CÂU HỎI ĐÚNG / SAI ĐỊA LÍ 12 (MẪU)', { bold: true, size: 28 })));
      p.push(xmlPara(xmlRun('Câu 1: [TH] Cho thông tin về đặc điểm thiên nhiên nhiệt đới ẩm gió mùa của Việt Nam:', { bold: true })));
      p.push(xmlPara(xmlRun('a) Nhiệt độ trung bình năm trên toàn quốc đều trên 20°C (trừ vùng núi cao).', { underline: true })));
      p.push(xmlPara(xmlRun('b) Lượng mưa trung bình năm nước ta rất thấp, phổ biến dưới 500 mm.')));
      p.push(xmlPara(xmlRun('c) Gió mùa Đông Bắc tạo nên mùa đông lạnh ở miền Bắc.', { underline: true })));
      p.push(xmlPara(xmlRun('d) Thiên nhiên nước ta đồng nhất hoàn toàn từ Bắc vào Nam.')));
    } else {
      p.push(xmlPara(xmlRun('NGÂN HÀNG BÀI TẬP TRẢ LỜI NGẮN ĐỊA LÍ 12 (MẪU)', { bold: true, size: 28 })));
      p.push(xmlPara(xmlRun('Câu 1: [VD] Biết diện tích đất tự nhiên của một tỉnh là 4 500 km², dân số là 1,35 triệu người. Tính mật độ dân số (người/km², làm tròn hàng đơn vị).', { bold: true })));
      p.push(xmlPara(xmlRun('Đáp án: 300', { bold: true })));
      p.push(xmlPara(xmlRun('Câu 2: [VD] Sản lượng lúa cả nước đạt 43,5 triệu tấn, riêng ĐBSCL đạt 24,2 triệu tấn. Tính tỉ trọng của ĐBSCL (%, làm tròn 1 chữ số thập phân).', { bold: true })));
      p.push(xmlPara(xmlRun('Đáp án: 55,6', { bold: true })));
    }
    const blob = await buildMinimalDocxBlob(p.join(''));
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Mau_Ngan_Hang_${kind.toUpperCase()}_DiaLi.docx`;
    a.click();
    URL.revokeObjectURL(url);
  }

  async function downloadSampleMatrixDocx() {
    const mkCell = (txt, bold = false) =>
      `<w:tc><w:p>${xmlRun(String(txt), { bold })}</w:p></w:tc>`;
    const mkRow = (arr, bold = false) =>
      `<w:tr>${arr.map((v) => mkCell(v, bold)).join('')}</w:tr>`;
    const rowsXml = [
      mkRow(['STT', 'Chuyên đề / Nội dung', 'Khối', 'TN NB', 'TN TH', 'TN VD', 'Đ/S NB', 'Đ/S TH', 'Đ/S VD', 'TLN NB', 'TLN TH', 'TLN VD'], true),
      mkRow([1, 'Vị trí địa lí & Phạm vi lãnh thổ', '12', 2, 1, 1, 0, 1, 0, 0, 1, 0]),
      mkRow([2, 'Thiên nhiên nhiệt đới ẩm gió mùa', '12', 2, 2, 1, 0, 1, 0, 0, 1, 1]),
      mkRow([3, 'Dân cư & Lao động Việt Nam', '12', 2, 1, 1, 0, 1, 0, 0, 1, 1]),
      mkRow([4, 'Các ngành & Vùng kinh tế Việt Nam', '12', 2, 2, 1, 0, 0, 1, 0, 0, 1])
    ].join('');
    const body =
      xmlPara(xmlRun('MA TRẬN ĐỀ KIỂM TRA ĐỊA LÍ 12 CHUẨN 18–4–6 (MẪU)', { bold: true, size: 28 })) +
      `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>${rowsXml}</w:tbl>`;
    const blob = await buildMinimalDocxBlob(body);
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'Mau_Ma_Tran_De_Dia_Li_18_4_6.docx';
    a.click();
    URL.revokeObjectURL(url);
  }

  return {
    readDocxFile,
    readDocxTables,
    paragraphsFromPlainText,
    parseTheoryFromParagraphs,
    parseTheoryFromPlainText,
    parseExamFromParagraphs,
    parseMcqBank,
    parseTfBank,
    parseSaBank,
    parseMatrixFromRows,
    exportExamToDocx,
    downloadSampleExamDocx,
    downloadSampleTheoryDocx,
    downloadSampleBankDocx,
    downloadSampleMatrixDocx
  };
})();
