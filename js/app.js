(function () {
  'use strict';

  const Store = window.SchoolStore;
  const Docx = window.DocxParser;
  const THEORY = window.THEORY_DATA || [];
  const MCQ = window.MCQ_QUESTIONS || [];
  const TF = window.TRUE_FALSE_QUESTIONS || [];
  const SA = window.SHORT_ANSWER_QUESTIONS || [];
  const ATLAS = window.ATLAS_PAGES || [];
  const CHARTS = window.GEO_CHARTS || [];
  const VN = window.VN_MAP_SHAPES;

  const ui = {
    route: 'home',
    missionTab: 'today',
    theoryGrade: '12',
    theorySearch: '',
    theoryViewMode: 'all', // 'all' | 'content' | 'mindmap' | 'notes'
    theoryFontScale: 1,
    activeLessonId: THEORY[0] ? THEORY[0].id : null,
    highlightMode: false,
    activeVideoStep: 0,

    mcqMode: 'practice',
    mcqList: [],
    mcqAnswers: {},
    mcqSubmitted: false,
    mcqStartTime: 0,
    mcqTimerId: null,
    mcqTimeLeft: 0,
    isFullMock: false,
    activeCustomExam: null, // đề 18-4-6 do giáo viên tải lên từ file Word
    examSessionId: null,
    examViolationCount: 0,
    examViolationEvents: [],
    examViolationRecordId: null,
    lastViolationTs: 0,
    mockTfList: [],
    mockSaList: [],
    mockTfAnswers: {},
    mockSaAnswers: {},

    tfGrade: 'all',
    tfAnswers: {},
    tfGraded: {},

    saCategory: 'all',
    saInputs: {},
    saGraded: {},

    mediaSub: 'atlas',
    atlasSearch: '',
    atlasCat: 'all',
    atlasShowHotspots: true,
    activeAtlasId: ATLAS[0] ? ATLAS[0].id : null,
    atlasQuizMode: false,
    atlasZoom: 1,
    atlasPanX: 0,
    atlasPanY: 0,
    provinceQuery: '',
    atlasVisitedCharts: new Set(),
    activeChartId: CHARTS[0] ? CHARTS[0].id : null,
    galleryCat: 'all',

    lbTab: 'lesson',
    teacherSub: 'classes',
    selectedUploadClass: '12A1',
    teacherClassFilter: 'all',
    teacherSearch: '',
    reportClass: 'all',
    reportType: 'theory', // 'theory' | 'attendance' | 'exams'
    reportSearch: '',
    lastLoggedTheoryKey: '',
    theoryTrackTimerId: null,
    theoryTrackedLessonId: null,
    tfStartTime: Date.now(),
    saStartTime: Date.now(),
    actReportCtx: null,
    actReportClass: 'all',
    actReportStatus: 'all', // 'all' | 'done' | 'todo'
    actReportSearch: '',
    excelPreviewRows: [],
    pendingTheoryDraft: null,
    pendingExamDraft: null
  };

  function getAllTheoryLessons() {
    const custom = Store.getState().customLessons || [];
    return [...custom, ...THEORY];
  }

  function getAllMcqQuestions() {
    const st = Store.getState();
    const customBank = (st.customMcqBank || []).map((q, idx) =>
      Object.assign({}, q, {
        id: q.id || `bmcq-${idx + 1}`,
        grade: String(q.grade || '12'),
        topic: q.topic || 'Ngân hàng Giáo viên',
        level: q.level || 'Thông hiểu',
        source: 'teacher_bank'
      })
    );
    const customExams = st.customExams || [];
    const customPart1 = [];
    customExams.forEach((ex) => {
      (ex.part1 || []).forEach((q, idx) => {
        customPart1.push(
          Object.assign({}, q, {
            id: q.id || `${ex.id}-p1-${idx + 1}`,
            grade: String(q.grade || ex.grade || '12'),
            topic: q.topic || ex.title || 'Đề Giáo viên',
            level: q.level || 'Thông hiểu'
          })
        );
      });
    });
    return [...customBank, ...customPart1, ...MCQ];
  }

  function getAllTfQuestions() {
    const st = Store.getState();
    const customBank = (st.customTfBank || []).map((q, idx) =>
      Object.assign({}, q, {
        id: q.id || `btf-${idx + 1}`,
        grade: String(q.grade || '12'),
        topic: q.topic || 'Ngân hàng Đúng – Sai',
        level: q.level || 'Thông hiểu',
        source: 'teacher_bank'
      })
    );
    const customExams = st.customExams || [];
    const customPart2 = [];
    customExams.forEach((ex) => {
      (ex.part2 || []).forEach((q, idx) => {
        customPart2.push(
          Object.assign({}, q, {
            id: q.id || `${ex.id}-p2-${idx + 1}`,
            grade: String(q.grade || ex.grade || '12'),
            topic: q.topic || ex.title || 'Đề Giáo viên'
          })
        );
      });
    });
    return [...customBank, ...customPart2, ...TF];
  }

  function getAllSaQuestions() {
    const st = Store.getState();
    const customBank = (st.customSaBank || []).map((q, idx) =>
      Object.assign({}, q, {
        id: q.id || `bsa-${idx + 1}`,
        grade: String(q.grade || '12'),
        category: q.category || 'Ngân hàng GV',
        topic: q.topic || 'Ngân hàng Trả lời ngắn',
        level: q.level || 'Vận dụng',
        source: 'teacher_bank'
      })
    );
    const customExams = st.customExams || [];
    const customPart3 = [];
    customExams.forEach((ex) => {
      (ex.part3 || []).forEach((q, idx) => {
        customPart3.push(
          Object.assign({}, q, {
            id: q.id || `${ex.id}-p3-${idx + 1}`,
            grade: String(q.grade || ex.grade || '12'),
            category: q.category || 'Đề GV',
            topic: q.topic || ex.title || 'Đề Giáo viên'
          })
        );
      });
    });
    return [...customBank, ...customPart3, ...SA];
  }

  // ==================== HELPERS ====================
  const $ = (sel, root = document) => root.querySelector(sel);
  const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // ==================== HIỂN THỊ BẢNG SỐ LIỆU & BIỂU ĐỒ ĐỊA LÍ ====================
  function isNumericCellText(str) {
    const s = String(str || '').trim();
    if (!s) return false;
    return /^[+\-–]?\d[\d\s.,%]*$/.test(s);
  }

  function renderGeoTableHtml(tbl, opts = {}) {
    if (!tbl || !Array.isArray(tbl.rows) || !tbl.rows.length) return '';
    const hdrRows = Math.min(Math.max(1, Number(tbl.headerRows) || 1), tbl.rows.length);
    const renderRow = (row, isHead) => {
      const cells = (row || [])
        .map((rawCell, ci) => {
          const c = typeof rawCell === 'string' ? { text: rawCell, colspan: 1, rowspan: 1 } : rawCell || {};
          const tag = isHead ? 'th' : 'td';
          const cs = c.colspan > 1 ? ` colspan="${Number(c.colspan)}"` : '';
          const rs = c.rowspan > 1 ? ` rowspan="${Number(c.rowspan)}"` : '';
          let alignCls = '';
          if (c.align === 'center') alignCls = ' is-center';
          else if (c.align === 'right') alignCls = ' is-right';
          else if (c.align === 'left') alignCls = ' is-left';
          else if (!isHead) {
            alignCls = ci === 0 && !isNumericCellText(c.text) ? ' is-left' : isNumericCellText(c.text) ? ' is-num' : ' is-center';
          }
          const boldCls = !isHead && c.bold ? ' is-bold' : '';
          const content = esc(c.text || '').replace(/\n/g, '<br/>');
          return `<${tag}${cs}${rs} class="${(alignCls + boldCls).trim()}">${content || '&nbsp;'}</${tag}>`;
        })
        .join('');
      return `<tr>${cells}</tr>`;
    };
    const headHtml = `<thead>${tbl.rows.slice(0, hdrRows).map((r) => renderRow(r, true)).join('')}</thead>`;
    const bodyRows = tbl.rows.slice(hdrRows);
    const bodyHtml = bodyRows.length ? `<tbody>${bodyRows.map((r) => renderRow(r, false)).join('')}</tbody>` : '';
    const capHtml = tbl.caption ? `<div class="geo-q-table-caption">${esc(tbl.caption)}</div>` : '';
    const noteHtml = tbl.note ? `<div class="geo-q-table-note">${esc(tbl.note)}</div>` : '';
    const cls = opts.compact ? 'geo-q-table-wrap is-compact' : 'geo-q-table-wrap';
    return `<div class="${cls}">${capHtml}<div class="geo-q-table-scroll"><table class="geo-q-table">${headHtml}${bodyHtml}</table></div>${noteHtml}</div>`;
  }

  function renderGeoImageHtml(img, opts = {}) {
    if (!img || !img.src) return '';
    const src = String(img.src).trim();
    if (!/^data:image\/|^https?:\/\/|^assets\//i.test(src)) return '';
    const alt = img.alt || 'Biểu đồ / Hình minh họa Địa lí';
    const caption = img.caption || '';
    const zoomBtn = opts.forPrint
      ? ''
      : `<button type="button" class="geo-q-zoom-btn" data-geo-zoom-img="1" title="Phóng to xem rõ số liệu biểu đồ">🔍 Phóng to</button>`;
    const cls = opts.compact ? 'geo-q-figure is-compact' : 'geo-q-figure';
    return `
      <figure class="${cls}">
        <div class="geo-q-figure-stage">
          <img class="geo-q-chart-img" src="${esc(src)}" alt="${esc(alt)}" loading="lazy" data-geo-zoom-img="1" />
          ${zoomBtn}
        </div>
        ${caption ? `<figcaption class="geo-q-figcaption">${esc(caption)}</figcaption>` : ''}
      </figure>`;
  }

  // Khôi phục thông minh bảng số liệu bị nối thành chuỗi ở các câu hỏi/đề cũ đã tải lên trước đây:
  // Hỗ trợ: (1) Bảng nhiều năm/tháng (2–12 cột), (2) Bảng 1 năm 2 cột dọc (VD: "Năm 2024 Tổng số 51860,3 Kinh tế Nhà nước 4018,8..."),
  // và (3) Bảng không theo năm nằm sau "(Đơn vị: ...)" trước "(Nguồn: ...)" hoặc câu hỏi!
  function tryParseLegacyInlineTable(rawText) {
    const s = String(rawText || '').trim();
    if (!s || s.length < 28) return null;

    const extractSourceNote = (tailStr) => {
      const m = String(tailStr || '').match(/^(\(\s*(?:Nguồn|Theo)\s*:[^)]{3,160}\))\s*(.*)$/i);
      if (m) return { note: m[1].trim(), after: (m[2] || '').trim() };
      return { note: '', after: String(tailStr || '').trim() };
    };

    const numTok = '[+\\-–]?\\d+(?:[.,]\\d+)?%?(?!\\s*tuổi|\\s*năm|\\s*tháng)';
    const stopPromptRe = /^(?:Căn\s*cứ|Dựa\s*vào|Cho\s*biết|Hãy|Nhận\s*xét|Biểu\s*đồ|Theo\s*bảng|Từ\s*bảng|Tính\b|So\s*với|Hỏi\b|\(\s*(?:Nguồn|Theo)\s*:)/i;

    // DẠNG 1: Bảng ngang nhiều năm (2 đến 12 cột: "Năm 2015 2022 ..." hoặc "Năm 2010 2015 2019 2020 2021 2022 ...")
    const yearHdrRe = /(?:^|\s)(Năm|Giai\s*đoạn)\s+((?:(?:19|20)\d{2}\s+){1,11}(?:19|20)\d{2})\s+/gi;
    let yearHdrMatch;
    while ((yearHdrMatch = yearHdrRe.exec(s)) !== null) {
      const hdrLabel = yearHdrMatch[1].trim();
      const years = yearHdrMatch[2].trim().split(/\s+/);
      const colCount = years.length;
      if (colCount >= 2 && colCount <= 12) {
        const before = s.slice(0, yearHdrMatch.index).trim();
        let rest = s.slice(yearHdrMatch.index + yearHdrMatch[0].length).trim();
        const rowRe = new RegExp(`^([^\\d]{2,80}?)\\s+((?:${numTok}\\s+){${colCount - 1}}${numTok})(?=\\s|$)`);
        const parsedDataRows = [];
        let guard = 0;
        while (rest && guard < 15 && !stopPromptRe.test(rest)) {
          guard++;
          const m = rest.match(rowRe);
          if (!m) break;
          const lbl = m[1].trim().replace(/[:\-–]+$/, '').trim();
          const vals = m[2].trim().split(/\s+/);
          if (!lbl || vals.length !== colCount || stopPromptRe.test(lbl)) break;
          parsedDataRows.push([
            { text: lbl, colspan: 1, rowspan: 1, bold: false, align: 'left' },
            ...vals.map((v) => ({ text: v, colspan: 1, rowspan: 1, bold: false, align: 'center' }))
          ]);
          rest = rest.slice(m[0].length).trim();
        }
        if (parsedDataRows.length >= 1) {
          const { note, after } = extractSourceNote(rest);
          const headerRow = [
            { text: hdrLabel, colspan: 1, rowspan: 1, bold: true, align: 'center' },
            ...years.map((y) => ({ text: y, colspan: 1, rowspan: 1, bold: true, align: 'center' }))
          ];
          return {
            before,
            table: { caption: '', note, headerRows: 1, rows: [headerRow, ...parsedDataRows] },
            after
          };
        }
      }
    }

    // DẠNG 2: Bảng 1 năm 2 cột dọc (quét MỌI cụm "Năm 20xx" để không bị đánh lừa bởi "năm 2024" trong câu tiêu đề trước "(Đơn vị: ...)"!)
    const singleYearRe = /(?:^|\s)(Năm)\s+((?:19|20)\d{2})\s+/gi;
    let singleYearMatch;
    while ((singleYearMatch = singleYearRe.exec(s)) !== null) {
      if (!/(?:bảng\s*số\s*liệu|đơn\s*vị\s*:)/i.test(s.slice(0, singleYearMatch.index + 12))) continue;
      const yr = singleYearMatch[2].trim();
      const before = s.slice(0, singleYearMatch.index).trim();
      let rest = s.slice(singleYearMatch.index + singleYearMatch[0].length).trim();
      const pairRe = new RegExp(`^([^\\d()]{2,76}?)\\s+(${numTok})(?=\\s|$)`);
      const pairs = [];
      let guard = 0;
      while (rest && guard < 18 && !stopPromptRe.test(rest)) {
        guard++;
        const m = rest.match(pairRe);
        if (!m) break;
        const lbl = m[1].trim().replace(/[:\-–,]+$/, '').trim();
        const val = m[2].trim();
        if (!lbl || lbl.length < 2 || stopPromptRe.test(lbl)) break;
        if (/(?:hãy|cho\s*biết|nhận\s*xét|tỉ\s*trọng|cao\s*hơn|thấp\s*hơn|bao\s*nhiêu)/i.test(lbl)) break;
        pairs.push([
          { text: lbl, colspan: 1, rowspan: 1, bold: /^tổng\b/i.test(lbl), align: 'left' },
          { text: val, colspan: 1, rowspan: 1, bold: /^tổng\b/i.test(lbl), align: 'center' }
        ]);
        rest = rest.slice(m[0].length).trim();
      }
      if (pairs.length >= 2) {
        const { note, after } = extractSourceNote(rest);
        const headerRow = [
          { text: 'Chỉ tiêu / Thành phần', colspan: 1, rowspan: 1, bold: true, align: 'center' },
          { text: `Năm ${yr}`, colspan: 1, rowspan: 1, bold: true, align: 'center' }
        ];
        return {
          before,
          table: { caption: '', note, headerRows: 1, rows: [headerRow, ...pairs] },
          after
        };
      }
    }

    // DẠNG 3: Bảng tháng 1..12 (VD: "Tháng 1 2 3 4 5 6 7 8 9 10 11 12 Nhiệt độ ...")
    const monthHdrRe = /(?:^|\s)(Tháng)\s+((?:\d{1,2}\s+){3,11}\d{1,2})\s+/gi;
    let monthHdrMatch;
    while ((monthHdrMatch = monthHdrRe.exec(s)) !== null) {
      const months = monthHdrMatch[2].trim().split(/\s+/);
      const colCount = months.length;
      const before = s.slice(0, monthHdrMatch.index).trim();
      let rest = s.slice(monthHdrMatch.index + monthHdrMatch[0].length).trim();
      const rowRe = new RegExp(`^([^\\d]{2,70}?)\\s+((?:${numTok}\\s+){${colCount - 1}}${numTok})(?=\\s|$)`);
      const parsedRows = [];
      let guard = 0;
      while (rest && guard < 10 && !stopPromptRe.test(rest)) {
        guard++;
        const m = rest.match(rowRe);
        if (!m) break;
        const lbl = m[1].trim().replace(/[:\-–]+$/, '').trim();
        const vals = m[2].trim().split(/\s+/);
        if (!lbl || vals.length !== colCount || stopPromptRe.test(lbl)) break;
        parsedRows.push([
          { text: lbl, colspan: 1, rowspan: 1, bold: false, align: 'left' },
          ...vals.map((v) => ({ text: v, colspan: 1, rowspan: 1, bold: false, align: 'center' }))
        ]);
        rest = rest.slice(m[0].length).trim();
      }
      if (parsedRows.length >= 1) {
        const { note, after } = extractSourceNote(rest);
        const headerRow = [
          { text: 'Tháng', colspan: 1, rowspan: 1, bold: true, align: 'center' },
          ...months.map((mm) => ({ text: mm, colspan: 1, rowspan: 1, bold: true, align: 'center' }))
        ];
        return {
          before,
          table: { caption: '', note, headerRows: 1, rows: [headerRow, ...parsedRows] },
          after
        };
      }
    }

    return null;
  }

  function getQuestionMediaBlocks(q) {
    if (!q) return [];
    if (Array.isArray(q.mediaBlocks) && q.mediaBlocks.length) return q.mediaBlocks;
    const blocks = [];
    if (Array.isArray(q.tables)) q.tables.forEach((t) => blocks.push({ type: 'table', table: t }));
    if (Array.isArray(q.images)) q.images.forEach((im) => blocks.push({ type: 'image', image: im }));
    return blocks;
  }

  function countQuestionMedia(q) {
    const blocks = getQuestionMediaBlocks(q);
    let tables = 0;
    let images = 0;
    blocks.forEach((b) => {
      if (b.type === 'table') tables++;
      else if (b.type === 'image') images++;
    });
    if (!tables && !images) {
      const legacy = tryParseLegacyInlineTable(q && (q.stem || q.context || ''));
      if (legacy) tables = 1;
    }
    return { tables, images };
  }

  function renderQuestionMediaHtml(q, opts = {}) {
    const blocks = getQuestionMediaBlocks(q);
    if (!blocks.length && !(q && q.stemAfter)) return '';
    const parts = blocks.map((b) => {
      if (b.type === 'table') return renderGeoTableHtml(b.table, opts);
      if (b.type === 'image') return renderGeoImageHtml(b.image, opts);
      return '';
    });
    const afterHtml = q && q.stemAfter
      ? `<p class="${opts.afterClass || 'q-stem geo-q-stem-after'}">${esc(q.stemAfter).replace(/\n/g, '<br/>')}</p>`
      : '';
    return `<div class="geo-q-media">${parts.join('')}${afterHtml}</div>`;
  }

  function renderRichQuestionTextAndMedia(q, primaryText, opts = {}) {
    const text = String(primaryText || '').trim();
    const hasNativeMedia = getQuestionMediaBlocks(q).length > 0;
    const stemTag = opts.stemTag || 'p';
    const stemClass = opts.stemClass || 'q-stem';
    const prefixHtml = opts.prefixHtml || '';

    if (!hasNativeMedia && text) {
      const legacy = tryParseLegacyInlineTable(text);
      if (legacy) {
        return (
          `<${stemTag} class="${stemClass}">${prefixHtml}${esc(legacy.before || 'Cho bảng số liệu:')}</${stemTag}>` +
          `<div class="geo-q-media">${renderGeoTableHtml(legacy.table, opts)}` +
          (legacy.after ? `<p class="${opts.afterClass || 'q-stem geo-q-stem-after'}">${esc(legacy.after)}</p>` : '') +
          `</div>`
        );
      }
    }
    const primaryHtml = (text || prefixHtml)
      ? `<${stemTag} class="${stemClass}">${prefixHtml}${esc(text).replace(/\n/g, '<br/>')}</${stemTag}>`
      : '';
    return primaryHtml + renderQuestionMediaHtml(q, opts);
  }

  function openGeoChartLightbox(src, caption = '') {
    if (!src) return;
    let ov = document.getElementById('geoChartZoomOverlay');
    if (!ov) {
      ov = document.createElement('div');
      ov.id = 'geoChartZoomOverlay';
      ov.className = 'geo-chart-lightbox';
      ov.innerHTML = `
        <div class="geo-chart-lightbox-card" role="dialog" aria-modal="true">
          <div class="geo-chart-lightbox-head">
            <strong id="geoChartZoomTitle">📈 Xem phóng to Biểu đồ / Hình minh họa</strong>
            <button type="button" class="btn btn-outline btn-sm" id="geoChartZoomCloseBtn">✕ Đóng</button>
          </div>
          <div class="geo-chart-lightbox-body">
            <img id="geoChartZoomImg" src="" alt="Biểu đồ Địa lí" />
            <p id="geoChartZoomCaption" class="small muted"></p>
          </div>
        </div>`;
      document.body.appendChild(ov);
      ov.addEventListener('click', (e) => {
        if (e.target === ov || e.target.id === 'geoChartZoomCloseBtn') {
          ov.classList.remove('is-open');
        }
      });
    }
    const imgEl = ov.querySelector('#geoChartZoomImg');
    const capEl = ov.querySelector('#geoChartZoomCaption');
    if (imgEl) imgEl.src = src;
    if (capEl) {
      capEl.textContent = caption || '';
      capEl.style.display = caption ? 'block' : 'none';
    }
    ov.classList.add('is-open');
  }

  document.addEventListener('click', (e) => {
    const trigger = e.target && e.target.closest ? e.target.closest('[data-geo-zoom-img]') : null;
    if (!trigger) return;
    const fig = trigger.closest('.geo-q-figure');
    const img = trigger.tagName === 'IMG' ? trigger : fig && fig.querySelector('img.geo-q-chart-img');
    if (!img || !img.src) return;
    const cap = fig && fig.querySelector('figcaption') ? fig.querySelector('figcaption').textContent : img.alt || '';
    openGeoChartLightbox(img.src, cap);
  });

  function initials(name) {
    const parts = String(name || 'HS').trim().split(/\s+/);
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[parts.length - 2][0] + parts[parts.length - 1][0]).toUpperCase();
  }

  function gradePillClass(gradeOrClass) {
    const g = Store.extractGradeFromClass(gradeOrClass);
    if (g === '10') return 'grade-pill-10';
    if (g === '11') return 'grade-pill-11';
    return 'grade-pill-12';
  }

  function gradeCardClass(gradeOrClass) {
    const g = Store.extractGradeFromClass(gradeOrClass);
    if (g === '10') return 'grade-card-10';
    if (g === '11') return 'grade-card-11';
    return 'grade-card-12';
  }

  function toast(msg, type = '') {
    const wrap = $('#toastContainer');
    const el = document.createElement('div');
    el.className = 'toast ' + type;
    el.textContent = msg;
    wrap.appendChild(el);
    setTimeout(() => el.remove(), 3600);
  }

  function formatTime(sec) {
    const m = Math.floor(sec / 60);
    const s = sec % 60;
    return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
  }

  function formatDateVN(iso) {
    if (!iso) return '';
    const [y, m, d] = iso.split('-');
    return `${d}/${m}/${y}`;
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

  function tfScoreForCount(correctCount) {
    const map = { 0: 0, 1: 0.1, 2: 0.25, 3: 0.5, 4: 1.0 };
    return map[correctCount] ?? 0;
  }

  function typeLabel(type) {
    const map = {
      'de-thi': 'Đề thi thử 18–4–6',
      'trac-nghiem': 'Trắc nghiệm',
      'dung-sai': 'Đúng / Sai',
      'tra-loi-ngan': 'Trả lời ngắn',
      'ly-thuyet': 'Lý thuyết kèm kiểm tra',
      'kho-hinh-anh': 'Đọc Atlat & Biểu đồ'
    };
    return map[type] || type;
  }

  // ==================== ROUTING & HEADER ====================
  function navigate(route) {
    const valid = ['home', 'ly-thuyet', 'de-thi', 'trac-nghiem', 'dung-sai', 'tra-loi-ngan', 'kho-hinh-anh', 'hoc-sinh', 'thi-dua', 'giao-vien'];
    if (!valid.includes(route)) route = 'home';
    // Nếu học sinh đang trong chế độ thi thử 35 phút mà mở mục khác (VD: Lý thuyết, Atlat) -> báo đỏ phạm quy
    if ((ui.route === 'trac-nghiem' || ui.route === 'de-thi') && route !== ui.route && isExamMonitoringActive()) {
      triggerExamViolation('Rời phòng thi sang mục khác để tra cứu tài liệu');
    }
    ui.route = route;
    if (window.location.hash !== '#' + route) {
      history.replaceState(null, '', '#' + route);
    }
    $$('.page-view').forEach((v) => v.classList.toggle('active', v.dataset.view === route));

    // Đồng bộ trạng thái active cho thanh điều hướng 6 nhóm chính
    const pillarRouteMap = {
      'ly-thuyet': 'ly-thuyet',
      'de-thi': 'de-thi',
      'trac-nghiem': 'de-thi',
      'dung-sai': 'de-thi',
      'tra-loi-ngan': 'de-thi',
      'kho-hinh-anh': 'kho-hinh-anh',
      'hoc-sinh': 'hoc-sinh',
      'thi-dua': 'thi-dua',
      'giao-vien': 'giao-vien'
    };
    const activeTop = pillarRouteMap[route] || '';
    $$('.nav-link').forEach((a) => a.classList.toggle('active', a.dataset.route === activeTop));

    // Đồng bộ thanh điều hướng dưới cùng trên điện thoại
    const mobileMap = {
      'trac-nghiem': 'de-thi',
      'dung-sai': 'de-thi',
      'tra-loi-ngan': 'de-thi',
      'hoc-sinh': 'thi-dua',
      'giao-vien': 'thi-dua'
    };
    const activeMb = mobileMap[route] || route;
    $$('#mobileBottomNav .mb-item').forEach((b) => b.classList.toggle('active', b.dataset.route === activeMb));

    $('#mainNav').classList.remove('open');
    $$('.nav-pillar.open').forEach((p) => p.classList.remove('open'));
    window.scrollTo({ top: 0, behavior: 'smooth' });
    renderCurrentView();

    // Khi HS mở Phòng thi / Trắc nghiệm / Lý thuyết / Trang chủ -> tự động kéo đồng bộ tức thì từ GV (xóa đề, giao bài)
    if (
      Store.getState().role !== 'teacher' &&
      (route === 'de-thi' || route === 'trac-nghiem' || route === 'ly-thuyet' || route === 'home') &&
      !(ui.mcqMode === 'exam' && !ui.mcqSubmitted && ui.examLockEngaged)
    ) {
      Store.pullCloudSchoolData(true).then((cr) => {
        if (cr && cr.synced) {
          const delSet = new Set(Store.getState().deletedExamIds || []);
          if (ui.activeCustomExam && delSet.has(ui.activeCustomExam.id)) {
            ui.activeCustomExam = null;
            ui.mcqList = [];
          }
          if (ui.isFullMock && !ui.activeCustomExam && delSet.has('__builtin_mock__')) {
            ui.isFullMock = false;
            ui.mcqList = [];
          }
          renderHeader();
          renderCurrentView();
        }
      });
    }
  }

  function scrollToAnchorSmooth(id) {
    setTimeout(() => {
      const el = document.getElementById(id);
      if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 80);
  }

  function closeAllNavDropdowns(triggerEl) {
    $('#mainNav')?.classList.remove('open');
    $$('.nav-pillar.open').forEach((p) => p.classList.remove('open'));
    if (document.activeElement && typeof document.activeElement.blur === 'function') {
      document.activeElement.blur();
    }
    const pillar = triggerEl && triggerEl.closest ? triggerEl.closest('.nav-pillar') : null;
    if (pillar) {
      pillar.classList.add('just-closed');
      const clearClosed = () => pillar.classList.remove('just-closed');
      pillar.addEventListener('mouseleave', clearClosed, { once: true });
      setTimeout(clearClosed, 650);
    }
  }

  function handleNavAction(action, triggerEl) {
    if (!action) return;
    closeAllNavDropdowns(triggerEl);
    $('#notifPanel')?.classList.add('hidden');
    $('#accountPanel')?.classList.add('hidden');

    // 1. KHO KIẾN THỨC
    if (action === 'theory-10' || action === 'theory-11' || action === 'theory-12') {
      ui.theoryGrade = action.split('-')[1];
      ui.theoryViewMode = 'all';
      ui.theorySearch = '';
      ui.activeLessonId = null;
      ui.activeVideoStep = 0;
      const searchEl = $('#theorySearch');
      if (searchEl) searchEl.value = '';
      navigate('ly-thuyet');
      return;
    }
    if (action === 'theory-mindmap') {
      ui.theoryViewMode = 'all';
      navigate('ly-thuyet');
      return;
    }

    // 3. KĨ NĂNG ĐỊA LÍ
    if (action.startsWith('media-')) {
      const sub = action.replace('media-', '');
      ui.mediaSub = sub;
      navigate('kho-hinh-anh');
      return;
    }

    // 4. HỒ SƠ HỌC TẬP
    if (action.startsWith('hs-')) {
      navigate('hoc-sinh');
      $$('#profileQuickJumpTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.navAction === action));
      scrollToAnchorSmooth(action);
      return;
    }

    // 5. THI ĐUA
    if (action.startsWith('td-')) {
      navigate('thi-dua');
      $$('#thiDuaQuickJumpTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.navAction === action));
      scrollToAnchorSmooth(action);
      return;
    }

    // 6. QUẢN TRỊ
    if (action.startsWith('gv-')) {
      const subMap = {
        'gv-classes': 'classes',
        'gv-assign': 'assign',
        'gv-reports': 'reports',
        'gv-alerts': 'v2-admin',
        'gv-gradebook': 'gradebook',
        'gv-bank-matrix': 'bank-matrix',
        'gv-games': 'games'
      };
      if (action === 'gv-monitor') {
        navigate('giao-vien');
        setTimeout(() => {
          if (typeof openLiveMonitorModal === 'function') openLiveMonitorModal();
        }, 120);
        return;
      }
      ui.teacherSub = subMap[action] || 'classes';
      navigate('giao-vien');
    }
  }

  function renderHeader() {
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    document.body.classList.toggle('role-teacher', st.role === 'teacher');
    if (st.role === 'teacher') {
      $('#headerAvatar').textContent = 'GV';
      $('#headerUserName').textContent = 'Cô Trâm';
      $('#headerUserRole').textContent = 'Giáo viên Địa lí';
    } else {
      $('#headerAvatar').textContent = initials(cur.name);
      $('#headerUserName').textContent = cur.name;
      $('#headerUserRole').textContent = `ID: ${cur.accountId} · ${cur.className}`;
    }

    const curBox = $('#currentAccountBox');
    if (curBox) {
      curBox.innerHTML = `
        <div><strong>Đang đăng nhập:</strong> ${esc(cur.name)} <span class="pill-soft ${gradePillClass(cur.className)}">${esc(cur.className)}</span></div>
        <div class="small muted" style="margin-top:4px;">ID: <code>${esc(cur.accountId)}</code> · MK mặc định: <code>${esc(cur.password)}</code></div>
      `;
    }

    const sel = $('#studentSelect');
    sel.innerHTML = st.students
      .map((s) => `<option value="${esc(s.id)}" ${s.id === st.currentStudentId ? 'selected' : ''}>${esc(s.accountId)} · ${esc(s.name)} (${esc(s.className)})</option>`)
      .join('');

    const syncInfo = $('#loginSyncInfo');
    if (syncInfo) {
      const clsCnt = Store.getUniqueClasses().length;
      const customL = (st.customLessons || []).length;
      syncInfo.textContent = `✅ Đang có ${st.students.length} tài khoản học sinh (${clsCnt} lớp)${customL ? ` · ${customL} bài GV tải lên` : ''}`;
    }

    $$('.role-tab').forEach((btn) => btn.classList.toggle('active', btn.dataset.role === st.role));
    $('#studentPickerWrap').classList.toggle('hidden', st.role !== 'student');
    $('#teacherInfoWrap').classList.toggle('hidden', st.role !== 'teacher');

    renderNotifications();
  }

  function buildNotificationItems() {
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    const today = Store.getToday();
    const tomorrow = Store.isoDateOffset(1);
    const items = [];

    if (st.role === 'student') {
      if (!cur.attendanceDates.includes(today)) {
        items.push({
          title: '🔥 Chưa giữ chuỗi đăng nhập hôm nay',
          meta: 'Đăng nhập giữ chuỗi ngay để cộng +1đ và không bị đứt chuỗi streak!',
          level: 'urgent',
          actionRoute: 'hoc-sinh'
        });
      }
      const pending = Store.getPendingAssignmentsFor(cur);
      pending.forEach((as) => {
        const isOverdue = as.deadline < today;
        const isSoon = as.deadline === today || as.deadline === tomorrow;
        items.push({
          title: (isOverdue ? '🚨 Quá hạn: ' : isSoon ? '⏰ Sắp hết hạn (<24h): ' : '📝 Bài chưa làm: ') + as.title,
          meta: `Hạn chót: ${formatDateVN(as.deadline)} · Kênh: ${as.channels.join(', ')}`,
          level: isOverdue ? 'overdue' : 'urgent',
          actionRoute: as.type
        });
      });
    }

    st.customNotifications.slice(0, 6).forEach((n) => {
      items.push({
        title: n.title,
        meta: n.meta,
        level: n.level || '',
        actionRoute: n.actionRoute || 'hoc-sinh',
        isViolation: Boolean(n.violationId)
      });
    });

    return items;
  }

  function renderNotifications() {
    const st = Store.getState();
    const items = buildNotificationItems();
    const unread = st.notificationsRead ? 0 : items.length;
    const badge = $('#notifCount');
    badge.textContent = unread;
    badge.classList.toggle('hidden', unread === 0);

    const list = $('#notifList');
    if (!items.length) {
      list.innerHTML = '<p class="muted small">🎉 Không có thông báo nhắc nhở nào. Em đã hoàn thành rất tốt!</p>';
      return;
    }
    list.innerHTML = items
      .map(
        (it) => `
        <div class="notif-item ${esc(it.level)}" data-goto="${esc(it.actionRoute || '')}" ${it.isViolation ? 'data-open-violations="1"' : ''} style="cursor:pointer;">
          <strong>${esc(it.title)}</strong>
          <span class="muted small">${esc(it.meta)}</span>
        </div>`
      )
      .join('');
  }

  // ==================== 1. TRANG CHỦ ====================
  const MISSION_SVG = {
    heroScene: `
      <svg viewBox="0 0 64 64" fill="none" xmlns="http://www.w3.org/2000/svg">
        <circle cx="48" cy="15" r="8" fill="#FDE68A" stroke="#D97706" stroke-width="2"/>
        <path d="M48 4v3M48 23v3M37 15h3M56 15h3M40.5 7.5l2 2M53.5 20.5l2 2" stroke="#D97706" stroke-width="1.8" stroke-linecap="round"/>
        <rect x="8" y="14" width="34" height="42" rx="7" fill="#FFFFFF" stroke="#1F7A52" stroke-width="2.2"/>
        <rect x="17" y="10" width="16" height="8" rx="3.5" fill="#A7F3D0" stroke="#1F7A52" stroke-width="2"/>
        <path d="M15 28l3 3 6-6" stroke="#16A34A" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>
        <path d="M28 28h8" stroke="#1F7A52" stroke-width="2.2" stroke-linecap="round"/>
        <path d="M15 38l3 3 6-6" stroke="#2563EB" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>
        <path d="M28 38h8" stroke="#2563EB" stroke-width="2.2" stroke-linecap="round"/>
        <circle cx="18" cy="48" r="2.6" fill="#F59E0B"/>
        <path d="M25 48h11" stroke="#D97706" stroke-width="2.2" stroke-linecap="round"/>
        <circle cx="47" cy="44" r="11" fill="#DBEAFE" stroke="#255B8A" stroke-width="2.2"/>
        <path d="M47 36l2.4 5.2 5.6.8-4 4 .9 5.5L47 48.8l-4.9 2.7.9-5.5-4-4 5.6-.8L47 36Z" fill="#F59E0B" stroke="#B45309" stroke-width="1.4" stroke-linejoin="round"/>
      </svg>`,
    tabToday: `
      <svg viewBox="0 0 40 40" fill="none">
        <circle cx="20" cy="20" r="9" fill="#FDE68A" stroke="#D97706" stroke-width="2.2"/>
        <path d="M20 5v4M20 31v4M5 20h4M31 20h4M9.4 9.4l2.8 2.8M27.8 27.8l2.8 2.8M30.6 9.4l-2.8 2.8M12.2 27.8l-2.8 2.8" stroke="#E08B22" stroke-width="2.2" stroke-linecap="round"/>
        <circle cx="29" cy="29" r="7" fill="#22C55E" stroke="#FFFFFF" stroke-width="2"/>
        <path d="M26 29l2 2 4-4" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>`,
    tabWeek: `
      <svg viewBox="0 0 40 40" fill="none">
        <rect x="5" y="8" width="30" height="26" rx="6" fill="#DBEAFE" stroke="#255B8A" stroke-width="2.2"/>
        <path d="M5 16h30" stroke="#255B8A" stroke-width="2"/>
        <path d="M13 5v6M27 5v6" stroke="#255B8A" stroke-width="2.4" stroke-linecap="round"/>
        <rect x="11" y="20" width="5" height="5" rx="1.5" fill="#38BDF8"/>
        <rect x="18" y="20" width="5" height="5" rx="1.5" fill="#38BDF8"/>
        <rect x="25" y="20" width="5" height="5" rx="1.5" fill="#2563EB"/>
        <path d="M11 29h14" stroke="#1D4ED8" stroke-width="2.2" stroke-linecap="round"/>
      </svg>`,
    tabMonth: `
      <svg viewBox="0 0 40 40" fill="none">
        <path d="M11 10h18v8a9 9 0 0 1-18 0v-8Z" fill="#FDE68A" stroke="#B45309" stroke-width="2.2"/>
        <path d="M11 13H7a3 3 0 0 0 3 6h1M29 13h4a3 3 0 0 1-3 6h-1" stroke="#B45309" stroke-width="2" stroke-linecap="round"/>
        <path d="M20 27v5M14 34h12" stroke="#9A3F2E" stroke-width="2.4" stroke-linecap="round"/>
        <path d="M20 12.5l1.5 3.1 3.4.5-2.5 2.4.6 3.4-3-1.6-3 1.6.6-3.4-2.5-2.4 3.4-.5L20 12.5Z" fill="#EA580C"/>
      </svg>`,
    checkin: `
      <svg viewBox="0 0 36 36" fill="none">
        <rect x="5" y="7" width="26" height="24" rx="5" fill="#FFFFFF" stroke="#1F7A52" stroke-width="2"/>
        <path d="M5 14h26" stroke="#1F7A52" stroke-width="1.8"/>
        <path d="M12 4v5M24 4v5" stroke="#1F7A52" stroke-width="2.2" stroke-linecap="round"/>
        <circle cx="18" cy="22.5" r="5.5" fill="#BBF7D0"/>
        <path d="M15 22.5l2.2 2.2 4.3-4.4" stroke="#15803D" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>`,
    theory: `
      <svg viewBox="0 0 36 36" fill="none">
        <path d="M5 9.5A3.5 3.5 0 0 1 8.5 6H17v22H8.5A3.5 3.5 0 0 0 5 31V9.5Z" fill="#BAE6FD" stroke="#1D6396" stroke-width="2"/>
        <path d="M31 9.5A3.5 3.5 0 0 0 27.5 6H19v22h8.5A3.5 3.5 0 0 1 31 31V9.5Z" fill="#FFFFFF" stroke="#1D6396" stroke-width="2"/>
        <path d="M22 12h6M22 16h6M22 20h4" stroke="#2563EB" stroke-width="1.8" stroke-linecap="round"/>
        <path d="M11 6v8l2-1.8L15 14V6" fill="#F59E0B" stroke="#B45309" stroke-width="1.4" stroke-linejoin="round"/>
      </svg>`,
    quiz: `
      <svg viewBox="0 0 36 36" fill="none">
        <circle cx="18" cy="18" r="12.5" fill="#FEF3C7" stroke="#D97706" stroke-width="2"/>
        <circle cx="18" cy="18" r="7.5" fill="#FFFFFF" stroke="#EA580C" stroke-width="2"/>
        <circle cx="18" cy="18" r="3" fill="#DC2626"/>
        <path d="M27 9l-7 7" stroke="#9A3F2E" stroke-width="2.2" stroke-linecap="round"/>
        <path d="M25 6l5 1-1 5-4-6Z" fill="#EF4444"/>
      </svg>`,
    atlat: `
      <svg viewBox="0 0 36 36" fill="none">
        <polygon points="4,9 13,6 23,10 32,7 32,27 23,30 13,26 4,29" fill="#DCFCE7" stroke="#1F7A52" stroke-width="2" stroke-linejoin="round"/>
        <path d="M13 6v20M23 10v20" stroke="#1F7A52" stroke-width="1.7"/>
        <circle cx="23.5" cy="16.5" r="4.5" fill="#FFFFFF" stroke="#D97706" stroke-width="2"/>
        <path d="M27 20l4 4" stroke="#D97706" stroke-width="2.4" stroke-linecap="round"/>
      </svg>`,
    assign: `
      <svg viewBox="0 0 36 36" fill="none">
        <rect x="7" y="6" width="22" height="25" rx="4.5" fill="#FFFFFF" stroke="#255B8A" stroke-width="2"/>
        <rect x="13" y="3.5" width="10" height="5" rx="2.5" fill="#93C5FD" stroke="#255B8A" stroke-width="1.8"/>
        <path d="M12 15h12M12 20h12M12 25h7" stroke="#2563EB" stroke-width="2" stroke-linecap="round"/>
        <circle cx="26" cy="26" r="5" fill="#F59E0B" stroke="#FFFFFF" stroke-width="1.8"/>
        <path d="M24 26l1.5 1.5 3-3" stroke="#FFFFFF" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>`,
    streak: `
      <svg viewBox="0 0 36 36" fill="none">
        <path d="M18 4c1 6-4.5 9-4.5 14.5a6.5 6.5 0 0 0 13 0c0-3.8-2.2-6.8-3.8-9-1.4 3-3.5 3-3.5 0 0-2-.5-3.8-1.2-5.5Z" fill="#FED7AA" stroke="#EA580C" stroke-width="2" stroke-linejoin="round"/>
        <path d="M18 16c-.8 2.4-2.5 3.6-2.5 6a3.5 3.5 0 0 0 7 0c0-2-1.5-4-4.5-6Z" fill="#F59E0B"/>
        <path d="M10 30h16" stroke="#EA580C" stroke-width="2.2" stroke-linecap="round"/>
      </svg>`,
    star: `
      <svg viewBox="0 0 36 36" fill="none">
        <path d="M18 4.5l3.9 7.9 8.7 1.3-6.3 6.1 1.5 8.7L18 24.4l-7.8 4.1 1.5-8.7-6.3-6.1 8.7-1.3L18 4.5Z" fill="#FDE68A" stroke="#D97706" stroke-width="2" stroke-linejoin="round"/>
        <circle cx="18" cy="17.5" r="3.2" fill="#FFFFFF" stroke="#B45309" stroke-width="1.6"/>
      </svg>`,
    scale: `
      <svg viewBox="0 0 36 36" fill="none">
        <path d="M18 7v22M11 29h14M8 12h20" stroke="#6D28D9" stroke-width="2.2" stroke-linecap="round"/>
        <path d="M9 12l-3.5 8h7L9 12ZM27 12l-3.5 8h7L27 12Z" fill="#DDD6FE" stroke="#6D28D9" stroke-width="1.8" stroke-linejoin="round"/>
        <circle cx="18" cy="7" r="2.6" fill="#A78BFA" stroke="#6D28D9" stroke-width="1.8"/>
      </svg>`,
    summit: `
      <svg viewBox="0 0 36 36" fill="none">
        <path d="M4 29L15 11l6.5 9.5 4-5.5L32 29H4Z" fill="#FED7AA" stroke="#9A3F2E" stroke-width="2" stroke-linejoin="round"/>
        <path d="M15 11v-6h8l-2 3 2 3h-8" fill="#EF4444" stroke="#9A3F2E" stroke-width="1.6" stroke-linejoin="round"/>
        <path d="M11.5 17l3.5 2 3.5-2" stroke="#FFFFFF" stroke-width="1.8" stroke-linecap="round"/>
      </svg>`,
    rocket: `
      <svg viewBox="0 0 36 36" fill="none">
        <path d="M22 6c5.5 0 8 2.5 8 8-3.5 5.5-8 10-13.5 12.5L11 21c2.5-5.5 7-10 11-15Z" fill="#BAE6FD" stroke="#1D6396" stroke-width="2" stroke-linejoin="round"/>
        <circle cx="22" cy="14" r="2.6" fill="#FFFFFF" stroke="#1D6396" stroke-width="1.8"/>
        <path d="M11 21l-4 1 3-6M16.5 26.5l-1 4 6-3" fill="#FDE68A" stroke="#D97706" stroke-width="1.6" stroke-linejoin="round"/>
        <path d="M7 29l4-4" stroke="#EF4444" stroke-width="2.4" stroke-linecap="round"/>
      </svg>`,
    shield: `
      <svg viewBox="0 0 36 36" fill="none">
        <path d="M18 4.5l11 4.5v8.5c0 6.8-4.7 11.7-11 14-6.3-2.3-11-7.2-11-14V9l11-4.5Z" fill="#E9D5FF" stroke="#7C3AED" stroke-width="2" stroke-linejoin="round"/>
        <path d="M13 18.5l3.2 3.2L23.5 14" stroke="#5B21B6" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>`,
    trophy: `
      <svg viewBox="0 0 36 36" fill="none">
        <path d="M10 7h16v8a8 8 0 0 1-16 0V7Z" fill="#FDE68A" stroke="#B45309" stroke-width="2"/>
        <path d="M10 10H6.5a2.5 2.5 0 0 0 2.5 5H10M26 10h3.5a2.5 2.5 0 0 1-2.5 5H26" stroke="#B45309" stroke-width="1.9" stroke-linecap="round"/>
        <path d="M18 23v5M12.5 30h11" stroke="#9A3F2E" stroke-width="2.4" stroke-linecap="round"/>
        <path d="M18 10l1.3 2.7 3 .4-2.2 2 .5 3-2.6-1.4-2.6 1.4.5-3-2.2-2 3-.4L18 10Z" fill="#EA580C"/>
      </svg>`
  };

  function buildStudentMissions(cur, st) {
    const today = Store.getToday();
    const checkedToday = cur.attendanceDates.includes(today);
    const streak = Store.calcStreak(cur.attendanceDates);
    const act = Store.getDailyActivity(cur.id, today);

    const classAssignments = (st.assignments || []).filter(
      (as) => as.className === 'Tất cả' || as.className === cur.className
    );
    const doneAssignCount = classAssignments.filter((as) => as.completedBy.includes(cur.id)).length;
    const totalAssignCount = Math.max(1, classAssignments.length);
    const nextPendingAs = classAssignments.find((as) => !as.completedBy.includes(cur.id));
    const badgeCount = (cur.badges || []).length;

    const todayMissions = [
      {
        id: 'm-day-theory',
        icon: MISSION_SVG.theory,
        tone: 'm-sky',
        title: `Hoàn thành 1 bài Lý thuyết kèm kiểm tra (Khối ${cur.grade})`,
        desc: 'Đọc trọng tâm và trả lời đúng câu kiểm tra nhanh cuối bài.',
        curVal: act.studiedTheory ? 1 : 0,
        targetVal: 1,
        progressLabel: act.studiedTheory ? '1/1 bài' : '0/1 bài',
        done: !!act.studiedTheory,
        reward: '+10 XP',
        actionLabel: 'Học Lý thuyết →',
        actionType: 'goto-grade-theory',
        grade: cur.grade
      },
      {
        id: 'm-day-quiz',
        icon: MISSION_SVG.quiz,
        tone: 'm-amber',
        title: nextPendingAs ? `Làm bài: ${nextPendingAs.title}` : 'Hoàn thành 1 bài Luyện tập Địa lí',
        desc: nextPendingAs
          ? `Bài cô giao (${typeLabel(nextPendingAs.type)}) · Đúng hạn nhận thêm +10 XP (Hạn ${formatDateVN(nextPendingAs.deadline)})`
          : 'Hoàn thành luyện tập nhận +20 XP (đạt ≥ 8đ cộng thêm +10 XP, đạt 10đ cộng +20 XP).',
        curVal: act.practicedQuiz ? 1 : 0,
        targetVal: 1,
        progressLabel: act.practicedQuiz ? '1/1 lượt' : '0/1 lượt',
        done: !!act.practicedQuiz,
        reward: '+20 XP luyện tập',
        actionLabel: 'Làm ngay →',
        actionType: 'goto',
        route: nextPendingAs ? nextPendingAs.type : 'trac-nghiem'
      },
      {
        id: 'm-day-atlat',
        icon: MISSION_SVG.atlat,
        tone: 'm-mint',
        title: 'Tra cứu 1 trang Atlat 2025 hoặc Biểu đồ',
        desc: 'Luyện kỹ năng đọc nhanh 31 trang Atlat sau sáp nhập & 4 dạng biểu đồ.',
        curVal: act.exploredAtlat ? 1 : 0,
        targetVal: 1,
        progressLabel: act.exploredAtlat ? '1/1 trang' : '0/1 trang',
        done: !!act.exploredAtlat,
        reward: 'Kỹ năng Atlat',
        actionLabel: 'Mở Atlat →',
        actionType: 'goto',
        route: 'kho-hinh-anh'
      }
    ];

    const weekMissions = [
      {
        id: 'm-week-assign',
        icon: MISSION_SVG.assign,
        tone: 'm-sky',
        title: 'Hoàn thành bài tập giáo viên giao trong tuần',
        desc: nextPendingAs
          ? `Còn bài "${nextPendingAs.title}" đang chờ em nộp.`
          : 'Em đã hoàn tất toàn bộ bài tập được giao tuần này!',
        curVal: doneAssignCount,
        targetVal: totalAssignCount,
        progressLabel: `${doneAssignCount}/${totalAssignCount} bài`,
        done: doneAssignCount >= totalAssignCount,
        reward: '+2đ đúng hạn',
        actionLabel: 'Làm bài giao →',
        actionType: 'goto',
        route: nextPendingAs ? nextPendingAs.type : 'hoc-sinh'
      },
      {
        id: 'm-week-streak',
        icon: MISSION_SVG.streak,
        tone: 'm-coral',
        title: 'Đăng nhập giữ chuỗi 5 ngày trong tuần',
        desc: 'Đăng nhập học đều đặn mỗi ngày để chạm mốc thưởng 7 ngày (+5đ).',
        curVal: Math.min(streak, 5),
        targetVal: 5,
        progressLabel: `${Math.min(streak, 5)}/5 ngày`,
        done: streak >= 5,
        reward: 'Mốc 7 ngày +5đ',
        actionLabel: checkedToday ? 'Xem lịch chuỗi →' : '🔥 Giữ chuỗi ngay',
        actionType: checkedToday ? 'goto' : 'checkin',
        route: 'hoc-sinh'
      },
      {
        id: 'm-week-points',
        icon: MISSION_SVG.star,
        tone: 'm-amber',
        title: 'Tích lũy 100 điểm học tập tuần này',
        desc: 'Ghi điểm qua đăng nhập giữ chuỗi, nộp bài đúng hạn và luyện đề đạt điểm cao.',
        curVal: Math.min(cur.weeklyPoints, 100),
        targetVal: 100,
        progressLabel: `${cur.weeklyPoints}/100 đ`,
        done: cur.weeklyPoints >= 100,
        reward: 'Top 10 BXH Tuần',
        actionLabel: 'Kiếm điểm →',
        actionType: 'goto',
        route: 'trac-nghiem'
      },
      {
        id: 'm-week-tf',
        icon: MISSION_SVG.scale,
        tone: 'm-violet',
        title: 'Chinh phục dạng Đúng/Sai & Trả lời ngắn',
        desc: 'Làm chủ cách chấm 0.1–0.25–0.5–1.0đ và bài tập tính toán ≤ 4 kí tự.',
        curVal: (cur.badges || []).includes('tfmaster') ? 1 : 0,
        targetVal: 1,
        progressLabel: (cur.badges || []).includes('tfmaster') ? 'Đã đạt' : 'Đang luyện',
        done: (cur.badges || []).includes('tfmaster'),
        reward: 'Huy hiệu Đúng/Sai',
        actionLabel: 'Luyện Đúng/Sai →',
        actionType: 'goto',
        route: 'dung-sai'
      }
    ];

    const monthMissions = [
      {
        id: 'm-month-points',
        icon: MISSION_SVG.summit,
        tone: 'm-coral',
        title: 'Cán mốc 350 điểm tích lũy trong tháng',
        desc: 'Bứt phá thứ hạng trên Bảng xếp hạng Tháng của trường.',
        curVal: Math.min(cur.monthlyPoints, 350),
        targetVal: 350,
        progressLabel: `${cur.monthlyPoints}/350 đ`,
        done: cur.monthlyPoints >= 350,
        reward: 'Quán quân Tháng',
        actionLabel: 'Xem BXH →',
        actionType: 'goto',
        route: 'hoc-sinh'
      },
      {
        id: 'm-month-count',
        icon: MISSION_SVG.rocket,
        tone: 'm-sky',
        title: 'Hoàn thành ít nhất 15 bài luyện tập tháng này',
        desc: 'Luyện đều cả Lý thuyết, Trắc nghiệm, Đúng/Sai và Trả lời ngắn.',
        curVal: Math.min(cur.completedCount, 15),
        targetVal: 15,
        progressLabel: `${cur.completedCount}/15 bài`,
        done: cur.completedCount >= 15,
        reward: 'Học sinh chăm chỉ',
        actionLabel: 'Luyện đề →',
        actionType: 'goto',
        route: 'trac-nghiem'
      },
      {
        id: 'm-month-badges',
        icon: MISSION_SVG.shield,
        tone: 'm-violet',
        title: 'Sưu tập 4 Huy hiệu Địa lí xuất sắc',
        desc: 'Mở khóa Chiến binh Atlat, Vua biểu đồ, Thần tốc TN THPT, Streak...',
        curVal: Math.min(badgeCount, 4),
        targetVal: 4,
        progressLabel: `${badgeCount}/4 huy hiệu`,
        done: badgeCount >= 4,
        reward: 'Bộ sưu tập VIP',
        actionLabel: 'Xem huy hiệu →',
        actionType: 'goto',
        route: 'hoc-sinh'
      },
      {
        id: 'm-month-avg',
        icon: MISSION_SVG.trophy,
        tone: 'm-amber',
        title: 'Giữ vững điểm trung bình tháng ≥ 8,5',
        desc: 'Thi thử đề 18–4–6 để nâng điểm trung bình và rèn tâm lý phòng thi.',
        curVal: Math.min(cur.avgScore, 8.5),
        targetVal: 8.5,
        progressLabel: `${cur.avgScore}/8.5 đ`,
        done: cur.avgScore >= 8.5,
        reward: 'Vinh danh Xuất sắc',
        actionLabel: 'Thi thử ngay →',
        actionType: 'goto',
        route: 'trac-nghiem'
      }
    ];

    return { today: todayMissions, week: weekMissions, month: monthMissions };
  }

  function renderHomeMissionBoard(targetEl) {
    const board = targetEl || $('#homeMissionBoard');
    if (!board) return;
    const st = Store.getState();

    // Khi đang ở chế độ Giáo viên, hiển thị dải xem nhanh chuyển sang học sinh hoặc giao bài
    if (st.role === 'teacher') {
      board.classList.add('is-teacher-preview');
      board.innerHTML = `
        <div style="display:flex;align-items:center;gap:12px;">
          <div class="mission-hero-art" style="width:46px;height:46px;border-radius:12px;">${MISSION_SVG.heroScene}</div>
          <div>
            <strong style="display:block;color:#143627;">📋 Bảng Nhiệm vụ Học sinh (Hôm nay · Tuần này · Tháng này)</strong>
            <span class="small muted">Đang hiển thị tự động trên Trang chủ khi học sinh đăng nhập. Cô có thể giao thêm bài tập mới ở góc Giáo viên.</span>
          </div>
        </div>
        <div class="btn-row">
          <button class="btn btn-outline btn-sm" id="previewAsStudentBtn" type="button">👀 Xem thử góc Học sinh</button>
          <button class="btn btn-primary btn-sm" data-goto="giao-vien" type="button">➕ Giao bài mới</button>
        </div>
      `;
      $('#previewAsStudentBtn')?.addEventListener('click', () => {
        st.role = 'student';
        Store.save();
        renderHeader();
        renderHome();
        toast('Đã chuyển sang giao diện Học sinh để xem Bảng nhiệm vụ!');
      });
      return;
    }

    board.classList.remove('is-teacher-preview');
    const cur = Store.getCurrentStudent();
    const groups = buildStudentMissions(cur, st);
    const activeKey = ['today', 'week', 'month'].includes(ui.missionTab) ? ui.missionTab : 'today';

    const countDone = (arr) => arr.filter((m) => m.done).length;
    const allMissions = [...groups.today, ...groups.week, ...groups.month];
    const totalDone = countDone(allMissions);
    const totalPct = Math.round((totalDone / allMissions.length) * 100);
    const ringCircum = 2 * Math.PI * 18;
    const ringOffset = ringCircum * (1 - totalPct / 100);

    const periodDefs = [
      {
        key: 'today',
        cls: 'period-today',
        title: 'Hôm nay',
        sub: `Mục tiêu ngày ${formatDateVN(Store.getToday())}`,
        art: MISSION_SVG.tabToday,
        barCls: '',
        heading: '☀️ Nhiệm vụ cần hoàn thành hôm nay',
        badge: 'Làm mới mỗi ngày'
      },
      {
        key: 'week',
        cls: 'period-week',
        title: 'Tuần này',
        sub: 'Tăng tốc BXH & bài cô giao',
        art: MISSION_SVG.tabWeek,
        barCls: 'bar-week',
        heading: '🚀 Mục tiêu bứt phá tuần này',
        badge: 'Cập nhật BXH Tuần'
      },
      {
        key: 'month',
        cls: 'period-month',
        title: 'Tháng này',
        sub: 'Chinh phục mốc điểm & huy hiệu',
        art: MISSION_SVG.tabMonth,
        barCls: 'bar-month',
        heading: '🏆 Cột mốc chinh phục tháng này',
        badge: 'Vinh danh Xuất sắc'
      }
    ];

    const activeDef = periodDefs.find((d) => d.key === activeKey);
    const activeList = groups[activeKey];

    board.innerHTML = `
      <div class="mission-header">
        <div class="mission-header-left">
          <div class="mission-hero-art" aria-hidden="true">${MISSION_SVG.heroScene}</div>
          <div>
            <span class="mission-eyebrow">🎯 Bảng nhiệm vụ học tập của em</span>
            <h2>Chào ${esc(cur.name)} · Lớp ${esc(cur.className)}</h2>
            <p>Hoàn thành đều các mốc <strong>Hôm nay · Tuần này · Tháng này</strong> để tích điểm thưởng và lên Top 10!</p>
            <button class="mission-switch-acc-btn" id="missionOpenLoginBtn" type="button">🔑 Đăng nhập / Đổi tài khoản HS</button>
          </div>
        </div>
        <div class="mission-overall-pill">
          <div class="mission-ring-wrap" aria-hidden="true">
            <svg viewBox="0 0 44 44">
              <circle cx="22" cy="22" r="18" fill="none" stroke="#e2efe8" stroke-width="4.5"/>
              <circle cx="22" cy="22" r="18" fill="none" stroke="#1f8a58" stroke-width="4.5" stroke-linecap="round"
                stroke-dasharray="${ringCircum.toFixed(1)}" stroke-dashoffset="${ringOffset.toFixed(1)}"/>
            </svg>
            <span class="mission-ring-text">${totalPct}%</span>
          </div>
          <div class="mission-overall-copy">
            <strong>${totalDone}/${allMissions.length} nhiệm vụ</strong>
            <span>${totalDone >= allMissions.length ? 'Xuất sắc tuyệt đối!' : 'Cố lên, em làm rất tốt!'}</span>
          </div>
        </div>
      </div>

      <div class="mission-period-tabs" role="tablist" aria-label="Chọn thời gian nhiệm vụ">
        ${periodDefs
          .map((p) => {
            const list = groups[p.key];
            const dCnt = countDone(list);
            const pct = Math.round((dCnt / list.length) * 100);
            return `
              <button class="mission-period-tab ${p.cls} ${p.key === activeKey ? 'active' : ''}" data-mission-tab="${p.key}" role="tab" aria-selected="${p.key === activeKey}" type="button">
                <span class="mission-tab-art" aria-hidden="true">${p.art}</span>
                <span class="mission-tab-meta">
                  <span class="mission-tab-title-row">
                    <span class="mission-tab-title">${p.title}</span>
                    <span class="mission-tab-count">${dCnt}/${list.length}</span>
                  </span>
                  <small>${p.sub}</small>
                  <span class="mission-mini-bar"><span style="width:${pct}%;"></span></span>
                </span>
              </button>`;
          })
          .join('')}
      </div>

      <div class="mission-list-wrap">
        <div class="mission-list-subhead">
          <strong>${activeDef.heading}</strong>
          <span class="mission-period-badge ${activeDef.cls}">${activeDef.badge} · ${countDone(activeList)}/${activeList.length} hoàn thành</span>
        </div>

        <div class="mission-list-grid">
          ${activeList
            .map((m) => {
              const pct = Math.min(100, Math.round((m.curVal / Math.max(1, m.targetVal)) * 100));
              const ctaBtn = m.done
                ? `<span class="mission-done-pill">
                     <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
                     Đã hoàn thành
                   </span>`
                : `<button class="btn btn-primary btn-sm" data-mission-act="${esc(m.actionType)}" data-mission-route="${esc(m.route || '')}" data-mission-grade="${esc(m.grade || '')}" type="button">${esc(m.actionLabel)}</button>`;
              return `
                <article class="mission-card ${m.done ? 'is-done' : ''}">
                  <div class="mission-card-top">
                    <div class="mission-ico-wrap ${m.tone}" aria-hidden="true">${m.icon}</div>
                    <div class="mission-card-info">
                      <h3 class="mission-card-title">${esc(m.title)}</h3>
                      <p class="mission-card-desc">${esc(m.desc)}</p>
                      <div class="mission-progress-row">
                        <div class="mission-progress-track">
                          <div class="mission-progress-fill ${activeDef.barCls}" style="width:${pct}%;"></div>
                        </div>
                        <span class="mission-progress-label">${esc(m.progressLabel)}</span>
                      </div>
                    </div>
                  </div>
                  <div class="mission-card-foot">
                    <span class="mission-reward-tag">🎁 ${esc(m.reward)}</span>
                    ${ctaBtn}
                  </div>
                </article>`;
            })
            .join('')}
        </div>
      </div>
    `;

    $('#missionOpenLoginBtn', board)?.addEventListener('click', () => {
      $('#notifPanel').classList.add('hidden');
      $('#accountPanel').classList.remove('hidden');
      $('#loginStudentId')?.focus();
    });

    $$('[data-mission-tab]', board).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.missionTab = btn.dataset.missionTab;
        renderHomeMissionBoard($('#homeMissionBoard'));
        renderHomeMissionBoard($('#thiDuaMissionBoard'));
      });
    });

    $$('[data-mission-act]', board).forEach((btn) => {
      btn.addEventListener('click', () => {
        const actType = btn.dataset.missionAct;
        if (actType === 'checkin') {
          handleCheckIn();
        } else if (actType === 'goto-grade-theory') {
          ui.theoryGrade = btn.dataset.missionGrade || cur.grade || '12';
          ui.theoryViewMode = 'all';
          navigate('ly-thuyet');
        } else if (actType === 'goto' && btn.dataset.missionRoute) {
          navigate(btn.dataset.missionRoute);
        }
      });
    });
  }

  function renderHome() {
    Store.reloadFromStorage();
    renderExamCountdown();
    renderStudentAssignedExamsStrip('#homeAssignedExamsCard');
    renderHomeMissionBoard();
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    const today = Store.getToday();
    const streak = Store.calcStreak(cur.attendanceDates);
    const checkedToday = cur.attendanceDates.includes(today);
    const pending = Store.getPendingAssignmentsFor(cur);

    $('#heroStatLessons').textContent = getAllTheoryLessons().length + ' bài';
    $('#heroStatQuestions').textContent = (getAllMcqQuestions().length + getAllTfQuestions().length * 4 + getAllSaQuestions().length) + '+';

    const topWeek = [...st.students].sort((a, b) => b.weeklyPoints - a.weeklyPoints)[0];
    const topBadges = (topWeek.badges || [])
      .slice(0, 3)
      .map((id) => Store.BADGE_CATALOG.find((b) => b.id === id))
      .filter(Boolean);

    $('#honorBannerBody').innerHTML = `
      <div class="honor-student-row">
        <div class="honor-avatar">${esc(initials(topWeek.name))}</div>
        <div>
          <strong style="font-size:1.08rem;display:block;color:#113625;">${esc(topWeek.name)}</strong>
          <span style="font-size:0.83rem;color:#466958;">Lớp ${esc(topWeek.className)} · Quán quân BXH Tuần</span>
        </div>
      </div>
      <div class="honor-stats">
        <div class="honor-stat-box"><strong>${topWeek.weeklyPoints}</strong><span>Điểm tuần</span></div>
        <div class="honor-stat-box"><strong>${Store.calcStreak(topWeek.attendanceDates)} ngày</strong><span>Chuỗi streak</span></div>
        <div class="honor-stat-box"><strong>${topWeek.avgScore}</strong><span>Điểm TB</span></div>
      </div>
      <div class="badges-grid" style="margin-bottom:12px;">
        ${topBadges.map((b) => `<span class="dynamic-badge ${b.style}" style="padding:5px 9px;font-size:0.75rem;">${b.icon} ${esc(b.name)}</span>`).join('')}
      </div>
      <button class="btn btn-primary btn-sm" style="width:100%;" data-nav-action="td-leaderboard" type="button">
        <svg class="btn-ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 9H4.5a2.5 2.5 0 0 1 0-5H6"/><path d="M18 9h1.5a2.5 2.5 0 0 0 0-5H18"/><path d="M4 22h16"/><path d="M18 2H6v7a6 6 0 0 0 12 0V2Z"/></svg>
        Xem Bảng xếp hạng Top 10
      </button>
    `;

    const xpSummary = window.GeoV2Core ? window.GeoV2Core.getStudentXpSummary(st, cur.id) : { todayNormal: 0, cap: 100, totalXp: cur.weeklyPoints || 0 };
    $('#homeQuickStatus').innerHTML = `
      <div class="status-tile">
        <div style="display:flex;align-items:center;gap:10px;">
          <span class="status-icon-pill"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2c.5 4-2.5 6-2.5 9.5a4.5 4.5 0 0 0 9 0c0-2.5-1.5-4.5-2.5-6-1 2-2.5 2-2.5 0 0-1.5-.5-2.5-1.5-3.5Z"/><path d="M8.5 14.5A3.5 3.5 0 0 0 12 18"/></svg></span>
          <div>
            <small>Điểm danh học tập thực chất</small>
            <strong>${checkedToday ? 'Đã đạt hôm nay (+5 XP)' : 'Cần xong ≥ 1 nhiệm vụ'}</strong>
          </div>
        </div>
        ${checkedToday ? `<span class="pill-soft grade-pill-10">✓ Đã điểm danh</span>` : `<button class="btn btn-primary btn-sm" data-nav-action="td-attendance" type="button">Xem quy tắc</button>`}
      </div>
      <div class="status-tile">
        <div style="display:flex;align-items:center;gap:10px;">
          <span class="status-icon-pill" style="background:#fdf3e1;color:#b97a2e;"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2c.5 4-2.5 6-2.5 9.5a4.5 4.5 0 0 0 9 0c0-2.5-1.5-4.5-2.5-6-1 2-2.5 2-2.5 0 0-1.5-.5-2.5-1.5-3.5Z"/><path d="M8.5 14.5A3.5 3.5 0 0 0 12 18"/></svg></span>
          <div>
            <small>Chuỗi học thực chất</small>
            <strong>${streak} ngày</strong>
          </div>
        </div>
        <span class="pill-soft">7 ngày +50 XP</span>
      </div>
      <div class="status-tile">
        <div style="display:flex;align-items:center;gap:10px;">
          <span class="status-icon-pill" style="background:#eef4fa;color:#255b8a;"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polygon points="12 2 15.1 8.3 22 9.3 17 14.1 18.2 21 12 17.7 5.8 21 7 14.1 2 9.3 8.9 8.3 12 2"/></svg></span>
          <div>
            <small>Điểm XP thi đua (tách điểm thi)</small>
            <strong>${xpSummary.totalXp} XP</strong>
          </div>
        </div>
        <span class="pill-soft">${xpSummary.todayNormal}/${xpSummary.cap} XP/ngày</span>
      </div>
      <div class="status-tile">
        <div style="display:flex;align-items:center;gap:10px;">
          <span class="status-icon-pill" style="background:${pending.length ? '#fdeeee' : '#ebf7ef'};color:${pending.length ? 'var(--danger)' : 'var(--success)'};"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 15 14"/></svg></span>
          <div>
            <small>Bài chưa hoàn thành</small>
            <strong style="color:${pending.length ? 'var(--danger)' : 'var(--success)'};">${pending.length} bài</strong>
          </div>
        </div>
        <button class="btn btn-outline btn-sm" data-nav-action="hs-progress" type="button">Xem</button>
      </div>
    `;

    const quickCheckin = $('#homeCheckinBtn');
    if (quickCheckin) quickCheckin.addEventListener('click', handleCheckIn);

    const pendEl = $('#homePendingList');
    if (pendEl) {
      const myHomeAssigns = (st.assignments || []).filter((as) => Store.assignmentAppliesToStudent(as, cur));
      if (!myHomeAssigns.length) {
        pendEl.innerHTML = '<p class="muted small">🎉 Em đã hoàn thành toàn bộ bài tập.</p>';
      } else {
        pendEl.innerHTML = myHomeAssigns
          .slice(0, 5)
          .map((as) => {
            const win = getAssignmentWindowStatus(as);
            const sub = as.submissionsByStudent && as.submissionsByStudent[cur.id];
            const usedAtt = Number((as.attemptsByStudent && as.attemptsByStudent[cur.id]) || (sub ? 1 : 0));
            const maxAtt = Number(as.maxAttempts || 0);
            const outOfAttempts = maxAtt > 0 && usedAtt >= maxAtt;
            return `
              <div class="pending-item ${win.state === 'ended' && !sub ? 'overdue' : ''}">
                <div>
                  <strong>${esc(as.title)}</strong>
                  <div class="muted small">
                    ${as.useMatrix ? '📐 Đề theo Ma trận' : typeLabel(as.type)}
                    · ⏱️ ${Number(as.durationMinutes || 35)}p
                    · ${win.label}
                    ${maxAtt > 0 ? ` · Lượt: <strong>${usedAtt}/${maxAtt}</strong>` : ''}
                    ${as.enableAntiCheat ? ' · 🛡️ Giám sát' : ''}
                  </div>
                </div>
                <div class="btn-row">
                  ${
                    sub
                      ? as.allowViewScore !== false || as.revealAnswers || Store.getState().role === 'teacher'
                        ? `<button class="btn btn-outline btn-sm" data-review-assign="${esc(as.id)}" type="button">${as.revealAnswers ? '👁️ Xem đáp án' : '🔒 Đã nộp (' + sub.score + 'đ)'}</button>`
                        : '<span class="pill-soft grade-pill-10">✅ Đã nộp · Điểm về Sổ điểm GV</span>'
                      : ''
                  }
                  ${
                    !outOfAttempts && win.state === 'open'
                      ? `<button class="btn btn-primary btn-sm" ${as.useMatrix || as.type === 'de-thi' ? `data-start-assign="${esc(as.id)}"` : `data-goto="${esc(as.type)}"`} type="button">${sub ? 'Làm lại' : 'Làm ngay'}</button>`
                      : !sub
                        ? `<span class="pill-soft">${win.state === 'upcoming' ? '⏳ Chưa mở' : '⛔ Hết hạn'}</span>`
                        : ''
                  }
                </div>
              </div>`;
          })
          .join('');
        $$('[data-start-assign]', pendEl).forEach((b) => {
          b.addEventListener('click', () => {
            const as = (Store.getState().assignments || []).find((x) => x.id === b.dataset.startAssign);
            if (as) startAssignedMatrixExam(as);
          });
        });
        $$('[data-review-assign]', pendEl).forEach((b) => {
          b.addEventListener('click', () => {
            const as = (Store.getState().assignments || []).find((x) => x.id === b.dataset.reviewAssign);
            if (as) openAssignedExamReview(as);
          });
        });
      }
    }

    const top5 = [...st.students].sort((a, b) => b.weeklyPoints - a.weeklyPoints).slice(0, 5);
    $('#homeMiniLeaderboard').innerHTML = buildRichLeaderboardHtml(top5, cur, {
      mode: 'week',
      showAccountId: false
    });
  }

  function buildRichLeaderboardHtml(list, cur, opts = {}) {
    if (!list || !list.length) {
      return '<p class="muted small">Chưa có dữ liệu xếp hạng.</p>';
    }
    const mode = opts.mode || 'week';
    const showAccountId = Boolean(opts.showAccountId);

    const getVal = (s) => {
      if (mode === 'lesson') return Number(s.bestLessonScore) || 0;
      if (mode === 'month') return Number(s.monthlyPoints) || 0;
      return Number(s.weeklyPoints) || 0;
    };
    const formatMetric = (s) => {
      if (mode === 'lesson') return `${s.bestLessonScore}đ`;
      if (mode === 'month') return `${s.monthlyPoints} đ`;
      return `${s.weeklyPoints} đ`;
    };
    const formatSubMetric = (s) => {
      if (mode === 'lesson') return formatTime(s.bestLessonTimeSec);
      return `🔥 ${Store.calcStreak(s.attendanceDates)} ngày`;
    };

    const maxVal = Math.max(1, ...list.map(getVal));
    const top3 = list.slice(0, 3);
    const rest = list.slice(3);

    // Sắp xếp thứ tự bục Olympic: Hạng 2 (trái) · Hạng 1 (giữa cao nhất) · Hạng 3 (phải)
    const podiumOrder = [];
    if (top3[1]) podiumOrder.push({ student: top3[1], rank: 2 });
    if (top3[0]) podiumOrder.push({ student: top3[0], rank: 1 });
    if (top3[2]) podiumOrder.push({ student: top3[2], rank: 3 });

    const crownSvg = `
      <svg class="lb-crown" viewBox="0 0 32 26" fill="none" aria-hidden="true">
        <path d="M3 20L6 7l6.5 6L16 4l3.5 9L26 7l3 13H3Z" fill="#FACC15" stroke="#B45309" stroke-width="2" stroke-linejoin="round"/>
        <rect x="4" y="21" width="24" height="3" rx="1.5" fill="#D97706"/>
      </svg>`;

    const podiumHtml =
      podiumOrder.length >= 2
        ? `<div class="lb-podium">
            ${podiumOrder
              .map(({ student: s, rank }) => {
                const isMe = cur && s.id === cur.id;
                const rankLabel = rank === 1 ? '🥇 Hạng 1' : rank === 2 ? '🥈 Hạng 2' : '🥉 Hạng 3';
                return `
                  <div class="lb-pod-col pod-${rank} ${isMe ? 'is-me' : ''}">
                    ${rank === 1 ? crownSvg : ''}
                    <span class="lb-pod-rank-tag">${rankLabel}</span>
                    <div class="lb-pod-avatar">${esc(initials(s.name))}</div>
                    <div class="lb-pod-name">${esc(s.name)}</div>
                    <div class="lb-pod-meta">
                      <span class="pill-soft ${gradePillClass(s.className)}" style="padding:1px 6px;font-size:0.68rem;">${esc(s.className)}</span>
                      <span>${esc(formatSubMetric(s))}</span>
                    </div>
                    <span class="lb-pod-score">${esc(formatMetric(s))}</span>
                  </div>`;
              })
              .join('')}
          </div>`
        : '';

    const restRows = (podiumOrder.length >= 2 ? rest : list)
      .map((s, idx) => {
        const rank = podiumOrder.length >= 2 ? idx + 4 : idx + 1;
        const isMe = cur && s.id === cur.id;
        const pct = Math.max(4, Math.min(100, Math.round((getVal(s) / maxVal) * 100)));
        const badgeIcons = (s.badges || [])
          .slice(0, 2)
          .map((id) => {
            const b = Store.BADGE_CATALOG.find((x) => x.id === id);
            return b ? `<span title="${esc(b.name)}">${b.icon}</span>` : '';
          })
          .join('');
        return `
          <div class="lb-row-pro ${isMe ? 'is-me' : ''}">
            <div class="lb-num-pill">${rank}</div>
            <div class="lb-mini-avatar">${esc(initials(s.name))}</div>
            <div class="lb-row-main">
              <div class="lb-row-name-line">
                <strong>${esc(s.name)}</strong>
                ${isMe ? '<span class="lb-me-tag">Em</span>' : ''}
                ${badgeIcons}
              </div>
              <div class="lb-row-sub">
                <span class="pill-soft ${gradePillClass(s.className)}" style="padding:1px 6px;font-size:0.68rem;">${esc(s.className)}</span>
                ${showAccountId ? `<code>${esc(s.accountId)}</code>` : ''}
                <span>${esc(formatSubMetric(s))}</span>
              </div>
              <span class="lb-score-bar"><span style="width:${getVal(s) > 0 ? pct : 0}%;"></span></span>
            </div>
            <span class="lb-score-pill">${esc(formatMetric(s))}</span>
          </div>`;
      })
      .join('');

    return `${podiumHtml}${restRows ? `<div class="lb-list-pro">${restRows}</div>` : ''}`;
  }

  // ==================== 2. LÝ THUYẾT (PHÂN CẤP Ý CHÍNH – Ý PHỤ RÕ RÀNG & ICON MINH HỌA SINH ĐỘNG) ====================
  function pickGeoIdeaIcon(text) {
    const t = stripAccents(text);
    if (/\b(thuan loi|the manh|tich cuc|thanh tuu|tiem nang|uu the|vai tro|y nghia)\b/.test(t)) {
      return {
        tone: 'ic-pro',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>'
      };
    }
    if (/\b(kho khan|han che|thach thuc|tieu cuc|nguy co|thien tai|o nhiem|suc ep|bat cap|lu lut|han han|xam nhap man|bao lu|ap thap)\b/.test(t)) {
      return {
        tone: 'ic-con',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>'
      };
    }
    if (/\b(giai phap|xu huong|chuyen dich|dinh huong|tang truong|phat trien|hien dai|chuyen doi|nang cao)\b/.test(t)) {
      return {
        tone: 'ic-trend',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/></svg>'
      };
    }
    if (/\b(dan so|dan cu|lao dong|viec lam|dan toc|do thi|thanh thi|nong thon|mat do|dan tri|xa hoi)\b/.test(t)) {
      return {
        tone: 'ic-trend',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>'
      };
    }
    if (/\b(cong nghiep|nang luong|thuy dien|nhiet dien|dien gio|dien mat troi|dau khi|khai khoang|than|che bien|fdi|kinh te|gdp|co cau|xuat khau|nhap khau|thuong mai)\b/.test(t)) {
      return {
        tone: 'ic-warm',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 20a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V8l-7 5V8l-7 5V4a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2Z"/></svg>'
      };
    }
    if (/\b(nong nghiep|lam nghiep|lua|cay trong|cay cong nghiep|cay an qua|rung|chan nuoi|trong trot|sinh vat|dat phu sa|dat feralit)\b/.test(t)) {
      return {
        tone: 'ic-pro',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M11 20A7 7 0 0 1 9.8 6.1C15.5 5 17 4.48 19 2c1 2 2 4.18 2 8 0 5.5-4.78 10-10 10Z"/><path d="M2 21c0-3 1.85-5.36 5.08-6C9.5 14.52 12 13 13 12"/></svg>'
      };
    }
    if (/\b(giao thong|van tai|du lich|dich vu|buu chinh|vien thong|cang bien|san bay|duong bo|duong sat|hang hai|hang khong)\b/.test(t)) {
      return {
        tone: 'ic-trend',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9.5"/><line x1="2.5" y1="12" x2="21.5" y2="12"/><path d="M12 2.5a14 14 0 0 1 0 19 14 14 0 0 1 0-19Z"/></svg>'
      };
    }
    if (/\b(khi hau|nhiet doi|gio mua|nhiet do|luong mua|do am|vung troi|khi quyen|mua kho|mua mua)\b/.test(t)) {
      return {
        tone: 'ic-warm',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="4"/><path d="M12 2v2"/><path d="M12 20v2"/><path d="m4.93 4.93 1.41 1.41"/><path d="m17.66 17.66 1.41 1.41"/><path d="M2 12h2"/><path d="M20 12h2"/><path d="m6.34 17.66-1.41 1.41"/><path d="m19.07 4.93-1.41 1.41"/></svg>'
      };
    }
    if (/\b(vung bien|bien dong|hai li|them luc dia|noi thuy|lanh hai|thuy san|danh bat|nuoi trong|song ngoi|he thong song|ho chua|thuy loi)\b/.test(t)) {
      return {
        tone: 'ic-trend',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 6c.6.5 1.2 1 2.5 1C7 7 7 5 9.5 5c2.6 0 2.4 2 5 2 2.5 0 2.5-2 5-2 1.3 0 1.9.5 2.5 1"/><path d="M2 12c.6.5 1.2 1 2.5 1 2.5 0 2.5-2 5-2 2.6 0 2.4 2 5 2 2.5 0 2.5-2 5-2 1.3 0 1.9.5 2.5 1"/><path d="M2 18c.6.5 1.2 1 2.5 1 2.5 0 2.5-2 5-2 2.6 0 2.4 2 5 2 2.5 0 2.5-2 5-2 1.3 0 1.9.5 2.5 1"/></svg>'
      };
    }
    if (/\b(dia hinh|doi nui|cao nguyen|dong bang|dinh nui|day nui|son nguyen)\b/.test(t)) {
      return {
        tone: 'ic-pro',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m8 3 4 8 5-5 5 15H2L8 3z"/></svg>'
      };
    }
    if (/\b(vi tri|toa do|cuc bac|cuc nam|cuc tay|cuc dong|phan bo|pham vi|lanh tho|vung dat|giap|bien gioi|ban dao|tinh|thanh pho|vung kinh te|tu nhien)\b/.test(t)) {
      return {
        tone: 'ic-warm',
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z"/><circle cx="12" cy="10" r="3"/></svg>'
      };
    }
    return {
      tone: '',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/></svg>'
    };
  }

  function formatBoldLeadIn(rawText) {
    const clean = String(rawText || '').replace(/^[+•*◦▪=>→\-–]\s*/, '').trim();
    // Tự động bôi đậm vế tiêu đề trước dấu hai chấm ':' (VD: "Quy mô dân số đông: hơn 101,3 triệu...")
    const colonIdx = clean.indexOf(':');
    if (colonIdx > 1 && colonIdx <= 64) {
      const head = clean.slice(0, colonIdx + 1);
      const rest = clean.slice(colonIdx + 1);
      return `<strong class="lead-key">${esc(head)}</strong>${esc(rest)}`;
    }
    // Bôi đậm nhãn đánh số đầu dòng (VD: "a) ...", "1) ...")
    const prefixMatch = clean.match(/^([a-zA-Z0-9]{1,3}[\.\)])\s+(.+)$/);
    if (prefixMatch) {
      return `<strong class="lead-key">${esc(prefixMatch[1])}</strong> ${esc(prefixMatch[2])}`;
    }
    return esc(clean);
  }

  // Chuẩn hóa phân cấp cho cả các bài đã upload trước đó (tự động nâng cấp mục 1., 2., 3. lên Bậc 1 nếu đang nằm dưới 1 khung chung)
  function normalizeLessonSections(rawSections) {
    let sections = (rawSections || []).map((s) => ({
      heading: s.heading,
      subgroups: (s.subgroups || []).map((g) => ({ title: g.title, items: [...(g.items || [])] })),
      bullets: [...(s.bullets || [])]
    }));

    if (
      sections.length === 1 &&
      stripAccents(sections[0].heading).includes('kien thuc trong tam') &&
      sections[0].subgroups.length >= 2 &&
      !sections[0].bullets.length
    ) {
      sections = sections[0].subgroups.map((sg) => ({
        heading: sg.title,
        subgroups: [],
        bullets: sg.items
      }));
    }

    // Tự động tách a), b), c) hoặc dòng ngắn kết thúc bằng ':' bên trong bullets thành Bậc 2 (subgroups) rõ ràng
    return sections.map((sec) => {
      if (sec.subgroups.length > 0 || !sec.bullets.length) return sec;
      const hasSubMarkers = sec.bullets.some(
        (b) => /^[a-zA-Z]\)\s+|^[a-z]\.\s+/.test(b.trim()) || /^[^:]{3,60}:$/.test(b.trim())
      );
      if (!hasSubMarkers) return sec;

      const newSubs = [];
      const topBullets = [];
      let curSub = null;
      sec.bullets.forEach((b) => {
        const t = b.trim();
        const isLvl2 = /^[a-zA-Z]\)\s+|^[a-z]\.\s+/.test(t) || /^[^:]{3,60}:$/.test(t);
        if (isLvl2) {
          curSub = { title: t, items: [] };
          newSubs.push(curSub);
        } else if (curSub) {
          curSub.items.push(b);
        } else {
          topBullets.push(b);
        }
      });
      return { heading: sec.heading, subgroups: newSubs, bullets: topBullets };
    });
  }

  function buildTheoryBodyHtml(lesson, hlSet, interactiveHl) {
    let bulletCounter = 0;
    const rawNorm = normalizeLessonSections(lesson.sections);
    const nonEmpty = rawNorm.filter((sec) => (sec.subgroups && sec.subgroups.length > 0) || (sec.bullets && sec.bullets.length > 0));
    const normSections = nonEmpty.length ? nonEmpty : rawNorm;

    const renderBulletItem = (b) => {
      const idx = bulletCounter++;
      const isHl = hlSet.has(idx);
      const trimmed = String(b || '').trim();
      const isSub = /^[+•*◦▪=>→]/.test(trimmed);
      const isMiniHead = !isSub && (/^[^:]{3,64}:$/.test(trimmed) || /^[a-zA-Z]\)\s+/.test(trimmed));
      const ico = isSub
        ? { tone: 'ic-sub', svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"/></svg>' }
        : pickGeoIdeaIcon(trimmed);

      return `
        <div class="theory-bullet ${isSub ? 'is-sub-bullet' : ''} ${isMiniHead ? 'is-mini-heading' : ''} ${interactiveHl ? 'clickable-hl' : ''} ${isHl ? 'is-highlighted' : ''}" data-bidx="${idx}">
          <span class="bullet-ico ${ico.tone}" aria-hidden="true">${ico.svg}</span>
          <span class="bullet-text">${formatBoldLeadIn(trimmed)}</span>
        </div>`;
    };

    const sectionsHtml = normSections
      .map((sec, sIdx) => {
        const secIcon = pickGeoIdeaIcon(sec.heading);
        const subHtml = (sec.subgroups || [])
          .map((sg) => {
            const sgIcon = pickGeoIdeaIcon(sg.title);
            const subBullets = (sg.items || []).map(renderBulletItem).join('');
            return `
              <div class="theory-lvl2-card">
                <div class="theory-lvl2-title">
                  <span class="idea-icon-badge ${sgIcon.tone}" aria-hidden="true">${sgIcon.svg}</span>
                  <span>${esc(sg.title)}</span>
                </div>
                <div class="theory-tree-list">
                  ${subBullets || '<div class="muted small">Ý trọng tâm cần ghi nhớ</div>'}
                </div>
              </div>`;
          })
          .join('');

        const directBullets = (sec.bullets || []).length
          ? `<div class="theory-tree-list">${sec.bullets.map(renderBulletItem).join('')}</div>`
          : '';
        const secMediaHtml =
          (Array.isArray(sec.tables) && sec.tables.length ? sec.tables.map((tb) => renderGeoTableHtml(tb)).join('') : '') +
          (Array.isArray(sec.images) && sec.images.length ? sec.images.map((im) => renderGeoImageHtml(im)).join('') : '');

        return `
          <div class="theory-lvl1-card" id="tsec-${sIdx}">
            <div class="theory-lvl1-head" data-toggle-sec="tsec-${sIdx}" role="button" tabindex="0" title="Chạm để thu gọn / mở rộng mục này">
              <div class="theory-lvl1-title-wrap">
                <span class="theory-lvl1-num">${String(sIdx + 1).padStart(2, '0')}</span>
                <span class="theory-lvl1-icon" aria-hidden="true">${secIcon.svg}</span>
                <span>${esc(sec.heading)}</span>
              </div>
              <span class="theory-lvl1-right">
                <span class="pill-soft" style="background:rgba(255,255,255,0.22);color:#fff;">Phần ${sIdx + 1}</span>
                <span class="theory-sec-chevron" aria-hidden="true">▾</span>
              </span>
            </div>
            <div class="theory-lvl1-body">
              ${subHtml}
              ${directBullets}
              ${secMediaHtml ? `<div class="geo-q-media">${secMediaHtml}</div>` : ''}
            </div>
          </div>`;
      })
      .join('');

    const tocItems = normSections.map((sec, sIdx) => ({
      id: `tsec-${sIdx}`,
      num: String(sIdx + 1).padStart(2, '0'),
      label: sec.heading.length > 34 ? sec.heading.slice(0, 32) + '…' : sec.heading
    }));

    // Xây dựng các chặng Trọng tâm khoa học trực tiếp từ normSections (tự bỏ mục rỗng trùng tiêu đề bài)
    const isBareLabel = (txt) => {
      const t = String(txt || '').trim();
      return t.length < 28 && (/^[a-zA-Z][\.\)]\s+/.test(t) || /:$/.test(t));
    };
    const trimTakeaway = (txt, maxLen = 175) => {
      const clean = String(txt || '').replace(/^[-+•*◦▪=>→\s]+/, '').trim();
      return clean.length > maxLen ? clean.slice(0, maxLen - 1).trimEnd() + '…' : clean;
    };
    const focusStages = normSections.map((sec, sIdx) => {
      const subTopics = (sec.subgroups || []).map((g) => String(g.title || '').trim()).filter(Boolean);
      const keyPoints = [];

      if (sec.subgroups && sec.subgroups.length > 0) {
        sec.subgroups.forEach((sg) => {
          if (keyPoints.length >= 4) return;
          const items = (sg.items || []).map((x) => String(x || '').trim()).filter(Boolean);
          const substantive = items.find((x) => !isBareLabel(x)) || items[0] || '';
          const sgTitle = String(sg.title || '').replace(/:$/, '').trim();
          if (substantive && sgTitle) {
            keyPoints.push(`${sgTitle}: ${trimTakeaway(substantive, 150)}`);
          } else if (sgTitle) {
            keyPoints.push(sgTitle);
          }
        });
      }

      if (keyPoints.length < 4 && sec.bullets && sec.bullets.length > 0) {
        for (let i = 0; i < sec.bullets.length && keyPoints.length < 4; i++) {
          const cur = String(sec.bullets[i] || '').trim();
          if (!cur) continue;
          if (isBareLabel(cur) && i + 1 < sec.bullets.length && !isBareLabel(sec.bullets[i + 1])) {
            const nxt = String(sec.bullets[i + 1] || '').trim();
            keyPoints.push(`${cur.replace(/:$/, '')}: ${trimTakeaway(nxt, 150)}`);
            i++;
          } else if (!isBareLabel(cur)) {
            keyPoints.push(trimTakeaway(cur, 170));
          }
        }
      }

      const totalPoints =
        (sec.subgroups || []).reduce((acc, g) => acc + Math.max(1, (g.items || []).length), 0) +
        (sec.bullets || []).length;

      return {
        secId: `tsec-${sIdx}`,
        num: String(sIdx + 1).padStart(2, '0'),
        title: sec.heading,
        subTopics,
        keyPoints: keyPoints.length ? keyPoints : ['Nắm vững khái niệm, đặc điểm và liên hệ Atlat Địa lí Việt Nam.'],
        totalPoints: Math.max(1, totalPoints)
      };
    });

    const mmHtml = buildGeoMindmapSvgHtml(lesson, normSections);

    return { sectionsHtml, mmHtml, tocItems, focusStages };
  }

  // ==================== SƠ ĐỒ TƯ DUY SVG CÔ ĐỌNG TỪ KHÓA (ĐỒNG BỘ HS & GV) ====================
  const MM_PALETTES = [
    { main: '#0f766e', stroke: '#14b8a6', light: '#f0fdfa', border: '#5eead4', text: '#115e59', badge: '#0d9488' },
    { main: '#1d4ed8', stroke: '#3b82f6', light: '#eff6ff', border: '#93c5fd', text: '#1e40af', badge: '#2563eb' },
    { main: '#c2410c', stroke: '#f97316', light: '#fff7ed', border: '#fdba74', text: '#9a3412', badge: '#ea580c' },
    { main: '#6d28d9', stroke: '#8b5cf6', light: '#f5f3ff', border: '#c4b5fd', text: '#5b21b6', badge: '#7c3aed' },
    { main: '#be123c', stroke: '#f43f5e', light: '#fff1f2', border: '#fda4af', text: '#9f1239', badge: '#e11d48' },
    { main: '#0369a1', stroke: '#0ea5e9', light: '#f0f9ff', border: '#7dd3fc', text: '#075985', badge: '#0284c7' }
  ];

  function toReadableSentenceCase(str) {
    const s = String(str || '').trim();
    if (!s) return '';
    // Chỉ hạ chữ hoa khi toàn bộ chuỗi đang viết IN HOA (kiểu tiêu đề Word)
    const letters = s.replace(/[^a-zA-ZÀ-ỹ]/g, '');
    const upperCount = (letters.match(/[A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ]/g) || []).length;
    if (letters.length >= 6 && upperCount / letters.length > 0.78) {
      let lower = s.toLowerCase();
      // Giữ nguyên các chữ viết tắt Địa lí thông dụng
      lower = lower
        .replace(/\b(vn|eu|asean|apec|wto|gdp|gni|hdi|fdi|tncs|kt\s*-\s*xh|kt–xh|cnc|đna|đbsh|đbscl|tdmnbb|btb|dhntb|đnb)\b/gi, (m) => m.toUpperCase())
        .replace(/\bviệt nam\b/gi, 'Việt Nam')
        .replace(/\bđông nam á\b/gi, 'Đông Nam Á')
        .replace(/\bnhật bản\b/gi, 'Nhật Bản')
        .replace(/\btrung quốc\b/gi, 'Trung Quốc')
        .replace(/\bhoa kỳ\b/gi, 'Hoa Kỳ')
        .replace(/\btrái đất\b/gi, 'Trái Đất')
        .replace(/\bmặt trời\b/gi, 'Mặt Trời')
        .replace(/\bthái bình dương\b/gi, 'Thái Bình Dương')
        .replace(/\bbiển đông\b/gi, 'Biển Đông');
      return lower.charAt(0).toUpperCase() + lower.slice(1);
    }
    return s.charAt(0).toUpperCase() + s.slice(1);
  }

  function trimAtWordBoundary(text, maxLen) {
    const s = String(text || '').trim().replace(/[,;:\-–—]+$/, '').trim();
    if (s.length <= maxLen) return s;
    let cut = s.slice(0, maxLen);
    const lastSpace = cut.lastIndexOf(' ');
    if (lastSpace > Math.floor(maxLen * 0.55)) {
      cut = cut.slice(0, lastSpace);
    }
    // Bỏ liên từ / giới từ lửng ở cuối cụm từ khóa
    cut = cut.replace(/\s+(?:của|và|với|cho|về|trong|các|những|theo|là|để|từ|trên|đến|tại|như|một|sự|việc|được|có|bị|do|hay|hoặc|nhưng|nên|mà|thuộc|gồm|gắn|nhằm)$/i, '');
    return cut.replace(/[,;:\-–—(]+$/, '').trim();
  }

  function condenseMindmapKeyword(raw, maxLen = 46) {
    let s = String(raw || '')
      .replace(/^[\-\+•*◦▪=>→–—\s]+/, '')
      .replace(/\s+/g, ' ')
      .trim();
    if (!s) return '';

    // Bỏ nhãn a., b., 1., 2. đầu câu nếu phía sau đủ dài
    const numPrefix = s.match(/^([a-zA-Z0-9]{1,3}[\.\)])\s+(.+)$/);
    if (numPrefix && numPrefix[2].length >= 8) {
      s = numPrefix[2].trim();
    }

    // Nếu câu dạng "Tiêu đề ngắn: nội dung" -> rút gọn vế sau thành ý khóa
    const colonIdx = s.indexOf(':');
    if (colonIdx > 1 && colonIdx <= 26) {
      const head = toReadableSentenceCase(s.slice(0, colonIdx).trim());
      const rest = s.slice(colonIdx + 1).trim();
      if (!rest) return trimAtWordBoundary(head, maxLen);
      const shortRest = condenseMindmapKeyword(rest, Math.max(18, maxLen - head.length - 2));
      if (!shortRest || shortRest.toLowerCase() === head.toLowerCase()) return trimAtWordBoundary(head, maxLen);
      const joined = `${head}: ${shortRest.charAt(0).toLowerCase() + shortRest.slice(1)}`;
      return joined.length <= maxLen + 4 ? joined : trimAtWordBoundary(joined, maxLen);
    }

    s = toReadableSentenceCase(s);

    // Rút gọn bằng cụm bản lề tiếng Việt (giữ đúng hạt nhân ý chính)
    if (s.length > maxLen) {
      const pivotPatterns = [
        /(?:nổi lên các hình thức|gồm các hình thức|bao gồm các|gồm có)\s+(.+)/i,
        /(?:góp phần|cho phép|nhằm mục đích|nhằm)\s+(.+)/i,
        /(?:chuyển dịch theo hướng|phát triển theo hướng)\s+(.+)/i
      ];
      for (const rx of pivotPatterns) {
        const m = s.match(rx);
        if (m && m[1] && m[1].trim().length >= 12) {
          s = m[1].trim();
          break;
        }
      }
    }

    // Lược bỏ các từ mào đầu dài dòng không mang từ khóa
    s = s
      .replace(/^(?:đối với việc|đối với|trong đó,?|hiện nay,?|đặc biệt là|nhìn chung,?|việt nam có|nước ta có|ở nước ta,?|việc phát triển|việc đẩy mạnh|việc|sự phát triển|tình hình chung:?)\s+/i, '')
      .replace(/\s+(?:một cách|hơn các nguồn|cho một đất nước đông dân|đối với sự phát triển của|đối với phát triển|đối với ngành|của nước ta|ở nước ta|của đất nước)\b/gi, '')
      .replace(/\s+kinh tế\s*[-–]\s*xã hội/gi, ' KT–XH')
      .replace(/\s+khoa học\s*[-–]\s*công nghệ/gi, ' KH–CN')
      .replace(/\s+công nghiệp hoá,?\s*hiện đại hoá/gi, ' CNH–HĐH')
      .replace(/\s+công nghiệp hóa,?\s*hiện đại hóa/gi, ' CNH–HĐH')
      .replace(/\s+và\s+/gi, ' & ')
      .replace(/\s+/g, ' ')
      .trim();

    // Tách mệnh đề gọn tại dấu chấm / chấm phẩy / ngoặc đơn nếu còn dài
    if (s.length > maxLen) {
      const firstClause = s.split(/[.;!?]\s+/)[0];
      if (firstClause && firstClause.length >= 14) s = firstClause;
    }
    if (s.length > maxLen) {
      const noParen = s.replace(/\s*\([^)]{8,}\)/g, '').trim();
      if (noParen.length >= 12) s = noParen;
    }
    if (s.length > maxLen) {
      const commaParts = s.split(/,\s+/);
      let acc = commaParts[0];
      for (let i = 1; i < commaParts.length; i++) {
        if ((acc + ', ' + commaParts[i]).length <= maxLen) {
          acc += ', ' + commaParts[i];
        } else {
          break;
        }
      }
      if (acc.length >= 14) s = acc;
    }

    s = trimAtWordBoundary(s, maxLen);
    return s ? s.charAt(0).toUpperCase() + s.slice(1) : '';
  }

  function condenseBranchHeading(rawHeading, fallbackIdx) {
    let h = String(rawHeading || '').trim();
    let badge = String(fallbackIdx + 1);
    const romanMatch = h.match(/^([IVX]{1,4}|[0-9]{1,2})[\.\:\)]\s*(.+)$/);
    if (romanMatch) {
      badge = romanMatch[1].toUpperCase();
      h = romanMatch[2].trim();
    }
    h = toReadableSentenceCase(h)
      .replace(/^Vấn đề phát triển ngành\s+/i, 'Ngành ')
      .replace(/^Vấn đề phát triển\s+/i, 'Phát triển ')
      .replace(/^Một số hình thức tổ chức lãnh thổ\s+/i, 'Hình thức tổ chức LT ')
      .replace(/^Vai trò của\s+/i, 'Vai trò ')
      .replace(/^Ý nghĩa của sự\s+/i, 'Ý nghĩa ')
      .replace(/^Ảnh hưởng của\s+/i, 'Ảnh hưởng ')
      .replace(/nông nghiệp,?\s*lâm nghiệp,?\s*(?:và|&)?\s*th[ủu][ỷy] sản/gi, 'Nông – Lâm – Thủy sản')
      .replace(/\s+công nghiệp hoá\s*[-–]\s*hiện đại hoá/gi, ' CNH–HĐH')
      .replace(/\s+công nghiệp hóa\s*[-–]\s*hiện đại hóa/gi, ' CNH–HĐH')
      .replace(/\s+và\s+/gi, ' & ')
      .replace(/:$/, '')
      .trim();
    h = trimAtWordBoundary(h, 34);
    return { badge, title: h ? h.charAt(0).toUpperCase() + h.slice(1) : `Phần ${badge}` };
  }

  function extractConciseLeavesFromItems(items, maxLeaves = 4) {
    const out = [];
    const seen = new Set();
    const list = (items || []).map((x) => String(x || '').trim()).filter(Boolean);

    // Ưu tiên trích các nhãn phân mục nhỏ (a., b., Thế mạnh:, Trồng trọt:, Chăn nuôi:,...)
    const subLabels = [];
    const bodyLines = [];
    for (let i = 0; i < list.length; i++) {
      const cur = list[i];
      const isShortLabel = cur.length <= 36 && (/^[a-zA-Z][\.\)]\s+/.test(cur) || /:$/.test(cur));
      if (isShortLabel) {
        const cleanLabel = cur.replace(/^[a-zA-Z][\.\)]\s+/, '').replace(/:$/, '').trim();
        const low = stripAccents(cleanLabel);
        if (low === 'tinh hinh chung' || low === 'khai niem' || low === 'dac diem') {
          if (i + 1 < list.length) bodyLines.push(list[i + 1]);
          continue;
        }
        // Ghép nhẹ nhãn ngắn với ý liền sau nếu có
        const nxt = list[i + 1] && list[i + 1].length > 12 && !/:$/.test(list[i + 1]) ? list[i + 1] : '';
        if (nxt && cleanLabel.length <= 16) {
          subLabels.push(`${cleanLabel}: ${nxt}`);
          i++;
        } else {
          subLabels.push(cleanLabel);
        }
      } else {
        bodyLines.push(cur);
      }
    }

    const candidates = subLabels.length >= 2 ? [...subLabels, ...bodyLines] : [...bodyLines, ...subLabels];
    for (const cand of candidates) {
      if (out.length >= maxLeaves) break;
      const kw = condenseMindmapKeyword(cand, 44);
      const normKey = stripAccents(kw);
      if (kw && kw.length >= 4 && !seen.has(normKey)) {
        seen.add(normKey);
        out.push(kw);
      }
    }
    return out;
  }

  function extractCleanMindmapModel(lesson, normSections) {
    const rawTitle = String(lesson.title || '').trim();
    const lessonMatch = rawTitle.match(/^(BÀI\s+\d+(?:\s*\+\s*\d+)?)\s*[\.\:\-–]?\s*(.+)$/i);
    const rootBadge = lessonMatch
      ? `ĐỊA LÍ ${lesson.grade} · ${lessonMatch[1].toUpperCase()}`
      : `ĐỊA LÍ ${lesson.grade}`;
    let rootTitle = toReadableSentenceCase(lessonMatch ? lessonMatch[2] : (lesson.mindmap && lesson.mindmap.root) || rawTitle)
      .replace(/^Vấn đề phát triển ngành\s+/i, 'Phát triển ')
      .replace(/nông nghiệp,?\s*lâm nghiệp,?\s*(?:và|&)?\s*th[ủu][ỷy] sản/gi, 'Nông – Lâm – Thủy sản')
      .replace(/\s+và\s+/gi, ' & ')
      .trim();
    rootTitle = trimAtWordBoundary(rootTitle, 44);

    // Kiểm tra xem bài có sẵn mindmap biên soạn thủ công chất lượng (bài mẫu Địa 10/11) không
    const existingBranches = (lesson.mindmap && Array.isArray(lesson.mindmap.branches)) ? lesson.mindmap.branches : [];
    const hasCuratedMindmap =
      existingBranches.length >= 2 &&
      !String(lesson.id || '').startsWith('custom-') &&
      !existingBranches.some((b) => /^bài\s+\d+/i.test(String(b.title || '').trim())) &&
      !existingBranches.some((b) => (b.leaves || []).some((lv) => /nội dung chi tiết/i.test(String(lv || ''))));

    if (hasCuratedMindmap) {
      const branches = existingBranches.slice(0, 6).map((br, idx) => {
        const { badge, title } = condenseBranchHeading(br.title, idx);
        const leaves = (br.leaves || [])
          .slice(0, 4)
          .map((lv) => condenseMindmapKeyword(lv, 44))
          .filter(Boolean);
        return {
          secId: `tsec-${Math.min(idx, Math.max(0, normSections.length - 1))}`,
          badge,
          title,
          leaves: leaves.length ? leaves : ['Kiến thức trọng tâm']
        };
      });
      return { rootBadge, rootTitle, branches };
    }

    // Xây dựng trực tiếp từ normSections (loại bỏ hoàn toàn mục rỗng hoặc trùng tiêu đề bài)
    const branches = [];
    const titleNorm = stripAccents(rawTitle);

    const isTitleDuplicate = (heading) => {
      const hn = stripAccents(heading);
      return /^bai\s+\d+/.test(hn) || (titleNorm && hn && (hn.includes(titleNorm.slice(0, 18)) || titleNorm.includes(hn.slice(0, 18))));
    };

    // Nếu bài chỉ có 1-2 mục lớn nhưng có nhiều mục con (VD: Bài 14, Bài 9) -> nâng cấp mục con thành nhánh cân đối 2 cánh
    const totalSubgroups = normSections.reduce((acc, s) => acc + (s.subgroups ? s.subgroups.length : 0), 0);
    const shouldPromoteSubgroups = normSections.length <= 2 && totalSubgroups >= 3 && totalSubgroups <= 5;

    normSections.forEach((sec, sIdx) => {
      const secId = `tsec-${sIdx}`;
      const hasSubs = sec.subgroups && sec.subgroups.length > 0;
      const dupTitle = isTitleDuplicate(sec.heading);

      if (shouldPromoteSubgroups && hasSubs) {
        sec.subgroups.forEach((sg, gIdx) => {
          const { badge, title } = condenseBranchHeading(sg.title, branches.length);
          const leaves = extractConciseLeavesFromItems(sg.items, 4);
          branches.push({
            secId,
            badge: badge || String(gIdx + 1),
            title,
            leaves: leaves.length ? leaves : ['Trọng tâm cần ghi nhớ']
          });
        });
        return;
      }

      const rawHeading = dupTitle ? 'I. Khái quát & Đặc điểm' : sec.heading;
      const { badge, title } = condenseBranchHeading(rawHeading, sIdx);
      let leaves = [];

      if (hasSubs) {
        leaves = sec.subgroups
          .slice(0, 4)
          .map((sg) => condenseMindmapKeyword(sg.title, 42))
          .filter(Boolean);
        // Nếu mục chỉ có 1-2 mục con -> bổ sung thêm 1-2 từ khóa con đặc trưng (tránh lặp lại cụm "Thế mạnh:" đã có)
        if (leaves.length <= 2) {
          sec.subgroups.forEach((sg) => {
            if (leaves.length >= 4) return;
            const extras = extractConciseLeavesFromItems(sg.items, 3);
            for (const extra of extras) {
              if (leaves.length >= 4) break;
              const normEx = stripAccents(extra);
              const dupHead = leaves.some((x) => {
                const nx = stripAccents(x);
                return nx === normEx || normEx.startsWith('the manh:') || normEx.startsWith('han che:');
              });
              if (!dupHead) {
                leaves.push(extra);
                break;
              }
            }
          });
        }
      } else {
        leaves = extractConciseLeavesFromItems(sec.bullets, 4);
      }

      branches.push({
        secId,
        badge,
        title,
        leaves: leaves.length ? leaves : ['Kiến thức cốt lõi']
      });
    });

    // Dự phòng nếu bài chưa có cấu trúc mục
    if (!branches.length && (lesson.keywords || []).length) {
      branches.push({
        secId: 'tsec-0',
        badge: '★',
        title: 'Từ khóa cốt lõi',
        leaves: lesson.keywords.slice(0, 5).map((k) => condenseMindmapKeyword(k, 40))
      });
    }

    return { rootBadge, rootTitle, branches: branches.slice(0, 6) };
  }

  function wrapSvgLines(text, maxChars, maxLines = 2) {
    const words = String(text || '').trim().split(/\s+/).filter(Boolean);
    if (!words.length) return [''];
    const lines = [];
    let cur = '';
    for (const w of words) {
      const next = cur ? `${cur} ${w}` : w;
      if (next.length <= maxChars || !cur) {
        cur = next;
      } else {
        lines.push(cur);
        cur = w;
        if (lines.length === maxLines - 1) break;
      }
    }
    // Phần còn lại của câu (nếu vượt số dòng) sẽ gom vào dòng cuối có cắt gọn tại ranh giới từ
    const usedWordCount = lines.reduce((acc, l) => acc + l.split(' ').length, 0);
    const remaining = words.slice(usedWordCount).join(' ');
    if (remaining) {
      lines.push(trimAtWordBoundary(remaining, maxChars + 2));
    } else if (cur && lines.length < maxLines) {
      lines.push(cur);
    }
    return lines.slice(0, maxLines);
  }

  function buildGeoMindmapSvgHtml(lesson, normSections) {
    const model = extractCleanMindmapModel(lesson, normSections);
    const branches = model.branches || [];
    const totalKeywords = branches.reduce((acc, b) => acc + (b.leaves ? b.leaves.length : 0), 0);
    const uid = `mm${String(lesson.id || 'x').replace(/[^a-zA-Z0-9]/g, '').slice(-8)}${Math.floor(Math.random() * 900 + 100)}`;
    const fontStack = "'Be Vietnam Pro', 'Segoe UI', Roboto, Arial, sans-serif";

    const gradeKey = String(lesson.grade || '12');
    const hubGrad =
      gradeKey === '10'
        ? { c1: '#14532d', c2: '#15803d', c3: '#16a34a', pillBg: '#dcfce7', pillTxt: '#14532d' }
        : gradeKey === '11'
          ? { c1: '#1e3a8a', c2: '#1d4ed8', c3: '#2563eb', pillBg: '#dbeafe', pillTxt: '#1e3a8a' }
          : { c1: '#0b4f4a', c2: '#0f766e', c3: '#0d9488', pillBg: '#fef3c7', pillTxt: '#92400e' };

    const isRadial = branches.length >= 3;
    const PAD_Y = 28;
    const LEAF_GAP = 10;
    const BRANCH_GAP = 22;

    const LEAF_W = isRadial ? 242 : 300;
    const BRANCH_W = isRadial ? 186 : 210;
    const HUB_W = isRadial ? 206 : 220;
    const GAP_LB = isRadial ? 34 : 44;
    const GAP_BH = isRadial ? 42 : 52;
    const PAD_X = 20;

    const measureBranch = (br, paletteIdx) => {
      const brLines = wrapSvgLines(br.title, isRadial ? 15 : 18, 3);
      const brH = Math.max(46, 22 + brLines.length * 18);
      const leafItems = (br.leaves || []).map((lv) => {
        const lines = wrapSvgLines(lv, isRadial ? 25 : 32, 2);
        const h = lines.length > 1 ? 48 : 34;
        return { text: lv, lines, h };
      });
      const leavesStackH =
        leafItems.reduce((acc, it) => acc + it.h, 0) + Math.max(0, leafItems.length - 1) * LEAF_GAP;
      const clusterH = Math.max(brH, leavesStackH);
      return {
        ...br,
        palette: MM_PALETTES[paletteIdx % MM_PALETTES.length],
        brLines,
        brH,
        leafItems,
        leavesStackH,
        clusterH
      };
    };

    const measured = branches.map((b, i) => measureBranch(b, i));
    const leftCount = isRadial ? Math.floor(measured.length / 2) : 0;
    const leftBranches = isRadial ? measured.slice(0, leftCount) : [];
    const rightBranches = isRadial ? measured.slice(leftCount) : measured;

    const wingHeight = (arr) =>
      arr.reduce((acc, b) => acc + b.clusterH, 0) + Math.max(0, arr.length - 1) * BRANCH_GAP;

    const leftH = wingHeight(leftBranches);
    const rightH = wingHeight(rightBranches);

    const hubLines = wrapSvgLines(model.rootTitle, isRadial ? 16 : 18, 3);
    const hubH = Math.max(106, 58 + hubLines.length * 22);

    const svgH = Math.max(hubH + PAD_Y * 2 + 24, Math.max(leftH, rightH) + PAD_Y * 2);
    const svgW = isRadial
      ? PAD_X + LEAF_W + GAP_LB + BRANCH_W + GAP_BH + HUB_W + GAP_BH + BRANCH_W + GAP_LB + LEAF_W + PAD_X
      : PAD_X + HUB_W + GAP_BH + BRANCH_W + GAP_LB + LEAF_W + PAD_X;

    const hubX = isRadial ? PAD_X + LEAF_W + GAP_LB + BRANCH_W + GAP_BH : PAD_X;
    const hubY = Math.round((svgH - hubH) / 2);
    const hubCy = hubY + hubH / 2;

    const paths = [];
    const nodes = [];

    const renderWing = (arr, side) => {
      if (!arr.length) return;
      const totalWingH = wingHeight(arr);
      let cursorY = Math.round((svgH - totalWingH) / 2);

      const brX =
        side === 'left'
          ? hubX - GAP_BH - BRANCH_W
          : hubX + HUB_W + GAP_BH;
      const leafX =
        side === 'left'
          ? brX - GAP_LB - LEAF_W
          : brX + BRANCH_W + GAP_LB;

      arr.forEach((b) => {
        const pal = b.palette;
        const clusterMidY = cursorY + b.clusterH / 2;
        const brY = Math.round(clusterMidY - b.brH / 2);
        const brCy = brY + b.brH / 2;

        // 1) Đường cong Bézier hữu cơ từ Tâm -> Nhánh chính
        const startX = side === 'left' ? hubX + 4 : hubX + HUB_W - 4;
        const endX = side === 'left' ? brX + BRANCH_W : brX;
        const ctrlOffset = Math.round(GAP_BH * 0.56);
        const c1x = side === 'left' ? startX - ctrlOffset : startX + ctrlOffset;
        const c2x = side === 'left' ? endX + ctrlOffset : endX - ctrlOffset;
        paths.push(
          `<path d="M ${startX} ${hubCy} C ${c1x} ${hubCy}, ${c2x} ${brCy}, ${endX} ${brCy}" fill="none" stroke="${pal.stroke}" stroke-width="3.6" stroke-linecap="round" opacity="0.92"/>`
        );
        paths.push(`<circle cx="${endX}" cy="${brCy}" r="4.5" fill="${pal.badge}" stroke="#ffffff" stroke-width="1.8"/>`);

        // 2) Các lá từ khóa & đường cong mảnh từ Nhánh chính -> Lá
        let leafYCursor = Math.round(clusterMidY - b.leavesStackH / 2);
        const brOutX = side === 'left' ? brX : brX + BRANCH_W;

        b.leafItems.forEach((lf) => {
          const lfCy = leafYCursor + lf.h / 2;
          const lfInX = side === 'left' ? leafX + LEAF_W : leafX;
          const lCtrl = Math.round(GAP_LB * 0.58);
          const lc1x = side === 'left' ? brOutX - lCtrl : brOutX + lCtrl;
          const lc2x = side === 'left' ? lfInX + lCtrl : lfInX - lCtrl;

          paths.push(
            `<path d="M ${brOutX} ${brCy} C ${lc1x} ${brCy}, ${lc2x} ${lfCy}, ${lfInX} ${lfCy}" fill="none" stroke="${pal.stroke}" stroke-width="2" stroke-linecap="round" opacity="0.62"/>`
          );

          const accentX = side === 'left' ? leafX + LEAF_W - 5 : leafX;
          const textX = side === 'left' ? leafX + 12 : leafX + 14;
          const firstLineY = lf.lines.length === 1 ? lfCy + 4.5 : leafYCursor + 19;

          nodes.push(`
            <g class="mm-svg-leaf-node">
              <rect x="${leafX}" y="${leafYCursor}" width="${LEAF_W}" height="${lf.h}" rx="11" fill="${pal.light}" stroke="${pal.border}" stroke-width="1.35"/>
              <rect x="${accentX}" y="${leafYCursor + 5}" width="4" height="${lf.h - 10}" rx="2" fill="${pal.badge}"/>
              <circle cx="${lfInX}" cy="${lfCy}" r="3.2" fill="${pal.badge}" stroke="#ffffff" stroke-width="1.3"/>
              <text x="${textX}" y="${firstLineY}" font-family="${fontStack}" font-size="13.5" font-weight="600" fill="#1e293b">
                ${lf.lines.map((line, li) => `<tspan x="${textX}" dy="${li === 0 ? 0 : 17}">${esc(line)}</tspan>`).join('')}
              </text>
            </g>`);

          leafYCursor += lf.h + LEAF_GAP;
        });

        // 3) Nút Nhánh chính (bấm để cuộn tới mục kiến thức tương ứng)
        const badgeR = 13;
        const badgeCx = brX + 20;
        const titleX = brX + 39;
        const titleFirstY =
          b.brLines.length === 1
            ? brCy + 5
            : b.brLines.length === 2
              ? brCy - 3
              : brY + 21;

        nodes.push(`
          <g class="mm-svg-branch-node" data-scroll-sec="${esc(b.secId)}" role="button" tabindex="0">
            <title>Chạm để đi nhanh tới: ${esc(b.title)}</title>
            <rect x="${brX}" y="${brY}" width="${BRANCH_W}" height="${b.brH}" rx="15" fill="#ffffff" stroke="${pal.main}" stroke-width="2.2" filter="url(#${uid}CardShadow)"/>
            <circle cx="${badgeCx}" cy="${brCy}" r="${badgeR}" fill="${pal.badge}"/>
            <text x="${badgeCx}" y="${brCy + 4.5}" text-anchor="middle" font-family="${fontStack}" font-size="11.5" font-weight="800" fill="#ffffff">${esc(b.badge.slice(0, 3))}</text>
            <text x="${titleX}" y="${titleFirstY}" font-family="${fontStack}" font-size="14" font-weight="800" fill="${pal.text}">
              ${b.brLines.map((line, li) => `<tspan x="${titleX}" dy="${li === 0 ? 0 : 17.5}">${esc(line)}</tspan>`).join('')}
            </text>
          </g>`);

        cursorY += b.clusterH + BRANCH_GAP;
      });
    };

    renderWing(leftBranches, 'left');
    renderWing(rightBranches, 'right');

    // Nút Trung tâm (Root Hub)
    const hubCx = hubX + HUB_W / 2;
    const hubTitleStartY = hubY + 52 + (hubLines.length === 1 ? 14 : hubLines.length === 2 ? 6 : 2);
    const hubNode = `
      <g class="mm-svg-hub-node">
        <rect x="${hubX}" y="${hubY}" width="${HUB_W}" height="${hubH}" rx="22" fill="url(#${uid}HubGrad)" stroke="#ffffff" stroke-width="3" filter="url(#${uid}HubShadow)"/>
        <rect x="${hubCx - 66}" y="${hubY + 11}" width="132" height="21" rx="10.5" fill="${hubGrad.pillBg}"/>
        <text x="${hubCx}" y="${hubY + 25.5}" text-anchor="middle" font-family="${fontStack}" font-size="10.5" font-weight="800" letter-spacing="0.4" fill="${hubGrad.pillTxt}">${esc(model.rootBadge)}</text>
        <text x="${hubCx}" y="${hubTitleStartY}" text-anchor="middle" font-family="${fontStack}" font-size="16" font-weight="800" fill="#ffffff">
          ${hubLines.map((line, li) => `<tspan x="${hubCx}" dy="${li === 0 ? 0 : 21}">${esc(line)}</tspan>`).join('')}
        </text>
      </g>`;

    const fileSlug = stripAccents(model.rootTitle || 'bai-hoc').replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '') || 'mindmap';

    return `
      <div class="mm-studio-card" data-mm-slug="${esc(fileSlug)}">
        <div class="mm-studio-head">
          <div class="mm-studio-title-group">
            <h4>🧠 Sơ đồ tư duy từ khóa</h4>
            <span class="mm-studio-stat">${branches.length} nhánh chính · ${totalKeywords} từ khóa</span>
            <span class="mm-studio-hint">Chạm nhánh để tới mục tương ứng</span>
          </div>
          <div class="mm-studio-actions">
            <div class="mm-zoom-group" role="group" aria-label="Thu phóng sơ đồ">
              <button type="button" class="mm-tool-btn" data-mm-zoom="out" title="Thu nhỏ">−</button>
              <span class="mm-zoom-label" data-mm-zoom-label>100%</span>
              <button type="button" class="mm-tool-btn" data-mm-zoom="in" title="Phóng to">+</button>
            </div>
            <button type="button" class="mm-tool-btn" data-mm-fullscreen title="Xem toàn màn hình">⤢ Toàn màn hình</button>
            <button type="button" class="mm-tool-btn is-primary" data-mm-download title="Tải ảnh PNG sắc nét">🖼️ Tải ảnh PNG</button>
          </div>
        </div>
        <div class="mm-canvas-viewport">
          <div class="mm-canvas-stage" data-mm-stage>
            <svg xmlns="http://www.w3.org/2000/svg" class="mm-svg-canvas" viewBox="0 0 ${svgW} ${svgH}" width="${svgW}" height="${svgH}" role="img" aria-label="Sơ đồ tư duy ${esc(model.rootTitle)}">
              <defs>
                <linearGradient id="${uid}HubGrad" x1="0%" y1="0%" x2="100%" y2="100%">
                  <stop offset="0%" stop-color="${hubGrad.c1}"/>
                  <stop offset="55%" stop-color="${hubGrad.c2}"/>
                  <stop offset="100%" stop-color="${hubGrad.c3}"/>
                </linearGradient>
                <filter id="${uid}HubShadow" x="-15%" y="-15%" width="130%" height="140%">
                  <feDropShadow dx="0" dy="8" stdDeviation="8" flood-color="#0f172a" flood-opacity="0.22"/>
                </filter>
                <filter id="${uid}CardShadow" x="-10%" y="-15%" width="120%" height="135%">
                  <feDropShadow dx="0" dy="3" stdDeviation="4" flood-color="#0f172a" flood-opacity="0.09"/>
                </filter>
              </defs>
              <rect x="0" y="0" width="${svgW}" height="${svgH}" rx="16" fill="#fbfdfb" opacity="0"/>
              ${paths.join('')}
              ${nodes.join('')}
              ${hubNode}
            </svg>
          </div>
        </div>
      </div>`;
  }

  function bindMindmapInteractions(container) {
    if (!container) return;
    $$('.mm-studio-card', container).forEach((card) => {
      if (card.dataset.mmBound === '1') return;
      card.dataset.mmBound = '1';

      let zoom = 1;
      const svg = $('.mm-svg-canvas', card);
      const stage = $('[data-mm-stage]', card);
      const zoomLabel = $('[data-mm-zoom-label]', card);
      const fsBtn = $('[data-mm-fullscreen]', card);
      const dlBtn = $('[data-mm-download]', card);

      const applyZoom = () => {
        if (!svg || !stage) return;
        const baseW = Number(svg.getAttribute('width')) || 1100;
        if (zoom === 1) {
          stage.style.width = '';
          svg.style.width = '';
        } else {
          const px = Math.round(baseW * zoom);
          stage.style.width = `${px}px`;
          svg.style.width = `${px}px`;
        }
        if (zoomLabel) zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
      };

      $$('[data-mm-zoom]', card).forEach((btn) => {
        btn.addEventListener('click', () => {
          const dir = btn.dataset.mmZoom;
          zoom = dir === 'in' ? Math.min(1.5, Number((zoom + 0.15).toFixed(2))) : Math.max(0.7, Number((zoom - 0.15).toFixed(2)));
          applyZoom();
        });
      });

      const toggleFullscreen = (forceOff) => {
        const next = forceOff ? false : !card.classList.contains('is-fullscreen');
        card.classList.toggle('is-fullscreen', next);
        document.body.classList.toggle('mm-fs-open', next);
        if (fsBtn) fsBtn.textContent = next ? '✕ Đóng toàn màn hình' : '⤢ Toàn màn hình';
      };

      fsBtn?.addEventListener('click', () => toggleFullscreen(false));

      const onEsc = (e) => {
        if (e.key === 'Escape' && card.classList.contains('is-fullscreen')) {
          toggleFullscreen(true);
        }
      };
      document.addEventListener('keydown', onEsc);

      // Chạm nhánh SVG -> cuộn mượt tới mục kiến thức tương ứng
      $$('.mm-svg-branch-node[data-scroll-sec]', card).forEach((g) => {
        const jumpToSec = () => {
          if (card.classList.contains('is-fullscreen')) toggleFullscreen(true);
          const secId = g.getAttribute('data-scroll-sec');
          const target = container.querySelector(`#${secId}`) || document.getElementById(secId);
          if (target) {
            target.classList.remove('is-collapsed');
            target.scrollIntoView({ behavior: 'smooth', block: 'start' });
          }
        };
        g.addEventListener('click', jumpToSec);
        g.addEventListener('keydown', (e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            jumpToSec();
          }
        });
      });

      // Xuất ảnh PNG sắc nét 2x cho HS lưu học trên ĐT hoặc GV chèn PowerPoint
      dlBtn?.addEventListener('click', () => {
        if (!svg) return;
        const w = Number(svg.getAttribute('width')) || 1200;
        const h = Number(svg.getAttribute('height')) || 520;
        const clone = svg.cloneNode(true);
        clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
        const svgStr = new XMLSerializer().serializeToString(clone);
        const blob = new Blob([svgStr], { type: 'image/svg+xml;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const img = new Image();
        img.onload = () => {
          try {
            const scale = 2;
            const canvas = document.createElement('canvas');
            canvas.width = w * scale;
            canvas.height = (h + 36) * scale;
            const ctx = canvas.getContext('2d');
            ctx.scale(scale, scale);
            ctx.fillStyle = '#ffffff';
            ctx.fillRect(0, 0, w, h + 36);
            ctx.drawImage(img, 0, 0, w, h);
            ctx.fillStyle = '#64748b';
            ctx.font = "600 12px 'Segoe UI', Arial, sans-serif";
            ctx.textAlign = 'right';
            ctx.fillText('GEO MASTER 2027 · Sơ đồ tư duy Địa lí THPT', w - 20, h + 22);
            const a = document.createElement('a');
            a.download = `So_do_tu_duy_${card.dataset.mmSlug || 'dia_li'}.png`;
            a.href = canvas.toDataURL('image/png');
            a.click();
            toast('🖼️ Đã tải ảnh Sơ đồ tư duy (PNG sắc nét)!', 'success');
          } catch {
            toast('Không thể xuất PNG trên trình duyệt này.', 'error');
          } finally {
            URL.revokeObjectURL(url);
          }
        };
        img.onerror = () => {
          URL.revokeObjectURL(url);
          toast('Không thể tạo ảnh PNG từ sơ đồ.', 'error');
        };
        img.src = url;
      });
    });
  }

  function formatDurationVN(sec) {
    const s = Math.max(0, Math.round(Number(sec) || 0));
    if (s === 0) return '0 giây';
    const h = Math.floor(s / 3600);
    const m = Math.floor((s % 3600) / 60);
    const r = s % 60;
    if (h > 0) return `${h}g ${m}p`;
    if (m > 0) return `${m} phút ${r > 0 ? r + ' giây' : ''}`.trim();
    return `${r} giây`;
  }

  function calcTheoryScrollPercent() {
    const detail = $('#theoryDetail');
    if (!detail) return 20;
    const rect = detail.getBoundingClientRect();
    const viewH = window.innerHeight || 700;
    const totalH = Math.max(200, detail.scrollHeight || rect.height);
    const visibleBottom = viewH - rect.top;
    const pct = Math.round((visibleBottom / totalH) * 100);
    return Math.max(15, Math.min(100, pct));
  }

  function startTheoryEngagementTracker(lessonId) {
    if (ui.theoryTrackTimerId) {
      clearInterval(ui.theoryTrackTimerId);
      ui.theoryTrackTimerId = null;
    }
    ui.theoryTrackedLessonId = lessonId;
    if (!lessonId || Store.getState().role !== 'student') return;

    // Cập nhật % xem ban đầu sau khi render xong
    setTimeout(() => {
      if (ui.route === 'ly-thuyet' && ui.theoryTrackedLessonId === lessonId) {
        Store.updateTheoryEngagement(lessonId, 0, calcTheoryScrollPercent());
      }
    }, 350);

    ui.theoryTrackTimerId = setInterval(() => {
      if (ui.route !== 'ly-thuyet' || document.hidden || Store.getState().role !== 'student') return;
      Store.updateTheoryEngagement(lessonId, 5, calcTheoryScrollPercent());
    }, 5000);
  }

  function openActivityReportModal(ctx) {
    ui.actReportCtx = ctx;
    ui.actReportStatus = 'all';
    ui.actReportSearch = '';
    const classes = Store.getUniqueClasses();
    if (ui.actReportClass !== 'all' && !classes.includes(ui.actReportClass)) {
      ui.actReportClass = 'all';
    }
    $('#activityReportModal')?.classList.remove('hidden');
    renderActivityReportModal();
  }

  function renderActivityReportModal() {
    const ctx = ui.actReportCtx;
    const body = $('#actReportBody');
    if (!ctx || !body) return;

    const isTheory = ctx.kind === 'theory';
    $('#actReportEyebrow').textContent = isTheory ? '📘 BÁO CÁO KẾT QUẢ HỌC LÝ THUYẾT' : '📝 BÁO CÁO KẾT QUẢ BÀI KIỂM TRA';
    $('#actReportTitle').textContent = ctx.title;
    $('#actReportSub').textContent = isTheory
      ? 'Xanh lam: Học sinh đã vào học · Tím: Học sinh chưa vào xem bài'
      : 'Xanh lam: Học sinh đã vào làm bài · Tím: Học sinh chưa vào làm';

    const classes = Store.getUniqueClasses();
    const rawRows = isTheory
      ? Store.getLessonReportRows(ctx.id, ctx.title)
      : Store.getExamReportRows(ctx.examKey, ctx.title, ctx.fallbackType);

    const byClass = rawRows.filter((r) => ui.actReportClass === 'all' || r.student.className === ui.actReportClass);
    const doneRows = byClass.filter((r) => r.done);
    const todoRows = byClass.filter((r) => !r.done);

    const q = stripAccents(ui.actReportSearch);
    const visible = byClass
      .filter((r) => {
        if (ui.actReportStatus === 'done' && !r.done) return false;
        if (ui.actReportStatus === 'todo' && r.done) return false;
        if (!q) return true;
        return stripAccents(`${r.student.name} ${r.student.accountId} ${r.student.className}`).includes(q);
      })
      .sort((a, b) => Number(b.done) - Number(a.done) || a.student.className.localeCompare(b.student.className) || Number(a.student.stt || 99) - Number(b.student.stt || 99));

    const pctDone = byClass.length ? Math.round((doneRows.length / byClass.length) * 100) : 0;

    const tableHead = isTheory
      ? '<tr><th>STT</th><th>Học sinh</th><th>Lớp</th><th>Trạng thái</th><th>Thời gian vào</th><th>Vào bao lâu</th><th>Xem được (%)</th><th>Số lần xem</th></tr>'
      : '<tr><th>STT</th><th>Học sinh</th><th>Lớp</th><th>Trạng thái</th><th>Thời gian vào làm</th><th>Làm bao lâu</th><th>Số lần làm</th><th>Điểm</th></tr>';

    const tableRows = visible.length
      ? visible
          .map((r) => {
            const s = r.student;
            const trCls = r.done ? 'row-done-blue' : 'row-pending-purple';
            const badge = r.done
              ? `<span class="status-pill-blue">✔ ${isTheory ? 'Đã vào học' : 'Đã làm bài'}</span>`
              : `<span class="status-pill-purple">⏳ ${isTheory ? 'Chưa vào xem' : 'Chưa làm'}</span>`;

            if (isTheory) {
              const enterTime = r.done ? `${formatDateVN(r.lastDate)} · <strong>${esc(r.lastTime || '--:--')}</strong>` : '—';
              const pctCell = r.done
                ? `<div class="read-pct-wrap"><div class="read-pct-track"><div class="read-pct-fill" style="width:${r.readPercent}%;"></div></div><strong>${r.readPercent}%</strong></div>`
                : '<strong>0%</strong>';
              return `
                <tr class="${trCls}">
                  <td><code>${esc(s.stt || '01')}</code></td>
                  <td><strong>${esc(s.name)}</strong><div class="small" style="opacity:0.8;"><code>${esc(s.accountId)}</code></div></td>
                  <td><strong>${esc(s.className)}</strong></td>
                  <td>${badge}</td>
                  <td>${enterTime}</td>
                  <td><strong>${formatDurationVN(r.durationSec)}</strong></td>
                  <td>${pctCell}</td>
                  <td><strong>${r.views} lần</strong></td>
                </tr>`;
            }

            const enterExam = r.done ? `${formatDateVN(r.lastDate)} · <strong>${esc(r.startTime || r.lastTime || '--:--')}</strong>` : '—';
            const scoreCell = r.done
              ? `<strong>${r.bestScore}đ</strong>${r.violationCount > 0 ? ` <span class="pill-danger" style="font-size:0.68rem;">🚨 ${r.violationCount}</span>` : ''}`
              : '—';
            return `
              <tr class="${trCls}">
                <td><code>${esc(s.stt || '01')}</code></td>
                <td><strong>${esc(s.name)}</strong><div class="small" style="opacity:0.8;"><code>${esc(s.accountId)}</code></div></td>
                <td><strong>${esc(s.className)}</strong></td>
                <td>${badge}</td>
                <td>${enterExam}</td>
                <td><strong>${formatDurationVN(r.durationSec)}</strong></td>
                <td><strong>${r.attempts} lần</strong></td>
                <td>${scoreCell}</td>
              </tr>`;
          })
          .join('')
      : `<tr><td colspan="8" style="text-align:center;padding:18px;color:var(--muted);">Không có học sinh nào khớp bộ lọc đang chọn.</td></tr>`;

    body.innerHTML = `
      <div class="act-report-stats">
        <div class="act-stat-tile">
          <small>Tổng sĩ số (${ui.actReportClass === 'all' ? 'Tất cả lớp' : 'Lớp ' + esc(ui.actReportClass)})</small>
          <strong>${byClass.length} học sinh</strong>
        </div>
        <div class="act-stat-tile tile-blue">
          <small>🔵 ${isTheory ? 'Đã vào học lý thuyết' : 'Đã vào làm bài kiểm tra'} (${pctDone}%)</small>
          <strong>${doneRows.length} học sinh</strong>
        </div>
        <div class="act-stat-tile tile-purple">
          <small>🟣 ${isTheory ? 'Chưa vào xem bài' : 'Chưa vào làm bài'}</small>
          <strong>${todoRows.length} học sinh</strong>
        </div>
      </div>

      <div class="act-report-toolbar">
        <div class="filter-inline">
          <select id="actReportClassSel" class="select-input" aria-label="Chọn lớp">
            <option value="all">Tất cả các lớp</option>
            ${classes.map((c) => `<option value="${esc(c)}" ${ui.actReportClass === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('')}
          </select>
          <input type="search" id="actReportSearchInp" class="text-input" placeholder="Tìm tên hoặc ID học sinh..." value="${esc(ui.actReportSearch)}" />
        </div>
        <div class="act-filter-pills">
          <button class="act-filter-btn ${ui.actReportStatus === 'all' ? 'active' : ''}" data-act-st="all" type="button">Tất cả (${byClass.length})</button>
          <button class="act-filter-btn f-blue ${ui.actReportStatus === 'done' ? 'active' : ''}" data-act-st="done" type="button">🔵 Đã ${isTheory ? 'xem' : 'làm'} (${doneRows.length})</button>
          <button class="act-filter-btn f-purple ${ui.actReportStatus === 'todo' ? 'active' : ''}" data-act-st="todo" type="button">🟣 Chưa ${isTheory ? 'xem' : 'làm'} (${todoRows.length})</button>
          <button class="btn btn-orange btn-sm" id="exportActReportExcelBtn" type="button">📥 Xuất Excel</button>
        </div>
      </div>

      <div class="table-responsive">
        <table class="act-report-table">
          <thead>${tableHead}</thead>
          <tbody>${tableRows}</tbody>
        </table>
      </div>
    `;

    $('#actReportClassSel', body)?.addEventListener('change', (e) => {
      ui.actReportClass = e.target.value;
      renderActivityReportModal();
    });
    $('#actReportSearchInp', body)?.addEventListener('input', (e) => {
      ui.actReportSearch = e.target.value;
      renderActivityReportModal();
    });
    $$('[data-act-st]', body).forEach((b) => {
      b.addEventListener('click', () => {
        ui.actReportStatus = b.dataset.actSt;
        renderActivityReportModal();
      });
    });
    $('#exportActReportExcelBtn', body)?.addEventListener('click', () => {
      const today = Store.getToday();
      const clsSlug = ui.actReportClass === 'all' ? 'Tat_ca_lop' : 'Lop_' + ui.actReportClass;
      if (isTheory) {
        const headers = ['STT', 'ID', 'Họ và tên', 'Lớp', 'Trạng thái', 'Thời gian vào', 'Vào bao lâu', 'Xem được (%)', 'Số lần xem'];
        const rows = visible.map((r) => [
          r.student.stt || '01', r.student.accountId, r.student.name, r.student.className,
          r.done ? 'Đã vào học' : 'Chưa vào xem',
          r.done ? `${formatDateVN(r.lastDate)} ${r.lastTime}` : '—',
          formatDurationVN(r.durationSec), r.readPercent + '%', r.views + ' lần'
        ]);
        exportExcelFile(`Ket_qua_Ly_thuyet_${clsSlug}_${today}.xls`, `BÁO CÁO KẾT QUẢ LÝ THUYẾT: ${ctx.title}`, headers, rows);
      } else {
        const headers = ['STT', 'ID', 'Họ và tên', 'Lớp', 'Trạng thái', 'Thời gian vào làm', 'Làm trong bao lâu', 'Số lần vào làm', 'Điểm cao nhất', 'Phạm quy'];
        const rows = visible.map((r) => [
          r.student.stt || '01', r.student.accountId, r.student.name, r.student.className,
          r.done ? 'Đã làm bài' : 'Chưa làm',
          r.done ? `${formatDateVN(r.lastDate)} ${r.startTime || r.lastTime}` : '—',
          formatDurationVN(r.durationSec), r.attempts + ' lần',
          r.done ? r.bestScore : '—',
          r.violationCount > 0 ? r.violationCount + ' lần' : '0'
        ]);
        exportExcelFile(`Ket_qua_Kiem_tra_${clsSlug}_${today}.xls`, `BÁO CÁO KẾT QUẢ KIỂM TRA: ${ctx.title}`, headers, rows);
      }
    });
  }

  function renderTheory() {
    $$('#theoryGradeTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.grade === ui.theoryGrade));
    const layoutWrap = $('#theoryLayoutWrap');
    if (layoutWrap) layoutWrap.dataset.gradeTheme = ui.theoryGrade;

    const allLessons = getAllTheoryLessons();
    ['12', '11', '10'].forEach((g) => {
      const cntEl = $(`#theoryCnt${g}`);
      if (cntEl) cntEl.textContent = allLessons.filter((l) => String(l.grade) === g).length;
    });

    const q = stripAccents(ui.theorySearch);
    const filtered = allLessons.filter((l) => {
      if (String(l.grade) !== String(ui.theoryGrade)) return false;
      if (!q) return true;
      return stripAccents(l.title + ' ' + l.topic + ' ' + (l.keywords || []).join(' ')).includes(q);
    });

    if (filtered.length && !filtered.some((l) => l.id === ui.activeLessonId)) {
      ui.activeLessonId = filtered[0].id;
      ui.activeVideoStep = 0;
    }

    const sbCnt = $('#theorySidebarCount');
    if (sbCnt) sbCnt.textContent = `${filtered.length} bài`;

    const st = Store.getState();
    const curStudentId = st.currentStudentId;
    const visitedIds = new Set(
      (st.theoryLogs || [])
        .filter((lg) => lg.studentId === curStudentId)
        .map((lg) => lg.lessonId)
    );

    const listEl = $('#theoryLessonList');
    if (!filtered.length) {
      listEl.innerHTML = '<p class="muted small" style="padding:10px 4px;">Không tìm thấy bài học phù hợp.</p>';
    } else {
      listEl.innerHTML = filtered
        .map((l, idx) => {
          const isActive = l.id === ui.activeLessonId;
          const isRead = visitedIds.has(l.id);
          return `
            <button class="lesson-item lesson-item-sci ${isActive ? 'active' : ''}" data-lesson="${esc(l.id)}" type="button">
              <span class="lesson-num-badge">${String(idx + 1).padStart(2, '0')}</span>
              <span class="lesson-item-copy">
                <strong>${esc(l.title)}</strong>
                <small>
                  <span>${esc(l.topic || 'Chuyên đề')}</span>
                  ${isRead ? '<span class="lesson-read-dot">✓ Đã xem</span>' : ''}
                </small>
              </span>
            </button>`;
        })
        .join('');
    }

    const lesson = allLessons.find((l) => l.id === ui.activeLessonId) || filtered[0];
    const detailEl = $('#theoryDetail');
    if (!lesson) {
      detailEl.innerHTML = '<p class="muted">Chọn một bài lý thuyết để bắt đầu học.</p>';
      return;
    }

    const visitKey = `${st.currentStudentId}_${lesson.id}_${Store.getToday()}`;
    if (st.role === 'student' && ui.lastLoggedTheoryKey !== visitKey) {
      ui.lastLoggedTheoryKey = visitKey;
      Store.recordTheoryVisit(lesson);
    }
    startTheoryEngagementTracker(lesson.id);
    const hlSet = new Set(st.highlights[lesson.id] || []);
    const noteText = st.notes[lesson.id] || '';
    const { sectionsHtml, mmHtml, tocItems, focusStages } = buildTheoryBodyHtml(lesson, hlSet, ui.highlightMode);

    // Đảm bảo câu mô tả sạch gọn: thay hoàn toàn câu tự động cũ của file Word bằng "Nắm vững kiến thức lí thuyết."
    const rawSummary = String(lesson.summary || '').trim();
    const displaySummary =
      !rawSummary || rawSummary.includes('tải lên từ file Word') || rawSummary.includes('tự động phân bậc')
        ? 'Nắm vững kiến thức lí thuyết.'
        : rawSummary;

    const activeIdx = filtered.findIndex((l) => l.id === lesson.id);
    const prevLesson = activeIdx > 0 ? filtered[activeIdx - 1] : null;
    const nextLesson = activeIdx >= 0 && activeIdx < filtered.length - 1 ? filtered[activeIdx + 1] : null;

    const mode = ui.theoryViewMode === 'mindmap' ? 'all' : (ui.theoryViewMode || 'all');
    const showContent = mode === 'all' || mode === 'content';
    const showNotes = mode === 'all' || mode === 'notes';

    const tocStripHtml =
      showContent && tocItems && tocItems.length
        ? `<div class="lesson-toc-strip" aria-label="Đi nhanh tới các mục trong bài">
            <span class="lesson-toc-label">Mục lục nhanh:</span>
            ${tocItems
              .map(
                (it) => `<button class="lesson-toc-chip" data-scroll-sec="${esc(it.id)}" type="button"><span>${it.num}</span> ${esc(it.label)}</button>`
              )
              .join('')}
          </div>`
        : '';

    const prevNextHtml =
      prevLesson || nextLesson
        ? `<div class="lesson-prev-next">
            ${
              prevLesson
                ? `<button class="lesson-nav-card" data-jump-lesson="${esc(prevLesson.id)}" type="button">
                     <small>← Bài trước</small>
                     <strong>${esc(prevLesson.title)}</strong>
                   </button>`
                : '<div></div>'
            }
            ${
              nextLesson
                ? `<button class="lesson-nav-card is-next" data-jump-lesson="${esc(nextLesson.id)}" type="button">
                     <small>Bài tiếp theo →</small>
                     <strong>${esc(nextLesson.title)}</strong>
                   </button>`
                : '<div></div>'
            }
          </div>`
        : '';

    detailEl.innerHTML = `
      <div class="lesson-masthead">
        <div class="lesson-masthead-top">
          <div class="lesson-meta-pills">
            <span class="pill-soft ${gradePillClass(lesson.grade)}">Địa lí ${esc(lesson.grade)} · ${esc(lesson.topic)}</span>
            <span class="lesson-sec-count-pill">📑 ${(tocItems || []).length} phần kiến thức</span>
            ${hlSet.size ? `<span class="lesson-hl-count-pill">🖍️ ${hlSet.size} ý đã đánh dấu</span>` : ''}
          </div>
          <button class="btn btn-warm btn-sm" id="practiceNowBtn" data-topic="${esc(lesson.topic)}" data-grade="${esc(lesson.grade)}" type="button">
            ⚡ Luyện tập ngay →
          </button>
        </div>
        <h2 class="lesson-main-title">${esc(lesson.title)}</h2>
        <p class="lesson-lead-summary">${esc(displaySummary)}</p>
      </div>

      <div class="lesson-study-toolbar">
        <div class="lesson-mode-tabs" role="tablist" aria-label="Chế độ xem bài học">
          <button class="lm-tab ${mode === 'all' ? 'active' : ''}" data-tmode="all" type="button">📑 Toàn bộ</button>
          <button class="lm-tab ${mode === 'content' ? 'active' : ''}" data-tmode="content" type="button">📖 Kiến thức</button>
          <button class="lm-tab ${mode === 'notes' ? 'active' : ''}" data-tmode="notes" type="button">📝 Ghi chú</button>
        </div>
        <div class="lesson-tool-right">
          <button class="btn ${ui.highlightMode ? 'btn-warm' : 'btn-outline'} btn-sm" id="toggleHighlightBtn" type="button">
            🖍️ ${ui.highlightMode ? 'Đang Highlight' : 'Highlight'}
          </button>
          ${hlSet.size ? '<button class="btn btn-outline btn-sm" id="clearHighlightsBtn" type="button">Xóa</button>' : ''}
          <div class="font-size-stepper" aria-label="Chỉnh cỡ chữ">
            <button type="button" id="theoryFontDec" title="Giảm cỡ chữ">A-</button>
            <button type="button" id="theoryFontInc" title="Tăng cỡ chữ">A+</button>
          </div>
        </div>
      </div>

      ${ui.highlightMode ? '<div class="highlight-active-banner">💡 Chế độ <strong>Highlight</strong> đang bật: Chạm trực tiếp vào bất kỳ dòng kiến thức nào bên dưới để đánh dấu vàng.</div>' : ''}

      ${tocStripHtml}

      <div class="theory-reading-body" style="font-size:${(ui.theoryFontScale || 1).toFixed(2)}em;">
        ${
          showContent && (lesson.keywords || []).length
            ? `<div class="kw-scientific-card">
                <div class="kw-sci-head">
                  <strong>✨ Từ khóa trọng tâm cần nhớ</strong>
                  <span class="small muted">${lesson.keywords.length} từ khóa</span>
                </div>
                <div class="golden-keywords">
                  ${lesson.keywords.map((kw) => `<span class="keyword-chip">★ ${esc(kw)}</span>`).join('')}
                </div>
              </div>`
            : ''
        }

        ${showContent ? sectionsHtml : ''}

        ${
          showContent || showNotes
            ? `<div class="memory-tip-box">
                <h4>💡 Mẹo nhớ nhanh</h4>
                <p style="margin:0;">${esc((lesson.memoryTip || 'Gạch chân các từ khóa quan trọng và liên hệ trực tiếp với Atlat Địa lí Việt Nam.').replace(/Nhìn\s+Sơ\s+đồ\s+tư\s+duy\s+để\s+nhớ/gi, 'Đọc Mục lục nhanh để nhớ'))}</p>
              </div>`
            : ''
        }

        ${
          showNotes
            ? `<div class="notes-box">
                <h4>📝 Ghi chú cá nhân của em</h4>
                <textarea id="lessonNoteInput" class="notes-textarea" placeholder="Ghi lại công thức, bẫy đề thi hoặc thắc mắc cần hỏi cô...">${esc(noteText)}</textarea>
                <div class="btn-row" style="justify-content:space-between;">
                  <button class="btn btn-primary btn-sm" id="saveLessonNoteBtn" type="button">💾 Lưu ghi chú</button>
                  <button class="btn btn-warm btn-sm" id="practiceNowBtnBottom" data-topic="${esc(lesson.topic)}" data-grade="${esc(lesson.grade)}" type="button">⚡ Luyện bộ câu hỏi bài này →</button>
                </div>
              </div>`
            : ''
        }

        <div class="theory-quickcheck-card" id="theoryQuickCheckBox"></div>
      </div>

      ${prevNextHtml}

      <div class="lesson-bottom-action-bar">
        <div class="lesson-bottom-note">
          <strong>📊 Báo cáo tình hình học bài Lý thuyết này</strong>
          <span class="muted small">Xem danh sách học sinh đã vào học (xanh lam), thời gian, % đã đọc, số lần xem và học sinh chưa xem (tím).</span>
        </div>
        <button class="btn btn-orange" id="theoryReportResultBtn" type="button">📊 Báo kết quả</button>
      </div>
    `;

    // Kiểm tra nhanh cuối bài Lý thuyết -> +10 XP & Tự động điểm danh thực chất (+5 XP)
    const qcBox = $('#theoryQuickCheckBox');
    if (qcBox) {
      const curStu = Store.getCurrentStudent();
      const alreadyDone =
        curStu &&
        Array.isArray(st.xpLedger) &&
        st.xpLedger.some((x) => x.eventKey === `theory_check:${curStu.id}:${lesson.id}`);
      const allMcq = getAllMcqQuestions();
      const matchedQ =
        allMcq.find((q) => String(q.grade) === String(lesson.grade) && stripAccents(q.topic || '').includes(stripAccents(lesson.topic || '').slice(0, 12))) ||
        allMcq.find((q) => String(q.grade) === String(lesson.grade)) ||
        allMcq[0];

      if (alreadyDone) {
        qcBox.innerHTML = `
          <div class="tqc-done">
            <strong>✅ Em đã hoàn thành bài Lý thuyết kèm kiểm tra nhanh!</strong>
            <span class="pill-soft grade-pill-10">Đã nhận +10 XP (chống nhận trùng)</span>
          </div>`;
      } else if (matchedQ) {
        qcBox.innerHTML = `
          <div class="tqc-head">
            <div>
              <span class="pill-soft grade-pill-10">✅ KIỂM TRA NHANH HOÀN THÀNH BÀI</span>
              <h4>Trả lời đúng 1 câu chốt bài để nhận <strong>+10 XP</strong> &amp; tự động điểm danh học tập (+5 XP)</h4>
            </div>
          </div>
          ${renderRichQuestionTextAndMedia(matchedQ, matchedQ.stem, { stemClass: 'tqc-stem' })}
          <div class="tqc-opts" id="tqcOptsWrap">
            ${(matchedQ.options || [])
              .map(
                (opt, i) => `
                <label class="tqc-opt">
                  <input type="radio" name="tqcChoice" value="${i}" />
                  <span><strong>${['A', 'B', 'C', 'D'][i]}.</strong> ${esc(opt)}</span>
                </label>`
              )
              .join('')}
          </div>
          <div class="tqc-foot">
            <button type="button" class="btn btn-primary btn-sm" id="tqcSubmitBtn">✔ Xác nhận hoàn thành bài (+10 XP)</button>
            <span class="small muted" id="tqcFeedback">Điểm XP chỉ dùng thi đua · Tối đa 1 lần / bài học</span>
          </div>`;

        $('#tqcSubmitBtn', qcBox)?.addEventListener('click', () => {
          const picked = $('input[name="tqcChoice"]:checked', qcBox);
          const fb = $('#tqcFeedback', qcBox);
          if (!picked) {
            if (fb) fb.innerHTML = '<span style="color:#dc2626;font-weight:700;">⚠️ Em hãy chọn 1 đáp án trước khi xác nhận.</span>';
            return;
          }
          const idx = Number(picked.value);
          if (idx !== matchedQ.answer) {
            if (fb) fb.innerHTML = '<span style="color:#dc2626;font-weight:700;">❌ Chưa chính xác — Em đọc lại ý trọng tâm ở trên rồi thử lại nhé!</span>';
            return;
          }
          const res = Store.recordTheoryCompletionWithCheck(lesson.id, lesson.title);
          const attMsg = res.attendanceXp > 0 ? ` + ${res.attendanceXp} XP điểm danh học tập hôm nay` : '';
          toast(`🎉 Hoàn thành bài Lý thuyết kèm kiểm tra! +${res.xpGranted} XP${attMsg}`, 'success');
          renderHeader();
          renderTheory();
        });
      }
    }

    $$('[data-lesson]', listEl).forEach((btn) =>
      btn.addEventListener('click', () => {
        ui.activeLessonId = btn.dataset.lesson;
        ui.activeVideoStep = 0;
        renderTheory();
        if (window.innerWidth <= 900) {
          $('#theoryDetail')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }
      })
    );

    $$('[data-jump-lesson]', detailEl).forEach((btn) =>
      btn.addEventListener('click', () => {
        ui.activeLessonId = btn.dataset.jumpLesson;
        ui.activeVideoStep = 0;
        renderTheory();
        $('#theoryDetail')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      })
    );

    $$('[data-tmode]', detailEl).forEach((btn) =>
      btn.addEventListener('click', () => {
        ui.theoryViewMode = btn.dataset.tmode;
        renderTheory();
      })
    );

    $$('button[data-scroll-sec]', detailEl).forEach((btn) =>
      btn.addEventListener('click', () => {
        const target = document.getElementById(btn.dataset.scrollSec);
        if (target) {
          target.classList.remove('is-collapsed');
          target.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }
      })
    );

    bindMindmapInteractions(detailEl);

    $$('[data-toggle-sec]', detailEl).forEach((head) =>
      head.addEventListener('click', () => {
        const card = document.getElementById(head.dataset.toggleSec);
        if (card) card.classList.toggle('is-collapsed');
      })
    );

    $('#theoryFontDec', detailEl)?.addEventListener('click', () => {
      ui.theoryFontScale = Math.max(0.88, Number(((ui.theoryFontScale || 1) - 0.08).toFixed(2)));
      renderTheory();
    });

    $('#theoryFontInc', detailEl)?.addEventListener('click', () => {
      ui.theoryFontScale = Math.min(1.24, Number(((ui.theoryFontScale || 1) + 0.08).toFixed(2)));
      renderTheory();
    });

    $('#toggleHighlightBtn', detailEl)?.addEventListener('click', () => {
      ui.highlightMode = !ui.highlightMode;
      renderTheory();
    });

    $('#clearHighlightsBtn', detailEl)?.addEventListener('click', () => {
      delete st.highlights[lesson.id];
      Store.save();
      toast('Đã xóa các đoạn highlight của bài này.');
      renderTheory();
    });

    $$('.theory-bullet', detailEl).forEach((el) => {
      el.addEventListener('click', () => {
        if (!ui.highlightMode) return;
        const idx = Number(el.dataset.bidx);
        const arr = st.highlights[lesson.id] || [];
        const pos = arr.indexOf(idx);
        if (pos >= 0) arr.splice(pos, 1);
        else arr.push(idx);
        st.highlights[lesson.id] = arr;
        Store.save();
        renderTheory();
      });
    });

    $('#saveLessonNoteBtn', detailEl)?.addEventListener('click', () => {
      st.notes[lesson.id] = $('#lessonNoteInput').value;
      Store.save();
      toast('Đã lưu ghi chú cá nhân!', 'success');
    });

    $('#theoryReportResultBtn', detailEl)?.addEventListener('click', () => {
      openActivityReportModal({
        kind: 'theory',
        id: lesson.id,
        title: lesson.title
      });
    });

    const goPractice = (btn) => {
      $('#mcqGradeFilter').value = btn.dataset.grade;
      populateMcqTopics();
      $('#mcqTopicFilter').value = btn.dataset.topic;
      $('#mcqLevelFilter').value = 'all';
      ui.mcqMode = 'practice';
      updateMcqModeBtns();
      navigate('trac-nghiem');
      startMcqSession(false);
    };
    $('#practiceNowBtn')?.addEventListener('click', (e) => goPractice(e.currentTarget));
    $('#practiceNowBtnBottom')?.addEventListener('click', (e) => goPractice(e.currentTarget));
  }

  // ==================== 3. TRẮC NGHIỆM & THI THỬ ====================
  function populateMcqTopics() {
    const grade = $('#mcqGradeFilter').value;
    const topics = new Set();
    getAllMcqQuestions().forEach((q) => {
      if (grade === 'all' || grade === 'mock' || q.grade === grade) topics.add(q.topic);
    });
    const sel = $('#mcqTopicFilter');
    const prev = sel.value;
    sel.innerHTML =
      '<option value="all">Tất cả chuyên đề</option>' +
      Array.from(topics)
        .map((t) => `<option value="${esc(t)}">${esc(t)}</option>`)
        .join('');
    if (Array.from(topics).includes(prev)) sel.value = prev;
  }

  function updateMcqModeBtns() {
    $$('#mcqModeSwitch .mode-btn').forEach((b) => b.classList.toggle('active', b.dataset.mode === ui.mcqMode));
  }

  function stopMcqTimer() {
    if (ui.mcqTimerId) {
      clearInterval(ui.mcqTimerId);
      ui.mcqTimerId = null;
    }
    if (typeof stopExamSecurityMonitors === 'function') stopExamSecurityMonitors();
  }

  function getStudentExamDoneInfo(ex) {
    const st = Store.getState();
    const curStudent = Store.getCurrentStudent();
    if (!curStudent || !ex) return null;
    const examLogs = st.examLogs || [];
    const exKey = ex.id === '__builtin_mock__' ? 'mock-18-4-6' : 'custom-exam-' + ex.id;
    const matched = examLogs.filter(
      (lg) =>
        (lg.studentId === curStudent.id || (curStudent.accountId && lg.accountId === curStudent.accountId)) &&
        (lg.examKey === exKey || (lg.examTitle && lg.examTitle === ex.title))
    );
    if (!matched.length) return null;
    const bestScore = matched.reduce((mx, r) => Math.max(mx, Number(r.score) || 0), 0);
    return { count: matched.length, bestScore: Number(bestScore.toFixed(2)) };
  }

  function handleDeleteUploadedExam(examId, examTitle = '') {
    if (!examId) return;
    Store.deleteCustomExam(examId, examTitle);
    if (ui.activeCustomExam && ui.activeCustomExam.id === examId) {
      ui.activeCustomExam = null;
      ui.mcqList = [];
      ui.mockTfList = [];
      ui.mockSaList = [];
    }
    renderTeacherExamsBanner();
    renderFullExamSelector();
    if (ui.route === 'giao-vien') renderTeacher();
    else if (ui.route === 'de-thi') renderFullExamPage();
    Store.pushCloudSchoolData().then((ok) => {
      toast(
        ok
          ? `🗑️ Đã xóa đề "${examTitle || 'đã chọn'}" và đồng bộ ngay sang máy học sinh!`
          : `🗑️ Đã xóa đề "${examTitle || 'đã chọn'}" trên máy cô.`,
        ok ? 'success' : 'warn'
      );
    });
  }

  function renderTeacherExamsBanner() {
    renderStudentAssignedExamsStrip('#tracNghiemAssignedStrip');
    const wrap = $('#teacherExamsBannerWrap');
    if (!wrap) return;
    const st = Store.getState();
    const isTeacher = st.role === 'teacher';
    const delE = new Set(st.deletedExamIds || []);
    const exams = (st.customExams || []).filter((ex) => ex && !delE.has(ex.id));
    if (!exams.length) {
      wrap.innerHTML = '';
      return;
    }

    wrap.innerHTML = `
      <div class="teacher-exams-banner sci-exam-bar">
        <div class="teacher-exams-head">
          <div class="sci-sec-title-row">
            <strong>📂 Đề thi luyện tập</strong>
            <span class="sci-count-pill">${exams.length} đề</span>
          </div>
          <div class="exam-status-legend">
            <span class="exam-legend-pill is-todo">● Chưa làm</span>
            <span class="exam-legend-pill is-done">✓ Đã làm</span>
          </div>
        </div>
        <div class="exam-chip-list">
          ${exams
            .map((ex) => {
              const doneInfo = getStudentExamDoneInfo(ex);
              const isDone = Boolean(doneInfo);
              const statusTag = isDone
                ? `<span class="exam-chip-badge is-done">✓ ${doneInfo.bestScore}đ</span>`
                : `<span class="exam-chip-badge is-todo">Chưa làm</span>`;
              return `
              <span class="exam-chip-group">
                <button class="btn btn-sm exam-chip-btn ${isDone ? 'exam-chip-done' : 'exam-chip-todo'}" data-start-custom-exam="${esc(ex.id)}" type="button">
                  <span>${esc(ex.title)} · Địa ${esc(ex.grade)}</span>
                  ${statusTag}
                </button>
                ${isTeacher ? `<button type="button" class="exam-chip-del-btn" data-banner-del-exam="${esc(ex.id)}" data-banner-del-title="${esc(ex.title)}" title="Xóa đề này">Xóa</button>` : ''}
              </span>`;
            })
            .join('')}
        </div>
      </div>`;
    $$('[data-start-custom-exam]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        const ex = (Store.getState().customExams || []).find((x) => x.id === btn.dataset.startCustomExam);
        if (ex) startCustomWordExam(ex, true);
      });
    });
    $$('[data-banner-del-exam]', wrap).forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        handleDeleteUploadedExam(btn.dataset.bannerDelExam, btn.dataset.bannerDelTitle);
      });
    });
  }

  function handleDeleteBuiltinExam(examId, examTitle) {
    if (!examId) return;
    if (Store.getState().role !== 'teacher') {
      toast('Chỉ Giáo viên mới có quyền xóa đề thi!', 'warn');
      return;
    }
    const label = examTitle || examId;
    if (!window.confirm(`Cô có chắc chắn muốn XÓA đề "${label}" khỏi Kho đề thi?\n(Cô có thể bấm "Khôi phục đề mẫu" bất cứ lúc nào nếu cần dùng lại.)`)) {
      return;
    }
    Store.deleteCustomExam(examId, label);
    const wasActiveBuiltinMock = examId === '__builtin_mock__' && ui.isFullMock && !ui.activeCustomExam;
    const wasActiveArchive = ui.activeCustomExam && ui.activeCustomExam.id === examId;
    if (wasActiveBuiltinMock || wasActiveArchive) {
      if (ui.mcqTimerId) {
        clearInterval(ui.mcqTimerId);
        ui.mcqTimerId = null;
      }
      if (ui.examWatchdogId) {
        clearInterval(ui.examWatchdogId);
        ui.examWatchdogId = null;
      }
      ui.activeCustomExam = null;
      ui.isFullMock = false;
      ui.mcqList = [];
      ui.mcqSubmitted = false;
    }
    renderPastExamsArchive();
    renderFullExamSelector();
    if (ui.route === 'de-thi') {
      renderFullExamPage();
    }
    Store.pushCloudSchoolData().then((ok) => {
      toast(
        ok
          ? `🗑️ Đã xóa đề "${label}" và đồng bộ ngay sang máy học sinh!`
          : `🗑️ Đã xóa đề "${label}" trên máy cô.`,
        'success'
      );
    });
  }

  function renderFullExamSelector() {
    const wrap = $('#fullExamSelectorWrap');
    if (!wrap) return;
    const st = Store.getState();
    const isTeacher = st.role === 'teacher';
    const exams = st.customExams || [];
    const deletedIds = new Set(st.deletedExamIds || []);
    const mockHidden = deletedIds.has('__builtin_mock__');
    const activeId = ui.activeCustomExam ? ui.activeCustomExam.id : ui.isFullMock ? '__builtin_mock__' : '';

    // Khi không còn đề tự tải và đã ẩn đề mẫu -> ẩn thanh danh sách để tránh lặp khung trống
    if (!exams.length && mockHidden) {
      wrap.innerHTML = '';
      return;
    }

    const mockDoneInfo = getStudentExamDoneInfo({ id: '__builtin_mock__', title: 'Đề thi thử TN THPT chuẩn 18–4–6 (35 phút)' });
    const mockIsDone = Boolean(mockDoneInfo);
    const totalCount = exams.length + (!exams.length && !mockHidden ? 1 : 0);

    wrap.innerHTML = `
      <div class="teacher-exams-banner full-exam-selector-card sci-exam-bar">
        <div class="teacher-exams-head">
          <div class="sci-sec-title-row">
            <strong>📂 Đề thi luyện tập</strong>
            <span class="sci-count-pill">${totalCount} đề</span>
          </div>
          <div class="exam-status-legend">
            ${isTeacher ? '<button type="button" class="btn btn-outline btn-sm" id="fullExamGotoUploadBtn">⬆️ Tải đề Word</button>' : '<button type="button" class="btn btn-outline btn-sm" id="fullExamSyncCloudBtn" title="Cập nhật danh sách đề mới nhất từ Giáo viên">🔄 Đồng bộ đề mới</button>'}
            <span class="exam-legend-pill is-todo">● Chưa làm</span>
            <span class="exam-legend-pill is-done">✓ Đã làm</span>
          </div>
        </div>
        <div class="exam-chip-list">
          ${exams
            .map((ex) => {
              const doneInfo = getStudentExamDoneInfo(ex);
              const isDone = Boolean(doneInfo);
              const isActive = activeId === ex.id;
              const statusTag = isDone
                ? `<span class="exam-chip-badge is-done">✓ ${doneInfo.bestScore}đ</span>`
                : `<span class="exam-chip-badge is-todo">Chưa làm</span>`;
              return `
              <span class="exam-chip-group">
                <button class="btn btn-sm exam-chip-btn ${isDone ? 'exam-chip-done' : 'exam-chip-todo'} ${isActive ? 'is-selected-exam' : ''}" data-pick-full-exam="${esc(ex.id)}" type="button">
                  <span>${esc(ex.title)} · Địa ${esc(ex.grade)}</span>
                  ${statusTag}
                </button>
                ${isTeacher ? `<button type="button" class="exam-chip-del-btn" data-full-del-exam="${esc(ex.id)}" data-full-del-title="${esc(ex.title)}" title="Xóa đề này">Xóa</button>` : ''}
              </span>`;
            })
            .join('')}
          ${
            !exams.length && !mockHidden
              ? `<span class="exam-chip-group">
                  <button class="btn btn-sm exam-chip-btn ${mockIsDone ? 'exam-chip-done' : 'exam-chip-todo'} ${activeId === '__builtin_mock__' ? 'is-selected-exam' : ''}" data-pick-full-exam="__builtin_mock__" type="button">
                    <span>Đề thi thử chuẩn TN THPT (18–4–6)</span>
                    ${mockIsDone ? `<span class="exam-chip-badge is-done">✓ ${mockDoneInfo.bestScore}đ</span>` : '<span class="exam-chip-badge is-todo">Chưa làm</span>'}
                  </button>
                  ${isTeacher ? '<button type="button" class="exam-chip-del-btn" data-del-builtin-mock="1" title="Xóa đề mẫu này">Xóa</button>' : ''}
                </span>`
              : ''
          }
        </div>
      </div>`;

    $('#fullExamGotoUploadBtn', wrap)?.addEventListener('click', () => {
      ui.teacherSub = 'upload-exam';
      navigate('giao-vien');
    });
    $('#fullExamSyncCloudBtn', wrap)?.addEventListener('click', () => {
      if (typeof syncStudentFromTeacherCloud === 'function') syncStudentFromTeacherCloud(true);
    });
    $$('[data-pick-full-exam]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.dataset.pickFullExam;
        if (id === '__builtin_mock__') {
          startMcqSession(true, true);
        } else {
          const ex = (Store.getState().customExams || []).find((x) => x.id === id);
          if (ex) startCustomWordExam(ex, true);
        }
        renderFullExamSelector();
      });
    });
    $$('[data-full-del-exam]', wrap).forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        handleDeleteUploadedExam(btn.dataset.fullDelExam, btn.dataset.fullDelTitle);
      });
    });
    $$('[data-del-builtin-mock]', wrap).forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        handleDeleteBuiltinExam('__builtin_mock__', 'Đề thi thử chuẩn TN THPT (18–4–6)');
      });
    });
  }

  function renderFullExamPage() {
    renderStudentAssignedExamsStrip();
    const st = Store.getState();
    const isTeacher = st.role === 'teacher';
    const exams = st.customExams || [];
    const deletedIds = new Set(st.deletedExamIds || []);
    const mockHidden = deletedIds.has('__builtin_mock__');
    const curStuId = Store.getCurrentStudent()?.id || '';
    const studentChanged = ui.lastFullExamStudentId && ui.lastFullExamStudentId !== curStuId;
    ui.lastFullExamStudentId = curStuId;
    const hasActiveAssign = Boolean(ui.activeAssignmentId && ui.mcqList.length && !studentChanged);
    const activeIsArchive = Boolean(ui.activeCustomExam && String(ui.activeCustomExam.id || '').startsWith('arch-') && !deletedIds.has(ui.activeCustomExam.id));
    const needsLoad =
      !hasActiveAssign &&
      !activeIsArchive &&
      (studentChanged ||
        !ui.isFullMock ||
        !ui.mcqList.length ||
        (exams.length > 0 && (!ui.activeCustomExam || !exams.some((x) => x.id === ui.activeCustomExam.id))) ||
        (!exams.length && mockHidden && !ui.activeCustomExam));

    if (needsLoad) {
      ui.activeAssignmentId = null;
      if (exams.length > 0) {
        const firstUndone = exams.find((ex) => !getStudentExamDoneInfo(ex)) || exams[0];
        startCustomWordExam(firstUndone, false);
      } else if (!mockHidden) {
        startMcqSession(true, false);
      } else {
        const ws = $('#fullExamWorkspace');
        if (ws) {
          const restorableIds = ['arch-2025-mh', 'arch-2024-tn', 'arch-chuyende-tn', 'arch-chuyende-kt', '__builtin_mock__'].filter((id) => deletedIds.has(id));
          ws.innerHTML = `
            <div class="card sci-empty-exam-card">
              <div class="sci-empty-exam-icon" aria-hidden="true">📝</div>
              <h3>Chưa có đề luyện tập mở sẵn</h3>
              <p class="muted small">${
                isTeacher
                  ? 'Tải đề thi Word (.docx) mới hoặc khôi phục bộ đề mẫu.'
                  : 'Chọn bài kiểm tra được giao ở phía trên để bắt đầu làm bài.'
              }</p>
              ${
                isTeacher
                  ? `<div class="btn-row" style="justify-content:center;margin-top:12px;">
                      <button type="button" class="btn btn-primary btn-sm" id="emptyUploadWordExamBtn">⬆️ Tải đề Word (.docx)</button>
                      ${restorableIds.length ? '<button type="button" class="btn btn-outline btn-sm" id="emptyRestoreAllExamsBtn">↺ Khôi phục đề mẫu</button>' : ''}
                    </div>`
                  : ''
              }
            </div>`;
          $('#emptyUploadWordExamBtn', ws)?.addEventListener('click', () => {
            ui.teacherSub = 'upload-exam';
            navigate('giao-vien');
          });
          $('#emptyRestoreAllExamsBtn', ws)?.addEventListener('click', () => {
            Store.restoreDeletedExamIds(restorableIds);
            toast('↺ Đã khôi phục bộ đề mẫu!', 'success');
            renderFullExamPage();
          });
        }
      }
    } else {
      renderMcqWorkspace();
    }
    renderPastExamsArchive();
    renderFullExamSelector();
  }

  const EXAM_DURATION_SEC = 35 * 60; // 35 phút cho mỗi đề thi

  function getMcqWorkspaceEl() {
    const isDeThi = ui.route === 'de-thi';
    const activeEl = isDeThi ? $('#fullExamWorkspace') : $('#mcqWorkspace');
    const otherEl = isDeThi ? $('#mcqWorkspace') : $('#fullExamWorkspace');
    if (otherEl && otherEl.innerHTML) otherEl.innerHTML = '';
    return activeEl;
  }

  function getActiveScoreWeights() {
    const as = typeof getActiveAssignmentObj === 'function' ? getActiveAssignmentObj() : null;
    const sw = as && as.scoreWeights;
    if (sw && Number.isFinite(Number(sw.p1)) && Number.isFinite(Number(sw.p2)) && Number.isFinite(Number(sw.p3))) {
      const p1 = Math.max(0, Number(sw.p1));
      const p2 = Math.max(0, Number(sw.p2));
      const p3 = Math.max(0, Number(sw.p3));
      if (p1 + p2 + p3 > 0) return { p1, p2, p3 };
    }
    return { p1: 4.5, p2: 4.0, p3: 1.5 };
  }

  function normalizeMcqAnswerIndex(ans) {
    if (typeof ans === 'number' && Number.isFinite(ans)) return ans;
    const s = String(ans ?? '').trim().toUpperCase();
    if (s === 'A' || s === '0') return 0;
    if (s === 'B' || s === '1') return 1;
    if (s === 'C' || s === '2') return 2;
    if (s === 'D' || s === '3') return 3;
    const n = Number(s);
    return Number.isFinite(n) ? n : -1;
  }

  function computeWeightedExamScore(mcqList, tfList, saList) {
    const w = getActiveScoreWeights();
    const p1List = mcqList || [];
    const p2List = tfList || [];
    const p3List = saList || [];

    const p1Ans = p1List.filter((q) => ui.mcqAnswers[q.id] !== undefined && ui.mcqAnswers[q.id] !== null).length;
    const p1Right = p1List.filter((q) => {
      const picked = ui.mcqAnswers[q.id];
      if (picked === undefined || picked === null) return false;
      return Number(picked) === normalizeMcqAnswerIndex(q.answer);
    }).length;
    const part1 = p1List.length ? (p1Right / p1List.length) * w.p1 : 0;

    let p2Ans = 0;
    let p2RawSum = 0;
    let tfFullRight = 0;
    p2List.forEach((q) => {
      const ans = ui.mockTfAnswers[q.id] || {};
      if (Object.keys(ans).length > 0) p2Ans++;
      let c = 0;
      (q.statements || []).forEach((s) => {
        if (ans[s.key] === s.answer) c++;
      });
      if (c === 4) tfFullRight++;
      p2RawSum += tfScoreForCount(c);
    });
    const part2 = p2List.length ? p2RawSum * (w.p2 / p2List.length) : 0;

    let p3Ans = 0;
    let p3Right = 0;
    p3List.forEach((q) => {
      const v = String(ui.mockSaAnswers[q.id] || '').trim();
      if (v.length > 0) p3Ans++;
      if (checkShortAnswer(q, v)) p3Right++;
    });
    const part3 = p3List.length ? (p3Right / p3List.length) * w.p3 : 0;

    const scoreOn10 = Number((part1 + part2 + part3).toFixed(2));
    return {
      weights: w,
      p1Ans,
      p1Right,
      part1: Number(part1.toFixed(2)),
      p2Ans,
      tfFullRight,
      part2: Number(part2.toFixed(2)),
      p3Ans,
      p3Right,
      part3: Number(part3.toFixed(2)),
      scoreOn10
    };
  }

  function computeLiveExamSnapshot() {
    const mcqList = ui.mcqList || [];
    const tfList = ui.isFullMock ? (ui.mockTfList && ui.mockTfList.length ? ui.mockTfList : TF) : [];
    const saList = ui.isFullMock ? (ui.mockSaList && ui.mockSaList.length ? ui.mockSaList : SA) : [];

    const wRes = computeWeightedExamScore(mcqList, tfList, saList);
    const totalCount = ui.isFullMock ? mcqList.length + tfList.length + saList.length : mcqList.length;
    const answeredCount = ui.isFullMock ? wRes.p1Ans + wRes.p2Ans + wRes.p3Ans : wRes.p1Ans;
    const liveScore = ui.isFullMock
      ? wRes.scoreOn10
      : mcqList.length
        ? Number(((wRes.p1Right / mcqList.length) * 10).toFixed(2))
        : 0;

    return { answeredCount, totalCount: Math.max(1, totalCount), liveScore };
  }

  // ==================== HỆ THỐNG CHỐNG GIAN LẬN ĐA HỆ ĐIỀU HÀNH (WINDOWS · MACOS · ANDROID · IOS) ====================
  function detectDeviceOS() {
    const ua = navigator.userAgent || '';
    const plat = navigator.platform || '';
    let os = 'Desktop';
    let icon = '💻';
    if (/iPad|iPhone|iPod/i.test(ua) || (plat === 'MacIntel' && navigator.maxTouchPoints > 1)) {
      os = /iPad/i.test(ua) || (plat === 'MacIntel' && navigator.maxTouchPoints > 1) ? 'iPadOS' : 'iOS';
      icon = '📱';
    } else if (/Android/i.test(ua)) {
      os = 'Android';
      icon = '📱';
    } else if (/Win/i.test(ua)) {
      os = 'Windows';
      icon = '💻';
    } else if (/Mac/i.test(ua)) {
      os = 'macOS';
      icon = '💻';
    } else if (/CrOS/i.test(ua)) {
      os = 'ChromeOS';
      icon = '💻';
    } else if (/Linux/i.test(ua)) {
      os = 'Linux';
      icon = '💻';
    }
    let browser = 'Trình duyệt';
    if (/Edg\//i.test(ua)) browser = 'Edge';
    else if (/CocCoc/i.test(ua)) browser = 'Cốc Cốc';
    else if (/CriOS|Chrome/i.test(ua)) browser = 'Chrome';
    else if (/FxiOS|Firefox/i.test(ua)) browser = 'Firefox';
    else if (/Safari/i.test(ua)) browser = 'Safari';
    return `${icon} ${os} · ${browser}`;
  }

  function isMobileDevice() {
    const ua = navigator.userAgent || '';
    return /Android|iPhone|iPad|iPod|Mobile/i.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  }

  function isFullscreenActive() {
    return Boolean(document.fullscreenElement || document.webkitFullscreenElement || document.mozFullScreenElement);
  }

  function enterExamFullscreen() {
    const docEl = document.documentElement;
    try {
      if (docEl.requestFullscreen) {
        const p = docEl.requestFullscreen();
        if (p && typeof p.catch === 'function') p.catch(() => {});
      } else if (docEl.webkitRequestFullscreen) {
        docEl.webkitRequestFullscreen();
      }
    } catch (_) {}
  }

  function exitExamFullscreen() {
    try {
      if (document.fullscreenElement && document.exitFullscreen) {
        const p = document.exitFullscreen();
        if (p && typeof p.catch === 'function') p.catch(() => {});
      } else if (document.webkitFullscreenElement && document.webkitExitFullscreen) {
        document.webkitExitFullscreen();
      }
    } catch (_) {}
  }

  function getActiveAssignmentObj() {
    if (!ui.activeAssignmentId) return null;
    Store.reloadFromStorage();
    return (Store.getState().assignments || []).find((a) => a.id === ui.activeAssignmentId) || null;
  }

  function shouldRevealExamAnswers() {
    if (Store.getState().role === 'teacher') return true;
    const as = getActiveAssignmentObj();
    if (!as) return true;
    return Boolean(as.revealAnswers);
  }

  function getMaxViolationsLimit() {
    const as = getActiveAssignmentObj();
    if (as && as.enableAntiCheat) {
      const av = as.antiCheatMaxLock;
      if (av === 0 || av === '0') return 0;
      const an = Number(av);
      if (Number.isFinite(an) && an >= 1) return an;
    }
    const st = Store.getState();
    const v = st.v2Settings && st.v2Settings.maxViolationsBeforeLock;
    if (v === 0 || v === '0') return 0;
    const num = Number(v);
    return Number.isFinite(num) && num >= 1 ? num : 3;
  }

  function showExamLockShield(title, desc) {
    const ov = $('#examLockOverlay');
    if (!ov) return;
    if (title && $('#examShieldTitle')) $('#examShieldTitle').textContent = title;
    if (desc && $('#examShieldDesc')) $('#examShieldDesc').textContent = desc;
    ov.classList.remove('hidden');
  }

  function hideExamLockShield() {
    $('#examLockOverlay')?.classList.add('hidden');
  }

  function startExamSecurityMonitors() {
    if (Store.getState().role === 'teacher') return;
    ui.examLockEngaged = true;
    ui.examDeviceInfo = detectDeviceOS();
    ui.examBaseWidth = window.innerWidth;
    ui.examBaseHeight = window.innerHeight;
    ui.examLastTickMs = Date.now();
    ui.examLastHeartbeatSyncMs = Date.now();
    document.body.classList.add('exam-lockdown-active');

    if (ui.examWatchdogId) clearInterval(ui.examWatchdogId);
    ui.examWatchdogId = setInterval(() => {
      if (!isExamMonitoringActive()) return;
      const now = Date.now();
      const drift = now - (ui.examLastTickMs || now);
      ui.examLastTickMs = now;
      // 1. Quét gián đoạn ứng dụng nền / cuộc gọi đến / khóa màn hình (đặc biệt hiệu quả trên iOS & Android)
      if (drift > 2800) {
        triggerExamViolation(
          `Gián đoạn phiên thi ${Math.round(drift / 1000)}s (cuộc gọi đến / mở Zalo-Messenger / chuyển ứng dụng nền)`,
          'app_background'
        );
      }
      // 2. Quét DevTools (Windows / macOS)
      if (!isMobileDevice()) {
        const wDiff = Math.abs((window.outerWidth || window.innerWidth) - window.innerWidth);
        const hDiff = Math.abs((window.outerHeight || window.innerHeight) - window.innerHeight);
        if ((wDiff > 220 || hDiff > 240) && !isFullscreenActive()) {
          if (!ui.lastDevToolsWarnTs || now - ui.lastDevToolsWarnTs > 6000) {
            ui.lastDevToolsWarnTs = now;
            triggerExamViolation('Phát hiện mở DevTools hoặc thu hẹp cửa sổ trình duyệt bất thường', 'devtools');
          }
        }
      }
      // 3. Gửi nhịp tim LIVE định kì 14 giây về Bảng Theo dõi giám sát
      if (now - (ui.examLastHeartbeatSyncMs || 0) >= 14000) {
        ui.examLastHeartbeatSyncMs = now;
        syncLiveExamSession({ fullscreenActive: isFullscreenActive(), deviceInfo: ui.examDeviceInfo });
      }
    }, 500);
  }

  function stopExamSecurityMonitors() {
    ui.examLockEngaged = false;
    if (ui.examWatchdogId) {
      clearInterval(ui.examWatchdogId);
      ui.examWatchdogId = null;
    }
    document.body.classList.remove('exam-lockdown-active');
    hideExamLockShield();
  }

  function syncLiveExamSession(extra = {}) {
    if (Store.getState().role === 'teacher') return;
    if (ui.mcqMode !== 'exam' || ui.mcqSubmitted || !ui.mcqList.length) return;
    const snap = computeLiveExamSnapshot();
    const curStu = Store.getCurrentStudent();
    if (window.GeoV2Core && curStu) {
      const saved = window.GeoV2Core.saveDraftAnswers(curStu.id, getActiveExamKey(), {
        mcqAnswers: ui.mcqAnswers,
        mockTfAnswers: ui.mockTfAnswers,
        mockSaAnswers: ui.mockSaAnswers
      });
      if (saved && saved.savedAtMs) ui.lastDraftSavedAt = saved.savedAtMs;
    }
    // Lưu nháp đề & đáp án bài giao để HS trên điện thoại không bao giờ bị mất bài làm về 0 điểm nếu lỡ tải lại trang
    if (ui.activeAssignmentId && curStu && ui.activeCustomExam) {
      try {
        localStorage.setItem(
          `geo_assign_draft_${curStu.id}_${ui.activeAssignmentId}`,
          JSON.stringify({
            examObj: ui.activeCustomExam,
            mcqAnswers: ui.mcqAnswers || {},
            mockTfAnswers: ui.mockTfAnswers || {},
            mockSaAnswers: ui.mockSaAnswers || {},
            startedAt: ui.mcqStartTime || Date.now(),
            timeLeft: ui.mcqTimeLeft || 0,
            savedAt: Date.now()
          })
        );
      } catch (_) {}
    }
    Store.upsertLiveExamSession({
      examKey: getActiveExamKey(),
      examTitle: getActiveExamTitle(),
      startedAt: ui.mcqStartTime || Date.now(),
      answeredCount: snap.answeredCount,
      totalCount: snap.totalCount,
      liveScore: snap.liveScore,
      violationCount: ui.examViolationCount || 0,
      deviceInfo: ui.examDeviceInfo || detectDeviceOS(),
      fullscreenActive: isFullscreenActive(),
      lastViolationReason: ui.examViolationEvents && ui.examViolationEvents.length ? ui.examViolationEvents[ui.examViolationEvents.length - 1].reason : '',
      violationEvents: ui.examViolationEvents || [],
      status: 'in_progress',
      ...extra
    });
  }

  function ensureExamTimerStarted() {
    if (ui.mcqMode !== 'exam' || ui.mcqSubmitted || ui.mcqTimerId) return;
    if (!ui.mcqStartTime) ui.mcqStartTime = Date.now();
    if (Store.getState().role !== 'teacher') {
      startExamSecurityMonitors();
      syncLiveExamSession({ leftTabSince: null });
    }
    ui.mcqTimerId = setInterval(() => {
      ui.mcqTimeLeft--;
      const tEl = $('#examTimerLabel');
      if (tEl) tEl.textContent = formatTime(Math.max(0, ui.mcqTimeLeft));
      // Giữ nhịp tim LIVE mỗi 14 giây (Cloud sẽ tự giãn cách thông minh, vi phạm vẫn gửi tức thì)
      if (Store.getState().role !== 'teacher' && ui.mcqTimeLeft > 0 && ui.mcqTimeLeft % 14 === 0) {
        syncLiveExamSession({ fullscreenActive: isFullscreenActive(), deviceInfo: ui.examDeviceInfo || detectDeviceOS() });
      }
      if (ui.mcqTimeLeft <= 0) submitMcqExam();
    }, 1000);
    const pill = $('#examMonitorPill');
    if (pill && ui.examViolationCount === 0) {
      pill.textContent = Store.getState().role === 'teacher' ? '👁️ GV xem thử' : '🛡️ Đang khóa giám sát';
    }
  }

  function getActiveMonitorFlags() {
    const as = typeof getActiveAssignmentObj === 'function' ? getActiveAssignmentObj() : null;
    if (as && as.advancedMonitor && typeof as.advancedMonitor === 'object') {
      return {
        web: as.advancedMonitor.web !== false,
        app: as.advancedMonitor.app !== false,
        scanApps: as.advancedMonitor.scanApps !== false,
        scanTabScreen: as.advancedMonitor.scanTabScreen !== false,
        scanScreenshot: as.advancedMonitor.scanScreenshot !== false
      };
    }
    return { web: true, app: true, scanApps: true, scanTabScreen: true, scanScreenshot: true };
  }

  function isExamMonitoringActive() {
    if (Store.getState().role === 'teacher') return false;
    const as = getActiveAssignmentObj();
    if (as && as.enableAntiCheat === false) return false;
    const flags = getActiveMonitorFlags();
    if (isMobileDevice() && !flags.app) return false;
    if (!isMobileDevice() && !flags.web) return false;
    return (
      (ui.route === 'trac-nghiem' || ui.route === 'de-thi') &&
      ui.mcqMode === 'exam' &&
      !ui.mcqSubmitted &&
      ui.mcqList.length > 0 &&
      Boolean(ui.examLockEngaged || ui.mcqTimerId)
    );
  }

  function resetExamViolationState() {
    stopExamSecurityMonitors();
    ui.examSessionId = 'exam-' + Date.now() + '-' + Math.floor(Math.random() * 1000);
    ui.examViolationCount = 0;
    ui.examViolationEvents = [];
    ui.examViolationRecordId = null;
    ui.lastViolationTs = 0;
    ui.examAutoLocked = false;
  }

  function getActiveExamTitle() {
    if (ui.activeCustomExam) return ui.activeCustomExam.title;
    if (ui.isFullMock) return 'Đề thi thử TN THPT chuẩn 18–4–6 (35 phút)';
    const g = $('#mcqGradeFilter')?.value || '12';
    return `Bài kiểm tra Trắc nghiệm Địa lí ${g === 'all' ? 'THPT' : g}`;
  }

  function getActiveExamKey() {
    if (ui.activeAssignmentId) return 'assign-' + ui.activeAssignmentId;
    if (ui.activeCustomExam) return 'custom-exam-' + ui.activeCustomExam.id;
    if (ui.isFullMock) return 'mock-18-4-6';
    const g = $('#mcqGradeFilter')?.value || '12';
    const tp = $('#mcqTopicFilter')?.value || 'all';
    return `mcq-${g}-${tp}`;
  }

  function showViolationModal(rec, reason, autoLocked = false) {
    const modal = $('#violationAlertModal');
    const body = $('#violationModalBody');
    const sub = $('#violationModalSub');
    if (!modal || !body) return;
    const maxLock = getMaxViolationsLimit();
    const remain = maxLock > 0 ? Math.max(0, maxLock - rec.count) : null;
    sub.textContent = autoLocked
      ? `🔒 ĐÃ KHÓA & TỰ ĐỘNG NỘP BÀI — Vi phạm ${rec.count}/${maxLock} lần · Lúc ${rec.lastTime}`
      : `Vi phạm lần thứ ${rec.count}${maxLock > 0 ? '/' + maxLock : ''} · Lúc ${rec.lastTime} · ${rec.deviceInfo || detectDeviceOS()}`;
    body.innerHTML = `
      <p style="margin:0 0 10px;">
        Hệ thống phát hiện tài khoản <strong>${esc(rec.studentName)}</strong> (<span class="pill-soft ${gradePillClass(rec.className)}">${esc(rec.className)}</span> · ID: <code>${esc(rec.accountId)}</code>) trên thiết bị <strong>${esc(rec.deviceInfo || detectDeviceOS())}</strong> vừa có hành vi:
      </p>
      <div style="background:#fef2f2;border:1.5px solid #fca5a5;border-radius:10px;padding:10px 12px;color:#991b1b;font-weight:700;margin-bottom:10px;">
        ⚠️ ${esc(reason)}
      </div>
      ${
        autoLocked
          ? `<p style="margin:0;color:#991b1b;font-size:0.88rem;font-weight:700;">
              🔒 Do đã chạm ngưỡng <strong>${maxLock} lần vi phạm quy chế thi</strong>, hệ thống đã <strong>TỰ ĐỘNG KHÓA PHÒNG THI VÀ NỘP BÀI NGAY LẬP TỨC</strong> đồng thời gửi biên bản chi tiết về Giáo viên (Cô Trâm).
             </p>`
          : `<p style="margin:0;color:#475569;font-size:0.86rem;">
              Biên bản phạm quy (<strong>${rec.count} lần</strong>) đã được <strong>gửi trực tiếp về tài khoản Giáo viên (Cô Trâm)</strong> để xem xét <strong>trừ điểm bài thi</strong>.
              ${remain !== null ? `<br/><strong style="color:#dc2626;">⚠️ Cảnh báo: Còn ${remain} lần trước khi hệ thống TỰ ĐỘNG KHÓA VÀ NỘP BÀI!</strong>` : ''}
             </p>`
      }
    `;
    const footBtn = $('#closeViolationModalBtn');
    if (footBtn) {
      footBtn.textContent = autoLocked ? 'Đã hiểu — Xem kết quả bài thi' : '🔒 Quay lại Toàn màn hình & Tiếp tục làm bài';
    }
    modal.classList.remove('hidden');
  }

  function updateViolationBannerInDom() {
    const ws = getMcqWorkspaceEl();
    const bar = ws ? $('.exam-bar', ws) : null;
    if (bar && ui.examViolationCount > 0) {
      bar.classList.add('is-violation');
      const pill = $('#examMonitorPill');
      if (pill) {
        const maxLock = getMaxViolationsLimit();
        pill.className = 'exam-monitor-pill danger';
        pill.textContent = `🚨 PHẠM QUY: ${ui.examViolationCount}${maxLock > 0 ? '/' + maxLock : ''} lần`;
      }
    }
    const bannerWrap = $('#examViolationBannerSlot');
    if (bannerWrap && ui.examViolationCount > 0) {
      const maxLock = getMaxViolationsLimit();
      bannerWrap.innerHTML = `
        <div class="violation-alert-banner">
          <strong class="vio-head">🚨 BÁO ĐỎ PHẠM QUY: Ghi nhận ${ui.examViolationCount}${maxLock > 0 ? '/' + maxLock : ''} lần vi phạm quy chế thi!</strong>
          <p>Toàn bộ mốc thời gian &amp; thiết bị (<strong>${esc(ui.examDeviceInfo || detectDeviceOS())}</strong>) đã được <strong>gửi về Giáo viên (Cô Trâm)</strong> để xử lí trừ điểm.</p>
          <div class="violation-log-chips">
            ${ui.examViolationEvents
              .map((ev, i) => `<span class="violation-log-chip">Lần ${i + 1} · ${esc(ev.time)} (${esc(ev.reason)})</span>`)
              .join('')}
          </div>
        </div>`;
    }
  }

  function triggerExamViolation(reason, category = 'tab_switch') {
    if (!isExamMonitoringActive()) return;
    const now = Date.now();
    // Chống ghi đúp khi visibilitychange + blur + pagehide cùng nổ trong 1,5 giây
    if (now - ui.lastViolationTs < 1500) return;
    ui.lastViolationTs = now;

    const deviceInfo = ui.examDeviceInfo || detectDeviceOS();
    const maxLock = getMaxViolationsLimit();
    const willAutoLock = maxLock > 0 && ui.examViolationCount + 1 >= maxLock;

    const rec = Store.recordExamViolation({
      sessionId: ui.examSessionId,
      examTitle: getActiveExamTitle(),
      reason,
      deviceInfo,
      category,
      autoLocked: willAutoLock
    });
    if (!rec) return;
    ui.examViolationCount = rec.count;
    ui.examViolationEvents = [...rec.events];
    ui.examViolationRecordId = rec.id;

    if (willAutoLock) {
      // Không gửi gói in_progress trước khi nộp để tránh race-condition 4G ghi đè ngược trạng thái 'submitted'
      updateViolationBannerInDom();
      renderNotifications();
      ui.examAutoLocked = true;
      showViolationModal(rec, reason, true);
      toast(`🔒 ĐÃ KHÓA & TỰ ĐỘNG NỘP BÀI DO VI PHẠM ${rec.count}/${maxLock} LẦN!`, 'warn');
      submitMcqExam(true);
    } else {
      syncLiveExamSession({
        leftTabSince: Date.now(),
        violationCount: rec.count,
        lastViolationReason: reason,
        deviceInfo,
        fullscreenActive: isFullscreenActive()
      });
      updateViolationBannerInDom();
      renderNotifications();
      showViolationModal(rec, reason, false);
      toast(`🚨 BÁO ĐỎ PHẠM QUY (${rec.count}${maxLock > 0 ? '/' + maxLock : ''} lần)! Đã gửi biên bản về Giáo viên.`, 'warn');
    }
  }

  function getConfiguredExamDurationSec() {
    const st = Store.getState();
    const mins = Number((st.v2Settings && st.v2Settings.examDurationMinutes) || (window.GEO_V2_CONFIG && window.GEO_V2_CONFIG.DEFAULT_EXAM_MINUTES) || 35);
    return Math.max(5, mins) * 60;
  }

  function startCustomWordExam(exam, autoStartTimer = true) {
    stopMcqTimer();
    resetExamViolationState();
    ui.isFullMock = true;
    ui.activeCustomExam = exam;
    ui.mcqMode = 'exam';
    updateMcqModeBtns();

    const curStu = Store.getCurrentStudent();
    const stuId = curStu ? curStu.id : 'anon';
    const exKey = 'custom-exam-' + exam.id;
    const durSec = getConfiguredExamDurationSec();

    ui.mcqList = exam.part1 || [];
    ui.mockTfList = exam.part2 || [];
    ui.mockSaList = exam.part3 || [];

    // Phục hồi nháp & hạn giờ chuẩn V2.0 (T06, T07): tải lại trang giữ nguyên đáp án & không tăng thêm giờ
    const existingDraft = window.GeoV2Core ? window.GeoV2Core.getActiveDraft(stuId, exKey) : null;
    if (existingDraft && !existingDraft.submitted) {
      ui.activeAttemptId = existingDraft.attemptId;
      ui.mcqAnswers = Object.assign({}, existingDraft.mcqAnswers || {});
      ui.mockTfAnswers = JSON.parse(JSON.stringify(existingDraft.mockTfAnswers || {}));
      ui.mockSaAnswers = Object.assign({}, existingDraft.mockSaAnswers || {});
      ui.mcqSubmitted = false;
      ui.mcqStartTime = existingDraft.startedAtMs || Date.now();
      ui.mcqTimeLeft = Math.max(0, Math.floor((existingDraft.deadlineMs - Date.now()) / 1000));
      ui.lastDraftSavedAt = existingDraft.savedAtMs || Date.now();
      if (autoStartTimer || Object.keys(ui.mcqAnswers).length || Object.keys(ui.mockTfAnswers).length || Object.keys(ui.mockSaAnswers).length) {
        ensureExamTimerStarted();
      }
    } else {
      ui.mcqAnswers = {};
      ui.mockTfAnswers = {};
      ui.mockSaAnswers = {};
      ui.mcqSubmitted = false;
      ui.mcqStartTime = Date.now();
      ui.mcqTimeLeft = durSec;
      ui.lastDraftSavedAt = null;
      if (window.GeoV2Core) {
        const draft = window.GeoV2Core.startOrResumeDraft({
          studentId: stuId,
          examKey: exKey,
          examVersion: exam.version || 1,
          durationSec: durSec,
          frozenSnapshot: { title: exam.title, p1: ui.mcqList.length, p2: ui.mockTfList.length, p3: ui.mockSaList.length }
        });
        ui.activeAttemptId = draft.attemptId;
      }
      if (autoStartTimer) {
        ensureExamTimerStarted();
      }
    }
    renderMcqWorkspace();
  }

  function startMcqSession(fullMock, autoStartTimer = true) {
    stopMcqTimer();
    resetExamViolationState();
    ui.activeCustomExam = null;
    ui.isFullMock = Boolean(fullMock || $('#mcqGradeFilter').value === 'mock');
    ui.mcqAnswers = {};
    ui.mockTfAnswers = {};
    ui.mockSaAnswers = {};
    ui.mcqSubmitted = false;
    ui.mcqStartTime = Date.now();

    if (ui.isFullMock) {
      const custom12 = (Store.getState().customExams || []).find((ex) => String(ex.grade || '12') === '12') || (Store.getState().customExams || [])[0];
      if (custom12) {
        startCustomWordExam(custom12, autoStartTimer);
        return;
      }
      ui.mcqMode = 'exam';
      updateMcqModeBtns();
      ui.mcqList = getAllMcqQuestions().slice(0, 18); // 18 câu × 0.25đ = 4.5đ
      ui.mockTfList = getAllTfQuestions().slice(0, 4); // 4 câu × 1.0đ = 4.0đ
      ui.mockSaList = getAllSaQuestions().slice(0, 6); // 6 câu × 0.25đ = 1.5đ
      ui.mcqTimeLeft = EXAM_DURATION_SEC; // 35 phút mỗi đề
      if (autoStartTimer) {
        ensureExamTimerStarted();
      }
    } else {
      const grade = $('#mcqGradeFilter').value;
      const topic = $('#mcqTopicFilter').value;
      const level = $('#mcqLevelFilter').value;
      ui.mcqList = getAllMcqQuestions().filter((q) => {
        if (grade !== 'all' && q.grade !== grade) return false;
        if (topic !== 'all' && q.topic !== topic) return false;
        if (level !== 'all' && q.level !== level) return false;
        return true;
      });
      if (ui.mcqMode === 'exam' && ui.mcqList.length && autoStartTimer) {
        ui.mcqTimeLeft = EXAM_DURATION_SEC; // 35 phút mỗi đề
        ensureExamTimerStarted();
      }
    }
    renderMcqWorkspace();
  }

  function levelClass(lv) {
    if (lv === 'Nhận biết') return 'pill-level-nb';
    if (lv === 'Thông hiểu') return 'pill-level-th';
    return 'pill-level-vd';
  }

  function recordTopicStat(topic, isCorrect) {
    const st = Store.getState();
    if (!st.topicStats[topic]) st.topicStats[topic] = { correct: 0, total: 0 };
    st.topicStats[topic].total += 1;
    if (isCorrect) st.topicStats[topic].correct += 1;
    Store.save();
  }

  // ==================== BẢNG ĐIỂM SINH ĐỘNG SAU KHI NỘP BÀI ====================
  let activeScoreRetryFn = null;

  function openScoreCelebrationModal(opts) {
    const modal = $('#scoreCelebrationModal');
    const body = $('#scorePopupBody');
    const confettiLayer = $('#scoreConfettiLayer');
    if (!modal || !body) return;

    const scoreOn10 = Math.max(0, Math.min(10, Number(opts.scoreOn10) || 0));
    const pct = Math.round((scoreOn10 / 10) * 100);
    const cur = Store.getCurrentStudent();
    const st = Store.getState();
    const studentLabel = st.role === 'teacher' ? 'Cô Trâm (Xem thử bài thi)' : `${cur.name} · Lớp ${cur.className}`;

    // Nếu Giáo viên cài đặt "Học sinh được xem điểm: KHÔNG" -> tuyệt đối KHÔNG lộ điểm số, số câu đúng/sai hay chi tiết từng phần!
    if (opts.hideScore) {
      if (confettiLayer) confettiLayer.innerHTML = '';
      const vioHtml =
        Number(opts.violationCount || 0) > 0
          ? `<div style="margin-top:10px;padding:10px 12px;border-radius:11px;background:#fef2f2;border:1.5px solid #fca5a5;color:#991b1b;font-size:0.84rem;font-weight:700;">
               🚨 Hệ thống ghi nhận ${opts.violationCount} lần vi phạm quy chế thi và đã gửi biên bản trực tiếp về Giáo viên (Cô Trâm).
             </div>`
          : '';
      body.innerHTML = `
        <div class="score-popup-hero" style="background:linear-gradient(135deg,#0f766e 0%,#0d9488 55%,#14b8a6 100%);padding:26px 20px 22px;">
          <div class="score-stage-foreground">
            <span class="score-popup-eyebrow">✅ ĐÃ GHI NHẬN BÀI LÀM</span>
            <h3 class="score-popup-title" style="margin:6px 0 6px;">Nộp bài thành công!</h3>
            <p style="margin:0;opacity:0.92;font-size:0.88rem;">${esc(opts.examTitle || 'Bài kiểm tra Địa lí')}</p>
          </div>
        </div>
        <div class="score-popup-content">
          <div class="score-student-strip">
            <span>🎓 <strong>${esc(studentLabel)}</strong></span>
            <span class="pill-soft grade-pill-10">🔒 Gửi về Sổ điểm GV</span>
          </div>
          <div class="score-stats-4grid" style="grid-template-columns:repeat(2,minmax(0,1fr));">
            <div class="score-stat-tile st-time">
              <small>Thời gian làm bài</small>
              <strong>${formatTime(opts.elapsedSec || 0)}</strong>
            </div>
            <div class="score-stat-tile st-right">
              <small>Trạng thái nộp bài</small>
              <strong>Đã lưu thành công</strong>
            </div>
          </div>
          <div style="margin-top:10px;padding:12px 14px;border-radius:12px;background:#f0fdf4;border:1.5px solid #bbf7d0;color:#166534;font-size:0.86rem;line-height:1.5;">
            <strong>🔒 Điểm số đang được ẩn theo cài đặt của Giáo viên.</strong><br/>
            Bài làm của em đã được chấm tự động và gửi thẳng về <strong>Sổ điểm của Cô Trâm</strong>. Em không cần thao tác gì thêm.
          </div>
          ${vioHtml}
          <div class="score-popup-actions" style="margin-top:14px;">
            <button class="btn btn-primary btn-full-span" id="scoreReviewAnswersBtn" type="button">✅ Đã hiểu — Đóng thông báo</button>
            ${opts.canRetry ? '<button class="btn btn-outline btn-full-span" id="scoreRetryExamBtn" type="button">↺ Làm lại đề này</button>' : ''}
          </div>
        </div>`;
      modal.classList.remove('hidden');
      $('#scoreReviewAnswersBtn', body)?.addEventListener('click', () => {
        modal.classList.add('hidden');
      });
      $('#scoreRetryExamBtn', body)?.addEventListener('click', () => {
        modal.classList.add('hidden');
        if (typeof opts.onRetry === 'function') opts.onRetry();
      });
      return;
    }

    let tier = 'try';
    let rankLabel = 'Cần cố gắng thêm';
    let headline = '💪 Cố lên nào, em làm được!';
    let bakhiBadgeHtml = '';
    let cheerMsg = 'Đừng nản chí nhé! Em hãy xem kỹ phần giải thích chi tiết từng câu, ôn lại mục Lý thuyết rồi thử sức lại ngay để tăng điểm vượt bậc!';
    let cheerIco = '📚';
    let starCount = scoreOn10 >= 3 ? 2 : scoreOn10 > 0 ? 1 : 0;
    let showConfetti = false;
    // Hình minh họa sinh động: Sách Địa lí + Bóng đèn ý tưởng cổ vũ
    let trophySvg = `
      <svg viewBox="0 0 96 96" fill="none" xmlns="http://www.w3.org/2000/svg">
        <circle cx="48" cy="48" r="42" fill="rgba(255,255,255,0.14)"/>
        <path d="M18 36c0-4 3-7 7-7h20v40H25c-4 0-7 2-7 5V36Z" fill="#EDE9FE" stroke="#FFFFFF" stroke-width="2.6" stroke-linejoin="round"/>
        <path d="M78 36c0-4-3-7-7-7H51v40h20c4 0 7 2 7 5V36Z" fill="#FFFFFF" stroke="#DDD6FE" stroke-width="2.6" stroke-linejoin="round"/>
        <path d="M26 42h12M26 50h12M26 58h9M58 42h12M58 50h12M58 58h9" stroke="#7C3AED" stroke-width="2.6" stroke-linecap="round"/>
        <circle cx="48" cy="22" r="11" fill="#FDE047" stroke="#FFFFFF" stroke-width="2.5"/>
        <path d="M44 33h8v4a4 4 0 0 1-8 0v-4Z" fill="#F59E0B"/>
        <path d="M48 6v4M32 14l3 2M64 14l-3 2" stroke="#FEF08A" stroke-width="2.6" stroke-linecap="round"/>
        <path d="M48 16v8M44 20h8" stroke="#B45309" stroke-width="2.4" stroke-linecap="round"/>
      </svg>`;

    if (scoreOn10 >= 9.0) {
      tier = 'excellent';
      rankLabel = '🔥 Siêu đỉnh · 9–10 điểm';
      headline = '🏆 Xuất sắc tuyệt đối!';
      bakhiBadgeHtml = `<div class="score-bakhi-ribbon">🔥 Bá khí quá! 👑</div>`;
      cheerMsg = 'Bá khí quá! Em làm chủ kiến thức Địa lí như một thủ khoa thực thụ! Giữ vững phong độ rực rỡ này cho kỳ thi TN THPT nhé!';
      cheerIco = '🔥';
      starCount = 5;
      showConfetti = true;
      // Cúp Vô Địch Vàng 3D sang trọng lấp lánh kèm vòng nguyệt quế & kim cương tỏa sáng (9-10đ)
      trophySvg = `
        <svg viewBox="0 0 120 120" fill="none" xmlns="http://www.w3.org/2000/svg">
          <defs>
            <linearGradient id="cupGoldMain" x1="28" y1="18" x2="92" y2="86" gradientUnits="userSpaceOnUse">
              <stop offset="0%" stop-color="#FFFBEB"/>
              <stop offset="22%" stop-color="#FDE047"/>
              <stop offset="55%" stop-color="#F59E0B"/>
              <stop offset="85%" stop-color="#B45309"/>
              <stop offset="100%" stop-color="#FEF08A"/>
            </linearGradient>
            <linearGradient id="cupGoldRim" x1="25" y1="20" x2="95" y2="20" gradientUnits="userSpaceOnUse">
              <stop offset="0%" stop-color="#D97706"/>
              <stop offset="35%" stop-color="#FFFBEB"/>
              <stop offset="65%" stop-color="#FDE047"/>
              <stop offset="100%" stop-color="#B45309"/>
            </linearGradient>
            <linearGradient id="cupBase" x1="36" y1="88" x2="84" y2="112" gradientUnits="userSpaceOnUse">
              <stop offset="0%" stop-color="#7C2D12"/>
              <stop offset="50%" stop-color="#451A03"/>
              <stop offset="100%" stop-color="#78350F"/>
            </linearGradient>
            <linearGradient id="cupLaurel" x1="12" y1="30" x2="108" y2="95" gradientUnits="userSpaceOnUse">
              <stop offset="0%" stop-color="#FEF08A"/>
              <stop offset="100%" stop-color="#EAB308"/>
            </linearGradient>
          </defs>

          <!-- Vòng nguyệt quế vàng ôm 2 bên cúp -->
          <path d="M27 84 C14 70 13 46 25 28" stroke="url(#cupLaurel)" stroke-width="2.6" stroke-linecap="round" fill="none"/>
          <path d="M93 84 C106 70 107 46 95 28" stroke="url(#cupLaurel)" stroke-width="2.6" stroke-linecap="round" fill="none"/>
          <ellipse cx="19" cy="40" rx="5.5" ry="2.6" transform="rotate(-35 19 40)" fill="#FDE047"/>
          <ellipse cx="16" cy="54" rx="5.8" ry="2.6" transform="rotate(-12 16 54)" fill="#FACC15"/>
          <ellipse cx="18" cy="68" rx="5.5" ry="2.6" transform="rotate(15 18 68)" fill="#FDE047"/>
          <ellipse cx="25" cy="80" rx="5.2" ry="2.4" transform="rotate(38 25 80)" fill="#EAB308"/>
          <ellipse cx="101" cy="40" rx="5.5" ry="2.6" transform="rotate(35 101 40)" fill="#FDE047"/>
          <ellipse cx="104" cy="54" rx="5.8" ry="2.6" transform="rotate(12 104 54)" fill="#FACC15"/>
          <ellipse cx="102" cy="68" rx="5.5" ry="2.6" transform="rotate(-15 102 68)" fill="#FDE047"/>
          <ellipse cx="95" cy="80" rx="5.2" ry="2.4" transform="rotate(-38 95 80)" fill="#EAB308"/>

          <!-- Tay cầm uốn lượn đối xứng kiểu Cúp vô địch -->
          <path d="M35 30 C19 30 18 52 29 60 C34 64 40 62 43 58" stroke="url(#cupGoldRim)" stroke-width="5.2" stroke-linecap="round" fill="none"/>
          <path d="M85 30 C101 30 102 52 91 60 C86 64 80 62 77 58" stroke="url(#cupGoldRim)" stroke-width="5.2" stroke-linecap="round" fill="none"/>

          <!-- Thân cúp vàng kim loại 3D mượt mà -->
          <path d="M32 23 H88 L85 48 C83 66 72 76 60 77 C48 76 37 66 35 48 L32 23 Z" fill="url(#cupGoldMain)" stroke="#FFFBEB" stroke-width="1.8" stroke-linejoin="round"/>
          <!-- Vành miệng cúp ánh sáng -->
          <rect x="29" y="19" width="62" height="7" rx="3.5" fill="url(#cupGoldRim)" stroke="#FFFBEB" stroke-width="1.4"/>
          <!-- Vệt bóng sáng lấp lánh dọc thân cúp -->
          <path d="M40 29 C41 46 44 60 51 69" stroke="#FFFFFF" stroke-opacity="0.72" stroke-width="4.2" stroke-linecap="round"/>
          <path d="M47 30 C48 42 50 53 54 61" stroke="#FFFFFF" stroke-opacity="0.38" stroke-width="2" stroke-linecap="round"/>

          <!-- Huy hiệu Ngôi sao vương giả nổi giữa thân cúp -->
          <path d="M60 35 L64.2 43.6 L73.7 45 L66.8 51.7 L68.4 61.1 L60 56.6 L51.6 61.1 L53.2 51.7 L46.3 45 L55.8 43.6 Z" fill="#FFFBEB" stroke="#B45309" stroke-width="1.6" stroke-linejoin="round"/>
          <path d="M60 39 L62.6 44.5 L68.6 45.4 L64.3 49.6 L65.3 55.6 L60 52.8 L54.7 55.6 L55.7 49.6 L51.4 45.4 L57.4 44.5 Z" fill="#F59E0B"/>

          <!-- Cổ cúp điêu khắc + đế cúp sang trọng kèm bảng vàng -->
          <path d="M53 76 H67 L65 89 H55 Z" fill="url(#cupGoldRim)" stroke="#B45309" stroke-width="1.2"/>
          <ellipse cx="60" cy="89" rx="14" ry="4" fill="#FDE047" stroke="#B45309" stroke-width="1.3"/>
          <path d="M42 92 H78 L83 108 H37 Z" fill="url(#cupBase)" stroke="#FACC15" stroke-width="1.8" stroke-linejoin="round"/>
          <rect x="33" y="106" width="54" height="6" rx="3" fill="url(#cupGoldRim)"/>
          <rect x="49" y="96" width="22" height="7" rx="2" fill="#FEF08A" stroke="#B45309" stroke-width="1"/>
          <path d="M53 99.5 H67" stroke="#92400E" stroke-width="1.6" stroke-linecap="round"/>

          <!-- Sao kim cương lấp lánh quanh cúp -->
          <path class="score-stage-twinkle" d="M24 14 L26 20 L32 22 L26 24 L24 30 L22 24 L16 22 L22 20 Z" fill="#FFFFFF"/>
          <path class="score-stage-twinkle d2" d="M97 12 L99 17 L104 19 L99 21 L97 26 L95 21 L90 19 L95 17 Z" fill="#FEF08A"/>
          <path class="score-stage-twinkle d3" d="M60 4 L61.6 8.5 L66 10 L61.6 11.5 L60 16 L58.4 11.5 L54 10 L58.4 8.5 Z" fill="#FFFFFF"/>
          <circle cx="96" cy="92" r="2.6" fill="#FEF08A"/>
          <circle cx="23" cy="94" r="2.2" fill="#FFFFFF"/>
        </svg>`;
    } else if (scoreOn10 >= 8.0) {
      tier = 'excellent';
      rankLabel = '🌟 Xuất sắc · Rất đỉnh';
      headline = '🎉 Xuất sắc tuyệt vời!';
      cheerMsg = 'Tuyệt vời! Em nắm rất chắc kiến thức Địa lí. Chỉ cần thêm chút bứt phá nữa là chạm mốc 9–10 điểm siêu đỉnh nhé!';
      cheerIco = '🌟';
      starCount = 5;
      showConfetti = true;
      // Hình minh họa sinh động 8-8.9đ: Tên lửa chinh phục đỉnh cao & sao vàng
      trophySvg = `
        <svg viewBox="0 0 96 96" fill="none" xmlns="http://www.w3.org/2000/svg">
          <circle cx="48" cy="48" r="40" fill="rgba(255,255,255,0.16)"/>
          <path d="M58 14c12 1 18 7 19 19-8 14-20 26-34 34L26 50c8-14 20-26 32-36Z" fill="#FFFFFF" stroke="#16653E" stroke-width="2.6" stroke-linejoin="round"/>
          <path d="M58 14c12 1 18 7 19 19l-14-5-5-14Z" fill="#EF4444"/>
          <circle cx="53" cy="39" r="8" fill="#38BDF8" stroke="#16653E" stroke-width="2.4"/>
          <path d="M26 50l-11 4 8-16M43 67l-4 11 16-8" fill="#FACC15" stroke="#B45309" stroke-width="2.2" stroke-linejoin="round"/>
          <path d="M25 65c-7 4-11 12-11 16 4 0 12-4 16-11l-5-5Z" fill="#FB923C" stroke="#FEF08A" stroke-width="2"/>
          <path d="M24 22l2 4.2 4.6.7-3.3 3.2.8 4.6-4.1-2.1-4.1 2.1.8-4.6-3.3-3.2 4.6-.7 2-4.2Z" fill="#FDE047"/>
          <circle cx="76" cy="68" r="4" fill="#FDE047"/>
        </svg>`;
    } else if (scoreOn10 >= 6.5) {
      tier = 'good';
      rankLabel = 'Khá giỏi · Rất tốt';
      headline = '👏 Làm bài rất tốt!';
      cheerMsg = 'Kết quả rất đáng khen! Chỉ cần rà soát thêm vài câu chưa đúng trong phần giải thích chi tiết là em sẽ bứt phá lên mốc 9–10 điểm!';
      cheerIco = '🚀';
      starCount = 4;
      showConfetti = true;
      // Hình minh họa sinh động 6.5-7.9đ: Huy chương vàng lấp lánh + Đỉnh núi cắm cờ
      trophySvg = `
        <svg viewBox="0 0 96 96" fill="none" xmlns="http://www.w3.org/2000/svg">
          <circle cx="48" cy="48" r="40" fill="rgba(255,255,255,0.16)"/>
          <path d="M30 14h36l-7 25H37L30 14Z" fill="#93C5FD" stroke="#FFFFFF" stroke-width="2.6" stroke-linejoin="round"/>
          <path d="M42 14h12l-3 25h-6l-3-25Z" fill="#EF4444"/>
          <circle cx="48" cy="58" r="23" fill="#FACC15" stroke="#FFFFFF" stroke-width="3"/>
          <circle cx="48" cy="58" r="17" fill="#FEF08A" stroke="#D97706" stroke-width="1.8"/>
          <path d="M48 45l3.9 7.9 8.7 1.3-6.3 6.1 1.5 8.7L48 64.9 40.2 69l1.5-8.7-6.3-6.1 8.7-1.3L48 45Z" fill="#EA580C"/>
          <circle cx="76" cy="28" r="4" fill="#FDE047"/>
          <circle cx="20" cy="34" r="3" fill="#FEF08A"/>
        </svg>`;
    } else if (scoreOn10 >= 5.0) {
      tier = 'pass';
      rankLabel = 'Đạt yêu cầu';
      headline = '👍 Hoàn thành bài tốt!';
      cheerMsg = 'Em đã nắm được kiến thức cơ bản! Hãy xem ngay giải thích các câu còn nhầm lẫn để lần làm lại đạt điểm thật cao nhé!';
      cheerIco = '🧭';
      starCount = 3;
      showConfetti = false;
      // Hình minh họa sinh động 5-6.4đ: Bản đồ Atlat + La bàn định hướng
      trophySvg = `
        <svg viewBox="0 0 96 96" fill="none" xmlns="http://www.w3.org/2000/svg">
          <circle cx="48" cy="48" r="40" fill="rgba(255,255,255,0.16)"/>
          <polygon points="14,30 36,22 60,31 82,23 82,70 60,78 36,69 14,77" fill="#FEF3C7" stroke="#FFFFFF" stroke-width="2.6" stroke-linejoin="round"/>
          <path d="M36 22v47M60 31v47" stroke="#D97706" stroke-width="2.2"/>
          <circle cx="52" cy="49" r="17" fill="#FFFFFF" stroke="#B45309" stroke-width="2.8"/>
          <polygon points="52,36 57,49 52,62 47,49" fill="#EA580C"/>
          <polygon points="52,36 57,49 47,49" fill="#EF4444"/>
          <circle cx="52" cy="49" r="3.2" fill="#FFFFFF" stroke="#7C2D12" stroke-width="1.5"/>
        </svg>`;
    }

    const r = 52;
    const circ = 2 * Math.PI * r;
    const targetOffset = circ * (1 - pct / 100);

    const starSvg = (lit, i) => `
      <svg class="score-star ${lit ? 'lit' : ''}" style="--st-delay:${(0.18 + i * 0.1).toFixed(2)}s;" viewBox="0 0 24 24" fill="${lit ? '#FDE047' : 'rgba(255,255,255,0.4)'}">
        <path d="M12 2l2.9 6 6.6.9-4.8 4.6 1.2 6.5L12 16.9 6.1 20l1.2-6.5L2.5 8.9 9.1 8 12 2Z"/>
      </svg>`;

    const breakdownHtml =
      Array.isArray(opts.parts) && opts.parts.length
        ? `<div class="score-breakdown-box">
            ${opts.parts
              .map((p, idx) => {
                const pPct = p.max ? Math.min(100, Math.round((p.score / p.max) * 100)) : 0;
                return `
                  <div class="score-breakdown-row">
                    <div class="score-bd-meta">
                      <span>${esc(p.label)}</span>
                      <span>${p.score.toFixed(2)} / ${p.max.toFixed(2)} đ</span>
                    </div>
                    <div class="score-bd-track">
                      <div class="score-bd-fill p${(idx % 3) + 1}" data-target-w="${pPct}%" style="width:0%;"></div>
                    </div>
                  </div>`;
              })
              .join('')}
          </div>`
        : `<div class="score-breakdown-box">
            <div class="score-breakdown-row">
              <div class="score-bd-meta">
                <span>🎯 Độ chính xác bài làm</span>
                <span>${pct}% (${esc(opts.rightLabel)})</span>
              </div>
              <div class="score-bd-track">
                <div class="score-bd-fill p1" data-target-w="${pct}%" style="width:0%;"></div>
              </div>
            </div>
          </div>`;

    const violationHtml =
      opts.violationCount > 0
        ? `<div class="score-vio-warning">🚨 Ghi nhận ${opts.violationCount} lần rời trang thi / chuyển tab — Biên bản đã tự động gửi về Giáo viên (Cô Trâm).</div>`
        : '';

    activeScoreRetryFn = typeof opts.onRetry === 'function' ? opts.onRetry : null;

    // Hình nền sân khấu LONG LANH rực rỡ: rèm nhung xếp nếp, dây đèn lấp lánh, 5 luồng đèn spotlight, sao kim cương & bục sàn LED phát sáng
    const curtainMain = scoreOn10 >= 9.0 ? '#991B1B' : tier === 'excellent' ? '#115E3B' : tier === 'good' ? '#1E3A8A' : tier === 'pass' ? '#9A3412' : '#4C1D95';
    const curtainDark = scoreOn10 >= 9.0 ? '#5C0B0B' : tier === 'excellent' ? '#083320' : tier === 'good' ? '#112152' : tier === 'pass' ? '#5A1B06' : '#2A0D5E';
    const curtainHighlight = scoreOn10 >= 9.0 ? '#DC2626' : tier === 'excellent' ? '#1E8E5A' : tier === 'good' ? '#2563EB' : tier === 'pass' ? '#C2410C' : '#6D28D9';
    const stageBackdropSvg = `
      <div class="score-stage-backdrop" aria-hidden="true">
        <svg viewBox="0 0 540 360" preserveAspectRatio="none" xmlns="http://www.w3.org/2000/svg">
          <defs>
            <linearGradient id="sbBeamGold" x1="0" y1="0" x2="0.35" y2="1">
              <stop offset="0%" stop-color="#FFFBEB" stop-opacity="0.7"/>
              <stop offset="45%" stop-color="#FDE047" stop-opacity="0.28"/>
              <stop offset="100%" stop-color="#FDE047" stop-opacity="0"/>
            </linearGradient>
            <linearGradient id="sbBeamAqua" x1="0.5" y1="0" x2="0.5" y2="1">
              <stop offset="0%" stop-color="#FFFFFF" stop-opacity="0.55"/>
              <stop offset="55%" stop-color="#A7F3D0" stop-opacity="0.22"/>
              <stop offset="100%" stop-color="#FEF08A" stop-opacity="0"/>
            </linearGradient>
            <radialGradient id="sbCenterAura" cx="50%" cy="46%" r="48%">
              <stop offset="0%" stop-color="#FEF08A" stop-opacity="0.34"/>
              <stop offset="55%" stop-color="#34D399" stop-opacity="0.1"/>
              <stop offset="100%" stop-color="#000000" stop-opacity="0"/>
            </radialGradient>
            <radialGradient id="sbFloorGlow" cx="50%" cy="50%" r="50%">
              <stop offset="0%" stop-color="#FFFBEB" stop-opacity="0.88"/>
              <stop offset="42%" stop-color="#FDE047" stop-opacity="0.42"/>
              <stop offset="100%" stop-color="#FACC15" stop-opacity="0"/>
            </radialGradient>
            <linearGradient id="sbDeck" x1="0" y1="0" x2="0" y2="1">
              <stop offset="0%" stop-color="#1E293B" stop-opacity="0.9"/>
              <stop offset="100%" stop-color="#060B14" stop-opacity="0.98"/>
            </linearGradient>
          </defs>

          <!-- Hào quang sân khấu trung tâm -->
          <rect x="0" y="0" width="540" height="360" fill="url(#sbCenterAura)"/>

          <!-- 5 Luồng đèn spotlight rực rỡ quét chéo & hội tụ -->
          <polygon class="score-stage-beam-left" points="80,0 124,0 375,335 165,335" fill="url(#sbBeamGold)"/>
          <polygon class="score-stage-beam-right" points="416,0 460,0 375,335 165,335" fill="url(#sbBeamGold)"/>
          <polygon class="score-stage-beam-left" points="165,0 198,0 320,335 215,335" fill="url(#sbBeamAqua)"/>
          <polygon class="score-stage-beam-right" points="342,0 375,0 325,335 220,335" fill="url(#sbBeamAqua)"/>
          <polygon points="246,0 294,0 410,335 130,335" fill="url(#sbBeamAqua)"/>

          <!-- Mưa ánh sáng bokeh & ngôi sao 4 cánh lấp lánh lung linh khắp sân khấu -->
          <circle cx="132" cy="82" r="7" fill="#FEF08A" fill-opacity="0.24"/>
          <circle cx="132" cy="82" r="3" fill="#FFFBEB" fill-opacity="0.85"/>
          <circle cx="412" cy="74" r="8" fill="#FDE047" fill-opacity="0.24"/>
          <circle cx="412" cy="74" r="3.2" fill="#FFFBEB" fill-opacity="0.85"/>
          <circle cx="164" cy="192" r="6" fill="#A7F3D0" fill-opacity="0.26"/>
          <circle cx="382" cy="182" r="7" fill="#FEF08A" fill-opacity="0.26"/>
          <circle cx="116" cy="248" r="5" fill="#FDE047" fill-opacity="0.32"/>
          <circle cx="426" cy="244" r="5.5" fill="#FFFBEB" fill-opacity="0.35"/>
          <circle cx="204" cy="122" r="3" fill="#FFFFFF" fill-opacity="0.7"/>
          <circle cx="340" cy="116" r="3" fill="#FEF08A" fill-opacity="0.75"/>

          <!-- Các ngôi sao kim cương 4 cánh nhấp nháy long lanh -->
          <path class="score-stage-twinkle" d="M118,128 L121,137 L130,140 L121,143 L118,152 L115,143 L106,140 L115,137 Z" fill="#FFFBEB"/>
          <path class="score-stage-twinkle d2" d="M424,124 L427,133 L436,136 L427,139 L424,148 L421,139 L412,136 L421,133 Z" fill="#FEF08A"/>
          <path class="score-stage-twinkle d3" d="M150,250 L152,256 L158,258 L152,260 L150,266 L148,260 L142,258 L148,256 Z" fill="#FDE047"/>
          <path class="score-stage-twinkle" d="M396,246 L398,252 L404,254 L398,256 L396,262 L394,256 L388,254 L394,252 Z" fill="#FFFFFF"/>
          <path class="score-stage-twinkle d2" d="M196,64 L198,69 L203,71 L198,73 L196,78 L194,73 L189,71 L194,69 Z" fill="#FEF08A"/>
          <path class="score-stage-twinkle d3" d="M348,60 L350,65 L355,67 L350,69 L348,74 L346,69 L341,67 L346,65 Z" fill="#FFFFFF"/>

          <!-- Mặt sàn sân khấu LED đa vòng phát sáng lung linh -->
          <ellipse cx="270" cy="336" rx="292" ry="56" fill="url(#sbDeck)"/>
          <ellipse cx="270" cy="324" rx="268" ry="33" fill="none" stroke="#FDE047" stroke-opacity="0.72" stroke-width="2.8"/>
          <ellipse cx="270" cy="316" rx="212" ry="25" fill="none" stroke="#FFFBEB" stroke-opacity="0.35" stroke-width="1.6"/>
          <ellipse cx="270" cy="312" rx="176" ry="26" fill="url(#sbFloorGlow)"/>

          <!-- Dãy bóng đèn chân sân khấu (footlights) phát hào quang -->
          <circle cx="116" cy="338" r="7" fill="#FDE047" fill-opacity="0.28"/><circle cx="116" cy="338" r="3.4" fill="#FFFBEB"/>
          <circle cx="168" cy="346" r="7.5" fill="#FDE047" fill-opacity="0.32"/><circle cx="168" cy="346" r="3.8" fill="#FEF08A"/>
          <circle cx="220" cy="350" r="8" fill="#FDE047" fill-opacity="0.35"/><circle cx="220" cy="350" r="4" fill="#FFFBEB"/>
          <circle cx="270" cy="352" r="8.5" fill="#FDE047" fill-opacity="0.4"/><circle cx="270" cy="352" r="4.2" fill="#FFFFFF"/>
          <circle cx="320" cy="350" r="8" fill="#FDE047" fill-opacity="0.35"/><circle cx="320" cy="350" r="4" fill="#FFFBEB"/>
          <circle cx="372" cy="346" r="7.5" fill="#FDE047" fill-opacity="0.32"/><circle cx="372" cy="346" r="3.8" fill="#FEF08A"/>
          <circle cx="424" cy="338" r="7" fill="#FDE047" fill-opacity="0.28"/><circle cx="424" cy="338" r="3.4" fill="#FFFBEB"/>

          <!-- Rèm nhung sân khấu xếp nếp vén 2 bên + ánh highlight + dây tua vàng -->
          <path d="M0,0 L114,0 C86,82 70,148 52,226 C35,280 18,320 0,360 Z" fill="${curtainMain}"/>
          <path d="M0,0 L86,0 C66,80 54,148 39,226 C26,280 13,320 0,360 Z" fill="${curtainHighlight}" fill-opacity="0.32"/>
          <path d="M0,0 L64,0 C48,84 38,154 24,234 C14,284 7,322 0,360 Z" fill="${curtainDark}" fill-opacity="0.72"/>
          <path d="M540,0 L426,0 C454,82 470,148 488,226 C505,280 522,320 540,360 Z" fill="${curtainMain}"/>
          <path d="M540,0 L454,0 C474,80 486,148 501,226 C514,280 527,320 540,360 Z" fill="${curtainHighlight}" fill-opacity="0.32"/>
          <path d="M540,0 L476,0 C492,84 502,154 516,234 C526,284 533,322 540,360 Z" fill="${curtainDark}" fill-opacity="0.72"/>
          <!-- Viền dây tua vàng ánh kim vén rèm -->
          <path d="M16,208 Q42,220 54,206" stroke="#FEF08A" stroke-width="5" stroke-linecap="round" fill="none"/>
          <path d="M524,208 Q498,220 486,206" stroke="#FEF08A" stroke-width="5" stroke-linecap="round" fill="none"/>
          <circle cx="54" cy="208" r="4.5" fill="#FACC15"/>
          <circle cx="486" cy="208" r="4.5" fill="#FACC15"/>

          <!-- Rèm lượn sóng trên đỉnh + dây đèn led vàng long lanh -->
          <path d="M0,0 H540 V20 Q472,38 405,20 Q338,38 270,20 Q202,38 135,20 Q68,38 0,20 Z" fill="${curtainDark}"/>
          <path d="M0,20 Q68,38 135,20 Q202,38 270,20 Q338,38 405,20 Q472,38 540,20" fill="none" stroke="#FDE047" stroke-opacity="0.7" stroke-width="2"/>
          <circle cx="68" cy="28" r="6" fill="#FDE047" fill-opacity="0.35"/><circle cx="68" cy="28" r="3" fill="#FFFBEB"/>
          <circle cx="135" cy="19" r="6" fill="#FDE047" fill-opacity="0.35"/><circle cx="135" cy="19" r="3" fill="#FFFFFF"/>
          <circle cx="202" cy="28" r="6" fill="#FDE047" fill-opacity="0.35"/><circle cx="202" cy="28" r="3" fill="#FFFBEB"/>
          <circle cx="270" cy="18" r="7" fill="#FDE047" fill-opacity="0.45"/><circle cx="270" cy="18" r="3.6" fill="#FFFFFF"/>
          <circle cx="338" cy="28" r="6" fill="#FDE047" fill-opacity="0.35"/><circle cx="338" cy="28" r="3" fill="#FFFBEB"/>
          <circle cx="405" cy="19" r="6" fill="#FDE047" fill-opacity="0.35"/><circle cx="405" cy="19" r="3" fill="#FFFFFF"/>
          <circle cx="472" cy="28" r="6" fill="#FDE047" fill-opacity="0.35"/><circle cx="472" cy="28" r="3" fill="#FFFBEB"/>
        </svg>
      </div>`;

    body.innerHTML = `
      <div class="score-popup-hero tier-${tier}">
        ${stageBackdropSvg}
        <div class="score-stage-foreground">
          <span class="score-popup-eyebrow">⚔️ CHIẾN BINH ĐỊA LÍ</span>
          <h3 class="score-popup-title">${headline}</h3>
          ${bakhiBadgeHtml}

          <div class="score-gauge-stage">
            <div class="score-trophy-orb" aria-hidden="true">${trophySvg}</div>
            <div class="score-ring-box">
              <svg viewBox="0 0 128 128" aria-hidden="true">
                <circle cx="64" cy="64" r="${r}" fill="none" stroke="rgba(255,255,255,0.24)" stroke-width="10"/>
                <circle class="score-ring-arc" id="scoreRingArc" cx="64" cy="64" r="${r}" fill="none" stroke="#FDE047" stroke-width="10" stroke-linecap="round"
                  stroke-dasharray="${circ.toFixed(1)}" stroke-dashoffset="${circ.toFixed(1)}"/>
              </svg>
              <div class="score-ring-center">
                <span class="score-ring-num" id="scoreAnimatedNum">0.0</span>
                <span class="score-ring-den">/ 10 điểm</span>
              </div>
            </div>
          </div>

          <div class="score-stars-row" aria-label="${starCount} trên 5 sao">
            ${[0, 1, 2, 3, 4].map((i) => starSvg(i < starCount, i)).join('')}
          </div>
        </div>
      </div>

      <div class="score-popup-content">
        <div class="score-student-strip">
          <span>🎓 <strong>${esc(studentLabel)}</strong></span>
          <span class="score-rank-badge tier-${tier}">${rankLabel}</span>
        </div>

        <div class="score-stats-4grid">
          <div class="score-stat-tile st-right">
            <span class="score-stat-ico" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M8.5 12.5l2.5 2.5 4.8-5"/></svg></span>
            <small>Đạt / Đúng</small>
            <strong>${esc(opts.rightLabel)}</strong>
          </div>
          <div class="score-stat-tile st-wrong">
            <span class="score-stat-ico" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M9.5 9.5l5 5M14.5 9.5l-5 5"/></svg></span>
            <small>Chưa đúng</small>
            <strong>${esc(opts.wrongLabel)}</strong>
          </div>
          <div class="score-stat-tile st-time">
            <span class="score-stat-ico" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="13" r="8"/><path d="M12 9v4l2.5 1.8M9 2h6"/></svg></span>
            <small>Thời gian</small>
            <strong>${formatTime(opts.elapsedSec || 0)}</strong>
          </div>
          <div class="score-stat-tile st-bonus">
            <span class="score-stat-ico" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"><polygon points="12 2 15.1 8.3 22 9.3 17 14.1 18.2 21 12 17.7 5.8 21 7 14.1 2 9.3 8.9 8.3 12 2"/></svg></span>
            <small>Thưởng BXH</small>
            <strong>+${opts.earned || 0}đ${opts.completedOnTime ? ' ⚡' : ''}</strong>
          </div>
        </div>

        ${breakdownHtml}
        ${violationHtml}

        <div class="score-cheer-box">
          <span class="score-cheer-ico">${cheerIco}</span>
          <span>${cheerMsg}</span>
        </div>

        <div class="score-popup-actions">
          <button class="btn btn-primary btn-full-span" id="scoreReviewAnswersBtn" type="button">🔍 Xem chi tiết bài làm &amp; lời giải</button>
          ${opts.canRetry !== false ? '<button class="btn btn-outline" id="scoreRetryExamBtn" type="button">↺ Làm lại đề này</button>' : ''}
          <button class="btn btn-warm" id="scoreGoLeaderboardBtn" type="button">🏆 Xem Bảng Vàng</button>
        </div>
      </div>
    `;

    // Pháo giấy màu sinh động khi đạt từ 6.5 điểm trở lên
    if (confettiLayer) {
      confettiLayer.innerHTML = '';
      if (showConfetti) {
        const colors = ['#FDE047', '#34D399', '#60A5FA', '#FB923C', '#F472B6', '#A78BFA', '#FFFFFF'];
        const frag = document.createDocumentFragment();
        for (let i = 0; i < 34; i++) {
          const piece = document.createElement('span');
          piece.className = 'confetti-piece';
          piece.style.left = `${(i * 3 + Math.random() * 6) % 98}%`;
          piece.style.background = colors[i % colors.length];
          piece.style.setProperty('--dur', `${(1.8 + Math.random() * 1.4).toFixed(2)}s`);
          piece.style.setProperty('--delay', `${(Math.random() * 0.45).toFixed(2)}s`);
          piece.style.setProperty('--drift', `${Math.round((Math.random() - 0.5) * 90)}px`);
          piece.style.setProperty('--rot', `${Math.round(240 + Math.random() * 480)}deg`);
          frag.appendChild(piece);
        }
        confettiLayer.appendChild(frag);
      }
    }

    modal.classList.remove('hidden');

    // Hiệu ứng chạy vòng tròn + thanh điểm + đếm số mượt mà
    requestAnimationFrame(() => {
      const arc = $('#scoreRingArc');
      if (arc) arc.style.strokeDashoffset = targetOffset.toFixed(1);
      $$('.score-bd-fill[data-target-w]', body).forEach((el) => {
        el.style.width = el.dataset.targetW;
      });
    });

    const numEl = $('#scoreAnimatedNum');
    if (numEl) {
      const startTs = performance.now();
      const duration = 760;
      const step = (now) => {
        const p = Math.min(1, (now - startTs) / duration);
        const eased = 1 - Math.pow(1 - p, 3);
        const curVal = scoreOn10 * eased;
        numEl.textContent = Number.isInteger(scoreOn10) && p === 1 ? String(scoreOn10) : curVal.toFixed(2).replace(/\.00$/, '');
        if (p < 1) requestAnimationFrame(step);
      };
      requestAnimationFrame(step);
    }

    $('#scoreReviewAnswersBtn', body)?.addEventListener('click', () => {
      modal.classList.add('hidden');
      window.scrollTo({ top: 140, behavior: 'smooth' });
    });
    $('#scoreRetryExamBtn', body)?.addEventListener('click', () => {
      modal.classList.add('hidden');
      if (activeScoreRetryFn) activeScoreRetryFn();
    });
    $('#scoreGoLeaderboardBtn', body)?.addEventListener('click', () => {
      modal.classList.add('hidden');
      navigate('hoc-sinh');
    });
  }

  function submitMcqExam(autoLocked = false) {
    if (ui.mcqSubmitted) return;
    stopMcqTimer();
    exitExamFullscreen();
    ui.mcqSubmitted = true;
    const elapsedSec = Math.max(5, Math.round((Date.now() - ui.mcqStartTime) / 1000));

    let correctMcq = 0;
    ui.mcqList.forEach((q) => {
      const picked = ui.mcqAnswers[q.id];
      const ok = picked !== undefined && picked !== null && Number(picked) === normalizeMcqAnswerIndex(q.answer);
      if (ok) correctMcq++;
      recordTopicStat(q.topic, ok);
    });

    let scoreOn10 = 0;
    let partsBreakdown = null;
    let totalRightCount = correctMcq;
    let totalItemCount = ui.mcqList.length;
    let actualAnsweredCount = ui.mcqList.filter((q) => ui.mcqAnswers[q.id] !== undefined && ui.mcqAnswers[q.id] !== null).length;

    if (ui.isFullMock) {
      // Tính điểm theo tỉ lệ 3 phần cấu trúc đề 2018 do GV chia (mặc định 4,5 – 4,0 – 1,5 = 10,0 điểm)
      const tfList = ui.mockTfList && ui.mockTfList.length ? ui.mockTfList : TF;
      const saList = ui.mockSaList && ui.mockSaList.length ? ui.mockSaList : SA;
      const wRes = computeWeightedExamScore(ui.mcqList, tfList, saList);
      scoreOn10 = wRes.scoreOn10;
      totalRightCount = wRes.p1Right + wRes.tfFullRight + wRes.p3Right;
      totalItemCount = ui.mcqList.length + tfList.length + saList.length;
      actualAnsweredCount = wRes.p1Ans + wRes.p2Ans + wRes.p3Ans;
      partsBreakdown = [
        { label: `Phần 1 · Trắc nghiệm (${wRes.p1Right}/${ui.mcqList.length} câu)`, score: wRes.part1, max: wRes.weights.p1 },
        { label: `Phần 2 · Đúng / Sai (${tfList.length} câu · 4 ý/câu)`, score: wRes.part2, max: wRes.weights.p2 },
        { label: `Phần 3 · Trả lời ngắn (${wRes.p3Right}/${saList.length} câu)`, score: wRes.part3, max: wRes.weights.p3 }
      ];
    } else {
      scoreOn10 = ui.mcqList.length ? Number(((correctMcq / ui.mcqList.length) * 10).toFixed(2)) : 0;
    }

    const examTitle = getActiveExamTitle();
    const activeExamKey = getActiveExamKey();
    const curStu = Store.getCurrentStudent();
    let wrongItemsForBook = [];
    if (window.GeoV2Core) {
      const g2 = window.GeoV2Core.gradeFullExamV2({
        mcqList: ui.mcqList,
        tfList: ui.isFullMock ? (ui.mockTfList && ui.mockTfList.length ? ui.mockTfList : TF) : [],
        saList: ui.isFullMock ? (ui.mockSaList && ui.mockSaList.length ? ui.mockSaList : SA) : [],
        mcqAnswers: ui.mcqAnswers,
        tfAnswers: ui.mockTfAnswers,
        saAnswers: ui.mockSaAnswers
      });
      wrongItemsForBook = g2.wrongItems || [];
      // Giữ nguyên scoreOn10 đã chia điểm 3 phần chuẩn theo cấu hình GV (khớp 100% với Giám sát LIVE & Sổ điểm)
      // Chống nộp trùng (Idempotent — T06): bấm nộp 2 lần không tạo thêm kết quả hoặc cộng XP lần 2
      if (curStu && ui.activeAttemptId) {
        const idem = window.GeoV2Core.finalizeDraftIdempotent(curStu.id, activeExamKey, ui.activeAttemptId, { scoreOn10, elapsedSec });
        if (idem.idempotentReplay) {
          toast('Bài thi này đã được ghi nhận trước đó (chống nộp trùng).', 'warn');
          return;
        }
      }
    }
    Store.clearLiveExamSession(null, activeExamKey);
    // Xóa nháp bài giao sau khi đã nộp thành công
    if (ui.activeAssignmentId && curStu) {
      try { localStorage.removeItem(`geo_assign_draft_${curStu.id}_${ui.activeAssignmentId}`); } catch (_) {}
    }
    try {
      if (window.GeoLiveCloud && window.GeoLiveCloud.pushSession && curStu && Store.getState().role !== 'teacher') {
        const submitPayload = {
          studentId: curStu.id,
          accountId: curStu.accountId,
          studentName: curStu.name,
          className: curStu.className || '12A15',
          examKey: activeExamKey,
          examTitle,
          status: 'submitted',
          hasSubmitted: true,
          bestSubmittedScore: scoreOn10,
          answeredCount: actualAnsweredCount,
          totalCount: totalItemCount,
          liveScore: scoreOn10,
          violationCount: ui.examViolationCount || 0,
          leftTabSince: null,
          lastViolationReason: ui.examViolationEvents && ui.examViolationEvents.length ? ui.examViolationEvents[ui.examViolationEvents.length - 1].reason : '',
          violationEvents: ui.examViolationEvents || [],
          deviceInfo: ui.examDeviceInfo || detectDeviceOS(),
          fullscreenActive: false,
          autoLocked: Boolean(autoLocked || ui.examAutoLocked),
          startedAt: ui.mcqStartTime || Date.now(),
          elapsedSec
        };
        // Gửi ngay + tự động thử lại nếu mạng 4G điện thoại chập chờn để đảm bảo 100% điểm về GV
        Promise.resolve(window.GeoLiveCloud.pushSession(submitPayload)).then((ok) => {
          if (!ok) {
            setTimeout(() => {
              Promise.resolve(window.GeoLiveCloud.pushSession(submitPayload)).then((ok2) => {
                if (!ok2) setTimeout(() => window.GeoLiveCloud.pushSession(submitPayload), 3500);
              });
            }, 1500);
          }
        });
      }
    } catch (_) {}
    const res = Store.recordPracticeResult(scoreOn10, elapsedSec, 'trac-nghiem', {
      examKey: activeExamKey,
      examTitle,
      assignmentId: ui.activeAssignmentId || '',
      isFullMock: ui.isFullMock,
      wrongItems: wrongItemsForBook,
      violationCount: ui.examViolationCount
    });
    if (ui.examViolationRecordId) {
      Store.attachScoreToViolation(ui.examViolationRecordId, scoreOn10, Boolean(autoLocked || ui.examAutoLocked));
    }
    if (ui.activeAssignmentId && curStu) {
      Store.recordAssignmentSubmission(ui.activeAssignmentId, curStu.id, {
        score: scoreOn10,
        elapsedSec,
        violationCount: ui.examViolationCount || 0,
        autoLocked: Boolean(autoLocked || ui.examAutoLocked),
        examSnapshot: {
          title: examTitle,
          part1: ui.mcqList || [],
          part2: ui.isFullMock ? (ui.mockTfList || []) : [],
          part3: ui.isFullMock ? (ui.mockSaList || []) : []
        },
        mcqAnswers: Object.assign({}, ui.mcqAnswers || {}),
        mockTfAnswers: JSON.parse(JSON.stringify(ui.mockTfAnswers || {})),
        mockSaAnswers: Object.assign({}, ui.mockSaAnswers || {})
      });
      renderStudentAssignedExamsStrip();
    }
    const activeAsAfter = getActiveAssignmentObj();
    const canSeeScoreAfter = !activeAsAfter || activeAsAfter.allowViewScore !== false || Store.getState().role === 'teacher';
    const usedAttAfter = curStu && activeAsAfter && activeAsAfter.attemptsByStudent ? Number(activeAsAfter.attemptsByStudent[curStu.id] || 0) : 0;
    const canRetryAfter =
      !activeAsAfter ||
      (activeAsAfter.allowRetake !== false &&
        (Number(activeAsAfter.maxAttempts || 0) === 0 || usedAttAfter < Number(activeAsAfter.maxAttempts)));

    toast(
      !canSeeScoreAfter
        ? ui.examViolationCount > 0
          ? `✅ Đã nộp bài (🚨 Có ${ui.examViolationCount} lần phạm quy) — Bài làm & điểm đã gửi về Sổ điểm Giáo viên!`
          : '✅ Đã nộp bài thành công! Điểm số đã được tự động gửi về Sổ điểm của Giáo viên.'
        : ui.examViolationCount > 0
          ? `Đã nộp bài: ${scoreOn10}/10đ (🚨 Có ${ui.examViolationCount} lần phạm quy — đã gửi về Giáo viên)`
          : `Đã chấm bài: ${scoreOn10}/10 điểm (+${res.earned}đ BXH${res.completedOnTime ? ', +2đ đúng hạn!' : ''})`,
      ui.examViolationCount > 0 ? 'warn' : 'success'
    );
    renderHeader();
    renderTeacherExamsBanner();
    renderFullExamSelector();
    renderMcqWorkspace(scoreOn10, elapsedSec);
    renderMcqAnalytics();

    openScoreCelebrationModal({
      examTitle,
      scoreOn10,
      hideScore: !canSeeScoreAfter,
      canRetry: canRetryAfter,
      rightLabel: `${totalRightCount}/${totalItemCount}`,
      wrongLabel: `${Math.max(0, totalItemCount - totalRightCount)} câu`,
      elapsedSec,
      earned: res.earned,
      completedOnTime: res.completedOnTime,
      violationCount: ui.examViolationCount,
      parts: partsBreakdown,
      onRetry: () => {
        if (activeAsAfter) startAssignedMatrixExam(activeAsAfter);
        else if (ui.activeCustomExam) startCustomWordExam(ui.activeCustomExam);
        else startMcqSession(ui.isFullMock);
      }
    });
  }

  function renderMcqWorkspace(finalScore = null, elapsedSec = 0) {
    const ws = getMcqWorkspaceEl();
    if (!ws) return;
    if (!ui.mcqList.length) {
      ws.innerHTML = `
        <div class="card" style="text-align:center;padding:30px;">
          <h3>Chưa có câu khớp bộ lọc</h3>
          <p class="muted">Chọn lại khối lớp hoặc chuyên đề phía trên rồi nhấn <strong>"Bắt đầu làm bài"</strong>.</p>
        </div>`;
      return;
    }

    const letters = ['A', 'B', 'C', 'D'];
    let html = '';

    // Cổng khóa Phòng thi Chống gian lận (Bắt buộc với Học sinh trước khi lộ đề thi tính giờ)
    const activeAsForGate = getActiveAssignmentObj();
    const needsAntiCheatGate = !activeAsForGate || activeAsForGate.enableAntiCheat !== false;
    if (ui.mcqMode === 'exam' && !ui.mcqSubmitted && !ui.examLockEngaged && needsAntiCheatGate && Store.getState().role !== 'teacher') {
      const mockTitle = ui.activeCustomExam ? ui.activeCustomExam.title : 'Đề thi thử TN THPT chuẩn 18–4–6 (35 phút)';
      const maxLock = getMaxViolationsLimit();
      const osLabel = detectDeviceOS();
      ws.innerHTML = `
        <div class="card exam-lock-gate-card">
          <div class="elg-head">
            <span class="elg-shield-ico">🛡️</span>
            <div>
              <span class="pill-danger" style="font-weight:800;">PHÒNG THI GIÁM SÁT CHỐNG GIAN LẬN ĐA HỆ ĐIỀU HÀNH</span>
              <h3 style="margin:6px 0 4px;">${esc(mockTitle)}</h3>
              <p class="muted small" style="margin:0;">Thiết bị đang dùng: <strong>${esc(osLabel)}</strong> · Thời gian làm bài: <strong>${Math.round(ui.mcqTimeLeft / 60)} phút</strong> · Đề thi được niêm phong cho đến khi em bật chế độ giám sát.</p>
            </div>
          </div>
          <div class="elg-rules-grid">
            <div class="elg-rule"><strong>🔒 1. Khóa Toàn màn hình</strong><span>Không thoát toàn màn hình, không chia đôi màn hình hay mở cửa sổ nổi trong suốt thời gian thi.</span></div>
            <div class="elg-rule"><strong>📵 2. Tắt ứng dụng nền &amp; Tin nhắn</strong><span>Hãy tắt Zalo, Messenger, trình duyệt phụ và bật <em>Không làm phiền (DND)</em> để tránh cuộc gọi / tin nhắn làm gián đoạn phiên thi.</span></div>
            <div class="elg-rule"><strong>🚫 3. Chặn sao chép &amp; Chuyển tab</strong><span>Mọi thao tác chuyển tab, mất tiêu điểm màn hình, chuột phải, Copy/Paste, DevTools, PrintScreen đều bị chặn &amp; lập biên bản.</span></div>
            <div class="elg-rule is-danger"><strong>⚡ 4. Kỉ luật tự động</strong><span>${maxLock > 0 ? `Ghi nhận trực tiếp trên Bảng Theo dõi giám sát của Cô Trâm. Chạm ngưỡng <strong>${maxLock} lần vi phạm</strong> sẽ <strong>TỰ ĐỘNG KHÓA &amp; NỘP BÀI NGAY</strong>.` : 'Mọi lần rời màn hình đều ghi mốc thời gian chi tiết gửi về Giáo viên để trừ điểm.'}</span></div>
          </div>
          <div class="elg-foot">
            <button type="button" class="btn btn-danger-solid" id="engageExamLockdownBtn">🔒 Tôi đã tắt ứng dụng nền — Bật Toàn màn hình &amp; Bắt đầu thi</button>
          </div>
        </div>`;
      $('#engageExamLockdownBtn', ws)?.addEventListener('click', () => {
        enterExamFullscreen();
        ensureExamTimerStarted();
        renderMcqWorkspace();
        toast('🛡️ Đã bật chế độ Khóa phòng thi & Giám sát trực tiếp! Chúc em làm bài trung thực và đạt điểm cao!', 'success');
      });
      return;
    }

    if (ui.mcqMode === 'exam' && !ui.mcqSubmitted) {
      const mockTitle = ui.activeCustomExam ? `📝 ${esc(ui.activeCustomExam.title)}` : '🎯 ĐỀ THI THỬ TN THPT CHUẨN 18–4–6 (35 PHÚT)';
      const hasVio = ui.examViolationCount > 0;
      const maxLock = getMaxViolationsLimit();
      const isTeacherPrev = Store.getState().role === 'teacher';
      const monitorText = isTeacherPrev
        ? '👁️ GV xem thử (không ghi vi phạm)'
        : hasVio
          ? `🚨 PHẠM QUY: ${ui.examViolationCount}${maxLock > 0 ? '/' + maxLock : ''} lần`
          : '🛡️ Đang khóa giám sát';
      html += `
        <div class="exam-bar ${hasVio ? 'is-violation' : ''}">
          <div>
            <strong>${ui.isFullMock ? mockTitle : '⏱ CHẾ ĐỘ THI THỬ TRẮC NGHIỆM (35 PHÚT)'}</strong>
            <div class="small" style="opacity:0.88;">${ui.isFullMock ? `Phần 1: ${ui.mcqList.length} TN (4,5đ) · Phần 2: ${(ui.mockTfList || TF).length} Đúng/Sai (4,0đ) · Phần 3: ${(ui.mockSaList || SA).length} Trả lời ngắn (1,5đ)` : `Số câu: ${ui.mcqList.length} câu · Không mở tab khác khi đang làm bài`}</div>
          </div>
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <span class="exam-monitor-pill ${hasVio ? 'danger' : ''}" id="examMonitorPill">${monitorText}</span>
            <span class="timer-pill" id="examTimerLabel">${formatTime(ui.mcqTimeLeft)}</span>
            <button class="btn btn-orange btn-sm" id="submitExamBtn" type="button">✔ Nộp bài</button>
          </div>
        </div>
        <div id="examViolationBannerSlot">${
          hasVio
            ? `<div class="violation-alert-banner">
                <strong class="vio-head">🚨 BÁO ĐỎ PHẠM QUY: Em đã rời màn hình thi / mở tab khác ${ui.examViolationCount} lần!</strong>
                <p>Hành vi tra cứu bên ngoài khi đang làm bài đã bị ghi nhận và <strong>gửi báo cáo về Giáo viên (Cô Trâm) để trừ điểm</strong>.</p>
                <div class="violation-log-chips">
                  ${ui.examViolationEvents.map((ev, i) => `<span class="violation-log-chip">Lần ${i + 1} · ${esc(ev.time)} (${esc(ev.reason)})</span>`).join('')}
                </div>
              </div>`
            : ''
        }</div>`;
    }

    if (ui.isFullMock) {
      const tfLen = (ui.mockTfList && ui.mockTfList.length ? ui.mockTfList : TF).length;
      const saLen = (ui.mockSaList && ui.mockSaList.length ? ui.mockSaList : SA).length;
      const p1Done = ui.mcqList.filter((q) => ui.mcqAnswers[q.id] !== undefined).length;
      const p2Done = (ui.mockTfList && ui.mockTfList.length ? ui.mockTfList : TF).filter((q) => Object.keys(ui.mockTfAnswers[q.id] || {}).length > 0).length;
      const p3Done = (ui.mockSaList && ui.mockSaList.length ? ui.mockSaList : SA).filter((q) => String(ui.mockSaAnswers[q.id] || '').trim().length > 0).length;
      html += `
        <div class="full-exam-part-nav" aria-label="Chuyển nhanh giữa 3 phần trong cùng 1 đề thi">
          <span class="fepn-label">📋 Trọn bộ 3 phần:</span>
          <button class="fepn-chip" data-jump-part="examPart1Anchor" type="button"><b>P1</b> Trắc nghiệm (${p1Done}/${ui.mcqList.length})</button>
          <button class="fepn-chip" data-jump-part="examPart2Anchor" type="button"><b>P2</b> Đúng/Sai (${p2Done}/${tfLen})</button>
          <button class="fepn-chip" data-jump-part="examPart3Anchor" type="button"><b>P3</b> Trả lời ngắn (${p3Done}/${saLen})</button>
        </div>`;
    }

    const revealAns = shouldRevealExamAnswers();
    const activeAsNow = getActiveAssignmentObj();
    const activeWeights = getActiveScoreWeights();
    const canSeeScore = !activeAsNow || activeAsNow.allowViewScore !== false || Store.getState().role === 'teacher';

    if (ui.mcqSubmitted && finalScore !== null) {
      const correctCount = ui.mcqList.filter((q) => ui.mcqAnswers[q.id] === q.answer).length;
      const usedAttemptsNow = Number((activeAsNow && activeAsNow.attemptsByStudent && activeAsNow.attemptsByStudent[Store.getCurrentStudent()?.id]) || 0);
      const canRetry =
        !activeAsNow ||
        (activeAsNow.allowRetake !== false &&
          (Number(activeAsNow.maxAttempts || 0) === 0 || usedAttemptsNow < Number(activeAsNow.maxAttempts)));
      html += `
        <div class="score-summary-card">
          <div>
            ${
              canSeeScore
                ? `<div class="small" style="opacity:0.85;">KẾT QUẢ CHẤM TỰ ĐỘNG</div>
                   <div class="score-big">${finalScore} / 10 điểm</div>
                   <div class="small">Phần 1 đúng ${correctCount}/${ui.mcqList.length} câu · Thời gian: ${formatTime(elapsedSec)}</div>`
                : `<div class="small" style="opacity:0.85;">ĐÃ NỘP BÀI THÀNH CÔNG</div>
                   <div class="score-big">✅ Đã ghi nhận bài làm</div>
                   <div class="small">Điểm bài kiểm tra đã được tự động gửi về <strong>Sổ điểm của Giáo viên (Cô Trâm)</strong> · Thời gian: ${formatTime(elapsedSec)}</div>`
            }
            ${
              ui.examViolationCount > 0
                ? `<div class="score-violation-stamp">🚨 GHI NHẬN PHẠM QUY: Vi phạm ${ui.examViolationCount} lần — Đã gửi biên bản về Giáo viên (Cô Trâm)!</div>`
                : ''
            }
          </div>
          ${canRetry ? '<button class="btn btn-warm" id="retryMcqBtn" type="button">↺ Làm lại đề này</button>' : '<span class="pill-soft" style="background:rgba(255,255,255,0.2);color:#fff;">Đã dùng hết lượt làm bài (1/1)</span>'}
        </div>`;

      if (!revealAns) {
        html += `
          <div class="answer-locked-banner" id="answerLockedBanner">
            <div>
              <strong>🔒 ${canSeeScore ? 'ĐÁP ÁN CHI TIẾT ĐANG ĐƯỢC GIÁO VIÊN KHÓA CHỜ CẢ LỚP HOÀN THÀNH' : 'ĐIỂM SỐ & ĐÁP ÁN CHỈ HIỂN THỊ TRONG SỔ ĐIỂM CỦA GIÁO VIÊN'}</strong>
              <p class="small" style="margin:4px 0 0;">${
                canSeeScore
                  ? 'Hệ thống đã lưu bài làm và điểm số của em. Khi cả lớp làm xong và Cô Trâm bấm lệnh <strong>"👁️ Hiện đáp án cho lớp"</strong>, em sẽ xem được đầy đủ đáp án đúng &amp; lời giải chi tiết.'
                  : 'Bài làm của em đã được chấm tự động và gửi thẳng về <strong>Sổ điểm</strong> của Cô Trâm. Em không cần thao tác gì thêm.'
              }</p>
            </div>
            <button type="button" class="btn btn-primary btn-sm" id="checkRevealAnswersBtn">🔄 Kiểm tra cô đã mở đáp án chưa</button>
          </div>`;
      }
    }

    if (ui.isFullMock) {
      html += `<h3 id="examPart1Anchor" class="full-exam-part-heading">PHẦN 1. Trắc nghiệm nhiều phương án (${ui.mcqList.length} câu — ${activeWeights.p1.toFixed(2).replace('.', ',')} điểm)</h3>`;
    }

    html += ui.mcqList
      .map((q, idx) => {
        const chosen = ui.mcqAnswers[q.id];
        const showFeedback = (ui.mcqMode === 'practice' && chosen !== undefined) || (ui.mcqSubmitted && revealAns);

        const optsHtml = q.options
          .map((opt, oi) => {
            let cls = '';
            if (showFeedback) {
              if (oi === q.answer) cls = 'correct';
              else if (chosen === oi) cls = 'wrong';
            } else if (chosen === oi) {
              cls = 'selected';
            }
            return `
              <button class="option-btn ${cls}" data-qid="${esc(q.id)}" data-oi="${oi}" ${(showFeedback && ui.mcqMode === 'practice') || ui.mcqSubmitted ? 'disabled' : ''} type="button">
                <span class="opt-letter">${letters[oi]}</span>
                <span>${esc(opt)}</span>
              </button>`;
          })
          .join('');

        const stFav = Store.getState();
        const curFavStu = Store.getCurrentStudent();
        const favArr = (stFav.favoriteQuestions && curFavStu && stFav.favoriteQuestions[curFavStu.id]) || [];
        const isFav = favArr.some((x) => (typeof x === 'string' ? x : x && x.id) === q.id);
        return `
          <div class="question-card ${gradeCardClass(q.grade)}">
            <div class="q-meta">
              <div class="q-badges">
                <span class="pill-soft ${gradePillClass(q.grade)}">Câu ${idx + 1} · Địa ${esc(q.grade)}</span>
                <span class="pill-soft ${levelClass(q.level)}">${esc(q.level)}</span>
                <span class="pill-soft" style="background:#f1f4f2;color:#475569;">${esc(q.topic)}</span>
              </div>
              <div class="q-meta-actions">
                <button class="q-action-chip ${isFav ? 'is-fav' : ''}" data-fav-qid="${esc(q.id)}" type="button" title="${isFav ? 'Bỏ lưu khỏi Câu hỏi yêu thích' : 'Lưu vào Câu hỏi yêu thích'}">${isFav ? '★ Đã lưu' : '☆ Lưu'}</button>
                <button class="q-action-chip is-bug" data-bug-qid="${esc(q.id)}" data-bug-prompt="${esc(q.stem)}" type="button" title="Báo lỗi câu hỏi cho Giáo viên">🚩 Báo lỗi</button>
                <button class="text-btn goto-lesson-btn" data-lesson-jump="${esc(q.lessonId)}" type="button">📘 Lý thuyết</button>
              </div>
            </div>
            ${renderRichQuestionTextAndMedia(q, q.stem, { stemClass: 'q-stem' })}
            <div class="options-grid">${optsHtml}</div>
            ${
              showFeedback
                ? `<div class="explanation-box">
                    <strong>${chosen === q.answer ? '✅ Chính xác!' : `❌ Đáp án đúng: ${letters[q.answer]}.`}</strong> ${esc(q.explanation)}
                  </div>`
                : ui.mcqSubmitted && !revealAns
                  ? '<div class="muted small" style="margin-top:8px;">🔒 Đáp án &amp; lời giải đang tạm ẩn theo cấu hình của Giáo viên.</div>'
                  : ''
            }
          </div>`;
      })
      .join('');

    if (ui.isFullMock) {
      const tfSource = ui.mockTfList && ui.mockTfList.length ? ui.mockTfList : TF;
      const saSource = ui.mockSaList && ui.mockSaList.length ? ui.mockSaList : SA;

      html += `<h3 id="examPart2Anchor" class="full-exam-part-heading">PHẦN 2. Trắc nghiệm Đúng / Sai (${tfSource.length} câu — ${activeWeights.p2.toFixed(2).replace('.', ',')} điểm)</h3>`;
      html += tfSource.map((q, idx) => {
        const ansObj = ui.mockTfAnswers[q.id] || {};
        let correctC = 0;
        const rows = q.statements
          .map((s) => {
            const val = ansObj[s.key];
            if (ui.mcqSubmitted && val === s.answer) correctC++;
            const rowCls = ui.mcqSubmitted && revealAns ? (val === s.answer ? 'res-correct' : 'res-wrong') : '';
            return `
              <div class="tf-statement-row ${rowCls}">
                <div>
                  <strong>${s.key})</strong> ${esc(s.text)}
                  ${ui.mcqSubmitted && revealAns ? `<div class="small muted" style="margin-top:4px;">→ ${esc(s.explain)}</div>` : ''}
                </div>
                <div class="tf-toggle-group">
                  <button class="tf-toggle ${val === true ? 'active-true' : ''}" data-mock-tf="${esc(q.id)}" data-key="${s.key}" data-val="true" ${ui.mcqSubmitted ? 'disabled' : ''} type="button">Đúng</button>
                  <button class="tf-toggle ${val === false ? 'active-false' : ''}" data-mock-tf="${esc(q.id)}" data-key="${s.key}" data-val="false" ${ui.mcqSubmitted ? 'disabled' : ''} type="button">Sai</button>
                </div>
              </div>`;
          })
          .join('');
        return `
          <div class="question-card ${gradeCardClass(q.grade)}">
            <div class="q-meta">
              <span class="pill-soft ${gradePillClass(q.grade)}">Câu 2.${idx + 1} · Địa ${esc(q.grade)}</span>
              ${ui.mcqSubmitted && revealAns ? `<span class="pill-soft pill-level-vd">Đạt ${tfScoreForCount(correctC).toFixed(2)}đ (${correctC}/4 ý)</span>` : ui.mcqSubmitted ? '<span class="pill-soft">🔒 Đang khóa đáp án</span>' : ''}
            </div>
            ${
              q.title && String(q.context || '').trim() !== String(q.title || '').trim() && !String(q.context || '').trim().startsWith(String(q.title || '').trim())
                ? `<p class="q-stem">${esc(q.title)}</p>`
                : ''
            }
            ${
              q.context || getQuestionMediaBlocks(q).length
                ? `<div class="tf-context">${renderRichQuestionTextAndMedia(q, q.context || q.title || '', { stemTag: 'div', stemClass: 'tf-context-text', afterClass: 'tf-context-text geo-q-stem-after' })}</div>`
                : q.title
                  ? `<p class="q-stem">${esc(q.title)}</p>`
                  : ''
            }
            ${rows}
          </div>`;
      }).join('');

      html += `<h3 id="examPart3Anchor" class="full-exam-part-heading">PHẦN 3. Trắc nghiệm trả lời ngắn (${saSource.length} câu — ${activeWeights.p3.toFixed(2).replace('.', ',')} điểm · Tối đa 4 kí tự)</h3>`;
      html += saSource.map((q, idx) => {
        const val = String(ui.mockSaAnswers[q.id] || '').slice(0, 4);
        const ok = ui.mcqSubmitted && checkShortAnswer(q, val);
        const stdDisplay = q.displayAnswer || (q.numericAnswer !== null ? String(q.numericAnswer).replace('.', ',') : (q.acceptedText[0] || ''));
        return `
          <div class="question-card ${gradeCardClass(q.grade)}">
            <div class="q-meta">
              <span class="pill-soft ${gradePillClass(q.grade)}">Câu 3.${idx + 1} · Địa ${esc(q.grade)}</span>
              ${ui.mcqSubmitted && revealAns ? `<span class="pill-soft ${ok ? 'pill-level-nb' : 'pill-danger'}">${ok ? '✅ +0,25đ' : '❌ 0đ'}</span>` : ui.mcqSubmitted ? '<span class="pill-soft">🔒 Đang khóa đáp án</span>' : ''}
            </div>
            ${renderRichQuestionTextAndMedia(q, q.stem, { stemClass: 'q-stem' })}
            <div class="sa-char-wrap">
              <input type="text" inputmode="decimal" maxlength="4" class="text-input sa-4char-input" data-mock-sa="${esc(q.id)}" value="${esc(val)}" placeholder="1,2" ${ui.mcqSubmitted ? 'disabled' : ''} />
              <span class="sa-char-counter" data-mock-sa-cnt="${esc(q.id)}">${val.length}/4 kí tự</span>
            </div>
            ${
              ui.mcqSubmitted && revealAns
                ? `<div class="sa-steps-box"><strong>Đáp án chuẩn: ${esc(stdDisplay)}</strong><ol>${(q.steps || []).map((st) => `<li>${esc(st)}</li>`).join('')}</ol></div>`
                : ui.mcqSubmitted && !revealAns
                  ? '<div class="muted small" style="margin-top:8px;">🔒 Đáp số chuẩn đang tạm ẩn cho tới khi Giáo viên công bố đáp án.</div>'
                  : ''
            }
          </div>`;
      }).join('');
    }

    html += `
      <div class="exam-bottom-action-bar">
        <div class="exam-bottom-note">
          <strong>${ui.mcqSubmitted ? '✅ Đã nộp bài kiểm tra' : '📝 Hoàn thành bài kiểm tra?'}</strong>
          <span class="muted small">${ui.mcqSubmitted ? 'Giáo viên bấm Báo kết quả để xem danh sách học sinh đã làm (xanh lam) và chưa làm (tím).' : 'Học sinh bấm nút Nộp bài màu cam để chấm điểm tự động và ghi nhận kết quả.'}</span>
        </div>
        <div class="btn-row">
          ${!ui.mcqSubmitted ? '<button class="btn btn-orange" id="submitExamBtnBottom" type="button">✔ Nộp bài</button>' : ''}
          ${canSeeScore || Store.getState().role === 'teacher' ? '<button class="btn btn-orange" id="mcqReportResultBtn" type="button">📊 Báo kết quả</button>' : ''}
        </div>
      </div>`;

    ws.innerHTML = html;

    $$('[data-jump-part]', ws).forEach((btn) => {
      btn.addEventListener('click', () => {
        const target = document.getElementById(btn.dataset.jumpPart);
        if (target) target.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
    });

    $$('.option-btn', ws).forEach((btn) => {
      btn.addEventListener('click', () => {
        if (ui.mcqSubmitted) return;
        if (ui.mcqMode === 'exam') ensureExamTimerStarted();
        const qid = btn.dataset.qid;
        const oi = Number(btn.dataset.oi);
        ui.mcqAnswers[qid] = oi;
        if (ui.mcqMode === 'exam') syncLiveExamSession({ leftTabSince: null });
        if (ui.mcqMode === 'practice') {
          const qObj = ui.mcqList.find((x) => x.id === qid);
          if (qObj) {
            recordTopicStat(qObj.topic, oi === qObj.answer);
            renderMcqAnalytics();
          }
        }
        renderMcqWorkspace();
      });
    });

    $$('[data-mock-tf]', ws).forEach((btn) => {
      btn.addEventListener('click', () => {
        if (ui.mcqSubmitted) return;
        if (ui.mcqMode === 'exam') ensureExamTimerStarted();
        const qid = btn.dataset.mockTf;
        if (!ui.mockTfAnswers[qid]) ui.mockTfAnswers[qid] = {};
        ui.mockTfAnswers[qid][btn.dataset.key] = btn.dataset.val === 'true';
        if (ui.mcqMode === 'exam') syncLiveExamSession({ leftTabSince: null });
        renderMcqWorkspace();
      });
    });

    $$('[data-mock-sa]', ws).forEach((inp) => {
      inp.addEventListener('input', () => {
        if (ui.mcqSubmitted) return;
        if (ui.mcqMode === 'exam') ensureExamTimerStarted();
        if (inp.value.length > 4) inp.value = inp.value.slice(0, 4);
        ui.mockSaAnswers[inp.dataset.mockSa] = inp.value;
        if (ui.mcqMode === 'exam') syncLiveExamSession({ leftTabSince: null });
        const cnt = ws.querySelector(`[data-mock-sa-cnt="${inp.dataset.mockSa}"]`);
        if (cnt) cnt.textContent = `${inp.value.length}/4 kí tự`;
      });
    });

    $$('[data-fav-qid]', ws).forEach((btn) => {
      btn.addEventListener('click', () => {
        if (!window.GeoV2Core) return;
        const st = Store.getState();
        const cur = Store.getCurrentStudent();
        if (!cur) return;
        const qid = btn.dataset.favQid;
        const qObj =
          (ui.mcqList || []).find((x) => x.id === qid) ||
          getAllMcqQuestions().find((x) => x.id === qid) ||
          { id: qid };
        const res = window.GeoV2Core.toggleFavoriteQuestion(st, cur.id, qObj);
        Store.save();
        toast(res.saved ? '⭐ Đã lưu vào Bộ sưu tập Câu hỏi yêu thích!' : 'Đã gỡ khỏi danh sách Câu hỏi yêu thích.', res.saved ? 'success' : 'info');
        renderMcqWorkspace();
      });
    });

    $$('[data-bug-qid]', ws).forEach((btn) => {
      btn.addEventListener('click', () => {
        openReportBugModal(btn.dataset.bugQid, btn.dataset.bugPrompt || '');
      });
    });

    $$('.goto-lesson-btn', ws).forEach((btn) => {
      btn.addEventListener('click', () => {
        const target = getAllTheoryLessons().find((l) => l.id === btn.dataset.lessonJump);
        if (target) {
          ui.theoryGrade = target.grade;
          ui.activeLessonId = target.id;
          navigate('ly-thuyet');
        }
      });
    });

    const subTop = $('#submitExamBtn');
    const subBot = $('#submitExamBtnBottom');
    if (subTop) subTop.addEventListener('click', () => submitMcqExam(false));
    if (subBot) subBot.addEventListener('click', () => submitMcqExam(false));
    $('#mcqReportResultBtn')?.addEventListener('click', () => {
      openActivityReportModal({
        kind: 'exam',
        examKey: getActiveExamKey(),
        title: getActiveExamTitle(),
        fallbackType: 'trac-nghiem'
      });
    });
    const retryBtn = $('#retryMcqBtn');
    if (retryBtn) {
      retryBtn.addEventListener('click', () => {
        const activeAs = getActiveAssignmentObj();
        if (activeAs) {
          startAssignedMatrixExam(activeAs);
        } else if (ui.activeCustomExam) startCustomWordExam(ui.activeCustomExam);
        else startMcqSession(ui.isFullMock);
      });
    }
    $('#checkRevealAnswersBtn', ws)?.addEventListener('click', () => {
      Store.reloadFromStorage();
      if (shouldRevealExamAnswers()) {
        toast('👁️ Cô Trâm đã mở đáp án! Đang hiển thị đáp án & lời giải chi tiết.', 'success');
        renderMcqWorkspace(finalScore, elapsedSec);
      } else {
        toast('🔒 Giáo viên chưa bấm lệnh công bố đáp án cho cả lớp. Em vui lòng chờ thêm chút nhé!', 'info');
      }
    });
  }

  function renderMcqAnalytics() {
    const stats = Store.getState().topicStats || {};
    const entries = Object.entries(stats);
    const wrap = $('#mcqAnalyticsBody');
    if (!entries.length) {
      wrap.innerHTML = '<p class="muted small">Làm vài câu trắc nghiệm để hệ thống thống kê tỉ lệ đúng theo chuyên đề và gợi ý ôn tập.</p>';
      return;
    }

    const weakTopics = [];
    const barsHtml = entries
      .map(([topic, data]) => {
        const pct = data.total ? Math.round((data.correct / data.total) * 100) : 0;
        if (pct < 70) weakTopics.push({ topic, pct });
        const cls = pct >= 80 ? 'high' : pct >= 60 ? 'mid' : 'low';
        return `
          <div class="topic-stat-row">
            <div class="topic-stat-head">
              <strong>${esc(topic)}</strong>
              <span>${data.correct}/${data.total} câu đúng (<strong>${pct}%</strong>)</span>
            </div>
            <div class="progress-track"><div class="progress-fill ${cls}" style="width:${pct}%"></div></div>
          </div>`;
      })
      .join('');

    const suggestHtml = weakTopics.length
      ? `<div class="suggest-box">
          <strong>💡 Gợi ý ôn tập ưu tiên:</strong> Em đang đạt dưới 70% ở chuyên đề
          <strong>${weakTopics.map((w) => `${esc(w.topic)} (${w.pct}%)`).join(', ')}</strong>.
          Hãy xem lại Lý thuyết và luyện lại chuyên đề này nhé!
        </div>`
      : `<div class="suggest-box" style="background:var(--success-bg);border-color:#b4dfc4;color:#194d2e;">
          <strong>🌟 Phong độ rất tốt!</strong> Em đều đạt từ 70% trở lên. Hãy thử sức với <em>Đề thi thử TN THPT trọn bộ</em>!
        </div>`;

    wrap.innerHTML = barsHtml + suggestHtml;
  }

  // ==================== 4. ĐÚNG / SAI ====================
  function renderTrueFalse() {
    $$('#tfGradeTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.grade === ui.tfGrade));
    const list = getAllTfQuestions().filter((q) => ui.tfGrade === 'all' || q.grade === ui.tfGrade);
    const wrap = $('#tfList');

    wrap.innerHTML = list
      .map((q, idx) => {
        const ansObj = ui.tfAnswers[q.id] || {};
        const graded = Boolean(ui.tfGraded[q.id]);
        let correctCount = 0;

        const stHtml = q.statements
          .map((s) => {
            const val = ansObj[s.key];
            const isCorrect = val === s.answer;
            if (graded && isCorrect) correctCount++;
            const rowCls = graded ? (isCorrect ? 'res-correct' : 'res-wrong') : '';
            return `
              <div class="tf-statement-row ${rowCls}">
                <div style="flex:1;">
                  <strong>${s.key})</strong> ${esc(s.text)}
                  ${
                    graded
                      ? `<div class="small" style="margin-top:5px;color:${isCorrect ? 'var(--success)' : 'var(--danger)'};">
                          ${isCorrect ? '✅' : '❌'} Đáp án: <strong>${s.answer ? 'ĐÚNG' : 'SAI'}</strong> — ${esc(s.explain)}
                        </div>`
                      : ''
                  }
                </div>
                <div class="tf-toggle-group">
                  <button class="tf-toggle ${val === true ? 'active-true' : ''}" data-tf-q="${esc(q.id)}" data-key="${s.key}" data-val="true" type="button">Đúng</button>
                  <button class="tf-toggle ${val === false ? 'active-false' : ''}" data-tf-q="${esc(q.id)}" data-key="${s.key}" data-val="false" type="button">Sai</button>
                </div>
              </div>`;
          })
          .join('');

        const qScore = tfScoreForCount(correctCount);

        return `
          <div class="question-card ${gradeCardClass(q.grade)}">
            <div class="q-meta">
              <div class="q-badges">
                <span class="pill-soft ${gradePillClass(q.grade)}">Câu ${idx + 1} · Địa ${esc(q.grade)}</span>
                <span class="pill-soft" style="background:#f1f4f2;color:#475569;">${esc(q.topic)}</span>
              </div>
              <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                ${graded ? `<span class="pill-soft pill-level-vd">${qScore.toFixed(2)}đ (${correctCount}/4 ý)</span>` : ''}
                <button class="btn btn-outline btn-sm" data-tf-grade-one="${esc(q.id)}" type="button">${graded ? '↺ Làm lại' : '✔ Chấm câu'}</button>
              </div>
            </div>
            ${
              q.title && String(q.context || '').trim() !== String(q.title || '').trim() && !String(q.context || '').trim().startsWith(String(q.title || '').trim())
                ? `<p class="q-stem">${esc(q.title)}</p>`
                : ''
            }
            <div class="tf-context">${renderRichQuestionTextAndMedia(q, q.context || q.title || '', { stemTag: 'div', stemClass: 'tf-context-text', afterClass: 'tf-context-text geo-q-stem-after' })}</div>
            ${stHtml}
          </div>`;
      })
      .join('');

    $$('[data-tf-q]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        const qid = btn.dataset.tfQ;
        if (!ui.tfAnswers[qid]) ui.tfAnswers[qid] = {};
        ui.tfAnswers[qid][btn.dataset.key] = btn.dataset.val === 'true';
        ui.tfGraded[qid] = false;
        renderTrueFalse();
      });
    });

    $$('[data-tf-grade-one]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        const qid = btn.dataset.tfGradeOne;
        if (ui.tfGraded[qid]) {
          ui.tfGraded[qid] = false;
          ui.tfAnswers[qid] = {};
        } else {
          ui.tfGraded[qid] = true;
          const q = TF.find((x) => x.id === qid);
          const ansObj = ui.tfAnswers[qid] || {};
          const c = q.statements.filter((s) => ansObj[s.key] === s.answer).length;
          if (c === 4) {
            const b = Store.awardBadge('tfmaster');
            if (b) toast(`🏅 Mở khóa huy hiệu: ${b.name}!`, 'success');
          }
        }
        renderTrueFalse();
      });
    });
  }

  function gradeAllTrueFalse() {
    const list = getAllTfQuestions().filter((q) => ui.tfGrade === 'all' || q.grade === ui.tfGrade);
    let totalScore = 0;
    let maxScore = list.length;
    let perfectAny = false;
    let totalRightStmts = 0;
    let totalStmts = 0;

    const tfWrongItems = [];
    list.forEach((q) => {
      ui.tfGraded[q.id] = true;
      const ansObj = ui.tfAnswers[q.id] || {};
      const c = q.statements.filter((s) => ansObj[s.key] === s.answer).length;
      totalRightStmts += c;
      totalStmts += q.statements.length;
      if (c === 4) perfectAny = true;
      else {
        tfWrongItems.push({
          id: q.id,
          qType: 'true_false',
          type: 'dung-sai',
          grade: q.grade || '12',
          topic: q.topic || 'Đúng / Sai',
          stem: q.title || q.stem || 'Câu hỏi Đúng / Sai',
          statements: q.statements || [],
          explanation: (q.statements || []).map((s) => `${s.key}) ${s.answer ? 'Đúng' : 'Sai'}: ${s.explain || ''}`).join(' | ')
        });
      }
      totalScore += tfScoreForCount(c);
    });

    const on10 = maxScore ? Number(((totalScore / maxScore) * 10).toFixed(2)) : 0;
    const tfElapsed = Math.max(10, Math.round((Date.now() - (ui.tfStartTime || Date.now())) / 1000));
    const examTitle = `Bài kiểm tra Đúng / Sai (${ui.tfGrade === 'all' ? 'Tất cả khối' : 'Địa lí ' + ui.tfGrade})`;
    const res = Store.recordPracticeResult(on10, tfElapsed, 'dung-sai', {
      examKey: 'dung-sai-' + ui.tfGrade,
      examTitle,
      wrongItems: tfWrongItems
    });
    if (perfectAny) Store.awardBadge('tfmaster');

    const sumEl = $('#tfScoreSummary');
    sumEl.className = 'score-summary-card';
    sumEl.innerHTML = `
      <div>
        <div class="small" style="opacity:0.85;">KẾT QUẢ PHẦN ĐÚNG / SAI</div>
        <div class="score-big">${totalScore.toFixed(2)} / ${maxScore.toFixed(2)} điểm</div>
        <div class="small">Quy đổi thang 10: <strong>${on10}đ</strong> · +${res.earned}đ BXH${res.completedOnTime ? ' (+2đ đúng hạn)' : ''}</div>
      </div>
      <span class="pill-soft" style="background:rgba(255,255,255,0.16);color:#fff;">Thang 0.1 · 0.25 · 0.5 · 1.0</span>
    `;
    renderHeader();
    renderTrueFalse();
    toast(`Đã chấm Đúng/Sai: ${totalScore.toFixed(2)}/${maxScore} điểm!`, 'success');

    openScoreCelebrationModal({
      examTitle,
      scoreOn10: on10,
      rightLabel: `${totalRightStmts}/${totalStmts} ý`,
      wrongLabel: `${Math.max(0, totalStmts - totalRightStmts)} ý`,
      elapsedSec: tfElapsed,
      earned: res.earned,
      completedOnTime: res.completedOnTime,
      onRetry: () => {
        ui.tfAnswers = {};
        ui.tfGraded = {};
        ui.tfStartTime = Date.now();
        $('#tfScoreSummary').classList.add('hidden');
        renderTrueFalse();
      }
    });
  }

  // ==================== 5. BÀI TẬP TRẢ LỜI NGẮN ====================
  function checkShortAnswer(q, rawInput) {
    if (window.GeoV2Core) return window.GeoV2Core.checkShortAnswerV2(q, rawInput);
    const cleaned = String(rawInput || '').trim();
    if (!cleaned) return false;
    const norm = cleaned.replace(/\s+/g, '').replace(',', '.');
    if (q.numericAnswer !== null && q.numericAnswer !== undefined) {
      const numVal = parseFloat(norm);
      if (!Number.isNaN(numVal) && Math.abs(numVal - q.numericAnswer) <= (q.tolerance ?? 0.0001)) return true;
    }
    const normInput = stripAccents(cleaned).replace(/\s+/g, ' ');
    return (q.acceptedText || []).some((acc) => stripAccents(acc).replace(/\s+/g, ' ') === normInput);
  }

  // ==================== THƯ VIỆN CÔNG THỨC ĐỊA LÍ ĐẦY ĐỦ (PHẦN III - TRẢ LỜI NGẮN) ====================
  const GEO_FORMULA_LIBRARY = [
    {
      id: 'co-cau',
      name: 'Tính cơ cấu',
      cat: 'kinh-te',
      catLabel: 'Kinh tế – Dân cư',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="19" y1="5" x2="5" y2="19"/><circle cx="6.5" cy="6.5" r="2.5"/><circle cx="17.5" cy="17.5" r="2.5"/></svg>',
      formula: 'Tỉ trọng (%) = (Giá trị bộ phận / Tổng giá trị) × 100',
      unit: '%',
      unitTrap: 'Giá trị bộ phận và Tổng giá trị phải CÙNG đơn vị. Tổng tỉ trọng các thành phần luôn bằng 100%.',
      example: 'Ví dụ minh họa (giả định): Sản lượng ngành A đạt 240 triệu tấn trên tổng 600 triệu tấn → (240 / 600) × 100 = 40,0%.',
      inputs: [
        { label: 'Giá trị bộ phận', ph: 'VD: 240', sample: '240' },
        { label: 'Tổng giá trị', ph: 'VD: 600', sample: '600' }
      ],
      compute: ([a, b]) => {
        if (b === 0) return { err: 'Tổng giá trị phải khác 0.' };
        const v = (a / b) * 100;
        return { val: v, unit: '%', steps: `(${a} ÷ ${b}) × 100 = ${v.toFixed(2).replace('.', ',')}%` };
      }
    },
    {
      id: 'toc-do-tang-truong',
      name: 'Tốc độ tăng trưởng',
      cat: 'kinh-te',
      catLabel: 'Kinh tế – Dân cư',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/><polyline points="16 7 22 7 22 13"/></svg>',
      formula: 'Tốc độ tăng trưởng (%) = (Giá trị năm sau / Giá trị năm gốc) × 100',
      unit: '% (năm gốc = 100%)',
      unitTrap: 'Phân biệt "Tốc độ tăng trưởng" (lấy năm gốc = 100%) với "Tăng thêm bao nhiêu %" (= TĐTT − 100%).',
      example: 'Ví dụ minh họa (giả định): Năm gốc 2015 là 50, năm 2023 là 85 → TĐTT = (85 / 50) × 100 = 170% (tức tăng thêm 70%).',
      inputs: [
        { label: 'Giá trị năm sau', ph: 'VD: 85', sample: '85' },
        { label: 'Giá trị năm gốc', ph: 'VD: 50', sample: '50' }
      ],
      compute: ([a, b]) => {
        if (b === 0) return { err: 'Giá trị năm gốc phải khác 0.' };
        const v = (a / b) * 100;
        const diff = v - 100;
        return {
          val: v,
          unit: '%',
          steps: `(${a} ÷ ${b}) × 100 = ${v.toFixed(2).replace('.', ',')}% (${diff >= 0 ? 'tăng thêm' : 'giảm'} ${Math.abs(diff).toFixed(1).replace('.', ',')}%)`
        };
      }
    },
    {
      id: 'mat-do-dan-so',
      name: 'Mật độ dân số',
      cat: 'kinh-te',
      catLabel: 'Kinh tế – Dân cư',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>',
      formula: 'Mật độ dân số = Dân số (người) / Diện tích (km²)',
      unit: 'người/km²',
      unitTrap: 'Nếu đề cho dân số theo "nghìn người" → nhân 1.000; theo "triệu người" → nhân 1.000.000 trước khi chia diện tích (km²).',
      example: 'Ví dụ minh họa (giả định): Dân số 1.500 nghìn người (= 1.500.000 người), diện tích 5.000 km² → 1.500.000 / 5.000 = 300 người/km².',
      inputs: [
        { label: 'Dân số (người)', ph: 'VD: 1500000', sample: '1500000' },
        { label: 'Diện tích (km²)', ph: 'VD: 5000', sample: '5000' }
      ],
      compute: ([a, b]) => {
        if (b === 0) return { err: 'Diện tích phải khác 0.' };
        const v = a / b;
        return { val: v, unit: 'người/km²', steps: `${a} ÷ ${b} = ${v.toFixed(2).replace('.', ',')} người/km²` };
      }
    },
    {
      id: 'nang-suat-cay-trong',
      name: 'Năng suất cây trồng',
      cat: 'nong-lam',
      catLabel: 'Nông – Lâm nghiệp',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M7 20h10"/><path d="M10 20c5.5-2.5.8-6.4 3-10"/><path d="M9.5 9.4c1.1.8 1.8 2.2 2.3 3.7-2 .4-3.5.4-4.8-.3-1.2-.6-2.3-1.9-3-4.2 2.8-.5 4.4 0 5.5.8Z"/><path d="M14.1 6a7 7 0 0 0-1.1 4c1.9-.1 3.3-.6 4.3-1.4 1-1 1.6-2.3 1.7-4.6-2.7.1-4 1-4.9 2Z"/></svg>',
      formula: 'Năng suất (tạ/ha) = (Sản lượng [tấn] × 10) / Diện tích (ha)',
      unit: 'tạ/ha',
      unitTrap: 'Bẫy đổi đơn vị hay gặp nhất: 1 tấn = 10 tạ; 1 nghìn tấn / 1 nghìn ha → chỉ cần nhân 10; 1 triệu tấn / 1 nghìn ha → nhân 10.000.',
      example: 'Ví dụ minh họa (giả định): Sản lượng lúa 42.000 tấn, diện tích 7.000 ha → (42.000 × 10) / 7.000 = 60 tạ/ha.',
      inputs: [
        { label: 'Sản lượng (tấn)', ph: 'VD: 42000', sample: '42000' },
        { label: 'Diện tích gieo trồng (ha)', ph: 'VD: 7000', sample: '7000' }
      ],
      compute: ([a, b]) => {
        if (b === 0) return { err: 'Diện tích phải khác 0.' };
        const v = (a * 10) / b;
        return { val: v, unit: 'tạ/ha', steps: `(${a} × 10) ÷ ${b} = ${v.toFixed(2).replace('.', ',')} tạ/ha` };
      }
    },
    {
      id: 'can-can-xnk',
      name: 'Cán cân xuất nhập khẩu',
      cat: 'kinh-te',
      catLabel: 'Kinh tế – Dân cư',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 21c.6.5 1.2 1 2.5 1 2.5 0 2.5-2 5-2 1.3 0 1.9.5 2.5 1 .6.5 1.2 1 2.5 1 2.5 0 2.5-2 5-2 1.3 0 1.9.5 2.5 1"/><path d="M19.38 20A11.6 11.6 0 0 0 21 14l-9-4-9 4c0 2.9.94 5.34 2.81 7.76"/><path d="M19 13V7a2 2 0 0 0-2-2H7a2 2 0 0 0-2 2v6"/><path d="M12 10V2"/></svg>',
      formula: 'Cán cân XNK = Giá trị Xuất khẩu − Giá trị Nhập khẩu',
      unit: 'tỉ USD / triệu USD',
      unitTrap: 'Nếu đề cho Tổng XNK và Xuất khẩu thì: Nhập khẩu = Tổng XNK − Xuất khẩu. Kết quả > 0 là Xuất siêu, < 0 là Nhập siêu (nhớ ghi dấu âm nếu đề hỏi cán cân).',
      example: 'Ví dụ minh họa (giả định): Xuất khẩu 355 tỉ USD, Nhập khẩu 327 tỉ USD → Cán cân = 355 − 327 = +28 tỉ USD (xuất siêu).',
      inputs: [
        { label: 'Kim ngạch Xuất khẩu', ph: 'VD: 355', sample: '355' },
        { label: 'Kim ngạch Nhập khẩu', ph: 'VD: 327', sample: '327' }
      ],
      compute: ([a, b]) => {
        const v = a - b;
        const st = v > 0 ? 'Xuất siêu' : v < 0 ? 'Nhập siêu' : 'Cân bằng';
        return { val: v, unit: `(${st})`, steps: `${a} − ${b} = ${v.toFixed(2).replace('.', ',')} (${st})` };
      }
    },
    {
      id: 'gdp-binh-quan',
      name: 'GDP bình quân đầu người',
      cat: 'kinh-te',
      catLabel: 'Kinh tế – Dân cư',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="2" width="16" height="20" rx="2"/><line x1="8" y1="6" x2="16" y2="6"/><line x1="8" y1="10" x2="8.01" y2="10"/><line x1="12" y1="10" x2="12.01" y2="10"/><line x1="16" y1="10" x2="16.01" y2="10"/><line x1="8" y1="14" x2="8.01" y2="14"/><line x1="12" y1="14" x2="12.01" y2="14"/><line x1="16" y1="14" x2="16.01" y2="14"/><line x1="8" y1="18" x2="12" y2="18"/><line x1="16" y1="18" x2="16.01" y2="18"/></svg>',
      formula: 'GDP/người (USD/người) = (Tổng GDP [tỉ USD] × 1.000) / Dân số (triệu người)',
      unit: 'USD/người',
      unitTrap: 'Rất dễ nhầm số 0! 1 tỉ USD / 1 triệu người = 1.000 USD/người; 1 tỉ USD / 1 nghìn người = 1.000.000 USD/người.',
      example: 'Ví dụ minh họa (giả định): GDP = 430 tỉ USD, dân số = 100 triệu người → (430 × 1.000) / 100 = 4.300 USD/người.',
      inputs: [
        { label: 'Tổng GDP (tỉ USD)', ph: 'VD: 430', sample: '430' },
        { label: 'Dân số (triệu người)', ph: 'VD: 100', sample: '100' }
      ],
      compute: ([a, b]) => {
        if (b === 0) return { err: 'Dân số phải khác 0.' };
        const v = (a * 1000) / b;
        return { val: v, unit: 'USD/người', steps: `(${a} × 1.000) ÷ ${b} = ${v.toFixed(2).replace('.', ',')} USD/người` };
      }
    },
    {
      id: 'bien-do-nhiet',
      name: 'Biên độ nhiệt',
      cat: 'tu-nhien',
      catLabel: 'Tự nhiên – Khí hậu',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 4v10.54a4 4 0 1 1-4 0V4a2 2 0 0 1 4 0Z"/></svg>',
      formula: 'Biên độ nhiệt năm (°C) = Nhiệt độ tháng cao nhất − Nhiệt độ tháng thấp nhất',
      unit: '°C',
      unitTrap: 'Chỉ lấy ĐÚNG 1 tháng cao nhất trừ 1 tháng thấp nhất trong bảng 12 tháng (không lấy tháng 7 trừ tháng 1 một cách máy móc vì Nam Bộ nóng nhất thường vào tháng 4).',
      example: 'Ví dụ minh họa (giả định): Tháng cao nhất 29,5°C, tháng thấp nhất 16,5°C → Biên độ nhiệt = 29,5 − 16,5 = 13,0°C.',
      inputs: [
        { label: 'Nhiệt độ tháng cao nhất (°C)', ph: 'VD: 29,5', sample: '29.5' },
        { label: 'Nhiệt độ tháng thấp nhất (°C)', ph: 'VD: 16,5', sample: '16.5' }
      ],
      compute: ([a, b]) => {
        const v = a - b;
        return { val: v, unit: '°C', steps: `${a} − ${b} = ${v.toFixed(2).replace('.', ',')} °C` };
      }
    },
    {
      id: 'can-bang-am',
      name: 'Cân bằng ẩm',
      cat: 'tu-nhien',
      catLabel: 'Tự nhiên – Khí hậu',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 14.899A7 7 0 1 1 15.71 8h1.79a4.5 4.5 0 0 1 2.5 8.242"/><path d="M8 19v2"/><path d="M12 17v4"/><path d="M16 19v2"/></svg>',
      formula: 'Cân bằng ẩm (mm) = Lượng mưa (mm) − Lượng bốc hơi (mm)',
      unit: 'mm',
      unitTrap: 'Cân bằng ẩm > 0 → khí hậu ẩm; < 0 → khí hậu khô hạn. Nếu đề cho bảng lượng mưa 12 tháng, phải cộng tổng 12 tháng trước khi trừ lượng bốc hơi năm.',
      example: 'Ví dụ minh họa (giả định): Lượng mưa năm 1.850 mm, lượng bốc hơi 980 mm → Cân bằng ẩm = 1.850 − 980 = +870 mm.',
      inputs: [
        { label: 'Lượng mưa (mm)', ph: 'VD: 1850', sample: '1850' },
        { label: 'Lượng bốc hơi (mm)', ph: 'VD: 980', sample: '980' }
      ],
      compute: ([a, b]) => {
        const v = a - b;
        return { val: v, unit: 'mm', steps: `${a} − ${b} = ${v.toFixed(1).replace('.', ',')} mm` };
      }
    },
    {
      id: 'cu-li-van-chuyen',
      name: 'Cự li vận chuyển',
      cat: 'giao-thong',
      catLabel: 'Giao thông – So sánh',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/><path d="M15 18H9"/><path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/><circle cx="17" cy="18" r="2"/><circle cx="7" cy="18" r="2"/></svg>',
      formula: 'Cự li vận chuyển TB (km) = Khối lượng luân chuyển / Khối lượng vận chuyển',
      unit: 'km',
      unitTrap: 'Kiểm tra hệ số "triệu" và "nghìn": (triệu tấn.km / nghìn tấn) → nhân 1.000; (tỉ tấn.km / triệu tấn) → nhân 1.000.',
      example: 'Ví dụ minh họa (giả định): Luân chuyển 120.000 triệu tấn.km, vận chuyển 800 triệu tấn → 120.000 / 800 = 150 km.',
      inputs: [
        { label: 'Khối lượng luân chuyển (tấn.km / người.km)', ph: 'VD: 120000', sample: '120000' },
        { label: 'Khối lượng vận chuyển (tấn / người)', ph: 'VD: 800', sample: '800' }
      ],
      compute: ([a, b]) => {
        if (b === 0) return { err: 'Khối lượng vận chuyển phải khác 0.' };
        const v = a / b;
        return { val: v, unit: 'km', steps: `${a} ÷ ${b} = ${v.toFixed(2).replace('.', ',')} km` };
      }
    },
    {
      id: 'so-sanh-so-lieu',
      name: 'So sánh số liệu',
      cat: 'giao-thong',
      catLabel: 'Giao thông – So sánh',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/><line x1="2" y1="20" x2="22" y2="20"/></svg>',
      formula: 'Tăng thêm = B − A  |  Gấp (lần) = B / A  |  Tăng (%) = ((B − A) / A) × 100',
      unit: 'đơn vị gốc / lần / %',
      unitTrap: 'Đọc thật kỹ từ khóa đề hỏi: "tăng thêm bao nhiêu" (lấy hiệu B − A), "gấp bao nhiêu lần" (lấy thương B / A), hay "tăng thêm bao nhiêu %" (lấy (B − A)/A × 100).',
      example: 'Ví dụ minh họa (giả định): Giá trị tăng từ A = 40 lên B = 100 → tăng thêm 60; gấp 2,5 lần; tăng thêm 150%.',
      inputs: [
        { label: 'Giá trị ban đầu (A)', ph: 'VD: 40', sample: '40' },
        { label: 'Giá trị sau / cần so sánh (B)', ph: 'VD: 100', sample: '100' }
      ],
      compute: ([a, b]) => {
        if (a === 0) return { err: 'Giá trị ban đầu (A) phải khác 0 để tính số lần & %.' };
        const diff = b - a;
        const times = b / a;
        const pct = ((b - a) / a) * 100;
        return {
          val: times,
          unit: 'lần',
          steps: `Chênh lệch (B − A): ${diff.toFixed(2).replace('.', ',')} · Gấp (B ÷ A): ${times.toFixed(2).replace('.', ',')} lần · Thay đổi (%): ${pct.toFixed(1).replace('.', ',')}%`
        };
      }
    },
    {
      id: 'gia-tang-tu-nhien',
      name: 'Gia tăng dân số tự nhiên',
      cat: 'kinh-te',
      catLabel: 'Kinh tế – Dân cư',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 12h-4l-3 9L9 3l-3 9H2"/></svg>',
      formula: 'Tg (%) = (Tỉ suất sinh thô [‰] − Tỉ suất tử thô [‰]) / 10',
      unit: '%',
      unitTrap: 'Đề luôn cho tỉ suất sinh (S) và tỉ suất tử (T) theo đơn vị phần nghìn (‰), nhưng hỏi tỉ suất gia tăng tự nhiên theo phần trăm (%) → NHỚ CHIA CHO 10!',
      example: 'Ví dụ minh họa (giả định): Sinh 15,2‰, Tử 6,1‰ → Tg = (15,2 − 6,1) / 10 = 0,91%.',
      inputs: [
        { label: 'Tỉ suất sinh thô (‰)', ph: 'VD: 15,2', sample: '15.2' },
        { label: 'Tỉ suất tử thô (‰)', ph: 'VD: 6,1', sample: '6.1' }
      ],
      compute: ([a, b]) => {
        const v = (a - b) / 10;
        return { val: v, unit: '%', steps: `(${a} − ${b}) ÷ 10 = ${v.toFixed(2).replace('.', ',')}%` };
      }
    },
    {
      id: 'binh-quan-luong-thuc',
      name: 'Bình quân lương thực / người',
      cat: 'nong-lam',
      catLabel: 'Nông – Lâm nghiệp',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 22V8"/><path d="M5 12H2a10 10 0 0 0 20 0h-3"/><path d="M8 5.2A4 4 0 0 1 12 2a4 4 0 0 1 4 3.2"/><path d="M8 9.2A4 4 0 0 1 12 6a4 4 0 0 1 4 3.2"/></svg>',
      formula: 'Bình quân LT (kg/người) = (Sản lượng [tấn] × 1.000) / Dân số (người)',
      unit: 'kg/người',
      unitTrap: '1 tấn = 1.000 kg. Nếu Sản lượng (triệu tấn) và Dân số (triệu người) → triệt tiêu "triệu", chỉ cần lấy (Sản lượng × 1.000) / Dân số.',
      example: 'Ví dụ minh họa (giả định): Sản lượng 45 triệu tấn, dân số 100 triệu người → (45 × 1.000) / 100 = 450 kg/người.',
      inputs: [
        { label: 'Sản lượng lương thực (triệu tấn)', ph: 'VD: 45', sample: '45' },
        { label: 'Dân số (triệu người)', ph: 'VD: 100', sample: '100' }
      ],
      compute: ([a, b]) => {
        if (b === 0) return { err: 'Dân số phải khác 0.' };
        const v = (a * 1000) / b;
        return { val: v, unit: 'kg/người', steps: `(${a} × 1.000) ÷ ${b} = ${v.toFixed(1).replace('.', ',')} kg/người` };
      }
    },
    {
      id: 'do-che-phu-rung',
      name: 'Độ che phủ rừng',
      cat: 'nong-lam',
      catLabel: 'Nông – Lâm nghiệp',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m17 14 3 3.3a1 1 0 0 1-.7 1.7H4.7a1 1 0 0 1-.7-1.7L7 14h-.3a1 1 0 0 1-.7-1.7L9 9h-.2A1 1 0 0 1 8 7.3L12 3l4 4.3a1 1 0 0 1-.8 1.7H15l3 3.3a1 1 0 0 1-.7 1.7H17Z"/><path d="M12 22v-3"/></svg>',
      formula: 'Độ che phủ rừng (%) = (Tổng diện tích rừng / Tổng diện tích đất tự nhiên) × 100',
      unit: '%',
      unitTrap: '1 km² = 100 ha. Nếu đề cho diện tích rừng (nghìn ha) và diện tích tự nhiên (km²) → đổi km² sang ha (× 100) hoặc đổi ha sang km² (÷ 100) để cùng đơn vị.',
      example: 'Ví dụ minh họa (giả định): Diện tích rừng 14,7 triệu ha trên tổng 33,1 triệu ha → (14,7 / 33,1) × 100 ≈ 44,4%.',
      inputs: [
        { label: 'Diện tích rừng (cùng đơn vị)', ph: 'VD: 14,7', sample: '14.7' },
        { label: 'Tổng diện tích tự nhiên', ph: 'VD: 33,1', sample: '33.1' }
      ],
      compute: ([a, b]) => {
        if (b === 0) return { err: 'Tổng diện tích phải khác 0.' };
        const v = (a / b) * 100;
        return { val: v, unit: '%', steps: `(${a} ÷ ${b}) × 100 = ${v.toFixed(2).replace('.', ',')}%` };
      }
    },
    {
      id: 'nhiet-do-dai-cao',
      name: 'Nhiệt độ theo đai cao',
      cat: 'tu-nhien',
      catLabel: 'Tự nhiên – Khí hậu',
      svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m8 3 4 8 5-5 5 15H2L8 3z"/></svg>',
      formula: 'Lên cao 100m giảm 0,6°C (sườn ẩm)  |  Xuống 100m tăng 1,0°C (sườn phơn khô)',
      unit: '°C',
      unitTrap: 'Tính chênh lệch độ cao Δh = h_đỉnh − h_chân. Sườn đón gió ẩm: T_đỉnh = T_chân − (Δh / 100) × 0,6. Sườn khuất gió: T_chân_sau = T_đỉnh + (Δh / 100) × 1,0.',
      example: 'Ví dụ minh họa (giả định): Chân núi (0m) nhiệt độ 26°C, đỉnh núi cao 2.000m (sườn ẩm) → T_đỉnh = 26 − (2.000/100)×0,6 = 14°C.',
      inputs: [
        { label: 'Nhiệt độ chân núi (°C)', ph: 'VD: 26', sample: '26' },
        { label: 'Độ cao chênh lệch Δh (m)', ph: 'VD: 2000', sample: '2000' }
      ],
      compute: ([t0, dh]) => {
        const tPeak = t0 - (dh / 100) * 0.6;
        const tLee = tPeak + (dh / 100) * 1.0;
        return {
          val: tPeak,
          unit: '°C (tại đỉnh)',
          steps: `Tại đỉnh (sườn ẩm −0,6°C/100m): ${t0} − (${dh}÷100)×0,6 = ${tPeak.toFixed(1).replace('.', ',')}°C · Chân sườn khuất gió (+1,0°C/100m): ${tLee.toFixed(1).replace('.', ',')}°C`
        };
      }
    }
  ];

  function renderFormulaLibraryInto(prefix) {
    const grid = $(`#${prefix}FormulaGrid`);
    const detail = $(`#${prefix}FormulaDetailBox`);
    if (!grid || !detail) return;

    const catKey = prefix + 'FormulaCat';
    const searchKey = prefix + 'FormulaSearch';
    const activeKey = prefix + 'FormulaActiveId';

    const cat = ui[catKey] || 'all';
    const q = stripAccents(ui[searchKey] || '');
    $$(`#${prefix}FormulaCatTabs .cat-mini`).forEach((b) => b.classList.toggle('active', b.dataset.fcat === cat));

    const items = GEO_FORMULA_LIBRARY.filter((f) => {
      if (cat !== 'all' && f.cat !== cat) return false;
      if (!q) return true;
      return stripAccents(f.name + ' ' + f.formula + ' ' + f.catLabel + ' ' + f.unitTrap).includes(q);
    });

    if (!items.length) {
      grid.innerHTML = '<div class="muted small" style="grid-column:1/-1;padding:10px 2px;">Không tìm thấy công thức khớp từ khóa.</div>';
      detail.innerHTML = '';
      return;
    }

    if (!ui[activeKey] || !items.some((f) => f.id === ui[activeKey])) {
      ui[activeKey] = items[0].id;
    }

    grid.innerHTML = items
      .map(
        (f) => `
        <button type="button" class="sa-formula-pill ${f.id === ui[activeKey] ? 'active' : ''}" data-fid="${esc(f.id)}">
          <span class="sa-fp-ico" aria-hidden="true">${f.svg}</span>
          <span class="sa-fp-name">${esc(f.name)}</span>
          <span class="sa-fp-tag">${esc(f.unit)}</span>
        </button>`
      )
      .join('');

    $$('[data-fid]', grid).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui[activeKey] = btn.dataset.fid;
        renderFormulaLibraryInto(prefix);
      });
    });

    const cur = items.find((f) => f.id === ui[activeKey]) || items[0];
    detail.innerHTML = `
      <div class="sa-fd-top">
        <div class="sa-fd-title-wrap">
          <span class="sa-fp-ico is-lg" aria-hidden="true">${cur.svg}</span>
          <div>
            <span class="pill-soft grade-pill-10" style="margin-bottom:4px;">${esc(cur.catLabel)} · Đơn vị: ${esc(cur.unit)}</span>
            <h3>${esc(cur.name)}</h3>
          </div>
        </div>
      </div>

      <div class="sa-fd-formula-box">
        <span class="sa-fd-flabel">CÔNG THỨC CHUẨN</span>
        <div class="sa-fd-fexpr">${esc(cur.formula)}</div>
      </div>

      <div class="sa-fd-cols">
        <div class="sa-fd-info">
          <div class="sa-fd-tip">
            <strong>⚠️ Lưu ý đổi đơn vị &amp; tránh bẫy đề:</strong>
            <p>${esc(cur.unitTrap)}</p>
          </div>
          <div class="sa-fd-example">
            <strong>💡 ${esc(cur.example.split(':')[0])}:</strong>
            <p>${esc(cur.example.split(':').slice(1).join(':').trim())}</p>
          </div>
        </div>

        <div class="sa-fd-calc">
          <div class="sa-fd-calc-head">
            <strong>🧮 Tính thử ngay công thức này</strong>
            <button type="button" class="text-btn" id="${prefix}FormulaFillSampleBtn">Điền số mẫu</button>
          </div>
          <div class="sa-fd-inputs">
            ${cur.inputs
              .map(
                (inp, idx) => `
                <div class="control-group">
                  <label for="${prefix}FInp${idx}">${esc(inp.label)}</label>
                  <input type="text" inputmode="decimal" id="${prefix}FInp${idx}" class="text-input" placeholder="${esc(inp.ph)}" />
                </div>`
              )
              .join('')}
          </div>
          <button type="button" class="btn btn-primary btn-sm" id="${prefix}FormulaComputeBtn" style="width:100%;margin-top:8px;">▶ Tính kết quả &amp; Quy đổi 4 ô phiếu thi</button>
          <div class="sa-fd-calc-out" id="${prefix}FormulaCalcOut">Nhập số liệu hoặc bấm <strong>Điền số mẫu</strong> để xem phép tính từng bước.</div>
        </div>
      </div>`;

    const runCalc = () => {
      const out = $(`#${prefix}FormulaCalcOut`);
      if (!out) return;
      const vals = cur.inputs.map((_, idx) => {
        const raw = String($(`#${prefix}FInp${idx}`)?.value || '').trim().replace(/\s+/g, '').replace(',', '.');
        return { raw, num: Number(raw) };
      });
      if (vals.some((x) => !x.raw || Number.isNaN(x.num))) {
        out.innerHTML = '<span style="color:#dc2626;font-weight:700;">⚠️ Vui lòng nhập đầy đủ giá trị số hợp lệ (chấp nhận cả dấu phẩy và dấu chấm).</span>';
        return;
      }
      const res = cur.compute(vals.map((x) => x.num));
      if (res.err) {
        out.innerHTML = `<span style="color:#dc2626;font-weight:700;">⚠️ ${esc(res.err)}</span>`;
        return;
      }
      const r1 = String(Number(res.val.toFixed(1))).replace('.', ',');
      const r0 = String(Math.round(res.val));
      out.innerHTML = `
        <div><strong>Phép tính:</strong> ${esc(res.steps)}</div>
        <div class="small muted" style="margin-top:5px;">Tô phiếu thi (tối đa 4 kí tự): làm tròn 1 chữ số TP <code>${esc(r1)}</code> · làm tròn hàng đơn vị <code>${esc(r0)}</code></div>`;
    };

    $(`#${prefix}FormulaComputeBtn`)?.addEventListener('click', runCalc);
    $(`#${prefix}FormulaFillSampleBtn`)?.addEventListener('click', () => {
      cur.inputs.forEach((inp, idx) => {
        const el = $(`#${prefix}FInp${idx}`);
        if (el) el.value = inp.sample;
      });
      runCalc();
    });
  }

  function renderSaFormulaLibrary() {
    renderFormulaLibraryInto('sa');
  }

  function renderSkillsFormulaLibrary() {
    renderFormulaLibraryInto('sk');
  }

  function renderShortAnswer() {
    renderSaFormulaLibrary();
    $$('#saCategoryTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.cat === ui.saCategory));
    const saGrade = ui.saGrade || 'all';
    $$('#saGradeTabs .cat-mini').forEach((b) => b.classList.toggle('active', b.dataset.sagrade === saGrade));
    const list = getAllSaQuestions().filter(
      (q) => (ui.saCategory === 'all' || q.category === ui.saCategory) && (saGrade === 'all' || String(q.grade) === String(saGrade))
    );
    const wrap = $('#saList');
    if (!list.length) {
      wrap.innerHTML = '<div class="card" style="text-align:center;padding:24px;"><p class="muted">Chưa có câu Trả lời ngắn khớp bộ lọc khối/dạng bài này.</p></div>';
      return;
    }

    wrap.innerHTML = list
      .map((q, idx) => {
        const val = ui.saInputs[q.id] || '';
        const graded = Boolean(ui.saGraded[q.id]);
        const isCorrect = graded && checkShortAnswer(q, val);
        const stdAns = q.numericAnswer !== null ? `${String(q.numericAnswer).replace('.', ',')}${q.unit ? ' ' + q.unit : ''}` : q.acceptedText[0];

        return `
          <div class="question-card ${gradeCardClass(q.grade)}">
            <div class="q-meta">
              <div class="q-badges">
                <span class="pill-soft ${gradePillClass(q.grade)}">Bài ${idx + 1} · Địa ${esc(q.grade)}</span>
                <span class="pill-soft pill-level-th">${esc(q.category)}</span>
                <span class="pill-soft" style="background:#f1f4f2;color:#475569;">${esc(q.topic)}</span>
              </div>
              ${
                graded
                  ? `<span class="pill-soft ${isCorrect ? 'pill-level-nb' : 'pill-danger'}">${isCorrect ? '✅ Chính xác!' : '❌ Chưa chính xác'}</span>`
                  : ''
              }
            </div>
            ${renderRichQuestionTextAndMedia(q, q.stem, { stemClass: 'q-stem' })}
            <div class="sa-input-row">
              <div class="sa-char-wrap">
                <input type="text" inputmode="decimal" maxlength="4" class="text-input sa-4char-input" data-sa-inp="${esc(q.id)}" value="${esc(val.slice(0, 4))}" placeholder="${esc(q.placeholder)}" />
                <span class="sa-char-counter" data-sa-cnt="${esc(q.id)}">${val.slice(0, 4).length}/4</span>
              </div>
              ${q.unit ? `<span class="muted small">Đơn vị: <strong>${esc(q.unit)}</strong></span>` : ''}
              <button class="btn btn-primary btn-sm" data-sa-check="${esc(q.id)}" type="button">Kiểm tra &amp; Xem giải</button>
            </div>
            ${
              graded
                ? `<div class="sa-steps-box" style="border-color:${isCorrect ? '#b4dfc4' : '#ebbaba'};background:${isCorrect ? 'var(--success-bg)' : 'var(--danger-bg)'};">
                    <div><strong>Đáp án chuẩn:</strong> <code>${esc(stdAns)}</code></div>
                    <div style="margin-top:6px;"><strong>Hướng dẫn giải từng bước:</strong></div>
                    <ol>${q.steps.map((s) => `<li>${esc(s)}</li>`).join('')}</ol>
                  </div>`
                : ''
            }
          </div>`;
      })
      .join('');

    $$('[data-sa-inp]', wrap).forEach((inp) => {
      inp.addEventListener('input', () => {
        if (inp.value.length > 4) inp.value = inp.value.slice(0, 4);
        ui.saInputs[inp.dataset.saInp] = inp.value;
        const cnt = wrap.querySelector(`[data-sa-cnt="${inp.dataset.saInp}"]`);
        if (cnt) cnt.textContent = `${inp.value.length}/4`;
      });
    });

    $$('[data-sa-check]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.saGraded[btn.dataset.saCheck] = true;
        renderShortAnswer();
      });
    });
  }

  function gradeAllShortAnswer() {
    const list = getAllSaQuestions().filter((q) => ui.saCategory === 'all' || q.category === ui.saCategory);
    let right = 0;
    const saWrongItems = [];
    list.forEach((q) => {
      ui.saGraded[q.id] = true;
      const stuVal = ui.saInputs[q.id] || '';
      if (checkShortAnswer(q, stuVal)) right++;
      else {
        saWrongItems.push({
          id: q.id,
          qType: 'short_answer',
          type: 'tra-loi-ngan',
          grade: q.grade || '12',
          topic: q.topic || q.category || 'Trả lời ngắn',
          stem: q.stem,
          numericAnswer: q.numericAnswer ?? null,
          studentAnswer: stuVal,
          displayAnswer: q.displayAnswer || (q.numericAnswer !== null ? `${String(q.numericAnswer).replace('.', ',')}${q.unit ? ' ' + q.unit : ''}` : (q.acceptedText && q.acceptedText[0]) || ''),
          explanation: (q.steps || []).join(' → ')
        });
      }
    });
    const on10 = list.length ? Number(((right / list.length) * 10).toFixed(2)) : 0;
    const saElapsed = Math.max(10, Math.round((Date.now() - (ui.saStartTime || Date.now())) / 1000));
    const examTitle = `Bài kiểm tra Trả lời ngắn (${ui.saCategory === 'all' ? 'Tất cả dạng bài' : ui.saCategory})`;
    const res = Store.recordPracticeResult(on10, saElapsed, 'tra-loi-ngan', {
      examKey: 'tra-loi-ngan-' + ui.saCategory,
      examTitle,
      wrongItems: saWrongItems
    });
    const sumEl = $('#saScoreSummary');
    sumEl.className = 'score-summary-card';
    sumEl.innerHTML = `
      <div>
        <div class="small" style="opacity:0.85;">KẾT QUẢ BÀI TẬP TRẢ LỜI NGẮN</div>
        <div class="score-big">${right} / ${list.length} câu đúng (${on10} đ)</div>
        <div class="small">+${res.earned}đ BXH${res.completedOnTime ? ' (+2đ đúng hạn!)' : ''}</div>
      </div>
      <span class="pill-soft" style="background:rgba(255,255,255,0.16);color:#fff;">Đã mở lời giải chi tiết</span>
    `;
    renderHeader();
    renderShortAnswer();
    toast(`Đúng ${right}/${list.length} câu Trả lời ngắn!`, 'success');

    openScoreCelebrationModal({
      examTitle,
      scoreOn10: on10,
      rightLabel: `${right}/${list.length} câu`,
      wrongLabel: `${Math.max(0, list.length - right)} câu`,
      elapsedSec: saElapsed,
      earned: res.earned,
      completedOnTime: res.completedOnTime,
      onRetry: () => {
        ui.saInputs = {};
        ui.saGraded = {};
        ui.saStartTime = Date.now();
        $('#saScoreSummary').classList.add('hidden');
        renderShortAnswer();
      }
    });
  }

  // ==================== 6. KHO HÌNH ẢNH (ATLAT 31 TRANG 2025 & BIỂU ĐỒ) ====================
  function applyAtlasTransform() {
    const canvas = $('#atlasCanvas');
    canvas.style.transform = `translate(${ui.atlasPanX}px, ${ui.atlasPanY}px) scale(${ui.atlasZoom})`;
    $('#atlasZoomLabel').textContent = Math.round(ui.atlasZoom * 100) + '%';
  }

  function renderProvinceLookup(show) {
    const wrap = $('#atlasProvinceLookupWrap');
    if (!wrap) return;
    if (!show || !Array.isArray(window.PROVINCES_2025)) {
      wrap.innerHTML = '';
      return;
    }
    const q = stripAccents(ui.provinceQuery || '');
    const list = window.PROVINCES_2025.filter(
      (p) => !q || stripAccents(p.name + ' ' + p.region).includes(q)
    );
    wrap.innerHTML = `
      <div class="province-lookup-card">
        <div class="card-head wrap-head" style="margin-bottom:10px;">
          <div>
            <h4 style="margin:0;">📋 Tra cứu nhanh 34 tỉnh/thành phố &amp; 6 vùng KT–XH (Niên giám 2024 — Trang 5 Atlat)</h4>
            <span class="muted small">Tổng 34 đơn vị hành chính sau sáp nhập · Tự tính mật độ dân số</span>
          </div>
          <input type="search" id="provinceLookupInput" class="text-input" value="${esc(ui.provinceQuery)}" placeholder="Tìm tỉnh, TP hoặc vùng..." style="width:230px;min-height:36px;" />
        </div>
        <div class="table-responsive" style="max-height:260px;overflow-y:auto;">
          <table class="data-table">
            <thead>
              <tr><th>TT</th><th>Tỉnh / Thành phố</th><th>Vùng KT–XH (6 vùng mới)</th><th>Diện tích (km²)</th><th>Dân số (nghìn)</th><th>Mật độ (ng/km²)</th></tr>
            </thead>
            <tbody>
              ${list
                .map((p, i) => {
                  const density = Math.round((p.pop * 1000) / p.area);
                  return `<tr><td>${i + 1}</td><td><strong>${esc(p.name)}</strong></td><td>${esc(p.region)}</td><td>${p.area.toLocaleString('vi-VN')}</td><td>${p.pop.toLocaleString('vi-VN')}</td><td><strong>${density.toLocaleString('vi-VN')}</strong></td></tr>`;
                })
                .join('')}
            </tbody>
          </table>
        </div>
      </div>`;

    const inp = $('#provinceLookupInput');
    if (inp) {
      inp.addEventListener('input', (e) => {
        ui.provinceQuery = e.target.value;
        const pos = e.target.selectionStart;
        renderProvinceLookup(true);
        const reInp = $('#provinceLookupInput');
        if (reInp) {
          reInp.focus();
          reInp.setSelectionRange(pos, pos);
        }
      });
    }
  }

  function renderAtlas() {
    $$('#atlasCatPills .cat-mini').forEach((b) => b.classList.toggle('active', b.dataset.acat === ui.atlasCat));

    const q = stripAccents(ui.atlasSearch);
    const pages = ATLAS.filter((p) => {
      if (ui.atlasCat !== 'all' && p.category !== ui.atlasCat) return false;
      if (!q) return true;
      return stripAccents(p.pageNo + ' ' + p.title + ' ' + p.subtitle + ' ' + p.category).includes(q);
    });
    if (pages.length && !pages.some((p) => p.id === ui.activeAtlasId)) {
      ui.activeAtlasId = pages[0].id;
    }

    const listEl = $('#atlasPageList');
    if (!pages.length) {
      listEl.innerHTML = '<p class="muted small">Không tìm thấy trang Atlat phù hợp.</p>';
    } else {
      listEl.innerHTML = pages
        .map(
          (p) => `
          <button class="lesson-item ${p.id === ui.activeAtlasId ? 'active' : ''}" data-atlas-id="${esc(p.id)}" type="button">
            <strong>${esc(p.pageNo)}: ${esc(p.title)}</strong>
            <small>${esc(p.category)}${p.hotspots && p.hotspots.length ? ` · 🎯 ${p.hotspots.length} Hotspot` : ''}</small>
          </button>`
        )
        .join('');
    }

    const curPage = ATLAS.find((p) => p.id === ui.activeAtlasId) || ATLAS[0];
    $('#atlasCurrentTitle').textContent = `${curPage.pageNo}: ${curPage.title}`;
    $('#atlasCurrentSub').textContent = curPage.subtitle;

    const pinsHtml =
      ui.atlasShowHotspots && curPage.hotspots && curPage.hotspots.length
        ? curPage.hotspots
            .map(
              (h, i) => `
              <button class="atlas-html-pin hotspot-pin" data-hotspot="${esc(h.id)}" style="left:${h.xPct}%;top:${h.yPct}%;" type="button">
                <span class="atlas-pin-dot" style="background:${h.color};color:${h.color};"><span style="color:#fff;">${i + 1}</span></span>
                <span class="atlas-pin-tag">${esc(h.label)}</span>
              </button>`
            )
            .join('')
        : '';

    $('#atlasCanvas').innerHTML = `
      <div class="atlas-img-frame" id="atlasImgFrame">
        <img src="${esc(curPage.img)}?v=202607" alt="${esc(curPage.pageNo + ' - ' + curPage.title)}" class="atlas-page-img" id="atlasMainImg" draggable="false" />
        ${pinsHtml}
      </div>`;
    applyAtlasTransform();

    // Tự động tìm đường dẫn dự phòng nếu người dùng tải thư mục atlat/ lên sai cấp trên GitHub
    const mainImg = $('#atlasMainImg');
    if (mainImg) {
      const fileName = curPage.img.split('/').pop();
      const fallbacks = [
        `atlat/${fileName}?v=202607`,
        `assets/${fileName}?v=202607`,
        `${fileName}?v=202607`
      ];
      let fbIdx = 0;
      mainImg.addEventListener('error', () => {
        if (fbIdx < fallbacks.length) {
          mainImg.src = fallbacks[fbIdx++];
        } else {
          const frame = $('#atlasImgFrame');
          if (frame) {
            frame.innerHTML = `
              <div style="padding:24px;max-width:440px;text-align:center;">
                <strong style="color:var(--danger);display:block;margin-bottom:6px;">Chưa tải được ảnh ${esc(curPage.pageNo)} (${esc(fileName)})</strong>
                <p class="muted small" style="margin:0;">Trên GitHub, bạn cần tải đủ thư mục <code>assets/atlat/</code> (31 ảnh, tổng chỉ 8,9 MB) vào đúng thư mục <code>assets</code> của repository nhé!</p>
              </div>`;
          }
        }
      });
    }

    const hsCard = $('#atlasHotspotCard');
    if (!curPage.hotspots || !curPage.hotspots.length) {
      hsCard.innerHTML = `<p class="muted small" style="margin:0;">📖 <strong>${esc(curPage.pageNo)} — ${esc(curPage.title)}:</strong> Phóng to (+ / cuộn chuột) và kéo thả để đọc rõ từng chi tiết, kí hiệu và biểu đồ số liệu năm 2024–2025 trên trang Atlat chuẩn.</p>`;
    }

    renderProvinceLookup(Boolean(curPage.showProvinceTable));

    $$('[data-atlas-id]', listEl).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.activeAtlasId = btn.dataset.atlasId;
        ui.atlasZoom = 1;
        ui.atlasPanX = 0;
        ui.atlasPanY = 0;
        $('#atlasHotspotCard').innerHTML = '<p class="muted small" style="margin:0;">👆 Chạm vào các điểm Hotspot đánh số trên trang Atlat để xem giải thích hoặc làm câu hỏi thực hành.</p>';
        renderAtlas();
        if (window.innerWidth <= 900) {
          $('#atlasViewport')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }
      });
    });

    $$('.hotspot-pin', $('#atlasCanvas')).forEach((pin) => {
      pin.addEventListener('click', (e) => {
        e.stopPropagation();
        const hs = (curPage.hotspots || []).find((h) => h.id === pin.dataset.hotspot);
        if (hs) renderHotspotDetail(hs);
      });
    });
  }

  function renderHotspotDetail(hs) {
    const box = $('#atlasHotspotCard');
    if (!ui.atlasQuizMode) {
      box.innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:6px;">
          <strong style="font-size:0.98rem;color:var(--primary-dark);">📍 ${esc(hs.label)}</strong>
          <button class="btn btn-warm btn-sm" id="tryHotspotQuizBtn" type="button">🎯 Làm câu hỏi điểm này</button>
        </div>
        <p style="margin:0;">${esc(hs.info)}</p>
      `;
      $('#tryHotspotQuizBtn').addEventListener('click', () => {
        ui.atlasQuizMode = true;
        $('#atlasQuizModeToggle').checked = true;
        renderHotspotDetail(hs);
      });
      return;
    }

    const q = hs.quiz;
    const letters = ['A', 'B', 'C', 'D'];
    box.innerHTML = `
      <div>
        <span class="pill-soft pill-level-vd">🎯 Bài tập đọc Atlat (Hotspot · ${esc(hs.label)})</span>
        <p class="q-stem" style="margin:8px 0 10px;">${esc(q.q)}</p>
        <div class="options-grid">
          ${q.options
            .map(
              (op, i) => `
              <button class="option-btn" data-hs-opt="${i}" type="button">
                <span class="opt-letter">${letters[i]}</span>
                <span>${esc(op)}</span>
              </button>`
            )
            .join('')}
        </div>
        <div id="hsQuizFeedback" style="margin-top:10px;"></div>
      </div>`;

    $$('[data-hs-opt]', box).forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.dataset.hsOpt);
        const ok = idx === q.answer;
        $$('[data-hs-opt]', box).forEach((b, i) => {
          b.disabled = true;
          if (i === q.answer) b.classList.add('correct');
          else if (i === idx) b.classList.add('wrong');
        });
        $('#hsQuizFeedback').innerHTML = `
          <div class="explanation-box">
            <strong>${ok ? '✅ Chính xác! +2 điểm đọc Atlat.' : `❌ Chưa đúng. Đáp án là ${letters[q.answer]}.`}</strong> ${esc(hs.info)}
          </div>`;
        if (ok) {
          Store.recordPracticeResult(9.0, 25, 'kho-hinh-anh');
          const b = Store.awardBadge('atlat');
          if (b) toast(`🏅 Mở khóa huy hiệu: ${b.name}!`, 'success');
          renderHeader();
        }
      });
    });
  }

  function showChartTooltip(e, html) {
    const tip = $('#chartTooltip');
    tip.innerHTML = html;
    tip.classList.remove('hidden');
    const clientX = e.touches ? e.touches[0].clientX : e.clientX;
    const clientY = e.touches ? e.touches[0].clientY : e.clientY;
    const x = Math.min(window.innerWidth - 230, Math.max(12, clientX + 12));
    const y = Math.max(12, clientY - 52);
    tip.style.left = x + 'px';
    tip.style.top = y + 'px';
  }

  function hideChartTooltip() {
    $('#chartTooltip').classList.add('hidden');
  }

  function renderInteractiveChart() {
    const selWrap = $('#chartSelector');
    selWrap.innerHTML = CHARTS.map(
      (c) => `<button class="tab-pill ${c.id === ui.activeChartId ? 'active' : ''}" data-chart-id="${esc(c.id)}" type="button">${esc(c.typeLabel)}</button>`
    ).join('');

    $$('[data-chart-id]', selWrap).forEach((b) => {
      b.addEventListener('click', () => {
        ui.activeChartId = b.dataset.chartId;
        ui.atlasVisitedCharts.add(ui.activeChartId);
        if (ui.atlasVisitedCharts.size >= 3) {
          const badge = Store.awardBadge('chart');
          if (badge) toast(`🏅 Mở khóa huy hiệu: ${badge.name}!`, 'success');
        }
        renderInteractiveChart();
      });
    });

    const chart = CHARTS.find((c) => c.id === ui.activeChartId) || CHARTS[0];
    ui.atlasVisitedCharts.add(chart.id);
    $('#activeChartTitle').textContent = chart.title;
    $('#activeChartSubtitle').textContent = chart.subtitle;
    $('#activeChartTypeBadge').textContent = chart.typeLabel;

    const stage = $('#interactiveChartWrap');
    let svg = '';
    const calmColors = ['#235d5b', '#255b8a', '#2f6f4e', '#9a3f2e', '#b97a2e', '#64748b'];

    if (chart.type === 'bar') {
      const W = 640, H = 340, padL = 62, padB = 64, padT = 26, padR = 20;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const rawMax = Math.max(...chart.values);
      const niceStep = rawMax > 1000 ? 500 : rawMax > 100 ? 50 : 5;
      const maxVal = Math.ceil(rawMax / niceStep) * niceStep;
      const stepX = plotW / chart.labels.length;
      const barW = Math.min(54, stepX * 0.58);

      let grid = '';
      for (let g = 0; g <= 5; g++) {
        const v = Math.round((maxVal / 5) * g);
        const y = padT + plotH - (v / maxVal) * plotH;
        grid += `<line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="#e2e8e4" stroke-dasharray="3,3"/>
                 <text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="11" fill="#64748b">${v}</text>`;
      }

      const bars = chart.labels
        .map((lb, i) => {
          const val = chart.values[i];
          const bh = (val / maxVal) * plotH;
          const x = padL + i * stepX + (stepX - barW) / 2;
          const y = padT + plotH - bh;
          return `
            <g class="chart-hover-target" data-tip="<strong>${esc(lb)}</strong><br/>Giá trị: <b>${val.toLocaleString('vi-VN')} ${esc(chart.unit)}</b>">
              <rect x="${x}" y="${y}" width="${barW}" height="${bh}" rx="6" fill="${calmColors[i % calmColors.length]}" style="cursor:pointer;"/>
              <text x="${x + barW / 2}" y="${y - 7}" text-anchor="middle" font-size="11" font-weight="700" fill="#1e293b">${val}</text>
              <text x="${x + barW / 2}" y="${padT + plotH + 18}" text-anchor="middle" font-size="10" fill="#475569">${esc(lb.length > 15 ? lb.slice(0, 14) + '…' : lb)}</text>
            </g>`;
        })
        .join('');
      svg = `<svg viewBox="0 0 ${W} ${H}">${grid}<line x1="${padL}" y1="${padT + plotH}" x2="${W - padR}" y2="${padT + plotH}" stroke="#64748b" stroke-width="1.5"/>${bars}</svg>`;
    } else if (chart.type === 'line') {
      const W = 640, H = 340, padL = 58, padB = 52, padT = 36, padR = 26;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const allVals = chart.series.flatMap((s) => s.data);
      const minVal = 0;
      const maxVal = Math.ceil(Math.max(...allVals) / 50) * 50;
      const xFor = (i) => padL + (i / (chart.labels.length - 1)) * plotW;
      const yFor = (v) => padT + plotH - ((v - minVal) / (maxVal - minVal)) * plotH;

      let grid = '';
      for (let g = 0; g <= 5; g++) {
        const v = Math.round((maxVal / 5) * g);
        const y = yFor(v);
        grid += `<line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="#e2e8e4" stroke-dasharray="3,3"/>
                 <text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="11" fill="#64748b">${v}</text>`;
      }
      const xLabels = chart.labels
        .map((lb, i) => `<text x="${xFor(i)}" y="${padT + plotH + 22}" text-anchor="middle" font-size="11.5" fill="#475569">${esc(lb)}</text>`)
        .join('');

      const lines = chart.series
        .map((s, si) => {
          const col = calmColors[si];
          const pts = s.data.map((v, i) => `${xFor(i)},${yFor(v)}`).join(' ');
          const dots = s.data
            .map(
              (v, i) => `
              <circle class="chart-hover-target" cx="${xFor(i)}" cy="${yFor(v)}" r="6.5" fill="${col}" stroke="#fff" stroke-width="2" style="cursor:pointer;"
                data-tip="<strong>${esc(s.name)}</strong><br/>Năm ${esc(chart.labels[i])}: <b>${v} ${esc(chart.unit)}</b>"/>`
            )
            .join('');
          return `<polyline points="${pts}" fill="none" stroke="${col}" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>${dots}`;
        })
        .join('');

      const legend = chart.series
        .map(
          (s, i) => `<rect x="${padL + i * 215}" y="8" width="14" height="10" rx="3" fill="${calmColors[i]}"/><text x="${padL + 20 + i * 215}" y="17" font-size="11" font-weight="600" fill="#334155">${esc(s.name)}</text>`
        )
        .join('');
      svg = `<svg viewBox="0 0 ${W} ${H}">${legend}${grid}${xLabels}<line x1="${padL}" y1="${padT + plotH}" x2="${W - padR}" y2="${padT + plotH}" stroke="#64748b" stroke-width="1.5"/>${lines}</svg>`;
    } else if (chart.type === 'pie') {
      const W = 560, H = 330, cx = 185, cy = 165, r = 118;
      let startAngle = -Math.PI / 2;
      const total = chart.slices.reduce((a, b) => a + b.value, 0);

      const wedges = chart.slices
        .map((sl, i) => {
          const col = calmColors[i % calmColors.length];
          const angle = (sl.value / total) * Math.PI * 2;
          const endAngle = startAngle + angle;
          const x1 = cx + r * Math.cos(startAngle), y1 = cy + r * Math.sin(startAngle);
          const x2 = cx + r * Math.cos(endAngle), y2 = cy + r * Math.sin(endAngle);
          const large = angle > Math.PI ? 1 : 0;
          const mid = startAngle + angle / 2;
          const lx = cx + r * 0.64 * Math.cos(mid), ly = cy + r * 0.64 * Math.sin(mid);
          const d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z`;
          startAngle = endAngle;
          return `
            <g class="chart-hover-target" data-tip="<strong>${esc(sl.label)}</strong><br/>Tỉ trọng: <b>${sl.value}%</b>">
              <path d="${d}" fill="${col}" stroke="#ffffff" stroke-width="2.5" style="cursor:pointer;"/>
              <text x="${lx}" y="${ly}" text-anchor="middle" font-size="12" font-weight="800" fill="#ffffff">${sl.value}%</text>
            </g>`;
        })
        .join('');

      const legend = chart.slices
        .map(
          (sl, i) => `
          <rect x="336" y="${84 + i * 36}" width="16" height="16" rx="4" fill="${calmColors[i % calmColors.length]}"/>
          <text x="360" y="${97 + i * 36}" font-size="12" font-weight="600" fill="#1e293b">${esc(sl.label)} (${sl.value}%)</text>`
        )
        .join('');
      svg = `<svg viewBox="0 0 ${W} ${H}">${wedges}${legend}</svg>`;
    } else if (chart.type === 'area') {
      const W = 640, H = 340, padL = 52, padB = 48, padT = 38, padR = 20;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const xFor = (i) => padL + (i / (chart.labels.length - 1)) * plotW;
      const yFor = (v) => padT + plotH - (v / 100) * plotH;
      const areaColors = ['#2f6f4e', '#9a3f2e', '#b97a2e', '#255b8a'];

      const n = chart.labels.length;
      let lower = new Array(n).fill(0);
      const polys = chart.series
        .map((s, si) => {
          const col = areaColors[si % areaColors.length];
          const upper = lower.map((lv, i) => lv + s.data[i]);
          const topPts = upper.map((v, i) => `${xFor(i)},${yFor(v)}`);
          const botPts = lower.map((v, i) => `${xFor(i)},${yFor(v)}`).reverse();
          const d = `M ${topPts.join(' L ')} L ${botPts.join(' L ')} Z`;
          const markers = s.data
            .map((v, i) => {
              const midY = yFor((lower[i] + upper[i]) / 2);
              return `
                <circle class="chart-hover-target" cx="${xFor(i)}" cy="${midY}" r="6" fill="#fff" stroke="${col}" stroke-width="2.5" style="cursor:pointer;"
                  data-tip="<strong>${esc(s.name)}</strong><br/>Năm ${esc(chart.labels[i])}: <b>${v}%</b>"/>`;
            })
            .join('');
          lower = upper;
          return `<path d="${d}" fill="${col}" fill-opacity="0.72" stroke="#fff" stroke-width="1.5"/>${markers}`;
        })
        .join('');

      const xLabels = chart.labels
        .map((lb, i) => `<text x="${xFor(i)}" y="${padT + plotH + 22}" text-anchor="middle" font-size="11.5" font-weight="600" fill="#475569">${esc(lb)}</text>`)
        .join('');
      const yTicks = [0, 25, 50, 75, 100]
        .map((v) => `<text x="${padL - 8}" y="${yFor(v) + 4}" text-anchor="end" font-size="11" fill="#64748b">${v}%</text>`)
        .join('');
      const legend = chart.series
        .map(
          (s, i) => `<rect x="${padL + (i % 2) * 285}" y="${4 + Math.floor(i / 2) * 16}" width="12" height="9" rx="3" fill="${areaColors[i % areaColors.length]}"/><text x="${padL + 17 + (i % 2) * 285}" y="${12 + Math.floor(i / 2) * 16}" font-size="10.5" font-weight="600" fill="#334155">${esc(s.name)}</text>`
        )
        .join('');
      svg = `<svg viewBox="0 0 ${W} ${H}">${legend}${yTicks}${polys}${xLabels}</svg>`;
    }

    stage.innerHTML = svg;

    $$('.chart-hover-target', stage).forEach((el) => {
      el.addEventListener('mousemove', (e) => showChartTooltip(e, el.dataset.tip));
      el.addEventListener('click', (e) => showChartTooltip(e, el.dataset.tip));
      el.addEventListener('mouseleave', hideChartTooltip);
    });

    let tableHtml = '';
    if (chart.type === 'bar') {
      tableHtml = `<table class="data-table"><thead><tr><th>Vùng kinh tế</th><th>Giá trị (${esc(chart.unit)})</th></tr></thead><tbody>${chart.labels
        .map((l, i) => `<tr><td>${esc(l)}</td><td><strong>${chart.values[i]}</strong></td></tr>`)
        .join('')}</tbody></table>`;
    } else if (chart.type === 'pie') {
      tableHtml = `<table class="data-table"><thead><tr><th>Khu vực kinh tế</th><th>Tỉ trọng (%)</th></tr></thead><tbody>${chart.slices
        .map((s) => `<tr><td>${esc(s.label)}</td><td><strong>${s.value}%</strong></td></tr>`)
        .join('')}</tbody></table>`;
    } else {
      tableHtml = `<table class="data-table"><thead><tr><th>Chỉ tiêu</th>${chart.labels.map((y) => `<th>${esc(y)}</th>`).join('')}</tr></thead><tbody>${chart.series
        .map((s) => `<tr><td>${esc(s.name)}</td>${s.data.map((d) => `<td>${d}</td>`).join('')}</tr>`)
        .join('')}</tbody></table>`;
    }
    $('#chartDataTableWrap').innerHTML = tableHtml;
    $('#chartAnalysisBox').innerHTML = `<strong>📌 Nhận xét trọng tâm:</strong> ${esc(chart.analysis)}`;
  }

  function renderThematicGallery() {
    $$('#galleryFilters .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.gcat === ui.galleryCat));
    const items = ATLAS.filter((p) => ui.galleryCat === 'all' || p.category === ui.galleryCat);
    const grid = $('#thematicGalleryGrid');
    grid.innerHTML = items
      .map(
        (p) => `
        <article class="gallery-card">
          <div class="gallery-thumb"><img src="${esc(p.img)}?v=202607" alt="${esc(p.title)}" loading="lazy" /></div>
          <div class="gallery-body">
            <span class="pill-soft" style="align-self:flex-start;">${esc(p.category)} · ${esc(p.pageNo)}</span>
            <h3 style="margin:4px 0 0;font-size:0.96rem;">${esc(p.title)}</h3>
            <p class="muted small" style="margin:0 0 10px;flex:1;">${esc(p.subtitle)}</p>
            <button class="btn btn-primary btn-sm" data-open-atlas="${esc(p.id)}" type="button">🔍 Mở trang Atlat</button>
          </div>
        </article>`
      )
      .join('');

    $$('[data-open-atlas]', grid).forEach((b) => {
      b.addEventListener('click', () => {
        ui.activeAtlasId = b.dataset.openAtlas;
        ui.mediaSub = 'atlas';
        ui.atlasZoom = 1;
        ui.atlasPanX = 0;
        ui.atlasPanY = 0;
        switchMediaSub('atlas');
      });
    });
  }

  function renderGeoDataTablesHub() {
    const wrap = $('#geoDataTablesHub');
    if (!wrap) return;
    wrap.innerHTML = CHARTS.map((chart) => {
      let tbl = '';
      if (chart.type === 'bar') {
        tbl = `<table class="data-table"><thead><tr><th>Đối tượng / Vùng</th><th>Giá trị (${esc(chart.unit)})</th></tr></thead><tbody>${chart.labels
          .map((l, i) => `<tr><td>${esc(l)}</td><td><strong>${chart.values[i]}</strong></td></tr>`)
          .join('')}</tbody></table>`;
      } else if (chart.type === 'pie') {
        tbl = `<table class="data-table"><thead><tr><th>Khu vực</th><th>Tỉ trọng (%)</th></tr></thead><tbody>${chart.slices
          .map((s) => `<tr><td>${esc(s.label)}</td><td><strong>${s.value}%</strong></td></tr>`)
          .join('')}</tbody></table>`;
      } else {
        tbl = `<table class="data-table"><thead><tr><th>Chỉ tiêu</th>${chart.labels.map((y) => `<th>${esc(y)}</th>`).join('')}</tr></thead><tbody>${chart.series
          .map((s) => `<tr><td>${esc(s.name)}</td>${s.data.map((d) => `<td>${d}</td>`).join('')}</tr>`)
          .join('')}</tbody></table>`;
      }
      return `
        <div class="v2-table-card">
          <div class="card-head wrap-head" style="margin-bottom:8px;">
            <div>
              <h4>${esc(chart.title)}</h4>
              <div class="muted small">${esc(chart.subtitle || '')}</div>
            </div>
            <span class="pill-soft grade-pill-11">${esc(chart.typeLabel)}</span>
          </div>
          <div class="table-responsive" style="margin-bottom:8px;">${tbl}</div>
          <div class="chart-analysis-box" style="margin-top:6px;"><strong>📌 Nhận xét &amp; Chọn biểu đồ:</strong> ${esc(chart.analysis)}</div>
        </div>`;
    }).join('');
  }

  function switchMediaSub(sub) {
    ui.mediaSub = sub;
    $$('#mediaSubTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.sub === sub));
    $$('.media-subview').forEach((v) => v.classList.toggle('active', v.id === 'subview-' + sub));
    if (sub === 'atlas') renderAtlas();
    else if (sub === 'charts') renderInteractiveChart();
    else if (sub === 'tables') renderGeoDataTablesHub();
    else if (sub === 'skills') renderSkillsFormulaLibrary();
    else renderThematicGallery();
  }

  const GEO_CALC_SPECS = {
    density: { la: 'Dân số (người)', lb: 'Diện tích (km²)', unit: 'người/km²', fn: (a, b) => a / b, formula: 'Dân số / Diện tích' },
    share: { la: 'Giá trị bộ phận', lb: 'Tổng giá trị', unit: '%', fn: (a, b) => (a / b) * 100, formula: '(Giá trị bộ phận / Tổng) × 100' },
    growth: { la: 'Giá trị năm sau', lb: 'Giá trị năm gốc', unit: '%', fn: (a, b) => (a / b) * 100, formula: '(Năm sau / Năm gốc) × 100' },
    trade_bal: { la: 'Kim ngạch xuất khẩu', lb: 'Kim ngạch nhập khẩu', unit: 'triệu/tỉ USD', fn: (a, b) => a - b, formula: 'Xuất khẩu − Nhập khẩu' },
    yield: { la: 'Sản lượng (tấn)', lb: 'Diện tích (ha)', unit: 'tạ/ha', fn: (a, b) => (a * 10) / b, formula: '(Sản lượng × 10) / Diện tích' },
    temp_amp: { la: 'Nhiệt độ tháng cao nhất (°C)', lb: 'Nhiệt độ tháng thấp nhất (°C)', unit: '°C', fn: (a, b) => a - b, formula: 'Max − Min' }
  };

  function updateGeoCalcLabels() {
    const k = $('#geoCalcFormulaSelect')?.value || 'density';
    const sp = GEO_CALC_SPECS[k] || GEO_CALC_SPECS.density;
    if ($('#geoCalcLabelA')) $('#geoCalcLabelA').textContent = sp.la;
    if ($('#geoCalcLabelB')) $('#geoCalcLabelB').textContent = sp.lb;
  }

  function runGeoCalculator() {
    const k = $('#geoCalcFormulaSelect')?.value || 'density';
    const sp = GEO_CALC_SPECS[k] || GEO_CALC_SPECS.density;
    const out = $('#geoCalcOutput');
    if (!out) return;
    const rawA = String($('#geoCalcValA')?.value || '').trim().replace(/\s+/g, '').replace(',', '.');
    const rawB = String($('#geoCalcValB')?.value || '').trim().replace(/\s+/g, '').replace(',', '.');
    const a = Number(rawA);
    const b = Number(rawB);
    if (!rawA || !rawB || Number.isNaN(a) || Number.isNaN(b)) {
      out.innerHTML = '<span style="color:#dc2626;font-weight:700;">⚠️ Vui lòng nhập đầy đủ 2 giá trị số hợp lệ (chấp nhận cả dấu phẩy và chấm).</span>';
      return;
    }
    if ((k === 'density' || k === 'share' || k === 'growth' || k === 'yield') && b === 0) {
      out.innerHTML = '<span style="color:#dc2626;font-weight:700;">⚠️ Mẫu số phải khác 0.</span>';
      return;
    }
    const val = sp.fn(a, b);
    const r1 = Number(val.toFixed(1));
    const r0 = Math.round(val);
    out.innerHTML = `
      <div><strong>Công thức:</strong> ${esc(sp.formula)}</div>
      <div style="margin-top:4px;"><strong>Kết quả chính xác:</strong> <span style="color:#0f766e;font-weight:900;font-size:1.05rem;">${val.toFixed(2).replace('.', ',')} ${esc(sp.unit)}</span></div>
      <div class="small muted" style="margin-top:4px;">Làm tròn 1 chữ số thập phân (phiếu thi 4 kí tự): <code>${String(r1).replace('.', ',')}</code> · Làm tròn hàng đơn vị: <code>${r0}</code></div>`;
  }

  // ==================== 7. HỆ THỐNG ĐIỂM DANH THỰC CHẤT, XP & HỌC SINH ====================
  function handleCheckIn() {
    const res = Store.checkInToday();
    if (res.already) {
      toast('✅ Hôm nay em đã hoàn thành điểm danh học tập thực chất (+5 XP) rồi!', 'success');
      return;
    }
    if (res.requiresTask) {
      toast('📌 Hệ thống áp dụng điểm danh thực chất: Em hãy hoàn thành ≥ 1 bài Lý thuyết kèm kiểm tra, bài Luyện tập hoặc Đề thi thử hôm nay để tự động điểm danh (+5 XP)!', 'warn');
      return;
    }
    toast(`✅ Đã ghi nhận điểm danh học tập thực chất (+${res.earned} XP · Chuỗi ${res.streak} ngày)!`, 'success');
    renderHeader();
    renderCurrentView();
  }

  function renderStudentHub() {
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    const today = (window.GeoV2Core && window.GeoV2Core.getVietnamDate()) || Store.getToday();
    const checkedToday = cur.attendanceDates.includes(today);
    const streak = Store.calcStreak(cur.attendanceDates);
    const xpInfo = window.GeoV2Core
      ? window.GeoV2Core.getStudentXpSummary(st, cur.id)
      : { todayNormal: 0, cap: 100, totalXp: cur.weeklyPoints || 0, entries: [] };
    const xpPct = Math.min(100, Math.round((xpInfo.todayNormal / Math.max(1, xpInfo.cap)) * 100));

    $('#attendanceCard').innerHTML = `
      <div class="attendance-hero">
        <div>
          <span class="eyebrow">ĐIỂM DANH HỌC TẬP THỰC CHẤT (KHÔNG TÍNH ĐĂNG NHẬP SUÔNG)</span>
          <h2 style="margin:4px 0 6px;">${esc(cur.name)} <span class="pill-soft ${gradePillClass(cur.className)}">${esc(cur.className)}</span></h2>
          <div class="small muted" style="margin-bottom:8px;">
            ID: <code>${esc(cur.accountId)}</code> · Chỉ ghi nhận chuyên cần khi hoàn thành <strong>≥ 1 nhiệm vụ học tập tối thiểu trong ngày</strong> (Lý thuyết kèm kiểm tra / Luyện tập / Thi thử / Sửa câu sai).
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
            <span class="streak-badge">🔥 Chuỗi ${streak} ngày thực chất</span>
            <span class="pill-soft grade-pill-10">Tổng sổ XP thi đua: ${xpInfo.totalXp} XP</span>
          </div>
        </div>
        ${
          checkedToday
            ? `<div class="att-status-done">✅ Đã điểm danh hôm nay<small>+5 XP chuyên cần đã ghi nhận</small></div>`
            : `<div class="att-status-pending">
                 <button class="btn btn-primary btn-sm" data-route="ly-thuyet" type="button">📘 Học Lý thuyết + Kiểm tra (+10 XP)</button>
                 <button class="btn btn-orange btn-sm" data-route="de-thi" type="button">📝 Làm Luyện tập / Thi thử</button>
               </div>`
        }
      </div>
      <div class="att-xp-cap-bar">
        <div style="display:flex;justify-content:space-between;font-size:0.82rem;font-weight:700;margin-bottom:5px;">
          <span>Giới hạn chống cày điểm ảo hôm nay (nhiệm vụ thường)</span>
          <span style="color:#047868;">${xpInfo.todayNormal} / ${xpInfo.cap} XP</span>
        </div>
        <div class="progress-track"><div class="progress-fill high" style="width:${xpPct}%"></div></div>
      </div>
      <div class="point-rules">
        <div class="rule-box"><strong>+5 XP</strong>Điểm danh học tập (≥ 1 nhiệm vụ/ngày)</div>
        <div class="rule-box"><strong>+50 XP</strong>Thưởng chuỗi học 7 ngày (ngoài trần)</div>
        <div class="rule-box"><strong>+200 XP</strong>Thưởng chuỗi học 30 ngày (ngoài trần)</div>
      </div>
    `;

    // Render Bảng cơ chế cộng điểm XP đầy đủ (10 hoạt động)
    const xpMechWrap = $('#xpMechanismCard');
    if (xpMechWrap && window.GeoV2Core && window.GeoV2Core.XP_REWARD_TABLE) {
      const todayRows = (st.xpLedger || []).filter((x) => x.studentId === cur.id && x.studyDate === today);
      const allRows = (st.xpLedger || []).filter((x) => x.studentId === cur.id);
      xpMechWrap.innerHTML = `
        <details class="sci-rule-details" style="margin:0;border:none;padding:0;background:transparent;">
          <summary style="font-size:0.93rem;padding:2px 0;">💎 Xem bảng quy đổi 10 hoạt động tính điểm XP (tách biệt với điểm kiểm tra)</summary>
          <div class="table-responsive" style="margin-top:10px;">
            <table class="data-table xp-rules-table">
              <thead>
                <tr>
                  <th>Hoạt động</th>
                  <th>Điểm thưởng XP</th>
                  <th>Giới hạn nhận thưởng</th>
                  <th>Trạng thái</th>
                </tr>
              </thead>
              <tbody>
                ${window.GeoV2Core.XP_REWARD_TABLE.map((row) => {
                  const earnedToday = todayRows.filter((x) => x.sourceType === row.key).reduce((a, b) => a + b.xpAmount, 0);
                  const earnedTotal = allRows.filter((x) => x.sourceType === row.key).reduce((a, b) => a + b.xpAmount, 0);
                  const badge = earnedToday > 0
                    ? `<span class="pill-soft grade-pill-10">✓ Hôm nay +${earnedToday} XP</span>`
                    : earnedTotal > 0
                    ? `<span class="pill-soft grade-pill-11">Tổng ${earnedTotal} XP</span>`
                    : '<span class="muted small">Chưa nhận</span>';
                  return `
                    <tr>
                      <td><strong>${esc(row.label)}</strong></td>
                      <td><span class="xp-amount-badge ${row.bypassCap ? 'is-milestone' : ''}">+${row.xp} XP</span></td>
                      <td class="muted small">${esc(row.limit)}</td>
                      <td>${badge}</td>
                    </tr>`;
                }).join('')}
              </tbody>
            </table>
          </div>
          <div class="xp-policy-banner" style="margin-top:10px;">
            <strong>⚖️ Nguyên tắc:</strong> Điểm XP chỉ dùng cho thi đua &amp; xếp hạng, tách biệt hoàn toàn với Sổ điểm chính thức (trần <strong>${xpInfo.cap} XP/ngày</strong>; mốc 7 ngày +50 XP, 30 ngày +200 XP cộng ngoài trần).
          </div>
        </details>
      `;
    }

    renderStudentRankSystem(cur, xpInfo);
    renderStudentBadgesShowcase(cur, streak);

    const dateSet = new Set(cur.attendanceDates);
    const cells = [];
    for (let i = 27; i >= 0; i--) {
      const iso = Store.isoDateOffset(-i);
      const checked = dateSet.has(iso);
      cells.push(`
        <div class="cal-day ${checked ? 'checked' : ''} ${i === 0 ? 'today' : ''}" title="${formatDateVN(iso)} — ${checked ? 'Đã hoàn thành nhiệm vụ & điểm danh thực chất' : 'Chưa có nhiệm vụ hợp lệ'}">
          <span>${iso.slice(8)}/${iso.slice(5, 7)}</span>
          <span>${checked ? '🔥' : '·'}</span>
        </div>`);
    }
    $('#attendanceCalendarCard').innerHTML = `
      <div class="card-head">
        <h3>📅 Lịch sử chuyên cần thực chất 28 ngày gần nhất</h3>
        <span class="muted small">${cur.attendanceDates.length} ngày đạt chuyên cần</span>
      </div>
      <div class="calendar-grid">${cells.join('')}</div>
    `;

    renderLeaderboard();
    renderExamJourneyMap(cur);
    renderStudentV2Hub(cur);
    renderFavoriteQuestions(cur);
    renderStudentProgressAndHistory(cur, streak);
    renderThiDuaShowcase(cur);

    const myAllAssigns = (st.assignments || []).filter((as) => Store.assignmentAppliesToStudent(as, cur));
    const pending = Store.getPendingAssignmentsFor(cur);
    $('#pendingCountPill').textContent = `${pending.length} bài chưa xong`;
    const uWrap = $('#studentUnfinishedList');
    if (!myAllAssigns.length) {
      uWrap.innerHTML = '<p class="muted small">🎉 Em đã hoàn thành toàn bộ bài tập giáo viên giao!</p>';
    } else {
      uWrap.innerHTML = myAllAssigns
        .map((as) => {
          const win = getAssignmentWindowStatus(as);
          const sub = as.submissionsByStudent && as.submissionsByStudent[cur.id];
          const usedAtt = Number((as.attemptsByStudent && as.attemptsByStudent[cur.id]) || (sub ? 1 : 0));
          const maxAtt = Number(as.maxAttempts || 0);
          const outOfAttempts = maxAtt > 0 && usedAtt >= maxAtt;
          return `
            <div class="pending-item ${win.state === 'ended' && !sub ? 'overdue' : ''}">
              <div>
                <strong>${esc(as.title)}</strong>
                <div class="muted small">
                  ${as.useMatrix ? '📐 Đề theo Ma trận' : typeLabel(as.type)}
                  · ⏱️ <strong>${Number(as.durationMinutes || 35)} phút</strong>
                  · ${win.label}
                  ${maxAtt > 0 ? ` · Đã làm <strong>${usedAtt}/${maxAtt} lần</strong>` : ''}
                  ${Number(as.passScore || 0) > 0 ? ` · Cần đạt <strong>≥ ${String(as.passScore).replace('.', ',')}đ</strong>` : ''}
                  ${as.enableAntiCheat ? ' · 🛡️ Giám sát' : ''}
                  ${sub ? (as.revealAnswers ? ' · <span style="color:#047857;font-weight:700;">👁️ Đã mở đáp án</span>' : ' · <span style="color:#b45309;font-weight:700;">🔒 Chờ cô mở đáp án</span>') : ''}
                </div>
              </div>
              <div class="btn-row">
                ${
                  sub
                    ? as.allowViewScore !== false || as.revealAnswers || Store.getState().role === 'teacher'
                      ? `<button class="btn btn-outline btn-sm" data-review-assign="${esc(as.id)}" type="button">${as.revealAnswers ? '👁️ Xem đáp án' : '📄 Xem điểm (' + sub.score + 'đ)'}</button>`
                      : '<span class="pill-soft grade-pill-10">✅ Đã nộp · Điểm về Sổ điểm GV</span>'
                    : ''
                }
                ${
                  !outOfAttempts && win.state === 'open'
                    ? `<button class="btn btn-primary btn-sm" ${as.useMatrix || as.type === 'de-thi' ? `data-start-assign="${esc(as.id)}"` : `data-goto="${esc(as.type)}"`} type="button">${sub ? 'Làm lại' : 'Vào làm bài'}</button>`
                    : !sub
                      ? `<span class="pill-soft">${win.state === 'upcoming' ? '⏳ Chưa mở' : '⛔ Hết hạn'}</span>`
                      : ''
                }
              </div>
            </div>`;
        })
        .join('');
      $$('[data-start-assign]', uWrap).forEach((b) => {
        b.addEventListener('click', () => {
          const as = (Store.getState().assignments || []).find((x) => x.id === b.dataset.startAssign);
          if (as) startAssignedMatrixExam(as);
        });
      });
      $$('[data-review-assign]', uWrap).forEach((b) => {
        b.addEventListener('click', () => {
          const as = (Store.getState().assignments || []).find((x) => x.id === b.dataset.reviewAssign);
          if (as) openAssignedExamReview(as);
        });
      });
    }
  }

  function renderStudentV2Hub(cur) {
    const wrap = $('#studentV2PersonalHub');
    if (!wrap || !cur || !window.GeoV2Core) return;
    const st = Store.getState();
    window.GeoV2Core.ensureV2State(st);
    const today = window.GeoV2Core.getVietnamDate();
    const goal = Number(st.studentGoals[cur.id] || 8);
    const xpInfo = window.GeoV2Core.getStudentXpSummary(st, cur.id);
    const xpPct = Math.min(100, Math.round((xpInfo.todayNormal / Math.max(1, xpInfo.cap)) * 100));

    const allMistakes = st.mistakeBook[cur.id] || [];
    const causes = window.GeoV2Core.MISTAKE_CAUSES || [];
    const activeMistakes = allMistakes.filter((m) => m.status !== 'mastered');
    const dueMistakes = activeMistakes.filter((m) => !m.nextReviewDate || m.nextReviewDate <= today);
    const masteredMistakes = allMistakes.filter((m) => m.status === 'mastered');

    const mTab = ui.mistakeTab || 'active'; // 'active' | 'due' | 'mastered' | 'all'
    const mCauseFilter = ui.mistakeCauseFilter || 'all';

    // Thống kê 7 nguyên nhân sai
    const causeCounts = {};
    causes.forEach((c) => (causeCounts[c.label] = 0));
    activeMistakes.forEach((m) => {
      const r = m.reason || window.GeoV2Core.classifyMistakeReason(m);
      if (causeCounts[r] !== undefined) causeCounts[r]++;
    });
    const topCause = causes
      .map((c) => ({ ...c, count: causeCounts[c.label] || 0 }))
      .sort((a, b) => b.count - a.count)[0];

    const poolByTab =
      mTab === 'due'
        ? dueMistakes
        : mTab === 'mastered'
        ? masteredMistakes
        : mTab === 'all'
        ? allMistakes
        : activeMistakes;

    const visibleMistakes = poolByTab.filter((m) => {
      if (mCauseFilter === 'all') return true;
      const r = m.reason || window.GeoV2Core.classifyMistakeReason(m);
      return r === mCauseFilter;
    });

    const classComp = window.GeoV2Core.calcClassCompetition(st);

    const buildStepperHtml = (m) => {
      const cc = Number(m.consecutiveCorrect || 0);
      const isMastered = m.status === 'mastered' || cc >= 3;
      const steps = [
        { label: 'Mốc 1 ngày', done: cc >= 1 || isMastered, cur: !isMastered && cc === 0 },
        { label: 'Mốc 3 ngày', done: cc >= 2 || isMastered, cur: !isMastered && cc === 1 },
        { label: 'Mốc 7 ngày', done: isMastered, cur: !isMastered && cc === 2 },
        { label: '✓ Đã nắm vững', done: isMastered, cur: false }
      ];
      return `
        <div class="smb-stepper" aria-label="Tiến độ ôn lặp ngắt quãng 1-3-7 ngày">
          ${steps
            .map(
              (s, i) => `
              <span class="smb-step ${s.done ? 'is-done' : s.cur ? 'is-cur' : ''}">${s.done ? '✓ ' : ''}${s.label}</span>
              ${i < steps.length - 1 ? '<span class="smb-arrow">→</span>' : ''}`
            )
            .join('')}
        </div>`;
    };

    const surveyObj = (st.studentSurveys && st.studentSurveys[cur.id]) || { targetScore: goal, dailyMinutes: 30, weakArea: 'Trắc nghiệm kiến thức' };
    surveyObj.targetScore = goal;
    const studyPlan = window.GeoV2Core.buildPersonalizedStudyPlan
      ? window.GeoV2Core.buildPersonalizedStudyPlan(surveyObj)
      : { tier: 'Khá – Giỏi', title: 'Lộ trình cá nhân', steps: [] };

    wrap.innerHTML = `
      <!-- 1. Khảo sát điểm mục tiêu, Lộ trình cá nhân & Sổ giao dịch XP -->
      <div class="card" style="margin-bottom:16px;">
        <div class="card-head wrap-head">
          <h3>🎯 Khảo sát Điểm mục tiêu &amp; Lộ trình cá nhân</h3>
          <span class="pill-soft grade-pill-10">Tổng sổ XP: ${xpInfo.totalXp} XP</span>
        </div>
        <div class="v2-survey-grid">
          <div class="v2-goal-bar">
            <span class="small muted">1. Điểm mục tiêu TN THPT:</span>
            <div class="v2-goal-pills">
              ${[6, 7, 8, 9.5]
                .map(
                  (g) =>
                    `<button class="cat-mini ${goal === g ? 'active' : ''}" data-set-goal="${g}" type="button">${g === 6 ? '5–6đ' : g === 9.5 ? '9–10đ' : g + 'đ'}</button>`
                )
                .join('')}
            </div>
          </div>
          <div class="v2-goal-bar">
            <span class="small muted">2. Quỹ thời gian tự học / ngày:</span>
            <div class="v2-goal-pills">
              ${[15, 30, 45, 60]
                .map(
                  (m) =>
                    `<button class="cat-mini ${Number(surveyObj.dailyMinutes || 30) === m ? 'active' : ''}" data-set-mins="${m}" type="button">${m} phút</button>`
                )
                .join('')}
            </div>
          </div>
          <div class="v2-goal-bar">
            <span class="small muted">3. Phần em còn yếu nhất:</span>
            <select id="studentWeakAreaSel" class="select-input" style="max-width:240px;height:34px;font-size:0.82rem;">
              ${['Trắc nghiệm kiến thức', 'Đúng – Sai phân tích', 'Trả lời ngắn & Công thức', 'Atlat & Biểu đồ']
                .map((w) => `<option value="${esc(w)}" ${surveyObj.weakArea === w ? 'selected' : ''}>${esc(w)}</option>`)
                .join('')}
            </select>
          </div>
        </div>
        <div class="v2-plan-box">
          <div class="v2-plan-head">
            <strong>🧭 ${esc(studyPlan.title)}</strong>
            <span class="pill-soft grade-pill-11">${esc(studyPlan.tier)} · ${Number(surveyObj.dailyMinutes || 30)} phút/ngày</span>
          </div>
          <ul class="v2-plan-steps">
            ${(studyPlan.steps || []).map((s) => `<li>${esc(s)}</li>`).join('')}
          </ul>
        </div>
        <div class="v2-xp-cap-box">
          <div style="display:flex;justify-content:space-between;font-size:0.8rem;font-weight:800;margin-bottom:5px;">
            <span>XP thường hôm nay (chống cày ảo)</span>
            <span style="color:#0f766e;">${xpInfo.todayNormal} / ${xpInfo.cap} XP</span>
          </div>
          <div class="progress-track"><div class="progress-fill high" style="width:${xpPct}%"></div></div>
          <div class="muted small" style="margin-top:5px;">Quy tắc V2.0: Chuyên cần (+5 XP) chỉ tính khi hoàn thành ≥ 1 nhiệm vụ hợp lệ trong ngày; thưởng chuỗi 7/30 ngày nằm ngoài trần.</div>
        </div>
        <div class="v2-xp-mini-list">
          ${
            xpInfo.entries.length
              ? xpInfo.entries
                  .slice(0, 4)
                  .map((e) => {
                    const lbl = (window.GeoV2Core && window.GeoV2Core.XP_SOURCE_LABELS && window.GeoV2Core.XP_SOURCE_LABELS[e.sourceType]) || e.sourceType;
                    return `<div class="v2-xp-row"><span>${esc(lbl)} · ${formatDateVN(e.studyDate)} ${esc(e.time || '')}</span><strong style="color:#15803d;">+${e.xpAmount} XP</strong></div>`;
                  })
                  .join('')
              : '<p class="muted small" style="margin:8px 0 0;">Hoàn thành 1 bài luyện hoặc Đề thi để ghi nhận giao dịch XP minh bạch đầu tiên.</p>'
          }
        </div>
      </div>

      <!-- 2. Sổ tay lỗi sai thông minh (7 nguyên nhân + Ôn lặp 1 -> 3 -> 7 ngày -> Đã nắm vững) -->
      <div class="card profile-section-anchor smb-card" id="hs-mistakes">
        <div class="card-head wrap-head" style="margin-bottom:10px;">
          <div>
            <span class="sa-flib-eyebrow">🧠 SỔ TAY LỖI SAI THÔNG MINH · LẶP LẠI NGẮT QUÃNG 1 – 3 – 7 NGÀY</span>
            <h3 style="margin:4px 0 2px;">📕 Sổ tay lỗi sai cá nhân</h3>
            <p class="muted small">Tự động lưu mọi câu làm sai từ Trắc nghiệm, Đúng – Sai, Trả lời ngắn và Thi thử; phân loại <strong>7 nguyên nhân</strong> &amp; hẹn ôn lại sau <strong>1 ngày → 3 ngày → 7 ngày</strong> đến khi <strong>Đã nắm vững (+15 XP)</strong>.</p>
          </div>
          <div class="smb-summary-pills">
            <span class="pill-soft" style="background:#fef2f2;color:#dc2626;">🔥 Đến hạn: ${dueMistakes.length}</span>
            <span class="pill-soft grade-pill-12">📌 Đang ôn: ${activeMistakes.length}</span>
            <span class="pill-soft grade-pill-10">✅ Nắm vững: ${masteredMistakes.length}</span>
          </div>
        </div>

        <!-- Tabs trạng thái -->
        <div class="smb-status-tabs">
          <button type="button" class="tab-pill ${mTab === 'active' ? 'active' : ''}" data-mtab="active">📌 Đang ôn lặp (${activeMistakes.length})</button>
          <button type="button" class="tab-pill ${mTab === 'due' ? 'active' : ''}" data-mtab="due">🔥 Đến hạn hôm nay (${dueMistakes.length})</button>
          <button type="button" class="tab-pill ${mTab === 'mastered' ? 'active' : ''}" data-mtab="mastered">✅ Đã nắm vững (${masteredMistakes.length})</button>
          <button type="button" class="tab-pill ${mTab === 'all' ? 'active' : ''}" data-mtab="all">Tất cả (${allMistakes.length})</button>
        </div>

        <!-- Thanh lọc & thống kê 7 nguyên nhân sai -->
        <div class="smb-causes-bar">
          <span class="small muted" style="font-weight:700;margin-right:4px;">Phân loại 7 nguyên nhân:</span>
          <button type="button" class="cat-mini ${mCauseFilter === 'all' ? 'active' : ''}" data-mcause="all">Tất cả (${poolByTab.length})</button>
          ${causes
            .map((c) => {
              const cnt = causeCounts[c.label] || 0;
              return `<button type="button" class="cat-mini smb-cchip tone-${esc(c.tone)} ${mCauseFilter === c.label ? 'active' : ''}" data-mcause="${esc(c.label)}">${esc(c.label)} (${cnt})</button>`;
            })
            .join('')}
        </div>

        ${
          topCause && topCause.count > 0
            ? `<div class="smb-advice-banner">
                 <strong>💡 Gợi ý cải thiện (lỗi gặp nhiều nhất: ${esc(topCause.label)} · ${topCause.count} câu):</strong>
                 <span>${esc(topCause.tip)}</span>
               </div>`
            : ''
        }

        ${
          !visibleMistakes.length
            ? `<div class="smb-empty-box">
                 <p class="muted" style="margin:0;">${
                   allMistakes.length === 0
                     ? '🎉 Em chưa có câu sai nào trong Sổ tay! Khi làm sai bất kỳ câu nào ở Trắc nghiệm, Đúng – Sai, Trả lời ngắn hoặc Đề thi thử, hệ thống sẽ tự động lưu và phân loại nguyên nhân tại đây.'
                     : '✨ Không có câu nào khớp bộ lọc trạng thái / nguyên nhân đang chọn.'
                 }</p>
               </div>`
            : `<div class="smb-list">
                ${visibleMistakes
                  .slice(0, 12)
                  .map((m) => {
                    const reason = m.reason || window.GeoV2Core.classifyMistakeReason(m);
                    const isMastered = m.status === 'mastered';
                    const isDue = !isMastered && (!m.nextReviewDate || m.nextReviewDate <= today);
                    const isOpenQuiz = ui.mistakeQuizOpenId === m.id;
                    const isRevealAns = ui.mistakeRevealId === m.id;
                    const hasMcqOpts = Array.isArray(m.options) && m.options.length >= 2 && m.answer !== undefined;
                    const qTypeBadge = m.qType === 'short_answer' || m.type === 'tra-loi-ngan'
                      ? 'Trả lời ngắn'
                      : m.qType === 'true_false' || m.type === 'dung-sai'
                      ? 'Đúng – Sai'
                      : 'Trắc nghiệm';

                    return `
                    <article class="smb-item ${isMastered ? 'is-mastered' : isDue ? 'is-due' : ''}">
                      <div class="smb-item-head">
                        <div class="smb-item-badges">
                          <span class="pill-soft ${gradePillClass(m.grade || '12')}">Địa ${esc(m.grade || '12')} · ${esc(qTypeBadge)}</span>
                          <span class="pill-soft">${esc(m.topic || 'Địa lí')}</span>
                          ${isDue ? '<span class="pill-soft" style="background:#fef2f2;color:#dc2626;font-weight:800;">🔔 Đến hạn ôn hôm nay</span>' : ''}
                          ${isMastered ? '<span class="pill-soft grade-pill-10" style="font-weight:800;">✅ Đã nắm vững</span>' : `<span class="muted small">Hẹn ôn: <strong>${formatDateVN(m.nextReviewDate)}</strong> · Sai ${m.wrongCount || 1} lần</span>`}
                        </div>
                      </div>

                      ${buildStepperHtml(m)}

                      <p class="smb-stem">${esc(m.stem)}</p>

                      ${
                        m.studentAnswer
                          ? `<div class="small muted" style="margin-bottom:6px;">Bài làm trước của em: <code style="color:#dc2626;">${esc(m.studentAnswer)}</code></div>`
                          : ''
                      }

                      ${
                        isOpenQuiz && hasMcqOpts
                          ? `<div class="smb-requiz-box">
                               <div class="small" style="font-weight:800;color:#047868;margin-bottom:6px;">🎯 Chọn lại đáp án đúng để lên mốc ôn lặp (1 → 3 → 7 ngày):</div>
                               <div class="smb-requiz-opts">
                                 ${m.options
                                   .map(
                                     (opt, idx) =>
                                       `<button type="button" class="smb-opt-btn" data-m-pick="${esc(m.id)}" data-m-opt="${idx}"><strong>${['A', 'B', 'C', 'D'][idx]}.</strong> ${esc(opt)}</button>`
                                   )
                                   .join('')}
                               </div>
                             </div>`
                          : ''
                      }

                      ${
                        isRevealAns
                          ? `<div class="smb-explain-box">
                               ${
                                 hasMcqOpts
                                   ? `<div><strong>Đáp án đúng:</strong> ${['A', 'B', 'C', 'D'][m.answer]}. ${esc(m.options[m.answer] || '')}</div>`
                                   : m.displayAnswer
                                   ? `<div><strong>Đáp số chuẩn:</strong> <code>${esc(m.displayAnswer)}</code></div>`
                                   : ''
                               }
                               ${m.explanation ? `<div style="margin-top:4px;"><strong>Lời giải:</strong> ${esc(m.explanation)}</div>` : ''}
                             </div>`
                          : ''
                      }

                      <div class="smb-item-foot">
                        <label class="smb-cause-select-wrap">
                          <span class="small muted">Nguyên nhân:</span>
                          <select class="select-input v2-m-reason" data-m-reason="${esc(m.id)}" aria-label="Phân loại nguyên nhân sai">
                            ${causes
                              .map((c) => `<option value="${esc(c.label)}" ${reason === c.label ? 'selected' : ''}>${esc(c.label)}</option>`)
                              .join('')}
                          </select>
                        </label>
                        <div class="smb-foot-btns">
                          <button type="button" class="btn btn-outline btn-sm" data-m-reveal="${esc(m.id)}">${isRevealAns ? '🙈 Ẩn lời giải' : '👁 Xem lời giải'}</button>
                          ${
                            !isMastered
                              ? hasMcqOpts
                                ? `<button type="button" class="btn btn-primary btn-sm" data-m-toggle-quiz="${esc(m.id)}">${isOpenQuiz ? 'Đóng ôn tập' : '⚡ Ôn lại ngay'}</button>`
                                : `<button type="button" class="btn btn-primary btn-sm" data-m-pass="${esc(m.id)}">✓ Trả lời đúng (Lên mốc)</button>
                                   <button type="button" class="btn btn-outline btn-sm" style="color:#dc2626;border-color:#fecaca;" data-m-fail="${esc(m.id)}">✕ Vẫn nhầm</button>`
                              : `<button type="button" class="btn btn-outline btn-sm" data-m-fail="${esc(m.id)}">↺ Đưa lại vào ôn</button>`
                          }
                        </div>
                      </div>
                    </article>`;
                  })
                  .join('')}
              </div>`
        }
      </div>`;

    // Bảng Thi đua giữa các lớp đặt gọn trong mục Thi đua -> Bảng xếp hạng
    const compWrap = $('#thiDuaClassCompWrap');
    if (compWrap) {
      compWrap.innerHTML = `
        <div class="card">
          <div class="card-head wrap-head">
            <div>
              <h3>🏫 Thi đua giữa các lớp (Công thức công bằng theo tỉ lệ)</h3>
              <p class="muted small">40% tỉ lệ chuyên cần + 40% tỉ lệ hoàn thành nhiệm vụ đúng hạn + 20% điểm TB bài chung quy đổi về 100.</p>
            </div>
            <span class="pill-soft grade-pill-11">${classComp.length} lớp</span>
          </div>
          <div class="table-responsive">
            <table class="data-table">
              <thead>
                <tr><th>Hạng</th><th>Lớp (Sĩ số)</th><th>Chuyên cần (40%)</th><th>Đúng hạn (40%)</th><th>ĐTB bài chung (20%)</th><th>Chỉ số Thi đua</th></tr>
              </thead>
              <tbody>
                ${classComp
                  .map(
                    (c, idx) => `
                    <tr>
                      <td><strong>#${idx + 1}</strong></td>
                      <td><strong>${esc(c.className)}</strong> <span class="muted small">(${c.memberCount} HS)</span></td>
                      <td>${c.attendanceRate}% <span class="muted small">(${c.attendedToday || 0}/${c.memberCount})</span></td>
                      <td>${c.onTimeRate}%</td>
                      <td>${c.sampleExams ? `${c.avgScore10}đ <span class="muted small">(${c.sampleExams} lượt)</span>` : '<span class="muted small">Chưa đủ mẫu</span>'}</td>
                      <td>${c.insufficientData ? '<span class="pill-soft" style="background:#f1f5f9;color:#64748b;">Chưa đủ dữ liệu</span>' : `<strong style="color:#0f766e;">${c.totalIndex} / 100</strong>`}</td>
                    </tr>`
                  )
                  .join('')}
              </tbody>
            </table>
          </div>
        </div>`;
    }

    $$('[data-set-goal]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        const gVal = Number(btn.dataset.setGoal);
        st.studentGoals[cur.id] = gVal;
        if (!st.studentSurveys) st.studentSurveys = {};
        st.studentSurveys[cur.id] = { ...(st.studentSurveys[cur.id] || { dailyMinutes: 30, weakArea: 'Trắc nghiệm kiến thức' }), targetScore: gVal };
        Store.save();
        toast('🎯 Đã cập nhật điểm mục tiêu & lộ trình cá nhân!', 'success');
        renderStudentV2Hub(cur);
      });
    });

    $$('[data-set-mins]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        if (!st.studentSurveys) st.studentSurveys = {};
        st.studentSurveys[cur.id] = { ...(st.studentSurveys[cur.id] || { targetScore: goal, weakArea: 'Trắc nghiệm kiến thức' }), dailyMinutes: Number(btn.dataset.setMins) };
        Store.save();
        toast(`⏱️ Đã cập nhật quỹ tự học ${btn.dataset.setMins} phút/ngày!`, 'success');
        renderStudentV2Hub(cur);
      });
    });

    $('#studentWeakAreaSel', wrap)?.addEventListener('change', (e) => {
      if (!st.studentSurveys) st.studentSurveys = {};
      st.studentSurveys[cur.id] = { ...(st.studentSurveys[cur.id] || { targetScore: goal, dailyMinutes: 30 }), weakArea: e.target.value };
      Store.save();
      toast('🧭 Đã điều chỉnh lộ trình ưu tiên phần em cần cải thiện!', 'success');
      renderStudentV2Hub(cur);
    });

    $$('[data-mtab]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.mistakeTab = btn.dataset.mtab;
        renderStudentV2Hub(cur);
      });
    });

    $$('[data-mcause]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.mistakeCauseFilter = btn.dataset.mcause;
        renderStudentV2Hub(cur);
      });
    });

    $$('[data-m-reason]', wrap).forEach((sel) => {
      sel.addEventListener('change', () => {
        const item = (st.mistakeBook[cur.id] || []).find((m) => m.id === sel.dataset.mReason);
        if (item) {
          item.reason = sel.value;
          Store.save();
          renderStudentV2Hub(cur);
        }
      });
    });

    $$('[data-m-reveal]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.mistakeRevealId = ui.mistakeRevealId === btn.dataset.mReveal ? null : btn.dataset.mReveal;
        renderStudentV2Hub(cur);
      });
    });

    $$('[data-m-toggle-quiz]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.mistakeQuizOpenId = ui.mistakeQuizOpenId === btn.dataset.mToggleQuiz ? null : btn.dataset.mToggleQuiz;
        renderStudentV2Hub(cur);
      });
    });

    const handleReviewOutcome = (qId, isCorrect) => {
      const res = window.GeoV2Core.reviewMistakeResult(st, cur.id, qId, isCorrect);
      if (res.mastered) Store.awardBadge('never_give_up');
      Store.save();
      if (isCorrect) {
        if (res.mastered) {
          ui.mistakeQuizOpenId = null;
          toast(`✅ Xuất sắc! Em đã nắm vững câu này (+${res.xpGranted} XP) & mở huy hiệu 💪 Không bỏ cuộc!`, 'success');
        } else {
          ui.mistakeQuizOpenId = null;
          toast(`👍 Chính xác lần ${res.consecutiveCorrect}/3! Hệ thống hẹn ôn lại sau ${res.nextIntervalDays} ngày.`, 'success');
        }
      } else {
        ui.mistakeRevealId = qId;
        toast('🔁 Chưa chính xác — Đã mở lời giải & hẹn ôn lại sau 1 ngày để nhớ chắc hơn nhé!', 'warn');
      }
      renderStudentHub();
    };

    $$('[data-m-pick]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        const qId = btn.dataset.mPick;
        const optIdx = Number(btn.dataset.mOpt);
        const item = (st.mistakeBook[cur.id] || []).find((m) => m.id === qId);
        if (!item) return;
        handleReviewOutcome(qId, optIdx === Number(item.answer));
      });
    });

    $$('[data-m-pass]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => handleReviewOutcome(btn.dataset.mPass, true));
    });

    $$('[data-m-fail]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => handleReviewOutcome(btn.dataset.mFail, false));
    });
  }

  function renderStudentProgressAndHistory(cur, streak) {
    const st = Store.getState();
    const kpiWrap = $('#studentProgressOverview');
    const totalLessons = getAllTheoryLessons().length;
    const completedCnt = (cur.completedAssignments || []).length;
    const avgScore = cur.avgScore || 0;
    const bestScore = cur.bestLessonScore || 0;
    const mistakesCnt = ((st.mistakeBook && st.mistakeBook[cur.id]) || []).filter((m) => m.status !== 'mastered').length;

    if (kpiWrap) {
      const xpSum = window.GeoV2Core ? window.GeoV2Core.getStudentXpSummary(st, cur.id) : { totalXp: 0 };
      const rankInfo = window.GeoV2Core && window.GeoV2Core.getStudentRank ? window.GeoV2Core.getStudentRank(xpSum.totalXp) : null;
      kpiWrap.innerHTML = `
        <div class="pkpi-card">
          <small>Học sinh · Cấp bậc XP</small>
          <strong style="font-size:1.12rem;color:#047868;">${esc(cur.name)}</strong>
          <span>${esc(cur.className)} · <strong style="color:${rankInfo ? rankInfo.current.color : '#047868'};">${rankInfo ? esc(rankInfo.current.name) : 'Tân binh Địa lí'}</strong> (${xpSum.totalXp} XP)</span>
        </div>
        <div class="pkpi-card">
          <small>Điểm trung bình</small>
          <strong style="color:#1d4ed8;">${avgScore} / 10</strong>
          <span>Cao nhất: <strong>${bestScore}đ</strong> · Chuỗi ${streak} ngày</span>
        </div>
        <div class="pkpi-card">
          <small>Bài đã hoàn thành</small>
          <strong style="color:#047868;">${completedCnt} bài</strong>
          <span>Thư viện hiện có ${totalLessons} bài Lý thuyết</span>
        </div>
        <div class="pkpi-card">
          <small>Sổ tay lỗi sai</small>
          <strong style="color:${mistakesCnt ? '#c2410c' : '#047868'};">${mistakesCnt} câu</strong>
          <span>Ôn lặp chuẩn 1 · 3 · 7 ngày</span>
        </div>`;
    }

    const histWrap = $('#studentExamHistoryWrap');
    if (histWrap) {
      const myFiles = (st.examResultFiles || []).filter(
        (f) => f.studentId === cur.id || f.accountId === cur.accountId
      );
      const myHistory = Array.isArray(cur.history) ? cur.history : [];
      const hiddenTitles = new Set(
        (st.assignments || [])
          .filter((a) => a && a.allowViewScore === false && !a.revealAnswers)
          .map((a) => stripAccents(a.title || '').toLowerCase())
      );
      const isHiddenRow = (title) => st.role !== 'teacher' && hiddenTitles.has(stripAccents(title || '').toLowerCase());
      const rows = [];
      myFiles.forEach((f) => {
        const hideSc = isHiddenRow(f.examTitle);
        rows.push({
          title: f.examTitle || 'Đề thi TN THPT',
          type: 'Đề thi 18–4–6',
          score: hideSc ? '🔒 Sổ điểm GV' : Number(f.score || 0).toFixed(2),
          hideScore: hideSc,
          date: f.submittedAt ? String(f.submittedAt).slice(0, 10) : Store.getToday(),
          time: f.submittedAt && String(f.submittedAt).length > 10 ? String(f.submittedAt).slice(11, 16) : ''
        });
      });
      myHistory.forEach((h) => {
        const hideSc = isHiddenRow(h.title || h.topic);
        rows.push({
          title: h.title || h.topic || 'Luyện tập Địa lí',
          type: typeLabel(h.type || 'trac-nghiem'),
          score: hideSc ? '🔒 Sổ điểm GV' : Number(h.score || 0).toFixed(2),
          hideScore: hideSc,
          date: h.date || Store.getToday(),
          time: h.time || ''
        });
      });

      if (!rows.length) {
        histWrap.innerHTML =
          '<p class="muted small">Chưa có lượt nộp bài nào được ghi nhận. Em hãy vào mục <strong>Luyện tập → Thi thử</strong> để bắt đầu bài đầu tiên!</p>';
      } else {
        histWrap.innerHTML = `
          <div class="table-responsive">
            <table class="data-table">
              <thead><tr><th>STT</th><th>Tên bài / Đề thi</th><th>Dạng bài</th><th>Điểm số</th><th>Thời gian nộp</th></tr></thead>
              <tbody>
                ${rows
                  .slice(0, 20)
                  .map(
                    (r, i) => `
                    <tr>
                      <td>${i + 1}</td>
                      <td><strong>${esc(r.title)}</strong></td>
                      <td><span class="pill-soft grade-pill-11">${esc(r.type)}</span></td>
                      <td>${r.hideScore ? '<span class="pill-soft grade-pill-10">🔒 Gửi về Sổ điểm GV</span>' : `<strong style="color:${Number(r.score) >= 5 ? '#047868' : '#dc2626'};">${esc(r.score)} đ</strong>`}</td>
                      <td class="muted small">${formatDateVN(r.date)} ${esc(r.time)}</td>
                    </tr>`
                  )
                  .join('')}
              </tbody>
            </table>
          </div>`;
      }
    }
  }

  const HONOR_CATEGORY_ICONS = {
    top_master: `<svg viewBox="0 0 44 44" fill="none">
      <circle cx="22" cy="22" r="20" fill="#FEF3C7"/>
      <path d="M9 28L12 14L18.5 20.5L22 11L25.5 20.5L32 14L35 28H9Z" fill="#F59E0B" stroke="#92400E" stroke-width="2" stroke-linejoin="round"/>
      <rect x="9" y="28" width="26" height="4.5" rx="2" fill="#D97706" stroke="#92400E" stroke-width="1.8"/>
      <circle cx="22" cy="11" r="2.2" fill="#FDE047" stroke="#92400E" stroke-width="1.4"/>
      <circle cx="12" cy="14" r="1.9" fill="#34D399" stroke="#065F46" stroke-width="1.3"/>
      <circle cx="32" cy="14" r="1.9" fill="#38BDF8" stroke="#075985" stroke-width="1.3"/>
      <circle cx="22" cy="23.5" r="2" fill="#FFFBEB"/>
    </svg>`,
    top_diligent: `<svg viewBox="0 0 44 44" fill="none">
      <circle cx="22" cy="22" r="20" fill="#FFEDD5"/>
      <path d="M22.5 8C24.5 14.5 16.5 18 16.5 25C16.5 29.7 20 33.5 24.5 33.5C29 33.5 32.5 29.7 32.5 25C32.5 20.4 29.7 16.5 27.5 13.8C26 17.3 23.3 17.3 23.3 13.5C23.3 11.4 23 9.7 22.5 8Z" fill="#F97316" stroke="#9A3412" stroke-width="2" stroke-linejoin="round"/>
      <path d="M24.2 21.5C23 24 21.2 25.5 21.2 28C21.2 29.8 22.6 31.2 24.4 31.2C26.2 31.2 27.6 29.8 27.6 28C27.6 25.7 26.2 23.8 24.2 21.5Z" fill="#FDE047"/>
      <circle cx="13.5" cy="14.5" r="4" fill="#FFFFFF" stroke="#EA580C" stroke-width="1.8"/>
      <path d="M12 14.5L13.1 15.6L15.3 13.3" stroke="#16A34A" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>`,
    top_breakthrough: `<svg viewBox="0 0 44 44" fill="none">
      <circle cx="22" cy="22" r="20" fill="#DBEAFE"/>
      <path d="M28.5 9.5C32.5 9.5 34.5 11.5 34.5 15.5C31.5 21 26.5 26 20.5 29L15 23.5C18 17.5 23 12.5 28.5 9.5Z" fill="#FFFFFF" stroke="#1D4ED8" stroke-width="2" stroke-linejoin="round"/>
      <circle cx="26.5" cy="17.5" r="3" fill="#38BDF8" stroke="#1D4ED8" stroke-width="1.7"/>
      <path d="M15 23.5L10.5 24.8L13.8 18.8M20.5 29L19.2 33.5L25.2 30.2" fill="#F59E0B" stroke="#B45309" stroke-width="1.6" stroke-linejoin="round"/>
      <path d="M10.5 33.5L15.5 28.5" stroke="#EF4444" stroke-width="2.6" stroke-linecap="round"/>
      <path d="M10 15L13 12L15 14L19 10" stroke="#16A34A" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>`,
    top_effort: `<svg viewBox="0 0 44 44" fill="none">
      <circle cx="22" cy="22" r="20" fill="#CCFBF1"/>
      <path d="M22 8L34 13V22.5C34 29.8 28.8 35.2 22 37.5C15.2 35.2 10 29.8 10 22.5V13L22 8Z" fill="#FFFFFF" stroke="#0F766E" stroke-width="2.1" stroke-linejoin="round"/>
      <path d="M22 12L30 15.3V22.2C30 27.5 26.5 31.6 22 33.4C17.5 31.6 14 27.5 14 22.2V15.3L22 12Z" fill="#14B8A6" fill-opacity="0.22"/>
      <path d="M17.2 22.4L20.5 25.8L27.5 18.6" stroke="#047857" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round"/>
      <path d="M35 10L36 12L38 13L36 14L35 16L34 14L32 13L34 12L35 10Z" fill="#F59E0B"/>
    </svg>`,
    top_speed: `<svg viewBox="0 0 44 44" fill="none">
      <circle cx="22" cy="22" r="20" fill="#EDE9FE"/>
      <circle cx="22" cy="24" r="11.5" fill="#FFFFFF" stroke="#6D28D9" stroke-width="2.2"/>
      <path d="M18.5 9.5H25.5M22 9.5V12.5" stroke="#6D28D9" stroke-width="2.2" stroke-linecap="round"/>
      <path d="M23.8 16.8L18.5 24.5H22.5L20.7 31.2L26.2 23.2H22.2L23.8 16.8Z" fill="#FACC15" stroke="#B45309" stroke-width="1.5" stroke-linejoin="round"/>
      <path d="M9.5 18H13M8 22.5H11.5" stroke="#7C3AED" stroke-width="2" stroke-linecap="round"/>
    </svg>`,
    top_class: `<svg viewBox="0 0 44 44" fill="none">
      <circle cx="22" cy="22" r="20" fill="#DCFCE7"/>
      <path d="M14 11H30V19C30 23.4 26.4 27 22 27C17.6 27 14 23.4 14 19V11Z" fill="#FBBF24" stroke="#92400E" stroke-width="2" stroke-linejoin="round"/>
      <path d="M14 14H10.5C10.5 17.5 12 19.5 14 19.5M30 14H33.5C33.5 17.5 32 19.5 30 19.5" stroke="#B45309" stroke-width="2" stroke-linecap="round"/>
      <path d="M22 27V32M16 33.5H28" stroke="#047857" stroke-width="2.4" stroke-linecap="round"/>
      <path d="M22 14.2L23.3 16.9L26.2 17.3L24.1 19.3L24.6 22.2L22 20.8L19.4 22.2L19.9 19.3L17.8 17.3L20.7 16.9L22 14.2Z" fill="#FFFFFF"/>
    </svg>`
  };

  function renderThiDuaShowcase(cur) {
    const st = Store.getState();
    // 0. Bộ 3 tính năng bứt phá: Mỗi ngày 10 câu · Thử thách 7 ngày · Đấu trường Địa lí
    renderThiDuaXHub(cur);
    // 1. Thử thách học tập trong trang Thi đua (render trực tiếp kèm đầy đủ sự kiện nút bấm)
    const tdBoard = $('#thiDuaMissionBoard');
    if (tdBoard) {
      renderHomeMissionBoard(tdBoard);
    }

    // 2. 6 Hạng mục Vinh danh Đa chiều + Nút tự tạo ảnh Vinh danh chia sẻ nhóm lớp
    const honorStage = $('#thiDuaHonorStage');
    if (honorStage && window.GeoV2Core && window.GeoV2Core.computeHonorAwards) {
      const period = ui.honorPeriod || 'week';
      const clsFilter = ui.honorClass || 'ALL';
      const classes = Store.getUniqueClasses();
      const awards = window.GeoV2Core.computeHonorAwards(st, { period, classFilter: clsFilter });

      honorStage.innerHTML = `
        <div class="honor6-header">
          <div>
            <span class="sa-flib-eyebrow">🌟 VINH DANH ĐA CHIỀU · TẠO ĐỘNG LỰC CHO MỌI HỌC SINH</span>
            <h3>6 Hạng mục Vinh danh ${period === 'month' ? 'Cuối Tháng' : 'Cuối Tuần'}</h3>
            <p class="muted small">Không chỉ vinh danh điểm cao nhất — ghi nhận cả sự <strong>chuyên cần</strong>, <strong>bứt phá</strong>, <strong>nỗ lực sửa lỗi</strong>, <strong>tốc độ</strong> và <strong>tập thể lớp</strong>.</p>
          </div>
          <div class="honor6-controls">
            <div class="mode-switch" id="honorPeriodTabs">
              <button type="button" class="mode-btn ${period === 'week' ? 'active' : ''}" data-hperiod="week">Tuần này</button>
              <button type="button" class="mode-btn ${period === 'month' ? 'active' : ''}" data-hperiod="month">Tháng này</button>
            </div>
            <select id="honorClassSelect" class="select-input" style="width:auto;min-width:196px;height:38px;white-space:nowrap;" aria-label="Lọc lớp vinh danh">
              <option value="ALL" ${clsFilter === 'ALL' ? 'selected' : ''}>Toàn trường (${classes.length} lớp)</option>
              ${classes.map((c) => `<option value="${esc(c)}" ${clsFilter === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('')}
            </select>
            <button type="button" class="btn btn-orange btn-sm" id="openHonorPosterBtn">🖼️ Tạo ảnh Vinh danh</button>
          </div>
        </div>

        <div class="honor6-grid">
          ${awards
            .map(
              (a) => `
              <article class="honor6-card htone-${esc(a.tone)}">
                <div class="honor6-top">
                  <span class="honor6-ico" aria-hidden="true">${HONOR_CATEGORY_ICONS[a.id] || ''}</span>
                  <div>
                    <h4>${esc(a.title)}</h4>
                    <span class="honor6-crit">${esc(a.criteria)}</span>
                  </div>
                </div>
                <div class="honor6-winner">
                  <strong>${esc(a.winnerName)}</strong>
                  <span class="honor6-sub">${esc(a.winnerSub)}</span>
                </div>
                <div class="honor6-metric">${esc(a.metricText)}</div>
              </article>`
            )
            .join('')}
        </div>`;

      $$('[data-hperiod]', honorStage).forEach((btn) => {
        btn.addEventListener('click', () => {
          ui.honorPeriod = btn.dataset.hperiod;
          renderThiDuaShowcase(cur);
        });
      });
      $('#honorClassSelect', honorStage)?.addEventListener('change', (e) => {
        ui.honorClass = e.target.value;
        renderThiDuaShowcase(cur);
      });
      $('#openHonorPosterBtn', honorStage)?.addEventListener('click', () => {
        openHonorPosterModal(ui.honorPeriod || 'week', ui.honorClass || 'ALL');
      });
    }
  }

  // ==================== TỰ ĐỘNG TẠO ẢNH VINH DANH PNG (1200x1500) GỬI NHÓM LỚP ====================
  function drawRoundedRect(ctx, x, y, w, h, r) {
    const rad = Math.min(r, w / 2, h / 2);
    ctx.beginPath();
    ctx.moveTo(x + rad, y);
    ctx.arcTo(x + w, y, x + w, y + h, rad);
    ctx.arcTo(x + w, y + h, x, y + h, rad);
    ctx.arcTo(x, y + h, x, y, rad);
    ctx.arcTo(x, y, x + w, y, rad);
    ctx.closePath();
  }

  function drawStar(ctx, cx, cy, spikes, outerR, innerR, fill) {
    let rot = (Math.PI / 2) * 3;
    const step = Math.PI / spikes;
    ctx.beginPath();
    ctx.moveTo(cx, cy - outerR);
    for (let i = 0; i < spikes; i++) {
      ctx.lineTo(cx + Math.cos(rot) * outerR, cy + Math.sin(rot) * outerR);
      rot += step;
      ctx.lineTo(cx + Math.cos(rot) * innerR, cy + Math.sin(rot) * innerR);
      rot += step;
    }
    ctx.closePath();
    ctx.fillStyle = fill;
    ctx.fill();
  }

  function compressPortraitFileToDataUrl(file, size = 256) {
    return new Promise((resolve, reject) => {
      if (!file || !file.type || !file.type.startsWith('image/')) {
        reject(new Error('Vui lòng chọn tệp hình ảnh (JPG, PNG, WEBP).'));
        return;
      }
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Không thể đọc tệp ảnh.'));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error('Tệp ảnh không hợp lệ.'));
        img.onload = () => {
          const canvas = document.createElement('canvas');
          canvas.width = size;
          canvas.height = size;
          const ctx = canvas.getContext('2d');
          const minSide = Math.min(img.width, img.height);
          const sx = (img.width - minSide) / 2;
          const sy = Math.max(0, (img.height - minSide) * 0.28);
          ctx.drawImage(img, sx, sy, minSide, minSide, 0, 0, size, size);
          resolve(canvas.toDataURL('image/jpeg', 0.86));
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function loadCanvasImage(src) {
    return new Promise((resolve) => {
      if (!src) {
        resolve(null);
        return;
      }
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => resolve(null);
      img.src = src;
    });
  }

  async function triggerHonorPhotoUploadFor(studentId, studentName, onDone) {
    if (!studentId) return;
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/*';
    input.addEventListener('change', async () => {
      const file = input.files && input.files[0];
      if (!file) return;
      try {
        const dataUrl = await compressPortraitFileToDataUrl(file, 256);
        Store.setHonorPhoto(studentId, dataUrl);
        toast(`📷 Đã chèn ảnh của ${studentName} vào vòng nguyệt quế!`, 'success');
        if (typeof onDone === 'function') onDone();
      } catch (err) {
        toast('⚠️ ' + (err && err.message ? err.message : 'Không thể tải ảnh này.'), 'danger');
      }
    });
    input.click();
  }

  async function renderHonorPosterCanvas(period = 'week', classFilter = 'ALL') {
    const canvas = $('#honorPosterCanvas');
    if (!canvas || !window.GeoV2Core) return;
    const ctx = canvas.getContext('2d');
    const st = Store.getState();
    const W = 1200;
    const H = 1500;
    canvas.width = W;
    canvas.height = H;

    // Preload uploaded portraits for Top 3
    const pool0 = (st.students || []).filter((s) => classFilter === 'ALL' || s.className === classFilter);
    const sorted0 = [...pool0].sort((a, b) => {
      const va = period === 'month' ? (a.monthlyPoints || 0) : (a.weeklyPoints || 0);
      const vb = period === 'month' ? (b.monthlyPoints || 0) : (b.weeklyPoints || 0);
      return vb - va || (b.avgScore || 0) - (a.avgScore || 0);
    });
    const top3Pre = [sorted0[1] || sorted0[0], sorted0[0], sorted0[2] || sorted0[0]];
    const loadedImgs = await Promise.all(
      top3Pre.map((s) => loadCanvasImage(s ? Store.getHonorPhoto(s.id) : ''))
    );

    // 1. Soft light background
    const bgGrad = ctx.createLinearGradient(0, 0, 0, H);
    bgGrad.addColorStop(0, '#f0fdf9');
    bgGrad.addColorStop(1, '#f8fafc');
    ctx.fillStyle = bgGrad;
    ctx.fillRect(0, 0, W, H);

    // 2. Festive Emerald-Teal Top Banner
    const headGrad = ctx.createLinearGradient(0, 0, W, 250);
    headGrad.addColorStop(0, '#065f46');
    headGrad.addColorStop(0.55, '#047868');
    headGrad.addColorStop(1, '#0f766e');
    drawRoundedRect(ctx, 36, 32, W - 72, 210, 28);
    ctx.fillStyle = headGrad;
    ctx.fill();

    // Decorative subtle gold stars
    drawStar(ctx, 110, 95, 5, 16, 7, 'rgba(253, 224, 71, 0.35)');
    drawStar(ctx, 1090, 95, 5, 18, 8, 'rgba(253, 224, 71, 0.35)');
    drawStar(ctx, 165, 195, 5, 10, 4, 'rgba(255, 255, 255, 0.25)');
    drawStar(ctx, 1035, 195, 5, 10, 4, 'rgba(255, 255, 255, 0.25)');

    ctx.textAlign = 'center';
    ctx.fillStyle = '#fde68a';
    ctx.font = '800 22px "Be Vietnam Pro", Arial, sans-serif';
    ctx.fillText('GEO MASTER 2027 · HỆ THỐNG ÔN THI TỐT NGHIỆP THPT MÔN ĐỊA LÍ', W / 2, 86);

    ctx.fillStyle = '#ffffff';
    ctx.font = '800 48px "Be Vietnam Pro", Arial, sans-serif';
    ctx.fillText(period === 'month' ? 'BẢNG VÀNG VINH DANH CUỐI THÁNG' : 'BẢNG VÀNG VINH DANH CUỐI TUẦN', W / 2, 150);

    const scopeLabel = classFilter && classFilter !== 'ALL' ? `Lớp ${classFilter}` : `Toàn trường (${Store.getUniqueClasses().length} lớp)`;
    const todayVN = formatDateVN(window.GeoV2Core.getVietnamDate());
    ctx.fillStyle = '#d1fae5';
    ctx.font = '600 24px "Be Vietnam Pro", Arial, sans-serif';
    ctx.fillText(`${scopeLabel}  •  Cập nhật ngày ${todayVN}`, W / 2, 202);

    // 3. Top 3 Gala Award Stage (Sân khấu ánh đèn + Vòng nguyệt quế + Bục 2 - 1 - 3)
    const pool = (st.students || []).filter((s) => classFilter === 'ALL' || s.className === classFilter);
    const sorted = [...pool].sort((a, b) => {
      const va = period === 'month' ? (a.monthlyPoints || 0) : (a.weeklyPoints || 0);
      const vb = period === 'month' ? (b.monthlyPoints || 0) : (b.weeklyPoints || 0);
      return vb - va || (b.avgScore || 0) - (a.avgScore || 0);
    });
    const top3 = [sorted[1] || sorted[0], sorted[0], sorted[2] || sorted[0]];

    ctx.save();
    drawRoundedRect(ctx, 36, 268, W - 72, 412, 26);
    const stageGrad = ctx.createLinearGradient(0, 268, 0, 680);
    stageGrad.addColorStop(0, '#071b31');
    stageGrad.addColorStop(0.55, '#0b3248');
    stageGrad.addColorStop(1, '#082026');
    ctx.fillStyle = stageGrad;
    ctx.fill();
    ctx.clip();

    // 3 Volumetric spotlight beams on canvas
    const drawBeam = (topX, botX1, botX2, rgbaTop) => {
      const g = ctx.createLinearGradient(topX, 268, (botX1 + botX2) / 2, 680);
      g.addColorStop(0, rgbaTop);
      g.addColorStop(1, 'rgba(255,255,255,0)');
      ctx.beginPath();
      ctx.moveTo(topX - 18, 268);
      ctx.lineTo(topX + 18, 268);
      ctx.lineTo(botX2, 680);
      ctx.lineTo(botX1, 680);
      ctx.closePath();
      ctx.fillStyle = g;
      ctx.fill();
    };
    drawBeam(250, 80, 420, 'rgba(186, 230, 253, 0.22)');
    drawBeam(600, 380, 820, 'rgba(253, 224, 71, 0.28)');
    drawBeam(950, 780, 1120, 'rgba(253, 186, 116, 0.22)');

    // Illuminated stage floor arc
    ctx.beginPath();
    ctx.ellipse(W / 2, 675, 520, 44, 0, 0, Math.PI * 2);
    ctx.fillStyle = 'rgba(250, 204, 21, 0.14)';
    ctx.fill();

    // Sparkles on stage
    drawStar(ctx, 130, 330, 5, 8, 3, 'rgba(254, 240, 138, 0.7)');
    drawStar(ctx, 1070, 335, 5, 8, 3, 'rgba(254, 240, 138, 0.7)');
    drawStar(ctx, 430, 340, 5, 6, 2.5, 'rgba(186, 230, 253, 0.65)');
    drawStar(ctx, 770, 340, 5, 6, 2.5, 'rgba(254, 240, 138, 0.65)');

    ctx.fillStyle = '#fde68a';
    ctx.font = '800 22px "Be Vietnam Pro", Arial, sans-serif';
    ctx.fillText('✨ SÂN KHẤU VINH DANH TOP 3 BẢNG VÀNG ✨', W / 2, 310);

    const drawCanvasLaurel = (cx, cy, r, leafColor) => {
      ctx.save();
      ctx.fillStyle = leafColor;
      for (let side of [-1, 1]) {
        for (let k = 0; k < 6; k++) {
          const ang = (Math.PI * 0.18) + k * 0.32;
          const lx = cx + side * Math.sin(ang) * (r + 12);
          const ly = cy + Math.cos(ang) * (r + 10);
          ctx.save();
          ctx.translate(lx, ly);
          ctx.rotate(side * (-ang + 0.5));
          ctx.beginPath();
          ctx.ellipse(0, 0, 5, 10, 0, 0, Math.PI * 2);
          ctx.fill();
          ctx.restore();
        }
      }
      ctx.restore();
    };

    const slots = [
      { rank: 2, label: 'Á QUÂN', x: 105, w: 295, blockY: 530, blockH: 126, c1: '#cbd5e1', c2: '#64748b', lip: '#f1f5f9', avBg: '#e2e8f0', avTxt: '#1e293b', laurel: '#cbd5e1', item: top3[0], photoImg: loadedImgs[0] },
      { rank: 1, label: 'QUÁN QUÂN', x: 430, w: 340, blockY: 486, blockH: 170, c1: '#facc15', c2: '#b45309', lip: '#fef08a', avBg: '#fef3c7', avTxt: '#92400e', laurel: '#facc15', item: top3[1], photoImg: loadedImgs[1] },
      { rank: 3, label: 'QUÝ QUÂN', x: 800, w: 295, blockY: 548, blockH: 108, c1: '#f59e0b', c2: '#9a3412', lip: '#fed7aa', avBg: '#ffedd5', avTxt: '#9a3412', laurel: '#fdba74', item: top3[2], photoImg: loadedImgs[2] }
    ];

    slots.forEach((sl) => {
      const cx = sl.x + sl.w / 2;
      // 3D metallic podium block
      const bGrad = ctx.createLinearGradient(sl.x, sl.blockY, sl.x, sl.blockY + sl.blockH);
      bGrad.addColorStop(0, sl.c1);
      bGrad.addColorStop(1, sl.c2);
      drawRoundedRect(ctx, sl.x, sl.blockY, sl.w, sl.blockH, 16);
      ctx.fillStyle = bGrad;
      ctx.fill();

      // Top glossy platform lip
      drawRoundedRect(ctx, sl.x + 4, sl.blockY, sl.w - 8, 12, 6);
      ctx.fillStyle = sl.lip;
      ctx.fill();

      ctx.fillStyle = '#ffffff';
      ctx.font = '800 44px "Be Vietnam Pro", Arial, sans-serif';
      ctx.fillText(String(sl.rank), cx, sl.blockY + sl.blockH / 2 + 12);

      ctx.fillStyle = 'rgba(255,255,255,0.92)';
      ctx.font = '800 15px "Be Vietnam Pro", Arial, sans-serif';
      ctx.fillText(sl.label, cx, sl.blockY + sl.blockH - 18);

      // Laurel wreath + Avatar (hiện ảnh thật nếu GV đã tải lên)
      const avY = sl.blockY - 92;
      const avR = sl.rank === 1 ? 36 : 32;
      if (sl.rank === 1) {
        ctx.beginPath();
        ctx.arc(cx, avY, 56, 0, Math.PI * 2);
        ctx.fillStyle = 'rgba(250, 204, 21, 0.22)';
        ctx.fill();
        drawStar(ctx, cx, avY - 54, 5, 15, 6.5, '#fde047');
      }
      drawCanvasLaurel(cx, avY, avR + 2, sl.laurel);

      ctx.save();
      ctx.beginPath();
      ctx.arc(cx, avY, avR, 0, Math.PI * 2);
      ctx.fillStyle = sl.avBg;
      ctx.fill();
      if (sl.photoImg) {
        ctx.clip();
        ctx.drawImage(sl.photoImg, cx - avR, avY - avR, avR * 2, avR * 2);
      }
      ctx.restore();

      ctx.beginPath();
      ctx.arc(cx, avY, avR, 0, Math.PI * 2);
      ctx.strokeStyle = sl.c1;
      ctx.lineWidth = 3.5;
      ctx.stroke();

      if (!sl.photoImg) {
        ctx.fillStyle = sl.avTxt;
        ctx.font = '800 22px "Be Vietnam Pro", Arial, sans-serif';
        ctx.fillText(sl.item ? initials(sl.item.name) : '--', cx, avY + 8);
      }

      // Name & score
      ctx.fillStyle = '#ffffff';
      ctx.font = '800 21px "Be Vietnam Pro", Arial, sans-serif';
      const nm = sl.item ? sl.item.name : 'Đang cập nhật';
      ctx.fillText(nm.length > 22 ? nm.slice(0, 21) + '…' : nm, cx, sl.blockY - 32);

      const pts = sl.item ? (period === 'month' ? sl.item.monthlyPoints : sl.item.weeklyPoints) : 0;
      ctx.fillStyle = '#fde68a';
      ctx.font = '700 17px "Be Vietnam Pro", Arial, sans-serif';
      ctx.fillText(sl.item ? `${sl.item.className} · ${pts} XP` : '', cx, sl.blockY - 9);
    });
    ctx.restore();

    drawRoundedRect(ctx, 36, 268, W - 72, 412, 26);
    ctx.strokeStyle = 'rgba(251, 191, 36, 0.6)';
    ctx.lineWidth = 3;
    ctx.stroke();

    // 4. 6 Multi-dimensional Honor Awards (2 columns x 3 rows)
    ctx.fillStyle = '#047868';
    ctx.font = '800 28px "Be Vietnam Pro", Arial, sans-serif';
    ctx.fillText('6 HẠNG MỤC VINH DANH ĐA CHIỀU', W / 2, 722);

    const awards = window.GeoV2Core.computeHonorAwards(st, { period, classFilter });
    const toneColors = {
      gold: { accent: '#d97706', bg: '#fffbeb', border: '#fcd34d' },
      orange: { accent: '#ea580c', bg: '#fff7ed', border: '#fdba74' },
      blue: { accent: '#2563eb', bg: '#eff6ff', border: '#93c5fd' },
      teal: { accent: '#0f766e', bg: '#f0fdfa', border: '#5eead4' },
      purple: { accent: '#7c3aed', bg: '#f5f3ff', border: '#c4b5fd' },
      emerald: { accent: '#15803d', bg: '#f0fdf4', border: '#86efac' }
    };

    const cardW = 550;
    const cardH = 195;
    const gapX = 28;
    const gapY = 22;
    const startX = 36;
    const startY = 740;

    awards.forEach((a, i) => {
      const col = i % 2;
      const row = Math.floor(i / 2);
      const x = startX + col * (cardW + gapX);
      const y = startY + row * (cardH + gapY);
      const pal = toneColors[a.tone] || toneColors.teal;

      drawRoundedRect(ctx, x, y, cardW, cardH, 20);
      ctx.fillStyle = '#ffffff';
      ctx.fill();
      ctx.strokeStyle = pal.border;
      ctx.lineWidth = 2.5;
      ctx.stroke();

      // Left color stripe pill
      drawRoundedRect(ctx, x + 18, y + 18, 12, cardH - 36, 6);
      ctx.fillStyle = pal.accent;
      ctx.fill();

      ctx.textAlign = 'left';
      // Category pill
      ctx.fillStyle = pal.accent;
      ctx.font = '800 21px "Be Vietnam Pro", Arial, sans-serif';
      ctx.fillText(a.title, x + 46, y + 48);

      ctx.fillStyle = '#64748b';
      ctx.font = '600 17px "Be Vietnam Pro", Arial, sans-serif';
      ctx.fillText(a.criteria, x + 46, y + 76);

      // Winner name
      ctx.fillStyle = '#0f172a';
      ctx.font = '800 28px "Be Vietnam Pro", Arial, sans-serif';
      const wName = a.winnerName.length > 26 ? a.winnerName.slice(0, 25) + '…' : a.winnerName;
      ctx.fillText(wName, x + 46, y + 124);

      // Sub + Metric
      ctx.fillStyle = '#047868';
      ctx.font = '700 19px "Be Vietnam Pro", Arial, sans-serif';
      ctx.fillText(`${a.winnerSub}  ·  ${a.metricText}`, x + 46, y + 162);

      // Decorative badge star on top right
      drawStar(ctx, x + cardW - 40, y + 42, 5, 16, 7, pal.accent);
    });

    // 5. Footer signature
    drawRoundedRect(ctx, 36, 1396, W - 72, 72, 16);
    ctx.fillStyle = '#0f172a';
    ctx.fill();
    ctx.textAlign = 'center';
    ctx.fillStyle = '#f8fafc';
    ctx.font = '700 21px "Be Vietnam Pro", Arial, sans-serif';
    ctx.fillText('© Nguyễn Thị Ngọc Trâm – GV Địa lí TT GDNN GDTX Trung Mỹ Tây  •  GEO MASTER 2027', W / 2, 1440);
  }

  function renderHpTeacherPhotoStrip() {
    const strip = $('#hpTeacherPhotoStrip');
    if (!strip) return;
    const st = Store.getState();
    if (st.role !== 'teacher') {
      strip.classList.add('hidden');
      strip.innerHTML = '';
      return;
    }
    const period = ui.hpPeriod || 'week';
    const classFilter = ui.hpClass || 'ALL';
    const pool = (st.students || []).filter((s) => classFilter === 'ALL' || s.className === classFilter);
    const sorted = [...pool].sort((a, b) => {
      const va = period === 'month' ? (a.monthlyPoints || 0) : (a.weeklyPoints || 0);
      const vb = period === 'month' ? (b.monthlyPoints || 0) : (b.weeklyPoints || 0);
      return vb - va || (b.avgScore || 0) - (a.avgScore || 0);
    });
    const picks = [
      { rank: 1, medal: '🥇 Hạng 1', stu: sorted[0] },
      { rank: 2, medal: '🥈 Hạng 2', stu: sorted[1] },
      { rank: 3, medal: '🥉 Hạng 3', stu: sorted[2] }
    ].filter((x) => x.stu);

    strip.classList.remove('hidden');
    strip.innerHTML = `
      <span class="hp-ps-label">📷 Chèn ảnh Top 3 vào vòng nguyệt quế:</span>
      <div class="hp-ps-btns">
        ${picks
          .map((p) => {
            const has = Boolean(Store.getHonorPhoto(p.stu.id));
            return `
              <span class="hp-ps-chip">
                <button type="button" class="btn btn-outline btn-sm" data-hp-up-id="${esc(p.stu.id)}" data-hp-up-name="${esc(p.stu.name)}">
                  ${p.medal}: ${has ? '🔄 Đổi ảnh' : '📷 Tải ảnh'} (${esc(p.stu.name.split(' ').slice(-2).join(' '))})
                </button>
                ${has ? `<button type="button" class="hp-ps-del" data-hp-del-id="${esc(p.stu.id)}" title="Xóa ảnh">&times;</button>` : ''}
              </span>`;
          })
          .join('')}
      </div>`;

    $$('[data-hp-up-id]', strip).forEach((btn) => {
      btn.addEventListener('click', () => {
        triggerHonorPhotoUploadFor(btn.dataset.hpUpId, btn.dataset.hpUpName, () => {
          renderHpTeacherPhotoStrip();
          renderHonorPosterCanvas(ui.hpPeriod || 'week', ui.hpClass || 'ALL');
          renderLeaderboard();
        });
      });
    });
    $$('[data-hp-del-id]', strip).forEach((btn) => {
      btn.addEventListener('click', () => {
        Store.removeHonorPhoto(btn.dataset.hpDelId);
        toast('🗑️ Đã xóa ảnh chân dung, quay về chữ viết tắt.', 'warn');
        renderHpTeacherPhotoStrip();
        renderHonorPosterCanvas(ui.hpPeriod || 'week', ui.hpClass || 'ALL');
        renderLeaderboard();
      });
    });
  }

  function openHonorPosterModal(period = 'week', classFilter = 'ALL') {
    const modal = $('#honorPosterModal');
    if (!modal) return;
    ui.hpPeriod = period === 'month' ? 'month' : 'week';
    ui.hpClass = classFilter || 'ALL';

    const sel = $('#hpClassFilter');
    if (sel) {
      const classes = Store.getUniqueClasses();
      sel.innerHTML = `<option value="ALL">Toàn trường (${classes.length} lớp)</option>` + classes.map((c) => `<option value="${esc(c)}">Lớp ${esc(c)}</option>`).join('');
      sel.value = ui.hpClass;
    }
    $$('#hpPeriodSwitch .mode-btn').forEach((b) => b.classList.toggle('active', b.dataset.hpPeriod === ui.hpPeriod));
    modal.classList.remove('hidden');
    renderHpTeacherPhotoStrip();
    renderHonorPosterCanvas(ui.hpPeriod, ui.hpClass);
  }

  const BADGE_VISUALS = {
    atlat: {
      cta: 'Mở Atlat Hotspot →',
      route: 'kho-hinh-anh',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <polygon points="4,9 13,6 23,10 32,7 32,27 23,30 13,26 4,29" fill="#FFFFFF" stroke="#15803D" stroke-width="2" stroke-linejoin="round"/>
        <path d="M13 6v20M23 10v20" stroke="#15803D" stroke-width="1.6"/>
        <circle cx="18" cy="18" r="6" fill="#FEF3C7" stroke="#D97706" stroke-width="1.8"/>
        <path d="M18 13.5l2 4.5-2 4.5-2-4.5 2-4.5Z" fill="#DC2626"/>
      </svg>`
    },
    chart: {
      cta: 'Khám phá Biểu đồ →',
      route: 'kho-hinh-anh',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <path d="M10 11l3-4 5 3.5L23 7l3 4H10Z" fill="#F59E0B" stroke="#B45309" stroke-width="1.6" stroke-linejoin="round"/>
        <rect x="6" y="21" width="5.5" height="9" rx="1.8" fill="#38BDF8" stroke="#1D4ED8" stroke-width="1.7"/>
        <rect x="15.2" y="15" width="5.5" height="15" rx="1.8" fill="#34D399" stroke="#15803D" stroke-width="1.7"/>
        <rect x="24.5" y="18" width="5.5" height="12" rx="1.8" fill="#FB923C" stroke="#C2410C" stroke-width="1.7"/>
        <path d="M4 30h28" stroke="#475569" stroke-width="2" stroke-linecap="round"/>
      </svg>`
    },
    streak30: {
      cta: 'Giữ chuỗi mỗi ngày',
      route: 'home',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <circle cx="18" cy="18" r="13" fill="#FFF7ED" stroke="#EA580C" stroke-width="1.8" stroke-dasharray="3 2.5"/>
        <path d="M18 6c1.2 5.5-4.5 8.5-4.5 13.5a6.2 6.2 0 0 0 12.4 0c0-3.4-2-6.2-3.5-8.2-1.2 2.6-3.2 2.6-3.2 0 0-1.8-.4-3.6-1.2-5.3Z" fill="#FB923C" stroke="#C2410C" stroke-width="1.8" stroke-linejoin="round"/>
        <path d="M18 17c-.8 2-2.2 3.2-2.2 5.2a3 3 0 0 0 6 0c0-1.8-1.3-3.4-3.8-5.2Z" fill="#FDE047"/>
      </svg>`
    },
    streak7: {
      cta: '🔥 Giữ chuỗi ngay',
      route: 'checkin',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <path d="M18 4.5l10.5 4.2v8.2c0 6.2-4.4 10.8-10.5 13.1-6.1-2.3-10.5-6.9-10.5-13.1V8.7L18 4.5Z" fill="#FFFFFF" stroke="#0F766E" stroke-width="2" stroke-linejoin="round"/>
        <path d="M19.5 10l-6.5 9h5l-1.5 7 6.5-9h-5l1.5-7Z" fill="#F59E0B" stroke="#B45309" stroke-width="1.5" stroke-linejoin="round"/>
      </svg>`
    },
    speed: {
      cta: 'Thi thử 35 phút →',
      route: 'trac-nghiem',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <path d="M22.5 6c5.2 0 7.5 2.3 7.5 7.5-3.2 5.2-7.5 9.5-12.8 11.8L11.5 19.6C13.8 14.3 18 10 22.5 6Z" fill="#FFFFFF" stroke="#5B21B6" stroke-width="2" stroke-linejoin="round"/>
        <circle cx="22" cy="14" r="2.7" fill="#38BDF8" stroke="#5B21B6" stroke-width="1.6"/>
        <path d="M11.5 19.6l-4 1 3-5.8M17.2 25.3l-1 4 5.8-3" fill="#FDE047" stroke="#D97706" stroke-width="1.5" stroke-linejoin="round"/>
        <path d="M7 29l4.5-4.5" stroke="#EF4444" stroke-width="2.5" stroke-linecap="round"/>
      </svg>`
    },
    tfmaster: {
      cta: 'Luyện Đúng / Sai →',
      route: 'dung-sai',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <path d="M18 7v22M11 29h14M8 12h20" stroke="#6D28D9" stroke-width="2.2" stroke-linecap="round"/>
        <path d="M9 12l-3.5 8h7L9 12ZM27 12l-3.5 8h7L27 12Z" fill="#DDD6FE" stroke="#6D28D9" stroke-width="1.8" stroke-linejoin="round"/>
        <circle cx="18" cy="18" r="5" fill="#22C55E" stroke="#FFFFFF" stroke-width="1.8"/>
        <path d="M15.8 18l1.6 1.6 3-3.2" stroke="#FFFFFF" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>`
    },
    calc_master: {
      cta: 'Luyện Trả lời ngắn →',
      route: 'tra-loi-ngan',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <rect x="7" y="4" width="22" height="28" rx="4" fill="#FFFBEB" stroke="#B45309" stroke-width="2"/>
        <rect x="11" y="8" width="14" height="5" rx="1.5" fill="#FDE68A" stroke="#D97706" stroke-width="1.4"/>
        <circle cx="12.5" cy="18" r="1.7" fill="#B45309"/><circle cx="18" cy="18" r="1.7" fill="#B45309"/><circle cx="23.5" cy="18" r="1.7" fill="#EA580C"/>
        <circle cx="12.5" cy="23.5" r="1.7" fill="#B45309"/><circle cx="18" cy="23.5" r="1.7" fill="#B45309"/><rect x="21.5" y="21.5" width="4" height="6.5" rx="1.2" fill="#047868"/>
      </svg>`
    },
    diligent: {
      cta: 'Xem Điểm danh thực chất →',
      route: 'thi-dua',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <path d="M18 4.5l10.5 4.2v8.2c0 6.2-4.4 10.8-10.5 13.1-6.1-2.3-10.5-6.9-10.5-13.1V8.7L18 4.5Z" fill="#FFF7ED" stroke="#EA580C" stroke-width="2" stroke-linejoin="round"/>
        <path d="M18 10c1.2 4-3.5 6.3-3.5 9.8a4.6 4.6 0 0 0 9.2 0c0-2.5-1.4-4.6-2.6-6-0.9 1.9-2.3 1.9-2.3 0 0-1.3-.4-2.6-.8-3.8Z" fill="#F97316" stroke="#C2410C" stroke-width="1.5" stroke-linejoin="round"/>
      </svg>`
    },
    breakthrough: {
      cta: 'Chinh phục Đề thi →',
      route: 'de-thi',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <circle cx="18" cy="18" r="13.5" fill="#EFF6FF" stroke="#2563EB" stroke-width="2"/>
        <polyline points="9,23 15,17 19,20 27,11" fill="none" stroke="#16A34A" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>
        <polyline points="21,11 27,11 27,17" fill="none" stroke="#16A34A" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>`
    },
    never_give_up: {
      cta: 'Mở Sổ tay lỗi sai →',
      route: 'hoc-sinh',
      svg: `<svg viewBox="0 0 36 36" fill="none">
        <path d="M18 5l3.6 7.4 8.1 1.2-5.9 5.7 1.4 8.1L18 23.6l-7.2 3.8 1.4-8.1-5.9-5.7 8.1-1.2L18 5Z" fill="#ECFDF5" stroke="#047868" stroke-width="2" stroke-linejoin="round"/>
        <path d="M14.2 18.2l2.6 2.6 5.2-5.6" stroke="#047868" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>`
    }
  };

  function buildRankShieldSvg(tier) {
    return `<svg viewBox="0 0 56 62" fill="none" aria-hidden="true">
      <path d="M28 4L50 13.5V30.5C50 43.8 40.7 53.9 28 58C15.3 53.9 6 43.8 6 30.5V13.5L28 4Z" fill="${tier.bg}" stroke="${tier.color}" stroke-width="3.2" stroke-linejoin="round"/>
      <circle cx="28" cy="30" r="13.5" fill="${tier.color}" fill-opacity="0.16"/>
      <path d="M28 17.5L31.4 24.4L39 25.5L33.5 30.9L34.8 38.5L28 34.9L21.2 38.5L22.5 30.9L17 25.5L24.6 24.4L28 17.5Z" fill="${tier.color}"/>
    </svg>`;
  }

  function renderStudentRankSystem(cur, xpInfo) {
    const wrap = $('#studentRankSystemCard');
    if (!wrap || !window.GeoV2Core || !window.GeoV2Core.XP_RANK_TIERS) return;
    const totalXp = Number((xpInfo && xpInfo.totalXp) || 0);
    const rank = window.GeoV2Core.getStudentRank(totalXp);

    wrap.innerHTML = `
      <div class="card-head wrap-head" style="margin-bottom:14px;">
        <div>
          <h3>🛡️ Hệ thống cấp bậc theo XP</h3>
          <p class="muted small">Tích lũy điểm XP qua học tập thực chất để thăng hạng từ <strong>Tân binh Địa lí</strong> đến <strong>GEO MASTER</strong>.</p>
        </div>
        <span class="pill-soft" style="background:${rank.current.bg};color:${rank.current.color};border:1px solid ${rank.current.border};font-weight:800;">
          Hạng hiện tại: ${esc(rank.current.name)} (${totalXp} XP)
        </span>
      </div>

      <div class="rank-progress-banner">
        <div class="rpb-shield">${buildRankShieldSvg(rank.current)}</div>
        <div class="rpb-info">
          <div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
            <strong>${esc(cur.name)} · <span style="color:${rank.current.color};">${esc(rank.current.name)}</span></strong>
            <span class="small muted">${rank.next ? `Còn <strong>${rank.xpToNext.toLocaleString('vi-VN')} XP</strong> để đạt <strong>${esc(rank.next.name)}</strong>` : '👑 Đã đạt cấp bậc cao nhất GEO MASTER!'}</span>
          </div>
          <div class="progress-track"><div class="progress-fill high" style="width:${Math.max(4, rank.progressPct)}%;background:${rank.current.color};"></div></div>
        </div>
      </div>

      <div class="rank-tiers-grid">
        ${window.GeoV2Core.XP_RANK_TIERS.map((tier, idx) => {
          const isCurrent = tier.id === rank.current.id;
          const isReached = idx <= rank.index;
          return `
            <div class="rank-tier-card ${isCurrent ? 'is-current' : ''} ${isReached ? 'is-reached' : ''}" style="--rt-color:${tier.color};--rt-bg:${tier.bg};--rt-border:${tier.border};">
              ${isCurrent ? '<span class="rt-now-badge">Đang đạt</span>' : isReached ? '<span class="rt-done-badge">✓ Đã qua</span>' : ''}
              <div class="rt-shield">${buildRankShieldSvg(tier)}</div>
              <h4>${esc(tier.name)}</h4>
              <span class="rt-range">${esc(tier.rangeLabel)}</span>
            </div>`;
        }).join('')}
      </div>
    `;
  }

  function renderStudentBadgesShowcase(cur, streak) {
    const card = $('#studentBadgesCard');
    if (!card) return;
    const ownedCount = (cur.badges || []).length;
    const totalCount = Store.BADGE_CATALOG.length;
    const pct = Math.round((ownedCount / Math.max(1, totalCount)) * 100);
    if (!ui.selectedBadgeId || !Store.BADGE_CATALOG.some((x) => x.id === ui.selectedBadgeId)) {
      ui.selectedBadgeId = (cur.badges && cur.badges[0]) || Store.BADGE_CATALOG[0].id;
    }

    const getHint = (b, owned) => {
      if (owned) return '★ Đã sở hữu';
      if (b.id === 'diligent' || b.id === 'streak7') return `Chuỗi ${Math.min(streak, 7)}/7 ngày`;
      if (b.id === 'streak30') return `Chuỗi ${Math.min(streak, 30)}/30 ngày`;
      if (b.id === 'speed') return `Cao nhất ${cur.bestLessonScore || 0}/8.0đ`;
      if (b.id === 'tfmaster') return 'Đạt ≥ 9,0đ Đúng – Sai';
      if (b.id === 'calc_master') return 'Đạt ≥ 8,5đ Trả lời ngắn';
      if (b.id === 'breakthrough') return 'Tăng ≥ +2,0đ so với ĐTB';
      if (b.id === 'never_give_up') return 'Sửa câu sai trong Sổ tay';
      return 'Chạm xem cách mở';
    };

    const selBadge = Store.BADGE_CATALOG.find((x) => x.id === ui.selectedBadgeId) || Store.BADGE_CATALOG[0];
    const selOwned = cur.badges.includes(selBadge.id);
    const selVis = BADGE_VISUALS[selBadge.id] || BADGE_VISUALS.atlat;

    card.innerHTML = `
      <div class="badges-showcase-head">
        <div class="badges-head-left">
          <span class="badges-crest-ico" aria-hidden="true">
            <svg viewBox="0 0 28 28" fill="none">
              <circle cx="14" cy="12" r="7.5" fill="#FDE68A" stroke="#B45309" stroke-width="2"/>
              <path d="M10 18.5L8 25l6-2.5 6 2.5-2-6.5" fill="#7C3AED" stroke="#5B21B6" stroke-width="1.6" stroke-linejoin="round"/>
              <path d="M14 7.5l1.3 2.6 2.9.4-2.1 2 .5 2.9-2.6-1.4-2.6 1.4.5-2.9-2.1-2 2.9-.4L14 7.5Z" fill="#EA580C"/>
            </svg>
          </span>
          <div>
            <h3>🏅 Bộ sưu tập Huy hiệu Đặc biệt &amp; Thành tích</h3>
            <span class="small muted">Gồm 6 Huy hiệu Đặc biệt (Vua tốc độ, Bậc thầy đúng – sai, Thánh tính toán, Chiến binh chuyên cần, Bứt phá ngoạn mục, Không bỏ cuộc) &amp; 4 huy hiệu kỹ năng</span>
          </div>
        </div>
        <span class="badges-count-pill">${ownedCount}/${totalCount}</span>
      </div>

      <div class="badges-progress-strip">
        <div class="badges-progress-track">
          <div class="badges-progress-fill" style="width:${Math.max(ownedCount ? pct : 6, pct)}%;"></div>
        </div>
      </div>

      <div class="badges-showcase-body">
        <div class="badges-medal-grid">
          ${Store.BADGE_CATALOG.map((b) => {
            const owned = cur.badges.includes(b.id);
            const vis = BADGE_VISUALS[b.id] || BADGE_VISUALS.atlat;
            const isSel = b.id === selBadge.id;
            return `
              <button class="badge-medal-card b-${esc(b.id)} ${owned ? 'unlocked' : 'locked'} ${isSel ? 'selected' : ''}" data-pick-badge="${esc(b.id)}" type="button">
                <span class="badge-medal-status">${owned ? '✓ Đạt' : '🔒'}</span>
                <span class="badge-medal-orb" aria-hidden="true">${vis.svg}</span>
                <span class="badge-medal-name">${esc(b.name)}</span>
                <span class="badge-medal-hint">${esc(getHint(b, owned))}</span>
              </button>`;
          }).join('')}
        </div>

        <div class="badge-detail-drawer">
          <div class="badge-detail-left">
            <span class="badge-medal-orb b-${esc(selBadge.id)}" style="width:40px;height:40px;margin:0;flex-shrink:0;" aria-hidden="true">${selVis.svg}</span>
            <div>
              <strong>${selOwned ? '🎉 Đã mở khóa: ' : '🎯 Cách mở khóa: '}${esc(selBadge.name)}</strong>
              <span>${esc(selBadge.desc)}</span>
            </div>
          </div>
          ${
            selOwned
              ? '<span class="mission-done-pill">★ Em đã đạt huy hiệu này!</span>'
              : `<button class="btn btn-primary btn-sm" id="badgeActionBtn" type="button">${esc(selVis.cta)}</button>`
          }
        </div>
      </div>
    `;

    $$('[data-pick-badge]', card).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.selectedBadgeId = btn.dataset.pickBadge;
        renderStudentBadgesShowcase(cur, streak);
      });
    });

    $('#badgeActionBtn', card)?.addEventListener('click', () => {
      if (selVis.route === 'checkin') handleCheckIn();
      else {
        if (selBadge.id === 'chart') ui.mediaSub = 'charts';
        else if (selBadge.id === 'atlat') ui.mediaSub = 'atlas';
        navigate(selVis.route);
      }
    });
  }

  function renderLeaderboard() {
    $$('#leaderboardTabs .mode-btn').forEach((b) => b.classList.toggle('active', b.dataset.lb === ui.lbTab));
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    let sorted = [...st.students];
    let desc = '';

    if (ui.lbTab === 'lesson') {
      desc = 'Tiêu chí: Điểm cao nhất + thời gian nhanh nhất sau mỗi bài luyện.';
      sorted.sort((a, b) => b.bestLessonScore - a.bestLessonScore || a.bestLessonTimeSec - b.bestLessonTimeSec);
    } else if (ui.lbTab === 'week') {
      desc = 'Tiêu chí: Tổng điểm XP thi đua tích lũy từ Thứ 2 → Chủ nhật.';
      sorted.sort((a, b) => b.weeklyPoints - a.weeklyPoints || b.avgScore - a.avgScore);
    } else {
      desc = 'Tiêu chí: Tổng điểm XP tháng + số bài hoàn thành + chuỗi chuyên cần.';
      sorted.sort(
        (a, b) =>
          b.monthlyPoints + b.completedCount * 5 + Store.calcStreak(b.attendanceDates) * 2 -
          (a.monthlyPoints + a.completedCount * 5 + Store.calcStreak(a.attendanceDates) * 2)
      );
    }

    const formatMetric = (s) => {
      if (ui.lbTab === 'lesson') {
        return `${s.bestLessonScore}đ · ${Math.floor((s.bestLessonTimeSec || 0) / 60)}p${(s.bestLessonTimeSec || 0) % 60}s`;
      }
      if (ui.lbTab === 'week') return `${(s.weeklyPoints || 0).toLocaleString('vi-VN')} XP`;
      const mTotal = (s.monthlyPoints || 0) + (s.completedCount || 0) * 5 + Store.calcStreak(s.attendanceDates) * 2;
      return `${mTotal.toLocaleString('vi-VN')} XP`;
    };

    $('#leaderboardDesc').textContent = desc;
    const top10 = sorted.slice(0, 10);
    const p1 = top10[0];
    const p2 = top10[1];
    const p3 = top10[2];
    const expanded = Boolean(ui.lbExpanded);
    const rest = expanded ? top10.slice(3, 10) : top10.slice(3, 5);

    const crownSvg = `<svg viewBox="0 0 40 28" width="38" height="26" fill="none">
      <path d="M4 22L7.5 7L15 14L20 3L25 14L32.5 7L36 22H4Z" fill="url(#gmCrownG)" stroke="#92400E" stroke-width="1.8" stroke-linejoin="round"/>
      <rect x="5" y="22" width="30" height="4" rx="2" fill="#D97706" stroke="#92400E" stroke-width="1.4"/>
      <circle cx="20" cy="3" r="2.3" fill="#FEF08A"/>
      <circle cx="7.5" cy="7" r="2" fill="#34D399"/>
      <circle cx="32.5" cy="7" r="2" fill="#38BDF8"/>
      <defs><linearGradient id="gmCrownG" x1="20" y1="3" x2="20" y2="22" gradientUnits="userSpaceOnUse"><stop stop-color="#FEF08A"/><stop offset="1" stop-color="#F59E0B"/></linearGradient></defs>
    </svg>`;

    const buildLaurelSvg = (c1, c2, glow) => `<svg class="gm-laurel-svg" viewBox="0 0 116 104" fill="none" aria-hidden="true">
      <g fill="${c1}" stroke="${c2}" stroke-width="0.8">
        <!-- Left wreath branch -->
        <path d="M54 94C30 90 14 70 15 44C16 28 24 15 36 8" fill="none" stroke="${c2}" stroke-width="2.2" stroke-linecap="round"/>
        <ellipse cx="29" cy="18" rx="4.5" ry="9" transform="rotate(-38 29 18)"/>
        <ellipse cx="21" cy="29" rx="4.6" ry="9.5" transform="rotate(-58 21 29)"/>
        <ellipse cx="16" cy="43" rx="4.8" ry="10" transform="rotate(-78 16 43)"/>
        <ellipse cx="17" cy="58" rx="4.8" ry="10" transform="rotate(-102 17 58)"/>
        <ellipse cx="23" cy="72" rx="4.7" ry="9.5" transform="rotate(-126 23 72)"/>
        <ellipse cx="34" cy="83" rx="4.5" ry="9" transform="rotate(-148 34 83)"/>
        <ellipse cx="47" cy="90" rx="4.2" ry="8.5" transform="rotate(-168 47 90)"/>
        <!-- Inner left leaves -->
        <ellipse cx="26" cy="39" rx="3.4" ry="7.2" transform="rotate(-22 26 39)" fill="${glow}"/>
        <ellipse cx="26" cy="55" rx="3.4" ry="7.2" transform="rotate(-48 26 55)" fill="${glow}"/>
        <ellipse cx="33" cy="70" rx="3.4" ry="7.2" transform="rotate(-76 33 70)" fill="${glow}"/>
        <!-- Right wreath branch -->
        <path d="M62 94C86 90 102 70 101 44C100 28 92 15 80 8" fill="none" stroke="${c2}" stroke-width="2.2" stroke-linecap="round"/>
        <ellipse cx="87" cy="18" rx="4.5" ry="9" transform="rotate(38 87 18)"/>
        <ellipse cx="95" cy="29" rx="4.6" ry="9.5" transform="rotate(58 95 29)"/>
        <ellipse cx="100" cy="43" rx="4.8" ry="10" transform="rotate(78 100 43)"/>
        <ellipse cx="99" cy="58" rx="4.8" ry="10" transform="rotate(102 99 58)"/>
        <ellipse cx="93" cy="72" rx="4.7" ry="9.5" transform="rotate(126 93 72)"/>
        <ellipse cx="82" cy="83" rx="4.5" ry="9" transform="rotate(148 82 83)"/>
        <ellipse cx="69" cy="90" rx="4.2" ry="8.5" transform="rotate(168 69 90)"/>
        <!-- Inner right leaves -->
        <ellipse cx="90" cy="39" rx="3.4" ry="7.2" transform="rotate(22 90 39)" fill="${glow}"/>
        <ellipse cx="90" cy="55" rx="3.4" ry="7.2" transform="rotate(48 90 55)" fill="${glow}"/>
        <ellipse cx="83" cy="70" rx="3.4" ry="7.2" transform="rotate(76 83 70)" fill="${glow}"/>
        <!-- Bottom ribbon tie -->
        <path d="M58 91L52 101L58 98L64 101L58 91Z" fill="${c2}"/>
        <circle cx="58" cy="92" r="3.4" fill="${glow}" stroke="${c2}" stroke-width="1.2"/>
      </g>
    </svg>`;

    const laurelGold = buildLaurelSvg('#FACC15', '#B45309', '#FEF08A');
    const laurelSilver = buildLaurelSvg('#CBD5E1', '#64748B', '#F8FAFC');
    const laurelBronze = buildLaurelSvg('#FDBA74', '#9A3412', '#FFEDD5');
    const userAvatarSvg = `<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="8.5" r="3.5"/><path d="M5.5 19.5a6.5 6.5 0 0 1 13 0"/></svg>`;

    const isTeacher = st.role === 'teacher';
    const podiumCol = (stu, rank, toneCls, titleLabel, laurelSvg, showCrown) => {
      if (!stu) return '';
      const isMe = cur && stu.id === cur.id;
      const photoUrl = Store.getHonorPhoto(stu.id);
      return `
        <div class="gm-podium-col is-${toneCls} ${isMe ? 'is-me' : ''}">
          <div class="gm-champion-badge-wrap">
            ${showCrown ? `<div class="gm-crown-float" aria-hidden="true">${crownSvg}</div>` : `<div class="gm-rank-mini-tag">Hạng ${rank}</div>`}
            <div class="gm-laurel-wrap ${photoUrl ? 'has-photo' : ''}">
              ${laurelSvg}
              <div class="gm-podium-avatar">
                ${photoUrl ? `<img src="${photoUrl}" alt="${esc(stu.name)}" class="gm-avatar-photo" />` : esc(initials(stu.name))}
              </div>
              ${
                isTeacher
                  ? `<button type="button" class="gm-avatar-upload-btn" data-up-honor-id="${esc(stu.id)}" data-up-honor-name="${esc(stu.name)}" title="Tải ảnh ${esc(stu.name)} vào vòng nguyệt quế">📷</button>`
                  : ''
              }
            </div>
          </div>
          <div class="gm-podium-name">${esc(stu.name)}</div>
          <div class="gm-podium-meta-row">
            <span class="gm-podium-class">${esc(stu.className)}</span>
            <span class="gm-podium-xp">${esc(formatMetric(stu))}</span>
          </div>
          <div class="gm-podium-block">
            <div class="gm-block-top-lip"></div>
            <div class="gm-block-face">
              <span class="gm-block-num">${rank}</span>
              <span class="gm-block-label">${titleLabel}</span>
            </div>
          </div>
        </div>`;
    };

    const teacherTop3Bar = isTeacher
      ? `<div class="gm-teacher-photo-bar" id="gmTeacherPhotoBar">
           <div class="gm-tpb-head">
             <strong>📷 Giáo viên chèn ảnh 3 bạn dẫn đầu vào Vòng nguyệt quế</strong>
             <span class="muted small">Ảnh tự cắt tròn sắc nét, hiển thị cả trên Sân khấu lẫn Ảnh Vinh danh PNG tải về gửi nhóm lớp.</span>
           </div>
           <div class="gm-tpb-slots">
             ${[
               { rank: 1, medal: '🥇 Hạng 1', stu: p1 },
               { rank: 2, medal: '🥈 Hạng 2', stu: p2 },
               { rank: 3, medal: '🥉 Hạng 3', stu: p3 }
             ]
               .filter((x) => x.stu)
               .map((x) => {
                 const ph = Store.getHonorPhoto(x.stu.id);
                 return `
                   <div class="gm-tpb-slot">
                     <div class="gm-tpb-mini">
                       ${ph ? `<img src="${ph}" alt="" class="gm-tpb-thumb" />` : `<span class="gm-tpb-init">${esc(initials(x.stu.name))}</span>`}
                       <div>
                         <small>${x.medal} · ${esc(x.stu.className)}</small>
                         <strong>${esc(x.stu.name)}</strong>
                       </div>
                     </div>
                     <div class="gm-tpb-acts">
                       <button type="button" class="btn btn-primary btn-sm" data-up-honor-id="${esc(x.stu.id)}" data-up-honor-name="${esc(x.stu.name)}">${ph ? '🔄 Đổi ảnh' : '📷 Tải ảnh'}</button>
                       ${ph ? `<button type="button" class="btn btn-outline btn-sm" data-del-honor-id="${esc(x.stu.id)}" title="Xóa ảnh">✕</button>` : ''}
                     </div>
                   </div>`;
               })
               .join('')}
           </div>
         </div>`
      : '';

    const wrap = $('#leaderboardTableWrap');
    wrap.innerHTML = `
      <div class="gm-stage-arena">
        <!-- Dàn đèn chiếu sân khấu & tia sáng hội trường -->
        <div class="gm-stage-truss" aria-hidden="true">
          <span class="gm-lamp is-l"></span>
          <span class="gm-lamp is-c"></span>
          <span class="gm-lamp is-r"></span>
        </div>
        <div class="gm-spotlight gm-beam-left" aria-hidden="true"></div>
        <div class="gm-spotlight gm-beam-center" aria-hidden="true"></div>
        <div class="gm-spotlight gm-beam-right" aria-hidden="true"></div>
        <div class="gm-stage-sparkles" aria-hidden="true">
          <span class="sp-dot d1"></span><span class="sp-dot d2"></span><span class="sp-dot d3"></span>
          <span class="sp-dot d4"></span><span class="sp-dot d5"></span><span class="sp-dot d6"></span>
          <span class="sp-dot d7"></span><span class="sp-dot d8"></span>
        </div>

        <div class="gm-stage-ribbon">
          <span>✨ SÂN KHẤU VINH DANH GEO MASTER · ${ui.lbTab === 'month' ? 'THÁNG NÀY' : ui.lbTab === 'week' ? 'TUẦN NÀY' : 'BÀI TẬP XUẤT SẮC'} ✨</span>
        </div>

        <div class="gm-podium-stage">
          ${podiumCol(p2, 2, 'silver', 'Á QUÂN', laurelSilver, false)}
          ${podiumCol(p1, 1, 'gold', 'QUÁN QUÂN', laurelGold, true)}
          ${podiumCol(p3, 3, 'bronze', 'QUÝ QUÂN', laurelBronze, false)}
        </div>

        <div class="gm-stage-floor" aria-hidden="true"></div>
      </div>

      ${teacherTop3Bar}

      <div class="gm-rank-list">
        ${rest
          .map((s, i) => {
            const rank = i + 4;
            const isMe = cur && s.id === cur.id;
            return `
              <div class="gm-rank-row ${isMe ? 'is-me' : ''}">
                <div class="gm-rr-left">
                  <span class="gm-rr-num">${rank}</span>
                  <span class="gm-rr-av" aria-hidden="true">${userAvatarSvg}</span>
                  <div>
                    <strong>${esc(s.name)}</strong>
                    <span class="muted small"> · ${esc(s.className)}</span>
                  </div>
                </div>
                <strong class="gm-rr-val">${esc(formatMetric(s))}</strong>
              </div>`;
          })
          .join('')}
      </div>
      ${
        top10.length > 5
          ? `<div class="gm-rank-more-wrap">
               <button type="button" class="gm-rank-more-btn" id="gmLbToggleMoreBtn" title="${expanded ? 'Thu gọn Top 5' : 'Xem đủ Top 10'}">
                 ${expanded ? '↑ Thu gọn Top 5' : '↓ Xem thêm hạng 6–10'}
               </button>
             </div>`
          : ''
      }
    `;

    $('#gmLbToggleMoreBtn', wrap)?.addEventListener('click', () => {
      ui.lbExpanded = !ui.lbExpanded;
      renderLeaderboard();
    });

    $$('[data-up-honor-id]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        triggerHonorPhotoUploadFor(btn.dataset.upHonorId, btn.dataset.upHonorName, () => {
          renderLeaderboard();
        });
      });
    });

    $$('[data-del-honor-id]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        Store.removeHonorPhoto(btn.dataset.delHonorId);
        toast('🗑️ Đã xóa ảnh chân dung, quay lại chữ viết tắt.', 'warn');
        renderLeaderboard();
      });
    });
  }

  // ==================== 8. HỆ THỐNG GIÁO VIÊN & TẠO TÀI KHOẢN EXCEL ====================
  function updateSingleAccountLivePreview() {
    const year = $('#academicYearPrefix')?.value || '27';
    const stt = $('#saStt')?.value || '1';
    const cls = $('#saClass')?.value || '12a17';
    const name = $('#saFullName')?.value.trim() || 'Phạm Minh Tuấn';
    const creds = Store.generateStudentCredentials(name, cls, stt, year);
    $('#previewId').textContent = creds.accountId;
    $('#previewPass').textContent = creds.password;
  }

  function renderExcelPreview() {
    const card = $('#excelPreviewCard');
    if (!ui.excelPreviewRows.length) {
      card.classList.add('hidden');
      return;
    }
    card.classList.remove('hidden');
    $('#previewCount').textContent = ui.excelPreviewRows.length;
    $('#excelPreviewTableWrap').innerHTML = `
      <table class="data-table">
        <thead>
          <tr><th>STT</th><th>Họ và tên</th><th>Lớp</th><th>ID đăng nhập</th><th>Mật khẩu mặc định</th></tr>
        </thead>
        <tbody>
          ${ui.excelPreviewRows
            .map(
              (r) => `
              <tr>
                <td>${esc(r.stt)}</td>
                <td><strong>${esc(r.name)}</strong></td>
                <td><span class="pill-soft ${gradePillClass(r.className)}">${esc(r.className)}</span></td>
                <td><code>${esc(r.accountId)}</code></td>
                <td><code>${esc(r.password)}</code></td>
              </tr>`
            )
            .join('')}
        </tbody>
      </table>`;
  }

  function handleExcelFileUpload(file, forcedClassName = '', autoImport = false) {
    if (!file) return;
    const yearPrefix = $('#academicYearPrefix')?.value || '27';
    const ext = file.name.split('.').pop().toLowerCase();

    const finishParsed = (rows) => {
      if (!rows.length) {
        return toast('Không tìm thấy dòng hợp lệ (cần STT | HỌ VÀ TÊN | LỚP).', 'warn');
      }
      if (autoImport) {
        const { created, updated } = Store.bulkUpsertStudents(rows);
        ui.teacherClassFilter = forcedClassName || 'all';
        renderHeader();
        renderTeacher();
        toast(`✅ Lớp ${forcedClassName}: đã thêm mới ${created} & cập nhật ${updated} tài khoản từ ${file.name}!`, 'success');
      } else {
        ui.excelPreviewRows = rows;
        renderExcelPreview();
        toast(`Đã đọc ${rows.length} học sinh từ file ${file.name}!`, 'success');
      }
    };

    if ((ext === 'xlsx' || ext === 'xls') && typeof window.XLSX !== 'undefined') {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const wb = window.XLSX.read(data, { type: 'array' });
          const firstSheet = wb.Sheets[wb.SheetNames[0]];
          const rows2D = window.XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });
          finishParsed(Store.parseExcelRows(rows2D, yearPrefix, forcedClassName));
        } catch (err) {
          toast('Không đọc được file Excel. Hãy kiểm tra lại định dạng hoặc thử dán trực tiếp!', 'warn');
        }
      };
      reader.readAsArrayBuffer(file);
    } else {
      const reader = new FileReader();
      reader.onload = () => {
        const text = String(reader.result || '');
        if (text.includes('<table')) {
          const doc = new DOMParser().parseFromString(text, 'text/html');
          const rows2D = Array.from(doc.querySelectorAll('tr')).map((tr) =>
            Array.from(tr.querySelectorAll('th,td')).map((td) => td.textContent.trim())
          );
          finishParsed(Store.parseExcelRows(rows2D, yearPrefix, forcedClassName));
        } else {
          finishParsed(Store.parsePastedText(text, yearPrefix, forcedClassName));
        }
      };
      reader.readAsText(file, 'UTF-8');
    }
  }

  function renderTheoryUploadPreview() {
    const card = $('#theoryPreviewCard');
    const stage = $('#theoryPreviewStage');
    const draft = ui.pendingTheoryDraft;
    if (!draft) {
      card.classList.add('hidden');
      return;
    }
    card.classList.remove('hidden');
    const { sectionsHtml } = buildTheoryBodyHtml(draft, new Set(), false);
    stage.innerHTML = `
      <div data-grade-theme="${esc(draft.grade)}">
        <div style="margin-bottom:12px;">
          <span class="pill-soft ${gradePillClass(draft.grade)}">Địa lí ${esc(draft.grade)} · ${esc(draft.topic)}</span>
          <h3 style="margin:6px 0 4px;">${esc(draft.title)}</h3>
          <div class="golden-keywords" style="margin-top:8px;">
            ${(draft.keywords || []).map((k) => `<span class="keyword-chip">★ ${esc(k)}</span>`).join('')}
          </div>
        </div>
        ${sectionsHtml}
      </div>`;
  }

  function renderExamUploadPreview() {
    const card = $('#examPreviewCard');
    const body = $('#examPreviewBody');
    const draft = ui.pendingExamDraft;
    if (!draft) {
      card.classList.add('hidden');
      return;
    }
    card.classList.remove('hidden');
    const letters = ['A', 'B', 'C', 'D'];
    const allQs = [...(draft.part1 || []), ...(draft.part2 || []), ...(draft.part3 || [])];
    const mediaTotals = allQs.reduce(
      (acc, q) => {
        const c = countQuestionMedia(q);
        acc.tables += c.tables;
        acc.images += c.images;
        return acc;
      },
      { tables: 0, images: 0 }
    );
    const mediaMetaText =
      mediaTotals.tables || mediaTotals.images
        ? ` · 📊 ${mediaTotals.tables} bảng số liệu · 📈 ${mediaTotals.images} biểu đồ/hình`
        : '';
    $('#examPreviewMeta').textContent =
      `Phần 1: ${draft.part1.length}/18 câu TN (4,5đ) · Phần 2: ${draft.part2.length}/4 câu Đúng/Sai (4,0đ) · Phần 3: ${draft.part3.length}/6 câu Trả lời ngắn 4 kí tự (1,5đ)${mediaMetaText}`;

    const badgeForMedia = (q) => {
      const c = countQuestionMedia(q);
      const tags = [];
      if (c.tables) tags.push(`<span class="geo-media-tag is-tbl">📊 ${c.tables} bảng</span>`);
      if (c.images) tags.push(`<span class="geo-media-tag is-img">📈 ${c.images} biểu đồ</span>`);
      return tags.join(' ');
    };

    const mediaPreviewCards = [];
    const collectMediaCard = (partLabel, idx, q) => {
      const c = countQuestionMedia(q);
      if (!c.tables && !c.images) return;
      mediaPreviewCards.push(`
        <div class="geo-preview-media-card">
          <div class="geo-preview-media-head">
            <strong>${partLabel} · Câu ${idx + 1}</strong>
            <span>${badgeForMedia(q)}</span>
          </div>
          ${renderRichQuestionTextAndMedia(q, q.stem || q.context || q.title || '', { compact: true, stemClass: 'small', afterClass: 'small geo-q-stem-after' })}
        </div>`);
    };
    (draft.part1 || []).forEach((q, i) => collectMediaCard('Phần 1 (TN)', i, q));
    (draft.part2 || []).forEach((q, i) => collectMediaCard('Phần 2 (Đ/S)', i, q));
    (draft.part3 || []).forEach((q, i) => collectMediaCard('Phần 3 (TLN)', i, q));

    body.innerHTML = `
      <div class="teacher-two-col">
        <div>
          <h4 style="margin:0 0 8px;">Phần 1 (${draft.part1.length} câu — Đáp án gạch chân)</h4>
          <div class="table-responsive" style="max-height:280px;overflow-y:auto;">
            <table class="data-table">
              <thead><tr><th>Câu</th><th>Nội dung</th><th>Đáp án</th></tr></thead>
              <tbody>
                ${draft.part1
                  .map(
                    (q, i) => `
                    <tr>
                      <td>${i + 1}</td>
                      <td style="white-space:normal;min-width:180px;">${esc((q.stem || '').slice(0, 75))}${(q.stem || '').length > 75 ? '…' : ''} ${badgeForMedia(q)}</td>
                      <td><strong>${letters[q.answer]}</strong> ${q.hasDetectedUnderline ? '✅' : '⚠️'}</td>
                    </tr>`
                  )
                  .join('')}
              </tbody>
            </table>
          </div>
        </div>
        <div>
          <h4 style="margin:0 0 8px;">Phần 2 (${draft.part2.length} câu Đúng/Sai) &amp; Phần 3 (${draft.part3.length} câu 4 kí tự)</h4>
          <div class="table-responsive" style="max-height:280px;overflow-y:auto;">
            <table class="data-table">
              <thead><tr><th>Phần / Câu</th><th>Đáp án đã nhận diện</th></tr></thead>
              <tbody>
                ${draft.part2
                  .map(
                    (q, i) => `
                    <tr>
                      <td><strong>P2 · Câu ${i + 1}</strong> ${badgeForMedia(q)}</td>
                      <td>${q.statements.map((s) => `${s.key}: <strong>${s.answer ? 'Đ' : 'S'}</strong>`).join(' · ')}</td>
                    </tr>`
                  )
                  .join('')}
                ${draft.part3
                  .map(
                    (q, i) => `
                    <tr>
                      <td><strong>P3 · Câu ${i + 1}</strong> ${badgeForMedia(q)}</td>
                      <td><code>${esc(q.displayAnswer)}</code> <span class="muted small">(${String(q.displayAnswer || '').length}/4 kí tự)</span></td>
                    </tr>`
                  )
                  .join('')}
              </tbody>
            </table>
          </div>
        </div>
      </div>
      ${
        mediaPreviewCards.length
          ? `<div class="geo-preview-media-section">
              <h4 style="margin:12px 0 8px;">📊 Xem trước Bảng số liệu &amp; Biểu đồ đã tách chuẩn từ file Word (${mediaPreviewCards.length} câu)</h4>
              <div class="geo-preview-media-grid">${mediaPreviewCards.join('')}</div>
            </div>`
          : ''
      }`;
  }

  function getMissingRows() {
    const st = Store.getState();
    const today = Store.getToday();
    const rows = [];
    st.assignments.forEach((as) => {
      st.students.forEach((s) => {
        const applies = as.className === 'Tất cả' || as.className === s.className;
        if (applies && !as.completedBy.includes(s.id)) {
          rows.push({ student: s, assignment: as, overdue: as.deadline < today });
        }
      });
    });
    return rows;
  }

  // ==================== XUẤT BÁO CÁO NHIỆM VỤ EXCEL & PDF ====================
  function exportSingleAssignmentExcel(as, filterClass = 'all') {
    const st = Store.getState();
    const cls = filterClass && filterClass !== 'all' ? filterClass : 'all';
    const targets = st.students.filter(
      (s) => Store.assignmentAppliesToStudent(as, s) && (cls === 'all' || s.className === cls)
    );
    const passSc = Number(as.passScore ?? 5);
    const maxAtt = Number(as.maxAttempts ?? 0);
    const attMap = as.attemptsByStudent || {};
    const scoreMap = as.scoresByStudent || {};
    const subMap = as.submissionsByStudent || {};
    const headers = ['STT', 'ID học sinh', 'Họ và tên', 'Lớp', 'Số lần làm', 'Điểm số', 'Vi phạm', `Đạt ≥ ${passSc}đ`, 'Trạng thái'];
    const rows = targets.map((s, idx) => {
      const done = (as.completedBy || []).includes(s.id);
      const sub = subMap[s.id];
      const att = Number(attMap[s.id] || (sub || done ? 1 : 0));
      const hasSc = scoreMap[s.id] !== undefined || (sub && sub.score !== undefined);
      const numSc = scoreMap[s.id] !== undefined ? Number(scoreMap[s.id]) : sub ? Number(sub.score) : null;
      const sc = hasSc && numSc !== null ? numSc.toFixed(2) : done ? String(s.bestLessonScore || s.avgScore || '—') : 'Chưa nộp';
      const passed = hasSc && numSc !== null ? numSc >= passSc : done;
      const vio = sub ? Number(sub.violationCount || 0) : 0;
      return [
        idx + 1,
        s.accountId,
        s.name,
        s.className,
        maxAtt > 0 ? `${att}/${maxAtt}` : `${att}`,
        sc,
        vio,
        att === 0 ? 'Chưa làm' : passed ? 'Đạt' : 'Chưa đạt',
        done || sub ? 'Đã nộp' : att > 0 ? 'Cần làm lại' : 'Chưa nộp'
      ];
    });
    const safeName = stripAccents(as.title || 'Nhiem_vu').replace(/[^a-zA-Z0-9]+/g, '_').slice(0, 34);
    const clsSlug = cls === 'all' ? 'Tat_ca_lop' : `Lop_${cls}`;
    const clsTitle = cls === 'all' ? as.className : `Lớp ${cls}`;
    exportExcelFile(
      `Diem_${safeName}_${clsSlug}_${Store.getToday()}.xls`,
      `BẢNG ĐIỂM BÀI KIỂM TRA: ${as.title} — ${clsTitle} (Hạn: ${formatDateVN(as.deadline)} · Đạt ≥ ${passSc}đ)`,
      headers,
      rows
    );
    toast(`📥 Đã tải Excel điểm "${as.title}" (${clsTitle})!`, 'success');
  }

  function exportAllAssignmentsExcel() {
    const st = Store.getState();
    const list = st.assignments || [];
    if (!list.length) return toast('Chưa có nhiệm vụ nào để xuất Excel.', 'warn');
    const headers = ['STT', 'Tên nhiệm vụ', 'Lớp nhận bài', 'Dạng bài', 'Hạn chót', 'Giới hạn lượt', 'Mức điểm đạt', 'Đã hoàn thành', 'Tỉ lệ (%)'];
    const rows = list.map((as, idx) => {
      const targets = st.students.filter((s) => Store.assignmentAppliesToStudent(as, s));
      const done = targets.filter((s) => (as.completedBy || []).includes(s.id)).length;
      const pct = targets.length ? Math.round((done / targets.length) * 100) : 0;
      return [
        idx + 1,
        as.title,
        as.className,
        typeLabel(as.type),
        `${formatDateVN(as.deadline)} ${as.deadlineTime || '23:59'}`,
        Number(as.maxAttempts || 0) > 0 ? `${as.maxAttempts} lần` : 'Không giới hạn',
        `≥ ${Number(as.passScore ?? 5)}đ`,
        `${done}/${targets.length}`,
        `${pct}%`
      ];
    });
    exportExcelFile(
      `Tong_hop_Nhiem_vu_${Store.getToday()}.xls`,
      `BÁO CÁO TỔNG HỢP QUẢN LÍ VÀ GIAO NHIỆM VỤ (${formatDateVN(Store.getToday())})`,
      headers,
      rows
    );
    toast('📥 Đã xuất báo cáo tổng hợp nhiệm vụ ra Excel!', 'success');
  }

  function openAssignmentPdfReport(as, filterClass = 'all') {
    const modal = $('#pdfReportModal');
    const sheet = $('#pdfReportSheet');
    if (!modal || !sheet) return;
    const st = Store.getState();
    const cls = filterClass && filterClass !== 'all' ? filterClass : 'all';
    const targets = st.students.filter(
      (s) => Store.assignmentAppliesToStudent(as, s) && (cls === 'all' || s.className === cls)
    );
    const passSc = Number(as.passScore ?? 5);
    const maxAtt = Number(as.maxAttempts ?? 0);
    const attMap = as.attemptsByStudent || {};
    const scoreMap = as.scoresByStudent || {};
    const subMap = as.submissionsByStudent || {};
    const submittedScores = targets
      .map((s) => (scoreMap[s.id] !== undefined ? Number(scoreMap[s.id]) : subMap[s.id] ? Number(subMap[s.id].score) : null))
      .filter((v) => v !== null && !Number.isNaN(v));
    const avgScoreStr = submittedScores.length
      ? (submittedScores.reduce((a, b) => a + b, 0) / submittedScores.length).toFixed(2)
      : '—';
    const done = targets.filter((s) => (as.completedBy || []).includes(s.id) || Boolean(subMap[s.id])).length;
    const pct = targets.length ? Math.round((done / targets.length) * 100) : 0;
    const todayVN = formatDateVN(Store.getToday());
    const clsTitle = cls === 'all' ? as.className : `Lớp ${cls}`;

    sheet.innerHTML = `
      <div class="pdf-doc-head">
        <div>
          <strong>TT GDNN – GDTX TRUNG MỸ TÂY</strong>
          <div>BỘ MÔN ĐỊA LÍ THPT · GEO MASTER 2027</div>
        </div>
        <div style="text-align:right;">
          <strong>BẢNG ĐIỂM BÀI KIỂM TRA</strong>
          <div>Ngày xuất: ${todayVN}</div>
        </div>
      </div>
      <h2 class="pdf-doc-title">${esc(as.title)} — ${esc(clsTitle)}</h2>
      <div class="pdf-meta-grid">
        <div><span>Lớp áp dụng:</span> <strong>${esc(clsTitle)}</strong></div>
        <div><span>Sĩ số / Đã nộp:</span> <strong>${done}/${targets.length} HS (${pct}%)</strong></div>
        <div><span>Điểm trung bình:</span> <strong>${avgScoreStr} / 10</strong></div>
        <div><span>Thời hạn nộp:</span> <strong>${formatDateVN(as.deadline)} · ${esc(as.deadlineTime || '23:59')}</strong></div>
        <div><span>Số lần làm bài:</span> <strong>${maxAtt > 0 ? `Tối đa ${maxAtt} lần` : 'Không giới hạn'}</strong></div>
        <div><span>Mức điểm đạt:</span> <strong>≥ ${String(passSc).replace('.', ',')} / 10 điểm</strong></div>
      </div>
      ${as.note ? `<p class="pdf-note"><strong>Ghi chú giáo viên:</strong> ${esc(as.note)}</p>` : ''}
      <table class="pdf-table">
        <thead>
          <tr><th>STT</th><th>ID</th><th>Họ và tên</th><th>Lớp</th><th>Lượt làm</th><th>Điểm số</th><th>Vi phạm</th><th>Đánh giá</th></tr>
        </thead>
        <tbody>
          ${targets
            .map((s, idx) => {
              const isDone = (as.completedBy || []).includes(s.id);
              const sub = subMap[s.id];
              const att = Number(attMap[s.id] || (sub || isDone ? 1 : 0));
              const hasSc = scoreMap[s.id] !== undefined || (sub && sub.score !== undefined);
              const numSc = scoreMap[s.id] !== undefined ? Number(scoreMap[s.id]) : sub ? Number(sub.score) : null;
              const sc = hasSc && numSc !== null ? numSc.toFixed(2) : isDone ? String(s.bestLessonScore || s.avgScore || '—') : 'Chưa nộp';
              const passed = hasSc && numSc !== null ? numSc >= passSc : isDone;
              const vio = sub ? Number(sub.violationCount || 0) : 0;
              const stTxt = att === 0 ? 'Chưa nộp' : passed ? 'Đạt yêu cầu' : 'Chưa đạt';
              return `<tr><td>${idx + 1}</td><td>${esc(s.accountId)}</td><td>${esc(s.name)}</td><td>${esc(s.className)}</td><td>${maxAtt > 0 ? `${att}/${maxAtt}` : att}</td><td><strong>${esc(sc)}</strong></td><td>${vio}</td><td>${stTxt}</td></tr>`;
            })
            .join('')}
        </tbody>
      </table>
      <div class="pdf-sign-row">
        <div></div>
        <div class="pdf-sign-box">
          <div>TP. Hồ Chí Minh, ngày ${todayVN}</div>
          <strong>GIÁO VIÊN PHỤ TRÁCH</strong>
          <div style="margin-top:42px;"><strong>Nguyễn Thị Ngọc Trâm</strong></div>
        </div>
      </div>`;
    modal.classList.remove('hidden');
  }

  function openAllAssignmentsPdfReport() {
    const modal = $('#pdfReportModal');
    const sheet = $('#pdfReportSheet');
    if (!modal || !sheet) return;
    const st = Store.getState();
    const list = st.assignments || [];
    const todayVN = formatDateVN(Store.getToday());

    sheet.innerHTML = `
      <div class="pdf-doc-head">
        <div>
          <strong>TT GDNN – GDTX TRUNG MỸ TÂY</strong>
          <div>BỘ MÔN ĐỊA LÍ THPT · GEO MASTER 2027</div>
        </div>
        <div style="text-align:right;">
          <strong>BÁO CÁO TỔNG HỢP GIAO NHIỆM VỤ</strong>
          <div>Ngày xuất: ${todayVN}</div>
        </div>
      </div>
      <h2 class="pdf-doc-title">TỔNG HỢP TIẾN ĐỘ HOÀN THÀNH NHIỆM VỤ CÁC LỚP</h2>
      <div class="pdf-meta-grid">
        <div><span>Tổng nhiệm vụ đã giao:</span> <strong>${list.length} nhiệm vụ</strong></div>
        <div><span>Tổng số lớp:</span> <strong>${Store.getUniqueClasses().length} lớp</strong></div>
        <div><span>Tổng sĩ số học sinh:</span> <strong>${st.students.length} học sinh</strong></div>
      </div>
      <table class="pdf-table">
        <thead>
          <tr><th>STT</th><th>Tên nhiệm vụ</th><th>Lớp</th><th>Dạng bài</th><th>Hạn chót</th><th>Lượt làm</th><th>Mức đạt</th><th>Hoàn thành</th></tr>
        </thead>
        <tbody>
          ${
            list.length
              ? list
                  .map((as, idx) => {
                    const targets = st.students.filter((s) => Store.assignmentAppliesToStudent(as, s));
                    const done = targets.filter((s) => (as.completedBy || []).includes(s.id)).length;
                    const pct = targets.length ? Math.round((done / targets.length) * 100) : 0;
                    return `<tr><td>${idx + 1}</td><td><strong>${esc(as.title)}</strong></td><td>${esc(as.className)}</td><td>${esc(typeLabel(as.type))}</td><td>${formatDateVN(as.deadline)} ${esc(as.deadlineTime || '23:59')}</td><td>${Number(as.maxAttempts || 0) > 0 ? `${as.maxAttempts} lần` : 'Không GH'}</td><td>≥ ${Number(as.passScore ?? 5)}đ</td><td><strong>${done}/${targets.length} (${pct}%)</strong></td></tr>`;
                  })
                  .join('')
              : '<tr><td colspan="8" style="text-align:center;">Chưa có nhiệm vụ nào được giao.</td></tr>'
          }
        </tbody>
      </table>
      <div class="pdf-sign-row">
        <div></div>
        <div class="pdf-sign-box">
          <div>TP. Hồ Chí Minh, ngày ${todayVN}</div>
          <strong>GIÁO VIÊN PHỤ TRÁCH</strong>
          <div style="margin-top:42px;"><strong>Nguyễn Thị Ngọc Trâm</strong></div>
        </div>
      </div>`;
    modal.classList.remove('hidden');
  }

  let lastTeacherSubSyncTs = 0;
  async function syncCloudSubmissionsToTeacher(force = false, notify = false) {
    if (Store.getState().role !== 'teacher') return { importedCount: 0 };
    const now = Date.now();
    if (!force && now - lastTeacherSubSyncTs < 8000) return { importedCount: 0 };
    lastTeacherSubSyncTs = now;
    try {
      if (!window.GeoLiveCloud) return { importedCount: 0 };
      if (!window.GeoLiveCloud.isActive || !window.GeoLiveCloud.isActive()) {
        if (window.GeoLiveCloud.probeVercelApi) await window.GeoLiveCloud.probeVercelApi(force);
      }
      if (!window.GeoLiveCloud.isActive || !window.GeoLiveCloud.isActive()) {
        if (notify) toast('⚠️ Chưa kết nối Cloud/Vercel Live API. Cô bấm 📡 Theo dõi giám sát → ☁️ Kết nối ĐT HS để cấu hình.', 'warn');
        return { importedCount: 0 };
      }
      const rows = await window.GeoLiveCloud.fetchAllSessions(force);
      const res = Store.ingestCloudSubmissions(rows);
      if (res && (res.importedCount > 0 || res.importedViolations > 0 || res.changed)) {
        if (ui.route === 'giao-vien') {
          renderTeacher(true);
        }
        renderNotifications();
        if (notify) {
          const parts = [];
          if (res.importedCount) parts.push(`${res.importedCount} bài nộp`);
          if (res.importedViolations) parts.push(`${res.importedViolations} vi phạm`);
          toast(`📥 Đã nhận ${parts.length ? parts.join(' & ') : 'dữ liệu mới'} từ điện thoại học sinh!`, 'success');
        }
      } else if (notify) {
        const subCnt = (rows || []).filter((r) => r && r.status === 'submitted').length;
        const vioCnt = (rows || []).filter((r) => r && Number(r.violation_count || 0) > 0).length;
        toast(
          subCnt || vioCnt
            ? `✅ Đã đồng bộ đủ (${subCnt} bài nộp · ${vioCnt} vi phạm) từ máy chủ Cloud!`
            : 'ℹ️ Hiện chưa có bài nộp hay vi phạm mới nào trên máy chủ Cloud.',
          'info'
        );
      }
      return res || { importedCount: 0 };
    } catch (_) {
      return { importedCount: 0 };
    }
  }

  function renderTeacher(skipCloudPull = false) {
    Store.reloadFromStorage();
    if (!skipCloudPull) {
      syncCloudSubmissionsToTeacher(false, false);
    }
    const st = Store.getState();
    const today = Store.getToday();
    const classes = Store.getUniqueClasses();
    const checkedTodayCount = st.students.filter((s) => s.attendanceDates.includes(today)).length;
    const missingRows = getMissingRows();

    const violations = st.examViolations || [];
    const pendingVioCount = violations.filter((v) => v.status === 'pending').length;
    const vioTabBadge = $('#teacherViolationTabCount');
    if (vioTabBadge) vioTabBadge.textContent = pendingVioCount || violations.length;

    $('#teacherKpiGrid').innerHTML = `
      <div class="kpi-card"><small>Tổng số học sinh</small><strong>${st.students.length}</strong><span class="muted small">${classes.length} lớp đang quản lý</span></div>
      <div class="kpi-card"><small>🔥 Giữ chuỗi hôm nay</small><strong>${checkedTodayCount}/${st.students.length}</strong><span class="muted small">${Math.round((checkedTodayCount / Math.max(1, st.students.length)) * 100)}% đã đăng nhập</span></div>
      <div class="kpi-card"><small>Chưa hoàn thành</small><strong style="color:var(--warning);">${missingRows.length}</strong><span class="muted small">${st.assignments.length} bài đã giao</span></div>
      <div class="kpi-card" style="${pendingVioCount ? 'border-color:#fca5a5;background:#fef2f2;cursor:pointer;' : ''}" id="kpiViolationsCard"><small>🚨 Phạm quy thi 35p</small><strong style="color:${violations.length ? '#dc2626' : 'var(--success)'};">${violations.length}</strong><span class="muted small">${pendingVioCount ? `${pendingVioCount} trường hợp chờ trừ điểm` : 'Chưa có vi phạm chờ xử lí'}</span></div>
    `;
    $('#kpiViolationsCard')?.addEventListener('click', () => {
      ui.teacherSub = 'violations';
      renderTeacher();
    });

    $$('#teacherSubTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.tsub === ui.teacherSub));
    $$('.teacher-subview').forEach((v) => v.classList.toggle('active', v.id === 'tsub-' + ui.teacherSub));

    // Populate dynamic class dropdowns
    if (!classes.includes(ui.selectedUploadClass) && classes.length) {
      ui.selectedUploadClass = classes[0];
    }

    const classCardsWrap = $('#teacherClassCardsGrid');
    if (classCardsWrap) {
      classCardsWrap.innerHTML = classes
        .map((cl) => {
          const members = st.students.filter((s) => s.className === cl);
          const present = members.filter((s) => s.attendanceDates.includes(today)).length;
          const g = Store.extractGradeFromClass(cl);
          const isSel = ui.selectedUploadClass === cl;
          return `
            <div class="class-card-tile g${g} ${isSel ? 'selected' : ''}" data-select-class="${esc(cl)}">
              <div style="display:flex;justify-content:space-between;align-items:center;">
                <strong style="font-size:1.05rem;">Lớp ${esc(cl)}</strong>
                <span class="pill-soft ${gradePillClass(cl)}">Khối ${g}</span>
              </div>
              <div class="muted small">Sĩ số: <strong>${members.length} HS</strong> · Giữ chuỗi hôm nay: <strong>${present}/${members.length}</strong></div>
              <div class="btn-row" style="margin-top:4px;">
                <button class="btn btn-outline btn-sm" data-pick-upload-class="${esc(cl)}" type="button">📂 Upload Excel</button>
                <button class="btn btn-outline btn-sm" data-open-class-report="${esc(cl)}" type="button">📊 Báo cáo lớp</button>
              </div>
            </div>`;
        })
        .join('');

      $$('[data-select-class]', classCardsWrap).forEach((card) => {
        card.addEventListener('click', () => {
          ui.selectedUploadClass = card.dataset.selectClass;
          ui.teacherClassFilter = card.dataset.selectClass;
          renderTeacher();
        });
      });

      $$('[data-pick-upload-class]', classCardsWrap).forEach((btn) => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          ui.selectedUploadClass = btn.dataset.pickUploadClass;
          ui.teacherClassFilter = btn.dataset.pickUploadClass;
          renderTeacher();
          $('#classUploadBox')?.scrollIntoView({ behavior: 'smooth', block: 'center' });
        });
      });

      $$('[data-open-class-report]', classCardsWrap).forEach((btn) => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          ui.reportClass = btn.dataset.openClassReport;
          ui.teacherSub = 'reports';
          renderTeacher();
          window.scrollTo({ top: 0, behavior: 'smooth' });
        });
      });
    }

    const upSel = $('#classUploadSelect');
    if (upSel) {
      upSel.innerHTML = classes.map((c) => `<option value="${esc(c)}" ${ui.selectedUploadClass === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('');
    }
    const selBadge = $('#selectedUploadClassBadge');
    if (selBadge) {
      selBadge.textContent = ui.selectedUploadClass;
      selBadge.className = `pill-soft ${gradePillClass(ui.selectedUploadClass)}`;
    }

    const filterSel = $('#teacherClassFilter');
    filterSel.innerHTML =
      '<option value="all">Tất cả các lớp</option>' +
      classes.map((c) => `<option value="${esc(c)}" ${ui.teacherClassFilter === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('');

    const asClassSel = $('#asClass');
    if (asClassSel) {
      const prevAs = asClassSel.value;
      asClassSel.innerHTML =
        '<option value="Tất cả">Tất cả các lớp</option>' +
        classes.map((c) => `<option value="${esc(c)}">Lớp ${esc(c)}</option>`).join('');
      if (prevAs) asClassSel.value = prevAs;
    }

    // Multi-class picker (giao bài cho 1 hoặc nhiều lớp)
    const mcPicker = $('#asMultiClassPicker');
    if (mcPicker) {
      if (!Array.isArray(ui.asSelectedClasses) || !ui.asSelectedClasses.length) {
        ui.asSelectedClasses = ['Tất cả'];
      }
      const allSelected = ui.asSelectedClasses.includes('Tất cả');
      mcPicker.innerHTML = `
        <button type="button" class="mcp-pill ${allSelected ? 'active' : ''}" data-mcp-cls="Tất cả">✓ Tất cả (${classes.length} lớp)</button>
        ${classes
          .map(
            (c) =>
              `<button type="button" class="mcp-pill ${!allSelected && ui.asSelectedClasses.includes(c) ? 'active' : ''}" data-mcp-cls="${esc(c)}">Lớp ${esc(c)}</button>`
          )
          .join('')}`;

      const badgeEl = $('#asSelectedClassCount');
      if (badgeEl) {
        badgeEl.textContent = allSelected
          ? `Tất cả (${classes.length} lớp)`
          : `Đã chọn ${ui.asSelectedClasses.length} lớp: ${ui.asSelectedClasses.join(', ')}`;
      }

      $$('[data-mcp-cls]', mcPicker).forEach((btn) => {
        btn.addEventListener('click', () => {
          const val = btn.dataset.mcpCls;
          if (val === 'Tất cả') {
            ui.asSelectedClasses = ['Tất cả'];
          } else {
            let curSel = (ui.asSelectedClasses || []).filter((x) => x !== 'Tất cả');
            if (curSel.includes(val)) {
              curSel = curSel.filter((x) => x !== val);
            } else {
              curSel.push(val);
            }
            ui.asSelectedClasses = curSel.length ? curSel : ['Tất cả'];
          }
          renderTeacher();
        });
      });
    }

    const asListFilter = $('#asListClassFilter');
    if (asListFilter) {
      const prevF = ui.asListFilter || 'ALL';
      asListFilter.innerHTML =
        '<option value="ALL">Tất cả lớp</option>' +
        classes.map((c) => `<option value="${esc(c)}" ${prevF === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('');
    }

    // Uploaded Theory & Exam lists
    const upThWrap = $('#uploadedTheoryList');
    if (upThWrap) {
      const customL = st.customLessons || [];
      upThWrap.innerHTML = !customL.length
        ? '<p class="muted small">Chưa có bài Lý thuyết nào tải lên. Chọn file Word <code>.docx</code> ở bên trái để tự động trình bày phân bậc khoa học.</p>'
        : customL
            .map(
              (l) => `
              <div class="pending-item">
                <div>
                  <span class="pill-soft ${gradePillClass(l.grade)}">Địa ${esc(l.grade)}</span>
                  <strong style="margin-left:6px;">${esc(l.title)}</strong>
                  <div class="muted small">${l.sections.length} phần kiến thức</div>
                </div>
                <div class="btn-row">
                  <button class="btn btn-outline btn-sm" data-view-custom-lesson="${esc(l.id)}" type="button">👁️ Xem</button>
                  <button class="btn btn-danger-outline btn-sm" data-del-custom-lesson="${esc(l.id)}" type="button">Xóa</button>
                </div>
              </div>`
            )
            .join('');

      $$('[data-view-custom-lesson]', upThWrap).forEach((b) => {
        b.addEventListener('click', () => {
          const found = (st.customLessons || []).find((x) => x.id === b.dataset.viewCustomLesson);
          if (found) {
            ui.theoryGrade = found.grade;
            ui.activeLessonId = found.id;
            navigate('ly-thuyet');
          }
        });
      });
      $$('[data-del-custom-lesson]', upThWrap).forEach((b) => {
        b.addEventListener('click', () => {
          Store.deleteCustomLesson(b.dataset.delCustomLesson);
          toast('Đã xóa bài Lý thuyết đã tải lên.');
          renderTeacher();
        });
      });
    }

    const upExWrap = $('#uploadedExamList');
    if (upExWrap) {
      const customE = st.customExams || [];
      upExWrap.innerHTML = !customE.length
        ? '<p class="muted small">Chưa có đề 18–4–6 nào tải lên. Tải file Word có gạch chân đáp án đúng hoặc nhấn "Nạp thử Đề mẫu" ở bên trái.</p>'
        : customE
            .map(
              (ex) => `
              <div class="pending-item">
                <div>
                  <span class="pill-soft ${gradePillClass(ex.grade)}">Địa ${esc(ex.grade)}</span>
                  <strong style="margin-left:6px;">${esc(ex.title)}</strong>
                  <div class="muted small">P1: ${ex.part1.length} TN · P2: ${ex.part2.length} Đ/S · P3: ${ex.part3.length} TLN (4 kí tự)</div>
                </div>
                <div class="btn-row">
                  <button class="btn btn-orange btn-sm" data-run-custom-exam="${esc(ex.id)}" type="button">▶ Thi thử</button>
                  <button class="btn btn-outline btn-sm" data-replace-custom-exam="${esc(ex.id)}" type="button" title="Xóa đề này và chọn file Word đề mới thay thế">🔄 Tải lại đề mới</button>
                  <button class="btn btn-danger-solid btn-sm" data-del-custom-exam="${esc(ex.id)}" data-del-custom-title="${esc(ex.title)}" type="button">🗑️ Xóa đề</button>
                </div>
              </div>`
            )
            .join('');

      $$('[data-run-custom-exam]', upExWrap).forEach((b) => {
        b.addEventListener('click', () => {
          const ex = (st.customExams || []).find((x) => x.id === b.dataset.runCustomExam);
          if (ex) {
            ui.activeCustomExam = ex;
            ui.isFullMock = true;
            navigate('de-thi');
            startCustomWordExam(ex, true);
            renderFullExamSelector();
          }
        });
      });
      $$('[data-replace-custom-exam]', upExWrap).forEach((b) => {
        b.addEventListener('click', () => {
          const ex = (Store.getState().customExams || []).find((x) => x.id === b.dataset.replaceCustomExam);
          if (!ex) return;
          if ($('#upExamTitle')) $('#upExamTitle').value = ex.title || '';
          if ($('#upExamGrade') && ex.grade) $('#upExamGrade').value = String(ex.grade);
          handleDeleteUploadedExam(ex.id, ex.title);
          const inp = $('#upExamDocxInput');
          if (inp) {
            inp.scrollIntoView({ behavior: 'smooth', block: 'center' });
            inp.focus();
          }
        });
      });
      $$('[data-del-custom-exam]', upExWrap).forEach((b) => {
        b.addEventListener('click', () => {
          handleDeleteUploadedExam(b.dataset.delCustomExam, b.dataset.delCustomTitle || '');
        });
      });
    }

    updateSingleAccountLivePreview();
    renderExcelPreview();
    renderTheoryUploadPreview();
    renderExamUploadPreview();

    // Sub 1: Students table with ID & Password
    const q = stripAccents(ui.teacherSearch);
    const filteredStudents = st.students.filter((s) => {
      if (ui.teacherClassFilter !== 'all' && s.className !== ui.teacherClassFilter) return false;
      if (q && !stripAccents(s.name + ' ' + s.className + ' ' + s.accountId).includes(q)) return false;
      return true;
    });

    $('#teacherStudentsTableWrap').innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>STT</th>
            <th>ID đăng nhập</th>
            <th>Mật khẩu</th>
            <th>Họ và tên</th>
            <th>Lớp</th>
            <th>Hôm nay</th>
            <th>Điểm TB</th>
            <th>Thao tác</th>
          </tr>
        </thead>
        <tbody>
          ${filteredStudents
            .map((s) => {
              const present = s.attendanceDates.includes(today);
              return `
                <tr>
                  <td>${esc(s.stt || '01')}</td>
                  <td><code>${esc(s.accountId)}</code></td>
                  <td><code>${esc(s.password)}</code></td>
                  <td><strong>${esc(s.name)}</strong></td>
                  <td><span class="pill-soft ${gradePillClass(s.className)}">${esc(s.className)}</span></td>
                  <td>${present ? '<span style="color:var(--success);font-weight:700;">✅ Có mặt</span>' : '<span style="color:var(--danger);">⬜ Chưa ĐD</span>'}</td>
                  <td><strong>${s.avgScore}</strong></td>
                  <td>
                    <button class="text-btn" data-impersonate="${esc(s.id)}" type="button">Đăng nhập HS</button>
                    <button class="text-btn" style="color:var(--danger);" data-del-student="${esc(s.id)}" type="button">Xóa</button>
                  </td>
                </tr>`;
            })
            .join('')}
        </tbody>
      </table>`;

    $$('[data-impersonate]', $('#teacherStudentsTableWrap')).forEach((b) => {
      b.addEventListener('click', () => {
        st.role = 'student';
        st.currentStudentId = b.dataset.impersonate;
        Store.save();
        renderHeader();
        navigate('hoc-sinh');
      });
    });

    $$('[data-del-student]', $('#teacherStudentsTableWrap')).forEach((b) => {
      b.addEventListener('click', () => {
        if (Store.deleteStudent(b.dataset.delStudent)) {
          toast('Đã xóa học sinh khỏi danh sách.');
          renderHeader();
          renderTeacher();
        }
      });
    });

    // Sub 2: Assignments list (Quản lí nhiệm vụ: đa lớp, hạn giờ, số lần làm, mức điểm đạt, xuất Excel & PDF)
    const asFilterCls = ui.asListFilter || 'ALL';
    const filteredAssigns = (st.assignments || []).filter((as) => {
      if (asFilterCls === 'ALL') return true;
      if (Array.isArray(as.targetClasses) && as.targetClasses.length) {
        return as.targetClasses.includes('Tất cả') || as.targetClasses.includes(asFilterCls);
      }
      return as.className === 'Tất cả' || as.className === asFilterCls;
    });

    // Nạp danh sách Ma trận & Bài học vào Form Giao bài
    const asMxSel = $('#asMatrixSelect');
    if (asMxSel) {
      const savedMx = st.customMatrices || [];
      const curMx = bmState.activeMatrix || getDefaultPresetMatrix();
      const prevVal = asMxSel.value;
      asMxSel.innerHTML = [
        `<option value="__current__">📐 ${esc(curMx.title)} (${calcMatrixTotals(curMx.rows).totalQ} câu)</option>`,
        ...savedMx.map((m) => `<option value="${esc(m.id)}">💾 ${esc(m.title)} (${calcMatrixTotals(m.rows).totalQ} câu)</option>`)
      ].join('');
      if (prevVal && Array.from(asMxSel.options).some((o) => o.value === prevVal)) asMxSel.value = prevVal;
    }

    const asLesSel = $('#asLessonSelect');
    if (asLesSel) {
      const allLes = typeof getAllTheoryLessons === 'function' ? getAllTheoryLessons() : [];
      const prevL = asLesSel.value;
      asLesSel.innerHTML =
        '<option value="">— Tự nhập tên bài học bên dưới —</option>' +
        allLes
          .map((l) => `<option value="${esc(l.id)}" data-grade="${esc(l.grade || '12')}" data-title="${esc(l.title)}">📖 Địa ${esc(l.grade || '12')} · ${esc(l.title)}</option>`)
          .join('');
      if (prevL && Array.from(asLesSel.options).some((o) => o.value === prevL)) asLesSel.value = prevL;
    }

    const isLessonAssign = (as) => as && (as.itemCategory === 'lesson' || as.type === 'ly-thuyet');
    const examAssignCnt = filteredAssigns.filter((a) => !isLessonAssign(a)).length;
    const lessonAssignCnt = filteredAssigns.filter((a) => isLessonAssign(a)).length;
    const curTypeFilter = ui.asTypeFilter || 'all';
    const sortedAssigns = filteredAssigns
      .filter((a) => curTypeFilter === 'all' || (curTypeFilter === 'lesson' ? isLessonAssign(a) : !isLessonAssign(a)))
      .slice()
      .sort((a, b) => {
        const ka = isLessonAssign(a) ? 1 : 0;
        const kb = isLessonAssign(b) ? 1 : 0;
        if (ka !== kb) return ka - kb;
        return String(b.id || '').localeCompare(String(a.id || ''));
      });

    const megaphoneSvg = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m3 11 18-5v12L3 13v-2Z"/><path d="M11.6 16.8a3 3 0 1 1-5.8-1.6"/></svg>';

    const asListWrap = $('#teacherAssignmentsList');
    if (!filteredAssigns.length) {
      asListWrap.innerHTML = '<p class="muted small">Chưa có bài học hay bài kiểm tra nào cho bộ lọc lớp này. Cô hãy tạo bài mới ở cột bên trái.</p>';
    } else {
      const filterBarHtml = `
        <div class="af-filter-bar">
          <button type="button" class="af-filter-pill ${curTypeFilter === 'all' ? 'active' : ''}" data-as-tfilter="all">Tất cả <b>${filteredAssigns.length}</b></button>
          <button type="button" class="af-filter-pill is-exam ${curTypeFilter === 'exam' ? 'active' : ''}" data-as-tfilter="exam">📝 Kiểm tra <b>${examAssignCnt}</b></button>
          <button type="button" class="af-filter-pill is-lesson ${curTypeFilter === 'lesson' ? 'active' : ''}" data-as-tfilter="lesson">📖 Bài học <b>${lessonAssignCnt}</b></button>
        </div>`;

      const rowsHtml = !sortedAssigns.length
        ? '<p class="muted small" style="padding:14px;text-align:center;">Không có mục nào trong nhóm này.</p>'
        : sortedAssigns
            .map((as, idx) => {
              const isLes = isLessonAssign(as);
              const targets = st.students.filter((s) => Store.assignmentAppliesToStudent(as, s));
              const done = targets.filter((s) => (as.completedBy || []).includes(s.id)).length;
              const pct = targets.length ? Math.round((done / targets.length) * 100) : 0;
              const win = getAssignmentWindowStatus(as);
              const maxAtt = Number(as.maxAttempts ?? 0);
              const durMin = Number(as.durationMinutes || 35);
              const attMap = as.attemptsByStudent || {};
              const attemptedCnt = targets.filter((s) => Number(attMap[s.id] || 0) > 0 || (as.completedBy || []).includes(s.id)).length;
              const clsLabel = Array.isArray(as.targetClasses) && as.targetClasses.length
                ? (as.targetClasses.includes('Tất cả') ? 'Tất cả lớp' : as.targetClasses.join(', '))
                : as.className;

              const allExamFiles = Store.getExamResultFiles();
              const matchedFile = allExamFiles.find((f) => f.examKey === 'assign-' + as.id) || null;
              const fileRecCnt = matchedFile ? matchedFile.count : attemptedCnt;
              const sw = as.scoreWeights || { p1: 4.5, p2: 4.0, p3: 1.5 };
              const gbMap = { tx1: 'TX 1', tx2: 'TX 2', tx3: 'TX 3', tx4: 'TX 4', tx5: 'TX 5', gk: 'GIỮA KÌ', ck: 'CUỐI KÌ' };
              const gbLabel = gbMap[as.gradebookCol] || 'TX 1';
              const scoreSplitLabel = `${String(sw.p1).replace('.', ',')}–${String(sw.p2).replace('.', ',')}–${String(sw.p3).replace('.', ',')}`;
              const retakeLabel = as.allowRetake === false || maxAtt === 1 ? 'Làm lại: 0 lần' : maxAtt > 0 ? `Làm lại: ${Math.max(1, maxAtt - 1)} lần` : 'Làm lại: Không GH';
              const gradeNum = esc(as.grade || '12');

              return `
                <div class="af-row">
                  <div class="af-num ${isLes ? 'is-lesson' : 'is-exam'}">${idx + 1}</div>
                  <div class="af-body">
                    <div class="af-meta">
                      <span class="af-type ${isLes ? 'is-lesson' : 'is-exam'}">${isLes ? '📖 Bài học' : '📝 Kiểm tra'}</span>
                      ${win.state === 'open' ? `<span class="af-megaphone" title="Đang phát cho lớp">${megaphoneSvg}</span>` : ''}
                      <span class="af-grade">Khối ${gradeNum} · Địa Lí</span>
                      <span class="af-cls-chip">🏫 ${esc(clsLabel)}</span>
                      <span class="af-mini-tag ${win.state === 'ended' ? 'is-red' : win.state === 'upcoming' ? 'is-amber' : 'is-green'}">${win.state === 'ended' ? 'Đã đóng' : win.state === 'upcoming' ? 'Chưa mở' : 'Đang mở'} · ${formatDateVN(as.deadline)}</span>
                    </div>
                    <div class="af-title">${esc(as.title)}</div>
                    ${
                      isLes
                        ? `<div class="af-sub">
                             <span>🕐 ${formatDateVN(as.startDate || as.createdAt)} → ${formatDateVN(as.deadline)}</span>
                             ${as.note ? `<span>· 📝 ${esc(as.note)}</span>` : ''}
                           </div>
                           <div class="af-progress-row">
                             <span>Đã học: <strong>${done}/${targets.length} HS (${pct}%)</strong></span>
                             <div class="progress-track"><div class="progress-fill ${pct >= 70 ? 'high' : pct >= 40 ? 'mid' : 'low'}" style="width:${pct}%"></div></div>
                           </div>
                           <div class="af-teacher-actions">
                             ${as.lessonId ? `<button type="button" class="btn btn-outline btn-sm" data-as-open-lesson="${esc(as.lessonId)}" data-as-lesson-grade="${gradeNum}">📖 Mở bài học</button>` : ''}
                             <button type="button" class="btn btn-outline btn-sm" style="color:#dc2626;border-color:#fecaca;" data-as-del="${esc(as.id)}">🗑️ Xóa</button>
                           </div>`
                        : `<div class="af-sub">
                             <span class="af-mini-tag">⏱️ ${durMin}p</span>
                             <span class="af-mini-tag is-green">⚖️ ${esc(scoreSplitLabel)}</span>
                             <span class="af-mini-tag is-blue">📒 ${esc(gbLabel)}</span>
                             <span class="af-mini-tag">${esc(retakeLabel)}</span>
                             <span class="af-mini-tag ${as.allowViewScore === false ? 'is-red' : 'is-green'}">${as.allowViewScore === false ? '🔒 Xem điểm: KHÔNG' : '👁️ Xem điểm: CÓ'}</span>
                             ${as.enableAntiCheat ? `<span class="af-mini-tag is-red">🛡️ Giám sát${Number(as.antiCheatMaxLock || 0) > 0 ? ` (${as.antiCheatMaxLock} lỗi)` : ''}</span>` : ''}
                           </div>
                           <div class="af-progress-row">
                             <span>Đã nộp: <strong>${Math.max(fileRecCnt, attemptedCnt)}/${targets.length} HS</strong> · Đạt: <strong>${pct}%</strong></span>
                             <div class="progress-track"><div class="progress-fill ${pct >= 70 ? 'high' : pct >= 40 ? 'mid' : 'low'}" style="width:${pct}%"></div></div>
                           </div>
                           <div class="af-teacher-actions">
                             ${
                               as.revealAnswers
                                 ? `<button type="button" class="btn btn-outline btn-sm" data-as-reveal="${esc(as.id)}" data-reveal-val="0">🔒 Ẩn đáp án</button>`
                                 : `<button type="button" class="btn btn-primary btn-sm" data-as-reveal="${esc(as.id)}" data-reveal-val="1">👁️ Hiện đáp án</button>`
                             }
                             ${
                               (() => {
                                 const clsPool = Array.from(new Set(targets.map((s) => s.className).filter(Boolean))).sort();
                                 if (clsPool.length > 1) {
                                   return `<select class="select-input" data-as-cls-pick="${esc(as.id)}" style="width:auto;min-width:110px;height:32px;padding:3px 7px;font-size:0.78rem;" title="Chọn lớp cần tải điểm">
                                     <option value="all">Tất cả lớp</option>
                                     ${clsPool.map((c) => `<option value="${esc(c)}">Lớp ${esc(c)}</option>`).join('')}
                                   </select>`;
                                 }
                                 return '';
                               })()
                             }
                             <button type="button" class="btn btn-outline btn-sm" data-as-excel="${esc(as.id)}">📥 Excel</button>
                             <button type="button" class="btn btn-orange btn-sm" data-as-pdf="${esc(as.id)}">📄 PDF</button>
                             <button type="button" class="btn btn-outline btn-sm" data-as-open-gb="assign-${esc(as.id)}">📒 Sổ điểm</button>
                             <button type="button" class="btn btn-outline btn-sm" style="color:#dc2626;border-color:#fecaca;" data-as-del="${esc(as.id)}">🗑️ Xóa</button>
                           </div>`
                    }
                  </div>
                </div>`;
            })
            .join('');

      asListWrap.innerHTML = `${filterBarHtml}<div class="af-list">${rowsHtml}</div>`;

      $$('[data-as-tfilter]', asListWrap).forEach((btn) => {
        btn.addEventListener('click', () => {
          ui.asTypeFilter = btn.dataset.asTfilter || 'all';
          renderTeacher();
        });
      });

      $$('[data-as-open-lesson]', asListWrap).forEach((btn) => {
        btn.addEventListener('click', () => {
          ui.theoryGrade = btn.dataset.asLessonGrade || '12';
          ui.activeLessonId = btn.dataset.asOpenLesson;
          navigate('ly-thuyet');
        });
      });

      $$('[data-as-reveal]', asListWrap).forEach((btn) => {
        btn.addEventListener('click', () => {
          const show = btn.dataset.revealVal === '1';
          const updated = Store.toggleAssignmentRevealAnswers(btn.dataset.asReveal, show);
          if (updated) {
            toast(
              show
                ? `👁️ Đã CÔNG BỐ ĐÁP ÁN bài "${updated.title}" cho cả lớp! Học sinh có thể xem đáp án & lời giải ngay bây giờ.`
                : `🔒 Đã tạm khóa lại đáp án bài "${updated.title}".`,
              show ? 'success' : 'info'
            );
            renderHeader();
            renderNotifications();
            renderTeacher();
          }
        });
      });

      $$('[data-as-excel]', asListWrap).forEach((btn) => {
        btn.addEventListener('click', () => {
          const found = (st.assignments || []).find((x) => x.id === btn.dataset.asExcel);
          const pickCls = asListWrap.querySelector(`[data-as-cls-pick="${btn.dataset.asExcel}"]`)?.value || 'all';
          if (found) exportSingleAssignmentExcel(found, pickCls);
        });
      });
      $$('[data-as-pdf]', asListWrap).forEach((btn) => {
        btn.addEventListener('click', () => {
          const found = (st.assignments || []).find((x) => x.id === btn.dataset.asPdf);
          const pickCls = asListWrap.querySelector(`[data-as-cls-pick="${btn.dataset.asPdf}"]`)?.value || 'all';
          if (found) openAssignmentPdfReport(found, pickCls);
        });
      });
      $$('[data-as-open-gb]', asListWrap).forEach((btn) => {
        btn.addEventListener('click', () => {
          ui.gbSelectedExamKey = btn.dataset.asOpenGb;
          ui.teacherSub = 'gradebook';
          renderTeacher();
          toast('📒 Đã mở File báo cáo điểm bài kiểm tra trong Sổ điểm! Cô chọn cột điểm và bấm Đồng bộ hoặc Tải file điểm.', 'success');
        });
      });
      $$('[data-as-del]', asListWrap).forEach((btn) => {
        btn.addEventListener('click', () => {
          if (Store.deleteAssignment(btn.dataset.asDel)) {
            toast('🗑️ Đã xóa nhiệm vụ khỏi danh sách.', 'warn');
            renderHeader();
            renderTeacher();
          }
        });
      });
    }

    // Sub 3: Missing table
    const mWrap = $('#teacherMissingTableWrap');
    if (!missingRows.length) {
      mWrap.innerHTML = '<p class="muted small">🎉 Tất cả học sinh đã hoàn thành bài tập được giao!</p>';
    } else {
      mWrap.innerHTML = `
        <div class="table-responsive">
          <table class="data-table">
            <thead>
              <tr><th>Học sinh</th><th>Lớp</th><th>Bài chưa làm</th><th>Hạn chót</th><th>Trạng thái</th><th>Nhắc nhở</th></tr>
            </thead>
            <tbody>
              ${missingRows
                .map(
                  (r, i) => `
                  <tr>
                    <td><strong>${esc(r.student.name)}</strong></td>
                    <td><span class="pill-soft ${gradePillClass(r.student.className)}">${esc(r.student.className)}</span></td>
                    <td>${esc(r.assignment.title)}</td>
                    <td>${formatDateVN(r.assignment.deadline)}</td>
                    <td>${r.overdue ? '<span class="pill-danger">Quá hạn</span>' : '<span class="pill-soft pill-level-vd">Sắp đến hạn</span>'}</td>
                    <td><button class="btn btn-outline btn-sm" data-preview-remind="${i}" type="button">📩 Nhắc nhở</button></td>
                  </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>`;

      $$('[data-preview-remind]', mWrap).forEach((b) => {
        b.addEventListener('click', () => openReminderModal(missingRows[Number(b.dataset.previewRemind)]));
      });
    }

    // Sub 3b: Exam Anti-Cheat Violations table, filters, policy & point deduction
    const vioClsSel = $('#vioClassFilter');
    if (vioClsSel) {
      const curCls = ui.vioClassFilter || 'all';
      vioClsSel.innerHTML =
        `<option value="all" ${curCls === 'all' ? 'selected' : ''}>Tất cả lớp (${violations.length})</option>` +
        classes.map((c) => `<option value="${esc(c)}" ${curCls === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('');
    }
    const vioStatusSel = $('#vioStatusFilter');
    if (vioStatusSel) vioStatusSel.value = ui.vioStatusFilter || 'all';
    const vioMaxSel = $('#vioMaxLockSelect');
    if (vioMaxSel) vioMaxSel.value = String(getMaxViolationsLimit());

    const filteredViolations = violations.filter((v) => {
      if (ui.vioClassFilter && ui.vioClassFilter !== 'all' && v.className !== ui.vioClassFilter) return false;
      if (ui.vioStatusFilter && ui.vioStatusFilter !== 'all' && v.status !== ui.vioStatusFilter) return false;
      return true;
    });

    const vWrap = $('#teacherViolationsTableWrap');
    if (vWrap) {
      if (!filteredViolations.length) {
        vWrap.innerHTML = violations.length
          ? '<p class="muted small">Không có biên bản vi phạm nào khớp bộ lọc lớp / trạng thái đang chọn.</p>'
          : '<p class="muted small">🛡️ Chưa có học sinh nào vi phạm quy chế trong các bài thi tính giờ.</p>';
      } else {
        vWrap.innerHTML = `
          <div class="table-responsive">
            <table class="data-table">
              <thead>
                <tr>
                  <th>Học sinh &amp; Thiết bị</th>
                  <th>Đề thi</th>
                  <th>Số lần &amp; Nhật ký phạm quy chi tiết</th>
                  <th>Điểm bài thi</th>
                  <th>Trạng thái</th>
                  <th>Xử lí trừ điểm</th>
                </tr>
              </thead>
              <tbody>
                ${filteredViolations
                  .map((v) => {
                    const statusBadge =
                      v.status === 'penalized'
                        ? `<span class="vio-status-pill penalized">Đã trừ -${v.deductedPoints}đ</span>`
                        : v.status === 'dismissed'
                        ? `<span class="vio-status-pill dismissed">Đã bỏ qua</span>`
                        : `<span class="vio-status-pill pending">🚨 Chờ xử lí</span>`;
                    const scoreCell =
                      v.examScore !== null && v.examScore !== undefined
                        ? v.status === 'penalized'
                          ? `<div><span style="text-decoration:line-through;color:var(--muted);">${v.examScore}đ</span> → <strong style="color:#dc2626;">${v.finalScore}đ</strong></div>`
                          : `<strong>${v.examScore}đ</strong>`
                        : '<span class="muted small">Đang làm bài...</span>';
                    const defaultDeduct = v.deductedPoints || (v.count >= 3 ? 2 : 1);
                    const allEvs = Array.isArray(v.events) ? v.events : [];
                    return `
                      <tr>
                        <td>
                          <strong>${esc(v.studentName)}</strong>
                          <div class="muted small"><span class="pill-soft ${gradePillClass(v.className)}" style="padding:1px 6px;font-size:0.7rem;">${esc(v.className)}</span> · <code>${esc(v.accountId)}</code></div>
                          ${v.deviceInfo ? `<div class="vio-os-tag">${esc(v.deviceInfo)}</div>` : ''}
                        </td>
                        <td style="white-space:normal;min-width:165px;">
                          <strong>${esc(v.examTitle)}</strong>
                          <div class="muted small">${formatDateVN(v.date)} · Gần nhất ${esc(v.lastTime)}</div>
                          ${v.autoLocked ? '<span class="pill-danger" style="font-size:0.7rem;padding:2px 7px;margin-top:4px;display:inline-block;">🔒 Tự động khóa &amp; nộp bài</span>' : ''}
                        </td>
                        <td style="white-space:normal;min-width:230px;">
                          <span class="pill-danger" style="font-weight:800;">🚨 ${v.count} lần vi phạm</span>
                          <div class="violation-log-chips vio-log-scroll" style="margin-top:5px;">
                            ${allEvs
                              .map((ev, idx) => `<span class="violation-log-chip">#${idx + 1} · ${esc(ev.time)} · ${esc(ev.reason)}</span>`)
                              .join('')}
                          </div>
                        </td>
                        <td>${scoreCell}</td>
                        <td>${statusBadge}</td>
                        <td>
                          <div class="vio-deduct-row">
                            <select class="vio-deduct-select" data-deduct-sel="${esc(v.id)}" aria-label="Chọn mức trừ điểm">
                              <option value="0.5" ${defaultDeduct === 0.5 ? 'selected' : ''}>-0.5đ</option>
                              <option value="1" ${defaultDeduct === 1 ? 'selected' : ''}>-1.0đ</option>
                              <option value="2" ${defaultDeduct === 2 ? 'selected' : ''}>-2.0đ</option>
                              <option value="5" ${defaultDeduct === 5 ? 'selected' : ''}>-5.0đ</option>
                              <option value="10" ${defaultDeduct === 10 ? 'selected' : ''}>0đ (Hủy bài)</option>
                            </select>
                            <button class="btn btn-danger-solid btn-sm" data-apply-deduct="${esc(v.id)}" type="button">⚡ Trừ điểm</button>
                            ${
                              v.status === 'pending'
                                ? `<button class="btn btn-outline btn-sm" data-dismiss-vio="${esc(v.id)}" type="button">Bỏ qua</button>`
                                : ''
                            }
                            <button class="btn btn-danger-outline btn-sm" data-del-vio="${esc(v.id)}" type="button">Xóa</button>
                          </div>
                        </td>
                      </tr>`;
                  })
                  .join('')}
              </tbody>
            </table>
          </div>`;

        $$('[data-apply-deduct]', vWrap).forEach((btn) => {
          btn.addEventListener('click', () => {
            const vid = btn.dataset.applyDeduct;
            const sel = vWrap.querySelector(`[data-deduct-sel="${vid}"]`);
            const amount = Number(sel?.value || 1);
            const updated = Store.applyViolationPenalty(vid, amount);
            if (updated) {
              toast(`⚡ Đã trừ -${amount}đ đối với ${updated.studentName} (${updated.className}) và cập nhật BXH!`, 'warn');
              renderHeader();
              renderNotifications();
              renderTeacher();
            }
          });
        });

        $$('[data-dismiss-vio]', vWrap).forEach((btn) => {
          btn.addEventListener('click', () => {
            Store.dismissViolation(btn.dataset.dismissVio);
            toast('Đã đánh dấu bỏ qua cảnh báo vi phạm này.');
            renderNotifications();
            renderTeacher();
          });
        });

        $$('[data-del-vio]', vWrap).forEach((btn) => {
          btn.addEventListener('click', () => {
            Store.deleteViolation(btn.dataset.delVio);
            toast('Đã xóa bản ghi vi phạm.');
            renderNotifications();
            renderTeacher();
          });
        });
      }
    }

    // Sub 4: Per-class detailed reports (Lý thuyết · Điểm danh · Làm bài kiểm tra)
    renderTeacherClassReports(classes);
    // Sub 5 & 6 & 7 & 8: Sổ điểm lớp, Kho Game học tập, Quản trị V2.0 & Ngân hàng / Ma trận đề
    renderTeacherGradebook(classes);
    renderTeacherGames();
    renderTeacherV2Admin(classes);
    renderBankMatrixStudio();

    // Sub 4: Reports charts
    $('#teacherClassProgressChart').innerHTML = classes
      .map((cl) => {
        const members = st.students.filter((s) => s.className === cl);
        const avgDone = members.length ? Math.round((members.reduce((a, b) => a + b.completedCount, 0) / (members.length * 18)) * 100) : 0;
        const pct = Math.min(100, avgDone);
        return `
          <div class="topic-stat-row">
            <div class="topic-stat-head"><strong>Lớp ${esc(cl)} (${members.length} HS)</strong><span>${pct}% hoàn thành</span></div>
            <div class="progress-track"><div class="progress-fill high" style="width:${pct}%"></div></div>
          </div>`;
      })
      .join('');

    const buckets = [
      { label: 'Giỏi (≥ 8.5)', count: st.students.filter((s) => s.avgScore >= 8.5).length, cls: 'high' },
      { label: 'Khá (7.0 – 8.4)', count: st.students.filter((s) => s.avgScore >= 7 && s.avgScore < 8.5).length, cls: 'mid' },
      { label: 'Cần kèm (< 7.0)', count: st.students.filter((s) => s.avgScore < 7).length, cls: 'low' }
    ];
    $('#teacherScoreDistChart').innerHTML = buckets
      .map((bk) => {
        const pct = Math.round((bk.count / Math.max(1, st.students.length)) * 100);
        return `
          <div class="topic-stat-row">
            <div class="topic-stat-head"><strong>${bk.label}</strong><span>${bk.count} HS (${pct}%)</span></div>
            <div class="progress-track"><div class="progress-fill ${bk.cls}" style="width:${pct}%"></div></div>
          </div>`;
      })
      .join('');
  }

  function openReminderModal(r) {
    const statusTxt = r.overdue ? 'ĐÃ QUÁ HẠN' : 'SẮP ĐẾN HẠN (trong 24h)';
    const msg = `[ĐỊA LÍ THPT - NHẮC NHỞ HỌC TẬP]\nChào em ${r.student.name} (Lớp ${r.student.className} - ID: ${r.student.accountId}),\nBài tập "${r.assignment.title}" hiện ${statusTxt} (Hạn chót: ${formatDateVN(r.assignment.deadline)}).\nEm vui lòng đăng nhập web học tập để hoàn thành ngay nhé!`;
    $('#reminderModalBody').innerHTML = `
      <p class="small muted">Kênh nhắc: <strong>${esc(r.assignment.channels.join(' · '))}</strong></p>
      <textarea class="notes-textarea" rows="5" id="reminderMsgArea">${esc(msg)}</textarea>
      <div class="btn-row" style="justify-content:flex-end;">
        <button class="btn btn-outline btn-sm" id="copyReminderBtn" type="button">📋 Copy Zalo/Email/SMS</button>
        <button class="btn btn-primary btn-sm" id="confirmSendWebBtn" type="button">🔔 Gửi thông báo Web</button>
      </div>
    `;
    $('#reminderModal').classList.remove('hidden');

    $('#copyReminderBtn').addEventListener('click', () => {
      navigator.clipboard?.writeText($('#reminderMsgArea').value);
      toast('Đã sao chép nội dung tin nhắn nhắc nhở!', 'success');
    });

    $('#confirmSendWebBtn').addEventListener('click', () => {
      const st = Store.getState();
      st.customNotifications.unshift({
        id: 'n-' + Date.now(),
        title: `Nhắc nhở gửi tới ${r.student.name}: ${r.assignment.title}`,
        meta: `Hạn: ${formatDateVN(r.assignment.deadline)} · Đã gửi thông báo Web`,
        level: r.overdue ? 'overdue' : 'urgent'
      });
      st.notificationsRead = false;
      Store.save();
      $('#reminderModal').classList.add('hidden');
      renderNotifications();
      toast(`Đã gửi nhắc nhở tới ${r.student.name}!`, 'success');
    });
  }

  // ==================== SỔ ĐIỂM LỚP & ĐỒNG BỘ FILE KẾT QUẢ ĐỀ KIỂM TRA ====================
  function calcGradebookAvg(row) {
    if (!row) return null;
    const cols = Store.GRADEBOOK_COLS || [];
    let sum = 0;
    let weightSum = 0;
    cols.forEach((c) => {
      const val = row[c.key];
      if (val !== '' && val !== null && val !== undefined && !Number.isNaN(Number(val))) {
        sum += Number(val) * c.weight;
        weightSum += c.weight;
      }
    });
    if (!weightSum) return null;
    return Number((sum / weightSum).toFixed(1));
  }

  function renderTeacherGradebook(classes) {
    const clsSel = $('#gbClassSelect');
    const fileSel = $('#gbExamFileSelect');
    const wrap = $('#gbTableWrap');
    if (!clsSel || !fileSel || !wrap) return;

    const st = Store.getState();
    const classList = classes && classes.length ? classes : Store.getUniqueClasses();
    if (!ui.gbClass || (ui.gbClass !== 'all' && !classList.includes(ui.gbClass))) {
      const firstWithStudents = classList.find((cl) => (st.students || []).some((s) => s.className === cl));
      ui.gbClass = firstWithStudents || classList[0] || 'all';
    }
    clsSel.innerHTML =
      classList
        .map((c) => {
          const cnt = (st.students || []).filter((s) => s.className === c).length;
          return `<option value="${esc(c)}" ${ui.gbClass === c ? 'selected' : ''}>Lớp ${esc(c)} (${cnt} HS)</option>`;
        })
        .join('') +
      `<option value="all" ${ui.gbClass === 'all' ? 'selected' : ''}>Tất cả các lớp (${(st.students || []).length} HS)</option>`;

    const examFiles = Store.getExamResultFiles();
    const cntNew = examFiles.filter((f) => f.status === 'new').length;
    const cntViewed = examFiles.filter((f) => f.status === 'viewed').length;
    const cntSynced = examFiles.filter((f) => f.status === 'synced').length;
    const cntEmpty = examFiles.filter((f) => f.status === 'empty').length;

    const filesBadge = $('#gbSavedFilesBadge');
    if (filesBadge) {
      filesBadge.textContent = cntNew > 0 ? `${examFiles.length} file · 🔴 ${cntNew} chưa xem` : `${examFiles.length} file kết quả đề`;
      filesBadge.className = 'pill-soft ' + (cntNew > 0 ? 'pill-danger' : 'grade-pill-10');
    }

    if (!ui.gbSelectedExamKey || !examFiles.some((f) => f.examKey === ui.gbSelectedExamKey)) {
      const firstWithSub = examFiles.find((f) => f.count > 0);
      ui.gbSelectedExamKey = (firstWithSub || examFiles[0] || { examKey: '' }).examKey;
    }

    if (!examFiles.length) {
      fileSel.innerHTML = '<option value="">Chưa có file đề kiểm tra nào</option>';
    } else {
      fileSel.innerHTML = examFiles
        .map((f) => {
          const stIcon = f.status === 'new' ? '🔴' : f.status === 'synced' ? '✅' : f.status === 'viewed' ? '👁️' : '⚪';
          return `<option value="${esc(f.examKey)}" ${f.examKey === ui.gbSelectedExamKey ? 'selected' : ''}>${stIcon} ${esc(f.examTitle)} (${f.count} HS)</option>`;
        })
        .join('');
    }

    const stripEl = $('#gbExamFilesStrip');
    if (stripEl) {
      if (!examFiles.length) {
        stripEl.innerHTML = '<div class="gb-fm-empty">📂 Chưa có file kết quả đề thi nào. Khi học sinh ấn <strong>Nộp bài</strong>, file điểm mới sẽ tự hiện gọn gàng tại đây.</div>';
      } else {
        const activeFilter = ui.gbFileFilter || 'all';
        const filteredFiles = examFiles.filter((f) => activeFilter === 'all' || f.status === activeFilter);
        const selColKey = $('#gbTargetColSelect')?.value || 'tx1';
        const selColObj = (Store.GRADEBOOK_COLS || []).find((c) => c.key === selColKey);
        const selColName = selColObj ? selColObj.label : selColKey.toUpperCase();

        stripEl.innerHTML = `
          <div class="gb-fm-wrap">
            <div class="gb-fm-head">
              <div class="gb-fm-tabs">
                <button type="button" class="gb-fm-tab ${activeFilter === 'all' ? 'active' : ''}" data-gbf-filter="all">Tất cả <b>${examFiles.length}</b></button>
                <button type="button" class="gb-fm-tab is-new ${activeFilter === 'new' ? 'active' : ''}" data-gbf-filter="new">🔴 Chưa xem <b>${cntNew}</b></button>
                <button type="button" class="gb-fm-tab is-viewed ${activeFilter === 'viewed' ? 'active' : ''}" data-gbf-filter="viewed">👁️ Đã xem <b>${cntViewed}</b></button>
                <button type="button" class="gb-fm-tab is-synced ${activeFilter === 'synced' ? 'active' : ''}" data-gbf-filter="synced">✅ Đã đồng bộ <b>${cntSynced}</b></button>
                <button type="button" class="gb-fm-tab is-empty ${activeFilter === 'empty' ? 'active' : ''}" data-gbf-filter="empty">⚪ 0 HS <b>${cntEmpty}</b></button>
              </div>
              <div class="gb-fm-bulk">
                ${cntSynced > 0 ? `<button type="button" class="gb-fm-bulk-btn is-clean" id="gbDeleteSyncedFilesBtn" title="Xóa các file đã đồng bộ vào Sổ điểm để tránh rối (điểm trong Sổ điểm vẫn giữ nguyên)">🧹 Xóa file đã đồng bộ (${cntSynced})</button>` : ''}
                ${cntEmpty > 0 ? `<button type="button" class="gb-fm-bulk-btn" id="gbDeleteEmptyFilesBtn" title="Dọn nhanh các file chưa có học sinh nào nộp (0 HS)">🧹 Dọn file 0 HS (${cntEmpty})</button>` : ''}
              </div>
            </div>
            <div class="gb-fm-list">
              ${
                !filteredFiles.length
                  ? '<div class="gb-fm-empty">Không có file nào thuộc nhóm trạng thái này.</div>'
                  : filteredFiles
                      .map((f) => {
                        const isSel = f.examKey === ui.gbSelectedExamKey;
                        const isExpanded = ui.gbPreviewExamKey === f.examKey;
                        const clsBadges = Object.entries(f.classCounts || {})
                          .map(([c, n]) => `<span class="gb-fm-cls-tag">${esc(c)}: ${n} HS</span>`)
                          .join('');
                        const curClsCount = ui.gbClass && ui.gbClass !== 'all' ? Number((f.classCounts || {})[ui.gbClass] || 0) : f.count;
                        const statusHtml =
                          f.status === 'new'
                            ? `<button type="button" class="gb-st-pill is-new" data-gbf-toggle-view="${esc(f.examKey)}" title="Bấm để đánh dấu Đã xem">🔴 Chưa xem</button>`
                            : f.status === 'viewed'
                              ? `<button type="button" class="gb-st-pill is-viewed" data-gbf-toggle-view="${esc(f.examKey)}" title="Đã xem lúc ${esc(f.viewedAt)} · Bấm để chuyển lại Chưa xem">👁️ Đã xem</button>`
                              : f.status === 'synced'
                                ? `<button type="button" class="gb-st-pill is-synced" data-gbf-toggle-view="${esc(f.examKey)}" title="Đã đồng bộ vào ${esc((f.syncedCols || []).join(', '))} lúc ${esc(f.syncedAt)} · Bấm để đánh dấu lại Chưa xem">✅ Đã đồng bộ (${esc((f.syncedCols || []).join(', '))})</button>`
                                : `<span class="gb-st-pill is-empty">⚪ Chưa có HS</span>`;

                        let previewHtml = '';
                        if (isExpanded) {
                          const recs = Object.values(f.records || {})
                            .filter((r) => !ui.gbClass || ui.gbClass === 'all' || r.className === ui.gbClass)
                            .sort((a, b) => Number(b.score || 0) - Number(a.score || 0));
                          previewHtml = `
                            <div class="gb-fm-preview">
                              <div class="gb-fm-preview-head">
                                <strong>📋 Danh sách điểm trong file "${esc(f.examTitle)}" (${ui.gbClass === 'all' ? 'Tất cả lớp' : 'Lớp ' + esc(ui.gbClass)} · ${recs.length} HS)</strong>
                                <button type="button" class="cat-mini" data-gbf-close-prev="1">✕ Đóng</button>
                              </div>
                              ${
                                !recs.length
                                  ? '<p class="muted small" style="margin:6px 0 0;">Chưa có học sinh nào của lớp đang chọn nộp bài trong file này.</p>'
                                  : `<div class="gb-fm-preview-table-wrap">
                                       <table class="gb-fm-mini-table">
                                         <thead><tr><th>STT</th><th>Họ và tên</th><th>Lớp</th><th>Điểm</th><th>Vi phạm</th><th>Nộp lúc</th></tr></thead>
                                         <tbody>
                                           ${recs
                                             .map(
                                               (r, idx) => `
                                               <tr>
                                                 <td>${idx + 1}</td>
                                                 <td><strong>${esc(r.name)}</strong></td>
                                                 <td>${esc(r.className || '—')}</td>
                                                 <td><strong style="color:${Number(r.score) >= 5 ? '#047857' : '#dc2626'};">${Number(r.score || 0).toFixed(2)}</strong></td>
                                                 <td>${Number(r.violationCount || 0) > 0 ? `<span style="color:#dc2626;font-weight:700;">🚨 ${r.violationCount}</span>` : '0'}</td>
                                                 <td>${esc([formatDateVN(r.date), r.time].filter(Boolean).join(' ') || '—')}</td>
                                               </tr>`
                                             )
                                             .join('')}
                                         </tbody>
                                       </table>
                                     </div>`
                              }
                            </div>`;
                        }

                        return `
                          <div class="gb-fm-item is-${f.status} ${isSel ? 'is-selected' : ''}">
                            <div class="gb-fm-row">
                              <div class="gb-fm-col-status">${statusHtml}</div>
                              <div class="gb-fm-col-info" data-gbf-select="${esc(f.examKey)}">
                                <div class="gb-fm-title">${esc(f.examTitle)}</div>
                                <div class="gb-fm-meta">
                                  ${clsBadges || '<span class="muted">Chưa có bài nộp</span>'}
                                  ${f.updatedAt ? `<span class="gb-fm-date">🕒 ${esc(f.updatedAt)}</span>` : ''}
                                </div>
                              </div>
                              <div class="gb-fm-col-cnt">
                                <span class="gb-fm-cnt-pill ${f.count > 0 ? 'has-data' : ''}">${f.count} HS</span>
                                ${ui.gbClass && ui.gbClass !== 'all' && f.count > 0 ? `<span class="gb-fm-cls-sub">Lớp ${esc(ui.gbClass)}: ${curClsCount}</span>` : ''}
                              </div>
                              <div class="gb-fm-col-actions">
                                <button type="button" class="gb-fm-act ${isExpanded ? 'active' : ''}" data-gbf-view="${esc(f.examKey)}" title="Xem danh sách điểm & đánh dấu Đã xem">👁️ ${isExpanded ? 'Ẩn' : 'Xem'}</button>
                                ${f.count > 0 ? `<button type="button" class="gb-fm-act is-sync" data-gbf-sync="${esc(f.examKey)}" title="Đồng bộ ngay vào cột ${esc(selColName)} của Sổ điểm">🔄 Vào ${esc(selColName)}</button>` : ''}
                                ${f.count > 0 ? `<button type="button" class="gb-fm-act" data-gbf-excel="${esc(f.examKey)}" title="Tải Excel bài này">📥</button>` : ''}
                                ${f.count > 0 ? `<button type="button" class="gb-fm-act" data-gbf-pdf="${esc(f.examKey)}" title="Xuất PDF bài này">📄</button>` : ''}
                                <button type="button" class="gb-fm-act is-del" data-gbf-del="${esc(f.examKey)}" data-gbf-title="${esc(f.examTitle)}" title="Xóa file này khỏi danh sách (giữ nguyên điểm đã lưu trong Sổ điểm)">🗑️</button>
                              </div>
                            </div>
                            ${previewHtml}
                          </div>`;
                      })
                      .join('')
              }
            </div>
          </div>`;

        $$('[data-gbf-filter]', stripEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            ui.gbFileFilter = btn.dataset.gbfFilter || 'all';
            renderTeacherGradebook(classList);
          });
        });

        $$('[data-gbf-select]', stripEl).forEach((el) => {
          el.addEventListener('click', () => {
            const k = el.dataset.gbfSelect;
            ui.gbSelectedExamKey = k;
            Store.markExamFileViewed(k);
            renderTeacherGradebook(classList);
          });
        });

        $$('[data-gbf-view]', stripEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            const k = btn.dataset.gbfView;
            ui.gbSelectedExamKey = k;
            Store.markExamFileViewed(k);
            ui.gbPreviewExamKey = ui.gbPreviewExamKey === k ? '' : k;
            renderTeacherGradebook(classList);
          });
        });

        $$('[data-gbf-close-prev]', stripEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            ui.gbPreviewExamKey = '';
            renderTeacherGradebook(classList);
          });
        });

        $$('[data-gbf-toggle-view]', stripEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            const k = btn.dataset.gbfToggleView;
            const nowViewed = Store.toggleExamFileViewed(k);
            renderTeacherGradebook(classList);
            toast(nowViewed ? '👁️ Đã đánh dấu file là Đã xem.' : '🔴 Đã chuyển file về trạng thái Chưa xem.', 'info');
          });
        });

        $$('[data-gbf-sync]', stripEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            const k = btn.dataset.gbfSync;
            ui.gbSelectedExamKey = k;
            const targetCol = $('#gbTargetColSelect')?.value || 'tx1';
            const cls = ui.gbClass || 'all';
            const res = Store.syncExamFileToGradebook(k, targetCol, cls);
            if (!res.syncedCount) {
              Store.markExamFileViewed(k);
              renderTeacherGradebook(classList);
              return toast(`Chưa có học sinh nào của ${cls === 'all' ? 'các lớp' : 'lớp ' + cls} nộp bài trong file "${res.examTitle}".`, 'warn');
            }
            ui.gbLastSyncedKeys = res.updatedKeys || [];
            ui.gbLastSyncedCol = targetCol;
            renderTeacherGradebook(classList);
            toast(`✅ Đã đồng bộ ${res.syncedCount} điểm từ "${res.examTitle}" vào cột ${res.colLabel}! Cô có thể bấm 🗑️ để xóa file cho gọn.`, 'success');
          });
        });

        $$('[data-gbf-excel]', stripEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            const k = btn.dataset.gbfExcel;
            ui.gbSelectedExamKey = k;
            Store.markExamFileViewed(k);
            exportSingleExamResultFile(k);
            renderTeacherGradebook(classList);
          });
        });

        $$('[data-gbf-pdf]', stripEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            const k = btn.dataset.gbfPdf;
            ui.gbSelectedExamKey = k;
            Store.markExamFileViewed(k);
            openSingleExamResultPdf(k);
            renderTeacherGradebook(classList);
          });
        });

        $$('[data-gbf-del]', stripEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            const k = btn.dataset.gbfDel;
            const title = btn.dataset.gbfTitle || k;
            if (!confirm(`Xóa file điểm "${title}" khỏi danh sách?\n\n(Lưu ý: Các điểm đã đồng bộ vào Sổ điểm vẫn được GIỮ NGUYÊN 100%, không bị mất!)`)) return;
            Store.deleteExamResultFile(k);
            if (ui.gbSelectedExamKey === k) ui.gbSelectedExamKey = '';
            if (ui.gbPreviewExamKey === k) ui.gbPreviewExamKey = '';
            renderTeacherGradebook(classList);
            toast(`🗑️ Đã xóa file điểm "${title}" (điểm trong Sổ điểm vẫn được giữ nguyên)!`, 'success');
          });
        });

        $('#gbDeleteSyncedFilesBtn', stripEl)?.addEventListener('click', () => {
          if (!confirm(`Xóa gọn toàn bộ ${cntSynced} file đã đồng bộ vào Sổ điểm?\n\n(Tất cả điểm số đã ghi trong Sổ điểm vẫn giữ nguyên 100%!)`)) return;
          const n = Store.deleteExamResultFilesBulk('synced');
          ui.gbPreviewExamKey = '';
          renderTeacherGradebook(classList);
          toast(`🧹 Đã dọn sạch ${n} file đã đồng bộ (Sổ điểm giữ nguyên 100%)!`, 'success');
        });

        $('#gbDeleteEmptyFilesBtn', stripEl)?.addEventListener('click', () => {
          if (!confirm(`Dọn sạch toàn bộ ${cntEmpty} file chưa có học sinh nộp (0 HS)?`)) return;
          const n = Store.deleteExamResultFilesBulk('empty');
          ui.gbPreviewExamKey = '';
          renderTeacherGradebook(classList);
          toast(`🧹 Đã dọn gọn ${n} file 0 HS!`, 'success');
        });
      }
    }

    const q = stripAccents(ui.gbSearch || '');
    const classStudents = (st.students || []).filter((s) => ui.gbClass === 'all' || s.className === ui.gbClass);
    const visible = classStudents.filter((s) => !q || stripAccents(`${s.name} ${s.accountId} ${s.className}`).includes(q));
    const cols = Store.GRADEBOOK_COLS;

    const scoredStudents = classStudents.filter((s) => {
      const r = Store.getGradebookRow(s);
      return cols.some((c) => r[c.key] !== '' && r[c.key] !== null && r[c.key] !== undefined);
    }).length;

    const titleEl = $('#gbTableTitle');
    if (titleEl) titleEl.textContent = ui.gbClass === 'all' ? '📒 Sổ điểm tất cả các lớp' : `📒 Sổ điểm lớp ${ui.gbClass}`;
    const sumEl = $('#gbTableSummary');
    if (sumEl) {
      sumEl.textContent = `Tổng ${classStudents.length} học sinh · Đã có điểm: ${scoredStudents}/${classStudents.length} HS · Nhấp ô điểm để chỉnh tay hoặc ấn Đồng bộ từ file đề.`;
    }

    if (!visible.length) {
      wrap.innerHTML = '<p class="muted small" style="padding:14px 4px;">Không có học sinh nào trong lớp này.</p>';
      return;
    }

    const syncedSet = new Set(ui.gbLastSyncedKeys || []);
    const syncedCol = ui.gbLastSyncedCol || '';

    wrap.innerHTML = `
      <table class="gb-table">
        <thead>
          <tr class="gb-head-top">
            <th rowspan="2" class="gb-col-stt">STT</th>
            <th rowspan="2" class="gb-col-name">HỌ VÀ TÊN</th>
            <th colspan="${cols.length}" class="gb-col-group">ĐIỂM SỐ</th>
            <th rowspan="2" class="gb-col-avg">ĐTB</th>
          </tr>
          <tr class="gb-head-sub">
            ${cols.map((c) => `<th class="gb-col-score ${c.key === 'gk' || c.key === 'ck' ? 'is-major' : ''}">${esc(c.label)}</th>`).join('')}
          </tr>
        </thead>
        <tbody>
          ${visible
            .map((s, idx) => {
              const stuKey = String(s.accountId || s.id);
              const row = Store.getGradebookRow(s);
              const avg = calcGradebookAvg(row);
              const avgCls = avg === null ? '' : avg >= 5 ? 'is-pass' : 'is-low';
              return `
                <tr>
                  <td class="gb-td-stt">${esc(s.stt || String(idx + 1).padStart(2, '0'))}</td>
                  <td class="gb-td-name">
                    <strong>${esc(s.name)}</strong>
                    <small>${esc(s.className)} · ID: ${esc(s.accountId)}</small>
                  </td>
                  ${cols
                    .map((c) => {
                      const val = row[c.key];
                      const hasVal = val !== '' && val !== null && val !== undefined;
                      const isJustSynced = syncedCol === c.key && syncedSet.has(stuKey);
                      const scoreTone = hasVal ? (Number(val) >= 5 ? 'is-pass' : 'is-low') : '';
                      return `
                        <td class="gb-td-score ${c.key === 'gk' || c.key === 'ck' ? 'is-major' : ''} ${isJustSynced ? 'is-just-synced' : ''}">
                          <input
                            type="text"
                            inputmode="decimal"
                            class="gb-score-input ${scoreTone}"
                            data-gb-stu="${esc(stuKey)}"
                            data-gb-col="${esc(c.key)}"
                            value="${hasVal ? esc(String(val)) : ''}"
                            placeholder="—"
                            aria-label="${esc(c.label)} của ${esc(s.name)}"
                          />
                        </td>`;
                    })
                    .join('')}
                  <td class="gb-td-avg ${avgCls}" data-gb-avg="${esc(stuKey)}">${avg !== null ? avg.toFixed(1) : '—'}</td>
                </tr>`;
            })
            .join('')}
        </tbody>
      </table>`;

    $$('.gb-score-input', wrap).forEach((inp) => {
      inp.addEventListener('change', () => {
        const stuKey = inp.dataset.gbStu;
        const colKey = inp.dataset.gbCol;
        const ok = Store.setGradebookCell(stuKey, colKey, inp.value);
        if (!ok) {
          toast('Vui lòng nhập điểm hợp lệ từ 0 đến 10.', 'warn');
          const stu = (Store.getState().students || []).find((x) => String(x.accountId || x.id) === stuKey);
          inp.value = stu ? String(Store.getGradebookRow(stu)[colKey] ?? '') : '';
          return;
        }
        const stu = (Store.getState().students || []).find((x) => String(x.accountId || x.id) === stuKey);
        const row = Store.getGradebookRow(stu);
        const val = row[colKey];
        inp.value = val !== '' && val !== null && val !== undefined ? String(val) : '';
        inp.classList.toggle('is-pass', inp.value !== '' && Number(val) >= 5);
        inp.classList.toggle('is-low', inp.value !== '' && Number(val) < 5);
        const avg = calcGradebookAvg(row);
        const avgEl = wrap.querySelector(`[data-gb-avg="${stuKey}"]`);
        if (avgEl) {
          avgEl.textContent = avg !== null ? avg.toFixed(1) : '—';
          avgEl.className = 'gb-td-avg ' + (avg === null ? '' : avg >= 5 ? 'is-pass' : 'is-low');
        }
      });
    });
  }

  function gradebookRankLabel(avg) {
    if (avg === null || avg === undefined || Number.isNaN(Number(avg))) return '';
    const v = Number(avg);
    if (v >= 8.0) return 'Tốt';
    if (v >= 6.5) return 'Khá';
    if (v >= 5.0) return 'Đạt';
    return 'Chưa đạt';
  }

  function computeGradebookClassStats(students) {
    let scored = 0;
    let tot = 0;
    let kha = 0;
    let dat = 0;
    let chuadat = 0;
    let sumAvg = 0;
    (students || []).forEach((s) => {
      const avg = calcGradebookAvg(Store.getGradebookRow(s));
      if (avg !== null) {
        scored++;
        sumAvg += avg;
        if (avg >= 8.0) tot++;
        else if (avg >= 6.5) kha++;
        else if (avg >= 5.0) dat++;
        else chuadat++;
      }
    });
    const passCount = tot + kha + dat;
    const passPct = scored ? ((passCount / scored) * 100).toFixed(1) : '0.0';
    const classAvg = scored ? (sumAvg / scored).toFixed(2) : '—';
    return { total: (students || []).length, scored, tot, kha, dat, chuadat, passCount, passPct, classAvg };
  }

  function exportGradebookExcel() {
    const st = Store.getState();
    const cls = ui.gbClass || 'all';
    const students = (st.students || []).filter((s) => cls === 'all' || s.className === cls);
    if (!students.length) return toast('Lớp hiện tại chưa có học sinh để tải sổ điểm.', 'warn');

    const cols = Store.GRADEBOOK_COLS;
    const txCols = cols.filter((c) => c.key.startsWith('tx'));
    const today = Store.getToday();
    const [yyyy, mm, dd] = today.split('-');
    const stats = computeGradebookClassStats(students);
    const isAll = cls === 'all';
    const totalTableCols = (isAll ? 3 : 2) + cols.length + 2; // STT, Họ tên, [Lớp], 7 cột điểm, ĐTB, Ghi chú
    const leftSpan = Math.floor(totalTableCols / 2);
    const rightSpan = totalTableCols - leftSpan;
    const title = isAll ? 'SỔ GHI ĐIỂM MÔN ĐỊA LÍ THPT — TẤT CẢ CÁC LỚP' : `SỔ GHI ĐIỂM MÔN ĐỊA LÍ — LỚP ${cls}`;
    const filename = `So_Diem_DiaLi_${isAll ? 'Tat_ca_lop' : 'Lop_' + cls}_${today}.xls`;

    const html = `
      <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
      <head>
        <meta charset="UTF-8"/>
        <!--[if gte mso 9]><xml>
          <x:ExcelWorkbook><x:ExcelWorksheets><x:ExcelWorksheet>
            <x:Name>${isAll ? 'So_Diem_Tong_Hop' : 'Lop_' + esc(cls)}</x:Name>
            <x:WorksheetOptions>
              <x:FitToPage/>
              <x:Print><x:FitWidth>1</x:FitWidth><x:FitHeight>0</x:FitHeight><x:ValidPrinterInfo/></x:Print>
            </x:WorksheetOptions>
          </x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook>
        </xml><![endif]-->
        <style>
          body { font-family: "Times New Roman", Times, serif; font-size: 12pt; color: #000000; }
          table.gb-xls { border-collapse: collapse; width: 100%; font-family: "Times New Roman", Times, serif; font-size: 11.5pt; background: #ffffff; }
          table.gb-xls th, table.gb-xls td { border: 1px solid #000000; padding: 5px 6px; vertical-align: middle; background: #ffffff; color: #000000; }
          .no-b td { border: none !important; padding: 2px 4px !important; }
        </style>
      </head>
      <body>
        <table class="no-b" style="width:100%;font-family:'Times New Roman',serif;">
          <tr>
            <td colspan="${totalTableCols}" style="text-align:center;font-size:15pt;font-weight:bold;color:#0f172a;">
              ${esc(title)}
            </td>
          </tr>
          <tr>
            <td colspan="${totalTableCols}" style="text-align:center;font-size:11pt;font-style:italic;">
              Năm học: 2026 – 2027 · Giáo viên giảng dạy: Nguyễn Thị Ngọc Trâm · Sĩ số: ${stats.total} HS (Đã có điểm: ${stats.scored} HS)
            </td>
          </tr>
          <tr><td colspan="${totalTableCols}" style="height:8px;"></td></tr>
        </table>

        <table class="gb-xls">
          <thead>
            <tr style="background:#ffffff;color:#000000;font-weight:bold;text-align:center;">
              <th rowspan="2" style="width:40px;">STT</th>
              <th rowspan="2" style="width:230px;text-align:left;padding-left:10px;">HỌ VÀ TÊN</th>
              ${isAll ? '<th rowspan="2" style="width:62px;">Lớp</th>' : ''}
              <th colspan="${txCols.length}">ĐIỂM ĐÁNH GIÁ THƯỜNG XUYÊN (HS 1)</th>
              <th rowspan="2" style="width:58px;">GIỮA KÌ<br/>(HS 2)</th>
              <th rowspan="2" style="width:58px;">CUỐI KÌ<br/>(HS 3)</th>
              <th rowspan="2" style="width:58px;background:#ffffff;">ĐTB<br/>MÔN</th>
              <th rowspan="2" style="width:105px;">GHI CHÚ</th>
            </tr>
            <tr style="background:#ffffff;color:#000000;font-weight:bold;text-align:center;">
              ${txCols.map((c) => `<th style="width:48px;">${esc(c.label)}</th>`).join('')}
            </tr>
          </thead>
          <tbody>
            ${students
              .map((s, idx) => {
                const row = Store.getGradebookRow(s);
                const avg = calcGradebookAvg(row);
                return `
                  <tr style="background:#ffffff;">
                    <td style="text-align:center;mso-number-format:'\\@';">${esc(s.stt || String(idx + 1).padStart(2, '0'))}</td>
                    <td style="padding:4px 10px;text-align:left;white-space:nowrap;">${esc(s.name)}</td>
                    ${isAll ? `<td style="text-align:center;">${esc(s.className)}</td>` : ''}
                    ${cols
                      .map((c) => {
                        const v = row[c.key];
                        const hasV = v !== '' && v !== null && v !== undefined;
                        return `<td style="text-align:center;color:#000000;">${hasV ? esc(String(v)) : ''}</td>`;
                      })
                      .join('')}
                    <td style="text-align:center;font-weight:bold;color:#000000;background:#ffffff;">${avg !== null ? avg.toFixed(1) : ''}</td>
                    <td></td>
                  </tr>`;
              })
              .join('')}
          </tbody>
        </table>

        <br/>
        <table class="gb-xls" style="font-size:11pt;">
          <tr style="background:#ffffff;font-weight:bold;text-align:center;">
            <td>Sĩ số</td>
            <td>Đã có điểm</td>
            <td>Tốt (≥ 8,0)</td>
            <td>Khá (6,5 – 7,9)</td>
            <td>Đạt (5,0 – 6,4)</td>
            <td>Chưa đạt (&lt; 5,0)</td>
            <td>Tỉ lệ đạt (≥ 5,0)</td>
            <td>ĐTB cả lớp</td>
          </tr>
          <tr style="text-align:center;">
            <td><strong>${stats.total}</strong></td>
            <td><strong>${stats.scored}</strong></td>
            <td>${stats.tot}</td>
            <td>${stats.kha}</td>
            <td>${stats.dat}</td>
            <td style="color:${stats.chuadat > 0 ? '#dc2626' : '#000'};">${stats.chuadat}</td>
            <td><strong>${stats.passPct}%</strong></td>
            <td><strong>${stats.classAvg}</strong></td>
          </tr>
        </table>

        <br/>
        <table class="no-b" style="width:100%;font-family:'Times New Roman',serif;font-size:11.5pt;">
          <tr>
            <td colspan="${leftSpan}"></td>
            <td colspan="${rightSpan}" style="text-align:center;font-style:italic;white-space:nowrap;">
              TP. Hồ Chí Minh, ngày ${esc(dd || '__')} tháng ${esc(mm || '__')} năm ${esc(yyyy || '2026')}
            </td>
          </tr>
          <tr>
            <td colspan="${leftSpan}" style="text-align:center;vertical-align:top;white-space:nowrap;">
              <strong>XÁC NHẬN CỦA TỔ TRƯỞNG CHUYÊN MÔN</strong><br/>
              <em>(Ký và ghi rõ họ tên)</em>
              <br/><br/><br/><br/>
              ........................................................
            </td>
            <td colspan="${rightSpan}" style="text-align:center;vertical-align:top;white-space:nowrap;">
              <strong>GIÁO VIÊN BỘ MÔN</strong><br/>
              <em>(Ký và ghi rõ họ tên)</em>
              <br/><br/><br/><br/>
              <strong>Nguyễn Thị Ngọc Trâm</strong>
            </td>
          </tr>
        </table>
      </body></html>`;

    const blob = new Blob(['\uFEFF' + html], { type: 'application/vnd.ms-excel;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
    toast(`📥 Đã tải Sổ điểm Excel chuẩn in ấn: ${filename}`, 'success');
  }

  function openGradebookPdfReport() {
    const st = Store.getState();
    const cls = ui.gbClass || 'all';
    const students = (st.students || []).filter((s) => cls === 'all' || s.className === cls);
    if (!students.length) return toast('Lớp hiện tại chưa có học sinh để xuất Sổ điểm PDF.', 'warn');

    const modal = $('#pdfReportModal');
    const sheet = $('#pdfReportSheet');
    if (!modal || !sheet) return;

    const cols = Store.GRADEBOOK_COLS;
    const txCols = cols.filter((c) => c.key.startsWith('tx'));
    const today = Store.getToday();
    const [yyyy, mm, dd] = today.split('-');
    const stats = computeGradebookClassStats(students);
    const isAll = cls === 'all';
    const title = isAll ? 'SỔ GHI ĐIỂM MÔN ĐỊA LÍ THPT — TẤT CẢ CÁC LỚP' : `SỔ GHI ĐIỂM MÔN ĐỊA LÍ — LỚP ${cls}`;

    sheet.innerHTML = `
      <div class="gb-pdf-official">
        <div class="gb-pdf-title-block" style="margin-top:0;">
          <h2>${esc(title)}</h2>
          <p>Năm học: <strong>2026 – 2027</strong> · Giáo viên giảng dạy: <strong>Nguyễn Thị Ngọc Trâm</strong> · Sĩ số: <strong>${stats.total} học sinh</strong></p>
        </div>

        <div class="gb-pdf-kpi-strip">
          <div><span>Sĩ số lớp</span><strong>${stats.total} HS</strong></div>
          <div><span>Đã có điểm</span><strong>${stats.scored} HS</strong></div>
          <div><span>Tốt (≥ 8,0)</span><strong style="color:#047857;">${stats.tot}</strong></div>
          <div><span>Khá (6,5–7,9)</span><strong style="color:#1d4ed8;">${stats.kha}</strong></div>
          <div><span>Đạt (5,0–6,4)</span><strong>${stats.dat}</strong></div>
          <div><span>Chưa đạt (&lt; 5,0)</span><strong style="color:#dc2626;">${stats.chuadat}</strong></div>
          <div><span>Tỉ lệ đạt</span><strong style="color:#047857;">${stats.passPct}%</strong></div>
          <div><span>ĐTB lớp</span><strong>${stats.classAvg}</strong></div>
        </div>

        <table class="gb-pdf-table">
          <thead>
            <tr>
              <th rowspan="2" style="width:36px;">STT</th>
              <th rowspan="2" class="text-left" style="min-width:195px;padding-left:10px;">HỌ VÀ TÊN</th>
              ${isAll ? '<th rowspan="2" style="width:52px;">Lớp</th>' : ''}
              <th colspan="${txCols.length}">ĐIỂM THƯỜNG XUYÊN (HS 1)</th>
              <th rowspan="2" style="width:46px;">GK<br/><small>(HS2)</small></th>
              <th rowspan="2" style="width:46px;">CK<br/><small>(HS3)</small></th>
              <th rowspan="2" style="width:48px;">ĐTB</th>
              <th rowspan="2" style="width:88px;">Ghi chú</th>
            </tr>
            <tr>
              ${txCols.map((c) => `<th style="width:42px;">${esc(c.label)}</th>`).join('')}
            </tr>
          </thead>
          <tbody>
            ${students
              .map((s, idx) => {
                const row = Store.getGradebookRow(s);
                const avg = calcGradebookAvg(row);
                const avgCls = avg === null ? '' : avg >= 8 ? 'is-good' : avg < 5 ? 'is-low' : '';
                return `
                  <tr>
                    <td>${esc(s.stt || String(idx + 1).padStart(2, '0'))}</td>
                    <td class="text-left" style="padding-left:10px;white-space:nowrap;"><strong>${esc(s.name)}</strong></td>
                    ${isAll ? `<td>${esc(s.className)}</td>` : ''}
                    ${cols
                      .map((c) => {
                        const v = row[c.key];
                        const hasV = v !== '' && v !== null && v !== undefined;
                        return `<td class="${hasV && Number(v) < 5 ? 'is-low' : ''}">${hasV ? esc(String(v)) : ''}</td>`;
                      })
                      .join('')}
                    <td class="gb-pdf-avg ${avgCls}">${avg !== null ? avg.toFixed(1) : ''}</td>
                    <td></td>
                  </tr>`;
              })
              .join('')}
          </tbody>
        </table>

        <div class="gb-pdf-sign-grid">
          <div class="gb-pdf-sign-col">
            <div class="gb-pdf-date-line" aria-hidden="true">&nbsp;</div>
            <strong>XÁC NHẬN CỦA TỔ TRƯỞNG CHUYÊN MÔN</strong>
            <div class="gb-pdf-sign-sub">(Ký và ghi rõ họ tên)</div>
            <div class="gb-pdf-sign-space"></div>
            <div class="gb-pdf-sign-name">................................................</div>
          </div>
          <div class="gb-pdf-sign-col">
            <div class="gb-pdf-date-line">TP. Hồ Chí Minh, ngày ${esc(dd || '__')} tháng ${esc(mm || '__')} năm ${esc(yyyy || '2026')}</div>
            <strong>GIÁO VIÊN BỘ MÔN</strong>
            <div class="gb-pdf-sign-sub">(Ký và ghi rõ họ tên)</div>
            <div class="gb-pdf-sign-space"></div>
            <div class="gb-pdf-sign-name"><strong>Nguyễn Thị Ngọc Trâm</strong></div>
          </div>
        </div>
      </div>`;

    modal.classList.remove('hidden');
  }

  function exportSingleExamResultFile(explicitExamKey) {
    const examKey = (typeof explicitExamKey === 'string' && explicitExamKey) || $('#gbExamFileSelect')?.value || ui.gbSelectedExamKey;
    const files = Store.getExamResultFiles();
    const file = files.find((f) => f.examKey === examKey);
    if (!file) return toast('Chưa có file kết quả đề thi để tải.', 'warn');
    const st = Store.getState();
    const cls = ui.gbClass || 'all';
    const students = (st.students || []).filter((s) => cls === 'all' || s.className === cls);
    const clsLabel = cls === 'all' ? 'Tất cả lớp' : `Lớp ${cls}`;
    const clsSlug = cls === 'all' ? 'Tat_ca_lop' : `Lop_${cls}`;
    const headers = ['STT', 'ID', 'Họ và tên', 'Lớp', 'Điểm số', 'Vi phạm', 'Ngày nộp', 'Giờ nộp'];
    const rows = students.map((s, idx) => {
      const rec = file.records[String(s.accountId)] || file.records[s.id];
      return [
        s.stt || String(idx + 1).padStart(2, '0'),
        s.accountId,
        s.name,
        s.className,
        rec ? Number(rec.score).toFixed(2) : 'Chưa nộp',
        rec ? Number(rec.violationCount || 0) : 0,
        rec ? formatDateVN(rec.date) : '—',
        rec ? rec.time : '—'
      ];
    });
    const baseName = String(file.fileName || 'KQ_De_kiem_tra.xls').replace(/\.xls$/i, '');
    exportExcelFile(`${baseName}_${clsSlug}.xls`, `BẢNG ĐIỂM: ${file.examTitle} — ${clsLabel}`, headers, rows);
    toast(`📥 Đã tải Excel "${file.examTitle}" (${clsLabel})!`, 'success');
  }

  function openSingleExamResultPdf(explicitExamKey) {
    const examKey = (typeof explicitExamKey === 'string' && explicitExamKey) || $('#gbExamFileSelect')?.value || ui.gbSelectedExamKey;
    const files = Store.getExamResultFiles();
    const file = files.find((f) => f.examKey === examKey);
    if (!file) return toast('Chưa có file kết quả đề thi để xuất PDF.', 'warn');
    const modal = $('#pdfReportModal');
    const sheet = $('#pdfReportSheet');
    if (!modal || !sheet) return;
    const st = Store.getState();
    const cls = ui.gbClass || 'all';
    const students = (st.students || []).filter((s) => cls === 'all' || s.className === cls);
    const clsLabel = cls === 'all' ? 'Tất cả các lớp' : `Lớp ${cls}`;
    const todayVN = formatDateVN(Store.getToday());
    const submitted = students
      .map((s) => file.records[String(s.accountId)] || file.records[s.id])
      .filter(Boolean);
    const avg = submitted.length
      ? (submitted.reduce((acc, r) => acc + Number(r.score || 0), 0) / submitted.length).toFixed(2)
      : '—';
    const passCnt = submitted.filter((r) => Number(r.score || 0) >= 5).length;

    sheet.innerHTML = `
      <div class="pdf-doc-head">
        <div>
          <strong>TT GDNN – GDTX TRUNG MỸ TÂY</strong>
          <div>BỘ MÔN ĐỊA LÍ THPT · GEO MASTER 2027</div>
        </div>
        <div style="text-align:right;">
          <strong>BẢNG ĐIỂM BÀI KIỂM TRA</strong>
          <div>Ngày xuất: ${todayVN}</div>
        </div>
      </div>
      <h2 class="pdf-doc-title">${esc(file.examTitle)} — ${esc(clsLabel)}</h2>
      <div class="pdf-meta-grid">
        <div><span>Lớp:</span> <strong>${esc(clsLabel)}</strong></div>
        <div><span>Sĩ số / Đã nộp:</span> <strong>${submitted.length}/${students.length} HS</strong></div>
        <div><span>Điểm trung bình:</span> <strong>${avg} / 10</strong></div>
        <div><span>Đạt ≥ 5,0 điểm:</span> <strong>${passCnt}/${submitted.length || 0} HS</strong></div>
      </div>
      <table class="pdf-table">
        <thead>
          <tr><th>STT</th><th>ID</th><th>Họ và tên</th><th>Lớp</th><th>Điểm số</th><th>Vi phạm</th><th>Thời điểm nộp</th></tr>
        </thead>
        <tbody>
          ${students
            .map((s, idx) => {
              const rec = file.records[String(s.accountId)] || file.records[s.id];
              return `<tr>
                <td>${esc(s.stt || String(idx + 1).padStart(2, '0'))}</td>
                <td>${esc(s.accountId)}</td>
                <td>${esc(s.name)}</td>
                <td>${esc(s.className)}</td>
                <td><strong>${rec ? Number(rec.score).toFixed(2) : 'Chưa nộp'}</strong></td>
                <td>${rec ? Number(rec.violationCount || 0) : 0}</td>
                <td>${rec ? `${formatDateVN(rec.date)} ${esc(rec.time || '')}` : '—'}</td>
              </tr>`;
            })
            .join('')}
        </tbody>
      </table>
      <div class="pdf-sign-row">
        <div></div>
        <div class="pdf-sign-box">
          <div>TP. Hồ Chí Minh, ngày ${todayVN}</div>
          <strong>GIÁO VIÊN PHỤ TRÁCH</strong>
          <div style="margin-top:42px;"><strong>Nguyễn Thị Ngọc Trâm</strong></div>
        </div>
      </div>`;
    modal.classList.remove('hidden');
  }

  // ==================== KHO GAME HỌC TẬP (UPLOAD HTML5 / LINK + TRÌNH CHƠI GAME) ====================
  const BUILTIN_ATLAS_ROUNDS = [
    { q: 'Thành phố Hà Nội thuộc vùng kinh tế – xã hội nào?', opts: ['Đồng bằng sông Hồng', 'Trung du và miền núi phía Bắc', 'Bắc Trung Bộ', 'Đông Nam Bộ'], ans: 0 },
    { q: 'Vùng nào có diện tích trồng cà phê lớn nhất nước ta?', opts: ['Tây Nguyên', 'Đông Nam Bộ', 'Đồng bằng sông Cửu Long', 'Duyên hải Nam Trung Bộ'], ans: 0 },
    { q: 'TP. Hồ Chí Minh là trung tâm kinh tế lớn nhất thuộc vùng nào?', opts: ['Đông Nam Bộ', 'Đồng bằng sông Cửu Long', 'Đồng bằng sông Hồng', 'Nam Trung Bộ'], ans: 0 },
    { q: 'Vựa lúa lớn nhất Việt Nam nằm ở vùng nào?', opts: ['Đồng bằng sông Cửu Long', 'Đồng bằng sông Hồng', 'Bắc Trung Bộ', 'Đông Nam Bộ'], ans: 0 },
    { q: 'Tỉnh Quảng Ninh nổi tiếng nhất với loại khoáng sản nào?', opts: ['Than đá', 'Bô-xít', 'Dầu khí', 'Sắt'], ans: 0 },
    { q: 'Sau sáp nhập 2025, Việt Nam có bao nhiêu tỉnh/thành phố trực thuộc TW?', opts: ['34 tỉnh/TP', '63 tỉnh/TP', '45 tỉnh/TP', '28 tỉnh/TP'], ans: 0 },
    { q: 'Bể trầm tích nào có trữ lượng dầu khí lớn nhất thềm lục địa nước ta?', opts: ['Cửu Long & Nam Côn Sơn', 'Sông Hồng', 'Phú Khánh', 'Thổ Chu – Mã Lai'], ans: 0 },
    { q: 'Đỉnh núi cao nhất Việt Nam (Phan-xi-păng) thuộc dãy núi nào?', opts: ['Hoàng Liên Sơn', 'Trường Sơn Bắc', 'Bạch Mã', 'Con Voi'], ans: 0 }
  ];

  let activeBuiltinGameTimer = null;

  function renderTeacherGames() {
    const grid = $('#teacherGameCardsGrid');
    if (!grid) return;
    const allGames = Store.getGames();

    const totalPlays = allGames.reduce((acc, g) => acc + (Number(g.plays) || 0), 0);
    if ($('#ghTotalGames')) $('#ghTotalGames').textContent = String(allGames.length);
    if ($('#ghTotalPlays')) $('#ghTotalPlays').textContent = String(totalPlays);

    const gFilter = ui.gameGradeFilter || 'all';
    const gSearch = stripAccents(ui.gameSearch || '');
    $$('#gameFilterTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.ggrade === gFilter));

    const visible = allGames.filter((g) => {
      if (gFilter !== 'all' && String(g.grade) !== String(gFilter) && g.grade !== 'all') return false;
      if (gSearch && !stripAccents(`${g.title} ${g.topic} ${g.description}`).includes(gSearch)) return false;
      return true;
    });

    if (!visible.length) {
      grid.innerHTML = '<div class="card" style="grid-column:1/-1;text-align:center;padding:28px;"><p class="muted">Chưa có trò chơi phù hợp bộ lọc. Cô hãy tải lên file Game HTML5 hoặc gắn link ở khung phía trên nhé!</p></div>';
      return;
    }

    const srcLabel = (g) => {
      if (g.sourceType === 'html') return '📦 Game HTML5';
      if (g.sourceType === 'url') return '🔗 Link trực tuyến';
      return '⭐ Tích hợp sẵn';
    };

    grid.innerHTML = visible
      .map(
        (g) => `
        <article class="game-card-pro theme-${esc(g.theme || 'neon')}">
          <div class="game-card-cover">
            <div class="game-cover-badges">
              <span class="game-src-pill">${srcLabel(g)}</span>
              <span class="game-grade-pill">${g.grade === 'all' ? 'THPT' : 'Địa ' + esc(g.grade)}</span>
            </div>
            <div class="game-cover-emoji" aria-hidden="true">${esc(g.icon || '🎮')}</div>
            <div class="game-cover-glow" aria-hidden="true"></div>
          </div>
          <div class="game-card-body">
            <div class="game-topic-tag">${esc(g.topic || 'Địa lí THPT')}</div>
            <h4 class="game-card-title">${esc(g.title)}</h4>
            <p class="game-card-desc">${esc(g.description || 'Trò chơi học tập Địa lí tương tác.')}</p>
            <div class="game-card-foot">
              <span class="game-plays-meta">▶ ${Number(g.plays) || 0} lượt chơi</span>
              <div class="game-card-btns">
                <button class="btn btn-game-play btn-sm" data-play-game="${esc(g.id)}" type="button">▶ Chơi ngay</button>
                <button class="btn btn-danger-outline btn-sm" data-del-game="${esc(g.id)}" type="button" title="Xóa game">🗑️</button>
              </div>
            </div>
          </div>
        </article>`
      )
      .join('');

    $$('[data-play-game]', grid).forEach((btn) => {
      btn.addEventListener('click', () => {
        const g = Store.getGames().find((x) => x.id === btn.dataset.playGame);
        if (g) openGamePlayerModal(g);
      });
    });

    $$('[data-del-game]', grid).forEach((btn) => {
      btn.addEventListener('click', () => {
        Store.deleteCustomGame(btn.dataset.delGame);
        toast('Đã xóa trò chơi khỏi kho Game.');
        renderTeacherGames();
      });
    });
  }

  function closeGamePlayerModal() {
    if (activeBuiltinGameTimer) {
      clearInterval(activeBuiltinGameTimer);
      activeBuiltinGameTimer = null;
    }
    const stage = $('#gpStage');
    if (stage) stage.innerHTML = '';
    $('#gamePlayerModal')?.classList.add('hidden');
    document.body.style.overflow = '';
  }

  function mountBuiltinArcadeGame(game, stage) {
    let pool = [];
    if (game.builtinKey === 'geo_blitz') {
      const mcqs = getAllMcqQuestions().slice(0, 10);
      pool = mcqs.length
        ? mcqs.map((m) => ({ q: m.stem, opts: m.options, ans: m.answer }))
        : BUILTIN_ATLAS_ROUNDS;
    } else {
      pool = BUILTIN_ATLAS_ROUNDS;
    }
    // Xáo nhẹ lựa chọn mỗi lượt
    const rounds = pool.map((r) => {
      const pairs = r.opts.map((txt, i) => ({ txt, ok: i === r.ans }));
      for (let i = pairs.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [pairs[i], pairs[j]] = [pairs[j], pairs[i]];
      }
      return { q: r.q, opts: pairs.map((p) => p.txt), ans: pairs.findIndex((p) => p.ok) };
    });

    let cur = 0;
    let score = 0;
    let combo = 0;
    let rightCnt = 0;
    let timeLeft = 60;

    if (activeBuiltinGameTimer) clearInterval(activeBuiltinGameTimer);

    const renderFinish = () => {
      if (activeBuiltinGameTimer) {
        clearInterval(activeBuiltinGameTimer);
        activeBuiltinGameTimer = null;
      }
      const pct = Math.round((rightCnt / Math.max(1, rounds.length)) * 100);
      stage.innerHTML = `
        <div class="bg-arcade-finish">
          <div class="bg-finish-trophy">${pct >= 80 ? '🏆' : pct >= 50 ? '🎉' : '🌟'}</div>
          <h2>${pct >= 80 ? 'BÁ KHÍ QUÁ! CHIẾN THẮNG RỰC RỠ!' : 'HOÀN THÀNH THỬ THÁCH!'}</h2>
          <div class="bg-finish-stats">
            <div><span>Điểm Game</span><strong>${score}</strong></div>
            <div><span>Trả lời đúng</span><strong>${rightCnt}/${rounds.length}</strong></div>
            <div><span>Tỉ lệ chuẩn</span><strong>${pct}%</strong></div>
          </div>
          <button class="btn btn-game-launch" id="bgReplayBtn" type="button">🔁 Chơi lại ngay</button>
        </div>`;
      $('#bgReplayBtn', stage)?.addEventListener('click', () => mountBuiltinArcadeGame(game, stage));
    };

    const renderRound = () => {
      if (cur >= rounds.length || timeLeft <= 0) {
        renderFinish();
        return;
      }
      const r = rounds[cur];
      const letters = ['A', 'B', 'C', 'D'];
      stage.innerHTML = `
        <div class="bg-arcade-wrap">
          <div class="bg-arcade-hud">
            <span class="bg-hud-pill is-q">Câu ${cur + 1}/${rounds.length}</span>
            <span class="bg-hud-pill is-score">⭐ ${score} điểm</span>
            ${combo >= 2 ? `<span class="bg-hud-pill is-combo">🔥 Combo ×${combo}</span>` : ''}
            <span class="bg-hud-pill is-time" id="bgTimerPill">⏱️ ${timeLeft}s</span>
          </div>
          <div class="bg-arcade-card">
            <h3>${esc(r.q)}</h3>
            <div class="bg-arcade-opts">
              ${r.opts
                .map(
                  (opt, idx) => `
                  <button class="bg-opt-btn opt-c${idx % 4}" data-bg-opt="${idx}" type="button">
                    <b>${letters[idx]}</b>
                    <span>${esc(opt)}</span>
                  </button>`
                )
                .join('')}
            </div>
          </div>
        </div>`;

      $$('[data-bg-opt]', stage).forEach((btn) => {
        btn.addEventListener('click', () => {
          const picked = Number(btn.dataset.bgOpt);
          $$('[data-bg-opt]', stage).forEach((b) => (b.disabled = true));
          if (picked === r.ans) {
            combo++;
            rightCnt++;
            score += 100 * Math.min(3, combo);
            btn.classList.add('is-right');
          } else {
            combo = 0;
            btn.classList.add('is-wrong');
            const rightBtn = stage.querySelector(`[data-bg-opt="${r.ans}"]`);
            if (rightBtn) rightBtn.classList.add('is-right');
          }
          setTimeout(() => {
            cur++;
            renderRound();
          }, 650);
        });
      });
    };

    activeBuiltinGameTimer = setInterval(() => {
      timeLeft--;
      const tEl = $('#bgTimerPill', stage);
      if (tEl) tEl.textContent = `⏱️ ${Math.max(0, timeLeft)}s`;
      if (timeLeft <= 0) renderFinish();
    }, 1000);

    renderRound();
  }

  function openGamePlayerModal(game) {
    const modal = $('#gamePlayerModal');
    const stage = $('#gpStage');
    if (!modal || !stage || !game) return;

    Store.incrementGamePlays(game.id);
    renderTeacherGames();

    if ($('#gpIcon')) $('#gpIcon').textContent = game.icon || '🎮';
    if ($('#gpTitle')) $('#gpTitle').textContent = game.title;
    if ($('#gpMeta')) {
      $('#gpMeta').textContent = `${game.grade === 'all' ? 'Địa lí THPT' : 'Địa lí ' + game.grade} · ${game.topic || 'Trò chơi học tập'}`;
    }

    const extBtn = $('#gpOpenExternalBtn');
    if (extBtn) {
      if (game.sourceType === 'url' && game.url) {
        extBtn.href = game.url;
        extBtn.classList.remove('hidden');
      } else {
        extBtn.classList.add('hidden');
      }
    }

    stage.innerHTML = '';
    if (game.sourceType === 'html' && game.htmlContent) {
      const iframe = document.createElement('iframe');
      iframe.className = 'gp-iframe';
      iframe.setAttribute('sandbox', 'allow-scripts allow-forms allow-pointer-lock allow-popups allow-modals');
      iframe.srcdoc = game.htmlContent;
      stage.appendChild(iframe);
    } else if (game.sourceType === 'url' && game.url) {
      stage.innerHTML = `
        <div class="gp-url-banner">
          <span>🔗 Đang mở trò chơi trực tuyến. Nếu trang chặn nhúng, cô bấm <strong>↗ Mở tab mới</strong> ở góc phải phía trên.</span>
        </div>
        <iframe class="gp-iframe" src="${esc(game.url)}" allowfullscreen allow="autoplay; fullscreen"></iframe>`;
    } else {
      mountBuiltinArcadeGame(game, stage);
    }

    modal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
  }

  // ==================== QUẢN TRỊ V2.0 (CẢNH BÁO 1/3/5/7 NGÀY · HEATMAP · CHUYỂN LỚP · DUYỆT · AUDIT LOGS) ====================
  function renderTeacherV2Admin(classes) {
    if (!window.GeoV2Core) return;
    const st = Store.getState();
    window.GeoV2Core.ensureV2State(st);
    const classList = classes && classes.length ? classes : Store.getUniqueClasses();

    // 1. Trạng thái đồng bộ Cloud gọn gàng, dễ hiểu cho Giáo viên
    const bannerEl = $('#v2BackendStatusBanner');
    if (bannerEl) {
      const m = window.GeoLiveCloud && window.GeoLiveCloud.getModeMeta
        ? window.GeoLiveCloud.getModeMeta()
        : { live: false, persistent: false, badge: 'Cục bộ', hint: 'Chế độ lưu trên trình duyệt' };
      bannerEl.innerHTML = `
        <div class="v2-sb-info">
          <strong>${m.persistent ? '🟢 Hệ thống đồng bộ Cloud đang hoạt động ổn định' : '🟡 Hệ thống đang lưu cục bộ / tạm thời'}</strong>
          <span>${esc(m.hint)}</span>
        </div>
        <span class="pill-soft ${m.persistent ? 'grade-pill-10' : 'grade-pill-11'}">${esc(m.badge)}</span>`;
    }

    // 2. Bộ lọc lớp Cảnh báo & Trung tâm Cảnh báo học tập
    const warnClsSel = $('#v2WarnClassFilter');
    if (warnClsSel) {
      const curCls = ui.v2WarnClass || 'all';
      warnClsSel.innerHTML =
        `<option value="all" ${curCls === 'all' ? 'selected' : ''}>Tất cả lớp</option>` +
        classList.map((c) => `<option value="${esc(c)}" ${curCls === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('');
    }
    const warnWrap = $('#v2WarningsWrap');
    if (warnWrap) {
      const warnings = window.GeoV2Core.computeEarlyWarnings(st, ui.v2WarnClass || 'all');
      if (!warnings.length) {
        warnWrap.innerHTML = '<p class="muted small">🎉 Không có học sinh nào thuộc diện cảnh báo trong phạm vi lọc.</p>';
      } else {
        warnWrap.innerHTML = `
          <div class="v2-warn-summary small muted" style="margin-bottom:8px;">Hiển thị <strong>${Math.min(8, warnings.length)}/${warnings.length}</strong> trường hợp ưu tiên (chỉ nhắc riêng học sinh, không công khai danh sách yếu).</div>
          <div class="v2-warn-list">
            ${warnings
              .slice(0, 8)
              .map(
                (w) => `
                <div class="v2-warn-row sev-${esc(w.severity)}">
                  <div>
                    <strong>${esc(w.student.name)}</strong> <span class="pill-soft ${gradePillClass(w.student.className)}" style="padding:1px 6px;font-size:0.7rem;">${esc(w.student.className)}</span>
                    <div class="small muted">${esc(w.ruleLabel)}</div>
                  </div>
                  <div class="btn-row">
                    <button class="btn btn-outline btn-sm" data-v2-remind="${esc(w.student.id)}" data-v2-rname="${esc(w.student.name)}" type="button">🔔 Nhắc riêng</button>
                    <button class="btn btn-outline btn-sm" data-v2-excuse="${esc(w.student.id)}" type="button">✅ Nghỉ có phép</button>
                    <button class="btn btn-outline btn-sm" data-v2-close-warn="${esc(w.student.id)}" type="button">Đóng</button>
                  </div>
                </div>`
              )
              .join('')}
          </div>`;

        $$('[data-v2-remind]', warnWrap).forEach((btn) => {
          btn.addEventListener('click', () => {
            const sid = btn.dataset.v2Remind;
            const sname = btn.dataset.v2Rname;
            const res = window.GeoV2Core.sendDedupReminder(
              st,
              sid,
              'inactivity',
              `Nhắc riêng ${sname}`,
              'Cô Trâm nhắc em dành 15 phút hoàn thành nhiệm vụ Địa lí hôm nay nhé!'
            );
            Store.save();
            renderNotifications();
            toast(
              res.duplicate
                ? `Hôm nay đã gửi nhắc riêng tới ${sname} rồi (chống gửi trùng T12).`
                : `🔔 Đã gửi thông báo nhắc riêng tới ${sname}!`,
              res.duplicate ? 'warn' : 'success'
            );
          });
        });
        $$('[data-v2-excuse]', warnWrap).forEach((btn) => {
          btn.addEventListener('click', () => {
            const sid = btn.dataset.v2Excuse;
            st.excusedAbsences.push({ studentId: sid, date: window.GeoV2Core.getVietnamDate(), reason: 'Nghỉ có phép' });
            st.alertDispositions[sid] = { status: 'excused', at: window.GeoV2Core.getVietnamDate() };
            window.GeoV2Core.appendAuditLog(st, { actor: 'Cô Trâm (GV)', action: 'Xác nhận nghỉ có phép', target: sid, detail: 'Loại khỏi danh sách cảnh báo chuyên cần' });
            Store.save();
            toast('✅ Đã xác nhận nghỉ có phép — không làm đứt chuỗi & loại khỏi cảnh báo.', 'success');
            renderTeacherV2Admin(classList);
          });
        });
        $$('[data-v2-close-warn]', warnWrap).forEach((btn) => {
          btn.addEventListener('click', () => {
            const sid = btn.dataset.v2CloseWarn;
            st.alertDispositions[sid] = { status: 'closed', at: window.GeoV2Core.getVietnamDate() };
            window.GeoV2Core.appendAuditLog(st, { actor: 'Cô Trâm (GV)', action: 'Đóng cảnh báo học tập', target: sid, detail: 'Giáo viên đã kiểm tra và đóng cảnh báo' });
            Store.save();
            renderTeacherV2Admin(classList);
          });
        });
      }
    }

    // 3. Chuyển lớp & Cấu hình thi/XP
    const tStuSel = $('#v2TransferStudentSel');
    const tClsSel = $('#v2TransferNewClassSel');
    if (tStuSel && tClsSel) {
      tStuSel.innerHTML = (st.students || [])
        .map((s) => `<option value="${esc(s.id)}">${esc(s.name)} (${esc(s.className)} · ${esc(s.accountId)})</option>`)
        .join('');
      tClsSel.innerHTML = classList.map((c) => `<option value="${esc(c)}">Lớp ${esc(c)}</option>`).join('');
    }
    if ($('#v2ExamDurationSetting')) $('#v2ExamDurationSetting').value = String((st.v2Settings && st.v2Settings.examDurationMinutes) || 35);
    if ($('#v2DailyXpCapSetting')) $('#v2DailyXpCapSetting').value = String((st.v2Settings && st.v2Settings.dailyXpCap) || 100);

    // 4. Heatmap chuyên đề (kèm số mẫu, không tô màu kết luận khi n < 3)
    const hmWrap = $('#v2HeatmapWrap');
    if (hmWrap) {
      const stats = Object.entries(st.topicStats || {});
      if (!stats.length) {
        hmWrap.innerHTML = '<p class="muted small">Chưa có dữ liệu làm câu hỏi theo chuyên đề. Khi học sinh làm bài, Heatmap sẽ hiển thị tỉ lệ đúng kèm số lượng câu mẫu.</p>';
      } else {
        hmWrap.innerHTML = `<div class="v2-heatmap-grid">${stats
          .map(([topic, d]) => {
            const total = Number(d.total) || 0;
            const pct = total ? Math.round(((Number(d.correct) || 0) / total) * 100) : 0;
            const tone = total < 3 ? 'is-neutral' : pct >= 75 ? 'is-strong' : pct >= 50 ? 'is-mid' : 'is-weak';
            return `
              <div class="v2-hm-cell ${tone}">
                <strong>${esc(topic)}</strong>
                <span>${total < 3 ? `Chưa đủ mẫu (${total} câu)` : `${pct}% đúng (${d.correct}/${total} câu)`}</span>
              </div>`;
          })
          .join('')}</div>`;
      }
    }

    // 5. Vòng đời kiểm duyệt học liệu & Đề thi
    const appWrap = $('#v2ApprovalsWrap');
    if (appWrap) {
      const items = [
        ...(st.customLessons || []).map((l) => ({ key: 'lesson:' + l.id, kind: 'Lý thuyết', title: l.title })),
        ...(st.customExams || []).map((e) => ({ key: 'exam:' + e.id, kind: 'Đề 18–4–6', title: e.title }))
      ];
      appWrap.innerHTML = !items.length
        ? '<p class="muted small">Chưa có học liệu / đề thi tải lên.</p>'
        : `<div class="v2-approve-list">${items
            .map((it) => {
              const curStatus = st.contentApprovals[it.key] || 'published';
              return `
                <div class="v2-approve-row">
                  <div>
                    <span class="pill-soft grade-pill-12" style="font-size:0.7rem;padding:1px 7px;">${esc(it.kind)}</span>
                    <strong style="margin-left:6px;font-size:0.84rem;">${esc(it.title)}</strong>
                  </div>
                  <div style="display:flex;align-items:center;gap:6px;">
                    <select class="select-input v2-status-sel" data-approve-key="${esc(it.key)}" data-approve-title="${esc(it.title)}" style="width:130px;height:32px;font-size:0.78rem;">
                      <option value="draft" ${curStatus === 'draft' ? 'selected' : ''}>Nháp</option>
                      <option value="pending_review" ${curStatus === 'pending_review' ? 'selected' : ''}>Chờ duyệt</option>
                      <option value="published" ${curStatus === 'published' ? 'selected' : ''}>✅ Xuất bản</option>
                      <option value="archived" ${curStatus === 'archived' ? 'selected' : ''}>Lưu trữ</option>
                    </select>
                    <button type="button" class="btn btn-danger-outline btn-sm" data-v2-del-item="${esc(it.key)}" data-v2-del-title="${esc(it.title)}" title="Xóa học liệu / đề thi này">🗑️</button>
                  </div>
                </div>`;
            })
            .join('')}</div>`;
      $$('[data-v2-del-item]', appWrap).forEach((btn) => {
        btn.addEventListener('click', () => {
          const key = btn.dataset.v2DelItem || '';
          const title = btn.dataset.v2DelTitle || '';
          if (key.startsWith('exam:')) {
            handleDeleteUploadedExam(key.slice(5), title);
          } else if (key.startsWith('lesson:')) {
            Store.deleteCustomLesson(key.slice(7));
            toast(`🗑️ Đã xóa bài Lý thuyết "${title}".`, 'warn');
            renderTeacher();
          }
        });
      });
      $$('[data-approve-key]', appWrap).forEach((sel) => {
        sel.addEventListener('change', () => {
          st.contentApprovals[sel.dataset.approveKey] = sel.value;
          window.GeoV2Core.appendAuditLog(st, {
            actor: 'Cô Trâm (GV)',
            action: 'Cập nhật trạng thái duyệt học liệu',
            target: sel.dataset.approveTitle,
            detail: `Trạng thái mới: ${sel.value}`
          });
          Store.save();
          toast(`✅ Đã cập nhật trạng thái duyệt cho "${sel.dataset.approveTitle}".`, 'success');
          renderTeacherV2Admin(classList);
        });
      });
    }

    // 5B. Hộp thư Báo lỗi câu hỏi, Báo cáo Phụ huynh & Ngày thi đếm ngược
    renderTeacherQuestionReports(classList);
    renderTeacherParentReportPicker(classList);
    if ($('#v2ExamDateSetting')) {
      $('#v2ExamDateSetting').value = (st.v2Settings && st.v2Settings.examTargetDate) || '2027-06-26';
    }

    // 6. Nhật ký thao tác (Audit Logs)
    const audWrap = $('#v2AuditLogsWrap');
    if (audWrap) {
      const logs = st.auditLogs || [];
      audWrap.innerHTML = !logs.length
        ? '<p class="muted small">Chưa có nhật ký thao tác nào. Mọi thao tác chuyển lớp, đồng bộ sổ điểm, đổi cấu hình sẽ được ghi nhận tự động tại đây.</p>'
        : `<div class="table-responsive"><table class="data-table"><thead><tr><th>Thời gian</th><th>Người thực hiện</th><th>Hành động</th><th>Đối tượng</th><th>Chi tiết</th></tr></thead><tbody>${logs
            .slice(0, 15)
            .map(
              (l) =>
                `<tr><td class="small">${formatDateVN(l.date)} ${esc(l.time || '')}</td><td><strong>${esc(l.actor)}</strong></td><td>${esc(l.action)}</td><td>${esc(l.target)}</td><td class="small muted">${esc(l.detail)}</td></tr>`
            )
            .join('')}</tbody></table></div>`;
    }
  }

  function exportExcelFile(filename, title, headers, rows) {
    const html = `
      <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
      <head><meta charset="UTF-8"/></head>
      <body>
        ${title ? `<h3>${esc(title)}</h3>` : ''}
        <table border="1" style="border-collapse:collapse;">
          <thead><tr style="background:#235d5b;color:#ffffff;font-weight:bold;">${headers.map((h) => `<th>${esc(h)}</th>`).join('')}</tr></thead>
          <tbody>${rows.map((r) => `<tr>${r.map((c) => `<td style="mso-number-format:'\\@';">${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody>
        </table>
      </body></html>`;
    const blob = new Blob(['\uFEFF' + html], { type: 'application/vnd.ms-excel;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
    toast(`Đã tải xuống ${filename}`, 'success');
  }

  function exportFullReportExcel() {
    const st = Store.getState();
    const today = Store.getToday();
    const headers = ['STT', 'ID đăng nhập', 'Họ và tên', 'Lớp', 'Giữ chuỗi hôm nay', 'Chuỗi Streak', 'Điểm tuần', 'Điểm TB'];
    const rows = st.students.map((s) => [
      s.stt || '01', s.accountId, s.name, s.className,
      s.attendanceDates.includes(today) ? 'Đã giữ chuỗi' : 'Chưa đăng nhập',
      Store.calcStreak(s.attendanceDates) + ' ngày', s.weeklyPoints, s.avgScore
    ]);
    exportExcelFile(`Bao_cao_Dia_li_THPT_${today}.xls`, `BÁO CÁO GIỮ CHUỖI & HỌC TẬP ĐỊA LÍ THPT (${formatDateVN(today)})`, headers, rows);
  }

  function exportAccountsExcel(records, suffix = '') {
    const today = Store.getToday();
    const headers = ['STT', 'HỌ VÀ TÊN', 'LỚP', 'ID ĐĂNG NHẬP', 'MẬT KHẨU MẶC ĐỊNH'];
    const rows = records.map((s) => [s.stt || '01', s.name, s.className, s.accountId, s.password]);
    exportExcelFile(`Tai_khoan_Hoc_sinh${suffix}_${today}.xls`, `DANH SÁCH TÀI KHOẢN HỌC SINH ĐỊA LÍ THPT`, headers, rows);
  }

  function exportSampleExcelTemplate() {
    const headers = ['STT', 'HỌ VÀ TÊN', 'LỚP'];
    const rows = [
      ['01', 'Phạm Minh Tuấn', '12a17'],
      ['02', 'Nguyễn Thị Lan Anh', '12a17'],
      ['03', 'Trần Quốc Huy', '11a3'],
      ['04', 'Lê Hoàng Mai', '10a5']
    ];
    exportExcelFile('Mau_nhap_tai_khoan_HS.xls', '', headers, rows);
  }

  function getReportStudents() {
    const st = Store.getState();
    const q = stripAccents(ui.reportSearch);
    return st.students
      .filter((s) => {
        if (ui.reportClass !== 'all' && s.className !== ui.reportClass) return false;
        if (!q) return true;
        return stripAccents(`${s.name} ${s.accountId} ${s.className}`).includes(q);
      })
      .sort((a, b) => a.className.localeCompare(b.className) || Number(a.stt || 99) - Number(b.stt || 99));
  }

  function getStudentReportSnapshot(student) {
    const st = Store.getState();
    const today = Store.getToday();
    const theoryList = (st.theoryLogs || []).filter((x) => x.studentId === student.id);
    const theoryToday = theoryList.filter((x) => x.date === today);
    const uniqueLessonTitles = [...new Set(theoryList.map((x) => x.lessonTitle))];
    const totalTheoryViews = theoryList.reduce((acc, x) => acc + (x.views || 1), 0);
    const latestTheory = theoryList[0] || null;

    const checkedToday = (student.attendanceDates || []).includes(today);
    const checkinTime = (student.attendanceTimes && student.attendanceTimes[today]) || (checkedToday ? 'Đã ghi nhận' : '—');
    const streak = Store.calcStreak(student.attendanceDates);
    const totalAttendDays = (student.attendanceDates || []).length;

    const examList = (st.examLogs || []).filter((x) => x.studentId === student.id);
    const latestExam = examList[0] || null;
    const examTodayCount = examList.filter((x) => x.date === today).length;
    const studentViolations = (st.examViolations || []).filter((v) => v.studentId === student.id);
    const totalVioCount = studentViolations.reduce((acc, v) => acc + (v.count || 0), 0);

    return {
      theoryList,
      theoryTodayCount: theoryToday.length,
      uniqueLessonTitles,
      totalTheoryViews,
      latestTheory,
      checkedToday,
      checkinTime,
      streak,
      totalAttendDays,
      examList,
      latestExam,
      examTodayCount,
      totalVioCount
    };
  }

  function renderTeacherClassReports(classes) {
    const sel = $('#reportClassSelect');
    if (!sel) return;
    if (ui.reportClass !== 'all' && !classes.includes(ui.reportClass)) {
      ui.reportClass = 'all';
    }
    sel.innerHTML =
      '<option value="all">Tất cả các lớp</option>' +
      classes.map((c) => `<option value="${esc(c)}" ${ui.reportClass === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('');

    const badge = $('#reportExportClassBadge');
    if (badge) {
      badge.textContent = ui.reportClass === 'all' ? 'Tất cả các lớp' : `Lớp ${ui.reportClass}`;
      badge.className = `pill-soft ${ui.reportClass === 'all' ? '' : gradePillClass(ui.reportClass)}`;
    }

    const students = getReportStudents();
    const snaps = students.map((s) => ({ student: s, snap: getStudentReportSnapshot(s) }));
    const totalHs = Math.max(1, students.length);

    const theoryStudiedHs = snaps.filter((x) => x.snap.uniqueLessonTitles.length > 0).length;
    const theoryTodayHs = snaps.filter((x) => x.snap.theoryTodayCount > 0).length;
    const attendTodayHs = snaps.filter((x) => x.snap.checkedToday).length;
    const examDoneHs = snaps.filter((x) => x.snap.examList.length > 0 || x.student.completedCount > 0).length;
    const classAvgScore = students.length
      ? (students.reduce((sum, s) => sum + (Number(s.avgScore) || 0), 0) / students.length).toFixed(1)
      : '0.0';

    const sumWrap = $('#reportClassSummaryStrip');
    if (sumWrap) {
      sumWrap.innerHTML = `
        <div class="report-stat-box rs-theory ${ui.reportType === 'theory' ? 'active-r' : ''}" data-pick-rtype="theory">
          <span class="report-stat-ico">📘</span>
          <div>
            <small>Học Lý thuyết</small>
            <strong>${theoryStudiedHs}/${students.length} HS</strong>
            <span class="rs-sub">Hôm nay: ${theoryTodayHs} HS đã vào đọc bài</span>
          </div>
        </div>
        <div class="report-stat-box rs-attend ${ui.reportType === 'attendance' ? 'active-r' : ''}" data-pick-rtype="attendance">
          <span class="report-stat-ico">🔥</span>
          <div>
            <small>Đăng nhập giữ chuỗi hôm nay</small>
            <strong>${attendTodayHs}/${students.length} HS (${Math.round((attendTodayHs / totalHs) * 100)}%)</strong>
            <span class="rs-sub">Theo dõi đăng nhập &amp; chuỗi streak</span>
          </div>
        </div>
        <div class="report-stat-box rs-exam ${ui.reportType === 'exams' ? 'active-r' : ''}" data-pick-rtype="exams">
          <span class="report-stat-ico">📝</span>
          <div>
            <small>Làm bài kiểm tra</small>
            <strong>${examDoneHs}/${students.length} HS</strong>
            <span class="rs-sub">Điểm TB lớp: ${classAvgScore} / 10</span>
          </div>
        </div>
      `;
      $$('[data-pick-rtype]', sumWrap).forEach((el) => {
        el.addEventListener('click', () => {
          ui.reportType = el.dataset.pickRtype;
          renderTeacherClassReports(Store.getUniqueClasses());
        });
      });
    }

    $$('#reportTypeTabs .report-type-btn').forEach((btn) =>
      btn.classList.toggle('active', btn.dataset.rtype === ui.reportType)
    );

    const wrap = $('#teacherClassReportTableWrap');
    if (!wrap) return;
    if (!students.length) {
      wrap.innerHTML = '<p class="muted small">Không có học sinh nào khớp bộ lọc lớp/từ khóa đang chọn.</p>';
      return;
    }

    if (ui.reportType === 'theory') {
      wrap.innerHTML = `
        <div class="table-responsive">
          <table class="data-table">
            <thead>
              <tr>
                <th>STT</th>
                <th>Học sinh</th>
                <th>Lớp</th>
                <th>Hôm nay</th>
                <th>Số bài / Lượt xem</th>
                <th>Các bài Lý thuyết đã học</th>
                <th>Lần học gần nhất</th>
              </tr>
            </thead>
            <tbody>
              ${snaps
                .map(({ student: s, snap }) => `
                  <tr>
                    <td><code>${esc(s.stt || '01')}</code></td>
                    <td><strong>${esc(s.name)}</strong><div class="muted small"><code>${esc(s.accountId)}</code></div></td>
                    <td><span class="pill-soft ${gradePillClass(s.className)}">${esc(s.className)}</span></td>
                    <td>${
                      snap.theoryTodayCount > 0
                        ? '<span class="pill-soft" style="background:#dcf5e7;color:#166641;">✅ Đã vào học</span>'
                        : '<span class="pill-soft" style="background:#f1f5f9;color:#64748b;">Chưa vào hôm nay</span>'
                    }</td>
                    <td><strong>${snap.uniqueLessonTitles.length} bài</strong> <span class="muted small">(${snap.totalTheoryViews} lượt)</span></td>
                    <td style="white-space:normal;min-width:210px;">
                      ${
                        snap.uniqueLessonTitles.length
                          ? `<div class="report-tag-list">${snap.uniqueLessonTitles.slice(0, 3).map((t) => `<span class="report-mini-tag">${esc(t.length > 42 ? t.slice(0, 40) + '…' : t)}</span>`).join('')}${snap.uniqueLessonTitles.length > 3 ? `<span class="report-mini-tag">+${snap.uniqueLessonTitles.length - 3} bài</span>` : ''}</div>`
                          : '<span class="muted small">Chưa ghi nhận lượt đọc bài</span>'
                      }
                    </td>
                    <td>${snap.latestTheory ? `${formatDateVN(snap.latestTheory.date)} · <strong>${esc(snap.latestTheory.time)}</strong>` : '—'}</td>
                  </tr>`)
                .join('')}
            </tbody>
          </table>
        </div>`;
    } else if (ui.reportType === 'attendance') {
      wrap.innerHTML = `
        <div class="table-responsive">
          <table class="data-table">
            <thead>
              <tr>
                <th>STT</th>
                <th>Học sinh</th>
                <th>Lớp</th>
                <th>Giữ chuỗi hôm nay</th>
                <th>Giờ đăng nhập</th>
                <th>Chuỗi Streak</th>
                <th>Tổng ngày giữ chuỗi</th>
                <th>Điểm giữ chuỗi</th>
              </tr>
            </thead>
            <tbody>
              ${snaps
                .map(({ student: s, snap }) => `
                  <tr>
                    <td><code>${esc(s.stt || '01')}</code></td>
                    <td><strong>${esc(s.name)}</strong><div class="muted small"><code>${esc(s.accountId)}</code></div></td>
                    <td><span class="pill-soft ${gradePillClass(s.className)}">${esc(s.className)}</span></td>
                    <td>${
                      snap.checkedToday
                        ? '<span class="pill-soft" style="background:#dcf5e7;color:#166641;">🔥 Đã giữ chuỗi</span>'
                        : '<span class="pill-danger">⏳ Chưa đăng nhập</span>'
                    }</td>
                    <td><code>${esc(snap.checkinTime)}</code></td>
                    <td>🔥 <strong>${snap.streak} ngày</strong></td>
                    <td><strong>${snap.totalAttendDays} ngày</strong></td>
                    <td><strong>+${s.attendancePoints}đ</strong></td>
                  </tr>`)
                .join('')}
            </tbody>
          </table>
        </div>`;
    } else {
      wrap.innerHTML = `
        <div class="table-responsive">
          <table class="data-table">
            <thead>
              <tr>
                <th>STT</th>
                <th>Học sinh</th>
                <th>Lớp</th>
                <th>Số bài đã làm</th>
                <th>Điểm cao nhất</th>
                <th>Điểm TB</th>
                <th>Bài kiểm tra gần nhất</th>
                <th>Phạm quy thi 35p</th>
              </tr>
            </thead>
            <tbody>
              ${snaps
                .map(({ student: s, snap }) => `
                  <tr>
                    <td><code>${esc(s.stt || '01')}</code></td>
                    <td><strong>${esc(s.name)}</strong><div class="muted small"><code>${esc(s.accountId)}</code></div></td>
                    <td><span class="pill-soft ${gradePillClass(s.className)}">${esc(s.className)}</span></td>
                    <td><strong>${Math.max(s.completedCount, snap.examList.length)} bài</strong>${snap.examTodayCount ? ` <span class="muted small">(hôm nay +${snap.examTodayCount})</span>` : ''}</td>
                    <td><strong>${s.bestLessonScore || 0}đ</strong></td>
                    <td><strong style="color:${s.avgScore >= 8 ? 'var(--success)' : s.avgScore >= 6.5 ? 'var(--primary)' : 'var(--danger)'};">${s.avgScore}đ</strong></td>
                    <td style="white-space:normal;min-width:190px;">
                      ${
                        snap.latestExam
                          ? `<strong>${esc(snap.latestExam.examTitle)}</strong><div class="muted small">${snap.latestExam.score}/10đ · ${formatDateVN(snap.latestExam.date)} ${esc(snap.latestExam.time)}</div>`
                          : '<span class="muted small">Chưa có bài kiểm tra ghi nhận</span>'
                      }
                    </td>
                    <td>${
                      snap.totalVioCount > 0
                        ? `<span class="pill-danger">🚨 ${snap.totalVioCount} lần</span>`
                        : '<span class="pill-soft" style="background:#dcf5e7;color:#166641;">Nghiêm túc</span>'
                    }</td>
                  </tr>`)
                .join('')}
            </tbody>
          </table>
        </div>`;
    }
  }

  function reportClassFileSuffix() {
    return ui.reportClass === 'all' ? 'Tat_ca_cac_lop' : 'Lop_' + ui.reportClass;
  }

  function reportClassTitleLabel() {
    return ui.reportClass === 'all' ? 'TẤT CẢ CÁC LỚP' : `LỚP ${ui.reportClass}`;
  }

  function exportClassTheoryExcel() {
    const today = Store.getToday();
    const students = getReportStudents();
    const headers = ['STT', 'ID đăng nhập', 'Họ và tên', 'Lớp', 'Học Lý thuyết hôm nay', 'Số bài đã học', 'Tổng lượt xem', 'Các bài Lý thuyết đã xem', 'Lần học gần nhất'];
    const rows = students.map((s) => {
      const snap = getStudentReportSnapshot(s);
      return [
        s.stt || '01',
        s.accountId,
        s.name,
        s.className,
        snap.theoryTodayCount > 0 ? 'Đã vào học' : 'Chưa học hôm nay',
        snap.uniqueLessonTitles.length,
        snap.totalTheoryViews,
        snap.uniqueLessonTitles.length ? snap.uniqueLessonTitles.join('; ') : 'Chưa có',
        snap.latestTheory ? `${formatDateVN(snap.latestTheory.date)} ${snap.latestTheory.time}` : '—'
      ];
    });
    exportExcelFile(
      `Bao_cao_Ly_thuyet_${reportClassFileSuffix()}_${today}.xls`,
      `BÁO CÁO HỌC SINH VÀO HỌC LÝ THUYẾT — ${reportClassTitleLabel()} (${formatDateVN(today)})`,
      headers,
      rows
    );
  }

  function exportClassAttendanceExcel() {
    const today = Store.getToday();
    const students = getReportStudents();
    const headers = ['STT', 'ID đăng nhập', 'Họ và tên', 'Lớp', 'Giữ chuỗi hôm nay', 'Giờ đăng nhập', 'Chuỗi Streak', 'Tổng ngày giữ chuỗi', 'Điểm giữ chuỗi'];
    const rows = students.map((s) => {
      const snap = getStudentReportSnapshot(s);
      return [
        s.stt || '01',
        s.accountId,
        s.name,
        s.className,
        snap.checkedToday ? 'Đã giữ chuỗi' : 'Chưa đăng nhập',
        snap.checkinTime,
        snap.streak + ' ngày',
        snap.totalAttendDays + ' ngày',
        s.attendancePoints
      ];
    });
    exportExcelFile(
      `Bao_cao_Giu_chuoi_${reportClassFileSuffix()}_${today}.xls`,
      `BÁO CÁO ĐĂNG NHẬP GIỮ CHUỖI — ${reportClassTitleLabel()} (${formatDateVN(today)})`,
      headers,
      rows
    );
  }

  function exportClassExamsExcel() {
    const today = Store.getToday();
    const students = getReportStudents();
    const headers = ['STT', 'ID đăng nhập', 'Họ và tên', 'Lớp', 'Tổng bài KT đã làm', 'Điểm cao nhất', 'Điểm trung bình', 'Bài kiểm tra gần nhất', 'Điểm bài gần nhất', 'Phạm quy thi 35 phút'];
    const rows = students.map((s) => {
      const snap = getStudentReportSnapshot(s);
      return [
        s.stt || '01',
        s.accountId,
        s.name,
        s.className,
        Math.max(s.completedCount, snap.examList.length),
        s.bestLessonScore || 0,
        s.avgScore,
        snap.latestExam ? `${snap.latestExam.examTitle} (${formatDateVN(snap.latestExam.date)})` : 'Chưa có',
        snap.latestExam ? snap.latestExam.score : '—',
        snap.totalVioCount > 0 ? `${snap.totalVioCount} lần phạm quy` : 'Không vi phạm'
      ];
    });
    exportExcelFile(
      `Bao_cao_Kiem_tra_${reportClassFileSuffix()}_${today}.xls`,
      `BÁO CÁO LÀM BÀI KIỂM TRA — ${reportClassTitleLabel()} (${formatDateVN(today)})`,
      headers,
      rows
    );
  }

  function exportClassCombinedExcel() {
    const today = Store.getToday();
    const students = getReportStudents();
    const headers = ['STT', 'ID đăng nhập', 'Họ và tên', 'Lớp', 'Học Lý thuyết (số bài)', 'Giữ chuỗi hôm nay', 'Chuỗi Streak', 'Bài KT đã làm', 'Điểm TB', 'Phạm quy thi'];
    const rows = students.map((s) => {
      const snap = getStudentReportSnapshot(s);
      return [
        s.stt || '01',
        s.accountId,
        s.name,
        s.className,
        `${snap.uniqueLessonTitles.length} bài (${snap.theoryTodayCount > 0 ? 'Có học hôm nay' : 'Chưa học hôm nay'})`,
        snap.checkedToday ? `Đã giữ chuỗi (${snap.checkinTime})` : 'Chưa đăng nhập',
        snap.streak + ' ngày',
        Math.max(s.completedCount, snap.examList.length),
        s.avgScore,
        snap.totalVioCount > 0 ? `${snap.totalVioCount} lần` : '0'
      ];
    });
    exportExcelFile(
      `Bao_cao_Tong_hop_${reportClassFileSuffix()}_${today}.xls`,
      `BÁO CÁO TỔNG HỢP HỌC TẬP — ${reportClassTitleLabel()} (${formatDateVN(today)})`,
      headers,
      rows
    );
  }

  function exportMissingExcel() {
    const today = Store.getToday();
    const missing = getMissingRows();
    const headers = ['ID', 'Họ và tên', 'Lớp', 'Bài tập chưa làm', 'Hạn chót', 'Trạng thái'];
    const rows = missing.map((r) => [r.student.accountId, r.student.name, r.student.className, r.assignment.title, formatDateVN(r.assignment.deadline), r.overdue ? 'Quá hạn' : 'Chưa hoàn thành']);
    exportExcelFile(`DS_Chua_lam_bai_${today}.xls`, `DANH SÁCH HỌC SINH CHƯA HOÀN THÀNH (${formatDateVN(today)})`, headers, rows);
  }

  function exportViolationsExcel() {
    Store.reloadFromStorage();
    const today = Store.getToday();
    const list = Store.getState().examViolations || [];
    const headers = ['ID', 'Họ và tên', 'Lớp', 'Thiết bị / HĐH', 'Đề thi', 'Ngày', 'Số lần phạm quy', 'Chi tiết nhật ký', 'Điểm gốc', 'Điểm bị trừ', 'Điểm sau trừ', 'Trạng thái'];
    const rows = list.map((v) => [
      v.accountId,
      v.studentName,
      v.className,
      v.deviceInfo || '—',
      v.examTitle,
      formatDateVN(v.date),
      v.count + ' lần' + (v.autoLocked ? ' (Tự khóa bài)' : ''),
      (v.events || []).map((ev) => `${ev.time}: ${ev.reason}`).join(' | '),
      v.examScore ?? 'Chưa nộp',
      v.deductedPoints ? '-' + v.deductedPoints : '0',
      v.finalScore ?? (v.examScore ?? '—'),
      v.status === 'penalized' ? 'Đã trừ điểm' : v.status === 'dismissed' ? 'Bỏ qua' : 'Chờ xử lí'
    ]);
    exportExcelFile(`DS_Pham_quy_thi_${today}.xls`, `BIÊN BẢN HỌC SINH PHẠM QUY KHI THI (${formatDateVN(today)})`, headers, rows);
  }

  // ==================== MASTER VIEW RENDERER ====================
  function renderCurrentView() {
    if (ui.route === 'home') renderHome();
    else if (ui.route === 'ly-thuyet') {
      if (Store.getState().role === 'student') Store.markDailyActivity('studiedTheory');
      renderTheory();
    } else if (ui.route === 'de-thi') {
      renderFullExamPage();
    } else if (ui.route === 'trac-nghiem') {
      renderTeacherExamsBanner();
      populateMcqTopics();
      if (!ui.mcqList.length) startMcqSession(false);
      else renderMcqWorkspace();
      renderMcqAnalytics();
    } else if (ui.route === 'dung-sai') {
      ui.tfStartTime = Date.now();
      renderTrueFalse();
    } else if (ui.route === 'tra-loi-ngan') {
      ui.saStartTime = Date.now();
      renderShortAnswer();
    } else if (ui.route === 'kho-hinh-anh') {
      if (Store.getState().role === 'student') Store.markDailyActivity('exploredAtlat');
      switchMediaSub(ui.mediaSub);
    } else if (ui.route === 'hoc-sinh' || ui.route === 'thi-dua') renderStudentHub();
    else if (ui.route === 'giao-vien') renderTeacher();
  }

  // ==================== SECTION X: 14 CHỨC NĂNG TẠO SỰ KHÁC BIỆT ====================
  const xState = {
    countdownTimerId: null,
    daily10Active: false,
    daily10Submitted: false,
    daily10List: [],
    daily10Answers: {},
    daily10StartMs: 0,
    arenaActive: false,
    arenaFinished: false,
    arenaTimerId: null,
    arenaTimeLeft: 90,
    arenaList: [],
    arenaIndex: 0,
    arenaMyScore: 0,
    arenaRivalScore: 0,
    arenaRival: null,
    arenaLog: [],
    fcGrade: '12',
    fcIndex: 0,
    fcFlipped: false,
    fcDeck: [],
    fcKnownIds: new Set(JSON.parse(localStorage.getItem('geo_fc_known_v1') || '[]')),
    favRevealId: null
  };

  function xShuffle(arr) {
    const out = [...(arr || [])];
    for (let i = out.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [out[i], out[j]] = [out[j], out[i]];
    }
    return out;
  }

  function saveFlashcardKnown() {
    try {
      localStorage.setItem('geo_fc_known_v1', JSON.stringify([...xState.fcKnownIds]));
    } catch (_) {}
  }

  // 1. ĐẾM NGƯỢC ĐẾN KÌ THI TN THPT
  function renderExamCountdown() {
    const el = $('#examCountdownStrip');
    if (!el) return;
    const st = Store.getState();
    const targetIso = (st.v2Settings && st.v2Settings.examTargetDate) || '2027-06-26';
    const targetMs = new Date(`${targetIso}T07:30:00+07:00`).getTime();

    const today = (window.GeoV2Core && window.GeoV2Core.getVietnamDate()) || Store.getToday();
    const cur = Store.getCurrentStudent();
    const d10Done = !!(cur && st.daily10Done && st.daily10Done[`${cur.id}:${today}`]);

    el.innerHTML = `
      <div class="ecd-left">
        <span class="ecd-eyebrow">⏳ ĐẾM NGƯỢC KÌ THI TỐT NGHIỆP THPT</span>
        <h3>Mục tiêu ${formatDateVN(targetIso)} · Mỗi ngày tiến bộ 1%</h3>
        <div class="ecd-quick-links">
          <button type="button" class="ecd-cta-btn is-primary" id="ecdGoDaily10Btn">${d10Done ? '✅ Đã xong 10 câu hôm nay' : '🔟 Làm 10 câu Địa lí hôm nay'}</button>
          <button type="button" class="ecd-cta-btn is-arena" id="ecdGoArenaBtn">⚔️ Đấu trường Địa lí</button>
        </div>
      </div>
      <div class="ecd-clock" aria-label="Đồng hồ đếm ngược">
        <div class="ecd-unit"><strong id="ecdDays">--</strong><span>Ngày</span></div>
        <div class="ecd-unit"><strong id="ecdHours">--</strong><span>Giờ</span></div>
        <div class="ecd-unit"><strong id="ecdMins">--</strong><span>Phút</span></div>
        <div class="ecd-unit is-sec"><strong id="ecdSecs">--</strong><span>Giây</span></div>
      </div>`;

    const tick = () => {
      const diff = Math.max(0, targetMs - Date.now());
      const days = Math.floor(diff / 86400000);
      const hours = Math.floor((diff % 86400000) / 3600000);
      const mins = Math.floor((diff % 3600000) / 60000);
      const secs = Math.floor((diff % 60000) / 1000);
      const dEl = $('#ecdDays');
      if (!dEl) return;
      dEl.textContent = String(days).padStart(2, '0');
      $('#ecdHours').textContent = String(hours).padStart(2, '0');
      $('#ecdMins').textContent = String(mins).padStart(2, '0');
      $('#ecdSecs').textContent = String(secs).padStart(2, '0');
    };
    tick();
    if (xState.countdownTimerId) clearInterval(xState.countdownTimerId);
    xState.countdownTimerId = setInterval(tick, 1000);

    $('#ecdGoDaily10Btn', el)?.addEventListener('click', () => {
      handleNavAction('td-challenges');
      setTimeout(() => {
        const box = $('#thiDuaXHub');
        if (box) box.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 120);
    });
    $('#ecdGoArenaBtn', el)?.addEventListener('click', () => {
      handleNavAction('td-challenges');
      setTimeout(() => {
        const box = $('#geoArenaCard');
        if (box) box.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 120);
    });
  }

  // 2 + 3 + 4. MỖI NGÀY 10 CÂU · THỬ THÁCH 7 NGÀY · ĐẤU TRƯỜNG ĐỊA LÍ
  function renderThiDuaXHub(cur) {
    const wrap = $('#thiDuaXHub');
    if (!wrap || !cur) return;
    const st = Store.getState();
    if (window.GeoV2Core) window.GeoV2Core.ensureV2State(st);
    const today = (window.GeoV2Core && window.GeoV2Core.getVietnamDate()) || Store.getToday();
    const d10Key = `${cur.id}:${today}`;
    const d10Record = (st.daily10Done && st.daily10Done[d10Key]) || null;
    const streak = Store.calcStreak(cur.attendanceDates);
    const streakMod = Math.min(7, streak);

    // 7-day challenge visual tiles
    const dayTilesHtml = Array.from({ length: 7 }, (_, i) => {
      const dayNum = i + 1;
      const done = dayNum <= streakMod;
      const isNext = dayNum === streakMod + 1;
      return `
        <div class="c7-tile ${done ? 'is-done' : isNext ? 'is-next' : ''}">
          <span class="c7-day">Ngày ${dayNum}</span>
          <strong class="c7-ico">${done ? '🔥' : dayNum === 7 ? '🏆' : '☆'}</strong>
          <small>${done ? 'Đạt' : dayNum === 7 ? '+50 XP' : 'Chờ'}</small>
        </div>`;
    }).join('');

    // Daily 10 workspace HTML
    const letters = ['A', 'B', 'C', 'D'];
    let daily10Inner = '';
    if (xState.daily10Active && xState.daily10List.length) {
      const answered = Object.keys(xState.daily10Answers).length;
      daily10Inner = `
        <div class="d10-quiz-shell">
          <div class="d10-quiz-bar">
            <strong>🔟 Bộ 10 câu Địa lí ngày ${formatDateVN(today)}</strong>
            <span>Đã chọn: <strong>${answered}/${xState.daily10List.length}</strong></span>
          </div>
          <div class="d10-q-list">
            ${xState.daily10List
              .map((q, qi) => {
                const pick = xState.daily10Answers[q.id];
                return `
                  <div class="d10-q-item">
                    ${renderRichQuestionTextAndMedia(q, q.stem, { stemTag: 'div', stemClass: 'd10-q-stem', prefixHtml: `<strong>Câu ${qi + 1}:</strong> `, compact: true })}
                    <div class="d10-opts">
                      ${(q.options || [])
                        .map((opt, oi) => {
                          let cls = '';
                          if (xState.daily10Submitted) {
                            if (oi === q.answer) cls = 'is-correct';
                            else if (pick === oi) cls = 'is-wrong';
                          } else if (pick === oi) cls = 'is-selected';
                          return `<button type="button" class="d10-opt-btn ${cls}" data-d10-qid="${esc(q.id)}" data-d10-oi="${oi}" ${xState.daily10Submitted ? 'disabled' : ''}><b>${letters[oi]}</b> ${esc(opt)}</button>`;
                        })
                        .join('')}
                    </div>
                    ${xState.daily10Submitted ? `<div class="small muted" style="margin-top:6px;">💡 ${esc(q.explanation || 'Xem lại kiến thức bài học.')}</div>` : ''}
                  </div>`;
              })
              .join('')}
          </div>
          <div class="btn-row" style="margin-top:12px;">
            ${
              !xState.daily10Submitted
                ? `<button type="button" class="btn btn-primary btn-sm" id="submitDaily10Btn">✔ Nộp 10 câu &amp; Nhận XP</button>
                   <button type="button" class="btn btn-outline btn-sm" id="cancelDaily10Btn">Thu gọn</button>`
                : `<button type="button" class="btn btn-outline btn-sm" id="closeDaily10Btn">Đóng bảng 10 câu</button>`
            }
          </div>
        </div>`;
    }

    // Class vs Class Arena Standings
    const classes = Store.getUniqueClasses();
    const classArenaPts = {};
    classes.forEach((c) => (classArenaPts[c] = { wins: 0, pts: 0, matches: 0 }));
    (st.arenaMatches || []).forEach((m) => {
      if (classArenaPts[m.className]) {
        classArenaPts[m.className].matches += 1;
        classArenaPts[m.className].pts += Number(m.myScore || 0);
        if (m.result === 'win') classArenaPts[m.className].wins += 1;
      }
    });
    const arenaClassRanking = classes
      .map((c) => ({ className: c, ...classArenaPts[c] }))
      .sort((a, b) => b.pts - a.pts || b.wins - a.wins);

    let arenaBodyHtml = '';
    if (xState.arenaActive && xState.arenaList.length) {
      const q = xState.arenaList[xState.arenaIndex];
      const rival = xState.arenaRival || { name: 'Đối thủ Địa lí', className: '12A16' };
      const myPct = Math.min(100, Math.round((xState.arenaMyScore / 100) * 100));
      const rvPct = Math.min(100, Math.round((xState.arenaRivalScore / 100) * 100));
      arenaBodyHtml = `
        <div class="arena-live-stage">
          <div class="arena-scoreboard">
            <div class="arena-player is-me">
              <span class="arena-tag">BẠN · ${esc(cur.className)}</span>
              <strong>${esc(cur.name)}</strong>
              <div class="arena-score-num">${xState.arenaMyScore} đ</div>
              <div class="progress-track"><div class="progress-fill high" style="width:${myPct}%"></div></div>
            </div>
            <div class="arena-center-clock">
              <span class="arena-vs-pill">VS</span>
              <strong id="arenaTimerTxt">⏱ ${xState.arenaTimeLeft}s</strong>
              <small>Câu ${Math.min(xState.arenaIndex + 1, xState.arenaList.length)}/${xState.arenaList.length}</small>
            </div>
            <div class="arena-player is-rival">
              <span class="arena-tag">ĐỐI THỦ · ${esc(rival.className)}</span>
              <strong>${esc(rival.name)}</strong>
              <div class="arena-score-num">${xState.arenaRivalScore} đ</div>
              <div class="progress-track"><div class="progress-fill mid" style="width:${rvPct}%"></div></div>
            </div>
          </div>
          ${
            !xState.arenaFinished && q
              ? `<div class="arena-q-card">
                  <div class="arena-q-meta">
                    <span class="pill-soft ${gradePillClass(q.grade)}">Địa ${esc(q.grade)} · ${esc(q.topic)}</span>
                    <span class="small muted">Trả lời đúng +10 điểm tốc độ</span>
                  </div>
                  ${renderRichQuestionTextAndMedia(q, q.stem, { stemClass: 'arena-q-stem', compact: true })}
                  <div class="arena-opts-grid">
                    ${(q.options || [])
                      .map((opt, oi) => `<button type="button" class="arena-opt-btn" data-arena-oi="${oi}"><b>${letters[oi]}</b> ${esc(opt)}</button>`)
                      .join('')}
                  </div>
                </div>`
              : `<div class="arena-result-box">
                  <h4>${xState.arenaMyScore > xState.arenaRivalScore ? '🏆 CHIẾN THẮNG ĐẤU TRƯỜNG!' : xState.arenaMyScore === xState.arenaRivalScore ? '🤝 TRẬN ĐẤU HÒA KỊCH TÍNH!' : '💪 NỖ LỰC ĐÁNG KHEN — THỬ LẠI ĐỂ PHỤC THÙ!'}</h4>
                  <p>Tỉ số chung cuộc: <strong>${esc(cur.name)} (${xState.arenaMyScore}đ)</strong> — <strong>${esc(rival.name)} (${xState.arenaRivalScore}đ)</strong> · Đã cộng điểm vào BXH Đấu trường Lớp ${esc(cur.className)}!</p>
                  <div class="btn-row" style="justify-content:center;">
                    <button type="button" class="btn btn-orange btn-sm" id="rematchArenaBtn">⚔️ Đấu trận mới</button>
                    <button type="button" class="btn btn-outline btn-sm" id="exitArenaBtn">Quay lại sảnh</button>
                  </div>
                </div>`
          }
        </div>`;
    } else {
      arenaBodyHtml = `
        <div class="arena-lobby-grid">
          <div class="arena-lobby-left">
            <p class="muted small" style="margin-bottom:10px;">Thách đấu tốc độ <strong>90 giây · 10 câu Địa lí</strong> với bạn học lớp khác để mang điểm vinh quang về cho <strong>Lớp ${esc(cur.className)}</strong>!</p>
            <div class="btn-row">
              <button type="button" class="btn btn-orange" id="startArenaMatchBtn">⚔️ Bắt đầu Trận Đấu Trường (90s)</button>
            </div>
          </div>
          <div class="arena-class-board">
            <strong style="font-size:0.84rem;display:block;margin-bottom:6px;">🏫 Xếp hạng Đấu trường giữa các lớp</strong>
            <div class="arena-class-pills">
              ${arenaClassRanking
                .map(
                  (c, idx) => `
                  <div class="arena-cls-row">
                    <span><strong>#${idx + 1}</strong> Lớp ${esc(c.className)}</span>
                    <span><strong>${c.pts} đ</strong> <small class="muted">(${c.wins} thắng / ${c.matches} trận)</small></span>
                  </div>`
                )
                .join('')}
            </div>
          </div>
        </div>`;
    }

    wrap.innerHTML = `
      <div class="td-xhub-top">
        <!-- A. Mỗi ngày 10 câu Địa lí -->
        <article class="card xhub-card is-d10">
          <div class="card-head wrap-head">
            <div>
              <span class="sa-flib-eyebrow">🔟 THÓI QUEN HẰNG NGÀY</span>
              <h3>Mỗi ngày 10 câu Địa lí</h3>
            </div>
            ${d10Record ? `<span class="pill-soft grade-pill-10">✓ Đã đạt ${d10Record.score}đ hôm nay</span>` : '<span class="pill-soft grade-pill-12">+20 XP · Điểm danh</span>'}
          </div>
          <p class="muted small">Bộ 10 câu trắc nghiệm chọn lọc tự động đổi mới mỗi ngày. Hoàn thành để tự động <strong>điểm danh thực chất (+5 XP)</strong> và lưu câu sai vào Sổ tay.</p>
          ${
            !xState.daily10Active
              ? `<div class="btn-row" style="margin-top:10px;">
                   <button type="button" class="btn btn-primary btn-sm" id="startDaily10Btn">${d10Record ? '🔁 Luyện lại 10 câu hôm nay' : '🚀 Bắt đầu 10 câu hôm nay'}</button>
                 </div>`
              : ''
          }
          ${daily10Inner}
        </article>

        <!-- B. Thử thách 7 ngày -->
        <article class="card xhub-card is-c7">
          <div class="card-head wrap-head">
            <div>
              <span class="sa-flib-eyebrow">🔥 ĐỘNG LỰC DUY TRÌ CHUỖI</span>
              <h3>Thử thách 7 ngày liên tiếp</h3>
            </div>
            <span class="streak-badge">🔥 ${streakMod} / 7 ngày</span>
          </div>
          <p class="muted small">Học đều đặn 7 ngày thực chất để nhận thưởng <strong>+50 XP ngoài trần</strong> và mở khóa huy hiệu <strong>🔥 Chiến binh chuyên cần</strong>.</p>
          <div class="c7-grid">${dayTilesHtml}</div>
          <div class="progress-track" style="margin-top:10px;"><div class="progress-fill high" style="width:${Math.round((streakMod / 7) * 100)}%"></div></div>
        </article>
      </div>

      <!-- C. Đấu trường Địa lí -->
      <article class="card xhub-card is-arena" id="geoArenaCard" style="margin-top:16px;margin-bottom:16px;">
        <div class="card-head wrap-head">
          <div>
            <span class="sa-flib-eyebrow">⚔️ THI ĐẤU KIẾN THỨC HỌC SINH &amp; GIỮA CÁC LỚP</span>
            <h3>Đấu trường Địa lí 90 giây</h3>
          </div>
          <span class="pill-soft" style="background:#fef3c7;color:#92400e;">${(st.arenaMatches || []).length} trận đã đấu</span>
        </div>
        ${arenaBodyHtml}
      </article>`;

    // Bind Daily 10 events
    $('#startDaily10Btn', wrap)?.addEventListener('click', () => {
      const pool = getAllMcqQuestions();
      xState.daily10List = window.GeoV2Core && window.GeoV2Core.pickDaily10Questions
        ? window.GeoV2Core.pickDaily10Questions(pool, today)
        : pool.slice(0, 10);
      xState.daily10Answers = {};
      xState.daily10Submitted = false;
      xState.daily10Active = true;
      xState.daily10StartMs = Date.now();
      renderThiDuaXHub(cur);
    });
    $('#cancelDaily10Btn', wrap)?.addEventListener('click', () => {
      xState.daily10Active = false;
      renderThiDuaXHub(cur);
    });
    $('#closeDaily10Btn', wrap)?.addEventListener('click', () => {
      xState.daily10Active = false;
      renderThiDuaXHub(cur);
    });
    $$('[data-d10-qid]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        if (xState.daily10Submitted) return;
        xState.daily10Answers[btn.dataset.d10Qid] = Number(btn.dataset.d10Oi);
        renderThiDuaXHub(cur);
      });
    });
    $('#submitDaily10Btn', wrap)?.addEventListener('click', () => {
      xState.daily10Submitted = true;
      const total = Math.max(1, xState.daily10List.length);
      let correct = 0;
      const wrongItems = [];
      xState.daily10List.forEach((q) => {
        const pick = xState.daily10Answers[q.id];
        if (pick === q.answer) correct++;
        else {
          wrongItems.push({
            questionId: q.id,
            prompt: q.stem,
            topic: q.topic || 'Địa lí THPT',
            grade: q.grade || '12',
            options: q.options || [],
            answer: q.answer,
            studentAnswer: pick !== undefined ? letters[pick] : '(Bỏ trống)',
            correctAnswer: letters[q.answer] || '',
            explanation: q.explanation || ''
          });
        }
      });
      const score = Number(((correct / total) * 10).toFixed(2));
      const elapsedSec = Math.max(5, Math.round((Date.now() - (xState.daily10StartMs || Date.now())) / 1000));
      Store.recordPracticeResult({
        type: 'trac-nghiem',
        score,
        correctCount: correct,
        total,
        durationSec: elapsedSec,
        wrongItems,
        title: `Mỗi ngày 10 câu Địa lí (${formatDateVN(today)})`
      });
      if (!st.daily10Done) st.daily10Done = {};
      st.daily10Done[d10Key] = { score, correct, total, date: today };
      Store.save();
      toast(`🎉 Hoàn thành 10 câu hôm nay: ${correct}/${total} câu (${score}đ) — Đã điểm danh & cộng XP!`, 'success');
      renderStudentHub();
    });

    // Bind Arena events
    const launchArena = () => {
      if (xState.arenaTimerId) clearInterval(xState.arenaTimerId);
      const pool = xShuffle(getAllMcqQuestions()).slice(0, 10);
      const rivals = (st.students || []).filter((s) => s.id !== cur.id && s.className !== cur.className);
      const rival = rivals.length ? rivals[Math.floor(Math.random() * rivals.length)] : { name: 'Đối thủ Địa lí', className: '12A16' };
      xState.arenaList = pool;
      xState.arenaIndex = 0;
      xState.arenaMyScore = 0;
      xState.arenaRivalScore = 0;
      xState.arenaRival = rival;
      xState.arenaTimeLeft = 90;
      xState.arenaActive = true;
      xState.arenaFinished = false;
      xState.arenaTimerId = setInterval(() => {
        xState.arenaTimeLeft = Math.max(0, xState.arenaTimeLeft - 1);
        const clk = $('#arenaTimerTxt');
        if (clk) clk.textContent = `⏱ ${xState.arenaTimeLeft}s`;
        if (xState.arenaTimeLeft <= 0) finishArenaMatch(cur);
      }, 1000);
      renderThiDuaXHub(cur);
    };

    const finishArenaMatch = (student) => {
      if (xState.arenaTimerId) {
        clearInterval(xState.arenaTimerId);
        xState.arenaTimerId = null;
      }
      if (xState.arenaFinished) return;
      xState.arenaFinished = true;
      const resType = xState.arenaMyScore > xState.arenaRivalScore ? 'win' : xState.arenaMyScore === xState.arenaRivalScore ? 'draw' : 'loss';
      if (!st.arenaMatches) st.arenaMatches = [];
      st.arenaMatches.unshift({
        id: 'ar-' + Date.now(),
        studentId: student.id,
        studentName: student.name,
        className: student.className,
        rivalName: xState.arenaRival ? xState.arenaRival.name : 'Đối thủ',
        rivalClass: xState.arenaRival ? xState.arenaRival.className : '',
        myScore: xState.arenaMyScore,
        rivalScore: xState.arenaRivalScore,
        result: resType,
        date: today
      });
      if (st.arenaMatches.length > 80) st.arenaMatches.length = 80;
      const score10 = Number((xState.arenaMyScore / 10).toFixed(2));
      Store.recordPracticeResult({
        type: 'trac-nghiem',
        score: score10,
        correctCount: Math.round(xState.arenaMyScore / 10),
        total: Math.max(1, xState.arenaList.length),
        durationSec: 90 - xState.arenaTimeLeft,
        title: `Đấu trường Địa lí vs ${xState.arenaRival ? xState.arenaRival.name : 'Đối thủ'}`
      });
      Store.save();
      renderThiDuaXHub(student);
    };

    $('#startArenaMatchBtn', wrap)?.addEventListener('click', launchArena);
    $('#rematchArenaBtn', wrap)?.addEventListener('click', launchArena);
    $('#exitArenaBtn', wrap)?.addEventListener('click', () => {
      if (xState.arenaTimerId) clearInterval(xState.arenaTimerId);
      xState.arenaActive = false;
      xState.arenaFinished = false;
      renderThiDuaXHub(cur);
    });
    $$('[data-arena-oi]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        if (xState.arenaFinished) return;
        const q = xState.arenaList[xState.arenaIndex];
        if (!q) return;
        const pick = Number(btn.dataset.arenaOi);
        if (pick === q.answer) xState.arenaMyScore += 10;
        // Rival answers deterministically ~65% accuracy
        if (Math.random() < 0.65) xState.arenaRivalScore += 10;
        xState.arenaIndex += 1;
        if (xState.arenaIndex >= xState.arenaList.length) {
          finishArenaMatch(cur);
        } else {
          renderThiDuaXHub(cur);
        }
      });
    });
  }

  // 5. FLASHCARD THÔNG MINH 3D (TỰ ĐỘNG TỪ LÝ THUYẾT 10-11-12)
  function buildFlashcardsForGrade(grade) {
    const lessons = getAllTheoryLessons().filter((l) => grade === 'all' || String(l.grade) === String(grade));
    const cards = [];
    lessons.forEach((l) => {
      cards.push({
        id: `fc-${l.id}-sum`,
        grade: l.grade,
        topic: l.topic || `Địa lí ${l.grade}`,
        front: `Trọng tâm: ${l.title}`,
        back: l.summary || (l.sections && l.sections[0] && l.sections[0].bullets && l.sections[0].bullets.slice(0, 2).join(' • ')) || 'Xem chi tiết trong bài học.'
      });
      (l.sections || []).slice(0, 3).forEach((sec, si) => {
        const bullets = Array.isArray(sec.bullets) ? sec.bullets : [];
        if (bullets.length) {
          cards.push({
            id: `fc-${l.id}-s${si}`,
            grade: l.grade,
            topic: l.title,
            front: sec.heading || `Ý chính ${si + 1}`,
            back: bullets.slice(0, 3).join('\n• ')
          });
        }
      });
    });
    return cards;
  }

  function renderSmartFlashcards() {
    const el = $('#smartFlashcardSection');
    if (el) {
      el.innerHTML = '';
      el.style.display = 'none';
    }
    return;
    if (!xState.fcDeck.length || xState.fcDeckGrade !== xState.fcGrade) {
      xState.fcDeck = buildFlashcardsForGrade(xState.fcGrade);
      xState.fcDeckGrade = xState.fcGrade;
      xState.fcIndex = 0;
      xState.fcFlipped = false;
    }
    const deck = xState.fcDeck;
    const total = deck.length;
    const knownCount = deck.filter((c) => xState.fcKnownIds.has(c.id)).length;
    const card = deck[xState.fcIndex] || null;
    const pct = total ? Math.round((knownCount / total) * 100) : 0;

    el.innerHTML = `
      <div class="card-head wrap-head">
        <div>
          <span class="sa-flib-eyebrow">🃏 GHI NHỚ SIÊU TỐC BẰNG THẺ LẬT 3D</span>
          <h3>Flashcard Thông minh Địa lí 10 · 11 · 12</h3>
          <p class="muted small">Bấm trực tiếp vào thẻ để lật mặt sau xem ý cốt lõi, sau đó đánh dấu <strong>Đã nhớ</strong> hoặc <strong>Xem lại</strong>.</p>
        </div>
        <div class="mode-switch" id="fcGradeSwitch">
          <button type="button" class="mode-btn ${xState.fcGrade === '12' ? 'active' : ''}" data-fc-grade="12">Địa 12</button>
          <button type="button" class="mode-btn ${xState.fcGrade === '11' ? 'active' : ''}" data-fc-grade="11">Địa 11</button>
          <button type="button" class="mode-btn ${xState.fcGrade === '10' ? 'active' : ''}" data-fc-grade="10">Địa 10</button>
          <button type="button" class="mode-btn ${xState.fcGrade === 'all' ? 'active' : ''}" data-fc-grade="all">Tất cả</button>
        </div>
      </div>

      <div class="fc-progress-row">
        <span class="small">Đã ghi nhớ: <strong>${knownCount}/${total} thẻ (${pct}%)</strong> · Đang xem thẻ <strong>${total ? xState.fcIndex + 1 : 0}/${total}</strong></span>
        <div class="progress-track" style="max-width:260px;flex:1;"><div class="progress-fill high" style="width:${pct}%"></div></div>
      </div>

      ${
        card
          ? `<div class="fc-stage">
              <div class="fc-card-3d ${xState.fcFlipped ? 'is-flipped' : ''}" id="fcActiveCard" role="button" tabindex="0" aria-label="Bấm để lật Flashcard">
                <div class="fc-face fc-front">
                  <div class="fc-face-top">
                    <span class="pill-soft ${gradePillClass(card.grade)}">Địa ${esc(card.grade)}</span>
                    <span class="small muted">${esc(card.topic)}</span>
                    ${xState.fcKnownIds.has(card.id) ? '<span class="pill-soft grade-pill-10">✓ Đã nhớ</span>' : ''}
                  </div>
                  <div class="fc-face-body">
                    <h4>${esc(card.front)}</h4>
                    <span class="fc-tap-hint">👆 Bấm vào thẻ để lật xem đáp án ghi nhớ</span>
                  </div>
                </div>
                <div class="fc-face fc-back">
                  <div class="fc-face-top">
                    <span class="pill-soft grade-pill-10">💡 Ý CỐT LÕI CẦN NHỚ</span>
                    <span class="small" style="opacity:0.85;">${esc(card.front)}</span>
                  </div>
                  <div class="fc-face-body">
                    <p>• ${esc(card.back).replace(/\n/g, '<br/>')}</p>
                  </div>
                </div>
              </div>
            </div>
            <div class="fc-controls">
              <button type="button" class="btn btn-outline btn-sm" id="fcPrevBtn">← Thẻ trước</button>
              <button type="button" class="btn btn-outline btn-sm" id="fcFlipBtn">🔄 Lật thẻ</button>
              <button type="button" class="btn btn-primary btn-sm" id="fcMarkKnownBtn">✓ Đã nhớ thẻ này</button>
              <button type="button" class="btn btn-outline btn-sm" id="fcMarkReviewBtn">🔁 Cần xem lại</button>
              <button type="button" class="btn btn-outline btn-sm" id="fcShuffleBtn">🔀 Trộn bộ thẻ</button>
              <button type="button" class="btn btn-outline btn-sm" id="fcNextBtn">Thẻ sau →</button>
            </div>`
          : '<p class="muted small">Chưa có thẻ Flashcard cho khối này.</p>'
      }`;

    $$('[data-fc-grade]', el).forEach((b) => {
      b.addEventListener('click', () => {
        xState.fcGrade = b.dataset.fcGrade;
        renderSmartFlashcards();
      });
    });
    const flip = () => {
      xState.fcFlipped = !xState.fcFlipped;
      $('#fcActiveCard', el)?.classList.toggle('is-flipped', xState.fcFlipped);
    };
    $('#fcActiveCard', el)?.addEventListener('click', flip);
    $('#fcFlipBtn', el)?.addEventListener('click', flip);
    $('#fcPrevBtn', el)?.addEventListener('click', () => {
      xState.fcIndex = (xState.fcIndex - 1 + total) % Math.max(1, total);
      xState.fcFlipped = false;
      renderSmartFlashcards();
    });
    $('#fcNextBtn', el)?.addEventListener('click', () => {
      xState.fcIndex = (xState.fcIndex + 1) % Math.max(1, total);
      xState.fcFlipped = false;
      renderSmartFlashcards();
    });
    $('#fcMarkKnownBtn', el)?.addEventListener('click', () => {
      if (card) xState.fcKnownIds.add(card.id);
      saveFlashcardKnown();
      xState.fcIndex = (xState.fcIndex + 1) % Math.max(1, total);
      xState.fcFlipped = false;
      toast('✓ Đã đánh dấu ghi nhớ thẻ Flashcard!', 'success');
      renderSmartFlashcards();
    });
    $('#fcMarkReviewBtn', el)?.addEventListener('click', () => {
      if (card) xState.fcKnownIds.delete(card.id);
      saveFlashcardKnown();
      xState.fcIndex = (xState.fcIndex + 1) % Math.max(1, total);
      xState.fcFlipped = false;
      renderSmartFlashcards();
    });
    $('#fcShuffleBtn', el)?.addEventListener('click', () => {
      xState.fcDeck = xShuffle(xState.fcDeck);
      xState.fcIndex = 0;
      xState.fcFlipped = false;
      renderSmartFlashcards();
    });
  }

  // 6. BẢN ĐỒ HÀNH TRÌNH ÔN THI 5 CHẶNG (HỒ SƠ HỌC TẬP)
  function renderExamJourneyMap(cur) {
    const el = $('#examJourneyMapCard');
    if (!el || !cur) return;
    const st = Store.getState();
    const myLogs = (st.theoryLogs || []).filter((l) => l.studentId === cur.id);
    const allLessons = getAllTheoryLessons();
    const l1011 = allLessons.filter((l) => String(l.grade) === '10' || String(l.grade) === '11');
    const l12 = allLessons.filter((l) => String(l.grade) === '12');
    const l12Nat = l12.slice(0, Math.ceil(l12.length / 2));
    const l12Eco = l12.slice(Math.ceil(l12.length / 2));

    const pctOf = (arr) => {
      if (!arr.length) return 0;
      const done = arr.filter((l) => myLogs.some((lg) => lg.lessonId === l.id)).length;
      return Math.min(100, Math.round((done / arr.length) * 100));
    };

    const myExamCount = (st.examResultFiles || []).filter((f) => f.studentId === cur.id).length + (cur.history || []).length;
    const skillPct = Math.min(100, (cur.exploredAtlat ? 40 : 0) + ((cur.history || []).some((h) => h.type === 'tra-loi-ngan') ? 40 : 0) + (cur.attendanceDates.length > 0 ? 20 : 0));
    const mockPct = Math.min(100, myExamCount * 20);

    const stages = [
      { step: 1, title: 'Nền tảng Địa 10–11', desc: 'Đại cương & Kinh tế – XH Thế giới', pct: pctOf(l1011), action: 'theory-10', btn: 'Ôn 10–11' },
      { step: 2, title: 'Tự nhiên & Dân cư 12', desc: 'Vị trí, khí hậu, thiên nhiên, dân cư', pct: pctOf(l12Nat), action: 'theory-12', btn: 'Học phần 1' },
      { step: 3, title: 'Kinh tế & Các vùng 12', desc: 'Nông – Công – Dịch vụ & 7 vùng KT', pct: pctOf(l12Eco), action: 'theory-12', btn: 'Học phần 2' },
      { step: 4, title: 'Kĩ năng Atlat · Công thức', desc: '31 trang Atlat, Biểu đồ, 14 Công thức', pct: skillPct, action: 'media-skills', btn: 'Mở Kĩ năng' },
      { step: 5, title: 'Tổng ôn & Thi thử 18–4–6', desc: 'Thực chiến 35p & Sửa sổ lỗi sai', pct: mockPct, route: 'de-thi', btn: 'Thi thử ngay' }
    ];

    el.innerHTML = `
      <div class="card-head wrap-head">
        <div>
          <span class="sa-flib-eyebrow">🗺️ LỘ TRÌNH CHINH PHỤC KÌ THI TN THPT 2027</span>
          <h3>Bản đồ Hành trình Ôn thi (5 chặng)</h3>
        </div>
        <div class="btn-row">
          <button type="button" class="btn btn-primary btn-sm" id="hsExportParentPdfBtn">📄 Báo cáo gửi Phụ huynh (PDF)</button>
          <button type="button" class="btn btn-orange btn-sm" id="hsOpenCertBtn">🏅 Chứng nhận thành tích</button>
        </div>
      </div>
      <div class="journey-track">
        ${stages
          .map(
            (s) => `
            <div class="journey-node ${s.pct >= 80 ? 'is-done' : s.pct > 0 ? 'is-active' : ''}">
              <div class="jn-head">
                <span class="jn-num">${s.pct >= 80 ? '✓' : s.step}</span>
                <strong>${esc(s.title)}</strong>
              </div>
              <p class="small muted">${esc(s.desc)}</p>
              <div class="progress-track" style="margin:6px 0;"><div class="progress-fill ${s.pct >= 70 ? 'high' : 'mid'}" style="width:${s.pct}%"></div></div>
              <div class="jn-foot">
                <span><strong>${s.pct}%</strong></span>
                <button type="button" class="cat-mini" ${s.action ? `data-nav-action="${s.action}"` : `data-route="${s.route}"`}>${esc(s.btn)} →</button>
              </div>
            </div>`
          )
          .join('')}
      </div>`;

    $('#hsExportParentPdfBtn', el)?.addEventListener('click', () => openStudentParentPdfReport(cur));
    $('#hsOpenCertBtn', el)?.addEventListener('click', () => openCertificateModal(cur.id));
  }

  // 8. CÂU HỎI YÊU THÍCH (HỒ SƠ HỌC TẬP)
  function renderFavoriteQuestions(cur) {
    const el = $('#favoriteQuestionsCard');
    if (!el || !cur) return;
    const st = Store.getState();
    const rawFavs = (st.favoriteQuestions && st.favoriteQuestions[cur.id]) || [];
    const allMcq = getAllMcqQuestions();
    const favList = rawFavs
      .map((entry) => {
        if (typeof entry === 'string') return allMcq.find((q) => q.id === entry) || null;
        if (entry && entry.stem) return entry;
        return entry && entry.id ? allMcq.find((q) => q.id === entry.id) || entry : null;
      })
      .filter(Boolean);
    const letters = ['A', 'B', 'C', 'D'];

    el.innerHTML = `
      <div class="card-head wrap-head">
        <div>
          <h3>⭐ Bộ sưu tập Câu hỏi yêu thích &amp; Câu khó cần lưu</h3>
          <p class="muted small">Bấm nút <strong>☆ Lưu</strong> ở bất kì câu hỏi nào khi làm Trắc nghiệm hoặc Đề thi để lưu vào đây xem lại.</p>
        </div>
        <span class="pill-soft grade-pill-12">${favList.length} câu đã lưu</span>
      </div>
      ${
        !favList.length
          ? '<p class="muted small">Em chưa lưu câu hỏi yêu thích nào. Khi làm bài ở mục <strong>Trắc nghiệm</strong> hoặc <strong>Thi thử</strong>, hãy bấm <strong>☆ Lưu</strong> để lưu câu hay hoặc câu khó nhé!</p>'
          : `<div class="fav-q-list">
              ${favList
                .map((q) => {
                  const open = xState.favRevealId === q.id;
                  return `
                    <div class="fav-q-item">
                      <div class="fav-q-top">
                        <span class="pill-soft ${gradePillClass(q.grade)}">Địa ${esc(q.grade)} · ${esc(q.topic)}</span>
                        <div class="btn-row">
                          <button type="button" class="cat-mini" data-fav-reveal="${esc(q.id)}">${open ? 'Ẩn đáp án' : '👁️ Xem đáp án'}</button>
                          <button type="button" class="cat-mini" data-fav-remove="${esc(q.id)}">✕ Bỏ lưu</button>
                        </div>
                      </div>
                      ${renderRichQuestionTextAndMedia(q, q.stem, { stemClass: 'fav-q-stem', compact: true })}
                      ${
                        open
                          ? `<div class="explanation-box" style="margin-top:8px;">
                              <strong>✅ Đáp án đúng: ${letters[q.answer]}. ${esc((q.options || [])[q.answer] || '')}</strong>
                              <div class="small" style="margin-top:4px;">${esc(q.explanation || '')}</div>
                            </div>`
                          : ''
                      }
                    </div>`;
                })
                .join('')}
            </div>`
      }`;

    $$('[data-fav-reveal]', el).forEach((b) => {
      b.addEventListener('click', () => {
        xState.favRevealId = xState.favRevealId === b.dataset.favReveal ? null : b.dataset.favReveal;
        renderFavoriteQuestions(cur);
      });
    });
    $$('[data-fav-remove]', el).forEach((b) => {
      b.addEventListener('click', () => {
        if (!window.GeoV2Core) return;
        window.GeoV2Core.toggleFavoriteQuestion(st, cur.id, b.dataset.favRemove);
        Store.save();
        toast('Đã gỡ câu hỏi khỏi danh sách yêu thích.');
        renderFavoriteQuestions(cur);
      });
    });
  }

  // 9. BÁO LỖI CÂU HỎI (MODAL + HỘP THƯ GIÁO VIÊN)
  function openReportBugModal(qId, promptText) {
    const modal = $('#reportBugModal');
    if (!modal) return;
    $('#reportBugQid').value = qId || '';
    $('#reportBugPromptHidden').value = promptText || '';
    $('#reportBugQuestionPreview').textContent = promptText ? `Câu hỏi: "${promptText}"` : `Mã câu hỏi: ${qId}`;
    $('#reportBugNote').value = '';
    modal.classList.remove('hidden');
  }

  function renderTeacherQuestionReports(classList) {
    const wrap = $('#v2QuestionReportsList');
    const badge = $('#v2OpenReportsBadge');
    if (!wrap) return;
    const st = Store.getState();
    const list = st.questionReports || [];
    const openCnt = list.filter((r) => r.status !== 'resolved').length;
    if (badge) badge.textContent = `${openCnt} chờ xử lí`;

    if (!list.length) {
      wrap.innerHTML = '<p class="muted small">Chưa có phản hồi báo lỗi câu hỏi nào từ học sinh.</p>';
      return;
    }
    wrap.innerHTML = `
      <div class="v2-warn-list">
        ${list
          .slice(0, 12)
          .map(
            (r) => `
            <div class="v2-warn-row ${r.status === 'resolved' ? '' : 'sev-high'}">
              <div>
                <strong>${esc(r.reason)}</strong>
                <span class="pill-soft ${r.status === 'resolved' ? 'grade-pill-10' : 'grade-pill-12'}" style="font-size:0.7rem;padding:1px 7px;margin-left:6px;">${r.status === 'resolved' ? '✓ Đã xử lí' : 'Chờ xử lí'}</span>
                <div class="small" style="margin-top:3px;">${esc(r.prompt || r.questionId)}</div>
                <div class="small muted">HS: <strong>${esc(r.studentName)}</strong> (${esc(r.className)}) · ${formatDateVN(r.date)} ${esc(r.time || '')}${r.note ? ` · Ghi chú: "${esc(r.note)}"` : ''}</div>
              </div>
              ${
                r.status !== 'resolved'
                  ? `<button type="button" class="btn btn-primary btn-sm" data-resolve-report="${esc(r.id)}">✓ Đã xử lí</button>`
                  : ''
              }
            </div>`
          )
          .join('')}
      </div>`;

    $$('[data-resolve-report]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        if (window.GeoV2Core) {
          window.GeoV2Core.resolveQuestionReport(st, btn.dataset.resolveReport, 'Cô Trâm (GV)');
          Store.save();
          toast('✅ Đã đánh dấu xử lí báo lỗi câu hỏi!', 'success');
          renderTeacherV2Admin(classList);
        }
      });
    });
  }

  function renderTeacherParentReportPicker(classList) {
    const clsSel = $('#v2ParentReportClassSel');
    const stuSel = $('#v2ParentReportStudentSel');
    if (!clsSel || !stuSel) return;
    const st = Store.getState();
    const curCls = clsSel.value || (classList && classList[0]) || 'all';
    clsSel.innerHTML =
      `<option value="all">Tất cả các lớp</option>` +
      (classList || []).map((c) => `<option value="${esc(c)}" ${curCls === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`).join('');
    const fillStudents = () => {
      const pickedCls = clsSel.value;
      const members = (st.students || []).filter((s) => pickedCls === 'all' || s.className === pickedCls);
      stuSel.innerHTML = members
        .map((s) => `<option value="${esc(s.id)}">${esc(s.name)} (${esc(s.className)} · ${esc(s.accountId)})</option>`)
        .join('');
    };
    fillStudents();
    clsSel.onchange = fillStudents;
  }

  // 10. KHO ĐỀ THI CÁC NĂM & ĐỀ MINH HỌA CHUẨN 18–4–6
  function buildArchiveExamPreset(presetId) {
    const allMcq = getAllMcqQuestions();
    const allTf = getAllTfQuestions();
    const allSa = getAllSaQuestions();
    const pickN = (arr, n, offset = 0) => {
      if (!arr.length) return [];
      const out = [];
      for (let i = 0; i < Math.min(n, arr.length); i++) out.push(arr[(i + offset) % arr.length]);
      return out;
    };
    if (presetId === 'arch-2025-mh') {
      return {
        id: 'arch-2025-mh',
        title: 'Đề minh họa chuẩn TN THPT 2025–2026 (18–4–6)',
        grade: '12',
        part1: pickN(allMcq.filter((q) => String(q.grade) === '12').concat(allMcq), 18, 0),
        part2: pickN(allTf, 4, 0),
        part3: pickN(allSa, 6, 0)
      };
    }
    if (presetId === 'arch-2024-tn') {
      return {
        id: 'arch-2024-tn',
        title: 'Đề tổng ôn chuẩn cấu trúc TN THPT 2024–2025 (18–4–6)',
        grade: '12',
        part1: pickN(allMcq, 18, 6),
        part2: pickN(allTf, 4, 1),
        part3: pickN(allSa, 6, 2)
      };
    }
    if (presetId === 'arch-chuyende-tn') {
      const natMcq = allMcq.filter((q) => stripAccents(q.topic || '').includes('tu nhien') || stripAccents(q.topic || '').includes('dan cu'));
      return {
        id: 'arch-chuyende-tn',
        title: 'Đề chuyên đề Tự nhiên & Dân cư Việt Nam (18–4–6)',
        grade: '12',
        part1: pickN(natMcq.concat(allMcq), 18, 2),
        part2: pickN(allTf, 4, 2),
        part3: pickN(allSa, 6, 1)
      };
    }
    return {
      id: 'arch-chuyende-kt',
      title: 'Đề chuyên đề Ngành kinh tế & Các vùng Việt Nam (18–4–6)',
      grade: '12',
      part1: pickN(allMcq.slice().reverse(), 18, 3),
      part2: pickN(allTf, 4, 3),
      part3: pickN(allSa, 6, 3)
    };
  }

  function renderPastExamsArchive() {
    const el = $('#pastExamsArchiveCard');
    if (!el) return;
    const st = Store.getState();
    const isTeacher = st.role === 'teacher';
    const deletedIds = new Set(st.deletedExamIds || []);
    const allPresets = [
      { id: 'arch-2025-mh', year: '2025–2026', tag: 'Đề Minh họa', title: 'Đề minh họa chuẩn TN THPT mới (18–4–6)', desc: 'Bám sát định dạng mới 3 phần: 18 TN · 4 Đúng/Sai · 6 Trả lời ngắn.', tone: 'is-teal' },
      { id: 'arch-2024-tn', year: '2024–2025', tag: 'Tổng ôn chuẩn', title: 'Đề tổng ôn TN THPT toàn diện (18–4–6)', desc: 'Phủ đều kiến thức Tự nhiên, Dân cư, Kinh tế và kĩ năng số liệu.', tone: 'is-blue' },
      { id: 'arch-chuyende-tn', year: 'Chuyên đề 1', tag: 'Địa lí 12', title: 'Bộ đề Tự nhiên & Dân cư Việt Nam', desc: 'Luyện sâu Vị trí địa lí, Khí hậu gió mùa, Thiên nhiên phân hóa.', tone: 'is-amber' },
      { id: 'arch-chuyende-kt', year: 'Chuyên đề 2', tag: 'Địa lí 12', title: 'Bộ đề Ngành kinh tế & Các vùng KT', desc: 'Luyện sâu Nông – Công nghiệp, Dịch vụ và 7 vùng kinh tế.', tone: 'is-purple' }
    ];
    const presets = allPresets.filter((p) => !deletedIds.has(p.id));
    const hiddenArchiveIds = allPresets.filter((p) => deletedIds.has(p.id)).map((p) => p.id);

    if (!presets.length) {
      el.classList.add('hidden');
      el.innerHTML = '';
      return;
    }
    el.classList.remove('hidden');

    el.innerHTML = `
      <div class="card-head wrap-head" style="margin-bottom:12px;">
        <div class="sci-sec-title-row">
          <h3 style="margin:0;">📚 Kho đề thi chuẩn</h3>
          <span class="sci-count-pill">${presets.length} đề</span>
        </div>
        ${
          isTeacher
            ? `<div class="btn-row">
                ${hiddenArchiveIds.length ? `<button type="button" class="btn btn-outline btn-sm" id="archRestorePresetsBtn">↺ Khôi phục (${hiddenArchiveIds.length})</button>` : ''}
                <button type="button" class="btn btn-outline btn-sm" id="archUploadWordExamBtn">⬆️ Tải đề Word</button>
              </div>`
            : ''
        }
      </div>
      <div class="past-exams-grid">
        ${presets
          .map(
            (p) => `
            <article class="past-exam-tile ${p.tone}">
              <div class="pe-top">
                <span class="pe-year">${esc(p.year)}</span>
                <span class="pill-soft grade-pill-11">${esc(p.tag)}</span>
              </div>
              <h4>${esc(p.title)}</h4>
              <p class="small muted">${esc(p.desc)}</p>
              <div class="pe-actions">
                <button type="button" class="btn btn-primary btn-sm pe-launch-btn" data-launch-archive="${esc(p.id)}">Làm bài (35p)</button>
                ${isTeacher ? `<button type="button" class="btn btn-sm pe-del-btn" data-del-archive="${esc(p.id)}" data-del-archive-title="${esc(p.title)}" title="Xóa đề này">Xóa</button>` : ''}
              </div>
            </article>`
          )
          .join('')}
      </div>`;

    $$('[data-launch-archive]', el).forEach((btn) => {
      btn.addEventListener('click', () => {
        const examObj = buildArchiveExamPreset(btn.dataset.launchArchive);
        startCustomWordExam(examObj, true);
        toast(`📝 Đã nạp "${examObj.title}" — Chúc em làm bài thật tốt!`, 'success');
        $('#fullExamWorkspace')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
    });
    $$('[data-del-archive]', el).forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        handleDeleteBuiltinExam(btn.dataset.delArchive, btn.dataset.delArchiveTitle);
      });
    });
    $('#archRestorePresetsBtn', el)?.addEventListener('click', () => {
      Store.restoreDeletedExamIds(hiddenArchiveIds);
      toast(`↺ Đã khôi phục ${hiddenArchiveIds.length} đề mẫu trong Kho đề thi!`, 'success');
      renderPastExamsArchive();
    });
    $('#archUploadWordExamBtn', el)?.addEventListener('click', () => {
      ui.teacherSub = 'upload-exam';
      navigate('giao-vien');
    });
  }

  // 13. BÁO CÁO HỌC TẬP CÁ NHÂN GỬI PHỤ HUYNH (A4 PDF)
  function openStudentParentPdfReport(student) {
    const modal = $('#pdfReportModal');
    const sheet = $('#pdfReportSheet');
    if (!modal || !sheet || !student) return;
    const st = Store.getState();
    if (window.GeoV2Core) window.GeoV2Core.ensureV2State(st);
    const xpInfo = window.GeoV2Core ? window.GeoV2Core.getStudentXpSummary(st, student.id) : { totalXp: 0 };
    const rankInfo = window.GeoV2Core && window.GeoV2Core.getStudentRank ? window.GeoV2Core.getStudentRank(xpInfo.totalXp) : null;
    const streak = Store.calcStreak(student.attendanceDates || []);
    const mistakes = (st.mistakeBook && st.mistakeBook[student.id]) || [];
    const activeMistakes = mistakes.filter((m) => m.status !== 'mastered');
    const masteredMistakes = mistakes.filter((m) => m.status === 'mastered');
    const causeMap = {};
    activeMistakes.forEach((m) => {
      const r = m.reason || 'Chưa thuộc kiến thức';
      causeMap[r] = (causeMap[r] || 0) + 1;
    });
    const topCauseEntry = Object.entries(causeMap).sort((a, b) => b[1] - a[1])[0];
    const gb = (st.gradebook && st.gradebook[student.id]) || {};
    const survey = (st.studentSurveys && st.studentSurveys[student.id]) || { targetScore: (st.studentGoals && st.studentGoals[student.id]) || 8, dailyMinutes: 30, weakArea: 'Trắc nghiệm kiến thức' };
    const plan = window.GeoV2Core && window.GeoV2Core.buildPersonalizedStudyPlan ? window.GeoV2Core.buildPersonalizedStudyPlan(survey) : { title: 'Lộ trình cá nhân', steps: [] };
    const todayVN = formatDateVN(Store.getToday());

    const avg = Number(student.avgScore || 0);
    const teacherRemark =
      avg >= 8
        ? 'Em học tập rất tích cực, nắm vững kiến thức trọng tâm Địa lí THPT. Phụ huynh tiếp tục động viên em luyện đề nâng cao để bứt phá mốc 9–10 điểm.'
        : avg >= 6.5
        ? 'Em có tinh thần học tập tốt, điểm số ổn định. Cần chú trọng sửa dứt điểm các câu sai trong Sổ tay lỗi sai và luyện thêm phần Đúng – Sai, Trả lời ngắn.'
        : 'Em cần dành tối thiểu 20–30 phút mỗi ngày để ôn Lý thuyết trọng tâm và hoàn thành 10 câu Địa lí hằng ngày. Rất mong Phụ huynh phối hợp nhắc nhở em học đều đặn.';

    sheet.innerHTML = `
      <div class="pdf-doc-header">
        <div>
          <div class="pdf-school">TT GDNN – GDTX TRUNG MỸ TÂY</div>
          <div class="pdf-dept">HỆ THỐNG ÔN THI ĐỊA LÍ THPT — GEO MASTER 2027</div>
        </div>
        <div class="pdf-meta-right">
          <div>Ngày lập: <strong>${todayVN}</strong></div>
          <div>Giáo viên: <strong>Nguyễn Thị Ngọc Trâm</strong></div>
        </div>
      </div>
      <h2 class="pdf-doc-title">BÁO CÁO KẾT QUẢ HỌC TẬP CÁ NHÂN (GỬI PHỤ HUYNH)</h2>
      <div class="pdf-doc-sub">
        Học sinh: <strong>${esc(student.name)}</strong> · Lớp: <strong>${esc(student.className)}</strong> · Mã tài khoản: <strong>${esc(student.accountId)}</strong> · Cấp bậc: <strong>${esc(rankInfo ? rankInfo.current.name : 'Tân binh Địa lí')} (${xpInfo.totalXp} XP)</strong>
      </div>
      <div class="pdf-kpi-row">
        <div class="pdf-kpi"><span>Điểm trung bình</span><strong>${avg} / 10</strong></div>
        <div class="pdf-kpi"><span>Chuyên cần thực chất</span><strong>${(student.attendanceDates || []).length} ngày (Chuỗi ${streak})</strong></div>
        <div class="pdf-kpi"><span>Sổ tay lỗi sai</span><strong>${masteredMistakes.length} đã vững · ${activeMistakes.length} cần ôn</strong></div>
        <div class="pdf-kpi"><span>Mục tiêu TN THPT</span><strong>${survey.targetScore === 9.5 ? '9–10đ' : survey.targetScore + 'đ'} (${survey.dailyMinutes}p/ngày)</strong></div>
      </div>

      <h4 style="margin:12px 0 6px;font-size:13px;color:#0f4c45;">I. BẢNG ĐIỂM CHÍNH THỨC MÔN ĐỊA LÍ</h4>
      <table class="pdf-table">
        <thead><tr><th>TX1</th><th>TX2</th><th>TX3</th><th>TX4</th><th>Giữa kì</th><th>Cuối kì</th><th>Điểm cao nhất</th></tr></thead>
        <tbody>
          <tr>
            <td>${gb.tx1 !== undefined && gb.tx1 !== '' ? esc(gb.tx1) : '—'}</td>
            <td>${gb.tx2 !== undefined && gb.tx2 !== '' ? esc(gb.tx2) : '—'}</td>
            <td>${gb.tx3 !== undefined && gb.tx3 !== '' ? esc(gb.tx3) : '—'}</td>
            <td>${gb.tx4 !== undefined && gb.tx4 !== '' ? esc(gb.tx4) : '—'}</td>
            <td><strong>${gb.gk !== undefined && gb.gk !== '' ? esc(gb.gk) : '—'}</strong></td>
            <td><strong>${gb.ck !== undefined && gb.ck !== '' ? esc(gb.ck) : '—'}</strong></td>
            <td><strong>${student.bestLessonScore || 0}đ</strong></td>
          </tr>
        </tbody>
      </table>

      <h4 style="margin:14px 0 6px;font-size:13px;color:#0f4c45;">II. PHÂN TÍCH ĐIỂM YẾU &amp; LỘ TRÌNH ÔN TẬP ĐỀ XUẤT</h4>
      <div style="border:1px solid #cbd5e1;border-radius:8px;padding:10px 12px;font-size:12px;line-height:1.6;">
        <div>• <strong>Nhóm lỗi hay gặp nhất:</strong> ${topCauseEntry ? `${esc(topCauseEntry[0])} (${topCauseEntry[1]} câu đang ôn)` : 'Chưa ghi nhận lỗi sai tồn đọng.'}</div>
        <div>• <strong>Phần cần ưu tiên cải thiện:</strong> ${esc(survey.weakArea || 'Trắc nghiệm kiến thức')} — ${esc(plan.title)}</div>
        ${(plan.steps || []).map((s) => `<div style="margin-left:12px;">– ${esc(s)}</div>`).join('')}
      </div>

      <h4 style="margin:14px 0 6px;font-size:13px;color:#0f4c45;">III. NHẬN XÉT &amp; KHUYẾN NGHỊ CỦA GIÁO VIÊN</h4>
      <div style="border:1px solid #bbf7d0;background:#f0fdf4;border-radius:8px;padding:10px 12px;font-size:12px;line-height:1.6;">
        ${esc(teacherRemark)}
      </div>

      <div class="pdf-sign-row">
        <div class="pdf-sign-box">
          <strong>Ý KIẾN PHỤ HUYNH HỌC SINH</strong>
          <div style="margin-top:42px;color:#64748b;">(Kí và ghi rõ họ tên)</div>
        </div>
        <div class="pdf-sign-box">
          <div>TP. Hồ Chí Minh, ngày ${todayVN}</div>
          <strong>GIÁO VIÊN BỘ MÔN ĐỊA LÍ</strong>
          <div style="margin-top:42px;"><strong>Nguyễn Thị Ngọc Trâm</strong></div>
        </div>
      </div>`;
    modal.classList.remove('hidden');
  }

  // 14. CHỨNG NHẬN THÀNH TÍCH CUỐI THÁNG (HIGH-DPI PNG 1400×1000)
  function openCertificateModal(preferredStudentId) {
    const modal = $('#certificateModal');
    const stuSel = $('#certStudentSelect');
    const monthInp = $('#certMonthInput');
    if (!modal || !stuSel) return;
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    const targetId = preferredStudentId || (cur && cur.id) || (st.students[0] && st.students[0].id);

    stuSel.innerHTML = (st.students || [])
      .map((s) => `<option value="${esc(s.id)}" ${s.id === targetId ? 'selected' : ''}>${esc(s.name)} (${esc(s.className)})</option>`)
      .join('');
    if (monthInp && !monthInp.value.trim()) {
      const now = new Date();
      monthInp.value = `Tháng ${now.getMonth() + 1} / ${now.getFullYear()}`;
    }
    modal.classList.remove('hidden');
    renderCertificateCanvas();
  }

  function renderCertificateCanvas() {
    const canvas = $('#certificateCanvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const st = Store.getState();
    const stuId = $('#certStudentSelect')?.value;
    const student = (st.students || []).find((s) => s.id === stuId) || Store.getCurrentStudent();
    const awardTitle = $('#certAwardSelect')?.value || 'HỌC SINH XUẤT SẮC THÁNG — TOP MASTER';
    const monthText = ($('#certMonthInput')?.value || '').trim() || 'Tháng hiện tại';
    const xpInfo = student && window.GeoV2Core ? window.GeoV2Core.getStudentXpSummary(st, student.id) : { totalXp: 0 };
    const streak = student ? Store.calcStreak(student.attendanceDates || []) : 0;

    const W = 1400;
    const H = 1000;
    ctx.clearRect(0, 0, W, H);

    // 1. Warm ivory parchment gradient background
    const bg = ctx.createLinearGradient(0, 0, W, H);
    bg.addColorStop(0, '#fffdf6');
    bg.addColorStop(0.5, '#fef9e7');
    bg.addColorStop(1, '#f6efe0');
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, W, H);

    // Subtle radial golden glow in center
    const glow = ctx.createRadialGradient(W / 2, H / 2 - 40, 40, W / 2, H / 2 - 40, 560);
    glow.addColorStop(0, 'rgba(251, 191, 36, 0.14)');
    glow.addColorStop(1, 'rgba(251, 191, 36, 0)');
    ctx.fillStyle = glow;
    ctx.fillRect(0, 0, W, H);

    // 2. Outer royal emerald border + inner gold double frame
    ctx.strokeStyle = '#064e3b';
    ctx.lineWidth = 18;
    ctx.strokeRect(28, 28, W - 56, H - 56);

    ctx.strokeStyle = '#d97706';
    ctx.lineWidth = 4;
    ctx.strokeRect(48, 48, W - 96, H - 96);

    ctx.strokeStyle = '#f59e0b';
    ctx.lineWidth = 2;
    ctx.strokeRect(60, 60, W - 120, H - 120);

    // Corner gold medallions
    [[60, 60], [W - 60, 60], [60, H - 60], [W - 60, H - 60]].forEach(([cx, cy]) => {
      ctx.beginPath();
      ctx.arc(cx, cy, 14, 0, Math.PI * 2);
      ctx.fillStyle = '#064e3b';
      ctx.fill();
      ctx.strokeStyle = '#f59e0b';
      ctx.lineWidth = 3;
      ctx.stroke();
    });

    // 3. Header emblem
    ctx.textAlign = 'center';
    ctx.fillStyle = '#065f46';
    ctx.font = '700 22px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText('TRUNG TÂM GDNN – GDTX TRUNG MỸ TÂY · HỆ THỐNG ĐỊA LÍ THPT', W / 2, 128);

    // Gold pill badge GEO MASTER 2027
    ctx.fillStyle = '#064e3b';
    ctx.beginPath();
    ctx.roundRect(W / 2 - 170, 148, 340, 44, 22);
    ctx.fill();
    ctx.strokeStyle = '#f59e0b';
    ctx.lineWidth = 2;
    ctx.stroke();
    ctx.fillStyle = '#fde68a';
    ctx.font = '800 20px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText('★  GEO MASTER 2027  ★', W / 2, 177);

    // 4. Main Title
    ctx.fillStyle = '#92400e';
    ctx.font = '800 58px Georgia, "Times New Roman", serif';
    ctx.fillText('GIẤY CHỨNG NHẬN THÀNH TÍCH', W / 2, 276);

    ctx.fillStyle = '#475569';
    ctx.font = '600 24px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText('Trân trọng vinh danh và trao tặng cho học sinh', W / 2, 336);

    // 5. Recipient Name
    const studentName = student ? student.name.toUpperCase() : 'HỌC SINH ĐỊA LÍ THPT';
    ctx.fillStyle = '#064e3b';
    ctx.font = '800 62px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText(studentName, W / 2, 424);

    // Gold underline flourish
    const lineGrad = ctx.createLinearGradient(W / 2 - 340, 0, W / 2 + 340, 0);
    lineGrad.addColorStop(0, 'rgba(217,119,6,0)');
    lineGrad.addColorStop(0.5, '#d97706');
    lineGrad.addColorStop(1, 'rgba(217,119,6,0)');
    ctx.fillStyle = lineGrad;
    ctx.fillRect(W / 2 - 340, 446, 680, 4);

    // Class & ID subtitle
    ctx.fillStyle = '#334155';
    ctx.font = '700 26px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText(
      `Lớp ${student ? student.className : '12'}  ·  Mã học sinh: ${student ? student.accountId : '27xxxx'}`,
      W / 2,
      492
    );

    // 6. Honor Title Banner
    ctx.fillStyle = 'rgba(254, 243, 199, 0.9)';
    ctx.beginPath();
    ctx.roundRect(W / 2 - 470, 526, 940, 74, 16);
    ctx.fill();
    ctx.strokeStyle = '#f59e0b';
    ctx.lineWidth = 2.5;
    ctx.stroke();

    ctx.fillStyle = '#b45309';
    ctx.font = '800 30px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText(awardTitle, W / 2, 574);

    // Stats summary line
    ctx.fillStyle = '#1e293b';
    ctx.font = '600 22px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText(
      `Kì vinh danh: ${monthText}   ·   Tích lũy: ${xpInfo.totalXp} XP   ·   Chuỗi chuyên cần: ${streak} ngày   ·   ĐTB: ${student ? student.avgScore : 0}đ`,
      W / 2,
      648
    );

    // 7. Gold embossed wax seal (left-center) & Teacher signature (right)
    // Wax Seal
    const sx = 310;
    const sy = 795;
    ctx.save();
    ctx.beginPath();
    ctx.arc(sx, sy, 74, 0, Math.PI * 2);
    const sealGrad = ctx.createRadialGradient(sx - 18, sy - 18, 10, sx, sy, 74);
    sealGrad.addColorStop(0, '#fde047');
    sealGrad.addColorStop(0.55, '#f59e0b');
    sealGrad.addColorStop(1, '#b45309');
    ctx.fillStyle = sealGrad;
    ctx.fill();
    ctx.lineWidth = 4;
    ctx.strokeStyle = '#92400e';
    ctx.stroke();

    ctx.beginPath();
    ctx.arc(sx, sy, 58, 0, Math.PI * 2);
    ctx.setLineDash([6, 4]);
    ctx.strokeStyle = '#fffbeb';
    ctx.lineWidth = 2;
    ctx.stroke();
    ctx.setLineDash([]);

    ctx.fillStyle = '#78350f';
    ctx.font = '800 18px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText('GEO MASTER', sx, sy - 4);
    ctx.font = '800 22px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText('2027', sx, sy + 24);
    ctx.restore();

    // Signature block
    const rx = 1040;
    ctx.fillStyle = '#475569';
    ctx.font = 'italic 21px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText(`TP. Hồ Chí Minh, ngày ${formatDateVN(Store.getToday())}`, rx, 738);
    ctx.fillStyle = '#064e3b';
    ctx.font = '800 22px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText('GIÁO VIÊN PHỤ TRÁCH BỘ MÔN', rx, 774);
    ctx.fillStyle = '#0f766e';
    ctx.font = 'italic 700 34px Georgia, serif';
    ctx.fillText('Nguyễn Thị Ngọc Trâm', rx, 852);
    ctx.fillStyle = '#64748b';
    ctx.font = '600 18px "Be Vietnam Pro", system-ui, sans-serif';
    ctx.fillText('GV Địa lí · TT GDNN – GDTX Trung Mỹ Tây', rx, 890);
  }

  // ==================== BẢNG THEO DÕI GIÁM SÁT PHÒNG THI TRỰC TIẾP (MODULE SCOPE) ====================
  const lmState = {
    open: false,
    theme: 'light',
    simMode: false,
    examKey: 'all',
    classFilter: 'all',
    searchQuery: '',
    statusFilter: 'all', // 'all' | 'working' | 'away' | 'violation'
    soundEnabled: true,
    lastSeenVioTotal: 0,
    lastWorkingRows: [],
    lastSubmittedRows: [],
    timerId: null,
    simAnchorTs: 0,
    simCache: null
  };

  function playProctorAlertBeep() {
    if (!lmState.soundEnabled) return;
    try {
      const AudioCtx = window.AudioContext || window.webkitAudioContext;
      if (!AudioCtx) return;
      const ctx = new AudioCtx();
      [0, 0.16].forEach((offset, i) => {
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'triangle';
        osc.frequency.value = i === 0 ? 880 : 1120;
        gain.gain.setValueAtTime(0.001, ctx.currentTime + offset);
        gain.gain.exponentialRampToValueAtTime(0.11, ctx.currentTime + offset + 0.02);
        gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + offset + 0.13);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(ctx.currentTime + offset);
        osc.stop(ctx.currentTime + offset + 0.14);
      });
    } catch (_) {}
  }

  function exportLiveMonitorExcel() {
    const working = lmState.lastWorkingRows || [];
    const submitted = lmState.lastSubmittedRows || [];
    if (!working.length && !submitted.length) {
      toast('Chưa có học sinh nào trong phòng thi để xuất Excel!', 'warn');
      return;
    }
    const rows = [];
    working.forEach((r) => {
      const pct = Math.min(100, Math.round(((r.answeredCount || 0) / Math.max(1, r.totalCount || 28)) * 100));
      rows.push({
        accountId: r.accountId || '',
        name: r.studentName || '',
        cls: r.className || '',
        status: r.awaySec > 0 ? `Đang rời trang (${r.awaySec}s)` : r.fullscreenActive ? 'Đang thi Toàn màn hình' : 'Đang làm bài',
        progress: `${r.answeredCount || 0}/${r.totalCount || 28} (${pct}%)`,
        score: formatScoreTwo(r.liveScore),
        time: formatElapsedShort(r.elapsedSec),
        vio: r.violationCount || 0,
        device: r.deviceInfo || 'Chưa rõ',
        exam: r.examTitle || ''
      });
    });
    submitted.forEach((r) => {
      rows.push({
        accountId: r.accountId || '',
        name: r.studentName || '',
        cls: r.className || '',
        status: 'Đã nộp bài',
        progress: '100%',
        score: formatScoreTwo(r.score),
        time: formatElapsedShort(r.elapsedSec),
        vio: r.violationCount || 0,
        device: r.deviceInfo || 'Chưa rõ',
        exam: r.examTitle || ''
      });
    });
    const htmlRows = rows
      .map(
        (r, i) => `
      <tr>
        <td style="text-align:center;">${i + 1}</td>
        <td>'${esc(r.accountId)}</td>
        <td>${esc(r.name)}</td>
        <td style="text-align:center;">${esc(r.cls)}</td>
        <td>${esc(r.status)}</td>
        <td style="text-align:center;">${esc(r.progress)}</td>
        <td style="text-align:center;font-weight:bold;">${esc(r.score)}</td>
        <td style="text-align:center;">${esc(r.time)}</td>
        <td style="text-align:center;color:${r.vio > 0 ? '#dc2626' : '#047857'};font-weight:bold;">${r.vio}</td>
        <td>${esc(r.device)}</td>
        <td>${esc(r.exam)}</td>
      </tr>`
      )
      .join('');
    const excelDoc = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>table{border-collapse:collapse;font-family:Arial,sans-serif;font-size:12pt;}th,td{border:1px solid #94a3b8;padding:6px 8px;}th{background:#047868;color:#fff;}</style></head><body>
      <h3>BÁO CÁO GIÁM SÁT PHÒNG THI TRỰC TIẾP — GEO MASTER 2027</h3>
      <p>Thời điểm xuất: ${new Date().toLocaleString('vi-VN')} · Lớp lọc: ${esc(lmState.classFilter === 'all' ? 'Tất cả lớp' : lmState.classFilter)} · Đang làm: ${working.length} · Đã nộp: ${submitted.length}</p>
      <table><thead><tr><th>STT</th><th>Mã ID</th><th>Họ và tên</th><th>Lớp</th><th>Trạng thái</th><th>Tiến độ</th><th>Điểm</th><th>Thời gian</th><th>Số lần vi phạm</th><th>Thiết bị / HĐH</th><th>Đề thi</th></tr></thead><tbody>${htmlRows}</tbody></table>
    </body></html>`;
    const blob = new Blob(['\ufeff' + excelDoc], { type: 'application/vnd.ms-excel;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const clsSlug = lmState.classFilter === 'all' ? 'Tat_ca_lop' : `Lop_${lmState.classFilter}`;
    const examSelEl = $('#lmExamFilter');
    const selectedExamTitle =
      (examSelEl && examSelEl.selectedIndex >= 0 && examSelEl.value !== 'all' ? examSelEl.options[examSelEl.selectedIndex].textContent : '') ||
      (submitted[0] && submitted[0].examTitle) ||
      (working[0] && working[0].examTitle) ||
      'Phong_thi';
    const exSlug = stripAccents(selectedExamTitle).replace(/[^a-zA-Z0-9]+/g, '_').slice(0, 32);
    a.download = `Diem_${exSlug}_${clsSlug}_${Store.getToday()}.xls`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    toast(`📥 Đã xuất Excel (${rows.length} học sinh · ${lmState.classFilter === 'all' ? 'Tất cả lớp' : 'Lớp ' + lmState.classFilter})!`, 'success');
  }

  function openLiveMonitorPdfReport() {
    const working = lmState.lastWorkingRows || [];
    const submitted = lmState.lastSubmittedRows || [];
    if (!working.length && !submitted.length) {
      toast('Chưa có học sinh nào trong phòng thi để xuất PDF!', 'warn');
      return;
    }
    const modal = $('#pdfReportModal');
    const sheet = $('#pdfReportSheet');
    if (!modal || !sheet) return;
    const todayVN = formatDateVN(Store.getToday());
    const clsLabel = lmState.classFilter === 'all' ? 'Tất cả các lớp' : `Lớp ${lmState.classFilter}`;
    const examSelEl = $('#lmExamFilter');
    const examLabel =
      (examSelEl && examSelEl.selectedIndex >= 0 && examSelEl.value !== 'all' ? examSelEl.options[examSelEl.selectedIndex].textContent : '') ||
      (submitted[0] && submitted[0].examTitle) ||
      (working[0] && working[0].examTitle) ||
      'Bài kiểm tra Địa lí';
    const avg = submitted.length
      ? (submitted.reduce((acc, r) => acc + Number(r.score || 0), 0) / submitted.length).toFixed(2)
      : '—';
    const passCnt = submitted.filter((r) => Number(r.score || 0) >= 5).length;

    const allRows = [
      ...submitted.map((r) => ({
        accountId: r.accountId || '',
        name: r.studentName || '',
        cls: r.className || '',
        status: 'Đã nộp bài',
        score: formatScoreTwo(r.score),
        time: formatElapsedShort(r.elapsedSec),
        vio: Number(r.violationCount || 0)
      })),
      ...working.map((r) => ({
        accountId: r.accountId || '',
        name: r.studentName || '',
        cls: r.className || '',
        status: r.awaySec > 0 ? `Rời trang (${r.awaySec}s)` : 'Đang làm bài',
        score: formatScoreTwo(r.liveScore),
        time: formatElapsedShort(r.elapsedSec),
        vio: Number(r.violationCount || 0)
      }))
    ];

    sheet.innerHTML = `
      <div class="pdf-doc-head">
        <div>
          <strong>TT GDNN – GDTX TRUNG MỸ TÂY</strong>
          <div>BỘ MÔN ĐỊA LÍ THPT · GEO MASTER 2027</div>
        </div>
        <div style="text-align:right;">
          <strong>BẢNG ĐIỂM &amp; GIÁM SÁT PHÒNG THI</strong>
          <div>Ngày xuất: ${todayVN}</div>
        </div>
      </div>
      <h2 class="pdf-doc-title">${esc(examLabel)} — ${esc(clsLabel)}</h2>
      <div class="pdf-meta-grid">
        <div><span>Lớp lọc:</span> <strong>${esc(clsLabel)}</strong></div>
        <div><span>Đã nộp / Đang làm:</span> <strong>${submitted.length} đã nộp · ${working.length} đang làm</strong></div>
        <div><span>Điểm trung bình (đã nộp):</span> <strong>${avg} / 10</strong></div>
        <div><span>Đạt ≥ 5,0 điểm:</span> <strong>${passCnt}/${submitted.length} HS</strong></div>
      </div>
      <table class="pdf-table">
        <thead>
          <tr><th>STT</th><th>Mã ID</th><th>Họ và tên</th><th>Lớp</th><th>Trạng thái</th><th>Điểm</th><th>Thời gian</th><th>Vi phạm</th></tr>
        </thead>
        <tbody>
          ${allRows
            .map(
              (r, i) => `<tr>
                <td>${i + 1}</td>
                <td>${esc(r.accountId)}</td>
                <td>${esc(r.name)}</td>
                <td>${esc(r.cls)}</td>
                <td>${esc(r.status)}</td>
                <td><strong>${esc(r.score)}</strong></td>
                <td>${esc(r.time)}</td>
                <td style="color:${r.vio > 0 ? '#dc2626' : '#047857'};font-weight:700;">${r.vio}</td>
              </tr>`
            )
            .join('')}
        </tbody>
      </table>
      <div class="pdf-sign-row">
        <div></div>
        <div class="pdf-sign-box">
          <div>TP. Hồ Chí Minh, ngày ${todayVN}</div>
          <strong>GIÁO VIÊN PHỤ TRÁCH</strong>
          <div style="margin-top:42px;"><strong>Nguyễn Thị Ngọc Trâm</strong></div>
        </div>
      </div>`;
    modal.classList.remove('hidden');
  }

  function formatElapsedShort(sec) {
    const s = Math.max(0, Math.round(Number(sec) || 0));
    const m = Math.floor(s / 60);
    const r = s % 60;
    return `${m}p ${r}s`;
  }

  function formatScoreTwo(n) {
    const num = Number(n) || 0;
    return num.toFixed(2);
  }

  function buildSimulatedMonitorData(examTitle, totalQuestions, classFilter = 'all') {
    const st = Store.getState();
    const allStudents = (st.students || []).filter((s) => s && s.name);
    let pool = [];
    if (classFilter && classFilter !== 'all') {
      pool = allStudents.filter((s) => s.className === classFilter);
    } else {
      // Trộn xen kẽ đều học sinh thật từ tất cả các lớp (12A15, 12A17, 12A19, 12A20, 12D3)
      const classes = Store.getUniqueClasses();
      const buckets = classes.map((c) => allStudents.filter((s) => s.className === c));
      const maxLen = Math.max(0, ...buckets.map((b) => b.length));
      for (let i = 0; i < maxLen; i++) {
        buckets.forEach((b) => {
          if (b[i]) pool.push(b[i]);
        });
      }
    }
    if (!pool.length) pool = allStudents;
    if (!lmState.simAnchorTs) lmState.simAnchorTs = Date.now();
    const elapsedDelta = Math.floor((Date.now() - lmState.simAnchorTs) / 1000);
    const totalQ = Math.max(10, Number(totalQuestions) || 28);

    const workingBlueprints = [
      { ansRatio: 1.0, score: 7.5, baseSec: 642, vio: 0, awaySec: 0, os: '💻 Windows · Chrome', fs: true },
      { ansRatio: 1.0, score: 7.1, baseSec: 1252, vio: 0, awaySec: 0, os: '📱 iOS · Safari', fs: false },
      { ansRatio: 0.86, score: 7.0, baseSec: 938, vio: 0, awaySec: 0, os: '📱 Android · Chrome', fs: true },
      { ansRatio: 1.0, score: 6.5, baseSec: 1109, vio: 0, awaySec: 145, os: '📱 Android · Chrome', fs: false },
      { ansRatio: 1.0, score: 6.35, baseSec: 1446, vio: 0, awaySec: 0, os: '💻 macOS · Safari', fs: true },
      { ansRatio: 0.91, score: 6.25, baseSec: 764, vio: 0, awaySec: 0, os: '💻 Windows · Edge', fs: true },
      { ansRatio: 0.73, score: 6.0, baseSec: 1082, vio: 0, awaySec: 0, os: '📱 iOS · Safari', fs: false },
      { ansRatio: 0.95, score: 5.85, baseSec: 880, vio: 0, awaySec: 0, os: '📱 Android · Chrome', fs: true },
      { ansRatio: 0.91, score: 5.75, baseSec: 1178, vio: 1, awaySec: 0, os: '💻 Windows · Chrome', fs: false, lastVio: 'Thoát chế độ Toàn màn hình' },
      { ansRatio: 0.95, score: 5.1, baseSec: 1320, vio: 0, awaySec: 0, os: '💻 Windows · Chrome', fs: true },
      { ansRatio: 0.73, score: 4.6, baseSec: 1496, vio: 0, awaySec: 0, os: '📱 iOS · Safari', fs: false },
      { ansRatio: 0.82, score: 4.6, baseSec: 940, vio: 1, awaySec: 0, os: '📱 Android · Chrome', fs: false, lastVio: 'Chia đôi màn hình / Cửa sổ nổi' },
      { ansRatio: 0.89, score: 8.25, baseSec: 1020, vio: 0, awaySec: 0, os: '💻 Windows · Chrome', fs: true },
      { ansRatio: 0.96, score: 7.75, baseSec: 1185, vio: 0, awaySec: 0, os: '💻 macOS · Chrome', fs: true },
      { ansRatio: 0.68, score: 5.5, baseSec: 830, vio: 0, awaySec: 0, os: '📱 Android · Chrome', fs: true },
      { ansRatio: 0.79, score: 6.75, baseSec: 910, vio: 0, awaySec: 0, os: '📱 iOS · Safari', fs: false }
    ];

    const submittedBlueprints = [
      { score: 6.5, sec: 595, vio: 0 },
      { score: 7.25, sec: 984, vio: 0 },
      { score: 4.25, sec: 966, vio: 1 },
      { score: 6.25, sec: 975, vio: 0 },
      { score: 6.1, sec: 543, vio: 0 },
      { score: 6.85, sec: 620, vio: 0 },
      { score: 7.25, sec: 1272, vio: 0 },
      { score: 9.25, sec: 785, vio: 0 },
      { score: 8.75, sec: 1120, vio: 0 },
      { score: 8.0, sec: 840, vio: 0 },
      { score: 7.5, sec: 730, vio: 0 },
      { score: 5.75, sec: 1015, vio: 0 }
    ];

    const fallbackCls = classFilter && classFilter !== 'all' ? classFilter : '12A15';
    const working = workingBlueprints.map((bp, i) => {
      const stu = pool[i % Math.max(1, pool.length)] || {
        id: 'sim-w-' + i,
        accountId: '271215' + String(i + 1).padStart(2, '0'),
        name: 'Học sinh ' + (i + 1),
        className: fallbackCls
      };
      const ans = Math.min(totalQ, Math.max(1, Math.round(totalQ * bp.ansRatio)));
      return {
        studentId: stu.id,
        accountId: stu.accountId,
        studentName: stu.name,
        className: stu.className || fallbackCls,
        examTitle,
        elapsedSec: bp.baseSec + elapsedDelta,
        answeredCount: ans,
        totalCount: totalQ,
        liveScore: bp.score,
        violationCount: bp.vio,
        awaySec: bp.awaySec > 0 ? bp.awaySec + elapsedDelta : 0,
        deviceInfo: bp.os,
        fullscreenActive: bp.fs,
        lastViolationReason: bp.lastVio || '',
        isSim: true
      };
    });

    const submitted = submittedBlueprints.map((bp, i) => {
      const stu = pool[(workingBlueprints.length + i) % Math.max(1, pool.length)] || {
        id: 'sim-s-' + i,
        accountId: '271215' + String(i + 20).padStart(2, '0'),
        name: 'Học sinh nộp ' + (i + 1),
        className: fallbackCls
      };
      return {
        studentId: stu.id,
        accountId: stu.accountId,
        studentName: stu.name,
        className: stu.className || fallbackCls,
        examTitle,
        elapsedSec: bp.sec,
        score: bp.score,
        violationCount: bp.vio,
        time: new Date().toTimeString().slice(0, 5),
        date: Store.getToday(),
        isSim: true
      };
    });

    return { working, submitted };
  }

  function populateLiveMonitorFilters() {
    Store.reloadFromStorage();
    const st = Store.getState();
    const examSel = $('#lmExamSelect');
    if (examSel) {
      const normTitle = (t) => stripAccents(String(t || '')).trim().toLowerCase();
      const delAssignSet = new Set(st.deletedAssignmentIds || []);
      const delExamSet = new Set(st.deletedExamIds || []);
      const clearedAt = Number(st.liveMonitorClearedAt || 0);
      const nowMs = Date.now();
      const seenKeys = new Set(['all']);
      const seenTitles = new Set();
      const openOpts = [];

      // 1. CHỈ liệt kê các bài kiểm tra ĐANG MỞ (không hiện bài đã xóa, đã đóng hết hạn, hay Bài học lý thuyết)
      (st.assignments || []).forEach((as) => {
        if (!as || !as.id || delAssignSet.has(as.id)) return;
        if (as.itemCategory === 'lesson' || as.type === 'ly-thuyet') return;
        const win = getAssignmentWindowStatus(as);
        if (win.state !== 'open') return;
        const k = 'assign-' + as.id;
        const nt = normTitle(as.title);
        if (seenKeys.has(k) || (nt && seenTitles.has(nt))) return;
        seenKeys.add(k);
        if (nt) seenTitles.add(nt);
        openOpts.push({
          key: k,
          title: as.title,
          totalQ: as.matrixSnapshot ? calcMatrixTotals(as.matrixSnapshot.rows).totalQ : 28
        });
      });

      // 2. Bổ sung đề đang có học sinh LÀM TRỰC TIẾP ngay lúc này (chưa bị xóa, chưa quá hạn 2 giờ, sau mốc Dọn phiên cũ)
      const cloudLiveRows = window.GeoLiveCloud && window.GeoLiveCloud.getCachedRows ? window.GeoLiveCloud.getCachedRows() : [];
      [...(st.liveSessions || []), ...cloudLiveRows].forEach((row) => {
        if (!row) return;
        const isWorking = (row.status || 'in_progress') === 'in_progress';
        if (!isWorking) return;
        const updMs = row.updated_at ? Date.parse(row.updated_at) : Number(row.lastActiveAt || row.startedAt || 0);
        if (clearedAt && updMs && updMs < clearedAt) return;
        if (updMs && nowMs - updMs > 2 * 3600 * 1000) return;
        const ek = String(row.examKey || row.exam_key || '');
        const et = String(row.examTitle || row.exam_title || '');
        if (!ek) return;
        if (ek.startsWith('assign-') && delAssignSet.has(ek.slice(7))) return;
        if (ek.startsWith('custom-exam-') && delExamSet.has(ek.slice(12))) return;
        if (ek === 'mock-18-4-6' && delExamSet.has('__builtin_mock__')) return;
        const nt = normTitle(et || ek);
        if (seenKeys.has(ek) || (nt && seenTitles.has(nt))) return;
        seenKeys.add(ek);
        if (nt) seenTitles.add(nt);
        openOpts.push({
          key: ek,
          title: et || ek,
          totalQ: Number(row.totalCount || row.total_count || 28)
        });
      });

      const opts = [
        {
          key: 'all',
          title: openOpts.length
            ? `Tất cả bài kiểm tra đang mở (${openOpts.length} bài)`
            : 'Chưa có bài kiểm tra nào đang mở',
          totalQ: 28
        },
        ...openOpts
      ];

      if (!lmState.examKey || !opts.some((o) => o.key === lmState.examKey)) {
        lmState.examKey = openOpts.length === 1 ? openOpts[0].key : 'all';
      }
      examSel.innerHTML = opts
        .map((o) => `<option value="${esc(o.key)}" ${o.key === lmState.examKey ? 'selected' : ''}>${esc(o.title)}</option>`)
        .join('');
    }

    const clsSel = $('#lmClassSelect');
    if (clsSel) {
      const classes = Store.getUniqueClasses();
      clsSel.innerHTML =
        `<option value="all" ${lmState.classFilter === 'all' ? 'selected' : ''}>Tất cả lớp</option>` +
        classes
          .map((c) => `<option value="${esc(c)}" ${lmState.classFilter === c ? 'selected' : ''}>Lớp ${esc(c)}</option>`)
          .join('');
    }
  }

  function openLmStudentDetail(item, isSubmitted) {
    const drawer = $('#lmDetailDrawer');
    const nameEl = $('#lmDetailName');
    const bodyEl = $('#lmDetailBody');
    if (!drawer || !nameEl || !bodyEl) return;
    nameEl.textContent = `${item.studentName} (${item.className})`;
    const st = Store.getState();
    const vios = (st.examViolations || []).filter(
      (v) => v.studentId === item.studentId || (item.accountId && v.accountId === item.accountId)
    );
    bodyEl.innerHTML = `
      <div class="lm-detail-grid">
        <div><span>Mã ID</span><strong>${esc(item.accountId || '—')}</strong></div>
        <div><span>Lớp</span><strong>${esc(item.className)}</strong></div>
        <div><span>Thiết bị / HĐH</span><strong>${esc(item.deviceInfo || 'Chưa xác định')}</strong></div>
        <div><span>Trạng thái</span><strong>${isSubmitted ? '✅ Đã nộp bài' : item.awaySec > 0 ? '⚠️ Đang rời trang' : item.fullscreenActive ? '🔒 Đang thi Toàn màn hình' : '🟢 Đang làm bài'}</strong></div>
        <div><span>Thời gian</span><strong>${formatElapsedShort(item.elapsedSec)}</strong></div>
        <div><span>${isSubmitted ? 'Điểm chính thức' : 'Điểm tạm tính'}</span><strong class="${(isSubmitted ? item.score : item.liveScore) >= 5 ? 'is-pass' : 'is-low'}">${formatScoreTwo(isSubmitted ? item.score : item.liveScore)} / 10</strong></div>
        <div><span>Số lần phạm quy</span><strong class="${(item.violationCount || 0) > 0 ? 'is-low' : 'is-pass'}">${item.violationCount || 0} lần</strong></div>
      </div>
      ${
        !isSubmitted
          ? `<div class="lm-detail-note">Tiến độ hiện tại: <strong>${item.answeredCount}/${item.totalCount} câu (${Math.round((item.answeredCount / Math.max(1, item.totalCount)) * 100)}%)</strong> · Đề: ${esc(item.examTitle || '')}</div>`
          : `<div class="lm-detail-note">Đề thi: <strong>${esc(item.examTitle || '')}</strong>${item.time ? ` · Nộp lúc ${esc(item.time)} (${formatDateVN(item.date)})` : ''}</div>`
      }
      ${
        item.lastViolationReason
          ? `<div class="lm-detail-vios" style="margin-top:8px;"><strong>⚠️ Cảnh báo gần nhất:</strong> ${esc(item.lastViolationReason)}</div>`
          : ''
      }
      ${
        vios.length && !item.isSim
          ? `<div class="lm-detail-vios">
              <strong>🚨 Nhật ký vi phạm ghi nhận:</strong>
              <ul>${vios
                .slice(0, 6)
                .map((v) => `<li><strong>${esc(v.lastTime || '')}</strong> — ${esc((v.events && v.events[v.events.length - 1] && v.events[v.events.length - 1].reason) || 'Chuyển tab / rời màn hình')} (${v.count} lần${v.autoLocked ? ' · Tự khóa bài' : ''})</li>`)
                .join('')}</ul>
            </div>`
          : ''
      }
      ${
        !item.isSim
          ? `<div class="lm-detail-actions">
              ${
                !isSubmitted
                  ? `<button type="button" class="btn btn-outline btn-sm" id="lmCmdWarnBtn">📢 Gửi nhắc nhở tới ĐT HS</button>
                     <button type="button" class="btn btn-sm lm-btn-force-lock" id="lmCmdForceSubmitBtn">🔒 Buộc nộp bài ngay</button>`
                  : ''
              }
              ${
                (item.violationCount || 0) > 0 || vios.length
                  ? '<button type="button" class="btn btn-outline btn-sm" id="lmCmdGotoVioBtn">⚖️ Xử lí trừ điểm vi phạm</button>'
                  : ''
              }
            </div>`
          : '<p class="muted small" style="margin:10px 0 0;">* Đang hiển thị ở chế độ Xem thử mô phỏng phòng thi.</p>'
      }
    `;

    $('#lmCmdWarnBtn', bodyEl)?.addEventListener('click', async () => {
      const note = window.prompt(
        `Nhập lời nhắc nhở gửi ngay tới màn hình của ${item.studentName}:`,
        '⚠️ Cô Trâm nhắc nhở: Em tập trung làm bài, tuyệt đối không thoát màn hình thi!'
      );
      if (note === null) return;
      const cleanNote = note.trim() || '⚠️ Cô Trâm nhắc nhở: Em tập trung làm bài!';
      if (window.GeoLiveCloud && window.GeoLiveCloud.sendTeacherCommand) {
        await window.GeoLiveCloud.sendTeacherCommand(item.studentId, item.examKey || 'builtin-mock-1846', 'warn', cleanNote);
      }
      toast(`📢 Đã gửi nhắc nhở trực tiếp tới ${item.studentName}!`, 'success');
    });

    $('#lmCmdForceSubmitBtn', bodyEl)?.addEventListener('click', async () => {
      if (!window.confirm(`Cô chắc chắn muốn BUỘC NỘP BÀI & KHÓA PHIÊN THI ngay lập tức của học sinh ${item.studentName} (${item.className})?`)) {
        return;
      }
      if (window.GeoLiveCloud && window.GeoLiveCloud.sendTeacherCommand) {
        await window.GeoLiveCloud.sendTeacherCommand(
          item.studentId,
          item.examKey || 'builtin-mock-1846',
          'force_submit',
          'Giáo viên đã khóa phiên thi và thu bài từ bảng Giám sát.'
        );
      }
      toast(`🔒 Đã phát lệnh buộc nộp bài tới thiết bị của ${item.studentName}!`, 'warn');
    });

    $('#lmCmdGotoVioBtn', bodyEl)?.addEventListener('click', () => {
      closeLiveMonitorModal();
      ui.teacherSub = 'violations';
      navigate('giao-vien');
    });

    drawer.classList.remove('hidden');
  }

  function renderLiveMonitorBoard(skipCloudFetch = false) {
    if (!lmState.open) return;
    Store.reloadFromStorage();
    const st = Store.getState();
    const clockEl = $('#lmClockTime');
    if (clockEl) {
      const now = new Date();
      clockEl.textContent = [now.getHours(), now.getMinutes(), now.getSeconds()]
        .map((n) => String(n).padStart(2, '0'))
        .join(':');
    }

    const shell = $('#liveMonitorShell');
    if (shell) shell.dataset.theme = lmState.theme;
    const themeBtn = $('#lmThemeToggleBtn');
    if (themeBtn) themeBtn.textContent = lmState.theme === 'dark' ? '☀️ NỀN SÁNG' : '🌙 NỀN TỐI';
    const simBtn = $('#lmSimToggleBtn');
    if (simBtn) {
      simBtn.classList.toggle('is-active', lmState.simMode);
      simBtn.textContent = lmState.simMode ? '🛑 Tắt mô phỏng' : '👁️ Xem thử';
    }
    const modeMeta = window.GeoLiveCloud && window.GeoLiveCloud.getModeMeta
      ? window.GeoLiveCloud.getModeMeta()
      : { mode: 'offline', live: false, persistent: false, badge: '☁️ Kết nối ĐT HS', hint: 'Dữ liệu cục bộ trên trình duyệt này' };
    const cloudActive = Boolean(modeMeta.live);
    const cloudBtn = $('#lmCloudConfigBtn');
    if (cloudBtn) {
      cloudBtn.classList.toggle('is-cloud-live', cloudActive);
      cloudBtn.textContent = modeMeta.badge;
    }
    const offlineNotice = $('#lmOfflineNoticeBar');
    if (offlineNotice) {
      if (lmState.simMode) {
        offlineNotice.classList.remove('hidden');
        offlineNotice.innerHTML = `
          <span>🎭 <strong>Đang bật CHẾ ĐỘ XEM THỬ MÔ PHỎNG (28 học sinh giả lập):</strong> Các thẻ đang tự nhảy số để cô xem thử giao diện — <strong>không phải học sinh thật</strong>. Bấm nút bên phải để quay về dữ liệu thật của lớp.</span>
          <button type="button" class="btn btn-danger-solid btn-sm" id="lmExitSimBannerBtn">🛑 Tắt mô phỏng — Xem dữ liệu thật</button>`;
        $('#lmExitSimBannerBtn', offlineNotice)?.addEventListener('click', () => {
          lmState.simMode = false;
          renderLiveMonitorBoard();
        });
      } else if (!modeMeta.persistent) {
        offlineNotice.classList.remove('hidden');
        if (modeMeta.mode === 'vercel-memory') {
          offlineNotice.innerHTML = `
            <span>⚠️ <strong>Vercel Live API đang dùng bộ nhớ tạm:</strong> Khi cả lớp (30–55 HS) làm bài cùng lúc trên nhiều điện thoại, Vercel tự tách nhiều máy chủ nên dữ liệu có thể không gộp về cùng 1 nơi! Để giám sát <strong>đủ 100% sĩ số lớp ổn định</strong>, cô hãy bật <strong>Storage → Upstash Redis (Miễn phí)</strong> trên Vercel hoặc bấm nối <strong>Supabase Cloud</strong>.</span>
            <button type="button" class="btn btn-primary btn-sm" id="lmNoticeOpenCloudBtn">☁️ Kết nối Cloud bền vững ngay</button>`;
        } else {
          offlineNotice.innerHTML = `
            <span>⚠️ <strong>Đang ở chế độ Cục bộ (Offline):</strong> Máy tính cô hiện chỉ thấy bài làm mở trên cùng trình duyệt này. Để giám sát <strong>trực tiếp điện thoại học sinh</strong> gửi về theo thời gian thực, cô hãy kết nối <strong>Supabase Cloud miễn phí</strong> (hoặc bật Upstash Redis trên Vercel).</span>
            <button type="button" class="btn btn-primary btn-sm" id="lmNoticeOpenCloudBtn">☁️ Kết nối Cloud miễn phí</button>`;
        }
        $('#lmNoticeOpenCloudBtn', offlineNotice)?.addEventListener('click', openLmCloudDrawer);
      } else {
        offlineNotice.classList.add('hidden');
      }
    }
    const modeHint = $('#lmModeHint');
    if (modeHint) {
      modeHint.textContent = lmState.simMode
        ? 'Chế độ xem thử mô phỏng (không ảnh hưởng dữ liệu thật)'
        : modeMeta.hint;
    }
    const soundBtn = $('#lmSoundToggleBtn');
    if (soundBtn) {
      soundBtn.classList.toggle('is-on', lmState.soundEnabled);
      soundBtn.textContent = lmState.soundEnabled ? '🔔 Chuông báo' : '🔕 Đã tắt chuông';
    }

    // Nếu đã kết nối Cloud hoặc Vercel Live API -> kéo dữ liệu mới nhất từ điện thoại học sinh
    if (cloudActive && !lmState.simMode && !skipCloudFetch) {
      window.GeoLiveCloud.fetchAllSessions().then((rows) => {
        if (!lmState.open) return;
        const arr = Array.isArray(rows) ? rows : [];
        let changedVio = false;
        let totalVioNow = 0;
        arr.forEach((cr) => {
          totalVioNow += Number(cr.violation_count || 0);
          if (Number(cr.violation_count || 0) > 0 && Array.isArray(cr.violation_events) && cr.violation_events.length) {
            const sid = cr.student_id;
            const sessId = 'cloud-' + cr.session_key;
            if (!Array.isArray(st.examViolations)) st.examViolations = [];
            let existing = st.examViolations.find((v) => v.sessionId === sessId);
            if (!existing) {
              existing = {
                id: 'vio-c-' + cr.session_key,
                sessionId: sessId,
                studentId: sid,
                studentName: cr.student_name || 'Học sinh',
                accountId: cr.account_id || '',
                className: cr.class_name || '12A15',
                examTitle: cr.exam_title || 'Đề thi Địa lí',
                deviceInfo: cr.device_info || '',
                date: (cr.updated_at || Store.getToday()).slice(0, 10),
                lastTime: cr.violation_events[cr.violation_events.length - 1]?.time || '',
                count: Number(cr.violation_count || 0),
                events: cr.violation_events,
                examScore: cr.status === 'submitted' ? Number(cr.live_score || 0) : null,
                deductedPoints: 0,
                finalScore: null,
                autoLocked: Boolean(cr.auto_locked),
                status: 'pending'
              };
              st.examViolations.unshift(existing);
              changedVio = true;
            } else if (Number(cr.violation_count || 0) > existing.count || (cr.status === 'submitted' && existing.examScore === null)) {
              existing.count = Math.max(existing.count, Number(cr.violation_count || 0));
              existing.events = cr.violation_events;
              existing.lastTime = cr.violation_events[cr.violation_events.length - 1]?.time || existing.lastTime;
              if (cr.device_info) existing.deviceInfo = cr.device_info;
              if (cr.auto_locked) existing.autoLocked = true;
              if (cr.status === 'submitted') existing.examScore = Number(cr.live_score || 0);
              changedVio = true;
            }
          }
        });
        if (totalVioNow > lmState.lastSeenVioTotal && lmState.lastSeenVioTotal > 0) {
          playProctorAlertBeep();
        }
        lmState.lastSeenVioTotal = totalVioNow;
        if (changedVio) Store.save();
        if (arr.length > 0) {
          Store.ingestCloudSubmissions(arr);
        }
        populateLiveMonitorFilters();
        renderLiveMonitorBoard(true);
      });
    }

    const exams = st.customExams || [];
    const assigns = st.assignments || [];
    const selectedExamObj = exams.find((ex) => 'custom-exam-' + ex.id === lmState.examKey) || null;
    const selectedAssignObj = assigns.find((as) => 'assign-' + as.id === lmState.examKey) || null;
    const activeTitle = selectedExamObj
      ? selectedExamObj.title
      : selectedAssignObj
        ? selectedAssignObj.title
        : 'Tất cả bài kiểm tra / đề thi';
    const activeTotalQ = selectedExamObj
      ? (selectedExamObj.part1 || []).length + (selectedExamObj.part2 || []).length + (selectedExamObj.part3 || []).length
      : 28;
    const normTitle = (t) => stripAccents(String(t || '').trim().toLowerCase());
    const selectedTitleNorm = lmState.examKey && lmState.examKey !== 'all' ? normTitle(activeTitle) : '';
    const matchesSelectedExam = (ek, et) => {
      if (!lmState.examKey || lmState.examKey === 'all') return true;
      if (ek && ek === lmState.examKey) return true;
      if (selectedTitleNorm && et && normTitle(et) === selectedTitleNorm) return true;
      return false;
    };

    let workingRows = [];
    let submittedRows = [];
    let otherExamsActiveCount = 0;

    if (lmState.simMode) {
      const sim = buildSimulatedMonitorData(activeTitle, activeTotalQ, lmState.classFilter);
      workingRows = sim.working;
      submittedRows = sim.submitted;
    } else {
      const nowTs = Date.now();
      const studentsMap = new Map((st.students || []).map((s) => [s.id, s]));

      // Gộp phiên trực tiếp từ Cloud / Vercel Live API (điện thoại học sinh) + phiên cục bộ
      const cloudRows = cloudActive && window.GeoLiveCloud ? window.GeoLiveCloud.getCachedRows() : [];
      const mergedWorkingMap = new Map();
      const mergedSubmittedMap = new Map();

      const clearedAtCloud = Number(st.liveMonitorClearedAt || 0);
      cloudRows.forEach((cr) => {
        const crUpdMs = cr && cr.updated_at ? Date.parse(cr.updated_at) : 0;
        if (clearedAtCloud && crUpdMs && crUpdMs < clearedAtCloud) return;
        if (cr.status !== 'submitted' && crUpdMs && nowTs - crUpdMs > 2 * 3600 * 1000) return;
        if (!matchesSelectedExam(cr.exam_key, cr.exam_title)) {
          if (cr.status !== 'submitted') otherExamsActiveCount++;
          return;
        }
        const key = cr.student_id || cr.account_id;
        if (!key) return;
        if (cr.status === 'submitted' || cr.auto_locked || cr.has_submitted) {
          if (!mergedSubmittedMap.has(key)) {
            mergedSubmittedMap.set(key, {
              studentId: cr.student_id,
              accountId: cr.account_id || '',
              studentName: cr.student_name || 'Học sinh',
              className: cr.class_name || '12A15',
              examKey: cr.exam_key || '',
              examTitle: cr.exam_title || activeTitle,
              elapsedSec: Number(cr.elapsed_sec || 60),
              score: Number(Math.max(Number(cr.live_score || 0), Number(cr.best_submitted_score || 0)).toFixed(2)),
              violationCount: Number(cr.violation_count || 0),
              deviceInfo: cr.device_info || '',
              time: cr.updated_at ? new Date(cr.updated_at).toTimeString().slice(0, 5) : '',
              date: cr.updated_at ? cr.updated_at.slice(0, 10) : Store.getToday(),
              isSim: false
            });
          }
        } else {
          const startedAt = Number(cr.started_at) || nowTs;
          mergedWorkingMap.set(key, {
            studentId: cr.student_id,
            accountId: cr.account_id || '',
            studentName: cr.student_name || 'Học sinh',
            className: cr.class_name || '12A15',
            examKey: cr.exam_key || '',
            examTitle: cr.exam_title || activeTitle,
            elapsedSec: Math.max(1, Math.floor((nowTs - startedAt) / 1000)),
            answeredCount: Number(cr.answered_count || 0),
            totalCount: Number(cr.total_count || activeTotalQ),
            liveScore: Number(cr.live_score || 0),
            violationCount: Number(cr.violation_count || 0),
            awaySec: cr.left_tab_since ? Math.max(1, Math.floor((nowTs - Number(cr.left_tab_since)) / 1000)) : 0,
            deviceInfo: cr.device_info || '',
            fullscreenActive: Boolean(cr.fullscreen_active),
            lastViolationReason: cr.last_violation_reason || '',
            isSim: false
          });
        }
      });

      const clearedAt = Number(st.liveMonitorClearedAt || 0);
      const rawLive = (st.liveSessions || []).filter((s) => {
        if (s.status !== 'in_progress') return false;
        const ts = Number(s.lastActiveAt || s.startedAt || 0);
        if (clearedAt && ts && ts < clearedAt) return false;
        if (ts && nowTs - ts > 2 * 3600 * 1000) return false;
        if (!matchesSelectedExam(s.examKey, s.examTitle)) {
          otherExamsActiveCount++;
          return false;
        }
        return true;
      });
      rawLive.forEach((s) => {
        const key = s.studentId || s.accountId;
        if (!key || mergedWorkingMap.has(key)) return;
        const stu = studentsMap.get(s.studentId) || (st.students || []).find((x) => s.accountId && String(x.accountId) === String(s.accountId));
        const resolvedName = s.studentName || (stu ? stu.name : '');
        if (!resolvedName || resolvedName === 'Học sinh') return;
        mergedWorkingMap.set(key, {
          studentId: s.studentId,
          accountId: s.accountId || (stu ? stu.accountId : ''),
          studentName: resolvedName,
          className: s.className || (stu ? stu.className : '12A15'),
          examKey: s.examKey || '',
          examTitle: s.examTitle || activeTitle,
          elapsedSec: Math.max(1, Math.floor((nowTs - (s.startedAt || nowTs)) / 1000)),
          answeredCount: s.answeredCount || 0,
          totalCount: s.totalCount || activeTotalQ,
          liveScore: Number(s.liveScore || 0),
          violationCount: Number(s.violationCount || 0),
          awaySec: s.leftTabSince ? Math.max(1, Math.floor((nowTs - s.leftTabSince) / 1000)) : 0,
          deviceInfo: s.deviceInfo || '',
          fullscreenActive: Boolean(s.fullscreenActive),
          lastViolationReason: s.lastViolationReason || '',
          isSim: false
        });
      });
      workingRows = Array.from(mergedWorkingMap.values());

      const rawLogs = (st.examLogs || []).filter((lg) => {
        if (!matchesSelectedExam(lg.examKey, lg.examTitle)) return false;
        if (clearedAt > 0) {
          const logMs = Number(lg.createdAtMs || 0) || parseLocalDateTimeMs(lg.date, lg.time || '00:00');
          if (!logMs || logMs < clearedAt) return false;
        }
        return true;
      });
      rawLogs.forEach((lg) => {
        const key = lg.studentId || lg.accountId;
        if (!key || mergedSubmittedMap.has(key)) return;
        const stu = studentsMap.get(lg.studentId) || (st.students || []).find((x) => lg.accountId && String(x.accountId) === String(lg.accountId));
        const resolvedName = (stu ? stu.name : '') || lg.studentName || '';
        // Loại bỏ hoàn toàn log rác mồ côi cũ (không có tên học sinh thật)
        if (!resolvedName || resolvedName === 'Học sinh') return;
        mergedSubmittedMap.set(key, {
          studentId: lg.studentId,
          accountId: lg.accountId || (stu ? stu.accountId : ''),
          studentName: resolvedName,
          className: (stu ? stu.className : '') || lg.className || '12A15',
          examKey: lg.examKey || '',
          examTitle: lg.examTitle || activeTitle,
          elapsedSec: Number(lg.elapsedSec || 60),
          score: Number(lg.score || 0),
          violationCount: Number(lg.violationCount || 0),
          deviceInfo: lg.deviceInfo || '',
          time: lg.time || '',
          date: lg.date || '',
          isSim: false
        });
      });
      submittedRows = Array.from(mergedSubmittedMap.values());
    }

    if (lmState.classFilter && lmState.classFilter !== 'all') {
      const targetCls = String(lmState.classFilter).trim().toUpperCase();
      workingRows = workingRows.filter((r) => String(r.className || '').trim().toUpperCase() === targetCls);
      submittedRows = submittedRows.filter((r) => String(r.className || '').trim().toUpperCase() === targetCls);
    }

    // Lưu snapshot trước khi lọc tìm kiếm/trạng thái để KPI & Xuất Excel luôn đầy đủ
    lmState.lastWorkingRows = workingRows.slice();
    lmState.lastSubmittedRows = submittedRows.slice();

    const totalEntered = workingRows.length + submittedRows.length;
    const totalVioStudents = workingRows.filter((r) => (r.violationCount || 0) > 0).length + submittedRows.filter((r) => (r.violationCount || 0) > 0).length;
    if ($('#lmCountEntered')) $('#lmCountEntered').textContent = String(totalEntered);
    if ($('#lmCountWorking')) $('#lmCountWorking').textContent = String(workingRows.length);
    if ($('#lmCountSubmitted')) $('#lmCountSubmitted').textContent = String(submittedRows.length);
    if ($('#lmVioFilterCnt')) $('#lmVioFilterCnt').textContent = String(totalVioStudents);

    // Áp dụng tìm kiếm nhanh & lọc trạng thái
    const qNorm = stripAccents(String(lmState.searchQuery || '').trim().toLowerCase());
    if (qNorm) {
      const matchRow = (r) =>
        stripAccents(String(r.studentName || '').toLowerCase()).includes(qNorm) ||
        String(r.accountId || '').toLowerCase().includes(qNorm) ||
        String(r.className || '').toLowerCase().includes(qNorm);
      workingRows = workingRows.filter(matchRow);
      submittedRows = submittedRows.filter(matchRow);
    }
    if (lmState.statusFilter === 'working') {
      workingRows = workingRows.filter((r) => !(r.awaySec > 0));
    } else if (lmState.statusFilter === 'away') {
      workingRows = workingRows.filter((r) => r.awaySec > 0);
    } else if (lmState.statusFilter === 'violation') {
      workingRows = workingRows.filter((r) => (r.violationCount || 0) > 0);
      submittedRows = submittedRows.filter((r) => (r.violationCount || 0) > 0);
    }

    // Ưu tiên đẩy học sinh vi phạm hoặc đang rời trang lên đầu để giám thị thấy ngay!
    workingRows.sort((a, b) => (b.violationCount - a.violationCount) || (b.awaySec - a.awaySec) || (b.liveScore - a.liveScore));

    if ($('#lmWorkingHeadingCnt')) $('#lmWorkingHeadingCnt').textContent = String(workingRows.length);
    if ($('#lmSubmittedHeadingCnt')) $('#lmSubmittedHeadingCnt').textContent = String(submittedRows.length);

    const gridEl = $('#lmWorkingGrid');
    if (gridEl) {
      if (!workingRows.length) {
        gridEl.innerHTML = `
          <div class="lm-empty-state">
            <div class="lm-empty-ico">📡</div>
            <h4>Chưa có học sinh nào đang làm bài trực tiếp</h4>
            <p>Khi học sinh vào <strong>Luyện tập → Thi thử</strong> và bấm <strong>🔒 Bật Toàn màn hình &amp; Bắt đầu thi</strong>, thẻ tiến độ <strong>LIVE</strong>, thiết bị/HĐH và cảnh báo <strong>RỜI TRANG / LỖI</strong> sẽ hiển thị ngay lập tức tại đây.</p>
            <div class="btn-row" style="justify-content:center;">
              ${otherExamsActiveCount > 0 ? `<button class="btn btn-orange btn-sm" id="lmSwitchAllExamsBtn" type="button">📡 Phát hiện ${otherExamsActiveCount} HS đang thi ở đề khác — Xem Tất cả ngay</button>` : ''}
              <button class="btn btn-primary btn-sm" id="lmEmptySimBtn" type="button">👁️ Xem thử phòng thi đang có 28 học sinh</button>
            </div>
          </div>`;
        $('#lmSwitchAllExamsBtn', gridEl)?.addEventListener('click', () => {
          lmState.examKey = 'all';
          if ($('#lmExamSelect')) $('#lmExamSelect').value = 'all';
          renderLiveMonitorBoard(true);
        });
        $('#lmEmptySimBtn', gridEl)?.addEventListener('click', () => {
          lmState.simMode = true;
          lmState.simAnchorTs = Date.now();
          renderLiveMonitorBoard();
        });
      } else {
        gridEl.innerHTML = workingRows
          .map((r, idx) => {
            const pct = Math.min(100, Math.round((r.answeredCount / Math.max(1, r.totalCount)) * 100));
            const isAway = r.awaySec > 0;
            const hasVio = (r.violationCount || 0) > 0;
            const cardCls = hasVio ? 'has-violation' : isAway ? 'is-away' : '';
            return `
              <article class="lm-stu-card ${cardCls}" data-lm-widx="${idx}" title="Nhấn để xem chi tiết học sinh">
                <div class="lm-stu-top">
                  <span class="lm-cls-badge ${hasVio ? 'is-danger' : ''}">${esc(r.className)}</span>
                  <div class="lm-stu-info">
                    <strong class="lm-stu-name">${esc(r.studentName.toUpperCase())}</strong>
                    <div class="lm-stu-time-row">
                      <span>⏱ ${formatElapsedShort(r.elapsedSec)}</span>
                      ${r.deviceInfo ? `<span class="lm-os-mini">${esc(r.deviceInfo)}</span>` : ''}
                      ${!isAway ? '<span class="lm-badge-live">● LIVE</span>' : ''}
                    </div>
                    <div class="lm-stu-status-row">
                      ${
                        isAway
                          ? `<span class="lm-badge-away">↪ RỜI TRANG (${r.awaySec}s)</span>`
                          : r.fullscreenActive
                          ? '<span class="lm-badge-working">🔒 TOÀN MÀN HÌNH</span>'
                          : '<span class="lm-badge-working">● ĐANG LÀM BÀI</span>'
                      }
                      ${hasVio ? `<span class="lm-badge-error">⚠ LỖI: ${r.violationCount}</span>` : ''}
                    </div>
                  </div>
                </div>
                ${r.lastViolationReason ? `<div class="lm-stu-last-vio">🚨 ${esc(r.lastViolationReason)}</div>` : ''}
                <div class="lm-stu-metrics">
                  <span class="lm-m-q">${r.answeredCount}/${r.totalCount} CÂU</span>
                  <span class="lm-m-score">ĐIỂM: ${formatScoreTwo(r.liveScore)}</span>
                  <span class="lm-m-pct">${pct}%</span>
                </div>
                <div class="lm-progress-track">
                  <div class="lm-progress-fill ${hasVio ? 'is-danger' : isAway ? 'is-away' : ''}" style="width:${pct}%"></div>
                </div>
              </article>`;
          })
          .join('');
        $$('[data-lm-widx]', gridEl).forEach((card) => {
          card.addEventListener('click', () => {
            const item = workingRows[Number(card.dataset.lmWidx)];
            if (item) openLmStudentDetail(item, false);
          });
        });
      }
    }

    const subEl = $('#lmSubmittedList');
    if (subEl) {
      if (!submittedRows.length) {
        subEl.innerHTML = '<div class="lm-sub-empty">Chưa có bài nộp nào cho đề này.</div>';
      } else {
        subEl.innerHTML = submittedRows
          .map((r, idx) => {
            const isPass = r.score >= 5;
            return `
              <div class="lm-sub-card">
                <div class="lm-sub-left">
                  <strong class="lm-sub-name">${esc(r.studentName.toUpperCase())}</strong>
                  <div class="lm-sub-meta">
                    <span class="lm-cls-mini">${esc(r.className)}</span>
                    <span>⏱ ${formatElapsedShort(r.elapsedSec)}</span>
                    ${r.violationCount > 0 ? `<span class="lm-sub-vio">⚠ Lỗi: ${r.violationCount}</span>` : ''}
                  </div>
                </div>
                <div class="lm-sub-right">
                  <strong class="lm-sub-score ${isPass ? 'is-pass' : 'is-low'}">${formatScoreTwo(r.score)}</strong>
                  <button class="lm-eye-btn" data-lm-sidx="${idx}" type="button" title="Xem chi tiết bài làm">
                    <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>
                  </button>
                </div>
              </div>`;
          })
          .join('');
        $$('[data-lm-sidx]', subEl).forEach((btn) => {
          btn.addEventListener('click', () => {
            const item = submittedRows[Number(btn.dataset.lmSidx)];
            if (item) openLmStudentDetail(item, true);
          });
        });
      }
    }
  }

  function openLiveMonitorModal() {
    const modal = $('#liveMonitorModal');
    if (!modal) return;
    lmState.open = true;
    lmState.simAnchorTs = Date.now();
    populateLiveMonitorFilters();
    modal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
    renderLiveMonitorBoard(true);
    // Kéo ngay dữ liệu tươi từ Cloud / Vercel Live API khi vừa mở bảng Giám sát
    (async () => {
      if (window.GeoLiveCloud) {
        if (window.GeoLiveCloud.probeVercelApi) await window.GeoLiveCloud.probeVercelApi(true);
        if (window.GeoLiveCloud.isActive && window.GeoLiveCloud.isActive()) {
          const rows = await window.GeoLiveCloud.fetchAllSessions(true);
          if (rows && rows.length) Store.ingestCloudSubmissions(rows);
        }
      }
      if (lmState.open) {
        populateLiveMonitorFilters();
        renderLiveMonitorBoard(true);
      }
    })();
    if (lmState.timerId) clearInterval(lmState.timerId);
    lmState.timerId = setInterval(() => {
      if (lmState.open) renderLiveMonitorBoard();
    }, 1000);
  }

  function openLmCloudDrawer() {
    const drawer = $('#lmCloudDrawer');
    if (!drawer) return;
    const cfg = window.GeoLiveCloud ? window.GeoLiveCloud.getConfig() : { url: '', key: '' };
    if ($('#lmCloudUrlInput')) $('#lmCloudUrlInput').value = cfg.url || '';
    if ($('#lmCloudKeyInput')) $('#lmCloudKeyInput').value = cfg.key || '';
    if ($('#lmCloudTestStatus')) $('#lmCloudTestStatus').textContent = '';
    drawer.classList.remove('hidden');
  }

  function closeLiveMonitorModal() {
    lmState.open = false;
    $('#liveMonitorModal')?.classList.add('hidden');
    $('#lmDetailDrawer')?.classList.add('hidden');
    $('#lmCloudDrawer')?.classList.add('hidden');
    document.body.style.overflow = '';
    if (lmState.timerId) {
      clearInterval(lmState.timerId);
      lmState.timerId = null;
    }
  }

  // ==================== BỘ STUDIO NGÂN HÀNG CÂU HỎI & MA TRẬN SINH ĐỀ TỰ ĐỘNG ====================
  const bmState = {
    bankKind: 'mcq', // 'mcq' | 'tf' | 'sa'
    previewItems: [],
    previewMeta: null,
    activeMatrix: {
      id: 'mx-default-1846',
      title: 'Ma trận chuẩn TN THPT Địa lí 12 (18–4–6)',
      grade: '12',
      rows: [
        { topic: 'Vị trí địa lí & Phạm vi lãnh thổ', grade: '12', mcq_nb: 2, mcq_th: 1, mcq_vd: 1, tf_nb: 0, tf_th: 1, tf_vd: 0, sa_nb: 0, sa_th: 1, sa_vd: 0 },
        { topic: 'Thiên nhiên nhiệt đới ẩm gió mùa', grade: '12', mcq_nb: 2, mcq_th: 2, mcq_vd: 1, tf_nb: 0, tf_th: 1, tf_vd: 0, sa_nb: 0, sa_th: 1, sa_vd: 1 },
        { topic: 'Dân cư & Lao động Việt Nam', grade: '12', mcq_nb: 2, mcq_th: 1, mcq_vd: 1, tf_nb: 0, tf_th: 1, tf_vd: 0, sa_nb: 0, sa_th: 1, sa_vd: 1 },
        { topic: 'Các ngành & Vùng kinh tế Việt Nam', grade: '12', mcq_nb: 2, mcq_th: 2, mcq_vd: 1, tf_nb: 0, tf_th: 0, tf_vd: 1, sa_nb: 0, sa_th: 0, sa_vd: 1 }
      ]
    },
    generatedVariants: [],
    activeVariantIdx: 0,
    lastCommandNote: ''
  };

  function getDefaultPresetMatrix() {
    return {
      id: 'mx-preset-' + Date.now(),
      title: 'Ma trận chuẩn TN THPT Địa lí 12 (18–4–6)',
      grade: '12',
      createdAt: Store.getToday(),
      rows: [
        { topic: 'Vị trí địa lí & Phạm vi lãnh thổ', grade: '12', mcq_nb: 2, mcq_th: 1, mcq_vd: 1, tf_nb: 0, tf_th: 1, tf_vd: 0, sa_nb: 0, sa_th: 1, sa_vd: 0 },
        { topic: 'Thiên nhiên nhiệt đới ẩm gió mùa', grade: '12', mcq_nb: 2, mcq_th: 2, mcq_vd: 1, tf_nb: 0, tf_th: 1, tf_vd: 0, sa_nb: 0, sa_th: 1, sa_vd: 1 },
        { topic: 'Dân cư & Lao động Việt Nam', grade: '12', mcq_nb: 2, mcq_th: 1, mcq_vd: 1, tf_nb: 0, tf_th: 1, tf_vd: 0, sa_nb: 0, sa_th: 1, sa_vd: 1 },
        { topic: 'Các ngành & Vùng kinh tế Việt Nam', grade: '12', mcq_nb: 2, mcq_th: 2, mcq_vd: 1, tf_nb: 0, tf_th: 0, tf_vd: 1, sa_nb: 0, sa_th: 0, sa_vd: 1 }
      ]
    };
  }

  function renderBankMatrixStudio() {
    const strip = $('#bmBankSummaryStrip');
    if (!strip) return;
    const st = Store.getState();
    const totalMcq = getAllMcqQuestions().length;
    const totalTf = getAllTfQuestions().length;
    const totalSa = getAllSaQuestions().length;
    const gvMcq = (st.customMcqBank || []).length;
    const gvTf = (st.customTfBank || []).length;
    const gvSa = (st.customSaBank || []).length;
    const matrices = st.customMatrices || [];

    strip.innerHTML = `
      <div class="bm-kpi">
        <small>📝 Ngân hàng Trắc nghiệm</small>
        <strong>${totalMcq} câu</strong>
        <span>Cô tải lên: <b>${gvMcq}</b> · Hệ thống: ${totalMcq - gvMcq}</span>
      </div>
      <div class="bm-kpi">
        <small>⚖️ Ngân hàng Đúng / Sai</small>
        <strong>${totalTf} câu</strong>
        <span>Cô tải lên: <b>${gvTf}</b> · Hệ thống: ${totalTf - gvTf}</span>
      </div>
      <div class="bm-kpi">
        <small>🔢 Ngân hàng Trả lời ngắn</small>
        <strong>${totalSa} câu</strong>
        <span>Cô tải lên: <b>${gvSa}</b> · Hệ thống: ${totalSa - gvSa}</span>
      </div>
      <div class="bm-kpi is-accent">
        <small>📐 Ma trận đề đã lưu</small>
        <strong>${matrices.length} ma trận</strong>
        <span>Sẵn sàng sinh đề 1–4 mã đề tự động</span>
      </div>`;

    // Cập nhật nút chọn loại ngân hàng & hướng dẫn định dạng
    $$('#bmBankKindSwitch .mode-btn').forEach((b) =>
      b.classList.toggle('active', b.dataset.bmkind === bmState.bankKind)
    );
    const guide = $('#bmBankGuideBox');
    const pasteEl = $('#bmBankPasteArea');
    if (guide) {
      if (bmState.bankKind === 'mcq') {
        guide.innerHTML = `
          <strong>Quy ước Upload Bộ câu hỏi Trắc nghiệm (4 phương án A–B–C–D):</strong>
          <ul>
            <li>File Word (<code>.docx</code>): <u>Gạch chân đáp án đúng</u> (hoặc đặt dấu <code>*</code> trước chữ cái, VD: <code>*A.</code>, hoặc ghi <code>Đáp án: A</code>).</li>
            <li>Có thể gắn mức độ ngay đầu câu: <code>[NB]</code> Nhận biết · <code>[TH]</code> Thông hiểu · <code>[VD]</code> Vận dụng · dòng <code>Lời giải: ...</code> (tùy chọn).</li>
          </ul>`;
        if (pasteEl) pasteEl.placeholder = 'Câu 1: [NB] Nước ta nằm ở múi giờ số mấy?\nA. Múi giờ 6\n*B. Múi giờ 7\nC. Múi giờ 8\nD. Múi giờ 9\nLời giải: Việt Nam thuộc múi giờ UTC+7.';
      } else if (bmState.bankKind === 'tf') {
        guide.innerHTML = `
          <strong>Quy ước Upload Bộ câu hỏi Đúng / Sai (4 ý a, b, c, d):</strong>
          <ul>
            <li>File Word (<code>.docx</code>): <u>Gạch chân các ý Đúng</u>, các ý không gạch chân tự tính là Sai.</li>
            <li>Dán văn bản: Đánh dấu ý đúng bằng <code>*a)</code> hoặc ghi <code>(Đ)</code> / <code>(S)</code> ở cuối mỗi ý.</li>
          </ul>`;
        if (pasteEl) pasteEl.placeholder = 'Câu 1: [TH] Cho thông tin về khí hậu nước ta:\na) Nhiệt độ TB năm trên 20°C. (Đ)\nb) Lượng mưa trung bình dưới 500 mm. (S)\nc) Gió mùa Đông Bắc gây mùa đông lạnh ở miền Bắc. (Đ)\nd) Khí hậu đồng nhất từ Bắc vào Nam. (S)';
      } else {
        guide.innerHTML = `
          <strong>Quy ước Upload Bài tập Trả lời ngắn (Đáp số ≤ 4 kí tự):</strong>
          <ul>
            <li>Bắt đầu bằng <code>Câu 1:</code> / <code>Bài 1:</code>, sau đó ghi <code>Đáp án: 55,6</code> (hoặc <code>Đáp số: 300</code>).</li>
            <li>Hệ thống tự chuẩn hóa dấu phẩy/dấu chấm (<code>55,6</code> và <code>55.6</code> đều chấm đúng).</li>
          </ul>`;
        if (pasteEl) pasteEl.placeholder = 'Câu 1: [VD] Diện tích 4 500 km², dân số 1,35 triệu người. Tính mật độ dân số (người/km²).\nĐáp án: 300\nLời giải: 1 350 000 / 4 500 = 300 người/km².';
      }
    }

    // Danh sách các bộ câu hỏi đã upload theo loại đang chọn
    const batchWrap = $('#bmSavedBatchesList');
    if (batchWrap) {
      const keyMap = { mcq: 'customMcqBank', tf: 'customTfBank', sa: 'customSaBank' };
      const pool = st[keyMap[bmState.bankKind]] || [];
      const groups = new Map();
      pool.forEach((q) => {
        const bid = q.batchId || 'default';
        if (!groups.has(bid)) {
          groups.set(bid, { batchId: bid, title: q.batchTitle || q.topic || 'Bộ câu hỏi GV', grade: q.grade || '12', date: q.uploadedAt || '', count: 0 });
        }
        groups.get(bid).count += 1;
      });
      const list = Array.from(groups.values());
      if (!list.length) {
        batchWrap.innerHTML = '<p class="muted small">Chưa có bộ câu hỏi riêng nào cho dạng này. Cô có thể chọn file Word/Text hoặc bấm <strong>✨ Nạp thử bộ mẫu</strong> bên trái.</p>';
      } else {
        batchWrap.innerHTML = list
          .map(
            (g) => `
            <div class="bm-batch-row">
              <div>
                <strong>${esc(g.title)}</strong>
                <div class="small muted"><span class="pill-soft ${gradePillClass(g.grade)}" style="padding:1px 6px;font-size:0.7rem;">Địa ${esc(g.grade)}</span> · <strong>${g.count} câu</strong>${g.date ? ' · ' + formatDateVN(g.date) : ''}</div>
              </div>
              <button type="button" class="btn btn-danger-outline btn-sm" data-bm-del-batch="${esc(g.batchId)}">Xóa</button>
            </div>`
          )
          .join('');
        $$('[data-bm-del-batch]', batchWrap).forEach((btn) => {
          btn.addEventListener('click', () => {
            Store.deleteBankBatch(bmState.bankKind, btn.dataset.bmDelBatch);
            toast('Đã xóa bộ câu hỏi khỏi Ngân hàng.');
            renderBankMatrixStudio();
          });
        });
      }
    }

    // Render Preview câu hỏi vừa đọc (nếu có)
    renderBankPreviewBox();
    // Render Bảng Ma trận có thể chỉnh sửa trực tiếp
    renderMatrixEditorTable();
    // Render danh sách Ma trận đã lưu & Dropdown chọn Ma trận cho bước Ra lệnh
    renderSavedMatricesSelectors();
    // Render kết quả đề vừa sinh (nếu có)
    renderGeneratedExamStage();
  }

  function renderBankPreviewBox() {
    const box = $('#bmBankPreviewBox');
    const listEl = $('#bmBankPreviewList');
    const metaEl = $('#bmBankPreviewMeta');
    if (!box || !listEl) return;
    const items = bmState.previewItems || [];
    if (!items.length) {
      box.classList.add('hidden');
      return;
    }
    box.classList.remove('hidden');
    const kindNames = { mcq: 'Trắc nghiệm 4 phương án', tf: 'Đúng / Sai (4 ý)', sa: 'Trả lời ngắn' };
    if (metaEl) {
      metaEl.textContent = `Đã đọc ${items.length} câu (${kindNames[bmState.bankKind]}) · Khối ${bmState.previewMeta?.grade || '12'} · Chuyên đề: ${bmState.previewMeta?.topic || ''}`;
    }
    const letters = ['A', 'B', 'C', 'D'];
    listEl.innerHTML = items
      .slice(0, 12)
      .map((q, idx) => {
        const mc = countQuestionMedia(q);
        const mTag = (mc.tables ? ` <span class="geo-media-tag is-tbl">📊 ${mc.tables} bảng</span>` : '') + (mc.images ? ` <span class="geo-media-tag is-img">📈 ${mc.images} biểu đồ</span>` : '');
        if (bmState.bankKind === 'mcq') {
          return `
            <div class="bm-prev-item">
              ${renderRichQuestionTextAndMedia(q, q.stem, { stemTag: 'div', stemClass: 'bm-prev-stem', prefixHtml: `<strong>Câu ${idx + 1} [${esc(q.level)}]:</strong>${mTag} `, compact: true })}
              <div class="small muted">Đáp án đúng: <strong style="color:#047857;">${letters[q.answer]}. ${esc((q.options || [])[q.answer] || '')}</strong></div>
            </div>`;
        }
        if (bmState.bankKind === 'tf') {
          return `
            <div class="bm-prev-item">
              ${renderRichQuestionTextAndMedia(q, q.context || q.title, { stemTag: 'div', stemClass: 'bm-prev-stem', prefixHtml: `<strong>Câu ${idx + 1} [${esc(q.level)}]:</strong>${mTag} `, compact: true })}
              <div class="small muted">${(q.statements || []).map((s) => `${s.key}) <b>${s.answer ? 'Đúng' : 'Sai'}</b>`).join(' · ')}</div>
            </div>`;
        }
        return `
          <div class="bm-prev-item">
            ${renderRichQuestionTextAndMedia(q, q.stem, { stemTag: 'div', stemClass: 'bm-prev-stem', prefixHtml: `<strong>Câu ${idx + 1} [${esc(q.level)}]:</strong>${mTag} `, compact: true })}
            <div class="small muted">Đáp số chuẩn: <strong style="color:#047857;">${esc(q.displayAnswer)}</strong></div>
          </div>`;
      })
      .join('') + (items.length > 12 ? `<p class="muted small" style="margin:6px 0 0;">... và còn ${items.length - 12} câu nữa sẵn sàng lưu.</p>` : '');
  }

  function calcMatrixTotals(rows) {
    const t = { mcq: 0, tf: 0, sa: 0, nb: 0, th: 0, vd: 0 };
    (rows || []).forEach((r) => {
      const mNb = Number(r.mcq_nb) || 0, mTh = Number(r.mcq_th) || 0, mVd = Number(r.mcq_vd) || 0;
      const tNb = Number(r.tf_nb) || 0, tTh = Number(r.tf_th) || 0, tVd = Number(r.tf_vd) || 0;
      const sNb = Number(r.sa_nb) || 0, sTh = Number(r.sa_th) || 0, sVd = Number(r.sa_vd) || 0;
      t.mcq += mNb + mTh + mVd;
      t.tf += tNb + tTh + tVd;
      t.sa += sNb + sTh + sVd;
      t.nb += mNb + tNb + sNb;
      t.th += mTh + tTh + sTh;
      t.vd += mVd + tVd + sVd;
    });
    t.totalQ = t.mcq + t.tf + t.sa;
    t.totalPts = Number((t.mcq * 0.25 + t.tf * 1.0 + t.sa * 0.25).toFixed(2));
    return t;
  }

  function renderMatrixEditorTable() {
    const wrap = $('#bmMatrixTableWrap');
    if (!wrap) return;
    const mx = bmState.activeMatrix || getDefaultPresetMatrix();
    if ($('#bmMatrixTitleInput') && document.activeElement !== $('#bmMatrixTitleInput')) {
      $('#bmMatrixTitleInput').value = mx.title || '';
    }
    if ($('#bmMatrixGradeInput')) $('#bmMatrixGradeInput').value = mx.grade || '12';

    const totals = calcMatrixTotals(mx.rows);
    const numInput = (rIdx, field, val) =>
      `<input type="number" min="0" max="40" class="bm-mx-num" data-mx-row="${rIdx}" data-mx-field="${field}" value="${Number(val) || 0}" aria-label="${field}" />`;

    wrap.innerHTML = `
      <div class="table-responsive">
        <table class="data-table bm-matrix-table">
          <thead>
            <tr>
              <th rowspan="2" style="min-width:190px;">Chuyên đề / Nội dung kiến thức</th>
              <th rowspan="2" style="width:74px;">Khối</th>
              <th colspan="3" style="text-align:center;background:#eff6ff;color:#1d4ed8;">Phần I · Trắc nghiệm (0,25đ)</th>
              <th colspan="3" style="text-align:center;background:#f0fdf4;color:#047857;">Phần II · Đúng/Sai (1,0đ)</th>
              <th colspan="3" style="text-align:center;background:#fff7ed;color:#c2410c;">Phần III · Trả lời ngắn (0,25đ)</th>
              <th rowspan="2" style="width:52px;">Xóa</th>
            </tr>
            <tr>
              <th>NB</th><th>TH</th><th>VD</th>
              <th>NB</th><th>TH</th><th>VD</th>
              <th>NB</th><th>TH</th><th>VD</th>
            </tr>
          </thead>
          <tbody>
            ${(mx.rows || [])
              .map(
                (r, idx) => `
                <tr>
                  <td><input type="text" class="text-input bm-mx-topic" data-mx-row="${idx}" data-mx-field="topic" value="${esc(r.topic)}" /></td>
                  <td>
                    <select class="select-input bm-mx-grade" data-mx-row="${idx}" data-mx-field="grade">
                      <option value="12" ${String(r.grade) === '12' ? 'selected' : ''}>12</option>
                      <option value="11" ${String(r.grade) === '11' ? 'selected' : ''}>11</option>
                      <option value="10" ${String(r.grade) === '10' ? 'selected' : ''}>10</option>
                      <option value="all" ${String(r.grade) === 'all' ? 'selected' : ''}>All</option>
                    </select>
                  </td>
                  <td>${numInput(idx, 'mcq_nb', r.mcq_nb)}</td>
                  <td>${numInput(idx, 'mcq_th', r.mcq_th)}</td>
                  <td>${numInput(idx, 'mcq_vd', r.mcq_vd)}</td>
                  <td>${numInput(idx, 'tf_nb', r.tf_nb)}</td>
                  <td>${numInput(idx, 'tf_th', r.tf_th)}</td>
                  <td>${numInput(idx, 'tf_vd', r.tf_vd)}</td>
                  <td>${numInput(idx, 'sa_nb', r.sa_nb)}</td>
                  <td>${numInput(idx, 'sa_th', r.sa_th)}</td>
                  <td>${numInput(idx, 'sa_vd', r.sa_vd)}</td>
                  <td><button type="button" class="btn btn-danger-outline btn-sm" data-mx-del-row="${idx}" title="Xóa dòng">&times;</button></td>
                </tr>`
              )
              .join('')}
          </tbody>
        </table>
      </div>
      <div class="bm-matrix-totals">
        <span>📝 Phần I (TN): <strong>${totals.mcq} câu</strong> (${(totals.mcq * 0.25).toFixed(2).replace('.', ',')}đ)</span>
        <span>⚖️ Phần II (Đ/S): <strong>${totals.tf} câu</strong> (${totals.tf.toFixed(1).replace('.', ',')}đ)</span>
        <span>🔢 Phần III (TLN): <strong>${totals.sa} câu</strong> (${(totals.sa * 0.25).toFixed(2).replace('.', ',')}đ)</span>
        <span>📊 Tổng: <strong>${totals.totalQ} câu · ${String(totals.totalPts).replace('.', ',')} điểm</strong> (NB: ${totals.nb} · TH: ${totals.th} · VD: ${totals.vd})</span>
      </div>`;

    $$('[data-mx-row][data-mx-field]', wrap).forEach((inp) => {
      inp.addEventListener('change', () => {
        const idx = Number(inp.dataset.mxRow);
        const field = inp.dataset.mxField;
        if (!bmState.activeMatrix.rows[idx]) return;
        bmState.activeMatrix.rows[idx][field] =
          field === 'topic' || field === 'grade' ? inp.value : Math.max(0, parseInt(inp.value, 10) || 0);
        renderMatrixEditorTable();
      });
    });
    $$('[data-mx-del-row]', wrap).forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.dataset.mxDelRow);
        bmState.activeMatrix.rows.splice(idx, 1);
        renderMatrixEditorTable();
      });
    });
  }

  function renderSavedMatricesSelectors() {
    const st = Store.getState();
    const saved = st.customMatrices || [];
    const chipsEl = $('#bmSavedMatricesChips');
    if (chipsEl) {
      chipsEl.innerHTML = !saved.length
        ? '<span class="muted small">Chưa có ma trận lưu riêng — đang dùng bảng ma trận phía trên.</span>'
        : `<span class="small muted">Ma trận đã lưu:</span>` +
          saved
            .map(
              (m) => `
              <span class="bm-mx-chip ${bmState.activeMatrix && bmState.activeMatrix.id === m.id ? 'is-active' : ''}">
                <button type="button" data-bm-load-mx="${esc(m.id)}">📐 ${esc(m.title)}</button>
                <button type="button" class="bm-mx-chip-x" data-bm-del-mx="${esc(m.id)}" title="Xóa ma trận">&times;</button>
              </span>`
            )
            .join('');
      $$('[data-bm-load-mx]', chipsEl).forEach((b) => {
        b.addEventListener('click', () => {
          const found = saved.find((x) => x.id === b.dataset.bmLoadMx);
          if (found) {
            bmState.activeMatrix = JSON.parse(JSON.stringify(found));
            renderMatrixEditorTable();
            renderSavedMatricesSelectors();
            toast(`📐 Đã nạp Ma trận "${found.title}"!`, 'success');
          }
        });
      });
      $$('[data-bm-del-mx]', chipsEl).forEach((b) => {
        b.addEventListener('click', () => {
          Store.deleteCustomMatrix(b.dataset.bmDelMx);
          toast('Đã xóa ma trận khỏi danh sách.');
          renderBankMatrixStudio();
        });
      });
    }

    const sel = $('#bmGenMatrixSelect');
    if (sel) {
      const curTitle = (bmState.activeMatrix && bmState.activeMatrix.title) || 'Ma trận đang chỉnh sửa';
      const opts = [
        `<option value="__current__">📐 Ma trận đang mở trên bảng: ${esc(curTitle)}</option>`,
        ...saved.map((m) => `<option value="${esc(m.id)}">💾 ${esc(m.title)} (${calcMatrixTotals(m.rows).totalQ} câu)</option>`)
      ];
      sel.innerHTML = opts.join('');
    }
  }

  function scoreTopicMatch(q, targetTopic, targetGrade, targetLevel, preferTeacher) {
    let score = 0;
    const qTopic = stripAccents((q.topic || '') + ' ' + (q.stem || '') + ' ' + (q.context || '') + ' ' + (q.title || ''));
    const tWords = stripAccents(targetTopic || '').split(/[^a-z0-9]+/).filter((w) => w.length >= 2);
    let hits = 0;
    tWords.forEach((w) => {
      if (qTopic.includes(w)) hits++;
    });
    if (tWords.length && hits > 0) score += Math.round((hits / tWords.length) * 50);
    if (targetGrade && targetGrade !== 'all' && String(q.grade || '12') === String(targetGrade)) score += 20;
    if (targetLevel && stripAccents(q.level || '') === stripAccents(targetLevel)) score += 15;
    if (preferTeacher && q.source === 'teacher_bank') score += 35;
    return score;
  }

  function shuffleMcqOptions(q) {
    const opts = Array.isArray(q.options) ? q.options.slice(0, 4) : [];
    if (opts.length < 2) return Object.assign({}, q);
    const tagged = opts.map((text, idx) => ({ text, isRight: idx === Number(q.answer) }));
    const mixed = xShuffle(tagged);
    const newAns = mixed.findIndex((x) => x.isRight);
    return Object.assign({}, q, {
      options: mixed.map((x) => x.text),
      answer: newAns >= 0 ? newAns : 0
    });
  }

  function parseNaturalExamCommand(rawCmd, baseMatrix) {
    const cmd = String(rawCmd || '').trim();
    const norm = stripAccents(cmd);
    const opts = {
      variantCount: Number($('#bmGenVariantCount')?.value || 1),
      title: ($('#bmGenTitleInput')?.value || '').trim() || (baseMatrix && baseMatrix.title) || 'Đề kiểm tra Địa lí',
      preferTeacher: Boolean($('#bmPreferTeacherBank')?.checked),
      shuffleExam: Boolean($('#bmShuffleExam')?.checked),
      overrideMatrix: null,
      summaryNote: ''
    };
    if (!cmd) return opts;

    const varMatch = norm.match(/(\d+)\s*(?:ma\s*de|de\s*thi|de\b)/);
    if (varMatch) {
      const n = Math.min(6, Math.max(1, parseInt(varMatch[1], 10)));
      opts.variantCount = n;
      if ($('#bmGenVariantCount')) {
        const allowed = ['1', '2', '4'].includes(String(n)) ? String(n) : '4';
        $('#bmGenVariantCount').value = allowed;
      }
    }
    const titleMatch = cmd.match(/(?:tên|ten|tiêu đề|tieu de)\s*[:\-]?\s*([^,;]+)$/i);
    if (titleMatch && titleMatch[1].trim()) {
      opts.title = titleMatch[1].trim();
      if ($('#bmGenTitleInput')) $('#bmGenTitleInput').value = opts.title;
    }
    if (norm.includes('uu tien') || norm.includes('vua upload') || norm.includes('cua co') || norm.includes('giao vien upload')) {
      opts.preferTeacher = true;
      if ($('#bmPreferTeacherBank')) $('#bmPreferTeacherBank').checked = true;
    }
    if (norm.includes('khong tron') || norm.includes('giu nguyen thu tu')) {
      opts.shuffleExam = false;
      if ($('#bmShuffleExam')) $('#bmShuffleExam').checked = false;
    } else if (norm.includes('xao tron') || norm.includes('tron cau') || norm.includes('tron dap an')) {
      opts.shuffleExam = true;
      if ($('#bmShuffleExam')) $('#bmShuffleExam').checked = true;
    }

    // Nếu lệnh yêu cầu số câu cụ thể (VD: "12 câu trắc nghiệm 2 câu đúng sai 2 câu trả lời ngắn")
    const tnM = norm.match(/(\d+)\s*(?:cau\s*)?(?:trac nghiem|tn)\b/);
    const dsM = norm.match(/(\d+)\s*(?:cau\s*)?(?:dung\s*sai|ds)\b/);
    const tlnM = norm.match(/(\d+)\s*(?:cau\s*)?(?:tra loi ngan|tln)\b/);
    if (tnM || dsM || tlnM) {
      const tn = tnM ? parseInt(tnM[1], 10) : 0;
      const ds = dsM ? parseInt(dsM[1], 10) : 0;
      const tln = tlnM ? parseInt(tlnM[1], 10) : 0;
      const gradeM = norm.match(/(?:dia|lop|khoi)\s*(10|11|12)/);
      const g = gradeM ? gradeM[1] : (baseMatrix && baseMatrix.grade) || '12';
      opts.overrideMatrix = {
        id: 'mx-cmd-' + Date.now(),
        title: opts.title,
        grade: g,
        rows: [
          {
            topic: 'Tổng hợp theo lệnh giáo viên',
            grade: g,
            mcq_nb: Math.ceil(tn * 0.5),
            mcq_th: Math.floor(tn * 0.35),
            mcq_vd: Math.max(0, tn - Math.ceil(tn * 0.5) - Math.floor(tn * 0.35)),
            tf_nb: 0, tf_th: ds, tf_vd: 0,
            sa_nb: 0, sa_th: Math.floor(tln / 2), sa_vd: tln - Math.floor(tln / 2)
          }
        ]
      };
    }

    opts.summaryNote = `Đã thực thi lệnh: "${cmd}" → Sinh ${opts.variantCount} mã đề${opts.preferTeacher ? ' · Ưu tiên ngân hàng GV' : ''}${opts.shuffleExam ? ' · Xáo trộn câu & đáp án' : ''}.`;
    return opts;
  }

  function assembleSingleExamFromMatrix(matrix, opts, variantCode) {
    const allMcq = getAllMcqQuestions();
    const allTf = getAllTfQuestions();
    const allSa = getAllSaQuestions();
    const usedMcq = new Set();
    const usedTf = new Set();
    const usedSa = new Set();

    let exactMatched = 0;
    let fallbackCount = 0;
    let teacherBankUsed = 0;

    const pickFromPool = (pool, usedSet, count, topic, grade, level) => {
      const picked = [];
      for (let i = 0; i < count; i++) {
        const candidates = pool
          .filter((q) => !usedSet.has(q.id))
          .map((q) => ({ q, s: scoreTopicMatch(q, topic, grade, level, opts.preferTeacher) + Math.random() * 6 }))
          .sort((a, b) => b.s - a.s);
        let chosen = candidates[0] ? candidates[0].q : null;
        if (!chosen && pool.length) {
          // Nếu kho ít câu hơn yêu cầu, lấy vòng lại để đủ số câu ma trận
          chosen = pool[(usedSet.size + i) % pool.length];
          fallbackCount++;
        } else if (chosen) {
          if (candidates[0].s >= 25) exactMatched++;
          else fallbackCount++;
        }
        if (chosen) {
          usedSet.add(chosen.id);
          if (chosen.source === 'teacher_bank') teacherBankUsed++;
          picked.push(Object.assign({}, chosen, { matrixTopic: topic, matrixLevel: level }));
        }
      }
      return picked;
    };

    let part1 = [];
    let part2 = [];
    let part3 = [];

    (matrix.rows || []).forEach((row) => {
      const g = row.grade || matrix.grade || '12';
      part1.push(...pickFromPool(allMcq, usedMcq, Number(row.mcq_nb) || 0, row.topic, g, 'Nhận biết'));
      part1.push(...pickFromPool(allMcq, usedMcq, Number(row.mcq_th) || 0, row.topic, g, 'Thông hiểu'));
      part1.push(...pickFromPool(allMcq, usedMcq, Number(row.mcq_vd) || 0, row.topic, g, 'Vận dụng'));

      part2.push(...pickFromPool(allTf, usedTf, Number(row.tf_nb) || 0, row.topic, g, 'Nhận biết'));
      part2.push(...pickFromPool(allTf, usedTf, Number(row.tf_th) || 0, row.topic, g, 'Thông hiểu'));
      part2.push(...pickFromPool(allTf, usedTf, Number(row.tf_vd) || 0, row.topic, g, 'Vận dụng'));

      part3.push(...pickFromPool(allSa, usedSa, Number(row.sa_nb) || 0, row.topic, g, 'Nhận biết'));
      part3.push(...pickFromPool(allSa, usedSa, Number(row.sa_th) || 0, row.topic, g, 'Thông hiểu'));
      part3.push(...pickFromPool(allSa, usedSa, Number(row.sa_vd) || 0, row.topic, g, 'Vận dụng'));
    });

    if (opts.shuffleExam) {
      part1 = xShuffle(part1).map((q) => shuffleMcqOptions(q));
      part2 = xShuffle(part2);
      part3 = xShuffle(part3);
    }

    const suffix = opts.variantCount > 1 ? ` — Mã đề ${variantCode}` : '';
    return {
      id: `mxexam-${Date.now()}-${variantCode}`,
      code: variantCode,
      title: `${opts.title}${suffix}`,
      grade: matrix.grade || '12',
      createdAt: Store.getToday(),
      part1,
      part2,
      part3,
      report: {
        total: part1.length + part2.length + part3.length,
        exactMatched,
        fallbackCount,
        teacherBankUsed
      }
    };
  }

  function convertChartImgSrcToBwPattern(src) {
    return new Promise((resolve) => {
      if (!src) return resolve(src);
      // Biểu đồ SVG đen trắng có kí hiệu gốc của Word đã chuẩn in ấn -> giữ nguyên vector sắc nét
      if (src.startsWith('data:image/svg+xml') && (src.includes('bwch') || src.includes('bwpie'))) {
        return resolve(src);
      }
      let doneFlag = false;
      const finish = (out) => {
        if (doneFlag) return;
        doneFlag = true;
        resolve(out);
      };
      const timer = setTimeout(() => finish(src), 3500);
      const img = new Image();
      img.onload = () => {
        clearTimeout(timer);
        try {
          const w = img.naturalWidth || img.width || 0;
          const h = img.naturalHeight || img.height || 0;
          if (!w || !h) return finish(src);
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d', { willReadFrequently: true });
          if (!ctx) return finish(src);
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(img, 0, 0, w, h);
          const imgData = ctx.getImageData(0, 0, w, h);
          const d = imgData.data;
          const total = w * h;
          const bucketMap = new Int8Array(total);
          bucketMap.fill(-1);
          const hueOrder = [];
          const hueToPat = {};

          // Bước 1: Phân loại từng điểm ảnh theo màu bão hòa (phân biệt các chuỗi màu để gán kí hiệu đen trắng khác nhau)
          for (let i = 0; i < total; i++) {
            const p = i * 4;
            const r = d[p], g = d[p + 1], b = d[p + 2];
            const mx = Math.max(r, g, b);
            const mn = Math.min(r, g, b);
            const sat = mx - mn;
            if (sat >= 36 && mx >= 45 && mn <= 225) {
              let hue = 0;
              if (mx === r) hue = ((g - b) / sat) * 60;
              else if (mx === g) hue = (2 + (b - r) / sat) * 60;
              else hue = (4 + (r - g) / sat) * 60;
              if (hue < 0) hue += 360;
              const hBin = Math.floor(hue / 30) % 12;
              if (hueToPat[hBin] === undefined) {
                hueToPat[hBin] = hueOrder.length;
                hueOrder.push(hBin);
              }
              bucketMap[i] = hueToPat[hBin];
            }
          }

          // Bước 2: Chuyển toàn bộ sang Đen Trắng chuẩn in ấn + gán họa tiết kí hiệu cho từng nhóm màu + viền đen sắc nét
          const isPatternInk = (patIdx, x, y) => {
            const k = patIdx % 7;
            if (k === 0) return ((x + y) % 8) < 2; // Gạch chéo phải ///
            if (k === 1) return (y % 6) < 2; // Gạch ngang ===
            if (k === 2) return (x % 7) < 2 && (y % 7) < 2; // Chấm bi • •
            if (k === 3) return (x % 8) < 1 || (y % 8) < 1; // Kẻ lưới ca-rô ###
            if (k === 4) return (x % 6) < 2; // Gạch dọc |||
            if (k === 5) return (((x - y) % 8) + 8) % 8 < 2; // Gạch chéo trái \\\
            return true; // Đen đậm
          };

          for (let y = 0; y < h; y++) {
            for (let x = 0; x < w; x++) {
              const i = y * w + x;
              const p = i * 4;
              const pat = bucketMap[i];
              if (pat >= 0) {
                const isEdge =
                  x === 0 || y === 0 || x === w - 1 || y === h - 1 ||
                  bucketMap[i - 1] !== pat || bucketMap[i + 1] !== pat ||
                  bucketMap[i - w] !== pat || bucketMap[i + w] !== pat;
                const ink = isEdge || isPatternInk(pat, x, y);
                const v = ink ? 0 : 255;
                d[p] = v; d[p + 1] = v; d[p + 2] = v; d[p + 3] = 255;
              } else {
                const lum = 0.299 * d[p] + 0.587 * d[p + 1] + 0.114 * d[p + 2];
                const v = lum > 228 ? 255 : lum < 125 ? 0 : Math.round(((lum - 125) / 103) * 215);
                d[p] = v; d[p + 1] = v; d[p + 2] = v; d[p + 3] = 255;
              }
            }
          }
          ctx.putImageData(imgData, 0, 0);
          finish(canvas.toDataURL('image/png'));
        } catch (_) {
          finish(src);
        }
      };
      img.onerror = () => {
        clearTimeout(timer);
        finish(src);
      };
      img.src = src;
    });
  }

  async function convertExamPdfChartsToBw(rootEl) {
    if (!rootEl) return;
    const imgs = Array.from(rootEl.querySelectorAll('img.geo-q-chart-img'));
    for (let i = 0; i < imgs.length; i++) {
      const im = imgs[i];
      if (!im || im.dataset.bwConverted === '1') continue;
      const bwSrc = await convertChartImgSrcToBwPattern(im.getAttribute('src') || '');
      if (bwSrc) {
        im.src = bwSrc;
        im.dataset.bwConverted = '1';
      }
    }
  }

  function openGeneratedExamPdf(examObj) {
    const modal = $('#pdfReportModal');
    const sheet = $('#pdfReportSheet');
    if (!modal || !sheet || !examObj) return;
    const letters = ['A', 'B', 'C', 'D'];
    const p1 = examObj.part1 || [];
    const p2 = examObj.part2 || [];
    const p3 = examObj.part3 || [];
    const examTitle = String(examObj.title || 'ĐỀ KIỂM TRA ĐỊA LÍ THPT').trim();

    sheet.innerHTML = `
      <div class="geo-exam-pdf-doc">
        <div class="geo-exam-pdf-block geo-exam-pdf-top">
          <h2 class="geo-exam-pdf-main-title">${esc(examTitle)}</h2>
          <div class="geo-exam-pdf-student-row">
            <span>Họ và tên học sinh: ....................................................................................</span>
            <span>Lớp: ..........................</span>
          </div>
        </div>

        ${
          p1.length
            ? `<div class="geo-exam-pdf-block"><h4 class="geo-exam-pdf-part-title">PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (${p1.length} câu)</h4></div>` +
              p1
                .map((q, i) => {
                  const optsArr = q.options || [];
                  const maxOptLen = optsArr.reduce((mx, o) => Math.max(mx, String(o || '').trim().length), 0);
                  const hasNewline = optsArr.some((o) => String(o || '').includes('\n'));
                  const optLayoutCls =
                    hasNewline || maxOptLen > 38
                      ? 'geo-exam-pdf-opts is-1col'
                      : maxOptLen <= 14
                        ? 'geo-exam-pdf-opts is-4col'
                        : 'geo-exam-pdf-opts is-2col';
                  return `
                  <div class="geo-exam-pdf-block geo-exam-pdf-q">
                    ${renderRichQuestionTextAndMedia(q, q.stem, { stemTag: 'div', stemClass: '', prefixHtml: `<strong>Câu ${i + 1}:</strong> `, compact: true, forPrint: true })}
                    <div class="${optLayoutCls}">
                      ${optsArr.map((o, oi) => `<div><strong>${letters[oi]}.</strong> ${esc(o)}</div>`).join('')}
                    </div>
                  </div>`;
                })
                .join('')
            : ''
        }

        ${
          p2.length
            ? `<div class="geo-exam-pdf-block"><h4 class="geo-exam-pdf-part-title">PHẦN II. Câu trắc nghiệm đúng sai (${p2.length} câu)</h4></div>` +
              p2
                .map(
                  (q, i) => `
                  <div class="geo-exam-pdf-block geo-exam-pdf-q">
                    ${renderRichQuestionTextAndMedia(q, q.context || q.title || '', { stemTag: 'div', stemClass: '', prefixHtml: `<strong>Câu ${i + 1}:</strong> `, compact: true, forPrint: true })}
                    ${(q.statements || []).map((s) => `<div style="padding-left:14px;margin-top:2px;"><strong>${s.key})</strong> ${esc(s.text)}</div>`).join('')}
                  </div>`
                )
                .join('')
            : ''
        }

        ${
          p3.length
            ? `<div class="geo-exam-pdf-block"><h4 class="geo-exam-pdf-part-title">PHẦN III. Câu trắc nghiệm trả lời ngắn (${p3.length} câu)</h4></div>` +
              p3
                .map(
                  (q, i) => `
                  <div class="geo-exam-pdf-block geo-exam-pdf-q">
                    ${renderRichQuestionTextAndMedia(q, q.stem, { stemTag: 'div', stemClass: '', prefixHtml: `<strong>Câu ${i + 1}:</strong> `, compact: true, forPrint: true })}
                    <div style="padding-left:14px;margin-top:3px;color:#000000;">Đáp số: ........................</div>
                  </div>`
                )
                .join('')
            : ''
        }

        <div class="geo-exam-pdf-block geo-exam-pdf-end">
          <div style="text-align:center;font-style:italic;margin:10px 0 4px;color:#000000;">— HẾT —</div>
        </div>

        <div class="geo-exam-pdf-block geo-exam-pdf-answer-key" data-force-new-page="1">
          <h3 class="geo-exam-pdf-ans-title">ĐÁP ÁN — ${esc(examTitle)}</h3>
          <div class="geo-exam-pdf-ans-body">
            ${p1.length ? `<div><strong>Phần I (Trắc nghiệm):</strong> ${p1.map((q, i) => `${i + 1}${letters[q.answer] || 'A'}`).join(' · ')}</div>` : ''}
            ${p2.length ? `<div style="margin-top:6px;"><strong>Phần II (Đúng / Sai):</strong> ${p2.map((q, i) => `Câu ${i + 1} (${(q.statements || []).map((s) => `${s.key}:${s.answer ? 'Đ' : 'S'}`).join(', ')})`).join(' | ')}</div>` : ''}
            ${p3.length ? `<div style="margin-top:6px;"><strong>Phần III (Trả lời ngắn):</strong> ${p3.map((q, i) => `Câu ${i + 1}: ${q.displayAnswer || (q.acceptedText && q.acceptedText[0]) || ''}`).join(' · ')}</div>` : ''}
          </div>
        </div>
      </div>`;
    modal.classList.remove('hidden');
    convertExamPdfChartsToBw(sheet);
  }

  function renderGeneratedExamStage() {
    const stage = $('#bmGeneratedStage');
    if (!stage) return;
    const vars = bmState.generatedVariants || [];
    if (!vars.length) {
      stage.classList.add('hidden');
      return;
    }
    stage.classList.remove('hidden');
    const activeIdx = Math.min(bmState.activeVariantIdx || 0, vars.length - 1);
    const active = vars[activeIdx];
    const letters = ['A', 'B', 'C', 'D'];

    stage.innerHTML = `
      <div class="bm-gen-banner">
        <div>
          <strong>✅ Web đã sinh thành công ${vars.length} mã đề từ Ma trận!</strong>
          <div class="small muted">${esc(bmState.lastCommandNote || '')} · Khớp chuẩn chuyên đề: <strong>${active.report.exactMatched}/${active.report.total} câu</strong> · Dùng câu cô upload: <strong>${active.report.teacherBankUsed} câu</strong></div>
        </div>
        <div class="btn-row">
          <button type="button" class="btn btn-primary btn-sm" id="bmPublishAllVariantsBtn">🚀 Đăng ${vars.length > 1 ? `tất cả ${vars.length} mã đề` : 'đề này'} cho Học sinh thi</button>
          <button type="button" class="btn btn-orange btn-sm" id="bmDownloadActiveDocxBtn">📄 Tải Word (.docx) Mã ${esc(active.code)}</button>
          <button type="button" class="btn btn-outline btn-sm" id="bmPrintActivePdfBtn">🖨️ Xuất Đề PDF (A4)</button>
        </div>
      </div>

      ${
        vars.length > 1
          ? `<div class="mode-switch" style="margin:10px 0;">
              ${vars.map((v, i) => `<button type="button" class="mode-btn ${i === activeIdx ? 'active' : ''}" data-bm-var="${i}">Mã đề ${esc(v.code)}</button>`).join('')}
            </div>`
          : ''
      }

      <div class="bm-exam-preview-body">
        <div class="bm-ep-section">
          <h5>PHẦN I · Trắc nghiệm (${active.part1.length} câu — ${(active.part1.length * 0.25).toFixed(2).replace('.', ',')} điểm)</h5>
          ${active.part1
            .map(
              (q, i) => `
              <div class="bm-prev-item">
                ${renderRichQuestionTextAndMedia(q, q.stem, { stemTag: 'div', stemClass: 'bm-prev-stem', prefixHtml: `<strong>Câu ${i + 1}</strong> <span class="pill-soft grade-pill-11" style="font-size:0.68rem;padding:1px 6px;">${esc(q.matrixLevel || q.level || 'TH')}</span> `, compact: true })}
                <div class="small muted">Đáp án: <strong style="color:#047857;">${letters[q.answer]}. ${esc((q.options || [])[q.answer] || '')}</strong> · <em>${esc(q.topic || '')}</em></div>
              </div>`
            )
            .join('')}
        </div>
        ${
          active.part2.length
            ? `<div class="bm-ep-section">
                <h5>PHẦN II · Đúng / Sai (${active.part2.length} câu — ${active.part2.length.toFixed(1).replace('.', ',')} điểm)</h5>
                ${active.part2
                  .map(
                    (q, i) => `
                    <div class="bm-prev-item">
                      ${renderRichQuestionTextAndMedia(q, q.context || q.title || '', { stemTag: 'div', stemClass: 'bm-prev-stem', prefixHtml: `<strong>Câu ${i + 1}:</strong> `, compact: true })}
                      <div class="small muted">${(q.statements || []).map((s) => `${s.key}) <b>${s.answer ? 'Đúng' : 'Sai'}</b>`).join(' · ')}</div>
                    </div>`
                  )
                  .join('')}
              </div>`
            : ''
        }
        ${
          active.part3.length
            ? `<div class="bm-ep-section">
                <h5>PHẦN III · Trả lời ngắn (${active.part3.length} câu — ${(active.part3.length * 0.25).toFixed(2).replace('.', ',')} điểm)</h5>
                ${active.part3
                  .map(
                    (q, i) => `
                    <div class="bm-prev-item">
                      ${renderRichQuestionTextAndMedia(q, q.stem, { stemTag: 'div', stemClass: 'bm-prev-stem', prefixHtml: `<strong>Câu ${i + 1}:</strong> `, compact: true })}
                      <div class="small muted">Đáp số: <strong style="color:#047857;">${esc(q.displayAnswer || (q.acceptedText && q.acceptedText[0]) || '')}</strong></div>
                    </div>`
                  )
                  .join('')}
              </div>`
            : ''
        }
      </div>`;

    $$('[data-bm-var]', stage).forEach((b) => {
      b.addEventListener('click', () => {
        bmState.activeVariantIdx = Number(b.dataset.bmVar);
        renderGeneratedExamStage();
      });
    });
    $('#bmPublishAllVariantsBtn', stage)?.addEventListener('click', () => {
      vars.forEach((v) => {
        Store.addCustomExam({
          id: v.id,
          title: v.title,
          grade: v.grade,
          createdAt: v.createdAt,
          part1: v.part1,
          part2: v.part2,
          part3: v.part3
        });
      });
      toast(`🚀 Đã đăng ${vars.length} mã đề vào Phòng thi (mục Thi thử 18–4–6) cho học sinh làm bài!`, 'success');
      renderTeacher();
      renderFullExamSelector();
    });
    $('#bmDownloadActiveDocxBtn', stage)?.addEventListener('click', async () => {
      try {
        await window.DocxParser.exportExamToDocx(active);
        toast(`📄 Đã tải file Word "${active.title}.docx" kèm đáp án gạch chân!`, 'success');
      } catch (err) {
        toast(err.message || 'Không thể xuất file Word.', 'warn');
      }
    });
    $('#bmPrintActivePdfBtn', stage)?.addEventListener('click', () => {
      openGeneratedExamPdf(active);
    });
  }

  // ==================== ĐỘNG CƠ GIAO BÀI THEO MA TRẬN · 0 TRÙNG CÂU · GIỜ MỞ-ĐÓNG · KHÓA ĐÁP ÁN ====================
  function parseLocalDateTimeMs(dateStr, timeStr) {
    if (!dateStr) return 0;
    const t = timeStr && /^\d{2}:\d{2}/.test(timeStr) ? timeStr.slice(0, 5) : '00:00';
    const d = new Date(`${dateStr}T${t}:00`);
    return Number.isNaN(d.getTime()) ? 0 : d.getTime();
  }

  function getAssignmentWindowStatus(as) {
    if (!as) return { state: 'open', label: 'Đang mở' };
    const now = Date.now();
    const startMs = as.startDate ? parseLocalDateTimeMs(as.startDate, as.startTime || '00:00') : 0;
    const endMs = as.deadline ? parseLocalDateTimeMs(as.deadline, as.deadlineTime || '23:59') + 59999 : 0;
    if (startMs && now < startMs) {
      return { state: 'upcoming', label: `Mở lúc ${formatDateVN(as.startDate)} ${as.startTime || '07:00'}` };
    }
    if (endMs && now > endMs) {
      return { state: 'ended', label: `Đã đóng lúc ${formatDateVN(as.deadline)} ${as.deadlineTime || '23:59'}` };
    }
    return { state: 'open', label: `Đóng: ${formatDateVN(as.deadline)} ${as.deadlineTime || '23:59'}` };
  }

  const MATRIX_HISTORY_LS_KEY = 'geo_matrix_used_history_v1';

  function normQuestionKey(q) {
    return stripAccents((q && (q.stem || q.context || q.title)) || '').replace(/\s+/g, ' ').slice(0, 140);
  }

  function loadMatrixHistoryAll() {
    try {
      const raw = localStorage.getItem(MATRIX_HISTORY_LS_KEY);
      const parsed = raw ? JSON.parse(raw) : {};
      return parsed && typeof parsed === 'object' ? parsed : {};
    } catch (_) {
      return {};
    }
  }

  function getMatrixUsedHistory(matrixKey) {
    const key = String(matrixKey || '__default__');
    const all = loadMatrixHistoryAll();
    const rec = all[key];
    return {
      ids: new Set(Array.isArray(rec && rec.ids) ? rec.ids : []),
      stems: new Set(Array.isArray(rec && rec.stems) ? rec.stems : []),
      examCount: Number((rec && rec.examCount) || 0)
    };
  }

  function recordMatrixUsedHistory(matrixKey, examObj) {
    if (!examObj) return;
    const key = String(matrixKey || '__default__');
    const all = loadMatrixHistoryAll();
    const cur = getMatrixUsedHistory(key);
    const allQs = [...(examObj.part1 || []), ...(examObj.part2 || []), ...(examObj.part3 || [])];
    allQs.forEach((q) => {
      if (!q) return;
      if (q.id) cur.ids.add(String(q.id));
      const ns = normQuestionKey(q);
      if (ns) cur.stems.add(ns);
    });
    all[key] = {
      ids: Array.from(cur.ids).slice(-600),
      stems: Array.from(cur.stems).slice(-600),
      examCount: cur.examCount + 1,
      updatedAt: Date.now()
    };
    try {
      localStorage.setItem(MATRIX_HISTORY_LS_KEY, JSON.stringify(all));
    } catch (_) {}
  }

  function resetMatrixUsedHistory(matrixKey) {
    const key = String(matrixKey || '__default__');
    const all = loadMatrixHistoryAll();
    delete all[key];
    try {
      localStorage.setItem(MATRIX_HISTORY_LS_KEY, JSON.stringify(all));
    } catch (_) {}
  }

  function getMatrixQuestionPools(questionSource) {
    const st = Store.getState();
    const strictTeacherOnly = questionSource === 'teacher_strict';
    const teacherMcq = [
      ...(st.customMcqBank || []).map((q) => Object.assign({}, q, { source: 'teacher_bank' })),
      ...(st.customExams || []).flatMap((ex) => (ex.part1 || []).map((q) => Object.assign({}, q, { source: 'teacher_bank' })))
    ];
    const teacherTf = [
      ...(st.customTfBank || []).map((q) => Object.assign({}, q, { source: 'teacher_bank' })),
      ...(st.customExams || []).flatMap((ex) => (ex.part2 || []).map((q) => Object.assign({}, q, { source: 'teacher_bank' })))
    ];
    const teacherSa = [
      ...(st.customSaBank || []).map((q) => Object.assign({}, q, { source: 'teacher_bank' })),
      ...(st.customExams || []).flatMap((ex) => (ex.part3 || []).map((q) => Object.assign({}, q, { source: 'teacher_bank' })))
    ];
    return {
      poolMcq: strictTeacherOnly ? teacherMcq : getAllMcqQuestions(),
      poolTf: strictTeacherOnly ? teacherTf : getAllTfQuestions(),
      poolSa: strictTeacherOnly ? teacherSa : getAllSaQuestions()
    };
  }

  function assembleStrictNoRepeatExamFromMatrix(matrix, opts = {}) {
    const preferTeacher = true;
    const { poolMcq, poolTf, poolSa } = getMatrixQuestionPools(opts.questionSource);

    // Chống trùng TUYỆT ĐỐI trong cùng đề + ưu tiên loại toàn bộ câu đã xuất hiện ở các đề trước (TN, ĐS, TLN)!
    const usedIds = new Set();
    const usedStems = new Set();
    const prevExcludeIds = new Set(Array.isArray(opts.excludeIds) ? opts.excludeIds : opts.excludeIds instanceof Set ? Array.from(opts.excludeIds) : []);
    const prevExcludeStems = new Set(Array.isArray(opts.excludeStems) ? opts.excludeStems : opts.excludeStems instanceof Set ? Array.from(opts.excludeStems) : []);
    let shortages = 0;
    let reusedFromPrevCount = 0;
    let freshCount = 0;

    const pickUnique = (pool, count, topic, grade, level) => {
      const out = [];
      for (let i = 0; i < count; i++) {
        const notInCurrent = pool.filter((q) => {
          if (!q || usedIds.has(String(q.id))) return false;
          const ns = normQuestionKey(q);
          if (ns && usedStems.has(ns)) return false;
          return true;
        });
        // Tầng 1: Ưu tiên tuyệt đối các câu CHƯA từng xuất hiện ở các đề trước (0% trùng bộ đề trước)
        const strictlyFresh = notInCurrent.filter((q) => {
          if (prevExcludeIds.has(String(q.id))) return false;
          const ns = normQuestionKey(q);
          if (ns && prevExcludeStems.has(ns)) return false;
          return true;
        });
        const activePool = strictlyFresh.length ? strictlyFresh : notInCurrent;
        const ranked = activePool
          .map((q) => ({ q, s: scoreTopicMatch(q, topic, grade, level, preferTeacher) + Math.random() * 14 }))
          .sort((a, b) => b.s - a.s);
        const chosen = ranked[0] ? ranked[0].q : null;
        if (!chosen) {
          shortages++;
          continue; // Tuyệt đối KHÔNG lấy lặp câu hỏi trong cùng 1 đề!
        }
        if (strictlyFresh.length) freshCount++;
        else reusedFromPrevCount++;
        usedIds.add(String(chosen.id));
        const ns = normQuestionKey(chosen);
        if (ns) usedStems.add(ns);
        out.push(Object.assign({}, chosen, { matrixTopic: topic, matrixLevel: level }));
      }
      return out;
    };

    const part1 = [];
    const part2 = [];
    const part3 = [];

    (matrix && matrix.rows ? matrix.rows : []).forEach((row) => {
      const g = row.grade || matrix.grade || '12';
      part1.push(...pickUnique(poolMcq, Number(row.mcq_nb) || 0, row.topic, g, 'Nhận biết'));
      part1.push(...pickUnique(poolMcq, Number(row.mcq_th) || 0, row.topic, g, 'Thông hiểu'));
      part1.push(...pickUnique(poolMcq, Number(row.mcq_vd) || 0, row.topic, g, 'Vận dụng'));

      part2.push(...pickUnique(poolTf, Number(row.tf_nb) || 0, row.topic, g, 'Nhận biết'));
      part2.push(...pickUnique(poolTf, Number(row.tf_th) || 0, row.topic, g, 'Thông hiểu'));
      part2.push(...pickUnique(poolTf, Number(row.tf_vd) || 0, row.topic, g, 'Vận dụng'));

      part3.push(...pickUnique(poolSa, Number(row.sa_nb) || 0, row.topic, g, 'Nhận biết'));
      part3.push(...pickUnique(poolSa, Number(row.sa_th) || 0, row.topic, g, 'Thông hiểu'));
      part3.push(...pickUnique(poolSa, Number(row.sa_vd) || 0, row.topic, g, 'Vận dụng'));
    });

    return {
      id: `as-exam-${Date.now()}-${Math.floor(Math.random() * 900 + 100)}`,
      code: String(opts.code || (101 + (Number(opts.examIndex) || 0))),
      title: opts.title || (matrix && matrix.title) || 'Đề kiểm tra theo Ma trận',
      grade: (matrix && matrix.grade) || '12',
      durationMinutes: Number(opts.durationMinutes || 35),
      part1: xShuffle(part1).map((q) => shuffleMcqOptions(q)),
      part2: xShuffle(part2),
      part3: xShuffle(part3),
      shortages,
      freshCount,
      reusedFromPrevCount
    };
  }

  function startAssignedMatrixExam(as) {
    if (!as) return;
    Store.reloadFromStorage();
    const freshAs = (Store.getState().assignments || []).find((a) => a.id === as.id) || as;
    const curStu = Store.getCurrentStudent();
    const isTeacher = Store.getState().role === 'teacher';

    if (!isTeacher) {
      const win = getAssignmentWindowStatus(freshAs);
      if (win.state === 'upcoming') {
        toast(`⏳ Chưa đến giờ mở đề! Bài "${freshAs.title}" sẽ mở lúc ${formatDateVN(freshAs.startDate)} ${freshAs.startTime || '07:00'}.`, 'warn');
        return;
      }
      if (win.state === 'ended') {
        toast(`⏰ Đã quá thời gian kết thúc nộp bài (${formatDateVN(freshAs.deadline)} ${freshAs.deadlineTime || '23:59'})!`, 'warn');
        return;
      }
      const maxAtt = Number(freshAs.maxAttempts || 0);
      const usedAtt = curStu ? Number((freshAs.attemptsByStudent && freshAs.attemptsByStudent[curStu.id]) || 0) : 0;
      if (maxAtt > 0 && usedAtt >= maxAtt) {
        toast(`🚫 Em đã dùng hết số lần làm bài (${usedAtt}/${maxAtt} lần)!`, 'warn');
        return;
      }
    }

    if (!freshAs.useMatrix && (freshAs.type === 'ly-thuyet' || freshAs.type === 'dung-sai' || freshAs.type === 'tra-loi-ngan')) {
      navigate(freshAs.type);
      toast(`📌 Đã mở nhiệm vụ "${freshAs.title}" (${typeLabel(freshAs.type)}) — Chúc em học tốt!`, 'success');
      return;
    }

    const mx = freshAs.matrixSnapshot || bmState.activeMatrix || getDefaultPresetMatrix();
    const draftKey = curStu && !isTeacher ? `geo_assign_draft_${curStu.id}_${freshAs.id}` : '';
    let restoredDraft = null;
    if (draftKey) {
      try {
        const rawDraft = localStorage.getItem(draftKey);
        if (rawDraft) {
          const parsedDraft = JSON.parse(rawDraft);
          if (parsedDraft && parsedDraft.examObj && Date.now() - Number(parsedDraft.savedAt || 0) < 4 * 3600 * 1000) {
            restoredDraft = parsedDraft;
          }
        }
      } catch (_) {}
    }

    const examObj = restoredDraft
      ? restoredDraft.examObj
      : freshAs.deliveryMode === 'fixed_preview' && freshAs.fixedExamSnapshot && (freshAs.fixedExamSnapshot.part1 || []).length
        ? JSON.parse(JSON.stringify(freshAs.fixedExamSnapshot))
        : assembleStrictNoRepeatExamFromMatrix(mx, {
            questionSource: freshAs.questionSource || 'teacher_priority',
            title: freshAs.title
          });
    if (!examObj.part1.length && !examObj.part2.length && !examObj.part3.length) {
      toast('⚠️ Bộ câu hỏi giáo viên hiện chưa có câu hỏi phù hợp với Ma trận này. Cô hãy upload thêm câu hỏi vào Ngân hàng!', 'warn');
      return;
    }

    stopMcqTimer();
    resetExamViolationState();
    ui.activeAssignmentId = freshAs.id;
    ui.isFullMock = true;
    ui.activeCustomExam = examObj;
    ui.mcqMode = 'exam';
    updateMcqModeBtns();
    ui.mcqList = examObj.part1 || [];
    ui.mockTfList = examObj.part2 || [];
    ui.mockSaList = examObj.part3 || [];
    ui.mcqAnswers = restoredDraft ? Object.assign({}, restoredDraft.mcqAnswers || {}) : {};
    ui.mockTfAnswers = restoredDraft ? JSON.parse(JSON.stringify(restoredDraft.mockTfAnswers || {})) : {};
    ui.mockSaAnswers = restoredDraft ? Object.assign({}, restoredDraft.mockSaAnswers || {}) : {};
    ui.mcqSubmitted = false;
    const totalDurSec = Math.max(5, Number(freshAs.durationMinutes || 35)) * 60;
    ui.mcqStartTime = restoredDraft && restoredDraft.startedAt ? Number(restoredDraft.startedAt) : Date.now();
    ui.mcqTimeLeft = restoredDraft
      ? Math.max(10, totalDurSec - Math.floor((Date.now() - ui.mcqStartTime) / 1000))
      : totalDurSec;
    ui.activeAttemptId = 'att-' + Date.now();

    if (freshAs.enableAntiCheat === false || isTeacher) {
      ui.examLockEngaged = true;
      ensureExamTimerStarted();
    } else {
      ui.examLockEngaged = false; // Bắt buộc đi qua Cổng khóa phòng thi Toàn màn hình 8 lớp!
      // Báo ngay cho Giám thị biết học sinh đã bước vào phòng thi (kể cả đang đọc quy chế)
      syncLiveExamSession({ leftTabSince: null, fullscreenActive: false });
    }

    navigate('de-thi');
    if (examObj.shortages > 0) {
      toast(`📐 Đã rút đề theo Ma trận (${examObj.part1.length} TN · ${examObj.part2.length} Đ/S · ${examObj.part3.length} TLN — 0 trùng câu). Lưu ý: kho GV còn thiếu ${examObj.shortages} câu.`, 'warn');
    } else {
      toast(`📐 Đã rút đề chuẩn theo Ma trận (${examObj.part1.length} TN · ${examObj.part2.length} Đ/S · ${examObj.part3.length} TLN · ${freshAs.durationMinutes || 35} phút · 0 trùng câu)!`, 'success');
    }
    $('#fullExamWorkspace')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function openAssignedExamReview(as) {
    if (!as) return;
    Store.reloadFromStorage();
    const freshAs = (Store.getState().assignments || []).find((a) => a.id === as.id) || as;
    if (freshAs.allowViewScore === false && !freshAs.revealAnswers && Store.getState().role !== 'teacher') {
      toast('🔒 Bài kiểm tra này chỉ hiển thị điểm trong Sổ điểm của Giáo viên (Cô Trâm).', 'info');
      return;
    }
    const curStu = Store.getCurrentStudent();
    const sub = curStu && freshAs.submissionsByStudent && freshAs.submissionsByStudent[curStu.id];
    if (!sub || !sub.examSnapshot) {
      toast('Chưa có bài nộp chi tiết để xem lại.', 'info');
      return;
    }
    stopMcqTimer();
    ui.activeAssignmentId = freshAs.id;
    ui.isFullMock = true;
    ui.activeCustomExam = { id: 'rev-' + freshAs.id, title: freshAs.title, grade: '12' };
    ui.mcqMode = 'exam';
    ui.mcqList = sub.examSnapshot.part1 || [];
    ui.mockTfList = sub.examSnapshot.part2 || [];
    ui.mockSaList = sub.examSnapshot.part3 || [];
    ui.mcqAnswers = Object.assign({}, sub.mcqAnswers || {});
    ui.mockTfAnswers = JSON.parse(JSON.stringify(sub.mockTfAnswers || {}));
    ui.mockSaAnswers = Object.assign({}, sub.mockSaAnswers || {});
    ui.mcqSubmitted = true;
    ui.examViolationCount = Number(sub.violationCount || 0);
    navigate('de-thi');
    renderMcqWorkspace(sub.score, sub.elapsedSec || 0);
    $('#fullExamWorkspace')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function renderStudentAssignedExamsStrip(targetSelector = '#studentAssignedExamsStrip') {
    const strip = $(targetSelector);
    if (!strip) return;
    Store.reloadFromStorage();
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    // Trên Trang chủ (#homeAssignedExamsCard) chỉ hiện cho tài khoản Học sinh để tránh rối màn hình Giáo viên
    if (!cur || (targetSelector === '#homeAssignedExamsCard' && st.role === 'teacher')) {
      strip.classList.add('hidden');
      return;
    }
    const assigned = (st.assignments || []).filter((as) => Store.assignmentAppliesToStudent(as, cur));
    if (!assigned.length) {
      strip.classList.add('hidden');
      return;
    }
    strip.classList.remove('hidden');

    const isLessonAs = (as) => as && (as.itemCategory === 'lesson' || as.type === 'ly-thuyet');
    const examCnt = assigned.filter((a) => !isLessonAs(a)).length;
    const lessonCnt = assigned.filter((a) => isLessonAs(a)).length;
    const stuFilter = ui.stuAssignFilter || 'all';
    const visibleAssigned = assigned
      .filter((a) => stuFilter === 'all' || (stuFilter === 'lesson' ? isLessonAs(a) : !isLessonAs(a)))
      .slice()
      .sort((a, b) => {
        const ka = isLessonAs(a) ? 1 : 0;
        const kb = isLessonAs(b) ? 1 : 0;
        if (ka !== kb) return ka - kb;
        return String(b.id || '').localeCompare(String(a.id || ''));
      });

    const megaphoneSvg = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m3 11 18-5v12L3 13v-2Z"/><path d="M11.6 16.8a3 3 0 1 1-5.8-1.6"/></svg>';

    strip.innerHTML = `
      <div class="card-head wrap-head" style="margin-bottom:10px;">
        <div class="sci-sec-title-row">
          <h3 style="margin:0;">📌 Bài học &amp; Kiểm tra được giao</h3>
          <span class="sci-count-pill">Lớp ${esc(cur.className)} · ${assigned.length} bài</span>
        </div>
        <button type="button" class="btn btn-outline btn-sm" data-strip-sync-now="1" title="Cập nhật danh sách bài giao">🔄 Cập nhật</button>
      </div>
      ${
        examCnt > 0 && lessonCnt > 0
          ? `<div class="af-filter-bar">
               <button type="button" class="af-filter-pill ${stuFilter === 'all' ? 'active' : ''}" data-stu-afilter="all">Tất cả <b>${assigned.length}</b></button>
               <button type="button" class="af-filter-pill is-exam ${stuFilter === 'exam' ? 'active' : ''}" data-stu-afilter="exam">📝 Kiểm tra <b>${examCnt}</b></button>
               <button type="button" class="af-filter-pill is-lesson ${stuFilter === 'lesson' ? 'active' : ''}" data-stu-afilter="lesson">📖 Bài học <b>${lessonCnt}</b></button>
             </div>`
          : ''
      }
      <div class="af-list">
        ${visibleAssigned
          .map((as, idx) => {
            const isLes = isLessonAs(as);
            const win = getAssignmentWindowStatus(as);
            const sub = as.submissionsByStudent && as.submissionsByStudent[cur.id];
            const isDoneLes = (as.completedBy || []).includes(cur.id);
            const usedAtt = Number((as.attemptsByStudent && as.attemptsByStudent[cur.id]) || (sub ? 1 : 0));
            const maxAtt = Number(as.maxAttempts || 0);
            const outOfAtt = !isLes && maxAtt > 0 && usedAtt >= maxAtt;
            const gradeNum = esc(as.grade || Store.extractGradeFromClass(cur.className) || '12');
            const timeMeta =
              win.state === 'upcoming'
                ? `Mở: ${formatDateVN(as.startDate || as.createdAt)} ${esc(as.startTime || '07:00')}`
                : `Hạn: ${formatDateVN(as.deadline)} ${esc(as.deadlineTime || '23:59')}`;

            return `
              <div class="af-row ${ui.activeAssignmentId === as.id ? 'is-active' : ''}">
                <div class="af-num ${isLes ? 'is-lesson' : 'is-exam'}">${idx + 1}</div>
                <div class="af-body">
                  <div class="af-meta">
                    <span class="af-type ${isLes ? 'is-lesson' : 'is-exam'}">${isLes ? '📖 Bài học' : '📝 Kiểm tra'}</span>
                    ${win.state === 'open' ? `<span class="af-megaphone" title="Đang mở">${megaphoneSvg}</span>` : ''}
                    <span class="af-grade">Khối ${gradeNum} · Địa Lí</span>
                  </div>
                  <div class="af-title">${esc(as.title)}</div>
                  <div class="af-sub">
                    ${
                      isLes
                        ? `<span>🕐 ${esc(timeMeta)}</span>
                           ${isDoneLes ? '<span class="af-mini-tag is-green">✅ Đã học</span>' : '<span class="af-mini-tag is-blue">📘 Chưa học</span>'}
                           ${as.note ? `<span>· ${esc(as.note)}</span>` : ''}`
                        : `<span class="af-mini-tag">⏱️ ${Number(as.durationMinutes || 35)} phút</span>
                           <span>🕐 ${esc(timeMeta)}</span>
                           ${maxAtt > 0 ? `<span class="af-mini-tag">Lượt: ${usedAtt}/${maxAtt}</span>` : ''}
                           ${as.enableAntiCheat ? '<span class="af-mini-tag is-red">🛡️ Giám sát</span>' : ''}`
                    }
                  </div>
                </div>
                <div class="af-student-actions">
                  ${
                    isLes
                      ? `<button type="button" class="btn btn-primary btn-sm" style="background:#1d4ed8;border-color:#1d4ed8;" data-strip-open-lesson="${esc(as.id)}">📖 Vào học bài</button>`
                      : `${
                          sub
                            ? as.allowViewScore !== false || as.revealAnswers || st.role === 'teacher'
                              ? `<button type="button" class="btn btn-outline btn-sm" data-strip-review="${esc(as.id)}">${as.revealAnswers ? 'Xem đáp án' : 'Xem điểm (' + sub.score + 'đ)'}</button>`
                              : '<span class="pill-soft grade-pill-10">✅ Đã nộp · Điểm về Sổ điểm GV</span>'
                            : ''
                        }
                        ${
                          !outOfAtt && win.state === 'open'
                            ? `<button type="button" class="btn btn-primary btn-sm" data-strip-start="${esc(as.id)}">${sub ? '↺ Làm lại' : '📝 Vào làm bài'}</button>`
                            : !sub
                              ? `<span class="pill-soft">${
                                  outOfAtt
                                    ? `Hết lượt (${usedAtt}/${maxAtt})`
                                    : win.state === 'upcoming'
                                      ? 'Chưa mở'
                                      : 'Hết hạn'
                                }</span>`
                              : outOfAtt
                                ? `<span class="pill-soft">Hết lượt (${usedAtt}/${maxAtt})</span>`
                                : ''
                        }`
                  }
                </div>
              </div>`;
          })
          .join('')}
      </div>`;

    $$('[data-stu-afilter]', strip).forEach((b) => {
      b.addEventListener('click', () => {
        ui.stuAssignFilter = b.dataset.stuAfilter || 'all';
        renderStudentAssignedExamsStrip(targetSelector);
      });
    });
    $$('[data-strip-open-lesson]', strip).forEach((b) => {
      b.addEventListener('click', () => {
        const as = (Store.getState().assignments || []).find((x) => x.id === b.dataset.stripOpenLesson);
        if (!as) return;
        if (cur && Array.isArray(as.completedBy) && !as.completedBy.includes(cur.id)) {
          as.completedBy.push(cur.id);
          Store.save();
        }
        ui.theoryGrade = String(as.grade || Store.extractGradeFromClass(cur.className) || '12');
        if (as.lessonId) ui.activeLessonId = as.lessonId;
        navigate('ly-thuyet');
        toast(`📖 Đã mở bài học "${as.title}" — Chúc em học tốt!`, 'success');
      });
    });
    $$('[data-strip-start]', strip).forEach((b) => {
      b.addEventListener('click', () => {
        const as = (Store.getState().assignments || []).find((x) => x.id === b.dataset.stripStart);
        if (as) startAssignedMatrixExam(as);
      });
    });
    $$('[data-strip-review]', strip).forEach((b) => {
      b.addEventListener('click', () => {
        const as = (Store.getState().assignments || []).find((x) => x.id === b.dataset.stripReview);
        if (as) openAssignedExamReview(as);
      });
    });
    $('[data-strip-sync-now]', strip)?.addEventListener('click', async () => {
      Store.reloadFromStorage();
      await syncStudentFromTeacherCloud(true);
    });
  }

  // ==================== GLOBAL EVENTS ====================
  function bindGlobalEvents() {
    window.__GEO_NAV_ACTION_READY = true;
    document.addEventListener('click', (e) => {
      const navActionEl = e.target.closest('[data-nav-action]');
      if (navActionEl && navActionEl.dataset.navAction) {
        e.preventDefault();
        handleNavAction(navActionEl.dataset.navAction, navActionEl);
        return;
      }
      const routeLink = e.target.closest('[data-route]');
      if (routeLink) {
        e.preventDefault();
        closeAllNavDropdowns(routeLink);
        navigate(routeLink.dataset.route);
        return;
      }
      const gotoBtn = e.target.closest('[data-goto]');
      if (gotoBtn && gotoBtn.dataset.goto) {
        $('#notifPanel').classList.add('hidden');
        if (gotoBtn.dataset.openViolations === '1') {
          ui.teacherSub = 'violations';
        }
        navigate(gotoBtn.dataset.goto);
        return;
      }
      const jumpGrade = e.target.closest('[data-jump-grade]');
      if (jumpGrade) {
        ui.theoryGrade = jumpGrade.dataset.jumpGrade;
        navigate('ly-thuyet');
      }
    });

    $('#mobileMenuBtn').addEventListener('click', () => $('#mainNav').classList.toggle('open'));

    $('#notifBtn').addEventListener('click', () => {
      $('#accountPanel').classList.add('hidden');
      $('#notifPanel').classList.toggle('hidden');
    });
    $('#markNotifReadBtn').addEventListener('click', () => {
      const st = Store.getState();
      st.notificationsRead = true;
      Store.save();
      renderNotifications();
    });

    $('#userPillBtn').addEventListener('click', () => {
      $('#notifPanel').classList.add('hidden');
      $('#accountPanel').classList.toggle('hidden');
    });
    $('#closeAccountPanel').addEventListener('click', () => $('#accountPanel').classList.add('hidden'));

    $$('.role-tab').forEach((btn) => {
      btn.addEventListener('click', () => {
        const st = Store.getState();
        st.role = btn.dataset.role;
        Store.save();
        renderHeader();
        renderCurrentView();
      });
    });

    // Real Student Login by ID + Password (tự động đồng bộ lại school-data.json nếu chưa thấy ID, và báo rõ nguyên nhân nếu sai)
    $('#studentLoginForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const idVal = $('#loginStudentId').value.trim();
      const pwVal = $('#loginStudentPass').value.trim();
      const errBox = $('#loginErrorBox');
      if (errBox) {
        errBox.classList.add('hidden');
        errBox.textContent = '';
      }
      if (!idVal || !pwVal) {
        const msg = 'Vui lòng nhập đầy đủ ID học sinh và Mật khẩu!';
        if (errBox) {
          errBox.textContent = '⚠️ ' + msg;
          errBox.classList.remove('hidden');
        }
        return toast(msg, 'warn');
      }

      let loginRes = Store.loginStudentDetailed(idVal, pwVal);
      // Nếu chưa tìm thấy ID trên máy này, tự động kéo danh sách tài khoản MỚI NHẤT từ Cloud giáo viên (và file school-data.json) rồi thử lại ngay!
      if (!loginRes.ok && loginRes.reason === 'not_found') {
        let pulledAny = false;
        try {
          const cloudRes = await Store.pullCloudSchoolData(true);
          if (cloudRes && cloudRes.synced) pulledAny = true;
        } catch (_) {}
        try {
          const syncRes = await Store.syncPublishedData();
          if (syncRes && syncRes.synced) pulledAny = true;
        } catch (_) {}
        if (pulledAny) {
          renderHeader();
          loginRes = Store.loginStudentDetailed(idVal, pwVal);
        }
      }

      if (!loginRes.ok) {
        let errMsg = '';
        if (loginRes.reason === 'wrong_password') {
          const ms = loginRes.matchedStudent;
          errMsg = `❌ Sai mật khẩu cho ${ms.name} (Lớp ${ms.className} · ID: ${ms.accountId}). Gợi ý: chữ cái đầu mỗi tiếng họ tên (không dấu) + 123@.`;
        } else {
          errMsg = `❌ Không tìm thấy ID "${idVal}" trong ${loginRes.totalStudents} tài khoản đang có trên điện thoại này (đã thử tải mới nhất từ máy chủ). Em kiểm tra lại ID, hoặc nhờ cô mở trang Giáo viên trên máy tính 1 lần để gửi tài khoản mới lên hệ thống rồi bấm "🔄 Tải lại danh sách tài khoản".`;
        }
        if (errBox) {
          errBox.textContent = errMsg;
          errBox.classList.remove('hidden');
        }
        return toast(errMsg, 'warn');
      }

      const { student, streakRes } = loginRes;
      $('#loginStudentId').value = '';
      $('#loginStudentPass').value = '';
      $('#accountPanel').classList.add('hidden');
      Store.reloadFromStorage();
      renderHeader();
      ui.missionTab = 'today';
      navigate('home');
      Store.pullCloudSchoolData(true).then((cr) => {
        if (cr && cr.synced) {
          renderHeader();
          renderCurrentView();
        }
      });
      if (streakRes && !streakRes.already) {
        const bonusTxt = streakRes.bonus7 ? ' + 5đ thưởng mốc 7 ngày!' : '';
        const streakNum = streakRes.streak || Store.calcStreak(student.attendanceDates) || 1;
        toast(`🔥 Chào ${student.name}! Tự động giữ chuỗi ngày thứ ${streakNum} (+1đ${bonusTxt})`, 'success');
      } else {
        toast(`🎉 Chào mừng ${student.name} (${student.className}) — Chuỗi ${Store.calcStreak(student.attendanceDates)} ngày 🔥!`, 'success');
      }
    });

    $('#forceSyncStudentsBtn')?.addEventListener('click', async () => {
      const btn = $('#forceSyncStudentsBtn');
      const errBox = $('#loginErrorBox');
      if (errBox) errBox.classList.add('hidden');
      if (btn) btn.textContent = '⏳ Đang tải danh sách tài khoản...';
      const res = await Store.syncPublishedData();
      let cloudRes = null;
      try {
        cloudRes = await Store.pullCloudSchoolData(true);
      } catch (_) {}
      if (btn) btn.textContent = '🔄 Tải lại danh sách tài khoản từ Web';
      renderHeader();
      renderCurrentView();
      if ((res && res.synced) || (cloudRes && cloudRes.synced)) {
        const cnt = Store.getState().students.length;
        const src = (cloudRes && cloudRes.synced ? cloudRes.loadedFrom : res.loadedFrom) || 'Cloud';
        toast(`✅ Đã đồng bộ ${cnt} tài khoản học sinh từ ${src}!`, 'success');
      } else {
        const msg = '⚠️ Chưa tải được danh sách mới (mạng yếu hoặc cô chưa mở trang Giáo viên để gửi lên). Em thử lại sau ít phút nhé!';
        if (errBox) {
          errBox.textContent = msg;
          errBox.classList.remove('hidden');
        }
        toast(msg, 'warn');
      }
    });

    $('#studentSelect').addEventListener('change', (e) => {
      const st = Store.getState();
      st.currentStudentId = e.target.value;
      st.role = 'student';
      Store.save();
      renderHeader();
      renderCurrentView();
      toast('Đã chuyển sang hồ sơ ' + Store.getCurrentStudent().name);
    });

    $('#goTeacherDashBtn').addEventListener('click', () => {
      $('#accountPanel').classList.add('hidden');
      navigate('giao-vien');
    });

    $('#heroStartMockBtn').addEventListener('click', () => {
      $('#mcqGradeFilter').value = 'mock';
      navigate('trac-nghiem');
      startMcqSession(true);
    });

    // Theory
    $$('#theoryGradeTabs .tab-pill').forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.theoryGrade = btn.dataset.grade;
        ui.activeVideoStep = 0;
        renderTheory();
      });
    });
    $('#theorySearch').addEventListener('input', (e) => {
      ui.theorySearch = e.target.value;
      renderTheory();
    });

    // MCQ
    $('#mcqGradeFilter').addEventListener('change', populateMcqTopics);
    $$('#mcqModeSwitch .mode-btn').forEach((b) => {
      b.addEventListener('click', () => {
        ui.mcqMode = b.dataset.mode;
        updateMcqModeBtns();
      });
    });
    $('#startMcqBtn').addEventListener('click', () => startMcqSession(false));
    $('#startMockExamBtn').addEventListener('click', () => {
      $('#mcqGradeFilter').value = 'mock';
      startMcqSession(true);
    });
    $('#resetAnalyticsBtn').addEventListener('click', () => {
      Store.getState().topicStats = {};
      Store.save();
      renderMcqAnalytics();
      toast('Đã làm mới thống kê.');
    });

    // True/False
    $$('#tfGradeTabs .tab-pill').forEach((b) => {
      b.addEventListener('click', () => {
        ui.tfGrade = b.dataset.grade;
        renderTrueFalse();
      });
    });
    $('#gradeAllTfBtn').addEventListener('click', gradeAllTrueFalse);
    $('#resetAllTfBtn').addEventListener('click', () => {
      ui.tfAnswers = {};
      ui.tfGraded = {};
      $('#tfScoreSummary').classList.add('hidden');
      renderTrueFalse();
    });

    // Short Answer
    $$('#saCategoryTabs .tab-pill').forEach((b) => {
      b.addEventListener('click', () => {
        ui.saCategory = b.dataset.cat;
        renderShortAnswer();
      });
    });
    $('#gradeAllSaBtn').addEventListener('click', gradeAllShortAnswer);
    $('#resetAllSaBtn').addEventListener('click', () => {
      ui.saInputs = {};
      ui.saGraded = {};
      $('#saScoreSummary').classList.add('hidden');
      renderShortAnswer();
    });

    // Media & Atlas (31 official pages, category filter, Prev/Next, Zoom up to 300%, Mouse + Touch Pan)
    $$('#mediaSubTabs .tab-pill').forEach((b) => b.addEventListener('click', () => switchMediaSub(b.dataset.sub)));
    $$('#atlasCatPills .cat-mini').forEach((b) => {
      b.addEventListener('click', () => {
        ui.atlasCat = b.dataset.acat;
        ui.atlasZoom = 1;
        ui.atlasPanX = 0;
        ui.atlasPanY = 0;
        renderAtlas();
      });
    });
    $('#atlasSearch').addEventListener('input', (e) => {
      ui.atlasSearch = e.target.value;
      renderAtlas();
    });
    $('#atlasShowHotspotsToggle')?.addEventListener('change', (e) => {
      ui.atlasShowHotspots = e.target.checked;
      renderAtlas();
    });
    $('#atlasQuizModeToggle').addEventListener('change', (e) => {
      ui.atlasQuizMode = e.target.checked;
      if (ui.atlasQuizMode && !ui.atlasShowHotspots) {
        ui.atlasShowHotspots = true;
        if ($('#atlasShowHotspotsToggle')) $('#atlasShowHotspotsToggle').checked = true;
        renderAtlas();
      }
      toast(ui.atlasQuizMode ? '🎯 Đã bật chế độ Bài tập Hotspot!' : 'Đã chuyển về chế độ xem chú giải.');
    });
    const stepAtlasPage = (dir) => {
      const idx = ATLAS.findIndex((p) => p.id === ui.activeAtlasId);
      if (idx < 0) return;
      const next = (idx + dir + ATLAS.length) % ATLAS.length;
      ui.activeAtlasId = ATLAS[next].id;
      ui.atlasZoom = 1;
      ui.atlasPanX = 0;
      ui.atlasPanY = 0;
      renderAtlas();
    };
    $('#atlasPrevBtn')?.addEventListener('click', () => stepAtlasPage(-1));
    $('#atlasNextBtn')?.addEventListener('click', () => stepAtlasPage(1));
    $('#atlasZoomIn').addEventListener('click', () => {
      ui.atlasZoom = Math.min(3.0, Number((ui.atlasZoom + 0.25).toFixed(2)));
      applyAtlasTransform();
    });
    $('#atlasZoomOut').addEventListener('click', () => {
      ui.atlasZoom = Math.max(0.75, Number((ui.atlasZoom - 0.25).toFixed(2)));
      applyAtlasTransform();
    });
    $('#atlasZoomReset').addEventListener('click', () => {
      ui.atlasZoom = 1;
      ui.atlasPanX = 0;
      ui.atlasPanY = 0;
      applyAtlasTransform();
    });

    const vp = $('#atlasViewport');
    let dragging = false, startX = 0, startY = 0, origX = 0, origY = 0;
    const beginPan = (clientX, clientY, target) => {
      if (target.closest('.hotspot-pin')) return;
      dragging = true;
      startX = clientX;
      startY = clientY;
      origX = ui.atlasPanX;
      origY = ui.atlasPanY;
    };
    const movePan = (clientX, clientY) => {
      if (!dragging) return;
      ui.atlasPanX = origX + (clientX - startX);
      ui.atlasPanY = origY + (clientY - startY);
      applyAtlasTransform();
    };
    vp.addEventListener('mousedown', (e) => beginPan(e.clientX, e.clientY, e.target));
    window.addEventListener('mousemove', (e) => movePan(e.clientX, e.clientY));
    window.addEventListener('mouseup', () => { dragging = false; });

    vp.addEventListener('touchstart', (e) => {
      if (e.touches.length === 1) beginPan(e.touches[0].clientX, e.touches[0].clientY, e.target);
    }, { passive: true });
    vp.addEventListener('touchmove', (e) => {
      if (dragging && e.touches.length === 1) {
        e.preventDefault();
        movePan(e.touches[0].clientX, e.touches[0].clientY);
      }
    }, { passive: false });
    vp.addEventListener('touchend', () => { dragging = false; });

    vp.addEventListener('wheel', (e) => {
      e.preventDefault();
      const delta = e.deltaY < 0 ? 0.15 : -0.15;
      ui.atlasZoom = Math.min(2.6, Math.max(0.75, Number((ui.atlasZoom + delta).toFixed(2))));
      applyAtlasTransform();
    }, { passive: false });

    $$('#galleryFilters .tab-pill').forEach((b) => {
      b.addEventListener('click', () => {
        ui.galleryCat = b.dataset.gcat;
        renderThematicGallery();
      });
    });

    // Leaderboard & Honor Poster Modal
    $$('#leaderboardTabs .mode-btn').forEach((b) => {
      b.addEventListener('click', () => {
        ui.lbTab = b.dataset.lb;
        renderLeaderboard();
      });
    });

    $('#openHonorPosterFromLbBtn')?.addEventListener('click', () => {
      openHonorPosterModal(ui.lbTab === 'month' ? 'month' : 'week', ui.honorClass || 'ALL');
    });
    $('#closeHonorPosterModal')?.addEventListener('click', () => $('#honorPosterModal')?.classList.add('hidden'));
    $('#honorPosterModal')?.addEventListener('click', (e) => {
      if (e.target.id === 'honorPosterModal') $('#honorPosterModal').classList.add('hidden');
    });
    $$('#hpPeriodSwitch .mode-btn').forEach((b) => {
      b.addEventListener('click', () => {
        ui.hpPeriod = b.dataset.hpPeriod;
        $$('#hpPeriodSwitch .mode-btn').forEach((x) => x.classList.toggle('active', x.dataset.hpPeriod === ui.hpPeriod));
        renderHpTeacherPhotoStrip();
        renderHonorPosterCanvas(ui.hpPeriod, ui.hpClass || 'ALL');
      });
    });
    $('#hpClassFilter')?.addEventListener('change', (e) => {
      ui.hpClass = e.target.value;
      renderHpTeacherPhotoStrip();
      renderHonorPosterCanvas(ui.hpPeriod || 'week', ui.hpClass);
    });
    $('#hpDownloadBtn')?.addEventListener('click', () => {
      const canvas = $('#honorPosterCanvas');
      if (!canvas) return;
      const pTag = ui.hpPeriod === 'month' ? 'Thang' : 'Tuan';
      const cTag = ui.hpClass && ui.hpClass !== 'ALL' ? ui.hpClass : 'ToanTruong';
      const link = document.createElement('a');
      link.download = `Bang_Vang_GEO_MASTER_${pTag}_${cTag}.png`;
      link.href = canvas.toDataURL('image/png');
      link.click();
      toast('🎉 Đã tải ảnh Vinh danh PNG sắc nét — Cô gửi thẳng vào nhóm lớp Zalo nhé!', 'success');
    });
    $('#hpCopyBtn')?.addEventListener('click', () => {
      const canvas = $('#honorPosterCanvas');
      if (!canvas) return;
      if (navigator.clipboard && window.ClipboardItem) {
        canvas.toBlob(async (blob) => {
          try {
            await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
            toast('📋 Đã sao chép ảnh Vinh danh! Cô nhấn Ctrl+V dán thẳng vào nhóm lớp Zalo.', 'success');
          } catch (err) {
            toast('💡 Trình duyệt chặn chép ảnh trực tiếp — Cô bấm nút "Tải ảnh PNG" bên cạnh nhé!', 'warn');
          }
        }, 'image/png');
      } else {
        toast('💡 Cô bấm nút "Tải ảnh PNG" bên cạnh để lưu và gửi vào nhóm lớp nhé!', 'warn');
      }
    });

    // V2.0: Lọc khối 10/11/12 & Thư viện công thức Địa lí cho Trả lời ngắn
    $$('#saGradeTabs .cat-mini').forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.saGrade = btn.dataset.sagrade;
        renderShortAnswer();
      });
    });
    $$('#saFormulaCatTabs .cat-mini').forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.saFormulaCat = btn.dataset.fcat;
        renderSaFormulaLibrary();
      });
    });
    $('#saFormulaSearch')?.addEventListener('input', (e) => {
      ui.saFormulaSearch = e.target.value;
      renderSaFormulaLibrary();
    });
    $('#saFormulaToggleBtn')?.addEventListener('click', () => {
      const body = $('#saFormulaLibBody');
      const btn = $('#saFormulaToggleBtn');
      if (!body || !btn) return;
      const collapsed = body.classList.toggle('hidden');
      btn.textContent = collapsed ? '▼ Mở rộng thư viện' : '▲ Thu gọn';
    });
    $$('#skFormulaCatTabs .cat-mini').forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.skFormulaCat = btn.dataset.fcat;
        renderSkillsFormulaLibrary();
      });
    });
    $('#skFormulaSearch')?.addEventListener('input', (e) => {
      ui.skFormulaSearch = e.target.value;
      renderSkillsFormulaLibrary();
    });
    $('#geoCalcFormulaSelect')?.addEventListener('change', updateGeoCalcLabels);
    $('#geoCalcRunBtn')?.addEventListener('click', runGeoCalculator);

    // V2.0 Quản trị Giáo viên: Cảnh báo, Chuyển lớp lịch sử & Cấu hình thi/XP
    $('#v2WarnClassFilter')?.addEventListener('change', (e) => {
      ui.v2WarnClass = e.target.value;
      renderTeacherV2Admin(Store.getUniqueClasses());
    });

    $('#v2TransferClassForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      if (!window.GeoV2Core) return;
      const stuId = $('#v2TransferStudentSel')?.value;
      const newCls = $('#v2TransferNewClassSel')?.value;
      const reason = ($('#v2TransferReason')?.value || '').trim() || 'Chuyển lớp';
      const res = window.GeoV2Core.transferStudentClass(Store.getState(), stuId, newCls, reason);
      if (!res.ok) return toast(res.error || 'Không thể chuyển lớp.', 'warn');
      Store.save();
      if ($('#v2TransferReason')) $('#v2TransferReason').value = '';
      toast(`🔀 Đã chuyển ${res.student.name}: ${res.oldClass} → ${res.newClass} (giữ nguyên toàn bộ điểm cũ)!`, 'success');
      renderHeader();
      renderTeacher();
    });

    $('#v2SaveSettingsBtn')?.addEventListener('click', () => {
      const st = Store.getState();
      if (window.GeoV2Core) window.GeoV2Core.ensureV2State(st);
      const mins = Number($('#v2ExamDurationSetting')?.value || 35);
      const cap = Math.max(20, Math.min(500, Number($('#v2DailyXpCapSetting')?.value || 100)));
      st.v2Settings = { examDurationMinutes: mins, dailyXpCap: cap };
      if (window.GeoV2Core) {
        window.GeoV2Core.appendAuditLog(st, {
          actor: 'Cô Trâm (GV)',
          action: 'Cập nhật cấu hình hệ thống',
          target: 'v2Settings',
          detail: `Thời gian thi: ${mins} phút · Trần XP/ngày: ${cap} XP`
        });
      }
      Store.save();
      toast(`💾 Đã lưu cấu hình V2.0 (${mins} phút/đề · trần ${cap} XP/ngày)!`, 'success');
      renderTeacherV2Admin(Store.getUniqueClasses());
    });

    // Teacher subtabs & Excel Account Generator
    $$('#teacherSubTabs .tab-pill').forEach((b) => {
      b.addEventListener('click', () => {
        if (!b.dataset.tsub) return;
        ui.teacherSub = b.dataset.tsub;
        renderTeacher();
      });
    });

    // ==================== SỰ KIỆN SỔ ĐIỂM ====================
    $('#gbClassSelect')?.addEventListener('change', (e) => {
      ui.gbClass = e.target.value;
      ui.gbLastSyncedKeys = [];
      renderTeacherGradebook(Store.getUniqueClasses());
    });
    $('#gbExamFileSelect')?.addEventListener('change', (e) => {
      ui.gbSelectedExamKey = e.target.value;
      if (e.target.value) Store.markExamFileViewed(e.target.value);
      renderTeacherGradebook(Store.getUniqueClasses());
    });
    $('#gbTargetColSelect')?.addEventListener('change', () => {
      renderTeacherGradebook(Store.getUniqueClasses());
    });
    $('#gbSearchInput')?.addEventListener('input', (e) => {
      ui.gbSearch = e.target.value;
      renderTeacherGradebook(Store.getUniqueClasses());
    });
    $('#gbSyncNowBtn')?.addEventListener('click', () => {
      const examKey = $('#gbExamFileSelect')?.value || ui.gbSelectedExamKey;
      const targetCol = $('#gbTargetColSelect')?.value || 'tx1';
      const cls = ui.gbClass || 'all';
      if (!examKey) return toast('Chưa có file kết quả đề thi nào để đồng bộ.', 'warn');
      const res = Store.syncExamFileToGradebook(examKey, targetCol, cls);
      if (!res.syncedCount) {
        toast(`Chưa có học sinh nào của ${cls === 'all' ? 'các lớp' : 'lớp ' + cls} nộp bài trong file "${res.examTitle}".`, 'warn');
        return;
      }
      ui.gbLastSyncedKeys = res.updatedKeys || [];
      ui.gbLastSyncedCol = targetCol;
      renderTeacherGradebook(Store.getUniqueClasses());
      toast(`✅ Đã đồng bộ ${res.syncedCount} điểm từ "${res.examTitle}" vào cột ${res.colLabel}!`, 'success');
    });
    $('#gbDownloadExamFileBtn')?.addEventListener('click', () => exportSingleExamResultFile());
    $('#gbDownloadExamPdfBtn')?.addEventListener('click', () => openSingleExamResultPdf());
    $('#gbDownloadExcelBtn')?.addEventListener('click', exportGradebookExcel);
    $('#gbDownloadPdfBtn')?.addEventListener('click', openGradebookPdfReport);

    // ==================== SỰ KIỆN KHO GAME HỌC TẬP ====================
    ui.gameUploadSource = 'html';
    ui.pendingGameHtml = '';
    ui.pendingGameFileName = '';

    $$('#gameUploadSourceTabs .mode-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.gameUploadSource = btn.dataset.gsource || 'html';
        $$('#gameUploadSourceTabs .mode-btn').forEach((b) => b.classList.toggle('active', b === btn));
        $('#gameSourceHtmlBox')?.classList.toggle('hidden', ui.gameUploadSource !== 'html');
        $('#gameSourceUrlBox')?.classList.toggle('hidden', ui.gameUploadSource !== 'url');
      });
    });

    $('#gameHtmlFileInput')?.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        ui.pendingGameHtml = String(reader.result || '');
        ui.pendingGameFileName = file.name;
        const lbl = $('#gameFileNameLabel');
        if (lbl) lbl.textContent = `✅ Đã chọn: ${file.name} (${Math.max(1, Math.round(file.size / 1024))} KB)`;
        if (!$('#gameTitleInput').value.trim()) {
          $('#gameTitleInput').value = file.name.replace(/\.(html?|HTML?)$/, '').replace(/[_-]+/g, ' ');
        }
      };
      reader.readAsText(file, 'utf-8');
    });

    $('#teacherGameUploadForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const title = $('#gameTitleInput').value.trim();
      const grade = $('#gameGradeSelect').value;
      const topic = $('#gameTopicInput').value.trim() || 'Địa lí THPT';
      const icon = $('#gameIconSelect').value || '🎮';
      const theme = $('#gameThemeSelect').value || 'neon';
      const description = $('#gameDescInput').value.trim();
      if (!title) return toast('Cô vui lòng nhập tên trò chơi.', 'warn');

      if (ui.gameUploadSource === 'html') {
        if (!ui.pendingGameHtml) return toast('Cô vui lòng chọn file Game (.html / .htm) trước khi đăng.', 'warn');
        Store.addCustomGame({
          title,
          grade,
          topic,
          icon,
          theme,
          description,
          sourceType: 'html',
          htmlContent: ui.pendingGameHtml,
          fileName: ui.pendingGameFileName
        });
        ui.pendingGameHtml = '';
        ui.pendingGameFileName = '';
        if ($('#gameHtmlFileInput')) $('#gameHtmlFileInput').value = '';
        if ($('#gameFileNameLabel')) $('#gameFileNameLabel').textContent = 'Chạm để chọn file Game (.html / .htm) từ máy tính';
      } else {
        const url = $('#gameUrlInput').value.trim();
        if (!url || !/^https?:\/\//i.test(url)) {
          return toast('Cô vui lòng dán đường link Game hợp lệ (bắt đầu bằng https://).', 'warn');
        }
        Store.addCustomGame({
          title,
          grade,
          topic,
          icon,
          theme,
          description,
          sourceType: 'url',
          url
        });
        $('#gameUrlInput').value = '';
      }

      $('#gameTitleInput').value = '';
      $('#gameTopicInput').value = '';
      $('#gameDescInput').value = '';
      renderTeacherGames();
      toast(`🎮 Đã đăng trò chơi "${title}" lên kho Game thành công!`, 'success');
    });

    $$('#gameFilterTabs .tab-pill').forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.gameGradeFilter = btn.dataset.ggrade;
        renderTeacherGames();
      });
    });
    $('#gameSearchInput')?.addEventListener('input', (e) => {
      ui.gameSearch = e.target.value;
      renderTeacherGames();
    });
    $('#closeGamePlayerBtn')?.addEventListener('click', closeGamePlayerModal);
    $('#gamePlayerModal')?.addEventListener('click', (e) => {
      if (e.target.id === 'gamePlayerModal') closeGamePlayerModal();
    });

    ['#academicYearPrefix', '#saStt', '#saClass', '#saFullName'].forEach((sel) => {
      $(sel)?.addEventListener('input', updateSingleAccountLivePreview);
    });

    $('#singleAccountForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const name = $('#saFullName').value.trim();
      const cls = $('#saClass').value.trim();
      const stt = $('#saStt').value;
      const year = $('#academicYearPrefix').value || '27';
      if (!name || !cls) return;
      const { student, updated } = Store.addStudentWithCreds(name, cls, stt, year);
      $('#saFullName').value = '';
      $('#saStt').value = Number(stt) + 1;
      renderHeader();
      renderTeacher();
      toast(
        `${updated ? 'Đã cập nhật' : 'Đã tạo'} tài khoản ${student.name}: ID ${student.accountId} · MK ${student.password}`,
        'success'
      );
    });

    $('#excelUploadInput').addEventListener('change', (e) => {
      handleExcelFileUpload(e.target.files[0]);
      e.target.value = '';
    });

    $('#fillDemoPasteBtn').addEventListener('click', () => {
      $('#excelPasteArea').value =
        'STT\tHỌ VÀ TÊN\tLỚP\n01\tPhạm Minh Tuấn\t12a17\n02\tNguyễn Thị Lan Anh\t12a17\n03\tTrần Quốc Huy\t11a3\n04\tLê Hoàng Mai\t10a5';
      const yr = $('#academicYearPrefix').value || '27';
      ui.excelPreviewRows = Store.parsePastedText($('#excelPasteArea').value, yr);
      renderExcelPreview();
      toast(`Đã tạo bản xem trước ${ui.excelPreviewRows.length} tài khoản mẫu!`, 'success');
    });

    $('#parsePasteExcelBtn').addEventListener('click', () => {
      const yr = $('#academicYearPrefix').value || '27';
      ui.excelPreviewRows = Store.parsePastedText($('#excelPasteArea').value, yr);
      if (!ui.excelPreviewRows.length) {
        return toast('Chưa có dòng dữ liệu hợp lệ (cần STT | HỌ VÀ TÊN | LỚP).', 'warn');
      }
      renderExcelPreview();
      toast(`Đã phân tích ${ui.excelPreviewRows.length} học sinh!`, 'success');
    });

    $('#confirmImportAccountsBtn').addEventListener('click', () => {
      if (!ui.excelPreviewRows.length) return;
      const { created, updated } = Store.bulkUpsertStudents(ui.excelPreviewRows);
      ui.excelPreviewRows = [];
      $('#excelPasteArea').value = '';
      renderHeader();
      renderTeacher();
      toast(`✅ Hoàn tất: tạo mới ${created} & cập nhật ${updated} tài khoản học sinh!`, 'success');
    });

    $('#exportPreviewAccountsBtn').addEventListener('click', () => {
      if (ui.excelPreviewRows.length) exportAccountsExcel(ui.excelPreviewRows, '_MoiTao');
    });
    $('#exportAccountsExcelBtn').addEventListener('click', () => {
      const st = Store.getState();
      const target = ui.teacherClassFilter === 'all' ? st.students : st.students.filter((s) => s.className === ui.teacherClassFilter);
      exportAccountsExcel(target, ui.teacherClassFilter === 'all' ? '' : '_' + ui.teacherClassFilter);
    });
    $('#downloadSampleExcelBtn').addEventListener('click', exportSampleExcelTemplate);
    $('#downloadClassSampleBtn')?.addEventListener('click', exportSampleExcelTemplate);

    // Tab Lớp học: Tạo lớp & Upload Excel riêng từng lớp
    $('#createClassForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const raw = $('#newClassNameInput').value.trim();
      const created = Store.addClass(raw);
      if (!created) return;
      $('#newClassNameInput').value = '';
      ui.selectedUploadClass = created;
      ui.teacherClassFilter = created;
      renderTeacher();
      toast(`✅ Đã tạo lớp ${created}! Bạn có thể tải danh sách Excel cho lớp này ngay.`, 'success');
    });

    $('#classUploadSelect')?.addEventListener('change', (e) => {
      ui.selectedUploadClass = e.target.value;
      ui.teacherClassFilter = e.target.value;
      renderTeacher();
    });

    $('#classExcelUploadInput')?.addEventListener('change', (e) => {
      const cls = $('#classUploadSelect')?.value || ui.selectedUploadClass;
      handleExcelFileUpload(e.target.files[0], cls, true);
      e.target.value = '';
    });

    $('#importClassPasteBtn')?.addEventListener('click', () => {
      const cls = $('#classUploadSelect')?.value || ui.selectedUploadClass;
      const yr = $('#academicYearPrefix')?.value || '27';
      const rows = Store.parsePastedText($('#classPasteArea').value, yr, cls);
      if (!rows.length) return toast('Chưa có dòng học sinh hợp lệ để nhập vào lớp ' + cls, 'warn');
      const { created, updated } = Store.bulkUpsertStudents(rows);
      $('#classPasteArea').value = '';
      ui.teacherClassFilter = cls;
      renderHeader();
      renderTeacher();
      toast(`✅ Lớp ${cls}: đã tạo mới ${created} & cập nhật ${updated} tài khoản!`, 'success');
    });

    // Tab Upload Lý thuyết (Word .docx)
    $('#downloadSampleTheoryDocxBtn')?.addEventListener('click', async () => {
      try {
        await Docx.downloadSampleTheoryDocx();
        toast('Đã tải file Word mẫu Lý thuyết (.docx)!', 'success');
      } catch (err) {
        toast(err.message, 'warn');
      }
    });

    $('#upTheoryDocxInput')?.addEventListener('change', async (e) => {
      const file = e.target.files[0];
      e.target.value = '';
      if (!file) return;
      try {
        const paragraphs = await Docx.readDocxFile(file);
        ui.pendingTheoryDraft = Docx.parseTheoryFromParagraphs(paragraphs, {
          grade: $('#upTheoryGrade').value,
          topic: $('#upTheoryTopic').value.trim() || 'Bài giảng giáo viên',
          title: $('#upTheoryTitle').value.trim()
        });
        renderTheoryUploadPreview();
        toast(`Đã đọc file Word "${file.name}" và phân bậc bài học thành công!`, 'success');
      } catch (err) {
        toast(err.message || 'Không đọc được file .docx!', 'warn');
      }
    });

    $('#parseTheoryPasteBtn')?.addEventListener('click', () => {
      const text = $('#upTheoryPasteArea').value.trim();
      if (!text) return toast('Hãy dán dàn ý bài học hoặc chọn file Word .docx!', 'warn');
      ui.pendingTheoryDraft = Docx.parseTheoryFromPlainText(text, {
        grade: $('#upTheoryGrade').value,
        topic: $('#upTheoryTopic').value.trim() || 'Bài giảng giáo viên',
        title: $('#upTheoryTitle').value.trim() || 'Bài giảng Lý thuyết Địa lí ' + $('#upTheoryGrade').value
      });
      renderTheoryUploadPreview();
      toast('Đã tạo bản xem trước phân bậc bài học!', 'success');
    });

    $('#demoTheoryLoadBtn')?.addEventListener('click', () => {
      $('#upTheoryTitle').value = 'Vùng kinh tế Đông Nam Bộ (Bài giảng GV)';
      $('#upTheoryTopic').value = 'Các vùng kinh tế VN';
      $('#upTheoryGrade').value = '12';
      $('#upTheoryPasteArea').value =
        'I. VỊ TRÍ ĐỊA LÍ VÀ PHẠM VI LÃNH THỔ\n1. Vị trí cầu nối chiến lược\n- Giáp Tây Nguyên, Duyên hải Nam Trung Bộ, ĐB sông Cửu Long và Campuchia\n- Có TP. Hồ Chí Minh là đầu tàu kinh tế lớn nhất cả nước\nII. THẾ MẠNH PHÁT TRIỂN KINH TẾ\n1. Công nghiệp và Dịch vụ\n- Dẫn đầu cả nước về giá trị sản xuất công nghiệp và thu hút vốn FDI\n- Khai thác dầu khí lớn nhất ở thềm lục địa phía Nam\n2. Nông nghiệp chuyên canh\n- Vùng trồng cao su và điều lớn nhất Việt Nam trên đất xám và đất badan';
      $('#parseTheoryPasteBtn').click();
    });

    $('#publishTheoryBtn')?.addEventListener('click', () => {
      if (!ui.pendingTheoryDraft) return;
      Store.addCustomLesson(ui.pendingTheoryDraft);
      const addedTitle = ui.pendingTheoryDraft.title;
      ui.pendingTheoryDraft = null;
      $('#upTheoryTitle').value = '';
      $('#upTheoryPasteArea').value = '';
      renderTeacher();
      toast(`🚀 Đã đăng bài "${addedTitle}" vào thư viện Lý thuyết cho học sinh!`, 'success');
    });

    // Tab Upload Đề thi 18-4-6 (Word .docx với gạch chân)
    $('#downloadSampleExamDocxBtn')?.addEventListener('click', async () => {
      try {
        await Docx.downloadSampleExamDocx();
        toast('Đã tải đề mẫu Word 18-4-6 (.docx) có sẵn gạch chân đáp án!', 'success');
      } catch (err) {
        toast(err.message, 'warn');
      }
    });

    $('#upExamDocxInput')?.addEventListener('change', async (e) => {
      const file = e.target.files[0];
      e.target.value = '';
      if (!file) return;
      try {
        const paragraphs = await Docx.readDocxFile(file);
        ui.pendingExamDraft = Docx.parseExamFromParagraphs(paragraphs, {
          grade: $('#upExamGrade').value,
          title: $('#upExamTitle').value.trim() || file.name.replace(/\.docx$/i, '')
        });
        renderExamUploadPreview();
        const allDraftQs = [...ui.pendingExamDraft.part1, ...ui.pendingExamDraft.part2, ...ui.pendingExamDraft.part3];
        const mCnt = allDraftQs.reduce((a, q) => { const c = countQuestionMedia(q); a.t += c.tables; a.i += c.images; return a; }, { t: 0, i: 0 });
        const mNote = mCnt.t || mCnt.i ? ` · 📊 ${mCnt.t} bảng · 📈 ${mCnt.i} biểu đồ` : '';
        toast(
          `Đã đọc đề Word: P1 (${ui.pendingExamDraft.part1.length} câu), P2 (${ui.pendingExamDraft.part2.length} câu), P3 (${ui.pendingExamDraft.part3.length} câu)${mNote}!`,
          'success'
        );
      } catch (err) {
        toast(err.message || 'Không đọc được file đề .docx!', 'warn');
      }
    });

    $('#demoExamLoadBtn')?.addEventListener('click', () => {
      // Tạo đề mẫu chuẩn 18-4-6 mô phỏng đúng đầu ra đọc từ file Word có gạch chân
      const title = $('#upExamTitle').value.trim() || 'Đề kiểm tra Địa lí 12 chuẩn 18–4–6 (Mẫu Word)';
      const grade = $('#upExamGrade').value;
      const p1 = MCQ.slice(0, 18).map((q, i) => ({
        id: `demo-p1-${i + 1}`,
        grade: q.grade,
        topic: title,
        level: q.level,
        stem: q.stem,
        options: q.options,
        answer: q.answer,
        hasDetectedUnderline: true,
        explanation: q.explanation
      }));
      const p2 = TF.slice(0, 4).map((q, i) => ({
        id: `demo-p2-${i + 1}`,
        grade: q.grade,
        topic: title,
        title: q.title,
        context: q.context,
        statements: q.statements
      }));
      const p3 = [
        { id: 'demo-p3-1', grade: '12', category: 'Đề GV', topic: title, stem: 'Hiệu nhiệt độ tháng cao nhất (29,4°C) và thấp nhất (28,2°C) là bao nhiêu °C?', numericAnswer: 1.2, tolerance: 0.05, acceptedText: ['1,2', '1.2'], displayAnswer: '1,2', steps: ['29,4 − 28,2 = 1,2°C (nhập 1,2 hoặc 1.2 đều đúng).'] },
        ...SA.slice(0, 5).map((q, i) => Object.assign({}, q, { id: `demo-p3-${i + 2}`, displayAnswer: String(q.numericAnswer).replace('.', ',') }))
      ];
      ui.pendingExamDraft = { id: 'exam-' + Date.now(), title, grade, createdAt: Store.getToday(), part1: p1, part2: p2, part3: p3 };
      renderExamUploadPreview();
      toast('✨ Đã nạp đề mẫu chuẩn 18 câu TN · 4 câu Đúng/Sai · 6 câu Trả lời ngắn!', 'success');
    });

    $('#publishExamBtn')?.addEventListener('click', () => {
      if (!ui.pendingExamDraft) return;
      Store.addCustomExam(ui.pendingExamDraft);
      const t = ui.pendingExamDraft.title;
      ui.pendingExamDraft = null;
      $('#upExamTitle').value = '';
      renderTeacher();
      toast(`🚀 Đã đăng "${t}" vào mục Trắc nghiệm cho học sinh làm bài!`, 'success');
    });

    $('#teacherClassFilter').addEventListener('change', (e) => {
      ui.teacherClassFilter = e.target.value;
      renderTeacher();
    });
    $('#teacherStudentSearch').addEventListener('input', (e) => {
      ui.teacherSearch = e.target.value;
      renderTeacher();
    });

    if ($('#asStartDate')) $('#asStartDate').value = Store.getToday();
    $('#asDeadline').value = Store.isoDateOffset(2);
    $('#asUseMatrix')?.addEventListener('change', (e) => {
      $('#asMatrixFieldsWrap')?.classList.toggle('hidden', !e.target.checked);
    });
    $('#asOpenMatrixStudioBtn')?.addEventListener('click', () => {
      ui.teacherSub = 'bank-matrix';
      renderTeacher();
    });
    $('#asQuickOpenMonitorBtn')?.addEventListener('click', () => {
      if (typeof openLiveMonitorModal === 'function') openLiveMonitorModal();
    });
    const syncAsKindModeUI = () => {
      const checked = document.querySelector('input[name="asKindMode"]:checked');
      const isLesson = checked && checked.value === 'lesson';
      $('#asLessonPickerWrap')?.classList.toggle('hidden', !isLesson);
      $('#asExamTimeRow')?.classList.toggle('hidden', isLesson);
      $('#asMatrixConfigBox')?.classList.toggle('hidden', isLesson);
      $('#asExamPermBox')?.classList.toggle('hidden', isLesson);
      $('#asStep4SecurityBox')?.classList.toggle('hidden', isLesson);
      if ($('#asTitleLabel')) $('#asTitleLabel').textContent = isLesson ? 'Tên bài học' : 'Tên bài kiểm tra';
      if ($('#assignSaveSubmitBtn')) {
        $('#assignSaveSubmitBtn').textContent = isLesson ? '💾 Lưu & Giao bài học cho lớp' : '💾 Lưu & Giao bài kiểm tra cho lớp';
      }
    };
    $$('input[name="asKindMode"]').forEach((r) => r.addEventListener('change', syncAsKindModeUI));
    $('#asLessonSelect')?.addEventListener('change', (e) => {
      const opt = e.target.selectedOptions && e.target.selectedOptions[0];
      if (!opt || !opt.value) return;
      if (opt.dataset.title && $('#asTitle')) $('#asTitle').value = opt.dataset.title;
      if (opt.dataset.grade && $('#asGrade')) $('#asGrade').value = opt.dataset.grade;
    });
    syncAsKindModeUI();
    $('#asAllowRetake')?.addEventListener('change', (e) => {
      $('#asRetakeLimitWrap')?.classList.toggle('hidden', !e.target.checked);
    });
    const updateAsScoreTotalBadge = () => {
      const p1 = Number($('#asScoreP1')?.value || 0);
      const p2 = Number($('#asScoreP2')?.value || 0);
      const p3 = Number($('#asScoreP3')?.value || 0);
      const sum = Number((p1 + p2 + p3).toFixed(2));
      const badge = $('#asScoreTotalBadge');
      if (!badge) return;
      const ok = Math.abs(sum - 10) <= 0.01;
      badge.className = 'pill-soft ' + (ok ? 'grade-pill-10' : 'pill-danger');
      badge.textContent = ok
        ? `Tổng: ${sum.toFixed(1).replace('.', ',')} / 10 điểm ✓`
        : `Tổng: ${sum.toFixed(2).replace('.', ',')} / 10 điểm ⚠️ (cần = 10)`;
    };
    ['#asScoreP1', '#asScoreP2', '#asScoreP3'].forEach((sel) => {
      $(sel)?.addEventListener('input', updateAsScoreTotalBadge);
    });
    updateAsScoreTotalBadge();
    const syncAdvancedMonitorMaster = () => {
      const anyOn = Boolean(
        $('#asMonitorWeb')?.checked ||
        $('#asMonitorApp')?.checked ||
        $('#asScanBackgroundApps')?.checked ||
        $('#asScanTabScreen')?.checked ||
        $('#asScanScreenshot')?.checked
      );
      if ($('#asEnableAntiCheat')) $('#asEnableAntiCheat').checked = anyOn;
      if ($('#asAntiCheatMaxLock')) $('#asAntiCheatMaxLock').disabled = !anyOn;
    };
    ['#asMonitorWeb', '#asMonitorApp', '#asScanBackgroundApps', '#asScanTabScreen', '#asScanScreenshot'].forEach((sel) => {
      $(sel)?.addEventListener('change', syncAdvancedMonitorMaster);
    });
    syncAdvancedMonitorMaster();

    const getActiveAssignMatrix = () => {
      const st = Store.getState();
      const mxId = $('#asMatrixSelect')?.value || '__current__';
      return mxId !== '__current__'
        ? (st.customMatrices || []).find((m) => m.id === mxId) || bmState.activeMatrix || getDefaultPresetMatrix()
        : bmState.activeMatrix || getDefaultPresetMatrix();
    };

    const swapAssignQuestion = (partKey, qIdx) => {
      const ex = ui.asPreviewExam;
      if (!ex || !Array.isArray(ex[partKey]) || !ex[partKey][qIdx]) return;
      const oldQ = ex[partKey][qIdx];
      const qSource = $('#asQuestionSource')?.value || 'teacher_priority';
      const { poolMcq, poolTf, poolSa } = getMatrixQuestionPools(qSource);
      const pool = partKey === 'part1' ? poolMcq : partKey === 'part2' ? poolTf : poolSa;
      const mx = getActiveAssignMatrix();
      const mxKey = (mx && (mx.id || mx.title)) || '__current__';
      const hist = getMatrixUsedHistory(mxKey);

      if (!ui.asSwappedOutIds) ui.asSwappedOutIds = new Set();
      if (oldQ.id) ui.asSwappedOutIds.add(String(oldQ.id));
      const oldNs = normQuestionKey(oldQ);
      if (!ui.asSwappedOutStems) ui.asSwappedOutStems = new Set();
      if (oldNs) ui.asSwappedOutStems.add(oldNs);

      const curIds = new Set();
      const curStems = new Set();
      [...(ex.part1 || []), ...(ex.part2 || []), ...(ex.part3 || [])].forEach((q) => {
        if (!q) return;
        if (q.id) curIds.add(String(q.id));
        const ns = normQuestionKey(q);
        if (ns) curStems.add(ns);
      });

      const notInCurrent = pool.filter((q) => {
        if (!q || curIds.has(String(q.id))) return false;
        const ns = normQuestionKey(q);
        if (ns && curStems.has(ns)) return false;
        return true;
      });
      const strictlyFresh = notInCurrent.filter((q) => {
        if (hist.ids.has(String(q.id)) || ui.asSwappedOutIds.has(String(q.id))) return false;
        const ns = normQuestionKey(q);
        if (ns && (hist.stems.has(ns) || ui.asSwappedOutStems.has(ns))) return false;
        return true;
      });
      const notSwapped = notInCurrent.filter((q) => {
        if (ui.asSwappedOutIds.has(String(q.id))) return false;
        const ns = normQuestionKey(q);
        if (ns && ui.asSwappedOutStems.has(ns)) return false;
        return true;
      });
      const activePool = strictlyFresh.length ? strictlyFresh : notSwapped.length ? notSwapped : notInCurrent;
      if (!activePool.length) {
        toast('⚠️ Kho câu hỏi đã hết câu khác để đổi (không trùng với các câu đang có trong đề). Cô có thể nạp thêm câu vào Ngân hàng!', 'warn');
        return;
      }
      const topic = oldQ.matrixTopic || oldQ.topic || '';
      const grade = oldQ.grade || ex.grade || '12';
      const level = oldQ.matrixLevel || oldQ.level || '';
      const ranked = activePool
        .map((q) => ({ q, s: scoreTopicMatch(q, topic, grade, level, true) + Math.random() * 16 }))
        .sort((a, b) => b.s - a.s);
      let replacement = Object.assign({}, ranked[0].q, { matrixTopic: topic, matrixLevel: level });
      if (partKey === 'part1') replacement = shuffleMcqOptions(replacement);
      ex[partKey][qIdx] = replacement;
      ex._teacherEdited = true;
      if ($('#asDeliveryMode')) $('#asDeliveryMode').value = 'fixed_preview';
      recordMatrixUsedHistory(mxKey, { part1: partKey === 'part1' ? [replacement] : [], part2: partKey === 'part2' ? [replacement] : [], part3: partKey === 'part3' ? [replacement] : [] });
      renderAssignMatrixPreviewBox();
      const partLabel = partKey === 'part1' ? 'Phần I (TN)' : partKey === 'part2' ? 'Phần II (Đ/S)' : 'Phần III (TLN)';
      toast(`🔄 Đã đổi Câu ${qIdx + 1} (${partLabel}) sang câu mới không trùng!`, 'success');
    };

    const deleteAssignQuestion = (partKey, qIdx) => {
      const ex = ui.asPreviewExam;
      if (!ex || !Array.isArray(ex[partKey]) || !ex[partKey][qIdx]) return;
      ex[partKey].splice(qIdx, 1);
      ex._teacherEdited = true;
      if ($('#asDeliveryMode')) $('#asDeliveryMode').value = 'fixed_preview';
      renderAssignMatrixPreviewBox();
      const partLabel = partKey === 'part1' ? 'Phần I (TN)' : partKey === 'part2' ? 'Phần II (Đ/S)' : 'Phần III (TLN)';
      toast(`🗑️ Đã xóa Câu ${qIdx + 1} (${partLabel}) khỏi bộ đề giao bài!`, 'success');
    };

    const renderAssignMatrixPreviewBox = () => {
      const box = $('#asMatrixExamPreview');
      const generated = ui.asPreviewExam;
      if (!box) return;
      if (!generated) {
        box.classList.add('hidden');
        return;
      }
      box.classList.remove('hidden');
      const p1 = generated.part1 || [];
      const p2 = generated.part2 || [];
      const p3 = generated.part3 || [];
      if (!p1.length && !p2.length && !p3.length) {
        box.innerHTML = '<p class="small" style="color:#b91c1c;margin:0;">⚠️ Bộ câu hỏi hiện chưa có câu nào. Cô bấm <strong>📥 Lấy đề qua từ Ma trận</strong> hoặc <strong>✏️ Chỉnh Ma trận</strong> để nạp thêm câu hỏi.</p>';
        return;
      }
      const letters = ['A', 'B', 'C', 'D'];
      const totalQ = p1.length + p2.length + p3.length;
      const freshBadge =
        generated.reusedFromPrevCount > 0
          ? `<span class="pill-soft pill-level-vd">⚠️ Dùng lại ${generated.reusedFromPrevCount} câu do kho đã hết câu mới</span>`
          : `<span class="pill-soft grade-pill-10">✨ 100% câu mới · 0 trùng đề trước</span>`;

      const renderPartSection = (partKey, titleText, list) => {
        if (!list.length) return '';
        return `
          <div class="as-mx-prev-part-head">${titleText} (${list.length} câu)</div>
          ${list
            .map((q, i) => {
              let bodyHtml = '';
              let ansHtml = '';
              if (partKey === 'part1') {
                bodyHtml = renderRichQuestionTextAndMedia(q, q.stem, {
                  stemTag: 'div',
                  stemClass: 'as-mx-prev-q-text',
                  prefixHtml: `<b>Câu ${i + 1}:</b> `,
                  compact: true
                });
                const optsShort = (q.options || [])
                  .map((o, oi) => `<span class="${oi === Number(q.answer) ? 'is-ans-ok' : ''}"><b>${letters[oi]}.</b> ${esc(o)}</span>`)
                  .join(' · ');
                ansHtml = `<div class="as-mx-prev-q-meta">${optsShort}</div>`;
              } else if (partKey === 'part2') {
                bodyHtml = renderRichQuestionTextAndMedia(q, q.context || q.title || '', {
                  stemTag: 'div',
                  stemClass: 'as-mx-prev-q-text',
                  prefixHtml: `<b>Câu ${i + 1}:</b> `,
                  compact: true
                });
                ansHtml = `<div class="as-mx-prev-q-meta">${(q.statements || []).map((s) => `<span><b>${s.key})</b> ${esc(s.text)} <strong class="${s.answer ? 'is-ans-ok' : ''}">[${s.answer ? 'Đ' : 'S'}]</strong></span>`).join('<br/>')}</div>`;
              } else {
                bodyHtml = renderRichQuestionTextAndMedia(q, q.stem, {
                  stemTag: 'div',
                  stemClass: 'as-mx-prev-q-text',
                  prefixHtml: `<b>Câu ${i + 1}:</b> `,
                  compact: true
                });
                ansHtml = `<div class="as-mx-prev-q-meta">Đáp số chuẩn: <strong class="is-ans-ok">${esc(q.displayAnswer || (q.acceptedText && q.acceptedText[0]) || '')}</strong></div>`;
              }
              return `
                <div class="as-mx-prev-q-card">
                  <div class="as-mx-prev-q-main">
                    ${bodyHtml}
                    ${ansHtml}
                  </div>
                  <div class="as-mx-prev-q-actions">
                    <button type="button" class="as-mx-q-btn is-swap" data-as-swap-part="${partKey}" data-as-swap-idx="${i}" title="Đổi sang 1 câu khác không trùng">🔄 Đổi câu</button>
                    <button type="button" class="as-mx-q-btn is-del" data-as-del-part="${partKey}" data-as-del-idx="${i}" title="Xóa câu này khỏi đề">🗑️ Xóa</button>
                  </div>
                </div>`;
            })
            .join('')}`;
      };

      box.innerHTML = `
        <div class="as-mx-prev-head">
          <div>
            <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
              <strong>✅ Mã đề ${esc(generated.code || '101')} (${totalQ} câu): ${p1.length} TN · ${p2.length} Đ/S · ${p3.length} TLN</strong>
              ${freshBadge}
            </div>
            ${
              generated.shortages > 0
                ? `<div class="small" style="color:#b45309;margin-top:3px;">Lưu ý: nguồn câu hỏi hiện thiếu ${generated.shortages} câu so với Ma trận (không lấy lặp câu).</div>`
                : '<div class="small muted" style="margin-top:3px;">Cô có thể bấm <b>🔄 Đổi câu</b>, <b>🗑️ Xóa</b> từng câu bên dưới hoặc bấm <b>📄 Xuất Đề PDF (A4)</b> để in giấy.</div>'
            }
          </div>
          <div class="btn-row">
            <button type="button" class="btn btn-orange btn-sm" id="asExportPreviewPdfBtn">📄 Xuất Đề PDF (A4)</button>
            <button type="button" class="cat-mini" id="asRegenPreviewBtn">🔀 Tạo đề mới khác đề trước</button>
            <button type="button" class="cat-mini" id="asDownloadPreviewDocxBtn">📝 Tải Word (.docx)</button>
            <button type="button" class="cat-mini" id="asResetMatrixHistoryBtn" title="Cho phép dùng lại các câu hỏi đã lấy ở các bộ đề trước">♻️ Reset kho câu</button>
          </div>
        </div>
        <div class="as-mx-prev-list">
          ${renderPartSection('part1', 'PHẦN I · Trắc nghiệm nhiều phương án', p1)}
          ${renderPartSection('part2', 'PHẦN II · Trắc nghiệm Đúng / Sai', p2)}
          ${renderPartSection('part3', 'PHẦN III · Trắc nghiệm Trả lời ngắn', p3)}
        </div>`;

      $('#asExportPreviewPdfBtn', box)?.addEventListener('click', () => {
        if (!ui.asPreviewExam) return;
        ui.asPreviewExam.title = ($('#asTitle')?.value || '').trim() || ui.asPreviewExam.title;
        ui.asPreviewExam.durationMinutes = Number($('#asDurationMinutes')?.value || ui.asPreviewExam.durationMinutes || 35);
        openGeneratedExamPdf(ui.asPreviewExam);
      });
      $('#asRegenPreviewBtn', box)?.addEventListener('click', generateAssignPreviewExam);
      $('#asDownloadPreviewDocxBtn', box)?.addEventListener('click', async () => {
        try {
          await window.DocxParser.exportExamToDocx(ui.asPreviewExam);
          toast('📝 Đã tải đề vừa tạo ra file Word (.docx) kèm đáp án gạch chân!', 'success');
        } catch (err) {
          toast(err.message || 'Không thể tải file Word.', 'warn');
        }
      });
      $('#asResetMatrixHistoryBtn', box)?.addEventListener('click', () => {
        const mx = getActiveAssignMatrix();
        const mxKey = (mx && (mx.id || mx.title)) || '__current__';
        resetMatrixUsedHistory(mxKey);
        ui.asSwappedOutIds = new Set();
        ui.asSwappedOutStems = new Set();
        toast('♻️ Đã làm mới lịch sử câu hỏi đã dùng — lần lấy đề tiếp theo sẽ dùng toàn bộ kho câu!', 'success');
      });
      $$('[data-as-swap-part]', box).forEach((btn) => {
        btn.addEventListener('click', () => {
          swapAssignQuestion(btn.dataset.asSwapPart, Number(btn.dataset.asSwapIdx));
        });
      });
      $$('[data-as-del-part]', box).forEach((btn) => {
        btn.addEventListener('click', () => {
          deleteAssignQuestion(btn.dataset.asDelPart, Number(btn.dataset.asDelIdx));
        });
      });
    };

    const generateAssignPreviewExam = () => {
      const chosenMatrix = getActiveAssignMatrix();
      const mxKey = (chosenMatrix && (chosenMatrix.id || chosenMatrix.title)) || '__current__';
      const qSource = $('#asQuestionSource')?.value || 'teacher_priority';
      const examTitle = ($('#asTitle')?.value || '').trim() || chosenMatrix.title || 'Đề kiểm tra từ Ma trận';
      const durMins = Number($('#asDurationMinutes')?.value || 35);

      // Gom toàn bộ câu hỏi đã lấy ở các đề trước (lưu trong lịch sử + đề đang xem hiện tại) để đề mới KHÔNG TRÙNG câu nào (TN, ĐS, TLN)!
      const hist = getMatrixUsedHistory(mxKey);
      const excludeIds = new Set(hist.ids);
      const excludeStems = new Set(hist.stems);
      if (ui.asPreviewExam) {
        [...(ui.asPreviewExam.part1 || []), ...(ui.asPreviewExam.part2 || []), ...(ui.asPreviewExam.part3 || [])].forEach((q) => {
          if (!q) return;
          if (q.id) excludeIds.add(String(q.id));
          const ns = normQuestionKey(q);
          if (ns) excludeStems.add(ns);
        });
      }

      const generated = assembleStrictNoRepeatExamFromMatrix(chosenMatrix, {
        questionSource: qSource,
        title: examTitle,
        durationMinutes: durMins,
        examIndex: hist.examCount,
        excludeIds,
        excludeStems
      });
      ui.asPreviewExam = generated;
      ui.asSwappedOutIds = new Set();
      ui.asSwappedOutStems = new Set();
      if ($('#asDeliveryMode')) $('#asDeliveryMode').value = 'fixed_preview';

      if (generated.part1.length || generated.part2.length || generated.part3.length) {
        recordMatrixUsedHistory(mxKey, generated);
      }
      renderAssignMatrixPreviewBox();
      if (!generated.part1.length && !generated.part2.length && !generated.part3.length) return;
      const freshNote = generated.reusedFromPrevCount > 0
        ? ` (${generated.freshCount} câu mới, ${generated.reusedFromPrevCount} câu do kho đã hết câu chưa dùng)`
        : ' · 100% câu mới, 0 trùng đề trước';
      toast(`⚡ Đã tạo Mã đề ${generated.code}: ${generated.part1.length} TN · ${generated.part2.length} Đ/S · ${generated.part3.length} TLN${freshNote}!`, 'success');
    };

    $('#asGenerateMatrixPreviewBtn')?.addEventListener('click', generateAssignPreviewExam);

    $('#createAssignmentForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const channels = [];
      if ($('#asRemindWeb')?.checked) channels.push('Web');
      if ($('#asRemindZalo')?.checked) channels.push('Zalo OA');
      if ($('#asRemindEmail')?.checked) channels.push('Email');
      if ($('#asRemindSms')?.checked) channels.push('SMS');
      let selectedClasses = Array.isArray(ui.asSelectedClasses) && ui.asSelectedClasses.length
        ? [...ui.asSelectedClasses]
        : ['Tất cả'];

      // Cảnh báo thông minh nếu tên bài có ghi tên lớp (VD: 12A20) nhưng ở Bước 3 cô đang chọn nhầm lớp khác từ bài trước!
      const rawTitleText = String($('#asTitle')?.value || '').trim();
      const allSchoolClasses = Store.getUniqueClasses();
      const mentionedClasses = allSchoolClasses.filter((c) => new RegExp(`\\b${c.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'i').test(rawTitleText));
      if (
        mentionedClasses.length > 0 &&
        !selectedClasses.includes('Tất cả') &&
        mentionedClasses.some((mc) => !selectedClasses.includes(mc))
      ) {
        const okSwitch = window.confirm(
          `⚠️ Cô vừa nhập tên bài có ghi lớp "${mentionedClasses.join(', ')}", nhưng ở Bước 3 đang chọn lớp "${selectedClasses.join(', ')}".\n\nBấm OK để tự động chuyển sang giao cho lớp "${mentionedClasses.join(', ')}", hoặc Cancel để giữ nguyên lớp "${selectedClasses.join(', ')}".`
        );
        if (okSwitch) {
          selectedClasses = [...mentionedClasses];
          ui.asSelectedClasses = [...mentionedClasses];
        }
      }

      const startDate = $('#asStartDate')?.value || Store.getToday();
      const startTime = $('#asStartTime')?.value || '07:00';
      const deadline = $('#asDeadline').value;
      const deadlineTime = $('#asDeadlineTime')?.value || '23:59';
      if (parseLocalDateTimeMs(deadline, deadlineTime) < parseLocalDateTimeMs(startDate, startTime)) {
        toast('⚠️ Thời gian kết thúc phải sau thời gian bắt đầu mở đề!', 'warn');
        return;
      }

      const kindRadio = document.querySelector('input[name="asKindMode"]:checked');
      const itemCategory = kindRadio && kindRadio.value === 'lesson' ? 'lesson' : 'exam';
      const lessonId = itemCategory === 'lesson' ? ($('#asLessonSelect')?.value || '') : '';
      const grade = $('#asGrade')?.value || '12';

      if (itemCategory === 'lesson') {
        Store.createAssignment({
          title: $('#asTitle').value,
          grade,
          itemCategory: 'lesson',
          lessonId,
          targetClasses: selectedClasses,
          className: selectedClasses.includes('Tất cả') ? 'Tất cả' : selectedClasses.join(', '),
          type: 'ly-thuyet',
          startDate,
          startTime,
          deadline,
          deadlineTime,
          durationMinutes: 0,
          maxAttempts: 0,
          allowRetake: true,
          allowViewScore: true,
          useMatrix: false,
          enableAntiCheat: false,
          antiCheatMaxLock: 0,
          revealAnswers: true,
          note: $('#asNote')?.value || '',
          channels: channels.length ? channels : ['Web']
        });
        $('#asTitle').value = '';
        if ($('#asNote')) $('#asNote').value = '';
        if ($('#asLessonSelect')) $('#asLessonSelect').value = '';
        renderHeader();
        renderTeacher();
        toast(
          `📖 Đã lưu & giao bài học thành công cho ${selectedClasses.includes('Tất cả') ? 'tất cả các lớp' : selectedClasses.join(', ')}!`,
          'success'
        );
        return;
      }

      const p1 = Math.max(0, Number($('#asScoreP1')?.value ?? 4.5));
      const p2 = Math.max(0, Number($('#asScoreP2')?.value ?? 4.0));
      const p3 = Math.max(0, Number($('#asScoreP3')?.value ?? 1.5));
      const scoreSum = Number((p1 + p2 + p3).toFixed(2));
      if (Math.abs(scoreSum - 10) > 0.01) {
        toast(`⚠️ Tổng điểm 3 phần hiện là ${scoreSum.toFixed(2).replace('.', ',')}đ — Cô vui lòng điều chỉnh cho đúng 10,0 điểm!`, 'warn');
        return;
      }

      const gradebookCol = $('#asGradebookCol')?.value || 'tx1';
      const retakeRadio = document.querySelector('input[name="asRetakeMode"]:checked');
      const retakeVal = retakeRadio ? retakeRadio.value : '0';
      const allowRetake = retakeVal !== '0';
      const maxAttempts = retakeVal === '0' ? 1 : retakeVal === '1' ? 2 : retakeVal === '2' ? 3 : 0;
      const viewScoreRadio = document.querySelector('input[name="asViewScoreMode"]:checked');
      const allowViewScore = viewScoreRadio ? viewScoreRadio.value === 'yes' : Boolean($('#asAllowViewScore')?.checked);

      const useMatrix = $('#asUseMatrix') ? Boolean($('#asUseMatrix').checked) : true;
      const mxId = $('#asMatrixSelect')?.value || '__current__';
      const st = Store.getState();
      const chosenMatrix = useMatrix
        ? (mxId !== '__current__'
            ? (st.customMatrices || []).find((m) => m.id === mxId) || bmState.activeMatrix || getDefaultPresetMatrix()
            : bmState.activeMatrix || getDefaultPresetMatrix())
        : null;
      const deliveryMode = ui.asPreviewExam && ui.asPreviewExam._teacherEdited
        ? 'fixed_preview'
        : ($('#asDeliveryMode')?.value || 'per_student');
      const qSource = $('#asQuestionSource')?.value || 'teacher_priority';
      let fixedSnap = null;
      if (useMatrix && deliveryMode === 'fixed_preview') {
        const mxKey = (chosenMatrix && (chosenMatrix.id || chosenMatrix.title)) || '__current__';
        const hist = getMatrixUsedHistory(mxKey);
        fixedSnap =
          ui.asPreviewExam ||
          assembleStrictNoRepeatExamFromMatrix(chosenMatrix, {
            questionSource: qSource,
            title: $('#asTitle').value,
            durationMinutes: Number($('#asDurationMinutes')?.value || 35),
            examIndex: hist.examCount,
            excludeIds: hist.ids,
            excludeStems: hist.stems
          });
        if (!ui.asPreviewExam && fixedSnap) recordMatrixUsedHistory(mxKey, fixedSnap);
      }
      const monitorWeb = Boolean($('#asMonitorWeb')?.checked);
      const monitorApp = Boolean($('#asMonitorApp')?.checked);
      const scanApps = Boolean($('#asScanBackgroundApps')?.checked);
      const scanTabScreen = Boolean($('#asScanTabScreen')?.checked);
      const scanScreenshot = Boolean($('#asScanScreenshot')?.checked);
      const enableAntiCheat = Boolean(monitorWeb || monitorApp || scanApps || scanTabScreen || scanScreenshot);
      const antiCheatMaxLock = enableAntiCheat ? Number($('#asAntiCheatMaxLock')?.value ?? 3) : 0;
      const hideAnswers = Boolean($('#asHideAnswersUntilReveal')?.checked);

      Store.createAssignment({
        title: $('#asTitle').value,
        grade,
        gradebookCol,
        scoreWeights: { p1, p2, p3 },
        allowRetake,
        allowViewScore,
        advancedMonitor: { web: monitorWeb, app: monitorApp, scanApps, scanTabScreen, scanScreenshot },
        targetClasses: selectedClasses,
        className: selectedClasses.includes('Tất cả') ? 'Tất cả' : selectedClasses.join(', '),
        type: useMatrix ? 'de-thi' : ($('#asType')?.value || 'de-thi'),
        startDate,
        startTime,
        deadline,
        deadlineTime,
        durationMinutes: Number($('#asDurationMinutes')?.value || 35),
        maxAttempts,
        passScore: Number($('#asPassScore')?.value ?? 5),
        useMatrix,
        matrixId: chosenMatrix ? chosenMatrix.id : '',
        matrixSnapshot: chosenMatrix,
        questionSource: qSource,
        deliveryMode,
        fixedExamSnapshot: fixedSnap,
        enableAntiCheat,
        antiCheatMaxLock,
        revealAnswers: !hideAnswers,
        note: $('#asNote')?.value || '',
        channels: channels.length ? channels : ['Web']
      });
      $('#asTitle').value = '';
      if ($('#asNote')) $('#asNote').value = '';
      const defRetake = document.querySelector('input[name="asRetakeMode"][value="0"]');
      if (defRetake) defRetake.checked = true;
      const defViewNo = document.querySelector('input[name="asViewScoreMode"][value="no"]');
      if (defViewNo) defViewNo.checked = true;
      ui.asPreviewExam = null;
      $('#asMatrixExamPreview')?.classList.add('hidden');
      renderHeader();
      renderTeacher();
      const gbNames = { tx1: 'TX 1', tx2: 'TX 2', tx3: 'TX 3', tx4: 'TX 4', tx5: 'TX 5', gk: 'GIỮA KÌ', ck: 'CUỐI KÌ' };
      const retakeDesc = retakeVal === '0' ? 'Làm lại: 0 lần' : retakeVal === 'unlimited' ? 'Làm lại: Không giới hạn' : `Làm lại: ${retakeVal} lần`;
      toast(
        `✅ Đã lưu & giao bài thành công cho ${selectedClasses.includes('Tất cả') ? 'tất cả các lớp' : selectedClasses.join(', ')} · ${retakeDesc} · Xem điểm: ${allowViewScore ? 'CÓ' : 'KHÔNG'} · Sổ điểm: ${gbNames[gradebookCol] || 'TX 1'}!`,
        'success'
      );
    });

    $$('#asPassScorePresets [data-pass-preset]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const val = btn.dataset.passPreset;
        if ($('#asPassScore')) $('#asPassScore').value = val;
        $$('#asPassScorePresets [data-pass-preset]').forEach((b) => b.classList.toggle('active', b === btn));
      });
    });

    $('#asListClassFilter')?.addEventListener('change', (e) => {
      ui.asListFilter = e.target.value;
      renderTeacher();
    });

    $('#exportAllAssignmentsExcelBtn')?.addEventListener('click', exportAllAssignmentsExcel);
    $('#exportAllAssignmentsPdfBtn')?.addEventListener('click', openAllAssignmentsPdfReport);
    $('#closePdfReportModal')?.addEventListener('click', () => $('#pdfReportModal')?.classList.add('hidden'));
    $('#pdfReportModal')?.addEventListener('click', (e) => {
      if (e.target.id === 'pdfReportModal') $('#pdfReportModal').classList.add('hidden');
    });
    const loadScriptSequential = (urls, checkFn) =>
      new Promise((resolve, reject) => {
        if (checkFn()) return resolve();
        let idx = 0;
        const tryNext = () => {
          if (idx >= urls.length) return reject(new Error('Không tải được thư viện xuất PDF.'));
          const s = document.createElement('script');
          s.src = urls[idx++];
          s.async = true;
          s.onload = () => (checkFn() ? resolve() : tryNext());
          s.onerror = () => tryNext();
          document.head.appendChild(s);
        };
        tryNext();
      });

    const loadDirectPdfLibs = async () => {
      await loadScriptSequential(
        [
          'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js',
          'https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js'
        ],
        () => typeof window.html2canvas === 'function'
      );
      await loadScriptSequential(
        [
          'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js',
          'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js'
        ],
        () => Boolean(window.jspdf && window.jspdf.jsPDF)
      );
      return { html2canvas: window.html2canvas, jsPDF: window.jspdf.jsPDF };
    };

    const triggerCleanA4Print = () => {
      document.body.classList.add('is-printing-pdf-report');
      let cleaned = false;
      const cleanup = () => {
        if (cleaned) return;
        cleaned = true;
        document.body.classList.remove('is-printing-pdf-report');
      };
      window.addEventListener('afterprint', cleanup, { once: true });
      setTimeout(cleanup, 15000);
      window.print();
    };

    $('#pdfDirectDownloadBtn')?.addEventListener('click', async () => {
      const sheet = $('#pdfReportSheet');
      const btn = $('#pdfDirectDownloadBtn');
      if (!sheet || !sheet.innerHTML.trim()) return toast('Chưa có nội dung báo cáo để tải PDF.', 'warn');
      const oldTxt = btn ? btn.textContent : '';
      if (btn) {
        btn.disabled = true;
        btn.textContent = '⏳ Đang tạo file .PDF...';
      }
      let stageHost = null;
      try {
        const { html2canvas, jsPDF } = await loadDirectPdfLibs();
        const headingEl = sheet.querySelector('h2, h3');
        const rawTitle = headingEl ? headingEl.textContent.trim() : 'So_Diem_DiaLi';
        const slug = stripAccents(rawTitle).replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 48) || 'So_Diem_DiaLi';
        const fileName = `${slug}_${Store.getToday()}.pdf`;

        // Tạo vùng dựng trang độc lập ở đúng tọa độ (0,0) phía sau modal -> tuyệt đối KHÔNG lệch đầu trang, KHÔNG cắt ngang dòng, căn đầy khổ A4 dọc chuẩn in ấn!
        const rootOfficial = sheet.querySelector('.gb-pdf-official');
        const examPdfDoc = sheet.querySelector('.geo-exam-pdf-doc');
        const mainTable = sheet.querySelector('table');

        // Chuẩn lề in ấn A4 dọc cho Đề kiểm tra: Trái 20mm (đóng ghim), Phải 15mm, Trên 15mm, Dưới 15mm -> vùng in 175 × 267mm
        const marginLeft = examPdfDoc ? 20 : 10;
        const marginRight = examPdfDoc ? 15 : 10;
        const marginTop = examPdfDoc ? 15 : 9;
        const maxW = 210 - marginLeft - marginRight;
        const maxH = examPdfDoc ? 267 : 276;
        const PAGE_W = examPdfDoc ? 700 : 760;
        const MAX_PAGE_PX = Math.floor((PAGE_W * maxH) / maxW) - 10;

        stageHost = document.createElement('div');
        stageHost.style.cssText = `position:fixed;top:0;left:0;width:${PAGE_W}px;background:#ffffff;z-index:-1;pointer-events:none;opacity:1;overflow:visible;`;
        document.body.appendChild(stageHost);

        const waitPaint = () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));

        const pagesHtml = [];
        const pageIsAnswerKey = [];

        if (examPdfDoc) {
          // Đảm bảo mọi biểu đồ/hình ảnh trong Đề kiểm tra PDF đều là đen trắng + kí hiệu chuẩn in ấn
          await convertExamPdfChartsToBw(examPdfDoc);

          // Tự động gói gọn đề thi trong tối đa 4 trang A4 (cỡ chữ 12pt), ĐÁP ÁN luôn nằm riêng ở trang thứ 5 (hoặc trang riêng cuối)!
          const MAX_EXAM_PAGES = 4;
          const packExamPagesWithClass = async (extraCls = '') => {
            stageHost.innerHTML = `<div class="pdf-a4-sheet geo-exam-pdf-doc ${extraCls}" style="width:${PAGE_W}px;padding:2px 2px;box-shadow:none;background:#ffffff;">${examPdfDoc.innerHTML}</div>`;
            await waitPaint();
            const mBlocks = Array.from(stageHost.firstElementChild.querySelectorAll(':scope > .geo-exam-pdf-block'));
            const blockData = mBlocks.map((el) => ({
              html: el.outerHTML,
              h: Math.ceil(el.getBoundingClientRect().height) + 4,
              isPartHead: Boolean(el.querySelector('.geo-exam-pdf-part-title')),
              isEndMarker: el.classList.contains('geo-exam-pdf-end'),
              forceNewPage: el.dataset.forceNewPage === '1'
            }));
            const pHtml = [];
            const pAns = [];
            let curHtml = [];
            let usedH = 8;
            let curIsAns = false;
            blockData.forEach((b, idx) => {
              if (b.forceNewPage && curHtml.length > 0) {
                pHtml.push(`<div class="pdf-a4-sheet geo-exam-pdf-doc ${extraCls}" style="width:${PAGE_W}px;padding:2px 2px;box-shadow:none;background:#ffffff;">${curHtml.join('')}</div>`);
                pAns.push(curIsAns);
                curHtml = [];
                usedH = 8;
                curIsAns = true;
              }
              const nextH = b.isPartHead && idx + 1 < blockData.length && !blockData[idx + 1].forceNewPage ? blockData[idx + 1].h : 0;
              const limitPx = b.isEndMarker ? MAX_PAGE_PX + 42 : MAX_PAGE_PX;
              if (!b.forceNewPage && curHtml.length > 0 && usedH + b.h + nextH > limitPx) {
                pHtml.push(`<div class="pdf-a4-sheet geo-exam-pdf-doc ${extraCls}" style="width:${PAGE_W}px;padding:2px 2px;box-shadow:none;background:#ffffff;">${curHtml.join('')}</div>`);
                pAns.push(curIsAns);
                curHtml = [];
                usedH = 8;
              }
              curHtml.push(
                b.forceNewPage
                  ? b.html.replace('class="geo-exam-pdf-block geo-exam-pdf-answer-key"', 'class="geo-exam-pdf-block geo-exam-pdf-answer-key" style="margin-top:0;padding-top:0;border-top:none;"')
                  : b.html
              );
              usedH += b.h;
            });
            if (curHtml.length) {
              const ansExtraStyle = curIsAns ? 'border-top:none;margin-top:0;padding-top:0;' : '';
              pHtml.push(`<div class="pdf-a4-sheet geo-exam-pdf-doc ${extraCls}" style="width:${PAGE_W}px;padding:2px 2px;box-shadow:none;background:#ffffff;${ansExtraStyle}">${curHtml.join('')}</div>`);
              pAns.push(curIsAns);
            }
            const examOnlyCount = pAns.filter((x) => !x).length;
            return { pHtml, pAns, examOnlyCount, blockData };
          };

          const densitySteps = ['', 'is-fit-tight', 'is-fit-ultra'];
          let bestPack = null;
          for (let sIdx = 0; sIdx < densitySteps.length; sIdx++) {
            const packed = await packExamPagesWithClass(densitySteps[sIdx]);
            bestPack = packed;
            if (packed.examOnlyCount <= MAX_EXAM_PAGES) break;
          }

          // Nếu đề quá dài vẫn vượt 4 trang đề -> tự phân bổ đều vào đúng 4 trang đề + Trang 5 Đáp án!
          if (bestPack && bestPack.examOnlyCount > MAX_EXAM_PAGES) {
            const examBlocks = bestPack.blockData.filter((b) => !b.forceNewPage);
            const ansBlocks = bestPack.blockData.filter((b) => b.forceNewPage);
            const totalExamH = examBlocks.reduce((s, b) => s + b.h, 0);
            const targetPerPage = Math.ceil(totalExamH / MAX_EXAM_PAGES);
            const forcedHtml = [];
            const forcedAns = [];
            let cur = [];
            let accH = 0;
            examBlocks.forEach((b) => {
              const pagesLeft = MAX_EXAM_PAGES - forcedHtml.length;
              if (pagesLeft > 1 && cur.length > 0 && accH + b.h > targetPerPage && !b.isEndMarker) {
                forcedHtml.push(`<div class="pdf-a4-sheet geo-exam-pdf-doc is-fit-ultra" style="width:${PAGE_W}px;padding:2px 2px;box-shadow:none;background:#ffffff;">${cur.join('')}</div>`);
                forcedAns.push(false);
                cur = [];
                accH = 0;
              }
              cur.push(b.html);
              accH += b.h;
            });
            if (cur.length) {
              forcedHtml.push(`<div class="pdf-a4-sheet geo-exam-pdf-doc is-fit-ultra" style="width:${PAGE_W}px;padding:2px 2px;box-shadow:none;background:#ffffff;">${cur.join('')}</div>`);
              forcedAns.push(false);
            }
            if (ansBlocks.length) {
              const ansJoined = ansBlocks
                .map((b) => b.html.replace('class="geo-exam-pdf-block geo-exam-pdf-answer-key"', 'class="geo-exam-pdf-block geo-exam-pdf-answer-key" style="margin-top:0;padding-top:0;border-top:none;"'))
                .join('');
              forcedHtml.push(`<div class="pdf-a4-sheet geo-exam-pdf-doc is-fit-ultra" style="width:${PAGE_W}px;padding:2px 2px;box-shadow:none;background:#ffffff;">${ansJoined}</div>`);
              forcedAns.push(true);
            }
            pagesHtml.push(...forcedHtml);
            pageIsAnswerKey.push(...forcedAns);
          } else if (bestPack) {
            pagesHtml.push(...bestPack.pHtml);
            pageIsAnswerKey.push(...bestPack.pAns);
          }
        } else if (rootOfficial && mainTable) {
          // Đo chiều cao thực tế từng thành phần (tiêu đề, KPI, thead, từng dòng HS, khung chữ ký) để lấp đầy sát lề dưới A4
          stageHost.innerHTML = `<div class="gb-pdf-official" style="width:${PAGE_W}px;padding:4px;background:#ffffff;">${rootOfficial.innerHTML}</div>`;
          await waitPaint();
          const mRoot = stageHost.firstElementChild;
          const mTable = mRoot.querySelector('table');
          const mThead = mTable ? mTable.querySelector('thead') : null;
          const mRows = mTable ? Array.from(mTable.querySelectorAll('tbody tr')) : [];
          const mRootRect = mRoot.getBoundingClientRect();
          const mTblRect = mTable ? mTable.getBoundingClientRect() : mRootRect;
          const topH = Math.max(0, Math.ceil(mTblRect.top - mRootRect.top));
          const theadH = mThead ? Math.ceil(mThead.getBoundingClientRect().height) : 0;
          const rowHeights = mRows.map((tr) => Math.max(20, Math.ceil(tr.getBoundingClientRect().height)));
          const mSignEl = mRoot.querySelector('.gb-pdf-sign-grid');
          const signH = mSignEl ? Math.max(120, Math.ceil(mRootRect.bottom - mTblRect.bottom)) : 0;

          const titleEl = rootOfficial.querySelector('.gb-pdf-title-block');
          const kpiEl = rootOfficial.querySelector('.gb-pdf-kpi-strip');
          const signEl = rootOfficial.querySelector('.gb-pdf-sign-grid');
          const theadHtml = mainTable.querySelector('thead') ? mainTable.querySelector('thead').outerHTML : '';
          const bodyRows = Array.from(mainTable.querySelectorAll('tbody tr')).map((tr) => tr.outerHTML);
          const tableClass = mainTable.className || 'gb-pdf-table';

          const padV = 10;
          const chunks = [];
          const chunkUsedH = [];
          if (!bodyRows.length) {
            chunks.push([]);
            chunkUsedH.push(padV + topH + theadH);
          } else {
            let cur = [];
            let usedH = padV + topH + theadH;
            for (let k = 0; k < bodyRows.length; k++) {
              const rh = rowHeights[k] || 25;
              if (cur.length > 0 && usedH + rh > MAX_PAGE_PX) {
                chunks.push(cur);
                chunkUsedH.push(usedH);
                cur = [];
                usedH = padV + theadH;
              }
              cur.push(bodyRows[k]);
              usedH += rh;
            }
            if (cur.length) {
              chunks.push(cur);
              chunkUsedH.push(usedH);
            }
          }

          // Kiểm tra khung chữ ký ở trang cuối: nếu trang cuối vừa khít dòng HS mà không đủ chỗ cho chữ ký thì tách 3 dòng cuối sang cùng khung chữ ký (tránh trang chữ ký trơ trọi)
          let signNeedsOwnPage = false;
          if (signEl && chunks.length > 0) {
            const lastIdx = chunks.length - 1;
            if (chunkUsedH[lastIdx] + signH > MAX_PAGE_PX) {
              if (chunks[lastIdx].length >= 6) {
                const moved = chunks[lastIdx].splice(-3);
                chunks.push(moved);
                chunkUsedH.push(padV + theadH + moved.length * 25);
              } else {
                signNeedsOwnPage = true;
              }
            }
          }

          chunks.forEach((rowsChunk, pIdx) => {
            const isFirst = pIdx === 0;
            const isLast = pIdx === chunks.length - 1;
            const topPart = isFirst ? `${titleEl ? titleEl.outerHTML : ''}${kpiEl ? kpiEl.outerHTML : ''}` : '';
            const tablePart = `<table class="${esc(tableClass)}">${theadHtml}<tbody>${rowsChunk.join('')}</tbody></table>`;
            const bottomPart = isLast && signEl && !signNeedsOwnPage ? signEl.outerHTML : '';
            pagesHtml.push(`<div class="gb-pdf-official" style="width:${PAGE_W}px;padding:4px;background:#ffffff;">${topPart}${tablePart}${bottomPart}</div>`);
            if (isLast && signNeedsOwnPage && signEl) {
              pagesHtml.push(`<div class="gb-pdf-official" style="width:${PAGE_W}px;padding:12px 4px;background:#ffffff;">${signEl.outerHTML}</div>`);
            }
          });
        } else if (mainTable) {
          // Báo cáo PDF khác có bảng dài (VD: Báo cáo đề thi, Giám sát) -> đo chiều cao thực tế từng dòng để lấp đầy A4
          stageHost.innerHTML = `<div class="pdf-a4-sheet" style="width:${PAGE_W}px;padding:6px;box-shadow:none;background:#ffffff;">${sheet.innerHTML}</div>`;
          await waitPaint();
          const mRoot = stageHost.firstElementChild;
          const mTable = mRoot.querySelector('table');
          const mThead = mTable ? mTable.querySelector('thead') : null;
          const mRows = mTable ? Array.from(mTable.querySelectorAll('tbody tr')) : [];
          const mRootRect = mRoot.getBoundingClientRect();
          const mTblRect = mTable ? mTable.getBoundingClientRect() : mRootRect;
          const topH = Math.max(0, Math.ceil(mTblRect.top - mRootRect.top));
          const theadH = mThead ? Math.ceil(mThead.getBoundingClientRect().height) : 0;
          const rowHeights = mRows.map((tr) => Math.max(20, Math.ceil(tr.getBoundingClientRect().height)));

          const cloneWrap = sheet.cloneNode(true);
          const tblClone = cloneWrap.querySelector('table');
          const theadHtml = tblClone && tblClone.querySelector('thead') ? tblClone.querySelector('thead').outerHTML : '';
          const bodyRows = tblClone ? Array.from(tblClone.querySelectorAll('tbody tr')).map((tr) => tr.outerHTML) : [];
          const tblCls = tblClone ? tblClone.className : '';
          const beforeNodes = [];
          const afterNodes = [];
          let seenTbl = false;
          Array.from(cloneWrap.children).forEach((ch) => {
            if (ch === tblClone || ch.contains(tblClone)) {
              seenTbl = true;
            } else if (!seenTbl) {
              beforeNodes.push(ch.outerHTML);
            } else {
              afterNodes.push(ch.outerHTML);
            }
          });
          const chunks = [];
          if (!bodyRows.length) {
            chunks.push([]);
          } else {
            let cur = [];
            let usedH = 14 + topH + theadH;
            for (let k = 0; k < bodyRows.length; k++) {
              const rh = rowHeights[k] || 26;
              if (cur.length > 0 && usedH + rh > MAX_PAGE_PX) {
                chunks.push(cur);
                cur = [];
                usedH = 14 + theadH;
              }
              cur.push(bodyRows[k]);
              usedH += rh;
            }
            if (cur.length) chunks.push(cur);
          }
          chunks.forEach((rowsChunk, pIdx) => {
            const isFirst = pIdx === 0;
            const isLast = pIdx === chunks.length - 1;
            pagesHtml.push(
              `<div class="pdf-a4-sheet" style="width:${PAGE_W}px;padding:6px;box-shadow:none;background:#ffffff;">` +
                `${isFirst ? beforeNodes.join('') : ''}` +
                `<table class="${esc(tblCls)}">${theadHtml}<tbody>${rowsChunk.join('')}</tbody></table>` +
                `${isLast ? afterNodes.join('') : ''}` +
              `</div>`
            );
          });
        } else {
          pagesHtml.push(`<div class="pdf-a4-sheet" style="width:${PAGE_W}px;padding:6px;box-shadow:none;background:#ffffff;">${sheet.innerHTML}</div>`);
        }

        const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });

        for (let i = 0; i < pagesHtml.length; i++) {
          stageHost.innerHTML = pagesHtml[i];
          const pageEl = stageHost.firstElementChild;
          await waitPaint();
          const captureH = Math.ceil(pageEl.scrollHeight || pageEl.getBoundingClientRect().height || 400);
          const canvas = await html2canvas(pageEl, {
            scale: 2,
            useCORS: true,
            backgroundColor: '#ffffff',
            logging: false,
            scrollX: 0,
            scrollY: 0,
            x: 0,
            y: 0,
            width: PAGE_W,
            height: captureH,
            windowWidth: PAGE_W + 40,
            windowHeight: Math.max(1200, captureH + 60)
          });
          if (i > 0) pdf.addPage();
          let imgW = maxW;
          let imgH = (canvas.height * imgW) / canvas.width;
          if (imgH > maxH) {
            const ratio = maxH / imgH;
            imgW = imgW * ratio;
            imgH = maxH;
          }
          const offsetX = marginLeft + (maxW - imgW) / 2;
          pdf.addImage(canvas.toDataURL('image/png'), 'PNG', offsetX, marginTop, imgW, imgH, undefined, 'FAST');
          if (pagesHtml.length > 1) {
            pdf.setFontSize(9);
            pdf.setTextColor(70, 70, 70);
            if (examPdfDoc) {
              const examPageTotal = pageIsAnswerKey.filter((x) => !x).length || pagesHtml.length;
              if (!pageIsAnswerKey[i]) {
                pdf.text(`Trang ${i + 1} / ${examPageTotal}`, 210 - marginRight, 289, { align: 'right' });
              }
            } else {
              pdf.text(`Trang ${i + 1} / ${pagesHtml.length}`, 200, 291, { align: 'right' });
            }
          }
        }

        pdf.save(fileName);
        toast(
          examPdfDoc
            ? `📥 Đã tải Đề thi PDF chuẩn A4 (${pagesHtml.length} trang, sẵn sàng in giấy): ${fileName}`
            : `📥 Đã tải file PDF chuẩn A4 (${pagesHtml.length} trang, đủ 100% học sinh & chữ ký): ${fileName}`,
          'success'
        );
      } catch (err) {
        toast('⚠️ Không tải được tự động, đang mở hộp thoại In / Lưu thành PDF của trình duyệt...', 'warn');
        triggerCleanA4Print();
      } finally {
        if (stageHost && stageHost.parentNode) stageHost.parentNode.removeChild(stageHost);
        if (btn) {
          btn.disabled = false;
          btn.textContent = oldTxt || '📥 Tải file .PDF về máy';
        }
      }
    });

    $('#pdfPrintSaveBtn')?.addEventListener('click', triggerCleanA4Print);

    $('#sendAllRemindersBtn').addEventListener('click', () => {
      const missing = getMissingRows();
      if (!missing.length) return toast('Không có học sinh nào chưa làm bài.');
      const st = Store.getState();
      st.customNotifications.unshift({
        id: 'n-' + Date.now(),
        title: `Cô Trâm đã gửi nhắc nhở (${missing.length} lượt chưa hoàn thành)`,
        meta: 'Đã đồng bộ Thông báo Web & danh sách nhắc Zalo OA / Email',
        level: 'urgent'
      });
      st.notificationsRead = false;
      Store.save();
      renderNotifications();
      toast(`🔔 Đã gửi nhắc nhở tới ${missing.length} lượt chưa làm!`, 'success');
    });

    $('#exportExcelBtn').addEventListener('click', exportFullReportExcel);
    $('#reportExportFullExcel').addEventListener('click', exportFullReportExcel);
    $('#exportMissingExcelBtn').addEventListener('click', exportMissingExcel);
    $('#exportViolationsExcelBtn')?.addEventListener('click', exportViolationsExcel);

    // Bộ lọc & Xuất Excel Báo cáo chi tiết từng lớp (Lý thuyết · Điểm danh · Kiểm tra)
    $('#reportClassSelect')?.addEventListener('change', (e) => {
      ui.reportClass = e.target.value;
      renderTeacherClassReports(Store.getUniqueClasses());
    });
    $('#reportStudentSearch')?.addEventListener('input', (e) => {
      ui.reportSearch = e.target.value;
      renderTeacherClassReports(Store.getUniqueClasses());
    });
    $$('#reportTypeTabs .report-type-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.reportType = btn.dataset.rtype;
        renderTeacherClassReports(Store.getUniqueClasses());
      });
    });
    $('#exportClassTheoryExcelBtn')?.addEventListener('click', exportClassTheoryExcel);
    $('#exportClassAttendExcelBtn')?.addEventListener('click', exportClassAttendanceExcel);
    $('#exportClassExamExcelBtn')?.addEventListener('click', exportClassExamsExcel);
    $('#exportClassCombinedExcelBtn')?.addEventListener('click', exportClassCombinedExcel);

    // Giám sát chống gian lận đa hệ điều hành (Windows · macOS · Android · iOS)
    document.addEventListener('visibilitychange', () => {
      const mFlags = getActiveMonitorFlags();
      if (document.hidden && isExamMonitoringActive() && mFlags.scanTabScreen !== false) {
        triggerExamViolation('Chuyển tab trình duyệt, tắt màn hình hoặc mở ứng dụng khác (AI / Zalo / Facebook / TikTok)', 'tab_switch');
      } else if (!document.hidden && isExamMonitoringActive()) {
        ui.examLastTickMs = Date.now();
        syncLiveExamSession({ leftTabSince: null, fullscreenActive: isFullscreenActive() });
      } else if (!document.hidden && Store.getState().role !== 'teacher') {
        // Khi HS mở lại Zalo/Safari -> tự động đồng bộ bài giao & danh sách đề mới nhất từ GV
        Store.pullCloudSchoolData(true).then((cr) => {
          if (cr && cr.synced) {
            const delSet = new Set(Store.getState().deletedExamIds || []);
            if (ui.activeCustomExam && delSet.has(ui.activeCustomExam.id)) {
              ui.activeCustomExam = null;
              ui.mcqList = [];
            }
            if (ui.isFullMock && !ui.activeCustomExam && delSet.has('__builtin_mock__')) {
              ui.isFullMock = false;
              ui.mcqList = [];
            }
            renderHeader();
            renderCurrentView();
          }
        });
      }
    });

    window.addEventListener('pagehide', () => {
      const mFlags = getActiveMonitorFlags();
      if (isExamMonitoringActive() && (mFlags.scanApps !== false || mFlags.scanTabScreen !== false)) {
        triggerExamViolation('Tắt màn hình / rời trình duyệt sang ứng dụng chạy nền (AI, Zalo, Facebook, TikTok...)', 'app_background');
      }
    });

    let lastMobileBlurTs = 0;
    window.addEventListener('blur', () => {
      const mFlags = getActiveMonitorFlags();
      if (!isExamMonitoringActive()) return;
      if (isMobileDevice()) lastMobileBlurTs = Date.now();
      if (mFlags.scanApps !== false) {
        triggerExamViolation('Mở ứng dụng chạy nền / AI / Zalo / Facebook / TikTok hoặc cửa sổ nổi ngoài màn hình thi', 'app_background');
      } else if (isMobileDevice() && mFlags.scanScreenshot !== false) {
        // Nếu GV chỉ bật Quét chụp màn hình -> đợi kiểm tra nhịp chớp focus < 950ms
      }
    });

    window.addEventListener('focus', () => {
      const mFlags = getActiveMonitorFlags();
      if (isExamMonitoringActive()) {
        if (isMobileDevice() && mFlags.scanScreenshot !== false && lastMobileBlurTs > 0) {
          const dt = Date.now() - lastMobileBlurTs;
          lastMobileBlurTs = 0;
          if (dt > 30 && dt < 950 && !document.hidden) {
            triggerExamViolation('📸 Phát hiện nghi vấn Chụp màn hình / Quay màn hình trên điện thoại khi đang thi', 'screenshot');
          }
        }
        ui.examLastTickMs = Date.now();
        syncLiveExamSession({ leftTabSince: null, fullscreenActive: isFullscreenActive() });
      }
    });

    const onFullscreenChange = () => {
      if (!isExamMonitoringActive()) return;
      const inFs = isFullscreenActive();
      syncLiveExamSession({ fullscreenActive: inFs });
      if (!inFs) {
        triggerExamViolation('Thoát chế độ Toàn màn hình khi đang làm bài thi', 'fullscreen_exit');
        if (!ui.mcqSubmitted) {
          showExamLockShield(
            'ĐÃ TẠM KHÓA ĐỀ THI — EM VỪA THOÁT TOÀN MÀN HÌNH!',
            'Để đảm bảo công bằng, toàn bộ đề thi đã bị che lại. Bấm nút bên dưới để quay lại chế độ Toàn màn hình và tiếp tục làm bài.'
          );
        }
      } else {
        hideExamLockShield();
      }
    };
    document.addEventListener('fullscreenchange', onFullscreenChange);
    document.addEventListener('webkitfullscreenchange', onFullscreenChange);

    // Quét chia đôi màn hình (Split-Screen / Slide Over / Pop-up View — tránh báo nhầm khi mở bàn phím ảo điện thoại)
    let splitResizeTimer = null;
    window.addEventListener('resize', () => {
      if (!isExamMonitoringActive()) return;
      clearTimeout(splitResizeTimer);
      splitResizeTimer = setTimeout(() => {
        if (!isExamMonitoringActive()) return;
        const activeTag = document.activeElement ? document.activeElement.tagName : '';
        if (isMobileDevice() && (activeTag === 'INPUT' || activeTag === 'TEXTAREA')) return;
        const baseW = ui.examBaseWidth || window.innerWidth;
        const curW = window.innerWidth;
        const widthDropRatio = baseW > 0 ? (baseW - curW) / baseW : 0;
        const screenRatio = window.screen && window.screen.availWidth ? curW / window.screen.availWidth : 1;
        if (widthDropRatio > 0.18 || (curW > 0 && screenRatio < 0.72 && !isFullscreenActive())) {
          triggerExamViolation('Phát hiện chia đôi màn hình (Split-Screen) hoặc thu nhỏ cửa sổ mở ứng dụng bên cạnh', 'split_screen');
          if (!ui.mcqSubmitted) {
            showExamLockShield(
              'PHÁT HIỆN CHIA ĐÔI MÀN HÌNH / CỬA SỔ NỔI!',
              'Vui lòng đóng ứng dụng chia màn hình và phóng to toàn màn hình trở lại để tiếp tục làm bài thi.'
            );
          }
        }
      }, 350);
    });

    // Chặn chuột phải, Copy/Cut/Paste, DevTools & phím tắt chụp màn hình / mở tab mới khi đang thi
    document.addEventListener('contextmenu', (e) => {
      if (isExamMonitoringActive()) {
        e.preventDefault();
        toast('🚫 Chuột phải bị khóa trong khi làm bài thi!', 'warn');
      }
    });
    ['copy', 'cut', 'paste'].forEach((evName) => {
      document.addEventListener(evName, (e) => {
        if (!isExamMonitoringActive()) return;
        // Cho phép nhập liệu bình thường nhưng chặn copy/paste đề thi
        e.preventDefault();
        triggerExamViolation(`Cố tình thao tác ${evName.toUpperCase()} nội dung trong giờ thi`, 'copy_shortcut');
      });
    });
    document.addEventListener('keydown', (e) => {
      if (!isExamMonitoringActive()) return;
      const mFlags = getActiveMonitorFlags();
      const key = String(e.key || '').toLowerCase();
      const mod = e.ctrlKey || e.metaKey;
      const blockedModKeys = ['c', 'v', 'x', 'a', 'p', 's', 'u', 'f', 't', 'n', 'w'];
      // 1. Quét Chụp màn hình / Quay màn hình đa nền tảng (PrintScreen, Win+Shift+S, Cmd+Shift+3/4/5, Ctrl+Shift+S, Win+G)
      const isScreenshotKey =
        key === 'printscreen' ||
        e.code === 'PrintScreen' ||
        (e.metaKey && e.shiftKey && ['s', '3', '4', '5'].includes(key)) ||
        (e.ctrlKey && e.shiftKey && key === 's') ||
        (e.metaKey && key === 'g');
      if (isScreenshotKey && mFlags.scanScreenshot !== false) {
        e.preventDefault();
        try {
          if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText('');
        } catch (_) {}
        triggerExamViolation(`📸 Phát hiện thao tác Chụp màn hình / Quay màn hình (${e.key || 'PrintScreen'}) trong giờ thi`, 'screenshot');
        return;
      }
      const isDevTools =
        key === 'f12' ||
        (mod && e.shiftKey && ['i', 'j', 'c', 'k'].includes(key));
      if (isDevTools) {
        e.preventDefault();
        triggerExamViolation('Bấm phím tắt mở Công cụ nhà phát triển (F12 / DevTools)', 'devtools');
        return;
      }
      if (mod && blockedModKeys.includes(key)) {
        e.preventDefault();
        triggerExamViolation(`Bấm phím tắt bị cấm (${e.metaKey ? 'Cmd' : 'Ctrl'}+${key.toUpperCase()}) trong giờ thi`, 'copy_shortcut');
      }
    });
    document.addEventListener('keyup', (e) => {
      if (!isExamMonitoringActive()) return;
      const mFlags = getActiveMonitorFlags();
      if ((e.key === 'PrintScreen' || e.code === 'PrintScreen') && mFlags.scanScreenshot !== false) {
        try {
          if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText('');
        } catch (_) {}
        triggerExamViolation('📸 Phát hiện nhấn phím Chụp màn hình (PrintScreen) khi đang thi', 'screenshot');
      }
    });

    window.addEventListener('beforeunload', (e) => {
      if (isExamMonitoringActive()) {
        e.preventDefault();
        e.returnValue = 'Em đang trong giờ thi giám sát! Thoát trang sẽ bị ghi nhận vi phạm.';
        return e.returnValue;
      }
    });

    $('#closeViolationModalBtn')?.addEventListener('click', () => {
      $('#violationAlertModal')?.classList.add('hidden');
      if (isExamMonitoringActive() && !ui.mcqSubmitted) {
        enterExamFullscreen();
        hideExamLockShield();
      }
    });

    $('#resumeFullscreenExamBtn')?.addEventListener('click', () => {
      enterExamFullscreen();
      hideExamLockShield();
      ui.examBaseWidth = window.innerWidth;
      ui.examBaseHeight = window.innerHeight;
      if (isExamMonitoringActive()) {
        syncLiveExamSession({ leftTabSince: null, fullscreenActive: true });
      }
    });

    // Bộ lọc, chính sách & nút tiện ích của Bảng Vi phạm thi & Bảng Theo dõi giám sát
    $('#openLiveMonitorHeaderBtn')?.addEventListener('click', openLiveMonitorModal);
    $('#openLiveMonitorTabBtn')?.addEventListener('click', openLiveMonitorModal);
    $('#openLiveMonitorFromVioBtn')?.addEventListener('click', openLiveMonitorModal);
    $('#openLiveMonitorQuickBtn')?.addEventListener('click', () => {
      $('#accountPanel')?.classList.add('hidden');
      openLiveMonitorModal();
    });
    $('#closeLiveMonitorBtn')?.addEventListener('click', closeLiveMonitorModal);
    $('#lmCloudConfigBtn')?.addEventListener('click', () => {
      const drawer = $('#lmCloudDrawer');
      if (drawer && !drawer.classList.contains('hidden')) drawer.classList.add('hidden');
      else openLmCloudDrawer();
    });
    $('#closeLmCloudDrawerBtn')?.addEventListener('click', () => $('#lmCloudDrawer')?.classList.add('hidden'));
    $('#asSyncCloudSubsBtn')?.addEventListener('click', () => syncCloudSubmissionsToTeacher(true, true));
    $('#gbSyncCloudSubsBtn')?.addEventListener('click', () => syncCloudSubmissionsToTeacher(true, true));
    $('#lmRunDiagBtn')?.addEventListener('click', async () => {
      const stEl = $('#lmCloudTestStatus');
      if (stEl) {
        stEl.style.color = '#0f766e';
        stEl.textContent = '⏳ Đang kiểm tra kết nối máy chủ Giám sát...';
      }
      const lines = [];
      if (window.GeoLiveCloud && window.GeoLiveCloud.isConfigured()) {
        const cfg = window.GeoLiveCloud.getConfig();
        const r = await window.GeoLiveCloud.testConnection(cfg.url, cfg.key);
        lines.push(r.ok ? '✅ Supabase Cloud: KẾT NỐI TỐT (bền vững 100% cho 100–500 HS)' : '❌ Supabase Cloud: ' + r.message);
      }
      try {
        if (window.GeoLiveCloud && window.GeoLiveCloud.probeVercelApi) {
          await window.GeoLiveCloud.probeVercelApi(true);
        }
        const apiOrigin =
          window.GeoLiveCloud && window.GeoLiveCloud.getApiOrigin ? window.GeoLiveCloud.getApiOrigin() : '';
        const resp = await fetch(`${apiOrigin}/api/live-monitor?diag=1`, { cache: 'no-store' });
        if (resp.ok) {
          const d = await resp.json();
          if (d.backend === 'redis') {
            lines.push(`✅ Vercel Upstash Redis (${apiOrigin || 'same-origin'}): HOẠT ĐỘNG BỀN VỮNG (hiện có ${d.count || 0} phiên).`);
          } else if (d.backend === 'supabase') {
            lines.push(`✅ Vercel Supabase Env (${apiOrigin || 'same-origin'}): HOẠT ĐỘNG BỀN VỮNG (hiện có ${d.count || 0} phiên).`);
          } else {
            const fbNote = d.fallbackReason ? ` [Lỗi DB cũ: ${d.fallbackReason}]` : '';
            lines.push(
              d.hasRedisTcpOnly
                ? `⚠️ Vercel đang có REDIS_URL (TCP) nhưng chưa có Upstash REST.${fbNote} Hãy dán Supabase Free ở trên để lưu vĩnh viễn!`
                : `⚠️ Cloud (${apiOrigin || 'same-origin'}) đang chạy BỘ NHỚ TẠM (memory, ${d.count || 0} phiên).${fbNote} Hãy nối Supabase Cloud Free hoặc sửa Upstash Redis để lưu vĩnh viễn 100%!`
            );
          }
        } else {
          lines.push('ℹ️ Không tìm thấy /api/live-monitor (cần đẩy thư mục api/ lên Vercel hoặc dán Supabase Cloud Free ở trên).');
        }
      } catch (_) {
        lines.push('ℹ️ Không gọi được /api/live-monitor (kiểm tra mạng hoặc dán Supabase Cloud Free ở trên).');
      }
      if (stEl) {
        const ok = lines.some((l) => l.startsWith('✅'));
        stEl.style.color = ok ? '#047857' : '#b45309';
        stEl.innerHTML = lines.map((l) => esc(l)).join('<br/>');
      }
    });

    $('#lmCopySqlBtn')?.addEventListener('click', async () => {
      if (!window.GeoLiveCloud) return;
      const sql = window.GeoLiveCloud.getQuickSetupSql();
      try {
        await navigator.clipboard.writeText(sql);
        if ($('#lmSqlCopiedHint')) $('#lmSqlCopiedHint').textContent = '✅ Đã copy SQL! Hãy dán vào Supabase SQL Editor và bấm Run.';
        toast('📋 Đã copy đoạn lệnh SQL tạo bảng giám sát trực tiếp!', 'success');
      } catch (_) {
        toast('Đã chuẩn bị lệnh SQL trong file supabase/migrations/005_live_monitor_cloud.sql', 'info');
      }
    });
    $('#lmSaveCloudBtn')?.addEventListener('click', async () => {
      if (!window.GeoLiveCloud) return;
      const u = ($('#lmCloudUrlInput')?.value || '').trim();
      const k = ($('#lmCloudKeyInput')?.value || '').trim();
      const stEl = $('#lmCloudTestStatus');
      if (stEl) stEl.textContent = '⏳ Đang kiểm tra kết nối tới Supabase...';
      const res = await window.GeoLiveCloud.testConnection(u, k);
      if (stEl) {
        stEl.style.color = res.ok ? '#047857' : '#dc2626';
        stEl.textContent = res.message;
      }
      if (res.ok) {
        window.GeoLiveCloud.saveConfig(u, k);
        await Store.pushCloudSchoolData();
        await window.GeoLiveCloud.fetchAllSessions(true);
        toast('✅ Đã kết nối Cloud & tự động đẩy toàn bộ bài giao, đề thi lên máy chủ! Cô hãy bấm "Xuất school-data.json" 1 lần tải lên GitHub để điện thoại học sinh tự nhận kết nối.', 'success');
        renderLiveMonitorBoard();
      } else {
        toast(res.message, 'warn');
      }
    });
    $('#lmClearCloudBtn')?.addEventListener('click', () => {
      if (!window.GeoLiveCloud) return;
      window.GeoLiveCloud.clearConfig();
      if ($('#lmCloudUrlInput')) $('#lmCloudUrlInput').value = '';
      if ($('#lmCloudKeyInput')) $('#lmCloudKeyInput').value = '';
      if ($('#lmCloudTestStatus')) $('#lmCloudTestStatus').textContent = 'Đã ngắt kết nối Cloud.';
      toast('Đã chuyển về chế độ Cục bộ (Offline).');
      renderLiveMonitorBoard();
    });
    $('#lmExportSyncFromCloudBtn')?.addEventListener('click', () => {
      $('#publishWebDataBtn')?.click();
    });
    $('#lmOpenViolationsBtn')?.addEventListener('click', () => {
      closeLiveMonitorModal();
      ui.teacherSub = 'violations';
      navigate('giao-vien');
    });
    $('#vioClassFilter')?.addEventListener('change', (e) => {
      ui.vioClassFilter = e.target.value;
      renderTeacher();
    });
    $('#vioStatusFilter')?.addEventListener('change', (e) => {
      ui.vioStatusFilter = e.target.value;
      renderTeacher();
    });
    $('#vioMaxLockSelect')?.addEventListener('change', (e) => {
      const st = Store.getState();
      if (window.GeoV2Core) window.GeoV2Core.ensureV2State(st);
      if (!st.v2Settings) st.v2Settings = {};
      st.v2Settings.maxViolationsBeforeLock = Number(e.target.value);
      Store.save();
      toast(
        Number(e.target.value) > 0
          ? `🔒 Đã bật chính sách tự động khóa & nộp bài ở lần vi phạm thứ ${e.target.value}!`
          : '⚠️ Đã chuyển sang chế độ chỉ cảnh báo đỏ (không tự khóa bài).',
        'success'
      );
    });
    $('#clearResolvedVioBtn')?.addEventListener('click', () => {
      const removed = Store.clearResolvedViolations();
      toast(removed > 0 ? `🧹 Đã dọn ${removed} bản ghi vi phạm đã xử lí!` : 'Không có bản ghi đã xử lí nào cần dọn.', removed > 0 ? 'success' : 'info');
      renderNotifications();
      renderTeacher();
    });
    $('#closeLmDetailBtn')?.addEventListener('click', () => {
      $('#lmDetailDrawer')?.classList.add('hidden');
    });
    $('#lmDetailDrawer')?.addEventListener('click', (e) => {
      if (e.target.id === 'lmDetailDrawer') $('#lmDetailDrawer').classList.add('hidden');
    });
    $('#lmThemeToggleBtn')?.addEventListener('click', () => {
      lmState.theme = lmState.theme === 'dark' ? 'light' : 'dark';
      renderLiveMonitorBoard();
    });
    $('#lmSimToggleBtn')?.addEventListener('click', () => {
      lmState.simMode = !lmState.simMode;
      lmState.simAnchorTs = Date.now();
      renderLiveMonitorBoard();
    });
    $('#lmExamSelect')?.addEventListener('change', (e) => {
      lmState.examKey = e.target.value;
      renderLiveMonitorBoard();
    });
    $('#lmClassSelect')?.addEventListener('change', (e) => {
      lmState.classFilter = e.target.value;
      renderLiveMonitorBoard();
    });
    $('#lmSearchInput')?.addEventListener('input', (e) => {
      lmState.searchQuery = e.target.value || '';
      renderLiveMonitorBoard();
    });
    $$('#lmStatusFilterPills [data-lm-sf]').forEach((btn) => {
      btn.addEventListener('click', () => {
        lmState.statusFilter = btn.dataset.lmSf || 'all';
        $$('#lmStatusFilterPills [data-lm-sf]').forEach((b) => b.classList.toggle('active', b === btn));
        renderLiveMonitorBoard();
      });
    });
    $('#lmSoundToggleBtn')?.addEventListener('click', () => {
      lmState.soundEnabled = !lmState.soundEnabled;
      renderLiveMonitorBoard();
      toast(lmState.soundEnabled ? '🔔 Đã bật chuông báo vi phạm phòng thi.' : '🔕 Đã tắt chuông báo vi phạm.', 'info');
    });
    $('#lmExportExcelBtn')?.addEventListener('click', exportLiveMonitorExcel);
    $('#lmExportPdfBtn')?.addEventListener('click', openLiveMonitorPdfReport);
    $('#lmClearSessionsBtn')?.addEventListener('click', async () => {
      if (!window.confirm('Cô muốn dọn sạch toàn bộ màn hình Giám sát (tắt mô phỏng & xóa hết phiên cũ trên cả máy cô và Cloud) để bắt đầu ca thi mới?\n\n(Điểm các bài đã nộp vẫn được giữ nguyên 100% trong Sổ điểm và File kết quả!)')) {
        return;
      }
      // 1. Tắt ngay chế độ xem thử mô phỏng nếu đang bật
      lmState.simMode = false;
      // 2. Xóa sạch phiên cục bộ + đánh dấu mốc dọn để ẩn hết bài nộp cũ trên bảng Giám sát
      Store.clearAllLiveSessions();
      const stClear = Store.getState();
      stClear.liveMonitorClearedAt = Date.now();
      Store.save();
      // 3. Xóa sạch phiên trên máy chủ Cloud / Upstash Redis
      if (window.GeoLiveCloud && window.GeoLiveCloud.clearAllSessions) {
        await window.GeoLiveCloud.clearAllSessions();
      }
      lmState.lastSeenVioTotal = 0;
      populateLiveMonitorFilters();
      renderLiveMonitorBoard(true);
      toast('🧹 Đã dọn sạch toàn bộ màn hình Giám sát về 0! (Điểm trong Sổ điểm vẫn được giữ nguyên 100%.)', 'success');
    });

    // Nhận lệnh Giám thị trực tiếp trên thiết bị Học sinh (Nhắc nhở / Buộc nộp bài)
    const handleIncomingTeacherCommand = (cmdPayload) => {
      if (!cmdPayload || !cmdPayload.command) return;
      const stNow = Store.getState();
      if (stNow.role === 'teacher') return;
      const curStu = Store.getCurrentStudent();
      if (!curStu) return;
      const targetStuId = cmdPayload.studentId || String(cmdPayload.sessionKey || '').split('::')[0];
      if (targetStuId && targetStuId !== curStu.id) return;
      if (ui.mcqMode !== 'exam' || ui.mcqSubmitted || !ui.mcqList.length) return;

      if (cmdPayload.command === 'warn') {
        playProctorAlertBeep();
        toast(`📢 ${cmdPayload.note || 'Cô Trâm nhắc nhở: Em tập trung làm bài, không rời màn hình thi!'}`, 'warn');
        const slot = $('#examViolationBannerSlot');
        if (slot) {
          slot.insertAdjacentHTML(
            'afterbegin',
            `<div class="violation-alert-banner" style="background:#fffbeb;border-color:#f59e0b;color:#78350f;margin-bottom:8px;">
              <strong>📢 NHẮC NHỞ TRỰC TIẾP TỪ GIÁO VIÊN:</strong>
              <p style="margin:4px 0 0;">${esc(cmdPayload.note || 'Em tập trung làm bài, không rời màn hình thi!')}</p>
            </div>`
          );
        }
      } else if (cmdPayload.command === 'force_submit') {
        toast(`🔒 ${cmdPayload.note || 'Giáo viên đã khóa phiên thi và thu bài của em!'}`, 'error');
        submitMcqExam(true);
      }
    };

    if (window.GeoLiveCloud && window.GeoLiveCloud.onTeacherCommand) {
      window.GeoLiveCloud.onTeacherCommand(handleIncomingTeacherCommand);
    }

    const handleCrossTabMonitorSync = (ev) => {
      if (ev && ev.data && ev.data.type === 'teacher_command') {
        handleIncomingTeacherCommand(ev.data);
        return;
      }
      Store.reloadFromStorage();
      if (lmState.open) {
        populateLiveMonitorFilters();
        renderLiveMonitorBoard();
      }
      if (ui.route === 'giao-vien') {
        renderTeacher();
      } else if (ui.route === 'home') {
        renderHome();
      } else if (ui.route === 'de-thi') {
        renderStudentAssignedExamsStrip('#studentAssignedExamsStrip');
        renderPastExamsArchive();
        renderFullExamSelector();
      } else if (ui.route === 'trac-nghiem') {
        renderTeacherExamsBanner();
      } else if (ui.route === 'hoc-sinh') {
        renderStudentHub();
      } else if (ui.route === 'ly-thuyet') {
        renderTheory();
      }
      renderHeader();
      renderNotifications();
    };
    window.addEventListener('storage', handleCrossTabMonitorSync);
    try {
      if (typeof BroadcastChannel !== 'undefined') {
        const liveCh = new BroadcastChannel('diali_live_monitor');
        liveCh.onmessage = handleCrossTabMonitorSync;
      }
    } catch (e) {}

    const exportPublishedWebData = () => {
      const payload = Store.buildPublishedPayload();
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'school-data.json';
      a.click();
      URL.revokeObjectURL(url);
      toast(
        `🚀 Đã tải school-data.json (${payload.students.length} HS · ${payload.classes.length} lớp · ${payload.customLessons.length} bài Lý thuyết · ${payload.customExams.length} đề thi)! Hãy tải file này vào thư mục data/ trên GitHub để đồng bộ lên mọi điện thoại.`,
        'success'
      );
    };
    $('#teacherSyncCloudNowBtn')?.addEventListener('click', async () => {
      const btn = $('#teacherSyncCloudNowBtn');
      const oldTxt = btn ? btn.textContent : '';
      if (btn) {
        btn.disabled = true;
        btn.textContent = '⏳ Đang đồng bộ...';
      }
      try {
        const pushed = await Store.pushCloudSchoolData();
        if (typeof syncCloudSubmissionsToTeacher === 'function') {
          await syncCloudSubmissionsToTeacher(false, false);
        }
        const stNow = Store.getState();
        const exCnt = (stNow.customExams || []).length;
        const asCnt = (stNow.assignments || []).length;
        const lesCnt = (stNow.customLessons || []).length;
        renderHeader();
        renderTeacher();
        toast(
          pushed
            ? `✅ Đã đồng bộ 2 chiều GV ↔ HS thành công! Hiện có ${asCnt} bài giao · ${exCnt} đề luyện tập · ${lesCnt} bài học (các đề cô đã xóa sẽ tự biến mất trên máy HS).`
            : '⚠️ Chưa nối được Cloud — cô kiểm tra lại kết nối mạng rồi bấm lại nhé.',
          pushed ? 'success' : 'warn'
        );
      } finally {
        if (btn) {
          btn.disabled = false;
          btn.textContent = oldTxt || '🔄 Đồng bộ GV ↔ HS';
        }
      }
    });
    $('#studentSyncRoomBtn')?.addEventListener('click', () => {
      syncStudentFromTeacherCloud(true);
    });
    $('#publishWebDataBtn')?.addEventListener('click', async () => {
      await Store.pushCloudSchoolData();
      exportPublishedWebData();
    });
    $('#publishWebDataCardBtn')?.addEventListener('click', async () => {
      await Store.pushCloudSchoolData();
      exportPublishedWebData();
    });

    $('#exportJsonBtn').addEventListener('click', () => {
      const blob = new Blob([JSON.stringify(Store.getState(), null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `DiaLiTHPT_Backup_${Store.getToday()}.json`;
      a.click();
      URL.revokeObjectURL(url);
      toast('Đã tải file sao lưu JSON!', 'success');
    });

    $('#importJsonTrigger').addEventListener('click', () => $('#importJsonInput').click());
    $('#importJsonInput').addEventListener('change', (e) => {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        try {
          Store.importState(JSON.parse(reader.result));
          renderHeader();
          renderCurrentView();
          toast('Đã nhập dữ liệu JSON thành công!', 'success');
        } catch (err) {
          toast('File JSON không hợp lệ!', 'warn');
        }
      };
      reader.readAsText(file);
      e.target.value = '';
    });

    const handleRestoreBuiltinStudents = () => {
      if (!window.confirm('Khôi phục lại toàn bộ danh sách 218 tài khoản học sinh chuẩn gốc (5 lớp: 12A15, 12A16, 12A17, 12A19, 12A20)?\n\n✅ Sổ điểm, Đề kiểm tra, Bài giao, Ngân hàng câu hỏi & Ma trận của cô sẽ được GIỮ NGUYÊN 100%, đồng thời tự đồng bộ lại lên Cloud!')) {
        return;
      }
      const res = Store.restoreBuiltinStudentAccounts();
      if (!res || !res.ok) {
        toast((res && res.message) || 'Không thể khôi phục danh sách học sinh gốc.', 'warn');
        return;
      }
      ui.excelPreviewRows = [];
      $('#excelPreviewCard')?.classList.add('hidden');
      renderHeader();
      renderTeacher();
      toast(`✅ Đã khôi phục chuẩn ${res.count} tài khoản học sinh (${res.classesCount} lớp) & giữ nguyên Sổ điểm, Đề thi!`, 'success');
    };
    const handleUndoStudentAccounts = () => {
      if (!Store.hasStudentsUndoSnapshot()) {
        toast('Chưa có bản lưu hoàn tác của phiên vừa rồi — cô hãy bấm nút cam "↺ Khôi phục DS 218 HS gốc" để lấy lại ngay toàn bộ 218 tài khoản chuẩn gốc!', 'warn');
        return;
      }
      const res = Store.undoLastStudentAccountsChange();
      if (!res || !res.ok) {
        toast((res && res.message) || 'Không thể hoàn tác.', 'warn');
        return;
      }
      renderHeader();
      renderTeacher();
      toast(`↩️ Đã hoàn tác lại ${res.count} tài khoản học sinh (${res.classesCount} lớp) như trước khi thao tác!`, 'success');
    };
    $('#restoreBuiltinStudentsBtn')?.addEventListener('click', handleRestoreBuiltinStudents);
    $('#restoreBuiltinStudentsBtn2')?.addEventListener('click', handleRestoreBuiltinStudents);
    $('#undoStudentAccountsBtn')?.addEventListener('click', handleUndoStudentAccounts);
    $('#undoStudentAccountsBtn2')?.addEventListener('click', handleUndoStudentAccounts);

    $('#resetDemoDataBtn').addEventListener('click', () => {
      Store.resetDemo();
      renderHeader();
      renderCurrentView();
      toast('Đã khôi phục dữ liệu mẫu ban đầu.');
    });

    $('#closeReminderModal').addEventListener('click', () => $('#reminderModal').classList.add('hidden'));
    $('#reminderModal').addEventListener('click', (e) => {
      if (e.target.id === 'reminderModal') $('#reminderModal').classList.add('hidden');
    });

    // Modal Báo kết quả (Lý thuyết & Kiểm tra) + Bảng điểm sinh động sau khi nộp bài
    $('#closeActReportModal')?.addEventListener('click', () => $('#activityReportModal')?.classList.add('hidden'));
    $('#activityReportModal')?.addEventListener('click', (e) => {
      if (e.target.id === 'activityReportModal') $('#activityReportModal').classList.add('hidden');
    });
    $('#closeScorePopupBtn')?.addEventListener('click', () => $('#scoreCelebrationModal')?.classList.add('hidden'));
    $('#scoreCelebrationModal')?.addEventListener('click', (e) => {
      if (e.target.id === 'scoreCelebrationModal') $('#scoreCelebrationModal').classList.add('hidden');
    });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        $('#scoreCelebrationModal')?.classList.add('hidden');
      }
    });
    $('#tfSubmitBottomBtn')?.addEventListener('click', gradeAllTrueFalse);
    $('#tfReportResultBtn')?.addEventListener('click', () => {
      openActivityReportModal({
        kind: 'exam',
        examKey: 'dung-sai-' + ui.tfGrade,
        title: `Bài kiểm tra Đúng / Sai (${ui.tfGrade === 'all' ? 'Tất cả khối' : 'Địa lí ' + ui.tfGrade})`,
        fallbackType: 'dung-sai'
      });
    });
    $('#saSubmitBottomBtn')?.addEventListener('click', gradeAllShortAnswer);
    $('#saReportResultBtn')?.addEventListener('click', () => {
      openActivityReportModal({
        kind: 'exam',
        examKey: 'tra-loi-ngan-' + ui.saCategory,
        title: `Bài kiểm tra Trả lời ngắn (${ui.saCategory === 'all' ? 'Tất cả dạng bài' : ui.saCategory})`,
        fallbackType: 'tra-loi-ngan'
      });
    });

    // Theo dõi % cuộn đọc bài Lý thuyết theo thời gian thực
    let scrollTick = 0;
    window.addEventListener(
      'scroll',
      () => {
        if (ui.route !== 'ly-thuyet' || !ui.theoryTrackedLessonId) return;
        const now = Date.now();
        if (now - scrollTick < 400) return;
        scrollTick = now;
        Store.updateTheoryEngagement(ui.theoryTrackedLessonId, 0, calcTheoryScrollPercent());
      },
      { passive: true }
    );

    // Studio Ngân hàng câu hỏi (TN / Đ-S / TLN) + Upload Ma trận + Ra lệnh Tạo đề tự động
    $$('#bmBankKindSwitch .mode-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        bmState.bankKind = btn.dataset.bmkind;
        bmState.previewItems = [];
        renderBankMatrixStudio();
      });
    });

    const runParseBankText = (paragraphs, sourceName = '') => {
      if (!window.DocxParser) return;
      const meta = {
        grade: $('#bmBankGrade')?.value || '12',
        topic: ($('#bmBankTopic')?.value || '').trim() || sourceName || 'Ngân hàng giáo viên',
        level: $('#bmBankLevel')?.value || 'Thông hiểu',
        batchTitle: ($('#bmBankTopic')?.value || '').trim() || sourceName || 'Bộ câu hỏi giáo viên'
      };
      let parsed = [];
      if (bmState.bankKind === 'mcq') parsed = window.DocxParser.parseMcqBank(paragraphs, meta);
      else if (bmState.bankKind === 'tf') parsed = window.DocxParser.parseTfBank(paragraphs, meta);
      else parsed = window.DocxParser.parseSaBank(paragraphs, meta);

      if (!parsed.length) {
        toast('Chưa nhận diện được câu hỏi đúng định dạng (hãy kiểm tra lại "Câu 1:", A/B/C/D hoặc "Đáp án:").', 'warn');
        return;
      }
      bmState.previewItems = parsed;
      bmState.previewMeta = meta;
      renderBankPreviewBox();
      const mCnt = parsed.reduce((a, q) => { const c = countQuestionMedia(q); a.t += c.tables; a.i += c.images; return a; }, { t: 0, i: 0 });
      const mNote = mCnt.t || mCnt.i ? ` (📊 ${mCnt.t} bảng · 📈 ${mCnt.i} biểu đồ)` : '';
      toast(`⚡ Đã đọc thành công ${parsed.length} câu hỏi${mNote}! Kiểm tra bên dưới rồi bấm Lưu.`, 'success');
    };

    $('#bmBankFileInput')?.addEventListener('change', async (e) => {
      const file = e.target.files[0];
      if (!file) return;
      try {
        const cleanName = file.name.replace(/\.(docx|txt)$/i, '');
        if ($('#bmBankTopic') && !$('#bmBankTopic').value.trim()) $('#bmBankTopic').value = cleanName;
        if (/\.docx$/i.test(file.name)) {
          const paras = await window.DocxParser.readDocxFile(file);
          runParseBankText(paras, cleanName);
        } else {
          const txt = await file.text();
          runParseBankText(window.DocxParser.paragraphsFromPlainText(txt), cleanName);
        }
      } catch (err) {
        toast(err.message || 'Không thể đọc file câu hỏi.', 'warn');
      }
      e.target.value = '';
    });

    $('#bmParseBankBtn')?.addEventListener('click', () => {
      const txt = $('#bmBankPasteArea')?.value || '';
      if (!txt.trim()) {
        toast('Hãy chọn file Word/Text hoặc dán danh sách câu hỏi trước!', 'warn');
        return;
      }
      runParseBankText(window.DocxParser.paragraphsFromPlainText(txt));
    });

    $('#bmLoadBankDemoBtn')?.addEventListener('click', () => {
      const paste = $('#bmBankPasteArea');
      if (!paste) return;
      if (bmState.bankKind === 'mcq') {
        paste.value =
          'Câu 1: [NB] Việt Nam nằm ở múi giờ số mấy theo giờ quốc tế GMT?\nA. Múi giờ số 6\n*B. Múi giờ số 7\nC. Múi giờ số 8\nD. Múi giờ số 9\nLời giải: Toàn bộ lãnh thổ Việt Nam nằm trong múi giờ số 7.\n\n' +
          'Câu 2: [TH] Ranh giới tự nhiên phân hóa khí hậu Bắc – Nam nước ta là dãy núi nào?\nA. Hoàng Liên Sơn\n*B. Bạch Mã\nC. Trường Sơn Bắc\nD. Đông Triều\n\n' +
          'Câu 3: [VD] Nguyên nhân chủ yếu khiến miền Bắc nước ta có mùa đông lạnh là do:\n*A. Tác động của gió mùa Đông Bắc kết hợp địa hình cánh cung đón gió\nB. Ảnh hưởng của gió phơn Tây Nam khô nóng\nC. Dòng biển nóng ven bờ\nD. Vị trí nằm gần Xích đạo';
      } else if (bmState.bankKind === 'tf') {
        paste.value =
          'Câu 1: [TH] Cho thông tin về thiên nhiên nhiệt đới ẩm gió mùa của Việt Nam:\na) Nhiệt độ trung bình năm trên toàn quốc đều trên 20°C (trừ vùng núi cao). (Đ)\nb) Lượng mưa trung bình năm nước ta phổ biến dưới 500 mm. (S)\nc) Gió mùa Đông Bắc tạo nên mùa đông lạnh ở miền Bắc. (Đ)\nd) Thiên nhiên nước ta đồng nhất hoàn toàn giữa các vùng. (S)\n\n' +
          'Câu 2: [VD] Cho thông tin về dân cư Việt Nam:\na) Quy mô dân số nước ta đông, tạo nguồn lao động dồi dào. (Đ)\nb) Dân cư phân bố đồng đều giữa miền núi và đồng bằng. (S)\nc) Tỉ lệ dân thành thị đang có xu hướng tăng lên. (Đ)\nd) Quá trình đô thị hóa diễn ra rất nhanh và đã đạt trên 85%. (S)';
      } else {
        paste.value =
          'Câu 1: [VD] Một tỉnh có diện tích 4 500 km² và dân số 1,35 triệu người. Tính mật độ dân số (người/km², làm tròn hàng đơn vị).\nĐáp án: 300\nLời giải: 1 350 000 / 4 500 = 300 người/km².\n\n' +
          'Câu 2: [VD] Tổng sản lượng lúa cả nước năm 2023 đạt 43,5 triệu tấn, riêng ĐBSCL đạt 24,2 triệu tấn. Tính tỉ trọng của ĐBSCL (%, làm tròn 1 chữ số thập phân).\nĐáp án: 55,6\nLời giải: (24,2 / 43,5) × 100 = 55,6%.';
      }
      runParseBankText(window.DocxParser.paragraphsFromPlainText(paste.value));
    });

    $('#bmDownloadBankSampleBtn')?.addEventListener('click', async () => {
      try {
        await window.DocxParser.downloadSampleBankDocx(bmState.bankKind);
        toast('📄 Đã tải file Word mẫu ngân hàng câu hỏi (.docx)!', 'success');
      } catch (err) {
        toast(err.message || 'Không thể tạo file mẫu.', 'warn');
      }
    });

    $('#bmSaveBankBatchBtn')?.addEventListener('click', () => {
      if (!bmState.previewItems.length) return;
      const saved = Store.addBankBatch(bmState.bankKind, bmState.previewItems, bmState.previewMeta || {});
      bmState.previewItems = [];
      if ($('#bmBankPasteArea')) $('#bmBankPasteArea').value = '';
      toast(`💾 Đã lưu ${saved.length} câu vào Ngân hàng câu hỏi! Đã sẵn sàng cho Học sinh & Ma trận sinh đề.`, 'success');
      renderBankMatrixStudio();
    });

    // Upload Ma trận (.docx / .xlsx / .xls / .csv)
    $('#bmMatrixFileInput')?.addEventListener('change', async (e) => {
      const file = e.target.files[0];
      if (!file) return;
      try {
        const cleanTitle = file.name.replace(/\.(docx|xlsx|xls|csv|tsv|txt)$/i, '');
        let rows = [];
        if (/\.docx$/i.test(file.name)) {
          const tables = await window.DocxParser.readDocxTables(file);
          if (tables.length) {
            rows = tables.sort((a, b) => b.length - a.length)[0];
          } else {
            const paras = await window.DocxParser.readDocxFile(file);
            rows = paras.map((p) => p.text.split(/\t|\s{2,}|\|/).map((s) => s.trim()));
          }
        } else if (/\.(xlsx|xls)$/i.test(file.name) && typeof window.XLSX !== 'undefined') {
          const buf = await file.arrayBuffer();
          const wb = window.XLSX.read(buf, { type: 'array' });
          const ws = wb.Sheets[wb.SheetNames[0]];
          rows = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
        } else {
          const txt = await file.text();
          rows = txt
            .split(/\r?\n/)
            .map((l) => l.split(/\t|,|;/).map((s) => s.trim()))
            .filter((r) => r.some(Boolean));
        }

        const mx = window.DocxParser.parseMatrixFromRows(rows, {
          title: ($('#bmMatrixTitleInput')?.value || '').trim() || cleanTitle,
          grade: $('#bmMatrixGradeInput')?.value || '12'
        });
        if (!mx.rows.length) {
          toast('Không tìm thấy dòng chuyên đề/số câu hợp lệ trong file Ma trận. Cô có thể tải Ma trận mẫu để xem chuẩn cột!', 'warn');
        } else {
          bmState.activeMatrix = mx;
          renderMatrixEditorTable();
          renderSavedMatricesSelectors();
          toast(`📐 Đã đọc Ma trận "${mx.title}" (${mx.rows.length} chuyên đề · ${calcMatrixTotals(mx.rows).totalQ} câu)!`, 'success');
        }
      } catch (err) {
        toast(err.message || 'Lỗi khi đọc file Ma trận.', 'warn');
      }
      e.target.value = '';
    });

    $('#bmDownloadMatrixDocxBtn')?.addEventListener('click', async () => {
      try {
        await window.DocxParser.downloadSampleMatrixDocx();
        toast('📄 Đã tải Ma trận mẫu Word (.docx)!', 'success');
      } catch (err) {
        toast(err.message || 'Không thể tải Ma trận mẫu.', 'warn');
      }
    });

    $('#bmDownloadMatrixExcelBtn')?.addEventListener('click', () => {
      const headers = ['STT', 'Chuyên đề / Nội dung', 'Khối', 'TN NB', 'TN TH', 'TN VD', 'Đ/S NB', 'Đ/S TH', 'Đ/S VD', 'TLN NB', 'TLN TH', 'TLN VD'];
      const rows = (bmState.activeMatrix.rows || []).map((r, i) => [
        i + 1, r.topic, r.grade, r.mcq_nb, r.mcq_th, r.mcq_vd, r.tf_nb, r.tf_th, r.tf_vd, r.sa_nb, r.sa_th, r.sa_vd
      ]);
      exportExcelFile('Mau_Ma_Tran_De_Dia_Li_18_4_6.xls', 'MA TRẬN ĐỀ KIỂM TRA ĐỊA LÍ THPT CHUẨN 18–4–6', headers, rows);
    });

    $('#bmLoadPresetMatrixBtn')?.addEventListener('click', () => {
      bmState.activeMatrix = getDefaultPresetMatrix();
      renderMatrixEditorTable();
      renderSavedMatricesSelectors();
      toast('✨ Đã nạp Ma trận chuẩn Bộ GD 18–4–6 (10,0 điểm)!', 'success');
    });

    $('#bmAddMatrixRowBtn')?.addEventListener('click', () => {
      bmState.activeMatrix.rows.push({
        topic: 'Chuyên đề mới',
        grade: $('#bmMatrixGradeInput')?.value || '12',
        mcq_nb: 2, mcq_th: 1, mcq_vd: 1,
        tf_nb: 0, tf_th: 1, tf_vd: 0,
        sa_nb: 0, sa_th: 1, sa_vd: 0
      });
      renderMatrixEditorTable();
    });

    $('#bmSaveMatrixBtn')?.addEventListener('click', () => {
      const title = ($('#bmMatrixTitleInput')?.value || '').trim() || 'Ma trận đề thi Địa lí';
      const grade = $('#bmMatrixGradeInput')?.value || '12';
      const toSave = Object.assign({}, JSON.parse(JSON.stringify(bmState.activeMatrix)), {
        id: bmState.activeMatrix.id && !bmState.activeMatrix.id.startsWith('mx-default') ? bmState.activeMatrix.id : 'mx-' + Date.now(),
        title,
        grade,
        createdAt: Store.getToday()
      });
      bmState.activeMatrix = toSave;
      Store.saveCustomMatrix(toSave);
      toast(`💾 Đã lưu Ma trận "${title}" (${calcMatrixTotals(toSave.rows).totalQ} câu)!`, 'success');
      renderBankMatrixStudio();
    });

    // Bước 3: Ra lệnh cho Web tạo đề từ Ma trận
    const executeMatrixExamGeneration = (commandOverride) => {
      const st = Store.getState();
      const selVal = $('#bmGenMatrixSelect')?.value || '__current__';
      let baseMx =
        selVal !== '__current__'
          ? (st.customMatrices || []).find((m) => m.id === selVal) || bmState.activeMatrix
          : bmState.activeMatrix;
      if (!baseMx || !baseMx.rows || !baseMx.rows.length) {
        toast('Ma trận hiện chưa có dòng chuyên đề nào! Hãy nạp hoặc thêm dòng ma trận trước.', 'warn');
        return;
      }
      const cmdText = commandOverride !== undefined ? commandOverride : ($('#bmCommandInput')?.value || '');
      const opts = parseNaturalExamCommand(cmdText, baseMx);
      const effectiveMx = opts.overrideMatrix || baseMx;
      const variants = [];
      for (let i = 0; i < opts.variantCount; i++) {
        const code = String(101 + i);
        variants.push(assembleSingleExamFromMatrix(effectiveMx, opts, code));
      }
      bmState.generatedVariants = variants;
      bmState.activeVariantIdx = 0;
      bmState.lastCommandNote = opts.summaryNote || `Tạo ${variants.length} mã đề theo "${effectiveMx.title}"`;
      renderGeneratedExamStage();
      $('#bmGeneratedStage')?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      toast(`⚡ Web đã tạo xong ${variants.length} mã đề theo đúng Ma trận!`, 'success');
    };

    $('#bmRunCommandBtn')?.addEventListener('click', () => executeMatrixExamGeneration());
    $('#bmCommandInput')?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        executeMatrixExamGeneration();
      }
    });
    $$('[data-bm-cmd]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const cmd = btn.dataset.bmCmd || '';
        if ($('#bmCommandInput')) $('#bmCommandInput').value = cmd;
        executeMatrixExamGeneration(cmd);
      });
    });

    // Section X Modals & Admin buttons (Chứng nhận PNG · Báo lỗi câu hỏi · Báo cáo Phụ huynh · Ngày thi)
    $('#openCertificateFromLbBtn')?.addEventListener('click', () => openCertificateModal());
    $('#v2OpenCertFromAdminBtn')?.addEventListener('click', () => {
      const sid = $('#v2ParentReportStudentSel')?.value;
      openCertificateModal(sid);
    });
    $('#v2ExportParentPdfBtn')?.addEventListener('click', () => {
      const sid = $('#v2ParentReportStudentSel')?.value;
      const stu = (Store.getState().students || []).find((s) => s.id === sid) || Store.getCurrentStudent();
      if (stu) openStudentParentPdfReport(stu);
    });
    $('#v2SaveExamDateBtn')?.addEventListener('click', () => {
      const val = $('#v2ExamDateSetting')?.value;
      if (!val) return;
      const st = Store.getState();
      if (window.GeoV2Core) window.GeoV2Core.ensureV2State(st);
      st.v2Settings.examTargetDate = val;
      Store.save();
      toast(`⏳ Đã cập nhật ngày thi đếm ngược thành ${formatDateVN(val)}!`, 'success');
      renderExamCountdown();
    });

    $('#closeCertificateModal')?.addEventListener('click', () => $('#certificateModal')?.classList.add('hidden'));
    $('#certificateModal')?.addEventListener('click', (e) => {
      if (e.target.id === 'certificateModal') $('#certificateModal')?.classList.add('hidden');
    });
    $('#certStudentSelect')?.addEventListener('change', renderCertificateCanvas);
    $('#certAwardSelect')?.addEventListener('change', renderCertificateCanvas);
    $('#certMonthInput')?.addEventListener('input', renderCertificateCanvas);
    $('#downloadCertPngBtn')?.addEventListener('click', () => {
      const canvas = $('#certificateCanvas');
      if (!canvas) return;
      const stuSel = $('#certStudentSelect');
      const label = stuSel ? stuSel.options[stuSel.selectedIndex]?.text || 'HocSinh' : 'HocSinh';
      const safe = stripAccents(label).replace(/[^a-z0-9]+/gi, '_').slice(0, 32);
      const a = document.createElement('a');
      a.download = `Chung_Nhan_GEO_MASTER_${safe}.png`;
      a.href = canvas.toDataURL('image/png');
      a.click();
      toast('🏅 Đã tải ảnh Giấy Chứng nhận thành tích (PNG)!', 'success');
    });

    $('#closeReportBugModal')?.addEventListener('click', () => $('#reportBugModal')?.classList.add('hidden'));
    $('#cancelReportBugBtn')?.addEventListener('click', () => $('#reportBugModal')?.classList.add('hidden'));
    $('#reportBugModal')?.addEventListener('click', (e) => {
      if (e.target.id === 'reportBugModal') $('#reportBugModal')?.classList.add('hidden');
    });
    $('#reportBugForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      if (!window.GeoV2Core) return;
      const st = Store.getState();
      const cur = Store.getCurrentStudent();
      window.GeoV2Core.submitQuestionReport(st, {
        questionId: $('#reportBugQid').value,
        prompt: $('#reportBugPromptHidden').value,
        reason: $('#reportBugReason').value,
        note: $('#reportBugNote').value,
        studentId: cur ? cur.id : '',
        studentName: cur ? cur.name : 'Học sinh',
        className: cur ? cur.className : ''
      });
      Store.save();
      $('#reportBugModal')?.classList.add('hidden');
      toast('📨 Đã gửi báo lỗi câu hỏi tới Cô Trâm! Cảm ơn em đã đóng góp.', 'success');
    });

    window.addEventListener('hashchange', () => {
      const h = (window.location.hash || '#home').replace('#', '');
      if (h !== ui.route) navigate(h);
    });
  }

  async function syncStudentFromTeacherCloud(showToast = true) {
    const btn = $('#studentSyncRoomBtn');
    const oldTxt = btn ? btn.textContent : '';
    if (btn && showToast) {
      btn.disabled = true;
      btn.textContent = '⏳ Đang đồng bộ...';
    }
    try {
      const cr = await Store.pullCloudSchoolData(true);
      const stNow = Store.getState();
      const delExSet = new Set(stNow.deletedExamIds || []);
      const delAsSet = new Set(stNow.deletedAssignmentIds || []);
      const liveExamIds = new Set((stNow.customExams || []).map((x) => x.id));
      const liveAsIds = new Set((stNow.assignments || []).map((x) => x.id));
      let clearedActive = false;

      if (ui.activeAssignmentId && (delAsSet.has(ui.activeAssignmentId) || !liveAsIds.has(ui.activeAssignmentId))) {
        stopMcqTimer();
        ui.activeAssignmentId = null;
        ui.activeCustomExam = null;
        ui.mcqList = [];
        ui.mockTfList = [];
        ui.mockSaList = [];
        clearedActive = true;
      } else if (
        ui.activeCustomExam &&
        !ui.activeAssignmentId &&
        !String(ui.activeCustomExam.id || '').startsWith('arch-') &&
        (delExSet.has(ui.activeCustomExam.id) || !liveExamIds.has(ui.activeCustomExam.id))
      ) {
        stopMcqTimer();
        ui.activeCustomExam = null;
        ui.mcqList = [];
        ui.mockTfList = [];
        ui.mockSaList = [];
        clearedActive = true;
      } else if (ui.isFullMock && !ui.activeCustomExam && !ui.activeAssignmentId && delExSet.has('__builtin_mock__')) {
        stopMcqTimer();
        ui.isFullMock = false;
        ui.mcqList = [];
        clearedActive = true;
      }

      renderHeader();
      renderStudentAssignedExamsStrip();
      renderStudentAssignedExamsStrip('#homeAssignedExamsCard');
      renderFullExamSelector();
      renderTeacherExamsBanner();
      if (ui.route === 'de-thi') renderFullExamPage();
      else renderCurrentView();

      if (showToast) {
        const curStu = Store.getCurrentStudent();
        const allAs = stNow.assignments || [];
        const myAsCnt = curStu ? allAs.filter((a) => Store.assignmentAppliesToStudent(a, curStu)).length : 0;
        const exCnt = (stNow.customExams || []).length;
        const stuCls = curStu ? curStu.className : '';
        const otherClsHint =
          myAsCnt === 0 && allAs.length > 0
            ? ` (Lớp ${stuCls} chưa có bài giao — hiện đang có ${allAs.length} bài giao cho lớp ${Array.from(new Set(allAs.map((a) => a.className).filter(Boolean))).join(', ')})`
            : '';
        toast(
          cr && cr.synced
            ? `✅ Đã đồng bộ mới nhất từ Giáo viên (${stuCls}): ${myAsCnt} bài giao · ${exCnt} đề luyện tập${clearedActive ? ' · đã gỡ đề cô xóa' : ''}${otherClsHint}!`
            : `✅ Danh sách hiện đã mới nhất (${stuCls}: ${myAsCnt} bài giao · ${exCnt} đề luyện tập)${otherClsHint}.`,
          myAsCnt === 0 && allAs.length > 0 ? 'warn' : 'success'
        );
      }
      return Boolean(cr && cr.synced);
    } finally {
      if (btn && showToast) {
        btn.disabled = false;
        btn.textContent = oldTxt || '🔄 Đồng bộ từ GV';
      }
    }
  }

  // Huy hiệu trạng thái đồng bộ Cloud cho Giáo viên: luôn thấy rõ dữ liệu đã tới điện thoại HS chưa, bấm để gửi lại ngay
  function ensureTeacherSyncPill() {
    let pill = document.getElementById('geoTeacherSyncPill');
    const isTeacher = Store.getState().role === 'teacher';
    if (!isTeacher) {
      if (pill) pill.style.display = 'none';
      return;
    }
    if (!pill) {
      pill = document.createElement('button');
      pill.id = 'geoTeacherSyncPill';
      pill.type = 'button';
      pill.className = 'geo-sync-pill';
      pill.addEventListener('click', async () => {
        pill.classList.add('is-busy');
        pill.textContent = '⏳ Đang gửi lên Cloud...';
        const ok = await Store.forcePublishNow();
        toast(ok ? '☁️ Đã gửi toàn bộ dữ liệu mới nhất sang điện thoại học sinh!' : '⚠️ Chưa gửi được: ' + (Store.getCloudPublishStatus().error || 'kiểm tra kết nối mạng'), ok ? 'success' : 'warn');
        updateTeacherSyncPill(Store.getCloudPublishStatus());
      });
      document.body.appendChild(pill);
      Store.onCloudPublishStatus(updateTeacherSyncPill);
    }
    pill.style.display = '';
    updateTeacherSyncPill(Store.getCloudPublishStatus());
  }

  function updateTeacherSyncPill(s) {
    const pill = document.getElementById('geoTeacherSyncPill');
    if (!pill) return;
    pill.classList.remove('is-busy', 'is-ok', 'is-err');
    const hh = s.at ? new Date(s.at).toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }) : '';
    if (s.state === 'ok') {
      pill.classList.add('is-ok');
      const isTempMem = s.persistent === false;
      pill.textContent = isTempMem
        ? `🟡 HS đã nhận (Tạm) ${hh} · ${s.students} HS · ${s.classes} lớp`
        : `☁️ HS đã nhận lúc ${hh} · ${s.students} HS · ${s.classes} lớp`;
      pill.title = isTempMem
        ? `Dữ liệu GV đã gửi lên Cloud (${s.apiOrigin || ''}) nhưng máy chủ đang chạy bộ nhớ tạm${s.fallbackReason ? ' (' + s.fallbackReason + ')' : ''}. Nên nối Supabase Free hoặc sửa Redis để lưu vĩnh viễn!`
        : 'Dữ liệu GV đã lưu bền vững lên Cloud. Điện thoại HS tự cập nhật sau tối đa vài giây. Bấm để gửi lại ngay.';
    } else if (s.state === 'sending') {
      pill.classList.add('is-busy');
      pill.textContent = '⏳ Đang gửi sang điện thoại HS...';
    } else if (s.state === 'error' || s.state === 'offline') {
      pill.classList.add('is-err');
      pill.textContent = s.state === 'offline' ? '⚠️ Chưa nối Cloud HS · bấm để thử lại' : '⚠️ Chưa gửi được · bấm gửi lại';
      pill.title = s.error || '';
    } else {
      pill.textContent = '☁️ Đồng bộ HS: bấm để gửi ngay';
      pill.title = 'Bấm để gửi toàn bộ dữ liệu mới nhất sang điện thoại học sinh.';
    }
  }

  function init() {
    bindGlobalEvents();
    populateMcqTopics();
    startMcqSession(false);
    renderHeader();
    ensureTeacherSyncPill();
    setInterval(ensureTeacherSyncPill, 3000);
    // Khi GV mở lại tab / có mạng trở lại -> tự gửi lại nếu còn dữ liệu chưa tới HS
    window.addEventListener('online', () => {
      if (Store.getState().role === 'teacher') Store.forcePublishNow();
    });
    document.addEventListener('visibilitychange', () => {
      if (!document.hidden && Store.getState().role === 'teacher') {
        const s = Store.getCloudPublishStatus();
        if (s.state === 'error' || s.state === 'offline') Store.forcePublishNow();
      }
    });
    const initialRoute = (window.location.hash || '#home').replace('#', '');
    navigate(initialRoute || 'home');

    // Tự động đồng bộ danh sách tài khoản học sinh, bài Lý thuyết, Đề thi & Nhiệm vụ giao từ Web/Cloud
    Store.syncPublishedData().then(async (res) => {
      if (res && res.synced) {
        renderHeader();
        renderCurrentView();
      }
      if (window.GeoLiveCloud && window.GeoLiveCloud.probeVercelApi) {
        await window.GeoLiveCloud.probeVercelApi(true);
      }
      if (Store.getState().role === 'teacher') {
        await Store.pushCloudSchoolData();
        updateTeacherSyncPill(Store.getCloudPublishStatus());
      } else {
        if (window.GeoLiveCloud && window.GeoLiveCloud.flushPendingSubmissions) {
          window.GeoLiveCloud.flushPendingSubmissions();
        }
        const cloudRes = await Store.pullCloudSchoolData(true);
        if (cloudRes && cloudRes.synced) {
          renderHeader();
          renderCurrentView();
        }
      }
    });

    // Tự động kiểm tra bài giao / đề thi / lệnh xóa đề mới từ cô Trâm mỗi 8 giây (HS) và kéo bài nộp + vi phạm mới (GV)
    setInterval(async () => {
      if (document.hidden) return;
      if (Store.getState().role === 'teacher') {
        const ps = Store.getCloudPublishStatus();
        if (ps && (ps.state === 'error' || ps.state === 'offline')) {
          Store.forcePublishNow();
        }
        if (ui.route === 'giao-vien') {
          syncCloudSubmissionsToTeacher(false, false);
        }
        return;
      }
      const hasTypedAnswers =
        Object.keys(ui.mcqAnswers || {}).length > 0 ||
        Object.keys(ui.mockTfAnswers || {}).length > 0 ||
        Object.keys(ui.mockSaAnswers || {}).length > 0;
      if (ui.mcqMode === 'exam' && !ui.mcqSubmitted && ui.examLockEngaged && hasTypedAnswers) return;
      const cloudRes = await Store.pullCloudSchoolData(false);
      if (cloudRes && cloudRes.synced) {
        const stAfter = Store.getState();
        const delSet = new Set(stAfter.deletedExamIds || []);
        const delAsSet = new Set(stAfter.deletedAssignmentIds || []);
        const liveExIds = new Set((stAfter.customExams || []).map((x) => x.id));
        const liveAsIds = new Set((stAfter.assignments || []).map((x) => x.id));
        if (ui.activeAssignmentId && (delAsSet.has(ui.activeAssignmentId) || !liveAsIds.has(ui.activeAssignmentId))) {
          stopMcqTimer();
          ui.activeAssignmentId = null;
          ui.activeCustomExam = null;
          ui.mcqList = [];
        } else if (
          ui.activeCustomExam &&
          !ui.activeAssignmentId &&
          !String(ui.activeCustomExam.id || '').startsWith('arch-') &&
          (delSet.has(ui.activeCustomExam.id) || !liveExIds.has(ui.activeCustomExam.id))
        ) {
          stopMcqTimer();
          ui.activeCustomExam = null;
          ui.mcqList = [];
        }
        if (ui.isFullMock && !ui.activeCustomExam && !ui.activeAssignmentId && delSet.has('__builtin_mock__')) {
          stopMcqTimer();
          ui.isFullMock = false;
          ui.mcqList = [];
        }
        renderHeader();
        renderCurrentView();
      }
    }, 8000);
  }

  document.addEventListener('DOMContentLoaded', init);
})();
