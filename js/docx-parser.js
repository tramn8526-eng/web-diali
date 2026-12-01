// Bộ đọc & phân tích file Word (.docx) hoàn toàn trên trình duyệt (JSZip + DOMParser)
// Hỗ trợ:
// 1. Đọc Lý thuyết phân cấp (Bậc 1 / Bậc 2 / Bậc 3) + tự động sinh Sơ đồ tư duy (Mindmap) nhiều màu
// 2. Đọc Đề thi chuẩn 3 phần:
//    - Phần 1: 18 câu Trắc nghiệm nhiều phương án (4,5 điểm) -> nhận diện đáp án đúng GẠCH CHÂN (<w:u>)
//    - Phần 2: 4 câu Đúng / Sai (4,0 điểm) -> nhận diện ý đúng GẠCH CHÂN (<w:u>), còn lại Sai
//    - Phần 3: 6 câu Trả lời ngắn (1,5 điểm) -> nhận diện "Đáp án: 1,2" (tối đa 4 kí tự, chấp nhận 1.2)

window.DocxParser = (function () {
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  function stripAccents(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase()
      .trim();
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

  /**
   * Đọc file .docx -> danh sách đoạn văn kèm metadata (bold, underline, style, list level)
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

    const pNodes = getAllByLocal(xml, 'p');
    const paragraphs = [];

    pNodes.forEach((p) => {
      const pPr = getFirstByLocal(p, 'pPr');
      let style = '';
      let ilvl = -1;
      if (pPr) {
        const pStyle = getFirstByLocal(pPr, 'pStyle');
        if (pStyle) style = pStyle.getAttribute('w:val') || pStyle.getAttribute('val') || '';
        const ilvlNode = getFirstByLocal(pPr, 'ilvl');
        if (ilvlNode) ilvl = parseInt(ilvlNode.getAttribute('w:val') || ilvlNode.getAttribute('val') || '0', 10);
      }

      const runs = [];
      let fullText = '';
      let boldChars = 0;
      let totalNonSpace = 0;
      let hasUnderline = false;

      const rNodes = getAllByLocal(p, 'r');
      rNodes.forEach((r) => {
        const rPr = getFirstByLocal(r, 'rPr');
        const bold = hasBoldPr(rPr);
        const underline = hasUnderlinePr(rPr);
        let rText = '';
        Array.from(r.childNodes).forEach((ch) => {
          const ln = ch.localName || ch.nodeName.replace(/^w:/, '');
          if (ln === 't') rText += ch.textContent || '';
          else if (ln === 'tab') rText += '\t';
          else if (ln === 'br') rText += '\n';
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

      const cleanText = fullText.replace(/\u00A0/g, ' ').trim();
      if (!cleanText) return;

      paragraphs.push({
        text: cleanText,
        rawText: fullText,
        style,
        ilvl,
        runs,
        hasUnderline,
        isAllBold: totalNonSpace > 0 && boldChars / totalNonSpace >= 0.72
      });
    });

    return paragraphs;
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
      title = work[0].text.replace(/^(BÀI\s+\d+[:.\s-]*)/i, '').trim() || work[0].text;
      if (work.length > 1) work.shift();
    }
    if (!title) title = 'Bài giảng Lý thuyết Địa lí ' + grade;

    const hasRomanHeadings = work.some((p) => /^[IVX]+\.\s+/.test(p.text) || /^(PHẦN|CHƯƠNG)\s+[IVX0-9]+/i.test(p.text));

    const sections = [];
    let curSec = null;
    let curSub = null;
    const keywordSet = new Set();

    const ensureSec = (heading) => {
      curSec = { heading: heading || '1. Nội dung trọng tâm', subgroups: [], bullets: [] };
      sections.push(curSec);
      curSub = null;
    };

    work.forEach((p) => {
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
      summary: `Bài lý thuyết do giáo viên tải lên từ file Word — đã tự động phân bậc ${sections.length} ý lớn và dựng Sơ đồ tư duy.`,
      sections,
      keywords,
      memoryTip: 'Ôn theo thứ tự: Nhìn Sơ đồ tư duy để nhớ khung ý lớn (Bậc 1) → Ý chính (Bậc 2) → Dùng nút Highlight đánh dấu ý phụ dễ nhầm!',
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
  function parseExamFromParagraphs(paragraphs, options = {}) {
    const title = options.title || 'Đề kiểm tra Địa lí chuẩn 3 phần (18 – 4 – 6)';
    const grade = String(options.grade || '12');

    let currentPart = 1; // 1 = TN 4 lựa chọn, 2 = Đúng/Sai, 3 = Trả lời ngắn
    const part1 = [];
    const part2 = [];
    const part3 = [];

    let curQ = null;

    function flushQuestion() {
      if (!curQ) return;
      if (curQ.part === 1) {
        if (curQ.options.length >= 2) {
          if (curQ.answer < 0) curQ.answer = 0; // fallback nếu chưa gạch chân
          part1.push({
            id: `up-p1-${part1.length + 1}`,
            grade,
            topic: title,
            level: 'Thông hiểu',
            stem: curQ.stem.trim(),
            options: curQ.options.slice(0, 4),
            answer: curQ.answer,
            hasDetectedUnderline: curQ.hasDetectedUnderline,
            explanation: `Đáp án đúng được nhận diện từ gạch chân trong file Word: ${['A', 'B', 'C', 'D'][curQ.answer]}.`
          });
        }
      } else if (curQ.part === 2) {
        if (curQ.statements.length >= 1) {
          part2.push({
            id: `up-p2-${part2.length + 1}`,
            grade,
            topic: title,
            title: curQ.stem.trim(),
            context: curQ.context.trim(),
            statements: curQ.statements.slice(0, 4)
          });
        }
      } else if (curQ.part === 3) {
        const cleanAns = String(curQ.shortAnswer || '').trim().slice(0, 4);
        const numParsed = parseFloat(cleanAns.replace(',', '.'));
        part3.push({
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
        });
      }
      curQ = null;
    }

    // Trích các phương án A. B. C. D. nằm trên 1 dòng hoặc nhiều dòng
    function extractInlineMcqOptions(para) {
      const text = para.rawText;
      const regex = /(?:^|\s)([A-D])[\.\)]\s+/g;
      const matches = [];
      let m;
      while ((m = regex.exec(text)) !== null) {
        const letterIdx = m.index + m[0].indexOf(m[1]);
        matches.push({ letter: m[1], start: letterIdx, contentStart: m.index + m[0].length });
      }
      if (!matches.length) return null;

      const results = [];
      for (let i = 0; i < matches.length; i++) {
        const cur = matches[i];
        const nextStart = i + 1 < matches.length ? matches[i + 1].start : text.length;
        const optText = text.slice(cur.contentStart, nextStart).trim();
        const isUnderlined = spanHasUnderline(para, cur.start, nextStart);
        results.push({
          idx: 'ABCD'.indexOf(cur.letter),
          text: optText,
          underlined: isUnderlined
        });
      }
      return results;
    }

    paragraphs.forEach((p) => {
      const t = p.text;
      const norm = stripAccents(t);

      // Phát hiện chuyển phần
      if (/^phan\s*(i|1)\b/.test(norm) || (norm.includes('phan') && norm.includes('nhieu phuong an'))) {
        flushQuestion();
        currentPart = 1;
        return;
      }
      if (/^phan\s*(ii|2)\b/.test(norm) || (norm.includes('phan') && norm.includes('dung') && norm.includes('sai'))) {
        flushQuestion();
        currentPart = 2;
        return;
      }
      if (/^phan\s*(iii|3)\b/.test(norm) || (norm.includes('phan') && norm.includes('tra loi ngan'))) {
        flushQuestion();
        currentPart = 3;
        return;
      }

      // Phát hiện câu mới: "Câu 1.", "Câu 1:", "Bài 1:"
      const qMatch = t.match(/^(?:Câu|Cau)\s*(\d+)\s*[:.\-–]?\s*(.*)$/i);
      if (qMatch) {
        flushQuestion();
        curQ = {
          part: currentPart,
          num: parseInt(qMatch[1], 10),
          stem: qMatch[2] || '',
          context: '',
          options: [],
          answer: -1,
          hasDetectedUnderline: false,
          statements: [],
          shortAnswer: ''
        };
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

      if (!curQ) return;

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
          curQ.stem += (curQ.stem ? ' ' : '') + t;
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
          curQ.context += (curQ.context ? '\n' : '') + t;
        }
      } else if (curQ.part === 3) {
        const ansMatch = t.match(/(?:Đáp\s*án|Đáp\s*số|Dap\s*an|Dap\s*so|DA)\s*[:=]\s*([^\s;]+)/i);
        if (ansMatch) {
          curQ.shortAnswer = ansMatch[1].trim();
          const remain = t.replace(ansMatch[0], '').trim();
          if (remain) curQ.stem += (curQ.stem ? ' ' : '') + remain;
        } else {
          curQ.stem += (curQ.stem ? ' ' : '') + t;
        }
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

  return {
    readDocxFile,
    parseTheoryFromParagraphs,
    parseTheoryFromPlainText,
    parseExamFromParagraphs,
    downloadSampleExamDocx,
    downloadSampleTheoryDocx
  };
})();
