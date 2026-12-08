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

  // ==================== 4. PARSER NGÂN HÀNG CÂU HỎI RIÊNG TỪNG DẠNG & MA TRẬN ĐỀ ====================
  function paragraphsFromPlainText(rawText) {
    return String(rawText || '')
      .split(/\r?\n/)
      .map((line) => line.replace(/\u00A0/g, ' ').trim())
      .filter(Boolean)
      .map((t) => ({
        text: t,
        rawText: t,
        style: '',
        ilvl: -1,
        runs: [{ text: t, start: 0, end: t.length, bold: false, underline: false }],
        hasUnderline: false,
        isAllBold: false
      }));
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

    const flush = () => {
      if (!cur) return;
      if (cur.stem && cur.options.filter(Boolean).length >= 2) {
        while (cur.options.length < 4) cur.options.push('(Đang cập nhật)');
        items.push({
          id: `${batchId}-${items.length + 1}`,
          batchId,
          grade,
          topic,
          level: cur.level || defaultLevel,
          stem: cur.stem.trim(),
          options: cur.options.slice(0, 4).map((o) => String(o || '').trim()),
          answer: cur.answer >= 0 && cur.answer <= 3 ? cur.answer : 0,
          explanation: cur.explanation || 'Đáp án chuẩn theo bộ câu hỏi giáo viên tải lên.',
          source: 'teacher_bank'
        });
      }
      cur = null;
    };

    (paragraphs || []).forEach((p) => {
      const t = (p.text || '').trim();
      if (!t) return;
      const qMatch = t.match(/^(?:Câu|Cau|Bài|Bai)?\s*(\d+)\s*[\.\:\)]\s*(.*)$/i);
      const isOptLine = /^(\*?\s*[A-Da-d])\s*[\.\)]\s+/.test(t);
      if (qMatch && !isOptLine && !/^Đáp\s*án/i.test(t) && !/^Lời\s*giải/i.test(t)) {
        flush();
        const lv = detectLevelTag(qMatch[2] || '', defaultLevel);
        cur = { stem: lv.clean, options: [], answer: 0, level: lv.level, explanation: '' };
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
      if (!cur) return;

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
        const lv2 = detectLevelTag(t, cur.level);
        cur.level = lv2.level;
        cur.stem += (cur.stem ? ' ' : '') + lv2.clean;
      }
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

    const flush = () => {
      if (!cur) return;
      if (cur.statements.length >= 2) {
        const keys = ['a', 'b', 'c', 'd'];
        while (cur.statements.length < 4) {
          cur.statements.push({ key: keys[cur.statements.length], text: '(Đang cập nhật)', answer: false, explain: '' });
        }
        items.push({
          id: `${batchId}-${items.length + 1}`,
          batchId,
          grade,
          topic,
          level: cur.level || defaultLevel,
          title: cur.title || `Câu ${items.length + 1}. ${topic}`,
          context: cur.context || cur.title || 'Đọc thông tin sau và chọn Đúng / Sai cho mỗi ý:',
          statements: cur.statements.slice(0, 4),
          source: 'teacher_bank'
        });
      }
      cur = null;
    };

    (paragraphs || []).forEach((p) => {
      const t = (p.text || '').trim();
      if (!t) return;
      const qMatch = t.match(/^(?:Câu|Cau)\s*(\d+)\s*[\.\:\)]\s*(.*)$/i);
      if (qMatch) {
        flush();
        const lv = detectLevelTag(qMatch[2] || '', defaultLevel);
        cur = {
          title: lv.clean || `Câu ${qMatch[1]}`,
          context: lv.clean || '',
          level: lv.level,
          statements: []
        };
        return;
      }
      if (!cur) return;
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
        cur.context += (cur.context ? '\n' : '') + t;
      }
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

    const flush = () => {
      if (!cur) return;
      if (cur.stem) {
        const rawAns = String(cur.shortAnswer || '0').trim().replace(/\s+/g, '').slice(0, 4);
        const num = parseFloat(rawAns.replace(',', '.'));
        const disp = rawAns.replace('.', ',');
        const dotForm = rawAns.replace(',', '.');
        items.push({
          id: `${batchId}-${items.length + 1}`,
          batchId,
          grade,
          topic,
          category,
          level: cur.level || defaultLevel,
          stem: cur.stem.trim(),
          placeholder: 'Tối đa 4 kí tự (VD: 1,2)',
          unit: '',
          numericAnswer: Number.isFinite(num) ? num : null,
          tolerance: 0.05,
          acceptedText: [disp, dotForm, rawAns],
          displayAnswer: disp,
          steps: [cur.explanation || `Đáp án chuẩn ngân hàng giáo viên: ${disp} (tối đa 4 kí tự).`],
          source: 'teacher_bank'
        });
      }
      cur = null;
    };

    (paragraphs || []).forEach((p) => {
      const t = (p.text || '').trim();
      if (!t) return;
      const qMatch = t.match(/^(?:Câu|Cau|Bài|Bai)\s*(\d+)\s*[\.\:\)]\s*(.*)$/i);
      if (qMatch) {
        flush();
        const lv = detectLevelTag(qMatch[2] || '', defaultLevel);
        cur = { stem: lv.clean, shortAnswer: '', explanation: '', level: lv.level };
        const inlineAns = cur.stem.match(/(?:Đáp\s*án|Đáp\s*số|Dap\s*an|Dap\s*so|DA)\s*[:=]\s*([^\s;]+)/i);
        if (inlineAns) {
          cur.shortAnswer = inlineAns[1].trim();
          cur.stem = cur.stem.replace(inlineAns[0], '').trim();
        }
        return;
      }
      if (!cur) return;
      const ansMatch = t.match(/(?:Đáp\s*án|Đáp\s*số|Dap\s*an|Dap\s*so|DA)\s*[:=]\s*([^\s;]+)/i);
      if (ansMatch) {
        cur.shortAnswer = ansMatch[1].trim();
        const remain = t.replace(ansMatch[0], '').trim();
        if (remain) cur.stem += (cur.stem ? ' ' : '') + remain;
        return;
      }
      const expMatch = t.match(/^(?:Lời\s*giải|Giải\s*thích|HD|Hướng\s*dẫn)\s*[:\-]\s*(.+)$/i);
      if (expMatch) {
        cur.explanation = expMatch[1].trim();
        return;
      }
      cur.stem += (cur.stem ? ' ' : '') + t;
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

  async function exportExamToDocx(examObj) {
    const p = [];
    const title = (examObj && examObj.title) || 'ĐỀ KIỂM TRA ĐỊA LÍ THPT';
    const letters = ['A', 'B', 'C', 'D'];
    p.push(xmlPara(xmlRun(title.toUpperCase(), { bold: true, size: 28 })));
    p.push(xmlPara(xmlRun('Môn: Địa lí THPT · Thời gian làm bài: 35–50 phút (Đáp án đúng được gạch chân)', { bold: true })));

    const p1 = (examObj && examObj.part1) || [];
    const p2 = (examObj && examObj.part2) || [];
    const p3 = (examObj && examObj.part3) || [];

    if (p1.length) {
      p.push(xmlPara(xmlRun(`PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (${p1.length} câu)`, { bold: true })));
      p1.forEach((q, idx) => {
        p.push(xmlPara(xmlRun(`Câu ${idx + 1}: ${q.stem}`, { bold: true })));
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
        (q.statements || []).forEach((s) => {
          p.push(xmlPara(xmlRun(`${s.key}) ${s.text}`, { underline: Boolean(s.answer) })));
        });
      });
    }
    if (p3.length) {
      p.push(xmlPara(xmlRun(`PHẦN III. Câu trắc nghiệm trả lời ngắn (${p3.length} câu)`, { bold: true })));
      p3.forEach((q, idx) => {
        p.push(xmlPara(xmlRun(`Câu ${idx + 1}: ${q.stem}`, { bold: true })));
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
