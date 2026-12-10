/**
 * GEO MASTER 2027 (V2.0) — Core Business Engine & Supabase Adapter
 * Implements:
 *  - Exact hundredths grading (T04: 5.85/10 exact) & strict SA normalization (T05: 12,5 == 12.5)
 *  - Auto-save drafts, server-aligned timer, frozen exam versions & idempotent submit (T06, T07, T08)
 *  - Valid-task-only attendance, XP ledger with unique event_key & 100 XP/day cap (T09, T10)
 *  - Class competition 40% attendance + 40% on-time + 20% avg score
 *  - Spaced-repetition Mistake Book (1-3-7 days), Favorites, Personal Target Score
 *  - Excel import row-level validator + error export (T03), Class Transfer with history (T11)
 *  - Early Warnings (1/3/5/7 days & 3x < 5.0), Reminder Dedup (T12), Audit Logs
 *  - Supabase REST/RPC adapter when GEO_V2_CONFIG is populated
 */
window.GeoV2Core = (function () {
  const DRAFT_STORAGE_KEY = 'geomaster_v2_active_drafts';

  // ==================== 1. TIMEZONE (Asia/Ho_Chi_Minh) ====================
  function getVietnamDate(dateInput = new Date()) {
    try {
      const dt = dateInput instanceof Date ? dateInput : new Date(dateInput);
      const fmt = new Intl.DateTimeFormat('en-CA', {
        timeZone: 'Asia/Ho_Chi_Minh',
        year: 'numeric',
        month: '2-digit',
        day: '2-digit'
      });
      return fmt.format(dt); // YYYY-MM-DD
    } catch (e) {
      const d = new Date(Date.now() + 7 * 3600 * 1000);
      return d.toISOString().slice(0, 10);
    }
  }

  function getVietnamTimeStr(dateInput = new Date()) {
    try {
      const dt = dateInput instanceof Date ? dateInput : new Date(dateInput);
      return new Intl.DateTimeFormat('vi-VN', {
        timeZone: 'Asia/Ho_Chi_Minh',
        hour: '2-digit',
        minute: '2-digit',
        second: '2-digit',
        hour12: false
      }).format(dt);
    } catch (e) {
      return new Date().toTimeString().slice(0, 8);
    }
  }

  function addDaysIso(isoDate, deltaDays) {
    const d = new Date(isoDate + 'T00:00:00+07:00');
    d.setUTCDate(d.getUTCDate() + Number(deltaDays || 0));
    return getVietnamDate(d);
  }

  function daysBetweenIso(isoFrom, isoTo) {
    if (!isoFrom || !isoTo) return 0;
    const a = new Date(isoFrom + 'T00:00:00+07:00').getTime();
    const b = new Date(isoTo + 'T00:00:00+07:00').getTime();
    return Math.round((b - a) / (24 * 3600 * 1000));
  }

  // ==================== 2. EXACT GRADING ENGINE (T04 & T05) ====================
  function tfScoreCents(correctCount) {
    const map = { 0: 0, 1: 10, 2: 25, 3: 50, 4: 100 };
    return map[Number(correctCount)] || 0;
  }

  function normalizeShortAnswer(raw) {
    if (raw === null || raw === undefined) return { valid: false, normalized: '', numeric: null };
    const trimmed = String(raw).trim().replace(/\s+/g, '');
    if (!trimmed) return { valid: false, normalized: '', numeric: null };
    // Reject ambiguous thousand separators like 1,234.5 or 1.234,5
    if (/^[+-]?\d{1,3}([.,]\d{3})+[.,]\d+$/.test(trimmed)) {
      return { valid: false, normalized: trimmed, numeric: null, reason: 'ambiguous_separator' };
    }
    // Reject multiple dots or multiple commas
    const dotCount = (trimmed.match(/\./g) || []).length;
    const commaCount = (trimmed.match(/,/g) || []).length;
    if (dotCount + commaCount > 1) {
      return { valid: false, normalized: trimmed, numeric: null, reason: 'multiple_separators' };
    }
    const normalized = trimmed.replace(',', '.');
    const numeric = /^[+-]?\d+(\.\d+)?$/.test(normalized) ? Number(normalized) : null;
    return { valid: true, normalized, numeric };
  }

  function checkShortAnswerV2(question, rawInput) {
    const parsed = normalizeShortAnswer(rawInput);
    if (!parsed.valid) return false;

    const targetNum =
      question.numericAnswer !== null && question.numericAnswer !== undefined && question.numericAnswer !== ''
        ? Number(question.numericAnswer)
        : null;

    if (targetNum !== null && !Number.isNaN(targetNum) && parsed.numeric !== null) {
      const tol = typeof question.tolerance === 'number' ? question.tolerance : 0.0001;
      if (Math.abs(parsed.numeric - targetNum) <= tol) return true;
    }

    const accepted = Array.isArray(question.acceptedText) ? question.acceptedText : [];
    const normLower = parsed.normalized.toLowerCase();
    for (let i = 0; i < accepted.length; i++) {
      const acc = normalizeShortAnswer(accepted[i]);
      if (acc.valid && acc.normalized.toLowerCase() === normLower) return true;
    }
    return false;
  }

  function gradeFullExamV2({ mcqList = [], tfList = [], saList = [], mcqAnswers = {}, tfAnswers = {}, saAnswers = {} }) {
    let p1Cents = 0;
    let p1Right = 0;
    const wrongItems = [];

    mcqList.forEach((q) => {
      const chosen = mcqAnswers[q.id];
      if (chosen !== undefined && Number(chosen) === Number(q.answer)) {
        p1Cents += 25;
        p1Right++;
      } else {
        wrongItems.push({
          id: q.id,
          qType: 'mcq',
          grade: q.grade || '12',
          topic: q.topic || 'Địa lí',
          stem: q.stem,
          options: q.options || [],
          answer: q.answer,
          explanation: q.explanation || ''
        });
      }
    });

    let p2Cents = 0;
    let p2FullRight = 0;
    tfList.forEach((q) => {
      const ansObj = tfAnswers[q.id] || {};
      let okCount = 0;
      (q.statements || []).forEach((s) => {
        if (ansObj[s.key] !== undefined && Boolean(ansObj[s.key]) === Boolean(s.answer)) {
          okCount++;
        }
      });
      p2Cents += tfScoreCents(okCount);
      if (okCount === 4) p2FullRight++;
      else {
        wrongItems.push({
          id: q.id,
          qType: 'true_false',
          type: 'dung-sai',
          grade: q.grade || '12',
          topic: q.topic || 'Đúng / Sai',
          stem: q.title || q.stem || 'Câu hỏi Đúng / Sai',
          context: q.context || '',
          statements: q.statements || [],
          explanation: (q.statements || []).map((s) => `${s.key}) ${s.answer ? 'Đúng' : 'Sai'}: ${s.explain || ''}`).join(' | ')
        });
      }
    });

    let p3Cents = 0;
    let p3Right = 0;
    saList.forEach((q) => {
      const val = saAnswers[q.id];
      if (checkShortAnswerV2(q, val)) {
        p3Cents += 25;
        p3Right++;
      } else {
        wrongItems.push({
          id: q.id,
          qType: 'short_answer',
          type: 'tra-loi-ngan',
          grade: q.grade || '12',
          topic: q.topic || q.category || 'Trả lời ngắn',
          stem: q.stem,
          numericAnswer: q.numericAnswer ?? null,
          studentAnswer: val || '',
          displayAnswer: q.displayAnswer || (q.numericAnswer !== null ? String(q.numericAnswer).replace('.', ',') : ''),
          explanation: (q.steps || []).join(' → ')
        });
      }
    });

    const totalCents = Math.min(1000, p1Cents + p2Cents + p3Cents);
    return {
      scoreCents: totalCents,
      scoreOn10: Number((totalCents / 100).toFixed(2)),
      part1: Number((p1Cents / 100).toFixed(2)),
      part2: Number((p2Cents / 100).toFixed(2)),
      part3: Number((p3Cents / 100).toFixed(2)),
      p1Right,
      p2FullRight,
      p3Right,
      totalRight: p1Right + p2FullRight + p3Right,
      totalCount: mcqList.length + tfList.length + saList.length,
      wrongItems
    };
  }

  // ==================== 3. DRAFT AUTO-SAVE, FROZEN VERSION & IDEMPOTENT SUBMIT (T06, T07, T08) ====================
  function readAllDrafts() {
    try {
      const raw = localStorage.getItem(DRAFT_STORAGE_KEY);
      return raw ? JSON.parse(raw) : {};
    } catch (e) {
      return {};
    }
  }

  function writeAllDrafts(map) {
    try {
      localStorage.setItem(DRAFT_STORAGE_KEY, JSON.stringify(map));
    } catch (e) {}
  }

  function draftStorageId(studentId, examKey) {
    return `${studentId || 'anon'}::${examKey || 'default'}`;
  }

  function getActiveDraft(studentId, examKey) {
    const all = readAllDrafts();
    return all[draftStorageId(studentId, examKey)] || null;
  }

  function startOrResumeDraft({ studentId, examKey, examVersion = 1, durationSec = 2100, frozenSnapshot = null, nowMs = Date.now() }) {
    const key = draftStorageId(studentId, examKey);
    const all = readAllDrafts();
    const existing = all[key];
    if (existing && !existing.submitted) {
      const rem = Math.max(0, Math.floor((existing.deadlineMs - nowMs) / 1000));
      return { ...existing, remainingSec: rem, resumed: true };
    }
    const attemptId = 'att-' + nowMs + '-' + Math.floor(Math.random() * 100000);
    const created = {
      attemptId,
      studentId,
      examKey,
      examVersion,
      frozenSnapshot,
      startedAtMs: nowMs,
      deadlineMs: nowMs + durationSec * 1000,
      mcqAnswers: {},
      mockTfAnswers: {},
      mockSaAnswers: {},
      submitted: false,
      submittedResult: null,
      savedAtMs: nowMs
    };
    all[key] = created;
    writeAllDrafts(all);
    return { ...created, remainingSec: durationSec, resumed: false };
  }

  function saveDraftAnswers(studentId, examKey, { mcqAnswers, mockTfAnswers, mockSaAnswers }, nowMs = Date.now()) {
    const key = draftStorageId(studentId, examKey);
    const all = readAllDrafts();
    const cur = all[key];
    if (!cur || cur.submitted) return null;
    // Do not accept answer changes after deadline + 5s grace (T07)
    if (nowMs > cur.deadlineMs + 5000) return { expired: true, draft: cur };
    cur.mcqAnswers = Object.assign({}, mcqAnswers || {});
    cur.mockTfAnswers = JSON.parse(JSON.stringify(mockTfAnswers || {}));
    cur.mockSaAnswers = Object.assign({}, mockSaAnswers || {});
    cur.savedAtMs = nowMs;
    all[key] = cur;
    writeAllDrafts(all);
    return { expired: false, savedAtMs: nowMs, draft: cur };
  }

  function finalizeDraftIdempotent(studentId, examKey, attemptId, resultPayload) {
    const key = draftStorageId(studentId, examKey);
    const all = readAllDrafts();
    const cur = all[key];
    if (cur && cur.attemptId === attemptId && cur.submitted) {
      return { idempotentReplay: true, result: cur.submittedResult };
    }
    if (cur && cur.attemptId === attemptId) {
      cur.submitted = true;
      cur.submittedResult = resultPayload;
      cur.submittedAtMs = Date.now();
      all[key] = cur;
      writeAllDrafts(all);
    }
    return { idempotentReplay: false, result: resultPayload };
  }

  function clearDraft(studentId, examKey) {
    const key = draftStorageId(studentId, examKey);
    const all = readAllDrafts();
    delete all[key];
    writeAllDrafts(all);
  }

  // ==================== 4. STRICT ATTENDANCE & XP LEDGER (T09 & T10) ====================
  const XP_REWARD_TABLE = [
    { key: 'attendance', label: 'Hoàn thành điểm danh học tập', xp: 5, limit: '1 lần / ngày (khi hoàn thành ≥ 1 nhiệm vụ)', bypassCap: false },
    { key: 'theory_check', label: 'Hoàn thành một bài lý thuyết kèm kiểm tra', xp: 10, limit: '1 lần / bài học', bypassCap: false },
    { key: 'practice', label: 'Hoàn thành bài luyện tập', xp: 20, limit: '1 lần / bài luyện', bypassCap: false },
    { key: 'score_8_plus', label: 'Đạt từ 8 điểm trở lên', xp: 10, limit: '1 lần / mã đề hoặc bài', bypassCap: false },
    { key: 'score_10', label: 'Đạt 10 điểm', xp: 20, limit: '1 lần / mã đề hoặc bài', bypassCap: false },
    { key: 'on_time', label: 'Hoàn thành bài tập đúng hạn', xp: 10, limit: '1 lần / bài giáo viên giao', bypassCap: false },
    { key: 'mock_exam', label: 'Hoàn thành một đề thi thử', xp: 30, limit: '1 lần / đề thi thử', bypassCap: false },
    { key: 'mistake_fix', label: 'Sửa lại toàn bộ câu trả lời sai', xp: 15, limit: '1 lần / câu nắm vững (2 lần đúng)', bypassCap: false },
    { key: 'streak_7', label: 'Duy trì chuỗi học 7 ngày', xp: 50, limit: 'Ngoài trần XP ngày · 1 lần / mốc', bypassCap: true },
    { key: 'streak_30', label: 'Duy trì chuỗi học 30 ngày', xp: 200, limit: 'Ngoài trần XP ngày · 1 lần / mốc', bypassCap: true }
  ];

  const XP_SOURCE_LABELS = {
    attendance: 'Hoàn thành điểm danh học tập',
    theory_check: 'Hoàn thành bài lý thuyết kèm kiểm tra',
    practice: 'Hoàn thành bài luyện tập',
    score_8_plus: 'Đạt từ 8 điểm trở lên',
    score_10: 'Đạt 10 điểm',
    high_score: 'Đạt điểm cao (≥ 8 điểm)',
    on_time: 'Hoàn thành bài tập đúng hạn',
    mock_exam: 'Hoàn thành một đề thi thử',
    mistake_fix: 'Sửa lại câu trả lời sai',
    streak_7: 'Duy trì chuỗi học 7 ngày',
    streak_30: 'Duy trì chuỗi học 30 ngày',
    streak_milestone: 'Thưởng mốc chuỗi học'
  };

  const XP_RANK_TIERS = [
    { id: 'tan_binh', name: 'Tân binh Địa lí', rangeLabel: '0–199 XP', minXp: 0, maxXp: 199, tone: 'slate', color: '#64748b', bg: '#e2e8f0', border: '#cbd5e1' },
    { id: 'nha_tham_hiem', name: 'Nhà thám hiểm', rangeLabel: '200–499 XP', minXp: 200, maxXp: 499, tone: 'green', color: '#16a34a', bg: '#dcfce7', border: '#86efac' },
    { id: 'chuyen_gia_ban_do', name: 'Chuyên gia bản đồ', rangeLabel: '500–999 XP', minXp: 500, maxXp: 999, tone: 'blue', color: '#2563eb', bg: '#dbeafe', border: '#93c5fd' },
    { id: 'bac_thay_so_lieu', name: 'Bậc thầy số liệu', rangeLabel: '1.000–1.999 XP', minXp: 1000, maxXp: 1999, tone: 'purple', color: '#7c3aed', bg: '#ede9fe', border: '#c4b5fd' },
    { id: 'chien_binh_dia_li', name: 'Chiến binh Địa lí', rangeLabel: '2.000–3.999 XP', minXp: 2000, maxXp: 3999, tone: 'orange', color: '#ea580c', bg: '#ffedd5', border: '#fdba74' },
    { id: 'geo_master', name: 'GEO MASTER', rangeLabel: 'Từ 4.000 XP', minXp: 4000, maxXp: Infinity, tone: 'gold', color: '#b45309', bg: '#fef3c7', border: '#fcd34d' }
  ];

  function getStudentRank(totalXp) {
    const xp = Math.max(0, Math.round(Number(totalXp) || 0));
    let idx = 0;
    for (let i = 0; i < XP_RANK_TIERS.length; i++) {
      if (xp >= XP_RANK_TIERS[i].minXp) idx = i;
    }
    const current = XP_RANK_TIERS[idx];
    const next = XP_RANK_TIERS[idx + 1] || null;
    const xpToNext = next ? Math.max(0, next.minXp - xp) : 0;
    const progressPct = next
      ? Math.min(100, Math.max(0, Math.round(((xp - current.minXp) / Math.max(1, next.minXp - current.minXp)) * 100)))
      : 100;
    return { xp, current, next, xpToNext, progressPct, index: idx };
  }

  function ensureV2State(state) {
    if (!Array.isArray(state.xpLedger)) state.xpLedger = [];
    if (!Array.isArray(state.validAttendance)) state.validAttendance = []; // [{ studentId, date, source }]
    if (!Array.isArray(state.excusedAbsences)) state.excusedAbsences = []; // [{ studentId, date, reason }]
    if (!state.mistakeBook || typeof state.mistakeBook !== 'object') state.mistakeBook = {};
    if (!state.favoriteQuestions || typeof state.favoriteQuestions !== 'object') state.favoriteQuestions = {};
    if (!state.studentGoals || typeof state.studentGoals !== 'object') state.studentGoals = {};
    if (!state.studentSurveys || typeof state.studentSurveys !== 'object') state.studentSurveys = {};
    if (!Array.isArray(state.questionReports)) state.questionReports = [];
    if (!Array.isArray(state.arenaMatches)) state.arenaMatches = [];
    if (!state.daily10Done || typeof state.daily10Done !== 'object') state.daily10Done = {};
    if (!Array.isArray(state.auditLogs)) state.auditLogs = [];
    if (!state.alertDispositions || typeof state.alertDispositions !== 'object') state.alertDispositions = {};
    if (!Array.isArray(state.reminderDedupKeys)) state.reminderDedupKeys = [];
    if (!state.contentApprovals || typeof state.contentApprovals !== 'object') state.contentApprovals = {};
    if (!state.v2Settings || typeof state.v2Settings !== 'object') {
      state.v2Settings = {
        examDurationMinutes: (window.GEO_V2_CONFIG && window.GEO_V2_CONFIG.DEFAULT_EXAM_MINUTES) || 35,
        dailyXpCap: (window.GEO_V2_CONFIG && window.GEO_V2_CONFIG.DAILY_XP_CAP) || 100,
        examTargetDate: '2027-06-26'
      };
    } else if (!state.v2Settings.examTargetDate) {
      state.v2Settings.examTargetDate = '2027-06-26';
    }
    return state;
  }

  function toggleFavoriteQuestion(state, studentId, qInput) {
    ensureV2State(state);
    const qId = typeof qInput === 'string' ? qInput : qInput && qInput.id;
    if (!studentId || !qId) return { saved: false, list: [] };
    if (!Array.isArray(state.favoriteQuestions[studentId])) state.favoriteQuestions[studentId] = [];
    const list = state.favoriteQuestions[studentId];
    const idx = list.findIndex((x) => (typeof x === 'string' ? x : x && x.id) === qId);
    if (idx >= 0) {
      list.splice(idx, 1);
      return { saved: false, list };
    }
    const qObj = typeof qInput === 'object' && qInput ? qInput : { id: qId };
    list.unshift({
      id: qId,
      grade: qObj.grade || '12',
      topic: qObj.topic || 'Địa lí THPT',
      stem: qObj.stem || '',
      options: qObj.options || [],
      answer: qObj.answer,
      explanation: qObj.explanation || '',
      savedAt: getVietnamDate()
    });
    return { saved: true, list };
  }

  function submitQuestionReport(state, { studentId, studentName, className, questionId, stem, prompt, reason, note }) {
    ensureV2State(state);
    const qText = String(prompt || stem || '').slice(0, 180);
    const entry = {
      id: 'qr-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
      studentId: studentId || '',
      studentName: studentName || 'Học sinh',
      className: className || '',
      questionId: questionId || '',
      stem: qText,
      prompt: qText,
      reason: reason || 'Đề chưa rõ',
      note: String(note || '').trim(),
      status: 'open',
      date: getVietnamDate(),
      time: getVietnamTimeStr()
    };
    state.questionReports.unshift(entry);
    if (state.questionReports.length > 300) state.questionReports = state.questionReports.slice(0, 300);
    return entry;
  }

  function resolveQuestionReport(state, reportId) {
    ensureV2State(state);
    const item = state.questionReports.find((r) => r.id === reportId);
    if (!item) return false;
    item.status = 'resolved';
    item.resolvedAt = getVietnamDate();
    appendAuditLog(state, 'Giáo viên', 'RESOLVE_QUESTION_REPORT', `Đã xử lí phản hồi lỗi câu hỏi ${item.questionId} (${item.reason})`);
    return true;
  }

  function pickDaily10Questions(allMcq, dateIso = null) {
    const list = Array.isArray(allMcq) ? [...allMcq] : [];
    if (list.length <= 10) return list;
    const seedStr = String(dateIso || getVietnamDate());
    let seed = 0;
    for (let i = 0; i < seedStr.length; i++) seed = (seed * 31 + seedStr.charCodeAt(i)) >>> 0;
    const rng = () => {
      seed = (seed * 1664525 + 1013904223) >>> 0;
      return seed / 4294967296;
    };
    for (let i = list.length - 1; i > 0; i--) {
      const j = Math.floor(rng() * (i + 1));
      [list[i], list[j]] = [list[j], list[i]];
    }
    return list.slice(0, 10);
  }

  function buildPersonalizedStudyPlan(goal = 8, dailyMinutes = 30, weakArea = 'Đúng – Sai') {
    const g = Number(goal || 8);
    const mins = Number(dailyMinutes || 30);
    const tier =
      g >= 9
        ? { badge: 'Lộ trình Thủ khoa (9–10đ)', focus: 'Nắm tuyệt đối 18 câu TN, ăn trọn 4/4 ý Đúng – Sai và không mất điểm tính toán 4 ô.' }
        : g >= 8
        ? { badge: 'Lộ trình Khá Giỏi (8+ điểm)', focus: 'Vững lý thuyết Địa 12, thành thạo Atlat + 14 công thức tính toán và luyện đề chuẩn 35 phút.' }
        : g >= 7
        ? { badge: 'Lộ trình Vững vàng (7+ điểm)', focus: 'Củng cố kiến thức trọng tâm Địa 12, đọc chuẩn Atlat 2025 và ăn chắc 3/4 ý Đúng – Sai.' }
        : { badge: 'Lộ trình Chắc gốc (5–6đ)', focus: 'Học chắc từ khóa trọng tâm trong Kho kiến thức, đọc Atlat trực tiếp và làm đúng nhóm câu Nhận biết – Thông hiểu.' };

    return {
      badge: tier.badge,
      focus: tier.focus,
      steps: [
        `⏱️ Mỗi ngày dành ${mins} phút: làm trọn bộ "Mỗi ngày 10 câu Địa lí" để giữ chuỗi chuyên cần.`,
        `🎯 Ưu tiên khắc phục điểm yếu (${weakArea}): luyện tối thiểu 1 lượt/ngày và lưu câu sai vào Sổ tay 1–3–7 ngày.`,
        `📘 Cuối ngày ôn nhanh từ khóa trọng tâm và ghi chú bài học trong mục Lý thuyết Địa lí 10 · 11 · 12.`,
        `📝 Cuối tuần bấm giờ làm 1 Đề thi thử 18–4–6 trọn bộ và xem Báo cáo cá nhân.`
      ]
    };
  }

  function recordQualifyingAttendance(state, studentId, qualifyingSource, dateOverride = null) {
    ensureV2State(state);
    if (!studentId || !qualifyingSource || qualifyingSource === 'bare_login') {
      return { recorded: false, xpGranted: 0 };
    }
    const today = dateOverride || getVietnamDate();
    const exists = state.validAttendance.some((a) => a.studentId === studentId && a.date === today);
    if (exists) {
      return { recorded: false, alreadyCounted: true, xpGranted: 0 };
    }
    state.validAttendance.unshift({
      studentId,
      date: today,
      source: qualifyingSource,
      recordedAt: getVietnamTimeStr()
    });
    const stu = (state.students || []).find((s) => s.id === studentId);
    if (stu) {
      if (!Array.isArray(stu.attendanceDates)) stu.attendanceDates = [];
      if (!stu.attendanceDates.includes(today)) stu.attendanceDates.unshift(today);
    }
    const xpRes = grantXpEvent(state, {
      studentId,
      eventKey: `att:${studentId}:${today}`,
      sourceType: 'attendance',
      amount: 5,
      bypassCap: false,
      dateOverride: today
    });
    return { recorded: true, alreadyCounted: false, xpGranted: xpRes.granted };
  }

  function grantXpEvent(state, { studentId, eventKey, sourceType, amount, bypassCap = false, dateOverride = null, meta = {} }) {
    ensureV2State(state);
    if (!studentId || !eventKey || amount <= 0) return { granted: 0, duplicate: false };
    if (state.xpLedger.some((x) => x.eventKey === eventKey)) {
      return { granted: 0, duplicate: true };
    }
    const today = dateOverride || getVietnamDate();
    const cap = Number((state.v2Settings && state.v2Settings.dailyXpCap) || 100);
    let granted = Math.round(Number(amount));

    if (!bypassCap) {
      const usedToday = state.xpLedger
        .filter((x) => x.studentId === studentId && x.studyDate === today && !x.bypassCap)
        .reduce((sum, x) => sum + (Number(x.xpAmount) || 0), 0);
      granted = Math.min(granted, Math.max(0, cap - usedToday));
    }

    if (granted > 0) {
      state.xpLedger.unshift({
        id: 'xp-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
        studentId,
        eventKey,
        sourceType,
        xpAmount: granted,
        bypassCap: Boolean(bypassCap),
        studyDate: today,
        time: getVietnamTimeStr(),
        meta
      });
      if (state.xpLedger.length > 2000) state.xpLedger = state.xpLedger.slice(0, 2000);
    }
    return { granted, duplicate: false, capped: !bypassCap && granted < amount };
  }

  function getStudentXpSummary(state, studentId, dateOverride = null) {
    ensureV2State(state);
    const today = dateOverride || getVietnamDate();
    const cap = Number((state.v2Settings && state.v2Settings.dailyXpCap) || 100);
    const rows = state.xpLedger.filter((x) => x.studentId === studentId);
    const todayNormal = rows
      .filter((x) => x.studyDate === today && !x.bypassCap)
      .reduce((a, b) => a + b.xpAmount, 0);
    const totalXp = rows.reduce((a, b) => a + b.xpAmount, 0);
    return { todayNormal, cap, totalXp, entries: rows.slice(0, 25) };
  }

  // Class Competition Formula: 40% attendance rate + 40% on-time assignment completion + 20% avg common exam scaled to 100
  function calcClassCompetition(state) {
    ensureV2State(state);
    const today = getVietnamDate();
    const classes = (state.classes || []).filter(Boolean);
    const assignments = state.assignments || [];
    const examLogs = state.examLogs || [];

    return classes
      .map((cls) => {
        const members = (state.students || []).filter((s) => s.className === cls);
        const denom = members.length;
        if (!denom) {
          return { className: cls, memberCount: 0, attendanceRate: 0, onTimeRate: 0, avgScore10: 0, totalIndex: 0, insufficientData: true };
        }
        const attendedToday = members.filter(
          (s) =>
            state.validAttendance.some((a) => a.studentId === s.id && a.date === today) ||
            (s.attendanceDates || []).includes(today)
        ).length;
        const attendanceRate = (attendedToday / denom) * 100;

        const clsAssigns = assignments.filter((a) => a.className === 'Tất cả' || a.className === cls);
        let onTimeRate = 0;
        if (clsAssigns.length) {
          let totalSlots = clsAssigns.length * denom;
          let doneSlots = 0;
          clsAssigns.forEach((a) => {
            members.forEach((m) => {
              if ((a.completedBy || []).includes(m.id)) doneSlots++;
            });
          });
          onTimeRate = totalSlots ? (doneSlots / totalSlots) * 100 : 0;
        }

        const memberIds = new Set(members.map((m) => m.id));
        const clsScores = examLogs.filter((lg) => memberIds.has(lg.studentId)).map((lg) => Number(lg.score) || 0);
        const avgScore10 = clsScores.length ? clsScores.reduce((a, b) => a + b, 0) / clsScores.length : 0;
        const totalIndex = Number((0.4 * attendanceRate + 0.4 * onTimeRate + 0.2 * (avgScore10 * 10)).toFixed(1));

        return {
          className: cls,
          memberCount: denom,
          attendedToday,
          attendanceRate: Math.round(attendanceRate),
          onTimeRate: Math.round(onTimeRate),
          avgScore10: Number(avgScore10.toFixed(2)),
          sampleExams: clsScores.length,
          totalIndex,
          insufficientData: clsScores.length === 0 && attendedToday === 0
        };
      })
      .sort((a, b) => b.totalIndex - a.totalIndex);
  }

  // ==================== 4B. 6 HẠNG MỤC VINH DANH ĐA CHIỀU (TUẦN / THÁNG) ====================
  function computeHonorAwards(state, opts = {}) {
    ensureV2State(state);
    const period = opts.period === 'month' ? 'month' : 'week';
    const classFilter = opts.classFilter && opts.classFilter !== 'ALL' ? opts.classFilter : 'ALL';
    const allStudents = (state.students || []).filter((s) => classFilter === 'ALL' || s.className === classFilter);
    const examLogs = state.examLogs || [];
    const mistakeBook = state.mistakeBook || {};
    const theoryLogs = state.theoryLogs || [];

    const calcSimpleStreak = (dates) => {
      if (!Array.isArray(dates) || !dates.length) return 0;
      const set = new Set(dates);
      let s = 0;
      const base = getVietnamDate();
      for (let i = 0; i < 60; i++) {
        const d = addDaysIso(base, -i);
        if (set.has(d)) s++;
        else if (i > 0) break;
      }
      return s;
    };

    const enriched = allStudents.map((s) => {
      const xpSum = getStudentXpSummary(state, s.id);
      const periodPts = period === 'month' ? Number(s.monthlyPoints || 0) : Number(s.weeklyPoints || 0);
      const scoreXp = Math.max(periodPts, xpSum.totalXp);
      const attCount = (s.attendanceDates || []).length;
      const streak = calcSimpleStreak(s.attendanceDates || []);
      const myLogs = examLogs.filter((lg) => lg.studentId === s.id);
      const myMistakes = mistakeBook[s.id] || [];
      const fixedMistakes = myMistakes.filter((m) => m.status === 'mastered').length;
      const myTheory = theoryLogs.filter((lg) => lg.studentId === s.id).length;

      let progressDelta = 0;
      if (myLogs.length >= 2) {
        const latest = Number(myLogs[0].score || 0);
        const oldest = Number(myLogs[myLogs.length - 1].score || 0);
        progressDelta = Math.max(0, Number((latest - oldest).toFixed(2)));
      } else {
        const best = Number(s.bestLessonScore || 0);
        const avg = Number(s.avgScore || 0);
        progressDelta = best > avg ? Number((best - avg).toFixed(2)) : 0;
      }

      const effortScore = Number(s.completedCount || 0) * 3 + fixedMistakes * 5 + myTheory * 2 + myLogs.length * 2;
      const bestScore = Number(s.bestLessonScore || s.avgScore || 0);
      const bestSec = Number(s.bestLessonTimeSec || 9999);

      return {
        student: s,
        scoreXp,
        periodPts,
        avgScore: Number(s.avgScore || 0),
        attCount,
        streak,
        progressDelta,
        effortScore,
        fixedMistakes,
        completedCount: Number(s.completedCount || 0),
        bestScore,
        bestSec
      };
    });

    const pickTop = (sorter, preferDistinctFrom = new Set()) => {
      if (!enriched.length) return null;
      const sorted = [...enriched].sort(sorter);
      const distinct = sorted.find((x) => !preferDistinctFrom.has(x.student.id));
      return distinct || sorted[0];
    };

    const usedIds = new Set();

    // 1. TOP MASTER — Kết quả học tập xuất sắc
    const master = pickTop((a, b) => b.scoreXp - a.scoreXp || b.avgScore - a.avgScore);
    if (master) usedIds.add(master.student.id);

    // 2. TOP CHUYÊN CẦN — Duy trì học tập đều đặn
    const diligent = pickTop((a, b) => b.streak - a.streak || b.attCount - a.attCount || b.scoreXp - a.scoreXp, usedIds);
    if (diligent) usedIds.add(diligent.student.id);

    // 3. TOP BỨT PHÁ — Có mức tiến bộ nổi bật
    const breakthrough = pickTop(
      (a, b) => b.progressDelta - a.progressDelta || b.bestScore - a.bestScore || b.effortScore - a.effortScore,
      usedIds
    );
    if (breakthrough) usedIds.add(breakthrough.student.id);

    // 4. TOP NỖ LỰC — Tích cực luyện tập và sửa lỗi
    const effort = pickTop(
      (a, b) => b.effortScore - a.effortScore || b.fixedMistakes - a.fixedMistakes || b.completedCount - a.completedCount,
      usedIds
    );
    if (effort) usedIds.add(effort.student.id);

    // 5. TOP TỐC ĐỘ — Hoàn thành nhanh với độ chính xác cao
    const speedPool = enriched.filter((x) => x.bestScore >= 6.5 && x.bestSec < 9000);
    const speedSorted = (speedPool.length ? speedPool : enriched).sort(
      (a, b) => a.bestSec - b.bestSec || b.bestScore - a.bestScore
    );
    const speed = speedSorted.find((x) => !usedIds.has(x.student.id)) || speedSorted[0] || null;

    // 6. LỚP HỌC XUẤT SẮC — Tỉ lệ hoàn thành nhiệm vụ cao
    const classList = calcClassCompetition(state);
    const bestClass =
      classFilter !== 'ALL'
        ? classList.find((c) => c.className === classFilter) || classList[0]
        : classList[0] || null;

    return [
      {
        id: 'top_master',
        title: 'TOP MASTER',
        criteria: 'Kết quả học tập xuất sắc',
        tone: 'gold',
        winnerName: master ? master.student.name : 'Chưa có dữ liệu',
        winnerSub: master ? `Lớp ${master.student.className}` : '—',
        metricText: master ? `${master.scoreXp.toLocaleString('vi-VN')} XP · ĐTB ${master.avgScore}đ` : 'Đang cập nhật'
      },
      {
        id: 'top_diligent',
        title: 'TOP CHUYÊN CẦN',
        criteria: 'Duy trì học tập đều đặn',
        tone: 'orange',
        winnerName: diligent ? diligent.student.name : 'Chưa có dữ liệu',
        winnerSub: diligent ? `Lớp ${diligent.student.className}` : '—',
        metricText: diligent ? `Chuỗi ${diligent.streak} ngày · ${diligent.attCount} ngày học` : 'Đang cập nhật'
      },
      {
        id: 'top_breakthrough',
        title: 'TOP BỨT PHÁ',
        criteria: 'Có mức tiến bộ nổi bật',
        tone: 'blue',
        winnerName: breakthrough ? breakthrough.student.name : 'Chưa có dữ liệu',
        winnerSub: breakthrough ? `Lớp ${breakthrough.student.className}` : '—',
        metricText: breakthrough
          ? breakthrough.progressDelta > 0
            ? `Tiến bộ +${breakthrough.progressDelta.toFixed(1).replace('.', ',')}đ · Cao nhất ${breakthrough.bestScore}đ`
            : `Đạt ${breakthrough.bestScore}đ · Bứt phá tích cực`
          : 'Đang cập nhật'
      },
      {
        id: 'top_effort',
        title: 'TOP NỖ LỰC',
        criteria: 'Tích cực luyện tập và sửa lỗi',
        tone: 'teal',
        winnerName: effort ? effort.student.name : 'Chưa có dữ liệu',
        winnerSub: effort ? `Lớp ${effort.student.className}` : '—',
        metricText: effort
          ? `${effort.completedCount} bài luyện${effort.fixedMistakes ? ` · Sửa ${effort.fixedMistakes} lỗi` : ' · Rèn luyện bền bỉ'}`
          : 'Đang cập nhật'
      },
      {
        id: 'top_speed',
        title: 'TOP TỐC ĐỘ',
        criteria: 'Hoàn thành nhanh với độ chính xác cao',
        tone: 'purple',
        winnerName: speed ? speed.student.name : 'Chưa có dữ liệu',
        winnerSub: speed ? `Lớp ${speed.student.className}` : '—',
        metricText: speed
          ? speed.bestSec < 9000
            ? `${Math.floor(speed.bestSec / 60)}p ${speed.bestSec % 60}s · ${speed.bestScore}đ`
            : `Đạt ${speed.bestScore}đ · Xử lí nhanh`
          : 'Đang cập nhật'
      },
      {
        id: 'top_class',
        title: 'LỚP HỌC XUẤT SẮC',
        criteria: 'Tỉ lệ hoàn thành nhiệm vụ cao',
        tone: 'emerald',
        winnerName: bestClass ? `Tập thể lớp ${bestClass.className}` : 'Chưa có lớp',
        winnerSub: bestClass ? `Sĩ số ${bestClass.memberCount} học sinh` : '—',
        metricText: bestClass
          ? bestClass.insufficientData
            ? `Sẵn sàng thi đua (${bestClass.memberCount} HS)`
            : `Hoàn thành ${bestClass.onTimeRate}% · Chỉ số ${bestClass.totalIndex}/100`
          : 'Đang cập nhật'
      }
    ];
  }

  // ==================== 5. SMART MISTAKE BOOK (7 CAUSES + SPACED REPETITION 1 -> 3 -> 7 DAYS) ====================
  const MISTAKE_CAUSES = [
    {
      label: 'Chưa thuộc kiến thức',
      tone: 'rose',
      tip: 'Ôn lại ý trọng tâm và từ khóa bài học tương ứng trong Kho kiến thức.'
    },
    {
      label: 'Nhầm lẫn khái niệm',
      tone: 'purple',
      tip: 'Ghi chú đối chiếu 2 khái niệm gần nghĩa (VD: cơ cấu vs tốc độ tăng trưởng, nội lực vs ngoại lực).'
    },
    {
      label: 'Đọc sai đề',
      tone: 'amber',
      tip: 'Gạch chân từ khóa bẫy ("không đúng", "ngoại trừ", "chủ yếu nhất", "hàng đầu") trước khi chọn đáp án.'
    },
    {
      label: 'Sai công thức',
      tone: 'blue',
      tip: 'Tra lại Thư viện 14 Công thức Địa lí để nhớ chắc tử số, mẫu số và công thức quy đổi.'
    },
    {
      label: 'Sai đơn vị',
      tone: 'orange',
      tip: 'Kiểm tra kỹ nghìn/triệu/tỉ, tấn → tạ (×10), ‰ → % (÷10), km² → ha (×100) trước khi bấm máy.'
    },
    {
      label: 'Sai cách làm tròn',
      tone: 'cyan',
      tip: 'Đọc kỹ yêu cầu làm tròn hàng đơn vị hay 1 chữ số thập phân; chú ý quy tắc phiếu tô tối đa 4 kí tự.'
    },
    {
      label: 'Chưa biết phân tích số liệu',
      tone: 'teal',
      tip: 'Thực hành đọc bảng số liệu theo 3 bước: nhận xét tổng quát → so sánh tăng/giảm (hiệu & lần) → rút ra xu hướng.'
    }
  ];

  function classifyMistakeReason(w) {
    if (!w) return 'Chưa thuộc kiến thức';
    if (w.reason && MISTAKE_CAUSES.some((c) => c.label === w.reason)) return w.reason;
    const stemLow = String(w.stem || '').toLowerCase();
    const type = String(w.type || '').toLowerCase();

    // Phân loại thông minh cho Trả lời ngắn có số liệu
    if (type === 'tra-loi-ngan' || type === 'sa') {
      const expNum = Number(w.numericAnswer);
      const parsedStu = normalizeShortAnswer(w.studentAnswer);
      const stuNum = parsedStu.valid ? parsedStu.numeric : null;
      if (!Number.isNaN(expNum) && expNum !== 0 && stuNum !== null) {
        const ratio = Math.abs(stuNum / expNum);
        if (
          Math.abs(ratio - 10) < 0.15 ||
          Math.abs(ratio - 0.1) < 0.015 ||
          Math.abs(ratio - 100) < 1.5 ||
          Math.abs(ratio - 0.01) < 0.002 ||
          Math.abs(ratio - 1000) < 15 ||
          Math.abs(ratio - 0.001) < 0.0002
        ) {
          return 'Sai đơn vị';
        }
        const diff = Math.abs(stuNum - expNum);
        if (diff > 0 && diff <= Math.max(0.6, Math.abs(expNum) * 0.03)) {
          return 'Sai cách làm tròn';
        }
      }
      if (stemLow.includes('bảng') || stemLow.includes('biểu đồ') || stemLow.includes('nhận xét')) {
        return 'Chưa biết phân tích số liệu';
      }
      return 'Sai công thức';
    }

    if (stemLow.includes('không đúng') || stemLow.includes('không phải') || stemLow.includes('ngoại trừ') || stemLow.includes('chủ yếu nhất')) {
      return 'Đọc sai đề';
    }
    if (stemLow.includes('bảng số liệu') || stemLow.includes('biểu đồ') || stemLow.includes('cho bảng') || stemLow.includes('tỉ trọng')) {
      return 'Chưa biết phân tích số liệu';
    }
    if (type === 'dung-sai' || type === 'tf') {
      return 'Nhầm lẫn khái niệm';
    }
    return 'Chưa thuộc kiến thức';
  }

  function recordMistakes(state, studentId, wrongItems, dateOverride = null) {
    ensureV2State(state);
    if (!studentId || !Array.isArray(wrongItems) || !wrongItems.length) return;
    const today = dateOverride || getVietnamDate();
    if (!state.mistakeBook[studentId]) state.mistakeBook[studentId] = [];
    const list = state.mistakeBook[studentId];

    wrongItems.forEach((w) => {
      const idx = list.findIndex((m) => m.id === w.id);
      const nextDate = addDaysIso(today, 1);
      const autoReason = classifyMistakeReason(w);
      if (idx >= 0) {
        list[idx] = {
          ...list[idx],
          ...w,
          reason: list[idx].reason || autoReason,
          wrongCount: (list[idx].wrongCount || 1) + 1,
          consecutiveCorrect: 0,
          reviewStage: 1,
          status: 'reviewing',
          nextReviewDate: nextDate,
          lastWrongDate: today
        };
      } else {
        list.unshift({
          ...w,
          reason: autoReason,
          wrongCount: 1,
          consecutiveCorrect: 0,
          reviewStage: 1,
          status: 'reviewing',
          nextReviewDate: nextDate,
          lastWrongDate: today
        });
      }
    });
  }

  function reviewMistakeResult(state, studentId, questionId, isCorrect, dateOverride = null) {
    ensureV2State(state);
    const today = dateOverride || getVietnamDate();
    const list = state.mistakeBook[studentId] || [];
    const item = list.find((m) => m.id === questionId);
    if (!item) return { mastered: false, xpGranted: 0, nextIntervalDays: 1, consecutiveCorrect: 0 };

    if (isCorrect) {
      const att = recordQualifyingAttendance(state, studentId, 'mistake_review', today);
      item.consecutiveCorrect = (item.consecutiveCorrect || 0) + 1;
      item.lastReviewDate = today;

      if (item.consecutiveCorrect >= 3) {
        item.status = 'mastered';
        item.reviewStage = 'mastered';
        item.nextReviewDate = addDaysIso(today, 30);
        const xp = grantXpEvent(state, {
          studentId,
          eventKey: `mistake_fix:${studentId}:${questionId}`,
          sourceType: 'mistake_fix',
          amount: 15,
          bypassCap: false,
          dateOverride: today
        });
        return {
          mastered: true,
          xpGranted: xp.granted,
          attendanceXp: att.xpGranted || 0,
          nextIntervalDays: 0,
          consecutiveCorrect: item.consecutiveCorrect
        };
      }
      if (item.consecutiveCorrect === 2) {
        item.status = 'reviewing';
        item.reviewStage = 7;
        item.nextReviewDate = addDaysIso(today, 7);
        return {
          mastered: false,
          xpGranted: 0,
          attendanceXp: att.xpGranted || 0,
          nextIntervalDays: 7,
          consecutiveCorrect: 2
        };
      }
      item.status = 'reviewing';
      item.reviewStage = 3;
      item.nextReviewDate = addDaysIso(today, 3);
      return {
        mastered: false,
        xpGranted: 0,
        attendanceXp: att.xpGranted || 0,
        nextIntervalDays: 3,
        consecutiveCorrect: 1
      };
    } else {
      item.consecutiveCorrect = 0;
      item.reviewStage = 1;
      item.wrongCount = (item.wrongCount || 1) + 1;
      item.status = 'reviewing';
      item.nextReviewDate = addDaysIso(today, 1);
      item.lastWrongDate = today;
      return {
        mastered: false,
        xpGranted: 0,
        attendanceXp: 0,
        nextIntervalDays: 1,
        consecutiveCorrect: 0
      };
    }
  }

  // ==================== 6. EXCEL ROW VALIDATOR (T03) ====================
  function validateExcelImportRows(parsedRows, existingStudents, existingClasses) {
    const classSet = new Set((existingClasses || []).map((c) => String(c).toUpperCase()));
    const existingCodes = new Set((existingStudents || []).map((s) => String(s.accountId || '').trim()));
    const seenInFile = new Set();
    const validRows = [];
    const errorRows = [];

    (parsedRows || []).forEach((r, idx) => {
      const lineNo = idx + 1;
      const errors = [];
      const name = String(r.name || '').trim();
      const cls = String(r.className || '').trim().toUpperCase();
      const code = String(r.accountId || '').trim();

      if (!name || name.length < 2) errors.push('Thiếu họ và tên');
      if (!cls) errors.push('Thiếu tên lớp');
      else if (classSet.size > 0 && !classSet.has(cls)) errors.push(`Lớp "${cls}" chưa tồn tại trong danh sách lớp`);
      if (code) {
        if (seenInFile.has(code)) errors.push(`Trùng mã học sinh "${code}" ngay trong file`);
        if (existingCodes.has(code)) errors.push(`Mã học sinh "${code}" đã tồn tại trên hệ thống`);
        seenInFile.add(code);
      }

      if (errors.length) {
        errorRows.push({ lineNo, stt: r.stt || '', accountId: code, name, className: cls, reasons: errors.join('; ') });
      } else {
        validRows.push({ ...r, name, className: cls, accountId: code });
      }
    });

    return {
      total: (parsedRows || []).length,
      validCount: validRows.length,
      errorCount: errorRows.length,
      validRows,
      errorRows
    };
  }

  // ==================== 7. CLASS TRANSFER & AUDIT LOG (T08, T11) ====================
  function appendAuditLog(state, { actor, action, target, detail }) {
    ensureV2State(state);
    state.auditLogs.unshift({
      id: 'aud-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
      actor: actor || 'Cô Trâm (GV)',
      action,
      target,
      detail,
      date: getVietnamDate(),
      time: getVietnamTimeStr()
    });
    if (state.auditLogs.length > 500) state.auditLogs = state.auditLogs.slice(0, 500);
  }

  function transferStudentClass(state, studentId, newClassName, reason = 'Chuyển lớp', actor = 'Cô Trâm (GV)') {
    ensureV2State(state);
    const stu = (state.students || []).find((s) => s.id === studentId);
    if (!stu || !newClassName) return { ok: false, error: 'Không tìm thấy học sinh hoặc lớp mới.' };
    const oldClass = stu.className;
    if (oldClass === newClassName) return { ok: false, error: 'Học sinh đã ở lớp này.' };

    if (!Array.isArray(stu.classHistory)) stu.classHistory = [];
    const today = getVietnamDate();
    stu.classHistory.push({
      fromClass: oldClass,
      toClass: newClassName,
      effectiveDate: today,
      reason
    });
    stu.className = newClassName;
    if (/^10/.test(newClassName)) stu.grade = '10';
    else if (/^11/.test(newClassName)) stu.grade = '11';
    else stu.grade = '12';

    appendAuditLog(state, {
      actor,
      action: 'Chuyển lớp (bảo toàn điểm cũ)',
      target: `${stu.name} (${stu.accountId})`,
      detail: `${oldClass} → ${newClassName} · Lý do: ${reason}`
    });
    return { ok: true, student: stu, oldClass, newClass: newClassName };
  }

  // ==================== 8. EARLY WARNINGS (1/3/5/7 DAYS & 3x < 5) & DEDUP REMINDER (T12) ====================
  function computeEarlyWarnings(state, classFilter = 'all', dateOverride = null) {
    ensureV2State(state);
    const today = dateOverride || getVietnamDate();
    const excusedSet = new Set(state.excusedAbsences.filter((e) => e.date === today).map((e) => e.studentId));
    const students = (state.students || []).filter((s) => classFilter === 'all' || s.className === classFilter);
    const warnings = [];

    students.forEach((s) => {
      if (excusedSet.has(s.id)) return; // Loại trừ học sinh nghỉ có phép (T10)
      const dates = [
        ...state.validAttendance.filter((a) => a.studentId === s.id).map((a) => a.date),
        ...(s.attendanceDates || [])
      ].sort().reverse();
      const lastDate = dates[0] || '';
      const inactiveDays = lastDate ? Math.max(0, daysBetweenIso(lastDate, today)) : 7;

      const disp = state.alertDispositions[s.id];
      if (disp && (disp.status === 'closed' || disp.status === 'excused')) return;

      if (inactiveDays >= 1) {
        let level = 'info';
        let ruleLabel = '1 ngày chưa hoàn thành nhiệm vụ → Nhắc nhẹ';
        if (inactiveDays >= 7) {
          level = 'urgent';
          ruleLabel = `${inactiveDays} ngày chưa học → Đề xuất liên hệ hỗ trợ`;
        } else if (inactiveDays >= 5) {
          level = 'urgent';
          ruleLabel = `${inactiveDays} ngày liên tiếp → Ưu tiên giáo viên xem`;
        } else if (inactiveDays >= 3) {
          level = 'warning';
          ruleLabel = `${inactiveDays} ngày liên tiếp → Nhắc riêng học sinh`;
        }
        warnings.push({
          id: `warn-inact-${s.id}`,
          student: s,
          type: 'inactive',
          days: inactiveDays,
          severity: level,
          ruleLabel,
          status: (disp && disp.status) || 'open'
        });
      }

      // Check 3 recent exams < 5.0 or 3 consecutive drops
      const stuLogs = (state.examLogs || []).filter((lg) => lg.studentId === s.id).slice(0, 3);
      if (stuLogs.length >= 3) {
        const scores = stuLogs.map((l) => Number(l.score) || 0);
        const allLow = scores.every((sc) => sc < 5);
        const threeDrops = scores[0] < scores[1] && scores[1] < scores[2];
        if (allLow || threeDrops) {
          warnings.push({
            id: `warn-score-${s.id}`,
            student: s,
            type: 'score',
            severity: 'warning',
            ruleLabel: allLow
              ? `3 bài gần nhất đều dưới 5đ (${scores.join(' · ')}) → Gợi ý hỗ trợ kiến thức`
              : `Giảm điểm liên tiếp 3 lần (${scores.slice().reverse().join(' → ')}) → Gợi ý ôn lại`,
            status: (disp && disp.status) || 'open'
          });
        }
      }
    });

    const rank = { urgent: 3, warning: 2, info: 1 };
    return warnings.sort((a, b) => (rank[b.severity] || 0) - (rank[a.severity] || 0));
  }

  function sendDedupReminder(state, studentId, taskKey, title, body) {
    ensureV2State(state);
    const today = getVietnamDate();
    const dedupKey = `${studentId}:${taskKey}:${today}`;
    if (state.reminderDedupKeys.includes(dedupKey)) {
      return { sent: false, duplicate: true };
    }
    state.reminderDedupKeys.unshift(dedupKey);
    if (state.reminderDedupKeys.length > 1000) state.reminderDedupKeys = state.reminderDedupKeys.slice(0, 1000);
    if (!Array.isArray(state.customNotifications)) state.customNotifications = [];
    state.customNotifications.unshift({
      id: 'rem-' + Date.now(),
      title,
      meta: body + ' · Kênh: Thông báo Web (nhắc riêng)',
      level: 'urgent'
    });
    return { sent: true, duplicate: false, dedupKey };
  }

  // ==================== 9. SUPABASE CLOUD ADAPTER ====================
  const Backend = {
    isConfigured() {
      const cfg = window.GEO_V2_CONFIG || {};
      return Boolean(cfg.SUPABASE_URL && cfg.SUPABASE_ANON_KEY && /^https:\/\//i.test(cfg.SUPABASE_URL));
    },
    getModeInfo() {
      if (this.isConfigured()) {
        return { mode: 'supabase', label: '🟢 Đã kết nối CSDL Supabase (Máy chủ thật)' };
      }
      return {
        mode: 'local',
        label: '🟡 Chế độ cục bộ (Chưa cấu hình SUPABASE_URL trong js/config.js — xem DEPLOY_SUPABASE_V2.md)'
      };
    },
    async rpc(fnName, params = {}, accessToken = '') {
      if (!this.isConfigured()) {
        return { ok: false, error: 'Chưa cấu hình Supabase (js/config.js). Đang chạy chế độ cục bộ.' };
      }
      const cfg = window.GEO_V2_CONFIG;
      try {
        const rpcHeaders = {
          'Content-Type': 'application/json',
          apikey: cfg.SUPABASE_ANON_KEY
        };
        const bearerTok = accessToken || (/^eyJ/i.test(String(cfg.SUPABASE_ANON_KEY || '').trim()) ? cfg.SUPABASE_ANON_KEY : '');
        if (bearerTok) rpcHeaders.Authorization = `Bearer ${bearerTok}`;
        const res = await fetch(`${cfg.SUPABASE_URL.replace(/\/$/, '')}/rest/v1/rpc/${fnName}`, {
          method: 'POST',
          headers: rpcHeaders,
          body: JSON.stringify(params)
        });
        const data = await res.json().catch(() => null);
        if (!res.ok) return { ok: false, error: (data && data.message) || `Lỗi máy chủ (${res.status})` };
        return { ok: true, data };
      } catch (e) {
        return { ok: false, error: 'Không thể kết nối máy chủ — bản nháp đã được giữ an toàn trên máy.' };
      }
    }
  };

  return {
    getVietnamDate,
    getVietnamTimeStr,
    addDaysIso,
    daysBetweenIso,
    tfScoreCents,
    normalizeShortAnswer,
    checkShortAnswerV2,
    gradeFullExamV2,
    getActiveDraft,
    startOrResumeDraft,
    saveDraftAnswers,
    finalizeDraftIdempotent,
    clearDraft,
    ensureV2State,
    toggleFavoriteQuestion,
    submitQuestionReport,
    resolveQuestionReport,
    pickDaily10Questions,
    buildPersonalizedStudyPlan,
    XP_REWARD_TABLE,
    XP_SOURCE_LABELS,
    XP_RANK_TIERS,
    getStudentRank,
    recordQualifyingAttendance,
    grantXpEvent,
    getStudentXpSummary,
    calcClassCompetition,
    computeHonorAwards,
    MISTAKE_CAUSES,
    classifyMistakeReason,
    recordMistakes,
    reviewMistakeResult,
    validateExcelImportRows,
    appendAuditLog,
    transferStudentClass,
    computeEarlyWarnings,
    sendDedupReminder,
    Backend
  };
})();
