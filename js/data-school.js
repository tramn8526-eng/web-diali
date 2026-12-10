// Hệ thống dữ liệu Học sinh, Tài khoản ID (27xxxx) & Mật khẩu mặc định, Điểm danh, BXH & Giáo viên
window.SchoolStore = (function () {
  const STORAGE_KEY = 'diali_thpt_state_v2';

  function isoDateOffset(daysOffset) {
    const d = new Date();
    d.setDate(d.getDate() + daysOffset);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function makeRecentDates(count, includeToday) {
    const arr = [];
    const start = includeToday ? 0 : 1;
    for (let i = start; i < start + count; i++) {
      arr.push(isoDateOffset(-i));
    }
    return arr;
  }

  function stripVN(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .trim();
  }

  function extractGradeFromClass(className) {
    const m = String(className || '').trim().match(/^(\d{2})/);
    return m ? m[1] : '12';
  }

  function normalizeClassName(className) {
    return String(className || '')
      .trim()
      .replace(/\s+/g, '')
      .toUpperCase();
  }

  /**
   * Sinh ID & mật khẩu mặc định theo quy ước:
   * VD: Phạm Minh Tuấn, lớp 12a17, STT 01, năm học 2026-2027 (27)
   * -> ID: 27121701 (27 + 12 + 17 + 01)
   * -> Mật khẩu: pmt123@ (chữ cái đầu từng tiếng viết thường không dấu + 123@)
   */
  function generateStudentCredentials(fullName, className, stt, yearPrefix = '27') {
    const yr = String(yearPrefix || '27').replace(/\D/g, '').slice(-2).padStart(2, '0');
    const cleanClass = String(className || '12A1').trim().replace(/\s+/g, '');

    // Tách khối (2 số đầu) và số lớp (các số sau chữ cái, vd 12a17 -> 17, 12A1 -> 01)
    let grade = '12';
    let classNum = '01';
    const match = cleanClass.match(/^(\d{2})[a-zA-Z]*(\d+)?/);
    if (match) {
      grade = match[1];
      classNum = String(match[2] ? parseInt(match[2], 10) : 1).padStart(2, '0').slice(-2);
    }

    const sttNum = Math.max(1, parseInt(String(stt || '1').replace(/\D/g, ''), 10) || 1);
    const sttStr = String(sttNum).padStart(2, '0');
    const accountId = `${yr}${grade}${classNum}${sttStr}`;

    // Mật khẩu mặc định: chữ cái đầu mỗi tiếng của họ tên (không dấu, thường) + 123@
    const words = stripVN(fullName)
      .toLowerCase()
      .split(/\s+/)
      .filter(Boolean);
    const initialsLower = words.map((w) => w[0]).join('') || 'hs';
    const password = `${initialsLower}123@`;

    return {
      accountId,
      password,
      stt: sttStr,
      grade,
      className: normalizeClassName(cleanClass)
    };
  }

  /**
   * Đọc mảng dòng (từ SheetJS hoặc dán từ Excel) có cấu trúc: | STT | HỌ VÀ TÊN | LỚP |
   * Nếu truyền forcedClassName (khi upload riêng cho 1 lớp trong Tab Lớp), file chỉ cần 2 cột STT | HỌ VÀ TÊN cũng tự nhận!
   */
  function parseExcelRows(rows2D, yearPrefix = '27', forcedClassName = '') {
    const results = [];
    let autoStt = 1;
    const forced = forcedClassName ? normalizeClassName(forcedClassName) : '';

    rows2D.forEach((rawRow) => {
      if (!Array.isArray(rawRow)) return;
      const cells = rawRow.map((c) => String(c ?? '').trim());
      if (cells.every((c) => !c)) return;

      const joinedNorm = stripVN(cells.join(' ')).toLowerCase();
      if (joinedNorm.includes('ho va ten') || (joinedNorm.includes('stt') && (joinedNorm.includes('lop') || joinedNorm.includes('ho')))) {
        return;
      }

      let stt = '';
      let fullName = '';
      let className = '';

      if (cells.length >= 3 && cells[1] && (cells[2] || forced)) {
        stt = cells[0];
        fullName = cells[1];
        className = forced || cells[2];
      } else if (cells.length === 2) {
        if (forced) {
          stt = cells[0];
          fullName = cells[1];
          className = forced;
        } else {
          stt = String(autoStt);
          fullName = cells[0];
          className = cells[1];
        }
      } else if (cells.length === 1 && forced) {
        stt = String(autoStt);
        fullName = cells[0];
        className = forced;
      } else {
        return;
      }

      if (!fullName || !className) return;
      if (!/\d/.test(stt)) stt = String(autoStt);
      autoStt++;

      const creds = generateStudentCredentials(fullName, className, stt, yearPrefix);
      results.push({
        stt: creds.stt,
        name: fullName.replace(/\s+/g, ' ').trim(),
        className: creds.className,
        grade: creds.grade,
        accountId: creds.accountId,
        password: creds.password
      });
    });

    return results;
  }

  function parsePastedText(text, yearPrefix = '27', forcedClassName = '') {
    const lines = String(text || '').split(/\r?\n/);
    const rows2D = lines
      .map((line) => line.trim())
      .filter(Boolean)
      .map((line) => {
        if (line.includes('\t')) return line.split('\t');
        if (line.includes('|')) return line.split('|').filter((x) => x.trim() !== '');
        if (line.includes(';')) return line.split(';');
        if (line.includes(',')) return line.split(',');
        return [line];
      });
    return parseExcelRows(rows2D, yearPrefix, forcedClassName);
  }

  const BADGE_CATALOG = [
    { id: 'speed', name: 'Vua tốc độ', icon: '⚡', style: 'violet', special: true, desc: 'Hoàn thành bài luyện tập / thi thử đạt ≥ 8,0 điểm với tốc độ xử lý nhanh ấn tượng' },
    { id: 'tfmaster', name: 'Bậc thầy đúng – sai', icon: '⚖️', style: '', special: true, desc: 'Chinh phục ≥ 9,0 điểm (hoặc điểm tối đa) câu hỏi Đúng – Sai 4 nhận định a, b, c, d' },
    { id: 'calc_master', name: 'Thánh tính toán', icon: '🧮', style: 'gold', special: true, desc: 'Đạt ≥ 8,5 điểm phần Bài tập Trả lời ngắn tính toán số liệu chuẩn 4 ô' },
    { id: 'diligent', name: 'Chiến binh chuyên cần', icon: '🔥', style: 'gold', special: true, desc: 'Duy trì chuỗi điểm danh học tập thực chất ≥ 7 ngày liên tiếp hoặc ≥ 15 ngày học' },
    { id: 'breakthrough', name: 'Bứt phá ngoạn mục', icon: '🚀', style: 'violet', special: true, desc: 'Ghi nhận điểm bài kiểm tra tăng vượt bậc ≥ +2,0 điểm so với điểm TB trước đó' },
    { id: 'never_give_up', name: 'Không bỏ cuộc', icon: '💪', style: '', special: true, desc: 'Kiên trì sửa lại câu trả lời sai đến khi nắm vững trong Sổ tay lỗi sai hoặc bứt khỏi điểm dưới 5' },
    { id: 'atlat', name: 'Chiến binh Atlat', icon: '🗺️', style: '', special: false, desc: 'Hoàn thành câu hỏi đọc Atlat Hotspot chuẩn 2025' },
    { id: 'chart', name: 'Vua biểu đồ', icon: '📊', style: 'gold', special: false, desc: 'Khám phá & phân tích đủ các dạng biểu đồ tương tác' },
    { id: 'streak7', name: 'Giữ chuỗi 7 ngày', icon: '✨', style: '', special: false, desc: 'Hoàn thành học tập thực chất 7 ngày liên tiếp (+50 XP ngoài trần)' },
    { id: 'streak30', name: 'Streak 30 ngày', icon: '🏆', style: 'gold', special: false, desc: 'Duy trì chuỗi học tập thực chất 30 ngày liên tiếp (+200 XP ngoài trần)' }
  ];

  function makeSeedStudent(id, stt, name, className, extra) {
    const creds = generateStudentCredentials(name, className, stt, '27');
    return Object.assign(
      {
        id,
        stt: creds.stt,
        accountId: creds.accountId,
        password: creds.password,
        name,
        className: creds.className,
        grade: creds.grade,
        attendanceDates: [],
        attendancePoints: 0,
        weeklyPoints: 0,
        monthlyPoints: 0,
        completedCount: 0,
        bestLessonScore: 0,
        bestLessonTimeSec: 0,
        avgScore: 0,
        badges: []
      },
      extra
    );
  }

  function createDefaultState() {
    const students = [
      makeSeedStudent('hs-1', 1, 'Nguyễn Minh Anh', '12A1', {
        attendanceDates: makeRecentDates(6, false),
        attendancePoints: 24, weeklyPoints: 96, monthlyPoints: 342, completedCount: 14,
        bestLessonScore: 9.5, bestLessonTimeSec: 142, avgScore: 9.1,
        badges: ['atlat', 'chart', 'speed']
      }),
      makeSeedStudent('hs-2', 2, 'Trần Hoàng Nam', '12A1', {
        attendanceDates: makeRecentDates(30, true),
        attendancePoints: 58, weeklyPoints: 112, monthlyPoints: 418, completedCount: 18,
        bestLessonScore: 10.0, bestLessonTimeSec: 128, avgScore: 9.4,
        badges: ['streak30', 'atlat', 'chart', 'speed', 'tfmaster']
      }),
      makeSeedStudent('hs-3', 3, 'Lê Thảo Vy', '12A1', {
        attendanceDates: makeRecentDates(12, true),
        attendancePoints: 34, weeklyPoints: 104, monthlyPoints: 376, completedCount: 16,
        bestLessonScore: 9.5, bestLessonTimeSec: 135, avgScore: 8.9,
        badges: ['streak7', 'atlat', 'tfmaster']
      }),
      makeSeedStudent('hs-4', 1, 'Phạm Minh Tuấn', '12A17', {
        attendanceDates: makeRecentDates(8, true),
        attendancePoints: 26, weeklyPoints: 92, monthlyPoints: 325, completedCount: 14,
        bestLessonScore: 9.25, bestLessonTimeSec: 150, avgScore: 8.7,
        badges: ['streak7', 'chart']
      }),
      makeSeedStudent('hs-5', 2, 'Võ Ngọc Hân', '12A17', {
        attendanceDates: makeRecentDates(5, false),
        attendancePoints: 18, weeklyPoints: 81, monthlyPoints: 288, completedCount: 11,
        bestLessonScore: 8.75, bestLessonTimeSec: 175, avgScore: 8.2,
        badges: ['atlat']
      }),
      makeSeedStudent('hs-6', 1, 'Đặng Gia Huy', '11A1', {
        attendanceDates: makeRecentDates(9, true),
        attendancePoints: 29, weeklyPoints: 85, monthlyPoints: 294, completedCount: 12,
        bestLessonScore: 8.5, bestLessonTimeSec: 184, avgScore: 8.0,
        badges: ['streak7', 'speed']
      }),
      makeSeedStudent('hs-7', 2, 'Bùi Khánh Linh', '11A1', {
        attendanceDates: makeRecentDates(4, true),
        attendancePoints: 16, weeklyPoints: 74, monthlyPoints: 252, completedCount: 10,
        bestLessonScore: 8.5, bestLessonTimeSec: 196, avgScore: 7.8,
        badges: ['chart']
      }),
      makeSeedStudent('hs-8', 4, 'Hoàng Đức Thịnh', '12A1', {
        attendanceDates: makeRecentDates(2, false),
        attendancePoints: 9, weeklyPoints: 58, monthlyPoints: 195, completedCount: 7,
        bestLessonScore: 7.5, bestLessonTimeSec: 225, avgScore: 6.9,
        badges: []
      }),
      makeSeedStudent('hs-9', 1, 'Ngô Phương Nhi', '10A1', {
        attendanceDates: makeRecentDates(7, true),
        attendancePoints: 22, weeklyPoints: 79, monthlyPoints: 268, completedCount: 11,
        bestLessonScore: 8.75, bestLessonTimeSec: 170, avgScore: 8.3,
        badges: ['streak7']
      }),
      makeSeedStudent('hs-10', 2, 'Đỗ Tuấn Kiệt', '10A1', {
        attendanceDates: makeRecentDates(1, false),
        attendancePoints: 7, weeklyPoints: 49, monthlyPoints: 164, completedCount: 6,
        bestLessonScore: 7.0, bestLessonTimeSec: 240, avgScore: 6.5,
        badges: []
      })
    ];

    const assignments = [
      {
        id: 'as-1',
        title: 'Trắc nghiệm Địa 12: Thiên nhiên nhiệt đới ẩm gió mùa',
        className: '12A1',
        type: 'trac-nghiem',
        deadline: isoDateOffset(1),
        channels: ['Web', 'Zalo OA'],
        completedBy: ['hs-2', 'hs-3']
      },
      {
        id: 'as-2',
        title: 'Luyện Đúng / Sai: Chuyển dịch cơ cấu kinh tế & Khí hậu VN',
        className: 'Tất cả',
        type: 'dung-sai',
        deadline: isoDateOffset(2),
        channels: ['Web', 'Zalo OA', 'Email'],
        completedBy: ['hs-2', 'hs-4', 'hs-6']
      },
      {
        id: 'as-3',
        title: 'Bài tập Trả lời ngắn: Tính mật độ dân số & Tỉ trọng lúa',
        className: '12A1',
        type: 'tra-loi-ngan',
        deadline: isoDateOffset(-1),
        channels: ['Web', 'Zalo OA', 'SMS'],
        completedBy: ['hs-2', 'hs-3']
      },
      {
        id: 'as-4',
        title: 'Thực hành đọc Atlat Hotspot: Hành chính & Vùng kinh tế',
        className: '12A17',
        type: 'kho-hinh-anh',
        deadline: isoDateOffset(3),
        channels: ['Web'],
        completedBy: ['hs-4']
      }
    ];

    const todayStr = isoDateOffset(0);
    const yestStr = isoDateOffset(-1);
    const seedTheoryLogs = [
      { studentId: 'hs-1', lessonId: 'g12-b1', lessonTitle: 'Vị trí địa lí và phạm vi lãnh thổ Việt Nam', grade: '12', date: todayStr, time: '08:15', views: 2 },
      { studentId: 'hs-2', lessonId: 'g12-b1', lessonTitle: 'Vị trí địa lí và phạm vi lãnh thổ Việt Nam', grade: '12', date: todayStr, time: '07:40', views: 3 },
      { studentId: 'hs-2', lessonId: 'g12-b2', lessonTitle: 'Thiên nhiên nhiệt đới ẩm gió mùa & Phân hóa đa dạng', grade: '12', date: todayStr, time: '08:05', views: 2 },
      { studentId: 'hs-3', lessonId: 'g12-b2', lessonTitle: 'Thiên nhiên nhiệt đới ẩm gió mùa & Phân hóa đa dạng', grade: '12', date: yestStr, time: '19:30', views: 1 },
      { studentId: 'hs-4', lessonId: 'g12-b3', lessonTitle: 'Dân số, Lao động và Quá trình Đô thị hóa', grade: '12', date: todayStr, time: '09:10', views: 2 },
      { studentId: 'hs-6', lessonId: 'g11-b1', lessonTitle: 'Toàn cầu hóa, Khu vực hóa và An ninh toàn cầu', grade: '11', date: todayStr, time: '14:20', views: 1 },
      { studentId: 'hs-9', lessonId: 'g10-b1', lessonTitle: 'Thạch quyển, Khí quyển và Thủy quyển', grade: '10', date: todayStr, time: '15:05', views: 2 }
    ];

    const seedExamLogs = [];

    return {
      role: 'student',
      currentStudentId: 'hs-1',
      classes: ['12A15', '12A17', '12A19', '12A20', '12D3'],
      students,
      assignments,
      customLessons: [],
      customExams: [],
      deletedLessonIds: [],
      deletedExamIds: ['arch-2025-mh', 'arch-2024-tn', 'arch-chuyende-tn', 'arch-chuyende-kt', '__builtin_mock__'],
      deletedExamIdsUpdatedAt: 0,
      deletedAssignmentIds: [],
      customMcqBank: [],
      customTfBank: [],
      customSaBank: [],
      customMatrices: [],
      examViolations: [],
      theoryLogs: seedTheoryLogs,
      examLogs: seedExamLogs,
      dailyActivity: {},
      highlights: {},
      notes: {},
      topicStats: {
        'Vị trí địa lí & Phạm vi lãnh thổ': { correct: 5, total: 6 },
        'Thiên nhiên nhiệt đới ẩm gió mùa': { correct: 3, total: 5 },
        'Các ngành & Vùng kinh tế VN': { correct: 4, total: 6 }
      },
      notificationsRead: false,
      customNotifications: []
    };
  }

  let state = load();

  function load() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return createDefaultState();
      const parsed = JSON.parse(raw);
      if (!parsed || !Array.isArray(parsed.students)) return createDefaultState();
      // Đảm bảo mọi học sinh đều có accountId, password, grade
      parsed.students.forEach((s, idx) => {
        if (!s.accountId || !s.password) {
          const c = generateStudentCredentials(s.name, s.className, s.stt || idx + 1, '27');
          s.accountId = s.accountId || c.accountId;
          s.password = s.password || c.password;
          s.stt = s.stt || c.stt;
        }
        s.grade = s.grade || extractGradeFromClass(s.className);
      });
      const merged = Object.assign(createDefaultState(), parsed);
      if (!Array.isArray(merged.theoryLogs)) merged.theoryLogs = createDefaultState().theoryLogs;
      if (!Array.isArray(merged.examLogs)) merged.examLogs = createDefaultState().examLogs;
      // Tự động dọn lớp 10A1, 11A1, bài giao mẫu cũ và dữ liệu test cũ khỏi bộ nhớ trình duyệt
      const removedClasses = new Set(['10A1', '11A1']);
      const removedDemoAssignments = new Set(['as-1', 'as-2', 'as-3', 'as-4']);
      merged.classes = (merged.classes || []).filter((c) => !removedClasses.has(normalizeClassName(c)));
      merged.students = (merged.students || []).filter((s) => !removedClasses.has(normalizeClassName(s.className)));
      merged.assignments = (merged.assignments || []).filter((a) => !removedDemoAssignments.has(a.id));
      merged.customLessons = (merged.customLessons || [])
        .filter((l) => !String(l.title || '').includes('Vùng kinh tế Đông Nam Bộ (Bài giảng GV)'))
        .map((l) =>
          String(l.summary || '').includes('tải lên từ file Word')
            ? Object.assign({}, l, { summary: 'Nắm vững kiến thức lí thuyết.' })
            : l
        );
      merged.customExams = (merged.customExams || []).filter((e) => String(e.title || '').trim() !== 'test_de_18_4_6');
      // Đồng bộ xóa 5 đề mẫu cũ & đề cũ cô đã xóa cho cả các điện thoại học sinh đã lưu localStorage từ bản trước
      if (!merged.sampleExamsSyncV2) {
        const defaultDeletedSamples = ['arch-2025-mh', 'arch-2024-tn', 'arch-chuyende-tn', 'arch-chuyende-kt', '__builtin_mock__', 'exam-1796130743072'];
        if (!Array.isArray(merged.deletedExamIds)) merged.deletedExamIds = [];
        defaultDeletedSamples.forEach((id) => {
          if (!merged.deletedExamIds.includes(id)) merged.deletedExamIds.push(id);
        });
        merged.customExams = (merged.customExams || []).filter((e) => e && !merged.deletedExamIds.includes(e.id));
        merged.sampleExamsSyncV2 = true;
      }
      const legacySeedLogIds = new Set(['exlog-1', 'exlog-2', 'exlog-3', 'exlog-4', 'exlog-5', 'exlog-6']);
      merged.examLogs = (merged.examLogs || []).filter((lg) => lg && !legacySeedLogIds.has(lg.id));
      if (!merged.students.some((s) => s.id === merged.currentStudentId) && merged.students.length) {
        merged.currentStudentId = merged.students[0].id;
      }
      // Giữ riêng vai trò (Giáo viên / Học sinh) theo từng tab để có thể mở song song 1 tab HS + 1 tab GV trên cùng máy
      try {
        const tabRaw = sessionStorage.getItem('geo_tab_session_v1');
        if (tabRaw) {
          const tabSess = JSON.parse(tabRaw);
          if (tabSess && (tabSess.role === 'teacher' || tabSess.role === 'student')) {
            merged.role = tabSess.role;
          }
          if (tabSess && tabSess.currentStudentId && merged.students.some((s) => s.id === tabSess.currentStudentId)) {
            merged.currentStudentId = tabSess.currentStudentId;
          }
        }
      } catch (_) {}
      return merged;
    } catch (e) {
      return createDefaultState();
    }
  }

  function save(opts = null) {
    const fromSync = Boolean(opts && opts.fromSync);
    if (!fromSync && state.role === 'teacher') {
      state.lastLocalEditAt = Date.now();
    }
    try {
      sessionStorage.setItem(
        'geo_tab_session_v1',
        JSON.stringify({ role: state.role, currentStudentId: state.currentStudentId })
      );
    } catch (_) {}
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) {
      console.warn('Không thể lưu localStorage:', e);
    }
    // Mọi thay đổi của Giáo viên (lớp, tài khoản HS, bài giao, đề, ngân hàng...) đều tự động được công bố lên Cloud cho điện thoại HS
    try {
      if (!fromSync && state.role === 'teacher' && typeof scheduleAutoPublishWatch === 'function') {
        scheduleAutoPublishWatch();
      }
    } catch (_) {}
  }

  function getToday() {
    return isoDateOffset(0);
  }

  function calcStreak(dates) {
    if (!dates || !dates.length) return 0;
    const set = new Set(dates);
    let streak = 0;
    let offset = set.has(getToday()) ? 0 : -1;
    while (set.has(isoDateOffset(offset))) {
      streak++;
      offset--;
    }
    return streak;
  }

  function getCurrentStudent() {
    return state.students.find((s) => s.id === state.currentStudentId) || state.students[0];
  }

  function loginStudentDetailed(accountId, password) {
    const cleanId = String(accountId || '').replace(/\s+/g, '');
    const cleanPw = stripVN(String(password || '').trim()).toLowerCase();
    const matchedById = state.students.find(
      (s) => String(s.accountId || '').replace(/\s+/g, '') === cleanId
    );
    if (!matchedById) {
      return {
        ok: false,
        reason: 'not_found',
        totalStudents: (state.students || []).length
      };
    }
    const expectedPw = stripVN(String(matchedById.password || '').trim()).toLowerCase();
    if (cleanPw !== expectedPw) {
      return {
        ok: false,
        reason: 'wrong_password',
        matchedStudent: matchedById,
        totalStudents: (state.students || []).length
      };
    }
    state.role = 'student';
    state.currentStudentId = matchedById.id;
    // Chuẩn V2.0 (T09): Đăng nhập KHÔNG tự cộng chuyên cần ảo — chỉ tính chuyên cần khi hoàn thành ≥ 1 nhiệm vụ hợp lệ trong ngày
    const streakRes = { already: false, requiresTask: true, earned: 0, student: matchedById };
    save();
    return {
      ok: true,
      student: matchedById,
      streakRes,
      totalStudents: (state.students || []).length
    };
  }

  function loginStudent(accountId, password) {
    const r = loginStudentDetailed(accountId, password);
    return r.ok ? { student: r.student, streakRes: r.streakRes } : null;
  }

  function checkInToday(qualifyingSource = '') {
    const st = getCurrentStudent();
    if (!st) return { already: false, earned: 0, requiresTask: true };
    if (!qualifyingSource) {
      return {
        already: st.attendanceDates.includes(getToday()),
        earned: 0,
        requiresTask: true,
        student: st
      };
    }
    const today = (window.GeoV2Core && window.GeoV2Core.getVietnamDate()) || getToday();
    if (st.attendanceDates.includes(today)) {
      return { already: true, earned: 0, student: st };
    }
    if (!st.attendanceTimes || typeof st.attendanceTimes !== 'object') st.attendanceTimes = {};
    const nowT = new Date();
    st.attendanceTimes[today] = [nowT.getHours(), nowT.getMinutes()].map((n) => String(n).padStart(2, '0')).join(':');

    let earned = 5;
    if (window.GeoV2Core) {
      const attRes = window.GeoV2Core.recordQualifyingAttendance(state, st.id, qualifyingSource, today);
      earned = attRes.xpGranted || 0;
    } else {
      st.attendanceDates.push(today);
    }

    const streak = calcStreak(st.attendanceDates);
    let bonus7 = false;
    if ((streak >= 7 || st.attendanceDates.length >= 15) && !st.badges.includes('diligent')) {
      st.badges.push('diligent');
    }
    if (streak >= 7 && !st.badges.includes('streak7')) {
      st.badges.push('streak7');
      bonus7 = true;
      if (window.GeoV2Core) {
        const b7 = window.GeoV2Core.grantXpEvent(state, {
          studentId: st.id,
          eventKey: `streak7:${st.id}:2026-2027`,
          sourceType: 'streak_7',
          amount: 50,
          bypassCap: true,
          dateOverride: today
        });
        earned += b7.granted;
      }
    }
    if (streak >= 30 && !st.badges.includes('streak30')) {
      st.badges.push('streak30');
      if (window.GeoV2Core) {
        const b30 = window.GeoV2Core.grantXpEvent(state, {
          studentId: st.id,
          eventKey: `streak30:${st.id}:2026-2027`,
          sourceType: 'streak_30',
          amount: 200,
          bypassCap: true,
          dateOverride: today
        });
        earned += b30.granted;
      }
    }
    st.attendancePoints += earned;
    st.weeklyPoints += earned;
    st.monthlyPoints += earned;
    save();
    return { already: false, earned, bonus7, streak, student: st };
  }

  function awardBadge(badgeId) {
    const st = getCurrentStudent();
    if (!st.badges.includes(badgeId)) {
      st.badges.push(badgeId);
      save();
      return BADGE_CATALOG.find((b) => b.id === badgeId);
    }
    return null;
  }

  function recordPracticeResult(scoreOn10, elapsedSec, assignmentType, meta = {}) {
    const st = getCurrentStudent();
    const today = (window.GeoV2Core && window.GeoV2Core.getVietnamDate()) || getToday();
    const examKey = meta.examKey || assignmentType || 'trac-nghiem';
    const isMock = Boolean(meta.isFullMock || String(examKey).startsWith('custom-exam-') || examKey === 'mock-18-4-6');

    // Chuẩn V2.0 (Mục 07 · T09/T10): Điểm danh hợp lệ khi hoàn thành nhiệm vụ + Sổ giao dịch XP chống cộng trùng (trần 100 XP/ngày)
    let earned = 0;
    let taskXp = 0;
    if (window.GeoV2Core) {
      const attRes = checkInToday(`task:${examKey}`);
      earned += attRes.earned || 0;
      const baseRes = window.GeoV2Core.grantXpEvent(state, {
        studentId: st.id,
        eventKey: `${isMock ? 'mock' : 'practice'}:${st.id}:${examKey}`,
        sourceType: isMock ? 'mock_exam' : 'practice',
        amount: isMock ? 30 : 20,
        bypassCap: false,
        dateOverride: today,
        meta: { examKey, scoreOn10 }
      });
      taskXp += baseRes.granted;

      if (scoreOn10 >= 10) {
        const hs = window.GeoV2Core.grantXpEvent(state, {
          studentId: st.id,
          eventKey: `score10:${st.id}:${examKey}`,
          sourceType: 'score_10',
          amount: 20,
          bypassCap: false,
          dateOverride: today
        });
        taskXp += hs.granted;
      } else if (scoreOn10 >= 8) {
        const hs = window.GeoV2Core.grantXpEvent(state, {
          studentId: st.id,
          eventKey: `score8:${st.id}:${examKey}`,
          sourceType: 'score_8_plus',
          amount: 10,
          bypassCap: false,
          dateOverride: today
        });
        taskXp += hs.granted;
      }
      earned += taskXp;
      if (Array.isArray(meta.wrongItems) && meta.wrongItems.length) {
        window.GeoV2Core.recordMistakes(state, st.id, meta.wrongItems, today);
      }
    } else {
      taskXp = Math.max(2, Math.round(scoreOn10));
      earned = taskXp;
    }

    const prevAvg = Number(st.avgScore || 0);
    const hadLowScoreBefore = (state.examLogs || []).some((lg) => lg.studentId === st.id && Number(lg.score) < 5);
    const linkedAs = meta.assignmentId ? (state.assignments || []).find((a) => a.id === meta.assignmentId) : null;
    const hideScoreFromStu = Boolean(linkedAs && linkedAs.allowViewScore === false && !linkedAs.revealAnswers);
    st.weeklyPoints += taskXp;
    st.monthlyPoints += taskXp;
    st.completedCount += 1;
    if (!hideScoreFromStu) {
      st.avgScore = Number(((st.avgScore * 3 + scoreOn10) / 4).toFixed(1));
      if (scoreOn10 > st.bestLessonScore || (scoreOn10 === st.bestLessonScore && elapsedSec < st.bestLessonTimeSec)) {
        st.bestLessonScore = Number(scoreOn10.toFixed(2));
        st.bestLessonTimeSec = Math.max(10, Math.round(elapsedSec));
      }
    }
    let completedOnTime = false;
    state.assignments.forEach((as) => {
      // Nếu bài nộp thuộc 1 nhiệm vụ cụ thể (được recordAssignmentSubmission xử lý riêng) thì không cộng trùng lượt
      if (meta.assignmentId && as.id === meta.assignmentId) return;
      // Không cộng nhầm lượt cho các đề kiểm tra theo Ma trận khi học sinh làm đề luyện tự do khác
      if (as.useMatrix && meta.assignmentId !== as.id) return;
      const matchClass = assignmentAppliesToStudent(as, st);
      if (matchClass && (as.type === assignmentType || (isMock && as.type === 'de-thi'))) {
        if (!as.attemptsByStudent || typeof as.attemptsByStudent !== 'object') as.attemptsByStudent = {};
        if (!as.scoresByStudent || typeof as.scoresByStudent !== 'object') as.scoresByStudent = {};
        const prevAtt = Number(as.attemptsByStudent[st.id] || 0);
        const maxAtt = Number(as.maxAttempts || 0);
        if (maxAtt > 0 && prevAtt >= maxAtt) return;
        as.attemptsByStudent[st.id] = prevAtt + 1;
        as.scoresByStudent[st.id] = Math.max(Number(as.scoresByStudent[st.id] || 0), Number(scoreOn10 || 0));

        const targetScore = Number(as.passScore || 0);
        const reachedPass = targetScore <= 0 || Number(scoreOn10 || 0) >= targetScore;
        if (reachedPass && !as.completedBy.includes(st.id)) {
          as.completedBy.push(st.id);
          if (as.deadline >= today) {
            let onTimeXp = 10;
            if (window.GeoV2Core) {
              const ot = window.GeoV2Core.grantXpEvent(state, {
                studentId: st.id,
                eventKey: `ontime:${st.id}:${as.id}`,
                sourceType: 'on_time',
                amount: 10,
                bypassCap: false,
                dateOverride: today
              });
              onTimeXp = ot.granted;
            }
            st.attendancePoints += onTimeXp;
            st.weeklyPoints += onTimeXp;
            st.monthlyPoints += onTimeXp;
            earned += onTimeXp;
            completedOnTime = true;
          }
        }
      }
    });
    // Tự động mở khóa 6 Huy hiệu Đặc biệt theo thành tích thực tế
    if (scoreOn10 >= 8 && !st.badges.includes('speed')) {
      st.badges.push('speed');
    }
    if (assignmentType === 'dung-sai' && scoreOn10 >= 9 && !st.badges.includes('tfmaster')) {
      st.badges.push('tfmaster');
    }
    if (assignmentType === 'tra-loi-ngan' && scoreOn10 >= 8.5 && !st.badges.includes('calc_master')) {
      st.badges.push('calc_master');
    }
    if (prevAvg > 0 && scoreOn10 - prevAvg >= 2.0 && !st.badges.includes('breakthrough')) {
      st.badges.push('breakthrough');
    }
    if (hadLowScoreBefore && scoreOn10 >= 6.5 && !st.badges.includes('never_give_up')) {
      st.badges.push('never_give_up');
    }
    if (!Array.isArray(state.examLogs)) state.examLogs = [];
    const now = new Date();
    const timeStr = [now.getHours(), now.getMinutes()].map((n) => String(n).padStart(2, '0')).join(':');
    const startMs = Date.now() - Math.max(5, Math.round(elapsedSec || 0)) * 1000;
    const startDt = new Date(startMs);
    const startTimeStr = [startDt.getHours(), startDt.getMinutes()].map((n) => String(n).padStart(2, '0')).join(':');
    const logEntry = {
      id: 'exlog-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
      studentId: st.id,
      accountId: st.accountId,
      studentName: st.name,
      className: st.className,
      examKey: meta.examKey || assignmentType || 'trac-nghiem',
      examTitle: meta.examTitle || (assignmentType === 'dung-sai' ? 'Bài kiểm tra Đúng / Sai' : assignmentType === 'tra-loi-ngan' ? 'Bài kiểm tra Trả lời ngắn' : 'Bài kiểm tra Trắc nghiệm'),
      type: assignmentType || 'trac-nghiem',
      score: Number(scoreOn10),
      elapsedSec: Math.max(5, Math.round(elapsedSec || 0)),
      date: today,
      startTime: startTimeStr,
      time: timeStr,
      createdAtMs: Date.now(),
      violationCount: Number(meta.violationCount || 0)
    };
    state.examLogs.unshift(logEntry);
    if (state.examLogs.length > 600) state.examLogs = state.examLogs.slice(0, 600);

    // Tự động lưu kết quả đề kiểm tra thành 1 file kết quả riêng để Giáo viên đồng bộ vào Sổ điểm
    if (!Array.isArray(state.examResultFiles)) state.examResultFiles = [];
    const safeSlug = String(logEntry.examTitle || logEntry.examKey)
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[đĐ]/g, 'd')
      .replace(/[^a-zA-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 48);
    let resFile = state.examResultFiles.find((f) => f.examKey === logEntry.examKey || (f.examTitle && f.examTitle === logEntry.examTitle));
    if (!resFile) {
      resFile = {
        id: 'exfile-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
        examKey: logEntry.examKey,
        examTitle: logEntry.examTitle,
        fileName: `KQ_${safeSlug || 'De_kiem_tra'}.xls`,
        updatedAt: today + ' ' + timeStr,
        records: {}
      };
      state.examResultFiles.unshift(resFile);
    }
    const stuKey = String(st.accountId || st.id);
    resFile.updatedAt = today + ' ' + timeStr;
    resFile.examTitle = logEntry.examTitle;
    if (!resFile.records || typeof resFile.records !== 'object') resFile.records = {};
    resFile.records[stuKey] = {
      studentId: st.id,
      accountId: st.accountId,
      name: st.name,
      className: st.className,
      score: Number(scoreOn10),
      date: today,
      time: timeStr,
      elapsedSec: logEntry.elapsedSec
    };

    markDailyActivity('practicedQuiz');
    save();
    return { earned, completedOnTime };
  }

  function recordTheoryCompletionWithCheck(lessonId, lessonTitle) {
    const st = getCurrentStudent();
    if (!st || !lessonId) return { ok: false, xpGranted: 0, attendanceXp: 0, duplicate: false };
    const today = (window.GeoV2Core && window.GeoV2Core.getVietnamDate()) || getToday();
    const attRes = checkInToday(`theory:${lessonId}`);
    let theoryXp = 0;
    let duplicate = false;
    let capped = false;
    if (window.GeoV2Core) {
      const res = window.GeoV2Core.grantXpEvent(state, {
        studentId: st.id,
        eventKey: `theory_check:${st.id}:${lessonId}`,
        sourceType: 'theory_check',
        amount: 10,
        bypassCap: false,
        dateOverride: today,
        meta: { lessonId, lessonTitle: lessonTitle || '' }
      });
      theoryXp = res.granted;
      duplicate = res.duplicate;
      capped = Boolean(res.capped);
    } else {
      theoryXp = 10;
    }
    if (theoryXp > 0) {
      st.weeklyPoints += theoryXp;
      st.monthlyPoints += theoryXp;
    }
    markDailyActivity('studiedTheory');
    save();
    return {
      ok: true,
      xpGranted: theoryXp,
      attendanceXp: attRes.earned || 0,
      duplicate,
      capped,
      totalEarned: theoryXp + (attRes.earned || 0)
    };
  }

  function recordTheoryVisit(lesson) {
    if (!lesson || state.role !== 'student') return;
    const st = getCurrentStudent();
    if (!st) return;
    if (!Array.isArray(state.theoryLogs)) state.theoryLogs = [];
    const today = getToday();
    const now = new Date();
    const timeStr = [now.getHours(), now.getMinutes()].map((n) => String(n).padStart(2, '0')).join(':');
    const existing = state.theoryLogs.find(
      (x) => (x.studentId === st.id || (x.accountId && x.accountId === st.accountId)) && x.lessonId === lesson.id && x.date === today
    );
    if (existing) {
      existing.views = (existing.views || 1) + 1;
      existing.time = timeStr;
      existing.lessonTitle = lesson.title;
      existing.accountId = st.accountId;
      existing.durationSec = existing.durationSec || 5;
      existing.readPercent = Math.max(existing.readPercent || 0, 15);
    } else {
      state.theoryLogs.unshift({
        studentId: st.id,
        accountId: st.accountId,
        lessonId: lesson.id,
        lessonTitle: lesson.title,
        grade: lesson.grade || st.grade || '12',
        date: today,
        time: timeStr,
        views: 1,
        durationSec: 5,
        readPercent: 15
      });
      if (state.theoryLogs.length > 800) state.theoryLogs = state.theoryLogs.slice(0, 800);
    }
    markDailyActivity('studiedTheory');
    save();
  }

  function updateTheoryEngagement(lessonId, addSeconds, readPercent) {
    if (!lessonId || state.role !== 'student') return;
    const st = getCurrentStudent();
    if (!st || !Array.isArray(state.theoryLogs)) return;
    const today = getToday();
    const rec = state.theoryLogs.find(
      (x) => (x.studentId === st.id || (x.accountId && x.accountId === st.accountId)) && x.lessonId === lessonId && x.date === today
    );
    if (!rec) return;
    if (addSeconds > 0) {
      rec.durationSec = (rec.durationSec || 0) + Math.round(addSeconds);
    }
    if (typeof readPercent === 'number' && !isNaN(readPercent)) {
      rec.readPercent = Math.max(rec.readPercent || 0, Math.min(100, Math.round(readPercent)));
    }
    save();
  }

  function getLessonReportRows(lessonId, lessonTitle) {
    const logs = state.theoryLogs || [];
    return (state.students || []).map((s) => {
      const matched = logs.filter(
        (x) =>
          (x.studentId === s.id || (x.accountId && String(x.accountId) === String(s.accountId))) &&
          (x.lessonId === lessonId || (lessonTitle && x.lessonTitle === lessonTitle))
      );
      if (!matched.length) {
        return {
          student: s,
          done: false,
          lastDate: '',
          lastTime: '',
          durationSec: 0,
          readPercent: 0,
          views: 0
        };
      }
      const latest = matched[0];
      const totalViews = matched.reduce((acc, x) => acc + (x.views || 1), 0);
      const totalDurationSec = matched.reduce((acc, x) => acc + (x.durationSec || 60), 0);
      const maxReadPercent = Math.max(...matched.map((x) => x.readPercent || 50));
      return {
        student: s,
        done: true,
        lastDate: latest.date || '',
        lastTime: latest.time || '',
        durationSec: totalDurationSec,
        readPercent: Math.min(100, maxReadPercent),
        views: totalViews
      };
    });
  }

  function getExamReportRows(examKey, examTitle, fallbackType) {
    const logs = state.examLogs || [];
    return (state.students || []).map((s) => {
      const matched = logs.filter((x) => {
        const sameStu = x.studentId === s.id || (x.accountId && String(x.accountId) === String(s.accountId));
        if (!sameStu) return false;
        if (examKey && x.examKey) return x.examKey === examKey;
        if (examTitle && x.examTitle === examTitle) return true;
        if (fallbackType && x.type === fallbackType) return true;
        return false;
      });
      if (!matched.length) {
        return {
          student: s,
          done: false,
          lastDate: '',
          startTime: '',
          lastTime: '',
          durationSec: 0,
          attempts: 0,
          bestScore: null,
          lastScore: null,
          violationCount: 0
        };
      }
      const latest = matched[0];
      const bestScore = Math.max(...matched.map((x) => Number(x.score) || 0));
      const totalVio = matched.reduce((acc, x) => acc + (Number(x.violationCount) || 0), 0);
      return {
        student: s,
        done: true,
        lastDate: latest.date || '',
        startTime: latest.startTime || latest.time || '',
        lastTime: latest.time || '',
        durationSec: latest.elapsedSec || 0,
        attempts: matched.length,
        bestScore,
        lastScore: Number(latest.score) || 0,
        violationCount: totalVio
      };
    });
  }

  function getDailyActivity(studentId, dateStr) {
    const sid = studentId || getCurrentStudent().id;
    const d = dateStr || getToday();
    if (!state.dailyActivity || typeof state.dailyActivity !== 'object') {
      state.dailyActivity = {};
    }
    const key = `${sid}_${d}`;
    if (!state.dailyActivity[key]) {
      state.dailyActivity[key] = { studiedTheory: false, practicedQuiz: false, exploredAtlat: false };
    }
    return state.dailyActivity[key];
  }

  function markDailyActivity(field) {
    const act = getDailyActivity();
    if (act[field]) return false;
    act[field] = true;
    save();
    return true;
  }

  function assignmentAppliesToStudent(as, student) {
    if (!as || !student) return false;
    const stuCls = normalizeClassName(student.className);
    if (!stuCls) return false;
    if (Array.isArray(as.targetClasses) && as.targetClasses.length) {
      if (as.targetClasses.some((c) => String(c || '').trim().toLowerCase() === 'tất cả')) return true;
      return as.targetClasses.some((c) => normalizeClassName(c) === stuCls);
    }
    const rawCls = String(as.className || '').trim();
    if (!rawCls) return false;
    if (rawCls.toLowerCase() === 'tất cả') return true;
    return rawCls
      .split(/[,;]+/)
      .map((c) => normalizeClassName(c))
      .filter(Boolean)
      .includes(stuCls);
  }

  function getPendingAssignmentsFor(student) {
    return state.assignments.filter((as) => {
      const applies = assignmentAppliesToStudent(as, student);
      return applies && !as.completedBy.includes(student.id);
    });
  }

  const STUDENTS_UNDO_LS_KEY = 'geo_students_undo_backup_v1';

  function saveStudentsUndoSnapshot(reason = '') {
    try {
      const snap = {
        savedAt: Date.now(),
        reason: String(reason || ''),
        classes: Array.isArray(state.classes) ? [...state.classes] : [],
        students: JSON.parse(JSON.stringify(state.students || []))
      };
      localStorage.setItem(STUDENTS_UNDO_LS_KEY, JSON.stringify(snap));
    } catch (_) {}
  }

  function hasStudentsUndoSnapshot() {
    try {
      const raw = localStorage.getItem(STUDENTS_UNDO_LS_KEY);
      if (!raw) return false;
      const parsed = JSON.parse(raw);
      return Boolean(parsed && Array.isArray(parsed.students) && parsed.students.length > 0);
    } catch (_) {
      return false;
    }
  }

  function undoLastStudentAccountsChange() {
    try {
      const raw = localStorage.getItem(STUDENTS_UNDO_LS_KEY);
      if (!raw) return { ok: false, message: 'Chưa có bản lưu hoàn tác nào trước đó.' };
      const snap = JSON.parse(raw);
      if (!snap || !Array.isArray(snap.students) || !snap.students.length) {
        return { ok: false, message: 'Bản lưu hoàn tác trống.' };
      }
      state.students = snap.students;
      if (Array.isArray(snap.classes) && snap.classes.length) {
        state.classes = snap.classes;
      } else {
        state.classes = getUniqueClasses();
      }
      if (!state.students.some((s) => s.id === state.currentStudentId) && state.students[0]) {
        state.currentStudentId = state.students[0].id;
      }
      save();
      broadcastMonitorUpdate('school_data_update', 'undo_students');
      pushCloudSchoolData();
      return { ok: true, count: state.students.length, classesCount: getUniqueClasses().length };
    } catch (_) {
      return { ok: false, message: 'Không đọc được bản lưu hoàn tác.' };
    }
  }

  function restoreBuiltinStudentAccounts() {
    const pub = (typeof window !== 'undefined' && window.PUBLISHED_SCHOOL_DATA) || BUILTIN_PUBLISHED_DATA;
    if (!pub || !Array.isArray(pub.students) || !pub.students.length) {
      return { ok: false, message: 'Không tìm thấy danh sách học sinh gốc trong hệ thống.' };
    }
    saveStudentsUndoSnapshot('before_restore_builtin');
    const curById = new Map((state.students || []).map((s) => [s.id, s]));
    const curByAcc = new Map((state.students || []).map((s) => [String(s.accountId || ''), s]));

    state.students = pub.students.map((orig) => {
      const prev = curById.get(orig.id) || curByAcc.get(String(orig.accountId || ''));
      const base = JSON.parse(JSON.stringify(orig));
      if (prev) {
        if (Array.isArray(prev.attendanceDates) && prev.attendanceDates.length > (base.attendanceDates || []).length) {
          base.attendanceDates = prev.attendanceDates;
          base.attendanceTimes = prev.attendanceTimes || base.attendanceTimes || {};
        }
        base.attendancePoints = Math.max(Number(base.attendancePoints || 0), Number(prev.attendancePoints || 0));
        base.weeklyPoints = Math.max(Number(base.weeklyPoints || 0), Number(prev.weeklyPoints || 0));
        base.monthlyPoints = Math.max(Number(base.monthlyPoints || 0), Number(prev.monthlyPoints || 0));
        base.completedCount = Math.max(Number(base.completedCount || 0), Number(prev.completedCount || 0));
        base.bestLessonScore = Math.max(Number(base.bestLessonScore || 0), Number(prev.bestLessonScore || 0));
        if (prev.avgScore && !base.avgScore) base.avgScore = prev.avgScore;
      }
      return base;
    });
    state.classes = Array.isArray(pub.classes) && pub.classes.length
      ? [...pub.classes]
      : Array.from(new Set(state.students.map((s) => s.className))).sort();
    if (!state.students.some((s) => s.id === state.currentStudentId) && state.students[0]) {
      state.currentStudentId = state.students[0].id;
    }
    save();
    broadcastMonitorUpdate('school_data_update', 'restore_builtin_students');
    pushCloudSchoolData();
    return { ok: true, count: state.students.length, classesCount: state.classes.length };
  }

  function addStudentWithCreds(name, className, stt, yearPrefix = '27') {
    saveStudentsUndoSnapshot('add_single');
    const creds = generateStudentCredentials(name, className, stt, yearPrefix);
    const existing = state.students.find((s) => s.accountId === creds.accountId);
    if (existing) {
      existing.name = name.trim();
      existing.className = creds.className;
      existing.grade = creds.grade;
      existing.stt = creds.stt;
      existing.password = creds.password;
      save();
      broadcastMonitorUpdate('school_data_update', creds.accountId);
      scheduleCloudSchoolPublish();
      return { student: existing, updated: true };
    }
    const st = {
      id: 'hs-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
      stt: creds.stt,
      accountId: creds.accountId,
      password: creds.password,
      name: name.trim(),
      className: creds.className,
      grade: creds.grade,
      attendanceDates: [],
      attendancePoints: 0,
      weeklyPoints: 0,
      monthlyPoints: 0,
      completedCount: 0,
      bestLessonScore: 0,
      bestLessonTimeSec: 0,
      avgScore: 0,
      badges: []
    };
    state.students.push(st);
    save();
    broadcastMonitorUpdate('school_data_update', creds.accountId);
    scheduleCloudSchoolPublish();
    return { student: st, updated: false };
  }

  function bulkUpsertStudents(parsedRecords) {
    saveStudentsUndoSnapshot('bulk_upsert');
    let created = 0;
    let updated = 0;
    parsedRecords.forEach((rec) => {
      if (!Array.isArray(state.classes)) state.classes = [];
      const cleanCls = normalizeClassName(rec.className);
      if (cleanCls && !state.classes.includes(cleanCls)) state.classes.push(cleanCls);
      const existing = state.students.find((s) => s.accountId === rec.accountId);
      if (existing) {
        existing.name = rec.name;
        existing.className = rec.className;
        existing.grade = rec.grade;
        existing.stt = rec.stt;
        existing.password = rec.password;
        updated++;
      } else {
        state.students.push({
          id: 'hs-' + Date.now() + '-' + Math.floor(Math.random() * 100000),
          stt: rec.stt,
          accountId: rec.accountId,
          password: rec.password,
          name: rec.name,
          className: rec.className,
          grade: rec.grade,
          attendanceDates: [],
          attendancePoints: 0,
          weeklyPoints: 0,
          monthlyPoints: 0,
          completedCount: 0,
          bestLessonScore: 0,
          bestLessonTimeSec: 0,
          avgScore: 0,
          badges: []
        });
        created++;
      }
    });
    save();
    broadcastMonitorUpdate('school_data_update', 'bulk_students');
    scheduleCloudSchoolPublish();
    return { created, updated };
  }

  function deleteStudent(id) {
    if (state.students.length <= 1) return false;
    state.students = state.students.filter((s) => s.id !== id);
    if (state.currentStudentId === id) {
      state.currentStudentId = state.students[0].id;
    }
    save();
    broadcastMonitorUpdate('school_data_update', 'delete_student');
    scheduleCloudSchoolPublish();
    return true;
  }

  function getUniqueClasses() {
    const set = new Set(state.classes || []);
    state.students.forEach((s) => set.add(s.className));
    return Array.from(set).sort();
  }

  function addClass(rawName) {
    const clean = normalizeClassName(rawName);
    if (!clean) return null;
    if (!Array.isArray(state.classes)) state.classes = [];
    if (!state.classes.includes(clean)) {
      state.classes.push(clean);
      save();
      broadcastMonitorUpdate('school_data_update', 'add_class_' + clean);
      scheduleCloudSchoolPublish();
    }
    return clean;
  }

  function deleteClass(className) {
    state.classes = (state.classes || []).filter((c) => c !== className);
    save();
    broadcastMonitorUpdate('school_data_update', 'del_class_' + className);
    scheduleCloudSchoolPublish();
  }

  function addCustomLesson(lessonObj) {
    if (!Array.isArray(state.customLessons)) state.customLessons = [];
    if (Array.isArray(state.deletedLessonIds)) {
      state.deletedLessonIds = state.deletedLessonIds.filter((x) => x !== lessonObj.id);
    }
    state.customLessons.unshift(lessonObj);
    save();
    broadcastMonitorUpdate('school_data_update', lessonObj.id);
    scheduleCloudSchoolPublish();
    return lessonObj;
  }

  function deleteCustomLesson(id) {
    if (!Array.isArray(state.deletedLessonIds)) state.deletedLessonIds = [];
    if (id && !state.deletedLessonIds.includes(id)) state.deletedLessonIds.push(id);
    state.customLessons = (state.customLessons || []).filter((l) => l.id !== id);
    save();
    broadcastMonitorUpdate('school_data_update', id);
    pushCloudSchoolData();
  }

  function addCustomExam(examObj) {
    if (!Array.isArray(state.customExams)) state.customExams = [];
    if (Array.isArray(state.deletedExamIds)) {
      state.deletedExamIds = state.deletedExamIds.filter((x) => x !== examObj.id);
    }
    state.deletedExamIdsUpdatedAt = Date.now();
    state.customExams.unshift(examObj);
    save();
    broadcastMonitorUpdate('school_data_update', examObj.id);
    pushCloudSchoolData();
    return examObj;
  }

  function deleteCustomExam(id, customTitle = '') {
    if (!Array.isArray(state.deletedExamIds)) state.deletedExamIds = [];
    if (id && !state.deletedExamIds.includes(id)) state.deletedExamIds.push(id);
    state.deletedExamIdsUpdatedAt = Date.now();
    const removed = (state.customExams || []).find((e) => e.id === id);
    state.customExams = (state.customExams || []).filter((e) => e.id !== id);
    if (state.contentApprovals && id) delete state.contentApprovals['exam:' + id];
    const logTitle = (removed && removed.title) || customTitle || id;
    if (window.GeoV2Core && window.GeoV2Core.appendAuditLog && logTitle) {
      window.GeoV2Core.appendAuditLog(state, 'Giáo viên', 'DELETE_EXAM', `Xóa đề thi "${logTitle}"`);
    }
    save();
    broadcastMonitorUpdate('school_data_update', id);
    pushCloudSchoolData();
  }

  function restoreDeletedExamIds(ids) {
    if (!Array.isArray(state.deletedExamIds)) state.deletedExamIds = [];
    const target = Array.isArray(ids) && ids.length
      ? new Set(ids)
      : new Set(['arch-2025-mh', 'arch-2024-tn', 'arch-chuyende-tn', 'arch-chuyende-kt', '__builtin_mock__']);
    state.deletedExamIds = state.deletedExamIds.filter((x) => !target.has(x));
    state.deletedExamIdsUpdatedAt = Date.now();
    save();
    broadcastMonitorUpdate('school_data_update', 'restore_exams');
    pushCloudSchoolData();
  }

  function addBankBatch(kind, items, meta = {}) {
    const keyMap = { mcq: 'customMcqBank', tf: 'customTfBank', sa: 'customSaBank' };
    const key = keyMap[kind];
    if (!key || !Array.isArray(items) || !items.length) return [];
    if (!Array.isArray(state[key])) state[key] = [];
    const batchId = meta.batchId || `b${kind}-${Date.now()}`;
    const stamped = items.map((q, idx) =>
      Object.assign({}, q, {
        id: q.id || `${batchId}-${idx + 1}`,
        batchId,
        batchTitle: meta.batchTitle || q.topic || 'Bộ câu hỏi giáo viên',
        uploadedAt: getToday()
      })
    );
    state[key] = [...stamped, ...state[key]];
    save();
    broadcastMonitorUpdate('school_data_update', batchId);
    scheduleCloudSchoolPublish();
    return stamped;
  }

  function deleteBankBatch(kind, batchId) {
    const keyMap = { mcq: 'customMcqBank', tf: 'customTfBank', sa: 'customSaBank' };
    const key = keyMap[kind];
    if (!key) return;
    state[key] = (state[key] || []).filter((q) => q.batchId !== batchId);
    save();
    broadcastMonitorUpdate('school_data_update', batchId);
    scheduleCloudSchoolPublish();
  }

  function saveCustomMatrix(matrixObj) {
    if (!matrixObj) return null;
    if (!Array.isArray(state.customMatrices)) state.customMatrices = [];
    const idx = state.customMatrices.findIndex((m) => m.id === matrixObj.id);
    if (idx >= 0) state.customMatrices[idx] = matrixObj;
    else state.customMatrices.unshift(matrixObj);
    save();
    broadcastMonitorUpdate('school_data_update', matrixObj.id);
    scheduleCloudSchoolPublish();
    return matrixObj;
  }

  function deleteCustomMatrix(id) {
    state.customMatrices = (state.customMatrices || []).filter((m) => m.id !== id);
    save();
    broadcastMonitorUpdate('school_data_update', id);
    scheduleCloudSchoolPublish();
  }

  function broadcastMonitorUpdate(type = 'live_update', examKey = '') {
    try {
      if (typeof BroadcastChannel !== 'undefined') {
        const ch = new BroadcastChannel('diali_live_monitor');
        ch.postMessage({ type, examKey, ts: Date.now() });
        ch.close();
      }
    } catch (e) {}
  }

  function recordExamViolation({ sessionId, examTitle, reason, deviceInfo = '', category = 'tab_switch', autoLocked = false }) {
    if (!Array.isArray(state.examViolations)) state.examViolations = [];
    const st = getCurrentStudent();
    if (!st) return null;
    const now = new Date();
    const timeStr = [now.getHours(), now.getMinutes(), now.getSeconds()]
      .map((n) => String(n).padStart(2, '0'))
      .join(':');
    const today = getToday();

    let rec = state.examViolations.find((v) => v.sessionId === sessionId && v.studentId === st.id);
    if (!rec) {
      rec = {
        id: 'vio-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
        sessionId: sessionId || 'sess-' + Date.now(),
        studentId: st.id,
        studentName: st.name,
        accountId: st.accountId,
        className: st.className,
        examTitle: examTitle || 'Đề thi thử Địa lí (35 phút)',
        deviceInfo: deviceInfo || '',
        date: today,
        lastTime: timeStr,
        count: 0,
        events: [],
        examScore: null,
        deductedPoints: 0,
        finalScore: null,
        autoLocked: false,
        status: 'pending' // 'pending' | 'penalized' | 'dismissed'
      };
      state.examViolations.unshift(rec);
    }

    rec.count += 1;
    rec.lastTime = timeStr;
    if (deviceInfo) rec.deviceInfo = deviceInfo;
    if (autoLocked) rec.autoLocked = true;
    rec.events.push({
      time: timeStr,
      reason: reason || 'Mở tab khác / Rời màn hình làm bài',
      category: category || 'tab_switch',
      deviceInfo: deviceInfo || rec.deviceInfo || ''
    });

    // Đẩy thông báo đỏ khẩn cấp về bảng thông báo của Giáo viên
    state.notificationsRead = false;
    state.customNotifications = (state.customNotifications || []).filter(
      (n) => n.violationId !== rec.id
    );
    state.customNotifications.unshift({
      id: 'n-vio-' + Date.now(),
      violationId: rec.id,
      title: `🚨 PHẠM QUY THI (${rec.count} lần): ${st.name} (${st.className})`,
      meta: `${rec.examTitle} · Lúc ${timeStr} · ${reason || 'Chuyển tab / tra cứu ngoài'}${rec.deviceInfo ? ' · ' + rec.deviceInfo : ''}`,
      level: 'overdue',
      actionRoute: 'giao-vien'
    });
    save();
    broadcastMonitorUpdate('violation_update', rec.id);
    return rec;
  }

  function attachScoreToViolation(violationId, rawScore, autoLocked = false) {
    if (!violationId || !Array.isArray(state.examViolations)) return null;
    const rec = state.examViolations.find((v) => v.id === violationId);
    if (!rec) return null;
    rec.examScore = Number(rawScore);
    if (autoLocked) rec.autoLocked = true;
    if (rec.status === 'penalized') {
      rec.finalScore = Math.max(0, Number((rec.examScore - rec.deductedPoints).toFixed(2)));
    }
    save();
    broadcastMonitorUpdate('violation_update', rec.id);
    return rec;
  }

  function applyViolationPenalty(violationId, deductAmount) {
    if (!Array.isArray(state.examViolations)) return null;
    const rec = state.examViolations.find((v) => v.id === violationId);
    if (!rec) return null;
    const deduct = Math.max(0, Number(deductAmount) || 0);
    const prevDeduct = rec.status === 'penalized' ? rec.deductedPoints : 0;
    const diff = deduct - prevDeduct;

    rec.deductedPoints = deduct;
    rec.status = 'penalized';
    if (rec.examScore !== null && rec.examScore !== undefined) {
      rec.finalScore = Math.max(0, Number((rec.examScore - deduct).toFixed(2)));
    }

    // Gỡ thông báo đỏ chưa xử lí của bản ghi này
    state.customNotifications = (state.customNotifications || []).filter((n) => n.violationId !== violationId);

    // Trừ điểm trực tiếp vào hồ sơ học sinh (Điểm tuần, Điểm tháng & Điểm TB)
    const student = state.students.find((s) => s.id === rec.studentId);
    if (student && diff !== 0) {
      const bxhPenalty = Math.round(diff * 4); // VD: trừ 1đ bài thi -> trừ 4đ BXH
      student.weeklyPoints = Math.max(0, student.weeklyPoints - bxhPenalty);
      student.monthlyPoints = Math.max(0, student.monthlyPoints - bxhPenalty);
      student.avgScore = Math.max(0, Number((student.avgScore - diff * 0.25).toFixed(1)));
    }
    save();
    broadcastMonitorUpdate('violation_update', violationId);
    return rec;
  }

  function dismissViolation(violationId) {
    if (!Array.isArray(state.examViolations)) return;
    const rec = state.examViolations.find((v) => v.id === violationId);
    if (rec) {
      rec.status = 'dismissed';
      state.customNotifications = (state.customNotifications || []).filter((n) => n.violationId !== violationId);
      save();
      broadcastMonitorUpdate('violation_update', violationId);
    }
  }

  function deleteViolation(violationId) {
    state.examViolations = (state.examViolations || []).filter((v) => v.id !== violationId);
    state.customNotifications = (state.customNotifications || []).filter((n) => n.violationId !== violationId);
    save();
    broadcastMonitorUpdate('violation_update', violationId);
  }

  function clearResolvedViolations() {
    const before = (state.examViolations || []).length;
    const keepIds = new Set();
    state.examViolations = (state.examViolations || []).filter((v) => {
      const keep = v.status === 'pending';
      if (keep) keepIds.add(v.id);
      return keep;
    });
    state.customNotifications = (state.customNotifications || []).filter(
      (n) => !n.violationId || keepIds.has(n.violationId)
    );
    save();
    broadcastMonitorUpdate('violation_update', '');
    return before - state.examViolations.length;
  }

  function createAssignment({
    title,
    grade = '12',
    itemCategory = 'exam',
    lessonId = '',
    className,
    targetClasses,
    type,
    startDate,
    startTime = '07:00',
    deadline,
    deadlineTime = '23:59',
    durationMinutes = 35,
    maxAttempts = 1,
    allowRetake = false,
    allowViewScore = false,
    gradebookCol = 'tx1',
    scoreWeights = null,
    passScore = 5,
    useMatrix = false,
    matrixId = '',
    matrixSnapshot = null,
    questionSource = 'teacher_priority',
    deliveryMode = 'per_student',
    fixedExamSnapshot = null,
    enableAntiCheat = true,
    antiCheatMaxLock = 3,
    advancedMonitor = null,
    revealAnswers = false,
    note = '',
    channels
  }) {
    const clsList = Array.isArray(targetClasses) && targetClasses.length
      ? targetClasses
      : [className || 'Tất cả'];
    const displayCls = clsList.includes('Tất cả') ? 'Tất cả' : clsList.join(', ');
    const cleanAllowRetake = Boolean(allowRetake);
    const cleanAttempts = cleanAllowRetake ? Math.max(0, Math.round(Number(maxAttempts) || 0)) : 1;
    const cleanPass = Math.max(0, Math.min(10, Number(Number(passScore || 0).toFixed(1))));
    const cleanDuration = Math.max(5, Math.min(180, Math.round(Number(durationMinutes) || 35)));
    const cleanMaxLock = Math.max(0, Math.round(Number(antiCheatMaxLock) || 0));
    const sw = scoreWeights && typeof scoreWeights === 'object'
      ? {
          p1: Math.max(0, Number(Number(scoreWeights.p1 ?? 4.5).toFixed(2))),
          p2: Math.max(0, Number(Number(scoreWeights.p2 ?? 4.0).toFixed(2))),
          p3: Math.max(0, Number(Number(scoreWeights.p3 ?? 1.5).toFixed(2)))
        }
      : { p1: 4.5, p2: 4.0, p3: 1.5 };
    const advMon = advancedMonitor && typeof advancedMonitor === 'object'
      ? {
          web: Boolean(advancedMonitor.web !== false),
          app: Boolean(advancedMonitor.app !== false),
          scanApps: Boolean(advancedMonitor.scanApps !== false),
          scanTabScreen: Boolean(advancedMonitor.scanTabScreen !== false),
          scanScreenshot: Boolean(advancedMonitor.scanScreenshot !== false)
        }
      : { web: true, app: true, scanApps: true, scanTabScreen: true, scanScreenshot: true };
    const cleanGbCol = GRADEBOOK_COLS.some((c) => c.key === gradebookCol) ? gradebookCol : 'tx1';
    const cleanCat = itemCategory === 'lesson' || type === 'ly-thuyet' ? 'lesson' : 'exam';
    const as = {
      id: 'as-' + Date.now(),
      title: title.trim(),
      grade: String(grade || '12'),
      itemCategory: cleanCat,
      lessonId: String(lessonId || ''),
      className: displayCls,
      targetClasses: clsList,
      type,
      startDate: startDate || getToday(),
      startTime: startTime || '07:00',
      deadline,
      deadlineTime: deadlineTime || '23:59',
      durationMinutes: cleanDuration,
      maxAttempts: cleanAttempts,
      allowRetake: cleanAllowRetake,
      allowViewScore: Boolean(allowViewScore),
      gradebookCol: cleanGbCol,
      scoreWeights: sw,
      passScore: cleanPass,
      useMatrix: Boolean(useMatrix),
      matrixId: matrixId || '',
      matrixSnapshot: matrixSnapshot ? JSON.parse(JSON.stringify(matrixSnapshot)) : null,
      questionSource: questionSource || 'teacher_priority',
      deliveryMode: deliveryMode || 'per_student',
      fixedExamSnapshot: fixedExamSnapshot ? JSON.parse(JSON.stringify(fixedExamSnapshot)) : null,
      enableAntiCheat: Boolean(enableAntiCheat),
      antiCheatMaxLock: cleanMaxLock,
      advancedMonitor: advMon,
      revealAnswers: Boolean(revealAnswers),
      note: String(note || '').trim(),
      channels: Array.isArray(channels) && channels.length ? channels : ['Web'],
      createdAt: getToday(),
      completedBy: [],
      attemptsByStudent: {},
      scoresByStudent: {},
      submissionsByStudent: {}
    };
    state.assignments.unshift(as);
    state.notificationsRead = false;
    state.customNotifications.unshift({
      id: 'n-' + Date.now(),
      title: `Bài kiểm tra mới (${displayCls}): ${as.title}`,
      meta: `Mở: ${as.startDate} ${as.startTime} → Đóng: ${deadline} ${as.deadlineTime} · ${cleanDuration}p · ${cleanAttempts === 1 ? '1 lần duy nhất' : cleanAttempts ? `Tối đa ${cleanAttempts} lần` : 'Được làm lại'}${as.enableAntiCheat ? ' · 🛡️ Giám sát' : ''}`,
      level: 'urgent'
    });
    if (window.GeoV2Core && window.GeoV2Core.appendAuditLog) {
      window.GeoV2Core.appendAuditLog(
        state,
        'Giáo viên',
        'CREATE_ASSIGNMENT',
        `Giao "${as.title}" cho ${displayCls} (Khối ${as.grade}, ${cleanDuration}p, điểm ${sw.p1}-${sw.p2}-${sw.p3}, cột ${cleanGbCol.toUpperCase()})`
      );
    }
    save();
    broadcastMonitorUpdate('assignment_update', as.id);
    pushCloudSchoolData();
    return as;
  }

  function toggleAssignmentRevealAnswers(assignmentId, revealBool) {
    const as = (state.assignments || []).find((a) => a.id === assignmentId);
    if (!as) return null;
    as.revealAnswers = Boolean(revealBool);
    as.revealedAt = as.revealAnswers ? new Date().toISOString() : null;
    if (as.revealAnswers) {
      state.notificationsRead = false;
      state.customNotifications.unshift({
        id: 'n-rev-' + Date.now(),
        title: `👁️ Cô Trâm đã công bố đáp án: ${as.title}`,
        meta: `Học sinh lớp ${as.className} đã có thể vào xem lại bài làm, đáp án đúng & lời giải chi tiết!`,
        level: 'info'
      });
    }
    if (window.GeoV2Core && window.GeoV2Core.appendAuditLog) {
      window.GeoV2Core.appendAuditLog(
        state,
        'Giáo viên',
        as.revealAnswers ? 'REVEAL_ANSWERS' : 'HIDE_ANSWERS',
        `${as.revealAnswers ? 'Công bố' : 'Khóa lại'} đáp án nhiệm vụ "${as.title}" (${as.className})`
      );
    }
    save();
    broadcastMonitorUpdate('assignment_update', as.id);
    scheduleCloudSchoolPublish();
    return as;
  }

  function recordAssignmentSubmission(assignmentId, studentId, payload = {}) {
    const as = (state.assignments || []).find((a) => a.id === assignmentId);
    const st = studentId ? state.students.find((s) => s.id === studentId) : getCurrentStudent();
    if (!as || !st) return null;
    if (!as.attemptsByStudent) as.attemptsByStudent = {};
    if (!as.scoresByStudent) as.scoresByStudent = {};
    if (!as.submissionsByStudent) as.submissionsByStudent = {};
    if (!Array.isArray(as.completedBy)) as.completedBy = [];

    const prevAttempts = Number(as.attemptsByStudent[st.id] || 0);
    as.attemptsByStudent[st.id] = prevAttempts + 1;
    const score = Number(Number(payload.score || 0).toFixed(2));
    const prevBest = as.scoresByStudent[st.id];
    as.scoresByStudent[st.id] = prevBest !== undefined ? Math.max(Number(prevBest), score) : score;
    const passSc = Number(as.passScore || 0);
    if ((score >= passSc || Number(as.maxAttempts || 0) > 0) && !as.completedBy.includes(st.id)) {
      as.completedBy.push(st.id);
    }
    as.submissionsByStudent[st.id] = {
      attemptNo: as.attemptsByStudent[st.id],
      score,
      elapsedSec: Number(payload.elapsedSec || 0),
      violationCount: Number(payload.violationCount || 0),
      autoLocked: Boolean(payload.autoLocked),
      submittedAt: new Date().toISOString(),
      examSnapshot: payload.examSnapshot || null,
      mcqAnswers: payload.mcqAnswers || {},
      mockTfAnswers: payload.mockTfAnswers || {},
      mockSaAnswers: payload.mockSaAnswers || {}
    };

    // Tự động cập nhật ngay vào File kết quả đề kiểm tra (state.examResultFiles) để GV thấy & tải về ngay!
    if (!Array.isArray(state.examResultFiles)) state.examResultFiles = [];
    const exKey = 'assign-' + as.id;
    const safeSlug = String(as.title || exKey)
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[đĐ]/g, 'd')
      .replace(/[^a-zA-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 48);
    let rf = state.examResultFiles.find((f) => f.examKey === exKey || (f.examTitle && f.examTitle === as.title));
    const nowDt = new Date();
    const todayStr = getToday();
    const timeStr = [nowDt.getHours(), nowDt.getMinutes()].map((n) => String(n).padStart(2, '0')).join(':');
    if (!rf) {
      rf = {
        id: 'exfile-' + exKey,
        examKey: exKey,
        examTitle: as.title,
        fileName: `KQ_${safeSlug || 'Bai_kiem_tra'}.xls`,
        updatedAt: `${todayStr} ${timeStr}`,
        records: {}
      };
      state.examResultFiles.unshift(rf);
    } else {
      rf.updatedAt = `${todayStr} ${timeStr}`;
    }
    const stuKey = String(st.accountId || st.id);
    const prevRec = rf.records[stuKey];
    if (!prevRec || score >= Number(prevRec.score || 0)) {
      rf.records[stuKey] = {
        studentId: st.id,
        accountId: st.accountId,
        name: st.name,
        className: st.className,
        score,
        date: todayStr,
        time: timeStr,
        elapsedSec: Number(payload.elapsedSec || 0),
        violationCount: Number(payload.violationCount || 0)
      };
    }

    // Tự động ghi thẳng điểm bài nộp vào SỔ ĐIỂM (state.gradebook) theo cột điểm GV đã chọn!
    const gbCol = as.gradebookCol && GRADEBOOK_COLS.some((c) => c.key === as.gradebookCol) ? as.gradebookCol : 'tx1';
    if (!state.gradebook || typeof state.gradebook !== 'object') state.gradebook = {};
    if (!state.gradebook[stuKey]) state.gradebook[stuKey] = {};
    const prevGbVal = state.gradebook[stuKey][gbCol];
    if (prevGbVal === '' || prevGbVal === undefined || prevGbVal === null || score >= Number(prevGbVal)) {
      state.gradebook[stuKey][gbCol] = Number(score.toFixed(2));
    }

    save();
    broadcastMonitorUpdate('assignment_update', as.id);
    return as;
  }

  function deleteAssignment(id) {
    const idx = (state.assignments || []).findIndex((a) => a.id === id);
    if (idx < 0) return false;
    const removed = state.assignments.splice(idx, 1)[0];
    if (!Array.isArray(state.deletedAssignmentIds)) state.deletedAssignmentIds = [];
    if (id && !state.deletedAssignmentIds.includes(id)) state.deletedAssignmentIds.push(id);
    if (window.GeoV2Core && window.GeoV2Core.appendAuditLog) {
      window.GeoV2Core.appendAuditLog(state, 'Giáo viên', 'DELETE_ASSIGNMENT', `Xóa nhiệm vụ "${removed.title}"`);
    }
    save();
    broadcastMonitorUpdate('assignment_update', id);
    pushCloudSchoolData();
    return true;
  }

  function resetDemo() {
    state = createDefaultState();
    save();
    return state;
  }

  function importState(jsonObj) {
    if (!jsonObj || !Array.isArray(jsonObj.students)) {
      throw new Error('File JSON không hợp lệ');
    }
    state = Object.assign(createDefaultState(), jsonObj);
    save();
    return state;
  }

  /**
   * Tạo gói dữ liệu chuẩn (school-data.json) để Giáo viên tải lên thư mục data/ trên GitHub/Vercel.
   * Khi học sinh mở web trên điện thoại, hệ thống tự động tải file này về và đồng bộ toàn bộ:
   * Tài khoản HS (ID + mật khẩu), Lớp học, Bài Lý thuyết Word, Đề thi 18-4-6 và Bài tập giao.
   */
  function buildPublishedPayload() {
    return {
      version: 1,
      publishedAt: new Date().toISOString(),
      replaceDemo: true,
      classes: getUniqueClasses(),
      students: (state.students || []).map((s) => ({
        id: s.id,
        stt: s.stt,
        accountId: s.accountId,
        password: s.password,
        name: s.name,
        className: s.className,
        grade: s.grade || extractGradeFromClass(s.className),
        attendanceDates: s.attendanceDates || [],
        attendanceTimes: s.attendanceTimes || {},
        attendancePoints: s.attendancePoints || 0,
        weeklyPoints: s.weeklyPoints || 0,
        monthlyPoints: s.monthlyPoints || 0,
        completedCount: s.completedCount || 0,
        bestLessonScore: s.bestLessonScore || 0,
        bestLessonTimeSec: s.bestLessonTimeSec || 0,
        avgScore: s.avgScore || 0,
        badges: s.badges || []
      })),
      customLessons: state.customLessons || [],
      customExams: state.customExams || [],
      customMcqBank: state.customMcqBank || [],
      customTfBank: state.customTfBank || [],
      customSaBank: state.customSaBank || [],
      customMatrices: state.customMatrices || [],
      deletedExamIds: state.deletedExamIds || [],
      deletedExamIdsUpdatedAt: Number(state.deletedExamIdsUpdatedAt) || Date.now(),
      deletedLessonIds: state.deletedLessonIds || [],
      deletedAssignmentIds: state.deletedAssignmentIds || [],
      cloudSyncConfig: state.cloudSyncConfig || null,
      customGames: state.customGames || [],
      gradebook: state.gradebook || {},
      honorPhotos: state.honorPhotos || {},
      assignments: state.assignments || []
    };
  }

  function getHonorPhoto(studentId) {
    if (!studentId || !state.honorPhotos || typeof state.honorPhotos !== 'object') return '';
    return state.honorPhotos[studentId] || '';
  }

  function setHonorPhoto(studentId, dataUrl) {
    if (!studentId || !dataUrl) return false;
    if (!state.honorPhotos || typeof state.honorPhotos !== 'object') state.honorPhotos = {};
    state.honorPhotos[studentId] = dataUrl;
    save();
    return true;
  }

  function removeHonorPhoto(studentId) {
    if (!studentId || !state.honorPhotos || typeof state.honorPhotos !== 'object') return false;
    delete state.honorPhotos[studentId];
    save();
    return true;
  }

  function mergePublishedPayload(pub, loadedFrom = '') {
    if (!pub || typeof pub !== 'object') return { synced: false, count: 0, loadedFrom: '' };
    try {
      const hasStudents = Array.isArray(pub.students) && pub.students.length > 0;
      const hasLessons = Array.isArray(pub.customLessons) && pub.customLessons.length > 0;
      const hasExams = Array.isArray(pub.customExams) && pub.customExams.length > 0;
      const hasClasses = Array.isArray(pub.classes) && pub.classes.length > 0;
      const hasAssignments = Array.isArray(pub.assignments) && pub.assignments.length > 0;
      const hasDeletes =
        (Array.isArray(pub.deletedExamIds) && pub.deletedExamIds.length > 0) ||
        (Array.isArray(pub.deletedLessonIds) && pub.deletedLessonIds.length > 0) ||
        (Array.isArray(pub.deletedAssignmentIds) && pub.deletedAssignmentIds.length > 0);
      const hasBanks =
        (Array.isArray(pub.customMcqBank) && pub.customMcqBank.length > 0) ||
        (Array.isArray(pub.customTfBank) && pub.customTfBank.length > 0) ||
        (Array.isArray(pub.customSaBank) && pub.customSaBank.length > 0) ||
        (Array.isArray(pub.customMatrices) && pub.customMatrices.length > 0);

      const isCloudSrc = loadedFrom.includes('Cloud') || loadedFrom.includes('Live API');
      // Không bao giờ để file tĩnh cũ (data/school-data.json) ghi đè dữ liệu mới hơn của GV hoặc dữ liệu HS đã đồng bộ từ Cloud
      if (!isCloudSrc) {
        const pubMs = pub.publishedAt ? Date.parse(pub.publishedAt) || 0 : 0;
        const lastSyncMs = state.lastSyncedAt ? Date.parse(state.lastSyncedAt) || 0 : 0;
        const lastEditMs = Number(state.lastLocalEditAt) || 0;
        if (pubMs && ((lastSyncMs && pubMs <= lastSyncMs) || (lastEditMs && pubMs <= lastEditMs))) {
          return { synced: false, count: 0, loadedFrom: '' };
        }
        if (
          state.role === 'teacher' &&
          ((state.students || []).length > (pub.students || []).length ||
            (state.assignments || []).length > (pub.assignments || []).length)
        ) {
          return { synced: false, count: 0, loadedFrom: '' };
        }
      }
      const isCloudAuthoritativeForStudent = isCloudSrc && state.role !== 'teacher';
      const hasCloudAuthoritative =
        isCloudSrc &&
        (Array.isArray(pub.customExams) || Array.isArray(pub.assignments) || Array.isArray(pub.customLessons));

      if (!hasStudents && !hasLessons && !hasExams && !hasClasses && !hasAssignments && !hasDeletes && !hasBanks && !hasCloudAuthoritative) {
        return { synced: false, count: 0, loadedFrom: '' };
      }

      // 1. Gộp danh sách Lớp học
      if (hasClasses) {
        const clsSet = new Set(
          pub.replaceDemo || isCloudAuthoritativeForStudent ? pub.classes : [...(state.classes || []), ...pub.classes]
        );
        state.classes = Array.from(clsSet);
      }

      if (pub.honorPhotos && typeof pub.honorPhotos === 'object') {
        if (!state.honorPhotos || typeof state.honorPhotos !== 'object') state.honorPhotos = {};
        Object.assign(state.honorPhotos, pub.honorPhotos);
      }

      // 2. Gộp danh sách Tài khoản học sinh (giữ nguyên dữ liệu học cá nhân theo accountId trên thiết bị hiện tại)
      if (hasStudents) {
        const localByAcc = new Map();
        (state.students || []).forEach((ls) => {
          if (ls.accountId) localByAcc.set(String(ls.accountId), ls);
        });

        const mergedStudents = pub.students.map((ps, idx) => {
          const accKey = String(ps.accountId || '');
          const local = localByAcc.get(accKey);
          const normGrade = ps.grade || extractGradeFromClass(ps.className);
          if (!local) {
            return Object.assign(
              {
                id: ps.id || 'hs-pub-' + idx + '-' + accKey,
                stt: ps.stt || String(idx + 1).padStart(2, '0'),
                accountId: accKey,
                password: ps.password || 'hs123@',
                name: ps.name,
                className: normalizeClassName(ps.className),
                grade: normGrade,
                attendanceDates: [],
                attendanceTimes: {},
                attendancePoints: 0,
                weeklyPoints: 0,
                monthlyPoints: 0,
                completedCount: 0,
                bestLessonScore: 0,
                bestLessonTimeSec: 0,
                avgScore: 0,
                badges: []
              },
              ps,
              { grade: normGrade, className: normalizeClassName(ps.className) }
            );
          }
          // Gộp tiến độ học của thiết bị hiện tại với dữ liệu mới nhất từ giáo viên
          const mergedDates = Array.from(new Set([...(ps.attendanceDates || []), ...(local.attendanceDates || [])]));
          const mergedBadges = Array.from(new Set([...(ps.badges || []), ...(local.badges || [])]));
          return Object.assign({}, local, ps, {
            id: local.id,
            name: ps.name || local.name,
            className: normalizeClassName(ps.className || local.className),
            grade: normGrade,
            stt: ps.stt || local.stt,
            password: ps.password || local.password,
            attendanceDates: mergedDates,
            attendanceTimes: Object.assign({}, ps.attendanceTimes || {}, local.attendanceTimes || {}),
            attendancePoints: Math.max(ps.attendancePoints || 0, local.attendancePoints || 0),
            weeklyPoints: Math.max(ps.weeklyPoints || 0, local.weeklyPoints || 0),
            monthlyPoints: Math.max(ps.monthlyPoints || 0, local.monthlyPoints || 0),
            completedCount: Math.max(ps.completedCount || 0, local.completedCount || 0),
            bestLessonScore: Math.max(ps.bestLessonScore || 0, local.bestLessonScore || 0),
            bestLessonTimeSec: local.bestLessonTimeSec || ps.bestLessonTimeSec || 0,
            avgScore: local.avgScore || ps.avgScore || 0,
            badges: mergedBadges
          });
        });

        // Nếu chưa đánh dấu replaceDemo và chưa có nguồn Cloud chuẩn -> giữ thêm học sinh cục bộ khác
        if (!pub.replaceDemo && !isCloudAuthoritativeForStudent) {
          const pubAccSet = new Set(pub.students.map((s) => String(s.accountId)));
          (state.students || []).forEach((ls) => {
            if (!pubAccSet.has(String(ls.accountId))) mergedStudents.push(ls);
          });
        }

        state.students = mergedStudents;
        if (!state.students.some((s) => s.id === state.currentStudentId) && state.students.length) {
          state.currentStudentId = state.students[0].id;
        }
      }

      // 3. Gộp danh sách ID bài học / đề thi / nhiệm vụ giáo viên đã xóa
      if (Array.isArray(pub.deletedLessonIds)) {
        state.deletedLessonIds = Array.from(new Set([...(state.deletedLessonIds || []), ...pub.deletedLessonIds]));
      }
      if (Array.isArray(pub.deletedExamIds)) {
        const isCloudSrc = loadedFrom.includes('Cloud') || loadedFrom.includes('Live API');
        const pubDelTs = Number(pub.deletedExamIdsUpdatedAt) || (pub.publishedAt ? Date.parse(pub.publishedAt) || 0 : 0);
        const curDelTs = Number(state.deletedExamIdsUpdatedAt) || 0;
        if (isCloudSrc && pubDelTs >= curDelTs) {
          // Tôn trọng chính xác trạng thái xóa/khôi phục mới nhất từ GV trên Cloud
          state.deletedExamIds = Array.from(new Set(pub.deletedExamIds));
          state.deletedExamIdsUpdatedAt = pubDelTs || Date.now();
        } else {
          // Gói cũ hơn hoặc từ file tĩnh -> chỉ bổ sung ID đã xóa, tuyệt đối không làm sống lại đề GV đã xóa
          state.deletedExamIds = Array.from(new Set([...(state.deletedExamIds || []), ...pub.deletedExamIds]));
          if (pubDelTs > curDelTs) state.deletedExamIdsUpdatedAt = pubDelTs;
        }
      }
      if (Array.isArray(pub.deletedAssignmentIds)) {
        state.deletedAssignmentIds = Array.from(new Set([...(state.deletedAssignmentIds || []), ...pub.deletedAssignmentIds]));
      }

      // 3b. Gộp Bài Lý thuyết Word đã tải lên (trên máy HS lấy danh sách chuẩn từ Cloud GV để xóa đề/bài đồng bộ 100%)
      const delL = new Set(state.deletedLessonIds || []);
      if (isCloudAuthoritativeForStudent && Array.isArray(pub.customLessons)) {
        state.customLessons = pub.customLessons.filter((l) => l && !delL.has(l.id));
      } else if (hasLessons) {
        const localMap = new Map((state.customLessons || []).filter((l) => !delL.has(l.id)).map((l) => [l.id, l]));
        pub.customLessons.forEach((l) => {
          if (l && !delL.has(l.id)) localMap.set(l.id, l);
        });
        state.customLessons = Array.from(localMap.values());
      } else if (delL.size) {
        state.customLessons = (state.customLessons || []).filter((l) => !delL.has(l.id));
      }

      // 4. Đồng bộ Đề thi Word 18-4-6 & Ngân hàng câu hỏi / Ma trận (trên máy HS đồng bộ chuẩn xác 100% theo Cloud GV, kể cả khi GV xóa hết về 0 đề!)
      const delE = new Set(state.deletedExamIds || []);
      if (isCloudAuthoritativeForStudent && Array.isArray(pub.customExams)) {
        state.customExams = pub.customExams.filter((e) => e && !delE.has(e.id));
      } else if (hasExams) {
        const localEx = new Map((state.customExams || []).filter((e) => !delE.has(e.id)).map((e) => [e.id, e]));
        pub.customExams.forEach((e) => {
          if (e && !delE.has(e.id)) localEx.set(e.id, e);
        });
        state.customExams = Array.from(localEx.values());
      } else if (delE.size) {
        state.customExams = (state.customExams || []).filter((e) => !delE.has(e.id));
      }
      ['customMcqBank', 'customTfBank', 'customSaBank', 'customMatrices'].forEach((k) => {
        if (isCloudAuthoritativeForStudent && Array.isArray(pub[k])) {
          state[k] = pub[k];
        } else if (Array.isArray(pub[k]) && pub[k].length > 0) {
          const m = new Map((state[k] || []).map((item) => [item.id, item]));
          pub[k].forEach((item) => m.set(item.id, item));
          state[k] = Array.from(m.values());
        }
      });

      // 5. Đồng bộ Bài giao (trên máy HS chỉ giữ các bài đang tồn tại trên Cloud GV, bảo toàn lịch sử làm bài của HS cho bài còn mở)
      const delA = new Set(state.deletedAssignmentIds || []);
      if (isCloudAuthoritativeForStudent && Array.isArray(pub.assignments)) {
        const prevMap = new Map((state.assignments || []).filter(Boolean).map((a) => [a.id, a]));
        state.assignments = pub.assignments
          .filter((rawA) => rawA && !delA.has(rawA.id))
          .map((rawA) => {
            const a = Object.assign({}, rawA);
            const prev = prevMap.get(a.id);
            if (prev) {
              a.completedBy = Array.from(new Set([...(a.completedBy || []), ...(prev.completedBy || [])]));
              a.attemptsByStudent = Object.assign({}, a.attemptsByStudent || {}, prev.attemptsByStudent || {});
              a.scoresByStudent = Object.assign({}, a.scoresByStudent || {}, prev.scoresByStudent || {});
              a.submissionsByStudent = Object.assign({}, a.submissionsByStudent || {}, prev.submissionsByStudent || {});
            }
            return a;
          });
      } else if (hasAssignments) {
        const localAs = new Map((state.assignments || []).filter((a) => a && !delA.has(a.id)).map((a) => [a.id, a]));
        pub.assignments.forEach((rawA) => {
          if (!rawA || delA.has(rawA.id)) return;
          const a = Object.assign({}, rawA);
          const prev = localAs.get(a.id);
          if (prev) {
            a.completedBy = Array.from(new Set([...(a.completedBy || []), ...(prev.completedBy || [])]));
            a.attemptsByStudent = Object.assign({}, a.attemptsByStudent || {}, prev.attemptsByStudent || {});
            a.scoresByStudent = Object.assign({}, a.scoresByStudent || {}, prev.scoresByStudent || {});
            a.submissionsByStudent = Object.assign({}, a.submissionsByStudent || {}, prev.submissionsByStudent || {});
          }
          localAs.set(a.id, a);
        });
        state.assignments = Array.from(localAs.values());
      } else if (delA.size) {
        state.assignments = (state.assignments || []).filter((a) => a && !delA.has(a.id));
      }

      // 6. Gộp Kho Game học tập & Sổ điểm
      if (Array.isArray(pub.customGames) && pub.customGames.length > 0) {
        const localGm = new Map((getGames() || []).map((g) => [g.id, g]));
        pub.customGames.forEach((g) => localGm.set(g.id, g));
        state.customGames = Array.from(localGm.values());
      }
      if (pub.cloudSyncConfig && pub.cloudSyncConfig.url && pub.cloudSyncConfig.key) {
        state.cloudSyncConfig = {
          url: String(pub.cloudSyncConfig.url).trim(),
          key: String(pub.cloudSyncConfig.key).trim()
        };
      }
      if (pub.gradebook && typeof pub.gradebook === 'object') {
        if (!state.gradebook || typeof state.gradebook !== 'object') state.gradebook = {};
        Object.entries(pub.gradebook).forEach(([k, row]) => {
          state.gradebook[k] = Object.assign({}, state.gradebook[k] || {}, row || {});
        });
      }

      state.lastSyncedAt = pub.publishedAt || new Date().toISOString();
      state.lastSyncedFrom = loadedFrom;
      save({ fromSync: true });
      return {
        synced: true,
        loadedFrom,
        studentCount: state.students.length,
        lessonCount: (state.customLessons || []).length,
        examCount: (state.customExams || []).length
      };
    } catch (err) {
      return { synced: false, count: 0, loadedFrom: '' };
    }
  }

  // Dữ liệu 218 tài khoản học sinh (12A15, 12A17, 12A19, 12A20) & 6 bài Lý thuyết tích hợp sẵn trong data-school.js
  const BUILTIN_PUBLISHED_DATA = {"version":1,"publishedAt":"2026-12-02T03:38:18.556Z","replaceDemo":true,"classes":["12A15","12A17","12A19","12A20","12D3"],"students":[{"id":"hs-1796128918553-5388","stt":"01","accountId":"27121501","password":"nma123@","name":"Nguyễn Minh An","className":"12A15","grade":"12","attendanceDates":["2026-12-01"],"attendanceTimes":{},"attendancePoints":5,"weeklyPoints":9,"monthlyPoints":9,"completedCount":2,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-30153","stt":"02","accountId":"27121502","password":"pta123@","name":"Phạm Thế An","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-9541","stt":"03","accountId":"27121503","password":"dqa123@","name":"Đỗ Quốc Anh","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-88422","stt":"04","accountId":"27121504","password":"mdhta123@","name":"Mai Đỗ Hoàng Tuấn Anh","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-82408","stt":"05","accountId":"27121505","password":"ntva123@","name":"Nguyễn Thị Vân Anh","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-4040","stt":"06","accountId":"27121506","password":"pdqa123@","name":"Phạm Đình Quốc Anh","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-26455","stt":"07","accountId":"27121507","password":"nha123@","name":"Nguyễn Hồng Ân","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-5119","stt":"08","accountId":"27121508","password":"ddb123@","name":"Đỗ Duy Bảo","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-99837","stt":"09","accountId":"27121509","password":"pqb123@","name":"Phạm Quốc Bảo","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-10768","stt":"10","accountId":"27121510","password":"vhb123@","name":"Vũ Hoàng Bảo","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-15466","stt":"11","accountId":"27121511","password":"ntmc123@","name":"Nguyễn Thị Minh Châu","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-48749","stt":"12","accountId":"27121512","password":"ndd123@","name":"Nguyễn Đức Duy","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-62006","stt":"13","accountId":"27121513","password":"npd123@","name":"Nguyễn Phi Dương","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-65574","stt":"14","accountId":"27121514","password":"bdd123@","name":"Bùi Đức Đạt","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-8040","stt":"15","accountId":"27121515","password":"nhpd123@","name":"Nguyễn Huỳnh Phúc Đạt","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-82329","stt":"16","accountId":"27121516","password":"ttd123@","name":"Trần Thành Đạt","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-55886","stt":"17","accountId":"27121517","password":"ttg123@","name":"Tống Trường Giang","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-81677","stt":"18","accountId":"27121518","password":"nhmh123@","name":"Nguyễn Huỳnh Minh Hoàng","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-73431","stt":"19","accountId":"27121519","password":"pvh123@","name":"Phan Văn Hớn","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-63498","stt":"20","accountId":"27121520","password":"nbh123@","name":"Nguyễn Bảo Huy","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-56285","stt":"21","accountId":"27121521","password":"nmk123@","name":"Nguyễn Minh Khang","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-23378","stt":"22","accountId":"27121522","password":"vmk123@","name":"Võ Minh Khang","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-17814","stt":"23","accountId":"27121523","password":"npk123@","name":"Nguyễn Phước Khánh","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-15526","stt":"24","accountId":"27121524","password":"kdk123@","name":"Khổng Đăng Khoa","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-16283","stt":"25","accountId":"27121525","password":"tdk123@","name":"Trần Đăng Khoa","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-98816","stt":"26","accountId":"27121526","password":"ngk123@","name":"Nguyễn Gia Khương","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-79550","stt":"27","accountId":"27121527","password":"lql123@","name":"Lê Quang Long","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-42958","stt":"28","accountId":"27121528","password":"nhtl123@","name":"Nguyễn Hoàng Thiên Long","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-37382","stt":"29","accountId":"27121529","password":"nvn123@","name":"Nguyễn Việt Nam","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-64157","stt":"30","accountId":"27121530","password":"dthn123@","name":"Đinh Triệu Hồng Ngọc","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-65404","stt":"31","accountId":"27121531","password":"ntkn123@","name":"Nguyễn Trần Khánh Ngọc","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-14638","stt":"32","accountId":"27121532","password":"npn123@","name":"Nguyễn Phước Nhân","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-20827","stt":"33","accountId":"27121533","password":"htn123@","name":"Huỳnh Thanh Nhựt","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-68897","stt":"34","accountId":"27121534","password":"nqp123@","name":"Ngô Quốc Phong","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-34272","stt":"35","accountId":"27121535","password":"tcp123@","name":"Trần Cao Phong","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-68007","stt":"36","accountId":"27121536","password":"lnbp123@","name":"Lê Nguyễn Bảo Phúc","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-43117","stt":"37","accountId":"27121537","password":"lvp123@","name":"Lê Văn Phúc","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-84506","stt":"38","accountId":"27121538","password":"nhtp123@","name":"Nguyễn Hồng Trúc Phương","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-88325","stt":"39","accountId":"27121539","password":"nvq123@","name":"Nguyễn Văn Quân","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-81377","stt":"40","accountId":"27121540","password":"ttdq123@","name":"Trần Thị Diễm Quỳnh","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-85255","stt":"41","accountId":"27121541","password":"nvts123@","name":"Nguyễn Văn Tiến Sĩ","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-93850","stt":"42","accountId":"27121542","password":"nttt123@","name":"Nguyễn Thị Thanh Thảo","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-65485","stt":"43","accountId":"27121543","password":"lxt123@","name":"Lê Xuân Thiện","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-28933","stt":"44","accountId":"27121544","password":"nct123@","name":"Nguyễn Chí Thiện","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-6888","stt":"45","accountId":"27121545","password":"ldt123@","name":"Lê Duy Tiến","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-47417","stt":"46","accountId":"27121546","password":"nvt123@","name":"Nguyễn Văn Trãi","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-87946","stt":"47","accountId":"27121547","password":"nqt123@","name":"Ngô Quang Trung","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-54505","stt":"48","accountId":"27121548","password":"lat123@","name":"Lê Anh Tú","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-18817","stt":"49","accountId":"27121549","password":"dlat123@","name":"Đoàn Lê Anh Tuấn","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-59695","stt":"50","accountId":"27121550","password":"dqt123@","name":"Đoàn Quốc Tuấn","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-59074","stt":"51","accountId":"27121551","password":"nat123@","name":"Nguyễn Anh Tuấn","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-64384","stt":"52","accountId":"27121552","password":"hbct123@","name":"Hoàng Bảo Cát Tường","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-67353","stt":"53","accountId":"27121553","password":"vtv123@","name":"Võ Thế Vinh","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-72208","stt":"54","accountId":"27121554","password":"lchv123@","name":"Lâm Cao Hoàng Vy","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128918553-16640","stt":"55","accountId":"27121555","password":"tltv123@","name":"Trần Lê Thanh Vy","className":"12A15","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-4","stt":"01","accountId":"27121701","password":"lda123@","name":"Lò Đức Anh","className":"12A17","grade":"12","attendanceDates":["2026-12-01","2026-11-30","2026-11-29","2026-11-28","2026-11-27","2026-11-26","2026-11-25","2026-11-24"],"attendanceTimes":{},"attendancePoints":26,"weeklyPoints":92,"monthlyPoints":325,"completedCount":14,"bestLessonScore":9.25,"bestLessonTimeSec":150,"avgScore":8.7,"badges":["streak7","chart"]},{"id":"hs-12a17-02-27121702","stt":"02","accountId":"27121702","password":"pnha123@","name":"Phạm Nguyễn Hồng Anh","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-27180","stt":"03","accountId":"27121703","password":"vtna123@","name":"Võ Thị Ngọc Ánh","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-47275","stt":"04","accountId":"27121704","password":"ldb123@","name":"Lâm Duy Bảo","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-81945","stt":"05","accountId":"27121705","password":"ltb123@","name":"Lường Tiểu Băng","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-25339","stt":"06","accountId":"27121706","password":"dnnc123@","name":"Đoàn Nguyễn Ngọc Chúc","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-37223","stt":"07","accountId":"27121707","password":"nd123@","name":"Nguyễn Duy","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-11784","stt":"08","accountId":"27121708","password":"vdd123@","name":"Võ Đức Duy","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-42042","stt":"09","accountId":"27121709","password":"thd123@","name":"Trần Hạnh Duyên","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-80149","stt":"10","accountId":"27121710","password":"nmd123@","name":"Nguyễn Minh Điền","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-60188","stt":"11","accountId":"27121711","password":"ltad123@","name":"Lê Thừa Anh Đức","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-48163","stt":"12","accountId":"27121712","password":"dtnh123@","name":"Đào Thị Ngọc Hân","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-18093","stt":"13","accountId":"27121713","password":"pnnh123@","name":"Phạm Ngọc Như Hân","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-84438","stt":"14","accountId":"27121714","password":"ntkh123@","name":"Nguyễn Thị Kim Huyền","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-84350","stt":"15","accountId":"27121715","password":"lpgk123@","name":"Lê Phước Gia Khang","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-61646","stt":"16","accountId":"27121716","password":"nhbk123@","name":"Nguyễn Huỳnh Bảo Khang","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-12870","stt":"17","accountId":"27121717","password":"tthk123@","name":"Trần Thái Hoàng Khang","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-1917","stt":"18","accountId":"27121718","password":"nhak123@","name":"Nguyễn Hoàng Anh Khoa","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-22347","stt":"19","accountId":"27121719","password":"ndk123@","name":"Nguyễn Duy Khương","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-51664","stt":"20","accountId":"27121720","password":"npk123@","name":"Nguyễn Phương Kim","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-7474","stt":"21","accountId":"27121721","password":"npkl123@","name":"Nguyễn Phúc Khánh Linh","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-35011","stt":"22","accountId":"27121722","password":"vnl123@","name":"Võ Ngọc Lộc","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-33711","stt":"23","accountId":"27121723","password":"gqm123@","name":"Giang Quân Minh","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-8201","stt":"24","accountId":"27121724","password":"lnm123@","name":"Lương Ngọc Minh","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-21668","stt":"25","accountId":"27121725","password":"ntn123@","name":"Nguyễn Trọng Nghĩa","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-93367","stt":"26","accountId":"27121726","password":"nchn123@","name":"Nguyễn Chu Hồng Ngọc","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-80550","stt":"27","accountId":"27121727","password":"kkn123@","name":"Khưu Kim Nhàn","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-60556","stt":"28","accountId":"27121728","password":"nhyn123@","name":"Nguyễn Hoàng Yến Nhi","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-8704","stt":"29","accountId":"27121729","password":"vthn123@","name":"Võ Thị Hồng Nhung","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-94903","stt":"30","accountId":"27121730","password":"nthn123@","name":"Nguyễn Trịnh Hà Ny","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-63522","stt":"31","accountId":"27121731","password":"ntko123@","name":"Nguyễn Thị Kiều Oanh","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-22478","stt":"32","accountId":"27121732","password":"ptp123@","name":"Phạm Thành Phát","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-73123","stt":"33","accountId":"27121733","password":"dvvp123@","name":"Đỗ Vũ Văn Phúc","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-55938","stt":"34","accountId":"27121734","password":"nmq123@","name":"Nguyễn Minh Quân","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-50750","stt":"35","accountId":"27121735","password":"nntq123@","name":"Nguyễn Ngọc Thảo Quyên","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-76338","stt":"36","accountId":"27121736","password":"nst123@","name":"Nguyễn Sỹ Tấn","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-44747","stt":"37","accountId":"27121737","password":"npt123@","name":"Nguyễn Phương Thảo","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-75785","stt":"38","accountId":"27121738","password":"vhtt123@","name":"Võ Hoàng Thanh Thuỳ","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-19819","stt":"39","accountId":"27121739","password":"nmt123@","name":"Nguyễn Minh Thư","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-23292","stt":"40","accountId":"27121740","password":"nmt123@","name":"Nguyễn Minh Thư","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-44312","stt":"41","accountId":"27121741","password":"that123@","name":"Trần Hoàng Anh Thư","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-38313","stt":"42","accountId":"27121742","password":"bnbt123@","name":"Bùi Ngọc Bảo Thy","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-67022","stt":"43","accountId":"27121743","password":"nntt123@","name":"Nguyễn Ngọc Thúy Trang","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-82630","stt":"44","accountId":"27121744","password":"vttt123@","name":"Võ Thị Thùy Trang","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-54880","stt":"45","accountId":"27121745","password":"nttt123@","name":"Nguyễn Thị Thanh Trúc","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-76780","stt":"46","accountId":"27121746","password":"ltt123@","name":"Lê Thanh Tuấn","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-54886","stt":"47","accountId":"27121747","password":"ndt123@","name":"Nguyễn Đình Tùng","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-18145","stt":"48","accountId":"27121748","password":"nttu123@","name":"Nguyễn Thị Thùy Uyên","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-48717","stt":"49","accountId":"27121749","password":"tnv123@","name":"Trịnh Nhân Văn","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-32559","stt":"50","accountId":"27121750","password":"phv123@","name":"Phạm Hoàng Vinh","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-30647","stt":"51","accountId":"27121751","password":"tvtv123@","name":"Trần Văn Tuấn Vũ","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-91577","stt":"52","accountId":"27121752","password":"dttv123@","name":"Đặng Thị Thảo Vy","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-82206","stt":"53","accountId":"27121753","password":"ddtv123@","name":"Đỗ Diệp Thanh Vy","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-91578","stt":"54","accountId":"27121754","password":"mntv123@","name":"Mai Ngọc Thảo Vy","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796128996592-13694","stt":"55","accountId":"27121755","password":"ttv123@","name":"Trần Thúy Vy","className":"12A17","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-31471","stt":"01","accountId":"27121901","password":"dda123@","name":"Đỗ Duyên Anh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-23212","stt":"02","accountId":"27121902","password":"ldta123@","name":"Lưu Đắc Tuấn Anh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-15120","stt":"03","accountId":"27121903","password":"pba123@","name":"Phạm Bảo Anh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-58853","stt":"04","accountId":"27121904","password":"ltd123@","name":"Lâm Thành Danh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-94363","stt":"05","accountId":"27121905","password":"dttd123@","name":"Đỗ Thị Thuỳ Dung","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-90889","stt":"06","accountId":"27121906","password":"vqd123@","name":"Võ Quốc Dũng","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-92954","stt":"07","accountId":"27121907","password":"ntnd123@","name":"Nguyễn Trương Nhật Duy","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-72513","stt":"08","accountId":"27121908","password":"btmd123@","name":"Bùi Thị Mỹ Duyên","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-17901","stt":"09","accountId":"27121909","password":"nmd123@","name":"Nguyễn Minh Đạt","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-46349","stt":"10","accountId":"27121910","password":"nhd123@","name":"Nguyễn Hải Đăng","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-61853","stt":"11","accountId":"27121911","password":"lth123@","name":"Lê Thanh Hà","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-83234","stt":"12","accountId":"27121912","password":"nnh123@","name":"Nguyễn Ngọc Hân","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-22305","stt":"13","accountId":"27121913","password":"nngh123@","name":"Nguyễn Ngọc Gia Hân","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-69389","stt":"14","accountId":"27121914","password":"hnh123@","name":"Hồ Nhật Hồng","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-53849","stt":"15","accountId":"27121915","password":"nqh123@","name":"Ngô Quốc Hưng","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-48337","stt":"16","accountId":"27121916","password":"dth123@","name":"Dương Thị Hương","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-80819","stt":"17","accountId":"27121917","password":"nck123@","name":"Ngô Chí Khánh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-65451","stt":"18","accountId":"27121918","password":"ptk123@","name":"Phạm Tuấn Kiệt","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-82266","stt":"19","accountId":"27121919","password":"thk123@","name":"Trần Hoàng Kim","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-85043","stt":"20","accountId":"27121920","password":"vlnl123@","name":"Vũ Lê Ngọc Lan","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-16870","stt":"21","accountId":"27121921","password":"pntl123@","name":"Phan Nguyễn Thành Long","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-97563","stt":"22","accountId":"27121922","password":"lhm123@","name":"Lương Hoàng Minh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-97494","stt":"23","accountId":"27121923","password":"nntm123@","name":"Nguyễn Ngọc Trà My","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-51942","stt":"24","accountId":"27121924","password":"hlbn123@","name":"Huỳnh Lâm Bảo Nam","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-95716","stt":"25","accountId":"27121925","password":"tpn123@","name":"Trịnh Phước Nam","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-78262","stt":"26","accountId":"27121926","password":"npan123@","name":"Nguyễn Phan Ánh Ngọc","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-15277","stt":"27","accountId":"27121927","password":"ntn123@","name":"Nguyễn Trọng Nhân","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-38709","stt":"28","accountId":"27121928","password":"ntyn123@","name":"Nguyễn Thị Yến Nhi","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-15920","stt":"29","accountId":"27121929","password":"tkn123@","name":"Trương Khánh Nhi","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-9727","stt":"30","accountId":"27121930","password":"ltqn123@","name":"Lê Thị Quỳnh Như","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-48842","stt":"31","accountId":"27121931","password":"dtmp123@","name":"Đặng Thị Minh Phúc","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-76270","stt":"32","accountId":"27121932","password":"lnhp123@","name":"Lại Ngọc Hoàng Phúc","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-52024","stt":"33","accountId":"27121933","password":"pnq123@","name":"Phạm Như Quỳnh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-80323","stt":"34","accountId":"27121934","password":"dcs123@","name":"Đỗ Cao Sơn","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-48231","stt":"35","accountId":"27121935","password":"kmt123@","name":"Khưu Minh Tâm","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-85451","stt":"36","accountId":"27121936","password":"lnt123@","name":"Lê Ngọc Tâm","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-45656","stt":"37","accountId":"27121937","password":"tlmt123@","name":"Trần Lê Minh Thanh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-52391","stt":"38","accountId":"27121938","password":"vct123@","name":"Võ Chí Thiện","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-9897","stt":"39","accountId":"27121939","password":"nhqt123@","name":"Nguyễn Hoàng Quốc Thịnh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-89902","stt":"40","accountId":"27121940","password":"ntt123@","name":"Ngô Trường Thuận","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-23847","stt":"41","accountId":"27121941","password":"tttt123@","name":"Trần Thị Thu Thuỷ","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-82299","stt":"42","accountId":"27121942","password":"hnht123@","name":"Hồ Ngọc Hoài Thương","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-73751","stt":"43","accountId":"27121943","password":"tvt123@","name":"Trần Việt Tiến","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-82756","stt":"44","accountId":"27121944","password":"ntt123@","name":"Nguyễn Thị Trà","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-23187","stt":"45","accountId":"27121945","password":"ntpt123@","name":"Nguyễn Thị Phương Trang","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-24522","stt":"46","accountId":"27121946","password":"nttt123@","name":"Nguyễn Thị Thùy Trang","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-40289","stt":"47","accountId":"27121947","password":"htt123@","name":"Huỳnh Thanh Trúc","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-12035","stt":"48","accountId":"27121948","password":"tnct123@","name":"Thân Nguyễn Cát Tường","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-94939","stt":"49","accountId":"27121949","password":"nbu123@","name":"Nguyễn Bảo Uyên","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-54506","stt":"50","accountId":"27121950","password":"pqv123@","name":"Phạm Quốc Vinh","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-89610","stt":"51","accountId":"27121951","password":"lvav123@","name":"Lê Viết Anh Vy","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-33010","stt":"52","accountId":"27121952","password":"vntx123@","name":"Văn Ngọc Thanh Xuân","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129073156-89430","stt":"53","accountId":"27121953","password":"nhky123@","name":"Nguyễn Hoàng Kim Yến","className":"12A19","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-53813","stt":"01","accountId":"27122001","password":"pda123@","name":"Phạm Đức An","className":"12A20","grade":"12","attendanceDates":["2026-12-01"],"attendanceTimes":{},"attendancePoints":1,"weeklyPoints":1,"monthlyPoints":1,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-10995","stt":"02","accountId":"27122002","password":"nlqa123@","name":"Nguyễn Lê Quỳnh Anh","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-57352","stt":"03","accountId":"27122003","password":"nqa123@","name":"Nguyễn Quỳnh Anh","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-14731","stt":"04","accountId":"27122004","password":"nhgb123@","name":"Nguyễn Hoàng Gia Bảo","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-21729","stt":"05","accountId":"27122005","password":"mhd123@","name":"Mai Hoàng Duy","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-20620","stt":"06","accountId":"27122006","password":"nvd123@","name":"Nguyễn Văn Duy","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-96814","stt":"07","accountId":"27122007","password":"tnd123@","name":"Trần Ngọc Duy","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-93433","stt":"08","accountId":"27122008","password":"pmd123@","name":"Phạm Minh Đăng","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-31893","stt":"09","accountId":"27122009","password":"vhmd123@","name":"Vũ Hoàng Minh Đức","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-42245","stt":"10","accountId":"27122010","password":"nhg123@","name":"Nguyễn Hương Giang","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-51600","stt":"11","accountId":"27122011","password":"nkh123@","name":"Ngô Kim Hằng","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-44647","stt":"12","accountId":"27122012","password":"ngh123@","name":"Nguyễn Gia Hân","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-786","stt":"13","accountId":"27122013","password":"nth123@","name":"Nguyễn Thu Hiền","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-70330","stt":"14","accountId":"27122014","password":"ptth123@","name":"Phan Thị Thanh Hiền","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-55753","stt":"15","accountId":"27122015","password":"hdh123@","name":"Hà Đình Hùng","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-5868","stt":"16","accountId":"27122016","password":"nph123@","name":"Nguyễn Phi Hùng","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-40989","stt":"17","accountId":"27122017","password":"nth123@","name":"Nguyễn Thế Hùng","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-71469","stt":"18","accountId":"27122018","password":"nak123@","name":"Nguyễn Anh Khoa","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-45014","stt":"19","accountId":"27122019","password":"ndak123@","name":"Nguyễn Đức Anh Khoa","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-75048","stt":"20","accountId":"27122020","password":"hpsl123@","name":"Huỳnh Phạm Sơn Lâm","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-37052","stt":"21","accountId":"27122021","password":"dnl123@","name":"Dương Ngọc Linh","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-90611","stt":"22","accountId":"27122022","password":"dtl123@","name":"Đỗ Thùy Linh","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-2379","stt":"23","accountId":"27122023","password":"mnpl123@","name":"Mai Ngọc Phương Linh","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-95927","stt":"24","accountId":"27122024","password":"ttl123@","name":"Trần Thiên Long","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-87303","stt":"25","accountId":"27122025","password":"tntl123@","name":"Trần Nguyễn Thiên Lý","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-46825","stt":"26","accountId":"27122026","password":"ctkm123@","name":"Châu Thị Kiều My","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-77521","stt":"27","accountId":"27122027","password":"tnhm123@","name":"Trần Ngọc Hà My","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-80509","stt":"28","accountId":"27122028","password":"nxn123@","name":"Nguyễn Xuân Nghi","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-62135","stt":"29","accountId":"27122029","password":"vhbn123@","name":"Võ Hồ Bảo Ngọc","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-53257","stt":"30","accountId":"27122030","password":"dthn123@","name":"Đặng Trần Hân Nhi","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-82598","stt":"31","accountId":"27122031","password":"lhyn123@","name":"Lê Hồng Yến Nhi","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-84774","stt":"32","accountId":"27122032","password":"lsyn123@","name":"Lê Song Yến Nhi","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-71745","stt":"33","accountId":"27122033","password":"tcyn123@","name":"Trần Châu Yến Nhi","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-99685","stt":"34","accountId":"27122034","password":"lvhn123@","name":"Lê Viết Huỳnh Như","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-42483","stt":"35","accountId":"27122035","password":"ntp123@","name":"Nguyễn Tấn Phát","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-55127","stt":"36","accountId":"27122036","password":"cttp123@","name":"Cao Thị Trúc Phương","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-59568","stt":"37","accountId":"27122037","password":"htnq123@","name":"Huỳnh Thị Ngọc Quý","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-6410","stt":"38","accountId":"27122038","password":"pndq123@","name":"Phan Ngọc Diễm Quỳnh","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-54524","stt":"39","accountId":"27122039","password":"pnpt123@","name":"Phan Nguyễn Phương Thảo","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-30446","stt":"40","accountId":"27122040","password":"npt123@","name":"Nguyễn Phước Thịnh","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-648","stt":"41","accountId":"27122041","password":"ntmt123@","name":"Nguyễn Trần Minh Thư","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-55114","stt":"42","accountId":"27122042","password":"tptt123@","name":"Trần Phương Thiên Thư","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-48542","stt":"43","accountId":"27122043","password":"lbht123@","name":"Lê Bùi Hồng Thương","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-74562","stt":"44","accountId":"27122044","password":"ntht123@","name":"Nguyễn Thị Huyền Trang","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-21938","stt":"45","accountId":"27122045","password":"lnt123@","name":"Lâm Ngọc Trâm","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-31587","stt":"46","accountId":"27122046","password":"tgtt123@","name":"Trần Giang Thanh Tuyền","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-37343","stt":"47","accountId":"27122047","password":"vtt123@","name":"Võ Thanh Tuyền","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-9274","stt":"48","accountId":"27122048","password":"dmv123@","name":"Dương Mỹ Vân","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-996","stt":"49","accountId":"27122049","password":"ntv123@","name":"Nguyễn Thảo Vi","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-21479","stt":"50","accountId":"27122050","password":"vdtv123@","name":"Vũ Dương Triệu Vĩ","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-84039","stt":"51","accountId":"27122051","password":"ttv123@","name":"Thạch Trường Vũ","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-85022","stt":"52","accountId":"27122052","password":"ckqv123@","name":"Cao Kha Quốc Vương","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-25663","stt":"53","accountId":"27122053","password":"lbv123@","name":"Lê Bảo Vy","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-47267","stt":"54","accountId":"27122054","password":"nntv123@","name":"Nguyễn Ngọc Tường Vy","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]},{"id":"hs-1796129051865-77148","stt":"55","accountId":"27122055","password":"phy123@","name":"Phạm Hoàng Yến","className":"12A20","grade":"12","attendanceDates":[],"attendanceTimes":{},"attendancePoints":0,"weeklyPoints":0,"monthlyPoints":0,"completedCount":0,"bestLessonScore":0,"bestLessonTimeSec":0,"avgScore":0,"badges":[]}],"customLessons":[{"id":"custom-th-1796129851907","isCustom":true,"grade":"12","topic":"ĐỊA LÍ NGÀNH KINH TẾ","title":"BÀI 14. TỔ CHỨC LÃNH THỔ NÔNG NGHIỆP","duration":"Bài giảng GV","summary":"Nắm vững kiến thức lí thuyết.","sections":[{"heading":"BÀI 14. TỔ CHỨC LÃNH THỔ NÔNG NGHIỆP","subgroups":[],"bullets":[]},{"heading":"I. KHÁI NIỆM","subgroups":[],"bullets":["Tổ chức lãnh thổ nông nghiệp được hiểu là các lãnh thổ sản xuất nông nghiệp được hình thành nhằm khai thác hợp lí các thế mạnh về tự nhiên, kinh tế - xã hội cho phát triển nông nghiệp của đất nước.","Việt Nam có nhiều hình thức tổ chức lãnh thổ nông nghiệp khác nhau, trong đó, nổi lên các hình thức trang trại, vùng chuyên canh, vùng nông nghiệp."]},{"heading":"II. MỘT SỐ HÌNH THỨC TỔ CHỨC LÃNH THỔ NÔNG NGHIỆP","subgroups":[{"title":"1. Trang trại","items":["a. Khái niệm","Trang trại là một hình thức tổ chức sản xuất trong nông nghiệp (bao gồm cả nông nghiệp, lâm nghiệp và thuỷ sản) mà tư liệu sản xuất thuộc quyền sở hữu (trừ đất đai) hoặc quyền sử dụng của một người chủ độc lập.","b. Đặc điểm","Sản xuất được tiến hành với quy mô ruộng đất và các yếu tố sản xuất tập trung đủ lớn.","Phương thức tổ chức quản lí sản xuất tiến bộ và trình độ kĩ thuật cao.","Hoạt động tự chủ để sản xuất ra các loại sản phẩm hàng hoá phù hợp với yêu cầu của thị trường.","c. Vai trò","Trang trại đóng vai trò quan trọng đối với kinh tế - xã hội và môi trường cũng như sự phát triển nông nghiệp, cụ thể:","Góp phần khai thác hiệu quả các lợi thế về vị trí địa lí, tự nhiên, dân cư - xã hội...","Góp phần nâng cao hiệu quả sử dụng đất và cải thiện môi trường sinh thái thông qua việc khai thác diện tích đất trống, đồi núi trọc, đất bị hoang mạc hoá vào sản xuất nông nghiệp, lâm nghiệp và nuôi trồng thuỷ sản.","Góp phần thúc đẩy sản xuất theo hướng hàng hoá, nâng cao năng suất, hiệu quả và sức cạnh tranh trong cơ chế thị trường qua đó giúp các địa phương quy hoạch, hình thành vùng chuyên canh cây trồng, vật nuôi.","d. Tình hình phát triển và phân bố","Trang trại được phân thành hai nhóm: là trang trại nông nghiệp chuyên ngành (trang trại trồng trọt, trang trại chăn nuôi, trang trại lâm nghiệp, trang trại nuôi trồng thuỷ sản, trang trại sản xuất muối) và trang trại nông nghiệp tổng hợp.","Phát triển gắn liền với nền kinh tế sản xuất hàng hoá.","Năm 2025, trang trại chăn nuôi chiếm tỉ trọng lớn nhất.","Lao động trong trang trại chủ yếu là chủ trang trại và các thành viên trong gia đình; một số trang trại có thuê mướn lao động bên ngoài.","Phân bố: Trang trại ở nước ta phát triển rộng khắp cả nước nhưng tập trung chủ yếu ở Nam Trung Bộ, Đồng bằng sông Hồng, Đồng bằng sông Cửu Long, Đông Nam Bộ:","Ở Nam Trung Bộ, trang trại trồng trọt chiếm tỉ trọng lớn nhất.","Ở Đồng bằng sông Hồng, trang trại chăn nuôi chiếm tỉ trọng cao.","Số lượng và cơ cấu trang trại phân theo lĩnh vực hoạt động ở nước ta,","giai đoạn 2011 - 2025","Loại hình trang trại\t2011\t2025","Số lượng (trang trại)\tTỉ trọng (%)\tSố lượng (trang trại)\tTỉ trọng (%)","Tổng số\t20 078\t100,0\t28 587\t100","Trang trại trồng trọt\t8 635\t43,0\t10 876\t38","Trang trại chăn nuôi\t6 267\t31,2\t14 019\t49","Trang trại nuôi trồng thuỷ sản\t4 440\t22,1\t2 944\t10,3","Trang trại khác\t736\t3,7\t748\t2,7","(Nguồn: Niên giám thống kê năm 2025)","Ở Đồng bằng sông Cửu Long, trang trại nuôi trồng thuỷ sản chiếm tỉ trọng lớn hơn.","e. Xu hướng phát triển","Tập trung vào những cây, con đặc thù có giá trị kinh tế cao.","Phát triển theo hướng trang trại hữu cơ, ứng dụng công nghệ cao, sản phẩm chất lượng, an toàn, gắn với tiêu chuẩn quy định và truy xuất nguồn gốc rõ ràng.","=\u003e góp phần nâng cao năng suất, chất lượng sản phẩm phục vụ tiêu dùng và xuất khẩu.","=\u003e đảm bảo yêu cầu môi trường, đạt chứng nhận tiêu chuẩn sản xuất chất lượng an toàn.","Có sự chuyển hướng tổ chức sản xuất kinh doanh phù hợp hơn với nhu cầu thị trường.","Sự liên kết được thực hiện theo chuỗi giá trị gồm sơ chế, bảo quản, chế biến sản phẩm và kết hợp phát triển du lịch; thích ứng với biến đổi khí hậu."]},{"title":"2. Khu nông nghiệp công nghệ cao","items":["a. Quan niệm","Khu nông nghiệp công nghệ cao là khu công nghệ cao tập trung thực hiện hoạt động ứng dụng thành tựu nghiên cứu và phát triển công nghệ cao vào lĩnh vực nông nghiệp.","b. Vai trò","Khu nông nghiệp công nghệ cao giữ vai trò hạt nhân phát triển, thúc đẩy đổi mới công nghệ, tạo chuỗi cung ứng nông sản chất lượng cao, thúc đẩy nông nghiệp bền vững và giảm thiểu tác động đến môi trường.","c. Tình hình phát triển và phân bố","Ở Việt Nam, khu nông nghiệp công nghệ cao ra đời gắn liền với quá trình hiện đại hóa nông nghiệp và tái cơ cấu ngành. Đến năm 2025, nước ta đã có 11 khu nông nghiệp công nghệ cao cấp quốc gia, thu hút nhiều doanh nghiệp và hợp tác xã.","Hoạt động sản xuất trong các khu nông nghiệp công nghệ cao tập trung vào những lĩnh vực có giá trị kinh tế cao như trồng trọt, chăn nuôi và nuôi trồng thủy sản. Trong sản xuất, các công nghệ như công nghệ sinh học, tự động hóa và công nghệ số được ứng dụng phổ biến, góp phần nâng cao năng suất lao động và chất lượng nông sản.","Các khu nông nghiệp công nghệ cao ở nước ta phân bố chủ yếu ở những nơi có điều kiện thuận lợi về hạ tầng, khoa học - công nghệ và thị trường tiêu thụ như Hà Nội, TP. Hồ Chí Minh, Cần Thơ...","d. Hướng phát triển","Trong thời gian tới, nước ta tiếp tục quy hoạch và mở rộng các khu nông nghiệp công nghệ cao, đồng thời đẩy mạnh đổi mới sáng tạo, phát triển nông nghiệp số và tự động hóa; tổ chức sản xuất theo hướng kinh tế tuần hoàn, sử dụng năng lượng tái tạo; tăng cường liên kết giữa sản xuất, chế biến và tiêu thụ sản phẩm."]},{"title":"3. Vùng chuyên canh","items":["a. Khái niệm","Vùng chuyên canh là vùng tập trung phát triển một hoặc vài loại cây trồng, vật nuôi phù hợp với điều kiện sinh thái nông nghiệp (đất; khí hậu,...), điều kiện kinh tế - xã hội nhằm tạo ra khối lượng hàng hóa lớn, gắn với công nghiệp chế biến, đáp ứng nhu cầu của thị trường, mang lại hiệu quả cao.","b. Vai trò","Vùng chuyên canh có ý nghĩa to lớn trong nền nông nghiệp sản xuất hàng hóa, giúp tăng cường sử dụng máy móc, vật tư lớn, áp dụng các tiến bộ khoa học - công nghệ, nâng cao hiệu quả sản xuất. Đội ngũ lao động được nâng lên về trình độ và sự chuyên môn hóa.","c. Tình hình phát triển và phân bố","Các vùng chuyên canh ở nước ta hiện nay khá đa dạng, bao gồm vùng chuyên canh trồng trọt (cây lương thực, thực phẩm, công nghiệp lâu năm, cây ăn quả), vùng chuyên canh chăn nuôi và vùng chuyên canh thủy sản.","Dựa vào điều kiện sinh thái nông nghiệp, trên cả nước đã hình thành các vùng chuyên canh quy mô lớn như:","Vùng chuyên canh cây công nghiệp ở Đông Nam Bộ và Nam Trung Bộ với địa hình bán bình nguyên và cao nguyên, đất đỏ badan, khí hậu có sự phân hoá thành mùa mưa và khô rõ rệt... tạo điều kiện phát triển các loại cây trồng như cà phê, chè, cao su, hồ tiêu...","Vùng chuyên canh cây lương thực, thực phẩm ở Đồng bằng sông Hồng, Đồng bằng sông Cửu Long với địa hình đồng bằng bằng phẳng, đất phù sa... phát triển lúa gạo, rau đậu...","Vùng chuyên canh cây ăn quả ở Trung du và miền núi phía Bắc (vải thiều, cam, đào, lê, mận...), Đông Nam Bộ (bưởi, cam, sầu riêng...), Đồng bằng sông Cửu Long (xoài, thanh long...).","Vùng chuyên canh nuôi trồng thuỷ sản phát triển mạnh ở Đồng bằng sông Cửu Long với nhiều loại thuỷ sản có giá trị kinh tế cao như tôm, cua, cá...","Ngoài các vùng chuyên canh có quy mô tương ứng với vùng nông nghiệp, còn có các vùng chuyên canh có quy mô lãnh thổ nhỏ hơn nằm trong vùng sinh thái nông nghiệp như vùng chuyên canh mía ở Đồng bằng sông Cửu Long, dứa ở Bắc Trung Bộ...; hoặc một địa phương cấp tỉnh, có mức độ chuyên môn hoá sâu về một sản phẩm chính như vùng chuyên canh vải ở Hải Phòng, Bắc Ninh; nhãn ở Hưng Yên; nho và thanh long ở Lâm Đồng...","d. Xu hướng phát triển","Các vùng chuyên canh được định hướng phát triển theo hướng bền vững với các mô hình vùng chuyên canh nông nghiệp hữu cơ, vùng chăn nuôi tập trung an toàn, hiệu quả cao... dựa trên lợi thế vùng, miền, địa phương; đảm bảo an ninh lương thực quốc gia, thích ứng với biến đổi khí hậu."]}],"bullets":[]}],"keywords":["I. KHÁI NIỆM","1. Trang trại","2. Khu nông nghiệp công nghệ cao","3. Vùng chuyên canh"],"memoryTip":"Ôn theo thứ tự: Nhìn Sơ đồ tư duy để nhớ khung ý lớn (Bậc 1) → Ý chính (Bậc 2) → Dùng nút Highlight đánh dấu ý phụ dễ nhầm!","mindmap":{"root":"BÀI 14. TỔ CHỨC LÃNH THỔ NÔNG NGHIỆP","branches":[{"title":"BÀI 14. TỔ CHỨC LÃNH THỔ NÔNG NGHIỆP","leaves":["Nội dung chi tiết"]},{"title":"I. KHÁI NIỆM","leaves":["Tổ chức lãnh thổ nông nghiệp được hiểu là các lã…","Việt Nam có nhiều hình thức tổ chức lãnh thổ nôn…"]},{"title":"II. MỘT SỐ HÌNH THỨC TỔ CHỨC LÃNH THỔ NÔ…","leaves":["1. Trang trại","2. Khu nông nghiệp công nghệ cao","3. Vùng chuyên canh"]}]},"videoSteps":[{"time":"Mục 1","title":"BÀI 14. TỔ CHỨC LÃNH THỔ NÔNG NGHIỆP","script":"BÀI 14. TỔ CHỨC LÃNH THỔ NÔNG NGHIỆP"},{"time":"Mục 2","title":"I. KHÁI NIỆM","script":"Tổ chức lãnh thổ nông nghiệp được hiểu là các lãnh thổ sản xuất nông nghiệp được hình thành nhằm khai thác hợp lí các thế mạnh về tự nhiên, kinh tế - xã hội cho phát triển nông nghiệp của đất nước."},{"time":"Mục 3","title":"II. MỘT SỐ HÌNH THỨC TỔ CHỨC LÃNH THỔ NÔNG NGHIỆP","script":"a. Khái niệm"}]},{"id":"custom-th-1796129795747","isCustom":true,"grade":"12","topic":"ĐỊA LÍ NGÀNH KINH TẾ","title":"BÀI 12. VẤN ĐỀ PHÁT TRIỂN NGÀNH NÔNG NGHIỆP, LÂM NGHIỆP, THUỶ SẢN","duration":"Bài giảng GV","summary":"Nắm vững kiến thức lí thuyết.","sections":[{"heading":"BÀI 12 + 13. VẤN ĐỀ PHÁT TRIỂN NÔNG NGHIỆP LÂM NGHIỆP, THỦY SẢN","subgroups":[],"bullets":[]},{"heading":"I. VAI TRÒ CỦA NÔNG NGHIỆP, LÂM NGHIỆP VÀ THỦY SẢN","subgroups":[],"bullets":["Việc phát triển nông nghiệp theo hướng sản xuất hàng hoá góp phần đảm bảo an ninh lương thực cho một đất nước đông dân, tạo nguồn nguyên liệu vững chắc cho các ngành công nghiệp, thúc đẩy sự phát triển của ngành dịch vụ.","Đa dạng hoá trong sản xuất nông nghiệp cho phép khai thác hợp lí hơn các nguồn tài nguyên thiên nhiên, sử dụng tốt hơn nguồn lao động, tạo thêm việc làm, đa dạng nông sản hàng hoá, đáp ứng với nhu cầu của thị trường.","Đối với xây dựng nông thôn mới, việc đẩy mạnh liên kết sản xuất gắn với tiêu thụ sản phẩm, hình thành các sản phẩm chủ lực gắn với các vùng nguyên liệu trong nông nghiệp, phát triển du lịch nông nghiệp... tạo cơ sở chuyển dịch mạnh mẽ cơ cấu kinh tế nông thôn, làm thay đổi bộ mặt nông thôn và nâng cao chất lượng cuộc sống của người dân."]},{"heading":"II. NÔNG NGHIỆP","subgroups":[{"title":"1. Thế mạnh và hạn chế đối với phát triển nông nghiệp","items":["a. Điều kiện tự nhiên và tài nguyên thiên nhiên","Thế mạnh:","Địa hình và đất:","Địa hình đồng bằng chiếm 1⁄4 diện tích cả nước, với hai đồng bằng châu thổ rộng lớn là Đồng bằng sông Hồng, Đồng bằng sông Cửu Long có đất phù sa màu mỡ; dải đồng bằng ven biển có đất phù sa và đất pha cát thuận lợi để trồng và quy hoạch vùng chuyên canh lương thực, thực phẩm.","Địa hình đồi núi chiếm 3/4 diện tích, trong đó chủ yếu là đồi núi thấp, nhiều vùng có các bề mặt rộng khá bằng phẳng với đất feralit và đất đồng cỏ thuận lợi cho việc hình thành các vùng trồng cây công nghiệp, cây ăn quả và chăn nuôi gia súc tập trung.","Khí hậu:","Nước ta có khí hậu nhiệt đới ẩm gió mùa thuận lợi cho phát triển nền nông nghiệp nhiệt đới với nhiều sản phẩm cây trồng, vật nuôi có giá trị kinh tế cao tạo điều kiện phát triển tăng vụ, đẩy mạnh thâm canh.","Khí hậu có sự phân hoá theo chiều bắc - nam và theo độ cao thuận lợi cho việc đa dạng hoá sản phẩm nông nghiệp, phát triển những sản phẩm nông nghiệp nhiệt đới, cận nhiệt đới và những cây đặc sản ôn đới đồng thời, đây là cơ sở quy hoạch các vùng chuyên canh, chuyên môn hoá sản xuất nông nghiệp ở nước ta.","Nguồn nước:","Mạng lưới sông ngòi dày đặc với nhiều hệ thống sông lớn như hệ thống sông Hồng, sông Đồng Nai, sông Cửu Long... cung cấp nước tưới cho sản xuất nông nghiệp. Các hệ thống sông còn có vai trò bồi đắp phù sa cho các đồng bằng châu thổ.","Nước ta có nhiều hồ và nguồn nước ngầm phong phú, góp phần cung cấp nước cho sản xuất nông nghiệp.","Sinh vật: Nước ta có hệ động, thực vật phong phú, đa dạng về giống và chủng loại cung cấp nguồn gen cho ngành trồng trọt và chăn nuôi; cơ sở để lai tạo nhiều giống cây trồng, vật nuôi; tạo ra các loại đặc sản vùng miền, có giá trị kinh tế cao.","Hạn chế:","Việt Nam nằm trong khu vực chịu nhiều tác động của thiên tai (bão, lũ lụt...), dịch bệnh, biến đổi khí hậu... ảnh hưởng đến năng suất, sản lượng và gây rủi ro cho sản xuất nông nghiệp.","Đất ở nhiều nơi đang bị thoái hoá; bình quân diện tích đất tự nhiên và đất nông nghiệp trên đầu người ở nước ta thấp, hạn chế việc mở rộng sản xuất nông nghiệp hàng hoá.","b. Điều kiện kinh tế - xã hội","Thế mạnh:","Dân cư và lao động: Việt Nam là nước đông dân, nguồn lao động dồi dào, có nhiều kinh nghiệm trong sản xuất nông nghiệp, trình độ người lao động ngày càng được nâng cao nên có thị trường tiêu thụ sản phẩm nông nghiệp lớn, thuận lợi cho việc áp dụng khoa học - công nghệ mới vào sản xuất và nâng cao khả năng cạnh tranh của các sản phẩm nông nghiệp trên thị trường.","Khoa học - công nghệ: được ứng dụng trong nhiều khâu sản xuất như lai tạo giống cây trồng, vật nuôi có năng suất, chất lượng cao; kĩ thuật tiên tiến được sử dụng trong canh tác, thu hoạch, chế biến và bảo quản sản phẩm... tạo ra các sản phẩm an toàn, có giá trị cao.","Cơ sở vật chất - kĩ thuật: Cơ sở vật chất - kĩ thuật trong nông nghiệp ngày càng được hoàn thiện như các công trình thuỷ lợi (hồ Dầu Tiếng, hồ Cửa Đạt, hồ Phú Ninh...), kênh, mương dẫn nước phục vụ sản xuất nông nghiệp. Các cơ sở chế biến nông sản và các dịch vụ nông nghiệp ngày càng được mở rộng thúc đẩy sự phát triển sản xuất nông nghiệp hàng hoá, quy mô lớn.","Thị trường tiêu thụ: Thị trường trong và ngoài nước được mở rộng. Nhiều sản phẩm nông nghiệp Việt Nam đã đáp ứng được tiêu chuẩn toàn cầu, có mặt ở các thị trường lớn như Hoa Kỳ, EU, Nhật Bản... đã thúc đẩy sản xuất, đa dạng hoá sản phẩm nông nghiệp.","Chính sách phát triển nông nghiệp:","Trong những năm qua, nước ta đã ban hành nhiều chính sách khuyến khích như chính sách khuyến nông, xây dựng nông thôn mới, phát triển nông nghiệp bền vững... thúc đẩy phát triển nông nghiệp.","Nước ta còn tham gia vào nhiều hiệp định thương mại tự do như AFTA, EVFTA, CPTPP... tạo thuận lợi cho việc mở rộng xuất khẩu nông sản đến các thị trường tiềm năng.","Hạn chế:","Cơ sở vật chất - kĩ thuật ở một số vùng còn hạn chế, chưa hoàn thiện và đồng bộ. Công nghiệp chế biến ở một số vùng chưa phát triển, công nghệ còn lạc hậu nên giá trị sản phẩm không cao.","Thị trường tiêu thụ sản phẩm nông nghiệp biến động, việc đáp ứng tiêu chuẩn toàn cầu còn hạn chế."]},{"title":"2. Chuyển dịch cơ cấu nông nghiệp","items":["Cơ cấu nông nghiệp có sự chuyển dịch theo hướng giảm tỉ trọng ngành trồng trọt, tăng tỉ trọng ngành chăn nuôi và dịch vụ nông nghiệp. Trong nội bộ ngành cũng có sự chuyển dịch:","Trồng trọt: Chuyển dịch theo hướng tăng tỉ trọng giá trị sản xuất của các cây trồng có lợi thế so sánh và nhu cầu của thị trường (cây công nghiệp, cây ăn quả nhiệt đới, lúa gạo chất lượng cao). Các cây trồng mới có triển vọng như cây dược liệu, cây cảnh... được ưu tiên chú trọng phát triển.","Chăn nuôi: Tăng tỉ trọng các ngành có tiềm năng và thị trường lớn như thịt gia cầm, trứng, sữa; duy trì tỉ trọng ngành chăn nuôi lợn và gia súc lớn; phát triển mạnh các vật nuôi bản địa, đặc sản có giá trị kinh tế cao.","Hướng phát triển:","Nông nghiệp nước ta đang phát triển mạnh theo hướng sản xuất hàng hoá tập trung, quy mô lớn.","Hướng tới nông nghiệp thông minh; nông nghiệp bền vững.","Tham gia ngày càng sâu vào chuỗi giá trị toàn cầu, dựa trên việc tăng cường áp dụng khoa học - công nghệ.","Thu hút sự đầu tư của các doanh nghiệp vào các hoạt động nông nghiệp.","Phân bố sản xuất nông nghiệp thay đổi phù hợp với điều kiện sinh thái, dưới tác động của khoa học - công nghệ và thu hút đầu tư."]},{"title":"3. Hiện trạng phát triển và phân bố","items":["a. Trồng trọt","Tình hình chung:","Trồng trọt là ngành chiếm tỉ trọng lớn trong cơ cấu giá trị sản xuất nông nghiệp ở nước ta.","Hiện nay, ngành trồng trọt đang ứng dụng khoa học - công nghệ vào sản xuất như cơ giới hoá, tự động hoá, các mô hình canh tác mới... nên hiệu quả sản xuất ngày càng được nâng cao.","Nhiều sản phẩm ngành trồng trọt là mặt hàng xuất khẩu có giá trị cao.","Cơ cấu cây trồng nước ta đa dạng, bao gồm cây lương thực, cây công nghiệp, cây ăn quả, cây thực phẩm và các cây trồng khác.","Cơ cấu cây trồng đang có sự chuyển đổi từ cây trồng có giá trị kinh tế và hiệu quả không cao sang cây trồng khác cho giá trị kinh tế và hiệu quả cao hơn, đáp ứng nhu cầu thị trường.","Cây lương thực:","Vai trò: Sản xuất lương thực đã đảm bảo an ninh lương thực và tạo nguồn hàng lớn cho xuất khẩu.","Diện tích: Diện tích gieo trồng cây lương thực năm 2025 là 7,98 triệu ha.","Cây lúa: chiếm vị trí chủ đạo","Diện tích gieo trồng lúa có xu hướng giảm trong những năm gần đây do chuyển đổi mục đích sử dụng sang cây trồng khác và nuôi tôm (có giá trị kinh tế đem lại hiệu quả cao hơn), mất đất cho công nghiệp, cho hoạt động giao thông vận tải, cho thổ cư. Năm 2025, diện tích gieo trồng lúa đạt 7,1 triệu ha.","Năng suất lúa không ngừng tăng lên nhờ việc áp dụng khoa học - công nghệ và đưa nhiều giống lúa mới cao sản, chất lượng cao trong canh tác. Năm 2025, năng suất lúa của nước ta đạt 60,9 tạ/ha.","Sản lượng lúa tăng nhờ tăng năng suất. Năm 2025, sản lượng lúa là 43,4 triệu tấn.","Là nước xuất khẩu lúa gạo hàng đầu trên thế giới.","Phân bố: Đồng bằng sông Cửu Long là vùng sản xuất lúa và xuất khẩu gạo trọng điểm của cả nước.","Các cây lương thực khác: Ngô, sắn, khoai lang... cũng được phát triển ở nhiều địa bàn trên cả nước, tạo nguồn nguyên liệu quan trọng cho công nghiệp chế biến và nguồn thức ăn cho chăn nuôi.","Cây công nghiệp:","Nguồn gốc: Cây công nghiệp ở nước ta có nguồn gốc chủ yếu là cây công nghiệp nhiệt đới (cà phê, cao su, hồ tiêu...) và một số cây có nguồn gốc cận nhiệt (chè, hồi, quế...).","Diện tích gieo trồng cây công nghiệp nước ta năm 2025 diện tích hơn 2,6 triệu ha chiếm 18,1% tổng diện tích gieo trồng các loại cây.","Hướng phát triển: Sản xuất cây công nghiệp ở nước ta đang phát triển theo hướng gắn với công nghiệp chế biến và tiêu thụ sản phẩm, nhiều sản phẩm có sức cạnh tranh cao trên thị trường trong nước và quốc tế.","Cây công nghiệp lâu năm:","Cây công nghiệp lâu năm chiếm 83,8% tổng diện tích cây công nghiệp nước ta năm 2025 đạt gần 2,2 triệu ha.","Một số cây công nghiệp lâu năm có giá trị ngày càng được mở rộng, hình thành các vùng chuyên canh quy mô lớn như cà phê, cao su, hồ tiêu, điều ở vùng Nam Trung Bộ, Đông Nam Bộ; chè ở vùng Trung du và miền núi phía Bắc, Nam Trung Bộ.","Việt Nam là quốc gia xuất khẩu cà phê, hồ tiêu và điều hàng đầu thế giới.","Cây công nghiệp hàng năm:","Cây công nghiệp hàng năm của nước ta phát triển không ổn định, diện tích có xu hướng giảm.","Các cây công nghiệp hàng năm chủ yếu của nước ta là mía, đậu tương, lạc, bông, đay, cói, dâu tằm...","Trên cả nước đã hình thành một số vùng trồng tập trung như mía được trồng nhiều ở Nam Trung Bộ, Đồng bằng sông Cửu Long, Bắc Trung Bộ. Lạc được trồng nhiều ở Nam Trung Bộ, Bắc Trung Bộ, Đông Nam Bộ. Đậu tương được trồng nhiều ở Trung du và miền núi phía Bắc, Đông Nam Bộ.","Cây ăn quả:","Diện tích: Cây ăn quả ở nước ta có diện tích tăng nhanh, chiếm khoảng 9,0% (1,3 triệu ha) tổng diện tích gieo trồng các loại cây trồng năm 2025.","Các cây ăn quả chính: bao gồm chuối, xoài, vải, chôm chôm, nhãn, cam, quýt, bưởi... Trong đó, nhiều loại được phát triển thành các vùng đặc sản có chỉ dẫn địa lí (nhãn lồng Hưng Yên, vải thiều Lục Ngạn - Bắc Ninh, bưởi Phúc Trạch - Hà Tĩnh, sầu riêng Cai Lậy - Đồng Tháp...).","Phân bố: Cây ăn quả được trồng tập trung ở ba vùng là Đồng bằng sông Cửu Long, Nam Trung Bộ, Trung du và miền núi phía Bắc.","Hướng phát triển: mô hình trồng cây ăn quả hữu cơ, VietGAP, công nghệ cao được áp dụng rộng rãi để nâng cao chất lượng và giá trị sản phẩm.","Cây rau đậu và các cây trồng khác:","Cây thực phẩm:","Diện tích trồng cây thực phẩm (rau, đậu...) ngày càng tăng đáp ứng nhu cầu tiêu dùng trong nước và một phần để xuất khẩu.","Phân bố rộng khắp, tập trung nhất ở vùng Nam Trung Bộ, Đồng bằng sông Cửu Long, Đồng bằng sông Hồng.","Xu hướng phát triển các vành đai cây thực phẩm ven các thành phố lớn đang được đẩy mạnh, áp dụng các kĩ thuật canh tác theo hướng công nghệ cao, tạo ra sản phẩm an toàn, có chất lượng.","Các cây trồng khác như cây dược liệu cũng được chú ý phát triển, tạo nên các sản phẩm đặc thù ở một số địa phương như Lào Cai, Lai Châu, Đắk Lắk...","b. Chăn nuôi","Ngành chăn nuôi chiếm tỉ trọng ngày càng cao trong cơ cấu giá trị sản xuất ngành nông nghiệp. Năm 2024, giá trị sản xuất của ngành chiếm 30,6% tổng giá trị sản xuất ngành nông nghiệp.","Giá trị sản xuất chăn nuôi trong cơ cấu giá trị sản xuất của ngành nông nghiệp ngày càng tăng.","Hình thức chăn nuôi đang đẩy mạnh phát triển trang trại quy mô lớn.","Ngành chăn nuôi đã ứng dụng nhiều thành tựu khoa học - công nghệ vào sản xuất như lai tạo giống, hệ thống chuồng nuôi tự động... thúc đẩy kinh tế tuần hoàn trong chăn nuôi; chăn nuôi theo hướng hữu cơ, xây dựng vùng nuôi an toàn để kiểm soát dịch bệnh; chế biến sâu, gắn với phát triển thị trường sản phẩm chăn nuôi công nghiệp.","Cơ cấu vật nuôi ở nước ta khá đa dạng, trong đó có trâu, bò, lợn, gia cầm...","Chăn nuôi lợn:","Số lượng đàn lợn, năm 2025 có khoảng 26,7 triệu con. Lợn là vật nuôi lấy thịt quan trọng nhất ở nước ta.","Chăn nuôi lợn hiện nay phát triển theo hướng không chỉ gắn với vùng sản xuất lương thực mà còn dựa vào nguồn thức ăn công nghiệp với việc phát triển mô hình trang trại tập trung.","Các vùng chăn nuôi lợn nhiều ở nước ta là Đông Nam Bộ, Trung du và miền núi phía Bắc, Đồng bằng sông Hồng, Nam Trung Bộ.","Chăn nuôi gia cầm: Số lượng gia cầm ở nước ta tăng nhanh do sự phát triển mạnh của công nghiệp chế biến thức ăn. Năm 2025, tổng đàn gia cầm là 597,8 triệu con.","Gà được nuôi nhiều ở vùng Đồng bằng sông Hồng và Đồng bằng sông Cửu Long, Trung du và miền núi phía Bắc.","Vịt được nuôi nhiều nhất ở vùng Đồng bằng sông Cửu Long.","Chăn nuôi trâu: Số lượng đàn trâu những năm qua có xu hướng giảm. Năm 2025 là 1,9 triệu con. Trâu được nuôi nhiều ở vùng Trung du và miền núi phía Bắc, Bắc Trung Bộ.","Chăn nuôi bò: Năm 2025, tổng số lượng đàn bò là 5,9 triệu con.","Bò lấy sữa được nuôi nhiều trên các vùng cao nguyên với quy mô lớn, công nghệ chăn nuôi hiện đại, gắn với chế biến sữa thành phẩm.","Chăn nuôi bò thịt cũng phát triển mạnh theo hướng tập trung, trong đó con giống, nguồn thức ăn, dịch vụ thú y được chú trọng đầu tư, đảm bảo tiêu chuẩn chất lượng. Các vùng nuôi bò nhiều ở nước ta là Nam Trung Bộ, Trung du và miền núi phía Bắc, Bắc Trung Bộ.","Chăn nuôi bò phát triển theo hướng tập trung, trong đó con giống, nguồn thức ăn, dịch vụ thú y được chú trọng đầu tư, đảm bảo tiêu chuẩn chất lượng.","Chăn nuôi dê, cừu: Chăn nuôi dê, cừu phát triển mạnh ở nước ta trong những năm gần đây do nhu cầu tiêu thụ tăng nhanh.","Dê được nuôi tập trung chủ yếu ở Tuyên Quang, Nghệ An, Khánh Hoà...","Chăn nuôi cừu ở Khánh Hoà, Lâm Đồng..."]},{"title":"4. Xu hướng phát triển","items":["Nông nghiệp: Phát triển nông nghiệp hiệu quả, bền vững, tích hợp đa giá trị theo hướng nâng cao năng lực cạnh tranh. Sản xuất gắn với bảo quản sau thu hoạch, đẩy mạnh công nghiệp chế biến và phát triển thị trường nông sản cả trong và ngoài nước; bảo đảm an toàn thực phẩm, an ninh lương thực quốc gia; tăng cường phát triển nông nghiệp xanh, nông nghiệp hữu cơ; bảo vệ môi trường sinh thái, thích ứng với biến đổi khí hậu...","Nông dân: Chuyển tư duy từ sản xuất nông nghiệp sang phát triển kinh tế nông nghiệp gắn với nhu cầu thị trường. Phát huy lợi thế vùng, miền, địa phương, tổ chức sản xuất kinh doanh nông nghiệp theo chuỗi giá trị, dựa trên nền tảng khoa học - công nghệ và đổi mới sáng tạo. Cả nước đã hình thành 3 nhóm sản phẩm là sản phẩm chủ lực quốc gia, sản phẩm chủ lực cấp tỉnh và sản phẩm đặc sản địa phương.","Nông thôn: Phát triển nông nghiệp gắn với xây dựng nông thôn mới, hiện đại với quá trình đô thị hoá, có cơ sở hạ tầng, dịch vụ xã hội đồng bộ và tiệm cận với khu vực đô thị; gắn kết chặt chẽ giữa phát triển công nghiệp, dịch vụ với nông nghiệp, giữa phát triển nông thôn bền vững với quá trình đô thị hoá theo hướng “nông nghiệp sinh thái, nông thôn hiện đại, nông dân văn minh”."]}],"bullets":[]},{"heading":"III. VẤN ĐỀ PHÁT TRIỂN NGÀNH LÂM NGHIỆP","subgroups":[{"title":"1. Thế mạnh và hạn chế đối với phát triển lâm nghiệp","items":["a. Thế mạnh","Tài nguyên rừng:","Diện tích rừng của nước ta năm 2025 là 15,0 triệu ha trong đó rừng tự nhiên là 10,1 triệu ha (chiếm 67,3%), rừng trồng là gần 4,9 triệu ha.","Tỉ lệ che phủ rừng đạt 42,0%.","Phân bố: Vùng có diện tích rừng lớn nhất nước ta là Trung du và miền núi phía Bắc, Nam Trung Bộ, Bắc Trung Bộ.","Chất lượng rừng: Rừng của nước ta có nhiều loại gỗ tốt, lâm sản có giá trị. Mỗi năm, nước ta có khả năng khai thác hàng chục triệu mét khối gỗ, hàng trăm triệu cây tre, luồng, nứa... phục vụ cho ngành chế biến gỗ, sản xuất giấy và các nhu cầu khác.","Các điều kiện về địa hình, đất, khí hậu... cũng thuận lợi cho công tác trồng rừng, khoanh nuôi tự nhiên và bảo vệ rừng.","Nhiều chính sách phát triển lâm nghiệp được triển khai như hỗ trợ, khuyến khích đầu tư bảo vệ, quản lí rừng tự nhiên; xã hội hoá nghề rừng, phát triển lâm nghiệp cộng đồng; phát triển nông lâm kết hợp,... tạo động lực thúc đẩy phát triển lâm nghiệp bền vững.","Việc nghiên cứu, chuyển giao, ứng dụng tiến bộ khoa học - công nghệ, chế biến sâu, phát triển sản phẩm, thương hiệu và thị trường... được tăng cường trong tất cả các khâu của chuỗi giá trị ngành lâm nghiệp.","Người dân có nhiều kinh nghiệm trong bảo vệ rừng và sản xuất lâm nghiệp; nhu cầu sản phẩm lâm nghiệp, dịch vụ sinh thái rừng ngày càng lớn, thúc đẩy sự phát triển của ngành.","b. Hạn chế","Chất lượng rừng thấp, chủ yếu là rừng thứ sinh mới phục hồi. Năng suất rừng trồng tuy được cải thiện nhưng vẫn còn thấp.","Sự hợp tác, liên kết giữa các doanh nghiệp sản xuất, chế biến với người trồng rừng còn hạn chế."]},{"title":"2. Hiện trạng phát triển và phân bố","items":["Ngành lâm nghiệp có vai trò quan trọng về kinh tế - xã hội và bảo vệ môi trường sinh thái. Năm 2024, giá trị sản xuất của ngành chiếm 3,0% tổng giá trị sản xuất nông nghiệp, lâm nghiệp và thuỷ sản.","Việc ứng dụng khoa học - công nghệ vào tất cả các hoạt động của ngành lâm nghiệp như công nghệ sinh học và giống cây rừng, công nghệ chế biến lâm sản, trồng rừng, công nghệ điều tra, giám sát và quản lí cơ sở dữ liệu về tài nguyên rừng... ngày càng phổ biến.","Các hoạt động lâm nghiệp bao gồm: lâm sinh (trồng rừng, khoanh nuôi và bảo vệ rừng), khai thác và chế biến lâm sản.","Trồng rừng, khoanh nuôi và bảo vệ rừng:","Diện tích rừng trồng ở nước ta tăng liên tục qua các năm. Năm 2025, cả nước có gần 4,9 triệu ha rừng trồng tập trung. Bình quân mỗi năm cả nước trồng mới hơn 300 nghìn ha. Tuy nhiên, mỗi năm nước ta vẫn có hàng nghìn ha rừng bị cháy hoặc bị khai thác trái phép.","Trồng rừng chủ yếu là rừng làm nguyên liệu giấy, rừng gỗ trụ mỏ, rừng thông nhựa và một số loại dược liệu, lâm sản quý (thảo quả, sâm, nấm...).","Các vùng có diện tích rừng trồng mới nhiều là Trung du và miền núi phía Bắc, Bắc Trung Bộ, Nam Trung Bộ.","Công tác khoanh nuôi và bảo vệ rừng được chú trọng đã góp phần bảo vệ, phát triển và sử dụng hiệu quả, bền vững diện tích rừng hiện có. Nhiều vườn quốc gia, khu bảo tồn thiên nhiên, khu dự trữ sinh quyển được thành lập, bước đầu đáp ứng các yêu cầu về giảm nhẹ thiên tai, bảo vệ nguồn gen và môi trường sinh thái, ứng phó với biến đổi khí hậu.","Khai thác, chế biến gỗ và lâm sản:","Sản lượng khai thác gỗ tăng. Năm 2024, sản lượng gỗ khai thác của nước ta đạt 24,0 triệu m³.","Các sản phẩm chế biến gỗ quan trọng nhất là gỗ tròn, gỗ xẻ, ván sàn, đồ gỗ, gỗ lạng, gỗ giấy và gỗ dán.","Công nghiệp sản xuất giấy và sản phẩm từ giấy; công nghiệp sản xuất bột giấy, giấy và bìa đang phát triển ở nước ta. Các cơ sở lớn như nhà máy giấy Vạn Điểm, Hải Tiến (Hà Nội), Bãi Bằng (Phú Thọ)...","Vùng có sản lượng gỗ khai thác nhiều nhất là Nam Trung Bộ, Bắc Trung Bộ, Trung du và miền núi phía Bắc.","Các lâm sản khác như măng, mộc nhĩ, dược liệu... cũng được khai thác.","Công nghiệp chế biến gỗ và lâm sản, dịch vụ thương mại đang ngày càng gắn kết chặt chẽ với các vùng nguyên liệu."]},{"title":"3. Vấn đề quản lí và bảo vệ tài nguyên rừng","items":["Việc quản lí, sử dụng và phát triển tài nguyên rừng bền vững là định hướng chiến lược quan trọng, góp phần phát triển kinh tế chung của đất nước, cải thiện đời sống người dân, bảo tồn đa dạng sinh học,... Nhiều chính sách về quản lí và bảo vệ tài nguyên rừng bền vững được ban hành thông qua Luật Lâm nghiệp.","Để nâng cao hiệu quả quan lí, bảo vệ rừng ở nước ta cần thực hiện các giải pháp:","Xây dựng và thực hiện chính sách quản lí hệ sinh thái rừng, sử dụng tài nguyên thiên nhiên bền vững theo quy định của pháp luật.","Rà soát, đánh giá, kiểm soát chặt chẽ các quy hoạch, dự án phát triển kinh tế - xã hội có tác động tiêu cực đến diện tích, chất lượng rừng, đặc biệt là đối với rừng tự nhiên, rừng phòng hộ.","Giám sát chặt chẽ các dự án chuyển đổi mục dịch sử dụng rừng, nhất là đối với các dự án phát triển thuỷ điện, khai thác khoáng sản.","Đẩy mạnh trồng rừng ngập mặn, rừng phòng hộ ven biển, ven sông, rừng dầu nguồn; trồng rừng mới, trồng lại rừng sau khai thác; khoanh nuôi, xúc tiến tái sinh phục hồi, bổ sung rừng, nâng cao giá trị của rừng.","Nâng cao nhận thức về bảo vệ và phát triển rừng cho người dân; nâng cao năng lực của lực lượng trực tiếp quản lí, bảo vệ rừng thông qua việc tham gia các chương trình tập huấn, đào tạo chuyên môn... từ các dự án do các tổ chức trong và ngoài nước tài trợ:","Trao quyền sử dụng đất rừng lâu dài cho chủ sử dụng; tăng cường quản lí rừng dựa vào cộng đồng, ổn định cuộc sống lâu dài với nghề rừng, nâng cao ý thức bảo vệ tài nguyên rừng."]}],"bullets":[]},{"heading":"IV. VẤN ĐỀ PHÁT TRIỂN NGÀNH THỦY SẢN","subgroups":[{"title":"1. Thế mạnh và hạn chế đối với ngành thuỷ sản","items":["a. Thế mạnh","Vùng biển nước ta thuộc vùng biển nhiệt đới, có nguồn lợi hải sản phong phú. Tổng trữ lượng hải sản khoảng 4 triệu tấn. Biển nước ta có hơn 2 000 loài cá, 2 500 loài nhuyễn thể, 600 loài rong biển, trong đó có khoảng 130 loài cá và 100 loài tôm có giá trị kinh tế cao. Ngoài ra, có nhiều loại đặc sản như hải sâm, bào ngư...","Nước ta có nhiều ngư trường, trong đó có 4 ngư trường trọng điểm đã được xác định là ngư trường Hải Phòng - Quảng Ninh (ngư trường vịnh Bắc Bộ), ngư trường quần đảo Hoàng Sa - quần đảo Trường Sa, ngư trường Khánh Hoà - Lâm Đồng - TP. Hồ Chí Minh và ngư trường Cà Mau - An Giang (ngư trường vịnh Thái Lan).","Dọc bờ biển có nhiều bãi triều, đầm, phá, rừng ngập mặn thuận lợi cho nuôi trồng thuỷ sản. Một số đảo có các rạn đá là nơi tập trung nhiều loài hải sản có giá trị kinh tế. Ven bờ có nhiều đảo và vịnh, tạo điều kiện hình thành các bãi cá đẻ.","Nước ta còn có nhiều sông, suối, kênh, rạch, ao, hồ, các vùng trũng ở đồng bằng có thể nuôi cá, tôm nước ngọt.","Khí hậu nhiệt đới ẩm gió mùa cũng là một điều kiện thuận lợi cho việc đánh bắt và nuôi trồng có thể diễn ra quanh năm với nhiều loại thuỷ sản nhiệt đới có giá trị.","Dân cư và nguồn lao động: Nước ta có số dân đông là thị trường tiêu thụ rộng lớn. Người dân có nhiều kinh nghiệm trong nuôi trồng và khai thác thuỷ sản. Trình độ người lao động được nâng cao, thuận lợi cho việc ứng dụng khoa học - công nghệ tiên tiến vào sản xuất, đáp ứng các tiêu chuẩn toàn cầu trong nuôi trồng và khai thác thuỷ sản.","Cơ sở vật chất - kĩ thuật: Các phương tiện tàu thuyền, ngư cụ được trang bị ngày càng hiện đại. Các hoạt động đánh bắt và nuôi trồng thuỷ sản của nước ta ngày càng thuận lợi hơn nhờ hoạt động dịch vụ hậu cần nghề cá (cảng cá, thu mua, chế biến thuỷ sản, sửa chữa tàu thuyền, mua bán ngư cụ, thiết bị hàng hải...)","Khoa học - công nghệ: Việc ứng dụng những thành tựu khoa học - công nghệ trong ngành thuỷ sản như nuôi tôm công nghệ cao, hiện đại hoá phương tiện đánh bắt... góp phần nâng cao năng suất, giá trị thuỷ sản, đáp ứng nhu cầu của thị trường đồng thời bảo vệ môi trường và hướng tới phát triển bền vững.","Thị trường: Thị trường tiêu thụ ngày càng mở rộng cả trong và ngoài nước. Việc đa dạng hoá thị trường, tận dụng tốt các lợi thế từ những hiệp định thương mại tự do đã giúp cho thị trường của ngành thuỷ sản ngày càng mở rộng. Bên cạnh thị trường trong nước và các thị trường truyền thống, các sản phẩm thuỷ sản của Việt Nam đã đáp ứng được thị trường đòi hỏi chất lượng cao như châu Âu, Bắc Mỹ, Nhật Bản...","Chính sách: Những đổi mới trong chính sách của Nhà nước đã và đang có tác động tích cực tới sự phát triển của ngành thuỷ sản: đầu tư vốn; khai thác đi đôi với bảo vệ nguồn lợi và giữ vững chủ quyền biển, đảo...","b. Hạn chế","Khí hậu diễn biến phức tạp, nhiều bão, áp thấp nhiệt đới,... hạn chế số ngày ra khơi khai thác và gây thiệt hại cho nuôi trồng.","Môi trường nước ở một số vùng ven biển và các lưu vực sông bị suy thoái, nguồn lợi thuỷ sản suy giảm.","Đội ngũ tàu thuyền và các phương tiện đánh bắt còn hạn chế.","Hệ thống các cảng cá chưa được đầu tư đúng mức để đáp ứng yêu cầu phát triển.","Công nghệ khai thác, bảo quản và chế biến thuỷ sản ở một số vùng còn hạn chế.","Thị trường tiêu thụ sản phẩm có nhiều biến động là những trở ngại chính đối với việc phát triển ngành thuỷ sản ở nước ta hiện nay."]},{"title":"2. Hiện trạng phát triển và phân bố","items":["Tổng sản lượng thuỷ sản, trong đó cả khai thác và nuôi trồng đều tăng.","Giá trị sản xuất ngành thuỷ sản nước ta liên tục tăng. Năm 2024, giá trị sản xuất của ngành chiếm 23,0% tổng giá trị sản xuất nông nghiệp, lâm nghiệp và thuỷ sản nước ta.","Cơ cấu ngành thuỷ sản có sự chuyển dịch theo hướng giảm dần tỉ trọng giá trị thuỷ sản khai thác, tăng tỉ trọng giá trị thuỷ sản nuôi trồng. Nuôi trồng thuỷ sản chiếm tỉ trọng ngày càng cao trong cơ cấu sản lượng và giá trị sản xuất của ngành thuỷ sản và có tốc độ tăng trưởng nhanh hơn ngành đánh bắt.","Ngành thuỷ sản nước ta chuyển dịch theo hướng phát triển khai thác và nuôi trồng thuỷ sản hiệu quả, bền vững, bảo vệ môi trường sinh thái, phù hợp với yêu cầu hội nhập quốc tế, bảo vệ an ninh quốc phòng trên các vùng biển và hải đảo.","Khai thác thủy sản:","Sản lượng khai thác ở nước ta tăng trong đó khai thác cá biển là chủ yếu. Năm 2025, sản lượng khai thác đạt hơn 3,9 triệu tấn chiếm 38,2% tổng sản lượng thuỷ sản.","Phạm vi khai thác: Nước ta đang đẩy mạnh đánh bắt xa bờ, hiện đại hoá đội tàu thuyền, ngư cụ, đặc biệt chú ý đến truy xuất nguồn gốc khai thác và sử dụng các tiêu chuẩn quốc tế để mang lại hiệu quả cao.","Vùng có sản lượng thuỷ sản khai thác lớn nhất là Đồng bằng sông Cửu Long, Nam Trung Bộ.","Các tỉnh đứng đầu về sản lượng khai thác thuỷ sản gồm An Giang, Cà Mau...","Nuôi trồng thuỷ sản:","Sản lượng luôn cao hơn sản lượng khai thác. Năm 2025, sản lượng nuôi trồng 6,3 triệu tấn.","Đối tượng nuôi trồng chủ yếu là tôm, cá tra, cá ba sa, rong biển... trong đó chiếm ưu thế là cá và tôm.","Nghề nuôi tôm phát triển mạnh. Đồng bằng sông Cửu Long là vùng nuôi tôm lớn nhất cả nước, trong đó chủ yếu là tôm thẻ và tôm sú. Cà Mau, Vĩnh Long là các tỉnh có sản lượng tôm nuôi lớn cả nước.","Nghề nuôi cá cũng phát triển mạnh, tập trung chủ yếu ở Đồng bằng sông Cửu Long và Đồng bằng sông Hồng. Tỉnh Đồng Tháp, An Giang có sản lượng cá nuôi lớn.","Hình thức nuôi trang trại công nghệ cao, các mô hình nuôi tuần hoàn, nuôi sinh thái (tôm rừng, tôm lúa), nuôi công nghiệp đảm bảo an toàn thực phẩm gắn với chỉ dẫn địa lí, truy xuất nguồn gốc được áp dụng rộng rãi. Vì vậy, sản lượng và chất lượng sản phẩm nuôi trồng tăng nhanh, ngày càng đáp ứng yêu cầu về an toàn thực phẩm và các tiêu chuẩn quốc tế.","Xuất khẩu đến các thị trường lớn trên thế giới như Hoa Kỳ, EU, Nhật Bản...","Vùng nuôi trồng thuỷ sản lớn nhất nước ta là vùng Đồng bằng sông Cửu Long, đứng thứ hai là vùng Đồng bằng sông Hồng."]}],"bullets":[]}],"keywords":["II. NÔNG NGHIỆP","2. Chuyển dịch cơ cấu nông nghiệp","3. Hiện trạng phát triển và phân bố","4. Xu hướng phát triển","2. Hiện trạng phát triển và phân bố","IV. VẤN ĐỀ PHÁT TRIỂN NGÀNH THỦY SẢN"],"memoryTip":"Ôn theo thứ tự: Nhìn Sơ đồ tư duy để nhớ khung ý lớn (Bậc 1) → Ý chính (Bậc 2) → Dùng nút Highlight đánh dấu ý phụ dễ nhầm!","mindmap":{"root":"BÀI 12. VẤN ĐỀ PHÁT TRIỂN NGÀNH NÔ…","branches":[{"title":"BÀI 12 + 13. VẤN ĐỀ PHÁT TRIỂN NÔNG NGHI…","leaves":["Nội dung chi tiết"]},{"title":"I. VAI TRÒ CỦA NÔNG NGHIỆP, LÂM NGHIỆP V…","leaves":["Việc phát triển nông nghiệp theo hướng sản xuất …","Đa dạng hoá trong sản xuất nông nghiệp cho phép …","Đối với xây dựng nông thôn mới, việc đẩy mạnh li…"]},{"title":"II. NÔNG NGHIỆP","leaves":["1. Thế mạnh và hạn chế đối với phát triển nông ngh…","2. Chuyển dịch cơ cấu nông nghiệp","3. Hiện trạng phát triển và phân bố","4. Xu hướng phát triển"]},{"title":"III. VẤN ĐỀ PHÁT TRIỂN NGÀNH LÂM NGHIỆP","leaves":["1. Thế mạnh và hạn chế đối với phát triển lâm nghiệp","2. Hiện trạng phát triển và phân bố","3. Vấn đề quản lí và bảo vệ tài nguyên rừng"]},{"title":"IV. VẤN ĐỀ PHÁT TRIỂN NGÀNH THỦY SẢN","leaves":["1. Thế mạnh và hạn chế đối với ngành thuỷ sản","2. Hiện trạng phát triển và phân bố"]}]},"videoSteps":[{"time":"Mục 1","title":"BÀI 12 + 13. VẤN ĐỀ PHÁT TRIỂN NÔNG NGHIỆP LÂM NGHIỆP, THỦY SẢN","script":"BÀI 12 + 13. VẤN ĐỀ PHÁT TRIỂN NÔNG NGHIỆP LÂM NGHIỆP, THỦY SẢN"},{"time":"Mục 2","title":"I. VAI TRÒ CỦA NÔNG NGHIỆP, LÂM NGHIỆP VÀ THỦY SẢN","script":"Việc phát triển nông nghiệp theo hướng sản xuất hàng hoá góp phần đảm bảo an ninh lương thực cho một đất nước đông dân, tạo nguồn nguyên liệu vững chắc cho các ngành công nghiệp, thúc đẩy sự phát triển của ngành dịch vụ."},{"time":"Mục 3","title":"II. NÔNG NGHIỆP","script":"a. Điều kiện tự nhiên và tài nguyên thiên nhiên"},{"time":"Mục 4","title":"III. VẤN ĐỀ PHÁT TRIỂN NGÀNH LÂM NGHIỆP","script":"a. Thế mạnh"}]},{"id":"custom-th-1796129730307","isCustom":true,"grade":"12","topic":"ĐỊA LÍ NGÀNH KINH TẾ","title":"BÀI 11. CHUYỂN DỊCH CƠ CẤU KINH TẾ","duration":"Bài giảng GV","summary":"Nắm vững kiến thức lí thuyết.","sections":[{"heading":"BÀI 11. CHUYỂN DỊCH CƠ CẤU KINH TẾ","subgroups":[],"bullets":[]},{"heading":"I. Ý NGHĨA CỦA SỰ CHUYỂN DỊCH CƠ CẤU KINH TẾ","subgroups":[],"bullets":["Phát huy các lợi thế so sánh, sử dụng hợp lí các nguồn lực của đất nước, tái cơ cấu nền kinh tế theo hướng hiệu quả hơn.","Tăng cường cập nhật, áp dụng khoa học - công nghệ, tạo nên các phương thức quản lí mới, hiện đại. Qua đó, nâng cao trình độ lao động, tăng năng suất và hiệu quả lao động, góp phần nâng cao chất lượng cuộc sống của dân cư.","Thúc đẩy tăng trưởng kinh tế gắn với xã hội, bảo vệ môi trường và phát triển bền vững.","Tạo ra năng lực sản xuất hàng hoá với khối lượng lớn, chất lượng cao, tham gia vào các chuỗi giá trị toàn cầu, tăng năng lực cạnh tranh của nền kinh tế góp phần đẩy nhanh quá trình hội nhập với khu vực và thế giới."]},{"heading":"II. CHUYỂN DỊCH CƠ CẤU KINH TẾ THEO HƯỚNG CÔNG NGHIỆP HÓA – HIỆN ĐẠI HÓA","subgroups":[{"title":"1. Chuyển dịch cơ cấu kinh tế theo ngành","items":["Xu hướng chung:","Cơ cấu các ngành kinh tế trong GDP của nước ta đang có sự chuyển dịch tích cực theo hướng công nghiệp hoá, hiện đại hoá: giảm tỉ trọng ngành nông nghiệp, lâm nghiệp và thuỷ sản; tăng tỉ trọng ngành công nghiệp, xây dựng và ngành dịch vụ. Công nghiệp trở thành động lực chính trong tăng trưởng kinh tế của đất nước.","Trong mỗi nhóm ngành đang chuyển dịch cơ cấu theo hướng tăng tỉ trọng các ngành có hiệu quả kinh tế và hàm lượng khoa học - công nghệ cao, giảm tỉ trọng của các ngành có hiệu quả kinh tế thấp, sử dụng nhiều tài nguyên và lao động.","Quá trình chuyển dịch cơ cấu kinh tế theo ngành đang diễn ra tích cực, qua đó đạt được một số thành tựu, phù hợp với quá trình công nghiệp hoá, hiện đại hoá đất nước, với quá trình tái cấu trúc nền kinh tế dưới tác động của cuộc cách mạng khoa học - công nghệ. Tuy nhiên, quá trình chuyển dịch diễn ra còn chậm.","Chuyển dịch trong nội bộ các ngành kinh tế:","Đối với nhóm ngành nông nghiệp, lâm nghiệp và thuỷ sản:","Tăng tỉ trọng của ngành thuỷ sản, giảm tỉ trọng của ngành nông nghiệp. Trong nông nghiệp, ngành trồng trọt có sự chuyển đổi cơ cấu cây trồng theo hướng giảm diện tích cây trồng hàng năm không hiệu quả sang cây trồng có giá trị kinh tế cao như cây công nghiệp lâu năm, cây ăn quả. Tỉ trọng giá trị sản xuất ngành chăn nuôi ngày càng tăng trong cơ cấu nông nghiệp và phát triển theo hướng an toàn sinh học.","Phát triển nông nghiệp xanh, ứng dụng công nghệ cao, thích ứng với biến đổi khí hậu.","Chú trọng phát triển sản xuất nông nghiệp hàng hoá. Gắn kết chặt chẽ nông nghiệp, lâm nghiệp, thuỷ sản với công nghiệp chế biến và dịch vụ; xây dựng chuỗi giá trị sản xuất - chế biến - tiêu thụ, tạo thương hiệu, nâng cao giá trị nông sản.","Đối với nhóm ngành công nghiệp và xây dựng:","Giảm tỉ trọng nhóm ngành công nghiệp khai khoáng, tăng tỉ trọng nhóm ngành công nghiệp chế biến, chế tạo nhất là các ngành chế biến sâu; hướng đến mục tiêu phát triển bền vững.","Chú trọng phát triển các ngành ứng dụng công nghệ cao, các ngành công nghiệp xanh, thân thiện với môi trường, công nghiệp hỗ trợ được hình thành và phát triển. Dựa trên công nghệ mới, hiện đại để phát triển các ngành công nghiệp có lợi thế từ trước đó (sản xuất, chế biến thực phẩm; dệt may; giày, dép...) thúc đẩy sản xuất hàng xuất khẩu, đóng góp lớn vào giá trị gia tăng, giúp tạo nhiều việc làm.","Đối với nhóm ngành dịch vụ: Phát triển theo hướng đa dạng, dựa trên nền tảng công nghệ hiện đại, tăng cường chuyển đổi số, đặc biệt là trong các lĩnh vực thương mại điện tử, tài chính ngân hàng, bảo hiểm, y tế, giáo dục, logistics, du lịch...","Nguyên nhân: Sự chuyển dịch cơ cấu kinh tế như trên là kết quả của công cuộc Đổi mới, thực hiện công nghiệp hoá, hiện đại hoá đất nước; sự tác động của các yếu tố về khoa học - công nghệ, xu hướng khu vực hoá và quốc tế hoá.","Sự chuyển dịch cơ cấu ngành kinh tế dẫn đến sự chuyển dịch cơ cấu lao động trong các ngành kinh tế (gia tăng lực lượng lao động có kĩ thuật và trình độ cao hơn)."]},{"title":"2. Chuyển dịch theo thành phần kinh tế","items":["Biểu hiện:","Cơ cấu theo thành phần kinh tế có sự chuyển dịch tích cực, được thể hiện ở sự thay đổi về tỉ trọng của các thành phần kinh tế trong đóng góp vào GDP của cả nước.","Cơ cấu kinh tế theo thành phần kinh tế của nước ta có sự chuyển dịch theo hướng giảm tỉ trọng của kinh tế Nhà nước, tăng tỉ trọng của kinh tế ngoài Nhà nước và khu vực có vốn đầu tư nước ngoài.","Nguyên nhân: Sự chuyển dịch cơ cấu theo thành phần kinh tế là kết quả của đường lối phát triển nền kinh tế nhiều thành phần; tăng cường mở cửa, hội nhập với nền kinh tế của thế giới; áp dụng cơ chế thị trường theo định hướng xã hội chủ nghĩa.","Vai trò của các thành phần kinh tế:","Kinh tế Nhà nước giữ vai trò chủ đạo, nắm giữ những ngành then chốt như viễn thông, điện, xăng dầu, khai khoáng... và những lĩnh vực trọng yếu của nền kinh tế. Kinh tế Nhà nước có vai trò quan trọng trong việc bảo đảm ổn định kinh tế vĩ mô, các cân đối lớn của nền kinh tế, định hướng chiến lược phát triển, giữ vững quốc phòng, an ninh; là nguồn lực quan trọng để Nhà nước chi phối, can thiệp kịp thời đáp ứng các yêu cầu đột xuất, cấp bách phát sinh.","Kinh tế ngoài Nhà nước được khuyến khích phát triển ở tất cả các ngành, lĩnh vực mà pháp luật cho phép, nhất là trong lĩnh vực sản xuất, kinh doanh, dịch vụ. Đây là thành phần kinh tế phát huy nguồn lực trong nhân dân, tạo động lực thúc đẩy sự phát triển kinh tế của các địa phương và cả nước.","Kinh tế tập thể: có vai trò cung cấp dịch vụ cho các thành viên, liên kết phối hợp sản xuất kinh doanh, bảo vệ quyền lợi và tạo điều kiện để các thành viên nâng cao năng suất, hiệu quả sản xuất và phát triển bền vững.","Kinh tế tư nhân: là một trong những động lực quan trọng của nền kinh tế, được tạo mọi điều kiện để phát triển, được khuyến khích phát triển.","Kinh tế có vốn đầu tư nước ngoài được hình thành và phát triển trong vài thập kỉ gần đây, song giữ vai trò quan trọng trong nền kinh tế quốc dân. Đặc biệt, có vai trò lớn trong thu hút vốn đầu tư, công nghệ, phương thức quản lí hiện đại, góp phần thúc đẩy quá trình tham gia vào chuỗi giá trị sản xuất toàn cầu và hội nhập quốc tế của nước ta."]},{"title":"3. Chuyển dịch cơ cấu kinh tế theo lãnh thổ","items":["Mục đích: Chuyển dịch cơ cấu kinh tế theo lãnh thổ nhằm phát huy tối đa lợi thế của các vùng, tăng cường tính liên kết nội vùng và liên vùng, hình thành cơ cấu lãnh thổ hợp lí, tạo không gian phát triển mới.","Biểu hiện:","Trên phạm vi cả nước:","Hình thành 6 vùng kinh tế - xã hội, 4 vùng kinh tế trọng điểm, và một số vùng động lực. Sự chuyển dịch cơ cấu kinh tế và phân hoá sản xuất giữa các vùng đã phát huy được thế mạnh giữa các vùng, khai thác hiệu quả nguồn lực của mỗi vùng trong phát triển kinh tế và hội nhập quốc tế.","Trong nông nghiệp, hình thành các vùng chuyên canh, khu nông nghiệp công nghệ cao, trang trại...","Trong công nghiệp là sự hình thành và phát triển của các khu công nghiệp, khu chế xuất, khu công nghiệp công nghệ cao, sự mở rộng các trung tâm công nghiệp... với vai trò là động lực của quá trình công nghiệp hoá, hiện đại hoá đất nước.","Trong dịch vụ, hình thành các trung tâm du lịch, các trung tâm thương mại, tài chính, ngân hàng...","Nguyên nhân: Sự chuyển dịch cơ cấu kinh tế theo lãnh thổ là kết quả của sự chuyển dịch cơ cấu kinh tế theo ngành và theo thành phần kinh tế ở nước ta. Sự chuyển dịch này hướng đến mục tiêu khai thác tốt hơn lợi thế của các lãnh thổ khác nhau, huy động được các nguồn lực cả về tài nguyên, lao động, nguồn vốn, khoa học - công nghệ... để mang lại hiệu quả cao cả về kinh tế - xã hội và bảo vệ môi trường."]}],"bullets":["Khái niệm: Chuyển dịch cơ cấu kinh tế theo hướng công nghiệp hoá, hiện đại hoá là quá trình chuyển đổi toàn diện nền kinh tế và đời sống xã hội, dựa chủ yếu vào sự phát triển của công nghiệp và dịch vụ trên nền tảng áp dụng khoa học - công nghệ, đổi mới sáng tạo, phù hợp với quá trình hội nhập và phát triển bền vững của đất nước.","Chuyển dịch cơ cấu kinh tế theo hướng công nghiệp hoá, hiện đại hoá không chỉ đạt được mục tiêu tăng trưởng mà còn hướng đến sự phát triển bền vững trong đó, một bộ phận rất quan trọng và không thể thiếu trong phát triển các ngành kinh tế và quy hoạch lãnh thổ là bảo vệ môi trường.","Trong những năm qua, cơ cấu kinh tế nước ta có sự chuyển dịch mạnh mẽ theo hướng công nghiệp hoá, hiện đại hoá và được thể hiện rõ nhất ở sự chuyển dịch cơ cấu ngành kinh tế, thành phần kinh tế, lãnh thổ kinh tế và cơ cấu lao động xã hội:"]}],"keywords":["BÀI 11. CHUYỂN DỊCH CƠ CẤU K","Ý NGHĨA CỦA SỰ CHUYỂN DỊCH C","CHUYỂN DỊCH CƠ CẤU KINH TẾ T"],"memoryTip":"Ôn theo thứ tự: Nhìn Sơ đồ tư duy để nhớ khung ý lớn (Bậc 1) → Ý chính (Bậc 2) → Dùng nút Highlight đánh dấu ý phụ dễ nhầm!","mindmap":{"root":"BÀI 11. CHUYỂN DỊCH CƠ CẤU KINH TẾ","branches":[{"title":"BÀI 11. CHUYỂN DỊCH CƠ CẤU KINH TẾ","leaves":["Nội dung chi tiết"]},{"title":"I. Ý NGHĨA CỦA SỰ CHUYỂN DỊCH CƠ CẤU KIN…","leaves":["Phát huy các lợi thế so sánh, sử dụng hợp lí các…","Tăng cường cập nhật, áp dụng khoa học - công ngh…","Thúc đẩy tăng trưởng kinh tế gắn với xã hội, bảo…","Tạo ra năng lực sản xuất hàng hoá với khối lượng…"]},{"title":"II. CHUYỂN DỊCH CƠ CẤU KINH TẾ THEO HƯỚN…","leaves":["1. Chuyển dịch cơ cấu kinh tế theo ngành","2. Chuyển dịch theo thành phần kinh tế","3. Chuyển dịch cơ cấu kinh tế theo lãnh thổ"]}]},"videoSteps":[{"time":"Mục 1","title":"BÀI 11. CHUYỂN DỊCH CƠ CẤU KINH TẾ","script":"BÀI 11. CHUYỂN DỊCH CƠ CẤU KINH TẾ"},{"time":"Mục 2","title":"I. Ý NGHĨA CỦA SỰ CHUYỂN DỊCH CƠ CẤU KINH TẾ","script":"Phát huy các lợi thế so sánh, sử dụng hợp lí các nguồn lực của đất nước, tái cơ cấu nền kinh tế theo hướng hiệu quả hơn."},{"time":"Mục 3","title":"II. CHUYỂN DỊCH CƠ CẤU KINH TẾ THEO HƯỚNG CÔNG NGHIỆP HÓA – HIỆN ĐẠI HÓA","script":"Xu hướng chung:"}]},{"id":"custom-th-1796129670671","isCustom":true,"grade":"12","topic":"DÂN SỐ","title":"BÀI 9. ĐÔ THỊ HOÁ","duration":"Bài giảng GV","summary":"Nắm vững kiến thức lí thuyết.","sections":[{"heading":"BÀI 9. ĐÔ THỊ HÓA","subgroups":[{"title":"1. Lịch sử đô thị hoá ở Việt Nam","items":["Thể kỉ III trước Công nguyên, nước ta hình thành đô thị đầu tiên là Thành Cổ Loa với chức năng hành chính là kinh đô của Nhà nước Âu Lạc.","Thời kì phong kiến đến năm 1986:","Thời kì phong kiến số lượng đô thị nước ta rất ít, chủ yếu phân bố ở khu vực ven sông, ven biển với chức năng chính là hành chính, thương mại, quân sự (Hoa Lư, Thăng Long...).","Thời Pháp thuộc, hệ thống đô thị được hình thành và phát triển với chức năng hành chính, kinh tế, quân sự (Hà Nội, Hải Phòng, Huế, Đà Nẵng, Sài Gòn...).","Từ Cách mạng tháng Tám đến năm 1975, quá trình đô thị hoá diễn ra chậm, tỉ lệ dân thành thị và số lượng đô thị tăng chậm.","Giai đoạn 1975 - 1986, quá trình đô thị hoá ở nước ta diễn ra chậm.","Từ khi nước ta thực hiện công cuộc đổi mới (1986) đến nay cùng với quá trình công nghiệp hoá và hiện đại hoá, đô thị nước ta diễn ra nhanh hơn."]},{"title":"2. Đặc điểm đô thị hóa","items":["Đô thị hóa gắn liền với công nghiệp hóa, hiện đại hóa","Trong những năm qua, số dân thành thị và tỉ lệ dân thành thị của nước ta liên tục tăng cùng với quá trình phát triển kinh tế. Tuy nhiên, tỉ lệ dân thành thị vẫn còn thấp so với các nước trên thế giới.","Tỉ lệ dân thành thị giữa các vùng có sự khác biệt. Năm 2025, tỉ lệ dân thành thị của Đông Nam Bộ lớn nhất cả nước.","Đô thị hóa gắn liền với công nghiệp hóa, hiện đại hóa:","Công nghiệp hóa kéo theo sự hình thành khu công nghiệp, khu chế xuất (Hòa Khánh, Tân Thuận...), thu hút lao động đến.","Hiện đại hóa giúp cải thiện hạ tầng: điện - nước - giao thông - nhà ở - giáo dục - y tế, khiến người dân muốn chuyển đến sinh sống, làm việc.","⇒ Kinh tế phát triển, việc quy hoạch đô thị được cải thiện làm xuất hiện ngày càng nhiều đô thị hiện đại, đô thị thông minh, đô thị xanh. Hà Nội, TP. Hồ Chí Minh trở thành cực tăng trưởng kinh tế và trung tâm đổi mới sáng tạo của cả nước.","Đô thị ngày càng mở rộng không gian và chức năng","Không gian đô thị ngày càng được mở rộng cả theo chiều rộng, chiều cao và không gian ngầm đặc biệt ở các đô thị lớn như Hà Nội, TP. Hồ Chí Minh. Cảnh quan đô thị hiện đại, văn minh, xu hướng phát triển đô thị xanh, phát triển các vùng đô thị.","Mở rộng theo chiều rộng:","Mở rộng địa giới hành chính.","Phát triển các khu đô thị vệ tinh, đô thị mới: Như Khu đô thị Ecopark (Hưng Yên) phục vụ cho Hà Nội, Khu đô thị Nam Sài Gòn, Đô thị Cảng Hiệp Phước (TP. Hồ Chí Minh).","Mở rộng theo chiều cao: Xu hướng xây dựng các tòa nhà cao tầng trở nên phổ biến để tiết kiệm quỹ đất.","Chung cư cao tầng: Trở thành hình thức nhà ở chủ đạo tại các thành phố lớn để giải quyết nhu cầu nhà ở cho người dân, đặc biệt là người thu nhập trung bình và lao động nhập cư.","Văn phòng, trung tâm thương mại.","Xu hướng phát triển đô thị xanh:","“Xanh hóa đô thị” là xu hướng tất yếu và ngày càng được chú trọng nhằm cải thiện chất lượng môi trường sống, nâng cao sức khỏe cộng đồng và hướng tới phát triển đô thị bền vững. Đó là mô hình phát triển đô thị bền vững, thân thiện với môi trường. Xu hướng này thể hiện ở việc:","Quy hoạch không gian xanh: Chú trọng dành quỹ đất cho công viên, vườn hoa, hồ nước,...","Phát triển giao thông xanh: Khuyến khích sử dụng phương tiện công cộng, xe điện, xây dựng làn đường dành cho xe đạp và đi bộ.","Ứng dụng công nghệ trong quản lý môi trường: Sử dụng năng lượng Mặt Trời cho chiếu sáng công cộng, hệ thống xử lý nước thải, rác thải thông minh.","Kiến trúc xanh: Khuyến khích các công trình xây dựng sử dụng vật liệu thân thiện môi trường, tiết kiệm năng lượng, có hệ thống cây xanh trên mái hoặc mặt tiền.","Chức năng đô thị: Ngày nay các đô thị không chỉ có chức năng hành chính mà còn là trung tâm kinh tế, văn hóa, đổi mới sáng tạo, có ý nghĩa thu hút đầu tư, lan tỏa sự phát triển đến các địa phương lân cận.","Mức độ đô thị hóa khác nhau giữa các vùng, các tỉnh, thành phố.","Mức độ đô thị hóa chênh lệch giữa các vùng: Năm 2025, vùng có tỉ lệ đô thị hóa cao nhất là Đông Nam Bộ 61,0%. Vùng có tỉ lệ đô thị hóa thấp nhất là Trung du và miền núi phía Bắc 21,6%.","Mức độ đô thị hóa cũng chênh lệch lớn giữa các tỉnh, thành phố: Năm 2024, tỉ lệ dân thành thị của TP. Hồ Chí Minh là 78,1% cao nhất cả nước; Hà Nội là 49,1%; Huế là 52,8%; Quảng Ninh là 69%; Vĩnh Long 17,9%.","Gia tăng nhanh dân số cơ học tại các đô thị","Hà Nội: Hà Nội cũng là cực hút dân cư từ các tỉnh Đồng bằng sông Hồng, Trung du miền núi phía Bắc và Bắc Trung Bộ. Sự gia tăng dân số cơ học tạo áp lực lớn lên hạ tầng giao thông, nhà ở và các dịch vụ công cộng của thủ đô.","Huế: Mặc dù tốc độ không nhanh bằng các đô thị trên, Huế vẫn có sự gia tăng dân số cơ học nhất định, chủ yếu là sinh viên và lao động trong ngành du lịch, dịch vụ và hành chính.","Đà Nẵng: Là trung tâm kinh tế, du lịch của miền Trung, Đà Nẵng thu hút lượng lớn lao động từ các tỉnh lân cận như Quảng Ngãi, Huế. Tốc độ đô thị hóa nhanh chóng và các dự án phát triển du lịch, dịch vụ đã tạo ra nhiều việc làm.","TP. Hồ Chí Minh: Luôn là đô thị có tỉ lệ nhập cư cao nhất cả nước. Mỗi năm, hàng trăm nghìn người từ các tỉnh miền Tây, miền Đông Nam Bộ và cả miền Trung, miền Bắc đến TP. Hồ Chí Minh để tìm kiếm việc làm và cơ hội. Sự gia tăng dân số này thể hiện rõ qua mật độ dân số cao, sự mở rộng không gian đô thị và sự hình thành các khu dân cư tự phát, nhà trọ dày đặc."]}],"bullets":[]},{"heading":"II. ẢNH HƯỞNG CỦA ĐÔ THỊ HÓA","subgroups":[{"title":"1. Tác động tích cực","items":["Đô thị hoá là động lực phát triển kinh tế của cả nước và các địa phương. Các đô thị đóng góp lớn vào GDP của vùng. Năm 2024, mặc dù chỉ chiếm 38,4% số lao động đang làm việc của cả nước nhưng đô thị đóng góp tới 70% GDP, tạo nguồn thu chủ yếu cho ngân sách. Trình độ đô thị hoá càng cao, tỉ lệ lao động đô thị càng lớn thì đóng góp cho GDP càng nhiều, thúc đẩy tăng trưởng kinh tế càng nhanh.","Đô thị hoá tăng cường cơ sở hạ tầng kĩ thuật, xã hội như điện nước, đường sá, trường học, bệnh viện, hệ thống thông tin liên lạc, thương mại, ngân hàng, tài chính... phục vụ tốt hơn cho sản xuất, kinh doanh, tạo cơ hội thu hút vốn đầu tư từ bên ngoài.","Đô thị hóa kéo theo sự dịch chuyến lao động nông nghiệp sang công nghiệp và dịch vụ có năng suất cao hơn. Năng suất lao động cao là nhân tố quyết định phát triển kinh tế, tiến bộ xã hội, nâng cao thu nhập và chất lượng cuộc sống.","Đô thị hóa nâng cao chất lượng lao động. Năm 2024, tỉ lệ lao động từ 15 tuổi trở lên đã qua đào tạo ở thành thị là 42,4%, trong khi nông thôn là 19,7%.","Đô thị hóa nông thôn góp phần phát triển và chuyển dịch cơ cấu kinh tế, giải quyết việc làm cho lao động nông thôn; lan tỏa và phổ biến rộng rãi lối sống thành thị vào nông thôn; môi trường, cảnh quan nông thôn biến đổi theo hướng hiện đại hơn."]},{"title":"2. Tác động tiêu cực","items":["Đô thị hoá diễn ra tự phát, không theo quy hoạch gây sức ép đến vấn đề việc làm; quá tải về cơ sở hạ tầng, cơ sở vật chất kĩ thuật; nảy sinh các vấn đề an ninh xã hội và ô nhiễm môi trường, phân hóa giàu nghèo..."]}],"bullets":[]}],"keywords":["1. Lịch sử đô thị hoá ở Việt Nam","2. Đặc điểm đô thị hóa","II. ẢNH HƯỞNG CỦA ĐÔ THỊ HÓA","1. Tác động tích cực","2. Tác động tiêu cực"],"memoryTip":"Ôn theo thứ tự: Nhìn Sơ đồ tư duy để nhớ khung ý lớn (Bậc 1) → Ý chính (Bậc 2) → Dùng nút Highlight đánh dấu ý phụ dễ nhầm!","mindmap":{"root":"BÀI 9. ĐÔ THỊ HOÁ","branches":[{"title":"BÀI 9. ĐÔ THỊ HÓA","leaves":["1. Lịch sử đô thị hoá ở Việt Nam","2. Đặc điểm đô thị hóa"]},{"title":"II. ẢNH HƯỞNG CỦA ĐÔ THỊ HÓA","leaves":["1. Tác động tích cực","2. Tác động tiêu cực"]}]},"videoSteps":[{"time":"Mục 1","title":"BÀI 9. ĐÔ THỊ HÓA","script":"Thể kỉ III trước Công nguyên, nước ta hình thành đô thị đầu tiên là Thành Cổ Loa với chức năng hành chính là kinh đô của Nhà nước Âu Lạc."},{"time":"Mục 2","title":"II. ẢNH HƯỞNG CỦA ĐÔ THỊ HÓA","script":"Đô thị hoá là động lực phát triển kinh tế của cả nước và các địa phương. Các đô thị đóng góp lớn vào GDP của vùng. Năm 2024, mặc dù chỉ chiếm 38,4% số lao động đang làm việc của cả nước nhưng đô thị đóng góp tới 70% GDP, tạo nguồn thu chủ yếu cho ngân sách. Trình độ đô thị hoá càng cao, tỉ lệ lao động đô thị càng lớn thì đóng góp cho GDP càng nhiều, thúc đẩy tăng trưởng kinh tế càng nhanh."}]},{"id":"custom-th-1796129622054","isCustom":true,"grade":"12","topic":"DÂN SỐ","title":"Bài 8. LAO ĐỘNG VÀ VIỆC LÀM","duration":"Bài giảng GV","summary":"Nắm vững kiến thức lí thuyết.","sections":[{"heading":"BÀI 8. LAO ĐỘNG VÀ VIỆC LÀM","subgroups":[{"title":"1. Số lượng lao động","items":["Nước ta có nguồn lao động dồi dào. Năm 2025, lực lượng lao động của nước ta là 53,6 triệu người, chiếm 52,4% tổng số dân.","Mỗi năm, nguồn lao động nước ta tăng thêm khoảng 1 triệu người.","Nguồn lao động dồi dào đóng vai trò quan trọng đối với các ngành kinh tế:","Là nhân tố thu hút vốn đầu tư nước ngoài vào nước ta.","Tạo ra lợi thế cạnh tranh trong phát triển kinh tế - xã hội với các nước trong khu vực và trên thế giới."]},{"title":"2. Chất lượng lao động","items":["Lao động nước ta cần cù, sáng tạo, có nhiều kinh nghiệm sản xuất trong các ngành nông nghiệp, lâm nghiệp, thuỷ sản, tiểu thủ công nghiệp...","Chất lượng lao động ngày càng được nâng lên nhờ những thành tựu phát triển kinh tế, y tế, văn hóa, giáo dục – đào tạo.","Tỉ lệ lao động đã qua đào tạo liên tục tăng, đặc biệt là lao động có trình độ cao ngày càng chiếm tỉ lệ lớn ⇒ đáp ứng ngày càng tốt hơn yêu cầu cơ bản của doanh nghiệp và thị trường. Năm 2024, tỉ lệ lao động được đào tạo từ sơ cấp trở lên chiếm 28,4%.","So với yêu cầu công nghiệp hoá, hiện đại hoá, lao động nước ta còn hạn chế về thể lực; trình độ chuyên môn kĩ thuật và tác phong lao động công nghiệp.","Chất lượng lao động có sự phân hoá theo vùng. Đồng bằng sông Hồng có tỉ lệ lao động từ 15 tuổi trở lên đã qua đào tạo cao nhất cả nước (39,2% năm 2024).","Lao động Việt Nam năng động, dễ dàng tiếp thu khoa học - công nghệ hiện đại trong sản xuất ⇒ góp phần nâng cao năng suất lao động và hội nhập với quốc tế.","Năng suất lao động xã hội đã có tăng trưởng khá nhưng vẫn còn thấp so với một số nước trong khu vực Đông Nam Á."]},{"title":"3. Phân bố lao động","items":["Lao động phân bố không đều giữa thành thị và nông thôn: Năm 2025, lao động ở nông thôn nước ta là 32,6 triệu người, lao động ở thành thị là hơn 21,0 triệu người.","Lao động phân bố không đều giữa các vùng: Năm 2025, Đồng bằng sông Hồng có số lượng lao động lớn nhất cả nước (chiếm 23,3% tổng số lao động cả nước), trong khi vùng Bắc Trung Bộ chỉ chiếm 10,4%, thấp nhất trong các vùng."]}],"bullets":[]},{"heading":"II. SỬ DỤNG LAO ĐỘNG","subgroups":[{"title":"1. Theo ngành kinh tế","items":["Nguyên nhân: Do kết quả của quá trình công nghiệp hóa, hiện đại hóa đất nước.","Đặc điểm:","Tỉ trọng lao động ở khu vực dịch vụ là lớn nhất","Cơ cấu lao động theo ngành kinh tế của nước ta có sự chuyển dịch phù hợp với đường lối phát triển kinh tế - xã hội đất nước theo hướng công nghiệp hoá, hiện đại hoá: giảm tỉ lệ lao động trong khu vực nông nghiệp, lâm nghiệp và thuỷ sản; tăng tỉ lệ lao động trong khu vực công nghiệp và xây dựng, dịch vụ."]},{"title":"2. Theo thành phần kinh tế","items":["Nguyên nhân: Việt Nam chủ trương phát triển nền kinh tế thị trường định hướng xã hội chủ nghĩa nhằm huy động nguồn lực phát triển từ nhiều thành phần kinh tế của đất nước.","Đặc điểm:","Nước ta có nhiều thành phần kinh tế.","Tỉ trọng lao động ở khu vực ngoài Nhà nước là lớn nhất.","Cơ cấu lao động theo thành phần kinh tế có sự thay đổi theo hướng giảm tỉ lệ lao động khu vực kinh tế Nhà nước, tăng tỉ lệ lao động khu vực có vốn đầu tư nước ngoài."]}],"bullets":[]},{"heading":"II. VẤN ĐỀ VIỆC LÀM VÀ HƯỚNG GIẢI QUYẾT","subgroups":[{"title":"1. Vấn đề việc làm","items":["Việc làm có vai trò đặc biệt quan trọng đối với cuộc sống của mỗi cá nhân, mỗi gia đình và toàn xã hội. Vì vậy, Nhà nước đã ban hành nhiều chính sách tạo điều kiện, hỗ trợ, khuyến khích, thu hút mọi thành phần kinh tế đầu tư tạo việc làm.","Sự phát triển của đất nước, các ngành sản xuất, các thành phần kinh tế ngày càng đa dạng tạo nhiều việc làm mới, góp phần quan trọng giải quyết vấn đề việc làm cho số lao động tăng thêm hằng năm nên hầu hết lao động nước ta có việc làm, tỉ lệ thất nghiệp và tỉ lệ thiếu việc làm khá thấp.","Khu vực thành thị thường có tỉ lệ thất nghiệp cao hơn khu vực nông thôn nhưng tình trạng thiếu việc làm thì ngược lại. Nguyên nhân:","Do chức năng kinh tế chủ yếu của đô thị là hoạt động sản xuất công nghiệp và dịch vụ đòi hỏi nguồn lao động phải có chất lượng nhất định, trong khi trình độ lao động ở khu vực này còn hạn chế.","Hoạt động công nghiệp và dịch vụ diễn ra thường xuyên quanh năm, có số lượng lao động từ ban đầu tương đối cố định; việc mở rộng sản xuất với quy mô lớn hơn không phải diễn ra thường xuyên nên nhu cầu lao động bổ sung không lớn.","Việc làm vẫn là một vấn đề kinh tế - xã hội lớn ở nước ta hiện nay: Các việc làm giản đơn còn phổ biến, những công việc này có năng suất thấp, thu nhập không cao.","Trong những năm gần đây, việc hội nhập sâu rộng vào nền kinh tế quốc tế đem lại cho người lao động ở nước ta nhiều cơ hội việc làm, nâng cao tay nghề và chất lượng lao động.","Sự phát triển mạnh mẽ của khoa học - công nghệ tạo ra những thay đổi mang tính đột phá về việc làm."]},{"title":"2. Hướng giải quyết việc làm:","items":["Hoàn thiện chính sách, luật pháp về lao động nhằm khuyến khích, hỗ trợ, huy động mọi nguồn lực đầu tư tạo việc làm.","Thúc đẩy tạo việc làm mới thông qua phát triển các ngành kinh tế, phát triển kinh tế số, đổi mới sáng tạo...","Đẩy mạnh việc đào tạo, dạy nghề nâng cao chất lượng lao động, bao gồm cả trình độ chuyên môn kĩ thuật, kĩ năng làm việc, tác phong công nghiệp…","Tạo ra lao động chất lượng.","Đáp ứng nhu cầu thị trường lao động.","Khuyến khích sự đa dạng trong lựa chọn nghề nghiệp.","Tăng cường khả năng tự chủ và khởi nghiệp.","Phát triển hệ thống tư vấn, thông tin về thị trường lao động, việc làm nhằm nâng cao năng lực dự báo về nhu cầu việc làm, kết nối thông tin lao động - việc làm nhanh nhất, giao dịch minh bạch và hiệu quả.","Ý nghĩa của việc nâng cao năng lực dự báo về nhu cầu việc làm:","Chủ động trong quy hoạch và đào tạo.","Giảm thiểu thất nghiệp và dư thừa lao động.","Khích lệ đào tạo theo nhu cầu thị trường.","Hỗ trợ quy hoạch chiến lược cho phát triển kinh tế.","Tăng cường sự linh hoạt của lao động.","Xây dựng và thực hiện tốt hệ thống bảo hiểm xã hội, bảo hiểm thất nghiệp, hỗ trợ tích cực để người mất việc sớm trở lại làm việc.","Đẩy mạnh hợp tác quốc tế về lao động."]}],"bullets":[]}],"keywords":["1. Số lượng lao động","2. Chất lượng lao động","3. Phân bố lao động","II. SỬ DỤNG LAO ĐỘNG","1. Theo ngành kinh tế","2. Theo thành phần kinh tế","1. Vấn đề việc làm","2. Hướng giải quyết việc làm"],"memoryTip":"Ôn theo thứ tự: Nhìn Sơ đồ tư duy để nhớ khung ý lớn (Bậc 1) → Ý chính (Bậc 2) → Dùng nút Highlight đánh dấu ý phụ dễ nhầm!","mindmap":{"root":"Bài 8. LAO ĐỘNG VÀ VIỆC LÀM","branches":[{"title":"BÀI 8. LAO ĐỘNG VÀ VIỆC LÀM","leaves":["1. Số lượng lao động","2. Chất lượng lao động","3. Phân bố lao động"]},{"title":"II. SỬ DỤNG LAO ĐỘNG","leaves":["1. Theo ngành kinh tế","2. Theo thành phần kinh tế"]},{"title":"II. VẤN ĐỀ VIỆC LÀM VÀ HƯỚNG GIẢI QUYẾT","leaves":["1. Vấn đề việc làm","2. Hướng giải quyết việc làm:"]}]},"videoSteps":[{"time":"Mục 1","title":"BÀI 8. LAO ĐỘNG VÀ VIỆC LÀM","script":"Nước ta có nguồn lao động dồi dào. Năm 2025, lực lượng lao động của nước ta là 53,6 triệu người, chiếm 52,4% tổng số dân."},{"time":"Mục 2","title":"II. SỬ DỤNG LAO ĐỘNG","script":"Nguyên nhân: Do kết quả của quá trình công nghiệp hóa, hiện đại hóa đất nước."},{"time":"Mục 3","title":"II. VẤN ĐỀ VIỆC LÀM VÀ HƯỚNG GIẢI QUYẾT","script":"Việc làm có vai trò đặc biệt quan trọng đối với cuộc sống của mỗi cá nhân, mỗi gia đình và toàn xã hội. Vì vậy, Nhà nước đã ban hành nhiều chính sách tạo điều kiện, hỗ trợ, khuyến khích, thu hút mọi thành phần kinh tế đầu tư tạo việc làm."}]},{"id":"custom-th-1796129497587","isCustom":true,"grade":"12","topic":"DÂN SỐ","title":"Bài 7. Dân số","duration":"Bài giảng GV","summary":"Nắm vững kiến thức lí thuyết.","sections":[{"heading":"BÀI 7: DÂN SỐ VIỆT NAM","subgroups":[],"bullets":[]},{"heading":"I. ĐẶC ĐIỂM DÂN SỐ","subgroups":[{"title":"1. Quy mô và gia tăng dân số","items":["Năm 2025, Việt Nam có số dân là 102,3 triệu người, đứng thứ 3 trong khu vực Đông Nam Á và đứng thứ 16 trong số hơn 200 quốc gia và vùng lãnh thổ trên thế giới. Quy mô dân số nước ta lớn, tiếp tục tăng lên nhưng có xu hướng tăng chậm lại.","Dân số nước ta tăng nhanh trong nửa cuối thế kỉ XX, ở giai đoạn 1954 - 1960 mức gia tăng dân số lên tới 3,9% đã dẫn tới hiện tượng bùng nổ dân số. Từ năm 1989 đến nay, tỉ lệ tăng dân số có xu hướng giảm nhờ chính sách dân số phù hợp với các chiến lược phát triển kinh tế - xã hội."]},{"title":"2. Cơ cấu dân số","items":["Cơ cấu dân số theo giới tính","Cơ cấu dân số theo giới tính của Việt Nam khá cân bằng. Năm 2025, tỉ lệ nam, nữ trong tổng số dân là 49,87% và 50,13% (hay tỉ số giới tính của dân số nước ta là 99,5 nam/100 nữ).","Tỉ số giới tính có sự khác nhau giữa các nhóm tuổi. Tình trạng mất cân bằng giới tính đang diễn ra ở lứa tuổi sơ sinh khá nghiêm trọng: Năm 2025, tỉ số giới tính khi sinh có sự chênh lệch lớn 110 bé trai/100 bé gái. Nguyên nhân của tình trạng này chủ yếu do yếu tố tâm lí xã hội. Mất cân bằng giới tính khi sinh gây ra những khó khăn về phát triển kinh tế - xã hội trong tương lai.","Cơ cấu dân số theo tuổi","Do sự phát triển kinh tế, điều kiện sống và các dịch vụ y tế được cải thiện khiến mức sinh giảm, tuổi thọ tăng ⇒ Cơ cấu dân số theo nhóm tuổi ở nước ta có sự biến đổi theo hướng giảm tỉ trọng dân số nhóm 0 - 14 tuổi, tăng tỉ trọng dân số từ 65 tuổi trở lên.","Việt Nam đang có cơ cấu dân số vàng nhưng cũng bước vào thời kì già hoá dân số. Theo dự báo của Tổng cục Thống kê, thời kì này của Việt Nam sẽ kéo dài khoảng 20 năm.","⇒ Duy trì mức sinh hợp lí và cải thiện chính sách an sinh xã hội là vấn đề cấp thiết để vừa đảm bảo nguồn lao động cho các ngành kinh tế vừa chăm sóc sức khoẻ cho người cao tuổi.","Cơ cấu dân số theo dân tộc","Nước ta có 54 dân tộc anh em cùng sinh sống, trong đó chiếm tỉ lệ lớn nhất là dân tộc Kinh khoảng 85% tổng số dân, các dân tộc thiểu số (Tày, Thái, Mường, Khơ-me...) chiếm khoảng 15% năm 2024. Các dân tộc sinh sống đan xen nhau khá phổ biến trên các vùng miền của Tổ quốc. Các dân tộc luôn đoàn kết, phát huy kinh nghiệm sản xuất; giữ gìn văn hoá, bản sắc dân tộc trong quá trình hội nhập và phát triển kinh tế - xã hội.","Nước ta có hơn 5,3 triệu người Việt Nam ở nước ngoài, là bộ phận không tách rời và là một nguồn lực của cộng đồng dân tộc Việt Nam, luôn hướng về quê hương, đất nước, đóng góp tích cực vào quá trình, phát triển kinh tế - xã hội đất nước và hội nhập quốc tế.","Cơ cấu dân số theo trình độ học vấn","Trình độ học vấn của người dân Việt Nam được nâng cao dần. Năm 2024, tỉ lệ dân số từ 15 tuổi trở lên biết chữ đạt 96,6%. Số năm đi học trung bình của dân số từ 25 tuổi trở lên là 9,6 năm.","Tuy nhiên, trình độ học vấn có sự khác biệt đáng kể giữa thành thị với nông thôn và giữa các vùng."]},{"title":"3. Phân bố dân cư","items":["Mật độ dân số trung bình của nước ta là 309 người/km² năm 2025, cao gấp 5 lần mức trung bình thế giới.","Dân cư phân bố không đều và chưa hợp lý:","Giữa các vùng kinh tế:","Đồng bằng sông Hồng có mật độ dân số cao nhất là 1 041 người/km² (năm 2025).","Trung du và miền núi phía Bắc có mật độ dân số thấp là 138 người/km² (năm 2025).","Giữa thành thị và nông thôn: Dân cư nước ta chủ yếu sinh sống ở nông thôn. Năm 2025, tỉ lệ dân nông thôn là 61,4%, tỉ lệ dân thành thị là 38,6% tổng số dân. Tuy nhiên, tỉ lệ dân thành thị và nông thôn đang có sự thay đổi theo thời gian. Tỉ lệ dân thành thị tăng lên trong tổng dân số do quá trình công nghiệp hoá, hiện đại hoá đẩy nhanh quá trình đô thị hoá ở nước ta. Dân cư phân bố chưa hợp lí, gây ra những khó khăn trong khai thác tài nguyên, giải quyết vấn đề việc làm..."]}],"bullets":[]},{"heading":"II. THẾ MẠNH VÀ HẠN CHẾ VỀ DÂN SỐ","subgroups":[{"title":"1. Thế mạnh","items":["Dân số đông nên nước ta có","⇒ nguồn lao động dồi dào đáp ứng đủ yêu cầu về nhân lực để phát triển nền kinh tế đa ngành.","⇒ nhu cầu về hàng hoá, dịch vụ lớn → thị trường tiêu thụ rộng lớn → tạo động lực phát triển kinh tế - xã hội.","⇒ giá nhân công thấp tăng sức hấp dẫn thu hút sự đầu tư cả trong nước và nước ngoài.","⇒ tạo ra lực lượng hùng hậu để bảo vệ vững chắc an ninh đất nước.","Gia tăng dân số giảm, tăng chậm; mức sinh thấp","⇒ Nâng cao chất lượng dân số và chất lượng cuộc sống dân cư.","Nước ta có cơ cấu dân số vàng do đó","⇒ làm tăng khả năng tích lũy trong nước tạo điều kiện để tăng đầu tư cho các lĩnh vực kinh tế.","⇒ nguồn lao động dồi dào, góp phần vào tạo ra của cải vật chất lớn cho xã hội tạo điều kiện thúc đẩy nền kinh tế phát triển mạnh.","Nước ta có nhiều dân tộc","⇒ tạo nên sự đa dạng về bản sắc văn hoá (54 dân tộc với phong tục, tập quán khác nhau) → có giá trị để phát triển du lịch.","⇒ các dân tộc có truyền thống luôn đoàn kết bên nhau, phát huy truyền thống sản xuất, văn hóa, phong tục tập quán tạo nên sức mạnh trong xây dựng và phát triển kinh tế đất nước."]},{"title":"2. Hạn chế","items":["Quy mô dân số lớn và tăng lên hằng năm làm nảy sinh","⇒ thách thức về an ninh lương thực, năng lượng; đảm bảo việc làm, giáo dục, y tê; sử dụng tài nguyên, bảo vệ môi trường...","Số lượng và tỉ lệ người cao tuổi ngày càng lớn","⇒ đòi hỏi tăng chi phí cho an sinh xã hội, dịch vụ y tế...","Sự đa dạng về thành phần dân tộc","⇒ dễ bị tác động của thế lực thù địch gây mất ổn định → phải luôn quan tâm và chú trọng những chính sách đoàn kết dân tộc nhằm phát huy nguồn sức mạnh tổng hợp vào công cuộc xây dựng và bảo vệ đất nước.","Sự chênh lệch về trình độ phát triển kinh tế - xã hội giữa các dân tộc","⇒ trình độ và mức sống của các dân tộc ít người còn thấp, việc bảo tồn và phát huy các giá trị truyền thống của các dân tộc gặp khó khăn → phải chú trọng đầu tư hơn nữa đối với việc phát triển kinh tế xã hội ở các vùng này. Đó là cơ sở để củng cố khối đoàn kết giữa các dân tộc, giúp giữ vững an ninh, quốc phòng vùng biên giới.","Phân bố dân cư không đều giữa các vùng kinh tế gây ra nhiều thách thức.","Ở những khu vực dân cư tập trung, mật độ quá cao ⇒ gây sức ép đến việc sử dụng tài nguyên thiên nhiên, bảo vệ môi trường; quá tải trong việc đáp ứng nhu cầu về việc làm, dịch vụ y tế, giáo dục...","Những khu vực dân cư thưa thớt ⇒ thiếu lao động để khai thác tài nguyên thiên nhiên, khó khăn trong việc xây dựng cơ sở hạ tầng, phát triển kinh tế - xã hội.","Dân cư phân bố không đồng đều giữa thành thị và nông thôn sẽ gây ra những ảnh hưởng:","Ở thành thị: Các thành thị phần lớn tập trung ở đồng bằng, quá trình đô thị hoá không đi đôi với quá trình công nghiệp hoá nên khó khăn đến vấn đề giải quyết việc làm.","Ở nông thôn: Người lao động chưa sử dụng hết quỹ thời gian nên hàng năm số người lao động nông thôn để ra thành phố kiếm việc làm ngày càng nhiều gây nên sức ép về dân số cho các đô thị (nạn thất nghiệp gia tăng, ô nhiễm môi trường, tệ nạn xã hội...)."]}],"bullets":[]},{"heading":"III. CHIẾN LƯỢC PHÁT TRIỂN DÂN SỐ","subgroups":[{"title":"1. Mục tiêu của chiến lược","items":["Duy trì vững chắc mức sinh thay thế, giảm chênh lệch mức sinh giữa các vùng, đối tượng.","Bảo vệ và phát triển dân số các dân tộc thiểu số có dưới 10 nghìn người, đặc biệt là những dân tộc thiểu số rất ít người.","Đưa tỉ số giới tính khi sinh về mức cân bằng tự nhiên, phấn đấu duy trì cơ cấu tuổi ở mức hợp lí.","Nâng cao chất lượng dân số: tăng tuổi thọ bình quân, nâng cao thể trạng người dân Việt Nam.","Thúc đẩy phân bố dân số hợp lí và bảo đảm quốc phòng an ninh.","Hoàn thành xây dựng và vận hành cơ sở dữ liệu quốc gia về dân cư, đẩy mạnh lồng ghép các yếu tố dân số vào xây dựng và thực hiện kế hoạch phát triển kinh tế - xã hội.","Phát huy tối đa lợi thế cơ cấu dân số vàng, tạo động lực mạnh mẽ cho sự phát triển đất nước nhanh, bền vững.","Thích ứng với già hoá dân số, đẩy mạnh chăm sóc sức khoẻ người cao tuổi."]},{"title":"2. Giải pháp phát triển dân số","items":["Hoàn thiện chính sách, pháp luật về dân số.","Đẩy mạnh giáo dục, truyền thông về dân số và phát triển.","Phát triển mạng lưới dịch vụ nâng cao chất lượng dân số.","Đẩy mạnh các hoạt động nghiên cứu khoa học về dân số và phát triển; hoàn thiện hệ thống thông tin, số liệu dân số; ứng dụng công nghệ thông tin hiện đại nhằm phục vụ, nâng cao chất lượng dân số, góp phần xây dựng con người Việt Nam phát triển toàn diện, đáp ứng yêu cầu phát triển đất nước bền vững.","Bảo đảm đủ nguồn lực cho công tác dân số từ ngân sách nhà nước và huy động nguồn lực xã hội.","Tăng cường hợp tác khu vực, quốc tế trong lĩnh vực dân số."]}],"bullets":[]}],"keywords":["I. ĐẶC ĐIỂM DÂN SỐ","1. Quy mô và gia tăng dân số","2. Cơ cấu dân số","3. Phân bố dân cư","II. THẾ MẠNH VÀ HẠN CHẾ VỀ DÂN SỐ","1. Thế mạnh","2. Hạn chế","III. CHIẾN LƯỢC PHÁT TRIỂN DÂN SỐ","1. Mục tiêu của chiến lược","2. Giải pháp phát triển dân số"],"memoryTip":"Ôn theo thứ tự: Nhìn Sơ đồ tư duy để nhớ khung ý lớn (Bậc 1) → Ý chính (Bậc 2) → Dùng nút Highlight đánh dấu ý phụ dễ nhầm!","mindmap":{"root":"Bài 7. Dân số","branches":[{"title":"BÀI 7: DÂN SỐ VIỆT NAM","leaves":["Nội dung chi tiết"]},{"title":"I. ĐẶC ĐIỂM DÂN SỐ","leaves":["1. Quy mô và gia tăng dân số","2. Cơ cấu dân số","3. Phân bố dân cư"]},{"title":"II. THẾ MẠNH VÀ HẠN CHẾ VỀ DÂN SỐ","leaves":["1. Thế mạnh","2. Hạn chế"]},{"title":"III. CHIẾN LƯỢC PHÁT TRIỂN DÂN SỐ","leaves":["1. Mục tiêu của chiến lược","2. Giải pháp phát triển dân số"]}]},"videoSteps":[{"time":"Mục 1","title":"BÀI 7: DÂN SỐ VIỆT NAM","script":"BÀI 7: DÂN SỐ VIỆT NAM"},{"time":"Mục 2","title":"I. ĐẶC ĐIỂM DÂN SỐ","script":"Năm 2025, Việt Nam có số dân là 102,3 triệu người, đứng thứ 3 trong khu vực Đông Nam Á và đứng thứ 16 trong số hơn 200 quốc gia và vùng lãnh thổ trên thế giới. Quy mô dân số nước ta lớn, tiếp tục tăng lên nhưng có xu hướng tăng chậm lại."},{"time":"Mục 3","title":"II. THẾ MẠNH VÀ HẠN CHẾ VỀ DÂN SỐ","script":"Dân số đông nên nước ta có"},{"time":"Mục 4","title":"III. CHIẾN LƯỢC PHÁT TRIỂN DÂN SỐ","script":"Duy trì vững chắc mức sinh thay thế, giảm chênh lệch mức sinh giữa các vùng, đối tượng."}]}],"customExams":[{"id":"exam-1796130743072","title":"Đề kiểm tra bài 7. Dân số (Đề số 1)","grade":"12","createdAt":"2026-12-01","part1":[{"id":"up-p1-1","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Phát biểu nào sau đây không đúng về đặc điểm dân số nước ta hiện nay?","options":["Có nhiều dân tộc ít người.","Gia tăng tự nhiên rất cao.","Dân tộc Kinh là đông nhất.","Có quy mô dân số lớn."],"answer":1,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: B."},{"id":"up-p1-2","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Tỉ trọng cơ cấu dân số theo nhóm tuổi của nước ta hiện nay đang chuyển dịch theo hướng","options":["nhóm 0-14 tuổi tăng, nhóm 15-64 tuổi giảm, nhóm 65 tuổi trở lên giảm.","nhóm 0-14 tuổi tăng, nhóm 15-64 tuổi giảm, nhóm 65 tuổi trở lên tăng.","nhóm 0-14 tuổi giảm, nhóm 15-64 tuổi tăng, nhóm 65 tuổi trở lên tăng.","nhóm 0-14 tuổi giảm, nhóm 15-64 tuổi giảm, nhóm 65 tuổi trở lên tăng."],"answer":3,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: D."},{"id":"up-p1-3","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Đặc điểm nào sau đây không đúng với dân số nước ta?","options":["Dân số đông, nhiều thành phần dân tộc.","Gia tăng dân số tự nhiên ngày càng giảm.","Dân cư phân bố hợp lí giữa thành thị và nông thôn.","Đang có biến đổi nhanh về cơ cấu theo nhóm tuổi."],"answer":2,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: C."},{"id":"up-p1-4","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Phát biểu nào sau đây đúng về mật độ dân số nước ta?","options":["Ngày càng giảm.","Ngày càng tăng.","Ít biến động.","Mật độ thấp."],"answer":1,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: B."},{"id":"up-p1-5","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Tỉ trọng nhóm tuổi từ 65 trở lên ở nước ta có xu hướng tăng là do","options":["tuổi thọ trung bình thấp.","hệ quả của tăng dân số.","tỉ lệ gia tăng dân số giảm.","mức sống được nâng cao."],"answer":3,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: D."},{"id":"up-p1-6","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Trung du và miền núi nước ta có mật độ dân số thấp hơn vùng đồng bằng là do","options":["có lịch sử khai thác lãnh thổ sớm hơn đồng bằng.","cơ sở vật chất kĩ thuật của các ngành còn lạc hậu.","quỹ đất chủ yếu dành cho phát triển công nghiệp.","có điều kiện tự nhiên và kinh tế - xã hội khó khăn."],"answer":3,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: D."},{"id":"up-p1-7","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Tốc độ tăng dân số nước ta đã giảm nhưng số người tăng thêm mỗi năm vẫn nhiều chủ yếu do","options":["chính sách chuyển cư.","có quy mô dân số lớn.","tác động của các quá trình công nghiệp hóa, đô thị hóa.","có mức sinh cao và giảm chậm, mức tử thấp và ổn định."],"answer":1,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: B."},{"id":"up-p1-8","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Nguyên nhân chủ yếu làm cho tỷ suất gia tăng dân số tự nhiên nước ta giảm là","options":["quy mô dân số nNDLhỏ, có ít phụ nữ sinh đẻ.","chính sách dân số kế hoạch hóa gia đình.","dân tộc ít người sinh sống khắp cả nước.","tăng cường giáo dục dân số ở nhà trường."],"answer":1,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: B."},{"id":"up-p1-9","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Nhân tố chính tạo nên sự khác biệt về mật độ dân số giữa Đồng bằng sông Hồng và Đồng bằng sông Cửu Long là","options":["Điều kiện tự nhiên.","Trình độ phát triển kinh tế.","Tính chất của nền kinh tế.","Lịch sử khai thác lãnh thổ."],"answer":3,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: D."},{"id":"up-p1-10","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Dân số nước ta đông không tạo thuận lợi nào dưới đây?","options":["Nguồn lao động dồi dào.","Thị trường tiêu thụ rộng lớn.","Thu hút nhiều vốn đầu tư.","Trình độ đào tạo được nâng cao."],"answer":3,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: D."},{"id":"up-p1-11","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Dân số nước ta tăng nhanh gây hệ quả nào sau đây?","options":["Quá trình đô thị hóa diễn ra nhanh.","Nguồn lao động đông, tăng nhanh.","Gây sức ép đến kinh tế, xã hội, môi trường.","Đẩy nhanh quá trình hội nhập với thế giới."],"answer":2,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: C."},{"id":"up-p1-12","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Phân bố dân cư không hợp lí đã ảnh hưởng như thế nào đến phát triển kinh tế của nước ta?","options":["Khó khăn cho việc khai thác tài nguyên thiên nhiên.","Khó khăn để nâng cao mức sống cho người lao động.","Khó khăn cho vấn đề việc làm và nhà ở.","Gây ô nhiễm môi trường ở tất cả các vùng."],"answer":0,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: A."},{"id":"up-p1-13","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Gia tăng dân số nhanh không trực tiếp dẫn đến hậu quả nào sau đây?","options":["Tạo sức ép lớn đến sự phát triển kinh tế - xã hội.","Làm suy giảm tài nguyên thiên nhiên và môi trường.","Thay đổi cơ cấu dân số giữa thành thị và nông thôn.","Ảnh hưởng đến việc nâng cao chất lượng cuộc sống."],"answer":2,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: C."},{"id":"up-p1-14","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Nước ta có thành phần dân tộc đa dạng chủ yếu do","options":["lịch sử định cư và khai thác lãnh thổ từ sớm.","có nền văn hóa đa dạng giàu bản sắc dân tộc.","là nơi gặp gỡ nhiều luồng di cư lớn trong lịch sử.","tiếp thu có chọn lọc tinh hoa văn hóa của thế giới."],"answer":2,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: C."},{"id":"up-p1-15","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Nhiều thành phần dân tộc giúp nước ta có thuận lợi chủ yếu nào sau đây?","options":["Dân số đông, nguồn lao động dồi dào.","Nguồn lao động dồi dào, thị trường lớn.","Có sự đa dạng về văn hóa, phong tục, tập quán.","Lao động trẻ và có nhiều kinh nghiệm sản xuất."],"answer":2,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: C."},{"id":"up-p1-16","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Tây Bắc có mật độ dân số thấp hơn so với Đông Bắc chủ yếu do","options":["địa hình hiểm trở, khí hậu khắc nghiệt, lịch sử khai thác muộn.","nhiều thiên tai, địa hình hiểm trở, có ít tài nguyên khoáng sản.","nền kinh tế còn lạc hậu, địa hình hiểm trở, cơ sở vật chất kĩ thuật còn nghèo.","khí hậu khắc nghiệt, nhiều thiên tai, là địa cư trú của nhiều dân tộc ít người."],"answer":2,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: C."},{"id":"up-p1-17","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Thế mạnh nổi bật trong thời kì cơ cấu dân số vàng của nước ta hiện nay là","options":["lực lượng lao động dồi dào và trẻ.","lao động đông, nguồn dự trữ lớn.","lao động đông, NDLtrình độ ở mức cao.","lao động trẻ, trình độ ở mức cao."],"answer":0,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: A."},{"id":"up-p1-18","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","level":"Thông hiểu","stem":"Nguyên nhân nào sau đây là chủ yếu làm cho vấn đề nâng cao chất lượng cuộc sống ở nước ta còn gặp nhiều khó khăn?","options":["Trình độ lao động thấp, phân bố lao động chưa đồng đều.","Quy mô dân số đông, trình độ phát triển kinh tế chưa cao.","Chuyển dịch cơ cấu kinh tế chậm, năng suất lao động cao.","Dân số tăng nhanh, chất lượng giáo dục còn nhiều hạn chế."],"answer":1,"hasDetectedUnderline":true,"explanation":"Đáp án đúng được nhận diện từ gạch chân trong file Word: B."}],"part2":[{"id":"up-p2-1","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","title":"Cho bảng số liệu:","context":"Quy mô dân số và tỉ lệ gia tăng dân số ở nước ta giai đoạn 1999 - 2021\nNăm\n1999\n2009\n2019\n2021\nQuy mô dân số (triệu người)\n76,5\n86,0\n96,5\n98,5\nTỉ lệ gia tăng dân số (%)\n1,51\n1,06\n1,15\n0,94\n(Nguồn: Kết quả toàn bộ Tổng điều tra dân số và nhà ở năm 1999, 2009, 2019; Niên giám thống kê Việt Nam năm 2011, năm 2022)","statements":[{"key":"a","text":"Quy mô dân số nước ta giảm liên tục qua các năm.","answer":false,"explain":"Sai (không gạch chân trong file đề Word)."},{"key":"b","text":"Tỉ lệ gia tănNDLg dân số thấp nhất năm 2021.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."},{"key":"c","text":"Tỉ lệ gia tăng dân số giảm, quy mô dân số tăng do dân số đông, số người trong độ tuổi sinh đẻ ít.","answer":false,"explain":"Sai (không gạch chân trong file đề Word)."},{"key":"d","text":"Biểu đồ kết hợp là dạng biểu đồ thích hợp nhất thể hiện quy mô dân số và tỉ lệ gia tăng dân số ở nước ta giai đoạn 1999 - 2021.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."}]},{"id":"up-p2-2","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","title":"Cho thông tin sau:","context":"Năm 2021, Việt Nam có 98,5 triệu người, đứng thứ 3 trong khu vực Đông Nam Á, thứ 8 ở châu Á và thứ 15 trên thế giới. Hiện có hàng triệu người Việt Nam định cư ở nước ngoài, luôn hướng về Tổ quốc.","statements":[{"key":"a","text":"Nước ta là một quốc gia có quy mô dân số lớn trên thế giới.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."},{"key":"b","text":"Dân số đông mang lại nguồn lao động dồi dào, có nhiều kinh nghiệm trong sản xuất.","answer":false,"explain":"Sai (không gạch chân trong file đề Word)."},{"key":"c","text":"Khó khăn chủ yếu của vấn đề đông dân với nước ta là việc nâng cao chất lượng lao động.","answer":false,"explain":"Sai (không gạch chân trong file đề Word)."},{"key":"d","text":"Nguyên nhân chủ yếu khiến cho Việt Nam có quy mô dân số đông là do gia tăng nhanh trong quá khứ.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."}]},{"id":"up-p2-3","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","title":"Cho thông tin sau:","context":"Do mức sinh giảm, tuổi thọ tăng nên cơ cấu dân số theo tuổi của nước ta biến đổi nhanh theo hướng giảm tỉ lệ nhóm trẻ em, tăng tỉ lệ nhóm cao tuổi. Việt Nam đang có cơ cấu dân số vàng nhưng cũng bước vào thời kì già hóa dân số.","statements":[{"key":"a","text":"Cơ cấu dân số theo nhóm tuổi của nước ta đang biến đổi nhanh theo hướng già hóa.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."},{"key":"b","text":"Tỉ lệ nhóm tuổi 0 - 14 tuổi giảm xuống chủ yếu do thực hiện tốt chính sách dân số và kế hoạch hóa gia đình.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."},{"key":"c","text":"Tỉ lệ người già trong dân số tăng lên thể hiện chất lượng cuộc sống được nâng cao, tuổi thọ trung bình của dân số tăng lên.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."},{"key":"d","text":"Cơ cấu dân số già trong tương lai sẽ khiến nền kinh tế của nước ta không thể phát triển do thiếu hụt trầm trọng nguồn lao động.","answer":false,"explain":"Sai (không gạch chân trong file đề Word)."}]},{"id":"up-p2-4","grade":"12","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","title":"Cho thông tin sau:","context":"Việt Nam là một trong các quốc gia có tốc độ già hóa dân số nhanh nhất trên thế giới. Đến năm 2036, Việt Nam bước vào thời kì dân số già, chuyển từ xã hội “ già hóa” sang xã hội “già”. Sự thay đổi này không chỉ do giảm tỉ lệ tử vong và tăng tuổi thọ, mà phần lớn là do giảm mạnh tỉ lệ sinh. Tỉ lệ sinh giảm trong những thập kỉ qua đã tác động rất lớn tới cơ cấu dân số của Việt Nam, làm đẩy nhanh tốc độ già hóa dân số.","statements":[{"key":"a","text":"Cơ cấu dân số theo nhóm tuổi của nước ta đang có sự biến đổi nhanh chóng chủ yếu do thực hiện chính sách dân số, tăng tuổi thọ.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."},{"key":"b","text":"Số lượng người già tăng cao mang đến nhiều thuận lợi cho phát triển các dịch vụ y tế, giải trí, ứng dụng công nghệ cao trong sản xuất.","answer":false,"explain":"Sai (không gạch chân trong file đề Word)."},{"key":"c","text":"Tuổi thọ tăng lên là kết quả chủ yếu của việc phát triển khoa học kĩ thuật ứng dụng vào trong chăm sóc sức khỏe cho người già.","answer":false,"explain":"Sai (không gạch chân trong file đề Word)."},{"key":"d","text":"Nguyên nhân chủ yếu dẫn đến già hóa dân số ở nước ta hiện nay là kinh tế phát triển, chất lượng cuộc sống cao, tiến bộ của y học.","answer":true,"explain":"Đúng (được đánh dấu gạch chân trong file đề Word)."}]}],"part3":[{"id":"up-p3-1","grade":"12","category":"Đề giáo viên","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","stem":"Biết diện tích tự nhiên của Việt Nam là 331 212 km2, số dân năm 2022 là 99,47 triệu người (niên giám thống kê năm 2022). Vậy mật độ dân số nước ta năm 2022 là bao nhiêu người/km²? (làm tròn kết quả đến hàng đơn vị của người/km2)","placeholder":"Tối đa 4 kí tự (VD: 1,2)","unit":"","numericAnswer":300,"tolerance":0.05,"acceptedText":["300","300","300"],"displayAnswer":"300","steps":["Đáp án chuẩn trong file Word: 300 (chấp nhận cả dấu phẩy và dấu chấm, tối đa 4 kí tự)."]},{"id":"up-p3-2","grade":"12","category":"Đề giáo viên","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","stem":"Một tỉnh có diện tích 5 200 km² và dân số 1,56 triệu người. Tính mật độ dân số (người/km², làm tròn đến hàng đơn vị).","placeholder":"Tối đa 4 kí tự (VD: 1,2)","unit":"","numericAnswer":300,"tolerance":0.05,"acceptedText":["300","300","300"],"displayAnswer":"300","steps":["Đáp án chuẩn trong file Word: 300 (chấp nhận cả dấu phẩy và dấu chấm, tối đa 4 kí tự)."]},{"id":"up-p3-3","grade":"12","category":"Đề giáo viên","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","stem":"Một vùng có dân số 8,75 triệu người, diện tích 23 600 km². Tính mật độ dân số (người/km², làm tròn đến hàng đơn vị).","placeholder":"Tối đa 4 kí tự (VD: 1,2)","unit":"","numericAnswer":371,"tolerance":0.05,"acceptedText":["371","371","371"],"displayAnswer":"371","steps":["Đáp án chuẩn trong file Word: 371 (chấp nhận cả dấu phẩy và dấu chấm, tối đa 4 kí tự)."]},{"id":"up-p3-4","grade":"12","category":"Đề giáo viên","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","stem":"Cho bảng số liệu: Tỉ lệ sinh và tỉ lệ tử của nước ta, giai đoạn 2010 - 2022 (Đơn vị : ‰) Năm 2010 2015 2019 2020 2021 2022 Tỉ lệ sinh 17,1 16,2 16,3 16,3 15,7 15,2 Tỉ lệ tử 6,8 6,8 6,3 6,06 6,4 6,1 Cho biết tỉ lệ gia tăng dân số tự nhiên của nước ta năm 2022 giảm đi bao nhiêu điểm phần trăm so với năm 2010? (làm tròn kết quả đến 2 chữ số thập phân của điểm phần trăm)","placeholder":"Tối đa 4 kí tự (VD: 1,2)","unit":"","numericAnswer":0.12,"tolerance":0.05,"acceptedText":["0,12","0.12","0,12"],"displayAnswer":"0,12","steps":["Đáp án chuẩn trong file Word: 0,12 (chấp nhận cả dấu phẩy và dấu chấm, tối đa 4 kí tự)."]},{"id":"up-p3-5","grade":"12","category":"Đề giáo viên","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","stem":"Cho bảng số liệu: Tỉ lệ sinh và tỉ lệ tử của nước ta, giai đoạn 2010 - 2022 (Đơn vị : ‰) Năm 2010 2015 2019 2020 2021 2022 Tỉ lệ sinh 17,1 16,2 16,3 16,3 15,7 15,2 Tỉ lệ tử 6,8 6,8 6,3 6,06 6,4 6,1 Cho biết tỉ suất gia tăng dân số tự nhiên của nước ta năm 2022 là bao nhiêu %? (làm tròn kết quả đến 2 chữ số thập phân của %)","placeholder":"Tối đa 4 kí tự (VD: 1,2)","unit":"","numericAnswer":0.91,"tolerance":0.05,"acceptedText":["0,91","0.91","0,91"],"displayAnswer":"0,91","steps":["Đáp án chuẩn trong file Word: 0,91 (chấp nhận cả dấu phẩy và dấu chấm, tối đa 4 kí tự)."]},{"id":"up-p3-6","grade":"12","category":"Đề giáo viên","topic":"Đề kiểm tra bài 7. Dân số (Đề số 1)","stem":"Một địa phương có tỉ suất sinh 16,8‰ và tỉ suất tử 6,5‰. Tính tỉ lệ gia tăng tự nhiên (%; làm tròn đến hai chữ số thập phân).","placeholder":"Tối đa 4 kí tự (VD: 1,2)","unit":"","numericAnswer":1.03,"tolerance":0.05,"acceptedText":["1,03","1.03","1,03"],"displayAnswer":"1,03","steps":["Đáp án chuẩn trong file Word: 1,03 (chấp nhận cả dấu phẩy và dấu chấm, tối đa 4 kí tự)."]}]}],"assignments":[{"id":"as-1796131971530","title":"Kiểm tra bài 7. Dân số (Lần 1)","className":"Tất cả","type":"trac-nghiem","deadline":"2026-12-18","channels":["Web","Zalo OA"],"completedBy":["hs-1796128918553-5388"]}]};

  // Nạp đồng bộ tức thì ngay khi mở web trên mọi điện thoại (không cần thêm file phụ hay đợi mạng!)
  mergePublishedPayload(
    (typeof window !== 'undefined' && window.PUBLISHED_SCHOOL_DATA) || BUILTIN_PUBLISHED_DATA,
    'js/data-school.js (tích hợp sẵn)'
  );

  /**
   * Tự động tải school-data.json từ máy chủ (Vercel / GitHub Pages) về điện thoại học sinh.
   * Tự kiểm tra cả 3 vị trí phổ biến: data/school-data.json, school-data.json (thư mục gốc), js/school-data.json
   */
  async function syncPublishedData() {
    const candidates = ['data/school-data.json', 'school-data.json', 'js/school-data.json'];
    let pub = null;
    let loadedFrom = '';

    for (const path of candidates) {
      try {
        const res = await fetch(`${path}?t=${Date.now()}`, { cache: 'no-store' });
        if (!res.ok) continue;
        const json = await res.json();
        if (!json || typeof json !== 'object') continue;
        const hasAny =
          (Array.isArray(json.students) && json.students.length > 0) ||
          (Array.isArray(json.customLessons) && json.customLessons.length > 0) ||
          (Array.isArray(json.customExams) && json.customExams.length > 0);
        if (hasAny) {
          pub = json;
          loadedFrom = path;
          break;
        }
      } catch (e) {
        // Bỏ qua đường dẫn không tồn tại, thử đường dẫn tiếp theo
      }
    }

    if (!pub) {
      const fallbackPub = (typeof window !== 'undefined' && window.PUBLISHED_SCHOOL_DATA) || BUILTIN_PUBLISHED_DATA;
      if (fallbackPub) {
        return mergePublishedPayload(fallbackPub, 'js/data-school.js (tích hợp sẵn)');
      }
      return { synced: false, count: 0, loadedFrom: '' };
    }

    return mergePublishedPayload(pub, loadedFrom);
  }

  function upsertLiveExamSession(payload) {
    if (!payload || !payload.examKey) return null;
    reloadFromStorage();
    const st = getCurrentStudent();
    if (!st) return null;
    if (!Array.isArray(state.liveSessions)) state.liveSessions = [];
    const now = Date.now();
    const idx = state.liveSessions.findIndex(
      (s) => (s.studentId === st.id || (st.accountId && s.accountId === st.accountId)) && s.examKey === payload.examKey
    );
    const existing = idx >= 0 ? state.liveSessions[idx] : null;
    const rec = {
      id: existing ? existing.id : 'live-' + st.id + '-' + payload.examKey,
      studentId: st.id,
      accountId: st.accountId,
      studentName: st.name,
      className: st.className || '12A15',
      examKey: payload.examKey,
      examTitle: payload.examTitle || (existing ? existing.examTitle : 'Đề thi Địa lí'),
      startedAt: payload.startedAt || (existing ? existing.startedAt : now),
      lastActiveAt: now,
      answeredCount: Math.max(0, Number(payload.answeredCount) || 0),
      totalCount: Math.max(1, Number(payload.totalCount) || 28),
      liveScore: Number(Number(payload.liveScore || 0).toFixed(2)),
      violationCount: Math.max(0, Number(payload.violationCount) || 0),
      leftTabSince: payload.leftTabSince !== undefined ? payload.leftTabSince : (existing ? existing.leftTabSince : null),
      deviceInfo: payload.deviceInfo || (existing ? existing.deviceInfo : ''),
      fullscreenActive: payload.fullscreenActive !== undefined ? Boolean(payload.fullscreenActive) : (existing ? Boolean(existing.fullscreenActive) : false),
      lastViolationReason: payload.lastViolationReason !== undefined ? payload.lastViolationReason : (existing ? existing.lastViolationReason : ''),
      status: payload.status || 'in_progress'
    };
    if (idx >= 0) state.liveSessions[idx] = rec;
    else state.liveSessions.unshift(rec);
    // Giữ các phiên hoạt động trong vòng 4 giờ gần nhất
    const cutoff = now - 4 * 3600 * 1000;
    state.liveSessions = state.liveSessions.filter((s) => (s.lastActiveAt || 0) >= cutoff);
    save();
    try {
      if (window.GeoLiveCloud && window.GeoLiveCloud.pushSession) {
        window.GeoLiveCloud.pushSession(
          Object.assign({}, rec, {
            elapsedSec: Math.max(0, Math.floor((now - (rec.startedAt || now)) / 1000)),
            violationEvents: payload.violationEvents || []
          })
        );
      }
    } catch (_) {}
    try {
      if (typeof BroadcastChannel !== 'undefined') {
        const ch = new BroadcastChannel('diali_live_monitor');
        ch.postMessage({ type: 'live_update', examKey: rec.examKey, ts: now });
        ch.close();
      }
    } catch (e) {}
    return rec;
  }

  function clearLiveExamSession(studentId, examKey) {
    reloadFromStorage();
    if (!Array.isArray(state.liveSessions)) return;
    const st = studentId ? null : getCurrentStudent();
    const sid = studentId || (st ? st.id : '');
    if (!sid) return;
    state.liveSessions = state.liveSessions.filter((s) => !(s.studentId === sid && (!examKey || s.examKey === examKey)));
    save();
    try {
      if (typeof BroadcastChannel !== 'undefined') {
        const ch = new BroadcastChannel('diali_live_monitor');
        ch.postMessage({ type: 'live_update', examKey: examKey || '', ts: Date.now() });
        ch.close();
      }
    } catch (e) {}
  }

  function clearAllLiveSessions() {
    state.liveSessions = [];
    save();
    try {
      if (typeof BroadcastChannel !== 'undefined') {
        const ch = new BroadcastChannel('diali_live_monitor');
        ch.postMessage({ type: 'live_update', examKey: '', ts: Date.now() });
        ch.close();
      }
    } catch (e) {}
  }

  let cloudPublishTimer = null;
  let autoPublishWatchTimer = null;
  let autoPublishRetryTimer = null;
  let autoPublishRunning = false;
  let autoPublishDirtyWhileRunning = false;
  let pushInFlightPromise = null;
  let pushQueuedAgain = false;
  let lastPublishedHash = '';
  let autoPublishFailCount = 0;
  const cloudPublishStatus = {
    state: 'idle',
    at: 0,
    error: '',
    mode: '',
    persistent: false,
    fallbackReason: '',
    apiOrigin: '',
    sizeKb: 0,
    students: 0,
    classes: 0,
    listeners: []
  };

  function setCloudPublishStatus(patch) {
    Object.assign(cloudPublishStatus, patch || {});
    cloudPublishStatus.listeners.forEach((fn) => {
      try {
        fn(getCloudPublishStatus());
      } catch (_) {}
    });
  }

  function getCloudPublishStatus() {
    return {
      state: cloudPublishStatus.state,
      at: cloudPublishStatus.at,
      error: cloudPublishStatus.error,
      mode: cloudPublishStatus.mode,
      persistent: cloudPublishStatus.persistent,
      fallbackReason: cloudPublishStatus.fallbackReason,
      apiOrigin: cloudPublishStatus.apiOrigin,
      sizeKb: cloudPublishStatus.sizeKb,
      students: cloudPublishStatus.students,
      classes: cloudPublishStatus.classes
    };
  }

  function onCloudPublishStatus(fn) {
    if (typeof fn === 'function') cloudPublishStatus.listeners.push(fn);
  }

  function hashText(s) {
    let h = 5381;
    for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
    return h + ':' + s.length;
  }

  // Danh sách học sinh gọn nhẹ gửi lên Cloud để điện thoại HS luôn có tài khoản mới (ID + mật khẩu + lớp), không cần xuất file school-data.json
  function buildCompactStudentsForCloud() {
    return (state.students || []).map((s) => ({
      id: s.id,
      stt: s.stt,
      accountId: s.accountId,
      password: s.password,
      name: s.name,
      className: s.className,
      grade: s.grade || extractGradeFromClass(s.className)
    }));
  }

  function buildLightCloudSchoolPayload() {
    return {
      version: 1,
      publishedAt: new Date().toISOString(),
      replaceDemo: false,
      classes: getUniqueClasses(),
      students: buildCompactStudentsForCloud(),
      customLessons: state.customLessons || [],
      customExams: state.customExams || [],
      customMcqBank: state.customMcqBank || [],
      customTfBank: state.customTfBank || [],
      customSaBank: state.customSaBank || [],
      customMatrices: state.customMatrices || [],
      deletedExamIds: state.deletedExamIds || [],
      deletedExamIdsUpdatedAt: Number(state.deletedExamIdsUpdatedAt) || Date.now(),
      deletedLessonIds: state.deletedLessonIds || [],
      deletedAssignmentIds: state.deletedAssignmentIds || [],
      assignments: state.assignments || [],
      customNotifications: (state.customNotifications || []).slice(0, 20),
      cloudSyncConfig: state.cloudSyncConfig || null
    };
  }

  function stablePayloadHash(payload) {
    const copy = Object.assign({}, payload);
    delete copy.publishedAt;
    // Bỏ trường thời điểm tự sinh để mã băm chỉ đổi khi dữ liệu thật sự thay đổi
    delete copy.deletedExamIdsUpdatedAt;
    return hashText(JSON.stringify(copy));
  }

  async function pushCloudSchoolData() {
    if (pushInFlightPromise) {
      pushQueuedAgain = true;
      return pushInFlightPromise;
    }
    pushInFlightPromise = (async () => {
      let lastOk = false;
      do {
        pushQueuedAgain = false;
        try {
          if (state.role !== 'teacher') return false;
          if (!window.GeoLiveCloud || !window.GeoLiveCloud.pushSchoolData) return false;
          if ((!window.GeoLiveCloud.isActive || !window.GeoLiveCloud.isActive()) && window.GeoLiveCloud.probeVercelApi) {
            await window.GeoLiveCloud.probeVercelApi(true);
          }
          if (!window.GeoLiveCloud.isActive || !window.GeoLiveCloud.isActive()) {
            setCloudPublishStatus({ state: 'offline', error: 'Chưa kết nối được Cloud (/api/school-sync) — kiểm tra mạng hoặc cấu hình Supabase.' });
            return false;
          }
          setCloudPublishStatus({ state: 'sending', error: '' });
          const payload = buildLightCloudSchoolPayload();
          const bodyLen = JSON.stringify(payload).length;
          const ok = await window.GeoLiveCloud.pushSchoolData(payload);
          lastOk = Boolean(ok);
          if (ok) {
            lastPublishedHash = stablePayloadHash(payload);
            autoPublishFailCount = 0;
            const meta = window.GeoLiveCloud.getModeMeta ? window.GeoLiveCloud.getModeMeta() : {};
            setCloudPublishStatus({
              state: 'ok',
              at: Date.now(),
              error: '',
              mode: meta.mode || '',
              persistent: Boolean(meta.persistent),
              fallbackReason: meta.fallbackReason || '',
              apiOrigin: meta.apiOrigin || '',
              sizeKb: Math.round(bodyLen / 1024),
              students: (payload.students || []).length,
              classes: (payload.classes || []).length
            });
          } else {
            const tooBig = bodyLen > 4200000;
            const lastErr = window.GeoLiveCloud.getLastError ? window.GeoLiveCloud.getLastError() : '';
            setCloudPublishStatus({
              state: 'error',
              error: tooBig
                ? `Gói dữ liệu quá lớn (${(bodyLen / 1048576).toFixed(1)} MB > 4,2 MB) — hãy xóa bớt đề/bài cũ có nhiều ảnh lớn.`
                : `Gửi lên Cloud thất bại (${lastErr || 'mạng yếu hoặc máy chủ bận'}) — hệ thống sẽ tự thử lại.`,
              sizeKb: Math.round(bodyLen / 1024)
            });
          }
        } catch (err) {
          setCloudPublishStatus({ state: 'error', error: String((err && err.message) || err || 'Lỗi không xác định') });
          lastOk = false;
        }
      } while (pushQueuedAgain);
      return lastOk;
    })().finally(() => {
      pushInFlightPromise = null;
    });
    return pushInFlightPromise;
  }

  function scheduleCloudSchoolPublish() {
    if (state.role !== 'teacher') return;
    if (cloudPublishTimer) clearTimeout(cloudPublishTimer);
    cloudPublishTimer = setTimeout(() => {
      cloudPublishTimer = null;
      pushCloudSchoolData();
    }, 350);
  }

  // Tự động công bố mọi thay đổi của GV (tạo lớp, tạo tài khoản, giao bài, sửa đề, xóa...) lên Cloud để điện thoại HS nhận ngay, có tự thử lại khi lỗi
  async function runAutoPublishCheck() {
    if (state.role !== 'teacher') return;
    if (autoPublishRunning) {
      autoPublishDirtyWhileRunning = true;
      return;
    }
    autoPublishRunning = true;
    try {
      const payload = buildLightCloudSchoolPayload();
      const h = stablePayloadHash(payload);
      if (h === lastPublishedHash) return;
      const ok = await pushCloudSchoolData();
      if (!ok) {
        autoPublishFailCount += 1;
        if (autoPublishFailCount <= 8) {
          if (autoPublishRetryTimer) clearTimeout(autoPublishRetryTimer);
          const wait = Math.min(60000, 4000 * Math.pow(2, autoPublishFailCount - 1));
          autoPublishRetryTimer = setTimeout(() => {
            autoPublishRetryTimer = null;
            runAutoPublishCheck();
          }, wait);
        }
      }
    } catch (_) {
    } finally {
      autoPublishRunning = false;
      if (autoPublishDirtyWhileRunning) {
        autoPublishDirtyWhileRunning = false;
        scheduleAutoPublishWatch();
      }
    }
  }

  function scheduleAutoPublishWatch() {
    if (state.role !== 'teacher') return;
    if (autoPublishWatchTimer) clearTimeout(autoPublishWatchTimer);
    autoPublishWatchTimer = setTimeout(() => {
      autoPublishWatchTimer = null;
      runAutoPublishCheck();
    }, 1800);
  }

  async function forcePublishNow() {
    lastPublishedHash = '';
    autoPublishFailCount = 0;
    return await pushCloudSchoolData();
  }

  async function pullCloudSchoolData(force = false) {
    try {
      if (!window.GeoLiveCloud || !window.GeoLiveCloud.pullSchoolData) return { synced: false };
      if ((!window.GeoLiveCloud.isActive || !window.GeoLiveCloud.isActive()) && window.GeoLiveCloud.probeVercelApi) {
        await window.GeoLiveCloud.probeVercelApi();
      }
      if (!window.GeoLiveCloud.isActive || !window.GeoLiveCloud.isActive()) return { synced: false };
      const res = await window.GeoLiveCloud.pullSchoolData(force);
      if (res && res.ok && res.payload && !res.unchanged) {
        const merged = mergePublishedPayload(res.payload, res.source || 'Cloud Live API');
        return merged;
      }
      return { synced: false };
    } catch (_) {
      return { synced: false };
    }
  }

  function reloadFromStorage() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return false;
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') {
        if (Array.isArray(parsed.liveSessions)) state.liveSessions = parsed.liveSessions;
        if (Array.isArray(parsed.examLogs)) state.examLogs = parsed.examLogs;
        if (Array.isArray(parsed.examResultFiles)) state.examResultFiles = parsed.examResultFiles;
        if (Array.isArray(parsed.examViolations)) state.examViolations = parsed.examViolations;
        if (Array.isArray(parsed.assignments)) state.assignments = parsed.assignments;
        if (Array.isArray(parsed.deletedAssignmentIds)) state.deletedAssignmentIds = parsed.deletedAssignmentIds;
        if (Array.isArray(parsed.customExams)) state.customExams = parsed.customExams;
        if (Array.isArray(parsed.deletedExamIds)) state.deletedExamIds = parsed.deletedExamIds;
        if (parsed.deletedExamIdsUpdatedAt) state.deletedExamIdsUpdatedAt = Number(parsed.deletedExamIdsUpdatedAt) || 0;
        if (Array.isArray(parsed.customLessons)) state.customLessons = parsed.customLessons;
        if (Array.isArray(parsed.deletedLessonIds)) state.deletedLessonIds = parsed.deletedLessonIds;
        if (Array.isArray(parsed.customMcqBank)) state.customMcqBank = parsed.customMcqBank;
        if (Array.isArray(parsed.customTfBank)) state.customTfBank = parsed.customTfBank;
        if (Array.isArray(parsed.customSaBank)) state.customSaBank = parsed.customSaBank;
        if (Array.isArray(parsed.customMatrices)) state.customMatrices = parsed.customMatrices;
        if (Array.isArray(parsed.classes) && parsed.classes.length) state.classes = parsed.classes;
        if (Array.isArray(parsed.students) && parsed.students.length) state.students = parsed.students;
        if (Array.isArray(parsed.customNotifications)) state.customNotifications = parsed.customNotifications;
        if (parsed.lastLocalEditAt) state.lastLocalEditAt = Number(parsed.lastLocalEditAt) || 0;
        if (parsed.lastSyncedAt) state.lastSyncedAt = parsed.lastSyncedAt;
        if (parsed.cloudSyncConfig && typeof parsed.cloudSyncConfig === 'object') {
          state.cloudSyncConfig = parsed.cloudSyncConfig;
        }
        if (parsed.v2Settings && typeof parsed.v2Settings === 'object') {
          state.v2Settings = Object.assign({}, state.v2Settings || {}, parsed.v2Settings);
        }
        return true;
      }
    } catch (e) {}
    return false;
  }

  // ==================== SỔ ĐIỂM & FILE KẾT QUẢ ĐỀ KIỂM TRA ====================
  const GRADEBOOK_COLS = [
    { key: 'tx1', label: 'TX 1', weight: 1 },
    { key: 'tx2', label: 'TX 2', weight: 1 },
    { key: 'tx3', label: 'TX 3', weight: 1 },
    { key: 'tx4', label: 'TX 4', weight: 1 },
    { key: 'tx5', label: 'TX 5', weight: 1 },
    { key: 'gk', label: 'GIỮA KÌ', weight: 2 },
    { key: 'ck', label: 'CUỐI KÌ', weight: 3 }
  ];

  function getGradebookRow(student) {
    if (!state.gradebook || typeof state.gradebook !== 'object') state.gradebook = {};
    const key = String((student && (student.accountId || student.id)) || '');
    const row = state.gradebook[key] || {};
    return {
      tx1: row.tx1 ?? '',
      tx2: row.tx2 ?? '',
      tx3: row.tx3 ?? '',
      tx4: row.tx4 ?? '',
      tx5: row.tx5 ?? '',
      gk: row.gk ?? '',
      ck: row.ck ?? ''
    };
  }

  function setGradebookCell(studentKey, colKey, rawValue) {
    if (!studentKey || !GRADEBOOK_COLS.some((c) => c.key === colKey)) return false;
    if (!state.gradebook || typeof state.gradebook !== 'object') state.gradebook = {};
    const k = String(studentKey);
    if (!state.gradebook[k]) state.gradebook[k] = {};
    const cleaned = String(rawValue ?? '').trim().replace(',', '.');
    if (cleaned === '') {
      state.gradebook[k][colKey] = '';
    } else {
      const num = Number(cleaned);
      if (Number.isNaN(num)) return false;
      const clamped = Math.max(0, Math.min(10, Number(num.toFixed(2))));
      state.gradebook[k][colKey] = clamped;
    }
    save();
    return true;
  }

  function getExamResultFiles() {
    const byKey = new Map();
    const stuById = new Map((state.students || []).map((s) => [s.id, s]));
    const stuByAcc = new Map((state.students || []).map((s) => [String(s.accountId), s]));
    const deletedSet = new Set(Array.isArray(state.deletedExamResultKeys) ? state.deletedExamResultKeys : []);
    const metaMap = state.examFileMeta && typeof state.examFileMeta === 'object' ? state.examFileMeta : {};

    const makeFileName = (title) => {
      const slug = String(title || 'De_kiem_tra')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[đĐ]/g, 'd')
        .replace(/[^a-zA-Z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '')
        .slice(0, 48);
      return `KQ_${slug || 'De_kiem_tra'}.xls`;
    };

    const normT = (t) =>
      String(t || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[đĐ]/g, 'd')
        .replace(/[^a-zA-Z0-9]+/g, ' ')
        .trim()
        .toLowerCase();

    // 1. Nạp từ state.examResultFiles đã tự lưu khi học sinh nộp bài
    (state.examResultFiles || []).forEach((f) => {
      if (!f || !f.examKey || deletedSet.has(f.examKey)) return;
      byKey.set(f.examKey, {
        id: f.id || 'exfile-' + f.examKey,
        examKey: f.examKey,
        examTitle: f.examTitle || f.examKey,
        fileName: f.fileName || makeFileName(f.examTitle || f.examKey),
        updatedAt: f.updatedAt || '',
        sourceType: f.examKey.startsWith('assign-') ? 'assign' : 'exam',
        records: Object.assign({}, f.records || {})
      });
    });

    // 2. Bổ sung các lượt nộp có sẵn từ state.examLogs
    (state.examLogs || []).forEach((lg) => {
      const key = lg.examKey || lg.type || 'trac-nghiem';
      if (deletedSet.has(key)) return;
      const title = lg.examTitle || 'Bài kiểm tra Địa lí';
      if (!byKey.has(key)) {
        byKey.set(key, {
          id: 'exfile-' + key,
          examKey: key,
          examTitle: title,
          fileName: makeFileName(title),
          updatedAt: [lg.date || '', lg.time || ''].filter(Boolean).join(' '),
          sourceType: key.startsWith('assign-') ? 'assign' : 'exam',
          records: {}
        });
      }
      const file = byKey.get(key);
      const stu = stuById.get(lg.studentId) || stuByAcc.get(String(lg.accountId));
      const stuKey = String((stu && stu.accountId) || lg.accountId || lg.studentId || '');
      if (!stuKey) return;
      if (!file.records[stuKey]) {
        file.records[stuKey] = {
          studentId: (stu && stu.id) || lg.studentId,
          accountId: (stu && stu.accountId) || lg.accountId || stuKey,
          name: (stu && stu.name) || 'Học sinh',
          className: (stu && stu.className) || '',
          score: Number(lg.score) || 0,
          date: lg.date || '',
          time: lg.time || '',
          elapsedSec: Number(lg.elapsedSec || 0)
        };
      }
    });

    // 3. Đảm bảo các đề customExams của cô luôn hiện sẵn trong danh sách chọn file (trừ file đã xóa)
    (state.customExams || []).forEach((ex) => {
      const key = 'custom-exam-' + ex.id;
      if (deletedSet.has(key)) return;
      if (!byKey.has(key)) {
        byKey.set(key, {
          id: 'exfile-' + key,
          examKey: key,
          examTitle: ex.title,
          fileName: makeFileName(ex.title),
          updatedAt: ex.createdAt || '',
          sourceType: 'custom',
          records: {}
        });
      }
    });

    // 4. Đảm bảo toàn bộ Nhiệm vụ / Bài kiểm tra đã giao (state.assignments) luôn có sẵn File báo cáo điểm (trừ file đã xóa)
    (state.assignments || []).forEach((as) => {
      if (!as || !as.id) return;
      const key = 'assign-' + as.id;
      if (deletedSet.has(key)) return;
      const asNorm = normT(as.title);
      if (!byKey.has(key)) {
        byKey.set(key, {
          id: 'exfile-' + key,
          examKey: key,
          examTitle: as.title,
          fileName: makeFileName(as.title),
          updatedAt: as.createdAt || '',
          sourceType: 'assign',
          gradebookCol: as.gradebookCol || '',
          records: {}
        });
      }
      const file = byKey.get(key);
      if (as.gradebookCol) file.gradebookCol = as.gradebookCol;
      const subMap = as.submissionsByStudent || {};
      const scMap = as.scoresByStudent || {};
      Object.keys(Object.assign({}, scMap, subMap)).forEach((stuId) => {
        const stu = stuById.get(stuId);
        const stuKey = String((stu && stu.accountId) || stuId);
        const sub = subMap[stuId];
        const sc = sub ? Number(sub.score || 0) : Number(scMap[stuId] || 0);
        const dtIso = sub && sub.submittedAt ? String(sub.submittedAt) : '';
        if (!file.records[stuKey] || sc > Number(file.records[stuKey].score || 0)) {
          file.records[stuKey] = {
            studentId: (stu && stu.id) || stuId,
            accountId: (stu && stu.accountId) || stuKey,
            name: (stu && stu.name) || 'Học sinh',
            className: (stu && stu.className) || '',
            score: sc,
            date: dtIso ? dtIso.slice(0, 10) : as.createdAt || '',
            time: dtIso ? new Date(dtIso).toTimeString().slice(0, 5) : '',
            elapsedSec: sub ? Number(sub.elapsedSec || 0) : 0,
            violationCount: sub ? Number(sub.violationCount || 0) : 0
          };
        }
      });
      // Gộp các bản trùng tên đề vào đúng bài giao chính để không bị lặp 2 file giống nhau
      byKey.forEach((other, otherKey) => {
        if (otherKey !== key && normT(other.examTitle) === asNorm) {
          Object.entries(other.records || {}).forEach(([sk, rec]) => {
            if (!file.records[sk] || Number(rec.score || 0) > Number(file.records[sk].score || 0)) {
              file.records[sk] = Object.assign({}, rec);
            }
          });
          byKey.delete(otherKey);
        }
      });
    });

    // 5. Khử trùng lặp tên đề còn lại (VD: 2 file cùng tên từ customExams + examResultFiles)
    const dedupByNorm = new Map();
    Array.from(byKey.values()).forEach((f) => {
      const nt = normT(f.examTitle || f.fileName);
      if (!nt) return;
      if (!dedupByNorm.has(nt)) {
        dedupByNorm.set(nt, f);
      } else {
        const keep = dedupByNorm.get(nt);
        const keepCnt = Object.keys(keep.records || {}).length;
        const curCnt = Object.keys(f.records || {}).length;
        const primary = curCnt > keepCnt || (f.sourceType === 'assign' && keep.sourceType !== 'assign') ? f : keep;
        const secondary = primary === f ? keep : f;
        Object.entries(secondary.records || {}).forEach(([sk, rec]) => {
          if (!primary.records[sk] || Number(rec.score || 0) > Number(primary.records[sk].score || 0)) {
            primary.records[sk] = Object.assign({}, rec);
          }
        });
        dedupByNorm.set(nt, primary);
      }
    });

    // 6. Gắn trạng thái khoa học (Chưa xem / Đã xem / Đã đồng bộ Sổ điểm / 0 HS) + thống kê theo lớp + sắp xếp chuẩn
    const statusOrder = { new: 0, viewed: 1, synced: 2, empty: 3 };
    return Array.from(dedupByNorm.values())
      .map((f) => {
        const recs = Object.values(f.records || {});
        const count = recs.length;
        const classCounts = {};
        recs.forEach((r) => {
          const c = r && r.className ? String(r.className) : 'Khác';
          classCounts[c] = (classCounts[c] || 0) + 1;
        });
        const meta = metaMap[f.examKey] || {};
        const syncedCols = Array.isArray(meta.syncedCols) ? meta.syncedCols : [];
        const viewedAt = meta.viewedAt || '';
        const syncedAt = meta.syncedAt || '';
        let status = 'empty';
        if (count > 0) {
          if (syncedCols.length > 0 && viewedAt) status = 'synced';
          else if (syncedCols.length > 0) status = 'synced';
          else if (viewedAt) status = 'viewed';
          else status = 'new';
        }
        return {
          ...f,
          count,
          classCounts,
          viewedAt,
          syncedCols,
          syncedAt,
          status
        };
      })
      .sort((a, b) => {
        const oa = statusOrder[a.status] ?? 9;
        const ob = statusOrder[b.status] ?? 9;
        if (oa !== ob) return oa - ob;
        if (b.count !== a.count) return b.count - a.count;
        return String(b.updatedAt || '').localeCompare(String(a.updatedAt || ''));
      });
  }

  function markExamFileViewed(examKey) {
    if (!examKey) return;
    if (!state.examFileMeta || typeof state.examFileMeta !== 'object') state.examFileMeta = {};
    const cur = state.examFileMeta[examKey] || {};
    if (cur.viewedAt) return;
    const now = new Date();
    cur.viewedAt = `${getToday()} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
    state.examFileMeta[examKey] = cur;
    save();
  }

  function toggleExamFileViewed(examKey) {
    if (!examKey) return false;
    if (!state.examFileMeta || typeof state.examFileMeta !== 'object') state.examFileMeta = {};
    const cur = state.examFileMeta[examKey] || {};
    if (cur.viewedAt) {
      cur.viewedAt = '';
      if (Array.isArray(cur.syncedCols)) cur.syncedCols = [];
    } else {
      const now = new Date();
      cur.viewedAt = `${getToday()} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
    }
    state.examFileMeta[examKey] = cur;
    save();
    return Boolean(cur.viewedAt);
  }

  function deleteExamResultFile(examKey) {
    if (!examKey) return false;
    if (!Array.isArray(state.deletedExamResultKeys)) state.deletedExamResultKeys = [];
    if (!state.deletedExamResultKeys.includes(examKey)) {
      state.deletedExamResultKeys.push(examKey);
    }
    // Xóa thêm các bản trùng tên đề trong state.examResultFiles để tránh hiện lại bản sao
    const normT = (t) =>
      String(t || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[đĐ]/g, 'd')
        .replace(/[^a-zA-Z0-9]+/g, ' ')
        .trim()
        .toLowerCase();
    const targetFile = getExamResultFiles().find((f) => f.examKey === examKey) || (state.examResultFiles || []).find((f) => f.examKey === examKey);
    const targetNorm = targetFile ? normT(targetFile.examTitle) : '';
    if (targetNorm) {
      (state.examResultFiles || []).forEach((f) => {
        if (f && f.examKey && normT(f.examTitle) === targetNorm && !state.deletedExamResultKeys.includes(f.examKey)) {
          state.deletedExamResultKeys.push(f.examKey);
        }
      });
      (state.examLogs || []).forEach((lg) => {
        const k = lg.examKey || lg.type || 'trac-nghiem';
        if (normT(lg.examTitle) === targetNorm && !state.deletedExamResultKeys.includes(k)) {
          state.deletedExamResultKeys.push(k);
        }
      });
      (state.customExams || []).forEach((ex) => {
        const k = 'custom-exam-' + ex.id;
        if (normT(ex.title) === targetNorm && !state.deletedExamResultKeys.includes(k)) {
          state.deletedExamResultKeys.push(k);
        }
      });
      (state.assignments || []).forEach((as) => {
        const k = 'assign-' + as.id;
        if (normT(as.title) === targetNorm && !state.deletedExamResultKeys.includes(k)) {
          state.deletedExamResultKeys.push(k);
        }
      });
    }
    state.examResultFiles = (state.examResultFiles || []).filter(
      (f) => f && f.examKey !== examKey && (!targetNorm || normT(f.examTitle) !== targetNorm)
    );
    if (state.examFileMeta && state.examFileMeta[examKey]) {
      delete state.examFileMeta[examKey];
    }
    save();
    return true;
  }

  function deleteExamResultFilesBulk(mode = 'synced') {
    const files = getExamResultFiles();
    const targets = files.filter((f) => {
      if (mode === 'synced') return f.status === 'synced';
      if (mode === 'empty') return f.count === 0;
      return false;
    });
    targets.forEach((f) => deleteExamResultFile(f.examKey));
    return targets.length;
  }

  /**
   * Tự động tiếp nhận các bài HS đã nộp VÀ biên bản vi phạm từ Cloud / Vercel Live API (điện thoại học sinh)
   * vào state.examViolations, state.examLogs, state.examResultFiles và state.assignments trên máy tính Giáo viên!
   */
  function ingestCloudSubmissions(cloudRows) {
    if (!Array.isArray(cloudRows) || !cloudRows.length) return { importedCount: 0, importedViolations: 0, changed: false };

    if (!Array.isArray(state.examLogs)) state.examLogs = [];
    if (!Array.isArray(state.examResultFiles)) state.examResultFiles = [];
    if (!Array.isArray(state.examViolations)) state.examViolations = [];
    const stuById = new Map((state.students || []).map((s) => [s.id, s]));
    const stuByAcc = new Map((state.students || []).map((s) => [String(s.accountId), s]));
    const normT = (t) =>
      String(t || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[đĐ]/g, 'd')
        .trim()
        .toLowerCase();

    let importedCount = 0;
    let importedViolations = 0;
    let changed = false;

    // A. Tiếp nhận VI PHẠM trực tiếp từ điện thoại HS (kể cả khi HS đang làm bài in_progress!)
    cloudRows.forEach((cr) => {
      if (!cr || cr.session_key === '__GEO_SCHOOL_SYNC__' || cr.status === '__system_sync__') return;
      const vioCount = Math.max(0, Number(cr.violation_count || 0));
      const rawEvents = Array.isArray(cr.violation_events) ? cr.violation_events : [];
      if (vioCount <= 0 && !rawEvents.length) return;

      const stu = stuById.get(cr.student_id) || stuByAcc.get(String(cr.account_id || ''));
      const stuId = (stu && stu.id) || cr.student_id;
      const accId = (stu && stu.accountId) || cr.account_id || stuId;
      const stuName = (stu && stu.name) || cr.student_name || '';
      const clsName = (stu && stu.className) || cr.class_name || '';
      if (!stuId || !stuName || stuName === 'Học sinh') return;

      const exTitle = String(cr.exam_title || 'Bài kiểm tra Địa lí');
      const dtIso = cr.updated_at || new Date().toISOString();
      const dateStr = dtIso.slice(0, 10);
      const timeStr = new Date(dtIso).toTimeString().slice(0, 5);
      const cloudVioId = 'cvio-' + String(cr.session_key || `${stuId}-${normT(exTitle).slice(0, 20)}`);
      const eventsNorm = rawEvents.length
        ? rawEvents.map((ev) => ({
            time: String((ev && ev.time) || timeStr),
            reason: String((ev && ev.reason) || cr.last_violation_reason || 'Rời màn hình phòng thi'),
            category: String((ev && ev.category) || 'tab_switch')
          }))
        : [{ time: timeStr, reason: String(cr.last_violation_reason || 'Rời màn hình phòng thi'), category: 'tab_switch' }];
      const finalCount = Math.max(vioCount, eventsNorm.length);

      const existingVio = state.examViolations.find(
        (v) => v && (v.id === cloudVioId || (v.studentId === stuId && normT(v.examTitle) === normT(exTitle) && v.date === dateStr))
      );
      if (!existingVio) {
        state.examViolations.unshift({
          id: cloudVioId,
          sessionId: String(cr.session_key || cloudVioId),
          studentId: stuId,
          accountId: accId,
          studentName: stuName,
          className: clsName,
          examTitle: exTitle,
          date: dateStr,
          lastTime: eventsNorm[eventsNorm.length - 1]?.time || timeStr,
          count: finalCount,
          events: eventsNorm,
          deviceInfo: String(cr.device_info || 'Điện thoại HS'),
          autoLocked: Boolean(cr.auto_locked),
          examScore: cr.status === 'submitted' ? Number(Number(cr.live_score || 0).toFixed(2)) : null,
          deductedPoints: 0,
          finalScore: cr.status === 'submitted' ? Number(Number(cr.live_score || 0).toFixed(2)) : null,
          status: 'pending'
        });
        importedViolations++;
        changed = true;
      } else {
        if (finalCount > Number(existingVio.count || 0) || eventsNorm.length > (existingVio.events || []).length) {
          existingVio.count = Math.max(Number(existingVio.count || 0), finalCount);
          existingVio.events = eventsNorm.length >= (existingVio.events || []).length ? eventsNorm : existingVio.events;
          existingVio.lastTime = eventsNorm[eventsNorm.length - 1]?.time || timeStr;
          changed = true;
        }
        if (cr.auto_locked && !existingVio.autoLocked) {
          existingVio.autoLocked = true;
          changed = true;
        }
        if (cr.status === 'submitted' && (existingVio.examScore === null || existingVio.examScore === undefined)) {
          const sc = Number(Number(cr.live_score || 0).toFixed(2));
          existingVio.examScore = sc;
          existingVio.finalScore = Math.max(0, Number((sc - Number(existingVio.deductedPoints || 0)).toFixed(2)));
          changed = true;
        }
      }
    });

    // B. Tiếp nhận BÀI ĐÃ NỘP từ điện thoại HS vào examLogs, examResultFiles và assignments
    // Chống sót học sinh bị tự động khóa ở lỗi cuối nhưng gói 'submitted' bị rớt mạng 4G:
    // chấp nhận cả status === 'submitted', auto_locked === true, has_submitted === true, hoặc violation_count >= ngưỡng khóa của bài giao!
    const submitted = cloudRows.filter((r) => {
      if (!r) return false;
      if (r.status === 'submitted' || r.auto_locked || r.has_submitted) return true;
      const exKeyTmp = String(r.exam_key || '');
      const exTitleTmp = String(r.exam_title || '');
      const asMatch = (state.assignments || []).find(
        (as) => exKeyTmp === 'assign-' + as.id || normT(as.title) === normT(exTitleTmp)
      );
      const lockLim = asMatch && asMatch.enableAntiCheat !== false ? Number(asMatch.antiCheatMaxLock || 0) : 0;
      if (lockLim > 0 && Number(r.violation_count || 0) >= lockLim) return true;
      return false;
    });
    submitted.forEach((cr) => {
      const stu = stuById.get(cr.student_id) || stuByAcc.get(String(cr.account_id || ''));
      const stuId = (stu && stu.id) || cr.student_id;
      const accId = (stu && stu.accountId) || cr.account_id || stuId;
      const stuName = (stu && stu.name) || cr.student_name || '';
      const clsName = (stu && stu.className) || cr.class_name || '';
      if (!stuId || !stuName || stuName === 'Học sinh') return;

      const exKey = String(cr.exam_key || 'cloud-exam');
      const exTitle = String(cr.exam_title || 'Bài kiểm tra Địa lí');
      const score = Number(Math.max(Number(cr.live_score || 0), Number(cr.best_submitted_score || 0)).toFixed(2));
      const elapsedSec = Math.max(5, Math.round(Number(cr.elapsed_sec || 60)));
      const vioCount = Math.max(0, Number(cr.violation_count || 0));
      const dtIso = cr.updated_at || new Date().toISOString();
      const dateStr = dtIso.slice(0, 10);
      const timeStr = new Date(dtIso).toTimeString().slice(0, 5);

      // 1. Ghi vào examLogs (chống trùng theo studentId + examKey + score/date)
      const cloudLogId = 'clog-' + String(cr.session_key || `${stuId}-${exKey}`);
      const existingLog = state.examLogs.find(
        (lg) => lg.id === cloudLogId || (lg.studentId === stuId && lg.examKey === exKey && lg.date === dateStr)
      );
      if (!existingLog) {
        state.examLogs.unshift({
          id: cloudLogId,
          studentId: stuId,
          accountId: accId,
          studentName: stuName,
          className: clsName,
          examKey: exKey,
          examTitle: exTitle,
          type: 'trac-nghiem',
          score,
          elapsedSec,
          date: dateStr,
          time: timeStr,
          violationCount: vioCount
        });
        importedCount++;
        changed = true;
      } else if (score > Number(existingLog.score || 0) || vioCount > Number(existingLog.violationCount || 0)) {
        existingLog.score = Math.max(Number(existingLog.score || 0), score);
        existingLog.violationCount = Math.max(Number(existingLog.violationCount || 0), vioCount);
        changed = true;
      }

      // 2. Ghi vào examResultFiles
      const safeSlug = exTitle
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[đĐ]/g, 'd')
        .replace(/[^a-zA-Z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '')
        .slice(0, 48);
      let rf = state.examResultFiles.find((f) => f.examKey === exKey || normT(f.examTitle) === normT(exTitle));
      if (!rf) {
        rf = {
          id: 'exfile-' + exKey,
          examKey: exKey,
          examTitle: exTitle,
          fileName: `KQ_${safeSlug || 'De_kiem_tra'}.xls`,
          updatedAt: `${dateStr} ${timeStr}`,
          records: {}
        };
        state.examResultFiles.unshift(rf);
        changed = true;
      }
      const stuKey = String(accId || stuId);
      const prevRec = rf.records[stuKey];
      if (!prevRec || score > Number(prevRec.score || 0)) {
        rf.records[stuKey] = {
          studentId: stuId,
          accountId: accId,
          name: stuName,
          className: clsName,
          score,
          date: dateStr,
          time: timeStr,
          elapsedSec,
          violationCount: vioCount
        };
        rf.updatedAt = `${dateStr} ${timeStr}`;
        changed = true;
      }

      // 3. Khớp vào nhiệm vụ đã giao (state.assignments) theo assign-id hoặc tên đề
      const matchedAssign = (state.assignments || []).find(
        (as) => exKey === 'assign-' + as.id || normT(as.title) === normT(exTitle)
      );
      if (matchedAssign) {
        if (!matchedAssign.attemptsByStudent) matchedAssign.attemptsByStudent = {};
        if (!matchedAssign.scoresByStudent) matchedAssign.scoresByStudent = {};
        if (!matchedAssign.submissionsByStudent) matchedAssign.submissionsByStudent = {};
        if (!Array.isArray(matchedAssign.completedBy)) matchedAssign.completedBy = [];
        const prevSc = matchedAssign.scoresByStudent[stuId];
        if (!matchedAssign.submissionsByStudent[stuId] || prevSc === undefined || score > Number(prevSc)) {
          matchedAssign.attemptsByStudent[stuId] = Math.max(1, Number(matchedAssign.attemptsByStudent[stuId] || 0));
          matchedAssign.scoresByStudent[stuId] = prevSc !== undefined ? Math.max(Number(prevSc), score) : score;
          const passSc = Number(matchedAssign.passScore || 0);
          if ((score >= passSc || Number(matchedAssign.maxAttempts || 0) > 0) && !matchedAssign.completedBy.includes(stuId)) {
            matchedAssign.completedBy.push(stuId);
          }
          if (!matchedAssign.submissionsByStudent[stuId]) {
            matchedAssign.submissionsByStudent[stuId] = {
              attemptNo: matchedAssign.attemptsByStudent[stuId],
              score,
              elapsedSec,
              violationCount: vioCount,
              autoLocked: Boolean(cr.auto_locked),
              submittedAt: dtIso
            };
          } else {
            matchedAssign.submissionsByStudent[stuId].score = Math.max(
              Number(matchedAssign.submissionsByStudent[stuId].score || 0),
              score
            );
          }
          // Tự động ghi thẳng điểm bài nộp từ điện thoại HS vào SỔ ĐIỂM (state.gradebook) của Giáo viên!
          const autoGbCol =
            matchedAssign.gradebookCol && GRADEBOOK_COLS.some((c) => c.key === matchedAssign.gradebookCol)
              ? matchedAssign.gradebookCol
              : 'tx1';
          if (!state.gradebook || typeof state.gradebook !== 'object') state.gradebook = {};
          if (!state.gradebook[stuKey]) state.gradebook[stuKey] = {};
          const prevGb = state.gradebook[stuKey][autoGbCol];
          if (prevGb === '' || prevGb === undefined || prevGb === null || score > Number(prevGb)) {
            state.gradebook[stuKey][autoGbCol] = Number(score.toFixed(2));
          }
          changed = true;
        }
      }
    });

    if (changed) save();
    return { importedCount, importedViolations, changed };
  }

  function syncExamFileToGradebook(examKey, colKey, classFilter = 'all') {
    if (!GRADEBOOK_COLS.some((c) => c.key === colKey)) return { syncedCount: 0, examTitle: '', colLabel: '' };
    const files = getExamResultFiles();
    const file = files.find((f) => f.examKey === examKey);
    if (!file) return { syncedCount: 0, examTitle: '', colLabel: '' };
    if (!state.gradebook || typeof state.gradebook !== 'object') state.gradebook = {};

    const colObj = GRADEBOOK_COLS.find((c) => c.key === colKey);
    const updatedKeys = [];
    const students = (state.students || []).filter((s) => classFilter === 'all' || s.className === classFilter);
    students.forEach((s) => {
      const accKey = String(s.accountId || s.id);
      const rec = file.records[accKey] || file.records[s.id] || Object.values(file.records).find((r) => r.studentId === s.id);
      if (rec && rec.score !== undefined && rec.score !== null) {
        if (!state.gradebook[accKey]) state.gradebook[accKey] = {};
        state.gradebook[accKey][colKey] = Number(Number(rec.score).toFixed(2));
        updatedKeys.push(accKey);
      }
    });
    if (updatedKeys.length > 0) {
      if (!state.examFileMeta || typeof state.examFileMeta !== 'object') state.examFileMeta = {};
      const curMeta = state.examFileMeta[examKey] || {};
      const now = new Date();
      const tsStr = `${getToday()} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
      const colLabelText = colObj ? colObj.label : colKey.toUpperCase();
      const prevCols = Array.isArray(curMeta.syncedCols) ? curMeta.syncedCols : [];
      if (!prevCols.includes(colLabelText)) prevCols.push(colLabelText);
      state.examFileMeta[examKey] = {
        viewedAt: curMeta.viewedAt || tsStr,
        syncedAt: tsStr,
        syncedCols: prevCols,
        syncedCount: updatedKeys.length
      };
    }
    if (window.GeoV2Core) {
      window.GeoV2Core.appendAuditLog(state, {
        actor: 'Cô Trâm (GV)',
        action: 'Đồng bộ điểm vào Sổ điểm',
        target: `${colObj ? colObj.label : colKey} (${classFilter === 'all' ? 'Tất cả lớp' : classFilter})`,
        detail: `Đồng bộ ${updatedKeys.length} HS từ file "${file.examTitle}"`
      });
    }
    save();
    return {
      syncedCount: updatedKeys.length,
      updatedKeys,
      examTitle: file.examTitle,
      colLabel: colObj ? colObj.label : colKey
    };
  }

  // ==================== KHO GAME HỌC TẬP (GIÁO VIÊN UPLOAD HTML5 / LINK) ====================
  const BUILTIN_GAMES = [
    {
      id: 'game-builtin-atlas-speed',
      title: 'Vua Bản Đồ 2025 — Đoán nhanh Tỉnh/TP & 6 Vùng KT–XH',
      grade: '12',
      topic: 'Hành chính & Vùng KT–XH',
      sourceType: 'builtin',
      builtinKey: 'atlas_speed',
      icon: '🗺️',
      theme: 'ocean',
      description: 'Thử thách phản xạ 60 giây nhận diện vùng kinh tế và đặc trưng địa lí Việt Nam sau sáp nhập 2025.',
      plays: 18,
      createdAt: 'Tích hợp sẵn'
    },
    {
      id: 'game-builtin-geo-blitz',
      title: 'Đường Lên Đỉnh Địa Lí 12 — Siêu Tốc 10 Câu',
      grade: '12',
      topic: 'Dân số · Nông nghiệp · Công nghiệp',
      sourceType: 'builtin',
      builtinKey: 'geo_blitz',
      icon: '⚡',
      theme: 'neon',
      description: 'Chinh phục chuỗi Combo ×2, ×3 với bộ câu hỏi trắc nghiệm nhanh giúp ôn tập cực cuốn trên lớp.',
      plays: 24,
      createdAt: 'Tích hợp sẵn'
    }
  ];

  function getGames() {
    if (!Array.isArray(state.customGames)) {
      state.customGames = BUILTIN_GAMES.map((g) => ({ ...g }));
    }
    return state.customGames;
  }

  function addCustomGame(gameObj) {
    const list = getGames();
    const rec = {
      id: 'game-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
      title: String(gameObj.title || 'Game học tập Địa lí').trim(),
      grade: String(gameObj.grade || '12'),
      topic: String(gameObj.topic || 'Địa lí THPT').trim(),
      sourceType: gameObj.sourceType === 'html' ? 'html' : 'url',
      htmlContent: gameObj.htmlContent || '',
      fileName: gameObj.fileName || '',
      url: String(gameObj.url || '').trim(),
      icon: gameObj.icon || '🎮',
      theme: gameObj.theme || 'neon',
      description: String(gameObj.description || 'Trò chơi học tập Địa lí tương tác do giáo viên tải lên.').trim(),
      plays: 0,
      createdAt: getToday()
    };
    list.unshift(rec);
    state.customGames = list;
    save();
    return rec;
  }

  function deleteCustomGame(gameId) {
    state.customGames = getGames().filter((g) => g.id !== gameId);
    save();
  }

  function incrementGamePlays(gameId) {
    const found = getGames().find((g) => g.id === gameId);
    if (found) {
      found.plays = (found.plays || 0) + 1;
      save();
    }
  }

  return {
    BADGE_CATALOG,
    GRADEBOOK_COLS,
    getState: () => state,
    save,
    getToday,
    isoDateOffset,
    calcStreak,
    extractGradeFromClass,
    generateStudentCredentials,
    parseExcelRows,
    parsePastedText,
    getCurrentStudent,
    loginStudent,
    loginStudentDetailed,
    checkInToday,
    awardBadge,
    recordPracticeResult,
    recordTheoryCompletionWithCheck,
    recordTheoryVisit,
    updateTheoryEngagement,
    getLessonReportRows,
    getExamReportRows,
    getGradebookRow,
    setGradebookCell,
    getHonorPhoto,
    setHonorPhoto,
    removeHonorPhoto,
    getExamResultFiles,
    markExamFileViewed,
    toggleExamFileViewed,
    deleteExamResultFile,
    deleteExamResultFilesBulk,
    ingestCloudSubmissions,
    syncExamFileToGradebook,
    getGames,
    addCustomGame,
    deleteCustomGame,
    incrementGamePlays,
    upsertLiveExamSession,
    clearLiveExamSession,
    clearAllLiveSessions,
    reloadFromStorage,
    getDailyActivity,
    markDailyActivity,
    getPendingAssignmentsFor,
    assignmentAppliesToStudent,
    addStudentWithCreds,
    bulkUpsertStudents,
    restoreBuiltinStudentAccounts,
    undoLastStudentAccountsChange,
    hasStudentsUndoSnapshot,
    deleteStudent,
    getUniqueClasses,
    addClass,
    deleteClass,
    addCustomLesson,
    deleteCustomLesson,
    addCustomExam,
    deleteCustomExam,
    restoreDeletedExamIds,
    addBankBatch,
    deleteBankBatch,
    saveCustomMatrix,
    deleteCustomMatrix,
    recordExamViolation,
    attachScoreToViolation,
    applyViolationPenalty,
    dismissViolation,
    deleteViolation,
    clearResolvedViolations,
    createAssignment,
    deleteAssignment,
    toggleAssignmentRevealAnswers,
    recordAssignmentSubmission,
    resetDemo,
    importState,
    buildPublishedPayload,
    syncPublishedData,
    pushCloudSchoolData,
    pullCloudSchoolData,
    forcePublishNow,
    getCloudPublishStatus,
    onCloudPublishStatus
  };
})();
