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
    { id: 'atlat', name: 'Chiến binh Atlat', icon: '🗺️', style: '', desc: 'Hoàn thành câu hỏi đọc Atlat Hotspot' },
    { id: 'chart', name: 'Vua biểu đồ', icon: '📊', style: 'gold', desc: 'Khám phá & phân tích đủ các dạng biểu đồ' },
    { id: 'streak30', name: 'Streak 30 ngày', icon: '🔥', style: 'gold', desc: 'Duy trì đăng nhập giữ chuỗi 30 ngày liên tiếp' },
    { id: 'streak7', name: 'Giữ chuỗi 7 ngày', icon: '⚡', style: '', desc: 'Đăng nhập giữ chuỗi 7 ngày liên tiếp (+5đ thưởng)' },
    { id: 'speed', name: 'Thần tốc TN THPT', icon: '🚀', style: 'violet', desc: 'Đạt ≥8.0 điểm bài luyện Trắc nghiệm / Thi thử' },
    { id: 'tfmaster', name: 'Bậc thầy Đúng/Sai', icon: '⚖️', style: '', desc: 'Đạt điểm tối đa câu hỏi Đúng/Sai 4 ý' }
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

    const seedExamLogs = [
      { id: 'exlog-1', studentId: 'hs-1', examTitle: 'Đề thi thử TN THPT chuẩn 18–4–6 (35 phút)', type: 'trac-nghiem', score: 9.25, elapsedSec: 1620, date: todayStr, time: '08:45', violationCount: 0 },
      { id: 'exlog-2', studentId: 'hs-2', examTitle: 'Đề thi thử TN THPT chuẩn 18–4–6 (35 phút)', type: 'trac-nghiem', score: 9.75, elapsedSec: 1480, date: todayStr, time: '08:30', violationCount: 0 },
      { id: 'exlog-3', studentId: 'hs-3', examTitle: 'Luyện Đúng / Sai: Khí hậu & Kinh tế VN', type: 'dung-sai', score: 9.0, elapsedSec: 420, date: yestStr, time: '20:10', violationCount: 0 },
      { id: 'exlog-4', studentId: 'hs-4', examTitle: 'Đề thi thử Địa 12 (35 phút)', type: 'trac-nghiem', score: 8.75, elapsedSec: 1740, date: todayStr, time: '09:50', violationCount: 0 },
      { id: 'exlog-5', studentId: 'hs-6', examTitle: 'Trắc nghiệm Địa lí 11 (35 phút)', type: 'trac-nghiem', score: 8.25, elapsedSec: 1560, date: yestStr, time: '16:15', violationCount: 0 },
      { id: 'exlog-6', studentId: 'hs-9', examTitle: 'Trắc nghiệm Địa lí 10 (35 phút)', type: 'trac-nghiem', score: 8.5, elapsedSec: 1410, date: todayStr, time: '15:40', violationCount: 0 }
    ];

    return {
      role: 'student',
      currentStudentId: 'hs-1',
      classes: ['12A1', '12A17', '11A1', '10A1'],
      students,
      assignments,
      customLessons: [],
      customExams: [],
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
      return merged;
    } catch (e) {
      return createDefaultState();
    }
  }

  function save() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) {
      console.warn('Không thể lưu localStorage:', e);
    }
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
    // Tự động đăng nhập giữ chuỗi hôm nay ngay khi học sinh đăng nhập vào web
    const streakRes = checkInToday();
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

  function checkInToday() {
    const st = getCurrentStudent();
    const today = getToday();
    if (st.attendanceDates.includes(today)) {
      return { already: true, student: st };
    }
    st.attendanceDates.push(today);
    if (!st.attendanceTimes || typeof st.attendanceTimes !== 'object') st.attendanceTimes = {};
    const nowT = new Date();
    st.attendanceTimes[today] = [nowT.getHours(), nowT.getMinutes()].map((n) => String(n).padStart(2, '0')).join(':');
    const streak = calcStreak(st.attendanceDates);
    let earned = 1;
    let bonus7 = false;
    if (streak > 0 && streak % 7 === 0) {
      earned += 5;
      bonus7 = true;
      if (!st.badges.includes('streak7')) st.badges.push('streak7');
    }
    if (streak >= 30 && !st.badges.includes('streak30')) {
      st.badges.push('streak30');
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
    const earned = Math.max(2, Math.round(scoreOn10));
    st.weeklyPoints += earned;
    st.monthlyPoints += earned;
    st.completedCount += 1;
    st.avgScore = Number(((st.avgScore * 3 + scoreOn10) / 4).toFixed(1));
    if (scoreOn10 > st.bestLessonScore || (scoreOn10 === st.bestLessonScore && elapsedSec < st.bestLessonTimeSec)) {
      st.bestLessonScore = Number(scoreOn10.toFixed(2));
      st.bestLessonTimeSec = Math.max(10, Math.round(elapsedSec));
    }
    let completedOnTime = false;
    const today = getToday();
    state.assignments.forEach((as) => {
      const matchClass = as.className === 'Tất cả' || as.className === st.className;
      if (matchClass && as.type === assignmentType && !as.completedBy.includes(st.id)) {
        as.completedBy.push(st.id);
        if (as.deadline >= today) {
          st.attendancePoints += 2;
          st.weeklyPoints += 2;
          st.monthlyPoints += 2;
          completedOnTime = true;
        }
      }
    });
    if (scoreOn10 >= 8 && !st.badges.includes('speed')) {
      st.badges.push('speed');
    }
    if (!Array.isArray(state.examLogs)) state.examLogs = [];
    const now = new Date();
    const timeStr = [now.getHours(), now.getMinutes()].map((n) => String(n).padStart(2, '0')).join(':');
    state.examLogs.unshift({
      id: 'exlog-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
      studentId: st.id,
      examTitle: meta.examTitle || (assignmentType === 'dung-sai' ? 'Bài luyện Đúng / Sai' : assignmentType === 'tra-loi-ngan' ? 'Bài luyện Trả lời ngắn' : 'Bài kiểm tra Trắc nghiệm'),
      type: assignmentType || 'trac-nghiem',
      score: Number(scoreOn10),
      elapsedSec: Math.max(5, Math.round(elapsedSec || 0)),
      date: today,
      time: timeStr,
      violationCount: Number(meta.violationCount || 0)
    });
    if (state.examLogs.length > 400) state.examLogs = state.examLogs.slice(0, 400);
    markDailyActivity('practicedQuiz');
    save();
    return { earned, completedOnTime };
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
      (x) => x.studentId === st.id && x.lessonId === lesson.id && x.date === today
    );
    if (existing) {
      existing.views = (existing.views || 1) + 1;
      existing.time = timeStr;
      existing.lessonTitle = lesson.title;
    } else {
      state.theoryLogs.unshift({
        studentId: st.id,
        lessonId: lesson.id,
        lessonTitle: lesson.title,
        grade: lesson.grade || st.grade || '12',
        date: today,
        time: timeStr,
        views: 1
      });
      if (state.theoryLogs.length > 500) state.theoryLogs = state.theoryLogs.slice(0, 500);
    }
    markDailyActivity('studiedTheory');
    save();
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

  function getPendingAssignmentsFor(student) {
    return state.assignments.filter((as) => {
      const applies = as.className === 'Tất cả' || as.className === student.className;
      return applies && !as.completedBy.includes(student.id);
    });
  }

  function addStudentWithCreds(name, className, stt, yearPrefix = '27') {
    const creds = generateStudentCredentials(name, className, stt, yearPrefix);
    const existing = state.students.find((s) => s.accountId === creds.accountId);
    if (existing) {
      existing.name = name.trim();
      existing.className = creds.className;
      existing.grade = creds.grade;
      existing.stt = creds.stt;
      existing.password = creds.password;
      save();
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
    return { student: st, updated: false };
  }

  function bulkUpsertStudents(parsedRecords) {
    let created = 0;
    let updated = 0;
    parsedRecords.forEach((rec) => {
      addClass(rec.className);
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
    return { created, updated };
  }

  function deleteStudent(id) {
    if (state.students.length <= 1) return false;
    state.students = state.students.filter((s) => s.id !== id);
    if (state.currentStudentId === id) {
      state.currentStudentId = state.students[0].id;
    }
    save();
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
    }
    return clean;
  }

  function deleteClass(className) {
    state.classes = (state.classes || []).filter((c) => c !== className);
    save();
  }

  function addCustomLesson(lessonObj) {
    if (!Array.isArray(state.customLessons)) state.customLessons = [];
    state.customLessons.unshift(lessonObj);
    save();
    return lessonObj;
  }

  function deleteCustomLesson(id) {
    state.customLessons = (state.customLessons || []).filter((l) => l.id !== id);
    save();
  }

  function addCustomExam(examObj) {
    if (!Array.isArray(state.customExams)) state.customExams = [];
    state.customExams.unshift(examObj);
    save();
    return examObj;
  }

  function deleteCustomExam(id) {
    state.customExams = (state.customExams || []).filter((e) => e.id !== id);
    save();
  }

  function recordExamViolation({ sessionId, examTitle, reason }) {
    if (!Array.isArray(state.examViolations)) state.examViolations = [];
    const st = getCurrentStudent();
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
        date: today,
        lastTime: timeStr,
        count: 0,
        events: [],
        examScore: null,
        deductedPoints: 0,
        finalScore: null,
        status: 'pending' // 'pending' | 'penalized' | 'dismissed'
      };
      state.examViolations.unshift(rec);
    }

    rec.count += 1;
    rec.lastTime = timeStr;
    rec.events.push({ time: timeStr, reason: reason || 'Mở tab khác / Rời màn hình làm bài' });

    // Đẩy thông báo đỏ khẩn cấp về bảng thông báo của Giáo viên
    state.notificationsRead = false;
    state.customNotifications = (state.customNotifications || []).filter(
      (n) => n.violationId !== rec.id
    );
    state.customNotifications.unshift({
      id: 'n-vio-' + Date.now(),
      violationId: rec.id,
      title: `🚨 PHẠM QUY THI (${rec.count} lần): ${st.name} (${st.className})`,
      meta: `${rec.examTitle} · Lúc ${timeStr} · Lý do: ${reason || 'Chuyển tab / tra cứu ngoài'}`,
      level: 'overdue',
      actionRoute: 'giao-vien'
    });
    save();
    return rec;
  }

  function attachScoreToViolation(violationId, rawScore) {
    if (!violationId || !Array.isArray(state.examViolations)) return null;
    const rec = state.examViolations.find((v) => v.id === violationId);
    if (!rec) return null;
    rec.examScore = Number(rawScore);
    if (rec.status === 'penalized') {
      rec.finalScore = Math.max(0, Number((rec.examScore - rec.deductedPoints).toFixed(2)));
    }
    save();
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

    // Trừ điểm trực tiếp vào hồ sơ học sinh (Điểm tuần, Điểm tháng & Điểm TB)
    const student = state.students.find((s) => s.id === rec.studentId);
    if (student && diff !== 0) {
      const bxhPenalty = Math.round(diff * 4); // VD: trừ 1đ bài thi -> trừ 4đ BXH
      student.weeklyPoints = Math.max(0, student.weeklyPoints - bxhPenalty);
      student.monthlyPoints = Math.max(0, student.monthlyPoints - bxhPenalty);
      student.avgScore = Math.max(0, Number((student.avgScore - diff * 0.25).toFixed(1)));
    }
    save();
    return rec;
  }

  function dismissViolation(violationId) {
    if (!Array.isArray(state.examViolations)) return;
    const rec = state.examViolations.find((v) => v.id === violationId);
    if (rec) {
      rec.status = 'dismissed';
      save();
    }
  }

  function deleteViolation(violationId) {
    state.examViolations = (state.examViolations || []).filter((v) => v.id !== violationId);
    save();
  }

  function createAssignment({ title, className, type, deadline, channels }) {
    const as = {
      id: 'as-' + Date.now(),
      title: title.trim(),
      className,
      type,
      deadline,
      channels,
      completedBy: []
    };
    state.assignments.unshift(as);
    state.notificationsRead = false;
    state.customNotifications.unshift({
      id: 'n-' + Date.now(),
      title: `Bài tập mới (${className}): ${as.title}`,
      meta: `Hạn chót: ${deadline} · Kênh nhắc: ${channels.join(', ')}`,
      level: 'urgent'
    });
    save();
    return as;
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
      assignments: state.assignments || []
    };
  }

  function mergePublishedPayload(pub, loadedFrom = '') {
    if (!pub || typeof pub !== 'object') return { synced: false, count: 0, loadedFrom: '' };
    try {
      const hasStudents = Array.isArray(pub.students) && pub.students.length > 0;
      const hasLessons = Array.isArray(pub.customLessons) && pub.customLessons.length > 0;
      const hasExams = Array.isArray(pub.customExams) && pub.customExams.length > 0;
      const hasClasses = Array.isArray(pub.classes) && pub.classes.length > 0;
      const hasAssignments = Array.isArray(pub.assignments) && pub.assignments.length > 0;

      if (!hasStudents && !hasLessons && !hasExams && !hasClasses && !hasAssignments) {
        return { synced: false, count: 0, loadedFrom: '' };
      }

      // 1. Gộp danh sách Lớp học
      if (hasClasses) {
        const clsSet = new Set(pub.replaceDemo ? pub.classes : [...(state.classes || []), ...pub.classes]);
        state.classes = Array.from(clsSet);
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
          return Object.assign({}, ps, {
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

        // Nếu chưa đánh dấu replaceDemo thì vẫn giữ các học sinh cục bộ khác
        if (!pub.replaceDemo) {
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

      // 3. Gộp Bài Lý thuyết Word đã tải lên (tránh trùng theo id)
      if (hasLessons) {
        const localMap = new Map((state.customLessons || []).map((l) => [l.id, l]));
        pub.customLessons.forEach((l) => localMap.set(l.id, l));
        state.customLessons = Array.from(localMap.values());
      }

      // 4. Gộp Đề thi Word 18-4-6 đã tải lên
      if (hasExams) {
        const localEx = new Map((state.customExams || []).map((e) => [e.id, e]));
        pub.customExams.forEach((e) => localEx.set(e.id, e));
        state.customExams = Array.from(localEx.values());
      }

      // 5. Gộp Bài tập giáo viên giao
      if (hasAssignments) {
        const localAs = new Map((state.assignments || []).map((a) => [a.id, a]));
        pub.assignments.forEach((a) => {
          const prev = localAs.get(a.id);
          if (prev) {
            a.completedBy = Array.from(new Set([...(a.completedBy || []), ...(prev.completedBy || [])]));
          }
          localAs.set(a.id, a);
        });
        state.assignments = Array.from(localAs.values());
      }

      state.lastSyncedAt = pub.publishedAt || new Date().toISOString();
      state.lastSyncedFrom = loadedFrom;
      save();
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

  // Nạp đồng bộ tức thì từ js/published-data.js ngay khi khởi tạo (không cần đợi mạng trên điện thoại!)
  if (typeof window !== 'undefined' && window.PUBLISHED_SCHOOL_DATA) {
    mergePublishedPayload(window.PUBLISHED_SCHOOL_DATA, 'js/published-data.js');
  }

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
      if (typeof window !== 'undefined' && window.PUBLISHED_SCHOOL_DATA) {
        return mergePublishedPayload(window.PUBLISHED_SCHOOL_DATA, 'js/published-data.js');
      }
      return { synced: false, count: 0, loadedFrom: '' };
    }

    return mergePublishedPayload(pub, loadedFrom);
  }

  return {
    BADGE_CATALOG,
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
    recordTheoryVisit,
    getDailyActivity,
    markDailyActivity,
    getPendingAssignmentsFor,
    addStudentWithCreds,
    bulkUpsertStudents,
    deleteStudent,
    getUniqueClasses,
    addClass,
    deleteClass,
    addCustomLesson,
    deleteCustomLesson,
    addCustomExam,
    deleteCustomExam,
    recordExamViolation,
    attachScoreToViolation,
    applyViolationPenalty,
    dismissViolation,
    deleteViolation,
    createAssignment,
    resetDemo,
    importState,
    buildPublishedPayload,
    syncPublishedData
  };
})();
