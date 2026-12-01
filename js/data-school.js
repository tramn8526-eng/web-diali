// Hệ thống dữ liệu Học sinh, Điểm danh chuyên cần, BXH, Huy hiệu động & Giáo viên (lưu cục bộ localStorage cho GitHub Pages)
window.SchoolStore = (function () {
  const STORAGE_KEY = 'diali_thpt_state_v1';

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

  const BADGE_CATALOG = [
    { id: 'atlat', name: 'Chiến binh Atlat', icon: '🗺️', style: '', desc: 'Hoàn thành câu hỏi đọc Atlat Hotspot' },
    { id: 'chart', name: 'Vua biểu đồ', icon: '📊', style: 'gold', desc: 'Khám phá & phân tích đủ các dạng biểu đồ' },
    { id: 'streak30', name: 'Streak 30 ngày', icon: '🔥', style: 'gold', desc: 'Duy trì điểm danh chuyên cần xuất sắc' },
    { id: 'streak7', name: 'Chuyên cần 7 ngày', icon: '⚡', style: '', desc: 'Chuỗi 7 ngày điểm danh liên tiếp (+5đ)' },
    { id: 'speed', name: 'Thần tốc TN THPT', icon: '🚀', style: 'violet', desc: 'Đạt ≥8.0 điểm bài luyện Trắc nghiệm / Thi thử' },
    { id: 'tfmaster', name: 'Bậc thầy Đúng/Sai', icon: '⚖️', style: '', desc: 'Đạt điểm tối đa câu hỏi Đúng/Sai 4 ý' }
  ];

  function createDefaultState() {
    const students = [
      {
        id: 'hs-1', name: 'Nguyễn Minh Anh', className: '12A1',
        attendanceDates: makeRecentDates(6, false), // 6 ngày liên tiếp -> điểm danh hôm nay sẽ đạt mốc 7 ngày (+5đ thưởng)!
        attendancePoints: 24,
        weeklyPoints: 96,
        monthlyPoints: 342,
        completedCount: 14,
        bestLessonScore: 9.5,
        bestLessonTimeSec: 142,
        avgScore: 9.1,
        badges: ['atlat', 'chart', 'speed']
      },
      {
        id: 'hs-2', name: 'Trần Hoàng Nam', className: '12A1',
        attendanceDates: makeRecentDates(30, true),
        attendancePoints: 58,
        weeklyPoints: 112,
        monthlyPoints: 418,
        completedCount: 18,
        bestLessonScore: 10.0,
        bestLessonTimeSec: 128,
        avgScore: 9.4,
        badges: ['streak30', 'atlat', 'chart', 'speed', 'tfmaster']
      },
      {
        id: 'hs-3', name: 'Lê Thảo Vy', className: '12A1',
        attendanceDates: makeRecentDates(12, true),
        attendancePoints: 34,
        weeklyPoints: 104,
        monthlyPoints: 376,
        completedCount: 16,
        bestLessonScore: 9.5,
        bestLessonTimeSec: 135,
        avgScore: 8.9,
        badges: ['streak7', 'atlat', 'tfmaster']
      },
      {
        id: 'hs-4', name: 'Phạm Quốc Bảo', className: '12A2',
        attendanceDates: makeRecentDates(8, true),
        attendancePoints: 26,
        weeklyPoints: 89,
        monthlyPoints: 315,
        completedCount: 13,
        bestLessonScore: 9.0,
        bestLessonTimeSec: 160,
        avgScore: 8.4,
        badges: ['streak7', 'chart']
      },
      {
        id: 'hs-5', name: 'Võ Ngọc Hân', className: '12A2',
        attendanceDates: makeRecentDates(5, false),
        attendancePoints: 18,
        weeklyPoints: 81,
        monthlyPoints: 288,
        completedCount: 11,
        bestLessonScore: 8.75,
        bestLessonTimeSec: 175,
        avgScore: 8.2,
        badges: ['atlat']
      },
      {
        id: 'hs-6', name: 'Đặng Gia Huy', className: '11A1',
        attendanceDates: makeRecentDates(9, true),
        attendancePoints: 29,
        weeklyPoints: 85,
        monthlyPoints: 294,
        completedCount: 12,
        bestLessonScore: 8.5,
        bestLessonTimeSec: 184,
        avgScore: 8.0,
        badges: ['streak7', 'speed']
      },
      {
        id: 'hs-7', name: 'Bùi Khánh Linh', className: '11A1',
        attendanceDates: makeRecentDates(4, true),
        attendancePoints: 16,
        weeklyPoints: 74,
        monthlyPoints: 252,
        completedCount: 10,
        bestLessonScore: 8.5,
        bestLessonTimeSec: 196,
        avgScore: 7.8,
        badges: ['chart']
      },
      {
        id: 'hs-8', name: 'Hoàng Đức Thịnh', className: '12A1',
        attendanceDates: makeRecentDates(2, false),
        attendancePoints: 9,
        weeklyPoints: 58,
        monthlyPoints: 195,
        completedCount: 7,
        bestLessonScore: 7.5,
        bestLessonTimeSec: 225,
        avgScore: 6.9,
        badges: []
      },
      {
        id: 'hs-9', name: 'Ngô Phương Nhi', className: '10A1',
        attendanceDates: makeRecentDates(7, true),
        attendancePoints: 22,
        weeklyPoints: 79,
        monthlyPoints: 268,
        completedCount: 11,
        bestLessonScore: 8.75,
        bestLessonTimeSec: 170,
        avgScore: 8.3,
        badges: ['streak7']
      },
      {
        id: 'hs-10', name: 'Đỗ Tuấn Kiệt', className: '10A1',
        attendanceDates: makeRecentDates(1, false),
        attendancePoints: 7,
        weeklyPoints: 49,
        monthlyPoints: 164,
        completedCount: 6,
        bestLessonScore: 7.0,
        bestLessonTimeSec: 240,
        avgScore: 6.5,
        badges: []
      }
    ];

    const assignments = [
      {
        id: 'as-1',
        title: 'Trắc nghiệm Địa 12: Thiên nhiên nhiệt đới ẩm gió mùa',
        className: '12A1',
        type: 'trac-nghiem',
        deadline: isoDateOffset(1), // ngày mai (nhắc trước 24h)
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
        deadline: isoDateOffset(-1), // quá hạn 1 ngày
        channels: ['Web', 'Zalo OA', 'SMS'],
        completedBy: ['hs-2', 'hs-3']
      },
      {
        id: 'as-4',
        title: 'Thực hành đọc Atlat Hotspot: Hành chính & Vùng kinh tế',
        className: '12A2',
        type: 'kho-hinh-anh',
        deadline: isoDateOffset(3),
        channels: ['Web'],
        completedBy: ['hs-4']
      }
    ];

    return {
      role: 'student',
      currentStudentId: 'hs-1',
      students,
      assignments,
      highlights: {}, // { lessonId: [bulletIndex, ...] }
      notes: {},      // { lessonId: "ghi chú..." }
      topicStats: {   // thống kê trắc nghiệm cá nhân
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
      return Object.assign(createDefaultState(), parsed);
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

  function checkInToday() {
    const st = getCurrentStudent();
    const today = getToday();
    if (st.attendanceDates.includes(today)) {
      return { already: true, student: st };
    }
    st.attendanceDates.push(today);
    const streak = calcStreak(st.attendanceDates);
    let earned = 1; // +1 điểm danh đúng hạn
    let bonus7 = false;
    if (streak > 0 && streak % 7 === 0) {
      earned += 5; // Chuỗi 7 ngày liên tiếp: +5 điểm thưởng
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

  function recordPracticeResult(scoreOn10, elapsedSec, assignmentType) {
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
    // Đánh dấu hoàn thành bài tập phù hợp nếu có
    let completedOnTime = false;
    const today = getToday();
    state.assignments.forEach((as) => {
      const matchClass = as.className === 'Tất cả' || as.className === st.className;
      if (matchClass && as.type === assignmentType && !as.completedBy.includes(st.id)) {
        as.completedBy.push(st.id);
        if (as.deadline >= today) {
          st.attendancePoints += 2; // Hoàn thành bài tập đúng hạn: +2 điểm
          st.weeklyPoints += 2;
          st.monthlyPoints += 2;
          completedOnTime = true;
        }
      }
    });
    if (scoreOn10 >= 8 && !st.badges.includes('speed')) {
      st.badges.push('speed');
    }
    save();
    return { earned, completedOnTime };
  }

  function getPendingAssignmentsFor(student) {
    return state.assignments.filter((as) => {
      const applies = as.className === 'Tất cả' || as.className === student.className;
      return applies && !as.completedBy.includes(student.id);
    });
  }

  function addStudent(name, className) {
    const id = 'hs-' + Date.now();
    const st = {
      id,
      name: name.trim(),
      className,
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
    return st;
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

  return {
    BADGE_CATALOG,
    getState: () => state,
    save,
    getToday,
    isoDateOffset,
    calcStreak,
    getCurrentStudent,
    checkInToday,
    awardBadge,
    recordPracticeResult,
    getPendingAssignmentsFor,
    addStudent,
    deleteStudent,
    createAssignment,
    resetDemo,
    importState
  };
})();
