(function () {
  'use strict';

  const Store = window.SchoolStore;
  const THEORY = window.THEORY_DATA || [];
  const MCQ = window.MCQ_QUESTIONS || [];
  const TF = window.TRUE_FALSE_QUESTIONS || [];
  const SA = window.SHORT_ANSWER_QUESTIONS || [];
  const ATLAS = window.ATLAS_PAGES || [];
  const CHARTS = window.GEO_CHARTS || [];
  const VN = window.VN_MAP_SHAPES;

  // UI transient state
  const ui = {
    route: 'home',
    theoryGrade: '12',
    theorySearch: '',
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
    mockTfAnswers: {},
    mockSaAnswers: {},

    tfGrade: 'all',
    tfAnswers: {}, // { qId: { a: true/false, ... } }
    tfGraded: {},  // { qId: true }

    saCategory: 'all',
    saInputs: {},
    saGraded: {},

    mediaSub: 'atlas',
    atlasSearch: '',
    activeAtlasId: ATLAS[0] ? ATLAS[0].id : null,
    atlasQuizMode: false,
    atlasZoom: 1,
    atlasPanX: 0,
    atlasPanY: 0,
    atlasVisitedCharts: new Set(),
    activeChartId: CHARTS[0] ? CHARTS[0].id : null,
    galleryCat: 'all',

    lbTab: 'lesson',
    teacherSub: 'classes',
    teacherClassFilter: 'all',
    teacherSearch: ''
  };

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

  function initials(name) {
    const parts = String(name || 'HS').trim().split(/\s+/);
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[parts.length - 2][0] + parts[parts.length - 1][0]).toUpperCase();
  }

  function toast(msg, type = '') {
    const wrap = $('#toastContainer');
    const el = document.createElement('div');
    el.className = 'toast ' + type;
    el.textContent = msg;
    wrap.appendChild(el);
    setTimeout(() => el.remove(), 3400);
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
      'trac-nghiem': 'Trắc nghiệm',
      'dung-sai': 'Đúng / Sai',
      'tra-loi-ngan': 'Trả lời ngắn',
      'kho-hinh-anh': 'Đọc Atlat'
    };
    return map[type] || type;
  }

  // ==================== ROUTING & HEADER ====================
  function navigate(route) {
    const valid = ['home', 'ly-thuyet', 'trac-nghiem', 'dung-sai', 'tra-loi-ngan', 'kho-hinh-anh', 'hoc-sinh', 'giao-vien'];
    if (!valid.includes(route)) route = 'home';
    ui.route = route;
    if (window.location.hash !== '#' + route) {
      history.replaceState(null, '', '#' + route);
    }
    $$('.page-view').forEach((v) => v.classList.toggle('active', v.dataset.view === route));
    $$('.nav-link').forEach((a) => a.classList.toggle('active', a.dataset.route === route));
    $('#mainNav').classList.remove('open');
    window.scrollTo({ top: 0, behavior: 'smooth' });
    renderCurrentView();
  }

  function renderHeader() {
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    if (st.role === 'teacher') {
      $('#headerAvatar').textContent = 'GV';
      $('#headerUserName').textContent = 'Cô Trâm';
      $('#headerUserRole').textContent = 'Giáo viên Địa lí';
    } else {
      $('#headerAvatar').textContent = initials(cur.name);
      $('#headerUserName').textContent = cur.name;
      $('#headerUserRole').textContent = `Học sinh · ${cur.className}`;
    }

    // Populate student selector
    const sel = $('#studentSelect');
    sel.innerHTML = st.students
      .map((s) => `<option value="${esc(s.id)}" ${s.id === st.currentStudentId ? 'selected' : ''}>${esc(s.name)} (${esc(s.className)})</option>`)
      .join('');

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
          title: '📅 Chưa điểm danh hôm nay',
          meta: 'Điểm danh ngay để cộng +1 điểm chuyên cần và giữ chuỗi streak!',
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

    st.customNotifications.slice(0, 5).forEach((n) => {
      items.push({ title: n.title, meta: n.meta, level: n.level || '', actionRoute: 'hoc-sinh' });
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
        <div class="notif-item ${esc(it.level)}" data-goto="${esc(it.actionRoute || '')}" style="cursor:pointer;">
          <strong>${esc(it.title)}</strong>
          <span class="muted small">${esc(it.meta)}</span>
        </div>`
      )
      .join('');
  }

  // ==================== 1. TRANG CHỦ ====================
  function renderHome() {
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    const today = Store.getToday();
    const streak = Store.calcStreak(cur.attendanceDates);
    const checkedToday = cur.attendanceDates.includes(today);
    const pending = Store.getPendingAssignmentsFor(cur);

    $('#heroStatLessons').textContent = THEORY.length + ' bài';
    $('#heroStatQuestions').textContent = (MCQ.length + TF.length * 4 + SA.length) + '+';

    // Top 1 student of the week for Honor Banner
    const topWeek = [...st.students].sort((a, b) => b.weeklyPoints - a.weeklyPoints)[0];
    const topBadges = (topWeek.badges || [])
      .slice(0, 3)
      .map((id) => Store.BADGE_CATALOG.find((b) => b.id === id))
      .filter(Boolean);

    $('#honorBannerBody').innerHTML = `
      <div class="honor-student-row">
        <div class="honor-avatar">${esc(initials(topWeek.name))}</div>
        <div>
          <strong style="font-size:1.12rem;display:block;">${esc(topWeek.name)}</strong>
          <span style="font-size:0.84rem;opacity:0.88;">Lớp ${esc(topWeek.className)} · Quán quân BXH Tuần</span>
        </div>
      </div>
      <div class="honor-stats">
        <div class="honor-stat-box"><strong>${topWeek.weeklyPoints}</strong><span>Điểm tuần</span></div>
        <div class="honor-stat-box"><strong>${Store.calcStreak(topWeek.attendanceDates)} ngày</strong><span>Chuỗi streak</span></div>
        <div class="honor-stat-box"><strong>${topWeek.avgScore}</strong><span>Điểm TB</span></div>
      </div>
      <div class="badges-grid" style="margin-bottom:14px;">
        ${topBadges.map((b) => `<span class="dynamic-badge ${b.style}" style="padding:5px 10px;font-size:0.76rem;">${b.icon} ${esc(b.name)}</span>`).join('')}
      </div>
      <button class="btn btn-amber btn-sm" style="width:100%;" data-goto="hoc-sinh" type="button">🏆 Xem Bảng xếp hạng Top 10</button>
    `;

    // Quick status strip
    $('#homeQuickStatus').innerHTML = `
      <div class="status-tile">
        <div>
          <small>Chuyên cần hôm nay</small>
          <strong>${checkedToday ? '✅ Đã điểm danh' : '⏳ Chưa điểm danh'}</strong>
        </div>
        ${checkedToday ? `<span class="pill-soft">+${cur.attendancePoints}đ</span>` : `<button class="btn btn-primary btn-sm" id="homeCheckinBtn" type="button">Điểm danh</button>`}
      </div>
      <div class="status-tile">
        <div>
          <small>Chuỗi chuyên cần</small>
          <strong>🔥 ${streak} ngày</strong>
        </div>
        <span class="pill-soft">Mốc 7 ngày +5đ</span>
      </div>
      <div class="status-tile">
        <div>
          <small>Điểm tích lũy tuần</small>
          <strong>⭐ ${cur.weeklyPoints} đ</strong>
        </div>
        <span class="pill-soft">${cur.completedCount} bài</span>
      </div>
      <div class="status-tile">
        <div>
          <small>Bài chưa hoàn thành</small>
          <strong style="color:${pending.length ? 'var(--danger)' : 'var(--success)'};">${pending.length} bài</strong>
        </div>
        <button class="btn btn-outline btn-sm" data-goto="hoc-sinh" type="button">Xem</button>
      </div>
    `;

    const quickCheckin = $('#homeCheckinBtn');
    if (quickCheckin) {
      quickCheckin.addEventListener('click', handleCheckIn);
    }

    // Home Pending Assignments
    const pendEl = $('#homePendingList');
    if (!pending.length) {
      pendEl.innerHTML = '<p class="muted">🎉 Tuyệt vời! Em không còn bài tập nào chưa hoàn thành.</p>';
    } else {
      pendEl.innerHTML = pending
        .slice(0, 4)
        .map((as) => {
          const overdue = as.deadline < today;
          return `
            <div class="pending-item ${overdue ? 'overdue' : ''}">
              <div>
                <strong>${esc(as.title)}</strong>
                <div class="muted small">${typeLabel(as.type)} · Hạn: <strong>${formatDateVN(as.deadline)}</strong> ${overdue ? '· <span style="color:var(--danger);font-weight:700;">Quá hạn</span>' : ''}</div>
              </div>
              <button class="btn btn-primary btn-sm" data-goto="${esc(as.type)}" type="button">Làm ngay</button>
            </div>`;
        })
        .join('');
    }

    // Mini Leaderboard Top 5
    const top5 = [...st.students].sort((a, b) => b.weeklyPoints - a.weeklyPoints).slice(0, 5);
    $('#homeMiniLeaderboard').innerHTML = top5
      .map(
        (s, idx) => `
        <div class="lb-row ${s.id === cur.id ? 'me' : ''}">
          <div class="lb-rank r${idx + 1}">${idx === 0 ? '🥇' : idx === 1 ? '🥈' : idx === 2 ? '🥉' : idx + 1}</div>
          <div>
            <strong>${esc(s.name)}</strong>
            <div class="muted small">Lớp ${esc(s.className)} · 🔥 ${Store.calcStreak(s.attendanceDates)} ngày</div>
          </div>
          <strong style="color:var(--primary);">${s.weeklyPoints} đ</strong>
        </div>`
      )
      .join('');
  }

  // ==================== 2. LÝ THUYẾT ====================
  function renderTheory() {
    $$('#theoryGradeTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.grade === ui.theoryGrade));

    const q = stripAccents(ui.theorySearch);
    const filtered = THEORY.filter((l) => {
      const matchGrade = l.grade === ui.theoryGrade;
      if (!matchGrade) return false;
      if (!q) return true;
      return stripAccents(l.title + ' ' + l.topic + ' ' + l.keywords.join(' ')).includes(q);
    });

    if (filtered.length && !filtered.some((l) => l.id === ui.activeLessonId)) {
      ui.activeLessonId = filtered[0].id;
      ui.activeVideoStep = 0;
    }

    const listEl = $('#theoryLessonList');
    if (!filtered.length) {
      listEl.innerHTML = '<p class="muted small">Không tìm thấy chuyên đề phù hợp.</p>';
    } else {
      listEl.innerHTML = filtered
        .map(
          (l) => `
          <button class="lesson-item ${l.id === ui.activeLessonId ? 'active' : ''}" data-lesson="${esc(l.id)}" type="button">
            <strong>${esc(l.title)}</strong>
            <small>${esc(l.topic)} · 🎬 ${esc(l.duration)}</small>
          </button>`
        )
        .join('');
    }

    const lesson = THEORY.find((l) => l.id === ui.activeLessonId) || filtered[0];
    const detailEl = $('#theoryDetail');
    if (!lesson) {
      detailEl.innerHTML = '<p class="muted">Chọn một bài lý thuyết ở cột bên trái để bắt đầu học.</p>';
      return;
    }

    const st = Store.getState();
    const hlSet = new Set(st.highlights[lesson.id] || []);
    const noteText = st.notes[lesson.id] || '';
    let bulletCounter = 0;

    const sectionsHtml = lesson.sections
      .map((sec) => {
        const itemsHtml = sec.bullets
          .map((b) => {
            const idx = bulletCounter++;
            const isHl = hlSet.has(idx);
            return `<div class="theory-bullet ${ui.highlightMode ? 'clickable-hl' : ''} ${isHl ? 'is-highlighted' : ''}" data-bidx="${idx}">${esc(b)}</div>`;
          })
          .join('');
        return `<div class="theory-section-block"><h3>${esc(sec.heading)}</h3>${itemsHtml}</div>`;
      })
      .join('');

    const mmHtml = `
      <div class="mindmap-box">
        <div class="card-head" style="margin-bottom:10px;">
          <h4>🧠 Sơ đồ tư duy (Mindmap)</h4>
          <span class="pill-soft">Trực quan hóa ý chính</span>
        </div>
        <div class="mindmap-tree">
          <div class="mm-root">${esc(lesson.mindmap.root)}</div>
          <div class="mm-branches">
            ${lesson.mindmap.branches
              .map(
                (br) => `
                <div class="mm-branch">
                  <div class="mm-node-title">${esc(br.title)}</div>
                  <div class="mm-leaves">
                    ${br.leaves.map((lv) => `<span class="mm-leaf">${esc(lv)}</span>`).join('')}
                  </div>
                </div>`
              )
              .join('')}
          </div>
        </div>
      </div>`;

    const activeStep = lesson.videoSteps[ui.activeVideoStep] || lesson.videoSteps[0];
    const videoHtml = `
      <div class="mini-video-box">
        <div class="mini-video-head">
          <div>
            <strong>🎬 Bài giảng tóm tắt ngắn (${esc(lesson.duration)})</strong>
            <div class="small" style="color:#94a3b8;">Chọn từng phân đoạn để ôn nhanh kiến thức trọng tâm</div>
          </div>
          <span class="pill-soft" style="background:rgba(253,230,138,0.18);color:#fde68a;">Micro-learning 3–5 phút</span>
        </div>
        <div class="video-timeline">
          ${lesson.videoSteps
            .map(
              (vs, i) => `
              <div class="v-step ${i === ui.activeVideoStep ? 'active' : ''}" data-vstep="${i}">
                <span>⏱ ${esc(vs.time)}</span>
                <strong>${esc(vs.title)}</strong>
              </div>`
            )
            .join('')}
        </div>
        <div class="video-script-preview">
          <strong>▶ Đang phát mục "${esc(activeStep.title)}":</strong> ${esc(activeStep.script)}
        </div>
      </div>`;

    detailEl.innerHTML = `
      <div class="lesson-top-bar">
        <div>
          <span class="pill-soft">Địa lí ${esc(lesson.grade)} · ${esc(lesson.topic)}</span>
          <h2>${esc(lesson.title)}</h2>
          <p class="muted" style="margin:0;">${esc(lesson.summary)}</p>
        </div>
        <button class="btn btn-amber" id="practiceNowBtn" data-topic="${esc(lesson.topic)}" data-grade="${esc(lesson.grade)}" type="button">
          ⚡ Luyện tập ngay →
        </button>
      </div>

      <div class="lesson-tools">
        <button class="btn ${ui.highlightMode ? 'btn-amber' : 'btn-outline'} btn-sm" id="toggleHighlightBtn" type="button">
          🖍️ ${ui.highlightMode ? 'Đang bật chế độ Highlight (bấm vào ý để tô vàng)' : 'Bật Highlight ghi chú'}
        </button>
        <button class="btn btn-outline btn-sm" id="clearHighlightsBtn" type="button">Xóa Highlight bài này</button>
      </div>

      ${ui.highlightMode ? '<div class="highlight-active-banner">💡 Chế độ <strong>Highlight</strong> đang bật: Bấm trực tiếp vào bất kỳ dòng kiến thức nào bên dưới để đánh dấu vàng (tự động lưu).</div>' : ''}

      <div class="theory-section-block">
        <h3>✨ Từ khóa vàng</h3>
        <div class="golden-keywords">
          ${lesson.keywords.map((kw) => `<span class="keyword-chip">★ ${esc(kw)}</span>`).join('')}
        </div>
      </div>

      ${sectionsHtml}

      <div class="memory-tip-box">
        <h4>💡 Mẹo nhớ nhanh</h4>
        <p style="margin:0;">${esc(lesson.memoryTip)}</p>
      </div>

      ${mmHtml}
      ${videoHtml}

      <div class="notes-box">
        <h4>📝 Ghi chú cá nhân của em cho bài này</h4>
        <textarea id="lessonNoteInput" class="notes-textarea" placeholder="Ghi lại công thức, bẫy đề thi hoặc thắc mắc cần hỏi cô...">${esc(noteText)}</textarea>
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
          <button class="btn btn-primary btn-sm" id="saveLessonNoteBtn" type="button">💾 Lưu ghi chú</button>
          <button class="btn btn-amber btn-sm" id="practiceNowBtnBottom" data-topic="${esc(lesson.topic)}" data-grade="${esc(lesson.grade)}" type="button">⚡ Luyện bộ câu hỏi bài này →</button>
        </div>
      </div>
    `;

    // Bind theory detail events
    $$('[data-lesson]', listEl).forEach((btn) =>
      btn.addEventListener('click', () => {
        ui.activeLessonId = btn.dataset.lesson;
        ui.activeVideoStep = 0;
        renderTheory();
      })
    );

    $('#toggleHighlightBtn').addEventListener('click', () => {
      ui.highlightMode = !ui.highlightMode;
      renderTheory();
    });

    $('#clearHighlightsBtn').addEventListener('click', () => {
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

    $$('[data-vstep]', detailEl).forEach((el) => {
      el.addEventListener('click', () => {
        ui.activeVideoStep = Number(el.dataset.vstep);
        renderTheory();
      });
    });

    $('#saveLessonNoteBtn').addEventListener('click', () => {
      st.notes[lesson.id] = $('#lessonNoteInput').value;
      Store.save();
      toast('Đã lưu ghi chú cá nhân!', 'success');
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
    $('#practiceNowBtn').addEventListener('click', (e) => goPractice(e.currentTarget));
    $('#practiceNowBtnBottom').addEventListener('click', (e) => goPractice(e.currentTarget));
  }

  // ==================== 3. TRẮC NGHIỆM & THI THỬ TN THPT ====================
  function populateMcqTopics() {
    const grade = $('#mcqGradeFilter').value;
    const topics = new Set();
    MCQ.forEach((q) => {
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
  }

  function startMcqSession(fullMock) {
    stopMcqTimer();
    ui.isFullMock = Boolean(fullMock || $('#mcqGradeFilter').value === 'mock');
    ui.mcqAnswers = {};
    ui.mockTfAnswers = {};
    ui.mockSaAnswers = {};
    ui.mcqSubmitted = false;
    ui.mcqStartTime = Date.now();

    if (ui.isFullMock) {
      ui.mcqMode = 'exam';
      updateMcqModeBtns();
      ui.mcqList = MCQ.slice(0, 12); // Phần I: 12 câu TN (3.0đ trong mini-mock quy đổi thang 10)
      ui.mcqTimeLeft = 25 * 60; // 25 phút cho đề thi thử rút gọn chuẩn 3 phần
      ui.mcqTimerId = setInterval(() => {
        ui.mcqTimeLeft--;
        const tEl = $('#examTimerLabel');
        if (tEl) tEl.textContent = formatTime(Math.max(0, ui.mcqTimeLeft));
        if (ui.mcqTimeLeft <= 0) {
          submitMcqExam();
        }
      }, 1000);
    } else {
      const grade = $('#mcqGradeFilter').value;
      const topic = $('#mcqTopicFilter').value;
      const level = $('#mcqLevelFilter').value;
      ui.mcqList = MCQ.filter((q) => {
        if (grade !== 'all' && q.grade !== grade) return false;
        if (topic !== 'all' && q.topic !== topic) return false;
        if (level !== 'all' && q.level !== level) return false;
        return true;
      });
      if (ui.mcqMode === 'exam' && ui.mcqList.length) {
        ui.mcqTimeLeft = Math.max(5, ui.mcqList.length) * 60;
        ui.mcqTimerId = setInterval(() => {
          ui.mcqTimeLeft--;
          const tEl = $('#examTimerLabel');
          if (tEl) tEl.textContent = formatTime(Math.max(0, ui.mcqTimeLeft));
          if (ui.mcqTimeLeft <= 0) submitMcqExam();
        }, 1000);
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

  function submitMcqExam() {
    if (ui.mcqSubmitted) return;
    stopMcqTimer();
    ui.mcqSubmitted = true;
    const elapsedSec = Math.max(5, Math.round((Date.now() - ui.mcqStartTime) / 1000));

    let correctMcq = 0;
    ui.mcqList.forEach((q) => {
      const ok = ui.mcqAnswers[q.id] === q.answer;
      if (ok) correctMcq++;
      recordTopicStat(q.topic, ok);
    });

    let scoreOn10 = 0;
    if (ui.isFullMock) {
      // Ma trận quy đổi thang 10: Phần I (12 câu × 0.25 = 3.0đ), Phần II (4 câu × 1.0 = 4.0đ), Phần III (6 câu × 0.5 = 3.0đ)
      const part1 = correctMcq * 0.25;
      let part2 = 0;
      TF.forEach((q) => {
        const ansObj = ui.mockTfAnswers[q.id] || {};
        let c = 0;
        q.statements.forEach((s) => {
          if (ansObj[s.key] === s.answer) c++;
        });
        part2 += tfScoreForCount(c);
      });
      let part3 = 0;
      SA.forEach((q) => {
        if (checkShortAnswer(q, ui.mockSaAnswers[q.id] || '')) part3 += 0.5;
      });
      scoreOn10 = Number((part1 + part2 + part3).toFixed(2));
    } else {
      scoreOn10 = ui.mcqList.length ? Number(((correctMcq / ui.mcqList.length) * 10).toFixed(2)) : 0;
    }

    const res = Store.recordPracticeResult(scoreOn10, elapsedSec, 'trac-nghiem');
    toast(`Đã chấm bài: ${scoreOn10}/10 điểm (+${res.earned}đ BXH${res.completedOnTime ? ', +2đ hoàn thành đúng hạn!' : ''})`, 'success');
    renderHeader();
    renderMcqWorkspace(scoreOn10, elapsedSec);
    renderMcqAnalytics();
  }

  function renderMcqWorkspace(finalScore = null, elapsedSec = 0) {
    const ws = $('#mcqWorkspace');
    if (!ui.mcqList.length) {
      ws.innerHTML = `
        <div class="card" style="text-align:center;padding:34px;">
          <h3>Chưa chọn bộ câu hỏi hoặc không có câu khớp bộ lọc</h3>
          <p class="muted">Chọn khối lớp, chuyên đề, mức độ ở phía trên rồi nhấn <strong>"Bắt đầu làm bài"</strong> hoặc thử <strong>Đề thi thử TN THPT trọn bộ</strong>.</p>
        </div>`;
      return;
    }

    const letters = ['A', 'B', 'C', 'D'];
    let html = '';

    if (ui.mcqMode === 'exam' && !ui.mcqSubmitted) {
      html += `
        <div class="exam-bar">
          <div>
            <strong>${ui.isFullMock ? '🎯 ĐỀ THI THỬ TN THPT (3 PHẦN CHUẨN MA TRẬN BỘ GD)' : '⏱ CHẾ ĐỘ THI THỬ TRẮC NGHIỆM'}</strong>
            <div class="small" style="opacity:0.8;">${ui.isFullMock ? 'Phần I: 12 câu TN (3.0đ) · Phần II: 4 câu Đúng/Sai (4.0đ) · Phần III: 6 câu Trả lời ngắn (3.0đ)' : `Số câu: ${ui.mcqList.length} câu`}</div>
          </div>
          <div style="display:flex;align-items:center;gap:10px;">
            <span class="timer-pill" id="examTimerLabel">${formatTime(ui.mcqTimeLeft)}</span>
            <button class="btn btn-amber btn-sm" id="submitExamBtn" type="button">✔ Nộp bài &amp; Chấm điểm</button>
          </div>
        </div>`;
    }

    if (ui.mcqSubmitted && finalScore !== null) {
      const correctCount = ui.mcqList.filter((q) => ui.mcqAnswers[q.id] === q.answer).length;
      html += `
        <div class="score-summary-card">
          <div>
            <div class="small" style="opacity:0.85;">KẾT QUẢ CHẤM TỰ ĐỘNG</div>
            <div class="score-big">${finalScore} / 10 điểm</div>
            <div class="small">Trắc nghiệm đúng ${correctCount}/${ui.mcqList.length} câu · Thời gian: ${formatTime(elapsedSec)}</div>
          </div>
          <button class="btn btn-amber" id="retryMcqBtn" type="button">↺ Làm lại đề này</button>
        </div>`;
    }

    if (ui.isFullMock) {
      html += '<h3 style="margin:14px 0 10px;">PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (3,0 điểm)</h3>';
    }

    html += ui.mcqList
      .map((q, idx) => {
        const chosen = ui.mcqAnswers[q.id];
        const showFeedback = (ui.mcqMode === 'practice' && chosen !== undefined) || ui.mcqSubmitted;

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
              <button class="option-btn ${cls}" data-qid="${esc(q.id)}" data-oi="${oi}" ${showFeedback && ui.mcqMode === 'practice' ? 'disabled' : ''} type="button">
                <span class="opt-letter">${letters[oi]}</span>
                <span>${esc(opt)}</span>
              </button>`;
          })
          .join('');

        return `
          <div class="question-card">
            <div class="q-meta">
              <div class="q-badges">
                <span class="pill-soft">Câu ${idx + 1} · Địa ${esc(q.grade)}</span>
                <span class="pill-soft ${levelClass(q.level)}">${esc(q.level)}</span>
                <span class="pill-soft" style="background:#f1f5f9;color:#475569;">${esc(q.topic)}</span>
              </div>
              <button class="text-btn goto-lesson-btn" data-lesson-jump="${esc(q.lessonId)}" type="button">📘 Xem lý thuyết liên quan</button>
            </div>
            <p class="q-stem">${esc(q.stem)}</p>
            <div class="options-grid">${optsHtml}</div>
            ${
              showFeedback
                ? `<div class="explanation-box">
                    <strong>${chosen === q.answer ? '✅ Chính xác!' : `❌ Đáp án đúng: ${letters[q.answer]}.`}</strong> ${esc(q.explanation)}
                  </div>`
                : ''
            }
          </div>`;
      })
      .join('');

    // If full mock exam, also embed Part II (True/False) and Part III (Short Answer)
    if (ui.isFullMock) {
      html += '<h3 style="margin:22px 0 10px;">PHẦN II. Câu trắc nghiệm Đúng / Sai (4,0 điểm — chuẩn thang 0.1 / 0.25 / 0.5 / 1.0)</h3>';
      html += TF.map((q, idx) => {
        const ansObj = ui.mockTfAnswers[q.id] || {};
        let correctC = 0;
        const rows = q.statements
          .map((s) => {
            const val = ansObj[s.key];
            if (ui.mcqSubmitted && val === s.answer) correctC++;
            const rowCls = ui.mcqSubmitted ? (val === s.answer ? 'res-correct' : 'res-wrong') : '';
            return `
              <div class="tf-statement-row ${rowCls}">
                <div>
                  <strong>${s.key})</strong> ${esc(s.text)}
                  ${ui.mcqSubmitted ? `<div class="small muted" style="margin-top:4px;">→ ${esc(s.explain)}</div>` : ''}
                </div>
                <div class="tf-toggle-group">
                  <button class="tf-toggle ${val === true ? 'active-true' : ''}" data-mock-tf="${esc(q.id)}" data-key="${s.key}" data-val="true" ${ui.mcqSubmitted ? 'disabled' : ''} type="button">Đúng</button>
                  <button class="tf-toggle ${val === false ? 'active-false' : ''}" data-mock-tf="${esc(q.id)}" data-key="${s.key}" data-val="false" ${ui.mcqSubmitted ? 'disabled' : ''} type="button">Sai</button>
                </div>
              </div>`;
          })
          .join('');
        return `
          <div class="question-card">
            <div class="q-meta">
              <span class="pill-soft">Câu II.${idx + 1} · Địa ${esc(q.grade)}</span>
              ${ui.mcqSubmitted ? `<span class="pill-soft pill-level-vd">Đạt ${tfScoreForCount(correctC).toFixed(2)}đ (${correctC}/4 ý)</span>` : ''}
            </div>
            <p class="q-stem">${esc(q.title)}</p>
            <div class="tf-context">${esc(q.context)}</div>
            ${rows}
          </div>`;
      }).join('');

      html += '<h3 style="margin:22px 0 10px;">PHẦN III. Câu trắc nghiệm trả lời ngắn (3,0 điểm — 0,5đ/câu)</h3>';
      html += SA.map((q, idx) => {
        const val = ui.mockSaAnswers[q.id] || '';
        const ok = ui.mcqSubmitted && checkShortAnswer(q, val);
        return `
          <div class="question-card">
            <div class="q-meta">
              <span class="pill-soft">Câu III.${idx + 1} · ${esc(q.category)}</span>
              ${ui.mcqSubmitted ? `<span class="pill-soft ${ok ? 'pill-level-nb' : 'pill-danger'}">${ok ? '✅ +0.5đ' : '❌ 0đ'}</span>` : ''}
            </div>
            <p class="q-stem">${esc(q.stem)}</p>
            <input type="text" class="text-input sa-answer-input" data-mock-sa="${esc(q.id)}" value="${esc(val)}" placeholder="${esc(q.placeholder)}" ${ui.mcqSubmitted ? 'disabled' : ''} />
            ${
              ui.mcqSubmitted
                ? `<div class="sa-steps-box"><strong>Đáp án chuẩn: ${esc(q.numericAnswer !== null ? q.numericAnswer + (q.unit ? ' ' + q.unit : '') : q.acceptedText[0])}</strong><ol>${q.steps.map((st) => `<li>${esc(st)}</li>`).join('')}</ol></div>`
                : ''
            }
          </div>`;
      }).join('');
    }

    if (ui.mcqMode === 'exam' && !ui.mcqSubmitted) {
      html += `<div style="text-align:center;margin:18px 0;"><button class="btn btn-primary btn-lg" id="submitExamBtnBottom" type="button">✔ Nộp bài &amp; Xem đáp án chi tiết</button></div>`;
    }

    ws.innerHTML = html;

    // Bind options
    $$('.option-btn', ws).forEach((btn) => {
      btn.addEventListener('click', () => {
        if (ui.mcqSubmitted) return;
        const qid = btn.dataset.qid;
        const oi = Number(btn.dataset.oi);
        ui.mcqAnswers[qid] = oi;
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
        const qid = btn.dataset.mockTf;
        if (!ui.mockTfAnswers[qid]) ui.mockTfAnswers[qid] = {};
        ui.mockTfAnswers[qid][btn.dataset.key] = btn.dataset.val === 'true';
        renderMcqWorkspace();
      });
    });

    $$('[data-mock-sa]', ws).forEach((inp) => {
      inp.addEventListener('input', () => {
        ui.mockSaAnswers[inp.dataset.mockSa] = inp.value;
      });
    });

    $$('.goto-lesson-btn', ws).forEach((btn) => {
      btn.addEventListener('click', () => {
        const target = THEORY.find((l) => l.id === btn.dataset.lessonJump);
        if (target) {
          ui.theoryGrade = target.grade;
          ui.activeLessonId = target.id;
          navigate('ly-thuyet');
        }
      });
    });

    const subTop = $('#submitExamBtn');
    const subBot = $('#submitExamBtnBottom');
    if (subTop) subTop.addEventListener('click', submitMcqExam);
    if (subBot) subBot.addEventListener('click', submitMcqExam);
    const retryBtn = $('#retryMcqBtn');
    if (retryBtn) retryBtn.addEventListener('click', () => startMcqSession(ui.isFullMock));
  }

  function renderMcqAnalytics() {
    const stats = Store.getState().topicStats || {};
    const entries = Object.entries(stats);
    const wrap = $('#mcqAnalyticsBody');
    if (!entries.length) {
      wrap.innerHTML = '<p class="muted small">Hãy làm một vài câu trắc nghiệm để hệ thống thống kê tỉ lệ đúng theo chuyên đề và gợi ý ôn tập cho em.</p>';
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
          Hãy mở lại mục <em>Lý thuyết</em> đọc "Mẹo nhớ nhanh" và làm lại chuyên đề này nhé!
        </div>`
      : `<div class="suggest-box" style="background:var(--success-bg);border-color:#86efac;color:#14532d;">
          <strong>🌟 Phong độ rất tốt!</strong> Em đều đạt từ 70% trở lên ở các chuyên đề đã luyện. Hãy thử sức với <em>Đề thi thử TN THPT trọn bộ</em>!
        </div>`;

    wrap.innerHTML = barsHtml + suggestHtml;
  }

  // ==================== 4. ĐÚNG / SAI ====================
  function renderTrueFalse() {
    $$('#tfGradeTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.grade === ui.tfGrade));
    const list = TF.filter((q) => ui.tfGrade === 'all' || q.grade === ui.tfGrade);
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
                      ? `<div class="small" style="margin-top:5px;color:${isCorrect ? '#166534' : '#991b1b'};">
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
          <div class="question-card">
            <div class="q-meta">
              <div class="q-badges">
                <span class="pill-soft">Câu ${idx + 1} · Địa ${esc(q.grade)}</span>
                <span class="pill-soft" style="background:#f1f5f9;color:#475569;">${esc(q.topic)}</span>
              </div>
              <div style="display:flex;align-items:center;gap:8px;">
                ${graded ? `<span class="pill-soft pill-level-vd">Điểm câu này: ${qScore.toFixed(2)}đ (${correctCount}/4 ý đúng)</span>` : ''}
                <button class="btn btn-outline btn-sm" data-tf-grade-one="${esc(q.id)}" type="button">${graded ? '↺ Làm lại câu' : '✔ Chấm câu này'}</button>
              </div>
            </div>
            <p class="q-stem">${esc(q.title)}</p>
            <div class="tf-context">${esc(q.context)}</div>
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
            if (b) toast(`🏅 Mở khóa huy hiệu mới: ${b.name}!`, 'success');
          }
        }
        renderTrueFalse();
      });
    });
  }

  function gradeAllTrueFalse() {
    const list = TF.filter((q) => ui.tfGrade === 'all' || q.grade === ui.tfGrade);
    let totalScore = 0;
    let maxScore = list.length;
    let perfectAny = false;

    list.forEach((q) => {
      ui.tfGraded[q.id] = true;
      const ansObj = ui.tfAnswers[q.id] || {};
      const c = q.statements.filter((s) => ansObj[s.key] === s.answer).length;
      if (c === 4) perfectAny = true;
      totalScore += tfScoreForCount(c);
    });

    const on10 = maxScore ? Number(((totalScore / maxScore) * 10).toFixed(2)) : 0;
    const res = Store.recordPracticeResult(on10, 95, 'dung-sai');
    if (perfectAny) Store.awardBadge('tfmaster');

    const sumEl = $('#tfScoreSummary');
    sumEl.className = 'score-summary-card';
    sumEl.innerHTML = `
      <div>
        <div class="small" style="opacity:0.85;">KẾT QUẢ PHẦN ĐÚNG / SAI</div>
        <div class="score-big">${totalScore.toFixed(2)} / ${maxScore.toFixed(2)} điểm</div>
        <div class="small">Quy đổi thang 10: <strong>${on10}đ</strong> · Đã cộng +${res.earned}đ vào Bảng xếp hạng${res.completedOnTime ? ' (+2đ đúng hạn)' : ''}</div>
      </div>
      <span class="pill-soft" style="background:rgba(255,255,255,0.18);color:#fff;">Áp dụng thang 0.1 · 0.25 · 0.5 · 1.0</span>
    `;
    renderHeader();
    renderTrueFalse();
    toast(`Đã chấm Đúng/Sai: ${totalScore.toFixed(2)}/${maxScore} điểm!`, 'success');
  }

  // ==================== 5. BÀI TẬP TRẢ LỜI NGẮN ====================
  function checkShortAnswer(q, rawInput) {
    const cleaned = String(rawInput || '').trim();
    if (!cleaned) return false;

    // 1. Numeric flexible parser: accepts "12,5", "12.5", "12,5%", "12.5 °C", "303 người/km2"
    if (q.numericAnswer !== null && q.numericAnswer !== undefined) {
      const normalizedNumStr = cleaned
        .replace(/%/g, '')
        .replace(/°c/gi, '')
        .replace(/người\/km2|nguoi\/km2|người\/km²/gi, '')
        .replace(/\s+/g, '')
        .replace(',', '.');
      const numVal = parseFloat(normalizedNumStr);
      if (!Number.isNaN(numVal) && Math.abs(numVal - q.numericAnswer) <= (q.tolerance ?? 0.1)) {
        return true;
      }
    }

    // 2. Text normalization
    const normInput = stripAccents(cleaned).replace(/\s+/g, ' ');
    return (q.acceptedText || []).some((acc) => stripAccents(acc).replace(/\s+/g, ' ') === normInput);
  }

  function renderShortAnswer() {
    $$('#saCategoryTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.cat === ui.saCategory));
    const list = SA.filter((q) => ui.saCategory === 'all' || q.category === ui.saCategory);
    const wrap = $('#saList');

    wrap.innerHTML = list
      .map((q, idx) => {
        const val = ui.saInputs[q.id] || '';
        const graded = Boolean(ui.saGraded[q.id]);
        const isCorrect = graded && checkShortAnswer(q, val);
        const stdAns = q.numericAnswer !== null ? `${String(q.numericAnswer).replace('.', ',')}${q.unit ? ' ' + q.unit : ''}` : q.acceptedText[0];

        return `
          <div class="question-card">
            <div class="q-meta">
              <div class="q-badges">
                <span class="pill-soft">Bài ${idx + 1} · Địa ${esc(q.grade)}</span>
                <span class="pill-soft pill-level-th">${esc(q.category)}</span>
                <span class="pill-soft" style="background:#f1f5f9;color:#475569;">${esc(q.topic)}</span>
              </div>
              ${
                graded
                  ? `<span class="pill-soft ${isCorrect ? 'pill-level-nb' : 'pill-danger'}">${isCorrect ? '✅ Chính xác!' : '❌ Chưa chính xác'}</span>`
                  : ''
              }
            </div>
            <p class="q-stem">${esc(q.stem)}</p>
            <div class="sa-input-row">
              <input type="text" class="text-input sa-answer-input" data-sa-inp="${esc(q.id)}" value="${esc(val)}" placeholder="${esc(q.placeholder)}" />
              ${q.unit ? `<span class="muted small">Đơn vị: <strong>${esc(q.unit)}</strong></span>` : ''}
              <button class="btn btn-primary btn-sm" data-sa-check="${esc(q.id)}" type="button">Kiểm tra &amp; Xem giải</button>
            </div>
            ${
              graded
                ? `<div class="sa-steps-box" style="border-color:${isCorrect ? '#86efac' : '#fca5a5'};background:${isCorrect ? '#f0fdf4' : '#fef2f2'};">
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
        ui.saInputs[inp.dataset.saInp] = inp.value;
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
    const list = SA.filter((q) => ui.saCategory === 'all' || q.category === ui.saCategory);
    let right = 0;
    list.forEach((q) => {
      ui.saGraded[q.id] = true;
      if (checkShortAnswer(q, ui.saInputs[q.id] || '')) right++;
    });
    const on10 = list.length ? Number(((right / list.length) * 10).toFixed(2)) : 0;
    const res = Store.recordPracticeResult(on10, 110, 'tra-loi-ngan');
    const sumEl = $('#saScoreSummary');
    sumEl.className = 'score-summary-card';
    sumEl.innerHTML = `
      <div>
        <div class="small" style="opacity:0.85;">KẾT QUẢ BÀI TẬP TRẢ LỜI NGẮN</div>
        <div class="score-big">${right} / ${list.length} câu đúng (${on10} đ)</div>
        <div class="small">Đã cộng +${res.earned}đ vào Bảng xếp hạng${res.completedOnTime ? ' (+2đ hoàn thành bài đúng hạn!)' : ''}</div>
      </div>
      <span class="pill-soft" style="background:rgba(255,255,255,0.18);color:#fff;">Đã mở hướng dẫn giải từng bước</span>
    `;
    renderHeader();
    renderShortAnswer();
    toast(`Đúng ${right}/${list.length} câu Trả lời ngắn!`, 'success');
  }

  // ==================== 6. KHO HÌNH ẢNH (ATLAT SỐ HÓA & BIỂU ĐỒ) ====================
  function buildAtlasSvg(page, compact = false) {
    const p = page.palette;
    const hotspotsSvg = compact
      ? ''
      : page.hotspots
          .map(
            (h, i) => `
            <g class="hotspot-pin" data-hotspot="${esc(h.id)}">
              <circle class="hotspot-pulse" cx="${h.x}" cy="${h.y}" r="11" fill="${h.color}" opacity="0.35"/>
              <circle cx="${h.x}" cy="${h.y}" r="8" fill="${h.color}" stroke="#ffffff" stroke-width="2.5"/>
              <text x="${h.x}" y="${h.y + 3.5}" text-anchor="middle" font-size="9" font-weight="800" fill="#fff">${i + 1}</text>
              <rect x="${h.x + 11}" y="${h.y - 10}" width="${Math.max(82, h.label.length * 6.2)}" height="20" rx="6" fill="rgba(15,23,42,0.82)"/>
              <text x="${h.x + 17}" y="${h.y + 3.5}" font-size="10.5" font-weight="600" fill="#ffffff">${esc(h.label)}</text>
            </g>`
          )
          .join('');

    const legendSvg = compact
      ? ''
      : `
        <g transform="translate(16, 486)">
          <rect width="206" height="${28 + page.legend.length * 22}" rx="10" fill="rgba(255,255,255,0.92)" stroke="#cbd5e1"/>
          <text x="12" y="19" font-size="11" font-weight="800" fill="#0f172a">CHÚ GIẢI · ${esc(page.pageNo)}</text>
          ${page.legend
            .map(
              (lg, i) => `
              <rect x="12" y="${28 + i * 21}" width="14" height="12" rx="3" fill="${lg.color}" stroke="#64748b" stroke-width="0.6"/>
              <text x="32" y="${38 + i * 21}" font-size="10" fill="#334155">${esc(lg.label)}</text>`
            )
            .join('')}
        </g>`;

    return `
      <svg viewBox="0 0 560 640" xmlns="http://www.w3.org/2000/svg">
        <!-- Lưới kinh vĩ tuyến -->
        <g stroke="#0284c7" stroke-opacity="0.16" stroke-width="1" stroke-dasharray="4,4">
          <line x1="0" y1="120" x2="560" y2="120"/>
          <line x1="0" y1="260" x2="560" y2="260"/>
          <line x1="0" y1="400" x2="560" y2="400"/>
          <line x1="0" y1="540" x2="560" y2="540"/>
          <line x1="160" y1="0" x2="160" y2="640"/>
          <line x1="300" y1="0" x2="300" y2="640"/>
          <line x1="440" y1="0" x2="440" y2="640"/>
        </g>

        <text x="415" y="180" font-size="18" font-weight="800" fill="#0369a1" opacity="0.45" letter-spacing="4">BIỂN ĐÔNG</text>

        <!-- Các vùng lãnh thổ đất liền -->
        <g stroke="#1e293b" stroke-width="1.2" stroke-linejoin="round">
          <path d="${VN.regions.tdmnbb}" fill="${p.tdmnbb}"/>
          <path d="${VN.regions.dbsh}" fill="${p.dbsh}"/>
          <path d="${VN.regions.btb}" fill="${p.btb}"/>
          <path d="${VN.regions.dhntb}" fill="${p.dhntb}"/>
          <path d="${VN.regions.taynguyen}" fill="${p.taynguyen}"/>
          <path d="${VN.regions.dnb}" fill="${p.dnb}"/>
          <path d="${VN.regions.dbscl}" fill="${p.dbscl}"/>
        </g>
        <path d="${VN.mainland}" fill="none" stroke="#0f172a" stroke-width="2.2" stroke-linejoin="round"/>

        <!-- Quần đảo Hoàng Sa & Trường Sa -->
        <g>
          <circle cx="${VN.hoangsa.cx}" cy="${VN.hoangsa.cy}" r="18" fill="none" stroke="#0369a1" stroke-dasharray="3,3"/>
          <circle cx="${VN.hoangsa.cx - 4}" cy="${VN.hoangsa.cy - 2}" r="2.5" fill="#dc2626"/>
          <circle cx="${VN.hoangsa.cx + 5}" cy="${VN.hoangsa.cy + 3}" r="2" fill="#dc2626"/>
          <text x="${VN.hoangsa.cx}" y="${VN.hoangsa.cy + 32}" text-anchor="middle" font-size="10" font-weight="700" fill="#0c4a6e">QĐ. Hoàng Sa</text>
          <text x="${VN.hoangsa.cx}" y="${VN.hoangsa.cy + 43}" text-anchor="middle" font-size="9" fill="#0369a1">(TP. Đà Nẵng)</text>

          <circle cx="${VN.truongsa.cx}" cy="${VN.truongsa.cy}" r="22" fill="none" stroke="#0369a1" stroke-dasharray="3,3"/>
          <circle cx="${VN.truongsa.cx - 5}" cy="${VN.truongsa.cy - 4}" r="2.5" fill="#dc2626"/>
          <circle cx="${VN.truongsa.cx + 6}" cy="${VN.truongsa.cy + 2}" r="2.5" fill="#dc2626"/>
          <circle cx="${VN.truongsa.cx - 1}" cy="${VN.truongsa.cy + 7}" r="2" fill="#dc2626"/>
          <text x="${VN.truongsa.cx}" y="${VN.truongsa.cy + 36}" text-anchor="middle" font-size="10" font-weight="700" fill="#0c4a6e">QĐ. Trường Sa</text>
          <text x="${VN.truongsa.cx}" y="${VN.truongsa.cy + 47}" text-anchor="middle" font-size="9" fill="#0369a1">(Tỉnh Khánh Hòa)</text>
        </g>

        ${page.extraSvg || ''}
        ${hotspotsSvg}
        ${legendSvg}

        <!-- Kim chỉ Bắc -->
        ${
          compact
            ? ''
            : `<g transform="translate(510, 44)">
                <circle cx="0" cy="0" r="18" fill="rgba(255,255,255,0.86)" stroke="#94a3b8"/>
                <polygon points="0,-13 5,4 0,0 -5,4" fill="#dc2626"/>
                <text x="0" y="13" text-anchor="middle" font-size="9" font-weight="800" fill="#0f172a">B</text>
              </g>`
        }
      </svg>`;
  }

  function applyAtlasTransform() {
    const canvas = $('#atlasCanvas');
    canvas.style.transform = `translate(${ui.atlasPanX}px, ${ui.atlasPanY}px) scale(${ui.atlasZoom})`;
    $('#atlasZoomLabel').textContent = Math.round(ui.atlasZoom * 100) + '%';
  }

  function renderAtlas() {
    const q = stripAccents(ui.atlasSearch);
    const pages = ATLAS.filter((p) => !q || stripAccents(p.pageNo + ' ' + p.title + ' ' + p.subtitle).includes(q));
    if (pages.length && !pages.some((p) => p.id === ui.activeAtlasId)) {
      ui.activeAtlasId = pages[0].id;
    }

    const listEl = $('#atlasPageList');
    listEl.innerHTML = pages
      .map(
        (p) => `
        <button class="lesson-item ${p.id === ui.activeAtlasId ? 'active' : ''}" data-atlas-id="${esc(p.id)}" type="button">
          <strong>${esc(p.pageNo)}: ${esc(p.title)}</strong>
          <small>${esc(p.hotspots.length)} điểm Hotspot tương tác</small>
        </button>`
      )
      .join('');

    const curPage = ATLAS.find((p) => p.id === ui.activeAtlasId) || ATLAS[0];
    $('#atlasCurrentTitle').textContent = `${curPage.pageNo}: ${curPage.title}`;
    $('#atlasCurrentSub').textContent = curPage.subtitle;
    $('#atlasCanvas').innerHTML = buildAtlasSvg(curPage, false);
    applyAtlasTransform();

    $$('[data-atlas-id]', listEl).forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.activeAtlasId = btn.dataset.atlasId;
        ui.atlasZoom = 1;
        ui.atlasPanX = 0;
        ui.atlasPanY = 0;
        $('#atlasHotspotCard').innerHTML = '<p class="muted">👆 Bấm vào một điểm Hotspot đánh số trên bản đồ để xem chú giải hoặc trả lời câu hỏi đọc Atlat.</p>';
        renderAtlas();
      });
    });

    $$('.hotspot-pin', $('#atlasCanvas')).forEach((pin) => {
      pin.addEventListener('click', (e) => {
        e.stopPropagation();
        const hs = curPage.hotspots.find((h) => h.id === pin.dataset.hotspot);
        if (!hs) return;
        renderHotspotDetail(hs);
      });
    });
  }

  function renderHotspotDetail(hs) {
    const box = $('#atlasHotspotCard');
    if (!ui.atlasQuizMode) {
      box.innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:6px;">
          <strong style="font-size:1rem;color:var(--primary-dark);">📍 ${esc(hs.label)}</strong>
          <button class="btn btn-amber btn-sm" id="tryHotspotQuizBtn" type="button">🎯 Làm câu hỏi điểm này</button>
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
      <div style="margin-bottom:10px;">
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

  // Interactive SVG Charts (Bar, Line, Pie, Area) with Hover Tooltip
  function showChartTooltip(e, html) {
    const tip = $('#chartTooltip');
    tip.innerHTML = html;
    tip.classList.remove('hidden');
    const x = Math.min(window.innerWidth - 250, e.clientX + 14);
    const y = Math.max(12, e.clientY - 46);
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

    if (chart.type === 'bar') {
      const W = 640, H = 340, padL = 54, padB = 64, padT = 26, padR = 20;
      const plotW = W - padL - padR;
      const plotH = H - padT - padB;
      const maxVal = Math.ceil(Math.max(...chart.values) / 5) * 5;
      const stepX = plotW / chart.labels.length;
      const barW = Math.min(54, stepX * 0.58);

      let grid = '';
      for (let g = 0; g <= 5; g++) {
        const v = (maxVal / 5) * g;
        const y = padT + plotH - (v / maxVal) * plotH;
        grid += `<line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="#e2e8f0" stroke-dasharray="3,3"/>
                 <text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="11" fill="#64748b">${v}</text>`;
      }

      const bars = chart.labels
        .map((lb, i) => {
          const val = chart.values[i];
          const bh = (val / maxVal) * plotH;
          const x = padL + i * stepX + (stepX - barW) / 2;
          const y = padT + plotH - bh;
          return `
            <g class="chart-hover-target" data-tip="<strong>${esc(lb)}</strong><br/>Sản lượng: <b>${val} ${esc(chart.unit)}</b>">
              <rect x="${x}" y="${y}" width="${barW}" height="${bh}" rx="6" fill="${chart.colors[i % chart.colors.length]}" style="cursor:pointer;"/>
              <text x="${x + barW / 2}" y="${y - 7}" text-anchor="middle" font-size="11.5" font-weight="700" fill="#0f172a">${val}</text>
              <text x="${x + barW / 2}" y="${padT + plotH + 18}" text-anchor="middle" font-size="10.5" fill="#334155">${esc(lb.length > 14 ? lb.slice(0, 13) + '…' : lb)}</text>
            </g>`;
        })
        .join('');

      svg = `<svg viewBox="0 0 ${W} ${H}">${grid}<line x1="${padL}" y1="${padT + plotH}" x2="${W - padR}" y2="${padT + plotH}" stroke="#64748b" stroke-width="1.5"/>${bars}</svg>`;
    } else if (chart.type === 'line') {
      const W = 640, H = 340, padL = 54, padB = 52, padT = 36, padR = 26;
      const plotW = W - padL - padR;
      const plotH = H - padT - padB;
      const minVal = 90, maxVal = 160;
      const xFor = (i) => padL + (i / (chart.labels.length - 1)) * plotW;
      const yFor = (v) => padT + plotH - ((v - minVal) / (maxVal - minVal)) * plotH;

      let grid = '';
      for (let v = 100; v <= 160; v += 15) {
        const y = yFor(v);
        grid += `<line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="#e2e8f0" stroke-dasharray="3,3"/>
                 <text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="11" fill="#64748b">${v}%</text>`;
      }
      const xLabels = chart.labels
        .map((lb, i) => `<text x="${xFor(i)}" y="${padT + plotH + 22}" text-anchor="middle" font-size="11.5" fill="#334155">${esc(lb)}</text>`)
        .join('');

      const lines = chart.series
        .map((s) => {
          const pts = s.data.map((v, i) => `${xFor(i)},${yFor(v)}`).join(' ');
          const dots = s.data
            .map(
              (v, i) => `
              <circle class="chart-hover-target" cx="${xFor(i)}" cy="${yFor(v)}" r="6" fill="${s.color}" stroke="#fff" stroke-width="2" style="cursor:pointer;"
                data-tip="<strong>${esc(s.name)}</strong><br/>Năm ${esc(chart.labels[i])}: <b>${v}%</b>"/>`
            )
            .join('');
          return `<polyline points="${pts}" fill="none" stroke="${s.color}" stroke-width="3.2" stroke-linecap="round" stroke-linejoin="round"/>${dots}`;
        })
        .join('');

      const legend = chart.series
        .map(
          (s, i) => `<rect x="${padL + i * 215}" y="8" width="14" height="10" rx="3" fill="${s.color}"/><text x="${padL + 20 + i * 215}" y="17" font-size="11" font-weight="600" fill="#334155">${esc(s.name)}</text>`
        )
        .join('');

      svg = `<svg viewBox="0 0 ${W} ${H}">${legend}${grid}${xLabels}<line x1="${padL}" y1="${padT + plotH}" x2="${W - padR}" y2="${padT + plotH}" stroke="#64748b" stroke-width="1.5"/>${lines}</svg>`;
    } else if (chart.type === 'pie') {
      const W = 560, H = 330, cx = 190, cy = 165, r = 122;
      let startAngle = -Math.PI / 2;
      const total = chart.slices.reduce((a, b) => a + b.value, 0);

      const wedges = chart.slices
        .map((sl) => {
          const angle = (sl.value / total) * Math.PI * 2;
          const endAngle = startAngle + angle;
          const x1 = cx + r * Math.cos(startAngle);
          const y1 = cy + r * Math.sin(startAngle);
          const x2 = cx + r * Math.cos(endAngle);
          const y2 = cy + r * Math.sin(endAngle);
          const large = angle > Math.PI ? 1 : 0;
          const mid = startAngle + angle / 2;
          const lx = cx + r * 0.64 * Math.cos(mid);
          const ly = cy + r * 0.64 * Math.sin(mid);
          const d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z`;
          startAngle = endAngle;
          return `
            <g class="chart-hover-target" data-tip="<strong>${esc(sl.label)}</strong><br/>Tỉ trọng: <b>${sl.value}%</b>">
              <path d="${d}" fill="${sl.color}" stroke="#ffffff" stroke-width="2.5" style="cursor:pointer;"/>
              <text x="${lx}" y="${ly}" text-anchor="middle" font-size="12" font-weight="800" fill="#ffffff">${sl.value}%</text>
            </g>`;
        })
        .join('');

      const legend = chart.slices
        .map(
          (sl, i) => `
          <rect x="348" y="${84 + i * 36}" width="16" height="16" rx="4" fill="${sl.color}"/>
          <text x="372" y="${97 + i * 36}" font-size="12" font-weight="600" fill="#0f172a">${esc(sl.label)} (${sl.value}%)</text>`
        )
        .join('');

      svg = `<svg viewBox="0 0 ${W} ${H}">${wedges}${legend}</svg>`;
    } else if (chart.type === 'area') {
      const W = 640, H = 340, padL = 52, padB = 48, padT = 38, padR = 20;
      const plotW = W - padL - padR;
      const plotH = H - padT - padB;
      const xFor = (i) => padL + (i / (chart.labels.length - 1)) * plotW;
      const yFor = (v) => padT + plotH - (v / 100) * plotH;

      // Build stacked polygons from bottom to top
      const n = chart.labels.length;
      let lower = new Array(n).fill(0);
      const polys = chart.series
        .map((s) => {
          const upper = lower.map((lv, i) => lv + s.data[i]);
          const topPts = upper.map((v, i) => `${xFor(i)},${yFor(v)}`);
          const botPts = lower.map((v, i) => `${xFor(i)},${yFor(v)}`).reverse();
          const d = `M ${topPts.join(' L ')} L ${botPts.join(' L ')} Z`;

          const markers = s.data
            .map((v, i) => {
              const midY = yFor((lower[i] + upper[i]) / 2);
              return `
                <circle class="chart-hover-target" cx="${xFor(i)}" cy="${midY}" r="5.5" fill="#fff" stroke="${s.color}" stroke-width="2.5" style="cursor:pointer;"
                  data-tip="<strong>${esc(s.name)}</strong><br/>Năm ${esc(chart.labels[i])}: <b>${v}%</b>"/>`;
            })
            .join('');

          lower = upper;
          return `<path d="${d}" fill="${s.color}" fill-opacity="0.78" stroke="#fff" stroke-width="1.5"/>${markers}`;
        })
        .join('');

      const xLabels = chart.labels
        .map((lb, i) => `<text x="${xFor(i)}" y="${padT + plotH + 22}" text-anchor="middle" font-size="11.5" font-weight="600" fill="#334155">${esc(lb)}</text>`)
        .join('');
      const yTicks = [0, 25, 50, 75, 100]
        .map((v) => `<text x="${padL - 8}" y="${yFor(v) + 4}" text-anchor="end" font-size="11" fill="#64748b">${v}%</text>`)
        .join('');
      const legend = chart.series
        .map(
          (s, i) => `<rect x="${padL + i * 195}" y="8" width="14" height="10" rx="3" fill="${s.color}"/><text x="${padL + 20 + i * 195}" y="17" font-size="11" font-weight="600" fill="#334155">${esc(s.name)}</text>`
        )
        .join('');

      svg = `<svg viewBox="0 0 ${W} ${H}">${legend}${yTicks}${polys}${xLabels}</svg>`;
    }

    stage.innerHTML = svg;

    // Bind tooltip hover
    $$('.chart-hover-target', stage).forEach((el) => {
      el.addEventListener('mousemove', (e) => showChartTooltip(e, el.dataset.tip));
      el.addEventListener('mouseleave', hideChartTooltip);
    });

    // Render data table & analysis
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
          <div class="gallery-thumb">${buildAtlasSvg(p, true)}</div>
          <div class="gallery-body">
            <span class="pill-soft" style="align-self:flex-start;">${esc(p.category)} · ${esc(p.pageNo)}</span>
            <h3 style="margin:4px 0 0;font-size:1rem;">${esc(p.title)}</h3>
            <p class="muted small" style="margin:0 0 10px;flex:1;">${esc(p.subtitle)}</p>
            <button class="btn btn-primary btn-sm" data-open-atlas="${esc(p.id)}" type="button">🔍 Phóng to &amp; Thực hành Hotspot</button>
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

  function switchMediaSub(sub) {
    ui.mediaSub = sub;
    $$('#mediaSubTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.sub === sub));
    $$('.media-subview').forEach((v) => v.classList.toggle('active', v.id === 'subview-' + sub));
    if (sub === 'atlas') renderAtlas();
    else if (sub === 'charts') renderInteractiveChart();
    else renderThematicGallery();
  }

  // ==================== 7. HỆ THỐNG HỌC SINH ====================
  function handleCheckIn() {
    const res = Store.checkInToday();
    if (res.already) {
      toast('Hôm nay em đã điểm danh rồi!', 'warn');
      return;
    }
    let msg = `✅ Điểm danh thành công! +1 điểm chuyên cần (Chuỗi ${res.streak} ngày)`;
    if (res.bonus7) msg = `🎉 CHÚC MỪNG CHUỖI ${res.streak} NGÀY LIÊN TIẾP! Nhận +1đ điểm danh + 5đ thưởng!`;
    toast(msg, 'success');
    renderHeader();
    renderCurrentView();
  }

  function renderStudentHub() {
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    const today = Store.getToday();
    const checkedToday = cur.attendanceDates.includes(today);
    const streak = Store.calcStreak(cur.attendanceDates);

    // 3.1 Attendance Card
    $('#attendanceCard').innerHTML = `
      <div class="attendance-hero">
        <div>
          <span class="eyebrow">3.1 · ĐIỂM DANH CHUYÊN CẦN</span>
          <h2 style="margin:4px 0 6px;">Xin chào, ${esc(cur.name)} (${esc(cur.className)})</h2>
          <span class="streak-badge">🔥 Chuỗi ${streak} ngày liên tiếp · Tổng ${cur.attendancePoints} điểm chuyên cần</span>
        </div>
        <button class="btn ${checkedToday ? 'btn-outline' : 'btn-primary'} btn-lg" id="studentCheckinBtn" ${checkedToday ? 'disabled' : ''} type="button">
          ${checkedToday ? '✅ Đã điểm danh hôm nay' : '📍 Điểm danh hôm nay (+1đ)'}
        </button>
      </div>
      <div class="point-rules">
        <div class="rule-box"><strong>+1 điểm</strong>Điểm danh đúng hạn mỗi ngày</div>
        <div class="rule-box"><strong>+5 điểm thưởng</strong>Khi đạt chuỗi 7 ngày liên tiếp</div>
        <div class="rule-box"><strong>+2 điểm</strong>Hoàn thành bài tập giao đúng hạn</div>
      </div>
    `;
    const cBtn = $('#studentCheckinBtn');
    if (cBtn && !checkedToday) cBtn.addEventListener('click', handleCheckIn);

    // Dynamic Badges Card
    $('#studentBadgesCard').innerHTML = `
      <div class="card-head">
        <h3>🏅 Bộ sưu tập Huy hiệu động</h3>
        <span class="pill-soft">${cur.badges.length}/${Store.BADGE_CATALOG.length} đã mở</span>
      </div>
      <div class="badges-grid">
        ${Store.BADGE_CATALOG.map((b) => {
          const owned = cur.badges.includes(b.id);
          return `<div class="dynamic-badge ${owned ? b.style : 'locked'}" title="${esc(b.desc)}">${b.icon} ${esc(b.name)}</div>`;
        }).join('')}
      </div>
      <p class="muted small" style="margin:12px 0 0;">Di chuột vào từng huy hiệu để xem điều kiện mở khóa. Huy hiệu sẽ hiển thị cùng tên em trên Bảng xếp hạng!</p>
    `;

    // Attendance History Calendar (last 28 days)
    const dateSet = new Set(cur.attendanceDates);
    const cells = [];
    for (let i = 27; i >= 0; i--) {
      const iso = Store.isoDateOffset(-i);
      const dayNum = iso.slice(8);
      const monNum = iso.slice(5, 7);
      const checked = dateSet.has(iso);
      cells.push(`
        <div class="cal-day ${checked ? 'checked' : ''} ${i === 0 ? 'today' : ''}" title="${formatDateVN(iso)} — ${checked ? 'Đã điểm danh' : 'Chưa điểm danh'}">
          <span>${dayNum}/${monNum}</span>
          <span>${checked ? '✓' : '·'}</span>
        </div>`);
    }
    $('#attendanceCalendarCard').innerHTML = `
      <div class="card-head">
        <h3>📅 Lịch sử điểm danh 28 ngày gần nhất</h3>
        <span class="muted small">Đã điểm danh ${cur.attendanceDates.length} ngày</span>
      </div>
      <div class="calendar-grid">${cells.join('')}</div>
    `;

    // 3.2 Leaderboard
    renderLeaderboard();

    // 3.3 Unfinished Assignments
    const pending = Store.getPendingAssignmentsFor(cur);
    $('#pendingCountPill').textContent = `${pending.length} bài chưa làm`;
    const uWrap = $('#studentUnfinishedList');
    if (!pending.length) {
      uWrap.innerHTML = '<p class="muted">🎉 Em đã hoàn thành toàn bộ bài tập giáo viên giao!</p>';
    } else {
      uWrap.innerHTML = pending
        .map((as) => {
          const overdue = as.deadline < today;
          return `
            <div class="pending-item ${overdue ? 'overdue' : ''}">
              <div>
                <strong>${esc(as.title)}</strong>
                <div class="muted small">
                  Dạng: ${typeLabel(as.type)} · Hạn chót: <strong>${formatDateVN(as.deadline)}</strong>
                  ${overdue ? ' · <span style="color:var(--danger);font-weight:700;">Quá hạn</span>' : ' · Nhắc qua ' + esc(as.channels.join(', '))}
                </div>
              </div>
              <button class="btn btn-primary btn-sm" data-goto="${esc(as.type)}" type="button">Làm ngay</button>
            </div>`;
        })
        .join('');
    }
  }

  function renderLeaderboard() {
    $$('#leaderboardTabs .mode-btn').forEach((b) => b.classList.toggle('active', b.dataset.lb === ui.lbTab));
    const st = Store.getState();
    const cur = Store.getCurrentStudent();
    let sorted = [...st.students];
    let desc = '';

    if (ui.lbTab === 'lesson') {
      desc = 'Tiêu chí: Điểm cao nhất + thời gian hoàn thành nhanh nhất sau mỗi bài luyện.';
      sorted.sort((a, b) => b.bestLessonScore - a.bestLessonScore || a.bestLessonTimeSec - b.bestLessonTimeSec);
    } else if (ui.lbTab === 'week') {
      desc = 'Tiêu chí: Tổng điểm tích lũy từ Thứ 2 → Chủ nhật.';
      sorted.sort((a, b) => b.weeklyPoints - a.weeklyPoints);
    } else {
      desc = 'Tiêu chí: Tổng điểm tháng + số bài hoàn thành + chuỗi chuyên cần.';
      sorted.sort(
        (a, b) =>
          b.monthlyPoints + b.completedCount * 5 + Store.calcStreak(b.attendanceDates) * 2 -
          (a.monthlyPoints + a.completedCount * 5 + Store.calcStreak(a.attendanceDates) * 2)
      );
    }

    $('#leaderboardDesc').textContent = desc;
    $('#leaderboardTableWrap').innerHTML = sorted
      .slice(0, 10)
      .map((s, idx) => {
        const badgeIcons = (s.badges || [])
          .slice(0, 3)
          .map((id) => {
            const b = Store.BADGE_CATALOG.find((x) => x.id === id);
            return b ? `<span title="${esc(b.name)}">${b.icon}</span>` : '';
          })
          .join(' ');
        const metric =
          ui.lbTab === 'lesson'
            ? `<strong>${s.bestLessonScore}đ</strong> <span class="muted small">(${formatTime(s.bestLessonTimeSec)})</span>`
            : ui.lbTab === 'week'
            ? `<strong>${s.weeklyPoints} đ</strong>`
            : `<strong>${s.monthlyPoints} đ</strong> <span class="muted small">· ${s.completedCount} bài · 🔥${Store.calcStreak(s.attendanceDates)}</span>`;
        return `
          <div class="lb-row ${s.id === cur.id ? 'me' : ''}">
            <div class="lb-rank r${idx + 1}">${idx === 0 ? '🥇' : idx === 1 ? '🥈' : idx === 2 ? '🥉' : idx + 1}</div>
            <div>
              <strong>${esc(s.name)}</strong> ${badgeIcons}
              <div class="muted small">Lớp ${esc(s.className)}</div>
            </div>
            <div style="text-align:right;">${metric}</div>
          </div>`;
      })
      .join('');
  }

  // ==================== 8. HỆ THỐNG GIÁO VIÊN ====================
  function getMissingRows() {
    const st = Store.getState();
    const today = Store.getToday();
    const rows = [];
    st.assignments.forEach((as) => {
      st.students.forEach((s) => {
        const applies = as.className === 'Tất cả' || as.className === s.className;
        if (applies && !as.completedBy.includes(s.id)) {
          rows.push({
            student: s,
            assignment: as,
            overdue: as.deadline < today
          });
        }
      });
    });
    return rows;
  }

  function renderTeacher() {
    const st = Store.getState();
    const today = Store.getToday();
    const checkedTodayCount = st.students.filter((s) => s.attendanceDates.includes(today)).length;
    const missingRows = getMissingRows();

    $('#teacherKpiGrid').innerHTML = `
      <div class="kpi-card"><small>Tổng số học sinh</small><strong>${st.students.length}</strong><span class="muted small">4 lớp đang quản lý</span></div>
      <div class="kpi-card"><small>Điểm danh hôm nay</small><strong>${checkedTodayCount}/${st.students.length}</strong><span class="muted small">${Math.round((checkedTodayCount / Math.max(1, st.students.length)) * 100)}% chuyên cần</span></div>
      <div class="kpi-card"><small>Bài tập đã giao</small><strong>${st.assignments.length}</strong><span class="muted small">Tự động theo dõi tiến độ</span></div>
      <div class="kpi-card"><small>Lượt chưa hoàn thành</small><strong style="color:var(--danger);">${missingRows.length}</strong><span class="muted small">Sẵn sàng gửi nhắc nhở</span></div>
    `;

    $$('#teacherSubTabs .tab-pill').forEach((b) => b.classList.toggle('active', b.dataset.tsub === ui.teacherSub));
    $$('.teacher-subview').forEach((v) => v.classList.toggle('active', v.id === 'tsub-' + ui.teacherSub));

    // Sub 1: Students table
    const q = stripAccents(ui.teacherSearch);
    const filteredStudents = st.students.filter((s) => {
      if (ui.teacherClassFilter !== 'all' && s.className !== ui.teacherClassFilter) return false;
      if (q && !stripAccents(s.name + ' ' + s.className).includes(q)) return false;
      return true;
    });

    $('#teacherStudentsTableWrap').innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>Họ và tên</th>
            <th>Lớp</th>
            <th>Hôm nay</th>
            <th>Chuỗi Streak</th>
            <th>Bài đã làm</th>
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
                  <td><strong>${esc(s.name)}</strong></td>
                  <td><span class="pill-soft">${esc(s.className)}</span></td>
                  <td>${present ? '<span style="color:var(--success);font-weight:700;">✅ Có mặt</span>' : '<span style="color:var(--danger);">⬜ Chưa ĐD</span>'}</td>
                  <td>🔥 ${Store.calcStreak(s.attendanceDates)} ngày (${s.attendancePoints}đ)</td>
                  <td>${s.completedCount} bài</td>
                  <td><strong>${s.avgScore}</strong></td>
                  <td>
                    <button class="text-btn" data-impersonate="${esc(s.id)}" type="button">Xem HS</button>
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

    // Sub 2: Assignments list & progress
    $('#teacherAssignmentsList').innerHTML = st.assignments
      .map((as) => {
        const targets = st.students.filter((s) => as.className === 'Tất cả' || s.className === as.className);
        const done = targets.filter((s) => as.completedBy.includes(s.id)).length;
        const pct = targets.length ? Math.round((done / targets.length) * 100) : 0;
        const overdue = as.deadline < today;
        return `
          <div class="topic-stat-row" style="padding:12px;border:1px solid var(--border);border-radius:11px;margin-bottom:10px;">
            <div class="topic-stat-head">
              <strong>${esc(as.title)}</strong>
              <span class="pill-soft ${overdue ? 'pill-danger' : ''}">${esc(as.className)} · Hạn ${formatDateVN(as.deadline)}</span>
            </div>
            <div class="muted small" style="margin-bottom:6px;">Dạng: ${typeLabel(as.type)} · Nhắc: ${esc(as.channels.join(', '))} · Đã nộp: <strong>${done}/${targets.length} (${pct}%)</strong></div>
            <div class="progress-track"><div class="progress-fill ${pct >= 70 ? 'high' : pct >= 40 ? 'mid' : 'low'}" style="width:${pct}%"></div></div>
          </div>`;
      })
      .join('');

    // Sub 3: Missing submissions table
    const mWrap = $('#teacherMissingTableWrap');
    if (!missingRows.length) {
      mWrap.innerHTML = '<p class="muted">🎉 Tất cả học sinh đã hoàn thành bài tập được giao!</p>';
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
                    <td>${esc(r.student.className)}</td>
                    <td>${esc(r.assignment.title)}</td>
                    <td>${formatDateVN(r.assignment.deadline)}</td>
                    <td>${r.overdue ? '<span class="pill-danger">Quá hạn</span>' : '<span class="pill-soft pill-level-vd">Sắp đến hạn</span>'}</td>
                    <td><button class="btn btn-outline btn-sm" data-preview-remind="${i}" type="button">📩 Gửi / Xem mẫu</button></td>
                  </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>`;

      $$('[data-preview-remind]', mWrap).forEach((b) => {
        b.addEventListener('click', () => {
          const r = missingRows[Number(b.dataset.previewRemind)];
          openReminderModal(r);
        });
      });
    }

    // Sub 4: Reports charts
    const classes = ['12A1', '12A2', '11A1', '10A1'];
    $('#teacherClassProgressChart').innerHTML = classes
      .map((cl) => {
        const members = st.students.filter((s) => s.className === cl);
        const avgDone = members.length ? Math.round((members.reduce((a, b) => a + b.completedCount, 0) / (members.length * 18)) * 100) : 0;
        const pct = Math.min(100, avgDone);
        return `
          <div class="topic-stat-row">
            <div class="topic-stat-head"><strong>Lớp ${cl} (${members.length} HS)</strong><span>${pct}% hoàn thành</span></div>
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
    const msg = `[ĐỊA LÍ THPT - NHẮC NHỞ HỌC TẬP]\nChào em ${r.student.name} (Lớp ${r.student.className}),\nBài tập "${r.assignment.title}" hiện ${statusTxt} (Hạn chót: ${formatDateVN(r.assignment.deadline)}).\nEm vui lòng truy cập web học tập để hoàn thành ngay nhé!`;
    $('#reminderModalBody').innerHTML = `
      <p class="small muted">Kênh đã cấu hình cho bài này: <strong>${esc(r.assignment.channels.join(' · '))}</strong></p>
      <textarea class="notes-textarea" rows="5" id="reminderMsgArea">${esc(msg)}</textarea>
      <div class="btn-row" style="justify-content:flex-end;">
        <button class="btn btn-outline btn-sm" id="copyReminderBtn" type="button">📋 Copy gửi Zalo OA / Email / SMS</button>
        <button class="btn btn-primary btn-sm" id="confirmSendWebBtn" type="button">🔔 Gửi thông báo trong Web</button>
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
      toast(`Đã gửi nhắc nhở trong web tới ${r.student.name}!`, 'success');
    });
  }

  function exportExcelFile(filename, title, headers, rows) {
    const html = `
      <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
      <head><meta charset="UTF-8"/></head>
      <body>
        <h3>${esc(title)}</h3>
        <table border="1" style="border-collapse:collapse;">
          <thead><tr style="background:#0f766e;color:#ffffff;font-weight:bold;">${headers.map((h) => `<th>${esc(h)}</th>`).join('')}</tr></thead>
          <tbody>${rows.map((r) => `<tr>${r.map((c) => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody>
        </table>
      </body></html>`;
    const blob = new Blob(['\uFEFF' + html], { type: 'application/vnd.ms-excel;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
    toast(`Đã tải xuống báo cáo ${filename}`, 'success');
  }

  function exportFullReportExcel() {
    const st = Store.getState();
    const today = Store.getToday();
    const headers = ['Họ và tên', 'Lớp', 'Điểm danh hôm nay', 'Chuỗi Streak', 'Điểm chuyên cần', 'Điểm tuần', 'Số bài hoàn thành', 'Điểm trung bình'];
    const rows = st.students.map((s) => [
      s.name,
      s.className,
      s.attendanceDates.includes(today) ? 'Có mặt' : 'Chưa điểm danh',
      Store.calcStreak(s.attendanceDates) + ' ngày',
      s.attendancePoints,
      s.weeklyPoints,
      s.completedCount,
      s.avgScore
    ]);
    exportExcelFile(`Bao_cao_Dia_li_THPT_${today}.xls`, `BÁO CÁO CHUYÊN CẦN & HỌC TẬP ĐỊA LÍ THPT (${formatDateVN(today)})`, headers, rows);
  }

  function exportMissingExcel() {
    const today = Store.getToday();
    const missing = getMissingRows();
    const headers = ['Họ và tên', 'Lớp', 'Bài tập chưa làm', 'Hạn chót', 'Trạng thái'];
    const rows = missing.map((r) => [r.student.name, r.student.className, r.assignment.title, formatDateVN(r.assignment.deadline), r.overdue ? 'Quá hạn' : 'Chưa hoàn thành']);
    exportExcelFile(`DS_Chua_lam_bai_${today}.xls`, `DANH SÁCH HỌC SINH CHƯA HOÀN THÀNH BÀI TẬP (${formatDateVN(today)})`, headers, rows);
  }

  // ==================== MASTER VIEW RENDERER ====================
  function renderCurrentView() {
    if (ui.route === 'home') renderHome();
    else if (ui.route === 'ly-thuyet') renderTheory();
    else if (ui.route === 'trac-nghiem') {
      populateMcqTopics();
      renderMcqWorkspace();
      renderMcqAnalytics();
    } else if (ui.route === 'dung-sai') renderTrueFalse();
    else if (ui.route === 'tra-loi-ngan') renderShortAnswer();
    else if (ui.route === 'kho-hinh-anh') switchMediaSub(ui.mediaSub);
    else if (ui.route === 'hoc-sinh') renderStudentHub();
    else if (ui.route === 'giao-vien') renderTeacher();
  }

  // ==================== INITIALIZATION & GLOBAL EVENTS ====================
  function bindGlobalEvents() {
    // Delegated navigation clicks
    document.addEventListener('click', (e) => {
      const routeLink = e.target.closest('[data-route]');
      if (routeLink) {
        e.preventDefault();
        navigate(routeLink.dataset.route);
        return;
      }
      const gotoBtn = e.target.closest('[data-goto]');
      if (gotoBtn && gotoBtn.dataset.goto) {
        $('#notifPanel').classList.add('hidden');
        navigate(gotoBtn.dataset.goto);
      }
    });

    // Mobile menu
    $('#mobileMenuBtn').addEventListener('click', () => $('#mainNav').classList.toggle('open'));

    // Notification panel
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

    // Account panel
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

    $('#studentSelect').addEventListener('change', (e) => {
      const st = Store.getState();
      st.currentStudentId = e.target.value;
      st.role = 'student';
      Store.save();
      renderHeader();
      renderCurrentView();
      toast('Đã chuyển sang hồ sơ ' + Store.getCurrentStudent().name);
    });

    $('#addQuickStudentBtn').addEventListener('click', () => {
      const name = $('#newStudentName').value.trim();
      const cls = $('#newStudentClass').value;
      if (!name) return toast('Vui lòng nhập họ tên học sinh!', 'warn');
      const created = Store.addStudent(name, cls);
      const st = Store.getState();
      st.currentStudentId = created.id;
      st.role = 'student';
      Store.save();
      $('#newStudentName').value = '';
      renderHeader();
      renderCurrentView();
      toast(`Đã tạo hồ sơ học sinh ${created.name} (${cls})`, 'success');
    });

    $('#goTeacherDashBtn').addEventListener('click', () => {
      $('#accountPanel').classList.add('hidden');
      navigate('giao-vien');
    });

    // Home hero mock exam shortcut
    $('#heroStartMockBtn').addEventListener('click', () => {
      $('#mcqGradeFilter').value = 'mock';
      navigate('trac-nghiem');
      startMcqSession(true);
    });

    // Theory filters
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

    // MCQ controls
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
      toast('Đã làm mới thống kê cá nhân.');
    });

    // True / False controls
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

    // Short Answer controls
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

    // Media subtabs & Atlas pan/zoom
    $$('#mediaSubTabs .tab-pill').forEach((b) => b.addEventListener('click', () => switchMediaSub(b.dataset.sub)));
    $('#atlasSearch').addEventListener('input', (e) => {
      ui.atlasSearch = e.target.value;
      renderAtlas();
    });
    $('#atlasQuizModeToggle').addEventListener('change', (e) => {
      ui.atlasQuizMode = e.target.checked;
      toast(ui.atlasQuizMode ? '🎯 Đã bật chế độ Bài tập Hotspot — hãy bấm vào điểm trên bản đồ!' : 'Đã chuyển về chế độ xem chú giải Atlat.');
    });
    $('#atlasZoomIn').addEventListener('click', () => {
      ui.atlasZoom = Math.min(2.6, Number((ui.atlasZoom + 0.25).toFixed(2)));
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
    vp.addEventListener('mousedown', (e) => {
      if (e.target.closest('.hotspot-pin')) return;
      dragging = true;
      startX = e.clientX;
      startY = e.clientY;
      origX = ui.atlasPanX;
      origY = ui.atlasPanY;
    });
    window.addEventListener('mousemove', (e) => {
      if (!dragging) return;
      ui.atlasPanX = origX + (e.clientX - startX);
      ui.atlasPanY = origY + (e.clientY - startY);
      applyAtlasTransform();
    });
    window.addEventListener('mouseup', () => { dragging = false; });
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

    // Leaderboard tabs
    $$('#leaderboardTabs .mode-btn').forEach((b) => {
      b.addEventListener('click', () => {
        ui.lbTab = b.dataset.lb;
        renderLeaderboard();
      });
    });

    // Teacher events
    $$('#teacherSubTabs .tab-pill').forEach((b) => {
      b.addEventListener('click', () => {
        ui.teacherSub = b.dataset.tsub;
        renderTeacher();
      });
    });
    $('#teacherClassFilter').addEventListener('change', (e) => {
      ui.teacherClassFilter = e.target.value;
      renderTeacher();
    });
    $('#teacherStudentSearch').addEventListener('input', (e) => {
      ui.teacherSearch = e.target.value;
      renderTeacher();
    });
    $('#teacherAddStudentForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const name = $('#tNewName').value.trim();
      const cls = $('#tNewClass').value;
      if (!name) return;
      Store.addStudent(name, cls);
      $('#tNewName').value = '';
      renderHeader();
      renderTeacher();
      toast(`Đã thêm học sinh ${name} vào lớp ${cls}`, 'success');
    });

    // Default assignment deadline = +2 days
    $('#asDeadline').value = Store.isoDateOffset(2);
    $('#createAssignmentForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const channels = [];
      if ($('#asRemindWeb').checked) channels.push('Web');
      if ($('#asRemindZalo').checked) channels.push('Zalo OA');
      if ($('#asRemindEmail').checked) channels.push('Email');
      if ($('#asRemindSms').checked) channels.push('SMS');
      Store.createAssignment({
        title: $('#asTitle').value,
        className: $('#asClass').value,
        type: $('#asType').value,
        deadline: $('#asDeadline').value,
        channels: channels.length ? channels : ['Web']
      });
      $('#asTitle').value = '';
      renderHeader();
      renderTeacher();
      toast('🚀 Đã giao bài tập mới và kích hoạt nhắc nhở tự động!', 'success');
    });

    $('#sendAllRemindersBtn').addEventListener('click', () => {
      const missing = getMissingRows();
      if (!missing.length) return toast('Không có học sinh nào chưa làm bài.');
      const st = Store.getState();
      st.customNotifications.unshift({
        id: 'n-' + Date.now(),
        title: `Cô Trâm đã gửi nhắc nhở hàng loạt (${missing.length} lượt chưa hoàn thành)`,
        meta: 'Đã gửi qua Thông báo Web & đồng bộ danh sách nhắc Zalo OA / Email',
        level: 'urgent'
      });
      st.notificationsRead = false;
      Store.save();
      renderNotifications();
      toast(`🔔 Đã gửi nhắc nhở tới ${missing.length} lượt chưa hoàn thành!`, 'success');
    });

    $('#exportExcelBtn').addEventListener('click', exportFullReportExcel);
    $('#reportExportFullExcel').addEventListener('click', exportFullReportExcel);
    $('#exportMissingExcelBtn').addEventListener('click', exportMissingExcel);

    $('#exportJsonBtn').addEventListener('click', () => {
      const blob = new Blob([JSON.stringify(Store.getState(), null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `DiaLiTHPT_Backup_${Store.getToday()}.json`;
      a.click();
      URL.revokeObjectURL(url);
      toast('Đã tải xuống file sao lưu JSON!', 'success');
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
          toast('Đã nhập dữ liệu sao lưu thành công!', 'success');
        } catch (err) {
          toast('File JSON không hợp lệ!', 'warn');
        }
      };
      reader.readAsText(file);
      e.target.value = '';
    });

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

    window.addEventListener('hashchange', () => {
      const h = (window.location.hash || '#home').replace('#', '');
      if (h !== ui.route) navigate(h);
    });
  }

  // Boot app
  function init() {
    bindGlobalEvents();
    populateMcqTopics();
    startMcqSession(false); // preload Địa 12 practice questions
    renderHeader();
    const initialRoute = (window.location.hash || '#home').replace('#', '');
    navigate(initialRoute || 'home');
  }

  document.addEventListener('DOMContentLoaded', init);
})();
