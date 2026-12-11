/**
 * GEO MASTER 2027 — Đồng bộ Giám sát Phòng thi Trực tiếp Đa tầng
 * ----------------------------------------------------------------------------
 * Tầng 1: Supabase Cloud (bền vững 100% cho 100–500+ điện thoại học sinh đồng thời)
 * Tầng 2: Vercel Live API (/api/live-monitor — tự động hoạt động khi đẩy lên Vercel)
 * Tầng 3: Cục bộ cùng trình duyệt (localStorage + BroadcastChannel)
 * Hỗ trợ lệnh Giám thị từ xa: 📢 Gửi nhắc nhở & 🔒 Buộc nộp bài thẳng xuống ĐT học sinh!
 */
window.GeoLiveCloud = (function () {
  const LS_KEY = 'geo_live_cloud_cfg_v1';
  const TABLE = 'geo_live_monitor';
  const SCHOOL_TABLE = 'geo_school_sync';
  const SCHOOL_KEY = 'geo_master_school_main';
  const API_URL = '/api/live-monitor';
  const SCHOOL_API_URL = '/api/school-sync';
  const DEFAULT_REMOTE_API_ORIGIN = 'https://web-diali.vercel.app';

  let cachedRows = [];
  let lastFetchTs = 0;
  let lastSchoolUpdatedAt = '';
  let lastSchoolPullTs = 0;
  let lastError = '';
  let lastFallbackReason = '';
  let inFlightFetch = null;
  let vercelApiState = 'unknown'; // 'unknown' | 'available' | 'unavailable'
  let vercelBackendType = ''; // 'supabase' | 'redis' | 'memory'
  let apiBasePrefix = ''; // '' = cùng origin; hoặc https://web-diali.vercel.app khi GV chạy trên localhost
  let lastProbeTs = 0;
  let probePromise = null;
  let commandListeners = [];
  let handledCmdTimestamps = {};

  function cleanUrl(u) {
    return String(u || '').trim().replace(/\/+$/, '').replace(/\/rest\/v1$/i, '');
  }

  function getConfiguredRemoteOrigin() {
    try {
      const cfg = window.GEO_V2_CONFIG || {};
      if (cfg.REMOTE_API_ORIGIN && /^https?:\/\//i.test(String(cfg.REMOTE_API_ORIGIN))) {
        return cleanUrl(cfg.REMOTE_API_ORIGIN);
      }
    } catch (_) {}
    return DEFAULT_REMOTE_API_ORIGIN;
  }

  function apiEndpoint(relPath) {
    return apiBasePrefix ? `${apiBasePrefix}${relPath}` : relPath;
  }

  function getApiOrigin() {
    if (apiBasePrefix) return apiBasePrefix;
    if (typeof window !== 'undefined' && window.location && window.location.origin) {
      return window.location.origin;
    }
    return '';
  }

  function getLastFallbackReason() {
    return lastFallbackReason;
  }

  function getConfig() {
    const cfg = window.GEO_V2_CONFIG || {};
    if (cfg.SUPABASE_URL && cfg.SUPABASE_ANON_KEY) {
      return { url: cleanUrl(cfg.SUPABASE_URL), key: String(cfg.SUPABASE_ANON_KEY).trim(), source: 'config.js' };
    }
    try {
      if (window.Store && typeof window.Store.getState === 'function') {
        const sc = window.Store.getState().cloudSyncConfig;
        if (sc && sc.url && sc.key) {
          return { url: cleanUrl(sc.url), key: String(sc.key).trim(), source: 'school-data' };
        }
      }
    } catch (_) {}
    try {
      const raw = localStorage.getItem(LS_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && parsed.url && parsed.key) {
          return { url: cleanUrl(parsed.url), key: String(parsed.key).trim(), source: 'local' };
        }
      }
    } catch (_) {}
    return { url: '', key: '', source: 'none' };
  }

  function isConfigured() {
    const c = getConfig();
    return Boolean(c.url && c.key && /^https?:\/\//i.test(c.url));
  }

  function isActive() {
    return isConfigured() || vercelApiState === 'available';
  }

  function getMode() {
    if (isConfigured()) return 'supabase';
    if (vercelApiState === 'available') return 'vercel-' + (vercelBackendType || 'memory');
    return 'offline';
  }

  function getModeMeta() {
    const m = getMode();
    if (m === 'supabase' || m === 'vercel-supabase') {
      return {
        mode: m,
        live: true,
        persistent: true,
        badge: '🟢 Cloud LIVE',
        hint: '🟢 Đang đồng bộ trực tiếp từ điện thoại học sinh qua Supabase Cloud (bền vững cho 100+ HS · 2,5 giây/lần)'
      };
    }
    if (m === 'vercel-redis') {
      return {
        mode: m,
        live: true,
        persistent: true,
        badge: '🟢 Cloud LIVE',
        hint: '🟢 Đang đồng bộ trực tiếp từ điện thoại học sinh qua Vercel Redis Cloud (bền vững · 2,5 giây/lần)'
      };
    }
    if (m === 'vercel-memory') {
      const reasonSuffix = lastFallbackReason ? ` (Lý do dự phòng: ${lastFallbackReason})` : '';
      return {
        mode: m,
        live: true,
        persistent: false,
        fallbackReason: lastFallbackReason,
        apiOrigin: getApiOrigin(),
        badge: '🟡 Live API (Tạm)',
        hint:
          '⚠️ Cloud đang chạy BỘ NHỚ TẠM trên máy chủ' +
          reasonSuffix +
          ' — học sinh vẫn nhận bài khi máy chủ ấm, nhưng nên nối Supabase Free hoặc sửa Upstash Redis để lưu vĩnh viễn 100%.'
      };
    }
    return {
      mode: 'offline',
      live: false,
      persistent: false,
      fallbackReason: lastFallbackReason,
      apiOrigin: getApiOrigin(),
      badge: '☁️ Kết nối ĐT HS',
      hint: 'Đang chạy cục bộ trên trình duyệt này (chưa kết nối được Cloud /api/school-sync hoặc Supabase).'
    };
  }

  async function tryProbeOrigin(prefix) {
    const now = Date.now();
    try {
      const resp = await fetch(`${prefix}${API_URL}?ping=1&_t=${now}`, { method: 'GET', cache: 'no-store' });
      if (!resp.ok) return null;
      const ct = resp.headers.get('content-type') || '';
      if (!ct.includes('application/json')) return null;
      const data = await resp.json();
      if (data && data.ok) {
        return {
          prefix,
          backend: data.backend || 'memory',
          fallbackReason: data.fallbackReason || ''
        };
      }
    } catch (_) {}
    return null;
  }

  async function probeVercelApi(force = false) {
    if (typeof window === 'undefined' || !/^https?:/i.test(window.location.protocol)) {
      vercelApiState = 'unavailable';
      return false;
    }
    const now = Date.now();
    if (!force && vercelApiState === 'available') return true;
    if (!force && vercelApiState === 'unavailable' && now - lastProbeTs < 15000) return false;
    if (probePromise) return probePromise;
    lastProbeTs = now;
    probePromise = (async () => {
      const curOrigin = cleanUrl(window.location.origin || '');
      const remoteOrigin = getConfiguredRemoteOrigin();
      const candidates = [''];
      if (remoteOrigin && remoteOrigin !== curOrigin) {
        candidates.push(remoteOrigin);
      }
      for (const prefix of candidates) {
        const hit = await tryProbeOrigin(prefix);
        if (hit) {
          apiBasePrefix = hit.prefix;
          vercelApiState = 'available';
          vercelBackendType = hit.backend;
          lastFallbackReason = hit.fallbackReason || '';
          lastError = '';
          return true;
        }
      }
      vercelApiState = 'unavailable';
      return false;
    })().finally(() => {
      probePromise = null;
    });
    return probePromise;
  }

  function saveConfig(url, key) {
    const cleaned = { url: cleanUrl(url), key: String(key || '').trim() };
    try {
      localStorage.setItem(LS_KEY, JSON.stringify(cleaned));
    } catch (_) {}
    try {
      if (window.Store && typeof window.Store.getState === 'function') {
        const st = window.Store.getState();
        st.cloudSyncConfig = cleaned;
        window.Store.save();
      }
    } catch (_) {}
    lastError = '';
    return cleaned;
  }

  function clearConfig() {
    try {
      localStorage.removeItem(LS_KEY);
    } catch (_) {}
    try {
      if (window.Store && typeof window.Store.getState === 'function') {
        const st = window.Store.getState();
        st.cloudSyncConfig = { url: '', key: '' };
        window.Store.save();
      }
    } catch (_) {}
    cachedRows = [];
    lastError = '';
  }

  function isLegacyJwtKey(k) {
    return /^eyJ[A-Za-z0-9_-]+\./.test(String(k || '').trim());
  }

  function headers(key, extra = {}) {
    const cleanKey = String(key || '').trim();
    const base = {
      apikey: cleanKey,
      'Content-Type': 'application/json'
    };
    if (isLegacyJwtKey(cleanKey)) {
      base.Authorization = `Bearer ${cleanKey}`;
    }
    return Object.assign(base, extra);
  }

  function onTeacherCommand(fn) {
    if (typeof fn === 'function') commandListeners.push(fn);
  }

  function dispatchCommandIfFresh(sessionKey, cmd, cmdAt, note) {
    if (!cmd || !sessionKey) return;
    const ts = Number(cmdAt || 0);
    if (ts && handledCmdTimestamps[sessionKey] && ts <= handledCmdTimestamps[sessionKey]) return;
    handledCmdTimestamps[sessionKey] = ts || Date.now();
    commandListeners.forEach((fn) => {
      try {
        fn({ sessionKey, command: cmd, commandAt: ts || Date.now(), note: note || '' });
      } catch (_) {}
    });
    ackTeacherCommand(sessionKey, ts || Date.now());
  }

  async function testConnection(url, key) {
    const u = cleanUrl(url);
    const k = String(key || '').trim();
    if (!u || !k) return { ok: false, message: 'Vui lòng nhập đầy đủ Project URL và Publishable / Anon Public Key.' };
    if (/^sb_secret_/i.test(k)) {
      return { ok: false, message: '⚠️ Cô vừa copy nhầm Secret key (sb_secret_...). Hãy copy key ở bảng trên có dạng sb_publishable_... (hoặc eyJ...)!' };
    }
    if (!/^https?:\/\//i.test(u)) return { ok: false, message: 'Project URL phải bắt đầu bằng https://...' };
    try {
      const resp = await fetch(`${u}/rest/v1/${TABLE}?select=session_key&limit=1`, {
        method: 'GET',
        headers: headers(k)
      });
      if (resp.ok) {
        lastError = '';
        return { ok: true, message: '✅ Kết nối Cloud Giám sát trực tiếp THÀNH CÔNG! Toàn bộ điện thoại học sinh sẽ đồng bộ trực tiếp về bảng này.' };
      }
      const txt = await resp.text();
      if (resp.status === 404 || txt.includes('does not exist')) {
        return { ok: false, message: 'Đã nối tới Supabase nhưng chưa chạy lệnh SQL tạo bảng geo_live_monitor (Bước 1).' };
      }
      if (txt.includes('permission denied') || txt.includes('42501')) {
        return { ok: false, message: 'Bảng Supabase đã có nhưng thiếu quyền GRANT cho anon/publishable. Cô chạy lại đoạn SQL (có dòng GRANT ALL ... TO anon, authenticated) ở Bước 1 nhé!' };
      }
      return { ok: false, message: `Lỗi kết nối (${resp.status}): Vui lòng kiểm tra lại URL và Publishable Key.` };
    } catch (err) {
      return { ok: false, message: 'Không thể kết nối tới Supabase (kiểm tra lại URL hoặc kết nối mạng).' };
    }
  }

  const submittedGuardBySession = {};
  const lastCloudPushMetaBySession = {};
  const PENDING_SUBS_LS_KEY = 'geo_pending_cloud_subs_v1';
  let flushPendingTimer = null;

  async function fetchWithTimeout(url, options = {}, timeoutMs = 8000) {
    if (typeof AbortController === 'undefined') {
      return fetch(url, options);
    }
    const ctrl = new AbortController();
    const tid = setTimeout(() => {
      try { ctrl.abort(); } catch (_) {}
    }, timeoutMs);
    try {
      return await fetch(url, Object.assign({}, options, { signal: ctrl.signal }));
    } finally {
      clearTimeout(tid);
    }
  }

  function loadPendingSubmissions() {
    try {
      const raw = localStorage.getItem(PENDING_SUBS_LS_KEY);
      const parsed = raw ? JSON.parse(raw) : null;
      return parsed && typeof parsed === 'object' ? parsed : {};
    } catch (_) {
      return {};
    }
  }

  function savePendingSubmissions(mapObj) {
    try {
      const keys = Object.keys(mapObj || {});
      if (!keys.length) localStorage.removeItem(PENDING_SUBS_LS_KEY);
      else localStorage.setItem(PENDING_SUBS_LS_KEY, JSON.stringify(mapObj));
    } catch (_) {}
  }

  function rememberPendingSubmission(body) {
    if (!body || !body.session_key || body.status !== 'submitted') return;
    const mapObj = loadPendingSubmissions();
    mapObj[body.session_key] = body;
    savePendingSubmissions(mapObj);
    scheduleFlushPendingSubmissions(10000);
  }

  function clearPendingSubmission(sessionKey) {
    if (!sessionKey) return;
    const mapObj = loadPendingSubmissions();
    if (mapObj[sessionKey]) {
      delete mapObj[sessionKey];
      savePendingSubmissions(mapObj);
    }
  }

  function scheduleFlushPendingSubmissions(delayMs = 12000) {
    if (flushPendingTimer) return;
    flushPendingTimer = setTimeout(() => {
      flushPendingTimer = null;
      flushPendingSubmissions();
    }, delayMs + Math.floor(Math.random() * 2500));
  }

  function buildRowPayload(row) {
    const sessionKey = `${row.studentId}::${row.examKey}`;
    return {
      session_key: sessionKey,
      student_id: String(row.studentId),
      account_id: String(row.accountId || ''),
      student_name: String(row.studentName || 'Học sinh'),
      class_name: String(row.className || '12A15'),
      exam_key: String(row.examKey),
      exam_title: String(row.examTitle || 'Đề thi Địa lí'),
      status: row.status === 'submitted' ? 'submitted' : 'in_progress',
      answered_count: Math.max(0, Number(row.answeredCount) || 0),
      total_count: Math.max(1, Number(row.totalCount) || 28),
      live_score: Number(Number(row.liveScore || 0).toFixed(2)),
      violation_count: Math.max(0, Number(row.violationCount) || 0),
      left_tab_since: row.leftTabSince ? Number(row.leftTabSince) : null,
      last_violation_reason: String(row.lastViolationReason || ''),
      violation_events: Array.isArray(row.violationEvents) ? row.violationEvents.slice(-20) : [],
      device_info: String(row.deviceInfo || ''),
      fullscreen_active: Boolean(row.fullscreenActive),
      auto_locked: Boolean(row.autoLocked),
      started_at: Number(row.startedAt || Date.now()),
      elapsed_sec: Math.max(0, Math.round(Number(row.elapsedSec) || 0)),
      updated_at: new Date().toISOString()
    };
  }

  async function pushSession(row, forceImmediate = false) {
    if (!row || (!row.studentId && !row.student_id) || (!row.examKey && !row.exam_key)) return false;
    const body = row.session_key && row.student_id ? Object.assign({}, row, { updated_at: new Date().toISOString() }) : buildRowPayload(row);
    const guardKey = `${body.session_key}::${body.started_at}`;
    const prevGuard = submittedGuardBySession[guardKey];
    if (prevGuard) {
      if (prevGuard.status === 'submitted' && body.status !== 'submitted') {
        body.status = 'submitted';
        body.auto_locked = Boolean(prevGuard.auto_locked || body.auto_locked);
      }
      if (body.status === 'submitted') {
        body.live_score = Math.max(Number(prevGuard.live_score || 0), Number(body.live_score || 0));
      }
    }
    if (body.status === 'submitted') {
      submittedGuardBySession[guardKey] = { status: 'submitted', live_score: body.live_score, auto_locked: body.auto_locked };
      rememberPendingSubmission(body);
    } else if (!forceImmediate) {
      // Giảm 85% tải DB khi lớp đông (55-200 HS): gói in_progress gửi giãn cách 12-15 giây ngẫu nhiên,
      // nhưng PHIÊN ĐẦU TIÊN, VI PHẠM MỚI, RỜI TAB hoặc NỘP BÀI vẫn gửi LẬP TỨC!
      const nowMs = Date.now();
      const prevMeta = lastCloudPushMetaBySession[body.session_key];
      const hasNewViolation = prevMeta && Number(body.violation_count || 0) > prevMeta.vioCount;
      const justLeftTab = prevMeta && Boolean(body.left_tab_since) && !prevMeta.away;
      if (prevMeta && !hasNewViolation && !justLeftTab && !body.auto_locked) {
        const minGap = prevMeta.gapMs || 12500;
        if (nowMs - prevMeta.at < minGap) {
          return true;
        }
      }
      lastCloudPushMetaBySession[body.session_key] = {
        at: nowMs,
        gapMs: 12000 + Math.floor(Math.random() * 3500),
        vioCount: Number(body.violation_count || 0),
        away: Boolean(body.left_tab_since),
        pushCount: (prevMeta ? prevMeta.pushCount : 0) + 1
      };
    }

    // 1. Supabase Cloud
    const cfg = getConfig();
    if (cfg.url && cfg.key) {
      try {
        const sbPayload = Object.assign({}, body);
        const pushMeta = lastCloudPushMetaBySession[body.session_key];
        const wantRep = body.status === 'submitted' || !pushMeta || pushMeta.pushCount % 2 === 1;
        for (let attempt = 0; attempt < 4; attempt++) {
          const resp = await fetchWithTimeout(
            `${cfg.url}/rest/v1/${TABLE}?on_conflict=session_key`,
            {
              method: 'POST',
              headers: headers(cfg.key, {
                Prefer: wantRep ? 'resolution=merge-duplicates,return=representation' : 'resolution=merge-duplicates,return=minimal'
              }),
              body: JSON.stringify(sbPayload),
              keepalive: true
            },
            8000
          );
          if (resp.ok) {
            lastError = '';
            if (body.status === 'submitted') clearPendingSubmission(body.session_key);
            if (wantRep) {
              try {
                const arr = await resp.json();
                const saved = Array.isArray(arr) && arr[0] ? arr[0] : null;
                if (saved && saved.teacher_command) {
                  dispatchCommandIfFresh(body.session_key, saved.teacher_command, saved.teacher_command_at, saved.teacher_note);
                }
              } catch (_) {}
            }
            return true;
          }
          const errTxt = await resp.text().catch(() => '');
          // Nếu DB thiếu cột phụ nào (PGRST204) -> tự loại cột đó và gửi lại ngay, không để rớt bài thi HS!
          const colMatch = resp.status === 400 && errTxt.match(/Could not find the '([^']+)' column/);
          if (colMatch && colMatch[1] && Object.prototype.hasOwnProperty.call(sbPayload, colMatch[1])) {
            delete sbPayload[colMatch[1]];
            continue;
          }
          lastError = `HTTP ${resp.status}${errTxt ? ': ' + errTxt.slice(0, 120) : ''}`;
          break;
        }
      } catch (_) {
        lastError = 'supabase_timeout';
      }
    }

    // 2. Vercel Live API dự phòng khi Supabase nghẽn / timeout
    if (vercelApiState === 'unknown') {
      await probeVercelApi();
    }
    if (vercelApiState === 'available') {
      try {
        const resp = await fetchWithTimeout(
          apiEndpoint(API_URL),
          {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ action: 'upsert', row: body }),
            keepalive: true
          },
          7000
        );
        if (!resp.ok) {
          lastError = `API ${resp.status}`;
          if (body.status === 'submitted') scheduleFlushPendingSubmissions(10000);
          return false;
        }
        lastError = '';
        if (body.status === 'submitted') clearPendingSubmission(body.session_key);
        try {
          const data = await resp.json();
          if (data && data.backend) vercelBackendType = data.backend;
          if (data && data.fallbackReason !== undefined) lastFallbackReason = data.fallbackReason || '';
          if (data && data.teacher_command) {
            dispatchCommandIfFresh(body.session_key, data.teacher_command, data.teacher_command_at, data.teacher_note);
          }
        } catch (_) {}
        return true;
      } catch (_) {
        lastError = 'network_error';
        if (body.status === 'submitted') scheduleFlushPendingSubmissions(10000);
        return false;
      }
    }
    if (body.status === 'submitted') scheduleFlushPendingSubmissions(10000);
    return false;
  }

  async function flushPendingSubmissions() {
    const mapObj = loadPendingSubmissions();
    const list = Object.values(mapObj);
    if (!list.length) return 0;
    let sent = 0;
    for (const row of list) {
      const ok = await pushSession(row, true);
      if (ok) sent++;
    }
    if (Object.keys(loadPendingSubmissions()).length > 0) {
      scheduleFlushPendingSubmissions(15000);
    }
    return sent;
  }

  async function fetchAllSessions(force = false) {
    const now = Date.now();
    if (!force && now - lastFetchTs < 5000) return cachedRows;
    if (inFlightFetch) return inFlightFetch;

    const cfg = getConfig();
    if (cfg.url && cfg.key) {
      const sinceIso = new Date(now - 12 * 3600 * 1000).toISOString();
      inFlightFetch = fetchWithTimeout(
        `${cfg.url}/rest/v1/${TABLE}?updated_at=gte.${encodeURIComponent(sinceIso)}&order=updated_at.desc&limit=200`,
        { method: 'GET', headers: headers(cfg.key) },
        9000
      )
        .then(async (resp) => {
          if (!resp.ok) {
            lastError = `HTTP ${resp.status}`;
            return cachedRows;
          }
          const data = await resp.json();
          lastError = '';
          lastFetchTs = Date.now();
          cachedRows = (Array.isArray(data) ? data : []).filter(
            (r) => r && r.session_key !== '__GEO_SCHOOL_SYNC__' && r.status !== '__system_sync__'
          );
          return cachedRows;
        })
        .catch(() => {
          lastError = 'network_error';
          return cachedRows;
        })
        .finally(() => {
          inFlightFetch = null;
        });
      return inFlightFetch;
    }

    if (vercelApiState === 'available') {
      inFlightFetch = fetch(`${apiEndpoint(API_URL)}?_t=${now}`, { method: 'GET', cache: 'no-store' })
        .then(async (resp) => {
          if (!resp.ok) {
            lastError = `API ${resp.status}`;
            return cachedRows;
          }
          const data = await resp.json();
          lastError = '';
          lastFetchTs = Date.now();
          if (data && data.backend) vercelBackendType = data.backend;
          if (data && data.fallbackReason !== undefined) lastFallbackReason = data.fallbackReason || '';
          cachedRows = (Array.isArray(data && data.rows) ? data.rows : []).filter(
            (r) => r && r.session_key !== '__GEO_SCHOOL_SYNC__' && r.status !== '__system_sync__'
          );
          return cachedRows;
        })
        .catch(() => {
          lastError = 'network_error';
          return cachedRows;
        })
        .finally(() => {
          inFlightFetch = null;
        });
      return inFlightFetch;
    }

    return [];
  }

  async function sendTeacherCommand(studentId, examKey, command, note = '') {
    const sessionKey = `${studentId}::${examKey}`;
    const cmdAt = Date.now();

    // Phát thêm kênh cục bộ (khi test 2 tab trên cùng 1 máy)
    try {
      if (typeof BroadcastChannel !== 'undefined') {
        const ch = new BroadcastChannel('diali_live_monitor');
        ch.postMessage({ type: 'teacher_command', sessionKey, studentId, examKey, command, commandAt: cmdAt, note });
        ch.close();
      }
    } catch (_) {}

    const cfg = getConfig();
    if (cfg.url && cfg.key) {
      try {
        const resp = await fetch(`${cfg.url}/rest/v1/${TABLE}?session_key=eq.${encodeURIComponent(sessionKey)}`, {
          method: 'PATCH',
          headers: headers(cfg.key, { Prefer: 'return=minimal' }),
          body: JSON.stringify({
            teacher_command: command,
            teacher_command_at: cmdAt,
            teacher_note: note
          })
        });
        return { ok: resp.ok, channel: 'supabase' };
      } catch (_) {
        return { ok: false, channel: 'supabase' };
      }
    }

    if (vercelApiState === 'available') {
      try {
        const resp = await fetch(apiEndpoint(API_URL), {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'command', session_key: sessionKey, command, note })
        });
        const data = await resp.json().catch(() => ({}));
        return { ok: Boolean(resp.ok && data.ok), channel: 'vercel-api' };
      } catch (_) {
        return { ok: false, channel: 'vercel-api' };
      }
    }

    return { ok: true, channel: 'local-tab' };
  }

  async function ackTeacherCommand(sessionKey, commandAt) {
    const cfg = getConfig();
    if (cfg.url && cfg.key) {
      try {
        await fetch(`${cfg.url}/rest/v1/${TABLE}?session_key=eq.${encodeURIComponent(sessionKey)}`, {
          method: 'PATCH',
          headers: headers(cfg.key, { Prefer: 'return=minimal' }),
          body: JSON.stringify({ teacher_command: '', teacher_note: '' })
        });
      } catch (_) {}
      return;
    }
    if (vercelApiState === 'available') {
      try {
        await fetch(apiEndpoint(API_URL), {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'ack_command', session_key: sessionKey, command_at: commandAt })
        });
      } catch (_) {}
    }
  }

  async function clearAllSessions() {
    cachedRows = [];
    lastFetchTs = 0;
    const cfg = getConfig();
    if (cfg.url && cfg.key) {
      try {
        await fetch(`${cfg.url}/rest/v1/${TABLE}?session_key=neq.__never__`, {
          method: 'DELETE',
          headers: headers(cfg.key)
        });
      } catch (_) {}
      return true;
    }
    if (vercelApiState === 'unknown') {
      await probeVercelApi();
    }
    if (vercelApiState === 'available') {
      try {
        await fetch(apiEndpoint(API_URL), {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'clear_all' })
        });
      } catch (_) {}
      return true;
    }
    return false;
  }

  async function pushSchoolData(payload) {
    if (!payload || typeof payload !== 'object') return false;
    const nowIso = new Date().toISOString();
    const cfg = getConfig();
    if (cfg.url && cfg.key) {
      try {
        const resp = await fetch(`${cfg.url}/rest/v1/${SCHOOL_TABLE}?on_conflict=sync_key`, {
          method: 'POST',
          headers: headers(cfg.key, { Prefer: 'resolution=merge-duplicates,return=minimal' }),
          body: JSON.stringify({ sync_key: SCHOOL_KEY, payload, updated_at: nowIso })
        });
        if (resp.ok) {
          lastSchoolUpdatedAt = nowIso;
          lastError = '';
          return true;
        }
        lastError = `Supabase HTTP ${resp.status}`;
      } catch (_) {
        lastError = 'Supabase network_error';
      }
      // Dự phòng thông minh: nếu bảng geo_school_sync chưa tạo trên Supabase -> tự lưu vào bảng geo_live_monitor sẵn có!
      try {
        const resp2 = await fetch(`${cfg.url}/rest/v1/${TABLE}?on_conflict=session_key`, {
          method: 'POST',
          headers: headers(cfg.key, { Prefer: 'resolution=merge-duplicates,return=minimal' }),
          body: JSON.stringify({
            session_key: '__GEO_SCHOOL_SYNC__',
            student_id: '__GEO_SCHOOL_SYNC__',
            student_name: '__SYSTEM__',
            class_name: 'SYS',
            exam_key: '__SCHOOL_SYNC__',
            status: '__system_sync__',
            violation_events: [payload],
            updated_at: nowIso
          })
        });
        if (resp2.ok) {
          lastSchoolUpdatedAt = nowIso;
          return true;
        }
      } catch (_) {}
    }
    if (vercelApiState !== 'available') {
      await probeVercelApi(true);
    }
    if (vercelApiState === 'available') {
      try {
        const resp = await fetch(apiEndpoint(SCHOOL_API_URL), {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ payload })
        });
        if (resp.ok) {
          const d = await resp.json().catch(() => ({}));
          if (d && d.ok) {
            if (d.updatedAt) lastSchoolUpdatedAt = d.updatedAt;
            if (d.backend) vercelBackendType = d.backend;
            if (d.fallbackReason !== undefined) lastFallbackReason = d.fallbackReason || '';
            lastError = '';
            return true;
          }
          if (d && d.error) lastError = String(d.error);
        } else {
          lastError = `HTTP ${resp.status}`;
        }
      } catch (_) {
        lastError = 'network_error';
      }
    }
    return false;
  }

  async function pullSchoolData(force = false) {
    const now = Date.now();
    if (!force && now - lastSchoolPullTs < 7000) return { ok: false, unchanged: true };
    lastSchoolPullTs = now;

    const cfg = getConfig();
    if (cfg.url && cfg.key) {
      try {
        const lastMs = lastSchoolUpdatedAt ? Date.parse(lastSchoolUpdatedAt) || 0 : 0;
        // Tiết kiệm 99% băng thông cho 363 ĐT HS: thăm dò cột updated_at (~60 byte) trước khi tải toàn bộ payload
        if (!force && lastMs) {
          const headResp = await fetch(
            `${cfg.url}/rest/v1/${SCHOOL_TABLE}?sync_key=eq.${encodeURIComponent(SCHOOL_KEY)}&select=updated_at&limit=1`,
            { method: 'GET', headers: headers(cfg.key) }
          );
          if (headResp.ok) {
            const headArr = await headResp.json();
            const headRow = Array.isArray(headArr) && headArr[0] ? headArr[0] : null;
            if (headRow && headRow.updated_at) {
              const remoteMs = Date.parse(headRow.updated_at) || 0;
              if (remoteMs && remoteMs <= lastMs) {
                return { ok: true, unchanged: true, source: 'Supabase Cloud' };
              }
            }
          }
        }
        const resp = await fetch(
          `${cfg.url}/rest/v1/${SCHOOL_TABLE}?sync_key=eq.${encodeURIComponent(SCHOOL_KEY)}&limit=1`,
          { method: 'GET', headers: headers(cfg.key) }
        );
        if (resp.ok) {
          const arr = await resp.json();
          const row = Array.isArray(arr) && arr[0] ? arr[0] : null;
          if (row && row.payload) {
            const remoteMs = row.updated_at ? Date.parse(row.updated_at) || 0 : 0;
            if (!force && lastMs && remoteMs && remoteMs <= lastMs) {
              return { ok: true, unchanged: true, source: 'Supabase Cloud' };
            }
            lastSchoolUpdatedAt = row.updated_at || new Date().toISOString();
            return { ok: true, unchanged: false, payload: row.payload, source: 'Supabase Cloud' };
          }
        }
      } catch (_) {}
      // Đọc dự phòng từ bảng geo_live_monitor nếu geo_school_sync chưa được tạo
      try {
        const lastMs = lastSchoolUpdatedAt ? Date.parse(lastSchoolUpdatedAt) || 0 : 0;
        const resp2 = await fetch(
          `${cfg.url}/rest/v1/${TABLE}?session_key=eq.${encodeURIComponent('__GEO_SCHOOL_SYNC__')}&limit=1`,
          { method: 'GET', headers: headers(cfg.key) }
        );
        if (resp2.ok) {
          const arr2 = await resp2.json();
          const row2 = Array.isArray(arr2) && arr2[0] ? arr2[0] : null;
          const pl2 = row2 && Array.isArray(row2.violation_events) ? row2.violation_events[0] : null;
          if (pl2 && typeof pl2 === 'object') {
            const remoteMs2 = row2.updated_at ? Date.parse(row2.updated_at) || 0 : 0;
            if (!force && lastMs && remoteMs2 && remoteMs2 <= lastMs) {
              return { ok: true, unchanged: true, source: 'Supabase Cloud' };
            }
            lastSchoolUpdatedAt = row2.updated_at || new Date().toISOString();
            return { ok: true, unchanged: false, payload: pl2, source: 'Supabase Cloud' };
          }
        }
      } catch (_) {}
    }
    if (vercelApiState !== 'available') {
      await probeVercelApi(force);
    }
    if (vercelApiState === 'available') {
      try {
        const q = !force && lastSchoolUpdatedAt ? `?since=${encodeURIComponent(lastSchoolUpdatedAt)}` : '';
        const resp = await fetch(`${apiEndpoint(SCHOOL_API_URL)}${q}`, { method: 'GET', cache: 'no-store' });
        if (resp.ok) {
          const data = await resp.json();
          if (data && data.ok) {
            if (data.backend) vercelBackendType = data.backend;
            if (data.fallbackReason !== undefined) lastFallbackReason = data.fallbackReason || '';
            if (data.unchanged) return { ok: true, unchanged: true, source: 'Vercel Live API' };
            if (data.payload) {
              lastSchoolUpdatedAt = data.updatedAt || new Date().toISOString();
              return { ok: true, unchanged: false, payload: data.payload, source: 'Vercel Live API' };
            }
          }
        }
      } catch (_) {}
    }
    return { ok: false, unchanged: true };
  }

  function getCachedRows() {
    return cachedRows;
  }

  function getLastError() {
    return lastError;
  }

  function getQuickSetupSql() {
    return `CREATE TABLE IF NOT EXISTS public.geo_live_monitor (
  session_key TEXT PRIMARY KEY,
  student_id TEXT NOT NULL,
  account_id TEXT DEFAULT '',
  student_name TEXT NOT NULL,
  class_name TEXT DEFAULT '12A15',
  exam_key TEXT NOT NULL,
  exam_title TEXT DEFAULT '',
  status TEXT DEFAULT 'in_progress',
  answered_count INTEGER DEFAULT 0,
  total_count INTEGER DEFAULT 28,
  live_score NUMERIC(5,2) DEFAULT 0,
  violation_count INTEGER DEFAULT 0,
  left_tab_since BIGINT,
  last_violation_reason TEXT DEFAULT '',
  violation_events JSONB DEFAULT '[]'::jsonb,
  device_info TEXT DEFAULT '',
  fullscreen_active BOOLEAN DEFAULT FALSE,
  auto_locked BOOLEAN DEFAULT FALSE,
  started_at BIGINT DEFAULT 0,
  elapsed_sec INTEGER DEFAULT 0,
  teacher_command TEXT DEFAULT '',
  teacher_command_at BIGINT DEFAULT 0,
  teacher_note TEXT DEFAULT '',
  updated_at TIMESTAMPTZ DEFAULT NOW()
);
ALTER TABLE public.geo_live_monitor ADD COLUMN IF NOT EXISTS teacher_command TEXT DEFAULT '';
ALTER TABLE public.geo_live_monitor ADD COLUMN IF NOT EXISTS teacher_command_at BIGINT DEFAULT 0;
ALTER TABLE public.geo_live_monitor ADD COLUMN IF NOT EXISTS teacher_note TEXT DEFAULT '';
ALTER TABLE public.geo_live_monitor ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "geo_live_monitor_all" ON public.geo_live_monitor;
CREATE POLICY "geo_live_monitor_all" ON public.geo_live_monitor FOR ALL USING (true) WITH CHECK (true);

CREATE TABLE IF NOT EXISTS public.geo_school_sync (
  sync_key TEXT PRIMARY KEY,
  payload JSONB NOT NULL DEFAULT '{}'::jsonb,
  updated_at TIMESTAMPTZ DEFAULT NOW()
);
ALTER TABLE public.geo_school_sync ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "geo_school_sync_all" ON public.geo_school_sync;
CREATE POLICY "geo_school_sync_all" ON public.geo_school_sync FOR ALL USING (true) WITH CHECK (true);

GRANT USAGE ON SCHEMA public TO anon, authenticated;
GRANT ALL ON TABLE public.geo_live_monitor TO anon, authenticated;
GRANT ALL ON TABLE public.geo_school_sync TO anon, authenticated;`;
  }

  // Tự động kiểm tra Vercel Live API (/api/live-monitor) khi tải trang
  setTimeout(() => {
    probeVercelApi();
  }, 150);

  return {
    getConfig,
    isConfigured,
    isActive,
    getMode,
    getModeMeta,
    probeVercelApi,
    saveConfig,
    clearConfig,
    testConnection,
    pushSession,
    flushPendingSubmissions,
    fetchAllSessions,
    pushSchoolData,
    pullSchoolData,
    sendTeacherCommand,
    ackTeacherCommand,
    clearAllSessions,
    onTeacherCommand,
    getCachedRows,
    getLastError,
    getLastFallbackReason,
    getApiOrigin,
    getQuickSetupSql
  };
})();
