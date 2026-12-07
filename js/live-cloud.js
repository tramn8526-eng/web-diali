/**
 * GEO MASTER 2027 — Đồng bộ Giám sát Phòng thi Trực tiếp qua Đám mây (Supabase REST)
 * Giúp Giáo viên theo dõi trực tiếp 40–100+ học sinh đang làm bài trên ĐIỆN THOẠI theo thời gian thực.
 */
window.GeoLiveCloud = (function () {
  const LS_KEY = 'geo_live_cloud_cfg_v1';
  const TABLE = 'geo_live_monitor';
  let cachedRows = [];
  let lastFetchTs = 0;
  let lastError = '';
  let inFlightFetch = null;

  function cleanUrl(u) {
    return String(u || '').trim().replace(/\/+$/, '');
  }

  function getConfig() {
    // 1. Ưu tiên cấu hình từ js/config.js
    const cfg = window.GEO_V2_CONFIG || {};
    if (cfg.SUPABASE_URL && cfg.SUPABASE_ANON_KEY) {
      return { url: cleanUrl(cfg.SUPABASE_URL), key: String(cfg.SUPABASE_ANON_KEY).trim(), source: 'config.js' };
    }
    // 2. Cấu hình lưu trong Store (tự đồng bộ sang điện thoại HS qua school-data.json)
    try {
      if (window.Store && typeof window.Store.getState === 'function') {
        const sc = window.Store.getState().cloudSyncConfig;
        if (sc && sc.url && sc.key) {
          return { url: cleanUrl(sc.url), key: String(sc.key).trim(), source: 'school-data' };
        }
      }
    } catch (_) {}
    // 3. Cấu hình lưu cục bộ trên trình duyệt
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

  function headers(key, extra = {}) {
    return Object.assign(
      {
        apikey: key,
        Authorization: `Bearer ${key}`,
        'Content-Type': 'application/json'
      },
      extra
    );
  }

  async function testConnection(url, key) {
    const u = cleanUrl(url);
    const k = String(key || '').trim();
    if (!u || !k) return { ok: false, message: 'Vui lòng nhập đầy đủ Project URL và Anon Public Key.' };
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
      return { ok: false, message: `Lỗi kết nối (${resp.status}): Vui lòng kiểm tra lại URL và Anon Public Key.` };
    } catch (err) {
      return { ok: false, message: 'Không thể kết nối tới Supabase (kiểm tra lại URL hoặc kết nối mạng).' };
    }
  }

  async function pushSession(row) {
    const cfg = getConfig();
    if (!cfg.url || !cfg.key || !row || !row.studentId || !row.examKey) return false;
    const sessionKey = `${row.studentId}::${row.examKey}`;
    const body = {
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
    try {
      const resp = await fetch(`${cfg.url}/rest/v1/${TABLE}?on_conflict=session_key`, {
        method: 'POST',
        headers: headers(cfg.key, { Prefer: 'resolution=merge-duplicates,return=minimal' }),
        body: JSON.stringify(body),
        keepalive: true
      });
      if (!resp.ok) lastError = `HTTP ${resp.status}`;
      else lastError = '';
      return resp.ok;
    } catch (e) {
      lastError = 'network_error';
      return false;
    }
  }

  async function fetchAllSessions(force = false) {
    const cfg = getConfig();
    if (!cfg.url || !cfg.key) return [];
    const now = Date.now();
    if (!force && now - lastFetchTs < 2000) return cachedRows;
    if (inFlightFetch) return inFlightFetch;
    // Lấy tất cả phiên trong 12 giờ gần nhất
    const sinceIso = new Date(now - 12 * 3600 * 1000).toISOString();
    inFlightFetch = fetch(
      `${cfg.url}/rest/v1/${TABLE}?updated_at=gte.${encodeURIComponent(sinceIso)}&order=updated_at.desc&limit=300`,
      { method: 'GET', headers: headers(cfg.key) }
    )
      .then(async (resp) => {
        if (!resp.ok) {
          lastError = `HTTP ${resp.status}`;
          return cachedRows;
        }
        const data = await resp.json();
        lastError = '';
        lastFetchTs = Date.now();
        cachedRows = Array.isArray(data) ? data : [];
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
  updated_at TIMESTAMPTZ DEFAULT NOW()
);
ALTER TABLE public.geo_live_monitor ENABLE ROW LEVEL SECURITY;
DROP POLICY IF EXISTS "geo_live_monitor_all" ON public.geo_live_monitor;
CREATE POLICY "geo_live_monitor_all" ON public.geo_live_monitor FOR ALL USING (true) WITH CHECK (true);`;
  }

  return {
    getConfig,
    isConfigured,
    saveConfig,
    clearConfig,
    testConnection,
    pushSession,
    fetchAllSessions,
    getCachedRows,
    getLastError,
    getQuickSetupSql
  };
})();
