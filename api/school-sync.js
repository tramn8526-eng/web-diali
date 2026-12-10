/**
 * GEO MASTER 2027 — Vercel Serverless Automatic School Data Sync API (/api/school-sync)
 * -------------------------------------------------------------------------------------
 * Tự động đồng bộ NGAY LẬP TỨC từ giao diện Giáo viên sang toàn bộ tài khoản Học sinh:
 *  - Bài tập & Đề thi giao (kể cả Ma trận, lịch mở/đóng, chế độ giám sát, mở/khóa đáp án)
 *  - Đề thi Word & Bài Lý thuyết đã tải lên + danh sách đề mẫu/bài tập đã xóa
 *  - Ngân hàng câu hỏi & Ma trận đề
 * Ưu tiên lưu trữ bền vững theo thứ tự:
 *  1. Supabase (SUPABASE_URL + SUPABASE_ANON_KEY/SUPABASE_SERVICE_ROLE_KEY -> bảng geo_school_sync)
 *  2. Upstash Redis / Vercel KV (KV_REST_API_URL + KV_REST_API_TOKEN)
 *  3. Bộ nhớ nóng vùng sin1 (tự chạy ngay khi đẩy thư mục api/ lên Vercel)
 */

const SYNC_TABLE = 'geo_school_sync';
const SYNC_KEY = 'geo_master_school_main';
const REDIS_KEY = 'geo_master_school_sync_v1';

if (!globalThis.__GEO_SCHOOL_SYNC__) {
  globalThis.__GEO_SCHOOL_SYNC__ = { updatedAt: '', payload: null, cacheAt: 0 };
}

function findEnvBySuffix(suffixes) {
  for (const s of suffixes) {
    if (process.env[s] && String(process.env[s]).trim()) return String(process.env[s]).trim();
  }
  const keys = Object.keys(process.env || {});
  for (const s of suffixes) {
    const upper = s.toUpperCase();
    const hit = keys.find(
      (k) =>
        k.toUpperCase().endsWith('_' + upper) &&
        !k.toUpperCase().includes('READ_ONLY') &&
        process.env[k] &&
        String(process.env[k]).trim()
    );
    if (hit) return String(process.env[hit]).trim();
  }
  return '';
}

function getBackendMode() {
  const sbUrl = findEnvBySuffix(['SUPABASE_URL', 'NEXT_PUBLIC_SUPABASE_URL', 'VITE_SUPABASE_URL']).replace(/\/+$/, '');
  const sbKey = findEnvBySuffix([
    'SUPABASE_SERVICE_ROLE_KEY',
    'SUPABASE_ANON_KEY',
    'NEXT_PUBLIC_SUPABASE_ANON_KEY',
    'VITE_SUPABASE_ANON_KEY'
  ]);
  if (sbUrl && sbKey) return { type: 'supabase', sbUrl, sbKey };

  const kvUrl = findEnvBySuffix(['KV_REST_API_URL', 'UPSTASH_REDIS_REST_URL']).replace(/\/+$/, '');
  const kvToken = findEnvBySuffix(['KV_REST_API_TOKEN', 'UPSTASH_REDIS_REST_TOKEN']);
  if (kvUrl && kvToken) return { type: 'redis', kvUrl, kvToken };

  return { type: 'memory' };
}

async function redisCmd(cfg, commandArr) {
  const resp = await fetch(cfg.kvUrl, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${cfg.kvToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify(commandArr)
  });
  if (!resp.ok) {
    let detail = '';
    try {
      const txt = await resp.text();
      if (txt) detail = ' - ' + txt.slice(0, 140);
    } catch (_) {}
    throw new Error(`Redis HTTP ${resp.status}${detail}`);
  }
  const data = await resp.json();
  if (data && data.error) throw new Error(`Redis: ${String(data.error).slice(0, 140)}`);
  return data.result;
}

function sbHeaders(sbKey, extra = {}) {
  const k = String(sbKey || '').trim();
  const h = { apikey: k };
  if (/^eyJ/i.test(k)) h.Authorization = `Bearer ${k}`;
  return Object.assign(h, extra);
}

async function readSnapshot(cfg) {
  let fallbackReason = '';
  if (cfg.type === 'supabase') {
    try {
      const resp = await fetch(
        `${cfg.sbUrl}/rest/v1/${SYNC_TABLE}?sync_key=eq.${encodeURIComponent(SYNC_KEY)}&limit=1`,
        { headers: sbHeaders(cfg.sbKey) }
      );
      if (resp.ok) {
        const arr = await resp.json();
        const row = Array.isArray(arr) && arr[0] ? arr[0] : null;
        if (row && row.payload) {
          globalThis.__GEO_SCHOOL_SYNC__ = { updatedAt: row.updated_at || '', payload: row.payload, cacheAt: Date.now() };
          return { updatedAt: row.updated_at || '', payload: row.payload || null, actualBackend: 'supabase', persistent: true };
        }
      }
      // Dự phòng: đọc từ bảng geo_live_monitor nếu geo_school_sync chưa được tạo
      const resp2 = await fetch(
        `${cfg.sbUrl}/rest/v1/geo_live_monitor?session_key=eq.${encodeURIComponent('__GEO_SCHOOL_SYNC__')}&limit=1`,
        { headers: sbHeaders(cfg.sbKey) }
      );
      if (resp2.ok) {
        const arr2 = await resp2.json();
        const row2 = Array.isArray(arr2) && arr2[0] ? arr2[0] : null;
        const pl2 = row2 && Array.isArray(row2.violation_events) ? row2.violation_events[0] : null;
        if (pl2) {
          globalThis.__GEO_SCHOOL_SYNC__ = { updatedAt: (row2 && row2.updated_at) || '', payload: pl2, cacheAt: Date.now() };
          return { updatedAt: (row2 && row2.updated_at) || '', payload: pl2, actualBackend: 'supabase', persistent: true };
        }
      }
      if (resp.ok || resp2.ok) {
        return { updatedAt: '', payload: null, actualBackend: 'supabase', persistent: true };
      }
      fallbackReason = `Supabase HTTP ${resp.status}/${resp2.status}`;
    } catch (err) {
      fallbackReason = String((err && err.message) || err || 'Supabase error');
    }
  }
  if (cfg.type === 'redis') {
    // Tận dụng cache 8 giây trong instance nóng để giảm 75% lượt gọi Redis miễn phí
    const mem = globalThis.__GEO_SCHOOL_SYNC__;
    if (mem && mem.payload && mem.cacheAt && Date.now() - mem.cacheAt < 8000) {
      return { updatedAt: mem.updatedAt || '', payload: mem.payload, actualBackend: 'redis', persistent: true };
    }
    try {
      const raw = await redisCmd(cfg, ['GET', REDIS_KEY]);
      if (!raw) return { updatedAt: '', payload: null, actualBackend: 'redis', persistent: true };
      const parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
      globalThis.__GEO_SCHOOL_SYNC__ = { updatedAt: parsed.updatedAt || '', payload: parsed.payload || null, cacheAt: Date.now() };
      return { updatedAt: parsed.updatedAt || '', payload: parsed.payload || null, actualBackend: 'redis', persistent: true };
    } catch (err) {
      fallbackReason = String((err && err.message) || err || 'Redis error');
    }
  }
  const mem = globalThis.__GEO_SCHOOL_SYNC__ || { updatedAt: '', payload: null };
  return { updatedAt: mem.updatedAt || '', payload: mem.payload || null, actualBackend: 'memory', persistent: false, fallbackReason };
}

async function writeSnapshot(cfg, payload) {
  const updatedAt = new Date().toISOString();
  const cleanPayload = Object.assign({}, payload, { publishedAt: updatedAt });
  globalThis.__GEO_SCHOOL_SYNC__ = { updatedAt, payload: cleanPayload, cacheAt: Date.now() };
  let fallbackReason = '';

  if (cfg.type === 'supabase') {
    try {
      const resp = await fetch(`${cfg.sbUrl}/rest/v1/${SYNC_TABLE}?on_conflict=sync_key`, {
        method: 'POST',
        headers: sbHeaders(cfg.sbKey, {
          'Content-Type': 'application/json',
          Prefer: 'resolution=merge-duplicates,return=minimal'
        }),
        body: JSON.stringify({
          sync_key: SYNC_KEY,
          payload: cleanPayload,
          updated_at: updatedAt
        })
      });
      if (resp.ok) return { updatedAt, actualBackend: 'supabase', persistent: true };
      const resp2 = await fetch(`${cfg.sbUrl}/rest/v1/geo_live_monitor?on_conflict=session_key`, {
        method: 'POST',
        headers: sbHeaders(cfg.sbKey, {
          'Content-Type': 'application/json',
          Prefer: 'resolution=merge-duplicates,return=minimal'
        }),
        body: JSON.stringify({
          session_key: '__GEO_SCHOOL_SYNC__',
          student_id: '__GEO_SCHOOL_SYNC__',
          student_name: '__SYSTEM__',
          class_name: 'SYS',
          exam_key: '__SCHOOL_SYNC__',
          status: '__system_sync__',
          violation_events: [cleanPayload],
          updated_at: updatedAt
        })
      });
      if (resp2.ok) return { updatedAt, actualBackend: 'supabase', persistent: true };
      fallbackReason = `Supabase HTTP ${resp.status}/${resp2.status}`;
    } catch (err) {
      fallbackReason = String((err && err.message) || err || 'Supabase write error');
    }
  }
  if (cfg.type === 'redis') {
    try {
      await redisCmd(cfg, ['SET', REDIS_KEY, JSON.stringify({ updatedAt, payload: cleanPayload })]);
      return { updatedAt, actualBackend: 'redis', persistent: true };
    } catch (err) {
      fallbackReason = String((err && err.message) || err || 'Redis write error');
    }
  }
  return { updatedAt, actualBackend: 'memory', persistent: false, fallbackReason };
}

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');

  if (req.method === 'OPTIONS') {
    res.status(204).end();
    return;
  }

  const cfg = getBackendMode();

  try {
    if (req.method === 'GET') {
      const snap = await readSnapshot(cfg);
      const since = String((req.query && req.query.since) || '').trim();
      if (since && snap.updatedAt && snap.updatedAt <= since) {
        res.status(200).json({
          ok: true,
          backend: snap.actualBackend || cfg.type,
          persistent: Boolean(snap.persistent),
          fallbackReason: snap.fallbackReason || '',
          unchanged: true,
          updatedAt: snap.updatedAt
        });
        return;
      }
      res.status(200).json({
        ok: true,
        backend: snap.actualBackend || cfg.type,
        persistent: Boolean(snap.persistent),
        fallbackReason: snap.fallbackReason || '',
        unchanged: false,
        updatedAt: snap.updatedAt || '',
        payload: snap.payload || null
      });
      return;
    }

    if (req.method === 'POST') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : req.body || {};
      const payload = body.payload || body;
      if (!payload || typeof payload !== 'object') {
        res.status(400).json({ ok: false, error: 'invalid_payload' });
        return;
      }
      const saved = await writeSnapshot(cfg, payload);
      res.status(200).json({
        ok: true,
        backend: saved.actualBackend || cfg.type,
        persistent: Boolean(saved.persistent),
        fallbackReason: saved.fallbackReason || '',
        updatedAt: saved.updatedAt
      });
      return;
    }

    res.status(405).json({ ok: false, error: 'method_not_allowed' });
  } catch (err) {
    res.status(500).json({ ok: false, backend: cfg.type, error: String(err && err.message ? err.message : err) });
  }
};
