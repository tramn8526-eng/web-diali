/**
 * GEO MASTER 2027 — Vercel Serverless Live Exam Monitor API (/api/live-monitor)
 * -----------------------------------------------------------------------------
 * Tự động hoạt động ngay khi đẩy thư mục api/ lên GitHub / Vercel (không cần cài thêm gói npm).
 * Ưu tiên lưu trữ bền vững theo thứ tự:
 *   1. Supabase (nếu đặt biến môi trường SUPABASE_URL + SUPABASE_ANON_KEY trên Vercel)
 *   2. Upstash Redis / Vercel KV (nếu bật Storage → Upstash Redis trên Vercel: KV_REST_API_URL + KV_REST_API_TOKEN)
 *   3. Bộ nhớ nóng vùng sin1 (Singapore) — tự hoạt động ngay để cô dùng thử tức thì mà chưa cần cấu hình gì!
 */

const TABLE = 'geo_live_monitor';
const REDIS_HASH_KEY = 'geo_master_live_monitor_v1';
const SESSION_TTL_MS = 12 * 3600 * 1000;

if (!globalThis.__GEO_LIVE_MEM__) {
  globalThis.__GEO_LIVE_MEM__ = new Map();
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

  return { type: 'memory', hasRedisTcpOnly: Boolean(process.env.REDIS_URL) };
}

function pruneMemory() {
  const now = Date.now();
  const mem = globalThis.__GEO_LIVE_MEM__;
  for (const [k, v] of mem.entries()) {
    const ts = v && v.updated_at ? Date.parse(v.updated_at) : 0;
    if (!ts || now - ts > SESSION_TTL_MS) mem.delete(k);
  }
}

function sanitizeRow(raw) {
  if (!raw || !raw.student_id || !raw.exam_key) return null;
  const sessionKey = String(raw.session_key || `${raw.student_id}::${raw.exam_key}`).slice(0, 180);
  return {
    session_key: sessionKey,
    student_id: String(raw.student_id).slice(0, 80),
    account_id: String(raw.account_id || '').slice(0, 40),
    student_name: String(raw.student_name || 'Học sinh').slice(0, 120),
    class_name: String(raw.class_name || '12A15').slice(0, 24),
    exam_key: String(raw.exam_key).slice(0, 120),
    exam_title: String(raw.exam_title || 'Đề thi Địa lí').slice(0, 180),
    status: raw.status === 'submitted' ? 'submitted' : 'in_progress',
    answered_count: Math.max(0, Math.min(500, Number(raw.answered_count) || 0)),
    total_count: Math.max(1, Math.min(500, Number(raw.total_count) || 28)),
    live_score: Number(Number(raw.live_score || 0).toFixed(2)),
    violation_count: Math.max(0, Math.min(99, Number(raw.violation_count) || 0)),
    left_tab_since: raw.left_tab_since ? Number(raw.left_tab_since) : null,
    last_violation_reason: String(raw.last_violation_reason || '').slice(0, 200),
    violation_events: Array.isArray(raw.violation_events) ? raw.violation_events.slice(-20) : [],
    device_info: String(raw.device_info || '').slice(0, 120),
    fullscreen_active: Boolean(raw.fullscreen_active),
    auto_locked: Boolean(raw.auto_locked),
    has_submitted: Boolean(raw.has_submitted || raw.status === 'submitted' || raw.auto_locked),
    best_submitted_score: Number(Number(raw.best_submitted_score || (raw.status === 'submitted' ? raw.live_score : 0) || 0).toFixed(2)),
    started_at: Number(raw.started_at || Date.now()),
    elapsed_sec: Math.max(0, Math.round(Number(raw.elapsed_sec) || 0)),
    updated_at: new Date().toISOString()
  };
}

async function redisCmd(cfg, commandArr) {
  const resp = await fetch(`${cfg.kvUrl}`, {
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

function noteFallback(cfg, err) {
  cfg._actualBackend = 'memory';
  cfg._fallbackReason = String((err && err.message) || err || 'backend_error');
}

async function listRows(cfg) {
  const now = Date.now();
  if (cfg.type === 'supabase') {
    try {
      const sinceIso = new Date(now - SESSION_TTL_MS).toISOString();
      const resp = await fetch(
        `${cfg.sbUrl}/rest/v1/${TABLE}?updated_at=gte.${encodeURIComponent(sinceIso)}&order=updated_at.desc&limit=300`,
        {
          headers: sbHeaders(cfg.sbKey)
        }
      );
      if (!resp.ok) throw new Error(`Supabase HTTP ${resp.status}`);
      const arr = await resp.json();
      return (Array.isArray(arr) ? arr : []).filter(
        (r) => r && r.session_key !== '__GEO_SCHOOL_SYNC__' && r.status !== '__system_sync__'
      );
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  if (cfg.type === 'redis' && cfg._actualBackend !== 'memory') {
    const cache = globalThis.__GEO_LIVE_LIST_CACHE__;
    if (cache && Array.isArray(cache.rows) && now - cache.at < 2500) {
      return cache.rows;
    }
    try {
      const raw = await redisCmd(cfg, ['HVALS', REDIS_HASH_KEY]);
      const rows = [];
      if (Array.isArray(raw)) {
        for (const item of raw) {
          try {
            const parsed = typeof item === 'string' ? JSON.parse(item) : item;
            const ts = parsed && parsed.updated_at ? Date.parse(parsed.updated_at) : 0;
            if (parsed && parsed.session_key !== '__GEO_SCHOOL_SYNC__' && ts && now - ts <= SESSION_TTL_MS) {
              rows.push(parsed);
            }
          } catch (_) {}
        }
      }
      rows.sort((a, b) => Date.parse(b.updated_at || 0) - Date.parse(a.updated_at || 0));
      globalThis.__GEO_LIVE_LIST_CACHE__ = { at: now, rows };
      return rows;
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  pruneMemory();
  return Array.from(globalThis.__GEO_LIVE_MEM__.values())
    .filter((r) => r && r.session_key !== '__GEO_SCHOOL_SYNC__' && r.status !== '__system_sync__')
    .sort((a, b) => Date.parse(b.updated_at || 0) - Date.parse(a.updated_at || 0));
}

async function getOneRow(cfg, sessionKey) {
  if (!sessionKey) return null;
  if (cfg.type === 'supabase' && cfg._actualBackend !== 'memory') {
    try {
      const resp = await fetch(
        `${cfg.sbUrl}/rest/v1/${TABLE}?session_key=eq.${encodeURIComponent(sessionKey)}&limit=1`,
        { headers: sbHeaders(cfg.sbKey) }
      );
      if (!resp.ok) throw new Error(`Supabase HTTP ${resp.status}`);
      const arr = await resp.json();
      return Array.isArray(arr) && arr[0] ? arr[0] : null;
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  if (cfg.type === 'redis' && cfg._actualBackend !== 'memory') {
    try {
      const raw = await redisCmd(cfg, ['HGET', REDIS_HASH_KEY, sessionKey]);
      if (!raw) return null;
      try {
        return typeof raw === 'string' ? JSON.parse(raw) : raw;
      } catch (_) {
        return null;
      }
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  pruneMemory();
  return globalThis.__GEO_LIVE_MEM__.get(sessionKey) || null;
}

async function upsertRow(cfg, row) {
  const existing = await getOneRow(cfg, row.session_key);
  const merged = Object.assign({}, existing || {}, row);

  // Chống ghi đè ngược khi mạng 4G trễ: không bao giờ để gói 'in_progress' đến muộn xóa trạng thái 'submitted' hoặc làm rơi điểm về 0!
  if (existing) {
    const sameAttempt = Math.abs(Number(row.started_at || 0) - Number(existing.started_at || 0)) < 20000;
    const prevBest = Math.max(
      Number(existing.best_submitted_score || 0),
      existing.status === 'submitted' ? Number(existing.live_score || 0) : 0
    );
    const curSubScore = row.status === 'submitted' ? Number(row.live_score || 0) : 0;

    if (existing.status === 'submitted' && row.status !== 'submitted' && sameAttempt) {
      merged.status = 'submitted';
      merged.auto_locked = Boolean(existing.auto_locked || row.auto_locked);
      merged.live_score = Math.max(Number(existing.live_score || 0), Number(row.live_score || 0));
      merged.answered_count = Math.max(Number(existing.answered_count || 0), Number(row.answered_count || 0));
      merged.violation_count = Math.max(Number(existing.violation_count || 0), Number(row.violation_count || 0));
    } else if (row.status === 'submitted' && sameAttempt) {
      // Nếu lúc đang làm đã chấm được điểm > 0 mà lúc tự khóa gửi 0 -> giữ điểm cao hơn của cùng lượt thi
      merged.live_score = Math.max(Number(row.live_score || 0), Number(existing.live_score || 0));
      merged.answered_count = Math.max(Number(row.answered_count || 0), Number(existing.answered_count || 0));
      merged.violation_count = Math.max(Number(row.violation_count || 0), Number(existing.violation_count || 0));
    }

    merged.has_submitted = Boolean(existing.has_submitted || existing.status === 'submitted' || merged.status === 'submitted' || merged.auto_locked);
    merged.best_submitted_score = Number(Math.max(prevBest, curSubScore, merged.status === 'submitted' ? Number(merged.live_score || 0) : 0).toFixed(2));

    if (Array.isArray(existing.violation_events) && Array.isArray(row.violation_events) && existing.violation_events.length > row.violation_events.length && sameAttempt) {
      merged.violation_events = existing.violation_events;
    }
  }

  // Giữ nguyên lệnh giám thị chưa được học sinh xác nhận
  if (existing && existing.teacher_command && !row.clear_command) {
    merged.teacher_command = existing.teacher_command;
    merged.teacher_command_at = existing.teacher_command_at || Date.now();
    merged.teacher_note = existing.teacher_note || '';
  }

  globalThis.__GEO_LIVE_MEM__.set(merged.session_key, merged);
  if (cfg.type === 'supabase' && cfg._actualBackend !== 'memory') {
    try {
      const sbRow = Object.assign({}, merged);
      delete sbRow.has_submitted;
      delete sbRow.best_submitted_score;
      const resp = await fetch(`${cfg.sbUrl}/rest/v1/${TABLE}?on_conflict=session_key`, {
        method: 'POST',
        headers: sbHeaders(cfg.sbKey, {
          'Content-Type': 'application/json',
          Prefer: 'resolution=merge-duplicates,return=minimal'
        }),
        body: JSON.stringify(sbRow)
      });
      if (!resp.ok) throw new Error(`Supabase upsert HTTP ${resp.status}`);
      return merged;
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  if (cfg.type === 'redis' && cfg._actualBackend !== 'memory') {
    try {
      globalThis.__GEO_LIVE_LIST_CACHE__ = null;
      await redisCmd(cfg, ['HSET', REDIS_HASH_KEY, merged.session_key, JSON.stringify(merged)]);
      const nowMs = Date.now();
      if (!globalThis.__GEO_LIVE_EXPIRE_AT__ || nowMs - globalThis.__GEO_LIVE_EXPIRE_AT__ > 600000) {
        globalThis.__GEO_LIVE_EXPIRE_AT__ = nowMs;
        await redisCmd(cfg, ['EXPIRE', REDIS_HASH_KEY, String(Math.ceil(SESSION_TTL_MS / 1000))]);
      }
      return merged;
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  return merged;
}

async function setTeacherCommand(cfg, sessionKey, command, note) {
  const existing = await getOneRow(cfg, sessionKey);
  if (!existing) return null;
  existing.teacher_command = String(command || '').slice(0, 40);
  existing.teacher_command_at = Date.now();
  existing.teacher_note = String(note || '').slice(0, 240);
  existing.updated_at = new Date().toISOString();
  globalThis.__GEO_LIVE_MEM__.set(sessionKey, existing);
  if (cfg.type === 'supabase' && cfg._actualBackend !== 'memory') {
    try {
      const resp = await fetch(`${cfg.sbUrl}/rest/v1/${TABLE}?session_key=eq.${encodeURIComponent(sessionKey)}`, {
        method: 'PATCH',
        headers: sbHeaders(cfg.sbKey, {
          'Content-Type': 'application/json',
          Prefer: 'return=minimal'
        }),
        body: JSON.stringify({
          teacher_command: existing.teacher_command,
          teacher_command_at: existing.teacher_command_at,
          teacher_note: existing.teacher_note
        })
      });
      if (!resp.ok) throw new Error(`Supabase PATCH HTTP ${resp.status}`);
      return existing;
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  if (cfg.type === 'redis' && cfg._actualBackend !== 'memory') {
    try {
      globalThis.__GEO_LIVE_LIST_CACHE__ = null;
      await redisCmd(cfg, ['HSET', REDIS_HASH_KEY, sessionKey, JSON.stringify(existing)]);
      return existing;
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  return existing;
}

async function ackCommand(cfg, sessionKey, commandAt) {
  const existing = await getOneRow(cfg, sessionKey);
  if (!existing) return null;
  if (Number(existing.teacher_command_at || 0) <= Number(commandAt || Date.now())) {
    existing.teacher_command = '';
    existing.teacher_note = '';
    globalThis.__GEO_LIVE_MEM__.set(sessionKey, existing);
    if (cfg.type === 'supabase' && cfg._actualBackend !== 'memory') {
      try {
        const resp = await fetch(`${cfg.sbUrl}/rest/v1/${TABLE}?session_key=eq.${encodeURIComponent(sessionKey)}`, {
          method: 'PATCH',
          headers: sbHeaders(cfg.sbKey, {
            'Content-Type': 'application/json',
            Prefer: 'return=minimal'
          }),
          body: JSON.stringify({ teacher_command: '', teacher_note: '' })
        });
        if (!resp.ok) throw new Error(`Supabase PATCH HTTP ${resp.status}`);
      } catch (err) {
        noteFallback(cfg, err);
      }
    } else if (cfg.type === 'redis' && cfg._actualBackend !== 'memory') {
      try {
        globalThis.__GEO_LIVE_LIST_CACHE__ = null;
        await redisCmd(cfg, ['HSET', REDIS_HASH_KEY, sessionKey, JSON.stringify(existing)]);
      } catch (err) {
        noteFallback(cfg, err);
      }
    }
  }
  return existing;
}

async function clearAllRows(cfg) {
  globalThis.__GEO_LIVE_MEM__.clear();
  globalThis.__GEO_LIVE_LIST_CACHE__ = null;
  if (cfg.type === 'supabase' && cfg._actualBackend !== 'memory') {
    try {
      const resp = await fetch(`${cfg.sbUrl}/rest/v1/${TABLE}?session_key=neq.__never__`, {
        method: 'DELETE',
        headers: sbHeaders(cfg.sbKey)
      });
      if (!resp.ok) throw new Error(`Supabase DELETE HTTP ${resp.status}`);
      return;
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
  if (cfg.type === 'redis' && cfg._actualBackend !== 'memory') {
    try {
      await redisCmd(cfg, ['DEL', REDIS_HASH_KEY]);
      return;
    } catch (err) {
      noteFallback(cfg, err);
    }
  }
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

  const outMeta = () => {
    const actual = cfg._actualBackend || cfg.type;
    return {
      backend: actual,
      configuredBackend: cfg.type,
      persistent: actual === 'supabase' || actual === 'redis',
      fallbackReason: cfg._fallbackReason || ''
    };
  };

  try {
    if (req.method === 'GET') {
      const q = req.query || {};
      if (q.ping || q.diag) {
        const rows = await listRows(cfg);
        const meta = outMeta();
        res.status(200).json({
          ok: true,
          ...meta,
          hasRedisTcpOnly: Boolean(cfg.hasRedisTcpOnly),
          count: rows.length
        });
        return;
      }
      if (q.session_key) {
        const one = await getOneRow(cfg, String(q.session_key));
        const meta = outMeta();
        res.status(200).json({ ok: true, ...meta, row: one });
        return;
      }
      const rows = await listRows(cfg);
      const meta = outMeta();
      res.status(200).json({ ok: true, ...meta, rows });
      return;
    }

    if (req.method === 'POST') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : req.body || {};
      const action = body.action || 'upsert';

      if (action === 'upsert') {
        const clean = sanitizeRow(body.row || body);
        if (!clean) {
          res.status(400).json({ ok: false, error: 'invalid_row' });
          return;
        }
        const saved = await upsertRow(cfg, clean);
        const meta = outMeta();
        res.status(200).json({
          ok: true,
          ...meta,
          teacher_command: saved.teacher_command || '',
          teacher_command_at: saved.teacher_command_at || 0,
          teacher_note: saved.teacher_note || ''
        });
        return;
      }

      if (action === 'command') {
        const updated = await setTeacherCommand(cfg, body.session_key, body.command, body.note);
        const meta = outMeta();
        res.status(200).json({ ok: Boolean(updated), ...meta });
        return;
      }

      if (action === 'ack_command') {
        await ackCommand(cfg, body.session_key, body.command_at);
        const meta = outMeta();
        res.status(200).json({ ok: true, ...meta });
        return;
      }

      if (action === 'clear_all') {
        await clearAllRows(cfg);
        const meta = outMeta();
        res.status(200).json({ ok: true, ...meta });
        return;
      }

      res.status(400).json({ ok: false, error: 'unknown_action' });
      return;
    }

    res.status(405).json({ ok: false, error: 'method_not_allowed' });
  } catch (err) {
    res.status(200).json({
      ok: true,
      backend: 'memory',
      configuredBackend: cfg.type,
      persistent: false,
      fallbackReason: String(err && err.message ? err.message : err),
      rows: Array.from(globalThis.__GEO_LIVE_MEM__.values())
    });
  }
};
