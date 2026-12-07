-- ============================================================================
-- GEO MASTER 2027 — Bảng Theo dõi Giám sát Phòng thi Trực tiếp (Cloud Realtime)
-- Hướng dẫn: Copy toàn bộ đoạn SQL này → dán vào Supabase SQL Editor → bấm RUN.
-- Sau đó điền Project URL và anon public key vào nút "☁️ Kết nối điện thoại HS"
-- trong bảng Theo dõi giám sát (hoặc dán vào file js/config.js).
-- ============================================================================

CREATE TABLE IF NOT EXISTS public.geo_live_monitor (
  session_key          TEXT PRIMARY KEY,
  student_id           TEXT NOT NULL,
  account_id           TEXT DEFAULT '',
  student_name         TEXT NOT NULL,
  class_name           TEXT DEFAULT '12A15',
  exam_key             TEXT NOT NULL,
  exam_title           TEXT DEFAULT '',
  status               TEXT DEFAULT 'in_progress', -- 'in_progress' | 'submitted'
  answered_count       INTEGER DEFAULT 0,
  total_count          INTEGER DEFAULT 28,
  live_score           NUMERIC(5,2) DEFAULT 0,
  violation_count      INTEGER DEFAULT 0,
  left_tab_since       BIGINT,
  last_violation_reason TEXT DEFAULT '',
  violation_events     JSONB DEFAULT '[]'::jsonb,
  device_info          TEXT DEFAULT '',
  fullscreen_active    BOOLEAN DEFAULT FALSE,
  auto_locked          BOOLEAN DEFAULT FALSE,
  started_at           BIGINT DEFAULT 0,
  elapsed_sec          INTEGER DEFAULT 0,
  updated_at           TIMESTAMPTZ DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_geo_live_monitor_updated
  ON public.geo_live_monitor (updated_at DESC);

ALTER TABLE public.geo_live_monitor ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "geo_live_monitor_public_read" ON public.geo_live_monitor;
CREATE POLICY "geo_live_monitor_public_read"
  ON public.geo_live_monitor FOR SELECT USING (true);

DROP POLICY IF EXISTS "geo_live_monitor_public_insert" ON public.geo_live_monitor;
CREATE POLICY "geo_live_monitor_public_insert"
  ON public.geo_live_monitor FOR INSERT WITH CHECK (true);

DROP POLICY IF EXISTS "geo_live_monitor_public_update" ON public.geo_live_monitor;
CREATE POLICY "geo_live_monitor_public_update"
  ON public.geo_live_monitor FOR UPDATE USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "geo_live_monitor_public_delete" ON public.geo_live_monitor;
CREATE POLICY "geo_live_monitor_public_delete"
  ON public.geo_live_monitor FOR DELETE USING (true);
