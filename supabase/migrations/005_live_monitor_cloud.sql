-- ============================================================================
-- GEO MASTER 2027 — Bảng Theo dõi Giám sát Phòng thi Trực tiếp (Cloud Realtime)
-- Hướng dẫn: Copy toàn bộ đoạn SQL này → dán vào Supabase SQL Editor → bấm RUN.
-- Sau đó điền Project URL và anon public key vào nút "☁️ Kết nối ĐT HS"
-- trong bảng Theo dõi giám sát (hoặc dán vào file js/config.js).
-- ============================================================================

CREATE TABLE IF NOT EXISTS public.geo_live_monitor (
  session_key           TEXT PRIMARY KEY,
  student_id            TEXT NOT NULL,
  account_id            TEXT DEFAULT '',
  student_name          TEXT NOT NULL,
  class_name            TEXT DEFAULT '12A15',
  exam_key              TEXT NOT NULL,
  exam_title            TEXT DEFAULT '',
  status                TEXT DEFAULT 'in_progress', -- 'in_progress' | 'submitted'
  answered_count        INTEGER DEFAULT 0,
  total_count           INTEGER DEFAULT 28,
  live_score            NUMERIC(5,2) DEFAULT 0,
  violation_count       INTEGER DEFAULT 0,
  left_tab_since        BIGINT,
  last_violation_reason TEXT DEFAULT '',
  violation_events      JSONB DEFAULT '[]'::jsonb,
  device_info           TEXT DEFAULT '',
  fullscreen_active     BOOLEAN DEFAULT FALSE,
  auto_locked           BOOLEAN DEFAULT FALSE,
  started_at            BIGINT DEFAULT 0,
  elapsed_sec           INTEGER DEFAULT 0,
  teacher_command       TEXT DEFAULT '',
  teacher_command_at    BIGINT DEFAULT 0,
  teacher_note          TEXT DEFAULT '',
  updated_at            TIMESTAMPTZ DEFAULT NOW()
);

-- An toàn khi chạy nâng cấp trên bảng đã tạo từ trước:
ALTER TABLE public.geo_live_monitor ADD COLUMN IF NOT EXISTS teacher_command TEXT DEFAULT '';
ALTER TABLE public.geo_live_monitor ADD COLUMN IF NOT EXISTS teacher_command_at BIGINT DEFAULT 0;
ALTER TABLE public.geo_live_monitor ADD COLUMN IF NOT EXISTS teacher_note TEXT DEFAULT '';

CREATE INDEX IF NOT EXISTS idx_geo_live_monitor_updated
  ON public.geo_live_monitor (updated_at DESC);

ALTER TABLE public.geo_live_monitor ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "geo_live_monitor_public_read" ON public.geo_live_monitor;
DROP POLICY IF EXISTS "geo_live_monitor_public_insert" ON public.geo_live_monitor;
DROP POLICY IF EXISTS "geo_live_monitor_public_update" ON public.geo_live_monitor;
DROP POLICY IF EXISTS "geo_live_monitor_public_delete" ON public.geo_live_monitor;
DROP POLICY IF EXISTS "geo_live_monitor_all" ON public.geo_live_monitor;

CREATE POLICY "geo_live_monitor_all"
  ON public.geo_live_monitor FOR ALL USING (true) WITH CHECK (true);

-- Bảng đồng bộ tự động Đề thi, Nhiệm vụ giao, Xóa đề & Mở đáp án từ Giáo viên → Học sinh
CREATE TABLE IF NOT EXISTS public.geo_school_sync (
  sync_key    TEXT PRIMARY KEY,
  payload     JSONB NOT NULL DEFAULT '{}'::jsonb,
  updated_at  TIMESTAMPTZ DEFAULT NOW()
);

ALTER TABLE public.geo_school_sync ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "geo_school_sync_all" ON public.geo_school_sync;
CREATE POLICY "geo_school_sync_all"
  ON public.geo_school_sync FOR ALL USING (true) WITH CHECK (true);

GRANT USAGE ON SCHEMA public TO anon, authenticated;
GRANT ALL ON TABLE public.geo_live_monitor TO anon, authenticated;
GRANT ALL ON TABLE public.geo_school_sync TO anon, authenticated;
