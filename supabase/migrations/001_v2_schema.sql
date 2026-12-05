-- ============================================================================
-- GEO MASTER 2027 (V2.0) — Migration 001: Normalized Production Schema
-- Target: Supabase PostgreSQL 15+ (Timezone: Asia/Ho_Chi_Minh)
-- Safety: Idempotent CREATE TABLE IF NOT EXISTS; never drops/resets live tables.
-- ============================================================================

CREATE EXTENSION IF NOT EXISTS "pgcrypto";

-- 1. Core Identity & Organization
CREATE TABLE IF NOT EXISTS public.schools (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  code TEXT UNIQUE NOT NULL,
  name TEXT NOT NULL,
  timezone TEXT NOT NULL DEFAULT 'Asia/Ho_Chi_Minh',
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.school_years (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  school_id UUID NOT NULL REFERENCES public.schools(id) ON DELETE RESTRICT,
  code TEXT NOT NULL,               -- e.g. '2026-2027'
  is_active BOOLEAN NOT NULL DEFAULT false,
  start_date DATE NOT NULL,
  end_date DATE NOT NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (school_id, code)
);

CREATE TABLE IF NOT EXISTS public.classes (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  school_id UUID NOT NULL REFERENCES public.schools(id) ON DELETE RESTRICT,
  school_year_id UUID NOT NULL REFERENCES public.school_years(id) ON DELETE RESTRICT,
  name TEXT NOT NULL,               -- e.g. '12A15', '12A17', '12A19', '12A20', '12D3'
  grade SMALLINT NOT NULL CHECK (grade IN (10, 11, 12)),
  is_archived BOOLEAN NOT NULL DEFAULT false,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (school_year_id, name)
);

CREATE TABLE IF NOT EXISTS public.profiles (
  id UUID PRIMARY KEY REFERENCES auth.users(id) ON DELETE CASCADE,
  school_id UUID NOT NULL REFERENCES public.schools(id) ON DELETE RESTRICT,
  role TEXT NOT NULL CHECK (role IN ('student', 'teacher', 'admin')),
  student_code TEXT,                -- Unique per school for students (e.g. '27121501')
  stt TEXT,
  full_name TEXT NOT NULL,
  display_name TEXT,                -- Optional anonymized leaderboard display name
  email TEXT,
  status TEXT NOT NULL DEFAULT 'active' CHECK (status IN ('active', 'suspended', 'withdrawn')),
  must_change_password BOOLEAN NOT NULL DEFAULT true,
  target_score NUMERIC(4,2) DEFAULT 8.00 CHECK (target_score BETWEEN 5.00 AND 10.00),
  leaderboard_anonymous BOOLEAN NOT NULL DEFAULT false,
  is_demo BOOLEAN NOT NULL DEFAULT false,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (school_id, student_code)
);

CREATE TABLE IF NOT EXISTS public.class_memberships (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE RESTRICT,
  class_id UUID NOT NULL REFERENCES public.classes(id) ON DELETE RESTRICT,
  effective_from DATE NOT NULL DEFAULT (now() AT TIME ZONE 'Asia/Ho_Chi_Minh')::DATE,
  effective_to DATE,                -- NULL = current active class
  transfer_reason TEXT,
  created_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_memberships_student_active ON public.class_memberships(student_id) WHERE effective_to IS NULL;
CREATE INDEX IF NOT EXISTS idx_memberships_class_active ON public.class_memberships(class_id) WHERE effective_to IS NULL;

CREATE TABLE IF NOT EXISTS public.teacher_assignments (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  teacher_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  class_id UUID NOT NULL REFERENCES public.classes(id) ON DELETE CASCADE,
  assigned_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (teacher_id, class_id)
);

-- 2. Curriculum, Lessons, Question Bank & Isolated Answer Keys
CREATE TABLE IF NOT EXISTS public.topics (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  grade SMALLINT NOT NULL CHECK (grade IN (10, 11, 12)),
  code TEXT NOT NULL,
  title TEXT NOT NULL,
  sort_order INT NOT NULL DEFAULT 0,
  UNIQUE (grade, code)
);

CREATE TABLE IF NOT EXISTS public.lessons (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  topic_id UUID REFERENCES public.topics(id) ON DELETE SET NULL,
  grade SMALLINT NOT NULL CHECK (grade IN (10, 11, 12)),
  slug TEXT UNIQUE NOT NULL,
  title TEXT NOT NULL,
  summary TEXT NOT NULL DEFAULT 'Nắm vững kiến thức lí thuyết.',
  content_json JSONB NOT NULL DEFAULT '{}'::JSONB,  -- sections, keywords, mindmap, traps, flashcards
  source_citation TEXT,
  data_year SMALLINT,
  status TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft', 'pending_review', 'published', 'archived')),
  version INT NOT NULL DEFAULT 1,
  author_id UUID REFERENCES public.profiles(id),
  approved_by UUID REFERENCES public.profiles(id),
  approved_at TIMESTAMPTZ,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.assets (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  kind TEXT NOT NULL CHECK (kind IN ('atlat', 'map', 'chart', 'image', 'game_html', 'document')),
  title TEXT NOT NULL,
  storage_path TEXT NOT NULL,
  source_citation TEXT,
  data_year SMALLINT,
  is_simulated BOOLEAN NOT NULL DEFAULT false,
  uploaded_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.questions (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  code TEXT UNIQUE NOT NULL,
  q_type TEXT NOT NULL CHECK (q_type IN ('mcq', 'true_false', 'short_answer')),
  grade SMALLINT NOT NULL CHECK (grade IN (10, 11, 12)),
  topic_id UUID REFERENCES public.topics(id) ON DELETE SET NULL,
  cognitive_level TEXT NOT NULL CHECK (cognitive_level IN ('Nhận biết', 'Thông hiểu', 'Vận dụng')),
  status TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft', 'pending_review', 'published', 'archived')),
  current_version INT NOT NULL DEFAULT 1,
  is_reported BOOLEAN NOT NULL DEFAULT false,
  created_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.question_versions (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  question_id UUID NOT NULL REFERENCES public.questions(id) ON DELETE RESTRICT,
  version_no INT NOT NULL,
  stem TEXT NOT NULL,
  context_text TEXT,
  image_asset_id UUID REFERENCES public.assets(id),
  options_json JSONB,               -- MCQ options OR TF 4 statements (WITHOUT answer flags!)
  allow_shuffle BOOLEAN NOT NULL DEFAULT true,
  unit_label TEXT,                  -- For short_answer
  rounding_rule TEXT,               -- For short_answer
  source_citation TEXT,
  data_year SMALLINT,
  approved_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (question_id, version_no)
);

-- STRICTLY SEPARATED ANSWER KEYS: Students NEVER get SELECT permission on this table (T14)
CREATE TABLE IF NOT EXISTS public.answer_keys (
  question_version_id UUID PRIMARY KEY REFERENCES public.question_versions(id) ON DELETE CASCADE,
  correct_payload JSONB NOT NULL,   -- mcq: {"index": 1}; tf: {"a":true,"b":false,"c":true,"d":false}; sa: {"numeric":12.5,"accepted":["12,5","12.5"]}
  explanation TEXT NOT NULL DEFAULT '',
  solution_steps JSONB DEFAULT '[]'::JSONB,
  updated_by UUID REFERENCES public.profiles(id),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

-- 3. Exams, Frozen Versions & Assignments
CREATE TABLE IF NOT EXISTS public.exams (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  code TEXT UNIQUE NOT NULL,
  title TEXT NOT NULL,
  grade SMALLINT NOT NULL CHECK (grade IN (10, 11, 12)),
  duration_minutes SMALLINT NOT NULL DEFAULT 50 CHECK (duration_minutes BETWEEN 5 AND 180),
  mode TEXT NOT NULL DEFAULT 'exam' CHECK (mode IN ('practice', 'assignment', 'exam')),
  status TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft', 'pending_review', 'published', 'archived')),
  current_version INT NOT NULL DEFAULT 1,
  created_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.exam_versions (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  exam_id UUID NOT NULL REFERENCES public.exams(id) ON DELETE RESTRICT,
  version_no INT NOT NULL,
  duration_minutes SMALLINT NOT NULL DEFAULT 50,
  scoring_config JSONB NOT NULL DEFAULT '{"mcq_points":0.25,"tf_tiers":[0,0.10,0.25,0.50,1.00],"sa_points":0.25}'::JSONB,
  created_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (exam_id, version_no)
);

CREATE TABLE IF NOT EXISTS public.exam_items (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  exam_version_id UUID NOT NULL REFERENCES public.exam_versions(id) ON DELETE CASCADE,
  part_no SMALLINT NOT NULL CHECK (part_no IN (1, 2, 3)),
  sort_order INT NOT NULL,
  question_version_id UUID NOT NULL REFERENCES public.question_versions(id) ON DELETE RESTRICT,
  UNIQUE (exam_version_id, part_no, sort_order)
);

CREATE TABLE IF NOT EXISTS public.assignments (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  title TEXT NOT NULL,
  assignment_type TEXT NOT NULL CHECK (assignment_type IN ('ly-thuyet', 'trac-nghiem', 'dung-sai', 'tra-loi-ngan', 'de-thi')),
  exam_version_id UUID REFERENCES public.exam_versions(id),
  lesson_id UUID REFERENCES public.lessons(id),
  class_id UUID REFERENCES public.classes(id),
  opens_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  due_at TIMESTAMPTZ NOT NULL,
  max_attempts SMALLINT NOT NULL DEFAULT 1 CHECK (max_attempts >= 1),
  allow_late BOOLEAN NOT NULL DEFAULT true,
  reveal_solutions_mode TEXT NOT NULL DEFAULT 'after_submit' CHECK (reveal_solutions_mode IN ('after_submit', 'after_due', 'manual')),
  target_score NUMERIC(4,2) DEFAULT 7.00,
  created_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.assignment_recipients (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  assignment_id UUID NOT NULL REFERENCES public.assignments(id) ON DELETE CASCADE,
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  class_id_at_assign UUID REFERENCES public.classes(id),
  is_exempt BOOLEAN NOT NULL DEFAULT false,
  exempt_reason TEXT,
  UNIQUE (assignment_id, student_id)
);

-- 4. Exam Attempts, Drafts, Server-Side Results & Anti-Cheat Violations
CREATE TABLE IF NOT EXISTS public.attempts (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE RESTRICT,
  class_id_snapshot UUID REFERENCES public.classes(id),
  exam_version_id UUID NOT NULL REFERENCES public.exam_versions(id) ON DELETE RESTRICT,
  assignment_id UUID REFERENCES public.assignments(id) ON DELETE SET NULL,
  started_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  deadline_at TIMESTAMPTZ NOT NULL,
  submitted_at TIMESTAMPTZ,
  status TEXT NOT NULL DEFAULT 'in_progress' CHECK (status IN ('in_progress', 'submitted', 'expired_submitted', 'voided')),
  question_order JSONB NOT NULL DEFAULT '[]'::JSONB,
  violation_count INT NOT NULL DEFAULT 0,
  left_tab_since TIMESTAMPTZ,
  last_synced_at TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_attempts_student ON public.attempts(student_id, started_at DESC);
CREATE INDEX IF NOT EXISTS idx_attempts_exam_live ON public.attempts(exam_version_id, status);

CREATE TABLE IF NOT EXISTS public.attempt_answers (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  attempt_id UUID NOT NULL REFERENCES public.attempts(id) ON DELETE CASCADE,
  question_version_id UUID NOT NULL REFERENCES public.question_versions(id) ON DELETE RESTRICT,
  answer_payload JSONB NOT NULL,
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (attempt_id, question_version_id)
);

CREATE TABLE IF NOT EXISTS public.results (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  attempt_id UUID UNIQUE NOT NULL REFERENCES public.attempts(id) ON DELETE RESTRICT,
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE RESTRICT,
  exam_version_id UUID NOT NULL REFERENCES public.exam_versions(id) ON DELETE RESTRICT,
  score_cents INT NOT NULL CHECK (score_cents BETWEEN 0 AND 1000), -- Exact 1/100 score (e.g. 585 = 5.85/10)
  part1_cents INT NOT NULL DEFAULT 0,
  part2_cents INT NOT NULL DEFAULT 0,
  part3_cents INT NOT NULL DEFAULT 0,
  correct_count INT NOT NULL DEFAULT 0,
  total_count INT NOT NULL DEFAULT 0,
  is_late BOOLEAN NOT NULL DEFAULT false,
  graded_at TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_results_student ON public.results(student_id, graded_at DESC);

-- 5. Attendance, XP Ledger, Badges, Leaderboards
CREATE TABLE IF NOT EXISTS public.attendance (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  study_date DATE NOT NULL,          -- Asia/Ho_Chi_Minh date
  qualifying_source TEXT NOT NULL,   -- Must be a valid completed task, never bare login (T09)
  is_excused_absence BOOLEAN NOT NULL DEFAULT false,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (student_id, study_date)
);

CREATE TABLE IF NOT EXISTS public.xp_ledger (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  event_key TEXT UNIQUE NOT NULL,    -- Idempotency key preventing duplicate XP farming
  source_type TEXT NOT NULL CHECK (source_type IN ('attendance', 'theory', 'practice', 'on_time', 'mock_exam', 'high_score', 'mistake_fix', 'streak_milestone', 'adjustment')),
  xp_amount INT NOT NULL,
  bypass_daily_cap BOOLEAN NOT NULL DEFAULT false,
  study_date DATE NOT NULL DEFAULT (now() AT TIME ZONE 'Asia/Ho_Chi_Minh')::DATE,
  meta JSONB DEFAULT '{}'::JSONB,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_xp_ledger_student_date ON public.xp_ledger(student_id, study_date);

CREATE TABLE IF NOT EXISTS public.badges (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  badge_code TEXT NOT NULL,
  awarded_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (student_id, badge_code)
);

CREATE TABLE IF NOT EXISTS public.leaderboard_snapshots (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  period_type TEXT NOT NULL CHECK (period_type IN ('exam', 'week', 'month', 'class_competition')),
  period_key TEXT NOT NULL,
  scope_class_id UUID REFERENCES public.classes(id),
  payload JSONB NOT NULL,
  locked_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

-- 6. Personalization, Gradebook, Games, Alerts & Audit Logs
CREATE TABLE IF NOT EXISTS public.mistake_reviews (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  question_version_id UUID NOT NULL REFERENCES public.question_versions(id) ON DELETE CASCADE,
  error_reason TEXT,
  consecutive_correct SMALLINT NOT NULL DEFAULT 0,
  next_review_date DATE NOT NULL DEFAULT ((now() AT TIME ZONE 'Asia/Ho_Chi_Minh')::DATE + 1),
  status TEXT NOT NULL DEFAULT 'reviewing' CHECK (status IN ('reviewing', 'mastered')),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (student_id, question_version_id)
);

CREATE TABLE IF NOT EXISTS public.favorite_questions (
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  question_id UUID NOT NULL REFERENCES public.questions(id) ON DELETE CASCADE,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  PRIMARY KEY (student_id, question_id)
);

CREATE TABLE IF NOT EXISTS public.gradebook_entries (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  school_year_id UUID NOT NULL REFERENCES public.school_years(id) ON DELETE RESTRICT,
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE RESTRICT,
  col_key TEXT NOT NULL CHECK (col_key IN ('tx1', 'tx2', 'tx3', 'tx4', 'tx5', 'gk', 'ck')),
  score_cents INT CHECK (score_cents BETWEEN 0 AND 1000),
  source_exam_version_id UUID REFERENCES public.exam_versions(id),
  updated_by UUID REFERENCES public.profiles(id),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (school_year_id, student_id, col_key)
);

CREATE TABLE IF NOT EXISTS public.custom_games (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  title TEXT NOT NULL,
  grade TEXT NOT NULL DEFAULT '12',
  topic TEXT,
  source_type TEXT NOT NULL CHECK (source_type IN ('html', 'url', 'builtin')),
  asset_id UUID REFERENCES public.assets(id),
  external_url TEXT,
  icon TEXT DEFAULT '🎮',
  theme TEXT DEFAULT 'neon',
  description TEXT,
  plays INT NOT NULL DEFAULT 0,
  created_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.notifications (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  recipient_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  dedup_key TEXT UNIQUE,             -- Prevents duplicate reminders (T12)
  channel TEXT NOT NULL DEFAULT 'web' CHECK (channel IN ('web', 'email', 'zalo')),
  title TEXT NOT NULL,
  body TEXT NOT NULL,
  delivery_status TEXT NOT NULL DEFAULT 'sent' CHECK (delivery_status IN ('pending', 'sent', 'failed', 'read')),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.alert_cases (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  student_id UUID NOT NULL REFERENCES public.profiles(id) ON DELETE CASCADE,
  alert_type TEXT NOT NULL CHECK (alert_type IN ('inactive_1d', 'inactive_3d', 'inactive_5d', 'inactive_7d', 'low_score_3x', 'score_drop_3x', 'exam_violation')),
  severity TEXT NOT NULL CHECK (severity IN ('info', 'warning', 'urgent')),
  status TEXT NOT NULL DEFAULT 'open' CHECK (status IN ('open', 'snoozed', 'excused', 'closed')),
  teacher_note TEXT,
  resolved_by UUID REFERENCES public.profiles(id),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.audit_logs (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  actor_id UUID REFERENCES public.profiles(id),
  action TEXT NOT NULL,
  target_table TEXT NOT NULL,
  target_id TEXT,
  before_json JSONB,
  after_json JSONB,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS public.app_settings (
  key TEXT PRIMARY KEY,
  value_json JSONB NOT NULL,
  updated_by UUID REFERENCES public.profiles(id),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

INSERT INTO public.app_settings (key, value_json)
VALUES
  ('daily_xp_cap', '100'::JSONB),
  ('default_exam_duration_minutes', '50'::JSONB),
  ('timezone', '"Asia/Ho_Chi_Minh"'::JSONB)
ON CONFLICT (key) DO NOTHING;
