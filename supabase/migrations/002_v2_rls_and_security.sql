-- ============================================================================
-- GEO MASTER 2027 (V2.0) — Migration 002: Strict Row-Level Security (RLS)
-- Guarantees T01 (student isolation), T02 (teacher class scope & no role/XP tampering),
-- and T14 (answer keys NEVER exposed to student client queries).
-- ============================================================================

-- Helper functions running with controlled privileges
CREATE OR REPLACE FUNCTION public.v2_current_role()
RETURNS TEXT LANGUAGE sql STABLE SECURITY DEFINER SET search_path = public AS $$
  SELECT role FROM public.profiles WHERE id = auth.uid();
$$;

CREATE OR REPLACE FUNCTION public.v2_teacher_manages_student(p_student_id UUID)
RETURNS BOOLEAN LANGUAGE sql STABLE SECURITY DEFINER SET search_path = public AS $$
  SELECT EXISTS (
    SELECT 1
    FROM public.teacher_assignments ta
    JOIN public.class_memberships cm ON cm.class_id = ta.class_id
    WHERE ta.teacher_id = auth.uid()
      AND cm.student_id = p_student_id
  );
$$;

-- Enable RLS on every sensitive table (Default DENY)
ALTER TABLE public.profiles ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.classes ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.class_memberships ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.teacher_assignments ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.lessons ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.questions ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.question_versions ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.answer_keys ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.exams ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.exam_versions ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.exam_items ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.assignments ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.assignment_recipients ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.attempts ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.attempt_answers ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.results ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.attendance ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.xp_ledger ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.badges ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.mistake_reviews ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.favorite_questions ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.gradebook_entries ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.notifications ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.alert_cases ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.audit_logs ENABLE ROW LEVEL SECURITY;

-- 1. PROFILES: Student reads/updates safe fields on own row ONLY (cannot change role/status/student_code!)
DROP POLICY IF EXISTS profiles_self_read ON public.profiles;
CREATE POLICY profiles_self_read ON public.profiles
  FOR SELECT USING (
    id = auth.uid()
    OR public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(id))
  );

DROP POLICY IF EXISTS profiles_self_safe_update ON public.profiles;
CREATE POLICY profiles_self_safe_update ON public.profiles
  FOR UPDATE USING (id = auth.uid())
  WITH CHECK (
    id = auth.uid()
    AND role = (SELECT role FROM public.profiles WHERE id = auth.uid())
    AND status = (SELECT status FROM public.profiles WHERE id = auth.uid())
    AND student_code IS NOT DISTINCT FROM (SELECT student_code FROM public.profiles WHERE id = auth.uid())
  );

-- 2. ANSWER_KEYS: STRICT ZERO STUDENT ACCESS (T14)
-- Students can NEVER SELECT answer_keys; only teachers/admins or server RPCs after submit/reveal.
DROP POLICY IF EXISTS answer_keys_teacher_only ON public.answer_keys;
CREATE POLICY answer_keys_teacher_only ON public.answer_keys
  FOR ALL USING (public.v2_current_role() IN ('teacher', 'admin'))
  WITH CHECK (public.v2_current_role() IN ('teacher', 'admin'));

-- 3. PUBLISHED CONTENT (Lessons, Questions without keys, Exams)
DROP POLICY IF EXISTS lessons_read_published ON public.lessons;
CREATE POLICY lessons_read_published ON public.lessons
  FOR SELECT USING (status = 'published' OR public.v2_current_role() IN ('teacher', 'admin'));

DROP POLICY IF EXISTS lessons_teacher_manage ON public.lessons;
CREATE POLICY lessons_teacher_manage ON public.lessons
  FOR ALL USING (public.v2_current_role() IN ('teacher', 'admin'))
  WITH CHECK (public.v2_current_role() IN ('teacher', 'admin'));

DROP POLICY IF EXISTS questions_read_published ON public.questions;
CREATE POLICY questions_read_published ON public.questions
  FOR SELECT USING (status = 'published' OR public.v2_current_role() IN ('teacher', 'admin'));

DROP POLICY IF EXISTS qversions_read_published ON public.question_versions;
CREATE POLICY qversions_read_published ON public.question_versions
  FOR SELECT USING (
    public.v2_current_role() IN ('teacher', 'admin')
    OR EXISTS (SELECT 1 FROM public.questions q WHERE q.id = question_id AND q.status = 'published')
  );

-- 4. ATTEMPTS, ANSWERS & RESULTS: Strict student self-isolation (T01) + assigned teacher scope (T02)
DROP POLICY IF EXISTS attempts_isolation ON public.attempts;
CREATE POLICY attempts_isolation ON public.attempts
  FOR SELECT USING (
    student_id = auth.uid()
    OR public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(student_id))
  );

DROP POLICY IF EXISTS attempt_answers_isolation ON public.attempt_answers;
CREATE POLICY attempt_answers_isolation ON public.attempt_answers
  FOR SELECT USING (
    EXISTS (
      SELECT 1 FROM public.attempts a
      WHERE a.id = attempt_id
        AND (
          a.student_id = auth.uid()
          OR public.v2_current_role() = 'admin'
          OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(a.student_id))
        )
    )
  );

DROP POLICY IF EXISTS results_isolation ON public.results;
CREATE POLICY results_isolation ON public.results
  FOR SELECT USING (
    student_id = auth.uid()
    OR public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(student_id))
  );

-- 5. XP LEDGER & ATTENDANCE: Read-only for students (writes ONLY via SECURITY DEFINER RPCs — blocks T02 XP tampering!)
DROP POLICY IF EXISTS xp_ledger_read ON public.xp_ledger;
CREATE POLICY xp_ledger_read ON public.xp_ledger
  FOR SELECT USING (
    student_id = auth.uid()
    OR public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(student_id))
  );

DROP POLICY IF EXISTS attendance_read ON public.attendance;
CREATE POLICY attendance_read ON public.attendance
  FOR SELECT USING (
    student_id = auth.uid()
    OR public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(student_id))
  );

-- 6. MISTAKE REVIEWS & FAVORITES: Student self-managed
DROP POLICY IF EXISTS mistakes_self ON public.mistake_reviews;
CREATE POLICY mistakes_self ON public.mistake_reviews
  FOR ALL USING (student_id = auth.uid() OR public.v2_current_role() = 'admin')
  WITH CHECK (student_id = auth.uid() OR public.v2_current_role() = 'admin');

DROP POLICY IF EXISTS favorites_self ON public.favorite_questions;
CREATE POLICY favorites_self ON public.favorite_questions
  FOR ALL USING (student_id = auth.uid())
  WITH CHECK (student_id = auth.uid());

-- 7. GRADEBOOK, ALERTS, AUDIT LOGS: Teacher/Admin scoped
DROP POLICY IF EXISTS gradebook_read ON public.gradebook_entries;
CREATE POLICY gradebook_read ON public.gradebook_entries
  FOR SELECT USING (
    student_id = auth.uid()
    OR public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(student_id))
  );

DROP POLICY IF EXISTS gradebook_teacher_write ON public.gradebook_entries;
CREATE POLICY gradebook_teacher_write ON public.gradebook_entries
  FOR ALL USING (
    public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(student_id))
  )
  WITH CHECK (
    public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(student_id))
  );

DROP POLICY IF EXISTS alerts_teacher_scope ON public.alert_cases;
CREATE POLICY alerts_teacher_scope ON public.alert_cases
  FOR ALL USING (
    public.v2_current_role() = 'admin'
    OR (public.v2_current_role() = 'teacher' AND public.v2_teacher_manages_student(student_id))
  );

DROP POLICY IF EXISTS audit_logs_admin_teacher_read ON public.audit_logs;
CREATE POLICY audit_logs_admin_teacher_read ON public.audit_logs
  FOR SELECT USING (public.v2_current_role() IN ('teacher', 'admin'));
