-- ============================================================================
-- GEO MASTER 2027 (V2.0) — Migration 003: Server-Side Exam, Grading & XP RPCs
-- Implements: T04 (exact 5.85/10), T05 (12,5 == 12.5), T06 (idempotent submit &
-- draft save), T07 (server deadline clock), T08 (frozen versions + audit),
-- T09/T10 (valid-task attendance & 100 XP/day cap), T11 (class transfer history).
-- ============================================================================

-- 1. Safe Exam Payload (NEVER returns answer_keys! — T14)
CREATE OR REPLACE FUNCTION public.v2_get_student_exam_payload(p_exam_version_id UUID)
RETURNS JSONB LANGUAGE plpgsql SECURITY DEFINER SET search_path = public AS $$
DECLARE
  v_exam JSONB;
BEGIN
  IF auth.uid() IS NULL THEN
    RAISE EXCEPTION 'UNAUTHORIZED';
  END IF;

  SELECT jsonb_build_object(
    'exam_version_id', ev.id,
    'exam_id', e.id,
    'title', e.title,
    'grade', e.grade,
    'version_no', ev.version_no,
    'duration_minutes', ev.duration_minutes,
    'items', COALESCE((
      SELECT jsonb_agg(jsonb_build_object(
        'part_no', ei.part_no,
        'sort_order', ei.sort_order,
        'question_version_id', qv.id,
        'q_type', q.q_type,
        'cognitive_level', q.cognitive_level,
        'stem', qv.stem,
        'context_text', qv.context_text,
        'options', qv.options_json,
        'unit_label', qv.unit_label,
        'rounding_rule', qv.rounding_rule
      ) ORDER BY ei.part_no, ei.sort_order)
      FROM public.exam_items ei
      JOIN public.question_versions qv ON qv.id = ei.question_version_id
      JOIN public.questions q ON q.id = qv.question_id
      WHERE ei.exam_version_id = ev.id
    ), '[]'::JSONB)
  ) INTO v_exam
  FROM public.exam_versions ev
  JOIN public.exams e ON e.id = ev.exam_id
  WHERE ev.id = p_exam_version_id
    AND (e.status = 'published' OR public.v2_current_role() IN ('teacher', 'admin'));

  IF v_exam IS NULL THEN
    RAISE EXCEPTION 'EXAM_NOT_FOUND_OR_UNPUBLISHED';
  END IF;
  RETURN v_exam;
END;
$$;

-- 2. Start or Resume Exam Attempt (Server-Clock Enforced — T06, T07)
CREATE OR REPLACE FUNCTION public.v2_start_exam_attempt(
  p_exam_version_id UUID,
  p_assignment_id UUID DEFAULT NULL
)
RETURNS JSONB LANGUAGE plpgsql SECURITY DEFINER SET search_path = public AS $$
DECLARE
  v_uid UUID := auth.uid();
  v_existing public.attempts%ROWTYPE;
  v_dur INT;
  v_class_id UUID;
  v_new_id UUID;
BEGIN
  IF v_uid IS NULL THEN RAISE EXCEPTION 'UNAUTHORIZED'; END IF;

  -- Resume existing in-progress attempt so page reload NEVER extends deadline (T06/T07)
  SELECT * INTO v_existing
  FROM public.attempts
  WHERE student_id = v_uid
    AND exam_version_id = p_exam_version_id
    AND status = 'in_progress'
  ORDER BY started_at DESC
  LIMIT 1;

  IF FOUND THEN
    RETURN jsonb_build_object(
      'attempt_id', v_existing.id,
      'started_at', v_existing.started_at,
      'deadline_at', v_existing.deadline_at,
      'server_now', now(),
      'resumed', true
    );
  END IF;

  SELECT duration_minutes INTO v_dur FROM public.exam_versions WHERE id = p_exam_version_id;
  IF v_dur IS NULL THEN RAISE EXCEPTION 'EXAM_VERSION_NOT_FOUND'; END IF;

  SELECT class_id INTO v_class_id
  FROM public.class_memberships
  WHERE student_id = v_uid AND effective_to IS NULL
  ORDER BY effective_from DESC LIMIT 1;

  INSERT INTO public.attempts (student_id, class_id_snapshot, exam_version_id, assignment_id, started_at, deadline_at)
  VALUES (v_uid, v_class_id, p_exam_version_id, p_assignment_id, now(), now() + make_interval(mins => v_dur))
  RETURNING id INTO v_new_id;

  RETURN jsonb_build_object(
    'attempt_id', v_new_id,
    'started_at', now(),
    'deadline_at', now() + make_interval(mins => v_dur),
    'server_now', now(),
    'resumed', false
  );
END;
$$;

-- 3. Auto-Save Draft Answer (Rejects edits after deadline — T06, T07)
CREATE OR REPLACE FUNCTION public.v2_save_attempt_draft(
  p_attempt_id UUID,
  p_question_version_id UUID,
  p_answer_payload JSONB
)
RETURNS JSONB LANGUAGE plpgsql SECURITY DEFINER SET search_path = public AS $$
DECLARE
  v_att public.attempts%ROWTYPE;
BEGIN
  SELECT * INTO v_att FROM public.attempts WHERE id = p_attempt_id AND student_id = auth.uid();
  IF NOT FOUND THEN RAISE EXCEPTION 'ATTEMPT_NOT_FOUND'; END IF;
  IF v_att.status <> 'in_progress' THEN RAISE EXCEPTION 'ATTEMPT_ALREADY_CLOSED'; END IF;
  IF now() > v_att.deadline_at + INTERVAL '5 seconds' THEN RAISE EXCEPTION 'ATTEMPT_EXPIRED'; END IF;

  INSERT INTO public.attempt_answers (attempt_id, question_version_id, answer_payload, updated_at)
  VALUES (p_attempt_id, p_question_version_id, p_answer_payload, now())
  ON CONFLICT (attempt_id, question_version_id)
  DO UPDATE SET answer_payload = EXCLUDED.answer_payload, updated_at = now();

  UPDATE public.attempts SET last_synced_at = now() WHERE id = p_attempt_id;
  RETURN jsonb_build_object('saved', true, 'synced_at', now());
END;
$$;

-- 4. Helper: Normalize Short Answer (12,5 == 12.5, rejects ambiguous/wrong — T05)
CREATE OR REPLACE FUNCTION public.v2_check_short_answer(p_raw TEXT, p_key JSONB)
RETURNS BOOLEAN LANGUAGE plpgsql IMMUTABLE AS $$
DECLARE
  v_norm TEXT;
  v_num NUMERIC;
  v_target NUMERIC;
BEGIN
  IF p_raw IS NULL OR btrim(p_raw) = '' THEN RETURN false; END IF;
  v_norm := replace(btrim(p_raw), ' ', '');
  -- Reject ambiguous thousand separators like 1,234.5 or 1.234,5
  IF v_norm ~ '^[+-]?[0-9]{1,3}([.,][0-9]{3})+[.,][0-9]+$' THEN RETURN false; END IF;
  v_norm := replace(v_norm, ',', '.');

  IF p_key ? 'numeric' AND p_key->>'numeric' IS NOT NULL THEN
    BEGIN
      v_num := v_norm::NUMERIC;
      v_target := (p_key->>'numeric')::NUMERIC;
      IF abs(v_num - v_target) <= 0.0001 THEN RETURN true; END IF;
    EXCEPTION WHEN OTHERS THEN
      -- Fall through to accepted text list
    END;
  END IF;

  IF p_key ? 'accepted' THEN
    RETURN EXISTS (
      SELECT 1 FROM jsonb_array_elements_text(p_key->'accepted') elem
      WHERE lower(replace(btrim(elem), ',', '.')) = lower(v_norm)
    );
  END IF;
  RETURN false;
END;
$$;

-- 5. Grant XP with Daily Cap (100/day) & Anti-Duplicate event_key (T09, T10)
CREATE OR REPLACE FUNCTION public.v2_award_xp(
  p_student_id UUID,
  p_event_key TEXT,
  p_source_type TEXT,
  p_amount INT,
  p_bypass_cap BOOLEAN DEFAULT false
)
RETURNS INT LANGUAGE plpgsql SECURITY DEFINER SET search_path = public AS $$
DECLARE
  v_today DATE := (now() AT TIME ZONE 'Asia/Ho_Chi_Minh')::DATE;
  v_cap INT := 100;
  v_used INT := 0;
  v_grant INT := GREATEST(0, p_amount);
BEGIN
  IF EXISTS (SELECT 1 FROM public.xp_ledger WHERE event_key = p_event_key) THEN
    RETURN 0; -- Idempotent anti-duplicate guard
  END IF;

  SELECT COALESCE((value_json)::INT, 100) INTO v_cap FROM public.app_settings WHERE key = 'daily_xp_cap';
  IF NOT p_bypass_cap THEN
    SELECT COALESCE(SUM(xp_amount), 0) INTO v_used
    FROM public.xp_ledger
    WHERE student_id = p_student_id AND study_date = v_today AND bypass_daily_cap = false;
    v_grant := LEAST(v_grant, GREATEST(0, v_cap - v_used));
  END IF;

  IF v_grant > 0 THEN
    INSERT INTO public.xp_ledger (student_id, event_key, source_type, xp_amount, bypass_daily_cap, study_date)
    VALUES (p_student_id, p_event_key, p_source_type, v_grant, p_bypass_cap, v_today)
    ON CONFLICT (event_key) DO NOTHING;
  END IF;
  RETURN v_grant;
END;
$$;

-- 6. Server-Side Idempotent Exam Submit & Exact Grading (T04, T05, T06, T09)
CREATE OR REPLACE FUNCTION public.v2_submit_exam_attempt(p_attempt_id UUID)
RETURNS JSONB LANGUAGE plpgsql SECURITY DEFINER SET search_path = public AS $$
DECLARE
  v_att public.attempts%ROWTYPE;
  v_existing_res public.results%ROWTYPE;
  v_p1_cents INT := 0;
  v_p2_cents INT := 0;
  v_p3_cents INT := 0;
  v_right INT := 0;
  v_total INT := 0;
  v_item RECORD;
  v_ans JSONB;
  v_tf_ok INT;
  v_tf_pts INT;
  v_total_cents INT;
  v_today DATE := (now() AT TIME ZONE 'Asia/Ho_Chi_Minh')::DATE;
  v_xp_earned INT := 0;
BEGIN
  SELECT * INTO v_att FROM public.attempts WHERE id = p_attempt_id AND student_id = auth.uid() FOR UPDATE;
  IF NOT FOUND THEN RAISE EXCEPTION 'ATTEMPT_NOT_FOUND'; END IF;

  -- Idempotent guard: second submit returns existing result with 0 extra XP (T06)
  IF v_att.status IN ('submitted', 'expired_submitted') THEN
    SELECT * INTO v_existing_res FROM public.results WHERE attempt_id = p_attempt_id;
    RETURN jsonb_build_object(
      'idempotent_replay', true,
      'score', v_existing_res.score_cents / 100.0,
      'part1', v_existing_res.part1_cents / 100.0,
      'part2', v_existing_res.part2_cents / 100.0,
      'part3', v_existing_res.part3_cents / 100.0,
      'xp_earned', 0
    );
  END IF;

  FOR v_item IN
    SELECT ei.part_no, ei.question_version_id, q.q_type, ak.correct_payload
    FROM public.exam_items ei
    JOIN public.question_versions qv ON qv.id = ei.question_version_id
    JOIN public.questions q ON q.id = qv.question_id
    JOIN public.answer_keys ak ON ak.question_version_id = qv.id
    WHERE ei.exam_version_id = v_att.exam_version_id
  LOOP
    v_total := v_total + 1;
    SELECT answer_payload INTO v_ans
    FROM public.attempt_answers
    WHERE attempt_id = p_attempt_id AND question_version_id = v_item.question_version_id;

    IF v_item.q_type = 'mcq' THEN
      IF v_ans IS NOT NULL AND (v_ans->>'index')::INT = (v_item.correct_payload->>'index')::INT THEN
        v_p1_cents := v_p1_cents + 25;
        v_right := v_right + 1;
      ELSE
        INSERT INTO public.mistake_reviews (student_id, question_version_id, consecutive_correct, next_review_date, status)
        VALUES (v_att.student_id, v_item.question_version_id, 0, v_today + 1, 'reviewing')
        ON CONFLICT (student_id, question_version_id) DO UPDATE SET consecutive_correct = 0, status = 'reviewing', next_review_date = v_today + 1, updated_at = now();
      END IF;

    ELSIF v_item.q_type = 'true_false' THEN
      v_tf_ok := 0;
      IF v_ans IS NOT NULL THEN
        IF v_ans ? 'a' AND (v_ans->>'a')::BOOLEAN = (v_item.correct_payload->>'a')::BOOLEAN THEN v_tf_ok := v_tf_ok + 1; END IF;
        IF v_ans ? 'b' AND (v_ans->>'b')::BOOLEAN = (v_item.correct_payload->>'b')::BOOLEAN THEN v_tf_ok := v_tf_ok + 1; END IF;
        IF v_ans ? 'c' AND (v_ans->>'c')::BOOLEAN = (v_item.correct_payload->>'c')::BOOLEAN THEN v_tf_ok := v_tf_ok + 1; END IF;
        IF v_ans ? 'd' AND (v_ans->>'d')::BOOLEAN = (v_item.correct_payload->>'d')::BOOLEAN THEN v_tf_ok := v_tf_ok + 1; END IF;
      END IF;
      v_tf_pts := CASE v_tf_ok WHEN 1 THEN 10 WHEN 2 THEN 25 WHEN 3 THEN 50 WHEN 4 THEN 100 ELSE 0 END;
      v_p2_cents := v_p2_cents + v_tf_pts;
      IF v_tf_ok = 4 THEN v_right := v_right + 1; END IF;

    ELSIF v_item.q_type = 'short_answer' THEN
      IF v_ans IS NOT NULL AND public.v2_check_short_answer(v_ans->>'text', v_item.correct_payload) THEN
        v_p3_cents := v_p3_cents + 25;
        v_right := v_right + 1;
      END IF;
    END IF;
  END LOOP;

  v_total_cents := LEAST(1000, v_p1_cents + v_p2_cents + v_p3_cents);

  UPDATE public.attempts
  SET status = CASE WHEN now() > deadline_at THEN 'expired_submitted' ELSE 'submitted' END,
      submitted_at = now()
  WHERE id = p_attempt_id;

  INSERT INTO public.results (attempt_id, student_id, exam_version_id, score_cents, part1_cents, part2_cents, part3_cents, correct_count, total_count)
  VALUES (p_attempt_id, v_att.student_id, v_att.exam_version_id, v_total_cents, v_p1_cents, v_p2_cents, v_p3_cents, v_right, v_total);

  -- Record valid daily attendance (ONLY on task completion, once per day — T09)
  INSERT INTO public.attendance (student_id, study_date, qualifying_source)
  VALUES (v_att.student_id, v_today, 'exam:' || p_attempt_id::TEXT)
  ON CONFLICT (student_id, study_date) DO NOTHING;

  v_xp_earned := v_xp_earned + public.v2_award_xp(v_att.student_id, 'att:' || v_att.student_id || ':' || v_today, 'attendance', 5, false);
  v_xp_earned := v_xp_earned + public.v2_award_xp(v_att.student_id, 'exam:' || v_att.student_id || ':' || v_att.exam_version_id, 'mock_exam', 30, false);
  IF v_total_cents = 1000 THEN
    v_xp_earned := v_xp_earned + public.v2_award_xp(v_att.student_id, 'score:' || v_att.student_id || ':' || v_att.exam_version_id, 'high_score', 20, false);
  ELSIF v_total_cents >= 800 THEN
    v_xp_earned := v_xp_earned + public.v2_award_xp(v_att.student_id, 'score:' || v_att.student_id || ':' || v_att.exam_version_id, 'high_score', 10, false);
  END IF;

  RETURN jsonb_build_object(
    'idempotent_replay', false,
    'score', v_total_cents / 100.0,
    'part1', v_p1_cents / 100.0,
    'part2', v_p2_cents / 100.0,
    'part3', v_p3_cents / 100.0,
    'correct_count', v_right,
    'total_count', v_total,
    'xp_earned', v_xp_earned
  );
END;
$$;

-- 7. Transfer Student Class Preserving Historical Attempts & Results (T11)
CREATE OR REPLACE FUNCTION public.v2_transfer_student_class(
  p_student_id UUID,
  p_new_class_id UUID,
  p_reason TEXT DEFAULT 'Chuyển lớp'
)
RETURNS VOID LANGUAGE plpgsql SECURITY DEFINER SET search_path = public AS $$
DECLARE
  v_today DATE := (now() AT TIME ZONE 'Asia/Ho_Chi_Minh')::DATE;
  v_old_class UUID;
BEGIN
  IF public.v2_current_role() NOT IN ('teacher', 'admin') THEN RAISE EXCEPTION 'FORBIDDEN'; END IF;

  SELECT class_id INTO v_old_class
  FROM public.class_memberships
  WHERE student_id = p_student_id AND effective_to IS NULL
  LIMIT 1;

  UPDATE public.class_memberships
  SET effective_to = v_today
  WHERE student_id = p_student_id AND effective_to IS NULL;

  INSERT INTO public.class_memberships (student_id, class_id, effective_from, transfer_reason, created_by)
  VALUES (p_student_id, p_new_class_id, v_today, p_reason, auth.uid());

  INSERT INTO public.audit_logs (actor_id, action, target_table, target_id, before_json, after_json)
  VALUES (
    auth.uid(), 'transfer_class', 'class_memberships', p_student_id::TEXT,
    jsonb_build_object('class_id', v_old_class),
    jsonb_build_object('class_id', p_new_class_id, 'reason', p_reason)
  );
END;
$$;
