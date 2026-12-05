-- ============================================================================
-- GEO MASTER 2027 (V2.0) — Migration 004: Safe Rollback Script
-- WARNING: Only run on STAGING or after taking a verified full database backup!
-- Never drop production student data without an approved backup snapshot.
-- ============================================================================

-- Step 1: Drop V2.0 server RPC functions first (non-destructive to data)
DROP FUNCTION IF EXISTS public.v2_transfer_student_class(UUID, UUID, TEXT);
DROP FUNCTION IF EXISTS public.v2_submit_exam_attempt(UUID);
DROP FUNCTION IF EXISTS public.v2_award_xp(UUID, TEXT, TEXT, INT, BOOLEAN);
DROP FUNCTION IF EXISTS public.v2_check_short_answer(TEXT, JSONB);
DROP FUNCTION IF EXISTS public.v2_save_attempt_draft(UUID, UUID, JSONB);
DROP FUNCTION IF EXISTS public.v2_start_exam_attempt(UUID, UUID);
DROP FUNCTION IF EXISTS public.v2_get_student_exam_payload(UUID);
DROP FUNCTION IF EXISTS public.v2_teacher_manages_student(UUID);
DROP FUNCTION IF EXISTS public.v2_current_role();

-- Step 2 (Staging-only full table teardown — commented out for production safety):
-- Uncomment ONLY if rolling back a fresh staging install with zero live attempts.
/*
DROP TABLE IF EXISTS
  public.app_settings, public.audit_logs, public.alert_cases, public.notifications,
  public.custom_games, public.gradebook_entries, public.favorite_questions,
  public.mistake_reviews, public.leaderboard_snapshots, public.badges,
  public.xp_ledger, public.attendance, public.results, public.attempt_answers,
  public.attempts, public.assignment_recipients, public.assignments,
  public.exam_items, public.exam_versions, public.exams, public.answer_keys,
  public.question_versions, public.questions, public.assets, public.lessons,
  public.topics, public.teacher_assignments, public.class_memberships,
  public.profiles, public.classes, public.school_years, public.schools
CASCADE;
*/
