# Hướng dẫn Triển khai CSDL & Bảo mật Supabase (GEO MASTER 2027 — V2.0)

Tài liệu này giúp nhà trường / giáo viên kích hoạt **cơ sở dữ liệu PostgreSQL thật, xác thực phía máy chủ, phân quyền RLS (T01, T02), chấm điểm máy chủ ẩn đáp án (T14) và giám sát trực tiếp 200 điện thoại (T15)** chỉ trong 5 phút bằng gói **Supabase miễn phí**.

---

## Bước 1: Tạo dự án Supabase miễn phí
1. Truy cập [supabase.com](https://supabase.com) → **New Project** (chọn khu vực **Singapore** để tốc độ tại Việt Nam nhanh nhất).
2. Vào **Project Settings → API**, sao chép:
   - `Project URL` (VD: `https://xxxxxx.supabase.co`)
   - `anon public key` (chỉ dùng cho trình duyệt; **KHÔNG bao giờ dán `service_role` key vào frontend**).

## Bước 2: Chạy lần lượt 4 file SQL Migration (giữ nguyên toàn bộ dữ liệu thật)
Mở **Supabase Dashboard → SQL Editor → New Query**, dán và chạy tuần tự:
1. `supabase/migrations/001_v2_schema.sql` — Tạo toàn bộ bảng chuẩn hóa UUID, khóa ngoại, chỉ mục và ràng buộc chống trùng (`attendance`, `xp_ledger`, `results`).
2. `supabase/migrations/002_v2_rls_and_security.sql` — Bật **RLS mặc định từ chối** trên mọi bảng và tách tuyệt đối bảng `answer_keys` khỏi quyền đọc của học sinh (`T14`).
3. `supabase/migrations/003_v2_server_rpcs.sql` — Tạo các hàm máy chủ (`SECURITY DEFINER`): `v2_get_student_exam_payload`, `v2_start_exam_attempt`, `v2_save_attempt_draft`, `v2_submit_exam_attempt` (chấm 3 phần + chống nộp trùng + XP trần 100/ngày + chuyên cần theo nhiệm vụ thật), `v2_transfer_student_class`.
4. `supabase/seed_real_218_students.sql` — Di trú an toàn 5 lớp (`12A15`, `12A17`, `12A19`, `12A20`, `12D3`), danh sách 218 học sinh thật (buộc đổi mật khẩu lần đầu) và 6 bài Lý thuyết Địa 12 đã tải lên.

## Bước 3: Cấp tài khoản Giáo viên / Quản trị (không dùng mật khẩu công khai)
1. Vào **Supabase → Authentication → Users → Add User**, tạo tài khoản riêng cho Giáo viên (`Cô Trâm`) với mật khẩu mạnh.
2. Trong **SQL Editor**, gán quyền `teacher` và phân công 5 lớp cho tài khoản vừa tạo (thay `<TEACHER_UUID>` bằng UUID thực):
```sql
INSERT INTO public.profiles (id, school_id, role, full_name, must_change_password)
SELECT '<TEACHER_UUID>', id, 'teacher', 'Nguyễn Thị Ngọc Trâm', false
FROM public.schools WHERE code = 'GDTX-TMT'
ON CONFLICT (id) DO UPDATE SET role = 'teacher';

INSERT INTO public.teacher_assignments (teacher_id, class_id)
SELECT '<TEACHER_UUID>', c.id FROM public.classes c
ON CONFLICT (teacher_id, class_id) DO NOTHING;
```

## Bước 4: Nối Frontend vào Supabase
Mở file `js/config.js` và điền 2 khóa công khai:
```js
window.GEO_V2_CONFIG = {
  SUPABASE_URL: 'https://YOUR-PROJECT.supabase.co',
  SUPABASE_ANON_KEY: 'YOUR-ANON-PUBLIC-KEY',
  DEFAULT_EXAM_MINUTES: 50,
  DAILY_XP_CAP: 100,
  TIMEZONE: 'Asia/Ho_Chi_Minh'
};
```
Tải toàn bộ thư mục lên GitHub / Vercel → hệ thống tự chuyển từ chế độ *Xem thử cục bộ* sang **CSDL trực tuyến Supabase**.

## Bước 5: Xác minh bảo mật máy chủ (T01, T02, T14) & Rollback
- **Kiểm tra T14 (ẩn đáp án):** Đăng nhập bằng tài khoản học sinh → gọi `GET /rest/v1/answer_keys` → phải trả về `[]` (0 dòng).
- **Kiểm tra T01 (cô lập học sinh):** Học sinh A truy vấn `GET /rest/v1/results?student_id=eq.<UUID_HS_B>` → phải trả về `[]`.
- **Kiểm tra T02 (chặn tự nâng quyền):** Học sinh gọi `PATCH /rest/v1/profiles` với `{ "role": "teacher" }` → bị PostgreSQL RLS từ chối (`403`).
- **Sao lưu & Rollback:** Trước mỗi đợt nâng cấp, bật **Daily Backups** trên Supabase. Nếu cần gỡ các hàm RPC mà không làm mất dữ liệu bảng thật, chạy `supabase/migrations/004_rollback_v2.sql`.
