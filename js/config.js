/**
 * GEO MASTER 2027 (V2.0) — Cấu hình kết nối máy chủ & tham số hệ thống
 * ----------------------------------------------------------------------
 * HƯỚNG DẪN: Sau khi tạo dự án miễn phí tại https://supabase.com và chạy
 * các file migration trong thư mục supabase/migrations/, điền SUPABASE_URL
 * và SUPABASE_ANON_KEY vào bên dưới.
 * TUYỆT ĐỐI KHÔNG dán service_role key vào file này!
 */
window.GEO_V2_CONFIG = {
  APP_NAME: 'GEO MASTER 2027 — Địa Lí THPT',
  VERSION: '2.0.0',
  TIMEZONE: 'Asia/Ho_Chi_Minh',
  SUPABASE_URL: '',       // VD: 'https://your-project.supabase.co'
  SUPABASE_ANON_KEY: '',  // Public anon key từ Supabase Dashboard → Project Settings → API
  DEFAULT_EXAM_MINUTES: 35, // Có thể đổi 35 hoặc 50 phút trong Cấu hình Giáo viên
  DAILY_XP_CAP: 100
};
