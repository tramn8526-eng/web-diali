# 🗺️ Địa Lí THPT — Nền tảng Học, Ôn thi TN THPT & Atlat Tương tác

Website học và ôn thi môn **Địa lí THPT (lớp 10, 11, 12)** xây dựng trên nền **HTML / CSS / JavaScript thuần** — chạy mượt ngay khi mở cục bộ và tương thích 100% với **GitHub Pages** (không cần cài đặt server hay build phức tạp).

## ✨ Các tính năng chính

1. **Trang chủ**:
   - Banner vinh danh **"Học sinh xuất sắc tuần này"** (tự động đồng bộ Top 1 tuần + huy hiệu).
   - Trạng thái chuyên cần hôm nay, chuỗi streak, bài chưa hoàn thành và lối tắt vào 7 phân hệ.
2. **📘 Lý thuyết (Địa 10 · Địa 11 · ⭐ Địa 12)**:
   - Tóm tắt chuyên đề trọng tâm, **Từ khóa vàng**, **"Mẹo nhớ nhanh"**, **Sơ đồ tư duy (Mindmap)**, **Bài giảng tóm tắt 3–5 phút**.
   - Công cụ **Highlight** tô vàng trực tiếp trên bài học & **Ghi chú cá nhân** (tự động lưu trình duyệt).
   - Nút **"Luyện tập ngay"** dẫn thẳng tới bộ câu hỏi của chuyên đề đó.
3. **📝 Trắc nghiệm (4 lựa chọn) & Đề thi thử TN THPT**:
   - Phân loại theo khối 10/11/12, chuyên đề và 3 mức độ **Nhận biết – Thông hiểu – Vận dụng**.
   - 2 chế độ: **Luyện tập** (xem đáp án ngay) và **Thi thử** (đồng hồ đếm ngược, chấm điểm tự động).
   - Tích hợp **Đề thi thử TN THPT trọn bộ 3 phần** theo ma trận Bộ GD&ĐT.
   - **Thống kê cá nhân theo chuyên đề** kèm **gợi ý ôn tập** tự động.
4. **⚖️ Đúng / Sai (4 nhận định a, b, c, d)**:
   - Toggle Đúng/Sai trực quan, tô màu xanh/đỏ khi chấm và giải thích từng ý.
   - Tính điểm chuẩn Bộ GD: **1 ý = 0.1đ · 2 ý = 0.25đ · 3 ý = 0.5đ · 4 ý = 1.0đ**.
5. **🧮 Bài tập Trả lời ngắn**:
   - Dạng tính mật độ dân số, tỉ trọng, tốc độ tăng trưởng, nhiệt độ theo độ cao, đọc Atlat, nhận diện vùng.
   - Nhận diện linh hoạt nhiều cách viết (VD: `55,6` / `55.6` / `55,6%`) kèm **hướng dẫn giải từng bước**.
6. **🗺️ Kho hình ảnh (Atlat số hóa & Biểu đồ tương tác)**:
   - **Atlat số hóa** 6 trang chuyên đề: phóng to/thu nhỏ, kéo thả (pan/zoom), tìm kiếm theo trang và **Bài tập đọc Atlat (Hotspot)** gắn trực tiếp trên bản đồ.
   - **4 dạng Biểu đồ tương tác** (Cột, Đường, Tròn, Miền) có tooltip số liệu khi di chuột + bảng số liệu gốc & nhận xét nhanh.
7. **🎓 Hệ thống Học sinh**:
   - **Điểm danh chuyên cần**: +1đ đúng hạn, +5đ thưởng chuỗi 7 ngày, +2đ hoàn thành bài tập đúng hạn + lịch sử điểm danh 28 ngày.
   - **Bảng xếp hạng Top 10** (Theo bài / Theo tuần / Theo tháng) & **Huy hiệu động** (*Chiến binh Atlat*, *Vua biểu đồ*, *Streak 30 ngày*...).
   - **Danh sách chưa làm bài** kèm chuông nhắc nhở trên thanh điều hướng.
8. **👩‍🏫 Hệ thống Giáo viên**:
   - Quản lý lớp & học sinh, giao bài tập mới kèm hạn chót & kênh nhắc (Web / Zalo OA / Email / SMS).
   - Theo dõi danh sách chưa hoàn thành, gửi/sao chép tin nhắn nhắc nhở tự động.
   - **Xuất báo cáo Excel (`.xls`)** mở chuẩn tiếng Việt trong Microsoft Excel & sao lưu/khôi phục JSON.

---

## 🚀 Cách xuất bản lên Vercel (`*.vercel.app`) — Nhanh nhất (tự động đồng bộ GitHub)

Vì đây là web HTML/CSS/JS thuần, Vercel nhận diện và chạy ngay trong khoảng 15–30 giây mà không cần cấu hình phức tạp:

1. **Đưa mã nguồn lên GitHub** (tạo repository mới, ví dụ `dia-li-thpt`, rồi tải các file `index.html`, `vercel.json`, `css/`, `js/` lên — hoặc dùng lệnh Git bên dưới).
2. Truy cập [vercel.com](https://vercel.com/) → đăng nhập bằng tài khoản **GitHub** của bạn.
3. Bấm **Add New… → Project** → chọn repository `dia-li-thpt` → bấm **Import**.
4. Giữ nguyên cài đặt mặc định (**Framework Preset: Other**, Build Command để trống, Output Directory để trống) → bấm **Deploy**.
5. Sau khoảng 20 giây, bạn sẽ có ngay địa chỉ `https://<ten-du-an>.vercel.app`. Mỗi lần bạn cập nhật code trên GitHub, Vercel sẽ tự động cập nhật web!

> 💡 **Mẹo:** Bạn có thể đổi tên miền phụ `*.vercel.app` tùy thích trong **Project → Settings → Domains**.

---

## 🌐 Hoặc dùng GitHub Pages (3 bước)

### Bước 1: Tạo Repository trên GitHub
1. Đăng nhập [GitHub](https://github.com/) → bấm nút **New** để tạo repository mới (ví dụ đặt tên: `dia-li-thpt`).
2. Chọn chế độ **Public** → bấm **Create repository**.

### Bước 2: Đẩy mã nguồn từ thư mục `D:\Du_an_web` lên GitHub
Mở PowerShell tại thư mục `D:\Du_an_web` và chạy lần lượt:

```powershell
git init
git add index.html css js README.md .nojekyll .gitignore
git commit -m "Khoi tao web hoc Dia li THPT"
git branch -M main
git remote add origin https://github.com/<TEN-TAI-KHOAN-CUA-BAN>/dia-li-thpt.git
git push -u origin main
```

### Bước 3: Bật GitHub Pages
1. Vào repository vừa tạo trên GitHub → chọn tab **Settings** → mục **Pages** (cột bên trái).
2. Ở phần **Build and deployment → Branch**, chọn `main` và thư mục `/ (root)` → bấm **Save**.
3. Đợi khoảng 1–2 phút, truy cập trang web tại địa chỉ:
   `https://<TEN-TAI-KHOAN-CUA-BAN>.github.io/dia-li-thpt/`

---

## 📁 Cấu trúc thư mục

```text
Du_an_web/
├── index.html               # Trang chính (HTML thuần chuẩn Vercel & GitHub Pages)
├── vercel.json              # Cấu hình URL gọn đẹp cho Vercel (*.vercel.app)
├── .nojekyll                # Tắt Jekyll để GitHub Pages phục vụ file tĩnh trực tiếp
├── README.md                # Hướng dẫn sử dụng & triển khai GitHub Pages
├── css/
│   └── styles.css           # Giao diện responsive, hiệu ứng & hệ thống màu
└── js/
    ├── data-theory.js       # Nội dung Lý thuyết Địa 10, 11, 12 + Mindmap + Mẹo nhớ
    ├── data-questions.js    # Ngân hàng câu hỏi Trắc nghiệm, Đúng/Sai, Trả lời ngắn
    ├── data-atlas-charts.js # Bản đồ Atlat vector SVG (Hotspot) & dữ liệu 4 biểu đồ
    ├── data-school.js       # Quản lý Học sinh, Điểm danh, BXH, Giao bài (localStorage)
    └── app.js               # Điều hướng & logic tương tác toàn hệ thống
```
