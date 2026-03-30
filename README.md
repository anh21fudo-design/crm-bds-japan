# Japan Real Estate Client Manager - Supabase + Netlify

App CRM bất động sản ở Nhật dành cho quản lý khách thuê / mua nhà.

## Bản này khác gì bản cũ?

- Dữ liệu **không còn lưu ở localStorage** nữa.
- Dữ liệu lưu trên **Supabase Postgres**.
- Frontend deploy lên **Netlify**.
- Có **đăng nhập bằng email magic link**.
- Mỗi người đăng nhập chỉ thấy dữ liệu của chính họ nhờ **Row Level Security (RLS)**.

---

## 1) Chạy local

### Yêu cầu
- Node.js 18+

### Cài đặt
```bash
npm install
```

### Tạo file môi trường
Tạo file `.env.local` ở thư mục gốc:

```env
VITE_SUPABASE_URL=https://YOUR-PROJECT.supabase.co
VITE_SUPABASE_ANON_KEY=YOUR_SUPABASE_PUBLISHABLE_OR_ANON_KEY
```

### Chạy app
```bash
npm run dev
```

Mở trình duyệt tại:
- `http://localhost:5173`

---

## 2) Tạo project Supabase

### Bước A - Tạo project
- Vào Supabase Dashboard
- Tạo project mới

### Bước B - Tạo bảng
- Vào **SQL Editor**
- Mở file `supabase/schema.sql`
- Copy toàn bộ nội dung và chạy

File này sẽ tạo:
- bảng `public.clients`
- trigger `updated_at`
- index
- RLS policies cho từng user

### Bước C - Lấy biến môi trường
Trong Supabase Dashboard, lấy:
- **Project URL**
- **Publishable / anon key**

Điền vào `.env.local` hoặc Netlify environment variables:
- `VITE_SUPABASE_URL`
- `VITE_SUPABASE_ANON_KEY`

> Không dùng `service_role` ở frontend.

---

## 3) Cấu hình đăng nhập email magic link

Trong Supabase Dashboard:

### Auth > URL Configuration
Cấu hình:
- **Site URL**: domain Netlify của bạn, ví dụ `https://ten-app.netlify.app`
- **Redirect URLs**:
  - `http://localhost:5173`
  - `https://ten-app.netlify.app`

### Auth > Providers
- Bật **Email**
- Magic link / OTP email giữ mặc định là được

---

## 4) Deploy lên Netlify

### Cách 1 - qua GitHub
1. Đẩy source code này lên GitHub
2. Vào Netlify
3. Add new site / Import from Git
4. Chọn repo
5. Netlify tự nhận Vite

Nếu cần, cấu hình build:
- Build command: `npm run build`
- Publish directory: `dist`

### Cách 2 - local rồi deploy
Bạn cũng có thể build local:
```bash
npm run build
```
Sau đó upload thư mục `dist`

### Environment variables trên Netlify
Trong Netlify:
- **Project configuration > Environment variables**
- Thêm:
  - `VITE_SUPABASE_URL`
  - `VITE_SUPABASE_ANON_KEY`

Sau khi thêm biến, **deploy lại site**.

---

## 5) Cách hoạt động bảo mật

- Frontend dùng `@supabase/supabase-js`
- User đăng nhập bằng email magic link
- Dữ liệu khách gắn với `user_id = auth.users.id`
- RLS policy chỉ cho phép:
  - xem dữ liệu của chính mình
  - thêm dữ liệu của chính mình
  - sửa dữ liệu của chính mình
  - xóa dữ liệu của chính mình

---

## 6) Cấu trúc quan trọng

- `src/App.jsx` → giao diện chính
- `src/lib/supabase.js` → khởi tạo Supabase client
- `supabase/schema.sql` → SQL tạo bảng + policy
- `.env.example` → mẫu biến môi trường
- `netlify.toml` → build config cho Netlify

---

## 7) Tính năng đang có

- Quản lý khách hàng bất động sản
- Nguồn khách, visa, quốc tịch, công ty làm việc
- Khu vực tìm nhà, ga mong muốn, ga đi làm
- Gợi ý tuyến Kanto và chấm điểm commute
- Trạng thái hồ sơ / ngày vào nhà
- Checklist điện / nước / gas
- Xuất Excel
- Tạo Google Calendar link
- Tổng hợp hoa hồng theo khách / đối tác

---

## 8) Nâng cấp tiếp theo nếu muốn

- Đăng nhập Google thay vì magic link
- Nhiều nhân viên cùng dùng một workspace
- Phân quyền admin / staff
- Đồng bộ nhắc việc thật bằng Edge Functions hoặc cron
- Upload file hồ sơ khách lên Supabase Storage
