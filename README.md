# Funny Kids & Playmore – Đặt vé trực tuyến

Trang: https://online.manhnt-vh.workers.dev

Trình duyệt → Cloudflare Worker (`/api/rpc`) → Apps Script (`doPost`) → Google Sheets.

| Thư mục | Nội dung |
|---|---|
| `public/` | Giao diện đặt vé |
| `src/index.js` | Worker chuyển tiếp API |
| `apps-script/` | Mã dán vào dự án Apps Script |
| `test/` | Kiểm thử Worker (`npm test`) |

**Để kho ở chế độ Private**: `Code.gs` chứa ID bảng tính và số tài khoản nhận tiền.

## 1. Tạo chuỗi bí mật
Chạy `openssl rand -hex 32` (hoặc tự đặt chuỗi ngẫu nhiên dài). Không ghi chuỗi này vào mã nguồn.

## 2. Apps Script
1. Trong dự án hiện tại, tạo tệp `Api` và dán nội dung `apps-script/Api.gs`. `Code.gs` giữ nguyên.
2. Project Settings → Script properties → thêm `API_SECRET` = chuỗi ở bước 1.
3. Deploy → Manage deployments → Edit → Version: **New version**; Execute as: **Me**;
   Who has access: **Anyone** → Deploy. Sửa bản triển khai cũ thì URL `/exec` không đổi.

## 3. Đẩy lên GitHub
Tạo kho trống, Private, tên `online` trên GitHub, rồi trong thư mục dự án:

    git init -b main
    git add .
    git commit -m "Trang dat ve online"
    git remote add origin https://github.com/TEN_TAI_KHOAN/online.git
    git push -u origin main

## 4. Triển khai Worker
    npm install
    npx wrangler login
    npx wrangler deploy
    npx wrangler secret put API_SECRET

Tên Worker là `online` nên địa chỉ là `online.<subdomain>.workers.dev` (tài khoản phải có subdomain `manhnt-vh`).

Muốn tự triển khai mỗi lần push: Cloudflare dashboard → Workers & Pages → `online` → Settings → Builds → kết nối kho GitHub.

## 5. Kiểm tra
Mở trang: danh sách trung tâm phải hiện ra. Tạo thử một đơn, thấy mã QR rồi bấm Hủy.

## Chạy thử trên máy
Tạo tệp `.dev.vars` (đã được `.gitignore`) chứa `API_SECRET=...`, rồi `npm run dev`.
Lưu ý: chạy thử vẫn gọi Apps Script thật.
