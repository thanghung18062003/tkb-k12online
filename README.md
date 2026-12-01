# Phần mềm Hỗ trợ Nhập Thời Khóa Biểu K12Online (THPT Đa Phước)

Ứng dụng web chạy hoàn toàn trên trình duyệt (không cần máy chủ, dữ liệu Excel không gửi ra ngoài), hỗ trợ đọc thời khóa biểu từ sheet **`HS`** của trường và tự động điền vào file mẫu import K12Online (giữ nguyên 100% hộp thả `Data Validation` và định dạng có sẵn).

## Tính năng chính
- **Tải lên 2 file Excel**:
  1. File mẫu import K12Online (`.xlsx`) tải về từ trang K12Online sau khi chọn tất cả các lớp.
  2. File Thời khóa biểu của trường (`.xlsx` / `.xls`), tự động đọc sheet `HS`.
- **Áp dụng đúng quy tắc môn học**:
  - `TNHN` ở 2 tiết đầu buổi sáng Thứ 2 → `Hoạt động trải nghiệm, hướng nghiệp 2`.
  - `TNHN` ở các tiết khác → `Hoạt động trải nghiệm, hướng nghiệp`.
  - Tự kiểm tra hộp thả từng lớp trong file K12 (nếu lớp nào không có `Hoạt động trải nghiệm, hướng nghiệp 2`, tự động chuyển về `Hoạt động trải nghiệm, hướng nghiệp` và đánh dấu vàng để kiểm tra).
  - Bỏ trống các môn ngoài trường: `KNS`, `MOS`, `STEM`, `AVBN`, `GD AI` (có thể chỉnh sửa danh sách này trên giao diện).
  - Tự động quy đổi tên viết tắt (`KTPL`, `GDTC`, `GDĐP`, `QP-AN`...).
- **Xem trước & chỉnh sửa trước khi tải về**: xem toàn bộ bảng K12, xem chi tiết từng lớp, xem tab cảnh báo, và nhấp vào bất kỳ ô nào để chọn lại từ hộp thả K12.
- **Xuất file `.xlsx` giữ nguyên 100% hộp thả**: chỉnh sửa trực tiếp XML trong file mẫu bằng `JSZip` để không làm mất danh sách thả xuống (`dataValidation`) và định dạng của K12Online.

---

## Cách Deploy lên GitHub Pages

Dự án đã được cấu hình sẵn `base: './'` trong `vite.config.js` và workflow tự động tại `.github/workflows/deploy.yml`.

### Bước 1: Đưa mã nguồn lên GitHub
Tạo một repository mới trên GitHub (ví dụ: `tkb-k12online`), sau đó mở PowerShell/Terminal trong thư mục dự án và chạy:

```bash
git init -b main
git add .
git commit -m "Khoi tao phan mem ho tro nhap TKB K12Online"
git remote add origin https://github.com/<TEN_TAI_KHOAN>/<TEN_REPO>.git
git push -u origin main
```

*(Hoặc thầy/cô có thể dùng phần mềm **GitHub Desktop**: Add local repository → Publish repository lên nhánh `main`.)*

### Bước 2: Bật GitHub Pages
1. Vào repository trên GitHub → chọn tab **Settings** → mục **Pages** (thanh bên trái).
2. Ở phần **Build and deployment → Source**, chọn **GitHub Actions**.
3. Chờ khoảng 1 phút để tab **Actions** chạy xong workflow `Deploy to GitHub Pages`.
4. Link web của phần mềm sẽ hiển thị ngay tại mục **Settings → Pages** (dạng `https://<TEN_TAI_KHOAN>.github.io/<TEN_REPO>/`).

---

## Chạy trực tiếp trên máy tính (Windows)
- Nhấp đúp vào file `Mo_Phan_Mem.bat` để chạy phần mềm tại `http://localhost:4173`.
- Hoặc chạy lệnh:
  ```bash
  npm install
  npm run build
  npm start
  ```
