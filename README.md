# Trình Tạo Kế Hoạch Giảng Dạy (Excel Generator)

Web App kết hợp dữ liệu từ **Google Sheets ECE** và bộ **giáo án `.docx` (thư mục PORI / `.zip`)** để chỉnh sửa trực tiếp và xuất ra file Excel chuẩn mẫu in A4 ngang (dạng `Pori-Tuan1-MXTG.xlsx`).

- **Chạy trực tiếp trên web (GitHub Pages):** https://hoanghuyvietanh.github.io/ke-hoach-giang-day/
- **Bảo mật dữ liệu:** Bản web chạy 100% trên trình duyệt (`ExcelJS` + `JSZip`), các file giáo án `.docx` / `.zip` được xử lý cục bộ trên máy của bạn và không bao giờ gửi lên máy chủ.

## Tính năng chính

1. **Nguồn ECE (Google Sheets có thể thay đổi):**
   - Nhập bất kỳ link Google Sheets công khai nào (`/htmlview`, `/edit`, ...) hoặc tải file `.xlsx` từ máy.
   - Tự động nhận diện các sheet lớp (`PORI&KUOPIO`, `VANTAA`, `HELSINKI`, ...) và tách từng tuần `WEEK 1..4` (giáo viên Việt Nam & giáo viên nước ngoài).
2. **Nguồn Giáo án (`.docx` / `.zip` / thư mục PORI):**
   - Chọn cả thư mục chứa các chủ đề, chọn nhiều file `.docx`, hoặc kéo thả file `.zip` (`PORI.zip`).
   - Tự động tách 6 lĩnh vực (`NTST`, `KH`, `TCSK`, `CXXH`, `Toán`, `NN`) × 8 tiết/môn cùng Mục tiêu và Chuẩn bị.
3. **Chỉnh sửa trực quan & Xuất Excel chuẩn mẫu:**
   - Sửa trực tiếp nội dung từng ô trên bảng xem trước.
   - Chọn nhanh tiết học bất kỳ cho Hoạt động tập thể & Hoạt động tổng hợp (`N1`/`N2`).
   - Xuất **1 tuần** (`Pori-Tuan1-MXTG.xlsx`), **4 tuần trong 1 file Excel** (4 sheets), hoặc **4 file `.xlsx` nén `.zip`**.

## Chạy bản máy chủ Python cục bộ (tuỳ chọn)

Nếu muốn chạy bản server Python để quét trực tiếp đường dẫn thư mục cục bộ:

```bash
pip install -r webapp/requirements.txt
python webapp/server.py
```

Sau đó mở trình duyệt tại `http://127.0.0.1:8080`.
