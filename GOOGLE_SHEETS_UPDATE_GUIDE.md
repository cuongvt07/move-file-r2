# Hướng dẫn cập nhật Google Sheets sau khi copy

## Vấn đề hiện tại
Google Sheets CSV export chỉ cho phép **ĐỌC** dữ liệu, không thể **GHI** (cập nhật) trạng thái.

## Giải pháp hiện tại (Tự động)
Hệ thống tự động cập nhật Excel backup file (`filedata.xlsx`) với trạng thái:
- Cột D (Check): `done` hoặc `error`
- Cột E (Link mới): URL R2 mới của file đã copy

## Giải pháp thủ công (Cập nhật Google Sheets)

### Cách 1: Cập nhật thủ công
1. Mở Google Sheets gốc
2. Tìm các dòng có ảnh đã copy (theo tên file)
3. Cập nhật:
   - Cột D: `done` (thành công) hoặc `error` (thất bại)
   - Cột E: URL R2 mới (ví dụ: `https://feelex-dev-bucket/chang-chuan-phong-do/image.jpg`)

### Cách 2: Import từ Excel backup
1. Mở Excel backup file (`filedata.xlsx`)
2. Copy dữ liệu đã cập nhật từ cột D và E
3. Paste vào Google Sheets gốc

### Cách 3: Sử dụng Google Sheets API (Nâng cao)
1. Tạo Google Service Account
2. Tải credentials JSON
3. Cấu hình Google Sheets API
4. Cập nhật code để sử dụng API thay vì CSV

## Cấu trúc dữ liệu

### Cột trong Google Sheets:
- **Cột A**: URL ảnh gốc
- **Cột B**: Folder cha
- **Cột C**: Folder con
- **Cột D**: Check (trạng thái: `done`, `error`, hoặc rỗng)
- **Cột E**: Link mới (URL R2 sau khi copy)

### Ví dụ sau khi copy thành công:
```
A: https://old-bucket/image.jpg
B: Thời trang nam
C: Chàng chuẩn phong độ
D: done
E: https://feelex-dev-bucket/thoi-trang-nam/chang-chuan-phong-do/image.jpg
```

## Lưu ý quan trọng
- Hiện tại hệ thống chỉ cập nhật được Excel backup file
- Google Sheets gốc cần cập nhật thủ công
- Để tự động cập nhật Google Sheets, cần sử dụng Google Sheets API với credentials
