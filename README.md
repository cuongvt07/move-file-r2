# Script Đồng Bộ Ảnh Excel với Cloudflare R2

## Giới thiệu
Script này giúp đồng bộ hóa danh sách ảnh từ file Excel lên Cloudflare R2 storage, với tính năng:
- Đọc danh sách ảnh từ Excel
- Tự động tạo slug từ tên folder
- Phát hiện và copy cả ảnh gốc lẫn ảnh resize
- Đánh dấu folder đã xử lý
- Hiển thị tiến trình với giao diện đẹp

## Cài đặt

### 1. Cài đặt tự động (Windows)
Chạy file `setup.bat` với quyền Administrator:
```cmd
setup.bat
```

### 2. Cài đặt thủ công
```powershell
# Cài Python packages
pip install openpyxl rich questionary

# Cài AWS CLI (nếu chưa có)
# Tải từ: https://aws.amazon.com/cli/
```

### 3. Cấu hình AWS CLI cho Cloudflare R2
```cmd
aws configure --profile r2
# AWS Access Key ID: [your-access-key]
# AWS Secret Access Key: [your-secret-key]  
# Default region name: auto
# Default output format: json
```

## Cấu hình

Chỉnh sửa file `config.py`:

```python
# Thông tin R2 Storage
BUCKET = "your-bucket-name"
ENDPOINT = "https://your-account-id.r2.cloudflarestorage.com"

# Đường dẫn file Excel
EXCEL_PATH = r"D:\path\to\your\excel\file.xlsx"

# AWS Profile name
AWS_PROFILE = "r2"

# Thư mục làm việc (thư mục chứa script)
WORKING_DIR = r"D:\script _rename_R2"
```

## Sử dụng

1. **Chạy script:**
   ```cmd
   python main.py
   ```

2. **Chọn các tùy chọn:**
   - Bỏ qua folder đã xử lý
   - Xử lý folder trống
   - Chỉ hiển thị ảnh gốc (không resize)

3. **Chọn folder để copy:**
   - Sử dụng phím Space để chọn/bỏ chọn
   - Enter để xác nhận

## Định dạng Excel

File Excel cần có sheet "Home" với các cột:
- **Cột A:** URL ảnh gốc
- **Cột D:** Tên folder cha (folder_cha)  
- **Cột E:** Tên folder con (folder_con)
- **Cột F:** Trạng thái (sẽ được script đánh dấu ✓)

## Tính năng

### Tự động tạo slug
- Chuyển đổi tên folder thành slug (URL-friendly)
- Ví dụ: "Áo Thun Nữ" → "ao-thun-nu"

### Phát hiện ảnh resize  
- Tự động phát hiện các ảnh resize với pattern:
  - `_100x100`, `_200x200`, etc.
  - `_small`, `_medium`, `_large`
  - `_thumb`, `_thumbnail`

### Copy toàn bộ variations
- Tìm và copy cả ảnh gốc lẫn tất cả ảnh resize
- Đường dẫn đích: `products/{folder_cha}/{folder_con}/`

## Chia sẻ qua mạng

### 📡 **Cách 1: Chạy Web Server (Khuyến nghị)**

**Trên máy chủ (máy có script):**
1. Khởi động server:
   ```cmd
   start_server.bat
   ```
2. Lấy IP máy (hiển thị khi chạy server hoặc `ipconfig`)
3. Chia sẻ IP cho các máy khác

**Trên máy khác trong mạng:**
- **Cách 1 - Web Browser:**
  ```
  http://[IP_MAY_CHU]:5000
  ```
- **Cách 2 - Command Line:**
  ```cmd
  client.bat [IP_MAY_CHU]
  # Ví dụ: client.bat 192.168.1.100
  ```
- **Cách 3 - Curl:**
  ```cmd
  curl -X POST http://[IP_MAY_CHU]:5000/run
  ```

### 📁 **Cách 2: Copy thư mục**
1. Copy toàn bộ thư mục script sang máy khác
2. Chỉnh sửa `config.py` cho phù hợp
3. Chạy `setup.bat` để cài đặt dependencies

### Cách 2: Sử dụng Network Share
1. Đặt script trên network drive (ví dụ: `\\server\share\script`)
2. Mỗi máy tạo file `config.py` riêng
3. Chạy từ network location

### Cách 3: Git Repository
1. Push code lên Git repository
2. Clone về máy khác
3. Cấu hình `config.py` cho từng máy

## Xử lý lỗi

### Lỗi AWS CLI
```
Error: Unable to locate credentials
```
**Giải pháp:** Cấu hình lại AWS profile:
```cmd
aws configure --profile r2
```

### Lỗi Excel  
```
FileNotFoundError: Excel file not found
```
**Giải pháp:** Kiểm tra đường dẫn trong `config.py`

### Lỗi Python packages
```
ModuleNotFoundError: No module named 'openpyxl'
```
**Giải pháp:** Chạy lại `setup.bat` hoặc:
```cmd
pip install -r requirements.txt
```

### Lỗi Network/Server
```
Connection refused hoặc không kết nối được
```
**Giải pháp:** 
1. Kiểm tra firewall Windows cho phép port 5000
2. Kiểm tra IP đúng chưa: `ipconfig`
3. Ping thử máy chủ: `ping [IP]`
4. Đảm bảo server đang chạy trên máy chủ

### Cấu hình Firewall Windows
```cmd
# Mở port 5000 (chạy với quyền Administrator)
netsh advfirewall firewall add rule name="Script Server Port 5000" dir=in action=allow protocol=TCP localport=5000
```

## Support

Nếu có vấn đề, kiểm tra:
1. File `config.py` đã đúng chưa
2. AWS CLI đã cấu hình profile "r2" chưa  
3. Python packages đã cài đủ chưa
4. File Excel có tồn tại và đúng format chưa


taskkill /F /IM python.exe 2>$null; echo "Đã dừng các process Python cũ"

python server.py