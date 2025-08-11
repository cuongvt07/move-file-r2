# Cấu hình cho script
import os

# Cấu hình R2 Storage
BUCKET = "feelex-dev-bucket"
ENDPOINT = "https://f8c5cc7b01802d76927d4384f5620cf5.r2.cloudflarestorage.com"

# Đường dẫn file Excel - có thể thay đổi tùy máy
EXCEL_PATH = r"C:\Users\cuong\Downloads\filedata.xlsx"

# Hoặc sử dụng đường dẫn tương đối (đặt file Excel cùng thư mục script)
# EXCEL_PATH = os.path.join(os.path.dirname(__file__), "filedata.xlsx")

# AWS CLI profile name
AWS_PROFILE = "default"

# Thư mục làm việc (để lưu file tạm)
WORKING_DIR = os.path.dirname(__file__)
