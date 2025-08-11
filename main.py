import openpyxl
import subprocess
import os
import sys
import json
from urllib.parse import urlparse
from rich.console import Console
from rich.table import Table
import questionary
import re
import unicodedata
from config import BUCKET, ENDPOINT, EXCEL_PATH, AWS_PROFILE, WORKING_DIR

# Chuyển về thư mục làm việc
os.chdir(WORKING_DIR)

console = Console()

# Gán biến từ config
bucket = BUCKET
endpoint = ENDPOINT

# Kiểm tra nếu chạy từ web mode
web_mode = '--web-mode' in sys.argv
web_options = None

if web_mode and os.path.exists('temp_options.json'):
    with open('temp_options.json', 'r', encoding='utf-8') as f:
        web_options = json.load(f)

# Kiểm tra file Excel có tồn tại không
if not os.path.exists(EXCEL_PATH):
    console.print(f"[bold red]❌ Không tìm thấy file Excel: {EXCEL_PATH}[/bold red]")
    console.print("[bold yellow]Hãy kiểm tra lại đường dẫn trong config.py[/bold yellow]")
    exit(1)

# Đọc file Excel
try:
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb["Home"]  # Chọn sheet Home
    console.print(f"[bold green]✅ Đã tải file Excel: {EXCEL_PATH}[/bold green]")
except Exception as e:
    console.print(f"[bold red]❌ Lỗi khi đọc file Excel: {e}[/bold red]")
    exit(1)

# Hàm tạo slug từ tên thư mục
def create_slug(text):
    """Chuyển đổi text thành slug (URL-friendly)"""
    if not text:
        return ""
    
    # Chuyển về lowercase
    text = text.lower()
    
    # Loại bỏ dấu tiếng Việt
    text = unicodedata.normalize('NFD', text)
    text = ''.join(char for char in text if unicodedata.category(char) != 'Mn')
    
    # Thay thế khoảng trắng và ký tự đặc biệt bằng dấu gạch ngang
    text = re.sub(r'[^a-z0-9]+', '-', text)
    
    # Loại bỏ dấu gạch ngang ở đầu và cuối
    text = text.strip('-')
    
    return text

# Hàm kiểm tra xem file có phải là ảnh resize không
def is_resize_image(filename):
    """Kiểm tra xem file có phải là ảnh resize không (có đuôi -WIDTHxHEIGHT)"""
    import re
    # Pattern để match các đuôi như -150x150, -300x300, -800x800, etc.
    resize_pattern = r'-\d+x\d+\.(jpg|jpeg|png|gif|webp)$'
    return bool(re.search(resize_pattern, filename, re.IGNORECASE))

# Hàm kiểm tra ảnh đã tồn tại trong bucket
def check_existing_images():
    """Lấy danh sách tất cả ảnh trong bucket và trả về set các tên file"""
    try:
        # Tạo file tạm để lưu output
        temp_file = "temp_all_files.json"
        
        # Sử dụng PowerShell để chạy AWS CLI và lưu vào file
        powershell_cmd = f"""
        Write-Host "🔍 Getting all files from bucket..."
        try {{
            $result = aws s3api list-objects-v2 --bucket {bucket} --endpoint-url {endpoint} --profile r2
            $exitCode = $LASTEXITCODE
            
            Write-Host "🔍 AWS CLI Exit Code: $exitCode"
            
            if ($exitCode -eq 0) {{
                $result | Out-File -FilePath "{temp_file}" -Encoding UTF8
                Write-Host "🔍 Saved all files list to {temp_file}"
                Write-Host "🔍 File created successfully"
            }} else {{
                Write-Host "🔍 Failed to get files from bucket"
                "ERROR: Failed to list bucket with exit code $exitCode" | Out-File -FilePath "{temp_file}" -Encoding UTF8
            }}
        }} catch {{
            Write-Host "🔍 Exception occurred: $_.Exception.Message"
            "ERROR: Exception - $_.Exception.Message" | Out-File -FilePath "{temp_file}" -Encoding UTF8
        }}
        """
        
        result = subprocess.run(
            ["powershell", "-Command", powershell_cmd],
            capture_output=True,
            text=True
        )
        
        # Đợi một chút để file được tạo xong
        import time
        time.sleep(0.5)
        
        # Đọc kết quả từ file
        existing_files = set()
        if os.path.exists(temp_file):
            try:
                with open(temp_file, 'r', encoding='utf-8') as f:
                    file_content = f.read().strip()
                
                if file_content and not file_content.startswith("ERROR:"):
                    data = json.loads(file_content)
                    if 'Contents' in data:
                        for obj in data['Contents']:
                            key = obj['Key']
                            filename = os.path.basename(key)
                            existing_files.add(filename)
                
                # Xóa file tạm
                os.remove(temp_file)
                
            except json.JSONDecodeError as e:
                console.print(f"[bold red]❌ JSON decode error: {e}[/bold red]")
            except Exception as e:
                console.print(f"[bold red]❌ Lỗi khi đọc file {temp_file}: {e}[/bold red]")
        
        return existing_files
            
    except Exception as e:
        console.print(f"[bold red]❌ Lỗi khi kiểm tra bucket: {e}[/bold red]")
    return set()

# Hàm tìm tất cả ảnh liên quan (gốc + resize) trên R2
def find_related_images(base_filename):
    """Tìm tất cả ảnh có cùng tên gốc (bao gồm ảnh resize) chỉ ở root bucket"""
    try:
        # Lấy tên file không có extension
        name_without_ext = os.path.splitext(base_filename)[0]
        
        # Tạo file tạm để lưu output
        temp_file = f"temp_files_{name_without_ext.replace('-', '_')}.txt"
        
        # Tạo câu lệnh AWS CLI đầy đủ - sử dụng prefix để tìm tất cả file bắt đầu bằng tên này
        aws_command = f'aws s3api list-objects-v2 --bucket {bucket} --prefix "{name_without_ext}" --endpoint-url {endpoint} --profile r2 --query "Contents[].Key" --output text'
        
        # Sử dụng PowerShell để chạy AWS CLI và lưu vào file
        powershell_cmd = f"""
        Write-Host "🔍 Executing AWS CLI command:"
        Write-Host "{aws_command}"
        Write-Host "🔍 Starting execution..."
        
        # Chạy AWS CLI và lưu output vào file
        try {{
            $output = & {aws_command.replace('"', "'")}
            $exitCode = $LASTEXITCODE
            
            Write-Host "🔍 AWS CLI Exit Code: $exitCode"
            
            if ($exitCode -eq 0) {{
                if ($output -and $output.Trim() -ne "" -and $output.Trim() -ne "None") {{
                    Write-Host "🔍 Found files, saving to {temp_file}..."
                    $output | Out-File -FilePath "{temp_file}" -Encoding UTF8
                    Write-Host "🔍 Saved output to file: {temp_file}"
                    Write-Host "🔍 Output content: $output"
                }} else {{
                    Write-Host "🔍 No files found with prefix '{name_without_ext}'"
                    # Tạo file rỗng để báo hiệu không có kết quả
                    "NO_FILES_FOUND" | Out-File -FilePath "{temp_file}" -Encoding UTF8
                }}
            }} else {{
                Write-Host "🔍 AWS command failed with exit code: $exitCode"
                # Tạo file lỗi
                "ERROR: AWS command failed with exit code: $exitCode" | Out-File -FilePath "{temp_file}" -Encoding UTF8
            }}
        }} catch {{
            Write-Host "🔍 Exception occurred: $_.Exception.Message"
            "ERROR: Exception - $_.Exception.Message" | Out-File -FilePath "{temp_file}" -Encoding UTF8
        }}
        """
        
        console.print(f"[dim]🔍 Debug: Tìm ảnh với prefix: '{name_without_ext}'[/dim]")
        console.print(f"[dim]🔍 Debug: AWS Command: {aws_command}[/dim]")
        console.print(f"[dim]🔍 Debug: Temp file: {temp_file}[/dim]")
        
        result = subprocess.run(
            ["powershell", "-Command", powershell_cmd], 
            capture_output=True, 
            text=True
        )
        
        console.print(f"[dim]🔍 Debug: PowerShell Return code: {result.returncode}[/dim]")
        if result.stdout.strip():
            console.print(f"[dim]🔍 Debug: PowerShell Stdout: '{result.stdout.strip()}'[/dim]")
        if result.stderr.strip():
            console.print(f"[dim]🔍 Debug: PowerShell Stderr: '{result.stderr.strip()}'[/dim]")
        
        # Đọc kết quả từ file
        related_files = []
        if os.path.exists(temp_file):
            try:
                with open(temp_file, 'r', encoding='utf-8') as f:
                    file_content = f.read().strip()
                
                console.print(f"[dim]🔍 Debug: File content: '{file_content}'[/dim]")
                
                if file_content and not file_content.startswith("ERROR:") and file_content != "NO_FILES_FOUND":
                    # Parse output text và lọc chỉ lấy file ở root (không có /)
                    files = [f.strip() for f in file_content.split() if f.strip()]
                    console.print(f"[dim]🔍 Debug: Split files from output: {files}[/dim]")
                    
                    for file_key in files:
                        if file_key and "/" not in file_key:  # Chỉ lấy file ở root bucket
                            # Loại bỏ dấu ngoặc kép nếu có
                            filename = file_key.strip('"').strip("'")
                            console.print(f"[dim]🔍 Debug: Checking file: '{filename}' starts with '{name_without_ext}'?[/dim]")
                            
                            # Kiểm tra xem file có cùng tên gốc không (chính xác hơn)
                            file_without_ext = os.path.splitext(filename)[0]
                            if file_without_ext == name_without_ext or filename == base_filename:
                                related_files.append(filename)
                                console.print(f"[dim]🔍 Debug: ✅ Added: {filename}[/dim]")
                            else:
                                console.print(f"[dim]🔍 Debug: ❌ Skipped: {filename} (file_without_ext: '{file_without_ext}')[/dim]")
                elif file_content == "NO_FILES_FOUND":
                    console.print(f"[bold yellow]⚠️  Không tìm thấy file nào với prefix '{name_without_ext}'[/bold yellow]")
                else:
                    console.print(f"[bold red]❌ File có lỗi hoặc rỗng: {file_content[:100]}...[/bold red]")
                
                # Xóa file tạm
                os.remove(temp_file)
                console.print(f"[dim]🔍 Debug: Deleted temp file: {temp_file}[/dim]")
                
            except Exception as e:
                console.print(f"[bold red]❌ Lỗi khi đọc file {temp_file}: {e}[/bold red]")
                # Vẫn cố gắng xóa file tạm
                try:
                    if os.path.exists(temp_file):
                        os.remove(temp_file)
                except:
                    pass
        else:
            console.print(f"[bold red]❌ Không tìm thấy file tạm: {temp_file}[/bold red]")
        
        console.print(f"[dim]🔍 Debug: Final related_files: {related_files}[/dim]")
        return related_files
            
    except Exception as e:
        console.print(f"[bold red]❌ Lỗi khi tìm ảnh liên quan: {e}[/bold red]")
        import traceback
        console.print(f"[dim]Debug traceback: {traceback.format_exc()}[/dim]")
    return []

# Đọc dữ liệu từ sheet Home (cần cho cả web mode và terminal mode)
rows = list(ws.iter_rows(min_row=2, values_only=True))

def get_folder_list(options=None):
    """Lấy danh sách folder để hiển thị trên web"""
    if options is None:
        options = {'skipProcessed': True, 'processBlanks': False, 'showOnlyOriginals': True}
    
    skip_processed = options.get('skipProcessed', True)
    process_blanks = options.get('processBlanks', False)
    
    # Lấy danh sách folder con
    all_folder_cons_raw = [row[2] for row in rows]
    all_folder_cons = []

    for folder_con in all_folder_cons_raw:
        if folder_con is None or folder_con == "":
            if process_blanks:  # Chỉ thêm blanks nếu user chọn xử lý
                # Tìm folder cha tương ứng để kiểm tra
                for row in rows:
                    if row[2] == folder_con or (row[2] is None and folder_con is None):
                        parent_folder = row[1]
                        if parent_folder == "icons":
                            if "blanks (icons)" not in all_folder_cons:
                                all_folder_cons.append("blanks (icons)")
                        else:
                            if "blanks" not in all_folder_cons:
                                all_folder_cons.append("blanks")
                        break
        else:
            all_folder_cons.append(folder_con)

    all_folder_cons = sorted(set(all_folder_cons))
    
    # Lọc ra các folder chưa được xử lý (nếu user chọn skip_processed)
    processed_folders = set()  # TODO: Load from somewhere
    if skip_processed:
        available_folders = [f for f in all_folder_cons if f not in processed_folders]
    else:
        available_folders = all_folder_cons  # Hiển thị tất cả folder
    
    return available_folders

def get_images_in_folder(selected_folder_con):
    """Lấy danh sách ảnh trong folder được chọn"""
    # Lọc các ảnh thuộc folder con đã chọn
    if selected_folder_con == "blanks (icons)":
        # Lọc các row có folder_con trống và folder_cha là "icons"
        filtered_images_raw = [row for row in rows if (row[2] is None or row[2] == "") and row[1] == "icons"]
    elif selected_folder_con == "blanks":
        # Lọc các row có folder_con trống và folder_cha không phải "icons"
        filtered_images_raw = [row for row in rows if (row[2] is None or row[2] == "") and row[1] != "icons"]
    else:
        # Lọc bình thường theo tên folder_con
        filtered_images_raw = [row for row in rows if row[2] == selected_folder_con]

    # Lọc bỏ các ảnh resize, chỉ giữ ảnh gốc
    filtered_images = []
    for row in filtered_images_raw:
        image_url = row[0]
        if image_url:
            filename = os.path.basename(urlparse(image_url).path)
            if not is_resize_image(filename):
                filtered_images.append(row)

    # Kiểm tra ảnh đã tồn tại
    existing_images = check_existing_images()
    
    # Chuyển đổi thành format cho web
    images = []
    for row in filtered_images:
        image_url = row[0]
        filename = os.path.basename(urlparse(image_url).path) if image_url else ""
        status = "✅ Đã có" if filename in existing_images else "❌ Chưa có"
        
        images.append({
            'url': image_url or "",
            'filename': filename,
            'status': status,
            'folder_cha': row[1],
            'folder_con': row[2]
        })
    
    return images

def copy_single_image(selected_folder_con, selected_image):
    """Copy một ảnh cụ thể"""
    try:
        filename = selected_image['filename']
        folder_cha = selected_image['folder_cha']
        folder_con = selected_image['folder_con']
        
        # Tìm tất cả ảnh liên quan trên R2
        related_images = find_related_images(filename)
        
        if not related_images:
            return {
                'success': False,
                'error': f'Không tìm thấy ảnh "{filename}" trên R2!'
            }
        
        # Xác định đường dẫn đích (sử dụng slug)
        if folder_cha and folder_con:
            folder_cha_slug = create_slug(folder_cha)
            # Xử lý folder_con đặc biệt cho blanks
            if selected_folder_con == "blanks (icons)":
                folder_con_slug = ""  # Không có folder con
                dest_key = f"{folder_cha_slug}/{filename}"
                path_description = f"Folder cha: '{folder_cha}' → '{folder_cha_slug}'"
            elif selected_folder_con == "blanks":
                folder_con_slug = ""  # Không có folder con  
                dest_key = f"{folder_cha_slug}/{filename}"
                path_description = f"Folder cha: '{folder_cha}' → '{folder_cha_slug}'"
            else:
                folder_con_slug = create_slug(folder_con)
                dest_key = f"{folder_cha_slug}/{folder_con_slug}/{filename}"
                path_description = f"Folder cha: '{folder_cha}' → '{folder_cha_slug}' + Folder con: '{folder_con}' → '{folder_con_slug}'"
        elif folder_cha:
            folder_cha_slug = create_slug(folder_cha)
            dest_key = f"{folder_cha_slug}/{filename}"
            path_description = f"Folder cha: '{folder_cha}' → '{folder_cha_slug}'"
        else:
            dest_key = filename
            path_description = "Không có folder cha"

        # Copy từng ảnh một
        success_count = 0
        failed_count = 0
        copied_files = []  # Lưu danh sách file đã copy thành công
        
        for img in related_images:
            dest_path = dest_key.replace(filename, img)
            
            cmd = [
                "aws", "s3api", "copy-object",
                "--bucket", bucket,
                "--copy-source", f"{bucket}/{img}",
                "--key", dest_path,
                "--endpoint-url", endpoint,
                "--profile", "r2"
            ]
            
            try:
                result = subprocess.run(cmd, capture_output=True, text=True)
                if result.returncode == 0:
                    success_count += 1
                    copied_files.append(f"{img} → {dest_path}")
                else:
                    failed_count += 1
            except Exception as e:
                failed_count += 1
        
        if success_count > 0:
            return {
                'success': True,
                'copied_count': success_count,
                'structure': path_description,
                'copied_files': copied_files
            }
        else:
            return {
                'success': False,
                'error': f'Tất cả {len(related_images)} ảnh đều copy thất bại!'
            }
            
    except Exception as e:
        return {
            'success': False,
            'error': f'Lỗi khi copy: {str(e)}'
        }

# Chỉ chạy workflow chính nếu không phải web mode
if __name__ == "__main__" and not web_mode:
    # Hỏi các tùy chọn trước khi bắt đầu (nếu không phải web mode)
    skip_processed = True  # Mặc định
    process_blanks = False  # Mặc định  
    show_only_originals = True  # Mặc định

    # Chế độ interactive - hỏi user
    console.print("[bold blue]⚙️  CẤU HÌNH TÙY CHỌN[/bold blue]")

    skip_processed_choice = questionary.confirm(
        "🚫 Bỏ qua folder đã xử lý (có dấu ✓)?", 
        default=True
    ).ask()
    
    process_blanks_choice = questionary.confirm(
        "📂 Xử lý folder trống (blanks)?", 
        default=False
    ).ask()
    
    show_only_originals_choice = questionary.confirm(
        "🖼️ Chỉ hiển thị ảnh gốc (không resize)?", 
        default=True
    ).ask()
    
    skip_processed = skip_processed_choice
    process_blanks = process_blanks_choice
    show_only_originals = show_only_originals_choice

elif web_options:
    # Chế độ web - sử dụng options từ web
    skip_processed = web_options.get('skipProcessed', True)
    process_blanks = web_options.get('processBlanks', False)
    show_only_originals = web_options.get('showOnlyOriginals', True)
    
    console.print("[bold blue]⚙️  TÙY CHỌN TỪ WEB:[/bold blue]")
    console.print(f"🚫 Bỏ qua folder đã xử lý: [green]{'Có' if skip_processed else 'Không'}[/green]")
    console.print(f"📂 Xử lý folder trống: [green]{'Có' if process_blanks else 'Không'}[/green]")
    console.print(f"🖼️ Chỉ hiển thị ảnh gốc: [green]{'Có' if show_only_originals else 'Không'}[/green]")
else:
    # Nếu không phải terminal mode và không có web_options, dùng mặc định
    skip_processed = True
    process_blanks = False
    show_only_originals = True

# Lấy danh sách folder con
all_folder_cons_raw = [row[2] for row in rows]
all_folder_cons = []

for folder_con in all_folder_cons_raw:
    if folder_con is None or folder_con == "":
        if process_blanks:  # Chỉ thêm blanks nếu user chọn xử lý
            # Tìm folder cha tương ứng để kiểm tra
            for row_check in rows:
                if row_check[2] == folder_con or (row_check[2] is None and folder_con is None):
                    parent_folder = row_check[1]
                    if parent_folder == "icons":
                        if "blanks (icons)" not in all_folder_cons:
                            all_folder_cons.append("blanks (icons)")
                    else:
                        if "blanks" not in all_folder_cons:
                            all_folder_cons.append("blanks")
                    break
    else:
        all_folder_cons.append(folder_con)

all_folder_cons = sorted(set(all_folder_cons))
processed_folders = set()  # Theo dõi các folder đã xử lý

# Vòng lặp chính
while True:
    # Lọc ra các folder chưa được xử lý (nếu user chọn skip_processed)
    if skip_processed:
        available_folders = [f for f in all_folder_cons if f not in processed_folders]
    else:
        available_folders = all_folder_cons  # Hiển thị tất cả folder
    
    if not available_folders:
        if skip_processed:
            console.print("[bold yellow]🎉 Đã xử lý hết tất cả folder con![/bold yellow]")
        else:
            console.print("[bold yellow]🎉 Không có folder nào để hiển thị![/bold yellow]")
        break
    
    console.print(f"\n[bold blue]📁 Còn lại {len(available_folders)} folder {'chưa xử lý' if skip_processed else 'có sẵn'}[/bold blue]")
    if processed_folders and skip_processed:
        console.print(f"[dim]Đã xử lý: {', '.join(sorted(processed_folders))}[/dim]")
    
    # Hỏi có muốn tiếp tục không trước khi chọn folder
    try:
        want_continue = questionary.confirm("Có muốn tiếp tục chọn folder để xử lý không?").ask()
        if not want_continue:
            console.print("[bold yellow]Đã thoát theo yêu cầu![/bold yellow]")
            break
    except KeyboardInterrupt:
        console.print("\n[bold yellow]Đã thoát bằng Ctrl+C![/bold yellow]")
        break
    
    # Hỏi người dùng nhập folder con
    try:
        selected_folder_con = questionary.select(
            "Chọn Folder con:", 
            choices=available_folders + ["❌ Thoát"]
        ).ask()
    except KeyboardInterrupt:
        console.print("\n[bold yellow]Đã thoát bằng Ctrl+C![/bold yellow]")
        break
    
    if selected_folder_con == "❌ Thoát" or selected_folder_con is None:
        console.print("[bold yellow]Đã thoát![/bold yellow]")
        break

    # Lọc các ảnh thuộc folder con đã chọn
    if selected_folder_con == "blanks (icons)":
        # Lọc các row có folder_con trống và folder_cha là "icons"
        filtered_images_raw = [row for row in rows if (row[2] is None or row[2] == "") and row[1] == "icons"]
    elif selected_folder_con == "blanks":
        # Lọc các row có folder_con trống và folder_cha không phải "icons"
        filtered_images_raw = [row for row in rows if (row[2] is None or row[2] == "") and row[1] != "icons"]
    else:
        # Lọc bình thường theo tên folder_con
        filtered_images_raw = [row for row in rows if row[2] == selected_folder_con]

    # Hàm kiểm tra xem file có phải là ảnh resize không
    def is_resize_image(filename):
        """Kiểm tra xem file có phải là ảnh resize không (có đuôi -WIDTHxHEIGHT)"""
        import re
        # Pattern để match các đuôi như -150x150, -300x300, -800x800, etc.
        resize_pattern = r'-\d+x\d+\.(jpg|jpeg|png|gif|webp)$'
        return bool(re.search(resize_pattern, filename, re.IGNORECASE))

    # Lọc bỏ các ảnh resize nếu user chọn chỉ hiển thị ảnh gốc
    if show_only_originals:
        filtered_images = []
        for row in filtered_images_raw:
            image_url = row[0]
            if image_url:
                filename = os.path.basename(urlparse(image_url).path)
                if not is_resize_image(filename):
                    filtered_images.append(row)
        
        if not filtered_images and filtered_images_raw:
            console.print(f"[bold yellow]⚠️  Không có ảnh gốc nào trong folder '{selected_folder_con}'[/bold yellow]")
            console.print(f"[dim]Chỉ có {len(filtered_images_raw)} ảnh resize. Có thể bỏ chọn 'Chỉ hiển thị ảnh gốc' để xem tất cả.[/dim]")
            continue
    else:
        # Hiển thị tất cả ảnh (bao gồm resize)
        filtered_images = filtered_images_raw

    if not filtered_images:
        if show_only_originals:
            console.print(f"[bold yellow]⚠️  Không có ảnh gốc nào trong folder '{selected_folder_con}'[/bold yellow]")
            console.print("[dim]Chỉ có ảnh resize hoặc folder trống[/dim]")
        else:
            console.print(f"[bold yellow]⚠️  Không có ảnh nào trong folder '{selected_folder_con}'[/bold yellow]")
        continue

    filter_msg = " ảnh gốc (đã lọc bỏ ảnh resize)" if show_only_originals else " ảnh (bao gồm resize)"
    console.print(f"[bold blue]📊 Tìm thấy {len(filtered_images)}{filter_msg}[/bold blue]")

    # Hàm kiểm tra ảnh đã tồn tại trong bucket
    def check_existing_images():
        """Lấy danh sách tất cả ảnh trong bucket và trả về set các tên file"""
        try:
            # Tạo file tạm để lưu output
            temp_file = "temp_all_files.json"
            
            # Sử dụng PowerShell để chạy AWS CLI và lưu vào file
            powershell_cmd = f"""
            Write-Host "🔍 Getting all files from bucket..."
            try {{
                $result = aws s3api list-objects-v2 --bucket {bucket} --endpoint-url {endpoint} --profile r2
                $exitCode = $LASTEXITCODE
                
                Write-Host "🔍 AWS CLI Exit Code: $exitCode"
                
                if ($exitCode -eq 0) {{
                    $result | Out-File -FilePath "{temp_file}" -Encoding UTF8
                    Write-Host "🔍 Saved all files list to {temp_file}"
                    Write-Host "🔍 File created successfully"
                }} else {{
                    Write-Host "🔍 Failed to get files from bucket"
                    "ERROR: Failed to list bucket with exit code $exitCode" | Out-File -FilePath "{temp_file}" -Encoding UTF8
                }}
            }} catch {{
                Write-Host "🔍 Exception occurred: $_.Exception.Message"
                "ERROR: Exception - $_.Exception.Message" | Out-File -FilePath "{temp_file}" -Encoding UTF8
            }}
            """
            
            result = subprocess.run(
                ["powershell", "-Command", powershell_cmd],
                capture_output=True,
                text=True
            )
            
            console.print(f"[dim]🔍 Debug check_existing: Return code: {result.returncode}[/dim]")
            console.print(f"[dim]🔍 Debug check_existing: Temp file: {temp_file}[/dim]")
            if result.stdout.strip():
                console.print(f"[dim]🔍 Debug check_existing: PowerShell stdout: {result.stdout.strip()}[/dim]")
            if result.stderr.strip():
                console.print(f"[dim]🔍 Debug check_existing: PowerShell stderr: {result.stderr.strip()}[/dim]")
            
            # Đợi một chút để file được tạo xong
            import time
            time.sleep(0.5)
            
            # Đọc kết quả từ file
            existing_files = set()
            if os.path.exists(temp_file):
                try:
                    with open(temp_file, 'r', encoding='utf-8') as f:
                        file_content = f.read().strip()
                    
                    console.print(f"[dim]🔍 Debug check_existing: File content length: {len(file_content)}[/dim]")
                    
                    if file_content and not file_content.startswith("ERROR:"):
                        data = json.loads(file_content)
                        if 'Contents' in data:
                            for obj in data['Contents']:
                                key = obj['Key']
                                filename = os.path.basename(key)
                                existing_files.add(filename)
                            console.print(f"[dim]🔍 Debug: Found {len(existing_files)} files in bucket[/dim]")
                        else:
                            console.print("[dim]🔍 Debug: No 'Contents' in response - bucket might be empty[/dim]")
                    else:
                        console.print(f"[dim]🔍 Debug: File has error or empty: {file_content[:100]}...[/dim]")
                    
                    # Xóa file tạm
                    os.remove(temp_file)
                    console.print(f"[dim]🔍 Debug: Deleted temp file: {temp_file}[/dim]")
                    
                except json.JSONDecodeError as e:
                    console.print(f"[bold red]❌ JSON decode error: {e}[/bold red]")
                except Exception as e:
                    console.print(f"[bold red]❌ Lỗi khi đọc file {temp_file}: {e}[/bold red]")
            else:
                console.print(f"[bold red]❌ Không tìm thấy file tạm: {temp_file}[/bold red]")
                # Thử list file trong thư mục hiện tại để debug
                current_files = [f for f in os.listdir('.') if f.startswith('temp_')]
                console.print(f"[dim]🔍 Debug: Current temp files in directory: {current_files}[/dim]")
                
            return existing_files
                
        except FileNotFoundError:
            console.print("[bold red]⚠️  Không tìm thấy AWS CLI. Vui lòng cài đặt AWS CLI trước.[/bold red]")
            console.print("[dim]Hướng dẫn: https://docs.aws.amazon.com/cli/latest/userguide/getting-started-install.html[/dim]")
        except Exception as e:
            console.print(f"[bold red]❌ Lỗi khi kiểm tra bucket: {e}[/bold red]")
        return set()

    # Hàm tìm tất cả ảnh liên quan (gốc + resize) trên R2
    def find_related_images(base_filename):
        """Tìm tất cả ảnh có cùng tên gốc (bao gồm ảnh resize) chỉ ở root bucket"""
        try:
            # Lấy tên file không có extension
            name_without_ext = os.path.splitext(base_filename)[0]
            
            # Tạo file tạm để lưu output
            temp_file = f"temp_files_{name_without_ext.replace('-', '_')}.txt"
            
            # Tạo câu lệnh AWS CLI đầy đủ - sử dụng prefix để tìm tất cả file bắt đầu bằng tên này
            aws_command = f'aws s3api list-objects-v2 --bucket {bucket} --prefix "{name_without_ext}" --endpoint-url {endpoint} --profile r2 --query "Contents[].Key" --output text'
            
            # Sử dụng PowerShell để chạy AWS CLI và lưu vào file
            powershell_cmd = f"""
            Write-Host "🔍 Executing AWS CLI command:"
            Write-Host "{aws_command}"
            Write-Host "🔍 Starting execution..."
            
            # Chạy AWS CLI và lưu output vào file
            try {{
                $output = & {aws_command.replace('"', "'")}
                $exitCode = $LASTEXITCODE
                
                Write-Host "🔍 AWS CLI Exit Code: $exitCode"
                
                if ($exitCode -eq 0) {{
                    if ($output -and $output.Trim() -ne "" -and $output.Trim() -ne "None") {{
                        Write-Host "🔍 Found files, saving to {temp_file}..."
                        $output | Out-File -FilePath "{temp_file}" -Encoding UTF8
                        Write-Host "🔍 Saved output to file: {temp_file}"
                        Write-Host "🔍 Output content: $output"
                    }} else {{
                        Write-Host "🔍 No files found with prefix '{name_without_ext}'"
                        # Tạo file rỗng để báo hiệu không có kết quả
                        "NO_FILES_FOUND" | Out-File -FilePath "{temp_file}" -Encoding UTF8
                    }}
                }} else {{
                    Write-Host "🔍 AWS command failed with exit code: $exitCode"
                    # Tạo file lỗi
                    "ERROR: AWS command failed with exit code: $exitCode" | Out-File -FilePath "{temp_file}" -Encoding UTF8
                }}
            }} catch {{
                Write-Host "🔍 Exception occurred: $_.Exception.Message"
                "ERROR: Exception - $_.Exception.Message" | Out-File -FilePath "{temp_file}" -Encoding UTF8
            }}
            """
            
            console.print(f"[dim]🔍 Debug: Tìm ảnh với prefix: '{name_without_ext}'[/dim]")
            console.print(f"[dim]🔍 Debug: AWS Command: {aws_command}[/dim]")
            console.print(f"[dim]🔍 Debug: Temp file: {temp_file}[/dim]")
            
            result = subprocess.run(
                ["powershell", "-Command", powershell_cmd], 
                capture_output=True, 
                text=True
            )
            
            console.print(f"[dim]🔍 Debug: PowerShell Return code: {result.returncode}[/dim]")
            if result.stdout.strip():
                console.print(f"[dim]🔍 Debug: PowerShell Stdout: '{result.stdout.strip()}'[/dim]")
            if result.stderr.strip():
                console.print(f"[dim]🔍 Debug: PowerShell Stderr: '{result.stderr.strip()}'[/dim]")
            
            # Đọc kết quả từ file
            related_files = []
            if os.path.exists(temp_file):
                try:
                    with open(temp_file, 'r', encoding='utf-8') as f:
                        file_content = f.read().strip()
                    
                    console.print(f"[dim]🔍 Debug: File content: '{file_content}'[/dim]")
                    
                    if file_content and not file_content.startswith("ERROR:") and file_content != "NO_FILES_FOUND":
                        # Parse output text và lọc chỉ lấy file ở root (không có /)
                        files = [f.strip() for f in file_content.split() if f.strip()]
                        console.print(f"[dim]🔍 Debug: Split files from output: {files}[/dim]")
                        
                        for file_key in files:
                            if file_key and "/" not in file_key:  # Chỉ lấy file ở root bucket
                                # Loại bỏ dấu ngoặc kép nếu có
                                filename = file_key.strip('"').strip("'")
                                console.print(f"[dim]🔍 Debug: Checking file: '{filename}' starts with '{name_without_ext}'?[/dim]")
                                
                                # Kiểm tra xem file có cùng tên gốc không (chính xác hơn)
                                file_without_ext = os.path.splitext(filename)[0]
                                if file_without_ext == name_without_ext or filename == base_filename:
                                    related_files.append(filename)
                                    console.print(f"[dim]🔍 Debug: ✅ Added: {filename}[/dim]")
                                else:
                                    console.print(f"[dim]🔍 Debug: ❌ Skipped: {filename} (file_without_ext: '{file_without_ext}')[/dim]")
                    elif file_content == "NO_FILES_FOUND":
                        console.print(f"[bold yellow]⚠️  Không tìm thấy file nào với prefix '{name_without_ext}'[/bold yellow]")
                    else:
                        console.print(f"[bold red]❌ File có lỗi hoặc rỗng: {file_content[:100]}...[/bold red]")
                    
                    # Xóa file tạm
                    os.remove(temp_file)
                    console.print(f"[dim]🔍 Debug: Deleted temp file: {temp_file}[/dim]")
                    
                except Exception as e:
                    console.print(f"[bold red]❌ Lỗi khi đọc file {temp_file}: {e}[/bold red]")
                    # Vẫn cố gắng xóa file tạm
                    try:
                        if os.path.exists(temp_file):
                            os.remove(temp_file)
                    except:
                        pass
            else:
                console.print(f"[bold red]❌ Không tìm thấy file tạm: {temp_file}[/bold red]")
            
            console.print(f"[dim]🔍 Debug: Final related_files: {related_files}[/dim]")
            return related_files
                
        except Exception as e:
            console.print(f"[bold red]❌ Lỗi khi tìm ảnh liên quan: {e}[/bold red]")
            import traceback
            console.print(f"[dim]Debug traceback: {traceback.format_exc()}[/dim]")
        return []

    # Kiểm tra ảnh đã tồn tại
    existing_images = check_existing_images()

    # Hiển thị bảng các ảnh thuộc folder con
    table = Table(title=f"Ảnh thuộc Folder con: {selected_folder_con}")
    table.add_column("STT", justify="right", style="cyan", no_wrap=True)
    table.add_column("Image URL", style="magenta")
    table.add_column("Tên file", style="green")
    table.add_column("Trạng thái", style="yellow")
    for idx, row in enumerate(filtered_images, 1):
        image_url = row[0]
        filename = os.path.basename(urlparse(image_url).path) if image_url else ""
        # Kiểm tra xem ảnh đã tồn tại chưa
        status = "✅ Đã có" if filename in existing_images else "❌ Chưa có"
        table.add_row(str(idx), image_url or "", filename, status)
    console.print(table)

    # Hỏi người dùng nhập địa chỉ ảnh (theo STT hoặc URL)
    answer = questionary.text(
        "Nhập STT hoặc địa chỉ ảnh muốn copy (Enter để quay lại chọn folder):"
    ).ask()
    if not answer:
        console.print("[bold yellow]Quay lại chọn folder...[/bold yellow]")
        continue

    # Xác định ảnh cần copy
    try:
        idx = int(answer) - 1
        if idx < 0 or idx >= len(filtered_images):
            raise ValueError
        selected_row = filtered_images[idx]
    except ValueError:
        # Nếu nhập URL
        selected_row = next((row for row in filtered_images if row[0] == answer), None)
        if not selected_row:
            console.print(f"[bold red]Không tìm thấy ảnh![/bold red]")
            continue

    image_url = selected_row[0]
    folder_cha = selected_row[1]
    folder_con = selected_row[2]
    filename = os.path.basename(urlparse(image_url).path)
    
    # Tìm tất cả ảnh liên quan trên R2
    console.print(f"\n[bold blue]🔍 Đang tìm tất cả ảnh liên quan đến '{filename}'...[/bold blue]")
    related_images = find_related_images(filename)
    
    if not related_images:
        console.print(f"[bold red]❌ Không tìm thấy ảnh '{filename}' trên R2![/bold red]")
        console.print(f"[bold yellow]💡 Có thể file '{filename}' chưa được upload lên bucket hoặc có tên khác.[/bold yellow]")
        console.print("[dim]Hãy kiểm tra lại tên file trong Excel và trong bucket R2.[/dim]")
        
        # Hiển thị một số file có sẵn trong bucket để tham khảo
        console.print("\n[bold blue]📄 Một số file có sẵn trong bucket (để tham khảo):[/bold blue]")
        if existing_images:
            sample_files = list(existing_images)[:10]  # Lấy 10 file đầu tiên
            for i, sample_file in enumerate(sample_files, 1):
                console.print(f"  {i}. [green]{sample_file}[/green]")
            if len(existing_images) > 10:
                console.print(f"  ... và {len(existing_images) - 10} file khác")
        else:
            console.print("[dim]Không thể lấy danh sách file từ bucket[/dim]")
        
        # Hỏi có muốn tiếp tục với ảnh khác không
        continue_choice = questionary.confirm("File không tồn tại. Có muốn chọn ảnh khác không?").ask()
        if continue_choice:
            continue
        else:
            console.print("[bold yellow]Quay lại chọn folder...[/bold yellow]")
            continue
    
    console.print(f"[bold green]✅ Tìm thấy {len(related_images)} ảnh liên quan:[/bold green]")
    for img in related_images:
        console.print(f"  • [green]{img}[/green]")
    
    source_key = filename

    # Xác định đường dẫn đích (sử dụng slug)
    if folder_cha and folder_con:
        folder_cha_slug = create_slug(folder_cha)
        # Xử lý folder_con đặc biệt cho blanks
        if selected_folder_con == "blanks (icons)":
            folder_con_slug = ""  # Không có folder con
            dest_key = f"{folder_cha_slug}/{filename}"
            path_description = f"Folder cha: '{folder_cha}' → '{folder_cha_slug}'"
        elif selected_folder_con == "blanks":
            folder_con_slug = ""  # Không có folder con  
            dest_key = f"{folder_cha_slug}/{filename}"
            path_description = f"Folder cha: '{folder_cha}' → '{folder_cha_slug}'"
        else:
            folder_con_slug = create_slug(folder_con)
            dest_key = f"{folder_cha_slug}/{folder_con_slug}/{filename}"
            path_description = f"Folder cha: '{folder_cha}' → '{folder_cha_slug}' + Folder con: '{folder_con}' → '{folder_con_slug}'"
    elif folder_cha:
        folder_cha_slug = create_slug(folder_cha)
        dest_key = f"{folder_cha_slug}/{filename}"
        path_description = f"Folder cha: '{folder_cha}' → '{folder_cha_slug}'"
    else:
        dest_key = filename
        path_description = "Không có folder cha"

    # Preview cấu trúc thay đổi
    console.print("\n[bold blue]📋 PREVIEW CẤU TRÚC THAY ĐỔI[/bold blue]")
    console.print(f"[dim]Ảnh được chọn:[/dim] [green]{filename}[/green]")
    console.print(f"[dim]Sẽ copy {len(related_images)} ảnh:[/dim]")
    for img in related_images:
        console.print(f"  • [yellow]{img}[/yellow] (root bucket)")
    
    console.print(f"[dim]Đến thư mục:[/dim] [cyan]{dest_key.replace(filename, '')}[/cyan] ({path_description})")
    
    # Hiển thị cấu trúc thư mục
    console.print("\n[bold blue]📁 Cấu trúc thư mục sau khi copy:[/bold blue]")
    if "/" in dest_key:
        # Phân tích đường dẫn thành các phần (không bao gồm filename)
        path_parts = dest_key.split("/")[:-1]  # Bỏ filename
        for i, part in enumerate(path_parts):
            indent = "  " * i
            console.print(f"[dim]{indent}├── [/dim][blue]{part}/[/blue] [dim](folder)[/dim]")
        
        # Hiển thị tất cả files sẽ được copy
        folder_indent = "  " * len(path_parts)
        for idx, img in enumerate(related_images):
            if idx == len(related_images) - 1:
                console.print(f"[dim]{folder_indent}└── [/dim][green]{img}[/green] [dim](file)[/dim]")
            else:
                console.print(f"[dim]{folder_indent}├── [/dim][green]{img}[/green] [dim](file)[/dim]")
    else:
        for idx, img in enumerate(related_images):
            if idx == len(related_images) - 1:
                console.print(f"[green]└── {img}[/green] [dim](file ở root)[/dim]")
            else:
                console.print(f"[green]├── {img}[/green] [dim](file ở root)[/dim]")
    
    # Xác nhận trước khi copy
    console.print(f"\n[bold yellow]⚠️  Chuẩn bị copy {len(related_images)} ảnh:[/bold yellow]")
    for img in related_images:
        dest_path = dest_key.replace(filename, img)
        console.print(f"[bold blue]⏩ {img} → {dest_path}[/bold blue]")
    
    confirm_copy = questionary.confirm(f"Xác nhận copy {len(related_images)} ảnh với cấu trúc trên?").ask()
    if not confirm_copy:
        console.print("[bold yellow]❌ Đã hủy copy theo yêu cầu[/bold yellow]")
        continue
    
    console.print(f"[bold blue]⏩ Đang copy {len(related_images)} ảnh...[/bold blue]")

    # Copy từng ảnh một
    success_count = 0
    failed_count = 0
    copied_files = []  # Lưu danh sách file đã copy thành công
    
    for img in related_images:
        dest_path = dest_key.replace(filename, img)
        
        cmd = [
            "aws", "s3api", "copy-object",
            "--bucket", bucket,
            "--copy-source", f"{bucket}/{img}",
            "--key", dest_path,
            "--endpoint-url", endpoint,
            "--profile", "r2"
        ]
        
        try:
            result = subprocess.run(cmd, capture_output=True, text=True)
            if result.returncode == 0:
                console.print(f"[bold green]✅ Copied: {img} → {dest_path}[/bold green]")
                success_count += 1
                copied_files.append((img, dest_path))  # Lưu thông tin file đã copy
            else:
                console.print(f"[bold red]❌ Failed: {img} - {result.stderr.strip()}[/bold red]")
                failed_count += 1
        except Exception as e:
            console.print(f"[bold red]❌ Error copying {img}: {e}[/bold red]")
            failed_count += 1
    
    # Tổng kết
    console.print(f"\n[bold blue]📊 KẾT QUẢ COPY:[/bold blue]")
    console.print(f"[bold green]✅ Thành công: {success_count}/{len(related_images)} ảnh[/bold green]")
    if failed_count > 0:
        console.print(f"[bold red]❌ Thất bại: {failed_count}/{len(related_images)} ảnh[/bold red]")
    
    if success_count > 0:
        # Sau khi copy thành công, kiểm tra lại và hiển thị bảng cập nhật
        console.print("\n[bold blue]🔄 Đang kiểm tra lại danh sách ảnh...[/bold blue]")
        updated_existing_images = check_existing_images()
        
        # Hiển thị bảng cập nhật
        updated_table = Table(title=f"Ảnh thuộc Folder con: {selected_folder_con} (Sau khi copy)")
        updated_table.add_column("STT", justify="right", style="cyan", no_wrap=True)
        updated_table.add_column("Image URL", style="magenta")
        updated_table.add_column("Tên file", style="green")
        updated_table.add_column("Trạng thái", style="yellow")
        
        for idx, row in enumerate(filtered_images, 1):
            image_url = row[0]
            filename = os.path.basename(urlparse(image_url).path) if image_url else ""
            
            # Kiểm tra xem ảnh đã tồn tại chưa
            is_in_root = filename in updated_existing_images
            
            # Kiểm tra xem file này có được copy trong lần này không
            was_copied_now = any(original for original, dest in copied_files if original == filename)
            
            if was_copied_now:
                status = "✅ Đã có (vừa copy)"
            elif is_in_root:
                status = "✅ Đã có"
            else:
                status = "❌ Chưa có"
            
            updated_table.add_row(str(idx), image_url or "", filename, status)
        
        console.print(updated_table)
        
        # Đánh dấu folder này đã được xử lý
        processed_folders.add(selected_folder_con)
        console.print(f"[bold green]📁 Đã đánh dấu folder '{selected_folder_con}' đã xử lý[/bold green]")
        
        # Hỏi có muốn tiếp tục không
        continue_choice = questionary.confirm("Có muốn tiếp tục copy ảnh khác không?").ask()
        if not continue_choice:
            console.print("[bold yellow]Đã dừng theo yêu cầu![/bold yellow]")
            break
    else:
        console.print(f"[bold red]❌ Tất cả ảnh đều copy thất bại![/bold red]")
        
        # Hỏi có muốn tiếp tục thử lại không
        retry_choice = questionary.confirm("Copy thất bại. Có muốn tiếp tục không?").ask()
        if not retry_choice:
            console.print("[bold yellow]Đã dừng theo yêu cầu![/bold yellow]")
            break
