"""
Web Server để chạy script từ xa qua mạng
Các máy khác có thể truy cập qua IP để chạy script
"""

from flask import Flask, render_template, request, jsonify, redirect, url_for
import subprocess
import threading
import os
import json
import socket
from datetime import datetime
import sys
import openpyxl
import unicodedata
import re
import requests
from urllib.parse import urlparse

# Import hỗ trợ Google Sheets
try:
    from config_sheets import USE_GOOGLE_SHEETS, get_data_source
    GOOGLE_SHEETS_AVAILABLE = True
except ImportError:
    USE_GOOGLE_SHEETS = False
    GOOGLE_SHEETS_AVAILABLE = False
    print("🔍 [INFO] Google Sheets không khả dụng, sử dụng Excel file")

app = Flask(__name__)

# Lưu trạng thái script
script_status = {
    'running': False,
    'last_run': None,
    'output': '',
    'error': ''
}

def get_local_ip():
    """Lấy IP local của máy"""
    try:
        # Kết nối tới Google DNS để lấy IP local
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except:
        return "127.0.0.1"

def get_data_handler():
    """
    Lấy data handler phù hợp (Google Sheets hoặc Excel)
    """
    if GOOGLE_SHEETS_AVAILABLE and USE_GOOGLE_SHEETS:
        try:
            handler = get_data_source()
            if handler:
                print("🔍 [INFO] Sử dụng Google Sheets")
                return handler, 'sheets'
        except Exception as e:
            print(f"🔍 [WARNING] Lỗi Google Sheets: {e}, fallback sang Excel")
    
    # Fallback sang Excel
    print("🔍 [INFO] Sử dụng Excel file")
    return None, 'excel'

def get_folders_from_data_source():
    """
    Lấy danh sách folder từ data source (Google Sheets hoặc Excel)
    """
    handler, source_type = get_data_handler()
    
    if source_type == 'sheets' and handler:
        # Sử dụng Google Sheets
        return handler.get_folders_from_column_c()
    else:
        # Sử dụng Excel file
        return get_folders_from_excel()

def get_images_from_data_source(selected_folder):
    """
    Lấy ảnh từ data source (Google Sheets hoặc Excel)
    """
    handler, source_type = get_data_handler()
    
    if source_type == 'sheets' and handler:
        # Sử dụng Google Sheets
        return handler.get_images_by_folder(selected_folder)
    else:
        # Sử dụng Excel file
        return get_images_from_excel(selected_folder)

def update_copy_result_to_data_source(image_info, new_link):
    """
    Cập nhật kết quả copy vào data source
    """
    handler, source_type = get_data_handler()
    
    if source_type == 'sheets' and handler:
        # Cập nhật Google Sheets
        return handler.update_copy_result(
            image_info.get('row_number', 0),
            image_info.get('folder_con', ''),
            new_link
        )
    else:
        # Cập nhật Excel file
        return update_excel_file(image_info, new_link)

def update_excel_safely(related_files, updated_rows, failed_files, folder_cha_slug, folder_con_slug, copied_files):
    """
    Cập nhật Excel file một cách an toàn với error handling
    """
    try:
        from config_sheets import EXCEL_PATH
    except ImportError:
        from config import EXCEL_PATH
    
    try:
        import openpyxl
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Home"]
        
        # Cập nhật các file thành công
        for i, row_num in enumerate(updated_rows):
            if row_num and row_num <= ws.max_row:
                try:
                    # Thêm dấu ✓ vào folder con (cột C)
                    original_folder = ws.cell(row=row_num, column=3).value or ""
                    if not str(original_folder).startswith('✓'):
                        ws.cell(row=row_num, column=3).value = f"✓ {original_folder}".strip()
                    
                    # Cập nhật cột D (Check) = "done"
                    ws.cell(row=row_num, column=4).value = "done"
                    
                    # Cập nhật cột E (Link mới)
                    if i < len(copied_files):
                        copied_filename = copied_files[i]
                        file_path_parts = []
                        
                        if folder_cha_slug and folder_cha_slug.strip():
                            file_path_parts.append(folder_cha_slug.strip())
                        if folder_con_slug and folder_con_slug.strip():
                            file_path_parts.append(folder_con_slug.strip())
                        if copied_filename and copied_filename.strip():
                            file_path_parts.append(copied_filename.strip())
                        
                        new_link = "/".join(file_path_parts)
                        while "//" in new_link:
                            new_link = new_link.replace("//", "/")
                        new_link = new_link.strip("/")
                        
                        ws.cell(row=row_num, column=5).value = new_link
                        
                except Exception as row_error:
                    print(f"🔍 [DEBUG] Error updating row {row_num}: {row_error}")
        
        # Cập nhật các file thất bại
        for file_info in related_files:
            file_filename = file_info.get('filename', '')
            row_num = file_info.get('row', 0)
            
            is_failed = any(file_filename in failed_msg for failed_msg in failed_files)
            if is_failed and row_num and row_num <= ws.max_row:
                try:
                    ws.cell(row=row_num, column=4).value = "error"
                except Exception as row_error:
                    print(f"🔍 [DEBUG] Error updating failed row {row_num}: {row_error}")
        
        # Lưu file với retry
        max_retries = 3
        for attempt in range(max_retries):
            try:
                wb.save(EXCEL_PATH)
                print(f"🔍 [DEBUG] Excel saved successfully (attempt {attempt + 1})")
                wb.close()
                return True
            except PermissionError as pe:
                if attempt < max_retries - 1:
                    print(f"🔍 [DEBUG] Permission error, retrying... (attempt {attempt + 1})")
                    import time
                    time.sleep(2)
                else:
                    wb.close()
                    return f"Excel đang được mở - vui lòng đóng Excel và thử lại"
            except Exception as save_error:
                if attempt < max_retries - 1:
                    print(f"🔍 [DEBUG] Save error, retrying... (attempt {attempt + 1}): {save_error}")
                    import time
                    time.sleep(1)
                else:
                    wb.close()
                    return f"Lỗi lưu Excel: {str(save_error)}"
        
        wb.close()
        return True
        
    except Exception as excel_error:
        print(f"🔍 [DEBUG] Excel update error: {excel_error}")
        return f"Lỗi cập nhật Excel: {str(excel_error)}"

def update_copy_result_to_data_source(image_info, new_link):
    """
    Cập nhật kết quả copy vào data source
    """
    handler, source_type = get_data_handler()
    
    if source_type == 'sheets' and handler:
        # Cập nhật Google Sheets
        return handler.update_copy_result(
            image_info.get('row_number', 0),
            image_info.get('folder_con', ''),
            new_link
        )
    else:
        # Cập nhật Excel file
        return update_excel_file(image_info, new_link)

def run_script_background(options=None):
    """Chạy script main.py trong background với tùy chọn"""
    global script_status
    try:
        script_status['running'] = True
        script_status['last_run'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        script_status['output'] = ''
        script_status['error'] = ''
        
        # Tạo file tùy chọn tạm thời
        if options:
            with open('temp_options.json', 'w', encoding='utf-8') as f:
                json.dump(options, f)
        
        # Chạy script main.py
        result = subprocess.run(
            [sys.executable, 'main.py', '--web-mode'],
            capture_output=True,
            text=True,
            cwd=os.path.dirname(os.path.abspath(__file__))
        )
        
        script_status['output'] = result.stdout
        if result.stderr:
            script_status['error'] = result.stderr
            
        # Xóa file tùy chọn tạm thời
        if os.path.exists('temp_options.json'):
            os.remove('temp_options.json')
            
    except Exception as e:
        script_status['error'] = str(e)
    finally:
        script_status['running'] = False

@app.route('/')
def index():
    """Trang chủ - hiển thị trạng thái và các bước tương tác"""
    local_ip = get_local_ip()
    return f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Script Đồng Bộ Ảnh Excel - R2</title>
        <meta charset="UTF-8">
        <style>
            body {{ font-family: Arial; margin: 40px; background: #f5f5f5; }}
            .container {{ max-width: 1290px; margin: 0 auto; background: white; padding: 30px; border-radius: 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }}
            .header {{ text-align: center; color: #333; margin-bottom: 30px; }}
            .status {{ padding: 15px; border-radius: 5px; margin: 20px 0; }}
            .status.running {{ background: #fff3cd; border-left: 4px solid #ffc107; }}
            .status.idle {{ background: #d1ecf1; border-left: 4px solid #17a2b8; }}
            .status.error {{ background: #f8d7da; border-left: 4px solid #dc3545; }}
            .btn {{ background: #007bff; color: white; padding: 12px 24px; border: none; border-radius: 5px; cursor: pointer; font-size: 16px; margin: 10px 5px; }}
            .btn:hover {{ background: #0056b3; }}
            .btn:disabled {{ background: #6c757d; cursor: not-allowed; }}
            .btn-success {{ background: #28a745; }}
            .btn-success:hover {{ background: #218838; }}
            .btn-warning {{ background: #ffc107; color: #212529; }}
            .btn-warning:hover {{ background: #e0a800; }}
            .btn-danger {{ background: #dc3545; }}
            .btn-danger:hover {{ background: #c82333; }}
            .output {{ background: #f8f9fa; padding: 15px; border-radius: 5px; font-family: monospace; white-space: pre-wrap; max-height: 400px; overflow-y: auto; }}
            .info {{ background: #e7f3ff; padding: 15px; border-radius: 5px; margin: 20px 0; }}
            .options {{ background: #f8f9fa; padding: 20px; border-radius: 5px; margin: 20px 0; }}
            .step {{ background: #f8f9fa; padding: 20px; border-radius: 5px; margin: 20px 0; border-left: 4px solid #007bff; }}
            .step.hidden {{ display: none; }}
            .checkbox-group {{ margin: 10px 0; }}
            .checkbox-group label {{ margin-left: 8px; }}
            .folder-list {{ max-height: 300px; overflow-y: auto; border: 1px solid #ddd; border-radius: 5px; }}
            .folder-item {{ padding: 10px; border-bottom: 1px solid #eee; cursor: pointer; }}
            .folder-item:hover {{ background: #f0f0f0; }}
            .folder-item.selected {{ background: #007bff; color: white; }}
            .image-table {{ width: 100%; border-collapse: collapse; margin: 15px 0; }}
            .image-table th, .image-table td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
            .image-table th {{ background: #f8f9fa; }}
            .image-table tr:hover {{ background: #f5f5f5; }}
            .image-item {{ cursor: pointer; }}
            .image-item.selected {{ background: #007bff; color: white; }}
            .status-done {{ color: #28a745; font-weight: bold; }}
            .status-error {{ color: #dc3545; font-weight: bold; }}
            .status-pending {{ color: #6c757d; font-weight: bold; }}
            .progress-container {{ width: 100%; background: #e9ecef; border-radius: 10px; margin: 15px 0; display: none; box-shadow: inset 0 2px 4px rgba(0,0,0,0.1); }}
            .progress-bar {{ 
                background: linear-gradient(45deg, #28a745, #20c997); 
                height: 30px; 
                border-radius: 10px; 
                transition: width 0.5s ease-in-out; 
                display: flex; 
                align-items: center; 
                justify-content: center; 
                color: white; 
                font-weight: bold; 
                position: relative;
                overflow: hidden;
            }}
            .progress-bar::before {{
                content: '';
                position: absolute;
                top: 0;
                left: -100%;
                width: 100%;
                height: 100%;
                background: linear-gradient(90deg, transparent, rgba(255,255,255,0.3), transparent);
                animation: shimmer 2s infinite;
            }}
            @keyframes shimmer {{
                0% {{ left: -100%; }}
                100% {{ left: 100%; }}
            }}
            .progress-text {{ 
                margin: 10px 0; 
                color: #495057; 
                font-weight: 500;
                display: flex;
                align-items: center;
            }}
            .spinner {{ 
                border: 2px solid #f3f3f3; 
                border-top: 2px solid #007bff; 
                border-radius: 50%; 
                width: 18px; 
                height: 18px; 
                animation: spin 1s linear infinite; 
                display: inline-block; 
                margin-right: 10px; 
            }}
            @keyframes spin {{ 
                0% {{ transform: rotate(0deg); }} 
                100% {{ transform: rotate(360deg); }} 
            }}
            @keyframes pulse {{
                0% {{ transform: scale(1); }}
                50% {{ transform: scale(1.02); }}
                100% {{ transform: scale(1); }}
            }}
        </style>
        <script>
            let currentStep = 1;
            let selectedFolder = '';
            let selectedImage = '';
            let folderData = [];
            let imageData = [];
            let lastCopyResult = null; // Lưu kết quả copy gần nhất
            
            function startWorkflow() {{
                console.log('🔍 [JS] Starting workflow...');
                
                // Lấy các tùy chọn
                const skipProcessed = document.getElementById('skipProcessed').checked;
                const processBlanks = document.getElementById('processBlanks').checked;
                const showOnlyOriginals = document.getElementById('showOnlyOriginals').checked;
                const viewCompletedFolders = document.getElementById('viewCompletedFolders').checked;
                
                console.log('🔍 [JS] Options:', {{skipProcessed, processBlanks, showOnlyOriginals, viewCompletedFolders}});
                
                // Ẩn bước 1, hiện bước 2
                document.getElementById('step1').classList.add('hidden');
                document.getElementById('step2').classList.remove('hidden');
                
                if (viewCompletedFolders) {{
                    document.getElementById('status').innerHTML = '🔄 Đang tải danh sách folder đã hoàn thành...';
                    // Thay đổi text của button để phù hợp
                    document.getElementById('selectFolderBtn').innerHTML = '👁️ Xem Chi Tiết';
                }} else {{
                    document.getElementById('status').innerHTML = '🔄 Đang tải danh sách folder...';
                    document.getElementById('selectFolderBtn').innerHTML = '▶️ Tiếp tục → Xem Ảnh';
                }}
                
                // Gửi request lấy danh sách folder
                console.log('🔍 [JS] Calling /get-folders API...');
                fetch('/get-folders', {{
                    method: 'POST',
                    headers: {{'Content-Type': 'application/json'}},
                    body: JSON.stringify({{
                        skipProcessed: skipProcessed,
                        processBlanks: processBlanks,
                        showOnlyOriginals: showOnlyOriginals,
                        viewCompletedFolders: viewCompletedFolders
                    }})
                }})
                .then(response => {{
                    console.log('🔍 [JS] API Response:', response);
                    return response.json();
                }})
                .then(data => {{
                    console.log('🔍 [JS] API Data:', data);
                    if(data.success) {{
                        folderData = data.folders;
                        displayFolders(data.folders);
                        document.getElementById('status').innerHTML = `✅ Tìm thấy ${{data.folders.length}} folder`;
                    }} else {{
                        console.error('🔍 [JS] API Error:', data.error);
                        document.getElementById('status').innerHTML = '❌ Lỗi: ' + data.error;
                    }}
                }})
                .catch(error => {{
                    console.error('🔍 [JS] Fetch Error:', error);
                    document.getElementById('status').innerHTML = '❌ Lỗi kết nối: ' + error.message;
                }});
            }}
            
            function displayFolders(folders) {{
                const folderList = document.getElementById('folderList');
                folderList.innerHTML = '';
                folders.forEach((folder, index) => {{
                    const div = document.createElement('div');
                    div.className = 'folder-item';
                    div.textContent = `${{index + 1}}. ${{folder}}`;
                    div.onclick = () => selectFolder(folder, div);
                    folderList.appendChild(div);
                }});
            }}
            
            function selectFolder(folder, element) {{
                selectedFolder = folder;
                document.querySelectorAll('.folder-item').forEach(item => item.classList.remove('selected'));
                element.classList.add('selected');
                document.getElementById('selectFolderBtn').disabled = false;
            }}
            
            function proceedToImages() {{
                if (!selectedFolder) return;
                
                document.getElementById('step2').classList.add('hidden');
                document.getElementById('step3').classList.remove('hidden');
                document.getElementById('status').innerHTML = `🔄 Đang tải ảnh từ folder "${{selectedFolder}}"...`;
                
                // Gửi request lấy danh sách ảnh
                fetch('/get-images', {{
                    method: 'POST',
                    headers: {{'Content-Type': 'application/json'}},
                    body: JSON.stringify({{
                        folder: selectedFolder
                    }})
                }})
                .then(response => response.json())
                .then(data => {{
                    if(data.success) {{
                        imageData = data.images;
                        displayImages(data.images);
                        
                        // Kiểm tra xem có phải mode xem folder đã hoàn thành không
                        // Mode này chỉ kích hoạt khi user chọn checkbox "Xem thư mục đã hoàn thành"
                        // KHÔNG phải tự động dựa trên trạng thái ảnh
                        const viewCompletedMode = document.getElementById('viewCompletedFolders').checked;
                        
                        if (viewCompletedMode) {{
                            document.getElementById('status').innerHTML = `👁️ Hiển thị ${{data.images.length}} ảnh trong folder đã hoàn thành "${{selectedFolder}}"`;
                            // Ẩn nút "Copy Ảnh Này" và thay đổi nút quay lại
                            document.getElementById('selectImageBtn').style.display = 'none';
                            const backButton = document.querySelector('#step3 .btn:not(#selectImageBtn)');
                            if (backButton) {{
                                backButton.innerHTML = '⬅️ Chọn thư mục khác';
                            }}
                        }} else {{
                            document.getElementById('status').innerHTML = `✅ Tìm thấy ${{data.images.length}} ảnh trong folder "${{selectedFolder}}"`;
                            document.getElementById('selectImageBtn').style.display = 'inline-block';
                        }}
                    }} else {{
                        document.getElementById('status').innerHTML = '❌ Lỗi: ' + data.error;
                    }}
                }});
            }}
            
            function displayImages(images) {{
                const imageTable = document.getElementById('imageTable');
                const tbody = imageTable.querySelector('tbody');
                tbody.innerHTML = '';
                
                // Kiểm tra xem có phải mode xem folder đã hoàn thành không
                // Dựa trên checkbox user chọn, KHÔNG phải trạng thái ảnh
                const viewCompletedMode = document.getElementById('viewCompletedFolders').checked;
                
                // Hiển thị/ẩn cột URL hoàn chỉnh
                const urlColumn = document.getElementById('urlColumn');
                const step3Title = document.getElementById('step3Title');
                
                if (viewCompletedMode) {{
                    urlColumn.style.display = 'table-cell';
                    step3Title.innerHTML = '👁️ Xem chi tiết thư mục đã hoàn thành';
                }} else {{
                    urlColumn.style.display = 'none';
                    step3Title.innerHTML = '🖼️ Bước 3: Chọn ảnh để copy';
                }}
                
                images.forEach((image, index) => {{
                    const row = document.createElement('tr');
                    row.className = 'image-item';
                    
                    // Debug: Log trạng thái mode
                    if (index === 0) {{
                        console.log('🔍 [JS] viewCompletedMode:', viewCompletedMode);
                        console.log('🔍 [JS] viewCompletedFolders checkbox:', document.getElementById('viewCompletedFolders').checked);
                    }}
                    
                    // Chỉ cho phép chọn ảnh nếu không phải mode xem hoàn thành
                    if (!viewCompletedMode) {{
                        row.onclick = () => selectImage(image, row);
                        row.style.cursor = 'pointer';
                    }} else {{
                        row.style.cursor = 'default';
                        row.title = 'Mode xem hoàn thành - không thể chọn ảnh';
                    }}
                    
                    // Xác định CSS class cho trạng thái
                    let statusClass = 'status-pending';
                    if (image.status.includes('✅')) {{
                        statusClass = 'status-done';
                    }} else if (image.status.includes('❌')) {{
                        statusClass = 'status-error';
                    }}
                    
                    // Tạo HTML cho URL hoàn chỉnh
                    let fullUrlCell = '';
                    if (viewCompletedMode && image.full_url) {{
                        fullUrlCell = `<td><a href="${{image.full_url}}" target="_blank" style="color: #007bff;">${{image.full_url}}</a></td>`;
                    }} else if (viewCompletedMode) {{
                        fullUrlCell = '<td style="color: #6c757d;">Chưa có URL</td>';
                    }}
                    
                    row.innerHTML = `
                        <td>${{index + 1}}</td>
                        <td style="max-width: 300px; overflow: hidden; text-overflow: ellipsis;">${{image.url}}</td>
                        <td>${{image.filename}}</td>
                        <td class="${{statusClass}}">${{image.status}}</td>
                        ${{fullUrlCell}}
                    `;
                    tbody.appendChild(row);
                }});
            }}
            
            function selectImage(image, element) {{
                selectedImage = image;
                document.querySelectorAll('.image-item').forEach(item => item.classList.remove('selected'));
                element.classList.add('selected');
                document.getElementById('selectImageBtn').disabled = false;
            }}
            
            function proceedToCopy() {{
                if (!selectedImage) return;
                
                document.getElementById('step3').classList.add('hidden');
                document.getElementById('step4').classList.remove('hidden');
                document.getElementById('status').innerHTML = `🔄 Đang preview cấu trúc thư mục...`;
                
                // Gửi request preview trước
                fetch('/preview-structure', {{
                    method: 'POST',
                    headers: {{'Content-Type': 'application/json'}},
                    body: JSON.stringify({{
                        folder: selectedFolder,
                        image: selectedImage
                    }})
                }})
                .then(response => response.json())
                .then(data => {{
                    if(data.success) {{
                        // Hiển thị preview
                        document.getElementById('copyInfo').innerHTML = `
                            <h4>📋 Preview cấu trúc thư mục:</h4>
                            <p><strong>Folder con được chọn:</strong> "${{selectedFolder}}"</p>
                            <p><strong>Folder cha:</strong> "${{data.structure.folder_cha_original || 'Không có'}}" → "${{data.structure.folder_cha_slug || 'không-co'}}"</p>
                            <p><strong>Folder con:</strong> "${{data.structure.folder_con_original || 'Không có'}}" → "${{data.structure.folder_con_slug || 'không-co'}}"</p>
                            <p><strong>Ảnh được chọn:</strong> ${{selectedImage.filename}}</p>
                            <p><strong>Đường dẫn đích:</strong> ${{data.structure.path}}</p>
                            <p><strong>URL cuối:</strong> <a href="${{data.structure.full_url}}" target="_blank">${{data.structure.full_url}}</a></p>
                            <div style="margin: 15px 0;">
                                <button class="btn btn-success" onclick="confirmCopy()">✅ Xác nhận Copy</button>
                                <button class="btn" onclick="cancelCopy()">❌ Hủy</button>
                            </div>
                        `;
                        document.getElementById('status').innerHTML = '📋 Preview cấu trúc - xác nhận để copy';
                    }} else {{
                        document.getElementById('status').innerHTML = '❌ Lỗi preview: ' + data.error;
                    }}
                }});
            }}
            
            function confirmCopy() {{
                // Hiển thị thanh tiến trình
                showProgressBar();
                updateProgress(5, 'Đang chuẩn bị copy ảnh...');
                
                document.getElementById('status').innerHTML = `🔄 Đang copy ảnh "${{selectedImage.filename}}"...`;
                
                // Mô phỏng các bước copy
                setTimeout(() => updateProgress(10, 'Đang kiểm tra AWS CLI...'), 200);
                setTimeout(() => updateProgress(15, 'Đang xác thực R2 credentials...'), 500);
                setTimeout(() => updateProgress(25, 'Đang kiểm tra file nguồn trên bucket...'), 800);
                
                // Gửi request copy thực tế
                fetch('/copy-image', {{
                    method: 'POST',
                    headers: {{'Content-Type': 'application/json'}},
                    body: JSON.stringify({{
                        folder: selectedFolder,
                        image: selectedImage
                    }})
                }})
                .then(response => {{
                    updateProgress(35, 'Đang nhận phản hồi từ server...');
                    return response.json();
                }})
                .then(data => {{
                    if(data.success) {{
                        updateProgress(50, 'Copy file thành công, đang cập nhật Excel...');
                        
                        setTimeout(() => {{
                            updateProgress(70, 'Đang lưu thay đổi vào Excel...');
                        }}, 300);
                        
                        setTimeout(() => {{
                            updateProgress(90, 'Đang hoàn thiện kết quả...');
                        }}, 600);
                        
                        setTimeout(() => {{
                            updateProgress(100, 'Hoàn thành thành công! ✅');
                            
                            setTimeout(() => {{
                                hideProgressBar();
                                
                                // Lưu kết quả copy để sử dụng trong Botble sync
                                lastCopyResult = data;
                                
                                document.getElementById('copyResult').innerHTML = `
                                    <div style="background: #d4edda; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                        <h4>✅ Copy thành công!</h4>
                                        <p><strong>Đã copy:</strong> ${{data.copied_count}} ảnh</p>
                                        <p><strong>Cấu trúc:</strong> ${{data.structure}}</p>
                                        <p><strong>R2 URL:</strong> <a href="${{data.r2_url}}" target="_blank">${{data.r2_url}}</a></p>
                                        <p><strong>Excel updates:</strong> ${{data.excel_updated || 'Đã cập nhật cột C, D, E'}}</p>
                                        <ul>
                                            ${{data.copied_files.map(file => `<li>${{file}}</li>`).join('')}}
                                        </ul>
                                        <div style="margin-top: 15px;">
                                            <button class="btn btn-success" onclick="proceedToBotbleSync()">🔄 Đồng bộ Botble →</button>
                                            <button class="btn" onclick="resetWorkflow()">🔄 Copy Ảnh Khác</button>
                                        </div>
                                    </div>
                                `;
                                document.getElementById('status').innerHTML = `✅ Copy thành công! ${{data.excel_updated || 'Đã cập nhật Excel'}}`;
                            }}, 800);
                        }}, 900);
                    }} else {{
                        updateProgress(100, 'Lỗi xảy ra! ❌');
                        
                        setTimeout(() => {{
                            hideProgressBar();
                            
                            document.getElementById('copyResult').innerHTML = `
                                <div style="background: #f8d7da; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                    <h4>❌ Copy thất bại!</h4>
                                    <p>${{data.error}}</p>
                                    ${{data.excel_updated ? `<p><strong>Excel update:</strong> ${{data.excel_updated}}</p>` : ''}}
                                </div>
                            `;
                            document.getElementById('status').innerHTML = '❌ Copy thất bại: ' + data.error;
                        }}, 800);
                    }}
                }})
                .catch(error => {{
                    updateProgress(100, 'Lỗi kết nối! ❌');
                    
                    setTimeout(() => {{
                        hideProgressBar();
                        
                        document.getElementById('copyResult').innerHTML = `
                            <div style="background: #f8d7da; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                <h4>❌ Lỗi kết nối!</h4>
                                <p>${{error.message}}</p>
                            </div>
                        `;
                        document.getElementById('status').innerHTML = '❌ Lỗi kết nối: ' + error.message;
                    }}, 800);
                }});
            }}
            
            function cancelCopy() {{
                // Quay lại bước chọn ảnh
                document.getElementById('step4').classList.add('hidden');
                document.getElementById('step3').classList.remove('hidden');
                document.getElementById('status').innerHTML = `📋 Đã hủy - chọn ảnh khác trong folder "${{selectedFolder}}"`;
            }}
            
            function resetWorkflow() {{
                currentStep = 1;
                selectedFolder = '';
                selectedImage = '';
                lastCopyResult = null; // Reset kết quả copy
                
                document.getElementById('step1').classList.remove('hidden');
                document.getElementById('step2').classList.add('hidden');
                document.getElementById('step3').classList.add('hidden');
                document.getElementById('step4').classList.add('hidden');
                document.getElementById('step5').classList.add('hidden'); // Ẩn step5 Botble sync
                
                // Ẩn các thanh tiến trình khi reset
                hideProgressBar();
                hideBotbleProgressBar();
                
                // Reset nội dung các step
                document.getElementById('copyResult').innerHTML = '';
                document.getElementById('botbleResult').innerHTML = '';
                document.getElementById('copyInfo').innerHTML = '';
                document.getElementById('botbleInfo').innerHTML = '';
                
                document.getElementById('status').innerHTML = '💤 Sẵn sàng bắt đầu workflow';
                document.getElementById('selectFolderBtn').disabled = true;
                document.getElementById('selectImageBtn').disabled = true;
            }}
            
            // Các function điều khiển thanh tiến trình
            function showProgressBar() {{
                document.getElementById('progressContainer').style.display = 'block';
                updateProgress(0, 'Khởi tạo...');
            }}
            
            function hideProgressBar() {{
                setTimeout(() => {{
                    document.getElementById('progressContainer').style.display = 'none';
                }}, 1000);
            }}
            
            function updateProgress(percent, message) {{
                const progressBar = document.getElementById('progressBar');
                const progressText = document.getElementById('progressText');
                
                progressBar.style.width = percent + '%';
                progressBar.textContent = percent + '%';
                
                // Thay đổi màu sắc theo tiến trình
                if (percent < 30) {{
                    progressBar.style.background = 'linear-gradient(45deg, #ffc107, #fd7e14)'; // Vàng cam
                }} else if (percent < 70) {{
                    progressBar.style.background = 'linear-gradient(45deg, #17a2b8, #007bff)'; // Xanh dương
                }} else if (percent < 100) {{
                    progressBar.style.background = 'linear-gradient(45deg, #28a745, #20c997)'; // Xanh lá
                }} else {{
                    progressBar.style.background = 'linear-gradient(45deg, #28a745, #20c997)'; // Xanh lá đậm cho hoàn thành
                }}
                
                if (message) {{
                    if (percent >= 100) {{
                        // Khi hoàn thành, ẩn spinner và hiển thị icon
                        const icon = message.includes('❌') ? '❌' : '✅';
                        progressText.innerHTML = `${{icon}} ${{message}}`;
                    }} else {{
                        // Đang xử lý, hiển thị spinner
                        progressText.innerHTML = `<span class="spinner"></span>${{message}}`;
                    }}
                }}
                
                // Hiệu ứng rung nhẹ khi hoàn thành
                if (percent >= 100) {{
                    progressBar.style.animation = 'pulse 0.5s ease-in-out';
                    setTimeout(() => {{
                        progressBar.style.animation = '';
                    }}, 500);
                }}
            }}
            
            // Function lọc folder theo search
            function filterFolders() {{
                const searchTerm = document.getElementById('folderSearch').value.toLowerCase();
                const folderItems = document.querySelectorAll('.folder-item');
                let visibleCount = 0;
                
                folderItems.forEach(item => {{
                    const folderName = item.textContent.toLowerCase();
                    if (folderName.includes(searchTerm)) {{
                        item.style.display = 'block';
                        visibleCount++;
                    }} else {{
                        item.style.display = 'none';
                    }}
                }});
                
                // Cập nhật status với số lượng
                if (searchTerm) {{
                    document.getElementById('status').innerHTML = `🔍 Tìm thấy ${{visibleCount}} folder phù hợp với "${{searchTerm}}"`;
                }} else {{
                    document.getElementById('status').innerHTML = `✅ Hiển thị tất cả ${{visibleCount}} folder`;
                }}
            }}
            
            // Function toggle chế độ xem
            function toggleViewMode() {{
                const checkbox = document.getElementById('viewCompletedFolders');
                const toggleBtn = document.getElementById('toggleModeBtn');
                
                // Đảo ngược trạng thái checkbox
                checkbox.checked = !checkbox.checked;
                
                // Cập nhật text nút
                if (checkbox.checked) {{
                    toggleBtn.innerHTML = '👁️ Chế độ xem hoàn thành';
                    toggleBtn.style.background = '#6c757d';
                }} else {{
                    toggleBtn.innerHTML = '🔄 Chế độ xem thường';
                    toggleBtn.style.background = '#007bff';
                }}
                
                // Refresh hiển thị ảnh
                if (imageData && imageData.length > 0) {{
                    displayImages(imageData);
                }}
                
                console.log('🔍 [JS] Toggled view mode to:', checkbox.checked ? 'View Completed' : 'Normal');
            }}
            
            // Function đồng bộ Botble
            function proceedToBotbleSync() {{
                document.getElementById('step4').classList.add('hidden');
                document.getElementById('step5').classList.remove('hidden');
                
                // Debug thông tin sẽ truyền
                console.log('🔄 [JS] Copy result data:', lastCopyResult);
                console.log('🔄 [JS] Selected folder:', selectedFolder);
                console.log('🔄 [JS] Selected image:', selectedImage);
                
                // Lấy thông tin từ kết quả copy
                const r2Url = lastCopyResult?.r2_url || 'Không có URL R2';
                const r2Path = lastCopyResult?.r2_path || 'Không có path R2';
                const folderInfo = lastCopyResult?.folder_info || {{}};
                
                // Hiển thị thông tin sẽ đồng bộ
                document.getElementById('botbleInfo').innerHTML = `
                    <h4>📋 Chuẩn bị đồng bộ dữ liệu:</h4>
                    <p><strong>Tên file ảnh:</strong> ${{selectedImage.filename}}</p>
                    <p><strong>Thư mục con:</strong> "${{selectedFolder}}"</p>
                    <p><strong>Folder cha:</strong> "${{folderInfo.folder_cha || 'Không có'}}"</p>
                    <p><strong>Folder con slug:</strong> "${{folderInfo.folder_con_slug || 'Không có'}}"</p>
                    <p><strong>URL R2 đã copy:</strong> <a href="${{r2Url}}" target="_blank">${{r2Url}}</a></p>
                    <p><strong>Path R2:</strong> ${{r2Path}}</p>
                    <div style="margin: 15px 0;">
                        <button class="btn btn-success" onclick="confirmBotbleSync()">✅ Bắt đầu đồng bộ</button>
                        <button class="btn" onclick="cancelBotbleSync()">❌ Bỏ qua</button>
                    </div>
                `;
                
                document.getElementById('status').innerHTML = '🔄 Sẵn sàng đồng bộ dữ liệu sang Botble CMS';
            }}
            
            function confirmBotbleSync() {{
                // Hiển thị thanh tiến trình Botble
                showBotbleProgressBar();
                updateBotbleProgress(5, 'Đang chuẩn bị dữ liệu đồng bộ...');
                
                document.getElementById('status').innerHTML = `🔄 Đang đồng bộ "${{selectedImage.filename}}" sang Botble...`;
                
                // Mô phỏng các bước đồng bộ
                setTimeout(() => updateBotbleProgress(10, 'Đang kết nối Botble API...'), 200);
                setTimeout(() => updateBotbleProgress(20, 'Đang xác thực API key...'), 500);
                setTimeout(() => updateBotbleProgress(30, 'Đang chuẩn bị payload...'), 800);
                
                // Gửi request đồng bộ thực tế
                fetch('/sync-botble', {{
                    method: 'POST',
                    headers: {{'Content-Type': 'application/json'}},
                    body: JSON.stringify({{
                        folder: selectedFolder,
                        image: selectedImage,
                        r2_url: lastCopyResult?.r2_url || '',
                        r2_path: lastCopyResult?.r2_path || '',
                        copy_result: lastCopyResult // Truyền toàn bộ kết quả copy để debug
                    }})
                }})
                .then(response => {{
                    updateBotbleProgress(40, 'Đang nhận phản hồi từ Botble...');
                    return response.json();
                }})
                .then(data => {{
                    if(data.success) {{
                        updateBotbleProgress(60, 'Đồng bộ thành công, đang so sánh URL...');
                        
                        setTimeout(() => {{
                            updateBotbleProgress(80, 'Đang kiểm tra tính nhất quán...');
                        }}, 300);
                        
                        setTimeout(() => {{
                            updateBotbleProgress(100, 'Hoàn thành đồng bộ! ✅');
                            
                            setTimeout(() => {{
                                hideBotbleProgressBar();
                                
                                // Hiển thị kết quả so sánh
                                const comparison = data.comparison || {{}};
                                let comparisonHtml = '';
                                
                                if (comparison.match) {{
                                    comparisonHtml = `
                                        <div style="background: #d4edda; padding: 15px; border-radius: 5px; margin: 10px 0;">
                                            <h5>✅ URL khớp hoàn toàn</h5>
                                            <p><strong>R2 URL:</strong> ${{lastCopyResult?.r2_path || comparison.r2_path || 'N/A'}}</p>
                                            <p><strong>Botble URL:</strong> ${{comparison.botble_url || 'N/A'}}</p>
                                        </div>
                                    `;
                                }} else {{
                                    comparisonHtml = `
                                        <div style="background: #fff3cd; padding: 15px; border-radius: 5px; margin: 10px 0;">
                                            <h5>⚠️ URL không khớp</h5>
                                            <p><strong>R2 URL:</strong> ${{lastCopyResult?.r2_path || comparison.r2_path || 'N/A'}}</p>
                                            <p><strong>Botble URL:</strong> ${{comparison.botble_url || 'N/A'}}</p>
                                            <p><strong>Lý do:</strong> ${{comparison.reason || 'Không rõ'}}</p>
                                        </div>
                                    `;
                                }}
                                
                                document.getElementById('botbleResult').innerHTML = `
                                    <div style="background: #d4edda; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                        <h4>✅ Đồng bộ Botble thành công!</h4>
                                        <p><strong>Folder:</strong> ${{data.data?.folder_name || selectedFolder}}</p>
                                        <p><strong>URL file:</strong> ${{data.data?.url_file || 'N/A'}}</p>
                                        <p><strong>Message:</strong> ${{data.message || 'File updated successfully'}}</p>
                                        
                                        ${{comparisonHtml}}
                                        
                                        <div style="margin-top: 15px;">
                                            <button class="btn btn-warning" onclick="checkOriginalFiles()">🗑️ Xóa Ảnh Gốc</button>
                                            <button class="btn btn-success" onclick="resetWorkflow()">🔄 Xử lý ảnh tiếp theo</button>
                                        </div>
                                    </div>
                                `;
                                document.getElementById('status').innerHTML = `✅ Hoàn thành! Đã đồng bộ sang Botble và so sánh URL`;
                            }}, 800);
                        }}, 900);
                    }} else {{
                        updateBotbleProgress(100, 'Lỗi đồng bộ! ❌');
                        
                        setTimeout(() => {{
                            hideBotbleProgressBar();
                            
                            document.getElementById('botbleResult').innerHTML = `
                                <div style="background: #f8d7da; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                    <h4>❌ Đồng bộ Botble thất bại!</h4>
                                    <p>${{data.error}}</p>
                                    <div style="margin-top: 15px;">
                                        <button class="btn btn-warning" onclick="checkOriginalFiles()">🗑️ Xóa Ảnh Gốc</button>
                                        <button class="btn" onclick="resetWorkflow()">🔄 Thử lại</button>
                                    </div>
                                </div>
                            `;
                            document.getElementById('status').innerHTML = '❌ Lỗi đồng bộ Botble: ' + data.error;
                        }}, 800);
                    }}
                }})
                .catch(error => {{
                    updateBotbleProgress(100, 'Lỗi kết nối Botble! ❌');
                    
                    setTimeout(() => {{
                        hideBotbleProgressBar();
                        
                        document.getElementById('botbleResult').innerHTML = `
                            <div style="background: #f8d7da; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                <h4>❌ Lỗi kết nối Botble API!</h4>
                                <p>${{error.message}}</p>
                                <div style="margin-top: 15px;">
                                    <button class="btn btn-warning" onclick="checkOriginalFiles()">🗑️ Xóa Ảnh Gốc</button>
                                    <button class="btn" onclick="resetWorkflow()">🔄 Thử lại</button>
                                </div>
                            </div>
                        `;
                        document.getElementById('status').innerHTML = '❌ Lỗi kết nối Botble: ' + error.message;
                    }}, 800);
                }});
            }}
            
            function cancelBotbleSync() {{
                // Quay lại bước 4 hoặc reset
                document.getElementById('step5').classList.add('hidden');
                document.getElementById('step4').classList.remove('hidden');
                document.getElementById('status').innerHTML = '⏭️ Đã bỏ qua đồng bộ Botble - có thể copy ảnh khác';
            }}
            
            // Function xóa ảnh gốc
            function checkOriginalFiles() {{
                document.getElementById('status').innerHTML = '🔍 Đang kiểm tra ảnh gốc cần xóa...';
                
                // Tạo payload để kiểm tra file gốc
                const payload = {{
                    image: selectedImage,
                    copy_result: lastCopyResult
                }};
                
                console.log('🗑️ [JS] Checking original files for:', selectedImage.filename);
                
                fetch('/check-original-files', {{
                    method: 'POST',
                    headers: {{'Content-Type': 'application/json'}},
                    body: JSON.stringify(payload)
                }})
                .then(response => response.json())
                .then(data => {{
                    if (data.success) {{
                        if (data.original_files && data.original_files.length > 0) {{
                            showOriginalFilesConfirmation(data.original_files);
                        }} else {{
                            document.getElementById('status').innerHTML = '✅ Không có ảnh gốc nào cần xóa';
                            alert('Không tìm thấy ảnh gốc nào cần xóa (có thể đã được xóa trước đó)');
                        }}
                    }} else {{
                        document.getElementById('status').innerHTML = '❌ Lỗi kiểm tra ảnh gốc';
                        alert('Lỗi kiểm tra ảnh gốc: ' + (data.error || 'Không rõ'));
                    }}
                }})
                .catch(error => {{
                    console.error('Error checking original files:', error);
                    document.getElementById('status').innerHTML = '❌ Lỗi kết nối khi kiểm tra ảnh gốc';
                    alert('Lỗi kết nối: ' + error.message);
                }});
            }}
            
            function showOriginalFilesConfirmation(originalFiles) {{
                const fileListHtml = originalFiles.map(file => {{
                    const newUrl = file.url.replace(
                        'https://feelex-dev-bucket/',
                        'https://pub-42a60bcc9e6445a28695676b91e947d9.r2.dev/'
                    );
                    const newPath = file.path.replace(
                        'https://feelex-dev-bucket/',
                        'https://pub-42a60bcc9e6445a28695676b91e947d9.r2.dev/'
                    );

                    return `
                        <div style="padding: 8px; border: 1px solid #ddd; margin: 5px 0; border-radius: 3px;">
                            <strong>${{file.filename}}</strong><br>
                            <small>📁 Path: ${{newPath}}</small><br>
                            <small>🔗 <a href="${{newUrl}}" target="_blank">Xem ảnh</a></small>
                        </div>
                    `;
                }}).join('');

                const confirmationHtml = `
                    <div style="background: #fff3cd; padding: 20px; border-radius: 5px; margin: 15px 0;">
                        <h4>⚠️ Xác nhận xóa ảnh gốc</h4>
                        <p>Tìm thấy <strong>${{originalFiles.length}}</strong> ảnh gốc chưa được xóa:</p>
                        <div style="max-height: 200px; overflow-y: auto; margin: 15px 0;">
                            ${{fileListHtml}}
                        </div>
                        <p style="color: #856404; font-weight: bold;">
                            ⚠️ Cảnh báo: Hành động này không thể hoàn tác!
                        </p>
                        <div style="margin-top: 15px;">
                            <button class="btn btn-danger" onclick='confirmDeleteOriginalFiles(${{JSON.stringify(originalFiles).replace(/"/g, '&quot;')}})'>
                                🗑️ Xóa tất cả ảnh gốc
                            </button>
                            <button class="btn" onclick="cancelDeleteOriginalFiles()">❌ Hủy bỏ</button>
                        </div>
                    </div>
                `;

                document.getElementById('botbleResult').innerHTML += confirmationHtml;
                document.getElementById('status').innerHTML = `⚠️ Cần xác nhận xóa ${{originalFiles.length}} ảnh gốc`;
            }}
            
            function confirmDeleteOriginalFiles(filesToDelete) {{
                document.getElementById('status').innerHTML = '🗑️ Đang xóa ảnh gốc...';
                
                const payload = {{
                    files_to_delete: filesToDelete
                }};
                
                console.log('🗑️ [JS] Deleting files:', filesToDelete);
                
                fetch('/delete-original-files', {{
                    method: 'POST',
                    headers: {{'Content-Type': 'application/json'}},
                    body: JSON.stringify(payload)
                }})
                .then(response => response.json())
                .then(data => {{
                    if (data.success) {{
                        const resultHtml = `
                            <div style="background: #d4edda; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                <h4>✅ Xóa ảnh gốc thành công!</h4>
                                <p><strong>Đã xóa:</strong> ${{data.deleted_count}} ảnh</p>
                                <ul>
                                    ${{data.deleted_files.map(file => `<li>🗑️ ${{file}}</li>`).join('')}}
                                </ul>
                                ${{data.failed_files && data.failed_files.length > 0 ? `
                                    <p style="color: #856404;"><strong>Thất bại:</strong></p>
                                    <ul>
                                        ${{data.failed_files.map(file => `<li>❌ ${{file}}</li>`).join('')}}
                                    </ul>
                                ` : ''}}
                            </div>
                        `;
                        
                        document.getElementById('botbleResult').innerHTML += resultHtml;
                        document.getElementById('status').innerHTML = `✅ Đã xóa ${{data.deleted_count}} ảnh gốc`;
                    }} else {{
                        document.getElementById('status').innerHTML = '❌ Lỗi xóa ảnh gốc';
                        alert('Lỗi xóa ảnh gốc: ' + (data.error || 'Không rõ'));
                    }}
                }})
                .catch(error => {{
                    console.error('Error deleting original files:', error);
                    document.getElementById('status').innerHTML = '❌ Lỗi kết nối khi xóa ảnh gốc';
                    alert('Lỗi kết nối: ' + error.message);
                }});
            }}
            
            function cancelDeleteOriginalFiles() {{
                // Ẩn phần xác nhận xóa
                document.getElementById('status').innerHTML = '⏭️ Đã hủy xóa ảnh gốc';
                // Không reload page, chỉ reset lại trạng thái
                // có thể reload hoặc ẩn confirmation box bằng cách khác nếu cần
            }}
            
            // Các function điều khiển thanh tiến trình Botble
            function showBotbleProgressBar() {{
                document.getElementById('botbleProgressContainer').style.display = 'block';
                updateBotbleProgress(0, 'Khởi tạo đồng bộ...');
            }}
            
            function hideBotbleProgressBar() {{
                setTimeout(() => {{
                    document.getElementById('botbleProgressContainer').style.display = 'none';
                }}, 1000);
            }}
            
            function updateBotbleProgress(percent, message) {{
                const progressBar = document.getElementById('botbleProgressBar');
                const progressText = document.getElementById('botbleProgressText');
                
                progressBar.style.width = percent + '%';
                progressBar.textContent = percent + '%';
                
                // Thay đổi màu sắc theo tiến trình (màu khác với progress bar chính)
                if (percent < 30) {{
                    progressBar.style.background = 'linear-gradient(45deg, #e83e8c, #fd7e14)'; // Hồng cam
                }} else if (percent < 70) {{
                    progressBar.style.background = 'linear-gradient(45deg, #6f42c1, #007bff)'; // Tím xanh
                }} else if (percent < 100) {{
                    progressBar.style.background = 'linear-gradient(45deg, #20c997, #28a745)'; // Xanh mint
                }} else {{
                    progressBar.style.background = 'linear-gradient(45deg, #28a745, #20c997)'; // Xanh đậm
                }}
                
                if (message) {{
                    if (percent >= 100) {{
                        const icon = message.includes('❌') ? '❌' : '✅';
                        progressText.innerHTML = `${{icon}} ${{message}}`;
                    }} else {{
                        progressText.innerHTML = `<span class="spinner"></span>${{message}}`;
                    }}
                }}
                
                // Hiệu ứng rung nhẹ khi hoàn thành
                if (percent >= 100) {{
                    progressBar.style.animation = 'pulse 0.5s ease-in-out';
                    setTimeout(() => {{
                        progressBar.style.animation = '';
                    }}, 500);
                }}
            }}
        </script>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>🖼️ Script Đồng Bộ Ảnh Excel → Cloudflare R2</h1>
                <p>Máy chủ: {local_ip}:5000</p>
            </div>
            
            <div id="status" class="status idle">
                � Sẵn sàng bắt đầu workflow
            </div>
            
            <!-- Bước 1: Tùy chọn -->
            <div id="step1" class="step">
                <h3>⚙️ Bước 1: Chọn tùy chọn</h3>
                <div class="checkbox-group">
                    <input type="checkbox" id="skipProcessed" checked>
                    <label for="skipProcessed">🚫 Bỏ qua folder đã xử lý (có dấu ✓)</label>
                </div>
                <div class="checkbox-group">
                    <input type="checkbox" id="processBlanks">
                    <label for="processBlanks">📂 Xử lý folder trống (blanks)</label>
                </div>
                <div class="checkbox-group">
                    <input type="checkbox" id="showOnlyOriginals" checked>
                    <label for="showOnlyOriginals">🖼️ Chỉ hiển thị ảnh gốc (không resize)</label>
                </div>
                <div class="checkbox-group">
                    <input type="checkbox" id="viewCompletedFolders">
                    <label for="viewCompletedFolders">👁️ Xem thư mục đã hoàn thành (done)</label>
                    <small style="display: block; color: #6c757d; margin-left: 20px;">⚠️ Khi bật, chỉ xem được ảnh, không thể chọn để copy</small>
                </div>
                <button class="btn btn-success" onclick="startWorkflow()">
                    ▶️ Bắt đầu → Chọn Folder
                </button>
            </div>
            
            <!-- Bước 2: Chọn folder -->
            <div id="step2" class="step hidden">
                <h3>📁 Bước 2: Chọn folder con</h3>
                
                <!-- Search filter -->
                <div style="margin-bottom: 15px;">
                    <input type="text" id="folderSearch" placeholder="🔍 Tìm kiếm thư mục..." 
                           style="width: 100%; padding: 10px; border: 1px solid #ddd; border-radius: 5px; font-size: 16px;"
                           onkeyup="filterFolders()">
                    <small style="color: #6c757d;">Gõ tên thư mục để lọc kết quả</small>
                </div>
                
                <div class="folder-list" id="folderList">
                    <!-- Danh sách folder sẽ được load ở đây -->
                </div>
                <div style="margin-top: 15px;">
                    <button class="btn btn-success" id="selectFolderBtn" disabled onclick="proceedToImages()">
                        ▶️ Tiếp tục → Xem Ảnh
                    </button>
                    <button class="btn" onclick="resetWorkflow()">
                        ⬅️ Quay lại
                    </button>
                </div>
            </div>
            
            <!-- Bước 3: Chọn ảnh -->
            <div id="step3" class="step hidden">
                <h3 id="step3Title">🖼️ Bước 3: Chọn ảnh để copy</h3>
                <table class="image-table" id="imageTable">
                    <thead>
                        <tr>
                            <th>STT</th>
                            <th>URL Gốc</th>
                            <th>Tên file</th>
                            <th>Trạng thái</th>
                            <th id="urlColumn" style="display: none;">URL Hoàn chỉnh</th>
                        </tr>
                    </thead>
                    <tbody>
                        <!-- Danh sách ảnh sẽ được load ở đây -->
                    </tbody>
                </table>
                <div style="margin-top: 15px;">
                    <button class="btn btn-success" id="selectImageBtn" disabled onclick="proceedToCopy()">
                        ▶️ Copy Ảnh Này
                    </button>
                    <button class="btn" onclick="toggleViewMode()" id="toggleModeBtn">
                        🔄 Chế độ xem thường
                    </button>
                    <button class="btn" onclick="resetWorkflow()">
                        ⬅️ Chọn lại Folder
                    </button>
                </div>
            </div>
            
            <!-- Bước 4: Preview và Copy -->
            <div id="step4" class="step hidden">
                <h3>🔍 Bước 4: Preview cấu trúc và Copy</h3>
                <div id="copyInfo"></div>
                
                <!-- Thanh tiến trình -->
                <div id="progressContainer" class="progress-container">
                    <div class="progress-text" id="progressText">Đang chuẩn bị...</div>
                    <div class="progress-bar" id="progressBar" style="width: 0%;">0%</div>
                </div>
                
                <div id="copyResult"></div>
            </div>
            
            
            <!-- Bước 5: Đồng bộ Botble -->
            <div id="step5" class="step hidden">
                <h3>🔄 Bước 5: Đồng bộ dữ liệu sang Botble CMS</h3>
                <div id="botbleInfo"></div>
                
                <!-- Thanh tiến trình Botble -->
                <div id="botbleProgressContainer" class="progress-container">
                    <div class="progress-text" id="botbleProgressText">Đang chuẩn bị đồng bộ...</div>
                    <div class="progress-bar" id="botbleProgressBar" style="width: 0%;">0%</div>
                </div>
                
                <div id="botbleResult"></div>
            </div>
            
            <div class="info">
                <h3>📋 Hướng dẫn sử dụng:</h3>
                <p><strong>Workflow hoàn chỉnh (5 bước):</strong></p>
                <ol>
                    <li><strong>Chọn tùy chọn:</strong> Bỏ qua folder đã xử lý, xử lý blanks, chỉ ảnh gốc, xem folder hoàn thành</li>
                    <li><strong>Chọn folder con:</strong> Từ danh sách có thể tìm kiếm</li>
                    <li><strong>Chọn ảnh cụ thể:</strong> Từ bảng hiển thị trạng thái</li>
                    <li><strong>Copy ảnh:</strong> Preview cấu trúc và copy sang R2 + cập nhật Excel</li>
                    <li><strong>🆕 Đồng bộ Botble:</strong> Gửi dữ liệu sang CMS và so sánh URL</li>
                </ol>
                <div style="background: #e7f3ff; padding: 10px; border-radius: 5px; margin: 10px 0; border-left: 4px solid #007bff;">
                    <strong>🆕 Tính năng mới - Đồng bộ Botble:</strong> Sau khi copy ảnh thành công, bạn có thể đồng bộ dữ liệu sang Botble CMS. Hệ thống sẽ tự động so sánh URL giữa R2 và Botble để đảm bảo tính nhất quán.
                </div>
                <div style="background: #fff3cd; padding: 10px; border-radius: 5px; margin: 10px 0; border-left: 4px solid #ffc107;">
                    <strong>⚠️ Lưu ý quan trọng:</strong> Vui lòng <strong>đóng file Excel</strong> trước khi copy để đảm bảo cập nhật cột D (Check) và E (Link mới) được lưu thành công!
                </div>
            </div>
        </div>
    </body>
    </html>
    """

@app.route('/get-folders', methods=['POST'])
def get_folders():
    """API endpoint để lấy danh sách folder con - hỗ trợ cả Google Sheets và Excel"""
    try:
        print("🔍 [DEBUG] Reading folder children from data source...")
        options = request.get_json() if request.is_json else {}
        print(f"🔍 [DEBUG] Options: {options}")
        
        # Lấy data handler phù hợp
        handler, source_type = get_data_handler()
        
        if source_type == 'sheets' and handler:
            # Sử dụng Google Sheets
            print("🔍 [DEBUG] Using Google Sheets")
            folders = handler.get_folders_from_column_c()
            
            # Xử lý options cho Google Sheets
            skip_processed = options.get('skipProcessed', True)
            process_blanks = options.get('processBlanks', False)
            view_completed_folders = options.get('viewCompletedFolders', False)
            
            # Filter folders theo options
            filtered_folders = []
            for folder in folders:
                # Xử lý logic filter 
                if skip_processed and folder.startswith('✓'):
                    if not view_completed_folders:
                        continue
                
                # Logic xử lý folder trống: 
                # - Nếu process_blanks = False → bỏ qua folder trống
                # - Nếu process_blanks = True → hiển thị folder trống
                if folder.lower() in ['blank', 'blanks', 'trống']:
                    if not process_blanks:
                        print(f"🔍 [DEBUG] Skipping blank folder '{folder}' (process_blanks=False)")
                        continue
                    else:
                        print(f"🔍 [DEBUG] Including blank folder '{folder}' (process_blanks=True)")
                
                filtered_folders.append(folder)
                print(f"🔍 [DEBUG] Added folder to list: '{folder}'")
            
            print(f"🔍 [DEBUG] Final filtered folders: {filtered_folders}")
            return jsonify({'success': True, 'folders': filtered_folders})
            
        else:
            # Fallback sang Excel file
            return get_folders_from_excel_file(options)
            
    except Exception as e:
        print(f"🔍 [DEBUG] Error: {str(e)}")
        import traceback
        print(f"🔍 [DEBUG] Traceback: {traceback.format_exc()}")
        return jsonify({'success': False, 'error': str(e)})

def get_folders_from_excel_file(options):
    """Lấy danh sách folder từ Excel file (fallback function)"""
    try:
        # Import cần thiết
        import openpyxl
        import traceback
        
        # Đọc trực tiếp từ Excel
        try:
            from config import EXCEL_PATH
            print(f"🔍 [DEBUG] Excel path: {EXCEL_PATH}")
        except ImportError as e:
            print(f"🔍 [DEBUG] Config import error: {e}")
            return jsonify({'success': False, 'error': f'Lỗi import config: {e}'})
        
        # Kiểm tra file Excel
        if not os.path.exists(EXCEL_PATH):
            print(f"🔍 [DEBUG] Excel file not found: {EXCEL_PATH}")
            return jsonify({'success': False, 'error': f'Không tìm thấy file Excel: {EXCEL_PATH}'})
        
        # Đọc Excel
        print("🔍 [DEBUG] Loading Excel workbook...")
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Home"]
        print(f"🔍 [DEBUG] Excel loaded, max row: {ws.max_row}")
        
        folders = []
        skip_processed = options.get('skipProcessed', True)
        process_blanks = options.get('processBlanks', False)
        view_completed_folders = options.get('viewCompletedFolders', False)
        
        print(f"🔍 [DEBUG] Processing options - skip_processed: {skip_processed}, process_blanks: {process_blanks}, view_completed: {view_completed_folders}")
        
        # Duyệt qua các dòng trong Excel để lấy folder con (cột C)
        # Cấu trúc Excel: A=Image URL, B=Folder cha, C=Folder con, D=Check
        folder_col = 3  # Cột C = Folder con
        check_col = 4   # Cột D = Check
        print(f"🔍 [DEBUG] Reading 'Folder con' from column C (index {folder_col})")
        
        for row in range(2, ws.max_row + 1):  # Bắt đầu từ dòng 2
            folder_name = ws.cell(row=row, column=folder_col).value
            check_status = ws.cell(row=row, column=check_col).value  # Đọc cột D
            
            # Nếu không có tên folder thì đặt là "Trống"
            if not folder_name or str(folder_name).strip() == "":
                if process_blanks and "Trống" not in folders:
                    folders.append("Trống")
                    print(f"🔍 [DEBUG] Added empty folder: Trống")
                continue
                
            folder_name = str(folder_name).strip()
            check_status_str = str(check_status).strip() if check_status else ""
            
            # Bỏ qua URL (nếu folder_name là URL thì skip)
            if folder_name.startswith('http'):
                print(f"🔍 [DEBUG] Skipping URL instead of folder name: {folder_name[:50]}...")
                continue
            
            # Xử lý tùy chọn xem folder đã hoàn thành
            if view_completed_folders:
                # Chỉ hiển thị folder có trạng thái "done"
                if check_status_str.lower() != "done":
                    continue
                print(f"🔍 [DEBUG] Found completed folder: {folder_name} (status: {check_status_str})")
            else:
                # Logic cũ - bỏ qua folder đã xử lý (có dấu ✓)
                if skip_processed and folder_name.startswith('✓'):
                    print(f"🔍 [DEBUG] Skipping processed folder: {folder_name}")
                    continue
            
            # Loại bỏ dấu ✓ nếu có để hiển thị tên gốc
            if folder_name.startswith('✓'):
                folder_name = folder_name[1:].strip()
            
            # Xử lý folder trống/blank
            if folder_name.lower() in ['blank', 'blanks']:
                if process_blanks and 'blanks' not in folders:
                    folders.append('blanks')
                    print(f"🔍 [DEBUG] Added blanks folder")
                continue
            
            # Chỉ thêm folder duy nhất (không trùng lặp)
            if folder_name not in folders:
                folders.append(folder_name)
                print(f"🔍 [DEBUG] Added folder: {folder_name}")
        
        # Sắp xếp danh sách folder
        folders.sort()
        
        print(f"🔍 [DEBUG] Found {len(folders)} unique folders: {folders[:10]}...")  # Hiện 10 đầu
        return jsonify({'success': True, 'folders': folders})
        
    except Exception as e:
        print(f"🔍 [DEBUG] Excel Error: {str(e)}")
        import traceback
        print(f"🔍 [DEBUG] Excel Traceback: {traceback.format_exc()}")
        return jsonify({'success': False, 'error': str(e)})
        view_completed_folders = options.get('viewCompletedFolders', False)
        
        print(f"🔍 [DEBUG] Processing options - skip_processed: {skip_processed}, process_blanks: {process_blanks}, view_completed: {view_completed_folders}")
        
        # Duyệt qua các dòng trong Excel để lấy folder con (cột C)
        # Cấu trúc Excel: A=Image URL, B=Folder cha, C=Folder con, D=Check
        folder_col = 3  # Cột C = Folder con
        check_col = 4   # Cột D = Check
        print(f"🔍 [DEBUG] Reading 'Folder con' from column C (index {folder_col})")
        
        for row in range(2, ws.max_row + 1):  # Bắt đầu từ dòng 2
            folder_name = ws.cell(row=row, column=folder_col).value
            check_status = ws.cell(row=row, column=check_col).value  # Đọc cột D
            
            # Nếu không có tên folder thì đặt là "Trống"
            if not folder_name or str(folder_name).strip() == "":
                if process_blanks and "Trống" not in folders:
                    folders.append("Trống")
                    print(f"🔍 [DEBUG] Added empty folder: Trống")
                continue
                
            folder_name = str(folder_name).strip()
            check_status_str = str(check_status).strip() if check_status else ""
            
            # Bỏ qua URL (nếu folder_name là URL thì skip)
            if folder_name.startswith('http'):
                print(f"🔍 [DEBUG] Skipping URL instead of folder name: {folder_name[:50]}...")
                continue
            
            # Xử lý tùy chọn xem folder đã hoàn thành
            if view_completed_folders:
                # Chỉ hiển thị folder có trạng thái "done"
                if check_status_str.lower() != "done":
                    continue
                print(f"🔍 [DEBUG] Found completed folder: {folder_name} (status: {check_status_str})")
            else:
                # Logic cũ - bỏ qua folder đã xử lý (có dấu ✓)
                if skip_processed and folder_name.startswith('✓'):
                    print(f"🔍 [DEBUG] Skipping processed folder: {folder_name}")
                    continue
            
            # Loại bỏ dấu ✓ nếu có để hiển thị tên gốc
            if folder_name.startswith('✓'):
                folder_name = folder_name[1:].strip()
            
            # Xử lý folder trống/blank
            if folder_name.lower() in ['blank', 'blanks']:
                if process_blanks and 'blanks' not in folders:
                    folders.append('blanks')
                    print(f"🔍 [DEBUG] Added blanks folder")
                continue
            
            # Chỉ thêm folder duy nhất (không trùng lặp)
            if folder_name not in folders:
                folders.append(folder_name)
                print(f"🔍 [DEBUG] Added folder: {folder_name}")
        
        # Sắp xếp danh sách folder
        folders.sort()
        
        print(f"🔍 [DEBUG] Found {len(folders)} unique folders: {folders[:10]}...")  # Hiện 10 đầu
        return jsonify({'success': True, 'folders': folders})
        
    except Exception as e:
        print(f"🔍 [DEBUG] Error: {str(e)}")
        import traceback
        print(f"🔍 [DEBUG] Traceback: {traceback.format_exc()}")
        return jsonify({'success': False, 'error': str(e)})

@app.route('/get-images', methods=['POST'])
def get_images():
    """API endpoint để lấy ảnh gốc trong folder - hỗ trợ cả Google Sheets và Excel"""
    try:
        print("🔍 [DEBUG] Reading original images from data source...")
        data = request.get_json()
        selected_folder = data.get('folder')
        print(f"🔍 [DEBUG] Selected folder: {selected_folder}")
        
        # Lấy data handler phù hợp
        handler, source_type = get_data_handler()
        
        if source_type == 'sheets' and handler:
            # Sử dụng Google Sheets
            print("🔍 [DEBUG] Using Google Sheets for images")
            images = handler.get_images_by_folder(selected_folder)
            return jsonify({'success': True, 'images': images})
            
        else:
            # Fallback sang Excel file
            return get_images_from_excel_file(selected_folder)
            
    except Exception as e:
        print(f"🔍 [DEBUG] Error: {str(e)}")
        import traceback
        print(f"🔍 [DEBUG] Traceback: {traceback.format_exc()}")
        return jsonify({'success': False, 'error': str(e)})

def get_images_from_excel_file(selected_folder):
    """Lấy ảnh từ Excel file (fallback function)"""
    try:
        import openpyxl
        
        # Đọc trực tiếp từ Excel
        from config import EXCEL_PATH
        
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Home"]
        
        images = []
        
        # Duyệt qua các dòng tìm folder phù hợp
        # Cấu trúc Excel: A=Image URL, B=Folder cha, C=Folder con, D=Check, E=Link mới
        for row in range(2, ws.max_row + 1):
            image_url = ws.cell(row=row, column=1).value      # Cột A = Image URL
            folder_cha = ws.cell(row=row, column=2).value     # Cột B = Folder cha
            folder_con = ws.cell(row=row, column=3).value     # Cột C = Folder con
            check_status = ws.cell(row=row, column=4).value   # Cột D = Check (done/error)
            link_moi = ws.cell(row=row, column=5).value       # Cột E = Link mới
            
            if not image_url:
                continue
                
            image_url = str(image_url).strip()
            folder_con_str = str(folder_con).strip() if folder_con else ""
            folder_cha_str = str(folder_cha).strip() if folder_cha else ""
            check_status_str = str(check_status).strip() if check_status else ""
            link_moi_str = str(link_moi).strip() if link_moi else ""
            
            # Loại bỏ dấu ✓ nếu có trong folder con
            if folder_con_str.startswith('✓'):
                folder_con_str = folder_con_str[1:].strip()
            
            # Xử lý folder trống
            if not folder_con_str and selected_folder == "Trống":
                pass  # Tiếp tục xử lý
            elif folder_con_str != selected_folder:
                continue
            
            # Lấy tên file từ URL
            parsed_url = urlparse(image_url)
            filename = os.path.basename(parsed_url.path)
            
            # Lọc bỏ ảnh resize - chỉ lấy ảnh gốc
            resize_patterns = [
                r'-\d+x\d+\.',          # -150x150. -300x300. -800x800.
                r'_\d+x\d+\.',          # _150x150. _300x300. _800x800.
                r'-(thumb|small|medium|large|xl|xxl)-',
                r'_(thumb|small|medium|large|xl|xxl)_',
                r'-(thumb|small|medium|large|xl|xxl)\.',
                r'_(thumb|small|medium|large|xl|xxl)\.'
            ]
            
            is_resize = False
            for pattern in resize_patterns:
                if re.search(pattern, filename.lower()):
                    is_resize = True
                    break
            
            # Bỏ qua ảnh resize
            if is_resize:
                print(f"🔍 [DEBUG] Skipping resize image: {filename}")
                continue
            
            # Kiểm tra trạng thái ảnh từ cột D (Check)
            if check_status_str.lower() == "done":
                status = "✅ Đã copy"
            elif check_status_str.lower() == "error":
                status = "❌ Lỗi"
            else:
                status = "⏳ Chưa copy"
            
            # Tạo URL hoàn chỉnh từ cột E nếu có
            full_url = ""
            if link_moi_str:
                from config import BUCKET
                full_url = f"https://pub-8b4bf5d94d4c480c9226ce63944f6d8b.r2.dev/{link_moi_str}"
            
            print(f"🔍 [DEBUG] Image {filename}: Check={check_status_str} → Status={status}, Full URL={full_url}")
            
            images.append({
                'url': image_url,
                'filename': filename,
                'folder_cha': folder_cha_str,  # Thêm folder cha
                'folder_con': folder_con_str,  # Thêm folder con
                'status': status,
                'check_value': check_status_str,  # Thêm giá trị gốc từ cột D
                'link_moi': link_moi_str,      # Thêm link mới từ cột E
                'full_url': full_url,          # URL hoàn chỉnh
                'row': row  # Lưu số dòng để cập nhật sau
            })
        
        print(f"🔍 [DEBUG] Found {len(images)} original images")
        return jsonify({'success': True, 'images': images})
        
    except Exception as e:
        print(f"🔍 [DEBUG] Error: {str(e)}")
        return jsonify({'success': False, 'error': str(e)})

@app.route('/preview-structure', methods=['POST'])
def preview_structure():
    """API endpoint để preview cấu trúc thư mục trước khi copy"""
    try:
        print("🔍 [DEBUG] Previewing folder structure...")
        data = request.get_json()
        folder = data.get('folder')  # Folder con được chọn
        image = data.get('image')
        
        # Import config
        from config import BUCKET
        
        # Lấy thông tin folder cha và folder con từ image data
        folder_cha = image.get('folder_cha', '')
        folder_con = image.get('folder_con', '')
        
        print(f"🔍 [DEBUG] Folder cha: '{folder_cha}', Folder con: '{folder_con}'")
        
        # Helper function để tạo clean path
        def create_clean_path(folder_cha_slug, folder_con_slug, filename):
            """Tạo đường dẫn sạch không có dấu / thừa"""
            path_parts = []
            
            # Thêm folder_cha_slug nếu có và không rỗng
            if folder_cha_slug and folder_cha_slug.strip():
                path_parts.append(folder_cha_slug.strip())
                
            # Thêm folder_con_slug nếu có và không rỗng  
            if folder_con_slug and folder_con_slug.strip():
                path_parts.append(folder_con_slug.strip())
                
            # Luôn thêm filename nếu có
            if filename and filename.strip():
                path_parts.append(filename.strip())
            
            # Join và clean path
            result_path = "/".join(path_parts)
            
            # Loại bỏ dấu / thừa
            while "//" in result_path:
                result_path = result_path.replace("//", "/")
                
            # Loại bỏ / ở đầu và cuối
            result_path = result_path.strip("/")
            
            return result_path
        
        # Tạo slug từ folder name
        def create_slug(text):
            if not text:
                return ""
            import re
            
            # Bản đồ ký tự tiếng Việt
            vietnamese_map = {
                'à': 'a', 'á': 'a', 'ả': 'a', 'ã': 'a', 'ạ': 'a',
                'ă': 'a', 'ằ': 'a', 'ắ': 'a', 'ẳ': 'a', 'ẵ': 'a', 'ặ': 'a',
                'â': 'a', 'ầ': 'a', 'ấ': 'a', 'ẩ': 'a', 'ẫ': 'a', 'ậ': 'a',
                'è': 'e', 'é': 'e', 'ẻ': 'e', 'ẽ': 'e', 'ẹ': 'e',
                'ê': 'e', 'ề': 'e', 'ế': 'e', 'ể': 'e', 'ễ': 'e', 'ệ': 'e',
                'ì': 'i', 'í': 'i', 'ỉ': 'i', 'ĩ': 'i', 'ị': 'i',
                'ò': 'o', 'ó': 'o', 'ỏ': 'o', 'õ': 'o', 'ọ': 'o',
                'ô': 'o', 'ồ': 'o', 'ố': 'o', 'ổ': 'o', 'ỗ': 'o', 'ộ': 'o',
                'ơ': 'o', 'ờ': 'o', 'ớ': 'o', 'ở': 'o', 'ỡ': 'o', 'ợ': 'o',
                'ù': 'u', 'ú': 'u', 'ủ': 'u', 'ũ': 'u', 'ụ': 'u',
                'ư': 'u', 'ừ': 'u', 'ứ': 'u', 'ử': 'u', 'ữ': 'u', 'ự': 'u',
                'ỳ': 'y', 'ý': 'y', 'ỷ': 'y', 'ỹ': 'y', 'ỵ': 'y',
                'đ': 'd',
                'À': 'A', 'Á': 'A', 'Ả': 'A', 'Ã': 'A', 'Ạ': 'A',
                'Ă': 'A', 'Ằ': 'A', 'Ắ': 'A', 'Ẳ': 'A', 'Ẵ': 'A', 'Ặ': 'A',
                'Â': 'A', 'Ầ': 'A', 'Ấ': 'A', 'Ẩ': 'A', 'Ẫ': 'A', 'Ậ': 'A',
                'È': 'E', 'É': 'E', 'Ẻ': 'E', 'Ẽ': 'E', 'Ẹ': 'E',
                'Ê': 'E', 'Ề': 'E', 'Ế': 'E', 'Ể': 'E', 'Ễ': 'E', 'Ệ': 'E',
                'Ì': 'I', 'Í': 'I', 'Ỉ': 'I', 'Ĩ': 'I', 'Ị': 'I',
                'Ò': 'O', 'Ó': 'O', 'Ỏ': 'O', 'Õ': 'O', 'Ọ': 'O',
                'Ô': 'O', 'Ồ': 'O', 'Ố': 'O', 'Ổ': 'O', 'Ỗ': 'O', 'Ộ': 'O',
                'Ơ': 'O', 'Ờ': 'O', 'Ớ': 'O', 'Ở': 'O', 'Ỡ': 'O', 'Ợ': 'O',
                'Ù': 'U', 'Ú': 'U', 'Ủ': 'U', 'Ũ': 'U', 'Ụ': 'U',
                'Ư': 'U', 'Ừ': 'U', 'Ứ': 'U', 'Ử': 'U', 'Ữ': 'U', 'Ự': 'U',
                'Ỳ': 'Y', 'Ý': 'Y', 'Ỷ': 'Y', 'Ỹ': 'Y', 'Ỵ': 'Y',
                'Đ': 'D'
            }
            
            # Thay thế ký tự tiếng Việt
            for vn_char, en_char in vietnamese_map.items():
                text = text.replace(vn_char, en_char)
            
            # Chuyển thành chữ thường
            text = text.lower()
            
            # Thay thế các ký tự đặc biệt và khoảng trắng bằng dấu gạch ngang
            text = re.sub(r'[^a-zA-Z0-9]+', '-', text)
            
            # Loại bỏ dấu gạch ngang ở đầu và cuối
            text = text.strip('-')
            
            # Loại bỏ dấu gạch ngang kép
            while '--' in text:
                text = text.replace('--', '-')
            
            return text
        
        folder_cha_slug = create_slug(folder_cha) if folder_cha else ""
        folder_con_slug = create_slug(folder_con) if folder_con else ""
        filename = image['filename']
        
        print(f"🔍 [DEBUG] Slugs - folder_cha_slug: '{folder_cha_slug}', folder_con_slug: '{folder_con_slug}', filename: '{filename}'")
        
        # Sử dụng helper function để tạo clean path
        dest_path = create_clean_path(folder_cha_slug, folder_con_slug, filename)
        full_url = f"https://{BUCKET}/{dest_path}"
        
        # Tạo cấu trúc preview
        structure = {
            'bucket': BUCKET,
            'folder_cha_original': folder_cha,
            'folder_con_original': folder_con,
            'folder_cha_slug': folder_cha_slug,
            'folder_con_slug': folder_con_slug,
            'path': dest_path,
            'full_url': full_url,
            'filename': filename
        }
        
        print(f"🔍 [DEBUG] Structure: {structure}")
        return jsonify({'success': True, 'structure': structure})
        
    except Exception as e:
        print(f"🔍 [DEBUG] Error: {str(e)}")
        return jsonify({'success': False, 'error': str(e)})

@app.route('/copy-image', methods=['POST'])
def copy_image():
    """API endpoint để copy ảnh và cập nhật trạng thái"""
    try:
        print("🔍 [DEBUG] Starting image copy with status update...")
        data = request.get_json()
        folder = data.get('folder')
        image = data.get('image')
        
        print(f"🔍 [DEBUG] Folder: {folder}, Image: {image['filename']}")
        
        # Import config phù hợp
        try:
            from config_sheets import BUCKET, ENDPOINT, AWS_PROFILE
            print("🔍 [DEBUG] Using config_sheets for copy operation")
        except ImportError:
            from config import BUCKET, ENDPOINT, AWS_PROFILE
            print("🔍 [DEBUG] Fallback to config.py for copy operation")
        
        # Lấy data handler để tìm related files
        handler, source_type = get_data_handler()
        print(f"🔍 [DEBUG] Using data source: {source_type}")
        
        # Lấy thông tin folder cha và folder con từ image data
        folder_cha = image.get('folder_cha', '')
        folder_con = image.get('folder_con', '')
        
        print(f"🔍 [DEBUG] Folder cha: '{folder_cha}', Folder con: '{folder_con}'")
        
        # Tạo slug từ folder name
        def create_slug(text):
            if not text:
                return ""
            import re
            
            # Bản đồ ký tự tiếng Việt
            vietnamese_map = {
                'à': 'a', 'á': 'a', 'ả': 'a', 'ã': 'a', 'ạ': 'a',
                'ă': 'a', 'ằ': 'a', 'ắ': 'a', 'ẳ': 'a', 'ẵ': 'a', 'ặ': 'a',
                'â': 'a', 'ầ': 'a', 'ấ': 'a', 'ẩ': 'a', 'ẫ': 'a', 'ậ': 'a',
                'è': 'e', 'é': 'e', 'ẻ': 'e', 'ẽ': 'e', 'ẹ': 'e',
                'ê': 'e', 'ề': 'e', 'ế': 'e', 'ể': 'e', 'ễ': 'e', 'ệ': 'e',
                'ì': 'i', 'í': 'i', 'ỉ': 'i', 'ĩ': 'i', 'ị': 'i',
                'ò': 'o', 'ó': 'o', 'ỏ': 'o', 'õ': 'o', 'ọ': 'o',
                'ô': 'o', 'ồ': 'o', 'ố': 'o', 'ổ': 'o', 'ỗ': 'o', 'ộ': 'o',
                'ơ': 'o', 'ờ': 'o', 'ớ': 'o', 'ở': 'o', 'ỡ': 'o', 'ợ': 'o',
                'ù': 'u', 'ú': 'u', 'ủ': 'u', 'ũ': 'u', 'ụ': 'u',
                'ư': 'u', 'ừ': 'u', 'ứ': 'u', 'ử': 'u', 'ữ': 'u', 'ự': 'u',
                'ỳ': 'y', 'ý': 'y', 'ỷ': 'y', 'ỹ': 'y', 'ỵ': 'y',
                'đ': 'd',
                'À': 'A', 'Á': 'A', 'Ả': 'A', 'Ã': 'A', 'Ạ': 'A',
                'Ă': 'A', 'Ằ': 'A', 'Ắ': 'A', 'Ẳ': 'A', 'Ẵ': 'A', 'Ặ': 'A',
                'Â': 'A', 'Ầ': 'A', 'Ấ': 'A', 'Ẩ': 'A', 'Ẫ': 'A', 'Ậ': 'A',
                'È': 'E', 'É': 'E', 'Ẻ': 'E', 'Ẽ': 'E', 'Ẹ': 'E',
                'Ê': 'E', 'Ề': 'E', 'Ế': 'E', 'Ể': 'E', 'Ễ': 'E', 'Ệ': 'E',
                'Ì': 'I', 'Í': 'I', 'Ỉ': 'I', 'Ĩ': 'I', 'Ị': 'I',
                'Ò': 'O', 'Ó': 'O', 'Ỏ': 'O', 'Õ': 'O', 'Ọ': 'O',
                'Ô': 'O', 'Ồ': 'O', 'Ố': 'O', 'Ổ': 'O', 'Ỗ': 'O', 'Ộ': 'O',
                'Ơ': 'O', 'Ờ': 'O', 'Ớ': 'O', 'Ở': 'O', 'Ỡ': 'O', 'Ợ': 'O',
                'Ù': 'U', 'Ú': 'U', 'Ủ': 'U', 'Ũ': 'U', 'Ụ': 'U',
                'Ư': 'U', 'Ừ': 'U', 'Ứ': 'U', 'Ử': 'U', 'Ữ': 'U', 'Ự': 'U',
                'Ỳ': 'Y', 'Ý': 'Y', 'Ỷ': 'Y', 'Ỹ': 'Y', 'Ỵ': 'Y',
                'Đ': 'D'
            }
            
            # Thay thế ký tự tiếng Việt
            for vn_char, en_char in vietnamese_map.items():
                text = text.replace(vn_char, en_char)
            
            # Chuyển thành chữ thường
            text = text.lower()
            
            # Thay thế các ký tự đặc biệt và khoảng trắng bằng dấu gạch ngang
            text = re.sub(r'[^a-zA-Z0-9]+', '-', text)
            
            # Loại bỏ dấu gạch ngang ở đầu và cuối
            text = text.strip('-')
            
            # Loại bỏ dấu gạch ngang kép
            while '--' in text:
                text = text.replace('--', '-')
            
            return text
        
        folder_cha_slug = create_slug(folder_cha) if folder_cha else ""
        folder_con_slug = create_slug(folder_con) if folder_con else ""
        filename = image['filename']
        image_url = image['url']
        
        # Tạo đường dẫn đích trên R2: {folder_cha_slug}/{folder_con_slug}/{filename}
        # Chỉ thêm các phần không rỗng và không phải chuỗi trống vào path
        path_parts = []
        
        # Thêm folder_cha_slug nếu có và không rỗng
        if folder_cha_slug and folder_cha_slug.strip():
            path_parts.append(folder_cha_slug.strip())
            
        # Thêm folder_con_slug nếu có và không rỗng  
        if folder_con_slug and folder_con_slug.strip():
            path_parts.append(folder_con_slug.strip())
            
        # Luôn thêm filename
        if filename and filename.strip():
            path_parts.append(filename.strip())
        
        print(f"🔍 [DEBUG] Copy - Path parts after filtering: {path_parts}")
        
        # Join các phần với dấu /
        r2_path = "/".join(path_parts)
        
        # Loại bỏ dấu / thừa và normalize path
        while "//" in r2_path:
            r2_path = r2_path.replace("//", "/")
            
        # Loại bỏ / ở đầu và cuối nếu có
        r2_path = r2_path.strip("/")
        
        print(f"🔍 [DEBUG] Copy - Final cleaned r2_path: '{r2_path}'")
        
        # Lấy tên file nguồn từ URL (file đã có sẵn trong bucket)
        source_filename = os.path.basename(urlparse(image_url).path)
        
        print(f"🔍 [DEBUG] Checking if source file exists: {source_filename}")
        
        # Kiểm tra file nguồn có tồn tại trong bucket không
        # Thử tìm AWS CLI trong các đường dẫn thường gặp
        aws_executable = 'aws'
        possible_paths = [
            'aws',  # Trong PATH
            r'C:\Program Files\Amazon\AWSCLIV2\aws.exe',  # Cài đặt mặc định Windows
            r'C:\Program Files (x86)\Amazon\AWSCLIV2\aws.exe',  # 32-bit
            r'C:\Users\%USERNAME%\AppData\Local\Programs\Amazon\AWSCLIV2\aws.exe',  # User install
            r'%USERPROFILE%\AppData\Local\Programs\Amazon\AWSCLIV2\aws.exe'  # User profile
        ]
        
        # Tìm AWS CLI executable
        for path in possible_paths:
            expanded_path = os.path.expanduser(os.path.expandvars(path))
            print(f"🔍 [DEBUG] Checking AWS CLI path: {expanded_path}")
            
            if path == 'aws':
                # Kiểm tra trong PATH
                try:
                    test_result = subprocess.run([path, '--version'], capture_output=True, text=True, timeout=5)
                    if test_result.returncode == 0:
                        aws_executable = path
                        print(f"🔍 [DEBUG] ✅ Found AWS CLI in PATH: {path}")
                        break
                except (FileNotFoundError, subprocess.TimeoutExpired):
                    continue
            else:
                # Kiểm tra đường dẫn cụ thể
                if os.path.exists(expanded_path):
                    aws_executable = expanded_path
                    print(f"🔍 [DEBUG] ✅ Found AWS CLI at: {expanded_path}")
                    break
        
        print(f"🔍 [DEBUG] Using AWS executable: {aws_executable}")
        
        check_cmd = [
            aws_executable, 's3api', 'list-objects-v2',
            '--bucket', BUCKET,
            '--prefix', source_filename,
            '--endpoint-url', ENDPOINT,
            '--profile', AWS_PROFILE,
            '--query', 'Contents[].Key',
            '--output', 'text'
        ]
        
        print(f"🔍 [DEBUG] Check command: {' '.join(check_cmd)}")
        
        try:
            print(f"🔍 [DEBUG] Executing check command with timeout 30s...")
            check_result = subprocess.run(check_cmd, capture_output=True, text=True, timeout=30)
            print(f"🔍 [DEBUG] Check result code: {check_result.returncode}")
            print(f"🔍 [DEBUG] Check stdout: '{check_result.stdout}'")
            print(f"🔍 [DEBUG] Check stderr: '{check_result.stderr}'")
            
            if check_result.returncode != 0:
                # Kiểm tra lỗi cụ thể
                stderr_msg = check_result.stderr.strip()
                stdout_msg = check_result.stdout.strip()
                combined_msg = f"{stderr_msg} {stdout_msg}".strip()
                
                print(f"🔍 [DEBUG] Combined error message: '{combined_msg}'")
                
                if 'profile' in combined_msg.lower() or 'could not be found' in combined_msg.lower():
                    return jsonify({
                        'success': False,
                        'error': f'Lỗi AWS profile "r2" không tồn tại. Vui lòng chạy: aws configure --profile r2'
                    })
                elif 'credentials' in combined_msg.lower() or 'unable to locate credentials' in combined_msg.lower():
                    return jsonify({
                        'success': False,
                        'error': f'Lỗi AWS credentials. Kiểm tra file ~/.aws/credentials có profile [r2] với Access Key và Secret Key'
                    })
                elif 'endpoint' in combined_msg.lower() or 'could not connect' in combined_msg.lower():
                    return jsonify({
                        'success': False,
                        'error': f'Lỗi kết nối endpoint R2: {ENDPOINT}. Kiểm tra mạng và URL endpoint.'
                    })
                elif 'access denied' in combined_msg.lower() or 'forbidden' in combined_msg.lower():
                    return jsonify({
                        'success': False,
                        'error': f'Lỗi quyền truy cập bucket {BUCKET}. Kiểm tra Access Key có quyền đọc bucket.'
                    })
                else:
                    return jsonify({
                        'success': False,
                        'error': f'Lỗi AWS CLI: {combined_msg}'
                    })
            
            # Kiểm tra output có chứa tên file không
            found_files = check_result.stdout.strip()
            print(f"🔍 [DEBUG] Found files output: '{found_files}'")
            
            if not found_files:
                return jsonify({
                    'success': False,
                    'error': f'Không tìm thấy file "{source_filename}" trong bucket {BUCKET}. Bucket có thể trống hoặc file không tồn tại.'
                })
            elif source_filename not in found_files:
                return jsonify({
                    'success': False,
                    'error': f'File "{source_filename}" không tồn tại trong bucket {BUCKET}. Các file tìm thấy: {found_files}'
                })
            
            print(f"🔍 [DEBUG] ✅ Source file confirmed exists: {source_filename}")
            
        except FileNotFoundError as fnf_error:
            print(f"🔍 [DEBUG] FileNotFoundError: {fnf_error}")
            return jsonify({
                'success': False,
                'error': 'AWS CLI không tìm thấy trong PATH. Vui lòng cài đặt AWS CLI và restart terminal, hoặc kiểm tra PATH environment variable.'
            })
        except subprocess.TimeoutExpired:
            print(f"🔍 [DEBUG] Command timeout after 30 seconds")
            return jsonify({
                'success': False,
                'error': 'Timeout khi kiểm tra file nguồn (30s). Kiểm tra kết nối mạng và endpoint R2.'
            })
        except Exception as check_error:
            print(f"🔍 [DEBUG] Unexpected error: {type(check_error).__name__}: {check_error}")
            return jsonify({
                'success': False,
                'error': f'Lỗi không mong đợi: {type(check_error).__name__}: {str(check_error)}'
            })
        
        # Tìm tất cả ảnh liên quan (gốc + resize) từ data source
        print(f"🔍 [DEBUG] Finding all related images for: {filename}")
        
        base_name = os.path.splitext(filename)[0]  # Tên không có extension
        related_files = []
        
        if source_type == 'sheets' and handler:
            # Sử dụng Google Sheets
            print("🔍 [DEBUG] Finding related files from Google Sheets...")
            try:
                data = handler.get_all_data()
                if data:
                    for i, row in enumerate(data):
                        if i == 0:  # Skip header
                            continue
                        
                        # Đảm bảo row có đủ cột
                        while len(row) < 5:
                            row.append("")
                        
                        current_url = row[0].strip() if len(row) > 0 else ""
                        current_folder_cha = row[1].strip() if len(row) > 1 else ""
                        current_folder_con = row[2].strip() if len(row) > 2 else ""
                        
                        if not current_url:
                            continue
                        
                        # Clean folder con
                        if current_folder_con.startswith('✓'):
                            current_folder_con = current_folder_con[1:].strip()
                        
                        # Kiểm tra folder match
                        folder_match = False
                        if folder == "Trống":
                            folder_match = (not current_folder_con or current_folder_con == "")
                        else:
                            folder_match = (current_folder_con == folder)
                        
                        if folder_match:
                            current_filename = os.path.basename(current_url)
                            current_base = os.path.splitext(current_filename)[0]
                            
                            # Nếu cùng tiền tố (ảnh gốc + resize)
                            if current_base == base_name or current_base.startswith(base_name + '-') or current_base.startswith(base_name + '_'):
                                related_files.append({
                                    'filename': current_filename,
                                    'row': i + 1,  # 1-based for Google Sheets
                                    'url': current_url
                                })
                                print(f"🔍 [DEBUG] Found related file from Google Sheets: {current_filename}")
                
            except Exception as e:
                print(f"🔍 [DEBUG] Error finding related files from Google Sheets: {e}")
        
        else:
            # Fallback: sử dụng Excel file
            print("🔍 [DEBUG] Finding related files from Excel...")
            try:
                from config_sheets import EXCEL_PATH
            except ImportError:
                from config import EXCEL_PATH
            
            try:
                import openpyxl
                wb = openpyxl.load_workbook(EXCEL_PATH)
                ws = wb["Home"]
                
                for row in range(2, ws.max_row + 1):
                    current_folder_con = ws.cell(row=row, column=3).value  # Cột C = Folder con
                    current_url = ws.cell(row=row, column=1).value         # Cột A = URL
                    
                    if not current_folder_con or not current_url:
                        continue
                        
                    current_folder_con = str(current_folder_con).strip()
                    if current_folder_con.startswith('✓'):
                        current_folder_con = current_folder_con[1:].strip()
                    
                    # Kiểm tra folder con phù hợp
                    if (current_folder_con == folder or (not current_folder_con and folder == "Trống")):
                        current_filename = os.path.basename(urlparse(current_url).path)
                        current_base = os.path.splitext(current_filename)[0]
                        
                        # Nếu cùng tiền tố (ảnh gốc + resize)
                        if current_base == base_name or current_base.startswith(base_name + '-') or current_base.startswith(base_name + '_'):
                            related_files.append({
                                'filename': current_filename,
                                'row': row,
                                'url': current_url
                            })
                            print(f"🔍 [DEBUG] Found related file from Excel: {current_filename}")
                            
            except Exception as e:
                print(f"🔍 [DEBUG] Error finding related files from Excel: {e}")
        
        print(f"🔍 [DEBUG] Total related files found from data source: {len(related_files)}")
        
        # Tìm kiếm bổ sung trực tiếp từ AWS S3 để lấy các ảnh resize
        print(f"🔍 [DEBUG] Searching for additional resize images from AWS S3...")
        try:
            # Tìm tất cả file có tiền tố giống base_name trong bucket
            search_cmd = [
                aws_executable, 's3api', 'list-objects-v2',
                '--bucket', BUCKET,
                '--prefix', base_name,  # Tìm tất cả file có tiền tố = base_name
                '--endpoint-url', ENDPOINT,
                '--profile', AWS_PROFILE,
                '--query', 'Contents[].Key',
                '--output', 'text'
            ]
            
            print(f"🔍 [DEBUG] AWS search command: {' '.join(search_cmd)}")
            
            search_result = subprocess.run(search_cmd, capture_output=True, text=True, timeout=30)
            
            if search_result.returncode == 0:
                found_files = search_result.stdout.strip()
                if found_files:
                    s3_files = found_files.split('\t') if '\t' in found_files else [found_files]
                    
                    # Lọc các file thực sự liên quan
                    for s3_file in s3_files:
                        s3_file = s3_file.strip()
                        if not s3_file:
                            continue
                            
                        s3_filename = os.path.basename(s3_file)
                        s3_base = os.path.splitext(s3_filename)[0]
                        
                        # Kiểm tra nếu file này thực sự liên quan (cùng base_name hoặc resize)
                        if (s3_base == base_name or 
                            s3_base.startswith(base_name + '-') or 
                            s3_base.startswith(base_name + '_')):
                            
                            # Kiểm tra file này đã có trong related_files chưa
                            already_exists = any(rf['filename'] == s3_filename for rf in related_files)
                            
                            if not already_exists:
                                related_files.append({
                                    'filename': s3_filename,
                                    'row': None,  # Không có row trong data source
                                    'url': f"https://{BUCKET}/{s3_file}",
                                    'source': 'aws_s3'  # Đánh dấu nguồn từ S3
                                })
                                print(f"🔍 [DEBUG] Found additional S3 file: {s3_filename}")
                    
                    print(f"🔍 [DEBUG] Found {len([rf for rf in related_files if rf.get('source') == 'aws_s3'])} additional files from S3")
                else:
                    print(f"🔍 [DEBUG] No additional files found in S3 with prefix: {base_name}")
            else:
                print(f"🔍 [DEBUG] AWS S3 search failed: {search_result.stderr}")
                
        except Exception as e:
            print(f"🔍 [DEBUG] Error searching S3 for related files: {e}")
        
        print(f"🔍 [DEBUG] Total related files found (data source + S3): {len(related_files)}")
        
        # Khởi tạo biến để track các dòng đã update
        updated_rows = []
        
        # Kiểm tra AWS CLI có sẵn không trước khi copy batch
        if aws_executable == 'aws':
            try:
                test_result = subprocess.run(['aws', '--version'], capture_output=True, text=True, timeout=10)
                print(f"🔍 [DEBUG] AWS CLI version check: {test_result.returncode}")
                if test_result.returncode != 0:
                    return jsonify({
                        'success': False,
                        'error': f'AWS CLI không hoạt động đúng: {test_result.stderr}'
                    })
            except FileNotFoundError:
                return jsonify({
                    'success': False,
                    'error': 'AWS CLI chưa được cài đặt hoặc không có trong PATH. Vui lòng cài đặt AWS CLI từ https://aws.amazon.com/cli/ và thêm vào PATH environment variable, hoặc khởi động lại terminal/VS Code.'
                })
            except subprocess.TimeoutExpired:
                return jsonify({
                    'success': False,
                    'error': 'AWS CLI không phản hồi. Kiểm tra cài đặt AWS CLI.'
                })
        else:
            # AWS CLI được tìm thấy với đường dẫn cụ thể
            print(f"🔍 [DEBUG] Using AWS CLI from specific path: {aws_executable}")
            try:
                test_result = subprocess.run([aws_executable, '--version'], capture_output=True, text=True, timeout=10)
                if test_result.returncode != 0:
                    return jsonify({
                        'success': False,
                        'error': f'AWS CLI tại {aws_executable} không hoạt động: {test_result.stderr}'
                    })
            except Exception as e:
                return jsonify({
                    'success': False,
                    'error': f'Lỗi kiểm tra AWS CLI tại {aws_executable}: {str(e)}'
                })
        
        # Copy tất cả ảnh liên quan
        copied_files = []
        failed_files = []
        
        for file_info in related_files:
            file_filename = file_info['filename']
            
            # Tạo đường dẫn đích cho file này
            file_path_parts = []
            
            # Thêm folder_cha_slug nếu có và không rỗng
            if folder_cha_slug and folder_cha_slug.strip():
                file_path_parts.append(folder_cha_slug.strip())
                
            # Thêm folder_con_slug nếu có và không rỗng  
            if folder_con_slug and folder_con_slug.strip():
                file_path_parts.append(folder_con_slug.strip())
                
            # Luôn thêm filename
            if file_filename and file_filename.strip():
                file_path_parts.append(file_filename.strip())
            
            # Join và clean path
            file_r2_path = "/".join(file_path_parts)
            while "//" in file_r2_path:
                file_r2_path = file_r2_path.replace("//", "/")
            file_r2_path = file_r2_path.strip("/")
            
            print(f"🔍 [DEBUG] File r2_path cleaned: '{file_r2_path}'")
            
            # Tạo lệnh copy cho file này
            file_aws_cmd = [
                aws_executable, 's3api', 'copy-object',
                '--bucket', BUCKET,
                '--copy-source', f'{BUCKET}/{file_filename}',
                '--key', file_r2_path,
                '--endpoint-url', ENDPOINT,
                '--profile', AWS_PROFILE
            ]
            
            print(f"🔍 [DEBUG] Copying: {file_filename} → {file_r2_path}")
            
            try:
                file_result = subprocess.run(file_aws_cmd, capture_output=True, text=True, timeout=60)
                if file_result.returncode == 0:
                    copied_files.append(file_filename)
                    # Chỉ thêm vào updated_rows nếu file có row (từ data source)
                    if file_info.get('row') and file_info.get('source') != 'aws_s3':
                        updated_rows.append(file_info['row'])
                    print(f"🔍 [DEBUG] ✅ Successfully copied: {file_filename}")
                else:
                    failed_files.append(f"{file_filename}: {file_result.stderr}")
                    print(f"🔍 [DEBUG] ❌ Failed to copy: {file_filename} - {file_result.stderr}")
            except Exception as copy_error:
                failed_files.append(f"{file_filename}: {str(copy_error)}")
                print(f"🔍 [DEBUG] ❌ Exception copying: {file_filename} - {copy_error}")
        
        print(f"🔍 [DEBUG] Copy completed - Success: {len(copied_files)}, Failed: {len(failed_files)}")
        
        # Cập nhật data source cho các file đã copy thành công
        excel_warning = None
        if copied_files or failed_files:
            if source_type == 'sheets' and handler:
                print("🔍 [DEBUG] Updating Google Sheets...")
                try:
                    # Google Sheets CSV chỉ đọc được, không thể cập nhật trực tiếp
                    # Thay vào đó, cập nhật Excel file backup để lưu trạng thái
                    print("🔍 [DEBUG] Google Sheets CSV chỉ đọc được, cập nhật Excel backup file...")
                    
                    try:
                        # Import Excel config để lấy đường dẫn file backup
                        from config_sheets import EXCEL_PATH
                        print(f"🔍 [DEBUG] Using Excel backup path: {EXCEL_PATH}")
                    except ImportError:
                        from config import EXCEL_PATH
                        print(f"🔍 [DEBUG] Fallback to config.py Excel path: {EXCEL_PATH}")
                    
                    # Cập nhật Excel file backup với cùng logic như Excel
                    update_result = update_excel_safely(
                        related_files, updated_rows, failed_files, 
                        folder_cha_slug, folder_con_slug, copied_files
                    )
                    
                    if update_result == True:
                        excel_warning = f"✅ Copy thành công {len(copied_files)} file. Đã cập nhật Excel backup file. ⚠️ Lưu ý: Google Sheets CSV chỉ đọc được, trạng thái chỉ được lưu trong Excel backup."
                    else:
                        excel_warning = f"✅ Copy thành công {len(copied_files)} file. ⚠️ Cập nhật Excel backup thất bại: {update_result}. Google Sheets CSV chỉ đọc được."
                        
                except Exception as sheets_error:
                    print(f"🔍 [DEBUG] Google Sheets backup update error: {sheets_error}")
                    excel_warning = f"✅ Copy thành công {len(copied_files)} file. ❌ Lỗi cập nhật Excel backup: {str(sheets_error)}. Google Sheets CSV chỉ đọc được."
            else:
                print("🔍 [DEBUG] Updating Excel file...")
                update_result = update_excel_safely(
                    related_files, updated_rows, failed_files, 
                    folder_cha_slug, folder_con_slug, copied_files
                )
                if update_result != True:
                    excel_warning = update_result
        
        # Trả về kết quả
        if copied_files:
            folder_path = "/".join(path_parts[:-1]) + "/"  # Bỏ filename để lấy đường dẫn folder
            
            # Tạo URL R2 hoàn chỉnh cho ảnh chính
            from config import BUCKET
            main_r2_url = f"https://{BUCKET}/{r2_path}"
            
            # Phân loại file đã copy
            data_source_files = [f for f in copied_files if any(rf['filename'] == f and rf.get('source') != 'aws_s3' for rf in related_files)]
            s3_only_files = [f for f in copied_files if any(rf['filename'] == f and rf.get('source') == 'aws_s3' for rf in related_files)]
            
            result_message = {
                'success': True,
                'copied_count': len(copied_files),
                'data_source_files_count': len(data_source_files),
                'additional_s3_files_count': len(s3_only_files),
                'structure': folder_path,
                'copied_files': copied_files,
                'updated_rows': len(updated_rows),
                'excel_updated': f'Đã cập nhật Excel cho {len(updated_rows)} dòng. Copy thêm {len(s3_only_files)} ảnh resize từ S3',
                'r2_url': main_r2_url,  # Thêm URL R2 hoàn chỉnh
                'r2_path': r2_path,     # Thêm path R2 để debug
                'folder_info': {        # Thêm thông tin folder để debug
                    'folder_cha': folder_cha,
                    'folder_con': folder_con,
                    'folder_cha_slug': folder_cha_slug,
                    'folder_con_slug': folder_con_slug
                }
            }
            
            # Thêm cảnh báo Excel nếu có
            if 'excel_warning' in locals():
                result_message['excel_warning'] = excel_warning
                result_message['excel_updated'] = excel_warning
            
            if failed_files:
                result_message['failed_files'] = failed_files
                result_message['partial_success'] = True
                if 'excel_warning' not in locals():
                    result_message['excel_updated'] += f' và cột D (error) cho {len(failed_files)} file thất bại'
            
            return jsonify(result_message)
        else:
            # Tất cả file đều thất bại - cập nhật cột D với "error"
            try:
                for file_info in related_files:
                    # Bỏ qua file từ S3 (không có row trong Excel)
                    if file_info.get('row') and file_info.get('source') != 'aws_s3':
                        ws.cell(row=file_info['row'], column=4).value = "error"
                
                # Save với retry mechanism
                max_retries = 3
                for attempt in range(max_retries):
                    try:
                        wb.save(EXCEL_PATH)
                        print(f"🔍 [DEBUG] Updated all failed files with 'error' status (attempt {attempt + 1})")
                        break
                    except PermissionError as pe:
                        print(f"🔍 [DEBUG] PermissionError all failed attempt {attempt + 1}: {pe}")
                        if attempt < max_retries - 1:
                            import time
                            time.sleep(2)
                        else:
                            print(f"🔍 [DEBUG] Could not save Excel - file may be open: {pe}")
                    except Exception as save_error:
                        print(f"🔍 [DEBUG] Save error all failed attempt {attempt + 1}: {save_error}")
                        if attempt < max_retries - 1:
                            import time
                            time.sleep(1)
                        else:
                            print(f"🔍 [DEBUG] Final save error: {save_error}")
                            
            except Exception as e:
                print(f"🔍 [DEBUG] Error updating failed status: {e}")
            
            return jsonify({
                'success': False,
                'error': f'Không thể copy file nào. Lỗi: {"; ".join(failed_files)}',
                'excel_updated': f'Đã cập nhật cột D (error) cho {len(related_files)} file thất bại'
            })
        
    except Exception as e:
        print(f"🔍 [DEBUG] Error: {str(e)}")
        return jsonify({'success': False, 'error': str(e)})

@app.route('/run', methods=['POST'])
def run_script():
    """API endpoint để chạy script"""
    global script_status
    
    if script_status['running']:
        return jsonify({'success': False, 'error': 'Script đang chạy rồi'})
    
    try:
        # Lấy tùy chọn từ request
        options = None
        if request.is_json:
            options = request.get_json()
        
        # Tạo mô tả tùy chọn
        options_desc = []
        if options:
            if options.get('skipProcessed'): options_desc.append("Bỏ qua folder đã xử lý")
            if options.get('processBlanks'): options_desc.append("Xử lý folder trống")
            if options.get('showOnlyOriginals'): options_desc.append("Chỉ hiển thị ảnh gốc")
        
        options_text = ", ".join(options_desc) if options_desc else "Mặc định"
        
        # Chạy script trong thread riêng
        thread = threading.Thread(target=run_script_background, args=(options,))
        thread.start()
        return jsonify({
            'success': True, 
            'message': 'Script đã bắt đầu chạy',
            'options': options_text
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/status')
def get_status():
    """API endpoint để lấy trạng thái script"""
    return jsonify(script_status)

@app.route('/stop', methods=['POST'])
def stop_server():
    """API endpoint để tắt server"""
    shutdown = request.environ.get('werkzeug.server.shutdown')
    if shutdown is None:
        return jsonify({'error': 'Not running with the Werkzeug Server'})
    shutdown()
    return jsonify({'message': 'Server shutting down...'})

@app.route('/sync-botble', methods=['POST'])
def sync_botble():
    """API endpoint để đồng bộ dữ liệu sang Botble CMS"""
    try:
        print("🔄 [DEBUG] Starting Botble sync...")
        data = request.get_json()
        folder = data.get('folder', '').strip()
        image = data.get('image')
        r2_url_from_client = data.get('r2_url', '')
        r2_path_from_client = data.get('r2_path', '')
        copy_result = data.get('copy_result', {})
        
        print(f"🔄 [DEBUG] === BOTBLE SYNC DEBUG ===")
        print(f"🔄 [DEBUG] Folder: {folder}")
        print(f"🔄 [DEBUG] Image filename: {image['filename']}")
        print(f"🔄 [DEBUG] R2 URL from client: {r2_url_from_client}")
        print(f"🔄 [DEBUG] R2 path from client: {r2_path_from_client}")
        print(f"🔄 [DEBUG] Copy result keys: {list(copy_result.keys()) if copy_result else 'None'}")
        print(f"🔄 [DEBUG] Image data keys: {list(image.keys())}")
        print(f"🔄 [DEBUG] === END DEBUG ===")
        
        # Lấy thông tin từ image data
        filename = image['filename']
        folder_cha = image.get('folder_cha', '').strip()
        folder_con = image.get('folder_con', '').strip()
        
        print(f"🔄 [DEBUG] Folder cha từ image: '{folder_cha}'")
        print(f"🔄 [DEBUG] Folder con từ image: '{folder_con}'")
        
        # Tạo slug cho URL path
        def create_slug(text):
            if not text:
                return ""
            import re
            
            # Bản đồ ký tự tiếng Việt
            vietnamese_map = {
                'à': 'a', 'á': 'a', 'ả': 'a', 'ã': 'a', 'ạ': 'a',
                'ă': 'a', 'ằ': 'a', 'ắ': 'a', 'ẳ': 'a', 'ẵ': 'a', 'ặ': 'a',
                'â': 'a', 'ầ': 'a', 'ấ': 'a', 'ẩ': 'a', 'ẫ': 'a', 'ậ': 'a',
                'è': 'e', 'é': 'e', 'ẻ': 'e', 'ẽ': 'e', 'ẹ': 'e',
                'ê': 'e', 'ề': 'e', 'ế': 'e', 'ể': 'e', 'ễ': 'e', 'ệ': 'e',
                'ì': 'i', 'í': 'i', 'ỉ': 'i', 'ĩ': 'i', 'ị': 'i',
                'ò': 'o', 'ó': 'o', 'ỏ': 'o', 'õ': 'o', 'ọ': 'o',
                'ô': 'o', 'ồ': 'o', 'ố': 'o', 'ổ': 'o', 'ỗ': 'o', 'ộ': 'o',
                'ơ': 'o', 'ờ': 'o', 'ớ': 'o', 'ở': 'o', 'ỡ': 'o', 'ợ': 'o',
                'ù': 'u', 'ú': 'u', 'ủ': 'u', 'ũ': 'u', 'ụ': 'u',
                'ư': 'u', 'ừ': 'u', 'ứ': 'u', 'ử': 'u', 'ữ': 'u', 'ự': 'u',
                'ỳ': 'y', 'ý': 'y', 'ỷ': 'y', 'ỹ': 'y', 'ỵ': 'y',
                'đ': 'd',
                'À': 'A', 'Á': 'A', 'Ả': 'A', 'Ã': 'A', 'Ạ': 'A',
                'Ă': 'A', 'Ằ': 'A', 'Ắ': 'A', 'Ẳ': 'A', 'Ẵ': 'A', 'Ặ': 'A',
                'Â': 'A', 'Ầ': 'A', 'Ấ': 'A', 'Ẩ': 'A', 'Ẫ': 'A', 'Ậ': 'A',
                'È': 'E', 'É': 'E', 'Ẻ': 'E', 'Ẽ': 'E', 'Ẹ': 'E',
                'Ê': 'E', 'Ề': 'E', 'Ế': 'E', 'Ể': 'E', 'Ễ': 'E', 'Ệ': 'E',
                'Ì': 'I', 'Í': 'I', 'Ỉ': 'I', 'Ĩ': 'I', 'Ị': 'I',
                'Ò': 'O', 'Ó': 'O', 'Ỏ': 'O', 'Õ': 'O', 'Ọ': 'O',
                'Ô': 'O', 'Ồ': 'O', 'Ố': 'O', 'Ổ': 'O', 'Ỗ': 'O', 'Ộ': 'O',
                'Ơ': 'O', 'Ờ': 'O', 'Ớ': 'O', 'Ở': 'O', 'Ỡ': 'O', 'Ợ': 'O',
                'Ù': 'U', 'Ú': 'U', 'Ủ': 'U', 'Ũ': 'U', 'Ụ': 'U',
                'Ư': 'U', 'Ừ': 'U', 'Ứ': 'U', 'Ử': 'U', 'Ữ': 'U', 'Ự': 'U',
                'Ỳ': 'Y', 'Ý': 'Y', 'Ỷ': 'Y', 'Ỹ': 'Y', 'Ỵ': 'Y',
                'Đ': 'D'
            }
            
            # Thay thế ký tự tiếng Việt
            for vn_char, en_char in vietnamese_map.items():
                text = text.replace(vn_char, en_char)
            
            # Chuyển thành chữ thường
            text = text.lower()
            
            # Thay thế các ký tự đặc biệt và khoảng trắng bằng dấu gạch ngang
            text = re.sub(r'[^a-zA-Z0-9]+', '-', text)
            
            # Loại bỏ dấu gạch ngang ở đầu và cuối
            text = text.strip('-')
            
            # Loại bỏ dấu gạch ngang kép
            while '--' in text:
                text = text.replace('--', '-')
            
            return text
        
        folder_cha_slug = create_slug(folder_cha) if folder_cha else ""
        folder_con_slug = create_slug(folder_con) if folder_con else ""
        
        # Lấy path từ client hoặc tự tạo
        if r2_path_from_client:
            # Sử dụng path từ kết quả copy (đã có products/ prefix)
            final_path = r2_path_from_client
            print(f"🔄 [DEBUG] Using R2 path from client: {final_path}")
        else:
            # Fallback: tự tạo path (cho trường hợp client không gửi)
            path_parts = []
            if folder_cha_slug:
                path_parts.append(folder_cha_slug)
            if folder_con_slug:
                path_parts.append(folder_con_slug)
            path_parts.append(filename)
            
            new_path = "/".join(path_parts)
            final_path = f"products/{new_path}"
            print(f"🔄 [DEBUG] Created fallback path: {final_path}")
        
        # Xác định folder name để gửi cho Botble API
        # Nếu là folder trống → dùng folder cha
        # Ngược lại → dùng folder con như bình thường
        botble_folder_name = folder.strip() if folder else ""
        if folder == "Trống":
            # Với folder trống, sử dụng tên folder cha
            botble_folder_name = folder_cha.strip() if folder_cha else "Trống"
            print(f"🔄 [DEBUG] Empty folder detected - using folder_cha as botble_folder_name: '{botble_folder_name}'")
        else:
            print(f"🔄 [DEBUG] Normal folder - using folder_con as botble_folder_name: '{botble_folder_name}'")
        
        # Chuẩn bị dữ liệu cho Botble API
        botble_data = {
            'original_filename': filename,
            'new_path': final_path,
            'folder': botble_folder_name  # Sử dụng botble_folder_name thay vì folder
        }
        
        print(f"🔄 [DEBUG] Botble payload: {botble_data}")
        
        # Gọi API Botble
        import requests
        botble_url = "https://web.ozovn.com/api/v1/move-file"
        
        # Chuẩn bị form data (như curl command)
        form_data = {
            'original_filename': filename,
            'new_path': final_path,  # Sử dụng final_path thay vì thêm products/ nữa
            'folder': botble_folder_name  # Sử dụng botble_folder_name thay vì folder
        }
        
        headers = {
            'Accept': 'application/json'
        }
        
        print(f"🔄 [DEBUG] Calling Botble API: {botble_url}")
        print(f"🔄 [DEBUG] Form data: {form_data}")
        
        # Gửi request tới Botble
        response = requests.post(
            botble_url,
            data=form_data,
            headers=headers,
            timeout=30
        )
        
        print(f"🔄 [DEBUG] Botble response status: {response.status_code}")
        print(f"🔄 [DEBUG] Botble response text: {response.text}")
        
        if response.status_code == 200:
            botble_result = response.json()
            
            # Tạo URL R2 để so sánh
            from config import BUCKET
            
            # Sử dụng final_path để tạo URL so sánh
            # Loại bỏ products/ prefix nếu có để tạo URL đúng
            path_for_url = final_path
            if path_for_url.startswith('products/'):
                path_for_url = path_for_url[9:]  # Bỏ "products/" 
            
            r2_url = f"https://{BUCKET}/{path_for_url}"
            
            print(f"🔄 [DEBUG] R2 URL for comparison: {r2_url}")
            print(f"🔄 [DEBUG] Final path used: {final_path}")
            
            botble_url_result = botble_result.get('data', {}).get('url_file', '')
            
            # So sánh URL
            url_match = False
            comparison_reason = ""
            
            if botble_url_result:
                # Chuẩn hóa URL để so sánh
                r2_normalized = r2_url.replace("//", "/").replace("http:/", "http://").replace("https:/", "https://")
                botble_normalized = botble_url_result.replace("//", "/").replace("http:/", "http://").replace("https:/", "https://")
                
                if r2_normalized == botble_normalized:
                    url_match = True
                    comparison_reason = "URL khớp hoàn toàn"
                elif final_path in botble_url_result or path_for_url in botble_url_result:
                    url_match = True
                    comparison_reason = "Path khớp, có thể khác domain"
                else:
                    comparison_reason = f"URL khác nhau: R2 có '{path_for_url}' vs Botble có '{botble_url_result}'"
            else:
                comparison_reason = "Botble không trả về URL"
            
            return jsonify({
                'success': True,
                'message': botble_result.get('message', 'Đồng bộ thành công'),
                'data': botble_result.get('data', {}),
                'comparison': {
                    'match': url_match,
                    'r2_url': r2_url,
                    'botble_url': botble_url_result,
                    'reason': comparison_reason
                }
            })
        else:
            return jsonify({
                'success': False,
                'error': f'Lỗi Botble API: HTTP {response.status_code} - {response.text}'
            })
        
    except requests.exceptions.Timeout:
        return jsonify({
            'success': False,
            'error': 'Timeout khi gọi Botble API (30s). Kiểm tra kết nối mạng.'
        })
    except requests.exceptions.ConnectionError:
        return jsonify({
            'success': False,
            'error': 'Không thể kết nối tới Botble API. Kiểm tra URL và network.'
        })
    except Exception as e:
        print(f"🔄 [DEBUG] Sync error: {str(e)}")
        return jsonify({
            'success': False,
            'error': f'Lỗi đồng bộ: {str(e)}'
        })

@app.route('/check-original-files', methods=['POST'])
def check_original_files():
    """API endpoint để kiểm tra ảnh gốc còn lại trên R2 trước khi xóa"""
    try:
        print("🗑️ [DEBUG] Checking original files for deletion...")
        data = request.get_json()
        image = data.get('image')
        copy_result = data.get('copy_result', {})
        
        if not image:
            return jsonify({'success': False, 'error': 'Thiếu thông tin ảnh'})
        
        filename = image['filename']
        base_name = os.path.splitext(filename)[0]
        
        print(f"🗑️ [DEBUG] Checking original files for: {filename} (base: {base_name})")
        
        # Import config
        try:
            from config_sheets import BUCKET, ENDPOINT, AWS_PROFILE
        except ImportError:
            from config import BUCKET, ENDPOINT, AWS_PROFILE
        
        # Tìm AWS CLI executable (như trong copy_image)
        aws_executable = 'aws'
        possible_paths = [
            'aws',
            r'C:\Program Files\Amazon\AWSCLIV2\aws.exe',
            r'C:\Program Files (x86)\Amazon\AWSCLIV2\aws.exe',
            r'C:\Users\%USERNAME%\AppData\Local\Programs\Amazon\AWSCLIV2\aws.exe',
            r'%USERPROFILE%\AppData\Local\Programs\Amazon\AWSCLIV2\aws.exe'
        ]
        
        for path in possible_paths:
            expanded_path = os.path.expanduser(os.path.expandvars(path))
            if path == 'aws':
                try:
                    subprocess.run(['aws', '--version'], capture_output=True, text=True, timeout=5)
                    aws_executable = 'aws'
                    break
                except:
                    continue
            else:
                if os.path.exists(expanded_path):
                    aws_executable = expanded_path
                    break
        
        print(f"🗑️ [DEBUG] Using AWS executable: {aws_executable}")
        
        # Tìm tất cả file gốc (chưa được move) có cùng base_name
        search_cmd = [
            aws_executable, 's3api', 'list-objects-v2',
            '--bucket', BUCKET,
            '--prefix', base_name,
            '--endpoint-url', ENDPOINT,
            '--profile', AWS_PROFILE,
            '--query', 'Contents[].Key',
            '--output', 'text'
        ]
        
        print(f"🗑️ [DEBUG] Search command: {' '.join(search_cmd)}")
        
        try:
            search_result = subprocess.run(search_cmd, capture_output=True, text=True, timeout=30)
            
            if search_result.returncode != 0:
                return jsonify({
                    'success': False,
                    'error': f'Lỗi tìm kiếm file: {search_result.stderr}'
                })
            
            found_files = search_result.stdout.strip()
            original_files = []
            
            if found_files:
                s3_files = found_files.split('\t') if '\t' in found_files else [found_files]
                
                for s3_file in s3_files:
                    s3_file = s3_file.strip()
                    if not s3_file:
                        continue
                    
                    s3_filename = os.path.basename(s3_file)
                    s3_base = os.path.splitext(s3_filename)[0]
                    
                    # Chỉ lấy file ở root (chưa được move vào folder)
                    # Loại bỏ file đã được move (có đường dẫn chứa /)
                    if '/' not in s3_file and (s3_base == base_name or 
                        s3_base.startswith(base_name + '-') or 
                        s3_base.startswith(base_name + '_')):
                        
                        original_files.append({
                            'filename': s3_filename,
                            'path': s3_file,
                            'url': f"https://{BUCKET}/{s3_file}",
                            'size_kb': 'Unknown'  # Có thể thêm size nếu cần
                        })
                        print(f"🗑️ [DEBUG] Found original file: {s3_filename}")
            
            print(f"🗑️ [DEBUG] Total original files found: {len(original_files)}")
            
            return jsonify({
                'success': True,
                'original_files': original_files,
                'base_name': base_name,
                'total_count': len(original_files)
            })
            
        except subprocess.TimeoutExpired:
            return jsonify({
                'success': False,
                'error': 'Timeout khi tìm kiếm file (30s)'
            })
        except Exception as e:
            return jsonify({
                'success': False,
                'error': f'Lỗi không mong đợi: {str(e)}'
            })
        
    except Exception as e:
        print(f"🗑️ [DEBUG] Error: {str(e)}")
        return jsonify({'success': False, 'error': str(e)})

@app.route('/delete-original-files', methods=['POST'])
def delete_original_files():
    """API endpoint để xóa ảnh gốc đã được xác nhận"""
    try:
        print("🗑️ [DEBUG] Starting deletion of original files...")
        data = request.get_json()
        files_to_delete = data.get('files_to_delete', [])
        
        if not files_to_delete:
            return jsonify({'success': False, 'error': 'Không có file nào để xóa'})
        
        print(f"🗑️ [DEBUG] Files to delete: {len(files_to_delete)}")
        
        # Import config
        try:
            from config_sheets import BUCKET, ENDPOINT, AWS_PROFILE
        except ImportError:
            from config import BUCKET, ENDPOINT, AWS_PROFILE
        
        # Tìm AWS CLI executable
        aws_executable = 'aws'
        possible_paths = [
            'aws',
            r'C:\Program Files\Amazon\AWSCLIV2\aws.exe',
            r'C:\Program Files (x86)\Amazon\AWSCLIV2\aws.exe',
            r'C:\Users\%USERNAME%\AppData\Local\Programs\Amazon\AWSCLIV2\aws.exe',
            r'%USERPROFILE%\AppData\Local\Programs\Amazon\AWSCLIV2\aws.exe'
        ]
        
        for path in possible_paths:
            expanded_path = os.path.expanduser(os.path.expandvars(path))
            if path == 'aws':
                try:
                    subprocess.run(['aws', '--version'], capture_output=True, text=True, timeout=5)
                    aws_executable = 'aws'
                    break
                except:
                    continue
            else:
                if os.path.exists(expanded_path):
                    aws_executable = expanded_path
                    break
        
        # Xóa từng file
        deleted_files = []
        failed_files = []
        
        for file_info in files_to_delete:
            file_path = file_info.get('path', '')
            filename = file_info.get('filename', '')
            
            if not file_path:
                failed_files.append(f"{filename}: Thiếu đường dẫn file")
                continue
            
            # Tạo lệnh xóa
            delete_cmd = [
                aws_executable, 's3api', 'delete-object',
                '--bucket', BUCKET,
                '--key', file_path,
                '--endpoint-url', ENDPOINT,
                '--profile', AWS_PROFILE
            ]
            
            print(f"🗑️ [DEBUG] Deleting: {file_path}")
            
            try:
                delete_result = subprocess.run(delete_cmd, capture_output=True, text=True, timeout=30)
                
                if delete_result.returncode == 0:
                    deleted_files.append(filename)
                    print(f"🗑️ [DEBUG] ✅ Successfully deleted: {filename}")
                else:
                    failed_files.append(f"{filename}: {delete_result.stderr}")
                    print(f"🗑️ [DEBUG] ❌ Failed to delete: {filename} - {delete_result.stderr}")
                    
            except subprocess.TimeoutExpired:
                failed_files.append(f"{filename}: Timeout khi xóa")
                print(f"🗑️ [DEBUG] ❌ Timeout deleting: {filename}")
            except Exception as e:
                failed_files.append(f"{filename}: {str(e)}")
                print(f"🗑️ [DEBUG] ❌ Exception deleting: {filename} - {e}")
        
        print(f"🗑️ [DEBUG] Deletion completed - Success: {len(deleted_files)}, Failed: {len(failed_files)}")
        
        # Trả về kết quả
        if deleted_files:
            result = {
                'success': True,
                'deleted_count': len(deleted_files),
                'deleted_files': deleted_files,
                'message': f'Đã xóa thành công {len(deleted_files)} file gốc'
            }
            
            if failed_files:
                result['failed_files'] = failed_files
                result['partial_success'] = True
                result['message'] += f', {len(failed_files)} file thất bại'
            
            return jsonify(result)
        else:
            return jsonify({
                'success': False,
                'error': f'Không thể xóa file nào. Lỗi: {"; ".join(failed_files)}',
                'failed_files': failed_files
            })
        
    except Exception as e:
        print(f"🗑️ [DEBUG] Error: {str(e)}")
        return jsonify({'success': False, 'error': str(e)})

if __name__ == '__main__':
    local_ip = get_local_ip()
    port = 5000
    
    print("=" * 60)
    print("🌐 SCRIPT ĐỒNG BỘ ẢNH - WEB SERVER")
    print("=" * 60)
    print(f"📡 Server đang chạy tại:")
    print(f"   Local:   http://127.0.0.1:{port}")
    print(f"   Network: http://{local_ip}:{port}")
    print()
    print("📋 Các máy khác có thể truy cập bằng:")
    print(f"   🌐 Web:  http://{local_ip}:{port}")
    print(f"   💻 CMD:  curl -X POST http://{local_ip}:{port}/run")
    print()
    print("⏹️  Nhấn Ctrl+C để dừng server")
    print("=" * 60)
    
    # Chạy Flask server
    app.run(host='0.0.0.0', port=port, debug=False)
