"""
Script kiểm tra cấu hình trước khi chạy main.py
"""
import os
import sys
from rich.console import Console

console = Console()

def check_config():
    """Kiểm tra file config.py"""
    try:
        from config import BUCKET, ENDPOINT, EXCEL_PATH, AWS_PROFILE, WORKING_DIR
        console.print("[bold green]✅ File config.py OK[/bold green]")
        
        console.print(f"[cyan]Bucket:[/cyan] {BUCKET}")
        console.print(f"[cyan]Endpoint:[/cyan] {ENDPOINT}")
        console.print(f"[cyan]Excel Path:[/cyan] {EXCEL_PATH}")
        console.print(f"[cyan]AWS Profile:[/cyan] {AWS_PROFILE}")
        console.print(f"[cyan]Working Dir:[/cyan] {WORKING_DIR}")
        
        return True
    except ImportError as e:
        console.print(f"[bold red]❌ Lỗi import config: {e}[/bold red]")
        return False
    except Exception as e:
        console.print(f"[bold red]❌ Lỗi config: {e}[/bold red]")
        return False

def check_excel():
    """Kiểm tra file Excel"""
    try:
        from config import EXCEL_PATH
        if os.path.exists(EXCEL_PATH):
            console.print(f"[bold green]✅ File Excel tồn tại: {EXCEL_PATH}[/bold green]")
            return True
        else:
            console.print(f"[bold red]❌ File Excel không tồn tại: {EXCEL_PATH}[/bold red]")
            return False
    except:
        return False

def check_packages():
    """Kiểm tra Python packages"""
    packages = ['openpyxl', 'rich', 'questionary', 'flask']
    all_ok = True
    
    for package in packages:
        try:
            __import__(package)
            console.print(f"[bold green]✅ {package}[/bold green]")
        except ImportError:
            console.print(f"[bold red]❌ {package} chưa cài[/bold red]")
            all_ok = False
    
    return all_ok

def check_aws_cli():
    """Kiểm tra AWS CLI"""
    try:
        result = os.system("aws --version >nul 2>&1")
        if result == 0:
            console.print("[bold green]✅ AWS CLI đã cài[/bold green]")
            
            # Kiểm tra profile r2
            from config import AWS_PROFILE
            result = os.system(f"aws configure list --profile {AWS_PROFILE} >nul 2>&1")
            if result == 0:
                console.print(f"[bold green]✅ AWS Profile '{AWS_PROFILE}' đã cấu hình[/bold green]")
                return True
            else:
                console.print(f"[bold red]❌ AWS Profile '{AWS_PROFILE}' chưa cấu hình[/bold red]")
                console.print(f"[yellow]Chạy: aws configure --profile {AWS_PROFILE}[/yellow]")
                return False
        else:
            console.print("[bold red]❌ AWS CLI chưa cài[/bold red]")
            return False
    except:
        console.print("[bold red]❌ Lỗi kiểm tra AWS CLI[/bold red]")
        return False

def main():
    console.print("[bold blue]🔍 KIỂM TRA CẤU HÌNH SCRIPT[/bold blue]")
    console.print("=" * 50)
    
    checks = [
        ("Config file", check_config),
        ("Excel file", check_excel), 
        ("Python packages", check_packages),
        ("AWS CLI", check_aws_cli)
    ]
    
    all_passed = True
    for name, check_func in checks:
        console.print(f"\n[bold yellow]Kiểm tra {name}:[/bold yellow]")
        if not check_func():
            all_passed = False
    
    console.print("\n" + "=" * 50)
    if all_passed:
        console.print("[bold green]🎉 TẤT CẢ ĐỀU OK! Có thể chạy main.py[/bold green]")
    else:
        console.print("[bold red]❌ CÓ LỖI! Hãy sửa trước khi chạy main.py[/bold red]")
        console.print("[yellow]Xem README.md để biết cách sửa[/yellow]")

if __name__ == "__main__":
    main()
