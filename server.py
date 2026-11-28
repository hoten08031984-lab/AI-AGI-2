import http.server
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
import socketserver
import os
import time
import json
import sys
import threading
import unicodedata
import logging
import subprocess
import openpyxl
import shutil

# Đảm bảo pythonw không bị crash khi ghi vào stdout/stderr rỗng
class NullWriter:
    def write(self, s): pass
    def flush(self): pass

if sys.stdout is None:
    sys.stdout = NullWriter()
if sys.stderr is None:
    sys.stderr = NullWriter()

# --- Logging: ghi ra cả console và file để debug khi chạy pythonw ---
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_PATH = os.path.join(BASE_DIR, 'server.log')

handlers = [logging.FileHandler(LOG_PATH, encoding='utf-8', mode='a')]
if not isinstance(sys.stdout, NullWriter):
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    handlers.append(logging.StreamHandler(sys.stdout))

logging.basicConfig(
    level=logging.INFO,
    format='[%(asctime)s] %(message)s',
    datefmt='%H:%M:%S',
    handlers=handlers
)
log = logging.getLogger('dashboard')

def clean_str(val):
    if val is None:
        return ''
    s = str(val).strip()
    return unicodedata.normalize('NFC', s)

def normalize_loai_cp(val):
    s = clean_str(val)
    if not s or s.lower() == 'none':
        return 'Chưa phân loại'
    s_lower = s.lower()
    # Unify all typos & accent variants of Hành chính phí
    if 'hành' in s_lower or 'hanh' in s_lower or 'hà' in s_lower and 'chí' in s_lower or 'hà' in s_lower and 'chi' in s_lower:
        if 'chí' in s_lower or 'chi' in s_lower:
            return 'Hành chính phí'
    if 'công tác' in s_lower or 'cong tac' in s_lower or 'cô' in s_lower and 'tá' in s_lower:
        return 'Công tác phí'
    if 'bảo trì' in s_lower or 'bao tri' in s_lower:
        return 'Phí bảo trì'
    return s

def format_so_hd(val):
    s = clean_str(val)
    if not s:
        return ''
    if s.endswith('.0'):
        return s[:-2]
    try:
        f = float(s)
        if f.is_integer():
            return str(int(f))
    except:
        pass
    return s

def format_ngay_hd(val):
    s = clean_str(val)[:10]
    if not s or s.lower() == 'none':
        return ''
    import re
    m_iso = re.match(r'^(\d{4})[-/](\d{1,2})[-/](\d{1,2})', s)
    if m_iso:
        return f"{m_iso.group(3).zfill(2)}-{m_iso.group(2).zfill(2)}-{m_iso.group(1)}"
    m_mdy = re.match(r'^(\d{1,2})[-/](\d{1,2})[-/](\d{4})', s)
    if m_mdy:
        p1, p2, yyyy = int(m_mdy.group(1)), int(m_mdy.group(2)), m_mdy.group(3)
        if p1 > 12:
            dd, mm = str(p1).zfill(2), str(p2).zfill(2)
        elif p2 > 12:
            mm, dd = str(p1).zfill(2), str(p2).zfill(2)
        else:
            mm, dd = str(p1).zfill(2), str(p2).zfill(2)
        return f"{dd}-{mm}-{yyyy}"
    return s



PORT = 8080
DIRECTORY = BASE_DIR
EXCEL_FILENAME = "THEO DOI HOP DONG-2_Optimized.xlsx"
EXCEL_PATH = os.path.join(BASE_DIR, EXCEL_FILENAME)
JS_DATA_PATH = os.path.join(BASE_DIR, "dashboard_data.js")

def find_source_excel():
    """Tìm đường dẫn file Excel trên OneDrive ở các vị trí phổ biến."""
    candidates = [
        r"D:\OneDrive - SABECO\Công Việc\0 -THANH TOÁN THÁNG HD\THEO DOI HOP DONG-2_Optimized.xlsx",
        os.path.join(os.environ.get('OneDriveCommercial', ''), r"Công Việc\0 -THANH TOÁN THÁNG HD\THEO DOI HOP DONG-2_Optimized.xlsx"),
        os.path.join(os.environ.get('OneDrive', ''), r"Công Việc\0 -THANH TOÁN THÁNG HD\THEO DOI HOP DONG-2_Optimized.xlsx"),
        os.path.join(os.environ.get('USERPROFILE', ''), r"OneDrive - SABECO\Công Việc\0 -THANH TOÁN THÁNG HD\THEO DOI HOP DONG-2_Optimized.xlsx"),
        os.path.join(os.environ.get('USERPROFILE', ''), r"OneDrive\Công Việc\0 -THANH TOÁN THÁNG HD\THEO DOI HOP DONG-2_Optimized.xlsx"),
    ]
    for p in candidates:
        if p and os.path.exists(p):
            return p
    return None

SOURCE_EXCEL_PATH = find_source_excel() or r"D:\OneDrive - SABECO\Công Việc\0 -THANH TOÁN THÁNG HD\THEO DOI HOP DONG-2_Optimized.xlsx"

last_mtime = 0
last_check_time = 0
extract_lock = threading.Lock()

def sync_from_source_excel(force=False):
    """Tự động đồng bộ và chép đè file Excel từ đường dẫn OneDrive nếu tồn tại."""
    src = find_source_excel()
    if not src or not os.path.exists(src):
        log.warning(f"Không tìm thấy file nguồn OneDrive.")
        return False
    try:
        mtime_src = os.path.getmtime(src)
        mtime_dst = os.path.getmtime(EXCEL_PATH) if os.path.exists(EXCEL_PATH) else 0

        if force or mtime_src > mtime_dst or not os.path.exists(EXCEL_PATH):
            tmp_path = EXCEL_PATH + ".tmp"
            copied = False

            # Try shutil.copy2 first
            try:
                shutil.copy2(src, tmp_path)
                copied = True
            except Exception:
                pass

            # Fallback to binary stream
            if not copied:
                try:
                    with open(src, 'rb') as f_src:
                        data = f_src.read()
                    with open(tmp_path, 'wb') as f_dst:
                        f_dst.write(data)
                    copied = True
                except Exception as e_bin:
                    log.warning(f"Không thể đọc file từ OneDrive: {e_bin}")

            if os.path.exists(tmp_path) and os.path.getsize(tmp_path) > 10000:
                if os.path.exists(EXCEL_PATH):
                    try: os.remove(EXCEL_PATH)
                    except: pass
                os.replace(tmp_path, EXCEL_PATH)
                log.info(f"Đã đồng bộ chép đè file Excel mới nhất từ OneDrive:\n  -> {src}")
                return True
            elif os.path.exists(tmp_path):
                os.remove(tmp_path)
    except Exception as e:
        log.warning(f"Lỗi khi chép đè file Excel từ OneDrive: {e}")
    return False

def _com_retry(fn, retries=30, delay=0.5):
    """Gọi thao tác COM kèm retry để tránh lỗi Call was rejected by callee khi Excel giải mã DRM."""
    for i in range(retries):
        try:
            return fn()
        except Exception:
            if i == retries - 1:
                raise
            time.sleep(delay)

def _find_target_sheet_name(sheet_names):
    """Tìm tên sheet chi phí ưu tiên: DATA CHI -> CHI -> chứa CHI."""
    normalized = [(name, clean_str(name).upper()) for name in sheet_names]
    for preferred in ('DATA CHI', 'CHI'):
        for orig, norm in normalized:
            if norm == preferred:
                return orig
    for orig, norm in normalized:
        if 'CHI' in norm:
            return orig
    return None

def read_excel_via_powershell(abs_path):
    """Đọc dữ liệu Excel qua PowerShell COM Bridge (hỗ trợ 100% file mã hóa DRM / Sensitivity Label)."""
    import subprocess
    
    full_path = os.path.abspath(abs_path).replace("'", "''")
    json_out = os.path.join(BASE_DIR, "_temp_extracted_data.json").replace("'", "''")
    ps_script = f"""
$ErrorActionPreference = 'Stop'
$excel = $null
$wb = $null
try {{
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.AutomationSecurity = 1
    $wb = $excel.Workbooks.Open('{full_path}', 0, $true)
    $ws = $null
    for ($retry = 0; $retry -lt 30; $retry++) {{
        try {{
            $sheets = $wb.Sheets
            $count = $sheets.Count
            $names = @()
            for ($i = 1; $i -le $count; $i++) {{
                $names += $sheets.Item($i).Name
            }}
            foreach ($pref in @('DATA CHI', 'CHI')) {{
                foreach ($n in $names) {{
                    if ($n.Trim().ToUpper() -eq $pref) {{
                        $ws = $sheets.Item($n)
                        break
                    }}
                }}
                if ($ws) {{ break }}
            }}
            if (-not $ws) {{
                foreach ($n in $names) {{
                    if ($n.Trim().ToUpper().Contains('CHI')) {{
                        $ws = $sheets.Item($n)
                        break
                    }}
                }}
            }}
            if ($ws) {{ break }}
            Start-Sleep -Milliseconds 500
        }} catch {{
            Start-Sleep -Milliseconds 500
        }}
    }}
    if (-not $ws) {{
        throw 'Khong tim thay sheet DATA CHI hoac CHI trong workbook.'
    }}
    $usedRange = $ws.UsedRange
    $data = $usedRange.Value2
    $maxR = $data.GetLength(0)
    $maxC = $data.GetLength(1)
    $list = [System.Collections.Generic.List[object]]::new($maxR)
    for ($r = 1; $r -le $maxR; $r++) {{
        $row = [System.Collections.Generic.List[object]]::new($maxC)
        for ($c = 1; $c -le $maxC; $c++) {{
            $cellVal = $data.GetValue($r, $c)
            [void]$row.Add($cellVal)
        }}
        [void]$list.Add($row)
    }}
    $payload = @{{
        sheet = $ws.Name
        rows = $list
    }}
    $json = $payload | ConvertTo-Json -Depth 5 -Compress
    [System.IO.File]::WriteAllText('{json_out}', $json, [System.Text.Encoding]::UTF8)
}} finally {{
    if ($wb) {{ try {{ $wb.Close($false) }} catch {{}} }}
    if ($excel) {{
        try {{ $excel.Quit() }} catch {{}}
        try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }} catch {{}}
    }}
}}
"""
    try:
        cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=45)
        if os.path.exists(json_out):
            with open(json_out, 'r', encoding='utf-8-sig') as f:
                data_obj = json.load(f)
            try: os.remove(json_out)
            except: pass
            if isinstance(data_obj, dict):
                vals = data_obj.get('rows')
                sheet_name = data_obj.get('sheet') or 'DATA CHI'
            else:
                vals = data_obj
                sheet_name = 'DATA CHI'
            if vals and len(vals) > 0:
                log.info(f"  -> Đọc thành công qua PowerShell COM Bridge (Sheet '{sheet_name}', {len(vals)} dòng).")
                return vals, sheet_name
        if proc.stderr:
            log.warning(f"  -> PowerShell COM Bridge cảnh báo: {proc.stderr.strip()}")
    except Exception as e_ps:
        log.warning(f"  -> PowerShell COM Bridge gặp lỗi: {e_ps}")
        if os.path.exists(json_out):
            try: os.remove(json_out)
            except: pass
    return None, None

last_sync_info = {}
last_extract_error = ""

def extract_excel_data(force=False, skip_sync=False):
    global last_mtime, last_check_time, last_sync_info, last_extract_error
    
    now = time.time()
    if not force and now - last_check_time < 2:
        return False

    if force:
        acquired = extract_lock.acquire(timeout=45)
        if not acquired:
            last_extract_error = "Quá thời gian chờ khóa trích xuất dữ liệu."
            log.warning(last_extract_error)
            return False
        if time.time() - last_check_time < 5 and os.path.exists(JS_DATA_PATH) and not skip_sync:
            extract_lock.release()
            return True
    else:
        if not extract_lock.acquire(blocking=False):
            return False
        
    try:
        last_check_time = time.time()
        last_extract_error = ""
        if not skip_sync:
            sync_from_source_excel(force=force)

        if not os.path.exists(EXCEL_PATH):
            last_extract_error = f"Không tìm thấy file Excel tại: {EXCEL_PATH}"
            print(f"File Excel not found: {EXCEL_PATH}")
            return False
        
        current_mtime = os.path.getmtime(EXCEL_PATH)
        if not force and current_mtime <= last_mtime:
            return False  # No change

        log.info(f"Phát hiện kiểm tra Excel (Force={force})! Đang đọc và cập nhật dữ liệu...")
        
        vals = None
        detected_sheet = 'DATA CHI'
        abs_src = os.path.abspath(EXCEL_PATH)

        # 1. Strategy 1: openpyxl (nhanh, chuẩn cho file .xlsx thông thường)
        try:
            wb_ox = openpyxl.load_workbook(abs_src, data_only=True)
            target_sheet = _find_target_sheet_name(wb_ox.sheetnames)
            if target_sheet:
                ws_ox = wb_ox[target_sheet]
                vals = [list(row) for row in ws_ox.iter_rows(values_only=True)]
                detected_sheet = target_sheet
                log.info(f"  -> Đọc thành công bằng openpyxl (Sheet '{target_sheet}').")
            else:
                log.warning(f"  -> openpyxl không tìm thấy sheet CHI/DATA CHI trong {wb_ox.sheetnames}")
            wb_ox.close()
        except Exception as e_ox:
            log.info(f"  -> openpyxl không đọc được ({e_ox}), chuyển sang PowerShell COM Bridge...")

        # 2. Strategy 2: PowerShell COM Bridge (tương thích 100% DRM / Sensitivity Label của SABECO)
        if not vals:
            vals, ps_sheet = read_excel_via_powershell(abs_src)
            if ps_sheet:
                detected_sheet = ps_sheet

        # 3. Strategy 3: win32com fallback
        if not vals:
            try:
                import pythoncom
                import win32com.client as win32

                pythoncom.CoInitialize()
                _excel = win32.DispatchEx('Excel.Application')
                _com_retry(lambda: setattr(_excel, 'Visible', False))
                _com_retry(lambda: setattr(_excel, 'DisplayAlerts', False))
                _com_retry(lambda: setattr(_excel, 'AutomationSecurity', 1))
                _wb = None
                try:
                    _wb = _com_retry(lambda: _excel.Workbooks.Open(abs_src, 0, True))
                    sheet_count = _com_retry(lambda: _wb.Sheets.Count)
                    sheet_names = [
                        _com_retry(lambda idx=i: _wb.Sheets.Item(idx).Name)
                        for i in range(1, sheet_count + 1)
                    ]
                    target_sheet = _find_target_sheet_name(sheet_names)
                    if not target_sheet:
                        raise ValueError(f"Không tìm thấy sheet CHI/DATA CHI trong {sheet_names}")
                    ws = _com_retry(lambda: _wb.Sheets.Item(target_sheet))
                    vals = _com_retry(lambda: ws.UsedRange.Value)
                    detected_sheet = target_sheet
                    log.info(f"  -> Đọc thành công bằng win32com (Sheet '{target_sheet}', {len(vals) if vals else 0} dòng).")
                finally:
                    if _wb is not None:
                        try: _com_retry(lambda: _wb.Close(False), retries=5, delay=0.2)
                        except: pass
                    try: _com_retry(lambda: _excel.Quit(), retries=5, delay=0.2)
                    except: pass
                    pythoncom.CoUninitialize()
            except Exception as e_win32:
                last_extract_error = f"Không đọc được dữ liệu Excel ({e_win32})"
                log.error(f"  -> win32com không đọc được dữ liệu: {e_win32}")

        if not vals:
            if not last_extract_error:
                last_extract_error = "Không đọc được dữ liệu Excel từ bất kỳ phương thức nào."
            log.error(f"  -> {last_extract_error}")
            return False

        clean_rows = []
        for r in vals:
            if isinstance(r, dict) and 'value' in r:
                clean_rows.append(r['value'])
            elif isinstance(r, (list, tuple)):
                clean_rows.append(list(r))

        rows = [r for r in clean_rows if r and any(x is not None for x in r)]
        data = rows[1:] if len(rows) > 0 else []
            
        processed_items = []
        for idx, r in enumerate(data):
            if not r or not any(x is not None for x in r):
                continue

            r_padded = list(r) + [None] * (17 - len(r))

            raw_loai_cp = r_padded[0]
            loai_cp = normalize_loai_cp(raw_loai_cp)

            tieu_muc = clean_str(r_padded[1])
            so_hd = format_so_hd(r_padded[2])
            ngay_hd = format_ngay_hd(r_padded[3])
            thang = clean_str(r_padded[4])
            ly_do = clean_str(r_padded[5])
            chi_tiet = clean_str(r_padded[6])
            chi_tiet_hd = clean_str(r_padded[7])
            kho = clean_str(r_padded[8])

            try: st_no_vat = float(r_padded[9]) if r_padded[9] is not None else 0.0
            except: st_no_vat = 0.0

            try: vat = float(r_padded[10]) if r_padded[10] is not None else 0.0
            except: vat = 0.0

            try: st_vat = float(r_padded[11]) if r_padded[11] is not None else 0.0
            except: st_vat = 0.0

            ngay_tt = clean_str(r_padded[12])[:10]
            nguoi_thu_huong = clean_str(r_padded[13])
            stk = clean_str(r_padded[14])
            ngan_hang = clean_str(r_padded[15])

            try:
                parsed_nam = int(float(r_padded[16])) if r_padded[16] is not None else 0
                if parsed_nam <= 1900 or parsed_nam > 2100:
                    nam = 'N/A'
                else:
                    nam = parsed_nam
            except:
                nam = 'N/A'

            # Ignore only completely empty noise rows
            if loai_cp == 'Chưa phân loại' and not tieu_muc and not so_hd and not ly_do and not chi_tiet and st_vat == 0 and st_no_vat == 0:
                continue

            processed_items.append({
                'id': len(processed_items) + 1,
                'loai_cp': loai_cp,
                'tieu_muc': tieu_muc,
                'so_hd': so_hd,
                'ngay_hd': ngay_hd,
                'thang': thang,
                'ly_do': ly_do,
                'chi_tiet': chi_tiet,
                'chi_tiet_hd': chi_tiet_hd,
                'kho': kho if kho and kho != 'None' else 'Khác',
                'st_no_vat': st_no_vat,
                'vat': vat,
                'st_vat': st_vat,
                'ngay_tt': ngay_tt,
                'nguoi_thu_huong': nguoi_thu_huong if nguoi_thu_huong and nguoi_thu_huong != 'None' else '',
                'stk': stk if stk and stk != 'None' else '',
                'ngan_hang': ngan_hang if ngan_hang and ngan_hang != 'None' else '',
                'nam': nam
            })
            
        # Tính toán mốc ngày chi phí và kỳ tháng mới nhất
        max_rec_date = None
        max_month_period = ''
        max_month_score = 0
        import re, datetime

        for item in processed_items:
            for val in (item.get('ngay_hd'), item.get('ngay_tt')):
                if not val:
                    continue
                s = str(val).strip()
                d_obj = None
                if s.isdigit() and 30000 < int(s) < 60000:
                    d_obj = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(s))
                else:
                    m_d = re.match(r'^(\d{1,2})[-/](\d{1,2})[-/](\d{4})', s)
                    if m_d:
                        p1, p2, y = int(m_d.group(1)), int(m_d.group(2)), int(m_d.group(3))
                        if p1 > 12: d, mo = p1, p2
                        elif p2 > 12: mo, d = p1, p2
                        else: mo, d = p1, p2
                        try: d_obj = datetime.datetime(y, mo, d)
                        except: pass
                if d_obj and 2020 <= d_obj.year <= 2035:
                    if not max_rec_date or d_obj > max_rec_date:
                        max_rec_date = d_obj

            t = str(item.get('thang') or '').strip()
            if '/' in t:
                parts = t.split('/')
                try:
                    m_val, y_val = int(parts[0]), int(parts[1])
                    score = y_val * 100 + m_val
                    if score > max_month_score:
                        max_month_score = score
                        max_month_str = f"T{m_val:02d}/{y_val}"
                except: pass

        latest_record_date_str = max_rec_date.strftime('%d/%m/%Y') if max_rec_date else ''

        sync_info = {
            'last_updated': time.strftime('%Y-%m-%d %H:%M:%S'),
            'total_rows': len(processed_items),
            'latest_record_date': latest_record_date_str,
            'latest_period': max_month_str if max_month_score > 0 else '',
            'sheet_name': detected_sheet
        }
        
        with open(JS_DATA_PATH, 'w', encoding='utf-8') as f:
            f.write(f'window.SYNC_INFO = {json.dumps(sync_info, ensure_ascii=False)};\n')
            f.write('window.RAW_DATA = ' + json.dumps(processed_items, ensure_ascii=False) + ';')

        last_sync_info = sync_info
        last_mtime = current_mtime
        log.info(f"Cập nhật thành công! Tổng số {len(processed_items)} dòng.")
        return True
    except Exception as e:
        last_extract_error = f"Lỗi khi đọc file Excel: {e}"
        log.error(last_extract_error, exc_info=True)
        return False
    finally:
        extract_lock.release()


class AutoUpdateHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=DIRECTORY, **kwargs)

    def log_message(self, format, *args):
        log.info("%s - - %s" % (self.address_string(), format % args))

    def log_error(self, format, *args):
        log.error("%s - - %s" % (self.address_string(), format % args))

    def end_headers(self):
        self.send_header('Cache-Control', 'no-store, no-cache, must-revalidate, max-age=0')
        self.send_header('Pragma', 'no-cache')
        self.send_header('Expires', '0')
        super().end_headers()

    def do_GET(self):
        try:
            if self.path.startswith('/api/refresh'):
                success = extract_excel_data(force=True)
                self.send_response(200)
                self.send_header('Content-Type', 'application/json; charset=utf-8')
                self.end_headers()
                res = json.dumps({
                    "status": "ok" if success else "error",
                    "success": success,
                    "sync_info": last_sync_info,
                    "error": "" if success else (last_extract_error or "Không đọc được file Excel từ OneDrive hoặc file đang bị khóa.")
                }, ensure_ascii=False).encode('utf-8')
                self.wfile.write(res)
                return
        except Exception as e:
            log.error(f"Lỗi trong do_GET: {e}")
        return super().do_GET()

def kill_old_server_on_port(port):
    """Kill any existing process using the given port to avoid Address-already-in-use."""
    try:
        result = subprocess.run(
            ['netstat', '-ano'],
            capture_output=True, text=True, timeout=5
        )
        for line in result.stdout.splitlines():
            if f':{port}' in line and 'LISTENING' in line:
                parts = line.strip().split()
                pid = parts[-1]
                if pid.isdigit() and int(pid) != os.getpid():
                    log.info(f"Đang tắt server cũ (PID {pid}) trên port {port}...")
                    subprocess.run(['taskkill', '/F', '/PID', pid],
                                   capture_output=True, timeout=5)
                    time.sleep(0.5)
    except Exception as e:
        log.warning(f"Không thể kiểm tra port cũ: {e}")

def kill_zombie_excel():
    """Tự động dọn dẹp các tiến trình EXCEL.EXE chạy ngầm bị treo."""
    try:
        subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], capture_output=True, timeout=5)
    except Exception:
        pass


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description='Dashboard Chi Phi Server')
    parser.add_argument('--sync-only', action='store_true', help='Chỉ đồng bộ file từ OneDrive và cập nhật dữ liệu JS rồi thoát')
    args = parser.parse_args()

    # Dọn dẹp tiến trình cũ và giải phóng port
    kill_old_server_on_port(PORT)

    if args.sync_only:
        log.info(f"=== Đang thực hiện đồng bộ file từ OneDrive ===")
        synced = sync_from_source_excel(force=True)
        if synced:
            log.info("[OK] Đã sao chép thành công file Excel mới nhất từ OneDrive!")
        else:
            log.info("[INFO] Khung đồng bộ: Không có thay đổi mới hoặc file bị khóa / không tìm thấy OneDrive.")
        
        log.info("Đang trích xuất dữ liệu sang Dashboard...")
        success = extract_excel_data(force=True, skip_sync=synced)
        if success:
            log.info("[OK] Đã cập nhật xong dữ liệu Dashboard!")
        sys.exit(0 if (synced or success) else 0)

    log.info(f"=== Dashboard Server khởi động ===")
    log.info(f"Thư mục: {BASE_DIR}")
    log.info(f"File Excel: {EXCEL_PATH}")
    log.info(f"File Excel tồn tại: {os.path.exists(EXCEL_PATH)}")

    # Kiểm tra nếu chưa có dashboard_data.js hoặc file Excel nguồn mới hơn thì trích xuất ngay
    need_initial_extract = not os.path.exists(JS_DATA_PATH)
    if not need_initial_extract:
        js_mtime = os.path.getmtime(JS_DATA_PATH)
        src_path = find_source_excel()
        src_mtime = os.path.getmtime(src_path) if (src_path and os.path.exists(src_path)) else 0
        local_mtime = os.path.getmtime(EXCEL_PATH) if os.path.exists(EXCEL_PATH) else 0
        if max(src_mtime, local_mtime) > js_mtime:
            need_initial_extract = True

    if need_initial_extract:
        def bg_extract():
            try:
                extract_excel_data(force=True)
            except Exception as e:
                log.warning(f"Không thể đọc Excel lúc khởi động: {e}")
        threading.Thread(target=bg_extract, daemon=True).start()

    # Luồng giám sát ngầm: kiểm tra file OneDrive mỗi 30s nếu có thay đổi thì tự động đồng bộ
    def bg_watcher():
        while True:
            time.sleep(30)
            try:
                src = find_source_excel()
                if src and os.path.exists(src):
                    mtime_src = os.path.getmtime(src)
                    mtime_dst = os.path.getmtime(EXCEL_PATH) if os.path.exists(EXCEL_PATH) else 0
                    if mtime_src > mtime_dst:
                        log.info("Phát hiện file Excel trên OneDrive đã được cập nhật. Đang tự động đồng bộ ngầm...")
                        extract_excel_data(force=True)
            except Exception:
                pass

    threading.Thread(target=bg_watcher, daemon=True).start()

    ThreadingHTTPServer.allow_reuse_address = True
    try:
        with ThreadingHTTPServer(("", PORT), AutoUpdateHandler) as httpd:
            log.info(f"Server đang chạy tại http://localhost:{PORT}")
            log.info("Dashboard sẵn sàng phục vụ tức thì (instant load)!")
            httpd.serve_forever()
    except BaseException as e:
        log.error(f"SERVER DỪNG HOẠT ĐỘNG: {type(e)} - {e}", exc_info=True)
        time.sleep(2)

