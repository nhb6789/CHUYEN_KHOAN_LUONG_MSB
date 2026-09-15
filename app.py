import io
import zipfile
import re
import unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import streamlit as st
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="Tach luong theo tung tau", layout="wide")
st.title("TACH FILE EXCEL THEO TUNG TAU DE CK LUONG MSB")

SOURCE_DEFAULT = "LUONGSOURCE.xlsx"
TEMPLATE_DEFAULT = "template.xlsx" 

PAYMENT_SHEET = "Thanh toan luong ngoai he thong"
BANK_SHEET = "Chi nhanh ngan hang huong"

APP_DIR = Path(__file__).resolve().parent

def resolve_default_xlsx(relative_name: str) -> str:
    return str(APP_DIR / relative_name)

def normalize_text(value):
    if value is None:
        return ""
    return str(value).strip()

# --- HÀM 1: CHỈ XÓA DẤU TIẾNG VIỆT (Dùng cho Ngân hàng) ---
def remove_vietnamese_accents(text):
    if not text:
        return ""
    text = str(text)
    
    # Map thủ công các ký tự tiếng Việt dựng sẵn
    text = re.sub(r'[áàảãạăắằẳẵặâấầẩẫậ]', 'a', text)
    text = re.sub(r'[ÁÀẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬ]', 'A', text)
    text = re.sub(r'[đ]', 'd', text)
    text = re.sub(r'[Đ]', 'D', text)
    text = re.sub(r'[éèẻẽẹêếềểễệ]', 'e', text)
    text = re.sub(r'[ÉÈẺẼẸÊẾỀỂỄỆ]', 'E', text)
    text = re.sub(r'[íìỉĩị]', 'i', text)
    text = re.sub(r'[ÍÌỈĨỊ]', 'I', text)
    text = re.sub(r'[óòỏõọôốồổỗộơớờởỡợ]', 'o', text)
    text = re.sub(r'[ÓÒỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢ]', 'O', text)
    text = re.sub(r'[úùủũụưứừửữự]', 'u', text)
    text = re.sub(r'[ÚÙỦŨỤƯỨỪỬỮỰ]', 'U', text)
    text = re.sub(r'[ýỳỷỹỵ]', 'y', text)
    text = re.sub(r'[ÝỲỶỸỴ]', 'Y', text)
    
    # Chuẩn hóa NFD để tách và xóa các dấu tổ hợp
    text = unicodedata.normalize('NFD', text)
    text = re.sub(r'[\u0300-\u036f]', '', text) 
    
    return text

# --- HÀM 2: XÓA DẤU + THAY KÝ TỰ ĐẶC BIỆT BẰNG KHOẢNG TRẮNG (Dùng cho Tên, Nội dung) ---
def clean_text_strict(text):
    if not text:
        return ""
    # Bước 1: Xóa dấu tiếng Việt
    text = remove_vietnamese_accents(text)
    
    # Bước 2: Thay thế tất cả các ký tự không phải chữ cái (a-z) và số (0-9) bằng khoảng trắng
    text = re.sub(r'[^a-zA-Z0-9\s]', ' ', text)
    
    # Bước 3: Xóa khoảng trắng thừa
    text = re.sub(r'\s+', ' ', text).strip()
    return text

def clean_filename(text):
    if not text:
        return "KHONG_CO_NOI_DUNG"
    # Tên file cũng dùng chuẩn loại bỏ ký tự đặc biệt khắt khe
    return clean_text_strict(text)

def get_source_account_from_ws(ws):
    for r in range(1, min(ws.max_row, 30) + 1):
        text = normalize_text(ws.cell(r, 1).value)
        if "Số tài khoản" in text or "So tai khoan" in text:
            digits = "".join(ch for ch in text if ch.isdigit())
            if digits:
                return digits
    return "04201015059021"

def build_bank_maps(ws_bank):
    code_to_name = {}
    alias_to_name = {}
    for r in range(2, ws_bank.max_row + 1):
        # Lấy tên chi nhánh chuẩn từ Cột B (Cột 2)
        branch_name_standard = normalize_text(ws_bank.cell(r, 2).value)
        
        # Cột L (12) chứa short_code
        short_code = normalize_text(ws_bank.cell(r, 12).value)
        if short_code and branch_name_standard and branch_name_standard != "#N/A":
            code_to_name[short_code.upper()] = branch_name_standard
        
        # Cột I (9) chứa Alias/Từ khóa nhận diện
        alias_key = normalize_text(ws_bank.cell(r, 9).value)
        if alias_key and branch_name_standard:
            alias_key_norm = re.sub(r'\s+', ' ', alias_key).strip().upper()
            alias_to_name[alias_key_norm] = branch_name_standard
            
    return code_to_name, alias_to_name

def parse_sections_from_ws(ws):
    header_rows = []
    for r in range(1, ws.max_row + 1):
        value = ws.cell(r, 1).value
        if isinstance(value, str) and normalize_text(value).upper() == "STT":
            header_rows.append(r)

    sections = []
    for i, start_header in enumerate(header_rows):
        next_header = header_rows[i + 1] if i + 1 < len(header_rows) else ws.max_row + 1
        data_rows = []
        r = start_header + 1
        while r < next_header:
            stt_value = ws.cell(r, 1).value
            if stt_value is None:
                r += 1
                continue
            if isinstance(stt_value, (int, float)) or (isinstance(stt_value, str) and stt_value.strip().isdigit()):
                data_rows.append(r)
            r += 1
        sections.append({"header_row": start_header, "data_rows": data_rows})
    return sections

def to_account_string(value):
    if value is None: return ""
    if isinstance(value, int): return str(value)
    if isinstance(value, float):
        if value.is_integer(): return str(int(value))
    return str(value).strip()

def resolve_bank_name(bank_text, code_hint, code_to_name, alias_to_name):
    code_hint_norm = normalize_text(code_hint).upper()
    if code_hint_norm in code_to_name:
        return code_to_name[code_hint_norm]

    bank_text_norm = normalize_text(bank_text).upper()
    
    # Nén khoảng trắng và xóa dấu
    bank_text_norm = re.sub(r'\s+', ' ', bank_text_norm).strip()
    bank_text_unaccented = remove_vietnamese_accents(bank_text_norm)
    
    if not bank_text_norm:
        return ""

    # Check chéo giữa alias và bank text (cả loại có dấu và không dấu)
    for alias, full_name in alias_to_name.items():
        alias_unaccented = remove_vietnamese_accents(alias)
        
        # Ngăn lỗi alias "HONG L" của Hong Leong khớp nhầm "HONG LINH" (Hồng Lĩnh) hoặc "PHONG LOC"
        if alias_unaccented == "HONG L" and not re.search(r'\bHONG L(EONG)?\b', bank_text_unaccented):
            continue
            
        if alias in bank_text_norm or alias_unaccented in bank_text_unaccented:
            return full_name

    fallback_rules = [
        ("VCB", "VIETCOMBANK VIET NAM"),
        ("VIETCOM", "VIETCOMBANK VIET NAM"),
        ("VIETIN", "VIETINBANK VIET NAM"),
        ("VIETTIN", "VIETINBANK VIET NAM"),
        ("CTG", "VIETINBANK VIET NAM"),
        ("BIDV", "BIDV HOAN KIEM"),
        ("BID", "BIDV HOAN KIEM"),
        ("AGRI", "AGRIBANK HOI SO CHINH"),
        ("MB", "MB HA NOI (HN)"),
        ("QUAN DOI", "MB HA NOI (HN)"),
        ("NH QUAN DOI", "MB HA NOI (HN)"),
        ("TECHCOM", "TECHCOMBANK HOI SO CHINH"),
        ("TCB", "TECHCOMBANK HOI SO CHINH"),
        ("VPB", "VPBANK HOI SO CHINH (HSC)"),
        ("VP BANK", "VPBANK HOI SO CHINH (HSC)"),
        ("LPBANK", "LOCPHATBANK HOI SO CHINH (HSC)"),
        ("LP BANK", "LOCPHATBANK HOI SO CHINH (HSC)"),
        ("LPB", "LOCPHATBANK HOI SO CHINH (HSC)"),
        ("LIENVIET", "LOCPHATBANK HOI SO CHINH (HSC)"),
        ("LIEN VIET", "LOCPHATBANK HOI SO CHINH (HSC)"),
        ("LOC PHAT", "LOCPHATBANK HOI SO CHINH (HSC)"),
        ("ACB", "ACB HA NOI (HN)"),
        ("MSB", "MSB HOI SO CHINH"),
        ("HANG HAI", "MSB HOI SO CHINH"),
        ("VIKKI", "NH TNHH MTV SO VIKKI HO CHI MINH (HCM)"),
        ("SACOMBANK", "SACOMBANK HO CHI MINH (HCM)"),
        ("HD BAN", "HDBANK HA NOI (HN)"),
        ("HD BANK", "HDBANK HA NOI (HN)"),
        ("HDB", "HDBANK HA NOI (HN)"),
        ("PG BAN", "PGBANK HA NOI (HN)"),
        ("COOP", "NH HOP TAC (CO-OPBANK)"),
        ("STB", "SACOMBANK HO CHI MINH (HCM)"),
        ("VIB", "VIB BANK HOI SO CHINH (HSC)"),
        ("SHB", "SHB HOI SO CHINH"),
        ("TP BANK", "TPBANK HOI SO CHINH (HSC)"),
        ("OCB", "OCB HO CHI MINH (HCM)"),
        ("BAC A", "SNASBANK KIM LIEN"),
        ("SHINHAN", "SHINHAN VIETNAM HA NOI (HN)"),
        ("SHIHAN", "SHINHAN VIETNAM HA NOI (HN)")
    ]

    for keyword, bank_name in fallback_rules:
        # [ĐÃ SỬA LỖI 1] Dùng regex \b để đảm bảo từ khóa đứng độc lập
        if re.search(rf'\b{keyword}\b', bank_text_unaccented):
            return bank_name

    return bank_text_norm.split(",")[0].strip()

def clear_payment_rows(ws_payment, start_row=2, end_col=7):
    for r in range(start_row, ws_payment.max_row + 1):
        for c in range(1, end_col + 1):
            ws_payment.cell(r, c).value = None

def fill_payment_sheet(ws_payment, ws, data_rows, source_account, code_to_name, alias_to_name):
    clear_payment_rows(ws_payment)
    written_rows = 0
    for src_row in data_rows:
        # Giữ nguyên cấu trúc lấy cột mới của bạn: 2, 3, 4, 5, 6
        beneficiary_name = ws.cell(src_row, 2).value
        beneficiary_account = ws.cell(src_row, 3).value
        bank_text = ws.cell(src_row, 4).value
        amount = ws.cell(src_row, 5).value
        narrative = ws.cell(src_row, 6).value
        bank_code_hint = ws.cell(src_row, 10).value
        
        resolved_bank = resolve_bank_name(bank_text, bank_code_hint, code_to_name, alias_to_name)
        resolved_bank_upper = normalize_text(resolved_bank).upper()
        if not resolved_bank_upper or resolved_bank_upper == "#N/A" or "MSB" in resolved_bank_upper:
            continue

        written_rows += 1
        ws_payment.cell(written_rows + 1, 1).value = written_rows
        ws_payment.cell(written_rows + 1, 2).value = source_account
        ws_payment.cell(written_rows + 1, 3).value = to_account_string(beneficiary_account)
        
        # Cột 4 (Tên người hưởng) và Cột 7 (Nội dung): Xóa dấu tiếng Việt VÀ thay ký tự đặc biệt bằng khoảng trắng
        ws_payment.cell(written_rows + 1, 4).value = clean_text_strict(beneficiary_name).upper()
        ws_payment.cell(written_rows + 1, 7).value = clean_text_strict(narrative)

        # Cột 5 (Tên ngân hàng): CHỈ xóa dấu tiếng Việt (nếu có), GIỮ NGUYÊN các ký tự đặc biệt (ví dụ dấu ngoặc đơn)
        ws_payment.cell(written_rows + 1, 5).value = remove_vietnamese_accents(resolved_bank).upper()
        
        ws_payment.cell(written_rows + 1, 6).value = amount
        
    return written_rows

def create_msb_workbook(ws, data_rows, source_account):
    wb = openpyxl.Workbook()
    ws_msb = wb.active
    ws_msb.title = "Thanh toan luong trong he thong"
    
    headers = ['STT', 'Tài Khoản Chuyển', 'Tài Khoản hưởng', 'Tên người hưởng', 'Số tiền', 'Diễn giải']
    
    # Write header
    for c_idx, h in enumerate(headers, start=1):
        cell = ws_msb.cell(row=1, column=c_idx)
        cell.value = h
        cell.fill = PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid")
        cell.font = Font(name="Tahoma", size=11, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        
    border_style = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    
    written_rows = 0
    for src_row in data_rows:
        written_rows += 1
        beneficiary_name = ws.cell(src_row, 2).value
        beneficiary_account = ws.cell(src_row, 3).value
        amount = ws.cell(src_row, 5).value
        narrative = ws.cell(src_row, 6).value
        
        row_data = [
            written_rows,
            source_account,
            to_account_string(beneficiary_account),
            clean_text_strict(beneficiary_name).upper(),
            amount,
            clean_text_strict(narrative)
        ]
        for c_idx, val in enumerate(row_data, start=1):
            cell = ws_msb.cell(row=written_rows + 1, column=c_idx)
            cell.value = val
            cell.font = Font(name="Tahoma", size=11)
            cell.border = border_style
            if c_idx == 5:
                cell.number_format = '#,##0'
            
    # Set widths
    widths = [5, 20, 20, 30, 15, 40]
    for i, w in enumerate(widths, start=1):
        col_letter = openpyxl.utils.get_column_letter(i)
        ws_msb.column_dimensions[col_letter].width = w
        
    return wb, written_rows


def apply_branch_dropdown(ws_payment, ws_bank_values):
    last_row = 2
    for r in range(2, ws_bank_values.max_row + 1):
        if normalize_text(ws_bank_values.cell(r, 2).value):
            last_row = r
    formula = f"='{BANK_SHEET}'!$B$2:$B${last_row}"
    dv = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
    
    dv.promptTitle = "Chọn tên chi nhánh"
    dv.prompt = "Chọn giá trị từ danh sách."
    dv.errorTitle = "Giá trị không hợp lệ"
    dv.error = "Tên chi nhánh phải nằm trong danh sách sheet Chi nhánh ngân hàng hướng."

    ws_payment.add_data_validation(dv)
    dv.add(f"E2:E{ws_payment.max_row + 100}")

def wb_to_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def build_zip_bytes(files):
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_name, file_bytes in files:
            zf.writestr(file_name, file_bytes)
    return zip_buffer.getvalue()

def load_template_pair(template_bytes):
    wb_write = openpyxl.load_workbook(io.BytesIO(template_bytes), data_only=False)
    wb_values = openpyxl.load_workbook(io.BytesIO(template_bytes), data_only=True)
    return wb_write, wb_values

# --- GIAO DIEN STREAMLIT ---
st.markdown("### Công cụ tách lương và chuẩn hóa tên Ngân hàng")
st.markdown("Upload file nguồn `LUONGSOURCE.xlsx`. App sẽ tự động quét qua **tất cả các sheet** và lấy nội dung tại cột 6 của dòng đầu tiên mỗi nhóm làm tên file.")

source_file = st.file_uploader("File nguồn (LUONGSOURCE)", type=["xlsx"])

if st.button("Tách dữ liệu", type="primary"):
    try:
        source_arg = source_file if source_file else resolve_default_xlsx(SOURCE_DEFAULT)
        source_wb = openpyxl.load_workbook(source_arg, data_only=True)
    except Exception as err:
        st.error(f"Không mở được file nguồn: {err}"); st.stop()

    try:
        template_path = resolve_default_xlsx(TEMPLATE_DEFAULT)
        with open(template_path, "rb") as f:
            template_bytes = f.read()
    except Exception as err:
        st.error(f"Lỗi đọc file template.xlsx: {err}"); st.stop()

    results = []
    output_files = []
    file_counter = 1

    for sheet_name in source_wb.sheetnames:
        ws_current = source_wb[sheet_name]
        sections = parse_sections_from_ws(ws_current)
        
        if not sections:
            continue

        source_account = get_source_account_from_ws(ws_current)

        for sec in sections:
            # [ĐÃ SỬA LỖI 2] Bỏ qua các mục không có dữ liệu để tránh lỗi IndexError sập app
            if not sec["data_rows"]:
                continue

            out_wb, map_wb = load_template_pair(template_bytes)
            ws_payment = out_wb[PAYMENT_SHEET]
            ws_bank = map_wb[BANK_SHEET]
            
            code_to_name, alias_to_name = build_bank_maps(ws_bank)

            msb_rows = []
            outside_rows = []
            for src_row in sec["data_rows"]:
                bank_text = ws_current.cell(src_row, 4).value
                bank_code_hint = ws_current.cell(src_row, 10).value
                resolved_bank = resolve_bank_name(bank_text, bank_code_hint, code_to_name, alias_to_name)
                resolved_bank_upper = normalize_text(resolved_bank).upper()
                if not resolved_bank_upper or resolved_bank_upper == "#N/A":
                    continue
                if "MSB" in resolved_bank_upper:
                    msb_rows.append(src_row)
                else:
                    outside_rows.append(src_row)

            first_row_idx = sec["data_rows"][0]
            # Giữ nguyên lấy tên file từ cột 6 (Nội dung) theo chuẩn mới của bạn
            raw_narrative = normalize_text(ws_current.cell(first_row_idx, 6).value)
            
            clean_name = clean_filename(raw_narrative)
            if len(clean_name) > 100:
                clean_name = clean_name[:100]

            if outside_rows:
                filled_rows = fill_payment_sheet(
                    ws_payment, ws_current, outside_rows, 
                    source_account, code_to_name, alias_to_name
                )
                
                apply_branch_dropdown(ws_payment, ws_bank)
                    
                out_name = f"{file_counter} {clean_name}.xlsx"
                
                output_files.append((out_name, wb_to_bytes(out_wb)))
                results.append({
                    "Sheet nguồn": sheet_name, 
                    "Tên file xuất ra": out_name, 
                    "Số dòng đã điền": filled_rows
                })
                file_counter += 1

            if msb_rows:
                msb_wb, msb_filled = create_msb_workbook(ws_current, msb_rows, source_account)
                msb_out_name = f"{file_counter} {clean_name} (TRONG HE THONG MSB).xlsx"
                output_files.append((msb_out_name, wb_to_bytes(msb_wb)))
                results.append({
                    "Sheet nguồn": sheet_name, 
                    "Tên file xuất ra": msb_out_name, 
                    "Số dòng đã điền": msb_filled
                })
                file_counter += 1

    if not output_files:
        st.error("Không tìm thấy dữ liệu hợp lệ nào (không tìm thấy dòng 'STT' ở bất cứ sheet nào).")
        st.stop()

    st.success(f"Đã tách và chuẩn hóa xong {len(output_files)} file từ tất cả các sheet.")
    st.table(results)

    zip_bytes = build_zip_bytes(output_files)
    st.download_button(
        label=f"📥 Tải toàn bộ về máy (File ZIP)", 
        data=zip_bytes, 
        file_name="LUONG_CHUYEN_KHOAN_TONG_HOP.zip", 
        mime="application/zip"
    )
    
    st.divider()
    st.markdown("### Hoặc tải từng file lẻ:")
    
    cols = st.columns(3)
    for index, (fname, fbytes) in enumerate(output_files):
        col = cols[index % 3]
        col.download_button(
            label=f"📄 {fname}",
            data=fbytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"btn_{index}"
        )