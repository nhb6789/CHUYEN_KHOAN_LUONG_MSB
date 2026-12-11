import io
import zipfile
import re
import unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
import streamlit as st

st.set_page_config(page_title="Tach luong theo tung tau", layout="wide")
st.title("TACH FILE EXCEL THEO TUNG TAU DE CK LUONG MSB (FORM MOI)")

# --- CAU HINH FILE MAC DINH & TEN SHEET FORM MOI ---
SOURCE_DEFAULT = "LUONGSOURCE.xlsx"
TEMPLATE_OUTSIDE_DEFAULT = "template.xlsx"             # File mau Ngoai he thong moi
TEMPLATE_INSIDE_DEFAULT = "template_trong_msb.xlsx"    # (Tuy chon) File mau Trong he thong moi

PAYMENT_OUTSIDE_SHEET = "Thanh toán lương ngoài MSB"
BANK_SHEET = "Danh sách ngân hàng-Bank list"
PAYMENT_INSIDE_SHEET = "Thanh toán lương trong MSB"

APP_DIR = Path(__file__).resolve().parent


def resolve_default_xlsx(relative_name: str) -> Path:
    return APP_DIR / relative_name


def normalize_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def find_sheet_by_name(wb, target_name: str):
    """Tim sheet an toan bat ke khac biet Unicode NFC/NFD hay khoang trang thua."""
    target_norm = unicodedata.normalize("NFC", target_name).strip().casefold()
    for name in wb.sheetnames:
        if unicodedata.normalize("NFC", name).strip().casefold() == target_norm:
            return wb[name], name
    raise KeyError(f"Khong tim thay sheet '{target_name}'. Cac sheet hien co: {wb.sheetnames}")


# --- HAM XU LY CHUOI ---
def remove_vietnamese_accents(text) -> str:
    if not text:
        return ""
    text = str(text)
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

    text = unicodedata.normalize("NFD", text)
    text = re.sub(r'[\u0300-\u036f]', '', text)
    return text


def clean_text_strict(text) -> str:
    """Xoa dau tieng Viet + thay ky tu dac biet bang khoang trang."""
    if not text:
        return ""
    text = remove_vietnamese_accents(text)
    text = re.sub(r'[^a-zA-Z0-9\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text


def format_beneficiary_name(name, strip_accents_upper: bool) -> str:
    raw = re.sub(r'\s+', ' ', normalize_text(name))
    if not raw:
        return ""
    if strip_accents_upper:
        return clean_text_strict(raw).upper()
    return raw


def clean_filename(text) -> str:
    if not text:
        return "KHONG_CO_NOI_DUNG"
    cleaned = clean_text_strict(text)
    return cleaned if cleaned else "KHONG_CO_NOI_DUNG"


def to_account_string(value) -> str:
    if value is None:
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
    return str(value).strip()


# --- DOC CAU TRUC FILE NGUON (GIU NGUYEN NHU BAN CU) ---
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


# --- XAY DUNG TU DIEN NGAN HANG TU SHEET 'Danh sách ngân hàng-Bank list' ---
def build_bank_catalog(ws_bank):
    """
    Doc cot B sheet 'Danh sách ngân hàng-Bank list' de tao bo tra cuu dong.
    Dam bao ten tra ve khop 100% tung ky tu voi Dropdown trong template moi.
    """
    bank_entries = []
    exact_code_map = {}

    ignore_paren_words = {"HONGKONG", "VIETNAM", "VIET NAM", "HA NOI", "TP HCM", "HCM", "HN"}

    for r in range(2, ws_bank.max_row + 1):
        raw_name = normalize_text(ws_bank.cell(r, 2).value)
        if not raw_name or raw_name == "#N/A":
            continue

        norm_name = re.sub(r'\s+', ' ', remove_vietnamese_accents(raw_name).upper()).strip()
        codes = []

        # 1. Lay ma viet tat dung truoc dau '-' (vd: 'VIETCOMBANK', 'MB', 'COOPBANK', 'BVBANK')
        if "-" in norm_name:
            prefix = norm_name.split("-", 1)[0].strip()
            if prefix and not prefix.startswith(("NH ", "NGAN HANG ")):
                codes.append(prefix)

        # 2. Lay ma viet tat trong ngoac don (vd: 'VCB', 'TCB', 'ABB', 'CO-OPBANK', 'VIKKI BANK')
        for paren in re.findall(r'\(([^)]+)\)', norm_name):
            p_clean = re.sub(r'\s+', ' ', paren).strip()
            if p_clean and len(p_clean) >= 2 and p_clean not in ignore_paren_words:
                codes.append(p_clean)

        bank_entries.append({
            "raw": raw_name,
            "norm": norm_name,
            "codes": codes,
        })

        for c in codes:
            exact_code_map.setdefault(c, raw_name)

    return bank_entries, exact_code_map


def find_bank_in_catalog(bank_entries, target_patterns):
    """Tim ten ngan hang chuan trong template khop voi 1 trong cac regex pattern."""
    for pat in target_patterns:
        for entry in bank_entries:
            if re.search(pat, entry["norm"]):
                return entry["raw"]
    return None


# Quy tac anh xa tu khoa file nguon -> regex tim dung dong trong 'Danh sách ngân hàng-Bank list'
KEYWORD_TO_CATALOG_PATTERNS = [
    # Nhom ngan hang de nham lan (uu tien kiem tra truoc)
    (r'\bVPB\b|\bVP\s*BANK\b|\bVPBANK\b|\bTHINH VUONG\b|\bCAKE\w*\b', [r'^VPBANK\b', r'\bVPBANK\b']),
    (r'\bVCB\b|\bVIETCOM\w*\b|\bNGOAI THUONG\b', [r'\bVIETCOMBANK\b']),
    (r'\bVIETIN\w*\b|\bVIETTIN\w*\b|\bCTG\b|\bCONG THUONG\b', [r'\bVIETINBANK\b']),
    (r'\bBIDC\b', [r'\bBIDC\b']),
    (r'\bBIDV\b|\bBID\b|\bDAU TU VA PHAT TRIEN\b', [r'^BIDV\b', r'\bBIDV\b']),
    (r'\bAGRI\w*\b|\bPTNT\b|\bNONG NGHIEP VA PHAT TRIEN\b', [r'^AGRIBANK\b', r'\bAGRIBANK\b']),
    (r'\bBAN VIET\b|\bBVBANK\b|\bTIMO\b', [r'^BVBANK\b', r'\bBAN VIET\b']),
    (r'\bBAO VIET\b|\bBAOVIET\w*\b|\bBVB\b', [r'^BAOVIETBANK\b', r'\bBAO VIET\b']),
    (r'\bMBV\b|\bOCEAN\w*\b|\bDAI DUONG\b', [r'\bMBV\b', r'\bOCEAN']),
    (r'\bMB\b|\bMBB\b|\bMBBANK\b|\bQUAN DOI\b', [r'^MB\b', r'\bQUAN DOI\b']),
    (r'\bTECHCOM\w*\b|\bTCB\b|\bKY THUONG\b', [r'\bTECHCOMBANK\b']),
    (r'\bVPB\b|\bVP\s*BANK\b|\bVPBANK\b|\bTHINH VUONG\b', [r'\bVPBANK\b']),
    (r'\bLPB\b|\bLP\s*BANK\b|\bLPBANK\b|\bLIEN\s*VIET\b|\bLOC PHAT\b', [r'\bLPBANK\b', r'\bLOC PHAT\b', r'\bLIEN VIET\b']),
    (r'\bACB\b|\bA CHAU\b', [r'^ACB\b', r'\bA CHAU\b']),
    (r'\bVIB\b|\bQUOC TE\b', [r'^VIB\b', r'\bQUOC TE\b']),
    (r'\bTPB\b|\bTP\s*BANK\b|\bTPBANK\b|\bTIEN PHONG\b', [r'\bTPBANK\b', r'\bTIEN PHONG\b']),
    (r'\bABB\b|\bAB\s*BANK\b|\bABBANK\b|\bAN BINH\b', [r'\bABBANK\b', r'\bAN BINH\b']),
    (r'\bBAC A\b|\bBACA\b|\bNASB\w*\b', [r'\bNASBANK\b', r'\bBAC A\b']),
    (r'\bSACOM\w*\b|\bSTB\b|\bSAI GON THUONG TIN\b', [r'\bSACOMBANK\b', r'\bSAI GON THUONG TIN\b']),
    (r'\bHDB\b|\bHD\s*BAN\w*\b|\bPHAT TRIEN TP\b', [r'\bHDBANK\b']),
    (r'\bPGB\b|\bPG\s*BAN\w*\b|\bXANG DAU\b|\bTHINH VUONG VA PHAT TRIEN\b', [r'\bPGBANK\b']),
    (r'\bCO\s*-?\s*OP\w*\b|\bHOP TAC\b', [r'\bCOOPBANK\b', r'\bCO-OPBANK\b', r'\bHOP TAC\b']),
    (r'\bVIKKI\b|\bDONG A\b|\bDAB\b', [r'\bVIKKI\b']),
    (r'\bSHB\b|\bSAI GON HA NOI\b', [r'^SHB\b', r'\bSAI GON HA NOI\b']),
    (r'\bOCB\b|\bPHUONG DONG\b', [r'^OCB\b', r'\bPHUONG DONG\b']),
    (r'\bSHINHAN\b|\bSHIHAN\b', [r'\bSHINHAN\b']),
    (r'\bEXIM\w*\b|\bEIB\b|\bXUAT NHAP KHAU\b', [r'\bEXIMBANK\b']),
    (r'\bSEAB\w*\b|\bSEA\s*BANK\b|\bDONG NAM A\b', [r'\bSEABANK\b', r'\bDONG NAM A\b']),
    (r'\bNAM A\b|\bNAMA\w*\b|\bNAB\b', [r'\bNAMABANK\b', r'\bNAM A\b']),
    (r'\bVIET A\b|\bVIETA\w*\b|\bVAB\b', [r'\bVIETABANK\b', r'\bVIET A\b']),
    (r'\bKIEN\s*LONG\b|\bKLB\b', [r'\bKIENLONG\b', r'\bKIEN LONG\b']),
    (r'\bVIET\s*BANK\b|\bVIETBANK\b|\bVIET NAM THUONG TIN\b', [r'\bVIETBANK\b', r'\bVIET NAM THUONG TIN\b']),
    (r'\bNCB\b|\bQUOC DAN\b', [r'^NCB\b', r'\bQUOC DAN\b']),
    (r'\bPVCOM\w*\b|\bDAI CHUNG\b', [r'\bPVCOMBANK\b', r'\bDAI CHUNG\b']),
    (r'\bSCB\b', [r'^SCB\b', r'\bSAI GON\b']),
    (r'\bSAIGONBANK\b|\bSAI GON CONG THUONG\b|\bSGB\b', [r'\bSAIGONBANK\b', r'\bSAI GON CONG THUONG\b']),
    (r'\bWOORI\b', [r'\bWOORI\b']),
    (r'\bUOB\b', [r'\bUOB\b']),
    (r'\bHSBC\b', [r'\bHSBC\b']),
    (r'\bSTANDARD CHARTERED\b|\bSCVN\b', [r'\bSTANDARD CHARTERED\b']),
    (r'\bPUBLIC\s*BANK\b|\bPBVN\b', [r'\bPUBLIC\b']),
    (r'\bINDOVINA\b|\bIVB\b', [r'\bINDOVINA\b']),
    (r'\bCIMB\b', [r'\bCIMB\b']),
    (r'\bCITI\w*\b', [r'\bCITIBANK\b']),
    (r'\bHONG LEONG\b|\bHLBVN\b', [r'\bHONG LEONG\b']),
]


def resolve_bank_name(bank_text, code_hint, bank_entries, exact_code_map):
    """
    Tra ve tuple: (ten_ngan_hang_chuan, is_msb, is_matched_in_template)
    """
    code_hint_norm = re.sub(r'\s+', ' ', remove_vietnamese_accents(normalize_text(code_hint)).upper()).strip()
    bank_text_norm = re.sub(r'\s+', ' ', remove_vietnamese_accents(normalize_text(bank_text)).upper()).strip()

    combined = f"{code_hint_norm} {bank_text_norm}".strip()
    if not combined:
        return "", False, False

    # Tang 0: Nhan dien ngan hang MSB (Trong he thong)
    if re.search(r'\bMSB\b|\bHANG HAI\b|\bMARITIME\b', combined):
        return "MSB", True, True

    # Tang 1: Kiem tra quy tac tu khoa (xu ly chuan cac ngan hang hay viet tat / de nham)
    for src_pattern, catalog_patterns in KEYWORD_TO_CATALOG_PATTERNS:
        if re.search(src_pattern, combined):
            found = find_bank_in_catalog(bank_entries, catalog_patterns)
            if found:
                return found, False, True

    # Tang 2: Khop truc tiep ma code_hint (cot J) voi ma trong sheet Danh sach ngan hang
    if code_hint_norm and code_hint_norm in exact_code_map:
        return exact_code_map[code_hint_norm], False, True

    # Tang 3: Khop ma viet tat rut tu template (uu tien ma dai truoc de tranh khop nham)
    for code in sorted(exact_code_map.keys(), key=len, reverse=True):
        if len(code) < 2:
            continue
        if code == "HONG L" and not re.search(r'\bHONG LEONG\b', combined):
            continue
        if re.search(rf'(?<!\w){re.escape(code)}(?!\w)', bank_text_norm):
            return exact_code_map[code], False, True

    # Tang 4: Khop truc tiep ten day du khong dau
    for entry in bank_entries:
        if bank_text_norm == entry["norm"]:
            return entry["raw"], False, True

    # Khong khop trong danh sach -> giu nguyen text truoc dau phay de nguoi dung chon lai tu dropdown
    fallback = normalize_text(bank_text).split(",")[0].strip()
    return fallback, False, False


# --- XU LY FILE NGOAI HE THONG (FORM MOI) ---
def clear_sheet_rows(ws, start_row=2, end_col=6):
    for r in range(start_row, ws.max_row + 1):
        for c in range(1, end_col + 1):
            ws.cell(r, c).value = None


def fill_outside_sheet(ws_payment, ws_src, outside_items, strip_accents_upper: bool):
    """
    Dien du lieu vao sheet 'Thanh toán lương ngoài MSB':
      Cot A (1): STT
      Cot B (2): Ngan hang thu huong (khop 100% Bank list)
      Cot C (3): Tai khoan thu huong (Text, giu so 0 dau)
      Cot D (4): Ten tai khoan thu huong
      Cot E (5): So tien (#,##0)
      Cot F (6): MSB phan hoi (de trong)
    """
    clear_sheet_rows(ws_payment, start_row=2, end_col=6)

    data_font = Font(name="Times New Roman", size=11)
    written_rows = 0

    for item in outside_items:
        src_row = item["row"]
        resolved_bank = item["bank"]

        beneficiary_name = ws_src.cell(src_row, 2).value
        beneficiary_account = ws_src.cell(src_row, 3).value
        amount = ws_src.cell(src_row, 5).value

        written_rows += 1
        row_idx = written_rows + 1

        c_stt = ws_payment.cell(row_idx, 1, written_rows)
        c_bank = ws_payment.cell(row_idx, 2, resolved_bank)
        c_acc = ws_payment.cell(row_idx, 3, to_account_string(beneficiary_account))
        c_name = ws_payment.cell(row_idx, 4, format_beneficiary_name(beneficiary_name, strip_accents_upper))
        c_amt = ws_payment.cell(row_idx, 5, amount)
        ws_payment.cell(row_idx, 6, None)

        c_stt.alignment = Alignment(horizontal="center", vertical="center")
        c_acc.number_format = "@"
        c_amt.number_format = "#,##0"

        for cell in (c_stt, c_bank, c_acc, c_name, c_amt):
            if not cell.font or cell.font.name is None:
                cell.font = data_font

    return written_rows


def apply_bank_dropdown_col_b(ws_payment, ws_bank_values, bank_sheet_real_name: str, written_rows: int):
    """Gan Dropdown chon ngan hang vao COT B (form moi)."""
    last_row = 2
    for r in range(2, ws_bank_values.max_row + 1):
        if normalize_text(ws_bank_values.cell(r, 2).value):
            last_row = r

    # Xoa DataValidation cu de tranh trung lap/loi Excel
    ws_payment.data_validations.dataValidation.clear()

    formula = f"='{bank_sheet_real_name}'!$B$2:$B${last_row}"
    dv = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
    dv.promptTitle = "Chọn ngân hàng thụ hưởng"
    dv.prompt = "Chọn giá trị từ Danh sách ngân hàng-Bank list."
    dv.errorTitle = "Giá trị không hợp lệ"
    dv.error = "Tên ngân hàng phải nằm trong sheet Danh sách ngân hàng-Bank list."

    ws_payment.add_data_validation(dv)
    dv_end = max(written_rows + 50, 100)
    dv.add(f"B2:B{dv_end}")


# --- XU LY FILE TRONG HE THONG MSB (FORM MOI) ---
def create_or_fill_inside_msb_workbook(ws_src, msb_rows, strip_accents_upper: bool, inside_template_bytes=None):
    """
    Form 'Thanh toán lương trong MSB':
      Cot A (1): STT (No.)
      Cot B (2): Tai khoan thu huong (Beneficiary Account Number)
      Cot C (3): Ten tai khoan thu huong (Beneficiary Account Name)
      Cot D (4): So tien (Amount)
      Cot E (5): MSB phan hoi (MSB responded)
    """
    if inside_template_bytes:
        wb = openpyxl.load_workbook(io.BytesIO(inside_template_bytes), data_only=False)
        ws_msb, _ = find_sheet_by_name(wb, PAYMENT_INSIDE_SHEET)
        clear_sheet_rows(ws_msb, start_row=2, end_col=5)
        use_template = True
    else:
        wb = openpyxl.Workbook()
        ws_msb = wb.active
        ws_msb.title = PAYMENT_INSIDE_SHEET
        use_template = False

        headers = [
            "STT\n(No.)",
            "Tài khoản thụ hưởng\n(Beneficiary Account Number)",
            "Tên tài khoản thụ hưởng\n(Beneficiary Account Name)",
            "Số tiền\n(Amount)",
            "MSB phản hồi\n(MSB responded)",
        ]
        header_fill = PatternFill(start_color="C65911", end_color="C65911", fill_type="solid")
        header_font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws_msb.row_dimensions[1].height = 36
        for c_idx, h in enumerate(headers, start=1):
            cell = ws_msb.cell(row=1, column=c_idx, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align

        widths = [8, 30, 38, 20, 24]
        for i, w in enumerate(widths, start=1):
            ws_msb.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    border_style = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    data_font = Font(name="Times New Roman", size=11)

    written_rows = 0
    for src_row in msb_rows:
        written_rows += 1
        row_idx = written_rows + 1

        beneficiary_name = ws_src.cell(src_row, 2).value
        beneficiary_account = ws_src.cell(src_row, 3).value
        amount = ws_src.cell(src_row, 5).value

        row_data = [
            written_rows,
            to_account_string(beneficiary_account),
            format_beneficiary_name(beneficiary_name, strip_accents_upper),
            amount,
            None,
        ]

        for c_idx, val in enumerate(row_data, start=1):
            cell = ws_msb.cell(row=row_idx, column=c_idx, value=val)
            if not use_template:
                cell.font = data_font
                cell.border = border_style
            if c_idx == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 2:
                cell.number_format = "@"
            elif c_idx == 4:
                cell.number_format = "#,##0"

    return wb, written_rows


def wb_to_bytes(wb) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_zip_bytes(files) -> bytes:
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_name, file_bytes in files:
            zf.writestr(file_name, file_bytes)
    return zip_buffer.getvalue()


# --- GIAO DIEN STREAMLIT ---
st.markdown("### Công cụ tách lương và chuẩn hóa tên Ngân hàng (Form MSB mới)")
st.markdown(
    "Upload file nguồn `LUONGSOURCE.xlsx` (giữ nguyên cấu trúc cũ) và file mẫu ngoài hệ thống mới. "
    "App sẽ tự động tra cứu tên ngân hàng từ sheet **`Danh sách ngân hàng-Bank list`**."
)

col_up1, col_up2, col_up3 = st.columns(3)
with col_up1:
    source_file = st.file_uploader("1. File nguồn (LUONGSOURCE.xlsx)", type=["xlsx"])
with col_up2:
    template_outside_file = st.file_uploader(
        "2. File mẫu Ngoài MSB (để trống = lấy template.xlsx)", type=["xlsx"]
    )
with col_up3:
    template_inside_file = st.file_uploader(
        "3. File mẫu Trong MSB (tùy chọn, không có sẽ tự tạo)", type=["xlsx"]
    )

strip_accents_upper = st.checkbox(
    "Xóa dấu tiếng Việt & viết HOA Tên người hưởng (bỏ tick để giữ nguyên có dấu như form mẫu)",
    value=False,
)

if st.button("Tách dữ liệu", type="primary"):
    # 1. Doc file nguon
    try:
        source_arg = source_file if source_file else resolve_default_xlsx(SOURCE_DEFAULT)
        source_wb = openpyxl.load_workbook(source_arg, data_only=True)
    except Exception as err:
        st.error(f"Không mở được file nguồn: {err}")
        st.stop()

    # 2. Doc file template Ngoai he thong
    try:
        if template_outside_file:
            template_outside_bytes = template_outside_file.getvalue()
        else:
            template_outside_bytes = resolve_default_xlsx(TEMPLATE_OUTSIDE_DEFAULT).read_bytes()
    except Exception as err:
        st.error(f"Lỗi đọc file template Ngoài hệ thống ({TEMPLATE_OUTSIDE_DEFAULT}): {err}")
        st.stop()

    # 3. Doc file template Trong he thong (neu co)
    template_inside_bytes = None
    if template_inside_file:
        template_inside_bytes = template_inside_file.getvalue()
    else:
        default_inside_path = resolve_default_xlsx(TEMPLATE_INSIDE_DEFAULT)
        if default_inside_path.exists():
            template_inside_bytes = default_inside_path.read_bytes()

    # 4. Doc danh sach ngan hang 1 LAN DUY NHAT de toi uu toc do
    try:
        map_wb = openpyxl.load_workbook(io.BytesIO(template_outside_bytes), data_only=True)
        ws_bank_values, bank_sheet_real_name = find_sheet_by_name(map_wb, BANK_SHEET)
        bank_entries, exact_code_map = build_bank_catalog(ws_bank_values)
    except Exception as err:
        st.error(f"Lỗi đọc sheet '{BANK_SHEET}' trong file mẫu: {err}")
        st.stop()

    results = []
    unmatched_warnings = []
    output_files = []
    file_counter = 1

    # 5. Quet qua tat ca cac sheet va cac nhom/tau
    for sheet_name in source_wb.sheetnames:
        ws_current = source_wb[sheet_name]
        sections = parse_sections_from_ws(ws_current)
        if not sections:
            continue

        for sec in sections:
            if not sec["data_rows"]:
                continue

            msb_rows = []
            outside_items = []

            for src_row in sec["data_rows"]:
                bank_text = ws_current.cell(src_row, 4).value
                bank_code_hint = ws_current.cell(src_row, 10).value
                resolved_bank, is_msb, is_matched = resolve_bank_name(
                    bank_text, bank_code_hint, bank_entries, exact_code_map
                )
                if not resolved_bank or resolved_bank == "#N/A":
                    continue

                if is_msb:
                    msb_rows.append(src_row)
                else:
                    outside_items.append({"row": src_row, "bank": resolved_bank})
                    if not is_matched:
                        unmatched_warnings.append({
                            "Sheet": sheet_name,
                            "Dòng": src_row,
                            "Người hưởng": normalize_text(ws_current.cell(src_row, 2).value),
                            "Ngân hàng gốc": normalize_text(bank_text),
                            "Đang tạm điền": resolved_bank,
                        })

            # Lay ten file tu cot 6 (Noi dung) cua dong dau tien moi nhom
            first_row_idx = sec["data_rows"][0]
            raw_narrative = normalize_text(ws_current.cell(first_row_idx, 6).value)
            clean_name = clean_filename(raw_narrative)[:100]

            # Xuat file Ngoai he thong
            if outside_items:
                out_wb = openpyxl.load_workbook(io.BytesIO(template_outside_bytes), data_only=False)
                ws_payment, _ = find_sheet_by_name(out_wb, PAYMENT_OUTSIDE_SHEET)

                filled_rows = fill_outside_sheet(
                    ws_payment, ws_current, outside_items, strip_accents_upper
                )
                apply_bank_dropdown_col_b(
                    ws_payment, ws_bank_values, bank_sheet_real_name, filled_rows
                )

                out_name = f"{file_counter} {clean_name}.xlsx"
                output_files.append((out_name, wb_to_bytes(out_wb)))
                results.append({
                    "Sheet nguồn": sheet_name,
                    "Tên file xuất ra": out_name,
                    "Loại": "Ngoài hệ thống MSB",
                    "Số dòng đã điền": filled_rows,
                })
                file_counter += 1

            # Xuat file Trong he thong MSB
            if msb_rows:
                msb_wb, msb_filled = create_or_fill_inside_msb_workbook(
                    ws_current, msb_rows, strip_accents_upper, template_inside_bytes
                )
                msb_out_name = f"{file_counter} {clean_name} (TRONG HE THONG MSB).xlsx"
                output_files.append((msb_out_name, wb_to_bytes(msb_wb)))
                results.append({
                    "Sheet nguồn": sheet_name,
                    "Tên file xuất ra": msb_out_name,
                    "Loại": "Trong hệ thống MSB",
                    "Số dòng đã điền": msb_filled,
                })
                file_counter += 1

    if not output_files:
        st.error("Không tìm thấy dữ liệu hợp lệ nào (không tìm thấy dòng 'STT' ở bất cứ sheet nào).")
        st.stop()

    st.success(f"Đã tách và chuẩn hóa xong {len(output_files)} file từ tất cả các sheet.")
    st.table(results)

    if unmatched_warnings:
        st.warning(
            f"Có {len(unmatched_warnings)} dòng chưa khớp chính xác với '{BANK_SHEET}'. "
            "Hãy kiểm tra hoặc chọn lại từ Dropdown cột B:"
        )
        st.table(unmatched_warnings)

    zip_bytes = build_zip_bytes(output_files)
    st.download_button(
        label="📥 Tải toàn bộ về máy (File ZIP)",
        data=zip_bytes,
        file_name="LUONG_CHUYEN_KHOAN_TONG_HOP.zip",
        mime="application/zip",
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
            key=f"btn_{index}",
        )