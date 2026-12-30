import datetime
import io
import math
import os
import re
import subprocess
import tempfile
import zipfile
from typing import Dict, List, Optional, Tuple

import openpyxl
import pandas as pd

# Others 채널 내 보건소 코드(BILL TO / SHIP TO) 및 거래처명 기준
HEALTH_CENTER_BILL_CODES = {81033018, 81033019, 81033043, 81033064, 81033071, 86030016, 89011176}
HEALTH_CENTER_SHIP_CODES = {81032976, 81033018, 81033043, 81033056, 81033064, 81033071, 86030016, 89011176}
HEALTH_CENTER_CLIENTS = {
    "경원팜",
    "굿헬스팜",
    "뉴하이메디칼",
    "유메디칼",
    "성은약품",
    "정수메디칼",
    "이지젠",
}

_PRICE_REF_RE = re.compile(r"!?\$?[A-Z]{1,3}\$?(\d+)$")


def parse_yyyymmdd(val) -> datetime.datetime:
    """수주일자/납품일자(20261207 또는 datetime)를 datetime 객체로 변환"""
    if isinstance(val, datetime.datetime):
        return val
    if isinstance(val, datetime.date):
        return datetime.datetime(val.year, val.month, val.day)
    s = re.sub(r"[^0-9]", "", str(val))
    if len(s) >= 8:
        return datetime.datetime(int(s[:4]), int(s[4:6]), int(s[6:8]))
    return datetime.datetime.today()


def _to_int_or_none(val) -> Optional[int]:
    """숫자 또는 숫자형 문자열을 안전하게 int로 변환 (문자열/공란/오류값은 None 반환)"""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if math.isnan(val) or math.isinf(val):
            return None
        return int(round(float(val)))
    s = str(val).strip().replace(",", "")
    if not s or s.startswith("#") or s.upper() in ("X", "NONE", "NAN", "확인필요"):
        return None
    try:
        num = float(s)
        if math.isnan(num) or math.isinf(num):
            return None
        return int(round(num))
    except ValueError:
        return None


def _parse_price_cell(val):
    """공급가 셀 파싱: 숫자면 int 반환, 'X'/'x' 등 미취급 표기면 'X' 반환"""
    if val is None:
        return "X"
    if isinstance(val, (int, float)):
        if math.isnan(val) or math.isinf(val):
            return "X"
        return int(round(float(val)))
    s = str(val).strip()
    if s.upper() == "X" or s == "":
        return "X"
    num = _to_int_or_none(s)
    return num if num is not None else "X"


def _resolve_pcode(val_cell, formula_cell, price_row_to_code: Dict[int, str]) -> Optional[str]:
    """H열 상품코드 추출 (캐시값 우선, 수식 참조 행 fallback)"""
    v = val_cell.value
    if v is not None and not str(v).startswith("="):
        s = str(v).strip()
        if s:
            return s
    f = formula_cell.value
    if isinstance(f, str) and f.startswith("="):
        m = _PRICE_REF_RE.search(f.strip())
        if m:
            row_num = int(m.group(1))
            if row_num in price_row_to_code:
                return price_row_to_code[row_num]
    return None


def load_orders_from_excel(excel_bytes: bytes) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    거래처별_주문입력_및_수주업로드_약국_최종 전달본_합계고정-v2.xlsx 구조 기준:
    - 1행: 헤더, 2행: 합계 고정행(스킵), 3행~: 주문 데이터
    - ZPK_주문입력, WHS_주문입력 (D열=BILL TO, E열=센터명, F열=SHIP TO, G열=배송지명)
    - Others_주문입력 (D열=거래처명, E열=BILL TO, F열=SHIP TO, G열=배송지명)
    - Drug 공급가 (2026년 11월 1일) 시트 기준 채널별 단가 검증
    """
    wb_val = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
    wb_frm = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)

    # 1. customer 및 거래처코드 매핑
    customer_name_map: Dict[int, str] = {}
    if "customer" in wb_val.sheetnames:
        ws_cust = wb_val["customer"]
        for r in range(2, ws_cust.max_row + 1):
            c_int = _to_int_or_none(ws_cust.cell(r, 1).value)
            c_nm = ws_cust.cell(r, 2).value
            if c_int is not None and c_nm:
                customer_name_map[c_int] = str(c_nm).strip()

    ws_code = wb_val["거래처코드"]
    bill_to_name_map: Dict[int, str] = {}
    ship_to_info_map: Dict[int, Tuple[str, str]] = {}
    ship_to_count_by_bill: Dict[int, set] = {}

    for r in range(2, ws_code.max_row + 1):
        cust_nm = ws_code.cell(r, 2).value
        b_int = _to_int_or_none(ws_code.cell(r, 3).value)
        center_nm = ws_code.cell(r, 5).value
        s_int = _to_int_or_none(ws_code.cell(r, 6).value)

        if b_int is not None and cust_nm:
            c_clean = str(cust_nm).strip()
            if b_int == 86030001:
                bill_to_name_map[b_int] = "백제약품"
            elif b_int == 86049000:
                bill_to_name_map[b_int] = "지오영"
            else:
                bill_to_name_map[b_int] = c_clean

            if s_int is not None:
                ship_to_count_by_bill.setdefault(b_int, set()).add(s_int)
                ship_to_info_map[s_int] = (
                    bill_to_name_map[b_int],
                    str(center_nm or "").strip(),
                )

    # 2. Drug 공급가 (2026년 11월 1일) 시트 매핑
    price_sheet_name = next(
        (s for s in wb_val.sheetnames if s.startswith("Drug 공급가")),
        "Drug 공급가 (2026년 11월 1일)",
    )
    ws_price = wb_val[price_sheet_name]

    pack_map: Dict[str, int] = {}
    zpk_price_map: Dict[str, object] = {}
    whs_price_map: Dict[str, object] = {}
    pharm_price_map: Dict[str, object] = {}
    pub_price_map: Dict[str, object] = {}
    price_row_to_code: Dict[int, str] = {}

    for r in range(5, ws_price.max_row + 1):
        pcode_raw = ws_price.cell(r, 10).value  # J열: 상품코드
        if not pcode_raw:
            continue
        pcode_s = str(pcode_raw).strip()
        price_row_to_code[r] = pcode_s

        box_val = _to_int_or_none(ws_price.cell(r, 11).value) or _to_int_or_none(ws_price.cell(r, 4).value)
        pack_map[pcode_s] = box_val if box_val and box_val > 0 else 1

        zpk_price_map[pcode_s] = _parse_price_cell(ws_price.cell(r, 5).value)
        whs_price_map[pcode_s] = _parse_price_cell(ws_price.cell(r, 6).value)
        pharm_price_map[pcode_s] = _parse_price_cell(ws_price.cell(r, 7).value)
        pub_price_map[pcode_s] = _parse_price_cell(ws_price.cell(r, 8).value)

    # 3. 상품 마스터 매핑
    ws_prod = wb_val["상품"]
    prod_name_map: Dict[str, str] = {}
    for r in range(2, ws_prod.max_row + 1):
        pc = ws_prod.cell(r, 2).value
        pn = ws_prod.cell(r, 3).value
        if pc and pn:
            prod_name_map[str(pc).strip()] = str(pn).strip()

    # 4. 3개 주문입력 시트 순회 (2행 합계 고정행 제외, 3행부터 시작)
    order_sheets = ["WHS_주문입력", "Others_주문입력", "ZPK_주문입력"]
    records: List[dict] = []
    today_int = int(datetime.datetime.today().strftime("%Y%m%d"))
    tomorrow_int = int((datetime.datetime.today() + datetime.timedelta(days=1)).strftime("%Y%m%d"))

    for sh_name in order_sheets:
        if sh_name not in wb_val.sheetnames:
            continue
        ws_v = wb_val[sh_name]
        ws_f = wb_frm[sh_name]

        for r in range(3, ws_v.max_row + 1):
            if str(ws_v.cell(r, 1).value or "").strip() == "합계":
                continue

            pcode = _resolve_pcode(ws_v.cell(r, 8), ws_f.cell(r, 8), price_row_to_code)
            if not pcode:
                continue

            sales_qty = _to_int_or_none(ws_v.cell(r, 11).value) or 0
            promo_qty = _to_int_or_none(ws_v.cell(r, 12).value) or 0

            if sales_qty <= 0 and promo_qty <= 0:
                continue

            odt = ws_v.cell(r, 2).value
            ddt = ws_v.cell(r, 3).value
            if odt is None or isinstance(odt, str):
                odt = today_int
            if ddt is None or isinstance(ddt, str):
                ddt = tomorrow_int

            if sh_name in ("ZPK_주문입력", "WHS_주문입력"):
                bill_to = _to_int_or_none(ws_v.cell(r, 4).value)
                ship_to = _to_int_or_none(ws_v.cell(r, 6).value)
                if bill_to is None:
                    continue
                if ship_to is None:
                    ship_to = bill_to

                mapped_cust, mapped_center = ship_to_info_map.get(
                    ship_to,
                    (bill_to_name_map.get(bill_to, ""), str(ws_v.cell(r, 5).value or "").strip()),
                )
                if bill_to == 86030001:
                    cust_name = "백제약품"
                elif bill_to == 86049000:
                    cust_name = "지오영"
                else:
                    cust_name = mapped_cust or customer_name_map.get(bill_to, str(bill_to))

                ship_disp = str(ws_v.cell(r, 7).value or "").strip()
                center_name = ship_disp or customer_name_map.get(ship_to, mapped_center)
            else:
                raw_d_name = str(ws_v.cell(r, 4).value or "").strip()
                bill_to = _to_int_or_none(ws_v.cell(r, 5).value)
                ship_to = _to_int_or_none(ws_v.cell(r, 6).value)

                if bill_to is None and raw_d_name:
                    for b_k, b_v in bill_to_name_map.items():
                        if b_v == raw_d_name:
                            bill_to = b_k
                            break
                if bill_to is None:
                    continue
                if ship_to is None:
                    ship_to = bill_to

                cust_name = (
                    raw_d_name
                    or bill_to_name_map.get(bill_to)
                    or customer_name_map.get(bill_to, str(bill_to))
                )
                _, center_name = ship_to_info_map.get(ship_to, (cust_name, ""))

            if sh_name == "ZPK_주문입력" or bill_to == 86020000:
                master_price = zpk_price_map.get(pcode, "X")
            elif sh_name == "WHS_주문입력":
                master_price = whs_price_map.get(pcode, "X")
            else:
                if (
                    ship_to in HEALTH_CENTER_SHIP_CODES
                    or bill_to in HEALTH_CENTER_BILL_CODES
                    or cust_name in HEALTH_CENTER_CLIENTS
                ):
                    master_price = pub_price_map.get(pcode, "X")
                else:
                    master_price = pharm_price_map.get(pcode, "X")

            raw_price_num = _to_int_or_none(ws_v.cell(r, 13).value)
            is_invalid_x_order = False

            if raw_price_num is not None and raw_price_num > 0:
                unit_price = raw_price_num
            elif isinstance(master_price, int) and master_price > 0:
                unit_price = master_price
            else:
                unit_price = 0
                if sales_qty > 0:
                    is_invalid_x_order = True

            pack_size = _to_int_or_none(ws_v.cell(r, 10).value)
            pack_size = pack_size if (pack_size is not None and pack_size > 0) else pack_map.get(pcode, 1)
            pname = prod_name_map.get(pcode, str(ws_v.cell(r, 9).value or pcode).strip())

            is_zpk = (sh_name == "ZPK_주문입력") or (bill_to == 86020000) or (cust_name.upper() == "ZPK")

            has_multi_ship = len(ship_to_count_by_bill.get(bill_to, set())) > 1
            if bill_to in (86030001, 86049000) or has_multi_ship:
                group_key = f"{bill_to}_{ship_to}"
                ship_label = str(ws_v.cell(r, 7).value or center_name).strip()
                if bill_to == 86049000:
                    display_customer = ship_label if ship_label.startswith("지오영") else f"지오영 {ship_label}".strip()
                    file_label = display_customer.replace(" ", "_")
                elif bill_to == 86030001:
                    short_center = ship_label.replace("백제약품", "").strip() or center_name
                    display_customer = f"백제약품 ({short_center})" if short_center else "백제약품"
                    file_label = f"백제약품_{short_center}" if short_center else "백제약품"
                else:
                    display_customer = (
                        f"{cust_name} ({ship_label})"
                        if ship_label and ship_label != cust_name
                        else cust_name
                    )
                    file_label = f"{cust_name}_{ship_to}"
            else:
                group_key = f"{bill_to}_{cust_name}"
                display_customer = cust_name
                file_label = cust_name

            if sales_qty > 0:
                records.append({
                    "sheet_name": sh_name,
                    "row_num": r,
                    "group_key": group_key,
                    "is_zpk": is_zpk,
                    "is_invalid_x_order": is_invalid_x_order,
                    "bill_to": bill_to,
                    "ship_to": ship_to,
                    "cust_name": cust_name,
                    "center_name": center_name,
                    "display_customer": display_customer,
                    "file_label": file_label,
                    "order_date": odt,
                    "delivery_date": ddt,
                    "pcode": pcode,
                    "pname": pname,
                    "pack_size": pack_size,
                    "qty": sales_qty,
                    "unit_price": unit_price,
                    "amount": sales_qty * unit_price,
                    "is_promo": False,
                })

            if promo_qty > 0:
                records.append({
                    "sheet_name": sh_name,
                    "row_num": r,
                    "group_key": group_key,
                    "is_zpk": is_zpk,
                    "is_invalid_x_order": False,
                    "bill_to": bill_to,
                    "ship_to": ship_to,
                    "cust_name": cust_name,
                    "center_name": center_name,
                    "display_customer": display_customer,
                    "file_label": file_label,
                    "order_date": odt,
                    "delivery_date": ddt,
                    "pcode": pcode,
                    "pname": f"{pname} (할증분)",
                    "pack_size": pack_size,
                    "qty": promo_qty,
                    "unit_price": 0,
                    "amount": 0,
                    "is_promo": True,
                })

    df_all = pd.DataFrame(records)

    # 5. 수주업로드_서식 캐시값 교차 검증용 로드 (활성여부 Q열 == 1인 행 기준)
    ws_up = wb_val["수주업로드_서식"]
    up_rows = []
    for r in range(2, ws_up.max_row + 1):
        active_val = _to_int_or_none(ws_up.cell(r, 17).value)
        b_val = _to_int_or_none(ws_up.cell(r, 4).value)
        q_val = _to_int_or_none(ws_up.cell(r, 10).value)
        a_val = _to_int_or_none(ws_up.cell(r, 12).value) or 0
        if (active_val == 1 or (active_val is None and b_val and q_val and q_val > 0)) and b_val and q_val and q_val > 0:
            s_val = _to_int_or_none(ws_up.cell(r, 6).value) or b_val
            up_rows.append({
                "bill_to": b_val,
                "ship_to": s_val,
                "qty": q_val,
                "amount": a_val,
            })
    df_upload_cache = pd.DataFrame(up_rows)
    return df_all, df_upload_cache


def fill_statement_workbook(template_path: str, group_df: pd.DataFrame) -> Tuple[bytes, dict]:
    """단일 거래처/센터 주문 데이터로 거래명세서 엑셀 생성 및 총계 더블체크"""
    wb = openpyxl.load_workbook(template_path)
    base_ws = wb.worksheets[0]

    first_row = group_df.iloc[0]
    order_dt = parse_yyyymmdd(first_row["order_date"])
    deliv_dt = parse_yyyymmdd(first_row["delivery_date"])
    bill_to = int(first_row["bill_to"])
    display_customer = str(first_row["display_customer"])
    mmdd = deliv_dt.strftime("%m%d")

    items = group_df.to_dict("records")
    max_slots = 22
    num_pages = max(1, math.ceil(len(items) / max_slots))

    base_ws["K5"].value = None
    for r in range(15, 37):
        base_ws.cell(r, 2).value = None
        base_ws.cell(r, 3).value = None
        base_ws.cell(r, 9).value = None
        base_ws.cell(r, 10).value = None
        base_ws.cell(r, 11).value = None
        base_ws.cell(r, 12).value = None
        base_ws.cell(r, 13).value = f"=K{r}*L{r}"

    sheets_to_fill = [base_ws]
    base_ws.title = f"{display_customer[:20]}({mmdd})" if num_pages == 1 else f"{display_customer[:17]}_1({mmdd})"
    for p in range(1, num_pages):
        copied = wb.copy_worksheet(base_ws)
        copied.title = f"{display_customer[:17]}_{p+1}({mmdd})"
        sheets_to_fill.append(copied)

    written_total_qty = 0
    written_total_amount = 0

    for p_idx, ws in enumerate(sheets_to_fill):
        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1

        ws["C8"].value = order_dt
        ws["C8"].number_format = "yyyy-mm-dd"
        ws["G8"].value = deliv_dt
        ws["G8"].number_format = "yyyy-mm-dd"
        ws["M8"].value = bill_to

        ws["I10"].value = display_customer
        ws["A38"].value = f"*배송처: {display_customer}"

        chunk = items[p_idx * max_slots : (p_idx + 1) * max_slots]
        for idx, item in enumerate(chunk):
            r = 15 + idx
            qty = int(item["qty"])
            price = int(item["unit_price"])
            amt = qty * price

            ws.cell(r, 1).value = p_idx * max_slots + idx + 1
            ws.cell(r, 2).value = None
            ws.cell(r, 3).value = item["pname"]
            ws.cell(r, 9).value = int(item["pack_size"])
            ws.cell(r, 11).value = qty
            ws.cell(r, 12).value = price
            ws.cell(r, 13).value = f"=K{r}*L{r}"

            written_total_qty += qty
            written_total_amount += amt

        ws["L37"].value = "=SUM(M15:M36)"
        ws["L38"].value = "=ROUND(L37*0.1,0)"
        ws["L39"].value = "=L37+L38"

    expected_qty = int(group_df["qty"].sum())
    expected_amount = int(group_df["amount"].sum())
    has_invalid_x = bool(group_df["is_invalid_x_order"].any())
    is_matched = (expected_qty == written_total_qty) and (expected_amount == written_total_amount) and (not has_invalid_x)

    check_info = {
        "display_customer": display_customer,
        "bill_to": bill_to,
        "item_count": len(items),
        "expected_qty": expected_qty,
        "written_qty": written_total_qty,
        "expected_amount": expected_amount,
        "written_amount": written_total_amount,
        "vat": round(written_total_amount * 0.1),
        "gross_total": written_total_amount + round(written_total_amount * 0.1),
        "has_invalid_x": has_invalid_x,
        "matched": is_matched,
    }

    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue(), check_info


def convert_xlsx_to_pdf(xlsx_bytes: bytes, base_filename: str) -> bytes:
    """LibreOffice Headless로 PDF 생성"""
    with tempfile.TemporaryDirectory() as tmpdir:
        safe_name = re.sub(r'[\\/*?:"<>|]', "_", base_filename)
        xlsx_path = os.path.join(tmpdir, f"{safe_name}.xlsx")
        with open(xlsx_path, "wb") as f:
            f.write(xlsx_bytes)

        subprocess.run(
            [
                "libreoffice",
                "--headless",
                "--norestore",
                "--convert-to",
                "pdf",
                "--outdir",
                tmpdir,
                xlsx_path,
            ],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )

        pdf_path = os.path.join(tmpdir, f"{safe_name}.pdf")
        with open(pdf_path, "rb") as f:
            return f.read()


def generate_all_statements_zip(
    order_excel_bytes: bytes, template_path: str
) -> Tuple[bytes, pd.DataFrame, List[dict]]:
    """전체 거래처·센터별 거래명세서 PDF 일괄 생성 및 ZIP 반환"""
    df_all, df_upload_cache = load_orders_from_excel(order_excel_bytes)
    if df_all.empty:
        return b"", pd.DataFrame(), []

    df_target = df_all[~df_all["is_zpk"]].copy()
    if df_target.empty:
        return b"", pd.DataFrame(), []

    zip_buf = io.BytesIO()
    summary_rows: List[dict] = []
    individual_pdfs: List[dict] = []

    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for group_key, grp in df_target.groupby("group_key", sort=False):
            isolated_grp = grp.copy().reset_index(drop=True)
            xlsx_bytes, check_info = fill_statement_workbook(template_path, isolated_grp)

            if not df_upload_cache.empty:
                b_to = int(isolated_grp.iloc[0]["bill_to"])
                s_to = int(isolated_grp.iloc[0]["ship_to"])
                up_sub = df_upload_cache[
                    (df_upload_cache["bill_to"] == b_to) & (df_upload_cache["ship_to"] == s_to)
                ]
                if up_sub.empty:
                    up_sub = df_upload_cache[df_upload_cache["bill_to"] == b_to]

                if not up_sub.empty:
                    up_qty = int(up_sub["qty"].sum())
                    up_amt = int(up_sub["amount"].sum())
                    check_info["upload_sheet_qty"] = up_qty
                    check_info["upload_sheet_amount"] = up_amt
                    if up_qty != check_info["written_qty"] or up_amt != check_info["written_amount"]:
                        check_info["matched"] = False
                else:
                    check_info["upload_sheet_qty"] = check_info["expected_qty"]
                    check_info["upload_sheet_amount"] = check_info["expected_amount"]
            else:
                check_info["upload_sheet_qty"] = check_info["expected_qty"]
                check_info["upload_sheet_amount"] = check_info["expected_amount"]

            deliv_dt = parse_yyyymmdd(isolated_grp.iloc[0]["delivery_date"])
            mmdd = deliv_dt.strftime("%m%d")
            safe_label = re.sub(r'[\\/*?:"<>|]', "_", str(isolated_grp.iloc[0]["file_label"]))
            pdf_filename = f"거래명세서_{safe_label}({mmdd}).pdf"

            pdf_bytes = convert_xlsx_to_pdf(xlsx_bytes, f"거래명세서_{safe_label}({mmdd})")
            zf.writestr(pdf_filename, pdf_bytes)

            summary_rows.append(check_info)
            individual_pdfs.append({
                "filename": pdf_filename,
                "customer": check_info["display_customer"],
                "pdf_bytes": pdf_bytes,
            })

    return zip_buf.getvalue(), pd.DataFrame(summary_rows), individual_pdfs
