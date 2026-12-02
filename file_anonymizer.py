# -*- coding: utf-8 -*-
"""
Tiện ích Ẩn danh / Mã hóa thông tin nhạy cảm trên File Excel (.xlsx) và XML (.xml).

Mục đích:
- Tự động che/đổi nhất quán MST, CCCD/CMND, Tên công ty, Họ tên cá nhân/NPT, Địa chỉ,
  Email, Số điện thoại trước khi đưa file ra phân tích, chia sẻ hoặc tạo bộ dữ liệu test.
- Giữ nguyên 100% số tiền, ngày tháng, công thức Excel (=SUMIFS...) và cấu trúc thẻ XML.
"""

import json
import os
import re
import xml.etree.ElementTree as ET
from typing import Dict, List, Optional, Tuple

import openpyxl


MST_RE = re.compile(r"\b(\d{10}(?:-\d{3})?)\b")
CCCD_RE = re.compile(r"\b(\d{12})\b")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
COMPANY_PREFIX_RE = re.compile(
    r"(?i)\b(?:công\s*ty|cong\s*ty|tnhh|cổ\s*phần|co\s*phan|doanh\s*nghiệp|chi\s*nhánh|hợp\s*tác\s*xã)\b"
)

XML_MST_TAGS = {"mst", "mstnpt", "nbmst", "nmmst", "mstdlithue", "mstlket", "mstduan"}
XML_CCCD_TAGS = {"socmt", "sogiayto", "cccd", "cmnd", "sodinhdanh"}
XML_COMPANY_TAGS = {"tennnt", "tennhathau", "tendonvi", "nbten", "nmten", "tendlithue", "tenbenlket"}
XML_PERSON_TAGS = {"hovaten", "hoten", "hotennpt", "tennpt", "nguoidaidien", "tenchuho", "tennld"}
XML_ADDR_TAGS = {"dchinnt", "diachi", "nbdchi", "nmdchi", "dchiduan"}
XML_EMAIL_TAGS = {"email", "thuientu"}
XML_PHONE_TAGS = {"dienthoai", "sdt", "sodienthoai"}

EXCEL_MST_HEADERS = ("mst", "mã số thuế", "ma so thue", "mst npt")
EXCEL_CCCD_HEADERS = ("cccd", "cmnd", "số giấy tờ", "so giay to", "định danh", "cmt")
EXCEL_COMPANY_HEADERS = (
    "tên người nộp thuế", "ten nnt", "tên công ty", "ten cong ty", "tên đơn vị",
    "tên người bán", "tên người mua", "tên nhà thầu", "đối tác", "tên tổ chức",
)
EXCEL_PERSON_HEADERS = (
    "họ và tên", "ho va ten", "họ tên", "ho ten", "người phụ thuộc",
    "người đại diện", "tên cá nhân", "tên npt",
)
EXCEL_ADDR_HEADERS = ("địa chỉ", "dia chi")


class AnonymizerContext:
    """Bộ ánh xạ nhất quán giúp cùng một giá trị gốc luôn đổi ra cùng một mã giả lập."""

    def __init__(self) -> None:
        self.mst_map: Dict[str, str] = {}
        self.cccd_map: Dict[str, str] = {}
        self.company_map: Dict[str, str] = {}
        self.person_map: Dict[str, str] = {}
        self.addr_map: Dict[str, str] = {}
        self.email_map: Dict[str, str] = {}
        self.phone_map: Dict[str, str] = {}

    def mask_mst(self, raw: str) -> str:
        key = (raw or "").strip()
        if not key:
            return raw
        if key not in self.mst_map:
            idx = len(self.mst_map) + 1
            if "-" in key:
                suffix = key.split("-", 1)[1][:3].ljust(3, "0")
                self.mst_map[key] = f"0109{idx:06d}-{suffix}"
            else:
                self.mst_map[key] = f"0109{idx:06d}"
        return self.mst_map[key]

    def mask_cccd(self, raw: str) -> str:
        key = (raw or "").strip()
        if not key:
            return raw
        if key not in self.cccd_map:
            idx = len(self.cccd_map) + 1
            self.cccd_map[key] = f"001099{idx:06d}"
        return self.cccd_map[key]

    def mask_company(self, raw: str) -> str:
        key = (raw or "").strip()
        if not key:
            return raw
        if key not in self.company_map:
            idx = len(self.company_map) + 1
            self.company_map[key] = f"CONG_TY_MAU_{idx:03d}"
        return self.company_map[key]

    def mask_person(self, raw: str) -> str:
        key = (raw or "").strip()
        if not key:
            return raw
        if key not in self.person_map:
            idx = len(self.person_map) + 1
            self.person_map[key] = f"CA_NHAN_MAU_{idx:03d}"
        return self.person_map[key]

    def mask_addr(self, raw: str) -> str:
        key = (raw or "").strip()
        if not key:
            return raw
        if key not in self.addr_map:
            idx = len(self.addr_map) + 1
            self.addr_map[key] = f"DIA_CHI_MAU_{idx:03d}"
        return self.addr_map[key]

    def mask_email(self, raw: str) -> str:
        key = (raw or "").strip()
        if not key:
            return raw
        if key not in self.email_map:
            idx = len(self.email_map) + 1
            self.email_map[key] = f"anon_{idx:03d}@example.local"
        return self.email_map[key]

    def mask_phone(self, raw: str) -> str:
        key = (raw or "").strip()
        if not key:
            return raw
        if key not in self.phone_map:
            idx = len(self.phone_map) + 1
            self.phone_map[key] = f"0900{idx:06d}"
        return self.phone_map[key]

    def mask_free_text(self, text: str) -> str:
        if not text:
            return text
        out = EMAIL_RE.sub(lambda m: self.mask_email(m.group(0)), text)
        out = CCCD_RE.sub(lambda m: self.mask_cccd(m.group(0)), out)
        out = MST_RE.sub(lambda m: self.mask_mst(m.group(0)), out)
        return out

    def export_mapping(self) -> Dict[str, Dict[str, str]]:
        return {
            "mst": dict(self.mst_map),
            "cccd": dict(self.cccd_map),
            "company": dict(self.company_map),
            "person": dict(self.person_map),
            "address": dict(self.addr_map),
            "email": dict(self.email_map),
            "phone": dict(self.phone_map),
        }


def _strip_ns(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def anonymize_xml_file(
    input_path: str,
    output_path: str,
    ctx: Optional[AnonymizerContext] = None,
) -> Tuple[str, AnonymizerContext]:
    """Ẩn danh thông tin định danh trên file XML tờ khai thuế, giữ nguyên cấu trúc & số liệu."""
    ctx = ctx or AnonymizerContext()
    tree = ET.parse(input_path)
    root = tree.getroot()

    for elem in root.iter():
        if len(elem) > 0 or not elem.text or not elem.text.strip():
            continue
        tag_l = _strip_ns(elem.tag).lower()
        val = elem.text.strip()
        if tag_l in XML_MST_TAGS:
            elem.text = ctx.mask_mst(val)
        elif tag_l in XML_CCCD_TAGS:
            elem.text = ctx.mask_cccd(val)
        elif tag_l in XML_COMPANY_TAGS:
            elem.text = ctx.mask_company(val)
        elif tag_l in XML_PERSON_TAGS:
            elem.text = ctx.mask_person(val)
        elif tag_l in XML_ADDR_TAGS:
            elem.text = ctx.mask_addr(val)
        elif tag_l in XML_EMAIL_TAGS:
            elem.text = ctx.mask_email(val)
        elif tag_l in XML_PHONE_TAGS:
            elem.text = ctx.mask_phone(val)
        elif COMPANY_PREFIX_RE.search(val):
            elem.text = ctx.mask_company(val)
        else:
            elem.text = ctx.mask_free_text(val)

    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    tree.write(output_path, encoding="utf-8", xml_declaration=True)
    return output_path, ctx


def _classify_excel_column(header_text: str) -> Optional[str]:
    hl = (header_text or "").strip().lower()
    if not hl:
        return None
    if any(k in hl for k in EXCEL_MST_HEADERS):
        return "mst"
    if any(k in hl for k in EXCEL_CCCD_HEADERS):
        return "cccd"
    if any(k in hl for k in EXCEL_COMPANY_HEADERS):
        return "company"
    if any(k in hl for k in EXCEL_PERSON_HEADERS):
        return "person"
    if any(k in hl for k in EXCEL_ADDR_HEADERS):
        return "addr"
    return None


def anonymize_excel_file(
    input_path: str,
    output_path: str,
    ctx: Optional[AnonymizerContext] = None,
) -> Tuple[str, AnonymizerContext]:
    """
    Ẩn danh thông tin định danh trên file Excel (.xlsx), giữ nguyên công thức (=...),
    số tiền, ngày tháng và định dạng bảng.
    """
    ctx = ctx or AnonymizerContext()
    wb = openpyxl.load_workbook(input_path)

    for ws in wb.worksheets:
        col_roles: Dict[int, str] = {}
        # Quét 8 dòng đầu để nhận diện header cột nhạy cảm
        for r_idx in range(1, min(9, ws.max_row + 1)):
            for c_idx in range(1, ws.max_column + 1):
                val = ws.cell(r_idx, c_idx).value
                if isinstance(val, str):
                    role = _classify_excel_column(val)
                    if role and c_idx not in col_roles:
                        col_roles[c_idx] = role

        for r_idx in range(1, ws.max_row + 1):
            for c_idx in range(1, ws.max_column + 1):
                cell = ws.cell(r_idx, c_idx)
                val = cell.value
                if val is None:
                    continue
                if isinstance(val, str):
                    if val.startswith("="):
                        continue
                    role = col_roles.get(c_idx)
                    # Không che dòng tiêu đề chứa tên cột
                    if r_idx <= 8 and _classify_excel_column(val) is not None:
                        continue
                    if role == "mst":
                        cell.value = ctx.mask_mst(val)
                    elif role == "cccd":
                        cell.value = ctx.mask_cccd(val)
                    elif role == "company":
                        cell.value = ctx.mask_company(val)
                    elif role == "person":
                        cell.value = ctx.mask_person(val)
                    elif role == "addr":
                        cell.value = ctx.mask_addr(val)
                    elif COMPANY_PREFIX_RE.search(val):
                        cell.value = ctx.mask_company(val)
                    else:
                        cell.value = ctx.mask_free_text(val)

    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(output_path)
    return output_path, ctx


def anonymize_files(
    input_paths: List[str],
    output_dir: str,
    save_map_path: Optional[str] = None,
) -> Tuple[List[str], AnonymizerContext]:
    """Ẩn danh hàng loạt file .xlsx và .xml với cùng một AnonymizerContext."""
    os.makedirs(output_dir, exist_ok=True)
    ctx = AnonymizerContext()
    outputs: List[str] = []

    for p in input_paths:
        base = os.path.basename(p)
        stem, ext = os.path.splitext(base)
        out_path = os.path.join(output_dir, f"{stem}_ANON{ext}")
        ext_l = ext.lower()
        if ext_l == ".xml":
            res, _ = anonymize_xml_file(p, out_path, ctx=ctx)
            outputs.append(res)
        elif ext_l == ".xlsx":
            res, _ = anonymize_excel_file(p, out_path, ctx=ctx)
            outputs.append(res)

    if save_map_path:
        with open(save_map_path, "w", encoding="utf-8") as f:
            json.dump(ctx.export_mapping(), f, ensure_ascii=False, indent=2)

    return outputs, ctx


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Ẩn danh / Mã hóa thông tin nhạy cảm trên file Excel/XML")
    parser.add_argument("files", nargs="+", help="Danh sách file .xlsx hoặc .xml cần ẩn danh")
    parser.add_argument("-o", "--output-dir", default="anonymized_output", help="Thư mục lưu file sau ẩn danh")
    parser.add_argument("--map-json", default=None, help="Đường dẫn lưu bảng ánh xạ giải mã cục bộ (tùy chọn)")
    args = parser.parse_args()
    outs, _ = anonymize_files(args.files, args.output_dir, save_map_path=args.map_json)
    for o in outs:
        print("Đã tạo:", o)
