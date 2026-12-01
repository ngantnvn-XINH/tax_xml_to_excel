# -*- coding: utf-8 -*-
"""
Module tổng hợp Tờ khai Thuế Nhà Thầu Nước Ngoài (01/NTNN, 02/NTNN, 03/NTNN, 04/NTNN):
- Tự động phân biệt CHÍNH XÁC chuẩn mẫu theo từng thời kỳ:
    * TT103/2014 (<=2021): ct6=DT GTGT, ct7=Tỷ lệ GTGT, ct8=Thuế GTGT, ct9=DT TNDN, ct10=Tỷ lệ TNDN, ct11=Miễn giảm, ct12=Thuế TNDN, ct13=Tổng thuế
    * TT80/2021 (>=2022): ct6=Ngày thanh toán, ct7=DT GTGT, ct8=Tỷ lệ GTGT, ct9=Thuế GTGT, ct10=DT TNDN, ct11=Tỷ lệ TNDN, ct12=Miễn giảm, ct13=Thuế TNDN, ct14=Tổng thuế
    * Semantic tags (dthuTinhThueGTGT, thueGTGTPNop, dthuTinhThueTNDN, thueTNDNPNop...): đọc trực tiếp không phụ thuộc số thứ tự cột.
- Sinh 2 sheet chuẩn tương tự Thuế GTGT:
    1. 'So Thue NTNN TH': Tổng hợp toàn bộ tờ khai nhà thầu (chính thức + bổ sung) theo dòng thời gian.
    2. 'So Thue NTNN Cuoi': Chốt tờ khai hiệu lực cuối cùng theo từng kỳ/ngày phát sinh, nhóm theo từng năm
       kèm dòng 'Tổng cộng năm YYYY' (=SUM(...)) bên dưới mỗi năm để nối công thức tự động
       vào Bảng 4 (C95 Doanh thu chưa gồm GTGT, C97 GTGT NTNN, C98 TNDN NTNN) trên từng sheet năm.
"""

from __future__ import annotations

import datetime
import re
import xml.etree.ElementTree as ET
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from tax_parser import TaxDeclaration


def _strip_ns(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _to_float(val: Any) -> float:
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "")
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) <= 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _looks_like_date(text: Optional[str]) -> bool:
    if not text:
        return False
    s = text.strip()
    return bool(re.match(r"^(\d{4}[/-]\d{1,2}[/-]\d{1,2}|\d{1,2}[/-]\d{1,2}[/-]\d{4})$", s))


def _get_main_declaration_root(root: ET.Element) -> ET.Element:
    """Ưu tiên quét trong <CTieuTKhaiChinh> để tuyệt đối không đọc nhầm số liệu phụ lục KHBS."""
    for node in root.iter():
        if _strip_ns(node.tag) == "CTieuTKhaiChinh":
            return node
    return root


def _iter_non_khbs(elem: ET.Element):
    """Duyệt cây XML, bỏ qua hoàn toàn các nhánh PLuc / KHBS / ChuKyDienTu."""
    tag_l = _strip_ns(elem.tag).lower()
    if any(skip in tag_l for skip in ("khbs", "chukydientu", "pluc")):
        return
    yield elem
    for ch in elem:
        yield from _iter_non_khbs(ch)


def detect_ntnn_schema(
    root: ET.Element,
    ma_tkhai: str = "",
    mo_ta_bmau: str = "",
    ten_tkhai: str = "",
    year: Optional[int] = None,
) -> str:
    """
    Nhận diện chính xác chuẩn mẫu tờ khai Thuế Nhà Thầu Nước Ngoài (01/NTNN vs 03/NTNN, TT156/103 vs TT80):
    - 'M03_TT156' (Mẫu 03/NTNN theo TT156/2013 & TT103/2014 — ĐÚNG 9 CỘT GỐC (1)..(9=6x7-8):
      (1) Nội dung công việc, (2) Mã số thuế, (3) Hợp đồng số..ngày... tháng..., (4) Số tiền thanh toán kỳ này,
      (5) Ngày thanh toán, Thuế TNDN: (6) Doanh thu tính thuế, (7) Tỷ lệ thuế TNDN,
      (8) Số thuế được miễn giảm theo Hiệp định, (9=6x7-8) Thuế TNDN phải nộp — KHÔNG có cột GTGT!).
    - 'M03_TT80' (Mẫu 03/NTNN theo TT80/2021 — 10/11 cột chỉ có Thuế TNDN, ct4=Ngày HĐ, ct5=Số tiền TT, ct6=Ngày TT, ct7..ct10=TNDN).
    - 'M14_SHIFTED' (Mẫu 01/NTNN TT80/2021 — 15 cột: (1a), (1b), (2)..(14)).
    - 'TCT_NESTED' (Mẫu 01/NTNN TT103/2014 chuẩn XML lồng TCT/HTKK: <ThueGTGT> ct6..ct9 + <ThueTNDN> ct10..ct13, ct14).
    - 'M13_FLAT' (Mẫu 01/NTNN TT103 phẳng ct1..ct13).
    """
    scan_root = _get_main_declaration_root(root)
    all_tags: Set[str] = set()
    ct4_is_date = False
    ct5_is_date = False
    ct6_is_date = False

    for el in _iter_non_khbs(scan_root):
        t = _strip_ns(el.tag).lower()
        all_tags.add(t)
        if len(el) == 0 and el.text:
            if t in ("ct4", "ct04", "ct_4") and _looks_like_date(el.text):
                ct4_is_date = True
            elif t in ("ct5", "ct05", "ct_5") and _looks_like_date(el.text):
                ct5_is_date = True
            elif t in ("ct6", "ct06", "ct_6") and _looks_like_date(el.text):
                ct6_is_date = True

    tt80_tags = (
        "ct1a", "ct_1a", "ct01a", "ct1b", "ct_1b", "ct01b",
        "tennganhnghe", "nganhnghe", "nganhnghekd", "ten_nganh_nghe",
        "ngayhopdong", "ngayhd", "ngay_hd", "ngaykyhd",
        "tong_ct5", "tongct5", "tong_ct7", "tongct7",
    )
    meta_txt = f"{ma_tkhai or ''} {mo_ta_bmau or ''} {ten_tkhai or ''}".lower()
    ma_clean = (ma_tkhai or "").strip().upper()

    is_03_meta = (
        any(k in meta_txt for k in ("03/ntnn", "03-ntnn", "03_ntnn", "phương pháp khấu trừ, nộp thuế tndn theo tỷ lệ"))
        or ma_clean in ("71", "73", "402", "840", "846", "03/NTNN")
    )
    has_gtgt_node = any(t in all_tags for t in ("thuegtgt", "dthutinhthuegtgt", "doanhthutinhthuegtgt", "thuegtgtpnop"))
    has_ct11_to_14 = any(
        t in all_tags
        for t in ("ct11", "ct_11", "ct12", "ct_12", "ct13", "ct_13", "ct14", "ct_14", "tong_ct12", "tong_ct13", "tong_ct14", "tongct13", "tongct14")
    )
    has_ct10 = any(t in all_tags for t in ("ct10", "ct_10", "tong_ct10", "tongct10"))
    has_ct6_to_9 = any(t in all_tags for t in ("ct6", "ct06", "ct_6", "ct9", "ct09", "ct_9", "tong_ct6", "tong_ct9"))

    # 1. Nhận diện chính xác Mẫu 03/NTNN (TUYỆT ĐỐI không gộp nhầm sang 01/NTNN làm TNDN bị nhảy sang cột GTGT!)
    if is_03_meta:
        if (
            "80/2021" in meta_txt
            or ma_clean in ("840", "846")
            or any(t in all_tags for t in ("ct1a", "ct_1a", "ct11", "ct_11", "tongct11", "tong_ct11", "tong_ct5", "tong_ct10"))
            or ct4_is_date
            or ct6_is_date
        ):
            return "M03_TT80"
        return "M03_TT156"
    if not has_gtgt_node and not has_ct11_to_14:
        if not has_ct10 and has_ct6_to_9:
            return "M03_TT156"
        if (ct4_is_date or ct6_is_date) and has_ct10:
            return "M03_TT80"

    has_nested_or_14 = any(t in all_tags for t in ("thuentnn", "bkthuentnn", "thuegtgt", "thuetndn", "ct14", "ct_14", "tong_ct14"))

    # 2. Mẫu 01/NTNN theo cấu trúc thẻ thực tế trong XML:
    if ct4_is_date or ct6_is_date or any(t in all_tags for t in tt80_tags):
        return "M14_SHIFTED"
    if ct5_is_date:
        return "TCT_NESTED" if has_nested_or_14 else "M13_FLAT"
    if "80/2021" in meta_txt or ma_clean in ("884", "844", "908"):
        return "M14_SHIFTED"
    if has_nested_or_14:
        return "TCT_NESTED"
    return "M13_FLAT"


def _norm_ct_alias(tag_l: str) -> str:
    """Chuẩn hóa biến thể thẻ chỉ tiêu (ct07, ct_7, ct_07 -> ct7; ct01a, ct_1a -> ct1a)."""
    m = re.fullmatch(r"ct_?0*(\d+[a-z]?)", tag_l)
    return f"ct{m.group(1)}" if m else tag_l


def _flatten_row_leaves(row_el: ET.Element) -> Dict[str, str]:
    """Làm phẳng toàn bộ thẻ lá con cháu trong 1 dòng <ThueNTNN>, đồng thời lưu khóa 'parent.child' để tránh đè thẻ trùng tên giữa <ThueGTGT>/<ThueTNDN>/<HopDong>."""
    cmap: Dict[str, str] = {}

    def _walk(node: ET.Element, parent_tag: str = "") -> None:
        t = _strip_ns(node.tag).lower()
        t_norm = _norm_ct_alias(t)
        if len(node) == 0:
            if node.text and node.text.strip():
                val = node.text.strip()
                if t not in cmap:
                    cmap[t] = val
                if t_norm not in cmap:
                    cmap[t_norm] = val
                if parent_tag:
                    pk = f"{parent_tag}.{t}"
                    if pk not in cmap:
                        cmap[pk] = val
                    pk_norm = f"{parent_tag}.{t_norm}"
                    if pk_norm not in cmap:
                        cmap[pk_norm] = val
        else:
            for ch in node:
                _walk(ch, t)

    _walk(row_el)
    return cmap


def extract_ntnn_contract_rows_from_xml_root(
    root: ET.Element,
    ma_tkhai: str = "",
    mo_ta_bmau: str = "",
    ten_tkhai: str = "",
    year: Optional[int] = None,
) -> List[Dict[str, Any]]:
    """
    Bóc tách NGUYÊN BẢN CHI TIẾT TỪNG DÒNG HỢP ĐỒNG / NHÀ THẦU trên tờ khai 01/NTNN
    (hỗ trợ trọn vẹn cấu trúc lồng <BKThueNTNN>/<ThueNTNN>/<ThueGTGT>+<ThueTNDN> chuẩn TCT/HTKK/TaxOnline,
    cấu trúc phẳng M13_FLAT, M14_SHIFTED và thẻ ngữ nghĩa).
    """
    scan_root = _get_main_declaration_root(root)
    schema = detect_ntnn_schema(root, ma_tkhai=ma_tkhai, mo_ta_bmau=mo_ta_bmau, ten_tkhai=ten_tkhai, year=year)

    def _pick_str(cmap: Dict[str, str], keys: Tuple[str, ...]) -> str:
        for k in keys:
            if k in cmap and cmap[k]:
                return cmap[k]
        return ""

    def _pick_num(cmap: Dict[str, str], keys: Tuple[str, ...]) -> float:
        for k in keys:
            if k in cmap and cmap[k]:
                return _to_float(cmap[k])
        return 0.0

    # 1. Tìm đúng các node dòng hợp đồng (ưu tiên <ThueNTNN> trong <BKThueNTNN>, hoặc <CTietTKhaiChinh>)
    candidate_row_els: List[ET.Element] = []
    _known_row_tags = (
        "thuentnn", "ctiettkhaichinh", "ctietthuentnn", "chitietthuentnn",
        "ctietntnn", "chitietntnn", "chitiet", "ctiet", "row", "dong",
    )
    for el in _iter_non_khbs(scan_root):
        t = _strip_ns(el.tag).lower()
        if t in _known_row_tags:
            candidate_row_els.append(el)

    # Nếu XML dùng tên node lặp khác -> tự dò các node chứa thẻ chỉ tiêu ct* / ngữ nghĩa (kể cả lồng trong <ThueGTGT>/<ThueTNDN>/<HopDong>)
    if not candidate_row_els:
        _skip_container_tags = {"ctieutkhaichinh", "bkthuentnn", "bkethuentnn", "bangke", "thuegtgt", "thuetndn", "hopdong"}
        _row_marker_tags = {
            "ct1", "ct1a", "ct1b", "ct2", "ct3", "ct4", "ct5", "ct6",
            "ct7", "ct8", "ct9", "ct10", "ct11", "ct12", "ct13", "ct14",
            "tennhathau", "tenntnn", "mstnhathau", "mstntnn", "sohopdong",
            "sotienthanhtoankynay", "sotienthanhtoan", "doanhthuchuagomgtgt",
            "dthutinhthuegtgt", "dthutinhthuetndn", "thuegtgtpnop", "thuetndnpnop",
        }
        for el in _iter_non_khbs(scan_root):
            t = _strip_ns(el.tag).lower()
            if t in _skip_container_tags or len(el) == 0:
                continue
            cmap_sub = _flatten_row_leaves(el)
            if any(k.startswith("tong_") or k.endswith("_tong") for k in cmap_sub):
                continue
            if any(k in cmap_sub for k in _row_marker_tags):
                candidate_row_els.append(el)

    # Nếu XML không bọc dòng lặp riêng mà đặt thẳng các thẻ ct1a..ct14 / ct1..ct13 ngay dưới <CTieuTKhaiChinh>
    if not candidate_row_els and scan_root is not None:
        cmap_root = _flatten_row_leaves(scan_root)
        cmap_no_tot = {k: v for k, v in cmap_root.items() if not (k.startswith("tong_") or k.endswith("_tong"))}
        if any(k in cmap_no_tot for k in ("ct1", "ct1a", "ct4", "ct5", "ct6", "ct7", "ct9", "ct10", "ct13", "ct14", "dthutinhthuegtgt", "dthutinhthuetndn")):
            candidate_row_els.append(scan_root)

    sem_fin_keys = {
        "doanhthuchuagomgtgt", "dthuchuagtgt", "dthuchuabaogomthuegtgt",
        "sotienthanhtoankynay", "sotienthanhtoan",
        "dthutinhthuegtgt", "doanhthutinhthuegtgt", "doanhthugtgt",
        "thuegtgtpnop", "thuegtgtphainop", "sothuegtgt",
        "dthutinhthuetndn", "doanhthutinhthuetndn", "doanhthutndn",
        "thuetndnpnop", "thuetndnphainop", "sothuetndn",
    }

    rows: List[Dict[str, Any]] = []
    for row_el in candidate_row_els:
        cmap = _flatten_row_leaves(row_el)
        if not cmap:
            continue
        if row_el is scan_root:
            cmap = {k: v for k, v in cmap.items() if not (k.startswith("tong_") or k.endswith("_tong"))}
        elif any(k.startswith("tong_") or k.endswith("_tong") for k in cmap.keys()):
            continue

        is_sem = any(k in cmap for k in sem_fin_keys)
        ten_nganh_nghe = ""
        ngay_hd = ""
        if is_sem:
            noi_dung = _pick_str(cmap, ("tennhathau", "tenntnn", "ten_ntnn", "tennhathaunuocngoai", "noidungcongviec", "noidung", "tenhhdv", "ct1a", "ct_1a", "ct01a", "ct1", "ct01"))
            ten_nganh_nghe = _pick_str(cmap, ("tennganhnghe", "nganhnghe", "nganhnghekd", "ten_nganh_nghe", "ct1b", "ct_1b", "ct01b"))
            mst_nt = _pick_str(cmap, ("mstnhathau", "mstntnn", "mst_ntnn", "masothue", "ct2", "ct02"))
            hop_dong = _pick_str(cmap, ("sohopdong", "sohd", "so_hd", "hopdong.so", "hopdong", "ct3", "ct03"))
            ngay_hd = _pick_str(cmap, ("ngayhopdong", "ngayhd", "ngay_hd", "ngaykyhd", "hopdong.ngay", "ct4", "ct04"))
            if ngay_hd and not _looks_like_date(ngay_hd) and schema not in ("M14_SHIFTED", "M03_TT80"):
                ngay_hd = ""
            dt_chua = _pick_num(cmap, ("sotienthanhtoankynay", "sotienthanhtoan", "doanhthuchuagomgtgt", "dthuchuagtgt", "dthuchuabaogomthuegtgt", "doanhthuchuabaogomthuegtgt", "dthu_chua_gtgt", "ct5" if schema in ("M14_SHIFTED", "M03_TT80") else "ct4", "ct05" if schema in ("M14_SHIFTED", "M03_TT80") else "ct04"))
            ngay_tt = _pick_str(cmap, ("ngaythanhtoan", "ngaytt", "ngay_tt", "ct6" if schema in ("M14_SHIFTED", "M03_TT80") else "ct5", "ct06" if schema in ("M14_SHIFTED", "M03_TT80") else "ct05"))

            # Hỗ trợ fallback về thẻ ct* đúng theo schema khi XML trộn thẻ ngữ nghĩa + thẻ ct*!
            if schema in ("M03_TT156", "M03_TT80"):
                dt_g, tl_g, th_g = 0.0, 0.0, 0.0
                dt_t = _pick_num(cmap, ("dthutinhthuetndn", "doanhthutinhthuetndn", "doanhthutndn", "thuetndn.doanhthutinhthue", "thuetndn.dthutinhthue", "doanhthutinhthue", "dthutinhthue", "ct7" if schema == "M03_TT80" else "ct6"))
                tl_t = _pick_num(cmap, ("tyletndn", "tylethuetndn", "tyletinhthuetndn", "thuesuattndn", "thuetndn.tyle", "ct8" if schema == "M03_TT80" else "ct7"))
                mg_t = _pick_num(cmap, ("thuemiengiam", "sothuemiengiam", "sothueduocmiengiam", "sothueduocmiengiamtheohiepdinh", "miengiam", "thuetndn.miengiam", "ct9" if schema == "M03_TT80" else "ct8"))
                th_t = _pick_num(cmap, ("thuetndnpnop", "thuetndnphainop", "sothuetndn", "thuetndn", "thuetndn.sothuepnop", "ct10" if schema == "M03_TT80" else "ct9"))
                tot = _pick_num(cmap, ("tongthuepnop", "tongthuephainop", "tongsothuepnop", "tongthue")) or th_t
                row_schema = schema
            else:
                is_shifted = schema == "M14_SHIFTED" or bool(ten_nganh_nghe) or bool(ngay_hd)
                dt_g = _pick_num(cmap, ("dthutinhthuegtgt", "doanhthutinhthuegtgt", "doanhthugtgt", "thuegtgt.doanhthutinhthue", "thuegtgt.dthutinhthue", "ct7" if is_shifted else "ct6"))
                tl_g = _pick_num(cmap, ("tylegtgt", "tyletinhthuegtgt", "thuesuatgtgt", "thuegtgt.tyle", "ct8" if is_shifted else "ct7"))
                th_g = _pick_num(cmap, ("thuegtgtpnop", "thuegtgtphainop", "sothuegtgt", "thuegtgt", "thuegtgt.sothuepnop", "ct9" if (is_shifted or schema == "TCT_NESTED") else "ct8"))
                dt_t = _pick_num(cmap, ("dthutinhthuetndn", "doanhthutinhthuetndn", "doanhthutndn", "thuetndn.doanhthutinhthue", "thuetndn.dthutinhthue", "ct10" if (is_shifted or schema == "TCT_NESTED") else "ct9"))
                tl_t = _pick_num(cmap, ("tyletndn", "tylethuetndn", "tyletinhthuetndn", "thuesuattndn", "thuetndn.tyle", "ct11" if (is_shifted or schema == "TCT_NESTED") else "ct10"))
                mg_t = _pick_num(cmap, ("thuemiengiam", "sothuemiengiam", "sothueduocmiengiam", "sothueduocmiengiamtheohiepdinh", "miengiam", "thuetndn.miengiam", "ct12" if (is_shifted or schema == "TCT_NESTED") else "ct11"))
                th_t = _pick_num(cmap, ("thuetndnpnop", "thuetndnphainop", "sothuetndn", "thuetndn", "thuetndn.sothuepnop", "ct13" if (is_shifted or schema == "TCT_NESTED") else "ct12"))
                tot = _pick_num(cmap, ("tongthuepnop", "tongthuephainop", "tongsothuepnop", "tongthue", "ct14" if (is_shifted or schema == "TCT_NESTED") else "ct13"))
                row_schema = "M14_SHIFTED" if is_shifted else "Semantic"
        elif schema == "M03_TT156":
            # Chuẩn NGUYÊN BẢN 100% Mẫu 03/NTNN (9 cột (1)..(9=6x7-8)):
            # (1) Nội dung công việc, (2) Mã số thuế, (3) Hợp đồng số..ngày... tháng...,
            # (4) Số tiền thanh toán kỳ này, (5) Ngày thanh toán,
            # Thuế TNDN: (6) Doanh thu tính thuế, (7) Tỷ lệ thuế TNDN, (8) Số thuế được miễn giảm theo Hiệp định, (9=6x7-8) Thuế TNDN phải nộp
            noi_dung = _pick_str(cmap, ("ct1", "ct01", "ct_1", "noidungcongviec", "noidung"))
            mst_nt = _pick_str(cmap, ("ct2", "ct02", "ct_2", "mstnhathau", "masothue"))
            hop_dong = _pick_str(cmap, ("ct3", "ct03", "ct_3", "sohopdong", "hopdong"))
            dt_chua = _pick_num(cmap, ("ct4", "ct04", "ct_4", "sotienthanhtoankynay"))
            ngay_tt = _pick_str(cmap, ("ct5", "ct05", "ct_5", "ngaythanhtoan"))
            dt_g = 0.0
            tl_g = 0.0
            th_g = 0.0
            dt_t = _pick_num(cmap, ("ct6", "ct06", "ct_6", "thuetndn.ct6"))
            tl_t = _pick_num(cmap, ("ct7", "ct07", "ct_7", "thuetndn.ct7"))
            mg_t = _pick_num(cmap, ("ct8", "ct08", "ct_8", "thuetndn.ct8"))
            th_t = _pick_num(cmap, ("ct9", "ct09", "ct_9", "thuetndn.ct9"))
            tot = th_t
            row_schema = "M03_TT156"
        elif schema == "M03_TT80":
            # Chuẩn NGUYÊN BẢN 100% Mẫu 03/NTNN theo TT80/2021 (maTKhai=840 HTKK 5.x):
            # (1a) ct1a=Nội dung công việc, (1b) ct1b=Ngành nghề, (2) ct2=MST, (3) ct3,
            # (4) ct4=Hợp đồng Số, (5) ct5=Ngày HĐ, (6) ct6=Số tiền thanh toán kỳ này, (7) ct7=Ngày thanh toán,
            # Thuế TNDN: (8) ct8=DT tính thuế, (9) ct9=Tỷ lệ TNDN, (10) ct10=Miễn giảm, (11=8x9-10) ct11=Thuế TNDN phải nộp
            noi_dung = _pick_str(cmap, ("ct1a", "ct_1a", "ct01a", "ct1", "ct01", "ct_1", "noidungcongviec", "noidung"))
            ten_nganh_nghe = _pick_str(cmap, ("ct1b", "ct_1b", "ct01b", "tennganhnghe"))
            mst_nt = _pick_str(cmap, ("ct2", "ct02", "ct_2", "mstnhathau", "mstntnn"))
            is_840_layout = (
                "ct11" in cmap
                or "thuetndn.ct8" in cmap
                or _looks_like_date(_pick_str(cmap, ("ct7",)))
                or _looks_like_date(_pick_str(cmap, ("ct5",)))
            )
            dt_g = 0.0
            tl_g = 0.0
            th_g = 0.0
            if is_840_layout:
                hop_dong = _pick_str(cmap, ("ct4", "ct04", "ct_4", "sohopdong", "ct3", "ct03"))
                ngay_hd = _pick_str(cmap, ("ct5", "ct05", "ct_5", "ngayhopdong"))
                dt_chua = _pick_num(cmap, ("ct6", "ct06", "ct_6", "sotienthanhtoankynay"))
                ngay_tt = _pick_str(cmap, ("ct7", "ct07", "ct_7", "ngaythanhtoan"))
                dt_t = _pick_num(cmap, ("ct8", "ct08", "ct_8", "thuetndn.ct8", "dthutinhthuetndn"))
                tl_t = _pick_num(cmap, ("ct9", "ct09", "ct_9", "thuetndn.ct9", "tyletndn"))
                mg_t = _pick_num(cmap, ("ct10", "ct_10", "thuetndn.ct10", "thuemiengiam"))
                th_t = _pick_num(cmap, ("ct11", "ct_11", "thuetndn.ct11", "thuetndnpnop"))
            else:
                hop_dong = _pick_str(cmap, ("ct3", "ct03", "ct_3", "sohopdong"))
                ngay_hd = _pick_str(cmap, ("ct4", "ct04", "ct_4", "ngayhopdong"))
                dt_chua = _pick_num(cmap, ("ct5", "ct05", "ct_5", "sotienthanhtoankynay"))
                ngay_tt = _pick_str(cmap, ("ct6", "ct06", "ct_6", "ngaythanhtoan"))
                dt_t = _pick_num(cmap, ("ct7", "ct07", "ct_7", "dthutinhthuetndn"))
                tl_t = _pick_num(cmap, ("ct8", "ct08", "ct_8", "tyletndn"))
                mg_t = _pick_num(cmap, ("ct9", "ct09", "ct_9", "thuemiengiam"))
                th_t = _pick_num(cmap, ("ct10", "ct_10", "thuetndnpnop"))
            tot = th_t
            row_schema = "M03_TT80"
        elif schema == "TCT_NESTED":
            # Chuẩn XML chính thức TT103/2014 (13 cột):
            # ct1=Nội dung, ct2=MST, ct3=Hợp đồng, ct4=DT chưa gồm GTGT, ct5=Ngày thanh toán,
            # ThueGTGT: ct6=DT GTGT, ct7=Tỷ lệ GTGT, ct8=nil, ct9=Thuế GTGT,
            # ThueTNDN: ct10=DT TNDN, ct11=Tỷ lệ TNDN, ct12=Miễn giảm, ct13=Thuế TNDN, ct14=Tổng thuế
            noi_dung = _pick_str(cmap, ("ct1", "ct01", "ct_1", "ct1a", "ct1b", "noidung"))
            mst_nt = _pick_str(cmap, ("ct2", "ct02", "ct_2", "mstnhathau"))
            hop_dong = _pick_str(cmap, ("ct3", "ct03", "ct_3", "sohopdong"))
            dt_chua = _pick_num(cmap, ("ct4", "ct04", "ct_4"))
            ngay_tt = _pick_str(cmap, ("ct5", "ct05", "ct_5", "ngaythanhtoan"))
            dt_g = _pick_num(cmap, ("ct6", "ct06", "ct_6"))
            tl_g = _pick_num(cmap, ("ct7", "ct07", "ct_7"))
            th_g = _pick_num(cmap, ("ct9", "ct09", "ct_9"))
            dt_t = _pick_num(cmap, ("ct10", "ct_10"))
            tl_t = _pick_num(cmap, ("ct11", "ct_11"))
            mg_t = _pick_num(cmap, ("ct12", "ct_12"))
            th_t = _pick_num(cmap, ("ct13", "ct_13"))
            tot = _pick_num(cmap, ("ct14", "ct_14"))
            row_schema = "TCT_NESTED"
        elif schema == "M14_SHIFTED":
            # Chuẩn mẫu TT80/2021 (15 cột: (1a), (1b), (2)..(14)) — tuyệt đối không rơi nhầm sang cột kế bên!
            noi_dung = _pick_str(cmap, ("ct1a", "ct_1a", "ct01a", "tennhathau", "tenntnn", "ct1", "ct01", "ct_1", "noidung"))
            ten_nganh_nghe = _pick_str(cmap, ("ct1b", "ct_1b", "ct01b", "tennganhnghe", "nganhnghe", "nganhnghekd"))
            mst_nt = _pick_str(cmap, ("ct2", "ct02", "ct_2", "mstnhathau", "mstntnn", "mst_ntnn"))
            hop_dong = _pick_str(cmap, ("ct3", "ct03", "ct_3", "sohopdong", "sohd", "so_hd", "hopdong.so"))
            ngay_hd = _pick_str(cmap, ("ct4", "ct04", "ct_4", "ngayhopdong", "ngayhd", "ngay_hd", "hopdong.ngay"))
            dt_chua = _pick_num(cmap, ("ct5", "ct05", "ct_5", "doanhthuchuagomgtgt", "dthuchuagtgt"))
            ngay_tt = _pick_str(cmap, ("ct6", "ct06", "ct_6", "ngaythanhtoan", "ngaytt"))
            dt_g = _pick_num(cmap, ("ct7", "ct07", "ct_7", "dthutinhthuegtgt"))
            tl_g = _pick_num(cmap, ("ct8", "ct08", "ct_8", "tylegtgt"))
            th_g = _pick_num(cmap, ("ct9", "ct09", "ct_9", "thuegtgtpnop"))
            dt_t = _pick_num(cmap, ("ct10", "ct_10", "dthutinhthuetndn"))
            tl_t = _pick_num(cmap, ("ct11", "ct_11", "tyletndn"))
            mg_t = _pick_num(cmap, ("ct12", "ct_12", "thuemiengiam"))
            th_t = _pick_num(cmap, ("ct13", "ct_13", "thuetndnpnop"))
            tot = _pick_num(cmap, ("ct14", "ct_14", "tongthuepnop"))
            row_schema = "M14_SHIFTED"
        else:  # M13_FLAT
            noi_dung = _pick_str(cmap, ("ct1", "ct01", "ct_1", "ct1a", "ct1b", "noidung"))
            mst_nt = _pick_str(cmap, ("ct2", "ct02", "ct_2", "mstnhathau"))
            hop_dong = _pick_str(cmap, ("ct3", "ct03", "ct_3", "sohopdong"))
            dt_chua = _pick_num(cmap, ("ct4", "ct04", "ct_4"))
            ngay_tt = _pick_str(cmap, ("ct5", "ct05", "ct_5", "ngaythanhtoan"))
            dt_g = _pick_num(cmap, ("ct6", "ct06", "ct_6"))
            tl_g = _pick_num(cmap, ("ct7", "ct07", "ct_7"))
            th_g = _pick_num(cmap, ("ct8", "ct08", "ct_8"))
            dt_t = _pick_num(cmap, ("ct9", "ct09", "ct_9"))
            tl_t = _pick_num(cmap, ("ct10", "ct_10"))
            mg_t = _pick_num(cmap, ("ct11", "ct_11"))
            th_t = _pick_num(cmap, ("ct12", "ct_12"))
            tot = _pick_num(cmap, ("ct13", "ct_13"))
            row_schema = "M13_FLAT"

        if dt_chua == 0 and dt_g == 0 and th_g == 0 and dt_t == 0 and th_t == 0 and not noi_dung and not hop_dong:
            continue
        if tot == 0:
            tot = th_g + th_t
        rows.append({
            "noi_dung": noi_dung,
            "ten_nganh_nghe": ten_nganh_nghe,
            "mst_nt": mst_nt,
            "hop_dong": hop_dong,
            "ngay_hd": ngay_hd,
            "dt_chua_gtgt": dt_chua,
            "ngay_tt": ngay_tt,
            "dt_gtgt": dt_g,
            "ty_le_gtgt": tl_g,
            "thue_gtgt": th_g,
            "dt_tndn": dt_t,
            "ty_le_tndn": tl_t,
            "mien_giam": mg_t,
            "thue_tndn": th_t,
            "tong_thue": tot,
            "schema": row_schema,
        })

    return rows


def extract_ntnn_totals_from_xml_root(
    root: ET.Element,
    ma_tkhai: str = "",
    mo_ta_bmau: str = "",
    ten_tkhai: str = "",
    year: Optional[int] = None,
) -> Dict[str, Any]:
    """
    Trích xuất chính xác các chỉ tiêu tổng cộng của tờ khai 01/NTNN:
    - Ưu tiên đọc thẻ tổng cộng (tong_ct6, tong_ct9, tong_ct10, tong_ct13, tong_ct14)
      và cộng chính xác dt_chua_gtgt (ct4) từ các dòng hợp đồng <ThueNTNN> (vì XML TCT không có thẻ tong_ct4).
    """
    scan_root = _get_main_declaration_root(root)
    schema = detect_ntnn_schema(root, ma_tkhai=ma_tkhai, mo_ta_bmau=mo_ta_bmau, ten_tkhai=ten_tkhai, year=year)
    contract_rows = extract_ntnn_contract_rows_from_xml_root(
        root, ma_tkhai=ma_tkhai, mo_ta_bmau=mo_ta_bmau, ten_tkhai=ten_tkhai, year=year
    )

    total_map: Dict[str, Any] = {
        "dt_chua_gtgt": 0.0,
        "dt_gtgt": 0.0,
        "thue_gtgt": 0.0,
        "dt_tndn": 0.0,
        "thue_tndn": 0.0,
        "tong_thue": 0.0,
        "schema": contract_rows[0]["schema"] if contract_rows else schema,
    }

    if schema == "M03_TT156":
        tot_dt_chua = {"tongct4", "tong_ct4", "tong_ct04", "ct4_tong", "tongsotienthanhtoan"}
        tot_dt_g: Set[str] = set()
        tot_th_g: Set[str] = set()
        tot_dt_t = {"tongct6", "tong_ct6", "tong_ct06", "ct6_tong", "tongdoanhthutndn", "tongdthutinhthuetndn"}
        tot_th_t = {"tongct9", "tong_ct9", "tong_ct09", "ct9_tong", "tongthuetndn", "tongthuetndnpnop"}
        tot_all = {"tongct9", "tong_ct9", "tong_ct09", "ct9_tong", "tongthuepnop", "tongthuephainop"}
    elif schema == "M03_TT80":
        tot_dt_chua = {"tongct6", "tong_ct6", "tong_ct06", "ct6_tong", "tong_ct5", "tongct5", "tong_ct05", "ct5_tong", "tongsotienthanhtoan"}
        tot_dt_g = set()
        tot_th_g = set()
        tot_dt_t = {"tongct8", "tong_ct8", "tong_ct08", "ct8_tong", "tong_ct7", "tongct7", "tong_ct07", "ct7_tong", "tongdoanhthutndn", "tongdthutinhthuetndn"}
        tot_th_t = {"tongct11", "tong_ct11", "ct11_tong", "tong_ct10", "tongct10", "ct10_tong", "tongthuetndn", "tongthuetndnpnop"}
        tot_all = {"tongct11", "tong_ct11", "ct11_tong", "tong_ct10", "tongct10", "ct10_tong", "tongthuepnop", "tongthuephainop"}
    elif schema == "TCT_NESTED":
        tot_dt_chua = {"tong_ct4", "tong_ct04", "ct4_tong", "tongdoanhthuchuagomgtgt"}
        tot_dt_g = {"tong_ct6", "tong_ct06", "ct6_tong", "tongdoanhthugtgt", "tongdthutinhthuegtgt"}
        tot_th_g = {"tong_ct9", "tong_ct09", "ct9_tong", "tongthuegtgt", "tongthuegtgtpnop"}
        tot_dt_t = {"tong_ct10", "ct10_tong", "tongdoanhthutndn", "tongdthutinhthuetndn"}
        tot_th_t = {"tong_ct13", "ct13_tong", "tongthuetndn", "tongthuetndnpnop"}
        tot_all = {"tong_ct14", "ct14_tong", "tongthuepnop", "tongthuephainop", "tongcong"}
    elif schema == "M14_SHIFTED":
        tot_dt_chua = {"tong_ct5", "tongct5", "tong_ct05", "ct5_tong", "tongdoanhthuchuagomgtgt", "tongdthuchuagtgt", "tongdthuchuabaogomthuegtgt"}
        tot_dt_g = {"tong_ct7", "tongct7", "tong_ct07", "ct7_tong", "tongdoanhthugtgt", "tongdthutinhthuegtgt"}
        tot_th_g = {"tong_ct9", "tongct9", "tong_ct09", "ct9_tong", "tongthuegtgt", "tongthuegtgtpnop"}
        tot_dt_t = {"tong_ct10", "tongct10", "ct10_tong", "tongdoanhthutndn", "tongdthutinhthuetndn"}
        tot_th_t = {"tong_ct13", "tongct13", "ct13_tong", "tongthuetndn", "tongthuetndnpnop"}
        tot_all = {"tong_ct14", "tongct14", "ct14_tong", "tongthuepnop", "tongthuephainop", "tongcong"}
    else:  # M13_FLAT
        tot_dt_chua = {"tong_ct4", "tong_ct04", "ct4_tong", "tongdoanhthuchuagomgtgt"}
        tot_dt_g = {"tong_ct6", "tong_ct06", "ct6_tong", "tongdoanhthugtgt", "tongdthutinhthuegtgt"}
        tot_th_g = {"tong_ct8", "tong_ct08", "ct8_tong", "tongthuegtgt", "tongthuegtgtpnop"}
        tot_dt_t = {"tong_ct9", "tong_ct09", "ct9_tong", "tongdoanhthutndn", "tongdthutinhthuetndn"}
        tot_th_t = {"tong_ct12", "ct12_tong", "tongthuetndn", "tongthuetndnpnop"}
        tot_all = {"tong_ct13", "ct13_tong", "tongthuepnop", "tongthuephainop", "tongcong"}

    for el in _iter_non_khbs(scan_root):
        if len(el) > 0 or not el.text or not el.text.strip():
            continue
        t = _strip_ns(el.tag).lower()
        v = _to_float(el.text)
        if v == 0:
            continue
        if t in tot_dt_chua and total_map["dt_chua_gtgt"] == 0:
            total_map["dt_chua_gtgt"] = v
        elif t in tot_dt_g and total_map["dt_gtgt"] == 0:
            total_map["dt_gtgt"] = v
        elif t in tot_th_g and total_map["thue_gtgt"] == 0:
            total_map["thue_gtgt"] = v
        elif t in tot_dt_t and total_map["dt_tndn"] == 0:
            total_map["dt_tndn"] = v
        elif t in tot_th_t and total_map["thue_tndn"] == 0:
            total_map["thue_tndn"] = v
        elif t in tot_all and total_map["tong_thue"] == 0:
            total_map["tong_thue"] = v

    # Cộng từ các dòng chi tiết hợp đồng cho mọi chỉ tiêu chưa có thẻ tong_ct* (đặc biệt là dt_chua_gtgt / ct4!)
    if contract_rows:
        if total_map["dt_chua_gtgt"] == 0:
            total_map["dt_chua_gtgt"] = sum(r["dt_chua_gtgt"] for r in contract_rows)
        if total_map["dt_gtgt"] == 0:
            total_map["dt_gtgt"] = sum(r["dt_gtgt"] for r in contract_rows)
        if total_map["thue_gtgt"] == 0:
            total_map["thue_gtgt"] = sum(r["thue_gtgt"] for r in contract_rows)
        if total_map["dt_tndn"] == 0:
            total_map["dt_tndn"] = sum(r["dt_tndn"] for r in contract_rows)
        if total_map["thue_tndn"] == 0:
            total_map["thue_tndn"] = sum(r["thue_tndn"] for r in contract_rows)
        if total_map["tong_thue"] == 0:
            total_map["tong_thue"] = sum(r["tong_thue"] for r in contract_rows)

    if total_map["tong_thue"] == 0:
        total_map["tong_thue"] = total_map["thue_gtgt"] + total_map["thue_tndn"]

    return total_map


def get_ntnn_metrics(d: TaxDeclaration) -> Dict[str, Any]:
    """Lấy các chỉ tiêu tài chính nguyên bản của 1 tờ khai NTNN (ưu tiên từ indicators đã trích xuất từ XML gốc)."""
    ind = d.indicators or {}
    dt_chua = _to_float(ind.get("_ntnn_dt_chua_gtgt"))
    dt_g = _to_float(ind.get("_ntnn_dt_gtgt"))
    th_g = _to_float(ind.get("_ntnn_thue_gtgt"))
    dt_t = _to_float(ind.get("_ntnn_dt_tndn"))
    th_t = _to_float(ind.get("_ntnn_thue_tndn"))
    tot = _to_float(ind.get("_ntnn_tong_thue"))
    schema = str(ind.get("_ntnn_schema") or "")

    if dt_chua == 0 and dt_g == 0 and th_g == 0 and dt_t == 0 and th_t == 0:
        if d.file_path and d.file_path.lower().endswith(".xml"):
            try:
                tree = ET.parse(d.file_path)
                m = extract_ntnn_totals_from_xml_root(
                    tree.getroot(),
                    ma_tkhai=d.ma_tkhai,
                    mo_ta_bmau=d.mo_ta_bmau,
                    ten_tkhai=d.ten_tkhai,
                    year=d.year,
                )
                dt_chua = float(m["dt_chua_gtgt"])
                dt_g = float(m["dt_gtgt"])
                th_g = float(m["thue_gtgt"])
                dt_t = float(m["dt_tndn"])
                th_t = float(m["thue_tndn"])
                tot = float(m["tong_thue"])
                schema = str(m.get("schema") or "")
            except Exception:
                pass

    if tot == 0:
        tot = th_g + th_t
    return {
        "dt_chua_gtgt": dt_chua,
        "dt_gtgt": dt_g,
        "thue_gtgt": th_g,
        "dt_tndn": dt_t,
        "thue_tndn": th_t,
        "tong_thue": tot,
        "schema": schema or "M13",
    }


def _sort_key_ntnn(d: TaxDeclaration) -> Tuple[int, datetime.date, str, int, datetime.date, str]:
    yr = d.year or (d.tu_ngay.year if d.tu_ngay else (d.ngay_lap.year if d.ngay_lap else 0))
    tn = d.tu_ngay or datetime.date.min
    try:
        lan = int(d.so_lan) if d.so_lan not in (None, "") else 0
    except (ValueError, TypeError):
        lan = 0
    nl = d.ngay_lap or datetime.date.min
    return (yr, tn, d.ky_kkhai or "", lan, nl, d.file_name or "")


def is_ntnn_per_occurrence(d: TaxDeclaration) -> bool:
    """
    Phân biệt tờ khai Thuế Nhà Thầu kê khai theo LẦN PHÁT SINH (THEO NGÀY) với kê khai theo THÁNG/QUÝ/NĂM:
    - Trả về True (lần phát sinh -> GIỮ & CỘNG TẤT CẢ Chính thức + Bổ sung) nếu:
        * Thẻ XML <kieuKy> thuộc ('D', 'P', 'L', 'PS')
        * Hoặc ky_kkhai chứa ngày đầy đủ (VD: '15/06/2024', 'D/15/06/2024', 'P/15/06/2024', '2024-06-15')
        * Hoặc khoảng thời gian tu_ngay..den_ngay ngắn hơn 20 ngày (VD tu_ngay == den_ngay, không phải kỳ tháng/quý/năm)
        * Hoặc chỉ có tu_ngay mà ngày bắt đầu != ngày 1 đầu tháng
    - Trả về False nếu kê khai theo tháng ('06/2024', tu_ngay=01..30), quý ('Q2/2024') hoặc năm ('2024').
    """
    kieu_ky = str((d.indicators or {}).get("_kieu_ky") or "").strip().upper()
    if kieu_ky in ("D", "P", "L", "PS"):
        return True

    ky = str(d.ky_kkhai or "").strip()
    if re.search(r"(\d{1,2}[/-]\d{1,2}[/-]\d{4}|\d{4}[/-]\d{1,2}[/-]\d{1,2})", ky):
        return True

    if d.tu_ngay and d.den_ngay:
        span_days = (d.den_ngay - d.tu_ngay).days
        if 0 <= span_days < 20:
            return True

    if d.tu_ngay and not d.den_ngay and d.tu_ngay.day != 1:
        return True

    if kieu_ky in ("M", "Q", "Y"):
        return False

    return False


def _normalize_ntnn_ky(d: TaxDeclaration) -> str:
    """Chuẩn hóa kỳ kê khai NTNN để nhận diện trùng chính xác bất kể khác định dạng ('6/2024' vs '06/2024', 'D/11/01/2016' vs '11/01/2016')."""
    if is_ntnn_per_occurrence(d) and d.tu_ngay:
        return d.tu_ngay.strftime("%Y-%m-%d")
    s = (d.ky_kkhai or "").strip().upper()
    m_d = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](20\d{2})", s)
    if m_d:
        return f"{int(m_d.group(3)):04d}-{int(m_d.group(2)):02d}-{int(m_d.group(1)):02d}"
    m_m = re.match(r"^T?(0?[1-9]|1[0-2])[/-](20\d{2})$", s)
    if m_m:
        return f"{int(m_m.group(1)):02d}/{m_m.group(2)}"
    m_q = re.match(r"^Q([1-4])[/-](20\d{2})$", s)
    if m_q:
        return f"Q{m_q.group(1)}/{m_q.group(2)}"
    if d.tu_ngay:
        return d.tu_ngay.strftime("%m/%Y")
    return s


def _ntnn_content_fingerprint(d: TaxDeclaration) -> Tuple[Any, ...]:
    """
    Khóa nhận diện 2 tờ khai NTNN trùng y như nhau (bất kể nằm ở thư mục MST công ty chính
    hay thư mục MST nhà thầu riêng, bất kể tên file hay cách ghi kỳ khác nhau):
    cùng kỳ kê khai chuẩn hóa + cùng Doanh thu chưa gồm GTGT, DT GTGT, Thuế GTGT, DT TNDN, Thuế TNDN.
    """
    m = get_ntnn_metrics(d)
    ky_norm = _normalize_ntnn_ky(d)
    return (
        ky_norm,
        round(m["dt_chua_gtgt"]),
        round(m["dt_gtgt"]),
        round(m["thue_gtgt"]),
        round(m["dt_tndn"]),
        round(m["thue_tndn"]),
    )


def find_ntnn_duplicates(declarations: List[TaxDeclaration]) -> Dict[int, str]:
    """
    Phát hiện toàn bộ tờ khai NTNN bị trùng (để ghi chú trên 'So Thue NTNN TH' / 'Tong_Hop' và
    LOẠI KHỎI 'So Thue NTNN Cuoi' — chỉ lấy đúng 01 tờ khai hợp lệ để lên biểu khớp QHNS):
    1. Trùng y như nhau về kỳ + số liệu (kể cả trùng chéo giữa MST công ty chính và MST nhà thầu).
    2. Trùng kỳ + cùng lần nộp + cùng ngày lập + cùng số thuế GTGT & TNDN (khi có số thuế > 0).
    3. Cùng (MST, kỳ kê khai chuẩn hóa, số lần) — VD tải trùng/nộp lại cùng 1 tờ khai Chính thức (so_lan=0)
       trong cùng ngày/tháng: giữ đúng 01 bản mới nhất theo ngày lập, loại bản trùng cũ hơn.
    (Lưu ý: Với tờ khai theo lần phát sinh, bản Chính thức so_lan=0 và bản Bổ sung so_lan=1 có số liệu KHÁC nhau
     có khác số lần nên vẫn được giữ và cộng đủ.)
    Trả về dict {id(d): thông_báo_trùng} cho các bản bị trùng.
    """
    # Sắp xếp ưu tiên bản mới nhất (ngay_lap lớn nhất) đứng trước khi cùng (MST, kỳ, số lần)
    def _dedup_priority(d: TaxDeclaration) -> Tuple[int, datetime.date, str, int, int, str]:
        yr = d.year or (d.tu_ngay.year if d.tu_ngay else (d.ngay_lap.year if d.ngay_lap else 0))
        tn = d.tu_ngay or datetime.date.min
        try:
            lan = int(d.so_lan) if d.so_lan not in (None, "") else 0
        except (ValueError, TypeError):
            lan = 0
        nl_ord = -(d.ngay_lap.toordinal()) if d.ngay_lap else 0
        return (yr, tn, d.ky_kkhai or "", lan, nl_ord, d.file_name or "")

    sorted_decls = sorted(declarations, key=_dedup_priority)
    seen_fp: Dict[Tuple[Any, ...], TaxDeclaration] = {}
    seen_tax_sig: Dict[Tuple[Any, ...], TaxDeclaration] = {}
    seen_mst_ky_lan: Dict[Tuple[str, str, int], TaxDeclaration] = {}
    dup_notes: Dict[int, str] = {}

    for d in sorted_decls:
        fp = _ntnn_content_fingerprint(d)
        ky_norm = _normalize_ntnn_ky(d)
        m = get_ntnn_metrics(d)
        try:
            lan_int = int(d.so_lan) if d.so_lan not in (None, "") else 0
        except (ValueError, TypeError):
            lan_int = 0

        mst_ky_lan = (d.mst or "", ky_norm, lan_int)
        # Cùng kỳ + cùng lần nộp + cùng số thuế GTGT & TNDN (kể cả khác ngày lập / khác MST / lệch dt_chua_gtgt) -> chắc chắn trùng!
        tax_sig = (ky_norm, lan_int, round(m["thue_gtgt"]), round(m["thue_tndn"]))
        has_tax = (round(m["thue_gtgt"]) != 0 or round(m["thue_tndn"]) != 0)
        is_periodic = not is_ntnn_per_occurrence(d)

        orig: Optional[TaxDeclaration] = None
        if fp in seen_fp:
            orig = seen_fp[fp]
        elif has_tax and tax_sig in seen_tax_sig:
            orig = seen_tax_sig[tax_sig]
        elif is_periodic and mst_ky_lan in seen_mst_ky_lan:
            orig = seen_mst_ky_lan[mst_ky_lan]

        if orig is not None:
            mst_info = f"MST {orig.mst}" if orig.mst else ""
            dup_notes[id(d)] = f"TRÙNG TỜ KHAI với {orig.file_name} ({mst_info}) - Đã loại khỏi NTNN Cuoi"
        else:
            seen_fp[fp] = d
            if has_tax:
                seen_tax_sig[tax_sig] = d
            if is_periodic:
                seen_mst_ky_lan[mst_ky_lan] = d
    return dup_notes


def filter_latest_ntnn_declarations(declarations: List[TaxDeclaration]) -> List[TaxDeclaration]:
    """
    Chốt danh sách tờ khai NTNN đưa vào 'So Thue NTNN Cuoi' từ CẢ 2 thư mục (MST công ty chính + MST nhà thầu):
    0. Loại bỏ các tờ khai cùng kỳ trùng y như nhau về số liệu (kể cả trùng chéo giữa 2 MST).
    1. Tờ khai NTNN kê khai THEO THÁNG / QUÝ / NĂM:
       - Mỗi (MST, kỳ kê khai) chỉ lấy 01 tờ khai hiệu lực CUỐI CÙNG (so_lan lớn nhất; cùng lần giữ ngay_lap mới nhất).
    2. Tờ khai NTNN kê khai THEO LẦN PHÁT SINH (THEO NGÀY):
       - GIỮ VÀ CỘNG TẤT CẢ CẢ TỜ KHAI CHÍNH THỨC VÀ TỜ KHAI BỔ SUNG (sau khi đã loại bản trùng y như nhau ở bước 0).
    """
    dup_notes = find_ntnn_duplicates(declarations)
    periodic_grouped: Dict[Tuple[str, str], List[TaxDeclaration]] = {}
    per_occurrence_list: List[TaxDeclaration] = []

    for d in declarations:
        if id(d) in dup_notes:
            continue
        if is_ntnn_per_occurrence(d):
            per_occurrence_list.append(d)
        else:
            ky_key = _normalize_ntnn_ky(d)
            periodic_grouped.setdefault((d.mst or "", ky_key), []).append(d)

    result: List[TaxDeclaration] = list(per_occurrence_list)
    for _, dlist in periodic_grouped.items():
        dlist.sort(key=_sort_key_ntnn)
        result.append(dlist[-1])

    result.sort(key=_sort_key_ntnn)
    return result


NTNN_HEADERS = [
    "STT",
    "Tên file XML",
    "MST nộp thay",
    "Tên đơn vị",
    "Mã TK",
    "Kỳ kê khai",
    "Từ ngày",
    "Đến ngày",
    "Loại TK",
    "Lần BS",
    "Ngày lập",
    "Kiểu kỳ",
    "Doanh thu chưa bao gồm\nthuế GTGT (4)",
    "Doanh thu tính thuế\nGTGT (6)",
    "Thuế GTGT\nphải nộp (8)",
    "Doanh thu tính thuế\nTNDN (9)",
    "Thuế TNDN\nphải nộp (12)",
    "Tổng số thuế phải nộp\nvào NSNN (13)",
]
# Cột số liệu nguyên bản trên 'So Thue NTNN Cuoi':
# M(13)=Doanh thu chưa gồm GTGT (4) -> lên C95
# N(14)=DT tính thuế GTGT (6)
# O(15)=Thuế GTGT phải nộp (8) -> lên C97
# P(16)=DT tính thuế TNDN (9)
# Q(17)=Thuế TNDN phải nộp (12) -> lên C98
# R(18)=Tổng số thuế phải nộp NSNN (13)


def _style_ntnn_header(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    f_hdr = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    thin = Side(style="thin", color="000000")
    b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 30
    for ci, h in enumerate(NTNN_HEADERS, start=1):
        c = ws.cell(1, ci, h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = al_c
        c.border = b_thin

    widths = [6, 28, 15, 28, 10, 12, 12, 12, 11, 8, 12, 11, 19, 18, 17, 18, 17, 18]
    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "C2"


def _write_ntnn_row(ws: openpyxl.worksheet.worksheet.Worksheet, r: int, stt: int, d: TaxDeclaration) -> None:
    m = get_ntnn_metrics(d)
    f_reg = Font(name="Calibri", size=9)
    f_bold = Font(name="Calibri", size=9, bold=True)
    thin = Side(style="thin", color="000000")
    b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_c = Alignment(horizontal="center", vertical="center")
    al_l = Alignment(horizontal="left", vertical="center")
    al_r = Alignment(horizontal="right", vertical="center")

    lan_int = int(d.so_lan) if str(d.so_lan or "").isdigit() else 0
    loai_txt = "Bổ sung" if lan_int > 0 else "Chính thức"
    ky_mode_txt = "Lần PS" if is_ntnn_per_occurrence(d) else "Tháng/Kỳ"

    vals = [
        stt,
        d.file_name,
        d.mst,
        d.ten_nnt,
        d.ma_tkhai,
        d.ky_kkhai,
        d.tu_ngay,
        d.den_ngay,
        loai_txt,
        lan_int,
        d.ngay_lap,
        ky_mode_txt,
        round(m["dt_chua_gtgt"]),
        round(m["dt_gtgt"]),
        round(m["thue_gtgt"]),
        round(m["dt_tndn"]),
        round(m["thue_tndn"]),
        round(m["tong_thue"]),
    ]
    for ci, v in enumerate(vals, start=1):
        c = ws.cell(r, ci, v)
        c.font = f_bold if ci == 18 else f_reg
        c.border = b_thin
        if ci == 3:
            c.number_format = "@"
            c.alignment = al_l
        elif ci in (7, 8, 11):
            c.number_format = "dd/mm/yyyy"
            c.alignment = al_c
        elif ci in (1, 5, 6, 9, 10, 12):
            c.alignment = al_c
        elif ci >= 13:
            c.number_format = "#,##0"
            c.alignment = al_r
        else:
            c.alignment = al_l


# Tiêu đề NGUYÊN BẢN 100% đúng mẫu 01/NTNN TT103/2014 (13 cột: (1)..(13))
NTNN_DETAIL_HEADERS_M13 = [
    "STT",
    "Tên file XML",
    "MST nộp thay",
    "Kỳ kê khai",
    "Loại TK",
    "Lần BS",
    "Ngày lập",
    "Kiểu kỳ",
    "Nội dung (1)",
    "Mã số thuế (2)",
    "Hợp đồng số... ngày... tháng... (3)",
    "Doanh thu chưa bao gồm\nthuế GTGT (4)",
    "Ngày thanh toán (5)",
    "Doanh thu tính thuế\nGTGT (6)",
    "Tỷ lệ giá trị gia tăng\n(%) (7)",
    "Thuế GTGT phải nộp\n(8)=(6)x(7)",
    "Doanh thu tính thuế\nTNDN (9)",
    "Tỷ lệ thuế TNDN\n(%) (10)",
    "Số thuế được miễn giảm\ntheo Hiệp định (11)",
    "Thuế TNDN phải nộp\n(12)=(9)x(10)-(11)",
    "Tổng số thuế phải nộp\nvào NSNN (13)=(8)+(12)",
    "Trạng thái / Báo trùng",
]

# Tiêu đề NGUYÊN BẢN 100% đúng mẫu 01/NTNN TT80/2021 (15 cột: (1a), (1b), (2)..(14))
NTNN_DETAIL_HEADERS_TT80 = [
    "STT",
    "Tên file XML",
    "MST nộp thay",
    "Kỳ kê khai",
    "Loại TK",
    "Lần BS",
    "Ngày lập",
    "Kiểu kỳ",
    "Tên nhà thầu (1a)",
    "Tên ngành nghề (1b)",
    "Mã số thuế của NTNN\ntại Việt Nam (nếu có) (2)",
    "Hợp đồng - Số (3)",
    "Hợp đồng -\nNgày/tháng/Năm (4)",
    "Doanh thu chưa bao gồm\nthuế GTGT (5)",
    "Ngày thanh toán (6)",
    "Doanh thu tính thuế\nGTGT (7)",
    "Tỷ lệ giá trị gia tăng\n(%) (8)",
    "Thuế GTGT phải nộp\n(9)=(7)x(8)",
    "Doanh thu tính thuế\nTNDN (10)",
    "Tỷ lệ thuế TNDN\n(%) (11)",
    "Số thuế được miễn giảm\ntheo Hiệp định (12)",
    "Thuế TNDN phải nộp\n[13=(10x11)-(12)]",
    "Tổng số thuế phải nộp\nvào NSNN (14)=(9)+(13)",
    "Trạng thái / Báo trùng",
]


def get_ntnn_contract_rows(d: TaxDeclaration) -> List[Dict[str, Any]]:
    """Lấy danh sách dòng chi tiết hợp đồng nguyên bản của 1 tờ khai NTNN."""
    ind = d.indicators or {}
    cached = ind.get("_ntnn_rows")
    if isinstance(cached, list) and cached:
        return cached
    if d.file_path and d.file_path.lower().endswith(".xml"):
        try:
            tree = ET.parse(d.file_path)
            parsed = extract_ntnn_contract_rows_from_xml_root(
                tree.getroot(),
                ma_tkhai=d.ma_tkhai,
                mo_ta_bmau=d.mo_ta_bmau,
                ten_tkhai=d.ten_tkhai,
                year=d.year,
            )
            if parsed:
                return parsed
        except Exception:
            pass
    m = get_ntnn_metrics(d)
    return [{
        "noi_dung": d.ten_nnt or "(Tổng hợp tờ khai)",
        "mst_nt": "",
        "hop_dong": "",
        "dt_chua_gtgt": m["dt_chua_gtgt"],
        "ngay_tt": "",
        "dt_gtgt": m["dt_gtgt"],
        "ty_le_gtgt": 0.0,
        "thue_gtgt": m["thue_gtgt"],
        "dt_tndn": m["dt_tndn"],
        "ty_le_tndn": 0.0,
        "mien_giam": 0.0,
        "thue_tndn": m["thue_tndn"],
        "tong_thue": m["tong_thue"],
        "schema": m["schema"],
    }]


def _write_ntnn_03_verbatim_sheet(
    wb: openpyxl.Workbook,
    declarations_03: List[TaxDeclaration],
    dup_notes: Dict[int, str],
    existing_sheets: Set[str],
    sheet_name: str,
) -> None:
    """
    Xuất NGUYÊN BẢN 100% tiêu đề 3 dòng và đúng 9 cột chỉ tiêu (1)..(9=6x7-8) của Tờ khai Mẫu 03/NTNN:
    - Dòng 1: Nội dung công việc | Mã số thuế | Hợp đồng số..ngày... tháng... | Số tiền thanh toán kỳ này | Ngày thanh toán | Thuế TNDN (gộp 6..9)
    - Dòng 2: ... | Doanh thu tính thuế | Tỷ lệ thuế TNDN | Số thuế được miễn giảm theo Hiệp định | Thuế TNDN phải nộp
    - Dòng 3: (1) | (2) | (3) | (4) | (5) | (6) | (7) | (8) | (9=6x7-8)
    """
    if not declarations_03:
        return
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    existing_sheets.add(sheet_name)
    ws = wb.create_sheet(title=sheet_name)

    f_hdr = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    f_code = Font(name="Calibri", size=9, bold=True, color="1F4E78")
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_code = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_tot = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_dup = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    f_reg = Font(name="Calibri", size=9)
    f_bold = Font(name="Calibri", size=9, bold=True)
    f_dup = Font(name="Calibri", size=9, bold=True, color="9C0006")
    thin = Side(style="thin", color="000000")
    b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_r = Alignment(horizontal="right", vertical="center")

    use_03_tt80 = any(
        cr.get("schema") == "M03_TT80" or bool(cr.get("ngay_hd"))
        for d in declarations_03
        for cr in get_ntnn_contract_rows(d)
    )

    meta_cols = ["STT", "Tên file XML", "MST nộp thay", "Kỳ kê khai", "Loại TK", "Lần BS", "Ngày lập", "Kiểu kỳ"]
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 20

    for ci, m_title in enumerate(meta_cols, start=1):
        ws.cell(1, ci, m_title)
        ws.merge_cells(start_row=1, start_column=ci, end_row=3, end_column=ci)

    if not use_03_tt80:
        # ĐÚNG NGUYÊN BẢN 100% MẪU 03/NTNN (9 cột (1)..(9=6x7-8))
        decl_r1 = [
            (9, "Nội dung công việc", True),
            (10, "Mã số thuế", True),
            (11, "Hợp đồng số..ngày... tháng...", True),
            (12, "Số tiền thanh toán kỳ này", True),
            (13, "Ngày thanh toán", True),
        ]
        for ci, txt, merge_12 in decl_r1:
            ws.cell(1, ci, txt)
            if merge_12:
                ws.merge_cells(start_row=1, start_column=ci, end_row=2, end_column=ci)
        ws.cell(1, 14, "Thuế TNDN")
        ws.merge_cells(start_row=1, start_column=14, end_row=1, end_column=17)
        ws.cell(2, 14, "Doanh thu tính thuế")
        ws.cell(2, 15, "Tỷ lệ thuế TNDN")
        ws.cell(2, 16, "Số thuế được miễn giảm theo Hiệp định")
        ws.cell(2, 17, "Thuế TNDN phải nộp")
        codes = ["(1)", "(2)", "(3)", "(4)", "(5)", "(6)", "(7)", "(8)", "(9=6x7-8)"]
        for offset, code_txt in enumerate(codes):
            ws.cell(3, 9 + offset, code_txt)
        status_col = 18
        ws.cell(1, status_col, "Trạng thái / Báo trùng")
        ws.merge_cells(start_row=1, start_column=status_col, end_row=3, end_column=status_col)
        widths = [6, 26, 14, 12, 11, 7, 12, 10, 34, 15, 26, 20, 14, 20, 13, 20, 20, 36]
        sum_cols = (12, 14, 16, 17)
        rate_cols = (15,)
        text_id_cols = (3, 10, 11)
        center_cols = (1, 4, 5, 6, 8, 13)
        tot_tax_col = 17
    else:
        # Mẫu 03/NTNN theo TT80/2021 (maTKhai=840): (1a), (1b), (2), (4), (5), (6), (7), Thuế TNDN: (8), (9), (10), (11=8x9-10)
        for ci, txt in ((9, "Nội dung công việc"), (10, "Tên ngành nghề"), (11, "Mã số thuế")):
            ws.cell(1, ci, txt)
            ws.merge_cells(start_row=1, start_column=ci, end_row=2, end_column=ci)
        ws.cell(1, 12, "Hợp đồng")
        ws.merge_cells(start_row=1, start_column=12, end_row=1, end_column=13)
        ws.cell(2, 12, "Số")
        ws.cell(2, 13, "Ngày/tháng/năm")
        for ci, txt in ((14, "Số tiền thanh toán kỳ này"), (15, "Ngày thanh toán")):
            ws.cell(1, ci, txt)
            ws.merge_cells(start_row=1, start_column=ci, end_row=2, end_column=ci)
        ws.cell(1, 16, "Thuế TNDN")
        ws.merge_cells(start_row=1, start_column=16, end_row=1, end_column=19)
        ws.cell(2, 16, "Doanh thu tính thuế")
        ws.cell(2, 17, "Tỷ lệ thuế TNDN")
        ws.cell(2, 18, "Số thuế được miễn giảm theo Hiệp định")
        ws.cell(2, 19, "Thuế TNDN phải nộp")
        codes = ["(1a)", "(1b)", "(2)", "(4)", "(5)", "(6)", "(7)", "(8)", "(9)", "(10)", "(11=8x9-10)"]
        for offset, code_txt in enumerate(codes):
            ws.cell(3, 9 + offset, code_txt)
        status_col = 20
        ws.cell(1, status_col, "Trạng thái / Báo trùng")
        ws.merge_cells(start_row=1, start_column=status_col, end_row=3, end_column=status_col)
        widths = [6, 26, 14, 12, 11, 7, 12, 10, 34, 22, 15, 22, 13, 20, 14, 20, 13, 20, 20, 36]
        sum_cols = (14, 16, 18, 19)
        rate_cols = (17,)
        text_id_cols = (3, 11, 12)
        center_cols = (1, 4, 5, 6, 8, 13, 15)
        tot_tax_col = 19

    total_cols = status_col
    for rr in (1, 2, 3):
        for cc in range(1, total_cols + 1):
            c = ws.cell(rr, cc)
            c.border = b_thin
            c.alignment = al_c
            if rr == 3 and 9 <= cc < status_col:
                c.font = f_code
                c.fill = fill_code
            else:
                c.font = f_hdr
                c.fill = fill_hdr

    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "E4"

    cur_r = 4
    stt = 0
    dup_in_sheet = 0
    for d in sorted(declarations_03, key=_sort_key_ntnn):
        lan_int = int(d.so_lan) if str(d.so_lan or "").isdigit() else 0
        loai_txt = "Bổ sung" if lan_int > 0 else "Chính thức"
        ky_mode_txt = "Lần PS" if is_ntnn_per_occurrence(d) else "Tháng/Kỳ"
        dup_msg = dup_notes.get(id(d), "")
        status_txt = dup_msg if dup_msg else "Hợp lệ"
        is_dup = bool(dup_msg)
        if is_dup:
            dup_in_sheet += 1
        for cr in get_ntnn_contract_rows(d):
            stt += 1
            if not use_03_tt80:
                vals = [
                    stt, d.file_name, d.mst, d.ky_kkhai, loai_txt, lan_int, d.ngay_lap, ky_mode_txt,
                    cr.get("noi_dung", ""),
                    cr.get("mst_nt", ""),
                    cr.get("hop_dong", ""),
                    round(float(cr.get("dt_chua_gtgt", 0.0))),
                    cr.get("ngay_tt", ""),
                    round(float(cr.get("dt_tndn", 0.0))),
                    float(cr.get("ty_le_tndn", 0.0)),
                    round(float(cr.get("mien_giam", 0.0))),
                    round(float(cr.get("thue_tndn", 0.0))),
                    status_txt,
                ]
            else:
                vals = [
                    stt, d.file_name, d.mst, d.ky_kkhai, loai_txt, lan_int, d.ngay_lap, ky_mode_txt,
                    cr.get("noi_dung", ""),
                    cr.get("ten_nganh_nghe", ""),
                    cr.get("mst_nt", ""),
                    cr.get("hop_dong", ""),
                    cr.get("ngay_hd", ""),
                    round(float(cr.get("dt_chua_gtgt", 0.0))),
                    cr.get("ngay_tt", ""),
                    round(float(cr.get("dt_tndn", 0.0))),
                    float(cr.get("ty_le_tndn", 0.0)),
                    round(float(cr.get("mien_giam", 0.0))),
                    round(float(cr.get("thue_tndn", 0.0))),
                    status_txt,
                ]
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(cur_r, ci, v)
                if is_dup:
                    c.font = f_dup if ci in (tot_tax_col, status_col) else f_reg
                    c.fill = fill_dup
                else:
                    c.font = f_bold if ci == tot_tax_col else f_reg
                c.border = b_thin
                if ci in text_id_cols:
                    c.number_format = "@"
                    c.alignment = al_l
                elif ci == 7:
                    c.number_format = "dd/mm/yyyy"
                    c.alignment = al_c
                elif ci in center_cols:
                    c.alignment = al_c
                elif ci in rate_cols:
                    c.number_format = "0.##"
                    c.alignment = al_r
                elif ci in sum_cols:
                    c.number_format = "#,##0"
                    c.alignment = al_r
                else:
                    c.alignment = al_l
            cur_r += 1

    if stt > 0:
        r_end = cur_r - 1
        status_col_l = get_column_letter(status_col)
        ws.cell(cur_r, 9, "TỔNG CỘNG (không tính tờ khai trùng)").alignment = al_c
        for ci in sum_cols:
            col_l = get_column_letter(ci)
            c = ws.cell(cur_r, ci, f'=SUMIF(${status_col_l}$4:${status_col_l}${r_end},"Hợp lệ",{col_l}4:{col_l}{r_end})')
            c.number_format = "#,##0"
            c.alignment = al_r
        if dup_in_sheet:
            ws.cell(cur_r, status_col, f"Có {dup_in_sheet} tờ khai trùng (KHÔNG cộng vào Tổng cộng & đã loại khỏi So Thue NTNN Cuoi)").alignment = al_l
        for ci in range(1, total_cols + 1):
            c = ws.cell(cur_r, ci)
            c.font = f_bold
            c.fill = fill_tot
            c.border = b_thin


def is_04_ntnn_declaration(d: TaxDeclaration) -> bool:
    """Nhận diện Tờ khai Quyết toán thuế nhà thầu nước ngoài Mẫu 04/NTNN (maTKhai 922 / 847 / 74)."""
    ma = (d.ma_tkhai or "").strip().upper()
    ten = (d.ten_tkhai or "").lower()
    return ma in ("922", "847", "04/NTNN") or "04/ntnn" in ten or "04-ntnn" in ten or "quyết toán thuế nhà thầu" in ten


def write_04_ntnn_sheet(
    wb: openpyxl.Workbook,
    declarations_04: List[TaxDeclaration],
    existing_sheets: Set[str],
    sheet_name: str = "To_Khai_04_NTNN",
) -> None:
    """
    Xuất NGUYÊN BẢN 100% Tờ khai Quyết toán thuế nhà thầu nước ngoài Mẫu 04/NTNN (TT80 maTKhai=922):
    Giữ nguyên toàn bộ chỉ tiêu (Giá trị hợp đồng, Doanh thu chưa gồm GTGT, Doanh thu NT phụ,
    Doanh thu tính thuế, Số thuế TNDN phải nộp, Số thuế đã nộp, Số thuế còn phải nộp, Số thuế nộp thừa)
    với đủ 3 cột: Số đã kê khai | Số quyết toán | Chênh lệch.
    """
    if not declarations_04:
        return
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    existing_sheets.add(sheet_name)
    ws = wb.create_sheet(title=sheet_name)

    f_hdr = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_sec = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    f_reg = Font(name="Calibri", size=9)
    f_bold = Font(name="Calibri", size=9, bold=True)
    thin = Side(style="thin", color="000000")
    b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_r = Alignment(horizontal="right", vertical="center")

    headers = [
        "STT", "Tên file XML", "MST NNT", "Tên NNT", "Kỳ kê khai", "Loại TK", "Lần BS", "Ngày lập",
        "Số hợp đồng", "Ngày hợp đồng", "Chỉ tiêu trên 04/NTNN",
        "Số đã kê khai", "Số quyết toán", "Chênh lệch", "Ghi chú",
    ]
    ws.row_dimensions[1].height = 28
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(1, ci, h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = al_c
        c.border = b_thin

    item_defs = [
        ("GiaTriHDong", "Giá trị hợp đồng"),
        ("DThuChuaGomGTGT", "Doanh thu chưa bao gồm thuế GTGT"),
        ("DThuNTPhu", "Doanh thu trừ cho nhà thầu phụ (nếu có)"),
        ("DThuTinhThue", "Doanh thu tính thuế TNDN"),
        ("SoThueTNDNPNop", "Số thuế TNDN phải nộp"),
        ("SoThueDaNop", "Số thuế đã nộp"),
        ("SoThueConPNop", "Số thuế còn phải nộp"),
        ("SoThueNopThua", "Số thuế nộp thừa"),
    ]

    cur_r = 2
    stt = 0
    for d in sorted(declarations_04, key=_sort_key_ntnn):
        if not d.file_path or not d.file_path.lower().endswith(".xml"):
            continue
        try:
            root = ET.parse(d.file_path).getroot()
        except Exception:
            continue
        scan_root = _get_main_declaration_root(root)
        so_hd = ""
        ngay_hd = ""
        sec_vals: Dict[str, Tuple[float, float, float, str]] = {}
        for el in _iter_non_khbs(scan_root):
            tag = _strip_ns(el.tag)
            if tag == "CT09":
                for ch in el:
                    ct = _strip_ns(ch.tag).lower()
                    if ct == "sohopdong":
                        so_hd = (ch.text or "").strip()
                    elif ct == "ngayhopdong":
                        ngay_hd = (ch.text or "").strip()
            for sec_tag, _ in item_defs:
                if tag == sec_tag:
                    kk = qt = cl = 0.0
                    gc = ""
                    for ch in el:
                        ct = _strip_ns(ch.tag).lower()
                        if ct == "kekhai":
                            kk = _to_float(ch.text)
                        elif ct == "quyettoan":
                            qt = _to_float(ch.text)
                        elif ct == "chenhlech":
                            cl = _to_float(ch.text)
                        elif ct == "ghichu":
                            gc = (ch.text or "").strip()
                    sec_vals[sec_tag] = (kk, qt, cl, gc)

        lan_int = int(d.so_lan) if str(d.so_lan or "").isdigit() else 0
        loai_txt = "Bổ sung" if lan_int > 0 else "Chính thức"
        for sec_tag, lbl in item_defs:
            stt += 1
            kk, qt, cl, gc = sec_vals.get(sec_tag, (0.0, 0.0, 0.0, ""))
            vals = [
                stt, d.file_name, d.mst, d.ten_nnt, d.ky_kkhai, loai_txt, lan_int, d.ngay_lap,
                so_hd, ngay_hd, lbl, round(kk), round(qt), round(cl), gc,
            ]
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(cur_r, ci, v)
                c.font = f_bold if sec_tag in ("SoThueTNDNPNop", "SoThueConPNop") else f_reg
                c.border = b_thin
                if sec_tag == "SoThueTNDNPNop":
                    c.fill = fill_sec
                if ci in (3, 9):
                    c.number_format = "@"
                    c.alignment = al_l
                elif ci == 8:
                    c.number_format = "dd/mm/yyyy"
                    c.alignment = al_c
                elif ci in (1, 5, 6, 7, 10):
                    c.alignment = al_c
                elif ci in (12, 13, 14):
                    c.number_format = "#,##0"
                    c.alignment = al_r
                else:
                    c.alignment = al_l
            cur_r += 1

    for ci, w in enumerate([6, 26, 14, 26, 10, 11, 7, 12, 22, 13, 34, 17, 17, 17, 26], start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "E2"


def write_ntnn_timeline_sheet(
    wb: openpyxl.Workbook,
    declarations: List[TaxDeclaration],
    existing_sheets: Set[str],
    sheet_name: str = "So Thue NTNN TH",
) -> None:
    """
    Sheet 1: Xuất NGUYÊN BẢN chi tiết từng dòng hợp đồng đúng theo mẫu tờ khai gốc:
    - Nếu là tờ khai Mẫu 03/NTNN: Xuất nguyên bản 100% 3 dòng tiêu đề & 9 cột (1)..(9=6x7-8) của 03/NTNN (không tự chèn cột GTGT!).
    - Nếu là tờ khai Mẫu 01/NTNN: Xuất nguyên bản 13 cột (TT103) hoặc 15 cột (TT80).
    - Nếu đơn vị có đồng thời cả 01/NTNN và 03/NTNN: Tách riêng 2 sheet nguyên bản ('So Thue NTNN TH' cho 01/NTNN và 'So Thue 03_NTNN TH' cho 03/NTNN) để không bao giờ trộn lệch chỉ tiêu!
    """
    if not declarations:
        return

    decls_04 = [d for d in declarations if is_04_ntnn_declaration(d)]
    decls_main = [d for d in declarations if not is_04_ntnn_declaration(d)]
    if decls_04:
        write_04_ntnn_sheet(wb, decls_04, existing_sheets, sheet_name="To_Khai_04_NTNN")
    if not decls_main:
        return

    dup_notes = find_ntnn_duplicates(decls_main)
    sorted_decls = sorted(decls_main, key=_sort_key_ntnn)

    decls_03: List[TaxDeclaration] = []
    decls_01: List[TaxDeclaration] = []
    for d in sorted_decls:
        crows = get_ntnn_contract_rows(d)
        if crows and all(cr.get("schema") in ("M03_TT156", "M03_TT80") for cr in crows):
            decls_03.append(d)
        else:
            decls_01.append(d)

    if decls_03 and not decls_01:
        _write_ntnn_03_verbatim_sheet(wb, decls_03, dup_notes, existing_sheets, sheet_name=sheet_name)
        return

    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    existing_sheets.add(sheet_name)
    ws = wb.create_sheet(title=sheet_name)

    preloaded_rows: List[Tuple[TaxDeclaration, List[Dict[str, Any]]]] = [
        (d, get_ntnn_contract_rows(d)) for d in decls_01
    ]
    use_tt80_layout = any(
        cr.get("schema") == "M14_SHIFTED" or bool(cr.get("ten_nganh_nghe")) or bool(cr.get("ngay_hd"))
        for _, crows in preloaded_rows
        for cr in crows
    )

    headers = NTNN_DETAIL_HEADERS_TT80 if use_tt80_layout else NTNN_DETAIL_HEADERS_M13
    total_cols = len(headers)

    f_hdr = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_tot = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_dup = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    f_reg = Font(name="Calibri", size=9)
    f_bold = Font(name="Calibri", size=9, bold=True)
    f_dup = Font(name="Calibri", size=9, bold=True, color="9C0006")
    thin = Side(style="thin", color="000000")
    b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_r = Alignment(horizontal="right", vertical="center")

    ws.row_dimensions[1].height = 34
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(1, ci, h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.alignment = al_c
        c.border = b_thin

    if use_tt80_layout:
        widths = [6, 26, 14, 12, 11, 7, 12, 10, 32, 22, 15, 16, 13, 19, 13, 18, 11, 17, 18, 11, 16, 17, 18, 36]
        sum_cols = (14, 16, 18, 19, 21, 22, 23)
        rate_cols = (17, 20)
        text_id_cols = (3, 11, 12)
        center_cols = (1, 4, 5, 6, 8, 13, 15)
        tot_tax_col = 23
        status_col = 24
    else:
        widths = [6, 26, 14, 12, 11, 7, 12, 10, 32, 14, 24, 19, 13, 18, 11, 17, 18, 11, 16, 17, 18, 36]
        sum_cols = (12, 14, 16, 17, 19, 20, 21)
        rate_cols = (15, 18)
        text_id_cols = (3, 10, 11)
        center_cols = (1, 4, 5, 6, 8, 13)
        tot_tax_col = 21
        status_col = 22

    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "E2"

    cur_r = 2
    stt = 0
    dup_in_sheet = 0
    for d, contract_rows in preloaded_rows:
        lan_int = int(d.so_lan) if str(d.so_lan or "").isdigit() else 0
        loai_txt = "Bổ sung" if lan_int > 0 else "Chính thức"
        ky_mode_txt = "Lần PS" if is_ntnn_per_occurrence(d) else "Tháng/Kỳ"
        dup_msg = dup_notes.get(id(d), "")
        status_txt = dup_msg if dup_msg else "Hợp lệ"
        is_dup = bool(dup_msg)
        if is_dup:
            dup_in_sheet += 1
        for cr in contract_rows:
            stt += 1
            if use_tt80_layout:
                vals = [
                    stt,
                    d.file_name,
                    d.mst,
                    d.ky_kkhai,
                    loai_txt,
                    lan_int,
                    d.ngay_lap,
                    ky_mode_txt,
                    cr.get("noi_dung", ""),
                    cr.get("ten_nganh_nghe", ""),
                    cr.get("mst_nt", ""),
                    cr.get("hop_dong", ""),
                    cr.get("ngay_hd", ""),
                    round(float(cr.get("dt_chua_gtgt", 0.0))),
                    cr.get("ngay_tt", ""),
                    round(float(cr.get("dt_gtgt", 0.0))),
                    float(cr.get("ty_le_gtgt", 0.0)),
                    round(float(cr.get("thue_gtgt", 0.0))),
                    round(float(cr.get("dt_tndn", 0.0))),
                    float(cr.get("ty_le_tndn", 0.0)),
                    round(float(cr.get("mien_giam", 0.0))),
                    round(float(cr.get("thue_tndn", 0.0))),
                    round(float(cr.get("tong_thue", 0.0))),
                    status_txt,
                ]
            else:
                vals = [
                    stt,
                    d.file_name,
                    d.mst,
                    d.ky_kkhai,
                    loai_txt,
                    lan_int,
                    d.ngay_lap,
                    ky_mode_txt,
                    cr.get("noi_dung", ""),
                    cr.get("mst_nt", ""),
                    cr.get("hop_dong", ""),
                    round(float(cr.get("dt_chua_gtgt", 0.0))),
                    cr.get("ngay_tt", ""),
                    round(float(cr.get("dt_gtgt", 0.0))),
                    float(cr.get("ty_le_gtgt", 0.0)),
                    round(float(cr.get("thue_gtgt", 0.0))),
                    round(float(cr.get("dt_tndn", 0.0))),
                    float(cr.get("ty_le_tndn", 0.0)),
                    round(float(cr.get("mien_giam", 0.0))),
                    round(float(cr.get("thue_tndn", 0.0))),
                    round(float(cr.get("tong_thue", 0.0))),
                    status_txt,
                ]
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(cur_r, ci, v)
                if is_dup:
                    c.font = f_dup if ci in (tot_tax_col, status_col) else f_reg
                    c.fill = fill_dup
                else:
                    c.font = f_bold if ci == tot_tax_col else f_reg
                c.border = b_thin
                if ci in text_id_cols:
                    c.number_format = "@"
                    c.alignment = al_l
                elif ci == 7:
                    c.number_format = "dd/mm/yyyy"
                    c.alignment = al_c
                elif ci in center_cols:
                    c.alignment = al_c
                elif ci in rate_cols:
                    c.number_format = "0.##"
                    c.alignment = al_r
                elif ci in sum_cols:
                    c.number_format = "#,##0"
                    c.alignment = al_r
                else:
                    c.alignment = al_l
            cur_r += 1

    if stt > 0:
        r_end = cur_r - 1
        status_col_l = get_column_letter(status_col)
        ws.cell(cur_r, 9, "TỔNG CỘNG (không tính tờ khai trùng)").alignment = al_c
        for ci in sum_cols:
            col_l = get_column_letter(ci)
            c = ws.cell(cur_r, ci, f'=SUMIF(${status_col_l}$2:${status_col_l}${r_end},"Hợp lệ",{col_l}2:{col_l}{r_end})')
            c.number_format = "#,##0"
            c.alignment = al_r
        if dup_in_sheet:
            ws.cell(cur_r, status_col, f"Có {dup_in_sheet} tờ khai trùng (KHÔNG cộng vào Tổng cộng & đã loại khỏi So Thue NTNN Cuoi)").alignment = al_l
        for ci in range(1, total_cols + 1):
            c = ws.cell(cur_r, ci)
            c.font = f_bold
            c.fill = fill_tot
            c.border = b_thin
        ws.auto_filter.ref = f"A1:{get_column_letter(total_cols)}{r_end}"

    if decls_03:
        _write_ntnn_03_verbatim_sheet(wb, decls_03, dup_notes, existing_sheets, sheet_name="So Thue 03_NTNN TH")


def write_ntnn_cuoi_sheet(
    wb: openpyxl.Workbook,
    declarations: List[TaxDeclaration],
    existing_sheets: Set[str],
    sheet_name: str = "So Thue NTNN Cuoi",
    fiscal_ranges: Optional[Dict[int, Tuple[datetime.date, datetime.date]]] = None,
) -> Dict[int, int]:
    """
    Sheet 2: Chốt tờ khai NTNN hiệu lực cuối cùng theo từng kỳ/lần phát sinh, nhóm theo từng năm
    (hoặc theo NĂM TÀI CHÍNH lệch kỳ nếu fiscal_ranges được cung cấp — tương tự 'So Thue GTGT Cuoi (Lech ky)')
    và có dòng 'Tổng cộng năm YYYY' (=SUM(...)) ngay bên dưới mỗi năm.
    Trả về dict {year: row_index_of_year_total}.
    """
    decls_main = [d for d in declarations if not is_04_ntnn_declaration(d)]
    if not decls_main:
        return {}
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    existing_sheets.add(sheet_name)
    ws = wb.create_sheet(title=sheet_name)
    _style_ntnn_header(ws)

    latest = filter_latest_ntnn_declarations(decls_main)

    default_start_month = 1
    if fiscal_ranges:
        start_months = [r_start.month for r_start, _ in fiscal_ranges.values()]
        if start_months:
            default_start_month = max(set(start_months), key=start_months.count)

    def _resolve_ntnn_group_year(d: TaxDeclaration) -> int:
        if not fiscal_ranges:
            return d.year or (d.tu_ngay.year if d.tu_ngay else (d.ngay_lap.year if d.ngay_lap else 0))
        ref_date = d.tu_ngay or d.den_ngay or d.ngay_lap
        if ref_date:
            for f_yr, (f_start, f_end) in fiscal_ranges.items():
                if f_start <= ref_date <= f_end:
                    return f_yr
            if default_start_month > 1:
                return ref_date.year if ref_date.month >= default_start_month else (ref_date.year - 1)
        return d.year or (d.tu_ngay.year if d.tu_ngay else (d.ngay_lap.year if d.ngay_lap else 0))

    by_year: Dict[int, List[TaxDeclaration]] = {}
    for d in latest:
        yr = _resolve_ntnn_group_year(d)
        by_year.setdefault(yr, []).append(d)

    f_bold = Font(name="Calibri", size=9, bold=True)
    fill_yr = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_tot = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
    thin = Side(style="thin", color="000000")
    b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_c = Alignment(horizontal="center", vertical="center")
    al_r = Alignment(horizontal="right", vertical="center")

    cur_r = 2
    stt = 0
    year_sum_rows: Dict[int, int] = {}

    for yr in sorted(by_year.keys()):
        r_start = cur_r
        for d in by_year[yr]:
            stt += 1
            _write_ntnn_row(ws, cur_r, stt, d)
            cur_r += 1
        r_end = cur_r - 1

        # Dòng Tổng cộng năm YYYY (kèm khoảng lệch kỳ nếu có)
        r_sum = cur_r
        year_sum_rows[yr] = r_sum
        if fiscal_ranges and yr in fiscal_ranges:
            f_s, f_e = fiscal_ranges[yr]
            yr_label = f"Tổng cộng năm {yr} ({f_s.strftime('%m/%Y')}-{f_e.strftime('%m/%Y')})"
        else:
            yr_label = f"Tổng cộng năm {yr}"
        ws.cell(r_sum, 6, yr_label).alignment = al_c
        for ci in range(13, 19):
            col_l = get_column_letter(ci)
            c = ws.cell(r_sum, ci, f"=SUM({col_l}{r_start}:{col_l}{r_end})")
            c.number_format = "#,##0"
            c.alignment = al_r
        for ci in range(1, 19):
            c = ws.cell(r_sum, ci)
            c.font = f_bold
            c.fill = fill_yr
            c.border = b_thin
        cur_r += 1

    # Dòng TỔNG CỘNG TẤT CẢ CÁC NĂM
    if year_sum_rows:
        r_grand = cur_r
        ws.cell(r_grand, 6, "TỔNG CỘNG TẤT CẢ CÁC NĂM").alignment = al_c
        for ci in range(13, 19):
            col_l = get_column_letter(ci)
            c = ws.cell(r_grand, ci, "=" + "+".join(f"{col_l}{rr}" for rr in year_sum_rows.values()))
            c.number_format = "#,##0"
            c.alignment = al_r
        for ci in range(1, 19):
            c = ws.cell(r_grand, ci)
            c.font = f_bold
            c.fill = fill_tot
            c.border = b_thin

    return year_sum_rows
