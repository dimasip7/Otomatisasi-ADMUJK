import io
import math
import os
import re
import zipfile
from copy import copy
from datetime import datetime
import xml.etree.ElementTree as ET

import openpyxl


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FOLDER_TEMPLATE = os.path.join(BASE_DIR, "templates")
TEMPLATE_EXCEL = os.path.join(FOLDER_TEMPLATE, "TTH & DH UJK TEMPLATE.xlsx")
FOLDER_OUTPUT = os.path.join(BASE_DIR, "output_adm_ujk")

DEFAULT_LSP = "LSP P2 BPVP Banyuwangi"
DEFAULT_ASESI_ROWS = 16
MAX_ASESI_SATU_HALAMAN = 24
TARIF_HONOR_PER_ASESI = 100_000
PERSEN_PPH = 5

TARGET_SHEETS = [
    "TTH ASES",
    "DH ASES ",
    "DH PS",
    "TTK ASES, PS",
    "DH PST",
    "TTK PST",
    "TTA PST",
    "REKAP UJK ",
]
PESERTA_ZIGZAG_SHEETS = ("DH PST", "TTK PST", "TTA PST")

PILIHAN_KEGIATAN = [
    ("Pelatihan Vokasi Nasional (PVN)", "PVN"),
    ("Tailor Made Training (TMT)", "TMT"),
    ("Project Based Learning (PBL)", "PBL"),
    ("Metodologi", "Metodologi"),
]

BULAN_INDO = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember",
]
BULAN_MAP = {nama.lower(): nama for nama in BULAN_INDO}

SATUAN_TERBILANG = [
    "", "Satu", "Dua", "Tiga", "Empat", "Lima",
    "Enam", "Tujuh", "Delapan", "Sembilan", "Sepuluh", "Sebelas",
]

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
DRAWING_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
DRAWING_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"


def terbilang_angka(n):
    n = int(n)
    if n == 0:
        return "Nol"
    if n < 12:
        return SATUAN_TERBILANG[n]
    if n < 20:
        return f"{terbilang_angka(n - 10)} Belas"
    if n < 100:
        puluh, sisa = divmod(n, 10)
        return f"{SATUAN_TERBILANG[puluh]} Puluh" + (f" {terbilang_angka(sisa)}" if sisa else "")
    if n < 200:
        sisa = n - 100
        return "Seratus" + (f" {terbilang_angka(sisa)}" if sisa else "")
    if n < 1000:
        ratus, sisa = divmod(n, 100)
        return f"{SATUAN_TERBILANG[ratus]} Ratus" + (f" {terbilang_angka(sisa)}" if sisa else "")
    if n < 2000:
        sisa = n - 1000
        return "Seribu" + (f" {terbilang_angka(sisa)}" if sisa else "")
    if n < 1_000_000:
        ribu, sisa = divmod(n, 1000)
        return f"{terbilang_angka(ribu)} Ribu" + (f" {terbilang_angka(sisa)}" if sisa else "")
    if n < 1_000_000_000:
        juta, sisa = divmod(n, 1_000_000)
        return f"{terbilang_angka(juta)} Juta" + (f" {terbilang_angka(sisa)}" if sisa else "")
    miliar, sisa = divmod(n, 1_000_000_000)
    return f"{terbilang_angka(miliar)} Miliar" + (f" {terbilang_angka(sisa)}" if sisa else "")


def terbilang_rupiah(nominal):
    return f"{terbilang_angka(nominal)} Rupiah"


def format_rupiah(nominal):
    return f"Rp {int(nominal):,}".replace(",", ".")


def split_asesi_balanced(total_asesi, jumlah_asesor):
    """Bila jumlah asesi ganjil untuk 2 asesor, Asesor 1 mendapat jatah lebih banyak."""
    if jumlah_asesor <= 1:
        return [total_asesi]
    asesor_1_qty = math.ceil(total_asesi / 2)
    return [asesor_1_qty, total_asesi - asesor_1_qty]


def build_label_kegiatan(nama_kegiatan_utama, singkatan_kegiatan, batch, nama_skema):
    batch_clean = batch.strip()
    if batch_clean:
        nama_kegiatan_lengkap = f"{nama_kegiatan_utama} {batch_clean}"
        label_kurung = f"{singkatan_kegiatan} {batch_clean}"
    else:
        nama_kegiatan_lengkap = nama_kegiatan_utama
        label_kurung = singkatan_kegiatan
    return nama_kegiatan_lengkap, f"{nama_skema} ({label_kurung})"


def parse_tanggal_indo(tgl_str, default_bulan=None, default_tahun=None):
    """Mendukung format '03 Desember 2026', '04 Desember', '4', '03/12/2026', dan '03-12-2026'."""
    raw = tgl_str.strip()
    if not raw:
        return None

    m_num = re.fullmatch(r"(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})", raw)
    if m_num:
        hari, bln_idx, tahun = int(m_num.group(1)), int(m_num.group(2)), m_num.group(3)
        if 1 <= bln_idx <= 12:
            return f"{hari:02d}", BULAN_INDO[bln_idx - 1], tahun

    parts = raw.split()
    if len(parts) == 3 and parts[0].isdigit() and parts[2].isdigit():
        bulan = BULAN_MAP.get(parts[1].lower(), parts[1].capitalize())
        return f"{int(parts[0]):02d}", bulan, parts[2]

    if len(parts) == 2 and parts[0].isdigit():
        bulan = BULAN_MAP.get(parts[1].lower(), parts[1].capitalize())
        tahun = default_tahun or str(datetime.now().year)
        return f"{int(parts[0]):02d}", bulan, tahun

    if len(parts) == 1 and parts[0].isdigit() and default_bulan and default_tahun:
        return f"{int(parts[0]):02d}", default_bulan, default_tahun

    return None


def _ekstrak_bulan(tgl_str):
    lower = tgl_str.lower()
    for nama in BULAN_INDO:
        if nama.lower() in lower:
            return nama
    return BULAN_INDO[datetime.now().month - 1]


def format_rentang_tanggal(hari_1, tgl_1, hari_2=None, tgl_2=None):
    tahun_sekarang = str(datetime.now().year)
    p1 = parse_tanggal_indo(tgl_1, default_tahun=tahun_sekarang)
    if p1:
        d1, m1, y1 = p1
        tgl_1_norm = f"{d1} {m1} {y1}"
    else:
        tgl_1_norm = tgl_1.strip()
        m1 = _ekstrak_bulan(tgl_1_norm)
        y1 = tahun_sekarang

    if not hari_2 or not tgl_2:
        return tgl_1_norm, None, f"{hari_1} / {tgl_1_norm}", tgl_1_norm, m1, y1

    p2 = parse_tanggal_indo(tgl_2, default_bulan=m1, default_tahun=y1)
    if p1 and p2:
        d1, m1, y1 = p1
        d2, m2, y2 = p2
        tgl_2_norm = f"{d2} {m2} {y2}"
        if m1.lower() == m2.lower() and y1 == y2:
            tgl_ringkas = f"{d1} - {d2} {m1} {y1}"
        elif y1 == y2:
            tgl_ringkas = f"{d1} {m1} - {d2} {m2} {y2}"
        else:
            tgl_ringkas = f"{tgl_1_norm} - {tgl_2_norm}"
        bulan_ujk, tahun_ujk = m2, y2
    else:
        tgl_2_norm = tgl_2.strip()
        tgl_ringkas = f"{tgl_1_norm} - {tgl_2_norm}"
        bulan_ujk = _ekstrak_bulan(tgl_2_norm)
        tahun_ujk = y1

    return tgl_1_norm, tgl_2_norm, f"{hari_1} - {hari_2} / {tgl_ringkas}", tgl_ringkas, bulan_ujk, tahun_ujk


def _sanitize_filename(name):
    cleaned = re.sub(r'[<>:"/\\|?*]+', "", name).strip()
    return re.sub(r"\s+", " ", cleaned) or "ADM_UJK"


def _format_batch_ringkas(batch):
    batch_clean = batch.strip()
    if not batch_clean:
        return ""
    return re.sub(r"(?i)\bbatch\s+(\d+)\b", r"B\1", batch_clean)


def build_output_filename(singkatan_kegiatan, batch, nama_skema, nama_tuk):
    parts = ["TTH & DH UJK", f"({singkatan_kegiatan})"]
    batch_ringkas = _format_batch_ringkas(batch)
    if batch_ringkas:
        parts.append(batch_ringkas)
    parts.append(nama_skema)
    parts.append(f"({nama_tuk})")
    return f"{_sanitize_filename(' '.join(parts))}.xlsx"


def _extract_target_workbook_and_drawings(src_xlsx, target_sheets):
    """Prune sheet arsip agar load openpyxl cepat, sambil mengamankan drawing Kop Surat asli."""
    ET.register_namespace("", NS_MAIN)
    ET.register_namespace("r", NS_REL_DOC)

    target_set = set(target_sheets)
    sheet_drawings = {}

    with zipfile.ZipFile(src_xlsx, "r") as zin:
        all_names = set(zin.namelist())
        wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
        wb_rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))

        rel_by_id = {rel.attrib["Id"]: rel for rel in wb_rels_root}

        sheets_el = wb_root.find(f"{{{NS_MAIN}}}sheets")
        kept_rids = set()
        kept_sheet_paths = set()
        old_sheets = list(sheets_el)

        for sh_el in old_sheets:
            name = sh_el.attrib["name"]
            if name not in target_set:
                sheets_el.remove(sh_el)
                continue

            rid = sh_el.attrib[f"{{{NS_REL_DOC}}}id"]
            kept_rids.add(rid)

            target_rel = rel_by_id[rid].attrib["Target"]
            sheet_zip_path = "xl/" + target_rel.lstrip("/")
            kept_sheet_paths.add(sheet_zip_path)

            srels_path = sheet_zip_path.replace("worksheets/", "worksheets/_rels/") + ".rels"
            if srels_path in all_names:
                srels_root = ET.fromstring(zin.read(srels_path))
                for srel in srels_root:
                    if srel.attrib.get("Type") == DRAWING_REL_TYPE:
                        d_zip_path = "xl/" + srel.attrib["Target"].replace("../", "")
                        if d_zip_path in all_names:
                            d_rels_path = d_zip_path.replace("drawings/", "drawings/_rels/") + ".rels"
                            d_rels_bytes = zin.read(d_rels_path) if d_rels_path in all_names else b""
                            media_files = {}
                            if d_rels_bytes:
                                for mrel in ET.fromstring(d_rels_bytes):
                                    m_zip_path = "xl/" + mrel.attrib["Target"].replace("../", "")
                                    if m_zip_path in all_names:
                                        media_files[os.path.basename(m_zip_path)] = zin.read(m_zip_path)
                            sheet_drawings[name] = {
                                "drawing_xml": zin.read(d_zip_path),
                                "drawing_rels": d_rels_bytes,
                                "media": media_files,
                            }

        by_name = {el.attrib["name"]: el for el in list(sheets_el)}
        for el in list(sheets_el):
            sheets_el.remove(el)
        ordered_old_to_new = {}
        final_order = [n for n in target_sheets if n in by_name]
        old_name_to_old_idx = {el.attrib["name"]: idx for idx, el in enumerate(old_sheets)}
        for new_i, name in enumerate(final_order):
            sheets_el.append(by_name[name])
            ordered_old_to_new[old_name_to_old_idx[name]] = new_i

        # Remap localSheetId agar Print_Area tetap menunjuk indeks sheet baru.
        defined_names = wb_root.find(f"{{{NS_MAIN}}}definedNames")
        if defined_names is not None:
            for dn in list(defined_names):
                lsi = dn.attrib.get("localSheetId")
                if lsi is not None:
                    old_i = int(lsi)
                    if old_i in ordered_old_to_new:
                        dn.attrib["localSheetId"] = str(ordered_old_to_new[old_i])
                    else:
                        defined_names.remove(dn)
                elif not any(n.strip() in (dn.text or "") for n in final_order):
                    defined_names.remove(dn)

        book_views = wb_root.find(f"{{{NS_MAIN}}}bookViews")
        if book_views is not None:
            for bv in book_views:
                if "activeTab" in bv.attrib:
                    bv.attrib["activeTab"] = "0"
                if "firstSheet" in bv.attrib:
                    bv.attrib["firstSheet"] = "0"

        ET.register_namespace("", NS_REL_PKG)
        for rel in list(wb_rels_root):
            rtype = rel.attrib.get("Type", "")
            if rtype.endswith("/worksheet") and rel.attrib["Id"] not in kept_rids:
                wb_rels_root.remove(rel)
            elif rtype.endswith("/calcChain"):
                wb_rels_root.remove(rel)

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                fname = item.filename
                if fname == "xl/workbook.xml":
                    zout.writestr(fname, ET.tostring(wb_root, encoding="utf-8", xml_declaration=True))
                elif fname == "xl/_rels/workbook.xml.rels":
                    zout.writestr(fname, ET.tostring(wb_rels_root, encoding="utf-8", xml_declaration=True))
                elif fname == "xl/calcChain.xml":
                    continue
                elif fname.startswith("xl/worksheets/sheet") and fname not in kept_sheet_paths:
                    continue
                elif fname.startswith(("xl/worksheets/_rels/", "xl/drawings/", "xl/media/", "xl/printerSettings/")):
                    continue
                elif fname == "[Content_Types].xml":
                    ct_root = ET.fromstring(zin.read(fname))
                    ET.register_namespace("", NS_CT)
                    for ov in list(ct_root):
                        part = ov.attrib.get("PartName", "")
                        if part.startswith("/xl/worksheets/sheet") and part.lstrip("/") not in kept_sheet_paths:
                            ct_root.remove(ov)
                        elif part.startswith(("/xl/drawings/", "/xl/printerSettings/", "/xl/calcChain.xml")):
                            ct_root.remove(ov)
                    zout.writestr(fname, ET.tostring(ct_root, encoding="utf-8", xml_declaration=True))
                else:
                    zout.writestr(item, zin.read(fname))

    buf.seek(0)
    return buf, sheet_drawings


def _restore_drawings_and_calc(xlsx_path, sheet_drawings, cached_values=None):
    """Kembalikan drawing Kop Surat yang dibuang openpyxl, isi cache <v>, dan aktifkan fullCalcOnLoad."""
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    ET.register_namespace("", NS_MAIN)
    ET.register_namespace("r", NS_REL_DOC)
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    calc_pr = wb_root.find(f"{{{NS_MAIN}}}calcPr")
    if calc_pr is None:
        calc_pr = ET.SubElement(wb_root, f"{{{NS_MAIN}}}calcPr")
    calc_pr.attrib["fullCalcOnLoad"] = "1"
    files["xl/workbook.xml"] = ET.tostring(wb_root, encoding="utf-8", xml_declaration=True)

    wb_rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rel_target_by_id = {rel.attrib["Id"]: rel.attrib["Target"] for rel in wb_rels_root}

    name_to_sheet_path = {}
    for sh_el in wb_root.findall(f".//{{{NS_MAIN}}}sheet"):
        rid = sh_el.attrib[f"{{{NS_REL_DOC}}}id"]
        target = rel_target_by_id[rid].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        name_to_sheet_path[sh_el.attrib["name"]] = target

    ET.register_namespace("", NS_CT)
    ct_root = ET.fromstring(files["[Content_Types].xml"])
    existing_defaults = {el.attrib.get("Extension", "").lower() for el in ct_root if el.tag.endswith("Default")}
    existing_overrides = {el.attrib.get("PartName", "") for el in ct_root if el.tag.endswith("Override")}

    def ensure_default_ext(ext, ctype):
        if ext.lower() not in existing_defaults:
            el = ET.Element(f"{{{NS_CT}}}Default", {"Extension": ext.lower(), "ContentType": ctype})
            ct_root.insert(0, el)
            existing_defaults.add(ext.lower())

    drawing_counter = 1
    for sheet_name, info in sheet_drawings.items():
        sheet_path = name_to_sheet_path.get(sheet_name)
        if not sheet_path or sheet_path not in files:
            continue

        d_name = f"drawing{drawing_counter}.xml"
        drawing_counter += 1
        d_zip_path = f"xl/drawings/{d_name}"
        d_rels_path = f"xl/drawings/_rels/{d_name}.rels"

        files[d_zip_path] = info["drawing_xml"]
        if info["drawing_rels"]:
            files[d_rels_path] = info["drawing_rels"]

        for media_name, media_bytes in info["media"].items():
            files[f"xl/media/{media_name}"] = media_bytes
            ext = os.path.splitext(media_name)[1].lstrip(".").lower()
            if ext == "png":
                ensure_default_ext("png", "image/png")
            elif ext in ("jpg", "jpeg"):
                ensure_default_ext(ext, "image/jpeg")

        override_part = f"/{d_zip_path}"
        if override_part not in existing_overrides:
            ET.SubElement(ct_root, f"{{{NS_CT}}}Override", {
                "PartName": override_part,
                "ContentType": DRAWING_CONTENT_TYPE,
            })
            existing_overrides.add(override_part)

        srels_path = sheet_path.replace("worksheets/", "worksheets/_rels/") + ".rels"
        ET.register_namespace("", NS_REL_PKG)
        if srels_path in files:
            srels_root = ET.fromstring(files[srels_path])
        else:
            srels_root = ET.Element(f"{{{NS_REL_PKG}}}Relationships")

        used_rids = {rel.attrib["Id"] for rel in srels_root}
        rid_num = 1
        while f"rId{rid_num}" in used_rids:
            rid_num += 1
        new_rid = f"rId{rid_num}"

        ET.SubElement(srels_root, f"{{{NS_REL_PKG}}}Relationship", {
            "Id": new_rid,
            "Type": DRAWING_REL_TYPE,
            "Target": f"../drawings/{d_name}",
        })
        files[srels_path] = ET.tostring(srels_root, encoding="utf-8", xml_declaration=True)

        ET.register_namespace("", NS_MAIN)
        ET.register_namespace("r", NS_REL_DOC)
        ws_root = ET.fromstring(files[sheet_path])
        for old_dr in list(ws_root.findall(f"{{{NS_MAIN}}}drawing")):
            ws_root.remove(old_dr)

        # Urutan OOXML menempatkan <drawing> sebelum legacyDrawing, picture, tableParts, dan extLst.
        drawing_el = ET.Element(f"{{{NS_MAIN}}}drawing", {f"{{{NS_REL_DOC}}}id": new_rid})
        after_tags = {
            f"{{{NS_MAIN}}}legacyDrawing",
            f"{{{NS_MAIN}}}legacyDrawingHF",
            f"{{{NS_MAIN}}}drawingHF",
            f"{{{NS_MAIN}}}picture",
            f"{{{NS_MAIN}}}oleObjects",
            f"{{{NS_MAIN}}}controls",
            f"{{{NS_MAIN}}}webPublishItems",
            f"{{{NS_MAIN}}}tableParts",
            f"{{{NS_MAIN}}}extLst",
        }
        insert_pos = len(ws_root)
        for i, child in enumerate(ws_root):
            if child.tag in after_tags:
                insert_pos = i
                break
        ws_root.insert(insert_pos, drawing_el)
        files[sheet_path] = ET.tostring(ws_root, encoding="utf-8", xml_declaration=True)

    ET.register_namespace("", NS_CT)
    files["[Content_Types].xml"] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    # Isi cache <v> agar nilai rumus langsung tampil sebelum Excel menghitung ulang.
    if cached_values:
        ET.register_namespace("", NS_MAIN)
        ET.register_namespace("r", NS_REL_DOC)
        for sheet_name, cell_map in cached_values.items():
            sheet_path = name_to_sheet_path.get(sheet_name)
            if not sheet_path or sheet_path not in files:
                continue
            ws_root = ET.fromstring(files[sheet_path])
            for c_el in ws_root.findall(f".//{{{NS_MAIN}}}c"):
                ref = c_el.attrib.get("r")
                if ref in cell_map:
                    v_el = c_el.find(f"{{{NS_MAIN}}}v")
                    if v_el is None:
                        v_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}v")
                    v_el.text = str(cell_map[ref])
            files[sheet_path] = ET.tostring(ws_root, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for fname, content in files.items():
            zout.writestr(fname, content)


def _reset_cell_style(cell):
    cell.font = openpyxl.styles.Font()
    cell.fill = openpyxl.styles.PatternFill()
    cell.border = openpyxl.styles.Border()
    cell.alignment = openpyxl.styles.Alignment()
    cell.number_format = "General"
    cell.protection = openpyxl.styles.Protection()


def _copy_cell_style(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)
    else:
        _reset_cell_style(dst_cell)


def _copy_row_styles(ws, src_row, dst_row, max_col):
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for col in range(1, max_col + 1):
        _copy_cell_style(ws.cell(src_row, col), ws.cell(dst_row, col))


def _last_non_empty_row(ws, max_col):
    for r in range(min(ws.max_row, 100), 0, -1):
        for c in range(1, max_col + 1):
            if ws.cell(r, c).value is not None:
                return r
    return 1


def _insert_rows_merge_safe(ws, insert_at, count, max_col):
    """Sisipkan baris sambil menggeser merged cells di bawahnya yang tidak otomatis digeser openpyxl."""
    if count <= 0:
        return
    last_row = max(_last_non_empty_row(ws, max_col), insert_at)

    to_shift = []
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= insert_at:
            to_shift.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
            ws.unmerge_cells(str(rng))

    for r in range(last_row, insert_at - 1, -1):
        new_r = r + count
        ws.row_dimensions[new_r].height = ws.row_dimensions[r].height
        for c in range(1, max_col + 1):
            src = ws.cell(r, c)
            dst = ws.cell(new_r, c)
            dst.value = src.value
            _copy_cell_style(src, dst)
            src.value = None

    for r1, c1, r2, c2 in to_shift:
        ws.merge_cells(start_row=r1 + count, start_column=c1, end_row=r2 + count, end_column=c2)


def _delete_rows_merge_safe(ws, start_row, count, max_col):
    """Hapus baris sambil menggeser merged cells dan membersihkan sisa style di baris bawah."""
    if count <= 0:
        return
    end_del = start_row + count - 1
    last_row = max(_last_non_empty_row(ws, max_col), end_del)

    to_shift = []
    for rng in list(ws.merged_cells.ranges):
        if rng.max_row >= start_row:
            ws.unmerge_cells(str(rng))
            if rng.min_row > end_del:
                to_shift.append((rng.min_row - count, rng.min_col, rng.max_row - count, rng.max_col))

    for r in range(end_del + 1, last_row + 1):
        new_r = r - count
        ws.row_dimensions[new_r].height = ws.row_dimensions[r].height
        for c in range(1, max_col + 1):
            src = ws.cell(r, c)
            dst = ws.cell(new_r, c)
            dst.value = src.value
            _copy_cell_style(src, dst)

    for r in range(last_row - count + 1, last_row + 1):
        ws.row_dimensions[r].height = None
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.value = None
            _reset_cell_style(cell)

    for r1, c1, r2, c2 in to_shift:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)


def _replace_placeholders_in_sheet(ws, data_dict, max_row=60, max_col=20):
    ordered_keys = sorted(data_dict.keys(), key=len, reverse=True)
    for r in range(1, min(ws.max_row, max_row) + 1):
        for c in range(1, min(ws.max_column, max_col) + 1):
            cell = ws.cell(r, c)
            val = cell.value
            if not isinstance(val, str) or val.startswith("="):
                continue
            # Pertahankan tipe numerik agar rumus Excel tidak menghasilkan #VALUE!.
            stripped = val.strip()
            if stripped in data_dict and isinstance(data_dict[stripped], (int, float)):
                cell.value = data_dict[stripped]
                continue
            new_val = val
            for k in ordered_keys:
                if k in new_val:
                    new_val = new_val.replace(k, str(data_dict[k]))
            if new_val != val:
                cell.value = new_val


def _configure_print_setup(ws, print_area, orientation, fit_height=1, title_rows=None):
    """Atur PrintArea, orientasi A4, fit-to-page, dan hapus manual page break agar cetakan selalu rapi."""
    ws.print_area = print_area
    ws.page_setup.orientation = orientation
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_setup.scale = None
    ws.print_options.horizontalCentered = True
    ws.row_breaks.brk = []
    ws.col_breaks.brk = []
    ws.print_title_rows = title_rows


def _process_tth_ases(ws, daftar_asesor, qty_per_asesor, nama_kejuruan, nama_skema, tgl_ringkas, data_dict):
    # Format teks mencegah Excel mengubah rentang tanggal menjadi serial date.
    ws["F12"].number_format = "@"
    # J12 di template bertipe General; salin format Rp dari K12 agar langsung tampil.
    rp_fmt = ws["K12"].number_format
    ws["J12"].number_format = rp_fmt

    last_row = 25
    if len(daftar_asesor) == 2:
        _insert_rows_merge_safe(ws, insert_at=13, count=1, max_col=14)
        _copy_row_styles(ws, src_row=12, dst_row=13, max_col=13)
        # Perkecil tinggi baris agar 2 asesor tetap muat 1 halaman landscape.
        ws.row_dimensions[12].height = 85
        ws.row_dimensions[13].height = 85

        ws["A13"].value = 2
        ws["B13"].value = daftar_asesor[1]
        ws["C13"].value = nama_kejuruan
        ws["D13"].value = nama_skema
        ws["E13"].value = ws["E12"].value
        ws["F13"].value = tgl_ringkas
        ws["F13"].number_format = "@"
        ws["G13"].value = int(qty_per_asesor[1])
        ws["H13"].value = ws["H12"].value or "Asesi"
        ws["I13"].value = ws["I12"].value or TARIF_HONOR_PER_ASESI
        ws["J13"].value = "=G13*I13"
        ws["J13"].number_format = rp_fmt
        ws["K13"].value = "=J13*5/100"
        ws["L13"].value = "=J13-K13"
        ws["M13"].value = "2."

        ws["J14"].value = "=SUM(J12:J13)"
        ws["K14"].value = "=SUM(K12:K13)"
        ws["L14"].value = "=SUM(L12:L13)"
        last_row = 26

    _replace_placeholders_in_sheet(ws, data_dict, max_row=35, max_col=15)
    ws["G12"].value = int(qty_per_asesor[0])
    _configure_print_setup(ws, f"$A$1:$M${last_row}", orientation="landscape", fit_height=1)


def _process_ttk_panitia(ws, konsumsi_rows, data_dict):
    default_rows = 4
    first_row = 16
    target = len(konsumsi_rows)
    delta = target - default_rows

    if target < default_rows:
        _delete_rows_merge_safe(ws, start_row=first_row + target, count=default_rows - target, max_col=6)
    elif target > default_rows:
        _insert_rows_merge_safe(ws, insert_at=first_row + default_rows, count=delta, max_col=6)
        for r in range(first_row + default_rows, first_row + target):
            _copy_row_styles(ws, src_row=first_row, dst_row=r, max_col=5)

    for idx, (nama, jabatan, tanggal) in enumerate(konsumsi_rows):
        r = first_row + idx
        ws.cell(r, 1).value = idx + 1
        ws.cell(r, 2).value = nama
        ws.cell(r, 3).value = jabatan
        ws.cell(r, 4).value = tanggal
        ws.cell(r, 4).number_format = "@"
        ws.cell(r, 5).value = None

    _replace_placeholders_in_sheet(ws, data_dict, max_row=35 + max(delta, 0), max_col=6)
    _configure_print_setup(ws, f"$A$1:$E${28 + delta}", orientation="portrait", fit_height=1)


def _process_peserta_sheet(ws, list_asesi, data_dict):
    first_row = 16
    target = len(list_asesi)
    delta = target - DEFAULT_ASESI_ROWS

    # Dukung layout 3 pasang TTD (C:H) maupun 1 pasang TTD (C:D).
    has_triple_ttd = ws.cell(15, 5).value is not None and ws.cell(15, 7).value is not None
    style_max_col = 8 if has_triple_ttd else 4
    shift_max_col = 11 if has_triple_ttd else 7
    print_col_end = "H" if has_triple_ttd else "D"
    orientation = "landscape" if has_triple_ttd else "portrait"

    if target < DEFAULT_ASESI_ROWS:
        _delete_rows_merge_safe(ws, start_row=first_row + target, count=DEFAULT_ASESI_ROWS - target, max_col=shift_max_col)
    elif target > DEFAULT_ASESI_ROWS:
        _insert_rows_merge_safe(ws, insert_at=first_row + DEFAULT_ASESI_ROWS, count=delta, max_col=shift_max_col)
        for num in range(DEFAULT_ASESI_ROWS + 1, target + 1):
            r = first_row + num - 1
            src_r = 30 if num % 2 == 1 else 31  # R30 = gaya ganjil, R31 = gaya genap
            _copy_row_styles(ws, src_row=src_r, dst_row=r, max_col=style_max_col)
            ws.cell(r, 1).value = num
            ws.cell(r, 2).value = list_asesi[num - 1]
            odd_col_offset = 0 if num % 2 == 1 else 1
            pairs = (3, 5, 7) if has_triple_ttd else (3,)
            for base_c in pairs:
                ws.cell(r, base_c).value = num if odd_col_offset == 0 else None
                ws.cell(r, base_c + 1).value = num if odd_col_offset == 1 else None

    _replace_placeholders_in_sheet(ws, data_dict, max_row=45 + max(delta, 0), max_col=shift_max_col)
    # Bila asesi <= 24 muat 1 halaman; bila > 24 pecah vertikal otomatis dengan header tabel berulang.
    fit_h = 1 if target <= MAX_ASESI_SATU_HALAMAN else 0
    title_rows = None if fit_h == 1 else "15:15"
    _configure_print_setup(ws, f"$A$1:${print_col_end}${40 + delta}", orientation=orientation, fit_height=fit_h, title_rows=title_rows)


def _process_rekap_ujk(ws, list_asesi, data_dict):
    first_row = 18
    last_default_row = first_row + DEFAULT_ASESI_ROWS - 1
    target = len(list_asesi)
    delta = target - DEFAULT_ASESI_ROWS

    # Lepas merge vertikal kolom ASESOR sebelum ubah jumlah baris.
    for rng in list(ws.merged_cells.ranges):
        if rng.min_col == 4 and rng.max_col == 4 and rng.min_row == first_row:
            ws.unmerge_cells(str(rng))

    if target < DEFAULT_ASESI_ROWS:
        _delete_rows_merge_safe(ws, start_row=first_row + target, count=DEFAULT_ASESI_ROWS - target, max_col=11)
    elif target > DEFAULT_ASESI_ROWS:
        _insert_rows_merge_safe(ws, insert_at=last_default_row + 1, count=delta, max_col=11)
        for num in range(DEFAULT_ASESI_ROWS + 1, target + 1):
            r = first_row + num - 1
            _copy_row_styles(ws, src_row=last_default_row, dst_row=r, max_col=6)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
            ws.cell(r, 1).value = num
            ws.cell(r, 2).value = list_asesi[num - 1]

    if target > 1:
        ws.merge_cells(start_row=first_row, start_column=4, end_row=first_row + target - 1, end_column=4)

    _replace_placeholders_in_sheet(ws, data_dict, max_row=48 + max(delta, 0), max_col=11)
    fit_h = 1 if target <= MAX_ASESI_SATU_HALAMAN else 0
    title_rows = None if fit_h == 1 else "16:17"
    _configure_print_setup(ws, f"$A$1:$F${42 + delta}", orientation="portrait", fit_height=fit_h, title_rows=title_rows)


def generate_excel_adm(config):
    """Buat 1 file Excel administrasi UJK (8 sheet template, Kop Surat dan rumus utuh)."""
    if not os.path.exists(TEMPLATE_EXCEL):
        raise FileNotFoundError(f"Template Excel tidak ditemukan: {TEMPLATE_EXCEL}")

    list_asesi = config["list_asesi"]
    daftar_asesor = config["daftar_asesor"]
    total_asesi = len(list_asesi)
    tahun_pembuatan = str(config.get("tahun_pembuatan") or datetime.now().year)

    tgl_1_norm, tgl_2_norm, hari_tgl_ujk, tgl_ringkas, bulan_ujk, tahun_ujk = format_rentang_tanggal(
        config["hari_1"], config["tgl_1"], config.get("hari_2"), config.get("tgl_2")
    )

    nama_kegiatan_lengkap, program_lengkap = build_label_kegiatan(
        config["jenis_kegiatan"], config["singkatan_kegiatan"], config["batch"], config["nama_skema"]
    )

    # Asesor mendapat konsumsi di semua hari UJK; PJ & Sekre hanya hari pertama jika dipilih.
    tanggal_hari_list = [tgl_1_norm] + ([tgl_2_norm] if tgl_2_norm else [])
    konsumsi_rows = []
    for nama_asesor in daftar_asesor:
        for tgl in tanggal_hari_list:
            konsumsi_rows.append((nama_asesor, "Asesor", tgl))
    if config["pj_sekre_dapat_konsumsi"]:
        konsumsi_rows.append((config["nama_pj"], "Penanggungjawab", tgl_1_norm))
        konsumsi_rows.append((config["nama_sekre"], "Sekretariat Uji", tgl_1_norm))

    qty_per_asesor = split_asesi_balanced(total_asesi, len(daftar_asesor))
    honor_rows = []
    for nama_asesor, qty in zip(daftar_asesor, qty_per_asesor):
        bruto = qty * TARIF_HONOR_PER_ASESI
        pph = bruto * PERSEN_PPH // 100
        honor_rows.append({
            "nama": nama_asesor,
            "qty": qty,
            "bruto": bruto,
            "pph": pph,
            "diterima": bruto - pph,
        })
    total_bruto = sum(r["bruto"] for r in honor_rows)

    data = {
        "{{ PROGRAM_LENGKAP }}": program_lengkap,
        "{{ NAMA_KEGIATAN }}": nama_kegiatan_lengkap,
        "{{ NAMA_SKEMA }}": config["nama_skema"],
        "{{ NAMA_KEJURUAN }}": config["nama_kejuruan"],
        "{{ LSP_PENGUJI }}": config["lsp_penguji"],
        "{{ NAMA_TUK }}": config["nama_tuk"],
        "{{ JUMLAH_ASESI }}": total_asesi,
        "{{ HARI_TANGGAL_UJK }}": hari_tgl_ujk,
        "{{ TANGGAL_RINGKAS }}": tgl_ringkas,
        "{{ ASESOR_1 }}": daftar_asesor[0],
        "{{ ASESOR_2 }}": daftar_asesor[1] if len(daftar_asesor) > 1 else "",
        "{{ NAMA_PJ }}": config["nama_pj"],
        "{{ NAMA_SEKRE }}": config["nama_sekre"],
        "{{ JUMLAH_KONSUMSI }}": len(konsumsi_rows),
        "{{ NO_SK }}": config["no_sk"],
        "{{ TANGGAL_SK }}": config["tanggal_sk"],
        "{{ TERBILANG_HONOR }}": terbilang_rupiah(total_bruto),
        "{{ QTY_1 }}": int(qty_per_asesor[0]),
        "DIPA Tahun Anggaran 2026": f"DIPA Tahun Anggaran {tahun_pembuatan}",
        "{{ BULAN }} 2026": f"{bulan_ujk} {tahun_ujk}",
        "{{ BULAN }}": bulan_ujk,
    }
    for idx, nama in enumerate(list_asesi, 1):
        data[f"{{{{ ASESI_{idx} }}}}"] = nama

    pruned_buf, sheet_drawings = _extract_target_workbook_and_drawings(TEMPLATE_EXCEL, TARGET_SHEETS)
    wb = openpyxl.load_workbook(pruned_buf)

    _process_tth_ases(
        wb["TTH ASES"], daftar_asesor, qty_per_asesor,
        config["nama_kejuruan"], config["nama_skema"], tgl_ringkas, data,
    )
    _replace_placeholders_in_sheet(wb["DH ASES "], data, max_row=30, max_col=6)
    _configure_print_setup(wb["DH ASES "], "$A$1:$E$26", orientation="landscape", fit_height=1)
    _replace_placeholders_in_sheet(wb["DH PS"], data, max_row=30, max_col=6)
    _configure_print_setup(wb["DH PS"], "$A$1:$E$26", orientation="portrait", fit_height=1)
    _process_ttk_panitia(wb["TTK ASES, PS"], konsumsi_rows, data)
    for sheet_pst in PESERTA_ZIGZAG_SHEETS:
        if sheet_pst in wb.sheetnames:
            _process_peserta_sheet(wb[sheet_pst], list_asesi, data)
    _process_rekap_ujk(wb["REKAP UJK "], list_asesi, data)

    # Pastikan hanya sheet pertama yang aktif/terpilih agar Excel tidak mengelompokkan sheet saat cetak.
    wb.active = 0
    for idx, ws in enumerate(wb.worksheets):
        ws.sheet_view.tabSelected = (idx == 0)

    os.makedirs(FOLDER_OUTPUT, exist_ok=True)
    out_filename = build_output_filename(
        config["singkatan_kegiatan"], config["batch"], config["nama_tuk"], config["nama_skema"]
    )
    path_out = os.path.join(FOLDER_OUTPUT, out_filename)

    if os.path.exists(path_out):
        try:
            os.remove(path_out)
        except PermissionError:
            raise PermissionError(
                f"File sedang terbuka di Excel, tutup terlebih dahulu: {out_filename}"
            )

    tth_cache = {
        "J12": honor_rows[0]["bruto"],
        "K12": honor_rows[0]["pph"],
        "L12": honor_rows[0]["diterima"],
    }
    if len(honor_rows) == 2:
        tth_cache.update({
            "J13": honor_rows[1]["bruto"],
            "K13": honor_rows[1]["pph"],
            "L13": honor_rows[1]["diterima"],
            "J14": total_bruto,
            "K14": sum(r["pph"] for r in honor_rows),
            "L14": sum(r["diterima"] for r in honor_rows),
        })
    else:
        tth_cache.update({
            "J13": total_bruto,
            "K13": honor_rows[0]["pph"],
            "L13": honor_rows[0]["diterima"],
        })

    wb.save(path_out)
    wb.close()
    _restore_drawings_and_calc(path_out, sheet_drawings, cached_values={"TTH ASES": tth_cache})

    return path_out, honor_rows, konsumsi_rows


def _input_wajib(prompt):
    while True:
        val = input(prompt).strip()
        if val:
            return val
        print("[!] Input tidak boleh kosong.")


def _input_pilihan(prompt, valid_values, default=None):
    while True:
        raw = input(prompt).strip().lower()
        if not raw and default is not None:
            return default
        if raw in valid_values:
            return raw
        print(f"[!] Pilih salah satu dari: {', '.join(valid_values)}.")


def pilih_jenis_kegiatan():
    print("Pilih Jenis Kegiatan:")
    for idx, (nama, _) in enumerate(PILIHAN_KEGIATAN, 1):
        print(f"  {idx}. {nama}")
    pilihan = int(_input_pilihan(
        f"Pilih nomor kegiatan (1-{len(PILIHAN_KEGIATAN)}): ",
        tuple(str(i) for i in range(1, len(PILIHAN_KEGIATAN) + 1)),
    ))
    return PILIHAN_KEGIATAN[pilihan - 1]


def input_daftar_asesi():
    print("\n--- [4/4] INPUT DAFTAR ASESI ---")
    print("Masukkan nama asesi satu per satu. Tekan ENTER kosong untuk SELESAI.")
    list_asesi = []
    while True:
        nama = input(f"Nama Asesi ke-{len(list_asesi) + 1}: ").strip()
        if not nama:
            if list_asesi:
                return list_asesi
            print("[!] Daftar asesi tidak boleh kosong.")
            continue
        list_asesi.append(nama)


def main():
    print("==================================================")
    print("   OTOMATISASI ADMINISTRASI UJK (EXCEL TEMPLATE)  ")
    print("==================================================\n")

    print("--- [1/4] DATA UMUM KEGIATAN ---")
    jenis_kegiatan, singkatan_kegiatan = pilih_jenis_kegiatan()
    batch = input("Batch (contoh: Batch 5 ABT / Batch 5 NonABT, kosongkan jika tidak ada): ").strip()
    nama_skema = _input_wajib("Nama Program / Skema (contoh: Peracikan Minuman Kopi): ")
    nama_kejuruan = _input_wajib("Nama Kejuruan (contoh: Pariwisata): ")
    lsp_penguji = input(f"LSP Penguji [default: {DEFAULT_LSP}]: ").strip() or DEFAULT_LSP
    nama_tuk = _input_wajib("Nama TUK (contoh: TMT Garasi Kopi Eatery): ")

    print("\n--- [2/4] TANGGAL PELAKSANAAN & PERSONEL ---")
    jumlah_hari = int(_input_pilihan("Jumlah Hari Pelaksanaan UJK (1/2) [default 2]: ", ("1", "2"), default="2"))
    hari_1 = _input_wajib("Hari UJK - Hari 1 (contoh: Kamis): ")
    tgl_1 = _input_wajib("Tanggal UJK - Hari 1 (contoh: 03 Desember 2026): ")
    hari_2, tgl_2 = None, None
    if jumlah_hari == 2:
        hari_2 = _input_wajib("Hari UJK - Hari 2 (contoh: Jumat): ")
        tgl_2 = _input_wajib("Tanggal UJK - Hari 2 (contoh: 04 Desember 2026): ")

    jumlah_asesor = int(_input_pilihan("\nJumlah Asesor (1/2) [default 1]: ", ("1", "2"), default="1"))
    daftar_asesor = []
    for i in range(1, jumlah_asesor + 1):
        label = f"Nama Asesor {i}: " if jumlah_asesor == 2 else "Nama Asesor: "
        daftar_asesor.append(_input_wajib(label))

    nama_pj = _input_wajib("Nama Penanggung Jawab (PJ): ")
    nama_sekre = _input_wajib("Nama Sekretariat Uji: ")
    pj_sekre_konsum = _input_pilihan(
        "Apakah PJ dan Sekretariat Uji mendapatkan konsumsi? (y/n) [default n]: ",
        ("y", "n"),
        default="n",
    ) == "y"

    print("\n--- [3/4] DATA SK (TTH ASES) ---")
    no_sk = _input_wajib("Nomor SK (contoh: 2.26/336/LP.05.01/XI/2026): ")
    tanggal_sk = _input_wajib("Tanggal SK (contoh: 30 November 2026): ")

    list_asesi = input_daftar_asesi()

    config = {
        "jenis_kegiatan": jenis_kegiatan,
        "singkatan_kegiatan": singkatan_kegiatan,
        "batch": batch,
        "nama_skema": nama_skema,
        "nama_kejuruan": nama_kejuruan,
        "lsp_penguji": lsp_penguji,
        "nama_tuk": nama_tuk,
        "hari_1": hari_1,
        "tgl_1": tgl_1,
        "hari_2": hari_2,
        "tgl_2": tgl_2,
        "daftar_asesor": daftar_asesor,
        "nama_pj": nama_pj,
        "nama_sekre": nama_sekre,
        "pj_sekre_dapat_konsumsi": pj_sekre_konsum,
        "no_sk": no_sk,
        "tanggal_sk": tanggal_sk,
        "list_asesi": list_asesi,
    }

    print(f"\nMemproses pembuatan file Excel Administrasi UJK ({len(TARGET_SHEETS)} sheet)...")
    try:
        path_out, honor_rows, konsumsi_rows = generate_excel_adm(config)
    except Exception as e:
        print(f"\n[!] Gagal membuat file Excel: {e}")
        return

    print("\n--- RINGKASAN ---")
    print(f"File Output         : {os.path.basename(path_out)}")
    print(f"Total Asesi         : {len(list_asesi)} orang")
    print(f"Baris Konsumsi      : {len(konsumsi_rows)} paket")
    for item in honor_rows:
        print(
            f"Honor {item['nama']}: {item['qty']} asesi | "
            f"Bruto {format_rupiah(item['bruto'])} | "
            f"PPh 5% {format_rupiah(item['pph'])} | "
            f"Diterima {format_rupiah(item['diterima'])}"
        )
    print("\n==================================================")
    print(f" SELESAI! File tersimpan di: '{path_out}'")
    print("==================================================")


if __name__ == "__main__":
    main()
