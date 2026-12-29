"""
PDF RAB Siskeudes Parser & Excel Template Reader/Writer for Auto-Input RAB Rinci (SILTAP & Belanja Desa).

Mendukung:
1. Import langsung dari PDF cetak Siskeudes ("RENCANA ANGGARAN BIAYA" maupun "PERUBAHAN RENCANA ANGGARAN BIAYA").
   - Selalu mengambil kolom SEMULA (volume & harga satuan awal, BUKAN kolom MENJADI).
   - Otomatis mengelompokkan rincian berdasarkan Kode Rekening (misal 5.1.2.01, 5.1.2.02).
2. Template Excel (.xlsx) RAB Rinci lengkap dengan pencatatan STATUS ('SUKSES') untuk fitur resume anti-dobel.
"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from excel_template import check_excel_writable, parse_indonesian_number

SHEET_RAB = "Data_RAB"
SHEET_GUIDE = "Panduan_RAB"

# Pemetaan kode Sumberdana standar Siskeudes v2.0.9 -> nama & prefix pencarian TDBLookupComboBox
SUMBERDANA_CODE_TO_NAME: dict[str, str] = {
    "ADD": "Alokasi Dana Desa",
    "DDS": "Dana Desa",
    "PAD": "Pendapatan Asli Desa",
    "PBH": "Penerimaan Bagi Hasil Pajak Retribusi",
    "PBP": "Penerimaan Bantuan Keuangan Provinsi",
    "PBK": "Penerimaan Bantuan Keuangan Kabupaten",
    "SWD": "Swadaya, Partisipasi dan Gotong Royong",
    "DLL": "Pendapatan Lain-lain",
}

# Prefix singkat dan unik untuk incremental keyboard lookup pada Delphi TDBLookupComboBox
SUMBERDANA_SEARCH_PREFIX: dict[str, str] = {
    "ADD": "Alokasi Dana Desa",
    "DDS": "Dana Desa",
    "PAD": "Pendapatan Asli Desa",
    "PBH": "Penerimaan Bagi Hasil",
    "PBP": "Penerimaan Bantuan Keuangan Prov",
    "PBK": "Penerimaan Bantuan Keuangan Kab",
    "SWD": "Swadaya",
    "DLL": "Pendapatan Lain",
}

RAB_HEADERS = [
    "Kode_Rekening",
    "Nama_Rekening",
    "Nomor_Urut",
    "Uraian",
    "Jumlah_Satuan",
    "Satuan",
    "Harga_Satuan",
    "Sumberdana",
    "STATUS",
    "CATATAN",
]

RAB_HEADER_ALIASES = {
    "kode_rekening": "Kode_Rekening",
    "kode rekening": "Kode_Rekening",
    "rekening": "Kode_Rekening",
    "kode": "Kode_Rekening",
    "nama_rekening": "Nama_Rekening",
    "nama rekening": "Nama_Rekening",
    "nomor_urut": "Nomor_Urut",
    "nomor urut": "Nomor_Urut",
    "no_urut": "Nomor_Urut",
    "no urut": "Nomor_Urut",
    "no": "Nomor_Urut",
    "uraian": "Uraian",
    "keterangan": "Uraian",
    "jumlah_satuan": "Jumlah_Satuan",
    "jumlah satuan": "Jumlah_Satuan",
    "volume": "Jumlah_Satuan",
    "vol": "Jumlah_Satuan",
    "qty": "Jumlah_Satuan",
    "satuan": "Satuan",
    "unit": "Satuan",
    "harga_satuan": "Harga_Satuan",
    "harga satuan": "Harga_Satuan",
    "harga": "Harga_Satuan",
    "nilai": "Harga_Satuan",
    "sumberdana": "Sumberdana",
    "sumber_dana": "Sumberdana",
    "sumber dana": "Sumberdana",
    "sd": "Sumberdana",
    "status": "STATUS",
    "catatan": "CATATAN",
}


@dataclass
class RabRow:
    row_id: int  # Excel row (>=2) when loaded from Excel, or 1-based sequence when from PDF
    kode_rekening: str
    nama_rekening: str
    nomor_urut: str
    uraian: str
    jumlah_satuan: float
    satuan: str
    harga_satuan: float
    sumberdana: str
    status: str = ""
    catatan: str = ""
    from_excel: bool = False

    @property
    def is_done(self) -> bool:
        return self.status.strip().upper() == "SUKSES"

    @property
    def total_anggaran(self) -> float:
        return round(self.jumlah_satuan * self.harga_satuan, 2)


def normalize_sumberdana_code(raw: str) -> str:
    """Resolve 'ADD', 'Alokasi Dana Desa', 'Alokasi Dana Desa (ADD)' -> canonical code or cleaned label."""
    s = (raw or "").strip()
    if not s:
        return ""
    up = s.upper()
    if up in SUMBERDANA_CODE_TO_NAME:
        return up
    m = re.search(r"\(([A-Z]{2,5})\)", up)
    if m and m.group(1) in SUMBERDANA_CODE_TO_NAME:
        return m.group(1)
    low = s.lower()
    for code, full in SUMBERDANA_CODE_TO_NAME.items():
        if low == full.lower() or low in full.lower():
            return code
    return s


def resolve_sumberdana_label(raw: str) -> str:
    """Return the display label Siskeudes expects in Sumberdana dropdown."""
    code = normalize_sumberdana_code(raw)
    return SUMBERDANA_CODE_TO_NAME.get(code, raw.strip())


def resolve_sumberdana_search_text(raw: str) -> str:
    """Return the incremental search string for Delphi TDBLookupComboBox."""
    code = normalize_sumberdana_code(raw)
    if code in SUMBERDANA_SEARCH_PREFIX:
        return SUMBERDANA_SEARCH_PREFIX[code]
    return (raw or "").strip()


def format_qty_for_typing(val: float) -> str:
    """Format Jumlah Satuan: 12.0 -> '12', 12.5 -> '12,5'."""
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def normalize_nomor_urut(raw: Any) -> str:
    s = str(raw or "").strip().rstrip(".")
    if not s:
        return ""
    if s.isdigit():
        return s.zfill(2)
    return s[:4]


# Regex for Rekening header line in Siskeudes RAB PDF: e.g. "5.1.2.01.   Penghasilan Tetap Perangkat Desa   273.000.000,00"
_RE_REKENING = re.compile(
    r"^\s*(\d+\.\d+\.\d+\.\d+)\.?\s+(.+?)(?:\s{2,}[\d\.,]+.*)?$"
)

# Regex for Detail row line in Siskeudes RAB PDF (always captures the FIRST Volume + Satuan + Harga = SEMULA!)
_RE_DETAIL_LINE = re.compile(
    r"^\s*(\d{1,3})\.\s+(.+?)\s{2,}([A-Z]{2,5})\s+([\d\.,]+)\s+([A-Za-z][A-Za-z0-9/.\-]*)\s+([\d\.,]+)\s+([\d\.,]+)"
)

# Fallback regex when layout spacing between Uraian and Sumberdana is narrower (e.g., 1 space)
_RE_DETAIL_TIGHT = re.compile(
    r"^\s*(\d{1,3})\.\s+(.+?)\s+(ADD|DDS|PAD|PBH|PBP|PBK|SWD|DLL)\s+([\d\.,]+)\s+([A-Za-z][A-Za-z0-9/.\-]*)\s+([\d\.,]+)\s+([\d\.,]+)"
)


def parse_siskeudes_rab_pdf(pdf_path: str | Path) -> tuple[list[RabRow], dict[str, str], list[str]]:
    """
    Parse Siskeudes RAB / Perubahan RAB PDF using SEMULA columns (first Volume & Harga Satuan).

    Returns:
        rows: list[RabRow]
        rekening_map: dict[kode_rekening, nama_rekening]
        warnings: list[str]
    """
    from pypdf import PdfReader

    path = Path(pdf_path)
    if not path.is_file():
        raise FileNotFoundError(f"File PDF tidak ditemukan: {path}")

    reader = PdfReader(str(path))
    rows: list[RabRow] = []
    rekening_map: dict[str, str] = {}
    warnings: list[str] = []

    cur_rek_kode = ""
    cur_rek_nama = ""
    seq = 0

    for page_idx, page in enumerate(reader.pages, start=1):
        try:
            text = page.extract_text(extraction_mode="layout") or ""
        except Exception:
            text = page.extract_text() or ""

        for raw_line in text.splitlines():
            line = raw_line.rstrip()
            if not line.strip():
                continue

            # Check for 4-segment Rekening line (e.g. 5.1.2.01. Penghasilan Tetap Perangkat Desa)
            m_rek = _RE_REKENING.match(line)
            if m_rek:
                cur_rek_kode = m_rek.group(1).strip()
                cur_rek_nama = re.sub(r"\s+", " ", m_rek.group(2)).strip()
                rekening_map[cur_rek_kode] = cur_rek_nama
                continue

            # Check for detail item line (captures FIRST Volume, Satuan, Harga Satuan = SEMULA!)
            m_det = _RE_DETAIL_LINE.match(line) or _RE_DETAIL_TIGHT.match(line)
            if not m_det:
                continue

            no_urut = normalize_nomor_urut(m_det.group(1))
            uraian_raw = re.sub(r"\s+", " ", m_det.group(2)).strip()
            sumber_code = m_det.group(3).strip().upper()
            qty_val = parse_indonesian_number(m_det.group(4))
            satuan = m_det.group(5).strip()
            harga_val = parse_indonesian_number(m_det.group(6))

            if qty_val is None or harga_val is None:
                warnings.append(f"Hal {page_idx} No.{no_urut}: angka volume/harga tidak valid, dilewati.")
                continue

            if qty_val <= 0 or harga_val <= 0:
                warnings.append(
                    f"Hal {page_idx} [{cur_rek_kode or '-'}] No.{no_urut} '{uraian_raw}': "
                    "nilai SEMULA = 0 (baris baru perubahan/PAK), dilewati sesuai mode SEMULA."
                )
                continue

            if len(uraian_raw) > 50:
                warnings.append(
                    f"No.{no_urut} uraian melebihi 50 karakter ({len(uraian_raw)} chr), otomatis dipotong menjadi 50 karakter."
                )
            uraian = uraian_raw[:50]

            seq += 1
            rows.append(
                RabRow(
                    row_id=seq,
                    kode_rekening=cur_rek_kode or "UMUM",
                    nama_rekening=cur_rek_nama or "Rincian RAB",
                    nomor_urut=no_urut,
                    uraian=uraian,
                    jumlah_satuan=qty_val,
                    satuan=satuan,
                    harga_satuan=harga_val,
                    sumberdana=sumber_code,
                    status="",
                    catatan="",
                    from_excel=False,
                )
            )

    if not rows:
        warnings.append(
            "Tidak ditemukan baris rincian RAB pada PDF ini. Pastikan file adalah PDF cetak "
            "Rencana Anggaran Biaya / Perubahan RAB dari Siskeudes (bukan hasil scan gambar)."
        )

    return rows, rekening_map, warnings


def create_rab_template(
    output_path: str | Path,
    rows: list[RabRow] | None = None,
) -> Path:
    """Create a formatted Excel RAB Rinci workbook (either blank sample or populated from PDF rows)."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_RAB

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=11, color="0F172A")
    font_hint = Font(name="Calibri", size=10, italic=True, color="475569")

    fill_req = PatternFill("solid", fgColor="0F766E")   # Teal for required inputs
    fill_opt = PatternFill("solid", fgColor="1E3A8A")   # Navy for grouping info
    fill_res = PatternFill("solid", fgColor="475569")   # Slate for bot results
    fill_example = PatternFill("solid", fgColor="FEF9C3")

    ws.row_dimensions[1].height = 28
    for col_idx, title in enumerate(RAB_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = font_header
        if col_idx <= 2:
            cell.fill = fill_opt
        elif col_idx <= 8:
            cell.fill = fill_req
        else:
            cell.fill = fill_res
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    is_sample = rows is None
    if rows is None:
        data_matrix = [
            ["5.1.2.01", "Penghasilan Tetap Perangkat Desa", "01", "Penghasilan Tetap Sekretaris Desa", 12, "Bulan", 2500000, "ADD", "", "CONTOH - ganti/hapus baris ini"],
            ["5.1.2.01", "Penghasilan Tetap Perangkat Desa", "02", "Penghasilan Tetap Kaur Tata Usaha dan Umum", 12, "Bulan", 2250000, "ADD", "", "CONTOH - kode ADD/DDS/PAD/PBH/PBP/PBK"],
        ]
    else:
        data_matrix = [
            [
                r.kode_rekening,
                r.nama_rekening,
                r.nomor_urut,
                r.uraian[:50],
                r.jumlah_satuan,
                r.satuan,
                r.harga_satuan,
                r.sumberdana,
                r.status,
                r.catatan,
            ]
            for r in rows
        ]

    for r_idx, row_vals in enumerate(data_matrix, start=2):
        ws.row_dimensions[r_idx].height = 22
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = font_hint if (is_sample and c_idx == 10) else font_body
            if is_sample:
                cell.fill = fill_example
            cell.border = border
            if c_idx in (1, 3, 6, 8, 9):
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if c_idx in (1, 3):
                    cell.number_format = "@"
            elif c_idx in (5, 7):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    start_empty = len(data_matrix) + 2
    for r in range(start_empty, max(start_empty + 40, 80)):
        ws.cell(row=r, column=1).number_format = "@"
        ws.cell(row=r, column=3).number_format = "@"
        ws.cell(row=r, column=5).number_format = "#,##0"
        ws.cell(row=r, column=7).number_format = "#,##0"

    widths = {1: 15, 2: 34, 3: 12, 4: 44, 5: 14, 6: 12, 7: 16, 8: 18, 9: 16, 10: 36}
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.freeze_panes = "A2"

    # Guide sheet
    ws_g = wb.create_sheet(title=SHEET_GUIDE)
    guide = [
        ("PANDUAN AUTO-INPUT RAB RINCI / SILTAP SISKEUDES 2026", True),
        ("", False),
        ("1. KOLOM WAJIB (HEADER HIJAU TOSCA):", True),
        ("   - Nomor_Urut    : 2 digit (01, 02, 03, ...). Boleh dikosongkan jika ingin ikut nomor otomatis Siskeudes.", False),
        ("   - Uraian        : Maksimal 50 karakter (sesuai batas Max.50Chr di Siskeudes).", False),
        ("   - Jumlah_Satuan : Angka volume (contoh: 12).", False),
        ("   - Satuan        : Nama satuan (contoh: Bulan, OB, OK, Unit, Paket).", False),
        ("   - Harga_Satuan  : Nominal angka biasa tanpa 'Rp' (contoh: 2500000).", False),
        ("   - Sumberdana    : Kode singkat (ADD, DDS, PAD, PBH, PBP, PBK, SWD, DLL) atau nama lengkap.", False),
        ("", False),
        ("2. KOLOM PENGELOMPOKAN REKENING (HEADER BIRU TUA):", True),
        ("   - Kode_Rekening & Nama_Rekening dipakai untuk filter rekening di aplikasi bot (misal 5.1.2.01 vs 5.1.2.02).", False),
        ("", False),
        ("3. CARA AMAN MEMULAI:", True),
        ("   - Buka Siskeudes -> Data Entri -> Penganggaran -> Belanja -> pilih Kegiatan & Rekening -> tab ':: RAB Rinci ::'.", False),
        ("   - Pastikan tombol 'Tambah' aktif dan tutup Microsoft Excel sebelum klik Mulai.", False),
        ("   - Tes 1 baris dulu menggunakan Mode Simulasi (tanpa klik Simpan), lalu jalankan sungguhan.", False),
    ]
    for i, (txt, is_b) in enumerate(guide, start=1):
        c = ws_g.cell(row=i, column=1, value=txt)
        c.font = Font(name="Calibri", size=12 if i == 1 else 11, bold=is_b, color="0F766E" if is_b else "1E293B")
    ws_g.column_dimensions["A"].width = 108

    wb.save(out)
    return out


def _detect_rab_columns(ws) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        raw = ws.cell(row=1, column=col_idx).value
        if raw is None:
            continue
        key = str(raw).strip().lower().replace("  ", " ")
        canonical = RAB_HEADER_ALIASES.get(key)
        if canonical and canonical not in mapping:
            mapping[canonical] = col_idx
    return mapping


def load_rab_excel(excel_path: str | Path) -> tuple[list[RabRow], dict[str, str], list[str]]:
    """Read RAB Rinci rows from Excel workbook."""
    path = Path(excel_path)
    if not path.is_file():
        raise FileNotFoundError(f"File Excel tidak ditemukan: {path}")

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[SHEET_RAB] if SHEET_RAB in wb.sheetnames else wb.active
    cols = _detect_rab_columns(ws)

    missing = [c for c in ("Uraian", "Jumlah_Satuan", "Satuan", "Harga_Satuan") if c not in cols]
    if missing:
        wb.close()
        raise ValueError(
            f"Kolom wajib tidak ditemukan pada baris 1 Excel: {', '.join(missing)}. "
            "Gunakan tombol '+ Template Excel' atau 'Import PDF RAB'."
        )

    rows: list[RabRow] = []
    rekening_map: dict[str, str] = {}
    warnings: list[str] = []

    for r_idx in range(2, ws.max_row + 1):
        uraian_raw = ws.cell(row=r_idx, column=cols["Uraian"]).value
        qty_raw = ws.cell(row=r_idx, column=cols["Jumlah_Satuan"]).value
        satuan_raw = ws.cell(row=r_idx, column=cols["Satuan"]).value
        harga_raw = ws.cell(row=r_idx, column=cols["Harga_Satuan"]).value

        if all(v is None or str(v).strip() == "" for v in (uraian_raw, qty_raw, satuan_raw, harga_raw)):
            continue

        uraian = str(uraian_raw or "").strip()
        qty = parse_indonesian_number(qty_raw)
        satuan = str(satuan_raw or "").strip()
        harga = parse_indonesian_number(harga_raw)

        if not uraian or qty is None or qty <= 0 or not satuan or harga is None or harga <= 0:
            warnings.append(f"Baris Excel {r_idx}: data tidak lengkap/nilai <= 0, dilewati.")
            continue

        if len(uraian) > 50:
            warnings.append(f"Baris Excel {r_idx}: Uraian > 50 karakter, otomatis dipotong ke 50 karakter.")
            uraian = uraian[:50]

        kode_rek = str(ws.cell(row=r_idx, column=cols["Kode_Rekening"]).value or "").strip() if "Kode_Rekening" in cols else ""
        nama_rek = str(ws.cell(row=r_idx, column=cols["Nama_Rekening"]).value or "").strip() if "Nama_Rekening" in cols else ""
        if not kode_rek:
            kode_rek = "UMUM"
        if kode_rek not in rekening_map or (nama_rek and rekening_map[kode_rek] == "Rincian RAB"):
            rekening_map[kode_rek] = nama_rek or "Rincian RAB"

        no_urut = normalize_nomor_urut(ws.cell(row=r_idx, column=cols["Nomor_Urut"]).value) if "Nomor_Urut" in cols else ""
        sumber = str(ws.cell(row=r_idx, column=cols["Sumberdana"]).value or "").strip() if "Sumberdana" in cols else "ADD"
        status = str(ws.cell(row=r_idx, column=cols["STATUS"]).value or "").strip() if "STATUS" in cols else ""
        catatan = str(ws.cell(row=r_idx, column=cols["CATATAN"]).value or "").strip() if "CATATAN" in cols else ""

        rows.append(
            RabRow(
                row_id=r_idx,
                kode_rekening=kode_rek,
                nama_rekening=rekening_map[kode_rek],
                nomor_urut=no_urut,
                uraian=uraian,
                jumlah_satuan=qty,
                satuan=satuan,
                harga_satuan=harga,
                sumberdana=sumber or "ADD",
                status=status,
                catatan=catatan,
                from_excel=True,
            )
        )

    wb.close()
    return rows, rekening_map, warnings


def update_rab_excel_result(
    excel_path: str | Path,
    excel_row: int,
    status: str,
    catatan: str = "",
) -> None:
    """Write STATUS & CATATAN back to Excel row so resume skips completed rows."""
    path = Path(excel_path)
    wb = openpyxl.load_workbook(path)
    ws = wb[SHEET_RAB] if SHEET_RAB in wb.sheetnames else wb.active
    cols = _detect_rab_columns(ws)

    for col_name in ("STATUS", "CATATAN"):
        if col_name not in cols:
            next_col = ws.max_column + 1
            ws.cell(row=1, column=next_col, value=col_name)
            cols[col_name] = next_col

    st_cell = ws.cell(row=excel_row, column=cols["STATUS"], value=status)
    ws.cell(row=excel_row, column=cols["CATATAN"], value=catatan or dt.datetime.now().strftime("%H:%M:%S"))

    if status == "SUKSES":
        st_cell.fill = PatternFill("solid", fgColor="DCFCE7")
        st_cell.font = Font(name="Calibri", size=11, bold=True, color="166534")
    elif "ERROR" in status.upper():
        st_cell.fill = PatternFill("solid", fgColor="FEE2E2")
        st_cell.font = Font(name="Calibri", size=11, bold=True, color="991B1B")
    else:
        st_cell.fill = PatternFill("solid", fgColor="FEF3C7")
        st_cell.font = Font(name="Calibri", size=11, bold=True, color="92400E")

    wb.save(path)
    wb.close()
