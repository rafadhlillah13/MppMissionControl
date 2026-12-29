from __future__ import annotations

import base64
import copy
import difflib
import hashlib
import html as html_lib
import io
import json
import math
import os
import re
import urllib.parse
import uuid
import xml.etree.ElementTree as ET
import zlib
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st

# --- logo perusahaan: taruh file logo.png (atau .jpg/.jpeg/.svg/.webp) di folder yang sama dengan app.py, atau di folder assets/ ---
_LOGO_MIME = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".webp": "image/webp", ".svg": "image/svg+xml", ".gif": "image/gif"}


def find_logo():
    """Mengembalikan (path, data_uri) logo bila ada, selain itu (None, None)."""
    base = Path(__file__).resolve().parent
    for folder in (base, base / "assets"):
        for ext in _LOGO_MIME:
            p = folder / f"logo{ext}"
            if p.is_file():
                try:
                    return p, f"data:{_LOGO_MIME[ext]};base64," + base64.b64encode(p.read_bytes()).decode()
                except OSError:
                    return None, None
    return None, None


LOGO_PATH, LOGO_URI = find_logo()
_ICON = str(LOGO_PATH) if LOGO_PATH is not None and LOGO_PATH.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp", ".gif") else "📊"

st.set_page_config(page_title="MPP Mission Control", page_icon=_ICON, layout="wide", initial_sidebar_state="collapsed")


# ============================================================================
# 1. KONSTANTA DAN UTILITAS
# ============================================================================
# --------------------------------------------------------------------------
EDIT_FIELDS = ["Position", "Directorate", "Sub-Directorate", "Division", "Department", "Section",
               "Category 1", "Category 2", "Grade", "Employment Status", "FINMOD", "Ecosystem", "Sources",
               "Cost Alocation", "Work Location", "Project Based?", "Last Status", "Confirmation LS",
               "Skilled/Non Skilled", "Core/Non Core", "OD Remarks"]

TYPES = {
    "isi": ("Isi posisi vacant", "Pengisian", "Masukkan karyawan yang sudah join ke MPP Id ini."),
    "kosong": ("Karyawan keluar, posisi jadi vacant", "Pengisian", "Slot tetap dihitung, hanya karyawannya dikosongkan. Pilih alasannya supaya pergerakan bisa dianalisis."),
    "promosi": ("Karyawan promosi, posisi jadi vacant", "Pengisian", "Karyawan naik ke posisi lain. Kursi ini jadi vacant dan tetap Active. Isi MPP Id tujuan supaya karyawannya langsung tercatat di posisi barunya."),
    "rotasi": ("Karyawan rotasi, posisi jadi vacant", "Pengisian", "Karyawan pindah ke posisi lain yang setara. Kursi ini jadi vacant dan tetap Active. Isi MPP Id tujuan supaya karyawannya langsung tercatat di posisi barunya."),
    "status": ("Ubah status kepegawaian (mis. Contract ke Permanent)", "Ubah data", "Mencatat perubahan Employment Status karyawan di posisi ini. Headcount tidak berubah."),
    "freeze": ("Freeze posisi", "Freeze", "Slot tidak dihitung mulai bulan tertentu (bisa sampai bulan tertentu)."),
    "unfreeze": ("Jadikan Active (disetujui masuk MPP)", "Disetujui Active", "Posisi diberi angka 1 mulai bulan yang dipilih: dihitung dan digaji. Untuk Additional yang sudah disetujui, atau posisi freeze yang dihidupkan lagi."),
    "tbc": ("Tandai To Be Confirmed (TBC)", "Additional", "Role di luar 783 yang sudah sourcing tetapi belum offering. Sel bulanan diberi kode TBC, tidak dihitung."),
    "akhiri": ("Akhiri posisi / ramp down (ADEN, LS, OS, CO, PC, AT)", "Diakhiri", "Slot berhenti dihitung mulai bulan efektif sampai akhir horizon."),
    "perpanjang": ("Perpanjang posisi (mis. LS jadi MDA)", "Diperpanjang", "Slot dihitung lebih lama dari rencana awal."),
    "ubah": ("Ubah data posisi (judul, organisasi, grade, dll)", "Ubah data", "Tidak mengubah headcount; perubahan tercatat di riwayat."),
    "baru": ("New Role Request (NRR)", "Additional", "Role yang belum ada di STO dan belum punya MPP Id. MPP Id baru ditambahkan di urutan paling bawah dengan kode NRR, tidak dihitung sampai disetujui."),
    "cj": ("Tandai Confirmed Join (CJ)", "Additional", "Orangnya sudah direkrut dan dalam masa one month notice. Sel bulanan diberi kode CJ (tidak dihitung), Last Status menjadi Confirmed Join, dan namanya dicatat di OD Remarks sampai Employee ID terbit."),
    "pinjam": ("Pinjamkan MPP vacant (untuk CJ / role di luar 783)", "Pinjaman", "Kursi vacant ini dipakai sementara oleh orang dengan role lain. Kursi tetap Active di 783 dan menjadi Filled (pinjam); orangnya tetap terhitung sebagai Additional sampai pinjaman ditutup."),
    "kembali": ("Tutup pinjaman MPP", "Pinjaman", "Pilih cara pinjaman berakhir."),
    "resign": ("Resign (karyawan)", "Resign", "Status resign di level karyawan, juga untuk karyawan yang sudah tidak punya MPP Id."),
    "angka": ("Atur angka 1 per bulan (tambah atau hapus)", "Koreksi angka 1", "Menambah angka 1 (dihitung dan digaji) atau menghapusnya di bulan tertentu. Bisa juga mengganti isi sel dengan kode seperti LS, ADEN, CJ."),
    "catatan": ("Catatan (tanpa mengubah data)", "Catatan", "Menyimpan catatan atau tindak lanjut untuk MPP Id ini. Headcount dan data posisi tidak berubah."),
    "tolak": ("Tidak diaktifkan (hasil konfirmasi)", "Konfirmasi", "Mencatat keputusan bahwa posisi To be confirmed tidak diaktifkan. Headcount tidak berubah."),
}
TYPE_LABEL = {k: v[0] for k, v in TYPES.items()}
TYPE_CAT = {k: v[1] for k, v in TYPES.items()}
TYPE_DESC = {k: v[2] for k, v in TYPES.items()}

EXIT_REASONS = ["Resign", "PHK / Layoff", "Kontrak tidak diperpanjang", "Mutasi / promosi internal", "Pensiun", "Lainnya"]
MOVE_SUB = {"promosi": "Promosi", "rotasi": "Rotasi"}
EMP_STATUS = ["Probation", "Contract", "Permanent", "Labour Supply", "Outsource", "Non-active"]

# kode sel bulanan: (raw, label, short, warna, grup)
CODES = {
    "L": ("PC", "Project Completed (PC)", "Project Completed", "#d6483f", "ramp"),
    "A": ("ADEN", "Move to Aden (ADEN)", "Move to Aden", "#e0873a", "ramp"),
    "S": ("LS", "Move to Labour Supply (LS)", "Move to Labour Supply", "#7c5cc4", "ramp"),
    "O": ("OS", "Move to Outsource (OS)", "Move to Outsource", "#3b7fb5", "ramp"),
    "C": ("CO", "Curve Out (CO), Matappa Academy jadi yayasan", "Curve Out", "#b07a3c", "ramp"),
    "T": ("AT", "Alih Teknologi (AT), role didigitalisasi", "Alih Teknologi", "#3aa6a0", "ramp"),
    "M": ("OB", "Onboarded di luar 783 (OB)", "Onboarded", "#d1a31f", "add"),
    "J": ("CJ", "Confirmed Join (CJ), masa one month notice", "Confirmed Join", "#c2578f", "add"),
    "B": ("TBC", "To Be Confirmed (TBC), sourcing belum offering", "To Be Confirmed", "#4aa8d8", "add"),
    "R": ("NRR", "New Role Request (NRR)", "New Role Request", "#9aa83a", "add"),
}
EXTRA = "MJBR"
RAMP = "ASOCLT"
END_REASONS = ["Move to Aden (ADEN)", "Move to Labour Supply (LS)", "Move to Outsource (OS)", "Curve Out (CO)",
               "Project Completed (PC)", "Alih Teknologi (AT)", "Restrukturisasi / dihapus", "Lainnya"]
END_CODE = {"Move to Aden (ADEN)": "A", "Move to Labour Supply (LS)": "S", "Move to Outsource (OS)": "O",
            "Curve Out (CO)": "C", "Project Completed (PC)": "L", "Alih Teknologi (AT)": "T"}
BRIDGE_ORDER = ["Disetujui Active", "Diperpanjang", "Freeze", "Diakhiri", "Koreksi lain"]
MON = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
LEVELS = ["Director", "Deputy Director", "General Manager", "Manager", "Superintendent", "Supervisor", "Staff", "Non Staff"]
STATUS_LABEL = {"pinjam": "Filled (pinjam)", "terisi": "Terisi", "vacant": "Vacant", "outsource": "Outsource",
                "nonaktif": "Non aktif", "kosong": "Tanpa ID"}
PORTAL_ACT = re.compile(r"^(contract|permanent|probation)$", re.I)

AN_ST = [("F", "Filled"), ("V", "Vacant"), ("J", "CJ"), ("M", "OB"), ("B", "TBC"), ("R", "NRR"), ("A", "ADEN"),
         ("S", "LS"), ("O", "OS"), ("C", "CO"), ("L", "PC"), ("T", "AT"), ("X", "Not Active"),
         ("Js", "CJ (struktur)"), ("Bs", "TBC (struktur)")]
AN_DIMS = [("Category 2", "Level"), ("Directorate", "Direktorat"), ("Sub-Directorate", "Sub-Direktorat"),
           ("Division", "Divisi"), ("Department", "Departemen"), ("Section", "Section"),
           ("Work Location", "Lokasi kerja"), ("Grade", "Grade"), ("Employment Status", "Status kepegawaian"),
           ("Category 1", "Category 1"), ("Sources", "Sources"), ("Core/Non Core", "Core/Non Core"),
           ("Skilled/Non Skilled", "Skilled/Non Skilled"), ("Project Based?", "Project Based?"),
           ("Position", "Role (Position)")]


# --------------------------------------------------------------------------
# Util
# --------------------------------------------------------------------------
def s(x) -> str:
    return "" if x is None else str(x).strip()


def fmt(n) -> str:
    if n is None:
        return "–"
    try:
        return f"{int(n):,}".replace(",", ".")
    except Exception:
        return str(n)


def sgn(n) -> str:
    return "+" + fmt(n) if n > 0 else ("−" + fmt(abs(n)) if n < 0 else "0")


def norm(x) -> str:
    return re.sub(r"[^a-z0-9]", "", s(x).lower())


def first_word(x) -> str:
    m = re.search(r"[a-z]+", str(x or "").lower())
    return m.group(0) if m else ""


def name_match(a, b) -> bool:
    def t(x):
        return [w for w in re.sub(r"[^a-z ]", " ", s(x).lower()).split() if len(w) > 1]
    A, B = t(a), t(b)
    if not A or not B:
        return False
    na, nb = "".join(A), "".join(B)
    if na in nb or nb in na:
        return True
    return A[0] == B[0] and (len(A) == 1 or len(B) == 1 or any(w in B for w in A[1:]))


def grade_num(g):
    m = re.match(r"^(\d+)\s*([A-Za-z]?)", str(g or "").strip())
    if not m:
        return None
    return int(m.group(1)) * 10 + ((ord(m.group(2).upper()) - 64) if m.group(2) else 0)




def dest_seg(d):
    """Label dan kelas warna bar untuk tujuan setelah posisi berhenti dihitung."""
    d = d or ""
    if re.search(r"labou?r|\\bLS\\b", d, re.I):
        return "Labour Supply", "seg-S"
    if re.search("outsource", d, re.I):
        return re.sub(r"^Outsource ke ", "Outsource ", d), "seg-O"
    if re.search("alih teknologi", d, re.I):
        return "Alih teknologi", "seg-T"
    if re.search("spin off", d, re.I):
        return "Spin off Yayasan Matappa", "seg-C"
    if re.search("proyek selesai|akhir fase proyek|fase operasi", d, re.I):
        return "Tidak aktif, proyek selesai", "seg-end"
    if re.search("belum tercatat", d, re.I):
        return "Tidak aktif, tujuan belum tercatat", "seg-unk"
    return re.sub(r"^Catatan OD: ", "", d) or "Berakhir", "seg-end"



# ============================================================================
# 2. PEMBACA EXCEL / CSV (semua di memori, tidak menulis file)
# ============================================================================
# Kolom standar yang dipakai aplikasi. Kolom yang tidak ada di file diisi kosong.
STD_COLS = ["No", "Directorate", "Sub-Directorate", "Division", "Department", "Section", "Position", "MPP Id", "Incumbent ID",
            "Date of Join", "Incumbent Name", "Category 1", "Category 2", "Grade", "Employment Status", "FINMOD", "Ecosystem",
            "Check 14", "Sources", "Cost Alocation", "Work Location", "Project Based?", "Last Status", "Confirmation LS",
            "Skilled/Non Skilled", "Core/Non Core", "OD Remarks"]
INT_COLS = {"No", "MPP Id"}

# Alias nama kolom (dinormalkan: huruf kecil, tanpa spasi/simbol) -> nama standar.
# Urutan dalam list = prioritas bila beberapa header cocok dengan nama standar yang sama.
COL_ALIASES = {
    "No": ["no", "nomor", "norow", "nourut", "urut", "row", "id"],
    "Directorate": ["directorate", "direktorat", "dir"],
    "Sub-Directorate": ["subdirectorate", "subdirektorat", "subdir"],
    "Division": ["division", "divisi", "div"],
    "Department": ["department", "departemen", "dept", "departement"],
    "Section": ["section", "seksi", "bagian"],
    "Position": ["position", "positiontitle", "posisi", "jabatan", "role", "jobtitle", "positionname"],
    "MPP Id": ["mppid", "mppidno", "idmpp", "mppno", "mppcode", "mpp", "positionid", "mppnumber"],
    "Incumbent ID": ["incumbentid", "incumbentidno", "employeeid", "empid", "nik", "idkaryawan", "mdaid", "employeeno", "idincumbent"],
    "Date of Join": ["dateofjoin", "joindate", "tanggaljoin", "doj", "tglmasuk", "joiningdate", "tanggalmasuk"],
    "Incumbent Name": ["incumbentname", "employeename", "namakaryawan", "nama", "name", "incumbent", "namaincumbent"],
    "Category 1": ["category1", "kategori1", "cat1", "category01"],
    "Category 2": ["category2", "kategori2", "cat2", "level", "joblevel", "category02"],
    "Grade": ["grade", "jobgrade", "gol", "golongan"],
    "Employment Status": ["employmentstatus", "statuskepegawaian", "empstatus", "employeestatus", "statuskaryawan", "status"],
    "FINMOD": ["finmod"],
    "Ecosystem": ["ecosystem", "ekosistem"],
    "Check 14": ["check14", "check"],
    "Sources": ["sources", "source", "sumber"],
    "Cost Alocation": ["costalocation", "costallocation", "costalloc", "costalokasi", "alokasibiaya"],
    "Work Location": ["worklocation", "lokasikerja", "lokasi", "location", "site", "worksite"],
    "Project Based?": ["projectbased", "projectbase", "projectbasedyn"],
    "Last Status": ["laststatus", "statusterakhir", "lastupdatestatus"],
    "Confirmation LS": ["confirmationls", "konfirmasils", "lsconfirmation", "confirmls"],
    "Skilled/Non Skilled": ["skillednonskilled", "skilled", "skill"],
    "Core/Non Core": ["corenoncore", "core"],
    "OD Remarks": ["odremarks", "remarks", "odremark", "catatan", "keterangan", "note", "notes"],
}
KEY_COLS = ["MPP Id", "No"]          # minimal salah satu harus ada
NEED_COLS = ["Position"]             # wajib
SOFT_COLS = ["Incumbent ID", "Incumbent Name", "Directorate", "Category 2"]  # boleh hilang (diberi peringatan)

# Kode mentah sel bulanan -> kode internal. "." = Non Active, "1" = Active, "0" = freeze.
#   S = LS · L = LO/PC · A = ADEN · O = OS · C = CO · T = AT · M = OB · J = CJ · B = TBC · R = NRR
#   MDA = ditentukan otomatis dari Date of Join (sebelum batas = OB, sesudahnya = CJ)
DEFAULT_CODE_MAP = {"1": "1", "0": "0", "LS": "S", "LABOURSUPPLY": "S", "LABORSUPPLY": "S", "LO": "L", "PC": "L",
                    "ADEN": "A", "OS": "O", "OUTSOURCE": "O", "OUTSOURCING": "O", "CO": "C", "AT": "T",
                    "NS": "M", "OB": "M", "CJ": "J", "TBC": "B", "NRR": "R", "MDA": "MDA", ".": ".", "-": "."}
CODE_CHOICES = {".": "Non Active", "1": "Active (angka 1)", "0": "Freeze (0)", "S": "LS (Labour Supply)", "L": "PC / LO (Project Completed)",
                "A": "ADEN", "O": "OS (Outsource)", "C": "CO (Curve Out)", "T": "AT (Alih Teknologi)", "M": "OB (Onboarded)",
                "J": "CJ (Confirmed Join)", "B": "TBC (To Be Confirmed)", "R": "NRR (New Role Request)", "MDA": "MDA (OB/CJ otomatis dari tanggal join)"}
DEFAULT_OB_CUTOFF = date(2026, 11, 1)

_MON = {"jan": 1, "january": 1, "januari": 1, "feb": 2, "february": 2, "februari": 2, "mar": 3, "march": 3, "maret": 3,
        "apr": 4, "april": 4, "may": 5, "mei": 5, "jun": 6, "june": 6, "juni": 6, "jul": 7, "july": 7, "juli": 7,
        "aug": 8, "august": 8, "agu": 8, "agt": 8, "agustus": 8, "sep": 9, "sept": 9, "september": 9, "oct": 10, "okt": 10,
        "october": 10, "oktober": 10, "nov": 11, "november": 11, "nop": 11, "dec": 12, "des": 12, "december": 12, "desember": 12}


class LoadError(Exception):
    pass


def _nk(x):
    return re.sub(r"[^a-z0-9]", "", str(x or "").lower())


def _excel_serial_to_date(v):
    try:
        return (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    except (OverflowError, ValueError):
        return None


def _to_iso_date(v):
    """Tanggal dari datetime / serial Excel / teks (dd/mm/yyyy, yyyy-mm-dd, dd-Mmm-yy). None bila tidak terbaca."""
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 20000 < float(v) < 80000:
            d = _excel_serial_to_date(v)
            return d.isoformat() if d else None
        return None
    t = str(v).strip()
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", t)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        except ValueError:
            return None
    m = re.match(r"^(\d{1,2})[-/. ]([A-Za-z]{3,9}|\d{1,2})[-/. ](\d{2,4})", t)
    if m:
        a, b, c = m.groups()
        yr = int(c) + (2000 if len(c) == 2 else 0)
        mo = _MON.get(b.lower()) if not b.isdigit() else int(b)
        if mo:
            try:
                return date(yr, mo, int(a)).isoformat()
            except ValueError:
                return None
    return None


def _month_key(h):
    """Kunci bulan 'YYYY-MM' dari header: tanggal, serial Excel, 'Dec-26', 'Des 2026', '2026-12', '12/2026'."""
    if h is None or isinstance(h, bool):
        return None
    if isinstance(h, (datetime, date)):
        return f"{h.year:04d}-{h.month:02d}"
    if isinstance(h, (int, float)):
        if 30000 < float(h) < 80000:
            d = _excel_serial_to_date(h)
            return f"{d.year:04d}-{d.month:02d}" if d else None
        return None
    t = str(h).strip()
    if not t:
        return None
    m = re.match(r"^(\d{4})\s*[-/.]\s*(\d{1,2})(?:\s*[-/.]\s*\d{1,2})?(?:[ T].*)?$", t)
    if m and 1 <= int(m.group(2)) <= 12:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    m = re.match(r"^(\d{1,2})\s*[-/.]\s*(\d{4})$", t)
    if m and 1 <= int(m.group(1)) <= 12:
        return f"{int(m.group(2)):04d}-{int(m.group(1)):02d}"
    m = re.match(r"^([A-Za-z]{3,9})[\s\-/.']*(\d{2}|\d{4})$", t)
    if m and m.group(1).lower() in _MON:
        y = int(m.group(2))
        y += 2000 if y < 100 else 0
        return f"{y:04d}-{_MON[m.group(1).lower()]:02d}"
    m = re.match(r"^(\d{4})[\s\-/.]*([A-Za-z]{3,9})$", t)
    if m and m.group(2).lower() in _MON:
        return f"{int(m.group(1)):04d}-{_MON[m.group(2).lower()]:02d}"
    return None


def _clean(v, col):
    if v is None:
        return None
    if col == "Date of Join":
        d = _to_iso_date(v)
        return d if d else (str(v).strip() or None)
    if isinstance(v, (datetime, date)):
        return _to_iso_date(v)
    if col in INT_COLS:
        try:
            return int(float(str(v).strip()))
        except ValueError:
            return str(v).strip() or None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = str(v).strip()
    return t if t != "" else None


def _norm_cell(raw):
    """Nilai sel bulan -> teks kode (huruf besar, tanpa spasi tepi). Angka 1/0 dinormalkan."""
    if raw is None:
        return ""
    if isinstance(raw, bool):
        return "1" if raw else "0"
    if isinstance(raw, (int, float)):
        return str(int(raw)) if float(raw).is_integer() else str(raw)
    return re.sub(r"\s+", " ", str(raw)).strip().upper()


def _read_sheets(data, filename):
    """Daftar (nama_sheet, fungsi_baris). Mendukung .xlsx/.xlsm dan .csv."""
    low = filename.lower()
    if low.endswith(".csv") or low.endswith(".txt"):
        try:
            df = pd.read_csv(io.BytesIO(data), header=None, dtype=object, sep=None, engine="python", encoding_errors="replace")
        except Exception as ex:
            raise LoadError(f"CSV tidak bisa dibaca: {ex}")
        rows = [[None if pd.isna(x) else x for x in r] for r in df.values.tolist()]
        return [("CSV", lambda rows=rows: rows)]
    if low.endswith(".xls") or low.endswith(".xlsb"):
        raise LoadError("Format .xls / .xlsb tidak didukung. Buka di Excel lalu Save As .xlsx.")
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception as ex:
        raise LoadError(f"File Excel tidak bisa dibuka ({ex}). Pastikan formatnya .xlsx dan tidak diberi password.")
    return [(ws.title, (lambda ws=ws: list(ws.iter_rows(values_only=True)))) for ws in wb.worksheets if ws.sheet_state == "visible"] or \
           [(ws.title, (lambda ws=ws: list(ws.iter_rows(values_only=True)))) for ws in wb.worksheets]


def _score_header(row):
    """Skor baris sebagai header: banyak nama kolom dikenal + banyak kolom bulan."""
    heads = [_nk(c) for c in row]
    known = {std for std, al in COL_ALIASES.items() if any(h in al for h in heads if h)}
    months = sum(1 for c in row if _month_key(c))
    return len(known), months


def _find_header(rows, scan=80):
    best = (-1, None)
    for i, row in enumerate(rows[:scan]):
        k, m = _score_header(row)
        if m < 1 or k < 2:
            continue
        sc = k * 3 + min(m, 60)
        if sc > best[0]:
            best = (sc, i)
    return best[1], best[0]


def inspect_workbook(data: bytes, filename: str):
    """Ringkasan cepat tiap sheet (untuk pemilih sheet): nama, jumlah baris, skor header."""
    out = []
    for name, getter in _read_sheets(data, filename):
        rows = getter()
        hi, sc = _find_header(rows)
        out.append({"sheet": name, "rows": len(rows), "header_row": None if hi is None else hi + 1, "score": sc})
    return out


def load_mpp_excel(data: bytes, filename: str = "Data_MPP.xlsx", ob_cutoff: date = DEFAULT_OB_CUTOFF, sheet: str | None = None,
                   code_map: dict | None = None):
    """Baca file MPP. Mengembalikan (pos, notes, meta). Semua di memori."""
    sheets = _read_sheets(data, filename)
    chosen = None
    if sheet:
        chosen = next(((n, g) for n, g in sheets if n == sheet), None)
    cand = []
    for name, getter in sheets:
        if chosen and name != chosen[0]:
            continue
        rows = getter()
        hi, sc = _find_header(rows)
        if hi is not None:
            cand.append((sc, name, rows, hi))
    if not cand:
        raise LoadError("Baris header tidak ditemukan. Pastikan ada baris dengan nama kolom (mis. Position, MPP Id, Incumbent Name) "
                        "dan kolom bulan (mis. 2026-12-01 atau Dec-26).")
    cand.sort(key=lambda x: -x[0])
    _, sname, rows, hi = cand[0]
    head = list(rows[hi])
    width = max(len(r) for r in rows[hi:hi + 50]) if rows[hi:hi + 50] else len(head)
    head += [None] * (width - len(head))

    # --- kolom bulan ---
    notes = []
    mpairs, seen_m = [], set()
    for i, h in enumerate(head):
        k = _month_key(h)
        if not k:
            continue
        if k in seen_m:
            notes.append(f"Kolom bulan ganda {k} diabaikan (kolom ke-{i + 1}).")
            continue
        seen_m.add(k)
        mpairs.append((i, k))
    if not mpairs:
        raise LoadError("Kolom bulan tidak ditemukan di baris header.")
    mpairs.sort(key=lambda x: x[1])
    months = [k for _, k in mpairs]
    mset = {i for i, _ in mpairs}
    gaps = []
    for a, b in zip(months, months[1:]):
        ya, ma = map(int, a.split("-"))
        yb, mb = map(int, b.split("-"))
        if (yb * 12 + mb) - (ya * 12 + ma) != 1:
            gaps.append(f"{a} → {b}")
    if gaps:
        notes.append("Ada loncatan bulan di header: " + ", ".join(gaps[:4]) + ". Bulan yang hilang tidak dihitung.")

    # --- kolom data ---
    colmap, used_std, unmapped = {}, set(), []
    norm_head = [(i, h, _nk(h)) for i, h in enumerate(head) if h is not None and str(h).strip() and i not in mset]
    for std, aliases in COL_ALIASES.items():
        for al in aliases:                     # prioritas alias
            hit = next((i for i, h, n in norm_head if n == al and i not in colmap and not str(h).strip().startswith("#")), None)
            if hit is not None and std not in used_std:
                colmap[hit] = std
                used_std.add(std)
                break
    for i, h, n in norm_head:
        if i not in colmap:
            unmapped.append(str(h).strip())
    # nama kolom lain dipertahankan apa adanya (kecuali tabel ringkasan berformat error)
    extra = []
    for i, h, n in norm_head:
        if i not in colmap and not str(h).strip().startswith("#") and str(h).strip() not in {c for c in colmap.values()}:
            nm = str(h).strip()
            if nm not in STD_COLS and nm not in extra:
                colmap[i] = nm
                extra.append(nm)
    if not (any(k in used_std for k in KEY_COLS)):
        raise LoadError("Kolom kunci tidak ditemukan: butuh salah satu dari 'MPP Id' atau 'No'. Kolom yang terbaca: " + ", ".join(str(h) for _, h, _ in norm_head[:15]))
    for c in NEED_COLS:
        if c not in used_std:
            raise LoadError(f"Kolom wajib '{c}' tidak ditemukan. Kolom yang terbaca: " + ", ".join(str(h) for _, h, _ in norm_head[:15]))
    for c in SOFT_COLS:
        if c not in used_std:
            notes.append(f"Kolom '{c}' tidak ada di file; diisi kosong (fitur terkait terbatas).")
    if "MPP Id" not in used_std:
        notes.append("Kolom 'MPP Id' tidak ada: kunci baris memakai nomor urut ('R' + No).")

    fields = sorted(colmap.items())                      # (index_sheet, nama_standar)
    cols = [n for _, n in fields] + [c for c in STD_COLS if c not in used_std]
    ci = {n: k for k, (_, n) in enumerate(fields)}
    cmap = {**DEFAULT_CODE_MAP, **{_norm_cell(k): v for k, v in (code_map or {}).items()}}

    # --- baris ---
    out, unknown, ex_unknown = [], {}, {}
    n_ob = n_cj = n_blank = n_dup = 0
    code_counts = {}
    seen_keys = {}
    for ridx in range(hi + 1, len(rows)):
        row = rows[ridx]
        vals = [_clean(row[i] if i < len(row) else None, n) for i, n in fields] + [None] * (len(cols) - len(fields))
        key_val = vals[ci["MPP Id"]] if "MPP Id" in ci else None
        no_val = vals[ci["No"]] if "No" in ci else None
        pos_val = vals[ci["Position"]]
        if key_val is None and pos_val is None:
            n_blank += 1
            continue
        if isinstance(key_val, str) and re.match(r"^(grand\s*)?total|^sub\s*total|^jumlah", key_val.strip(), re.I):
            continue                                   # baris total di kolom MPP Id
        first = str(next((c for c in row if c not in (None, "")), "") or "").strip().lower()
        if key_val is None and no_val is None and re.match(r"^(grand\s*)?total|^sub\s*total|^jumlah", first):
            continue                                   # baris total di bawah tabel
        if key_val is None and no_val is None:
            no_val = len(out) + 1
            if "No" in ci:
                vals[ci["No"]] = no_val
            else:
                vals[cols.index("No")] = no_val
        kk = str(key_val) if key_val is not None else "R" + str(no_val)
        if kk in seen_keys:                             # MPP Id ganda: dibuat unik agar tidak menimpa baris lain
            seen_keys[kk] += 1
            n_dup += 1
            if "MPP Id" in ci:
                vals[ci["MPP Id"]] = f"{kk}-dup{seen_keys[kk]}"
            else:
                vals[cols.index("MPP Id")] = f"{kk}-dup{seen_keys[kk]}"
        else:
            seen_keys[kk] = 0
        doj = _to_iso_date(vals[ci["Date of Join"]]) if "Date of Join" in ci else None
        doj = date.fromisoformat(doj) if doj else None
        f = []
        for i, m in mpairs:
            t = _norm_cell(row[i] if i < len(row) else None)
            if t == "":
                f.append(".")
                continue
            code_counts[t] = code_counts.get(t, 0) + 1
            c = cmap.get(t) or cmap.get(re.sub(r"[^A-Z0-9]", "", t))
            if c is None and re.match(r"^1(\.0+)?$", t):
                c = "1"
            if c == "MDA":
                if doj is None or doj < ob_cutoff:
                    f.append("M")
                    n_ob += 1
                else:
                    f.append("J")
                    n_cj += 1
            elif c is not None:
                f.append(c if c in CODE_CHOICES else ".")
            else:
                f.append(".")
                unknown[t] = unknown.get(t, 0) + 1
                ex_unknown.setdefault(t, kk)
        out.append({"v": vals, "f": "".join(f)})
    if not out:
        raise LoadError("Tidak ada baris data di bawah header.")
    if n_dup:
        notes.append(f"{n_dup} baris memakai MPP Id yang sudah ada; diberi akhiran '-dupN' agar tidak saling menimpa.")
    for k, n in sorted(unknown.items(), key=lambda kv: -kv[1]):
        notes.append(f"Kode '{k}' tidak dikenal ({n} sel, contoh MPP Id {ex_unknown[k]}); dibaca sebagai Non Active. Atur artinya di Pengaturan > Kode sel bulan.")
    if n_ob or n_cj:
        notes.append(f"Kode MDA di kolom bulan: OB bila tanggal join sebelum {ob_cutoff.isoformat()} ({n_ob} sel), selain itu CJ ({n_cj} sel).")
    if unmapped:
        notes.append("Kolom yang tidak dikenali (tetap disimpan, tidak dipakai di analisis): " + ", ".join(unmapped[:10]) + ("…" if len(unmapped) > 10 else ""))
    meta = {"sheet": sname, "sheets": [n for n, _ in sheets], "header_row": hi + 1, "rows": len(out), "months": (months[0], months[-1], len(months)),
            "colmap": {str(head[i]).strip(): n for i, n in fields}, "unknown": unknown, "blank_rows": n_blank,
            "code_counts": code_counts}
    return {"months": months, "cols": cols, "rows": out, "source": f"{filename} · sheet '{sname}'"}, notes, meta


# ============================================================================
# 2b. PEMBACA DRAW.IO: kotak struktur organisasi -> pemetaan ke MPP Id
# ============================================================================
DIO_STATUS = ["Existing", "Vacant 2026", "Vacant 2027", "Confirmed Join", "To be confirmed", "Secondment / External"]
_PLACEHOLDER = re.compile(r"^(vacant|labou?r supply|to be confirmed|tbc|outsourc\w*|\(.*\)|-|–|n/?a)$", re.I)
_DIO_STOP = {"and", "of", "the", "dan", "di", "for"}


def _tk(t):
    z = str(t or "").lower()
    z = re.sub(r"^ohs(?=[a-z])", "ohs ", z)
    z = re.sub(r"assesor|asessor", "assessor", z)
    z = re.sub(r"enviro\b\.?", "environmental", z)
    z = re.sub(r"\bsupt\b\.?", "superintendent", z)
    z = re.sub(r"\bmgr\b\.?", "manager", z)
    z = re.sub(r"\bspv\b\.?", "supervisor", z)
    z = re.sub(r"[^a-z ]", " ", z)
    return {w for w in z.split() if len(w) > 1 and w not in _DIO_STOP}


def _sim(A, B):
    return len(A & B) / max(1, len(A | B))


def _ntok(x):
    return {w for w in re.sub(r"[^a-z ]", " ", s(x).lower()).split() if len(w) > 2}


def _name_ok(a, b, sim):
    """0 = beda, 1 = mirip (token nama sama), 2 = persis."""
    A = [w for w in re.sub(r"[^a-z ]", " ", s(a).lower()).split() if len(w) > 1]
    B = [w for w in re.sub(r"[^a-z ]", " ", s(b).lower()).split() if len(w) > 1]
    if not A or not B:
        return 0
    if "".join(A) == "".join(B):
        return 2
    sa, sb = set(A), set(B)
    common = len(sa & sb)
    if common >= 2 and common >= min(len(sa), len(sb)):
        return 1
    if common >= 1 and sim >= 0.6:
        return 1
    return 0


def _dio_text(v):
    t = re.sub(r"(?i)<br\s*/?>|</(div|p|li|tr|h\d)>", "\n", v or "")
    t = re.sub(r"<[^>]+>", "", t)
    t = html_lib.unescape(t).replace("\xa0", " ")
    return [re.sub(r"\s+", " ", ln).strip() for ln in t.split("\n") if ln.strip()]


def _dio_pages(data):
    """Daftar (nama_halaman, elemen mxGraphModel) dari .drawio (terkompresi atau tidak) atau .xml."""
    head = data[:4000].lower()
    if b"<!entity" in head or b"<!doctype" in head and b"entity" in data[:20000].lower():
        raise LoadError("File draw.io berisi deklarasi entity XML dan ditolak demi keamanan.")
    try:
        root = ET.fromstring(data)
    except ET.ParseError as ex:
        raise LoadError(f"File draw.io/XML tidak valid: {ex}")
    pages = []
    if root.tag == "mxfile":
        for d in root.findall("diagram"):
            name = d.get("name") or f"Halaman {len(pages) + 1}"
            g = d.find("mxGraphModel")
            if g is None and (d.text or "").strip():
                try:
                    raw = base64.b64decode(d.text.strip())
                    try:
                        xml = zlib.decompress(raw, -15)
                    except zlib.error:
                        xml = raw
                    xml = urllib.parse.unquote(xml.decode("utf-8"))
                    if "<!entity" in xml.lower():
                        raise LoadError("Isi halaman draw.io berisi entity XML dan ditolak.")
                    g = ET.fromstring(xml)
                except (ValueError, ET.ParseError, UnicodeDecodeError) as ex:
                    raise LoadError(f"Halaman '{name}' tidak bisa didekompresi: {ex}")
            if g is not None:
                pages.append((name, g))
    elif root.tag == "mxGraphModel":
        pages = [("Halaman 1", root)]
    elif root.find(".//mxGraphModel") is not None:
        pages = [("Halaman 1", root.find(".//mxGraphModel"))]
    if not pages:
        raise LoadError("Bukan file draw.io: elemen mxfile / mxGraphModel tidak ditemukan.")
    return pages


def _dio_cells(g):
    cells = {}
    for el in g.iter():
        if el.tag == "mxCell":
            cell, cid, val = el, el.get("id"), el.get("value", "")
        elif el.tag in ("object", "UserObject"):
            cell = el.find("mxCell")
            if cell is None:
                continue
            cid, val = el.get("id"), el.get("label") or el.get("value") or ""
        else:
            continue
        if cid is None:
            continue
        geo = cell.find("mxGeometry")
        f = lambda k: float(geo.get(k)) if geo is not None and geo.get(k) not in (None, "") else 0.0
        sp = tp = None
        pts = []
        if geo is not None:
            for pt in geo.iter("mxPoint"):
                xy = (float(pt.get("x", 0) or 0), float(pt.get("y", 0) or 0))
                if pt.get("as") == "sourcePoint":
                    sp = xy
                elif pt.get("as") == "targetPoint":
                    tp = xy
                else:
                    pts.append(xy)
        style = cell.get("style", "")
        cells[cid] = {"status": (el.get("status") or "").strip().lower(), "plevel": (el.get("position_level") or "").strip(), "id": cid, "value": val, "style": style, "parent": cell.get("parent"), "vertex": cell.get("vertex") == "1", "edge": cell.get("edge") == "1",
                      "source": cell.get("source"), "target": cell.get("target"), "visible": cell.get("visible", "1") != "0", "sp": sp, "tp": tp, "pts": pts,
                      "dashed": "dashed=1" in style, "x": f("x"), "y": f("y"), "w": f("width"), "h": f("height")}
    return cells


def _status_of_name(text, fill, cmap):
    """Status satu kotak nama (satu kursi)."""
    t = text.lower()
    if not t.strip():
        return cmap.get(fill) if cmap.get(fill, "").startswith("Vacant") else "Vacant 2026"
    if re.search(r"to be confirmed|\btbc\b", t):
        return "To be confirmed"
    if re.search(r"confirmed join|\bcj\b", t):
        return "Confirmed Join"
    if re.search(r"secondment|external|eksternal", t):
        return "Secondment / External"
    if re.search(r"vacant\s*2027", t):
        return "Vacant 2027"
    if re.search(r"\bvacant\b|labou?r supply|\bopen\b|\bkosong\b", t):
        return cmap.get(fill) if cmap.get(fill, "").startswith("Vacant") else "Vacant 2026"
    return cmap.get(fill) or "Existing"


def _clean_name(t):
    t = re.sub(r"\(?\s*\b(CJ|TBC)\b\s*\)?", "", t, flags=re.I)
    return re.sub(r"\s+", " ", t).strip(" -–,;")


def parse_drawio(data: bytes, filename: str, dirs, pages_sel=None, color_map=None):
    """Baca struktur dari draw.io.

    Pola yang dikenali (sesuai org chart): satu *unit* = kotak jabatan (judul) di atas, diikuti satu atau banyak kotak nama
    yang bertumpuk menempel di bawahnya. Tiap kotak nama = satu kursi (kotak kosong = vacant). Kotak satu sel dengan beberapa
    baris (jabatan, lalu nama) tetap dikenali. Garis penghubung antar unit dipakai untuk atasan langsung.
    """
    pages = _dio_pages(data)
    names = [n for n, _ in pages]
    use = [p for p in pages if not pages_sel or p[0] in pages_sel] or pages
    nd = {norm(d): d for d in dirs}

    def match_dir(lines):
        for ln in lines:
            n = norm(ln)
            if n in nd:
                return nd[n]
        for ln in lines:
            n = norm(ln)
            for dn, d in nd.items():
                if len(dn) >= 6 and (dn in n or (len(n) >= 8 and n in dn)):
                    return d
        return None

    boxes, units, notes, legend, colors = [], [], [], {}, {}
    n_edges = n_edge_hit = 0
    for pname, g in use:
        cells = _dio_cells(g)
        hidden = {c["id"] for c in cells.values() if c["parent"] == "0" and not c["visible"]}

        def visible(c, depth=0):
            while c is not None and depth < 40:
                if c["id"] in hidden or not c["visible"]:
                    return False
                c, depth = cells.get(c["parent"]), depth + 1
            return True

        def abs_pos(c, depth=0):
            if "ax" in c:
                return
            p = cells.get(c["parent"])
            if p is not None and p["vertex"] and depth < 40:
                abs_pos(p, depth + 1)
                c["ax"], c["ay"] = p["ax"] + c["x"], p["ay"] + c["y"]
            else:
                c["ax"], c["ay"] = c["x"], c["y"]
        for c in cells.values():
            c["lines"] = _dio_text(c["value"]) if c["vertex"] and not c["edge"] else []
            abs_pos(c)
        verts = [c for c in cells.values() if c["vertex"] and not c["edge"] and c["w"] > 0 and c["h"] > 0 and visible(c)]
        conts = [c for c in verts if c["w"] > 700 or c["h"] > 520]
        cards = [c for c in verts if not (c["w"] > 700 or c["h"] > 520)]
        # kartu yang spasial memuat >= 3 kartu lain dianggap latar/kontainer, bukan unit
        for c in cards:
            inside = sum(1 for o in cards if o is not c and c["ax"] <= o["ax"] + o["w"] / 2 <= c["ax"] + c["w"] and c["ay"] <= o["ay"] + o["h"] / 2 <= c["ay"] + c["h"] and o["w"] < c["w"])
            c["bg"] = inside >= 3
        conts += [c for c in cards if c["bg"]]
        cards = [c for c in cards if not c["bg"]]
        for c in cards:
            m = re.search(r"fillColor=(#[0-9a-fA-F]{3,8}|none)", c["style"])
            c["fill"] = m.group(1).lower() if m else ""
        # rantai vertikal: kartu yang menempel tepat di bawah kartu lain (x dan lebar sama)
        grid = {}
        for c in cards:
            grid.setdefault((round(c["ax"] / 6), round(c["w"] / 6)), []).append(c)
        nxt, prv = {}, {}
        for c in sorted(cards, key=lambda c: (c["ay"], c["ax"])):
            kx, kw = round(c["ax"] / 6), round(c["w"] / 6)
            for dx in (-1, 0, 1):
                for dw in (-1, 0, 1):
                    for p in grid.get((kx + dx, kw + dw), ()):
                        if p is c or p["id"] in nxt:
                            continue
                        if abs(p["ax"] - c["ax"]) <= 6 and abs(p["w"] - c["w"]) <= 6 and abs((p["ay"] + p["h"]) - c["ay"]) <= 6 and c["id"] not in prv:
                            nxt[p["id"]], prv[c["id"]] = c["id"], p["id"]
        heads = [c for c in cards if c["id"] not in prv]
        titles = [c for c in conts + cards if c["lines"] and match_dir(c["lines"])]
        unit_of = {}
        page_units = []
        for h in heads:
            chain = [h]
            while chain[-1]["id"] in nxt and len(chain) < 40:
                chain.append(next(c for c in cards if c["id"] == nxt[chain[-1]["id"]]))
            if len(chain) == 1:
                joined = norm(" ".join(h["lines"]))
                st_leg = next((stt for stt in DIO_STATUS if joined == norm(stt)), None)
                if st_leg and h["fill"]:
                    legend.setdefault(h["fill"], st_leg)
                    continue
                if len(h["lines"]) < 2:
                    continue                                   # kotak satu baris tanpa nama: judul/level/catatan
                pos, seats = h["lines"][0], [(" ".join(h["lines"][1:]), h)]
            else:
                if not h["lines"]:
                    continue
                pos, seats = " ".join(h["lines"]), [(" ".join(c["lines"]), c) for c in chain[1:]]
            if c_w_big(h) or len(pos) > 140:
                continue
            # direktorat: leluhur dulu, lalu kontainer/judul yang melingkupi, lalu judul terdekat di atas
            d, p, depth = None, cells.get(h["parent"]), 0
            while p is not None and depth < 30 and not d:
                if p["lines"]:
                    d = match_dir(p["lines"])
                p, depth = cells.get(p["parent"]), depth + 1
            cx, cy = h["ax"] + h["w"] / 2, h["ay"] + h["h"] / 2
            if not d:
                best = None
                for t in titles:
                    if t["id"] == h["id"]:
                        continue
                    if t["ax"] <= cx <= t["ax"] + t["w"] and t["ay"] <= cy <= t["ay"] + t["h"] and (t["w"] * t["h"]) > h["w"] * h["h"]:
                        ar = t["w"] * t["h"]
                        if best is None or ar < best[0]:
                            best = (ar, t)
                if best:
                    d = match_dir(best[1]["lines"])
            if not d:
                above = [t for t in titles if t["ax"] - 5 <= cx <= t["ax"] + t["w"] + 5 and t["ay"] + t["h"] <= cy + 5]
                if above:
                    d = match_dir(max(above, key=lambda t: t["ay"] + t["h"])["lines"])
            ui = len(units) + len(page_units)
            unit = {"pos": pos, "dir": d or "", "page": pname, "ax": h["ax"], "ay": h["ay"], "w": h["w"], "hfill": h["fill"], "seat_idx": [], "parent": None, "dashed": False}
            members = chain if len(chain) > 1 else [h]
            for m in members:
                unit_of[m["id"]] = ui
            for text, cell in seats:
                unit["seat_idx"].append(len(boxes))
                boxes.append({"pos": pos, "label": text, "fill": cell["fill"], "dir": d or "", "page": pname, "unit": ui, "_cell": cell["id"]})
                colors[cell["fill"]] = colors.get(cell["fill"], 0) + 1
            page_units.append(unit)
        units.extend(page_units)
        # ---- atasan langsung dari garis penghubung ----
        base_u = len(units) - len(page_units)
        pt_cards = [(c, unit_of[c["id"]]) for c in cards if c["id"] in unit_of]
        junctions = {c["id"] for c in verts if c["w"] <= 14 and c["h"] <= 14 and not c["lines"]}

        def endpoint(cell_id, xy):
            if cell_id in unit_of:
                return ("u", unit_of[cell_id])
            if cell_id in junctions:
                return ("j", cell_id)
            if cell_id and cell_id in cells and cells[cell_id]["vertex"]:
                c = cells[cell_id]
                near = [(uidx, abs(units[uidx]["ay"] - c["ay"])) for cc, uidx in pt_cards if cc["ax"] - 8 <= c["ax"] + c["w"] / 2 <= cc["ax"] + cc["w"] + 8 and cc["ay"] - 8 <= c["ay"] + c["h"] / 2 <= cc["ay"] + cc["h"] + 8]
                if near:
                    return ("u", near[0][0])
            if xy is not None:
                for cc, uidx in pt_cards:
                    if cc["ax"] - 8 <= xy[0] <= cc["ax"] + cc["w"] + 8 and cc["ay"] - 8 <= xy[1] <= cc["ay"] + cc["h"] + 8:
                        return ("u", uidx)
            return None
        links = []
        for e in cells.values():
            if not e["edge"] or not visible(e):
                continue
            n_edges += 1
            a_ = endpoint(e["source"], e["sp"] or (e["pts"][0] if e["pts"] else None))
            b_ = endpoint(e["target"], e["tp"] or (e["pts"][-1] if e["pts"] else None))
            if a_ and b_ and a_ != b_:
                links.append((a_, b_, e["dashed"]))
                n_edge_hit += 1
        # sambungan lewat titik temu (junction): semua unit yang terhubung ke satu junction dianggap satu cabang
        jadj = {}
        for a_, b_, dsh in links:
            for x, y in ((a_, b_), (b_, a_)):
                if x[0] == "j" and y[0] == "u":
                    jadj.setdefault(x[1], set()).add((y[1], dsh))
        pairs = [(a_[1], b_[1], dsh) for a_, b_, dsh in links if a_[0] == "u" and b_[0] == "u"]
        for j, us in jadj.items():
            us = sorted(us, key=lambda x: units[x[0]]["ay"])
            if len(us) >= 2:
                top = us[0]
                pairs += [(top[0], u, dsh) for u, dsh in us[1:]]
        for a_, b_, dsh in pairs:
            ua, ub = units[a_], units[b_]
            if abs(ua["ay"] - ub["ay"]) < 10:
                continue
            par, chi = (a_, b_) if ua["ay"] < ub["ay"] else (b_, a_)
            cu = units[chi]
            cur = cu["parent"]
            better = cur is None or (cu["dashed"] and not dsh) or (cu["dashed"] == dsh and units[par]["ay"] > units[cur]["ay"])
            if better:
                cu["parent"], cu["dashed"] = par, dsh
    cmap = {**legend, **{k.lower(): v for k, v in (color_map or {}).items() if v}}
    for b in boxes:
        b["label"] = b["label"].strip()
        b["status"] = _status_of_name(b["label"], b["fill"], cmap)
        b["label"] = "" if not b["label"] else (_clean_name(b["label"]) if b["status"] in ("Confirmed Join", "To be confirmed") and re.search(r"\b(CJ|TBC)\b", b["label"], re.I) else b["label"])
    if not boxes:
        raise LoadError("Tidak ada unit (kotak jabatan + kotak nama) yang terbaca di draw.io (halaman: " + ", ".join(n for n, _ in use) + ").")
    nodir = sum(1 for u in units if not u["dir"])
    if nodir:
        notes.append(f"{nodir} dari {len(units)} unit tidak ketahuan direktoratnya (judul direktorat/latar tidak cocok dengan kolom Directorate di MPP); dicocokkan tanpa filter direktorat.")
    if not legend and not color_map:
        notes.append("Legenda warna tidak ditemukan. Status kotak nama dibaca dari teks (kosong/Vacant = Vacant 2026, To be confirmed, Confirmed Join, Secondment); atur warna di Pengaturan bila perlu.")
    has_par = sum(1 for u in units if u["parent"] is not None)
    notes.append(f"Atasan langsung terdeteksi untuk {has_par} dari {len(units)} unit lewat {n_edge_hit} dari {n_edges} garis penghubung.")
    for u in units:
        u["seats"] = u.pop("seat_idx")
    return {"pages": names, "used": [n for n, _ in use], "boxes": boxes, "units": units, "legend": legend, "colors": colors, "notes": notes,
            "source": f"{filename} · {', '.join(n for n, _ in use)}"}


def c_w_big(c):
    return c["w"] > 700 or c["h"] > 520


def build_struktur(M, boxes, source, units=None):
    """Petakan kotak draw.io ke MPP Id (baseline Excel) dan bentuk data struktur: items, presence, unmapped."""
    rows = M.base
    ref_i = M.mi(M.ref)
    pos_tok = [_tk(M.g(r, "Position")) for r in rows]
    names = [M.g(r, "Incumbent Name") if M.status_of(r) == "terisi" else "" for r in rows]
    idx_pos, idx_name = {}, {}
    for i, t in enumerate(pos_tok):
        for w in t:
            idx_pos.setdefault(w, []).append(i)
        for w in _ntok(names[i]):
            idx_name.setdefault(w, []).append(i)
    vacant_ok = [M.status_of(r) != "terisi" for r in rows]
    cand_all = []
    for bi, b in enumerate(boxes):
        if b["status"] == "Secondment / External":
            continue
        named = b["status"] in ("Existing", "Confirmed Join") and b["label"] and not _PLACEHOLDER.match(b["label"].strip())
        bt = _tk(b["pos"])
        cand = set()
        for w in bt:
            cand.update(idx_pos.get(w, ()))
        if named:
            for w in _ntok(b["label"]):
                cand.update(idx_name.get(w, ()))
        for ri in cand:
            r = rows[ri]
            sim = _sim(bt, pos_tok[ri])
            dirok = (not b["dir"]) or b["dir"] == M.g(r, "Directorate")
            act = 0.25 if (ref_i >= 0 and r.f[ref_i] == "1") else 0      # utamakan baris yang Active di bulan acuan
            nm = _name_ok(b["label"], names[ri], sim) if (named and names[ri]) else 0
            if nm:
                sc = 2.0 + sim + act * 4 + (0.5 if nm == 2 else 0) - (0 if dirok else 0.3)   # baris Active di bulan acuan diutamakan
                cand_all.append((sc, bi, ri, "nama"))
            elif sim >= 0.6 and dirok and vacant_ok[ri]:        # kotak tanpa kecocokan nama hanya boleh jatuh ke baris tanpa karyawan
                cand_all.append((sim + act + (0.15 if vacant_ok[ri] else 0), bi, ri, "judul"))
    cand_all.sort(key=lambda x: (-x[0], x[1]))
    got, claimed = {}, set()
    for sc, bi, ri, how in cand_all:
        if bi in got or (how == "judul" and ri in claimed):
            continue                                   # kecocokan nama boleh dipakai beberapa kotak (orang yang sama di dua halaman)
        got[bi] = (ri, sc, how)
        if how == "judul":
            claimed.add(ri)
    presence, unmapped, items = {}, [], []
    cnt = {}

    def new_id(kind):
        cnt[kind] = cnt.get(kind, 0) + 1
        return f"{kind}-{cnt[kind]}"
    for bi, b in enumerate(boxes):
        box = {"pos": b["pos"], "label": b["label"], "status": b["status"], "dir": b["dir"]}
        m = got.get(bi)
        r = rows[m[0]] if m else None
        if r is not None:
            presence.setdefault(r.key, []).append(box)
        elif b["status"] != "Secondment / External" or True:
            unmapped.append(box)
        kind = {"To be confirmed": "tbc", "Confirmed Join": "cj"}.get(b["status"])
        if b["status"] == "Existing" and r is not None and m[2] == "nama" and ref_i >= 0 and r.f[ref_i] != "1":
            kind = "off"
        if not kind:
            continue
        it = {"kind": kind, "dir": b["dir"], "pos": b["pos"], "label": b["label"] if kind != "tbc" else "", "id": new_id(kind), "src": "draw.io"}
        if r is not None:
            inc, incid = M.g(r, "Incumbent Name"), M.g(r, "Incumbent ID")
            it.update({"score": round(m[1], 2), "mpp": r.key, "mppPos": M.g(r, "Position"), "in783": r.key in M.in_base, "inc": inc, "incId": incid, "how": m[2]})
            if kind == "cj" and M.status_of(r) == "terisi" and not _name_ok(b["label"], inc, 1):
                it["note"] = f"MPP Id ini sudah terisi oleh {inc}, mohon dicek"
        else:
            it["score"] = 0
        items.append(it)
    order = {"tbc": 0, "cj": 1, "off": 2}
    items.sort(key=lambda i: (order[i["kind"]], i["dir"], i["pos"]))
    cnt = {}
    for it in items:
        it["id"] = new_id(it["kind"])
    # ---- atasan langsung: unit induk dari garis penghubung -> nama pertama yang Existing di unit induk ----
    atasan = {}
    units = units or []

    def unit_head(ui):
        u = units[ui]
        ex = [boxes[i] for i in u["seats"] if boxes[i]["status"] == "Existing" and boxes[i]["label"]]
        first = ex[0] if ex else None
        key = None
        if first is not None:
            bi = boxes.index(first)
            if bi in got:
                key = rows[got[bi][0]].key
        return u["pos"], (first["label"] if first else ""), key, max(0, len(ex) - 1)
    for bi, (ri, sc, how) in got.items():
        ui = boxes[bi].get("unit")
        if ui is None or ui >= len(units) or units[ui]["parent"] is None:
            continue
        k = rows[ri].key
        if k not in atasan:
            pp, pn, pk, extra = unit_head(units[ui]["parent"])
            atasan[k] = {"pos": pp, "name": pn, "mpp": pk, "others": extra, "dotted": units[ui]["dashed"]}
    seats = [{"pos": b["pos"], "label": b["label"], "status": b["status"], "dir": b["dir"], "unit": b.get("unit")} for b in boxes]
    return {"source": source, "items": items, "presence": presence, "unmapped": unmapped, "boxes": seats, "atasan": atasan,
            "units": [{"pos": u["pos"], "dir": u["dir"], "parent": u["parent"], "seats": len(u["seats"])} for u in units]}


# ============================================================================
# 3. MESIN DATA: baseline Excel + log perubahan -> kondisi MPP saat ini
# ============================================================================
class Row:
    __slots__ = ("key", "v", "f", "ev", "is_new")

    def __init__(self, key, v, f, is_new=False):
        self.key, self.v, self.f, self.ev, self.is_new = key, v, f, [], is_new


# --------------------------------------------------------------------------
# Model
# --------------------------------------------------------------------------
class Model:
    """Kondisi MPP = baseline dari Excel + log perubahan (events) yang diputar ulang."""

    def __init__(self, pos, month, events=None, ref="2027-03"):
        self.months = pos["months"]
        self.cols = pos["cols"]
        self.C = {c: i for i, c in enumerate(self.cols)}
        self.src = pos["source"]
        self.month, self.ref = month, ref
        self.events = events or []
        self.peta = {}
        # Data tambahan di luar Excel MPP. Dikosongkan: fitur yang bergantung padanya tampil "under maintenance".
        self.portal = None   # export Portal karyawan
        self.str = None      # struktur organisasi (hasil ekstraksi draw.io)
        self.plans = {}      # rencana tujuan ramp down dari dokumen lain
        self.atasan = {}     # atasan langsung per MPP Id
        self.base = []
        for r in pos["rows"]:
            v = r["v"]
            k = str(v[self.C["MPP Id"]]) if v[self.C["MPP Id"]] is not None else "R" + str(v[self.C["No"]])
            self.base.append(Row(k, v, r["f"]))
        self.in_base = {r.key for r in self.base if r.f[self.mi(ref)] == "1"}
        self._pmap = {s(x[0]): x for x in self.portal["rows"]} if self.portal else {}
        self._cache = {}
        self.rebuild()

    # -- dasar -------------------------------------------------------------
    def mi(self, m):
        try:
            return self.months.index(m)
        except ValueError:
            return -1

    def g(self, r, col):
        return s(r.v[self.C[col]])

    def mlabel(self, m, cur_label=True):
        if not m:
            return "–"
        if m == "2026-12" and cur_label:
            return "Nov–Des 2026"
        y, mm = m.split("-")
        return f"{MON[int(mm) - 1]} {y}"

    def mshort(self, m):
        y, mm = m.split("-")
        return f"{MON[int(mm) - 1]} {y[2:]}"

    def status_of(self, r):
        i = self.g(r, "Incumbent ID").lower()
        es = self.g(r, "Employment Status").lower()
        if es.startswith("non"):
            return "nonaktif"
        if i.startswith("vac") or re.match(r"^vca+n?t", i):
            return "vacant"
        if i.startswith("outs"):
            return "outsource"
        if not i:
            return "kosong"
        return "terisi"

    def is_add(self, r):
        return r.key not in self.in_base and "1" in r.f[self.mi(self.ref):]

    def has_extra(self, r):
        return r.key not in self.in_base and re.search(r"[MJBR]", r.f[self.mi(self.ref):]) is not None

    def extra_code(self, r):
        m = re.search(r"[MJBR]", r.f[self.mi(self.ref):])
        return m.group(0) if m else None

    def relevant(self, r):
        return r.key in self.in_base or self.is_add(r) or self.has_extra(r)

    def kat(self, r):
        if r.key in self.in_base:
            return "783"
        if self.is_add(r):
            return "Additional Active"
        if self.has_extra(r):
            return "Additional " + CODES[self.extra_code(r)][0]
        return ""

    def count(self, rows, m):
        i = self.mi(m)
        return sum(1 for r in rows if r.f[i] == "1")

    def dirs(self):
        return sorted({self.g(r, "Directorate") for r in self.cur if self.g(r, "Directorate")})

    def uniq(self, col):
        return sorted({self.g(r, col) for r in self.cur if self.g(r, col)})

    def all_levels(self):
        st = {self.g(r, "Category 2") or "(kosong)" for r in self.cur}
        return [l for l in LEVELS if l in st] + sorted(x for x in st if x not in LEVELS)

    # -- engine: baseline + events ---------------------------------------------
    def rebuild(self):
        cur = [Row(r.key, list(r.v), list(r.f)) for r in self.base]
        by = {r.key: r for r in cur}
        bm = self.mi(self.month)
        bridge = {k: 0 for k in BRIDGE_ORDER}
        evs = sorted([e for e in self.events if not e.get("void")], key=lambda e: str(e.get("at")))
        n = len(self.months)
        for e in evs:
            row = by.get(e.get("mpp"))
            if e["type"] == "baru" and not row:
                row = Row(e["mpp"], [None] * len(self.cols), ["."] * n, True)
                cur.append(row)
                by[e["mpp"]] = row
            if not row:
                continue
            before = row.f[bm] == "1"
            for k, val in (e.get("patch") or {}).items():
                if k in self.C:
                    row.v[self.C[k]] = val
            fl = e.get("flag")
            if fl:
                a = max(0, self.mi(fl["from"]))
                b = self.mi(fl["to"]) if fl.get("to") else n - 1
                if a >= 0 and b >= a:
                    ch = fl.get("code") or ("1" if fl.get("val") else "0")
                    for i in range(a, b + 1):
                        row.f[i] = ch
            after = row.f[bm] == "1"
            d = int(after) - int(before)
            if d:
                cat = TYPE_CAT.get(e["type"])
                bridge[cat if cat in BRIDGE_ORDER else "Koreksi lain"] += d
        for e in self.events:
            r = by.get(e.get("mpp"))
            if r:
                r.ev.append(e)
        for r in cur:
            r.f = "".join(r.f)
        self.cur, self.by_key, self.bridge = cur, by, bridge
        self._cache = {}

    def next_mpp_id(self):
        mx = 0
        for r in self.cur:
            try:
                mx = max(mx, int(r.v[self.C["MPP Id"]]))
            except (TypeError, ValueError):
                pass
        for e in self.events:
            try:
                mx = max(mx, int(e.get("mpp")))
            except (TypeError, ValueError):
                pass
        return mx + 1

    def next_no(self):
        mx = 0
        for r in self.cur:
            try:
                mx = max(mx, int(r.v[self.C["No"]]))
            except (TypeError, ValueError):
                pass
        return mx + 1

    # -- portal -------------------------------------------------------------------
    def portal_row(self, i):
        return self._pmap.get(s(i)) if i else None

    @staticmethod
    def portal_kind(p):
        if not p:
            return "none"
        st = s(p[7])
        return "act" if PORTAL_ACT.match(st) else ("off" if re.search(r"non-?active", st, re.I) else "ext")

    def portal_label(self, i):
        if not self.portal:
            return ""
        p = self.portal_row(i)
        k = self.portal_kind(p)
        return {"act": f"Portal: Aktif · {p[7]}" if p else "", "off": "Portal: Non-Active",
                "ext": f"Portal: {p[7]}" if p else "", "none": "Tidak ada di Portal"}[k]

    # -- struktur ---------------------------------------------------------------------
    def presence_of(self, key):
        return ((self.str or {}).get("presence") or {}).get(str(key))

    def str_row(self, it):
        k = self.peta.get(it["id"]) or it.get("mpp") or None
        k = str(k) if k else None
        return k, (self.by_key.get(k) if k else None)

    def plan_of(self, r):
        n = len(r.f)
        a, b = r.f.find("1"), r.f.rfind("1")
        if b < 0:
            return {"range": "Tidak pernah dihitung", "dest": "", "end": None, "src": "-"}
        rng = f"{self.mlabel(self.months[a])} s.d. {self.mlabel(self.months[b])}"
        if b == n - 1:
            return {"range": rng, "dest": "Tetap sampai akhir horizon (Des 2031)", "end": None, "keep": True, "src": "-"}
        end = self.months[b + 1]
        nc = r.f[b + 1]
        if nc in CODES:
            return {"range": rng, "end": end, "dest": CODES[nc][1], "src": "kode di MPP", "code": nc}
        evs = [e for e in r.ev if not e.get("void") and e.get("flag") and not e["flag"].get("val") and e["flag"]["from"] == end]
        if evs:
            e = evs[-1]
            return {"range": rng, "end": end, "dest": e.get("sub") or TYPE_LABEL[e["type"]], "src": "log"}
        p = self.plans.get(r.key)
        if p and p.get("m") == end:
            return {"range": rng, "end": end, "dest": p["dest"], "src": p.get("src", "-")}
        return {"range": rng, "end": end, "dest": "Berakhir, tujuan belum tercatat", "src": "-"}

    def str_status(self, it):
        k, r = self.str_row(it)
        if not r:
            return ("Belum ada MPP Id", "nomppid")
        ri = self.mi(self.ref)
        after = "1" in r.f[ri:]
        rc = r.f[ri]
        if rc == "M" and not after:
            return ("Sudah onboard (OB)", "xls")
        if it["kind"] == "tbc":
            if after:
                return ("Sudah Active", "done")
            if rc == "B":
                return ("Tercatat TBC di MPP", "xls")
            if any(not e.get("void") and e["type"] == "tolak" for e in r.ev):
                return ("Tidak diaktifkan", "done")
            return ("Menunggu konfirmasi", "pending")
        if it["kind"] == "cj":
            inc_id, inc = self.g(r, "Incumbent ID"), self.g(r, "Incumbent Name")
            if inc_id.startswith("MDA") and first_word(inc)[:4] == first_word(it.get("label"))[:4] and (k in self.in_base or after):
                return ("Sudah join", "done")
            if k in self.in_base:
                return ("Ada kursi di 783", "fill")
            if after:
                return ("Sudah Active (Additional disetujui)", "done")
            if rc == "J":
                return ("Tercatat CJ di MPP", "xls")
            return ("Perlu dimasukkan", "pending")
        if after:
            return ("Sudah dihitung", "done")
        if rc in CODES:
            return (CODES[rc][1], "done")
        pl = self.plan_of(r)
        if pl.get("code"):
            return (CODES[pl["code"]][1], "done")
        return ("MPP Non Active", "pending")

    # -- pinjaman -------------------------------------------------------------------
    def loans(self):
        if "loans" in self._cache:
            return self._cache["loans"]
        evs = sorted([e for e in self.events if not e.get("void") and e["type"] in ("pinjam", "kembali")], key=lambda e: str(e["at"]))
        open_, closed = {}, []
        for e in evs:
            if e["type"] == "pinjam":
                open_[e["mpp"]] = e
            else:
                o = open_.pop(e["mpp"], None)
                if o:
                    closed.append({"loan": o, "close": e})
        today = datetime.now()
        act = []
        for e in open_.values():
            r = self.by_key.get(e["mpp"])
            L = e.get("loan") or {}
            try:
                start = datetime.fromisoformat(str(e.get("eff") or e["at"])[:19])
            except Exception:
                start = today
            days = max(0, (today - start).days)
            due = None
            if L.get("until"):
                try:
                    due = datetime.fromisoformat(L["until"] + "-01")
                except Exception:
                    pass
            gh, gp = grade_num(self.g(r, "Grade") if r else None), grade_num(L.get("grade"))
            gd = ("lebih tinggi" if gp > gh else "lebih rendah" if gp < gh else "sama") if gh is not None and gp is not None else "–"
            bk = self.by_key.get(L.get("borrowerKey")) if L.get("borrowerKey") else None
            act.append({"e": e, "r": r, "L": L, "days": days, "due": due, "over": bool(due and today >= due),
                        "gd": gd, "bk": bk,
                        "cross": bool(bk and r and self.g(bk, "Directorate") != self.g(r, "Directorate"))})
        res = {"act": act, "closed": closed}
        self._cache["loans"] = res
        return res

    def loan_of(self, key):
        return next((x for x in self.loans()["act"] if x["e"]["mpp"] == key), None)

    # -- additional (di luar 783) -----------------------------------------------------
    def gap_items(self):
        if "gap" in self._cache:
            return self._cache["gap"]
        i0 = self.mi(self.month)
        xls = []
        for r in self.cur:
            if r.key in self.in_base or r.f[i0] not in EXTRA:
                continue
            nm = self.g(r, "Incumbent Name")
            label = nm if self.status_of(r) == "terisi" else re.sub(r"^Vacant$", "", nm)
            xls.append({"kind": "xls", "code": r.f[i0], "k": r.key, "pos": self.g(r, "Position"), "label": label,
                        "dir": self.g(r, "Directorate"), "lvl": self.g(r, "Category 2")})
        xk = {x["k"] for x in xls}

        def tk(t):
            z = str(t or "").lower()
            z = re.sub(r"^ohs(?=[a-z])", "ohs ", z)
            z = re.sub(r"assesor|asessor", "assessor", z)
            z = re.sub(r"[^a-z ]", " ", z)
            return {w for w in z.split() if len(w) > 1 and w not in ("and", "of", "the")}

        def sim(a, b):
            A, B = tk(a), tk(b)
            return len(A & B) / max(1, len(A | B))

        def dup(it):
            code = "J" if it["kind"] == "cj" else "B"
            return any(x["code"] == code and ((it["kind"] == "cj" and it.get("label") and x["label"] and first_word(it["label"]) == first_word(x["label"]))
                                                or (x["dir"] == it["dir"] and sim(x["pos"], it["pos"]) >= 0.6)) for x in xls)

        L = []
        if self.str:
            L = [i for i in self.str["items"] if i["kind"] in ("cj", "tbc") and self.str_status(i)[1] in ("pending", "nomppid")
                 and self.str_row(i)[0] not in xk and not dup(i)]
        n = {"ob": sum(x["code"] == "M" for x in xls),
             "cj": sum(x["code"] == "J" for x in xls) + sum(i["kind"] == "cj" for i in L),
             "tbc": sum(x["code"] == "B" for x in xls) + sum(i["kind"] == "tbc" for i in L),
             "nrr": sum(x["code"] == "R" for x in xls)}
        LO = self.loans()["act"]
        lk = {x["L"].get("borrowerKey") for x in LO if x["L"].get("borrowerKey")}
        for x in xls:
            if x["k"] in lk:
                x["loan"] = next(l for l in LO if l["L"].get("borrowerKey") == x["k"])
        loan_only = []
        for x in LO:
            bkey = x["L"].get("borrowerKey")
            if bkey and bkey in xk:
                continue
            loan_only.append({"kind": "loan", "pos": x["L"].get("role") or "(role lain)", "label": x["L"].get("name"),
                              "dir": self.g(x["bk"], "Directorate") if x["bk"] else (self.g(x["r"], "Directorate") if x["r"] else ""),
                              "host": x["e"]["mpp"], "k": bkey})
        n["loan"] = len(LO)
        n["cj"] += sum(1 for x in loan_only if x["k"])
        n["nrr"] += sum(1 for x in loan_only if not x["k"])
        res = {"all": xls + L + loan_only, "xls": xls, "L": L, "n": n}
        self._cache["gap"] = res
        return res

    def scope_items(self):
        """Daftar posisi pada bulan terpilih: F, V, O (aktif) + M/J/B/R (additional)."""
        if "scope" in self._cache:
            return self._cache["scope"]
        i = self.mi(self.month)
        dirs = {self.g(r, "Directorate") for r in self.cur if self.g(r, "Directorate")}

        def nd(d):
            d = s(d)
            if not d:
                return "(kosong)"
            if d in dirs:
                return d
            a = re.sub(r"\s+", " ", d.replace("&", "and"))
            if a in dirs:
                return a
            b = re.sub(r"\band\b", "&", d)
            return b if b in dirs else d

        def info(k):
            r = self.by_key.get(str(k)) if k else None
            return {"dir": self.g(r, "Directorate"), "lvl": self.g(r, "Category 2"), "id": self.g(r, "Incumbent ID")} if r else {}

        out = []
        for r in self.cur:
            if r.f[i] != "1":
                continue
            st = self.status_of(r)
            out.append({"c": "F" if st == "terisi" else "V" if st == "vacant" else "O", "key": r.key, "pos": self.g(r, "Position"),
                        "name": "" if st == "vacant" else self.g(r, "Incumbent Name"),
                        "id": self.g(r, "Incumbent ID") if st == "terisi" else "",
                        "dir": self.g(r, "Directorate") or "(kosong)", "lvl": self.g(r, "Category 2") or "(kosong)",
                        "note": "Additional yang sudah Active" if self.is_add(r) else ("783" if r.key in self.in_base else "")})
        for it in self.gap_items()["all"]:
            name, note, inf = s(it.get("label")), "", {}
            if it["kind"] == "xls":
                c, key = it["code"], it["k"]
                inf = info(key)
                if not name:
                    rr = self.by_key.get(str(key))
                    m = re.search(r"(?:Confirmed Join|Pinjam untuk|CJ)[^:]*:\s*([^,(;]+)", self.g(rr, "OD Remarks") if rr else "", re.I)
                    if m:
                        name = m.group(1).strip()
                    if not name and c != "B":
                        for b in self.presence_of(key) or []:
                            if b.get("label") and b["label"] != b["pos"] and not re.match(r"^(vacant|to be confirmed|tbc)$", b["label"], re.I):
                                name, note = b["label"], " · nama dari struktur"
                                break
                note = "kode " + CODES[c][0] + " di MPP" + (" · pakai MPP pinjaman " + it["loan"]["e"]["mpp"] if it.get("loan") else "")
            elif it["kind"] == "loan":
                c, key = ("J" if it["k"] else "R"), it["k"] or ""
                inf = info(key or it["host"])
                note = "pakai MPP pinjaman " + it["host"]
            else:
                c = "J" if it["kind"] == "cj" else "B"
                key = self.str_row(it)[0] or ""
                inf = info(key)
                note = "dari struktur draw.io" + ("" if key else " · belum ada MPP Id")
                if c == "B":
                    name = ""
            out.append({"c": c, "key": key, "pos": s(it.get("pos")), "name": name,
                        "id": inf.get("id", "") if re.match(r"^[A-Z]{3}\d", inf.get("id", "") or "") and c != "B" else "",
                        "dir": inf.get("dir") or nd(it.get("dir")), "lvl": inf.get("lvl") or s(it.get("lvl")) or "(belum ada level)", "note": note})
        self._cache["scope"] = out
        return out

    # -- movement -------------------------------------------------------------------
    def movement_of(self, e):
        t = e["type"]
        mv, sub = e.get("move"), e.get("sub") or ""
        patch, prev = e.get("patch") or {}, e.get("prev") or {}
        if t == "isi":
            if mv:
                return MOVE_SUB[mv["kind"]] + " (posisi tujuan)", f'Vacant → {mv["name"]} ({MOVE_SUB[mv["kind"]].lower()} dari MPP {mv.get("from")})'
            return "Vacant ke terisi", "Vacant → " + (patch.get("Incumbent Name") or "terisi")
        if t == "kosong":
            if sub in ("Promosi", "Rotasi"):
                return sub, f'Terisi → vacant ({sub.lower()}{" ke MPP " + str(mv["to"]) if mv and mv.get("to") else ""})'
            if sub == "PHK / Layoff":
                return "Layoff", "Terisi → keluar (PHK / Layoff)"
            if sub == "Mutasi / promosi internal":
                return "Mutasi internal", "Pindah ke MPP lain"
            return "Karyawan keluar", "Terisi → keluar" + (f" ({sub})" if sub else "")
        if t == "status":
            return "Perubahan status kepegawaian", f'{prev.get("Employment Status") or "?"} → {patch.get("Employment Status") or "?"}'
        if t == "akhiri":
            g = ("Project Completed" if re.search("project completed", sub, re.I) else "Layoff" if re.search("lay off", sub, re.I)
                 else "Ke outsource" if re.search("outsource|aden", sub, re.I) else "Ke Labour Supply" if re.search("labour|LS", sub)
                 else "Alih teknologi" if re.search("alih", sub, re.I) else "Curve Out" if re.search("curve|spin", sub, re.I) else "Posisi diakhiri")
            return g, "MDA → " + (sub or "diakhiri")
        simple = {"unfreeze": ("Jadi Active", "Non Active → Active"), "freeze": ("Freeze", "Active → freeze"),
                  "cj": ("Additional: Confirmed Join", "→ CJ"), "tbc": ("Additional: To Be Confirmed", "→ TBC"),
                  "baru": ("Additional: New Role Request", "MPP Id baru (NRR)"),
                  "tolak": ("Tidak diaktifkan", "To be confirmed → tidak diaktifkan")}
        if t in simple:
            return simple[t]
        if t == "perpanjang":
            return "Perpanjangan", "Labour Supply → MDA" if patch.get("Sources") == "MDA" else "Diperpanjang"
        if t == "pinjam":
            return "Pinjaman MPP", "Vacant → Filled (pinjam) oleh " + (e.get("loan") or {}).get("name", "")
        if t == "kembali":
            return "Pinjaman MPP ditutup", {"approved": "Additional disetujui, kursi kembali vacant", "permanent": "Kursi dialihkan permanen",
                                            "left": "Orang keluar, kursi kembali vacant"}.get(sub, "ditutup")
        if t == "resign":
            return "Karyawan keluar", "Resign: " + (e.get("person") or {}).get("name", "")
        if t == "catatan":
            return "Catatan", ("Tindak lanjut: " if e.get("todo") else "Catatan: ") + s(e.get("reason"))[:80]
        if t == "angka":
            fl = e["flag"]
            return "Koreksi angka 1", (sub or "Koreksi") + " " + self.mlabel(fl["from"]) + (" sampai " + self.mlabel(fl["to"]) if fl.get("to") else " sampai akhir")
        return "Ubah data", ", ".join((e.get("patch") or {}).keys())

    def resign_info(self, i):
        if not i:
            return None
        L = [e for e in self.events if not e.get("void") and (
            (e["type"] == "resign" and (e.get("person") or {}).get("id") == i)
            or (e["type"] == "kosong" and re.search("resign", e.get("sub") or "", re.I) and (e.get("prev") or {}).get("Incumbent ID") == i))]
        if not L:
            return None
        e = sorted(L, key=lambda x: str(x["at"]))[-1]
        return {"eff": e.get("eff") or str(e["at"])[:10], "e": e}

    # -- timeline per orang ---------------------------------------------------------------
    def start_idx(self, f):
        for i, ch in enumerate(f):
            if ch not in ".0":
                return i
        return -1

    def person_rows(self, pid):
        rows = [r for r in self.cur if self.g(r, "Incumbent ID") == pid and self.relevant(r)]
        return sorted(rows, key=lambda r: self.start_idx(r.f))

    def segments_for(self, rows):
        segs, last = [], len(self.months) - 1
        for ri, r in enumerate(rows):
            f = r.f
            i = self.start_idx(f)
            if i < 0:
                continue
            while i <= last:
                c = f[i]
                j = i
                if c in "0.":
                    while j + 1 <= last and f[j + 1] in "0.":
                        j += 1
                else:
                    while j + 1 <= last and f[j + 1] == c:
                        j += 1
                if c == "1":
                    segs.append((i, j, "Active, dihitung dan digaji", "seg-on", f"MPP {r.key} · {self.g(r, 'Position')}"))
                elif c in CODES:
                    segs.append((i, j, CODES[c][1], "seg-" + c, f"MPP {r.key} · kode {CODES[c][0]} di MPP"))
                elif j == last:
                    nxt = rows[ri + 1] if ri + 1 < len(rows) else None
                    nidx = self.start_idx(nxt.f) if nxt else -1
                    if nxt and nidx > i:
                        j = nidx - 1
                        segs.append((i, j, "Pindah posisi", "seg-move", "ke MPP " + nxt.key))
                    else:
                        pl = self.plan_of(r)
                        lab, cls = dest_seg(pl["dest"])
                        segs.append((i, j, lab, cls, ("sumber: " + pl["src"]) if pl.get("src") not in (None, "-") else ""))
                else:
                    segs.append((i, j, "Non Active (freeze)", "seg-frz", f"MPP {r.key}"))
                i = j + 1
        return [x for x in segs if x[1] >= x[0]]

    # -- analitik (pivot) -----------------------------------------------------------------
    def an_items(self):
        if "an" in self._cache:
            return self._cache["an"]
        L = [{"r": r} for r in self.cur]
        sm = {}
        if self.str:
            for it in self.str["items"]:
                if it["kind"] not in ("cj", "tbc"):
                    continue
                if self.str_status(it)[1] not in ("pending", "nomppid"):
                    continue
                k, r = self.str_row(it)
                if r:
                    sm[r.key] = "Js" if it["kind"] == "cj" else "Bs"
                else:
                    L.append({"r": None, "kind": it["kind"],
                              "pseudo": {"Directorate": it.get("dir"), "Position": it.get("pos"),
                                         "Incumbent Name": it.get("label") if it["kind"] == "cj" else "", "Category 2": it.get("lvl") or ""}})
        self._cache["an"] = (L, sm)
        return L, sm

    def an_state(self, it, sm, m):
        if not it["r"]:
            return "Js" if it["kind"] == "cj" else "Bs"
        ch = it["r"].f[self.mi(m)]
        if ch == "1":
            return "V" if self.status_of(it["r"]) == "vacant" else "F"
        if ch in CODES:
            return ch
        return sm.get(it["r"].key, "X")

    def an_val(self, it, f):
        v = s(it["r"].v[self.C[f]]) if it["r"] else s((it.get("pseudo") or {}).get(f))
        return v or "(kosong)"

    # -- cari ------------------------------------------------------------------------------
    def find_rows(self, q):
        q = s(q).lower()
        if not q:
            return []
        out = []
        for r in self.cur:
            hay = " ".join([r.key, self.g(r, "Position"), self.g(r, "Incumbent ID"), self.g(r, "Incumbent Name")]).lower()
            if q in hay:
                out.append(r)
        return out

    def find_portal(self, q):
        q = s(q).lower()
        if not q or not self.portal:
            return []
        return [p for p in self.portal["rows"] if q in (s(p[0]) + " " + s(p[1]) + " " + s(p[4])).lower()]

    # -- kualitas data -----------------------------------------------------------------------
    def nm_of(self, i):
        r = next((x for x in self.cur if self.g(x, "Incumbent ID") == i), None)
        return self.g(r, "Incumbent Name") if r else ""

    def dq_checks(self):
        if "dq" in self._cache:
            return self._cache["dq"]
        out, n, C = [], len(self.months), self.C
        idre = re.compile(r"^[A-Z]{3}\d{3,}")
        dbl = {}
        for i in range(n):
            seen = {}
            for r in self.cur:
                if r.f[i] != "1":
                    continue
                pid = self.g(r, "Incumbent ID")
                if not idre.match(pid):
                    continue
                if pid in seen:
                    d = dbl.setdefault(pid, {"id": pid, "rows": set(), "from": self.months[i]})
                    d["rows"].update([seen[pid], r.key])
                else:
                    seen[pid] = r.key
        out.append(dict(id="dbl", sev="bad", title="Karyawan terhitung dua kali di bulan yang sama",
                        hint="Satu Incumbent ID aktif di lebih dari satu MPP Id pada bulan yang sama. Headcount jadi terlalu tinggi.",
                        head=["Incumbent ID", "Nama", "MPP Id", "Periode"],
                        rows=[[d["id"], self.nm_of(d["id"]), ", ".join(sorted(d["rows"])), "mulai " + self.mlabel(d["from"])] for d in dbl.values()]))
        multi = {}
        for r in self.cur:
            pid = self.g(r, "Incumbent ID")
            if idre.match(pid):
                multi.setdefault(pid, []).append(r.key)
        out.append(dict(id="multi", sev="info", title="Karyawan tercatat di lebih dari satu MPP Id secara berurutan",
                        hint="Umumnya pemindahan dari baris fase proyek ke fase operasi. Tidak dobel hitung, tapi riwayat kursinya terpecah.",
                        head=["Incumbent ID", "Nama", "MPP Id"],
                        rows=[[k, self.nm_of(k), ", ".join(v)] for k, v in multi.items() if len(v) > 1 and k not in dbl]))
        ns = [r for r in self.cur if self.g(r, "Incumbent ID") and not re.match(r"^vacant$", self.g(r, "Incumbent ID"), re.I)
              and not re.match(r"^MDA\d{4}$", self.g(r, "Incumbent ID"))]
        out.append(dict(id="ns", sev="warn", title="Incumbent ID tidak standar",
                        hint="Bukan format MDA0000 dan bukan Vacant, misalnya Outsourcing, Outsourxe, IYOSA, TPR. Sebaiknya diseragamkan.",
                        head=["MPP Id", "Posisi", "Incumbent ID", "Nama"],
                        rows=[[r.key, self.g(r, "Position"), self.g(r, "Incumbent ID"), self.g(r, "Incumbent Name")] for r in ns]))
        na = [r for r in self.cur if self.status_of(r) == "nonaktif" and "1" in r.f]
        out.append(dict(id="na", sev="bad", title="Status Non-active tapi masih dihitung",
                        hint="Employment Status Non-active namun masih ada flag 1 di bulan tertentu.",
                        head=["MPP Id", "Posisi", "Status", "Mulai dihitung"],
                        rows=[[r.key, self.g(r, "Position"), self.g(r, "Employment Status"), self.mlabel(self.months[r.f.index("1")])] for r in na]))
        vari = {}
        for r in self.cur:
            v = self.g(r, "Employment Status")
            if v:
                vari.setdefault(re.sub(r"[^a-z]", "", v.lower()), set()).add(v)
        out.append(dict(id="sp", sev="warn", title="Penulisan Employment Status tidak seragam",
                        hint="Nilai yang sama ditulis dengan beberapa cara. Pakai pilihan dari daftar saat mencatat perubahan.",
                        head=["Variasi"], rows=[[", ".join(f'"{x}"' for x in sorted(v))] for v in vari.values() if len(v) > 1]))
        out.append(dict(id="noid", sev="bad", title="Baris tanpa MPP Id",
                        hint="Baris ini tidak punya kunci permanen, sehingga perubahan dan gaji tidak bisa ditelusuri.",
                        head=["Baris", "Posisi", "Direktorat"],
                        rows=[["No " + self.g(r, "No"), self.g(r, "Position"), self.g(r, "Directorate")] for r in self.cur if r.v[C["MPP Id"]] is None]))
        if self.portal:
            P, ai = self._pmap, self.mi(self.month)
            act_ids = {}
            for r in self.cur:
                pid = self.g(r, "Incumbent ID")
                if re.match(r"^MDA\d{4}$", pid) and "1" in r.f[:ai + 1]:
                    act_ids[pid] = r
            all_ids = {self.g(r, "Incumbent ID") for r in self.cur}
            max_p = max(int(s(p[0])[3:]) for p in self.portal["rows"] if re.match(r"^MDA\d{4}$", s(p[0])))
            not_p = [(i, r) for i, r in act_ids.items() if i not in P]
            new_j = [(i, r) for i, r in not_p if int(re.search(r"\d+", i).group(0)) > max_p]
            old_np = [(i, r) for i, r in not_p if int(re.search(r"\d+", i).group(0)) <= max_p]
            h4 = ["MPP Id", "Incumbent ID", "Nama di MPP", "Posisi"]

            def rr(L):
                return [[r.key, i, self.g(r, "Incumbent Name"), self.g(r, "Position")] for i, r in L]
            out.append(dict(id="nj", sev="info", title="Karyawan baru, belum ada di export Portal",
                            hint=f"MDA ID di atas nomor terakhir di Portal (MDA{max_p:04d}). Bukan resign; unggah export Portal terbaru untuk memastikan.", head=h4, rows=rr(new_j)))
            off = [(i, r) for i, r in act_ids.items() if i in P and self.portal_kind(P[i]) == "off" and not self.resign_info(i) and "1" in r.f[ai:]]
            out.append(dict(id="off", sev="bad", title="Masih Active di MPP, tapi Non-Active di Portal",
                            hint="Menurut Portal orangnya sudah tidak aktif, tetapi barisnya masih dihitung di MPP. Catat sebagai karyawan keluar atau kosongkan barisnya.", head=h4, rows=rr(off)))
            out.append(dict(id="np", sev="warn", title="Ada di MPP, tidak ada di Portal",
                            hint="MDA ID lama yang tidak ada di Portal: kemungkinan sudah keluar. Pastikan, lalu catat sebagai karyawan keluar.", head=h4, rows=rr(old_np)))
            not_m = [p for p in self.portal["rows"] if self.portal_kind(p) == "act" and s(p[0]) not in all_ids and not self.resign_info(s(p[0]))]
            out.append(dict(id="nm", sev="warn", title="Ada di Portal, belum ada di MPP",
                            hint="Karyawan aktif di Portal yang belum ditempatkan ke MPP Id mana pun. Isi ke posisi vacant yang sesuai.",
                            head=["Employee ID", "Nama", "Posisi di Portal", "Direktorat"], rows=[[p[0], p[1], p[4], p[2]] for p in not_m]))
            mis = [(i, r) for i, r in act_ids.items() if i in P and self.portal_kind(P[i]) == "act" and norm(P[i][4]) != norm(self.g(r, "Position"))]
            out.append(dict(id="mis", sev="info", title="Judul posisi berbeda antara MPP dan Portal",
                            hint="Perlu diputuskan mana yang benar. Jika MPP yang perlu diubah, gunakan “Ubah data posisi”.",
                            head=["MPP Id", "Incumbent ID", "Judul di MPP", "Judul di Portal"],
                            rows=[[r.key, i, self.g(r, "Position"), P[i][4]] for i, r in mis]))
        self._cache["dq"] = out
        return out


# --------------------------------------------------------------------------
# Pembuat event (satu form -> satu atau beberapa event)
# --------------------------------------------------------------------------
def _prev(M, row, patch):
    return {k: (None if row.v[M.C[k]] is None else row.v[M.C[k]]) for k in patch}


def _base(row_key, typ, f, by):
    return {"id": uuid.uuid4().hex[:12], "mpp": row_key, "type": typ, "at": datetime.now().isoformat(timespec="seconds"),
            "eff": f.get("eff") or date.today().isoformat(), "by": by, "reason": s(f.get("reason")), "ref": s(f.get("ref")), "void": False}


def make_events(M: Model, r: Row, t: str, f: dict, by=None):
    """Kembalikan (daftar_event, pesan_error)."""
    C = M.C
    e = _base(r.key, t, f, by)
    out = []

    def err(m):
        return [], m

    if t == "isi":
        i, nm = s(f.get("id")), s(f.get("name"))
        if not i or not nm:
            return err("Isi Incumbent ID dan nama karyawan.")
        e["patch"] = {"Incumbent ID": i, "Incumbent Name": nm, "Date of Join": f.get("doj") or None,
                      "Employment Status": s(f.get("es")) or r.v[C["Employment Status"]]}
        for k in f.get("move_keys") or []:
            o = M.by_key.get(k)
            if not o:
                continue
            e2 = _base(o.key, "kosong", f, by)
            e2["reason"] = f"Karyawan {i} dipindah ke MPP {r.key}" + (" · " + e["reason"] if e["reason"] else "")
            e2["sub"] = "Mutasi / promosi internal"
            e2["patch"] = {"Incumbent ID": "Vacant", "Incumbent Name": "Vacant", "Date of Join": None}
            e2["prev"] = _prev(M, o, e2["patch"])
            out.append(e2)
    elif t == "kosong":
        e["patch"] = {"Incumbent ID": "Vacant", "Incumbent Name": "Vacant", "Date of Join": None}
        e["sub"] = f.get("exit") or "Lainnya"
        e["reason"] = e["reason"] or e["sub"]
    elif t in ("promosi", "rotasi"):
        sub = MOVE_SUB[t]
        pid, nm = M.g(r, "Incumbent ID"), M.g(r, "Incumbent Name")
        dk = s(f.get("dest"))
        d = M.by_key.get(dk) if dk else None
        if dk and not d:
            return err(f"MPP Id tujuan {dk} tidak ditemukan.")
        if d and d.key == r.key:
            return err("MPP Id tujuan tidak boleh sama dengan posisi ini.")
        e["type"], e["sub"] = "kosong", sub
        e["move"] = {"kind": t, "id": pid, "name": nm, "to": d.key if d else None}
        e["patch"] = {"Incumbent ID": "Vacant", "Incumbent Name": "Vacant", "Date of Join": None}
        if not e["reason"]:
            e["reason"] = sub + (f" ke MPP {d.key} ({M.g(d, 'Position')})" if d else "")
        if d:
            e2 = _base(d.key, "isi", f, by)
            e2["reason"] = f"{sub} dari MPP {r.key} ({M.g(r, 'Position')})" + (" · " + s(f.get("reason")) if s(f.get("reason")) else "")
            e2["sub"] = sub
            e2["move"] = {"kind": t, "id": pid, "name": nm, "from": r.key}
            e2["patch"] = {"Incumbent ID": pid, "Incumbent Name": nm, "Date of Join": r.v[C["Date of Join"]] or None,
                           "Employment Status": r.v[C["Employment Status"]] or d.v[C["Employment Status"]]}
            e2["prev"] = _prev(M, d, e2["patch"])
            out.append(e2)
    elif t == "status":
        e["patch"] = {"Employment Status": f.get("new_status")}
        e["reason"] = e["reason"] or "Perubahan status kepegawaian"
    elif t in ("freeze", "unfreeze"):
        a, b = f.get("from"), f.get("to") or None
        if b and b < a:
            return err("Bulan akhir harus setelah bulan mulai.")
        e["flag"] = {"from": a, "to": b, "val": t == "unfreeze"}
    elif t == "akhiri":
        why = f.get("why") or "Lainnya"
        e["flag"] = {"from": f.get("from"), "to": None, "val": False}
        if why in END_CODE:
            e["flag"]["code"] = END_CODE[why]
        e["sub"] = why
        e["reason"] = why + (" · " + e["reason"] if e["reason"] else "")
        if why.startswith("Labour"):
            e["patch"] = {"Confirmation LS": "Labor Supply"}
    elif t == "perpanjang":
        a, b = f.get("from"), f.get("to") or None
        if b and b < a:
            return err("Bulan akhir harus setelah bulan mulai.")
        e["flag"] = {"from": a, "to": b, "val": True}
        if f.get("ls_to_mda"):
            e["patch"] = {"Confirmation LS": None, "Sources": "MDA"}
    elif t == "angka":
        a, b, v = f.get("from"), f.get("to") or None, f.get("num", "1")
        if b and b < a:
            return err("Bulan akhir harus setelah bulan mulai.")
        e["flag"] = {"from": a, "to": b, "val": v == "1", "code": v}
        e["sub"] = "Tambah 1" if v == "1" else "Hapus 1" if v == "." else "Kode " + CODES[v][0]
    elif t == "catatan":
        if not e["reason"]:
            return err("Tulis catatannya di kolom Alasan / catatan.")
        e["note"] = True
        if f.get("todo"):
            e["todo"] = True
    elif t == "ubah":
        k, v = f.get("field"), s(f.get("value"))
        if s(r.v[C[k]]) == v:
            return err("Nilai baru sama dengan nilai sekarang.")
        e["patch"] = {k: v or None}
    elif t == "pinjam":
        nm = s(f.get("name"))
        if not nm:
            return err("Isi nama orang yang memakai kursi ini.")
        bk = s(f.get("borrower"))
        if bk and bk not in M.by_key:
            return err(f"MPP Id role asli {bk} tidak ditemukan.")
        role = s(f.get("role"))
        e["loan"] = {"name": nm, "id": s(f.get("id")) or None, "role": role, "borrowerKey": bk or None,
                     "grade": s(f.get("grade")), "until": f.get("until") or None}
        e["patch"] = {"Incumbent ID": s(f.get("id")) or "TBC", "Incumbent Name": nm,
                      "OD Remarks": "Pinjam untuk " + (role or "role lain") + (f" (MPP {bk})" if bk else " (NRR)")}
        e["reason"] = e["reason"] or "Pinjam MPP vacant untuk " + nm
    elif t == "kembali":
        lo = M.loan_of(r.key)
        if not lo:
            return err("Tidak ada pinjaman aktif di MPP Id ini.")
        o = f.get("outcome", "left")
        e["sub"] = o
        if o == "permanent":
            e["patch"] = {"Position": lo["L"].get("role") or M.g(r, "Position"), "OD Remarks": "Dialihkan permanen dari pinjaman"}
        else:
            e["patch"] = {"Incumbent ID": "Vacant", "Incumbent Name": "Vacant", "Date of Join": None, "OD Remarks": None}
        bkey = lo["L"].get("borrowerKey")
        if o == "approved" and bkey and bkey in M.by_key:
            frm = M.months[max(0, M.mi((e["eff"] or "")[:7]))] if M.mi((e["eff"] or "")[:7]) >= 0 else M.month
            e2 = _base(bkey, "unfreeze", f, by)
            e2["flag"] = {"from": frm, "to": None, "val": True}
            e2["reason"] = f"Additional disetujui, pindah dari kursi pinjaman MPP {r.key}"
            e3 = _base(bkey, "isi", f, by)
            e3["patch"] = {"Incumbent ID": lo["L"].get("id") or "Vacant", "Incumbent Name": lo["L"].get("name")}
            e3["reason"] = f"Pindah dari kursi pinjaman MPP {r.key}"
            out += [e2, e3]
        e["reason"] = e["reason"] or {"approved": "Additional disetujui", "permanent": "Kursi dialihkan permanen", "left": "Orang keluar"}[o]
    elif t == "tbc":
        e["flag"] = {"from": f.get("from"), "to": f.get("to") or None, "val": False, "code": "B"}
        e["reason"] = e["reason"] or "To Be Confirmed: sourcing, belum offering"
    elif t == "cj":
        nm = s(f.get("cj_name"))
        if not nm:
            return err("Isi nama yang akan join.")
        a, b = f.get("from"), f.get("to") or None
        if b and b < a:
            return err("Bulan akhir harus setelah bulan mulai.")
        dt = f.get("cj_date") or ""
        e["flag"] = {"from": a, "to": b, "val": False, "code": "J"}
        e["patch"] = {"Last Status": "Confirmed Join", "OD Remarks": "Confirmed Join: " + nm + (f", rencana join {dt}" if dt else "")}
        e["reason"] = e["reason"] or "Confirmed Join: " + nm
    elif t == "tolak":
        e["reason"] = e["reason"] or "Tidak diaktifkan"
    else:
        return err("Jenis perubahan tidak dikenal.")
    if not e["reason"] and t != "isi":
        return err("Tuliskan alasan singkat supaya perubahan bisa ditelusuri.")
    if e.get("patch") and "prev" not in e:
        e["prev"] = _prev(M, r, e["patch"])
    return [e] + out, None


def make_new_role(M: Model, f: dict, by=None):
    pos = s(f.get("Position"))
    if not pos:
        return [], "Isi judul posisi."
    if not s(f.get("reason")):
        return [], "Tuliskan alasan singkat supaya perubahan bisa ditelusuri."
    nid, no = M.next_mpp_id(), M.next_no()
    e = _base(str(nid), "baru", f, by)
    patch = {"No": no, "MPP Id": nid, "Incumbent ID": "Vacant", "Incumbent Name": "Vacant", "Last Status": "New Role Request"}
    for k in ["Position", "Directorate", "Sub-Directorate", "Division", "Department", "Section", "Category 1", "Category 2",
              "Grade", "Employment Status", "Work Location", "OD Remarks"]:
        if s(f.get(k)):
            patch[k] = s(f[k])
    e["patch"] = patch
    e["flag"] = {"from": f.get("from") or M.month, "to": None, "val": False, "code": "R"}
    return [e], None


def make_resign(M: Model, f: dict, by=None):
    pid, nm = s(f.get("id")), s(f.get("name"))
    if not pid or not nm:
        return [], "Isi Employee ID dan nama."
    e = _base(None, "resign", f, by)
    e["person"] = {"id": pid, "name": nm, "pos": s(f.get("pos"))}
    e["reason"] = e["reason"] or "Resign"
    return [e], None


# ============================================================================
# 4. UI: TEMA, SESI, KOMPONEN, GRAFIK SVG
# ============================================================================
PAGES = ["Ringkasan", "Analisis", "Analitik", "Update MPP", "Register MPP", "Additional",
         "Struktur vs MPP", "Orchart to Excel", "Excel to Orchart", "Pergerakan", "Kualitas Data", "Ekspor", "Diskusi"]
NAV_GROUPS = {"Dashboard": ["Ringkasan", "Analisis", "Analitik"],
              "Data MPP": ["Update MPP", "Register MPP", "Additional", "Pergerakan", "Kualitas Data"],
              "Struktur Organisasi": ["Struktur vs MPP", "Orchart to Excel", "Excel to Orchart"],
              "Lainnya": ["Ekspor", "Diskusi"]}
NAV_ICONS = {"Dashboard": ":material/dashboard:", "Data MPP": ":material/table_view:",
             "Struktur Organisasi": ":material/account_tree:", "Lainnya": ":material/more_horiz:"}
MAINT_PAGES = set()  # halaman yang butuh data di luar Excel MPP

# Tema mengikuti artifact asli: palet terang dan gelap (otomatis mengikuti pengaturan OS),
# font Archivo (judul) dan IBM Plex (isi, angka).
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Archivo:wght@500;600;700;800&family=IBM+Plex+Sans:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap');
:root{--bg:#f3f4f1;--surface:#ffffff;--sunk:#eceee9;--line:#d6d9d2;--fg:#1d2321;--muted:#5d6762;--accent:#a8741a;--accent-ink:#ffffff;--accent-soft:#f3e6cc;
--ok:#2f7d55;--ok-soft:#dcefe3;--warn:#b26b00;--warn-soft:#fbe9cc;--bad:#b4372d;--bad-soft:#f6dcd8;--info:#33658a;--info-soft:#dbe7f0;
--base-line:#8b938f;--add:#6a4c9c;--add-soft:#ebe3f6;--f-display:"Archivo","Helvetica Neue",Arial,sans-serif;
--f-body:"IBM Plex Sans","Segoe UI",Roboto,Arial,sans-serif;--f-mono:"IBM Plex Mono",ui-monospace,Menlo,Consolas,monospace;--r:6px}
@media (prefers-color-scheme: dark){:root{--bg:#141816;--surface:#1c2120;--sunk:#232a28;--line:#33403c;--fg:#e7ebe8;--muted:#9aa6a0;--accent:#d9a441;--accent-ink:#1a1405;--accent-soft:#3a2f17;
--ok:#5cbf8a;--ok-soft:#1e3a2b;--warn:#e3a33f;--warn-soft:#3d2e14;--bad:#ec7b70;--bad-soft:#43221f;--info:#7fb2d8;--info-soft:#1d3142;--base-line:#76807b;--add:#b9a0e6;--add-soft:#2f2640}}
html,body,.stApp,[data-testid="stAppViewContainer"]{background:var(--bg)!important;color:var(--fg);font-family:var(--f-body);font-size:14px}
html{overflow-x:hidden}
[data-testid="stSidebar"],[data-testid="stSidebarCollapsedControl"],[data-testid="collapsedControl"],[data-testid="stHeader"],[data-testid="stToolbar"],[data-testid="stDecoration"]{display:none!important}
.block-container{max-width:1280px;padding:0 16px 60px!important}
h1,h2,h3,h4{font-family:var(--f-display)!important;color:var(--fg)}
.stMarkdown p,.stMarkdown li,label,[data-testid="stCaptionContainer"]{font-family:var(--f-body)}
[data-testid="stCaptionContainer"]{color:var(--muted)}
/* header sticky: latar penuh lebar lewat pseudo-element */
.st-key-topbar{position:sticky;top:0;z-index:100;isolation:isolate;padding:10px 0 6px;margin-bottom:16px}
.st-key-topbar::before{content:"";position:absolute;z-index:-1;top:0;bottom:0;left:50%;width:100vw;transform:translateX(-50%);background:var(--surface);border-bottom:1px solid var(--line)}
.st-key-topbar [data-testid="stHorizontalBlock"]{gap:.75rem}
.st-key-topbar [data-testid="stVerticalBlock"]{gap:.35rem}
.brand b{font-family:var(--f-display);font-weight:800;font-size:18px;letter-spacing:-.01em;display:block;line-height:1.2;color:var(--fg)}
.brand span{font-size:12px;color:var(--muted);display:block;line-height:1.3}
.brand-wrap{display:flex;align-items:center;gap:12px;min-width:0}
.brand-wrap .brand{min-width:0}.brand-wrap .brand span{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.brand-logo{height:40px;max-width:130px;width:auto;object-fit:contain;flex:none;display:block}
.hero-logo{height:52px;max-width:200px;width:auto;object-fit:contain;display:block;margin:0 0 14px}
@media (prefers-color-scheme: dark){.brand-logo,.hero-logo{background:#fff;padding:3px 7px;border-radius:6px}}
/* navigasi tab */
.st-key-navgroups{gap:4px;border-top:1px solid var(--line);padding-top:8px;flex-wrap:wrap}
.st-key-navpages{gap:2px;flex-wrap:wrap;background:var(--sunk);border-radius:var(--r);padding:4px}
.st-key-navgroups button,.st-key-navpages button{min-height:0!important;border:0!important;border-radius:var(--r)!important;padding:6px 14px!important;box-shadow:none!important}
.st-key-navgroups button p,.st-key-navpages button p{font-family:var(--f-display);font-weight:600;font-size:13px;white-space:nowrap;margin:0}
.st-key-navgroups button[data-testid="stBaseButton-tertiary"],.st-key-navpages button[data-testid="stBaseButton-tertiary"]{background:transparent!important;color:var(--muted)!important}
.st-key-navgroups button[data-testid="stBaseButton-tertiary"]:hover{background:var(--sunk)!important;color:var(--fg)!important}
.st-key-navpages button[data-testid="stBaseButton-tertiary"]:hover{background:var(--surface)!important;color:var(--fg)!important}
.st-key-navgroups button[data-testid="stBaseButton-primary"]{background:var(--accent-soft)!important;color:var(--fg)!important}
.st-key-navgroups button[data-testid="stBaseButton-primary"] p{color:var(--fg)!important}
.st-key-gs [data-testid="stForm"]{border:1px solid var(--line);background:var(--sunk);border-radius:999px;padding:2px 3px 2px 14px}
.st-key-gs input{background:transparent!important;border:0!important;box-shadow:none!important;padding:6px 4px;font-size:14px}
.st-key-gs [data-baseweb="input"],.st-key-gs [data-baseweb="base-input"]{background:transparent!important;border:0!important}
.st-key-gs button{border-radius:999px!important;background:var(--accent)!important;color:var(--accent-ink)!important;border:0!important;font-family:var(--f-display);font-weight:700;padding:4px 16px;min-height:0;white-space:nowrap}
.st-key-gs button p{color:var(--accent-ink)!important}
/* panel (container border) */
[data-testid="stVerticalBlockBorderWrapper"]:has(>div>[data-testid="stVerticalBlock"]>.panel-mark),.panel{background:var(--surface)!important;border:1px solid var(--line)!important;border-radius:var(--r)!important;padding:4px 6px}
.panel{padding:16px;min-width:0}
.panel-head{margin-bottom:10px}
.panel-head h2,.stMarkdown .panel-head h2{font-size:17px!important;font-weight:700;margin:0!important;padding:0!important;color:var(--fg)}
.sub,.stMarkdown .sub{color:var(--muted)!important;font-size:13px!important;margin:4px 0 0!important;max-width:78ch;line-height:1.45!important}
/* KPI */
.kpis{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:1px;background:var(--line);border:1px solid var(--line);border-radius:var(--r);overflow:hidden;margin:6px 0 4px}
.kpis.k7{grid-template-columns:repeat(auto-fit,minmax(130px,1fr))}
.kpi{background:var(--surface);padding:12px 14px;display:flex;flex-direction:column;gap:2px;min-width:0}
.kpi .l{font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);font-weight:600}
.kpi .n{font-family:var(--f-display);font-size:26px;font-weight:700;font-variant-numeric:tabular-nums;color:var(--fg)}
.kpi .d{font-size:12px;color:var(--muted)}
.kpi.lead .n{color:var(--accent)}.kpi.on{box-shadow:inset 0 -3px 0 var(--accent)}
.pos{color:var(--ok)!important}.neg{color:var(--bad)!important}.addc{color:var(--add)!important}
.scope{display:flex;flex-wrap:wrap;gap:6px 14px;align-items:center;margin:0 0 12px;padding:10px 12px;background:var(--sunk);border-radius:var(--r);font-size:13px}
.scope b{font-size:12px;text-transform:uppercase;letter-spacing:.05em;color:var(--muted)}
/* tabel */
.tbl-wrap{overflow:auto;border:1px solid var(--line);border-radius:var(--r);background:var(--surface)}
table.t{border-collapse:collapse;width:100%;font-size:13px;color:var(--fg)}
table.t th,table.t td{padding:7px 10px;text-align:left;border-bottom:1px solid var(--line);vertical-align:top}
table.t th{font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:var(--muted);font-weight:600;background:var(--sunk);position:sticky;top:0;white-space:nowrap}
table.t td.num,table.t th.num{text-align:right;font-variant-numeric:tabular-nums}
table.t tbody tr:last-child td{border-bottom:0}
table.t tbody tr:hover td{background:var(--sunk)}
.mono{font-family:var(--f-mono);font-size:12px}.muted{color:var(--muted)}
.pill{display:inline-flex;align-items:center;gap:4px;font-size:11px;font-weight:600;padding:2px 7px;border-radius:999px;white-space:nowrap}
.p-ok{background:var(--ok-soft);color:var(--ok)}.p-warn{background:var(--warn-soft);color:var(--warn)}.p-bad{background:var(--bad-soft);color:var(--bad)}
.p-info{background:var(--info-soft);color:var(--info)}.p-mute{background:var(--sunk);color:var(--muted)}.p-acc{background:var(--accent-soft);color:var(--accent)}.p-add{background:var(--add-soft);color:var(--add)}
.chart svg{display:block;width:100%;height:auto}
.chart text{fill:var(--muted);font-family:var(--f-body);font-size:11px}
.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--muted)}
.legend i{display:inline-block;width:14px;height:3px;vertical-align:middle;margin-right:5px;border-radius:2px}
.empty{padding:22px;text-align:center;color:var(--muted);border:1px dashed var(--line);border-radius:var(--r)}
.notice{font-size:13px;padding:9px 12px;border-radius:var(--r);background:var(--info-soft);color:var(--info);margin:8px 0}
.notice.warn{background:var(--warn-soft);color:var(--warn)}
details.dq{border:1px solid var(--line);border-radius:var(--r);background:var(--surface);margin-top:6px}
details.dq>summary{cursor:pointer;padding:10px 14px;display:flex;gap:12px;align-items:center;list-style:none;color:var(--fg)}
details.dq>summary::-webkit-details-marker{display:none}
details.dq>summary .c{font-family:var(--f-display);font-weight:700;font-size:20px;min-width:44px;text-align:right;font-variant-numeric:tabular-nums}
details.dq>summary .t{flex:1;min-width:0}details.dq>summary .t small{display:block;color:var(--muted);font-size:12px}
details.dq .body{padding:0 14px 14px}
.grid2{display:grid;grid-template-columns:minmax(0,1.4fr) minmax(0,1fr);gap:20px}
.grid2.eq{grid-template-columns:repeat(2,minmax(0,1fr))}
@media (max-width:900px){.grid2,.grid2.eq{grid-template-columns:minmax(0,1fr)}.kpis{grid-template-columns:repeat(3,minmax(0,1fr))}}
.lvgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(110px,1fr));gap:8px;margin-bottom:14px}
.lvcell{background:var(--sunk);border-radius:var(--r);padding:8px 10px}
.lvcell .m{font-size:11px;text-transform:uppercase;letter-spacing:.05em;font-weight:600;color:var(--muted)}
.lvcell .v{font-family:var(--f-display);font-size:22px;font-weight:700;color:var(--fg)}
.lvcell .b{height:4px;background:var(--line);border-radius:2px}.lvcell .b i{display:block;height:4px;background:var(--accent);border-radius:2px}
.statcol{background:var(--sunk);border:1px solid var(--line);border-radius:var(--r);padding:14px 16px}
.statcol .l{font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);font-weight:600}
.statcol .big{font-family:var(--f-display);font-size:30px;font-weight:700;color:var(--fg)}
.statcol .big span{font-size:14px;font-weight:600;color:var(--muted)}
/* widget Streamlit: seragam dengan artifact */
[data-testid="stTextInput"] input,[data-testid="stTextArea"] textarea,[data-testid="stNumberInput"] input,[data-testid="stDateInput"] input,
[data-baseweb="select"]>div{background:var(--surface)!important;color:var(--fg)!important;border-color:var(--line)!important;border-radius:var(--r)!important}
[data-testid="stWidgetLabel"] p{font-size:12px;color:var(--muted);font-weight:500}
.stButton>button,.stDownloadButton>button{border-radius:var(--r);border:1px solid var(--line);background:var(--surface);color:var(--fg);font-weight:600;padding:5px 12px}
.stButton>button:hover,.stDownloadButton>button:hover{background:var(--sunk);border-color:var(--line);color:var(--fg)}
.stButton>button[kind="primary"],.stDownloadButton>button[kind="primary"],[data-testid="stBaseButton-primary"]{background:var(--accent)!important;border-color:var(--accent)!important;color:var(--accent-ink)!important}
[data-testid="stBaseButton-primary"] p{color:var(--accent-ink)!important}
[data-testid="stExpander"] details{border:1px solid var(--line);border-radius:var(--r);background:var(--surface)}
[data-testid="stExpander"] summary p{color:var(--fg)}
[data-testid="stForm"]{border-color:var(--line)}
/* sub-navigasi (segmented control) seperti .subnav di artifact */
[class*="st-key-subnav_"] [role="radiogroup"]{display:flex;gap:4px;padding:4px;background:var(--surface);border:1px solid var(--line);border-radius:10px;overflow-x:auto;width:100%}
[class*="st-key-subnav_"] button[data-variant="segmented_control"]{border:0!important;background:transparent!important;border-radius:var(--r)!important;box-shadow:none!important;padding:7px 12px;min-height:0;flex:0 0 auto}
[class*="st-key-subnav_"] button[data-variant="segmented_control"] p{font-family:var(--f-display);font-weight:600;font-size:13px;color:var(--muted);margin:0}
[class*="st-key-subnav_"] button[data-variant="segmented_control"]:hover{background:var(--sunk)!important}
[class*="st-key-subnav_"] button[data-variant="segmented_control"][data-selected="true"]{background:var(--fg)!important}
[class*="st-key-subnav_"] button[data-variant="segmented_control"][data-selected="true"] p{color:var(--bg)!important}
.stTabs [data-baseweb="tab-list"]{gap:4px;background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:4px}
.stTabs [data-baseweb="tab"]{border-radius:var(--r);padding:6px 12px;font-family:var(--f-display)}
.stTabs [aria-selected="true"]{background:var(--fg)}
.stTabs [aria-selected="true"] p{color:var(--bg)!important}
.stTabs [data-baseweb="tab-highlight"],.stTabs [data-baseweb="tab-border"]{display:none}
/* landing */
.hero{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:28px 30px;margin:24px 0 18px}
.hero .eyebrow{font-size:12.5px;color:var(--accent);font-weight:700;letter-spacing:.09em}
.hero .title{font-family:var(--f-display);font-size:34px;font-weight:800;color:var(--fg);margin:6px 0 8px}
.hero .lead{color:var(--muted);font-size:15.5px;max-width:820px;line-height:1.5}
.maint{display:flex;gap:18px;align-items:flex-start;background:var(--surface);border:1px dashed var(--accent);border-radius:12px;padding:22px 26px;color:var(--fg);margin:8px 0 14px}
.maint .mi{font-size:42px;line-height:1}.maint .mt{font-family:var(--f-display);font-size:20px;font-weight:700;color:var(--accent);margin-bottom:6px}
.maint .md{color:var(--muted);font-size:14.5px;margin-top:6px}.maint ul{margin:6px 0 4px 18px;padding:0}.maint li{margin:4px 0;color:var(--fg);font-size:14px}
.mini{background:var(--sunk);border:1px dashed var(--accent);border-radius:8px;padding:9px 12px;color:var(--fg);font-size:13.5px;margin:6px 0;line-height:1.4}
.mini b{color:var(--accent)}.mini span{color:var(--muted)}
.dl{display:grid;grid-template-columns:140px minmax(0,1fr);gap:4px 12px;font-size:13px}.dl dt{color:var(--muted)}.dl dd{margin:0;overflow-wrap:anywhere;color:var(--fg)}
.dl.prof{grid-template-columns:150px minmax(0,1fr);gap:9px 14px;font-size:14px}.dl.prof dd{font-weight:600}
.bignow{font-family:var(--f-display);font-size:26px;font-weight:700;margin-top:8px}.bignow.on{color:var(--ok)}.bignow.off{color:var(--muted)}
.segbar{display:flex;height:22px;border-radius:5px;overflow:hidden;gap:2px}.segaxis{display:flex;justify-content:space-between;font-size:11px;color:var(--muted);margin-top:4px}
.seglist{display:flex;flex-direction:column;gap:12px;margin-top:16px}.segrow{display:flex;gap:12px;align-items:flex-start;color:var(--fg)}
.segrow .dot{width:12px;height:12px;border-radius:3px;margin-top:6px;flex:none}.segwhen{font-family:var(--f-display);font-size:18px;font-weight:700}.seglab{font-size:15px}
.hist{display:flex;flex-direction:column;border-left:2px solid var(--line);margin-left:6px}.hist .it{position:relative;padding:0 0 12px 14px;color:var(--fg)}
.hist .it::before{content:"";position:absolute;left:-6px;top:4px;width:10px;height:10px;border-radius:50%;background:var(--accent)}
.hist .it.void{opacity:.55}.hist .it.void::before{background:var(--line)}.hist .meta{font-size:12px;color:var(--muted)}
.steps{margin:0;padding-left:18px;color:var(--muted);font-size:13px}
/* bar status: warna berbeda per jenis status, kontras di mode terang dan gelap */
.seg-on{background:var(--ok)}.seg-L{background:#d6483f}.seg-A{background:#e0873a}.seg-S{background:#7c5cc4}.seg-O{background:#3b7fb5}.seg-C{background:#b07a3c}
.seg-T{background:#3aa6a0}.seg-M{background:#d1a31f}.seg-J{background:#c2578f}.seg-B{background:#4aa8d8}.seg-R{background:#9aa83a}
.seg-move{background:var(--base-line)}.seg-end{background:#5f6b66}.seg-frz{background:var(--line)}
.seg-unk{background:repeating-linear-gradient(45deg,var(--base-line),var(--base-line) 4px,var(--sunk) 4px,var(--sunk) 8px)}
.legend.sq i{width:11px;height:11px;border-radius:3px;margin-right:6px;vertical-align:-1px}
.tl{display:flex;gap:1px;padding:3px;background:var(--sunk);border:1px solid var(--line);border-radius:6px}.tl span{flex:1;height:14px}
.prow{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.2fr);gap:16px;margin:8px 0}
@media (max-width:900px){.prow{grid-template-columns:minmax(0,1fr)}}
.bignext{font-size:14px;color:var(--muted);margin-top:2px}
.segbar>div{min-width:3px}
</style>
"""


def inject_css():
    st.markdown(CSS, unsafe_allow_html=True)


# --- penyimpanan sesi (memori saja, tidak ada file) ---------------------------
def db(name, default):
    store = st.session_state.setdefault("_db", {})
    if name not in store:
        store[name] = default
    return store[name]


def db_set(name, obj):
    st.session_state.setdefault("_db", {})[name] = obj


def load_events():
    return db("events", [])


def save_events(new):
    db("events", []).extend(new)


def void_event(eid, who):
    for e in load_events():
        if e["id"] == eid:
            e["void"], e["voidAt"], e["voidBy"] = True, datetime.now().isoformat(timespec="seconds"), who


def goto(page, key=None, typ=None, **extra):
    st.session_state["nav"] = page
    if key:
        st.session_state["upd_key"] = str(key)
    if typ:
        st.session_state["upd_type"] = typ
    for k, v in extra.items():
        st.session_state["pre_" + k] = v


# --- HTML util ----------------------------------------------------------------
class Raw(str):
    """Penanda: string ini sudah HTML aman dan tidak di-escape lagi."""


def esc(x):
    return html_lib.escape("" if x is None else str(x), quote=True)


def cell(x):
    return x if isinstance(x, Raw) else esc(x)


def pill(txt, cls="p-mute"):
    return Raw(f'<span class="pill {cls}">{esc(txt)}</span>')


def html_table(headers, rows, num=(), maxh=None, empty="Tidak ada data."):
    """Tabel bergaya artifact. headers: list teks; rows: list of list (str atau Raw); num: indeks kolom angka."""
    if not rows:
        return f'<div class="empty">{esc(empty)}</div>'
    th = "".join(f'<th class="{"num" if i in num else ""}">{esc(h)}</th>' for i, h in enumerate(headers))
    body = "".join("<tr>" + "".join(f'<td class="{"num" if i in num else ""}">{cell(c)}</td>' for i, c in enumerate(r)) + "</tr>" for r in rows)
    st_ = f' style="max-height:{maxh}px"' if maxh else ""
    return f'<div class="tbl-wrap"{st_}><table class="t"><thead><tr>{th}</tr></thead><tbody>{body}</tbody></table></div>'


def show_html(h):
    st.markdown(h, unsafe_allow_html=True)


def panel_head(title, sub=None):
    show_html(f'<div class="panel-head"><h2>{esc(title)}</h2>' + (f'<p class="sub">{esc(sub)}</p>' if sub else "") + "</div>")


def panel(key=None):
    return st.container(border=True, key=key)


def kpi_html(label, value, desc="", cls="", vcls="", extra_style=""):
    return (f'<div class="kpi {cls}"><span class="l">{esc(label)}</span><span class="n {vcls}" style="{extra_style}">{esc(value)}</span>'
            f'<span class="d">{esc(desc)}</span></div>')


def kpis_html(cards, k7=False):
    return f'<div class="kpis{" k7" if k7 else ""}">' + "".join(cards) + "</div>"


def mini_maint(label, need):
    show_html(f"<div class='mini'>🛠️ <b>{esc(label)}</b>: under maintenance. <span>Butuh {esc(need)}.</span></div>")


def maint_card(title, needs, meanwhile=None):
    """Halaman 'under maintenance' untuk fitur yang butuh data di luar Excel MPP."""
    st.subheader(title)
    li = "".join(f"<li>{esc(x)}</li>" for x in needs)
    alt = ""
    if meanwhile:
        alt = "<div class='md'><b>Sementara bisa dipakai:</b></div><ul>" + "".join(f"<li>{esc(x)}</li>" for x in meanwhile) + "</ul>"
    show_html(f"<div class='maint'><div class='mi'>🛠️</div><div><div class='mt'>Halaman ini sedang dalam perbaikan (under maintenance)</div>"
              f"<div class='md'>Fitur ini membutuhkan data tambahan di luar file Excel MPP:</div><ul>{li}</ul>{alt}</div></div>")


def subnav(key, items, default):
    """Sub-navigasi seperti artifact. items: [(kode, label, jumlah|None)]. Mengembalikan kode terpilih."""
    labels = {k: l + (f"  {fmt(n)}" if n is not None else "") for k, l, n in items}
    cur = st.session_state.get(key)
    if cur not in labels:
        st.session_state[key] = default
    with st.container(key="subnav_" + key.replace(" ", "_")):
        sel = st.segmented_control(" ", list(labels), format_func=lambda k: labels[k], key=key, label_visibility="collapsed", selection_mode="single")
    return sel or default


def month_sync(label, key, months, M_month, mlabel):
    """Pilihan bulan yang menyinkronkan st.session_state['month'] di semua halaman."""
    st.session_state[key] = st.session_state.get("month", M_month)

    def _sync(k=key):
        st.session_state["month"] = st.session_state[k]
    return st.selectbox(label, months, key=key, on_change=_sync, format_func=lambda m: "Nov–Des 2026 (saat ini)" if m == months[0] and m == "2026-12" else mlabel(m))


# --- SVG ---------------------------------------------------------------------
def nice_ticks(a, b, n):
    span = b - a
    step0 = span / n if span else 1
    p = 10 ** math.floor(math.log10(step0 or 1))
    step = next((x * p for x in (1, 2, 2.5, 5, 10) if x * p >= step0), p * 10)
    t, v = [], math.ceil(a / step) * step
    while v <= b + 1e-9:
        t.append(round(v))
        v += step
    return t


def tl_svg(f, mark=None):
    """Garis waktu mini per baris register (150px)."""
    n, w = len(f), 150 / len(f)
    s = "".join(f'<rect x="{i * w:.2f}" y="2" width="{w + .15:.2f}" height="8" fill="var(--accent)"/>' for i, ch in enumerate(f) if ch == "1")
    if mark is not None:
        s += f'<rect x="{mark * w:.2f}" y="0" width="1.2" height="12" fill="var(--fg)"/>'
    return Raw(f'<svg viewBox="0 0 150 12" preserveAspectRatio="none" style="width:150px;height:12px;display:block"><rect x="0" y="5" width="150" height="2" fill="var(--line)"/>{s}</svg>')


def bar_svg(f, v, c):
    if not c:
        return Raw("")
    o = c - f - v
    return Raw(f'<svg viewBox="0 0 100 8" preserveAspectRatio="none" style="width:100%;height:8px;display:block"><rect x="0" y="0" width="{f / c * 100}" height="8" fill="var(--ok)"/>'
               f'<rect x="{f / c * 100}" y="0" width="{v / c * 100}" height="8" fill="var(--warn)"/><rect x="{(f + v) / c * 100}" y="0" width="{o / c * 100}" height="8" fill="var(--line)"/></svg>')


def bridge_svg(M, base_n, cur_n, G):
    """Jembatan headcount: Baseline -> perubahan per jenis -> Saat ini -> Additional -> Proyeksi (port dari artifact)."""
    steps = [{"l": "Baseline", "v": base_n, "t": "total"}]
    for k in BRIDGE_ORDER:
        steps.append({"l": k, "v": M.bridge.get(k, 0), "t": "d"})
    steps.append({"l": "Saat ini", "v": cur_n, "t": "total"})
    has_gap = bool(G["all"])
    if has_gap:
        for lab, key, tip in [("OB", "ob", "Onboarded di luar 783"), ("CJ", "cj", "Confirmed Join"), ("TBC", "tbc", "To Be Confirmed"), ("NRR", "nrr", "New Role Request")]:
            steps.append({"l": "Additional|" + lab, "v": G["n"][key], "t": "p", "tip": tip})
        steps.append({"l": "Proyeksi", "v": cur_n + len(G["all"]), "t": "ptotal"})
    W, H, pl, pr, pt, pb = (760 if has_gap else 620), 270, 44, 10, 18, 54
    run, hi = 0, -1e18
    bars = []
    for s_ in steps:
        if s_["t"] in ("total", "ptotal"):
            a, b = 0, s_["v"]
            run = s_["v"]
        else:
            a, b = run, run + s_["v"]
            run = b
        hi = max(hi, a, b)
        bars.append({**s_, "a": a, "b": b})
    span = max(1, hi - 0)
    mids = [min(b["a"], b["b"]) for b in bars if b["t"] in ("d", "p")] + [base_n, cur_n]
    mn = max(0, math.floor((min(mids) - span * 0.06) / 10) * 10)
    if all(b["t"] in ("total", "ptotal") or b["v"] == 0 for b in bars):
        mn = max(0, math.floor(min(base_n, cur_n) * 0.9 / 10) * 10)
    mx = math.ceil((hi + (hi - mn) * 0.08) / 10) * 10 or 10

    def y(v):
        return pt + (H - pt - pb) * (1 - (v - mn) / (mx - mn))
    bw = (W - pl - pr) / len(bars)
    g = "".join(f'<line x1="{pl}" x2="{W - pr}" y1="{y(t):.1f}" y2="{y(t):.1f}" stroke="var(--line)" stroke-width="1"/>'
                f'<text x="{pl - 6}" y="{y(t) + 4:.1f}" text-anchor="end">{fmt(t)}</text>' for t in nice_ticks(mn, mx, 4))
    for i, b in enumerate(bars):
        x, w = pl + i * bw + bw * 0.18, bw * 0.64
        is_t, is_p = b["t"] in ("total", "ptotal"), b["t"] in ("p", "ptotal")
        top = y(max(b["a"], b["b"]))
        bot = y(mn if is_t else min(b["a"], b["b"]))
        if b["t"] == "total":
            fill = "var(--base-line)" if i == 0 else "var(--accent)"
        elif b["t"] in ("ptotal", "p"):
            fill = "var(--add)"
        else:
            fill = "var(--bad)" if b["v"] > 0 else "var(--ok)" if b["v"] < 0 else "var(--line)"
        h = max(2 if (is_t or b["v"]) else 1, bot - top)
        flat = b["v"] == 0 and not is_t
        extra = ""
        if is_p:
            extra = f' fill-opacity="{0.35 if b["t"] == "p" else 0.75}" stroke="var(--add)" stroke-dasharray="{"3 2" if b["t"] == "p" else "0"}"'
        tip = esc(b.get("tip") or b["l"].replace("|", " ")) + ": " + (fmt(b["v"]) if is_t else sgn(b["v"]))
        g += (f'<rect x="{x:.1f}" y="{(y(b["a"]) - 1) if flat else top:.1f}" width="{w:.1f}" height="{2 if flat else h:.1f}" fill="{fill}"{extra} rx="2"><title>{tip}</title></rect>')
        lbl = fmt(b["v"]) if is_t else (sgn(b["v"]) if b["v"] else "0")
        g += f'<text x="{x + w / 2:.1f}" y="{top - 5:.1f}" text-anchor="middle" style="fill:var(--fg);font-weight:600">{lbl}</text>'
        if "|" in b["l"]:
            lines = b["l"].split("|")
        else:
            wd = b["l"].split(" ")
            k = math.ceil(len(wd) / 2)
            lines = [" ".join(wd[:k]), " ".join(wd[k:])]
        for li, t in enumerate(lines):
            if t:
                g += f'<text x="{x + w / 2:.1f}" y="{H - pb + 16 + li * 14}" text-anchor="middle" style="font-size:10px">{esc(t)}</text>'
        if i < len(bars) - 1:
            yy = y(b["v"] if is_t else b["b"])
            g += f'<line x1="{x + w:.1f}" x2="{pl + (i + 1) * bw + bw * 0.18:.1f}" y1="{yy:.1f}" y2="{yy:.1f}" stroke="var(--muted)" stroke-dasharray="2 2"/>'
    live = any(not e.get("void") for e in M.events)
    note = "" if live else '<p class="sub">Belum ada perubahan tercatat, jadi headcount saat ini masih sama dengan baseline. Batang ungu putus putus adalah Additional di luar 783 yang belum Active.</p>'
    legend = ('<div class="legend" style="margin-top:6px"><span><i style="background:var(--bad)"></i>menambah headcount (tercatat)</span>'
              '<span><i style="background:var(--ok)"></i>mengurangi headcount</span>'
              + ('<span><i style="background:var(--add);opacity:.5"></i>Additional (belum Active)</span>' if has_gap else "") + "</div>")
    return f'<div class="chart"><svg viewBox="0 0 {W} {H}" role="img" aria-label="Jembatan headcount">{g}</svg>{note}{legend}</div>'


def line_svg(M):
    """Headcount per bulan: baseline (putus-putus) vs saat ini, area, penanda bulan pembanding (port dari artifact)."""
    W, H, pl, pr, pt, pb = 560, 260, 44, 14, 14, 30
    bs = [M.count(M.base, m) for m in M.months]
    cs = [M.count(M.cur, m) for m in M.months]
    allv = bs + cs
    lo = math.floor(min(allv) * 0.92 / 50) * 50
    hi = math.ceil(max(allv) * 1.04 / 50) * 50
    n = len(M.months)

    def x(i):
        return pl + (W - pl - pr) * i / max(1, n - 1)

    def y(v):
        return pt + (H - pt - pb) * (1 - (v - lo) / max(1, hi - lo))
    g = "".join(f'<line x1="{pl}" x2="{W - pr}" y1="{y(t):.1f}" y2="{y(t):.1f}" stroke="var(--line)"/><text x="{pl - 6}" y="{y(t) + 4:.1f}" text-anchor="end">{fmt(t)}</text>'
                for t in nice_ticks(lo, hi, 4))
    for i, m in enumerate(M.months):
        if m.endswith("-01"):
            g += (f'<text x="{x(i):.1f}" y="{H - 10}" text-anchor="middle">{m[:4]}</text>'
                  f'<line x1="{x(i):.1f}" x2="{x(i):.1f}" y1="{H - pb}" y2="{H - pb + 4}" stroke="var(--line)"/>')

    def path(arr):
        return " ".join(("L" if i else "M") + f"{x(i):.1f} {y(v):.1f}" for i, v in enumerate(arr))
    g += f'<path d="{path(cs)} L{x(n - 1):.1f} {H - pb} L{x(0):.1f} {H - pb} Z" fill="var(--accent)" opacity=".10"/>'
    g += f'<path d="{path(bs)}" fill="none" stroke="var(--base-line)" stroke-width="1.6" stroke-dasharray="4 3"/>'
    g += f'<path d="{path(cs)}" fill="none" stroke="var(--accent)" stroke-width="2.2"/>'
    si = max(0, M.mi(M.month))
    g += f'<line x1="{x(si):.1f}" x2="{x(si):.1f}" y1="{pt}" y2="{H - pb}" stroke="var(--muted)" stroke-dasharray="2 3"/>'
    g += (f'<circle cx="{x(si):.1f}" cy="{y(cs[si]):.1f}" r="4" fill="var(--accent)"/>'
          f'<text x="{x(si) + 6:.1f}" y="{y(cs[si]) - 8:.1f}" style="fill:var(--fg);font-weight:600">{fmt(cs[si])}</text>')
    li = n - 1
    g += (f'<circle cx="{x(li):.1f}" cy="{y(cs[li]):.1f}" r="3.5" fill="var(--accent)"/>'
          f'<text x="{x(li) - 4:.1f}" y="{y(cs[li]) - 8:.1f}" text-anchor="end">{fmt(cs[li])}</text>')
    return f'<div class="chart"><svg viewBox="0 0 {W} {H}" role="img" aria-label="Headcount per bulan">{g}</svg></div>'


# ============================================================================
# 5. HALAMAN
# ============================================================================
SC_LABEL = {"F": "Filled (F)", "V": "Vacant (V)", "O": "Filled (status lain)", "M": "OB · Onboarded di luar 783",
            "J": "CJ · Confirmed Join", "B": "TBC · To Be Confirmed", "R": "NRR · New Role Request"}
SC_SHORT = {"F": "Filled", "V": "Vacant", "O": "Filled (lain)", "M": "OB", "J": "CJ", "B": "TBC", "R": "NRR"}
SC_SHORT2 = {"F": "F", "V": "V", "M": "OB", "J": "CJ", "B": "TBC", "R": "NRR"}
STATUS_PILL = {"pinjam": ("Filled (pinjam)", "p-warn"), "terisi": ("Terisi", "p-ok"), "vacant": ("Vacant", "p-warn"),
               "outsource": ("Outsource", "p-info"), "nonaktif": ("Non aktif", "p-mute"), "kosong": ("Tanpa ID", "p-bad")}


def scope_set():
    """Cakupan analisis sebagai string kode, mis. 'FOV'. Default Active (F + V)."""
    sel = st.session_state.get("scope_sel")
    if sel is None:
        return "FOV"
    s_ = "".join(c for c in "FOVJMBR" if c in "".join(sel))
    return s_ or "FOV"


def set_scope(kind):
    st.session_state["scope_sel"] = ["FO", "V"] if kind == "active" else ["FO", "V", "J", "M", "B", "R"]


def gap_table_html(M, G, maxh=420):
    rows = []
    for it in G["all"]:
        if it["kind"] == "xls":
            cd = CODES[it["code"]]
            jenis = f"{cd[0]} · {cd[2]}" + (f" ({'Non Staff' if it.get('lvl') == 'Non Staff' else 'Staff'})" if it["code"] == "M" else "")
            stt = f'<span class="pill p-add">kode {esc(cd[0])} di MPP</span>' + (f' <span class="pill p-warn">pakai MPP pinjaman {esc(it["loan"]["e"]["mpp"])}</span>' if it.get("loan") else "")
            rows.append([pill(jenis, "p-add"), Raw(f'<b>{esc(it["pos"])}</b>'), it["label"] or Raw('<span class="muted">–</span>'), Raw(f'<span class="muted">{esc(it["dir"])}</span>'),
                         Raw(f'<span class="mono">{esc(it["k"])}</span>'), Raw(stt)])
        elif it["kind"] == "loan":
            rows.append([pill("Additional (pakai MPP pinjaman)", "p-add"), Raw(f'<b>{esc(it["pos"])}</b>'), it["label"], Raw(f'<span class="muted">{esc(it["dir"])}</span>'),
                         Raw(f'<span class="mono">{esc(it["k"] or "NRR")}</span>'), pill(f'duduk di MPP {it["host"]}', "p-warn")])
        else:
            k, _ = M.str_row(it)
            st_ = M.str_status(it)
            rows.append([pill("CJ · Confirmed Join (dari struktur)" if it["kind"] == "cj" else "TBC · To Be Confirmed (dari struktur)", "p-add" if it["kind"] == "cj" else "p-warn"),
                         Raw(f'<b>{esc(it["pos"])}</b>'), it.get("label") if it["kind"] == "cj" else Raw('<span class="muted">–</span>'),
                         Raw(f'<span class="muted">{esc(it["dir"])}</span>'), Raw(f'<span class="mono">{esc(k or "belum ada")}</span>'), pill(st_[0], "p-info")])
    return html_table(["Jenis", "Posisi", "Orang", "Direktorat", "MPP Id", "Status"], rows, maxh=maxh, empty="Tidak ada Additional di bulan ini.")


def add_table_html(M):
    rows = []
    for r in [r for r in M.cur if M.is_add(r)]:
        ev = [e for e in r.ev if not e.get("void") and e["type"] in ("baru", "unfreeze", "perpanjang")]
        e = ev[-1] if ev else {}
        a, b = r.f.find("1", M.mi(M.ref)), r.f.rfind("1")
        rows.append([Raw(f'<span class="mono">{esc(r.key)}</span>'), Raw(f'<b>{esc(M.g(r, "Position"))}</b>'), Raw(f'<span class="muted">{esc(M.g(r, "Directorate"))}</span>'),
                     TYPE_CAT.get(e.get("type"), ""), "–" if a < 0 else f"{M.mshort(M.months[a])} s.d. {M.mshort(M.months[b])}",
                     Raw(esc(e.get("reason") or "") + (f'<div class="muted" style="font-size:12px">{esc(e["ref"])}</div>' if e.get("ref") else ""))])
    return html_table(["MPP Id", "Posisi", "Direktorat", "Jenis", "Dihitung", "Alasan dan dasar"], rows,
                      empty="Belum ada Additional yang Active. Saat Additional disetujui atau posisi freeze dihidupkan lagi, posisinya muncul di sini dengan alasan dan dasar persetujuannya.")


def det_xlsx(L):
    df = pd.DataFrame([{"Jenis": SC_LABEL[x["c"]], "MPP Id": x["key"], "Posisi": x["pos"], "Nama": x["name"], "MDA ID": x["id"], "Direktorat": x["dir"],
                        "Level": x["lvl"], "Catatan": x["note"]} for x in L])
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Detail", index=False)
    return b.getvalue()


def page_ringkasan(M):
    m, bi = M.month, M.mi(M.month)
    base_n, cur_n = M.count(M.base, m), M.count(M.cur, m)
    fill = vac = add = 0
    for r in M.cur:
        if r.f[bi] != "1":
            continue
        s_ = M.status_of(r)
        fill += s_ == "terisi"
        vac += s_ == "vacant"
        add += M.is_add(r)
    live = sum(1 for e in M.events if not e.get("void"))
    diff = cur_n - base_n
    G = M.gap_items()
    SI = M.scope_items()
    sc = scope_set()

    with panel():
        h1, h2 = st.columns([4, 1.3])
        with h1:
            panel_head("Posisi headcount terhadap angka yang disepakati",
                       f"Headcount Active adalah jumlah angka 1 di MPP: posisi yang aktif dan digaji pada bulan itu. Selain angka 1, statusnya Non Active. "
                       f"Baseline = jumlah angka 1 pada {M.mlabel(M.ref)} ({fmt(M.count(M.base, M.ref))} posisi). Additional adalah role di luar baseline: "
                       f"Onboarded (OB), Confirmed Join (CJ), To Be Confirmed (TBC), dan New Role Request (NRR).")
        with h2:
            month_sync("Bulan pembanding", "mSel_sum", M.months, M.month, M.mlabel)
        n_f = sum(1 for x in SI if x["c"] in "FO")
        n_v = sum(1 for x in SI if x["c"] == "V")
        opts = {"FO": f"Filled (F) ({fmt(n_f)})", "V": f"Vacant (V) ({fmt(n_v)})", "J": f"Confirmed Join (CJ) ({G['n']['cj']})", "M": f"Onboarded (OB) ({G['n']['ob']})",
                "B": f"To Be Confirmed (TBC) ({G['n']['tbc']})", "R": f"New Role Request (NRR) ({G['n']['nrr']})"}
        if "scope_sel" not in st.session_state:
            st.session_state["scope_sel"] = ["FO", "V"]
        c1, c2, c3 = st.columns([6, 1.3, 1.3])
        with c1:
            st.pills("Cakupan analisis", list(opts), selection_mode="multi", format_func=lambda k: opts[k], key="scope_sel")
        c2.button("Hanya Active (F + V)", on_click=set_scope, args=("active",), key="sc_act")
        c3.button("Gabung semua", on_click=set_scope, args=("all",), key="sc_all")
        sc = scope_set()
        det = st.session_state.get("det")  # (cats, dir, lvl, title)

        def on(cats):
            return " on" if det and det[0] == cats and not det[1] and not det[2] else ""
        if sc != "FOV":
            L = [x for x in SI if x["c"] in sc]
            n = {}
            for x in L:
                n[x["c"]] = n.get(x["c"], 0) + 1
            tot = len(L)
            d_ = tot - base_n
            cards = [kpi_html("Total cakupan", fmt(tot), " + ".join(SC_SHORT2[c] for c in sc if c != "O"), "lead" + on(sc)),
                     kpi_html("Selisih vs baseline", sgn(d_), f"baseline {M.mlabel(m)}: {fmt(base_n)}", vcls="neg" if d_ > 0 else "pos" if d_ < 0 else "")]
            det_opts = [(sc, "Total cakupan")]
            if "F" in sc or "O" in sc:
                cards.append(kpi_html("Filled (F)", fmt(n.get("F", 0) + n.get("O", 0)), "Active dan ada orangnya", on("FO")))
                det_opts.append(("FO", "Filled (F)"))
            if "V" in sc:
                cards.append(kpi_html("Vacant (V)", fmt(n.get("V", 0)), "Active, belum ada orangnya", on("V")))
                det_opts.append(("V", "Vacant (V)"))
            lab = {"J": "Confirmed Join (CJ)", "M": "Onboarded (OB)", "B": "To Be Confirmed (TBC)", "R": "New Role Request (NRR)"}
            dsc = {"M": "sudah onboard, di luar 783", "J": "akan join, one month notice", "B": "sourcing, belum offering", "R": "belum ada di STO / MPP Id"}
            for c in "JMBR":
                if c in sc:
                    cards.append(kpi_html(lab[c], fmt(n.get(c, 0)), dsc[c], on(c), vcls="addc"))
                    det_opts.append((c, lab[c]))
            show_html(kpis_html(cards, k7=True))
        else:
            n_loan = len(M.loans()["act"])
            cards = [kpi_html("Baseline disepakati", fmt(M.count(M.base, M.ref)), f"{M.mlabel(M.ref)} · baseline {M.mlabel(m)}: {fmt(base_n)}"),
                     kpi_html("Headcount Active", fmt(cur_n), f"setelah {fmt(live)} perubahan · proyeksi {fmt(cur_n + len(G['all']))}", "lead" + on("FVO")),
                     kpi_html("Selisih", sgn(diff), "vs baseline", vcls="neg" if diff > 0 else "pos" if diff < 0 else ""),
                     kpi_html("Filled (F)", fmt(fill), "Active dan ada orangnya" + (f" · {n_loan} pinjam" if n_loan else ""), on("FO")),
                     kpi_html("Vacant (V)", fmt(vac), f"{round(vac / cur_n * 100) if cur_n else 0}% dari headcount", on("V")),
                     kpi_html("Additional di luar baseline", ("+" + fmt(len(G["all"]))) if G["all"] else "0",
                              f"{G['n']['ob']} OB · {G['n']['cj']} CJ · {G['n']['tbc']} TBC · {G['n']['nrr']} NRR" + (f" · {G['n']['loan']} pakai MPP pinjaman" if G["n"]["loan"] else "")
                              + (f" · {fmt(add)} sudah Active" if add else ""), on("MJBR"), vcls="addc")]
            det_opts = [("FVO", "Headcount Active"), ("FO", "Filled (F)"), ("V", "Vacant (V)"), ("MJBR", "Additional di luar baseline")]
            show_html(kpis_html(cards))
        dmap = {c: t for c, t in det_opts}
        pick = st.segmented_control("Lihat daftar posisi ›", list(dmap), format_func=lambda c: dmap[c], key="det_pick", selection_mode="single")
        if pick and (not det or det[0] != pick or det[1] or det[2]):
            st.session_state["det"] = (pick, "", "", dmap[pick])
        elif not pick and det and not det[1] and not det[2] and det[0] in dmap:
            st.session_state["det"] = None
        det = st.session_state.get("det")

    if det:
        cats, ddir, dlvl, dtitle = det
        with panel():
            f1, f2, f3 = st.columns([2, 2, 1])
            cand = [x for x in SI if x["c"] in cats]
            ddir = f1.selectbox("Direktorat", ["(semua)"] + sorted({x["dir"] for x in cand}), index=(["(semua)"] + sorted({x["dir"] for x in cand})).index(ddir) if ddir in {x["dir"] for x in cand} else 0, key="det_dir")
            lv_opts = ["(semua)"] + [l for l in M.all_levels() if any(x["lvl"] == l for x in cand)]
            dlvl = f2.selectbox("Level", lv_opts, index=lv_opts.index(dlvl) if dlvl in lv_opts else 0, key="det_lvl")
            if f3.button("Tutup", key="det_close"):
                st.session_state["det"] = None
                st.session_state["det_pick"] = None
                st.rerun()
            L = [x for x in cand if (ddir == "(semua)" or x["dir"] == ddir) and (dlvl == "(semua)" or x["lvl"] == dlvl)]
            cnt = {}
            for x in L:
                cnt[x["c"]] = cnt.get(x["c"], 0) + 1
            panel_head(f"Detail: {dtitle or 'Pilihan'}" + (f" · {ddir}" if ddir != "(semua)" else "") + (f" · {dlvl}" if dlvl != "(semua)" else "") + f" ({fmt(len(L))})",
                       f"{M.mlabel(m)} · " + (" · ".join(f"{SC_SHORT[c]} {n}" for c, n in cnt.items()) or "tidak ada data") + ".")
            cls = {"F": "p-ok", "V": "p-warn", "O": "p-mute"}
            rows = [[pill(SC_SHORT[x["c"]], cls.get(x["c"], "p-add")), Raw(f'<span class="mono">{esc(x["key"]) or "<span class=muted>belum ada</span>"}</span>'), Raw(f'<b>{esc(x["pos"])}</b>'),
                     Raw(esc(x["name"] or "–") + (f'<div class="mono muted">{esc(x["id"])}</div>' if x["id"] else "")), Raw(f'<span class="muted">{esc(x["dir"])}</span>'), x["lvl"],
                     Raw(f'<span class="muted" style="font-size:12px">{esc(x["note"])}</span>')] for x in L]
            show_html(html_table(["Jenis", "MPP Id", "Posisi", "Orang", "Direktorat", "Level", "Catatan"], rows, maxh=460, empty="Tidak ada data untuk pilihan ini."))
            if L:
                st.download_button("Unduh daftar ini", det_xlsx(L), f"Detail {dtitle} {M.month}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="det_dl")

    ramp_n = sum(1 for r in M.cur if re.search(r"[ASOCLT]", r.f))
    tab = subnav("sum_tab", [("lvl", "Level dan direktorat", None), ("jan", f"Transisi {M.mlabel(M.months[1], False) if len(M.months) > 1 else ''}", None),
                             ("add", "Additional", len(G["all"])), ("ramp", "Ramp down dan jadwal", ramp_n), ("tren", "Tren dan jembatan", None)], "lvl")
    if tab == "lvl":
        level_section(M, SI, sc)
        with panel():
            if M.str:
                panel_head("Ringkasan struktur organisasi", f"Sumber: {M.str['source']}.")
                show_html(str_strip_html(M))
            else:
                mini_maint("Ringkasan struktur organisasi (To be confirmed, Confirmed Join, orang dengan MPP Non Active)", "file draw.io (unggah di halaman awal atau Pengaturan)")
        with panel():
            panel_head(f"Per direktorat, {M.mlabel(m)}", "Direktorat dengan baseline, headcount saat ini, Additional, serta komposisi terisi dan vacant.")
            show_html(dir_table(M, SI, m))
    elif tab == "jan":
        trans_section(M)
    elif tab == "add":
        with panel():
            panel_head(f"Additional di luar baseline ({len(G['all'])})",
                       "OB: sudah onboard tetapi angka 1-nya terhapus di baseline. CJ: sudah direkrut, dalam masa one month notice. TBC: sudah sourcing, belum offering. "
                       "NRR: belum ada di STO dan belum punya MPP Id. Semuanya belum punya angka 1, jadi belum masuk anggaran gaji.")
            if not M.str:
                mini_maint("Additional dari struktur organisasi", "file draw.io. Daftar di bawah memuat kode CJ, TBC, OB, NRR dari Excel.")
            show_html(gap_table_html(M, G))
        with panel():
            panel_head(f"Additional yang sudah Active ({add})",
                       f"Additional yang sudah disetujui dan diberi angka 1, sehingga dihitung dan digaji di luar baseline. Kelompok baseline dikunci dari {M.mlabel(M.ref)}.")
            show_html(add_table_html(M))
    elif tab == "ramp":
        ramp_section(M)
        with panel():
            panel_head("Jadwal perubahan headcount yang sudah direncanakan")
            show_html(schedule_table(M))
    else:
        c1, c2 = st.columns([1.4, 1], gap="medium")
        with c1:
            with panel():
                panel_head(f"Jembatan {fmt(base_n)} ke {fmt(cur_n)}" + (f" dan proyeksi {fmt(cur_n + len(G['all']))}" if G["all"] else ""),
                           f"Kontribusi tiap jenis perubahan terhadap headcount {M.mlabel(m)}, ditambah Additional yang belum Active.")
                show_html(bridge_svg(M, base_n, cur_n, G))
        with c2:
            with panel():
                panel_head("Headcount per bulan", f"{M.mlabel(M.months[0], False)} sampai {M.mlabel(M.months[-1], False)}.")
                show_html('<div class="legend"><span><i style="background:var(--base-line)"></i>Baseline</span><span><i style="background:var(--accent)"></i>Saat ini</span></div>')
                show_html(line_svg(M))


def level_section(M, SI, sc):
    met_opts = {"scope": "Sesuai cakupan analisis", "active": "Active (F + V)", "fill": "Filled (F)", "vac": "Vacant (V)", "add": "Additional (CJ, OB, TBC, NRR)"}
    with panel():
        a, b = st.columns([4, 1.6])
        with b:
            met = st.selectbox("Tampilkan", list(met_opts), format_func=lambda k: met_opts[k], key="lvl_met")
        cats = {"scope": sc, "active": "FOV", "fill": "FO", "vac": "V", "add": "MJBR"}[met]
        agg, tot, T = {}, {}, 0
        for x in SI:
            if x["c"] not in cats:
                continue
            agg.setdefault(x["dir"], {})
            agg[x["dir"]][x["lvl"]] = agg[x["dir"]].get(x["lvl"], 0) + 1
            tot[x["lvl"]] = tot.get(x["lvl"], 0) + 1
            T += 1
        lv = [l for l in LEVELS + [k for k in tot if k not in LEVELS] if tot.get(l)]
        ds = sorted(agg, key=lambda d: -sum(agg[d].values()))
        mx = max([1] + list(tot.values()))
        with a:
            panel_head(f"Per level dan direktorat, {M.mlabel(M.month)}", "Level mengikuti Category 2 di MPP.")
        show_html('<div class="lvgrid">' + "".join(f'<div class="lvcell"><div class="m">{esc(l)}</div><div class="v">{tot[l]}</div><div class="b"><i style="width:{tot[l] / mx * 100:.0f}%"></i></div></div>' for l in lv) + "</div>")
        rows = []
        for d in ds:
            rows.append([d] + [(agg[d].get(l) or Raw('<span class="muted">–</span>')) for l in lv] + [Raw(f"<b>{sum(agg[d].values())}</b>")])
        rows.append([Raw("<b>Total</b>")] + [tot[l] for l in lv] + [Raw(f"<b>{T}</b>")])
        show_html(html_table(["Direktorat"] + lv + ["Total"], rows, num=set(range(1, len(lv) + 2))))


def dir_table(M, SI, m):
    i = M.mi(m)
    agg = {}

    def A(d):
        return agg.setdefault(d, {"b": 0, "c": 0, "f": 0, "v": 0, "a": 0, "g": 0})
    for r in M.base:
        if r.f[i] == "1":
            A(M.g(r, "Directorate") or "(kosong)")["b"] += 1
    for r in M.cur:
        if r.f[i] == "1":
            o = A(M.g(r, "Directorate") or "(kosong)")
            o["c"] += 1
            s_ = M.status_of(r)
            o["f"] += s_ == "terisi"
            o["v"] += s_ == "vacant"
            o["a"] += M.is_add(r)
    for x in SI:
        if x["c"] in "MJBR":
            A(x["dir"])["g"] += 1
    ks = sorted(agg, key=lambda k: -agg[k]["c"])
    tot = {k: sum(agg[d][k] for d in agg) for k in ("b", "c", "f", "v", "a", "g")}

    def tr(k, o, bold=False):
        w = (lambda s: Raw(f"<b>{s}</b>")) if bold else (lambda s: s)
        d_ = o["c"] - o["b"]
        return [w(k), fmt(o["b"]), w(fmt(o["c"])), Raw(f'<span class="{"neg" if d_ > 0 else "pos" if d_ < 0 else ""}">{sgn(d_)}</span>'),
                Raw(f'<span class="addc">{fmt(o["a"]) if o["a"] else "–"}</span>'), Raw(f'<span class="addc">{"+" + fmt(o["g"]) if o["g"] else "–"}</span>'),
                fmt(o["f"]), fmt(o["v"]), bar_svg(o["f"], o["v"], o["c"])]
    rows = [tr(k, agg[k]) for k in ks] + [tr("Total", tot, True)]
    return html_table(["Direktorat", "Baseline", "Saat ini", "Selisih", "Additional Active", "Additional", "Terisi", "Vacant", "Komposisi"], rows, num=set(range(1, 8)))


def stat_box(M, m):
    i = M.mi(m)
    c, fill, vac = {}, 0, 0
    for r in M.cur:
        x = r.f[i]
        c[x] = c.get(x, 0) + 1
        if x == "1":
            s_ = M.status_of(r)
            fill += s_ == "terisi"
            vac += s_ == "vacant"
    g = lambda k: c.get(k, 0)
    return {"active": g("1"), "fill": fill, "vac": vac, "ob": g("M"), "cj": g("J"), "tbc": g("B"), "nrr": g("R"), "ramp": sum(g(k) for k in "LASCOT")}


def dest_kind(d):
    d = d or ""
    if re.search(r"labou?r|\bLS\b", d, re.I):
        return "Labour Supply"
    if re.search("outsource", d, re.I):
        return "Outsource"
    return "Berakhir"


def trans_section(M):
    if len(M.months) < 2:
        st.info("Butuh minimal dua bulan di data untuk membandingkan transisi.")
        return
    a, b = M.months[0], M.months[1]
    ia, ib = M.mi(a), M.mi(b)
    A, B = stat_box(M, a), stat_box(M, b)
    out, inn = {}, {}
    for r in M.cur:
        x, y = r.f[ia], r.f[ib]
        if x == y:
            continue
        if x == "1" and y != "1":
            pl = M.plan_of(r)
            d = CODES[y][1] if y in CODES else ("Pindah ke MPP fase operasi" if pl["dest"].startswith("Pindah ke MPP") else dest_kind(pl["dest"]))
            out.setdefault(d, []).append(r)
        if y == "1" and x != "1":
            pid = M.g(r, "Incumbent ID")
            frm = ("Pindahan dari baris fase proyek" if re.match(r"^[A-Z]{3}\d{3,}", pid) and any(o is not r and M.g(o, "Incumbent ID") == pid and o.f[ia] == "1" for o in M.cur)
                   else "Posisi baru fase operasi (vacant)" if M.status_of(r) == "vacant" else "Posisi baru fase operasi (terisi)")
            inn.setdefault(frm, []).append(r)

    def col(title, X):
        return (f'<div class="statcol"><div class="l">{esc(title)}</div><div class="big">{fmt(X["active"])} <span>Active</span></div>'
                f'<div style="font-size:13px">{fmt(X["fill"])} terisi · {fmt(X["vac"])} vacant</div>'
                f'<div style="font-size:13px;margin-top:6px">Non Active: <b>{X["ob"]}</b> OB · <b>{X["cj"]}</b> CJ · <b>{X["ramp"]}</b> ramp down</div></div>')

    def lst(o, sign):
        h = ""
        for k, L in sorted(o.items(), key=lambda kv: -len(kv[1])):
            rows = "".join(f'<tr><td class="mono">{esc(r.key)}</td><td>{esc(M.g(r, "Position"))}</td><td>{esc(M.g(r, "Incumbent Name"))}</td><td class="muted">{esc(M.g(r, "Directorate"))}</td></tr>' for r in L)
            h += (f'<details class="dq"><summary><span class="c" style="font-size:16px">{sign}{len(L)}</span><span class="t"><b>{esc(k)}</b></span></summary>'
                  f'<div class="body"><div class="tbl-wrap" style="max-height:300px"><table class="t"><tbody>{rows}</tbody></table></div></div></details>')
        return h
    ta = "Nov–Des 2026 (saat ini)" if a == "2026-12" else M.mlabel(a)
    with panel():
        panel_head(f"Saat ini dan {M.mlabel(b, False)}", f"November 2026 mengikuti {M.mlabel(a, False)}. {M.mlabel(b, False)} adalah awal struktur fase operasi, jadi banyak baris fase proyek berakhir dan baris fase operasi mulai Active.")
        show_html(f'<div class="grid2 eq">{col(ta, A)}{col(M.mlabel(b, False), B)}</div>')
        no, ni = sum(len(v) for v in out.values()), sum(len(v) for v in inn.values())
        show_html(f'<div class="grid2 eq" style="margin-top:12px"><div><h3>Berhenti Active di {esc(M.mlabel(b, False))} ({no})</h3>{lst(out, "−")}</div>'
                  f'<div><h3>Mulai Active di {esc(M.mlabel(b, False))} ({ni})</h3>{lst(inn, "+")}</div></div>')


def ramp_section(M):
    rows, tot = [], 0
    for k in "ASOCLT":
        L = [r for r in M.cur if k in r.f]
        if not L:
            continue
        starts, bydir = {}, {}
        for r in L:
            mm = M.months[r.f.index(k)]
            starts[mm] = starts.get(mm, 0) + 1
            d = M.g(r, "Directorate")
            bydir[d] = bydir.get(d, 0) + 1
        tot += len(L)
        extra = ""
        if k == "L":
            es = {}
            for r in L:
                e = M.g(r, "Employment Status") or "–"
                es[e] = es.get(e, 0) + 1
            extra = (f'<div class="muted" style="font-size:12px">{" · ".join(f"{esc(a)} {b}" for a, b in es.items())}'
                     + ('<span style="color:var(--warn)"> · permanen berkonsekuensi pesangon</span>' if es.get("Permanent") else "") + "</div>")
        rows.append([Raw(f'<span class="dot seg-{k}" style="display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:6px"></span><b>{esc(CODES[k][1])}</b>{extra}'),
                     Raw(f"<b>{len(L)}</b>"), ", ".join(f"{M.mlabel(a)} ({b})" for a, b in sorted(starts.items())),
                     Raw('<span class="muted">' + ", ".join(f"{esc(a)} ({b})" for a, b in sorted(bydir.items(), key=lambda kv: -kv[1])[:3]) + "</span>")])
    with panel():
        panel_head(f"Ramp down strategy: {tot} posisi",
                   "Posisi yang berubah dari Active menjadi Non Active lewat Move to Aden, Move to Labour Supply, Move to Outsource, Curve Out, Project Completed, atau Alih Teknologi, menurut kode di MPP.")
        show_html(html_table(["Strategi", "Posisi", "Mulai berlaku", "Direktorat terbanyak"], rows, num={1}, empty="Tidak ada kode ramp down di data."))


def schedule_table(M):
    rows = []
    for i in range(1, len(M.months)):
        up = dn = 0
        why = {}
        for r in M.cur:
            p_, q_ = r.f[i - 1] == "1", r.f[i] == "1"
            if p_ == q_:
                continue
            if q_:
                up += 1
            else:
                dn += 1
                d = M.g(r, "Directorate")
                why[d] = why.get(d, 0) + 1
        if up or dn:
            rows.append([M.mlabel(M.months[i]), ("+" + fmt(up)) if up else "–", ("−" + fmt(dn)) if dn else "–", Raw(f"<b>{fmt(M.count(M.cur, M.months[i]))}</b>"),
                         Raw('<span class="muted">' + ", ".join(f"{esc(k)} ({v})" for k, v in sorted(why.items(), key=lambda kv: -kv[1])[:3]) + "</span>")])
    h = html_table(["Bulan", "Masuk", "Keluar", "Headcount", "Keluar terbanyak dari"], rows, num={1, 2, 3}, empty="Tidak ada perubahan bulanan.")
    return h + '<p class="sub">Catatan: lonjakan masuk dan keluar di awal fase operasi sebagian besar adalah pemindahan karyawan dari baris fase proyek ke baris fase operasi (MPP Id lama ditutup, MPP Id baru dibuka).</p>'


def reg_filtered(M):
    ss = st.session_state
    q = (ss.get("reg_q") or "").strip().lower()
    dr, stt, act, kat = ss.get("reg_dir", "(semua)"), ss.get("reg_st", "(semua)"), ss.get("reg_act", "(semua)"), ss.get("reg_kat", "aktif")
    ai = M.mi(M.month)
    loan_keys = {x["e"]["mpp"] for x in M.loans()["act"]}
    out = []
    for r in M.cur:
        if dr != "(semua)" and M.g(r, "Directorate") != dr:
            continue
        sst = "pinjam" if r.key in loan_keys else M.status_of(r)
        if stt != "(semua)" and sst != stt:
            continue
        if act == "aktif" and r.f[ai] != "1":
            continue
        if act == "tidak" and r.f[ai] == "1":
            continue
        if act == "berubah" and not [e for e in r.ev if not e.get("void")]:
            continue
        if kat == "aktif" and not M.relevant(r):
            continue
        if kat == "783" and r.key not in M.in_base:
            continue
        if kat == "add" and not (M.is_add(r) or M.has_extra(r)):
            continue
        if kat == "nonaktif" and M.relevant(r):
            continue
        if q:
            hay = " ".join(M.g(r, x) for x in ["Position", "Incumbent ID", "Incumbent Name", "Directorate", "Division", "Department", "Section", "Category 2", "Grade",
                                                "Last Status", "OD Remarks", "Employment Status"]) + " " + r.key
            if q not in hay.lower():
                continue
        out.append(r)
    return out


def kat_pill(M, r):
    if r.key in M.in_base:
        return ""
    if M.is_add(r):
        return " " + pill("Additional Active", "p-add")
    if M.has_extra(r):
        return " " + pill("Additional " + CODES[M.extra_code(r)][0], "p-add")
    return " " + pill("di luar baseline", "p-mute")


def page_register(M, by):
    ss = st.session_state
    ai = M.mi(M.month)
    with panel():
        h1, h2 = st.columns([5, 1.2], vertical_alignment="top")
        with h1:
            panel_head("Register MPP", "Satu baris per MPP Id. MPP Id tidak pernah dihapus atau dipakai ulang, supaya urutan baris yang terhubung ke gaji tetap aman. Pilih baris untuk melihat riwayat dan mencatat perubahan.")
        with h2:
            st.button("New Role Request", type="primary", on_click=goto, args=("Update MPP",), kwargs={"newrole": True}, key="reg_nrr")
        f = st.columns([2.2, 1.8, 1.3, 1.7, 1.5, 1.4])
        f[0].text_input("Cari", key="reg_q", placeholder="MPP Id, posisi, nama, ID karyawan")
        f[1].selectbox("Direktorat", ["(semua)"] + M.dirs(), key="reg_dir")
        f[2].selectbox("Status", ["(semua)"] + list(STATUS_PILL), key="reg_st", format_func=lambda k: "Semua" if k == "(semua)" else STATUS_PILL[k][0])
        f[3].selectbox(f"Status di {M.mlabel(M.month)}", ["(semua)", "aktif", "tidak", "berubah"], key="reg_act",
                       format_func=lambda k: {"(semua)": "Semua baris", "aktif": "Active", "tidak": "Non Active", "berubah": "Punya perubahan"}[k])
        f[4].selectbox("Kategori", ["aktif", "783", "add", "nonaktif", "semua"], key="reg_kat",
                       format_func=lambda k: {"aktif": "Baseline + Additional", "783": "Termasuk baseline", "add": "Additional", "nonaktif": "Baris tidak aktif (bukan baseline)", "semua": "Semua baris Excel"}[k])
        with f[5]:
            month_sync("Bulan acuan", "mSel_reg", M.months, M.month, M.mlabel)
        rows = reg_filtered(M)
        per = 50
        pages = max(1, math.ceil(len(rows) / per))
        pg = min(ss.get("reg_page", 0), pages - 1)
        ss["reg_page"] = pg
        sl = rows[pg * per: pg * per + per]
        loan_keys = {x["e"]["mpp"] for x in M.loans()["act"]}
        trs = []
        for r in sl:
            sst = "pinjam" if r.key in loan_keys else M.status_of(r)
            sp = STATUS_PILL[sst]
            on = r.f[ai] == "1"
            nev = len([e for e in r.ev if not e.get("void")])
            inc = M.g(r, "Incumbent ID")
            if M.status_of(r) == "terisi":
                who = Raw(esc(M.g(r, "Incumbent Name")) + f'<div class="mono muted">{esc(inc)}</div>')
            else:
                who = Raw(f'<span class="muted">{esc(M.g(r, "Incumbent Name"))}</span>')
            stat = Raw(f'<span class="pill {sp[1]}">{esc(sp[0])}</span>' + ("" if on else (f' <span class="pill p-info">{esc(CODES[r.f[ai]][0])}</span>' if r.f[ai] in CODES else ' <span class="pill p-mute">Non Active</span>')))
            org = M.g(r, "Division") + (f" · {M.g(r, 'Department')}" if M.g(r, "Department") and M.g(r, "Department") != M.g(r, "Division") else "")
            trs.append([Raw(f'<span class="mono">{esc(r.key)}</span>{kat_pill(M, r)}' + (f' <span class="pill p-info" title="perubahan tercatat">{nev}</span>' if nev else "")),
                        Raw(f'<b>{esc(M.g(r, "Position"))}</b>'), Raw(f'<span class="muted">{esc(org)}</span>'), who, stat, Raw(f'<span class="muted">{esc(M.g(r, "Category 2"))}</span>'),
                        tl_svg(r.f, ai)])
        tl_head = f"Active {M.mshort(M.months[0])} sampai {M.mshort(M.months[-1])}"
        show_html(html_table(["MPP Id", "Posisi", "Organisasi", "Karyawan", "Status", "Kategori", tl_head], trs, maxh=620, empty="Tidak ada baris yang cocok dengan filter."))
        p1, p2, p3, p4 = st.columns([5, 1.2, 1.2, 1.2], vertical_alignment="center")
        p1.markdown(f'<span class="sub">{fmt(len(rows))} baris · halaman {pg + 1} / {pages}</span>', unsafe_allow_html=True)
        if p2.button("Sebelumnya", disabled=pg == 0, key="reg_prev"):
            ss["reg_page"] = pg - 1
            st.rerun()
        if p3.button("Berikutnya", disabled=pg >= pages - 1, key="reg_next"):
            ss["reg_page"] = pg + 1
            st.rerun()
        _pre = st.session_state.pop("pre_open", None)
        if _pre and _pre in M.by_key and _pre not in [r.key for r in sl]:
            sl = sl + [M.by_key[_pre]]
        if _pre:
            st.session_state["reg_open"] = _pre
        pick = st.selectbox("Buka detail MPP Id", [""] + [r.key for r in sl], format_func=lambda k: "Pilih baris untuk melihat detail dan mencatat perubahan…" if k == "" else row_label(M, k), key="reg_open")
    if pick:
        reg_detail(M, M.by_key[pick], by)


def reg_detail(M, r, by):
    """Panel detail satu MPP Id (setara drawer di artifact)."""
    with panel():
        panel_head(f"MPP {r.key} · {M.g(r, 'Position')}", f"{M.g(r, 'Directorate')} · {M.g(r, 'Division')} · {M.g(r, 'Department')}")
        inc = M.g(r, "Incumbent ID")
        pl = M.plan_of(r)
        lo = M.loan_of(r.key)
        b = []
        b.append(pill(STATUS_PILL["pinjam" if lo else M.status_of(r)][0], STATUS_PILL["pinjam" if lo else M.status_of(r)][1]))
        b.append(pill("Termasuk baseline", "p-info") if r.key in M.in_base else pill("Di luar baseline", "p-mute"))
        if M.is_add(r):
            b.append(pill("Additional Active", "p-add"))
        elif M.has_extra(r):
            b.append(pill("Additional " + CODES[M.extra_code(r)][0], "p-add"))
        show_html("".join(b))
        c1, c2 = st.columns([1.3, 1])
        with c1:
            show_html(f'<dl class="dl"><dt>Karyawan</dt><dd>{esc(M.g(r, "Incumbent Name") or "–")} <span class="mono muted">{esc(inc)}</span></dd>'
                      f'<dt>Level / Grade</dt><dd>{esc(M.g(r, "Category 2"))} · {esc(M.g(r, "Grade"))}</dd>'
                      f'<dt>Status kepegawaian</dt><dd>{esc(M.g(r, "Employment Status") or "–")}</dd>'
                      f'<dt>Tanggal join</dt><dd>{esc(M.g(r, "Date of Join") or "–")}</dd>'
                      f'<dt>Lokasi</dt><dd>{esc(M.g(r, "Work Location") or "–")}</dd>'
                      f'<dt>Last Status</dt><dd>{esc(M.g(r, "Last Status") or "–")}</dd>'
                      f'<dt>OD Remarks</dt><dd>{esc(M.g(r, "OD Remarks") or "–")}</dd>'
                      f'<dt>Rentang Active</dt><dd>{esc(pl["range"])}</dd><dt>Tujuan</dt><dd>{esc(pl["dest"] or "–")}</dd></dl>')
        with c2:
            show_html(tl_html(M, r.f))
            show_html(legend_html())
            if lo:
                show_html(f'<div class="notice warn">Kursi dipakai {esc(lo["L"].get("name"))} untuk {esc(lo["L"].get("role") or "role lain")} ({lo["days"]} hari).</div>')
            pr_ = M.presence_of(r.key)
            if pr_:
                show_html('<div class="notice">Kotak di struktur: ' + "; ".join(f"{esc(b['pos'])} ({esc(b.get('label') or '')}, {esc(b.get('status') or '')})" for b in pr_) + "</div>")
            elif not M.str:
                mini_maint("Kotak di struktur organisasi", "file draw.io")
            show_html(f'<div class="mini" style="border-style:solid;border-color:var(--line)"><b style="color:var(--fg)">Atasan langsung</b><br>{atasan_html(M, M.atasan.get(r.key) if M.atasan else None)}</div>')
            mini_maint("Status di Portal", "export Portal karyawan")
        with st.expander("Semua field"):
            show_html(html_table(["Field", "Nilai"], [[c_, s(r.v[M.C[c_]])] for c_ in M.cols], maxh=400))
        st.button("Catat perubahan untuk MPP ini", type="primary", on_click=goto, args=("Update MPP", r.key), key=f"reg_go_{r.key}")
        if r.ev:
            st.markdown("**Riwayat**")
            hist_html(M, sorted(r.ev, key=lambda e: str(e["at"]), reverse=True))
            hist_ui(M, sorted(r.ev, key=lambda e: str(e["at"]), reverse=True), by, "reg_h")


def hist_html(M, evs):
    h = '<div class="hist">'
    for e in evs:
        g, l = M.movement_of(e)
        h += (f'<div class="it{" void" if e.get("void") else ""}"><b>{esc(g)}</b> · {esc(l)}'
              f'<div class="meta">efektif {esc(e.get("eff") or str(e["at"])[:10])} · dicatat {esc(str(e["at"])[:16].replace("T", " "))} oleh {esc(e.get("by") or "–")}'
              + (f' · {esc(e.get("reason"))}' if e.get("reason") else "") + (" · dibatalkan" if e.get("void") else "") + "</div></div>")
    show_html(h + "</div>")


def bars_svg(values, labels):
    W, H, pl, pb, pt = 560, 190, 36, 24, 10
    mx = max(values + [1])
    n = len(values)
    bw = (W - pl - 8) / max(1, n)
    g = "".join(f'<line x1="{pl}" x2="{W - 8}" y1="{pt + (H - pt - pb) * (1 - t / mx):.1f}" y2="{pt + (H - pt - pb) * (1 - t / mx):.1f}" stroke="var(--line)"/>'
                f'<text x="{pl - 6}" y="{pt + (H - pt - pb) * (1 - t / mx) + 4:.1f}" text-anchor="end">{t}</text>' for t in nice_ticks(0, mx, 3))
    for i, v in enumerate(values):
        h = (H - pt - pb) * v / mx
        g += f'<rect x="{pl + i * bw + bw * .15:.1f}" y="{H - pb - h:.1f}" width="{bw * .7:.1f}" height="{max(h, 0):.1f}" fill="var(--add)" opacity=".75" rx="1"><title>{esc(labels[i])}: {v}</title></rect>'
        if labels[i].endswith("-01"):
            g += f'<text x="{pl + i * bw + bw / 2:.1f}" y="{H - 8}" text-anchor="middle">{labels[i][:4]}</text>'
    return f'<div class="chart"><svg viewBox="0 0 {W} {H}">{g}</svg></div>'


def page_additional(M):
    G = M.gap_items()
    ai = M.mi(M.month)
    act = [r for r in M.cur if M.is_add(r)]
    act_now = [r for r in act if r.f[ai] == "1"]
    with panel():
        panel_head("Additional di luar baseline",
                   "Alur dari yang paling belum pasti sampai yang sudah ada orangnya: New Role Request, To Be Confirmed, Confirmed Join, Onboarded. Setiap Additional berakhir di salah satu dari dua keputusan: "
                   "disetujui menjadi Active (angka 1), atau dibatalkan.")
        show_html(kpis_html([kpi_html("NRR · New Role Request", G["n"]["nrr"], "belum ada di STO", vcls="addc"), kpi_html("TBC · To Be Confirmed", G["n"]["tbc"], "sourcing, belum offering", vcls="addc"),
                             kpi_html("CJ · Confirmed Join", G["n"]["cj"], "one month notice", vcls="addc"), kpi_html("OB · Onboarded", G["n"]["ob"], "sudah bekerja, di luar baseline", vcls="addc"),
                             kpi_html("Additional sudah Active", len(act_now), "disetujui, angka 1", "lead")], k7=True))
    c1, c2 = st.columns([1.3, 1], gap="medium")
    with c1:
        with panel():
            panel_head("Additional per bulan", "Jumlah posisi di luar baseline yang tercatat (kode OB, CJ, TBC, NRR) atau sudah Active, tiap bulan.")
            series = [sum(1 for r in M.cur if r.key not in M.in_base and (r.f[M.mi(m)] in EXTRA or r.f[M.mi(m)] == "1")) for m in M.months]
            show_html(bars_svg(series, M.months))
    with c2:
        with panel():
            byd = {}
            for it in G["all"]:
                t = CODES[it["code"]][0] if it["kind"] == "xls" else ("CJ" if it["kind"] == "cj" else "TBC" if it["kind"] == "tbc" else ("CJ" if it.get("k") else "NRR"))
                d = it.get("dir") or "(kosong)"
                byd.setdefault(d, {"OB": 0, "CJ": 0, "TBC": 0, "NRR": 0})
                if t in byd[d]:
                    byd[d][t] += 1
            panel_head(f"Per direktorat, {M.mlabel(M.month)}")
            rows = [[d, v["OB"] or "–", v["CJ"] or "–", v["TBC"] or "–", v["NRR"] or "–", Raw(f"<b>{sum(v.values())}</b>")] for d, v in sorted(byd.items(), key=lambda kv: -sum(kv[1].values()))]
            show_html(html_table(["Direktorat", "OB", "CJ", "TBC", "NRR", "Total"], rows, num={1, 2, 3, 4, 5}, empty="Tidak ada Additional di bulan ini."))
    lo = M.loans()["act"]
    with panel():
        panel_head("Pinjaman MPP vacant", "Kursi vacant yang dipakai sementara oleh orang dengan role lain. Kursi tetap Active dan menjadi Filled (pinjam); orangnya dihitung sebagai Additional sampai pinjaman ditutup.")
        rows = [[Raw(f'<span class="mono">{esc(x["e"]["mpp"])}</span>'), M.g(x["r"], "Position") if x["r"] else "", x["L"].get("name"), x["L"].get("role"), x["L"].get("borrowerKey") or "NRR",
                 x["gd"], "ya" if x["cross"] else "", x["days"], (x["L"].get("until") or "–") + (" · LEWAT" if x["over"] else "")] for x in lo]
        show_html(html_table(["MPP Id (kursi)", "Posisi kursi", "Dipakai oleh", "Role sebenarnya", "MPP Id role asli", "Grade vs kursi", "Lintas direktorat", "Lama (hari)", "Jatuh tempo"], rows, num={7},
                             empty="Tidak ada pinjaman aktif."))
    with panel():
        panel_head(f"Daftar Additional ({len(G['all'])})")
        if not M.str:
            mini_maint("Additional dari struktur organisasi", "file draw.io. Daftar memuat kode CJ, TBC, OB, NRR dari Excel.")
        show_html(gap_table_html(M, G))
    with panel():
        panel_head(f"Additional yang sudah Active ({len(act)})", "Additional yang sudah disetujui dan diberi angka 1, sehingga dihitung dan digaji di luar baseline.")
        show_html(add_table_html(M))


def page_kualitas(M):
    checks = M.dq_checks()
    tot = sum(len(c["rows"]) for c in checks if c["sev"] != "info")
    with panel():
        panel_head("Kualitas Data", "Pemeriksaan otomatis atas file Excel MPP. Temuan bertanda merah dan oranye perlu ditindaklanjuti; biru bersifat informasi.")
        show_html(kpis_html([kpi_html("Temuan perlu tindak lanjut", fmt(tot), "di luar yang bersifat informasi", "lead"), kpi_html("Pemeriksaan aktif", len(checks), "bersumber dari Excel MPP"),
                             kpi_html("Pemeriksaan under maintenance", 5, "butuh export Portal")], k7=True))
    sev = {"bad": ("p-bad", "Perlu diperbaiki"), "warn": ("p-warn", "Perlu dicek"), "info": ("p-info", "Informasi")}
    h = ""
    for c in checks:
        n = len(c["rows"])
        body = html_table(c["head"], [[Raw(esc(x)) for x in r] for r in c["rows"][:300]], maxh=360, empty="Tidak ada temuan.")
        more = f'<p class="sub">Menampilkan 300 dari {n} baris. Unduh daftar lengkap lewat Excel di menu Ekspor.</p>' if n > 300 else ""
        h += (f'<details class="dq"><summary><span class="c">{n}</span><span class="t"><b>{esc(c["title"])}</b><small>{esc(c["hint"])}</small></span>'
              f'<span class="pill {sev[c["sev"]][0]}">{sev[c["sev"]][1]}</span></summary><div class="body">{body}{more}</div></details>')
    show_html(h)
    with panel():
        panel_head("Pemeriksaan yang membutuhkan data Portal")
        for t in ["Karyawan baru yang belum ada di export Portal", "Masih Active di MPP tetapi Non-Active di Portal", "Ada di MPP, tidak ada di Portal",
                  "Ada di Portal, belum ditempatkan di MPP", "Judul posisi berbeda antara MPP dan Portal"]:
            mini_maint(t, "export Portal karyawan")
    notes = st.session_state.get("notes") or []
    if notes:
        with st.expander("Catatan pembacaan file Excel"):
            for n in notes:
                st.write("• " + n)


DIRCOL = "Directorate"
MON_FULL = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
SEG_LEGEND = {"seg-on": "Active (angka 1)", "seg-L": "Project Completed (PC)", "seg-A": "ADEN", "seg-S": "Labour Supply (LS)", "seg-O": "Outsource (OS)",
              "seg-C": "Curve Out (CO)", "seg-T": "Alih Teknologi (AT)", "seg-M": "Onboarded (OB)", "seg-J": "Confirmed Join (CJ)", "seg-B": "To Be Confirmed (TBC)",
              "seg-R": "New Role Request (NRR)", "seg-move": "Pindah posisi", "seg-end": "Berakhir / tidak aktif", "seg-unk": "Tujuan belum tercatat", "seg-frz": "Non Active (freeze)"}


def fmt_range(M, a, b):
    ya, ma = M.months[a].split("-")
    yb, mb = M.months[b].split("-")
    if a == b:
        return f"{MON_FULL[int(ma) - 1]} {ya}"
    if ya == yb:
        return f"{MON_FULL[int(ma) - 1]} – {MON_FULL[int(mb) - 1]} {yb}"
    return f"{MON_FULL[int(ma) - 1]} {ya} – {MON_FULL[int(mb) - 1]} {yb}"


def fmt_date(x):
    if not x:
        return "–"
    p = str(x)[:10].split("-")
    return f"{int(p[2])} {MON_FULL[int(p[1]) - 1]} {p[0]}" if len(p) == 3 and p[2].isdigit() else str(x)


def los_text(doj):
    try:
        d = date.fromisoformat(str(doj)[:10])
    except (TypeError, ValueError):
        return "–"
    now = date.today()
    m = (now.year - d.year) * 12 + (now.month - d.month) - (1 if now.day < d.day else 0)
    return "belum join" if m < 0 else f"{m // 12} tahun {m % 12} bulan"


def seg_bar_html(M, segs):
    if not segs:
        return ""
    bars = "".join(f'<div class="{c}" style="flex:{b - a + 1}" title="{esc(fmt_range(M, a, b) + " · " + lab)}"></div>' for a, b, lab, c, sub in segs)
    seen = []
    for a, b, lab, c, sub in segs:
        if c not in seen:
            seen.append(c)
    leg = '<div class="legend sq" style="margin-top:8px">' + "".join(f'<span><i class="{c}"></i>{esc(SEG_LEGEND.get(c, c))}</span>' for c in seen) + "</div>"
    return (f'<div class="segbar">{bars}</div><div class="segaxis"><span>{esc(M.mlabel(M.months[segs[0][0]]))}</span><span>{esc(M.mlabel(M.months[-1]))}</span></div>{leg}')


def seg_list_html(M, segs):
    h = '<div class="seglist">'
    for a, b, lab, c, sub in segs:
        h += (f'<div class="segrow"><span class="dot {c}"></span><div><div class="segwhen">{esc(fmt_range(M, a, b))}</div><div class="seglab">{esc(lab)}</div>'
              + (f'<div class="muted" style="font-size:12px">{esc(sub)}</div>' if sub else "") + "</div></div>")
    return h + "</div>"


def atasan_html(M, at):
    if not at or not at.get("pos"):
        return '<span class="muted">Tidak terbaca dari struktur</span>' if M.str else '<span class="muted">under maintenance (butuh draw.io)</span>'
    nm = esc(at.get("name") or "(belum ada nama)")
    more = f' <span class="muted">+{at["others"]} lainnya</span>' if at.get("others") else ""
    dot = ' <span class="pill p-mute">garis putus-putus</span>' if at.get("dotted") else ""
    mp = f' <span class="mono muted">MPP {esc(at["mpp"])}</span>' if at.get("mpp") else ""
    return f'<b>{nm}</b>{more}{dot}<div class="muted" style="font-size:12px">{esc(at["pos"])}{mp}</div>'


STR_ST = ["Existing", "Vacant 2026", "Vacant 2027", "To be confirmed", "Confirmed Join", "Secondment / External"]


def str_summary_panel(M, dsel):
    """Ringkasan isi struktur: berapa kursi Existing dan Vacant, lengkap dengan total per direktorat."""
    B = [b for b in M.str.get("boxes", []) if dsel == "(semua)" or b["dir"] == dsel]
    cnt = {k: sum(1 for b in B if b["status"] == k) for k in STR_ST}
    tot = len(B)
    vac = cnt["Vacant 2026"] + cnt["Vacant 2027"]
    nunit = len({b.get("unit") for b in B})
    pct = lambda n: f"{round(n / tot * 100)}% dari total" if tot else "–"
    with panel():
        panel_head("Ringkasan isi struktur" + (f" · {dsel}" if dsel != "(semua)" else ""),
                   "Setiap kotak nama di bawah kotak jabatan dihitung satu kursi. Existing = kotak berisi nama karyawan. Vacant = kotak kosong atau bertuliskan Vacant (2026 atau 2027 menurut legenda warna). "
                   "Total = semua kursi di struktur, termasuk To be confirmed, Confirmed Join, dan secondment/external.")
        show_html(kpis_html([kpi_html("Total kursi di struktur", fmt(tot), f"{fmt(nunit)} unit jabatan · tanpa secondment: {fmt(tot - cnt['Secondment / External'])}", "lead"),
                             kpi_html("Existing", fmt(cnt["Existing"]), pct(cnt["Existing"]), vcls="pos"),
                             kpi_html("Vacant", fmt(vac), f"2026: {fmt(cnt['Vacant 2026'])} · 2027: {fmt(cnt['Vacant 2027'])} · {pct(vac)}"),
                             kpi_html("To be confirmed", fmt(cnt["To be confirmed"]), pct(cnt["To be confirmed"]), vcls="addc"),
                             kpi_html("Confirmed Join", fmt(cnt["Confirmed Join"]), pct(cnt["Confirmed Join"]), vcls="addc"),
                             kpi_html("Secondment / External", fmt(cnt["Secondment / External"]), pct(cnt["Secondment / External"]))], k7=True))
        agg = {}
        for b in B:
            a = agg.setdefault(b["dir"] or "(tanpa direktorat)", {"u": set(), **{k: 0 for k in STR_ST}})
            a["u"].add(b.get("unit"))
            a[b["status"]] += 1
        trs = []
        T = {k: 0 for k in STR_ST}
        for d in sorted(agg, key=lambda k: -sum(agg[k][s_] for s_ in STR_ST)):
            a = agg[d]
            t = sum(a[s_] for s_ in STR_ST)
            for s_ in STR_ST:
                T[s_] += a[s_]
            trs.append([d, len(a["u"]), a["Existing"], a["Vacant 2026"], a["Vacant 2027"], Raw(f'<b>{a["Vacant 2026"] + a["Vacant 2027"]}</b>'), a["To be confirmed"], a["Confirmed Join"],
                        a["Secondment / External"], Raw(f"<b>{t}</b>"), f"{round(a['Existing'] / t * 100)}%" if t else "–"])
        trs.append([Raw("<b>Total</b>"), Raw(f"<b>{nunit}</b>"), Raw(f'<b>{T["Existing"]}</b>'), Raw(f'<b>{T["Vacant 2026"]}</b>'), Raw(f'<b>{T["Vacant 2027"]}</b>'),
                    Raw(f'<b>{T["Vacant 2026"] + T["Vacant 2027"]}</b>'), Raw(f'<b>{T["To be confirmed"]}</b>'), Raw(f'<b>{T["Confirmed Join"]}</b>'),
                    Raw(f'<b>{T["Secondment / External"]}</b>'), Raw(f"<b>{tot}</b>"), Raw(f"<b>{round(T['Existing'] / tot * 100) if tot else 0}%</b>")])
        show_html(html_table(["Direktorat", "Unit jabatan", "Existing", "Vacant 2026", "Vacant 2027", "Vacant (total)", "To be confirmed", "Confirmed Join", "Secondment / External", "Total kursi", "% Existing"],
                             trs, num=set(range(1, 11)), empty="Belum ada kotak di struktur."))
        n_at = len(M.str.get("atasan", {}))
        show_html(f'<p class="sub">Atasan langsung terbaca dari garis penghubung untuk {fmt(n_at)} MPP Id. Terlihat di profil (menu Analisis) dan detail posisi (Register MPP).</p>')


def profile_of(M, rows, pid):
    mi_ = M.mi(M.month)
    r = next((x for x in rows if x.f[mi_] == "1"), None) or (rows[-1] if rows else None)
    segs = M.segments_for(rows)
    cur = bool(r and r.f[mi_] == "1")
    last_on = next((sg for sg in reversed(segs) if sg[3] == "seg-on"), None)
    after = segs[-1] if segs else None
    curc = r.f[mi_] if r else None
    now_txt = ("Tidak menempati baseline maupun Additional" if not r else
               (f"Active{' sampai ' + M.mlabel(M.months[last_on[1]]) if last_on else ''}" if cur else (CODES[curc][1] if curc in CODES else "Non Active di " + M.mlabel(M.month))))
    next_txt = (f"Mulai {M.mlabel(M.months[after[0]])}: {after[2]}" if after and after[3] != "seg-on" else
                ("Tetap aktif sampai " + M.mlabel(M.months[-1]) if last_on and last_on[1] == len(M.months) - 1 else ""))
    rs = M.resign_info(pid)
    return {"r": r, "segs": segs, "cur": cur, "now": ("Resign per " + fmt_date(rs["eff"])) if rs else now_txt,
            "next": (f"Masih tercatat Active di MPP {r.key}, perlu dikosongkan" if (r and cur) else "") if rs else next_txt, "rs": rs,
            "pr": M.presence_of(r.key) if r else None, "name": M.g(r, "Incumbent Name") if r else ""}


def profile(M, r_sel):
    pid = M.g(r_sel, "Incumbent ID")
    is_person = bool(re.match(r"^[A-Z]{3}\d{3,}", pid))
    rows = M.person_rows(pid) if is_person else [r_sel]
    if not rows:
        rows = [r_sel]
    P = profile_of(M, rows, pid if is_person else "")
    r = P["r"]
    v = lambda k: esc(M.g(r, k)) or "–"
    kat = ('<span class="pill p-info">Termasuk baseline</span>' if r.key in M.in_base else '<span class="pill p-add">Additional di luar baseline</span>')
    pr = P["pr"]
    at = M.atasan.get(r.key) if M.atasan else None
    if pr:
        strc = f'<span class="pill p-ok">Ada</span> <span class="muted" style="font-size:12px">{esc(pr[0]["pos"])}{" · " + esc(pr[0]["status"]) if pr[0].get("status") else ""}</span>'
    elif M.str:
        strc = '<span class="pill p-warn">Tidak ditemukan</span>'
    else:
        strc = '<span class="muted">under maintenance (butuh draw.io)</span>'
    portal = '<span class="muted">under maintenance (butuh export Portal)</span>' if not M.portal else esc(M.portal_label(pid))
    rs_pill = f'<span class="pill p-bad">Resign per {esc(fmt_date(P["rs"]["eff"]))}</span>' if P["rs"] else v("Employment Status")
    doj = M.g(r, "Date of Join")
    left = (f'<section class="panel"><h3 style="font-size:13px;color:var(--accent)">Profil karyawan</h3>'
            f'<div style="font-family:var(--f-display);font-size:24px;font-weight:700;margin-top:6px">{esc(P["name"] or "Vacant")}</div>'
            f'<div class="muted">{esc(pid or "belum ada MDA ID")} · {esc(M.g(r, "Position"))}</div>'
            f'<dl class="dl prof" style="margin-top:14px"><dt>MPP Id</dt><dd><span class="mono">{esc(r.key)}</span> {kat}</dd>'
            f'<dt>Job level</dt><dd>{v("Category 2")}</dd><dt>Grade</dt><dd>{v("Grade")}</dd><dt>Directorate</dt><dd>{v("Directorate")}</dd>'
            f'<dt>Division</dt><dd>{v("Division")}</dd><dt>Department</dt><dd>{v("Department")}</dd><dt>Section</dt><dd>{v("Section")}</dd>'
            f'<dt>Atasan langsung</dt><dd>' + atasan_html(M, at) + '</dd>'
            f'<dt>Struktur organisasi</dt><dd>{strc}</dd><dt>Status kepegawaian</dt><dd>{rs_pill}</dd>'
            f'<dt>Join date</dt><dd>{esc(fmt_date(doj))}</dd><dt>LOS</dt><dd>{esc(los_text(doj))}</dd><dt>Lokasi</dt><dd>{v("Work Location")}</dd>'
            f'<dt>Portal</dt><dd>{portal}</dd></dl></section>')
    head = (f'<div class="bignow" style="color:var(--bad)">Resign per {esc(fmt_date(P["rs"]["eff"]))}</div>' if P["rs"] else
            f'<div class="bignow {"on" if P["cur"] else "off"}">{esc(P["now"])}</div>')
    right = (f'<section class="panel"><h3 style="font-size:13px;color:var(--accent)">Status MPP</h3>{head}'
             + (f'<div class="bignext">{esc(P["next"])}</div>' if P["next"] else "")
             + f'<div style="margin-top:16px">{seg_bar_html(M, P["segs"])}</div>{seg_list_html(M, P["segs"])}</section>')
    show_html(f'<div class="prow">{left}{right}</div>')
    b1, b2, b3 = st.columns([1.3, 1.3, 4])
    b1.button(f"Catat perubahan MPP {r.key}", type="primary", on_click=goto, args=("Update MPP", r.key), key=f"pf_go_{r_sel.key}")
    if is_person and not P["rs"]:
        b2.button("Tandai resign", on_click=goto, args=("Update MPP", r.key, "kosong"), kwargs={"exit": "Resign"}, key=f"pf_rs_{r_sel.key}")
    with st.expander("Ringkasan untuk disalin"):
        L = [f"{P['name']} ({pid or 'MPP ' + r.key})", f"MPP {r.key} ({'termasuk baseline' if r.key in M.in_base else 'Additional di luar baseline'}): {M.g(r, 'Position')}, {M.g(r, 'Directorate')}",
             f"Status: {P['now']}" + (f". {P['next']}" if P["next"] else "")] + [f"  {fmt_range(M, a, b)}: {lab}" for a, b, lab, c, sub in P["segs"]]
        st.code("\n".join(L), language=None)
    hist = [e for x in rows for e in x.ev]
    if hist:
        st.markdown("**Riwayat perubahan**")
        hist_html(M, sorted(hist, key=lambda e: str(e["at"]), reverse=True))


# ---------------------------------------------------------------------------
# Pergerakan
# ---------------------------------------------------------------------------
def comp_section(M):
    want = ["2026-12", "2027-01", "2027-03", "2027-07", "2028-01", "2028-07", "2029-01", "2030-01", "2031-01", "2031-12"]
    cols = [m for m in want if m in M.months] or M.months[:6]
    groups = [("Active (angka 1, digaji): filled dan vacant", ["1"]), ("Additional di luar baseline", ["M", "J", "B", "R"]), ("Ramp down strategy", ["A", "S", "O", "C", "L", "T"])]
    lab = lambda k: "Angka 1" if k == "1" else f"{CODES[k][0]} · {CODES[k][2]}"
    cnt = {(k, m): sum(1 for r in M.cur if r.f[M.mi(m)] == k) for g in groups for k in g[1] for m in cols}
    body = ""
    for gname, ks in groups:
        body += f'<tr><td colspan="{len(cols) + 1}" style="background:var(--sunk);font-weight:700;font-size:12px">{esc(gname)}</td></tr>'
        for k in ks:
            cls = "seg-on" if k == "1" else "seg-" + k
            body += (f'<tr><td><span class="dot {cls}" style="display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:6px"></span>{esc(lab(k))}</td>'
                     + "".join(f'<td class="num">{cnt[(k, m)] or "<span class=muted>–</span>"}</td>' for m in cols) + "</tr>")
    with panel():
        panel_head("Status per bulan menurut kode di MPP",
                   "Isi sel bulanan di file MPP. Angka 1 berarti Active: posisi dihitung dan digaji bulan itu. Selain itu Non Active; sel kosong berarti tidak ada headcount. Additional: OB, CJ, TBC, NRR. "
                   "Ramp down strategy: ADEN, LS, OS, CO, PC, AT. Resign tidak punya kode di MPP; dicatat lewat Karyawan keluar dengan alasan Resign.")
        show_html('<div class="tbl-wrap"><table class="t"><thead><tr><th>Status</th>' + "".join(f'<th class="num">{esc(M.mshort(m))}</th>' for m in cols) + f"</tr></thead><tbody>{body}</tbody></table></div>")
        c1, c2, c3 = st.columns([2, 1.4, 4])
        ks = [k for g in groups for k in g[1]]
        sk = c1.selectbox("Lihat daftar: status", [""] + ks, format_func=lambda k: "Pilih status…" if k == "" else lab(k), key="comp_k")
        sm = c2.selectbox("Bulan", [""] + cols, format_func=lambda m: "Pilih bulan…" if m == "" else M.mlabel(m), key="comp_m")
        if sk and sm:
            i = M.mi(sm)
            L = [r for r in M.cur if r.f[i] == sk]
            rows = []
            for r in L:
                sg = M.segments_for([r])
                rows.append([Raw(f'<span class="mono">{esc(r.key)}</span>{kat_pill(M, r)}'), M.g(r, "Position"), Raw(esc(M.g(r, "Incumbent Name")) + f'<div class="mono muted">{esc(M.g(r, "Incumbent ID"))}</div>'),
                             Raw(f'<span class="muted">{esc(M.g(r, "Directorate"))}</span>'), Raw("<br>".join(f'<span style="font-size:12px">{esc(fmt_range(M, a, b))}: {esc(l.replace(", dihitung dan digaji", ""))}</span>' for a, b, l, c, s_ in sg))])
            st.markdown(f"**{lab(sk)}, {M.mlabel(sm)}: {len(L)} MPP Id**")
            show_html(html_table(["MPP Id", "Posisi", "Karyawan", "Direktorat", "Periode"], rows, maxh=360))


def resign_section(M, by):
    ev = [e for e in M.events if not e.get("void") and e["type"] == "kosong" and re.search("resign", e.get("sub") or e.get("reason") or "", re.I)]
    pev = [e for e in M.events if not e.get("void") and e["type"] == "resign" and not any((k.get("prev") or {}).get("Incumbent ID") == (e.get("person") or {}).get("id") for k in ev)]
    rem = [r for r in M.cur if re.search("resign", M.g(r, "OD Remarks"), re.I) and not any(e["mpp"] == r.key for e in ev)]
    rows = []
    for r in rem:
        a, b = r.f.find("1"), r.f.rfind("1")
        warn = '<div style="color:var(--warn)">Nama masih tercatat sebagai karyawan di posisi ini</div>' if M.status_of(r) == "terisi" else ""
        rows.append([Raw(f'<span class="mono">{esc(r.key)}</span>'), Raw(f'<b>{esc(M.g(r, "Incumbent Name"))}</b><div class="mono muted">{esc(M.g(r, "Incumbent ID"))}</div>'),
                     Raw(esc(M.g(r, "Position")) + f'<div class="muted" style="font-size:12px">{esc(M.g(r, "Directorate"))}</div>'), f'OD Remarks: "{M.g(r, "OD Remarks")}"',
                     Raw(("Non Active" if a < 0 else f"Active {esc(M.mlabel(M.months[a]))} s.d. {esc(M.mlabel(M.months[b]))}") + warn), ""])
    for e in ev:
        r = M.by_key.get(e["mpp"])
        rows.append([Raw(f'<span class="mono">{esc(e["mpp"])}</span>'), Raw(f'<b>{esc((e.get("prev") or {}).get("Incumbent Name", ""))}</b><div class="mono muted">{esc((e.get("prev") or {}).get("Incumbent ID", ""))}</div>'),
                     M.g(r, "Position") if r else "", f'Dicatat di log, efektif {fmt_date(e.get("eff"))}', "Posisi kembali vacant", pill("Tercatat", "p-ok")])
    for e in pev:
        p = e.get("person") or {}
        rows.append([Raw('<span class="muted">tanpa MPP</span>'), Raw(f'<b>{esc(p.get("name", ""))}</b><div class="mono muted">{esc(p.get("id", ""))}</div>'), p.get("pos", ""),
                     f'Status resign karyawan, efektif {fmt_date(e.get("eff"))}', "Tidak menempati MPP Active", pill("Tercatat", "p-ok")])
    with panel():
        panel_head(f"Resign ({len(rows)})", "Resign tidak punya kode di MPP. Sumbernya catatan Resign di OD Remarks dan pencatatan Karyawan keluar dengan alasan Resign di sistem ini. "
                                            "Status Non-Active di Portal juga ditampilkan sebagai tanda kemungkinan sudah keluar.")
        show_html(html_table(["MPP Id", "Karyawan", "Posisi", "Sumber", "Status di MPP", ""], rows, empty="Belum ada resign tercatat."))
        if rem:
            c1, c2 = st.columns([3, 1.3], vertical_alignment="bottom")
            sel = c1.selectbox("Catat resign untuk MPP Id", [r.key for r in rem], format_func=lambda k: row_label(M, k), key="rs_pick")
            c2.button("Catat resign", on_click=goto, args=("Update MPP", sel, "kosong"), kwargs={"exit": "Resign"}, key="rs_go")


def page_pergerakan(M, by):
    comp_section(M)
    resign_section(M, by)
    evs = sorted(M.events, key=lambda e: str(e.get("eff") or e["at"]), reverse=True)
    live = [e for e in evs if not e.get("void")]
    groups = {}
    for e in live:
        g = M.movement_of(e)[0]
        groups[g] = groups.get(g, 0) + 1
    with panel():
        panel_head("Pergerakan tercatat", "Setiap perubahan setelah baseline dikelompokkan menjadi jenis pergerakan: vacant ke terisi, contract ke permanent, ke Labour Supply atau outsource, layoff, dan seterusnya. Pilih satu jenis untuk menyaring log.")
        if groups:
            order = [g for g, _ in sorted(groups.items(), key=lambda kv: -kv[1])]
            sel = st.pills("Jenis pergerakan", order, selection_mode="single", format_func=lambda g: f"{g} {groups[g]}", key="mv_group")
        else:
            sel = None
            show_html('<div class="empty">Belum ada pergerakan tercatat sejak baseline.</div>')
    plan = {}
    for r in M.cur:
        p = M.plan_of(r)
        if not p.get("end"):
            continue
        d = "Pindah ke MPP fase operasi" if p["dest"].startswith("Pindah ke MPP") else p["dest"][:70]
        plan.setdefault(p["end"], {}).setdefault(d, []).append(r)
    with panel():
        panel_head("Rencana pergerakan yang sudah ada di MPP", "Posisi yang berhenti dihitung pada bulan tertentu dan tujuannya. Tujuan diambil dari log (jika ada), kode di MPP, orang yang sama di baris lain, atau OD Remarks.")
        h = ""
        for m in sorted(plan):
            tot = sum(len(v) for v in plan[m].values())
            summ = " · ".join(f"{esc(d)} ({len(L)})" for d, L in sorted(plan[m].items(), key=lambda kv: -len(kv[1])))
            trs = "".join(f'<tr><td class="mono">{esc(r.key)}</td><td>{esc(M.g(r, "Position"))}<div class="muted" style="font-size:12px">{esc(M.g(r, "Directorate"))}</div></td>'
                          f'<td>{esc(M.g(r, "Incumbent Name"))}</td><td>{esc(M.plan_of(r)["dest"])}</td></tr>' for d, L in plan[m].items() for r in L)
            h += (f'<details class="dq" style="margin-bottom:8px"><summary><span class="c">{tot}</span><span class="t"><b>Mulai {esc(M.mlabel(m))}</b><small>{summ}</small></span></summary>'
                  f'<div class="body"><div class="tbl-wrap" style="max-height:340px"><table class="t"><thead><tr><th>MPP Id</th><th>Posisi</th><th>Karyawan</th><th>Tujuan</th></tr></thead><tbody>{trs}</tbody></table></div></div></details>')
        show_html(h or '<div class="empty">Tidak ada rencana pergerakan.</div>')
    shown = [e for e in evs if not sel or M.movement_of(e)[0] == sel]
    with panel():
        panel_head("Log pergerakan" + (f": {sel}" if sel else ""), "Terbaru di atas, diurutkan menurut tanggal efektif. Catatan yang dibatalkan tetap terlihat supaya jejak auditnya utuh.")
        rows = []
        for e in shown:
            r = M.by_key.get(e.get("mpp"))
            mv = M.movement_of(e)
            rows.append([Raw(esc(e.get("eff") or str(e["at"])[:10]) + f'<div class="muted" style="font-size:11px">dicatat {esc(str(e["at"])[:16].replace("T", " "))}</div>'),
                         Raw(f'<span class="mono">{esc(e.get("mpp") or "–")}</span>'), M.g(r, "Position") if r else (e.get("person") or {}).get("pos", ""),
                         Raw(f'<span class="pill p-acc">{esc(mv[0])}</span>' + (' <span class="pill p-mute">dibatalkan</span>' if e.get("void") else "") + f'<div style="font-size:12px;margin-top:3px">{esc(mv[1])}</div>'),
                         Raw(esc(e.get("reason") or "") + (f'<div class="muted" style="font-size:12px">{esc(e["ref"])}</div>' if e.get("ref") else "")), e.get("by") or "–"])
        show_html(html_table(["Efektif", "MPP Id", "Posisi", "Pergerakan", "Alasan dan dasar", "Oleh"], rows, maxh=560,
                             empty="Belum ada pergerakan" + (" jenis ini" if sel else "") + " sejak baseline. Catat dari Register MPP atau menu Update MPP."))
        act = [e for e in shown if not e.get("void")]
        if act:
            c1, c2 = st.columns([4, 1.3], vertical_alignment="bottom")
            pick = c1.selectbox("Batalkan perubahan (tetap terlihat di log)", [""] + [e["id"] for e in act], key="mv_void_pick",
                                format_func=lambda i: "Pilih perubahan…" if i == "" else next(f"{x.get('eff') or str(x['at'])[:10]} · MPP {x.get('mpp') or '–'} · {M.movement_of(x)[0]}" for x in act if x["id"] == i))
            if c2.button("Batalkan", key="mv_void_go", disabled=not pick):
                void_event(pick, by)
                st.rerun()


# ---------------------------------------------------------------------------
# Struktur vs MPP
# ---------------------------------------------------------------------------
STR_ACTIONS = {"tbc": {"pending": [("unfreeze", "Jadikan Active", True), ("tbc", "Tandai TBC di MPP", False), ("tolak", "Tidak diaktifkan", False)],
                       "xls": [("unfreeze", "Jadikan Active", True), ("tolak", "Tidak diaktifkan", False)]},
               "cj": {"pending": [("cj", "Tandai CJ", True), ("unfreeze", "Jadikan Active", False)], "xls": [("unfreeze", "Jadikan Active", True)], "fill": [("isi", "Isi saat join", False)]},
               "off": {"pending": [("perpanjang", "Perpanjang", False)]}}
STR_PILL = {"done": "p-ok", "fill": "p-info", "xls": "p-add", "pending": "p-warn", "nomppid": "p-bad"}
STR_HINT = {"tbc": {"pending": "Belum berkode TBC di MPP"}, "cj": {"pending": "Belum berkode CJ di MPP"}, "off": {"pending": "Perlu dipastikan"}}


def str_strip_html(M):
    if not M.str:
        return ""
    its = M.str["items"]
    open_ = lambda k: sum(1 for i in its if i["kind"] == k and M.str_status(i)[1] not in ("done", "fill", "xls"))
    return kpis_html([kpi_html("Kotak di struktur", fmt(sum(len(v) for v in M.str["presence"].values()) + len(M.str["unmapped"])), f"{len(M.str['presence'])} MPP Id terpetakan"),
                      kpi_html("To Be Confirmed", sum(1 for i in its if i["kind"] == "tbc"), f"{open_('tbc')} perlu tindakan", vcls="addc"),
                      kpi_html("Confirmed Join", sum(1 for i in its if i["kind"] == "cj"), f"{open_('cj')} perlu tindakan", vcls="addc"),
                      kpi_html("Orang di struktur, MPP Non Active", sum(1 for i in its if i["kind"] == "off"), f"{open_('off')} perlu dipastikan"),
                      kpi_html("Kotak tanpa MPP Id", len(M.str["unmapped"]), "belum dipetakan")], k7=True)


def str_section(M, kind, title, sub, items, by):
    L = [i for i in items if i["kind"] == kind]
    open_ = sum(1 for i in L if M.str_status(i)[1] not in ("done", "fill", "xls"))
    rows = []
    for it in L:
        k, r = M.str_row(it)
        st_ = M.str_status(it)
        ov = M.peta.get(it["id"])
        dur = ""
        if r is not None:
            a, b = r.f.find("1"), r.f.rfind("1")
            dur = "tidak pernah Active" if a < 0 else f"Active {M.mshort(M.months[a])} s.d. {M.mshort(M.months[b])}"
        cell_mpp = (Raw(f'<span class="mono">{esc(k)}</span>{kat_pill(M, r)}<div class="muted" style="font-size:12px">{esc(M.g(r, "Position"))} · {esc(M.g(r, "Incumbent Name"))}</div>'
                       f'<div class="muted" style="font-size:11px">{esc(dur)}{" · dipetakan manual" if ov else (" · cocok lewat " + esc(it["how"]) if it.get("how") else "")}</div>'
                       + (f'<div style="font-size:12px;color:var(--warn)">{esc(it["note"])}</div>' if it.get("note") and not ov else "")) if r is not None else Raw('<span class="muted">–</span>'))
        hint = {"nomppid": "Belum ada MPP Id", "xls": "Tercatat di MPP, menunggu disetujui", "fill": "Isi ketika orangnya join"}.get(st_[1]) or STR_HINT.get(kind, {}).get(st_[1], "")
        rows.append([Raw(f'<b>{esc(it["pos"])}</b>' + (f'<div class="muted">{esc(it["label"])}</div>' if it.get("label") else "")), Raw(f'<span class="muted">{esc(it["dir"])}</span>'), cell_mpp,
                     Raw(f'<span class="pill {STR_PILL[st_[1]]}">{esc(st_[0])}</span>' + (f'<div class="muted" style="font-size:11px;margin-top:3px">{esc(hint)}</div>' if hint else ""))])
    with panel():
        panel_head(f"{title} · {open_} perlu tindakan dari {len(L)}", sub)
        show_html(html_table(["Di struktur draw.io", "Direktorat", "MPP Id", "Status"], rows, maxh=520, empty="Tidak ada."))
        if L:
            idmap = {it["id"]: it for it in L}
            c1, c2 = st.columns([3, 5])
            pick = c1.selectbox("Tindak lanjut untuk", [""] + list(idmap), key=f"sp_{kind}",
                                format_func=lambda i: "Pilih baris…" if i == "" else f'{idmap[i]["pos"]}{" · " + idmap[i]["label"] if idmap[i].get("label") else ""}')
            if pick:
                it = idmap[pick]
                k, r = M.str_row(it)
                st_ = M.str_status(it)
                bc = c2.columns(4)
                n = 0
                if st_[1] == "nomppid":
                    bc[n].button("Buat MPP Id (NRR)", type="primary", on_click=goto, args=("Update MPP",), kwargs={"nrr_pos": it["pos"], "nrr_dir": it["dir"]}, key=f"sa_nrr_{pick}")
                    n += 1
                for typ, lab, prim in (STR_ACTIONS.get(kind, {}).get(st_[1], []) if k else []):
                    kw = {"name": it.get("label")} if typ in ("cj", "isi") else {}
                    bc[n % 4].button(lab, type="primary" if prim else "secondary", on_click=goto, args=("Update MPP", k, typ), kwargs=kw, key=f"sa_{typ}_{pick}")
                    n += 1
                if k:
                    bc[n % 4].button(f"Buka detail MPP {k}", on_click=goto, args=("Register MPP",), kwargs={"open": k}, key=f"sa_open_{pick}")
                with st.form(f"sf_{pick}", border=False):
                    f1, f2 = st.columns([2, 1], vertical_alignment="bottom")
                    nk = f1.text_input("Ganti MPP Id", placeholder="mis. 702", key=f"sk_{pick}")
                    if f2.form_submit_button("Simpan pemetaan"):
                        if nk.strip() in M.by_key:
                            db("peta", {})[it["id"]] = nk.strip()
                            st.rerun()
                        else:
                            st.error("MPP Id tidak ditemukan.")


def str_x_rows(M):
    """Status di struktur x status di MPP bulan terpilih (untuk TBC dan CJ)."""
    ai = M.mi(M.month)
    out = []

    def ms_of(r):
        if r is None:
            return "Belum ada MPP Id"
        c = r.f[ai]
        if c == "1":
            return "Vacant" if M.status_of(r) == "vacant" else "Filled"
        return CODES[c][0] if c in CODES else "Not Active"
    for it in M.str["items"]:
        if it["kind"] in ("tbc", "cj"):
            k, r = M.str_row(it)
            out.append({"sk": "TBC" if it["kind"] == "tbc" else "CJ", "ms": ms_of(r), "pos": it["pos"], "name": it.get("label", ""), "dir": it["dir"], "r": r})
    return out


def _clean_name(x):
    return norm(re.sub(r"\(.*?\)|\[.*?\]", "", str(x)))


def _pos_key(x):
    short = {"sr": "senior", "jr": "junior", "spv": "supervisor", "supt": "superintendent", "mgr": "manager",
             "eng": "engineer", "dev": "development", "gm": "generalmanager", "ops": "operation"}
    words = re.findall(r"[a-z0-9]+", re.sub(r"\(.*?\)|\[.*?\]", "", str(x).lower()))
    return "".join(short.get(w, w) for w in words if w != "and")


def _same(a, b, limit):
    return a == b or difflib.SequenceMatcher(None, a, b).ratio() >= limit


def check_excel_vs_struktur(M, boxes, month, levels, by_dir=False):
    """Cocokkan kursi Active di Excel dengan kotak struktur: nama dulu, lalu kursi kosong berdasarkan jabatan."""
    i = M.mi(month)
    excel = []
    for r in M.cur:
        level = _xl_level(M, r)
        if r.f[i] != "1" or _is_freeze(M, r) or level is None or SUM_LEVELS[level] not in levels or M.status_of(r) == "outsource":
            continue
        name = M.g(r, "Incumbent Name")
        vac = M.status_of(r) in ("vacant", "kosong") or not name or name.lower().startswith("vac")
        excel.append({"id": M.g(r, "MPP Id"), "name": "" if vac else name, "key": "" if vac else _clean_name(name),
                      "pos": M.g(r, "Position"), "pk": _pos_key(M.g(r, "Position")), "dir": M.g(r, "Directorate"),
                      "level": SUM_LEVELS[level]})
    chart = []
    for b in boxes:
        vac = bool(re.match(r"(?i)\s*(vacant|kosong|tbc|to be confirmed)", b["label"]))
        chart.append({"name": "" if vac else b["label"], "key": "" if vac else _clean_name(b["label"]), "pos": b["pos"],
                      "pk": _pos_key(b["pos"]), "dir": b["dir"], "level": b["level"], "page": b["page"]})
    free, pairs = set(range(len(chart))), {}

    def match(test):
        for n, e in enumerate(excel):
            if n in pairs:
                continue
            found = [k for k in free if test(e, chart[k])]
            if found:
                k = max(found, key=lambda k: (chart[k]["pk"] == e["pk"], chart[k]["level"] == e["level"], chart[k]["dir"] == e["dir"]))
                pairs[n] = k
                free.discard(k)

    match(lambda e, c: e["key"] and e["key"] == c["key"])
    match(lambda e, c: e["key"] and c["key"] and _same(e["key"], c["key"], 0.88))
    match(lambda e, c: not e["key"] and not c["key"] and e["level"] == c["level"] and e["pk"] == c["pk"] and e["dir"] == c["dir"])
    match(lambda e, c: not e["key"] and not c["key"] and _same(e["pk"], c["pk"], 0.85) and (e["dir"] == c["dir"] or e["level"] == c["level"]))
    match(lambda e, c: bool(e["key"]) != bool(c["key"]) and e["pk"] == c["pk"] and e["level"] == c["level"] and e["dir"] == c["dir"])

    rows = []

    def add(kind, e, c):
        src = e or c
        rows.append({"Temuan": kind, "Direktorat": src["dir"], "MPP Id": e["id"] if e else "",
                     "Nama Excel": (e["name"] or "Vacant") if e else "-", "Nama Struktur": (c["name"] or "Vacant") if c else "-",
                     "Jabatan Excel": e["pos"] if e else "-", "Jabatan Struktur": c["pos"] if c else "-",
                     "Level Excel": e["level"] if e else "-", "Level Struktur": c["level"] if c else "-",
                     "Halaman": c["page"] if c else "-"})

    for n, e in enumerate(excel):
        if n not in pairs:
            add("Ada di Excel, tidak ada di struktur", e, None)
            continue
        c = chart[pairs[n]]
        issues = []
        if bool(e["key"]) != bool(c["key"]):
            issues.append("Status isi / vacant beda")
        elif e["key"] != c["key"]:
            issues.append("Ejaan nama beda")
        if not _same(e["pk"], c["pk"], 0.85):
            issues.append("Jabatan beda")
        if e["level"] != c["level"]:
            issues.append("Level beda")
        if by_dir and c["dir"] and e["dir"] != c["dir"]:
            issues.append("Direktorat beda")
        add(" + ".join(issues) or "Cocok", e, c)
    for k in sorted(free):
        add("Ada di struktur, tidak ada di Excel", None, chart[k])
    return rows, excel, chart


def checker_panel(M, dsel):
    boxes = st.session_state["dio_parsed"]["boxes"]
    levels = summary_cfg(read_summary_drawio(st.session_state["dio_bytes"]))["levels"]
    with panel():
        panel_head("Checker: Data Excel vs Organization Chart", "Kursi Active di Excel dibandingkan dengan kotak pada Orchart yang diunggah.")
        ref = M.ref if M.ref in M.months else M.months[0]
        month = st.selectbox("Bulan MPP", M.months, index=M.months.index(ref), format_func=month_name, key="chk_month")
        by_dir = st.checkbox("Bandingkan juga direktorat (perkiraan dari halaman / judul bagan)", key="chk_dir")
        rows, excel, chart = check_excel_vs_struktur(M, boxes, month, levels, by_dir)
        if dsel != "(semua)":
            rows = [r for r in rows if r["Direktorat"] == dsel]
            excel, chart = [x for x in excel if x["dir"] == dsel], [x for x in chart if x["dir"] == dsel]
        ok = sum(r["Temuan"] == "Cocok" for r in rows)
        show_html(kpis_html([kpi_html("Kursi Excel", str(len(excel))), kpi_html("Kotak struktur", str(len(chart))),
                             kpi_html("Cocok", str(ok)), kpi_html("Perlu dicek", str(len(rows) - ok), cls="lead")]))
        comp = []
        for lv in [l for l in SUM_LEVELS if l in levels]:
            a, b = sum(x["level"] == lv for x in excel), sum(x["level"] == lv for x in chart)
            comp.append({"Level": lv, "Excel": a, "Excel vacant": sum(x["level"] == lv and not x["key"] for x in excel),
                         "Struktur": b, "Struktur vacant": sum(x["level"] == lv and not x["key"] for x in chart), "Selisih": b - a})
        comp.append({"Level": "Total", **{k: sum(c[k] for c in comp) for k in comp[0] if k != "Level"}} if comp else {})
        show_summary_table(pd.DataFrame(comp))
        kinds = sorted({r["Temuan"] for r in rows})
        pick = st.multiselect("Jenis temuan", kinds, default=[k for k in kinds if k != "Cocok"], key=f"chk_kind_{dsel}_{month}")
        view = pd.DataFrame([r for r in rows if r["Temuan"] in pick])
        if len(view):
            st.dataframe(view, hide_index=True, width="stretch")
        elif len(rows) == ok:
            st.success("Excel dan struktur sinkron, tidak ada temuan.")
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as xw:
            pd.DataFrame(comp).to_excel(xw, sheet_name="Per Level", index=False)
            pd.DataFrame(rows).to_excel(xw, sheet_name="Temuan", index=False)
            for ws in xw.book.worksheets:
                for row in ws.iter_rows():
                    for cell in row:
                        if isinstance(cell.value, str):
                            cell.data_type = "s"
        st.download_button("Unduh hasil cek (Excel)", buf.getvalue(), f"Checker_{month}.xlsx", key="chk_dl")


def page_struktur(M, by=None):
    if not M.str:
        maint_card("Struktur vs MPP",
                   needs=["File struktur organisasi draw.io (.drawio atau .xml): kotak jabatan, nama, dan status To Be Confirmed / Confirmed Join",
                          "Unggah di halaman awal, atau lewat Pengaturan > Struktur organisasi (draw.io)"],
                   meanwhile=["Halaman Additional: daftar OB, CJ, TBC, NRR yang tercatat di Excel", "Register MPP: cari dan lihat riwayat tiap posisi",
                              "Kualitas Data: pemeriksaan yang bersumber dari Excel MPP"])
        return
    S = M.str
    dl = sorted({i["dir"] for i in S["items"]} | {b["dir"] for b in S["unmapped"] if b["dir"]})
    with panel():
        c1, c2 = st.columns([4, 1.6])
        with c1:
            panel_head("Struktur vs MPP", "Kotak di struktur organisasi dipetakan ke MPP Id. To be confirmed berarti MPP-nya belum aktif dan perlu keputusan apakah diaktifkan. Confirmed Join berarti orangnya sudah akan masuk, "
                                          "jadi harus punya kursi yang dihitung. Status berubah otomatis begitu keputusannya dicatat di log.")
            show_html(f'<p class="sub">Sumber: {esc(S["source"])}. MPP Id hasil pemetaan otomatis adalah usulan; gunakan Ganti MPP Id bila kurang tepat.</p>')
        dsel = c2.selectbox("Direktorat", ["(semua)"] + dl, key="str_dir")
        show_html(str_strip_html(M))
    level_mode_switch("str_mode")
    checker_panel(M, dsel)
    str_summary_panel(M, dsel)
    items = [i for i in S["items"] if dsel == "(semua)" or i["dir"] == dsel]
    cnt = lambda k: sum(1 for i in items if i["kind"] == k)
    tab = subnav("str_tab", [("map", "MPP × Struktur", None), ("align", "Keselarasan", None), ("tbc", "To Be Confirmed", cnt("tbc")), ("cj", "Confirmed Join", cnt("cj")),
                             ("off", "Orang di struktur, MPP Non Active", cnt("off")), ("unm", "Kotak tanpa MPP Id", len([b for b in S["unmapped"] if dsel == "(semua)" or b["dir"] == dsel]))], "map")
    if tab == "map":
        str_map(M, dsel)
    elif tab == "align":
        str_align(M, dsel)
    elif tab == "unm":
        um = [b for b in S["unmapped"] if dsel == "(semua)" or b["dir"] == dsel]
        with panel():
            panel_head(f"Kotak di struktur tanpa MPP Id ({len(um)})", "Kotak di draw.io yang belum ketemu MPP Id-nya, termasuk secondment dan external.")
            show_html(html_table(["Posisi di struktur", "Isi kotak", "Status kotak", "Direktorat"], [[Raw(f'<b>{esc(b["pos"])}</b>'), b["label"], b["status"], Raw(f'<span class="muted">{esc(b["dir"])}</span>')] for b in um], maxh=560))
    else:
        meta = {"tbc": ("To be confirmed", "Sudah di-request dan sedang proses rekrutmen, belum offering, dan Non Active di baseline. Tandai TBC di MPP, jadikan Active bila disetujui, atau catat bahwa tidak diaktifkan."),
                "cj": ("Confirmed Join", "Orang yang sudah pasti masuk. Bila kursinya sudah ada di baseline cukup diisi saat join. Bila belum, tandai CJ di MPP, lalu jadikan Active bila disetujui."),
                "off": ("Orang di struktur, MPP Non Active", f"Nama ada di struktur organisasi, tetapi MPP Id-nya Non Active sejak {M.mlabel(M.ref)}. Perlu dipastikan apakah posisinya memang berakhir (misalnya outsource) atau harus diperpanjang.")}[tab]
        str_section(M, tab, meta[0], meta[1], items, by)


def str_map(M, dsel):
    S = M.str
    rows_x = [x for x in str_x_rows(M) if dsel == "(semua)" or x["dir"] == dsel]
    RK, CK = ["TBC", "CJ"], ["Filled", "Vacant", "CJ", "OB", "TBC", "NRR", "ADEN", "LS", "OS", "CO", "PC", "AT", "Not Active", "Belum ada MPP Id"]
    G = {}
    for x in rows_x:
        G.setdefault(x["sk"], {})
        G[x["sk"]][x["ms"]] = G[x["sk"]].get(x["ms"], 0) + 1
    cols = [c for c in CK if any(x["ms"] == c for x in rows_x)]
    with panel():
        panel_head(f"Status di struktur × status di MPP, {M.mlabel(M.month)}",
                   "Baris adalah status di struktur draw.io, kolom adalah isi MPP di bulan itu. Contoh: baris TBC kolom CJ berarti posisi yang di struktur masih TBC tetapi di MPP sudah diberi kode CJ.")
        trs = [[r_] + [G[r_].get(c, 0) or Raw('<span class="muted">–</span>') for c in cols] + [Raw(f"<b>{sum(G[r_].values())}</b>")] for r_ in RK if r_ in G]
        show_html(html_table(["Di struktur"] + cols + ["Total"], trs, num=set(range(1, len(cols) + 2)), empty="Tidak ada TBC / CJ di struktur."))
    ai = M.mi(M.month)
    base = []
    for r in M.cur:
        if r.f[ai] != "1" and not (M.has_extra(r) and r.f[ai] in EXTRA):
            continue
        d = M.g(r, "Directorate")
        if dsel != "(semua)" and d != dsel:
            continue
        pres = M.presence_of(r.key) or []
        nm = M.g(r, "Incumbent Name")
        person = M.status_of(r) == "terisi"
        labels = [b.get("label") for b in pres if b.get("label")]
        if not pres:
            cat = "none"
        elif person and not any(E_name(nm, l) for l in labels):
            cat = "namediff"
        elif (not person) and any(l and not re.match(r"^(vacant|labou?r supply|to be confirmed)", l, re.I) and not l.startswith("(") for l in labels):
            cat = "strfilled"
        else:
            cat = "ok"
        base.append({"cat": cat, "key": r.key, "pos": M.g(r, "Position"), "dir": d, "lvl": M.g(r, "Category 2"), "mst": E_STATUS(M, r), "mnm": nm, "mid": M.g(r, "Incumbent ID"),
                     "spos": "; ".join(b["pos"] for b in pres), "snm": "; ".join(b.get("label", "") for b in pres), "sst": "; ".join(b.get("status", "") for b in pres)})
    for b in S["unmapped"]:
        if dsel == "(semua)" or b["dir"] == dsel:
            base.append({"cat": "only", "key": "", "pos": "", "dir": b["dir"], "lvl": "", "mst": "", "mnm": "", "mid": "", "spos": b["pos"], "snm": b.get("label", ""), "sst": b.get("status", "")})
    CAT = {"ok": ("Selaras", "p-ok"), "namediff": ("Nama berbeda", "p-warn"), "strfilled": ("Struktur terisi, MPP vacant", "p-warn"), "none": ("Tidak ada kotak di struktur", "p-bad"), "only": ("Hanya di struktur", "p-info")}
    cnt = {k: sum(1 for x in base if x["cat"] == k) for k in CAT}
    with panel():
        panel_head(f"Mapping MPP × Struktur, {M.mlabel(M.month)}", "Setiap MPP Id yang dihitung dibandingkan dengan kotak di struktur draw.io, ditambah kotak yang hanya ada di struktur. Data Portal belum tersedia (under maintenance).")
        mini_maint("Kolom dan kelompok Portal", "export Portal karyawan")
        c1, c2 = st.columns([4, 2])
        sel = c1.pills("Hasil", list(CAT), selection_mode="single", format_func=lambda k: f"{CAT[k][0]} {fmt(cnt[k])}", key="map_cat")
        q = c2.text_input("Cari", key="map_q", placeholder="MPP Id, nama, posisi").strip().lower()
        F = [x for x in base if (not sel or x["cat"] == sel) and (not q or q in " ".join(str(v) for v in x.values()).lower())]
        trs = [[pill(*CAT[x["cat"]]), Raw(f'<span class="mono">{esc(x["key"]) or "–"}</span>'), Raw(f'<b>{esc(x["pos"]) or "–"}</b><div class="muted" style="font-size:12px">{esc(x["dir"])}{" · " + esc(x["lvl"]) if x["lvl"] else ""}</div>'),
                x["mst"] or "–", Raw(esc(x["mnm"]) + (f'<div class="mono muted">{esc(x["mid"])}</div>' if x["mid"] else "")), x["spos"] or "–", x["snm"] or "–"] for x in F[:500]]
        show_html(html_table(["Hasil", "MPP Id", "Posisi di MPP", "Status MPP", "Karyawan di MPP", "Kotak di struktur", "Nama di struktur"], trs, maxh=600, empty="Tidak ada baris."))
        if len(F) > 500:
            show_html(f'<p class="sub">Menampilkan 500 dari {fmt(len(F))} baris. Unduh untuk semuanya.</p>')
        df = pd.DataFrame([{"Hasil": CAT[x["cat"]][0], "MPP Id": x["key"], "Directorate": x["dir"], "Category 2": x["lvl"], "Position (MPP)": x["pos"], f"Status MPP {M.month}": x["mst"],
                            "Incumbent Name (MPP)": x["mnm"], "Incumbent ID": x["mid"], "Kotak di struktur": x["spos"], "Status di struktur": x["sst"], "Nama di struktur": x["snm"]} for x in F])
        if not df.empty:
            b = io.BytesIO()
            df.to_excel(b, index=False, sheet_name="Mapping")
            st.download_button("Unduh mapping", b.getvalue(), f"MPP_x_Struktur_{M.month}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="map_dl")


def E_name(a, b):
    return name_match(a, b)


def E_STATUS(M, r):
    c = r.f[M.mi(M.month)]
    if c == "1":
        return "Vacant" if M.status_of(r) == "vacant" else "Filled"
    return CODES[c][0] if c in CODES else "Not Active"


def str_align(M, dsel):
    S = M.str
    ai = M.mi(M.month)
    agg = {}
    g = lambda d: agg.setdefault(d, {"m": 0, "s": 0, "no": [], "box": []})
    for r in M.cur:
        if r.f[ai] != "1":
            continue
        d = M.g(r, "Directorate")
        o = g(d)
        o["m"] += 1
        if M.presence_of(r.key):
            o["s"] += 1
        else:
            o["no"].append(r)
    for b in S["unmapped"]:
        g(b["dir"] or "(tanpa direktorat)")["box"].append(b)
    ks = [k for k in sorted(agg, key=lambda k: -agg[k]["m"]) if (agg[k]["m"] or agg[k]["box"]) and (dsel == "(semua)" or k == dsel)]
    T = {k: sum(agg[d][k] if k in ("m", "s") else len(agg[d][k]) for d in ks) for k in ("m", "s", "no", "box")}
    pct = lambda a, b: f"{round(a / b * 100)}%" if b else "–"
    with panel():
        panel_head(f"Keselarasan MPP dan struktur organisasi, {M.mlabel(M.month)}", "MPP Id yang dihitung dibandingkan dengan kotak di struktur draw.io. Kotak berisi nama dicocokkan lewat nama karyawan; kotak vacant lewat judul posisi di direktorat yang sama (usulan, bisa dikoreksi).")
        trs = [[k, agg[k]["m"], agg[k]["s"], len(agg[k]["no"]) or "–", len(agg[k]["box"]) or "–", Raw(f"<b>{pct(agg[k]['s'], agg[k]['m'])}</b>")] for k in ks]
        trs.append([Raw("<b>Total</b>"), T["m"], T["s"], T["no"], T["box"], Raw(f"<b>{pct(T['s'], T['m'])}</b>")])
        show_html(html_table(["Direktorat", "MPP dihitung", "Ada di struktur", "MPP tidak di struktur", "Kotak struktur tanpa MPP", "Selaras"], trs, num={1, 2, 3, 4, 5}))
        allno = [r for k in ks for r in agg[k]["no"]]
        allbox = [b for k in ks for b in agg[k]["box"]]
        h = (f'<details class="dq" style="margin-top:10px"><summary><span class="c">{len(allno)}</span><span class="t"><b>Ada di MPP, tidak ada di struktur</b><small>MPP Id dihitung tetapi tidak ditemukan kotaknya di draw.io.</small></span></summary>'
             f'<div class="body">{html_table(["MPP Id", "Posisi", "Direktorat", "Karyawan"], [[Raw(f"<span class=mono>{esc(r.key)}</span>"), M.g(r, "Position"), Raw(f"<span class=muted>{esc(M.g(r, DIRCOL))}</span>"), M.g(r, "Incumbent Name")] for r in allno], maxh=340)}</div></details>'
             f'<details class="dq" style="margin-top:8px"><summary><span class="c">{len(allbox)}</span><span class="t"><b>Ada di struktur, tidak ada di MPP</b><small>Kotak di draw.io yang belum ketemu MPP Id-nya, termasuk secondment dan external.</small></span></summary>'
             f'<div class="body">{html_table(["Posisi di struktur", "Isi kotak", "Status kotak", "Direktorat"], [[b["pos"], b.get("label", ""), b.get("status", ""), b["dir"]] for b in allbox], maxh=340)}</div></details>')
        show_html(h)


# ----------------------------------------------------------------------------
# Komponen UI kecil
# ----------------------------------------------------------------------------



def kpi(col, label, value, desc="", lead=False, color=None):
    col.markdown(kpis_html([kpi_html(label, value, desc, "lead" if lead else "", extra_style=f"color:{color}" if color else "")]), unsafe_allow_html=True)


def tl_html(M, f):
    cells = []
    for i, ch in enumerate(f):
        cls, lab = ("seg-on", "Active") if ch == "1" else (("seg-" + ch, CODES[ch][1]) if ch in CODES else (("seg-frz", "Non Active (freeze)") if ch == "0" else ("", "Non Active")))
        cells.append(f'<span class="{cls}" title="{M.mlabel(M.months[i])}: {lab}"></span>')
    return f'<div class="tl">{"".join(cells)}</div><div class="sub">{M.mlabel(M.months[0])} → {M.mlabel(M.months[-1])}</div>'


def legend_html():
    items = [("seg-on", "Active (angka 1)")] + [("seg-" + k, v[1].split(" (")[0]) for k, v in CODES.items()]
    return '<div class="legend sq">' + "".join(f'<span><i class="{c}"></i>{esc(l)}</span>' for c, l in items) + "</div>"


def select_df(df, key, height=420):
    """Tampilkan dataframe dengan pilih-satu-baris; kembalikan index terpilih atau None."""
    if df.empty:
        st.info("Tidak ada data.")
        return None
    ev = st.dataframe(df, key=key, on_select="rerun", selection_mode="single-row", hide_index=True,
                      width="stretch", height=min(height, 38 + 35 * len(df)))
    rows = ev.selection.rows if ev and ev.selection else []
    return rows[0] if rows else None


def df_show(df, height=380):
    if df.empty:
        st.info("Tidak ada data.")
    else:
        st.dataframe(df, hide_index=True, width="stretch", height=min(height, 38 + 35 * len(df)))


def row_label(M, k):
    r = M.by_key.get(k)
    return f"{k} · {M.g(r, 'Position')} · {M.g(r, 'Incumbent Name')}" if r else k


def rows_df(M, rows, extra=None):
    out = []
    for r in rows:
        d = {"MPP Id": r.key, "Posisi": M.g(r, "Position"), "Direktorat": M.g(r, "Directorate"), "Level": M.g(r, "Category 2"),
             "Karyawan": M.g(r, "Incumbent Name"), "Incumbent ID": M.g(r, "Incumbent ID"), "Status": STATUS_LABEL[M.status_of(r)],
             "Kategori": M.kat(r)}
        if extra:
            d.update(extra(r))
        out.append(d)
    return pd.DataFrame(out)


def month_select(M, label, key, default=None):
    opts = M.months
    idx = opts.index(default) if default in opts else 0
    return st.selectbox(label, opts, index=idx, key=key, format_func=lambda m: "Nov–Des 2026 (saat ini)" if m == "2026-12" else M.mlabel(m))


# ----------------------------------------------------------------------------
# Ringkasan
# ----------------------------------------------------------------------------





def gap_df(M, G):
    rows = []
    for it in G["all"]:
        if it["kind"] == "xls":
            rows.append({"Jenis": f'{CODES[it["code"]][0]} · {CODES[it["code"]][2]}', "Posisi": it["pos"], "Orang": it["label"], "Direktorat": it["dir"],
                         "MPP Id": it["k"], "Status": f'kode {CODES[it["code"]][0]} di MPP' + (f' · pakai MPP pinjaman {it["loan"]["e"]["mpp"]}' if it.get("loan") else "")})
        elif it["kind"] == "loan":
            rows.append({"Jenis": "Additional (pakai MPP pinjaman)", "Posisi": it["pos"], "Orang": it["label"], "Direktorat": it["dir"],
                         "MPP Id": it["k"] or "NRR", "Status": f'duduk di MPP {it["host"]}'})
        else:
            k, _ = M.str_row(it)
            rows.append({"Jenis": "CJ · Confirmed Join (struktur)" if it["kind"] == "cj" else "TBC · To Be Confirmed (struktur)", "Posisi": it["pos"],
                         "Orang": it.get("label") if it["kind"] == "cj" else "", "Direktorat": it["dir"], "MPP Id": k or "belum ada", "Status": M.str_status(it)[0]})
    return pd.DataFrame(rows)


def add_df(M):
    rows = []
    for r in [r for r in M.cur if M.is_add(r)]:
        ev = [e for e in r.ev if not e.get("void") and e["type"] in ("baru", "unfreeze", "perpanjang")]
        e = ev[-1] if ev else {}
        a, b = r.f.find("1", M.mi(M.ref)), r.f.rfind("1")
        rows.append({"MPP Id": r.key, "Posisi": M.g(r, "Position"), "Direktorat": M.g(r, "Directorate"),
                     "Jenis": TYPE_CAT.get(e.get("type"), ""), "Dihitung": "–" if a < 0 else f"{M.mshort(M.months[a])} s.d. {M.mshort(M.months[b])}",
                     "Alasan dan dasar": (e.get("reason") or "") + (f' · {e["ref"]}' if e.get("ref") else "")})
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------
# Analisis (cari satu / banyak)
# ----------------------------------------------------------------------------



def page_analisis(M):
    st.subheader("Analisis: cari orang atau role")
    mode = st.radio("Mode", ["Satu pencarian", "Banyak sekaligus"], horizontal=True, label_visibility="collapsed")
    if mode == "Satu pencarian":
        q = st.text_input("Ketik nama, MDA ID, MPP Id, atau role", key="an_q", placeholder="mis. Hisham, MDA0540, 689, OHS Coordinator")
        if not q.strip():
            st.info("Masukkan kata kunci untuk mulai mencari.")
            return
        rows = M.find_rows(q)
        port = M.find_portal(q)
        if not rows and not port:
            st.warning("Tidak ada hasil.")
            return
        if rows:
            st.caption(f"{len(rows)} baris MPP cocok" + (f" · {len(port)} karyawan di Portal" if port else ""))
            ai_ = M.mi(M.month)
            reps, seen_ = [], {}
            for r_ in rows:                      # satu baris per orang: utamakan baris yang Active di bulan terpilih
                pk_ = M.g(r_, "Incumbent ID") if re.match(r"^[A-Z]{3}\d{3,}", M.g(r_, "Incumbent ID")) else "mpp:" + r_.key
                if pk_ not in seen_:
                    seen_[pk_] = len(reps)
                    reps.append(r_)
                elif r_.f[ai_] == "1" and reps[seen_[pk_]].f[ai_] != "1":
                    reps[seen_[pk_]] = r_
            df = rows_df(M, reps, lambda r: {"Active bulan ini": "ya" if r.f[ai_] == "1" else "tidak"})
            idx = 0 if len(reps) == 1 else select_df(df, "an_sel", 300)
            if len(reps) > 1:
                st.caption(f"{len(reps)} orang atau posisi berbeda. Pilih satu untuk melihat profil lengkap.")
            if idx is not None:
                st.divider()
                profile(M, reps[idx])
            else:
                st.caption("Pilih satu baris untuk melihat profil lengkap.")
        if port:
            with st.expander(f"Hasil di Portal ({len(port)})", expanded=not rows):
                df_show(pd.DataFrame(port, columns=M.portal["cols"]).head(200), 300)
    else:
        txt = st.text_area("Tempel daftar (satu per baris): nama, MDA ID, MPP Id, atau role", height=150)
        up = st.file_uploader("…atau unggah Excel / CSV (kolom pertama dipakai)", type=["xlsx", "xls", "csv"])
        toks = [t.strip() for t in txt.splitlines() if t.strip()]
        if up is not None:
            try:
                d0 = pd.read_csv(up, header=None) if up.name.lower().endswith(".csv") else pd.read_excel(up, header=None)
                toks += [s(x) for x in d0.iloc[:, 0].tolist() if s(x)]
            except Exception as ex:
                st.error(f"File tidak bisa dibaca: {ex}")
        if not toks:
            return
        out = []
        for t in toks:
            rows = M.find_rows(t)
            if not rows:
                pp = M.find_portal(t)
                out.append({"Kata kunci": t, "Hasil": f"{len(pp)} di Portal saja" if pp else "tidak ditemukan", "MPP Id": "", "Posisi": "", "Nama": "", "Status": "", "Portal": pp and M.portal_label(s(pp[0][0])) or ""})
                continue
            for r in rows[:5]:
                out.append({"Kata kunci": t, "Hasil": f"{len(rows)} cocok", "MPP Id": r.key, "Posisi": M.g(r, "Position"), "Nama": M.g(r, "Incumbent Name"),
                            "Status": STATUS_LABEL[M.status_of(r)] + (" · Active" if r.f[M.mi(M.month)] == "1" else " · Non Active"),
                            "Portal": M.portal_label(M.g(r, "Incumbent ID"))})
        df = pd.DataFrame(out)
        if not M.portal:
            df = df.drop(columns="Portal")
        df_show(df, 500)
        st.download_button("Unduh hasil (CSV)", df.to_csv(index=False).encode("utf-8-sig"), "hasil_pencarian.csv", "text/csv")


# ----------------------------------------------------------------------------
# Analitik (pivot)
# ----------------------------------------------------------------------------
def page_analitik(M):
    st.subheader("Analitik: pivot fleksibel")
    L, sm = M.an_items()
    stl = dict(AN_ST)
    c1, c2, c3 = st.columns(3)
    mth = month_select(M, "Bulan", "an_m", M.month)
    dims = dict(AN_DIMS)
    row = c2.selectbox("Baris", list(dims), format_func=lambda x: dims[x], key="an_row")
    colopts = ["_st", "_none", "_mon"] + list(dims)
    colnames = {"_st": "Status (Filled, Vacant, CJ, …)", "_none": "Total saja", "_mon": "Per bulan"} | dims
    col = c3.selectbox("Kolom", colopts, format_func=lambda x: colnames[x], key="an_col")
    f1, f2, f3 = st.columns(3)
    sts = f1.multiselect("Status yang dihitung", [k for k, _ in AN_ST], default=["F", "V", "J", "Js", "B", "Bs", "M", "R"], format_func=lambda x: stl[x], key="an_st")
    locs = sorted({M.an_val(it, "Work Location") for it in L})
    loc = f2.selectbox("Lokasi kerja", ["(semua)"] + locs, key="an_loc")
    drs = sorted({M.an_val(it, "Directorate") for it in L})
    dr = f3.selectbox("Direktorat", ["(semua)"] + drs, key="an_dir")
    stset = set(sts)
    months = [mm for mm in M.months if M.mi(mm) >= M.mi("2026-12")]

    def cols_of(it):
        if col == "_mon":
            return [mm for mm in months if M.an_state(it, sm, mm) in stset]
        sx = M.an_state(it, sm, mth)
        if sx not in stset:
            return []
        if col == "_none":
            return ["Total"]
        if col == "_st":
            return [stl[sx]]
        return [M.an_val(it, col)]

    G, CT, match = {}, {}, []
    for it in L:
        if loc != "(semua)" and M.an_val(it, "Work Location") != loc:
            continue
        if dr != "(semua)" and M.an_val(it, "Directorate") != dr:
            continue
        cs = cols_of(it)
        if not cs:
            continue
        match.append((it, cs))
        rv = M.an_val(it, row)
        g = G.setdefault(rv, {})
        for c in cs:
            g[c] = g.get(c, 0) + 1
            CT[c] = CT.get(c, 0) + 1
    if not G:
        st.info("Tidak ada data untuk kombinasi ini.")
        return
    if col == "_mon":
        cols = [mm for mm in months if mm in CT]
    elif col == "_st":
        cols = [x for _, x in AN_ST if x in CT]
    elif col == "Category 2":
        o = M.all_levels()
        cols = sorted(CT, key=lambda x: o.index(x) if x in o else 99)
    else:
        cols = sorted(CT, key=lambda x: -CT[x])
    rows = sorted(G, key=(lambda x: (M.all_levels().index(x) if x in M.all_levels() else 99)) if row == "Category 2" else (lambda x: -sum(G[x].values())))
    data = [{dims[row]: rv, **{(M.mlabel(c) if col == "_mon" else c): G[rv].get(c, 0) for c in cols}, "Total": sum(G[rv].values())} for rv in rows]
    df = pd.DataFrame(data)
    tot = {dims[row]: "Total", **{(M.mlabel(c) if col == "_mon" else c): CT[c] for c in cols}, "Total": sum(CT.values())}
    if col == "_mon":
        tot["Total"] = ""
        df = df.drop(columns="Total")
        tot.pop("Total")
    st.dataframe(pd.concat([df, pd.DataFrame([tot])], ignore_index=True), hide_index=True, width="stretch", height=min(560, 38 + 35 * (len(df) + 1)))
    with st.expander("Detail sel"):
        d1, d2 = st.columns(2)
        rv = d1.selectbox("Baris", ["(semua)"] + rows, key="an_drv")
        cv = d2.selectbox("Kolom", ["(semua)"] + cols, key="an_dcv", format_func=lambda x: M.mlabel(x) if col == "_mon" and x != "(semua)" else x)
        det = [it for it, cs in match if (rv == "(semua)" or M.an_val(it, row) == rv) and (cv == "(semua)" or cv in cs)]
        out = [{"MPP Id": it["r"].key if it["r"] else "–", "Directorate": M.an_val(it, "Directorate"), "Division": M.an_val(it, "Division"), "Position": M.an_val(it, "Position"),
                "Level": M.an_val(it, "Category 2"), "Lokasi": M.an_val(it, "Work Location"), "Incumbent ID": M.an_val(it, "Incumbent ID") if it["r"] else "",
                "Nama": M.an_val(it, "Incumbent Name"), "Status": stl[M.an_state(it, sm, mth)]} for it in det]
        st.caption(f"{len(out)} posisi")
        df2 = pd.DataFrame(out)
        df_show(df2, 400)
        if not df2.empty:
            st.download_button("Unduh daftar (CSV)", df2.to_csv(index=False).encode("utf-8-sig"), "analitik_detail.csv", "text/csv")


# ----------------------------------------------------------------------------
# Update MPP
# ----------------------------------------------------------------------------
def events_df(M, evs):
    out = []
    for e in evs:
        g, l = M.movement_of(e)
        r = M.by_key.get(e.get("mpp"))
        out.append({"Efektif": e.get("eff") or str(e["at"])[:10], "Dicatat": str(e["at"])[:16].replace("T", " "), "MPP Id": e.get("mpp") or "–",
                    "Posisi": M.g(r, "Position") if r else (e.get("person") or {}).get("pos", ""), "Pergerakan": g, "Detail": l,
                    "Alasan dan dasar": (e.get("reason") or "") + (f' · {e["ref"]}' if e.get("ref") else ""), "Oleh": e.get("by") or "–",
                    "Status": "dibatalkan" if e.get("void") else "", "_id": e["id"]})
    return pd.DataFrame(out)


def month_to(M, label, key, default="(sampai akhir)"):
    v = st.selectbox(label, ["(sampai akhir)"] + M.months, key=key, format_func=lambda m: m if m.startswith("(") else M.mlabel(m))
    return None if v.startswith("(") else v


def form_fields(M, r, t, by):
    """Render field spesifik jenis perubahan di dalam st.form; kembalikan dict nilai."""
    f = {}
    default_i = M.mi(M.month)
    mopt = M.months

    def mfrom(label="Mulai bulan", key="f_from"):
        return st.selectbox(label, mopt, index=max(0, default_i), key=key, format_func=M.mlabel)

    def mto(label="Sampai bulan (opsional)", key="f_to"):
        v = st.selectbox(label, ["(sampai akhir)"] + mopt, key=key, format_func=lambda m: m if m.startswith("(") else M.mlabel(m))
        return None if v.startswith("(") else v

    pre = st.session_state
    if t == "isi":
        a, b = st.columns(2)
        f["id"] = a.text_input("Incumbent ID (MDA…)", value=pre.pop("pre_id", ""))
        f["name"] = b.text_input("Nama karyawan", value=pre.pop("pre_name", ""))
        c, d = st.columns(2)
        doj = c.date_input("Tanggal join", value=None)
        f["doj"] = doj.isoformat() if doj else None
        cur_es = M.g(r, "Employment Status")
        f["es"] = d.selectbox("Status kepegawaian", ([cur_es] if cur_es and cur_es not in EMP_STATUS else []) + EMP_STATUS, index=0 if not cur_es else None)
        mv = st.text_input("Kosongkan MPP Id lain karena orangnya pindah ke sini (pisahkan koma, opsional)")
        f["move_keys"] = [x.strip() for x in mv.split(",") if x.strip()]
    elif t == "kosong":
        _ex = st.session_state.pop("pre_exit", None)
        f["exit"] = st.selectbox("Alasan keluar", EXIT_REASONS, index=EXIT_REASONS.index(_ex) if _ex in EXIT_REASONS else 0)
    elif t in ("promosi", "rotasi"):
        f["dest"] = st.text_input("MPP Id tujuan (opsional)", help="Isi supaya karyawannya langsung tercatat di posisi barunya.")
    elif t == "status":
        f["new_status"] = st.selectbox("Status baru", EMP_STATUS)
    elif t in ("freeze", "unfreeze", "perpanjang", "tbc"):
        a, b = st.columns(2)
        with a:
            f["from"] = mfrom()
        with b:
            f["to"] = mto()
        if t == "perpanjang":
            f["ls_to_mda"] = st.checkbox("Ubah Labour Supply menjadi MDA (Sources = MDA)")
    elif t == "akhiri":
        f["why"] = st.selectbox("Alasan / tujuan", END_REASONS)
        f["from"] = mfrom("Berhenti dihitung mulai bulan")
    elif t == "angka":
        a, b, c = st.columns(3)
        with a:
            f["from"] = mfrom()
        with b:
            f["to"] = mto()
        opts = {"1": "1 (dihitung dan digaji)", ".": "Hapus (Non Active)"} | {k: f"{v[0]} · {v[2]}" for k, v in CODES.items()}
        f["num"] = c.selectbox("Isi sel", list(opts), format_func=lambda x: opts[x])
    elif t == "ubah":
        a, b = st.columns(2)
        f["field"] = a.selectbox("Field", EDIT_FIELDS)
        f["value"] = b.text_input("Nilai baru")
    elif t == "catatan":
        f["todo"] = st.checkbox("Tandai sebagai tindak lanjut (to-do)")
    elif t == "pinjam":
        a, b = st.columns(2)
        f["name"] = a.text_input("Nama orang yang memakai kursi")
        f["id"] = b.text_input("Employee ID (jika ada)")
        c, d = st.columns(2)
        f["role"] = c.text_input("Role yang sebenarnya")
        f["borrower"] = d.text_input("MPP Id role asli (kosong = NRR)")
        e1, e2 = st.columns(2)
        f["grade"] = e1.text_input("Grade orangnya")
        f["until"] = e2.text_input("Sampai bulan (YYYY-MM, opsional)")
    elif t == "kembali":
        lo = M.loan_of(r.key)
        if lo:
            st.info(f"Pinjaman aktif: {lo['L'].get('name')} untuk {lo['L'].get('role') or 'role lain'}")
        f["outcome"] = st.selectbox("Pinjaman berakhir karena", ["approved", "permanent", "left"],
                                    format_func=lambda x: {"approved": "Additional disetujui (pindah ke MPP Id aslinya)", "permanent": "Kursi dialihkan permanen", "left": "Orang keluar, kursi kembali vacant"}[x])
    elif t == "cj":
        a, b = st.columns(2)
        f["cj_name"] = a.text_input("Nama yang akan join", value=pre.pop("pre_name", ""))
        cd = b.date_input("Rencana join", value=None)
        f["cj_date"] = cd.isoformat() if cd else ""
        c, d = st.columns(2)
        with c:
            f["from"] = mfrom()
        with d:
            f["to"] = mto()
    return f


def page_update(M, by):
    st.subheader("Update MPP")
    tabs = st.tabs(["Catat perubahan", "Role baru (NRR)", "Resign karyawan", "Unggah massal", "Usulan"])
    keys = [r.key for r in M.cur]
    with tabs[0]:
        types = [t for t in TYPE_LABEL if t not in ("baru", "resign")]
        a, b = st.columns([2, 1])
        key = a.selectbox("MPP Id", keys, key="upd_key", format_func=lambda k: row_label(M, k))
        t = b.selectbox("Jenis perubahan", types, key="upd_type", format_func=lambda x: f"{TYPE_CAT[x]} · {TYPE_LABEL[x]}")
        r = M.by_key[key]
        st.caption(TYPE_DESC[t])
        lo = M.loan_of(key)
        st.markdown(f"**{M.g(r, 'Position')}** · {M.g(r, 'Directorate')} · {M.g(r, 'Category 2')} · "
                    f"{pill(STATUS_LABEL[M.status_of(r)], 'p-ok' if M.status_of(r) == 'terisi' else 'p-warn')} {M.g(r, 'Incumbent Name')} {M.kat(r) and pill(M.kat(r), 'p-add')}"
                    + (pill("pinjaman aktif", "p-warn") if lo else ""), unsafe_allow_html=True)
        st.markdown(tl_html(M, r.f), unsafe_allow_html=True)
        with st.form("upd_form", clear_on_submit=True):
            f = form_fields(M, r, t, by)
            c1, c2, c3 = st.columns([1, 2, 2])
            eff = c1.date_input("Tanggal efektif", value=date.today())
            f["eff"] = eff.isoformat()
            f["reason"] = c2.text_input("Alasan / catatan")
            f["ref"] = c3.text_input("Dasar / referensi (no. surat, tiket, dll)")
            ok = st.form_submit_button("Simpan perubahan", type="primary")
        if ok:
            evs, err = make_events(M, r, t, f, by)
            if err:
                st.error(err)
            else:
                save_events(evs)
                st.toast(f"{len(evs)} perubahan tersimpan")
                st.rerun()
        hist = [e for e in r.ev]
        if hist:
            st.markdown("##### Riwayat MPP ini")
            hist_ui(M, sorted(hist, key=lambda e: str(e["at"]), reverse=True), by, "upd_h")

    with tabs[1]:
        st.caption(TYPE_DESC["baru"])
        with st.form("nrr_form", clear_on_submit=True):
            f = {}
            a, b = st.columns(2)
            f["Position"] = a.text_input("Judul posisi", value=st.session_state.pop("pre_nrr_pos", ""))
            _dd = st.session_state.pop("pre_nrr_dir", None)
            f["Directorate"] = b.selectbox("Direktorat", M.dirs(), index=M.dirs().index(_dd) if _dd in M.dirs() else 0)
            c, d, e_ = st.columns(3)
            f["Sub-Directorate"] = c.text_input("Sub-Directorate")
            f["Division"] = d.text_input("Division")
            f["Department"] = e_.text_input("Department")
            g1, g2, g3, g4 = st.columns(4)
            f["Section"] = g1.text_input("Section")
            f["Category 2"] = g2.selectbox("Level", M.all_levels())
            f["Grade"] = g3.text_input("Grade")
            f["Work Location"] = g4.text_input("Lokasi kerja")
            f["from"] = st.selectbox("Mulai bulan", M.months, index=max(0, M.mi(M.month)), format_func=M.mlabel, key="nrr_from")
            f["reason"] = st.text_input("Alasan")
            f["ref"] = st.text_input("Dasar / referensi")
            ok = st.form_submit_button("Buat MPP Id (NRR)", type="primary")
        if ok:
            evs, err = make_new_role(M, f, by)
            if err:
                st.error(err)
            else:
                save_events(evs)
                st.success(f"MPP Id {evs[0]['mpp']} dibuat dengan kode NRR.")
                st.rerun()

    with tabs[2]:
        st.caption(TYPE_DESC["resign"])
        with st.form("resign_form", clear_on_submit=True):
            a, b, c = st.columns(3)
            f = {"id": a.text_input("Employee ID"), "name": b.text_input("Nama"), "pos": c.text_input("Posisi")}
            d, e_ = st.columns(2)
            f["eff"] = d.date_input("Tanggal efektif", value=date.today()).isoformat()
            f["reason"] = e_.text_input("Catatan")
            ok = st.form_submit_button("Catat resign", type="primary")
        if ok:
            evs, err = make_resign(M, f, by)
            if err:
                st.error(err)
            else:
                save_events(evs)
                st.rerun()

    with tabs[3]:
        bulk_tab(M, by)
    with tabs[4]:
        usulan_tab(M, by)


def hist_ui(M, evs, by, key):
    df = events_df(M, evs)
    idx = select_df(df.drop(columns="_id"), key, 260)
    if idx is not None and not evs[idx].get("void"):
        st.button("Batalkan perubahan terpilih", key=f"{key}_void",
                  on_click=lambda i=evs[idx]["id"]: void_event(i, by), help="Perubahan tetap terlihat di log, hanya tidak dihitung lagi.")


BULK_TYPES = {"isi": "id, name", "kosong": "value = alasan keluar", "status": "value = status baru", "freeze": "from, to", "unfreeze": "from, to",
              "akhiri": "from, value = alasan (mis. Move to Outsource (OS))", "angka": "from, to, value (1, ., S, A, O, …)", "catatan": "reason", "tbc": "from, to"}


def bulk_tab(M, by):
    st.caption("Catat banyak perubahan sekaligus dari Excel / CSV. Setiap baris menjadi satu perubahan di log.")
    tpl = pd.DataFrame([{"mpp": "689", "type": "isi", "eff": date.today().isoformat(), "reason": "Join", "ref": "", "id": "MDA0999", "name": "Nama Baru", "from": "", "to": "", "value": ""},
                        {"mpp": "700", "type": "freeze", "eff": date.today().isoformat(), "reason": "Menunggu keputusan", "ref": "", "id": "", "name": "", "from": "2027-03", "to": "", "value": ""}])
    buf = io.BytesIO()
    tpl.to_excel(buf, index=False)
    st.download_button("Unduh template", buf.getvalue(), "template_update_massal.xlsx")
    st.caption("Jenis yang didukung: " + " · ".join(f"**{k}** ({v})" for k, v in BULK_TYPES.items()))
    up = st.file_uploader("Unggah file", type=["xlsx", "csv"], key="bulk_up")
    if not up:
        return
    df = (pd.read_csv(up, dtype=str) if up.name.lower().endswith(".csv") else pd.read_excel(up, dtype=str)).fillna("")
    res, allev = [], []
    for i, rw in df.iterrows():
        k, t = s(rw.get("mpp")), s(rw.get("type")).lower()
        r = M.by_key.get(k)
        if not r or t not in BULK_TYPES:
            res.append({"Baris": i + 2, "MPP Id": k, "Jenis": t, "Hasil": "MPP Id atau jenis tidak dikenal"})
            continue
        f = {"eff": s(rw.get("eff")) or None, "reason": s(rw.get("reason")), "ref": s(rw.get("ref")), "id": s(rw.get("id")), "name": s(rw.get("name")),
             "from": s(rw.get("from")) or M.month, "to": s(rw.get("to")) or None, "exit": s(rw.get("value")) or "Lainnya", "new_status": s(rw.get("value")),
             "why": s(rw.get("value")) or "Lainnya", "num": s(rw.get("value")) or "1"}
        if t == "angka" and f["num"] not in (["1", "."] + list(CODES)):
            res.append({"Baris": i + 2, "MPP Id": k, "Jenis": t, "Hasil": "value tidak valid"})
            continue
        evs, err = make_events(M, r, t, f, by)
        res.append({"Baris": i + 2, "MPP Id": k, "Jenis": t, "Hasil": err or "OK"})
        allev += evs
    df_show(pd.DataFrame(res), 360)
    bad = sum(1 for x in res if x["Hasil"] != "OK")
    if bad:
        st.error(f"{bad} baris bermasalah. Perbaiki file lalu unggah ulang.")
    elif allev and st.button(f"Simpan {len(allev)} perubahan", type="primary"):
        save_events(allev)
        st.rerun()


def usulan_tab(M, by):
    st.caption("Simpan usulan perubahan MPP dari dokumen, diskusikan, lalu catat keputusannya. Analisis AI bersifat opsional (butuh ANTHROPIC_API_KEY).")
    us = db("usulan", [])
    with st.expander("Usulan baru", expanded=not us):
        title = st.text_input("Judul usulan", key="us_title")
        note = st.text_area("Catatan pengusul", key="us_note", height=80)
        file = st.file_uploader("Dokumen usulan", type=["txt", "md", "csv", "xlsx", "docx", "pdf"], key="us_file")
        text = ""
        if file is not None:
            text = extract_text(file)
            st.text_area("Isi dokumen (terbaca)", text[:6000], height=160, disabled=True)
        if st.button("Simpan usulan", type="primary") and title.strip():
            us.insert(0, {"id": uuid.uuid4().hex[:10], "title": title.strip(), "note": note, "text": text, "by": by, "at": datetime.now().isoformat(timespec="seconds"),
                          "status": "diskusi", "komentar": [], "ai": ""})
            db_set("usulan", us)
            st.rerun()
    labels = {"diskusi": "Dalam diskusi", "disetujui": "Disetujui dan diterapkan", "ditolak": "Ditolak"}
    for u in us:
        with st.expander(f"{labels[u['status']]} · {u['title']} · {u['by']} · {u['at'][:10]}"):
            st.write(u["note"] or "")
            if u["text"]:
                rel = relevant_rows(M, u["text"])
                if rel:
                    st.markdown("**Baris MPP yang kemungkinan terkait**")
                    df_show(rows_df(M, rel)[["MPP Id", "Posisi", "Direktorat", "Karyawan", "Kategori"]], 240)
            if os.environ.get("ANTHROPIC_API_KEY") and u["text"] and st.button("Analisis dengan Claude", key=f"ai_{u['id']}"):
                with st.spinner("Menganalisis…"):
                    u["ai"] = ai_analyze(M, u)
                db_set("usulan", us)
                st.rerun()
            if u.get("ai"):
                st.markdown("**Analisis AI**")
                st.markdown(u["ai"])
            for c in u["komentar"]:
                st.markdown(f"> **{c['by']}** ({c['at'][:16].replace('T', ' ')}): {c['text']}")
            cm = st.text_input("Komentar", key=f"cm_{u['id']}")
            a, b, c = st.columns(3)
            if a.button("Kirim komentar", key=f"cmb_{u['id']}") and cm.strip():
                u["komentar"].append({"by": by, "at": datetime.now().isoformat(timespec="seconds"), "text": cm.strip()})
                db_set("usulan", us)
                st.rerun()
            if b.button("Tandai disetujui", key=f"ok_{u['id']}"):
                u["status"] = "disetujui"
                db_set("usulan", us)
                st.rerun()
            if c.button("Tandai ditolak", key=f"no_{u['id']}"):
                u["status"] = "ditolak"
                db_set("usulan", us)
                st.rerun()


def extract_text(file):
    ext = file.name.lower().rsplit(".", 1)[-1]
    try:
        if ext in ("txt", "md"):
            return file.getvalue().decode("utf-8", "ignore")
        if ext == "csv":
            return pd.read_csv(file).head(600).to_csv(index=False)
        if ext == "xlsx":
            xl = pd.read_excel(file, sheet_name=None, header=None)
            return "\n\n".join(f"### Sheet {n}\n{d.head(600).to_csv(index=False, header=False)}" for n, d in xl.items())
        if ext == "docx":
            import docx  # python-docx
            d = docx.Document(file)
            t = [p.text for p in d.paragraphs]
            for tb in d.tables:
                t += [" | ".join(c.text for c in row.cells) for row in tb.rows]
            return "\n".join(t)
        if ext == "pdf":
            from pypdf import PdfReader
            return "\n\n".join(f"### Halaman {i + 1}\n{p.extract_text()}" for i, p in enumerate(PdfReader(file).pages[:60]))
    except Exception as ex:
        st.warning(f"Dokumen tidak bisa dibaca penuh ({ex}). Pasang python-docx / pypdf bila perlu.")
    return ""


def relevant_rows(M, text):
    T = text.lower()
    keys = set()
    for m in re.finditer(r"MPP\s*(?:Id|ID|id)?\s*[:#.]?\s*(\d{1,4})\b", text):
        if m.group(1) in M.by_key:
            keys.add(m.group(1))
    ids = set(re.findall(r"\b[A-Z]{3}\d{4}\b", text))
    for r in M.cur:
        if M.g(r, "Incumbent ID").upper() in ids:
            keys.add(r.key)
        nm = M.g(r, "Incumbent Name")
        if M.status_of(r) == "terisi" and len(nm.split()) >= 2 and len(nm) >= 8 and nm.lower() in T:
            keys.add(r.key)
    return [M.by_key[k] for k in list(keys)[:200]]


def ai_analyze(M, u):
    try:
        import anthropic
        rel = relevant_rows(M, u["text"])
        rows = "\n".join(f"{r.key} | {M.g(r, 'Position')} | {M.g(r, 'Directorate')} | {M.g(r, 'Incumbent Name') or 'Vacant'} | {M.kat(r) or 'luar 783'}" for r in rel) or "(tidak ada yang cocok otomatis)"
        prompt = (f"Kamu analis Manpower Planning (MPP) di PT Masmindo Dwi Area (tambang emas). Baca usulan perubahan MPP berikut dan siapkan bahan diskusi dalam Bahasa Indonesia yang lugas. "
                  f"Baseline disepakati 783 headcount. Bulan berjalan: {M.month}. Active = angka 1 di sel bulanan. Additional (di luar 783): OB, CJ, TBC, NRR.\n\n"
                  f"BARIS MPP TERKAIT (MPP Id | Posisi | Direktorat | Karyawan | Kategori)\n{rows}\n\nJUDUL: {u['title']}\nCATATAN: {u['note'] or '-'}\n\nISI DOKUMEN\n\"\"\"\n{u['text'][:20000]}\n\"\"\"\n\n"
                  f"Berikan: ringkasan usulan, dampak ke headcount, risiko/ketidakjelasan, dan pertanyaan yang perlu dijawab sebelum disetujui.")
        cli = anthropic.Anthropic()
        out = cli.messages.create(model=os.environ.get("ANTHROPIC_MODEL", "claude-sonnet-5-5"), max_tokens=1800, messages=[{"role": "user", "content": prompt}])
        return "".join(b.text for b in out.content if getattr(b, "type", "") == "text")
    except Exception as ex:
        return f"Analisis gagal: {ex}"


# ----------------------------------------------------------------------------
# Register
# ----------------------------------------------------------------------------



# ----------------------------------------------------------------------------
# Additional
# ----------------------------------------------------------------------------



# ----------------------------------------------------------------------------
# Struktur vs MPP
# ----------------------------------------------------------------------------



# ----------------------------------------------------------------------------
# Pergerakan
# ----------------------------------------------------------------------------



# ----------------------------------------------------------------------------
# Kualitas data
# ----------------------------------------------------------------------------



# ----------------------------------------------------------------------------
# Ekspor
# ----------------------------------------------------------------------------
def mask_name(v):
    t = s(v)
    return v if not t or t.lower() == "vacant" else "Terisi"


def mask_id(v):
    return "" if re.match(r"^[A-Z]{3}\d{3,}", s(v), re.I) else v


def mpp_df(M, mask=False):
    rows = []
    for r in M.cur:
        d = {c: r.v[M.C[c]] for c in M.cols}
        if mask:
            d["Incumbent Name"], d["Incumbent ID"] = mask_name(d["Incumbent Name"]), mask_id(d["Incumbent ID"])
        for i, mm in enumerate(M.months):
            ch = r.f[i]
            d[mm] = 1 if ch == "1" else (CODES[ch][0] if ch in CODES else (0 if ch == "0" else ""))
        rows.append(d)
    return pd.DataFrame(rows)


def build_workbook(M, mask, parts):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        if "mpp" in parts:
            mpp_df(M, mask).to_excel(xw, sheet_name="MPP", index=False)
        if "rekap" in parts:
            SI = M.scope_items()
            df = pd.DataFrame([{"Direktorat": x["dir"], "Level": x["lvl"], "Kategori": x["c"]} for x in SI])
            if not df.empty:
                act = df[df["Kategori"].isin(list("FVO"))].pivot_table(index="Direktorat", columns="Level", values="Kategori", aggfunc="count", fill_value=0, margins=True, margins_name="Total")
                act.to_excel(xw, sheet_name=f"Rekap Active {M.month}")
                df.pivot_table(index="Direktorat", columns="Kategori", values="Level", aggfunc="count", fill_value=0, margins=True, margins_name="Total").to_excel(xw, sheet_name="Rekap Kategori")
        if "add" in parts:
            gap_df(M, M.gap_items()).to_excel(xw, sheet_name="Additional", index=False)
        if "log" in parts:
            d = events_df(M, sorted(M.events, key=lambda e: str(e["at"]), reverse=True))
            d.drop(columns="_id", errors="ignore").to_excel(xw, sheet_name="Log", index=False)
        if "dq" in parts:
            for c in M.dq_checks():
                if c["rows"]:
                    pd.DataFrame(c["rows"], columns=c["head"]).to_excel(xw, sheet_name=("DQ " + c["id"])[:31], index=False)
    return buf.getvalue()


def page_ekspor(M):
    st.subheader("Ekspor")
    st.caption("Unduh data sebagai Excel. Nama dan Employee ID bisa disamarkan untuk dibagikan lebih luas.")
    mask = st.checkbox("Samarkan nama dan Employee ID", value=False)
    opts = {"mpp": "MPP lengkap (semua kolom + flag bulanan)", "rekap": "Rekap per direktorat dan level", "add": "Daftar Additional",
            "log": "Log pergerakan", "dq": "Temuan kualitas data"}
    parts = st.multiselect("Isi file", list(opts), default=["mpp", "rekap", "add", "log"], format_func=lambda x: opts[x])
    if st.button("Siapkan file Excel", type="primary") and parts:
        with st.spinner("Menyusun file…"):
            st.session_state["xl_out"] = build_workbook(M, mask, parts)
    if st.session_state.get("xl_out"):
        st.download_button("Unduh Excel", st.session_state["xl_out"], f"MPP_{M.month}_{date.today().isoformat()}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.divider()
    st.markdown("##### CSV cepat")
    c = st.columns(2)
    c[0].download_button("Daftar posisi (cakupan bulan ini)", pd.DataFrame(M.scope_items()).to_csv(index=False).encode("utf-8-sig"), "scope.csv", "text/csv")
    c[1].download_button("Log pergerakan", events_df(M, M.events).drop(columns="_id", errors="ignore").to_csv(index=False).encode("utf-8-sig"), "log.csv", "text/csv")
    st.divider()
    st.markdown("##### Catatan kerja")
    st.info("Aplikasi ini tidak menyimpan data apa pun di server. Perubahan, usulan, dan diskusi hanya hidup selama sesi ini. "
            "Unduh catatan kerja sebelum menutup atau me-refresh halaman, lalu muat kembali setelah mengunggah Excel yang sama.")
    work = json.dumps({"source": M.src, "saved": datetime.now().isoformat(timespec="seconds"), "events": db("events", []),
                       "usulan": db("usulan", []), "forum": db("forum", [])}, ensure_ascii=False, indent=1)
    st.download_button("Unduh catatan kerja (JSON)", work.encode("utf-8"), f"catatan_kerja_{date.today().isoformat()}.json", "application/json")
    up = st.file_uploader("Muat catatan kerja dari JSON (menggantikan yang ada di sesi ini)", type=["json"], key="work_up")
    if up is not None and st.button("Muat catatan kerja"):
        try:
            d = json.loads(up.getvalue().decode("utf-8"))
            db_set("events", d.get("events", []))
            db_set("usulan", d.get("usulan", []))
            db_set("forum", d.get("forum", []))
            st.rerun()
        except Exception as ex:
            st.error(f"File tidak valid: {ex}")


# ----------------------------------------------------------------------------
# Diskusi
# ----------------------------------------------------------------------------
def page_diskusi(M, by):
    st.subheader("Diskusi")
    forum = db("forum", [])
    with st.expander("Topik baru", expanded=not forum):
        t = st.text_input("Judul", key="fo_t")
        b = st.text_area("Isi", key="fo_b", height=100)
        ctx = st.selectbox("Halaman terkait", ["–"] + PAGES, key="fo_c")
        if st.button("Kirim topik", type="primary") and t.strip():
            forum.insert(0, {"id": uuid.uuid4().hex[:10], "title": t.strip(), "body": b, "by": by, "at": datetime.now().isoformat(timespec="seconds"),
                             "status": "terbuka", "page": ctx, "replies": []})
            db_set("forum", forum)
            st.rerun()
    stl = {"terbuka": "Terbuka", "proses": "Diproses", "selesai": "Selesai", "ditolak": "Ditolak"}
    show = st.radio("Tampilkan", ["aktif", "semua"], horizontal=True, format_func=lambda x: {"aktif": "Yang belum selesai", "semua": "Semua"}[x])
    for th in forum:
        if show == "aktif" and th["status"] in ("selesai", "ditolak"):
            continue
        with st.expander(f"[{stl[th['status']]}] {th['title']} · {th['by']} · {th['at'][:10]}" + (f" · {th['page']}" if th["page"] != "–" else "")):
            st.write(th["body"])
            for rp in th["replies"]:
                st.markdown(f"> **{rp['by']}** ({rp['at'][:16].replace('T', ' ')}): {rp['text']}")
            rt = st.text_input("Balas", key=f"rp_{th['id']}")
            a, b2 = st.columns([1, 2])
            if a.button("Kirim balasan", key=f"rpb_{th['id']}") and rt.strip():
                th["replies"].append({"by": by, "at": datetime.now().isoformat(timespec="seconds"), "text": rt.strip()})
                db_set("forum", forum)
                st.rerun()
            ns = b2.selectbox("Status", list(stl), index=list(stl).index(th["status"]), format_func=lambda x: stl[x], key=f"st_{th['id']}")
            if ns != th["status"]:
                th["status"] = ns
                db_set("forum", forum)
                st.rerun()


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------





# ============================================================================
# 6. MAIN
# ============================================================================
def month_name(m):
    return f"{MON[int(m[5:]) - 1]} {m[:4]}"


def reset_all():
    for k in list(st.session_state.keys()):
        del st.session_state[k]


def do_search():
    """Pencarian global di header: sama seperti artifact, Enter membuka Register dengan filter."""
    st.session_state.update(reg_q=st.session_state.get("gq", "").strip(), reg_kat="aktif", reg_dir="(semua)", reg_st="(semua)", reg_act="(semua)", nav="Register MPP")


# --- Orchart to Excel dari draw.io -------------------------------------------------
SUM_LEVELS = ["President Director (6)", "Director (5C)", "Deputy Director (5B)", "General Manager (5A)", "Manager (4A – 4C)", "Superintendent (3C)",
              "Coordinator (3C)", "Supervisor (3B)", "Senior Officer (3A)", "Staff (2A – 2C)", "Non-Staff (1A – 1C)"]
SUM_NOLEVEL = "(di luar baris level)"
SUM_PALETTE = {"Existing": "#ffffff", "Secondment / External": "#e8e8e8", "Confirmed Join": "#f2cfee", "Offering": "#f2aa84",
               "Vacant 2026": "#ffff00", "Vacant 2027": "#ffcccc", "Vacant Reforecast": "#d5efc2", "Budget Project Team": "#a0522d"}
SUM_SKIP = "Tidak dihitung"
_SUM_BAND = re.compile(r"^(president director|project committee|deputy director|director|general manager|manager|superintendent ?/? ?coordinator|superintendent|coordinator|"
                       r"supervisor|senior officer|non[ -]?staff|staff)\s*(\(?\s*(6|[1-5][A-C](\s*[-–]\s*[1-5]?[A-C])?)\s*\)?)?$", re.I)
_SUM_LEGEND = re.compile(r"^(legend|secondment ?/ ?external employees|confirmed join|offering|vacant positions for 20\d\d|"
                         r"vacant not recorded.*|budget project team|nama merah.*|freeze position|to be restructured.*|indirect reporting line)$", re.I)


def _rgb(h):
    h = (h or "").strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4)) if re.match(r"^[0-9a-fA-F]{6}", h) else None


def _is_red(value, style):
    found = re.findall(r"(?<![-\w])color\s*[:=]\s*[\"']?\s*(#[0-9a-fA-F]{3,6}|rgb\([^)]*\)|red)", value or "", re.I)
    if not re.search(r"(?<![-\w])color\s*[:=]", value or "", re.I):  # tanpa warna di teks: pakai warna kotak
        found = re.findall(r"fontColor=(#[0-9a-fA-F]{3,6})", style or "")
    for c in found:
        v = (255, 0, 0) if c.lower() == "red" else tuple(int(n) for n in re.findall(r"\d+", c)[:3]) if c.startswith("rgb") else _rgb(c)
        if v and v[0] >= 170 and v[1] <= 100 and v[2] <= 100:
            return True
    return False


def _sum_color_cat(fill):
    v = _rgb(fill)
    if v is None:
        return "Existing"
    if max(v) <= 140:
        return SUM_SKIP  # hitam / abu gelap = Freeze
    if v[2] - v[0] >= 30 and v[1] >= v[0] and v[2] > 180:
        return "Existing"  # biru = warna judul jabatan, bukan status
    if max(v) - min(v) <= 8 and max(v) < 245:
        return "Secondment / External"  # abu terang
    dist, cat = min((sum((a - b) ** 2 for a, b in zip(v, _rgb(h))), k) for k, h in SUM_PALETTE.items())
    return cat if dist <= 45 ** 2 else "Existing"


def _prop_level(value, pos):
    """Properti position_level -> nama level baku; kosong bila tidak ada / tidak dikenal."""
    m = _SUM_BAND.match(" ".join((value or "").split()))
    return _sum_level_name(m.group(1), pos) if m else ""


def _sum_level_name(name, pos):
    name = name.lower()
    if "coordinator" in name and "superintendent" in name:
        name = "coordinator" if re.search(r"coordinator|koordinator", pos, re.I) else "superintendent"
    name = "non staff" if name.startswith("non") else "president director" if name == "project committee" else name
    return next(lv for lv in SUM_LEVELS if lv.split(" (")[0].lower().replace("-", " ") == name)


@st.cache_data(show_spinner=False)
def read_summary_drawio(data: bytes):
    """Satu kotak nama = satu kursi; level = baris (label kiri) tempat kotak jabatannya berada."""
    out = {}
    for page, g in _dio_pages(data):
        cells = _dio_cells(g)

        def place(c, depth=0):
            p = cells.get(c["parent"])
            x, y, vis = c["x"], c["y"], c["visible"]
            if p is not None and depth < 40:
                px, py, pv = place(p, depth + 1)
                x, y, vis = x + px, y + py, vis and pv
            return x, y, vis

        verts = []
        for c in cells.values():
            c["ax"], c["ay"], vis = place(c)
            if c["vertex"] and not c["edge"] and vis and c["w"] > 0 and c["h"] > 0:
                c["lines"] = _dio_text(c["value"])
                c["text"] = " ".join(c["lines"])
                verts.append(c)

        # tabel rekap "Man Power" di bawah chart bukan kursi: keluarkan dari hitungan
        top = min((c["ay"] for c in verts if c["text"].lower() == "man power"), default=None)
        if top is not None:
            verts = [c for c in verts if c["ay"] < top - 5]

        # baris level: ambil label di kolom paling kiri saja
        bands = [c for c in verts if _SUM_BAND.match(c["text"])]
        if bands:
            left = min(c["ax"] for c in bands)
            bands = sorted((c for c in bands if c["ax"] - left <= 120), key=lambda c: c["ay"])
        band_ids = {c["id"] for c in bands}
        groups = {c["parent"] for c in verts}  # bingkai grup kosong bukan kotak jabatan / nama
        cards = [c for c in verts if not (c["id"] in groups and not c["text"]) and c["id"] not in band_ids and 40 <= c["w"] <= 500 and 8 <= c["h"] <= 200
                 and not _SUM_LEGEND.match(c["text"])]
        for c in cards:
            m = re.search(r"fillColor=(?:light-dark\()?(#[0-9a-fA-F]{3,8})", c["style"])
            c["fill"] = m.group(1).lower() if m else ""

        # kotak yang menempel vertikal (x dan lebar sama) = satu unit jabatan
        cards.sort(key=lambda c: (c["ay"], c["ax"]))
        used, seats = set(), []
        for head in cards:
            if head["id"] in used:
                continue
            chain = [head]
            while True:
                last = chain[-1]
                nxt = next((c for c in cards if c["id"] not in used and c is not last and abs(c["ax"] - last["ax"]) <= 8
                            and abs(c["w"] - last["w"]) <= 8 and -6 <= c["ay"] - last["ay"] - last["h"] <= 8
                            and not (c["fill"] == head["fill"] and (v := _rgb(c["fill"])) and v[2] - v[0] >= 30)), None)
                if nxt is None:
                    break
                used.add(nxt["id"])
                chain.append(nxt)
            used.add(head["id"])
            if len(chain) == 1 and head["text"]:
                half = [c for c in cards if c["id"] not in used and -6 <= c["ay"] - head["ay"] - head["h"] <= 8 and c["w"] < head["w"] - 8
                        and c["ax"] >= head["ax"] - 8 and c["ax"] + c["w"] <= head["ax"] + head["w"] + 8]
                used.update(c["id"] for c in half)
                chain += half
            if len(chain) > 1:
                pos, members = head["text"], [(c["text"], c) for c in chain[1:]]
            elif len(head["lines"]) >= 2:
                pos, members = head["lines"][0], [(" ".join(head["lines"][1:]), head)]
            else:
                continue
            if not pos:
                continue
            for text, c in members:
                cy = c["ay"] + c["h"] / 2  # level mengikuti posisi kotak itu sendiri
                level = SUM_NOLEVEL
                if bands and bands[0]["ay"] - 60 <= cy <= bands[-1]["ay"] + bands[-1]["h"] + 60:
                    b = min(bands, key=lambda b: 0 if b["ay"] <= cy <= b["ay"] + b["h"] else abs(cy - b["ay"] - b["h"] / 2))
                    level = _sum_level_name(_SUM_BAND.match(b["text"]).group(1), pos)
                seats.append({"id": c["id"], "status": c["status"], "plevel": _prop_level(c["plevel"] or cells.get(c["parent"], {}).get("plevel", ""), pos), "Level": level, "Posisi": pos, "Nama / Isi": text, "fill": c["fill"],
                              "red": _is_red(c["value"], c["style"])})
        out[page] = {"seats": seats, "bands": len(bands)}
    return out


SUM_COLS = ["Existing", "Recommendation", "Vacant 2026", "Vacant 2027"]
SUM_STATUS = {"existing": "Existing", "rec": "Recommendation", "vac": "Vacant 2026", "vac_existing": "Vacant 2026",
              "vac_new": "Vacant 2027"}


def _sum_column(seat, cat, cj_to, offer_to):
    if seat.get("status") in SUM_STATUS:
        return SUM_STATUS[seat["status"]]
    text = seat["Nama / Isi"].strip()
    empty = not text or bool(re.match(r"^(vacant|kosong|tbc|to be confirmed)\b", text, re.I))
    if re.search(r"\(\s*acting\s*\)", text, re.I):
        return "Vacant 2026"  # posisi masih dijabat sementara
    if seat["red"] and not empty and not re.search(r"labou?r\s*supply", text, re.I):
        return "Recommendation"
    vacant = "Vacant 2027" if cat == "Vacant 2027" else "Vacant 2026"
    if empty or cat.startswith("Vacant"):
        return vacant
    column = {"Confirmed Join": cj_to, "Offering": offer_to}.get(cat, "Existing")
    return vacant if column == "Vacant" else column


def summary_cfg(pages):
    """Pengaturan hitung yang dipakai bersama oleh Orchart to Excel dan Struktur vs MPP."""
    cfg = st.session_state.get("sum_cfg") or {}
    default = ([p for p in pages if "(dari excel)" in p.lower()]
               or [p for p in pages if "mpp 783" in p.lower() and "(by level)" in p.lower() and pages[p]["bands"]]
               or [p for p in pages if pages[p]["bands"]][:1] or list(pages)[:1])
    return {"pages": [p for p in cfg.get("pages", []) if p in pages] or default, "levels": cfg.get("levels", SUM_LEVELS[1:]),
            "cj": cfg.get("cj", "Existing"), "of": cfg.get("of", "Vacant"), "ls": cfg.get("ls", False), "os": cfg.get("os", False),
            "colors": cfg.get("colors", {}), "prop": cfg.get("prop", False)}


def summary_detail(pages, cfg):
    """Daftar kotak yang dihitung (satu-satunya sumber angka) dan jumlah yang dikecualikan per alasan."""
    detail, skipped = [], {}
    for p in cfg["pages"]:
        for x in pages[p]["seats"]:
            cat = cfg["colors"].get(x["fill"]) or _sum_color_cat(x["fill"])
            text = x["Nama / Isi"] + " " + x["Posisi"]
            level = (cfg.get("prop") and x.get("plevel")) or x["Level"]  # dasar level sesuai switch
            status = x.get("status", "")
            if status in SUM_STATUS and cat == SUM_SKIP:
                cat = "Existing"  # status di file lebih kuat daripada warna
            why = ("Freeze / kotak gelap" if status == "freeze" or cat == SUM_SKIP else
                   "Outsourcing" if not cfg["os"] and (status == "outsourcing" or re.search(r"outsourc", x["Nama / Isi"], re.I)) else
                   "Labour Supply" if not cfg["ls"] and re.search(r"labou?r\s*supply|\(LS\)", text, re.I) else
                   "di luar baris level" if level == SUM_NOLEVEL else
                   "level tidak dipilih" if level not in cfg["levels"] else None)
            if why:
                skipped[why] = skipped.get(why, 0) + 1
                continue
            detail.append({"Level": level, "Posisi": x["Posisi"], "Nama / Isi": x["Nama / Isi"] or "Vacant",
                           "Kolom": "Vacant 2026" if re.search(r"labou?r\s*supply", text, re.I) else _sum_column(x, cat, cfg["cj"], cfg["of"]),
                           "Property data status": x.get("status", ""), "Property data position_level": x.get("plevel", ""), "Kategori warna": cat, "Halaman": p,
                           "id": x["id"], "fill": x["fill"]})
    return detail, skipped


def summary_table(detail, levels):
    cols = SUM_COLS
    rows = []
    for lv in [l for l in SUM_LEVELS if l in levels]:
        n = [sum(d["Level"] == lv and d["Kolom"] == k for d in detail) for k in cols]
        rows.append([lv, *n, sum(n)])
    total = ["Total", *[sum(r[i] for r in rows) for i in range(1, len(cols) + 2)]]
    return pd.DataFrame(rows + [total], columns=["Level", *cols, "Total"])


def show_summary_table(df):
    st.dataframe(df, hide_index=True, width="stretch", height=38 + 35 * len(df))


def parse_struktur(data, filename, dirs, color_map=None):
    """Kotak untuk Struktur vs MPP = persis kotak yang dihitung Orchart to Excel.
    Direktorat dan garis atasan diambil dari parse_drawio lewat id sel."""
    pages = read_summary_drawio(data)
    cfg = summary_cfg(pages)
    detail, _ = summary_detail(pages, cfg)
    if not detail:
        raise LoadError("Tidak ada kotak yang dihitung. Periksa pilihan halaman dan level di menu Orchart to Excel.")
    P = parse_drawio(data, filename, dirs, cfg["pages"], color_map)
    old = {(b["page"], b["_cell"]): b for b in P["boxes"]}
    units = [{**u, "seats": []} for u in P["units"]]
    boxes = []
    for d in detail:
        o = old.get((d["Halaman"], d["id"]))
        head = norm(re.split(r" \((?:dari Excel|MPP|add|by)", d["Halaman"])[0])
        own = d["Halaman"].split(" (dari Excel)")[0] if "(dari Excel)" in d["Halaman"] else ""
        acronym = next((x for x in dirs if head == "".join(w[0] for w in re.findall(r"[A-Za-z]+", x.split(" (")[0])).lower()), "")
        direktorat = own or acronym or (o and o["dir"]) or next((x for x in dirs if norm(x) == head), None) or next((x for x in dirs if head and (head in norm(x) or norm(x) in head)), "")
        text = d["Nama / Isi"]
        if re.search(r"to be confirmed|\btbc\b", text, re.I):
            status = "To be confirmed"
        elif d["Kolom"].startswith("Vacant"):
            status = d["Kolom"]
        elif d["Kategori warna"] in ("Confirmed Join", "Secondment / External"):
            status = d["Kategori warna"]
        else:
            status = "Existing"
        unit = o["unit"] if o else None
        if unit is not None:
            units[unit]["seats"].append(len(boxes))
        boxes.append({"level": d["Level"], "kolom": d["Kolom"], "pos": d["Posisi"], "label": text, "fill": d["fill"], "dir": direktorat, "page": d["Halaman"],
                      "unit": unit, "status": status})
    used = cfg["pages"]
    return {**P, "boxes": boxes, "units": units, "used": used, "source": f"{filename} · {', '.join(used)}"}


def _set_level_mode(key):
    st.session_state["sum_cfg"] = {**(st.session_state.get("sum_cfg") or {}), "prop": st.session_state[key]}


def level_mode_switch(key):
    """Switch bersama: level dibaca dari baris gambar (mati) atau properti position_level (nyala)."""
    st.session_state[key] = bool((st.session_state.get("sum_cfg") or {}).get("prop", False))
    st.toggle("Hitung level berdasarkan property data position_level", key=key, on_change=_set_level_mode, args=(key,),
              help="Mati: level mengikuti baris tempat kotak digambar. Nyala: mengikuti property data position_level. "
                   "Kotak tanpa property data position_level tetap memakai baris gambar.")
    st.caption("Mode aktif: **property data position_level**" if st.session_state[key] else "Mode aktif: **baris gambar**")


def fix_list(pages, cfg):
    """Daftar hal yang perlu diperbaiki di Orchart: satu baris per masalah, lengkap dengan tindakannya."""
    rows = []
    for p in cfg["pages"]:
        for x in pages[p]["seats"]:
            one = {p: {"seats": [x]}}
            test = {**cfg, "pages": [p], "levels": SUM_LEVELS}
            detail, skipped = summary_detail(one, test)
            outside = "di luar baris level" in skipped
            if re.fullmatch(r"[\d\s.,+]*\d[\s]*[A-Za-z]{0,2}", x["Nama / Isi"].strip()):
                continue  # angka rekap (mis. 72, 1V), bukan kursi
            if not detail and not outside:
                continue  # Freeze, Outsourcing, Labour Supply: memang tidak dihitung

            text = x["Nama / Isi"].strip()
            blank = not text or bool(re.match(r"(?i)(vacant|kosong)", text))
            vac = "vac_new" if (cfg["colors"].get(x["fill"]) or _sum_color_cat(x["fill"])) == "Vacant 2027" else "vac"

            def add(priority, kind, proof_data, proof_chart, action):
                rows.append({"Prioritas": priority, "Jabatan": x["Posisi"], "Nama / Isi": x["Nama / Isi"] or "(kosong)",
                             "Property data": proof_data, "Tampilan di gambar": proof_chart,
                             "Jenis masalah": kind, "Tindakan": action, "Halaman": p, "_id": x["id"],
                             "_row": "" if x["Level"] == SUM_NOLEVEL else x["Level"], "_vac": vac, "_red": x["red"], "_empty": blank})

            shade = {"Vacant 2026": "kuning (2026)", "Vacant 2027": "merah muda (2027)"}
            colour = shade.get(cfg["colors"].get(x["fill"]) or _sum_color_cat(x["fill"]), x["fill"] or "tanpa warna")
            name_colour = "merah" if x["red"] else "tidak merah"
            says = lambda key, value: f"{key} = {value or '(kosong)'}"

            if outside:
                add("1 - Tidak terhitung", "Property data position_level tidak bisa dicocokkan: kotak di luar baris level",
                    says("position_level", x["plevel"]), "Di luar baris level",
                    f"Pindahkan kotak ke dalam baris {x['plevel']}" if x["plevel"] else "Pindahkan kotak ke dalam salah satu baris level")
                continue
            row, prop, status = x["Level"], x["plevel"], x.get("status", "")
            if prop and row != SUM_NOLEVEL and prop != row:
                add("2 - Salah level", "Property data position_level beda dengan baris gambar",
                    says("position_level", prop), f"Baris = {row}",
                    f"Pindahkan kotak ke baris {prop} (baris sekarang: {row})" if cfg.get("prop") else
                    f"Ubah property data position_level dari {prop} menjadi {row}")
            elif not prop:
                add("4 - Lengkapi", "Property data position_level kosong", says("position_level", prop), f"Baris = {row}",
                    f"Tambahkan property data position_level = {row}")
            cat = cfg["colors"].get(x["fill"]) or _sum_color_cat(x["fill"])
            vac_status = "vac_new" if cat == "Vacant 2027" else "vac"
            text = x["Nama / Isi"].strip()
            empty = not text or bool(re.match(r"(?i)(vacant|kosong)", text))
            acting = bool(re.search(r"(?i)\(\s*acting", text))
            if not status:
                add("4 - Lengkapi", "Property data status kosong", says("status", status), f"Isi = {text or '(kosong)'}, nama {name_colour}",
                    "Tambahkan property data status = " + (vac_status if empty else "rec" if x["red"] else "existing"))
            elif status in ("existing", "rec") and empty:
                add("2 - Salah kolom", f"Property data status {status}, tetapi isi kotak Vacant", says("status", status), f"Isi = Vacant, warna {colour}",
                    f"Ubah property data status menjadi {vac_status}, atau isi nama orangnya")
            elif status.startswith("vac") and not empty and not acting:
                add("2 - Salah kolom", "Property data status vacant, tetapi kotak berisi nama", says("status", status), f"Isi = {text}",
                    "Ubah property data status menjadi existing / rec, atau ganti isinya dengan Vacant")
            elif status in ("vac", "vac_existing") and cat == "Vacant 2027":
                add("3 - Pastikan tahun", "Property data status 2026, tetapi warna kotak 2027", says("status", status) + " (2026)", f"Warna = {colour}",
                    "Jika vacant 2027: ubah property data status menjadi vac_new. Jika 2026: ubah warna menjadi kuning")
            elif status == "vac_new" and cat == "Vacant 2026":
                add("3 - Pastikan tahun", "Property data status 2027, tetapi warna kotak 2026", says("status", status) + " (2027)", f"Warna = {colour}",
                    "Jika vacant 2027: ubah warna menjadi merah muda. Jika 2026: ubah property data status menjadi vac")
            elif status == "rec" and not x["red"]:
                add("3 - Pastikan rekomendasi", "Property data status rec, tetapi nama tidak merah", says("status", status), "Nama tidak merah",
                    "Jika rekomendasi: warnai nama merah. Jika bukan: ubah property data status menjadi existing")
            elif status == "existing" and x["red"]:
                add("3 - Pastikan rekomendasi", "Property data status existing, tetapi nama merah", says("status", status), "Nama merah",
                    "Jika rekomendasi: ubah property data status menjadi rec. Jika bukan: hitamkan nama")
    return sorted(rows, key=lambda r: (r["Prioritas"], r["Halaman"], r["Jabatan"]))


def apply_fixes(data, names, fixes, follow_row, trust_property):
    """Salinan file Orchart dengan temuan checker yang pasti sudah diperbaiki. Mengembalikan (bytes, jumlah)."""
    root = ET.fromstring(data)
    diagrams = [root] if root.tag == "mxGraphModel" else root.findall("diagram")
    done = 0
    for name, diagram in zip(names, diagrams):
        todo = [f for f in fixes if f["Halaman"] == name]
        if not todo:
            continue
        if diagram.tag == "diagram" and diagram.find("mxGraphModel") is None:  # halaman terkompresi
            raw = zlib.decompress(base64.b64decode(diagram.text.strip()), -15).decode("utf-8")
            diagram.text = None
            diagram.append(ET.fromstring(urllib.parse.unquote(raw)))
        parents = {child: parent for parent in diagram.iter() for child in parent}
        found = {el.get("id"): el for el in diagram.iter() if el.tag in ("mxCell", "object", "UserObject") and el.get("id")}
        for f in todo:
            el = found.get(f["_id"])
            if el is None:
                continue
            kind, props, fill, red = f["Jenis masalah"], {}, None, None
            if "beda dengan baris" in kind and follow_row:
                props["position_level"] = f["_row"]
            elif "position_level kosong" in kind:
                props["position_level"] = f["_row"]
            elif "status kosong" in kind:
                props["status"] = f["_vac"] if f["_empty"] else "rec" if f["_red"] else "existing"
            elif "isi kotak Vacant" in kind:
                props["status"] = f["_vac"]
            elif "warna kotak 2027" in kind:
                fill, props = ("#FFFF00", {}) if trust_property else (None, {"status": "vac_new"})
            elif "warna kotak 2026" in kind:
                fill, props = ("#FFCCCC", {}) if trust_property else (None, {"status": "vac"})
            elif "status rec" in kind:
                red, props = (True, {}) if trust_property else (None, {"status": "existing"})
            elif "tetapi nama merah" in kind:
                red, props = (False, {}) if trust_property else (None, {"status": "rec"})
            if not props and fill is None and red is None:
                continue  # perlu keputusan / geser kotak: dikerjakan manual
            if el.tag == "mxCell" and props:  # bungkus jadi <object> agar bisa diberi property data
                parent = parents[el]
                wrap = ET.Element("object", label=el.attrib.pop("value", ""), id=el.attrib.pop("id"))
                pos = list(parent).index(el)
                parent.remove(el)
                wrap.append(el)
                parent.insert(pos, wrap)
                el = found[f["_id"]] = wrap
            cell = el if el.tag == "mxCell" else el.find("mxCell")
            for key, value in props.items():
                el.set(key, value)
            style = cell.get("style", "")
            if fill:
                style = re.sub(r"fillColor=[^;]*;?", "", style).rstrip(";") + f";fillColor={fill};"
            if red is not None:
                attr = "value" if el.tag == "mxCell" else "label"
                label = re.sub(r"(?<![-\w])color\s*:\s*(rgba?\([^)]*\)|[^;\"']+);?", "", el.get(attr, ""))
                el.set(attr, re.sub(r"\scolor=(\"[^\"]*\"|'[^']*')", "", label))
                style = re.sub(r"fontColor=[^;]*;?", "", style).rstrip(";") + f";fontColor={'#FF0000' if red else '#000000'};"
            cell.set("style", style)
            done += 1
    return ET.tostring(root, encoding="utf-8"), done


def level_pages(pages):
    """Halaman yang benar-benar punya baris level: sebagian besar kotaknya berada di dalam baris."""
    return [p for p, v in pages.items() if v["bands"] and v["seats"]
            and 2 * sum(x["Level"] != SUM_NOLEVEL for x in v["seats"]) > len(v["seats"])]


def update_manpower(data, names, pages, cfg):
    """Tulis ulang tabel "Man Power" dan catatan "Tidak dihitung" di dalam file Orchart.
    Mengembalikan (bytes, ringkasan per halaman)."""
    root = ET.fromstring(data)
    diagrams = [root] if root.tag == "mxGraphModel" else root.findall("diagram")
    report = []
    heads = {"existing": 0, "rekomendasi": 1, "recommendation": 1, "vacant": 2, "vacant 2026": 2,
             "new vacant": 3, "vacant 2027": 3, "total": 4}
    for name, diagram in zip(names, diagrams):
        if name not in level_pages(pages):
            continue
        cells = _dio_cells(diagram)

        def pos(c, depth=0):
            p = cells.get(c["parent"])
            if p is None or depth > 40:
                return c["x"], c["y"]
            x, y = pos(p, depth + 1)
            return x + c["x"], y + c["y"]

        items = [(pos(c), " ".join(_dio_text(c["value"])), c) for c in cells.values() if c["vertex"]]
        titles = [p for p, text, _ in items if text.lower() == "man power"]
        if not titles:
            continue
        detail, skipped = summary_detail(pages, {**cfg, "pages": [name], "prop": True})
        values = {}
        for lv in SUM_LEVELS:
            n = [sum(d["Level"] == lv and d["Kolom"] == k for d in detail) for k in SUM_COLS]
            values[lv] = n + [sum(n)] if lv in cfg["levels"] else ["-"] * 5 if lv != SUM_LEVELS[0] else [0] * 5
        total = [sum(v[i] for v in values.values() if v[i] != "-") for i in range(5)]
        parents = {child: parent for parent in diagram.iter() for child in parent}
        found = {el.get("id"): el for el in diagram.iter() if el.tag in ("mxCell", "object", "UserObject") and el.get("id")}

        def write(cell, text):
            el = found[cell["id"]]
            el.set("value" if el.tag == "mxCell" else "label", str(text))

        def clone(cell, suffix, dx):
            el = found[cell["id"]]
            new = copy.deepcopy(el)
            new.set("id", cell["id"] + suffix)
            geo = new.find(".//mxGeometry")
            geo.set("x", str(float(geo.get("x", 0)) + dx))
            parents[el].append(new)
            parents[new] = parents[el]
            found[new.get("id")] = new
            return {**cell, "id": new.get("id"), "x": cell["x"] + dx}

        def shift(cell, dx):
            geo = found[cell["id"]].find(".//mxGeometry")
            geo.set("x", str(float(geo.get("x", 0)) + dx))

        for tx, ty in titles:
            below = [(p, text, c) for p, text, c in items if ty < p[1] < ty + 500 and p[0] >= tx - 40]
            head = next((p for p, text, _ in below if text.lower() == "level"), None)
            if head is None:
                continue
            cols = {heads[text.lower()]: (p[0], c) for p, text, c in below if abs(p[1] - head[1]) <= 5 and text.lower() in heads}
            if 2 not in cols or 4 not in cols:
                continue
            rows = []  # (tinggi baris, angka)
            for p, text, c in below:
                m = _SUM_BAND.match(text)
                if m and abs(p[0] - head[0]) <= 10:
                    rows.append((p[1], values[_sum_level_name(m.group(1), "")]))
                elif text.lower() == "total" and abs(p[0] - head[0]) <= 10:
                    rows.append((p[1], total))

            def at(y, x):
                return next((c for p, _, c in below if abs(p[1] - y) <= 5 and abs(p[0] - x) <= 20), None)

            write(cols[2][1], "Vacant 2026")
            if 3 in cols:
                write(cols[3][1], "Vacant 2027")
            else:  # tabel lama hanya punya satu kolom Vacant: sisipkan Vacant 2027 sebelum Total
                x_total, head_total = cols[4]
                width = head_total["w"] or 90
                for y in [head[1]] + [y for y, _ in rows]:
                    cell = at(y, x_total)
                    if cell is None:
                        continue
                    added = clone(cell, "-v27", 0)
                    shift(cell, width)
                    if y == head[1]:
                        write(added, "Vacant 2027")
                        cols[3] = (x_total, added)
                    else:
                        below.append(((x_total, y), "", added))
                    below.remove(next(b for b in below if b[2] is cell))
                    below.append(((x_total + width, y), "", cell))
                cols[4] = (x_total + width, head_total)
            for y, nums in rows:
                for i, value in enumerate(nums):
                    cell = at(y, cols[i][0]) if i in cols else None
                    if cell is not None:
                        write(cell, value)
        note = (f"- Man Power: Tidak dihitung: Freeze {skipped.get('Freeze / kotak gelap', 0)}, "
                f"Outsourcing {skipped.get('Outsourcing', 0)}, Labour Supply {skipped.get('Labour Supply', 0)}.")
        for _, text, c in items:
            if "Man Power: Tidak dihitung" in text:
                el = found[c["id"]]
                el.set("value" if el.tag == "mxCell" else "label", note)
        report.append({"Halaman": name, **dict(zip(SUM_COLS + ["Total"], total))})
    return ET.tostring(root, encoding="utf-8"), report


def fixed_summary_panel(data, pages, cfg, fixes):
    st.markdown("#### Summary setelah diperbaiki")
    a, b = st.columns(2)
    level = a.radio("Jika level berbeda", ["Samakan property data position_level dengan baris gambar",
                                           "Property data position_level yang benar"], index=1 if cfg["prop"] else 0, key=f"af_lv_{cfg['prop']}")
    colour = b.radio("Jika warna berbeda dengan property data", ["Property data yang benar (warna disesuaikan)",
                                                                  "Warna yang benar (property data disesuaikan)"], key="af_col")
    follow_row = level.startswith("Samakan")
    everything = st.checkbox("Perbaiki semua halaman di file (termasuk versi draft)", value=True, key="af_all")
    if everything:
        fixes = fix_list(pages, {**cfg, "pages": level_pages(pages)})
    fixed, done = apply_fixes(data, list(pages), fixes, follow_row, colour.startswith("Property"))
    after_pages = read_summary_drawio(fixed)
    after_cfg = {**cfg, "prop": True}  # hasil akhir dihitung dari property data
    detail, _ = summary_detail(after_pages, after_cfg)
    after = summary_table(detail, cfg["levels"])
    show_summary_table(after)
    left = fix_list(after_pages, {**cfg, "prop": not follow_row,
                                  "pages": level_pages(after_pages) if everything else cfg["pages"]})
    fixed, report = update_manpower(fixed, list(pages), after_pages, cfg)
    if report:
        with st.expander(f"Angka tabel Man Power di dalam file unduhan ({len(report)} halaman)", expanded=True):
            st.dataframe(pd.DataFrame(report), hide_index=True, width="stretch")
    st.caption(f"Dihitung dari property data status dan position_level. {done} temuan diperbaiki otomatis, "
               f"{len(left)} masih perlu dikerjakan manual.")
    if left:
        with st.expander(f"Sisa yang perlu dikerjakan manual ({len(left)})"):
            st.dataframe(pd.DataFrame([{k: v for k, v in r.items() if not k.startswith("_") and k != "Prioritas"} for r in left]),
                         hide_index=True, width="stretch")
    name = st.session_state.get("dio_name", "orchart").rsplit(".", 1)[0]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        after.to_excel(xw, sheet_name="Summary", index=False)
        pd.DataFrame(report, columns=["Halaman", *SUM_COLS, "Total"]).to_excel(xw, sheet_name="Per Halaman", index=False)
        pd.DataFrame([{k: v for k, v in d.items() if k not in ("id", "fill")} for d in detail]).to_excel(
            xw, sheet_name="Detail", index=False)
        pd.DataFrame([{k: v for k, v in r.items() if not k.startswith("_") and k != "Prioritas"} for r in left]).to_excel(
            xw, sheet_name="Sisa Manual", index=False)
        for ws in xw.book.worksheets:
            for n in range(1, ws.max_column + 1):
                ws.column_dimensions[ws.cell(1, n).column_letter].width = 26
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str):
                        cell.data_type = "s"  # nama berawalan "=" tidak dianggap rumus
    with st.container(horizontal=True):
        st.download_button("Unduh Orchart yang sudah diperbaiki", fixed, f"{name}_diperbaiki.drawio", "application/xml",
                           key="af_dl", type="primary")
        st.download_button("Unduh Excel summary yang sudah diperbaiki", buf.getvalue(), f"{name}_summary_diperbaiki.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="af_xlsx", type="primary")


def page_summary():
    st.subheader("Orchart to Excel")
    data = st.session_state.get("dio_bytes")
    if not data:
        up = st.file_uploader("Unggah file .drawio / .xml", type=["drawio", "xml"], key="sum_up")
        if up is None:
            st.info("Unggah file struktur organisasi untuk membuat summary.")
            return
        data = up.getvalue()
        st.session_state.update(dio_bytes=data, dio_name=up.name, dio_hash=hashlib.md5(data).hexdigest())
        st.rerun()
    st.caption(f"File: {st.session_state.get('dio_name', '')}. Ganti file lewat Pengaturan. "
               "Pilihan di menu ini juga berlaku untuk Struktur vs MPP.")
    try:
        pages = read_summary_drawio(data)
    except LoadError as ex:
        st.error(str(ex))
        return
    fid = hashlib.md5(data).hexdigest()[:8]
    cfg = summary_cfg(pages)
    keys = {"pages": f"sum_pg_{fid}", "levels": "sum_lv", "cj": "sum_cj", "of": "sum_of", "ls": "sum_ls", "os": "sum_os"}
    for name, k in keys.items():
        st.session_state.setdefault(k, cfg[name])
    st.multiselect("Halaman yang dihitung", list(pages), key=keys["pages"])
    st.caption("Tiap halaman draw.io adalah satu versi struktur. Jangan pilih dua versi dari struktur yang sama agar tidak terhitung ganda.")
    level_mode_switch("sum_mode")
    st.multiselect("Level yang dihitung", SUM_LEVELS[1:], key="sum_lv")
    a, b, c = st.columns(3)
    a.selectbox("Confirmed Join masuk ke", ["Existing", "Vacant"], key="sum_cj")
    b.selectbox("Offering masuk ke", ["Vacant", "Existing"], key="sum_of")
    c.checkbox("Hitung kotak Labour Supply", key="sum_ls")
    c.checkbox("Hitung kotak Outsourcing", key="sum_os")
    new = {name: st.session_state[k] for name, k in keys.items()}
    new["prop"] = st.session_state["sum_mode"]
    seats = [x for p in new["pages"] for x in pages[p]["seats"]]
    if not seats:
        st.warning("Pilih minimal satu halaman yang berisi kotak jabatan + nama.")
        return
    for p in new["pages"]:
        if not pages[p]["bands"]:
            st.warning(f"Halaman '{p}': label level di kolom kiri tidak ditemukan.")

    cats = list(SUM_PALETTE) + [SUM_SKIP]
    with st.expander("Arti warna kotak (ubah bila salah terbaca)"):
        fills = sorted({x["fill"] for x in seats})
        ekey = f"sum_col_{fid}_{'_'.join(new['pages'])}"
        if ekey not in st.session_state:
            st.session_state["sum_col_base"] = cfg["colors"]
        base = st.session_state.get("sum_col_base", {})
        ed = st.data_editor(pd.DataFrame([{"Warna": f or "(tanpa warna)", "Jumlah": sum(x["fill"] == f for x in seats),
                                           "Kategori": base.get(f) or _sum_color_cat(f)} for f in fills]),
                            hide_index=True, key=ekey, disabled=["Warna", "Jumlah"],
                            column_config={"Kategori": st.column_config.SelectboxColumn("Kategori", options=cats, required=True)})
        new["colors"] = {f: k for f, k in zip(fills, ed["Kategori"]) if k != _sum_color_cat(f)}
    st.session_state["sum_cfg"] = new

    detail, skipped = summary_detail(pages, new)
    df = summary_table(detail, new["levels"])
    st.markdown(f"**Hasil hitung: property data status + {'property data position_level' if new['prop'] else 'baris gambar'}**")
    show_summary_table(df)
    if skipped:
        st.caption("Tidak dihitung: " + " · ".join(f"{k} {v}" for k, v in skipped.items()))

    base = {**new, "prop": False}
    df_row = summary_table(summary_detail(pages, base)[0], new["levels"])
    df_prop = summary_table(summary_detail(pages, {**new, "prop": True})[0], new["levels"])
    fixes = fix_list(pages, new)
    st.markdown("#### Yang perlu diperbaiki")
    if not fixes:
        st.success("Tidak ada yang perlu diperbaiki.")
    else:
        todo = pd.DataFrame([{k: v for k, v in r.items() if not k.startswith("_")} for r in fixes])
        st.caption(f"{len(todo)} perbaikan di file Orchart. Kerjakan dari prioritas 1, lalu unggah ulang filenya.")
        st.dataframe(todo.groupby(["Prioritas", "Jenis masalah"]).size().reset_index(name="Jumlah kotak"),
                     hide_index=True, width="stretch")
        a, b = st.columns(2)
        kind = a.selectbox("Jenis masalah", ["(semua)"] + sorted(todo["Jenis masalah"].unique()), key="fix_kind")
        where = b.selectbox("Halaman", ["(semua)"] + sorted(todo["Halaman"].unique()), key="fix_page")
        view = todo[((kind == "(semua)") | (todo["Jenis masalah"] == kind)) & ((where == "(semua)") | (todo["Halaman"] == where))]
        st.dataframe(view.drop(columns="Prioritas"),
                     hide_index=True, width="stretch", column_config={"Jenis masalah": st.column_config.TextColumn(width="large"),
                                    "Tindakan": st.column_config.TextColumn(width="large")})
    with st.expander("Perbandingan jumlah: baris gambar vs property data position_level"):
        both = df_row[["Level", "Total"]].rename(columns={"Total": "Baris gambar"})
        both["position_level"] = df_prop["Total"]
        both["Selisih"] = both["position_level"] - both["Baris gambar"]
        show_summary_table(both)

    out = [{k: v for k, v in d.items() if k not in ("id", "fill")} for d in detail]
    with st.expander(f"Detail kotak yang dihitung ({len(out)})"):
        st.dataframe(pd.DataFrame(out), hide_index=True, width="stretch")
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Summary", index=False)
        df_row.to_excel(xw, sheet_name="Baris gambar", index=False)
        df_prop.to_excel(xw, sheet_name="position_level", index=False)
        pd.DataFrame([{k: v for k, v in r.items() if not k.startswith("_")} for r in fixes]).to_excel(xw, sheet_name="Perlu diperbaiki", index=False)
        pd.DataFrame(out).to_excel(xw, sheet_name="Detail", index=False)
        for ws in xw.book.worksheets:
            for letter in "ABCDEFGH":
                ws.column_dimensions[letter].width = 24
            for row in ws.iter_rows():
                for cl in row:
                    if isinstance(cl.value, str):
                        cl.data_type = "s"  # nama berawalan "=" tidak dianggap rumus
    st.download_button("Unduh Excel", buf.getvalue(), "Summary_MPP.xlsx", key="sum_dl")
    fixed_summary_panel(data, pages, new, fixes)


# --- Excel MPP -> draw.io (kebalikan dari Orchart to Excel) ------------------------
XL_KINDS = {"1": "Active (angka 1)", "S": "Labour Supply (LS)", "J": "Confirmed Join (CJ)", "M": "Onboarded (OB)",
            "O": "Move to Outsource (OS)", "0": "Freeze (0)"}
_GRADE_LEVEL = {"6": 0, "5C": 1, "5B": 2, "5A": 3, "3B": 7, "3A": 8}


def _xl_level(M, r):
    """Indeks level di SUM_LEVELS dari Grade; bila Grade kosong, dari Category 2."""
    g = M.g(r, "Grade").upper().replace(" ", "")
    if g == "3C":
        return 6 if re.search(r"coordinator|koordinator", M.g(r, "Position"), re.I) else 5
    if g in _GRADE_LEVEL:
        return _GRADE_LEVEL[g]
    if g[:1] in ("4", "2", "1"):
        return {"4": 4, "2": 9, "1": 10}[g[:1]]
    name = M.g(r, "Category 2").lower().replace("-", " ")
    return next((i for i, lv in enumerate(SUM_LEVELS) if lv.split(" (")[0].lower().replace("-", " ") == name), None)


def _is_freeze(M, r):
    return "freeze" in (M.g(r, "Incumbent Name") + " " + M.g(r, "Incumbent ID")).lower()


def excel_to_drawio(M, month, kinds, dirs, sec=("TPR",), budget=False):
    """Satu halaman per direktorat. Kotak jabatan biru + kotak nama per kursi, diletakkan di baris level.
    Data MPP tidak punya kolom atasan: garis disusun dari Section > Department > Division > Sub-Directorate."""
    i = M.mi(month)
    org = ["Sub-Directorate", "Division", "Department", "Section"]
    first_year = lambda r: int(M.months[r.f.find("1")][:4]) if "1" in r.f else 2027
    data, skipped = {}, 0
    for r in M.cur:
        d, code = M.g(r, "Directorate"), r.f[i]
        if d not in dirs or code not in kinds:
            continue
        level = _xl_level(M, r)
        if level is None:
            skipped += 1
            continue
        stat, name, fill, red = M.status_of(r), M.g(r, "Incumbent Name") or "Vacant", "#FFFFFF", False
        if code == "0" or _is_freeze(M, r):
            fill, name = "#666666", "Freeze"
        elif code == "S":
            fill, name = "#FFFF00", "Labor Supply"
        elif code == "O" or stat == "outsource":
            fill, name = "#FFFF00", "Outsourcing"
        elif stat in ("vacant", "kosong") or name.lower().startswith("vac"):
            fill, name, red = "#FFFF00" if first_year(r) <= 2026 else "#FFCCCC", "Vacant", True
        elif code == "J" or (M.g(r, "Last Status") if "Last Status" in M.C else "").lower() == "confirmed join":
            fill = "#F2CFEE"
        elif sec and M.g(r, "Incumbent ID").upper().startswith(tuple(sec)):
            fill = "#E8E8E8"
        elif budget and "Project Based?" in M.C and M.g(r, "Project Based?").upper() == "Y":
            fill = "#A0522D"
        key = tuple(M.g(r, c) if c in M.C else "" for c in org)
        data.setdefault(d, {}).setdefault(key, {}).setdefault((level, re.sub(r"(?i)\(LS\)", "[LS]", M.g(r, "Position")) or "(tanpa jabatan)"), []).append((name, fill, red))
    if not data:
        raise LoadError("Tidak ada baris yang cocok dengan pilihan ini.")

    root = ET.Element("mxfile", host="app.diagrams.net")
    for d in sorted(data):
        groups = data[d]
        model = ET.SubElement(ET.SubElement(root, "diagram", name=f"{d} (dari Excel) (by level)", id=f"p{len(root)}"),
                              "mxGraphModel", grid="1", page="0")
        xml = ET.SubElement(model, "root")
        ET.SubElement(xml, "mxCell", id="0")
        ET.SubElement(xml, "mxCell", id="1", parent="0")
        count = [1]

        def obj(text, x, y, w, h, parent, style, **props):
            """<object> dengan properti, sama seperti format Orchart yang diunggah."""
            count[0] += 1
            cid = f"c{len(root)}-{count[0]}"
            o = ET.SubElement(xml, "object", label=html_lib.escape(text, quote=False), id=cid, **props)
            c = ET.SubElement(o, "mxCell", vertex="1", parent=parent, style=f"rounded=0;html=1;{style}")
            ET.SubElement(c, "mxGeometry", x=str(x), y=str(y), width=str(w), height=str(h), attrib={"as": "geometry"})
            return cid

        def box(text, x, y, w, h, fill, extra="", parent="1"):
            count[0] += 1
            cid = f"c{len(root)}-{count[0]}"
            c = ET.SubElement(xml, "mxCell", id=cid, value=html_lib.escape(text, quote=False), vertex="1", parent=parent,
                              style=f"rounded=0;html=1;whiteSpace=wrap;fillColor={fill};strokeColor=#000000;{extra}")
            ET.SubElement(c, "mxGeometry", x=str(x), y=str(y), width=str(w), height=str(h), attrib={"as": "geometry"})
            return cid

        # pecah tumpukan panjang (maks. 10 nama) agar baris level tidak terlalu tinggi
        units = []
        for key in sorted(groups):
            for level, pos in sorted(groups[key]):
                seats = sorted(groups[key][(level, pos)], key=lambda x: (x[0] == "Vacant", x[0]))
                for k in range(0, len(seats), 10):
                    units.append({"key": key, "level": level, "pos": pos, "seats": seats[k:k + 10], "kids": [], "parent": None})
        for u in units:
            above = [p for p in units if p["level"] < u["level"]]
            for depth in (4, 3, 2, 1, 0):
                near = [p for p in above if p["key"][:depth] == u["key"][:depth]]
                if near:
                    u["parent"] = max(near, key=lambda p: p["level"])
                    u["parent"]["kids"].append(u)
                    break

        # tiap cabang punya rentang kolom sendiri, atasan di tengah: kolom di atas setiap bawahan selalu kosong
        def place(u, start):
            width = 0
            for k in u["kids"]:
                width += place(k, start + width)
            u["col"] = start + (max(width, 1) - 1) / 2
            return max(width, 1)

        col = 0
        for u in units:
            if u["parent"] is None:
                col += place(u, col)

        lines = lambda text: max(1, -(-len(text) // 28))
        for u in units:
            u["th"] = 16 * lines(u["pos"]) + 14
            u["nh"] = [15 * lines(n) + 9 for n, _, _ in u["seats"]]
            u["x"] = 320 + 215 * u["col"]
        tall = [max([u["th"] + sum(u["nh"]) for u in units if u["level"] == lv], default=0) for lv in range(len(SUM_LEVELS))]
        heights = [h + 56 if h else 50 for h in tall]
        tops = [sum(heights[:lv]) for lv in range(len(SUM_LEVELS))]

        box(f"Organization Structure {d} - {month_name(month)}", 320, -360, 600, 50, "#FFFFFF", "fontSize=18;fontStyle=1;")
        for n, (label, fill) in enumerate([("Secondment / External Employees", "#E8E8E8"), ("Confirmed Join", "#F2CFEE"),
                                           ("Offering", "#F2AA84"), ("Vacant Positions for 2026", "#FFFF00"),
                                           ("Vacant Positions for 2027", "#FFCCCC"),
                                           ("Vacant not recorded in MPP (Reforecast)", "#D5EFC2"),
                                           ("Budget Project Team", "#A0522D"), ("Freeze Position", "#666666")]):
            box(label, 0, -290 + 26 * n, 260, 26, fill, "align=left;" + ("fontColor=#FFFFFF;" if fill in ("#A0522D", "#666666") else ""))
        for lv, label in enumerate(SUM_LEVELS):
            box(label, 0, tops[lv], 200, heights[lv], "#F2F2F2" if lv % 2 else "#E7F4FA", "fontStyle=1;")

        for u in units:
            u["y"] = y = tops[u["level"]] + 20
            label = SUM_LEVELS[u["level"]]
            group = obj("", u["x"], y, 190, u["th"] + sum(u["nh"]), "1", "container=1;collapsible=0;recursiveResize=0;fillColor=none;strokeColor=none;",
                        position_level=label, headcount=str(len(u["seats"])))
            u["id"] = box(u["pos"], 0, 0, 190, u["th"], "#C0E6F5", "fontStyle=1;fontSize=11;", group)
            y += u["th"]
            for (name, fill, red), h in zip(u["seats"], u["nh"]):
                low = name.lower()
                status = ("freeze" if fill == "#666666" else "rec" if low == "labor supply" else "outsourcing" if low == "outsourcing" else
                          "vac_new" if name == "Vacant" and fill == "#FFCCCC" else "vac" if name == "Vacant" or "(acting)" in low else "existing")
                u["last"] = obj(name, 0, y - u["y"], 190, h, group, f"fillColor={fill};strokeColor=#000000;whiteSpace=wrap;fontSize=11;" +
                                ("fontColor=#FF0000;" if red else "fontColor=#FFFFFF;" if fill in ("#666666", "#A0522D") else ""),
                                status=status, position_level=label)
                y += h
            u["bottom"] = y

        for u in units:
            p = u["parent"]
            if not p:
                continue
            count[0] += 1
            e = ET.SubElement(xml, "mxCell", id=f"c{len(root)}-{count[0]}", edge="1", parent="1", source=p["last"], target=u["id"],
                              style="edgeStyle=orthogonalEdgeStyle;rounded=0;html=1;endArrow=none;strokeColor=#333333;"
                                    "exitX=0.5;exitY=1;exitPerimeter=0;entryX=0.5;entryY=0;entryPerimeter=0;")
            geo = ET.SubElement(e, "mxGeometry", relative="1", attrib={"as": "geometry"})
            pts = ET.SubElement(geo, "Array", attrib={"as": "points"})
            bus = tops[p["level"]] + heights[p["level"]] - 14  # satu jalur mendatar di bawah baris atasan
            for px in (p["x"] + 95, u["x"] + 95):
                ET.SubElement(pts, "mxPoint", x=str(px), y=str(bus))
    _add_summary_tables(root, month)
    return ET.tostring(root, encoding="utf-8"), skipped


def _add_summary_tables(root, month):
    """Tabel "Man Power" di bawah tiap halaman + satu halaman rekap. Angkanya dari pembaca Orchart to Excel;
    semua kotak di bawah judul "Man Power" otomatis tidak ikut dihitung saat file dibaca lagi."""
    pages = read_summary_drawio(ET.tostring(root, encoding="utf-8"))
    levels = SUM_LEVELS[1:]
    detail, _ = summary_detail(pages, {"pages": list(pages), "levels": levels, "cj": "Existing", "of": "Vacant",
                                       "ls": False, "os": False, "colors": {}})

    def draw(xml, prefix, title, df, x0, y0):
        def box(n, text, x, y, w, fill, extra=""):
            c = ET.SubElement(xml, "mxCell", id=f"{prefix}-{n}", value=html_lib.escape(str(text), quote=False), vertex="1",
                              parent="1", style=f"rounded=0;html=1;whiteSpace=wrap;fillColor={fill};strokeColor=#808080;{extra}")
            ET.SubElement(c, "mxGeometry", x=str(x), y=str(y), width=str(w), height="26", attrib={"as": "geometry"})
        box("t", "Man Power", x0, y0, 640, "none", "strokeColor=none;align=left;fontSize=16;fontStyle=1;")
        box("s", title, x0, y0 + 26, 640, "none", "strokeColor=none;align=left;")
        rows = [list(df.columns)] + df.values.tolist()
        for i, row in enumerate(rows):
            bold = i == 0 or i == len(rows) - 1
            x = x0
            for j, value in enumerate(row):
                w = 220 if j == 0 else 120
                box(f"{i}-{j}", value, x, y0 + 60 + 26 * i, w, "#C0E6F5" if i == 0 else "#F2F2F2" if bold else "#FFFFFF",
                    ("fontStyle=1;" if bold else "") + ("align=left;spacingLeft=6;" if j == 0 else ""))
                x += w

    for k, diagram in enumerate(root.findall("diagram")):
        name = diagram.get("name")
        xml = diagram.find("mxGraphModel/root")
        bottom = max(float(g.get("y", 0)) + float(g.get("height", 0)) for g in xml.iter("mxGeometry"))
        df = summary_table([d for d in detail if d["Halaman"] == name], levels)
        draw(xml, f"mp{k}", f"{name.split(' (dari Excel)')[0]} - {month_name(month)}", df, 0, int(bottom) + 60)
    first = ET.Element("diagram", name="Summary", id="summary")
    xml = ET.SubElement(ET.SubElement(first, "mxGraphModel", grid="1", page="0"), "root")
    ET.SubElement(xml, "mxCell", id="0")
    ET.SubElement(xml, "mxCell", id="1", parent="0")
    draw(xml, "all", f"Semua direktorat yang digambar - {month_name(month)}", summary_table(detail, levels), 0, 0)
    root.insert(0, first)


def use_as_structure(data, name):
    st.session_state.update(dio_bytes=data, dio_name=name, dio_hash=hashlib.md5(data).hexdigest())
    for k in ("dio_key", "dio_colors", "dio_pages", "sum_cfg"):
        st.session_state.pop(k, None)


def page_excel_drawio(M):
    st.subheader("Excel to Orchart")
    st.caption("Membuat Orchart (file .drawio) dari Data MPP yang sedang dibuka, satu halaman per direktorat.")
    a, b = st.columns([1, 2])
    ref = M.ref if M.ref in M.months else M.months[0]
    month = a.selectbox("Bulan MPP", M.months, index=M.months.index(ref), format_func=month_name, key="xd_month")
    kinds = b.multiselect("Kursi yang digambar", list(XL_KINDS), default=["1", "S"], format_func=XL_KINDS.get, key="xd_kinds")
    dirs = st.multiselect("Direktorat", M.dirs(), default=M.dirs(), key="xd_dirs")
    with st.expander("Aturan warna"):
        st.caption("Vacant kuning (2026) atau merah muda (2027) menurut bulan aktif pertama. Confirmed Join dari kode CJ atau "
                   "Last Status. Freeze dari tulisan FREEZE. Offering dan Reforecast tidak ada penandanya di Excel.")
        sec = [x.strip().upper() for x in st.text_input("Awalan Incumbent ID untuk Secondment / External", "TPR",
                                                        key="xd_sec").split(",") if x.strip()]
        budget = st.checkbox("Warnai Project Based = Y sebagai Budget Project Team", key="xd_budget")
    try:
        data, skipped = excel_to_drawio(M, month, kinds, dirs, sec, budget)
    except LoadError as ex:
        st.warning(str(ex))
        return
    st.caption("File Orchart berisi halaman Summary (rekap semua) dan tabel Man Power di bawah tiap direktorat.")
    st.info("Data MPP tidak berisi kolom atasan, jadi garis pelaporan adalah perkiraan dari Section, Department, Division, "
            "dan Sub-Directorate. Nama merah (rekomendasi user) juga tidak ada di Excel. Periksa keduanya di file Orchart.")
    if skipped:
        st.warning(f"{skipped} baris tidak digambar karena Grade dan Category 2 kosong atau tidak dikenal.")
    pages = read_summary_drawio(data)  # dibaca balik dengan pembaca Orchart to Excel
    pages = {p: v for p, v in pages.items() if v["seats"]}
    detail, out = summary_detail(pages, {"pages": list(pages), "levels": SUM_LEVELS[1:], "cj": "Existing", "of": "Vacant",
                                         "ls": False, "os": False, "colors": {}})
    show_summary_table(summary_table(detail, SUM_LEVELS[1:]))
    if out:
        st.caption("Digambar tetapi tidak dihitung: " + " · ".join(f"{k} {v}" for k, v in out.items()))
    name = f"Struktur_MPP_{month}.drawio"
    a, b = st.columns(2)
    a.download_button("Unduh file Orchart", data, name, "application/xml", key="xd_dl", type="primary")
    b.button("Pakai di Orchart to Excel dan Struktur vs MPP", key="xd_use", on_click=use_as_structure, args=(data, name))


def landing():
    HERO_LOGO = f'<img class="hero-logo" src="{LOGO_URI}" alt="Logo perusahaan">' if LOGO_URI else ""
    show_html(f"""
<div class="hero">{HERO_LOGO}<div class="eyebrow">PT MASMINDO DWI AREA · ORGANIZATION EXCELLENCE</div>
<div class="title">MPP Mission Control</div>
<div class="lead">Unggah file Excel MPP untuk membuka seluruh dashboard: ringkasan headcount, analisis, analitik, register, Additional, pergerakan, dan kualitas data.
Data hanya dibaca ke memori sesi ini dan tidak disimpan ke server.</div></div>""")
    c1, c2 = st.columns([3, 2], gap="large")
    with c1:
        st.markdown("#### 1. Unggah file Excel MPP")
        up = st.file_uploader("Pilih file .xlsx atau .csv (mis. Data_MPP.xlsx)", type=["xlsx", "xlsm", "csv"], key="xl_up")
        st.markdown("#### 2. Unggah struktur organisasi (opsional)")
        dio = st.file_uploader("File draw.io (.drawio) atau .xml. Dipakai untuk Struktur vs MPP, To Be Confirmed, Confirmed Join, dan Additional dari struktur.", type=["drawio", "xml"], key="dio_up")
        if st.button("Buka dashboard", type="primary", disabled=up is None, key="open_dash"):
            data = up.getvalue()
            st.session_state.update(xl_bytes=data, xl_name=up.name, xl_hash=hashlib.md5(data).hexdigest())
            if dio is not None:
                dd = dio.getvalue()
                st.session_state.update(dio_bytes=dd, dio_name=dio.name, dio_hash=hashlib.md5(dd).hexdigest())
            st.rerun()
        if up is None:
            show_html('<p class="sub">Pilih file Excel MPP dulu, lalu tekan Buka dashboard. File draw.io bisa ditambahkan nanti lewat Pengaturan.</p>')
        show_html("""
<div class="panel"><h3 style="margin-bottom:8px">Format yang dibaca</h3><ul class="steps">
<li>Header dicari otomatis di baris mana pun (tidak harus baris tertentu) dan di sheet mana pun; nama kolom dikenali lewat alias (mis. <b>MPP Id</b> / mpp_id, <b>Position</b> / Jabatan, <b>Incumbent Name</b> / Nama).</li>
<li>Kolom minimal: <b>Position</b> dan salah satu dari <b>MPP Id</b> atau <b>No</b>. Kolom lain opsional; yang tidak ada diberi peringatan.</li>
<li>Kolom bulan boleh berupa tanggal, teks (<b>Dec-26</b>, <b>Des 2026</b>, <b>2026-12</b>) atau angka serial Excel.</li>
<li>Isi sel bulan: <b>1</b> = Active; kosong = Non Active; kode <b>LS, LO, ADEN, OS, CO, AT, NS, CJ, TBC, NRR, MDA</b> dikenali. Kode lain dapat diatur artinya di Pengaturan.</li></ul></div>""")
    with c2:
        show_html("""
<div class="panel"><h3 style="margin-bottom:8px">Fitur yang tersedia</h3><ul class="steps">
<li><b style="color:var(--ok)">Siap</b> Ringkasan, Analisis, Analitik (pivot)</li>
<li><b style="color:var(--ok)">Siap</b> Update MPP, Register MPP, Additional</li>
<li><b style="color:var(--ok)">Siap</b> Pergerakan, Kualitas Data (dari Excel), Ekspor, Diskusi</li>
<li><b style="color:var(--accent)">Aktif bila draw.io diunggah</b> Struktur vs MPP, To Be Confirmed, Confirmed Join</li>
<li><b style="color:var(--accent)">Under maintenance</b> Pemeriksaan Portal dan atasan langsung (butuh data tambahan)</li></ul>
<p class="sub" style="margin-top:14px">Refresh atau menutup halaman akan menghapus data dari sesi. Unduh catatan kerja dari menu Ekspor bila perlu.</p></div>""")


def dio_settings():
    """Unggah, pilih halaman, dan atur warna->status untuk file draw.io."""
    new = st.file_uploader("Unggah atau ganti file .drawio / .xml", type=["drawio", "xml"], key="dio_up2")
    if new is not None:
        dd = new.getvalue()
        h = hashlib.md5(dd).hexdigest()
        if h != st.session_state.get("dio_hash") and h != st.session_state.get("dio_seen"):
            st.session_state["dio_seen"] = h
            for k in ("dio_pages", "dio_colors", "dio_key", "sum_cfg"):
                st.session_state.pop(k, None)
            st.session_state.update(dio_bytes=dd, dio_name=new.name, dio_hash=h)
            st.rerun()
    P, S_ = st.session_state.get("dio_parsed"), st.session_state.get("dio_struk")
    if st.session_state.get("dio_err"):
        st.error(st.session_state["dio_err"])
    if not (P and S_):
        st.caption("Belum ada struktur. Struktur vs MPP tampil under maintenance sampai file diunggah.")
        return
    st.caption(f"{st.session_state['dio_name']} · {len(P['boxes'])} kursi (kotak nama) di {len(P['units'])} unit jabatan · {len(S_['presence'])} MPP Id terpetakan · {len(S_['unmapped'])} kursi belum terpetakan")
    st.caption("Halaman, level, dan arti warna mengikuti pilihan di menu Orchart to Excel.")
    for n in P["notes"]:
        st.write("• " + n)
    if st.button("Hapus struktur organisasi", key="dio_rm"):
        for k in ("dio_bytes", "dio_name", "dio_hash", "dio_key", "dio_parsed", "dio_struk", "dio_pages", "dio_colors", "dio_err"):
            st.session_state.pop(k, None)
        st.rerun()


def settings_popover(meta, notes):
    """Pengaturan pembacaan Excel dan sesi: sheet, batas OB, arti kode sel, catatan baca."""
    with st.popover("⚙ Pengaturan", use_container_width=True):
        st.markdown(f"**File:** {st.session_state['xl_name']}")
        st.caption(f"Sheet '{meta['sheet']}' · header baris {meta['header_row']} · {fmt(meta['rows'])} baris · {meta['months'][2]} bulan ({meta['months'][0]} s.d. {meta['months'][1]})")
        if len(meta["sheets"]) > 1:
            st.selectbox("Sheet data", meta["sheets"], index=meta["sheets"].index(meta["sheet"]), key="sheet_sel", help="Biasanya dipilih otomatis. Ganti bila salah sheet.")
        st.date_input("Batas tanggal join untuk OB", value=st.session_state.get("ob_cutoff", DEFAULT_OB_CUTOFF), key="ob_cutoff",
                      help="Kode MDA di kolom bulan dibaca OB bila tanggal join sebelum tanggal ini, selain itu CJ.")
        st.selectbox("Bulan acuan baseline", st.session_state["pos"]["months"], key="ref_month", format_func=month_name,
                     help="Jumlah angka 1 pada bulan ini dianggap baseline.")
        st.text_input("Nama pencatat", key="by", placeholder="nama Anda untuk log")
        with st.expander("Arti kode di sel bulan"):
            cc = meta["code_counts"]
            cm = {**DEFAULT_CODE_MAP, **{k: v for k, v in st.session_state.get("code_map", {}).items()}}
            rows = [{"Kode": k, "Jumlah sel": n, "Arti": CODE_CHOICES.get(cm.get(k) or cm.get(re.sub(r"[^A-Z0-9]", "", k)), CODE_CHOICES["."])} for k, n in sorted(cc.items(), key=lambda kv: -kv[1])]
            ed = st.data_editor(pd.DataFrame(rows), hide_index=True, key="code_editor", disabled=["Kode", "Jumlah sel"],
                                column_config={"Arti": st.column_config.SelectboxColumn("Arti", options=list(CODE_CHOICES.values()), required=True)}, width="stretch")
            inv = {v: k for k, v in CODE_CHOICES.items()}
            newmap = {r["Kode"]: inv[r["Arti"]] for _, r in ed.iterrows() if inv.get(r["Arti"]) != DEFAULT_CODE_MAP.get(r["Kode"], ".")}
            if newmap != st.session_state.get("code_map", {}):
                st.session_state["code_map"] = newmap
                st.rerun()
            st.caption("Ubah arti kode bila file memakai singkatan lain. Perubahan langsung diterapkan.")
        with st.expander("Struktur organisasi (draw.io)", expanded=not st.session_state.get("dio_bytes")):
            dio_settings()
        if notes:
            with st.expander(f"Catatan pembacaan ({len(notes)})"):
                for n in notes:
                    st.write("• " + n)
        st.divider()
        st.caption("Data tidak disimpan di server. Perubahan hanya ada selama sesi ini; unduh catatan kerja di menu Ekspor.")
        if st.checkbox("Saya ingin mengganti file (catatan kerja sesi ini akan hilang)", key="chg_ok"):
            st.button("Hapus data dan mulai lagi", on_click=reset_all, type="primary")


def nav_menu(tab_label):
    """Baris 1: kelompok menu. Baris 2: halaman dalam kelompok yang sedang dibuka."""
    page = st.session_state["nav"]
    group = next(g for g, items in NAV_GROUPS.items() if page in items)
    last = st.session_state.setdefault("nav_last", {})
    last[group] = page
    with st.container(horizontal=True, key="navgroups"):
        for i, (g, items) in enumerate(NAV_GROUPS.items()):
            st.button(g, key=f"navg_{i}", icon=NAV_ICONS[g], type="primary" if g == group else "tertiary",
                      on_click=goto, args=(last.get(g, items[0]),))
    with st.container(horizontal=True, key="navpages"):
        for p in NAV_GROUPS[group]:
            st.button(tab_label(p), key=f"navp_{PAGES.index(p)}", type="primary" if p == page else "tertiary",
                      on_click=goto, args=(p,))


def main():
    inject_css()
    if "xl_bytes" not in st.session_state:
        landing()
        return
    cutoff = st.session_state.get("ob_cutoff", DEFAULT_OB_CUTOFF)
    code_map = st.session_state.get("code_map", {})
    sheet = st.session_state.get("sheet_sel")
    key = (st.session_state["xl_hash"], cutoff, sheet, json.dumps(code_map, sort_keys=True))
    if st.session_state.get("parsed_key") != key:
        try:
            with st.spinner("Membaca file Excel…"):
                pos, notes, meta = load_mpp_excel(st.session_state["xl_bytes"], st.session_state["xl_name"], cutoff, sheet, code_map)
        except LoadError as ex:
            st.error(f"File tidak bisa dibaca: {ex}")
            st.button("Pilih file lain", on_click=reset_all)
            return
        except Exception as ex:  # format tak terduga
            st.error(f"Terjadi kesalahan saat membaca file: {ex}")
            st.button("Pilih file lain", on_click=reset_all)
            return
        st.session_state.update(parsed_key=key, pos=pos, notes=notes, meta=meta)
    pos, notes, meta = st.session_state["pos"], st.session_state["notes"], st.session_state["meta"]
    months = pos["months"]
    if st.session_state.get("month") not in months:
        st.session_state["month"] = months[0]
    ref_def = "2027-03" if "2027-03" in months else months[min(3, len(months) - 1)]
    if st.session_state.get("ref_month") not in months:
        st.session_state["ref_month"] = ref_def
    events = load_events()
    M = Model(pos, st.session_state["month"], events, st.session_state["ref_month"])
    M.peta = db("peta", {})
    if st.session_state.get("dio_bytes"):
        dkey = (st.session_state["dio_hash"], tuple(st.session_state.get("dio_pages") or ()), json.dumps(st.session_state.get("dio_colors", {}), sort_keys=True),
                st.session_state["parsed_key"], st.session_state["ref_month"],
                json.dumps(st.session_state.get("sum_cfg"), sort_keys=True))
        if st.session_state.get("dio_key") != dkey:
            try:
                with st.spinner("Membaca struktur organisasi…"):
                    P = parse_struktur(st.session_state["dio_bytes"], st.session_state["dio_name"], M.dirs(), st.session_state.get("dio_colors"))
                    S_ = build_struktur(M, P["boxes"], P["source"], P["units"])
                st.session_state.update(dio_key=dkey, dio_parsed=P, dio_struk=S_, dio_err=None)
            except LoadError as ex:
                st.session_state.update(dio_key=dkey, dio_parsed=None, dio_struk=None, dio_err=str(ex))
        M.str = st.session_state.get("dio_struk")
        M.atasan = (M.str or {}).get("atasan", {})
        M._cache = {}
    G = M.gap_items()

    # badge angka di tab: dihitung sekali per perubahan data
    dq_key = (st.session_state["parsed_key"], len(events), sum(1 for e in events if e.get("void")), st.session_state["ref_month"])
    if st.session_state.get("dq_key") != dq_key:
        st.session_state.update(dq_key=dq_key, dq_n=sum(len(c["rows"]) for c in M.dq_checks() if c["sev"] != "info"))
    open_str = sum(1 for i in M.str["items"] if M.str_status(i)[1] in ("pending", "nomppid")) if M.str else 0
    badge = {"Additional": len(G["all"]), "Kualitas Data": st.session_state["dq_n"], "Struktur vs MPP": open_str,
             "Update MPP": sum(1 for u in db("usulan", []) if u.get("status") == "diskusi"),
             "Diskusi": sum(1 for f in db("forum", []) if f.get("status") not in ("selesai", "ditolak"))}
    st.session_state.setdefault("nav", PAGES[0])

    def tab_label(p):
        n = badge.get(p)
        warn = p in ("Struktur vs MPP", "Kualitas Data", "Update MPP")
        return p + (" 🛠" if p in MAINT_PAGES and not M.str else "") + (f" :{'orange' if warn else 'gray'}-badge[{n}]" if n else "")

    with st.container(key="topbar"):
        c1, c2, c3, c4 = st.columns([4.2 if LOGO_URI else 3.2, 4.2 if LOGO_URI else 4.6, 1.0 if LOGO_URI else 1.2, 1.3], vertical_alignment="center")
        with c1:
            logo = f'<img class="brand-logo" src="{LOGO_URI}" alt="Logo perusahaan">' if LOGO_URI else ""
            show_html(f'<div class="brand-wrap">{logo}<div class="brand"><b>MPP Mission Control</b><span title="{esc(pos["source"])}">Baseline: {esc(pos["source"])}</span></div></div>')
        with c2:
            with st.container(key="gs"):
                with st.form("gs_form", border=False, clear_on_submit=False):
                    a, b = st.columns([6, 1.2], vertical_alignment="center")
                    a.text_input("Cari", key="gq", placeholder="Ketik nama, MDA ID, MPP Id, atau role, lalu klik Cari", label_visibility="collapsed")
                    b.form_submit_button("Cari", on_click=do_search)
        with c4:
            settings_popover(meta, notes)
        with st.container(key="navwrap"):
            nav_menu(tab_label)

    who = (st.session_state.get("by") or "").strip() or "anonim"
    page = st.session_state["nav"]
    if st.session_state.get("dio_err"):
        show_html(f'<div class="notice warn">Struktur organisasi: {esc(st.session_state["dio_err"])}</div>')
    for n in notes:
        if n.startswith("Kolom '") and page == "Ringkasan":
            show_html(f'<div class="notice warn">{esc(n)}</div>')
    if page == "Ringkasan":
        page_ringkasan(M)
    elif page == "Analisis":
        page_analisis(M)
    elif page == "Analitik":
        page_analitik(M)
    elif page == "Update MPP":
        page_update(M, who)
    elif page == "Register MPP":
        page_register(M, who)
    elif page == "Additional":
        page_additional(M)
    elif page == "Struktur vs MPP":
        page_struktur(M, who)
    elif page == "Orchart to Excel":
        page_summary()
    elif page == "Excel to Orchart":
        page_excel_drawio(M)
    elif page == "Pergerakan":
        page_pergerakan(M, who)
    elif page == "Kualitas Data":
        page_kualitas(M)
    elif page == "Ekspor":
        page_ekspor(M)
    elif page == "Diskusi":
        page_diskusi(M, who)


main()
