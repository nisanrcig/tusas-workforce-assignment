# -*- coding: utf-8 -*-
"""
Streamlit Web-Based Workforce Assignment Decision Support System

How to run:
    pip install -r requirements.txt
    streamlit run streamlit_atama_app.py

Input files expected:
    1) Job list workbook: sheet usually named "Is_Listesi_Hazir"
    2) Shift + capability workbook: sheets usually named "Vardiya Matrisi" and "Kabiliyet Matrisi"

Main logic:
    - Jobs are prioritized by CAT + need date + rare skill + remaining time.
    - Workers are eligible only if active in the shift and listed in the capability matrix.
    - Capability matrix order matters: workers written earlier are preferred first.
    - Each active worker has a fixed shift capacity, default 7 hours.
    - Planning can be limited to next N active shifts or run until all jobs are completed.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal, getcontext
from typing import Dict, Iterable, List, Optional, Tuple
from pathlib import Path

import pandas as pd
import streamlit as st
import plotly.express as px

# Global chart identity: dark analytical style with vivid accent colors
px.defaults.template = "plotly_white"
px.defaults.color_discrete_sequence = ["#2F43B8", "#FF3036", "#2F43B8", "#FFFFFF", "#7A869A", "#8B0000", "#B8C7D9"]

from openpyxl import load_workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

getcontext().prec = 50

# -----------------------------------------------------------------------------
# App constants
# -----------------------------------------------------------------------------
DEFAULT_JOB_SHEET = "Is_Listesi_Hazir"
DEFAULT_SHIFT_SHEET = "Vardiya Tanım"
DEFAULT_SKILL_SHEET = "Kabiliyet_Matrisi"

SHIFT_CAPACITY_DEFAULT = Decimal("7")
MAX_STEP_DEFAULT = 500

# Bundled demo files for Streamlit Cloud presentation mode.
# If the user does not upload Excel files, the app automatically uses these files.
DEMO_JOB_FILE = Path("demo_data/atama_verileri.xlsx")
DEMO_SHIFT_FILE = Path("demo_data/matrisler.xlsx")


class LocalExcelFile:
    """Small wrapper that behaves like Streamlit UploadedFile for bundled demo files."""
    def __init__(self, path: Path):
        self.path = Path(path)
        self.name = self.path.name

    def getvalue(self) -> bytes:
        return self.path.read_bytes()

LOGO_B64 = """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"""


# -----------------------------------------------------------------------------
# Utility functions
# -----------------------------------------------------------------------------
def normalize_text(value: object) -> str:
    """Normalize Turkish characters and spacing for robust column matching."""
    if pd.isna(value):
        return ""
    s = str(value).strip()
    tr_map = str.maketrans({
        "İ": "I", "ı": "I", "Ğ": "G", "ğ": "G", "Ü": "U", "ü": "U",
        "Ş": "S", "ş": "S", "Ö": "O", "ö": "O", "Ç": "C", "ç": "C",
    })
    s = s.translate(tr_map).upper()
    s = re.sub(r"\s+", " ", s)
    return s




def get_excel_sheet_names(uploaded_file) -> List[str]:
    """Return sheet names from a Streamlit uploaded Excel file without consuming it."""
    if uploaded_file is None:
        return []
    try:
        bio = io.BytesIO(uploaded_file.getvalue())
        return list(pd.ExcelFile(bio).sheet_names)
    except Exception:
        return []

def choose_default_sheet(sheet_names: List[str], preferred: str, alternatives: List[str]) -> int:
    """Find a safe default index for a selectbox."""
    normalized = [normalize_text(x) for x in sheet_names]
    candidates = [preferred] + alternatives
    for cand in candidates:
        n = normalize_text(cand)
        if n in normalized:
            return normalized.index(n)
    return 0



def resolve_sheet_name(uploaded_file_or_bytes, requested: str, alternatives: List[str]) -> str:
    """Resolve Excel sheet name robustly. Handles exact, trimmed, Turkish-normalized and common alternatives."""
    # Accept Streamlit UploadedFile or BytesIO/bytes
    if hasattr(uploaded_file_or_bytes, "getvalue"):
        bio = io.BytesIO(uploaded_file_or_bytes.getvalue())
    elif isinstance(uploaded_file_or_bytes, (bytes, bytearray)):
        bio = io.BytesIO(uploaded_file_or_bytes)
    else:
        try:
            uploaded_file_or_bytes.seek(0)
        except Exception:
            pass
        bio = uploaded_file_or_bytes

    xls = pd.ExcelFile(bio)
    sheets = list(xls.sheet_names)
    if not sheets:
        raise ValueError("Excel dosyasında sheet bulunamadı.")

    candidates = [requested] + alternatives

    # 1) exact match
    for cand in candidates:
        if cand in sheets:
            return cand

    # 2) stripped match
    sheet_strip = {str(sh).strip(): sh for sh in sheets}
    for cand in candidates:
        key = str(cand).strip()
        if key in sheet_strip:
            return sheet_strip[key]

    # 3) normalized Turkish/space match
    sheet_norm = {normalize_text(sh): sh for sh in sheets}
    for cand in candidates:
        key = normalize_text(cand)
        if key in sheet_norm:
            return sheet_norm[key]

    # 4) fuzzy contains match
    for cand in candidates:
        nc = normalize_text(cand).replace(".", " ").replace("_", " ")
        nc = re.sub(r"\s+", " ", nc).strip()
        for sh in sheets:
            ns = normalize_text(sh).replace(".", " ").replace("_", " ")
            ns = re.sub(r"\s+", " ", ns).strip()
            if nc and (nc in ns or ns in nc):
                return sh

    raise ValueError(
        f"'{requested}' adlı sheet bulunamadı. Bu dosyadaki sheetler: {sheets}. "
        "Lütfen sol menüdeki sheet seçiminden doğru sheet'i seç."
    )

def clean_sicil(value: object) -> str:
    if pd.isna(value):
        return ""
    s = str(value).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def clean_part_group(value: object) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip().upper()


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def find_col(df: pd.DataFrame, candidates: Iterable[str], required: bool = True) -> Optional[str]:
    lookup = {normalize_text(c): c for c in df.columns}
    for cand in candidates:
        key = normalize_text(cand)
        if key in lookup:
            return lookup[key]
    if required:
        raise KeyError(f"Kolon bulunamadı: {list(candidates)} | Mevcut kolonlar: {list(df.columns)}")
    return None


def maybe_excel_date(value: object) -> Optional[date]:
    """Convert Excel serial/date-like values to date if possible."""
    if pd.isna(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and 20000 < float(value) < 80000:
        try:
            return (datetime(1899, 12, 30) + timedelta(days=float(value))).date()
        except Exception:
            return None
    try:
        ts = pd.to_datetime(value, errors="coerce", dayfirst=True)
        if pd.notna(ts):
            return ts.date()
    except Exception:
        pass
    return None


def shift_change(tarih: date, vardiya: str) -> Tuple[date, str]:
    if vardiya == "V1":
        return tarih, "V2"
    return tarih + timedelta(days=1), "V1"


def default_start_shift(now: Optional[datetime] = None) -> Tuple[date, str]:
    now = now or datetime.now()
    cutoff = now.replace(hour=15, minute=30, second=0, microsecond=0)
    return now.date(), "V1" if now <= cutoff else "V2"


# -----------------------------------------------------------------------------
# Data preparation
# -----------------------------------------------------------------------------
def prepare_jobs(job_file: io.BytesIO, sheet_name: str) -> pd.DataFrame:
    resolved_sheet = resolve_sheet_name(job_file, sheet_name, ["İş Listesi Hazır", "Is Listesi Hazir", "Sheet1"])
    df = pd.read_excel(job_file, sheet_name=resolved_sheet)
    df = normalize_columns(df)

    mappings = {
        "PARTNO": ["PARTNO", "Parça No", "Parca No", "PN", "PARCA_NUMARASI", "Parça Numarası"],
        "ORDERNO": ["ORDERNO", "Order No", "SERINO", "Serial No"],
        "IHTIYAC_TARIHI": ["IHTIYAC_TARIHI", "İhtiyaç Tarihi", "Ihtiyac Tarihi", "Need Date", "Due Date"],
        "PLANLAMA_SURESI": ["PLANLAMA_SURESI", "Planlama Süresi", "Planlama Suresi", "Final Sure", "Final Süre", "Süre", "Sure"],
        "ParcaGrubu": ["ParcaGrubu", "Parça Grubu", "Parca Grubu", "Eslesen Parca Tipi", "Eşleşen Parça Tipi", "Part Group"],
        "CAT": ["CAT", "Cat", "Öncelik", "Oncelik", "Priority"],
    }

    rename_map = {}
    for standard, candidates in mappings.items():
        required = standard in ["PARTNO", "PLANLAMA_SURESI", "ParcaGrubu"]
        col = find_col(df, candidates, required=required)
        if col is not None:
            rename_map[col] = standard
    df = df.rename(columns=rename_map)

    if "ORDERNO" not in df.columns:
        df["ORDERNO"] = [f"ORDER_{i + 1}" for i in range(len(df))]
    if "IHTIYAC_TARIHI" not in df.columns:
        df["IHTIYAC_TARIHI"] = pd.Timestamp(datetime.now().date())
    if "CAT" not in df.columns:
        df["CAT"] = ""

    optional_cols = [
        "MAINSOIR", "CTC", "DURUMKODU", "ORDER_MIKTAR", "PVS_SURESI_FULL",
        "PVS_SURESI_KALAN", "ISCILIK", "SON_MUHUR_ZAMANI", "SON_MUHUR_KISISI",
        "SON_ISCILIK_ZAMANI", "SON_ISCILIK_KISISI",
    ]
    for col in optional_cols:
        if col not in df.columns:
            df[col] = ""

    df["PARTNO"] = df["PARTNO"].astype(str).str.strip()
    df["ORDERNO"] = df["ORDERNO"].astype(str).str.strip()
    df["ParcaGrubu"] = df["ParcaGrubu"].apply(clean_part_group)
    df["CAT"] = df["CAT"].fillna("").astype(str).str.strip().str.upper()
    df["IHTIYAC_TARIHI"] = pd.to_datetime(df["IHTIYAC_TARIHI"], errors="coerce", dayfirst=True)
    df["PLANLAMA_SURESI"] = pd.to_numeric(df["PLANLAMA_SURESI"], errors="coerce").fillna(0)

    if "RemainingTime" in df.columns:
        df["RemainingTime"] = pd.to_numeric(df["RemainingTime"], errors="coerce").fillna(df["PLANLAMA_SURESI"])
    else:
        df["RemainingTime"] = df["PLANLAMA_SURESI"]

    df["Feed Rate"] = 0.0
    df["Assigned Worker"] = ""
    df["Assigned Worker History"] = ""
    df["Kabiliyet Sırası"] = ""

    df = df[df["PARTNO"].astype(str).str.strip() != ""].copy()
    df = df.drop_duplicates(subset=["PARTNO", "ORDERNO", "ParcaGrubu", "IHTIYAC_TARIHI", "PLANLAMA_SURESI"])
    df = df[(df["PLANLAMA_SURESI"] > 0) & (df["ParcaGrubu"] != "")].copy()
    return df.reset_index(drop=True)


@dataclass
class SkillData:
    capability_df: pd.DataFrame
    person_skills: Dict[str, set]
    skill_order: Dict[str, List[str]]
    skill_rank: Dict[Tuple[str, str], int]


def prepare_capability_matrix(shift_file: io.BytesIO, sheet_name: str) -> SkillData:
    resolved_sheet = resolve_sheet_name(shift_file, sheet_name, ["Kabiliyet Matrisi", "Kabiliyet.Matrisi", "Kabiliyet_Matrisi", "Kabiliyet Normalize", "Kabiliyet_Normalize", "Sheet2"])
    raw = pd.read_excel(shift_file, sheet_name=resolved_sheet, header=None)

    # Remove fully empty rows/columns
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    if raw.empty:
        raise ValueError("Kabiliyet Matrisi sheet'i boş görünüyor.")

    # Find likely part-group column: prefer first non-empty column.
    group_col = raw.columns[0]

    rows = []
    person_skills: Dict[str, set] = {}
    skill_order: Dict[str, List[str]] = {}
    skill_rank: Dict[Tuple[str, str], int] = {}

    for _, row in raw.iterrows():
        group = clean_part_group(row[group_col])
        if group == "" or normalize_text(group) in {"PARCAGRUBU", "PARCA GRUBU", "PART GROUP", "YETKINLIK"}:
            continue

        ordered_workers = []
        rank = 1
        for c in raw.columns[1:]:
            sicil = clean_sicil(row[c])
            if sicil == "" or normalize_text(sicil) in {"SICIL", "SICIL NO", "WORKER ID"}:
                continue
            if sicil not in ordered_workers:
                ordered_workers.append(sicil)
                rows.append({"ParcaGrubu": group, "SICIL": sicil, "Kabiliyet Sırası": rank})
                person_skills.setdefault(sicil, set()).add(group)
                skill_rank[(group, sicil)] = rank
                rank += 1

        if ordered_workers:
            skill_order[group] = ordered_workers

    cap_df = pd.DataFrame(rows)
    if cap_df.empty:
        raise ValueError("Kabiliyet Matrisi okunamadı. İlk sütunda parça grubu, sağında sıralı siciller olmalı.")
    return SkillData(cap_df, person_skills, skill_order, skill_rank)


@dataclass
class ShiftData:
    shift_raw: pd.DataFrame
    person_name_map: Dict[str, str]
    sicil_col: int
    name_col: Optional[int]


def prepare_shift_matrix(shift_file: io.BytesIO, sheet_name: str) -> ShiftData:
    resolved_sheet = resolve_sheet_name(shift_file, sheet_name, ["Vardiya Matrisi", "Vardiya.Matrisi", "Vardiya_Matrisi", "Vardiya Tanım", "Vardiya Tanim", "Vardiya Tanimi", "Sheet1"])
    raw = pd.read_excel(shift_file, sheet_name=resolved_sheet, header=None)
    if raw.empty:
        raise ValueError("Vardiya Matrisi sheet'i boş görünüyor.")

    # Try to locate Sicil and Name columns from visible headers in first 15 rows.
    sicil_col: Optional[int] = None
    name_col: Optional[int] = None

    scan_rows = min(15, len(raw))
    for r in range(scan_rows):
        for c in raw.columns:
            val = normalize_text(raw.at[r, c])
            if val in {"SICIL", "SICIL NO", "SICIL_NO", "WORKER ID", "PERSONEL SICIL"}:
                sicil_col = c
            if val in {"ISIM", "AD SOYAD", "PERSONEL", "WORKER NAME", "PERSONEL ADI"}:
                name_col = c

    # Existing project files usually have B = sicil and C = personnel name.
    if sicil_col is None:
        sicil_col = 1 if raw.shape[1] > 1 else 0
    if name_col is None and raw.shape[1] > sicil_col + 1:
        name_col = sicil_col + 1

    person_name_map: Dict[str, str] = {}
    for r in range(len(raw)):
        sicil = clean_sicil(raw.iat[r, sicil_col])
        if sicil == "" or normalize_text(sicil) in {"SICIL", "SICIL NO"}:
            continue
        name = clean_sicil(raw.iat[r, name_col]) if name_col is not None else sicil
        if name == "" or normalize_text(name) in {"ISIM", "PERSONEL", "AD SOYAD"}:
            name = sicil
        person_name_map[sicil] = name

    return ShiftData(raw, person_name_map, sicil_col, name_col)


def find_date_column(shift_raw: pd.DataFrame, target_date: date) -> Optional[int]:
    for c in shift_raw.columns:
        for r in range(min(20, len(shift_raw))):
            d = maybe_excel_date(shift_raw.at[r, c])
            if d == target_date:
                return c
        # Some files place date values deeper; scan full column if needed.
        series_dates = shift_raw[c].apply(maybe_excel_date)
        if (series_dates == target_date).any():
            return c
    return None


def active_personnel_for_shift(shift_data: ShiftData, target_date: date, vardiya: str, known_workers: Iterable[str]) -> List[str]:
    date_col = find_date_column(shift_data.shift_raw, target_date)
    if date_col is None:
        return []

    known_set = set(known_workers)
    target_code = "I1" if vardiya == "V1" else "I2"
    active = []

    for r in range(len(shift_data.shift_raw)):
        sicil = clean_sicil(shift_data.shift_raw.iat[r, shift_data.sicil_col])
        if not sicil or sicil not in known_set:
            continue
        val = normalize_text(shift_data.shift_raw.at[r, date_col])
        if val == target_code:
            active.append(sicil)

    return active


# -----------------------------------------------------------------------------
# Assignment algorithm
# -----------------------------------------------------------------------------
def classify_priority(row: pd.Series, current_date: date) -> Tuple[int, str]:
    raw_date = pd.to_datetime(row.get("IHTIYAC_TARIHI"), errors="coerce")
    is_due = pd.notna(raw_date) and raw_date.date() <= current_date
    cat = str(row.get("CAT", "")).strip().upper()

    if is_due and cat == "CAT 3":
        return 1, "CAT 3"
    if is_due and cat == "CAT 5":
        return 2, "CAT 5"
    if cat == "CAT 3":
        return 3, "CAT 3"
    if cat == "CAT 5":
        return 4, "CAT 5"
    return 10, "Normal"


def assign_one_shift(
    job_pool: pd.DataFrame,
    active_workers: List[str],
    skill_data: SkillData,
    person_name_map: Dict[str, str],
    current_date: date,
    vardiya: str,
    step: int,
    shift_capacity: Decimal,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    df = job_pool.copy()
    df["RemainingTime"] = pd.to_numeric(df["RemainingTime"], errors="coerce").fillna(0)
    df["PLANLAMA_SURESI"] = pd.to_numeric(df["PLANLAMA_SURESI"], errors="coerce").fillna(0)
    df["Assigned Worker"] = ""
    df["Bu Vardiyada Atanan Süre"] = 0.0
    df["Vardiya Öncesi Kalan Süre"] = df["RemainingTime"].astype(float)

    person_capacity = {w: shift_capacity for w in active_workers}
    person_total_worked = {w: Decimal("0") for w in active_workers}

    priority_pairs = df.apply(lambda row: classify_priority(row, current_date), axis=1)
    df["Priority_Score"] = [x[0] for x in priority_pairs]
    df["Assignment Type"] = [x[1] for x in priority_pairs]

    def skill_count(row: pd.Series) -> int:
        group = clean_part_group(row.get("ParcaGrubu", ""))
        return sum(1 for w in active_workers if group in skill_data.person_skills.get(w, set()))

    df["Skill_Count"] = df.apply(skill_count, axis=1)
    df["Skill_Count_Sort"] = df["Skill_Count"].replace(0, 999999)
    df["IHTIYAC_TARIHI_SORT"] = df["IHTIYAC_TARIHI"].fillna(pd.Timestamp("2099-12-31"))

    df = df.sort_values(
        by=["Priority_Score", "IHTIYAC_TARIHI_SORT", "Skill_Count_Sort", "RemainingTime"],
        ascending=[True, True, True, False],
    ).reset_index(drop=True)

    assignment_rows = []

    for idx in df.index:
        remaining = Decimal(str(df.at[idx, "RemainingTime"]))
        if remaining <= 0:
            continue

        group = clean_part_group(df.at[idx, "ParcaGrubu"])
        ordered_workers = skill_data.skill_order.get(group, [])

        # Capability order is primary. Capacity is secondary only for equal or unexpected conditions.
        eligible = [w for w in ordered_workers if w in active_workers and person_capacity.get(w, Decimal("0")) > 0]
        eligible = sorted(eligible, key=lambda w: (skill_data.skill_rank.get((group, w), 999999), -float(person_capacity[w]), w))

        for sicil in eligible:
            capacity = person_capacity[sicil]
            if capacity <= 0:
                continue

            before = remaining
            work = min(remaining, capacity)
            if work <= 0:
                continue

            person_capacity[sicil] -= work
            person_total_worked[sicil] += work
            remaining -= work

            df.at[idx, "RemainingTime"] = float(remaining)
            df.at[idx, "Assigned Worker"] = sicil
            df.at[idx, "Kabiliyet Sırası"] = str(skill_data.skill_rank.get((group, sicil), ""))
            df.at[idx, "Bu Vardiyada Atanan Süre"] = float(work)

            old_hist = str(df.at[idx, "Assigned Worker History"]).strip()
            if old_hist == "" or old_hist.lower() == "nan":
                df.at[idx, "Assigned Worker History"] = sicil
            elif sicil not in [x.strip() for x in old_hist.split(",")]:
                df.at[idx, "Assigned Worker History"] = old_hist + ", " + sicil

            total_time = Decimal(str(df.at[idx, "PLANLAMA_SURESI"]))
            if total_time > 0:
                df.at[idx, "Feed Rate"] = float(((total_time - remaining) / total_time) * 100)

            assignment_rows.append({
                "Step": step,
                "Tarih": current_date,
                "Vardiya": vardiya,
                "Öncelik": df.at[idx, "Assignment Type"],
                "Parça No": df.at[idx, "PARTNO"],
                "Order No": df.at[idx, "ORDERNO"],
                "Parça Grubu": group,
                "CAT": df.at[idx, "CAT"],
                "İhtiyaç Tarihi": df.at[idx, "IHTIYAC_TARIHI"],
                "Planlama Süresi": float(df.at[idx, "PLANLAMA_SURESI"]),
                "Vardiya Öncesi Kalan Süre": float(before),
                "Bu Vardiyada Atanan Süre": float(work),
                "Kalacak Süre": float(remaining),
                "Tamamlanma Oranı (%)": float(df.at[idx, "Feed Rate"]),
                "Sicil": sicil,
                "İsim": person_name_map.get(sicil, sicil),
                "Kabiliyet Sırası": str(skill_data.skill_rank.get((group, sicil), "")),
                "Atama Geçmişi": df.at[idx, "Assigned Worker History"],
            })

            # One job is assigned to one worker within one shift; remaining work is transferred.
            break

    worker_rows = []
    for sicil, worked in person_total_worked.items():
        worker_rows.append({
            "Step": step,
            "Tarih": current_date,
            "Vardiya": vardiya,
            "Worker ID": sicil,
            "Worker Name": person_name_map.get(sicil, sicil),
            "Total Work Hours": float(worked),
            "Remaining Capacity": float(shift_capacity - worked),
            "Utilization (%)": float(worked / shift_capacity) if shift_capacity > 0 else 0.0,
        })

    drop_cols = ["Skill_Count_Sort", "IHTIYAC_TARIHI_SORT"]
    df = df.drop(columns=drop_cols, errors="ignore")

    return df, pd.DataFrame(assignment_rows), pd.DataFrame(worker_rows)


def output_jobs(df: pd.DataFrame, person_name_map: Dict[str, str]) -> pd.DataFrame:
    df = df.copy()

    # Fill missing last assigned worker from assignment history.
    def last_worker(row: pd.Series) -> str:
        w = clean_sicil(row.get("Assigned Worker", ""))
        if w:
            return w
        hist = str(row.get("Assigned Worker History", "")).strip()
        if hist and hist.lower() != "nan":
            return clean_sicil(hist.split(",")[-1])
        return ""

    df["Assigned Worker"] = df.apply(last_worker, axis=1)
    df["Assigned Worker Name"] = df["Assigned Worker"].map(person_name_map).fillna(df["Assigned Worker"])

    rename_map = {
        "Assignment Type": "Öncelik",
        "PARTNO": "Parça No",
        "ORDERNO": "Order No",
        "ParcaGrubu": "Parça Grubu",
        "IHTIYAC_TARIHI": "İhtiyaç Tarihi",
        "PLANLAMA_SURESI": "Planlama Süresi",
        "RemainingTime": "Kalacak Süre",
        "Assigned Worker": "Sicil",
        "Assigned Worker Name": "İsim",
        "Assigned Worker History": "Atama Geçmişi",
        "Feed Rate": "Tamamlanma Oranı (%)",
        "MAINSOIR": "Main Soir",
        "DURUMKODU": "Durum Kodu",
        "ORDER_MIKTAR": "Order Miktarı",
        "PVS_SURESI_FULL": "Toplam PVS Süresi",
        "PVS_SURESI_KALAN": "Kalan PVS Süresi",
        "ISCILIK": "İşçilik",
        "SON_MUHUR_ZAMANI": "Son Mühür Zamanı",
        "SON_MUHUR_KISISI": "Son Mühürleyen Kişi",
        "SON_ISCILIK_ZAMANI": "Son İşçilik Zamanı",
        "SON_ISCILIK_KISISI": "Son İşçilik Kişisi",
    }
    df = df.rename(columns=rename_map)

    preferred = [
        "Öncelik", "Parça No", "Parça Grubu", "Skill_Count", "Order No", "Main Soir", "CTC",
        "Durum Kodu", "İhtiyaç Tarihi", "Order Miktarı", "Planlama Süresi", "Kalacak Süre",
        "Tamamlanma Oranı (%)", "Sicil", "İsim", "Kabiliyet Sırası", "Atama Geçmişi",
        "Toplam PVS Süresi", "Kalan PVS Süresi", "İşçilik", "Son Mühür Zamanı",
        "Son Mühürleyen Kişi", "Son İşçilik Zamanı", "Son İşçilik Kişisi", "CAT",
    ]
    cols = [c for c in preferred if c in df.columns] + [c for c in df.columns if c not in preferred]
    return df[cols]


def run_assignment(
    job_df: pd.DataFrame,
    shift_data: ShiftData,
    skill_data: SkillData,
    shift_capacity: Decimal,
    planning_mode: str,
    planned_active_shifts: Optional[int],
    start_date: date,
    start_shift: str,
    max_step: int,
    planning_end_date: Optional[date],
) -> Dict[str, pd.DataFrame]:
    pool = job_df.copy()
    tarih, vardiya = start_date, start_shift
    step = 1
    active_step_count = 0

    step_summaries = []
    all_assignments = []
    all_worker_loads = []

    known_workers = sorted(skill_data.person_skills.keys())

    while (pool["RemainingTime"] > 0).any() and step <= max_step:
        if planning_end_date is not None and tarih > planning_end_date:
            break
        if planning_mode == "Belirli aktif vardiya sayısı" and planned_active_shifts is not None:
            if active_step_count >= planned_active_shifts:
                break

        active_workers = active_personnel_for_shift(shift_data, tarih, vardiya, known_workers)
        if len(active_workers) == 0:
            tarih, vardiya = shift_change(tarih, vardiya)
            continue

        pool, assignments, worker_loads = assign_one_shift(
            pool, active_workers, skill_data, shift_data.person_name_map, tarih, vardiya, step, shift_capacity
        )

        assigned_count = 0 if assignments.empty else len(assignments)
        remaining_jobs = int((pool["RemainingTime"] > 0).sum())
        remaining_hours = float(pd.to_numeric(pool["RemainingTime"], errors="coerce").fillna(0).sum())

        step_summaries.append({
            "Step": step,
            "Tarih": tarih,
            "Vardiya": vardiya,
            "Aktif Personel Sayisi": len(active_workers),
            "Bu Step Atanan Is Sayisi": assigned_count,
            "Kalan Is Sayisi": remaining_jobs,
            "Toplam Kalan Saat": remaining_hours,
            "Not": "" if assigned_count > 0 else "Aktif personel var ancak uygun kabiliyet/kapasite nedeniyle atama yapılamadı.",
        })

        if not assignments.empty:
            all_assignments.append(assignments)
        if not worker_loads.empty:
            all_worker_loads.append(worker_loads)

        step += 1
        active_step_count += 1
        tarih, vardiya = shift_change(tarih, vardiya)

        # Safety: if active shifts exist but no assignment is made repeatedly, stop after max_step prevents infinite loops.

    final_jobs = output_jobs(pool, shift_data.person_name_map)
    completed = final_jobs[pd.to_numeric(final_jobs["Kalacak Süre"], errors="coerce").fillna(0) <= 0].copy()
    remaining = final_jobs[pd.to_numeric(final_jobs["Kalacak Süre"], errors="coerce").fillna(0) > 0].copy()

    step_df = pd.DataFrame(step_summaries)
    assignment_df = pd.concat(all_assignments, ignore_index=True) if all_assignments else pd.DataFrame()
    worker_df = pd.concat(all_worker_loads, ignore_index=True) if all_worker_loads else pd.DataFrame()

    return {
        "Tum_Isler": final_jobs,
        "Tamamlanan_Isler": completed,
        "Kalan_Isler": remaining,
        "Step_Ozeti": step_df,
        "Tum_Worker_Loads": worker_df,
        "Vardiya_Bazli_Atamalar": assignment_df,
        "Kabiliyet_Okunan": skill_data.capability_df,
    }


# -----------------------------------------------------------------------------
# Summaries + Excel report generation
# -----------------------------------------------------------------------------
def build_summaries(results: Dict[str, pd.DataFrame]) -> Dict[str, pd.DataFrame]:
    assignments = results.get("Vardiya_Bazli_Atamalar", pd.DataFrame())
    workers = results.get("Tum_Worker_Loads", pd.DataFrame())
    step = results.get("Step_Ozeti", pd.DataFrame())
    all_jobs = results.get("Tum_Isler", pd.DataFrame())

    summaries: Dict[str, pd.DataFrame] = {}

    if not assignments.empty:
        vardiya_summary = assignments.groupby(["Tarih", "Vardiya"], as_index=False).agg(
            Atanan_Is_Sayisi=("Parça No", "count"),
            Atanan_Toplam_Saat=("Bu Vardiyada Atanan Süre", "sum"),
            Ortalama_Tamamlanma=("Tamamlanma Oranı (%)", "mean"),
        )
        summaries["Vardiya_Summary"] = vardiya_summary

        cat_summary = assignments.groupby("CAT", as_index=False).agg(
            Is_Sayisi=("Parça No", "count"),
            Atanan_Saat=("Bu Vardiyada Atanan Süre", "sum"),
        )
        summaries["CAT_Summary"] = cat_summary
    else:
        summaries["Vardiya_Summary"] = pd.DataFrame()
        summaries["CAT_Summary"] = pd.DataFrame()

    summaries["Step_Based_Summary"] = step.copy()

    if not workers.empty:
        worker_summary = workers.groupby(["Worker ID", "Worker Name"], as_index=False).agg(
            Total_Work_Hours=("Total Work Hours", "sum"),
            Average_Utilization=("Utilization (%)", "mean"),
            Worked_Shift_Count=("Step", "count"),
        )
        worker_summary = worker_summary.sort_values("Total_Work_Hours", ascending=False)
        summaries["Worker_Load_Summary"] = worker_summary
    else:
        summaries["Worker_Load_Summary"] = pd.DataFrame()

    if not all_jobs.empty and "Parça Grubu" in all_jobs.columns:
        group_summary = all_jobs.groupby("Parça Grubu", as_index=False).agg(
            Toplam_Is=("Parça No", "count"),
            Kalan_Saat=("Kalacak Süre", "sum"),
            Ortalama_Tamamlanma=("Tamamlanma Oranı (%)", "mean"),
        )
        summaries["Parca_Grubu_Summary"] = group_summary

    return summaries


def build_calendar(assignments: pd.DataFrame) -> pd.DataFrame:
    if assignments.empty:
        return pd.DataFrame()

    assignments = assignments.copy()
    assignments["Slot"] = assignments["Tarih"].astype(str) + " " + assignments["Vardiya"].astype(str)
    assignments["Worker"] = assignments["Sicil"].astype(str) + " - " + assignments["İsim"].astype(str)

    def cell_text(group: pd.DataFrame) -> str:
        lines = []
        for _, r in group.iterrows():
            lines.append(
                f"{r.get('Parça No', '')}\n{r.get('Parça Grubu', '')}\n{r.get('Bu Vardiyada Atanan Süre', 0)} h | {r.get('CAT', '')}"
            )
        return "\n-----\n".join(lines)

    table = assignments.groupby(["Worker", "Slot"]).apply(cell_text).reset_index(name="Plan")
    pivot = table.pivot(index="Worker", columns="Slot", values="Plan").fillna("").reset_index()
    return pivot




def build_worker_task_view(results: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Create a worker-oriented task list after assignment.

    Each row represents one task assignment for a worker in execution order.
    It is designed for the employee screen: the worker chooses their sicil and
    sees part numbers, operation group, shift, assigned duration, remaining time
    and completion percentage.
    """
    assignments = results.get("Vardiya_Bazli_Atamalar", pd.DataFrame())
    if assignments is None or assignments.empty:
        return pd.DataFrame()

    df = assignments.copy()

    # Robust date/order handling
    if "Tarih" in df.columns:
        df["Tarih"] = pd.to_datetime(df["Tarih"], errors="coerce").dt.date
    if "Step" not in df.columns:
        df["Step"] = range(1, len(df) + 1)

    for col in ["Bu Vardiyada Atanan Süre", "Vardiya Öncesi Kalan Süre", "Kalacak Süre", "Tamamlanma Oranı (%)", "Planlama Süresi"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    # Sort by the actual order the worker will see the jobs.
    sort_cols = [c for c in ["Sicil", "Tarih", "Vardiya", "Step"] if c in df.columns]
    if sort_cols:
        df = df.sort_values(sort_cols).reset_index(drop=True)

    # Task sequence per worker.
    if "Sicil" in df.columns:
        df["İş Sırası"] = df.groupby("Sicil").cumcount() + 1
    else:
        df["İş Sırası"] = range(1, len(df) + 1)

    # Work status after the current assigned shift.
    if "Kalacak Süre" in df.columns:
        df["İş Durumu"] = df["Kalacak Süre"].apply(lambda x: "Tamamlandı" if float(x) <= 0 else "Yarım / Devam Edecek")
    else:
        df["İş Durumu"] = ""

    if "Tamamlanma Oranı (%)" in df.columns:
        # In the algorithm this value is 0-100. Keep it readable for workers.
        df["Tamamlanma (%)"] = df["Tamamlanma Oranı (%)"].round(2)

    preferred_cols = [
        "Sicil", "İsim", "İş Sırası", "Step", "Tarih", "Vardiya",
        "Parça No", "Order No", "Parça Grubu", "CAT", "Öncelik",
        "Kabiliyet Sırası", "Vardiya Öncesi Kalan Süre", "Bu Vardiyada Atanan Süre",
        "Kalacak Süre", "Tamamlanma (%)", "İş Durumu",
    ]
    cols = [c for c in preferred_cols if c in df.columns]
    extra = [c for c in df.columns if c not in cols]
    return df[cols + extra]

def autosize_and_style_xlsx(wb) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in ws.iter_rows():
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        for col in ws.columns:
            max_len = 10
            col_letter = get_column_letter(col[0].column)
            for cell in col[:200]:
                val = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, min(len(val), 45))
            ws.column_dimensions[col_letter].width = min(max_len + 2, 35)


def add_dashboard_sheet(wb, results: Dict[str, pd.DataFrame], summaries: Dict[str, pd.DataFrame]) -> None:
    if "Dashboard" in wb.sheetnames:
        del wb["Dashboard"]
    ws = wb.create_sheet("Dashboard", 0)

    dark_blue = "1F4E78"
    green = "70AD47"
    orange = "ED7D31"
    red = "C00000"
    purple = "7030A0"
    light_fill = "EAF2F8"

    ws.merge_cells("A1:H2")
    ws["A1"] = "SHIFT-BASED WORKFORCE ASSIGNMENT DASHBOARD"
    ws["A1"].font = Font(size=18, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor=dark_blue)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A3:H3")
    ws["A3"] = "Skill matrix order, job priority, need date and fixed shift capacity based planning output"
    ws["A3"].fill = PatternFill("solid", fgColor=light_fill)
    ws["A3"].alignment = Alignment(horizontal="center")

    total_jobs = len(results.get("Tum_Isler", []))
    completed = len(results.get("Tamamlanan_Isler", []))
    remaining = len(results.get("Kalan_Isler", []))
    remaining_hours = float(results.get("Kalan_Isler", pd.DataFrame()).get("Kalacak Süre", pd.Series(dtype=float)).sum()) if remaining else 0.0
    planned_shifts = len(results.get("Step_Ozeti", []))
    assigned_hours = float(results.get("Tum_Worker_Loads", pd.DataFrame()).get("Total Work Hours", pd.Series(dtype=float)).sum())
    avg_util = float(results.get("Tum_Worker_Loads", pd.DataFrame()).get("Utilization (%)", pd.Series(dtype=float)).mean()) if not results.get("Tum_Worker_Loads", pd.DataFrame()).empty else 0.0

    kpis = [
        ("Total Jobs", total_jobs, dark_blue),
        ("Completed Jobs", completed, green),
        ("Remaining Jobs", remaining, red),
        ("Remaining Hours", round(remaining_hours, 2), orange),
        ("Planned Shifts", planned_shifts, purple),
        ("Assigned Hours", round(assigned_hours, 2), dark_blue),
        ("Average Utilization", f"{avg_util:.1%}", green),
        ("Capacity", "7 h / worker", "808080"),
    ]
    positions = ["A5", "C5", "E5", "G5", "A9", "C9", "E9", "G9"]
    for (title, value, color), pos in zip(kpis, positions):
        cell = ws[pos]
        start_col = cell.column
        start_row = cell.row
        ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row + 2, end_column=start_col + 1)
        c = ws.cell(start_row, start_col)
        c.value = f"{title}\n{value}"
        c.fill = PatternFill("solid", fgColor=color)
        c.font = Font(color="FFFFFF", bold=True, size=12)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Place Worker Load Summary in the right upper area, as requested.
    worker_summary = summaries.get("Worker_Load_Summary", pd.DataFrame()).head(12)
    ws["J1"] = "Worker Load Summary"
    ws["J1"].font = Font(bold=True, size=13, color="FFFFFF")
    ws["J1"].fill = PatternFill("solid", fgColor=dark_blue)
    if not worker_summary.empty:
        headers = ["Worker", "Hours", "Avg. Util."]
        for c, h in enumerate(headers, start=10):
            ws.cell(2, c).value = h
            ws.cell(2, c).font = Font(bold=True, color="FFFFFF")
            ws.cell(2, c).fill = PatternFill("solid", fgColor=dark_blue)
        for r_idx, (_, row) in enumerate(worker_summary.iterrows(), start=3):
            ws.cell(r_idx, 10).value = f"{row['Worker ID']} - {row['Worker Name']}"
            ws.cell(r_idx, 11).value = float(row["Total_Work_Hours"])
            ws.cell(r_idx, 12).value = float(row["Average_Utilization"])
            ws.cell(r_idx, 12).number_format = "0.0%"

        chart = BarChart()
        chart.type = "bar"
        chart.style = 10
        chart.title = "Worker Load"
        chart.y_axis.title = "Worker"
        chart.x_axis.title = "Hours"
        data = Reference(ws, min_col=11, min_row=2, max_row=2 + len(worker_summary))
        cats = Reference(ws, min_col=10, min_row=3, max_row=2 + len(worker_summary))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 8
        chart.width = 14
        ws.add_chart(chart, "J16")

    # Step summary table lower left.
    step_df = results.get("Step_Ozeti", pd.DataFrame()).head(15)
    ws["A14"] = "Step Summary"
    ws["A14"].font = Font(bold=True, size=13)
    if not step_df.empty:
        for c, h in enumerate(step_df.columns, start=1):
            ws.cell(15, c).value = h
            ws.cell(15, c).font = Font(bold=True, color="FFFFFF")
            ws.cell(15, c).fill = PatternFill("solid", fgColor=dark_blue)
        for r_idx, (_, row) in enumerate(step_df.iterrows(), start=16):
            for c_idx, h in enumerate(step_df.columns, start=1):
                ws.cell(r_idx, c_idx).value = row[h]

    # CAT donut chart bottom right.
    cat_df = summaries.get("CAT_Summary", pd.DataFrame())
    if not cat_df.empty:
        start_row = 31
        ws.cell(start_row, 10).value = "CAT"
        ws.cell(start_row, 11).value = "Assigned Hours"
        for c in [10, 11]:
            ws.cell(start_row, c).font = Font(bold=True, color="FFFFFF")
            ws.cell(start_row, c).fill = PatternFill("solid", fgColor=dark_blue)
        for i, (_, row) in enumerate(cat_df.iterrows(), start=start_row + 1):
            ws.cell(i, 10).value = row["CAT"] if str(row["CAT"]).strip() else "Normal"
            ws.cell(i, 11).value = float(row["Atanan_Saat"])
        chart = DoughnutChart()
        chart.title = "CAT Based Assigned Hours"
        data = Reference(ws, min_col=11, min_row=start_row, max_row=start_row + len(cat_df))
        labels = Reference(ws, min_col=10, min_row=start_row + 1, max_row=start_row + len(cat_df))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(labels)
        chart.holeSize = 45
        chart.height = 7
        chart.width = 9
        ws.add_chart(chart, "J34")

    for col in range(1, 14):
        ws.column_dimensions[get_column_letter(col)].width = 16
    ws.sheet_view.showGridLines = False


def export_excel_report(results: Dict[str, pd.DataFrame]) -> bytes:
    summaries = build_summaries(results)
    calendar = build_calendar(results.get("Vardiya_Bazli_Atamalar", pd.DataFrame()))
    worker_task_view = build_worker_task_view(results)
    manager_extra = build_manager_screen_data(results)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # Data and visual sheets. Dashboard is added later with openpyxl.
        if not calendar.empty:
            calendar.to_excel(writer, sheet_name="Planlama_Takvimi", index=False)
        if not worker_task_view.empty:
            worker_task_view.to_excel(writer, sheet_name="Calisan_Ekrani", index=False)
        for name in ["Atanamayan_Isler", "Gecikme_Analizi", "Darbogaz_Analizi", "Kapasite_Ozeti"]:
            df_extra = manager_extra.get(name, pd.DataFrame())
            if df_extra is not None and not df_extra.empty:
                df_extra.to_excel(writer, sheet_name=name[:31], index=False)
        for name, df in summaries.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
        for name in ["Tum_Isler", "Tamamlanan_Isler", "Kalan_Isler", "Step_Ozeti", "Tum_Worker_Loads", "Vardiya_Bazli_Atamalar", "Kabiliyet_Okunan"]:
            results.get(name, pd.DataFrame()).to_excel(writer, sheet_name=name[:31], index=False)

    output.seek(0)
    wb = load_workbook(output)
    add_dashboard_sheet(wb, results, summaries)
    autosize_and_style_xlsx(wb)

    final = io.BytesIO()
    wb.save(final)
    final.seek(0)
    return final.getvalue()



# -----------------------------------------------------------------------------


# -----------------------------------------------------------------------------
# Manager / exception analysis helpers
# -----------------------------------------------------------------------------
def build_unassigned_analysis(results: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    jobs = results.get("Kalan_Isler", pd.DataFrame()).copy()
    if jobs is None or jobs.empty:
        return pd.DataFrame()
    cap = results.get("Kabiliyet_Okunan", pd.DataFrame()).copy()
    known_groups = set(cap["ParcaGrubu"].astype(str).str.strip().str.upper()) if not cap.empty and "ParcaGrubu" in cap.columns else set()
    assignments = results.get("Vardiya_Bazli_Atamalar", pd.DataFrame()).copy()
    assigned_keys = set(assignments["Parça No"].astype(str).str.strip()) if not assignments.empty and "Parça No" in assignments.columns else set()

    def reason(row: pd.Series) -> str:
        part = str(row.get("Parça No", "")).strip()
        group = str(row.get("Parça Grubu", "")).strip().upper()
        hist = str(row.get("Atama Geçmişi", "")).strip()
        if not group or group.lower() == "nan":
            return "Parça grubu eksik"
        if known_groups and group not in known_groups:
            return "Kabiliyet matrisinde parça grubu yok"
        if (not hist or hist.lower() == "nan") and part not in assigned_keys:
            return "Planlanan vardiyalarda uygun aktif personel bulunamadı"
        return "Kısmi atandı; kalan süre için kapasite/vardiya yetmedi"

    jobs["Atanamama Nedeni"] = jobs.apply(reason, axis=1)
    jobs["Kalan Saat"] = pd.to_numeric(jobs.get("Kalacak Süre", 0), errors="coerce").fillna(0)
    if "Planlama Süresi" in jobs.columns:
        jobs["Planlama Süresi"] = pd.to_numeric(jobs["Planlama Süresi"], errors="coerce").fillna(0)
    if "Tamamlanma Oranı (%)" in jobs.columns:
        jobs["Tamamlanma Oranı (%)"] = pd.to_numeric(jobs["Tamamlanma Oranı (%)"], errors="coerce").fillna(0).round(2)
    preferred = ["Atanamama Nedeni", "Öncelik", "Parça No", "Order No", "Parça Grubu", "CAT", "İhtiyaç Tarihi", "Planlama Süresi", "Kalan Saat", "Tamamlanma Oranı (%)", "Sicil", "İsim", "Atama Geçmişi"]
    cols = [c for c in preferred if c in jobs.columns] + [c for c in jobs.columns if c not in preferred]
    return jobs[cols].sort_values(["Atanamama Nedeni", "Kalan Saat"], ascending=[True, False])


def build_due_date_analysis(results: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    jobs = results.get("Tum_Isler", pd.DataFrame()).copy()
    assignments = results.get("Vardiya_Bazli_Atamalar", pd.DataFrame()).copy()
    if jobs is None or jobs.empty:
        return pd.DataFrame()
    if "İhtiyaç Tarihi" in jobs.columns:
        jobs["İhtiyaç Tarihi"] = pd.to_datetime(jobs["İhtiyaç Tarihi"], errors="coerce").dt.date
    if "Tarih" in assignments.columns:
        assignments["Tarih"] = pd.to_datetime(assignments["Tarih"], errors="coerce").dt.date
    finish_map = assignments.groupby("Parça No")["Tarih"].max().to_dict() if not assignments.empty and "Parça No" in assignments.columns and "Tarih" in assignments.columns else {}
    rows = []
    for _, row in jobs.iterrows():
        part = str(row.get("Parça No", "")).strip()
        need = row.get("İhtiyaç Tarihi", pd.NaT)
        finish = finish_map.get(part)
        remaining = float(pd.to_numeric(pd.Series([row.get("Kalacak Süre", 0)]), errors="coerce").fillna(0).iloc[0])
        completed = remaining <= 0
        if pd.isna(need) or need is None:
            status, delay = "İhtiyaç tarihi yok", None
        elif finish is None:
            status, delay = "Planlanmadı", None
        else:
            delay = max(0, (finish - need).days)
            if completed and delay == 0:
                status = "Zamanında tamamlandı"
            elif completed and delay > 0:
                status = "Gecikti"
            elif not completed and finish > need:
                status = "Tamamlanmadı - gecikme riski"
            else:
                status = "Tamamlanmadı - takip edilmeli"
        rows.append({
            "Durum": status,
            "Parça No": part,
            "Order No": row.get("Order No", ""),
            "Parça Grubu": row.get("Parça Grubu", ""),
            "CAT": row.get("CAT", ""),
            "Öncelik": row.get("Öncelik", ""),
            "İhtiyaç Tarihi": need,
            "Planlanan Son İşlem Tarihi": finish,
            "Gecikme Günü": delay,
            "Kalan Süre": remaining,
            "Tamamlanma Oranı (%)": row.get("Tamamlanma Oranı (%)", 0),
            "Sicil": row.get("Sicil", ""),
            "İsim": row.get("İsim", ""),
        })
    df = pd.DataFrame(rows)
    order = {"Gecikti": 1, "Tamamlanmadı - gecikme riski": 2, "Tamamlanmadı - takip edilmeli": 3, "Planlanmadı": 4, "Zamanında tamamlandı": 5, "İhtiyaç tarihi yok": 6}
    df["_sort"] = df["Durum"].map(order).fillna(99)
    df["Gecikme Günü"] = pd.to_numeric(df["Gecikme Günü"], errors="coerce")
    return df.sort_values(["_sort", "Gecikme Günü"], ascending=[True, False]).drop(columns=["_sort"])


def build_manager_screen_data(results: Dict[str, pd.DataFrame]) -> Dict[str, pd.DataFrame]:
    out = dict(build_summaries(results))
    assignments = results.get("Vardiya_Bazli_Atamalar", pd.DataFrame()).copy()
    worker_loads = results.get("Tum_Worker_Loads", pd.DataFrame()).copy()
    all_jobs = results.get("Tum_Isler", pd.DataFrame()).copy()
    out["Atanamayan_Isler"] = build_unassigned_analysis(results)
    out["Gecikme_Analizi"] = build_due_date_analysis(results)
    if not all_jobs.empty and "Parça Grubu" in all_jobs.columns:
        tmp = all_jobs.copy()
        tmp["Kalacak Süre"] = pd.to_numeric(tmp.get("Kalacak Süre", 0), errors="coerce").fillna(0)
        tmp["Planlama Süresi"] = pd.to_numeric(tmp.get("Planlama Süresi", 0), errors="coerce").fillna(0)
        tmp["Tamamlanma Oranı (%)"] = pd.to_numeric(tmp.get("Tamamlanma Oranı (%)", 0), errors="coerce").fillna(0)
        bottleneck = tmp.groupby("Parça Grubu", as_index=False).agg(Toplam_Is=("Parça No", "count"), Toplam_Saat=("Planlama Süresi", "sum"), Kalan_Saat=("Kalacak Süre", "sum"), Ortalama_Tamamlanma=("Tamamlanma Oranı (%)", "mean"))
        bottleneck["Risk Skoru"] = bottleneck["Kalan_Saat"] * (1 - bottleneck["Ortalama_Tamamlanma"] / 100)
        out["Darbogaz_Analizi"] = bottleneck.sort_values("Risk Skoru", ascending=False)
    if not worker_loads.empty:
        wl = worker_loads.copy()
        wl["Total Work Hours"] = pd.to_numeric(wl.get("Total Work Hours", 0), errors="coerce").fillna(0)
        wl["Remaining Capacity"] = pd.to_numeric(wl.get("Remaining Capacity", 0), errors="coerce").fillna(0)
        cap = wl.groupby(["Tarih", "Vardiya"], as_index=False).agg(Kullanilan_Kapasite=("Total Work Hours", "sum"), Bos_Kapasite=("Remaining Capacity", "sum"), Aktif_Personel=("Worker ID", "count"))
        total = cap["Kullanilan_Kapasite"] + cap["Bos_Kapasite"]
        cap["Kapasite_Kullanim_%"] = (cap["Kullanilan_Kapasite"] / total.replace(0, pd.NA) * 100).fillna(0)
        out["Kapasite_Ozeti"] = cap
    if not assignments.empty and "Parça Grubu" in assignments.columns:
        pg = assignments.copy()
        pg["Bu Vardiyada Atanan Süre"] = pd.to_numeric(pg.get("Bu Vardiyada Atanan Süre", 0), errors="coerce").fillna(0)
        out["ParcaGrubu_Atama_Summary"] = pg.groupby("Parça Grubu", as_index=False).agg(Atanan_Is=("Parça No", "count"), Atanan_Saat=("Bu Vardiyada Atanan Süre", "sum")).sort_values("Atanan_Saat", ascending=False)
    return out

# Streamlit UI
# -----------------------------------------------------------------------------
def render_results(results: Dict[str, pd.DataFrame], excel_bytes: bytes) -> None:
    """Render role-based result screens with manager and employee panels."""
    st.success("Atama tamamlandı. Rol bazlı ekranlar ve Excel raporu oluşturuldu.")

    manager_data = build_manager_screen_data(results)
    summaries = build_summaries(results)
    assignments = results.get("Vardiya_Bazli_Atamalar", pd.DataFrame())
    calendar = build_calendar(assignments)
    worker_task_view = build_worker_task_view(results)
    unassigned = manager_data.get("Atanamayan_Isler", pd.DataFrame())
    due = manager_data.get("Gecikme_Analizi", pd.DataFrame())

    total_jobs = len(results.get("Tum_Isler", pd.DataFrame()))
    completed_jobs = len(results.get("Tamamlanan_Isler", pd.DataFrame()))
    remaining_jobs = len(results.get("Kalan_Isler", pd.DataFrame()))
    planned_steps = len(results.get("Step_Ozeti", pd.DataFrame()))
    worker_loads = results.get("Tum_Worker_Loads", pd.DataFrame())
    assigned_hours = float(worker_loads.get("Total Work Hours", pd.Series(dtype=float)).sum()) if not worker_loads.empty else 0
    delayed_count = int(due["Durum"].isin(["Gecikti", "Tamamlanmadı - gecikme riski"]).sum()) if not due.empty and "Durum" in due.columns else 0

    render_css = """
    <style>
    :root {
        --page: #F6F8FC;
        --panel: #FFFFFF;
        --panel-soft: #FFFFFF;
        --ink: #161A1F;
        --muted: #596273;
        --line: #DDE3F2;
        --navy: #2F43B8;
        --red: #FF3036;
        --blue: #2F43B8;
        --soft-blue: #EEF3F8;
        --soft-red: #FBEAEC;
    }
    .stApp { background: #F6F8FC; color: #161A1F; font-family:"Aptos","Trebuchet MS","Segoe UI",sans-serif; }
    html, body, [class*="css"] {font-family:"Aptos","Trebuchet MS","Segoe UI",sans-serif !important;}
    .block-container {padding-top: 1rem; padding-bottom: 2.4rem; max-width: 1500px;}
    .brand-header {
        background: #FFFFFF;
        border: 1px solid var(--line);
        border-left: 8px solid var(--red);
        border-radius: 0;
        padding: 26px 28px;
        margin-bottom: 22px;
        box-shadow:none;
    }
    .brand-wrap {display:flex; align-items:center; gap:22px;}
    .brand-logo {
        width:96px; min-width:96px; height:96px; border-radius:18px;
        background:#ffffff; border:1px solid #E2E7F6; display:flex; align-items:center; justify-content:center;
        box-shadow: 0 8px 18px rgba(11,31,58,.08);
    }
    .brand-logo img {max-width:64px; max-height:80px; object-fit:contain;}
    .brand-kicker {font-size:12px; font-weight:800; letter-spacing:.18em; text-transform:uppercase; color:#FF3036; margin-bottom:6px;}
    .brand-title {font-size:30px; font-weight:900; color:#23348F; line-height:1.08; margin-bottom:8px; font-family:"Trebuchet MS","Aptos","Segoe UI",sans-serif;}
    .brand-subtitle {font-size:15px; color:#5E6B7A; line-height:1.55; max-width:950px;}
    .section-title {font-size:26px; font-weight:900; color:#23348F; margin:18px 0 4px 0; letter-spacing:-.3px;}
    .section-title:after {content:""; display:block; width:120px; height:3px; border-radius:0; margin-top:10px; background:#FF3036;}
    .section-subtitle {color:#5E6B7A; font-size:14px; margin-bottom:22px;}
    div[data-testid="stMetric"] {
        background:transparent; border:none; border-radius:0; padding:10px 2px 16px 2px; box-shadow:none;
        border-top:1px solid #DDE3F2; min-height:auto;
    }
    div[data-testid="stMetric"]:before {content:""; display:block; width:44px; height:5px; border-radius:999px; margin-bottom:12px; background:#2F43B8;}
    div[data-testid="stMetricLabel"] {color:#607080; font-size:12px; font-weight:800; text-transform:uppercase; letter-spacing:.08em;}
    div[data-testid="stMetricValue"] {color:#23348F; font-size:30px; font-weight:900;}
    div[data-testid="stTabs"] button {font-weight:800; color:#161A1F; border-radius:0; background:transparent !important; border-bottom:3px solid transparent !important;}
    div[data-testid="stTabs"] button[aria-selected="true"] {background:transparent !important; color:#2F43B8; border-bottom:3px solid #FF3036 !important;}
    .stDataFrame, div[data-testid="stTable"] {border-radius:0; overflow:hidden; border-top:2px solid #2F43B8; border-left:none; border-right:none; border-bottom:none; box-shadow:none;}
    .stDownloadButton > button, .stButton > button {
        border-radius:0; font-weight:800; border:1px solid #2F43B8 !important;
        background:#2F43B8 !important; color:#FFFFFF !important;
    }
    .stDownloadButton > button:hover, .stButton > button:hover {background:#FF3036 !important; border-color:#FF3036 !important;}
    .element-container:has(.stPlotlyChart) {
        background:transparent; border-top:2px solid #2F43B8; border-left:none; border-right:none; border-bottom:none; border-radius:0; padding:8px 0 0 0; box-shadow:none;
    }

    p, li, label, span, div[data-testid="stMarkdownContainer"] {
        color: #161A1F;
    }
    .app-subtitle, .brand-subtitle, .section-subtitle, .feature-card span {
        color: #596273 !important;
    }
    h1, h2, h3, .app-title, .brand-title, .section-title {
        color: #23348F !important;
    }

    /* V16 visual refresh: geometric header, command strip, and cleaner non-card sections */
    .app-header, .brand-header {
        position: relative;
        overflow: hidden;
        background: linear-gradient(120deg, #FFFFFF 0%, #F6F8FC 72%, #EEF2FF 100%) !important;
        border: 1px solid #DDE3F2 !important;
        border-left: 9px solid #FF3036 !important;
        border-radius: 0 0 26px 0 !important;
        box-shadow: 0 18px 45px rgba(47,67,184,.10) !important;
    }
    .app-header:before, .brand-header:before, .app-header:after, .brand-header:after {
        content: none !important;
        display: none !important;
    }
    .brand-wrap { position: relative; z-index: 1; }
    .brand-logo {
        border-radius: 18px 4px 18px 4px !important;
        border: 1px solid #DDE3F2 !important;
        background: linear-gradient(135deg, #FFFFFF 0%, #F7F9FF 100%) !important;
        box-shadow: 0 12px 28px rgba(47,67,184,.12) !important;
    }
    .app-kicker, .brand-kicker {
        color: #161A1F !important;
        font-size: 12px !important;
        font-weight: 900 !important;
        letter-spacing: .22em !important;
    }
    .app-title, .brand-title {
        color: #23348F !important;
        font-family: "Trebuchet MS", "Aptos", "Segoe UI", sans-serif !important;
        letter-spacing: -1.15px !important;
    }
    .app-subtitle, .brand-subtitle {
        max-width: 980px !important;
        font-size: 15.5px !important;
        color: #596273 !important;
    }
    .feature-grid {
        display: grid !important;
        grid-template-columns: repeat(4, minmax(0, 1fr)) !important;
        gap: 18px !important;
        margin: 18px 0 26px 0 !important;
        background: transparent !important;
        border-top: none !important;
        border-bottom: none !important;
        box-shadow: none !important;
    }
    .feature-card {
        display: block !important;
        border: 1px solid #DDE3F2 !important;
        border-radius: 18px !important;
        padding: 22px 22px 18px 22px !important;
        min-height: 168px !important;
        box-shadow: 0 6px 18px rgba(47,67,184,.06) !important;
        background: #FFFFFF !important;
    }
    .feature-card:last-child { border-right: 1px solid #DDE3F2 !important; }
    .feature-card b {
        color: #161A1F !important;
        font-size: 15px !important;
        letter-spacing: .01em !important;
    }
    .feature-card span {
        color: #596273 !important;
        font-size: 13px !important;
    }
    .accent-line {
        width: 36px !important;
        height: 4px !important;
        border-radius: 0 !important;
        background: #FF3036 !important;
        margin-bottom: 13px !important;
    }
    .section-title {
        color: #23348F !important;
        font-family: "Trebuchet MS", "Aptos", "Segoe UI", sans-serif !important;
    }
    div[data-testid="stMetric"] {
        background: #FFFFFF !important;
        border: 0 !important;
        border-top: 1px solid #DDE3F2 !important;
        border-bottom: 1px solid #DDE3F2 !important;
        padding: 16px 4px !important;
        box-shadow: none !important;
    }
    div[data-testid="stMetric"]:before {
        background: #2F43B8 !important;
        border-radius: 0 !important;
    }
    div[data-testid="stMetricValue"] {
        color: #161A1F !important;
        font-family: "Trebuchet MS", "Aptos", "Segoe UI", sans-serif !important;
    }
    div[data-testid="stRadio"] > div {
        background: #FFFFFF;
        border-top: 1px solid #DDE3F2;
        border-bottom: 1px solid #DDE3F2;
        padding: 10px 0;
    }
    div[data-testid="stTabs"] button {
        border-radius: 0 !important;
        background: transparent !important;
        border-bottom: 3px solid transparent !important;
        color: #161A1F !important;
    }
    div[data-testid="stTabs"] button[aria-selected="true"] {
        border-bottom: 3px solid #FF3036 !important;
        color: #23348F !important;
    }
    div[data-testid="stTabs"] [data-baseweb="tab-border"] { display:none !important; }
    .element-container:has(.stPlotlyChart) {
        background: #FFFFFF !important;
        border: 0 !important;
        border-top: 2px solid #2F43B8 !important;
        border-radius: 0 !important;
        box-shadow: none !important;
        padding-top: 10px !important;
    }


    /* V17 naming and typography refinement */
    .app-kicker, .brand-kicker {
        display:block !important;
        color: #2F43B8 !important;
        font-size: 12px !important;
        font-weight: 900 !important;
        letter-spacing: .22em !important;
        text-transform: uppercase !important;
    }
    .app-title, .brand-title {
        color: #161A1F !important;
        font-family: "Trebuchet MS", "Aptos", "Segoe UI", sans-serif !important;
        font-weight: 900 !important;
        letter-spacing: -1.1px !important;
    }
    .app-subtitle, .brand-subtitle {
        color: #596273 !important;
        max-width: 1040px !important;
    }
    .section-title {
        color: #161A1F !important;
    }
    div[data-testid="stMetricValue"] {
        color: #161A1F !important;
    }

    </style>
    <div class="section-title">Sonuç Panosu</div>
    <div class="section-subtitle">Atama sonuçları, yönetici ve çalışan ekranları aşağıda listelenmiştir.</div>
    """
    st.markdown(render_css, unsafe_allow_html=True)

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Toplam İş", total_jobs)
    k2.metric("Tamamlanan", completed_jobs)
    k3.metric("Kalan", remaining_jobs)
    k4.metric("Planlanan Step", planned_steps)
    k5.metric("Atanan Saat", round(assigned_hours, 2))
    k6.metric("Gecikme/Risk", delayed_count)

    role = st.radio("Panel Seçimi", ["Yönetici Paneli", "Çalışan Paneli", "Detaylı Veri ve Rapor"], horizontal=True, key="role_screen_selector")

    if role == "Yönetici Paneli":
        st.markdown('<div class="section-title">Yönetici Paneli</div><div class="section-subtitle">Kapasite, darboğaz, atanamayan işler ve due date takibi.</div>', unsafe_allow_html=True)
        tab_overview, tab_unassigned, tab_due, tab_calendar = st.tabs(["Genel Yönetici Özeti", "Atanamayan İşler", "Gecikme / Due Date", "Planlama Takvimi"])

        with tab_overview:
            left, right = st.columns([1.1, 1])
            with left:
                st.subheader("Vardiya Bazlı Kapasite Kullanımı")
                cap = manager_data.get("Kapasite_Ozeti", pd.DataFrame())
                if cap is not None and not cap.empty:
                    cap = cap.copy()
                    cap["Slot"] = cap["Tarih"].astype(str) + " " + cap["Vardiya"].astype(str)
                    fig = px.bar(cap, x="Slot", y=["Kullanilan_Kapasite", "Bos_Kapasite"], title="Kullanılan ve Boş Kapasite", barmode="stack")
                    fig.update_layout(height=360, legend_title_text="Kapasite")
                    st.plotly_chart(fig, use_container_width=True)
                    st.dataframe(cap, use_container_width=True, height=210)
                else:
                    st.info("Kapasite özeti oluşmadı.")
            with right:
                st.subheader("Worker Load Summary")
                ws = summaries.get("Worker_Load_Summary", pd.DataFrame())
                if ws is not None and not ws.empty:
                    top_ws = ws.head(15).copy()
                    fig = px.bar(top_ws.sort_values("Total_Work_Hours"), x="Total_Work_Hours", y="Worker Name", orientation="h", title="En Çok Yük Alan Personel")
                    fig.update_layout(height=360, yaxis_title="Personel", xaxis_title="Toplam Saat")
                    st.plotly_chart(fig, use_container_width=True)
                    st.dataframe(ws, use_container_width=True, height=210)
                else:
                    st.info("Worker load verisi yok.")

            c1, c2 = st.columns([1, 1])
            with c1:
                st.subheader("Parça Grubu Darboğaz Analizi")
                bottleneck = manager_data.get("Darbogaz_Analizi", pd.DataFrame())
                if bottleneck is not None and not bottleneck.empty:
                    fig = px.bar(bottleneck.head(12), x="Parça Grubu", y="Kalan_Saat", title="Parça Grubu Bazlı Kalan Saat")
                    fig.update_layout(height=330, xaxis_tickangle=-30)
                    st.plotly_chart(fig, use_container_width=True)
                    st.dataframe(bottleneck, use_container_width=True, height=220)
                else:
                    st.info("Darboğaz verisi yok.")
            with c2:
                st.subheader("CAT Bazlı Atanan Saat")
                cat_summary = summaries.get("CAT_Summary", pd.DataFrame())
                if cat_summary is not None and not cat_summary.empty:
                    fig = px.pie(cat_summary, names="CAT", values="Atanan_Saat", hole=0.45, title="CAT Dağılımı")
                    fig.update_layout(height=330)
                    st.plotly_chart(fig, use_container_width=True)
                    st.dataframe(cat_summary, use_container_width=True, height=220)
                else:
                    st.info("CAT summary oluşmadı.")

        with tab_unassigned:
            st.subheader("Atanamayan / Tamamlanmamış İşler")
            if unassigned is None or unassigned.empty:
                st.success("Planlama sonucunda kalan veya atanamayan iş görünmüyor.")
            else:
                r1, r2, r3 = st.columns(3)
                r1.metric("Kalan İş", len(unassigned))
                r2.metric("Toplam Kalan Saat", round(float(pd.to_numeric(unassigned.get("Kalan Saat", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()), 2))
                r3.metric("Atanamama Nedeni", unassigned["Atanamama Nedeni"].nunique() if "Atanamama Nedeni" in unassigned.columns else 0)
                if "Atanamama Nedeni" in unassigned.columns:
                    reason_summary = unassigned.groupby("Atanamama Nedeni", as_index=False).agg(Is_Sayisi=("Parça No", "count"), Kalan_Saat=("Kalan Saat", "sum")).sort_values("Kalan_Saat", ascending=False)
                    col_a, col_b = st.columns([1, 1])
                    with col_a:
                        fig = px.bar(reason_summary, x="Atanamama Nedeni", y="Kalan_Saat", title="Nedene Göre Kalan Saat")
                        fig.update_layout(height=350, xaxis_tickangle=-25)
                        st.plotly_chart(fig, use_container_width=True)
                    with col_b:
                        fig = px.pie(reason_summary, names="Atanamama Nedeni", values="Is_Sayisi", hole=0.4, title="Nedene Göre İş Sayısı")
                        fig.update_layout(height=350)
                        st.plotly_chart(fig, use_container_width=True)
                filters = st.columns(3)
                with filters[0]:
                    reason_opts = ["Tümü"] + sorted(unassigned.get("Atanamama Nedeni", pd.Series(dtype=str)).dropna().astype(str).unique().tolist())
                    selected_reason = st.selectbox("Atanamama nedeni", reason_opts)
                with filters[1]:
                    group_opts = ["Tümü"] + sorted(unassigned.get("Parça Grubu", pd.Series(dtype=str)).dropna().astype(str).unique().tolist())
                    selected_group = st.selectbox("Parça grubu", group_opts, key="unassigned_group")
                with filters[2]:
                    cat_opts = ["Tümü"] + sorted(unassigned.get("CAT", pd.Series(dtype=str)).dropna().astype(str).unique().tolist())
                    selected_cat = st.selectbox("CAT", cat_opts, key="unassigned_cat")
                filtered = unassigned.copy()
                if selected_reason != "Tümü" and "Atanamama Nedeni" in filtered.columns:
                    filtered = filtered[filtered["Atanamama Nedeni"].astype(str) == selected_reason]
                if selected_group != "Tümü" and "Parça Grubu" in filtered.columns:
                    filtered = filtered[filtered["Parça Grubu"].astype(str) == selected_group]
                if selected_cat != "Tümü" and "CAT" in filtered.columns:
                    filtered = filtered[filtered["CAT"].astype(str) == selected_cat]
                st.dataframe(filtered, use_container_width=True, height=460)

        with tab_due:
            st.subheader("Gecikme / Due Date Analizi")
            if due is None or due.empty:
                st.info("İhtiyaç tarihi analizi için uygun veri bulunamadı.")
            else:
                due_view = due.copy()
                due_view["Gecikme Günü"] = pd.to_numeric(due_view.get("Gecikme Günü", 0), errors="coerce").fillna(0)
                d1, d2, d3, d4 = st.columns(4)
                d1.metric("Toplam Kayıt", len(due_view))
                d2.metric("Geciken", int((due_view["Durum"] == "Gecikti").sum()))
                d3.metric("Riskli", int((due_view["Durum"] == "Tamamlanmadı - gecikme riski").sum()))
                d4.metric("Ort. Gecikme", f"{due_view['Gecikme Günü'].mean():.1f} gün")
                col_a, col_b = st.columns([1, 1])
                with col_a:
                    status_summary = due_view.groupby("Durum", as_index=False).agg(Is_Sayisi=("Parça No", "count"))
                    fig = px.bar(status_summary, x="Durum", y="Is_Sayisi", title="Due Date Durum Dağılımı")
                    fig.update_layout(height=340, xaxis_tickangle=-25)
                    st.plotly_chart(fig, use_container_width=True)
                with col_b:
                    top_delay = due_view.sort_values("Gecikme Günü", ascending=False).head(15)
                    fig = px.bar(top_delay, x="Parça No", y="Gecikme Günü", color="Durum", title="En Geciken / Riskli İşler")
                    fig.update_layout(height=340, xaxis_tickangle=-35)
                    st.plotly_chart(fig, use_container_width=True)
                filter_cols = st.columns(3)
                with filter_cols[0]:
                    status_opts = ["Tümü"] + sorted(due_view["Durum"].dropna().astype(str).unique().tolist())
                    selected_status = st.selectbox("Durum", status_opts, key="due_status")
                with filter_cols[1]:
                    due_group_opts = ["Tümü"] + sorted(due_view.get("Parça Grubu", pd.Series(dtype=str)).dropna().astype(str).unique().tolist())
                    selected_due_group = st.selectbox("Parça grubu", due_group_opts, key="due_group")
                with filter_cols[2]:
                    due_cat_opts = ["Tümü"] + sorted(due_view.get("CAT", pd.Series(dtype=str)).dropna().astype(str).unique().tolist())
                    selected_due_cat = st.selectbox("CAT", due_cat_opts, key="due_cat")
                due_filtered = due_view.copy()
                if selected_status != "Tümü":
                    due_filtered = due_filtered[due_filtered["Durum"].astype(str) == selected_status]
                if selected_due_group != "Tümü" and "Parça Grubu" in due_filtered.columns:
                    due_filtered = due_filtered[due_filtered["Parça Grubu"].astype(str) == selected_due_group]
                if selected_due_cat != "Tümü" and "CAT" in due_filtered.columns:
                    due_filtered = due_filtered[due_filtered["CAT"].astype(str) == selected_due_cat]
                st.dataframe(due_filtered, use_container_width=True, height=470)

        with tab_calendar:
            st.subheader("Planlama Takvimi")
            if calendar.empty:
                st.info("Planlama takvimi için atama kaydı bulunamadı.")
            else:
                st.dataframe(calendar, use_container_width=True, height=620)

    elif role == "Çalışan Paneli":
        st.markdown('<div class="section-title">Çalışan Paneli</div><div class="section-subtitle">Sicil seçerek çalışanın sıralı iş listesini görüntüle.</div>', unsafe_allow_html=True)
        worker_tabs = st.tabs(["Çalışan İş Listesi", "Kişisel Özet"])
        with worker_tabs[0]:
            if worker_task_view.empty:
                st.info("Bu plan için çalışan bazlı atama bulunamadı.")
            elif "Sicil" not in worker_task_view.columns:
                st.warning("Çalışan ekranı için Sicil kolonu bulunamadı.")
            else:
                view = worker_task_view.copy()
                if "İsim" not in view.columns:
                    view["İsim"] = view["Sicil"].astype(str)
                view["Sicil"] = view["Sicil"].astype(str).str.strip()
                view["İsim"] = view["İsim"].astype(str).str.strip()
                view = view[view["Sicil"] != ""].copy()
                view["Sicil - İsim"] = view["Sicil"] + " - " + view["İsim"]
                worker_options = sorted(view["Sicil - İsim"].dropna().unique().tolist())
                selected_worker = st.selectbox("Çalışan sicilini seç", worker_options, key="selected_worker_screen_v6")
                selected_df = view[view["Sicil - İsim"] == selected_worker].copy().drop(columns=["Sicil - İsim"], errors="ignore")
                total_worker_hours = float(pd.to_numeric(selected_df.get("Bu Vardiyada Atanan Süre", pd.Series(dtype=float)), errors="coerce").fillna(0).sum())
                completed_count = int((selected_df.get("İş Durumu", pd.Series(dtype=str)) == "Tamamlandı").sum())
                partial_count = int((selected_df.get("İş Durumu", pd.Series(dtype=str)) == "Yarım / Devam Edecek").sum())
                avg_completion = float(pd.to_numeric(selected_df.get("Tamamlanma (%)", pd.Series(dtype=float)), errors="coerce").fillna(0).mean()) if len(selected_df) else 0
                c1, c2, c3, c4, c5 = st.columns(5)
                c1.metric("İş Sayısı", len(selected_df)); c2.metric("Toplam Süre", round(total_worker_hours, 2)); c3.metric("Tamamlanan", completed_count); c4.metric("Yarım İş", partial_count); c5.metric("Ort. Tamamlanma", f"{avg_completion:.1f}%")
                if not selected_df.empty and "Bu Vardiyada Atanan Süre" in selected_df.columns:
                    chart_df = selected_df.copy(); chart_df["İş Etiketi"] = chart_df.get("Parça No", pd.Series(range(len(chart_df)))).astype(str)
                    fig = px.bar(chart_df, x="İş Etiketi", y="Bu Vardiyada Atanan Süre", color="Vardiya", title="Seçili Çalışanın İş Süreleri")
                    fig.update_layout(height=320, xaxis_tickangle=-35)
                    st.plotly_chart(fig, use_container_width=True)
                st.dataframe(selected_df, use_container_width=True, height=560)
                st.download_button("Seçili Çalışanın İş Listesini CSV İndir", data=selected_df.to_csv(index=False).encode("utf-8-sig"), file_name=f"calisan_is_listesi_{re.sub(r'[^0-9A-Za-z_-]+', '_', selected_worker.split(' - ')[0])}.csv", mime="text/csv", use_container_width=True, key="download_worker_csv_v6")
        with worker_tabs[1]:
            st.subheader("Tüm Çalışanların Özet Yükleri")
            ws = summaries.get("Worker_Load_Summary", pd.DataFrame())
            if ws is not None and not ws.empty:
                fig = px.bar(ws.head(25), x="Worker Name", y="Total_Work_Hours", title="Personel Bazlı Toplam İş Yükü")
                fig.update_layout(height=380, xaxis_tickangle=-35)
                st.plotly_chart(fig, use_container_width=True)
                st.dataframe(ws, use_container_width=True, height=420)
            else:
                st.info("Çalışan yük özeti bulunamadı.")

    else:
        st.markdown('<div class="section-title">Detaylı Veri ve Rapor</div><div class="section-subtitle">Ham tablolar, step summary ve Excel indirme.</div>', unsafe_allow_html=True)
        detail_tabs = st.tabs(["Step Summary", "Vardiya Bazlı Atamalar", "Tüm İşler", "Özet Sheetler"])
        with detail_tabs[0]: st.dataframe(results.get("Step_Ozeti", pd.DataFrame()), use_container_width=True, height=520)
        with detail_tabs[1]: st.dataframe(assignments, use_container_width=True, height=560)
        with detail_tabs[2]: st.dataframe(results.get("Tum_Isler", pd.DataFrame()), use_container_width=True, height=560)
        with detail_tabs[3]:
            selected_summary = st.selectbox("Özet tablo seç", list(manager_data.keys()))
            st.dataframe(manager_data.get(selected_summary, pd.DataFrame()), use_container_width=True, height=520)

    st.download_button("Dashboard'lu Final Excel Raporunu İndir", data=excel_bytes, file_name="FINAL_Atama_Raporu_Creative_UI.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="download_final_excel_v8")

def main() -> None:
    st.set_page_config(
        page_title="Akıllı İş Atama Platformu",
        page_icon=None,
        layout="wide",
    )

    main_css = """
    <style>
    :root {
        --page: #F6F8FC;
        --panel: #FFFFFF;
        --ink: #161A1F;
        --muted: #596273;
        --line: #DDE3F2;
        --navy: #2F43B8;
        --red: #FF3036;
        --blue: #2F43B8;
    }
    .stApp {background:#F6F8FC; color:#161A1F; font-family:"Aptos","Trebuchet MS","Segoe UI",sans-serif;}
    html, body, [class*="css"] {font-family:"Aptos","Trebuchet MS","Segoe UI",sans-serif !important;}
    section[data-testid="stSidebar"] {
        background:#FFFFFF;
        border-right:1px solid #DDE3F2;
        box-shadow: 10px 0 24px rgba(11,31,58,.04);
    }
    section[data-testid="stSidebar"] * {color:#161A1F !important;}
    section[data-testid="stSidebar"] div[data-testid="stFileUploader"] {background:#FFFFFF; border:1px dashed #FF3036; border-radius:18px; padding:10px;}
    .block-container {padding-top: 1rem; padding-bottom: 2.2rem; max-width: 1500px;}
    .app-header {
        background:#FFFFFF; border:1px solid #DDE3F2; border-left:8px solid #FF3036; border-radius:24px; padding:28px 30px; margin-bottom:18px;
        box-shadow:none;
    }
    .brand-wrap {display:flex; align-items:center; gap:22px;}
    .brand-logo {width:104px; min-width:104px; height:104px; border-radius:18px; background:#fff; border:1px solid #E2E7F6; display:flex; align-items:center; justify-content:center; box-shadow:0 8px 18px rgba(11,31,58,.08);}
    .brand-logo img {max-width:68px; max-height:86px; object-fit:contain;}
    .app-kicker {font-size:12px; color:#FF3036; font-weight:900; letter-spacing:.18em; text-transform:uppercase; margin-bottom:8px;}
    .app-title {color:#23348F; font-size:40px; font-weight:900; letter-spacing:-1px; line-height:1.05; margin-bottom:10px; font-family:"Trebuchet MS","Aptos","Segoe UI",sans-serif;}
    .app-subtitle {color:#5E6B7A; font-size:15px; line-height:1.58; max-width:940px;}
    .feature-grid {display:grid; grid-template-columns: repeat(4, minmax(0,1fr)); gap:18px; margin:18px 0 26px 0;}
    .feature-card {display:block;}
    .feature-card b {display:block; color:#161A1F; font-size:16px; margin-bottom:8px;}
    .feature-card span {color:#5E6B7A; font-size:13px; line-height:1.45;}
    .accent-line {width:44px; height:4px; border-radius:999px; margin-bottom:12px; background:#FF3036;}
    div[data-testid="stAlert"] {background:#FFFFFF; border-left:4px solid #FF3036; border-radius:10px; color:#161A1F;}
    div[data-testid="stRadio"] > div {gap:24px;}
    div[data-testid="stTabs"] button {border-radius:0 !important; border-bottom:3px solid transparent !important; background:transparent !important; padding-left:0.3rem; padding-right:0.3rem; margin-right:1.2rem;}
    div[data-testid="stTabs"] button[aria-selected="true"] {color:#161A1F !important; border-bottom:3px solid #FF3036 !important;}
    div[data-testid="stTabs"] [data-baseweb="tab-border"] {display:none;}

    p, li, label, span, div[data-testid="stMarkdownContainer"] {
        color: #161A1F;
    }
    .app-subtitle, .brand-subtitle, .section-subtitle, .feature-card span {
        color: #596273 !important;
    }
    h1, h2, h3, .app-title, .brand-title, .section-title {
        color: #23348F !important;
    }

    /* V16 visual refresh: geometric header, command strip, and cleaner non-card sections */
    .app-header, .brand-header {
        position: relative;
        overflow: hidden;
        background: linear-gradient(120deg, #FFFFFF 0%, #F6F8FC 72%, #EEF2FF 100%) !important;
        border: 1px solid #DDE3F2 !important;
        border-left: 9px solid #FF3036 !important;
        border-radius: 0 0 26px 0 !important;
        box-shadow: 0 18px 45px rgba(47,67,184,.10) !important;
    }
    .app-header:before, .brand-header:before, .app-header:after, .brand-header:after {
        content: none !important;
        display: none !important;
    }
    .brand-wrap { position: relative; z-index: 1; }
    .brand-logo {
        border-radius: 18px 4px 18px 4px !important;
        border: 1px solid #DDE3F2 !important;
        background: linear-gradient(135deg, #FFFFFF 0%, #F7F9FF 100%) !important;
        box-shadow: 0 12px 28px rgba(47,67,184,.12) !important;
    }
    .app-kicker, .brand-kicker {
        color: #161A1F !important;
        font-size: 12px !important;
        font-weight: 900 !important;
        letter-spacing: .22em !important;
    }
    .app-title, .brand-title {
        color: #23348F !important;
        font-family: "Trebuchet MS", "Aptos", "Segoe UI", sans-serif !important;
        letter-spacing: -1.15px !important;
    }
    .app-subtitle, .brand-subtitle {
        max-width: 980px !important;
        font-size: 15.5px !important;
        color: #596273 !important;
    }
    .feature-grid {
        display: grid !important;
        grid-template-columns: repeat(4, minmax(0, 1fr)) !important;
        gap: 18px !important;
        margin: 18px 0 26px 0 !important;
        background: transparent !important;
        border-top: none !important;
        border-bottom: none !important;
        box-shadow: none !important;
    }
    .feature-card {
        display: block !important;
        border: 1px solid #DDE3F2 !important;
        border-radius: 18px !important;
        padding: 22px 22px 18px 22px !important;
        min-height: 168px !important;
        box-shadow: 0 6px 18px rgba(47,67,184,.06) !important;
        background: #FFFFFF !important;
    }
    .feature-card:last-child { border-right: 1px solid #DDE3F2 !important; }
    .feature-card b {
        color: #161A1F !important;
        font-size: 15px !important;
        letter-spacing: .01em !important;
    }
    .feature-card span {
        color: #596273 !important;
        font-size: 13px !important;
    }
    .accent-line {
        width: 36px !important;
        height: 4px !important;
        border-radius: 0 !important;
        background: #FF3036 !important;
        margin-bottom: 13px !important;
    }
    .section-title {
        color: #23348F !important;
        font-family: "Trebuchet MS", "Aptos", "Segoe UI", sans-serif !important;
    }
    div[data-testid="stMetric"] {
        background: #FFFFFF !important;
        border: 0 !important;
        border-top: 1px solid #DDE3F2 !important;
        border-bottom: 1px solid #DDE3F2 !important;
        padding: 16px 4px !important;
        box-shadow: none !important;
    }
    div[data-testid="stMetric"]:before {
        background: #2F43B8 !important;
        border-radius: 0 !important;
    }
    div[data-testid="stMetricValue"] {
        color: #161A1F !important;
        font-family: "Trebuchet MS", "Aptos", "Segoe UI", sans-serif !important;
    }
    div[data-testid="stRadio"] > div {
        background: #FFFFFF;
        border-top: 1px solid #DDE3F2;
        border-bottom: 1px solid #DDE3F2;
        padding: 10px 0;
    }
    div[data-testid="stTabs"] button {
        border-radius: 0 !important;
        background: transparent !important;
        border-bottom: 3px solid transparent !important;
        color: #161A1F !important;
    }
    div[data-testid="stTabs"] button[aria-selected="true"] {
        border-bottom: 3px solid #FF3036 !important;
        color: #23348F !important;
    }
    div[data-testid="stTabs"] [data-baseweb="tab-border"] { display:none !important; }
    .element-container:has(.stPlotlyChart) {
        background: #FFFFFF !important;
        border: 0 !important;
        border-top: 2px solid #2F43B8 !important;
        border-radius: 0 !important;
        box-shadow: none !important;
        padding-top: 10px !important;
    }


    /* V17 naming and typography refinement */
    .app-kicker, .brand-kicker {
        display:block !important;
        color: #2F43B8 !important;
        font-size: 12px !important;
        font-weight: 900 !important;
        letter-spacing: .22em !important;
        text-transform: uppercase !important;
    }
    .app-title, .brand-title {
        color: #161A1F !important;
        font-family: "Trebuchet MS", "Aptos", "Segoe UI", sans-serif !important;
        font-weight: 900 !important;
        letter-spacing: -1.1px !important;
    }
    .app-subtitle, .brand-subtitle {
        color: #596273 !important;
        max-width: 1040px !important;
    }
    .section-title {
        color: #161A1F !important;
    }
    div[data-testid="stMetricValue"] {
        color: #161A1F !important;
    }

    </style>
    <div class="app-header">
      <div class="brand-wrap">
        <div class="brand-logo"><img src="data:image/png;base64,{{LOGO_B64}}" alt="logo"></div>
        <div>
          <div class="app-kicker">AEROSPACE WORKFORCE INTELLIGENCE</div>
          <div class="app-title">Akıllı İş Atama ve Kapasite Planlama Platformu</div>
          <div class="app-subtitle">Kabiliyet sırası, vardiya uygunluğu, CAT önceliği, due date riski ve kapasite kullanımını tek bir interaktif karar destek panelinde birleştiren modern planlama arayüzü.</div>
        </div>
      </div>
    </div>
    <div class="feature-grid"><div class="feature-card"><div class="accent-line"></div><b>Yönetici Analitiği</b><span>Kapasite, darboğaz, gecikme ve atanamayan iş risklerini grafiklerle izleme.</span></div><div class="feature-card"><div class="accent-line"></div><b>Çalışan İş Listesi</b><span>Sicile göre sıralı görevler, süreler, tamamlanma oranı ve yarım iş takibi.</span></div><div class="feature-card"><div class="accent-line"></div><b>Planlama Takvimi</b><span>Vardiya bazlı iş dağılımını kişi ve zaman ekseninde görsel takip.</span></div><div class="feature-card"><div class="accent-line"></div><b>Excel Raporlama</b><span>Dashboard, özet analiz ve detaylı atama sonuçlarını tek dosyada indirme.</span></div></div>
    """.replace("{{LOGO_B64}}", LOGO_B64)
    st.markdown(main_css, unsafe_allow_html=True)

    # Initialize state so outputs remain visible when user changes employee selectbox.
    if "assignment_results" not in st.session_state:
        st.session_state.assignment_results = None
    if "assignment_excel_bytes" not in st.session_state:
        st.session_state.assignment_excel_bytes = None

    with st.sidebar:
        st.header("Data Input")
        job_upload = st.file_uploader("İş listesi Excel dosyası", type=["xlsx", "xlsm", "xls"], key="job")
        shift_upload = st.file_uploader("Vardiya + Kabiliyet Excel dosyası", type=["xlsx", "xlsm", "xls"], key="shift")

        # Presentation mode: if no file is uploaded, use bundled demo Excel files from GitHub.
        if job_upload is None and DEMO_JOB_FILE.exists():
            job_upload = LocalExcelFile(DEMO_JOB_FILE)
            st.caption("Demo job list is loaded automatically.")
        if shift_upload is None and DEMO_SHIFT_FILE.exists():
            shift_upload = LocalExcelFile(DEMO_SHIFT_FILE)
            st.caption("Demo shift and capability matrices are loaded automatically.")

        st.header("Workbook Mapping")

        job_sheets = get_excel_sheet_names(job_upload)
        shift_sheets = get_excel_sheet_names(shift_upload)

        if job_sheets:
            job_sheet = st.selectbox(
                "İş listesi sheet adı",
                job_sheets,
                index=choose_default_sheet(job_sheets, DEFAULT_JOB_SHEET, ["İş Listesi Hazır", "Is Listesi Hazir", "Sheet1"]),
            )
        else:
            job_sheet = st.text_input("İş listesi sheet adı", DEFAULT_JOB_SHEET)

        if shift_sheets:
            shift_sheet = st.selectbox(
                "Vardiya sheet adı",
                shift_sheets,
                index=choose_default_sheet(shift_sheets, DEFAULT_SHIFT_SHEET, ["Vardiya Matrisi", "Vardiya Tanım", "Vardiya Tanim", "Sheet1"]),
            )
            skill_sheet = st.selectbox(
                "Kabiliyet sheet adı",
                shift_sheets,
                index=choose_default_sheet(shift_sheets, DEFAULT_SKILL_SHEET, ["Kabiliyet Matrisi", "Kabiliyet_Matrisi", "Kabiliyet Normalize", "Kabiliyet_Normalize"]),
            )
        else:
            shift_sheet = st.text_input("Vardiya sheet adı", DEFAULT_SHIFT_SHEET)
            skill_sheet = st.text_input("Kabiliyet sheet adı", DEFAULT_SKILL_SHEET)

        st.header("Planning Control")
        mode = st.radio(
            "Planlama modu",
            ["Belirli aktif vardiya sayısı", "İşler bitene kadar"],
            index=0,
        )
        shift_count = st.number_input("Planlanacak aktif vardiya sayısı", min_value=1, max_value=500, value=2, step=1, disabled=(mode == "İşler bitene kadar"))
        capacity = st.number_input("Kişi başı vardiya kapasitesi (saat)", min_value=1.0, max_value=24.0, value=7.0, step=0.5)
        max_step = st.number_input("Maksimum step güvenlik sınırı", min_value=10, max_value=2000, value=MAX_STEP_DEFAULT, step=10)

        today, default_shift = default_start_shift()
        start_date = st.date_input("Başlangıç tarihi", today)
        start_shift = st.selectbox("Başlangıç vardiyası", ["V1", "V2"], index=0 if default_shift == "V1" else 1)
        use_end_date = st.checkbox("Planlama bitiş tarihi sınırı kullan")
        end_date = st.date_input("Planlama bitiş tarihi", today + timedelta(days=60), disabled=not use_end_date)

        run_button = st.button("Run Assignment Engine", type="primary", use_container_width=True)
        clear_button = st.button("Clear Current Results", use_container_width=True)

    if clear_button:
        st.session_state.assignment_results = None
        st.session_state.assignment_excel_bytes = None
        st.info("Sonuçlar temizlendi.")

    if not job_upload or not shift_upload:
        st.info("Başlamak için sol menüden iş listesi ve vardiya/kabiliyet Excel dosyalarını yükle. GitHub reposunda demo_data klasörü varsa dosyalar otomatik yüklenir.")
        st.markdown(
            """
            **Beklenen yapı:**
            - İş listesi: `PARTNO`, `PLANLAMA_SURESI`, `ParcaGrubu`, opsiyonel `CAT`, `IHTIYAC_TARIHI`.
            - Vardiya matrisi: Sicil/personel bilgisi ve tarih kolonlarında `I1` / `I2` vardiya kodları.
            - Kabiliyet matrisi: İlk sütun parça grubu, sağa doğru sıralı siciller. Soldaki siciller daha öncelikli kabul edilir.
            """
        )
        return

    if run_button:
        try:
            with st.spinner("Veriler okunuyor ve atama algoritması çalıştırılıyor..."):
                job_bytes = io.BytesIO(job_upload.getvalue())
                shift_bytes_for_shift = io.BytesIO(shift_upload.getvalue())
                shift_bytes_for_skill = io.BytesIO(shift_upload.getvalue())

                jobs = prepare_jobs(job_bytes, job_sheet)
                shift_data = prepare_shift_matrix(shift_bytes_for_shift, shift_sheet)
                skill_data = prepare_capability_matrix(shift_bytes_for_skill, skill_sheet)

                results = run_assignment(
                    job_df=jobs,
                    shift_data=shift_data,
                    skill_data=skill_data,
                    shift_capacity=Decimal(str(capacity)),
                    planning_mode=mode,
                    planned_active_shifts=int(shift_count) if mode == "Belirli aktif vardiya sayısı" else None,
                    start_date=start_date,
                    start_shift=start_shift,
                    max_step=int(max_step),
                    planning_end_date=end_date if use_end_date else None,
                )

                excel_bytes = export_excel_report(results)
                st.session_state.assignment_results = results
                st.session_state.assignment_excel_bytes = excel_bytes

        except Exception as exc:
            st.error("Atama çalıştırılırken hata oluştu.")
            st.exception(exc)
            return

    if st.session_state.assignment_results is not None and st.session_state.assignment_excel_bytes is not None:
        render_results(st.session_state.assignment_results, st.session_state.assignment_excel_bytes)
    else:
        st.info("Dosyalar yüklendi. Atamayı başlatmak için sol menüden **Atamayı Çalıştır** butonuna bas.")


if __name__ == "__main__":
    main()
