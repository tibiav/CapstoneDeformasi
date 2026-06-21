# -*- coding: utf-8 -*-
"""
rtklib_execution_v12.py

"""
from __future__ import annotations

import shutil
import subprocess
import threading
import time
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Tuple, Optional

from correction_v12 import download_igs_products

import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# KONSTANTA KUALITAS KOREKSI
# ─────────────────────────────────────────────
CORRECTION_RANK: Dict[str, int] = {
    "BROADCAST": 0,
    "RAPID":     1,
    "FINAL":     2,
}

CORRECTION_SUBDIR: Dict[str, str] = {
    "BROADCAST": "broadcast",
    "RAPID":     "rapid",
    "FINAL":     "final",
}

# ─────────────────────────────────────────────
# DAFTAR RECEIVER
# ─────────────────────────────────────────────
KNOWN_RECEIVERS: List[str] = ["KPA", "OMG", "BRN"]   # [v12] tambah BRN

# ─────────────────────────────────────────────
# PATH KONFIGURASI
# ─────────────────────────────────────────────
SUDO_PASSWORD         = "capstonedeformasi"
REMOTE_BASE_MERGE_DIR = Path("/home/deformasi/CBKC/BKC_merge")
REMOTE_OUTPUT_ROOT    = Path("/home/deformasi/output/file pos")
REMOTE_RINEX_ROOT     = Path("/home/deformasi/output/file rinex receiver")
LOCAL_BASE_CACHE      = Path("/tmp/base_cache")
LOCAL_ROVER_CACHE     = Path("/tmp/rover_cache")


@dataclass
class RunConfig:
    rtkexe:              Path
    base_conf_precise:   Dict[str, Path]
    base_conf_broadcast: Dict[str, Path]
    dirs:                Dict[str, Path]


# ─────────────────────────────────────────────
# INISIALISASI FOLDER REMOTE
# ─────────────────────────────────────────────

def ensure_remote_dirs() -> None:
    """
    [v12] Diperluas untuk BRN:
      /home/deformasi/output/file pos/BRN/broadcast|rapid|final/
      /home/deformasi/output/final/log/
      /home/deformasi/output/final/data_koordinat/
      /home/deformasi/output/final/plot_24/
    """
    dirs_to_create = [REMOTE_BASE_MERGE_DIR]

    for rcv_id in KNOWN_RECEIVERS:   # KPA, OMG, BRN
        for subdir in CORRECTION_SUBDIR.values():
            dirs_to_create.append(REMOTE_OUTPUT_ROOT / rcv_id / subdir)

    dirs_to_create += [
        Path("/home/deformasi/output/final/log"),
        Path("/home/deformasi/output/final/data_koordinat"),
        Path("/home/deformasi/output/final/plot_24"),
    ]

    for d in dirs_to_create:
        import subprocess as _sp
        res = _sp.run(
            ["sudo", "-S", "mkdir", "-p", str(d)],
            input=SUDO_PASSWORD + "\n",
            capture_output=True, text=True,
        )
        if res.returncode == 0:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][DIR] Folder tersedia: {d}")
        else:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][WARN] Gagal membuat folder: {d} — {res.stderr.strip()}")


# ─────────────────────────────────────────────
# SUDO HELPERS (identik v11)
# ─────────────────────────────────────────────

def _sudo_run(cmd: List[str]) -> subprocess.CompletedProcess:
    return subprocess.run(
        ["sudo", "-S"] + cmd,
        input=SUDO_PASSWORD + "\n",
        capture_output=True, text=True,
    )


def _sudo_copy(src: Path, dst: Path) -> bool:
    dst.parent.mkdir(parents=True, exist_ok=True)
    try:
        res = subprocess.run(
            ["sudo", "-S", "cat", str(src)],
            input=(SUDO_PASSWORD + "\n").encode(),
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if res.returncode != 0 or not res.stdout:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][SUDO] Gagal baca {src.name}: "
                  f"{res.stderr.decode(errors='ignore').strip()}")
            return False
        dst.write_bytes(res.stdout)
        return dst.exists() and dst.stat().st_size > 0
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][SUDO] Error membaca {src.name}: {e}")
        return False


def _sudo_write(src: Path, dst: Path) -> bool:
    res = _sudo_run(["mkdir", "-p", str(dst.parent)])
    if res.returncode != 0:
        return False
    res = _sudo_run(["cp", str(src), str(dst)])
    return res.returncode == 0


# ─────────────────────────────────────────────
# PATH HELPERS
# ─────────────────────────────────────────────

def _remote_output_dir(receiver_id: str) -> Path:
    return REMOTE_OUTPUT_ROOT / receiver_id


def _remote_pos_path(receiver_id: str, out_name: str, corr_type: str) -> Path:
    return _remote_output_dir(receiver_id) / CORRECTION_SUBDIR[corr_type] / out_name


def _remote_rinex_dir(receiver_id: str) -> Path:
    return REMOTE_RINEX_ROOT / receiver_id


def _local_rover_cache(receiver_id: str) -> Path:
    return LOCAL_ROVER_CACHE / receiver_id


# ─────────────────────────────────────────────
# FETCH ROVER OBS
# ─────────────────────────────────────────────

def fetch_rover_obs(receiver_id: str, rover_name: str) -> Optional[Path]:
    """
    [v12] Diperluas: mendukung nama file BRN (BRN0{DOY}0.{YY}d).
    Logika identik v11; hanya nama file yang berbeda.
    """
    remote_obs  = _remote_rinex_dir(receiver_id) / rover_name
    local_cache = _local_rover_cache(receiver_id)
    local_obs   = local_cache / rover_name

    if local_obs.exists():
        local_obs.unlink()

    if not _sudo_copy(remote_obs, local_obs):
        print(f"[{datetime.now().strftime('%H:%M:%S')}][ROVER:{receiver_id}] "
              f"File tidak ditemukan di remote: {remote_obs}")
        return None

    return local_obs


# ─────────────────────────────────────────────
# GPS DOY
# ─────────────────────────────────────────────

def date_to_doy(dt: datetime) -> Tuple[int, int]:
    return dt.year, dt.timetuple().tm_yday


# ─────────────────────────────────────────────
# NAMING HELPERS
# ─────────────────────────────────────────────

def build_output_name(rover_stem: str, corr_type: str) -> str:
    return f"{rover_stem}_{CORRECTION_SUBDIR[corr_type]}.pos"


def _rover_stem(rover_name: str) -> str:
    """
    [v12] Diperluas untuk format BRN: BRN0{DOY}0.{YY}d
    - Format lama : "KPA_20260417.obs"  → "KPA_20260417"
    - Format v11  : "KPPA1520.26O"      → "KPPA1520"
    - Format BRN  : "BRN01570.26d"      → "BRN01570"
    """
    stem  = Path(rover_name).stem
    parts = stem.split("_")
    if len(parts) >= 2 and len(parts[1]) == 8 and parts[1].isdigit():
        return f"{parts[0]}_{parts[1]}"
    return stem


def _infer_receiver_id(rover_name: str, known: List[str] = KNOWN_RECEIVERS) -> str:
    """
    [v12] Diperluas untuk BRN: BRN0 → BRN.
    """
    _STATION_TO_RCVID = {"KPPA": "KPA", "OMGA": "OMG", "BRN0": "BRN"}

    stem  = Path(rover_name).stem
    parts = stem.split("_")

    if len(parts) >= 2:
        prefix = parts[0].upper()
        return prefix if prefix in known else prefix

    ssss = stem[:4].upper()
    if ssss in _STATION_TO_RCVID:
        return _STATION_TO_RCVID[ssss]
    return ssss[:3] if ssss[:3] in known else ssss


def _local_pos_path(local_out_dir: Path, out_name: str) -> Path:
    return local_out_dir / out_name


# ─────────────────────────────────────────────
# DETEKSI TIPE TERBAIK
# ─────────────────────────────────────────────

def _remote_pos_exists(receiver_id: str, out_name: str, corr_type: str) -> bool:
    remote_path = _remote_pos_path(receiver_id, out_name, corr_type)
    res = _sudo_run(["stat", "-c", "%s", str(remote_path)])
    if res.returncode != 0:
        return False
    try:
        return int(res.stdout.strip()) > 0
    except ValueError:
        return False


def _best_existing_type(
    receiver_id:  str,
    rover_stem:   str,
    local_out_dir: Path,
) -> Optional[str]:
    best: Optional[str] = None
    for ctype in CORRECTION_RANK:
        out_name = build_output_name(rover_stem, ctype)
        if _remote_pos_exists(receiver_id, out_name, ctype):
            if best is None or CORRECTION_RANK[ctype] > CORRECTION_RANK[best]:
                best = ctype
    return best


def need_process(
    receiver_id:    str,
    rover_stem:     str,
    local_out_dir:  Path,
    available_type: str,
    force_reprocess: bool = False,
) -> bool:
    if force_reprocess:
        return True
    best_existing = _best_existing_type(receiver_id, rover_stem, local_out_dir)
    if best_existing is None:
        return True
    return CORRECTION_RANK[available_type] > CORRECTION_RANK[best_existing]


# ─────────────────────────────────────────────
# FIND BASE FILES DARI BKC_MERGE
# ─────────────────────────────────────────────

def find_and_copy_cbkc_base(dt_obs: datetime) -> Tuple[Optional[Path], Optional[Path]]:
    """Identik v11."""
    yy       = str(dt_obs.year)[-2:]
    date_str = f"{dt_obs.year:04d}{dt_obs.month:02d}{dt_obs.day:02d}"

    obs_name   = f"BKC_{date_str}.{yy}o"
    nav_name   = f"BKC_{date_str}.{yy}n"
    remote_obs = REMOTE_BASE_MERGE_DIR / obs_name
    remote_nav = REMOTE_BASE_MERGE_DIR / nav_name

    local_dir  = LOCAL_BASE_CACHE / date_str
    local_obs  = local_dir / obs_name
    local_nav  = local_dir / nav_name

    if local_obs.exists():
        local_obs.unlink()

    if not _sudo_copy(remote_obs, local_obs):
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BASE] File obs merge tidak ditemukan: {remote_obs}")
        return None, None

    if local_nav.exists():
        local_nav.unlink()
    nav_ok = _sudo_copy(remote_nav, local_nav)

    return local_obs, (local_nav if nav_ok else None)


# ─────────────────────────────────────────────
# RINEX PARSER
# ─────────────────────────────────────────────

def parse_rinex_start_time(rinex_file: Path) -> datetime:
    try:
        with open(rinex_file, "r", errors="ignore") as f:
            for line in f:
                if "TIME OF FIRST OBS" in line:
                    parts = line.strip().split()
                    nums  = [float(x) for x in parts[:6] if x.replace(".", "", 1).isdigit()]
                    if len(nums) >= 6:
                        return datetime(
                            int(nums[0]), int(nums[1]), int(nums[2]),
                            int(nums[3]), int(nums[4]), int(nums[5]),
                            tzinfo=timezone.utc,
                        )
    except Exception:
        pass

    try:
        stem  = rinex_file.stem
        parts = stem.split("_")
        for part in parts:
            if len(part) == 8 and part.isdigit():
                return datetime(int(part[0:4]), int(part[4:6]), int(part[6:8]), tzinfo=timezone.utc)

        ext = rinex_file.suffix
        if len(ext) >= 3 and ext[1:3].isdigit():
            yy    = int(ext[1:3])
            year  = 2000 + yy if yy < 80 else 1900 + yy
            doy_s = stem[4:7] if len(stem) >= 7 else ""
            if doy_s.isdigit():
                doy = int(doy_s)
                dt = datetime(year, 1, 1, tzinfo=timezone.utc) + \
                     __import__("datetime").timedelta(days=doy - 1)
                return dt
    except Exception:
        pass

    print(f"[{datetime.now().strftime('%H:%M:%S')}][WARN] Tidak dapat menentukan tanggal dari "
          f"{rinex_file.name}, pakai hari ini.")
    return datetime.now(timezone.utc)


# ─────────────────────────────────────────────
# CONFIG & RUNNER
# ─────────────────────────────────────────────

def make_override_conf(template: Path, tmp_root: Path, rover_stem: str) -> Path:
    tmp_root.mkdir(parents=True, exist_ok=True)
    out_conf = tmp_root / f"auto_BKC_{rover_stem}.conf"
    shutil.copy(template, out_conf)
    return out_conf


def run_rnx2rtkp(
    exe:    Path,
    conf:   Path,
    out:    Path,
    inputs: List[Path],
    dt:     datetime,
) -> Tuple[int, float]:
    date_str = dt.strftime("%Y/%m/%d")
    args = [
        str(exe),
        "-k",  str(conf),
        "-o",  str(out),
        "-ts", f"{date_str} 00:00:00",
        "-te", f"{date_str} 23:59:59",
    ]

    print(f"[{datetime.now().strftime('%H:%M:%S')}][RTKLIB] Input files:")
    for inp in inputs:
        if inp and inp.exists():
            args.append(str(inp))
            print(f"[{datetime.now().strftime('%H:%M:%S')}][RTKLIB]   + {inp}")
        elif inp:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][RTKLIB]   ! TIDAK ADA: {inp}")

    start = time.time()
    try:
        res = subprocess.run(args, capture_output=True, text=True)
        dur = time.time() - start
        if res.returncode != 0 and res.stderr.strip():
            lines = res.stderr.strip().splitlines()
            print(f"[{datetime.now().strftime('%H:%M:%S')}][RTKLIB STDERR] "
                  f"{len(lines)} baris — {lines[0].strip()}")
        return res.returncode, dur
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][RTKLIB] Exception: {e}")
        return -1, 0


# ─────────────────────────────────────────────
# HAPUS HASIL LAMA KUALITAS LEBIH RENDAH
# ─────────────────────────────────────────────

def _remove_lower_quality(rover_stem: str, local_out_dir: Path, new_type: str) -> None:
    new_rank = CORRECTION_RANK[new_type]
    for ctype, rank in CORRECTION_RANK.items():
        if rank < new_rank:
            old_name = build_output_name(rover_stem, ctype)
            old_path = _local_pos_path(local_out_dir, old_name)
            if old_path.exists():
                old_path.unlink()
                print(f"[{datetime.now().strftime('%H:%M:%S')}][CLEANUP] Hapus lokal lama: "
                      f"{old_name} (digantikan {new_type})")


# ─────────────────────────────────────────────
# PATH LOG
# ─────────────────────────────────────────────
REMOTE_LOG_DIR = Path("/home/deformasi/output/final/log")
LOCAL_LOG_DIR  = Path("/tmp/gnss_log")


def _log_names(receiver_id: str) -> Tuple[str, str]:
    return f"log_{receiver_id}.json", f"log_{receiver_id}.xlsx"


# [v12] Tambah dua kolom durasi
LOG_COLUMNS = [
    "processing_time",
    "obs_date",
    "rover",
    "base",
    "correction_type",
    "status",
    "ORB_type",
    "CLK_type",
    "ERP_type",
    "ORB_name",
    "CLK_name",
    "ERP_name",
    "pos_file",
    "duration_s",
    "duration_merge_convert_s",     # [v12] durasi merge+konversi file receiver
    "duration_transform_plot_s",    # [v12] durasi konversi koordinat dan plotting
]

HEADER_FILL = PatternFill("solid", fgColor="538DD5")   # biru sesuai default proyek
HEADER_FONT = Font(bold=True, color="FFFFFF")
ALT_FILL    = PatternFill("solid", fgColor="DCE6F1")


# ─────────────────────────────────────────────
# PARSE STATUS DARI FILE .POS
# ─────────────────────────────────────────────

def _parse_pos_status(pos_path: Path) -> str:
    first_data_status = None
    try:
        with open(pos_path, "r", errors="ignore") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("%"):
                    continue
                parts = line.split()
                if len(parts) >= 6:
                    q   = parts[5]
                    val = f"Q{q}" if q.isdigit() else q
                    if first_data_status is None:
                        first_data_status = val
                    if q.isdigit() and int(q) > 0:
                        return val
    except Exception:
        pass
    return first_data_status if first_data_status is not None else "UNKNOWN"


# ─────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────

def _ensure_log_dir() -> bool:
    LOCAL_LOG_DIR.mkdir(parents=True, exist_ok=True)
    res = _sudo_run(["mkdir", "-p", str(REMOTE_LOG_DIR)])
    return res.returncode == 0


def _load_log_json(local_json: Path) -> list:
    if local_json.exists():
        try:
            with open(local_json, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, list) else []
        except Exception:
            pass
    return []


def _save_log_json(local_json: Path, records: list) -> None:
    with open(local_json, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)


def _save_log_xlsx(local_xlsx: Path, records: list) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Processing Log"

    for col_idx, col_name in enumerate(LOG_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")

    for row_idx, rec in enumerate(records, start=2):
        fill = ALT_FILL if row_idx % 2 == 0 else PatternFill()
        for col_idx, col_name in enumerate(LOG_COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=rec.get(col_name, ""))
            cell.fill = fill

    for col_idx, col_name in enumerate(LOG_COLUMNS, start=1):
        max_len = max(
            len(col_name),
            *(len(str(rec.get(col_name, ""))) for rec in records),
        ) if records else len(col_name)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 60)

    wb.save(local_xlsx)


def rebuild_log_from_remote(receiver_id: Optional[str] = None) -> None:
    """
    [v12] Diperluas untuk BRN. Logika identik v11.
    """
    if not _ensure_log_dir():
        print(f"[{datetime.now().strftime('%H:%M:%S')}][LOG] Gagal membuat direktori log remote.")
        return

    targets = [receiver_id] if receiver_id else KNOWN_RECEIVERS

    for rcv_id in targets:
        json_name, xlsx_name = _log_names(rcv_id)
        local_json  = LOCAL_LOG_DIR / json_name
        local_xlsx  = LOCAL_LOG_DIR / xlsx_name
        remote_json = REMOTE_LOG_DIR / json_name
        remote_xlsx = REMOTE_LOG_DIR / xlsx_name

        _sudo_copy(remote_json, local_json)
        existing_records = _load_log_json(local_json)

        if not existing_records:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][LOG:{rcv_id}] Tidak ada log lama untuk di-rebuild.")
            continue

        present: set = set()
        rcv_remote_root = _remote_output_dir(rcv_id)
        for ctype, subdir in CORRECTION_SUBDIR.items():
            remote_subdir = rcv_remote_root / subdir
            res = _sudo_run(["ls", str(remote_subdir)])
            if res.returncode == 0:
                for fname in res.stdout.splitlines():
                    fname = fname.strip()
                    if fname.lower().endswith(".pos"):
                        present.add(fname)

        kept = [
            r for r in existing_records
            if r.get("pos_file", "NONE") in ("NONE", "")
            or r.get("status") == "FAILED"
            or r.get("pos_file", "") in present
        ]

        removed = len(existing_records) - len(kept)
        if removed:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][LOG:{rcv_id}] Rebuild: {removed} record dihapus.")

        _save_log_json(local_json, kept)
        _save_log_xlsx(local_xlsx, kept)

        for local_f, remote_f in [(local_json, remote_json), (local_xlsx, remote_xlsx)]:
            if _sudo_write(local_f, remote_f):
                print(f"[{datetime.now().strftime('%H:%M:%S')}][LOG:{rcv_id}] Rebuild selesai → {remote_f}")
            else:
                print(f"[{datetime.now().strftime('%H:%M:%S')}][LOG:{rcv_id}] Gagal sinkron rebuild: {remote_f.name}")

        for local_f in (local_json, local_xlsx):
            try:
                if local_f.exists():
                    local_f.unlink()
            except Exception:
                pass


def append_processing_log(
    receiver_id:              str,
    rover_name:               str,
    base_name:                str,
    obs_date:                 str,
    correction_type:          str,
    corr_info:                dict,
    pos_path:                 Optional[Path],
    duration_s:               float,
    success:                  bool,
    pos_status:               Optional[str] = None,
    duration_merge_convert_s: float = 0.0,    # [v12] durasi merge+konversi
) -> None:
    """
    [v12] Tambah kolom duration_merge_convert_s.
    duration_transform_plot_s diisi nol di sini; diperbarui oleh update_log_timing().
    """
    if not _ensure_log_dir():
        return

    json_name, xlsx_name = _log_names(receiver_id)
    local_json  = LOCAL_LOG_DIR / json_name
    local_xlsx  = LOCAL_LOG_DIR / xlsx_name
    remote_json = REMOTE_LOG_DIR / json_name
    remote_xlsx = REMOTE_LOG_DIR / xlsx_name

    _sudo_copy(remote_json, local_json)
    records = _load_log_json(local_json)

    if pos_status is not None:
        status = pos_status
    elif not success:
        status = "FAILED"
    elif pos_path and pos_path.exists():
        status = _parse_pos_status(pos_path)
    else:
        status = "FAILED"

    record = {
        "processing_time":          datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "obs_date":                 obs_date,
        "rover":                    rover_name,
        "base":                     base_name,
        "correction_type":          correction_type,
        "status":                   status,
        "ORB_type":                 corr_info.get("SP3_type", "NONE"),
        "CLK_type":                 corr_info.get("CLK_type", "NONE"),
        "ERP_type":                 corr_info.get("ERP_type", "NONE"),
        "ORB_name":                 corr_info.get("SP3_name", "NONE"),
        "CLK_name":                 corr_info.get("CLK_name", "NONE"),
        "ERP_name":                 corr_info.get("ERP_name", "NONE"),
        "pos_file":                 pos_path.name if pos_path else "NONE",
        "duration_s":               round(duration_s, 2),
        "duration_merge_convert_s": round(duration_merge_convert_s, 2),  # [v12]
        "duration_transform_plot_s": 0.0,                                # [v12] diisi nanti
    }
    records.append(record)

    _save_log_json(local_json, records)
    _save_log_xlsx(local_xlsx, records)

    for local_f, remote_f in [(local_json, remote_json), (local_xlsx, remote_xlsx)]:
        if _sudo_write(local_f, remote_f):
            print(f"[{datetime.now().strftime('%H:%M:%S')}][LOG:{receiver_id}] Diperbarui → {remote_f}")
        else:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][LOG:{receiver_id}] Gagal sinkron: {remote_f.name}")

    for local_f in (local_json, local_xlsx):
        try:
            if local_f.exists():
                local_f.unlink()
        except Exception:
            pass


def update_log_timing(
    receiver_id:            str,
    obs_date:               str,
    duration_transform_s:   float,
) -> None:
    """
    [v12] Perbarui kolom duration_transform_plot_s pada record log terbaru
    untuk receiver_id + obs_date yang sesuai.
    Dipanggil dari transform_plot_v12 setelah pipeline selesai.
    """
    if not _ensure_log_dir():
        return

    json_name, xlsx_name = _log_names(receiver_id)
    local_json  = LOCAL_LOG_DIR / json_name
    local_xlsx  = LOCAL_LOG_DIR / xlsx_name
    remote_json = REMOTE_LOG_DIR / json_name
    remote_xlsx = REMOTE_LOG_DIR / xlsx_name

    _sudo_copy(remote_json, local_json)
    records = _load_log_json(local_json)

    # Perbarui record terakhir yang sesuai obs_date
    updated = False
    for rec in reversed(records):
        if rec.get("obs_date") == obs_date and rec.get("duration_transform_plot_s", -1) == 0.0:
            rec["duration_transform_plot_s"] = round(duration_transform_s, 2)
            updated = True
            break

    if not updated:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][LOG:{receiver_id}] "
              f"Tidak ada record untuk update timing transform {obs_date}")
        for local_f in (local_json, local_xlsx):
            try:
                if local_f.exists():
                    local_f.unlink()
            except Exception:
                pass
        return

    _save_log_json(local_json, records)
    _save_log_xlsx(local_xlsx, records)

    for local_f, remote_f in [(local_json, remote_json), (local_xlsx, remote_xlsx)]:
        _sudo_write(local_f, remote_f)

    for local_f in (local_json, local_xlsx):
        try:
            if local_f.exists():
                local_f.unlink()
        except Exception:
            pass


# ─────────────────────────────────────────────
# MAIN PROCESSOR
# ─────────────────────────────────────────────

def process_rover(
    rover_file:               Path,
    cfg:                      RunConfig,
    receiver_id:              Optional[str] = None,
    force_reprocess:          bool = False,
    duration_merge_convert_s: float = 0.0,   # [v12] durasi merge+konversi dari watcher
):
    """
    [v12] Tambah parameter duration_merge_convert_s untuk dicatat ke log.
    Semua logika v11 dipertahankan identik.
    """
    if receiver_id is None:
        receiver_id = _infer_receiver_id(rover_file.name)

    stem = _rover_stem(rover_file.name)
    dt   = parse_rinex_start_time(rover_file)
    print(f"[{datetime.now().strftime('%H:%M:%S')}][INFO:{receiver_id}] "
          f"Memproses {rover_file.name} | {dt.date()}")

    remote_rover = fetch_rover_obs(receiver_id, rover_file.name)
    if remote_rover is None:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][ERROR:{receiver_id}] "
              f"Rover file tidak ditemukan di remote: {rover_file.name}")
        return

    sp3_path, clk_path, erp_path, corr_info = download_igs_products(
        dt, cfg.dirs["CORR_DIR"]
    )
    precise_mode = sp3_path is not None

    if precise_mode:
        sp3_type = corr_info.get("SP3_type", "RAPID").upper()
        clk_type = corr_info.get("CLK_type", "RAPID").upper()
        ranks    = [CORRECTION_RANK.get(sp3_type, 1), CORRECTION_RANK.get(clk_type, 1)]
        min_rank = min(ranks)
        available_type = "FINAL" if min_rank >= CORRECTION_RANK["FINAL"] else "RAPID"
    else:
        available_type = "BROADCAST"

    print(f"[{datetime.now().strftime('%H:%M:%S')}][MODE:{receiver_id}] {available_type} | "
          f"SP3={corr_info.get('SP3_type')} CLK={corr_info.get('CLK_type')}")

    if not need_process(receiver_id, stem, cfg.dirs["OUT_DIR"], available_type,
                        force_reprocess=force_reprocess):
        print(f"[{datetime.now().strftime('%H:%M:%S')}][SKIP:{receiver_id}] "
              f"{rover_file.name} sudah diproses dengan kualitas {available_type} atau lebih tinggi.")
        return

    out_name  = build_output_name(stem, available_type)
    local_out = _local_pos_path(cfg.dirs["OUT_DIR"], out_name)

    base_obs, base_nav = find_and_copy_cbkc_base(dt)
    if not base_obs:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][ERROR:{receiver_id}] "
              f"File base merge tidak tersedia untuk {dt.date()}")
        _cleanup_temp_inputs(None, None, remote_rover)
        return

    conf_map = cfg.base_conf_precise if precise_mode else cfg.base_conf_broadcast
    template = conf_map.get("BKC")
    if not template or not template.exists():
        print(f"[{datetime.now().strftime('%H:%M:%S')}][ERROR:{receiver_id}] "
              f"Template konfigurasi BKC tidak ditemukan: {template}")
        return

    conf_path = make_override_conf(template, cfg.dirs["CONF_TMP_ROOT"], stem)

    inputs: List[Path] = [remote_rover, base_obs]
    if base_nav:
        inputs.append(base_nav)
    if precise_mode:
        for p in (sp3_path, clk_path, erp_path):
            if p:
                inputs.append(p)

    cfg.dirs["OUT_DIR"].mkdir(parents=True, exist_ok=True)
    best_existing = _best_existing_type(receiver_id, stem, cfg.dirs["OUT_DIR"])
    if force_reprocess and best_existing == available_type:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][OVERWRITE:{receiver_id}] "
              f"{rover_file.name}: {available_type} diperbarui")
    elif best_existing:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][REPROCESS:{receiver_id}] "
              f"{rover_file.name}: {best_existing} → {available_type}")
    else:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][{available_type}:{receiver_id}] "
              f"rnx2rtkp {rover_file.name} ...")

    rc, dur = run_rnx2rtkp(cfg.rtkexe, conf_path, local_out, inputs, dt)

    base_name_log = base_obs.name if base_obs else "NONE"

    pos_has_data = False
    if local_out.exists() and local_out.stat().st_size > 0:
        try:
            with open(local_out, "r", errors="ignore") as _pf:
                for _line in _pf:
                    if _line.strip() and not _line.startswith("%"):
                        pos_has_data = True
                        break
        except Exception:
            pass

    if rc == 0 and local_out.exists() and pos_has_data:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][SUKSES:{receiver_id}] "
              f"{out_name} ({dur:.1f}s)")

        pos_status_str = _parse_pos_status(local_out)

        remote_out = _remote_pos_path(receiver_id, out_name, available_type)
        if _sudo_write(local_out, remote_out):
            print(f"[{datetime.now().strftime('%H:%M:%S')}][OUTPUT:{receiver_id}] "
                  f"Tersimpan → {remote_out}")
            try:
                local_out.unlink()
            except Exception:
                pass
        else:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][WARN:{receiver_id}] "
                  f"Gagal ke output remote, file ada di lokal: {local_out}")

        append_processing_log(
            receiver_id              = receiver_id,
            rover_name               = rover_file.name,
            base_name                = base_name_log,
            obs_date                 = str(dt.date()),
            correction_type          = available_type,
            corr_info                = corr_info,
            pos_path                 = local_out,
            duration_s               = dur,
            success                  = True,
            pos_status               = pos_status_str,
            duration_merge_convert_s = duration_merge_convert_s,   # [v12]
        )

        _remove_lower_quality(stem, cfg.dirs["OUT_DIR"], available_type)

    else:
        if rc != 0:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][GAGAL:{receiver_id}] "
                  f"RTKLIB return code: {rc}")
        if local_out.exists():
            local_out.unlink()

        append_processing_log(
            receiver_id              = receiver_id,
            rover_name               = rover_file.name,
            base_name                = base_name_log,
            obs_date                 = str(dt.date()),
            correction_type          = available_type,
            corr_info                = corr_info,
            pos_path                 = None,
            duration_s               = dur,
            success                  = False,
            duration_merge_convert_s = duration_merge_convert_s,   # [v12]
        )

    _cleanup_temp_inputs(base_obs, base_nav, remote_rover)


def _cleanup_temp_inputs(
    base_obs:    Optional[Path],
    base_nav:    Optional[Path],
    rover_local: Optional[Path],
) -> None:
    deleted = []
    for p in (base_obs, base_nav, rover_local):
        if p and p.exists():
            try:
                p.unlink()
                deleted.append(p.name)
            except Exception as e:
                print(f"[{datetime.now().strftime('%H:%M:%S')}][CLEANUP] Gagal hapus {p.name}: {e}")
    if deleted:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][CLEANUP] Cache temp dihapus: {', '.join(deleted)}")

    if base_obs:
        parent = base_obs.parent
        try:
            if parent.exists() and not any(parent.iterdir()):
                parent.rmdir()
        except Exception:
            pass


# ─────────────────────────────────────────────
# SCAN TANGGAL YANG SUDAH DIPROSES PER RECEIVER
# ─────────────────────────────────────────────

def _get_all_processed_dates(receiver_id: str) -> Dict[str, str]:
    """
    [v12] Identik v11; otomatis mendukung BRN karena folder sudah dibuat.
    """
    result: Dict[str, str] = {}

    for ctype in CORRECTION_RANK:
        subdir = _remote_output_dir(receiver_id) / CORRECTION_SUBDIR[ctype]
        res    = _sudo_run(["ls", str(subdir)])
        if res.returncode != 0:
            continue
        for fname in res.stdout.splitlines():
            fname = fname.strip()
            if not fname.lower().endswith(".pos"):
                continue
            parts = Path(fname).stem.split("_")
            if len(parts) >= 2 and len(parts[1]) == 8 and parts[1].isdigit():
                date_str = parts[1]
                existing = result.get(date_str)
                if existing is None or CORRECTION_RANK[ctype] > CORRECTION_RANK[existing]:
                    result[date_str] = ctype

    return result


# ─────────────────────────────────────────────
# CORRECTION UPGRADE CHECKER
# ─────────────────────────────────────────────

class CorrectionUpgradeChecker:
    """[v12] Identik v11; BRN ditangani otomatis karena masuk KNOWN_RECEIVERS."""

    def __init__(
        self,
        receiver_ids: List[str],
        cfg:          RunConfig,
        interval:     float = 6 * 3600,
    ):
        self.receiver_ids = receiver_ids
        self.cfg          = cfg
        self.interval     = interval
        self._stop        = threading.Event()
        self._thread      = threading.Thread(target=self._run, daemon=True)

    def start(self) -> None:
        self._thread.start()
        print(f"[{datetime.now().strftime('%H:%M:%S')}][UPGRADE CHECKER] Aktif — "
              f"cek upgrade koreksi setiap {self.interval / 3600:.1f} jam")

    def stop(self) -> None:
        self._stop.set()

    def _run(self) -> None:
        self._stop.wait(300)
        while not self._stop.is_set():
            try:
                self._check_and_upgrade()
            except Exception as e:
                print(f"[{datetime.now().strftime('%H:%M:%S')}][UPGRADE CHECKER] Error: {e}")
            self._stop.wait(self.interval)

    def _check_and_upgrade(self) -> None:
        print(f"\n[UPGRADE CHECKER] {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} "
              f"— mulai cek upgrade koreksi IGS ...")
        total_upgraded = 0

        for rcv_id in self.receiver_ids:
            processed = _get_all_processed_dates(rcv_id)
            non_final = {
                date_str: ctype
                for date_str, ctype in processed.items()
                if ctype != "FINAL"
            }

            if not non_final:
                print(f"[{datetime.now().strftime('%H:%M:%S')}][UPGRADE CHECKER:{rcv_id}] "
                      f"Semua {len(processed)} tanggal sudah FINAL, skip.")
                continue

            print(f"[{datetime.now().strftime('%H:%M:%S')}][UPGRADE CHECKER:{rcv_id}] "
                  f"{len(non_final)} tanggal belum FINAL dari {len(processed)} total ...")

            for date_str in sorted(non_final.keys()):
                current_type = non_final[date_str]
                try:
                    dt = datetime.strptime(date_str, "%Y%m%d").replace(tzinfo=timezone.utc)
                    sp3, clk, erp, info = download_igs_products(dt, self.cfg.dirs["CORR_DIR"])

                    if sp3 is not None:
                        sp3_type = info.get("SP3_type", "RAPID").upper()
                        clk_type = info.get("CLK_type", "RAPID").upper()
                        min_rank = min(
                            CORRECTION_RANK.get(sp3_type, 1),
                            CORRECTION_RANK.get(clk_type, 1),
                        )
                        available_type = "FINAL" if min_rank >= CORRECTION_RANK["FINAL"] else "RAPID"
                    else:
                        available_type = "BROADCAST"

                    if CORRECTION_RANK[available_type] > CORRECTION_RANK[current_type]:
                        print(f"[{datetime.now().strftime('%H:%M:%S')}][UPGRADE CHECKER:{rcv_id}] "
                              f"{date_str}: {current_type} → {available_type}, proses ulang ...")
                        rover_path = Path(f"{rcv_id}_{date_str}.obs")
                        process_rover(rover_path, self.cfg,
                                      receiver_id=rcv_id, force_reprocess=True)
                        total_upgraded += 1
                except Exception as e:
                    print(f"[{datetime.now().strftime('%H:%M:%S')}][UPGRADE CHECKER:{rcv_id}] "
                          f"Error {date_str}: {e}")

        status = f"{total_upgraded} tanggal di-upgrade" if total_upgraded \
            else "tidak ada upgrade baru"
        print(f"[{datetime.now().strftime('%H:%M:%S')}][UPGRADE CHECKER] Selesai — {status}.")
