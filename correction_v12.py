# -*- coding: utf-8 -*-
"""
correction_v12.py

"""
from __future__ import annotations

import subprocess
from datetime import datetime, timezone
from pathlib import Path
from typing import Tuple, Optional, Dict

GARNER_HTTP = "https://garner.ucsd.edu/pub/products"

FTP_SOURCES = [
    ("IGN",  "ftp://igs.ensg.ign.fr/pub/igs/products"),
    ("KASI", "ftp://nfs.kasi.re.kr/gps/products"),
    ("BKG",  "ftp://igs-ftp.bkg.bund.de/IGS/products"),
    ("WHU",  "ftp://igs.gnsswhu.cn/pub/gps/products"),
    ("ESA",  "ftp://gssc.esa.int/gnss/products"),
]

MIN_FILE_SIZE = 100


def gps_week(dt: datetime) -> int:
    gps_epoch = datetime(1980, 1, 6, tzinfo=timezone.utc)
    dt_utc    = dt.astimezone(timezone.utc)
    days      = (dt_utc - gps_epoch).days
    return days // 7


def _is_valid_gzip(path: Path) -> bool:
    try:
        with open(path, "rb") as f:
            return f.read(2) == b"\x1f\x8b"
    except Exception:
        return False


def _run_curl(url: str, dst: Path) -> bool:
    dst.parent.mkdir(parents=True, exist_ok=True)
    args = [
        "curl", "-L", "--ftp-pasv",
        "--connect-timeout", "1",
        "--max-time",        "10",
        "-C", "-",
        "-o", str(dst),
        url,
    ]
    try:
        res = subprocess.run(args, check=False, capture_output=True)
        if res.returncode != 0:
            if dst.exists():
                dst.unlink()
            return False
        if not dst.exists() or dst.stat().st_size == 0:
            return False
        if not _is_valid_gzip(dst):
            dst.unlink()
            return False
        return True
    except Exception:
        if dst.exists():
            dst.unlink()
        return False


def _unzip_gz(gz_path: Path) -> Optional[Path]:
    if not gz_path.exists():
        return None
    if not _is_valid_gzip(gz_path):
        print(f"[{datetime.now().strftime('%H:%M:%S')}][UNZIP] Tidak valid, hapus: {gz_path.name}")
        gz_path.unlink()
        return None

    parent     = gz_path.parent
    before     = set(parent.iterdir())
    dest_guess = gz_path.with_suffix("")
    try:
        result = subprocess.run(
            ["gunzip", "-f", str(gz_path)],
            check=False, capture_output=True,
        )
        if result.returncode != 0:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][UNZIP] gunzip gagal ({gz_path.name}): "
                  f"{result.stderr.strip()}")
            if gz_path.exists():
                gz_path.unlink()
            return None

        after      = set(parent.iterdir())
        new_files  = after - before
        candidates = [
            p for p in new_files
            if p.suffix.lower() != ".gz" and p.stat().st_size >= MIN_FILE_SIZE
        ]
        if candidates:
            dest = candidates[0]
        elif dest_guess.exists() and dest_guess.stat().st_size >= MIN_FILE_SIZE:
            dest = dest_guess
        else:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][UNZIP] File hasil tidak ditemukan "
                  f"atau terlalu kecil: {gz_path.name}")
            if dest_guess.exists():
                dest_guess.unlink()
            return None

        return dest
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][UNZIP] Exception: {e}")
        return None


def _download_file(week: int, gz_name: str, out_dir: Path) -> Tuple[Optional[Path], str]:
    local_gz = out_dir / gz_name

    if local_gz.exists():
        if not _is_valid_gzip(local_gz):
            print(f"[{datetime.now().strftime('%H:%M:%S')}][CLEAN] Hapus .gz tidak valid: {gz_name}")
            local_gz.unlink()
        else:
            unzipped = _unzip_gz(local_gz)
            if unzipped:
                return unzipped, "LOCAL_GZ"

    url = f"{GARNER_HTTP}/{week}/{gz_name}"
    print(f"[{datetime.now().strftime('%H:%M:%S')}][CURL] Coba GARNER: {gz_name}")
    if local_gz.exists():
        local_gz.unlink()
    if _run_curl(url, local_gz):
        unzipped = _unzip_gz(local_gz)
        if unzipped:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][CURL] Berhasil dari GARNER: {unzipped.name}")
            return unzipped, "GARNER"

    for s_name, s_root in FTP_SOURCES:
        if local_gz.exists():
            local_gz.unlink()
        url = f"{s_root}/{week}/{gz_name}"
        print(f"[{datetime.now().strftime('%H:%M:%S')}][CURL] Coba {s_name}: {gz_name}")
        if _run_curl(url, local_gz):
            unzipped = _unzip_gz(local_gz)
            if unzipped:
                print(f"[{datetime.now().strftime('%H:%M:%S')}][CURL] Berhasil dari {s_name}: {unzipped.name}")
                return unzipped, s_name

    if local_gz.exists():
        local_gz.unlink()
    return None, "NONE"


def _try_candidates(
    week:       int,
    out_dir:    Path,
    candidates: Tuple[Tuple[str, str], ...],
) -> Tuple[Optional[Path], str, str, Optional[str]]:
    for c_type, c_name in candidates:
        local_path = out_dir / c_name
        if local_path.exists() and local_path.stat().st_size >= MIN_FILE_SIZE:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][LOCAL] Pakai file lokal: {c_name}")
            return local_path, c_type, c_name, "LOCAL"

        gz_name = c_name + ".gz"
        path, src = _download_file(week, gz_name, out_dir)
        if path:
            return path, c_type, c_name, src

        print(f"[{datetime.now().strftime('%H:%M:%S')}][WARN] {c_type} ({c_name}) tidak tersedia.")

    return None, "NONE", "NONE", None


def download_igs_products(
    dt: datetime,
    out_dir: Path,
) -> Tuple[Optional[Path], Optional[Path], Optional[Path], Dict]:
    out_dir.mkdir(parents=True, exist_ok=True)
    week = gps_week(dt)

    dt_utc = dt.astimezone(timezone.utc)
    year   = dt_utc.year
    doy    = dt_utc.timetuple().tm_yday
    stamp  = f"{year}{doy:03d}0000"

    info: Dict = {}

    print(f"[{datetime.now().strftime('%H:%M:%S')}][IGS] Download koreksi untuk {dt_utc.date()} "
          f"(GPS week {week}, DOY {doy:03d}, stamp {stamp})")

    sp3_cand = (
        ("FINAL", f"IGS0OPSFIN_{stamp}_01D_15M_ORB.SP3"),
        ("RAPID", f"IGS0OPSRAP_{stamp}_01D_15M_ORB.SP3"),
    )
    sp3_path, sp3_type, sp3_name, sp3_src = _try_candidates(week, out_dir, sp3_cand)
    info.update({"SP3_type": sp3_type, "SP3_src": sp3_src or "NONE", "SP3_name": sp3_name or "NONE"})

    clk_cand = (
        ("FINAL", f"IGS0OPSFIN_{stamp}_01D_30S_CLK.CLK"),
        ("RAPID", f"IGS0OPSRAP_{stamp}_01D_05M_CLK.CLK"),
    )
    clk_path, clk_type, clk_name, clk_src = _try_candidates(week, out_dir, clk_cand)
    info.update({"CLK_type": clk_type, "CLK_src": clk_src or "NONE", "CLK_name": clk_name or "NONE"})

    erp_cand = (
        ("FINAL", f"IGS0OPSFIN_{stamp}_07D_01D_ERP.ERP"),
        ("RAPID", f"IGS0OPSRAP_{stamp}_01D_01D_ERP.ERP"),
    )
    erp_path, erp_type, erp_name, erp_src = _try_candidates(week, out_dir, erp_cand)
    info.update({"ERP_type": erp_type, "ERP_src": erp_src or "NONE", "ERP_name": erp_name or "NONE"})

    print(f"[{datetime.now().strftime('%H:%M:%S')}][INFO] SP3={sp3_type}@{sp3_src or 'NONE'}  "
          f"CLK={clk_type}@{clk_src or 'NONE'}  "
          f"ERP={erp_type}@{erp_src or 'NONE'}")

    return sp3_path, clk_path, erp_path, info
