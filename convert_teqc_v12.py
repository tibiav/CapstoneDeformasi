# -*- coding: utf-8 -*-
"""
convert_teqc_v12.py

"""

import os
import re
import shutil
import subprocess
import tarfile
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from collections import defaultdict
from typing import Callable, Dict, List, Tuple, Optional

# ─────────────────────────────────────────────
# PATH KONFIGURASI GLOBAL
# ─────────────────────────────────────────────
SUDO_PASSWORD = "capstonedeformasi"

REMOTE_RINEX_ROOT = Path("/home/deformasi/output/file rinex receiver")

# Pola nama file UBX: PREFIX_YYYYMMDD_hhmm*.ubx
UBX_PATTERN = re.compile(r"^([A-Z]{3})_(\d{8})_\d{4}.*\.ubx$", re.IGNORECASE)

# Root direktori TAR receiver BRN
BRN_TAR_ROOT = Path("/home/deformasi/receiver/BRN/1HZ_15M")

# Cache lokal untuk TAR dan RINEX sementara BRN
BRN_LOCAL_CACHE = Path("/tmp/brn_cache")

# Direktori file temp sorted BRN (dihapus setelah process_rover selesai)
BRN_SORTED_TEMP_DIR = Path("/tmp/brn_sorted")

# Semaphore: batasi sort BRN hanya 1 proses sekaligus untuk mencegah OOM
_BRN_SORT_SEMAPHORE = threading.Semaphore(1)

# ─────────────────────────────────────────────
# MAPPING STATION NAME (RINEX 2.11 standar)
# ssss: 4-character station name
# ─────────────────────────────────────────────
STATION_NAME_MAP: Dict[str, str] = {
    "KPA": "KPPA",
    "OMG": "OMGA",
    "BRN": "BRN0",   # [v12] BRN → BRN0
}

OBSERVER_AGENCY = "CAPSTONE DEFORMASI / TGG"
REC_TYPE        = "UNKNOWN / UBLOX NEO-M8T / ESP32"
ANT_TYPE        = "UNKNOWN"

RINEX_TYPE_CHAR: Dict[str, str] = {
    "obs":  "o",
    "nav":  "n",
    "gnav": "g",
    "hnav": "h",
    "qnav": "l",
    "lnav": "l",
    "cnav": "n",
    "inav": "n",
    # [v12] Tipe khusus BRN: .xxd = raw obs SinoGNSS (diperlakukan sebagai obs RINEX)
    "d":    "d",
}


def _date_to_doy(date_str: str) -> Tuple[int, int, int]:
    """'YYYYMMDD' → (year, doy, yy_int)"""
    dt  = datetime.strptime(date_str, "%Y%m%d")
    doy = dt.timetuple().tm_yday
    return dt.year, doy, dt.year % 100


def rinex_standard_name(receiver_id: str, date_str: str, file_type: str) -> str:
    """
    [v11] Hasilkan nama file RINEX sesuai standar 2.11: ssssdddf.yyt
    [v12] Diperluas untuk BRN: BRN0{DOY}0.{YY}d
    """
    ssss     = STATION_NAME_MAP.get(receiver_id.upper(), receiver_id.upper()[:4].ljust(4, "X"))
    _, doy, yy = _date_to_doy(date_str)
    f_char   = "0"
    yy_str   = f"{yy:02d}"
    t_char   = RINEX_TYPE_CHAR.get(file_type.lower(), file_type[0].lower())
    return f"{ssss}{doy:03d}{f_char}.{yy_str}{t_char}"


def _patch_rinex_header(obs_path: Path, receiver_id: str) -> None:
    """
    [v11] Patch header RINEX 2.11 untuk mengisi field yang kosong.
    Dipertahankan identik dengan v11.
    """
    if not obs_path.exists():
        return

    marker_name = STATION_NAME_MAP.get(receiver_id.upper(),
                                       receiver_id.upper()[:4].ljust(4, "X"))
    try:
        lines     = obs_path.read_text(errors="ignore").splitlines(keepends=True)
        new_lines = []
        in_header = True

        for line in lines:
            if not in_header:
                new_lines.append(line)
                continue

            label = line[60:80].rstrip() if len(line) >= 80 else ""

            if "END OF HEADER" in label:
                in_header = False
                new_lines.append(line)
                continue

            content = line[:60] if len(line) >= 60 else line.rstrip().ljust(60)

            if label == "MARKER NAME" and content.strip() == "":
                line = f"{marker_name:<60}MARKER NAME         \n"
            elif label == "OBSERVER / AGENCY" and content.strip() == "":
                line = f"{'CAPSTONE DEFORMASI':<20}{'TGG':<40}OBSERVER / AGENCY   \n"
            elif label == "REC # / TYPE / VERS" and content.strip() == "":
                line = f"{'UNKNOWN':<20}{'UBLOX NEO-M8T':<20}{'ESP32':<20}REC # / TYPE / VERS \n"
            elif label == "ANT # / TYPE" and content.strip() == "":
                line = f"{'UNKNOWN':<20}{'':<40}ANT # / TYPE        \n"

            new_lines.append(line)

        obs_path.write_text("".join(new_lines), errors="ignore")
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][PATCH] Gagal patch header {obs_path.name}: {e}")


# ─────────────────────────────────────────────
# PATH KONFIGURASI QC
# ─────────────────────────────────────────────
BASE_TEQC_DIR = "/home/capstonedeformasi/Documents/Capstone/quality_control/hasil_teqc"
BASE_PLOT_DIR = "/home/deformasi/output/grafik qc"


def _qc_paths(receiver_id: str) -> Dict[str, str]:
    input_dir = str(REMOTE_RINEX_ROOT / receiver_id)
    teqc_dir  = os.path.join(BASE_TEQC_DIR, receiver_id)
    plot_dir  = os.path.join(BASE_PLOT_DIR,  receiver_id)
    return {
        "input_dir": input_dir,
        "teqc_dir":  teqc_dir,
        "plot_dir":  plot_dir,
        "sky_dir":   os.path.join(plot_dir, "Sky Plot"),
        "vis_dir":   os.path.join(plot_dir, "Satellite Signal Visibility"),
        "dop_dir":   os.path.join(plot_dir, "DOP"),
        "snr_dir":   os.path.join(plot_dir, "SNR"),
    }


def run_qc_pipeline(receiver_id: str, obs_path: Path) -> None:
    """[v11] Jalankan pipeline QC untuk satu file obs. Identik dengan v11."""
    try:
        import plot_qc_rev4 as qc
    except ImportError as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][QC:{receiver_id}] "
              f"Modul plot_qc_rev4 tidak ditemukan, QC dilewati: {e}")
        return

    paths = _qc_paths(receiver_id)
    for d in (paths["teqc_dir"], paths["sky_dir"], paths["vis_dir"],
              paths["dop_dir"], paths["snr_dir"]):
        os.makedirs(d, exist_ok=True)

    fname = obs_path.name
    _ext  = obs_path.suffix
    if len(_ext) == 4 and _ext[1:3].isdigit() and _ext[3:].isalpha():
        base_key = obs_path.stem + "." + _ext[1:3]
    else:
        base_key = obs_path.stem

    input_dir = paths["input_dir"]
    try:
        pairs = qc.find_rinex_pairs(input_dir)
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][QC:{receiver_id}] "
              f"find_rinex_pairs gagal: {e}")
        return

    target = next(
        ((bk, obs_f, nav_f, extra) for bk, obs_f, nav_f, extra in pairs
         if bk == base_key),
        None
    )
    if target is None:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][QC:{receiver_id}] "
              f"Pasangan nav tidak ditemukan untuk {base_key}, QC dilewati.")
        return

    _, obs_file, nav_file, extra_navs = target
    print(f"[{datetime.now().strftime('%H:%M:%S')}][QC:{receiver_id}] Mulai QC: {base_key}")

    try:
        qc.run_teqc(
            base_key, obs_file, nav_file,
            input_dir=input_dir,
            teqc_dir=paths["teqc_dir"],
            extra_navs=extra_navs,
        )
        obs_abs = os.path.join(input_dir, obs_file)
        qc.make_plots(
            base_key, obs_abs, nav_file,
            input_dir=input_dir,
            teqc_dir=paths["teqc_dir"],
            paths=paths,
            extra_navs=extra_navs,
        )
        print(f"[{datetime.now().strftime('%H:%M:%S')}][QC:{receiver_id}] Selesai: {base_key}")
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][QC:{receiver_id}] "
              f"Error saat QC {base_key}: {e}")


# ─────────────────────────────────────────────
# KONFIGURASI
# ─────────────────────────────────────────────

@dataclass
class UbxConvertConfig:
    """Konfigurasi konversi UBX → RINEX (basis, tidak bergantung pada receiver)."""
    convbin_path:     Path
    output_dir:       Path
    rinex_version:    str   = "2.11"
    debounce_delay:   float = 5.0
    local_ubx_cache:  Path  = field(default_factory=lambda: Path("/tmp/ubx_cache"))


@dataclass
class ReceiverConfig:
    """
    Konfigurasi untuk satu receiver.
    [v12] receiver_type: "UBX" untuk KPA/OMG, "BRN_TAR" untuk BRN.
    """
    receiver_id:      str
    receiver_dir:     Path
    ubx_cfg:          UbxConvertConfig
    remote_rinex_dir: Path = field(default=None)
    receiver_type:    str  = "UBX"     # [v12] "UBX" | "BRN_TAR"

    def __post_init__(self):
        if self.remote_rinex_dir is None:
            self.remote_rinex_dir = REMOTE_RINEX_ROOT / self.receiver_id

    @property
    def local_ubx_cache(self) -> Path:
        return self.ubx_cfg.local_ubx_cache / self.receiver_id

    @property
    def output_dir(self) -> Path:
        return self.ubx_cfg.output_dir / self.receiver_id


# ─────────────────────────────────────────────
# DAFTAR RECEIVER
# ─────────────────────────────────────────────

def build_receiver_configs(ubx_cfg: UbxConvertConfig) -> List[ReceiverConfig]:
    """
    [v12] Tambah receiver BRN dengan tipe BRN_TAR.
    BRN tidak punya UBX; receiver_dir menunjuk ke root TAR BRN.
    """
    return [
        ReceiverConfig(
            receiver_id   = "KPA",
            receiver_dir  = Path("/home/deformasi/receiver/GPS082144644587 - KAPPA"),
            ubx_cfg       = ubx_cfg,
            receiver_type = "UBX",
        ),
        ReceiverConfig(
            receiver_id   = "OMG",
            receiver_dir  = Path("/home/deformasi/receiver/GPS082144644586 - OMEGA"),
            ubx_cfg       = ubx_cfg,
            receiver_type = "UBX",
        ),
        ReceiverConfig(
            receiver_id   = "BRN",
            receiver_dir  = BRN_TAR_ROOT,   # /home/deformasi/receiver/BRN/1HZ_15M
            ubx_cfg       = ubx_cfg,
            receiver_type = "BRN_TAR",
        ),
    ]


# ─────────────────────────────────────────────
# SUDO HELPERS (identik v11)
# ─────────────────────────────────────────────

def _sudo_run(cmd: List[str]) -> subprocess.CompletedProcess:
    return subprocess.run(
        ["sudo", "-S"] + cmd,
        input=SUDO_PASSWORD + "\n",
        capture_output=True,
        text=True,
    )


def _sudo_list_dir(path: Path) -> List[str]:
    res = _sudo_run(["ls", str(path)])
    if res.returncode != 0:
        return []
    return [line.strip() for line in res.stdout.splitlines() if line.strip()]


def _sudo_stat_size(path: Path) -> int:
    res = _sudo_run(["stat", "-c", "%s", str(path)])
    if res.returncode == 0:
        try:
            return int(res.stdout.strip())
        except ValueError:
            pass
    return 0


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
# INISIALISASI FOLDER REMOTE
# ─────────────────────────────────────────────

def ensure_remote_dirs(receivers: List[ReceiverConfig]) -> None:
    """
    [v12] Pastikan semua folder remote tersedia termasuk BRN.
    Folder yang dibuat:
      /home/deformasi/output/file rinex receiver/KPA/
      /home/deformasi/output/file rinex receiver/OMG/
      /home/deformasi/output/file rinex receiver/BRN/   ← [v12] baru
    """
    dirs_to_create = [REMOTE_RINEX_ROOT]
    for rcv in receivers:
        dirs_to_create.append(rcv.remote_rinex_dir)

    for d in dirs_to_create:
        res = _sudo_run(["mkdir", "-p", str(d)])
        if res.returncode == 0:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][DIR] Folder tersedia: {d}")
        else:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][WARN] Gagal membuat folder: {d} — {res.stderr.strip()}")


# ─────────────────────────────────────────────
# UBX: LIST & GROUP (identik v11)
# ─────────────────────────────────────────────

def list_ubx_files(receiver_dir: Path) -> List[Tuple[Path, str, int]]:
    results: List[Tuple[Path, str, int]] = []
    entries = _sudo_list_dir(receiver_dir)
    for fname in entries:
        if UBX_PATTERN.match(fname):
            fpath = receiver_dir / fname
            size  = _sudo_stat_size(fpath)
            results.append((fpath, fname, size))
    return results


def group_ubx_by_date(
    ubx_list: List[Tuple[Path, str, int]]
) -> Dict[str, List[Tuple[Path, str, int]]]:
    grouped: Dict[str, List[Tuple[Path, str, int]]] = defaultdict(list)
    for fpath, fname, size in ubx_list:
        m = UBX_PATTERN.match(fname)
        if m:
            date_str = m.group(2)
            grouped[date_str].append((fpath, fname, size))
    return grouped


def file_signature(
    file_list: List[Tuple[Path, str, int]]
) -> Tuple[Tuple[str, int], ...]:
    return tuple(sorted((fname, size) for _, fname, size in file_list))


def combine_ubx(local_files: List[Path], combined_path: Path) -> None:
    combined_path.parent.mkdir(parents=True, exist_ok=True)
    with open(combined_path, "wb") as outfile:
        for p in sorted(local_files):
            with open(p, "rb") as infile:
                outfile.write(infile.read())


def convert_to_rinex(
    cfg:         UbxConvertConfig,
    ubx_path:    Path,
    base_name:   str,
    out_dir:     Path,
    receiver_id: str = "",
    date_str:    str = "",
) -> Optional[Tuple[Path, Path, Optional[Path]]]:
    """[v11] Konversi UBX ke RINEX. Identik dengan v11."""
    out_dir.mkdir(parents=True, exist_ok=True)

    if receiver_id and date_str:
        obs_name  = rinex_standard_name(receiver_id, date_str, "obs")
        nav_name  = rinex_standard_name(receiver_id, date_str, "nav")
        gnav_name = rinex_standard_name(receiver_id, date_str, "gnav")
        hnav_name = rinex_standard_name(receiver_id, date_str, "hnav")
        qnav_name = rinex_standard_name(receiver_id, date_str, "qnav")
        lnav_name = rinex_standard_name(receiver_id, date_str, "lnav")
        cnav_name = rinex_standard_name(receiver_id, date_str, "cnav")
        inav_name = rinex_standard_name(receiver_id, date_str, "inav")
        sbs_name  = f"{STATION_NAME_MAP.get(receiver_id.upper(), receiver_id[:4])}" \
                    f"{_date_to_doy(date_str)[1]:03d}0.{_date_to_doy(date_str)[2]:02d}S"
    else:
        obs_name  = f"{base_name}.obs"
        nav_name  = f"{base_name}.nav"
        gnav_name = f"{base_name}.gnav"
        hnav_name = f"{base_name}.hnav"
        qnav_name = f"{base_name}.qnav"
        lnav_name = f"{base_name}.lnav"
        cnav_name = f"{base_name}.cnav"
        inav_name = f"{base_name}.inav"
        sbs_name  = f"{base_name}.sbs"

    obs_path  = out_dir / obs_name
    nav_path  = out_dir / nav_name
    gnav_path = out_dir / gnav_name

    obs_tmp  = out_dir / f".{base_name}.obs.tmp"
    nav_tmp  = out_dir / f".{base_name}.nav.tmp"
    gnav_tmp = out_dir / f".{base_name}.gnav.tmp"
    hnav_tmp = out_dir / f".{base_name}.hnav.tmp"
    qnav_tmp = out_dir / f".{base_name}.qnav.tmp"
    lnav_tmp = out_dir / f".{base_name}.lnav.tmp"
    cnav_tmp = out_dir / f".{base_name}.cnav.tmp"
    inav_tmp = out_dir / f".{base_name}.inav.tmp"
    sbs_tmp  = out_dir / f".{base_name}.sbs.tmp"

    cmd = [
        str(cfg.convbin_path),
        "-r", "ubx",
        "-v", cfg.rinex_version,
        "-os", "-od",
        "-o", str(obs_tmp),
        "-n", str(nav_tmp),
        "-g", str(gnav_tmp),
        "-h", str(hnav_tmp),
        "-q", str(qnav_tmp),
        "-l", str(lnav_tmp),
        "-b", str(cnav_tmp),
        "-i", str(inav_tmp),
        "-s", str(sbs_tmp),
        str(ubx_path),
    ]

    try:
        result = subprocess.run(cmd, capture_output=True, text=True)
        if result.returncode != 0:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][CONVBIN] error ({result.returncode}): {result.stderr.strip()}")
            for tmp in (obs_tmp, nav_tmp, gnav_tmp, hnav_tmp, qnav_tmp,
                        lnav_tmp, cnav_tmp, inav_tmp, sbs_tmp):
                if tmp.exists():
                    tmp.unlink()
            return None

        produced_gnav: Optional[Path] = None
        all_pairs = [
            (obs_tmp,  obs_path),  (nav_tmp,  nav_path),  (gnav_tmp, gnav_path),
            (hnav_tmp, out_dir / hnav_name), (qnav_tmp, out_dir / qnav_name),
            (lnav_tmp, out_dir / lnav_name), (cnav_tmp, out_dir / cnav_name),
            (inav_tmp, out_dir / inav_name), (sbs_tmp,  out_dir / sbs_name),
        ]
        for src, dst in all_pairs:
            if src.exists() and src.stat().st_size > 0:
                if dst.exists():
                    dst.unlink()
                src.rename(dst)
                if dst == gnav_path:
                    produced_gnav = gnav_path
            elif src.exists():
                src.unlink()

        if obs_path.exists() and receiver_id:
            _patch_rinex_header(obs_path, receiver_id)
            print(f"[{datetime.now().strftime('%H:%M:%S')}][PATCH] Header RINEX diperbarui: {obs_path.name}")

        return obs_path, nav_path, produced_gnav

    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][CONVBIN] Exception konversi {ubx_path.name}: {e}")
        return None


# ─────────────────────────────────────────────
# SALIN RINEX KE REMOTE
# ─────────────────────────────────────────────

def _copy_rinex_to_remote(remote_dir: Path, local_files: List[Path]) -> None:
    for lf in local_files:
        if lf and lf.exists():
            remote_dst = remote_dir / lf.name
            if _sudo_write(lf, remote_dst):
                print(f"[{datetime.now().strftime('%H:%M:%S')}][RINEX] Tersimpan → {remote_dst}")
            else:
                print(f"[{datetime.now().strftime('%H:%M:%S')}][WARN]  Gagal salin ke remote: {lf.name}")


# ─────────────────────────────────────────────
# [v12] BRN TAR HELPERS
# ─────────────────────────────────────────────

# Pola nama file TAR BRN: 1215156{x}_1HZ_15M_{YYYYMMDD}{HHMMSS}_02.tar
# Contoh: 1215156a_1HZ_15M_20260605031500_02.tar
_BRN_TAR_PATTERN = re.compile(
    r"^\d+[a-zA-Z]?_1HZ_15M_(\d{8})\d{6}_\d+\.tar$",
    re.IGNORECASE,
)


def _brn_tar_date(fname: str) -> Optional[str]:
    """Ekstrak tanggal YYYYMMDD dari nama file TAR BRN."""
    m = _BRN_TAR_PATTERN.match(fname)
    return m.group(1) if m else None


def _list_brn_tar_files(date_str: str) -> List[Tuple[Path, str, int]]:
    """
    Daftar semua file TAR BRN untuk tanggal tertentu (YYYYMMDD).
    Direktori: /home/deformasi/receiver/BRN/1HZ_15M/{YYYY}/{DOY}/
    """
    dt   = datetime.strptime(date_str, "%Y%m%d")
    doy  = dt.timetuple().tm_yday
    year = dt.year
    tar_dir = BRN_TAR_ROOT / f"{year}" / f"{doy:03d}"

    entries = _sudo_list_dir(tar_dir)
    results: List[Tuple[Path, str, int]] = []
    for fname in entries:
        if fname.lower().endswith(".tar") and _brn_tar_date(fname) == date_str:
            fpath = tar_dir / fname
            size  = _sudo_stat_size(fpath)
            if size > 0:
                results.append((fpath, fname, size))
    return sorted(results, key=lambda x: x[1])


def _find_all_brn_dates() -> Dict[str, None]:
    """
    Temukan semua tanggal yang memiliki file TAR di direktori BRN.
    Gunakan sudo find untuk efisiensi.
    """
    res = _sudo_run([
        "find", str(BRN_TAR_ROOT),
        "-maxdepth", "3",
        "-name", "*.tar",
        "-type", "f",
    ])
    dates: Dict[str, None] = {}
    if res.returncode != 0:
        return dates
    for line in res.stdout.splitlines():
        fname = Path(line.strip()).name
        date_str = _brn_tar_date(fname)
        if date_str:
            dates[date_str] = None
    return dates


def _extract_brn_tar(tar_remote: Path, tar_fname: str, local_dir: Path) -> List[Path]:
    """
    Copy satu file TAR dari remote ke lokal lalu extract.
    Return: list path file RINEX hasil extract (.xxd, .xxn, .xxg).
    """
    local_tar = local_dir / tar_fname
    if not local_tar.exists():
        if not _sudo_copy(tar_remote, local_tar):
            print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN] Gagal copy TAR: {tar_fname}")
            return []

    extracted: List[Path] = []
    try:
        with tarfile.open(local_tar, "r:*") as tf:
            for member in tf.getmembers():
                ext = Path(member.name).suffix.lower()
                # Ambil semua file RINEX: .xxd (obs), .xxn (nav), .xxg (glonass nav)
                if len(ext) == 4 and ext[1:3].isdigit() and ext[3] in ("d", "n", "g"):
                    tf.extract(member, path=local_dir)
                    extracted_path = local_dir / Path(member.name).name
                    # tar bisa extract ke subdirektori — cari file yang baru muncul
                    candidate = local_dir / member.name
                    if candidate.exists():
                        extracted.append(candidate)
                    elif extracted_path.exists():
                        extracted.append(extracted_path)
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN] Gagal extract {tar_fname}: {e}")

    return extracted


def _sort_brn_obs_streaming(merged_path: Path, temp_path: Path) -> bool:
    """
    Sort epoch file RINEX 2.11 obs BRN yang interleaved secara streaming.

    Pendekatan dua-pass untuk menjaga RAM tetap rendah:
      Pass 1 — baca file baris per baris, catat (datetime, byte_offset, byte_length)
               untuk setiap epoch. Tidak ada isi epoch yang disimpan di RAM.
      Pass 2 — sort metadata epoch berdasarkan datetime, lalu tulis temp_path
               dengan membaca ulang setiap epoch langsung dari file sumber
               sesuai urutan sorted.

    RAM yang dipakai: hanya metadata epoch (list of tuple kecil) + satu epoch
    aktif saat tulis. Untuk file 24 jam interval 15 menit = ~96 epoch →
    metadata << 1 MB.

    Return True jika berhasil, False jika gagal atau file sudah terurut.
    """
    import struct as _struct  # hanya untuk konfirmasi; tidak dipakai

    temp_path.parent.mkdir(parents=True, exist_ok=True)

    # ── PASS 1: kumpulkan metadata epoch ──────────────────────────────────
    EPOCH_RE = re.compile(
        r"^\s{1,2}(\d{2})\s+(\d{1,2})\s+(\d{1,2})\s+(\d{1,2})\s+(\d{1,2})"
        r"\s+(\d+\.\d+)\s+(\d)\s+(\d+)"
    )

    header_bytes  = b""
    epoch_meta    = []          # list of [dt, offset_start, offset_end]
    in_header     = True
    header_done   = False

    try:
        with open(merged_path, "rb") as f:
            offset = 0
            cur_dt            = None
            cur_start         = None
            lines_remaining   = 0   # baris data satelit yang masih perlu dibaca

            for raw_line in f:
                line_len = len(raw_line)

                if in_header:
                    header_bytes += raw_line
                    if b"END OF HEADER" in raw_line:
                        in_header   = False
                        header_done = True
                    offset += line_len
                    continue

                # Coba cocokkan header epoch
                try:
                    line_str = raw_line.decode("utf-8", errors="ignore")
                except Exception:
                    line_str = ""

                m = EPOCH_RE.match(line_str) if lines_remaining == 0 else None

                if m:
                    # Simpan epoch sebelumnya
                    if cur_dt is not None and cur_start is not None:
                        epoch_meta.append((cur_dt, cur_start, offset))

                    yy   = int(m.group(1))
                    year = 2000 + yy if yy < 80 else 1900 + yy
                    try:
                        cur_dt = datetime(
                            year,
                            int(m.group(2)), int(m.group(3)),
                            int(m.group(4)), int(m.group(5)),
                            int(float(m.group(6))),
                            int(round((float(m.group(6)) % 1) * 1e6)),
                        )
                    except ValueError:
                        cur_dt = None

                    n_sv           = int(m.group(8))
                    extra_hdr      = (n_sv - 1) // 12   # baris lanjutan daftar SV
                    lines_remaining = n_sv + extra_hdr
                    cur_start      = offset
                else:
                    if lines_remaining > 0:
                        lines_remaining -= 1

                offset += line_len

            # Simpan epoch terakhir
            if cur_dt is not None and cur_start is not None:
                epoch_meta.append((cur_dt, cur_start, offset))

    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN SORT] Pass-1 gagal: {e}")
        return False

    if not header_done or not epoch_meta:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN SORT] Tidak ada epoch ditemukan.")
        return False

    # Cek apakah sudah terurut — jika ya, tidak perlu tulis ulang
    times = [e[0] for e in epoch_meta if e[0] is not None]
    if times == sorted(times):
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN SORT] "
              f"{len(epoch_meta)} epoch sudah terurut, skip sort.")
        return False   # False = tidak perlu file temp

    print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN SORT] "
          f"{len(epoch_meta)} epoch tidak terurut → sorting streaming ...")

    epoch_meta.sort(key=lambda x: x[0] if x[0] is not None else datetime.max)

    # ── PASS 2: tulis temp_path mengikuti urutan sorted ───────────────────
    try:
        with open(merged_path, "rb") as src, open(temp_path, "wb") as dst:
            dst.write(header_bytes)
            for dt, start, end in epoch_meta:
                src.seek(start)
                chunk = src.read(end - start)
                dst.write(chunk)
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN SORT] Pass-2 gagal: {e}")
        if temp_path.exists():
            temp_path.unlink()
        return False

    print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN SORT] "
          f"Selesai → {temp_path.name}")
    return True


def _merge_brn_obs_files(obs_files: List[Path], output_path: Path) -> bool:
    """
    Merge semua file obs BRN (format RINEX 2.11) secara kumulatif.
    Header diambil dari file pertama; TIME OF FIRST OBS dari file pertama
    dan TIME OF LAST OBS dari file terakhir diperbarui di header hasil merge,
    identik dengan logika _merge_obs_files + _update_header_times di merge_v12.py.
    Return True jika berhasil.
    """
    if not obs_files:
        return False

    obs_files_sorted = sorted(obs_files)
    header_lines: List[str] = []
    all_data:     List[str] = []

    def _get_time_field(header: List[str], label: str) -> Optional[str]:
        for line in header:
            if label in line:
                return line[:60].strip()
        return None

    def _parse_time_value(time_str: str) -> Optional[tuple]:
        try:
            parts = time_str.split()
            return (int(parts[0]), int(parts[1]), int(parts[2]),
                    int(parts[3]), int(parts[4]), float(parts[5]), parts[6])
        except Exception:
            return None

    def _format_time_header_line(parsed: tuple, label_tail: str) -> str:
        yr, mo, dy, hr, mi, sc, sys_ = parsed
        left = f"{yr:6d}{mo:6d}{dy:6d}{hr:6d}{mi:6d}{sc:13.7f}     {sys_}"
        return f"{left:<60}{label_tail}"

    try:
        # Baca header dan data dari file pertama
        in_header = True
        first_header: List[str] = []
        with open(obs_files_sorted[0], "r", encoding="utf-8", errors="ignore") as f:
            for line in f:
                if in_header:
                    first_header.append(line.rstrip("\n"))
                    if "END OF HEADER" in line:
                        in_header = False
                else:
                    all_data.append(line)

        # Ambil TIME OF FIRST OBS dari file pertama
        first_time_str = _get_time_field(first_header, "TIME OF FIRST OBS")

        # Ambil data dari file berikutnya, sekaligus cari TIME OF LAST OBS terbaru
        last_time_str: Optional[str] = None
        for obs_file in obs_files_sorted[1:]:
            in_hdr = True
            file_header: List[str] = []
            with open(obs_file, "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    if in_hdr:
                        file_header.append(line.rstrip("\n"))
                        if "END OF HEADER" in line:
                            in_hdr = False
                    else:
                        all_data.append(line)
            candidate = _get_time_field(file_header, "TIME OF LAST OBS")
            if candidate:
                last_time_str = candidate

        # Fallback: jika TIME OF LAST OBS tidak ada di file manapun,
        # coba ambil dari file pertama
        if last_time_str is None:
            last_time_str = _get_time_field(first_header, "TIME OF LAST OBS")

        # Perbarui TIME OF FIRST/LAST OBS di header
        first_parsed = _parse_time_value(first_time_str) if first_time_str else None
        last_parsed  = _parse_time_value(last_time_str)  if last_time_str  else None

        for line in first_header:
            if first_parsed and "TIME OF FIRST OBS" in line:
                header_lines.append(_format_time_header_line(first_parsed, line[60:]))
            elif last_parsed and "TIME OF LAST OBS" in line:
                header_lines.append(_format_time_header_line(last_parsed, line[60:]))
            else:
                header_lines.append(line)

        with open(output_path, "w", encoding="utf-8") as out:
            for line in header_lines:
                out.write(line + "\n")
            for line in all_data:
                out.write(line)

        return True

    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN MERGE] Error merge obs: {e}")
        return False


def _merge_brn_nav_files(nav_files: List[Path], output_path: Path) -> bool:
    """Merge semua file nav BRN. Header dari file pertama."""
    if not nav_files:
        return False

    nav_files_sorted = sorted(nav_files)
    header_lines: List[str] = []
    all_data:     List[str] = []

    try:
        in_header = True
        with open(nav_files_sorted[0], "r", encoding="utf-8", errors="ignore") as f:
            for line in f:
                if in_header:
                    header_lines.append(line)
                    if "END OF HEADER" in line:
                        in_header = False
                else:
                    all_data.append(line)

        for nav_file in nav_files_sorted[1:]:
            in_hdr = True
            with open(nav_file, "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    if in_hdr:
                        if "END OF HEADER" in line:
                            in_hdr = False
                    else:
                        all_data.append(line)

        with open(output_path, "w", encoding="utf-8") as out:
            for line in header_lines:
                out.write(line)
            for line in all_data:
                out.write(line)

        return True
    except Exception as e:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN MERGE] Error merge nav: {e}")
        return False


def process_brn_date(
    date_str:        str,
    last_signatures: Dict[str, Tuple],
    remote_rinex_dir: Path,
) -> Optional[Path]:
    """
    [v12] Proses satu tanggal untuk receiver BRN:
    1. Daftar semua file TAR di remote untuk date_str
    2. Cek apakah ada perubahan (signature baru)
    3. Extract setiap TAR yang belum di-extract
    4. Merge semua file obs secara kumulatif → satu file per hari
    5. Merge semua file nav (GPS dan GLONASS)
    6. Salin hasil merge ke remote RINEX dir BRN
    7. Catat dan cetak durasi merge+konversi

    Return: Path obs merge lokal yang berhasil dibuat, atau None.
    """
    sig_key = f"BRN:{date_str}"
    all_tars = _list_brn_tar_files(date_str)
    if not all_tars:
        return None

    current_sig = file_signature(all_tars)
    if current_sig == last_signatures.get(sig_key):
        return None  # tidak ada perubahan

    t_start = time.time()

    print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN] Update tanggal {date_str} "
          f"({len(all_tars)} file TAR)")

    local_day_dir = BRN_LOCAL_CACHE / date_str
    local_day_dir.mkdir(parents=True, exist_ok=True)

    # Extract semua TAR
    all_obs_files:  List[Path] = []
    all_nav_files:  List[Path] = []
    all_gnav_files: List[Path] = []

    for tar_remote, tar_fname, _ in all_tars:
        extracted = _extract_brn_tar(tar_remote, tar_fname, local_day_dir)
        for ef in extracted:
            ext = ef.suffix.lower()
            if len(ext) == 4 and ext[1:3].isdigit():
                if ext[3] == "d":
                    all_obs_files.append(ef)
                elif ext[3] == "n":
                    all_nav_files.append(ef)
                elif ext[3] == "g":
                    all_gnav_files.append(ef)

    if not all_obs_files:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN] Tidak ada file obs (.xxd) "
              f"ditemukan setelah extract untuk {date_str}")
        return None

    # Nama file output merge standar RINEX 2.11
    obs_name  = rinex_standard_name("BRN", date_str, "d")   # BRN0{DOY}0.{YY}d
    nav_name  = rinex_standard_name("BRN", date_str, "n")
    gnav_name = rinex_standard_name("BRN", date_str, "g")

    local_obs_merged  = local_day_dir / obs_name
    local_nav_merged  = local_day_dir / nav_name
    local_gnav_merged = local_day_dir / gnav_name

    # Merge obs
    ok_obs = _merge_brn_obs_files(all_obs_files, local_obs_merged)
    if not ok_obs:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN] Merge obs gagal untuk {date_str}")
        return None

    # Sort epoch interleaved secara streaming → file temp
    # Semaphore memastikan hanya satu proses sort berjalan sekaligus (cegah OOM)
    obs_path_for_rtklib = local_obs_merged   # default: pakai merge langsung
    temp_sorted_path    = BRN_SORTED_TEMP_DIR / f"{obs_name}_sorted{local_obs_merged.suffix}"

    with _BRN_SORT_SEMAPHORE:
        sorted_ok = _sort_brn_obs_streaming(local_obs_merged, temp_sorted_path)

    if sorted_ok:
        obs_path_for_rtklib = temp_sorted_path
        print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN] "
              f"Pakai file sorted temp: {temp_sorted_path.name}")
    else:
        # Sudah terurut atau sort gagal — pakai file merge langsung
        if temp_sorted_path.exists():
            temp_sorted_path.unlink()

    # Merge nav GPS
    ok_nav = _merge_brn_nav_files(all_nav_files, local_nav_merged) if all_nav_files else False

    # Merge nav GLONASS
    ok_gnav = _merge_brn_nav_files(all_gnav_files, local_gnav_merged) if all_gnav_files else False

    # Durasi
    dur = time.time() - t_start
    print(f"[{datetime.now().strftime('%H:%M:%S')}][BRN] Merge+konversi {date_str} selesai "
          f"dalam {dur:.1f}s — {len(all_obs_files)} file obs, "
          f"{len(all_nav_files)} nav GPS, {len(all_gnav_files)} nav GLONASS")

    # Salin ke remote (selalu pakai file merge permanen, bukan temp sorted)
    files_to_copy: List[Path] = [local_obs_merged]
    if ok_nav:
        files_to_copy.append(local_nav_merged)
    if ok_gnav:
        files_to_copy.append(local_gnav_merged)

    _copy_rinex_to_remote(remote_rinex_dir, files_to_copy)

    last_signatures[sig_key] = current_sig

    # Return tuple: (path untuk dikirim ke process_rover, path temp sorted atau None)
    # Caller bertanggung jawab menghapus temp_sorted setelah process_rover selesai.
    temp_to_cleanup = temp_sorted_path if sorted_ok else None
    return obs_path_for_rtklib, temp_to_cleanup


# ─────────────────────────────────────────────
# PROCESS ALL (per receiver UBX) — identik v11
# ─────────────────────────────────────────────

def process_all(
    rcv:             ReceiverConfig,
    last_signatures: Dict[str, Tuple],
) -> List[Path]:
    """
    [v11] Untuk receiver UBX (KPA, OMG). Identik dengan v11.
    [v12] BRN_TAR dilewati di sini; ditangani oleh process_brn_date().
    """
    if rcv.receiver_type == "BRN_TAR":
        return []   # BRN ditangani terpisah

    produced_obs: List[Path] = []
    out_dir = rcv.output_dir
    out_dir.mkdir(parents=True, exist_ok=True)

    ubx_list = list_ubx_files(rcv.receiver_dir)
    if not ubx_list:
        print(f"[{datetime.now().strftime('%H:%M:%S')}][CONVERT:{rcv.receiver_id}] "
              f"Tidak ada file UBX ditemukan di {rcv.receiver_dir}")
        return produced_obs

    grouped = group_ubx_by_date(ubx_list)

    for date_str, files in grouped.items():
        sig_key     = f"{rcv.receiver_id}:{date_str}"
        current_sig = file_signature(files)
        if current_sig == last_signatures.get(sig_key):
            continue

        t_start = time.time()
        print(f"[{datetime.now().strftime('%H:%M:%S')}][{rcv.receiver_id}] "
              f"Update UBX tanggal {date_str} ({len(files)} file)")

        first_fname = sorted(f for _, f, _ in files)[0]
        m = UBX_PATTERN.match(first_fname)
        prefix    = m.group(1).upper() if m else rcv.receiver_id
        base_name = f"{prefix}_{date_str}"

        local_ubx_dir = rcv.local_ubx_cache / date_str
        local_ubx_dir.mkdir(parents=True, exist_ok=True)
        local_files: List[Path] = []
        for src_path, fname, size in sorted(files, key=lambda x: x[1]):
            local_p    = local_ubx_dir / fname
            local_size = local_p.stat().st_size if local_p.exists() else -1
            if local_size != size:
                if local_p.exists():
                    local_p.unlink()
                if not _sudo_copy(src_path, local_p):
                    print(f"[{datetime.now().strftime('%H:%M:%S')}][CONVERT:{rcv.receiver_id}] "
                          f"Gagal copy {fname}")
                    continue
            local_files.append(local_p)

        if not local_files:
            print(f"[{datetime.now().strftime('%H:%M:%S')}][CONVERT:{rcv.receiver_id}] "
                  f"Gagal menyalin file untuk {date_str}")
            continue

        combined_path = local_ubx_dir / f"{base_name}_combined.ubx"
        combine_ubx(local_files, combined_path)

        res = convert_to_rinex(rcv.ubx_cfg, combined_path, base_name, out_dir,
                               receiver_id=rcv.receiver_id, date_str=date_str)
        if res:
            obs_path, nav_path, gnav_path = res
            produced_obs.append(obs_path)

            # [v12] Durasi merge+konversi
            dur = time.time() - t_start
            print(f"[{datetime.now().strftime('%H:%M:%S')}][CONVERT:{rcv.receiver_id}] "
                  f"Berhasil: {obs_path.name} — merge+konversi {dur:.1f}s")

            rinex_outputs = [obs_path, nav_path]
            if gnav_path:
                rinex_outputs.append(gnav_path)
            for ext in (".hnav", ".qnav", ".lnav", ".cnav", ".inav", ".sbs"):
                extra = out_dir / f"{base_name}{ext}"
                if extra.exists():
                    rinex_outputs.append(extra)
            _copy_rinex_to_remote(rcv.remote_rinex_dir, rinex_outputs)

        last_signatures[sig_key] = current_sig

    return produced_obs


# ─────────────────────────────────────────────
# PROCESS ALL RECEIVERS (v12: termasuk BRN)
# ─────────────────────────────────────────────

def process_all_receivers(
    receivers:       List[ReceiverConfig],
    last_signatures: Dict[str, Tuple],
    brn_temp_map:    Optional[Dict[Path, Path]] = None,
) -> Dict[str, List[Path]]:
    """
    [v12] Jalankan process_all (UBX) untuk KPA/OMG dan
    process_brn_date untuk semua tanggal yang tersedia di BRN.
    Return: {receiver_id: [obs_paths]}
    Catatan: untuk BRN, obs_path mungkin berupa file temp sorted.
    Mapping path temp → cleanup disimpan di brn_temp_map yang
    diteruskan ke caller via parameter opsional.
    """
    result: Dict[str, List[Path]] = {}

    for rcv in receivers:
        if rcv.receiver_type == "BRN_TAR":
            # Scan semua tanggal BRN
            brn_dates = _find_all_brn_dates()
            brn_obs_list: List[Path] = []
            for date_str in sorted(brn_dates.keys()):
                ret = process_brn_date(date_str, last_signatures, rcv.remote_rinex_dir)
                if ret is None:
                    continue
                obs_path, temp_path = ret
                brn_obs_list.append(obs_path)
                # Catat path temp ke brn_temp_map jika disediakan caller
                if brn_temp_map is not None and temp_path is not None:
                    brn_temp_map[obs_path] = temp_path
            if brn_obs_list:
                result["BRN"] = brn_obs_list
        else:
            obs_list = process_all(rcv, last_signatures)
            if obs_list:
                result[rcv.receiver_id] = obs_list

    return result


# ─────────────────────────────────────────────
# WATCHER
# ─────────────────────────────────────────────

class UBXRemoteWatcher:
    """
    [v12] Polling watcher — cek KPA, OMG setiap interval detik.
    BRN ditangani oleh BRNTarWatcher terpisah (atau bersama via process_all_receivers).
    """

    def __init__(
        self,
        receivers:       List[ReceiverConfig],
        last_signatures: Dict,
        interval:        float = 30.0,
        on_converted:    Optional[Callable[[str, List[Path]], None]] = None,
    ):
        self.receivers       = receivers
        self.last_signatures = last_signatures
        self.interval        = interval
        self.on_converted    = on_converted
        self._stop_event     = threading.Event()
        self._thread         = threading.Thread(target=self._run, daemon=True)

    def start(self):
        ids = ", ".join(r.receiver_id for r in self.receivers)
        self._thread.start()
        print(f"[{datetime.now().strftime('%H:%M:%S')}][WATCHER] UBX+BRN watcher aktif "
              f"— receiver: [{ids}] — interval {self.interval}s")

    def stop(self):
        self._stop_event.set()

    def _run(self):
        while not self._stop_event.is_set():
            try:
                brn_temp_map: Dict[Path, Path] = {}
                new_by_rcv = process_all_receivers(
                    self.receivers, self.last_signatures, brn_temp_map
                )
                if self.on_converted:
                    for rcv_id, obs_list in new_by_rcv.items():
                        # Untuk BRN, sertakan brn_temp_map agar callback
                        # dapat menghapus file temp setelah process_rover selesai
                        self.on_converted(rcv_id, obs_list, brn_temp_map)
            except Exception as e:
                print(f"[{datetime.now().strftime('%H:%M:%S')}][WATCHER] Error: {e}")
            self._stop_event.wait(self.interval)