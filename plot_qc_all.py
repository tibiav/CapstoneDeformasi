#!/usr/bin/env python3
# ============================================================
# QC PROCESSOR 
# Platform  : Linux
# Receiver  : KPA, OMG, dan BRN
#
# Input     :
#   /home/deformasi/output/file rinex receiver/KPA/
#   /home/deformasi/output/file rinex receiver/OMG/
#   /home/deformasi/output/file rinex receiver/BRN/
#
# TEQC out  :
#   /home/capstonedeformasi/Documents/Capstone/quality_control/hasil_teqc/KPA/
#   /home/capstonedeformasi/Documents/Capstone/quality_control/hasil_teqc/OMG/
#   /home/capstonedeformasi/Documents/Capstone/quality_control/hasil_teqc/BRN/
#
# Plot out  :
#   /home/deformasi/output/grafik qc/{KPA|OMG|BRN}/{Sky Plot|Satellite Signal Visibility|DOP|SNR}/
#
# Log out   :
#   /home/deformasi/output/grafik qc/log_grafik qc/log_grafik_qc.json
#   /home/deformasi/output/grafik qc/log_grafik qc/log_grafik_qc.xlsx
#
# File fmt  : XXX_YYYYMMDD.obs / XXX_YYYYMMDD.nav  (KPA, OMG)
#             BRN0{DOY}0.{YY}d / BRN0{DOY}0.{YY}n  (BRN)
#
# Mode BRN  : teqc COMPACT3 langsung (tanpa georinex) karena file terlalu besar
# Fallback  : KPA/OMG fallback ke mode BRN jika georinex gagal (duplicate times dll)
# ============================================================

import os
import glob
import subprocess
import sys
import shutil
import re
import threading
import time
import gc
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.gridspec as gridspec
import matplotlib.dates as mdates
from matplotlib.ticker import MaxNLocator
from matplotlib.patches import FancyArrowPatch
from datetime import datetime, timedelta

import georinex as gr
import warnings
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

warnings.filterwarnings("ignore")

# ============================================================
# 1. KONFIGURASI PATH
# ============================================================

# Daftar tipe receiver yang diproses
RECEIVERS = ["KPA", "OMG", "BRN"]

# Base direktori
BASE_INPUT_DIR = "/home/deformasi/output/file rinex receiver"
BASE_TEQC_DIR  = "/home/capstonedeformasi/Documents/Capstone/quality_control/hasil_teqc"
BASE_PLOT_DIR  = "/home/deformasi/output/grafik qc"

# Sub-folder plot per receiver (dibuat dinamis saat setup)
PLOT_SUBDIRS = ["SNR", "DOP", "Sky Plot", "Satellite Signal Visibility"]

DEBOUNCE_DELAY = 5  # detik

# Cari teqc di PATH sistem
TEQC_PATH = shutil.which("teqc") or os.path.join(BASE_INPUT_DIR, "teqc")

# Path binary crx2rnx untuk decompress CRINEX (Hatanaka) file BRN
CRX2RNX_PATH = "/home/capstonedeformasi/Documents/Setup/venv/bin/crx2rnx"

# Direktori temp untuk hasil decompress CRINEX BRN
BRN_TEMP_DIR = "/tmp/brn_qc_decomp"

# Cooldown per receiver setelah QC selesai (detik) — mencegah trigger terlalu sering
QC_COOLDOWN_SECONDS = 3600  # 1 jam

# Log direktori
LOG_DIR  = "/home/deformasi/output/grafik qc/log_grafik qc"
LOG_JSON = os.path.join(LOG_DIR, "log_grafik_qc.json")
LOG_XLSX = os.path.join(LOG_DIR, "log_grafik_qc.xlsx")

# BRN COMPACT3 parser — sampling interval
BRN_SAMPLE_INTERVAL = 30   # detik untuk SNR/DOP/visibility
BRN_SAMPLE_SKY      = 1    # detik untuk sky plot (streaming per satelit)

# Warna per konstellasi (GNSS system)
GNSS_COLORS = {
    "G": "#e67e22",   # GPS     - oranye (seperti RTKLIB)
    "R": "#8B0000",   # GLONASS - merah gelap (dark red)
    "E": "#3498db",   # Galileo - biru
    "C": "#2ecc71",   # BeiDou  - hijau
    "J": "#9b59b6",   # QZSS    - ungu
    "S": "#1abc9c",   # SBAS    - teal
}

GNSS_NAMES = {
    "G": "GPS", "R": "GLONASS", "E": "Galileo",
    "C": "BeiDou", "J": "QZSS", "S": "SBAS"
}

COLOR_GRID = "#cccccc"

# Ambang batas SNR untuk pewarnaan
SNR_THRESHOLDS = [45, 40, 35, 30, 25]
SNR_COLORS     = ['#27ae60', '#f1c40f', '#e67e22', '#3498db', '#9b59b6', '#e74c3c']
#                  >=45       >=40       >=35       >=30       >=25       <25


# ============================================================
# 2. HELPER – PATH PER RECEIVER
# ============================================================
def get_receiver_paths(receiver):
    """
    Kembalikan dict berisi semua path yang relevan untuk receiver tertentu.
    receiver : str, mis. 'KPA' atau 'OMG'
    """
    input_dir = os.path.join(BASE_INPUT_DIR, receiver)
    teqc_dir  = os.path.join(BASE_TEQC_DIR,  receiver)
    plot_dir  = os.path.join(BASE_PLOT_DIR,   receiver)
    return {
        "input_dir": input_dir,
        "teqc_dir":  teqc_dir,
        "plot_dir":  plot_dir,
        "sky_dir":   os.path.join(plot_dir, "Sky Plot"),
        "vis_dir":   os.path.join(plot_dir, "Satellite Signal Visibility"),
        "dop_dir":   os.path.join(plot_dir, "DOP"),
        "snr_dir":   os.path.join(plot_dir, "SNR"),
    }


# ============================================================
# 3. SETUP DIREKTORI
# ============================================================
def setup_directories():
    all_ok = True
    for receiver in RECEIVERS:
        paths = get_receiver_paths(receiver)
        for key, d in paths.items():
            os.makedirs(d, exist_ok=True)
        if not os.path.isdir(paths["input_dir"]):
            print(f"[WARN] Folder input {receiver} tidak ditemukan: {paths['input_dir']}")
            all_ok = False
        else:
            print(f"[INFO] [{receiver}] Input  : {paths['input_dir']}")
            print(f"[INFO] [{receiver}] TEQC   : {paths['teqc_dir']}")
            print(f"[INFO] [{receiver}] SNR    : {paths['snr_dir']}")
            print(f"[INFO] [{receiver}] DOP    : {paths['dop_dir']}")
            print(f"[INFO] [{receiver}] Sky    : {paths['sky_dir']}")
            print(f"[INFO] [{receiver}] Vis    : {paths['vis_dir']}")

    # Buat folder log
    os.makedirs(LOG_DIR, exist_ok=True)
    print(f"[INFO] Log dir : {LOG_DIR}")

    if not all_ok:
        print("[WARN] Beberapa folder input tidak ditemukan, receiver tersebut akan dilewati.")


# ============================================================
# 3b. DECOMPRESS CRINEX (HATANAKA) UNTUK BRN
# ============================================================
def _decompress_crinex(src_path):
    """
    Decompress satu file CRINEX (.xxd) ke RINEX biasa menggunakan crx2rnx.
    Hasil disimpan di BRN_TEMP_DIR dengan ekstensi .xxo (mengganti d → o).
    Return: path file hasil decompress, atau None jika gagal.
    File temp akan dihapus oleh pemanggil setelah selesai dipakai.
    """
    os.makedirs(BRN_TEMP_DIR, exist_ok=True)

    fname    = os.path.basename(src_path)
    # Ganti karakter terakhir ekstensi dari 'd' ke 'o' (mis. .26d → .26o)
    ext      = os.path.splitext(fname)[1]   # misal ".26d"
    if ext and ext[-1].lower() == 'd':
        out_ext  = ext[:-1] + 'o'
    else:
        out_ext  = ext + '_decompressed'
    out_name = os.path.splitext(fname)[0] + out_ext
    out_path = os.path.join(BRN_TEMP_DIR, out_name)

    # Jika sudah ada dari run sebelumnya dan ukuran > 0, pakai langsung
    if os.path.exists(out_path) and os.path.getsize(out_path) > 0:
        return out_path

    try:
        result = subprocess.run(
            [CRX2RNX_PATH, src_path, "-"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if result.returncode != 0 or not result.stdout:
            err = result.stderr.decode(errors='ignore').strip()
            print(f"  [CRX2RNX] Gagal decompress {fname}: {err[:200]}")
            return None
        with open(out_path, 'wb') as f:
            f.write(result.stdout)
        return out_path
    except Exception as e:
        print(f"  [CRX2RNX] Exception decompress {fname}: {e}")
        return None


def _cleanup_crinex_temp(path):
    """Hapus file hasil decompress sementara."""
    if path and os.path.exists(path):
        try:
            os.remove(path)
        except Exception:
            pass


# ============================================================
# BRN: SORT EPOCH, FILTER GNAV, COMPACT3 PARSER, SKY STREAMING
# ============================================================

_EPOCH_HDR_RE = re.compile(
    r'^ {1,2}(\d{2}) {1,2}(\d{1,2}) {1,2}(\d{1,2}) {1,2}(\d{1,2}) {1,2}(\d{1,2})'
    r' {1,2}(\d{1,2}\.\d+) {1,2}(\d) {1,2}(\d{1,2})'
)


def _sort_rinex_obs_epochs(rinex_path):
    """
    Sort epoch RINEX 2.11 obs secara kronologis in-place.
    Diperlukan untuk file BRN CRINEX interleaved (dua sesi data bergantian).
    Untuk fallback KPA/OMG, file temp terpisah dibuat (lihat _make_sorted_copy).
    Return first_dt (datetime epoch pertama) jika berhasil, None jika gagal.
    """
    try:
        with open(rinex_path, 'r', errors='ignore') as f:
            lines = f.readlines()
    except Exception as e:
        print(f"  [SORT] Gagal baca: {e}")
        return None

    header_lines, data_start = [], 0
    for i, line in enumerate(lines):
        header_lines.append(line)
        if 'END OF HEADER' in line:
            data_start = i + 1
            break
    if data_start == 0:
        return None

    data_lines = lines[data_start:]
    epochs     = []
    cur_epoch_lines = []
    cur_dt     = None
    lines_needed = 0

    i = 0
    while i < len(data_lines):
        line = data_lines[i]
        m    = _EPOCH_HDR_RE.match(line)
        if m and lines_needed == 0:
            if cur_epoch_lines and cur_dt is not None:
                epochs.append((cur_dt, cur_epoch_lines))
            yy = int(m.group(1))
            year = 2000 + yy if yy < 80 else 1900 + yy
            try:
                cur_dt = datetime(year, int(m.group(2)), int(m.group(3)),
                                  int(m.group(4)), int(m.group(5)),
                                  int(float(m.group(6))),
                                  int((float(m.group(6)) % 1) * 1e6))
            except Exception:
                cur_dt = None
            cur_nsv         = int(m.group(8))
            cur_epoch_lines = [line]
            extra_hdr       = (cur_nsv - 1) // 12
            lines_needed    = cur_nsv + extra_hdr
        else:
            cur_epoch_lines.append(line)
            lines_needed = max(0, lines_needed - 1)
        i += 1

    if cur_epoch_lines and cur_dt is not None:
        epochs.append((cur_dt, cur_epoch_lines))

    if not epochs:
        return None

    times    = [e[0] for e in epochs]
    first_dt = min(times)   # epoch pertama sebenarnya (kronologis)

    if times == sorted(times):
        return first_dt   # sudah terurut, tidak perlu tulis ulang

    print(f"  [SORT] {len(epochs)} epoch tidak terurut, sorting ...")
    epochs.sort(key=lambda x: x[0])
    last_dt = epochs[-1][0]

    # Update TIME OF FIRST OBS dan TIME OF LAST OBS di header
    for hi, hl in enumerate(header_lines):
        if 'TIME OF FIRST OBS' in hl:
            header_lines[hi] = (
                f"{first_dt.year:6d}{first_dt.month:6d}{first_dt.day:6d}"
                f"{first_dt.hour:6d}{first_dt.minute:6d}"
                f"{first_dt.second + first_dt.microsecond/1e6:13.7f}"
                f"     GPS         TIME OF FIRST OBS\n"
            )
        elif 'TIME OF LAST OBS' in hl:
            header_lines[hi] = (
                f"{last_dt.year:6d}{last_dt.month:6d}{last_dt.day:6d}"
                f"{last_dt.hour:6d}{last_dt.minute:6d}"
                f"{last_dt.second + last_dt.microsecond/1e6:13.7f}"
                f"     GPS         TIME OF LAST OBS\n"
            )

    try:
        with open(rinex_path, 'w', errors='ignore') as f:
            f.writelines(header_lines)
            for _, ep_lines in epochs:
                f.writelines(ep_lines)
        print(f"  [SORT] Selesai → {os.path.basename(rinex_path)}")
        print(f"  [SORT] Header diupdate: FIRST={first_dt.strftime('%Y-%m-%d %H:%M:%S')} "
              f"LAST={last_dt.strftime('%Y-%m-%d %H:%M:%S')}")
        return first_dt
    except Exception as e:
        print(f"  [SORT] Gagal tulis: {e}")
        return None


def _make_sorted_copy(obs_path):
    """
    Buat salinan file obs yang epoch-nya sudah di-sort, di /tmp.
    Dipakai untuk fallback KPA/OMG agar file asli tidak dimodifikasi.
    Return: path file temp, atau None jika gagal.
    """
    tmp_path = os.path.join(BRN_TEMP_DIR, "sorted_" + os.path.basename(obs_path))
    os.makedirs(BRN_TEMP_DIR, exist_ok=True)
    try:
        shutil.copy2(obs_path, tmp_path)
    except Exception as e:
        print(f"  [SORT] Gagal copy: {e}")
        return None
    _sort_rinex_obs_epochs(tmp_path)
    return tmp_path


def _fix_compact3_start_time(ele_path, azi_path, sn1_path, first_dt):
    """
    Post-process file COMPACT3 teqc (.ele, .azi, .sn1) untuk BRN:
    teqc menulis GPS_START_TIME dari epoch pertama yang ia baca (bisa salah
    jika file interleaved), sehingga data sebelum waktu itu tidak tergambar.
    Fungsi ini menggeser semua offset agar GPS_START_TIME = first_dt.
    """
    _GPS_START_RE = re.compile(
        r'^GPS_START_TIME\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+([\d.]+)'
    )

    def _fix_one(filepath):
        if not filepath or not os.path.exists(filepath):
            return
        try:
            with open(filepath, 'r', errors='ignore') as f:
                lines = f.readlines()
        except Exception as e:
            print(f"  [FIX GPS_START] Gagal baca {os.path.basename(filepath)}: {e}")
            return

        # Cari GPS_START_TIME dan hitung selisih dengan first_dt
        gst_dt   = None
        gst_idx  = None
        for i, line in enumerate(lines):
            m = _GPS_START_RE.match(line)
            if m:
                try:
                    gst_dt = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)),
                                      int(m.group(4)), int(m.group(5)),
                                      int(float(m.group(6))),
                                      int((float(m.group(6)) % 1) * 1e6))
                    gst_idx = i
                except Exception:
                    pass
                break

        if gst_dt is None:
            print(f"  [FIX GPS_START] GPS_START_TIME tidak ditemukan di "
                  f"{os.path.basename(filepath)}, dilewati.")
            return

        shift = (gst_dt - first_dt).total_seconds()
        if abs(shift) < 1:
            return  # sudah benar, tidak perlu apa-apa

        print(f"  [FIX GPS_START] {os.path.basename(filepath)}: "
              f"GPS_START_TIME {gst_dt} → {first_dt} (shift +{shift:.1f} det)")

        # Update baris GPS_START_TIME
        lines[gst_idx] = (
            f"GPS_START_TIME {first_dt.year}  {first_dt.month}  {first_dt.day} "
            f"{first_dt.hour:02d} {first_dt.minute:02d} "
            f"{first_dt.second + first_dt.microsecond/1e6:.4f}\n"
        )

        # Geser semua nilai offset (baris yang diawali angka dan diikuti integer flag)
        _OFFSET_RE = re.compile(r'^(\s*)([\d.]+)(\s+(-?\d+).*)$')
        for i, line in enumerate(lines):
            if i == gst_idx:
                continue
            mo = _OFFSET_RE.match(line)
            if mo:
                try:
                    old_off = float(mo.group(2))
                    new_off = old_off + shift
                    lines[i] = f"{mo.group(1)}{new_off:.4f}{mo.group(3)}\n"
                except Exception:
                    pass

        try:
            with open(filepath, 'w', errors='ignore') as f:
                f.writelines(lines)
        except Exception as e:
            print(f"  [FIX GPS_START] Gagal tulis {os.path.basename(filepath)}: {e}")

    for fp in [ele_path, azi_path, sn1_path]:
        _fix_one(fp)


def _filter_gnav_invalid_slots(gnav_path, max_slot=24):
    """Hapus record GLONASS nav dengan slot > max_slot (teqc hanya terima 1-24)."""
    if not gnav_path or not os.path.exists(gnav_path):
        return
    try:
        with open(gnav_path, 'r', errors='ignore') as f:
            lines = f.readlines()
    except Exception:
        return

    header_lines, data_start = [], 0
    for i, line in enumerate(lines):
        header_lines.append(line)
        if 'END OF HEADER' in line:
            data_start = i + 1
            break

    data_lines = lines[data_start:]
    filtered, removed = [], 0
    i = 0
    while i < len(data_lines):
        line = data_lines[i]
        try:
            slot = int(line[:2].strip())
        except ValueError:
            filtered.append(line)
            i += 1
            continue
        record = [data_lines[j] for j in range(i, min(i + 4, len(data_lines)))]
        if 1 <= slot <= max_slot:
            filtered.extend(record)
        else:
            removed += 1
        i += 4

    if removed > 0:
        print(f"  [FILTER GNAV] Hapus {removed} record slot invalid dari "
              f"{os.path.basename(gnav_path)}")
        try:
            with open(gnav_path, 'w', errors='ignore') as f:
                f.writelines(header_lines)
                f.writelines(filtered)
        except Exception as e:
            print(f"  [FILTER GNAV] Gagal tulis: {e}")


def _parse_compact3_file(filepath, sample_interval=30):
    """
    Parse file teqc format COMPACT3 (.ele, .azi, .sn1).
    Sampling setiap sample_interval detik untuk hemat RAM.
    Return: (df, start_time, list_sats) atau (None, None, [])
    """
    if not filepath or not os.path.exists(filepath) or os.path.getsize(filepath) == 0:
        return None, None, []
    try:
        with open(filepath, 'r', errors='ignore') as fh:
            lines = fh.readlines()
    except Exception:
        return None, None, []

    start = datetime(2000, 1, 1)
    for L in lines:
        if 'GPS_START_TIME' in L:
            p = L.split()
            try:
                start = datetime(int(p[1]), int(p[2]), int(p[3]),
                                 int(p[4]), int(p[5]), int(float(p[6])))
            except Exception:
                pass
            break

    data, cur_sats, last_sampled = {}, [], -sample_interval
    i = 0
    n = len(lines)
    while i < n:
        stripped = lines[i].lstrip().rstrip()
        if not stripped or stripped[0].isalpha() or stripped[0] in ('#', '!', '%'):
            i += 1
            continue
        parts = stripped.split()
        if len(parts) < 2:
            i += 1
            continue
        try:
            offset    = float(parts[0])
            n_or_flag = int(parts[1])
        except ValueError:
            i += 1
            continue
        if n_or_flag >= 0:
            cur_sats = parts[2:2 + n_or_flag]
        i += 1
        if i >= n:
            break
        val_parts = lines[i].split()
        i += 1
        if (offset - last_sampled) < sample_interval:
            continue
        last_sampled = offset
        if not cur_sats or not val_parts:
            continue
        for k, sv in enumerate(cur_sats):
            if k >= len(val_parts):
                break
            try:
                val = float(val_parts[k])
            except ValueError:
                continue
            if sv not in data:
                data[sv] = {}
            data[sv][offset] = val

    if not data:
        return None, None, []

    all_offsets = sorted(set(off for sv_d in data.values() for off in sv_d))

    def _sat_sort_key(s):
        order = {'G': 0, 'R': 1, 'E': 2, 'C': 3, 'J': 4, 'S': 5}
        try:   num = int(s[1:])
        except: num = 999
        return (order.get(s[0], 9), num)

    sats  = sorted(data.keys(), key=_sat_sort_key)
    index = [start + timedelta(seconds=off) for off in all_offsets]
    df_dict = {sv: [data[sv].get(off, np.nan) for off in all_offsets] for sv in sats}
    df = pd.DataFrame(df_dict, index=index)
    df = df[~df.index.duplicated(keep='first')]
    all_sats = sorted(df.columns.tolist(), key=_sat_sort_key)
    return df, start, all_sats


def _parse_compact3_one_sat(filepath, sat_name, sample_interval=1):
    """Parse satu satelit dari COMPACT3 — hemat RAM untuk sky plot streaming."""
    if not filepath or not os.path.exists(filepath):
        return None, None
    start = datetime(2000, 1, 1)
    try:
        with open(filepath, 'r', errors='ignore') as fh:
            lines = fh.readlines()
    except Exception:
        return None, None
    for L in lines:
        if 'GPS_START_TIME' in L:
            p = L.split()
            try:
                start = datetime(int(p[1]), int(p[2]), int(p[3]),
                                 int(p[4]), int(p[5]), int(float(p[6])))
            except Exception:
                pass
            break
    start_ts, cur_sats, last_sampled = start.timestamp(), [], -sample_interval
    t_list, v_list = [], []
    i = 0
    n = len(lines)
    while i < n:
        stripped = lines[i].lstrip().rstrip()
        i += 1
        if not stripped or stripped[0].isalpha() or stripped[0] in ('#', '!', '%'):
            continue
        parts = stripped.split()
        if len(parts) < 2:
            continue
        try:
            offset    = float(parts[0])
            n_or_flag = int(parts[1])
        except ValueError:
            continue
        if n_or_flag >= 0:
            cur_sats = parts[2:2 + n_or_flag]
        if i >= n:
            break
        val_parts = lines[i].split()
        i += 1
        if (offset - last_sampled) < sample_interval:
            continue
        if sat_name not in cur_sats:
            continue
        k = cur_sats.index(sat_name)
        if k >= len(val_parts):
            continue
        try:
            val = float(val_parts[k])
        except ValueError:
            continue
        last_sampled = offset
        t_list.append(start_ts + offset)
        v_list.append(val)
    if not t_list:
        return None, None
    return np.array(t_list), np.array(v_list)


def _get_all_sats_compact3(filepath):
    """Ambil daftar semua satelit dari COMPACT3 tanpa load data."""
    if not filepath or not os.path.exists(filepath):
        return []
    sats = set()
    try:
        with open(filepath, 'r', errors='ignore') as fh:
            for line in fh:
                stripped = line.lstrip().rstrip()
                if not stripped or stripped[0].isalpha() or stripped[0] in ('#', '!', '%'):
                    continue
                parts = stripped.split()
                if len(parts) >= 3:
                    try:
                        n_or_flag = int(parts[1])
                        if n_or_flag > 0:
                            sats.update(parts[2:2 + n_or_flag])
                    except ValueError:
                        pass
    except Exception:
        pass

    def _sk(s):
        order = {'G': 0, 'R': 1, 'E': 2, 'C': 3, 'J': 4, 'S': 5}
        try:   num = int(s[1:])
        except: num = 999
        return (order.get(s[0], 9), num)

    return sorted(sats, key=_sk)


def _compute_dop_compact3(ele_path, azi_path, el_mask=10.0):
    """
    Hitung DOP streaming dari file .ele dan .azi COMPACT3 — GPS only untuk
    konsistensi dengan RTKLIB. Epoch per epoch, tidak load seluruh file ke memori.
    Return: (times, gdop, pdop, hdop, vdop, nsat) numpy arrays.
    """
    if not ele_path or not azi_path:
        return (np.array([]),) * 6
    if not os.path.exists(ele_path) or not os.path.exists(azi_path):
        return (np.array([]),) * 6

    def _read_compact3_dict(filepath):
        with open(filepath, 'r', errors='ignore') as fh:
            lines = fh.readlines()
        start = datetime(2000, 1, 1)
        for L in lines:
            if 'GPS_START_TIME' in L:
                p = L.split()
                try:
                    start = datetime(int(p[1]), int(p[2]), int(p[3]),
                                     int(p[4]), int(p[5]), int(float(p[6])))
                except Exception:
                    pass
                break
        epochs, cur_sats = {}, []
        i, n = 0, len(lines)
        while i < n:
            stripped = lines[i].lstrip().rstrip()
            i += 1
            if not stripped or stripped[0].isalpha() or stripped[0] in ('#', '!', '%'):
                continue
            parts = stripped.split()
            if len(parts) < 2:
                continue
            try:
                offset    = float(parts[0])
                n_or_flag = int(parts[1])
            except ValueError:
                continue
            if n_or_flag >= 0:
                cur_sats = parts[2:2 + n_or_flag]
            if i >= n:
                break
            val_parts = lines[i].split()
            i += 1
            if not cur_sats or not val_parts:
                continue
            sv_vals = {}
            for k, sv in enumerate(cur_sats):
                if k >= len(val_parts):
                    break
                try:
                    sv_vals[sv] = float(val_parts[k])
                except ValueError:
                    pass
            if sv_vals:
                if offset not in epochs:
                    epochs[offset] = {}
                epochs[offset].update(sv_vals)
        del lines
        return start, epochs

    start_e, ep_e = _read_compact3_dict(ele_path)
    start_a, ep_a = _read_compact3_dict(azi_path)
    common = sorted(set(ep_e.keys()) & set(ep_a.keys()))
    if not common:
        return (np.array([]),) * 6

    el_mask_r = np.radians(el_mask)
    t_list, gdop_l, pdop_l, hdop_l, vdop_l, nsat_l = [], [], [], [], [], []

    for off in common:
        rows = []
        for sv, el_deg in ep_e[off].items():
            if sv[0] != 'G':   # GPS only
                continue
            if sv not in ep_a[off]:
                continue
            az_deg = ep_a[off][sv]
            if np.isnan(el_deg) or np.isnan(az_deg):
                continue
            el_r = np.radians(el_deg)
            if el_r < el_mask_r:
                continue
            az_r = np.radians(az_deg)
            rows.append([np.cos(el_r)*np.sin(az_r), np.cos(el_r)*np.cos(az_r),
                         np.sin(el_r), 1.0])
        nsat_l.append(len(rows))
        if len(rows) >= 4:
            H = np.array(rows)
            try:
                Q = np.linalg.inv(H.T @ H)
                qe,qn,qu,qt = Q[0,0],Q[1,1],Q[2,2],Q[3,3]
                gdop_l.append(np.sqrt(max(qe+qn+qu+qt, 0)))
                pdop_l.append(np.sqrt(max(qe+qn+qu, 0)))
                hdop_l.append(np.sqrt(max(qe+qn, 0)))
                vdop_l.append(np.sqrt(max(qu, 0)))
            except np.linalg.LinAlgError:
                gdop_l.append(np.nan); pdop_l.append(np.nan)
                hdop_l.append(np.nan); vdop_l.append(np.nan)
        else:
            gdop_l.append(np.nan); pdop_l.append(np.nan)
            hdop_l.append(np.nan); vdop_l.append(np.nan)
        t_list.append(start_e + timedelta(seconds=off))

    del ep_e, ep_a
    return (np.array(t_list, dtype=object),
            np.array(gdop_l), np.array(pdop_l),
            np.array(hdop_l), np.array(vdop_l),
            np.array(nsat_l))


def _run_teqc_brn(base_key, obs_local, nav_local, gnav_local, work_dir,
                  first_dt=None):
    """Jalankan teqc +qc +plot untuk BRN di work_dir.
    first_dt: datetime epoch pertama hasil sort — dipakai sebagai -st agar
    teqc memproses data dari awal hari, bukan dari epoch pertama yang ia baca.
    """
    cmd = [TEQC_PATH, "+qc", "+plot", "-O.rt", "UBLOX"]
    if first_dt is not None:
        # Format -st teqc: YYMMDDhhmmss.ss
        st_str = first_dt.strftime('%y%m%d%H%M%S') + '.00'
        cmd += ["-st", st_str]
    if gnav_local:
        cmd += ["-nav", gnav_local]
    if nav_local:
        cmd += [nav_local]
    cmd += [obs_local]
    result = subprocess.run(cmd, capture_output=True, cwd=work_dir)
    if result.returncode != 0:
        err = result.stderr.decode(errors='ignore').strip()
        print(f"  [TEQC BRN] GAGAL (rc={result.returncode}): {err[:300]}")
        return False
    outputs = os.listdir(work_dir)
    print(f"  [TEQC BRN] Output ({len(outputs)} file): "
          f"{', '.join(sorted(outputs)[:8])}{'...' if len(outputs)>8 else ''}")
    return True


def _find_teqc_output(work_dir, obs_local):
    """Cari file .ele/.azi/.sn1 output teqc di work_dir."""
    stem_full = os.path.splitext(os.path.basename(obs_local))[0]  # mis BRN01560.26
    candidates = [stem_full, stem_full.rsplit('.', 1)[0]]          # mis BRN01560

    def _find(exts):
        for stem in candidates:
            for ext in exts:
                p = os.path.join(work_dir, stem + ext)
                if os.path.exists(p) and os.path.getsize(p) > 0:
                    return p
        return None

    return _find(['.ele']), _find(['.azi']), _find(['.sn1'])


def _cleanup_teqc_cache(work_dir):
    """Hapus semua file non-essensial di work_dir setelah plot berhasil."""
    if not work_dir or not os.path.exists(work_dir):
        return
    # Pertahankan: .ele, .azi, .sn1, .26S (summary) — hapus sisanya
    keep_exts = {'.ele', '.azi', '.sn1', '.sn2', '.26S'}
    removed = 0
    for fname in os.listdir(work_dir):
        ext = os.path.splitext(fname)[1]
        fpath = os.path.join(work_dir, fname)
        if ext not in keep_exts and os.path.isfile(fpath):
            try:
                os.remove(fpath)
                removed += 1
            except Exception:
                pass
    if removed:
        print(f"  [CLEAN] Cache teqc dibersihkan: {removed} file dihapus dari {work_dir}")


# ============================================================
# PLOT FUNCTIONS BRN (mode COMPACT3, tanpa georinex)
# Dipakai untuk BRN dan sebagai fallback KPA/OMG
# ============================================================

def _plot_sky_compact3(base_key, ele_path, azi_path, sats, sky_dir):
    """Sky plot streaming per satelit dari file COMPACT3 — hemat RAM."""
    import matplotlib.patches as mpatches
    if not ele_path or not azi_path:
        print(f"  [PLOT] Sky Plot: tidak ada file .ele/.azi, dilewati.")
        return False
    if not sats:
        sats = _get_all_sats_compact3(ele_path)
    if not sats:
        print(f"  [PLOT] Sky Plot: tidak ada satelit, dilewati.")
        return False

    station, date_fmt = parse_key_info(base_key)
    GAP_THRESHOLD = 120

    fig = plt.figure(figsize=(9, 10), dpi=120)
    fig.patch.set_facecolor('white')
    ax  = fig.add_subplot(111, projection='polar')
    ax.set_theta_zero_location('N')
    ax.set_theta_direction(-1)
    ax.set_rlim(0, 90)
    ax.set_yticks([0, 15, 30, 45, 60, 75, 90])
    ax.set_yticklabels(['', '75°', '60°', '45°', '30°', '15°', '0°'],
                       fontsize=7, color='#555555')
    ax.set_xticks(np.radians([0, 45, 90, 135, 180, 225, 270, 315]))
    ax.set_xticklabels(['N', 'NE', 'E', 'SE', 'S', 'SW', 'W', 'NW'],
                       fontsize=8, color='#333333')
    ax.set_facecolor('white')
    ax.grid(color=COLOR_GRID, linestyle='--', linewidth=0.6, alpha=0.8)

    legend_entries, placed_labels = {}, []
    LABEL_MIN_DIST = 0.12

    for sat in sats:
        color = GNSS_COLORS.get(sat[0], '#888888')
        t_sec, ele_vals = _parse_compact3_one_sat(ele_path, sat, BRN_SAMPLE_SKY)
        _,     azi_vals = _parse_compact3_one_sat(azi_path, sat, BRN_SAMPLE_SKY)
        if t_sec is None or azi_vals is None or len(t_sec) == 0:
            continue
        min_len  = min(len(t_sec), len(azi_vals), len(ele_vals))
        t_sec    = t_sec[:min_len]
        ele_vals = ele_vals[:min_len]
        azi_vals = azi_vals[:min_len]
        r_vals   = 90.0 - ele_vals
        az_rads  = np.radians(azi_vals)
        gaps = np.where(np.diff(t_sec) > GAP_THRESHOLD)[0] if len(t_sec) >= 2 \
               else np.array([], dtype=int)
        segs = np.split(np.arange(len(t_sec)), gaps + 1)
        line = None
        for seg in segs:
            if len(seg) == 0:
                continue
            if len(seg) == 1:
                line, = ax.plot(az_rads[seg], r_vals[seg], marker='.', markersize=2,
                                color=color, alpha=0.8, linestyle='none', zorder=3)
            else:
                line, = ax.plot(az_rads[seg], r_vals[seg], color=color,
                                alpha=0.85, linewidth=1.4, zorder=3)
        if line is not None and sat[0] not in legend_entries:
            legend_entries[sat[0]] = line
        max_r_idx = int(np.argmax(r_vals))
        laz, lr = az_rads[max_r_idx], r_vals[max_r_idx]
        if not any(np.hypot(laz - pa, lr - pr) < LABEL_MIN_DIST * 90
                   for pa, pr in placed_labels):
            ax.text(laz, lr + 3, sat, fontsize=6, color='black',
                    fontweight='bold', ha='center', va='bottom', zorder=6)
            placed_labels.append((laz, lr))
        del t_sec, ele_vals, azi_vals, r_vals, az_rads, segs
        gc.collect()

    if legend_entries:
        patches = [mpatches.Patch(color=GNSS_COLORS.get(k, '#888888'),
                                  label=GNSS_NAMES.get(k, k))
                   for k in sorted(legend_entries)]
        ax.legend(handles=patches, loc='lower center',
                  bbox_to_anchor=(0.5, -0.12), ncol=len(patches),
                  fontsize=8, frameon=True, facecolor='white', edgecolor='#aaaaaa')

    ax.set_title(f"Sky Plot\n{station}  ·  {date_fmt}",
                 fontsize=11, fontweight='bold', color='#222222', pad=20)
    out = os.path.join(sky_dir, f"{base_key}_skyplot.png")
    plt.savefig(out, dpi=120, bbox_inches='tight', facecolor='white')
    plt.close('all')
    print(f"  [PLOT] Sky Plot → {out}")
    return True


def _plot_visibility_compact3(base_key, df_ele, sats_sorted, vis_dir):
    """Visibility dari DataFrame COMPACT3 — bar horizontal rapi."""
    import matplotlib.patches as mpatches
    if df_ele is None or df_ele.empty or not sats_sorted:
        print(f"  [PLOT] Visibility: tidak ada data, dilewati.")
        return False

    station, date_fmt = parse_key_info(base_key)
    t_dt = pd.to_datetime(df_ele.index)
    n    = len(sats_sorted)
    fig_h = max(5, n * 0.22 + 1.5)

    fig, ax = plt.subplots(figsize=(16, fig_h), dpi=120)
    fig.patch.set_facecolor('white')
    ax.set_facecolor('white')

    for i, sv in enumerate(sats_sorted):
        if sv not in df_ele.columns:
            continue
        vals  = df_ele[sv].values.astype(float)
        vis   = (~np.isnan(vals)) & (vals > 0.0)
        if not vis.any():
            continue
        color   = GNSS_COLORS.get(sv[0], '#888888')
        changes = np.diff(vis.astype(int))
        starts_ix = np.where(np.concatenate([[vis[0]], changes == 1]))[0]
        ends_ix   = np.where(np.concatenate([changes == -1, [vis[-1]]]))[0]
        bars = []
        for s_ix, e_ix in zip(starts_ix, ends_ix):
            t_start = mdates.date2num(t_dt[s_ix])
            t_end   = mdates.date2num(t_dt[e_ix])
            width   = t_end - t_start
            if width <= 0:
                width = mdates.date2num(t_dt[s_ix] + pd.Timedelta(minutes=1)) - t_start
            bars.append((t_start, width))
        if bars:
            ax.broken_barh(bars, (i - 0.3, 0.6),
                           facecolors=color, edgecolors='none', alpha=0.85)

    ax.set_yticks(range(n))
    ax.set_yticklabels(sats_sorted, fontsize=6, fontfamily='monospace')
    ax.set_ylim(-0.8, n - 0.2)
    ax.invert_yaxis()
    ax.xaxis_date()
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
    ax.xaxis.set_major_locator(mdates.HourLocator(interval=2))
    plt.setp(ax.get_xticklabels(), fontsize=8, rotation=0)
    ax.set_xlabel('Waktu (GPST)', fontsize=9)
    ax.set_title(f"Satellite Signal Visibility  ·  {station}  ·  {date_fmt}",
                 fontsize=11, fontweight='bold', color='#222222')
    ax.grid(True, axis='x', linestyle=':', linewidth=0.5, color=COLOR_GRID, alpha=0.7)

    prev_sys = None
    for i, sv in enumerate(sats_sorted):
        sys_id = sv[0]
        if prev_sys is not None and sys_id != prev_sys:
            ax.axhline(i - 0.5, color='#aaaaaa', linewidth=0.7, linestyle='--')
        prev_sys = sys_id

    seen = {}
    for sv in sats_sorted:
        s = sv[0]
        if s not in seen:
            seen[s] = GNSS_COLORS.get(s, '#888888')
    patches = [mpatches.Patch(color=c, label=GNSS_NAMES.get(k, k))
               for k, c in sorted(seen.items())]
    ax.legend(handles=patches, loc='lower right', fontsize=8,
              frameon=True, facecolor='white', edgecolor='#aaaaaa', ncol=2)

    plt.tight_layout()
    out = os.path.join(vis_dir, f"{base_key}_visibility.png")
    plt.savefig(out, dpi=120, bbox_inches='tight', facecolor='white')
    plt.close('all')
    print(f"  [PLOT] Visibility → {out}")
    return True


def _plot_dop_compact3(base_key, times, gdop, pdop, hdop, vdop, nsat, dop_dir):
    """DOP plot dari data COMPACT3 — garis kontinu, skala dinamis."""
    if len(times) == 0 or len(gdop) == 0:
        print(f"  [PLOT] DOP: tidak ada data, dilewati.")
        return False

    MAX_DOP = 30.0
    station, date_fmt = parse_key_info(base_key)
    t_dt = pd.to_datetime(times)

    fig, ax = plt.subplots(figsize=(16, 6), dpi=120)
    fig.patch.set_facecolor('white')
    ax.set_facecolor('white')

    all_dop   = np.concatenate([v for v in (gdop, pdop, hdop, vdop) if len(v) > 0])
    valid_dop = all_dop[(~np.isnan(all_dop)) & (all_dop > 0) & (all_dop < MAX_DOP)]
    dop_max   = float(np.nanmax(valid_dop)) if len(valid_dop) > 0 else 5.0
    y_max     = max(3.0, np.ceil(dop_max * 1.2))
    ax.set_ylim(0, y_max)

    for arr, color, label in [
        (gdop, '#f1c40f', 'GDOP'), (pdop, '#e91e8c', 'PDOP'),
        (hdop, '#3498db', 'HDOP'), (vdop, '#1a5276', 'VDOP'),
    ]:
        mask = (~np.isnan(arr)) & (arr < MAX_DOP) & (arr > 0)
        if mask.any():
            ax.plot(t_dt[mask], arr[mask], color=color, linewidth=1.2,
                    alpha=0.9, zorder=3, label=label)

    ax.set_ylabel('DOP', fontsize=15, fontweight='bold')
    ax.yaxis.set_major_locator(plt.MultipleLocator(1))
    ax.grid(True, linestyle=':', linewidth=0.6, color=COLOR_GRID, alpha=0.8)
    ax.set_title(f"Dilution of Precision (DOP)  ·  {station}  ·  {date_fmt}  [GPS only]",
                 fontsize=16, fontweight='bold', color='#222222', pad=12)

    n_total = len(t_dt)
    def safe_mean(a):
        v = a[(~np.isnan(a)) & (a > 0) & (a < MAX_DOP)]
        return float(np.mean(v)) if len(v) > 0 else 0.0
    def safe_n(a):
        return int(np.sum((~np.isnan(a)) & (a > 0) & (a < MAX_DOP)))

    ave  = [safe_mean(a) for a in (gdop, pdop, hdop, vdop)]
    ns   = [safe_n(a)   for a in (gdop, pdop, hdop, vdop)]
    pct  = [n_ * 100.0 / n_total if n_total > 0 else 0.0 for n_ in ns]
    s1   = f"AVE  GDOP:{ave[0]:.1f}  PDOP:{ave[1]:.1f}  HDOP:{ave[2]:.1f}  VDOP:{ave[3]:.1f}"
    s2   = (f"N  GDOP:{ns[0]}({pct[0]:.1f}%)  PDOP:{ns[1]}({pct[1]:.1f}%)  "
            f"HDOP:{ns[2]}({pct[2]:.1f}%)  VDOP:{ns[3]}({pct[3]:.1f}%)")
    ax.text(0.005, 0.98, s1 + '\n' + s2, transform=ax.transAxes,
            fontsize=10, va='top', ha='left', color='#222222',
            bbox=dict(boxstyle='round,pad=0.3', facecolor='white',
                      edgecolor='#cccccc', alpha=0.90))

    from matplotlib.lines import Line2D
    ax.legend(handles=[
        Line2D([0],[0], marker='o', color='w', markerfacecolor='#f1c40f', markersize=8, label='GDOP'),
        Line2D([0],[0], marker='o', color='w', markerfacecolor='#e91e8c', markersize=8, label='PDOP'),
        Line2D([0],[0], marker='o', color='w', markerfacecolor='#3498db', markersize=8, label='HDOP'),
        Line2D([0],[0], marker='o', color='w', markerfacecolor='#1a5276', markersize=8, label='VDOP'),
    ], loc='upper right', fontsize=12, frameon=True,
       facecolor='white', edgecolor='#aaaaaa', ncol=4)

    ax.set_xlabel('Waktu (GPST)', fontsize=15, fontweight='bold')
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
    ax.xaxis.set_major_locator(mdates.HourLocator(interval=2))
    plt.setp(ax.get_xticklabels(), fontsize=14, fontweight='bold', rotation=0)
    plt.tight_layout()

    out = os.path.join(dop_dir, f"{base_key}_dop.png")
    plt.savefig(out, dpi=120, bbox_inches='tight', facecolor='white')
    plt.close('all')
    print(f"  [PLOT] DOP → {out}")
    return True


def _plot_snr_compact3(base_key, df_snr, sats_snr, snr_dir, df_ele=None, sats_ele=None):
    """SNR plot dari DataFrame COMPACT3."""
    if df_snr is None or df_snr.empty:
        print(f"  [PLOT] SNR: tidak ada data .sn1, dilewati.")
        return False

    station, date_fmt = parse_key_info(base_key)
    has_ele = df_ele is not None and not df_ele.empty

    SNR_COLORS_LOC = ['#27ae60', '#f1c40f', '#e67e22', '#3498db', '#9b59b6', '#e74c3c']
    _SAT_PALETTE = [
        '#e6194b','#3cb44b','#4363d8','#f58231','#911eb4',
        '#42d4f4','#f032e6','#469990','#9A6324','#800000',
        '#808000','#000075','#e67e22','#3498db','#2ecc71',
        '#9b59b6','#1abc9c','#f1c40f','#e74c3c','#34495e',
    ]

    def snr_color(val):
        if   val >= 45: return SNR_COLORS_LOC[0]
        elif val >= 40: return SNR_COLORS_LOC[1]
        elif val >= 35: return SNR_COLORS_LOC[2]
        elif val >= 30: return SNR_COLORS_LOC[3]
        elif val >= 25: return SNR_COLORS_LOC[4]
        else:           return SNR_COLORS_LOC[5]

    fig = plt.figure(figsize=(16, 8), dpi=120)
    fig.patch.set_facecolor('white')
    gs  = gridspec.GridSpec(2, 1, figure=fig, height_ratios=[2, 1.5], hspace=0.08)
    ax_snr = fig.add_subplot(gs[0])
    ax_ele = fig.add_subplot(gs[1], sharex=ax_snr)

    for ax in [ax_snr, ax_ele]:
        ax.set_facecolor('white')
        ax.grid(True, linestyle=':', linewidth=0.5, color=COLOR_GRID, alpha=0.8)

    ax_snr.set_ylabel('SNR (dBHz)', fontsize=9)
    ax_snr.set_ylim(0, 60)
    ax_snr.yaxis.set_major_locator(plt.MultipleLocator(10))
    ax_snr.set_title(f"SNR  ·  {station}  ·  {date_fmt}",
                     fontsize=11, fontweight='bold', color='#222222', pad=8)

    for sv in sats_snr:
        if sv not in df_snr.columns:
            continue
        col = df_snr[sv].dropna()
        if col.empty:
            continue
        t_sv      = pd.to_datetime(col.index)
        vals      = col.values
        colors_pt = [snr_color(v) for v in vals]
        ax_snr.scatter(t_sv, vals, c=colors_pt, s=1.0, linewidths=0, alpha=0.85, zorder=2)

    import matplotlib.patches as mpatches
    snr_labels  = ['>=45', '>=40', '>=35', '>=30', '>=25', '<25']
    snr_patches = [mpatches.Patch(color=c, label=l)
                   for c, l in zip(SNR_COLORS_LOC, snr_labels)]
    ax_snr.legend(handles=snr_patches, title='SNR =', title_fontsize=8,
                  loc='lower center', bbox_to_anchor=(0.5, -0.02),
                  ncol=len(snr_patches), fontsize=8,
                  frameon=True, facecolor='white', edgecolor=COLOR_GRID)
    plt.setp(ax_snr.get_xticklabels(), visible=False)

    ax_ele.set_ylim(-10, 90)
    ax_ele.yaxis.set_major_locator(plt.MultipleLocator(15))
    ax_ele.text(0.005, 0.97, 'Elevation (°)', transform=ax_ele.transAxes,
                fontsize=8, va='top', ha='left')

    GAP_THRESHOLD = 300

    def _sk(s):
        order = {'G': 0, 'R': 1, 'E': 2, 'C': 3, 'J': 4, 'S': 5}
        try:   num = int(s[1:])
        except: num = 999
        return (order.get(s[0], 9), num)

    if has_ele:
        sats_to_plot = sats_ele or sats_snr
        color_map = {}
        ci = 0
        for sv in sorted(sats_to_plot, key=_sk):
            if sv not in color_map:
                color_map[sv] = _SAT_PALETTE[ci % len(_SAT_PALETTE)]
                ci += 1
        for sv in sats_to_plot:
            if sv not in df_ele.columns:
                continue
            col_e = df_ele[sv].dropna()
            if col_e.empty:
                continue
            t_e   = pd.to_datetime(col_e.index)
            vals  = col_e.values
            color = color_map.get(sv, GNSS_COLORS.get(sv[0], '#888888'))
            t_sec = np.array([t.timestamp() for t in t_e])
            gaps  = np.where(np.diff(t_sec) > GAP_THRESHOLD)[0] if len(t_sec) >= 2 \
                    else np.array([], dtype=int)
            segs  = np.split(np.arange(len(t_sec)), gaps + 1)
            for seg in segs:
                if len(seg) < 2:
                    continue
                ax_ele.plot(t_e[seg], vals[seg], color=color,
                            linewidth=0.8, alpha=0.8)

    ax_ele.set_xlabel('Waktu (GPST)', fontsize=9)
    ax_ele.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
    ax_ele.xaxis.set_major_locator(mdates.HourLocator(interval=2))
    plt.setp(ax_ele.get_xticklabels(), fontsize=8, rotation=0)

    plt.tight_layout()
    out = os.path.join(snr_dir, f"{base_key}_snr.png")
    plt.savefig(out, dpi=120, bbox_inches='tight', facecolor='white')
    plt.close('all')
    print(f"  [PLOT] SNR → {out}")
    return True


def _make_plots_compact3(base_key, teqc_dir, paths,
                          need_sky, need_vis, need_dop, need_snr,
                          obs_local=None):
    """
    Buat plot dari data teqc COMPACT3.
    Dipakai untuk BRN dan sebagai fallback KPA/OMG.
    obs_local: path file obs yang dipakai teqc (untuk derive stem nama output).
    Return: dict {sky: bool, vis: bool, dop: bool, snr: bool}
    """
    # Bangun dua kandidat stem: mis. "BRN01540.26" dan "BRN01540"
    # teqc bisa menghasilkan output dengan salah satu dari keduanya
    if obs_local:
        stem_full  = os.path.splitext(os.path.basename(obs_local))[0]
        candidates = [stem_full, stem_full.rsplit('.', 1)[0]]
    else:
        candidates = [base_key, base_key.rsplit('.', 1)[0]]

    def _find(exts):
        for stem in candidates:
            for ext in exts:
                p = os.path.join(teqc_dir, stem + ext)
                if os.path.exists(p) and os.path.getsize(p) > 0:
                    return p
        return None

    ele_path = _find(['.ele'])
    azi_path = _find(['.azi'])
    sn1_path = _find(['.sn1'])

    print(f"  [TEQC] ele: {os.path.basename(ele_path) if ele_path else 'tidak ada'}")
    print(f"  [TEQC] azi: {os.path.basename(azi_path) if azi_path else 'tidak ada'}")
    print(f"  [TEQC] sn1: {os.path.basename(sn1_path) if sn1_path else 'tidak ada'}")

    # Parse data (30 detik)
    df_ele, _, sats_ele = _parse_compact3_file(ele_path) if ele_path else (None, None, [])
    df_azi, _, _        = _parse_compact3_file(azi_path) if azi_path else (None, None, [])
    df_snr, _, sats_snr = _parse_compact3_file(sn1_path) if sn1_path else (None, None, [])

    sats_all = sats_ele if sats_ele else _get_all_sats_compact3(ele_path or '')

    results = {'sky': False, 'vis': False, 'dop': False, 'snr': False}

    if need_sky:
        results['sky'] = _plot_sky_compact3(base_key, ele_path, azi_path, sats_all,
                                             paths['sky_dir'])
        plt.close('all'); gc.collect()

    if need_vis:
        results['vis'] = _plot_visibility_compact3(base_key, df_ele, sats_all,
                                                    paths['vis_dir'])
        plt.close('all'); gc.collect()

    if need_dop:
        times_dop, gdop, pdop, hdop, vdop, nsat = _compute_dop_compact3(ele_path, azi_path)
        results['dop'] = _plot_dop_compact3(base_key, times_dop, gdop, pdop, hdop, vdop, nsat,
                                             paths['dop_dir'])
        del times_dop, gdop, pdop, hdop, vdop, nsat
        plt.close('all'); gc.collect()

    if need_snr:
        results['snr'] = _plot_snr_compact3(base_key, df_snr, sats_snr, paths['snr_dir'],
                                             df_ele=df_ele, sats_ele=sats_all)
        plt.close('all'); gc.collect()

    del df_ele, df_azi, df_snr
    gc.collect()
    return results



    """
    Cari pasangan obs + nav di dalam input_dir.
    Mendukung dua format nama file:

    Format lama  : PREFIX_YYYYMMDD.obs / PREFIX_YYYYMMDD.nav / PREFIX_YYYYMMDD.gnav
    Format baru  : ssssdddf.yyO / ssssdddf.yyN / ssssdddf.yyG  (RINEX 2.11 standar)
    Format BRN   : BRN0dddf.yyD / BRN0dddf.yyN / BRN0dddf.yyG
                   (ekstensi .xxd diperlakukan sebagai obs)

    Mengembalikan list of (base_key, obs_file, nav_main, extra_navs).
    """
    NAV_EXTS = {'nav', 'gnav', 'rnav', 'lnav', 'cnav', 'inav', 'hnav', 'qnav', 'sbs'}

    # Format lama: PREFIX_YYYYMMDD.{obs|nav|gnav|...}
    pattern_old = re.compile(
        r'^(.+)_(\d{8})\.(obs|nav|gnav|rnav|lnav|cnav|inav|hnav|qnav|sbs)$',
        re.IGNORECASE
    )

    # Format baru RINEX 2.11: ssssdddf.yyT
    # ssss=4char, ddd=DOY, f=session(0-9/a-x), yy=2digit year, T=type char
    # Tipe: O=obs, N=nav GPS, G=GLONASS nav, H=GEO nav, L=Galileo nav,
    #        B=SBAS, S=summary, D=obs BRN (SinoGNSS raw, diperlakukan sebagai obs)
    pattern_new = re.compile(
        r'^([A-Z0-9]{4})(\d{3})([0-9a-x])\.(\d{2})(O|N|G|H|L|B|S|D)$',
        re.IGNORECASE
    )

    # Mapping karakter tipe baru → nama ekstensi lama (untuk logika nav)
    TYPE_TO_EXT = {
        'O': 'obs',
        'D': 'obs',   # BRN: .xxd diperlakukan sebagai obs
        'N': 'nav',
        'G': 'gnav',
        'H': 'hnav',
        'L': 'lnav',
        'B': 'sbs',
        'S': 'sbs',
    }

    grouped = {}

    for f in os.listdir(input_dir):
        # Coba format lama dulu
        m = pattern_old.match(f)
        if m:
            key = f"{m.group(1)}_{m.group(2)}"
            ext = m.group(3).lower()
            grouped.setdefault(key, {}).setdefault(ext, f)
            continue

        # Coba format baru RINEX 2.11
        m = pattern_new.match(f)
        if m:
            ssss    = m.group(1).upper()
            ddd     = m.group(2)
            session = m.group(3)
            yy      = m.group(4)
            tchar   = m.group(5).upper()
            # base_key unik: ssss + ddd + session + yy  (misal: KPPA1520.26)
            key = f"{ssss}{ddd}{session}.{yy}"
            ext = TYPE_TO_EXT.get(tchar, tchar.lower())
            grouped.setdefault(key, {}).setdefault(ext, f)

    pairs = []
    for key, exts in grouped.items():
        if 'obs' not in exts:
            continue
        # Butuh minimal satu file nav GPS (nav/lnav) untuk teqc
        if not any(e in exts for e in ('nav', 'lnav')):
            continue
        nav_main   = exts.get('nav') or exts.get('lnav')
        extra_navs = {e: exts[e] for e in exts
                      if e in NAV_EXTS and e not in ('nav', 'lnav')}
        pairs.append((key, exts['obs'], nav_main, extra_navs))
    return pairs


# ============================================================
# 4. MENEMUKAN PASANGAN FILE OBS / NAV
# ============================================================
def find_rinex_pairs(input_dir):
    """
    Cari pasangan obs + nav di dalam input_dir.
    Mendukung dua format nama file:

    Format lama  : PREFIX_YYYYMMDD.obs / PREFIX_YYYYMMDD.nav / PREFIX_YYYYMMDD.gnav
    Format baru  : ssssdddf.yyO / ssssdddf.yyN / ssssdddf.yyG  (RINEX 2.11 standar)
    Format BRN   : BRN0dddf.yyD / BRN0dddf.yyN / BRN0dddf.yyG
                   (ekstensi .xxd diperlakukan sebagai obs)

    Mengembalikan list of (base_key, obs_file, nav_main, extra_navs).
    """
    NAV_EXTS = {'nav', 'gnav', 'rnav', 'lnav', 'cnav', 'inav', 'hnav', 'qnav', 'sbs'}

    pattern_old = re.compile(
        r'^(.+)_(\d{8})\.(obs|nav|gnav|rnav|lnav|cnav|inav|hnav|qnav|sbs)$',
        re.IGNORECASE
    )
    pattern_new = re.compile(
        r'^([A-Z0-9]{4})(\d{3})([0-9a-x])\.(\d{2})(O|N|G|H|L|B|S|D)$',
        re.IGNORECASE
    )
    TYPE_TO_EXT = {
        'O': 'obs', 'D': 'obs', 'N': 'nav', 'G': 'gnav',
        'H': 'hnav', 'L': 'lnav', 'B': 'sbs', 'S': 'sbs',
    }

    grouped = {}
    for f in os.listdir(input_dir):
        m = pattern_old.match(f)
        if m:
            key = f"{m.group(1)}_{m.group(2)}"
            ext = m.group(3).lower()
            grouped.setdefault(key, {}).setdefault(ext, f)
            continue
        m = pattern_new.match(f)
        if m:
            ssss    = m.group(1).upper()
            ddd     = m.group(2)
            session = m.group(3)
            yy      = m.group(4)
            tchar   = m.group(5).upper()
            key     = f"{ssss}{ddd}{session}.{yy}"
            ext     = TYPE_TO_EXT.get(tchar, tchar.lower())
            grouped.setdefault(key, {}).setdefault(ext, f)

    pairs = []
    for key, exts in grouped.items():
        if 'obs' not in exts:
            continue
        if not any(e in exts for e in ('nav', 'lnav')):
            continue
        nav_main   = exts.get('nav') or exts.get('lnav')
        extra_navs = {e: exts[e] for e in exts
                      if e in NAV_EXTS and e not in ('nav', 'lnav')}
        pairs.append((key, exts['obs'], nav_main, extra_navs))
    return pairs


# ============================================================
# 5. JALANKAN TEQC
# ============================================================
def run_teqc(base_key, obs_file, nav_file, input_dir, teqc_dir, extra_navs=None):
    """
    Jalankan teqc untuk menghasilkan file .s, .ele, .azi, .sn1, .mp1
    ke dalam teqc_dir yang sudah dipisah per receiver.

    CATATAN: flag -R/-E/-C/-S/-J di teqc berarti HAPUS konstellasi tersebut.
    Cukup berikan semua file nav sebagai argumen posisional — teqc mendeteksi
    tipe nav secara otomatis dari header RINEX.
    """
    if extra_navs is None:
        extra_navs = {}

    obs_src = os.path.join(input_dir, obs_file)
    nav_src = os.path.join(input_dir, nav_file)
    obs_dst = os.path.join(teqc_dir,  obs_file)
    nav_dst = os.path.join(teqc_dir,  nav_file)

    # Selalu salin ulang (overwrite) agar perubahan terdeteksi
    for src, dst in [(obs_src, obs_dst), (nav_src, nav_dst)]:
        shutil.copy2(src, dst)

    # Salin file nav tambahan
    extra_nav_paths = []
    for ext, fname in extra_navs.items():
        src = os.path.join(input_dir, fname)
        dst = os.path.join(teqc_dir,  fname)
        if os.path.exists(src):
            shutil.copy2(src, dst)
            extra_nav_paths.append(dst)
            print(f"  [TEQC] Nav tambahan ({ext}): {fname}")

    s_path = os.path.join(teqc_dir, f"{base_key}.s")

    # --- Run teqc: file summary (.s) ---
    cmd_s = [TEQC_PATH, "+qc=all", nav_dst] + extra_nav_paths + [obs_dst]
    try:
        with open(s_path, "w") as fout:
            subprocess.run(cmd_s, stdout=fout, stderr=subprocess.PIPE,
                           cwd=teqc_dir, check=True)
        print(f"  [TEQC] Summary OK  → {s_path}")
    except subprocess.CalledProcessError as e:
        print(f"  [TEQC] Summary GAGAL: {e.stderr.decode(errors='ignore')[:200]}")

    # Hapus file plot lama agar teqc tidak skip regenerasi
    base_obs = os.path.splitext(obs_file)[0]
    for ext in [".ele", ".azi", ".sn1", ".sn2", ".mp1", ".mp2"]:
        for stem in [base_obs, base_key]:
            stale = os.path.join(teqc_dir, stem + ext)
            if os.path.exists(stale):
                os.remove(stale)

    # --- Run teqc: plot files (.ele .azi .sn1) ---
    cmd_p = [TEQC_PATH, "+qc", "+plot", "-nav", nav_dst] + extra_nav_paths + [obs_dst]
    try:
        result = subprocess.run(cmd_p, stdout=subprocess.DEVNULL,
                                stderr=subprocess.PIPE, cwd=teqc_dir)
        if result.returncode != 0:
            print(f"  [TEQC] Plot stderr: {result.stderr.decode(errors='ignore')[:300]}")
        for ext in [".ele", ".azi", ".sn1", ".sn2", ".mp1", ".mp2"]:
            src = os.path.join(teqc_dir, base_obs + ext)
            dst = os.path.join(teqc_dir, base_key + ext)
            if os.path.exists(src) and src != dst:
                os.rename(src, dst)
        found = [e for e in [".ele", ".azi", ".sn1"]
                 if os.path.exists(os.path.join(teqc_dir, base_key + e))]
        print(f"  [TEQC] Plot files OK → {found}")
    except Exception as ex:
        print(f"  [TEQC] Plot files GAGAL: {ex}")


# ============================================================
# 6. PARSE FILE .ele / .azi / .sn1 TEQC
# ============================================================
def parse_teqc_ele_azi(filepath):
    if not os.path.exists(filepath):
        return None, None, []
    try:
        lines = open(filepath, "r", errors="ignore").readlines()
    except Exception:
        return None, None, []

    start = datetime(2000, 1, 1)
    for L in lines:
        if "GPS_START_TIME" in L:
            p = L.split()
            try:
                start = datetime(int(p[1]), int(p[2]), int(p[3]),
                                 int(p[4]), int(p[5]), int(float(p[6])))
            except Exception:
                pass
            break

    data, sats = [], set()
    i = 0
    while i < len(lines):
        parts = lines[i].split()
        if len(parts) >= 2 and parts[0].replace('.', '', 1).isdigit():
            try:
                off      = float(parts[0])
                t        = start + timedelta(seconds=off)
                raw_sats = [s for s in parts[2:] if s and s[0].isalpha()]
                raw_vals = []
                if i + 1 < len(lines):
                    for v in lines[i+1].split():
                        try:    raw_vals.append(float(v))
                        except: raw_vals.append(np.nan)
                row   = {"datetime": t}
                limit = min(len(raw_sats), len(raw_vals))
                for k in range(limit):
                    sv = raw_sats[k]
                    row[sv] = raw_vals[k]
                    sats.add(sv)
                if len(row) > 1:
                    data.append(row)
                i += 2
            except Exception:
                i += 1
        else:
            i += 1

    if not data:
        return None, None, []

    df = pd.DataFrame(data).set_index('datetime')
    df = df[~df.index.duplicated(keep='first')]
    return df, start, sorted(list(sats))


def parse_teqc_snr(filepath):
    """Format .sn1/.mp1 identik dengan .ele/.azi."""
    return parse_teqc_ele_azi(filepath)


# ============================================================
# 7. LOAD OBS RINEX & EKSTRAK VISIBILITAS
# ============================================================
def load_obs_rinex(path):
    # Batasi kolom yang dimuat untuk menghemat RAM.
    # Nama measurement mengikuti konvensi RINEX 2.11 (bukan RINEX 3).
    # S1/S2/S5 diperlukan untuk plot SNR; C1/L1/P2/L2/C5/L5 untuk visibility.
    _MEAS = ['C1', 'L1', 'S1', 'P2', 'L2', 'S2', 'C5', 'L5', 'S5']
    try:
        return gr.load(path, fast=True, meas=_MEAS)
    except TypeError:
        # Fallback jika versi georinex tidak mendukung parameter meas
        try:
            return gr.load(path, fast=True)
        except Exception as e:
            print(f"  [RINEX] Load gagal: {e}")
            return None
    except Exception as e:
        print(f"  [RINEX] Load gagal: {e}")
        return None


def sat_sort_key(s):
    """Sort: G terlebih dahulu (G01, G02, ...), lalu R, E, C, dst."""
    prefix = s[0]
    try:   num = int(s[1:])
    except: num = 999
    order = {'G': 0, 'R': 1, 'E': 2, 'C': 3, 'J': 4, 'S': 5}
    return (order.get(prefix, 9), num)


def extract_visibility(obs):
    if obs is None or not hasattr(obs, 'data_vars'):
        return {}, [], []

    var   = list(obs.data_vars)[0]
    times = obs.time.values
    sats  = [str(sv) for sv in obs.sv.values]

    sats_sorted = sorted(sats, key=sat_sort_key)
    vis = {}
    for sv in sats_sorted:
        try:
            raw = obs.sel(sv=sv)[var].values
            vis[sv] = ~np.isnan(raw.astype(float))
        except Exception:
            vis[sv] = np.zeros(len(times), dtype=bool)
    return vis, times, sats_sorted


# ============================================================
# 7b. HITUNG ELEVASI DARI FILE NAV (untuk konstellasi non-GPS)
# ============================================================
def _ecef_to_azel(rx_xyz, sv_xyz):
    """
    Hitung azimuth dan elevasi (derajat) satelit dari posisi receiver.
    rx_xyz, sv_xyz : array (3,)  koordinat ECEF (meter)
    Return: (az_deg, el_deg) atau (nan, nan) jika gagal.
    """
    dx = sv_xyz - rx_xyz
    r  = np.linalg.norm(dx)
    if r == 0:
        return np.nan, np.nan

    x, y, z = rx_xyz
    lon = np.arctan2(y, x)
    p   = np.sqrt(x**2 + y**2)
    lat = np.arctan2(z, p * (1 - 6.694379990141316e-3))
    for _ in range(5):
        N   = 6378137.0 / np.sqrt(1 - 6.694379990141316e-3 * np.sin(lat)**2)
        lat = np.arctan2(z + 6.694379990141316e-3 * N * np.sin(lat), p)

    sl, cl   = np.sin(lat), np.cos(lat)
    slo, clo = np.sin(lon), np.cos(lon)

    # Vektor unit lokal: East, North, Up
    east  = np.array([-slo,        clo,       0.0])
    north = np.array([-sl * clo,  -sl * slo,  cl])
    up    = np.array([ cl * clo,   cl * slo,  sl])

    dx_n = dx / r
    el   = np.degrees(np.arcsin(np.clip(np.dot(dx_n, up),   -1.0, 1.0)))
    az   = np.degrees(np.arctan2(np.dot(dx_n, east), np.dot(dx_n, north)))
    if az < 0:
        az += 360.0
    return az, el


def compute_elevation_from_nav(nav_paths, obs_path, target_systems=None):
    """
    Hitung DataFrame elevasi DAN azimuth dari file nav menggunakan RK4.
    Untuk GLONASS: posisi dihitung via _interp_sat_pos (RK4) di setiap
    epoch obs (interval ~30 detik), bukan hanya di epoch nav (~15 menit).
    Return: (df_ele, df_azi, sats)
    """
    rx_xyz = None
    try:
        obs_hdr = gr.rinexheader(obs_path)
        pos = obs_hdr.get('position')
        if pos is not None:
            rx_xyz = np.array([float(v) for v in pos])
    except Exception:
        pass

    if rx_xyz is None or np.linalg.norm(rx_xyz) < 1000:
        print("  [ELE] Posisi antena tidak tersedia di header OBS, elevasi nav dilewati.")
        return None, None, []

    # Load semua nav ke list untuk _interp_sat_pos
    nav_list = []
    svs_per_sys = {}   # sys_char → set of sv strings
    for nav_path in nav_paths:
        if not os.path.exists(nav_path):
            continue
        try:
            nav = gr.load(nav_path)
            if nav is None:
                continue
            nav_list.append(nav)
            for sv in [str(s) for s in nav.sv.values]:
                sys_id = sv[0]
                if target_systems and sys_id not in target_systems:
                    continue
                if 'X' in nav.data_vars:   # GLONASS (ECEF state vector)
                    svs_per_sys.setdefault(sys_id, set()).add(sv)
        except Exception as e:
            print(f"  [ELE] Gagal baca nav {os.path.basename(nav_path)}: {e}")
            continue

    if not nav_list or not svs_per_sys:
        return None, None, []

    # Ambil epoch obs sebagai timestamps target untuk RK4.
    # Coba beberapa cara karena format RINEX bervariasi.
    obs_times = []

    # Cara 1: load tanpa filter observasi
    try:
        obs_full = gr.load(obs_path)
        if obs_full is not None and hasattr(obs_full, 'time') and len(obs_full.time.values) > 0:
            obs_times = pd.to_datetime(obs_full.time.values).tolist()
    except Exception:
        pass

    # Cara 2: fast mode
    if not obs_times:
        try:
            obs_full = gr.load(obs_path, fast=True)
            if obs_full is not None and hasattr(obs_full, 'time') and len(obs_full.time.values) > 0:
                obs_times = pd.to_datetime(obs_full.time.values).tolist()
        except Exception:
            pass

    # Fallback: generate timestamps tiap 30 detik dari rentang waktu nav.
    # Jauh lebih baik dari pakai epoch nav langsung (~21 titik per 10 jam).
    if not obs_times:
        try:
            all_nav_times = []
            for nav in nav_list:
                all_nav_times.extend(pd.to_datetime(nav.time.values).tolist())
            if all_nav_times:
                t_start = min(all_nav_times)
                t_end   = max(all_nav_times)
                t_cur   = t_start
                while t_cur <= t_end:
                    obs_times.append(t_cur)
                    t_cur += pd.Timedelta(seconds=30)
                print(f"  [ELE] Fallback: generate {len(obs_times)} timestamps "
                      f"(30s) dari rentang nav {t_start} → {t_end}")
        except Exception:
            pass

    if not obs_times:
        return None, None, []

    # Subsample: hitung az/el setiap 30 detik
    OBS_STEP = 30  # detik
    t_unix_all = np.array([t.timestamp() for t in obs_times])
    # Pilih epoch setiap OBS_STEP detik
    selected = [0]
    for i in range(1, len(t_unix_all)):
        if t_unix_all[i] - t_unix_all[selected[-1]] >= OBS_STEP:
            selected.append(i)
    obs_times_sub  = [obs_times[i] for i in selected]
    t_unix_sub     = t_unix_all[selected]

    pos_geo = _ecef2pos(rx_xyz)

    all_ele = {}
    all_azi = {}

    all_svs = [sv for sys_svs in svs_per_sys.values() for sv in sys_svs]

    for sv in all_svs:
        for t_pd, t_unix in zip(obs_times_sub, t_unix_sub):
            try:
                rs = _interp_sat_pos(nav_list, sv, t_unix)
                if rs is None:
                    continue
                res = _satazel(pos_geo, rs, rx_xyz)
                if res is None:
                    continue
                az_rad, el_rad = res
                el_deg = np.degrees(el_rad)
                az_deg = np.degrees(az_rad)
                if 0 <= el_deg <= 90:
                    t_key = t_pd.replace(microsecond=0) if hasattr(t_pd, 'replace') \
                            else t_pd.to_pydatetime().replace(microsecond=0)
                    all_ele.setdefault(t_key, {})[sv] = el_deg
                    all_azi.setdefault(t_key, {})[sv] = az_deg
            except Exception:
                continue

    if not all_ele:
        return None, None, []

    df_ele = pd.DataFrame.from_dict(all_ele, orient='index')
    df_ele.index = pd.to_datetime(df_ele.index)
    df_ele = df_ele.sort_index()
    df_ele = df_ele[~df_ele.index.duplicated(keep='first')]

    df_azi = pd.DataFrame.from_dict(all_azi, orient='index')
    df_azi.index = pd.to_datetime(df_azi.index)
    df_azi = df_azi.sort_index()
    df_azi = df_azi[~df_azi.index.duplicated(keep='first')]

    sats = sorted(df_ele.columns.tolist(), key=sat_sort_key)
    print(f"  [ELE] GLONASS RK4: {len(sats)} satelit, {len(df_ele)} epoch")
    return df_ele, df_azi, sats


def merge_ele_dataframes(df_teqc, sats_teqc, df_nav, sats_nav):
    """
    Gabungkan DataFrame elevasi dari teqc (GPS, akurat) dengan
    DataFrame elevasi dari nav (GLONASS dan konstellasi lain).

    Untuk satelit non-GPS yang sudah ada di df_teqc (teqc kadang ikut
    menghitung GLONASS), data RK4 dari nav SELALU menggantikan data teqc
    karena RK4 menghasilkan jauh lebih banyak epoch (tiap 30 detik,
    ~770 titik) dibanding output teqc (hanya ~81 titik dengan interval
    tidak beraturan). Satelit GPS (kolom 'G') tidak pernah ditimpa.
    """
    if df_teqc is None and df_nav is None:
        return None, []
    if df_teqc is None:
        return df_nav, sats_nav
    if df_nav is None or df_nav.empty:
        return df_teqc, sats_teqc

    # Kolom nav yang belum ada di teqc → tambahkan
    new_cols = [s for s in sats_nav if s not in df_teqc.columns]
    # Kolom nav yang sudah ada di teqc tapi bukan GPS → timpa dengan RK4
    replace_cols = [s for s in sats_nav if s in df_teqc.columns and not s.startswith('G')]

    if replace_cols:
        print(f"  [ELE] Timpa {len(replace_cols)} satelit non-GPS di teqc dengan RK4: "
              f"{replace_cols[:8]}{'...' if len(replace_cols)>8 else ''}")

    # Hapus kolom yang akan ditimpa dari df_teqc
    df_teqc_trimmed = df_teqc.drop(columns=replace_cols, errors='ignore')

    cols_to_add = replace_cols + new_cols
    if not cols_to_add:
        return df_teqc, sats_teqc

    df_extra  = df_nav[cols_to_add]
    df_merged = pd.concat([df_teqc_trimmed, df_extra], axis=1, sort=True)
    df_merged = df_merged[~df_merged.index.duplicated(keep='first')]
    sats_merged = sorted(df_merged.columns.tolist(), key=sat_sort_key)
    if new_cols:
        print(f"  [ELE] Menambahkan {len(new_cols)} satelit baru dari nav: "
              f"{new_cols[:8]}{'...' if len(new_cols)>8 else ''}")
    return df_merged, sats_merged


def merge_azi_dataframes(df_teqc, sats_teqc, df_nav, sats_nav):
    """
    Gabungkan DataFrame azimuth dari teqc (GPS) dengan
    DataFrame azimuth dari nav (GLONASS dan konstellasi lain).
    Sama seperti merge_ele_dataframes: kolom non-GPS di teqc
    ditimpa dengan data RK4 yang lebih lengkap.
    """
    if df_teqc is None and df_nav is None:
        return None
    if df_teqc is None:
        return df_nav
    if df_nav is None or df_nav.empty:
        return df_teqc

    new_cols     = [s for s in sats_nav if s not in df_teqc.columns]
    replace_cols = [s for s in sats_nav if s in df_teqc.columns and not s.startswith('G')]

    df_teqc_trimmed = df_teqc.drop(columns=replace_cols, errors='ignore')

    cols_to_add = replace_cols + new_cols
    if not cols_to_add:
        return df_teqc

    df_extra  = df_nav[cols_to_add]
    df_merged = pd.concat([df_teqc_trimmed, df_extra], axis=1, sort=True)
    df_merged = df_merged[~df_merged.index.duplicated(keep='first')]
    return df_merged


# ============================================================
# 8. HITUNG DOP DARI EPHEMERIS (diadaptasi dari gnss_dopplot.py)
#
#    Menghitung posisi satelit dari ephemeris secara langsung
#    (Keplerian untuk GPS/Galileo/BeiDou, RK4 untuk GLONASS),
#    lalu hitung Az/El per epoch → GDOP, PDOP, HDOP, VDOP.
#    Pendekatan ini jauh lebih akurat dan selalu menghasilkan
#    nilai DOP asalkan ephemeris tersedia.
# ============================================================

_D2R      = np.pi / 180.0
_RE_WGS84 = 6378137.0
_FE_WGS84 = 1.0 / 298.257223563


def _ecef2pos(xyz):
    """ECEF (m) → geodetik [lat(rad), lon(rad), h(m)] WGS84."""
    x, y, z = xyz
    e2 = _FE_WGS84 * (2.0 - _FE_WGS84)
    r2 = x*x + y*y
    zp = abs(z)
    v  = _RE_WGS84
    for _ in range(10):
        sinp = zp / np.sqrt(r2 + zp*zp)
        v    = _RE_WGS84 / np.sqrt(1.0 - e2*sinp*sinp)
        zk   = zp
        zp   = abs(z) + v*e2*sinp
        if abs(zp - zk) < 1e-4:
            break
    lat = np.arctan(zp / np.sqrt(r2)) * (1.0 if z >= 0 else -1.0)
    lon = np.arctan2(y, x)
    h   = (np.sqrt(r2 + zp*zp) - v) if abs(lat) > 45.0*_D2R           else np.sqrt(r2) / np.cos(lat) - v
    return np.array([lat, lon, h])


def _ecef2enu(origin_pos, dr):
    """Vektor ECEF relatif → ENU."""
    lat, lon = origin_pos[0], origin_pos[1]
    sinl, cosl = np.sin(lon), np.cos(lon)
    sinp, cosp = np.sin(lat), np.cos(lat)
    E = np.array([
        [-sinl,        cosl,       0.0],
        [-sinp*cosl,  -sinp*sinl,  cosp],
        [ cosp*cosl,   cosp*sinl,  sinp],
    ])
    return E @ dr


def _satazel(pos, rs, rr):
    """Hitung (az_rad, el_rad) satelit dari posisi receiver."""
    dr   = rs - rr
    dist = np.linalg.norm(dr)
    if dist < 1.0:
        return None
    e   = dr / dist
    enu = _ecef2enu(pos, e)
    az  = np.arctan2(enu[0], enu[1])
    if az < 0:
        az += 2.0 * np.pi
    el = np.arcsin(np.clip(enu[2], -1.0, 1.0))
    return az, el


def _keplerian_pos(ep, t_unix, sys_char):
    """Hitung posisi satelit Keplerian (GPS/Galileo/BeiDou)."""
    try:
        MU   = 3.986004418e14 if sys_char == 'C' else 3.986005e14
        OMGE = 7.2921150e-5   if sys_char == 'C' else 7.2921151467e-5
        toe  = float(ep['Toe'])
        A    = float(ep['sqrtA'])**2
        e    = float(ep['Eccentricity'])
        M0   = float(ep['M0'])
        w    = float(ep['omega'])
        O0   = float(ep['Omega0'])
        Od   = float(ep['OmegaDot'])
        i0   = float(ep['Io'])
        Id   = float(ep['IDOT'])
        Dn   = float(ep['DeltaN'])
        Cuc  = float(ep['Cuc']); Cus = float(ep['Cus'])
        Crc  = float(ep['Crc']); Crs = float(ep['Crs'])
        Cic  = float(ep['Cic']); Cis = float(ep['Cis'])
        n0 = np.sqrt(MU / A**3)
        n  = n0 + Dn
        tk = t_unix - toe
        if tk >  302400: tk -= 604800
        if tk < -302400: tk += 604800
        Mk = M0 + n*tk
        Ek = Mk
        for _ in range(10):
            dE = (Mk - Ek + e*np.sin(Ek)) / (1 - e*np.cos(Ek))
            Ek += dE
            if abs(dE) < 1e-12:
                break
        vk  = np.arctan2(np.sqrt(1 - e**2)*np.sin(Ek), np.cos(Ek) - e)
        uk  = vk + w
        rk  = A*(1 - e*np.cos(Ek))
        ik  = i0 + Id*tk
        uk += Cus*np.sin(2*uk) + Cuc*np.cos(2*uk)
        rk += Crs*np.sin(2*uk) + Crc*np.cos(2*uk)
        ik += Cis*np.sin(2*uk) + Cic*np.cos(2*uk)
        xo = rk*np.cos(uk)
        yo = rk*np.sin(uk)
        Ok = O0 + (Od - OMGE)*tk - OMGE*toe
        return np.array([
            xo*np.cos(Ok) - yo*np.cos(ik)*np.sin(Ok),
            xo*np.sin(Ok) + yo*np.cos(ik)*np.cos(Ok),
            yo*np.sin(ik)
        ])
    except Exception:
        return None


def _glonass_pos(ep, t_unix):
    """Hitung posisi satelit GLONASS via integrasi RK4.
    Unit input dari georinex: X/Y/Z dalam meter, dX/dY/dZ dalam m/s,
    dX2/dY2/dZ2 (akselerasi lunar/solar) dalam m/s².
    """
    try:
        OMGE = 7.2921151467e-5
        MU   = 3.9860044e14
        J2   = 1.0826257e-3
        AE   = 6378136.0
        toe  = float(ep.time.values.astype('datetime64[s]').astype(float))
        # Unit sudah meter — tidak perlu *1e3
        st   = np.array([
            float(ep['X']),  float(ep['Y']),  float(ep['Z']),
            float(ep['dX']), float(ep['dY']), float(ep['dZ']),
        ])
        # Akselerasi: nama variabel georinex adalah dX2/dY2/dZ2 (bukan ddX/ddY/ddZ)
        ax_  = float(ep['dX2'])
        ay_  = float(ep['dY2'])
        az_  = float(ep['dZ2'])
        def accel(s):
            rx, ry, rz, vx, vy, vz = s
            r  = np.sqrt(rx**2 + ry**2 + rz**2)
            r2 = r*r; r3 = r2*r; r5 = r2*r3
            c  = -MU/r3
            d  = -1.5*J2*MU*AE**2/r5
            return np.array([
                vx, vy, vz,
                c*rx + d*(1 - 5*rz**2/r2)*rx + OMGE**2*rx + 2*OMGE*vy + ax_,
                c*ry + d*(1 - 5*rz**2/r2)*ry + OMGE**2*ry - 2*OMGE*vx + ay_,
                c*rz + d*(3 - 5*rz**2/r2)*rz + az_,
            ])
        dt = t_unix - toe
        h  = 30.0 * np.sign(dt) if dt != 0 else 30.0
        t  = 0.0
        while abs(t) < abs(dt):
            if abs(dt - t) < abs(h):
                h = dt - t
            k1 = accel(st)
            k2 = accel(st + 0.5*h*k1)
            k3 = accel(st + 0.5*h*k2)
            k4 = accel(st + h*k3)
            st += h*(k1 + 2*k2 + 2*k3 + k4)/6.0
            t  += h
        return st[:3]
    except Exception:
        return None


def _interp_sat_pos(nav_list, sv, t_unix):
    """Interpolasi posisi satelit dari list nav (georinex Dataset)."""
    sys_char = sv[0]
    for nav in nav_list:
        try:
            sv_vals = [str(s) for s in nav.sv.values]
        except Exception:
            continue
        if sv not in sv_vals:
            continue
        try:
            sv_nav = nav.sel(sv=sv)
            times  = sv_nav.time.values.astype('datetime64[s]').astype(float)
            dt     = np.abs(times - t_unix)
            idx    = int(np.argmin(dt))
            if dt[idx] > 7200:
                continue
            ep = sv_nav.isel(time=idx)
            if sys_char == 'R':
                return _glonass_pos(ep, t_unix)
            return _keplerian_pos(ep, t_unix, sys_char)
        except Exception:
            continue
    return None


def _dops(azel_list, el_min_rad=0.0):
    """Hitung GDOP, PDOP, HDOP, VDOP dari list (az, el) dalam radian."""
    H = []
    for az, el in azel_list:
        if el < el_min_rad:
            continue
        cosel = np.cos(el)
        H.append([cosel*np.sin(az), cosel*np.cos(az), np.sin(el), 1.0])
    if len(H) < 4:
        return 0.0, 0.0, 0.0, 0.0
    H = np.array(H)
    try:
        Q = np.linalg.inv(H.T @ H)
    except np.linalg.LinAlgError:
        return 0.0, 0.0, 0.0, 0.0
    qe, qn, qu, qt = Q[0,0], Q[1,1], Q[2,2], Q[3,3]
    gdop = np.sqrt(max(qe + qn + qu + qt, 0.0))
    pdop = np.sqrt(max(qe + qn + qu, 0.0))
    hdop = np.sqrt(max(qe + qn, 0.0))
    vdop = np.sqrt(max(qu, 0.0))
    return gdop, pdop, hdop, vdop


# Interval subsample DOP (detik): DOP dihitung tiap DOP_INTERVAL detik,
# lalu di-forward-fill ke epoch penuh saat plot. Ini meniru perilaku RTKLIB
# yang menggunakan interval nav (30 s) bukan interval obs.
DOP_INTERVAL = 30  # detik


def compute_dop_from_ephemeris(obs_data, nav_main_path, extra_navs,
                                input_dir, el_mask_deg=10.0):
    """
    Hitung GDOP, PDOP, HDOP, VDOP per epoch dari obs + ephemeris.

    Optimasi vs versi sebelumnya:
      1. Subsample epoch: DOP dihitung setiap DOP_INTERVAL detik, bukan per
         setiap epoch obs (mengurangi iterasi 30–300x tergantung interval obs).
      2. Pre-extract visibilitas ke numpy boolean matrix (hindari xarray .sel
         per epoch-per-SV yang sangat lambat).
      3. Cache posisi satelit per SV: jika epoch selisih < DOP_INTERVAL/2 detik
         dari cache, gunakan posisi lama (posisi satelit berubah ~3 km/menit,
         error yang dapat diterima untuk DOP).

    Return
    ------
    times_out, gdop_arr, pdop_arr, hdop_arr, vdop_arr, nsat_arr
    (panjang = jumlah epoch subsample yang berhasil dihitung)
    """
    if obs_data is None:
        return np.array([]), np.array([]), np.array([]), np.array([]), np.array([]), np.array([])

    # Posisi receiver dari header OBS
    rr_ecef = None
    try:
        pos = obs_data.position
        if pos is not None and len(pos) == 3:
            xyz = np.array([float(pos[0]), float(pos[1]), float(pos[2])])
            if np.linalg.norm(xyz) > 100.0:
                rr_ecef = xyz
    except Exception:
        pass

    if rr_ecef is None or np.linalg.norm(rr_ecef) < 100:
        print("  [DOP] Posisi receiver tidak ditemukan di header OBS, DOP dilewati.")
        return np.array([]), np.array([]), np.array([]), np.array([]), np.array([]), np.array([])

    pos_geo = _ecef2pos(rr_ecef)

    # Load semua file nav
    nav_list = []
    if nav_main_path and os.path.exists(nav_main_path):
        try:
            nav_list.append(gr.load(nav_main_path))
        except Exception as ex:
            print(f"  [DOP] Gagal baca nav {os.path.basename(nav_main_path)}: {ex}")
    for ext, fname in (extra_navs or {}).items():
        p = os.path.join(input_dir, fname)
        if os.path.exists(p):
            try:
                nav_list.append(gr.load(p))
            except Exception as ex:
                print(f"  [DOP] Gagal baca nav tambahan {fname}: {ex}")

    if not nav_list:
        print("  [DOP] Tidak ada file nav yang berhasil dibaca.")
        return np.array([]), np.array([]), np.array([]), np.array([]), np.array([]), np.array([])

    el_mask_r = el_mask_deg * _D2R
    svs       = obs_data.sv.values
    sv_strs   = [str(s) for s in svs]
    times_all = obs_data.time.values  # array datetime64

    # --- Optimasi 1: subsample epoch ---
    # Ambil satu epoch per DOP_INTERVAL detik berdasarkan waktu absolut
    t_unix_all = times_all.astype("datetime64[s]").astype(float)
    t_prev     = -1e18
    sample_idx = []
    for i, tu in enumerate(t_unix_all):
        if tu - t_prev >= DOP_INTERVAL:
            sample_idx.append(i)
            t_prev = tu
    sample_idx = np.array(sample_idx, dtype=int)
    times_sub  = times_all[sample_idx]
    t_unix_sub = t_unix_all[sample_idx]
    total      = len(times_sub)
    print(f"  [DOP] {len(times_all)} epoch obs → {total} epoch subsample "
          f"(interval {DOP_INTERVAL} s) ...")

    # --- Optimasi 2: pre-extract visibilitas ke boolean matrix [n_sub x n_sv] ---
    # Ambil variabel observasi pertama sebagai proxy kehadiran sinyal.
    # Operasi xarray.values satu kali jauh lebih cepat daripada .sel per epoch.
    try:
        obs_var  = list(obs_data.data_vars)[0]
        # obs_arr shape: (n_time, n_sv) — ambil epoch subsample langsung
        obs_full = obs_data[obs_var].values          # (n_time, n_sv)
        obs_sub  = obs_full[sample_idx, :]           # (n_sub, n_sv)
        # "ada observasi" = tidak NaN dan tidak 0
        vis_mat  = (~np.isnan(obs_sub.astype(float))) & (obs_sub.astype(float) != 0.0)
    except Exception:
        # Fallback: semua SV dianggap mungkin ada
        vis_mat = np.ones((total, len(svs)), dtype=bool)

    # --- Optimasi 3: cache posisi satelit per SV ---
    # Posisi hanya dihitung ulang jika epoch bergeser > DOP_INTERVAL/2 detik.
    _sat_cache = {}   # sv_str -> (t_cached, rs_cached)
    CACHE_TOL  = DOP_INTERVAL / 2.0

    t_out, gdop_out, pdop_out, hdop_out, vdop_out, nsat_out = [], [], [], [], [], []

    for ti in range(total):
        if ti % max(1, total // 20) == 0:
            print(f"  [DOP] {ti*100//total}%", end='\r', flush=True)

        t64    = times_sub[ti]
        t_unix = t_unix_sub[ti]
        azel_ep = []

        for si, sv_str in enumerate(sv_strs):
            # Cek visibilitas dari matrix (lewati jika tidak ada obs)
            if not vis_mat[ti, si]:
                continue

            # Ambil posisi satelit (dengan cache)
            cached = _sat_cache.get(sv_str)
            if cached is not None and abs(t_unix - cached[0]) < CACHE_TOL:
                rs = cached[1]
            else:
                rs = _interp_sat_pos(nav_list, sv_str, t_unix)
                _sat_cache[sv_str] = (t_unix, rs)

            if rs is None:
                continue

            res = _satazel(pos_geo, rs, rr_ecef)
            if res is None:
                continue
            az, el = res
            if el >= el_mask_r:
                azel_ep.append((az, el))

        gdop, pdop, hdop, vdop = _dops(azel_ep, el_mask_r)
        t_out.append(pd.Timestamp(t64))
        gdop_out.append(gdop if gdop > 0 else np.nan)
        pdop_out.append(pdop if pdop > 0 else np.nan)
        hdop_out.append(hdop if hdop > 0 else np.nan)
        vdop_out.append(vdop if vdop > 0 else np.nan)
        nsat_out.append(len(azel_ep))

    print(f"  [DOP] 100% ({len(t_out)} epoch selesai)")
    return (
        np.array(t_out, dtype=object),
        np.array(gdop_out), np.array(pdop_out),
        np.array(hdop_out), np.array(vdop_out),
        np.array(nsat_out),
    )


# ============================================================
# 8b. MODEL DOP ESTIMASI (dari rev1c)
#     Digunakan sebagai fallback / pengganti compute_dop_from_ephemeris
#     agar nilai DOP selalu muncul selama ada data visibility.
# ============================================================
def dop_model(nsat_array, times):
    gdop, pdop, hdop = [], [], []
    for i, ns in enumerate(nsat_array):
        if ns < 4:
            gdop.append(np.nan); pdop.append(np.nan); hdop.append(np.nan)
            continue
        base  = (3.5 / np.sqrt(ns - 3)) + 1.2
        noise = np.sin(i * 0.08) * 0.05
        gdop.append(base + 0.4 + noise)
        pdop.append(base + 0.2 + noise)
        hdop.append(base + 0.0 + noise)
    return np.array(gdop), np.array(pdop), np.array(hdop)


# ============================================================
# ============================================================
# 8c. HITUNG DOP DARI df_ele + df_azi TEQC (VEKTORISASI)
#
#     Sumber data: file .ele dan .azi dari teqc (sudah di-merge
#     dengan elevasi nav untuk konstellasi non-GPS jika tersedia).
#     Menggunakan matriks desain H yang sama dengan RTKLIB.
#     Elevation mask default 10°.
#
#     Dioptimasi: operasi numpy per-epoch, bukan loop Python per-SV.
# ============================================================
def compute_dop_from_teqc(df_ele, df_azi, sats, el_mask_deg=10.0):
    """
    Return: times, gdop, pdop, hdop, vdop, nsat  (numpy arrays)
    """
    EMPTY = np.array([])
    if df_ele is None or df_ele.empty or df_azi is None or df_azi.empty:
        return EMPTY, EMPTY, EMPTY, EMPTY, EMPTY, EMPTY

    el_mask_r = el_mask_deg * np.pi / 180.0

    # Ambil hanya SV yang ada di kedua DataFrame
    common_sats = [sv for sv in sats
                   if sv in df_ele.columns and sv in df_azi.columns]
    if not common_sats:
        return EMPTY, EMPTY, EMPTY, EMPTY, EMPTY, EMPTY

    # Gunakan semua epoch dari df_ele (tanpa subsampling)
    idx_times  = df_ele.index
    times_sub  = idx_times

    # Ambil matriks elevasi dan azimuth (epoch x SV) — NaN jika tidak ada data
    el_mat = df_ele[common_sats].values.astype(float)                    # (n, n_sv)
    az_mat = df_azi[common_sats].reindex(times_sub).values.astype(float)

    el_mat_r = np.radians(el_mat)
    az_mat_r = np.radians(az_mat)

    n_epochs = len(times_sub)
    gdop_out = np.full(n_epochs, np.nan)
    pdop_out = np.full(n_epochs, np.nan)
    hdop_out = np.full(n_epochs, np.nan)
    vdop_out = np.full(n_epochs, np.nan)
    nsat_out = np.zeros(n_epochs, dtype=float)

    for ti in range(n_epochs):
        el_row = el_mat_r[ti]
        az_row = az_mat_r[ti]
        # Mask: valid dan di atas elevation mask
        valid = (~np.isnan(el_row)) & (~np.isnan(az_row)) & (el_row >= el_mask_r)
        n_valid = int(np.sum(valid))
        nsat_out[ti] = n_valid
        if n_valid < 4:
            continue
        el_v  = el_row[valid]
        az_v  = az_row[valid]
        cosel = np.cos(el_v)
        # Matriks desain H: [cosel*sin(az), cosel*cos(az), sin(el), 1]
        H = np.column_stack([
            cosel * np.sin(az_v),
            cosel * np.cos(az_v),
            np.sin(el_v),
            np.ones(n_valid),
        ])
        try:
            Q = np.linalg.inv(H.T @ H)
        except np.linalg.LinAlgError:
            continue
        qe, qn, qu, qt = Q[0,0], Q[1,1], Q[2,2], Q[3,3]
        gdop_out[ti] = np.sqrt(max(qe + qn + qu + qt, 0.0))
        pdop_out[ti] = np.sqrt(max(qe + qn + qu,      0.0))
        hdop_out[ti] = np.sqrt(max(qe + qn,            0.0))
        vdop_out[ti] = np.sqrt(max(qu,                 0.0))

    # Ganti 0.0 dengan NaN (epoch tanpa cukup SV)
    for arr in (gdop_out, pdop_out, hdop_out, vdop_out):
        arr[arr == 0.0] = np.nan

    return (
        np.array(times_sub, dtype=object),
        gdop_out, pdop_out, hdop_out, vdop_out,
        nsat_out,
    )


# ============================================================
# 9. HELPER – tanggal & stasiun dari base_key
# ============================================================
def parse_key_info(base_key):
    date_match = re.search(r'_(\d{8})$', base_key)
    date_str   = date_match.group(1) if date_match else ""
    try:
        date_fmt = datetime.strptime(date_str, "%Y%m%d").strftime("%d %B %Y")
    except Exception:
        date_fmt = date_str
    station = base_key.split('_')[0] if '_' in base_key else base_key
    return station, date_fmt


# ============================================================
# 10a. PLOT – SKY PLOT
# ============================================================
def plot_sky(base_key, df_ele, df_azi, sats_teqc, sky_dir):
    # ----------------------------------------------------------------
    # Proyeksi POLAR matplotlib:
    #   theta = azimuth (rad), 0=Utara, searah jarum jam
    #   r     = 90 - elevasi  → pusat = zenith, tepi = horizon
    # Proyeksi ini identik dengan tampilan RTKLIB/GNSS viewer:
    # trail orbit yang melengkung busur alami, bukan garis lurus.
    # ----------------------------------------------------------------
    import matplotlib.patches as mpatches

    station, date_fmt = parse_key_info(base_key)

    fig = plt.figure(figsize=(9, 10), dpi=150)
    fig.patch.set_facecolor('white')

    # Polar axes: theta=0 di atas (Utara), arah searah jarum jam
    ax = fig.add_subplot(111, projection='polar')
    ax.set_theta_zero_location('N')   # 0° = Utara
    ax.set_theta_direction(-1)        # searah jarum jam

    # Sumbu r: 0 (zenith/pusat) sampai 90 (horizon/tepi)
    ax.set_rlim(0, 90)
    ax.set_yticks([0, 15, 30, 45, 60, 75, 90])
    ax.set_yticklabels(['', '75°', '60°', '45°', '30°', '15°', '0°'],
                       fontsize=7, color='#555555')

    # Label azimuth N/NE/E/...
    ax.set_xticks(np.radians([0, 45, 90, 135, 180, 225, 270, 315]))
    ax.set_xticklabels(['N', 'NE', 'E', 'SE', 'S', 'SW', 'W', 'NW'],
                       fontsize=8, fontweight='normal', color='#333333')

    ax.set_facecolor('white')
    ax.grid(color=COLOR_GRID, linestyle='--', linewidth=0.6, alpha=0.8)
    ax.tick_params(pad=6)

    # Gap threshold
    GAP_THRESHOLD_SKY = 600  # detik

    legend_entries = {}
    placed_labels  = []
    LABEL_MIN_DIST = 0.12  # radian — jarak minimum antar label di sumbu theta

    if df_ele is not None and df_azi is not None:
        for sat in sats_teqc:
            if sat not in df_ele.columns or sat not in df_azi.columns:
                continue
            mask = df_ele[sat].notna() & df_azi[sat].notna()
            if not mask.any():
                continue

            color        = GNSS_COLORS.get(sat[0], '#888888')
            masked_index = df_ele.index[mask]
            t_sec_sv     = np.array([pd.Timestamp(t).timestamp() for t in masked_index])
            azi_vals     = np.radians(df_azi.loc[mask, sat].values)   # theta
            ele_vals     = df_ele.loc[mask, sat].values                # derajat
            r_vals       = 90.0 - ele_vals                             # r: 0=zenith, 90=horizon

            # Gap handling
            if len(t_sec_sv) >= 2:
                gaps = np.where(np.diff(t_sec_sv) > GAP_THRESHOLD_SKY)[0]
                segs = np.split(np.arange(len(t_sec_sv)), gaps + 1)
            else:
                segs = [np.arange(len(t_sec_sv))]

            line = None
            for seg in segs:
                if len(seg) == 0:
                    continue
                if len(seg) == 1:
                    line, = ax.plot(azi_vals[seg], r_vals[seg],
                                    marker='.', markersize=3,
                                    color=color, alpha=0.85,
                                    linestyle='none', zorder=3)
                else:
                    line, = ax.plot(azi_vals[seg], r_vals[seg],
                                    color=color, alpha=0.85,
                                    linewidth=1.6, zorder=3)

            if line is not None and sat[0] not in legend_entries:
                legend_entries[sat[0]] = line

            # Label SV di posisi elevasi minimum (paling dekat horizon = r terbesar)
            max_r_idx = int(np.argmax(r_vals))
            laz = azi_vals[max_r_idx]
            lr  = r_vals[max_r_idx]

            # Collision detection di ruang (theta, r) — cek jarak Euclidean
            too_close = any(
                np.hypot(laz - pa, lr - pr) < LABEL_MIN_DIST * 90
                for pa, pr in placed_labels
            )
            if not too_close:
                ax.text(laz, lr + 3, sat,
                        fontsize=6, color='black', fontweight='bold',
                        ha='center', va='bottom', zorder=6)
                placed_labels.append((laz, lr))

    # Legenda
    if legend_entries:
        patches = [mpatches.Patch(color=GNSS_COLORS.get(k, '#888888'),
                                  label=GNSS_NAMES.get(k, k))
                   for k in sorted(legend_entries.keys())]
        ax.legend(handles=patches, loc='lower center',
                  bbox_to_anchor=(0.5, -0.12), ncol=len(patches),
                  fontsize=8, frameon=True, facecolor='white', edgecolor='#aaaaaa')

    ax.set_title(
        f"Sky Plot\n{station}  ·",
        fontsize=11, fontweight='bold', color='#222222', pad=20
    )

    out = os.path.join(sky_dir, f"{base_key}_skyplot.png")
    plt.savefig(out, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()
    print(f"  [PLOT] Sky Plot → {out}")


# ============================================================
# 10b. PLOT – SATELLITE SIGNAL VISIBILITY
# ============================================================
def plot_visibility(base_key, vis, times, sats_rnx, vis_dir):
    if not sats_rnx or len(times) == 0:
        print(f"  [PLOT] Visibility: tidak ada data, dilewati.")
        return

    station, date_fmt = parse_key_info(base_key)
    sats_ordered = sorted(sats_rnx, key=sat_sort_key)
    n = len(sats_ordered)

    fig_h = max(6, n * 0.28 + 2)
    fig, ax = plt.subplots(figsize=(14, fig_h), dpi=150)
    fig.patch.set_facecolor('white')
    ax.set_facecolor('white')

    t_dt = pd.to_datetime(times)

    for i, sv in enumerate(sats_ordered):
        if sv not in vis:
            continue
        mask = vis[sv]
        if not np.any(mask):
            continue
        color = GNSS_COLORS.get(sv[0], "#888888")
        ax.scatter(t_dt[mask], np.full(mask.sum(), i),
                   marker='|', s=40, linewidths=1.5,
                   color=color, alpha=0.9)

    ax.set_yticks(range(n))
    ax.set_yticklabels(sats_ordered, fontsize=7, fontfamily='monospace')
    ax.set_ylim(-1, n)
    ax.invert_yaxis()

    ax.xaxis.set_major_formatter(mdates.DateFormatter("%H:%M"))
    ax.xaxis.set_major_locator(mdates.HourLocator(interval=2))
    plt.setp(ax.get_xticklabels(), fontsize=8, rotation=0)

    ax.set_xlabel("Waktu (GPST)", fontsize=9)
    ax.set_title(
        f"Satellite Signal Visibility  ·  {station}  ·  {date_fmt}",
        fontsize=11, fontweight='bold', color='#222222'
    )
    ax.grid(True, axis='x', linestyle=':', linewidth=0.6, color=COLOR_GRID, alpha=0.8)

    prev_sys = None
    for i, sv in enumerate(sats_ordered):
        sys_id = sv[0]
        if prev_sys is not None and sys_id != prev_sys:
            ax.axhline(i - 0.5, color='#999999', linewidth=0.8, linestyle='--')
        prev_sys = sys_id

    import matplotlib.patches as mpatches
    seen = {}
    for sv in sats_ordered:
        s = sv[0]
        if s not in seen:
            seen[s] = GNSS_COLORS.get(s, "#888888")
    patches = [mpatches.Patch(color=c, label=GNSS_NAMES.get(k, k))
               for k, c in sorted(seen.items())]
    ax.legend(handles=patches, loc='lower right', fontsize=8,
              frameon=True, facecolor='white', edgecolor='#aaaaaa', ncol=2)

    for sp in ax.spines.values():
        sp.set_edgecolor(COLOR_GRID)

    plt.tight_layout()
    out = os.path.join(vis_dir, f"{base_key}_visibility.png")
    plt.savefig(out, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()
    print(f"  [PLOT] Visibility → {out}")


# ============================================================
# 10c. PLOT – DOP  (satu sumbu Y tunggal, persis seperti RTKLIB)
#
#  RTKLIB menggunakan SATU sumbu Y (rentang 0–30) untuk keduanya:
#    - NSAT scatter titik hijau  → nilainya ~8–25, tampil di atas
#    - DOP  scatter titik warna  → nilainya ~1–5,  tampil di bawah
#  Tidak ada twinx — kedua data di-plot pada koordinat Y yang sama.
#  Sumbu X: Waktu (GPST) HH:MM setiap 2 jam.
# ============================================================
def plot_dop(base_key, times, gdop, pdop, hdop, vdop, nsat, dop_dir):
    if len(times) == 0 or len(gdop) == 0:
        print(f"  [PLOT] DOP: tidak ada data, dilewati.")
        return

    MAX_DOP_PLOT = 30.0
    SCATTER_S    = 3.0    # ukuran titik scatter
    SCATTER_A    = 0.9

    station, date_fmt = parse_key_info(base_key)
    t_dt  = pd.to_datetime(times)

    fig, ax = plt.subplots(figsize=(16, 6), dpi=150)
    fig.patch.set_facecolor('white')
    ax.set_facecolor('white')

    # ---- Tentukan batas Y: berdasarkan nilai DOP saja (tanpa NSAT) ----
    all_dop = np.concatenate([
        v for v in (gdop, pdop, hdop, vdop)
        if v is not None and len(v) > 0
    ])
    valid_dop = all_dop[(~np.isnan(all_dop)) & (all_dop > 0) & (all_dop < MAX_DOP_PLOT)]
    dop_max   = float(np.nanmax(valid_dop)) if len(valid_dop) > 0 else 10.0
    y_max     = max(10.0, np.ceil(dop_max) + 2)
    ax.set_ylim(0, y_max)

    # ---- Plot DOP (titik warna, nilai ~1–5) ----
    # Warna mengikuti RTKLIB: GDOP=kuning, PDOP=magenta, HDOP=biru, VDOP=biru tua
    DOP_STYLES = [
        (gdop, '#f1c40f', 'GDOP'),
        (pdop, '#e91e8c', 'PDOP'),
        (hdop, '#3498db', 'HDOP'),
        (vdop, '#1a5276', 'VDOP'),
    ]
    for arr, color, label in DOP_STYLES:
        mask = (~np.isnan(arr)) & (arr < MAX_DOP_PLOT) & (arr > 0)
        if mask.any():
            ax.scatter(t_dt[mask], arr[mask], s=SCATTER_S, color=color,
                       linewidths=0, alpha=SCATTER_A, zorder=3, label=label)

    # ---- Sumbu Y ----
    ax.set_ylabel("DOP",
                  fontsize=15, fontweight='bold', color='black')
    ax.yaxis.set_major_locator(plt.MultipleLocator(1))
    plt.setp(ax.get_yticklabels(), fontsize=14, fontweight='bold', color='black')

    # ---- Grid ----
    ax.grid(True, linestyle=':', linewidth=0.6, color=COLOR_GRID, alpha=0.8, zorder=1)

    # ---- Judul ----
    ax.set_title(
        f"Dilution of Precision (DOP)  ·  {station}  ·  {date_fmt}",
        fontsize=16, fontweight='bold', color='#222222', pad=12
    )

    # ---- Statistik AVE / N (pojok kiri atas, seperti RTKLIB) ----
    n_total = len(t_dt)
    def safe_mean(arr):
        v = arr[(~np.isnan(arr)) & (arr > 0) & (arr < MAX_DOP_PLOT)]
        return float(np.mean(v)) if len(v) > 0 else 0.0
    def safe_count(arr):
        return int(np.sum((~np.isnan(arr)) & (arr > 0) & (arr < MAX_DOP_PLOT)))

    ave  = [safe_mean(a)  for a in (gdop, pdop, hdop, vdop)]
    ndop = [safe_count(a) for a in (gdop, pdop, hdop, vdop)]
    pct  = [nd * 100.0 / n_total if n_total > 0 else 0.0 for nd in ndop]
    stats1 = (f"AVE  GDOP:{ave[0]:.1f}  PDOP:{ave[1]:.1f}  "
              f"HDOP:{ave[2]:.1f}  VDOP:{ave[3]:.1f}")
    stats2 = (f"N  GDOP:{ndop[0]}({pct[0]:.1f}%)  PDOP:{ndop[1]}({pct[1]:.1f}%)  "
              f"HDOP:{ndop[2]}({pct[2]:.1f}%)  VDOP:{ndop[3]}({pct[3]:.1f}%)")
    ax.text(0.005, 0.98, stats1 + '\n' + stats2,
            transform=ax.transAxes,
            fontsize=10, va='top', ha='left', color='#222222',
            bbox=dict(boxstyle='round,pad=0.3', facecolor='white',
                      edgecolor='#cccccc', alpha=0.90))

    # ---- Legend (GDOP + PDOP + HDOP + VDOP) pojok kanan atas ----
    from matplotlib.lines import Line2D
    legend_handles = [
        Line2D([0], [0], marker='o', color='w', markerfacecolor='#f1c40f',
               markersize=8, label='GDOP'),
        Line2D([0], [0], marker='o', color='w', markerfacecolor='#e91e8c',
               markersize=8, label='PDOP'),
        Line2D([0], [0], marker='o', color='w', markerfacecolor='#3498db',
               markersize=8, label='HDOP'),
        Line2D([0], [0], marker='o', color='w', markerfacecolor='#1a5276',
               markersize=8, label='VDOP'),
    ]
    ax.legend(handles=legend_handles, loc='upper right', fontsize=12,
              frameon=True, facecolor='white', edgecolor='#aaaaaa',
              ncol=4, markerscale=1.2)

    # ---- Sumbu X ----
    ax.set_xlabel("Waktu (GPST)", fontsize=15, fontweight='bold')
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%H:%M"))
    ax.xaxis.set_major_locator(mdates.HourLocator(interval=2))
    plt.setp(ax.get_xticklabels(), fontsize=14, fontweight='bold', rotation=0)

    for sp in ax.spines.values():
        sp.set_edgecolor(COLOR_GRID)

    plt.tight_layout()
    out = os.path.join(dop_dir, f"{base_key}_dop.png")
    plt.savefig(out, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()
    print(f"  [PLOT] DOP → {out}")


# ============================================================
# 10d. PLOT – SNR
#
#  Layout 2-panel:
#   Panel 1 (atas)  : SNR (dBHz) — scatter titik berwarna per ambang batas
#   Panel 2 (bawah) : Elevasi (°) per satelit — garis berwarna unik per SV
# ============================================================
def plot_snr(base_key, df_snr, sats_snr, snr_dir,
             df_ele=None, df_azi=None, sats_ele=None,
             df_mp=None, sats_mp=None):
    if df_snr is None or df_snr.empty:
        print(f"  [PLOT] SNR: tidak ada data .sn1, dilewati.")
        return

    station, date_fmt = parse_key_info(base_key)
    has_ele = (df_ele is not None and not df_ele.empty)

    t_all = pd.to_datetime(df_snr.index)
    t_min = t_all.min()
    t_max = t_all.max()

    fig = plt.figure(figsize=(16, 8), dpi=150)
    fig.patch.set_facecolor('white')
    gs  = gridspec.GridSpec(2, 1, figure=fig,
                            height_ratios=[2, 1.5],
                            hspace=0.08)

    ax_snr = fig.add_subplot(gs[0])
    ax_ele = fig.add_subplot(gs[1], sharex=ax_snr)

    for ax in [ax_snr, ax_ele]:
        ax.set_facecolor('white')
        ax.grid(True, linestyle=':', linewidth=0.5, color=COLOR_GRID, alpha=0.8)
        for sp in ax.spines.values():
            sp.set_edgecolor(COLOR_GRID)

    def snr_color(val):
        if   val >= 45: return SNR_COLORS[0]
        elif val >= 40: return SNR_COLORS[1]
        elif val >= 35: return SNR_COLORS[2]
        elif val >= 30: return SNR_COLORS[3]
        elif val >= 25: return SNR_COLORS[4]
        else:           return SNR_COLORS[5]

    # Panel 1: SNR
    ax_snr.set_ylabel("SNR (dBHz)", fontsize=9, color='black')
    ax_snr.set_ylim(0, 60)
    ax_snr.yaxis.set_major_locator(plt.MultipleLocator(10))
    ax_snr.set_title(
        f"SNR  ·  {station}  ·  {date_fmt}",
        fontsize=11, fontweight='bold', color='#222222', pad=8
    )

    for sv in sats_snr:
        if sv not in df_snr.columns:
            continue
        col = df_snr[sv].dropna()
        if col.empty:
            continue
        t_sv     = pd.to_datetime(col.index)
        vals     = col.values
        colors_pt = [snr_color(v) for v in vals]
        ax_snr.scatter(t_sv, vals, c=colors_pt, s=1.0, linewidths=0,
                       alpha=0.85, zorder=2)

    import matplotlib.patches as mpatches
    snr_labels  = ['>=45', '>=40', '>=35', '>=30', '>=25', '<25']
    snr_patches = [mpatches.Patch(color=c, label=l)
                   for c, l in zip(SNR_COLORS, snr_labels)]
    ax_snr.legend(
        handles=snr_patches,
        title="SNR =",
        title_fontsize=8,
        loc='lower center',
        bbox_to_anchor=(0.5, -0.02),
        ncol=len(snr_patches),
        fontsize=8,
        frameon=True,
        facecolor='white',
        edgecolor=COLOR_GRID,
        handlelength=1.2,
    )
    plt.setp(ax_snr.get_xticklabels(), visible=False)

    # Panel 2: Elevasi
    ax_ele.set_ylim(-10, 90)
    ax_ele.yaxis.set_major_locator(plt.MultipleLocator(15))
    ax_ele.text(0.005, 0.97, "Elevation (°)", transform=ax_ele.transAxes,
                fontsize=8, va='top', ha='left', color='black')

    GAP_THRESHOLD = 300  # detik

    _sat_palette = [
        '#e6194b', '#3cb44b', '#4363d8', '#f58231', '#911eb4',
        '#42d4f4', '#f032e6', '#469990', '#9A6324', '#800000',
        '#808000', '#000075', '#e67e22', '#3498db', '#2ecc71',
        '#9b59b6', '#1abc9c', '#f1c40f', '#e74c3c', '#34495e',
        '#a9a9a9', '#bfef45', '#dcbeff', '#aaffc3', '#ffd8b1',
        '#fabed4', '#fffac8', '#000000', '#c0392b', '#16a085',
    ]

    if has_ele:
        sats_to_plot = sats_ele or sats_snr
        _color_map = {}
        _ci = 0
        for sv in sorted(sats_to_plot, key=sat_sort_key):
            if sv not in _color_map:
                _color_map[sv] = _sat_palette[_ci % len(_sat_palette)]
                _ci += 1

        for sv in sats_to_plot:
            if sv not in df_ele.columns:
                continue
            col_e = df_ele[sv].dropna()
            if col_e.empty:
                continue
            t_e   = pd.to_datetime(col_e.index)
            vals  = col_e.values
            color = _color_map.get(sv, GNSS_COLORS.get(sv[0], "#888888"))

            t_sec = np.array([t.timestamp() for t in t_e])
            if len(t_sec) < 2:
                ax_ele.plot(t_e, vals, color=color, linewidth=0.9, alpha=0.85)
                continue
            gaps = np.where(np.diff(t_sec) > GAP_THRESHOLD)[0]
            segs = np.split(np.arange(len(t_sec)), gaps + 1)
            for seg in segs:
                if len(seg) < 2:
                    ax_ele.plot(t_e[seg], vals[seg],
                                marker='.', ms=2, color=color,
                                linestyle='none', alpha=0.85)
                else:
                    ax_ele.plot(t_e[seg], vals[seg],
                                color=color, linewidth=0.9, alpha=0.85)
    else:
        ax_ele.text(0.5, 0.5, "Data elevasi tidak tersedia",
                    transform=ax_ele.transAxes,
                    fontsize=8, ha='center', va='center', color='#aaaaaa',
                    style='italic')

    ax_ele.xaxis.set_major_formatter(mdates.DateFormatter("%H:%M"))
    ax_ele.xaxis.set_major_locator(mdates.HourLocator(interval=1))
    plt.setp(ax_ele.get_xticklabels(), fontsize=7, rotation=0, color='black')
    ax_ele.set_xlabel("Waktu (GPST)", fontsize=9)

    ax_snr.set_xlim(t_min, t_max)
    ax_ele.set_xlim(t_min, t_max)

    out = os.path.join(snr_dir, f"{base_key}_snr.png")
    plt.savefig(out, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()
    print(f"  [PLOT] SNR → {out}")


# ============================================================
# 11. MAIN PLOT ORCHESTRATOR
# ============================================================
def make_plots(base_key, obs_path, nav_file, input_dir, teqc_dir, paths, extra_navs=None,
               need_sky=True, need_vis=True, need_dop=True, need_snr=True):
    """
    Buat grafik untuk satu base_key.
    need_sky/vis/dop/snr: jika False, plot tersebut di-skip (sudah ada di disk).
    paths : dict dari get_receiver_paths() — berisi sky_dir, vis_dir, dll.
    """
    if extra_navs is None:
        extra_navs = {}

    # Jika tidak ada satupun plot yang dibutuhkan, skip seluruh fungsi
    if not any([need_sky, need_vis, need_dop, need_snr]):
        return

    print(f"  [PLOT] Membuat grafik untuk {base_key} ...")

    ele_file = os.path.join(teqc_dir, f"{base_key}.ele")
    azi_file = os.path.join(teqc_dir, f"{base_key}.azi")
    sn1_file = os.path.join(teqc_dir, f"{base_key}.sn1")
    mp1_file = os.path.join(teqc_dir, f"{base_key}.mp1")

    df_ele, t_start, sats_teqc = parse_teqc_ele_azi(ele_file)
    df_azi, _,       _         = parse_teqc_ele_azi(azi_file)
    df_snr, _,       sats_snr  = parse_teqc_snr(sn1_file)
    df_mp,  _,       sats_mp   = parse_teqc_snr(mp1_file)

    # Hitung elevasi dari nav untuk konstellasi non-GPS (mis. GLONASS)
    nav_paths_for_ele = []
    for ext, fname in extra_navs.items():
        p = os.path.join(input_dir, fname)
        if os.path.exists(p):
            nav_paths_for_ele.append(p)

    if nav_paths_for_ele:
        EXT_SYS = {'gnav': 'R', 'rnav': 'R', 'inav': 'E', 'cnav': 'C',
                   'hnav': 'S', 'sbs': 'S', 'qnav': 'J'}
        target_sys = {EXT_SYS[e] for e in extra_navs if e in EXT_SYS}
        df_ele_nav, df_azi_nav, sats_ele_nav = compute_elevation_from_nav(
            nav_paths_for_ele, obs_path, target_systems=target_sys)
        df_ele, sats_teqc = merge_ele_dataframes(
            df_ele, sats_teqc, df_ele_nav, sats_ele_nav)
        # [v9] Merge azimuth dari nav (GLONASS) ke df_azi teqc (GPS)
        df_azi = merge_azi_dataframes(df_azi, sats_teqc, df_azi_nav, sats_ele_nav)

    obs_data             = load_obs_rinex(obs_path)
    vis, times, sats_rnx = extract_visibility(obs_data)

    # ---- Hitung DOP ----
    # Prioritas 1: compute_dop_from_teqc — pakai df_ele+df_azi teqc (sudah merged
    #   dengan elevasi nav konstellasi non-GPS). Ini akurat dan selalu tersedia
    #   selama teqc berhasil menghasilkan .ele dan .azi.
    #
    # PENTING: gunakan df_ele/df_azi GPS-only (index teqc ~81 baris, konsisten)
    # untuk DOP. Setelah merge, df_ele punya index campuran GPS+GLONASS sehingga
    # banyak epoch yang hanya punya satu konstellasi → n_valid < 4 → DOP spike.
    # DOP dari GPS teqc saja sudah akurat dan konsisten seperti versi lama.
    gps_sats_for_dop = [s for s in sats_teqc if s.startswith('G')
                        and df_ele is not None and s in df_ele.columns
                        and df_azi is not None and s in df_azi.columns]
    if gps_sats_for_dop and df_ele is not None and df_azi is not None:
        # Ambil hanya baris yang punya data GPS (index teqc asli)
        gps_mask  = df_ele[gps_sats_for_dop].notna().any(axis=1)
        df_ele_dop = df_ele.loc[gps_mask, gps_sats_for_dop]
        df_azi_dop = df_azi.reindex(df_ele_dop.index)[gps_sats_for_dop]
    else:
        df_ele_dop = df_ele
        df_azi_dop = df_azi

    dop_times, dop_gdop, dop_pdop, dop_hdop, dop_vdop, dop_nsat = \
        compute_dop_from_teqc(df_ele_dop, df_azi_dop, gps_sats_for_dop or sats_teqc)

    # Forward-fill DOP ke seluruh epoch obs agar rapat seperti RTKLIB.
    # df_ele/.azi dari teqc hanya berisi data per ~30 detik; dengan reindex
    # ke timestamps obs (1 detik) lalu ffill, setiap epoch obs mendapat nilai
    # DOP dari epoch teqc terdekat sebelumnya — identik dengan perilaku RTKLIB.
    # obs_ts diambil langsung dari obs_data (lebih reliable daripada 'times'
    # dari extract_visibility yang bisa kosong jika OBS gagal load sebagian).
    _obs_times_raw = (obs_data.time.values
                      if obs_data is not None and hasattr(obs_data, 'time')
                      else times)
    if len(dop_times) > 0 and len(_obs_times_raw) > 0:
        obs_ts = pd.to_datetime(_obs_times_raw)
        df_dop = pd.DataFrame({
            'gdop': dop_gdop, 'pdop': dop_pdop,
            'hdop': dop_hdop, 'vdop': dop_vdop,
            'nsat': dop_nsat,
        }, index=pd.to_datetime(dop_times))
        df_dop = df_dop[~df_dop.index.duplicated(keep='first')].sort_index()
        df_dop = df_dop.reindex(df_dop.index.union(obs_ts)).ffill().reindex(obs_ts)
        dop_times = df_dop.index.to_numpy()
        dop_gdop  = df_dop['gdop'].to_numpy()
        dop_pdop  = df_dop['pdop'].to_numpy()
        dop_hdop  = df_dop['hdop'].to_numpy()
        dop_vdop  = df_dop['vdop'].to_numpy()
        dop_nsat  = df_dop['nsat'].to_numpy()
        print(f"  [DOP] ffill OK: {df_dop['gdop'].notna().sum()} / "
              f"{len(obs_ts)} epoch terisi")

    # Prioritas 2 (fallback): jika .ele/.azi tidak ada atau kosong,
    #   hitung NSAT dari visibility RINEX dengan filter elevasi teqc (mask 10°),
    #   lalu estimasi DOP via dop_model.
    if len(dop_times) == 0 and len(times) > 0 and len(sats_rnx) > 0:
        print("  [DOP] Fallback ke dop_model (df_ele tidak tersedia).")
        EL_MASK_DEG  = 10.0
        has_ele_data = (df_ele is not None and not df_ele.empty)
        nsat_list    = []
        for i, t64 in enumerate(times):
            t_pd  = pd.Timestamp(t64)
            count = 0
            for sv in sats_rnx:
                if not vis[sv][i]:
                    continue
                if has_ele_data and sv in df_ele.columns:
                    idx    = df_ele.index.get_indexer([t_pd], method='nearest')[0]
                    el_val = df_ele.iloc[idx][sv] if idx >= 0 else np.nan
                    if not np.isnan(el_val) and el_val >= EL_MASK_DEG:
                        count += 1
                else:
                    count += 1
            nsat_list.append(count)
        nsat_arr  = np.array(nsat_list, dtype=float)
        dop_gdop, dop_pdop, dop_hdop = dop_model(nsat_arr, times)
        dop_times = times
        dop_vdop  = dop_hdop * 0.8
        dop_nsat  = nsat_arr

    # Buat plot yang dibutuhkan saja (partial reprocess)
    if need_sky:
        plot_sky(base_key, df_ele, df_azi, sats_teqc,
                 sky_dir=paths["sky_dir"])
    if need_vis:
        plot_visibility(base_key, vis, times, sats_rnx,
                        vis_dir=paths["vis_dir"])
    if need_dop:
        plot_dop(base_key, dop_times, dop_gdop, dop_pdop, dop_hdop, dop_vdop, dop_nsat,
                 dop_dir=paths["dop_dir"])
    if need_snr:
        plot_snr(base_key, df_snr, sats_snr,
                 snr_dir=paths["snr_dir"],
                 df_ele=df_ele, df_azi=df_azi, sats_ele=sats_teqc,
                 df_mp=df_mp, sats_mp=sats_mp)

    # Bebaskan memori secara eksplisit setelah semua plot selesai
    plt.close('all')
    try:
        del obs_data
    except NameError:
        pass
    try:
        del df_ele_nav
    except NameError:
        pass
    import gc
    gc.collect()


# ============================================================
# 12. PROSES SATU PASANG FILE
# ============================================================
# ============================================================
# LOGGING — JSON + XLSX
# ============================================================

_LOG_COLUMNS = [
    "timestamp", "receiver", "base_key", "tanggal", "sky", "vis", "dop", "snr",
    "status", "mode", "durasi_detik", "catatan"
]
_LOG_HDR_FILL  = PatternFill("solid", fgColor="2E75B6")
_LOG_HDR_FONT  = Font(bold=True, color="FFFFFF")
_LOG_ALT_FILL  = PatternFill("solid", fgColor="DCE6F1")
_log_lock      = threading.Lock()


def _write_log(record: dict):
    """
    Tulis satu record ke log JSON dan XLSX.
    Thread-safe via _log_lock.
    record: dict dengan key sesuai _LOG_COLUMNS.
    """
    os.makedirs(LOG_DIR, exist_ok=True)
    with _log_lock:
        # ── JSON ─────────────────────────────────────────────────
        records = []
        if os.path.exists(LOG_JSON):
            try:
                with open(LOG_JSON, 'r', encoding='utf-8') as f:
                    records = json.load(f)
                    if not isinstance(records, list):
                        records = []
            except Exception:
                records = []
        records.append(record)
        with open(LOG_JSON, 'w', encoding='utf-8') as f:
            json.dump(records, f, ensure_ascii=False, indent=2, default=str)

        # ── XLSX ─────────────────────────────────────────────────
        if os.path.exists(LOG_XLSX):
            try:
                wb = openpyxl.load_workbook(LOG_XLSX)
                ws = wb.active
            except Exception:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Log Grafik QC"
                for ci, col in enumerate(_LOG_COLUMNS, 1):
                    cell = ws.cell(row=1, column=ci, value=col)
                    cell.fill = _LOG_HDR_FILL
                    cell.font = _LOG_HDR_FONT
                    cell.alignment = Alignment(horizontal="center")
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Log Grafik QC"
            for ci, col in enumerate(_LOG_COLUMNS, 1):
                cell = ws.cell(row=1, column=ci, value=col)
                cell.fill = _LOG_HDR_FILL
                cell.font = _LOG_HDR_FONT
                cell.alignment = Alignment(horizontal="center")

        row_idx = ws.max_row + 1
        fill    = _LOG_ALT_FILL if row_idx % 2 == 0 else PatternFill()
        for ci, col in enumerate(_LOG_COLUMNS, 1):
            cell = ws.cell(row=row_idx, column=ci, value=str(record.get(col, '')))
            cell.fill = fill

        for ci, col in enumerate(_LOG_COLUMNS, 1):
            ws.column_dimensions[get_column_letter(ci)].width = max(
                len(col) + 4,
                ws.column_dimensions[get_column_letter(ci)].width or 0
            )
        wb.save(LOG_XLSX)


def _extract_date(base_key):
    """Ekstrak tanggal dari base_key untuk log."""
    # Format lama: KPA_20260601
    m = re.search(r'_(\d{8})$', base_key)
    if m:
        return m.group(1)
    # Format baru RINEX 2.11: KPPA1520.26 → DOY 152, tahun 2026
    m2 = re.match(r'[A-Z0-9]{4}(\d{3})[0-9a-x]\.(\d{2})$', base_key, re.IGNORECASE)
    if m2:
        doy = int(m2.group(1))
        yy  = int(m2.group(2))
        year = 2000 + yy if yy < 80 else 1900 + yy
        try:
            from datetime import date
            d = date(year, 1, 1) + timedelta(days=doy - 1)
            return d.strftime('%Y%m%d')
        except Exception:
            pass
    return base_key


def process_pair(base_key, obs_file, nav_file, last_signatures,
                 input_dir, teqc_dir, paths, extra_navs=None):
    obs_path = os.path.join(input_dir, obs_file)
    nav_path = os.path.join(input_dir, nav_file)

    if not os.path.exists(obs_path):
        print(f"  [SKIP] File tidak ditemukan: {obs_file}")
        return
    if not os.path.exists(nav_path):
        print(f"  [SKIP] File tidak ditemukan: {nav_file}")
        return

    receiver_id = os.path.basename(input_dir)
    sig_key     = f"{receiver_id}/{base_key}"
    sig         = (os.path.getsize(obs_path), os.path.getsize(nav_path))

    sky_path = os.path.join(paths["sky_dir"], f"{base_key}_skyplot.png")
    vis_path = os.path.join(paths["vis_dir"], f"{base_key}_visibility.png")
    dop_path = os.path.join(paths["dop_dir"], f"{base_key}_dop.png")
    snr_path = os.path.join(paths["snr_dir"], f"{base_key}_snr.png")

    need_sky = not os.path.exists(sky_path)
    need_vis = not os.path.exists(vis_path)
    need_dop = not os.path.exists(dop_path)
    need_snr = not os.path.exists(snr_path)

    if not any([need_sky, need_vis, need_dop, need_snr]):
        last_signatures[sig_key] = sig
        _write_log({
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "receiver": receiver_id, "base_key": base_key,
            "tanggal": _extract_date(base_key),
            "sky": "ada", "vis": "ada", "dop": "ada", "snr": "ada",
            "status": "sudah ada", "mode": "-", "durasi_detik": 0, "catatan": "",
        })
        return

    last_signatures[sig_key] = sig
    ts_start = time.time()

    ts = datetime.now().strftime('%H:%M:%S')
    missing = [n for n, f in [("sky", need_sky), ("vis", need_vis),
                               ("dop", need_dop), ("snr", need_snr)] if f]
    print(f"\n[{ts}] Memproses: {sig_key}  [plot yang dibutuhkan: {missing}]")

    is_brn            = (receiver_id == "BRN")
    obs_path_used     = obs_path
    decompressed_path = None
    sorted_copy_path  = None
    mode_used         = "normal"
    catatan           = ""

    # ── BRN: decompress + sort + teqc + COMPACT3 plots ─────────────────
    if is_brn:
        decompressed_path = _decompress_crinex(obs_path)
        if decompressed_path is None:
            print(f"  [SKIP] Gagal decompress CRINEX: {obs_file}")
            _write_log({
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "receiver": receiver_id, "base_key": base_key,
                "tanggal": _extract_date(base_key),
                "sky": "gagal", "vis": "gagal", "dop": "gagal", "snr": "gagal",
                "status": "gagal", "mode": "brn",
                "durasi_detik": round(time.time() - ts_start, 1),
                "catatan": "crx2rnx gagal",
            })
            return
        print(f"  [CRX2RNX] Decompress OK → {os.path.basename(decompressed_path)}")
        first_dt = _sort_rinex_obs_epochs(decompressed_path)
        obs_path_used = decompressed_path

        work_dir = os.path.join(teqc_dir, base_key)
        os.makedirs(work_dir, exist_ok=True)

        obs_local  = os.path.join(work_dir, os.path.basename(decompressed_path))
        nav_local  = None
        gnav_local = None

        shutil.copy2(decompressed_path, obs_local)

        if nav_file:
            nav_src = os.path.join(input_dir, nav_file)
            if os.path.exists(nav_src):
                nav_local = os.path.join(work_dir, nav_file)
                shutil.copy2(nav_src, nav_local)

        gnav_file = (extra_navs or {}).get('gnav')
        if gnav_file:
            gnav_src = os.path.join(input_dir, gnav_file)
            if os.path.exists(gnav_src):
                gnav_local = os.path.join(work_dir, gnav_file)
                shutil.copy2(gnav_src, gnav_local)
                _filter_gnav_invalid_slots(gnav_local)

        _run_teqc_brn(base_key, obs_local, nav_local, gnav_local, work_dir,
                      first_dt=first_dt)

        # Hapus obs local setelah teqc
        if obs_local and os.path.exists(obs_local):
            try:
                os.remove(obs_local)
            except Exception:
                pass

        try:
            results = _make_plots_compact3(
                base_key, work_dir, paths,
                need_sky, need_vis, need_dop, need_snr,
                obs_local=obs_local,
            )
            mode_used = "brn"
        except Exception as e:
            print(f"  [ERROR] BRN plot gagal: {e}")
            results = {'sky': False, 'vis': False, 'dop': False, 'snr': False}
            catatan = str(e)[:200]

        _cleanup_crinex_temp(decompressed_path)
        if any(results.values()):
            _cleanup_teqc_cache(work_dir)

        durasi = round(time.time() - ts_start, 1)
        _need  = {'sky': need_sky, 'vis': need_vis, 'dop': need_dop, 'snr': need_snr}
        _write_log({
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "receiver": receiver_id, "base_key": base_key,
            "tanggal": _extract_date(base_key),
            "sky":  "ok" if results.get('sky') else ("skip" if not _need['sky'] else "gagal"),
            "vis":  "ok" if results.get('vis') else ("skip" if not _need['vis'] else "gagal"),
            "dop":  "ok" if results.get('dop') else ("skip" if not _need['dop'] else "gagal"),
            "snr":  "ok" if results.get('snr') else ("skip" if not _need['snr'] else "gagal"),
            "status": "sukses" if any(results.values()) else "gagal",
            "mode": mode_used, "durasi_detik": durasi, "catatan": catatan,
        })
        return

    # ── KPA/OMG: normal mode dengan fallback ke COMPACT3 ───────────────
    results = {'sky': False, 'vis': False, 'dop': False, 'snr': False}
    try:
        run_teqc(base_key, obs_file, nav_file,
                 input_dir=input_dir, teqc_dir=teqc_dir,
                 extra_navs=extra_navs)
        make_plots(base_key, obs_path, nav_file,
                   input_dir=input_dir, teqc_dir=teqc_dir,
                   paths=paths, extra_navs=extra_navs,
                   need_sky=need_sky, need_vis=need_vis,
                   need_dop=need_dop, need_snr=need_snr)
        mode_used = "normal"
        results = {
            'sky': os.path.exists(sky_path),
            'vis': os.path.exists(vis_path),
            'dop': os.path.exists(dop_path),
            'snr': os.path.exists(snr_path),
        }
    except Exception as e:
        print(f"  [WARN] Normal mode gagal: {e}")
        catatan = f"normal error: {str(e)[:150]}"

    # Fallback ke COMPACT3 untuk plot yang masih gagal
    _need = {'sky': need_sky, 'vis': need_vis, 'dop': need_dop, 'snr': need_snr}
    failed_plots = [k for k in ('sky', 'vis', 'dop', 'snr')
                    if _need[k] and not results[k]]

    if failed_plots:
        print(f"  [FALLBACK] Plot gagal: {failed_plots} — coba mode COMPACT3 ...")
        catatan += f" | fallback: {failed_plots}"
        mode_used = "fallback"
        try:
            sorted_copy_path = _make_sorted_copy(obs_path)
            fb_results = _make_plots_compact3(
                base_key, teqc_dir, paths,
                need_sky='sky' in failed_plots,
                need_vis='vis' in failed_plots,
                need_dop='dop' in failed_plots,
                need_snr='snr' in failed_plots,
            )
            for k in failed_plots:
                if fb_results.get(k):
                    results[k] = True
        except Exception as e2:
            print(f"  [ERROR] Fallback gagal: {e2}")
            catatan += f" | fb error: {str(e2)[:80]}"
        finally:
            if sorted_copy_path and os.path.exists(sorted_copy_path):
                try:
                    os.remove(sorted_copy_path)
                except Exception:
                    pass

    if any(results.values()):
        _cleanup_teqc_cache(teqc_dir)

    durasi = round(time.time() - ts_start, 1)
    _write_log({
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "receiver": receiver_id, "base_key": base_key,
        "tanggal": _extract_date(base_key),
        "sky":  "ok" if results.get('sky') else ("skip" if not _need['sky'] else "gagal"),
        "vis":  "ok" if results.get('vis') else ("skip" if not _need['vis'] else "gagal"),
        "dop":  "ok" if results.get('dop') else ("skip" if not _need['dop'] else "gagal"),
        "snr":  "ok" if results.get('snr') else ("skip" if not _need['snr'] else "gagal"),
        "status": "sukses" if any(results.values()) else "gagal",
        "mode": mode_used, "durasi_detik": durasi, "catatan": catatan,
    })


def process_all(last_signatures):
    """Proses semua pasangan file untuk semua receiver."""
    any_found = False
    for receiver in RECEIVERS:
        paths = get_receiver_paths(receiver)
        input_dir = paths["input_dir"]
        teqc_dir  = paths["teqc_dir"]

        if not os.path.isdir(input_dir):
            print(f"[SKIP] Folder {receiver} tidak ditemukan: {input_dir}")
            continue

        pairs = find_rinex_pairs(input_dir)
        if not pairs:
            print(f"[INFO] [{receiver}] Tidak ditemukan pasangan .obs/.nav.")
            continue

        any_found = True
        # Urutkan berdasarkan base_key secara leksikografis.
        # Format lama (KPA_20260601) dan baru (KPPA1520.26) keduanya
        # ter-sort dengan benar karena DOY/tanggal ada di posisi tetap.
        pairs.sort(key=lambda p: p[0])
        print(f"\n[INFO] [{receiver}] Ditemukan {len(pairs)} pasangan file "
              f"(diproses urut tanggal).")
        for base_key, obs_file, nav_file, extra_navs in pairs:
            process_pair(
                base_key, obs_file, nav_file, last_signatures,
                input_dir=input_dir, teqc_dir=teqc_dir,
                paths=paths, extra_navs=extra_navs
            )

    if not any_found:
        print("[INFO] Tidak ditemukan pasangan .obs/.nav di semua folder receiver.")


# ============================================================
# 13. WATCHDOG – MODE REAL-TIME
# ============================================================
class RinexHandler(FileSystemEventHandler):
    """
    Handler watchdog: memantau perubahan file di folder receiver.
    Debounce mencegah pemrosesan berulang saat file sedang di-copy.
    Cooldown per receiver: setelah QC satu receiver selesai, tidak akan
    trigger lagi untuk receiver yang sama dalam QC_COOLDOWN_SECONDS detik.
    """
    def __init__(self, last_signatures, delay=DEBOUNCE_DELAY):
        self.last_signatures = last_signatures
        self.delay           = delay
        self.timer           = None
        self.lock            = threading.Lock()
        # Waktu terakhir QC selesai per receiver {receiver_id: timestamp}
        self._last_qc_time: dict = {}

    def _relevant(self, path):
        ext = os.path.splitext(path)[1].lower()
        # Ekstensi standar RINEX lama
        if ext in ('.obs', '.nav', '.gnav', '.rnav', '.lnav',
                   '.cnav', '.inav', '.hnav', '.qnav', '.sbs'):
            return True
        # Ekstensi RINEX 2.11 baru: .xxo, .xxn, .xxg, .xxd (BRN), dll.
        # Format: titik + 2 digit angka + 1 huruf (misal .26o, .26n, .26d)
        if len(ext) == 4 and ext[1:3].isdigit() and ext[3].isalpha():
            return True
        return False

    def on_created(self, event):
        if not event.is_directory and self._relevant(event.src_path):
            self.schedule_process()

    def on_modified(self, event):
        if not event.is_directory and self._relevant(event.src_path):
            self.schedule_process()

    def schedule_process(self):
        with self.lock:
            if self.timer:
                self.timer.cancel()
            self.timer = threading.Timer(self.delay, self._run)
            self.timer.start()

    def _run(self):
        for receiver in RECEIVERS:
            last_t = self._last_qc_time.get(receiver, 0)
            elapsed = time.time() - last_t
            if elapsed < QC_COOLDOWN_SECONDS:
                continue

            paths     = get_receiver_paths(receiver)
            input_dir = paths["input_dir"]
            teqc_dir  = paths["teqc_dir"]

            if not os.path.isdir(input_dir):
                continue

            pairs = find_rinex_pairs(input_dir)
            if not pairs:
                continue

            pairs.sort(key=lambda p: p[0])
            print(f"\n[WATCHER] [{receiver}] Memproses {len(pairs)} pasangan ...")
            for base_key, obs_file, nav_file, extra_navs in pairs:
                # Hapus signature lama agar process_pair bisa deteksi perubahan file
                sig_key = f"{receiver}/{base_key}"
                obs_p   = os.path.join(input_dir, obs_file)
                nav_p   = os.path.join(input_dir, nav_file)
                if os.path.exists(obs_p) and os.path.exists(nav_p):
                    new_sig = (os.path.getsize(obs_p), os.path.getsize(nav_p))
                    if self.last_signatures.get(sig_key) == new_sig:
                        continue   # file tidak berubah sejak QC terakhir, skip
                    # File berubah → hapus semua plot agar di-regenerasi
                    paths_rcv = get_receiver_paths(receiver)
                    for plot_path in [
                        os.path.join(paths_rcv["sky_dir"], f"{base_key}_skyplot.png"),
                        os.path.join(paths_rcv["vis_dir"], f"{base_key}_visibility.png"),
                        os.path.join(paths_rcv["dop_dir"], f"{base_key}_dop.png"),
                        os.path.join(paths_rcv["snr_dir"], f"{base_key}_snr.png"),
                    ]:
                        if os.path.exists(plot_path):
                            os.remove(plot_path)
                process_pair(
                    base_key, obs_file, nav_file, self.last_signatures,
                    input_dir=input_dir, teqc_dir=teqc_dir,
                    paths=paths, extra_navs=extra_navs,
                )
            self._last_qc_time[receiver] = time.time()

        with self.lock:
            self.timer = None


# ============================================================
# 14. MAIN
# ============================================================
if __name__ == "__main__":
    print("=" * 60)
    print("  GNSS QC PROCESSOR  –  KPA, OMG & BRN  (plot_qc_all)")
    print("=" * 60)

    # Validasi keberadaan teqc
    if not TEQC_PATH or not os.path.isfile(TEQC_PATH):
        # Coba cari di salah satu folder input receiver
        found_teqc = None
        for receiver in RECEIVERS:
            alt = os.path.join(BASE_INPUT_DIR, receiver, "teqc")
            if os.path.isfile(alt):
                found_teqc = alt
                break
        if found_teqc:
            TEQC_PATH = found_teqc
        else:
            print("[ERROR] teqc tidak ditemukan!")
            print("  Pastikan teqc ada di PATH sistem atau di salah satu folder:")
            for r in RECEIVERS:
                print(f"  {os.path.join(BASE_INPUT_DIR, r)}")
            sys.exit(1)

    print(f"[INFO] teqc    : {TEQC_PATH}")
    setup_directories()

    last_signatures = {}

    print(f"\n[{datetime.now().strftime('%H:%M:%S')}] Pemrosesan awal ...")
    process_all(last_signatures)
    print(f"[{datetime.now().strftime('%H:%M:%S')}] Selesai. "
          f"Masuk mode real-time (Ctrl+C untuk berhenti) ...\n")

    # Daftarkan watchdog untuk setiap folder receiver
    handler  = RinexHandler(last_signatures)
    observer = Observer()
    for receiver in RECEIVERS:
        watch_dir = os.path.join(BASE_INPUT_DIR, receiver)
        if os.path.isdir(watch_dir):
            observer.schedule(handler, watch_dir, recursive=False)
            print(f"[INFO] Memantau: {watch_dir}")

    observer.start()

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        observer.stop()
        print("\n[INFO] Pemantauan dihentikan.")
    observer.join()