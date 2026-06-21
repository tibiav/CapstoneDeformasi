# -*- coding: utf-8 -*-
"""
transform_plot_v12.py

"""

from __future__ import annotations

import json
import math
import os
import subprocess
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import pandas as pd

# ─────────────────────────────────────────────
# PATH KONFIGURASI
# ─────────────────────────────────────────────
SUDO_PASSWORD    = "capstonedeformasi"
REMOTE_POS_ROOT  = Path("/home/deformasi/output/file pos")
REMOTE_OUT_ROOT  = Path("/home/deformasi/output/final")
REMOTE_DATA_DIR  = REMOTE_OUT_ROOT / "data_koordinat"
REMOTE_PLOT_DIR  = REMOTE_OUT_ROOT / "plot_24"

LOCAL_POS_CACHE  = Path("/tmp/pos_cache")
LOCAL_OUT_CACHE  = Path("/tmp/transform_out")

# [v12] BRN ditambahkan
KNOWN_RECEIVERS  = ["KPA", "OMG", "BRN"]

CORR_TYPES      = ["broadcast", "rapid", "final"]
PRIORITY_ORDER  = ["final", "rapid", "broadcast"]

TYPE_COLOR = {
    "broadcast": "#9B59B6",
    "rapid":     "#2980B9",
    "final":     "#e03030",
}

# ─────────────────────────────────────────────
# [v12] KOORDINAT REFERENSI TETAP PER RECEIVER
# Koordinat referensi dalam sistem UTM zona 48S (Easting, Northing) dan tinggi (m)
# ─────────────────────────────────────────────

# Referensi OMG: tetap per tipe koreksi (bukan dari data)
_REF_OMG = {
    "rapid":     {"E": 791036.176, "N": 9228028.6184, "U": 694.5395},
    "final":     {"E": 791036.176, "N": 9228028.6184, "U": 694.5395},
    "broadcast": {"E": 791036.179, "N": 9228028.620, "U": 694.54},
}

# KPA dan BRN: gunakan hari ke-2 (indeks 1 setelah sort ascending)
# Konstanta ini hanya dipakai saat _find_reference() dipanggil
REF_DAY_INDEX_KPA_BRN = 1   # indeks ke-1 (hari ke-2) dari records terurut


def _find_reference(receiver_id: str, records: List[Dict], corr_type: str = "") -> Optional[Dict]:
    """
    [v12] Tentukan record referensi sesuai receiver:
    - OMG : koordinat referensi tetap per tipe koreksi (bukan dari data)
    - KPA, BRN : hari ke-2 (indeks 1 dari records terurut ascending)
    Return None hanya jika records kosong.
    """
    if not records:
        return None

    if receiver_id == "OMG":
        ref = _REF_OMG.get(corr_type, _REF_OMG["final"])
        return {"E": ref["E"], "N": ref["N"], "U": ref["U"], "date_id": "FIXED"}

    # KPA dan BRN: hari ke-2
    sorted_recs = sorted(records, key=lambda r: r["date_id"])
    if len(sorted_recs) >= REF_DAY_INDEX_KPA_BRN + 1:
        return sorted_recs[REF_DAY_INDEX_KPA_BRN]
    return sorted_recs[0]   # fallback ke hari pertama jika < 2 hari


# ─────────────────────────────────────────────
# INISIALISASI FOLDER REMOTE
# ─────────────────────────────────────────────

def ensure_remote_dirs() -> None:
    """[v12] Diperluas untuk BRN. Identik v11 selain penambahan BRN."""
    import subprocess as _sp
    for d in [REMOTE_PLOT_DIR, REMOTE_DATA_DIR]:
        res = _sp.run(
            ["sudo", "-S", "mkdir", "-p", str(d)],
            input=SUDO_PASSWORD + "\n",
            capture_output=True, text=True,
        )
        if res.returncode == 0:
            print(f"[DIR] Folder tersedia: {d}")
        else:
            print(f"[WARN] Gagal membuat folder: {d} — {res.stderr.strip()}")


# ─────────────────────────────────────────────
# SUDO HELPERS (identik v11)
# ─────────────────────────────────────────────

def _sudo_run(cmd: List[str]) -> subprocess.CompletedProcess:
    return subprocess.run(
        ["sudo", "-S"] + cmd,
        input=SUDO_PASSWORD + "\n",
        capture_output=True, text=True,
    )


def _sudo_mkdir(path: Path) -> bool:
    return _sudo_run(["mkdir", "-p", str(path)]).returncode == 0


def _sudo_list_dir(path: Path) -> List[str]:
    res = _sudo_run(["ls", str(path)])
    if res.returncode != 0:
        return []
    return [l.strip() for l in res.stdout.splitlines() if l.strip()]


def _sudo_copy_to_local(src: Path, dst: Path) -> bool:
    dst.parent.mkdir(parents=True, exist_ok=True)
    res = _sudo_run(["cp", str(src), str(dst)])
    if res.returncode != 0:
        return False
    user = os.environ.get("USER", os.environ.get("LOGNAME", "capstonedeformasi"))
    _sudo_run(["chown", user, str(dst)])
    return dst.exists()


def _sudo_copy_to_remote(src: Path, dst: Path) -> bool:
    _sudo_mkdir(dst.parent)
    return _sudo_run(["cp", str(src), str(dst)]).returncode == 0


# ─────────────────────────────────────────────
# WGS84 / UTM (identik v11)
# ─────────────────────────────────────────────

_A    = 6378137.0
_F    = 1 / 298.257223563
_E_SQ = _F * (2 - _F)
_K0   = 0.9996
_ZONE = 48
_LON0 = math.radians((_ZONE - 1) * 6 - 180 + 3)


def _ecef_to_geodetic(X: float, Y: float, Z: float) -> Tuple[float, float, float]:
    e2  = _E_SQ
    p   = math.sqrt(X**2 + Y**2)
    lon = math.atan2(Y, X)
    lat = math.atan2(Z, p * (1 - e2))
    for _ in range(10):
        N   = _A / math.sqrt(1 - e2 * math.sin(lat)**2)
        h   = p / math.cos(lat) - N if abs(math.cos(lat)) > 1e-12 \
              else abs(Z) / math.sin(lat) - N * (1 - e2)
        lat = math.atan2(Z, p * (1 - e2 * N / (N + h)))
    return math.degrees(lat), math.degrees(lon), h


def _geodetic_to_utm(lat_deg: float, lon_deg: float) -> Tuple[float, float, str]:
    lat = math.radians(lat_deg)
    lon = math.radians(lon_deg)
    e2  = _E_SQ
    ep2 = e2 / (1 - e2)
    Nf  = _A / math.sqrt(1 - e2 * math.sin(lat)**2)
    T   = math.tan(lat)**2
    C   = ep2 * math.cos(lat)**2
    A_  = math.cos(lat) * (lon - _LON0)
    M   = _A * (
        (1 - e2/4 - 3*e2**2/64 - 5*e2**3/256)       * lat
        - (3*e2/8 + 3*e2**2/32 + 45*e2**3/1024)     * math.sin(2*lat)
        + (15*e2**2/256 + 45*e2**3/1024)              * math.sin(4*lat)
        - (35*e2**3/3072)                              * math.sin(6*lat)
    )
    E = _K0 * Nf * (
        A_ + (1 - T + C) * A_**3 / 6
        + (5 - 18*T + T**2 + 72*C - 58*ep2) * A_**5 / 120
    ) + 500000.0
    N = _K0 * (
        M + Nf * math.tan(lat) * (
            A_**2 / 2
            + (5 - T + 9*C + 4*C**2)               * A_**4 / 24
            + (61 - 58*T + T**2 + 600*C - 330*ep2) * A_**6 / 720
        )
    )
    if lat_deg < 0:
        N += 10_000_000.0
    return E, N, f"{_ZONE}S"


# ─────────────────────────────────────────────
# PARSER FILE .POS (identik v11)
# ─────────────────────────────────────────────

def _parse_pos_file(content: str) -> Optional[Tuple[float, float, float]]:
    last_xyz: Optional[Tuple[float, float, float]] = None
    for line in content.splitlines():
        line = line.strip()
        if not line or line.startswith("%"):
            continue
        parts = line.split()
        if len(parts) < 5:
            continue
        try:
            x = float(parts[2])
            y = float(parts[3])
            z = float(parts[4])
            q = int(float(parts[5])) if len(parts) > 5 else 1
            if q > 0:
                last_xyz = (x, y, z)
        except (ValueError, IndexError):
            continue
    return last_xyz


def _date_id_from_stem(stem: str) -> str:
    parts = stem.split("_")
    for p in parts:
        if len(p) == 8 and p.isdigit():
            return p
    return stem


# ─────────────────────────────────────────────
# BACA .POS PER RECEIVER + TIPE KOREKSI
# ─────────────────────────────────────────────

def _read_pos_subdir(receiver_id: str, corr_type: str) -> List[Dict]:
    subdir = REMOTE_POS_ROOT / receiver_id / corr_type
    LOCAL_POS_CACHE.mkdir(parents=True, exist_ok=True)
    entries   = _sudo_list_dir(subdir)
    pos_files = [e for e in entries if e.lower().endswith(".pos")]

    records: List[Dict] = []
    for fname in pos_files:
        remote_path = subdir / fname
        local_path  = LOCAL_POS_CACHE / f"{receiver_id}_{corr_type}_{fname}"

        if not local_path.exists():
            if not _sudo_copy_to_local(remote_path, local_path):
                print(f"[TRANSFORM] Gagal baca: {receiver_id}/{corr_type}/{fname}")
                continue

        try:
            content = local_path.read_text(errors="ignore")
            xyz     = _parse_pos_file(content)
            if xyz is None:
                print(f"[TRANSFORM] Tidak ada data valid di: {receiver_id}/{corr_type}/{fname}")
                continue

            X, Y, Z        = xyz
            lat, lon, h    = _ecef_to_geodetic(X, Y, Z)
            E, N, _zone    = _geodetic_to_utm(lat, lon)
            date_id        = _date_id_from_stem(Path(fname).stem)

            records.append({
                "receiver_id": receiver_id,
                "date_id":     date_id,
                "filename":    fname,
                "corr_type":   corr_type,
                "lat":         round(lat, 9),
                "lon":         round(lon, 9),
                "E":           round(E, 4),
                "N":           round(N, 4),
                "U":           round(h, 4),
            })
        except Exception as ex:
            print(f"[TRANSFORM] Error parsing {receiver_id}/{corr_type}/{fname}: {ex}")

    records.sort(key=lambda r: r["date_id"])
    return records


def read_all_pos_by_type(receiver_id: str) -> Dict[str, List[Dict]]:
    result: Dict[str, List[Dict]] = {}
    for ct in CORR_TYPES:
        recs = _read_pos_subdir(receiver_id, ct)
        if recs:
            result[ct] = recs
            print(f"[TRANSFORM:{receiver_id}] {ct}: {len(recs)} file .pos dibaca")
    return result


# ─────────────────────────────────────────────
# [v12] HITUNG SELISIH — koordinat referensi tetap per receiver
# ─────────────────────────────────────────────

def compute_deltas(receiver_id: str, records: List[Dict], corr_type: str = "") -> List[Dict]:
    """
    [v12] Hitung selisih dE, dN, dan dU terhadap koordinat referensi per receiver.
    - OMG : referensi tetap per tipe koreksi (rapid/final atau broadcast)
    - KPA : hari ke-2
    - BRN : hari ke-2
    """
    if not records:
        return []

    ref = _find_reference(receiver_id, records, corr_type)
    if ref is None:
        return []

    ref_E = ref["E"]
    ref_N = ref["N"]
    ref_U = ref["U"]
    ref_date = ref.get("date_id", "FIXED")

    result = []
    for r in records:
        result.append({
            **r,
            "dE": round(r["E"] - ref_E, 4),
            "dN": round(r["N"] - ref_N, 4),
            "dU": round(r["U"] - ref_U, 4),
            "ref_date_id": ref_date,
        })

    print(f"[TRANSFORM:{receiver_id}] Referensi: E={ref_E:.3f} N={ref_N:.3f} U={ref_U:.3f} "
          f"(tanggal: {ref_date})")
    return result


# ─────────────────────────────────────────────
# EXPORT EXCEL & JSON — per receiver
# ─────────────────────────────────────────────

def export_excel_json(receiver_id: str, all_records_with_delta: Dict[str, List[Dict]]) -> None:
    LOCAL_OUT_CACHE.mkdir(parents=True, exist_ok=True)

    combined = []
    for ct in CORR_TYPES:
        combined.extend(all_records_with_delta.get(ct, []))
    combined.sort(key=lambda r: (r["date_id"], r["corr_type"]))

    if not combined:
        return

    df = pd.DataFrame(combined, columns=[
        "receiver_id", "date_id", "corr_type", "filename",
        "lat", "lon", "E", "N", "U", "dE", "dN", "dU", "ref_date_id",
    ])
    df.columns = [
        "Receiver", "Tanggal", "Tipe_Koreksi", "File",
        "Latitude", "Longitude",
        "Easting_BKC", "Northing_BKC", "Up_BKC",
        "Selisih_Easting_BKC", "Selisih_Northing_BKC", "Selisih_Up_BKC", "Referensi_Tanggal",
    ]

    xlsx_name   = f"log_24_{receiver_id}.xlsx"
    json_name   = f"log_24_{receiver_id}.json"
    local_xlsx  = LOCAL_OUT_CACHE / xlsx_name
    local_json  = LOCAL_OUT_CACHE / json_name
    remote_xlsx = REMOTE_DATA_DIR / xlsx_name
    remote_json = REMOTE_DATA_DIR / json_name

    df.to_excel(local_xlsx, index=False, engine="openpyxl")
    if _sudo_copy_to_remote(local_xlsx, remote_xlsx):
        print(f"[TRANSFORM:{receiver_id}] Excel → {remote_xlsx}")
    else:
        print(f"[TRANSFORM:{receiver_id}] Gagal tulis Excel ke remote")

    payload = {
        "receiver_id":  receiver_id,
        "generated_at": datetime.utcnow().isoformat() + "Z",
        "total_titik":  len(combined),
        "data":         combined,
    }
    local_json.write_text(json.dumps(payload, indent=2, ensure_ascii=False))
    if _sudo_copy_to_remote(local_json, remote_json):
        print(f"[TRANSFORM:{receiver_id}] JSON  → {remote_json}")
    else:
        print(f"[TRANSFORM:{receiver_id}] Gagal tulis JSON ke remote")


# ─────────────────────────────────────────────
# PLOT HELPERS (identik v11)
# ─────────────────────────────────────────────

def _nice_step(max_val: float) -> float:
    if max_val <= 0:
        return 1.0
    raw       = max_val / 5
    magnitude = 10 ** math.floor(math.log10(max(raw, 1e-12)))
    for step in (1, 2, 5, 10):
        if raw <= step * magnitude:
            return step * magnitude
    return magnitude * 10


def _make_2d_plot(
    dE: List[float], dN: List[float],
    title: str, label: str, color: str,
    local_path: Path, remote_path: Path,
) -> None:
    fig, ax = plt.subplots(figsize=(8, 8))
    ax.set_facecolor("white")
    fig.patch.set_facecolor("white")

    ax.scatter(dE, dN, s=50, color=color, alpha=0.85,
               edgecolors="white", linewidths=0.5, zorder=5, label=label)

    ax.axhline(0, color="black", linewidth=0.8, linestyle=":", zorder=3)
    ax.axvline(0, color="black", linewidth=0.8, linestyle=":", zorder=3)
    ax.grid(True, which="major", color="#c0c0c0", linewidth=0.6, linestyle="-")
    ax.grid(True, which="minor", color="#e0e0e0", linewidth=0.4, linestyle=":")
    ax.minorticks_on()
    ax.set_axisbelow(True)

    ax.set_xlabel("Selisih Easting (m)",  fontweight="bold", fontsize=11)
    ax.set_ylabel("Selisih Northing (m)", fontweight="bold", fontsize=11)
    ax.set_title(title, fontsize=13, fontweight="bold")

    all_vals = [abs(v) for v in dE + dN] or [0.05]
    max_abs  = max(max(all_vals), 0.05) + 0.15
    ax.set_xlim(-max_abs, max_abs)
    ax.set_ylim(-max_abs, max_abs)
    ax.set_aspect("equal")

    tick_step = _nice_step(max_abs)
    ax.xaxis.set_major_locator(ticker.MultipleLocator(tick_step))
    ax.yaxis.set_major_locator(ticker.MultipleLocator(tick_step))
    ax.xaxis.set_minor_locator(ticker.AutoMinorLocator(5))
    ax.yaxis.set_minor_locator(ticker.AutoMinorLocator(5))
    ax.legend(loc="lower right", fontsize=10)
    plt.tight_layout()

    local_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(local_path, dpi=150, bbox_inches="tight")
    plt.close(fig)

    _sudo_run(["rm", "-f", str(remote_path)])
    if _sudo_copy_to_remote(local_path, remote_path):
        print(f"[PLOT] Diperbarui → {remote_path}")
    else:
        print(f"[PLOT] Gagal upload: {remote_path.name}")


def export_plots_by_type(receiver_id: str, all_records_with_delta: Dict[str, List[Dict]]) -> None:
    _sudo_mkdir(REMOTE_PLOT_DIR)
    LOCAL_OUT_CACHE.mkdir(parents=True, exist_ok=True)
    for ct in CORR_TYPES:
        recs = all_records_with_delta.get(ct, [])
        if not recs:
            continue
        dE = [r["dE"] for r in recs]
        dN = [r["dN"] for r in recs]
        plot_name   = f"plot_{receiver_id}_{ct}.png"
        local_path  = LOCAL_OUT_CACHE / plot_name
        remote_path = REMOTE_PLOT_DIR / plot_name
        _make_2d_plot(
            dE=dE, dN=dN,
            title=f"2D Positioning - {receiver_id} ({ct.upper()})",
            label=receiver_id,
            color=TYPE_COLOR.get(ct, "#e03030"),
            local_path=local_path, remote_path=remote_path,
        )


def _build_priority_records(all_records_with_delta: Dict[str, List[Dict]]) -> List[Dict]:
    all_date_ids: set = set()
    for recs in all_records_with_delta.values():
        for r in recs:
            all_date_ids.add(r["date_id"])
    index: Dict[str, Dict[str, Dict]] = {}
    for ct, recs in all_records_with_delta.items():
        index[ct] = {r["date_id"]: r for r in recs}
    priority_recs: List[Dict] = []
    for date_id in sorted(all_date_ids):
        for ct in PRIORITY_ORDER:
            rec = index.get(ct, {}).get(date_id)
            if rec is not None:
                priority_recs.append({**rec, "used_type": ct})
                break
    return priority_recs


def export_plot_priority(receiver_id: str, all_records_with_delta: Dict[str, List[Dict]]) -> None:
    _sudo_mkdir(REMOTE_PLOT_DIR)
    LOCAL_OUT_CACHE.mkdir(parents=True, exist_ok=True)
    priority_recs = _build_priority_records(all_records_with_delta)
    if not priority_recs:
        return
    fig, ax = plt.subplots(figsize=(8, 8))
    ax.set_facecolor("white")
    fig.patch.set_facecolor("white")
    plotted_types = set()
    for r in priority_recs:
        ut    = r["used_type"]
        color = TYPE_COLOR.get(ut, "#e03030")
        label = ut.upper() if ut not in plotted_types else "_nolegend_"
        ax.scatter(r["dE"], r["dN"], s=50, color=color, alpha=0.85,
                   edgecolors="white", linewidths=0.5, zorder=5, label=label)
        plotted_types.add(ut)
    ax.axhline(0, color="black", linewidth=0.8, linestyle=":", zorder=3)
    ax.axvline(0, color="black", linewidth=0.8, linestyle=":", zorder=3)
    ax.grid(True, which="major", color="#c0c0c0", linewidth=0.6)
    ax.grid(True, which="minor", color="#e0e0e0", linewidth=0.4, linestyle=":")
    ax.minorticks_on()
    ax.set_axisbelow(True)
    ax.set_xlabel("Selisih Easting (m)",  fontweight="bold", fontsize=11)
    ax.set_ylabel("Selisih Northing (m)", fontweight="bold", fontsize=11)
    ax.set_title(f"2D Positioning - {receiver_id} (Prioritas)", fontsize=13, fontweight="bold")
    all_vals = [abs(v) for v in
                [r["dE"] for r in priority_recs] + [r["dN"] for r in priority_recs]] or [0.05]
    max_abs  = max(max(all_vals), 0.05) + 0.15
    ax.set_xlim(-max_abs, max_abs)
    ax.set_ylim(-max_abs, max_abs)
    ax.set_aspect("equal")
    tick_step = _nice_step(max_abs)
    ax.xaxis.set_major_locator(ticker.MultipleLocator(tick_step))
    ax.yaxis.set_major_locator(ticker.MultipleLocator(tick_step))
    ax.xaxis.set_minor_locator(ticker.AutoMinorLocator(5))
    ax.yaxis.set_minor_locator(ticker.AutoMinorLocator(5))
    ax.legend(loc="lower right", fontsize=10, title="Tipe Koreksi")
    plt.tight_layout()
    plot_name   = f"plot_{receiver_id}_prioritas.png"
    local_path  = LOCAL_OUT_CACHE / plot_name
    remote_path = REMOTE_PLOT_DIR / plot_name
    fig.savefig(local_path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    _sudo_run(["rm", "-f", str(remote_path)])
    if _sudo_copy_to_remote(local_path, remote_path):
        print(f"[PLOT:{receiver_id}] Prioritas → {remote_path}")
    else:
        print(f"[PLOT:{receiver_id}] Gagal upload plot prioritas")


def _filter_2sigma(records: List[Dict], keys: Tuple[str, ...] = ("dE", "dN")) -> List[Dict]:
    import statistics
    if len(records) < 3:
        return records
    filtered = list(records)
    for key in keys:
        vals  = [r[key] for r in filtered]
        mean  = statistics.mean(vals)
        stdev = statistics.pstdev(vals)
        if stdev == 0:
            continue
        filtered = [r for r in filtered if abs(r[key] - mean) <= 2 * stdev]
    return filtered


def export_plots_by_type_filtered(
    receiver_id: str,
    all_records_with_delta: Dict[str, List[Dict]],
) -> None:
    _sudo_mkdir(REMOTE_PLOT_DIR)
    LOCAL_OUT_CACHE.mkdir(parents=True, exist_ok=True)
    for ct in CORR_TYPES:
        recs = all_records_with_delta.get(ct, [])
        if not recs:
            continue
        filtered  = _filter_2sigma(recs)
        if not filtered:
            continue
        n_removed = len(recs) - len(filtered)
        dE = [r["dE"] for r in filtered]
        dN = [r["dN"] for r in filtered]
        plot_name   = f"plot_{receiver_id}_{ct}_filter.png"
        local_path  = LOCAL_OUT_CACHE / plot_name
        remote_path = REMOTE_PLOT_DIR / plot_name
        title = (f"2D Positioning - {receiver_id} ({ct.upper()}) [Filter 2σ"
                 + (f", -{n_removed} outlier" if n_removed else "") + "]")
        _make_2d_plot(
            dE=dE, dN=dN, title=title, label=receiver_id,
            color=TYPE_COLOR.get(ct, "#e03030"),
            local_path=local_path, remote_path=remote_path,
        )


def export_plot_priority_filtered(
    receiver_id: str,
    all_records_with_delta: Dict[str, List[Dict]],
) -> None:
    _sudo_mkdir(REMOTE_PLOT_DIR)
    LOCAL_OUT_CACHE.mkdir(parents=True, exist_ok=True)
    priority_recs = _build_priority_records(all_records_with_delta)
    if not priority_recs:
        return
    filtered  = _filter_2sigma(priority_recs)
    if not filtered:
        return
    n_removed = len(priority_recs) - len(filtered)
    fig, ax = plt.subplots(figsize=(8, 8))
    ax.set_facecolor("white")
    fig.patch.set_facecolor("white")
    plotted_types = set()
    for r in filtered:
        ut    = r["used_type"]
        color = TYPE_COLOR.get(ut, "#e03030")
        label = ut.upper() if ut not in plotted_types else "_nolegend_"
        ax.scatter(r["dE"], r["dN"], s=50, color=color, alpha=0.85,
                   edgecolors="white", linewidths=0.5, zorder=5, label=label)
        plotted_types.add(ut)
    ax.axhline(0, color="black", linewidth=0.8, linestyle=":", zorder=3)
    ax.axvline(0, color="black", linewidth=0.8, linestyle=":", zorder=3)
    ax.grid(True, which="major", color="#c0c0c0", linewidth=0.6)
    ax.grid(True, which="minor", color="#e0e0e0", linewidth=0.4, linestyle=":")
    ax.minorticks_on()
    ax.set_axisbelow(True)
    ax.set_xlabel("Selisih Easting (m)",  fontweight="bold", fontsize=11)
    ax.set_ylabel("Selisih Northing (m)", fontweight="bold", fontsize=11)
    title = (f"2D Positioning - {receiver_id} (Prioritas) [Filter 2σ"
             + (f", -{n_removed} outlier" if n_removed else "") + "]")
    ax.set_title(title, fontsize=13, fontweight="bold")
    all_vals = [abs(v) for v in
                [r["dE"] for r in filtered] + [r["dN"] for r in filtered]] or [0.05]
    max_abs  = max(max(all_vals), 0.05) + 0.15
    ax.set_xlim(-max_abs, max_abs)
    ax.set_ylim(-max_abs, max_abs)
    ax.set_aspect("equal")
    tick_step = _nice_step(max_abs)
    ax.xaxis.set_major_locator(ticker.MultipleLocator(tick_step))
    ax.yaxis.set_major_locator(ticker.MultipleLocator(tick_step))
    ax.xaxis.set_minor_locator(ticker.AutoMinorLocator(5))
    ax.yaxis.set_minor_locator(ticker.AutoMinorLocator(5))
    ax.legend(loc="lower right", fontsize=10, title="Tipe Koreksi")
    plt.tight_layout()
    plot_name   = f"plot_{receiver_id}_prioritas_filter.png"
    local_path  = LOCAL_OUT_CACHE / plot_name
    remote_path = REMOTE_PLOT_DIR / plot_name
    fig.savefig(local_path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    _sudo_run(["rm", "-f", str(remote_path)])
    if _sudo_copy_to_remote(local_path, remote_path):
        print(f"[PLOT:{receiver_id}] Prioritas filter → {remote_path}")
    else:
        print(f"[PLOT:{receiver_id}] Gagal upload plot prioritas filter")


# ─────────────────────────────────────────────
# PIPELINE PER RECEIVER
# ─────────────────────────────────────────────

def run_transform_pipeline_for(receiver_id: str) -> None:
    """
    [v12] Tambah pencatatan durasi konversi+plotting ke log via update_log_timing().
    """
    t_start = time.time()
    print(f"[TRANSFORM:{receiver_id}] Mulai pipeline ({datetime.now().strftime('%H:%M:%S')})")

    all_raw = read_all_pos_by_type(receiver_id)
    if not all_raw:
        print(f"[TRANSFORM:{receiver_id}] Tidak ada file .pos yang berhasil dibaca.")
        return

    # [v12] compute_deltas sekarang memerlukan receiver_id untuk menentukan referensi
    all_delta: Dict[str, List[Dict]] = {}
    for ct, recs in all_raw.items():
        all_delta[ct] = compute_deltas(receiver_id, recs, ct)

    export_excel_json(receiver_id, all_delta)
    export_plots_by_type(receiver_id, all_delta)
    export_plot_priority(receiver_id, all_delta)
    export_plots_by_type_filtered(receiver_id, all_delta)
    export_plot_priority_filtered(receiver_id, all_delta)

    dur = time.time() - t_start
    total = sum(len(v) for v in all_delta.values())
    print(f"[TRANSFORM:{receiver_id}] Selesai. {total} titik dari {len(all_delta)} tipe "
          f"dalam {dur:.1f}s")

    # [v12] Catat durasi transform+plot ke log untuk hari ini
    try:
        from rtklib_execution_v12 import update_log_timing
        today_obs = datetime.now().strftime("%Y-%m-%d")
        update_log_timing(receiver_id, today_obs, dur)
    except Exception as e:
        print(f"[TRANSFORM:{receiver_id}] Gagal catat durasi ke log: {e}")


def run_transform_pipeline(receivers: Optional[List[str]] = None) -> None:
    """[v12] Diperluas untuk BRN."""
    targets = receivers if receivers else KNOWN_RECEIVERS
    for rcv_id in targets:
        run_transform_pipeline_for(rcv_id)


# ─────────────────────────────────────────────
# WATCHER
# ─────────────────────────────────────────────

class PosRemoteWatcher:
    """
    [v12] Diperluas untuk BRN. Identik v11 selain KNOWN_RECEIVERS = [KPA, OMG, BRN].
    """

    def __init__(self, interval: float = 60.0, receivers: Optional[List[str]] = None):
        self.interval    = interval
        self.receivers   = receivers if receivers else KNOWN_RECEIVERS
        self._stop_event = threading.Event()
        self._thread     = threading.Thread(target=self._run, daemon=True)
        self._last_sig: Dict[str, int] = {}

    def start(self) -> None:
        self._thread.start()
        ids = ", ".join(self.receivers)
        print(f"[POS WATCHER] Aktif — receiver: [{ids}] — polling setiap {self.interval}s")

    def stop(self) -> None:
        self._stop_event.set()

    def _current_signature(self) -> Dict[str, int]:
        sig: Dict[str, int] = {}
        for rcv_id in self.receivers:
            for ct in CORR_TYPES:
                subdir = REMOTE_POS_ROOT / rcv_id / ct
                for fname in _sudo_list_dir(subdir):
                    if fname.lower().endswith(".pos"):
                        key = f"{rcv_id}/{ct}/{fname}"
                        res = _sudo_run(["stat", "-c", "%s", str(subdir / fname)])
                        try:
                            sig[key] = int(res.stdout.strip())
                        except ValueError:
                            sig[key] = 0
        return sig

    def _run(self) -> None:
        while not self._stop_event.is_set():
            try:
                current_sig = self._current_signature()
                if current_sig != self._last_sig:
                    new_files = set(current_sig) - set(self._last_sig)
                    changed   = {f for f in current_sig
                                 if current_sig.get(f) != self._last_sig.get(f)}
                    affected  = new_files | changed

                    if affected:
                        affected_receivers = set(key.split("/")[0] for key in affected)
                        print(f"[POS WATCHER] Perubahan terdeteksi — receiver: {affected_receivers} "
                              f"(+{len(new_files)} baru, {len(changed - new_files)} berubah)")

                        for key in affected:
                            parts = key.split("/", 2)
                            if len(parts) == 3:
                                rcv_id, ct, fname = parts
                                cached = LOCAL_POS_CACHE / f"{rcv_id}_{ct}_{fname}"
                                if cached.exists():
                                    cached.unlink()

                        run_transform_pipeline(list(affected_receivers))

                    self._last_sig = current_sig
            except Exception as ex:
                print(f"[POS WATCHER] Error: {ex}")
            self._stop_event.wait(self.interval)