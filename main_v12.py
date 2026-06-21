# -*- coding: utf-8 -*-
"""
main_v12.py — Pipeline GNSS Positioning v12

"""

import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from rtklib_execution_v12 import (
    RunConfig, process_rover, rebuild_log_from_remote,
    ensure_remote_dirs as ensure_pos_dirs,
    CorrectionUpgradeChecker,
)
from convert_teqc_v12 import (
    UbxConvertConfig, ReceiverConfig,
    UBXRemoteWatcher, build_receiver_configs, process_all_receivers,
    ensure_remote_dirs as ensure_rinex_dirs,
    run_qc_pipeline,
)
from transform_plot_v12 import (
    PosRemoteWatcher, run_transform_pipeline,
    ensure_remote_dirs as ensure_plot_dirs,
)
from merge_v12 import (
    BaseMinutesWatcher, run_merge,
    merge_all_historical, ensure_merge_dir,
    _inotifywait_available,
)

# ─────────────────────────────────────────────
# PATH KONFIGURASI LOKAL
# ─────────────────────────────────────────────
ROOT          = Path("/home/capstonedeformasi/Documents/Capstone")
CORR_DIR      = ROOT / "sample_data_corr"
OUT_DIR       = Path("/tmp/gnss_pos")
CONF_TMP_ROOT = Path("/tmp/gnss_conf")
UBX_CACHE     = Path("/tmp/ubx_cache")

# File JSON untuk menyimpan last_signatures secara persisten antar restart
SIGNATURES_FILE = Path("/home/capstonedeformasi/Documents/Capstone/Code/last_signatures.json")

RTK_EXE     = Path("/home/capstonedeformasi/Documents/Setup/rtklib_source/app/consapp/rnx2rtkp/gcc/rnx2rtkp")
CONVBIN_EXE = Path("/home/capstonedeformasi/Documents/Setup/rtklib_source/app/consapp/convbin/gcc/convbin")

BASE_CONF_PRECISE_RAW   = {"BKC": Path("/home/capstonedeformasi/Documents/Setup/rtklib_2.4.2/bin/konfigurasi_BKC_precise")}
BASE_CONF_BROADCAST_RAW = {"BKC": Path("/home/capstonedeformasi/Documents/Setup/rtklib_2.4.2/bin/konfigurasi_BKC_broadcast")}

OBS_SETTLE_DELAY = 2.0

# ─────────────────────────────────────────────
# INTERVAL POLLING
# ─────────────────────────────────────────────
INTERVAL_UBX_WATCHER  = 30.0
INTERVAL_BASE_WATCHER = 60.0
INTERVAL_POS_WATCHER  = 30.0

# ─────────────────────────────────────────────
# PATH KONFIGURASI QC
# ─────────────────────────────────────────────
QC_TEQC_ROOT    = Path("/home/capstonedeformasi/Documents/Capstone/quality_control/hasil_teqc")
QC_PLOT_ROOT    = Path("/home/deformasi/output/grafik qc")
QC_PLOT_SUBDIRS = ["DOP", "SNR", "Sky Plot", "Satellite Signal Visibility"]


def ensure_qc_dirs(receiver_ids: List[str]) -> None:
    """
    [v12] Diperluas untuk BRN. Identik v11 selain penambahan BRN.
    Folder yang dibuat per receiver (KPA, OMG, BRN):
      /home/capstonedeformasi/.../hasil_teqc/<RCV>/
      /home/deformasi/output/grafik qc/<RCV>/{DOP,SNR,Sky Plot,Satellite Signal Visibility}/
    """
    for rcv_id in receiver_ids:
        teqc_dir = QC_TEQC_ROOT / rcv_id
        teqc_dir.mkdir(parents=True, exist_ok=True)
        print(f"[{datetime.now().strftime('%H:%M:%S')}][DIR] QC teqc: {teqc_dir}")
        for sub in QC_PLOT_SUBDIRS:
            plot_sub = QC_PLOT_ROOT / rcv_id / sub
            plot_sub.mkdir(parents=True, exist_ok=True)
            print(f"[{datetime.now().strftime('%H:%M:%S')}][DIR] QC plot: {plot_sub}")


def run_qc_all_receivers(receiver_ids: List[str]) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}][QC] Pipeline QC berjalan terpisah — "
          f"jalankan plot_qc_rev4.py di terminal lain.")


def cleanup_tmp_cache() -> None:
    import shutil
    targets = [
        Path("/tmp/base_merge_cache"),
        Path("/tmp/base_cache"),
        Path("/tmp/rover_cache"),
        Path("/tmp/ubx_cache"),
        Path("/tmp/brn_cache"),      # [v12] tambah cache BRN
        Path("/tmp/brn_sorted"),     # [v12] temp sorted BRN
        Path("/tmp/gnss_pos"),
        Path("/tmp/gnss_conf"),
    ]
    for d in targets:
        if d.exists():
            try:
                shutil.rmtree(d)
                print(f"[CLEANUP] Cache lama dihapus: {d}")
            except Exception as e:
                print(f"[CLEANUP] Gagal hapus {d}: {e}")


def _load_signatures() -> Dict:
    """
    Muat last_signatures dari file JSON persisten.
    Nilai signature disimpan sebagai list-of-list (JSON tidak mendukung tuple),
    dikembalikan sebagai dict dengan nilai tuple agar kompatibel dengan
    file_signature() di convert_teqc_v12.
    Return dict kosong jika file belum ada atau rusak.
    """
    if not SIGNATURES_FILE.exists():
        print(f"[SIGNATURES] File belum ada, mulai dari kosong: {SIGNATURES_FILE}")
        return {}
    try:
        import json
        raw = json.loads(SIGNATURES_FILE.read_text(encoding="utf-8"))
        # Konversi list-of-list → tuple-of-tuple
        result = {}
        for key, val in raw.items():
            result[key] = tuple(tuple(item) for item in val)
        print(f"[SIGNATURES] Dimuat: {len(result)} entri dari {SIGNATURES_FILE}")
        return result
    except Exception as e:
        print(f"[SIGNATURES] Gagal muat {SIGNATURES_FILE}: {e} — mulai dari kosong.")
        return {}


def _save_signatures(last_signatures: Dict) -> None:
    """
    Simpan last_signatures ke file JSON persisten.
    Tuple dikonversi ke list agar bisa diserialisasi JSON.
    """
    try:
        import json
        SIGNATURES_FILE.parent.mkdir(parents=True, exist_ok=True)
        # Konversi tuple-of-tuple → list-of-list untuk JSON
        serializable = {
            key: [list(item) for item in val]
            for key, val in last_signatures.items()
        }
        SIGNATURES_FILE.write_text(
            json.dumps(serializable, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
    except Exception as e:
        print(f"[SIGNATURES] Gagal simpan {SIGNATURES_FILE}: {e}")


def _obs_date_str(obs_path) -> str:
    """
    [v12] Diperluas untuk format BRN: BRN01570.26d → DOY 157 tahun 2026 → '20260606'
    Format yang didukung:
    - Format lama : KPA_20260420.obs   → '20260420'
    - Format v11  : KPPA1100.26o       → '20260420'
    - Format BRN  : BRN01570.26d       → tanggal dari DOY
    """
    from pathlib import Path as _Path
    import datetime as _dt
    p    = _Path(obs_path)
    stem = p.stem
    ext  = p.suffix  # ".26o" atau ".26d"

    # Format lama: ada "_" dengan 8 digit setelahnya
    parts = stem.split("_")
    for part in parts:
        if len(part) == 8 and part.isdigit():
            return part

    # Format baru RINEX 2.11 (termasuk BRN): ssssdddf.yyt
    if len(ext) >= 3 and ext[1:3].isdigit():
        try:
            yy   = int(ext[1:3])
            year = 2000 + yy if yy < 80 else 1900 + yy
            doy_s = stem[4:7] if len(stem) >= 7 else ""
            if doy_s.isdigit():
                doy = int(doy_s)
                d   = _dt.datetime(year, 1, 1) + _dt.timedelta(days=doy - 1)
                return d.strftime("%Y%m%d")
        except Exception:
            pass

    return ""


def validate_paths():
    for d in (CORR_DIR, OUT_DIR, CONF_TMP_ROOT, UBX_CACHE):
        d.mkdir(parents=True, exist_ok=True)
    missing = []
    if not RTK_EXE.exists():     missing.append(str(RTK_EXE))
    if not CONVBIN_EXE.exists(): missing.append(str(CONVBIN_EXE))
    for p in list(BASE_CONF_PRECISE_RAW.values()) + list(BASE_CONF_BROADCAST_RAW.values()):
        if not p.exists(): missing.append(str(p))
    if missing:
        for m in missing: print(f"[ERROR] Tidak ditemukan: {m}")
        sys.exit(1)


def build_run_config() -> RunConfig:
    return RunConfig(
        rtkexe=RTK_EXE,
        base_conf_precise=BASE_CONF_PRECISE_RAW,
        base_conf_broadcast=BASE_CONF_BROADCAST_RAW,
        dirs={
            "CORR_DIR":      CORR_DIR,
            "OUT_DIR":       OUT_DIR,
            "CONF_TMP_ROOT": CONF_TMP_ROOT,
        },
    )


def build_ubx_config() -> UbxConvertConfig:
    return UbxConvertConfig(
        convbin_path=CONVBIN_EXE,
        rinex_version="2.11",
        debounce_delay=5.0,
        local_ubx_cache=UBX_CACHE,
        output_dir=OUT_DIR,
    )


def main():
    print("=" * 60)
    print("  Pipeline GNSS Positioning v12  (Multi-Receiver: KPA + OMG + BRN)")
    print("=" * 60)

    print("\n[INIT] Membersihkan cache /tmp dari run sebelumnya ...")
    cleanup_tmp_cache()

    validate_paths()

    ubx_cfg   = build_ubx_config()
    receivers = build_receiver_configs(ubx_cfg)
    rcv_ids   = [r.receiver_id for r in receivers]
    print(f"\n[INIT] Receiver yang diproses: {rcv_ids}")

    print("\n[INIT] Memeriksa & membuat folder remote yang diperlukan ...")
    ensure_rinex_dirs(receivers)   # KPA, OMG, BRN
    ensure_pos_dirs()              # file pos/ KPA|OMG|BRN + BKC_merge/ + final/
    ensure_plot_dirs()
    ensure_merge_dir()
    ensure_qc_dirs(rcv_ids)        # grafik qc/ KPA|OMG|BRN

    print("\n[INIT] Merge base BKC_minutes untuk semua tanggal yang tersedia ...")
    merge_results = merge_all_historical()

    _current_base_hours: Dict[str, int] = {
        date_str: n_hours
        for date_str, (obs_path, _, n_hours) in merge_results.items()
        if obs_path is not None
    }

    today_str    = datetime.now(timezone.utc).strftime("%Y%m%d")
    n_hours_init = _current_base_hours.get(today_str, 0)
    if n_hours_init > 0:
        print(f"[INIT] Merge hari ini: BKC_{today_str}.26o ({n_hours_init} file)")
    else:
        print(f"[INIT] Belum ada file base per 5 menit untuk hari ini ({today_str}).")

    print("\n[INIT] Rebuild log berdasarkan file .pos yang ada di remote ...")
    rebuild_log_from_remote()   # KPA, OMG, BRN

    cfg = build_run_config()

    print("\n[INIT] Scan semua receiver (UBX: KPA/OMG, TAR: BRN) ...")
    last_signatures: Dict[str, Tuple] = _load_signatures()
    brn_temp_map: Dict[Path, Path] = {}
    # [v12] process_all_receivers mengembalikan obs termasuk BRN
    new_by_rcv = process_all_receivers(receivers, last_signatures, brn_temp_map)
    # Simpan signatures yang sudah diperbarui agar restart berikutnya bisa skip
    _save_signatures(last_signatures)

    total_new = sum(len(v) for v in new_by_rcv.values())
    if new_by_rcv:
        print(f"\n[INIT] Proses {total_new} rover file hasil konversi/merge awal ...")
        for rcv_id, obs_list in new_by_rcv.items():
            for obs_path in obs_list:
                obs_date_str = _obs_date_str(obs_path)
                process_rover(obs_path, cfg, receiver_id=rcv_id)
                # Hapus file temp sorted BRN setelah process_rover selesai
                if rcv_id == "BRN" and obs_path in brn_temp_map:
                    tmp = brn_temp_map.pop(obs_path)
                    try:
                        if tmp.exists():
                            tmp.unlink()
                            print(f"[INIT] Temp sorted dihapus: {tmp.name}")
                    except Exception as e:
                        print(f"[INIT] Gagal hapus temp sorted {tmp.name}: {e}")
    else:
        print("\n[INIT] Tidak ada rover file baru dari konversi/merge awal.")

    print("\n[INIT] Transformasi koordinat & export awal ...")
    run_transform_pipeline()   # KPA, OMG, BRN

    run_qc_all_receivers(rcv_ids)

    # ─────────────────────────────────────────────
    # CALLBACKS
    # ─────────────────────────────────────────────

    def on_new_obs(rcv_id: str, obs_paths: List[Path], brn_temp_map: Dict = {}):
        """[v12] Identik v11; berlaku juga untuk BRN (obs = file .xxd merge).
        brn_temp_map: {obs_path: temp_sorted_path} untuk BRN, diteruskan dari watcher.
        """
        for obs_path in obs_paths:
            print(f"[CALLBACK:{rcv_id}] Obs baru → {obs_path.name}")
            time.sleep(OBS_SETTLE_DELAY)
            print(f"[CALLBACK:{rcv_id}] Memulai process_rover untuk: {obs_path.name}")
            process_rover(obs_path, cfg, receiver_id=rcv_id)
            # Hapus file temp sorted BRN setelah process_rover selesai
            if rcv_id == "BRN" and obs_path in brn_temp_map:
                tmp = brn_temp_map.pop(obs_path)
                try:
                    if tmp.exists():
                        tmp.unlink()
                        print(f"[CALLBACK:{rcv_id}] Temp sorted dihapus: {tmp.name}")
                except Exception as e:
                    print(f"[CALLBACK:{rcv_id}] Gagal hapus temp sorted {tmp.name}: {e}")
        # Simpan signatures setelah ada data baru berhasil dikonversi
        if obs_paths:
            _save_signatures(last_signatures)
            run_transform_pipeline([rcv_id])

    def on_new_base(
        dt:        datetime,
        obs_path:  Optional[Path],
        nav_path:  Optional[Path],
        n_files:   int,
    ):
        """
        [v12] Identik v11; diperluas agar juga memproses ulang BRN
        saat base diperbarui (base sama untuk semua rover).
        """
        from merge_v12 import _format_duration
        date_str     = dt.strftime("%Y%m%d")
        duration_str = _format_duration(n_files)
        print(f"\n[BASE CALLBACK] Base {date_str} diperbarui ({n_files} file, ~{duration_str} kumulatif)")
        print(f"[BASE CALLBACK] Trigger proses ulang semua receiver: {rcv_ids}")

        _current_base_hours[date_str] = n_files
        time.sleep(OBS_SETTLE_DELAY)

        for rcv in receivers:
            rcv_id     = rcv.receiver_id
            from convert_teqc_v12 import rinex_standard_name
            # [v12] Tipe obs: KPA/OMG = "obs", BRN = "d"
            file_type  = "d" if rcv_id == "BRN" else "obs"
            rover_name = rinex_standard_name(rcv_id, date_str, file_type)
            rover_path = Path(rover_name)
            print(f"[BASE CALLBACK:{rcv_id}] Proses ulang rover {rover_name} (force_reprocess)")
            process_rover(
                rover_path,
                cfg,
                receiver_id     = rcv_id,
                force_reprocess = True,
            )

    # ─────────────────────────────────────────────
    # START WATCHERS
    # ─────────────────────────────────────────────
    ubx_watcher = UBXRemoteWatcher(
        receivers       = receivers,
        last_signatures = last_signatures,
        interval        = INTERVAL_UBX_WATCHER,
        on_converted    = on_new_obs,
    )
    ubx_watcher.start()

    base_watcher = BaseMinutesWatcher(
        interval     = INTERVAL_BASE_WATCHER,
        on_new_merge = on_new_base,
        use_inotify  = True,
    )
    base_watcher.start()

    pos_watcher = PosRemoteWatcher(interval=INTERVAL_POS_WATCHER)
    pos_watcher.start()

    upgrade_checker = CorrectionUpgradeChecker(
        receiver_ids = rcv_ids,
        cfg          = cfg,
        interval     = 6 * 3600,
    )
    upgrade_checker.start()

    print("\n[READY] Sistem berjalan. Tekan Ctrl+C untuk berhenti.\n")
    print("  Watcher aktif:")
    inotify_status = "inotifywait (instan)" if _inotifywait_available() else \
                     f"polling {INTERVAL_BASE_WATCHER}s (install inotify-tools untuk lebih cepat)"
    print(f"    - UBXRemoteWatcher        : polling {INTERVAL_UBX_WATCHER}s → KPA/OMG UBX + BRN TAR baru → QC otomatis")
    print(f"    - BaseMinutesWatcher      : {inotify_status} → base per 5 menit baru")
    print(f"    - PosRemoteWatcher        : polling {INTERVAL_POS_WATCHER}s  → .pos baru → plot & data")
    print(f"    - CorrectionUpgradeChecker: setiap 6 jam → upgrade koreksi historis (KPA, OMG, BRN)\n")

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\n[STOP] Menghentikan sistem ...")
        ubx_watcher.stop()
        base_watcher.stop()
        pos_watcher.stop()
        upgrade_checker.stop()
        print("[STOP] Selesai.")


if __name__ == "__main__":
    main()