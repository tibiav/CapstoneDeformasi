# -*- coding: utf-8 -*-
"""
merge_v12.py

"""

from __future__ import annotations

import os
import subprocess
import threading
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple


# ─────────────────────────────────────────────
# PATH KONFIGURASI
# ─────────────────────────────────────────────
SUDO_PASSWORD      = "capstonedeformasi"
MINUTES_BASE_ROOT  = Path("/home/deformasi/CBKC/BKC_minutes/1859")
MERGE_OUTPUT_DIR   = Path("/home/deformasi/CBKC/BKC_merge")
LOCAL_MERGE_CACHE  = Path("/tmp/base_merge_cache")


# ─────────────────────────────────────────────
# SUDO HELPERS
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
    try:
        return int(res.stdout.strip()) if res.returncode == 0 else 0
    except ValueError:
        return 0


def _sudo_copy_to_local(src: Path, dst: Path) -> bool:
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
        print(f"[MERGE SUDO] Error membaca {src.name}: {e}")
        return False


def _sudo_write(src: Path, dst: Path) -> bool:
    _sudo_run(["mkdir", "-p", str(dst.parent)])
    _sudo_run(["rm", "-f", str(dst)])
    return _sudo_run(["cp", str(src), str(dst)]).returncode == 0


def ensure_merge_dir() -> None:
    res = _sudo_run(["mkdir", "-p", str(MERGE_OUTPUT_DIR)])
    if res.returncode == 0:
        print(f"[MERGE] Folder tersedia: {MERGE_OUTPUT_DIR}")
    else:
        print(f"[MERGE] Gagal membuat folder: {MERGE_OUTPUT_DIR} — {res.stderr.strip()}")


# ─────────────────────────────────────────────
# PATH HELPERS
# ─────────────────────────────────────────────

def _minutes_dir(dt: datetime) -> Path:
    return MINUTES_BASE_ROOT / f"{dt.year:04d}" / f"{dt.month:02d}" / f"{dt.day:02d}"


def _rinex_ext(year: int) -> Tuple[str, str]:
    yy = str(year)[-2:]
    return f".{yy}o", f".{yy}n"


def _merged_names(dt: datetime) -> Tuple[str, str]:
    obs_ext, nav_ext = _rinex_ext(dt.year)
    date_str = f"{dt.year:04d}{dt.month:02d}{dt.day:02d}"
    return f"BKC_{date_str}{obs_ext}", f"BKC_{date_str}{nav_ext}"


# ─────────────────────────────────────────────
# LIST FILES 5 MENIT DI REMOTE
# ─────────────────────────────────────────────

def _list_minutes_files(dt: datetime) -> List[Tuple[Path, str, int]]:
    minutes_dir = _minutes_dir(dt)
    obs_ext, nav_ext = _rinex_ext(dt.year)
    entries = _sudo_list_dir(minutes_dir)
    results: List[Tuple[Path, str, int]] = []
    for fname in entries:
        fname_lower = fname.lower()
        if fname_lower.endswith(obs_ext) or fname_lower.endswith(nav_ext):
            fpath = minutes_dir / fname
            size  = _sudo_stat_size(fpath)
            if size > 0:
                results.append((fpath, fname, size))
    return sorted(results, key=lambda x: x[1])


def _signature(files: List[Tuple[Path, str, int]]) -> Tuple:
    return tuple((f, s) for _, f, s in files)


# ─────────────────────────────────────────────
# RINEX MERGE LOGIC
# ─────────────────────────────────────────────

def _split_rinex(file_path: Path) -> Tuple[List[str], List[str]]:
    header: List[str] = []
    data:   List[str] = []
    header_done = False
    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        for line in f:
            if not header_done:
                header.append(line.rstrip("\n"))
                if "END OF HEADER" in line:
                    header_done = True
            else:
                data.append(line)
    return header, data


def _get_time_fields(header: List[str]) -> Tuple[Optional[str], Optional[str]]:
    first = last = None
    for line in header:
        if "TIME OF FIRST OBS" in line:
            first = line[:60].strip()
        if "TIME OF LAST OBS" in line:
            last  = line[:60].strip()
    return first, last


def _parse_time_value(time_str: str) -> Tuple:
    parts = time_str.split()
    return (int(parts[0]), int(parts[1]), int(parts[2]),
            int(parts[3]), int(parts[4]), float(parts[5]), parts[6])


def _format_time_header_line(parsed: Tuple, label: str) -> str:
    yr, mo, dy, hr, mi, sc, sys_ = parsed
    left = f"{yr:6d}{mo:6d}{dy:6d}{hr:6d}{mi:6d}{sc:13.7f}     {sys_}"
    return f"{left:<60}{label}"


def _update_header_times(header: List[str], first_time: str, last_time: str) -> List[str]:
    pf = _parse_time_value(first_time)
    pl = _parse_time_value(last_time)
    new_header = []
    for line in header:
        if "TIME OF FIRST OBS" in line:
            new_header.append(_format_time_header_line(pf, line[60:]))
        elif "TIME OF LAST OBS" in line:
            new_header.append(_format_time_header_line(pl, line[60:]))
        else:
            new_header.append(line)
    return new_header


def _merge_obs_files(files: List[Path], output_file: Path) -> None:
    header0, data0 = _split_rinex(files[0])
    first_time, _  = _get_time_fields(header0)
    merged_data    = list(data0)
    last_time      = None
    for f in files[1:]:
        header, data = _split_rinex(f)
        _, last_time = _get_time_fields(header)
        merged_data.extend(data)
    if last_time is None:
        _, last_time = _get_time_fields(header0)
    if first_time and last_time:
        header_final = _update_header_times(header0, first_time, last_time)
    else:
        header_final = header0
    with open(output_file, "w", encoding="utf-8") as out:
        for line in header_final:
            out.write(line + "\n")
        for line in merged_data:
            out.write(line)


def _merge_nav_files(files: List[Path], output_file: Path) -> None:
    header0, data0 = _split_rinex(files[0])
    merged_data    = list(data0)
    for f in files[1:]:
        _, data = _split_rinex(f)
        merged_data.extend(data)
    with open(output_file, "w", encoding="utf-8") as out:
        for line in header0:
            out.write(line + "\n")
        for line in merged_data:
            out.write(line)


# ─────────────────────────────────────────────
# DURATION HELPER
# ─────────────────────────────────────────────

def _format_duration(n_files: int, interval_minutes: int = 5) -> str:
    total_minutes = n_files * interval_minutes
    hours   = total_minutes // 60
    minutes = total_minutes % 60
    if hours > 0 and minutes > 0:
        return f"{hours} jam {minutes} menit"
    elif hours > 0:
        return f"{hours} jam"
    else:
        return f"{minutes} menit"


# ─────────────────────────────────────────────
# MAIN MERGE FUNCTION
# ─────────────────────────────────────────────

def run_merge(dt: datetime) -> Tuple[Optional[Path], Optional[Path], int]:
    obs_ext, nav_ext = _rinex_ext(dt.year)
    obs_name, nav_name = _merged_names(dt)
    date_str = f"{dt.year:04d}{dt.month:02d}{dt.day:02d}"

    all_files  = _list_minutes_files(dt)
    obs_remote = [(p, f, s) for p, f, s in all_files if f.lower().endswith(obs_ext)]
    nav_remote = [(p, f, s) for p, f, s in all_files if f.lower().endswith(nav_ext)]

    if not obs_remote:
        print(f"[MERGE] Tidak ada file obs per 5 menit untuk {date_str}")
        return None, None, 0

    local_day_dir = LOCAL_MERGE_CACHE / date_str
    local_day_dir.mkdir(parents=True, exist_ok=True)

    local_obs_files: List[Path] = []
    for src_path, fname, _ in obs_remote:
        local_p = local_day_dir / fname
        if local_p.exists() or _sudo_copy_to_local(src_path, local_p):
            local_obs_files.append(local_p)

    local_nav_files: List[Path] = []
    for src_path, fname, _ in nav_remote:
        local_p = local_day_dir / fname
        if local_p.exists() or _sudo_copy_to_local(src_path, local_p):
            local_nav_files.append(local_p)

    if not local_obs_files:
        print(f"[MERGE] Gagal menyalin file obs untuk {date_str}")
        return None, None, 0

    n_files = len(local_obs_files)
    duration_str = _format_duration(n_files)
    print(f"[MERGE] {date_str}: merge kumulatif {n_files} file obs (~{duration_str}), "
          f"{len(local_nav_files)} file nav")

    local_merged_obs = local_day_dir / obs_name
    local_merged_nav = local_day_dir / nav_name if local_nav_files else None

    _merge_obs_files(sorted(local_obs_files), local_merged_obs)
    if local_nav_files:
        _merge_nav_files(sorted(local_nav_files), local_merged_obs.parent / nav_name)
        local_merged_nav = local_day_dir / nav_name

    ensure_merge_dir()
    remote_obs = MERGE_OUTPUT_DIR / obs_name
    remote_nav = MERGE_OUTPUT_DIR / nav_name if local_merged_nav else None

    if not _sudo_write(local_merged_obs, remote_obs):
        print(f"[MERGE] Gagal upload obs merge ke remote: {remote_obs}")
        return None, None, 0

    if local_merged_nav and remote_nav:
        if not _sudo_write(local_merged_nav, remote_nav):
            print(f"[MERGE] Gagal upload nav merge ke remote (obs tetap ok)")
            remote_nav = None

    print(f"[MERGE] Selesai → {remote_obs.name} ({n_files} file, ~{duration_str} kumulatif)")

    _cleanup_local_day(local_day_dir)

    return remote_obs, remote_nav, n_files


def _cleanup_local_day(local_day_dir: Path) -> None:
    if not local_day_dir.exists():
        return
    deleted = 0
    failed  = []
    for f in local_day_dir.iterdir():
        try:
            f.unlink()
            deleted += 1
        except Exception as e:
            failed.append(f"{f.name}: {e}")
    try:
        local_day_dir.rmdir()
    except Exception:
        pass
    if deleted:
        print(f"[MERGE] Cache lokal dibersihkan ({deleted} file): {local_day_dir.name}")
    if failed:
        print(f"[MERGE WARN] Gagal hapus {len(failed)} file di {local_day_dir.name}: "
              f"{failed[0]}" + (" ..." if len(failed) > 1 else ""))


# ─────────────────────────────────────────────
# MERGE SEMUA TANGGAL HISTORIS
# ─────────────────────────────────────────────

def _find_all_available_dates() -> Dict[str, None]:
    res = _sudo_run([
        "find", str(MINUTES_BASE_ROOT),
        "-maxdepth", "4",
        "-name", "*.??o",
        "-type", "f",
    ])
    dates: Dict[str, None] = {}
    if res.returncode != 0:
        return dates
    for line in res.stdout.splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            p     = Path(line)
            parts = p.parent.parts
            if len(parts) >= 3:
                yyyy, mm, dd = parts[-3], parts[-2], parts[-1]
                if yyyy.isdigit() and mm.isdigit() and dd.isdigit():
                    dates[f"{yyyy}{mm.zfill(2)}{dd.zfill(2)}"] = None
        except Exception:
            pass
    return dates


def merge_all_historical() -> Dict[str, Tuple[Optional[Path], Optional[Path], int]]:
    results: Dict[str, Tuple[Optional[Path], Optional[Path], int]] = {}
    today_str = datetime.now(timezone.utc).strftime("%Y%m%d")

    available = _find_all_available_dates()
    if not available:
        print(f"[MERGE HISTORICAL] Tidak ada data di {MINUTES_BASE_ROOT}")
        return results
    print(f"[MERGE HISTORICAL] {len(available)} tanggal tersedia di BKC_minutes")

    existing_merged = set(_sudo_list_dir(MERGE_OUTPUT_DIR))
    print(f"[MERGE HISTORICAL] {len(existing_merged)} file sudah ada di BKC_merge, "
          f"tanggal historis akan di-skip")

    for date_str in sorted(available.keys()):
        try:
            dt                   = datetime.strptime(date_str, "%Y%m%d")
            obs_name, nav_name   = _merged_names(dt)

            if date_str != today_str and obs_name in existing_merged:
                remote_obs = MERGE_OUTPUT_DIR / obs_name
                remote_nav = MERGE_OUTPUT_DIR / nav_name
                results[date_str] = (
                    remote_obs,
                    remote_nav if nav_name in existing_merged else None,
                    0,
                )
                continue

            print(f"[MERGE HISTORICAL] Merge {date_str} ...")
            obs, nav, n_files = run_merge(dt)
            results[date_str]  = (obs, nav, n_files)

            if obs:
                print(f"[MERGE HISTORICAL] {date_str} OK ({n_files} file)")
            else:
                print(f"[MERGE HISTORICAL] {date_str} GAGAL")

        except Exception as e:
            print(f"[MERGE HISTORICAL] Error {date_str}: {e}")

    total_ok   = sum(1 for _, _, n in results.values() if n > 0)
    total_skip = sum(1 for _, _, n in results.values() if n == 0)
    total_fail = sum(1 for obs, _, _ in results.values() if obs is None)
    print(f"[MERGE HISTORICAL] Selesai: {total_ok} di-merge, "
          f"{total_skip} di-skip (sudah ada), {total_fail} gagal "
          f"dari {len(results)} tanggal.")
    return results


def _inotifywait_available() -> bool:
    try:
        res = subprocess.run(["which", "inotifywait"], capture_output=True)
        return res.returncode == 0
    except Exception:
        return False


# ─────────────────────────────────────────────
# WATCHER — BaseMinutesWatcher (identik v11)
# ─────────────────────────────────────────────

class BaseMinutesWatcher:
    """
    [v12] Identik v11. Hanya import berubah ke merge_v12.
    Watcher file RINEX per 5 menit dari stasiun base CORS BKC.
    """

    def __init__(
        self,
        interval:     float = 60.0,
        on_new_merge: Optional[Callable[
            [datetime, Optional[Path], Optional[Path], int], None
        ]] = None,
        use_inotify:  bool  = True,
    ):
        self.interval     = interval
        self.on_new_merge = on_new_merge
        self._use_inotify = use_inotify and _inotifywait_available()
        self._stop_event  = threading.Event()
        self._thread      = threading.Thread(target=self._run, daemon=True)
        self._last_sig:   Dict[str, Tuple] = {}

    def start(self) -> None:
        mode = "inotifywait (instan)" if self._use_inotify else f"polling setiap {self.interval}s"
        self._thread.start()
        print(f"[BASE WATCHER] Aktif — mode: {mode}")

    def stop(self) -> None:
        self._stop_event.set()

    def _trigger(self, today: datetime) -> None:
        date_str   = today.strftime("%Y%m%d")
        obs_ext, _ = _rinex_ext(today.year)
        files      = _list_minutes_files(today)
        n_obs      = sum(1 for _, f, _ in files if f.lower().endswith(obs_ext))

        print(f"\n[BASE WATCHER] Trigger merge {date_str} ({n_obs} file obs) ...")
        obs, nav, n_files = run_merge(today)

        if obs:
            duration_str = _format_duration(n_files)
            print(f"[BASE CALLBACK] Base {date_str} diperbarui ({n_files} file, ~{duration_str} kumulatif)")
            if self.on_new_merge:
                self.on_new_merge(today, obs, nav, n_files)
        else:
            print(f"[BASE WATCHER] Merge gagal untuk {date_str}.")

        self._last_sig[date_str] = _signature(files)

    def _run_inotify(self) -> None:
        import select

        while not self._stop_event.is_set():
            today     = datetime.now(timezone.utc)
            watch_dir = _minutes_dir(today)
            obs_ext, _ = _rinex_ext(today.year)
            date_str  = today.strftime("%Y%m%d")

            entries = _sudo_list_dir(watch_dir)
            if not entries:
                print(f"[BASE WATCHER] Direktori belum ada: {watch_dir}, coba lagi 30s ...")
                self._stop_event.wait(30)
                continue

            print(f"[BASE WATCHER] inotifywait: memantau {watch_dir}")
            try:
                proc = subprocess.Popen(
                    ["sudo", "-S", "inotifywait",
                     "-m", "-e", "close_write,moved_to",
                     "--format", "%f",
                     str(watch_dir)],
                    stdin=subprocess.PIPE,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                )
                proc.stdin.write(SUDO_PASSWORD + "\n")
                proc.stdin.flush()

                debounce_pending = False
                debounce_until   = 0.0

                while not self._stop_event.is_set():
                    now      = datetime.now(timezone.utc)
                    new_date = now.strftime("%Y%m%d")
                    if new_date != date_str:
                        print(f"[BASE WATCHER] Hari berganti {date_str}→{new_date}, restart ...")
                        break

                    if debounce_pending and time.time() >= debounce_until:
                        debounce_pending = False
                        self._trigger(now)

                    timeout = max(0.1, debounce_until - time.time()) if debounce_pending else 1.0
                    rlist, _, _ = select.select([proc.stdout], [], [], timeout)
                    if not rlist:
                        continue

                    line = proc.stdout.readline()
                    if not line:
                        break

                    fname = line.strip()
                    if fname.lower().endswith(obs_ext):
                        print(f"[BASE WATCHER] File terdeteksi: {fname}")
                        debounce_pending = True
                        debounce_until   = time.time() + 3.0

            except Exception as e:
                print(f"[BASE WATCHER] inotifywait error: {e}")
            finally:
                try:
                    proc.terminate()
                    proc.wait(timeout=3)
                except Exception:
                    pass

            if not self._stop_event.is_set():
                self._stop_event.wait(5)

    def _run_poll(self) -> None:
        while not self._stop_event.is_set():
            try:
                today    = datetime.now(timezone.utc)
                date_str = today.strftime("%Y%m%d")
                obs_ext, _ = _rinex_ext(today.year)

                files = _list_minutes_files(today)
                sig   = _signature(files)

                if sig != self._last_sig.get(date_str) and files:
                    n_obs = sum(1 for _, f, _ in files if f.lower().endswith(obs_ext))
                    print(f"\n[BASE WATCHER] File baru — {date_str} ({n_obs} file obs)")
                    self._trigger(today)

            except Exception as e:
                print(f"[BASE WATCHER] Error: {e}")

            self._stop_event.wait(self.interval)

    def _run(self) -> None:
        if self._use_inotify:
            self._run_inotify()
        else:
            self._run_poll()