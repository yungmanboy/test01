# -*- coding: utf-8 -*-
"""
Downloads 폴더를 감시하다가 SECTION_DATA*.xlsx 가 새로 받아지면 바로 가공한다.

  - 켜기: 실행하면 '감시 중' 창이 뜨고, 창이 열려 있는 동안만 작동
  - 끄기: 그 창을 닫기
  - 켤 때 이미 있던 SECTION_DATA 파일은 가공할지 물어봄 (10초 안에 Y 를 누르지 않으면 건너뜀)
  - 다운로드가 끝나 파일 크기가 더 이상 변하지 않을 때 처리

옵션: --dir 감시폴더  --no-open 결과 파일 안 열기  --keep 원본 안 지움
"""
from __future__ import annotations

import argparse
import ctypes
import msvcrt
import os
import sys
import time
from ctypes import wintypes
from pathlib import Path

import process
from process import log

STOP_FLAG = process.BASE_DIR / "STOP"   # 이 파일이 생기면 종료 (테스트/관리용)
POLL_SECONDS = 2.0
SETTLE_SECONDS = 2.0          # 마지막 수정 후 이만큼 지나야 처리
DELETE_RETRY_SECONDS = 15.0   # 원본이 엑셀에서 열려 있어 못 지웠을 때 재시도 간격
ASK_SECONDS = 10
MUTEX_NAME = "Local\\section_data_auto_watcher"

_kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
_kernel32.CreateMutexW.restype = wintypes.HANDLE
_kernel32.CreateMutexW.argtypes = [wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR]
_kernel32.SetConsoleTitleW.argtypes = [wintypes.LPCWSTR]


@ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.DWORD)
def _console_ctrl_handler(event):
    if event == 2:  # CTRL_CLOSE_EVENT: 창 닫기
        log.info("감시 중지 (창 닫힘)")
    return False    # 기본 동작(종료)으로 넘김


def setup_console(folder: Path) -> None:
    if sys.stdout is None:  # 창 없이 실행된 경우
        return
    _kernel32.SetConsoleTitleW("SECTION_DATA 자동가공 - 감시 중")
    _kernel32.SetConsoleCtrlHandler(_console_ctrl_handler, True)
    line = "=" * 56
    print(f"{line}\n  SECTION_DATA 자동가공 - 감시 중\n  감시 폴더: {folder}\n"
          f"  끄려면 이 창을 닫으세요.\n{line}", flush=True)


def ask_yes_no(question: str, timeout: float = ASK_SECONDS) -> bool:
    """콘솔에서 Y/N 을 묻는다. 시간 안에 답이 없거나 콘솔이 없으면 False."""
    if sys.stdin is None or not sys.stdin.isatty():
        return False
    print(question, end="", flush=True)
    deadline = time.time() + timeout
    while time.time() < deadline:
        if msvcrt.kbhit():
            ch = msvcrt.getwch()
            print(ch, flush=True)
            return ch in ("y", "Y", "ㅛ")    # 한글 입력 상태에서 Y = ㅛ
        time.sleep(0.1)
    print("(시간 초과 - 건너뜀)", flush=True)
    return False


def acquire_single_instance():
    handle = _kernel32.CreateMutexW(None, False, MUTEX_NAME)
    if ctypes.get_last_error() == 183:  # ERROR_ALREADY_EXISTS
        return None
    return handle


def scan(folder: Path) -> dict[Path, tuple[int, int]]:
    found = {}
    try:
        with os.scandir(folder) as it:
            for e in it:
                if process.SOURCE_PATTERN.match(e.name) and e.is_file():
                    st = e.stat()
                    found[Path(e.path)] = (st.st_size, st.st_mtime_ns)
    except OSError as e:
        log.warning("폴더 읽기 실패: %s", e)
    return found


def run(folder: Path, open_result: bool, delete_original: bool) -> None:
    retry_delete: dict[Path, tuple[tuple[int, int], float]] = {}

    def handle(p: Path, sig: tuple[int, int]) -> None:
        try:
            out, deleted, _ = process.process_file(p, delete_original=delete_original)
            if delete_original and not deleted:
                retry_delete[p] = (sig, time.time())
            if open_result:
                os.startfile(out)
        except Exception as e:  # noqa: BLE001 - 감시는 계속 돌아야 함
            log.error("실패: %s - %s", p.name, e,
                      exc_info=not isinstance(e, process.SourceFormatError))

    seen = scan(folder)                       # 이미 처리했거나 건너뛰기로 한 파일 -> 시그니처
    if seen:
        log.info("켜기 전부터 있던 SECTION_DATA 파일 %d개: %s",
                 len(seen), ", ".join(p.name for p in seen))
        if ask_yes_no(f"  -> 지금 가공할까요? [Y/N] ({ASK_SECONDS}초 안에 누르지 않으면 건너뜀) "):
            for p, sig in sorted(seen.items()):
                handle(p, sig)
        else:
            log.info("기존 파일은 건너뜀 (가공하려면 파일을 실행 파일 위로 끌어다 놓으세요)")
    pending: dict[Path, tuple[int, int]] = {}  # 크기 변화 대기 중

    while True:
        if STOP_FLAG.exists():
            STOP_FLAG.unlink(missing_ok=True)
            log.info("감시 중지")
            return

        now = time.time()
        current = scan(folder)
        for d in (seen, pending):
            for p in [p for p in d if p not in current]:
                del d[p]

        for p, sig in current.items():
            if seen.get(p) == sig:
                continue
            if pending.get(p) != sig:             # 처음 봤거나 아직 크기가 변하는 중
                pending[p] = sig
                continue
            if now - sig[1] / 1e9 < SETTLE_SECONDS:
                continue
            del pending[p]
            seen[p] = sig
            handle(p, sig)

        for p, (sig, last_try) in list(retry_delete.items()):
            if current.get(p) != sig:
                del retry_delete[p]
            elif now - last_try >= DELETE_RETRY_SECONDS:
                try:
                    process.send_to_recycle_bin(p)
                    del retry_delete[p]
                    log.info("원본 휴지통으로 이동(재시도): %s", p.name)
                except OSError:
                    retry_delete[p] = (sig, now)

        time.sleep(POLL_SECONDS)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="SECTION_DATA 다운로드 감시")
    ap.add_argument("--dir", type=Path, default=process.DOWNLOADS)
    ap.add_argument("--no-open", action="store_true")
    ap.add_argument("--keep", action="store_true")
    args = ap.parse_args(argv)
    process.setup_logging(console=sys.stdout is not None)

    mutex = acquire_single_instance()
    if mutex is None:
        log.info("이미 감시 중입니다. 열려 있는 '감시 중' 창을 확인하세요.")
        return 1
    STOP_FLAG.unlink(missing_ok=True)
    setup_console(args.dir)
    log.info("감시 시작: %s", args.dir)
    try:
        run(args.dir, open_result=not args.no_open, delete_original=not args.keep)
    except KeyboardInterrupt:
        log.info("감시 중지 (Ctrl+C)")
    except Exception:
        log.exception("감시가 예기치 않게 종료됨")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
