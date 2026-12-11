# -*- coding: utf-8 -*-
"""
SECTION_DATA 자동가공 - 실행 진입점 (exe 로 빌드되는 파일)

  더블클릭                        -> Downloads 감시 시작 (창을 닫으면 중지)
  SECTION_DATA 파일을 끌어다 놓기   -> 그 파일만 바로 가공

관리/테스트용 옵션: --dir=폴더  --no-open  --keep
"""
import sys

import process
import watcher


def _pause() -> None:
    try:
        input("\n엔터를 누르면 창이 닫힙니다.")
    except (EOFError, RuntimeError):
        pass


def main() -> int:
    args = sys.argv[1:]
    opts = [a for a in args if a.startswith("--")]
    files = [a for a in args if not a.startswith("--")]

    if files:                                   # 파일을 끌어다 놓은 경우
        proc_args = [o for o in opts if o == "--keep"]
        if "--no-open" not in opts:
            proc_args.append("--open")
        rc = process.main([*proc_args, *files])
        _pause()
        return rc

    rc = watcher.main(opts)                     # 더블클릭한 경우
    if rc != 0:
        _pause()                                # 오류 메시지를 읽을 수 있게
    return rc


if __name__ == "__main__":
    sys.exit(main())
