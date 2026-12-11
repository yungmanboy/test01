# -*- coding: utf-8 -*-
"""
구글시트 기준 목록 (사이트별 수집원명 / 수량) 을 Apps Script 웹앱에서 받아 온다.

설정 파일 '기준목록_설정.ini' 가 있을 때만 동작한다. 없으면 v1 그대로 (G:H 를 비워 둠).

    [기준목록]
    url = https://script.google.com/macros/s/..../exec
    key = (Apps Script 스크립트 속성 API_KEY 와 같은 값)

  - 웹앱 응답 형식은 apps_script/Code.gs 참고.
  - 수량이 빈칸인 행(사이트 정지, 제품 없음 등)은 기준 목록에서 뺀다.
  - 사이트는 사이트번호로 찾고, 번호가 없으면 사이트 이름으로 찾는다.
  - 주소와 키는 로그에 남기지 않는다.
"""
from __future__ import annotations

import configparser
import json
import logging
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

log = logging.getLogger("section_data_auto")

CONFIG_NAME = "기준목록_설정.ini"
TIMEOUT_SECONDS = 30
CACHE_SECONDS = 60          # 여러 파일을 연달아 가공할 때 매번 받지 않도록


class MasterError(Exception):
    """기준 목록을 받지 못함 (가공은 계속하고 G:H 만 비워 둔다)."""


def config_path(base_dir: Path) -> Path | None:
    """소스 폴더, 또는 배포판에서는 app 폴더의 상위(실행 bat 옆)에서 찾는다."""
    for folder in (base_dir, base_dir.parent):
        path = folder / CONFIG_NAME
        if path.is_file():
            return path
    return None


def load_config(base_dir: Path) -> tuple[str, str] | None:
    path = config_path(base_dir)
    if path is None:
        return None
    cp = configparser.ConfigParser(interpolation=None)
    cp.read(path, encoding="utf-8-sig")
    url = cp.get("기준목록", "url", fallback="").strip()
    key = cp.get("기준목록", "key", fallback="").strip()
    if not url or not key:
        raise MasterError(f"{CONFIG_NAME} 에 url 또는 key 가 비어 있음")
    return url, key


def fetch(url: str, key: str) -> dict:
    """웹앱을 호출해 응답(JSON)을 돌려준다."""
    sep = "&" if "?" in url else "?"
    req = urllib.request.Request(f"{url}{sep}{urllib.parse.urlencode({'key': key})}",
                                 headers={"User-Agent": "section-data-auto"})
    try:
        with urllib.request.urlopen(req, timeout=TIMEOUT_SECONDS) as resp:
            body = resp.read().decode("utf-8")
    except urllib.error.HTTPError as e:
        raise MasterError(f"웹앱 응답 오류 (HTTP {e.code})") from None
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        reason = getattr(e, "reason", e)
        raise MasterError(f"웹앱에 연결하지 못함 ({reason})") from None
    try:
        data = json.loads(body)
    except json.JSONDecodeError:
        raise MasterError("웹앱 응답이 JSON 이 아님 - 웹앱 액세스가 '모든 사용자'인지 확인") from None
    if not data.get("ok"):
        detail = {k: v for k, v in data.items() if k in ("error", "missing", "tabName", "message")}
        raise MasterError(f"웹앱이 오류를 돌려줌: {detail}")
    if not isinstance(data.get("rows"), list):
        raise MasterError("웹앱 응답에 rows 가 없음")
    return data


_cache: tuple[float, dict] | None = None


def get_master(base_dir: Path) -> dict | None:
    """설정이 없으면 None. 받지 못하면 MasterError."""
    global _cache
    conf = load_config(base_dir)
    if conf is None:
        return None
    if _cache and time.monotonic() - _cache[0] < CACHE_SECONDS:
        return _cache[1]
    data = fetch(*conf)
    _cache = (time.monotonic(), data)
    return data


def _site_key(name) -> str:
    return re.sub(r"\s+", "", str(name or "")).lower().rstrip("/")


def _to_int(text) -> int | None:
    text = str(text or "").replace(",", "").strip()
    return int(text) if text.isdigit() else None


SEEDING_MARK = "시딩URL"     # 특이사항/필터 '*시딩 URL수집' 행 (2026-12-11 사용자: 시딩 URL 은 제외)


def is_seeding(r: dict) -> bool:
    """시딩 URL 수집 행 (특이사항에 '시딩 URL'). 기준 목록·구글시트 확인·사업부 나누기에서 모두 뺀다."""
    return SEEDING_MARK in re.sub(r"\s+", "", str(r.get("note", ""))).upper()


def seeding_site_numbers(data: dict) -> set[str]:
    """시딩 URL 행'만' 있는 사이트번호 (예: 시딩용으로 따로 등록된 번호). 이 번호의 원본 파일은 처리하지 않는다."""
    seeding, normal = set(), set()
    for r in data["rows"]:
        no = str(r.get("siteNo", "")).strip()
        if no:
            (seeding if is_seeding(r) else normal).add(no)
    return seeding - normal


def row_div(r: dict) -> str:
    """행의 사업부 (웹앱이 붙인 div). 예전 웹앱(DA 탭 하나)이라 div 가 없으면 DA."""
    return str(r.get("div") or "DA").strip()


def site_divisions(data: dict) -> dict[str, str]:
    """사이트번호 -> 사업부. 한 번호가 두 사업부에 다 있으면 ''(알 수 없음)."""
    out: dict[str, str] = {}
    for r in data["rows"]:
        no = str(r.get("siteNo", "")).strip()
        if not no or is_seeding(r):
            continue
        d = row_div(r)
        out[no] = d if out.get(no, d) == d else ""
    return out


def _pool(data: dict, div: str | None) -> list[dict]:
    """찾을 행: 시딩 URL 행은 빼고, div 를 주면 그 사업부 행만."""
    return [r for r in data["rows"] if not is_seeding(r) and (div is None or row_div(r) == div)]


def _same_no(r: dict, site_no) -> bool:
    return bool(site_no) and str(r.get("siteNo", "")).strip() == str(site_no).strip()


def _is_active(r: dict) -> bool:
    return _to_int(r.get("qty")) is not None and bool(str(r.get("name", "")).strip())


def _matched_rows(data: dict, site_no: str | None, site_name: str, div: str | None) -> list[dict]:
    """그 사이트의 행: 사이트번호·사이트이름이 '둘 다' 맞는 행 (2026-12-11, VD 시트에 번호가 잘못 적힌 행이 있어서).
    둘 다 맞는 행이 없으면 예전처럼 사이트번호만, 그것도 없으면 사이트이름만으로 찾는다."""
    pool = _pool(data, div)
    want = _site_key(site_name)
    by_no = [r for r in pool if _same_no(r, site_no)]
    both = [r for r in by_no if _site_key(r.get("site")) == want]
    return both or by_no or [r for r in pool if _site_key(r.get("site")) == want]


def sheet_conflicts(data: dict, site_no: str | None, site_name: str, div: str | None = None) -> list[dict]:
    """구글시트 확인이 필요한 활성 행: 사이트번호와 사이트이름 중 '하나만' 맞는 행.
    (예: 이 사이트 번호인데 다른 사이트 이름 / 이 사이트 이름인데 다른 번호). 그 사이트 목록에는 넣지 않는다."""
    pool = _pool(data, div)
    want = _site_key(site_name)
    if not any(_same_no(r, site_no) and _site_key(r.get("site")) == want for r in pool):
        return []                       # 둘 다 맞는 행이 없으면 예전 방식으로 찾으므로 따로 알리지 않음
    out = []
    for r in pool:
        same_no, same_name = _same_no(r, site_no), _site_key(r.get("site")) == want
        if same_no != same_name and _is_active(r):
            out.append({"row": r.get("row"), "tab": str(r.get("tab", "")), "siteNo": str(r.get("siteNo", "")).strip(),
                        "site": str(r.get("site", "")).strip(), "name": str(r.get("name", "")).strip(),
                        "kind": "번호 같음, 이름 다름" if same_no else "이름 같음, 번호 다름"})
    return out


def expected_for(data: dict, site_no: str | None, site_name: str, div: str | None = None) -> list[dict]:
    """그 사이트의 활성 행(수량 있음)을 시트 순서대로. 못 찾으면 빈 목록. div 를 주면 그 사업부 행에서만 찾는다."""
    picked = _matched_rows(data, site_no, site_name, div)
    out = []
    for r in picked:
        qty = _to_int(r.get("qty"))
        if qty is None or not str(r.get("name", "")).strip():
            continue                                    # 비활성 행 (사이트 정지, 제품 없음 등)
        out.append({"name": str(r["name"]).strip(), "qty": qty,
                    "collector_no": str(r.get("collectorNo", "")).strip(),
                    "status": str(r.get("status", "")).strip(),
                    # v2 2차 링크확인·구글시트 수량갱신용 (v1 은 쓰지 않음)
                    "url": str(r.get("url", "")).strip(),
                    "note": str(r.get("note", "")).strip(),
                    "row": r.get("row")})
    return out
