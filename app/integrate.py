# -*- coding: utf-8 -*-
"""
v2 통합 가공: SECTION_DATA 파일 여러 개(여러 사이트)  ->  사업부마다 {사업부}_통합_{M}월{D}일.xlsx 하나

사업부 나누기 (2026-12-11, DA + VD)
  - 웹앱이 DA_수집원·VD_수집원 두 탭을 읽어 행마다 사업부(div)를 붙여 준다 (apps_script/Code.gs).
  - 원본의 사이트번호로 DA / VD 를 나눈다 (두 사업부 번호는 겹치지 않음). DA_통합_…, VD_통합_… 를 따로 만든다.
  - 어느 목록에도 없는 사이트 파일은 건드리지 않고 남기고, 실행 창과 결과 파일 3차 '참고 목록'에 알린다.
  - 특이사항이 '*시딩 URL수집'인 행은 모두 뺀다. 시딩 행만 있는 사이트번호의 파일은 처리하지 않고 남긴다.
  - 기준 목록은 그 사업부 행에서만 찾고, 사이트번호·사이트이름이 둘 다 맞는 행만 쓴다.
    하나만 맞는 행(구글시트에 번호가 잘못 적힌 행)은 빼고 '구글시트 확인'으로 알린다.

결과 파일 (사업부마다)
  1차 수량비교         : 사이트별 원본 집계(A:D) + 구글시트 기준 목록과 비교(F:L) → 전체·일부 미수집 '후보'
  2차 수량갱신         : 후보의 링크를 열어 실수량을 입력 → 최종 판정 (초과 수집은 참고, 확인 선택). 메모 칸.
                        실수량이 시트와 다르면 '구글시트 갱신'(시트 행, 기존 → 실수량). 공용 시트는 사람이 고친다
  3차 요청목록         : 보고 양식(팀/날짜/담당자/사이트/구분/내용)에 값으로 붙여넣는 줄. 2차 최종 판정을 따라감 (팀 기본값 = 사업부)
                        '수집 : 일부미수집'(전체·일부 미수집) / '수집 : 기타오류'(섹션 제목·링크 미수집 N개 검토요청)
                        그 아래 '참고 목록' (붙여넣지 않음): 경고, 수집원명·번호 다름, 오타, 목록 없음, 초과 수집, 링크 중복
                        (예전 '참고 사항' 시트를 짧게 줄여 합침)
  중복링크모음         : 중복 링크마다 사이트 / 수집원 / 횟수 / 제목 / 링크 (중복이 있을 때만)
  (통합) SECTION_DATA : 원본 데이터를 모두 이어 붙임 (맨 끝 열 = 원본 파일 이름)
  (숨김) _계산         : 3차를 빈 줄 없이 모으는 계산

규칙 (v2_통합판_계획.md 참고)
  - 받은 파일이 있는 사이트만 비교한다. 기준 목록(구글시트)은 수량이 있는 수집원만 쓴다.
  - 수집원은 수집원번호로 짝을 맞추고, 번호로 못 찾으면 이름(공백 없앰, 대소문자 무시)으로 찾는다.
  - 개수는 v1 피벗과 같다: 수집원명이 있는 행을 센다 (제목·링크가 빈 행도 포함).
  - 기준 목록을 받지 못하면 아무것도 만들지 않고 멈춘다 (원본은 그대로).
  - 같은 사이트 파일이 여러 개면 가장 최근 것만 쓰고, 나머지는 건드리지 않고 남긴다.

사용법
  python integrate.py                  Downloads 의 SECTION_DATA*.xlsx 전부
  python integrate.py 파일.xlsx ...     지정한 파일만
  옵션: --keep 원본을 휴지통으로 보내지 않음 / --out 폴더 결과 저장 위치 / --open 결과를 엑셀로 열기
"""
from __future__ import annotations

import argparse
import ctypes
import os
import re
import sys
from collections import Counter, defaultdict
from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

import master
import process
from process import _BOLD, _HEADER_FILL, _INPUT_FILL, _LINE, _NOTE_FONT, _TYPO_FILL, _TYPO_FONT, _BANNER_FONT

log = process.log

SUMMARY_SHEET = "1차 수량비교"
CHECK_SHEET = "2차 수량갱신"                # 예전 이름 2차 링크확인 (구글시트 수량갱신 시트를 합침)
DUP_SHEET = "중복링크모음"
FINAL_SHEET = "3차 요청목록"                # 예전 이름 3차 최종목록
CALC_SHEET = "_계산"                         # 숨김: 3차를 빈 줄 없이 모으는 계산
DATA_SHEET = "(통합) SECTION_DATA"
DROP_PARTIAL = "수집 : 일부미수집"          # 보고 양식 드롭다운 값과 글자까지 같아야 함
DROP_OTHER = "수집 : 기타오류"
TEAM = "DA"                                 # 보고 양식 첫 칸 기본값 (3차 시트에서 바꿀 수 있음)
PERSON = "AI"                               # 담당자 기본값 (3차 시트에서 바꿀 수 있음)
SOURCE_COL = "원본파일"
FIRST_ROW = 4
WATCHER_MUTEX = "Local\\section_data_auto_watcher"

_SOURCE_HEADER_FILL = _HEADER_FILL                              # 왼쪽 원본 집계 머리글: 연한 파랑 (v1 과 같음)
_MASTER_HEADER_FILL = PatternFill("solid", fgColor="E4DFEC")    # 오른쪽 구글시트 비교 머리글: 연한 보라
# 초록은 '수량 갱신 필요' 표시에만 쓴다 (머리글과 겹치지 않게)
_OVER_FILL = PatternFill("solid", start_color="E2EFDA", end_color="E2EFDA")   # 연한 초록
_OVER_FONT = Font(bold=True, color="375623")
OVER_TEXT = "수량 갱신 필요"
BIG_GAP = 10                # 또는 이만큼 이상 적으면 비율과 상관없이 '일부 미수집' (시트 O6, 2026-11-30 6개 → 2026-12-01 10개, 사용자 지정)
OVER_THRESHOLD = 0.20       # '수량 갱신 필요' 기준 초과율 기본값 (시트 O7 에서 바꿀 수 있음)
OVER_MIN_COUNT = 5          # 그리고 최소 이만큼 많아야 함 (시트 O8 에서 바꿀 수 있음)
_NOT_LISTED_FILL = PatternFill("solid", fgColor="FFD8A8")      # 주황: 구글시트 목록에 없는 수집원
# 1차 판정 색 = 판정 기준 칸 색 (2026-12-11 사용자 디자인). start/end 둘 다 넣어 조건부서식·일반 칸 모두에 씀
_SHORT_FILL = PatternFill("solid", start_color="FCD5B4", end_color="FCD5B4")   # 복숭아: 부족률·최소 차이
_SHORT_FONT = Font(bold=True, color="C65911")
_BIG_FILL = PatternFill("solid", start_color="B7DEE8", end_color="B7DEE8")     # 하늘: 큰 차이
_BIG_FONT = Font(bold=True, color="1F4E79")
_OVER2_FILL = PatternFill("solid", start_color="C4D79B", end_color="C4D79B")   # 올리브: 초과율·최소 초과 (수량 갱신 필요)
_OVER2_FONT = Font(bold=True, color="375623")
_MISSING_FILL = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
_MISSING_FONT = Font(bold=True, color="9C0006")
_PARTIAL_FILL = PatternFill("solid", start_color="FCE4D6", end_color="FCE4D6")
_PARTIAL_FONT = Font(bold=True, color="C65911")
_DIFF_FONT = Font(color="9C0006")
_SITE_LINE = Border(top=Side(style="thin", color="808080"))         # 사이트가 바뀌는 행
_NO_MASTER_FONT = Font(italic=True, color="9C0006")
_TITLE_FONT = Font(bold=True)                                      # 시트 제목 (글자 크기는 시트 기본 크기를 따름)
_GUIDE_FONT = Font(size=11, color="1F4E79")                     # 사람이 읽는 안내 문구 (작은 회색 기울임 대신)


class IntegrateError(Exception):
    """통합 가공을 시작할 수 없음 (아무것도 만들지 않고 멈춤)."""


# ---------------------------------------------------------------- 원본 읽기
@dataclass
class Source:
    path: Path
    headers: list[str]
    rows: list[list]
    site: str
    site_no: str | None
    dates: Counter
    latest: datetime                # 가장 늦은 수집일시 (같은 사이트 파일 중 최근 것 고를 때)

    @property
    def key(self) -> str:
        return f"no:{self.site_no}" if self.site_no else f"name:{master._site_key(self.site)}"


def _header_index(headers: list[str], *names: str) -> int | None:
    want = [n.casefold() for n in names]
    for i, h in enumerate(headers):
        if h.casefold() in want:
            return i
    return None


_DATETIME_RE = re.compile(r"(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})(?:\D+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?")


def _to_datetime(value) -> datetime | None:
    """'2026-11-26 18:57:7' 처럼 0이 빠진 시각도 읽는다 (글자 비교로는 순서가 틀림)."""
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    m = _DATETIME_RE.search(str(value or ""))
    if not m:
        return None
    try:
        return datetime(*(int(x) if x else 0 for x in m.groups()))
    except ValueError:
        return None


def read_source(path: Path) -> Source:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = process._data_sheet(wb)
        it = ws.iter_rows(values_only=True)
        first = next(it, None)
        if not first:
            raise process.SourceFormatError("빈 파일입니다.")
        headers = [str(h).strip() if h is not None and str(h).strip() else f"열{i + 1}"
                   for i, h in enumerate(first)]
        missing = [h for h in process.REQUIRED_HEADERS if h not in headers]
        if missing:
            raise process.SourceFormatError(f"필수 열이 없습니다: {', '.join(missing)}")
        width = len(headers)
        rows = []
        for r in it:
            if r is None or all(process._is_blank(v) for v in r):
                continue
            r = list(r[:width]) + [None] * (width - len(r))
            rows.append(r)
    finally:
        wb.close()

    i_site, i_date = headers.index("사이트명"), headers.index("수집일시")
    i_site_no = _header_index(headers, "사이트번호")
    sites, site_nos, dates = Counter(), Counter(), Counter()
    latest = datetime.min
    for r in rows:
        if not process._is_blank(r[i_site]):
            sites[str(r[i_site]).strip()] += 1
        if i_site_no is not None and not process._is_blank(r[i_site_no]):
            site_nos[str(r[i_site_no]).strip()] += 1
        d = process._to_date(r[i_date])
        if d:
            dates[d] += 1
        dt = _to_datetime(r[i_date])
        if dt and dt > latest:
            latest = dt
    if not sites:
        raise process.SourceFormatError("사이트명 값이 없습니다.")
    if len(sites) > 1:
        log.warning("%s: 사이트가 여러 개 섞여 있음 %s -> 가장 많은 것으로 봄", path.name, dict(sites))
    return Source(path, headers, rows, sites.most_common(1)[0][0],
                  site_nos.most_common(1)[0][0] if site_nos else None, dates, latest)


# ---------------------------------------------------------------- 사이트별 분석
@dataclass
class Collector:
    no: str
    names: Counter = field(default_factory=Counter)
    count: int = 0
    listed: bool = False            # 구글시트 기준 목록에 있음

    @property
    def name(self) -> str:
        return self.names.most_common(1)[0][0] if self.names else ""


@dataclass
class SiteResult:
    source: Source
    collectors: list[Collector]                  # 원본 집계 (이름 가나다순)
    expected: list[dict] | None                  # 기준 목록 + collected (None = 구글시트에 없는 사이트)
    typos: list[dict]
    both_blank: int = 0                          # 제목·링크 둘 다 빈 행
    title_only: int = 0                          # 제목만 빈 행
    link_only: int = 0                           # 링크만 빈 행
    link_rows: int = 0                           # 링크가 있는 행
    unique_links: int = 0
    dup_cross: int = 0                           # 여러 수집원에 걸친 중복 링크 수
    dup_within: int = 0                          # 같은 수집원 안에서 중복된 링크 수
    dup_collectors: list[str] = field(default_factory=list)
    dup_links: list[dict] = field(default_factory=list)          # 중복 링크 상세 {link, names(Counter), title}
    mismatches: list[dict] = field(default_factory=list)         # 구글시트와 이름/번호가 다른 수집원
    missing_cols: list[str] = field(default_factory=list)        # 원본에 없는 점검용 열 ('제목', 'Link')
    sheet_conflicts: list[dict] = field(default_factory=list)    # 구글시트에서 사이트번호·이름 중 하나만 맞는 행

    def skipped_check_text(self) -> str:
        """열이 없어 못 한 점검 (3차 참고 목록 '점검 못 함' 줄). 없으면 ''."""
        if not self.missing_cols:
            return ""
        skipped = []
        if "제목" in self.missing_cols:
            skipped.append("제목 미수집")
        if "Link" in self.missing_cols:
            skipped += ["링크 미수집", "링크 중복"]
        return f"{'·'.join(self.missing_cols)} 열 없음 → {'·'.join(skipped)} 점검 안 함"

    @property
    def site(self) -> str:
        return self.source.site

    @property
    def dup_extra(self) -> int:
        return self.link_rows - self.unique_links

    def other_error_lines(self) -> list[str]:
        """3차 '수집 : 기타오류' 설명 칸 (0이 아닌 것만)."""
        lines = []
        # 문구는 사용자 지정 (2026-11-27): '섹션 … 미수집 N개 검토요청'
        if self.both_blank:
            lines.append(f"섹션 제목, 링크 미수집 {self.both_blank}개 검토요청")
        if self.title_only:
            lines.append(f"섹션 제목 미수집 {self.title_only}개 검토요청")
        if self.link_only:
            lines.append(f"섹션 링크 미수집 {self.link_only}개 검토요청")
        return lines

    def judge(self, ratio: float = process.SHORTFALL_THRESHOLD, min_count: int = process.SHORTFALL_MIN_COUNT,
              over_ratio: float = None, over_min: int = None):
        """(전체 미수집, 일부 미수집, 수량 갱신 필요) 이름들 - 엑셀 L열 수식과 같은 규칙 (기본 기준값).
        수량 갱신 필요 = 초과 기준(초과율·최소 초과) 이상 '많이' 수집된 경우."""
        out = {"전체 미수집": [], "일부 미수집": [], OVER_TEXT: []}
        for e in self.expected or []:
            kind = classify(e, ratio, min_count, over_ratio, over_min)
            if kind:
                out[kind].append(e["name"])
        return out["전체 미수집"], out["일부 미수집"], out[OVER_TEXT]


def classify(e: dict, ratio: float = process.SHORTFALL_THRESHOLD, min_count: int = process.SHORTFALL_MIN_COUNT,
             over_ratio: float = None, over_min: int = None, big_gap: int = BIG_GAP) -> str:
    """1차 판정 (엑셀 1차 수량비교 L열과 같은 규칙): '전체 미수집' / '일부 미수집' / '수량 갱신 필요' / ''.
    일부 미수집 = (부족률 ≥ ratio 그리고 차이 ≥ min_count) 또는 차이 ≥ big_gap (큰 수집원은 비율이 낮아도 잡히게)."""
    over_ratio = OVER_THRESHOLD if over_ratio is None else over_ratio
    over_min = OVER_MIN_COUNT if over_min is None else over_min
    qty, got = e["qty"], e["collected"]
    if qty <= 0:
        return ""
    if got == 0:
        return "전체 미수집"
    if ((qty - got) / qty >= ratio and qty - got >= min_count) or qty - got >= big_gap:
        return "일부 미수집"
    if (got - qty) / qty >= over_ratio and got - qty >= over_min:
        return OVER_TEXT
    return ""


def _name_key(name: str) -> str:
    return process.normalize_name(name).casefold()


def analyze(src: Source, master_data: dict, div: str | None = None) -> SiteResult:
    """div 를 주면 그 사업부(DA/VD) 기준 목록에서만 찾는다."""
    h = src.headers
    i_name = h.index("수집원명")
    i_no = _header_index(h, "수집원번호")
    i_title = _header_index(h, "제목")
    i_link = _header_index(h, "Link", "링크", "URL")

    groups: dict[str, Collector] = {}
    renamed: dict[str, str] = {}
    typo_ids: dict[str, set[str]] = defaultdict(set)
    res = SiteResult(src, [], None, [])
    links: dict[str, list[str]] = defaultdict(list)
    titles: dict[str, str] = {}

    for r in src.rows:
        raw = "" if process._is_blank(r[i_name]) else str(r[i_name]).strip()
        name = process.normalize_name(raw)
        no = "" if i_no is None or process._is_blank(r[i_no]) else str(r[i_no]).strip()
        if raw:                                              # v1 피벗과 같음: 이름이 있는 행만 센다
            if name != raw:
                renamed[raw] = name
                if no:
                    typo_ids[raw].add(no)
            key = f"no:{no}" if no else f"name:{name.casefold()}"
            c = groups.setdefault(key, Collector(no))
            c.names[name] += 1
            c.count += 1

        t_blank = i_title is not None and process._is_blank(r[i_title])
        l_blank = i_link is not None and process._is_blank(r[i_link])
        if t_blank and l_blank:
            res.both_blank += 1
        elif t_blank:
            res.title_only += 1
        elif l_blank:
            res.link_only += 1
        if i_link is not None and not l_blank:
            link = str(r[i_link]).strip()
            links[link].append(name or "(이름 없음)")
            if not t_blank and i_title is not None:
                titles.setdefault(link, str(r[i_title]).strip())

    res.missing_cols = [n for n, i in (("제목", i_title), ("Link", i_link)) if i is None]
    if res.missing_cols:                # 결과 파일 3차 참고 목록에도 '점검 못 함'으로 보여 줌 (2026-11-30)
        log.warning("%s: %s", src.path.name, res.skipped_check_text())

    res.link_rows = sum(len(v) for v in links.values())
    res.unique_links = len(links)
    dup_names = set()
    for link, names in links.items():
        if len(names) > 1:
            dup_names.update(names)
            if len(set(names)) > 1:
                res.dup_cross += 1
            if len(set(names)) < len(names):
                res.dup_within += 1
            res.dup_links.append({"link": link, "names": Counter(names), "title": titles.get(link, "")})
    res.dup_collectors = sorted(dup_names, key=str.casefold)
    res.dup_links.sort(key=lambda d: (sorted(n.casefold() for n in d["names"]), d["title"].casefold()))
    res.typos = [{"ids": ", ".join(sorted(typo_ids.get(raw, ()))), "raw": raw, "name": nm}
                 for raw, nm in sorted(renamed.items())]

    # 기준 목록과 짝 맞추기: 수집원번호 -> 이름
    expected = master.expected_for(master_data, src.site_no, src.site, div)
    res.sheet_conflicts = master.sheet_conflicts(master_data, src.site_no, src.site, div)
    if expected:
        by_name: dict[str, list[Collector]] = defaultdict(list)
        for c in groups.values():
            for nm in c.names:
                by_name[_name_key(nm)].append(c)
        for e in expected:
            c = groups.get(f"no:{e['collector_no']}") if e["collector_no"] else None
            if c is None:
                c = next((x for x in by_name.get(_name_key(e["name"]), []) if not x.listed), None)
            e["collected"] = c.count if c else 0
            e["matched_by"] = "" if c is None else ("번호" if c.no and c.no == e["collector_no"] else "이름")
            if c:
                c.listed = True
                # 구글시트와 다른 점: 번호가 같은데 이름이 다름(공백만 다른 건 '오타'로 따로 알림) / 이름으로 찾았는데 번호가 다름
                if e["matched_by"] == "번호" and c.name != process.normalize_name(e["name"]):
                    res.mismatches.append({"kind": "이름", "no": c.no, "source": c.name, "sheet": e["name"],
                                           "case_only": _name_key(c.name) == _name_key(e["name"])})
                elif e["matched_by"] == "이름" and c.no and e["collector_no"]:
                    res.mismatches.append({"kind": "번호", "name": e["name"], "source": c.no,
                                           "sheet": e["collector_no"]})
        res.expected = expected
    res.collectors = sorted(groups.values(), key=lambda c: c.name.casefold())
    return res


# ---------------------------------------------------------------- 결과 시트
def _hdr(ws, row, col, text, fill=_HEADER_FILL):
    c = ws.cell(row, col, text)
    c.font = _BOLD
    c.fill = fill
    c.border = Border(bottom=_LINE)


def build_summary(ws, results: list[SiteResult], fetched: str, tab: str = "") -> int:
    """1차 수량비교 시트 (예전 이름 수집원수량비교). 반환: 마지막 데이터 행."""
    no_master = [r.site for r in results if r.expected is None]
    typos = [(r.site, t) for r in results for t in r.typos]

    banners = []
    if no_master:
        banners.append(f"구글시트에 없는 사이트 {len(no_master)}개 ({', '.join(no_master)}) - 비교 못 함")
    if typos:
        banners.append(f"수집원명 오타 {len(typos)}건 - 수집 시스템에서 이름 수정 필요 (오른쪽 N10 표)")    # 표 제목 N10
    if banners:
        ws["A1"] = "※ " + " / ".join(banners)
        ws["A1"].font = _BANNER_FONT
        for col in range(1, 18):
            ws.cell(1, col).fill = _TYPO_FILL
    ws["A2"] = "※ 왼쪽 A:D = 원본 집계 (주황 = 구글시트 목록에 없는 수집원)"
    ws["A2"].font = _NOTE_FONT
    ws["F2"] = (f"※ 오른쪽 F:L = 구글시트 기준 목록{f' ({tab})' if tab else ''}과 비교 (받은 시각 {fetched}). "
                f"I열 시트수량을 고치면 차이·판정이 다시 계산됩니다.")
    ws["F2"].font = _NOTE_FONT

    for col, text in enumerate(("사이트명", "수집원번호", "수집원명", "개수"), start=1):
        _hdr(ws, 3, col, text, _SOURCE_HEADER_FILL)
    for col, text in enumerate(("사이트명", "수집원번호", "수집원명", "시트수량", "수집수량", "차이", "판정"),
                               start=6):
        _hdr(ws, 3, col, text, _MASTER_HEADER_FILL)

    # 판정 기준 (2026-12-11 사용자 디자인): 칸 색 = 그 기준으로 걸린 판정 색 (범례 역할)
    #   부족률·최소 차이 = 복숭아 / 큰 차이 = 하늘 / 초과율·최소 초과 = 올리브. 설명 문구는 숫자를 따라 바뀌는 수식
    _hdr(ws, 3, 14, "판정 기준", _MASTER_HEADER_FILL)
    for row, label, value, fmt, fill, note, note_color in (
        (4, "부족률", process.SHORTFALL_THRESHOLD, "0%", _SHORT_FILL, '="← "&TEXT(O4,"0%")&" 이상 차이나면서"', "000000"),
        (5, "최소 차이", process.SHORTFALL_MIN_COUNT, '0"개"', _SHORT_FILL,
         '="← "&O5&"개 수량 차이나야 일부 미수집"', "000000"),
        (6, "큰 차이", BIG_GAP, '0"개"', _BIG_FILL,
         '="← 또는 % 비율과 상관없이 "&O6&"개 이상 차이는 일부 미수집"', "000000"),
        (7, "초과율", OVER_THRESHOLD, "0%", _OVER2_FILL, '="← "&TEXT(O7,"0%")&" 이상 차이나면서"', "808080"),
        (8, "최소 초과", OVER_MIN_COUNT, '0"개"', _OVER2_FILL,
         f'="← "&O8&"개 수량 차이나야 {OVER_TEXT}"', "808080"),
    ):
        ws.cell(row, 14, label)
        c = ws.cell(row, 15, value)
        c.number_format = fmt
        c.fill = fill
        c.alignment = Alignment(horizontal="center")
        ws.cell(row, 16, note).font = Font(bold=True, size=9, color=note_color)

    r = FIRST_ROW
    for res in results:
        left = res.collectors
        right = res.expected if res.expected is not None else []
        height = max(len(left), len(right), 1)
        for i, c in enumerate(left):
            row = r + i
            ws.cell(row, 1, res.site)
            ws.cell(row, 2, int(c.no) if c.no.isdigit() else (c.no or "-")).alignment = Alignment(horizontal="left")
            ws.cell(row, 3, c.name)
            ws.cell(row, 4, c.count)
            if res.expected is not None and not c.listed:
                for col in (2, 3):
                    ws.cell(row, col).fill = _NOT_LISTED_FILL
        if res.expected is None:
            ws.cell(r, 6, res.site)
            ws.cell(r, 8, "구글시트 목록 없음").font = _NO_MASTER_FONT
        for i, e in enumerate(right):
            row = r + i
            e["sum_row"] = row                                  # 2차 수량갱신이 이 행의 I·J·L 을 가리킴
            ws.cell(row, 6, res.site)
            no = e["collector_no"]
            ws.cell(row, 7, int(no) if no.isdigit() else (no or "-")).alignment = Alignment(horizontal="left")
            ws.cell(row, 8, e["name"])
            ws.cell(row, 9, e["qty"])
            ws.cell(row, 10, e["collected"])
            ws.cell(row, 11, f'=IF(I{row}="","",I{row}-J{row})')
            ws.cell(row, 12, (f'=IF(OR(I{row}="",I{row}=0),"",IF(J{row}=0,"전체 미수집",'
                              f'IF(OR(AND(K{row}/I{row}>=$O$4,K{row}>=$O$5),K{row}>=$O$6),"일부 미수집",'
                              f'IF(AND(-K{row}/I{row}>=$O$7,-K{row}>=$O$8),"{OVER_TEXT}",""))))'))
        for col in (1, 2, 3, 4, 6, 7, 8, 9, 10, 11, 12):       # 사이트 경계선
            ws.cell(r, col).border = _SITE_LINE
        r += height
    last = max(r - 1, FIRST_ROW)

    # 판정 색 (K·L 둘 다, 2026-12-11 사용자 색 기준). 조건부서식은 먼저 넣은 것이 우선이고 모두 stopIfTrue,
    # K열의 '차이 ≠ 0 이면 빨간 글자'는 맨 뒤에 넣어 판정 색 칸의 글자를 덮지 않게 한다.
    #   수량 갱신 필요 = 올리브 / 전체 미수집 = 빨강 / 일부 미수집: 부족률·최소 차이로 걸림 = 복숭아, 큰 차이로만 걸림 = 하늘
    f = FIRST_ROW
    kl = f"K{f}:L{last}"
    for formula, fill, font in (
        (f'$L{f}="{OVER_TEXT}"', _OVER2_FILL, _OVER2_FONT),
        (f'$L{f}="전체 미수집"', _MISSING_FILL, _MISSING_FONT),
        (f'AND($L{f}="일부 미수집",$K{f}/$I{f}>=$O$4,$K{f}>=$O$5)', _SHORT_FILL, _SHORT_FONT),
        (f'$L{f}="일부 미수집"', _BIG_FILL, _BIG_FONT),
    ):
        ws.conditional_formatting.add(kl, FormulaRule(formula=[formula], fill=fill, font=font, stopIfTrue=True))
    ws.conditional_formatting.add(f"K{f}:K{last}",
                                  FormulaRule(formula=[f'AND(K{f}<>"",K{f}<>0)'], font=_DIFF_FONT))

    # 수집원명 오타 표 (N10 제목, N11 머리글, N12~)
    if typos:
        ws["N10"] = "수집원명 오타 (수정 필요)"
        ws["N10"].font = _TYPO_FONT
        for col, text in enumerate(("사이트명", "수집원번호", "원본 이름 (오타)", "올바른 이름"), start=14):
            _hdr(ws, 11, col, text)
            ws.cell(11, col).fill = _TYPO_FILL
        for i, (site, t) in enumerate(typos):
            row = 12 + i
            ws.cell(row, 14, site)
            ws.cell(row, 15, int(t["ids"]) if t["ids"].isdigit() else (t["ids"] or "-")).alignment = \
                Alignment(horizontal="left")
            ws.cell(row, 16, f'"{t["raw"]}"')
            ws.cell(row, 17, t["name"])

    widths = {"A": 20, "B": 11, "C": 18, "D": 7, "E": 2, "F": 20, "G": 11, "H": 18, "I": 9, "J": 9,
              "K": 7, "L": 14, "M": 2, "N": 18, "O": 11, "P": 30, "Q": 18}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"
    return last


# ---------------------------------------------------------------- 3차·참고 공통
_REPORT_HEADERS = ("팀", "날짜", "담당자", "사이트", "구분", "내용")
_REPORT_WIDTHS = {"A": 6, "B": 9, "C": 10, "D": 22, "E": 20, "F": 60}
_LINE_HEIGHT = 13.5                 # 3차 한 줄 높이 (맑은 고딕 10pt, 2026-12-11 사용자 디자인)
_RED = (PatternFill("solid", fgColor="FFC7CE"), _TYPO_FONT)
_REF_STYLES = {                     # 3차 아래 '참고' 구분 칸 색 (1차 수량비교와 같은 뜻)
    "구글시트에 없음": _RED,             # ↓ 경고 (맨 위에 먼저)
    "쓰지 않은 파일": _RED,
    "읽지 못한 파일": _RED,
    "날짜 여러 개": _RED,
    "점검 못 함": _RED,
    "목록에 없는 사이트": _RED,      # DA·VD 어느 목록에도 없어 처리하지 않고 남긴 파일 (2026-12-11)
    "시딩 URL": (PatternFill("solid", fgColor="EDEDED"), Font(bold=True, color="595959")),   # 시딩 URL 수집 번호 파일 (남김)
    "목록 못 받음": _RED,            # 웹앱이 한 사업부 탭을 못 읽음
    "구글시트 확인": _RED,           # 구글시트에서 사이트번호·이름 중 하나만 맞는 행
    "수집원명 다름": _RED,
    "수집원번호 다름": _RED,
    "수집원명 오타": _RED,
    "구글시트 목록에 없음": (PatternFill("solid", fgColor="FFD8A8"), Font(bold=True, color="C65911")),
    OVER_TEXT: (PatternFill("solid", fgColor="E2EFDA"), _OVER_FONT),
    "링크 중복": (PatternFill("solid", fgColor="EDEDED"), Font(bold=True, color="595959")),
}


def _sum_ref(col: str, last: int) -> str:
    return f"'{SUMMARY_SHEET}'!${col}${FIRST_ROW}:${col}${last}"


def _none_row(ws, row: int, text: str = "없음", col: int = 1) -> int:
    ws.cell(row, col, text).font = _NOTE_FONT
    return row + 1


def _title(ws, title: str, note: str | None = None, guide: bool = False) -> None:
    ws["A1"] = title
    ws["A1"].font = _TITLE_FONT
    if note:
        ws["A2"] = note
        ws["A2"].font = _GUIDE_FONT if guide else _NOTE_FONT


FONT_NAME = "맑은 고딕"
_SHEET_FONT_SIZE = {CHECK_SHEET: 10, FINAL_SHEET: 10, DUP_SHEET: 10, DATA_SHEET: 9}   # 2026-12-11 사용자 디자인
_ROW_HEIGHT = {10: 13.5, 9: 12.0}                                   # 맑은 고딕 글자 크기별 한 줄 높이


def _apply_fonts(wb) -> None:
    """글꼴을 사용자 디자인대로: 통합 문서 기본 글꼴 = 맑은 고딕 11 (이름을 안 정한 모든 칸이 따름),
    2차·3차·중복링크는 모든 칸 10, 원본은 머리글 10·내용 9. 1차·계산 시트는 11 그대로 (1차 기준 설명은 9)."""
    wb._fonts[0] = Font(name=FONT_NAME, sz=11, family=2, scheme=None)     # 0번 = 기본(Normal) 글꼴
    for ws in wb.worksheets:
        size = _SHEET_FONT_SIZE.get(ws.title)
        if size is None:
            continue
        for cell in list(ws._cells.values()):           # 있는 칸만 (빈 칸을 새로 만들지 않게)
            f = copy(cell.font)
            f.sz = 10 if ws.title == DATA_SHEET and cell.row == 1 else size
            cell.font = f
        _fit_rows(ws, size)


def _text_width(text: str) -> int:
    """대략적인 글자 폭 (한글·한자·이모지 = 2, 나머지 = 1)."""
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in text)


def _fit_rows(ws, size: int) -> None:
    """줄 높이를 글자 크기에 맞춤. 엑셀 기본 줄 높이는 11pt 기준(16.5)이라 10pt·9pt 시트에서 줄이 헐렁해지므로
    한 줄짜리 줄은 높이를 정해 준다. 여러 줄로 보일 수 있는 줄(감싼 글자가 길거나 줄바꿈 있음)은 정하지 않고
    엑셀이 열 때 맞추게 둔다 (높이를 정하면 둘째 줄이 가려짐). 이미 높이를 정한 줄은 그대로."""
    rows = defaultdict(list)
    for cell in ws._cells.values():
        rows[cell.row].append(cell)
    for r in range(1, ws.max_row + 1):                  # 빈 줄도 (사용자 디자인: 시트 전체가 같은 줄 높이)
        cells = rows.get(r, [])
        if ws.row_dimensions[r].height is not None:
            continue
        multi = False
        for c in cells:
            v = c.value
            if c.alignment.wrap_text and isinstance(v, str) and not v.startswith("="):
                width = ws.column_dimensions[c.column_letter].width or 9
                if "\n" in v or _text_width(v) > width:      # 한글 폭을 2로 넉넉히 잡음: 애매하면 엑셀에 맡김
                    multi = True
                    break
        if not multi:
            ws.row_dimensions[r].height = _ROW_HEIGHT[10 if ws.title == DATA_SHEET and r == 1 else size]


def _set_widths(ws, widths: dict) -> None:
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def _top_align(ws, row: int, ncols: int, wrap_col: int) -> None:
    for col in range(1, ncols + 1):
        ws.cell(row, col).alignment = Alignment(wrap_text=col == wrap_col, vertical="top")


# ---------------------------------------------------------------- 2차 수량갱신 시트
_CHECK_HEADERS = ("사이트", "수집원번호", "수집원명", "링크", "특이사항", "시트 수량", "수집 수량", "1차 판정",
                  "실수량", "최종 판정", "3차 요청", "시트 행", "구글시트 갱신", "메모")
_CHECK_INPUT_COLS = (9, 14)                                       # I 실수량, N 메모 (사람이 입력)
_CHECK_FIRST = 9                                                  # 2차 첫 데이터 행 (8행 = 머리글, 2026-12-11 사용자 디자인)
_CHECK_GUIDE = (                                                  # 2차 3~5행 안내 (2026-12-11 사용자 문구)
    "1. 링크별 특이사항을 참고하여, 링크 접속후 카탈로그 제품 수량 카운팅",
    "2. 카운팅한 수량을 실수량칸에 입력",
    "3. 최종 판정과 이상여부를 검토",
)
_OPTIONAL_FONT = Font(color="808080")                             # 초과 수집(참고) 줄은 회색 글자
_OPTIONAL_BAND = PatternFill("solid", fgColor="F2F2F2")           # 초과 수집(참조용) 줄 A~H 회색 바탕
_OPTIONAL_INPUT_FILL = PatternFill("solid", fgColor="FFF9E6")     # 선택 입력칸은 더 연한 노랑
# 최종 판정 문구 (2026-11-27 사용자 지정)
LINK_CHECK_TEXT = "링크 확인 요청"                                  # 수집은 됐는데 실수량 0
OVER_DUP_TEXT = "정상 ( 중복링크 확인 )"                               # 수집이 실수량보다 많음 (초과 기준 이상)
OVER_REVIEW_TEXT = "정상 ( 재수집 , 중복링크 , 수량재확인 필요 )"        # 그중 수집이 실수량의 2배 이상


@dataclass
class CheckInfo:
    """2차 수량갱신 시트의 위치 (3차 수식이 가리킴)."""
    first: int = _CHECK_FIRST
    last_required: int = _CHECK_FIRST - 1     # 필수(전체·일부 미수집 후보) 마지막 행
    last: int = _CHECK_FIRST - 1              # 선택(초과 수집) 포함 마지막 행
    rows: list[tuple[int, SiteResult, dict]] = field(default_factory=list)   # (2차 행, 사이트, 기준 목록 항목)

    def ref(self, col: str, required_only: bool = False) -> str:
        end = self.last_required if required_only else self.last
        return f"'{CHECK_SHEET}'!${col}${self.first}:${col}${max(end, self.first)}"


def _check_row(ws, row: int, r: SiteResult, e: dict, optional: bool) -> None:
    S = f"'{SUMMARY_SHEET}'!"
    s = e["sum_row"]
    no = e["collector_no"]
    ws.cell(row, 1, r.site)
    ws.cell(row, 2, int(no) if no.isdigit() else (no or "-")).alignment = Alignment(horizontal="left")
    ws.cell(row, 3, e["name"])
    # 링크는 URL 원문 그대로 (하이퍼링크 없음: 복사해서 브라우저에 붙여넣는 용도, 칸이 좁아 잘려 보여도 됨)
    ws.cell(row, 4, e.get("url", "") or "-")
    ws.cell(row, 5, e.get("note", "") or None)
    ws.cell(row, 6, f"={S}I{s}")
    ws.cell(row, 7, f"={S}J{s}")
    ws.cell(row, 8, f'=IF({S}L{s}="","",{S}L{s})')
    for col in _CHECK_INPUT_COLS:
        ws.cell(row, col).fill = _OPTIONAL_INPUT_FILL if optional else _INPUT_FILL
    I, F, G, H = f"I{row}", f"F{row}", f"G{row}", f"H{row}"
    # 최종 판정 (실수량 = 링크에서 센 실제 수량, 수집 수량과 비교)
    ws.cell(row, 10, (
        f'=IF({I}="",IF({H}="","정상 (미확인)",{H}&" (미확인)"),'
        f'IF({I}=0,IF({G}=0,"정상 (제품 없음)","{LINK_CHECK_TEXT}"),'
        f'IF({G}=0,"전체 미수집",'
        f'IF(OR(AND(({I}-{G})/{I}>={S}$O$4,{I}-{G}>={S}$O$5),{I}-{G}>={S}$O$6),"일부 미수집",'
        f'IF(AND(({G}-{I})/{I}>={S}$O$7,{G}-{I}>={S}$O$8),'
        f'IF({G}>=2*{I},"{OVER_REVIEW_TEXT}","{OVER_DUP_TEXT}"),"정상")))))'))
    ws.cell(row, 11, f'=IF(LEFT(J{row},6)="전체 미수집","전체 미수집",IF(LEFT(J{row},6)="일부 미수집","일부 미수집",""))')
    ws.cell(row, 12, e.get("row") or "-").alignment = Alignment(horizontal="left")     # 공용 시트와 같은 행 번호
    ws.cell(row, 13, f'=IF(OR({I}="",N({I})=N({F})),"",{F}&" → "&{I})').font = Font(bold=True, color="C65911")
    for col in range(1, 15):
        cell = ws.cell(row, col)
        cell.alignment = Alignment(wrap_text=col in (5, 14), vertical="top",
                                   horizontal="center" if col in (9, 13) else cell.alignment.horizontal)
        if optional and col not in _CHECK_INPUT_COLS + (13,):
            cell.font = _OPTIONAL_FONT
        if optional and col <= 8:                   # 초과 수집(참조용) 줄은 A~H 회색 바탕 (사용자 디자인)
            cell.fill = _OPTIONAL_BAND


def _alert(row: int) -> str:
    """실수량 칸을 빨갛게: 링크 확인 요청 / 수집이 실수량의 2배 이상 / 실수량이 수집의 2배 이상인 일부 미수집."""
    I, G, J = f"$I{row}", f"$G{row}", f"$J{row}"
    return (f'OR({J}="{LINK_CHECK_TEXT}",{J}="{OVER_REVIEW_TEXT}",'
            f'AND(LEFT({J},6)="일부 미수집",N({G})>0,N({I})>=2*N({G})))')


def build_check(ws, results: list[SiteResult], tab: str = "") -> CheckInfo:
    """2차 수량갱신 (예전 이름 2차 링크확인): 1차 후보의 링크를 열어 실수량을 입력하면 최종 판정을 다시 계산한다.
    구글시트에 고칠 수량(시트 행, 기존 → 실수량)도 이 시트에 함께 보여 준다 (예전 '구글시트 수량갱신' 시트를 합침).
      - 필수: 1차 '전체 미수집'·'일부 미수집' 후보
      - 선택(참고): 1차 '수량 갱신 필요'(초과 수집) - 구글시트 수량이 옛날 숫자일 수 있어 참고로 보여 줌
    최종 판정 규칙은 계획서 4장 참고. 비워 두면 1차 판정 그대로 (미확인)."""
    info = CheckInfo()
    required = [(r, e) for r in results for e in r.expected or [] if classify(e) in ("전체 미수집", "일부 미수집")]
    optional = [(r, e) for r in results for e in r.expected or [] if classify(e) == OVER_TEXT]

    # 1 제목 / 3~5 안내 / 7 '검토목록' + 열 위 메모 / 8 머리글 / 9~ 후보 (2026-12-11 사용자 디자인)
    _title(ws, CHECK_SHEET)
    for i, line in enumerate(_CHECK_GUIDE):                 # 사람이 할 일 (사용자 문구 그대로)
        ws.cell(3 + i, 1, line).font = _BOLD
    ws.cell(_CHECK_FIRST - 2, 1, "검토목록").font = _BOLD
    ws.cell(_CHECK_FIRST - 2, 5, "*링크 검토전 필수 확인")     # 특이사항 열 위
    ws.cell(_CHECK_FIRST - 2, 9, "↓카운팅 수량 입력")          # 실수량 열 위
    for col, text in enumerate(_CHECK_HEADERS, start=1):
        if col == 12 and tab:                       # 시트 행: 공용 시트 어느 탭의 행인지 (예: VD_수집원 행)
            text = f"{tab} 행"
        _hdr(ws, _CHECK_FIRST - 1, col, text, _MASTER_HEADER_FILL if col in _CHECK_INPUT_COLS else _HEADER_FILL)

    row = _CHECK_FIRST
    for r, e in required:
        _check_row(ws, row, r, e, optional=False)
        info.rows.append((row, r, e))
        row += 1
    info.last_required = row - 1                    # 후보가 없으면 first - 1 (3차 '미확인' 경고가 0이 되게)
    if not required:
        row = _none_row(ws, row, "확인할 후보 없음")

    if optional:
        row += 1
        ws.cell(row, 1, f"초과 수집 목록 {len(optional)}개 (참조용)").font = _BOLD
        ws.cell(row, 5, "구글시트 수량과 상이 > 업데이트 필요 (전일 재수집 요청, 링크 특이사항 검토)")
        for col in range(1, 9):
            ws.cell(row, col).fill = _OPTIONAL_BAND
        row += 1
        for r, e in optional:
            _check_row(ws, row, r, e, optional=True)
            info.rows.append((row, r, e))
            row += 1
    info.last = row - 1

    # (진행 상황 줄 '확인 완료 n / m'은 사용자 디자인에서 뺌, 2026-12-11)

    if info.rows:
        dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                            showErrorMessage=True, errorTitle="실수량",
                            error="0 이상의 숫자만 입력하세요 (예: 20). 사이트에 제품이 없으면 0.")
        ws.add_data_validation(dv)
        dv.add(f"I{_CHECK_FIRST}:I{info.last}")
        ws.conditional_formatting.add(f"I{_CHECK_FIRST}:I{info.last}",
                                      FormulaRule(formula=[_alert(_CHECK_FIRST)], fill=_MISSING_FILL,
                                                  font=_MISSING_FONT))
        j = f"J{_CHECK_FIRST}:J{info.last}"
        J = f"J{_CHECK_FIRST}"
        for formula, fill, font in (
            (f'ISNUMBER(SEARCH("미확인",{J}))', _INPUT_FILL, Font(bold=True, color="7F6000")),
            (f'LEFT({J},6)="전체 미수집"', _MISSING_FILL, _MISSING_FONT),
            (f'LEFT({J},6)="일부 미수집"', _PARTIAL_FILL, _PARTIAL_FONT),
            (f'OR({J}="{LINK_CHECK_TEXT}",{J}="{OVER_REVIEW_TEXT}")', _MISSING_FILL, _MISSING_FONT),
            (f'LEFT({J},2)="정상"', None, Font(color="808080")),
        ):
            ws.conditional_formatting.add(j, FormulaRule(formula=[formula], fill=fill, font=font, stopIfTrue=True))

    _set_widths(ws, {"A": 20, "B": 11, "C": 17, "D": 10, "E": 26, "F": 9, "G": 9, "H": 14, "I": 10, "J": 40,
                     "K": 11, "L": 13, "M": 13, "N": 24})
    ws.freeze_panes = f"A{_CHECK_FIRST}"
    return info


# ---------------------------------------------------------------- 3차 요청목록 시트 (빈 줄 없이 모으기)
# 2차 입력에 따라 줄이 생기고 없어지므로, 숨은 '_계산' 시트에 후보 줄을 모두 만들고 '보고할 줄'에만 순번을 매긴 뒤
# 3차는 순번 1, 2, 3 ... 을 차례로 가져온다 (INDEX/MATCH, 모든 엑셀 버전에서 동작).
def _calc_block(calc, col0: int, headers: tuple, rows: list[list], include: str) -> tuple[str, str]:
    """calc 시트의 col0 열부터 블록을 만든다. rows = 줄마다 값/수식 목록, include = 포함 조건 수식 ({r} = 행).
    반환: (첫 값 열 문자, 순번 열 문자)."""
    from openpyxl.utils import get_column_letter as L
    n_val = len(headers)
    inc_col, seq_col = col0 + n_val, col0 + n_val + 1
    for i, h in enumerate(headers + ("포함", "순번")):
        calc.cell(1, col0 + i, h).font = _BOLD
    for k, vals in enumerate(rows):
        rr = 2 + k
        for i, v in enumerate(vals):
            if isinstance(v, ArrayFormula):
                ref = f"{L(col0 + i)}{rr}"
                calc[ref] = ArrayFormula(ref, v.text.replace("{r}", str(rr)))
            else:
                calc.cell(rr, col0 + i, v.replace("{r}", str(rr)) if isinstance(v, str) else v)
        calc.cell(rr, inc_col, "=" + include.replace("{r}", str(rr)))
        calc.cell(rr, seq_col, f'=IF({L(inc_col)}{rr},COUNTIF({L(inc_col)}$2:{L(inc_col)}{rr},TRUE),"")')
    return L(col0), L(seq_col)


def _pick(calc_col: str, seq_col: str, n: int, k: int) -> str:
    """순번 k 인 줄의 calc_col 값 (없으면 "")."""
    last = max(n + 1, 2)
    return (f"=IFERROR(INDEX('{CALC_SHEET}'!${calc_col}$2:${calc_col}${last},"
            f"MATCH({k},'{CALC_SHEET}'!${seq_col}$2:${seq_col}${last},0)),\"\")")


_FINAL_HEAD = 4                     # 3차 머리글 행 (1~3 제목·안내·입력칸, 2026-12-11 사용자 디자인)
_UNCHECKED_FILL = PatternFill("solid", start_color="F8CBAD", end_color="F8CBAD")   # 주황: 2차 실수량 미확인 (조건부서식)
UNCHECKED_GUIDE = '← 색칠된 행 "2차 수량갱신" 시트에서 실수량 확인필요'          # C1 주황 범례 옆 설명 (사용자 문구)
_FINAL_GUIDE = ("검토후 내용은 구글시트에 (Ctrl+Shift+V) 값으로만 붙여넣기",       # D2·D3 (사용자 문구)
                "수집검토 요청전 특이사항란 검토 필수")


def build_final(ws, calc, results: list[SiteResult], info: CheckInfo, warnings: list[tuple], last: int,
                team: str = TEAM) -> None:
    """3차 요청목록 (예전 이름 3차 최종목록)
      위: 보고 양식 '팀 | 날짜 | 담당자 | 사이트 | 구분 | 내용' 순서 그대로 (A:F) - 값으로 붙여넣는 줄
          '수집 : 일부미수집' = 2차 최종 판정(미확인은 1차 판정)의 전체·일부 미수집 / '수집 : 기타오류' = 섹션 제목·링크 미수집
      아래: 참고 목록 (붙여넣지 않음) - 예전 '참고 사항' 시트를 짧게 줄여 합침 (경고, 이름·번호 다름, 오타, 목록 없음, 초과 수집, 링크 중복)
    처리일·처리상태·원인·처리내용 칸은 처리하는 쪽이 쓰므로 만들지 않는다. last = 1차 수량비교 마지막 데이터 행."""
    from openpyxl.utils import get_column_letter as L
    A, C, K = info.ref("A"), info.ref("C"), info.ref("K")

    def listed(label: str) -> str:
        return (f'IF(COUNTIFS({A},$A{{r}},{K},"{label}")=0,"",'
                f'"{label} ( "&_xlfn.TEXTJOIN(" , ",TRUE,IF(({A}=$A{{r}})*({K}="{label}"),TRIM({C}),""))&" )")')

    check_sites = {r.site for _, r, _ in info.rows}
    cand, max_lines = [], 1
    for r in results:
        if r.site in check_sites:
            cand.append([r.site, DROP_PARTIAL, ArrayFormula(
                "X1", f'=_xlfn.TEXTJOIN(CHAR(10),TRUE,{listed("전체 미수집")},{listed("일부 미수집")})')])
            kinds = {classify(e) for row, rr, e in info.rows if rr is r}
            if "전체 미수집" in kinds and kinds & {"일부 미수집", OVER_TEXT}:
                max_lines = max(max_lines, 2)
        others = r.other_error_lines()
        if others:
            cand.append([r.site, DROP_OTHER, "\n".join(others)])
            max_lines = max(max_lines, len(others))
    c_site, c_seq = _calc_block(calc, 1, ("사이트", "구분", "내용"), cand, 'C{r}<>""')
    n = len(cand)

    # 1행 제목·C1 주황 범례·D1 설명 / D2~D3 안내 / H1:J4 입력칸 / 4행 머리글 / 5행부터 붙여넣을 줄 (2026-12-11 사용자 디자인)
    _title(ws, FINAL_SHEET)
    for i, line in enumerate(_FINAL_GUIDE):
        ws.cell(2 + i, 4, line)
    # 2차에서 실수량을 아직 안 넣은 필수 후보: C1 이 주황(범례) + D1 설명, 그 후보가 들어간 줄은 주황색
    has_required = info.last_required >= info.first
    if has_required:
        req_i = f"'{CHECK_SHEET}'!$I${info.first}:$I${info.last_required}"
        ws["D1"] = UNCHECKED_GUIDE
        ws.conditional_formatting.add("C1", FormulaRule(formula=[f"COUNTBLANK({req_i})>0"], fill=_UNCHECKED_FILL))

    head = _FINAL_HEAD
    # 입력칸 (H1:J4): 한 번 바꾸면 모든 줄에 반영
    _hdr(ws, 1, 8, "입력값", _MASTER_HEADER_FILL)
    for row, label, value, note in ((2, "팀", team, None),
                                    (3, "날짜", date.today().strftime("%y%m%d"), "← 보고일자 (YYMMDD)"),
                                    (4, "담당자", PERSON, "← 담당자명 변경 가능")):
        ws.cell(row, 8, label)
        c = ws.cell(row, 9, value)
        c.fill = _INPUT_FILL
        c.number_format = "@"
        c.alignment = Alignment(horizontal="center")
        if note:
            ws.cell(row, 10, note).font = _BOLD
    team, day, person = "$I$2", "$I$3", "$I$4"

    for col, text in enumerate(_REPORT_HEADERS, start=1):
        _hdr(ws, head, col, text)
    for k in range(1, n + 1):
        row = head + k
        ws.cell(row, 4, _pick(c_site, c_seq, n, k))
        ws.cell(row, 5, _pick(L(2), c_seq, n, k))
        ws.cell(row, 6, _pick(L(3), c_seq, n, k))
        ws.cell(row, 1, f'=IF($D{row}="","",{team})')
        ws.cell(row, 2, f'=IF($D{row}="","",{day})')
        ws.cell(row, 3, f'=IF($D{row}="","",IF({person}="","",{person}))')
        _top_align(ws, row, 6, 6)
        if max_lines > 1:                   # 수식 결과는 엑셀이 줄 높이를 다시 맞추지 않으므로 미리 정함
            ws.row_dimensions[row].height = _LINE_HEIGHT * min(max_lines, 3)
    if n == 0:
        _none_row(ws, head + 1, "보고할 것 없음", col=4)
    elif has_required:                  # '수집 : 일부미수집' 줄 중 그 사이트에 실수량 비어 있는 후보(3차에 들어가는 것)가 있으면 주황
        A_, I_, K_ = (info.ref(c, required_only=True) for c in "AIK")
        r0 = head + 1
        unchecked = " + ".join(f'COUNTIFS({A_},$D{r0},{I_},"",{K_},"{label}")' for label in ("전체 미수집", "일부 미수집"))
        ws.conditional_formatting.add(f"A{r0}:F{head + n}", FormulaRule(
            formula=[f'AND($E{r0}="{DROP_PARTIAL}",{unchecked}>0)'], fill=_UNCHECKED_FILL))

    # 참고 목록: 붙여넣을 줄 아래, 같은 사이트·구분·내용 열(D:F)에. 제목도 회색 표 위에 붙여 붙여넣을 줄과 헷갈리지 않게
    row = head + max(n, 1) + 2
    bar = PatternFill("solid", fgColor="D9D9D9")
    for col in (4, 5, 6):
        ws.cell(row, col).fill = bar
    ws.cell(row, 4, "참고 목록").font = Font(bold=True, color="404040")
    if any(r.dup_links for r in results):
        ws.cell(row, 6, "중복링크 목록 전용시트 참고").font = Font(color="404040")
    row += 1
    for col, text in ((4, "사이트"), (5, "구분"), (6, "내용")):
        _hdr(ws, row, col, text, PatternFill("solid", fgColor="EDEDED"))
    row += 1
    start = row
    items = [(site, kind, content) for site, kind, content in warnings]
    items += [(r.site, kind, content) for r in results for kind, content in _reference_items(r)]
    F, Lr = _sum_ref("F", last), _sum_ref("L", last)
    H, I, J = _sum_ref("H", last), _sum_ref("I", last), _sum_ref("J", last)
    for site, kind, content in items:
        ws.cell(row, 4, site)
        c = ws.cell(row, 5, kind)
        c.fill, c.font = _REF_STYLES[kind]
        if content is None:                                 # 초과 수집: 1차 수량비교 판정을 따라가는 수식
            ws[f"F{row}"] = ArrayFormula(f"F{row}", (
                f'=IF(COUNTIFS({F},$D{row},{Lr},"{OVER_TEXT}")=0,"없음",'
                f'_xlfn.TEXTJOIN(" , ",TRUE,IF(({F}=$D{row})*({Lr}="{OVER_TEXT}"),TRIM({H})&" "&{I}&"→"&{J},"")))'))
            n_over = len(next(r for r in results if r.site == site).judge()[2])
            if n_over > 3:                                  # 수식 결과는 줄 높이가 자동으로 안 맞으므로
                ws.row_dimensions[row].height = _LINE_HEIGHT * min((n_over + 2) // 3, 4)
        else:
            ws.cell(row, 6, content)
        _top_align(ws, row, 6, 6)
        row += 1
    if row == start:
        _none_row(ws, row, "없음", col=4)

    _set_widths(ws, {**_REPORT_WIDTHS, "G": 3, "H": 10, "I": 12, "J": 24})
    ws.freeze_panes = f"A{head + 1}"


# ---------------------------------------------------------------- 3차 아래 '참고 목록' 항목
def _reference_items(r: SiteResult) -> list[tuple[str, str | None]]:
    """(구분, 내용). 내용이 None 이면 수식으로 채움 (수량 갱신 필요). 문구는 짧게: '이름 + 할 일'."""
    items = []
    names = [m for m in r.mismatches if m["kind"] == "이름"]
    if names:
        items.append(("수집원명 다름", " , ".join(f"{m['source']} (구글시트 {m['sheet']})" for m in names)))
    nos = [m for m in r.mismatches if m["kind"] == "번호"]
    if nos:
        items.append(("수집원번호 다름", " , ".join(f"{m['name']} {m['source']} (구글시트 {m['sheet']})" for m in nos)))
    if r.sheet_conflicts:               # 이 사이트 목록에서 뺀 행: 공용 시트에서 고칠 곳
        items.append(("구글시트 확인", " , ".join(
            f"{c['tab']} {c['row']}행 {c['siteNo']} / {c['site']} / {c['name']} ({c['kind']})" for c in r.sheet_conflicts)))
    if r.typos:
        items.append(("수집원명 오타", " , ".join(f'"{t["raw"]}"' for t in r.typos) + " 공백 수정"))
    not_listed = [c for c in r.collectors if not c.listed] if r.expected is not None else []
    if not_listed:
        items.append(("구글시트 목록에 없음", " , ".join(c.name for c in not_listed) + " 구글시트 확인"))
    if r.judge()[2]:
        items.append((OVER_TEXT, None))
    if r.dup_extra:
        total = len(r.source.rows)
        items.append(("링크 중복", f"전체 수량 {total}개\n중복 제외 {total - r.dup_extra}개"))
    return items


def build_dup_sheet(ws, results: list[SiteResult]) -> None:
    """중복링크모음 (예전 이름 링크 중복 상세): 같은 링크가 2번 이상 들어온 데이터 (참고용)."""
    _title(ws, DUP_SHEET, "※ 같은 링크가 2번 이상 들어온 데이터입니다 (참고용, 미수집 판정·3차에는 쓰지 않음). "
                          "수집원이 2개 이상이면 다른 수집원끼리 중복, '×2'는 같은 수집원 안에서 중복입니다.")
    for col, text in enumerate(("사이트", "수집원", "횟수", "제목", "링크"), start=1):
        _hdr(ws, 3, col, text)
    row = 4
    for r in results:
        for d in r.dup_links:
            names = sorted(d["names"].items(), key=lambda kv: kv[0].casefold())
            ws.cell(row, 1, r.site)
            ws.cell(row, 2, " , ".join(f"{n} ×{k}" if k > 1 else n for n, k in names))
            ws.cell(row, 3, sum(d["names"].values()))
            ws.cell(row, 4, d["title"])
            c = ws.cell(row, 5, d["link"])
            if d["link"].lower().startswith(("http://", "https://")) and len(d["link"]) < 2000:
                c.hyperlink = d["link"]
                c.font = Font(color="0563C1", underline="single")
            _top_align(ws, row, 5, 4)                       # 제목이 길면 줄을 바꿔 다 보이게
            row += 1
    if row > 4:
        ws.auto_filter.ref = f"A3:E{row - 1}"
    _set_widths(ws, {"A": 22, "B": 28, "C": 6, "D": 60, "E": 60})
    ws.freeze_panes = "A4"


def build_data_sheet(ws, sources: list[Source]) -> int:
    """원본을 머리글 이름으로 맞춰 이어 붙인다. 반환: 데이터 행 수."""
    headers: list[str] = []
    for s in sources:
        for h in s.headers:
            if h not in headers:
                headers.append(h)
    ws.append(headers + [SOURCE_COL])
    n = 0
    for s in sources:
        idx = [s.headers.index(h) if h in s.headers else None for h in headers]
        for r in s.rows:
            ws.append([r[i] if i is not None else None for i in idx] + [s.path.name])
            n += 1
        if s.headers != headers[:len(s.headers)]:
            log.info("%s: 열 순서가 달라 머리글 이름으로 맞춤", s.path.name)
    for c in ws[1]:
        c.font = _BOLD
    ws.freeze_panes = "A2"
    return n


# ---------------------------------------------------------------- 실행
def watcher_running() -> bool:
    k32 = ctypes.windll.kernel32
    k32.OpenMutexW.restype = ctypes.c_void_p
    h = k32.OpenMutexW(0x00100000, False, WATCHER_MUTEX)       # SYNCHRONIZE
    if h:
        k32.CloseHandle(ctypes.c_void_p(h))
        return True
    return False


def _fetch_master() -> tuple[dict, str]:
    try:
        data = master.get_master(process.BASE_DIR)
    except master.MasterError as e:
        raise IntegrateError(f"기준 목록(구글시트)을 받지 못했습니다: {e}") from None
    if data is None:
        raise IntegrateError(f"'{master.CONFIG_NAME}' 파일이 없어 기준 목록(구글시트)을 받을 수 없습니다.")
    try:
        fetched = datetime.fromisoformat(data.get("fetchedAt", "")).astimezone().strftime("%m/%d %H:%M")
    except ValueError:
        fetched = "-"
    return data, fetched


DIV_ORDER = ("DA", "VD")                    # 결과 파일을 만드는 순서 (그 밖의 사업부는 뒤에 이름순)


def _division(src: Source, div_of: dict, master_data: dict) -> str:
    """원본의 사업부 (DA/VD). 사이트번호로 찾는다 (DA·VD 번호는 겹치지 않음, 2026-12-11 확인).
    원본에 사이트번호가 없으면 사이트 이름이 한 사업부에만 있을 때 그 사업부. 못 찾으면 ''."""
    if src.site_no:
        return div_of.get(str(src.site_no).strip(), "")
    want = master._site_key(src.site)
    divs = {master.row_div(r) for r in master._pool(master_data, None) if master._site_key(r.get("site")) == want}
    return divs.pop() if len(divs) == 1 else ""


def integrate(files: list[Path], out_dir: Path, delete_originals: bool) -> list[tuple[str, Path, list[SiteResult]]]:
    """DA·VD 를 사이트번호로 나눠 사업부마다 결과 파일 하나씩 만든다 ({사업부}_통합_{M}월{D}일.xlsx).
    어느 목록에도 없는 사이트 파일은 건드리지 않고 남긴다. 반환: [(사업부, 결과 파일, 사이트 결과)]"""
    master_data, fetched = _fetch_master()
    tabs = {t.get("div"): t for t in master_data.get("tabs", []) if t.get("div")}
    div_of = master.site_divisions(master_data)                 # 시딩 URL 행은 빠져 있음
    seeding_nos = master.seeding_site_numbers(master_data)      # 시딩 URL 행만 있는 사이트번호
    known = ([d for d in DIV_ORDER if d in tabs and not tabs[d].get("error")]
             or sorted({master.row_div(r) for r in master_data["rows"]}))
    names = "·".join(known) or "구글시트"

    sources, failed = [], []
    for f in files:
        try:
            sources.append(read_source(f))
        except Exception as e:  # noqa: BLE001 - 한 파일이 이상해도 나머지는 진행
            failed.append(f)
            log.error("읽기 실패 (이 파일은 건너뜀, 원본 유지): %s - %s", f.name, e,
                      exc_info=not isinstance(e, (process.SourceFormatError, OSError)))
    if not sources:
        raise IntegrateError("읽을 수 있는 SECTION_DATA 파일이 없습니다.")

    groups: dict[str, list[Source]] = defaultdict(list)
    unknown: list[Source] = []
    seeding: list[Source] = []                              # 시딩 URL 수집 사이트번호 파일: 처리하지 않고 남김
    for s in sources:
        if s.site_no and str(s.site_no).strip() in seeding_nos:
            seeding.append(s)
            continue
        d = _division(s, div_of, master_data)
        (groups[d] if d else unknown).append(s)

    common = []                                             # 모든 결과 파일 '참고 목록' 맨 위 (사이트, 구분, 내용)
    for t in tabs.values():
        if t.get("error"):
            common.append(("-", "목록 못 받음", f"{t.get('tabName')} · {t.get('error')} (그 사업부 파일은 처리 못 하고 남겨 둠)"))
    for s in seeding:
        common.append((s.site, "시딩 URL", f"{s.path.name} (사이트번호 {s.site_no}) · 시딩 URL 수집 번호라 처리 안 하고 남겨 둠"))
    for s in unknown:
        common.append((s.site, "목록에 없는 사이트",
                       f"{s.path.name} (사이트번호 {s.site_no or '-'}) · {names} 목록에 없음, 처리 안 하고 남겨 둠"))
    for f in failed:
        common.append(("-", "읽지 못한 파일", f"{f.name} · 남겨 둠"))

    if not groups:
        _report_left(unknown, failed, names, seeding)
        raise IntegrateError(f"{names} 목록에 있는 사이트 파일이 없습니다.")

    outs = []
    for div in sorted(groups, key=lambda d: (DIV_ORDER.index(d) if d in DIV_ORDER else len(DIV_ORDER), d)):
        tab = (tabs.get(div) or {}).get("tabName", "")
        out, results = _integrate_div(div, tab, groups[div], master_data, fetched, out_dir, delete_originals, common)
        outs.append((div, out, results))
    _report_left(unknown, failed, names, seeding)
    return outs


def _integrate_div(div: str, tab: str, sources: list[Source], master_data: dict, fetched: str, out_dir: Path,
                   delete_originals: bool, common: list[tuple]) -> tuple[Path, list[SiteResult]]:
    """한 사업부의 원본들 -> {div}_통합_{M}월{D}일.xlsx. 저장·검증한 뒤 그 사업부 원본만 휴지통으로."""
    # 같은 사이트 파일이 여러 개 -> 가장 최근(수집일시, 그다음 파일 수정 시각) 것만
    by_site: dict[str, list[Source]] = defaultdict(list)
    for s in sources:
        by_site[s.key].append(s)
    chosen, skipped = [], []
    for group in by_site.values():
        group.sort(key=lambda s: (s.latest, s.path.stat().st_mtime), reverse=True)
        chosen.append(group[0])
        if len(group) > 1:
            skipped += group[1:]
            log.warning("[%s] 같은 사이트 파일 %d개: %s -> %s 만 씀 (나머지는 원본 그대로 둠: %s)", div,
                        len(group), group[0].site, group[0].path.name, ", ".join(s.path.name for s in group[1:]))
    chosen.sort(key=lambda s: s.site.casefold())

    days = Counter()
    for s in chosen:
        days.update(s.dates)
    day = days.most_common(1)[0][0] if days else date.today()
    if len(days) > 1:
        log.warning("[%s] 수집 날짜가 여러 개: %s -> %d월%d일로 이름 지음", div,
                    ", ".join(f"{d.month}/{d.day}({n}행)" for d, n in sorted(days.items())), day.month, day.day)

    results = [analyze(s, master_data, div) for s in chosen]

    warnings = list(common)                                 # 3차 아래 '참고' 맨 위 (사이트, 구분, 내용)
    for r in results:
        if r.expected is None:
            warnings.append((r.site, "구글시트에 없음", "비교 못 함 (수량 있는 수집원이 없음)"))
        if r.missing_cols:
            warnings.append((r.site, "점검 못 함", r.skipped_check_text()))
    for s in skipped:
        warnings.append((s.site, "쓰지 않은 파일", f"{s.path.name} · 같은 사이트 예전 파일, 남겨 둠"))
    if len(days) > 1:
        warnings.append(("-", "날짜 여러 개", f"{', '.join(f'{d.month}/{d.day}' for d in sorted(days))}"
                                             f" · 파일 이름은 {div}_통합_{day.month}월{day.day}일"))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SUMMARY_SHEET
    last = build_summary(ws, results, fetched, tab)
    # 탭 순서 = 작업 순서: 1차 수량비교 → 2차 수량갱신 → 3차 요청목록(아래에 참고) → 중복링크모음 → 원본 → (숨김) 계산
    check_ws = wb.create_sheet(CHECK_SHEET)
    final_ws = wb.create_sheet(FINAL_SHEET)
    info = build_check(check_ws, results, tab)
    sheets = [SUMMARY_SHEET, CHECK_SHEET, FINAL_SHEET]
    if any(r.dup_links for r in results):                   # 링크 중복이 있을 때만
        build_dup_sheet(wb.create_sheet(DUP_SHEET), results)
        sheets.append(DUP_SHEET)
    n_rows = build_data_sheet(wb.create_sheet(DATA_SHEET), chosen)
    calc = wb.create_sheet(CALC_SHEET)
    build_final(final_ws, calc, results, info, warnings, last, team=div)
    calc.sheet_state = "hidden"
    sheets += [DATA_SHEET, CALC_SHEET]
    _apply_fonts(wb)
    wb.active = sheets.index(CHECK_SHEET)                   # 파일을 열면 2차 수량갱신부터 (사람이 처음 할 일)
    for w in wb.worksheets:
        w.sheet_view.tabSelected = w is check_ws            # 탭이 여러 개 함께 선택(그룹)되지 않게
    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.fullCalcOnLoad = True

    out_dir.mkdir(parents=True, exist_ok=True)
    out = process.output_path(out_dir, f"{div}_통합", day)
    try:
        wb.save(out)
        check = openpyxl.load_workbook(out, read_only=True)
        ok = check.sheetnames == sheets and check[DATA_SHEET].max_row == n_rows + 1
        check.close()
        if not ok:
            raise RuntimeError("저장된 결과 파일 검증 실패")
    except BaseException:
        if out.exists():
            out.unlink()
        raise

    moved = 0
    if delete_originals:
        for s in chosen:
            try:
                process.send_to_recycle_bin(s.path)
                moved += 1
            except OSError as e:
                log.warning("%s", e)

    _report(div, results, out, n_rows, moved, len(chosen), skipped)
    return out, results


def _report(div, results, out, n_rows, moved, n_chosen, skipped) -> None:
    lines = [f"[{div}] 통합 가공 완료: {out.name} (사이트 {len(results)}개, 데이터 {n_rows}행, "
             f"원본 {moved}/{n_chosen}개 휴지통으로)"]
    for r in results:
        if r.expected is None:
            judge = "구글시트 목록 없음"
        else:
            missing, partial, over = r.judge()
            judge = (f"기준 {len(r.expected)}개, 전체 미수집 {len(missing)}, 일부 미수집 {len(partial)}, "
                     f"수량 갱신 필요 {len(over)}")
        extra = []
        if r.other_error_lines():
            extra.append(" / ".join(r.other_error_lines()))
        if r.dup_extra:
            extra.append(f"링크 중복 {r.dup_extra}행 (전체 {r.link_rows} -> 중복 제외 {r.unique_links})")
        not_listed = sum(1 for c in r.collectors if not c.listed) if r.expected is not None else 0
        if not_listed:
            extra.append(f"목록에 없는 수집원 {not_listed}개")
        if r.mismatches:
            extra.append(f"구글시트와 이름·번호 다름 {len(r.mismatches)}건")
        if r.sheet_conflicts:
            extra.append(f"구글시트 확인 {len(r.sheet_conflicts)}행 (사이트번호·이름 중 하나만 맞음)")
        if r.missing_cols:
            extra.append(r.skipped_check_text())
        if r.typos:
            extra.append(f"수집원명 오타 {len(r.typos)}건 ({', '.join(repr(t['raw']) for t in r.typos)})")
        lines.append(f"  - {r.site}: {judge}" + (f" | {' | '.join(extra)}" if extra else ""))
    if skipped:
        lines.append(f"  ※ 같은 사이트의 예전 파일 {len(skipped)}개는 쓰지 않고 남겨 둠")
    log.info("\n".join(lines))


def _report_left(unknown: list[Source], failed: list[Path], names: str, seeding: list[Source] = ()) -> None:
    """처리하지 않고 남긴 파일 (사업부와 상관없이 한 번만)."""
    lines = []
    if seeding:
        lines.append(f"※ 시딩 URL 수집 사이트번호 파일 {len(seeding)}개는 처리하지 않고 남겨 둠: "
                     + ", ".join(f"{s.path.name} ({s.site}, 사이트번호 {s.site_no})" for s in seeding))
    if unknown:
        lines.append(f"※ {names} 목록에 없는 사이트 파일 {len(unknown)}개는 처리하지 않고 남겨 둠: "
                     + ", ".join(f"{s.path.name} ({s.site}, 사이트번호 {s.site_no or '-'})" for s in unknown))
    if failed:
        lines.append(f"※ 읽지 못한 파일 {len(failed)}개는 남겨 둠: {', '.join(f.name for f in failed)}")
    if lines:
        log.warning("\n".join(lines))


def main(argv=None) -> int:
    if sys.stdout is not None:
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="SECTION_DATA 통합 가공 (v2)")
    ap.add_argument("files", nargs="*", help="처리할 파일 (없으면 Downloads 의 SECTION_DATA*.xlsx 전부)")
    ap.add_argument("--keep", action="store_true", help="원본을 휴지통으로 보내지 않음")
    ap.add_argument("--out", help="결과 저장 폴더 (기본: Downloads)")
    ap.add_argument("--open", action="store_true", help="결과 파일을 엑셀로 열기")
    args = ap.parse_args(argv)
    process.setup_logging(console=True)

    if args.files:
        files = [Path(f) for f in args.files]
    else:
        if watcher_running():
            log.error("감시 창(v1)이 켜져 있습니다. 감시 창을 닫은 뒤 다시 실행하세요. (아무것도 바꾸지 않음)")
            return 1
        files = sorted(p for p in process.DOWNLOADS.iterdir()
                       if p.is_file() and process.SOURCE_PATTERN.match(p.name))
    if not files:
        log.info("처리할 SECTION_DATA 파일이 없습니다. (%s)", process.DOWNLOADS)
        return 0

    out_dir = Path(args.out) if args.out else process.DOWNLOADS
    try:
        outs = integrate(files, out_dir, delete_originals=not args.keep)
    except IntegrateError as e:
        log.error("%s (원본은 그대로)", e)
        return 1
    if args.open:
        for _, out, _ in outs:                              # DA·VD 결과 파일을 모두 엽니다
            os.startfile(out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
