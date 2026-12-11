# -*- coding: utf-8 -*-
"""
SECTION_DATA*.xlsx (수집 결과 원본)  ->  {사이트명}_{M}월{D}일.xlsx

결과 파일 구성
  수집원수량비교 : 수집원명별 개수(피벗 모양, 값) + 사람 입력칸(G:H) + 비교 수식(J:K, M)
  SECTION_DATA   : 원본 데이터 그대로

사용법
  python process.py                  Downloads 의 SECTION_DATA*.xlsx 전부 처리
  python process.py 파일.xlsx ...     지정한 파일만 처리
  옵션: --keep  원본을 지우지 않음 / --open  결과 파일을 엑셀로 열기
"""
from __future__ import annotations

import argparse
import ctypes
import logging
import os
import re
import sys
import uuid
from collections import Counter
from ctypes import wintypes
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.workbook.properties import CalcProperties

import master

# ---------------------------------------------------------------- 설정
if getattr(sys, "frozen", False):              # exe 로 실행 중
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent


def _downloads_dir() -> Path:
    """Windows 에 설정된 '다운로드' 폴더 (D: 드라이브 등으로 옮긴 경우도 찾음)."""
    try:
        guid = ctypes.create_string_buffer(uuid.UUID("374DE290-123F-4565-9164-39C4925E467B").bytes_le, 16)
        out = ctypes.c_wchar_p()
        shell32 = ctypes.windll.shell32
        shell32.SHGetKnownFolderPath.argtypes = [ctypes.c_void_p, wintypes.DWORD, wintypes.HANDLE,
                                                 ctypes.POINTER(ctypes.c_wchar_p)]
        if shell32.SHGetKnownFolderPath(guid, 0, None, ctypes.byref(out)) == 0:
            path = Path(out.value)
            ctypes.windll.ole32.CoTaskMemFree(out)
            return path
    except (OSError, AttributeError):
        pass
    return Path.home() / "Downloads"


DOWNLOADS = _downloads_dir()

# SECTION_DATA.xlsx, SECTION_DATA (1).xlsx, SECTION_DATA (2).xlsx ...
SOURCE_PATTERN = re.compile(r"^SECTION_DATA(?: \(\d+\))?\.xlsx$", re.IGNORECASE)
REQUIRED_HEADERS = ("사이트명", "수집원명", "수집일시")
SUMMARY_SHEET = "수집원수량비교"
FIRST_ROW = 4           # 표 데이터 시작 행 (3행은 머리글)
FORMULA_ROWS = 1000     # J:K, M 수식을 미리 채워 두는 행 수 (G:H 를 이만큼 아래로 입력해도 계산됨)
EXTRA_INPUT_ROWS = 5    # 입력칸 노란색 표시: 수집원 수 + 이만큼

log = logging.getLogger("section_data_auto")


class SourceFormatError(Exception):
    """SECTION_DATA 형식이 아닌 파일."""


# ---------------------------------------------------------------- 원본 읽기
_DATE_RE = re.compile(r"(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})")


def _to_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        m = _DATE_RE.search(value)
        if m:
            try:
                return date(int(m[1]), int(m[2]), int(m[3]))
            except ValueError:
                return None
    return None


def _is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


# 공백(일반/줄바꿈/NBSP)과 폭 없는 공백 문자
_SPACE_RE = re.compile(r"[\s​‌‍﻿]+")


def normalize_name(name: str) -> str:
    """수집원명 비교용: 공백을 모두 없앤다. ('R_ GE' -> 'R_GE')"""
    return _SPACE_RE.sub("", name)


def _data_sheet(wb):
    return wb["SECTION_DATA"] if "SECTION_DATA" in wb.sheetnames else wb.worksheets[0]


def summarize(ws) -> dict:
    """사이트명, 날짜, 수집원명별 개수를 구한다."""
    headers = {}
    for cell in ws[1]:
        if isinstance(cell.value, str):
            headers[cell.value.strip()] = cell.column - 1
    missing = [h for h in REQUIRED_HEADERS if h not in headers]
    if missing:
        raise SourceFormatError(f"필수 열이 없습니다: {', '.join(missing)}")

    i_site, i_name, i_date = (headers[h] for h in REQUIRED_HEADERS)
    i_id = headers.get("수집원번호")          # 있으면 오타 목록에 함께 표시
    i_site_no = headers.get("사이트번호")     # 있으면 기준 목록(구글시트)에서 사이트를 찾을 때 사용
    sites, dates, counts, site_nos = Counter(), Counter(), Counter(), Counter()
    renamed: dict[str, str] = {}             # 원래 이름(오타) -> 공백 없앤 이름
    typo_ids: dict[str, set[str]] = {}       # 원래 이름(오타) -> 수집원번호
    rows = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if all(_is_blank(v) for v in row):
            continue
        rows += 1
        if not _is_blank(row[i_site]):
            sites[str(row[i_site]).strip()] += 1
        if i_site_no is not None and not _is_blank(row[i_site_no]):
            site_nos[str(row[i_site_no]).strip()] += 1
        d = _to_date(row[i_date])
        if d:
            dates[d] += 1
        if not _is_blank(row[i_name]):           # 피벗의 '개수'와 동일: 빈 값은 세지 않음
            raw = str(row[i_name]).strip()
            name = normalize_name(raw)
            if name != raw:
                renamed[raw] = name
                if i_id is not None and not _is_blank(row[i_id]):
                    typo_ids.setdefault(raw, set()).add(str(row[i_id]).strip())
            counts[name] += 1

    if not sites:
        raise SourceFormatError("사이트명 값이 없습니다.")
    if len(sites) > 1:
        log.warning("사이트가 여러 개 섞여 있음: %s -> 가장 많은 것으로 이름 지음", dict(sites))
    if dates:
        day = dates.most_common(1)[0][0]
    else:
        day = date.today()
        log.warning("수집일시를 읽지 못해 오늘 날짜(%s)로 이름 지음", day)

    return {
        "site": sites.most_common(1)[0][0],
        "site_no": site_nos.most_common(1)[0][0] if site_nos else None,
        "day": day,
        "counts": sorted(counts.items(), key=lambda kv: kv[0].casefold()),  # 피벗처럼 가나다순
        "typos": [{"ids": ", ".join(sorted(typo_ids.get(raw, ()))), "raw": raw, "name": name}
                  for raw, name in sorted(renamed.items())],
        "rows": rows,
    }


# ---------------------------------------------------------------- Sheet1 만들기
_HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
_INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
_ALERT_FILL = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")  # 조건부서식은 bgColor 필요
_ALERT_FONT = Font(color="9C0006")
_BOLD = Font(bold=True)
_LINE = Side(style="thin", color="9BC2E6")
_TYPO_FILL = PatternFill("solid", fgColor="FFC7CE")
_TYPO_FONT = Font(bold=True, color="9C0006")
_BANNER_FONT = Font(bold=True, size=12, color="9C0006")
_NOTE_FONT = Font(italic=True, size=9, color="7F7F7F")
_NOT_LISTED_FILL = PatternFill("solid", start_color="FFD8A8", end_color="FFD8A8")  # 주황 (조건부서식)
INPUT_SHADE_LAST_ROW = 60    # G:H 입력칸 노란색은 이 행까지
SHORTFALL_THRESHOLD = 0.15   # '일부 미수집' 기준 부족률 기본값 (시트 P5 에서 바꿀 수 있음)
SHORTFALL_MIN_COUNT = 3      # 그리고 최소 이만큼 부족해야 함 (시트 P6 에서 바꿀 수 있음)
_MISSING_FONT = Font(bold=True, color="9C0006")   # 전체 미수집 (빨강)
_PARTIAL_FONT = Font(bold=True, color="C65911")   # 일부 미수집 (주황)


def _header(ws, coord, text):
    c = ws[coord]
    c.value = text
    c.font = _BOLD
    c.fill = _HEADER_FILL
    c.border = Border(bottom=_LINE)


def build_summary(ws, counts: list[tuple[str, int]], typos: list[dict] | None = None,
                  expected: list[dict] | None = None, expected_note: str | None = None) -> None:
    """expected: 기준 목록(구글시트)의 [{"name", "qty"}...]. 있으면 G:H 에 미리 채운다."""
    typos = typos or []
    expected = expected or []
    n = len(counts)
    first = FIRST_ROW
    last_d = first + max(n, 1) - 1                                  # D:E 마지막 행
    end = first + max(FORMULA_ROWS, n + EXTRA_INPUT_ROWS, len(expected)) - 1   # 수식 마지막 행
    total = sum(c for _, c in counts)
    typo_names = {t["name"] for t in typos}

    # 1행: 오타 경고 띠 (수집 시스템에서 이름 수정 필요) / 2행: 색 안내
    if typos:
        ws["A1"] = (f"※ 수집원명 오타 {len(typos)}건 - 수집 시스템에서 이름 수정 필요 "
                    f"(오른쪽 O8 '수집원명 오타' 표 참고). 비교는 공백을 없앤 이름으로 합니다.")
        ws["A1"].font = _BANNER_FONT
        for col in range(1, 18):                                    # A1:Q1
            ws.cell(1, col).fill = _TYPO_FILL
        ws.row_dimensions[1].height = 22
    ws["A2"] = "※ D열 주황색 = G열 목록에 없는 수집원 (이름 오타 또는 새 수집원인지 확인)"
    ws["A2"].font = _NOTE_FONT

    # A:B 피벗 모양(값) / D:E 피벗 값 붙여넣기
    for col_label, col_count in (("A", "B"), ("D", "E")):
        _header(ws, f"{col_label}3", "행 레이블")
        _header(ws, f"{col_count}3", "개수 : 수집원명")
    for i, (name, cnt) in enumerate(counts):
        r = first + i
        ws[f"A{r}"] = name
        ws[f"A{r}"].alignment = Alignment(horizontal="left")
        ws[f"B{r}"] = cnt
        ws[f"D{r}"] = name
        ws[f"E{r}"] = cnt
        if name in typo_names:                     # 오타가 있던 수집원은 빨갛게
            for col in "AD":
                ws[f"{col}{r}"].fill = _TYPO_FILL
                ws[f"{col}{r}"].font = _TYPO_FONT
    total_row = first + n
    ws[f"A{total_row}"] = "총합계"
    ws[f"B{total_row}"] = total
    for col in "AB":
        ws[f"{col}{total_row}"].font = _BOLD
        ws[f"{col}{total_row}"].border = Border(top=_LINE)

    # G:H 사람 입력칸 / J:K XLOOKUP / M 차이
    #  - 찾는 범위는 D열·E열 전체($D:$D, $E:$E) -> D:E 표 길이와 상관없이 놓치지 않음
    #  - 수식은 FORMULA_ROWS 행까지 미리 채움 -> G:H 를 아래로 길게 입력해도 계산됨
    #  - G 입력값의 공백(일반 공백, NBSP)은 무시하고 찾음 -> D열도 공백 없이 집계했으므로 일치
    _header(ws, "G3", "수집원명 (입력)")
    _header(ws, "H3", "수량 (입력)")
    _header(ws, "J3", "확인")
    _header(ws, "K3", "수집 수량")
    _header(ws, "M3", "차이")
    shade_end = INPUT_SHADE_LAST_ROW
    for r in range(first, end + 1):
        if r <= shade_end:
            ws[f"G{r}"].fill = _INPUT_FILL
            ws[f"H{r}"].fill = _INPUT_FILL
        # CHAR(160) 은 한국어 윈도우에서 NBSP 가 아니므로 UNICHAR(160) 사용
        key = f'SUBSTITUTE(SUBSTITUTE(G{r}," ",""),_xlfn.UNICHAR(160),"")'
        ws[f"J{r}"] = f'=IF(G{r}="","",_xlfn.XLOOKUP({key},$D:$D,$D:$D,"누락"))'
        ws[f"K{r}"] = f'=IF(G{r}="","",_xlfn.XLOOKUP({key},$D:$D,$E:$E,0))'
        ws[f"M{r}"] = f'=IF(OR(G{r}="",H{r}=""),"",H{r}-K{r})'

    # 기준 목록(구글시트)이 있으면 G:H 를 미리 채움 (사람이 고쳐도 수식은 그대로 동작)
    for i, item in enumerate(expected):
        ws[f"G{first + i}"] = item["name"]
        ws[f"H{first + i}"] = item["qty"]
    if expected_note:
        ws["G2"] = expected_note
        ws["G2"].font = _NOTE_FONT

    # 차이가 0이 아니거나 누락이면 빨갛게
    ws.conditional_formatting.add(
        f"M{first}:M{end}",
        FormulaRule(formula=[f'AND(M{first}<>"",M{first}<>0)'], fill=_ALERT_FILL, font=_ALERT_FONT),
    )
    ws.conditional_formatting.add(
        f"J{first}:J{end}",
        FormulaRule(formula=[f'J{first}="누락"'], fill=_ALERT_FILL, font=_ALERT_FONT),
    )
    # D열: G열에 입력이 있는데 G 목록에 없는 수집원이면 주황 (공백 외 오타·새 수집원 발견용)
    g_rng = f"$G${first}:$G${end}"
    g_key = f'SUBSTITUTE(SUBSTITUTE({g_rng}," ",""),_xlfn.UNICHAR(160),"")'
    ws.conditional_formatting.add(
        f"D{first}:D{last_d}",
        FormulaRule(formula=[f'AND(D{first}<>"",COUNTA({g_rng})>0,SUMPRODUCT(--({g_key}=D{first}))=0)'],
                    fill=_NOT_LISTED_FILL),
    )

    # O2:Q6 미수집 요약 (G:H 입력하면 자동 표시)
    #   전체 미수집 = J열 "누락" (데이터에 아예 없음)
    #   일부 미수집 = 누락 제외, 부족률 (H-K)/H 가 P5 이상 '그리고' 부족 개수 (H-K) 가 P6 이상
    #   (M 이 "" 인 빈 행은 IFERROR(...,0) 으로 0 처리 - 문자열이 숫자보다 크게 비교되는 것 방지)
    G, H, J, M = (f"${c}${first}:${c}${end}" for c in "GHJM")
    empty = f'COUNTA({G})=0'
    partial = (f'({J}<>"누락")*({G}<>"")*(IFERROR({M}/{H},0)>=$P$5)'
               f'*(IFERROR({M}*1,0)>=$P$6)')
    _header(ws, "O2", "미수집 요약")
    ws["O3"] = ArrayFormula("O3", (
        f'=IF({empty},"","전체 미수집 ( "&IF(COUNTIF({J},"누락")=0,"없음",'
        f'_xlfn.TEXTJOIN(" , ",TRUE,IF({J}="누락",TRIM({G}),"")))&" )")'))
    ws["O4"] = ArrayFormula("O4", (
        f'=IF({empty},"","일부 미수집 ( "&IF(SUM({partial})=0,"없음",'
        f'_xlfn.TEXTJOIN(" , ",TRUE,IF({partial},TRIM({G}),"")))&" )")'))
    ws["O3"].font = _MISSING_FONT
    ws["O4"].font = _PARTIAL_FONT
    for row, label, value, fmt, note in (
        (5, "부족률 기준", SHORTFALL_THRESHOLD, "0%", "← 실수량(H) 대비 확인 수량(K)이 이 비율 이상 적고"),
        (6, "최소 차이 개수", SHORTFALL_MIN_COUNT, "0\"개\"", "← 이 개수 이상 적으면 '일부 미수집' (두 값 모두 바꿔도 됨)"),
    ):
        ws[f"O{row}"] = label
        ws[f"P{row}"] = value
        ws[f"P{row}"].number_format = fmt
        ws[f"P{row}"].fill = _INPUT_FILL
        ws[f"P{row}"].alignment = Alignment(horizontal="center")
        ws[f"Q{row}"] = note
        ws[f"Q{row}"].font = _NOTE_FONT

    # O8~ 오타 목록 (수집원번호로 수집 시스템에서 찾아 고치도록)
    if typos:
        ws["O8"] = "수집원명 오타 (수정 필요)"
        ws["O8"].font = _TYPO_FONT
        for coord, text in (("O9", "수집원번호"), ("P9", "원본 이름 (오타)"), ("Q9", "올바른 이름")):
            _header(ws, coord, text)
            ws[coord].fill = _TYPO_FILL
        for i, t in enumerate(typos):
            r = 10 + i
            ws[f"O{r}"] = int(t["ids"]) if t["ids"].isdigit() else (t["ids"] or "-")
            ws[f"P{r}"] = f'"{t["raw"]}"'            # 따옴표로 감싸 공백이 보이게
            ws[f"Q{r}"] = t["name"]
            ws[f"O{r}"].alignment = Alignment(horizontal="left")

    widths = {"A": 16.2, "B": 14.3, "C": 3, "D": 16.2, "E": 14.3, "F": 3,
              "G": 16.2, "H": 11, "I": 3, "J": 16.2, "K": 10, "L": 3, "M": 8,
              "N": 3, "O": 14, "P": 22, "Q": 18}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


# ---------------------------------------------------------------- 파일 처리
_INVALID_CHARS = re.compile(r'[\\/:*?"<>|]+')


def output_path(folder: Path, site: str, day: date) -> Path:
    """같은 이름이 있으면 _2, _3 ... (손으로 입력한 결과 파일을 덮어쓰지 않기 위해)"""
    stem = f"{_INVALID_CHARS.sub('_', site).strip() or 'SECTION_DATA'}_{day.month}월{day.day}일"
    path = folder / f"{stem}.xlsx"
    i = 2
    while path.exists():
        path = folder / f"{stem}_{i}.xlsx"
        i += 1
    return path


class _SHFILEOPSTRUCTW(ctypes.Structure):
    _fields_ = [
        ("hwnd", wintypes.HWND),
        ("wFunc", wintypes.UINT),
        ("pFrom", wintypes.LPCWSTR),
        ("pTo", wintypes.LPCWSTR),
        ("fFlags", wintypes.WORD),
        ("fAnyOperationsAborted", wintypes.BOOL),
        ("hNameMappings", wintypes.LPVOID),
        ("lpszProgressTitle", wintypes.LPCWSTR),
    ]


def send_to_recycle_bin(path: Path) -> None:
    """파일을 휴지통으로 보낸다. (엑셀에서 열려 있으면 OSError)"""
    path = Path(path).resolve()
    op = _SHFILEOPSTRUCTW()
    op.wFunc = 3                                   # FO_DELETE
    op.pFrom = str(path) + "\0"                    # 이중 NULL 종료
    op.fFlags = 0x40 | 0x10 | 0x04 | 0x400         # ALLOWUNDO|NOCONFIRMATION|SILENT|NOERRORUI
    rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if rc != 0 or op.fAnyOperationsAborted or path.exists():
        raise OSError(f"휴지통으로 옮기지 못함 (code {rc}) - 파일이 열려 있는지 확인: {path.name}")


def _expected_list(info: dict) -> tuple[list[dict], str | None]:
    """기준 목록(구글시트)에서 이 사이트의 수집원·수량. 설정이 없거나 실패하면 빈 목록 (v1 처럼 G:H 비움)."""
    try:
        data = master.get_master(BASE_DIR)
    except master.MasterError as e:
        log.warning("기준 목록(구글시트)을 받지 못해 G:H 를 비워 둡니다: %s", e)
        return [], None
    if data is None:                               # 설정 파일 없음 = v1 동작
        return [], None
    expected = master.expected_for(data, info.get("site_no"), info["site"])
    if not expected:
        log.warning("기준 목록(구글시트)에 이 사이트가 없어 G:H 를 비워 둡니다: %s (사이트번호 %s)",
                    info["site"], info.get("site_no") or "-")
        return [], None
    try:
        fetched = datetime.fromisoformat(data.get("fetchedAt", "")).astimezone().strftime("%m/%d %H:%M")
    except ValueError:
        fetched = "-"
    note = (f"※ G:H = 구글시트 기준 목록에서 자동 입력 ({data.get('qtyHeader') or '수량'}, "
            f"{len(expected)}개, 받은 시각 {fetched})")
    log.info("기준 목록(구글시트)에서 %s 수집원 %d개를 G:H 에 채움", info["site"], len(expected))
    return expected, note


def process_file(src: Path, delete_original: bool = True) -> tuple[Path, bool, dict]:
    """원본 1개를 가공한다. 반환: (결과 경로, 원본 삭제 여부, 요약 정보)"""
    src = Path(src)
    wb = openpyxl.load_workbook(src)
    if SUMMARY_SHEET in wb.sheetnames:
        raise SourceFormatError(f"이미 '{SUMMARY_SHEET}' 시트가 있음 (가공된 파일?)")
    data_ws = _data_sheet(wb)
    info = summarize(data_ws)
    data_max_row = data_ws.max_row

    expected, note = _expected_list(info)
    ws = wb.create_sheet(SUMMARY_SHEET, 0)
    build_summary(ws, info["counts"], info["typos"], expected, note)
    if info["typos"]:
        lines = "\n".join(f'      수집원번호 {t["ids"] or "-":>9}   "{t["raw"]}"  ->  {t["name"]}'
                          for t in info["typos"])
        log.warning("\n  %s\n  ※ 수집원명 오타 %d건 - 수집 시스템에서 이름 수정 필요 (%s)\n%s\n  %s",
                    "!" * 60, len(info["typos"]), src.name, lines, "!" * 60)
    for other in wb.worksheets[1:]:
        other.sheet_view.tabSelected = False
    wb.active = 0
    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.fullCalcOnLoad = True          # 엑셀에서 열 때 수식 바로 계산

    out = output_path(src.parent, info["site"], info["day"])
    try:
        wb.save(out)
        check = openpyxl.load_workbook(out, read_only=True)
        ok = SUMMARY_SHEET in check.sheetnames and _data_sheet(check).max_row == data_max_row
        check.close()
        if not ok:
            raise RuntimeError("저장된 결과 파일 검증 실패")
    except BaseException:
        if out.exists():
            out.unlink()
        raise

    deleted = False
    if delete_original:
        try:
            send_to_recycle_bin(src)
            deleted = True
        except OSError as e:
            log.warning("%s", e)

    log.info("가공 완료: %s -> %s (데이터 %d행, 수집원 %d개, 원본 %s)",
             src.name, out.name, info["rows"], len(info["counts"]),
             "휴지통으로 이동" if deleted else "유지")
    return out, deleted, info


# ---------------------------------------------------------------- 실행
def _log_file() -> Path | None:
    """실행 파일 옆 log.txt. 쓰기 권한이 없으면 %LOCALAPPDATA%\\SECTION_DATA_auto\\log.txt"""
    candidates = [BASE_DIR, Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "SECTION_DATA_auto"]
    for folder in candidates:
        try:
            folder.mkdir(parents=True, exist_ok=True)
            path = folder / "log.txt"
            with open(path, "a", encoding="utf-8"):
                pass
            return path
        except OSError:
            continue
    return None


def setup_logging(console: bool) -> None:
    if log.handlers:
        return
    log.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%Y-%m-%d %H:%M:%S")
    log_path = _log_file()
    if log_path:
        fh = logging.FileHandler(log_path, encoding="utf-8")
        fh.setFormatter(fmt)
        log.addHandler(fh)
    if console and sys.stdout is not None:
        sh = logging.StreamHandler(sys.stdout)
        sh.setFormatter(logging.Formatter("%(message)s"))
        log.addHandler(sh)


def main(argv=None) -> int:
    if sys.stdout is not None:
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="SECTION_DATA 엑셀 가공")
    ap.add_argument("files", nargs="*", help="처리할 파일 (없으면 Downloads 의 SECTION_DATA*.xlsx 전부)")
    ap.add_argument("--keep", action="store_true", help="원본을 지우지 않음")
    ap.add_argument("--open", action="store_true", help="결과 파일을 엑셀로 열기")
    args = ap.parse_args(argv)
    setup_logging(console=True)

    if args.files:
        files = [Path(f) for f in args.files]
    else:
        files = sorted(p for p in DOWNLOADS.iterdir() if p.is_file() and SOURCE_PATTERN.match(p.name))
    if not files:
        log.info("처리할 SECTION_DATA 파일이 없습니다. (%s)", DOWNLOADS)
        return 0

    failures = 0
    for f in files:
        try:
            out, _, _ = process_file(f, delete_original=not args.keep)
            if args.open:
                os.startfile(out)
        except Exception as e:  # noqa: BLE001 - 한 파일 실패가 나머지를 막지 않도록
            failures += 1
            log.error("실패: %s - %s", Path(f).name, e, exc_info=not isinstance(e, SourceFormatError))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
