"""은행 거래내역서(PDF/Excel)를 표준 CSV로 변환한다."""
from __future__ import annotations

import csv
import io
import re
from pathlib import Path


CSV_HEADERS = ("거래일자", "구분", "거래금액", "거래후잔액", "거래내용")
MAX_FILE_SIZE = 10 * 1024 * 1024

_ROW_RE = re.compile(
    r"^\s*(\d{4}-\d{2}-\d{2})\s+(\d{2}:\d{2}:\d{2})\s+"
    r"(.+?)\s+(-?[\d,]+)\s+([\d,]+)(?:\s+(.*?))?\s*$"
)
_PAGE_NUMBER_RE = re.compile(r"^\s*\d+\s*/(?:\s*/)?\s*\d+\s*$")
_HEADER_ALIASES = {
    "거래일자": {"거래일자", "거래일시", "거래일", "일자", "날짜"},
    "구분": {"구분", "거래구분", "거래유형", "적요"},
    "거래금액": {"거래금액", "금액", "출금액", "출금금액"},
    "거래후잔액": {"거래후잔액", "거래후잔고", "잔액", "잔고"},
    "거래내용": {"거래내용", "내용", "거래처", "받는분보낸분", "기재내용"},
}


class TransactionFileError(ValueError):
    """사용자에게 그대로 안내해도 되는 변환 오류."""


def _clean_header(value) -> str:
    return re.sub(r"[\s_\-()]", "", str(value or "")).lower()


def _number(value, field: str) -> int:
    if isinstance(value, bool) or value is None or str(value).strip() == "":
        raise TransactionFileError(f"{field} 값이 비어 있습니다.")
    text = str(value).strip().replace(",", "").replace("원", "")
    try:
        return int(float(text))
    except ValueError as exc:
        raise TransactionFileError(f"{field} 값 '{value}'을 숫자로 읽을 수 없습니다.") from exc


def _date_time(value) -> str:
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    text = str(value or "").strip().replace(".", "-").replace("/", "-")
    text = re.sub(r"\s+", " ", text)
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        text += " 00:00:00"
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}(?::\d{2})?", text):
        raise TransactionFileError(f"거래일자 '{value}'의 형식을 알 수 없습니다.")
    return text if len(text) == 19 else text + ":00"


def parse_pdf(content: bytes) -> list[dict]:
    try:
        from pypdf import PdfReader
        reader = PdfReader(io.BytesIO(content))
    except Exception as exc:
        raise TransactionFileError("PDF를 열 수 없습니다. 암호나 파일 손상 여부를 확인해 주세요.") from exc

    rows: list[dict] = []
    for page in reader.pages:
        try:
            text = page.extract_text(extraction_mode="layout") or ""
        except TypeError:  # 구버전 pypdf 호환
            text = page.extract_text() or ""
        for raw_line in text.splitlines():
            line = raw_line.strip()
            match = _ROW_RE.match(raw_line)
            if match:
                date, time, kind, amount, balance, description = match.groups()
                rows.append({
                    "거래일자": f"{date} {time}",
                    "구분": kind.strip(),
                    "거래금액": _number(amount, "거래금액"),
                    "거래후잔액": _number(balance, "거래후잔액"),
                    "거래내용": (description or "").strip(),
                })
            elif rows and line and not _PAGE_NUMBER_RE.match(line) and not any(
                marker in line for marker in ("거래일자", "단위: 원")
            ):
                # 토스 PDF는 긴 거래내용만 다음 줄의 오른쪽 열에 이어진다.
                leading_spaces = len(raw_line) - len(raw_line.lstrip())
                if leading_spaces >= 40:
                    rows[-1]["거래내용"] = (rows[-1]["거래내용"] + " " + line).strip()

    if not rows:
        raise TransactionFileError(
            "거래 행을 찾지 못했습니다. 텍스트가 포함된 토스뱅크 형식의 거래내역서인지 확인해 주세요."
        )
    return rows


def _column_map(values) -> dict[str, int]:
    normalized = [_clean_header(v) for v in values]
    result = {}
    for standard, aliases in _HEADER_ALIASES.items():
        alias_set = {_clean_header(a) for a in aliases}
        for index, value in enumerate(normalized):
            if value in alias_set:
                result[standard] = index
                break
    return result


def parse_excel(content: bytes, suffix: str) -> list[dict]:
    matrix = []
    try:
        if suffix == ".xlsx":
            from openpyxl import load_workbook
            sheet = load_workbook(io.BytesIO(content), read_only=True, data_only=True).active
            matrix = [list(row) for row in sheet.iter_rows(values_only=True)]
        else:
            try:
                import xlrd
            except ImportError as exc:
                raise TransactionFileError(".xls 처리를 위해 xlrd 패키지가 필요합니다.") from exc
            sheet = xlrd.open_workbook(file_contents=content).sheet_by_index(0)
            matrix = [sheet.row_values(i) for i in range(sheet.nrows)]
    except TransactionFileError:
        raise
    except Exception as exc:
        raise TransactionFileError("Excel 파일을 열 수 없습니다. 파일 손상 여부를 확인해 주세요.") from exc

    header_index = None
    columns = {}
    for index, values in enumerate(matrix[:30]):
        candidate = _column_map(values)
        if all(name in candidate for name in CSV_HEADERS):
            header_index, columns = index, candidate
            break
    if header_index is None:
        raise TransactionFileError("Excel에서 거래일자·구분·거래금액·거래후잔액·거래내용 헤더를 찾지 못했습니다.")

    rows = []
    for values in matrix[header_index + 1:]:
        if not any(value not in (None, "") for value in values):
            continue
        try:
            rows.append({
                "거래일자": _date_time(values[columns["거래일자"]]),
                "구분": str(values[columns["구분"]] or "").strip(),
                "거래금액": _number(values[columns["거래금액"]], "거래금액"),
                "거래후잔액": _number(values[columns["거래후잔액"]], "거래후잔액"),
                "거래내용": str(values[columns["거래내용"]] or "").strip(),
            })
        except TransactionFileError:
            # 합계/안내 문구 등 거래행이 아닌 꼬리 행은 건너뛴다.
            continue
    if not rows:
        raise TransactionFileError("Excel에서 변환 가능한 거래 행을 찾지 못했습니다.")
    return rows


def convert_to_csv(filename: str, content: bytes) -> tuple[bytes, int]:
    if not content:
        raise TransactionFileError("업로드한 파일이 비어 있습니다.")
    if len(content) > MAX_FILE_SIZE:
        raise TransactionFileError("파일은 최대 10MB까지 업로드할 수 있습니다.")
    suffix = Path(filename).suffix.lower()
    if suffix == ".pdf":
        rows = parse_pdf(content)
    elif suffix in {".xlsx", ".xls"}:
        rows = parse_excel(content, suffix)
    else:
        raise TransactionFileError("PDF, XLSX, XLS 파일만 지원합니다.")

    output = io.StringIO(newline="")
    writer = csv.DictWriter(output, fieldnames=CSV_HEADERS)
    writer.writeheader()
    writer.writerows(rows)
    # Excel에서 한글이 깨지지 않도록 UTF-8 BOM을 포함한다.
    return output.getvalue().encode("utf-8-sig"), len(rows)
