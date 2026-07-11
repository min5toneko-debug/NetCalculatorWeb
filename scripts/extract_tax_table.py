"""
간이세액표(근로소득 간이세액표) 데이터를 salary_calculator.xlsx에서 읽어
js/taxTable.js 로 재생성한다.

세율/간이세액표가 개정될 때(대개 매년 2월경) 새 xlsx로 다시 실행하면 된다.

사용법:
  python extract_tax_table.py [xlsx_path]

기본 xlsx_path: ../../NetCalculator/salary_calculator.xlsx (이 스크립트 기준 상대경로)
"""
import sys
import json
from pathlib import Path

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_XLSX = SCRIPT_DIR / ".." / ".." / "NetCalculator" / "salary_calculator.xlsx"
OUTPUT_JS = SCRIPT_DIR / ".." / "js" / "taxTable.js"


def main():
    xlsx_path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_XLSX
    xlsx_path = xlsx_path.resolve()
    if not xlsx_path.exists():
        raise SystemExit(f"xlsx 파일을 찾을 수 없습니다: {xlsx_path}")

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    table_sheet = wb["간이세액표"]

    # 행 4~649: [이상(천원), 미만(천원), 부양1명, ... 부양11명] x 646
    table_rows = []
    for r in range(4, 650):
        row = [table_sheet.cell(row=r, column=c).value for c in range(1, 14)]
        table_rows.append(row)

    # 행 650: 고액구간(1000만원 이상) 기준세액 행. [A, B, 부양1, ... 부양11]
    high_row = [table_sheet.cell(row=650, column=c).value for c in range(1, 14)]

    rate_sheet = wb["세율설정"]
    source_title = rate_sheet["A1"].value  # not present on rate sheet normally; fallback below
    header_note = table_sheet["A1"].value or ""

    js_lines = []
    js_lines.append("// 자동 생성 파일 — 직접 수정하지 말 것.")
    js_lines.append(f"// 생성: scripts/extract_tax_table.py, 원본: {xlsx_path.name}")
    if header_note:
        js_lines.append(f"// {header_note}")
    js_lines.append("// 각 행: [이상(천원), 미만(천원), 부양1명, 부양2명, ..., 부양11명]")
    js_lines.append("const TAX_TABLE = " + json.dumps(table_rows, ensure_ascii=False) + ";")
    js_lines.append("")
    js_lines.append("// 1,000만원 이상 고액구간 기준세액 행: [A, B, 부양1명, ..., 부양11명]")
    js_lines.append("const TAX_TABLE_HIGH = " + json.dumps(high_row, ensure_ascii=False) + ";")
    js_lines.append("")

    OUTPUT_JS.write_text("\n".join(js_lines), encoding="utf-8")
    print(f"작성 완료: {OUTPUT_JS} ({len(table_rows)}행 + 고액구간 1행)")


if __name__ == "__main__":
    main()
