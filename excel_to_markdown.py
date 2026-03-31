"""
Excel設計資料 → Markdown変換スクリプト（シートごとテキスト抽出）
"""

import sys
from pathlib import Path
import openpyxl


def expand_merged_cells(ws):
    for merged_range in list(ws.merged_cells.ranges):
        min_row, min_col = merged_range.min_row, merged_range.min_col
        value = ws.cell(min_row, min_col).value
        ws.unmerge_cells(str(merged_range))
        for row in ws.iter_rows(min_row=min_row, max_row=merged_range.max_row,
                                 min_col=min_col, max_col=merged_range.max_col):
            for cell in row:
                cell.value = value


def sheet_to_markdown(ws):
    lines = []
    for row in ws.iter_rows():
        values = list(dict.fromkeys(
            str(cell.value).strip() for cell in row
            if cell.value is not None and str(cell.value).strip() != ""
        ))
        if values:
            lines.append("  ".join(values))
    return "\n".join(lines)


def excel_to_markdown(excel_path: str) -> str:
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    path = Path(excel_path)

    metadata = f"""# {path.stem}

- ファイル名: {path.name}
- ファイルパス: {path.resolve()}
- シート数: {len(wb.sheetnames)}
- シート一覧: {', '.join(wb.sheetnames)}"""

    sections = [metadata]
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        expand_merged_cells(ws)
        content = sheet_to_markdown(ws)
        if content:
            sections.append(f"## {sheet_name}\n\n{content}")
    return "\n\n---\n\n".join(sections)


def main():
    script_dir = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent
    excel_files = list(script_dir.glob("*.xlsx")) + list(script_dir.glob("*.xls"))

    if not excel_files:
        print("Excelファイルが見つかりませんでした")
        sys.exit(1)

    for excel_path in excel_files:
        output_path = script_dir / (excel_path.stem + ".md")
        output_path.write_text(excel_to_markdown(str(excel_path)), encoding="utf-8")
        print(f"✅ 出力完了: {output_path}")


if __name__ == "__main__":
    main()
