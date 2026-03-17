"""Generate an agenda.xlsx from a hardcoded schedule.

Usage:
    python agenda_generator.py

This script uses openpyxl to write a simple agenda with the following rules:
- Parse lines of the form:
    時間：...，內容：...，講者：...
- When 講者 is "無": merge the content + speaker cells horizontally and center the merged cell.
- When adjacent 講者 values are the same (and not "無"): merge speaker cells vertically.
- Speaker cells are centered (horizontally + vertically).
"""

from __future__ import annotations

from openpyxl import Workbook
from openpyxl.styles import Alignment


SCHEDULE_TEXT = """時間：09:00~09:30，內容：報到，講者：無
時間：09:30~09:50，內容：開場致詞，講者：林院長
時間：09:50~10:20，內容：5G 專網與企業數位轉型的實踐之路，講者：張教授
時間：10:20~10:50，內容：AI 驅動的智慧工廠無線網路架構設計，講者：李教授
時間：10:50~11:10，內容：Break，講者：無
時間：11:10~11:40，內容：Open RAN 生態系統的發展與挑戰，講者：研究團隊
時間：11:40~12:10，內容：雲原生架構在 5G 核心網路中的應用，講者：研究團隊
時間：12:10~13:30，內容：Lunch，講者：無
時間：13:30~14:00，內容：毫米波通訊技術與室內定位整合應用，講者：研究團隊
時間：14:00~14:30，內容：網路切片技術於醫療場域的實證研究，講者：胡教授
時間：14:30~14:50，內容：Break，講者：無
時間：14:50~15:30，內容：O-RAN 近即時控制器 xApp 開發實戰，講者：研究團隊
時間：15:30~16:00，內容：綜合座談與交流，講者：研究團隊
時間：16:00~16:20，內容：Break，講者：無
時間：16:20~17:00，內容：Energy-Efficient Resource Allocation in O-RAN Architecture，講者：賴博士
時間：17:00~17:40，內容：Deep Reinforcement Learning for Network Slicing Optimization，講者：賴博士
時間：17:40~18:10，內容：Dinner，講者：無
時間：18:10~18:50，內容：Federated Learning Approaches for Privacy-Preserving 6G Networks，講者：陳教授
時間：18:50~19:30，內容：Digital Twin-Enabled Intelligent RAN Management，講者：陳教授
時間：19:30~20:00，內容：Panel Discussion and Closing Remarks，講者：研究團隊
"""


def parse_schedule(text: str) -> list[dict[str, str]]:
    """Parse schedule text into a list of row dicts."""

    rows: list[dict[str, str]] = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue

        parts = [p.strip() for p in line.split("，") if p.strip()]
        row: dict[str, str] = {}
        for p in parts:
            if p.startswith("時間："):
                row["time"] = p.split("：", 1)[1].strip()
            elif p.startswith("內容："):
                row["content"] = p.split("：", 1)[1].strip()
            elif p.startswith("講者："):
                row["speaker"] = p.split("：", 1)[1].strip()

        if set(row.keys()) != {"time", "content", "speaker"}:
            raise ValueError(f"無法解析行: {line!r}")

        rows.append(row)

    return rows


def build_workbook(rows: list[dict[str, str]]) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Agenda"

    ws.append(["時間", "內容", "講者"])

    for r in rows:
        ws.append([r["time"], r["content"], r["speaker"]])

    # Header centering
    for col in range(1, 4):
        ws.cell(row=1, column=col).alignment = Alignment(horizontal="center", vertical="center")

    # Merge horizontal: when speaker is "無", merge 內容+講者
    for idx, r in enumerate(rows, start=2):
        if r["speaker"] == "無":
            ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=3)
            merged_cell = ws.cell(row=idx, column=2)
            merged_cell.alignment = Alignment(horizontal="center", vertical="center")

    # Merge vertical: consecutive identical speakers (excluding "無")
    row_count = len(rows)
    row = 2
    while row <= row_count + 1:
        speaker = ws.cell(row=row, column=3).value
        if speaker == "無":
            row += 1
            continue

        start_row = row
        end_row = row + 1
        while end_row <= row_count + 1 and ws.cell(row=end_row, column=3).value == speaker:
            end_row += 1

        if end_row - start_row > 1:
            ws.merge_cells(start_row=start_row, start_column=3, end_row=end_row - 1, end_column=3)

        # Ensure the (possibly merged) speaker cell is centered
        ws.cell(row=start_row, column=3).alignment = Alignment(horizontal="center", vertical="center")

        row = end_row

    # Set a few column widths for readability
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 48
    ws.column_dimensions["C"].width = 22

    return wb


def main() -> None:
    rows = parse_schedule(SCHEDULE_TEXT)
    wb = build_workbook(rows)
    wb.save("agenda.xlsx")
    print("Created agenda.xlsx")


if __name__ == "__main__":
    main()
