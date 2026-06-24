import os
import shutil
from datetime import datetime, date
from decimal import Decimal
from pathlib import Path

from sqlalchemy import create_engine, text
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import subprocess

try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass


DATABASE_URL = os.getenv("DATABASE_URL")
EXCEL_PATH = Path(os.getenv("EXCEL_PATH", "finance_tracker_2026.xlsx"))

if not DATABASE_URL:
    raise RuntimeError("DATABASE_URL is not set")


TABLE_SPECS = {
    "daily_expenses": {
        "sheet": "db_daily_expenses",
        "columns": [
            "id", "day", "date", "item", "category", "expense_group",
            "method", "account", "amount", "level", "status", "context",
            "note", "sheet", "table_name", "source", "created_at"
        ],
    },
    "income_logs": {
        "sheet": "db_income_logs",
        "columns": [
            "id", "day", "date", "item", "category", "method",
            "account", "amount", "status", "context", "note",
            "sheet", "table_name", "source", "created_at"
        ],
    },
    "transfer_logs": {
        "sheet": "db_transfer_logs",
        "columns": [
            "id", "day", "date", "item", "from_account", "to_account",
            "amount", "fee_amount", "method", "status", "context",
            "note", "sheet", "table_name", "source", "created_at"
        ],
    },
}

def run_git_command(args: list[str]):
    result = subprocess.run(
        args,
        cwd=Path.cwd(),
        text=True,
        capture_output=True,
    )

    if result.returncode != 0:
        raise RuntimeError(
            f"Git command failed: {' '.join(args)}\n"
            f"STDOUT: {result.stdout}\n"
            f"STDERR: {result.stderr}"
        )

    return result.stdout.strip()


def git_commit_and_push_excel(excel_path: Path, total_added: int):
    auto_git_push = os.getenv("AUTO_GIT_PUSH", "false").lower() == "true"
    git_branch = os.getenv("GIT_BRANCH", "main")

    if not auto_git_push:
        print("AUTO_GIT_PUSH=false, skip git push")
        return

    status = run_git_command(["git", "status", "--porcelain", str(excel_path)])

    if not status:
        print("No Excel changes to commit")
        return

    run_git_command(["git", "add", str(excel_path)])

    commit_message = (
        f"sync finance excel: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} "
        f"({total_added} new rows)"
    )

    run_git_command(["git", "commit", "-m", commit_message])
    run_git_command(["git", "push", "origin", git_branch])

    print("Excel committed and pushed to GitHub")


def safe_excel_value(value):
    if isinstance(value, Decimal):
        return float(value)

    if isinstance(value, datetime):
        return value.replace(tzinfo=None)

    if isinstance(value, date):
        return value

    return value


def load_or_create_workbook(path: Path):
    if path.exists():
        backup_path = path.with_name(
            f"{path.stem}_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}{path.suffix}"
        )
        shutil.copy2(path, backup_path)
        print(f"Backup created: {backup_path}")
        return load_workbook(path)

    wb = Workbook()
    default_sheet = wb.active
    default_sheet.title = "README"
    default_sheet["A1"] = "Finance Tracker 2026"
    default_sheet["A2"] = "This workbook is synced from Supabase."
    return wb


def setup_sheet(wb, sheet_name: str, columns: list[str]):
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.create_sheet(sheet_name)

    is_empty = ws.max_row == 1 and ws.max_column == 1 and ws["A1"].value is None

    if is_empty:
        ws.append(columns)

    existing_headers = [cell.value for cell in ws[1]]

    if existing_headers[:len(columns)] != columns:
        ws.delete_rows(1, 1)
        ws.insert_rows(1)
        for col_idx, column_name in enumerate(columns, start=1):
            ws.cell(row=1, column=col_idx).value = column_name

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="111827")

    ws.freeze_panes = "A2"

    for col_idx, column_name in enumerate(columns, start=1):
        width = max(12, min(28, len(column_name) + 4))
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    return ws


def setup_sync_state(wb):
    sheet_name = "_sync_state"

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.create_sheet(sheet_name)
        ws.append(["table_name", "last_id", "last_synced_at"])

    ws.sheet_state = "hidden"
    return ws


def get_last_id(sync_ws, table_name: str) -> int:
    for row in range(2, sync_ws.max_row + 1):
        if sync_ws.cell(row=row, column=1).value == table_name:
            value = sync_ws.cell(row=row, column=2).value
            return int(value or 0)

    return 0


def update_last_id(sync_ws, table_name: str, last_id: int):
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    for row in range(2, sync_ws.max_row + 1):
        if sync_ws.cell(row=row, column=1).value == table_name:
            sync_ws.cell(row=row, column=2).value = last_id
            sync_ws.cell(row=row, column=3).value = now
            return

    sync_ws.append([table_name, last_id, now])


def get_existing_ids(ws) -> set[int]:
    ids = set()

    for row in range(2, ws.max_row + 1):
        value = ws.cell(row=row, column=1).value
        if value is not None:
            try:
                ids.add(int(value))
            except Exception:
                pass

    return ids


def fetch_new_rows(engine, table_name: str, columns: list[str], last_id: int):
    sql = text(f"""
        select {", ".join(columns)}
        from {table_name}
        where id > :last_id
        order by id asc
    """)

    with engine.begin() as conn:
        return conn.execute(sql, {"last_id": last_id}).mappings().all()


def append_rows(ws, columns: list[str], rows, existing_ids: set[int]):
    added = 0
    max_id = 0

    for row in rows:
        row_id = int(row["id"])
        max_id = max(max_id, row_id)

        if row_id in existing_ids:
            continue

        ws.append([safe_excel_value(row[column]) for column in columns])
        added += 1

    return added, max_id


def main():
    engine = create_engine(
        DATABASE_URL,
        pool_pre_ping=True,
        pool_size=1,
        max_overflow=2,
    )

    wb = load_or_create_workbook(EXCEL_PATH)
    sync_ws = setup_sync_state(wb)

    total_added = 0

    for table_name, spec in TABLE_SPECS.items():
        sheet_name = spec["sheet"]
        columns = spec["columns"]

        ws = setup_sheet(wb, sheet_name, columns)

        last_id = get_last_id(sync_ws, table_name)
        existing_ids = get_existing_ids(ws)

        rows = fetch_new_rows(engine, table_name, columns, last_id)

        added, max_id = append_rows(ws, columns, rows, existing_ids)

        if max_id > last_id:
            update_last_id(sync_ws, table_name, max_id)

        total_added += added

        print(f"{table_name}: added {added} rows, last_id={max(last_id, max_id)}")

    wb.save(EXCEL_PATH)

    print(f"Done. Total added rows: {total_added}")
    print(f"Saved: {EXCEL_PATH}")

    git_commit_and_push_excel(EXCEL_PATH, total_added)


if __name__ == "__main__":
    main()