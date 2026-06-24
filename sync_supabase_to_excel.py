import os
import time
import shutil
import subprocess
import warnings
from copy import copy
from datetime import datetime, date
from decimal import Decimal
from pathlib import Path
from typing import Any

from sqlalchemy import create_engine, text
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass


warnings.filterwarnings(
    "ignore",
    message="Data Validation extension is not supported and will be removed",
)


DATABASE_URL = os.getenv("DATABASE_URL")
EXCEL_PATH = Path(os.getenv("EXCEL_PATH", "finance_tracker_2026.xlsx"))

AUTO_GIT_PUSH = os.getenv("AUTO_GIT_PUSH", "false").strip().lower() == "true"
GIT_BRANCH = os.getenv("GIT_BRANCH", "").strip()
RUN_LOOP = os.getenv("RUN_LOOP", "false").strip().lower() == "true"
SYNC_INTERVAL_SECONDS = int(os.getenv("SYNC_INTERVAL_SECONDS", "3600"))

if not DATABASE_URL:
    raise RuntimeError("DATABASE_URL is not set")


STATE_SHEET = "_sync_state"
LOG_SHEET = "_sync_log"

STATE_COLUMNS = [
    "table_name",
    "last_id",
    "last_sheet",
    "last_excel_row",
    "last_synced_at",
    "last_status",
    "last_message",
]

LOG_COLUMNS = [
    "run_id",
    "started_at",
    "finished_at",
    "table_name",
    "from_id",
    "to_id",
    "fetched_rows",
    "added_rows",
    "excel_sheets",
    "status",
    "message",
]


TABLE_SPECS = {
    "income_logs": {
        "source_columns": [
            "id",
            "day",
            "date",
            "item",
            "category",
            "method",
            "account",
            "amount",
            "status",
            "context",
            "note",
            "sheet",
            "table_name",
            "source",
            "created_at",
        ],
        "marker": "INCOME LOG",
        "next_markers": ["FIXED NECESSARY EXPENSE", "DAILY EXPENSE LOG", "INTERNAL TRANSFER LOG"],
        "data_start_fallback": 7,
        "capacity": 25,
        "max_col": 11,
        "check_cols": list(range(2, 12)),
    },
    "daily_expenses": {
        "source_columns": [
            "id",
            "day",
            "date",
            "item",
            "category",
            "expense_group",
            "method",
            "account",
            "amount",
            "level",
            "status",
            "context",
            "note",
            "sheet",
            "table_name",
            "source",
            "created_at",
        ],
        "marker": "DAILY EXPENSE LOG",
        "next_markers": ["INTERNAL TRANSFER LOG"],
        "data_start_fallback": 58,
        "capacity": 100,
        "max_col": 13,
        "check_cols": list(range(2, 14)),
    },
    "transfer_logs": {
        "source_columns": [
            "id",
            "day",
            "date",
            "item",
            "from_account",
            "to_account",
            "amount",
            "fee_amount",
            "method",
            "status",
            "context",
            "note",
            "sheet",
            "table_name",
            "source",
            "created_at",
        ],
        "marker": "INTERNAL TRANSFER LOG",
        "next_markers": [],
        "data_start_fallback": 162,
        "capacity": 20,
        "max_col": 9,
        "check_cols": list(range(2, 10)),
    },
}


def run_git_command(args: list[str], check: bool = True) -> subprocess.CompletedProcess:
    result = subprocess.run(
        args,
        cwd=Path.cwd(),
        text=True,
        capture_output=True,
    )

    if check and result.returncode != 0:
        raise RuntimeError(
            f"Git command failed: {' '.join(args)}\n"
            f"STDOUT: {result.stdout}\n"
            f"STDERR: {result.stderr}"
        )

    return result


def is_git_repo() -> bool:
    result = run_git_command(["git", "rev-parse", "--is-inside-work-tree"], check=False)
    return result.returncode == 0 and result.stdout.strip() == "true"


def get_git_branch() -> str:
    if GIT_BRANCH:
        return GIT_BRANCH

    result = run_git_command(["git", "branch", "--show-current"], check=False)
    branch = result.stdout.strip()

    if branch:
        return branch

    return "main"


def get_repo_root() -> Path:
    result = run_git_command(["git", "rev-parse", "--show-toplevel"])
    return Path(result.stdout.strip())


def git_path(path: Path) -> str:
    if not is_git_repo():
        return str(path)

    repo_root = get_repo_root()
    absolute_path = path.resolve()

    try:
        return str(absolute_path.relative_to(repo_root))
    except ValueError:
        return str(path)


def has_unmerged_conflict() -> bool:
    result = run_git_command(["git", "status", "--porcelain"], check=False)
    if result.returncode != 0:
        return False

    for line in result.stdout.splitlines():
        if line.startswith(("UU", "AA", "DD", "AU", "UA", "DU", "UD")):
            return True

    return False


def git_prepare_before_sync(excel_path: Path):
    if not AUTO_GIT_PUSH:
        return

    if not is_git_repo():
        print("Not a git repository, skip git prepare")
        return

    if has_unmerged_conflict():
        raise RuntimeError("Git has merge conflicts. Resolve conflicts before sync.")

    branch = get_git_branch()
    excel_git_path = git_path(excel_path)

    status = run_git_command(
        ["git", "status", "--porcelain", "--", excel_git_path],
        check=False,
    )

    if status.stdout.strip():
        raise RuntimeError(
            "Excel file has uncommitted changes before sync. "
            "Commit, stash, or discard them before running sync."
        )

    pull = run_git_command(
        ["git", "pull", "--rebase", "origin", branch],
        check=False,
    )

    if pull.returncode != 0:
        stderr = pull.stderr.lower()

        remote_missing = (
            "couldn't find remote ref" in stderr
            or "could not find remote ref" in stderr
            or "no such ref was fetched" in stderr
            or "couldn't find remote ref" in pull.stdout.lower()
        )

        if remote_missing:
            print(f"Remote branch not found: {branch}. Skip pull.")
            return

        raise RuntimeError(
            f"Git pull failed.\n"
            f"STDOUT: {pull.stdout}\n"
            f"STDERR: {pull.stderr}"
        )


def git_commit_and_push_excel(excel_path: Path, total_added: int):
    if not AUTO_GIT_PUSH:
        print("AUTO_GIT_PUSH=false, skip git push")
        return

    if not is_git_repo():
        print("Not a git repository, skip git push")
        return

    if has_unmerged_conflict():
        raise RuntimeError("Git has merge conflicts. Resolve conflicts before push.")

    branch = get_git_branch()
    excel_git_path = git_path(excel_path)

    status = run_git_command(
        ["git", "status", "--porcelain", "--", excel_git_path],
        check=False,
    )

    if status.stdout.strip():
        run_git_command(["git", "add", excel_git_path])

        commit_message = (
            f"sync finance excel: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} "
            f"({total_added} new rows)"
        )

        commit = run_git_command(
            ["git", "commit", "-m", commit_message],
            check=False,
        )

        if commit.returncode != 0:
            combined = f"{commit.stdout}\n{commit.stderr}".lower()
            if "nothing to commit" not in combined:
                raise RuntimeError(
                    f"Git commit failed.\n"
                    f"STDOUT: {commit.stdout}\n"
                    f"STDERR: {commit.stderr}"
                )
    else:
        print("No Excel changes to commit")

    run_git_command(["git", "push", "-u", "origin", f"HEAD:{branch}"])
    print(f"Excel pushed to GitHub branch: {branch}")


def safe_excel_value(value: Any):
    if isinstance(value, Decimal):
        return float(value)

    if isinstance(value, datetime):
        return value.replace(tzinfo=None)

    if isinstance(value, date):
        return value

    return value


def safe_float(value: Any) -> float:
    if value is None:
        return 0.0

    if isinstance(value, Decimal):
        return float(value)

    try:
        return float(value)
    except Exception:
        return 0.0


def parse_db_date(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()

    if isinstance(value, date):
        return value

    if isinstance(value, str):
        return datetime.strptime(value[:10], "%Y-%m-%d").date()

    raise ValueError(f"Invalid date value: {value}")


def month_sheet_name_from_row(row: dict[str, Any]) -> str:
    row_date = parse_db_date(row["date"])
    return f"date_{row_date.month:02d}_{row_date.year}"


def backup_workbook(path: Path):
    if not path.exists():
        return

    backup_path = path.with_name(
        f"{path.stem}_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}{path.suffix}"
    )
    shutil.copy2(path, backup_path)
    print(f"Backup created: {backup_path}")


def load_or_create_workbook(path: Path):
    if path.exists():
        return load_workbook(path), False

    wb = Workbook()
    ws = wb.active
    ws.title = "README"
    ws["A1"] = "Finance Tracker 2026"
    ws["A2"] = "This workbook is synced from Supabase."
    return wb, True


def style_header_row(ws, row_num: int, max_col: int):
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="111827")
        ws.column_dimensions[get_column_letter(col)].width = max(
            12,
            min(30, len(str(cell.value or "")) + 4),
        )


def ensure_sheet_with_headers(wb, sheet_name: str, columns: list[str]) -> tuple[Any, bool]:
    changed = False

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.create_sheet(sheet_name)
        changed = True

    existing_headers = [ws.cell(row=1, column=i).value for i in range(1, len(columns) + 1)]

    if existing_headers != columns:
        for col_idx, column_name in enumerate(columns, start=1):
            ws.cell(row=1, column=col_idx).value = column_name
        changed = True

    style_header_row(ws, 1, len(columns))
    ws.freeze_panes = "A2"
    ws.sheet_state = "visible"

    return ws, changed


def setup_sync_sheets(wb) -> tuple[Any, Any, bool]:
    state_ws, state_changed = ensure_sheet_with_headers(wb, STATE_SHEET, STATE_COLUMNS)
    log_ws, log_changed = ensure_sheet_with_headers(wb, LOG_SHEET, LOG_COLUMNS)

    return state_ws, log_ws, state_changed or log_changed


def get_last_id(state_ws, table_name: str) -> int:
    for row in range(2, state_ws.max_row + 1):
        if state_ws.cell(row=row, column=1).value == table_name:
            value = state_ws.cell(row=row, column=2).value
            try:
                return int(value or 0)
            except Exception:
                return 0

    return 0


def update_sync_state(
    state_ws,
    table_name: str,
    last_id: int,
    last_sheet: str,
    last_excel_row: int,
    status: str,
    message: str,
):
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    values = [
        table_name,
        last_id,
        last_sheet,
        last_excel_row,
        now,
        status,
        message,
    ]

    for row in range(2, state_ws.max_row + 1):
        if state_ws.cell(row=row, column=1).value == table_name:
            for col_idx, value in enumerate(values, start=1):
                state_ws.cell(row=row, column=col_idx).value = value
            return

    state_ws.append(values)


def append_sync_log(
    log_ws,
    run_id: str,
    started_at: str,
    finished_at: str,
    table_name: str,
    from_id: int,
    to_id: int,
    fetched_rows: int,
    added_rows: int,
    excel_sheets: list[str],
    status: str,
    message: str,
):
    log_ws.append([
        run_id,
        started_at,
        finished_at,
        table_name,
        from_id,
        to_id,
        fetched_rows,
        added_rows,
        ", ".join(sorted(set(excel_sheets))),
        status,
        message,
    ])


def fetch_new_rows(engine, table_name: str, columns: list[str], last_id: int):
    sql = text(f"""
        select {", ".join(columns)}
        from {table_name}
        where id > :last_id
        order by id asc
    """)

    with engine.begin() as conn:
        return [dict(row) for row in conn.execute(sql, {"last_id": last_id}).mappings().all()]


def find_marker_row(ws, marker: str) -> int | None:
    target = marker.strip().lower()

    for row in range(1, ws.max_row + 1):
        for col in range(1, min(ws.max_column, 20) + 1):
            value = ws.cell(row=row, column=col).value
            if value is None:
                continue

            text_value = str(value).strip().lower()
            if text_value == target or text_value.startswith(target):
                return row

    return None


def find_next_marker_row(ws, start_row: int, markers: list[str]) -> int | None:
    found_rows = []

    for marker in markers:
        marker_row = find_marker_row_after(ws, marker, start_row)
        if marker_row:
            found_rows.append(marker_row)

    if not found_rows:
        return None

    return min(found_rows)


def find_marker_row_after(ws, marker: str, start_row: int) -> int | None:
    target = marker.strip().lower()

    for row in range(start_row + 1, ws.max_row + 1):
        for col in range(1, min(ws.max_column, 20) + 1):
            value = ws.cell(row=row, column=col).value
            if value is None:
                continue

            text_value = str(value).strip().lower()
            if text_value == target or text_value.startswith(target):
                return row

    return None


def is_data_row_empty(ws, row_num: int, check_cols: list[int]) -> bool:
    for col in check_cols:
        value = ws.cell(row=row_num, column=col).value

        if value is None:
            continue

        if isinstance(value, str) and value.strip() == "":
            continue

        return False

    return True


def last_used_data_row(ws, data_start: int, min_end: int, check_cols: list[int]) -> int:
    last_used = data_start - 1
    scan_end = max(ws.max_row, min_end)

    for row in range(data_start, scan_end + 1):
        if not is_data_row_empty(ws, row, check_cols):
            last_used = row

    return max(min_end, last_used)


def copy_row_style(ws, source_row: int, target_row: int, max_col: int):
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height

    for col in range(1, max_col + 1):
        source = ws.cell(row=source_row, column=col)
        target = ws.cell(row=target_row, column=col)

        if source.has_style:
            target._style = copy(source._style)

        if source.number_format:
            target.number_format = source.number_format

        if source.alignment:
            target.alignment = copy(source.alignment)

        if source.border:
            target.border = copy(source.border)

        if source.fill:
            target.fill = copy(source.fill)

        if source.font:
            target.font = copy(source.font)


def get_section_bounds(ws, spec: dict[str, Any]) -> dict[str, Any]:
    marker_row = find_marker_row(ws, spec["marker"])

    if marker_row:
        header_row = marker_row + 1
        data_start = marker_row + 2
    else:
        data_start = spec["data_start_fallback"]
        header_row = data_start - 1
        marker_row = data_start - 2

    capacity_end = data_start + spec["capacity"] - 1
    next_marker_row = find_next_marker_row(ws, marker_row, spec["next_markers"])

    if next_marker_row:
        section_end = next_marker_row - 1
    else:
        section_end = last_used_data_row(
            ws,
            data_start=data_start,
            min_end=capacity_end,
            check_cols=spec["check_cols"],
        )

    return {
        "marker_row": marker_row,
        "header_row": header_row,
        "data_start": data_start,
        "capacity_end": capacity_end,
        "section_end": section_end,
        "next_marker_row": next_marker_row,
    }


def get_next_no(ws, data_start: int, section_end: int, check_cols: list[int]) -> int:
    max_no = 0

    for row in range(data_start, section_end + 1):
        if is_data_row_empty(ws, row, check_cols):
            continue

        value = ws.cell(row=row, column=1).value

        try:
            max_no = max(max_no, int(value))
        except Exception:
            pass

    return max_no + 1


def get_first_empty_or_insert(ws, spec: dict[str, Any]) -> tuple[int, int]:
    bounds = get_section_bounds(ws, spec)
    data_start = bounds["data_start"]
    section_end = bounds["section_end"]
    next_marker_row = bounds["next_marker_row"]
    max_col = spec["max_col"]
    check_cols = spec["check_cols"]

    for row in range(data_start, section_end + 1):
        if is_data_row_empty(ws, row, check_cols):
            no_value = get_next_no(ws, data_start, section_end, check_cols)
            return row, no_value

    if next_marker_row:
        insert_at = next_marker_row
    else:
        insert_at = section_end + 1

    template_row = max(data_start, insert_at - 1)

    ws.insert_rows(insert_at, 1)
    copy_row_style(ws, template_row, insert_at, max_col)

    no_value = get_next_no(ws, data_start, insert_at, check_cols)

    return insert_at, no_value


def make_note_with_fee(row: dict[str, Any]) -> str:
    note = str(row.get("note") or "").strip()
    fee_amount = safe_float(row.get("fee_amount"))

    if fee_amount <= 0:
        return note

    fee_text = f"Fee: {fee_amount:.2f}"

    if note:
        return f"{note} | {fee_text}"

    return fee_text


def excel_values_for_row(table_name: str, row: dict[str, Any], no_value: int) -> list[Any]:
    if table_name == "income_logs":
        return [
            no_value,
            safe_excel_value(parse_db_date(row["date"])),
            row.get("day"),
            row.get("item"),
            row.get("category"),
            row.get("context"),
            row.get("method"),
            row.get("account"),
            safe_excel_value(row.get("amount")),
            row.get("status"),
            row.get("note"),
        ]

    if table_name == "daily_expenses":
        return [
            no_value,
            safe_excel_value(parse_db_date(row["date"])),
            row.get("day"),
            row.get("item"),
            row.get("category"),
            row.get("expense_group"),
            row.get("method"),
            row.get("account"),
            safe_excel_value(row.get("amount")),
            row.get("level"),
            row.get("status"),
            row.get("context"),
            row.get("note"),
        ]

    if table_name == "transfer_logs":
        return [
            no_value,
            safe_excel_value(parse_db_date(row["date"])),
            row.get("from_account"),
            row.get("to_account"),
            row.get("method"),
            safe_excel_value(row.get("amount")),
            row.get("item"),
            row.get("status"),
            make_note_with_fee(row),
        ]

    raise ValueError(f"Unknown table_name: {table_name}")


def write_values(ws, row_num: int, values: list[Any]):
    for col_idx, value in enumerate(values, start=1):
        ws.cell(row=row_num, column=col_idx).value = value


def append_row_to_month_sheet(wb, table_name: str, row: dict[str, Any]) -> tuple[str, int]:
    sheet_name = month_sheet_name_from_row(row)

    if sheet_name not in wb.sheetnames:
        raise RuntimeError(f"Sheet not found: {sheet_name}")

    ws = wb[sheet_name]
    spec = TABLE_SPECS[table_name]

    excel_row, no_value = get_first_empty_or_insert(ws, spec)
    values = excel_values_for_row(table_name, row, no_value)

    write_values(ws, excel_row, values)

    return sheet_name, excel_row


def set_workbook_recalculation(wb):
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass


def sync_once():
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    git_prepare_before_sync(EXCEL_PATH)

    engine = create_engine(
        DATABASE_URL,
        pool_pre_ping=True,
        pool_size=1,
        max_overflow=2,
    )

    wb, workbook_created = load_or_create_workbook(EXCEL_PATH)
    state_ws, log_ws, sync_sheets_changed = setup_sync_sheets(wb)

    total_added = 0
    workbook_changed = workbook_created or sync_sheets_changed

    for table_name, spec in TABLE_SPECS.items():
        table_started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        last_id = get_last_id(state_ws, table_name)
        from_id = last_id + 1

        rows = fetch_new_rows(
            engine=engine,
            table_name=table_name,
            columns=spec["source_columns"],
            last_id=last_id,
        )

        added_rows = 0
        max_id = last_id
        last_sheet = ""
        last_excel_row = 0
        excel_sheets = []

        try:
            for row in rows:
                row_id = int(row["id"])
                sheet_name, excel_row = append_row_to_month_sheet(wb, table_name, row)

                added_rows += 1
                max_id = max(max_id, row_id)
                last_sheet = sheet_name
                last_excel_row = excel_row
                excel_sheets.append(sheet_name)

            if added_rows > 0:
                update_sync_state(
                    state_ws=state_ws,
                    table_name=table_name,
                    last_id=max_id,
                    last_sheet=last_sheet,
                    last_excel_row=last_excel_row,
                    status="SUCCESS",
                    message=f"Added {added_rows} rows",
                )

                append_sync_log(
                    log_ws=log_ws,
                    run_id=run_id,
                    started_at=table_started_at,
                    finished_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    table_name=table_name,
                    from_id=from_id,
                    to_id=max_id,
                    fetched_rows=len(rows),
                    added_rows=added_rows,
                    excel_sheets=excel_sheets,
                    status="SUCCESS",
                    message=f"Added {added_rows} rows",
                )

                workbook_changed = True

            total_added += added_rows

            print(f"{table_name}: added {added_rows} rows, last_id={max_id}")

        except Exception as exc:
            update_sync_state(
                state_ws=state_ws,
                table_name=table_name,
                last_id=last_id,
                last_sheet=last_sheet,
                last_excel_row=last_excel_row,
                status="ERROR",
                message=str(exc),
            )

            append_sync_log(
                log_ws=log_ws,
                run_id=run_id,
                started_at=table_started_at,
                finished_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                table_name=table_name,
                from_id=from_id,
                to_id=last_id,
                fetched_rows=len(rows),
                added_rows=added_rows,
                excel_sheets=excel_sheets,
                status="ERROR",
                message=str(exc),
            )

            workbook_changed = True
            raise

    set_workbook_recalculation(wb)

    if workbook_changed:
        backup_workbook(EXCEL_PATH)
        wb.save(EXCEL_PATH)

        print(f"Done. Total added rows: {total_added}")
        print(f"Saved: {EXCEL_PATH}")

        git_commit_and_push_excel(EXCEL_PATH, total_added)
    else:
        print("No new rows. Excel not changed.")


def main():
    if RUN_LOOP:
        while True:
            try:
                sync_once()
            except Exception as exc:
                print(f"SYNC ERROR: {exc}")

            print(f"Sleep {SYNC_INTERVAL_SECONDS} seconds...")
            time.sleep(SYNC_INTERVAL_SECONDS)

    else:
        sync_once()


if __name__ == "__main__":
    main()