
from __future__ import annotations

"""Launcher for Centralino confirmation + final report generation (V3)."""

from pathlib import Path
import json
import os
import shutil
import sys
import traceback
from datetime import datetime

from conferma_settimana import run_conferma
from report_settimana import build_final_report_workbook

APP_NAME = "CentralinoFair - Conferma e Report"
UPDATED_STATE_FILENAME = "stato_persone_post_conferma.csv"


def _candidate_workspace_roots() -> list[Path]:
    candidates: list[Path] = []
    env_root = os.environ.get("CENTRALINOFAIR_ROOT")
    if env_root:
        candidates.append(Path(env_root).expanduser().resolve())

    exe_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    script_dir = Path(__file__).resolve().parent
    cwd = Path.cwd().resolve()

    for base in [exe_dir, script_dir, cwd]:
        candidates.append(base)
        candidates.append(base.parent)
        candidates.append(base.parent.parent)

    seen = set()
    ordered: list[Path] = []
    for c in candidates:
        key = str(c)
        if key not in seen:
            seen.add(key)
            ordered.append(c)
    return ordered


def find_workspace_root() -> Path:
    for candidate in _candidate_workspace_roots():
        if (candidate / "config" / "app_settings.json").exists():
            return candidate
    raise FileNotFoundError(
        "Could not find workspace root. Expected config/app_settings.json in the workspace."
    )


def load_app_settings(workspace_root: Path) -> dict:
    path = workspace_root / "config" / "app_settings.json"
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def ensure_directories(workspace_root: Path, settings: dict) -> None:
    paths = settings["paths"]
    archive = settings.get("archive", {})
    logging = settings.get("logging", {})

    required = [
        workspace_root / paths["output_csv_dir"],
        workspace_root / Path(paths["review_workbook"]).parent,
        workspace_root / Path(paths["final_report"]).parent,
        workspace_root / archive.get("state_backups_dir", "archive/state_backups"),
        workspace_root / archive.get("review_snapshots_dir", "archive/review_snapshots"),
        workspace_root / archive.get("final_reports_dir", "archive/final_reports"),
        workspace_root / logging.get("run_log_file", "logs/run.log"),
        workspace_root / logging.get("lock_file", "logs/RUNNING.lock"),
    ]
    for path in required:
        p = Path(path)
        target = p if p.suffix == "" else p.parent
        target.mkdir(parents=True, exist_ok=True)


def write_log(workspace_root: Path, settings: dict, message: str) -> None:
    log_file = workspace_root / settings.get("logging", {}).get("run_log_file", "logs/run.log")
    log_file.parent.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with log_file.open("a", encoding="utf-8") as f:
        f.write(f"[{timestamp}] {message}\n")


class RunLock:
    def __init__(self, workspace_root: Path, settings: dict):
        self.lock_path = workspace_root / settings.get("logging", {}).get("lock_file", "logs/RUNNING.lock")

    def __enter__(self):
        self.lock_path.parent.mkdir(parents=True, exist_ok=True)
        if self.lock_path.exists():
            raise RuntimeError(
                f"Another run seems to be in progress (lock file exists: {self.lock_path})."
            )
        self.lock_path.write_text("RUNNING\n", encoding="utf-8")
        return self

    def __exit__(self, exc_type, exc, tb):
        try:
            if self.lock_path.exists():
                self.lock_path.unlink()
        except Exception:
            pass


def archive_existing_file(path: Path, archive_dir: Path, stem_prefix: str) -> None:
    if path.exists():
        archive_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        suffix = path.suffix or ".dat"
        archived = archive_dir / f"{stem_prefix}_{stamp}{suffix}"
        shutil.copy2(path, archived)


def promote_updated_state(workspace_root: Path, settings: dict) -> Path:
    paths = settings["paths"]
    state_csv = workspace_root / paths["state_csv"]
    updated_state = workspace_root / paths["output_csv_dir"] / UPDATED_STATE_FILENAME
    backup_dir = workspace_root / settings.get("archive", {}).get("state_backups_dir", "archive/state_backups")

    if not updated_state.exists():
        raise FileNotFoundError(f"Updated state CSV not found: {updated_state}")

    archive_existing_file(state_csv, backup_dir, "stato_persone_backup")
    shutil.copy2(updated_state, state_csv)
    return state_csv


def main() -> int:
    try:
        workspace_root = find_workspace_root()
        settings = load_app_settings(workspace_root)
        ensure_directories(workspace_root, settings)
        paths = settings["paths"]
        review_settings = settings.get("review_workbook_settings", {})

        workbook_path = workspace_root / paths["input_workbook"]
        state_csv = workspace_root / paths["state_csv"]
        fairness_config = workspace_root / paths["fairness_config"]
        output_csv_dir = workspace_root / paths["output_csv_dir"]
        review_workbook = workspace_root / paths["review_workbook"]
        final_report = workspace_root / paths["final_report"]
        final_pdf = final_report.with_suffix(".pdf")

        if not workbook_path.exists():
            raise FileNotFoundError(f"Input workbook not found: {workbook_path}")
        if not state_csv.exists():
            raise FileNotFoundError(f"Historical state CSV not found: {state_csv}")
        if not fairness_config.exists():
            raise FileNotFoundError(f"Fairness config not found: {fairness_config}")
        if not review_workbook.exists():
            raise FileNotFoundError(f"Review workbook not found: {review_workbook}")

        with RunLock(workspace_root, settings):
            write_log(workspace_root, settings, f"{APP_NAME} - START")

            run_conferma(
                workbook_path=workbook_path,
                review_workbook_path=review_workbook,
                state_csv_path=state_csv,
                config_path=fairness_config,
                output_dir=output_csv_dir,
                updated_state_filename=UPDATED_STATE_FILENAME,
                backup_original_state=False,
                sheet_name=None,
                selection_sheet_name=review_settings.get("selection_sheet", "Selezione_Umana"),
            )

            if settings.get("runtime", {}).get("backup_state_before_promote", True):
                promoted_path = promote_updated_state(workspace_root, settings)
            else:
                promoted_path = state_csv

            build_final_report_workbook(
                recommendation_csv=output_csv_dir / "raccomandazione_settimana.csv",
                applied_csv=output_csv_dir / "applied_assignments.csv",
                people_summary_csv=output_csv_dir / "people_summary_post_conferma.csv",
                review_selections_csv=output_csv_dir / "review_selections_snapshot.csv",
                output_xlsx=final_report,
                output_pdf=final_pdf,
            )

            if settings.get("runtime", {}).get("copy_final_report_to_archive", True):
                archive_dir = workspace_root / settings.get("archive", {}).get("final_reports_dir", "archive/final_reports")
                archive_existing_file(final_report, archive_dir, "report_settimana_finale")
                if final_pdf.exists():
                    archive_existing_file(final_pdf, archive_dir, "report_settimana_finale_pdf")

            write_log(
                workspace_root,
                settings,
                f"{APP_NAME} - OK - state promoted to {promoted_path}; final report generated at {final_report}",
            )

        print("Confirmation and final report completed successfully.")
        print(f"Workspace root: {workspace_root}")
        print(f"Final report workbook: {final_report}")
        if final_pdf.exists():
            print(f"Final report PDF: {final_pdf}")
        print(f"Historical state promoted to: {state_csv}")
        return 0

    except Exception as exc:
        try:
            root = find_workspace_root()
            settings = load_app_settings(root)
            write_log(root, settings, f"{APP_NAME} - ERROR - {exc}")
            write_log(root, settings, traceback.format_exc())
        except Exception:
            pass
        print(f"ERROR: {exc}")
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
