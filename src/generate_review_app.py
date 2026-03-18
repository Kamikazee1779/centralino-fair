from __future__ import annotations

"""Launcher for Centralino review generation.

This script is meant to be packaged as a standalone Windows executable.
It reads ``config/app_settings.json`` from the installed workspace,
runs the fairness engine, and then builds the human review workbook.

Designed for a fixed local workspace layout.
"""

from pathlib import Path
import json
import os
import shutil
import sys
import traceback
from datetime import datetime

# Runtime imports from the existing project modules.
from fairness_engine import run_engine
from build_review_workbook import build_review_workbook


APP_NAME = "CentralinoFair - Genera Revisione"


def _candidate_workspace_roots() -> list[Path]:
    candidates: list[Path] = []

    env_root = os.environ.get("CENTRALINOFAIR_ROOT")
    if env_root:
        candidates.append(Path(env_root).expanduser().resolve())

    exe_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    script_dir = Path(__file__).resolve().parent
    cwd = Path.cwd().resolve()

    # Common layouts:
    # 1) workspace_root/exe/<exe>
    # 2) workspace_root/src/<script>.py
    # 3) workspace_root/<script>.py
    for base in [exe_dir, script_dir, cwd]:
        candidates.append(base)
        candidates.append(base.parent)
        candidates.append(base.parent.parent)

    # Deduplicate while preserving order.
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
        workspace_root / logging.get("run_log_file", "logs/run.log").__str__(),
        workspace_root / logging.get("lock_file", "logs/RUNNING.lock").__str__(),
    ]

    # For log/lock, create their parents.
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


def archive_previous_review_if_exists(workspace_root: Path, settings: dict) -> None:
    review_path = workspace_root / settings["paths"]["review_workbook"]
    archive_dir = workspace_root / settings.get("archive", {}).get("review_snapshots_dir", "archive/review_snapshots")
    if review_path.exists():
        archive_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        archived = archive_dir / f"review_settimana_{stamp}.xlsx"
        shutil.copy2(review_path, archived)


def main() -> int:
    try:
        workspace_root = find_workspace_root()
        settings = load_app_settings(workspace_root)
        ensure_directories(workspace_root, settings)
        paths = settings["paths"]

        workbook_path = workspace_root / paths["input_workbook"]
        state_csv = workspace_root / paths["state_csv"]
        fairness_config = workspace_root / paths["fairness_config"]
        output_csv_dir = workspace_root / paths["output_csv_dir"]
        review_workbook = workspace_root / paths["review_workbook"]

        if not workbook_path.exists():
            raise FileNotFoundError(f"Input workbook not found: {workbook_path}")
        if not state_csv.exists():
            raise FileNotFoundError(f"Historical state CSV not found: {state_csv}")
        if not fairness_config.exists():
            raise FileNotFoundError(f"Fairness config not found: {fairness_config}")

        with RunLock(workspace_root, settings):
            write_log(workspace_root, settings, f"{APP_NAME} - START")
            if settings.get("runtime", {}).get("copy_review_to_archive", True):
                archive_previous_review_if_exists(workspace_root, settings)

            run_engine(
                workbook_path=workbook_path,
                state_csv_path=state_csv,
                config_path=fairness_config,
                output_dir=output_csv_dir,
                sheet_name=None,
            )

            build_review_workbook(
                recommendation_csv=output_csv_dir / "raccomandazione_settimana.csv",
                review_options_csv=output_csv_dir / "review_options_per_slot.csv",
                output_xlsx=review_workbook,
            )

            write_log(
                workspace_root,
                settings,
                f"{APP_NAME} - OK - review workbook generated at {review_workbook}",
            )

        print("Review generation completed successfully.")
        print(f"Workspace root: {workspace_root}")
        print(f"Review workbook: {review_workbook}")
        return 0

    except Exception as exc:
        root = None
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
