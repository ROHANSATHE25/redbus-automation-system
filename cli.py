"""
Command Line Interface for RedBus Automation System.

Usage:
  python cli.py --gui                                      # Launch native Windows Control Panel
  python cli.py --task1                                    # Run Task 1 (defaults to today IST)
  python cli.py --task1 --date 2026-12-11                  # Run Task 1 for explicit travel date
  python cli.py --task2                                    # Run Task 2 (active dynamic reporting period)
  python cli.py --task2 --start-date 2026-12-11 --end-date 2026-12-15
  python cli.py --task3                                    # Run Task 3 Historical Comparison (0 network calls)
  python cli.py --all                                      # Run unified pipeline: Task 1 -> Task 2 -> Task 3
  python cli.py --recovery-snapshot                        # Create verified external SQLite recovery snapshot
  python cli.py --test                                     # Run mandatory verification suites
"""

import argparse
import asyncio
import json
import os
import sys
import unittest
from datetime import datetime, date
from typing import List, Optional

from config import ROUTES_40, resolve_date_config, validate_date
from config_task2 import validate_date as validate_task2_date
from config_task3 import validate_task3_date
from execution_modes import (
    EXEC_MODE_COORDINATED,
    EXEC_MODE_NEW_RUN,
    EXEC_MODE_RESUME_RUN,
)
from runner import AutomationRunner
from runner_task1 import Task1Runner
from runner_task2 import Task2Runner


VALID_ROUTE_IDS = frozenset(int(r["id"]) for r in ROUTES_40)

EXEC_MODE_CLI_MAP = {
    "new": EXEC_MODE_NEW_RUN,
    "resume": EXEC_MODE_RESUME_RUN,
    "coordinated": EXEC_MODE_COORDINATED,
}


def parse_iso_date_arg(raw: Optional[str], arg_name: str) -> Optional[date]:
    """Strictly parses a YYYY-MM-DD CLI argument, raising ValueError with clear context."""
    if raw is None or not str(raw).strip():
        return None
    s = str(raw).strip()
    try:
        parsed = datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(f"Invalid {arg_name}='{s}'. Expected YYYY-MM-DD format.") from exc
    return validate_date(parsed)


def parse_routes_arg(raw: str) -> Optional[List[int]]:
    """Strictly validates comma-separated route IDs against the authoritative 40 configured routes."""
    if not raw or not raw.strip():
        return None
    route_ids: List[int] = []
    seen = set()
    for token in raw.split(","):
        tok = token.strip()
        if not tok:
            continue
        if not tok.isdigit():
            raise ValueError(f"Invalid route ID '{tok}' in --routes. Must be integers between 1 and 40.")
        rid = int(tok)
        if rid not in VALID_ROUTE_IDS:
            raise ValueError(f"Route ID {rid} is not in the authorized 40-route set (1..40).")
        if rid not in seen:
            seen.add(rid)
            route_ids.append(rid)
    return route_ids or None


def run_unit_tests() -> int:
    tests_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tests")
    loader = unittest.TestLoader()
    suite = loader.discover(tests_dir, pattern="test_*.py", top_level_dir=os.path.dirname(os.path.abspath(__file__)))
    runner = unittest.TextTestRunner(verbosity=2)
    res = runner.run(suite)
    return 0 if res.wasSuccessful() else 1


def build_parser() -> argparse.ArgumentParser:
    res = resolve_date_config()
    default_t1 = res.task1_default_date.strftime("%Y-%m-%d")
    default_t2_start = (res.task2_effective_start_date or res.reporting_period_start).strftime("%Y-%m-%d")
    default_t2_end = res.task2_end_date.strftime("%Y-%m-%d")

    parser = argparse.ArgumentParser(description="RedBus 40 Routes Automation & Control Panel")
    parser.add_argument("--gui", "--panel", action="store_true", help="Launch native Windows Control Panel GUI")
    parser.add_argument("--test", action="store_true", help="Run comprehensive unit tests")
    parser.add_argument("--pilot", action="store_true", help="Run legacy pilot runner")
    parser.add_argument("--task1", action="store_true", help="Run Task 1 (Bus Listing single travel date)")
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        help=f"Travel date for Task 1 (YYYY-MM-DD, dynamic IST default: {default_t1})",
    )
    parser.add_argument(
        "--task2",
        action="store_true",
        help=f"Run Task 2 (Booking & Rates; dynamic active window default: {default_t2_start} to {default_t2_end})",
    )
    parser.add_argument(
        "--start-date",
        type=str,
        default=None,
        help=f"Start travel/reporting date (YYYY-MM-DD, dynamic default: {default_t2_start})",
    )
    parser.add_argument(
        "--end-date",
        type=str,
        default=None,
        help=f"End travel/reporting date (YYYY-MM-DD, dynamic default: {default_t2_end})",
    )
    parser.add_argument(
        "--task3",
        action="store_true",
        help="Run Task 3 (Historical Comparison Engine across configured reporting period, 0 network calls)",
    )
    parser.add_argument(
        "--task3-start-date",
        type=str,
        default=None,
        help="Optional explicit Task 3 reporting period start date (YYYY-MM-DD; defaults to reporting period start)",
    )
    parser.add_argument(
        "--task3-end-date",
        type=str,
        default=None,
        help="Optional explicit Task 3 reporting period end date (YYYY-MM-DD; defaults to reporting period end)",
    )
    parser.add_argument(
        "--all",
        action="store_true",
        help="Run unified end-to-end pipeline: Task 1 -> Task 2 -> Task 3",
    )
    parser.add_argument(
        "--recovery-snapshot",
        action="store_true",
        help="Create a verified, compressed SQLite recovery snapshot outside the DB and Git directories",
    )
    parser.add_argument("--workers", type=int, default=2, help="Number of authorized network workers (default: 2)")
    parser.add_argument("--routes", type=str, default="", help="Optional comma-separated authorized route IDs (1..40)")
    parser.add_argument(
        "--mode",
        type=str,
        choices=["full-fresh", "fast-report"],
        default="full-fresh",
        help="Execution mode for --all: full-fresh (Mode B live) or fast-report (Mode A from SQLite store)",
    )
    parser.add_argument(
        "--execution-mode",
        type=str,
        choices=["new", "resume", "coordinated"],
        default="new",
        help="Run lifecycle mode: new (fresh run), resume (resume checkpoint), coordinated (Task 1 -> Task 2 handoff)",
    )
    parser.add_argument("--full", action="store_true", help="Run legacy full runner")
    parser.add_argument("--start-route", type=int, default=1, help="Starting route ID (1-40)")
    parser.add_argument("--end-route", type=int, default=40, help="Ending route ID (1-40)")
    parser.add_argument("--no-headless", action="store_true", help="Run browser in headful mode")
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.workers < 1:
        print(f"[CLI Error] --workers must be >= 1, got {args.workers}", file=sys.stderr)
        return 2

    try:
        route_ids_opt = parse_routes_arg(args.routes)
        t1_date_opt = parse_iso_date_arg(args.date, "--date")
        start_date_opt = parse_iso_date_arg(args.start_date, "--start-date")
        end_date_opt = parse_iso_date_arg(args.end_date, "--end-date")
        t3_start_opt = parse_iso_date_arg(args.task3_start_date, "--task3-start-date")
        t3_end_opt = parse_iso_date_arg(args.task3_end_date, "--task3-end-date")
        if start_date_opt and end_date_opt and start_date_opt > end_date_opt:
            raise ValueError(f"--start-date ({start_date_opt}) cannot be after --end-date ({end_date_opt}).")
        if t3_start_opt and t3_end_opt and t3_start_opt > t3_end_opt:
            raise ValueError(f"--task3-start-date ({t3_start_opt}) cannot be after --task3-end-date ({t3_end_opt}).")
    except ValueError as err:
        print(f"[CLI Error] {err}", file=sys.stderr)
        return 2

    if args.gui:
        import control_panel
        control_panel.main()
        return 0

    if args.test:
        return run_unit_tests()

    if args.recovery_snapshot:
        from db_recovery import create_recovery_snapshot
        from paths import PROJECT_DIR
        db_path = os.path.join(str(PROJECT_DIR), "redbus_master_store.db")
        snap_res = create_recovery_snapshot(db_path, reason="cli_manual")
        print(json.dumps(snap_res, indent=2))
        return 0 if snap_res.get("ok") else 1

    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

    date_cfg = resolve_date_config()
    exec_mode = EXEC_MODE_CLI_MAP.get(args.execution_mode, EXEC_MODE_NEW_RUN)

    try:
        if args.all:
            from pipeline_orchestrator import PipelineOrchestrator
            t1_d = t1_date_opt or date_cfg.task1_default_date
            s_d = start_date_opt or date_cfg.task2_effective_start_date or date_cfg.reporting_period_start
            e_d = end_date_opt or date_cfg.task2_end_date
            orch = PipelineOrchestrator(
                task1_date=t1_d,
                task2_start_date=s_d,
                task2_end_date=e_d,
                task3_start_date=t3_start_opt or date_cfg.reporting_period_start,
                task3_end_date=t3_end_opt or date_cfg.reporting_period_end,
                route_ids=route_ids_opt,
                headless=not args.no_headless,
                max_workers=args.workers,
                execution_mode="fast_report" if args.mode == "fast-report" else "full_fresh",
            )
            res = asyncio.run(orch.run())
            return 0 if (isinstance(res, dict) and res.get("success")) else 1

        if args.task1:
            t1_d = t1_date_opt or date_cfg.task1_default_date
            runner = Task1Runner(
                target_date=t1_d,
                route_ids=route_ids_opt,
                headless=not args.no_headless,
                max_workers=args.workers,
                date_config=date_cfg,
                execution_mode=exec_mode,
            )
            res = asyncio.run(runner.run())
            return 0 if (isinstance(res, dict) and res.get("success")) else 1

        if args.task2:
            s_d = validate_task2_date(start_date_opt or date_cfg.task2_effective_start_date or date_cfg.reporting_period_start)
            e_d = validate_task2_date(end_date_opt) if end_date_opt else None
            runner = Task2Runner(
                start_date=s_d,
                end_date=e_d,
                task1_ref_date=t1_date_opt or s_d,
                route_ids=route_ids_opt,
                headless=not args.no_headless,
                max_workers=args.workers,
                date_config=date_cfg,
                execution_mode=exec_mode,
            )
            res = asyncio.run(runner.run())
            return 0 if (isinstance(res, dict) and res.get("success")) else 1

        if args.task3:
            from runner_task3 import Task3Runner
            eff_t3_s = t3_start_opt or start_date_opt
            eff_t3_e = t3_end_opt or end_date_opt
            t3_s = validate_task3_date(eff_t3_s) if eff_t3_s else None
            t3_e = validate_task3_date(eff_t3_e) if eff_t3_e else None
            runner = Task3Runner(start_date=t3_s, end_date=t3_e)
            res = runner.run()
            return 0 if (isinstance(res, dict) and res.get("success")) else 1

        if args.pilot:
            runner = AutomationRunner(headless=not args.no_headless)
            res = asyncio.run(runner.run_pilot())
            return 0 if (isinstance(res, dict) and res.get("pilot_success")) else 1

        if args.full:
            runner = AutomationRunner(headless=not args.no_headless)
            res = asyncio.run(runner.run_full(start_route_id=args.start_route, end_route_id=args.end_route))
            return 0 if (res is None or (isinstance(res, dict) and res.get("success", True))) else 1

        # Default to GUI if no arguments passed
        import control_panel
        control_panel.main()
        return 0
    except Exception as exc:
        print(f"[CLI Fatal Error] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
