"""
Command Line Interface for RedBus Automation.
Usage:
  python cli.py --gui              # Launch native Windows Control Panel
  python cli.py --task1            # Run Task 1 (Bus Listing, default 24-Oct-2026)
  python cli.py --task1 --date 2026-10-25
  python cli.py --task2            # Run Task 2 (Booking & Rates to 20-Nov-2026)
  python cli.py --task2 --start-date 2026-10-24
  python cli.py --test             # Run all unit tests
  python cli.py --pilot            # Run pilot test (Pune-Hyderabad, 23-10-2026)
  python cli.py --full             # Run full 40 routes runner
"""

import argparse
import asyncio
import os
import sys
import unittest
from datetime import datetime, date

from config import START_DATE, END_DATE, resolve_date_config
from runner import AutomationRunner
from runner_task1 import Task1Runner
from runner_task2 import Task2Runner, TASK2_DEFAULT_START, TASK2_HARD_END_DATE


def run_unit_tests():
    tests_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tests")
    loader = unittest.TestLoader()
    suite = loader.discover(tests_dir, pattern="test_*.py", top_level_dir=os.path.dirname(os.path.abspath(__file__)))
    runner = unittest.TextTestRunner(verbosity=2)
    res = runner.run(suite)
    return 0 if res.wasSuccessful() else 1


def main():
    parser = argparse.ArgumentParser(description="RedBus 40 Routes Automation & Control Panel")
    parser.add_argument("--gui", "--panel", action="store_true", help="Launch native Windows Control Panel GUI")
    parser.add_argument("--test", action="store_true", help="Run comprehensive unit tests")
    parser.add_argument("--pilot", action="store_true", help="Run pilot test (Pune-Hyderabad, 23-10-2026)")
    parser.add_argument("--task1", action="store_true", help="Run Task 1 (Bus Listing single travel date)")
    parser.add_argument(
        "--date",
        type=str,
        default=START_DATE.strftime("%Y-%m-%d"),
        help=f"Travel date for Task 1 (YYYY-MM-DD, {START_DATE.strftime('%d-%b-%Y')} to {END_DATE.strftime('%d-%b-%Y')})",
    )
    parser.add_argument(
        "--task2",
        action="store_true",
        help=f"Run Task 2 (Booking & Rates to {TASK2_HARD_END_DATE.strftime('%d-%b-%Y')})",
    )
    parser.add_argument(
        "--start-date",
        type=str,
        default=TASK2_DEFAULT_START.strftime("%Y-%m-%d"),
        help=f"Start travel date for Task 2 (YYYY-MM-DD, default {TASK2_DEFAULT_START.strftime('%Y-%m-%d')})",
    )
    parser.add_argument(
        "--end-date",
        type=str,
        default=TASK2_HARD_END_DATE.strftime("%Y-%m-%d"),
        help=f"End travel date for Task 2 (capped at {TASK2_HARD_END_DATE.strftime('%Y-%m-%d')})",
    )
    parser.add_argument(
        "--task3",
        action="store_true",
        help="Run Task 3 (Combined Horizontal Route Analysis, to 30-Nov)",
    )
    parser.add_argument(
        "--all",
        action="store_true",
        help="Run unified end-to-end pipeline: Task 1 -> Task 2 -> Task 3",
    )
    parser.add_argument("--workers", type=int, default=1, help="Number of authorized network workers (default: 1)")
    parser.add_argument("--routes", type=str, default="", help="Optional comma-separated route IDs (e.g. 1,2)")
    parser.add_argument(
        "--mode",
        type=str,
        choices=["full-fresh", "fast-report"],
        default="full-fresh",
        help="Execution mode for --all: full-fresh (Mode B live) or fast-report (Mode A from SQLite store)",
    )
    parser.add_argument("--full", action="store_true", help="Run full 40 routes x 8 dates runner")
    parser.add_argument("--start-route", type=int, default=1, help="Starting route ID (1-40)")
    parser.add_argument("--end-route", type=int, default=40, help="Ending route ID (1-40)")
    parser.add_argument("--no-headless", action="store_true", help="Run browser in headful mode")

    args = parser.parse_args()

    if args.gui:
        import control_panel
        control_panel.main()
        return

    if args.test:
        sys.exit(run_unit_tests())

    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

    route_ids_opt = [int(x.strip()) for x in args.routes.split(",") if x.strip().isdigit()] or None

    if args.all:
        from pipeline_orchestrator import PipelineOrchestrator
        t1_date = datetime.strptime(args.date, "%Y-%m-%d").date() if args.date else None
        s_date = datetime.strptime(args.start_date, "%Y-%m-%d").date()
        e_date = min(datetime.strptime(args.end_date, "%Y-%m-%d").date(), TASK2_HARD_END_DATE)
        orch = PipelineOrchestrator(
            task1_date=t1_date,
            task2_start_date=s_date,
            task2_end_date=e_date,
            route_ids=route_ids_opt,
            headless=not args.no_headless,
            max_workers=args.workers,
            execution_mode="fast_report" if args.mode == "fast-report" else "full_fresh",
        )
        res = asyncio.run(orch.run())
        sys.exit(0 if res.get("success") else 1)

    if args.task1:
        t_date = datetime.strptime(args.date, "%Y-%m-%d").date()
        runner = Task1Runner(
            target_date=t_date,
            route_ids=route_ids_opt,
            headless=not args.no_headless,
            max_workers=args.workers,
        )
        asyncio.run(runner.run())
        sys.exit(0)

    if args.task2:
        s_date = datetime.strptime(args.start_date, "%Y-%m-%d").date()
        e_date = min(datetime.strptime(args.end_date, "%Y-%m-%d").date(), TASK2_HARD_END_DATE)
        runner = Task2Runner(
            start_date=s_date,
            end_date=e_date,
            route_ids=route_ids_opt,
            headless=not args.no_headless,
            max_workers=args.workers,
        )
        asyncio.run(runner.run())
        sys.exit(0)

    if args.task3:
        from runner_task3 import Task3Runner
        runner = Task3Runner()
        res = runner.run()
        sys.exit(0 if res.get("success") else 1)

    runner = AutomationRunner(headless=not args.no_headless)

    if args.pilot:
        res = asyncio.run(runner.run_pilot())
        sys.exit(0 if res.get("pilot_success") else 1)

    if args.full:
        asyncio.run(runner.run_full(start_route_id=args.start_route, end_route_id=args.end_route))
        sys.exit(0)

    # Default to GUI if no arguments passed
    import control_panel
    control_panel.main()


if __name__ == "__main__":
    main()
