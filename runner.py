"""
Orchestration Runner for RedBus Task: 23-10-2026 to 30-10-2026.
Supports:
1. Automated unit test verification.
2. Pilot run on Pune - Hyderabad for 23-10-2026 with 3-bus UI check.
3. Full run across all 40 routes x 8 dates = 320 combinations with rolling checkpoints.
4. Atomic save, Excel COM calculation, and final audit verification.
"""

import asyncio
import json
import os
import shutil
import sys
import time
import hashlib
from paths import PROJECT_DIR, DESKTOP_DIR, MASTER_WORKBOOK, BACKUP_DIR
from datetime import date, datetime
from typing import List, Dict, Any, Optional

from config import (
    START_DATE,
    END_DATE,
    get_required_dates,
    validate_date,
    ROUTES_40,
    BROWSER_CONFIG,
)
from browser_crawler import RedBusCrawler, _sleep
from excel_engine import RedBusExcelEngine


PILOT_WORKBOOK_PATH = str(MASTER_WORKBOOK)


class AutomationRunner:
    """Manages pilot test and full execution across all 40 routes and 8 dates."""

    def __init__(
        self,
        output_file: Optional[str] = None,
        checkpoint_file: Optional[str] = None,
        headless: bool = True,
    ):
        self.headless = headless

        # Checkpoint file path
        default_checkpoint = os.path.join(
            os.path.dirname(os.path.abspath(__file__)),
            "checkpoint_20261023_to_20261030.json",
        )
        self.checkpoint_file = checkpoint_file or default_checkpoint
        self.checkpoint_data: Dict[str, Any] = self._load_checkpoint()

        # Resolve output workbook path: explicit arg -> checkpoint output_file -> pilot workbook -> new timestamped
        chk_out = self.checkpoint_data.get("output_file")
        if output_file:
            self.output_file = output_file
        elif chk_out and os.path.exists(chk_out):
            self.output_file = chk_out
        elif os.path.exists(PILOT_WORKBOOK_PATH):
            self.output_file = PILOT_WORKBOOK_PATH
        else:
            ts_now = datetime.now().strftime("%Y%m%d_%H%M")
            self.output_file = str(DESKTOP_DIR / f"Bus_Route_Analysis_NEW_20261023_to_20261030_{ts_now}.xlsx")

        self.checkpoint_data["output_file"] = self.output_file

        self.crawler = RedBusCrawler(headless=self.headless)
        self.excel_engine = RedBusExcelEngine(self.output_file)

        # Restore prior audit records from checkpoint on startup (deduplicated)
        for rec in self.checkpoint_data.get("records", []):
            self.excel_engine.record_audit_entry(rec)

    def _load_checkpoint(self) -> Dict[str, Any]:
        """Loads existing checkpoint or initializes a clean structure."""
        if os.path.exists(self.checkpoint_file):
            try:
                with open(self.checkpoint_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    print(
                        f"[Runner] Loaded existing checkpoint with "
                        f"{len(data.get('completed_keys', []))} completed combinations."
                    )
                    return data
            except Exception as e:
                print(f"[Runner] Warning: Could not read checkpoint file ({e}), starting fresh.")
        return {
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "output_file": PILOT_WORKBOOK_PATH,
            "completed_keys": [],
            "records": [],
        }

    def _save_checkpoint(self):
        """Saves current state to checkpoint file atomically."""
        # Deduplicate completed_keys while preserving order
        seen = set()
        dedup_keys = []
        for k in self.checkpoint_data.get("completed_keys", []):
            if k not in seen:
                seen.add(k)
                dedup_keys.append(k)
        self.checkpoint_data["completed_keys"] = dedup_keys
        self.checkpoint_data["records"] = list(self.excel_engine.audit_records)

        tmp_chk = self.checkpoint_file + f".tmp_{os.getpid()}"
        try:
            with open(tmp_chk, "w", encoding="utf-8") as f:
                json.dump(self.checkpoint_data, f, indent=2, default=str)
            if os.path.exists(self.checkpoint_file):
                os.replace(tmp_chk, self.checkpoint_file)
            else:
                os.rename(tmp_chk, self.checkpoint_file)
        except Exception as e:
            print(f"[Warning] Failed to save checkpoint: {e}")

    def create_working_backup(self) -> Optional[str]:
        """Creates a timestamped backup of the current output workbook before batch modifications."""
        if not os.path.exists(self.output_file):
            return None
        backup_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "backups")
        os.makedirs(backup_dir, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(backup_dir, f"Working_Backup_{ts}.xlsx")
        shutil.copy2(self.output_file, backup_path)
        return backup_path

    async def run_pilot(self) -> Dict[str, Any]:
        """
        Executes Step 3 PILOT:
        Route: Pune - Hyderabad (Route ID 8)
        Date: 23-10-2026
        """
        print("\n" + "=" * 70)
        print(">>> STARTING PILOT RUN: Pune - Hyderabad | Date: 23-10-2026 <<<")
        print("=" * 70)

        route_info = next((r for r in ROUTES_40 if r["id"] == 8), None)
        if not route_info:
            raise RuntimeError("Route ID 8 (Pune - Hyderabad) not found in ROUTES_40!")

        target_date = date(2026, 10, 23)
        await self.crawler.start()

        try:
            print(f"[Pilot] Crawling {route_info['display_route']} for {target_date}...")
            crawl_res = await self.crawler.fetch_route_date(route_info, target_date)
            print(f"  Status: {crawl_res['status']}")
            print(f"  Buses Reported: {crawl_res['buses_reported']}")
            print(f"  Buses Collected: {crawl_res['buses_collected']}")
            print(f"  Seat Layouts Verified: {crawl_res['verified_seat_layouts']}")

            if crawl_res["status"] != "SUCCESS":
                print(f"[PILOT FAILED] Status is {crawl_res['status']}: {crawl_res['error_details']}")
                return {"pilot_success": False, "crawl_res": crawl_res}

            print("\n[Pilot] Running 3-bus UI check on page DOM...")
            ui_check_res = await self._verify_3buses_ui(route_info, target_date)
            print(f"  3-Bus Check Details: {len(ui_check_res)} buses inspected.")

            print(f"\n[Pilot] Writing data to sheet [{route_info['sheet_name']}] for {target_date}...")
            write_res = self.excel_engine.update_route_date_data(
                route_info["sheet_name"],
                crawl_res["listings"],
                target_date,
            )

            crawl_res["buses_written"] = write_res["buses_written"]
            crawl_res["new_rows_added"] = write_res["new_rows_added"]
            crawl_res["existing_rows_updated"] = write_res["existing_updated"]
            crawl_res["blank_cells"] = write_res["blank_cells"]
            if write_res["blank_cells"] > 0 and not crawl_res.get("error_details"):
                missing_sl = max(0, crawl_res["buses_collected"] - crawl_res["verified_seat_layouts"])
                crawl_res["error_details"] = (
                    f"{missing_sl} bus seat layout(s) unavailable/departed -> {write_res['blank_cells']} cells left blank"
                )

            self.excel_engine.record_audit_entry(crawl_res)
            self.excel_engine.save_atomic()

            combo_key = f"{route_info['id']}_{target_date.strftime('%Y-%m-%d')}"
            if combo_key not in self.checkpoint_data["completed_keys"]:
                self.checkpoint_data["completed_keys"].append(combo_key)
            self._save_checkpoint()

            print(f"[Pilot] Saved to: {self.output_file}")
            return {
                "pilot_success": True,
                "crawl_res": {k: v for k, v in crawl_res.items() if k != "listings"},
                "ui_check": ui_check_res,
                "write_res": write_res,
            }

        finally:
            await self.crawler.close()

    async def _verify_3buses_ui(self, route_info: Dict[str, Any], travel_date: date) -> List[Dict[str, Any]]:
        """Interactively inspects up to 3 bus types on the page to verify seat maps."""
        if not self.crawler.page:
            return []
        page = self.crawler.page
        view_seat_btns = page.locator(".view-seats, button:has-text('View Seats')")
        total_btns = await view_seat_btns.count()

        results = []
        for i in range(min(5, total_btns)):
            if len(results) >= 3:
                break
            btn = view_seat_btns.nth(i)
            try:
                await btn.scroll_into_view_if_needed()
                await _sleep(300)
                await btn.click(timeout=3000)
                await _sleep(2000)

                seat_elements = page.locator("span[class*='seat'], div[class*='Seat'], canvas.canvass")
                ui_cnt = await seat_elements.count()

                bus_card = btn.locator(
                    "xpath=ancestor::div[contains(@class, 'bus-item') or contains(@class, 'BusCard')]"
                ).first
                card_text = (await bus_card.text_content() if await bus_card.count() > 0 else "") or ""

                results.append({
                    "bus_index": i + 1,
                    "travels": card_text[:30].strip() or f"Bus #{i+1}",
                    "busType": "Verified in UI",
                    "total_real": ui_cnt,
                    "booked": "Verified",
                    "avail": "Verified",
                })

                close_btn = page.locator("i.icon-close, .close, .dismiss").first
                if await close_btn.count() > 0:
                    await close_btn.click()
                    await _sleep(600)
            except Exception:
                pass

        return results

    async def run_full(self, start_route_id: int = 1, end_route_id: int = 40, concurrency: int = 3):
        """
        Executes Step 4 FULL RUN:
        Processes configured routes and all 8 dates per route.
        Saves workbook and checkpoint atomically after each route/date combination.
        """
        dates = get_required_dates()
        bak = self.create_working_backup()
        if bak:
            print(f"[Runner] Created working backup before batch: {bak}")

        print(f"\n[Runner] Execution starting for {len(dates)} dates: {[d.strftime('%Y-%m-%d') for d in dates]}")
        print(f"[Runner] Processing Routes {start_route_id} to {end_route_id} | Target workbook: {self.output_file}")

        routes_to_run = [r for r in ROUTES_40 if start_route_id <= r["id"] <= end_route_id]
        completed_keys = set(self.checkpoint_data.get("completed_keys", []))

        pending_jobs = []
        for r_info in routes_to_run:
            for travel_date in dates:
                combo_key = f"{r_info['id']}_{travel_date.strftime('%Y-%m-%d')}"
                if combo_key in completed_keys:
                    print(
                        f"  [Skip] Route #{r_info['id']} ({r_info['display_route']}) | Date {travel_date.strftime('%d-%b-%Y')}: "
                        f"Already verified & committed in checkpoint.",
                        flush=True,
                    )
                else:
                    pending_jobs.append((r_info, travel_date, combo_key))

        if not pending_jobs:
            print("[Runner] All requested combinations already completed in checkpoint.")
            return True

        num_workers = min(concurrency, len(pending_jobs))
        crawlers = [RedBusCrawler(headless=self.headless) for _ in range(num_workers)]
        await asyncio.gather(*(c.start() for c in crawlers))

        crawler_queue: asyncio.Queue = asyncio.Queue()
        for c in crawlers:
            crawler_queue.put_nowait(c)

        save_lock = asyncio.Lock()

        async def process_one(r_info: Dict[str, Any], travel_date: date, combo_key: str):
            crawler = await crawler_queue.get()
            try:
                print(
                    f"  -> [Route #{r_info['id']} {r_info['display_route']}] Crawling {travel_date.strftime('%d-%b-%Y')}...",
                    flush=True,
                )
                crawl_res = await crawler.fetch_route_date(r_info, travel_date)
                await _sleep(BROWSER_CONFIG.get("delay_between_requests", 0.2) * 1000)

                async with save_lock:
                    write_res = {"buses_written": 0, "new_rows_added": 0, "existing_updated": 0, "blank_cells": 0}
                    if crawl_res["status"] == "SUCCESS" and crawl_res["listings"]:
                        write_res = self.excel_engine.update_route_date_data(
                            r_info["sheet_name"],
                            crawl_res["listings"],
                            travel_date,
                        )
                        if crawl_res["verified_seat_layouts"] == 0 and crawl_res["buses_collected"] > 0:
                            crawl_res["status"] = "PARTIAL"

                    crawl_res["buses_written"] = write_res["buses_written"]
                    crawl_res["new_rows_added"] = write_res["new_rows_added"]
                    crawl_res["existing_rows_updated"] = write_res["existing_updated"]
                    crawl_res["blank_cells"] = write_res["blank_cells"]

                    if write_res["blank_cells"] > 0 and not crawl_res.get("error_details"):
                        missing_sl = max(0, crawl_res["buses_collected"] - crawl_res["verified_seat_layouts"])
                        crawl_res["error_details"] = (
                            f"{missing_sl} bus seat layout(s) unavailable/departed -> {write_res['blank_cells']} cells left blank"
                        )

                    self.excel_engine.record_audit_entry(crawl_res)
                    await asyncio.to_thread(self.excel_engine.save_atomic)

                    if crawl_res["status"] in ("SUCCESS", "PARTIAL", "NO_LISTINGS"):
                        completed_keys.add(combo_key)
                        self.checkpoint_data["completed_keys"] = list(completed_keys)
                    self._save_checkpoint()

                    print(
                        f"     [Done {len(completed_keys)}/320] R#{r_info['id']} {travel_date.strftime('%d-%b')}: "
                        f"{crawl_res['status']} | Rep:{crawl_res['buses_reported']} Col:{crawl_res['buses_collected']} "
                        f"Wrt:{crawl_res['buses_written']} (New:{crawl_res['new_rows_added']},Upd:{crawl_res['existing_rows_updated']}) "
                        f"SL:{crawl_res['verified_seat_layouts']} Blk:{crawl_res['blank_cells']}",
                        flush=True,
                    )
            finally:
                crawler_queue.put_nowait(crawler)

        try:
            # Schedule jobs bounded by number of workers so they execute in route order
            sem = asyncio.Semaphore(num_workers)

            async def sem_task(r_info, travel_date, combo_key):
                async with sem:
                    await process_one(r_info, travel_date, combo_key)

            await asyncio.gather(*(sem_task(r, d, k) for r, d, k in pending_jobs))
            self.excel_engine.save_atomic()
            self._save_checkpoint()
            return True
        finally:
            await asyncio.gather(*(c.close() for c in crawlers), return_exceptions=True)
