import time
import threading
import atexit
import logging
from typing import Tuple
from venv import logger
import pandas as pd
from pathlib import Path
from datetime import datetime
from utils.sharepoint_graph_api import SharePointGraphAPI
from config.config import config
from concurrent.futures import ThreadPoolExecutor

# ==========================================
# Constants
# ==========================================
BASE_DIR = Path(__file__).resolve().parent
# ==========================================
# Setup Logging
# ==========================================
def setup_logging():
    log_dir = BASE_DIR / "logs"
    log_dir.mkdir(exist_ok=True)
    log_filename = log_dir / datetime.now().strftime("RPA_Log_%Y%m%d_%H%M%S.txt")
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s\t%(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
        handlers=[
            logging.FileHandler(log_filename, encoding='utf-8'),
            logging.StreamHandler()
        ],
        force=True
    )

# ==========================================
# Phase Functions
# ==========================================

def fmt_duration(seconds: float) -> str:
    h = int(seconds // 3600)
    m = int((seconds % 3600) // 60)
    s = int(seconds % 60)
    if h > 0:
        return f"{h:02d}:{m:02d}:{s:02d}"
    return f"{m:02d}:{s:02d}"


def log_timing(label: str, start: float, end: float):
    logger.info(
        f"⏱️  {label:<10} | "
        f"Begin: {datetime.fromtimestamp(start).strftime('%H:%M:%S')} | "
        f"End: {datetime.fromtimestamp(end).strftime('%H:%M:%S')} | "
        f"Duration: {fmt_duration(end - start)}"
    )


def phase1_sharepoint_graph_api() -> dict:  # ← แก้ return type ให้ตรง
    """เชื่อมต่อ SharePoint Graph API และดึงรายการที่มีอยู่แล้ว"""

    try:
        delete_before = 1
        insert_new    = 1

        sp_bot = SharePointGraphAPI(config.sp)

        if not sp_bot.connect():  # ← แก้ให้ guard early return
            raise ConnectionError("❌ Failed to connect to SharePoint")

        run_start = time.time()

        # Step 1
        t0, t_delete_end = None, None
        if delete_before:
            t0 = time.time()
            delete_success = sp_bot.delete_all_items()
            t_delete_end = time.time()
            if not delete_success:
                raise RuntimeError("❌ Failed to delete data! Stopping operation.")
            time.sleep(10)
        else:
            logging.info("🟠 Delete_before = 0 → Skip deleting old data")

        # Step 2
        t1, t_insert_end = None, None
        if insert_new:
            df       = sp_bot.download_excel_from_sharepoint(config.sp.file_url)
            df_clean = sp_bot.etl_transform_safety(df)
            logging.info("=" * 50)
            t1 = time.time()
            sp_bot.add_new_items(df_clean)
            t_insert_end = time.time()
        else:
            logging.info("ℹ️ Insert_new = 0 → Skip importing new data")

        return {
            "run_start"    : run_start,
            "delete_start" : t0,
            "delete_end"   : t_delete_end,
            "insert_start" : t1,
            "insert_end"   : t_insert_end,
        }

    except Exception as e:
        logging.error(f"❌ Phase 1 Error: {e}")
        raise


def _suppress_threading_exit_error():
    """Suppress Python 3.13 threading __del__ NoneType error on exit"""
    if hasattr(threading, "_shutdown"):
        setattr(threading, "_shutdown", lambda: None)


# ==========================================
# Orchestrator
# ==========================================
def main():
    logging.info("🤖 ===== RPA process starts =====")

    timing = {}

    try: 
        timing = phase1_sharepoint_graph_api()  # Phase 1

    except Exception as e:
        error_msg = str(e)
        logging.error(f"❌ Main Process Error: {error_msg}", exc_info=True)

    finally:
        logging.info("🏁 System is shutting down...")
        # ── สรุปเวลาท้ายสุด ──────────────────────────
        logging.info("=" * 50)
        if timing.get("delete_start"):
            log_timing("DELETE", timing["delete_start"], timing["delete_end"])
        if timing.get("insert_start"):
            log_timing("INSERT", timing["insert_start"], timing["insert_end"])
        if timing.get("run_start"):
            log_timing("TOTAL",  timing["run_start"],   time.time())
        logging.info("=" * 50)


# ==========================================
# Entry Point t
# ==========================================

if __name__ == '__main__':

    setup_logging()
    atexit.register(_suppress_threading_exit_error)
    main()
    
