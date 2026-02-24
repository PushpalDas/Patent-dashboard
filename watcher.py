"""
File watcher that monitors source Excel files and triggers consolidation
whenever a change is detected.

Auto-detects mode:
  - If .env has Azure + OneDrive config -> polls OneDrive via Graph API
  - Otherwise -> watches local files via watchdog (using config.json)

Usage:
    python watcher.py                     # auto-detect mode
    python watcher.py --local             # force local mode
    python watcher.py --onedrive          # force OneDrive mode
"""

import sys
import os
import time
import logging
import threading
from pathlib import Path

logger = logging.getLogger('watcher')

DEBOUNCE_SECONDS = 2.0


# ══════════════════════════════════════════════════════════════════════════════
# Local filesystem watcher (watchdog)
# ══════════════════════════════════════════════════════════════════════════════

def _start_local_watcher(config):
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler
    from sync_engine import generate_consolidated_local

    class DebouncedHandler(FileSystemEventHandler):
        def __init__(self, cfg, watched_files):
            super().__init__()
            self.config = cfg
            self.watched_files = {Path(f).resolve() for f in watched_files}
            self._timer = None
            self._lock = threading.Lock()

        def _is_relevant(self, event):
            if event.is_directory:
                return False
            path = Path(event.src_path).resolve()
            if path.suffix.lower() not in ('.xlsx', '.xlsm'):
                return False
            if '~$' in path.name:
                return False
            return path in self.watched_files

        def on_modified(self, event):
            if self._is_relevant(event):
                logger.info(f"Change detected: {event.src_path}")
                self._schedule_sync()

        def on_created(self, event):
            if self._is_relevant(event):
                logger.info(f"File created: {event.src_path}")
                self._schedule_sync()

        def _schedule_sync(self):
            with self._lock:
                if self._timer is not None:
                    self._timer.cancel()
                self._timer = threading.Timer(DEBOUNCE_SECONDS, self._run_sync)
                self._timer.start()

        def _run_sync(self):
            try:
                logger.info("Running consolidation...")
                success = generate_consolidated_local(self.config)
                if success:
                    logger.info("Consolidation complete.")
                else:
                    logger.warning("Consolidation finished with warnings.")
            except Exception:
                logger.exception("Consolidation failed")

    source_paths = [s['path'] for s in config['sources']]
    for p in source_paths:
        if not os.path.exists(p):
            logger.error(f"Source file not found: {p}")
            sys.exit(1)

    dirs_to_watch = set()
    for p in source_paths:
        dirs_to_watch.add(str(Path(p).resolve().parent))

    handler = DebouncedHandler(config, source_paths)
    observer = Observer()

    for d in dirs_to_watch:
        observer.schedule(handler, d, recursive=False)
        logger.info(f"Watching directory: {d}")

    logger.info(f"Monitoring {len(source_paths)} local source files...")
    logger.info("Press Ctrl+C to stop.\n")

    logger.info("Running initial consolidation...")
    generate_consolidated_local(config)

    observer.start()
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        logger.info("\nStopping watcher...")
        observer.stop()
    observer.join()
    logger.info("Watcher stopped.")


# ══════════════════════════════════════════════════════════════════════════════
# OneDrive polling watcher
# ══════════════════════════════════════════════════════════════════════════════

def _start_onedrive_watcher(env_config):
    from onedrive_client import OneDriveClient
    from sync_engine import generate_consolidated_onedrive

    client = OneDriveClient(**env_config['azure'])
    poll_interval = env_config.get('poll_interval', 30)

    last_modified = {}

    def _check_for_changes():
        """Returns True if any source file has been modified since last check."""
        changed = False
        for source in env_config['sources']:
            link = source['link']
            label = source['label']
            try:
                mod_time = client.get_last_modified(link)
                prev = last_modified.get(label)
                if prev is None:
                    last_modified[label] = mod_time
                elif mod_time != prev:
                    logger.info(f"Change detected in {label}: {prev} -> {mod_time}")
                    last_modified[label] = mod_time
                    changed = True
            except Exception as e:
                logger.error(f"Failed to check {label}: {e}")
        return changed

    logger.info(f"OneDrive mode: polling every {poll_interval}s")
    logger.info(f"Monitoring {len(env_config['sources'])} source files...")
    logger.info("Press Ctrl+C to stop.\n")

    logger.info("Running initial consolidation...")
    try:
        generate_consolidated_onedrive(env_config, client)
        _check_for_changes()
    except Exception:
        logger.exception("Initial consolidation failed")

    try:
        while True:
            time.sleep(poll_interval)
            try:
                if _check_for_changes():
                    logger.info("Running consolidation...")
                    success = generate_consolidated_onedrive(env_config, client)
                    if success:
                        logger.info("Consolidation complete.")
                    else:
                        logger.warning("Consolidation finished with warnings.")
            except Exception:
                logger.exception("Poll cycle failed, will retry next interval")
    except KeyboardInterrupt:
        logger.info("\nStopping watcher...")
    logger.info("Watcher stopped.")


# ══════════════════════════════════════════════════════════════════════════════
# Entry point
# ══════════════════════════════════════════════════════════════════════════════

def main():
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
        datefmt='%H:%M:%S',
    )

    force_local = '--local' in sys.argv
    force_onedrive = '--onedrive' in sys.argv

    if not force_local:
        from sync_engine import load_env_config
        env_cfg = load_env_config()
    else:
        env_cfg = None

    if env_cfg and not force_local:
        logger.info("OneDrive configuration detected in .env")
        _start_onedrive_watcher(env_cfg)
    elif force_onedrive:
        logger.error(
            "OneDrive mode requested but .env is missing required variables.\n"
            "Required: AZURE_CLIENT_ID, AZURE_TENANT_ID, AZURE_CLIENT_SECRET,\n"
            "          EXCEL_SOURCE_1, EXCEL_LABEL_1, EXCEL_OUTPUT"
        )
        sys.exit(1)
    else:
        from sync_engine import load_config
        config_file = 'config.json'
        for arg in sys.argv[1:]:
            if not arg.startswith('--'):
                config_file = arg
                break
        logger.info(f"Using local mode with {config_file}")
        config = load_config(config_file)
        _start_local_watcher(config)


if __name__ == '__main__':
    main()
