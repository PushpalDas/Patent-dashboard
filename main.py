"""
FastAPI backend for the Patent Portfolio Excel sync service.

Runs a background loop that polls OneDrive source files for changes
and regenerates the consolidated dashboard automatically.

Usage:
    python main.py                     # recommended (auto-finds free port)
    uvicorn main:app --port 8001       # manual
"""

import asyncio
import logging
import os
import socket
import sys
from contextlib import asynccontextmanager
from datetime import datetime, timezone

from fastapi import FastAPI, HTTPException
from fastapi.responses import JSONResponse

from sync_engine import (
    load_env_config,
    load_config,
    generate_consolidated_onedrive,
    generate_consolidated_local,
    reverse_sync_onedrive,
)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(name)s - %(message)s',
    datefmt='%H:%M:%S',
)
logger = logging.getLogger('main')

sync_state = {
    'mode': None,
    'status': 'starting',
    'last_sync_time': None,
    'last_sync_ok': None,
    'total_syncs': 0,
    'total_patents': 0,
    'sources': [],
    'poll_interval': None,
    'error': None,
}

_sync_lock = asyncio.Lock()


async def _run_onedrive_sync(env_config, client):
    """Run one forward sync cycle. Returns (ok, snapshot)."""
    return await asyncio.to_thread(
        generate_consolidated_onedrive, env_config, client
    )


async def _run_reverse_sync(env_config, client, snapshot):
    """Run reverse sync (output -> sources). Returns number of changes."""
    return await asyncio.to_thread(
        reverse_sync_onedrive, env_config, client, snapshot
    )


async def _run_local_sync(config):
    """Run one local sync cycle in a thread (blocking IO)."""
    return await asyncio.to_thread(
        generate_consolidated_local, config
    )


async def _check_onedrive_changes(env_config, client, last_modified):
    """Check if any source file has changed on OneDrive. Returns (changed, updated_timestamps)."""
    changed = False
    new_timestamps = dict(last_modified)

    for source in env_config['sources']:
        link = source['link']
        label = source['label']
        try:
            mod_time = await asyncio.to_thread(client.get_last_modified, link)
            prev = last_modified.get(label)
            if prev is None:
                new_timestamps[label] = mod_time
            elif mod_time != prev:
                logger.info(f"Change detected in {label}: {prev} -> {mod_time}")
                new_timestamps[label] = mod_time
                changed = True
        except Exception as e:
            logger.error(f"Failed to check {label}: {e}")

    return changed, new_timestamps


async def _do_forward_sync(env_config, client, local_config):
    """Execute a forward sync and update state. Returns (ok, snapshot)."""
    async with _sync_lock:
        sync_state['status'] = 'syncing'
        try:
            snapshot = None
            if env_config and client:
                ok, snapshot = await _run_onedrive_sync(env_config, client)
            elif local_config:
                ok = await _run_local_sync(local_config)
            else:
                raise RuntimeError("No configuration available")

            now = datetime.now(timezone.utc).isoformat()
            sync_state['last_sync_time'] = now
            sync_state['last_sync_ok'] = ok
            sync_state['total_syncs'] += 1
            sync_state['status'] = 'idle'
            sync_state['error'] = None
            return ok, snapshot

        except Exception as e:
            logger.exception("Sync failed")
            sync_state['status'] = 'error'
            sync_state['error'] = str(e)
            sync_state['last_sync_ok'] = False
            return False, None


async def _check_output_changed(env_config, client, last_output_ts):
    """Check if the output file was modified since *last_output_ts*."""
    try:
        ts = await asyncio.to_thread(
            client.get_last_modified, env_config['output_link']
        )
        if last_output_ts is None:
            return False, ts
        if ts != last_output_ts:
            return True, ts
        return False, ts
    except Exception as e:
        logger.error(f"Failed to check output file: {e}")
        return False, last_output_ts


async def _background_sync_loop(env_config, client, local_config):
    """Background loop: reverse sync (output->sources), then forward sync."""
    poll_interval = sync_state['poll_interval']
    last_modified = {}
    last_output_ts = None
    last_synced_snapshot = None
    initial_sync_done = False

    # Initial forward sync with retry
    for attempt in range(3):
        logger.info(f"Running initial sync (attempt {attempt + 1})...")
        ok, snapshot = await _do_forward_sync(env_config, client, local_config)
        if ok:
            initial_sync_done = True
            if snapshot:
                last_synced_snapshot = snapshot
            break
        logger.warning("Initial sync failed, retrying in 5s...")
        await asyncio.sleep(5)

    # Get baseline timestamps (sources + output)
    if env_config:
        try:
            _, last_modified = await _check_onedrive_changes(env_config, client, {})
            _, last_output_ts = await _check_output_changed(
                env_config, client, None
            )
        except Exception:
            logger.exception("Failed to get baseline timestamps")

    poll_count = 0
    logger.info(f"Background sync loop running -- polling every {poll_interval}s")
    logger.info("Watching for changes (two-way sync enabled)...\n")

    while True:
        try:
            await asyncio.sleep(poll_interval)
        except asyncio.CancelledError:
            logger.info("Background sync loop cancelled")
            break

        poll_count += 1
        try:
            need_forward = False
            reverse_happened = False

            if env_config and client:
                # Step 1: check if output was edited (reverse sync)
                output_changed, last_output_ts = await _check_output_changed(
                    env_config, client, last_output_ts
                )
                if output_changed and last_synced_snapshot:
                    logger.info(f"Poll #{poll_count}: output file changed -- running reverse sync...")
                    n = await _run_reverse_sync(
                        env_config, client, last_synced_snapshot
                    )
                    if n > 0:
                        reverse_happened = True
                        # Refresh source timestamps so the edits we just pushed
                        # don't re-trigger a forward sync on this cycle
                        _, last_modified = await _check_onedrive_changes(
                            env_config, client, {}
                        )

                # Step 2: check if sources changed (forward sync)
                src_changed, last_modified = await _check_onedrive_changes(
                    env_config, client, last_modified
                )
                if src_changed:
                    logger.info("Changes detected in source files!")
                    need_forward = True
                elif reverse_happened:
                    need_forward = True
                elif not initial_sync_done:
                    need_forward = True
                else:
                    if not output_changed:
                        logger.info(f"Poll #{poll_count}: no changes detected.")
            elif local_config:
                need_forward = True

            if need_forward:
                logger.info(f"Poll #{poll_count}: forward syncing...")
                ok, snapshot = await _do_forward_sync(
                    env_config, client, local_config
                )
                if ok:
                    initial_sync_done = True
                    if snapshot:
                        last_synced_snapshot = snapshot
                    # Refresh output timestamp after our own write
                    if env_config and client:
                        _, last_output_ts = await _check_output_changed(
                            env_config, client, None
                        )
                    logger.info("Sync complete.")
                else:
                    logger.warning("Sync finished with issues.")
        except Exception:
            logger.exception("Error in sync loop, will retry next interval")


@asynccontextmanager
async def lifespan(app: FastAPI):
    """Startup: load config, start background loop. Shutdown: cancel it."""
    env_config = load_env_config()
    client = None
    local_config = None

    if env_config:
        from onedrive_client import OneDriveClient
        client = OneDriveClient(**env_config['azure'])
        sync_state['mode'] = 'onedrive'
        sync_state['sources'] = [s['label'] for s in env_config['sources']]
        sync_state['poll_interval'] = env_config.get('poll_interval', 30)
        logger.info(
            f"OneDrive mode: {len(env_config['sources'])} sources, "
            f"polling every {sync_state['poll_interval']}s"
        )
    else:
        try:
            local_config = load_config()
            sync_state['mode'] = 'local'
            sync_state['sources'] = [s['label'] for s in local_config['sources']]
            sync_state['poll_interval'] = 30
            logger.info(f"Local mode: {len(local_config['sources'])} sources")
        except FileNotFoundError:
            logger.error("No .env or config.json found. Cannot start.")
            sync_state['mode'] = 'unconfigured'
            sync_state['status'] = 'error'
            sync_state['error'] = 'No configuration found'
            yield
            return

    sync_state['status'] = 'idle'
    task = asyncio.create_task(
        _background_sync_loop(env_config, client, local_config)
    )

    yield

    task.cancel()
    try:
        await task
    except asyncio.CancelledError:
        pass
    logger.info("Sync service shut down.")


app = FastAPI(
    title="Patent Portfolio Sync Service",
    version="1.0.0",
    lifespan=lifespan,
)


@app.get('/health')
async def health():
    """Service health and sync status."""
    return {
        'service': 'patent-sync',
        'mode': sync_state['mode'],
        'status': sync_state['status'],
        'last_sync_time': sync_state['last_sync_time'],
        'last_sync_ok': sync_state['last_sync_ok'],
        'total_syncs': sync_state['total_syncs'],
        'sources': sync_state['sources'],
        'poll_interval_seconds': sync_state['poll_interval'],
        'error': sync_state['error'],
    }


@app.post('/sync')
async def trigger_sync():
    """Manually trigger a sync cycle."""
    if sync_state['mode'] == 'unconfigured':
        raise HTTPException(status_code=503, detail="Service is not configured")

    if sync_state['status'] == 'syncing':
        return JSONResponse(
            status_code=409,
            content={'detail': 'Sync already in progress'},
        )

    env_config = load_env_config()
    client = None
    local_config = None

    if env_config:
        from onedrive_client import OneDriveClient
        client = OneDriveClient(**env_config['azure'])
    else:
        local_config = load_config()

    ok, _snapshot = await _do_forward_sync(env_config, client, local_config)
    return {
        'success': ok,
        'sync_time': sync_state['last_sync_time'],
        'total_syncs': sync_state['total_syncs'],
    }


def _is_port_free(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind(('127.0.0.1', port))
            return True
        except OSError:
            return False


def _find_free_port(preferred: int) -> int:
    if _is_port_free(preferred):
        return preferred
    for p in range(preferred + 1, preferred + 20):
        if _is_port_free(p):
            return p
    raise RuntimeError(f"No free port found near {preferred}")



if __name__ == '__main__':
    from dotenv import load_dotenv
    load_dotenv()

    port = int(os.getenv('PORT', '8000'))
    host = os.getenv('HOST', '0.0.0.0')

    if host == '127.0.0.1':
        preferred = port
        port = _find_free_port(preferred)
        if port != preferred:
            print(
                f"Port {preferred} is in use, using {port} instead.",
                file=sys.stderr,
            )

    import uvicorn
    print(f"\n  Starting Patent Sync Service on http://{host}:{port}\n")
    uvicorn.run(app, host=host, port=port, log_level='info')

