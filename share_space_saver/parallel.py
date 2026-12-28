"""Share Space Saver - run per-file work in several worker processes.

Almost all the work is one file at a time and independent: open a PDF, render a page, hash a
file. The PDF library holds Python's interpreter lock while it works, so threads can't run it
in parallel; separate processes can. Each worker process is a copy of this program.

run(fn, items) calls fn(item) in the workers and yields (item, result) as each one finishes
(not in order). Only a few tasks are handed out ahead of time, so a cancel or a time limit
stops promptly and a huge list doesn't have to be queued up front. If a worker process dies
(a crash inside a native library on a damaged file), the files it may have been working on
are reported as errors, a fresh pool is started and the rest carry on.

With workers=1 everything runs in this process, exactly as before.
"""
from __future__ import annotations

import multiprocessing
import os
from concurrent.futures import FIRST_COMPLETED, ProcessPoolExecutor, wait
from concurrent.futures.process import BrokenProcessPool

_cancel = None          # in a worker: the shared cancel event


def default_workers() -> int:
    """Leave one logical processor for everything else; more than 8 rarely helps on a network share."""
    return max(1, min((os.cpu_count() or 2) - 1, 8))


def max_workers() -> int:
    return max(1, os.cpu_count() or 1)


def cancel_event():
    """The cancel event inside a worker task (None when running in-process without one)."""
    return _cancel


def _init(cancel):
    global _cancel
    _cancel = cancel
    try:                                    # Ctrl+C is handled by the main process, which asks us to stop
        import signal
        signal.signal(signal.SIGINT, signal.SIG_IGN)
    except Exception:
        pass
    try:                                    # keep the window and the rest of the server responsive
        import ctypes
        ctypes.windll.kernel32.SetPriorityClass(ctypes.windll.kernel32.GetCurrentProcess(), 0x4000)
    except Exception:
        pass


class WorkerCrashed(Exception):
    pass


def run(fn, items, workers: int, cancel=None, ahead: int = 3, inline: bool = True, started=None):
    """Yield (item, result) for every item; result is the exception instance if fn raised.

    Ctrl+C sets `cancel` (the workers finish or abandon their file safely) and the results of
    files already in progress are still yielded. inline=False uses a worker process even for
    workers=1, so Ctrl+C can never land in the middle of a file. started(item) is called as each
    item is handed to a worker, so the window can show what is being worked on."""
    started = started or (lambda it: None)
    global _cancel
    workers = max(1, int(workers or 1))
    if workers == 1 and inline:
        _cancel = cancel
        for it in items:
            if cancel is not None and cancel.is_set():
                return
            started(it)
            try:
                yield it, fn(it)
            except Exception as e:  # noqa: BLE001
                yield it, e
        return

    ctx = multiprocessing.get_context("spawn")
    src = iter(items)
    suspects: list = []             # in flight when a worker crashed: retried one at a time
    pending: dict = {}              # future -> item
    exhausted = False

    def new_pool():
        return ProcessPoolExecutor(max_workers=workers, mp_context=ctx, initializer=_init, initargs=(cancel,))

    def stopping():
        return cancel is not None and cancel.is_set()

    pool = new_pool()
    try:
        while True:
            if suspects and not pending:
                # one file crashed a worker and took the others down with it: run each of them
                # alone, so only the file that really crashes it is reported
                it = suspects.pop(0)
                if stopping():
                    continue
                started(it)
                try:
                    res = pool.submit(fn, it).result()
                except BrokenProcessPool:
                    res = WorkerCrashed("the worker process stopped unexpectedly on this file")
                    pool.shutdown(wait=False, cancel_futures=True)
                    pool = new_pool()
                except KeyboardInterrupt:
                    if cancel is None:
                        raise
                    cancel.set()
                    continue
                except Exception as e:  # noqa: BLE001
                    res = e
                yield it, res
                continue
            while not suspects and not stopping() and not exhausted and len(pending) < workers * ahead:
                try:
                    it = next(src)
                except StopIteration:
                    exhausted = True
                    break
                pending[pool.submit(fn, it)] = it
                started(it)
            if not pending:
                if suspects:
                    continue
                return
            try:
                done, _ = wait(pending, timeout=0.5, return_when=FIRST_COMPLETED)
            except KeyboardInterrupt:
                if cancel is None:
                    raise
                cancel.set()                  # stop handing out files; collect what is in progress
                continue
            broken = False
            for fut in done:
                it = pending.pop(fut)
                try:
                    res = fut.result()
                except BrokenProcessPool:
                    broken = True
                    suspects.append(it)
                    continue
                except Exception as e:  # noqa: BLE001
                    res = e
                yield it, res
            if broken:
                suspects.extend(pending.values())
                pending.clear()
                pool.shutdown(wait=False, cancel_futures=True)
                pool = new_pool()
    finally:
        pool.shutdown(wait=True, cancel_futures=True)
