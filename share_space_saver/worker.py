"""Background worker processes for the GUI.

The PDF library (qpdf via pikepdf) holds Python's global interpreter lock while it
parses and writes files, so doing that work on a thread freezes the window. The
GUI therefore runs scans and runs in a separate process and talks to it through a
multiprocessing queue; the window and the animation stay fully responsive.

Order of operations for a run: duplicates are removed first, then the remaining
files are shrunk (no time is spent optimising a file that is about to be removed).
"""
from __future__ import annotations

import os

import dupes
import engine
import office
import pictures


def scan(root: str, recurse: bool, min_bytes: int, tasks: dict, exclude: list, q, cancel):
    """tasks = {'shrink': bool, 'dupes': bool, 'visual': bool, 'types': ('pdf', 'pictures')}"""
    try:
        types = tuple(tasks.get("types") or ("pdf",))
        q.put(("progress", "Looking for files", 0, 0, ""))
        files = []
        for p in engine.find_files(root, recurse, min_bytes, cancel, exclude, types):
            files.append(p)
            if len(files) % 200 == 0:
                q.put(("progress", f"Looking for files ({len(files)} so far)", 0, 0, ""))

        def size(p):
            try:
                return os.path.getsize(p)
            except OSError:
                return 0
        files.sort(key=size, reverse=True)
        n_pdf = sum(1 for p in files if p.lower().endswith(".pdf"))
        n_off = sum(1 for p in files if office.kind_of(p))
        q.put(("found", len(files), sum(map(size, files)),
               {"pdf": n_pdf, "pictures": len(files) - n_pdf - n_off, "office": n_off}))

        if tasks.get("shrink"):
            todo = [p for p in files if p.lower().endswith(".pdf") or pictures.can_shrink(p)]
            for i, p in enumerate(todo, 1):
                if cancel.is_set():
                    raise engine.Cancelled()
                q.put(("progress", "Checking what can be shrunk", i, len(todo), p))
                a = (engine.analyse(p, cancel) if p.lower().endswith(".pdf")
                     else pictures.analyse_image(p, cancel, int(tasks.get("max_px") or 0)))
                q.put(("analysed", a, i))

        if tasks.get("dupes"):
            def prog(label, i, n, path):
                q.put(("progress", label, i, n, path))
            fps = dupes.fingerprint_all(files, tasks.get("visual", True), cancel, prog)
            q.put(("progress", "Grouping duplicates", 0, 0, ""))
            groups = dupes.find_groups(fps, tasks.get("visual", True), cancel, prog)
            q.put(("progress", "Checking folder permissions", 0, 0, ""))
            dupes.annotate_permissions(groups)
            q.put(("dupgroups", groups))
    except engine.Cancelled:
        q.put(("cancelled",))
    except Exception as e:  # noqa: BLE001
        q.put(("error", f"Scan failed: {type(e).__name__}: {e}"))
    finally:
        q.put(("scandone",))


def run(plan: dict, q, cancel):
    """plan keys: dup_jobs, dup_action, quarantine, scan_root, dry_run, shrink_jobs [(iid, path)], opts"""
    removed = set()
    try:
        jobs = plan.get("dup_jobs") or []
        if jobs:
            def prog(i, n, path):
                q.put(("progress", "Removing duplicates" if not plan["dry_run"] else "Checking duplicates",
                       i, n, path))
            results, manifest = dupes.remove_duplicates(
                jobs, plan["dup_action"], plan.get("quarantine", ""), plan.get("scan_root", ""),
                plan["dry_run"], cancel, prog)
            removed = {os.path.normcase(r.path) for r in results
                       if r.status in ("Quarantined", "Deleted", "Would remove")}
            q.put(("dupresults", results, manifest))

        shrink = [(iid, p) for iid, p in (plan.get("shrink_jobs") or []) if os.path.normcase(p) not in removed]
        opts = plan.get("opts")
        for n, (iid, path) in enumerate(shrink, 1):
            if cancel.is_set():
                break
            q.put(("progress", "Shrinking" if not opts.dry_run else "Measuring savings", n, len(shrink), path))
            r = engine.process_file(path, opts, cancel,
                                    lambda s, n=n, path=path: q.put(("step", path, n, len(shrink), s)))
            q.put(("result", iid, r, n))
    except Exception as e:  # noqa: BLE001
        q.put(("error", f"Run failed: {type(e).__name__}: {e}"))
    finally:
        q.put(("rundone",))


def restore(manifest: str, q, cancel):
    try:
        def prog(i, n, path):
            q.put(("progress", "Restoring from quarantine", i, n, path))
        restored, skipped, msgs = dupes.restore(manifest, prog)
        q.put(("restored", restored, skipped, msgs))
    except Exception as e:  # noqa: BLE001
        q.put(("error", f"Restore failed: {type(e).__name__}: {e}"))
    finally:
        q.put(("restoredone",))
