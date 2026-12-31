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
import parallel
import pictures


# ------------------------------------------------------------------ tasks run in worker processes

def _analyse_task(job):
    p, max_px = job
    cancel = parallel.cancel_event()
    return engine.analyse(p, cancel) if p.lower().endswith(".pdf") else pictures.analyse_image(p, cancel, max_px)


def _shrink_task(job):
    path, opts = job
    return engine.process_file(path, opts, parallel.cancel_event())


def scan(root: str, recurse: bool, min_bytes: int, tasks: dict, exclude: list, q, cancel):
    """tasks = {'shrink', 'dupes', 'visual': bool, 'types': ('pdf', 'pictures', 'office'), 'workers': int}"""
    try:
        types = tuple(tasks.get("types") or ("pdf",))
        workers = int(tasks.get("workers") or 1)
        q.put(("progress", "Looking for files", 0, 0, ""))
        files, links = [], []
        for p in engine.find_files(root, recurse, min_bytes, cancel, exclude, types, links):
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
               {"pdf": n_pdf, "pictures": len(files) - n_pdf - n_off, "office": n_off, "links": links[:200],
                "n_links": len(links)}))

        if tasks.get("shrink"):
            todo = [p for p in files if p.lower().endswith(".pdf") or pictures.can_shrink(p)]
            max_px = int(tasks.get("max_px") or 0)
            jobs = [(p, max_px) for p in todo]
            done = [0]
            q.put(("progress", "Checking what can be shrunk", 0, len(todo), todo[0] if todo else ""))
            started = lambda j: q.put(("progress", "Checking what can be shrunk", done[0], len(todo), j[0]))
            for i, ((p, _), a) in enumerate(parallel.run(_analyse_task, jobs, workers, cancel, started=started), 1):
                done[0] = i
                if isinstance(a, engine.Cancelled) or cancel.is_set():
                    raise engine.Cancelled()
                if isinstance(a, Exception):
                    a = engine.Analysis(path=p, kind=pictures.kind_of(p) or "pdf",
                                        error=f"{type(a).__name__}: {a}"[:200], potential="-",
                                        suggestion="Skip (could not be read)")
                    try:
                        a.size = os.path.getsize(p)
                    except OSError:
                        pass
                q.put(("progress", "Checking what can be shrunk", i, len(todo), p))
                q.put(("analysed", a, i))
            if cancel.is_set():
                raise engine.Cancelled()

        if tasks.get("dupes"):
            def prog(label, i, n, path):
                q.put(("progress", label, i, n, path))
            fps = dupes.fingerprint_all(files, tasks.get("visual", True), cancel, prog, workers=workers)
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


def project_sync(dest: str, preview: bool, allow_mass_remove: bool, q, cancel):
    """One sync of a project (see project.py), reporting progress like a scan."""
    import project
    s = None
    try:
        pj = project.Project.load(dest)

        def prog(label, i, n, path):
            q.put(("progress", label, i, n, path))
        s = project.sync(pj, preview, cancel, prog, allow_mass_remove)
    except Exception as e:  # noqa: BLE001
        q.put(("error", f"{type(e).__name__}: {e}"))
    finally:
        q.put(("projectdone", s))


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
        workers = int(plan.get("workers") or 1)
        iids = {p: iid for iid, p in shrink}
        label = "Shrinking" if not opts.dry_run else "Measuring savings"
        if shrink:
            q.put(("progress", label, 0, len(shrink), shrink[0][1]))
        jobs = [(p, opts) for _, p in shrink]
        done = [0]
        started = lambda j: q.put(("progress", label, done[0], len(shrink), j[0]))
        for n, ((path, _), r) in enumerate(parallel.run(_shrink_task, jobs, workers, cancel, started=started), 1):
            done[0] = n
            if isinstance(r, Exception):
                r = engine.Result(path=path, status="Error", detail=f"{type(r).__name__}: {r}"[:300],
                                  original=os.path.getsize(path) if os.path.exists(path) else 0)
            q.put(("progress", label, n, len(shrink), path))
            q.put(("result", iids[path], r, n))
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


def sharepoint_check(root: str, opts: dict, q, cancel):
    """OneDrive / SharePoint readiness check (read only). Sends ('spdone', Result or None)."""
    import time
    import spcheck
    res = None
    try:
        q.put(("progress", "Checking names and paths", 0, 0, ""))
        res = spcheck.check(root, spcheck.Options(**opts), cancel,
                            lambda label, i, n, p: q.put(("progress", label, i, n, p)))
        try:
            res.report = os.path.join(engine.reports_dir(),
                                      f"share_space_saver_{time.strftime('%Y%m%d_%H%M%S')}_sharepoint_check.csv")
            spcheck.write_report(res.report, res)
        except OSError as e:
            res.report = ""
            q.put(("error", f"Couldn't save the report: {e}"))
    except Exception as e:  # noqa: BLE001
        q.put(("error", f"Check failed: {type(e).__name__}: {e}"))
        res = None
    finally:
        q.put(("spdone", res))


def sharepoint_fix(fixes: list, root: str, quarantine: str, q, cancel):
    """Apply OneDrive / SharePoint fixes. Sends ('spfixdone', results, manifest)."""
    import spfix
    results, manifest = [], ""
    try:
        results, manifest = spfix.apply(fixes, root, quarantine, False, cancel,
                                        lambda label, i, n, p: q.put(("progress", label, i, n, p)))
    except Exception as e:  # noqa: BLE001
        q.put(("error", f"Fixes failed: {type(e).__name__}: {e}"))
    finally:
        q.put(("spfixdone", results, manifest))


def sharepoint_undo(manifest: str, q, cancel):
    import spfix
    try:
        done, skipped, msgs = spfix.undo(manifest, lambda label, i, n, p: q.put(("progress", label, i, n, p)))
        q.put(("restored", done, skipped, msgs))
    except Exception as e:  # noqa: BLE001
        q.put(("error", f"Undo failed: {type(e).__name__}: {e}"))
    finally:
        q.put(("restoredone",))
