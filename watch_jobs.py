"""
watch_jobs.py
=============
File-system watcher for the playground folder.

Behaviour
---------
• Watches the folder this script lives in for any new or modified *.xlsx file.
• When one is detected it automatically runs job_matcher.py with:
    --resume  sample_resume.pdf   (or the --resume CLI arg you pass)
    --jobs    <detected xlsx>
    --output  job_match_report_<timestamp>.html
• Requires: watchdog   pip install watchdog

Usage:
    python watch_jobs.py
    python watch_jobs.py --resume my_resume.pdf --folder /some/other/folder
"""

import argparse
import subprocess
import sys
import time
from pathlib import Path

try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler, FileCreatedEvent, FileModifiedEvent
except ImportError:
    sys.exit(
        "[ERROR] watchdog is not installed.\n"
        "Install it:  pip install watchdog\n"
        "Then re-run this script."
    )


class XlsxHandler(FileSystemEventHandler):
    """Trigger the matcher whenever an .xlsx file is created or modified."""

    def __init__(self, resume_path: str, script_dir: Path) -> None:
        super().__init__()
        self.resume_path = resume_path
        self.script_dir  = script_dir
        # Track recently processed files to avoid duplicate triggers
        self._recent: dict[str, float] = {}

    def _should_process(self, path: str) -> bool:
        """Debounce: ignore the same file if seen within the last 3 seconds."""
        now = time.time()
        last = self._recent.get(path, 0)
        if now - last < 3.0:
            return False
        self._recent[path] = now
        return True

    def _handle(self, event_path: str) -> None:
        p = Path(event_path)
        # Ignore temp / lock files that Excel creates (e.g. ~$jobs.xlsx)
        if p.name.startswith("~$"):
            return
        if p.suffix.lower() != ".xlsx":
            return
        if not self._should_process(event_path):
            return

        timestamp = time.strftime("%Y%m%d_%H%M%S")
        output_name = f"job_match_report_{timestamp}.html"
        output_path = self.script_dir / output_name

        print(f"\n[watch] Detected: {p.name}")
        print(f"[watch] Running matcher → {output_name}")

        cmd = [
            sys.executable,
            str(self.script_dir / "job_matcher.py"),
            "--resume", self.resume_path,
            "--jobs",   str(p),
            "--output", str(output_path),
        ]
        try:
            subprocess.run(cmd, check=True)
            print(f"[watch] Done. Report saved: {output_path}")
        except subprocess.CalledProcessError as exc:
            print(f"[watch] Matcher failed (exit {exc.returncode}). "
                  "Check the output above for details.")

    def on_created(self, event: FileCreatedEvent) -> None:  # type: ignore[override]
        if not event.is_directory:
            self._handle(event.src_path)

    def on_modified(self, event: FileModifiedEvent) -> None:  # type: ignore[override]
        if not event.is_directory:
            self._handle(event.src_path)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Watch for new/modified .xlsx job sheets and auto-generate match reports"
    )
    parser.add_argument(
        "--resume", default="sample_resume.pdf",
        help="Resume PDF to use for matching (default: sample_resume.pdf)",
    )
    parser.add_argument(
        "--folder", default=".",
        help="Folder to watch (default: current directory)",
    )
    args = parser.parse_args()

    script_dir  = Path(__file__).parent.resolve()
    watch_folder = Path(args.folder).resolve()
    resume_path  = str((script_dir / args.resume).resolve())

    if not Path(resume_path).exists():
        sys.exit(f"[ERROR] Resume not found: {resume_path}")

    print(f"[watch] Watching : {watch_folder}")
    print(f"[watch] Resume   : {resume_path}")
    print("[watch] Drop any *.xlsx file into the folder to trigger a match report.")
    print("[watch] Press Ctrl+C to stop.\n")

    handler  = XlsxHandler(resume_path=resume_path, script_dir=script_dir)
    observer = Observer()
    observer.schedule(handler, str(watch_folder), recursive=False)
    observer.start()

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\n[watch] Stopping…")
        observer.stop()
    observer.join()
    print("[watch] Stopped.")


if __name__ == "__main__":
    main()
