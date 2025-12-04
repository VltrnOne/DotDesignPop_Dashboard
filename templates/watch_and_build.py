"""
Watch and Build - Live Dashboard Development
=============================================
Watches JSON dashboard files and auto-rebuilds PBIP on save.

Usage:
    python watch_and_build.py dashboard.json --output ./output

When you save the JSON in Cursor/VS Code:
1. Script detects the change
2. Rebuilds the PBIP automatically
3. Power BI Desktop reloads if the file is open

Press Ctrl+C to stop watching.
"""

import argparse
import os
import sys
import time
import subprocess
from pathlib import Path
from datetime import datetime

# Add templates directory to path
sys.path.insert(0, str(Path(__file__).parent))

from json_to_pbip import DashboardBuilder


class FileWatcher:
    """Watches a file for changes and triggers rebuilds"""

    def __init__(
        self,
        json_path: str,
        output_dir: str,
        data_source: str = None,
        open_pbi: bool = False
    ):
        self.json_path = Path(json_path)
        self.output_dir = Path(output_dir)
        self.data_source = data_source
        self.open_pbi = open_pbi
        self.last_modified = 0
        self.pbip_path = None

    def get_modified_time(self) -> float:
        """Get file modification timestamp"""
        try:
            return os.path.getmtime(self.json_path)
        except OSError:
            return 0

    def build(self) -> bool:
        """Build the PBIP from JSON"""
        try:
            print(f"\n{'='*60}")
            print(f"[{datetime.now().strftime('%H:%M:%S')}] Building dashboard...")
            print(f"{'='*60}")

            builder = DashboardBuilder(str(self.json_path))
            self.pbip_path = builder.build(str(self.output_dir), self.data_source)

            print(f"\n[SUCCESS] PBIP updated at: {self.pbip_path}")
            print(f"[INFO] Power BI Desktop will auto-reload if file is open")

            return True

        except Exception as e:
            print(f"\n[ERROR] Build failed: {e}")
            import traceback
            traceback.print_exc()
            return False

    def open_in_powerbi(self):
        """Open the PBIP in Power BI Desktop"""
        if not self.pbip_path:
            return

        # Find the .pbip file
        pbip_files = list(self.pbip_path.glob("*.pbip"))
        if not pbip_files:
            print("[WARN] No .pbip file found to open")
            return

        pbip_file = pbip_files[0]

        # Try to find Power BI Desktop
        pbi_paths = [
            r"C:\Program Files\Microsoft Power BI Desktop\bin\PBIDesktop.exe",
            r"C:\Program Files (x86)\Microsoft Power BI Desktop\bin\PBIDesktop.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\WindowsApps\PBIDesktop.exe")
        ]

        pbi_exe = None
        for path in pbi_paths:
            if os.path.exists(path):
                pbi_exe = path
                break

        if pbi_exe:
            print(f"[INFO] Opening in Power BI Desktop: {pbip_file}")
            subprocess.Popen([pbi_exe, str(pbip_file)], shell=True)
        else:
            # Try using the default file association
            print(f"[INFO] Opening with default application: {pbip_file}")
            os.startfile(str(pbip_file))

    def watch(self):
        """Watch the file and rebuild on changes"""
        print(f"\n{'='*60}")
        print(f"  DASHBOARD WATCH MODE")
        print(f"{'='*60}")
        print(f"\n  Watching: {self.json_path}")
        print(f"  Output:   {self.output_dir}")
        if self.data_source:
            print(f"  Data:     {self.data_source}")
        print(f"\n  Edit the JSON in Cursor/VS Code")
        print(f"  PBIP will auto-rebuild on save")
        print(f"\n  Press Ctrl+C to stop")
        print(f"{'='*60}\n")

        # Initial build
        if self.build():
            if self.open_pbi:
                self.open_in_powerbi()
            self.last_modified = self.get_modified_time()

        # Watch loop
        try:
            while True:
                current_modified = self.get_modified_time()

                if current_modified > self.last_modified:
                    self.last_modified = current_modified
                    time.sleep(0.5)  # Small delay to ensure file is fully written
                    self.build()

                time.sleep(1)  # Check every second

        except KeyboardInterrupt:
            print("\n\n[INFO] Stopping watch mode...")
            print(f"[INFO] Final PBIP location: {self.pbip_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Watch JSON and auto-rebuild PBIP on save"
    )
    parser.add_argument("json_file", help="Path to dashboard JSON file")
    parser.add_argument("--output", "-o", default=".", help="Output directory")
    parser.add_argument("--data", "-d", help="Data source file (Excel/CSV)")
    parser.add_argument("--open", action="store_true", help="Open in Power BI on first build")

    args = parser.parse_args()

    watcher = FileWatcher(
        json_path=args.json_file,
        output_dir=args.output,
        data_source=args.data,
        open_pbi=args.open
    )

    watcher.watch()


if __name__ == "__main__":
    main()
