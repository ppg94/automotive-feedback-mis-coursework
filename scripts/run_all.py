from __future__ import annotations

import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = [
    ROOT / "scripts" / "04_collect_public_reviews.py",
    ROOT / "scripts" / "01_build_coursework_dataset.py",
    ROOT / "scripts" / "02_offline_agent_extract.py",
    ROOT / "scripts" / "03_build_experiment_assets.py",
]


def main() -> None:
    for script in SCRIPTS:
        print(f"\n=== Running {script.relative_to(ROOT)} ===")
        subprocess.run([sys.executable, str(script)], cwd=ROOT, check=True)
    print("\nAll coursework experiment assets have been generated.")


if __name__ == "__main__":
    main()
