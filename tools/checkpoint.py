"""
tools/checkpoint.py
────────────────────
Persistent checkpoint — stores raw extraction results so that if the
process is interrupted mid-run, already-extracted years are not lost.

Each year's data is written to output/checkpoints/<company>/<year>.json
immediately after successful extraction.
"""

import json
import os
import re
from pathlib import Path
from datetime import datetime


class Checkpoint:
    def __init__(self, company_name: str, base_dir: str = "output/checkpoints"):
        safe = re.sub(r"[^a-zA-Z0-9_]", "_", company_name)
        self.dir = Path(base_dir) / safe
        self.dir.mkdir(parents=True, exist_ok=True)
        self._log(f"Checkpoint directory: {self.dir}")

    def _year_path(self, year: str) -> Path:
        return self.dir / f"{year}.json"

    def _log(self, msg: str):
        print(f"  [checkpoint] {msg}")

    def completed_years(self) -> list[str]:
        return sorted(
            p.stem for p in self.dir.glob("*.json")
            if not p.stem.startswith("_")
        )

    def pending_years(self, all_years: list[str]) -> list[str]:
        done = set(self.completed_years())
        return [y for y in all_years if y not in done]

    def all_raw_data(self) -> dict[str, dict]:
        data = {}
        for year in self.completed_years():
            path = self._year_path(year)
            try:
                with open(path) as f:
                    data[year] = json.load(f)
                self._log(f"Loaded cached {year} from checkpoint")
            except Exception as e:
                self._log(f"Warning: could not load {year}: {e}")
        return data

    def mark_done(self, year: str, data: dict):
        path = self._year_path(year)
        # Add metadata
        data["_checkpoint_ts"] = datetime.utcnow().isoformat()
        with open(path, "w") as f:
            json.dump(data, f, indent=2, default=str)
        self._log(f"Saved {year} → {path}")

    def mark_failed(self, year: str, error: str):
        path = self.dir / f"_FAILED_{year}.txt"
        with open(path, "w") as f:
            f.write(f"Error at {datetime.utcnow().isoformat()}:\n{error}\n")
        self._log(f"Logged failure for {year}")

    def clear(self, year: str = None):
        """Clear checkpoint for one year or all years."""
        if year:
            p = self._year_path(year)
            if p.exists():
                p.unlink()
                self._log(f"Cleared {year}")
        else:
            for p in self.dir.glob("*.json"):
                p.unlink()
            self._log("Cleared all checkpoints")
