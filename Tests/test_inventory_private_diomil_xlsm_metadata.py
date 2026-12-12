from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Python"))
from tools.inventory_private_diomil_xlsm_metadata import inventory, shell_history_basename


def test_metadata_inventory_hashes_only_xlsm_and_deduplicates_roots(tmp_path):
    private = tmp_path / "private"
    previews = tmp_path / "previews"
    private.mkdir()
    previews.mkdir()
    source = private / "candidate.xlsm"
    source.write_bytes(b"synthetic-not-a-workbook")
    (private / "ignored.xlsx").write_bytes(b"not included")
    (previews / "other.XLSM").write_bytes(b"second synthetic file")
    rows = inventory([("PRIVATE", private), ("PREVIEWS", previews), ("DUP", private)])
    assert len(rows) == 2
    assert {row["name"] for row in rows} == {"candidate.xlsm", "other.XLSM"}
    assert all(len(str(row["sha256"])) == 64 for row in rows)
    assert all(row["size"] > 0 for row in rows)


def test_shell_history_returns_only_basename(tmp_path):
    history = tmp_path / "history.txt"
    history.write_text(
        'python prepare_real_data_practice_demo.py --shell "C:\\private\\approved\\MASTER.xlsm" --build\n',
        encoding="utf-8",
    )
    assert shell_history_basename(history) == "MASTER.xlsm"
    history.write_text("tool --shell C:/private/approved/MASTER2.xlsm --build\\n", encoding="utf-8")
    assert shell_history_basename(history) == "MASTER2.xlsm"
    assert shell_history_basename(tmp_path / "missing.txt") is None
