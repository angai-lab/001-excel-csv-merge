import csv
import hashlib
import shutil
from pathlib import Path

import pytest

SAMPLE = Path(__file__).resolve().parent.parent / "sample-data"
HEADER = ["日付", "店舗", "伝票番号", "商品区分", "金額", "備考"]


class Workspace:
    """テストごとの作業場。サンプルの設定をコピーし、入力は各テストが置く。"""

    def __init__(self, root: Path):
        self.root = root
        self.input = root / "input"
        self.input.mkdir()
        self.config = root / "config.toml"
        shutil.copy(SAMPLE / "config.toml", self.config)

    def csv(self, name, rows, header=HEADER, encoding="utf-8-sig"):
        path = self.input / name
        with path.open("w", encoding=encoding, newline="") as f:
            w = csv.writer(f)
            if header:
                w.writerow(header)
            w.writerows(rows)
        return path

    def edit_config(self, old, new):
        text = self.config.read_text(encoding="utf-8")
        assert old in text
        self.config.write_text(text.replace(old, new), encoding="utf-8")

    def run(self, *args):
        from monthly_merge.cli import main

        return main(["--config", str(self.config), *args])

    @property
    def out(self):
        return self.root / "out" / "2026-11"

    def read(self, name):
        with (self.out / name).open(encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))

    def input_hashes(self):
        return {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in sorted(self.input.iterdir())}


@pytest.fixture
def ws(tmp_path):
    return Workspace(tmp_path)


def row(day="2026-11-05", store="本店", slip="A-1", cat="筆記具", amount="1000", note=""):
    return [day, store, slip, cat, amount, note]
