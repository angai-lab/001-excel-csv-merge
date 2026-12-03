"""同梱サンプルを実行し、手計算の期待値(sample-data/expected)と突き合わせる。"""

import csv
import shutil

from conftest import SAMPLE
from openpyxl import load_workbook


def test_sample_matches_hand_calculated_summary(ws):
    for p in (SAMPLE / "input").iterdir():
        shutil.copy(p, ws.input / p.name)
    before = ws.input_hashes()

    assert ws.run() == 1  # 除外行があるので 1

    with (SAMPLE / "expected" / "summary.csv").open(encoding="utf-8", newline="") as f:
        expected = [[c if c else None for c in r] for r in csv.reader(f)]
    sheet = load_workbook(ws.out / "summary.xlsx")["集計"]
    actual = [[None if c is None else str(c) for c in r] for r in sheet.iter_rows(values_only=True)]
    assert actual == expected

    rejected = {(r["出所ファイル"], r["行番号"], r["理由の種類"]) for r in ws.read("rejected.csv")}
    assert rejected == {
        ("honten_2026-11.csv", "7", "必須欠落"),
        ("honten_2026-11.csv", "9", "対象年月外"),
        ("ekimae_2026-11.csv", "6", "重複"),
        ("ekimae_2026-11.csv", "7", "重複"),
        ("ekimae_2026-11.csv", "8", "日付不正"),
        ("ekimae_2026-11.csv", "9", "金額不正"),
    }
    assert len(ws.read("merged.csv")) == 17
    assert ws.input_hashes() == before
