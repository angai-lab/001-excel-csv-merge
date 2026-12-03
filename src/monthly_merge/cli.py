"""コマンドライン入口。終了コード: 0=すべて採用 / 1=除外あり(結果は出力済み) / 2=実行できず。"""

from __future__ import annotations

import argparse
import sys
import time
from datetime import datetime
from pathlib import Path

from . import __version__
from .config import ConfigError, load_config
from .pipeline import FatalError, run, verify_unchanged
from .writers import write_outputs


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="monthly_merge",
        description="複数のExcel/CSVを1つにそろえて月次集計します。原本は変更しません。",
    )
    parser.add_argument("--config", default="config.toml", help="設定ファイル(既定: config.toml)")
    parser.add_argument("--month", help="対象年月(例: 2026-11)。設定ファイルより優先します")
    parser.add_argument("--dry-run", action="store_true", help="読み込みと検証だけ行い、ファイルを書き出しません")
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)

    started, t0 = datetime.now(), time.perf_counter()
    try:
        cfg = load_config(Path(args.config), args.month)
        result, hashes = run(cfg)
        seconds = time.perf_counter() - t0
        if args.dry_run:
            verify_unchanged(hashes)
            out = None
        else:
            out = write_outputs(result, started, seconds, before_commit=lambda: verify_unchanged(hashes))
    except (ConfigError, FatalError) as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 2

    rows_rejected = sum(1 for r in result.rejects if r.row is not None)
    files_rejected = sum(1 for f in result.files if f.status == "除外")
    print(f"対象年月 {cfg.month}: {len(result.files)}ファイルを確認しました。")
    print(f"  採用 {len(result.records)}行 / 除外 {rows_rejected}行 / 読めなかったファイル {files_rejected}件")
    for reason, n in result.reason_counts().items():
        print(f"    {reason}: {n}件")
    if out is None:
        print("(--dry-run のため、ファイルは書き出していません)")
    else:
        print(f"出力先: {out}")
        if result.has_problems:
            print("除外した行とその理由は rejected.csv にあります。原本を直してから、もう一度実行してください。")
    return 1 if result.has_problems else 0
