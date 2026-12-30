# monthly_merge — Claude Code への案内

複数の Excel/CSV を1つにそろえて月次集計するローカルツール。入口は `python -m monthly_merge`。

- 仕様の要点は README.md。実装は `src/monthly_merge/`、テストは `tests/`。
- 変更したら `.venv/bin/python -m pytest -q` を通す(`.venv` が無ければ `python3 -m venv .venv && .venv/bin/pip install ".[dev]"`)。受入条件 A1〜A11 に対応するテスト(対応表は docs/test-report.md。A10 は手動の確認)を壊さない。
- 守ること: 原本を変更しない / 推測で値を直さない / 金額を float で扱わない / 実行時に通信しない / ログに値を書かない。
- サンプルデータは架空のみ。`tools/make_samples.py` で作り直せる。実データをリポジトリに入れない。
- 利用者の設定づくりを手伝うときは `skill/monthly-data-integration/SKILL.md` に従う。
