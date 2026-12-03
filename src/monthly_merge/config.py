"""設定ファイル(TOML)の読み込みと検証。"""

from __future__ import annotations

import re
import tomllib
from dataclasses import dataclass
from pathlib import Path

COLUMN_TYPES = ("date", "amount", "integer", "text")
DUPLICATE_POLICIES = ("isolate", "first")
MONTH_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")


class ConfigError(Exception):
    """設定の誤り。メッセージはそのまま利用者に見せる。"""


@dataclass(frozen=True)
class Column:
    key: str
    label: str
    aliases: tuple[str, ...]
    type: str
    required: bool


@dataclass(frozen=True)
class Config:
    path: Path
    input_dir: Path
    output_dir: Path
    month: str
    date_column: str
    columns: tuple[Column, ...]
    duplicate_key: tuple[str, ...]
    duplicate_policy: str
    group_by: tuple[str, ...]
    amount_column: str
    encodings: tuple[str, ...]
    max_file_bytes: int
    max_rows: int
    sheet: str | None

    def column(self, key: str) -> Column:
        return next(c for c in self.columns if c.key == key)


def _table(data: dict, name: str) -> dict:
    value = data.get(name, {})
    if not isinstance(value, dict):
        raise ConfigError(f"設定の [{name}] は表(テーブル)として書いてください。")
    return value


def load_config(path: Path, month: str | None = None) -> Config:
    path = path.resolve()
    try:
        with path.open("rb") as f:
            data = tomllib.load(f)
    except FileNotFoundError:
        raise ConfigError(f"設定ファイルが見つかりません: {path}") from None
    except tomllib.TOMLDecodeError as e:
        raise ConfigError(f"設定ファイルの書き方に誤りがあります({path.name}): {e}") from None

    base = path.parent
    target = _table(data, "target")
    inp = _table(data, "input")
    out = _table(data, "output")
    dup = _table(data, "duplicates")
    summary = _table(data, "summary")

    month = month or target.get("month")
    if not isinstance(month, str) or not MONTH_RE.match(month):
        raise ConfigError(
            "対象年月を 2026-11 の形で指定してください"
            "(設定の [target] month か、実行時の --month)。"
        )

    raw_columns = data.get("columns")
    if not isinstance(raw_columns, list) or not raw_columns:
        raise ConfigError("設定に [[columns]] が1つもありません。取り込む列を定義してください。")
    columns: list[Column] = []
    for i, raw in enumerate(raw_columns, start=1):
        key, label = raw.get("key"), raw.get("label")
        ctype = raw.get("type", "text")
        if not key or not isinstance(key, str):
            raise ConfigError(f"{i}番目の [[columns]] に key がありません。")
        if not label or not isinstance(label, str):
            raise ConfigError(f"列 {key} に label(出力の見出し)がありません。")
        if ctype not in COLUMN_TYPES:
            raise ConfigError(
                f"列 {key} の type「{ctype}」は使えません。{' / '.join(COLUMN_TYPES)} のどれかにしてください。"
            )
        aliases = raw.get("aliases", [])
        if not isinstance(aliases, list) or not all(isinstance(a, str) for a in aliases):
            raise ConfigError(f"列 {key} の aliases は文字列のリストで書いてください。")
        columns.append(Column(key, label, tuple(aliases), ctype, bool(raw.get("required", False))))
    keys = [c.key for c in columns]
    if len(set(keys)) != len(keys):
        raise ConfigError("[[columns]] の key が重複しています。")

    def known(names, where: str) -> tuple[str, ...]:
        if not isinstance(names, list) or not all(isinstance(n, str) for n in names):
            raise ConfigError(f"{where} は列の key のリストで書いてください。")
        for n in names:
            if n not in keys:
                raise ConfigError(f"{where} の「{n}」は [[columns]] に定義されていません。")
        return tuple(names)

    date_column = target.get("date_column", "date")
    if date_column not in keys or next(c for c in columns if c.key == date_column).type != "date":
        raise ConfigError(
            f"[target] date_column「{date_column}」は type = \"date\" の列を指定してください。"
        )
    amount_column = summary.get("amount", "amount")
    if amount_column not in keys or next(c for c in columns if c.key == amount_column).type != "amount":
        raise ConfigError(
            f"[summary] amount「{amount_column}」は type = \"amount\" の列を指定してください。"
        )
    policy = dup.get("policy", "isolate")
    if policy not in DUPLICATE_POLICIES:
        raise ConfigError(f"[duplicates] policy は {' / '.join(DUPLICATE_POLICIES)} のどちらかです。")

    input_dir = (base / inp.get("dir", "input")).resolve()
    output_dir = (base / out.get("dir", "out")).resolve()
    if output_dir == input_dir or input_dir in output_dir.parents:
        raise ConfigError("出力先を入力フォルダの中に置くことはできません(原本を守るため)。")

    max_mb = inp.get("max_file_mb", 20)
    max_rows = inp.get("max_rows", 200_000)
    if not isinstance(max_mb, (int, float)) or max_mb <= 0 or not isinstance(max_rows, int) or max_rows <= 0:
        raise ConfigError("[input] max_file_mb と max_rows は正の数で指定してください。")
    encodings = inp.get("encodings", ["utf-8-sig", "cp932"])
    if not isinstance(encodings, list) or not encodings:
        raise ConfigError("[input] encodings は文字コード名のリストで書いてください。")

    return Config(
        path=path,
        input_dir=input_dir,
        output_dir=output_dir,
        month=month,
        date_column=date_column,
        columns=tuple(columns),
        duplicate_key=known(dup.get("key", []), "[duplicates] key"),
        duplicate_policy=policy,
        group_by=known(summary.get("group_by", []), "[summary] group_by"),
        amount_column=amount_column,
        encodings=tuple(encodings),
        max_file_bytes=int(max_mb * 1024 * 1024),
        max_rows=max_rows,
        sheet=inp.get("sheet"),
    )
