"""取り込み → 正規化 → 検証 → 重複の隔離 → 集計。ファイルへの書き出しは writers が行う。"""

from __future__ import annotations

import hashlib
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from .config import Column, Config
from .normalize import PARSERS, header_key, is_blank
from .readers import FileRejected, read_table

SUPPORTED = (".csv", ".xlsx")


class FatalError(Exception):
    """処理全体を止める誤り。出力は確定させない。"""


@dataclass
class Record:
    file: str
    row: int
    values: dict


@dataclass
class Reject:
    file: str
    row: int | None
    category: str
    reason: str
    raw: dict = field(default_factory=dict)


@dataclass
class FileReport:
    name: str
    sha256: str
    size: int
    status: str = "取り込み"  # 取り込み / 除外
    reason: str = ""
    rows: int = 0
    accepted: int = 0


@dataclass
class Result:
    cfg: Config
    files: list[FileReport]
    ignored: list[str]
    records: list[Record]
    rejects: list[Reject]
    summary: list[tuple[tuple, int, Decimal]]
    total: tuple[int, Decimal]

    @property
    def has_problems(self) -> bool:
        return bool(self.rejects)

    def reason_counts(self) -> dict[str, int]:
        return dict(sorted(Counter(r.category for r in self.rejects).items()))


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def list_inputs(cfg: Config) -> tuple[list[Path], list[str]]:
    if not cfg.input_dir.is_dir():
        raise FatalError(f"入力フォルダが見つかりません: {cfg.input_dir}")
    targets, ignored = [], []
    for p in sorted(cfg.input_dir.iterdir(), key=lambda x: x.name):
        # ~$ は Excel が開いている間に作る一時ファイル
        if p.name.startswith((".", "~$")) or p.is_dir():
            continue
        if p.is_symlink() or p.suffix.lower() not in SUPPORTED:
            # リンクは入力フォルダの外を読む経路になるので辿らない
            ignored.append(p.name)
            continue
        targets.append(p)
    if not targets:
        raise FatalError(
            f"入力フォルダに .csv / .xlsx がありません: {cfg.input_dir}"
        )
    return targets, ignored


def _map_header(header: list, cfg: Config) -> dict[str, int]:
    seen = defaultdict(list)
    for i, h in enumerate(header):
        seen[header_key(h)].append(i)
    mapping: dict[str, int] = {}
    missing: list[str] = []
    for col in cfg.columns:
        hits = sorted({i for name in (col.label, *col.aliases) for i in seen.get(header_key(name), [])})
        if len(hits) > 1:
            names = "・".join(str(header[i]) for i in hits)
            raise FileRejected(
                f"「{col.label}」にあたる列が複数あります({names})。どれを使うか決められないため、片方を消すか設定の aliases を見直してください。"
            )
        if hits:
            mapping[col.key] = hits[0]
        elif col.required:
            missing.append(col.label)
    if missing:
        found = "・".join(str(h) for h in header if not is_blank(h)) or "(なし)"
        raise FileRejected(
            f"必須の列が見つかりません: {'・'.join(missing)}。このファイルの見出しは {found} です。"
            "設定の aliases に見出し名を足すか、ファイルの見出しを直してください。"
        )
    return mapping


def _category(col: Column) -> str:
    return {"date": "日付不正", "amount": "金額不正"}.get(col.type, "形式不正")


def _too_many_columns(width: int, actual: int) -> str:
    return (
        f"列の数が見出しより多い行です(見出し {width}列、この行 {actual}列)。"
        "金額などの値にカンマが入っていて、引用符で囲まれていない可能性があります。"
        "値を引用符で囲むか、値の中のカンマを外してください。同じファイルのほかの行も確かめてください。"
    )


def _process_rows(name: str, body, width: int, mapping: dict[str, int], cfg: Config, records, rejects) -> int:
    accepted = 0
    for rowno, row in body:
        raw = {
            key: ("" if idx >= len(row) or row[idx] is None else str(row[idx]))
            for key, idx in mapping.items()
        }
        if len(row) > width:
            # どの値がどの見出しのものか決められない。ずれた値のまま検証に進むと、1,500円が1円として通ったり
            # 「金額が読めない」など的外れな理由が付いたりする。はみ出した分が空でも同じ(備考が空の行がそうなる)
            rejects.append(Reject(name, rowno, "列数超過", _too_many_columns(width, len(row)), raw))
            continue
        # 列が少ない行は、行末の空欄が省かれただけのことがあるので、足りない列を空として読む
        values, problems = {}, []
        for col in cfg.columns:
            idx = mapping.get(col.key)
            cell = row[idx] if idx is not None and idx < len(row) else None
            if is_blank(cell):
                if col.required:
                    problems.append(("必須欠落", f"必須の「{col.label}」が空です。"))
                values[col.key] = None
                continue
            try:
                values[col.key] = PARSERS[col.type](cell)
            except ValueError as e:
                problems.append((_category(col), f"「{col.label}」の{e}"))
        day = values.get(cfg.date_column)
        if day is not None and day.strftime("%Y-%m") != cfg.month:
            problems.append(("対象年月外", f"「{cfg.column(cfg.date_column).label}」が対象年月 {cfg.month} ではありません。"))
        if problems:
            rejects.append(Reject(name, rowno, problems[0][0], " ".join(p[1] for p in problems), raw))
        else:
            records.append(Record(name, rowno, values))
            accepted += 1
    return accepted


def _isolate_duplicates(records: list[Record], rejects: list[Reject], cfg: Config) -> list[Record]:
    if not cfg.duplicate_key:
        return records
    groups = defaultdict(list)
    for r in records:
        groups[tuple(r.values[k] for k in cfg.duplicate_key)].append(r)
    labels = "・".join(cfg.column(k).label for k in cfg.duplicate_key)
    kept: list[Record] = []
    for group in groups.values():
        if len(group) == 1:
            kept.append(group[0])
            continue
        where = "、".join(f"{g.file} {g.row}行目" for g in group)
        # 既定では1件も採用しない。どれが正しいかはツールには分からない
        survivors = group[:1] if cfg.duplicate_policy == "first" else []
        kept.extend(survivors)
        for g in group[len(survivors):]:
            rejects.append(
                Reject(
                    g.file,
                    g.row,
                    "重複",
                    f"{labels} が同じ行が {len(group)} 件あります({where})。正しい1件だけを残してください。",
                    {k: _plain(v) for k, v in g.values.items()},
                )
            )
    return kept


def _plain(value) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return format(value, "f")
    return str(value)


def _summarize(records: list[Record], cfg: Config):
    counts, sums = Counter(), defaultdict(Decimal)
    for r in records:
        key = tuple("" if r.values[k] is None else r.values[k] for k in cfg.group_by)
        counts[key] += 1
        sums[key] += r.values[cfg.amount_column] or Decimal(0)
    rows = [(k, counts[k], sums[k]) for k in sorted(counts, key=lambda k: tuple(str(x) for x in k))]
    total = (sum(counts.values()), sum(sums.values(), Decimal(0)))
    return rows, total


def run(cfg: Config) -> tuple[Result, dict[Path, str]]:
    """入力を読み、結果と「読んだ時点のハッシュ」を返す。何も書き込まない。"""
    targets, ignored = list_inputs(cfg)
    files: list[FileReport] = []
    records: list[Record] = []
    rejects: list[Reject] = []
    hashes: dict[Path, str] = {}

    for path in targets:
        size = path.stat().st_size
        if size > cfg.max_file_bytes:
            report = FileReport(path.name, "", size, "除外", f"サイズが上限({cfg.max_file_bytes // (1024 * 1024)}MB)を超えています。")
            files.append(report)
            rejects.append(Reject(path.name, None, "ファイル除外", report.reason))
            continue
        data = path.read_bytes()
        digest = sha256(data)
        hashes[path] = digest
        report = FileReport(path.name, digest, len(data))
        files.append(report)
        try:
            header, body = read_table(path, data, cfg)
            mapping = _map_header(header, cfg)
        except FileRejected as e:
            report.status, report.reason = "除外", str(e)
            rejects.append(Reject(path.name, None, "ファイル除外", str(e)))
            continue
        report.rows = len(body)
        report.accepted = _process_rows(path.name, body, len(header), mapping, cfg, records, rejects)

    records = _isolate_duplicates(records, rejects, cfg)
    accepted_by_file = Counter(r.file for r in records)
    for report in files:
        report.accepted = accepted_by_file.get(report.name, 0)

    records.sort(key=lambda r: (r.file, r.row))
    rejects.sort(key=lambda r: (r.file, r.row or 0))
    summary, total = _summarize(records, cfg)
    return Result(cfg, files, ignored, records, rejects, summary, total), hashes


def verify_unchanged(hashes: dict[Path, str]) -> None:
    """処理中に原本が書き換わっていたら、結果を確定させない。"""
    for path, digest in hashes.items():
        try:
            now = sha256(path.read_bytes())
        except OSError:
            now = None
        if now != digest:
            raise FatalError(
                f"処理中に入力ファイルが変更されました: {path.name}。ファイルを閉じてから、もう一度実行してください。"
            )
