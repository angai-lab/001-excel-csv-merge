"""結果の書き出し。一時フォルダに全部書いてから、まとめて確定する。"""

from __future__ import annotations

import csv
import json
import os
import shutil
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from . import __version__
from .pipeline import FatalError, Result, sha256

_FORMULA_START = ("=", "+", "-", "@", "\t", "\r")


def safe_text(value: str) -> str:
    """表計算ソフトが数式として実行しないよう、危ない先頭文字の前に ' を置く。"""
    if value and value.startswith(_FORMULA_START):
        return "'" + value
    return value


def _cell(value) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, (date, int)):
        return str(value)
    return safe_text(str(value))


def _write_csv(path: Path, header: list[str], rows) -> None:
    # utf-8-sig: BOM が無いと Excel が Shift_JIS と誤認して文字化けする
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, lineterminator="\r\n")
        w.writerow(header)
        w.writerows(rows)


def _write_xlsx(path: Path, result: Result) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font

    cfg = result.cfg
    wb = Workbook()
    ws = wb.active
    ws.title = "集計"
    amount_label = cfg.column(cfg.amount_column).label
    ws.append([cfg.column(k).label for k in cfg.group_by] + ["件数", f"{amount_label}合計"])
    for key, count, total in result.summary:
        ws.append([_xl(v) for v in key] + [count, _xl(total)])
    ws.append((["合計"] + [""] * (len(cfg.group_by) - 1) if cfg.group_by else []) + [result.total[0], _xl(result.total[1])])

    data = wb.create_sheet("統合データ")
    data.append([c.label for c in cfg.columns] + ["出所ファイル", "行番号"])
    for r in result.records:
        data.append([_xl(r.values[c.key]) for c in cfg.columns] + [r.file, r.row])

    for sheet in (ws, data):
        for c in sheet[1]:
            c.font = Font(bold=True)
        for row in sheet.iter_rows():
            for c in row:
                # openpyxl は "=" で始まる文字列を数式として保存するので、文字列型に戻す
                if isinstance(c.value, str) and c.data_type == "f":
                    c.data_type = "s"
    wb.save(path)


def _xl(value):
    if isinstance(value, Decimal):
        return int(value) if value == value.to_integral_value() else value
    return value


def build_run_info(result: Result) -> dict:
    cfg = result.cfg
    return {
        "tool": "monthly-merge",
        "version": __version__,
        "month": cfg.month,
        "config": {"file": cfg.path.name, "sha256": sha256(cfg.path.read_bytes())},
        "inputs": [
            {
                "file": f.name,
                "sha256": f.sha256,
                "bytes": f.size,
                "status": f.status,
                "rows": f.rows,
                "accepted": f.accepted,
            }
            for f in result.files
        ],
        "ignored": result.ignored,
        "counts": {
            "files": len(result.files),
            "files_rejected": sum(1 for f in result.files if f.status == "除外"),
            "rows_accepted": len(result.records),
            "rows_rejected": sum(1 for r in result.rejects if r.row is not None),
        },
        "reject_reasons": result.reason_counts(),
    }


def format_log(result: Result, started: datetime, seconds: float) -> str:
    """人が読むための記録。金額や氏名などの値は書かない(件数と理由の種類だけ)。"""
    info = build_run_info(result)
    lines = [
        f"monthly-merge {__version__}",
        f"実行日時: {started:%Y-%m-%d %H:%M:%S}  所要時間: {seconds:.2f}秒",
        f"対象年月: {info['month']}  設定: {info['config']['file']}",
        "",
        "入力ファイル:",
    ]
    for f in result.files:
        line = f"  {f.status}  {f.name}  {f.rows}行中 {f.accepted}行を採用"
        if f.reason:
            line += f"  理由: {f.reason}"
        lines.append(line)
    if result.ignored:
        lines.append("対象外として読まなかったファイル: " + "、".join(result.ignored))
    c = info["counts"]
    lines += ["", f"採用: {c['rows_accepted']}行  除外: {c['rows_rejected']}行  除外ファイル: {c['files_rejected']}件"]
    for reason, n in info["reject_reasons"].items():
        lines.append(f"  {reason}: {n}件")
    return "\n".join(lines) + "\n"


def write_outputs(result: Result, started: datetime, seconds: float, before_commit=None) -> Path:
    """out/<年月>/ に結果を確定する。途中で失敗したら何も残さない。"""
    cfg = result.cfg
    final = cfg.output_dir / cfg.month
    tmp = cfg.output_dir / f".tmp-{cfg.month}-{os.getpid()}"
    old = cfg.output_dir / f".old-{cfg.month}-{os.getpid()}"
    try:
        cfg.output_dir.mkdir(parents=True, exist_ok=True)
        if tmp.exists():
            shutil.rmtree(tmp)
        tmp.mkdir()
    except OSError as e:
        raise FatalError(f"出力先を作れません: {cfg.output_dir}({e.strerror})。書き込める場所を設定してください。") from None

    try:
        labels = [c.label for c in cfg.columns]
        _write_csv(
            tmp / "merged.csv",
            labels + ["出所ファイル", "行番号"],
            ([_cell(r.values[c.key]) for c in cfg.columns] + [safe_text(r.file), r.row] for r in result.records),
        )
        _write_csv(
            tmp / "rejected.csv",
            ["出所ファイル", "行番号", "理由の種類", "理由"] + labels,
            (
                [safe_text(r.file), "" if r.row is None else r.row, r.category, safe_text(r.reason)]
                + [safe_text(r.raw.get(c.key, "")) for c in cfg.columns]
                for r in result.rejects
            ),
        )
        _write_xlsx(tmp / "summary.xlsx", result)
        (tmp / "run.json").write_text(
            json.dumps(build_run_info(result), ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        (tmp / "run.log").write_text(format_log(result, started, seconds), encoding="utf-8")
        if before_commit:
            before_commit()
        if final.exists():
            final.rename(old)
        try:
            tmp.rename(final)
        except OSError:
            if old.exists():
                old.rename(final)  # 前回の結果を元に戻す
            raise
        shutil.rmtree(old, ignore_errors=True)
    except OSError as e:
        shutil.rmtree(tmp, ignore_errors=True)
        raise FatalError(
            f"結果を書き出せませんでした({e.strerror or e})。出力先のファイルを Excel で開いていたら閉じてください。"
        ) from None
    except BaseException:
        shutil.rmtree(tmp, ignore_errors=True)
        raise
    return final
