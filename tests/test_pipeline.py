"""受入条件 A1〜A11(一覧は docs/test-report.md)と異常系。"""

import json
import os
import sys
from datetime import date

import pytest
from conftest import HEADER, row
from openpyxl import Workbook, load_workbook


def xlsx(path, rows, header=HEADER):
    wb = Workbook()
    ws = wb.active
    ws.append(header)
    for r in rows:
        ws.append(r)
    wb.save(path)


# --- A1: 形式の違う3ファイルが1つにまとまる -------------------------------------------

def test_a1_three_formats_are_merged(ws):
    ws.csv("a_utf8.csv", [row(slip="A-1"), row(slip="A-2")])
    ws.csv(
        "b_sjis.csv",
        [["2026/11/7", "駅前店", "B-1", "ノート", "1,500", ""]],
        header=["売上日", "拠点", "伝票No", "区分", "売上金額", "メモ"],
        encoding="cp932",
    )
    xlsx(ws.input / "c.xlsx", [[date(2026, 11, 9), "港町店", "C-1", "画材", 3000, None]],
         header=["取引日", "店舗名", "伝票番号", "商品区分", "税込金額", "備考"])

    assert ws.run() == 0
    merged = ws.read("merged.csv")
    assert [(r["出所ファイル"], r["日付"], r["金額"]) for r in merged] == [
        ("a_utf8.csv", "2026-11-05", "1000"),
        ("a_utf8.csv", "2026-11-05", "1000"),
        ("b_sjis.csv", "2026-11-07", "1500"),
        ("c.xlsx", "2026-11-09", "3000"),
    ]
    assert ws.read("rejected.csv") == []


# --- A3 / A11: 不正な行は理由つきで除外され、集計に入らない ----------------------------

def test_a3_bad_rows_are_rejected_with_reasons(ws):
    ws.csv("a.csv", [
        row(slip="A-1", amount="1000"),
        row(slip="A-2", amount=""),
        row(slip="A-3", day="2026/13/01"),
        row(slip="A-4", amount="千円"),
        row(slip="A-5", day="2026-12-01"),
        row(slip="", amount="x"),
    ])
    assert ws.run() == 1
    rejected = ws.read("rejected.csv")
    assert [(r["行番号"], r["理由の種類"]) for r in rejected] == [
        ("3", "必須欠落"), ("4", "日付不正"), ("5", "金額不正"), ("6", "対象年月外"), ("7", "必須欠落"),
    ]
    # A11: どのファイルの何行目が、なぜ、どう直すか
    assert "数字だけ" in rejected[2]["理由"] and rejected[2]["出所ファイル"] == "a.csv"
    assert "伝票番号" in rejected[4]["理由"] and "金額" in rejected[4]["理由"]  # 複数の問題を全部伝える
    assert [r["伝票番号"] for r in ws.read("merged.csv")] == ["A-1"]
    total = list(load_workbook(ws.out / "summary.xlsx")["集計"].iter_rows(values_only=True))[-1]
    assert total[-2:] == (1, 1000)


# --- 列の数: 囲まれていないカンマでずれた行を、知らせずに取り込まない ------------------
# ws.csv() は値を自動で引用符に囲むので、ここでは CSV の文字をそのまま書く

def test_rows_wider_than_the_header_are_rejected(ws):
    """囲まれていない 1,500 は 1 と 500 に割れる。1円として集計に入れず、理由を付けて返す。"""
    (ws.input / "c.csv").write_text(
        "売上日,店舗,伝票No,区分,売上金額,メモ\n"
        "2026/11/1,見本店C,C-1,筆記具,1,500,午前着\n"
        '2026/11/2,見本店C,C-2,画材,"1,500",\n'
        "2026/11/3,見本店C,C-3,ノート,12,345,678\n"
        "2026/11/4,見本店C,C-4,筆記具,1,500,\n"  # 備考が空なので、はみ出した分も空になる
        "2026/11/5,見本店C,C-5,画材,12,345,678,\n",
        encoding="utf-8",
    )
    assert ws.run() == 1
    assert [(r["伝票番号"], r["金額"]) for r in ws.read("merged.csv")] == [("C-2", "1500")]
    total = list(load_workbook(ws.out / "summary.xlsx")["集計"].iter_rows(values_only=True))[-1]
    assert total[-2:] == (1, 1500)

    rejected = ws.read("rejected.csv")
    assert [r["行番号"] for r in rejected] == ["2", "4", "5", "6"]
    assert {r["理由の種類"] for r in rejected} == {"列数超過"}
    assert "見出し 6列、この行 7列" in rejected[0]["理由"] and "見出し 6列、この行 8列" in rejected[3]["理由"]
    assert all("引用符で囲" in r["理由"] and "ほかの行" in r["理由"] for r in rejected)
    assert "列数超過: 4件" in (ws.out / "run.log").read_text(encoding="utf-8")


def test_comma_outside_the_amount_is_also_rejected(ws):
    """品名のカンマでも列はずれる。単価の 120 を金額として取り込まず、「金額不正」など的外れな理由も付けない。"""
    (ws.input / "a.csv").write_text(
        "日付,店舗,伝票番号,商品区分,数量,単価,金額,備考\n"
        "2026/11/5,本店,A-1,ボールペン, 黒,10,120,1200,\n"
        "2026/11/5,本店,北,A-2,ノート,5,300,1500,\n"
        "2026/11/5,本店,A-3,ノート,5,300,1500,\n",
        encoding="utf-8",
    )
    assert ws.run() == 1
    assert [(r["伝票番号"], r["金額"]) for r in ws.read("merged.csv")] == [("A-3", "1500")]
    rejected = ws.read("rejected.csv")
    assert [(r["行番号"], r["理由の種類"]) for r in rejected] == [("2", "列数超過"), ("3", "列数超過")]
    assert not any("読めません" in r["理由"] for r in rejected)


def test_rows_narrower_than_the_header_are_read_with_blanks(ws):
    """行末の空欄が省かれただけの行は取り込む。必須の列まで足りなければ、空欄のときと同じ理由で除外する。"""
    (ws.input / "a.csv").write_text(
        "日付,店舗,伝票番号,商品区分,金額,備考\n"
        "2026/11/5,本店,A-1,筆記具,980\n"
        "2026/11/5,本店,A-2,筆記具\n",
        encoding="utf-8",
    )
    assert ws.run() == 1
    assert [(r["伝票番号"], r["金額"], r["備考"]) for r in ws.read("merged.csv")] == [("A-1", "980", "")]
    assert [(r["行番号"], r["理由の種類"]) for r in ws.read("rejected.csv")] == [("3", "必須欠落")]


def test_same_width_rows_are_accepted_as_they_are(ws):
    """既知の限界。列の数が見出しと同じだと、割れた 1,500 と、880円・担当105 のような正しい行を見分けられない。"""
    (ws.input / "a.csv").write_text(
        "日付,店舗,伝票番号,商品区分,金額,担当コード\n2026/11/5,本店,A-1,筆記具,880,105\n", encoding="utf-8"
    )
    (ws.input / "b.csv").write_text(
        "日付,店舗,伝票番号,商品区分,金額,備考\n2026/11/5,本店,B-1,筆記具,1,500\n", encoding="utf-8"
    )
    assert ws.run() == 0
    assert [(r["伝票番号"], r["金額"], r["備考"]) for r in ws.read("merged.csv")] == [("A-1", "880", ""), ("B-1", "1", "500")]


def test_blank_columns_in_the_header_count_as_columns(ws):
    """見出しの右に空の列が付いた CSV は、その幅までを正しい行として読む。空の行は長くても読み飛ばす。"""
    (ws.input / "a.csv").write_text(
        "日付,店舗,伝票番号,商品区分,金額,備考,,\n"
        "2026/11/5,本店,A-1,筆記具,1000,,,\n"
        "2026/11/5,本店,A-2,筆記具,1,500,,,\n"
        ",,,,,,,,,,\n",
        encoding="utf-8",
    )
    assert ws.run() == 1
    assert [(r["伝票番号"], r["金額"]) for r in ws.read("merged.csv")] == [("A-1", "1000")]
    assert [(r["行番号"], r["理由の種類"]) for r in ws.read("rejected.csv")] == [("3", "列数超過")]


def test_xlsx_cells_outside_the_header_do_not_reject_the_row(ws):
    """Excel のセルは列の位置を持ち、カンマでは割れない。欄外のメモを理由に正しい行を除外しない。"""
    import re
    import zipfile

    xlsx(ws.input / "a.xlsx", [[date(2026, 11, 2), "本店", "A-1", "筆記具", "1,500", None, "確認済み"]])
    xlsx(ws.root / "b.xlsx", [[date(2026, 11, 2), "本店", "B-1", "筆記具", 1500, "急ぎ, 午前着", "確認済み"]])
    # 表の幅の記録(dimension)が無いブックもある。openpyxl はそのとき、行ごとに違う長さで返す
    with zipfile.ZipFile(ws.root / "b.xlsx") as src, zipfile.ZipFile(ws.input / "b.xlsx", "w") as dest:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data, removed = re.subn(rb"<dimension[^>]*/>", b"", data)
                assert removed == 1
            dest.writestr(name, data)

    assert ws.run() == 0
    assert [(r["伝票番号"], r["金額"], r["備考"]) for r in ws.read("merged.csv")] == [
        ("A-1", "1500", ""), ("B-1", "1500", "急ぎ, 午前着"),
    ]


# --- 引用符の対応: 閉じていない引用符に、続く行を飲み込ませない --------------------------
# ここも ws.csv() を使わず、CSV の文字をそのまま書く

QUOTE_HEADER = "日付,店舗,伝票番号,商品区分,金額,備考\n"


def quote_file(ws, *lines, name="q.csv", header=QUOTE_HEADER):
    (ws.input / name).write_text(header + "".join(line + "\n" for line in lines), encoding="utf-8")


@pytest.mark.parametrize("lines, start", [
    # 閉じ忘れが1つ: 続く行がファイルの終わりまで1つの値になる
    (['2026-11-01,本店,Q-1,筆記具,1000,"午前着', "2026-11-02,本店,Q-2,筆記具,2000,", "2026-11-03,本店,Q-3,筆記具,3000,"], 2),
    # 閉じ忘れの後ろに、正しく囲んだ値がある
    (["2026-11-01,本店,Q-1,筆記具,1000,", '2026-11-02,本店,Q-2,筆記具,2000,"午前着', '2026-11-03,本店,Q-3,筆記具,"3,000",'], 3),
    # 閉じ忘れがちょうど2つ: 対になるので、csv の誤りにはならない
    (["2026-11-01,本店,Q-1,筆記具,1000,", '2026-11-02,本店,Q-2,筆記具,2000,"午前着', '2026-11-03,本店,Q-3,筆記具,3000,"', "2026-11-04,本店,Q-4,筆記具,4000,"], 3),
    # ちょうど2つで、列の数が見出しを超える形
    (['2026-11-01,"本店,Q-1,筆記具,1000,', '2026-11-02,本店",Q-2,筆記具,2000,,', "2026-11-03,本店,Q-3,筆記具,3000,"], 2),
    # 閉じ忘れが多い: 飲み込んだカンマが、改行の無い値にも分かれて入る
    (["2026-11-01,本店,Q-1,筆記具,1000,", '"2026-11-02,本店,Q-2","筆記具,2000,午前着', '2026-11-03,本店","Q-3,筆記具",3000,'], 3),
    # 最後の行の閉じ忘れ: 飲み込む行は無いが、値が途中で切れたのかどうか分からない
    (["2026-11-01,本店,Q-1,筆記具,1000,", '2026-11-02,本店,Q-2,筆記具,2000,"午前着'], 3),
    # 閉じた後ろに字が続く
    (['2026-11-01,本店,Q-1,筆記具,"1,000"円,'], 2),
])
def test_unclosed_quotes_reject_the_file(ws, lines, start):
    """どこで行が切れるか決められないので、読めた行も使わない。ほかのファイルは処理する。"""
    quote_file(ws, *lines)
    ws.csv("ok.csv", [row(slip="OK-1")])
    assert ws.run() == 1
    assert [r["伝票番号"] for r in ws.read("merged.csv")] == ["OK-1"]
    rejected = ws.read("rejected.csv")
    assert [(r["出所ファイル"], r["行番号"], r["理由の種類"]) for r in rejected] == [("q.csv", "", "ファイル除外")]
    assert "引用符" in rejected[0]["理由"] and f"{start}行目から始まる行" in rejected[0]["理由"]


def test_quote_in_the_header_rejects_the_file(ws):
    quote_file(ws, "2026-11-01,本店,Q-1,筆記具,1000,", '2026-11-02,本店,Q-2,筆記具,2000,"',
               header='日付,店舗,伝票番号,商品区分,金額,"備考\n')
    ws.csv("ok.csv", [row(slip="OK-1")])
    assert ws.run() == 1
    assert "引用符" in ws.read("rejected.csv")[0]["理由"]


def test_correctly_quoted_values_are_still_read(ws):
    """正しい囲み(改行・カンマ・引用符の入った値)は止めない。注意も出さない。"""
    ws.csv("a.csv", [
        row(slip="A-1", note="1行目\n2行目\n3行目"),
        row(slip="A-2", note="赤, 青, 黒, 緑, 白, 黄"),
        row(slip="A-3", note='通称 "角"'),
        row(slip="A-4", note="午前着, 要連絡\n担当へ"),
        row(slip="A-5", amount="1,500"),
    ])
    assert ws.run() == 0
    assert [(r["伝票番号"], r["金額"]) for r in ws.read("merged.csv")] == [
        ("A-1", "1000"), ("A-2", "1000"), ("A-3", "1000"), ("A-4", "1000"), ("A-5", "1500"),
    ]


def test_quote_errors_do_not_leak_values(ws, capsys):
    quote_file(ws, '2026-11-01,ひみつ商店,SECRET-1,筆記具,987654,"個人名 山田', "2026-11-02,ひみつ商店,SECRET-2,筆記具,1,")
    ws.csv("ok.csv", [row()])
    assert ws.run() == 1
    said = capsys.readouterr()
    text = said.out + said.err + "".join((ws.out / n).read_text(encoding="utf-8") for n in ("run.log", "run.json"))
    for secret in ("SECRET", "ひみつ商店", "987654", "山田"):
        assert secret not in text


# --- A4: 重複は隔離し、勝手に合算しない ------------------------------------------------

def test_a4_duplicates_are_isolated_across_files(ws):
    ws.csv("a.csv", [row(slip="A-1", amount="1000"), row(slip="A-2", amount="500")])
    ws.csv("b.csv", [row(slip="A-1", amount="1000")])
    assert ws.run() == 1
    assert [r["伝票番号"] for r in ws.read("merged.csv")] == ["A-2"]
    rejected = ws.read("rejected.csv")
    assert {(r["出所ファイル"], r["理由の種類"]) for r in rejected} == {("a.csv", "重複"), ("b.csv", "重複")}
    assert "a.csv 2行目" in rejected[0]["理由"] and "b.csv 2行目" in rejected[0]["理由"]


def test_duplicate_policy_first_keeps_one(ws):
    ws.edit_config('policy = "isolate"', 'policy = "first"')
    ws.csv("a.csv", [row(slip="A-1"), row(slip="A-1")])
    assert ws.run() == 1
    assert len(ws.read("merged.csv")) == 1
    assert len(ws.read("rejected.csv")) == 1


# --- A5 / A6: 原本は変わらず、再実行しても結果は同じ -----------------------------------

def test_a5_a6_inputs_untouched_and_rerun_is_identical(ws):
    ws.csv("a.csv", [row(slip="A-1"), row(slip="A-2", amount="bad")])
    xlsx(ws.input / "b.xlsx", [[date(2026, 11, 9), "港町店", "C-1", "画材", 3000, None]])
    before = ws.input_hashes()
    mtimes = {p.name: p.stat().st_mtime_ns for p in ws.input.iterdir()}

    assert ws.run() == 1
    first = {n: (ws.out / n).read_bytes() for n in ("merged.csv", "rejected.csv", "run.json")}
    cells = [list(s.iter_rows(values_only=True)) for s in load_workbook(ws.out / "summary.xlsx")]
    assert ws.run() == 1
    second = {n: (ws.out / n).read_bytes() for n in first}

    assert first == second
    assert cells == [list(s.iter_rows(values_only=True)) for s in load_workbook(ws.out / "summary.xlsx")]
    assert len(ws.read("merged.csv")) == 2  # 二重計上されていない
    assert ws.input_hashes() == before
    assert {p.name: p.stat().st_mtime_ns for p in ws.input.iterdir()} == mtimes
    assert sorted(p.name for p in (ws.root / "out").iterdir()) == ["2026-11"]  # 作業用フォルダが残らない


def test_result_does_not_depend_on_file_creation_order(ws, tmp_path_factory):
    from conftest import Workspace

    other = Workspace(tmp_path_factory.mktemp("other"))
    ws.csv("a.csv", [row(slip="A-1")]); ws.csv("b.csv", [row(slip="B-1")])
    other.csv("b.csv", [row(slip="B-1")]); other.csv("a.csv", [row(slip="A-1")])
    assert ws.run() == other.run() == 0
    assert (ws.out / "merged.csv").read_bytes() == (other.out / "merged.csv").read_bytes()


# --- A7: 読めないファイルがあっても、他は最後まで処理する ------------------------------

def test_a7_broken_files_do_not_stop_the_others(ws):
    ws.csv("good.csv", [row(slip="A-1")])
    ws.csv("no_amount.csv", [["2026-11-05", "本店", "X-1"]], header=["日付", "店舗", "伝票番号"])
    (ws.input / "empty.csv").write_bytes(b"")
    (ws.input / "header_only.csv").write_text("日付,店舗,伝票番号,商品区分,金額\n", encoding="utf-8")
    (ws.input / "utf16.csv").write_bytes("日付,店舗\n".encode("utf-16"))
    (ws.input / "fake.xlsx").write_bytes(b"this is not a workbook")
    (ws.input / "broken.xlsx").write_bytes(b"PK\x03\x04 truncated")
    (ws.input / "memo.txt").write_text("対象外", encoding="utf-8")
    (ws.input / "~$good.xlsx").write_bytes(b"lock")

    assert ws.run() == 1
    assert [r["伝票番号"] for r in ws.read("merged.csv")] == ["A-1"]
    rejected = {r["出所ファイル"]: r for r in ws.read("rejected.csv")}
    assert set(rejected) == {"no_amount.csv", "empty.csv", "utf16.csv", "fake.xlsx", "broken.xlsx"}
    assert all(r["理由の種類"] == "ファイル除外" and r["行番号"] == "" for r in rejected.values())
    assert "商品区分・金額" in rejected["no_amount.csv"]["理由"]
    info = json.loads((ws.out / "run.json").read_text(encoding="utf-8"))
    assert info["counts"] == {"files": 7, "files_rejected": 5, "rows_accepted": 1, "rows_rejected": 0}
    assert info["ignored"] == ["memo.txt"]


def test_ambiguous_columns_reject_the_file(ws):
    ws.csv("a.csv", [["2026-11-05", "本店", "A-1", "筆記具", "1000", "900"]],
           header=["日付", "店舗", "伝票番号", "商品区分", "金額", "売上金額"])
    assert ws.run() == 1
    assert "複数あります" in ws.read("rejected.csv")[0]["理由"]


def test_file_size_and_row_limits(ws):
    ws.edit_config("max_file_mb = 20", "max_file_mb = 0.0001\nmax_rows = 100000")
    ws.csv("big.csv", [row(slip=f"A-{i}") for i in range(50)])
    assert ws.run() == 1
    assert "サイズが上限" in ws.read("rejected.csv")[0]["理由"]

    ws.edit_config("max_file_mb = 0.0001\nmax_rows = 100000", "max_file_mb = 20\nmax_rows = 10")
    assert ws.run() == 1
    assert "行数が上限" in ws.read("rejected.csv")[0]["理由"]


def test_zip_bomb_like_workbook_is_rejected(ws):
    import zipfile

    ws.edit_config("max_file_mb = 20", "max_file_mb = 0.05")
    with zipfile.ZipFile(ws.input / "bomb.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/worksheets/sheet1.xml", b"0" * 2_000_000)  # 圧縮後は数KB
    ws.csv("a.csv", [row(slip="A-1")])
    assert ws.run() == 1
    assert "展開後のサイズ" in ws.read("rejected.csv")[0]["理由"]
    assert len(ws.read("merged.csv")) == 1


@pytest.mark.skipif(sys.platform == "win32", reason="Windows ではリンク作成に権限が要る")
def test_symlinks_are_not_followed(ws, tmp_path_factory):
    outside = tmp_path_factory.mktemp("outside") / "secret.csv"
    outside.write_text("日付,店舗,伝票番号,商品区分,金額\n2026-11-05,本店,S-1,筆記具,999\n", encoding="utf-8")
    os.symlink(outside, ws.input / "link.csv")
    ws.csv("a.csv", [row(slip="A-1")])
    assert ws.run() == 0
    assert [r["伝票番号"] for r in ws.read("merged.csv")] == ["A-1"]
    assert json.loads((ws.out / "run.json").read_text(encoding="utf-8"))["ignored"] == ["link.csv"]


# --- A8: 数式として実行されうる文字列を無害化する --------------------------------------

def test_a8_formula_injection_is_neutralized(ws):
    ws.csv("a.csv", [
        row(slip="A-1", note="=HYPERLINK(\"http://example.invalid\",\"x\")"),
        row(slip="A-2", note="+1+1"), row(slip="A-3", note="@SUM(A1)"), row(slip="A-4", note="-2+3"),
        row(slip="A-5", amount="-500", note="通常の返品"),
        row(slip="=1+1", amount="oops"),
    ])
    assert ws.run() == 1
    merged = ws.read("merged.csv")
    assert [r["備考"][0] for r in merged[:4]] == ["'"] * 4
    assert merged[4]["金額"] == "-500"  # 数値の負号はそのまま
    assert ws.read("rejected.csv")[0]["伝票番号"] == "'=1+1"
    data = load_workbook(ws.out / "summary.xlsx")["統合データ"]
    assert all(c.data_type != "f" for r in data.iter_rows() for c in r)
    assert data["F2"].value.startswith("=HYPERLINK")  # 文字として保存されている


# --- A9: 途中で失敗したら、中途半端な出力を残さない ------------------------------------

def test_a9_failure_leaves_no_partial_output(ws, monkeypatch, capsys):
    from monthly_merge import writers

    ws.csv("a.csv", [row(slip="A-1")])

    def boom(*a, **k):
        raise OSError(28, "No space left on device")

    monkeypatch.setattr(writers, "_write_xlsx", boom)
    assert ws.run() == 2
    assert "書き出せませんでした" in capsys.readouterr().err
    assert not ws.out.exists()
    assert list((ws.root / "out").iterdir()) == []


def test_a9_failure_keeps_previous_result(ws, monkeypatch):
    from monthly_merge import writers

    ws.csv("a.csv", [row(slip="A-1")])
    assert ws.run() == 0
    previous = (ws.out / "merged.csv").read_bytes()
    ws.csv("b.csv", [row(slip="B-1")])
    monkeypatch.setattr(writers, "_write_xlsx", lambda *a, **k: (_ for _ in ()).throw(OSError(13, "Permission denied")))
    assert ws.run() == 2
    assert (ws.out / "merged.csv").read_bytes() == previous
    assert sorted(p.name for p in (ws.root / "out").iterdir()) == ["2026-11"]


def test_input_changed_during_run_is_not_committed(ws, monkeypatch, capsys):
    from monthly_merge import writers

    target = ws.csv("a.csv", [row(slip="A-1")])
    original = writers._write_xlsx

    def edit_then_write(path, result):
        target.write_text("書き換えられた", encoding="utf-8")
        original(path, result)

    monkeypatch.setattr(writers, "_write_xlsx", edit_then_write)
    assert ws.run() == 2
    assert "処理中に入力ファイルが変更されました" in capsys.readouterr().err
    assert not ws.out.exists()


# --- 設定と実行方法 --------------------------------------------------------------------

def test_dry_run_writes_nothing(ws, capsys):
    ws.csv("a.csv", [row(slip="A-1"), row(slip="A-2", amount="x")])
    assert ws.run("--dry-run") == 1
    assert not (ws.root / "out").exists()
    assert "金額不正: 1件" in capsys.readouterr().out


def test_month_option_overrides_config(ws):
    ws.csv("a.csv", [row(slip="A-1", day="2026-12-01"), row(slip="A-2")])
    assert ws.run("--month", "2026-12") == 1
    out = ws.root / "out" / "2026-12"
    assert out.is_dir() and not ws.out.exists()


@pytest.mark.parametrize(
    "old, new, message",
    [
        ('month = "2026-11"', 'month = "2026/11"', "対象年月"),
        ('type = "amount"', 'type = "money"', "使えません"),
        ('key = ["store", "slip_no"]', 'key = ["store", "nothing"]', "定義されていません"),
        ('dir = "out" ', 'dir = "input/out" ', "入力フォルダの中"),
        ('policy = "isolate"', 'policy = "merge"', "policy"),
        ("[summary]", "[summary", "書き方に誤り"),
    ],
)
def test_config_errors_are_explained(ws, capsys, old, new, message):
    ws.csv("a.csv", [row()])
    ws.edit_config(old, new)
    assert ws.run() == 2
    assert message in capsys.readouterr().err
    assert not (ws.root / "out").exists()


def test_missing_input_is_fatal(ws, capsys):
    assert ws.run() == 2
    assert ".csv / .xlsx がありません" in capsys.readouterr().err
    assert ws.run("--config", str(ws.root / "nope.toml")) == 2


def test_log_and_json_do_not_contain_values(ws):
    ws.csv("a.csv", [row(slip="SECRET-SLIP", store="ひみつ商店", amount="987654", note="個人名 山田"),
                     row(slip="SECRET-2", store="ひみつ商店", amount="oops-987")])
    assert ws.run() == 1
    text = (ws.out / "run.log").read_text(encoding="utf-8") + (ws.out / "run.json").read_text(encoding="utf-8")
    for secret in ("SECRET", "ひみつ商店", "987654", "山田", "oops"):
        assert secret not in text


def test_xlsx_edge_cases(ws):
    """Excel 由来の値: 日付セル、数値の伝票番号、小数、空行、指定シート。"""
    wb = Workbook()
    wb.active.title = "表紙"
    sheet = wb.create_sheet("売上")
    sheet.append(HEADER)
    sheet.append([date(2026, 11, 3), "本店", 1001, "筆記具", 1200.0, None])
    sheet.append([None] * 6)
    sheet.append(["2026/11/4", "本店", 1002, "ノート", 0.1, None])
    sheet.append([date(2026, 11, 4), "本店", 1003, "ノート", 0.2, None])
    wb.save(ws.input / "a.xlsx")

    assert ws.run() == 1  # 既定は先頭シート(表紙)なので見出しが無い
    ws.edit_config('dir = "input" ', 'dir = "input"\nsheet = "売上" #')
    assert ws.run() == 0
    merged = ws.read("merged.csv")
    assert [(r["伝票番号"], r["金額"], r["行番号"]) for r in merged] == [("1001", "1200", "2"), ("1002", "0.1", "4"), ("1003", "0.2", "5")]
    rows = list(load_workbook(ws.out / "summary.xlsx")["集計"].iter_rows(values_only=True))
    assert str(rows[1][-1]) == "0.3"  # 0.1 + 0.2 が 0.30000000000000004 にならない
