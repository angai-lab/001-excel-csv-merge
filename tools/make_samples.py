"""架空のサンプルデータを作り直す。

社名・店舗名・伝票番号・金額はすべて創作。実在の取引とは関係ない。
使い方: python tools/make_samples.py
"""

from datetime import date
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent.parent / "sample-data" / "input"

HONTEN = """日付,店舗,伝票番号,商品区分,金額,備考
2026-11-02,本店,H-1001,筆記具,1200,
2026-11-02,本店,H-1002,ノート,880,
2026-11-05,本店,H-1003,筆記具,2400,
2026-11-09,本店,H-1004,画材,5600,
2026-11-15,本店,H-1005,ノート,1320,
2026-11-21,本店,H-1006,筆記具,,金額確認中
2026-11-28,本店,H-1007,画材,3300,
2026-10-31,本店,H-0999,ノート,440,先月分の混入
"""

EKIMAE = """売上日,拠点,伝票No,区分,売上金額,メモ
2026/11/1,駅前店,E-2001,筆記具,"1,500",
2026/11/3,駅前店,E-2002,ノート,\\660,
2026/11/3,駅前店,E-2003,画材,"12,000",
2026/11/10,駅前店,E-2004,筆記具,９８０,
2026/11/12,駅前店,E-2005,ノート,1100,
2026/11/12,駅前店,E-2005,ノート,1100,二重入力?
2026/11/31,駅前店,E-2006,画材,2000,
2026/11/20,駅前店,E-2007,筆記具,未定,
2026/11/25,駅前店,E-2008,画材,△800,返品
"""

MINATO = [
    ["取引日", "店舗名", "伝票番号", "商品区分", "税込金額", "備考"],
    [date(2026, 11, 4), "港町店", "M-3001", "ノート", 1760, None],
    [date(2026, 11, 6), "港町店", "M-3002", "筆記具", 720, None],
    [date(2026, 11, 13), "港町店", "M-3003", "画材", 4400, None],
    [date(2026, 11, 18), "港町店", "M-3004", "ノート", 990, None],
    [date(2026, 11, 27), "港町店", "M-3005", "筆記具", 3150, "=値引き前の金額"],
    [date(2026, 11, 30), "港町店", "M-3006", "画材", 6050, None],
]


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    # 本店は UTF-8(BOM付き)、駅前店は Shift_JIS。現場で混ざりがちな組み合わせを再現する。
    # Shift_JIS の円記号は 0x5C(UTF-8 ではバックスラッシュ)なので、ソース上は \\660 と書く
    (OUT / "honten_2026-11.csv").write_bytes(HONTEN.replace("\n", "\r\n").encode("utf-8-sig"))
    (OUT / "ekimae_2026-11.csv").write_bytes(EKIMAE.replace("\n", "\r\n").encode("cp932"))
    wb = Workbook()
    ws = wb.active
    ws.title = "11月"
    for row in MINATO:
        ws.append(row)
    for cell in ws["F"]:
        # "=" で始まる備考を、数式ではなく文字として保存する
        if isinstance(cell.value, str) and cell.data_type == "f":
            cell.data_type = "s"
    wb.save(OUT / "minatomachi_2026-11.xlsx")
    print("作成:", ", ".join(sorted(p.name for p in OUT.iterdir())))


if __name__ == "__main__":
    main()
