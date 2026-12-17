# Excelの集計、案外自動化できる。

> 案外。 / ANGAI. — 複雑な仕事を、シンプルに。
> SOLUTION #001 / 記事: https://note.com/angai_lab/n/n15e71ad7fcc0
> 次の回: #002 月600行の請求書、590行は合っている。AIは入口の1か所だけ https://github.com/angai-lab/002-three-way-match

![まとめて、そろえて、集計する。](docs/images/flow.png)

拠点や担当ごとに届く Excel と CSV を1つの表にそろえて、月次の集計表を作る道具です。読めなかった行は、理由を付けて人に返します。
手元の PC だけで動きます。無料です(MIT License)。実行中に AI もインターネットも使いません。

**試すだけなら3行です**(Python 3.11 以上)。

```sh
git clone https://github.com/angai-lab/001-excel-csv-merge.git && cd 001-excel-csv-merge
python3 -m venv .venv && source .venv/bin/activate && python -m pip install .
cd sample-data && python -m monthly_merge
```

| 知りたいこと | 読むところ |
|---|---|
| 自分の仕事に使えるか | この下の「向いている場面」と [できること / できないこと](#できること--できないこと) |
| なぜ作ったか、順を追った使い方 | [記事(note)](https://note.com/angai_lab/n/n15e71ad7fcc0) |
| 手順どおりに動かしたい | [動かす](#動かす) |
| 設計と、どこまで確かめたか | [設計](#設計)、[docs/test-report.md](docs/test-report.md)、[制約・未検証事項](#制約未検証事項) |

**向いている場面** — 毎月、形の少しずつ違う Excel や CSV が何本か届き、人が貼り合わせて集計している。

**向いていない場面** — `.xls`(古い形式)やパスワード付きのブック、結合セルや複数の表が混ざったシートが元データになっている(読めません)。

**確かめた範囲** — 自動テストは macOS・Python 3.15.0 で合格。GitHub Actions でも Windows・macOS・Linux × Python 3.11 / 3.13 で合格。Windows で README の手順を人が通す確認はしていません。くわしくは[制約・未検証事項](#制約未検証事項)。

## これは何か

毎月、いくつもの拠点や担当から届く Excel と CSV を、1つの表にそろえて集計するための小さな道具です。
列の名前や日付の書き方がファイルごとに違っていても、設定に書いた対応表に従ってそろえます。
読めなかった行は黙って捨てず、「どのファイルの何行目が、なぜ読めなかったか」を一覧にします。

## できること / できないこと

できること
- フォルダ内の `.csv`(UTF-8 / Shift_JIS)と `.xlsx` をまとめて読む
- 日付(`2026/11/3`、`2026年11月3日` など)と金額(`1,200`、`¥660`、`△800`、全角数字)をそろえる
- 必須項目の抜け・読めない値・対象月以外の行を、理由つきで除外する
- 同じ伝票番号などの重複を見つけて隔離する(勝手に合算しない)
- 月次の集計表(Excel)と、統合データ(CSV)を出力する
- 原本には一切書き込まない。何度実行しても結果は同じ

できないこと(やらないと決めたこと)
- `.xls`(古い形式)、パスワード付きのブック、結合セルや複数の表が混ざったシートの読み取り
- 誤記の自動修正、重複の自動合算
- 会計ソフトなど他のシステムへの書き込み、メール送信、定期実行
- 実行中のAI利用やインターネット通信(すべて手元のPCの中で完結します)

## 動かす

必要なもの: Python 3.11 以上(`python3 --version` で確かめられます)。

```sh
# 1. 取得して、フォルダに入る
git clone https://github.com/angai-lab/001-excel-csv-merge.git
cd 001-excel-csv-merge

# 2. 専用の環境を作って、道具を入れる
python3 -m venv .venv
source .venv/bin/activate          # Windows は  .venv\Scripts\activate (Windows は未検証です)
python -m pip install .

# 3. 環境を有効にしたまま、架空のサンプルで実行する
cd sample-data
python -m monthly_merge
```

git を使わない場合は、このページの上のほうにある緑の「Code」→「Download ZIP」で取得し、展開したフォルダで 2 から始めてください。

次のように表示されれば成功です。

```text
対象年月 2026-11: 3ファイルを確認しました。
  採用 17行 / 除外 6行 / 読めなかったファイル 0件
    対象年月外: 1件
    必須欠落: 1件
    日付不正: 1件
    重複: 2件
    金額不正: 1件
出力先: …/sample-data/out/2026-11
除外した行とその理由は rejected.csv にあります。原本を直してから、もう一度実行してください。
```

`sample-data/out/2026-11/` に次のファイルができます。

| ファイル | 中身 |
|---|---|
| `summary.xlsx` | 集計表(店舗×商品区分)と、統合データ |
| `merged.csv` | 採用した全行。どのファイルの何行目から来たかが付く |
| `rejected.csv` | 除外した行と理由 |
| `run.log` / `run.json` | 実行の記録(件数とファイル名のみ。金額などの値は書きません) |

サンプルは架空の「ことり文具店」3店舗分で、わざと不備を6行入れてあります。
正しい集計値は `sample-data/expected/summary.csv`(手計算)にあります。

## 自分のデータで使う

1. 作業用のフォルダを作り、`sample-data/config.toml` をコピーします。
2. その隣に `input` フォルダを作り、**コピーした**ファイルを入れます(念のため、原本そのものではなく写しで試してください)。
3. `config.toml` の `[[columns]]` を自分の表に合わせます。`aliases` に、各ファイルでの見出し名を並べるだけです。
4. まず書き出さずに確認します。

```sh
python -m monthly_merge --config config.toml --month 2026-12 --dry-run
```

5. 問題なければ `--dry-run` を外して実行します。

終了コードは、0=全行採用、1=除外あり(結果は出力済み)、2=実行できなかった(何も出力しない)です。

## 設計

```
src/monthly_merge/
  config.py     設定(TOML)の読み込みと検証
  readers.py    CSV / XLSX を「見出し + 行」として読む
  normalize.py  日付・金額・文字列をそろえる
  pipeline.py   列の対応づけ → 行の検証 → 重複の隔離 → 集計
  writers.py    一時フォルダに書き出してから、まとめて確定
  cli.py        コマンドの入口
```

- **pandas を使っていません。** 仕事の中心が「1行ずつ確かめて、だめなら理由を付けて除ける」ことで、表計算ライブラリの得意分野と少しずれるためです。金額を10進数(`Decimal`)のまま扱えること、インストールが軽いことも理由です。
- **AIは実行時に使いません。** 同じ入力なら必ず同じ結果になる処理は、普通のプログラムのほうが向いています。AI(Claude Code)は、作るときと設定を書くときに使います。
- **推測で直しません。** 読めない値や重複は人に返します。どれが正しいかを知っているのは担当者だからです。
- **原本に触りません。** 読み取り専用で開き、実行前後でファイルが変わっていないことを確かめてから結果を確定します。

## テスト

```sh
python -m pip install ".[dev]"
python -m pytest -q
```

確認済みの環境と結果は [docs/test-report.md](docs/test-report.md) にあります。**Windows での動作は未検証です。**

## セキュリティとデータの扱い

- 実行中に外部と通信しません。
- 表計算ソフトで数式として動いてしまう文字列(`=` `+` `-` `@` で始まる文字)は、出力時に無害化します。CSV では先頭に `'` が付きます。
- `merged.csv` と `rejected.csv` には元データの値が入ります。出力フォルダの共有範囲に注意してください。
- 詳細と残るリスクは [docs/security-review.md](docs/security-review.md)。

## Skill

`skill/monthly-data-integration/` に、Claude Code 用の Skill があります。
自分の業務に合わせた設定づくり(見出しの聞き取り → `config.toml` の作成 → 試し実行 → 結果の確認)を手伝います。
使うときは、フォルダごと自分のプロジェクトの `.claude/skills/` にコピーしてください。

## どう作ったか

Claude Code でこのツールを作った過程(つまずきと直し方、人が決めたこととClaudeが決めたこと)を、起きた順に [docs/process-log.md](docs/process-log.md) に残しています。

## 制約・未検証事項

- 自動テストは GitHub Actions(`.github/workflows/test.yml`)で Windows・macOS・Linux × Python 3.11 / 3.13 の6通りに合格しています。Windows で README の手順を人が通す確認は、まだしていません。
- 手作業と比べた削減時間は測っていません。測り方は [docs/cost-benefit.md](docs/cost-benefit.md) に書きました。
- 上限は1ファイル20MB・20万行です(設定で変えられます)。

## ライセンス

MIT License。同梱のサンプルデータはすべて架空です。
