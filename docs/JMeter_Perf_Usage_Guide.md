# 性能・キャパシティ試験（perf 構成）利用ガイド

本書は、REST API の定義から JMeter のテスト計画ファイル（JMX）を生成・実行するツール（以下「本ツール」）の利用方法を、性能・キャパシティ試験向けの構成である **perf 構成** を中心にまとめたものです。入力の書き方、生成される JMX のしくみ、実行時に変更できる項目、結果の読み方、つまずきやすい点までを説明します。

> 本書に出てくる API 名・ホスト名・ファイル名・数値は、すべて説明用の架空の例です。実際の値に読み替えてください。
> コマンドは Linux（bash）の例を基本とし、Windows（PowerShell / コマンドプロンプト）の書き方が異なる箇所は併記します。

---

## 目次

1. [本ツールの概要](#1-本ツールの概要)
2. [クイックスタート（perf 構成）](#2-クイックスタートperf-構成)
3. [基本の使い方（全構成共通）](#3-基本の使い方全構成共通)
4. [perf 構成の考え方](#4-perf-構成の考え方)
5. [入力の準備（perf 構成）](#5-入力の準備perf-構成)
6. [JMX の生成（perf 構成）](#6-jmx-の生成perf-構成)
7. [生成される JMX の構成](#7-生成される-jmx-の構成)
8. [送信量の制御のしくみ](#8-送信量の制御のしくみ)
9. [負荷パターン（P0～P3）と区間](#9-負荷パターンp0p3と区間)
10. [計測 API の呼び出し方（MEAS_MODE）](#10-計測-api-の呼び出し方meas_mode)
11. [実行時のプロパティ](#11-実行時のプロパティ)
12. [プロパティファイル（props/）と実行スクリプト（run/）](#12-プロパティファイルpropsと実行スクリプトrun)
13. [実行](#13-実行)
14. [結果の確認](#14-結果の確認)
15. [注意事項・制約](#15-注意事項制約)
16. [トラブルシューティング](#16-トラブルシューティング)
17. [付録](#17-付録)

---

## 1. 本ツールの概要

### 1.1 できること

- API の定義（URL・HTTP メソッド・クエリパラメータ・ヘッダ・リクエストボディなど）を **Excel 形式（.xlsx）または CSV** に記入するか、**OpenAPI 3.0.x の定義（JSON）** を指定すると、JMeter 用の JMX を自動生成します。
- 生成する JMX の構成は 3 種類あり、設定 `jmx_structure` で選びます。
  - **standard**（既定）: 1 つのスレッドグループで全 API を上から順に実行する構成。機能確認や、スレッド数 × ループ回数による単純な負荷に向きます。
  - **perf**: 性能・キャパシティ試験用の構成。API ごとにスレッドグループを分け、**API 別の送信量（件/時）** を一定のペースで送り、**負荷パターン（P0～P3）** に沿って負荷を変化させ、試験後に **API 別・集計グループ別・区間別の集計 CSV（目標との差と ±許容% の判定付き）** を出力します。
  - **perf_manual**: perf 構成と同じ JMX で、Ramp-Up の後の定常稼働への移行を人が判断する構成。Ramp-Up の後は定常稼働の指示を待ち、コンソールで立ち上がりを確かめてから、実行スクリプトの `steady` で評価区間を始めます（13.8）。
- perf 構成では JMX と一緒に、負荷パターン・接続先・実行環境（環境変数）などを切り替える **プロパティファイル（props/）**・**実行スクリプト（run/）**・接続先の名前解決と TCP 接続を確認する **ウォームアップ（warmup/）** を出力します。JMX を修正せずに、プロパティだけで負荷パターン・送信量・時間・接続先を切り替えられます。
- サーバに JMX を持ち込んで実行するための手順・コマンド・各パラメータの説明をテキストファイル（Linux 向け `JMX名_linux_cmd.txt`、Windows Server 向け `JMX名_windows_cmd.txt`）に出力します。
- Linux 版と Windows 版は処理内容が同じで、同じ入力から同じ JMX・ファイルを出力します。

### 1.2 standard 構成と perf 構成の違い

| 観点 | standard 構成 | perf 構成 |
|---|---|---|
| スレッドグループ | 1 つ（メイン処理）に全 API を並べ、上から順に実行 | API ごとに 1 つ（計測 API が 2 件以上なら連続実行モード用の 1 つを追加） |
| 負荷の指定方法 | スレッド数 × ループ回数（`THREADS` / `LOOPS` / `RAMP_UP` / `DURATION`） | API ごとの送信量（件/時）× 負荷倍率。スレッド数は実行時に自動で算出 |
| 送信ペースの制御 | 待機時間（Constant Timer）・スループット制御（任意） | API ごとの定スループットタイマー（計算基準 = このスレッドのみ） |
| 負荷の時間変化 | Ramp-Up のみ | 負荷パターン P0（疎通確認）/ P1（ピーク負荷）/ P2（ロングラン）/ P3（段階増加） |
| 実行時の切り替え | `-J名前=値` | `-q` のプロパティファイル（props/）と `-J名前=値` |
| 試験後の集計 | HTML レポート・JTL・結果ログ | 上記に加え、API 別・小計・総合計 × 段階 × 区間の集計 CSV と判定、1 分ごとの件数、区間別 HTML レポートの作成コマンド |
| API 間の値の受け渡し | 前の API の抽出値を後続の API で使える | 同じスレッドグループ内だけ（受け渡しが必要なら連続実行モード） |
| 一緒に出力されるファイル | `JMX名.jmx.base.json`（差分更新用）・`warmup/`・`JMX名_linux_cmd.txt` | `props/`・`run/`・`warmup/`・`JMX名_linux_cmd.txt`・`JMX名_windows_cmd.txt` |
| 差分更新（generate -u）・マージ（merge） | 使える | 使えない（生成し直す） |

### 1.3 動作環境

| 用途 | 必要なもの |
|---|---|
| 生成（init / generate / add-curl / merge / linux-cmd / manual） | Linux: bash と python3（標準ライブラリのみ。追加インストール不要）<br>Windows: Windows PowerShell 5.1 または PowerShell 7（追加モジュール不要。Excel アプリも不要） |
| 実行（run コマンド・run/ の実行スクリプト） | Java（17 推奨。8 以上）、JMeter 5.6.3 |
| Excel レポートの作成（jmeter_report.bat。14.11） | Windows: Windows PowerShell 5.1 または PowerShell 7（追加モジュール不要。Excel アプリも不要） |

- perf 構成の JMX は JMeter 5.6.3 で実行してください。5.6～5.6.2 には、定スループットタイマーの目標値に変数（関数）を使うとエラーになる不具合があります。
- perf 構成の JMX は JMeter 標準の要素だけで構成されています（プラグインは不要です）。

### 1.4 ツール一式のファイル構成

| パス | 内容 |
|---|---|
| `jmeter_api_tool.sh` | Linux 用スクリプト（bash + python3） |
| `jmeter_api_tool.ps1` | Windows 用スクリプト（PowerShell） |
| `jmeter_api_tool.bat` | Windows 用の起動ファイル（PowerShell の実行ポリシーをその実行に限って回避し、.ps1 を起動） |
| `jmeter_report.ps1` | Windows 用: 実行結果（JTL・CSV・ログ・HTML レポート）から性能試験結果の Excel レポートを作成するスクリプト（14.11） |
| `jmeter_report.bat` | `jmeter_report.ps1` の起動ファイル（PowerShell の実行ポリシーをその実行に限って回避） |
| `jmeter_csv_editor.ps1` / `.bat` | Windows 用: データ CSV・ヘッダ CSV・入力パターン CSV・設定ファイルを GUI で編集するツール / 起動ファイル |
| `input/` | 入力テンプレート（init コマンドで作成）と perf 構成の記入例（`input/stb4/`） |
| `output/` | JMX などの出力先（generate コマンドの既定）と perf 構成の出力サンプル（`output/stb4/`） |
| `warmup/` | JMeter の前に接続先の名前解決・TCP 接続（と任意で HTTP チェック）を確認するウォームアップスクリプトの元ファイルとサンプル |
| `docs/` | 利用方法（manual コマンドで出力）・本書・サイジングガイド（`JMeter_Perf_Sizing_Guide.xlsx`）・シナリオ組み立てガイド・Excel レポートの説明書（`jmeter_report.bat -Guide` で出力）と、各 xlsx の Base64 文字列（`xlsx名_base64.txt`） |

- ファイル名・フォルダ名は英数字にしてください（Windows と Linux の間で転送したときの文字化けを防ぐため）。
- `jmeter_api_tool.sh` と、生成される `run/*.sh` は改行コード LF のまま Linux に転送してください（CRLF になった場合は `sed -i 's/\r$//' ファイル名` で戻せます）。
- `docs/` の xlsx は、同じフォルダの `xlsx名_base64.txt`（Base64・改行なしの 1 行）からも復元できます。GitHub の画面でコピーボタン（Copy raw file）でコピーし、PowerShell で `[IO.File]::WriteAllBytes("$PWD\JMeter_Perf_Usage_Guide.xlsx", [Convert]::FromBase64String((Get-Clipboard -Raw).Trim()))` を実行します（Linux は `base64 -d JMeter_Perf_Usage_Guide_base64.txt > JMeter_Perf_Usage_Guide.xlsx`）。

### 1.5 コマンド一覧

| コマンド | Linux | Windows | 内容 | perf 構成での扱い |
|---|---|---|---|---|
| init | `./jmeter_api_tool.sh init` | `.\jmeter_api_tool.bat init` | 入力テンプレートを作成 | 共通（テンプレートに perf 用の列・設定あり） |
| generate | `./jmeter_api_tool.sh generate -i 入力` | `.\jmeter_api_tool.bat generate -i 入力` | JMX を生成 | 設定 `jmx_structure` が `perf` なら perf 構成 |
| generate -u | `... generate -i 入力 -u JMX` | `... generate -i 入力 -UpdateJmx JMX` | 既存の JMX を差分だけ更新 | **対象外**（エラーで案内） |
| add-curl | `./jmeter_api_tool.sh add-curl -i 一覧 --curl-file f` | `.\jmeter_api_tool.bat add-curl -i 一覧 -CurlFile f` | curl コマンドを API一覧に追加 | 追加した行の perf 用の列は空欄（必要に応じて記入） |
| check-data | `./jmeter_api_tool.sh check-data -t JMX` | `.\jmeter_api_tool.bat check-data -t JMX` | 数件の正常呼出行を基準に入力データ・ヘッダ全行の乖離検査と送信量比率検定を実施し Excel 出力 | 全構成対応（`--calls auto` や既存結果フォルダの `--result-dir` オフライン解析に対応） |
| merge | `./jmeter_api_tool.sh merge -t JMX -m JMX` | `.\jmeter_api_tool.bat merge -t JMX -m JMX` | 別の JMX をスレッドグループとして追加 | **対象外**（エラーで案内） |
| linux-cmd | `./jmeter_api_tool.sh linux-cmd -t JMX` | `.\jmeter_api_tool.bat linux-cmd -t JMX` | Linux での実行コマンドと説明を出力 | perf 用の内容（props/・run/ を使う手順）で出力 |
| manual | `./jmeter_api_tool.sh manual` | `.\jmeter_api_tool.bat manual` | 利用方法（xlsx / md）を出力 | 共通 |
| run | `./jmeter_api_tool.sh run -t JMX` | `.\jmeter_api_tool.bat run -t JMX` | CLI モードで実行 | props/ を読み込まないため、perf 構成は run/ の実行スクリプトを推奨（13.5 参照） |
| jmeter_report | —（Windows のみ） | `.\jmeter_report.bat -i 結果フォルダ` | 実行結果から Excel レポートを作成（別のスクリプト） | perf 構成の結果に対応（送信量判定・ステージ別のシートも作成。14.11 参照） |
| help / version | `./jmeter_api_tool.sh help` | `.\jmeter_api_tool.bat help` | ヘルプ / 版数の表示 | — |

---

## 2. クイックスタート（perf 構成）

以下は、計測 API 2 件・背景負荷 API 3 件の API一覧から perf 構成の JMX を作り、疎通確認（P0）からピーク負荷（P1）までを実行する最短の手順です。

```bash
# 1. テンプレートを作成（input/ に Excel・CSV のテンプレート）
./jmeter_api_tool.sh init

# 2. API一覧と設定を記入（5 章）。設定 jmx_structure を perf にする
#    例: input/perf_api.csv と input/perf_api_settings.csv

# 3. 生成（設定は「入力ファイル名_settings.csv」が自動で読み込まれる）
./jmeter_api_tool.sh generate -i input/perf_api.csv -o output/perf

# 4. テストデータを配置し、接続先を確認
#    output/perf/data/*.tsv、output/perf/props/perf_test_env.properties

# 5. 実行（P0 疎通確認 → P1 ピーク負荷）
cd output/perf
./run/run_perf_test.sh p0
./run/run_perf_test.sh p1

# 6. 結果を確認（results/<RUN_ID>/perf_summary_<RUN_ID>.csv・report_all/index.html）
```

```powershell
# Windows
.\jmeter_api_tool.bat init
.\jmeter_api_tool.bat generate -i input\perf_api.csv -o output\perf
cd output\perf
.\run\run_perf_test.bat p0
.\run\run_perf_test.bat p1
```

- `perf_test` の部分は、設定 `output_file`（出力 JMX のファイル名）から `.jmx` を除いた名前（以下「JMX名」）です。
- 実行時の変更は JMX を修正せず、実行スクリプトの後ろに `-J名前=値` を付けるか、props/ のファイルを書き換えます（例: `./run/run_perf_test.sh p1 -JHOLD_SEC=1800`）。

---

## 3. 基本の使い方（全構成共通）

### 3.1 テンプレートの作成（init）

```bash
./jmeter_api_tool.sh init            # 既定の出力先: input/
./jmeter_api_tool.sh init -o mydir   # 出力先を指定
./jmeter_api_tool.sh init -f         # 既存のファイルを上書き
```

次の 4 ファイルが作られます（既にある場合は上書きしません）。

| ファイル | 内容 |
|---|---|
| `api_definition.xlsx` | Excel 形式のテンプレート（「API一覧」「設定」「記入方法」シート） |
| `api_definition.csv` | CSV 形式の API一覧 |
| `api_definition_settings.csv` | CSV 形式の設定 |
| `openapi_config.csv` | OpenAPI 定義から生成するときの設定（接続先・HTTP ヘッダ・アクセストークンのフォルダなど） |

テンプレートの API一覧には、perf 構成用の列（負荷区分・送信量(件/時)・集計グループ・データファイル）が含まれ、設定には `jmx_structure`・`perf_rate_per_hour` が含まれます。Excel の「API一覧」シートの「負荷区分」列には、計測 / 背景 を選べる入力規則（ドロップダウン）が設定されています。

### 3.2 入力ファイルの種類と読み込みのルール

| 入力（`-i`） | API の定義 | 設定 |
|---|---|---|
| Excel（.xlsx / .xlsm） | 「API一覧」シート（無い場合は「URL」列のある最初のシート） | `-s` で指定したファイル。指定しない場合は同じブックの「設定」シート |
| CSV（.csv） | CSV の各行 | `-s` で指定したファイル。指定しない場合は「入力ファイル名_settings.csv」（無ければすべて既定値） |
| OpenAPI（.json） | 定義の各操作（パスとメソッドの組）を 1 行 = 1 API に変換 | `-s` または「入力ファイル名_settings.csv」。接続先などは `-c`（OpenAPI 用設定ファイル）でも指定可 |

共通のルール:

- 見出し行は「URL」列を含む最初の行です。**列の順番は自由** で、使わない列は省略できます。列名には別名（例: 「送信量」「rate」）も使えます（5.2 参照）。
- 先頭の列が `#` で始まる行と空行は読み飛ばします（記入説明の行などに使えます）。
- 複数の値を書く列（ヘッダ・クエリパラメータ・抽出など）は、セル内改行（Excel では Alt + Enter）で区切ります。
- CSV の文字コードは UTF-8（BOM 付きを含む）・UTF-16（BOM 付き）・Shift_JIS を自動で判別します。
- 設定ファイルは「設定キー」「設定値」の列を使います。設定値が空欄の項目は既定値になり、知らない設定キーは警告を表示して無視します。
- .xls（旧形式）には対応していません。.xlsx で保存し直してください。

### 3.3 JMX の生成（generate）

```bash
./jmeter_api_tool.sh generate -i input/api_definition.xlsx
./jmeter_api_tool.sh generate -i input/api_definition.csv -s input/api_definition_settings.csv -o output -n my_test.jmx
```

| Linux のオプション | Windows のオプション | 説明 |
|---|---|---|
| `-i ファイル` | `-InputFile`（`-i`） | 入力ファイル（.xlsx / .csv / .json）。必須 |
| `-s ファイル` | `-SettingsFile`（`-s`） | 設定ファイル（CSV、または「設定」シートを持つ .xlsx） |
| `-o フォルダ` | `-OutDir`（`-o`） | 出力先（既定: `output`） |
| `-n ファイル名` | `-JmxName`（`-n`） | 出力する JMX のファイル名。設定 `output_file` より優先 |
| `--split` | `-Split` | API ごとに別々の JMX を出力 |
| `-f` | `-Force`（`-f`） | 既にあるサンプルデータ・perf 構成の props/・run/ を作り直す |
| `-u JMX` / `--dry-run` | `-UpdateJmx` / `-DryRun` | 既存の JMX の差分更新（standard 構成のみ） |
| `-c ファイル` ほか | `-OpenApiConfig`（`-c`）ほか | OpenAPI 定義用のオプション（`--seed` / `-Seed` など） |

- 出力する JMX のファイル名は、英数字・`_`・`-`・`.` 以外の文字を `_` に置き換えます。同じ名前の JMX がある場合は「`JMX名.jmx.日時.bak`」に退避してから作成します。
- URL・ヘッダ・ボディには `${変数名}` や JMeter の関数（例: `${__UUID()}`）を埋め込めます。

### 3.4 standard 構成の要点

standard 構成は「メイン処理」スレッドグループ 1 つに全 API を上から順に並べた JMX です。既定は 1 スレッド × 1 回で、実行時に `-JTHREADS=10 -JLOOPS=100` のように指定すると大量実行になります（総件数 = スレッド数 × ループ回数 × 有効な API 数）。前の API で抽出した値を後続の API で使うシナリオや、機能確認に向いています。詳細は manual コマンドで出力される利用方法を参照してください。

### 3.5 そのほかのコマンド

- **add-curl**: ブラウザの開発者ツールでコピーした curl コマンドなどを解析し、API一覧に 1 コマンド = 1 行で追加します（元のファイルは `.日時.bak` に退避）。perf 構成用の列は空欄で追加されるため（= 計測・既定の送信量）、必要に応じて記入してください。
- **check-data**: 各 API 数件（既定 5 件、`--calls auto` で統計検定に必要な最小件数を自動算出）のサンプル実送信、または既存結果フォルダ（`--result-dir`）のオフライン解析を基準に、未呼出の入力データ・入力ヘッダ全行の文字数・文字種・フォーマット・連番・CSV 構造の乖離検査と送信量比率検定（カイ二乗適合度検定）を行い、結果を Excel レポートに出力します。
- **linux-cmd**: 既存の JMX から `JMX名_linux_cmd.txt` を作り直します。perf 構成の JMX を指定すると、props/・run/ を使う手順と perf 構成のプロパティの説明を出力します。
- **manual**: 利用方法（xlsx / md）を出力します。
- **run**: JMeter を CLI モードで実行し、結果フォルダに JTL・ログ・HTML レポートをまとめます（perf 構成での注意は 13.5）。
- **generate -u / merge**: standard 構成の JMX 用です。perf 構成の JMX には使えません（6.6）。

---

## 4. perf 構成の考え方

### 4.1 用語

| 用語 | 意味 |
|---|---|
| 計測 API | 応答時間などを評価する対象の API（負荷区分 = 計測） |
| 背景 API（背景負荷） | 計測と同時に流し、本番のピーク時に近い混み具合を作るための API（負荷区分 = 背景） |
| 送信量（件/時） | API ごとの **100% 時** の送信件数（1 時間あたり）。3600 件/時 = 1 件/秒 |
| 負荷倍率 | 送信量に掛ける倍率。1.0 = 100%、0.1 = 10%、1.5 = 150% |
| 段階（ステージ） | 負荷倍率ごとのまとまり。`LOAD_FACTORS=1.0,1.25,1.5` なら 3 段階 |
| 区間（PHASE） | 時間の区切り。RAMP（立ち上げ）・SETTLE（安定待ち）・EVAL（評価）・TRANS（段階間の増加）・END（終了後） |
| 評価区間（EVAL） | 送信量が目標の ±許容% に収まっているかを判定する区間 |
| 集計グループ | 集計の単位（例: 送信先のサーバ群）。集計 CSV の小計・区間別レポートに使う |
| 設計応答時間 | スレッド数を決めるときに想定する応答時間（既定 3 秒） |
| 安全係数 | スレッド数に掛ける余裕（既定 1.2） |
| T0 | 試験の基準時刻（負荷倍率コントローラが最初に動いた時刻）。区間の時刻はすべて T0 からの経過秒で決まる |
| RUN_ID | 実行ごとの ID。結果ファイルの名前に付く（実行スクリプトは「パターン_日時」） |

### 4.2 実行時の全体の流れ

```text
jmeter 起動（JMX の既定値 → -q env → -q 負荷パターン → -J の順に値が決まる）
 │
 ├─ S00_準備（setUp。1 回だけ）
 │    S01 がプロパティを検証し、区間の時刻表・API ごとのスレッド数・総実行時間を計算して
 │    内部プロパティ PERF_* に登録。実行計画 perf_plan_<RUN_ID>.txt を出力
 │    └─ 入力値に誤りがあれば、全スレッド数を 0 にしてテストを停止（API は 1 件も送らない）
 │
 ├─ メインのスレッドグループ（同時に開始）
 │    ├─ C00_負荷倍率コントローラ（1 スレッド。サンプルは記録しない）
 │    │    初回: T0 を確定し、区間時刻表 perf_windows_<RUN_ID>.csv と
 │    │          区間別 HTML レポートの作成コマンド perf_report_cmds_<RUN_ID>.txt を出力
 │    │    以後: CTRL_INTERVAL_MS（既定 1 秒）ごとに現在の負荷倍率を計算して更新
 │    │    C02: C01 の後に、コンソールへ実行中の状況（[監視] の行）を表示（API 別の Active スレッド数とその推移・
 │    │         定常状態への移行（★）など。13.2）。表示だけの要素で、負荷の制御には関わらない
 │    ├─ TG_APIxx_…（API ごと）
 │    │    スレッドを Ramp-Up 秒かけて順に起動し、総実行時間が過ぎるまで送信。
 │    │    各スレッドは定スループットタイマーで「送信量 × 負荷倍率 ÷ スレッド数」のペースを守る
 │    └─ TG_M00_…（連続実行モード。MEAS_MODE=chain のときだけスレッドが起動）
 │
 │    すべてのサンプルに対して:
 │      共通_集計タグ付与 → API_ID / CONTAINER / CATEGORY / STAGE_NO / PHASE / TARGET_FACTOR を設定
 │      共通_API別・ステージ別集計 → 件数・エラー・応答時間の分布をメモリ上で集計
 │
 └─ Z00_後処理（tearDown。API のスレッドグループの終了後に 1 回だけ）
      Z01 が集計 CSV（perf_summary / perf_minutely）を出力し、評価区間を判定して jmeter.log に結果を出力
```

### 4.3 perf 構成で変わらないこと

URL・メソッド・ヘッダ・ボディの扱い、抽出・検証・前処理 / 後処理スクリプト、アクセストークンの読み込み、CSV / Excel データ、連番・乱数・共通前処理 / 後処理などは、standard 構成と同じ仕組みで生成されます（置かれる場所がスレッドグループごとになる点が異なります。7.6 参照）。

---

## 5. 入力の準備（perf 構成）

### 5.1 設定（「設定」シート / 設定 CSV）

perf 構成にするには、設定 `jmx_structure` を `perf` にします。そのほかの設定の扱いは次のとおりです。

| 設定キー | 既定値 | perf 構成での扱い |
|---|---|---|
| `jmx_structure` | standard | `perf` にすると perf 構成で生成。`perf_manual` にすると、定常稼働への移行を人が判断する perf 構成で生成（13.8） |
| `perf_rate_per_hour` | 3600 | API一覧の「送信量(件/時)」が空欄の API に使う 100% 時の送信量（整数。0 以上） |
| `test_plan_name` | APIテスト | テストプラン名。HTML レポートのタイトル（props の `jmeter.reportgenerator.report_title`）にも使う |
| `output_file` | api_test.jmx | JMX のファイル名。`.jmx` を除いた「JMX名」が props/・run/ のファイル名に付く |
| `base_url` | （空欄） | standard と同じ（「/」で始まる URL の先頭に付ける） |
| `content_encoding` | UTF-8 | HTTP リクエスト初期値の文字コード |
| `threads` / `ramp_up` / `loops` / `duration` | — | **使わない**（スレッド数・時間は負荷パターンから実行時に計算） |
| `throughput_timer` / `throughput_per_min` | — | **使わない**（API ごとの定スループットタイマーで制御） |
| `debug_sampler` | — | **使わない**（生成しない） |
| `on_sample_error` | continue | 各 API のスレッドグループのエラー時の動作。`stopthread` はスレッドが減って送信量が下がり、`stoptest` / `stoptestnow` は 1 件のエラーで試験全体が止まるため、通常は `continue` |
| `http_defaults` | ON | HTTP リクエスト初期値（実装 HttpClient4・接続 / 応答タイムアウト）。OFF にすると props にタイムアウトの行が出ない |
| `connect_timeout` / `response_timeout` | 10000 / 30000 | タイムアウトの既定値（ms）。実行時は `CONNECT_TIMEOUT` / `RESPONSE_TIMEOUT` で変更 |
| `common_headers` | （空欄） | 全 API に付けるヘッダ（テストプラン直下に置くため、全スレッドグループの API に付く） |
| `access_token_dir` / `access_token_file` | （空欄）/ access_token.txt | 指定するとスレッドグループごとに「アクセストークン読込」を置き、共通ヘッダに `Authorization: Bearer ${ACCESS_TOKEN}` を付ける |
| `follow_redirects` / `keep_alive` | true / true | HTTP リクエストの設定（standard と同じ）。3xx を異常として検出したい場合は `follow_redirects` を false |
| `default_wait_ms`・API一覧の「待機時間(ms)」 | 0 | 待機タイマー（Constant Timer）は **無効の状態で生成**（送信量の制御を妨げるため） |
| `cookie_manager` ほか | ON | クッキー管理はテストプラン直下に置く（全スレッドグループに適用） |
| `user_variables` | （空欄） | 共通変数。値に `$` `{` `}` `(` `)` を含まないものは `${__P(名前,値)}` 形式になり、props/ にも出力される（含むものは JMX に固定値として書かれ、`-J` では変更できない） |
| `counter` ほか | ON | 連番。**スレッドグループごと** に置く（番号はスレッドグループ内で一意。API 間では重複する。`counter_per_thread=true` の場合はスレッドごと） |
| `random_variable` ほか | ON | 乱数。スレッドグループごとに置く |
| `csv_data` ほか | ON | 共通の CSV データ読込。スレッドグループごとに置く（既定の `csv_share_mode=all` では、行を全スレッドで共有して順に払い出し） |
| `excel_data` ほか | ON | Excel データ。setUp で読み込み、スレッドグループごとに行取得を置く（行は全スレッドで共有） |
| `setup_teardown` | ON | standard と同じテスト開始・終了処理を、S00 / Z00 とは別の setUp / tearDown に生成 |
| `common_preprocessor` / `common_postprocessor` | ON | スレッドグループごとに置く |
| `result_dir` | ~/result | 実行計画・集計 CSV などの出力先（`RESULT_DIR`）の既定値。`~/` は JMX のフォルダ。実行スクリプトは常に `results/<RUN_ID>` を指定 |
| `view_results_tree` / `summary_report` / `aggregate_report` | ON | **無効の状態で生成**（GUI で確認するときだけ有効にする）。OFF なら生成しない |
| `jtl_writer` | ON | 無効の状態で生成（JTL は実行時の `-l` で出力） |
| `error_writer` | ON | 設定どおり（ON = 有効）。失敗したリクエストだけを `RESULT_DIR/error_detail.xml` に出力 |
| `result_log` | ON | 無効の状態で生成（1 件ごとのファイル書き込みが負荷試験の妨げになるため） |
| `warmup_target_file` / `warmup_request_file` | （空欄） | 開始前のウォームアップ（12.7）。対象の一覧ファイル（例: `warmup/JMX名_targets.txt`）/ HTTP チェックのリクエストファイル（例: `warmup/requests.txt`）。`props/JMX名_env.properties` の `WARMUP_TARGET_FILE` / `WARMUP_REQUEST_FILE` に出力（空欄時は `#` 付きの記入例）。どちらかを記入すると、実行スクリプトが開始の確認の後、JMeter の前にウォームアップを実行し、RESULT: OK の場合だけ開始する（両方とも空欄 = 実行しない。`--no-warmup` で実行しない） |
| `jmeter_home` / `java_home` / `path` / `heap` | （空欄） | 実行環境（環境変数）の設定。`props/JMX名_env.properties` の `JMETER_HOME` / `JAVA_HOME` / `ENV_PATH` / `HEAP` に出力（空欄時は `#` コメントアウト）され、`run/run_JMX名.*` 起動時に自動適用される（`JAVA_HOME` 未設定時は既存環境の `JAVA_HOME` を利用） |

- 生成時に `threads` などの使わない設定が既定値と違う場合や、`throughput_timer` / `debug_sampler` が ON の場合は、「perf 構成では使いません」と案内が表示されます（エラーにはなりません）。
- 数値の設定が数値でない・範囲外の場合は、警告を表示して既定値を使います。`perf_rate_per_hour` は整数で記入してください（小数は既定値に戻ります）。
- API ごとにリクエストごとに変わるヘッダや複数パターンのリクエストボディを比率で送り分けたい場合は、Excel の「ヘッダデータ」「入力パターン」シート（CSV の場合は `入力ファイル名_headers.csv` / `_patterns.csv`）も併用できます（`APIxx_HEADER_FILE` / `APIxx_DATA_FILE_1`～`N` として `props/JMX名_env.properties` に出力されます）。「入力パターン」の「ヘッダデータファイル」列を使うと、User-ID などの可変ヘッダも送信量比率ごとのデータファイルで管理できます（データファイルと同じ CSV なら同じ行から、別の CSV なら `APIxx_HEADER_FILE_1`～`N` として出力）。両シートの「指定文字列」「開始番号」「終了番号」列を記入すると、generate がヘッダの CSV を作るときに、その値を連番（例: `USER` / `0001` / `1000` → `USER0001`～`USER1000` の 1,000 行。最大 100,000 行）で書き出します（既にある CSV は変更しません。STb4 の記入例は User-ID を連番で作成）。実行時に User-ID などの可変ヘッダ CSV をフォルダごと切り替える場合は `-JHEADER_DATA_DIR=フォルダ` を 1 つ指定します（ファイル名は定義のパスのまま。11.2 の `HEADER_DATA_DIR`）。

### 5.2 API一覧の perf 用の列

| 列名（別名） | 記入する値 | 空欄のとき | 不正な値のとき |
|---|---|---|---|
| **負荷区分**（区分 / category / 計測/背景） | `計測` または `背景` | 計測 | 警告を表示して「計測」として扱う |
| **送信量(件/時)**（送信量 / 件/時 / rate / rate_ph） | 100% 時の 1 時間あたりの件数。0 以上の半角数字（整数 15 桁・小数 6 桁まで）。`0` = 送信しない | 設定 `perf_rate_per_hour` | 警告を表示して `perf_rate_per_hour` を使う |
| **集計グループ**（グループ / group / container など） | 英数字・`_`・`-` で 32 文字まで | なし | 警告を表示して「なし」として扱う |
| **データファイル**（テストデータ / data_file） | この API だけで読み込むテストデータのパス（JMX のフォルダからの相対パス、または絶対パス） | なし | — （生成時にファイルが無ければひな形を作成し、あれば形式を確認して誤りを警告） |

負荷区分は表記ゆれを吸収します（全角・半角、大文字・小文字、空白の違いは同じとみなします）。

| 区分 | 受け付ける値 |
|---|---|
| 計測 | （空欄）・計測・計測対象・計測API・M・meas・measure・measurement |
| 背景 | 背景・背景負荷・背景API・B・bg・background |

送信量の注意:

- 桁区切りのカンマ（`36,000`）、指数表記（`1e3`）、負の数、全角数字は使えません（警告のうえ既定値になります）。
- 先頭の 0 と小数部の末尾の 0 は取り除いて JMX に書きます（例: `007.50` → `7.5`）。
- 件/秒からの換算は「件/秒 × 3600」です（例: 10 件/s → 36000 件/時、0.1 件/s → 360 件/時）。
- 実行時は API ごとに `-JAPIxx_RATE_PH=値` で変更できます（11 章）。

standard 構成では、これらの列は使いません（記入されていると、生成時に「standard 構成のため使いません」と案内が表示されます）。

### 5.3 そのほかの列の扱い

| 列 | perf 構成での扱い |
|---|---|
| No | API の番号（APIxx）。プロパティ名（`APIxx_RATE_PH` など）・名前に使う（5.4） |
| 有効 | `N` にすると、その API のスレッドグループごと無効の状態で生成し、送信量 0 として扱う |
| API名 | 名前に使う。空欄の場合は「メソッド パス」 |
| メソッド / URL / クエリパラメータ / ヘッダ / ボディ形式 / リクエストボディ | standard 構成と同じ |
| 待機時間(ms) | 待機タイマーを **無効の状態** で生成（連続実行モードの API 間の待ち時間は `CHAIN_GAP_MS` で指定） |
| 期待ステータス | standard と同じ API ごとの検証に加え、全 API に「共通_応答コード検証（2xx以外はエラー）」が適用される。2xx 以外を期待する API があると生成時に警告 |
| 応答検証文字列 / 応答時間上限(ms) | standard と同じ（検証に失敗したサンプルはエラー件数に計上） |
| 正規表現抽出 / JSON抽出 | 同じスレッドグループの中でだけ使える。API 間で値を受け渡す場合は連続実行モード（10 章） |
| 前処理スクリプト / 後処理スクリプト | standard と同じ |
| 備考 | HTTP リクエストのコメント欄に設定 |

### 5.4 API の番号と名前の付け方

| 項目 | 規則 | 例 |
|---|---|---|
| API の番号（APIxx） | No が数字（6 桁まで）なら `API` + 2 桁以上の番号、数字以外なら `API_` + No（英数字以外は `_`）、空欄なら行の順番 | No `1` → `API01`、`120` → `API120`、`A-1` → `API_A_1` |
| HTTP リクエストの名前（JTL・レポートのラベル） | `番号_集計グループ_区分_API名`（集計グループが無い場合は `番号_区分_API名`） | `API01_APP1_計測_商品検索` |
| スレッドグループの名前 | `TG_番号_区分_API名[集計グループ]` | `TG_API01_計測_商品検索[APP1]` |
| API ごとのプロパティ | `番号_RATE_PH`・`番号_THREADS`・`番号_DATA_FILE` | `API01_RATE_PH` |

- No は重複させないでください（生成時に警告が表示されます）。重複すると、プロパティ名や集計が API ごとに分かれなくなります。
- 集計は HTTP リクエストの名前で API を判別します。JMeter GUI で名前を変えた場合も、名前が `APIxx_` で始まっていれば同じ API として集計されます。

### 5.5 記入例

計測 API 2 件・背景 API 3 件、集計グループ 2 つ（APP1 / APP2）の例です。

API一覧（CSV。列の順番は自由・使わない列は省略可）:

```csv
No,有効,API名,メソッド,URL,ボディ形式,リクエストボディ,期待ステータス,負荷区分,送信量(件/時),集計グループ,データファイル,備考
1,Y,商品検索,POST,${APP1_PROTOCOL}://${APP1_HOST}:${APP1_PORT}/api/v1/items/search,json,${M01_BODY},,計測,36000,APP1,data/M01_items_search.tsv,計測対象
2,Y,注文登録,POST,${APP1_PROTOCOL}://${APP1_HOST}:${APP1_PORT}/api/v1/orders,json,${M02_BODY},,計測,18000,APP1,data/M02_orders.tsv,計測対象
3,Y,在庫照会,POST,${APP1_PROTOCOL}://${APP1_HOST}:${APP1_PORT}/api/v1/stocks/query,json,${B01_BODY},,背景,7200,APP1,data/B01_stocks.tsv,背景負荷
4,Y,会員情報照会,GET,"https://app2.example.local/api/v1/members?id=${__Random(1,9999,)}",,,,背景,3600,APP2,,背景負荷
5,Y,ポイント照会,GET,https://app2.example.local/api/v1/points,,,,背景,360,APP2,,背景負荷
```

設定（CSV。ファイル名を「API一覧のファイル名_settings.csv」にすると自動で読み込まれます）:

```csv
設定キー,設定項目,設定値,説明
test_plan_name,テストプラン名,性能試験サンプル,
output_file,出力JMXファイル名,perf_test.jmx,
jmx_structure,JMXの構成,perf,
connect_timeout,接続タイムアウト(ms),5000,
response_timeout,応答タイムアウト(ms),30000,
common_headers,共通ヘッダ,"Content-Type: application/json; charset=UTF-8
Accept: application/json",
follow_redirects,リダイレクト追従,false,
user_variables,共通変数,"APP1_PROTOCOL=https
APP1_HOST=app1.example.local
APP1_PORT=443",
cookie_manager,クッキー管理,OFF,
counter,連番,OFF,
random_variable,乱数,OFF,
csv_data,CSVデータ読込,OFF,
excel_data,Excelデータ読込,OFF,
setup_teardown,開始・終了処理,OFF,
common_preprocessor,共通前処理,OFF,
common_postprocessor,共通後処理,OFF,
result_dir,結果出力フォルダ,results,
jtl_writer,JTL出力(全件),OFF,
result_log,結果ログ出力,OFF,
```

この例のポイント:

- API01～03 の接続先は共通変数（`APP1_PROTOCOL` / `APP1_HOST` / `APP1_PORT`）で書いているため、props/ の値や `-J` で切り替えられます。API04・05 は URL にホスト名を直接書いているため、接続先の変数 `PROTOCOL` / `HOST` / `PORT` が自動で作られます（5.8）。
- 値に `,` を含むセル（例: `${__Random(1,9999,)}`）は、CSV では `"…"` で囲みます。
- 使わない要素（クッキー管理・連番・CSV / Excel データなど）を OFF にすると、JMX が簡潔になります。
- 計測 API が 2 件あるため、連続実行モード（TG_M00）も生成されます（MEAS_MODE=chain のときだけ起動）。

### 5.6 テストデータファイル（データファイル列）

API ごとに、その API のスレッドグループだけで読み込むテストデータを指定できます。リクエストボディなどで `${変数名}` として参照します。リクエストボディに `${変数名}` があれば、その変数名を CSV / TSV の 1 行目の項目名に使い、固定値は保持します（例: `{"id":"${ITEM_ID}","qty":2}` → ヘッダ `ITEM_ID`、qty は 2 のまま）。同じ変数は 1 列にまとめます。変数指定が無いボディに記入した値は、ボディ形式（json / xml / form / multipart / raw）に従って項目ごとの変数（`APIxx_項目名`。JSON の配列の要素などは `_1`・`_2`… の連番。例: items の 1 つ目の code → `API01_items_1_code`）にして、JMX から参照します（詳しくは利用方法の「リクエストボディの値とデータファイル」）。

| 項目 | 内容 |
|---|---|
| 1 行目 | 変数名（列の名前）。2 行目以降が 1 リクエスト分のデータ |
| 区切り | 拡張子が `.tsv` ならタブ区切り・引用符の解釈なし（JSON の本文をそのまま 1 行で書ける）。それ以外はカンマ区切り・引用符（`"`）の解釈あり |
| 文字コード | UTF-8（BOM なしを推奨） |
| 読み方 | 1 反復（= 1 リクエスト）で 1 行を読み、最終行の次は先頭に戻る。全スレッドで共有して上から順に払い出す |
| パス | JMX のフォルダからの相対パス、または絶対パス。実行時は `-JAPIxx_DATA_FILE=パス` で変更可 |
| 生成時の確認 | ファイルが無い場合は作成。リクエストボディに変数指定が無く、変換できる値がある API は、1 行目 = API が参照する変数名とリクエストボディの項目の変数名、2 行目 = 記入した値（初期データ 1 行）。無い API はひな形（1 行目 = API が参照する変数名、仮のデータ 5 行）。ある場合は内容を変えずに、JMeter が読める形式か（文字コード・変数名・空行・列の数・引用符）を確認して警告（生成は続行）。リクエストボディの項目の変数が 1 行目に無い場合は、その項目を記入した値のまま送信して警告 |

TSV の例（`data/M01_items_search.tsv`。変数 `M01_BODY` を 1 列だけ持つ）:

```text
M01_BODY
{"keyword":"desk","page":1}
{"keyword":"chair","page":1}
{"keyword":"lamp","page":2}
```

複数列の例（列の区切りはタブ）:

```text
ITEM_ID	QTY
A001	1
A002	3
```

- データファイルが無い場合に作成するのは、リクエストボディに記入した値の初期データ 1 行（変数指定が無く、変換できる値がある API）か、仮のデータのひな形です（3 行目以降にテストデータを追加するか、2 行目以降を実際のテストデータに書き換えてください）。行数は「試験中に同じデータを何回使ってよいか」を考えて用意してください（最終行の次は先頭に戻ります）。
- 日本語・ドット・ハイフンを含む変数名もそのまま使います。共通変数・連番・抽出値など、ほかで値を設定する変数は列に追加しません。JMeter の関数は変数指定に数えません。
- 同じファイルを指定した各 API のボディの変数は、重複なくヘッダにまとめます。
- 同じデータファイルを複数の API で指定すると、それらの API で 1 本の読み取り位置を共有します。
- 変数名がほかの変数（共通変数・CSV データの列など）と重ならないようにしてください。

### 5.7 OpenAPI 定義から perf 構成を作る場合

OpenAPI 定義（.json）から生成する場合も、設定ファイルで `jmx_structure` を `perf` にすれば perf 構成になります。

```bash
./jmeter_api_tool.sh generate -i openapi.json -s perf_settings.csv -c input/openapi_config.csv -o output/perf
```

- OpenAPI 定義には perf 用の列が無いため、すべての API が **計測**・送信量は設定 `perf_rate_per_hour`・集計グループなし・データファイルなしになります。
- API が 2 件以上ある場合は、すべて計測 API のため、連続実行モード（TG_M00）も生成されます。
- API ごとの送信量は、実行時に `-JAPIxx_RATE_PH` で指定するか、props/JMX名_env.properties のコメント（`#APIxx_RATE_PH=…`）を外して書き換えます。区分・集計グループを付けたい場合は、Excel / CSV の API一覧で作成してください。

### 5.8 接続先の書き方

| URL の書き方 | 作られる変数 | 変更方法 |
|---|---|---|
| ホスト名を直接書く（`https://app2.example.local/...`） | `PROTOCOL` / `HOST` / `PORT`（2 つ目以降の接続先は `_2`、`_3` …） | props の値、または `-JHOST=…` など |
| 共通変数で書く（`${APP1_PROTOCOL}://${APP1_HOST}:${APP1_PORT}/...`） | 設定 `user_variables` の変数 | props の値、または `-JAPP1_HOST=…` など |

- URL にポート番号が無い場合、`PORT` は空欄になります（http は 80、https は 443 で接続）。
- 送信先のサーバ群ごとに共通変数を分けておくと、集計グループと対応させやすく、環境の切り替えも props だけで済みます。

---

## 6. JMX の生成（perf 構成）

### 6.1 コマンド

```bash
./jmeter_api_tool.sh generate -i input/perf_api.csv -o output/perf
./jmeter_api_tool.sh generate -i input/perf_api.xlsx -o output/perf          # Excel（「設定」シートを使用）
./jmeter_api_tool.sh generate -i input/perf_api.csv -o output/perf --split   # API ごとに JMX を出力
./jmeter_api_tool.sh generate -i input/perf_api.csv -o output/perf -f        # props/・run/ を作り直す
```

```powershell
.\jmeter_api_tool.bat generate -i input\perf_api.csv -o output\perf
.\jmeter_api_tool.bat generate -i input\perf_api.csv -o output\perf -Split
.\jmeter_api_tool.bat generate -i input\perf_api.csv -o output\perf -Force
```

### 6.2 生成されるファイル

```text
output/perf/                        ← JMX のフォルダ（実行時の基準）
├─ perf_test.jmx                    テスト計画
├─ perf_test_linux_cmd.txt          Linux サーバでの実行手順・プロパティの説明
├─ perf_test_windows_cmd.txt        Windows Server での配置・実行手順・プロパティの説明
├─ props/
│   ├─ perf_test_env.properties     環境・出力設定（接続先・データ・送信量・スレッド数の算出・判定・実行環境（環境変数）・JTL の形式など）
│   ├─ perf_test_p0_smoke.properties    負荷パターン P0（疎通確認）
│   ├─ perf_test_p1_peak.properties     負荷パターン P1（ピーク負荷）
│   ├─ perf_test_p2_longrun.properties  負荷パターン P2（ロングラン）
│   └─ perf_test_p3_step.properties     負荷パターン P3（段階増加）
├─ run/
│   ├─ run_perf_test.sh             実行スクリプト（Linux）
│   ├─ run_perf_test.bat            実行スクリプト（Windows 起動ファイル）
│   └─ run_perf_test.ps1            実行スクリプト（Windows PowerShell 本体）
├─ warmup/
│   ├─ warmup.sh / warmup.bat / warmup.ps1   ウォームアップスクリプト（名前解決・TCP 接続確認）
│   └─ perf_test_targets.txt        JMX の接続先から生成したウォームアップ対象一覧
└─ data/                            テストデータ（データファイル列のファイル。無い場合はひな形を作成）
```

- 差分更新用の基準ファイル（`JMX名.jmx.base.json`）は作りません（perf 構成は差分更新の対象外のため）。
- 設定 `csv_data` / `excel_data` が OFF でなく、ファイルのパスが既定値（`data/testdata.csv` / `data/testdata.xlsx`）の場合は、standard 構成と同じくサンプルデータが無ければ作成します。

### 6.3 上書き・退避のルール

| ファイル | 既にある場合 |
|---|---|
| JMX | 「`JMX名.jmx.日時.bak`」に退避してから新しい JMX を作成 |
| `JMX名_linux_cmd.txt` / `JMX名_windows_cmd.txt` | 作り直す |
| `props/`・`run/`・`warmup/` | **上書きしない**（接続先などを書き換えて使うため）。`-f` / `-Force` を付けると作り直す |

- `-f` / `-Force` で作り直すときは、`props/`・`run/`・`warmup/` のファイルを **退避せずに上書き** します。接続先やウォームアップ対象一覧などを書き換えている場合は、先に控えておいてください。
- API一覧を変えて生成し直したときも props/ は更新されません。API を追加・削除・並べ替えた場合は、props/JMX名_env.properties の API ごとの行（データファイルなど）が合っているか確認してください（JMX には API一覧の値が既定値として入っているため、props に書いていない項目は JMX の値が使われます）。

### 6.4 生成時に表示されるメッセージ

| 表示 | 意味・対処 |
|---|---|
| `[INFO] JMX の構成: perf（… API ごとのスレッドグループ N 件 …）` | perf 構成で生成している |
| `[INFO] perf 構成では、設定 threads / ramp_up / loops / duration / throughput_timer / debug_sampler は使いません …` | それらの設定は無視される（負荷パターンから計算） |
| `[INFO] perf 構成では、待機時間（Constant Timer）は … 無効の状態で生成します: APIxx …` | 待機時間を記入した API の待機タイマーは無効 |
| `[WARN] perf 構成では「共通_応答コード検証（2xx以外はエラー）」が全 API に適用されます …` | 期待ステータスに 2xx 以外を書いた API がある。JMeter で共通の検証を無効化するか、期待ステータスを見直す |
| `[INFO] 計測 API が 2 件以上のため、連続実行モードのスレッドグループ（M00）を作成します …` | MEAS_MODE=chain のときだけ起動する TG_M00 を作った |
| `[INFO] perf 構成では API ごとにスレッドグループが分かれるため、抽出した値（…）はほかの API で使えません …` | 抽出した値をほかの API で使う場合は、負荷区分を計測にして MEAS_MODE=chain で実行 |
| `[WARN] データファイル パス（APIxx）: …` | JMeter が正しく読めない形式（文字コード・変数名・空行・列の数・引用符など）。表示に従って直す（ファイルが無い場合は警告せず、ひな形を作成して「データファイルが無いため、テストデータのひな形を作成しました」と表示する） |
| `[WARN] n行目（APIxx）: 負荷区分「…」は 計測 / 背景 で記入してください（計測として扱います）` | 負荷区分の値を直す |
| `[WARN] … 送信量(件/時)「…」は 0 以上の数値 … で記入してください（設定 perf_rate_per_hour を使います）` | 送信量の値を直す |
| `[WARN] … 集計グループ「…」は英数字・_・- の 32 文字以内で記入してください（なしとして扱います）` | 集計グループの値を直す |
| `[INFO] perf 構成のファイルを作成しました: props/…, run/…` | props/・run/ を作成した |
| `[INFO] perf 構成のファイルは既にあるため作成しません（作り直す場合は -f / -Force）: …` | 既存の props/・run/ を残した |

生成の最後には、次の手順として「`cd "JMX のフォルダ" && ./run/run_JMX名.sh p0（疎通確認）→ p1 / p2 / p3`」が表示されます。

### 6.5 `--split`（API ごとの JMX）

`--split` / `-Split` を付けると、API ごとに perf 構成の JMX を出力します。

- ファイル名は `JMX名_APIxx.jmx`、テストプラン名は「テストプラン名 - APIxx_API名」です。
- props/・run/ も JMX ごとに出力します（例: `props/perf_test_API01_env.properties`、`run/run_perf_test_API01.sh`）。
- 1 つの JMX に API が 1 件だけのため、連続実行モード（TG_M00）は作られません。

### 6.6 対象外の操作（generate -u・merge）

| 操作 | 結果 |
|---|---|
| perf 構成の JMX を `generate -u` で更新 | エラー（「perf 構成 … の JMX のため、-u（-UpdateJmx）では更新できません。generate で生成し直してください」） |
| 設定 `jmx_structure=perf` で standard の JMX を `generate -u` | エラー（構成が変わるため） |
| perf 構成の JMX を merge（マージ先・追加する JMX のどちらでも） | エラー（「… merge できません。API一覧（Excel / CSV）に API を追加して、generate で生成し直してください」） |

API一覧を変えた場合は generate で生成し直します（props/・run/ は上書きされないため、書き換えた接続先などは残ります）。

---

## 7. 生成される JMX の構成

### 7.1 全体のツリー

5.5 の記入例から生成した JMX の構成です（使わない要素を OFF にした場合）。

```text
テストプラン「性能試験サンプル」（tearDown_on_shutdown = true）
├─ [必須] 共通変数 (User Defined Variables)
├─ [任意] HTTPリクエスト初期値 (HTTP Request Defaults)          ← HttpClient4・タイムアウト
├─ [任意] 共通ヘッダ (HTTP Header Manager)
├─ 任意_トレース用ヘッダ（既定は無効）
├─ 共通_応答コード検証（2xx以外はエラー）                        ← Response Assertion
├─ 任意_業務結果コード検証（要仕様確認・既定は無効）              ← JSON Assertion
├─ 共通_集計タグ付与（API_ID/CONTAINER/STAGE等）                 ← JSR223 PostProcessor（T01）
├─ 共通_API別・ステージ別集計（tearDownでCSV出力）               ← JSR223 Listener（L01）
├─ 任意_デバッグログ（-JDEBUG_LOG指定時のみ・1リクエスト1行）    ← JSR223 Listener（D01）
├─ S00_準備（負荷パターン計算・入力検証）                         ← setUp Thread Group
│   └─ S01_初期化（サンプル記録なし）                             ← Flow Control Action
│       └─ S01_負荷パターン計算・スレッド数算出                   ← JSR223 PreProcessor
├─ C00_負荷倍率コントローラ（サンプル記録なし）                   ← Thread Group（1 スレッド）
│   └─ C01_更新周期の待機（サンプル記録なし）
│       ├─ C01_負荷倍率・ステージ更新
│       └─ C02_実行中の状況表示（API別Activeスレッド数・定常状態への移行）   ← コンソールの [監視] の行（13.2）
├─ TG_API01_計測_商品検索[APP1]                                   ← Thread Group（API ごと）
│   ├─ API01_テストデータ                                         ← CSV Data Set Config
│   └─ API01_APP1_計測_商品検索                                   ← HTTP Request
│       └─ API01_送信量制御（定スループットタイマー）
├─ TG_API02_計測_注文登録[APP1]
│   ├─ API02_テストデータ
│   └─ API02_APP1_計測_注文登録
│       └─ API02_送信量制御（定スループットタイマー）
├─ TG_M00_計測_連続実行モード[APP1]（MEAS_MODE=chain時のみ起動）
│   ├─ M00_テストデータ（API01） / M00_テストデータ（API02）
│   ├─ API01_APP1_計測_商品検索
│   │   └─ M00_送信量制御（1反復＝2API）
│   └─ API02_APP1_計測_注文登録
│       └─ M00_連続実行の間隔（CHAIN_GAP_MS）                     ← Constant Timer
├─ TG_API03_背景_在庫照会[APP1] / TG_API04_背景_会員情報照会[APP2] / TG_API05_背景_ポイント照会[APP2]
├─ Z00_後処理（集計CSV出力）                                      ← tearDown Thread Group
│   └─ Z01_集計出力（サンプル記録なし）
│       └─ Z01_API別・グループ別集計CSVの出力
├─ [任意] 結果ツリー / 集計レポート / 統計レポート                ← 無効
├─ [任意] エラー詳細出力 XML (Simple Data Writer)                 ← 有効
└─ 任意_リアルタイム監視（…既定は無効）                            ← Backend Listener（無効）
```

設定で ON にした要素があると、次の要素が加わります。

- テストプラン直下: `[任意] クッキー管理`、`[任意] 事前処理 (setUp Thread Group)`（テスト開始処理・Excel データ読込）、`[任意] 事後処理 (tearDown Thread Group)`（テスト終了処理）、無効の `[任意] JTL出力 全件`・`[任意] 結果ログ出力`。
- 各 API のスレッドグループ: 連番・乱数・CSV データ読込・Excel データ行取得・アクセストークン読込・共通前処理・共通後処理（7.6）。
- 各 HTTP リクエストの配下: API ごとのヘッダ・待機（無効）・前処理・抽出・後処理・検証（standard と同じ）。

### 7.2 テストプラン直下の要素

| 要素 | 役割 |
|---|---|
| テストプラン | `tearDown_on_shutdown = true`（shutdown で停止した場合も、API のスレッドグループの終了後に Z00 などの tearDown を実行）。スレッドグループは同時に実行 |
| [必須] 共通変数 | 接続先・共通変数・`RESULT_DIR`・`RUN_ID`・`JTL_FILE`、性能試験のパラメータ（`PATTERN` など）、API ごとの `APIxx_THREADS`・`APIxx_RATE_PH`（計測 API が 2 件以上なら `M00_THREADS`）。値は（固定値の共通変数を除き）`${__P(名前,既定値)}` 形式 |
| [任意] HTTPリクエスト初期値 | 文字コード、HTTP の実装（HttpClient4）、`CONNECT_TIMEOUT` / `RESPONSE_TIMEOUT` |
| [任意] 共通ヘッダ | 設定 `common_headers`（アクセストークンを使う場合は `Authorization: Bearer ${ACCESS_TOKEN}` も）。全 API に付く（同じ名前のヘッダは API 側が優先） |
| 任意_トレース用ヘッダ（既定は無効） | 有効にすると `X-Test-Run-Id: ${RUN_ID}` と `X-Request-Id: ${__UUID()}` を全 API に付ける（サーバ側のログで試験の通信を識別したい場合。受け入れ可否はサーバ側の担当者に確認） |
| 共通_応答コード検証（2xx以外はエラー） | 全サンプルの応答コードが `2\d\d` に一致することを検証（不一致は「HTTPステータスが2xx以外」）。タイムアウト・接続エラーもエラー件数に計上される |
| 任意_業務結果コード検証（要仕様確認・既定は無効） | HTTP 200 でも業務エラーを返す API 用。応答 JSON の `$.resultCode` が `0` であることを検証（パス・期待値は API の仕様に合わせて変更してから有効にする） |
| 共通_集計タグ付与 | サンプルごとに、名前と送信開始時刻から `API_ID`・`CONTAINER`・`CATEGORY`・`STAGE_NO`・`PHASE`・`TARGET_FACTOR` を変数に設定（JTL の追加列。14.7） |
| 共通_API別・ステージ別集計 | API × 段階 × 区間ごとに、件数・エラー件数・応答時間（合計・最小・最大・分布）・Latency・Connect をメモリ上で集計し、API ごとの 1 分ごとの件数も数える。出力は Z01 |
| 任意_デバッグログ | デバッグモード（実行スクリプトの `--debug`。プロパティ `DEBUG_LOG`）の場合だけ、HTTP リクエストの応答ごとに、送信時刻・送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダ（エラー時はエラー詳細も）を 1 行ずつ書き出す（14.12）。`DEBUG_LOG` が空（本番モード。既定）の場合は何もしない |

### 7.3 制御用のスレッドグループ（S00 / C00 / Z00）

| スレッドグループ | 設定 | 役割 |
|---|---|---|
| S00_準備（setUp） | 1 スレッド・1 回。エラー時は即時停止 | S01 がプロパティを読み取って検証し、区間・スレッド数・総実行時間を計算して `PERF_*` に登録。実行計画を出力。入力誤りがあれば API を送らずに停止。前回の `PERF_*` は最初に消去する（GUI で続けて実行しても前回の値を引き継がない） |
| C00_負荷倍率コントローラ | スレッド数 `PERF_CTRL_TH`（正常時 1）・持続時間 = 総実行時間・ループ無限 | 初回に T0 を確定して区間時刻表・区間別レポートの作成コマンドを出力。以後 `CTRL_INTERVAL_MS` ごとに負荷倍率（計測 / 背景）を更新。区間が変わったときと 1 分ごとに jmeter.log に経過を出力。C01 の後に C02 が、コンソールに実行中の状況（API 別の Active スレッド数・起動待ち・終了・送信量、全スレッドの起動・定常状態への移行（★）など。13.2）を表示する。API は送らない |
| Z00_後処理（tearDown） | 1 スレッド・1 回 | Z01 が集計 CSV を出力し、評価区間の送信量を判定して jmeter.log に結果を出力 |

S01・C01・C02・Z01 は「フロー制御アクション（Flow Control Action）」の配下の JSR223 PreProcessor として置かれています。フロー制御アクションは結果を記録しないため、制御用の処理が JTL・HTML レポートに混ざりません。

perf_manual 構成（13.8）では、C01 が `C01_負荷倍率・ステージ更新・定常稼働の指示の受け付け`、C02 が `C02_実行中の状況表示（API別Activeスレッド数の推移・立ち上がりの判定）` になります。スレッドグループの持続時間は、上限の「Ramp-Up ＋ 指示を待つ上限 ＋ 指示の後の時間 ＋ 30 秒」で始まり、C01 が定常稼働の指示を受け付けると、区間を確定して各スレッドの終了時刻を設定し直します。

### 7.4 API ごとのスレッドグループ（TG_APIxx）

| 項目 | 値 |
|---|---|
| 名前 | `TG_番号_区分_API名[集計グループ]` |
| 有効 / 無効 | API一覧の「有効」に従う |
| スレッド数 | `${__P(PERF_TH_APIxx,0)}`（S01 が計算して設定） |
| Ramp-Up 期間 | `${__P(PERF_RAMPUP_SEC,0)}` |
| ループ回数 | 無限（-1） |
| スケジューラ | 有効。持続時間 `${__P(PERF_TOTAL_SEC,1)}`・起動遅延 0 |
| エラー時の動作 | 設定 `on_sample_error`（既定 continue） |
| 配下 | 共通の要素（7.6）→ `APIxx_テストデータ`（データファイルを指定した場合）→ HTTP リクエスト |
| HTTP リクエストの配下 | API ごとのヘッダ（ある場合）の次に `APIxx_送信量制御（定スループットタイマー）`、続いて standard と同じ待機（無効）・前処理・抽出・後処理・検証 |

スレッド数・Ramp-Up・持続時間の欄は S01 が計算した値を参照する式です。**JMeter GUI で数値に書き換えないでください**（変更は `APIxx_THREADS`・`APIxx_RATE_PH`・`RAMPUP_SEC`・`HOLD_SEC` などのプロパティで行います）。S00 が動かなかった場合はスレッド数が 0 になり、API は送られません。

### 7.5 連続実行モードのスレッドグループ（TG_M00）

計測 API が 2 件以上ある場合に、最後の計測 API のスレッドグループの直後に作られます（10 章）。

| 項目 | 値 |
|---|---|
| 名前 | `TG_M00_計測_連続実行モード[集計グループ]（MEAS_MODE=chain時のみ起動）`（送信する計測 API の集計グループが 1 種類のときだけ `[…]` が付く） |
| スレッド数 | `${__P(PERF_TH_M00,0)}`（MEAS_MODE=independent のときは 0 で起動しない） |
| 配下 | 共通の要素 → 計測 API ごとの `M00_テストデータ（APIxx）`（独立送信と同じデータファイル）→ 計測 API の HTTP リクエストを API一覧の順に並べたもの |
| 送信量の制御 | 最初の有効な計測 API の配下に `M00_送信量制御（1反復＝N API）`（1 反復の回数を制御） |
| API 間の待ち | 2 件目以降の計測 API の配下に `M00_連続実行の間隔（CHAIN_GAP_MS）` |
| 無効な計測 API | HTTP リクエストとテストデータを無効の状態で置く（送信量の制御は次の有効な計測 API に置く） |

HTTP リクエストの名前は独立送信のときと同じため、集計方法は変わりません。

### 7.6 スレッドグループごとに置かれる共通の要素

standard 構成のメイン処理に置かれる共通の要素は、perf 構成では API ごとのスレッドグループ（と TG_M00）にそれぞれ置かれます。置かれる順番は、連番 → 乱数 → CSV データ読込 → Excel データ行取得 → API のテストデータ → アクセストークン読込 → 共通前処理 → 共通後処理 です。

| 要素 | 共有の範囲 |
|---|---|
| [任意] 連番 (Counter) | **スレッドグループ内で一意**。各スレッドグループが開始値から採番するため、API 間では同じ番号が出る。API をまたいで一意な値が必要な場合は `${__UUID()}` などを使う |
| [任意] 乱数 (Random Variable) | スレッドグループごと |
| [任意] CSVデータ読込 | 既定（設定 `csv_share_mode=all`）では、同じファイルを全スレッド（全スレッドグループ）で共有し、上から順に払い出す |
| [任意] Excelデータ行取得 | setUp で読み込んだデータを全スレッドで共有し、上から順に払い出す |
| APIxx_テストデータ | 同じファイルを指定したスレッドグループ間で共有（全スレッドで 1 本の読み取り位置） |
| [任意] アクセストークン読込 | トークンのファイル（フォルダ + ファイル名）ごとに全スレッドで共有。ファイルの更新日時・サイズが変わったときだけ読み直し、実行中のトークンの差し替えにも追従。ファイル名に `*` を含めると一致するファイルのうち最も新しいものを使う（フォルダの確認は 1 秒に 1 回）。ファイルが無い・空・読み込みに失敗したときは、同じファイルから前回読んだトークンを使う（一度も読めていない場合は空） |
| [任意] 共通前処理 / 共通後処理 | スレッドグループごと（standard と同じスクリプト） |

### 7.7 リスナー

| リスナー | 状態 | 説明 |
|---|---|---|
| [任意] 結果ツリー / 集計レポート / 統計レポート | 無効 | GUI での確認用。負荷試験の妨げになるため無効で生成（GUI で確認するときだけ有効にする） |
| [任意] JTL出力 全件 | 無効 | JTL は実行時の `-l` で出力するため |
| [任意] エラー詳細出力 XML | 有効（設定 `error_writer`） | 失敗したリクエストだけを、リクエスト・レスポンス全文付きで `RESULT_DIR/error_detail.xml` に出力（結果ツリーで読み込み可能） |
| [任意] 結果ログ出力 | 無効 | 1 件ごとのファイル書き込みが負荷試験の妨げになるため |
| 任意_リアルタイム監視（…既定は無効） | 無効 | 時系列データベースへ API 別のスループット・応答時間を送る Backend Listener。受け側の環境がある場合だけ有効にする（送信先はプロパティ `INFLUXDB_URL`。既定値は仮の URL） |

### 7.8 削除・無効化してはいけない要素

| 要素 | 削除・無効化した場合 |
|---|---|
| [必須] 共通変数 | 接続先・性能試験のパラメータが未定義になり動かない |
| S00_準備 | スレッド数・総実行時間が計算されず、API が送られない |
| C00_負荷倍率コントローラ | T0 が確定せず、段階増加が行われない。区間時刻表・区間別レポートの作成コマンド・集計 CSV が出力されない |
| 共通_集計タグ付与 | API の判別ができず、集計 CSV が作られない（JTL の追加列も空になる） |
| 共通_API別・ステージ別集計 | 集計 CSV が作られない |
| Z00_後処理 | 集計 CSV が作られない |
| APIxx_送信量制御 / M00_送信量制御 | その API が **ペースの制御なしに最大速度で送信** される |

一方、`共通_応答コード検証`（2xx 以外を期待する API がある場合）、`任意_` で始まる要素、`[任意]` の要素は、必要に応じて無効化・削除できます。`C02_実行中の状況表示` も表示だけの要素のため、無効化しても負荷の制御・集計は変わりません（コンソールの [監視] の行と jmeter.log の「PERF 監視」の行が出なくなります）。

### 7.9 内部プロパティ（PERF_*）

S01・C01・C02 が実行のたびに作り直す内部の値です。**`-J` や props で指定しないでください**（S01 が最初に消去します）。

| プロパティ | 内容 |
|---|---|
| `PERF_TOTAL_SEC` | 総実行秒数（スレッドグループの持続時間） |
| `PERF_RAMPUP_SEC` | Ramp-Up 秒数（スレッドグループの Ramp-Up 期間） |
| `PERF_TH_APIxx` / `PERF_TH_M00` | スレッドグループ別のスレッド数 |
| `PERF_RATE_APIxx` / `PERF_RATE_M00` | 100% 時の送信量（件/時） |
| `PERF_FACTOR_M` / `PERF_FACTOR_B` | 現在の負荷倍率（計測 / 背景）。C01 が更新 |
| `PERF_CTRL_TH` | 負荷倍率コントローラのスレッド数（正常時 1、入力誤り時 0） |
| `PERF_RESULT_DIR` / `PERF_RUN_ID` / `PERF_PATTERN` / `PERF_PATTERN_NAME` / `PERF_FACTORS` / `PERF_MEAS_MODE` / `PERF_BG_MODE` / `PERF_TOL_PCT` | 実行条件 |
| `PERF_SCHED_REL` / `PERF_SCHED_ABS` / `PERF_T0` | 区間の時刻表（T0 からの相対秒 / 絶対時刻）と基準時刻 |
| `PERF_SCHED_CUT` | perf_manual で試験を途中で終えたとき（中止の指示・指示を待つ上限の超過）に、C01 が区間を締めた時刻。T01 は、締めた後 10 秒までに送信を始めたサンプル（停止の指示がスレッドに届くまでの間に始まったもの）を最後の区間に数える |
| `PERF_APIS` / `PERF_LABELS` / `PERF_AGG` / `PERF_PM` | API の定義・名前の対応表・集計値・1 分ごとの件数 |
| `PERF_CUR_SEG` / `PERF_LAST_BEAT` / `PERF_ABORT` | 現在の区間・経過ログの管理・入力誤りによる停止 |
| `PERF_MON_SEC` / `PERF_MON` / `PERF_MON_ERR` | 実行中の状況表示（C02）の間隔（`MONITOR_SEC`）・表示の状態（直近の送信件数・定常状態の確認など）・表示に失敗したことの記録 |
| `PERF_STEADY_SUMMARY_ONLY` | S01 が `STEADY_SUMMARY_ONLY` を検証して登録する内部フラグ（`true` / `false`）。`true` の場合、C02 は定常移行（`★`。未確認のまま EVAL に入った場合は評価区間開始）の後にコンソールの `[監視]` 拡張表示を省略し、JMeter CLI 標準のサマリー表示のみにする（`jmeter.log` へ `STEADY_SUMMARY_ONLY_ACTIVE` を出力し、実行スクリプトの `[進捗] [実行中]` も抑止） |
| `PERF_ACTUAL_SEC` / `PERF_WAKE_TOKEN` / `PERF_Z01_STARTED` | 実行時の実効時間・全区間終了時の即時起床（`perf-end-wakeup`）トークン・Z01（tearDown 集計出力）開始フラグ。低頻度 API のタイマー待機による終了遅延を防ぎ、終了処理の進捗表示にも使用 |

---

## 8. 送信量の制御のしくみ

### 8.1 送信量と負荷倍率

ある時点の API の目標送信量は次の式で決まります。

```text
目標送信量 [件/s] = 送信量 [件/時] ÷ 3600 × 負荷倍率
```

- 送信量は API一覧の「送信量(件/時)」（実行時は `APIxx_RATE_PH`）。
- 負荷倍率は負荷パターンの段階（`LOAD_FACTORS`）と時刻で決まります。計測 API は計測の倍率、背景 API は背景の倍率（`BG_SCALE_MODE`。8.5）を使います。

### 8.2 スレッド数の算出（リトルの法則）

各 API のスレッド数は、S01 が実行の開始時に次の式で計算します。

```text
スレッド数 = 切り上げ（ 送信量[件/s] × 最大の負荷倍率 × 設計応答時間[s] × 安全係数 ）   … 最低 THREAD_MIN
```

| 要素 | プロパティ | 既定値 |
|---|---|---|
| 送信量 | `APIxx_RATE_PH`（件/時 ÷ 3600） | API一覧の値 |
| 最大の負荷倍率 | `LOAD_FACTORS` の最大値（背景 API で `BG_SCALE_MODE=fixed` の場合は 1 段目の倍率） | パターンによる |
| 設計応答時間 | `DESIGN_RT_SEC_M`（計測）/ `DESIGN_RT_SEC_B`（背景） | 3 秒 |
| 安全係数 | `THREAD_SAFETY` | 1.2 |
| 最小スレッド数 | `THREAD_MIN` | 2 |

- 送信量が 0 の API と無効な API は 0 スレッド（起動しない）です。
- `APIxx_THREADS` に 1 以上を指定すると、計算せずにその値を使います（最小スレッド数の制約もかかりません）。
- 「1 スレッドがどのくらいの間隔で送るか」は `スレッド数 ÷ 目標送信量[件/s]` です。自動算出の場合、最大の負荷倍率のときの間隔は「設計応答時間 × 安全係数」（既定 3.6 秒）程度になり、それより低い倍率の段階ではさらに長くなります。
- 計算結果は実行計画（perf_plan_<RUN_ID>.txt）と jmeter.log に出力されます。実行スクリプトは開始前の確認で、API ごとのスレッド数と決め方（自動はこの式に実際の値と指定元を入れたもの、手動は指定値と参考の自動の値）も表示します。

### 8.3 定スループットタイマーによるペースの制御

各 HTTP リクエストの配下にある定スループットタイマー（計算基準 = このスレッドのみ）の目標値は、次の式です。

```text
1 スレッドあたりの目標 [件/分] = 送信量[件/時] ÷ 60 × 現在の負荷倍率 ÷ スレッド数
（JMX 上の式: ${__jexl3(${__P(PERF_RATE_APIxx,0)} / 60.0 * ${__P(PERF_FACTOR_M,1)} / ${__P(PERF_TH_APIxx,1)})}）
```

- 各スレッドは、この目標を超えないように送信の前に待ちます。全スレッドの合計が API の目標送信量になります。
- スレッド数を増やしても、1 スレッドあたりの目標が下がるだけで、合計の送信量は変わりません（スレッドの余裕が増えるだけです）。
- 目標値は反復ごとに読み直されるため、負荷倍率の変化（段階増加）がそのまま送信量に反映されます。
- 背景 API は `PERF_FACTOR_B`、計測 API は `PERF_FACTOR_M` を参照します。

### 8.4 Ramp-Up と段階間の増加

- **立ち上げ（RAMP）**: スレッドグループは Ramp-Up 期間（`RAMPUP_SEC`）にスレッドを順に起動し、各スレッドは起動直後から目標のペースで送ります。そのため送信量は 0 件/s から 1 段目の目標まで直線的に増えます。
- **段階間（TRANS）**: スレッド数は変えずに、負荷倍率を `STEP_RAMP_SEC` 秒かけて直線的に引き上げます（C01 が `CTRL_INTERVAL_MS` ごとに補間して更新）。スレッド数は最初から最大の倍率に合わせて起動しています。
- `RAMPUP_SEC=0` にすると全スレッドが同時に起動します（立ち上がりのスパイクに注意。S01 が警告を出します）。`STEP_RAMP_SEC=0` にすると段階間の増加区間を作らず、次の段階の倍率にすぐ切り替えます。

### 8.5 背景負荷の倍率（BG_SCALE_MODE）

| 値 | 背景 API の負荷倍率 | 背景 API のスレッド数の算出に使う倍率 |
|---|---|---|
| `follow`（既定） | 計測 API と同じ倍率（段階増加にも追従） | 最大の負荷倍率 |
| `fixed` | 1 段目の倍率で固定（例: `1.0,1.25,1.5` なら常に 1.0） | 1 段目の倍率 |

段階増加（P3）で「計測 API だけを増やし、背景負荷は 100% のまま」にしたい場合は `fixed` にします（`-JBG_SCALE_MODE=fixed`、または props/JMX名_p3_step.properties の `BG_SCALE_MODE` を書き換え）。

### 8.6 送信量が目標に届かない場合

1 スレッドは前の応答を受け取ってから次のリクエストを送ります。応答時間が「1 スレッドの送信間隔」より長くなると、そのスレッドは目標のペースで送れず、**不足分は後から取り戻されません**。

```text
送信できる上限 [件/s] ≒ スレッド数 ÷ 平均応答時間 [s]
```

対処:

- 応答時間が設計応答時間（既定 3 秒）を超えそうな API は、`DESIGN_RT_SEC_M` / `DESIGN_RT_SEC_B` を大きくするか、`THREAD_SAFETY` を上げるか、`APIxx_THREADS` でスレッド数を直接指定します。
- タイムアウト（`RESPONSE_TIMEOUT`、既定 30 秒）まで待つエラーが多いと、スレッドが長く占有されて送信量が下がります。エラーの原因も確認してください。
- 負荷をかける側（JMeter のマシン）の CPU・メモリ・ネットワークが不足していないかも確認します（13.6）。

### 8.7 計算例

5.5 の記入例（設計応答時間 3 秒・安全係数 1.2・最小 2 スレッド）の場合です。

| API | 区分 | 送信量（100%） | P0（最大 0.1） | P1 / P2（最大 1.0） | P3（最大 1.5・follow） | P3（fixed） |
|---|---|---|---|---|---|---|
| API01 商品検索 | 計測 | 36000 件/時 = 10 件/s | 4 | 36 | 54 | 54 |
| API02 注文登録 | 計測 | 18000 件/時 = 5 件/s | 2 | 18 | 27 | 27 |
| API03 在庫照会 | 背景 | 7200 件/時 = 2 件/s | 2 | 8 | 11 | 8 |
| API04 会員情報照会 | 背景 | 3600 件/時 = 1 件/s | 2 | 4 | 6 | 4 |
| API05 ポイント照会 | 背景 | 360 件/時 = 0.1 件/s | 2 | 2 | 2 | 2 |
| C00 コントローラ | — | — | 1 | 1 | 1 | 1 |
| **合計** | | | **13** | **69** | **101** | **96** |

計算の例:

- API01（P1）: 10 件/s × 1.0 × 3 秒 × 1.2 = 36 → 36 スレッド。1 スレッドの目標は 36000 ÷ 60 × 1.0 ÷ 36 ≒ 16.67 件/分（3.6 秒に 1 件）。
- API03（P1）: 2 × 1.0 × 3 × 1.2 = 7.2 → 切り上げて 8 スレッド（4 秒に 1 件）。
- API05（P1）: 0.1 × 1.0 × 3 × 1.2 = 0.36 → 切り上げて 1 → 最小値 2 スレッド（20 秒に 1 件）。
- API01（P3）: 最大の倍率 1.5 で 54 スレッド。1 段目（1.0）の間は 1 スレッドあたり 5.4 秒に 1 件、3 段目（1.5）で 3.6 秒に 1 件。
- 連続実行モード（P1・`MEAS_MODE=chain`）: TG_M00 = 10 件/s × 1.0 × (3 秒 × 2 API) × 1.2 = 72 スレッド。TG_API01・TG_API02 は 0 スレッドになり、合計は 72 + 8 + 4 + 2 + 1 = 87。

---

## 9. 負荷パターン（P0～P3）と区間

### 9.1 プリセット

`PATTERN` で選んだパターンにより、指定しなかった項目の既定値が決まります。props/ のパターンのファイルにも同じ値が書かれています。

| パターン | 用途 | LOAD_FACTORS | RAMPUP_SEC | HOLD_SEC | STEP_RAMP_SEC | SETTLE_SEC | 総実行時間 |
|---|---|---|---|---|---|---|---|
| P0 疎通確認（スモーク） | 本番パターンの前に、接続・データ・認証を確認 | 0.1 | 60 | 240 | 30 | 60 | 300 秒（約 5 分） |
| P1 ピーク負荷 | ピーク時 100% の負荷での性能を確認 | 1.0 | 600 | 3600 | 300 | 300 | 4200 秒（約 70 分） |
| P2 ロングラン | 100% の負荷を長時間かけ、劣化・リークを確認 | 1.0 | 600 | 10800 | 300 | 300 | 11400 秒（約 3 時間 10 分） |
| P3 高負荷（段階増加） | 100% → 125% → 150% と段階的に上げ、限界を確認 | 1.0,1.25,1.5 | 600 | 1800 | 300 | 300 | 6600 秒（約 110 分） |

- `HOLD_SEC` は各段階の定常（持続）時間、`SETTLE_SEC` はそのうち先頭の安定待ち（評価から除く）時間です。評価区間の長さは `HOLD_SEC − SETTLE_SEC`（P0: 180 秒、P1: 3300 秒、P2: 10500 秒、P3: 各段階 1500 秒）です。
- P3 のファイルには `BG_SCALE_MODE=follow`（背景負荷も同じ倍率で増やす）も書かれています。
- `PATTERN` は「指定しなかった項目の既定値」を決めるだけです。パターンのファイルで値を書いた項目は、そのファイルの値が使われます（11.1）。

### 9.2 区間（PHASE）

| 区間 | 内容 | 集計 CSV の判定 |
|---|---|---|
| RAMP | 0 件/s から 1 段目の送信量まで増やしている区間（`RAMPUP_SEC`） | 対象外 |
| SETTLE | 各段階の定常の先頭の安定待ち（`SETTLE_SEC`）。負荷はその段階の倍率で流す | 参考（安定待ち） |
| EVAL | 評価区間（`HOLD_SEC − SETTLE_SEC`） | OK / NG / 参考（目標件数 20 件未満） |
| TRANS | 段階間で負荷倍率を引き上げている区間（`STEP_RAMP_SEC`。2 段目以降） | 対象外 |
| END | 送信開始時刻が予定の終了時刻以降のサンプル（JTL の PHASE 列にだけ現れる） | 集計 CSV には含めない |

TRANS 区間は、増やした後の段階の番号（STAGE_NO）に含まれます。

### 9.3 区間の組み立てと総実行時間

```text
ステージ1: RAMP（RAMPUP_SEC）→ SETTLE（SETTLE_SEC）→ EVAL（HOLD_SEC − SETTLE_SEC）
ステージ2: TRANS（STEP_RAMP_SEC）→ SETTLE → EVAL
ステージ3: TRANS → SETTLE → EVAL
…（LOAD_FACTORS の段階の数だけ繰り返す）

総実行時間 = RAMPUP_SEC + HOLD_SEC × 段階数 + STEP_RAMP_SEC × (段階数 − 1)
```

長さが 0 の区間は作りません（例: `SETTLE_SEC=0` なら SETTLE 区間なし）。

P1 の区間（T0 からの経過秒）:

| ステージ | 区間 | 開始～終了（秒） | 計測の倍率 |
|---|---|---|---|
| 1 | RAMP | 0～600 | 1.0 |
| 1 | SETTLE | 600～900 | 1.0 |
| 1 | EVAL | 900～4200 | 1.0 |

P3 の区間:

| ステージ | 区間 | 開始～終了（秒） | 計測の倍率 |
|---|---|---|---|
| 1 | RAMP | 0～600 | 1.0 |
| 1 | SETTLE | 600～900 | 1.0 |
| 1 | EVAL | 900～2400 | 1.0 |
| 2 | TRANS | 2400～2700 | 1.0 → 1.25 |
| 2 | SETTLE | 2700～3000 | 1.25 |
| 2 | EVAL | 3000～4500 | 1.25 |
| 3 | TRANS | 4500～4800 | 1.25 → 1.5 |
| 3 | SETTLE | 4800～5100 | 1.5 |
| 3 | EVAL | 5100～6600 | 1.5 |

```text
 1.50 |                                                ==================
 1.25 |                           ==================///
 1.00 |      ==================///
      |//////
    0 +-----+--+--------------+--+--+--------------+--+--+--------------+
            600               2400  3000              4800           6600 (秒)
               900               2700              4500  5100
      RAMP  SE   EVAL(1.00)   TR SE   EVAL(1.25)   TR SE   EVAL(1.50)
```

（P3 の負荷倍率の推移。横軸は 1 文字 = 100 秒。SE = SETTLE、TR = TRANS。RAMP の傾きはスレッドの順次起動による送信量の増加、TRANS の傾きは負荷倍率の直線補間を表します。）

### 9.4 パターンのカスタマイズ例

| やりたいこと | 指定例 | 結果 |
|---|---|---|
| 定常を 30 分に短縮 | `./run/run_perf_test.sh p1 -JHOLD_SEC=1800` | 総実行時間 600 + 1800 = 2400 秒 |
| 175% の段階を追加 | `./run/run_perf_test.sh p3 -JLOAD_FACTORS=1.0,1.25,1.5,1.75` | 4 段階・総実行時間 8700 秒。スレッド数は 1.75 倍に合わせて算出 |
| 50% → 100% の 2 段階 | `./run/run_perf_test.sh p1 -JLOAD_FACTORS=0.5,1.0` | 段階間の増加は P1 の既定 300 秒・総実行時間 8100 秒 |
| 全体を 80% で流す | `./run/run_perf_test.sh p1 -JLOAD_FACTORS=0.8` | 1 段階・80% |
| 安定待ちを評価に含める | `-JSETTLE_SEC=0` | SETTLE 区間なし（定常の全体が EVAL） |
| 短時間で動作確認 | `./run/run_perf_test.sh p0 -JRAMPUP_SEC=10 -JHOLD_SEC=60 -JSETTLE_SEC=0` | 約 70 秒 |

- `LOAD_FACTORS` の区切りは `,`（`;`・`/`・空白も可）、各倍率は 0 より大きく 5 以下です。
- 段階増加にしたい場合は、実行スクリプトの引数を `p3` にするか、`LOAD_FACTORS` に複数の値を指定します。`p1` のまま `-JPATTERN=P3` を付けても、p1 のファイルに書かれた `LOAD_FACTORS=1.0` などが使われるため、段階増加にはなりません。

---

## 10. 計測 API の呼び出し方（MEAS_MODE）

| 値 | 動き |
|---|---|
| `independent`（既定） | 計測 API もそれぞれのスレッドグループ（TG_APIxx）から、API ごとの送信量で独立して送る。TG_M00 は 0 スレッド |
| `chain`（連続実行） | TG_M00 だけが計測 API を送る。1 反復で計測 API を API一覧の上から順に送り、計測 API の TG_APIxx は 0 スレッドになる |

連続実行モードの動き:

- 1 反復 = 有効な計測 API を上から順に 1 件ずつ。前の API の応答を受け取ってから次の API を送ります（間隔は `CHAIN_GAP_MS` ミリ秒。既定 0）。
- 反復の回数（ペース）は、最初の有効な計測 API の配下の `M00_送信量制御` が「最初の計測 API の送信量 × 計測の負荷倍率」に制御します。**計測 API はすべて同じ件数** で送られ、2 件目以降の `APIxx_RATE_PH` は使いません（送信量が違う場合は S01 が警告を出します）。集計 CSV の目標もこの件数になります。
- スレッド数は「送信量 × 最大の倍率 × (設計応答時間 × 計測 API の数) × 安全係数」で算出します（`M00_THREADS` で直接指定も可）。
- 前の API で抽出した値（JSON抽出・正規表現抽出）を、同じ反復の後続の計測 API で使えます。ログイン → 照会 のような値の受け渡しがある API は、負荷区分を「計測」にしてこのモードで実行してください。
- 背景 API の動きは変わりません。
- 試験の終了時刻に 1 件目だけ送った反復があると、計測 API 間の件数が TG_M00 のスレッド数以下の範囲でずれることがあります。
- 計測 API が 1 件以下の JMX で `MEAS_MODE=chain` を指定すると、入力誤りとして送信前に停止します。

```bash
./run/run_perf_test.sh p1 -JMEAS_MODE=chain
./run/run_perf_test.sh p1 -JMEAS_MODE=chain -JCHAIN_GAP_MS=500    # API 間に 0.5 秒の間隔
```

---

## 11. 実行時のプロパティ

### 11.1 指定方法と優先順位

値は次の順に決まり、後のものが優先されます。

```text
JMX の既定値（${__P(名前,既定値)} の既定値。API一覧・設定から生成）
  → -q props/JMX名_env.properties
  → -q props/JMX名_p?_….properties（負荷パターン）
  → -J名前=値（実行スクリプトの後ろに付けたもの）
```

- 実行スクリプトは `-q` を `-J` より前に並べています。jmeter を直接実行する場合も `-q` を先、`-J` を後に書いてください。
- 値が空欄の項目（例: `LOAD_FACTORS=`）は「パターンの既定値を使う」意味になります。
- 値は試験の開始時に読み込まれます。実行中に変更しても反映されません。
- `PERF_` で始まる名前は内部の値のため、指定しないでください。

### 11.2 プロパティ一覧

負荷パターン・制御:

| プロパティ | 既定値 | 説明 |
|---|---|---|
| `PATTERN` | P1 | 負荷パターン（P0 / P1 / P2 / P3。大文字・小文字は区別しない）。指定しなかった項目の既定値を決める |
| `LOAD_FACTORS` | （パターンの既定） | 負荷倍率（段階）。カンマ区切り。0 < 倍率 ≦ 5 |
| `RAMPUP_SEC` | （パターンの既定） | 0 件/s から 1 段目まで増やす秒数（0 以上） |
| `HOLD_SEC` | （パターンの既定） | 各段階の定常（持続）秒数（1 以上） |
| `STEP_RAMP_SEC` | （パターンの既定） | 段階間の増加秒数（0 以上。2 段目以降） |
| `SETTLE_SEC` | （パターンの既定） | 定常の先頭で評価から除く安定待ちの秒数（0 以上。`HOLD_SEC` 以上の場合は警告して 0 として扱う） |
| `BG_SCALE_MODE` | follow | 背景負荷の倍率（follow / fixed） |
| `MEAS_MODE` | independent | 計測 API の呼び出し方（independent / chain） |
| `CHAIN_GAP_MS` | 0 | chain のときの API 間の待ち時間（ミリ秒） |
| `TOLERANCE_PCT` | 5 | 評価区間の送信量の許容誤差（±%） |
| `CTRL_INTERVAL_MS` | 1000 | 負荷倍率コントローラの更新周期（ミリ秒） |
| `MONITOR_SEC` | 30 | 実行中の状況表示の間隔（秒）。コンソールの [監視] の行に API 別の Active スレッド数・送信量を表示する（0 = 定期の表示なし。全スレッドの起動・定常状態への移行などの出来事は表示する。13.2）。perf_manual 構成では 1 以上（立ち上がりの推移と判定もこの間隔で表示。13.8） |
| `STEADY_SUMMARY_ONLY` | false | 定常状態（perf_manual は定常稼働）へ移行した後のコンソール監視表示を、JMeter CLI 標準のサマリー表示（`summary +` / `summary =`）のみにするか（`true` / `false`。大文字小文字不問、`1`/`0`・`on`/`off`・`yes`/`no` も可）。既定 `false` では JMeter サマリーに続けて `[監視]` の拡張表示を行う。画面描画負荷を抑えたい場合に `true`（または実行スクリプトの `--steady-summary-only` / 環境変数 `PERF_STEADY_SUMMARY_ONLY=1`）を指定する（13.2・13.8） |
| `STARTUP_WAIT_SEC` | 3600 | perf_manual 構成だけ（13.8）。Ramp-Up の後、定常稼働の指示（実行スクリプトの steady）を待つ上限の秒数（1 以上。Ramp-Up の終わりから）。過ぎると試験を終了する（集計 CSV は出力） |
| `READY_COUNT` | 3 | perf_manual 構成だけ。立ち上がりの判定（◎）で、条件を続けて満たす回数（1 以上。MONITOR_SEC 秒ごとの表示の回数） |
| `READY_ERROR_PCT` | 1 | perf_manual 構成だけ。立ち上がりの判定のエラー率の上限（%。0～100） |

スレッド数の算出:

| プロパティ | 既定値 | 説明 |
|---|---|---|
| `DESIGN_RT_SEC_M` / `DESIGN_RT_SEC_B` | 3 / 3 | 設計応答時間（秒。計測 / 背景）。正の数（小数可） |
| `THREAD_SAFETY` | 1.2 | 安全係数（正の数） |
| `THREAD_MIN` | 2 | 1 スレッドグループの最小スレッド数（1 未満は 1 として扱う） |
| `APIxx_THREADS` | 0 | API ごとのスレッド数（0 = 自動算出） |
| `M00_THREADS` | 0 | 連続実行モードのスレッド数（0 = 自動算出）。計測 API が 2 件以上の JMX のみ |

API ごと:

| プロパティ | 既定値 | 説明 |
|---|---|---|
| `APIxx_RATE_PH` | API一覧の値 | 100% 時の送信量（件/時。0 以上。0 = 送信しない） |
| `APIxx_DATA_FILE` | API一覧の値 | テストデータのパス（相対パスは JMX のフォルダ基準）。データファイルを指定した API のみ |
| `APIxx_HEADER_FILE` | ヘッダデータ設定の値 | API ごとの可変ヘッダ CSV のパス。ヘッダデータを指定した API のみ |
| `APIxx_DATA_FILE_1`～`N` | 入力パターン設定の値 | API ごとの複数ボディ CSV のパス（比率振り分け）。入力パターンを指定した API のみ |
| `APIxx_HEADER_FILE_1`～`N` | 入力パターン設定の値 | 入力パターンごとの可変ヘッダ CSV のパス（そのパターンを選んだときに読む）。ヘッダデータファイルにデータファイルと別の CSV を指定したパターンのみ（パターンが 1 つの場合は `APIxx_HEADER_FILE`） |
| `HEADER_DATA_DIR` | （空欄） | User-ID などの可変ヘッダ CSV のフォルダを一斉に切り替える。`APIxx_HEADER_FILE` と `APIxx_HEADER_FILE_1`～`N` のファイル名は api_definition のパスのまま、フォルダだけをこの値に置き換える（相対パスは JMX のフォルダ基準。`\` と `/` のどちらでも可）。空欄 = 定義のパスのまま。実行スクリプトの追加オプション `-JHEADER_DATA_DIR=data/user_b`。データファイルと同じ CSV に入れたヘッダは対象外（`APIxx_DATA_FILE` のまま）。実行計画の「API別 送信量とスレッド数」では、各 API の次の行に、読むヘッダ CSV のパスと先頭の User-ID を表示する |
| `SEND_ONLY` | （空欄） | 送信対象の絞り込み（空欄 = すべての API。条件に当てはまる API だけを送信・集計する。11.5） |

接続先・データ・出力:

| プロパティ | 既定値 | 説明 |
|---|---|---|
| `PROTOCOL` / `HOST` / `PORT`（`_2`…） | URL から | URL にホスト名を直接書いた API の接続先 |
| 共通変数の名前（例: `APP1_HOST`） | 設定 `user_variables` | 共通変数（値に `$ { } ( )` を含むものは除く） |
| `CONNECT_TIMEOUT` / `RESPONSE_TIMEOUT` | 設定値 | 接続 / 応答タイムアウト（ミリ秒） |
| `ACCESS_TOKEN_DIR` / `ACCESS_TOKEN_FILE` | 設定値 | アクセストークンのフォルダ / ファイル名（設定 `access_token_dir` を指定した場合） |
| `CSV_FILE` / `EXCEL_FILE` / `EXCEL_SHEET` | 設定値 | 共通の CSV / Excel データ（使う設定の場合） |
| `RESULT_DIR` | 設定 `result_dir` | 実行計画・集計 CSV・区間時刻表・エラー詳細の出力先。`~/` は JMX のフォルダ。実行スクリプトは `results/<RUN_ID>` を指定 |
| `RUN_ID` | 開始時刻（yyyyMMdd_HHmmss） | 出力ファイル名に付ける実行 ID。実行スクリプトは「パターン_日時」（例: `P1_20260101_100000`） |
| `JTL_FILE` | （空欄） | 区間別レポート作成コマンドに書く JTL のパス（実行スクリプトが指定） |
| `INFLUXDB_URL` | 仮の URL | リアルタイム監視（既定は無効）の送信先 |
| `DEBUG_LOG` | （空欄） | デバッグログの出力先。空欄・false = 出力しない（本番モード）/ true = RESULT_DIR の debug_requests_<RUN_ID>.txt / それ以外 = ファイルのパス。実行スクリプトは `--debug` で指定（14.12） |

### 11.3 入力チェック（S00）

S01 は試験の開始時にプロパティを検証します。**エラー** があると、すべてのスレッド数を 0 にしてテストを停止し（API は 1 件も送りません）、jmeter.log に `PERF [入力エラー] …` と `PERF 入力値に誤りがあるため、API のスレッドグループを起動せずにテストを停止します。` を出力します。

エラー（停止）:

| 内容 | 例 |
|---|---|
| `PATTERN` が P0～P3 以外 | `PATTERN=P9` |
| `LOAD_FACTORS` の要素が数値でない・空・範囲外（0 < 倍率 ≦ 5） | `LOAD_FACTORS=1.0,abc`、`LOAD_FACTORS=6` |
| 数値の項目が数値でない（NaN・Infinity も不可） | `HOLD_SEC=1h`、`API01_RATE_PH=NaN` |
| `RAMPUP_SEC` / `STEP_RAMP_SEC` / `SETTLE_SEC` が負、`HOLD_SEC` が 0 以下 | `HOLD_SEC=0` |
| `MONITOR_SEC` が負 | `MONITOR_SEC=-1` |
| `STEADY_SUMMARY_ONLY` が `true` / `false`（`1`/`0`・`on`/`off`・`yes`/`no`）以外 | `STEADY_SUMMARY_ONLY=maybe` |
| perf_manual 構成: `MONITOR_SEC`・`STARTUP_WAIT_SEC`・`READY_COUNT` が 1 未満、`READY_ERROR_PCT` が 0～100 の範囲外 | `STARTUP_WAIT_SEC=0`、`READY_ERROR_PCT=101` |
| `BG_SCALE_MODE` が follow / fixed 以外 | `BG_SCALE_MODE=auto` |
| `MEAS_MODE` が independent / chain 以外 | `MEAS_MODE=serial` |
| `DESIGN_RT_SEC_M` / `DESIGN_RT_SEC_B` / `THREAD_SAFETY` が 0 以下 | `THREAD_SAFETY=0` |
| `APIxx_RATE_PH` が負 | `API01_RATE_PH=-1` |
| 計測 API が 2 件未満で `MEAS_MODE=chain` | — |
| `SEND_ONLY` の条件に当てはまる API が無い・負荷区分が M / B 以外 | `SEND_ONLY=XX`、`SEND_ONLY=APP1:Z` |
| `MEAS_MODE=chain` で、計測 API の一部だけが `SEND_ONLY` の対象 | — |

警告（続行。jmeter.log に `PERF [警告] …`）:

| 内容 | 扱い |
|---|---|
| `SETTLE_SEC` が `HOLD_SEC` 以上 | 0 として扱う |
| `RAMPUP_SEC=0` | 全スレッドが同時に起動する |
| `THREAD_MIN` が 1 未満 | 1 として扱う |
| `MEAS_MODE=chain` で計測 API の送信量が違う | 最初の計測 API の送信量で送る |
| 実行計画ファイルを書き込めない | ログには出力して続行 |

- `CTRL_INTERVAL_MS`・`CHAIN_GAP_MS` は S01 の検証の対象外です。0 以上の整数（ミリ秒）を指定してください。
- 秒数の項目に小数を指定すると、小数部は切り捨てられます。

### 11.4 プロパティファイルの書き方

- JMeter はプロパティファイルを ISO-8859-1 として読みます。**値に日本語を書くと文字化けする** ため、`\uXXXX` の形で書きます（コメント行の日本語は問題ありません）。本ツールが出力する props は、日本語の値を自動で `\uXXXX` に変換しています。
- 値の `\` は `\\` と書きます（Windows のパスも同様。例: `C:\\work\\data` または `C:/work/data`）。
- 行頭の `#` はコメントです。props の `#APIxx_RATE_PH=…` のような行は、`#` を外して値を書き換えると有効になります。

### 11.5 送信対象の絞り込み（SEND_ONLY）

`SEND_ONLY` に条件を指定すると、条件に当てはまる API だけを送信し、集計の対象にします（当てはまらない API はスレッドを起動しません）。送信量を 0 に書き換えなくても、実行時の指定だけで、集計グループごと・負荷区分ごとに呼び分けられます。指定しない場合（既定）は、すべての API を送信します。

```bash
./run/run_perf_test.sh p1 -JSEND_ONLY=APP1            # 集計グループが APP1 の API だけ
./run/run_perf_test.sh p1 -JSEND_ONLY=M               # 負荷区分が計測の API だけ
./run/run_perf_test.sh p1 -JSEND_ONLY=B               # 負荷区分が背景の API だけ
./run/run_perf_test.sh p1 -JSEND_ONLY=APP1:M          # APP1 の計測 API だけ
./run/run_perf_test.sh p1 -JSEND_ONLY=APP1:B,APP2:B   # APP1 の背景 API と APP2 の背景 API
./run/run_perf_test.sh p1 -JSEND_ONLY=APP1:M --plan   # 実行計画で、送信する API を確かめる
```

| 条件の書き方 | 例 | 送信する API |
|---|---|---|
| 集計グループ | `APP1` | 集計グループがその値の API（計測・背景とも）。英字の大文字・小文字は区別しない。空欄の API は `-` |
| 負荷区分 | `M` / `B` | `M`（`MEAS`・`計測` でも可）= 計測の API、`B`（`BG`・`背景` でも可）= 背景の API |
| 集計グループ:負荷区分 | `APP1:M` | その集計グループの、その負荷区分の API（どちらかを `*` にすると「すべて」） |
| 複数の条件 | `APP1:M,APP2:B` | カンマ（`;` `/` `+` 空白でも可）で並べた条件のどれかに当てはまる API |

- 実行時の `-JSEND_ONLY=条件`、または env のファイルの `SEND_ONLY`（生成時は `#SEND_ONLY=` の記入例）で指定します。`-JSEND_ONLY=` のように値を空にすると、すべての API に戻ります。プロパティファイルには `M` / `B` で書いてください。
- 実行スクリプトは、開始前の確認（本番モード・デバッグモードとも）の「送信対象」「送信対象の内訳」に、送信する API と送信しない API（`[対象外]` = 条件に当てはまらない / `[送信量 0]` / `[無効]`）を、集計グループ・負荷区分ごと（API一覧に出てくる順）に表示します。負荷・想定送信件数・スレッド数も、送信する API だけで計算します。
- 集計 CSV（perf_summary・perf_minutely）と区間別レポートの作成コマンドは、送信対象の API だけを対象にします（対象外の API の行・列は出力せず、小計・総合計にも含めません）。実行計画（perf_plan）には「送信対象」の行を出力し、対象外の API は `スレッド=0（対象外）[対象外]` になります。
- 送信量による制御（`APIxx_RATE_PH=0`）とスレッド数の指定は、これまでどおり使えます（送信対象の API のうち、送信量 0 の API は送信しません）。
- 連続実行モード（`MEAS_MODE=chain`）では、計測 API がすべて送信対象なら M00 で送信し、すべて対象外なら M00 を起動しません。計測 API の一部だけを送信対象にはできません（入力エラー）。
- 前の版で生成した JMX には、この処理がありません。実行スクリプトは、その JMX に `SEND_ONLY` を指定した場合にエラーにします（generate し直してください）。

---

## 12. プロパティファイル（props/）と実行スクリプト（run/）

### 12.1 環境設定ファイル（props/JMX名_env.properties）

接続先や試験の条件など、負荷パターンに関係しない設定をまとめたファイルです。上から次の順に書かれています。

| 区分 | 内容 |
|---|---|
| 接続先 | `PROTOCOL` / `HOST` / `PORT`（URL にホスト名を書いた場合）、`CONNECT_TIMEOUT` / `RESPONSE_TIMEOUT`。**実行する環境の値に置き換えます** |
| 共通変数 | 設定 `user_variables` の値（`$ { } ( )` を含むものは除く） |
| アクセストークン | `ACCESS_TOKEN_DIR` / `ACCESS_TOKEN_FILE`（設定した場合） |
| テストデータ | `CSV_FILE`・`EXCEL_FILE`・`EXCEL_SHEET`（使う設定の場合）、`APIxx_DATA_FILE`、`APIxx_HEADER_FILE`、`APIxx_DATA_FILE_1`～`N`、`APIxx_HEADER_FILE_1`～`N`。可変ヘッダ CSV のフォルダを一斉に切り替えるときは実行時の `-JHEADER_DATA_DIR`（11.2。このファイルには既定では書き出さない） |
| 送信対象 | `#SEND_ONLY=`（コメント。未指定 = すべての API を送信。絞り込むときだけ `#` を外して条件を書く。11.5） |
| 送信量 | `#APIxx_RATE_PH=…`（コメント。既定値は JMX に内蔵。変えるときだけ `#` を外す） |
| スレッド数の算出 | `DESIGN_RT_SEC_M` / `DESIGN_RT_SEC_B` / `THREAD_SAFETY` / `THREAD_MIN`、`#APIxx_THREADS=0`・`#M00_THREADS=0`（コメント） |
| 判定 | `TOLERANCE_PCT` |
| 実行環境（環境変数） | `JMETER_HOME` / `JAVA_HOME` / `ENV_PATH` / `HEAP`（空欄で生成時は `#` コメントアウト）。`run/run_JMX名.*` 起動時に自動適用され、既存環境変数より優先されます（`JAVA_HOME` 未設定時は既存環境の `JAVA_HOME` を利用。Windows パスを手動で書く場合は `/` または `\\` を使用） |
| 開始前のウォームアップ | `WARMUP_TARGET_FILE` / `WARMUP_REQUEST_FILE`（設定 `warmup_target_file` / `warmup_request_file`。空欄で生成時は `#WARMUP_TARGET_FILE=warmup/JMX名_targets.txt`・`#WARMUP_REQUEST_FILE=warmup/requests.txt` の記入例）。どちらかを書くと、`run/run_JMX名.*` が開始の確認の後、JMeter の前にウォームアップを実行します（12.7） |
| JTL の形式 | CSV・見出し行あり・時刻はミリ秒・開始時刻を記録、ラベル・応答コード・成否・スレッド名・応答時間・Latency・Connect・バイト数・スレッド数・Idle 時間・検証の失敗メッセージを出力。URL・失敗時の応答本文・サブ結果（リダイレクトなど）は出力しない（件数が API の実行回数と一致する）。集計用の追加列 `sample_variables=API_ID,CONTAINER,CATEGORY,STAGE_NO,PHASE,TARGET_FACTOR` |
| 途中経過 | 30 秒ごとにコンソールとログへ集計（summariser）。`#MONITOR_SEC=30`（コメント。実行中の状況表示（[監視] の行）の間隔を変えるときだけ `#` を外す。13.2）。`#STEADY_SUMMARY_ONLY=false`（コメント。定常移行後を JMeter CLI 標準のサマリー表示のみにする場合は `true` にして `#` を外す。13.2・13.8） |
| HTTP クライアント | 失敗時の自動再送をしない（`httpclient4.retrycount=0` など。再送するとエラーが隠れ、送信件数も変わるため）、一定時間使っていない接続は再利用前に検査（4900ms）、接続の最大再利用時間 60000ms。サーバ側のアイドル切断が短い場合の `httpclient4.idletimeout`（コメント） |
| HTML レポート | タイトル = テストプラン名、時間推移のグラフの粒度 1 分、APDEX のしきい値 500ms / 1500ms |

`sample_variables`（JTL の追加列）は JMeter の起動時にだけ有効です。このファイルを `-q` で読み込まずに実行すると、JTL に追加列が出力されません（集計 CSV は JTL とは別に作られるため影響しません）。

### 12.2 負荷パターンのファイル（props/JMX名_p0_smoke～p3_step.properties）

| ファイル | 内容 |
|---|---|
| `JMX名_p0_smoke.properties` | `PATTERN=P0`、`LOAD_FACTORS=0.1`、`RAMPUP_SEC=60`、`HOLD_SEC=240`、`SETTLE_SEC=60`、`STEP_RAMP_SEC=30` |
| `JMX名_p1_peak.properties` | `PATTERN=P1`、`LOAD_FACTORS=1.0`、`RAMPUP_SEC=600`、`HOLD_SEC=3600`、`SETTLE_SEC=300` |
| `JMX名_p2_longrun.properties` | `PATTERN=P2`、`LOAD_FACTORS=1.0`、`RAMPUP_SEC=600`、`HOLD_SEC=10800`、`SETTLE_SEC=300` |
| `JMX名_p3_step.properties` | `PATTERN=P3`、`LOAD_FACTORS=1.0,1.25,1.5`、`RAMPUP_SEC=600`、`STEP_RAMP_SEC=300`、`HOLD_SEC=1800`、`SETTLE_SEC=300`、`BG_SCALE_MODE=follow` |

ファイルを書き換えると、その実行スクリプトの引数（p0～p3）で実行したときの既定の動きが変わります。一時的な変更は `-J` で行い、ファイルは標準の手順として残しておくと管理しやすくなります。

### 12.3 実行スクリプト（Linux: run/run_JMX名.sh）

```bash
# 使い方: ./run/run_JMX名.sh <p0 / p1 / p2 / p3> [-y] [--plan] [--no-zip] [--debug] [--no-warmup] [--steady-summary-only] [追加の JMeter オプション ...]
./run/run_perf_test.sh p1
./run/run_perf_test.sh p3 -JLOAD_FACTORS=1.0,1.25,1.5,1.75
./run/run_perf_test.sh p1 -JHOLD_SEC=1800 -JAPI03_RATE_PH=0
./run/run_perf_test.sh p0 --debug          # デバッグモード（リクエストごとの URL・ステータス・レスポンス・ボディ・ヘッダを書き出す）
./run/run_perf_test.sh p1 --no-warmup      # 開始前のウォームアップ（設定した場合に実行。12.7）を実行しない
./run/run_perf_test.sh p2 --steady-summary-only  # 定常移行後は JMeter CLI 標準の summary 表示のみ（画面描画負荷軽減）
JMETER_HOME=/path/to/jmeter HEAP="-Xms8g -Xmx8g -XX:MaxMetaspaceSize=512m" ./run/run_perf_test.sh p2
```

| 項目 | 動き |
|---|---|
| 第 1 引数 | p0 / p1 / p2 / p3（大文字も可）。それ以外・省略はエラー |
| 2 つ目以降の引数 | このスクリプトのオプション（`-y`・`--plan`・`--no-zip`・`--debug`・`--no-warmup`・`--steady-summary-only`、perf_manual は `--no-steady-console` も）以外は、そのまま jmeter に渡す（`-J名前=値` など） |
| 開始前のウォームアップ | `props/JMX名_env.properties` の `WARMUP_TARGET_FILE` / `WARMUP_REQUEST_FILE` のどちらかを設定した場合だけ、開始の確認（y）の後、JMeter の前に `warmup/warmup.sh`（Git Bash では `warmup/warmup.ps1`）を実行し、RESULT: OK の場合だけ JMeter を起動する（12.7）。`--no-warmup`（環境変数 PERF_NO_WARMUP=1 でも可）で実行しない |
| JMeter / Java / PATH | `props/JMX名_env.properties` の `JMETER_HOME` / `JAVA_HOME` / `ENV_PATH` を起動時に自動適用（未設定時は既存環境変数 → JMeter はスクリプト既定のパス。`JAVA_HOME` 未設定時は既存環境の `JAVA_HOME` を利用） |
| ヒープ | `props/JMX名_env.properties` の `HEAP` → 環境変数 `HEAP` → 未設定時は 4GB（`-Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m`）。サイズ（例: `2g`）または JVM 引数（例: `-Xms8g -Xmx8g`）のどちらでも指定可。既定 4GB 適用時に OS の空きメモリが少ない場合は自動で縮小調整して案内する |
| RUN_ID | `パターン_yyyyMMdd_HHmmss`（例: `P1_20260101_100000`） |
| 結果の出力先 | `JMX のフォルダ/results/<RUN_ID>/`（スクリプトの場所から求めるため、どのフォルダから実行しても同じ） |
| jmeter の引数 | `-n -t JMX -q env -q パターン -JRUN_ID=… -JRESULT_DIR=出力先 -JJTL_FILE=出力先/result_<RUN_ID>.jtl -l 出力先/result_<RUN_ID>.jtl -j 出力先/jmeter_<RUN_ID>.log -e -o 出力先/report_all` + 追加の引数（`--debug` の場合は `-JDEBUG_LOG=…`、`--steady-summary-only` の場合は `-JSTEADY_SUMMARY_ONLY=true` を追加引数の前に渡す） |
| 実行中の表示 | JMeter の summary の行に続けて、[監視] の行に API 別の Active スレッド数・送信量（定常期間は、API 別の Active スレッド数と動作中の API の数の推移も）と、全スレッドの起動・定常状態への移行（★）・評価区間の開始を表示（13.2）。`--steady-summary-only`（または `PERF_STEADY_SUMMARY_ONLY=1` / `-JSTEADY_SUMMARY_ONLY=true`）指定時は、定常移行後にコンソールの `[監視]` と `[進捗] [実行中]` を抑止し標準 summary のみにする。開始前の実行計画に「実行中の表示」「定常移行後の表示」を表示。終了処理中は `[終了処理 1/4～4/4]`（間隔は環境変数 `PERF_PROGRESS_SEC`、既定 10 秒）で進捗を表示。Git Bash では UTF-8 表示のため `-Dsun.stdout.encoding=UTF-8` を渡す |
| 終了時の表示 | 出力先、集計 CSV・HTML レポート・区間別レポート作成コマンドのパス、jmeter.log の「PERF 監視」の出来事の一覧（立ち上がり・定常状態）（`--debug` の場合は、デバッグログの場所・件数・API ごとの最初のリクエスト・NG の最初の 3 件も）。OutOfMemoryError や HTML レポート生成失敗を自動検知し、正常終了時は `[完了] すべての処理が正常に終了しました（終了コード 0）。このコンソールは閉じて大丈夫です。` を表示 |
| `--debug` | デバッグモード（環境変数 PERF_DEBUG=1 でも可）。全リクエストの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダ・エラーメッセージを、1 リクエスト 1 行で出力先/debug_requests_<RUN_ID>.txt に書き出す（14.12）。付けない場合は本番モード（書き出さない） |
| `--steady-summary-only` | 定常状態（perf_manual は定常稼働）へ移行した後のコンソール監視を JMeter CLI 標準のサマリー表示のみにする（環境変数 `PERF_STEADY_SUMMARY_ONLY=1` / `-JSTEADY_SUMMARY_ONLY=true` でも可。`-JSTEADY_SUMMARY_ONLY=false` を併用した場合は `-J` が優先）。画面描画負荷を抑えたい場合に使用（`jmeter.log` の `PERF 監視`・全区間終了 `■`・`[終了処理 1/4～4/4]`・`[完了]` バナー・集計 CSV は維持） |

### 12.4 実行スクリプト（Windows: run\run_JMX名.bat / run\run_JMX名.ps1）

```bat
run\run_perf_test.bat p1
run\run_perf_test.bat p3 -JLOAD_FACTORS=1.0,1.25,1.5,1.75
run\run_perf_test.bat p0 --debug
run\run_perf_test.bat p2 --steady-summary-only
set JMETER_HOME=D:\tools\jmeter
set HEAP=-Xms8g -Xmx8g -XX:MaxMetaspaceSize=512m
run\run_perf_test.bat p2
```

- 動きは Linux 版と同じです（`props\JMX名_env.properties` の `JMETER_HOME` / `JAVA_HOME` / `ENV_PATH` / `HEAP` を自動適用し、未設定時は環境変数 → 既定のパスを使用します。既定 4GB 適用時に OS の空きメモリが少ない場合は自動縮小調整します）。
- `run_JMX名.bat`（ASCII 文字のみ）が PowerShell の実行ポリシーを回避して本体 `run_JMX名.ps1` を起動します。PowerShell から `run_JMX名.ps1` を直接起動することもでき、終了時には呼び出し元の環境変数を復元します。また Windows コンソール実行中はクリックによる意図しない一時停止を防ぐため、簡易編集モード（QuickEdit）を自動で無効化します。
- 2 つ目以降の引数は、このスクリプトのオプション（`-y`・`--plan`・`--no-zip`・`--debug`・`--no-warmup`・`--steady-summary-only`、perf_manual は `--no-steady-console` も）以外を、そのまま `jmeter.bat` に渡します。PowerShell 5.1 ではカンマや `.` を含む `-J` オプションを単一引用符で囲みます（例: `'-JLOAD_FACTORS=1.0,1.25,1.5,1.75'`）。
- 開始前のウォームアップ（12.7）は `warmup\warmup.ps1` を、`warmup.bat` と同じく `-ExecutionPolicy Bypass` を付けた PowerShell で実行します（表示はこのウインドウにそのまま出ます）。

### 12.5 jmeter コマンドを直接使う場合

```bash
cd /path/to/jmx_folder
RUN_ID="P1_$(date +%Y%m%d_%H%M%S)"
OUT="results/$RUN_ID"
mkdir -p "$OUT"
export HEAP="-Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m"
jmeter -n -t perf_test.jmx \
  -q props/perf_test_env.properties \
  -q props/perf_test_p1_peak.properties \
  -JRUN_ID="$RUN_ID" \
  -JRESULT_DIR="$OUT" \
  -JJTL_FILE="$OUT/result_$RUN_ID.jtl" \
  -l "$OUT/result_$RUN_ID.jtl" \
  -j "$OUT/jmeter_$RUN_ID.log" \
  -e -o "$OUT/report_all"
```

- `RESULT_DIR` を相対パスで指定した場合は、jmeter を起動したフォルダが基準になります（`~/` で始めると JMX のフォルダが基準）。
- HTML レポートの出力先（`-o`）は、存在しないか空のフォルダである必要があります。
- デバッグログを書き出す場合は `-JDEBUG_LOG=true` を追加します（RESULT_DIR の debug_requests_<RUN_ID>.txt。14.12）。

### 12.6 Linux / Windows サーバへの持ち込み（JMX名_linux_cmd.txt / JMX名_windows_cmd.txt）

generate で JMX と一緒に出力される `JMX名_linux_cmd.txt`（Linux サーバ用。既存の JMX からは linux-cmd コマンドで作り直せます）と `JMX名_windows_cmd.txt`（Windows Server 用）には、次の内容が書かれています。

1. 前提（Java・JMeter のバージョン、`JMETER_HOME`、`props/JMX名_env.properties` での環境変数設定、ヒープの目安）
2. 持ち込むファイルの一覧（JMX・`props/`・`run/`・`warmup/`・API ごとのデータファイル・アクセストークンのフォルダなど。JMX と同じフォルダ構成で配置）と転送（tar.gz / ZIP）・展開の例
3. 実行コマンド（毎回実行するウォームアップ `warmup/warmup.sh` または `warmup\warmup.bat` → 実行スクリプト → jmeter 直接実行。Linux は `nohup` の例、Windows は bat / PowerShell / コマンドプロンプトの各例）
4. 負荷パターンのファイルの内容と時間
5. JMX で使っているプロパティ（`-J名前=値`）ごとの説明と既定値
6. 実行後の確認方法（結果ファイルの一覧、ログ確認、結果 ZIP の回収と `jmeter_report.bat` によるレポート作成）
7. 実行中の停止方法（`shutdown.sh` / `stoptest.sh`、`shutdown.cmd` / `stoptest.cmd`）

```bash
scp -r output/perf user@server:/opt/               # サーバの /opt/perf に配置
ssh user@server
cd /opt/perf
chmod +x run/run_perf_test.sh warmup/warmup.sh
vi props/perf_test_env.properties                 # 接続先・環境変数を実行環境の値に
vi warmup/perf_test_targets.txt                   # ウォームアップ対象も同じ接続先に
./warmup/warmup.sh -f warmup/perf_test_targets.txt
./run/run_perf_test.sh p0
nohup ./run/run_perf_test.sh p2 --yes > console.log 2>&1 &   # 長時間の試験
```

- 設定 `warmup_target_file` / `warmup_request_file` を記入して generate した場合（`props/JMX名_env.properties` の `WARMUP_TARGET_FILE` / `WARMUP_REQUEST_FILE` を設定した場合）は、実行スクリプトがウォームアップを実行するため、上の `./warmup/warmup.sh` の行は不要です（12.7）。

### 12.7 開始前のウォームアップ（設定 warmup_target_file / warmup_request_file）

テスト用 LAN に接続した直後などの「ホストが見つからない」エラーを防ぐため、JMeter の前のウォームアップ（`warmup/` のスクリプト。接続先の名前解決・TCP 接続を成功するまで繰り返して確認し、リクエストファイルがあれば HTTP リクエストを 1 回ずつ送ってステータス 200 を確認）を、実行スクリプトに任せられます。

| 設定キー（「設定」シート / 設定 CSV） | props/JMX名_env.properties | 内容 |
|---|---|---|
| `warmup_target_file` | `WARMUP_TARGET_FILE` | 対象の一覧ファイル（ターゲットファイル。`warmup.sh -f` / `warmup.ps1 -TargetFile`）。例: `warmup/perf_test_targets.txt`（generate が JMX の接続先から作る一覧） |
| `warmup_request_file` | `WARMUP_REQUEST_FILE` | HTTP チェックのリクエストファイル（`warmup.sh -r` / `warmup.ps1 -RequestFile`）。例: `warmup/requests.txt`（generate は作りません。書式はツールの `warmup/requests.sample.txt`） |

- どちらかを記入して generate すると、実行スクリプトは開始の確認（y）の後、JMeter を起動する前にウォームアップを実行し、RESULT: OK（終了コード 0）の場合だけ性能試験を開始します。失敗した場合（RESULT: NG・リクエストファイルの書式の誤りなど）は JMeter を起動せずに終了コード 1 で終わり、結果フォルダも作りません。
- 両方とも空欄の場合は実行しません（`props/JMX名_env.properties` には `#` 付きの記入例を出力します。サーバ上で `#` を外すと、generate し直さずに有効にできます）。
- 記入していても、実行時に `--no-warmup`（環境変数 `PERF_NO_WARMUP=1` でも可）を付けると実行しません。`--plan` と、perf_manual 構成の `steady` / `status` / `stop` でも実行しません。
- 使うスクリプト: Linux は `warmup/warmup.sh`（bash で起動するため、実行権限が無くても動きます）、Windows は `warmup\warmup.ps1`（`-ExecutionPolicy Bypass` を付けた PowerShell で起動）、Git Bash の `run_JMX名.sh` は getent が無いため `warmup/warmup.ps1` を使います。記入していない方のファイルは、ウォームアップのスクリプトの既定（`warmup/targets.txt`・`warmup/requests.txt` があれば読む）に従います。
- パスは JMX のフォルダからの相対パスまたは絶対パスです。generate は、記入したファイルが無い場合に警告します。実行スクリプトは、ファイル（とウォームアップのスクリプト）が無い場合は、実行計画に `[エラー]` を表示して JMeter を起動する前に止めます（`--plan` も終了コード 1）。
- 自己署名証明書の HTTPS（`-k` / `-SkipCertificateCheck`）や最大試行回数（`-n` / `-MaxAttempts`）など、ウォームアップのそのほかのオプションは実行スクリプトからは指定できません。必要な場合は `--no-warmup` を付けて実行し、ウォームアップは 12.6 のように手で実行してください。

実行計画の表示（`--plan`）:

```text
ウォームアップ    : 実行します（開始の確認の後、JMeter を起動する前に warmup/warmup.sh を実行し、RESULT: OK の場合だけ性能試験を開始します。実行しない場合は --no-warmup を付けて実行）
  対象の一覧      : warmup/perf_test_targets.txt（WARMUP_TARGET_FILE。接続先の名前解決・TCP 接続を、成功するまで繰り返して確認）
  リクエスト      : warmup/requests.txt（WARMUP_REQUEST_FILE。HTTP リクエストを 1 回ずつ送り、ステータス 200 を確認）
```

開始の確認（y）の後の表示:

```text
ウォームアップ    : 開始 2026-11-21 10:00:00  bash /opt/perf/warmup/warmup.sh -f /opt/perf/warmup/perf_test_targets.txt -r /opt/perf/warmup/requests.txt
=== JMeter warm-up: 2 target(s), max 10 attempts, interval 3s, timeout 5s ===
…
=== RESULT: OK - all 2 target(s) are ready, all 1 HTTP request(s) returned 200. You can start JMeter. ===
ウォームアップ    : RESULT: OK（所要 3 秒）。性能試験を開始します

開始: 2026-11-21 10:00:03  RUN_ID=P1_20261121_100003  OUT=/opt/perf/results/P1_20261121_100003
```

失敗した場合は `ウォームアップ    : 失敗（RESULT: NG。…）` と `[ERROR] ウォームアップが成功しなかったため、性能試験を開始しません（JMeter は起動していません）。…` を表示して終了します。実行結果の表示と `run_summary_<RUN_ID>.txt` にも、ウォームアップの結果（所要時間）を残します。

---

## 13. 実行

### 13.1 推奨の進め方

1. **P0（疎通確認・10%・約 5 分）** を実行し、次を確認します。
   - jmeter.log に `PERF [入力エラー]` が無いこと、実行計画（perf_plan）のスレッド数・送信量が想定どおりであること
   - エラー件数（集計 CSV の ERROR_COUNT、HTML レポート）が 0 であること。失敗がある場合は `error_detail.xml` でリクエスト・レスポンスを確認
   - データファイル・アクセストークン・接続先が正しく使われていること（`${変数名}` がそのまま送られていないこと）
2. **P1（ピーク負荷）** を実行し、評価区間の判定（OK / NG）と応答時間（P90・P95 など）を確認します。
3. 必要に応じて **P2（ロングラン）** で長時間の安定性、**P3（段階増加）** で限界点を確認します。
4. 条件を変えた再実行は、`-J` で行うと JMX・props を変えずに済みます（RUN_ID が実行ごとに変わるため、結果は上書きされません）。

P0 は送信量が 10% のため、送信量の少ない API は評価区間の目標件数が 20 件未満になり、判定が「参考」になることがあります（例: 0.1 件/s の API は 10% × 180 秒で 1.8 件）。

### 13.2 実行中のコンソール表示とログ

#### コンソールの表示（[監視] の行）

実行中のコンソール（実行スクリプトのウインドウ・端末）には、JMeter の summary の行（`summary +` / `summary =`。30 秒ごとの全体の集計。`Active:` は全スレッドグループの合計）に続けて、C02（実行中の状況表示）が `[監視]` の行を表示します。スレッドグループ（API）ごとの Active スレッド数で動作中の API の数を確かめ、Ramp-Up の進み具合と、定常状態に移行したことを実際の状態で確かめられます。定常期間（Ramp-Up の後）は、さらに「定常期間の推移」（API ごとの Active スレッド数と、動作中の API の数の直近 6 回分）を表示します。jmeter コマンドを直接使う場合（12.5）も同じように表示します。

```text
summary +   1830 in 00:00:30 =   61.0/s Avg:    25 Min:     9 Max:   120 Err:     0 (0.00%) Active: 243 Started: 243 Finished: 0
[監視] 10:05:02  経過 0:05:00 / 1:10:00  ステージ1 RAMP: Ramp-Up 中 50%。定常状態の予定 10:10:02（あと 0:05:00）
       負荷倍率 計測 1.000・背景 1.000 ／ 動作中の API 10 / 10 ／ Active スレッド 243 / 483（API 242 / 482 ＋ 負荷倍率コントローラ 1。起動待ち 240・終了 0）
       直近 30 秒: 送信 64.12 件/s（目標 132.10 件/s の 48.5%）／ エラー 0 件 ／ 平均応答 25 ms
  API    区分  グループ  Active /  計画  起動待ち   終了  状態            送信 件/s   目標 件/s  達成率  エラー  平均 ms  名前
  API01  計測  IN           110 /   220       110      0  起動中             30.597      61.111     50%       0       25  販売条件チェック
  API06  背景  IN             2 /     2         0      0  動作中              0.033       0.030       -       0       31  申込進捗状況照会
[監視] 10:09:59 ● 全スレッドが起動しました（Ramp-Up 完了）: 起動 482 / 482 スレッド（Active 482） ／ 動作中の API 10 / 10（経過 0:09:57）
====================================================================================================
[監視] 10:10:02 ★ 定常状態に移行しました（ステージ1・負荷倍率 計測 1.000・背景 1.000。経過 0:10:00）
       起動 482 / 482 スレッド（Active 482） ／ 動作中の API 10 / 10 ／ 直近 30 秒の送信量 128.90 件/s（目標 132.10 件/s の 97.6%）。目標の ±5% 以内
       安定待ち（SETTLE）～10:15:02 → 評価区間（EVAL）10:15:02～11:10:02（この区間の送信量を目標の ±5% で判定します）
====================================================================================================
[監視] 10:15:02 ◆ ステージ1 の評価区間（EVAL）を開始しました: 10:15:02～11:10:02（この区間の送信量を目標の ±5% で判定します）
summary +   3963 in 00:00:30 =  132.1/s Avg:    25 Min:     9 Max:   118 Err:     0 (0.00%) Active: 483 Started: 483 Finished: 0
[監視] 10:42:32  経過 0:42:30 / 1:10:00  ステージ1 EVAL: 定常状態・評価区間 ～11:10:02（あと 0:27:30）
       負荷倍率 計測 1.000・背景 1.000 ／ 動作中の API 10 / 10 ／ Active スレッド 483 / 483（API 482 / 482 ＋ 負荷倍率コントローラ 1。起動待ち 0・終了 0）
       直近 30 秒: 送信 132.03 件/s（目標 132.10 件/s の 99.9%）／ エラー 0 件 ／ 平均応答 25 ms
  API    区分  グループ  Active /  計画  起動待ち   終了  状態            送信 件/s   目標 件/s  達成率  エラー  平均 ms  名前
  API01  計測  IN           220 /   220         0      0  動作中             61.100      61.111    100%       0       25  販売条件チェック
  API06  背景  IN             2 /     2         0      0  動作中              0.033       0.030       -       0       31  申込進捗状況照会
  --- 定常期間の推移（30 秒ごとの直近 6 回。左が古く、右端が今回 ／ Active = スレッドグループの動作中のスレッド数（summary の行の Active: と同じ数え方）／ …） ---
  API     計画   Active の推移                    達成率の推移                     平均 ms の推移                      使用率  状態
  API01    220   220  220  220  220  220  220    100%  99% 100% 101% 100% 100%       25    25    26    25    25    25      1%  動作中
  API06      2     2    2    2    2    2    2       -    -    -    -    -    -       31     -    31     -    32    31      0%  動作中
  合計     482   482  482  482  482  482  482    100%  99% 100% 101% 100% 100%       25    25    26    25    26    25      1%
  動作中の API    10   10   10   10   10   10   （送信する API 10 件）
```

| 表示 | 内容 |
|---|---|
| 定期の表示 | `MONITOR_SEC` 秒ごと（既定 30 秒。summary の行の約 2 秒後）。1 行目 = 時刻・経過 / 総実行時間・ステージと区間（RAMP / SETTLE / EVAL / TRANS）・Ramp-Up の進み具合と定常状態の予定の時刻（定常状態を確認する前は、その理由）、2 行目 = 負荷倍率・動作中の API の数（終了した API）・Active スレッド数の合計（summary の `Active:` と同じ数え方。起動待ち・終了の合計）、3 行目 = 直近の送信量と目標・エラー件数・平均応答時間。続けて API ごとの表 |
| API ごとの表 | Active（動作中のスレッド数）/ 計画 / 起動待ち（Ramp-Up でまだ起動していない数）/ 終了（終了したスレッド数）、状態（起動待ち / 起動中 / 動作中 / 一部終了 / 終了。連続実行モードの API は `(M00)` を付けて M00 の値）、直近の送信量（件/s）と目標（件/s = 送信量 × 現在の負荷倍率）、達成率（送信 ÷ 目標。直近の目標の件数が 20 件未満の API は `-`）、エラー件数、平均応答時間、API 名。送信しない API（対象外・送信量 0・無効）は表の下に 1 行でまとめる |
| 定常期間の推移 | 定常期間（最初の Ramp-Up の後。段階増加（P3）の段階間 Ramp-Up を含む）の定期の表示に続けて表示。API ごとに、計画・Active スレッド数（スレッドグループの動作中のスレッド数。summary の `Active:` と同じ数え方。連続実行モードの API は M00 の値）・達成率・平均応答時間の直近 6 回分（左が古く、右端が今回）と、今回の使用率（スレッドが応答を待っていた割合）・状態（動作中 / 一部終了 / 終了。`*` = 送信間隔が長いための正常な終了。スレッドが動作中なのに、今回の目標の件数が 3 件以上で応答が 0 件の場合は `・送信なし`）。最後の 2 行は **合計**（Active スレッド数の合計 = summary の `Active:` から負荷倍率コントローラの 1 を除いた数・全体の達成率・平均応答時間の推移）と **動作中の API**（Active が 1 以上の API の数の推移と、Active が 0 になった API）。値は定常期間に入ってからのもので、表示のたびに 1 回分ずつ加わる（perf_manual 構成は定常稼働の指示を受け付けた後。13.8） |
| ▲ 試験を開始しました | 開始時に、パターン・送信する API とスレッド数・所要時間と、ステージごとの Ramp-Up（段階間 Ramp-Up）の時間・定常状態の予定の時刻・評価区間の開始の時刻を表示。段階増加（P3）の段階間 Ramp-Up の開始も ▲ で表示 |
| ● 全スレッドが起動しました | すべての API のスレッドが起動した（起動待ちが 0 になった）とき（Ramp-Up 完了） |
| ★ 定常状態に移行しました | Ramp-Up（段階間 Ramp-Up）の予定の時刻を過ぎ、**全スレッドが起動済み** で、**直近 30 秒の送信量が目標の ±`TOLERANCE_PCT`%（既定 5%）以内** になったとき（直近の目標の件数が 20 件未満の場合は送信量では確かめない。記録が 10 秒に満たない間は待つ）。予定の時刻より遅れた場合は、その時間も表示。1 つのステージで 1 回 |
| ■ 定常状態になるのを待っています | 予定の時刻になっても定常状態を確認できないとき、その理由（起動待ちのスレッドの数・直近の送信量と目標の比）を 1 回表示。その後、定常状態になると ★ を表示 |
| ◆ 評価区間を開始しました | 安定待ち（SETTLE）が終わり、評価区間（EVAL）に入ったとき。定常状態を確認できないまま評価区間に入った場合は `[注意]` も表示（評価区間の送信量の判定が NG になる可能性がある） |
| [警告] スレッドが予定より早く終了しました | 1 スレッドの送信間隔が残りの時間より短いのに、スレッドが終了した状態が 3 秒以上続いたとき（スレッドグループごとに 1 回）。jmeter.log でスレッドが止まった理由を確かめる |
| ■ 予定の全区間が終わります | 最後の負荷倍率の更新のとき。この後、集計 CSV・HTML レポートを作成して JMeter が終了する |

- 送信量の少ない API は、1 スレッドの送信間隔（スレッド数 ÷（送信量[件/s] × 負荷倍率））が残りの時間より長くなると、送信の後にスレッドが終了します（JMeter の仕様: 定スループットタイマーの待ち時間が終了時刻を越えるスレッドは止まります）。p0（10% のため送信間隔が 10 倍）や短い試験、全区間の終わりの直前に起こります。この終了は正常のため、表の「終了」に `*` を付け、表の下に API ごとの送信間隔を表示します（`[警告]` は出しません）。summary の行の `Finished:` も同じ数だけ増えます。
- summary の行の `Active:` は全スレッドグループの合計のため、定常期間に動作している API の数と、どの API のスレッドがどの回から減ったかは、定常期間の推移（API ごとの Active の列・合計・動作中の API の行）で確かめます。Active が減った API が `[警告]`（予定より早い終了）なら jmeter.log で理由を確かめ、`*`（送信間隔が長いための終了）なら正常です。
- 定常状態の確認に使う「直近 30 秒」には、Ramp-Up の終わりの部分も含まれます。Ramp-Up が 600 秒の場合は予定の時刻にほぼ目標どおりになるため、予定の時刻に ★ を表示します。Ramp-Up が短い場合（p0 の 60 秒など）は、送信量が目標の ±5% に入るまでの十数秒後に ★ を表示します。
- 間隔は `-JMONITOR_SEC=60` や props/JMX名_env.properties の `MONITOR_SEC` で変更できます。0 にすると定期の表示をしません（出来事は表示します）。長時間の試験（P2 など）では 60～300 秒にすると、コンソールの行数を減らせます。実行スクリプトは、開始前の実行計画の「実行中の表示」に間隔とその指定元を表示します。
- **定常状態移行後の画面描画負荷を抑えたい場合（`STEADY_SUMMARY_ONLY`）**: 実行スクリプトの `--steady-summary-only`（環境変数 `PERF_STEADY_SUMMARY_ONLY=1`、または `-JSTEADY_SUMMARY_ONLY=true` / `props/JMX名_env.properties` の `STEADY_SUMMARY_ONLY=true`）を指定できます。既定（`false`）では JMeter の summary 表示に続けて `[監視]` の拡張表示を行いますが、`true` を指定すると、Ramp-Up 中の `[監視]` と `★ 定常状態に移行しました`（未確認のまま評価区間に入った場合は評価区間開始）までは通常表示し、定常移行後はコンソールに **JMeter CLI 標準の `summary +` / `summary =` のみ** を表示します（`[監視]` 定期表・定常期間の推移・中間出来事・実行スクリプトの `[進捗] [実行中]` を抑止。`jmeter.log` の `PERF 監視` 記録・全区間の終わり `■`・`[終了処理 1/4～4/4]`・`[完了]` バナー・集計 CSV は通常どおり出力されます）。
- 表示する文字は、Windows のコンソール（MS932）で表せる文字だけです。Linux はロケールの文字コード（ロケールが未設定の場合は UTF-8）で表示します。Git Bash で動かす run_JMX名.sh は、端末と同じ UTF-8 で表示するよう、JMeter に `-Dsun.stdout.encoding=UTF-8` を渡します。
- C02 は表示だけの要素です（7.8）。表示に失敗した場合は、jmeter.log に `PERF C02: 実行中の状況表示に失敗しました（負荷の制御は続けます）` を 1 回だけ出して、試験を続けます。前の版で生成した JMX には C02 がありません（実行スクリプトは、実行計画の「実行中の表示」に「summary の行だけです」と表示します。generate し直すと表示します）。

#### jmeter.log

jmeter.log（実行スクリプトでは `jmeter_<RUN_ID>.log`）には、`PERF` で始まる行が出力されます。

| 出力のタイミング | 内容（例） |
|---|---|
| 開始時（S01） | 実行計画の全文（パターン・負荷倍率・時間・区間・API 別の送信量とスレッド数） |
| T0 の確定（C01 の初回） | `PERF 基準時刻T0=2026/01/01 10:00:00 を確定。区間時刻表: …/perf_windows_<RUN_ID>.csv` |
| 区間の切り替わり | `PERF ▶ ステージ1 EVAL   開始 2026/01/01 10:15:00～2026/01/01 11:10:00  計測倍率 1.000→1.000  背景倍率 1.000→1.000` |
| 1 分ごと | `PERF 経過 0:25:00 / 1:10:00  ステージ1 EVAL  計測倍率=1.000 背景倍率=1.000` |
| コンソールの出来事（C02） | `PERF 監視 ★ 定常状態に移行しました（ステージ1・負荷倍率 計測 1.000・背景 1.000。経過 0:10:00）`（▲ ● ★ ■ ◆ は INFO、[注意] [警告] は WARN） |
| 終了時（Z01） | 評価区間の判定結果、NG の件数、集計 CSV のパス（14.9） |

このほか、30 秒ごとの途中経過（`summary +` / `summary =` の行）がコンソールとログに出力され、C02 の定期の表示が「`監視`」で始まる行（表は続く行）で出力されます（`PERF` を付けないため、Excel レポートの PERF のログには載りません）。長時間の試験では `grep 'PERF' jmeter_*.log | tail` で進み具合を、`grep 'PERF 監視' jmeter_*.log` で定常状態に移行した時刻などを確認できます。実行スクリプトは、終了後の実行結果に「立ち上がり・定常状態」として「PERF 監視」の出来事の一覧を表示し、run_summary にも残します。

jmeter.log は Java の既定の文字コード（日本語の Windows は MS932、Linux はロケールの文字コード）で書かれます。Windows で確認する場合は `Select-String -LiteralPath <jmeter.log> -SimpleMatch 'PERF 監視' -Encoding Default`（Windows PowerShell 5.1）のように読みます（実行スクリプトは自動で判別します）。

### 13.3 停止

| 方法 | 動き |
|---|---|
| JMeter の bin フォルダの `shutdown.sh`（Windows は `shutdown.cmd`） | 実行中のリクエストの完了を待って停止。その後 Z00 が動き、集計 CSV も出力される |
| `stoptest.sh`（Windows は `stoptest.cmd`） | すぐに停止（実行中のリクエストは中断） |
| `kill -9`・端末の強制切断 | 集計 CSV と HTML レポートが作られない |

途中で止めた場合も、集計 CSV が必要なら shutdown を使ってください。停止までに実行された区間の分が集計されます（予定の区間はすべて行として出力され、実行されなかった区間は件数 0 になります）。

### 13.4 JMeter GUI での確認

GUI モードは動作確認・デバッグ用です。負荷試験は必ず CLI モードで実行してください。

```bash
jmeter -t perf_test.jmx -q props/perf_test_env.properties -q props/perf_test_p0_smoke.properties \
  -JRAMPUP_SEC=10 -JHOLD_SEC=60 -JSETTLE_SEC=0 '-JRESULT_DIR=~/results_gui'
```

- 無効で生成されている「結果ツリー」などのリスナーを有効にしてから実行します（確認後は無効に戻す）。
- スレッドグループのスレッド数などの欄は式（`${__P(PERF_TH_…)}`）のまま残してください。
- GUI で続けて実行しても、S01 が前回の内部の値を消去してから計算し直します。
- `-q` を付けずに GUI を起動すると、props の値（接続先・JTL の追加列など）は反映されません（JMX の既定値で動きます）。

### 13.5 ツールの run コマンドとの関係

ツールの run コマンド（`./jmeter_api_tool.sh run -t JMX`）は、props/ のファイルを読み込みません。そのため perf 構成の JMX を run コマンドで実行すると、JMX の既定値（`PATTERN=P1` など）で動き、JTL に追加列も出力されません。perf 構成は run/ の実行スクリプト（または 12.5 のコマンド）で実行してください。`--threads` / `--loops` などの run コマンドのオプションは perf 構成では使われません。

### 13.6 実行環境の目安

- ヒープは、約 700 スレッド・毎秒 200 件程度の規模で 4GB を目安としています（実行スクリプトの既定）。これより大きい規模では `HEAP` を増やしてください。
- スレッド数が多い場合は、OS のファイルディスクリプタの上限（Linux は `ulimit -n`）やエフェメラルポートの範囲も確認します。
- 長時間の試験では、負荷をかけるマシンのスリープ・省電力の設定を無効にしておきます。
- perf 構成は 1 台の JMeter で実行する前提で送信量を計算します。JMeter の分散実行（`-R`）を使うと、各サーバが同じ計画を実行するため送信量がサーバ台数倍になり、集計 CSV もサーバごとに作られます。

### 13.7 リアルタイム監視（任意）

「任意_リアルタイム監視」で始まる名前の Backend Listener（既定は無効）を有効にすると、試験中に API 別のスループット・応答時間を時系列データベースへ送信できます。送信先は `-JINFLUXDB_URL=…`（または props に追記）で指定します。受け側の環境がある場合だけ有効にしてください。

### 13.8 定常稼働への移行を人が判断する（perf_manual 構成）

perf 構成は、Ramp-Up の予定の時刻が過ぎると自動で定常状態に移り、評価区間（EVAL）を始めます。設定 `jmx_structure` を **`perf_manual`** にして生成すると、この自動の移行の代わりに、**人の判断**をはさむ構成になります。JMX の要素・負荷パターン・集計は perf 構成と同じで、違うのは C01・C02 と実行スクリプトです（perf 構成の出力は変わりません）。

1. **1 回目の起動（立ち上げ）**: `./run/run_JMX名.sh p1`（Windows: `run\run_JMX名.bat p1`）。実行計画を確認して `y` で開始します。Ramp-Up の後は **1 段目の負荷のまま**、定常稼働の指示を待ちます（この間の区間は SETTLE。評価の対象外）。
2. **立ち上がりの確認**: コンソールの `[監視]` の表示で、API 別の Active スレッド数・達成率・平均応答時間の推移と、立ち上がりの判定を確かめます。条件を `READY_COUNT` 回続けて満たすと `◎` を表示します。
3. **2 回目の起動（定常稼働の指示）**: 別の端末（Windows は別のウインドウ）で `./run/run_JMX名.sh steady`。実行中の試験の状況を表示し、`y` で指示します。JMeter は**負荷を止めずに**、指示を受け付けた時刻から評価区間（`HOLD_SEC` 秒）を始めます。P3 の 2 段目以降は、perf 構成と同じく段階間 Ramp-Up → 安定待ち → 評価区間 に自動で進みます。

```bash
# 設定 jmx_structure を perf_manual にしてから生成（記入例: input/stb4/api_definition_stb4_manual_settings.csv）
./jmeter_api_tool.sh generate -i input/perf_api.csv -s input/perf_api_manual_settings.csv -o output/perf_manual
cd output/perf_manual
./run/run_perf_test.sh p1        # 立ち上げ（Ramp-Up の後、定常稼働の指示を待つ）
./run/run_perf_test.sh status    # 別の端末で: 状況（立ち上がりの判定・最新の [監視] の表示）を表示するだけ
./run/run_perf_test.sh steady    # 別の端末で: 状況を表示 → y で定常稼働（評価区間）へ移行
./run/run_perf_test.sh stop      # 別の端末で: 試験を中止（実行中のリクエストの完了を待って停止。集計 CSV は出力）
```

立ち上げの間の `[監視]` の表示（13.2 の定期の表示に続けて、立ち上がりの推移と判定を表示します）:

```text
  --- 立ち上がりの推移（30 秒ごとの直近 6 回。左が古く、右端が今回 ／ 達成率 = 送信 ÷ 目標（目標の件数が 20 件未満は -）／ 使用率 = スレッドが応答を待っていた割合 ／ …） ---
  API     計画   Active の推移                    達成率の推移                     平均 ms の推移                      使用率  判定
  API01    220   110  220  220  220  220  220     50%  97%  99% 100%  99%  99%       25    26    25    25    25    25      1%  OK
  API09      5     3    5    5    5    5    5       -    -    -    -    -    -       25    24    25    25    25    25      1%  OK
  [立ち上がりの判定] 全スレッドの起動 ○ 482 / 482 ／ 送信量 ○ 目標の ±5% 以内 10 / 10 API（全体 99%） ／ エラー率 ○ 0.00%（上限 1%）→ 続けて満たした回数 3 / 3  ◎ 定常稼働へ移行できます
  → 定常稼働へ移行する場合は、別の端末で ./run/run_perf_test.sh steady を実行してください（上限 11:10:02 まで指示を待ちます）
====================================================================================================
[監視] 10:12:34 ★ 定常稼働に移行しました（定常稼働の指示 10:12:34 を受け付け（2026-01-01 10:12:33 tester@pc01）。経過 0:12:32）
       評価区間（EVAL）ステージ1 10:12:34～11:12:34（この区間の送信量を目標の ±5% で判定します）
       試験の終了予定 2026/01/01 11:12:34（総実行時間 1:12:32）
       指示の時点の立ち上がりの判定: ◎ 条件を満たしています（3 / 3 回）／ 起動 482 / 482 スレッド（Active 482） ／ 動作中の API 10 / 10
====================================================================================================
```

定常稼働に移行した後の `[監視]` の表示では、既定（`STEADY_SUMMARY_ONLY=false`）では立ち上がりの推移・判定の代わりに「定常期間の推移」（13.2 と同じ表。API ごとの Active スレッド数と、合計・動作中の API の数の直近 6 回分）を表示します（値は定常稼働に入ってからのもの）。画面描画負荷を抑えたい場合に `--steady-summary-only`（または `-JSTEADY_SUMMARY_ONLY=true` / `PERF_STEADY_SUMMARY_ONLY=1`）を指定すると、立ち上げ中の推移・判定・`◎` と `★`（Ramp-Up 中の早期 `steady` 時は評価区間 `◆` 開始）までは通常どおり表示し、定常稼働移行後はコンソールを **JMeter CLI 標準の `summary +` / `summary =` 表示のみ** に切り替えます（`jmeter.log` の `PERF 監視` 記録・`■`・`[終了処理 1/4～4/4]`・`[完了]` バナー・集計 CSV は維持）。

| 項目 | perf_manual 構成の動き |
|---|---|
| 立ち上がりの推移 | `MONITOR_SEC` 秒ごと（既定 30 秒）に、API 別の Active スレッド数・達成率（送信 ÷ 目標）・平均応答時間の直近 6 回分と、スレッドの使用率（応答を待っていた時間 ÷（間隔 × Active スレッド数））を表示。使用率が 80% 以上の API は `[注意]`（スレッドが足りなくなりつつあるため、`APIxx_THREADS` で増やすか `DESIGN_RT_SEC_M` / `_B` を見直す） |
| 立ち上がりの判定 | 条件 = **全スレッドが起動済み** ／ **送信量が目標の ±`TOLERANCE_PCT`% 以内**（全体と API 別）／ **エラー率が `READY_ERROR_PCT`% 以下**。`READY_COUNT` 回続けて満たすと `◎ 立ち上がりの条件を満たしました`、満たさなくなると `△` を表示。件数の多い API（今回の目標の件数が 100 件以上）は今回の値で、件数の少ない API は直近 `READY_COUNT` 回分の合計で確かめる（合計でも目標の件数が 20 件未満の API は送信量では確かめない）。`◎` は目安で、移行するかは人が判断する |
| 定常期間の推移 | 定常稼働に移行した後は、立ち上がりの推移・判定の代わりに、API ごとの Active スレッド数・達成率・平均応答時間の直近 6 回分と、合計・動作中の API の数（Active が 1 以上の API の数）の推移を表示（13.2。定常稼働に入ってからの値）。`status` / `steady` が表示する最新の `[監視]` の表示（`perf_status_<RUN_ID>.txt`）にも含む（`STEADY_SUMMARY_ONLY=true` 時は定常稼働移行後のコンソール拡張表示を省略し、JMeter CLI 標準サマリーのみを表示） |
| 定常稼働の指示（steady） | `results/` の中の実行中の試験（状況の更新が 30 秒以内）の状況を表示し、`y` で結果フォルダに `steady_<RUN_ID>.flag` を作る（対話確認中に `r` を入力すると最新状況を再読込）。1 回目の起動時に Windows / Linux（GUI・tmux 等）では `steady` 操作用の別コンソールを自動起動できる（抑止する場合は `--no-steady-console` / `PERF_NO_STEADY_CONSOLE=1`）。JMX の C01 が 1 秒以内に受け付け、その時刻からステージ1 の評価区間を始め、区間時刻表を書き直して各スレッドの終了時刻を設定し直す。Ramp-Up の途中で指示した場合は、Ramp-Up の終わりから。条件を満たしていない（`◎` の前）場合や待機中の予期せぬ終了・`on_sample_error` 設定時は警告を表示する。また全区間終了時は低頻度 API のタイマー待機を即時起床（`perf-end-wakeup`）して速やかに終了処理へ移行する |
| 状況の確認（status）・中止（stop） | `status` は状況を表示するだけ。`stop` は `y` で `stop_<RUN_ID>.flag` を作り、実行中のリクエストの完了を待って試験を終了する（集計 CSV・HTML レポート・zip を作る）。実行中の試験が複数ある場合は `steady RUN_ID` のように指定する。`-y` / `--yes` で確認を省略 |
| 指示を待つ上限 | `STARTUP_WAIT_SEC` 秒（既定 3600。Ramp-Up の終わりから）。指示が無いまま過ぎると試験を終了する（集計 CSV は出力。評価区間は無い）。上限の 5 分前・1 分前に `[注意]` を表示 |
| 実行状況のファイル | 実行中は結果フォルダの `perf_status_<RUN_ID>.txt` に、状態（STARTUP = 立ち上げ中 / STEADY = 定常稼働中 / END = 終了処理中）・時刻・立ち上がりの判定・最新の `[監視]` の表示を約 2 秒ごとに書く（`steady` / `status` / `stop` が読む） |
| 実行計画・所要時間 | 実行計画に「定常稼働への移行」「立ち上がりの判定」の行と、所要時間（指示の時刻 S ＋ 定常 × 段階 ＋ 段階間 Ramp-Up。最短 = Ramp-Up の終わりに指示した場合 ／ 最長 = 指示を待つ上限の直前に指示した場合）を表示。段階ごとの定常の時刻は `S+0:00:00～S+1:00:00` のように S からの経過で表示。perf_plan には、指示を受け付けたときに確定した区間と総実行時間を追記する |
| 実行結果 | 終了後に「定常稼働への移行」（指示を受け付けた時刻・評価区間の開始・終了予定、または移行しなかった理由）と、立ち上がり・定常稼働の出来事（▲ ● ◎ △ ★ ◆ ■）の一覧を表示。Excel レポート（14.11）は、指示を受け付けずに終わった試験（評価区間が無い）を問題点 R20（警告）で知らせる |

- 追加のプロパティ（11.2）: `STARTUP_WAIT_SEC`・`READY_COUNT`・`READY_ERROR_PCT`。props/JMX名_env.properties に記入してあります。perf_manual では `MONITOR_SEC` は 1 以上です（立ち上がりの判定もこの間隔で行います）。`SETTLE_SEC` は 2 段目以降（段階間 Ramp-Up の後）の安定待ちです（ステージ1 は、指示の時刻から評価区間です）。
- JMeter のプロセスは 1 つのままです（1 回目の起動の JMeter が最後まで動き、2 回目の起動は指示のファイルを作るだけです）。立ち上げで温まった接続・キャッシュの状態のまま、評価区間に入ります。
- 各スレッドの終了時刻の設定し直しは、JMeter 5.6.3 のスレッドグループの内部を参照して行います。参照できない場合は、jmeter.log に記録し、終了予定の時刻に停止を指示します。
- jmeter コマンドを直接使う場合（12.5）は、別の端末で結果フォルダに `steady_<RUN_ID>.flag`（中止は `stop_<RUN_ID>.flag`）を作ると指示になります（作るファイルのパスは、コンソールの `▲` の行に表示します）。この試験の開始より前に作られた指示のファイルは使いません。
- `shutdown.sh` / `shutdown.cmd` でも止められます（13.3。集計 CSV は出力します）。perf 構成と同じく、`generate -u`・`merge` には対応していません。
- 実行スクリプトは JMX の構成に合わせて作ります。構成を perf と perf_manual で切り替えて generate した場合に、既にある run/ のファイルが別の構成のものなら警告を表示します（run/ のファイルを削除してから generate するか、`-f` / `-Force` で作り直します）。perf_manual の実行スクリプトは、perf 構成の JMX では開始しません。

---

## 14. 結果の確認

### 14.1 出力先

実行スクリプトを使った場合、`JMX のフォルダ/results/<RUN_ID>/` に次のファイルが作られます。

| ファイル | 作成のタイミング | 内容 |
|---|---|---|
| `perf_plan_<RUN_ID>.txt` | 開始時（S01） | 実行計画（14.2） |
| `perf_windows_<RUN_ID>.csv` | T0 の確定時（C01） | 区間の開始・終了時刻（14.3） |
| `perf_report_cmds_<RUN_ID>.txt` | T0 の確定時（C01） | 評価区間・集計グループ別などの HTML レポートを作るコマンド（14.6） |
| `perf_summary_<RUN_ID>.csv` | 終了時（Z01） | API 別・小計・総合計 × 段階 × 区間の集計と判定（14.4） |
| `perf_minutely_<RUN_ID>.csv` | 終了時（Z01） | 1 分ごとの API 別の送信件数（14.5） |
| `result_<RUN_ID>.jtl` | 実行中 | 全サンプルの結果（追加列付き。14.7） |
| `jmeter_<RUN_ID>.log` | 実行中 | JMeter のログ（PERF の行。13.2・14.9） |
| `report_all/index.html` | 終了後 | 全区間の HTML レポート（14.8） |
| `error_detail.xml` | 実行中 | 失敗したリクエストの詳細（失敗があった場合に記録。14.10） |
| `debug_requests_<RUN_ID>.txt` | 実行中（D01。--debug の場合だけ） | 1 リクエスト 1 行のデバッグログ（14.12） |

CSV（perf_summary / perf_minutely / perf_windows）は UTF-8（BOM 付き）・改行 CRLF で、Excel でそのまま開けます。

### 14.2 実行計画（perf_plan_<RUN_ID>.txt）

試験の条件と、S01 が計算した値の一覧です。実行前の確認に使います（jmeter.log にも同じ内容が出力されます）。

```text
==================== 性能試験 実行計画 ====================
パターン          : P1_PEAK（ピーク負荷）  (PATTERN=P1)
負荷倍率（段階）  : 1.0000
Ramp-Up           : 600 秒 ／ 段階間Ramp-Up: 300 秒 ／ 定常(各段階): 3600 秒（うち安定待ち 300 秒）
総実行時間        : 4200 秒 (1:10:00)
計測APIの呼出方式 : independent ／ 背景負荷の倍率: follow
結果の出力先      : /opt/perf/results/P1_20260101_100000（RUN_ID=P1_20260101_100000）
--- 区間（T0 からの経過） ---
  ステージ1 RAMP         0～    600秒 (0:00:00～0:10:00)  計測倍率 1.000→1.000  背景倍率 1.000→1.000
  ステージ1 SETTLE     600～    900秒 (0:10:00～0:15:00)  計測倍率 1.000→1.000  背景倍率 1.000→1.000
  ステージ1 EVAL       900～   4200秒 (0:15:00～1:10:00)  計測倍率 1.000→1.000  背景倍率 1.000→1.000
--- API別 送信量とスレッド数 ---
  API01_APP1_計測_商品検索 [計測/APP1] 100%=  10.0000件/s(    36000件/時)  最大倍率時=  10.0000件/s  スレッド=36[自動]  1スレッドの送信間隔(最大倍率時)=3.60秒
  …
  API05_APP2_背景_ポイント照会 [背景/APP2] 100%=   0.1000件/s(      360件/時)  最大倍率時=   0.1000件/s  スレッド=2[自動]  1スレッドの送信間隔(最大倍率時)=20.00秒
============================================================
```

（実際の出力では API 名の後ろが桁ぞろえされます。）

スレッド数の後ろの `[…]` は、`自動`（算出）/ `指定`（`APIxx_THREADS`）/ `送信しない`（送信量 0）/ `対象外`（`SEND_ONLY`。11.5）/ `無効`（有効 = N）/ `M00で実行`（連続実行モード）を表します。連続実行モードの場合は、最後に `M00（連続実行モード）スレッド=… 1反復で API01→API02 を順に送信` の行が加わります。

### 14.3 区間時刻表（perf_windows_<RUN_ID>.csv）

| 列 | 内容 |
|---|---|
| `STAGE_NO` / `PHASE` | 段階番号 / 区間 |
| `FACTOR_M_START` / `FACTOR_M_END` | 区間の開始・終了時の計測の負荷倍率 |
| `FACTOR_B_START` / `FACTOR_B_END` | 区間の開始・終了時の背景の負荷倍率 |
| `START` / `END` | 開始・終了時刻（yyyy/MM/dd HH:mm:ss） |
| `DURATION_SEC` | 長さ（秒） |
| `START_MS` / `END_MS` | 開始・終了時刻（エポックミリ秒。JTL の timeStamp と比較できる） |
| `REPORT_START_DATE` / `REPORT_END_DATE` | HTML レポートの期間指定用の時刻（yyyyMMddHHmmss。区間の内側に丸め: 開始は切り上げ・終了は切り捨て） |

### 14.4 集計 CSV（perf_summary_<RUN_ID>.csv）

区間（perf_windows の各行）ごとに、API 別の行と小計・合計の行を出力します。

行の種類（`ROW_TYPE` / `API_ID`）:

| ROW_TYPE | API_ID | 内容 |
|---|---|---|
| API | `APIxx` | API ごと |
| SUBTOTAL | `SUB_M` | 【小計】計測API（計測 API の合計） |
| SUBTOTAL | `SUB_B_グループ` | 【小計】背景負荷 グループ（背景 API の集計グループ別。API一覧の並び順） |
| SUBTOTAL | `SUB_B` | 【小計】背景負荷 合計 |
| SUBTOTAL | `CONT_グループ` | 【グループ計】グループ（計測+背景） |
| SUBTOTAL | `TOTAL` | 【総合計】全API |

（計測 API が無い場合は SUB_M、背景 API が無い場合は SUB_B・SUB_B_… を出力しません。）

列:

| 列 | 内容 |
|---|---|
| `RUN_ID` / `PATTERN` | 実行 ID / パターン |
| `STAGE_NO` / `PHASE` | 段階番号 / 区間 |
| `WINDOW_START` / `WINDOW_END` / `WINDOW_SEC` | 区間の開始・終了時刻と長さ（秒） |
| `ROW_TYPE` / `API_ID` / `CONTAINER` / `CATEGORY` / `LABEL` | 行の種類・API の番号（または小計の種類）・集計グループ・区分・名前 |
| `TARGET_FACTOR` | 区間の平均の負荷倍率（RAMP は 0 から増やす区間のため段階の倍率の 1/2、TRANS は開始と終了の平均）。グループ計・総合計は空欄 |
| `TARGET_TPS` / `TARGET_COUNT` | 目標の件/s（= 送信量 ÷ 3600 × TARGET_FACTOR。小計は合計）/ 目標件数（× 区間の秒数） |
| `ACTUAL_COUNT` / `ACTUAL_TPS` | 実績の件数 / 件/s（件数 ÷ 区間の秒数） |
| `DEVIATION_PCT` | 目標との差（%）=（実績 − 目標）÷ 目標 × 100 |
| `JUDGE` | 判定（下表） |
| `ERROR_COUNT` / `ERROR_PCT` | エラー件数 / エラー率（%） |
| `AVG_MS` / `MIN_MS` / `P50_MS` / `P90_MS` / `P95_MS` / `P99_MS` / `MAX_MS` | 応答時間（平均・最小・パーセンタイル・最大。ミリ秒） |
| `AVG_LATENCY_MS` / `AVG_CONNECT_MS` | 平均 Latency（最初の 1 バイトの受信まで）/ 平均 Connect（接続の確立） |
| `PER_MIN_TARGET` / `PER_MIN_MIN` / `PER_MIN_MAX` / `PER_MIN_MAX_DEV_PCT` | 区間に完全に含まれる各 1 分の件数の、目標（件/分）・最小・最大・目標からの最大の乖離（%）。送信量の安定性の確認用 |

判定（`JUDGE`）:

| 区間 | 値 | 条件 |
|---|---|---|
| EVAL | `OK` | \|実績 − 目標\| ÷ 目標 ≦ `TOLERANCE_PCT`（既定 5%） |
| EVAL | `NG` | 上の範囲外 |
| EVAL | `参考（目標件数20件未満）` | 目標件数が 20 件未満（統計的に少ないため判定しない） |
| EVAL | `-` | 目標が 0（送信量 0・無効な API） |
| SETTLE | `参考（安定待ち）` | — |
| RAMP / TRANS | `対象外` | — |

集計の補足:

- 区間・段階は **送信開始時刻** で決まります。
- 集計の対象は API の HTTP リクエストだけです（setUp の JSR223 Sampler など、API 以外のサンプルは含みません）。END のサンプルも含みません。
- 応答時間の分布は、0～9,999ms を 1ms 刻み、10,000～59,999ms を 10ms 刻み、60,000ms 以上を 1 区分で数えます。パーセンタイルは、10 秒以上では 10ms 単位の近似値、60 秒以上では 60000 と表示します（最大値は MAX_MS で確認してください）。
- エラー件数は、HTTP のエラー・タイムアウト・接続エラーに加え、検証（応答コード・期待ステータス・応答本文・応答時間上限など）に失敗したサンプルの件数です。
- この集計は JTL とは独立してメモリ上で行います。JTL の出力設定に関係なく作られます。
- `SEND_ONLY` で送信対象を絞り込んだ場合は、送信対象の API の行だけを出力し、小計・総合計も送信対象の API だけで計算します（11.5）。

評価区間の行の例（値は例）:

| STAGE_NO | PHASE | ROW_TYPE | API_ID | TARGET_TPS | ACTUAL_TPS | DEVIATION_PCT | JUDGE | ERROR_COUNT | P90_MS |
|---|---|---|---|---|---|---|---|---|---|
| 1 | EVAL | API | API01 | 10.0000 | 9.9812 | -0.19 | OK | 0 | 182 |
| 1 | EVAL | API | API05 | 0.1000 | 0.0997 | -0.30 | OK | 0 | 95 |
| 1 | EVAL | SUBTOTAL | SUB_M | 15.0000 | 14.9718 | -0.19 | OK | 0 | 175 |
| 1 | EVAL | SUBTOTAL | TOTAL | 18.1000 | 18.0685 | -0.17 | OK | 0 | 170 |

### 14.5 1 分ごとの送信件数（perf_minutely_<RUN_ID>.csv）

| 列 | 内容 |
|---|---|
| `MINUTE_NO` | T0 からの分の番号（1 から） |
| `MINUTE_START` | その分の開始時刻 |
| `STAGE_NO` / `PHASE` | その分の中央の時刻が属する段階・区間 |
| `APIxx` … | API ごとの送信件数（送信開始時刻で数える） |
| `SUB_M` / `SUB_B_グループ` … / `SUB_B` / `TOTAL` | 小計・合計 |

送信量が時間とともに揺れていないか、段階の切り替わりで想定どおりに増えているかを確認できます。行数は総実行時間（分、切り上げ）です。

### 14.6 区間別 HTML レポート（perf_report_cmds_<RUN_ID>.txt）

評価区間（EVAL）だけを対象に HTML レポートを作り直すコマンドの例が、評価区間ごとに書かれています（bash 用）。

| 出力先（`RESULT_DIR` の下） | 対象 |
|---|---|
| `report_S段階_EVAL_ALL` | 全 API |
| `report_S段階_EVAL_G_グループ` | 集計グループごと（計測 + 背景） |
| `report_S段階_EVAL_MEAS` | 計測 API のみ（計測と背景の両方がある場合） |
| `report_S段階_EVAL_BG` | 背景 API のみ（同上） |

```bash
# ステージ1 評価区間（2026/01/01 10:15:00 ～ 2026/01/01 11:10:00）
#  (1) 全API
"${JMETER_HOME}/bin/jmeter" -g "…/result_P1_20260101_100000.jtl" -Jjmeter.reportgenerator.start_date=20260101101500 -Jjmeter.reportgenerator.end_date=20260101111000 -o "…/report_S1_EVAL_ALL"
#  (2) 集計グループ APP1 のみ（計測+背景）
"${JMETER_HOME}/bin/jmeter" -g "…" -Jjmeter.reportgenerator.start_date=… -Jjmeter.reportgenerator.end_date=… -Jjmeter.reportgenerator.sample_filter='^(\QAPI01_APP1_計測_商品検索\E|\QAPI02_APP1_計測_注文登録\E|\QAPI03_APP1_背景_在庫照会\E)$' -o "…/report_S1_EVAL_G_APP1"
```

- 期間は区間の内側に秒単位で丸めています。絞り込み（`sample_filter`）は HTTP リクエストの名前の完全一致です。JMeter で名前を変えた場合は書き換えてください。
- `JMETER_HOME` と出力先は実行環境に合わせて変更します（出力先は空のフォルダであること）。`JTL_FILE` を指定せずに実行した場合、JTL のパスは `<JTLファイルのパス>` と書かれるため置き換えてください。
- Windows で使う場合は、`jmeter.bat` のパスと引用符を Windows の書き方に直してください。

### 14.7 JTL の追加列

props/JMX名_env.properties の `sample_variables` により、JTL（CSV）の末尾に次の列が付きます（共通_集計タグ付与が設定）。Excel のピボットテーブルなどで独自に集計するときに使えます。

| 列 | 内容 |
|---|---|
| `API_ID` | API の番号（API01 など）。API 以外のサンプルは `OTHER` |
| `CONTAINER` | 集計グループ（無い場合は `-`） |
| `CATEGORY` | 計測 / 背景（API 以外は `-`） |
| `STAGE_NO` | 段階番号 |
| `PHASE` | RAMP / SETTLE / EVAL / TRANS / END |
| `TARGET_FACTOR` | 送信時点の目標負荷倍率（計測 / 背景で別。TRANS は補間した値、RAMP は 1 段目の倍率） |

### 14.8 HTML レポート（report_all）

試験の全区間を対象にした JMeter の HTML ダッシュボードです。時間推移のグラフは 1 分単位、APDEX のしきい値は 500ms（満足）/ 1500ms（許容）です。Ramp-Up や段階間を含むため、評価区間だけの統計は 14.6 のコマンドで作るか、集計 CSV を使ってください。

### 14.9 jmeter.log の判定結果

試験の終了時に、評価区間の行ごとの判定がまとめて出力されます。

```text
PERF ==== 評価区間(EVAL)の判定結果（許容 ±5.0%）====
  S1 API01_APP1_計測_商品検索 … 目標   10.0000/s 実績    9.9812/s 差  -0.19% OK     件数    32938 エラー      0 平均    92.4ms P90    182ms
  …
PERF 判定NG件数(小計行含む): 0
PERF 集計CSV: …/perf_summary_P1_20260101_100000.csv
PERF 1分値CSV: …/perf_minutely_P1_20260101_100000.csv
```

（判定が「参考（…）」の行は「参考」と短く表示されます。）

### 14.10 エラー詳細（error_detail.xml）

失敗したリクエストだけを、リクエストヘッダ・本文とレスポンスヘッダ・本文付きで `RESULT_DIR/error_detail.xml` に出力します。JMeter GUI の「結果ツリー」の「Filename」欄でこのファイルを開くと、内容を画面で確認できます。

### 14.11 Excel レポート（jmeter_report.bat。Windows）

Windows では、`jmeter_report.bat` で結果フォルダ（`results/<RUN_ID>/`）のファイルを読み込み、性能試験結果の Excel レポート（.xlsx）を作成できます。Windows PowerShell 5.1 / PowerShell 7 で動作し、Excel・追加モジュールは不要です。Linux サーバで実行した場合は、結果フォルダを Windows にコピーしてから指定します。

```powershell
.\jmeter_report.bat -i output\perf\results\<RUN_ID>           # 結果フォルダを指定
.\jmeter_report.bat -i output\perf\results                    # 結果ファイルの無いフォルダ → その中の最も新しい結果フォルダ
.\jmeter_report.bat -i <結果フォルダ> -Percentile 95 -ResponseTimeLimit 2000 -ErrorRateLimit 0.5   # 判定の基準を変更
.\jmeter_report.bat -i <結果フォルダ> -o C:\work\report.xlsx -Base64   # 出力先を指定・Base64 文字列も出力
.\jmeter_report.bat -Guide                                    # 各数値項目の説明書（docs\JMeter_Report_Metrics_Guide.xlsx）を出力
```

| シート | 内容 |
|---|---|
| サマリー | 総合判定（合格 / 要確認 / 不合格）と理由、試験の概要、主要指標、判定基準と結果、ポイント、問題点・リスクと推奨対応、API 別の結果 |
| API別統計 | API ごとの件数・エラー率・応答時間（平均・中央値・90/95/99%tile・最大）・スループット・通信量・Apdex・判定、応答時間の内訳、スレッドグループ |
| 時系列 / 周期・スパイク分析 / 応答時間分布 / エラー分析 | スループット・応答時間・エラー・スレッド数の推移（グラフ）、1 秒単位の遅延の集中（スパイク）・周期・時刻と原因の手掛かり（遅延の内訳・新規接続と JMeter の再接続・JMeter 側の一時停止の兆候）、パーセンタイルと度数分布、エラーの種類別・API 別の件数と内容 |
| 送信量判定 | 評価区間ごとの API 別・小計の送信量の判定（目標・実績・差・判定）と応答時間（`perf_summary_<RUN_ID>.csv`。無い場合は JTL・`perf_plan`・`perf_windows` から再計算） |
| ステージ別 | 負荷倍率（ステージ）ごとの応答時間・スループット（グラフ）、API 別のステージ別の推移、区間別の集計 |
| 1分値推移 | 1 分ごとの API 別の送信件数（グラフ）と、評価区間の 1 分値の安定性（`perf_minutely_<RUN_ID>.csv` がある場合） |
| ログ分析 / 試験情報 | `jmeter_<RUN_ID>.log` の WARN / ERROR の内容と影響・PERF の行、入力ファイル・件数の照合、判定基準、実行時のプロパティ、実行計画、区間時刻表 |

- 読み込むファイル（ファイル名から自動で判別）: `result_<RUN_ID>.jtl`（`API_ID`・`STAGE_NO`・`PHASE` などの列）・`perf_summary` / `perf_minutely` / `perf_windows_<RUN_ID>.csv`・`perf_plan` / `perf_report_cmds_<RUN_ID>.txt`・`jmeter_<RUN_ID>.log`・`report_all/statistics.json`・`error_detail.xml`。
- 出力先の既定は、結果フォルダの `JMeter_Report_<RUN ID>.xlsx` です（`-o` で変更）。
- 判定の既定値: エラー率 ≦ 1%（`-ErrorRateLimit`）、90%tile ≦ 3,000 ms（`-Percentile` / `-ResponseTimeLimit`）、送信量は評価区間で目標 ±5%（`TOLERANCE_PCT`）。
- 各数値の算出方法・見方と、問題点（重大 / 警告 / 注意）の判定条件・推奨される対応は `docs/JMeter_Report_Metrics_Guide.xlsx` を参照してください。

### 14.12 デバッグログ（debug_requests_<RUN_ID>.txt）

実行スクリプトに `--debug` を付けた場合（デバッグモード）だけ、テストプラン直下の「任意_デバッグログ」（D01）が、HTTP リクエストの応答を受け取るたびに 1 リクエスト 1 行で書き出します。テストデータ（データファイル）やヘッダ設定の値が、それぞれのリクエストで正しく送られているかの確認に使います。`--debug` を付けない場合（本番モード。既定）は書き出しません。

```text
2026-01-01 10:15:03.123 | OK | API01_APP1_計測_商品検索 | POST https://app1.example.local/api/search | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: keyword=K0001, items_1_code=A1 | リクエストヘッダ: Content-Type: application/json; charset=UTF-8, User-ID: u001
2026-01-01 10:15:03.456 | NG | API02_APP1_計測_注文登録 | POST https://app1.example.local/api/order | ステータス: 500 | レスポンスメッセージ: Internal Server Error | リクエストボディ: user_id=u002, qty=2 | リクエストヘッダ: Content-Type: application/json; charset=UTF-8, User-ID: u002 | エラー: HTTPステータスが2xx以外 ／ 応答: {"error":"E001"}
2026-01-01 10:15:04.001 | NG | API03_APP1_背景_在庫照会 | GET https://app1.example.local/api/stock?item=A1 | ステータス: 応答なし | レスポンスメッセージ: java.net.SocketTimeoutException: Read timed out | リクエストボディ: item=A1 | リクエストヘッダ: User-ID: u003 | エラー: java.net.SocketTimeoutException: Read timed out
```

| 項目 | 内容 |
|---|---|
| 送信時刻 | リクエストを送った時刻（ミリ秒まで）。行は応答を受け取った順に追記するため、送信時刻の順とは限らない |
| 結果 | OK / NG（共通_応答コード検証などの検証の結果を含む） |
| HTTP リクエストの名前 | 番号_集計グループ_区分_API名（例: API01_APP1_計測_商品検索） |
| メソッド URL | 実際に送ったメソッドと URL（クエリを含む） |
| ステータス | HTTP ステータスコード。接続できない・タイムアウトなど、応答が無い場合は「応答なし」 |
| レスポンスメッセージ | HTTP の応答メッセージ（OK / Not Found など）。応答が無い場合は例外の名前と内容、空の場合は「なし」 |
| リクエストボディ | URL のクエリとリクエストボディ（JSON / XML / form / multipart）の値を「項目名=値」で並べたもの（JSON の形式のままでは書かない）。項目名はデータファイルの列名（APIxx_項目名）の「項目名」と同じ付け方（配列の要素などは _1・_2… の連番）。解析できない本文は BODY=本文、空の文字列は ""、改行は \n。長い値は途中まで |
| リクエストヘッダ | 送信した HTTP リクエストヘッダを「ヘッダ名: 値」で並べたもの（ヘッダが無い場合は「なし」）。認可情報などの秘密の値（Authorization・Proxy-Authorization・Cookie・Set-Cookie・API-Key・X-Api-Key と、名前に token・secret・password・authorization・api-key を含むヘッダ。URL の user:pass@ も）は `***` にして残さないが、リクエストボディ・クエリの値（業務データ）はそのまま残る |
| エラー | NG の場合だけ。検証の失敗（HTTPステータスが2xx以外 など）・応答の本文の先頭・例外の内容 |
| 注意 | 置換されていない変数（データファイルの 1 行目に無い変数名など）や <EOF> を送った場合だけ |

- ファイルは UTF-8（BOM 付き）です。先頭の 3 行（`#` で始まる行）は説明、最後の行（`# 終了: … 合計 N 件（OK … ／ NG …）`）はテストの終了時に Z01 が書く合計件数です。
- 実行中は `tail -f results/<RUN_ID>/debug_requests_<RUN_ID>.txt`（Windows は `Get-Content -Path … -Wait -Tail 20 -Encoding UTF8`）で確認できます。エラーの行だけを表示するには `grep -F ' | NG | ' …`（Windows は `Select-String -SimpleMatch ' | NG | ' …`）を使います。
- 実行スクリプトは、開始前の確認に「実行モード」（本番 / デバッグ）とデバッグログの場所を、終了後の実行結果に、デバッグログの場所・件数（OK / NG）・API ごとの最初のリクエスト・NG の最初の 3 件を表示します。
- 全リクエストを書き出すため、件数が多いとファイルが大きくなり、書き込みの負荷も試験の結果に影響します。入力データの確認は P0（疎通確認）や `-JHOLD_SEC` で短くした実行で行い、本番の測定は `--debug` を付けずに実行してください。
- jmeter コマンドを直接使う場合は `-JDEBUG_LOG=true`（RESULT_DIR の debug_requests_<RUN_ID>.txt）または `-JDEBUG_LOG=ファイルのパス` を指定します。

---

## 15. 注意事項・制約

- **JMeter 5.6.3 で実行** してください（5.6～5.6.2 は定スループットタイマーの目標値に変数を使うとエラーになります）。負荷試験は CLI（非 GUI）モードで実行します。
- **API 間の値の受け渡し**: スレッドグループが API ごとに分かれるため、ある API で抽出した値はほかの API では使えません。受け渡しが必要な API は負荷区分を「計測」にして `MEAS_MODE=chain` で実行します。
- **共通の応答コード検証**: 「共通_応答コード検証（2xx以外はエラー）」は全 API に適用されます。2xx 以外を期待する API がある場合は、JMeter でこの要素を無効化してください。
- **待機時間**: 待機タイマーは無効の状態で生成されます。有効にすると、その分だけ 1 スレッドの送信間隔の余裕が減り、送信量が目標を下回ることがあります。
- **連番の重複**: 連番はスレッドグループごとに採番されるため、API 間で同じ番号が出ます。
- **スレッド数を GUI で書き換えない**: スレッドグループのスレッド数・Ramp-Up・持続時間は S01 の計算結果を参照する式です。
- **API の追加は API一覧から**: S01 の中の API の定義（番号・区分・集計グループ・名前・送信量）は API一覧から生成されています。JMeter GUI で HTTP リクエストやスレッドグループを追加しても、集計の対象になりません（`OTHER` として扱われます）。API の追加・変更は API一覧で行い、generate で生成し直してください。
- **名前の変更**: HTTP リクエストの名前を JMeter で変えても、`APIxx_` で始まっていれば集計されます。ただし区間別レポートの作成コマンドの絞り込みは元の名前のため、書き換えが必要です。
- **差分更新・マージ**: perf 構成の JMX は generate -u・merge の対象外です。
- **props/・run/ は上書きされない**: 生成し直しても既存の props/・run/ はそのまま残ります。`-f` / `-Force` で作り直すと、退避せずに上書きされます。
- **値の固定された共通変数**: 値に `$ { } ( )` を含む共通変数は JMX に固定値として書かれるため、`-J`・props では変更できません。
- **停止方法**: 集計 CSV が必要な場合は shutdown で停止します。強制終了すると集計 CSV と HTML レポートが作られません。
- **分散実行**: 送信量の計算は 1 台での実行が前提です（13.6）。

---

## 16. トラブルシューティング

| 症状 | 主な原因 | 対処 |
|---|---|---|
| API が 1 件も送られず、すぐに終了する | プロパティの入力誤り（S00 が停止） | jmeter.log の `PERF [入力エラー]` の行を確認し、値を直す（11.3） |
| `MEAS_MODE=chain（連続実行）は計測 API が 2 件以上ある場合だけ指定できます` | 計測 API が 1 件以下 | `MEAS_MODE=independent` で実行するか、API一覧の負荷区分を見直して生成し直す |
| 判定が NG（実績が目標より少ない） | 応答時間が 1 スレッドの送信間隔より長い / エラー・タイムアウトが多い / 負荷をかける側の資源不足 | perf_plan の「1スレッドの送信間隔」と集計 CSV の AVG_MS を比べる。`DESIGN_RT_SEC_M` / `_B` を大きくする、`APIxx_THREADS` で増やす（8.6）。エラーの原因を確認する。JMeter のマシンの CPU・ヒープを確認する |
| 判定が「参考（目標件数20件未満）」ばかり | 送信量が少ない・評価区間が短い（P0 など） | 送信量の多いパターン（P1 など）で判定する。評価区間（`HOLD_SEC − SETTLE_SEC`）を長くする |
| `${M01_BODY}` などがそのまま送信される | 1 行目の変数名と ${変数名} が違う・データファイルのパスの誤り・UTF-8 以外で保存した | 生成時の「データファイルを確認しました」（変数名・データの行数）と形式の警告を確認する。1 行目の変数名と ${変数名} を合わせ、UTF-8 で保存する。パスは JMX のフォルダ基準 |
| `File … must exist and be readable` などで CSV の読み込みに失敗 | データファイルのパスの誤り | `-JAPIxx_DATA_FILE=` を JMX のフォルダからの相対パス、または絶対パスで指定する |
| すべて「HTTPステータスが2xx以外」で失敗 | 接続先・認証の誤り、`follow_redirects=false` で 3xx が返る、2xx 以外が正常な API | error_detail.xml で応答を確認する。接続先（props）・トークンを確認する。2xx 以外が正常な API は共通の検証を無効化する |
| JTL に API_ID などの列が無い | `-q props/JMX名_env.properties` を付けずに実行した（`sample_variables` は起動時だけ有効） | 実行スクリプトで実行する。jmeter を直接実行する場合は `-q` で env を読み込む |
| 集計 CSV（perf_summary）が作られない | 強制終了した / 開始前に停止した / C00・Z00・集計の要素を削除・無効化した / `RESULT_DIR` に書き込めない | jmeter.log の `PERF Z01` の警告を確認する。shutdown で停止する。7.8 の要素を元に戻す。出力先の権限を確認する |
| 区間別レポートのコマンドが失敗する | `JMETER_HOME` の未設定、出力先が空でない、名前を変えた、Windows の書き方の違い | 出力先を新しいフォルダにする。`sample_filter` の名前を確認する。読み込みエラーが出る場合は、`-q props/JMX名_env.properties`（JTL の形式と追加列の設定）を付けて実行してみる |
| `-JPATTERN=P3` を付けても段階増加にならない | パターンのファイル（例: p1）に書かれた `LOAD_FACTORS` が使われている | 実行スクリプトの引数を `p3` にする、または `-JLOAD_FACTORS=1.0,1.25,1.5` を指定する |
| props を書き換えたのに反映されない | 別の JMX名・別のフォルダの props を編集した / `-J` で上書きしている | 実行スクリプトが読む `props/JMX名_*.properties` を確認する。優先順位（11.1）を確認する |
| 生成し直したら props の内容が古い | props/・run/ は上書きされない | 必要な行を手で追加する、または控えをとってから `-f` / `-Force` で作り直す |
| props の日本語の値が文字化けする | プロパティファイルは ISO-8859-1 で読まれる | `\uXXXX` の形で書く（11.4） |
| `-u では更新できません` / `merge できません` | perf 構成の JMX は対象外 | generate で生成し直す |
| 計測 API の件数が chain で少しずれる | 終了時刻に 1 件目だけ送った反復がある | 想定どおりの動き（ずれは TG_M00 のスレッド数以下） |
| ID などの値が API 間で重複する | 連番がスレッドグループごとに採番される | `${__UUID()}` を使う、または API ごとに接頭辞を付ける |
| `java.lang.OutOfMemoryError` | ヒープ不足 | `HEAP` を増やす。GUI 用のリスナーを有効にしていないか確認する |
| Linux で `$'\r': command not found` | 実行スクリプトの改行が CRLF | `sed -i 's/\r$//' run/run_JMX名.sh` |
| 実行スクリプトが JMeter を見つけられない | `JMETER_HOME` が未設定で、既定のパスにも無い | 環境変数 `JMETER_HOME` を設定する |
| `SEND_ONLY の条件 '…' に当てはまる API がありません` | 集計グループの名前・負荷区分の誤り、その組み合わせの API が無い | 実行計画（`--plan`）の「送信対象の内訳」で集計グループ・負荷区分を確認し、条件を直す（11.5） |

---

## 17. 付録

### 17.1 よくある変更の早見表

| やりたいこと | 方法（実行スクリプトに付ける例） |
|---|---|
| 接続先を変える | props/JMX名_env.properties の `HOST`・共通変数（例: `APP1_HOST`）を書き換える（一時的には `-JAPP1_HOST=…`） |
| API の送信量を変える | `-JAPI01_RATE_PH=72000`（恒久的には env の `#API01_RATE_PH=` の `#` を外して書き換え） |
| 特定の API を送らない | `-JAPI03_RATE_PH=0`（集計グループ・負荷区分で選ぶ場合は `-JSEND_ONLY=APP1:M` など。11.5） |
| 全体の負荷を 80% にする | `-JLOAD_FACTORS=0.8` |
| 定常時間を短くする | `-JHOLD_SEC=1800` |
| 段階を増やす | `p3 -JLOAD_FACTORS=1.0,1.25,1.5,1.75` |
| 背景負荷を 1 段目の倍率で固定する | `-JBG_SCALE_MODE=fixed` |
| 安定待ちをなくす / 長くする | `-JSETTLE_SEC=0` / `-JSETTLE_SEC=600` |
| 判定の許容誤差を変える | `-JTOLERANCE_PCT=3` |
| 応答の遅い API に備えてスレッドを増やす | `-JDESIGN_RT_SEC_M=6`（計測）/ `-JDESIGN_RT_SEC_B=6`（背景） |
| スレッド数を固定する | `-JAPI01_THREADS=50`（連続実行モードは `-JM00_THREADS=…`） |
| API 間で値を受け渡す | `-JMEAS_MODE=chain`（必要なら `-JCHAIN_GAP_MS=500`） |
| テストデータを切り替える | `-JAPI01_DATA_FILE=data/M01_other.tsv` |
| アクセストークンのフォルダを変える | `-JACCESS_TOKEN_DIR=/path/to/tokens` |
| タイムアウトを変える | `-JRESPONSE_TIMEOUT=10000` |
| ヒープを増やす | `props/JMX名_env.properties` の `HEAP` を設定、または `HEAP="-Xms8g -Xmx8g -XX:MaxMetaspaceSize=512m" ./run/run_JMX名.sh p1`（Windows は `$env:HEAP` / `set HEAP`） |
| 使う JMeter を変える | `props/JMX名_env.properties` の `JMETER_HOME`（`JAVA_HOME`・`ENV_PATH` も可）を設定、または `JMETER_HOME=/path/to/jmeter ./run/run_JMX名.sh p1`（Windows は `$env:JMETER_HOME` / `set JMETER_HOME`） |
| サーバ側のログで試験の通信を識別する | JMeter で「任意_トレース用ヘッダ」を有効にする |
| 業務エラー（HTTP 200 の異常応答）を検出する | 「任意_業務結果コード検証」の JSON パスと期待値を仕様に合わせて有効にする |
| テストデータやヘッダ設定の値どおりに送っているかを確認する | `p0 --debug`（リクエストごとの送信先 URL・ステータス・レスポンスメッセージ・リクエストボディ・リクエストヘッダを 1 行ずつ書き出す。14.12） |
| 定常移行後のコンソール画面描画負荷を抑える | `p1 --steady-summary-only`（または `-JSTEADY_SUMMARY_ONLY=true` / `PERF_STEADY_SUMMARY_ONLY=1`。定常移行後は JMeter CLI 標準の summary 表示のみにする。perf / perf_manual 両対応。13.2・13.8） |

### 17.2 生成から結果確認までのチェックリスト

- [ ] 設定 `jmx_structure` を `perf` にした（定常稼働への移行を人が判断する場合は `perf_manual`。13.8）
- [ ] API一覧の負荷区分・送信量(件/時)・集計グループ・データファイルを記入した（不正な値の警告が出ていない）
- [ ] 2xx 以外を期待する API が無い（ある場合は共通の応答コード検証を無効化した）
- [ ] 値を受け渡す API は計測にし、`MEAS_MODE=chain` で実行する
- [ ] データファイルを JMX のフォルダからの相対パスに配置した（1 行目 = 変数名・UTF-8。ひな形は実際のテストデータに書き換えた。形式の警告が出ていない）
- [ ] props/JMX名_env.properties の接続先・トークンのフォルダを実行環境の値にした
- [ ] Linux では実行スクリプトの改行が LF で、実行権限がある
- [ ] P0 で `PERF [入力エラー]` が無く、エラー件数が 0 で、実行計画のスレッド数が想定どおり
- [ ] 本番パターン（P1～P3）の後、集計 CSV の評価区間の判定と応答時間を確認した
- [ ] 必要に応じて区間別・集計グループ別の HTML レポートを作成した
- [ ] （Windows）必要に応じて `jmeter_report.bat` で Excel レポートを作成し、総合判定・問題点と推奨対応を確認した（14.11）

### 17.3 名前の一覧（JMX の要素）

| 要素の名前 | 種類 | 数 |
|---|---|---|
| `[必須] 共通変数 (User Defined Variables)` | User Defined Variables | 1 |
| `[任意] HTTPリクエスト初期値 (HTTP Request Defaults)` | HTTP Request Defaults | 0～1 |
| `[任意] 共通ヘッダ (HTTP Header Manager)` | HTTP Header Manager | 0～1 |
| `任意_トレース用ヘッダ（既定は無効）` | HTTP Header Manager | 1 |
| `共通_応答コード検証（2xx以外はエラー）` | Response Assertion | 1 |
| `任意_業務結果コード検証（要仕様確認・既定は無効）` | JSON Assertion | 1 |
| `共通_集計タグ付与（API_ID/CONTAINER/STAGE等）` | JSR223 PostProcessor | 1 |
| `共通_API別・ステージ別集計（tearDownでCSV出力）` | JSR223 Listener | 1 |
| `任意_デバッグログ（-JDEBUG_LOG指定時のみ・1リクエスト1行）` | JSR223 Listener | 1 |
| `S00_準備（負荷パターン計算・入力検証）` | setUp Thread Group | 1 |
| `S01_初期化（サンプル記録なし）` / `S01_負荷パターン計算・スレッド数算出` | Flow Control Action / JSR223 PreProcessor | 1 |
| `C00_負荷倍率コントローラ（サンプル記録なし）` | Thread Group | 1 |
| `C01_更新周期の待機（サンプル記録なし）` / `C01_負荷倍率・ステージ更新` | Flow Control Action / JSR223 PreProcessor | 1 |
| `C01_負荷倍率・ステージ更新・定常稼働の指示の受け付け` / `C02_実行中の状況表示（API別Activeスレッド数の推移・立ち上がりの判定）` | JSR223 PreProcessor | perf_manual 構成のとき、C01・C02 の代わりに各 1 |
| `TG_APIxx_区分_API名[集計グループ]` | Thread Group | API の数 |
| `APIxx_テストデータ` | CSV Data Set Config | データファイルを指定した API の数 |
| `APIxx_集計グループ_区分_API名` | HTTP Request | API の数（+ TG_M00 の中の計測 API） |
| `APIxx_送信量制御（定スループットタイマー）` | Constant Throughput Timer | API の数 |
| `TG_M00_計測_連続実行モード[…]（MEAS_MODE=chain時のみ起動）` | Thread Group | 計測 API が 2 件以上なら 1 |
| `M00_テストデータ（APIxx）` | CSV Data Set Config | TG_M00 がある場合、データファイルを指定した計測 API の数 |
| `M00_送信量制御（1反復＝N API）` | Constant Throughput Timer | TG_M00 がある場合 1 |
| `M00_連続実行の間隔（CHAIN_GAP_MS）` | Constant Timer | TG_M00 がある場合、計測 API の数 − 1 |
| `Z00_後処理（集計CSV出力）` | tearDown Thread Group | 1 |
| `Z01_集計出力（サンプル記録なし）` / `Z01_API別・グループ別集計CSVの出力` | Flow Control Action / JSR223 PreProcessor | 1 |
| `任意_リアルタイム監視（…既定は無効）` | Backend Listener | 1 |
