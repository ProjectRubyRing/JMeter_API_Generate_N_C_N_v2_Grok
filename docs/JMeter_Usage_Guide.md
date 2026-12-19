# JMeter APIテスト 利用方法

> 対象: Apache JMeter 5.6.3 ／ RHEL 9.8 ／ Windows 11 ／ ツール: jmeter_api_tool v1.5.0（2026-12-19 出力）

本書は、REST API の定義（URL・HTTPメソッド・クエリパラメータ・ヘッダ・リクエストボディ）を Excel または CSV に記入するか OpenAPI 定義（JSON）を指定して、JMeter のテスト計画ファイル（JMX）を自動生成して実行し、結果を確認するまでの手順をまとめたものです。

## 1.概要
<!-- summary: ツールでできること・ファイル構成・作業の流れ -->

### このツールでできること
- Excel / CSV に記入した API 定義、または OpenAPI 3.0.x の定義ファイル（JSON）から、JMeter 5.6.3 用の JMX ファイルを自動生成します（OpenAPI は「6.OpenAPI定義から生成」参照）。
- curl コマンド（ブラウザの開発者ツールの「Copy as cURL」など）を解析して、API一覧（Excel / CSV）に 1 行追加できます（add-curl コマンド。「3.JMX生成」参照）。
- JMeter GUI で調整した JMX を、API 定義（Excel / CSV / OpenAPI）の変更に合わせて、違う箇所だけ更新できます。更新する箇所は書き換える前に一覧で表示します（generate -u。「8.JMXの更新」参照）。
- Excel / CSV から生成した JMX に、OpenAPI 定義から生成した JMX を別のスレッドグループとして追加できます。アクセストークン・接続先・共通ヘッダはスレッドグループごとに分け、混ざらないようにします（merge コマンド。「15.JMXのマージ」参照）。
- 設定 jmx_structure を perf にすると、API ごとのスレッドグループ・定スループットタイマーによる API 別の送信量（件/時）の制御・負荷パターン（P0 疎通確認・P1 ピーク負荷・P2 ロングラン・P3 段階増加）・API 別の集計 CSV（±許容% の判定付き）を持つ、性能・キャパシティ試験用の JMX と、プロパティファイル（props/）・実行スクリプト（run/）を出力します（「16.性能試験の構成（perf）」参照）。perf_manual にすると、同じ構成で、定常稼働への移行を人が判断する流れ（Ramp-Up の後は定常稼働の指示を待ち、コンソールで API 別の Active スレッド数の推移と立ち上がりの判定を確認して、実行スクリプトの steady で評価区間を開始）にできます。
- JMX を Linux サーバに持ち込んで JMeter の CLI で実行するためのコマンドと、各パラメータの説明をテキストファイル（JMX名_linux_cmd.txt）に出力します。JMeter の前に、接続先の名前解決・TCP 接続を確認するウォームアップ（warmup/）を実行する手順も含みます（「9.実行方法」参照）。
- 生成される JMX には、API テストでよく使う要素（待機タイマ、連番・乱数、CSV / Excel データ読込、クッキー、前処理・後処理、正規表現 / JSON 抽出、応答の検証、結果出力）があらかじめ組み込まれています。
- 既定は「1スレッド × 1回」の実行です。実行時のプロパティ指定（例: -JTHREADS=10 -JLOOPS=100）だけで、大量件数の負荷試験に切り替えられます。
- 実行結果は JTL（CSV）、HTML レポート、jmeter.log、結果ログ（api_result.log）、エラー詳細（error_detail.xml）に出力されます。
- Windows 11 では、実行結果から性能試験結果の Excel レポート（総合判定・問題点と推奨対応・API 別の統計・グラフ。perf 構成は送信量の判定・ステージ別の結果も）を作成できます（jmeter_report.bat。「11.結果確認」参照）。
- 生成される要素の名前には [必須] / [任意] を付けています。[任意] の要素は JMeter GUI で右クリック →「Remove」で削除するだけで、他の要素に影響を与えずに取り除けます。

### ファイル構成
<!-- cols: 36,74 -->
| パス | 内容 |
|---|---|
| jmeter_api_tool.sh | RHEL 9.8 用スクリプト（bash + python3 標準ライブラリのみ使用） |
| jmeter_api_tool.ps1 | Windows 11 用スクリプト（Windows PowerShell 5.1 / PowerShell 7 で動作） |
| jmeter_api_tool.bat | Windows 用の起動ファイル（実行ポリシーを一時的に回避して .ps1 を起動） |
| jmeter_report.ps1 / jmeter_report.bat | Windows 11 用: 実行結果（JTL・CSV・ログ・HTML レポート）から性能試験結果の Excel レポートを作成するスクリプト / 起動ファイル（「11.結果確認」参照） |
| jmeter_csv_editor.ps1 / jmeter_csv_editor.bat | Windows 11 用: データ CSV・ヘッダ CSV・入力パターン CSV・設定ファイルを GUI / CLI（`-AutoAdd`・`-UpdateColumn`・`-Analyze`）で編集・データ分布分析するツール / 起動ファイル |
| input/api_definition.xlsx | 入力テンプレート（Excel）：「API一覧」「設定」「ヘッダデータ」「入力パターン」「記入方法」シート |
| input/api_definition.csv | 入力テンプレート（CSV）：API 一覧 |
| input/api_definition_settings.csv | 入力テンプレート（CSV）：設定 |
| input/api_definition_headers.csv / _patterns.csv | API ごとのヘッダ名・ヘッダCSV、送信量比率・ボディCSV・パターンごとのヘッダCSV、ヘッダの値の連番（指定文字列・開始番号・終了番号）を指定する設定 |
| input/openapi_config.csv | OpenAPI 定義（.json）から生成する場合の設定（接続先・HTTP ヘッダ・アクセストークン・定義の変数 ${public_base_url} / ${name_prefix} の値）。generate の -c / -OpenApiConfig で指定 |
| output/api_test.jmx | 生成された JMX（サンプル） |
| output/api_test_linux_cmd.txt | Linux サーバで JMeter の CLI を実行するコマンドと各パラメータの説明（サンプル。generate で JMX と一緒に出力） |
| output/warmup/ | JMeter の前に実行するウォームアップのスクリプト（warmup.sh / warmup.bat / warmup.ps1）と、JMX の接続先を書いた対象の一覧（api_test_targets.txt）（サンプル。generate で JMX と一緒に出力） |
| warmup/ | ウォームアップのスクリプトの元のファイル（warmup.sh: Linux 用 / warmup.bat・warmup.ps1: Windows 用）、サンプル（targets.sample.txt: 対象の一覧 / requests.sample.txt: HTTP チェックのリクエスト）と説明（README.md） |
| output/data/testdata.csv | CSV データ読込のサンプルデータ |
| output/data/testdata.xlsx | Excel データ読込のサンプルデータ |
| input/stb4/api_definition_stb4.xlsx / .csv / _settings.csv / _headers.csv / _patterns.csv | perf 構成（性能・キャパシティ試験）の記入例（STb4 全体パフォキャパ検証: 計測対象 API 2 件・背景負荷 API 8 件。「16.性能試験の構成（perf）」参照） |
| output/stb4/ | 記入例から生成した perf 構成の JMX・props/（プロパティファイル）・run/（実行スクリプト）・warmup/・*_linux_cmd.txt / *_windows_cmd.txt と、テストデータのひな形（data/*.csv） |
| docs/JMeter_Usage_Guide.xlsx / .md | 本書（manual コマンドで出力） |
| docs/JMeter_Perf_Usage_Guide.xlsx / .md | 性能・キャパシティ試験（perf 構成）の利用ガイド（入力の書き方・生成される JMX のしくみ・実行時のプロパティ・結果の読み方・コマンドの詳細） |
| docs/JMeter_Perf_Sizing_Guide.xlsx | 性能試験のサイジングガイド（送信量・スレッド数・待機時間・Ramp-Up・立ち上がり期間・総実行時間の算出方法と計算シート） |
| docs/JMeter_Scenario_Build_Guide.xlsx | JMeter シナリオ組み立てガイド（生成した JMX に、レスポンス値の引継ぎ・CSV データ投入・ランダム ID・特定 API のループを JMeter GUI で組み込む手順） |
| docs/JMeter_Report_Metrics_Guide.xlsx | Excel レポートの各数値項目の説明書（jmeter_report.bat -Guide で出力） |
| xlsx名_base64.txt | 同じフォルダにある xlsx の Base64 文字列（改行なしの 1 行。下記参照） |
| result/JMX名_日時/ | run コマンドの実行結果（JTL・ログ・HTML レポート） |

xlsx と同じフォルダにある「xlsx名_base64.txt」は、その xlsx を Base64 で表した文字列（改行なしの 1 行）です。GitHub の画面でこのファイルを開き、コピーボタン（Copy raw file）でコピーした文字列から xlsx に戻せます（例は本書の場合）。
- PowerShell（コピーした文字列から）: `[IO.File]::WriteAllBytes("$PWD\JMeter_Usage_Guide.xlsx", [Convert]::FromBase64String((Get-Clipboard -Raw).Trim()))`
- コマンドプロンプト（文字列を貼り付けて保存したファイルから）: `certutil -decode JMeter_Usage_Guide_base64.txt JMeter_Usage_Guide.xlsx`
- Linux（同上）: `base64 -d JMeter_Usage_Guide_base64.txt > JMeter_Usage_Guide.xlsx`

### 作業の流れ
1. テンプレートを作成する（init コマンド）
2. API 定義と設定を記入する（Excel または CSV。curl コマンドから 1 行追加することもできます（add-curl）。OpenAPI 定義から生成する場合は「6.OpenAPI定義から生成」）
3. JMX を生成する（generate コマンド。OpenAPI 定義から生成した JMX を Excel / CSV の JMX に別のスレッドグループとして追加する場合は merge コマンド）
4. JMeter GUI で内容を確認し、不要な [任意] 要素を削除・調整する（API 定義を変更した場合は generate -u で JMX を差分だけ更新する）
5. CLI モードで実行する（run コマンド。Linux サーバでは JMX と一緒に出力される「JMX名_linux_cmd.txt」のコマンド）
6. 結果（HTML レポート・JTL・ログ）を確認する（Windows 11 では Excel レポートも作成できます）

> ファイル名・フォルダ名はすべて英数字にしています。Windows と Linux の間でファイルを転送したときの文字化けを防ぐためです。

## 2.環境構築
<!-- summary: Java・JMeter 5.6.3 のインストールと動作確認（RHEL 9.8 / Windows 11） -->

### 必要なソフトウェア
<!-- cols: 18,30,30,40 -->
| ソフトウェア | RHEL 9.8 | Windows 11 | 備考 |
|---|---|---|---|
| Java | java-17-openjdk（dnf） | JDK 17（Eclipse Temurin 等） | JMeter 5.6.3 は Java 8 以上で動作。17 を推奨 |
| Apache JMeter | 5.6.3（.tgz） | 5.6.3（.zip） | https://archive.apache.org/dist/jmeter/binaries/ |
| スクリプト実行環境 | bash・python3（OS 標準） | Windows PowerShell 5.1（OS 標準） | 追加のモジュール・ライブラリは不要 |
| Excel | 不要 | 不要（記入・閲覧には推奨） | xlsx の読み書きはスクリプト自身が行います |

### RHEL 9.8 へのインストール
```bash
# Java 17（GUI を使わないサーバーなら java-17-openjdk-headless でも可）
sudo dnf install -y java-17-openjdk
java -version

# JMeter 5.6.3（ダウンロード・チェックサム確認・展開）
cd /opt
sudo curl -LO https://archive.apache.org/dist/jmeter/binaries/apache-jmeter-5.6.3.tgz
sudo curl -LO https://archive.apache.org/dist/jmeter/binaries/apache-jmeter-5.6.3.tgz.sha512
sha512sum -c apache-jmeter-5.6.3.tgz.sha512
sudo tar xzf apache-jmeter-5.6.3.tgz

# 環境変数（~/.bashrc に追記）
echo 'export JMETER_HOME=/opt/apache-jmeter-5.6.3' >> ~/.bashrc
echo 'export PATH=$JMETER_HOME/bin:$PATH' >> ~/.bashrc
source ~/.bashrc
jmeter -v
```
- python3 は RHEL 9 のパッケージ管理（dnf）が使用しているため、通常は導入済みです（確認: `python3 --version`）。無い場合は `sudo dnf install -y python3` で導入します。
- ツールのファイルを Windows から転送して改行コードが CRLF になった場合は、`sed -i 's/\r$//' jmeter_api_tool.sh` で LF に戻してください。
- GUI を使う場合に日本語が □ で表示されるときは、日本語フォントを導入します（例: `sudo dnf install -y google-noto-sans-cjk-ttc-fonts`）。

### Windows 11 へのインストール
1. JDK 17 をインストールします（例: Eclipse Temurin 17 の .msi。インストール時に「JAVA_HOME 変数の設定」と「PATH への追加」を有効にします）。
2. https://archive.apache.org/dist/jmeter/binaries/apache-jmeter-5.6.3.zip をダウンロードし、ファイルのプロパティで「許可する（ブロック解除）」にチェックしてから、C:\apache-jmeter-5.6.3 などスペースや日本語を含まないフォルダに展開します。
3. 環境変数 JMETER_HOME に展開先のフォルダを設定します（下記のコマンド、または「システムの詳細設定」→「環境変数」）。
4. PowerShell を開き直して動作を確認します。

```powershell
[Environment]::SetEnvironmentVariable('JMETER_HOME', 'C:\apache-jmeter-5.6.3', 'User')
# PowerShell を開き直してから確認
java -version
& "$env:JMETER_HOME\bin\jmeter.bat" -v
```

### ツールの配置と動作確認
ツール一式を任意のフォルダ（例: RHEL は ~/JMeter_API_Generate、Windows は C:\work\JMeter_API_Generate）に配置し、ヘルプが表示されることを確認します。

```bash
# RHEL 9.8
cd ~/JMeter_API_Generate
chmod +x jmeter_api_tool.sh
./jmeter_api_tool.sh help
```

```powershell
# Windows 11（PowerShell またはコマンドプロンプト）
cd C:\work\JMeter_API_Generate
.\jmeter_api_tool.bat help
```
- jmeter_api_tool.bat は PowerShell の実行ポリシー（既定では .ps1 の実行が禁止）を、その実行に限って回避して起動します。PowerShell から直接実行する場合は `powershell -ExecutionPolicy Bypass -File .\jmeter_api_tool.ps1 help` としてください。
- インターネットから取得した ZIP を展開した場合は、事前に `Get-ChildItem -Recurse | Unblock-File` でブロックを解除しておくと確実です。

## 3.JMX生成
<!-- summary: テンプレート作成から JMX 生成・GUI での確認までの手順 -->

### 手順1：テンプレートを作成する
```bash
./jmeter_api_tool.sh init          # RHEL 9.8
```
```powershell
.\jmeter_api_tool.bat init         # Windows 11
```
input フォルダに次の 4 ファイルが作成されます（既存ファイルは上書きしません。上書きする場合は -f / -Force を付けます）。
- api_definition.xlsx（Excel 形式のテンプレート）
- api_definition.csv（CSV 形式：API 一覧）
- api_definition_settings.csv（CSV 形式：設定）
- openapi_config.csv（CSV 形式：OpenAPI 定義から生成する場合の接続先・HTTP ヘッダ・アクセストークン・定義の変数 ${public_base_url} / ${name_prefix} の値。generate の -c / -OpenApiConfig で指定）

### 手順2：API 定義を記入する
- Excel 形式：「API一覧」シートに 1行 = 1API で記入し、「設定」シートの「設定値」列で全体設定を変更します。
- CSV 形式：api_definition.csv に API を、api_definition_settings.csv に設定を記入します。
- テンプレートには記入例として、postman-echo.com（送信した内容をそのまま返す公開サービス）を呼び出す 4 件の API が入っています。自分の API に書き換えてください。
- 入力項目の詳細は「4.入力項目_設定」「5.入力項目_API」シートを参照してください。

> CSV を Excel で保存する場合は「CSV UTF-8（コンマ区切り）」を選んでください。Shift_JIS の「CSV（コンマ区切り）」で保存したファイルも自動判別して読み込めます。

### curl コマンドから API を追加する（add-curl）
ブラウザの開発者ツール（ネットワーク → 右クリック →「Copy as cURL」）や API の仕様書にある curl コマンドを解析して、API一覧に追加します（1 コマンド = 1 行。「Copy all as cURL」でコピーした複数のコマンドもまとめて追加できます）。Excel は「API一覧」シートの最後の API の次の行（空白行）に、CSV はファイルの末尾に追加します。元のファイルは「ファイル名.日時.bak」に退避してから書き換えます。

```bash
# RHEL 9.8
./jmeter_api_tool.sh add-curl -i input/api_definition.xlsx --curl-file curl.txt
./jmeter_api_tool.sh add-curl -i input/api_definition.csv --name 注文登録 -- curl -X POST https://api.example.com/v1/orders -H 'Content-Type: application/json' -d '{"item":"A001"}'
```
```powershell
# Windows 11
.\jmeter_api_tool.bat add-curl -i input\api_definition.xlsx -CurlFile curl.txt
.\jmeter_api_tool.bat add-curl -i input\api_definition.csv -CurlFile curl.txt -ApiName 注文登録 -DryRun
```

<!-- cols: 24,28,66 -->
| sh のオプション | PowerShell のオプション | 説明 |
|---|---|---|
| -i ファイル | -InputFile（-i） | 追加先の API一覧（.xlsx / .csv）。必須 |
| --curl-file ファイル | -CurlFile ファイル | curl コマンドを書いたテキストファイル（コピーした内容をそのまま保存したもの。行末の \ ・ ^ ・ ` で改行した複数行のコマンド、複数のコマンドも可） |
| --curl "curl …" | -Curl "curl …" | curl コマンドを文字列で指定（" を含むコマンドは --curl-file / -CurlFile で指定してください） |
| -- curl … | （なし） | -- の後ろに curl コマンドをそのまま書く（sh のみ） |
| --name API名 | -ApiName API名 | API名（省略時は「メソッド パス」。例: POST /v1/orders。複数のコマンドを追加する場合は、すべての行に同じ API名を設定） |
| --dry-run | -DryRun | 追加する行を表示するだけで、ファイルは書き換えない |

<!-- cols: 40,78 -->
| curl のオプション | API一覧に設定する値 |
|---|---|
| URL | URL（スキーム・ホスト・ポート・パス）とクエリパラメータ（? 以降を 1 行 1 つ。%XX は元の文字に戻す）。スキームが無い場合は http |
| -X / --request | メソッド（省略時は -d・-F があれば POST、-G は GET、-I は HEAD、-T は PUT、それ以外は GET） |
| -H / --header | ヘッダ（1 行 1 つ）。Content-Length・Transfer-Encoding は JMeter が自動で付けるため追加しない |
| -d / --data / --data-raw / --data-binary / --data-urlencode / --json | リクエストボディ。名前=値 の形式は form、JSON は json、それ以外は raw（-G を付けた場合はクエリパラメータ。@ファイル はファイルの内容） |
| -F / --form / --form-string | multipart のボディ（名前=値）。ファイルの送信（名前=@ファイル）は追加しないため、JMeter の「Files Upload」タブで設定する |
| -u / --user、URL の ユーザー:パスワード@ | ヘッダ Authorization: Basic …（パスワードが無い場合は作らない） |
| --oauth2-bearer | ヘッダ Authorization: Bearer … |
| -b / --cookie、-A / --user-agent、-e / --referer | ヘッダ Cookie / User-Agent / Referer（-b ファイル名 は読み込まない） |
| -s・-L・-k・--compressed など | JMeter の HTTP リクエストに関係しないため無視する（-x プロキシ・--cert など JMeter で別に設定するものは、設定方法を警告で表示して無視） |

- 複数の curl コマンドを改行・;・&（&& / ||）で区切って並べると、コマンドごとに 1 行ずつ、上から順に追加します（ブラウザの「Copy all as cURL」の bash 形式は ;、cmd 形式は & で区切られています）。| の後ろの jq など curl 以外のコマンドと、--next 以降のリクエストは読みません。
- No は既存の No の最大値 + 1 から順に付け、有効は Y、備考は「curl コマンドから追加」です。Excel は書式（罫線・折り返し）を上の行から引き継ぎ、行の高さを内容に合わせます。
- CSV は元の文字コード（UTF-8 / UTF-8（BOM 付き）/ Shift_JIS / UTF-16）と改行コードのまま追記します。Shift_JIS で表せない文字を含む場合はエラーになるため、CSV を UTF-8 で保存し直してください。
- 追加した後は generate で JMX を生成します。生成済みの JMX がある場合は generate -u で、追加した API だけを JMX に追加できます（「8.JMXの更新」参照）。

### 手順3：JMX を生成する
```bash
# RHEL 9.8
./jmeter_api_tool.sh generate -i input/api_definition.xlsx
./jmeter_api_tool.sh generate -i input/api_definition.csv -s input/api_definition_settings.csv
```
```powershell
# Windows 11
.\jmeter_api_tool.bat generate -i input\api_definition.xlsx
.\jmeter_api_tool.bat generate -i input\api_definition.csv -s input\api_definition_settings.csv
```

<!-- cols: 22,30,66 -->
| sh のオプション | PowerShell のオプション | 説明 |
|---|---|---|
| -i ファイル | -InputFile（-i） | 入力ファイル（.xlsx / .csv、OpenAPI 定義は .json）。必須 |
| -s ファイル | -SettingsFile（-s） | 設定 CSV。省略時は「入力ファイル名_settings.csv」を探し、無ければ既定値を使用（Excel 入力時は「設定」シートを使用） |
| -o フォルダ | -OutDir（-o） | 出力先フォルダ（既定: output） |
| -n ファイル名 | -JmxName（-n） | 出力する JMX のファイル名（例: order_test.jmx）。設定「出力JMXファイル名」（output_file）より優先します |
| --split | -Split | API ごとに別々の JMX を出力する |
| -f | -Force（-f） | サンプルデータ（data/testdata.csv / .xlsx）が既にあっても上書きする |
| -u JMX | -UpdateJmx（-u） | 新しい JMX を作らずに、既存の JMX を入力ファイルとの差分だけ更新する（「8.JMXの更新」参照） |
| --dry-run | -DryRun | -u と併用: 更新箇所を表示するだけで、ファイルは書き換えない |
| -c ファイル など | -OpenApiConfig（-c） など | OpenAPI 定義（.json）用のオプション（「6.OpenAPI定義から生成」参照） |

### 生成されるファイル
<!-- cols: 34,84 -->
| ファイル | 説明 |
|---|---|
| output/出力JMXファイル名 | 生成された JMX。同名のファイルがある場合は「.日時.bak」を付けて退避してから作成します |
| output/JMX名_linux_cmd.txt | Linux サーバで JMeter の CLI を実行するコマンドと各パラメータの説明（「9.実行方法」参照。JMX名は .jmx を除いた名前）。--split の場合は JMX ごとに出力します |
| output/warmup/ | JMeter の前に実行するウォームアップ: スクリプト warmup.sh（Linux 用）・warmup.bat / warmup.ps1（Windows 用）と、JMX の接続先を書いた対象の一覧 JMX名_targets.txt。既にある場合は上書きしません（-f / -Force で作り直し）。「9.実行方法」参照 |
| output/出力JMXファイル名.base.json | JMX の更新（generate -u）で使う基準ファイル（生成した内容の控え）。JMX と同じフォルダに置いたままにしてください（--split の場合は作成しません） |
| output/props/JMX名_env.properties ほか | perf 構成（設定 jmx_structure = perf）のプロパティファイル（接続先・送信量・JTL の形式 / 負荷パターン P0～P3）。既にある場合は上書きしません（-f / -Force で作り直し）。「16.性能試験の構成（perf）」参照 |
| output/run/run_JMX名.sh / .bat / .ps1 | perf 構成の実行スクリプト（./run/run_JMX名.sh p1 のように負荷パターンを指定して実行。開始前に実行計画（所要時間・負荷・API 別のスレッド数とその決め方）を表示して確認し、終了後に実行結果の表示と結果フォルダの zip の作成を行います。--debug を付けると、リクエストごとの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダをデバッグログに書き出します。.bat は .ps1 を起動するファイル）。既にある場合は上書きしません |
| output/data/testdata.csv | CSV データ読込用のサンプル（ファイルが無い場合のみ作成） |
| output/data/testdata.xlsx | Excel データ読込用のサンプル（ファイルが無い場合のみ作成） |

### 手順4：JMeter GUI で確認・調整する
- RHEL（デスクトップ環境あり）：`jmeter -t output/api_test.jmx`
- Windows：`%JMETER_HOME%\bin\jmeter.bat` をダブルクリックし、「File」→「Open」で JMX を選択
- 不要な [任意] 要素は右クリック →「Remove」で削除、一時的に外す場合は右クリック →「Disable」で無効化できます。
- GUI モードは動作確認・デバッグ用です。負荷試験は必ず CLI モード（run コマンド）で実行してください。

## 4.入力項目_設定
<!-- summary: 「設定」シート（設定 CSV）の全項目と既定値 -->
「設定」シート（CSV の場合は api_definition_settings.csv）の項目です。設定値が空欄の項目は既定値が使われます。

- ON / OFF / DISABLE の項目は、ON = 生成して有効、OFF = 生成しない、DISABLE = 生成するが無効化（GUI で右クリック →「Enable」ですぐ使える）を表します。
- 説明欄の「-J名前」は、実行時に -J名前=値（run コマンドでは -J 名前=値 / -Prop 名前=値）で値を変更できることを表します。
- 数値の設定が範囲外の場合（threads・throughput_per_min が 1 未満、loops が -1 未満、それ以外が 0 未満など）と、random_min が random_max より大きい場合は、警告を表示して既定値を使います。

<!-- cols: 12,28,22,16,62 -->
| 区分 | 設定キー | 設定項目 | 既定値 | 説明 |
|---|---|---|---|---|
| 基本 | `test_plan_name` | テストプラン名 | APIテスト | JMeter 上に表示されるテストプラン名 |
| 基本 | `output_file` | 出力JMXファイル名 | api_test.jmx | 生成する JMX のファイル名（英数字・_・-・. 以外の文字は _ に置き換えます） |
| 基本 | `base_url` | ベースURL | （空欄） | API一覧の URL が「/」で始まる場合に先頭に付ける URL（例: https://api.example.com/v1） |
| 基本 | `content_encoding` | 文字コード | UTF-8 | リクエストの文字コード |
| 負荷 | `threads` | スレッド数 | 1 | 同時に実行する仮想ユーザー数。-JTHREADS |
| 負荷 | `ramp_up` | ランプアップ(秒) | 1 | 全スレッドが起動し終わるまでの秒数。-JRAMP_UP |
| 負荷 | `loops` | ループ回数 | 1 | 各スレッドが API 一覧を繰り返す回数。-1 = 無限（実行時間と併用）。-JLOOPS |
| 負荷 | `duration` | 実行時間(秒) | （空欄） | 指定するとスケジューラを有効にし、この秒数で終了（ループ回数は -1 を推奨）。-JDURATION |
| 負荷 | `on_sample_error` | エラー時の動作 | continue | continue = 続行 / startnextloop = 次のループへ / stopthread = スレッド停止 / stoptest = テスト停止 / stoptestnow = 即時停止 |
| 負荷 | `throughput_timer` | スループット制御 | DISABLE | 1 分あたりのリクエスト数を一定に保つ Constant Throughput Timer |
| 負荷 | `throughput_per_min` | 目標スループット(件/分) | 600 | スループット制御の目標値（メイン処理全体の合計）。-JTHROUGHPUT |
| HTTP | `http_defaults` | HTTPリクエスト初期値 | ON | 文字コード・タイムアウトの共通設定（HTTP Request Defaults） |
| HTTP | `connect_timeout` | 接続タイムアウト(ms) | 10000 | -JCONNECT_TIMEOUT |
| HTTP | `response_timeout` | 応答タイムアウト(ms) | 30000 | -JRESPONSE_TIMEOUT |
| HTTP | `common_headers` | 共通ヘッダ | （空欄） | 全 API に付けるヘッダ。「名前: 値」を改行区切り（テンプレートの記入例: Accept: application/json / User-Agent: JMeter-API-Test/1.0 / X-Client-Id: ${CLIENT_ID}） |
| HTTP | `access_token_dir` | アクセストークンのフォルダ | （空欄） | 指定すると、このフォルダ配下のファイルからアクセストークンを読み込み、共通ヘッダに Authorization: Bearer ${ACCESS_TOKEN} を付けます（共通ヘッダに Authorization がある場合はその値を使用）。空欄 = 使わない。JMX からの相対パスまたは絶対パス（区切りは \ と / のどちらでも可。; で区切って複数書くと、存在する最初のフォルダを使用）。-JACCESS_TOKEN_DIR |
| HTTP | `access_token_file` | アクセストークンのファイル名 | access_token.txt | アクセストークンを書いたファイルの名前（フォルダからの相対パス）。*.token のように * を含めると、一致するファイルのうち更新日時が最も新しいファイルを使います。前後の空白・改行は除き、実行中にファイルが更新されると読み直します。-JACCESS_TOKEN_FILE |
| HTTP | `follow_redirects` | リダイレクト追従 | true | true = 3xx 応答の Location を自動で追従 |
| HTTP | `keep_alive` | KeepAlive | true | true = 接続を再利用する |
| HTTP | `default_wait_ms` | 既定の待機時間(ms) | 0 | API一覧の「待機時間」が空欄の API に使う値（0 = 待機なし） |
| クッキー | `cookie_manager` | クッキー管理 | ON | HTTP Cookie Manager（Set-Cookie を保存して以降のリクエストで送信） |
| クッキー | `cookie_clear_each_iteration` | 反復ごとにクリア | true | true = ループのたびにクッキーを消去（毎回新しいセッション） |
| クッキー | `cookies` | 事前設定クッキー | （空欄） | 最初から送信するクッキー。「名前=値」を改行区切り（テンプレートの記入例: LANG=ja） |
| クッキー | `cookie_domain` | クッキーのドメイン | （空欄） | 事前設定クッキーのドメイン。空欄 = 1 つ目の接続先（${HOST}） |
| 変数 | `user_variables` | 共通変数 | （空欄） | 「名前=値」を改行区切り。${名前} で参照でき、実行時に -J名前=値 で変更可（テンプレートの記入例: ENV=staging / CLIENT_ID=jmeter-client） |
| 変数 | `counter` | 連番 | ON | 反復ごとに連番を設定する Counter |
| 変数 | `counter_name` | 連番の変数名 | SEQ | 連番を入れる変数名 |
| 変数 | `counter_start` | 連番の開始値 | 1 |  |
| 変数 | `counter_increment` | 連番の増分 | 1 |  |
| 変数 | `counter_format` | 連番の書式 | 000000 | 0 埋めの桁数など（Java の DecimalFormat 形式）。空欄 = 書式なし |
| 変数 | `counter_per_thread` | スレッドごとの連番 | false | true = スレッドごとに開始値から採番 / false = 全スレッドで一意 |
| 変数 | `random_variable` | 乱数 | ON | 反復ごとに乱数を設定する Random Variable |
| 変数 | `random_name` | 乱数の変数名 | RANDOM_NO |  |
| 変数 | `random_min` | 乱数の最小値 | 1 |  |
| 変数 | `random_max` | 乱数の最大値 | 99999 |  |
| CSVデータ | `csv_data` | CSVデータ読込 | ON | CSV Data Set Config（1 反復につき 1 行を読み込み、列を変数に設定） |
| CSVデータ | `csv_file` | CSVファイル | data/testdata.csv | JMX からの相対パスまたは絶対パス。-JCSV_FILE |
| CSVデータ | `csv_variables` | CSVの変数名 | （空欄） | カンマ区切り。空欄 = 生成時に CSV ファイルの 1 行目を読み取って設定 |
| CSVデータ | `csv_encoding` | CSVの文字コード | UTF-8 |  |
| CSVデータ | `csv_delimiter` | CSVの区切り文字 | , |  |
| CSVデータ | `csv_recycle` | 終端で先頭に戻る | true | true = 最終行の次は先頭行に戻る |
| CSVデータ | `csv_stop_thread` | 終端でスレッド停止 | false | true = 最終行まで読んだらスレッドを停止（csv_recycle=false と併用） |
| CSVデータ | `csv_share_mode` | CSVの共有範囲 | all | all = 全スレッドで共有 / group = スレッドグループ単位 / thread = スレッドごとに先頭から |
| Excelデータ | `excel_data` | Excelデータ読込 | ON | Excel（.xlsx）の読み込み。Apache POI などの追加ライブラリは不要 |
| Excelデータ | `excel_file` | Excelファイル | data/testdata.xlsx | JMX からの相対パスまたは絶対パス。-JEXCEL_FILE |
| Excelデータ | `excel_sheet` | シート名 | （空欄） | 空欄 = 先頭のシート。-JEXCEL_SHEET |
| 前後処理 | `setup_teardown` | 開始・終了処理 | ON | テスト開始・終了時のログ出力と後片付け（setUp / tearDown Thread Group） |
| 前後処理 | `common_preprocessor` | 共通前処理 | ON | 全 API の直前に実行する JSR223 PreProcessor（REQUEST_ID・TIMESTAMP 等を生成） |
| 前後処理 | `common_postprocessor` | 共通後処理 | ON | 全 API の直後に実行する JSR223 PostProcessor（LAST_STATUS 等を設定） |
| 結果出力 | `result_dir` | 結果出力フォルダ | ~/result | JTL・結果ログの出力先。~/ = JMX のフォルダ。-JRESULT_DIR（run コマンドは自動設定） |
| 結果出力 | `view_results_tree` | 結果ツリー | ON | View Results Tree（GUI での確認用） |
| 結果出力 | `summary_report` | 集計レポート | ON | Summary Report（GUI での確認用） |
| 結果出力 | `aggregate_report` | 統計レポート | ON | Aggregate Report（GUI での確認用。パーセンタイル） |
| 結果出力 | `jtl_writer` | JTL出力(全件) | ON | 全リクエストの結果を result_all.jtl（CSV）に出力 |
| 結果出力 | `error_writer` | エラー詳細出力 | ON | 失敗したリクエストのみ error_detail.xml（リクエスト・レスポンス全文）に出力 |
| 結果出力 | `result_log` | 結果ログ出力 | ON | 1 リクエスト 1 行の結果ログ api_result.log を出力（JSR223 Listener） |
| 結果出力 | `log_response` | 結果ログの本文出力 | error | none = 出力しない / error = 失敗時のみ / all = 全件。-JLOG_RESPONSE |
| 結果出力 | `log_max_chars` | 本文の最大文字数 | 1000 | 結果ログに出力する本文の最大文字数。-JLOG_MAX_CHARS |
| 結果出力 | `debug_sampler` | 変数確認(デバッグ) | DISABLE | Debug Sampler（全変数を結果ツリーに表示） |
| 性能試験 | `jmx_structure` | JMXの構成 | standard | standard = 従来の構成（メイン処理の 1 つのスレッドグループで全 API を上から順に実行）/ perf = 性能・キャパシティ試験の構成（API ごとのスレッドグループ・定スループットタイマーによる API 別の送信量の制御・負荷パターン P0～P3・API 別の集計 CSV。プロパティファイル props/ と実行スクリプト run/ も出力）/ perf_manual = perf と同じ構成で、定常稼働への移行を人が判断する（Ramp-Up の後は定常稼働の指示を待ち、コンソールで API 別の Active スレッド数の推移と立ち上がりの判定を確認して、実行スクリプトの steady で定常稼働（評価区間）を開始する）。利用方法の「16.性能試験の構成（perf）」参照 |
| 性能試験 | `perf_rate_per_hour` | 既定の送信量(件/時) | 3600 | perf 構成: API一覧の「送信量(件/時)」が空欄の API に使う、100% 時の送信量（1 時間あたりの件数。3600 = 1 件/秒）。実行時は -JAPIxx_RATE_PH で API ごとに変更できます |
| ウォームアップ | `warmup_target_file` | ウォームアップの対象ファイル | （空欄） | perf / perf_manual 構成: 実行スクリプト（run/）が性能試験の前に実行するウォームアップ（warmup/warmup.sh・warmup.ps1）の対象の一覧ファイル（ターゲットファイル。warmup.sh -f / warmup.ps1 -TargetFile。接続先の名前解決・TCP 接続を、成功するまで繰り返して確認）。JMX のフォルダからの相対パスまたは絶対パス（例: warmup/api_test_targets.txt = generate が JMX の接続先から作る一覧 warmup/JMX名_targets.txt）。この項目か warmup_request_file を記入すると、実行スクリプトは開始の確認の後、JMeter を起動する前にウォームアップを実行し、RESULT: OK の場合だけ性能試験を開始します（両方とも空欄 = 実行しない）。記入していても、実行時に --no-warmup を付けると実行しません。props/JMX名_env.properties の WARMUP_TARGET_FILE に出力します |
| ウォームアップ | `warmup_request_file` | ウォームアップのリクエストファイル | （空欄） | perf / perf_manual 構成: ウォームアップの HTTP チェックで送るリクエストの一覧ファイル（warmup.sh -r / warmup.ps1 -RequestFile。各リクエストを 1 回ずつ送り、ステータス 200 を確認。書式はツールの warmup/requests.sample.txt。generate は作成しません）。JMX のフォルダからの相対パスまたは絶対パス（例: warmup/requests.txt）。記入すると warmup_target_file と同じく、実行スクリプトが開始の確認の後、JMeter の前にウォームアップを実行します（リクエスト先のホストも名前解決・TCP 接続の対象になります）。記入していても、実行時に --no-warmup を付けると実行しません。props/JMX名_env.properties の WARMUP_REQUEST_FILE に出力します |
| 環境変数 | `jmeter_home` | JMETER_HOME | （空欄） | JMeter のインストールフォルダ（例: Windows C:\apache-jmeter-5.6.3 / Linux /opt/apache-jmeter-5.6.3）。設定すると run / perf 実行スクリプトの起動時に環境変数 JMETER_HOME として使用します（--jmeter-home / -JMeterHome 指定時はコマンドライン引数が優先） |
| 環境変数 | `java_home` | JAVA_HOME | （空欄） | Java（JDK）のフォルダ（例: C:\Program Files\Eclipse Adoptium\jdk-17 / /usr/lib/jvm/java-17）。設定すると起動時に環境変数 JAVA_HOME と PATH（JAVA_HOME/bin）へ設定します。空欄の場合は既存環境の JAVA_HOME をそのまま利用します |
| 環境変数 | `path` | Path（追加するパス） | （空欄） | 起動時に環境変数 Path（PATH）の先頭へ追加するフォルダ。複数指定する場合は Windows は ;（セミコロン）、Linux / macOS は :（コロン）または改行で区切ります（空欄の場合は追加しません） |
| 環境変数 | `heap` | HEAP | （空欄） | JMeter（JVM）のヒープ設定。サイズ指定（例: 2g / 512m）または JVM 引数（例: -Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m）。設定すると起動時の環境変数 HEAP（run は -Xms/-Xmx 引数）として使用します（--heap / -Heap 指定時はコマンドライン引数が優先） |

## 5.入力項目_API
<!-- summary: 「API一覧」シート（API CSV）の列と記入ルール -->
「API一覧」シート（CSV の場合は api_definition.csv）の列です。1行 = 1API で、上から順に実行されます。

<!-- cols: 18,6,62,36 -->
| 列名 | 必須 | 説明 | 記入例 |
|---|---|---|---|
| No |  | 実行順の番号（ラベル APIxx に使用）。空欄は自動採番。# で始まる行は読み飛ばす | `1` |
| 有効 |  | Y = 有効、N = 無効化した状態で生成。空欄 = Y | `Y` |
| API名 |  | HTTP リクエストの名前（レポートのラベル）。空欄はメソッドとパス | `ログイン` |
| メソッド | ○ | HTTP メソッド（GET / POST / PUT / PATCH / DELETE / HEAD / OPTIONS / TRACE） | `POST` |
| URL | ○ | 完全な URL、またはベースURL 設定時は「/」で始まるパス。${変数} 可。? 以降のクエリも可 | `https://api.example.com/v1/users` |
| クエリパラメータ |  | URL のクエリパラメータ | `page=1`<br>`size=20` |
| ヘッダ |  | この API だけに付けるヘッダ（全 API 共通のヘッダは設定 common_headers） ヘッダデータシートで指定した項目だけを API ごとの CSV（入力パターンにヘッダデータファイルがある場合は、選んだパターンの CSV）から順番に設定します。 | `Authorization: Bearer ${AUTH_TOKEN}` |
| ボディ形式 |  | リクエストボディの形式（auto / json / form / raw / xml / multipart）。空欄 = auto（自動判定） | `json` |
| リクエストボディ |  | POST 等で送る本文（前後の空白・改行も含めてそのまま送信）。form / multipart 形式は「名前=値」を改行 / & 区切り | `{"userId":"${USER_ID}"}` |
| 待機時間(ms) |  | API 呼び出し前に待つ時間（Constant Timer）。空欄 = 設定 default_wait_ms、0 = 待機なし | `1000` |
| 期待ステータス |  | 期待する HTTP ステータス（カンマ区切りで複数可）。4xx / 5xx を書くと異常系テストとして扱う | `200` |
| 応答検証文字列 |  | 応答本文に含まれるべき文字列。複数書くとすべて含む場合に成功 | `"result":"OK"` |
| カスタムエラー有効 |  | カスタムエラー文字列検証の初期設定（Y = 有効 / N = 無効。空欄 = カスタムエラー文字列があれば Y、無ければ N）。実行時は -JAPIxx_CUSTOM_ERROR=true\|false（優先）または -JCUSTOM_ERROR=true\|false で切替可 | `Y` |
| カスタムエラー文字列 |  | 応答本文（HTTP 200 を含む）に含まれるとエラーにする文字列。複数指定する場合はカンマ（,）区切り（いずれか 1 つでも含まれるとエラー。文字としてのカンマは \, と記入） | `ERROR,エラー,FAILED` |
| 応答時間上限(ms) |  | この時間を超えたら失敗（Duration Assertion） | `3000` |
| 正規表現抽出 |  | 応答本文から ( ) 内を抽出して変数に設定。見つからない場合は NOT_FOUND | `TOKEN="token"\s*:\s*"([^"]+)"` |
| JSON抽出 |  | 応答 JSON から値を抽出して変数に設定。見つからない場合は NOT_FOUND | `USER_ID=$.data.id` |
| 前処理スクリプト |  | API 呼び出しの直前に実行する Groovy（JSR223 PreProcessor） | `vars.put('X', '1')` |
| 後処理スクリプト |  | API 呼び出しの直後に実行する Groovy（JSR223 PostProcessor）。抽出の後に実行 | `log.info(prev.getResponseCode())` |
| 備考 |  | JMeter のコメント欄に設定 |  |
| 負荷区分 |  | perf 構成のみ: 計測 = 応答時間を評価する API（計測対象）/ 背景 = 計測と同時に流す背景負荷の API。空欄 = 計測 | `計測` |
| 送信量(件/時) |  | perf 構成のみ: 100% 時の送信量（1 時間あたりの件数。例: 220000 = 61.11 件/秒。小数も可）。0 = 送信しない。空欄 = 設定 perf_rate_per_hour。実行時は -JAPIxx_RATE_PH で変更 | `220000` |
| 集計グループ |  | perf 構成のみ: 集計のまとまり（例: 送信先の処理コンテナ IN / SF）。英数字・_・- の 32 文字以内。HTTP リクエストの名前（番号_集計グループ_区分_API名）・スレッドグループ名・JTL の CONTAINER 列・集計 CSV の小計に使用。空欄 = なし | `IN` |
| データファイル |  | perf 構成のみ: この API のスレッドグループだけで読み込むテストデータ（1 行目 = 変数名。.tsv はタブ区切り・引用符なし、それ以外はカンマ区切り）。1 反復で 1 行を読み、最終行の次は先頭に戻ります。リクエストボディなどで ${変数名} として参照。リクエストボディに ${変数名} がある場合は、その変数名を列名に使い、固定値は保持します。変数指定が無い場合の値（ボディ形式に従い、JSON の値・XML の要素と属性の値・form / multipart の値・raw の本文）は、変数 APIxx_項目名（配列の要素などは _1・_2… の連番）として JMX から参照します。JMX からの相対パス。実行時は -JAPIxx_DATA_FILE で変更。ファイルが無い場合は生成時に作成（変数指定の無いボディから値を取り出せる場合はその値の 1 行、それ以外はひな形。ある場合は変更せず、形式の誤りを警告） 入力パターンシートに同じ No の設定がある場合はそちらを優先します（送信量比率・CSV を 1対多で指定）。 | `data/API01.csv` |

### 記入のルール
- 複数の値を書く列（クエリパラメータ、ヘッダ、正規表現抽出など）は、セル内改行（Excel では Alt + Enter）で区切ります。クエリパラメータと form 形式のボディは & 区切りでも記入できます。
- 「カスタムエラー文字列」は HTTP 200 を含む応答本文に含まれるとアサーションエラーにする文字列です。複数指定する場合はカンマ（,）区切りで記入します（いずれか 1 つでも含まれるとエラー。文字としてのカンマは \, と記入）。「カスタムエラー有効」（Y / N。空欄 = カスタムエラー文字列があれば Y、無ければ N）で API 単位の初期設定を行い、実行時は -JAPIxx_CUSTOM_ERROR=true|false（API 単位、優先）または -JCUSTOM_ERROR=true|false（全 API 一括）で有効/無効を切り替えられます。
- 先頭の列（No）が # で始まる行はコメントとして読み飛ばします（テンプレートの 4 行目の記入説明など）。
- URL・パラメータ・ヘッダ・ボディには ${変数名} で JMeter の変数・関数を埋め込めます（例: `${USER_ID}`、`${SEQ}`、`${__UUID()}`）。
- 「有効」を N にした API は、生成はされますが無効化された状態になります。
- GET のクエリパラメータは HTTP リクエストの「Parameters」タブに設定されます。それ以外のメソッドの場合は URL のパスに付与されます（値は UTF-8 で URL エンコード。${...} の部分はそのまま）。JMeter 5.6.3 は DELETE の「Parameters」を URL とボディの両方に送り、HEAD / TRACE の「Parameters」は送らないためです。
- URL に書いたクエリ（? 以降）の + は空白として扱います（%20 にして送信）。
- 名前か値に %XX（%E3%83%86 など）を含む組は URL エンコード済みとして扱い、残りの文字（空白・日本語など）だけをエンコードします（二重にエンコードしません）。%XX を含まない組は JMeter がエンコードします。
- multipart のボディは、%XX を元の文字に戻した値をそのまま送信します。
- リクエストボディは記入したとおり（前後の空白・改行を含めて）送信します。空白だけのセルは空欄として扱います。
- GET / DELETE / HEAD / OPTIONS / TRACE ではリクエストボディは使用できません（指定した場合は警告を表示して無視します）。
- URL は http / https（${PROTOCOL} のような変数も可）とホスト名が必要です。ホスト名が無い・ポート番号が 1～65535 でないなど、正しくない URL の API は警告を表示してスキップします。URL の「ユーザー名:パスワード@」は送信されないため、警告を表示して取り除きます（Basic 認証はヘッダに Authorization: Basic … を記入してください）。
- ヘッダに Cookie を書いた場合、クッキー管理（設定 cookie_manager）が有効でその URL へ送るクッキー（設定 cookies・応答の Set-Cookie）があると、JMeter はヘッダの Cookie をそのクッキーで置き換えます（生成時に警告を表示します）。クッキーは設定 cookies に記入してください。
- CSV の引用符（"）が閉じられていない場合や、Excel の「API一覧」「設定」シートに計算結果の無い数式・エラー値（#N/A など）のセルがある場合は、値が欠けたまま生成しないようエラーにします。

### ボディ形式（auto の場合の自動判定）
<!-- cols: 26,16,76 -->
| 本文の内容 | 判定 | 送信方法 |
|---|---|---|
| { または [ で始まる | json | 本文をそのまま送信。Content-Type が未指定なら application/json を付与 |
| < で始まる | raw（XML） | 本文をそのまま送信。Content-Type が未指定なら application/xml を付与 |
| 名前=値 の形式（改行 / & 区切り） | form | パラメータとして送信（application/x-www-form-urlencoded） |
| 上記以外 | raw | 本文をそのまま送信（Content-Type はヘッダ列で指定） |

- ボディ形式は auto のほか、json / form / raw / xml（本文をそのまま送信。Content-Type が未指定なら application/xml を付与）/ multipart（名前=値 を multipart/form-data のテキスト項目として送信）を指定できます。

## 6.OpenAPI定義から生成
<!-- summary: OpenAPI 定義（JSON）から JMX を生成する手順・変換ルール・OpenAPI 用設定ファイル -->
generate コマンドの -i に OpenAPI 3.0.x の定義ファイル（JSON、拡張子 .json）を指定すると、定義の各操作（パスとメソッドの組）を「API一覧」と同じ 1行 = 1API に変換してから JMX を生成します。API は定義に書かれた順番に実行されます。

### 生成手順
```bash
# RHEL 9.8
./jmeter_api_tool.sh generate -i openapi.json
./jmeter_api_tool.sh generate -i openapi.json -c input/openapi_config.csv --seed 12345
```
```powershell
# Windows 11
.\jmeter_api_tool.bat generate -i openapi.json
.\jmeter_api_tool.bat generate -i openapi.json -c input\openapi_config.csv -Seed 12345
```

<!-- cols: 24,28,66 -->
| sh のオプション | PowerShell のオプション | 説明 |
|---|---|---|
| -c ファイル | -OpenApiConfig（-c） | OpenAPI 用設定ファイル（下記）。省略時は各項目の既定値を使用 |
| --seed 数 | -Seed 数 | テストデータの乱数シード（0 以上の整数・12 桁以内）。同じ値なら同じテストデータを再生成します。省略時は毎回ランダム（使ったシードは生成時に表示） |
| --any-method メソッド | -AnyMethod メソッド | x-amazon-apigateway-any-method（ANY）の API で送るメソッド（GET / POST / PUT / PATCH / DELETE / HEAD / OPTIONS / TRACE。既定: GET） |
| --required-only | -RequiredOnly | 必須（required）のパラメータ・プロパティ・リクエストボディだけを生成 |
| --use-examples | -UseExamples | example / default があればランダム値より優先して使用 |
| --placeholder-value 数値 | -PlaceholderValue 数値 | 値の位置に引用符なしで書かれた ${...}（JSON として読めない部分）に仮に入れる数値（既定: 3000） |

- -s（設定ファイル）・-o・-n・--split・-f の使い方は Excel / CSV と同じです。-s を省略した場合は「入力ファイル名_settings.csv」があれば読み込み、無ければ既定値を使います。
- 対象は OpenAPI 3.0.x の JSON です（3.1 など 3.0.x 以外は警告を表示し、3.0.x と共通の項目だけを解釈します）。YAML・Swagger 2.0・外部ファイルへの $ref には対応していません（YAML は JSON に変換してから指定してください）。

### API一覧への変換ルール
<!-- cols: 24,94 -->
| API一覧の列 | OpenAPI 定義から設定する値 |
|---|---|
| No / 有効 / API名 | 定義の順番 / Y / 「メソッド パス [operationId]」（ANY は「ANY(GET) パス」） |
| メソッド / URL | 操作のメソッドとパス。パスパラメータはデータ型に合ったランダム値（style: simple / label / matrix と explode に従い、区切り文字以外を URL エンコード）。接続先とパスの先頭は設定 base_url（operation / path に servers がある場合はその接続先） |
| クエリパラメータ | in: query のパラメータ（style / explode に従って展開。explode しない配列・オブジェクトと spaceDelimited / pipeDelimited は、各値を URL エンコードしてから区切り文字でつなぐ。content で定義したパラメータは JSON などの文字列） |
| ヘッダ | Content-Type（リクエストボディの形式）、Accept（成功応答の形式）、in: header / in: cookie のパラメータ、OpenAPI 用設定 API_HEADERS の値（同じ名前のヘッダは API_HEADERS の値を使用） |
| ボディ形式 / リクエストボディ | requestBody の定義から生成（JSON → json、application/x-www-form-urlencoded → form（encoding の style / explode に対応）、multipart/form-data → multipart、XML → xml、テキストなど → raw） |
| 期待ステータス | 2xx の応答コード（カンマ区切り。2XX だけの場合は空欄） |
| 備考 | 概要・説明・operationId・認可（security）・API Gateway 統合（x-amazon-apigateway-integration）・乱数シードなど |

- パラメータ・リクエストボディの値は、データ型・format・pattern・minimum / maximum・enum などの定義からランダムに生成します。生成の規則は JMeter_Tools の openapi2jmx と同じで、同じシードなら同じ値になります。
- 待機時間は設定 default_wait_ms を使います。正規表現抽出・JSON抽出・前処理・後処理・応答検証文字列・カスタムエラー検証・応答時間上限は生成しないため、必要に応じて JMeter GUI で追加してください。
- 認証ヘッダ（Authorization・API-Key）はランダム値では通らないため、OpenAPI 定義のパラメータからは生成しません。Authorization は設定 common_headers、または OpenAPI 用設定ファイルの HEADERS / TOKEN_DIR で、API-Key は API_HEADERS で指定します（API_HEADERS の既定値の API-Key: XXXXXXX は実際のキーに書き換えてください）。指定が無い場合は生成時に警告を表示します。
- GET / DELETE / HEAD / OPTIONS / TRACE のリクエストボディは、Excel / CSV と同じ規則で送信しません（警告を表示します）。
- operation または path に servers がある場合は、その servers[0].url をその API の接続先にします（相対 URL はドキュメントの接続先のホストを使います）。設定ファイル（-s）で base_url を指定した場合は、すべての API をその接続先に送ります。OpenAPI 用設定の PROTOCOL / HOST / PORT は operation / path の servers にも反映します。
- in: cookie のパラメータはヘッダ Cookie に設定します。クッキー管理（設定 cookie_manager）が有効でクッキーがあると JMeter が置き換えるため、生成時に警告を表示します。
- 設定ファイルで空欄の base_url（servers[0].url。無い場合は http://localhost:8080）・test_plan_name（「タイトル APIのバージョン（OpenAPI のバージョン）」）・output_file（「タイトル.jmx」）は OpenAPI 定義の値を使います（output_file は -n / -JmxName が優先）。
- 共通ヘッダ・クッキー・連番・CSV / Excel データ読込・結果出力などの要素は、Excel / CSV から生成する場合と同じく設定（「4.入力項目_設定」）に従って生成されます。CSV / Excel データ読込は既定で ON のため、サンプルデータ（data/testdata.csv / .xlsx）も作成されます。使わない場合は設定 csv_data / excel_data を OFF にしてください。

### OpenAPI 用設定ファイル（openapi_config.csv）
OpenAPI 定義から生成する場合だけ使う設定ファイルです。init で作成される input/openapi_config.csv（列は設定 CSV と同じ）の「設定値」を記入し、generate の -c / -OpenApiConfig で指定します。設定値が空欄の項目は使われず（API_HEADERS は既定値を使用）、テンプレートのままなら -c を指定しない場合と同じ JMX になります。記入した項目は、設定ファイル（-s）・OpenAPI 定義の値より優先します。

<!-- cols: 14,28,24,26,60 -->
| 区分 | 設定キー | 設定項目 | 既定値 | 説明 |
|---|---|---|---|---|
| 接続先 | `PROTOCOL` | プロトコル | （空欄） | 共通変数 PROTOCOL の既定値（http / https）。空欄 = OpenAPI 定義（servers[0].url）または設定 base_url の値。記入した値は operation / path の servers の接続先にも使います。実行時は -JPROTOCOL=値 で変更できます |
| 接続先 | `HOST` | ホスト名 | （空欄） | 共通変数 HOST の既定値（例: api.example.com）。空欄 = OpenAPI 定義（servers[0].url）または設定 base_url の値。記入した値は operation / path の servers の接続先にも使います。実行時は -JHOST=値 で変更できます |
| 接続先 | `PORT` | ポート番号 | （空欄） | 共通変数 PORT の既定値（1～65535）。空欄 = 未設定（ポート番号なし。http は 80 / https は 443 で接続）。PROTOCOL と HOST も空欄の場合は OpenAPI 定義（servers[0].url）または設定 base_url の値。記入した値は operation / path の servers の接続先にも使います。実行時は -JPORT=値 で変更できます |
| HTTPヘッダ | `HEADERS` | HTTPヘッダ | （空欄） | 全 API に付ける HTTP ヘッダ（共通ヘッダの HTTP Header Manager に追加）。「名前: 値」を改行区切り（例: X-Api-Key: キーの値）。設定 common_headers と同じ名前のヘッダはこちらを使います |
| HTTPヘッダ | `API_HEADERS` | 各APIのHTTPヘッダ（初期値） | Accept: application/json<br>Transaction-ID: XXXXXXXXX<br>Transaction-Class: 1<br>User-ID: xxxxxxxx<br>API-Key: XXXXXXX | OpenAPI 定義から生成する各 API のヘッダ（API ごとの HTTP Header Manager）の初期値（生成後に JMeter で API ごとに変更できます）。「名前: 値」を改行区切り。OpenAPI 定義から求めた同じ名前のヘッダ（Accept など）はこちらの値を使います。空欄 = 既定値。付けない場合は「なし」と記入 |
| アクセストークン | `TOKEN_DIR` | アクセストークンのフォルダ | （空欄） | 指定すると、共通ヘッダに Authorization: Bearer ${ACCESS_TOKEN} を追加し、JMeter の実行中に API を呼び出すたびに、このフォルダ直下の拡張子 .token のファイルのうち更新日時が最も新しいファイルの内容を ${ACCESS_TOKEN} に設定します（HEADERS に Authorization を書いた場合はその値を使用）。区切りは \ と / のどちらでも可、相対パスは JMX のフォルダ基準。Windows と Linux のフォルダを ; で区切って書くと、存在する方を使います（例: C:\work\tokens;/home/user/tokens）。実行時は -JACCESS_TOKEN_DIR=フォルダ で変更できます |
| OpenAPI定義の変数 | `PUBLIC_BASE_URL` | ベースURL（${public_base_url}） | （空欄） | OpenAPI 定義（servers[0].url）のプレースホルダ ${public_base_url} に入れる値。URL（例: https://api.example.com/v1）は接続先とパスの先頭に、パス（例: /v1）はパスの先頭（コンテキストルート）に使います。空欄 = 未設定（${public_base_url} を取り除き、パスに付けません） |
| OpenAPI定義の変数 | `NAME_PREFIX` | 名前の接頭辞（${name_prefix}） | （空欄） | OpenAPI 定義（info.title）のプレースホルダ ${name_prefix} に入れる値（例: dev）。テストプラン名と出力する JMX のファイル名に使われます。空欄 = 未設定（${name_prefix} を隣の区切り文字（- _ . / 空白）ごと取り除きます。例: ${name_prefix}-api → api） |

- PROTOCOL / HOST / PORT は、記入した項目だけ base_url と operation / path の servers の接続先を置き換え、パス（例: /v1）はそのまま使います。PORT が空欄の場合はポート番号を付けません（http は 80 / https は 443 で接続）。実行時の -JPROTOCOL= / -JHOST= / -JPORT= も使えます。
- API_HEADERS の値は各 API のヘッダ（API ごとの HTTP Header Manager）の初期値です。生成後は JMeter で API ごとに変更でき、HEADERS（共通ヘッダ）と同じ名前のヘッダは実行時に API 側が優先されます。
- TOKEN_DIR を指定すると、共通ヘッダに Authorization: Bearer ${ACCESS_TOKEN} を追加し、JMeter の実行中に API を呼び出すたびに、フォルダ直下の *.token のうち更新日時が最も新しいファイルの内容（前後の空白・改行・BOM を除く）を ${ACCESS_TOKEN} に設定します。トークンは JMX に書き込まず、実行時に読み込みます。
- 新しい .token ファイルを置く・ファイルを書き換えると、実行中でも次の API 呼び出しから切り替わります（フォルダの確認は 1 秒に 1 回）。拡張子が .token 以外のファイルは使いません。生成時には、そのとき最新の .token ファイル（またはフォルダ・ファイルが無いことの警告）を表示します。
- TOKEN_DIR の区切りは \ と / のどちらでも可、相対パスは JMX のフォルダ基準です。Windows と Linux のフォルダを ; で区切って書くと、実行する環境に存在する方を使うため、同じ JMX を両方で使えます（例: C:\work\tokens;/home/user/tokens）。実行時に -JACCESS_TOKEN_DIR=フォルダ で変更することもできます。
- PUBLIC_BASE_URL / NAME_PREFIX は OpenAPI 定義（servers[0].url・info.title）に入れる値です。未設定（空欄）の場合は ${public_base_url} / ${name_prefix} を取り除くため、パスの先頭やテストプラン名・JMX のファイル名に ${...} は残りません（例: ${name_prefix}-orders-api → orders-api）。設定ファイル（-s）で base_url / test_plan_name / output_file を指定した場合は、その設定の値を使います。

## 7.JMX構成
<!-- summary: 生成される JMX の要素一覧と、削除してよいかの判断基準 -->
生成される JMX のツリー構成です（記入例を生成した場合）。名前が [必須] の要素は削除しないでください。[任意] の要素は、他の要素に影響を与えずに削除できます。

```text
テストプラン
├─ [必須] 共通変数 (User Defined Variables)
├─ [任意] HTTPリクエスト初期値 (HTTP Request Defaults)
├─ [任意] 共通ヘッダ (HTTP Header Manager)
├─ [任意] クッキー管理 (HTTP Cookie Manager)
├─ [任意] 事前処理 (setUp Thread Group)
│   ├─ [任意] テスト開始処理 (JSR223 Sampler)
│   └─ [任意] Excelデータ読込 (JSR223 Sampler)
├─ [必須] メイン処理 (Thread Group)
│   ├─ [任意] 連番 SEQ (Counter)
│   ├─ [任意] 乱数 RANDOM_NO (Random Variable)
│   ├─ [任意] CSVデータ読込 (CSV Data Set Config)
│   ├─ [任意] Excelデータ行取得 (JSR223 PreProcessor)
│   ├─ [任意] 共通前処理 (JSR223 PreProcessor)
│   ├─ [任意] 共通後処理 (JSR223 PostProcessor)
│   ├─ [任意] スループット制御 (Constant Throughput Timer) ※既定は無効
│   ├─ API01_ログイン(POST JSON)  ← HTTP リクエスト（1API = 1つ）
│   │   ├─ [任意] API01 ヘッダ (HTTP Header Manager)
│   │   ├─ [任意] API01 待機 500ms (Constant Timer)
│   │   ├─ [任意] API01 前処理 (JSR223 PreProcessor)
│   │   ├─ [任意] API01 正規表現抽出 ECHO_URL (Regular Expression Extractor)
│   │   ├─ [任意] API01 JSON抽出 AUTH_TOKEN (JSON Extractor)
│   │   ├─ [任意] API01 後処理 (JSR223 PostProcessor)
│   │   ├─ [任意] API01 ステータス検証 200 (Response Assertion)
│   │   ├─ [任意] API01 応答本文検証 (Response Assertion)
│   │   ├─ [任意] API01 カスタムエラー検証 (JSR223 Assertion)
│   │   └─ [任意] API01 応答時間検証 5000ms (Duration Assertion)
│   ├─ API02_商品検索(GET) / API03_注文登録(POST form) / API04_クッキー確認(GET)
│   └─ [任意] 変数確認 (Debug Sampler) ※既定は無効
├─ [任意] 事後処理 (tearDown Thread Group)
│   └─ [任意] テスト終了処理 (JSR223 Sampler)
├─ [任意] 結果ツリー (View Results Tree)
├─ [任意] 集計レポート (Summary Report)
├─ [任意] 統計レポート (Aggregate Report)
├─ [任意] JTL出力 全件 (Simple Data Writer)
├─ [任意] エラー詳細出力 XML (Simple Data Writer)
└─ [任意] 結果ログ出力 (JSR223 Listener)
```

### 要素の役割と削除時の影響
<!-- cols: 30,28,52,44 -->
| 要素 | JMeter の要素 | 役割 | 削除したときの影響 |
|---|---|---|---|
| [必須] 共通変数 | User Defined Variables | 接続先（PROTOCOL / HOST / PORT）と共通変数を定義。値は `${__P(名前,既定値)}` 形式で、実行時に -J で変更可能 | 削除不可（各 API が ${HOST} 等を参照） |
| [任意] HTTPリクエスト初期値 | HTTP Request Defaults | 文字コードと接続 / 応答タイムアウト（CONNECT_TIMEOUT / RESPONSE_TIMEOUT） | タイムアウトが無制限になる |
| [任意] 共通ヘッダ | HTTP Header Manager | 全 API に付与するヘッダ（設定 common_headers） | 共通ヘッダが送信されない |
| [任意] クッキー管理 | HTTP Cookie Manager | 応答の Set-Cookie を保存し、以降のリクエストで送信。事前設定クッキーも送信 | クッキーが送信されない（セッションを使う API は失敗） |
| [任意] 事前処理 | setUp Thread Group | テスト開始前に 1 回だけ実行する処理の入れ物 | 配下の処理（Excel 読込など）も削除される |
| [任意] テスト開始処理 | JSR223 Sampler | 実行条件をログに出力し、集計値をリセット | 開始ログが出ない（動作には影響なし） |
| [任意] Excelデータ読込 | JSR223 Sampler | Excel（.xlsx）をメモリに読み込む（Apache POI 不要）。読み込めない場合は失敗として記録し、テストを停止する | Excel の値が変数に設定されない（「Excelデータ行取得」も無効化・削除する） |
| [必須] メイン処理 | Thread Group | API を実行する。THREADS / RAMP_UP / LOOPS（/ DURATION）で制御 | 削除不可 |
| [任意] 連番 | Counter | 反復ごとに連番を ${SEQ} に設定（全スレッドで一意） | ${SEQ} が未定義になる |
| [任意] 乱数 | Random Variable | 反復ごとに乱数を ${RANDOM_NO} に設定 | ${RANDOM_NO} が未定義になる |
| [任意] CSVデータ読込 | CSV Data Set Config | CSV を 1 反復につき 1 行読み込み、列を変数に設定 | CSV の変数が未定義になる |
| [任意] Excelデータ行取得 | JSR223 PreProcessor | Excel データから反復ごとに 1 行を取り出して変数に設定 | Excel の変数が未定義になる |
| [任意] 共通前処理 | JSR223 PreProcessor | 全 API の直前に実行。${REQUEST_ID} ${TIMESTAMP} ${EPOCH_MS} を生成 | 左記の変数が未定義になる |
| [任意] 共通後処理 | JSR223 PostProcessor | 全 API の直後に実行。${LAST_STATUS} ${LAST_ELAPSED_MS} を設定 | 左記の変数が未定義になる |
| [任意] スループット制御 | Constant Throughput Timer | 1 分あたりの目標リクエスト数（THROUGHPUT）に調整。既定は無効 | なし |
| APIxx_名前 | HTTP Request | API 定義 1 行分のリクエスト | その API が実行されない（配下の要素も削除される） |
| [任意] APIxx ヘッダ | HTTP Header Manager | その API だけに付けるヘッダ | そのヘッダが送信されない |
| [任意] APIxx 待機 | Constant Timer | API 呼び出し前の待機時間 | 待機しなくなる |
| [任意] APIxx 前処理 / 後処理 | JSR223 PreProcessor / PostProcessor | API ごとの前処理・後処理（Groovy） | その処理が行われない |
| [任意] APIxx 正規表現抽出 / JSON抽出 | Regular Expression Extractor / JSON Extractor | 応答から値を取り出して変数に設定 | 後続の API でその変数が未定義になる |
| [任意] APIxx ステータス検証 / 応答本文検証 / 応答時間検証 | Response Assertion / Duration Assertion | 応答の検証。失敗はエラーとして集計 | 検証されなくなる |
| [任意] APIxx カスタムエラー検証 | JSR223 Assertion | 応答本文（HTTP 200 を含む）にカスタムエラー文字列のいずれかが含まれると失敗。-JAPIxx_CUSTOM_ERROR / -JCUSTOM_ERROR で有効/無効を切替 | カスタムエラー文字列の検証がされなくなる |
| [任意] 変数確認 | Debug Sampler | 変数の一覧を結果ツリーに表示（デバッグ用）。既定は無効 | なし |
| [任意] 事後処理 / テスト終了処理 | tearDown Thread Group / JSR223 Sampler | 合計・成功・失敗件数をログに出力し、結果ログを閉じる | 終了時のサマリが出ない |
| [任意] 結果ツリー / 集計レポート / 統計レポート | View Results Tree / Summary Report / Aggregate Report | GUI での結果確認用（ファイル出力なし） | GUI で結果が見られない（CLI 実行には影響なし） |
| [任意] JTL出力 全件 | Simple Data Writer | 全リクエストの結果を result_all.jtl（CSV）に出力 | JTL が出力されない（run コマンドは別途 result.jtl を出力） |
| [任意] エラー詳細出力 XML | Simple Data Writer | 失敗したリクエストのみ、リクエスト・レスポンス全文を error_detail.xml に出力 | エラー詳細が出力されない |
| [任意] 結果ログ出力 | JSR223 Listener | 1 リクエスト 1 行の結果ログ api_result.log を出力 | 結果ログが出力されない |

### 記入例で使っている変数の流れ
<!-- cols: 30,34,54 -->
| 変数 | 設定する要素 | 使っている場所（記入例） |
|---|---|---|
| PROTOCOL / HOST / PORT | [必須] 共通変数 | 全 API の接続先 |
| SEQ | [任意] 連番 | API01 のボディ、API03 の orderNo、API04 のクエリ |
| RANDOM_NO | [任意] 乱数 | API02 のクエリ rand |
| USER_ID / PASSWORD / KEYWORD | [任意] CSVデータ読込 | API01 のボディ、API02 のクエリ |
| ITEM_CODE / ITEM_NAME / QUANTITY | [任意] Excelデータ行取得 | API02 のクエリ、API03 のボディ |
| REQUEST_ID / TIMESTAMP | [任意] 共通前処理 | API01 のヘッダ・ボディ |
| SIGNATURE | API01 前処理 | API01 のヘッダ X-Signature |
| AUTH_TOKEN | API01 JSON抽出 | API02 / API03 の Authorization ヘッダ |
| ORDER_NO | API03 正規表現抽出 | API03 後処理のログ出力 |
| CLIENT_ID | 共通変数（設定 user_variables） | 共通ヘッダ X-Client-Id |

### 要素を削除・無効化するときのポイント
- 一時的に外す場合は、削除より「Disable」（右クリック → Disable、または Ctrl + T）が安全です。
- 変数を設定している要素を削除すると、その変数を使っている箇所では ${変数名} という文字列がそのまま送信されます。上の「変数の流れ」を確認してから削除してください。
- CSV データ読込は、ファイルが見つからないとスレッドがエラーで停止します。CSV を使わない場合は削除してください。
- Excel データ読込は、ファイル・シート・データ行が無い場合や、計算結果の無い数式・エラー値のセルがある場合に、失敗として JTL・レポートに記録してテストを停止します（値の無い変数で API を呼び出さないため）。Excel を使わない場合は「Excelデータ読込」と「Excelデータ行取得」を無効化・削除するか、設定 excel_data を OFF にして生成してください。実行時だけ使わない場合は -JEXCEL_FILE=（空）を指定します。
- アクセストークン読込は、ファイルが無い・空・読み込みに失敗した場合（トークンの更新でファイルを作り直す間・他のプロセスが書き込み中など）、前回読み込んだトークンを使い、次の API の呼び出しで読み直します（一度も読み込めていない場合は空）。トークンはファイル（フォルダ + ファイル名）ごとに共有するため、スレッドグループごとに別のフォルダを指定しても混ざりません。
- 生成時に設定を OFF にすると、その要素は最初から生成されません（「4.入力項目_設定」参照）。

## 8.JMXの更新
<!-- summary: JMeter で調整した JMX を、API 定義の変更に合わせて違う箇所だけ更新する（generate -u） -->
generate に -u（PowerShell は -UpdateJmx）で生成済みの JMX を指定すると、新しい JMX は作らずに、入力ファイル（Excel / CSV / OpenAPI 定義）から生成した内容と比べて、違う箇所だけを既存の JMX に反映します。JMeter GUI で追加した要素や変更した値を残したまま、API の追加・変更・削除を取り込めます。更新する箇所は、書き換える前に一覧で表示します。

### 更新手順
ヘッダデータ・入力パターンを使う定義は generate で再生成します。差分更新の例では API 一覧だけを basic.csv にコピーし、一度生成してから定義を編集します。
```bash
# RHEL 9.8
cp -n input/api_definition.csv input/basic.csv
./jmeter_api_tool.sh generate -i input/basic.csv -n basic.jmx
# 1. 更新箇所を確認する（ファイルは書き換えない）
./jmeter_api_tool.sh generate -i input/basic.csv -u output/basic.jmx --dry-run
# 2. 更新する
./jmeter_api_tool.sh generate -i input/basic.csv -u output/basic.jmx
# OpenAPI 定義の場合
./jmeter_api_tool.sh generate -i openapi.json -c input/openapi_config.csv -u output/OrdersApi.jmx
```
```powershell
# Windows 11
if (-not (Test-Path input\basic.csv)) { Copy-Item input\api_definition.csv input\basic.csv }
.\jmeter_api_tool.bat generate -i input\basic.csv -n basic.jmx
.\jmeter_api_tool.bat generate -i input\basic.csv -u output\basic.jmx -DryRun
.\jmeter_api_tool.bat generate -i input\basic.csv -u output\basic.jmx
.\jmeter_api_tool.bat generate -i openapi.json -c input\openapi_config.csv -u output\OrdersApi.jmx
```

<!-- cols: 22,30,66 -->
| sh のオプション | PowerShell のオプション | 説明 |
|---|---|---|
| -u JMX | -UpdateJmx（-u） | 更新する JMX（このツールで生成したもの）。同じ場所・同じファイル名のまま更新します |
| --dry-run | -DryRun | 更新箇所を表示するだけで、ファイルは書き換えない |

- -i・-s・-c・--seed など入力に関するオプションは、JMX を生成するときと同じです。-o・-n は使いません（指定しても無視します）。--split とは同時に指定できません。
- 更新前の JMX は「JMX名.jmx.日時.bak」に退避します（同じ秒に退避したファイルがある場合は「日時_2」のように連番を付けます）。更新後の JMX を書き終えてから置き換えるため、書き込みに失敗しても元の JMX は残ります。更新した後は、基準ファイル（JMX名.jmx.base.json）と Linux サーバでの実行コマンド（JMX名_linux_cmd.txt）も作り直します。
- 違う箇所が無い場合は、JMX を書き換えません。

### 更新箇所の表示
```text
==== JMX の更新内容（output/api_test.jmx） ====
比較: 前回生成した内容（output/api_test.jmx.base.json）と今回の定義の差分だけを反映します。（以下略）
[変更] [必須] メイン処理 (Thread Group) / API02_商品検索(GET)
       パラメータ / リクエストボディ:
         + sort=new
[競合] [必須] メイン処理 (Thread Group) / API01_ログイン(POST JSON)
       パス: /post-gui → /post-v2
       （JMeter 側でも変更されていましたが、定義の値で更新します）
[削除] [必須] メイン処理 (Thread Group) / API04_クッキー確認(GET)
       HTTP リクエスト（配下の要素 5 件を含む）
[追加] [必須] メイン処理 (Thread Group) / API05_注文取消(DELETE)
       HTTP リクエスト（配下の要素 2 件を含む）
----
追加 1 件 / 変更 1 件 / 削除 1 件 / 競合 1 件 / 維持 0 件（定義に変更が無く JMeter 側の変更を残した箇所: 2、JMeter で削除済みのため追加しなかった要素: 0）
```

<!-- cols: 14,104 -->
| 表示 | 内容 |
|---|---|
| [追加] | 定義に追加された API・要素を JMX に追加します（生成した順番で直前にある要素の後ろ） |
| [変更] | 定義が変わった項目（パス・パラメータ・ヘッダ・ボディ・検証・設定値など）を更新します。複数行の値は、- の行を削除し + の行を追加します |
| [削除] | 定義から無くなった API・要素を、配下の要素ごと JMX から削除します |
| [競合] | JMeter 側と定義の両方で変更されていた項目です。定義の値で更新します（JMeter 側の値は退避した .bak で確認できます） |
| [維持] | ツールが作る共通のスクリプト（テスト開始処理・共通前処理など）を JMeter 側で変更していたため、定義の内容にせず JMeter 側の内容を残した項目です |

### 更新のルール
- 前回生成した内容（基準ファイル JMX名.jmx.base.json）・現在の JMX・今回の定義から生成した内容の 3 つを比べ、前回から定義が変わった箇所だけを JMX に反映します。定義が変わっていない箇所は、JMeter で変更していてもそのまま残します。
- JMeter で追加した要素（このツールが付けない名前の要素）は、更新・削除の対象外です。JMeter で削除した要素は、定義が変わらない限り追加し直しません。
- 要素は名前で対応付けます。HTTP リクエストは名前（APIxx_API名）が同じもの、無ければ番号（コメント欄の「APIxx:」または名前の先頭の APIxx_）、API名の順で探します（OpenAPI 定義の場合は、API名（メソッド パス [operationId]）を番号より先に使います）。[必須] / [任意] で始まる要素の名前を JMeter で変更すると、このツールの要素として扱われなくなり、更新されません。
- JMeter で並べ替えた要素の順番は、そのまま残します（順番の違いは更新しません）。
- JMeter で保存し直した JMX（書式・属性の順番が変わったもの）も更新できます。改行コード（LF / CRLF）は元の JMX に合わせます。
- 基準ファイルが無い場合（ファイルを削除した場合や、基準ファイルを作らない以前の版で生成した JMX）は、現在の JMX と今回の定義を直接比べ、違う箇所を定義の内容に更新します。JMeter で変更した値も定義の値に戻り、JMeter で削除した要素も追加し直すため（JMeter で追加した要素と、共通のスクリプトの変更は残します）、先に --dry-run / -DryRun で確認してください。1 回更新すると基準ファイルが作られ、次からは JMeter の変更を残す比較になります。
- OpenAPI 定義の場合は、同じ API名の API の番号（APIxx）を引き継ぎ、追加された API には既存の番号の続きを付けます。基準ファイルがあれば、操作の定義（パラメータ・リクエストボディ・参照先のスキーマ）が変わっていない API は前回と同じテストデータを使います。乱数シードは前回の値（基準ファイル、無ければ JMX のコメントに書かれた値）を使います（--seed / -Seed で変更できます）。v1.1.0 で OpenAPI 定義から作る行の形式（パス・クエリの style など）を変えたため、v1.0.0 の基準ファイルを使う最初の更新では、すべての API の行を前回と同じ乱数シードで作り直します（定義が同じならテストデータの値は同じで、変わった形式の箇所だけが [変更] になります）。

## 9.実行方法
<!-- summary: GUI / CLI での実行方法、run コマンド、実行時に変更できるプロパティ -->

### 実行モードの使い分け
<!-- cols: 16,46,56 -->
| モード | 用途 | コマンド例 |
|---|---|---|
| GUI モード | シナリオの作成・動作確認・デバッグ（少量の実行） | `jmeter -t output/api_test.jmx` |
| CLI モード | 負荷試験・大量件数の実行・定期実行 | `jmeter -n -t output/api_test.jmx -l result.jtl -e -o report` |

### run コマンド（推奨）
run コマンドは CLI モードで JMeter を実行し、結果フォルダ（result/JMX名_日時/）に JTL・ログ・HTML レポートをまとめて出力し、最後に集計結果を表示します。

```bash
# RHEL 9.8
# 既定（1スレッド × 1回）
./jmeter_api_tool.sh run -t output/api_test.jmx
# 10 スレッド × 100 回（1 API あたり 1,000 件）、ランプアップ 10 秒
./jmeter_api_tool.sh run -t output/api_test.jmx --threads 10 --loops 100 --rampup 10
# 接続先を切り替え、ヒープを 2GB にして実行
./jmeter_api_tool.sh run -t output/api_test.jmx --threads 50 --loops 200 -J HOST=stg.example.com --heap 2g
```

```powershell
# Windows 11
.\jmeter_api_tool.bat run -t output\api_test.jmx
.\jmeter_api_tool.bat run -t output\api_test.jmx -Threads 10 -Loops 100 -RampUp 10
.\jmeter_api_tool.bat run -t output\api_test.jmx -Threads 50 -Loops 200 -Prop HOST=stg.example.com -Heap 2g
```

<!-- cols: 24,30,64 -->
| sh のオプション | PowerShell のオプション | 説明 |
|---|---|---|
| -t ファイル | -Jmx（-t） | 実行する JMX。必須 |
| --threads 数 | -Threads | スレッド数（THREADS） |
| --rampup 秒 | -RampUp | ランプアップ秒数（RAMP_UP） |
| --loops 数 | -Loops | ループ回数（LOOPS）。-1 で無限 |
| --duration 秒 | -Duration | 実行時間（DURATION）。設定 duration を指定して生成した JMX のみ有効 |
| -J 名前=値 | -Prop 名前=値,名前=値 | 任意のプロパティ。sh は複数回指定可。PowerShell / .bat はカンマ区切りまたは配列で指定可（`SEND_ONLY=API01,API02` のようなカンマを含む値も保持。値に `,名前=値` を含む場合は `\,` でエスケープ: `-Prop "FILTER=a=1\,b=2"`） |
| -s ファイル | -SettingsFile（-s） | 環境変数（JMETER_HOME / JAVA_HOME / Path / HEAP）を読み込む設定ファイル（Excel の「設定」シートまたは設定 CSV。省略時は input/api_definition.xlsx → api_definition_settings.csv を参照） |
| -o フォルダ | -OutDir（-o） | 結果の出力先（既定: result） |
| --heap サイズ | -Heap | JVM のヒープサイズ（例: 2g または -Xms2g -Xmx2g。Windows の .bat / -File から `:` を含む JVM 引数を渡す場合は `-Heap:"-Xms2g -Xmx2g -XX:MaxMetaspaceSize=512m"`）。省略時は設定ファイル HEAP → 環境変数 HEAP → 1g |
| --jmeter-home フォルダ | -JMeterHome | JMeter のフォルダ。省略時は設定ファイル JMETER_HOME → 環境変数 JMETER_HOME → PATH → 標準的な場所の順に探索 |
| --fail-on-error | -FailOnError | 失敗したリクエストがあれば終了コード 2 を返す（CI 用）。API の CSV 読み込み失敗や結果が 0 件の場合は、この指定の有無にかかわらず 1 を返します。 |
| -- 以降の引数 | -ExtraArgs "引数" | JMeter にそのまま渡す追加オプション（例: プロキシ -H proxy.example.com -P 8080。-ExtraArgs は空白で区切り、空白を含む値は ' または " で囲みます） |

- `run` は既定で `input/api_definition.xlsx`（または `input/api_definition_settings.csv`、`-s` / `-SettingsFile` で別の設定ファイルも指定可）の環境変数設定（`JMETER_HOME`・`JAVA_HOME`・`Path（追加するパス）`・`HEAP`）を起動時に適用します。`JAVA_HOME` が空欄の場合は既存環境の `JAVA_HOME` をそのまま利用します（`--jmeter-home`・`--heap` の指定がある場合はコマンドライン引数が優先）。

### 実行時に変更できるプロパティ
<!-- cols: 34,32,52 -->
| プロパティ | 既定値 | 説明 |
|---|---|---|
| THREADS | 設定 threads | 同時に実行するスレッド数（仮想ユーザー数） |
| RAMP_UP | 設定 ramp_up | 全スレッドが起動するまでの秒数 |
| LOOPS | 設定 loops | 各スレッドの繰り返し回数（-1 = 無限） |
| DURATION | 設定 duration | 実行時間（秒）。duration を指定して生成した JMX のみ |
| THROUGHPUT | 設定 throughput_per_min | スループット制御を有効にした場合の目標（件 / 分） |
| PROTOCOL / HOST / PORT | URL から自動設定 | 接続先。2 つ目以降のホストは HOST_2、HOST_3 … |
| CONNECT_TIMEOUT / RESPONSE_TIMEOUT | 10000 / 30000 | 接続 / 応答タイムアウト（ミリ秒） |
| CSV_FILE | data/testdata.csv | CSV データファイル（相対パスは JMX のフォルダ基準） |
| EXCEL_FILE / EXCEL_SHEET | data/testdata.xlsx / 先頭シート | Excel データファイルとシート名 |
| RESULT_DIR | ~/result | JTL・結果ログの出力先（~/ は JMX のフォルダ。run コマンドは自動設定） |
| LOG_RESPONSE | error | 結果ログへの本文出力（none / error / all） |
| LOG_MAX_CHARS | 1000 | 結果ログに出力する本文の最大文字数 |
| CUSTOM_ERROR | （空欄） | 全 API のカスタムエラー検証の有効/無効を一括切替（true / false。空欄 = 各 API の初期設定を使用。APIxx_CUSTOM_ERROR が優先） |
| APIxx_CUSTOM_ERROR | （空欄） | API ごとのカスタムエラー検証の有効/無効（true / false。空欄 = API一覧の初期設定を使用。CUSTOM_ERROR より優先） |
| 共通変数の名前（例: ENV） | 設定 user_variables | 設定で定義した共通変数 |

- merge でまとめた JMX では、既定値がマージ先と違うプロパティの名前に _2 / _3 … が付きます（例: HOST_2、ACCESS_TOKEN_DIR_2、THREADS_2。「15.JMXのマージ」参照）。

### Linux サーバで実行するコマンド（JMX名_linux_cmd.txt）
generate で JMX を生成すると、同じフォルダに「JMX名_linux_cmd.txt」（例: api_test_linux_cmd.txt）を出力します。JMX を Linux サーバに持ち込み、このツールを使わずに JMeter の CLI で実行するためのテキストファイルで、次の内容を記載しています。
- 前提（Java・JMeter のインストール）と、サーバに持ち込むファイル（JMX・CSV / Excel のデータファイル・アクセストークンのフォルダ・ウォームアップの warmup/）
- Linux サーバへの移送ガイド: (1) 転送用アーカイブ（JMX名_bundle.tar.gz）の作り方（Windows の PowerShell は標準の tar.exe、Git Bash / Linux は tar）・(2) サーバへの転送（scp・WinSCP）・(3) サーバ上での展開（改行コード・実行権限）・(4) サーバの環境設定（Java・JMeter 5.6.3 のインストール、環境変数 JMETER_HOME / PATH / HEAP、ulimit などの OS の上限、時刻・文字コード、ディスク、疎通、接続先・テストデータ・アクセストークン）・(5) 実行（JMeter の前にウォームアップ）・(6) 結果の回収と、Windows の Git Bash を Linux サーバの代わりにして手順を確かめる方法
- そのまま貼り付けて実行できるコマンド: (A) ウォームアップ（./warmup/warmup.sh -f warmup/JMX名_targets.txt。最後に RESULT: OK と表示されたら次へ）→ (B) JMeter の実行（結果フォルダの作成と -n / -t / -l / -j / -e -o / -J の指定。複数行と 1 行の 2 通り）
- JMeter のオプションと、JMX で使っているプロパティ（-J名前=値）ごとの説明・既定値
- 実行後の確認方法と、実行中の停止方法

### JMeter の前のウォームアップ（warmup/）
テスト用 LAN に接続した直後などは、初回の名前解決に時間がかかり、JMeter が「ホストが見つからない」エラーになることがあります。generate は、JMX のフォルダの warmup/ に、接続先の名前解決（と TCP 接続）を成功するまで繰り返して確認するスクリプトと、その対象の一覧を出力します。JMX名_linux_cmd.txt の手順では、JMeter（perf 構成は実行スクリプト）の前に毎回実行し、最後に「RESULT: OK」と表示されることを確認してから JMeter を実行します。warmup/requests.txt（HTTP リクエストの一覧）を作成しておくと、その後に各リクエストを curl で 1 回ずつ送信し、ステータス 200 が返るかも確認します（HTTP チェック。下記）。
<!-- cols: 34,84 -->
| ファイル | 説明 |
|---|---|
| warmup/warmup.sh | Linux 用（bash・getent・timeout を使用）。例: ./warmup/warmup.sh -f warmup/api_test_targets.txt |
| warmup/warmup.bat / warmup.ps1 | Windows 用（warmup.bat が実行ポリシーを回避して warmup.ps1 を起動）。例: warmup\warmup.bat -TargetFile warmup\api_test_targets.txt。Git Bash には getent が無いため、Git Bash でも ./warmup/warmup.bat を使います |
| warmup/JMX名_targets.txt | 対象の一覧。JMX の HTTP リクエストの接続先（プロトコル・ホスト・ポート）を、JMX の既定値で「ホスト名:ポート」の形で書きます（# の後ろは JMX の設定。例: postman-echo.com:443    # ${PROTOCOL}://${HOST}:${PORT}）。実行時に -JHOST= や props/ のプロパティファイルで接続先を変える場合は、このファイルも同じ値に書き換えます |
| warmup/requests.txt | （任意。generate は出力しません）HTTP チェックで送信するリクエストの一覧。作成すると、warmup.sh / warmup.bat が引数の指定なしで読み込みます（書式は下記。サンプル: このツールの warmup/requests.sample.txt） |

- 終了コード: 0 = すべての対象（と HTTP リクエスト）が OK / 1 = 1 つ以上の対象（または HTTP リクエスト）が失敗（RESULT: NG。JMeter を実行せずに、DNS サーバ・/etc/hosts・ネットワーク・ファイアウォールを、HTTP チェックの失敗はサーバの状態と requests.txt の内容を確認）/ 2 = 指定の誤り（requests.txt の書式の誤り・curl が無い場合を含む）。成功したときだけ JMeter を実行する場合は && でつなぎます（例: ./warmup/warmup.sh -f warmup/api_test_targets.txt && jmeter -n -t api_test.jmx ...）。
- 主なオプション: 最大試行回数（warmup.sh -n / warmup.bat -MaxAttempts。既定 10）、再試行の間隔の秒数（-i / -IntervalSec。既定 3）、1 回の確認のタイムアウト秒数（-t / -TimeoutSec。既定 5）。
- HTTP チェック（任意）: スクリプトと同じフォルダ（warmup/）に requests.txt を置くか、warmup.sh -r ファイル / warmup.bat -RequestFile ファイル で指定すると、名前解決・TCP 接続の確認の後に、各 HTTP リクエストを curl で上から順に 1 回ずつ送信し、ステータス 200 が返るかを確認します（--- HTTP check ---）。GET / POST に対応し、ヘッダとボディ（UTF-8）も指定できます（書式: 「POST URL」の行（GET はメソッドを省略可）、続けて「名前: 値」のヘッダの行、空行の後にボディ。### で始まる行で区切ります）。失敗したリクエストがあっても全件を送信し、リトライはしません（POST を重複して送らないため）。200 以外は [FAIL] とステータス・応答の先頭を表示し、リダイレクトは追跡しません。リクエスト先のホストは自動的にウォームアップの対象に加わります。自己署名証明書のサーバは -k / -SkipCertificateCheck、1 リクエストのタイムアウトは -T / -HttpTimeoutSec（既定 30 秒）。Linux は curl コマンドが必要です（Windows は標準の curl.exe を使います）。requests.txt が無い場合は、HTTP リクエストを送信しません。
- 既にあるファイルは上書きしません（対象の一覧をサーバの接続先に書き換えて使うため）。JMX の接続先から作り直す場合は、generate / linux-cmd に -f / -Force を付けます。対象一覧の編集内容も置き換わります。スクリプトが前の版で生成したもの（または編集したもの）の場合は、その旨を表示します。
- perf / perf_manual 構成の実行スクリプト（run/run_JMX名.sh・.bat）からの自動実行: 「設定」シート（設定 CSV）の warmup_target_file（対象の一覧ファイル。例: warmup/JMX名_targets.txt）・warmup_request_file（リクエストファイル。例: warmup/requests.txt）のどちらかを記入して generate すると、実行スクリプトが開始の確認（y）の後、JMeter を起動する前にウォームアップを実行し、RESULT: OK の場合だけ性能試験を開始します（失敗した場合は JMeter を起動せずに終了コード 1）。両方とも空欄の場合は実行しません。記入していても、実行時に --no-warmup を付けると実行しません（「16.性能試験の構成（perf）」）。
- スクリプトの元のファイルは、このツールと同じフォルダの warmup/ にあります（説明: warmup/README.md）。

generate は、JMX を生成したあとの「次の手順」に続けて、この移送ガイドを画面にも表示します（アーカイブのコマンドは、その JMX のフォルダと、いまあるファイルに合わせた内容です。データファイルなどがまだ無い場合・JMX のフォルダの外にある場合は、その旨を表示します）。

JMeter で編集した JMX などから作り直す場合は、linux-cmd コマンドを使います。
```bash
./jmeter_api_tool.sh linux-cmd -t output/api_test.jmx       # RHEL 9.8
```
```powershell
.\jmeter_api_tool.bat linux-cmd -t output\api_test.jmx      # Windows 11
```

<!-- cols: 24,30,64 -->
| sh のオプション | PowerShell のオプション | 説明 |
|---|---|---|
| -t ファイル | -Jmx（-t） | 対象の JMX。必須 |
| -o フォルダ | -OutDir（-o） | 出力先フォルダ（既定: JMX と同じフォルダ） |
| -f, --force | -Force（-f） | 既存の warmup/ スクリプト・対象一覧も含めて上書き再生成 |

- コマンドの -J の値は、JMX に書かれた既定値（${__P(名前,既定値)} の既定値）です。接続先・スレッド数など、必要な値に書き換えてから実行してください。
- JMX の ${__P(名前,既定値)} を読み取って作るため、JMeter で追加・変更したプロパティも反映されます。

### JMeter を直接実行する場合
```bash
# RHEL 9.8（-f は既存の結果ファイル・レポートフォルダを削除してから実行）
jmeter -n -t output/api_test.jmx -l result/result.jtl -j result/jmeter.log \
  -e -o result/report -f -JTHREADS=10 -JLOOPS=100 -JRESULT_DIR=result
```
```powershell
# Windows 11
& "$env:JMETER_HOME\bin\jmeter.bat" -n -t output\api_test.jmx -l result\result.jtl -j result\jmeter.log -e -o result\report -f -JTHREADS=10 -JLOOPS=100 -JRESULT_DIR=result
```
- RESULT_DIR を相対パスで指定した場合は、JMeter を起動したフォルダ（カレントディレクトリ）が基準になります。
- HTML レポートの出力先（-o）は、存在しないか空のフォルダである必要があります（-f を付けると自動で削除されます）。

### GUI モードで実行する場合
- メニューの「Run」→「Start」（Ctrl + R）で実行し、「結果ツリー」「集計レポート」で結果を確認します。
- GUI で実行した場合も、JTL・結果ログは RESULT_DIR（既定: JMX と同じフォルダの result）に出力されます。
- GUI での大量実行は避けてください。画面の描画で JMeter 自体が遅くなり、正しく測定できません。

## 10.大量実行
<!-- summary: 件数の考え方、負荷試験の推奨設定、JVM・OS の調整 -->

### リクエスト件数の考え方
総リクエスト件数 = THREADS（スレッド数）× LOOPS（ループ回数）× 有効な API の数

<!-- cols: 22,50,46 -->
| 目的 | 指定例 | 件数（API 4 本の場合） |
|---|---|---|
| 疎通確認（既定） | THREADS=1, LOOPS=1 | 4 件 |
| 少量の連続実行 | THREADS=1, LOOPS=100 | 400 件 |
| 並列実行 | THREADS=10, LOOPS=100 | 4,000 件 |
| 時間指定の負荷試験 | 設定 duration=600 で生成し、THREADS=50, LOOPS=-1 | 600 秒間継続 |
| CSV の行数だけ実行 | LOOPS=-1、設定 csv_recycle=false・csv_stop_thread=true | CSV 行数 × API 数 |

### 負荷試験の推奨設定
- CLI モード（run コマンド、または jmeter -n）で実行します。
- [任意] 結果ログ出力は 1 件ごとにファイルへ書き込むため、毎秒数百件を超える場合は無効化するか、LOG_RESPONSE=none にします。
- [任意] JTL出力 全件 は run コマンドの result.jtl と同じ内容を別ファイルに書き込むため、大量実行時は無効化してかまいません。
- [任意] 結果ツリー / 集計レポート / 統計レポートは CLI では負荷になりにくいですが、不要なら削除または無効化します。
- 待機時間（Constant Timer）で実際の操作間隔を再現し、スループット制御で目標の件数 / 分に合わせます。
- ランプアップは「スレッド数 ÷ 1 秒あたりに増やしたいスレッド数」を目安にし、急激に負荷をかけないようにします。
- Excel データは全行をメモリに読み込むため、数万行を超えるデータは CSV を使ってください。

### JVM のヒープサイズ
<!-- cols: 22,30,66 -->
| 規模の目安 | ヒープ | 指定方法 |
|---|---|---|
| 〜100 スレッド | 1g（既定） | 指定不要 |
| 〜500 スレッド | 2g 〜 4g | run コマンドの --heap 4g / -Heap 4g |
| 500 スレッド超 | 4g 以上、または分散実行 | 同上。JMeter を直接実行する場合は環境変数 HEAP（例: -Xms4g -Xmx4g -XX:MaxMetaspaceSize=256m） |

### OS の調整（RHEL 9.8）
```bash
# ファイルディスクリプタの上限（スレッド数が多い場合）
ulimit -n                 # 現在値の確認
ulimit -n 65535           # 一時的に変更（恒久的には /etc/security/limits.conf）
# エフェメラルポートの範囲
sysctl net.ipv4.ip_local_port_range
```

### OS の調整（Windows 11）
- 動的ポートの範囲は `netsh int ipv4 show dynamicport tcp` で確認できます。
- 長時間の試験では、スリープ・省電力の設定を無効にしてから実行します。
- ウイルス対策ソフトのリアルタイムスキャンが結果ファイルの書き込みを遅くする場合があります（除外設定は社内のルールに従ってください）。

### 分散実行（参考）
1 台で必要な負荷をかけられない場合は、JMeter の分散実行（コントローラ 1 台 + 負荷生成サーバー複数台）を利用します。各サーバーで `jmeter-server` を起動し、`jmeter -n -t output/api_test.jmx -R サーバー1,サーバー2` で実行します。CSV / Excel のデータファイルは各サーバーの同じパスに配置が必要です。詳細は JMeter 公式マニュアルの「Remote Testing」を参照してください。

## 11.結果確認
<!-- summary: 出力ファイルの場所と見方（HTML レポート・JTL・ログ・Excel レポート） -->

### run コマンドの出力先
```text
result/api_test_20261011_103000/
├─ result.jtl          全リクエストの結果（CSV 形式）
├─ jmeter.log          JMeter の実行ログ
├─ report/index.html   HTML ダッシュボードレポート
├─ api_result.log      結果ログ（[任意] 結果ログ出力）
├─ result_all.jtl      JTL（[任意] JTL出力 全件）
└─ error_detail.xml    失敗したリクエストの詳細（[任意] エラー詳細出力。失敗がある場合のみ）
```

### HTML レポート（report/index.html）
<!-- cols: 28,90 -->
| 画面 | 確認するポイント |
|---|---|
| Dashboard | APDEX（応答の満足度）、成功 / 失敗の割合、Statistics（API ごとの件数・エラー率・平均・90/95/99 パーセンタイル・スループット）、Errors（エラーの種類） |
| Charts → Over Time | 応答時間・スループットの時間推移（性能劣化やエラー急増のタイミング） |
| Charts → Throughput | 1 秒あたりのリクエスト数、応答コード別の件数 |
| Charts → Response Times | 応答時間の分布、パーセンタイル |

JTL から HTML レポートを作り直す場合は `jmeter -g result.jtl -o report2` を実行します。

### JTL（result.jtl）の主な列
<!-- cols: 22,96 -->
| 列 | 内容 |
|---|---|
| timeStamp | 開始時刻（エポックミリ秒） |
| elapsed | 応答時間（ミリ秒） |
| label | API 名（HTTP リクエストの名前） |
| responseCode / responseMessage | HTTP ステータスとメッセージ |
| threadName | スレッド名 |
| success | 成否（true / false） |
| failureMessage | 検証（Assertion）エラーの内容 |
| bytes / sentBytes | 受信 / 送信バイト数 |
| grpThreads / allThreads | 実行中のスレッド数 |
| URL | リクエストの URL |
| Latency / Connect / IdleTime | 最初の応答までの時間 / 接続時間 / 待機時間（ミリ秒） |

### 結果ログ（api_result.log）
タブ区切りのテキストで、1 リクエスト 1 行です。列は「日時・結果（OK / NG）・ステータス・応答時間ms・受信バイト・ラベル・リクエスト（メソッドと URL）・スレッド・メッセージ」です。失敗時（LOG_RESPONSE=all の場合は全件）は次の行に [REQUEST] / [RESPONSE] として送信内容と応答本文（LOG_MAX_CHARS 文字まで）を出力します。最終行には合計・成功・失敗件数が出力されます。

### エラー詳細（error_detail.xml）
失敗したリクエストだけを、リクエストヘッダ・本文とレスポンスヘッダ・本文付きで出力します。JMeter GUI の「結果ツリー（View Results Tree）」の「Filename」欄でこのファイルを開くと、内容を画面で確認できます。

### jmeter.log
- 「==== テスト開始」「==== テスト終了」の行に、実行条件と合計・成功・失敗件数が出力されます。
- 失敗したリクエストは「[API NG]」で始まる警告として出力されます。
- スクリプトのエラーは ERROR / WARN として出力されます。うまく動かない場合はまずこのファイルを確認してください。

### Excel レポート（jmeter_report.bat。Windows 11）
run コマンドの結果フォルダ（result/JMX名_日時/）や、perf 構成の実行スクリプトの結果フォルダ（results/<RUN_ID>/）のファイルを読み込み、性能試験結果の Excel レポート（.xlsx）を作成します。Windows PowerShell 5.1 / PowerShell 7 で動作し、Excel・追加モジュールは不要です。Linux サーバで実行した場合は、結果フォルダを Windows にコピーしてから指定します。perf / perf_manual 構成の Windows の実行スクリプト（run\run_JMX名.bat）は、試験の終了後にこのレポートを結果フォルダに自動で作成し、そのフォルダを開きます（props/JMX名_env.properties の AUTO_REPORT。false で作成しません）。
```powershell
.\jmeter_report.bat -i result\api_test_20261011_103000       # standard 構成（run コマンドの結果フォルダ）
.\jmeter_report.bat -i output\perf\results\<RUN_ID>           # perf 構成（実行スクリプトの結果フォルダ）
.\jmeter_report.bat -i result                                 # 結果ファイルの無いフォルダ → その中の最も新しい結果フォルダ
.\jmeter_report.bat -i <結果フォルダ> -Percentile 95 -ResponseTimeLimit 2000 -ErrorRateLimit 0.5   # 判定の基準を変更
.\jmeter_report.bat -Guide                                    # 各数値項目の説明書（docs\JMeter_Report_Metrics_Guide.xlsx）を出力
```
<!-- cols: 32,86 -->
| シート | 内容 |
|---|---|
| サマリー | 総合判定（合格 / 要確認 / 不合格）と理由、試験の概要、主要指標、判定基準と結果、ポイント、問題点・リスクと推奨対応、API 別の結果 |
| API別統計 | API ごとの件数・エラー率・応答時間（平均・中央値・90/95/99%tile・最大）・スループット・通信量・Apdex・判定、応答時間の内訳 |
| 時系列 / 応答時間分布 / エラー分析 | スループット・応答時間・エラー・スレッド数の推移（グラフ）、パーセンタイルと度数分布、エラーの種類別・API 別の件数と内容 |
| 送信量判定 / ステージ別 / 1分値推移 | perf 構成のみ: 評価区間の API 別の送信量の判定、負荷倍率（ステージ）ごとの応答時間・スループット、1 分ごとの送信件数の安定性 |
| ログ分析 / 試験情報 | jmeter.log の WARN / ERROR の内容と影響、入力ファイル・件数の照合、判定基準、実行時のプロパティ |

- 出力先の既定は、結果フォルダの JMeter_Report_<RUN ID>.xlsx です（-o で変更。-Base64 を付けると Base64 文字列も出力します）。
- 判定の既定値: エラー率 ≦ 1%（-ErrorRateLimit）、90%tile ≦ 3,000 ms（-Percentile / -ResponseTimeLimit）、perf 構成の送信量は評価区間で目標 ±5%（TOLERANCE_PCT）。
- 各数値の算出方法・見方と、問題点（重大 / 警告 / 注意）の判定条件・推奨される対応は docs/JMeter_Report_Metrics_Guide.xlsx を参照してください。

## 12.変数と関数
<!-- summary: 生成される変数、よく使う関数、JSR223（Groovy）・抽出の書き方 -->

### 生成される変数
<!-- cols: 34,26,58 -->
| 変数 | 設定する要素 | 内容 |
|---|---|---|
| `${PROTOCOL}` `${HOST}` `${PORT}` | 共通変数 | 接続先 |
| `${SEQ}` | 連番 | 000001 から始まる連番（全スレッドで一意） |
| `${RANDOM_NO}` | 乱数 | 1 〜 99999 の乱数 |
| `${REQUEST_ID}` | 共通前処理 | リクエストごとの UUID |
| `${TIMESTAMP}` / `${EPOCH_MS}` | 共通前処理 | 現在時刻（ISO 8601 形式 / エポックミリ秒） |
| `${LAST_STATUS}` / `${LAST_ELAPSED_MS}` | 共通後処理 | 直前の API のステータスと応答時間 |
| `${EXCEL_ROW_NO}` | Excelデータ行取得 | 使用中の Excel の行番号 |
| CSV / Excel の列名 | CSVデータ読込 / Excelデータ行取得 | 1 行目の列名がそのまま変数名になる |

### よく使う関数
<!-- cols: 18,46,54 -->
| 関数 | 記入例 | 結果 |
|---|---|---|
| `__P` | `${__P(THREADS,1)}` | プロパティの値（未指定なら既定値） |
| `__UUID` | `${__UUID()}` | ランダムな UUID |
| `__time` | `${__time(yyyyMMddHHmmss,)}` | 現在時刻（書式指定） |
| `__Random` | `${__Random(1,100,)}` | 1 〜 100 の乱数 |
| `__RandomString` | `${__RandomString(8,abcdef0123456789,)}` | 指定した文字からなるランダムな文字列 |
| `__counter` | `${__counter(FALSE,)}` | 全スレッド共通の連番（TRUE にするとスレッドごと） |
| `__threadNum` | `${__threadNum}` | スレッド番号 |
| `__urlencode` | `${__urlencode(${KEYWORD})}` | URL エンコード |
| `__digest` | `${__digest(SHA-256,${USER_ID},,,)}` | ハッシュ値 |
| `__timeShift` | `${__timeShift(yyyy-MM-dd,,P1D,,)}` | 日付の計算（例: 翌日） |
| `__groovy` | `${__groovy(vars.get('SEQ').toInteger() * 2,)}` | Groovy の式の結果 |
| `__V` | `${__V(USER_${SEQ})}` | 変数名を組み立てて参照 |

### JSR223（Groovy）の書き方
```groovy
// 変数の取得・設定（値は文字列）
String userId = vars.get('USER_ID')
vars.put('USER_ID_UPPER', userId.toUpperCase())

// プロパティ（全スレッド共通）の取得・設定
String host = props.getProperty('HOST', 'localhost')
props.put('SHARED_TOKEN', vars.get('AUTH_TOKEN'))

// 直前の応答（後処理・リスナーで使用）
String code = prev.getResponseCode()
def json = new groovy.json.JsonSlurper().parseText(prev.getResponseDataAsString())
vars.put('ORDER_ID', String.valueOf(json.data.id))

// ログ出力（jmeter.log）
log.info('order id = ' + vars.get('ORDER_ID'))
```
- JSR223 のスクリプト内では `${変数名}` を使わず、`vars.get('変数名')` を使います（${} を使うとスクリプトのキャッシュが効かず、値によっては構文エラーになります）。
- 言語は groovy、「Cache compiled script if available」はオンにします（生成した JMX は設定済み）。
- vars はスレッドごと、props は全スレッド共通です。スレッドをまたいで値を共有する場合は props を使います。

### 正規表現抽出の書き方
<!-- cols: 40,78 -->
| 抽出したいもの | 正規表現の例 |
|---|---|
| JSON の "token":"abc" の abc | `"token"\s*:\s*"([^"]+)"` |
| 数値の項目 "id": 123 の 123 | `"id"\s*:\s*(\d+)` |
| HTML の hidden 項目の値 | `name="csrf" value="([^"]+)"` |
| 応答ヘッダの値（GUI で対象を Response Headers に変更） | `Location: (.+)` |
- ( ) で囲んだ部分が変数に入ります（テンプレート `$1$`）。見つからない場合は NOT_FOUND が入ります。
- 一致したものをすべて取得するには、GUI で「Match No.」を -1 にします。`変数名_1`、`変数名_2` … と、件数を表す `変数名_matchNr` が作られます。

### JSON 抽出（JSONPath）の書き方
<!-- cols: 40,78 -->
| 抽出したいもの | JSONPath |
|---|---|
| ルートの id | `$.id` |
| 入れ子の値 | `$.data.user.name` |
| 配列の先頭要素 | `$.items[0].id` |
| 条件に一致する要素 | `$.items[?(@.status == 'active')].id` |
| すべての id（Match No. を -1 にする） | `$..id` |

## 13.トラブル対応
<!-- summary: よくあるエラーと対処方法 -->
<!-- cols: 36,36,48 -->
| 症状 | 主な原因 | 対処 |
|---|---|---|
| `python3: command not found`（RHEL） | python3 が未導入 | `sudo dnf install -y python3` |
| `$'\r': command not found`（RHEL） | 改行コードが CRLF になっている | `sed -i 's/\r$//' jmeter_api_tool.sh` |
| このシステムではスクリプトの実行が無効になっている（Windows） | PowerShell の実行ポリシー | jmeter_api_tool.bat から実行する |
| 日本語が文字化けする（コンソール） | 端末の文字コード | RHEL は `export LANG=ja_JP.UTF-8` など UTF-8 の端末を使用 |
| JMeter が見つからない | JMETER_HOME が未設定 | 環境変数 JMETER_HOME を設定するか、--jmeter-home / -JMeterHome で指定 |
| CannotResolveClassException: jmeterTestPlan | JMeter が JMX のルート要素の定義を読み込めない | Windows の実行計画に表示される bin/saveservice.properties と JMETER_HOME を確認。独自の設定がある場合は saveservice_properties の参照先にも jmeterTestPlan の定義が必要 |
| Java が見つからない・バージョンが古い | Java が未導入、PATH が未設定 | Java 17 をインストールし、JAVA_HOME と PATH を設定 |
| `${USER_ID}` などがそのまま送信される | 変数を設定する要素が削除・無効、または変数名の誤り | 結果ツリーでリクエストを確認し、変数名と設定元の要素を見直す |
| CSV の値が `<EOF>` になる | CSV の最終行に達した（csv_recycle=false） | csv_recycle=true にするか、ループ回数を見直す |
| `File … must exist and be readable` | CSV ファイルが見つからない | CSV_FILE を JMX からの相対パス、または絶対パスで指定 |
| 応答の日本語が文字化けする | 応答に文字コードの指定がない | JMeter 5.6.3 は既定で UTF-8。異なる場合は `-Jsampleresult.default.encoding=文字コード` |
| Connection refused / Connect timed out | 接続先・ポートの誤り、ファイアウォール、プロキシ | URL を確認。プロキシ経由の場合は -H プロキシ -P ポート を追加（run は -- / -ExtraArgs で指定） |
| SSLHandshakeException | TLS のバージョン・証明書の問題 | jmeter.log で詳細を確認。クライアント証明書が必要な場合は system.properties で keystore を設定 |
| `java.lang.OutOfMemoryError` | ヒープ不足 | --heap / -Heap で増やす。CLI で実行し、結果ツリーを無効化 |
| `BindException: Address already in use` | クライアント側のポート枯渇 | KeepAlive を有効（既定）にする、スレッド数を減らす、OS のポート範囲を広げる |
| `Too many open files`（RHEL） | ファイルディスクリプタの上限 | `ulimit -n` で上限を引き上げる |
| HTML レポートが作成されない | JTL が空、出力先フォルダが空でない | jmeter.log を確認。`jmeter -g result.jtl -o 新しいフォルダ` で再作成 |
| Excel のデータが読み込まれない・「Excelデータ読込」が失敗してテストが止まる | ファイルパス・シート名の誤り、.xls 形式、データ行が無い、計算結果の無い数式 | jmeter.log の [Excel] の行を確認。.xlsx 形式で保存する（.xls は非対応）。Excel を使わない場合は「Excelデータ読込」「Excelデータ行取得」を無効化する |
| ヘッダに書いた Cookie が送信されない | クッキー管理（Cookie Manager）がクッキーを持っているとヘッダの Cookie を置き換える | クッキーは設定 cookies に記入するか、設定 cookie_manager を OFF にする |
| `引用符（"）が閉じられていません`（generate） | CSV のセルの " の対応が取れていない | エラーの行を確認し、値を "..." で囲み、値の中の " は "" と書く |
| `読み取れないセルがあります`（generate） | Excel のセルが計算結果の無い数式・エラー値 | Excel で開いて数式の結果を確認し、保存し直す |
| `JSON の構文エラーです（YAML 形式は未対応です）`（generate） | OpenAPI 定義が YAML、または JSON の書式誤り | YAML は JSON に変換してから指定する。JSON はエラーメッセージの行・列を確認して修正 |
| `Swagger 2.0 形式には対応していません`（generate） | Swagger 2.0（OpenAPI 2.0）の定義 | OpenAPI 3.0.x 形式に変換してから指定する |
| `curl コマンドとして読めません`（add-curl） | 先頭が curl ではない、またはコマンドの貼り付け誤り | curl で始まるコマンドを指定する（ブラウザの「Copy as cURL」の内容をそのまま保存したファイルを --curl-file / -CurlFile で指定すると確実） |
| `CSV の文字コード（Shift_JIS(CP932)）で表せない文字が含まれています`（add-curl） | Shift_JIS の CSV に、Shift_JIS に無い文字を追加しようとした | CSV を UTF-8 で保存し直してから実行する |
| `jmeter_api_tool で生成した JMX ではありません`（generate -u） | このツールで生成していない JMX、または「[必須] メイン処理」の名前を変更した | このツールで生成した JMX を指定する（新しく作る場合は -u / -UpdateJmx を付けない） |
| `merge でまとめた JMX のため、-u では更新できません`（generate -u） | merge で作った JMX を指定した | マージ前の JMX を generate -u で更新（または生成し直し）してから、merge をやり直す |
| JMeter で変更した値が更新で元に戻った（generate -u） | 基準ファイル（JMX名.jmx.base.json）が無かった、または [競合] の項目だった | 表示された [競合] / [変更] を確認し、退避した .bak から値を戻す。基準ファイルは JMX と同じフォルダに残しておく |

## 14.コマンド一覧
<!-- summary: ツールと JMeter のコマンドラインオプション -->

### ツールのコマンド
<!-- cols: 12,46,46,30 -->
| コマンド | RHEL 9.8（sh） | Windows 11（bat / ps1） | 説明 |
|---|---|---|---|
| init | `./jmeter_api_tool.sh init [-o フォルダ] [-f]` | `jmeter_api_tool.bat init [-OutDir フォルダ] [-Force]` | 入力テンプレートを作成（既定: input） |
| generate | `./jmeter_api_tool.sh generate -i ファイル [-s 設定CSV] [-o フォルダ] [-n ファイル名] [--split] [-f] [-c OpenAPI用設定] [--seed N] [-u JMX [--dry-run]]` | `jmeter_api_tool.bat generate -i ファイル [-s 設定CSV] [-OutDir フォルダ] [-JmxName ファイル名] [-Split] [-Force] [-c OpenAPI用設定] [-Seed N] [-UpdateJmx JMX [-DryRun]]` | JMX を生成（既定: output）。OpenAPI 用のオプションは「6.OpenAPI定義から生成」、-u（既存の JMX の差分更新）は「8.JMXの更新」参照 |
| add-curl | `./jmeter_api_tool.sh add-curl -i API一覧 (--curl-file ファイル / --curl "curl …" / -- curl …) [--name API名] [--dry-run]` | `jmeter_api_tool.bat add-curl -i API一覧 (-CurlFile ファイル / -Curl "curl …") [-ApiName API名] [-DryRun]` | curl コマンドを解析して API一覧に追加（1 コマンド = 1 行。複数のコマンドも可。「3.JMX生成」参照） |
| merge | `./jmeter_api_tool.sh merge -t JMX -m JMX [-m JMX …] [-o フォルダ] [-n ファイル名] [--per-api] [--dry-run]` | `jmeter_api_tool.bat merge -t JMX -MergeJmx JMX[,JMX …] [-OutDir フォルダ] [-JmxName ファイル名] [-PerApi] [-DryRun]` | Excel / CSV の JMX に、OpenAPI 定義などから生成した JMX を別のスレッドグループとして追加（「15.JMXのマージ」参照） |
| linux-cmd | `./jmeter_api_tool.sh linux-cmd -t JMX [-o フォルダ] [-f]` | `jmeter_api_tool.bat linux-cmd -t JMX [-OutDir フォルダ] [-Force]` | Linux サーバで実行するコマンドと説明を出力（「9.実行方法」参照） |
| manual | `./jmeter_api_tool.sh manual [-o フォルダ]` | `jmeter_api_tool.bat manual [-OutDir フォルダ]` | 本書（xlsx / md）を出力（既定: docs） |
| run | `./jmeter_api_tool.sh run -t JMX [-s 設定] [オプション]` | `jmeter_api_tool.bat run -t JMX [-SettingsFile 設定] [オプション]` | CLI モードで実行（既定: result） |
| check-data | `./jmeter_api_tool.sh check-data -t JMX [--calls N|auto] [--result-dir 結果] [-o 出力先]` | `jmeter_api_tool.bat check-data -t JMX [-Calls N|auto] [-ResultDir 結果] [-OutDir 出力先]` | 入力データ・入力ヘッダ CSV の全行チェックと送信量比率検定を行い、結果を Excel（.xlsx）に出力（「16.性能試験の構成（perf）」参照） |
| jmeter_report | —（Windows 11 で実行） | `jmeter_report.bat -i 結果フォルダ [-o 出力先.xlsx] [-Base64]` / `jmeter_report.bat -Guide` | 実行結果から Excel レポートを作成する別のスクリプト（「11.結果確認」参照） |
| help | `./jmeter_api_tool.sh help` | `jmeter_api_tool.bat help` | ヘルプを表示 |

### JMeter の主なオプション
<!-- cols: 24,94 -->
| オプション | 説明 |
|---|---|
| -n | CLI（非 GUI）モードで実行 |
| -t ファイル | 実行する JMX |
| -l ファイル | 結果（JTL）の出力先 |
| -j ファイル | ログ（jmeter.log）の出力先 |
| -e | テスト終了後に HTML レポートを作成 |
| -o フォルダ | HTML レポートの出力先（存在しないか空のフォルダ） |
| -f | 既存の結果ファイル・レポートフォルダを削除してから実行 |
| -g ファイル | 既存の JTL から HTML レポートだけを作成（-o と併用） |
| -J名前=値 | JMeter プロパティを設定（${__P(名前,既定値)} で参照） |
| -G名前=値 | 分散実行時に全サーバーへプロパティを設定 |
| -D名前=値 | Java のシステムプロパティを設定 |
| -q ファイル | 追加のプロパティファイルを読み込む |
| -H ホスト / -P ポート | プロキシサーバーのホスト / ポート |
| -R ホスト1,ホスト2 | 分散実行（指定したサーバーで実行） |
| -L レベル | ログレベル（例: -LDEBUG） |
| -v | バージョンを表示 |

## 15.JMXのマージ
<!-- summary: Excel / CSV から生成した JMX に、OpenAPI 定義から生成した JMX を別のスレッドグループとして追加する（merge） -->
merge コマンドは、Excel / CSV（api_definition.xlsx / .csv と設定）から生成した JMX（マージ先）に、OpenAPI 定義（openapi_config.csv）から生成した JMX を、別のスレッドグループとして追加した JMX を作ります。追加する JMX は複数指定でき（generate --split で API ごとに出力した JMX も可）、API（HTTP リクエスト）ごとにスレッドグループを作ることもできます。アクセストークン・接続先・共通ヘッダは、スレッドグループごとに分けて混ざらないようにします。

### マージ手順
ヘッダデータ・入力パターンを使う JMX は再生成します。次の例では API 一覧だけをコピーして、マージに使える standard 構成を作ります。
```bash
# RHEL 9.8
cp -n input/api_definition.csv input/basic.csv
./jmeter_api_tool.sh generate -i input/basic.csv -n basic.jmx                     # マージ先（output/basic.jmx）
./jmeter_api_tool.sh generate -i tests/fixtures/openapi_features.json -c input/openapi_config.csv -n OrdersApi.jmx   # 追加する JMX
./jmeter_api_tool.sh merge -t output/basic.jmx -m output/OrdersApi.jmx          # → output/basic_merged.jmx
./jmeter_api_tool.sh generate -i tests/fixtures/openapi_features.json -n OrdersApi.jmx --split -o output/split
./jmeter_api_tool.sh merge -t output/basic.jmx -m output/split/OrdersApi_API01.jmx -m output/split/OrdersApi_API02.jmx -n first_two.jmx
./jmeter_api_tool.sh merge -t output/basic.jmx -m 'output/split/OrdersApi_API*.jmx' -n all_split.jmx
./jmeter_api_tool.sh merge -t output/basic.jmx -m output/OrdersApi.jmx --per-api      # API ごとにスレッドグループを作成
```
```powershell
# Windows 11
if (-not (Test-Path input\basic.csv)) { Copy-Item input\api_definition.csv input\basic.csv }
.\jmeter_api_tool.bat generate -i input\basic.csv -n basic.jmx
.\jmeter_api_tool.bat generate -i tests\fixtures\openapi_features.json -c input\openapi_config.csv -n OrdersApi.jmx
.\jmeter_api_tool.bat merge -t output\basic.jmx -m output\OrdersApi.jmx
.\jmeter_api_tool.bat generate -i tests\fixtures\openapi_features.json -n OrdersApi.jmx -Split -o output\split
.\jmeter_api_tool.bat merge -t output\basic.jmx -m "output\split\OrdersApi_API01.jmx,output\split\OrdersApi_API02.jmx" -n first_two.jmx
.\jmeter_api_tool.bat merge -t output\basic.jmx -m "output\split\OrdersApi_API*.jmx" -n all_split.jmx
.\jmeter_api_tool.bat merge -t output\basic.jmx -m output\OrdersApi.jmx -PerApi
```

<!-- cols: 22,26,70 -->
| sh のオプション | PowerShell のオプション | 説明 |
|---|---|---|
| -t ファイル | -Jmx（-t） | マージ先の JMX（Excel / CSV から生成したもの）。必須 |
| -m ファイル | -MergeJmx（-m） | 追加する JMX（OpenAPI 定義から生成したものなど）。必須。sh は -m を繰り返し、PowerShell はカンマ区切りで複数指定できます。ワイルドカード（* ?）も使えます（sh は '…' で囲みます）。指定した順にスレッドグループを追加します |
| -o フォルダ | -OutDir（-o） | 出力先フォルダ（既定: マージ先と同じフォルダ） |
| -n ファイル名 | -JmxName（-n） | 出力する JMX のファイル名（既定: マージ先の名前_merged.jmx） |
| --per-api | -PerApi | 追加する JMX の API（HTTP リクエスト）ごとにスレッドグループを作成します |
| --dry-run | -DryRun | マージの内容を表示するだけで、ファイルは出力しません |

- マージ先・追加する JMX は書き換えません。出力する JMX と一緒に、Linux サーバでの実行コマンド（JMX名_linux_cmd.txt）も出力します。同じ名前の JMX がある場合は「JMX名.jmx.日時.bak」に退避します。
- マージの内容（追加したスレッドグループ、名前を変えたプロパティ、スレッドグループごとのアクセストークンのフォルダ）は、出力する前に表示します。

### マージ後の構成
```text
テストプラン
├─ [必須] 共通変数 (User Defined Variables)        ← 追加する JMX の接続先・共通変数も入る（名前が重なる場合は _2 / _3 …）
├─ [任意] HTTPリクエスト初期値 (HTTP Request Defaults)
├─ [任意] 事前処理 (setUp Thread Group)
├─ [任意] 事前処理 追加処理2 (setUp Thread Group)  ← 追加する JMX が別の Excel を読む場合だけ
├─ [必須] メイン処理 (Thread Group)                ← マージ先の API
│   ├─ [任意] 共通ヘッダ (HTTP Header Manager)     ← テストプラン直下から移動（Authorization: Bearer ${ACCESS_TOKEN}）
│   ├─ [任意] クッキー管理 (HTTP Cookie Manager)   ← テストプラン直下から移動
│   ├─ [任意] アクセストークン読込 (JSR223 PreProcessor)  ← ACCESS_TOKEN_DIR / ACCESS_TOKEN_FILE
│   └─ API01_… / API02_…
├─ [任意] 追加処理2 OrdersApi 1.0.0（OpenAPI 3.0.3） (Thread Group)  ← 追加する JMX の API
│   ├─ [任意] HTTPリクエスト初期値 / 共通ヘッダ / クッキー管理  ← 追加する JMX のテストプラン直下の要素
│   ├─ [任意] アクセストークン読込 (JSR223 PreProcessor)  ← ACCESS_TOKEN_DIR_2 / ACCESS_TOKEN_FILE_2（TOKEN_DIR）
│   └─ API01_GET /orders [listOrders] / …
├─ [任意] 追加処理3 …                               ← 2 つ目の追加する JMX（--per-api は 追加処理2-1、2-2 … を API ごと）
├─ [任意] 事後処理 (tearDown Thread Group)
└─ [任意] 結果ツリー・JTL出力・結果ログ出力 など   ← すべてのスレッドグループの結果を出力
```

### マージのルール
<!-- cols: 26,92 -->
| 要素 | マージのしかた |
|---|---|
| スレッドグループ | 追加する JMX のスレッドグループを「[任意] 追加処理N テストプラン名 (Thread Group)」として、マージ先のスレッドグループの後ろに追加します（N は 2 から順番。--per-api / -PerApi は「追加処理N-1」「N-2」… を API ごと）。スレッドグループは同時に実行されます（順番に実行する場合は、JMeter でテストプランの「Run Thread Groups consecutively」をオンにします） |
| 共通ヘッダ・クッキー管理 | マージ先のテストプラン直下の共通ヘッダ（Authorization など）・クッキー管理・認証管理は、マージ先のスレッドグループの配下に移します。追加する JMX のテストプラン直下の HTTPリクエスト初期値・共通ヘッダ・クッキー管理は、追加するスレッドグループの配下に置きます（--per-api は各スレッドグループに複製）。どちらも、ほかのスレッドグループの API には付きません |
| アクセストークン | アクセストークン読込はスレッドグループごとにあり、それぞれのフォルダ・ファイルからトークンを読み込みます。読み込んだトークンはファイル（フォルダ + ファイル名）ごとに共有するため、別のフォルダのトークンと混ざりません（ファイルが無い・空・読み込みに失敗した場合も、同じファイルから前回読み込んだトークンだけを使います）。同じフォルダを使うスレッドグループ（--per-api の各スレッドグループなど）は、同じトークンを使います |
| 接続先・共通変数・プロパティ | ${__P(名前,既定値)} のプロパティと共通変数は、マージ先と名前が同じで既定値が違う場合だけ、名前に _2 / _3 … を付けて分けます（PROTOCOL / HOST / PORT、ACCESS_TOKEN_DIR / ACCESS_TOKEN_FILE、EXCEL_FILE / EXCEL_SHEET、CONNECT_TIMEOUT / RESPONSE_TIMEOUT は組で同じ番号）。既定値が同じものは共用するため、-JTHREADS・-JHOST などで一緒に変更できます。名前を変えたプロパティはマージ時に表示し、JMX名_linux_cmd.txt にも載せます |
| Excel データ | 追加する JMX がマージ先と同じ Excel ファイル・シートを使う場合は、マージ先で読み込んだデータを使います。違う場合は、データ番号（2 など）を付けた「Excelデータ読込」を「[任意] 事前処理 追加処理N」で実行し、追加処理N の「Excelデータ行取得」がその番号のデータ（props EXCEL_DATA_2 など）を使います |
| テスト全体の要素 | テスト開始処理・テスト終了処理・リスナー（結果ツリー・JTL 出力・結果ログなど）は、マージ先のものを使います（追加する JMX のものは追加しません）。リスナーはすべてのスレッドグループの結果を出力します |
| 以前の版の JMX | v1.1.0 で生成した JMX のアクセストークン読込・Excel データ読込・Excelデータ行取得・テスト終了処理のスクリプトは、複数のスレッドグループで混ざらない現在の版に置き換えます（JMeter で変更したスクリプトはそのまま残します） |

- 追加する JMX のフォルダが出力先と違う場合は警告を表示します。相対パスで書いたファイル（CSV / Excel のデータ・アクセストークンのフォルダ）は、出力した JMX のフォルダが基準になるため、ファイルの場所を確認してください。
- マージした JMX は generate -u（-UpdateJmx）で更新できません（共通変数・移した共通ヘッダが元に戻るため）。API 定義を変更した場合は、マージ前の JMX を generate -u で更新（または生成し直し）してから、merge をやり直してください。
- 追加処理のスレッドグループは、JMeter で削除してもほかのスレッドグループに影響しません（共通変数に残った接続先は使われないだけです）。

## 16.性能試験の構成（perf）
<!-- summary: API ごとのスレッドグループ・送信量（件/時）の制御・負荷パターン P0～P3・API 別の集計 CSV を持つ、性能・キャパシティ試験用の JMX を生成する（設定 jmx_structure = perf / perf_manual） -->
設定 jmx_structure を perf にすると、Excel / CSV / OpenAPI 定義の API 一覧から、性能・キャパシティ試験用の JMX を生成します（既定の standard は従来どおりの構成です）。API ごとにスレッドグループを分け、定スループットタイマーで API 別の送信量（件/時）を制御し、負荷パターン（P0 疎通確認・P1 ピーク負荷・P2 ロングラン・P3 段階増加）や負荷倍率・Ramp-Up・定常時間を、JMX を修正せずにプロパティ（-q / -J）で切り替えます。JMX と一緒に、プロパティファイル（props/）と実行スクリプト（run/）も出力します。使う部品は JMeter 標準のものだけです（プラグイン不要）。jmx_structure を perf_manual にすると、定常稼働への移行を人が判断する流れになります（下記「定常稼働への移行を人が判断する構成（perf_manual）」）。入力の書き方・生成される JMX のしくみ・プロパティ・結果の読み方の詳細は、docs/JMeter_Perf_Usage_Guide.xlsx / .md を参照してください。

### 生成手順
```bash
# RHEL 9.8（「設定」シート・設定 CSV の jmx_structure を perf にしてから生成）
./jmeter_api_tool.sh generate -i input/api_definition.xlsx
./jmeter_api_tool.sh generate -i openapi.json -s perf_settings.csv -c input/openapi_config.csv   # OpenAPI 定義から
cd output
./run/run_api_test.sh p0 --plan   # 実行計画（所要時間・負荷・接続先）の表示だけ（JMeter は起動しません）
./run/run_api_test.sh p0 --debug  # デバッグモード（リクエストごとの URL・ステータス・レスポンス・ボディ・ヘッダを書き出す。下記）
./run/run_api_test.sh p0          # P0 疎通確認（10%・約 5 分）。実行計画を表示 → y を入力すると開始
./run/run_api_test.sh p1          # P1 ピーク負荷（100%・約 70 分）
./run/run_api_test.sh p1 -JSEND_ONLY=M   # 送信対象の絞り込み（計測 API だけを送信・集計する。下記）
nohup ./run/run_api_test.sh p2 --yes > console.log 2>&1 &   # 確認を省略し、端末を閉じても続ける
```
```powershell
# Windows 11（PowerShell のウインドウでは、「,」「.」を含むオプションを " で囲みます）
.\jmeter_api_tool.bat generate -i input\api_definition.xlsx
cd output
run\run_api_test.bat p0
run\run_api_test.bat p0 --debug
run\run_api_test.bat p3 "-JLOAD_FACTORS=1.0,1.25,1.5,1.75"
run\run_api_test.bat p1 "-JSEND_ONLY=M"
```

- 生成するファイル: JMX、JMX名_linux_cmd.txt（Linux サーバでの実行手順）、JMX名_windows_cmd.txt（Windows Server での実行手順）、props/JMX名_env.properties（接続先・送信量・JTL の形式など）、props/JMX名_p0_smoke.properties ～ _p3_step.properties（負荷パターン）、run/run_JMX名.sh / .bat / .ps1（実行スクリプト）、warmup/（実行スクリプトの前に実行するウォームアップのスクリプトと対象の一覧。「9.実行方法」参照）。API一覧の「データファイル」のファイルが無い場合は、テストデータ（リクエストボディに変数指定が無く、変換できる値がある場合はその値の初期データ 1 行、無い場合はひな形）も作成します（下記「リクエストボディの値とデータファイル」「データファイル（テストデータ）のひな形と形式の確認」）。
- props/ と run/ のファイルは、既にある場合は上書きしません（接続先などを書き換えて使うため。作り直す場合は -f / -Force）。run/ の実行スクリプトが前の版で生成したもの（または編集したもの）の場合は、その旨を表示します。props/ を残して実行スクリプトだけ作り直す場合は、run/ のファイルを削除してから generate し直してください。
- 実行スクリプトの流れ: (1) 実行計画（負荷パターン・負荷倍率・所要時間・送信対象（送信する API と送信しない API。集計グループ・負荷区分ごと）・段階ごとの目標送信量・API 別の送信量とスレッド数・スレッド数の決め方・接続先・ウォームアップ）を表示 → (2) 「y」を入力すると開始（それ以外は中止。終了コード 2）→ (2b) ウォームアップ（設定した場合だけ。下記「開始前のウォームアップ」。RESULT: OK の場合だけ次へ）→ (3) JMeter を実行（実行中は、summary の行に続けて [監視] の行に API 別の Active スレッド数・送信量と、全スレッドの起動・定常状態への移行を表示。下記「実行中のコンソール表示」）→ (4) 実行結果（実際の所要時間・区間ごとの目標と実績の送信量・件数・エラー・評価区間の判定）を表示 → (5) 結果フォルダを zip（results/<RUN_ID>.zip）にまとめ、パスを表示。表示した内容は results/<RUN_ID>/run_summary_<RUN_ID>.txt にも残します。
- スレッド数の決め方（開始前の確認の「API別 スレッド数」）: API ごとに、自動（リトルの法則で算出）/ 手動（APIxx_THREADS・M00_THREADS で指定）/ 起動しない（送信量 0・無効。SEND_ONLY を指定した場合は、送信対象外も）と、開始時に起動するスレッド数を表示します。自動の API は「送信量[件/s] × 最大負荷倍率 × 設計応答時間[秒] × 安全係数 = L → 切り上げ（THREAD_MIN 未満は THREAD_MIN）」の式に実際の値を入れて表示し（リトルの法則: 同時に処理中の件数 L = 到着率 λ × 1 件の処理時間 W）、使った設定値（LOAD_FACTORS・BG_SCALE_MODE・DESIGN_RT_SEC_M / _B・THREAD_SAFETY・THREAD_MIN）とその指定元（env・p0～p3 = props/ のファイル、-q = 追加のファイル、-J = 実行時の指定、JMX = JMX の既定値）も表示します。手動の API は、指定した値と指定元に加えて、参考に自動の場合の値と、その数で目標の送信量を送れる応答時間の上限（スレッド数 ÷ 到着率）を表示します。
- 実行スクリプトのオプション（JMeter には渡しません）: --plan = 実行計画の表示だけ（JMeter は起動しません）/ --yes（-y。環境変数 PERF_YES=1 でも可）= 開始前の確認を省略（nohup・スケジューラから実行する場合）/ --no-zip（PERF_NO_ZIP=1）= zip を作らない / --debug（PERF_DEBUG=1）= デバッグモード（リクエストごとの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダをテキストに書き出す。下記「デバッグモード（リクエストごとの確認）」。付けない場合は本番モードで書き出しません）/ --no-warmup（PERF_NO_WARMUP=1）= 開始前のウォームアップを実行しない（下記「開始前のウォームアップ」を設定している場合に使います）/ --steady-summary-only（PERF_STEADY_SUMMARY_ONLY=1 / -JSTEADY_SUMMARY_ONLY=true）= 定常移行後の監視表示を JMeter CLI 標準の summary 行のみにして画面描画負荷を抑える（既定は summary の後に [監視] の拡張表示を行います。perf_manual でも立ち上げ中は通常通り [監視] を表示します）/ --no-steady-console（perf_manual のみ、PERF_NO_STEADY_CONSOLE=1）= 定常稼働指示待ちになったときの steady 用別コンソール自動起動を無効にする。それ以外の引数（-J名前=値 など）は JMeter にそのまま渡し、実行計画の計算にも反映します。入力値に誤りがある場合（数値でない・範囲外など）は、JMeter を起動せずにエラーで終了します。
- 終了後の Excel レポート（Windows の run\run_JMX名.bat）: props/JMX名_env.properties の AUTO_REPORT=true（既定）の場合、試験の終了後（結果フォルダの zip を作った後）に jmeter_report.bat -i results\<RUN_ID> を続けて実行して Excel レポート（JMeter_Report_<RUN_ID>.xlsx）を結果フォルダに作成し、そのフォルダをエクスプローラーで開きます（AUTO_REPORT=false = 作成しない。-JAUTO_REPORT=false でも可。レポートの作成に失敗しても、実行スクリプトの終了コードは試験の結果のままです）。jmeter_report.bat の場所は AUTO_REPORT_TOOL で指定でき、未指定の場合は JMX のフォルダから上のフォルダへ順に探します。作成するかは、実行計画の「終了後のレポート」の行で確認できます（Linux の run/run_JMX名.sh は作成しません）。
- 安定稼働・進捗表示の仕組み: (a) `HEAP` 未指定時は搭載メモリ・空きメモリに応じて JVM ヒープを自動調整します（十分な空きがあれば 4GB、低メモリ環境では安全に縮小）。(b) Windows コンソール実行中は画面クリックによる描画停止（フリーズ）を防ぐため簡易編集モード（QuickEdit）を一時無効化し、終了時に復元します。(c) 実行中は `[進捗]` 行（間隔は環境変数 `PERF_PROGRESS_SEC` で変更可）で起動中・実行中・終了処理 1/4～4/4（スレッド停止待ち → 集計 CSV 出力 → HTML レポート作成 → JMeter 終了待ち）を表示し、終了時に `OutOfMemoryError` や HTML レポート生成エラーを検知します。全処理が正常終了すると「`[完了] すべての処理が正常に終了しました（終了コード 0）。このコンソールは閉じて大丈夫です。`」を表示します。(d) 送信間隔の長い低頻度 API でも終了予定時刻に速やかに停止するよう、C01 が終了時刻到達時に待機スレッドを起床させます。
- 開始前のウォームアップ: 「設定」シート（設定 CSV）の warmup_target_file（ウォームアップの対象ファイル = 対象の一覧。例: warmup/JMX名_targets.txt）・warmup_request_file（ウォームアップのリクエストファイル = HTTP チェックで送るリクエストの一覧。例: warmup/requests.txt）のどちらかを記入して generate すると、props/JMX名_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE に書き、実行スクリプトは開始の確認（y）の後、JMeter を起動する前に warmup/ のスクリプト（Linux は warmup.sh、Windows と Git Bash は warmup.ps1）を実行して、RESULT: OK（終了コード 0）の場合だけ性能試験を開始します。失敗した場合（RESULT: NG・ファイルの書式の誤りなど）は JMeter を起動せずに、終了コード 1 で終わります（結果フォルダは作りません）。両方とも空欄の場合は実行しません（env.properties には # 付きの記入例を出力します。# を外すと実行します）。記入していても、実行時に --no-warmup を付けると実行しません。実行計画の「ウォームアップ」の行に、実行するか・使うファイル（記入していない方は、ウォームアップのスクリプトの既定（warmup/targets.txt・warmup/requests.txt があれば読む））を表示し、ファイルが無い場合は JMeter を起動する前にエラーで止めます。パスは JMX のフォルダからの相対パスまたは絶対パスで、generate は記入したファイルが無い場合に警告します（warmup/JMX名_targets.txt は generate が作成します。requests.txt は作成しません）。--plan と、perf_manual の steady / status / stop では実行しません。実行結果と run_summary_<RUN_ID>.txt にも、ウォームアップの結果（所要時間）を残します。
- 送信する API は、-JSEND_ONLY=条件（集計グループ / M = 計測 / B = 背景 / 集計グループ:負荷区分）で選べます（送信量を 0 にする必要はありません。下記「送信対象の絞り込み（SEND_ONLY）」）。指定しない場合は、すべての API を送信します。
- Windows は run\run_JMX名.bat から実行します（.bat は、同じフォルダの run_JMX名.ps1 を実行ポリシーに関係なく起動するファイルです）。PowerShell のウインドウでは、「,」や「.」を含むオプションを "-JLOAD_FACTORS=1.0,1.25,1.5" のように " で囲んでください（囲まないと PowerShell が値を分割します。コマンドプロンプトでは囲まなくても動きます）。
- props/JMX名_env.properties には実行時の環境変数設定（`JMETER_HOME`・`JAVA_HOME`・`ENV_PATH`・`HEAP`。設定ファイルが空欄の場合は `#` コメントで出力）も含まれ、`run/run_JMX名.*` の起動時に読み込んで適用します（`JAVA_HOME` が未設定の場合は既存環境の `JAVA_HOME` を利用します）。開始前のウォームアップのファイル（`WARMUP_TARGET_FILE`・`WARMUP_REQUEST_FILE`）も、同じく起動時に読み込みます。
- run_JMX名.sh は、Linux のほか Windows の Git Bash でも動きます（JMETER_HOME に /c/apache-jmeter-5.6.3 のように Windows の JMeter のフォルダを指定。zip は zip / python / PowerShell / jar のうち使えるもので作ります）。
- --split（-Split）を指定すると、API ごとに perf 構成の JMX（と props/・run/ のファイル）を出力します。

### 記入例（STb4 全体パフォキャパ検証）
input/stb4/ に、計測対象 API 2 件（イントラAPIコンテナ）と背景負荷 API 8 件（イントラAPIコンテナ 4 件・SalesforceAPIコンテナ 4 件）を、ピーク時 100% の送信量（件/時）・集計グループ（IN / SF）・API ごとのテストデータ（CSV）付きで記入した例があります（接続先・API のパス・テストデータは仮の値のため、実際の値に置き換えてください）。output/stb4/ は、この記入例から生成した JMX・props/・run/ と、テストデータのひな形（data/*.csv）です（ひな形は、データファイルが無い場合に generate が作成したもの）。可変ヘッダ User-ID の値は連番で作る例です（背景負荷 API はヘッダデータシートの連番 U00001～U00100 の data/APIxx_headers.csv、計測対象 API は入力パターンのヘッダデータファイルの連番 U10001～U11000（M01）・U20001～U21000（M02）の data/M0x_…_headers.csv。「API ごとの可変ヘッダと入力パターン」参照）。
```bash
./jmeter_api_tool.sh generate -i input/stb4/api_definition_stb4.csv -o output/stb4   # 設定は input/stb4/api_definition_stb4_settings.csv
cd output/stb4
./run/run_STb4_FullPerfCapa.sh p0
```

### API一覧の列（perf 構成で使う列）
<!-- cols: 18,14,86 -->
| 列名 | 記入例 | 説明 |
|---|---|---|
| 負荷区分 | 計測 / 背景 | 計測 = 応答時間を評価する API（計測対象）、背景 = 計測と同時に流してピーク時の混み具合を作る API。空欄 = 計測。背景の負荷倍率はプロパティ BG_SCALE_MODE で計測と同じ（follow）か 1 段目で固定（fixed）かを選べます。HTTP リクエストの名前（JTL・レポートのラベル）は「番号_集計グループ_区分_API名」（例: API01_IN_計測_販売条件チェック）、スレッドグループの名前は「TG_番号_区分_API名[集計グループ]」になります |
| 送信量(件/時) | 220000 | 100% 時の送信量（1 時間あたりの件数。220000 = 61.11 件/秒）。小数も可。0 = 送信しない。空欄 = 設定 perf_rate_per_hour（既定 3600 = 1 件/秒）。実行時は -JAPIxx_RATE_PH で API ごとに変更できます。送信量を変えずに、送信する API を集計グループ・負荷区分で選ぶ場合は、実行時の SEND_ONLY を使います（下記「送信対象の絞り込み（SEND_ONLY）」） |
| 集計グループ | IN / SF | 集計のまとまり（例: 送信先の処理コンテナ）。英数字・_・- の 32 文字以内。スレッドグループ名・JTL の CONTAINER 列・集計 CSV の小計（グループ別）・区間別レポートの作成コマンド・送信対象の絞り込み（SEND_ONLY）に使います。空欄 = なし |
| データファイル | data/M01.tsv | この API のスレッドグループだけで読み込むテストデータ（1 行目 = 変数名。拡張子 .tsv はタブ区切り・引用符なし（JSON の本文をそのまま 1 行で書けます）、それ以外はカンマ区切り）。1 反復で 1 行を読み、最終行の次は先頭に戻ります（全スレッドで共有）。リクエストボディなどで ${変数名} として参照します（例: リクエストボディに ${M01_BODY}）。リクエストボディに ${変数名} がある場合はその変数名を列名に使い、固定値を保持します。変数指定が無い場合は記入した値を、ボディ形式に従って項目ごとの変数（APIxx_項目名。配列の要素などは _1・_2… の連番）にしてデータファイルから読みます（下記）。実行時は -JAPIxx_DATA_FILE で変更できます。ファイルが無い場合は生成時に作成し（変数指定の無いボディから値を取り出せる場合はその値の 1 行、それ以外はひな形）、ある場合は内容を変えずに形式を確認します（下記） |

- standard 構成では、これらの列は使いません（記入しても JMX は変わりません）。
- そのほかの列（URL・メソッド・ヘッダ・ボディ・抽出・検証・前後処理スクリプト）は standard 構成と同じように使えます。待機時間（Constant Timer）は送信量の制御を妨げるため、無効の状態で生成します。

### リクエストボディの値とデータファイル
リクエストボディに ${変数名} が 1 つでもある場合は、その変数名をデータファイルの 1 行目の項目名に使います。同じ変数は 1 列にまとめ、固定値は JMX にそのまま残します。例: `{"id":"${ITEM_ID}","qty":2}` → ヘッダは ITEM_ID、qty は 2 のままです。日本語・ドット・ハイフンを含む変数名もそのまま使用します。共通変数・連番・抽出値など、ほかで値を設定する変数は従来どおり列に追加しません。JMeter の関数（${__UUID()} など）は変数指定に数えません。

データファイルを指定した API は、リクエストボディに ${変数名} の指定が無い場合は、記入した値を、ボディ形式に従って項目ごとの変数にし、JMX のリクエストボディ（HTTP リクエストの本文・引数）からは ${変数名} で参照します。データファイルが無い場合は、1 行目 = 変数名、2 行目 = リクエストボディに記入した値（初期データ 1 行）のデータファイルを作成するため、生成した JMX は記入したとおりのリクエストを送ります。3 行目以降に 1 リクエスト分ずつデータを追加すると、1 反復ごとに次の行の値を送ります。

<!-- cols: 16,102 -->
| ボディ形式 | 変数にする項目（変数名 = APIxx_項目名） |
|---|---|
| json | 文字列・数値・true / false / null の値。項目名はキーを _ でつないだもの（例: `{"user":{"id":"u001"}}` → APIxx_user_id）。配列の要素には 1 からの連番を付けます（例: items の 1 つ目の code → APIxx_items_1_code、tags の 2 つ目 → APIxx_tags_2）。文字列の値は引用符の中を変数にし（`"${APIxx_user_id}"`）、データファイルにはエスケープ（\" など）を含めて記入したとおりに書きます。数値・true / false / null は引用符なしで参照するため、データファイルにも JSON の値の書き方（2、true、null など）で書きます |
| xml | 子要素の無い要素の値（前後の空白・改行は除く）と属性の値。項目名はルート要素の下からの要素名（名前空間の接頭辞は除く）を _ でつないだもの、属性は「要素名_属性名」（ルート要素の属性は属性名）。同じ名前の要素が続く場合は 1 からの連番を付けます（例: `<items><item>…</item><item>…</item></items>` → APIxx_items_item_1・APIxx_items_item_2）。xmlns・xml:・xsi: の属性と、CDATA・コメントを含む要素は変数にしません |
| form / multipart | 「名前=値」の値。項目名は名前（同じ名前が複数ある場合は 1 からの連番）。%XX で書いた値は、データファイルにもそのまま書きます |
| raw | 本文全体（前後の空白・改行は除く）を 1 項目（APIxx_BODY）にします |

記入例（API01、ボディ形式 json、データファイル data/M01.tsv）:
```text
{"user": {"id": "u001"}, "qty": 2, "items": [{"code": "A1"}, {"code": "B2"}]}
```
JMX のリクエストボディ:
```text
{"user": {"id": "${API01_user_id}"}, "qty": ${API01_qty}, "items": [{"code": "${API01_items_1_code}"}, {"code": "${API01_items_2_code}"}]}
```
作成されるデータファイル（タブ区切り）:
```text
API01_user_id	API01_qty	API01_items_1_code	API01_items_2_code
u001	2	A1	B2
```

- 変数名の先頭の APIxx は API の番号です（連続実行モードの TG_M00 で複数の API のデータを読んでも重なりません）。項目名の - . 空白などの記号は _ に置き換え、ほかの変数（共通変数など）やデータファイルのほかの列と重なる場合は _2・_3… を付けます。
- 変数指定の無いボディでも、JMeter の関数を含む値は自動変換せず、記入したまま送ります。
- データファイルが既にある場合は内容を変えず、1 行目にある変数の項目だけを参照します。1 行目に無い変数の項目は記入した値のまま送り、警告します（列を追加するか、ファイルを削除して generate し直すと、リクエストボディの値で作成します）。
- タブ区切りの .tsv にはタブ・改行を含む値を書けないため、その項目は記入した値のまま送り、警告します（.csv にすると書けます）。変数指定が無く JSON / XML として解析できないリクエストボディ（JSON の書き方の誤り・開始タグと終了タグの対応の誤りなど）も、記入したまま送り、警告します。
- データファイルの場所をこの環境で決められない場合（パスに ${…} を含むなど）や作成できない場合は、1 行目に書く変数名を表示します。

### データファイル（テストデータ）のひな形と形式の確認
generate のたびに、API一覧の「データファイル」に記入したファイル（相対パスは JMX のフォルダ基準）を確認します。
- ファイルが無い場合: テストデータを作成します。1 行目（変数名）は、その API の URL・クエリパラメータ・ヘッダ・リクエストボディ・応答検証文字列・カスタムエラー文字列で参照している ${変数名} です（共通変数・接続先・アクセストークン・連番・乱数・CSV データの列・抽出した値・前処理 / 後処理スクリプトで vars.put する変数・perf 構成のパラメータは除きます。無い場合は APIxx_DATA）。2 行目以降は仮のデータ 5 行で、リクエストボディ全体を 1 つの変数にした JSON の API（例: ${M01_BODY}）は {"_sample":"M01-000001","_note":"REPLACE_WITH_REAL_REQUEST_JSON"}、それ以外は M01-000001 のような値です（変数名の末尾の _BODY は除きます）。実際のテストデータに書き換えてから実行してください。リクエストボディに変数指定が無く、変換できる値がある API は、その項目の変数も 1 行目に加え、2 行目以降の仮のデータ 5 行の代わりに、記入した値の初期データ 1 行を書きます（上記「リクエストボディの値とデータファイル」。ほかの変数は M01-000001 のような仮の値）。
- ファイルがある場合: 内容は変更せず（-f / -Force でも上書きしません）、JMeter（CSV Data Set）が正しく読めるかを確認して、誤りがあれば警告します。誤りが無い場合は、変数名とデータの行数を表示します。リクエストボディの項目の変数が 1 行目に無い場合は、その項目を記入した値のまま送り、警告します。

<!-- cols: 22,96 -->
| 確認する内容 | 警告になる例 |
|---|---|
| 文字コード | UTF-8 として読めない（Shift_JIS・UTF-16 で保存したファイル、Excel のブック）。BOM 付きの UTF-8 は JMeter 5.6.3 が読めるため警告しません |
| 1 行目（変数名） | 空のファイル・空の行、空の変数名（区切り文字が余分）、変数名の重複、空白・カンマなど ${変数名} で参照できない文字（区切り文字の誤り。例: .tsv なのにカンマ区切り）、引用符（"）の誤り |
| 2 行目以降（データ） | データ行が無い、空行（JMeter は空行も 1 回分のデータとして読みます）、列の数が 1 行目と違う行、カンマ区切りのファイルの引用符の誤り（" や , を含む値を "…" で囲んでいない・閉じていないなど） |

- 区切りは拡張子で決まります（.tsv = タブ区切り・引用符の解釈なし、それ以外 = カンマ区切り・引用符の解釈あり）。JSON の本文は、引用符を解釈しない .tsv にするとそのまま 1 行で書けます。
- 同じファイルを複数の API で指定した場合は、最初の API が参照する変数名と、各 API のボディで指定した変数名、変数指定の無いボディの項目の変数名を重複なくまとめて作成します。パスに ${…} を含む場合は作成・確認しません。パスの区切りに \ を使うと Linux の JMeter では読めないため、警告します（/ で区切ってください）。

### 生成される JMX の構成
```text
テストプラン（tearDown_on_shutdown = true）
├─ [必須] 共通変数 (User Defined Variables)      ← 接続先・共通変数 + PATTERN・LOAD_FACTORS などの性能試験のパラメータ
│                                                   APIxx_RATE_PH（送信量）・APIxx_THREADS（スレッド数）。値はすべて ${__P(名前,既定値)}
├─ [任意] HTTPリクエスト初期値 / 共通ヘッダ / クッキー管理   ← standard と同じ（HTTP の実装は HttpClient4）
├─ 任意_トレース用ヘッダ（既定は無効）
├─ 共通_応答コード検証（2xx以外はエラー）
├─ 任意_業務結果コード検証（要仕様確認・既定は無効）   ← JSON Assertion
├─ 共通_集計タグ付与（API_ID/CONTAINER/STAGE等）     ← JSR223 PostProcessor（JTL の追加列）
├─ 共通_API別・ステージ別集計（tearDownでCSV出力）    ← JSR223 Listener
├─ 任意_デバッグログ（-JDEBUG_LOG指定時のみ・1リクエスト1行）  ← JSR223 Listener。デバッグモード（--debug）の場合だけ書き出す
├─ [任意] 事前処理 (setUp Thread Group)              ← standard と同じ（テスト開始処理・Excelデータ読込）
├─ S00_準備（負荷パターン計算・入力検証）            ← setUp。S01 で負荷パターン・スレッド数・総実行時間を計算
├─ C00_負荷倍率コントローラ（サンプル記録なし）      ← 1 秒ごとに負荷倍率を更新（段階増加）
│   └─ C01_更新周期の待機 ← C01_負荷倍率・ステージ更新 ／ C02_実行中の状況表示（コンソールの [監視] の行。下記）
├─ TG_API01_計測_ログイン[IN]                        ← API ごとのスレッドグループ（スレッド数・Ramp-Up・持続時間は S01 が計算）
│   ├─ 連番・乱数・CSVデータ読込・Excelデータ行取得  ← standard のメイン処理と同じ共通の要素（スレッドグループごと）
│   ├─ API01_テストデータ（データファイルを指定した場合）
│   ├─ [任意] アクセストークン読込（設定 access_token_dir を指定した場合）
│   ├─ [任意] 共通前処理 / 共通後処理
│   └─ API01_IN_計測_ログイン（HTTP リクエスト。名前 = 番号_集計グループ_区分_API名）
│       ├─ API01 のヘッダ・抽出・検証・前後処理（standard と同じ）
│       └─ API01_送信量制御（定スループットタイマー）  ← this thread only。目標 = 送信量 ÷ 60 × 負荷倍率 ÷ スレッド数
├─ TG_API02_背景_… / …
├─ TG_M00_計測_連続実行モード（MEAS_MODE=chain時のみ起動）  ← 計測 API が 2 件以上の場合。通常は 0 スレッド
├─ [任意] 事後処理 (tearDown Thread Group)           ← standard と同じ
├─ Z00_後処理（集計CSV出力）                         ← tearDown。Z01 で API 別・グループ別の集計 CSV と判定
└─ [任意] 結果ツリー などのリスナー（無効）・エラー詳細出力 XML・任意_リアルタイム監視（InfluxDB・既定は無効）
```

### 送信量と負荷パターンのしくみ
- スレッド数 = 送信量[件/s] × 最大の負荷倍率 × 設計応答時間（DESIGN_RT_SEC_M / _B、既定 3 秒）× 安全係数（THREAD_SAFETY、既定 1.2）。最低 THREAD_MIN（既定 2）。S00 が実行時に計算し、実行計画（perf_plan_<RUN_ID>.txt）に出力します。APIxx_THREADS で直接指定もできます。実行スクリプトは、開始前の確認で API ごとのスレッド数と決め方（自動の場合は、計算式に使った設定値とその指定元を入れたもの）を表示します。
- 各スレッドは「1 スレッドあたりの目標件数」の一定のペースで送ります（定スループットタイマー・計算基準 = このスレッドのみ）。スレッドを Ramp-Up 期間に順に起動するため、送信量は 0 件/s から目標まで直線的に増えます。
- 段階増加（P3）の段階間は、スレッド数を変えずに負荷倍率を 1 秒ごとに直線的に引き上げます（C00）。
- 区間（PHASE）: RAMP（0 から増加中）→ SETTLE（定常の先頭の安定待ち。SETTLE_SEC）→ EVAL（評価区間）→ TRANS（段階間の増加中）→ … → END（終了時刻の後に完了したサンプル）。
- テスト終了後（停止操作時を含む）に Z00 が、評価区間（EVAL）の API 別の送信量が目標の ±TOLERANCE_PCT%（既定 5%）以内かを判定し、集計 CSV と jmeter.log に出力します。目標件数が 20 件未満の区間は「参考」になります。
- 入力値（PATTERN・LOAD_FACTORS・HOLD_SEC など）に誤りがあると、S00 が API を 1 件も送らずにテストを停止し、jmeter.log に「PERF [入力エラー]」を出力します。

### 実行時に変更できるプロパティ
<!-- cols: 26,22,70 -->
| プロパティ | 既定値 | 説明 |
|---|---|---|
| PATTERN | P1 | 負荷パターン（P0 = 疎通確認 10%・約 5 分 / P1 = ピーク負荷 100%・約 70 分 / P2 = ロングラン 100%・約 190 分 / P3 = 段階増加 100%→125%→150%・約 110 分）。下の項目を省略したときの既定値が決まります |
| LOAD_FACTORS | （PATTERN の既定） | 負荷倍率。カンマ区切りで段階を並べます（例: 1.0,1.25,1.5,1.75） |
| RAMPUP_SEC / HOLD_SEC | （PATTERN の既定） | 0 から 1 段目まで増やす秒数 / 各段階の定常（持続）秒数 |
| STEP_RAMP_SEC / SETTLE_SEC | （PATTERN の既定） | 段階間の Ramp-Up 秒数 / 定常の先頭で評価から除く安定待ちの秒数（0 = 除かない） |
| BG_SCALE_MODE | follow | 背景負荷の倍率（follow = 計測と同じ倍率 / fixed = 1 段目の倍率で固定） |
| MEAS_MODE / CHAIN_GAP_MS | independent / 0 | 計測 API の呼び出し方（independent = API ごとに独立して送信 / chain = 1 反復で計測 API を上から順に送信）/ chain の API 間の待ち時間（ms） |
| SEND_ONLY | （空欄） | 送信対象の絞り込み（空欄 = すべての API を送信）。条件（集計グループ / M = 計測 / B = 背景 / 集計グループ:負荷区分。カンマ区切り）に当てはまる API だけを送信し、集計の対象にします（下記「送信対象の絞り込み（SEND_ONLY）」） |
| TOLERANCE_PCT / CTRL_INTERVAL_MS | 5 / 1000 | 評価区間の送信量の許容誤差（±%）/ 負荷倍率の更新周期（ms） |
| MONITOR_SEC | 30 | 実行中の状況表示の間隔（秒）。コンソールの [監視] の行に API 別の Active スレッド数・送信量を表示します（0 = 定期の表示なし。全スレッドの起動・定常状態への移行などは表示します。下記「実行中のコンソール表示」） |
| STEADY_SUMMARY_ONLY | false | 定常移行後の監視表示の切替（false = 既定。JMeter の summary 表示に続けて [監視] の拡張表示を行う / true = 定常移行後は JMeter CLI 標準の summary 表示のみを行い、[監視] の拡張表示や `[進捗] [実行中]` 行を省略して画面描画負荷を抑える。perf / perf_manual 両対応。実行スクリプトは `--steady-summary-only` / `PERF_STEADY_SUMMARY_ONLY=1` でも指定可） |
| DESIGN_RT_SEC_M / DESIGN_RT_SEC_B | 3 / 3 | スレッド数の算出に使う設計応答時間（秒。計測 / 背景） |
| THREAD_SAFETY / THREAD_MIN | 1.2 / 2 | スレッド数の算出に使う安全係数 / 最小スレッド数 |
| APIxx_RATE_PH / APIxx_THREADS | API一覧の値 / 0 | API ごとの送信量（件/時。0 = 送信しない）/ スレッド数（0 = 自動算出）。M00_THREADS は連続実行モードのスレッド数 |
| CUSTOM_ERROR / APIxx_CUSTOM_ERROR | （空欄） | カスタムエラー検証の有効/無効（true / false。空欄 = API一覧の初期設定を使用。API 単位が全体より優先） |
| RESULT_DIR / RUN_ID / JTL_FILE | 設定 result_dir / 開始時刻 / （空欄） | 集計 CSV などの出力先・ファイル名に付ける実行 ID・区間別レポート作成コマンドに書く JTL のパス（実行スクリプトが指定します） |
| DEBUG_LOG | （空欄） | デバッグログの出力先（空欄・false = 出力しない（本番）/ true = RESULT_DIR の debug_requests_<RUN_ID>.txt / それ以外 = ファイルのパス）。実行スクリプトは --debug を付けると指定します |

- 指定の優先順位（後ほど優先）: JMX の既定値 → -q のプロパティファイル（env → パターン の順）→ -J名前=値。
- PERF_ で始まるプロパティは、S00 が実行のたびに作り直す内部の値です（指定しないでください）。
- プロパティファイルの値に日本語を書く場合は \uXXXX の形で書きます（ジェネレータは自動で変換して出力します）。JTL の追加列（sample_variables）は props/JMX名_env.properties に設定済みです（jmeter の起動時にだけ有効）。

### 送信対象の絞り込み（SEND_ONLY）
プロパティ SEND_ONLY に条件を指定すると、条件に当てはまる API だけを送信し、集計の対象にします（当てはまらない API は、スレッドを起動しません）。API一覧の送信量を 0 に書き換えなくても、実行時の指定だけで、集計グループ（IN / SF など）ごと・負荷区分（計測 / 背景）ごとに呼び分けられます。指定しない場合（既定）は、すべての API を送信します（これまでと同じ動作です）。
```bash
./run/run_api_test.sh p1 -JSEND_ONLY=IN          # 集計グループが IN の API だけ
./run/run_api_test.sh p1 -JSEND_ONLY=SF          # 集計グループが SF の API だけ
./run/run_api_test.sh p1 -JSEND_ONLY=M           # 負荷区分が計測の API だけ
./run/run_api_test.sh p1 -JSEND_ONLY=B           # 負荷区分が背景の API だけ
./run/run_api_test.sh p1 -JSEND_ONLY=IN:M        # IN の計測 API だけ
./run/run_api_test.sh p1 -JSEND_ONLY=IN:B,SF:B   # IN の背景 API と SF の背景 API
./run/run_api_test.sh p1 -JSEND_ONLY=IN:M --plan # 実行計画で、送信する API を確かめる（JMeter は起動しません）
```
```powershell
run\run_api_test.bat p1 "-JSEND_ONLY=IN:M"
```

<!-- cols: 26,22,70 -->
| 条件の書き方 | 例 | 送信する API |
|---|---|---|
| 集計グループ | IN / SF | API一覧の「集計グループ」がその値の API（計測・背景とも）。英字の大文字・小文字は区別しません。集計グループが空欄の API は - で指定します |
| 負荷区分 | M / B | M（MEAS・計測 でも可）= 負荷区分が計測の API、B（BG・背景 でも可）= 負荷区分が背景の API（集計グループは問いません） |
| 集計グループ:負荷区分 | IN:M / IN:B / SF:B | その集計グループの、その負荷区分の API。どちらかを `*` にすると「すべて」です（`IN:*` は IN と同じ、`*:M` は M と同じ） |
| 複数の条件 | IN:M,SF:B | カンマ（; / + 空白でも可）で並べた条件のどれかに当てはまる API（和集合） |

- 指定のしかた: 実行時の -JSEND_ONLY=条件、または props/JMX名_env.properties の SEND_ONLY（生成時は # 付きの記入例。優先順位はほかのプロパティと同じで、-J が優先。-JSEND_ONLY= のように値を空にすると、すべての API に戻ります）。プロパティファイルには M / B で書いてください（日本語の値は \uXXXX の形で書く必要があります）。
- 実行計画の表示: 実行スクリプトは、開始前の確認（本番モード・デバッグモードとも）の「送信対象」に、指定した条件と、送信する API・送信しない API の数を表示し、「送信対象の内訳」に、集計グループ・負荷区分ごと（API一覧に出てくる順。例: IN 計測 → IN 背景 → SF 背景）の送信する API の番号と、送信しない API の番号・理由（[対象外] = SEND_ONLY の条件に当てはまらない / [送信量 0] / [無効] = API一覧で無効）を表示します。SEND_ONLY を指定しない場合も表示するため、必ず呼び出される API を開始前に確かめられます。段階ごとの負荷・想定送信件数・スレッド数の合計も、送信する API だけで計算します。
- 集計: 集計 CSV（perf_summary・perf_minutely）には、送信対象の API の行・列だけを出力し、小計・グループ計・総合計も送信対象の API だけで計算します。区間別レポートの作成コマンド（perf_report_cmds）・実行計画（perf_plan の「送信対象」の行）も同じです。JTL・HTML レポートには、送信した API だけが記録されます。
- 送信量による制御（API一覧の送信量 0・-JAPIxx_RATE_PH=0）と、スレッド数の指定（APIxx_THREADS）は、これまでどおり使えます。送信対象の API のうち、送信量が 0 の API は送信しません（集計 CSV には、これまでと同じく目標 0 の行を出力します）。送信対象外の API は、APIxx_THREADS を指定しても起動しません。
- 条件に当てはまる API が 1 件も無い場合（集計グループの名前の誤りなど）や、負荷区分の語の誤りは、入力エラーとして API を 1 件も送らずに停止します（実行スクリプトは JMeter を起動する前に表示します）。
- 連続実行モード（MEAS_MODE=chain）では、計測 API がすべて送信対象なら M00 で送信し、すべて対象外なら M00 を起動しません。M00 は 1 反復で計測 API を上から順に送るため、計測 API の一部だけを送信対象にすることはできません（入力エラー。MEAS_MODE=independent で実行してください）。
- 前の版で生成した JMX には、この処理がありません（SEND_ONLY を指定しても、すべての API を送信します）。実行スクリプトは、その JMX に SEND_ONLY を指定した場合にエラーにします（generate し直してください）。

### 実行中のコンソール表示（API 別の Active スレッド数・定常状態への移行）
実行スクリプトで開始すると、JMeter のコンソール（実行スクリプトのウインドウ・端末）には、JMeter の summary の行（30 秒ごとの全体の集計。Active は全スレッドグループの合計）に続けて、JMX の「C02_実行中の状況表示」が [監視] の行を表示します。スレッドグループ（API）ごとの Active スレッド数で動作中の API の数を確かめ、Ramp-Up の進み具合と、定常状態に移行したことを実際の状態で確かめられます。定常期間（Ramp-Up の後）は、さらに「定常期間の推移」（API ごとの Active スレッド数と、動作中の API の数の直近 6 回分）を表示します。jmeter コマンドを直接使う場合も同じように表示します。
```text
[監視] 10:05:02  経過 0:05:00 / 1:10:00  ステージ1 RAMP: Ramp-Up 中 50%。定常状態の予定 10:10:02（あと 0:05:00）
       負荷倍率 計測 1.000・背景 1.000 ／ 動作中の API 10 / 10 ／ Active スレッド 243 / 483（API 242 / 482 ＋ 負荷倍率コントローラ 1。起動待ち 240・終了 0）
       直近 30 秒: 送信 64.12 件/s（目標 132.10 件/s の 48.5%）／ エラー 0 件 ／ 平均応答 25 ms
  API    区分  グループ  Active /  計画  起動待ち   終了  状態            送信 件/s   目標 件/s  達成率  エラー  平均 ms  名前
  API01  計測  IN           110 /   220       110      0  起動中             30.597      61.111     50%       0       25  販売条件チェック
  API06  背景  IN             2 /     2         0      0  動作中              0.033       0.030       -       0       31  申込進捗状況照会
====================================================================================================
[監視] 10:10:02 ★ 定常状態に移行しました（ステージ1・負荷倍率 計測 1.000・背景 1.000。経過 0:10:00）
       起動 482 / 482 スレッド（Active 482） ／ 動作中の API 10 / 10 ／ 直近 30 秒の送信量 128.90 件/s（目標 132.10 件/s の 97.6%）。目標の ±5% 以内
       安定待ち（SETTLE）～10:15:02 → 評価区間（EVAL）10:15:02～11:10:02（この区間の送信量を目標の ±5% で判定します）
====================================================================================================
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
<!-- cols: 26,92 -->
| 表示 | 内容 |
|---|---|
| 定期の表示 | MONITOR_SEC 秒ごと（既定 30 秒。summary の行の約 2 秒後）に、経過時間・区間（RAMP / SETTLE / EVAL / TRANS）と Ramp-Up の進み具合・定常状態の予定の時刻・負荷倍率・動作中の API の数・Active スレッド数の合計と、API ごとの Active スレッド数（動作中）/ 計画 / 起動待ち / 終了・状態（起動待ち / 起動中 / 動作中 / 一部終了 / 終了。連続実行モードの API は M00 の値）・直近の送信量と目標（達成率。直近の目標の件数が 20 件未満の API は -）・エラー件数・平均応答時間を表示します。送信しない API（対象外・送信量 0・無効）は 1 行にまとめます |
| 定常期間の推移 | 定常期間（最初の Ramp-Up の後。段階増加（P3）の段階間 Ramp-Up を含む）の定期の表示に続けて、API ごとの Active スレッド数（スレッドグループの動作中のスレッド数。summary の Active: と同じ数え方）・達成率・平均応答時間の直近 6 回分（左が古く、右端が今回）と、今回の使用率（スレッドが応答を待っていた割合）・状態（動作中 / 一部終了 / 終了。* = 送信間隔が長いための正常な終了。スレッドが動作中なのに今回の応答が 0 件（目標の件数が 3 件以上）の場合は「・送信なし」）を表示します。最後の 2 行は、合計（Active スレッド数の合計。summary の Active: から負荷倍率コントローラの 1 を除いた数）と、動作中の API の数（Active が 1 以上の API の数。Active が 0 になった API はその番号）の推移です。定常期間に入ってからの値を、表示のたびに 1 回分ずつ加えます |
| ▲ 試験を開始しました | ステージごとの Ramp-Up の時間と、定常状態に移行する予定の時刻（評価区間の開始の時刻）を表示します。段階増加（P3）の段階間 Ramp-Up の開始も ▲ で表示します |
| ● 全スレッドが起動しました | すべての API のスレッドが起動した（起動待ちが 0 になった）ときに表示します（Ramp-Up 完了） |
| ★ 定常状態に移行しました | Ramp-Up（段階間 Ramp-Up）の予定の時刻を過ぎ、全スレッドが起動済みで、直近 30 秒の送信量が目標の ±TOLERANCE_PCT%（既定 5%）以内になったときに表示します（直近の目標の件数が 20 件未満の場合は送信量では確かめません）。予定の時刻より遅れた場合は、その時間も表示します |
| ■ 定常状態になるのを待っています | 予定の時刻になっても、起動待ちのスレッドがある・送信量が目標に届いていない場合に、その理由を表示します（定常状態になると ★ を表示します） |
| ◆ 評価区間を開始しました | 安定待ち（SETTLE）が終わり、評価区間（EVAL）に入ったときに表示します。定常状態を確認できないまま評価区間に入った場合は [注意] も表示します |
| [警告] スレッドが予定より早く終了しました | 1 スレッドの送信間隔が残りの時間より短いのに、スレッドが終了した場合に表示します（jmeter.log でスレッドが止まった理由を確かめます） |
| ■ 予定の全区間が終わります | 最後の負荷倍率の更新のときに表示します（この後、集計 CSV・HTML レポートを作成して JMeter が終了します） |

- 送信量の少ない API は、1 スレッドの送信間隔（スレッド数 ÷ 件/s）が残りの時間より長くなると、送信の後にスレッドが終了します（JMeter の仕様: 定スループットタイマーの待ち時間が終了時刻を越えるスレッドは止まります。p0 や短い試験・全区間の終わりの直前に起こります）。この終了は正常のため、表の「終了」に * を付けて理由（送信間隔）を表示し、警告しません。
- summary の行の Active: は全スレッドグループの合計のため、定常期間に動作している API の数と、どの API のスレッドがどの回から減ったかは、定常期間の推移（API ごとの Active の列・合計・動作中の API の行）で確かめます。
- 出来事（▲ ● ★ ■ ◆ [注意] [警告]）は jmeter.log にも「PERF 監視」の行で残し、実行スクリプトは終了後の実行結果に「立ち上がり・定常状態」として一覧を表示します（run_summary にも残します）。定期の表示は jmeter.log に「監視」の行で残します（Excel レポートの PERF のログには載せません）。
- 間隔は -JMONITOR_SEC=60 のように変更できます（props/JMX名_env.properties にも # 付きの記入例があります）。0 にすると定期の表示をしません（出来事は表示します）。長時間の試験（P2 など）では 60～300 秒にすると、コンソールの行数を減らせます。
- 定常状態へ移行した後の画面描画負荷を抑えたい場合は、実行スクリプトに `--steady-summary-only`（環境変数 `PERF_STEADY_SUMMARY_ONLY=1`）を付けるか、`-JSTEADY_SUMMARY_ONLY=true`（または `props/JMX名_env.properties` の `STEADY_SUMMARY_ONLY=true`）を指定します。既定（`false`）は summary の後に [監視] の拡張表示を行いますが、`true` にすると立ち上げ・Ramp-Up 中と定常移行の `★` までは通常通り表示し、定常移行後はコンソールに JMeter CLI 標準の summary 行のみを表示します（`jmeter.log` の `PERF 監視` 記録・集計 CSV・全区間終了時の `■` と `[終了処理 1/4～4/4]`・`[完了]` バナーは通常通り出力されます）。
- 表示する文字は、Windows のコンソール（MS932）で表せる文字だけです。Linux はロケールの文字コード（ロケールが未設定の場合は UTF-8）、Git Bash で動かす run_JMX名.sh は UTF-8 で表示します。
- C02 は表示だけの要素です。無効にしても負荷の制御（C01）は変わりません。表示に失敗した場合は、jmeter.log に「PERF C02:」の警告を 1 回だけ出して、試験を続けます。前の版で生成した JMX には C02 がありません（実行スクリプトは実行計画の「実行中の表示」に、その旨を表示します。generate し直すと表示します）。

### 実行後に作られるファイル（RESULT_DIR）
<!-- cols: 34,84 -->
| ファイル | 内容 |
|---|---|
| perf_summary_<RUN_ID>.csv | API 別・小計（計測 API・背景負荷の集計グループ別・背景負荷計・集計グループ計）・総合計 × 段階 × 区間の件数・件/s・目標との差・判定（OK / NG / 参考）・エラー件数・応答時間（平均・P50・P90・P95・P99・最大）・1 分値の乖離。SEND_ONLY で送信対象を絞り込んだ場合は、送信対象の API だけの集計 |
| perf_minutely_<RUN_ID>.csv | 1 分ごとの API 別送信件数（送信量の安定性の確認） |
| perf_windows_<RUN_ID>.csv | 区間（RAMP / SETTLE / EVAL / TRANS）の開始・終了時刻 |
| perf_report_cmds_<RUN_ID>.txt | 評価区間・集計グループ別・計測 / 背景別の HTML レポートを作るコマンド（jmeter -g） |
| perf_plan_<RUN_ID>.txt | 実行計画（パターン・区間・API 別の送信量・スレッド数） |
| result_<RUN_ID>.jtl / report_all/ | 全サンプルの結果（API_ID・CONTAINER・CATEGORY・STAGE_NO・PHASE・TARGET_FACTOR の列付き）/ 全区間の HTML レポート（実行スクリプトの場合） |
| run_summary_<RUN_ID>.txt | 実行スクリプトが表示した、開始前の実行計画と実行結果（所要時間・かけた負荷）の記録（実行スクリプトの場合） |
| results/<RUN_ID>.zip | 結果フォルダ（<RUN_ID>/）をまとめた zip（実行スクリプトが終了時に作成。RESULT_DIR の 1 つ上のフォルダ） |
| debug_requests_<RUN_ID>.txt | デバッグモード（--debug）の場合だけ: 1 リクエスト 1 行のデバッグログ（下記「デバッグモード（リクエストごとの確認）」） |

Windows 11 では、jmeter_report.bat -i RESULT_DIR で、これらのファイルから送信量の判定・ステージ別の結果を含む Excel レポートを作成できます（「11.結果確認」参照）。

### デバッグモード（リクエストごとの確認）
実行スクリプトに --debug を付けると（環境変数 PERF_DEBUG=1 でも可）、デバッグモードで実行します。全リクエストについて、送信先の URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダ（エラーの場合はエラー詳細も）を、応答を受け取るたびに 1 リクエスト 1 行で results/<RUN_ID>/debug_requests_<RUN_ID>.txt に書き出します。データファイル（テストデータ）やヘッダ設定の値が、それぞれのリクエストで正しく送られているかの確認に使います。--debug を付けない場合（本番モード。既定）は書き出しません。
```bash
./run/run_api_test.sh p0 --debug    # 実行中は、別の端末で tail -f results/P0_*/debug_requests_*.txt
```
```powershell
run\run_api_test.bat p0 --debug     # 実行中は、別のウインドウで Get-Content -Path <デバッグログ> -Wait -Tail 20 -Encoding UTF8
```
書き出す形式（項目は「 | 」で区切ります。NG の場合は最後にエラーを追加）:
```text
送信時刻 | 結果（OK / NG） | HTTP リクエストの名前 | メソッド URL | ステータス: HTTP ステータスコード | レスポンスメッセージ: 応答メッセージ | リクエストボディ: 項目名=値, … | リクエストヘッダ: ヘッダ名: 値, … | エラー: エラーメッセージ
2026-11-13 10:15:03.123 | OK | API01_IN_計測_販売条件チェック | POST https://intra-api.example.local/m01/check | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: user_id=u001, items_1_code=A1 | リクエストヘッダ: Content-Type: application/json; charset=UTF-8, User-ID: u001
2026-11-13 10:15:03.456 | NG | API02_IN_計測_例表シミュレーション | POST https://intra-api.example.local/m02/sim | ステータス: 500 | レスポンスメッセージ: Internal Server Error | リクエストボディ: user_id=u002 | リクエストヘッダ: Content-Type: application/json; charset=UTF-8, User-ID: u002 | エラー: HTTPステータスが2xx以外 ／ 応答: {"error":"E001"}
2026-11-13 10:15:04.001 | NG | API03_IN_背景_販売条件チェック | POST https://intra-api.example.local/m01/check | ステータス: 応答なし | レスポンスメッセージ: java.net.SocketTimeoutException: Read timed out | リクエストボディ: user_id=u003 | リクエストヘッダ: Content-Type: application/json; charset=UTF-8, User-ID: u003 | エラー: java.net.SocketTimeoutException: Read timed out
```
- ステータス: HTTP ステータスコード。接続できない・タイムアウトなど、応答が無い場合は「応答なし」です。
- レスポンスメッセージ: HTTP の応答メッセージ（OK / Not Found など。応答が無い場合は例外の名前と内容、空の場合は「なし」）です。
- リクエストボディ: URL のクエリとリクエストボディ（JSON / XML / form / multipart）から値だけを取り出し、「項目名=値」で並べます（JSON の形式のままでは書きません）。項目名はデータファイルの列名（APIxx_項目名）の「項目名」と同じ付け方です（キー・要素名を _ でつなぎ、配列の要素などは _1・_2… の連番）。解析できない本文は「BODY=本文」、空の文字列は ""、改行は \n にして 1 行で書きます（長い値は途中まで）。
- リクエストヘッダ: 送信した HTTP リクエストヘッダを「ヘッダ名: 値」で並べます（ヘッダが無い場合は「なし」）。認可情報などの秘密の値（Authorization・Proxy-Authorization・Cookie・Set-Cookie・API-Key・X-Api-Key と、名前に token・secret・password・authorization・api-key を含むヘッダ。大文字・小文字は区別しません。URL の user:pass@ も）はヘッダ名だけを残して `***` にし、リクエストボディ・クエリの値（業務データ）は確認のためそのまま書きます。
- エラー（NG）の場合は、検証の失敗（HTTPステータスが2xx以外 など）・応答の本文の先頭・例外の内容を「エラー:」に書きます。
- 置換されていない変数（データファイルの 1 行目に無い変数名など）や <EOF> を送った行には、最後に「注意:」を書きます。
- ファイルは UTF-8（BOM 付き）で、先頭の 3 行（# で始まる行）は説明、最後の行（# 終了: …）は合計件数です。応答を受け取った順に追記します（送信時刻の順とは限りません）。
- 開始前の確認に「実行モード」（本番 / デバッグ）とデバッグログの場所を表示し、終了後の実行結果に、デバッグログの場所・件数（OK / NG）・API ごとの最初のリクエスト・NG の最初の 3 件を表示します。デバッグログは結果フォルダの zip にも入ります。
- 全リクエストを書き出すため、件数が多いとファイルが大きくなり、書き込みの負荷も試験の結果に影響します。入力データの確認は p0（疎通確認）や -JHOLD_SEC で短くした実行で行い、本番の測定は --debug を付けずに実行してください。
- jmeter コマンドを直接使う場合は、-JDEBUG_LOG=true（RESULT_DIR の debug_requests_<RUN_ID>.txt）または -JDEBUG_LOG=ファイルのパス を指定します（JMX の「任意_デバッグログ」が書き出します）。前の版で生成した JMX には、この要素がありません（実行スクリプトは --debug の場合にエラーにします。generate し直してください）。

### 定常稼働への移行を人が判断する構成（perf_manual）
設定 jmx_structure を perf_manual にすると、perf 構成と同じ JMX（API ごとのスレッドグループ・送信量の制御・負荷パターン P0～P3・集計 CSV）を生成し、Ramp-Up の時間で自動的に定常状態へ移行する代わりに、定常稼働への移行を人が判断する流れにします。Ramp-Up の後は 1 段目の負荷のまま定常稼働の指示を待ち、コンソールの [監視] の表示で API 別の Active スレッド数の推移と立ち上がりの判定を確認して、OK なら実行スクリプトをもう一度起動して（steady）指示すると、負荷を止めずに、その時刻から定常稼働（評価区間）に入ります。standard 構成・perf 構成の出力は変わりません。
```bash
# RHEL 9.8（「設定」シート・設定 CSV の jmx_structure を perf_manual にしてから生成。記入例: input/stb4/api_definition_stb4_manual_settings.csv）
./jmeter_api_tool.sh generate -i input/stb4/api_definition_stb4.csv -s input/stb4/api_definition_stb4_manual_settings.csv -o output/stb4_manual
cd output/stb4_manual
./run/run_STb4_FullPerfCapa.sh p1        # 立ち上げ: 実行計画を表示 → y で開始 → Ramp-Up の後、定常稼働の指示を待つ
./run/run_STb4_FullPerfCapa.sh status    # （別の端末で）実行中の試験の状況（立ち上がりの判定・最新の [監視] の表示）を表示するだけ
./run/run_STb4_FullPerfCapa.sh steady    # （別の端末で）状況を表示 → y で定常稼働へ移行（負荷は止めずに評価区間を開始）
./run/run_STb4_FullPerfCapa.sh stop      # （別の端末で）試験を中止（実行中のリクエストの完了を待って停止。集計 CSV は出力）
```
```powershell
# Windows 11
.\jmeter_api_tool.bat generate -i input\stb4\api_definition_stb4.csv -s input\stb4\api_definition_stb4_manual_settings.csv -o output\stb4_manual
cd output\stb4_manual
run\run_STb4_FullPerfCapa.bat p1
run\run_STb4_FullPerfCapa.bat steady     # 別のウインドウで（status = 状況の表示だけ / stop = 中止）
```
立ち上げの間の [監視] の表示（定期の表示の後に、立ち上がりの推移と判定が続きます）:
```text
  --- 立ち上がりの推移（30 秒ごとの直近 6 回。左が古く、右端が今回 ／ 達成率 = 送信 ÷ 目標（目標の件数が 20 件未満は -）／ 使用率 = スレッドが応答を待っていた割合 ／ …） ---
  API     計画   Active の推移                    達成率の推移                     平均 ms の推移                      使用率  判定
  API01    220   110  220  220  220  220  220     50%  97%  99% 100%  99%  99%       25    26    25    25    25    25      1%  OK
  API09      5     3    5    5    5    5    5       -    -    -    -    -    -       25    24    25    25    25    25      1%  OK
  [立ち上がりの判定] 全スレッドの起動 ○ 482 / 482 ／ 送信量 ○ 目標の ±5% 以内 10 / 10 API（全体 99%） ／ エラー率 ○ 0.00%（上限 1%）→ 続けて満たした回数 3 / 3  ◎ 定常稼働へ移行できます
  → 定常稼働へ移行する場合は、別のウインドウで run\run_STb4_FullPerfCapa.bat steady を実行してください（上限 11:10:02 まで指示を待ちます）
====================================================================================================
[監視] 10:12:34 ★ 定常稼働に移行しました（定常稼働の指示 10:12:34 を受け付け（2026-11-21 10:12:33 tester@pc01）。経過 0:12:32）
       評価区間（EVAL）ステージ1 10:12:34～11:12:34（この区間の送信量を目標の ±5% で判定します）
       試験の終了予定 2026/11/21 11:12:34（総実行時間 1:12:32）
       指示の時点の立ち上がりの判定: ◎ 条件を満たしています（3 / 3 回）／ 起動 482 / 482 スレッド（Active 482） ／ 動作中の API 10 / 10
====================================================================================================
```
定常稼働に移行した後の [監視] の表示では、立ち上がりの推移・判定の代わりに「定常期間の推移」（上記「実行中のコンソール表示」と同じ表。API ごとの Active スレッド数と、合計・動作中の API の数の直近 6 回分）を表示します。値は定常稼働に入ってからのものです。
<!-- cols: 26,92 -->
| 項目 | perf_manual 構成の動き |
|---|---|
| 立ち上げ | Ramp-Up（RAMPUP_SEC）でスレッドを順に起動し、その後は 1 段目の負荷倍率のまま、定常稼働の指示を待ちます（区間は SETTLE。評価の対象外）。指示を待つ上限は STARTUP_WAIT_SEC（既定 3600 秒。Ramp-Up の終わりから）で、指示が無いまま過ぎると試験を終了します（集計 CSV は出力します） |
| 立ち上がりの推移と判定 | MONITOR_SEC 秒ごと（既定 30 秒）の [監視] の表示に、API 別の「立ち上がりの推移」（Active スレッド数・達成率・平均応答時間の直近 6 回分と、スレッドの使用率）と「立ち上がりの判定」を加えます。判定の条件は、全スレッドが起動済み ／ 送信量が目標の ±TOLERANCE_PCT%（既定 5%）以内（全体と API 別）／ エラー率が READY_ERROR_PCT%（既定 1%）以下 です。READY_COUNT 回（既定 3 回）続けて満たすと「◎ 立ち上がりの条件を満たしました」と表示し、満たさなくなった場合は「△」を表示します。◎ は目安で、移行するかは人が判断します |
| 定常期間の推移 | 定常稼働に移行した後は、立ち上がりの推移・判定の代わりに、API ごとの Active スレッド数・達成率・平均応答時間の直近 6 回分と、合計・動作中の API の数（Active が 1 以上の API の数）の推移を表示します（定常稼働に入ってからの値）。status / steady で表示する最新の [監視] の表示（perf_status_<RUN_ID>.txt）にも含みます。画面描画負荷を抑えたい場合は `--steady-summary-only`（`-JSTEADY_SUMMARY_ONLY=true`）を指定すると、立ち上げ中は通常通り [監視] の推移・判定を表示しつつ、定常稼働移行後は JMeter CLI 標準の summary 表示のみに切り替えます |
| 定常稼働の指示（steady） | 定常稼働の指示待ちになった時点で、実行コマンド付きの `steady` 用別コンソールを自動で起動します（`--no-steady-console` / `PERF_NO_STEADY_CONSOLE=1` で無効化可）。実行スクリプトの `steady` は、`results/` の中の実行中の試験（状況の更新が 30 秒以内）の状況を表示し、`y` を入力すると結果フォルダに `steady_<RUN_ID>.flag` を作ります（確認プロンプトで `r` を入力すると最新の状況を再読み込みできます）。自動で起動した別コンソール（Windows）は、元のコンソールと見分けられるように背景色を変えて表示し、`STEADY_CONSOLE_REFRESH_SEC` 秒ごと（既定 10 秒。0 = 自動で書き換えない）に `r` と同じく状況を読み直して画面を書き換え、立ち上がりの判定が ◎（READY_COUNT 回続けて条件を満たした）になると、定常稼働へ移行できることを緑の帯で強調して表示します。JMX の C01 が 1 秒以内に受け付け、その時刻からステージ1 の評価区間（HOLD_SEC 秒）を始め、各スレッドの終了時刻を設定し直します（Ramp-Up の途中で指示した場合は、Ramp-Up の終わりから）。2 段目以降（P3）は perf 構成と同じく、段階間 Ramp-Up → 安定待ち（SETTLE_SEC）→ 評価区間に自動で進みます |
| 状況の確認（status）・中止（stop） | status は状況を表示するだけです。stop は y を入力すると stop_<RUN_ID>.flag を作り、実行中のリクエストの完了を待って試験を終了します（集計 CSV・HTML レポート・zip を作ります）。実行中の試験が複数ある場合は steady RUN_ID のように RUN_ID を指定します。-y / --yes で確認を省略できます |
| 実行状況のファイル | 実行中は、結果フォルダの perf_status_<RUN_ID>.txt に、状態（STARTUP = 立ち上げ中 / STEADY = 定常稼働中 / END = 終了処理中）・時刻・立ち上がりの判定・最新の [監視] の表示を約 2 秒ごとに書きます（steady / status / stop が読み取ります） |
| 所要時間 | Ramp-Up ＋ 指示を待った時間 ＋ 指示の後の時間（定常 × 段階の数 ＋ 段階間 Ramp-Up）です。実行計画には、最短（Ramp-Up の終わりに指示した場合）と最長（指示を待つ上限の直前に指示した場合）を表示し、perf_plan_<RUN_ID>.txt には、指示を受け付けたときに確定した区間と総実行時間を追記します |
| 実行結果 | 終了後の実行結果に、定常稼働への移行（指示を受け付けた時刻・評価区間の開始・終了予定、または移行しなかった理由）と、立ち上がり・定常稼働の出来事（▲ ● ◎ △ ★ ◆ ■）の一覧を表示します。Excel レポートは、定常稼働の指示を受け付けずに終わった試験（評価区間が無い）を問題点 R20 で知らせます |

- 追加のプロパティ（props/JMX名_env.properties にも記入してあります）: STARTUP_WAIT_SEC（指示を待つ上限の秒数。既定 3600）、READY_COUNT（立ち上がりの判定で、条件を続けて満たす回数。既定 3）、READY_ERROR_PCT（立ち上がりの判定のエラー率の上限 %。既定 1）、STEADY_SUMMARY_ONLY（定常稼働移行後を JMeter CLI 標準の summary 表示のみにする場合は true。既定 false）、STEADY_CONSOLE_REFRESH_SEC（steady 用の別コンソールの画面を書き換える間隔の秒数。既定 10。0 = 自動で書き換えない。実行スクリプトだけが読みます）。MONITOR_SEC は 1 以上を指定します（立ち上がりの判定もこの間隔で行います）。SETTLE_SEC は 2 段目以降（段階間 Ramp-Up の後）の安定待ちです（ステージ1 は、指示の時刻から評価区間です）。
- 意図しない途中終了・移行防止の保護: `steady_<RUN_ID>.flag` は当該 `RUN_ID` かつ起動後に作成されたファイルのみ受け付け、指示待ち中や実行中に予期せず終了・状態変化した場合や JMX の `on_sample_error` が `continue` 以外の場合は、実行計画・`steady`・実行結果に `[警告]` を表示して再実行を案内します。
- 判定のしかた: 件数の多い API（今回の目標の件数が 100 件以上）は今回の値で、件数の少ない API は全スレッドが起動した後の直近 READY_COUNT 回分の合計で、送信量とエラー率を確かめます（送信の間隔による 1～2 件の差で外れないように。合計でも目標の件数が 20 件未満の API は、送信量では確かめません）。
- スレッドの使用率（応答を待っていた時間の合計 ÷（間隔 × Active スレッド数））が 80% 以上の API は [注意] を表示します。スレッドが足りなくなりつつあるため、APIxx_THREADS でスレッドを増やすか、DESIGN_RT_SEC_M / _B を見直してください。
- jmeter コマンドを直接使う場合は、別の端末で結果フォルダに steady_<RUN_ID>.flag（中止は stop_<RUN_ID>.flag）を作ると指示になります（作るファイルのパスは、コンソールの ▲ の行に表示します）。この試験の開始より前に作られた指示のファイルは使いません。
- shutdown.sh / shutdown.cmd でも止められます（集計 CSV は出力します）。perf 構成と同じく、generate -u（-UpdateJmx）・merge には対応していません。
- 実行スクリプトは JMX の構成に合わせて作ります。構成を perf と perf_manual で切り替えて generate した場合に、既にある run/ のファイルが別の構成のものなら警告を表示します（run/ のファイルを削除してから generate するか、-f / -Force で作り直してください）。perf_manual の実行スクリプトは、perf 構成の JMX では開始しません。

### 注意事項
- JMeter 5.6.3 で実行してください（5.6～5.6.2 は、定スループットタイマーの目標値に変数を使うとエラーになる不具合があります）。負荷試験は CLI（非 GUI）モードで実行し、GUI のリスナー（結果ツリーなど・JTL出力・結果ログ出力）は無効の状態で生成します。
- スレッドグループが API ごとに分かれるため、前の API の応答から抽出した値（JSON抽出・正規表現抽出）は、ほかの API では使えません。値を受け渡す API は負荷区分を「計測」にし、MEAS_MODE=chain（連続実行）で実行してください（計測 API を 1 反復で上から順に送信します）。
- 共通_応答コード検証（2xx以外はエラー）は全 API に適用されます。2xx 以外を期待する API がある場合は、JMeter で無効化してください。
- アクセストークン読込は API ごとのスレッドグループにそれぞれ置きます（読み込んだトークンはファイルごとに共有するため、読み込み方・切り替え方は standard 構成と同じです）。CSV データ・Excel データ・連番・乱数も、スレッドグループごとに置きます（CSV・Excel の行は全スレッドで共有して順に払い出し、連番はスレッドグループごとに採番します）。
- 1 スレッドは前の応答を受け取ってから次を送るため、応答時間が「1 スレッドの送信間隔」より長くなると送信量が目標を下回ります。応答時間が設計応答時間（既定 3 秒）を超えそうな場合は DESIGN_RT_SEC_M / DESIGN_RT_SEC_B を大きくするか、APIxx_THREADS で直接指定してください。
- perf 構成の JMX は generate -u（-UpdateJmx）・merge には対応していません。API 一覧を変えた場合は generate で生成し直してください（props/・run/ のファイルは上書きしません）。


### API ごとの可変ヘッダと入力パターン

「ヘッダデータ」シートは No・ヘッダ名・データファイル・指定文字列・開始番号・終了番号を記入します（指定文字列・開始番号・終了番号は任意の列。下記の連番）。No は API一覧と一意に紐付けます。例: 1 / User-ID / data/API01_headers.csv。指定したヘッダだけを呼び出しごとに CSV の上から順番に読み、最終行の次は先頭へ戻ります。指定しない項目は従来の固定値・明示した変数の設定を保持します。ヘッダ名を変える場合は API一覧とこのシートの両方を変更してください。同じ API の複数ヘッダは同じ CSV の別列にまとめます。CSV の1行目はヘッダ名、2行目は API一覧の初期値です（連番を指定したヘッダは、2行目以降が連番の値です）。パスの空欄は data/APIxx_headers.csv です。

「入力パターン」シートは No・送信量比率(%)・データファイル・ヘッダデータファイル・指定文字列・開始番号・終了番号を記入します。例: 1 / 33.3 / data/API01_pattern1.csv と 1 / 66.7 / data/API01_pattern2.csv。比率を変えない API は 100.0 と1ファイルを指定します。数値は 33.3 の形式（Excel のパーセント書式は使わない）で、小数点第1位まで、API ごとの合計は 100.0 です。0.0 のファイルは選びません。No が # で始まる例の行は読み込みません。設定がある API は API一覧のデータファイル列よりこちらを優先します。シートに指定のない API のデータファイル列は従来どおり perf 構成だけで使用します。

ヘッダデータファイル（任意の列）は、比率ごとのデータファイルで User-ID などの可変ヘッダを管理する場合に記入します。そのパターンを選んだときは、ヘッダデータシートで指定したヘッダの値をこの CSV から読みます。データファイルと同じパスを書くと、ボディと同じ CSV の同じ行から読みます（例: 1 / 33.3 / data/API01_pattern1.csv / data/API01_pattern1.csv。CSV にヘッダ名の列（例: User-ID）を持たせます。未作成の CSV は先頭にこの列を置いて作成します）。別のパスを書くと、ヘッダ名を列にした CSV を、そのパターンを選んだときだけ次の行に進めます（例: 1 / 66.7 / data/API01_pattern2.csv / data/API01_pattern2_headers.csv）。空欄のパターンは API のヘッダ CSV（ヘッダデータシートのデータファイル）から読みます。ヘッダデータファイルを使う API は、ヘッダデータシートにヘッダ名を記入してください（すべてのパターンにヘッダデータファイルがある API は、ヘッダデータシートのデータファイルを使わないため空欄にします）。ヘッダデータファイル・指定文字列・開始番号・終了番号の列の無い従来のシート・CSV もそのまま読み込めます。

指定文字列・開始番号・終了番号（任意の列）は、可変ヘッダの値を連番で作る場合に記入します。generate が未作成の CSV を作るとき、そのヘッダの列に「指定文字列 + 開始番号～終了番号」の値を 1 行ずつ書き出します（例: USER / 0001 / 1000 → USER0001～USER1000 の 1,000 行）。開始番号を 0001 のように 0 から書くと、その桁数にそろえて 0 で埋めます（1 と書くと埋めません）。指定文字列は省略できます（数字だけの連番）。ヘッダデータシートに書くと、その行のヘッダの列が連番になり、入力パターンのヘッダデータファイルの CSV にも同じ連番を書きます。入力パターンシートに書くと（ヘッダデータファイルを記入したパターンだけ）、そのパターンのヘッダデータファイルの CSV は、先頭の可変ヘッダ（ヘッダデータシートで同じ No の最初の行のヘッダ名）をこちらの連番にします（例: 1 / 33.3 / data/API01_pattern1.csv / data/API01_pattern1_headers.csv / USER / 0001 / 0100 と 1 / 66.7 / data/API01_pattern2.csv / data/API01_pattern2.csv / USER / 0101 / 0300）。データファイルと同じ CSV の場合は、ボディの初期値を各行にくり返して書きます。

CSV の行数は 終了番号 − 開始番号 + 1（100,000 行まで）です。同じ CSV に連番を複数書く場合は件数をそろえます（連番の無いヘッダの列は API一覧の値を各行に書きます）。連番は未作成の CSV を作るときだけ書き出し、既存の CSV は変えません（-f / -Force でも同じ）。既存の CSV の行数・先頭の値が指定と違う場合は警告を表示するため、指定どおりに作り直す場合は CSV を削除してから generate してください。

両シートは standard / perf 構成に対応します。CSV 入力の場合は、入力ファイル名_headers.csv / 入力ファイル名_patterns.csv を同じフォルダに置きます。新しい CSV のパスは JMX 出力先からの相対パス（.csv）です。ヘッダ用 CSV（API のヘッダ CSV・パターンのヘッダデータファイル）は API・パターンごとに分け、ほかの API・パターンやボディ用と共有しないでください（パターンのデータファイルと同じ CSV にする場合を除く）。未作成ファイルは generate で初期出力します。既存の CSV は -f / -Force でも上書きしません。

入力パターンのすべての CSV に、同じ API のリクエストボディから同じ列名と初期値を書き出します（ヘッダデータファイルの CSV は、1行目がヘッダ名、2行目が API一覧の初期値、または連番の値です）。変数指定のないボディは従来の規則ですべての値を変数化します。明示した変数を含むボディはその変数名と固定値を保持します。必要な列が既存 CSV にない場合は生成エラーです。API ごとに全スレッドで割当順を共有し、1,000 回の割当ごとに指定比率となるよう平準化して選びます。短い試験では件数の丸めが生じます。選ばれたパターンの CSV（データファイル・ヘッダデータファイル）のみ次の行に進みます。API のヘッダ CSV は、それを読むパターン（ヘッダデータファイルが空欄のもの）を選んだとき（入力パターンの無い API は毎回）次の行に進みます。並列実行での通信完了順は保証しません。分散 JMeter では各実行機ごとに割り当てます。

実行時は -JAPIxx_HEADER_FILE でヘッダ CSV を変更できます。User-ID などの可変ヘッダ CSV をフォルダごと切り替える場合は -JHEADER_DATA_DIR=フォルダ を 1 つ指定します（api_definition に書いたパスのファイル名はそのまま、フォルダだけを置き換えます。run 配下の実行スクリプトには、追加の JMeter オプションとして渡せます。既に配置した実行スクリプトも、この -J を渡すだけで JMeter が読む CSV は切り替わります。開始前のファイル確認もこのフォルダを見るのは、この版で生成した実行スクリプトです。データファイルと同じ CSV にヘッダを入れている場合は、そのデータファイルのパスのままです）。ボディが1ファイルの場合は -JAPIxx_DATA_FILE、複数の場合はシートの行順で -JAPIxx_DATA_FILE_1・_2…を使います。パターンのヘッダデータファイル（データファイルと別の CSV）は、同じ番号の -JAPIxx_HEADER_FILE_1・_2…（パターンが1つの場合は -JAPIxx_HEADER_FILE）で変更できます。CSV は UTF-8、カンマ区切りです。初期化時にファイル・列・最初のデータ行を検証し、読み込み失敗時は試験を停止します。-u による既存 JMX 更新はこの設定には対応しません。generate で作り直してください。merge も対象外です。
### 入力データ・入力ヘッダファイルの全行チェック（check-data）

入力データファイル・入力ヘッダファイルに大量の行（数千〜数万行）を追加した場合、性能試験の前に全レコードを実送信して確認するのは現実的ではありません。`check-data` コマンドは、各 API に対して数件（既定 5 件、`--calls auto` で送信量比率の統計判定に必要な最小件数を自動算出）のサンプル API 呼び出しのみを JMeter 5.6.3 で実行し、**正常に API が発行された呼び出し行を基準として、残りの未呼出の全行に乖離がないかを一括チェック**して Excel（`.xlsx`、Meiryo UI・モノトーン基調・アクセント ミッドナイトネイビー `#1A2B4C`・警告/注意 バーガンディ `#800020`）に出力します。

```bash
# RHEL 9.8: サンプル 5 件ずつ API を呼び出し、残りの全行をチェックして Excel に出力
./jmeter_api_tool.sh check-data -t output/stb4/STb4_FullPerfCapa.jmx --calls 5

# 送信量比率の統計判定に必要な最小件数を自動設定して実行（複数パターンがある場合）
./jmeter_api_tool.sh check-data -t output/api_test.jmx --calls auto -o output/data_check.xlsx

# 既存の JMeter 実行結果フォルダを使ってオフラインで全行チェック・送信量比率検定を実行
./jmeter_api_tool.sh check-data -t output/stb4/STb4_FullPerfCapa.jmx --result-dir output/stb4/results/P0_20261124_100000
```

```powershell
# Windows 11
jmeter_api_tool.bat check-data -t output\stb4\STb4_FullPerfCapa.jmx -Calls 5
jmeter_api_tool.bat check-data -t output\api_test.jmx -Calls auto -o output\data_check.xlsx
jmeter_api_tool.bat check-data -t output\stb4\STb4_FullPerfCapa.jmx -ResultDir output\stb4\results\P0_20261124_100000
```

<!-- cols: 20,76 -->
| チェック項目 | 内容 |
|---|---|
| CSV 構造・文字コード | 全行について UTF-8・列数一致・空行・引用符の閉塞・HTTP ヘッダ値への改行混入を検査 |
| 文字数 | 正常呼出行の基準文字数（固定長 / 範囲・空欄の有無）との乖離を検査（ゼロ埋めなし連番の自然な桁増加は誤検知しない） |
| 文字種 | 基準行の文字種集合（半角英数記号・全角英数記号・ひらがな・全角/半角カタカナ・漢字・空白・制御文字）との乖離を検査し、全角→半角・半角カナ→全角カナ・大文字/小文字統一などの推奨修正値を提示 |
| データフォーマット | JSON（構文・必須キー欠落・余剰キー・型・各リーフ項目）・XML・UUID・日付/日時（実在日付検証）・時刻・URL・メール・数値・固定パターンとの乖離を検査 |
| 連番状態 | 基準行から接頭辞・増分・ゼロ埋め桁数を自動検出し、全行の欠番・重複・逆転・桁数不一致・パターン逸脱を検出して期待連番値を提示 |
| 送信量比率（統計検定） | 複数パターンを持つ API で判定に必要な最小件数（全有効パターンの期待度数 5 以上: $N_{\min}=\lceil 5/p_{\min} \rceil$）を呼び出している場合に、ピアソンのカイ二乗適合度検定（有意水準 $\alpha=0.05$）を実施。有意な差がなければ「問題なし（有意な差なし）」、有意な差や 0.0% パターン送信があれば問題箇所と変更推奨内容を出力（件数未達時は必要件数と参考値を出力、実測トレースや同一実行デバッグログが無く選択パターンを特定できない場合は「判定不能」とし警告を出力） |

出力される Excel ブックには **サマリー** / **問題行・変更推奨一覧** / **送信量比率チェック** / **列プロファイル詳細** / **実送信結果一覧** の 5 シートが含まれます（`--base64` / `-Base64` で Base64 文字列ファイルも同時に出力、`--fail-on-error` / `-FailOnError` でエラー・警告がある場合に終了コード 2 を返します）。
