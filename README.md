# JMeter API テスト JMX 生成ツール（jmeter_api_tool）

REST API の定義（URL・HTTP メソッド・クエリパラメータ・ヘッダ・リクエストボディ）を **Excel または CSV** に記入するか、**OpenAPI 定義（JSON）** を指定すると、
**Apache JMeter 5.6.3** 用の JMX ファイルを自動生成し、CLI モードで実行して JTL・HTML レポート・ログを出力するツールです。

- RHEL 9.8 用: `jmeter_api_tool.sh`（bash + OS 標準の python3。追加インストール不要）
- Windows 11 用: `jmeter_api_tool.ps1` ＋ 起動用 `jmeter_api_tool.bat`（Windows PowerShell 5.1 / PowerShell 7。追加モジュール・Excel 不要）
- 両スクリプトの処理内容は同一で、同じ入力から同じ JMX・Excel・Markdown を出力します。
- テストデータの編集（Windows 11）: `jmeter_csv_editor.ps1` ＋ 起動用 `jmeter_csv_editor.bat`。CSV Data Set Config が読む CSV / TSV を画面で編集し、保存前に JMeter と同じ規則で読めるかを確認します（下記「テストデータの編集（jmeter_csv_editor.ps1）」）

詳しい使い方は **`docs/JMeter_Usage_Guide.xlsx`**（Meiryo UI・モノトーン）または **`docs/JMeter_Usage_Guide.md`** を参照してください。

## 追加: 試験の終了後の Excel レポートの自動作成（`AUTO_REPORT`）と、steady 用コンソールの色分け・自動更新・◎ の強調表示

### 1. 試験の終了後に Excel レポートを作成し、そのフォルダを開く（perf / perf_manual・Windows の `run\run_JMX名.bat`）

- `run\run_JMX名.bat` で実行すると（ヘルパー `run\run_JMX名_helper*.bat` から実行した場合も同じ）、試験の終了後（結果フォルダの zip を作った後）に `jmeter_report.bat -i results\<RUN_ID>` を続けて実行して Excel レポート（`results\<RUN_ID>\JMeter_Report_<RUN_ID>.xlsx` と `_Items.xlsx`）を作成し、レポートを出力したフォルダをエクスプローラーで開きます（レポートのファイルを選んだ状態）。フォルダを開くのは、対話型のコンソールで実行した場合だけです。
- 有効 / 無効は、設定ファイル `props/JMX名_env.properties` の **`AUTO_REPORT`**（既定 `true`。`false` = 作成しない）で切り替えます。その回だけ作らない場合は `-JAUTO_REPORT=false`（ヘルパーは `EXTRA_ARGS`）を付けます。
- `jmeter_report.bat` は、JMX のフォルダから上のフォルダへ順に、`jmeter_report.bat` と `jmeter_report.ps1` があるフォルダを探します（`output\stb4\` のように jmeter_api_tool のフォルダの中に生成した場合は見つかります）。別の場所に置く場合は **`AUTO_REPORT_TOOL`**（JMX のフォルダからの相対パス・絶対パス・フォルダ）に書きます。
- 作成するか・使う `jmeter_report.bat` は、実行計画の「終了後のレポート」の行に表示します。見つからない場合と、設定に誤りがある場合（`AUTO_REPORT` が true / false 以外・`AUTO_REPORT_TOOL` の場所に無い。実行計画に `[警告]`）は作成しません（試験は開始できます）。
- レポートの作成に失敗しても、実行スクリプトの終了コードは試験の結果のままです（`[警告]` と完了の表示で知らせます）。JMeter がエラーで終わっても、JTL があればレポートを作成します。zip にはレポートは入りません（zip はこれまでどおり結果フォルダの写しで、レポートより先に作ります）。
- レポートの作成には、JTL の大きさに応じて数十秒～数分かかります（jmeter_report.bat の表示がそのまま出ます）。待てない場合に Ctrl+C で止めても、結果フォルダと zip はできています（後から `jmeter_report.bat -i results\<RUN_ID>` で作成できます）。
- Linux・Git Bash の `run/run_JMX名.sh` はレポートを作成しません（`jmeter_report.bat` は Windows 用のため）。

```properties
# props/STb4_FullPerfCapa_env.properties（generate が書く既定値）
AUTO_REPORT=true
#AUTO_REPORT_TOOL=C:/tools/jmeter_api_tool/jmeter_report.bat
```

### 2. steady 用コンソール（perf_manual で自動起動する、定常稼働の指示用コンソール）の色分け・自動更新・◎ の強調表示

- 元のコンソール（JMeter を実行しているウインドウ）と見分けられるように、背景を濃い青・文字を白にして画面全体を塗り直します（`y` を入力するウインドウを間違えないように）。
- **`STEADY_CONSOLE_REFRESH_SEC`** 秒ごと（既定 10 秒。`props/JMX名_env.properties` で変更。`0` = 自動で書き換えない）に、`r` を入力したときと同じく状況を読み直して画面を書き換えます。入力の途中（`y` を入力して Enter を押す前など）は書き換えを待ち、入力した文字は残ります。`r` + Enter は、これまでどおりすぐに書き換えます。
- 立ち上がりの判定が ◎（`READY_COUNT` 回続けて条件を満たした。既定 3 回）になると、確認の質問のすぐ上に緑の帯で「◎◎◎ 定常稼働へ移行できます」を表示し、状況の「立ち上がりの判定」の行も緑にします。ウインドウのタイトルも「◎ 定常稼働へ移行できます（y で開始）」に変わるため、タスクバーからも分かります。まだ ◎ でない間は `[注意]` を黄色で表示します。
- 待っている間は、画面のクリックで表示（自動更新）が止まらないように、このコンソールの簡易編集モードを無効にします（終わると元に戻します）。
- 自動更新で試験の終了・定常稼働への移行（別のウインドウからの指示など）を読み取った場合は、`r` と同じく知らせて終わります。
- 自動起動でない `run\run_JMX名.bat steady`（手で実行する場合）の表示と動きは変わりません。Linux の GUI 端末に起動する `./run/run_JMX名.sh steady` も変わりません（Git Bash の `.sh` が起動する別コンソールは `.bat` を使うため、色分け・自動更新されます）。

```properties
# props/STb4_FullPerfCapa_env.properties（perf_manual 構成。generate が書く既定値）
STEADY_CONSOLE_REFRESH_SEC=10
```

### 既に生成済みの資材への反映

- `generate` は、既にある `props/`・`run/` のファイルを上書きしません。この版の実行スクリプトにするには、これまでのとおり `run/` を削除してから `generate` し、`props/JMX名_env.properties` には上の設定の行を書き足してください（`props/` を作り直す場合は、接続先などの編集を控えてから削除します）。`AUTO_REPORT` の行が無い場合は `true` と同じ（作成する）、`STEADY_CONSOLE_REFRESH_SEC` の行が無い場合は 10 秒です。前の版で生成した `run/` のスクリプトは、どちらの機能も持ちません。
- 変更したファイル: `jmeter_api_tool.ps1`・`jmeter_api_tool.sh`（SPEC の実行スクリプト `run_ps1`・`run_bat` と env のひな形、利用方法）、生成済みのサンプル `output/stb4`・`output/stb4_manual`（`props/*_env.properties`・`run/run_*.ps1`・`run/run_*.bat`）、`docs/JMeter_Usage_Guide`（.md・.xlsx・_base64.txt）、`tests/test_run_scripts.py`（テスト 4 件の追加と、確認待ちの間に試験が止まった場合のテストの待ち方の修正: 起動後 0.8 秒の固定の待ちを、確認の質問が出るまでの待ちに変更。起動に約 2 秒かかる環境では、変更前のコードでも失敗していました）。`jmeter_report.ps1`・`jmeter_report.bat`・`run/*.sh`・ヘルパーは変更していません。版数は 1.5.0 のままです。

## 修正: Excel レポート（jmeter_report.ps1）の途中で締めた区間の秒数と、比率・符号・小数の基準の表示

- **区間の秒数（perf 構成）**: 区間時刻表（`perf_windows_<RUN_ID>.csv`）の `DURATION_SEC` は、C01 が切り捨てた整数秒です。perf_manual で評価区間の途中に中止の指示を出した場合など、区間の長さに端数があると、集計 CSV が無いときに JTL から再計算する送信量の判定（送信量判定シート）と、ステージ別シートの API 別のスループット・区間別の件/秒を、実際より短い秒数で割っていました（20.9 秒の評価区間に 43 件 → 20 秒で割って 2.15 件/秒・差 +7.5%・NG。実際は 2.06 件/秒・+2.9%・OK）。区間の秒数は `START_MS` / `END_MS`（ミリ秒）から求めます（Z01 の集計 CSV と同じ秒数。ミリ秒の列が無い場合・`DURATION_SEC` が切り捨てた値と合わない場合は、これまでどおり `DURATION_SEC`）。複数 ZIP のマージで区間の秒数を平均するときも、整数に丸めません。
- **集計 CSV の行からの件/秒の復元（小計・総合計の再計算）**: 複数 ZIP のマージなどで小計・総合計を再計算するときに、各行の件/秒を「実績件数 ÷ `WINDOW_SEC`」で復元していました。`WINDOW_SEC` は四捨五入した整数秒のため、端数のある区間（perf_manual の安定待ち（SETTLE）・途中で締めた評価区間）では実際の件/秒とずれていました。復元した値は `ACTUAL_TPS`（小数 4 桁）と一致する場合だけ使い、一致しない場合は `ACTUAL_TPS` を使います（整数秒の区間の結果は変わりません）。
- **比率（%）の表示**: 0 でない比率が、表示の桁で 0 に丸まって「0.000%」「0.0%」「0%」と表示されることがありました（100 万件中 1 件のエラー率 0.0001% → 0.000%。小数 0 桁・1 桁の表示では、0.004% はそのまま表示するのに、それより大きい 0.04% は 0.0% と表示していました）。0 でない値は、0 でない桁が出るまで桁を増やして表示します（0.0001%・0.04%）。
- **符号**: PowerShell 7 では、表示の桁で 0 に丸まる負の値を「-0.0%」「-0.0 ms」と表示していました（Windows PowerShell 5.1 は 0.0%）。変化率は「+0.0%」と表示することもありました。表示の桁で 0 になる値は、符号を付けずに表示します（どちらの PowerShell でも同じ表示）。
- **小数の判定基準の表示**: `-ResponseTimeLimit` に小数を指定した場合の「基準の 80%」（出力項目一覧の説明）を、PowerShell 7 では「2000.2400000000002」のように 2 進数の誤差の桁まで表示していました（`-ResponseTimeLimit 2500.3`）。15 桁で表示します（2000.24）。
- 影響: 区間の長さが整数秒の場合（複数 ZIP のマージでは、さらに各送信元の区間の長さが同じ場合）の集計・判定は変わりません。変わるのは、端数のある区間の件/秒・目標件数・判定（集計 CSV が無い場合・ステージ別シート・複数 ZIP のマージの小計と区間の秒数の平均）と、文章の中の比率・符号・基準の表示です。
- 変更したファイル: `jmeter_report.ps1`（`Format-Num`・`N0`・`N1`・`N2`・`Ms`・`Pc`・`SgnPc`・`Tps`・`Format-Limit`・`Get-PerfWindows`・`Merge-PerfWindows`・`Get-PerfTotal`）、`tests/test_report.py`（テスト 2 件。数値の表示は Windows PowerShell 5.1 と PowerShell 7 の両方で確認）。`jmeter_report.bat`・説明書（`docs/JMeter_Report_Metrics_Guide.xlsx`）・`jmeter_api_tool.*`・生成済みの `output/` は変更していません。

## 追加: 可変ヘッダ CSV のフォルダを実行時に一斉に切り替える（`HEADER_DATA_DIR`）

User-ID などの可変ヘッダ CSV は、`api_definition.xlsx` / `api_definition.csv`（「ヘッダデータ」シート・「入力パターン」の「ヘッダデータファイル」）に書いたパスのファイルを読みます。性能試験の実行時に、そのファイル名はそのまま、フォルダだけを 1 つのパラメータで切り替えられます。

```text
./run/run_JMX名.sh p1 -JHEADER_DATA_DIR=data/user_b
run\run_JMX名.bat p1 -JHEADER_DATA_DIR=data/user_b
```

例: 定義が `data/API03_headers.csv` のとき、`-JHEADER_DATA_DIR=data/user_b` なら `data/user_b/API03_headers.csv` を読みます。`APIxx_HEADER_FILE` と `APIxx_HEADER_FILE_1`～`N` がすべて同じフォルダに切り替わります。相対パスは JMX のフォルダ基準です。`\` と `/` のどちらでも書けます。未指定のときは、これまでどおり定義のパスを読みます。

- 個別の `-JAPIxx_HEADER_FILE` でファイル名を変えた場合も、フォルダは `HEADER_DATA_DIR` に置き換わります（`data/alt/そのファイル名.csv`）。
- ヘッダをボディと同じ CSV に入れている場合は `APIxx_DATA_FILE` のままです（フォルダ切り替えの対象外）。
- 既に配置した `run/` のスクリプトも、追加の JMeter オプションとして `-JHEADER_DATA_DIR=…` を渡せば、作り直した JMX が読む CSV は切り替わります。開始前の「テストデータがありません」の確認も切り替えたフォルダを見るのは、この版で生成した実行スクリプトです（`run/` を作り直す場合は、これまでのとおり `run/` を削除してから generate）。ヘルパー（`run/*_helper.bat`）は差し替え不要です。`EXTRA_ARGS` に `-JHEADER_DATA_DIR=data/user_b` を書けます。
- `check-data` も同じプロパティを見ます（`-JHEADER_DATA_DIR=…` / `-Prop HEADER_DATA_DIR=…`）。
- 実行計画の「API別 送信量とスレッド数」の各 API の次の行に、その API が読む User-ID を表示します（先頭の値とヘッダ CSV のパス。`HEADER_DATA_DIR` で切り替えた後のパスです。ファイルが無い場合はその旨。User-ID 列が無いヘッダ CSV は列名と先頭の値。可変ヘッダ CSV が無い API は「可変ヘッダ CSV なし」）。作り直した `headers.csv` が呼び出されるかは、この行で確認します。

## 修正: check-data のオフライン解析で呼出の順から行を決めない・レポートの度数分布の区間名とスパイクの集計グループの所見

### check-data（`--result-dir` / `-ResultDir` で既存の JTL を解析する場合）

トレース（`data_check_trace.tsv`）の無い JTL では、パターンが 1 つの API の N 回目の呼出を「データの N 行目」とし（API 共通ヘッダ・従来の CSVDataSet も同じ）、デバッグログがある場合もパターンのファイルの全セルの集合との重なりの数でパターンを決めて、同じように行番号を数えていました。その行を「正常に呼び出した行（基準行）」として未呼出行の検査に使っていました。JTL の並びは応答の完了順のため、複数スレッドの実行では、失敗した呼出が別の行に結び付き、実際に失敗した行が基準行に入ることがありました（呼出の順から作った行は「推定」と表示していましたが、検査には実測と同じく使っていました）。

- **パターンの根拠と行の根拠を分けました**（`jmeter_api_tool.sh` の `dc_load_calls` と `jmeter_api_tool.ps1` の `DcEngine.LoadCalls` で同じ。各集計が使ってよい根拠の表を両方のソースのコメントに記載）。

  | 区分 | パターン | 行（基準行・失敗した行） | 実送信結果一覧の「対応根拠」 |
  |---|---|---|---|
  | トレース | トレースの値 | トレースの値 | トレース実測 |
  | デバッグログの行一致 | 送信値がデータ行 1 行だけに一致したパターン | その行（別ファイルのヘッダは、送信値がヘッダの 1 行だけに一致した場合だけ） | デバッグログ照合（行一致） |
  | デバッグログのパターンのみ | 一致した行（2 行以上）がすべて同じパターン | 使わない | デバッグログ照合（パターンのみ・行未特定） |
  | 根拠なし | パターンが 1 つの API は設定のパターン、ほかは不明 | 使わない | 単一パターン（行未特定）／ 特定不能 |

- **デバッグログの照合**: 同一実行のデバッグログ（`debug_requests_<RUN_ID>.txt`）の「項目名=値」「ヘッダ名: 値」を、そのパターンの対応する列（項目名 → 列「API ID_項目名」、ヘッダ名 → ヘッダの列）の値だけと比べ、すべてのパターンのデータ行のうち 1 行だけに一致した場合に、その行を使います。データファイルは 1 ファイル 1 回だけ読み、照合する列の組ごとの索引で探します（全セルの集合は作りません）。値の中の「, 」・`***` に伏せたヘッダ・省略された長い値も扱います。曖昧な一致は 1 行に決めません。
- **行を特定できないファイル**: 判定は「基準行なし（行未特定）」とし、警告「行の特定 0 件（行未特定 N 件）」を出します（呼出の順から行を決めて検査することはしません）。行を特定できない呼出が失敗した場合は、API ごとに 1 件のエラー（ファイル種別「実送信結果」）にします。
- **送信量比率**: パターンが 1 つの API は、行が分からなくても「単一パターン（100.0%・問題なし）」と判定します。複数パターンでパターンが分からない呼出は、これまでどおり「判定不能」です。
- **表示**: 「呼出実績の取得元」に区分ごとの件数（例: `デバッグログ照合 + JTL（result_R1.jtl / debug_requests_R1.txt、行一致 2 件・パターンのみ 1 件・根拠なし 2 件）`）、コンソールに「使用行の根拠」の行（トレース以外の呼出がある場合）を表示します。
- **影響**: トレースもデバッグログも無い JTL のオフライン解析では、未呼出行の検査（文字数・文字種・フォーマット・連番）は行われず、CSV の構造の検査と送信量比率だけになります（警告があるため `--fail-on-error` では終了コード 2）。行の検査には、`check-data` の実送信（トレースを記録）か、デバッグモード（`--debug`）で実行した結果のフォルダを使ってください。トレースを使う解析（実送信）の結果は変わりません。

### jmeter_report.ps1（Excel レポート）

- **度数分布の区間名**: 「0 ～ 100 ms」「100 ～ 200 ms」と、同じ境界の値を隣り合う 2 つの区間の名前に書いていました（件数は「直前の境界を超え、境界以下」）。応答時間は 1 ms 単位の整数のため、2 番目以降の区間名を「101 ～ 200 ms」「201 ～ 300 ms」…「5,001 ～ 10,000 ms」としました（最後は「10,000 ms 超」のまま。件数は変わりません）。応答時間分布シートの表・グラフ・API 別の列名、出力項目一覧と説明書（`docs/JMeter_Report_Metrics_Guide.xlsx` と Base64 文字列）の説明も同じ表記にしました。
- **スパイクの集計グループの所見**: スパイク中の件数が少なく（5 件未満）判定していない集計グループがあるのに、判定した側のグループだけで「すべての集計グループ（…）の API で同時に起きています」と書いていました。すべてのグループを判定できた場合だけ「すべて」「同時」と書き、判定していないグループは名前とスパイク中の件数を分けて書きます。
- **JTL の読み込み**: 失敗した行のスレッド名を、スレッドの集計と同じ 1 か所で、行の長さを確かめて読むようにしました（集計の結果は変わりません）。

### 確認したうえで変更しなかった点

- 周期・スパイク分析の「開始の最大の空白」は、窓（スパイクの 1 秒前～1 秒後・通常の 1 秒）に重なる連続した 2 つの開始の差です。窓の中の差だけにすると、窓より長い JMeter の停止（停止の終わりが窓の外）を検出できず、また 3 秒以上のスパイクの窓と 1 秒の通常の窓で長さの違いによる差が出て、まとめて送信する負荷で停止の誤検出が起きるため、定義は変えていません。
- 「中央値」: 周期・スパイク分析の間隔・再接続の間隔の中央値（偶数件は真ん中の 2 つの平均）は、応答時間のパーセンタイル（位置 = 50 ×（件数 + 1）÷ 100 の補間）と同じ値になります（式は違っても結果は同じ）。「X%tile = 全体の X% がこの値以下」の説明も、レポートで使う 50・75・90・95・99・99.9%tile では件数の X% 以上がその値以下になるため、変えていません。
- JTL の集計の速度: 54 万件の JTL（この PC）で、`Get-Analysis` の 1 件ごとの集計は Windows PowerShell 5.1 で約 6.8 秒（全体 約 38 秒）、PowerShell 7.7 で約 3.0 秒（全体 約 27 秒）で、時間の大半は JTL の読み込み（約 17 秒）です。区間・1 秒ごとの集計は、すべての件数を読んだ後に決まる区間の幅・最初の時刻・API ごとの中央値（遅延の基準）を使うため、読み込み中のチャンクごとには計算できません。C# にする場合は、レポートの作成のたびにコンパイル（0.3～1.2 秒）が加わるため、変更していません。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（check-data の `dc_load_calls`・`dc_analyze_all`・`dc_build_excel`・`dc_print_summary` と C# の `DcEngine`・`Show-DcSummary`）、`jmeter_report.ps1`（`Get-DistLabels`・`Get-SpikeSummary`・`Read-JtlCsv`、出力項目一覧・説明書の説明）、`docs/JMeter_Report_Metrics_Guide.xlsx` / `_base64.txt`（`-Guide` で再出力）、`tests/test_check_data.py`（`RowEvidenceTests`。デバッグログの対応付けのテストのデータは、パターン 2 の行を値で区別できるようにした）、`tests/test_report.py`（度数分布の区間名・判定していない集計グループ・短い失敗行）。生成済みの `output/` は変更していません。

## 追加: パラメータ編集＆ダブルクリック起動用ヘルパー（`run/run_JMX名_helper.bat` / `run/run_JMX名_helper.sh`）

PowerShell や端末でのコマンド手入力による誤入力（オプション・引用符の打ち間違い等）を防ぐため、`perf` / `perf_manual` 構成の `run/` フォルダに起動用ヘルパー **`run/run_JMX名_helper.bat`**（Windows 用）および **`run/run_JMX名_helper.sh`**（Linux / Git Bash 用）を自動生成するようにしました（既存の `run/run_JMX名.bat` / `.ps1` / `.sh` の動作は変わりません）。

- **ファイル内編集＋ダブルクリック／引数なし実行**:
  - ヘルパーファイル上部のパラメータ一覧コメントを参照しつつ、`[EDIT HERE]`（`.sh` は `[編集箇所]`）の変数（`PATTERN`・`OPT_*`・`PROP_*`・`EXTRA_ARGS` 等）を編集・保存するだけで、テスト実行時は **ダブルクリック（`.bat`）または引数なし実行（`./run/run_JMX名_helper.sh`）のみ** で開始できます。
  - Windows 用ヘルパー（`run/run_JMX名_helper.bat`）をひな型に、よく使う `PATTERN`（`p0` / `p1` / `p2` / `p3`）と `PROP_SEND_ONLY`（`API01` / `API02` / `B` / `SF:B`）をあらかじめ設定した **16 種類のプリセットヘルパー（`run/run_JMX名_helper_<PROP_SEND_ONLY>_<PATTERN>.bat`）** もデフォルトで出力します（`p2` のプリセットは `PROP_MONITOR_SEC=60` も設定します。`SF:B` は Windows のファイル名制約によりコロンを除いた `SFB` とし、ファイル内の設定値は `PROP_SEND_ONLY=SF:B` とします。例: `run_STb4_FullPerfCapa_helper_API01_p0.bat`、`run_STb4_FullPerfCapa_helper_SFB_p1.bat`）。
  - ヘルパーファイルを `run/` 内で別名コピー（例: `run_STb4_FullPerfCapa_helper_p1_API01.bat`）すれば、用途別のプリセット起動ファイルをさらに追加して運用できます。
  - パラメータ変更はヘルパーファイル編集で行う運用のため、コマンドライン引数を誤って付けて起動した場合はエラーで停止します（`-h` / `--help` のみ設定内容を確認可能）。
- **Windows PowerShell コンソール起動・終了後コンソール保持・`perf_manual` 自動起動対応**:
  - `run/run_JMX名_helper.bat` は、PowerShell コンソールを起動して作業フォルダを JMX ルートへ移動し、カンマ・コロン・スペース・`&`・`|` 等を含むパラメータも正確にエスケープして `run\run_JMX名.bat` を実行します。
  - エクスプローラからダブルクリックで起動した場合は、`KEEP_CONSOLE=auto`（既定）によりテスト終了後（正常・エラー・中止を問わず）も **PowerShell コンソールを自動で閉じずに開いたまま** 残します（既存の PowerShell / コマンドプロンプトや自動実行から呼んだ場合は通常どおり終了コードを返して戻ります）。
  - 標準入力をリダイレクトしない対話実行のため、`perf_manual` 構成で定常稼働指示待ちになった際の **`steady` 用別コンソール自動起動もそのまま正常に動作** します。また、`PATTERN` に `steady` / `status` / `stop` を指定した起動にも対応しています。

## 追加: Excel レポートの「周期・スパイク分析」シート（約 1 分ごとの悪化など、短い遅延の繰り返しの原因の切り分け）

「通常は 220 ms 程度で安定しているのに、約 1 分ごとに 1,000 ms 程度へ悪化するように見える」といった現象は、(1) 集計・表示の見え方（summariser の 30 秒の区切り、JMeter の HTML レポートや監視の 1 分ごとの集計）、(2) JMeter（負荷をかける側）の接続の作り直し（`httpclient4.time_to_live=60000`）・GC の停止、(3) サーバ側の定期処理（AP サーバの GC・コネクションプールの検査や取得待ち・DB のイベントやロック待ち・オートスケール・監視の収集など）のどれでも起こり得ます。これまでの Excel レポートは時系列を 300 区間以内（1 時間を超える試験では 30～60 秒以上の間隔）で集計するため、1 分程度の周期で起きる 1 秒前後の遅延は平均に埋もれ、ばらつき・突出の判定（99%tile ÷ 中央値 ≧ 5 倍など）にも届かず、問題点として現れませんでした（合成した 70 分・54 万件の JTL で、毎分 0.78 秒の停止が何も検出されないことを確認）。

`jmeter_report.ps1` に、時系列シートの次に **「周期・スパイク分析」シート** を追加しました（standard / perf / 複数 ZIP マージのすべてのレポート）。JTL の各リクエストを **1 秒単位** で集計し、JMeter の結果だけで分かる範囲で、原因の切り分けの手掛かりを示します。

| 内容 | 算出方法・見方 |
|---|---|
| 遅延サンプル | API ごとに、応答時間が「中央値の 2 倍以上 かつ 中央値 + 200 ms 以上」のリクエスト（`-SlowThreshold <ms>` で全 API 共通の基準を指定可）。判定（合格 / 不合格）には使いません |
| スパイク | 遅延サンプルが 3 件以上・その秒の件数の 10% 以上で、偶然では起きにくい件数（スパイク以外の時間の遅延の割合から見込む件数 λ に対して λ + 4√λ + 1 件以上）の秒の連なり。スパイクごとの時刻・継続・間隔・遅延件数・遅延の平均・最大・主な API を一覧にします |
| 周期・時刻 | スパイクの山の間隔から周期（候補の周期の 1～4 倍 ± 5% に間隔の 6 割以上が一致）と、毎分の何秒目に集中するか（時刻の秒ごとの遅延の割合のグラフ）を求めます。時刻に同期した定期処理や、正確に 60 秒ごとに動く処理の手掛かりです |
| 遅延の内訳 | 遅延サンプルと同じ API の通常のリクエストの平均の差（増分）を、接続（Connect）・処理待ち（Latency − Connect）・受信（elapsed − Latency）に分けます。処理待ちが大半ならサーバ側、接続が大半なら接続の確立が原因です |
| 新規接続と JMeter の再接続 | 遅延サンプルの新規接続（Connect > 0）の割合と全体の割合、スレッドごとの再接続の間隔と `httpclient4.time_to_live`（-q / -J のプロパティ。無ければ既定 60,000 ms）を比べます。スパイクの周期が time_to_live に近くても、遅延が新規接続に偏っていなければ「JMeter の再接続はスパイクの原因ではない」と示します |
| JMeter 側の一時停止の兆候 | スパイクの前後で、すべてのスレッドのリクエストの開始が止まった時間（開始の空白）を通常の秒と比べます（送信元・ZIP ごと）。JMeter の GC の停止・CPU 不足の手掛かりです（スレッドの使用率 50% 超の場合は判断しません） |
| 遅延した API・集計グループ | スパイク中とスパイク外の遅延の割合を API・集計グループ（perf 構成の IN / SF など）ごとに比べます。一部のグループだけ遅いなら接続先のサーバ・DB、全グループが同時なら JMeter・ネットワーク・共通の基盤を疑います |
| 1 秒ごとの推移 | スパイクの山が最も多い 10 分間の、1 秒ごとの件数・平均・最大・遅延件数・新規接続（グラフと表） |

- **問題点（サマリー）**: スパイクが 3 回以上（R28 スパイク・周期）、遅延サンプルが新規接続に偏る（R29 接続）、スパイク中にリクエストの開始が止まる（R30 JMeter 側の一時停止）を「注意」として、根拠の数値と推奨される対応（確認の順: JMeter 側の一時停止 → 接続の確立 → サーバ側の処理）を表示します。総合判定（合格 / 要確認 / 不合格）の基準は変わりません。サマリーの「ポイント」にもスパイクの回数・周期・時刻・主な内訳を表示します。
- **集計の粒度の説明**: 時系列シートの説明に「この間隔では短いスパイクは平均に埋もれる」ことを、ログ分析シートの summariser の表に「summariser は時刻の 30 秒の区切りで出力するため、毎分同じ秒の遅延は 1 行おきの最大・平均の悪化として現れる（summariser が遅延の原因ではない）」ことを表示します。HTML レポートの時系列の粒度（`jmeter.reportgenerator.overall_granularity`、既定 60,000 ms）も、周期・スパイク分析シートの所見に示します。
- **説明書・出力項目一覧**: `docs/JMeter_Report_Metrics_Guide.xlsx`（と Base64 文字列）に、シートの内容・基本指標 No.25～29・判定ロジック R28～R30・よくある問題と対策 No.21・用語を追加しました。出力項目一覧（`_Items.xlsx`）にもシートのすべての項目の説明が載ります。
- **JMeter 側（`jmeter_api_tool` が生成する JMX・props・実行スクリプト）は変更していません**: 生成する JTL には、原因の切り分けに必要な `timeStamp`・`elapsed`・`Latency`・`Connect`・`threadName`・`allThreads` が既に記録されています。`httpclient4.time_to_live=60000`・`summariser.interval=30`・`jmeter.reportgenerator.overall_granularity=60000` は JMeter 5.6.3 の既定どおりで、レポートで影響を確かめられます。仮説を検証する場合は、生成物を変えずに次の方法で試せます。
  - JMeter の接続の作り直しを疑う場合: `run\run_JMX名.bat p1 "-Jhttpclient4.time_to_live=300000"`（遅延の間隔が変わるかを周期・スパイク分析で確認）
  - JMeter の GC を疑う場合: 環境変数 `JVM_ARGS=-Xlog:gc*:file=gc.log:time,uptime` を設定してから実行し、スパイクの時刻と GC ログの停止の時刻を比べる
  - HTML レポートを細かい粒度で作り直す場合: `perf_report_cmds_<RUN_ID>.txt` の `jmeter -g` のコマンドに `-Jjmeter.reportgenerator.overall_granularity=1000` を付ける
- **処理速度（PowerShell 7 の大幅な改善）**: この PC の PowerShell 7.7.0 では、.NET のメソッドの呼び出しが 1 回あたり数～数十マイクロ秒かかり（Windows PowerShell 5.1 の 3～15 倍。添字・プロパティの参照は速い）、JTL の読み込みが 5.1 の 10 倍以上遅くなっていました。JTL の読み込みと 1 秒単位の集計で、1 件ごとのメソッドの呼び出し（`List.Add`・`Dictionary.TryGetValue`・`IndexOf`・`[Math]::Floor` など）をやめ（列の値は 65,536 件ずつ配列にためて追加、ラベル・スレッド・応答コードは Hashtable の添字で数える）、Excel の書き出し（行の高さ・折り返しの計算・セルの XML）も高速化しました。集計の結果と Excel の内容は変わりません（変更前後のシートを比べて確認）。54 万件（77.6 MB）の perf 構成の JTL での作成時間は、Windows PowerShell 5.1 が 27.8 秒 → 27.7 秒（シートを 1 つ追加しても同じ）、PowerShell 7.7 が 166.8 秒 → 21.2 秒です（この PC で実測）。
- **修正**: 見出しで threadName を後ろの列に指定した JTL の短い行（threadName の値が無い行）が、名前の無いスレッドグループとして API別統計シートに数えられていた点を修正しました。
- 変更したファイル: `jmeter_report.ps1`（`Get-Analysis` の 1 秒単位の集計、`Get-SpikeAnalysis`・`Get-SpikeSummary`・`Build-SpikeSheet`、問題点 R28～R30、ポイント、時系列・ログ分析・試験情報の説明、説明書・出力項目一覧の説明、`-SlowThreshold`、高速化の `Read-JtlCsv`・`Add-JtlChunk`・`Get-RowHeights`・`Get-SheetXml`・`Get-WrapLines`）、`jmeter_report.bat`（使い方の例）、`docs/JMeter_Report_Metrics_Guide.xlsx` / `_base64.txt`（`-Guide` で再出力）、`docs/JMeter_Perf_Usage_Guide.md` / `.xlsx` / `_base64.txt`（14.11 のシートの表）、`tests/test_report.py`（シートの一覧・新しいテスト 3 件）。`jmeter_api_tool.*`・生成済みの `output/` は変更していません。

```powershell
.\jmeter_report.bat -i output\stb4\results\P1_20261124_100000                      # 周期・スパイク分析シートを含むレポート
.\jmeter_report.bat -i output\stb4\results\P1_20261124_100000 -SlowThreshold 800   # 遅延サンプルの基準を 800 ms に固定
```

## 追加: サーバ分割実行（`SEND_ONLY` の API 単位指定・非対象 API 完全隔離）と複数 ZIP 結果マージレポート（`jmeter_report.bat` / `jmeter_report.ps1`）

`perf` 構成および `perf_manual` 構成において、計測対象 API（販売条件チェック・例表シミュレーション算出）と背景負荷 API（全体／Salesforce API のみ／イントラ API のみ）を別々の負荷実行サーバへ分割して実行できるよう、**全サーバに同一資材（JMX・`props/`・`run/`・`data/` 一式）を配置したまま実行時パラメータ `SEND_ONLY` で制御・完全隔離出力する機能**と、**分散実行サーバごとの結果 ZIP ファイルを統合して単一レポートを作成する機能**を追加しました（既存の `standard` / `perf` / `perf_manual` および `SEND_ONLY` 未指定時の動作は変わりません）。

### 1. API 単位の実行時制御（`SEND_ONLY`）と非対象 API の完全隔離

プロパティ `SEND_ONLY`（コマンド引数 `-JSEND_ONLY=...` または `props/JMX名_env.properties` の `SEND_ONLY=...`）に、従来の負荷区分・集計グループに加えて **API 番号（`API01` / `API02` 等）・API ラベル（`API01_IN_計測_販売条件チェック` 等）** をカンマ区切りで指定できるようになりました（大文字・小文字不問）。

| 指定形式 | 例 | 対象になる API（STb4 の例） |
|---|---|---|
| API 番号（カンマ区切り可） | `-JSEND_ONLY=API01` / `-JSEND_ONLY=API02` | `API01`（販売条件チェック）のみ / `API02`（例表シミュレーション算出）のみ |
| API ラベル | `-JSEND_ONLY=API01_IN_計測_販売条件チェック` | 完全一致する API ラベルのみ |
| 負荷区分 | `-JSEND_ONLY=M` / `-JSEND_ONLY=B` | 計測対象 API すべて（`API01`〜`API02`）/ 背景負荷 API すべて（`API03`〜`API10`） |
| 集計グループ | `-JSEND_ONLY=IN` / `-JSEND_ONLY=SF` / `-JSEND_ONLY=-` | 集計グループが一致する API（`-` は集計グループ空欄） |
| `集計グループ:負荷区分` | `-JSEND_ONLY=SF:B` / `-JSEND_ONLY=IN:B` / `-JSEND_ONLY=IN:M` | 背景の Salesforce API のみ（`API07`〜`API10`）/ 背景のイントラ API のみ（`API03`〜`API06`） |

- **対象 API のみ出力（非対象 API の完全隔離）**:
  - **実行計画（`--plan` / 開始前確認 / `perf_plan_<RUN_ID>.txt`）**: 送信対象に選ばれた API と担当区分（計測のみ／背景のみ）の負荷倍率・スレッド数・想定送信件数だけを表示します（非対象 API の行や「送信しない API（対象外）」一覧は出力しません）。
  - **一時 JMX による ThreadGroup 無効化**: 実行スクリプト（`run/run_JMX名.sh` / `.bat` → `.ps1`）は、JMeter 起動時に元の JMX を書き換えず一時 JMX（`.run_<RUN_ID>__<JMX名>.jmx`）を作成し、非対象 API の `<ThreadGroup>`（および不要な `TG_M00`）を `enabled="false"` にして実行し、終了時（異常終了含む）に自動削除します。
  - **ログ・JTL・エラー詳細・集計 CSV**: 非対象 API のスレッドが一切起動せず、初期化（S00/S01 の CSV 読み込み等）もスキップされるため、`jmeter_<RUN_ID>.log`・`result_<RUN_ID>.jtl`・`error_detail.xml`・`perf_summary_<RUN_ID>.csv`・`perf_minutely_<RUN_ID>.csv`・`perf_report_cmds_<RUN_ID>.txt` のすべてに送信した対象 API の情報・該当する小計区分のみが出力されます。
  - **実行中の監視と立ち上がり確認（`perf` / `perf_manual`）**: `[監視]` のリアルタイム表・負荷倍率表示・定常期間の推移、および `perf_manual` の立ち上がりの推移・`◎/△` 判定・`perf_status_<RUN_ID>.txt`（`SEND_ONLY=` 行を記録し、別端末の `status` / `steady` / `stop` でも担当 API を自動表示）は、すべて自サーバの担当 API のみで計算・表示します。
  - **入力検証**: 条件に一致する API が 0 件の場合や、連続実行モード（`MEAS_MODE=chain`）で計測対象 API の一部だけを対象にした場合は、開始前にエラーで停止します。

```powershell
# Windows 11（perf / perf_manual 共通。全サーバ同一資材で -JSEND_ONLY のみ切替）
# ① 計測対象 API「販売条件チェック」専用サーバ
.\run\run_STb4_FullPerfCapa.bat p1 "-JSEND_ONLY=API01" --plan
.\run\run_STb4_FullPerfCapa.bat p1 "-JSEND_ONLY=API01"

# ② 計測対象 API「例表シミュレーション算出」専用サーバ
.\run\run_STb4_FullPerfCapa.bat p1 "-JSEND_ONLY=API02"

# ③ 背景負荷 API 専用サーバ（全 8 API。API03〜API10 の列挙でも同等）
.\run\run_STb4_FullPerfCapa.bat p1 "-JSEND_ONLY=B"

# ④ 背景負荷の Salesforce API 専用サーバ（API07〜API10）
.\run\run_STb4_FullPerfCapa.bat p1 "-JSEND_ONLY=SF:B"

# ⑤ 背景負荷のイントラ API 専用サーバ（API03〜API06。※ IN ではなく IN:B を指定）
.\run\run_STb4_FullPerfCapa.bat p1 "-JSEND_ONLY=IN:B"

# perf_manual の別コンソール操作（status / steady / stop に -JSEND_ONLY 指定は不要）
.\run\run_STb4_FullPerfCapa.bat status
.\run\run_STb4_FullPerfCapa.bat steady
```

```bash
# RHEL 9.8 / Git Bash（perf / perf_manual 共通）
./run/run_STb4_FullPerfCapa.sh p1 -JSEND_ONLY=API01
./run/run_STb4_FullPerfCapa.sh p1 -JSEND_ONLY=API02
./run/run_STb4_FullPerfCapa.sh p1 -JSEND_ONLY=B
./run/run_STb4_FullPerfCapa.sh p1 -JSEND_ONLY=SF:B
./run/run_STb4_FullPerfCapa.sh p1 -JSEND_ONLY=IN:B
```

### 2. 複数 ZIP 結果マージによる統合 Excel レポート出力（`jmeter_report.bat` / `jmeter_report.ps1`）

各実行サーバで個別に出力された結果 ZIP ファイル（`result_*.jtl`・`jmeter_*.log`・`error_detail.xml`・`perf_*` 等を同梱）を集約し、現在の単一サーバ結果レポートと同一フォーマット（全 10 シート＋出力項目一覧 `_Items.xlsx`）で統合レポートを出力できるようになりました。

- **起動ダイアログでのモード選択（引数なし起動）**:
  - `jmeter_report.bat` を引数なしで起動すると表示される入力選択ダイアログで、**「通常出力（結果フォルダ）」** と **「複数 ZIP マージ出力（分散実行結果の統合）」** をラジオボタンで切り替えられます。
  - 「複数 ZIP マージ出力」を選ぶと、複数の ZIP ファイル（2 件以上）をファイル選択ダイアログから追加（複数同時選択・追加・削除・クリア対応）でき、出力先フォルダを指定して「マージして出力」で統合 Excel レポートを作成します。
- **コマンドライン指定（`-MergeZip` / `-z`）**:
  - `-MergeZip`（エイリアス `-z`）に複数の ZIP パス（カンマ区切りまたは配列）を指定すると、ダイアログを出さずにバッチ実行できます（既定ファイル名: `JMeter_Report_Merged_<RUN_ID>_<件数>zips.xlsx` および `_Items.xlsx`）。
- **マージ処理の内容**:
  - 各 ZIP をパス検証（Zip-Slip 防止）付きで安全に一時展開し、JTL（CSV / TSV / XML）・`jmeter_*.log`（UTF-8 / CP932 自動判別、PowerShell 5.1 / 7 両対応）・`error_detail.xml`・`api_result.log`・`perf_plan`・`perf_windows`・`perf_summary`・`perf_minutely`・`perf_report_cmds`・`statistics.json` をすべて統合します。
  - 一時 JMX 名（`.run_<RUN_ID>__<JMX名>.jmx`）がログに含まれる場合は元の JMX 名へ自動復元します。
  - 時系列シート・サマリーの同時スレッド数はサーバ単位に集計して合算し、`perf_summary` の小計行（`SUB_M` / `SUB_B_IN` / `SUB_B_SF` / `SUB_B` / `CONT_*` / `TOTAL`）を再集計し、区間の件数が集計 CSV と一致する場合にパーセンタイル（P50 / P90 / P95 / P99）を統合 JTL から再計算します。
  - 「試験情報」シートには **「マージ元 ZIP 一覧」** を追記し、どのサーバの ZIP を統合したかを追跡できます。

```powershell
# GUI ダイアログ起動（「通常出力」または「複数 ZIP マージ出力」を選択）
.\jmeter_report.bat

# CLI で 3 サーバ（API01 / API02 / 背景 B）の結果 ZIP をマージして統合レポート出力
.\jmeter_report.bat -MergeZip "C:\results\srv1_api01.zip,C:\results\srv2_api02.zip,C:\results\srv3_bg.zip" -o C:\reports

# CLI で 4 サーバ（API01 / API02 / 背景 IN:B / 背景 SF:B）の結果 ZIP をマージ＋Base64 出力
.\jmeter_report.bat -z "srv1_api01.zip,srv2_api02.zip,srv3_in_bg.zip,srv4_sf_bg.zip" -o C:\reports\STb4_Merged.xlsx -Base64
```

### 3. 実画面ビジュアルガイドの追加（`docs/JMeter_Perf_Execution_Visual_Guide.xlsx`）

`docs/JMeter_Perf_Execution_Visual_Guide.xlsx`（および `docs/JMeter_Perf_Execution_Visual_Guide_base64.txt`）に、上記 5 つのサーバ分割起動手順を **PowerShell 実画面付き（各 3 画面＋D 列コピー用コマンド欄）** で新規シート 18〜22 として追加しました。

- `18.分割_計測API_販売条件チェック`（`-JSEND_ONLY=API01`）
- `19.分割_計測API_例表シミュレーション`（`-JSEND_ONLY=API02`）
- `20.分割_背景負荷API(全8件)`（`-JSEND_ONLY=B` ＆ 3 サーバ ZIP マージ実画面）
- `21.分割_背景負荷_Salesforceのみ`（`-JSEND_ONLY=SF:B`）
- `22.分割_背景負荷_イントラAPIのみ`（`-JSEND_ONLY=IN:B`）

## 追加: 定常移行後の監視表示を JMeter CLI 標準サマリーのみに切り替える設定（`STEADY_SUMMARY_ONLY` / `--steady-summary-only`）

`perf` 構成および `perf_manual` 構成で、定常状態（`perf_manual` は定常稼働）へ移行した後のコンソール画面描画負荷を抑えたい場合に、**従来の JMeter CLI 標準サマリー表示（`summary +` / `summary =`）のみ**へ切り替えられる設定 **`STEADY_SUMMARY_ONLY`**（実行スクリプトのオプション **`--steady-summary-only`** / 環境変数 **`PERF_STEADY_SUMMARY_ONLY=1`**）を追加しました。

- **既定（`STEADY_SUMMARY_ONLY=false`）**: 従来どおり、JMeter のサマリー表示に続けて `[監視]` の拡張表示（API 別の Active スレッド数・送信量・定常期間の推移）を行います。
- **有効時（`--steady-summary-only` / `PERF_STEADY_SUMMARY_ONLY=1` / `-JSTEADY_SUMMARY_ONLY=true` / `props/JMX名_env.properties` の `STEADY_SUMMARY_ONLY=true`）**:
  - **`perf` 構成**: Ramp-Up 中の `[監視]` 定期表示・`●` 全スレッド起動・`★` 定常状態移行（未確認のまま評価区間に入った場合は評価区間開始）までは通常どおり表示し、定常移行後はコンソールへの `[監視]` 拡張表示・中間出来事・実行スクリプトの `[進捗] [実行中]` を抑止して **JMeter CLI 標準のサマリー表示のみ**にします。
  - **`perf_manual` 構成**: 立ち上げ中の `[監視]`（立ち上がりの推移・判定・`◎`）と `steady` 指示による `★` 定常稼働移行（Ramp-Up 中に早期 `steady` した場合は評価区間 `◆` 開始時）までは通常どおり表示し、定常稼働移行後はコンソールを **JMeter CLI 標準のサマリー表示のみ**に切り替えます。
  - **維持される出力**: `jmeter.log` への `PERF 監視` 出来事記録・負荷制御（C01）・集計 CSV（`perf_summary` / `perf_minutely`）・HTML レポート・全区間終了時の `■`（および `stop` 時の `■`）・`[終了処理 1/4～4/4]`・`[完了]` バナーは通常どおり出力されます。
  - **優先順位と入力チェック**: `true` / `false`（大文字・小文字不問、`1`/`0`・`on`/`off`・`yes`/`no` も可）以外を指定すると開始前に `[入力エラー]` で停止します。`--steady-summary-only` と `-JSTEADY_SUMMARY_ONLY=false` を併用した場合は明示的な `-J` が優先されます。前の版で生成した JMX で指定した場合は開始前にエラーで案内します。

```bash
# RHEL 9.8 / Git Bash（perf / perf_manual 共通）
./run/run_STb4_FullPerfCapa.sh p1 --steady-summary-only
./run/run_STb4_FullPerfCapa.sh p2 -JSTEADY_SUMMARY_ONLY=true
PERF_STEADY_SUMMARY_ONLY=1 ./run/run_STb4_FullPerfCapa.sh p2 --yes
```

```powershell
# Windows 11（perf / perf_manual 共通）
.\run\run_STb4_FullPerfCapa.bat p1 --steady-summary-only
.\run\run_STb4_FullPerfCapa.bat p2 '-JSTEADY_SUMMARY_ONLY=true'
```

- あわせて、生成される `run/run_JMX名.ps1` の先頭に UTF-8 BOM が二重付与されていた不具合を修正し、単一 UTF-8 BOM で Windows PowerShell 5.1 から確実に起動できるよう改善しました（回帰テスト追加済み）。

## 改善: 実行安定化・進捗表示・`perf_manual` 別コンソール自動起動・CSV 分布分析

- **実行スクリプトの安定化・進捗表示（`perf` / `perf_manual` 共通）**:
  - 既定の 4GB ヒープ適用時に OS の空きメモリが少ない場合は自動で縮小調整して案内します。
  - Windows コンソール実行中はクリックによる一時停止を防ぐため簡易編集モード（QuickEdit）を自動で無効化します。
  - 実行中および終了処理中に `[進捗] [実行中]`（`STEADY_SUMMARY_ONLY` 適用後の定常時は抑止）・`[終了処理 1/4～4/4]`（環境変数 `PERF_PROGRESS_SEC`、既定 10 秒）を表示し、全区間終了時は低頻度 API のタイマー待機を即時起床（`perf-end-wakeup`）して速やかに終了処理へ移行します。
  - `OutOfMemoryError` や HTML レポート生成失敗を自動検知し、正常終了時は `[完了] すべての処理が正常に終了しました（終了コード 0）。このコンソールは閉じて大丈夫です。` バナーを表示します。
- **`perf_manual` 構成の運用性向上**:
  - 立ち上げ起動時に `steady` 操作用の別コンソールを自動起動します（抑止する場合は `--no-steady-console` または `PERF_NO_STEADY_CONSOLE=1`）。
  - `steady` の対話確認中に `r` を入力して最新状況を再読込できます。また待機中の予期せぬ終了時のやり直し警告や `on_sample_error` 警告を追加しました。
- **`jmeter_csv_editor.bat` のデータ分析機能（`-Analyze`）**:
  - `-AutoAdd` / `-UpdateColumn` に加え、フォルダ内 CSV の値分布・重複を分析して Excel 出力できる `-Analyze` を追加しました。

## 追加: 入力データ・入力ヘッダファイルの全行チェック（`check-data`）

入力データファイル・入力ヘッダファイルに大量の行を追加した場合、性能試験の前に全レコードを実送信して問題がないか確認するのは現実的ではありません。新しいサブコマンド **`check-data`** は、各 API に対して数件（既定 5 件、`--calls auto` / `-Calls auto` で送信量比率の統計判定に必要な最小件数を自動算出）のサンプル API 呼び出しのみを JMeter 5.6.3 で実行し、**問題なく API が発行された呼び出し行を基準として、残りの未呼出の全行に乖離がないかを一括検査**し、結果を **Excel（`.xlsx`）** に出力します（元の JMX は変更しません。既存の JMeter 結果フォルダを対象に `--result-dir` / `-ResultDir` でオフライン解析することも可能です）。

```bash
# RHEL 9.8: 各 API を 5 件ずつサンプル送信し、残りの全行をチェックして Excel に出力
./jmeter_api_tool.sh check-data -t output/stb4/STb4_FullPerfCapa.jmx --calls 5

# 複数パターンを持つ API で、送信量比率の統計判定に必要な最小件数を自動設定して実行
./jmeter_api_tool.sh check-data -t output/api_test.jmx --calls auto -o output/data_check.xlsx --base64 --fail-on-error

# 既存の JMeter 実行結果フォルダを使ってオフラインで全行チェック・送信量比率検定を実行
./jmeter_api_tool.sh check-data -t output/stb4/STb4_FullPerfCapa.jmx --result-dir output/stb4/results/P0_20261124_100000
```

```powershell
# Windows 11
.\jmeter_api_tool.bat check-data -t output\stb4\STb4_FullPerfCapa.jmx -Calls 5
.\jmeter_api_tool.bat check-data -t output\api_test.jmx -Calls auto -o output\data_check.xlsx -Base64 -FailOnError
.\jmeter_api_tool.bat check-data -t output\stb4\STb4_FullPerfCapa.jmx -ResultDir output\stb4\results\P0_20261124_100000
```

- **全行チェックの観点（未呼出行 vs 正常呼出行の基準）**:
  - **CSV 構造・文字コード**: UTF-8（不正文字コード・バイナリ）、空行、閉じていない引用符、列数不一致、HTTP ヘッダ値への改行混入（全行検査）
  - **文字数**: 基準行の固定長／文字数範囲・空欄有無との乖離（前後空白の除去提案、ゼロ埋めなし連番の自然な桁増加は誤検知しない）
  - **文字種**: 基準行の文字種集合（半角/全角英数記号・ひらがな・全角/半角カタカナ・漢字・空白・制御文字）との乖離を検出し、全角→半角・半角カナ→全角カナ・大文字/小文字統一などの具体的な修正推奨値を提示
  - **データフォーマット**: JSON（構文・ルート型・必須キー欠落・余剰キー・型不一致・各リーフ項目の 4 観点検査）・XML・UUID・日付/日時（実在日付のカレンダー検証）・時刻・URL・メール・郵便番号・電話番号・真偽値・数値・固定パターン骨格との乖離
  - **連番状態**: 基準行から接頭辞・接尾辞・増分・ゼロ埋め桁数を自動検出し、全行の欠番・重複・逆転・単独逸脱・ゼロ埋め桁数不一致・パターン逸脱を検出して期待連番値を提示（日付・時刻・UUID・小数列は連番誤検知から除外）
- **基準行（オフライン解析）**: 既存の結果フォルダを解析する場合、基準行にするのは、どの行を送ったかが記録で分かる呼出の行だけです（`data_check_trace.tsv` のトレース、または同一実行のデバッグログの送信値がデータ行 1 行だけに一致した呼出）。JTL の呼出の順から行は決めません（JTL は応答の完了順のため）。行を特定できないファイルは「基準行なし（行未特定）」の警告になります（冒頭の「修正: check-data のオフライン解析で呼出の順から行を決めない」）。
- **送信量比率チェック**では、すべての呼び出しでパターンを特定でき、有効なパターンが 2 つ以上あり、各パターンの期待度数が基準（既定は 5 件以上）を満たす場合に、ピアソンのカイ二乗適合度検定を行います。既定の有意水準は 0.05 です。「問題なし（有意な差なし）」は、今回のデータから設定比率との差を統計的に確認できなかったことを示します。検定に必要な件数が不足した場合はサマリーに明記し、必要最小件数と参考値を表示します。期待件数は小数第 3 位まで表示し、4.998 件と 5 件を区別します。有意な差や比率 0.0% のパターンの送信が見つかった場合は、対象と修正方法を表示します。小さな正の p 値や有意水準は、ゼロと区別できるように指数表記も使います。
- **Excel レポートの書式と構成**: Excel インストール・外部モジュール不要。全セル **Meiryo UI** フォント・モノトーン基調（本文色 濃いグレー `#333333`・アクセント ミッドナイトネイビー `#1A2B4C`・警告/注意文字色 バーガンディ `#800020`・グリッド線非表示・列幅/折り返し行高自動調整・ウィンドウ枠固定・オートフィルタ・印刷タイトル）で、**サマリー** / **問題行・変更推奨一覧** / **送信量比率チェック** / **列プロファイル詳細** / **実送信結果一覧** の 5 シートを出力します。
- **両 OS・全構成対応**: RHEL 版（`jmeter_api_tool.sh` / Python 3.6+）・Windows 版（`jmeter_api_tool.ps1` / C# 5.0 エンジン内蔵）で同一の判定規則・統計計算・Excel XML を出力し、`standard`・`perf`・`perf_manual`・従来 `CSVDataSet` のすべての JMX に対応します。

## 修正: v1.5.0（応答時間の分布の溢れ・デバッグログの認可情報・トークンのファイルの入れ替え・Windows 用手順の `~\`・PowerShell 版の追加引数）

読み取りレビュー（2026-11-22）で見つかった不具合を修正し、版数を **1.5.0** にしました（`jmeter_api_tool.sh` / `.ps1` の先頭のコメント・`TOOL_VERSION` / `$script:ToolVersion`・共通データ SPEC の `tool.version`。生成する JMX・実行スクリプト・手順書・`docs/JMeter_Usage_Guide.md` の版の表記も 1.5.0）。

- **応答時間の分布の件数（perf / perf_manual の集計 CSV の P50～P99）**: L01 は応答時間の区分（0～9,999ms は 1ms 刻み・10,000～59,999ms は 10ms 刻み・60,000ms 以上の 15,001 区分）ごとの件数を `int` で数えていたため、応答時間がそろった API で 1 つの区分に 2,147,483,647 件を超えて集まると負になり、P50 / P90 / P95 / P99 と小計・合計の行の分布が黙って壊れていました（件数は `long` のため正しく、件数とパーセンタイルが食い違う）。区分ごとの件数を `long` にしました（L01 の配列と加算、Z01 のパーセンタイルの計算と小計・合計の行の足し合わせ）。区分の数・刻み・60 秒以上を 60,000ms とする扱い・百分位の順位（件数 n に対し ceil(p/100×n) 番目）は変わりません（集計のセル 1 つあたりのメモリは約 60KB → 約 120KB）。
- **デバッグログ（`--debug`）の認可情報**: リクエストヘッダを値ごと書いていたため、アクセストークン読込が付けた `Authorization: Bearer …`・Cookie・API キーが、平文で `debug_requests_<RUN_ID>.txt`（結果フォルダの zip にも入る）に残っていました。`Authorization`・`Proxy-Authorization`・`Cookie`・`Set-Cookie`・`API-Key`・`X-Api-Key`（大文字・小文字は区別しない）と、名前に `token`・`secret`・`password`・`authorization`・`api-key` を含むヘッダは、ヘッダ名だけを残して値を `***` にします。URL の userinfo（`https://user:pass@host`）も `***` にします。リクエストボディ・クエリ・エラーの内容は、値の確認のためこれまでどおり書きます（業務データは残ります）。マスクする前の値は、ログにも書きません。
- **アクセストークンのファイルが一時的に無い・空**: 読み込みの例外のときだけ前回のトークンを使い、ファイルが無い・空のときはトークンを空にしていたため、トークンの更新でファイルを削除して作り直す間や `*.token` を入れ替える間に、空の `Authorization: Bearer` を送っていました。同じファイル（フォルダ + ファイル名）から前回読み込んだトークンがあれば、ファイルが無い・空・読み込みの例外のいずれでも前回のトークンを使い、次の API で読み直します（`*.token` で一致するファイルが無い間も同じ）。新しい内容を読めたら、次の API から切り替わります。一度も読み込めていない場合だけ空にします（警告はこれまでどおり。前回のトークンを使う間の警告は、同じ状態につき 1 回）。ほかのファイルのトークンと混ざらないことは変わりません。
- **Windows 用手順（`JMX名_windows_cmd.txt`）の `~\`**: `ACCESS_TOKEN_DIR=~/tokens` のような `~/` で始まるパスを「JMX のフォルダの外」に分け、「`~\` は実行ユーザーのホームへ配置します」と案内していました（手順どおりに置くと、JMeter は JMX のフォルダの下を読むため、トークンが見つからない）。`~/` は JMX のフォルダです（アクセストークン読込・デバッグログ・`RESULT_DIR` の解決と同じ）。Linux 用手順と同じく、`~/` を除いた残りを JMX のフォルダからの相対パス（例: `tokens`）として扱い、ZIP の指定（`Compress-Archive`）に入れます。`~/` を除いた後が絶対パス・UNC・`..` を含む場合は、これまでどおり JMX のフォルダの外として案内します（案内の文は「`~\` は JMX のフォルダを表します」）。Python / PowerShell / bash の出力は同じです。
- **PowerShell 版の run の `-ExtraArgs`・環境変数 `JVM_ARGS`**: 空白で単純に区切っていたため、`-ExtraArgs '-JFOO="C:\Program Files\x"'` のような空白を含む値が、別々の引数として JMeter・Java に渡っていました。`"` または `'` で囲んだ部分は空白で区切らず、引用符を除いて 1 つの引数にします（`\` はそのままの文字）。閉じていない引用符は、JMeter を起動する前にエラー（終了コード 1）にします。引用符の無い指定・空の指定は、これまでどおりです。bash 版の run（`--` 以降をそのまま渡す）は変わりません。
- **既に生成した一式への反映**: JMX を generate し直します（アクセストークン読込・L01・D01・Z01 は JMX に入ります）。Windows 用手順は generate のたびに作り直します。実行スクリプト・`props/` は既にあれば上書きしないため、版の表記だけが 1.4.0 のまま残ります（動きは変わりません）。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（共通データ SPEC の `scripts.access_token`・`perf.scripts.agg`（L01）・`perf.scripts.debug`（D01）・`perf.scripts.teardown`（Z01）・`perf.windows_cmd.bundle_outside`・利用方法・`tool.version`。Python の `perf_cmd_files` / `win_perf_text` と PowerShell の `Get-PerfCmdFiles` / `Get-WinPerfText`。PowerShell の `Split-ArgumentText`（追加）・`Invoke-Run`・`Test-DirectJMeterAliasValid`・使い方の表示）、`output/`・`output/stb4/`・`output/stb4_manual/`（JMX・手順書・`props/`・`run/`・`warmup/`）、`input/api_definition.xlsx`（と Base64 文字列）、`docs/JMeter_Usage_Guide.md` / `.xlsx`（と Base64 文字列）、`docs/JMeter_Perf_Usage_Guide.md` / `.xlsx`（7.6・14.12。と Base64 文字列）、`tests/`（下記「テスト」）。

## 追加: 定常期間の [監視] の表示に「定常期間の推移」（API 別の Active スレッド数・動作中の API の数）

perf / perf_manual 構成の実行中のコンソールの `[監視]` の表示は、定常期間（Ramp-Up の後）には、その時点の API 別の表（Active / 計画 / 起動待ち / 終了…）だけを表示していました（API 別の Active スレッド数の推移は、perf_manual の立ち上げの間だけ）。定常期間にも、スレッドグループ（API）ごとの Active スレッド数で動作中の API の数を判断できるよう、定期の表示（`MONITOR_SEC` 秒ごと。既定 30 秒）に **「定常期間の推移」** の表を加えました。API ごとの Active スレッド数と、**動作中の API の数**（Active が 1 以上の API の数）を、直近 6 回分並べて表示します。summary の行の `Active:` は全スレッドグループの合計のため、定常期間に動作している API がいくつあるか・どの API のスレッドがどの回から減ったかを、この表で確かめられます。

```text
summary +   3963 in 00:00:30 =  132.1/s Avg:    25 Min:     9 Max:   118 Err:     0 (0.00%) Active: 483 Started: 483 Finished: 0
[監視] 10:42:32  経過 0:42:30 / 1:10:00  ステージ1 EVAL: 定常状態・評価区間 ～11:10:02（あと 0:27:30）
       負荷倍率 計測 1.000・背景 1.000 ／ 動作中の API 10 / 10 ／ Active スレッド 483 / 483（API 482 / 482 ＋ 負荷倍率コントローラ 1。起動待ち 0・終了 0）
       直近 30 秒: 送信 132.03 件/s（目標 132.10 件/s の 99.9%）／ エラー 0 件 ／ 平均応答 25 ms
  API    区分  グループ  Active /  計画  起動待ち   終了  状態            送信 件/s   目標 件/s  達成率  エラー  平均 ms  名前
  API01  計測  IN           220 /   220         0      0  動作中             61.100      61.111    100%       0       25  販売条件チェック
  …
  --- 定常期間の推移（30 秒ごとの直近 6 回。左が古く、右端が今回 ／ Active = スレッドグループの動作中のスレッド数（summary の行の Active: と同じ数え方）／ …） ---
  API     計画   Active の推移                    達成率の推移                     平均 ms の推移                      使用率  状態
  API01    220   220  220  220  220  220  220    100%  99% 100% 101% 100% 100%       25    25    26    25    25    25      1%  動作中
  API06      2     2    2    2    2    2    2       -    -    -    -    -    -       31     -    31     -    32    31      0%  動作中
  …
  合計     482   482  482  482  482  482  482    100%  99% 100% 101% 100% 100%       25    25    26    25    26    25      1%
  動作中の API    10   10   10   10   10   10   （送信する API 10 件）
```

- **表示する時期**: perf 構成は最初の Ramp-Up の後（安定待ち SETTLE・評価区間 EVAL と、P3 の段階間 Ramp-Up TRANS）、perf_manual 構成は定常稼働の指示を受け付けた後（立ち上がりの推移・判定の代わりに表示）です。値は定常期間に入ってからのもので、定期の表示のたびに 1 回分ずつ加わります（左が古く、右端が今回。7 回目からは古いものから消えます）。Ramp-Up の間（perf）・立ち上げの間（perf_manual）の表示は変わりません。
- **API ごとの行**: 計画のスレッド数と、Active スレッド数（スレッドグループの動作中のスレッド数。summary の `Active:` と同じ数え方。連続実行モードの API は M00 の値）・達成率（送信 ÷ 目標。目標の件数が 20 件未満は `-`）・平均応答時間の推移、今回の使用率（スレッドが応答を待っていた割合）と状態（動作中 / 一部終了 / 終了。`*` = 送信間隔が長いための正常な終了。スレッドが動作中なのに、今回の目標の件数が 3 件以上で応答が 0 件の場合は `・送信なし`）。
- **合計の行・動作中の API の行**: Active スレッド数の合計（summary の `Active:` から負荷倍率コントローラの 1 を除いた数）・全体の達成率・平均応答時間の推移と、Active が 1 以上の API の数の推移（Active が 0 になった API は、行の右に番号を表示）。例えば API04 のスレッドが途中で終わると、API04 の行は `10   10   10    6    0    0`（状態 = 終了）、動作中の API の行は `10   10   10   10    9    9` のようになり、減った回が分かります（予定より早い終了は、これまでどおり `[警告]` も表示します）。
- perf_manual の `status` / `steady` が表示する「最新の [監視] の表示」（`perf_status_<RUN_ID>.txt`）と、jmeter.log の「監視」の行にも含みます。行数が増えるため、長時間の試験では `MONITOR_SEC` を 60～300 秒にすると、コンソールの行数を減らせます。
- 負荷の制御（C01）・集計 CSV・実行スクリプト・`props/` は変わりません（C02 は表示だけの要素です。表示に失敗した場合も、これまでどおり警告を 1 回だけ出して試験を続けます）。
- **既に生成した一式への反映**: JMX は generate のたびに作り直すため、generate し直すと表示します（実行スクリプト・`props/` を作り直す必要はありません）。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（共通データ SPEC の perf / perf_manual の C02 のスクリプトと要素のコメント、Linux / Windows 用手順書、利用方法）、`output/stb4/`・`output/stb4_manual/`（JMX・手順書）、`docs/JMeter_Usage_Guide.md` / `.xlsx`（と Base64 文字列）、`docs/JMeter_Perf_Usage_Guide.md` / `.xlsx`（13.2・13.8 ほか。と Base64 文字列）、`tests/`（下記「テスト」）。

## 修正: perf_manual で試験を途中で終えたときに、最後のサンプルが区間の外（END）になることがある

perf_manual 構成で、中止の指示（`stop`）・定常稼働の指示を待つ上限（`STARTUP_WAIT_SEC`）の超過で試験を終えたとき、まれに（負荷の高いときに起きやすい）、終わり際に送信を始めた数件のサンプルが JTL の `PHASE` = `END`（区間の外）になり、集計 CSV（`perf_summary_<RUN_ID>.csv`）の件数に入らない（JTL の行数と合わない）ことがありました。

- **原因**: C01 は区間をその時刻で締めてから停止を指示しますが、その間に区間時刻表・実行状況のファイルの出力をはさんでいました。また、JMeter は停止の指示を別のスレッドで各スレッドに伝えます（`askThreadsToStop` は指示を出すとすぐに戻ります）。このため、区間を締めてから停止がスレッドに届くまでの間に、定スループットタイマーの待ちが明けたスレッドが送信を始め、そのサンプルが最後の区間の終わりより後になっていました（停止が届いた後は、JMeter はタイマーの待ちの後に送信しません）。
- **修正**: C01 は、区間を締めた時刻を内部プロパティ `PERF_SCHED_CUT` に置き、停止の指示をファイルの出力より先に行います。集計タグ（T01）は、`PERF_SCHED_CUT` がある場合、締めた後 10 秒までに送信を始めたサンプルを最後の区間（SETTLE など）に数えます（それより後は、これまでどおり `END`）。予定どおりの終わり方と、perf 構成の動きは変わりません（`PERF_SCHED_CUT` を置かないため）。
- **既に生成した一式への反映**: JMX を generate し直します（実行スクリプト・`props/` は変わりません）。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（共通データ SPEC の perf_manual の C01・共通の T01）、`output/stb4/`・`output/stb4_manual/`（JMX）、`docs/JMeter_Perf_Usage_Guide.md` / `.xlsx`（7.9 内部プロパティ。と Base64 文字列）、`tests/`（下記「テスト」）。

## 追加: 可変ヘッダの値の連番（「ヘッダデータ」「入力パターン」の指定文字列・開始番号・終了番号）

「ヘッダデータ」シートと「入力パターン」シート（CSV 定義の場合は `入力ファイル名_headers.csv` / `_patterns.csv`）に、任意の列 **「指定文字列」「開始番号」「終了番号」** を追加しました。User-ID などの可変ヘッダの値を、generate が CSV を作るときに **「指定文字列 + 開始番号～終了番号」の連番** で書き出します（例: `USER` / `0001` / `1000` → `USER0001`～`USER1000` の 1,000 行）。

| シート | 連番を書く CSV と列 | 記入例 |
|---|---|---|
| ヘッダデータ | その行のヘッダ名の列（API のヘッダ CSV = その行のデータファイル。入力パターンのヘッダデータファイルの CSV にも同じ連番を書きます） | `1 / User-ID / data/API01_headers.csv / USER / 0001 / 0010` |
| 入力パターン | そのパターンのヘッダデータファイルの CSV の、先頭の可変ヘッダ（ヘッダデータシートで同じ No の最初の行のヘッダ名）の列。ヘッダデータファイルを記入したパターンだけに書けます | `1 / 33.3 / data/API01_pattern1.csv / data/API01_pattern1_headers.csv / USER / 0001 / 0100`<br>`1 / 66.7 / data/API01_pattern2.csv / data/API01_pattern2.csv / USER / 0101 / 0300` |

- **値の作り方**: 開始番号を `0001` のように 0 から書くと、その桁数にそろえて 0 で埋めます（`1` と書くと埋めません。`1`～`10` → `1`, `2`, …, `10`）。指定文字列は省略できます（数字だけの連番）。CSV の行数は 終了番号 − 開始番号 + 1（**100,000 行まで**。共通データ SPEC の `api_data.seq_max`）です。
- **CSV の内容**: 1 行目 = ヘッダ名、2 行目以降 = 連番の値です。同じ CSV のほかの可変ヘッダ（連番を指定しない列）は API一覧の値を各行に書き、連番を複数指定する場合は件数をそろえます（違う場合は生成エラー）。入力パターンのヘッダデータファイルをデータファイルと同じ CSV にした場合は、ボディの初期値を各行にくり返して書きます（ボディのひな形が複数行の場合は、その行を順にくり返します）。
- **既にある CSV**: 従来どおり変更しません（`-f` / `-Force` でも同じ）。行数・先頭の値が指定と違う場合は `[WARN] APIxx: 既にある CSV は変更しません。行数（1 行）・先頭の値が連番の指定（100 行: User-ID: U00001～U00100）と違います（指定どおりに作り直す場合は、CSV を削除してから generate してください）: パス` を表示します。CSV を作ったときは `[INFO] API データ CSV を作成しました: パス（連番 100 行: User-ID: U00001～U00100）` と表示します。
- **入力の誤り**（生成エラー。どの CSV も作る前に止めます）: 開始番号・終了番号の片方だけ・指定文字列だけの記入、半角数字以外（全角数字・負の数）・19 桁以上、開始番号 ＞ 終了番号、件数が 100,000 を超える、指定文字列の改行・タブなどの制御文字、ヘッダデータファイルが空欄のパターンへの記入。
- 実行時の動き（CSV を上から順に読み、最終行の次は先頭に戻る）と、JMX の読み込み処理・`props/`・実行スクリプトは変わりません。これらの列の無い従来のシート・CSV もそのまま読み込めます。
- **記入例**: テンプレート（`input/api_definition.xlsx` / `_headers.csv`）のヘッダデータの No 1 に `USER / 0001 / 0010`（→ `output/data/API01_headers.csv` の 10 行）、入力パターンの `#例` の行に連番の書き方を入れました。STb4 の記入例（`input/stb4/api_definition_stb4.xlsx` / `_headers.csv` / `_patterns.csv`）は、背景負荷 API 8 件の User-ID をヘッダデータシートの連番（`U` / `00001` / `00100` → `U00001`～`U00100`）、計測対象 API 2 件を入力パターンのヘッダデータファイルの連番（M01: `data/M01_hanbai_joken_check_headers.csv` に `U10001`～`U11000`、M02: `data/M02_reihyo_simulation_headers.csv` に `U20001`～`U21000`）で作る設定例にしました。`output/stb4/`・`output/stb4_manual/` の `data/`・JMX・`props/`・手順書も作り直しています（計測対象 API の `API01_HEADER_FILE` / `API02_HEADER_FILE` は、パターンのヘッダデータファイルを指します）。
- **既に生成した一式への反映**: ヘッダの CSV は既にあれば変わらないため、連番にする CSV（例: `data/API03_headers.csv`）を削除してから generate します。STb4 の計測対象 API のようにヘッダデータファイルを新しく使う場合、既にある `props/JMX名_env.properties` の `APIxx_HEADER_FILE` は自動では変わらないので、手で書き換えるか、props/ のファイルを削除して作り直します（`-f` / `-Force` でも作り直せます）。
- **PowerShell 版の速度**: 連番で作る数万行の CSV でも generate が遅くならないよう、PowerShell 版の CSV の作成と、既にあるデータファイルの形式の確認（引用符の無い行）を速くしました（この PC で 10 万行の CSV 2 つの場合、約 40 秒 → 約 5 秒。確認の結果は変わりません）。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（ヘッダデータ・入力パターンの読み込み、連番の CSV の作成と既存の CSV の確認、共通データ SPEC の `api_data`（列・記入例・上限 `seq_max`）・記入方法と利用方法）、`input/api_definition.xlsx` / `_headers.csv` / `_patterns.csv`（列と記入例。と Base64 文字列）、`input/stb4/api_definition_stb4.xlsx` / `_headers.csv` / `_patterns.csv`（設定例。と Base64 文字列）、`output/data/API01_headers.csv`、`output/stb4/`・`output/stb4_manual/`、`docs/JMeter_Usage_Guide.md` / `.xlsx`（と Base64 文字列）・`docs/JMeter_Perf_Usage_Guide.md`、`tests/test_api_data.py`（下記「テスト」）。

## 追加: 性能試験の前のウォームアップを実行スクリプトから実行（perf / perf_manual）

perf / perf_manual 構成の実行スクリプト（`run/run_JMX名.sh`、Windows は `run\run_JMX名.bat` → `.ps1`）が、開始の確認（y）の後、JMeter を起動する前に `warmup/` のウォームアップ（接続先の名前解決・TCP 接続の確認と、HTTP チェック）を実行し、**RESULT: OK の場合だけ性能試験を開始**できるようになりました。ウォームアップに渡すファイルは、「設定」シート（設定 CSV）の次の 2 項目で指定します。

| 設定キー | 設定項目 | props/JMX名_env.properties | 内容 |
|---|---|---|---|
| `warmup_target_file` | ウォームアップの対象ファイル | `WARMUP_TARGET_FILE` | 対象の一覧（ターゲットファイル。`warmup.sh -f` / `warmup.ps1 -TargetFile`）。例: `warmup/JMX名_targets.txt`（generate が JMX の接続先から作る一覧） |
| `warmup_request_file` | ウォームアップのリクエストファイル | `WARMUP_REQUEST_FILE` | HTTP チェックのリクエストファイル（`warmup.sh -r` / `warmup.ps1 -RequestFile`）。例: `warmup/requests.txt`（generate は作りません。書式は `warmup/requests.sample.txt`） |

- **有効・無効**: どちらかを記入して generate すると、実行スクリプトがウォームアップを自動で実行します。**両方とも空欄の場合は実行しません**（これまでと同じ動き）。記入していても、実行時に **`--no-warmup`**（環境変数 `PERF_NO_WARMUP=1` でも可）を付けると実行しません。

```bash
./run/run_STb4_FullPerfCapa.sh p1                # 設定していれば: 実行計画 → y → ウォームアップ → RESULT: OK なら JMeter を起動
./run/run_STb4_FullPerfCapa.sh p1 --no-warmup    # 設定していても、ウォームアップを実行しない
```
```powershell
run\run_STb4_FullPerfCapa.bat p1
run\run_STb4_FullPerfCapa.bat p1 --no-warmup
```

- **実行計画**: 「ウォームアップ」の行に、実行するか（実行します / 実行しません（--no-warmup のため）/ 実行しません（未設定））と、使うファイルを表示します（記入していない方のファイルは、ウォームアップのスクリプトの既定どおり `warmup/targets.txt`・`warmup/requests.txt` があれば読みます）。記入したファイルやウォームアップのスクリプトが無い場合は `[エラー]` を表示し、JMeter を起動する前に止めます（`--plan` も終了コード 1）。
- **失敗した場合**: RESULT: NG（ウォームアップの終了コード 1）・指定の誤り（終了コード 2。リクエストファイルの書式の誤り・curl が無いなど）の場合は、JMeter を起動せずに `[ERROR] ウォームアップが成功しなかったため、性能試験を開始しません` を表示して、終了コード 1 で終わります（結果フォルダは作りません）。成功した場合は、実行結果と `run_summary_<RUN_ID>.txt` に `ウォームアップ    : RESULT: OK（JMeter の前に実行。所要 N 秒）` を残します。
- **使うスクリプト**: Linux は `warmup/warmup.sh`（bash で起動するため実行権限は不要）、Windows は `warmup\warmup.ps1`（`warmup.bat` と同じく `-ExecutionPolicy Bypass` の PowerShell で起動）、Git Bash の `run_JMX名.sh` は getent が無いため `warmup/warmup.ps1` です。`--plan` と、perf_manual の `steady` / `status` / `stop` では実行しません。ウォームアップのそのほかのオプション（自己署名証明書の `-k`、最大試行回数の `-n` など）は実行スクリプトからは指定できません（必要な場合は `--no-warmup` を付けて、ウォームアップを手で実行します）。
- **props/JMX名_env.properties**: 区分「開始前のウォームアップ」に `WARMUP_TARGET_FILE` / `WARMUP_REQUEST_FILE` を書きます。空欄の場合は `#WARMUP_TARGET_FILE=warmup/JMX名_targets.txt`・`#WARMUP_REQUEST_FILE=warmup/requests.txt` の記入例を書くため、サーバ上で `#` を外すと、generate し直さずに有効にできます。パスは JMX のフォルダからの相対パス、または絶対パスです。generate は、記入したファイルが無い場合に `[WARN] ウォームアップのリクエストファイルが見つかりません: …` と警告し、standard 構成では「使いません」と表示します。
- **既に生成した一式の更新**: `run/` と `props/` のファイルは既にあれば上書きしないため、`run/` のファイルを削除してから generate し直し、`props/JMX名_env.properties` には `WARMUP_TARGET_FILE=…` などの行を手で追記します（すべて作り直す場合は `-f` / `-Force`）。設定が空欄の場合の perf / perf_manual 構成と、standard 構成の動きは変わりません（実行計画に「ウォームアップ    : 実行しません（…未設定…）」の行が加わるだけです）。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（設定 `warmup_target_file` / `warmup_request_file`、env.properties の出力、generate の表示、共通データ SPEC の実行スクリプトのひな形（perf / perf_manual の .sh・.bat・.ps1）・Linux / Windows 用手順書・利用方法）、`input/api_definition.xlsx` / `_settings.csv`（設定の行。と Base64 文字列）、`output/stb4/`・`output/stb4_manual/`（props・run・手順書）、`docs/JMeter_Usage_Guide.md` / `.xlsx`・`docs/JMeter_Perf_Usage_Guide.md` / `.xlsx`（12.7 ほか。と Base64 文字列）、`tests/`（下記「テスト」）。

## 追加: 入力パターンごとのヘッダデータ（User-ID などの可変ヘッダを送信量比率ごとのデータファイルで管理）

「入力パターン」シート（CSV 定義の場合は `入力ファイル名_patterns.csv`）に、任意の列 **「ヘッダデータファイル」** を追加しました。送信量比率ごとのデータファイルを呼び分けるのと同じ 1 枚のシートで、ヘッダの可変項目（「ヘッダデータ」シートで指定した `User-ID` など）も、比率ごとのデータファイルごとに管理できます。そのパターンを選んだときは、可変ヘッダの値をそのパターンの CSV から読みます。

| No | 送信量比率(%) | データファイル | ヘッダデータファイル | User-ID の読み方 |
|---|---:|---|---|---|
| 1 | 33.3 | data/API01_pattern1.csv | data/API01_pattern1.csv | データファイルと同じ CSV の **同じ行** から（`User-ID` の列を持たせる） |
| 1 | 66.7 | data/API01_pattern2.csv | data/API01_pattern2_headers.csv | 別の CSV から（このパターンを選んだときだけ次の行に進む） |
| 2 | 100.0 | data/API02.csv | （空欄） | 従来どおり API のヘッダ CSV（「ヘッダデータ」シートのデータファイル）から |

- **データファイルと同じパス**: ボディの値と User-ID を 1 行にまとめて管理できます（例: `User-ID,API01_id,…` の 1 行 = 1 リクエスト）。generate が CSV を作る場合は、先頭にヘッダ名の列（API一覧に書いた値）を置いて作成します。既にある CSV は変えず、ヘッダ名の列が無ければ生成エラー（不足列）にします。
- **別のパス**: 1 行目 = ヘッダ名、2 行目 = API一覧の値の CSV を作成します（API のヘッダ CSV と同じ形式）。データファイルとは別々に、そのパターンを選んだときだけ次の行に進みます。
- **空欄**: そのパターンを選んだときは、API のヘッダ CSV から読みます（入力パターンの無い API は、従来どおり毎回読みます）。列の無い従来のシート・CSV もそのまま読み込め、生成する JMX の動きは変わりません。
- 可変にするヘッダ名は、従来どおり「ヘッダデータ」シートに書きます（ヘッダデータファイルを使う API で、ヘッダ名の行が無い場合は生成エラー）。すべてのパターンにヘッダデータファイルがある API は、API のヘッダ CSV を使わないため作成しません（「ヘッダデータ」シートのデータファイルを書いた場合は「使いません」と警告します。空欄にしてください）。
- ヘッダ用の CSV は API・パターンごとに別のファイルにします（ほかの API・パターンのヘッダ CSV・ボディ CSV と同じファイルは生成エラー。自分のデータファイルと同じにする場合を除く）。パスの大文字小文字の違い・CSV 以外・出力先の外のパスも生成エラーで、どの CSV も作る前に止めます。
- **実行時の変更**: 別の CSV にしたヘッダデータファイルは、データファイルと同じ番号の `-JAPIxx_HEADER_FILE_1`・`_2`…（パターンが 1 つの場合は `-JAPIxx_HEADER_FILE`）で変えられます。perf 構成では `props/JMX名_env.properties`、Linux / Windows 用の手順書（`-J` の説明・移送するファイル）にも出力します。データファイルと同じ CSV にした場合は `-JAPIxx_DATA_FILE(_n)` に従います。
- **実行スクリプト**（perf / perf_manual の `run/run_JMX名.sh`・`.bat` → `.ps1`）: 開始前のテストデータの確認に、パターンのヘッダデータファイルも加えました（比率 0.0 のパターンは確かめません）。
- **しくみ**: JMX の `APIxx_CSV入力`（JSR223 PreProcessor）が、選んだパターンのデータファイルとヘッダデータファイルを、API ごとに全スレッドで共有した割り当てで読みます（連続実行モード M00 も同じ）。要素のコメントには、パターンのヘッダデータファイルのプロパティ（`APIxx_HEADER_FILE_n=… (比率)`）と、データファイルに含むヘッダ（`… (33.3%) ヘッダ: User-ID`）を表示します。ファイルが無い・列が足りない・ヘッダの値に改行がある場合は、送信せずに試験を止めます（従来と同じ）。
- 既に生成した JMX は、generate で作り直すと新しい読み込み処理になります（ヘッダデータファイルを使わない場合の送信内容は変わりません）。perf 構成の実行スクリプトも作り直す場合は `run/` のファイルを削除してから generate します（すべて作り直す場合は `-f` / `-Force`）。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（入力パターンの読み込み・CSV の作成と確認・JMX の Groovy（共通データ SPEC の `scripts.api_data`）・env.properties・手順書・実行スクリプトのひな形・記入方法と利用方法）、`input/api_definition.xlsx` / `_patterns.csv`（列と記入例。と Base64 文字列）、`input/stb4/api_definition_stb4.xlsx` / `_patterns.csv`（空の列を追加。生成結果は変わりません）、`output/`・`output/stb4/`・`output/stb4_manual/`（JMX・実行スクリプト）、`docs/JMeter_Usage_Guide.md` / `.xlsx`・`docs/JMeter_Perf_Usage_Guide.md` / `.xlsx`（と Base64 文字列）、`tests/`（下記「テスト」）。

## 追加: 定常稼働への移行を人が判断する構成（perf_manual）

perf 構成は、Ramp-Up の時間（`RAMPUP_SEC`）が過ぎると JMeter が自動で定常状態に移り、評価区間（EVAL）を始めます。新しい構成 **`perf_manual`** は、この自動の移行の代わりに、**人の判断**をはさみます。Ramp-Up の後は 1 段目の負荷のまま定常稼働の指示を待ち、コンソールで API 別の Active スレッド数の推移と立ち上がりの判定を確かめてから、実行スクリプトをもう一度起動して定常稼働（評価区間）に移ります。**standard 構成・perf 構成の出力は変わりません**（`output/stb4/` のサンプルは前と同じ内容です）。

1. 設定（「設定」シート / 設定 CSV）の `jmx_structure` を `perf_manual` にして generate します（記入例: `input/stb4/api_definition_stb4_manual_settings.csv` → `output/stb4_manual/`）。
2. **1 回目の起動**（立ち上げ）: `run/run_JMX名.sh p1`（Windows: `run\run_JMX名.bat p1`）。実行計画を確認して `y` で開始します。Ramp-Up の後は、1 段目の負荷のまま定常稼働の指示を待ちます（この間は SETTLE。評価の対象外）。
3. コンソールの `[監視]` の表示で、立ち上がりの推移と判定を確かめます（下の表示例）。条件を続けて満たすと `◎` を表示します。
4. **2 回目の起動**（別の端末 / ウインドウ）: `run/run_JMX名.sh steady`（Windows: `run\run_JMX名.bat steady`）。実行中の試験の状況を表示し、`y` で指示します。JMeter は**負荷を止めずに**、指示を受け付けた時刻からステージ1 の評価区間（`HOLD_SEC` 秒）を始めます。P3 の 2 段目以降は perf 構成と同じく自動で進みます。

```bash
./jmeter_api_tool.sh generate -i input/stb4/api_definition_stb4.csv -s input/stb4/api_definition_stb4_manual_settings.csv -o output/stb4_manual
cd output/stb4_manual
./run/run_STb4_FullPerfCapa.sh p1        # 立ち上げ（Ramp-Up の後、定常稼働の指示を待つ）
./run/run_STb4_FullPerfCapa.sh status    # 別の端末で: 状況（立ち上がりの判定・最新の [監視] の表示）を表示するだけ
./run/run_STb4_FullPerfCapa.sh steady    # 別の端末で: 状況を表示 → y で定常稼働（評価区間）へ移行
./run/run_STb4_FullPerfCapa.sh stop      # 別の端末で: 試験を中止（実行中のリクエストの完了を待って停止。集計 CSV は出力）
```
```powershell
.\jmeter_api_tool.bat generate -i input\stb4\api_definition_stb4.csv -s input\stb4\api_definition_stb4_manual_settings.csv -o output\stb4_manual
cd output\stb4_manual
run\run_STb4_FullPerfCapa.bat p1
run\run_STb4_FullPerfCapa.bat steady     # 別のウインドウで（status = 状況の表示だけ / stop = 中止。-y で確認を省略）
```

立ち上げの間の `[監視]` の表示（perf 構成の定期の表示に続けて、立ち上がりの推移と判定を表示します）:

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

`steady` / `status` の表示（`results/` の中の、実行中の試験の状況を表示します）:

```text
==================== 実行中の試験の状況（perf_manual） ====================
RUN_ID            : P1_20261121_100000（結果フォルダ: …/results/P1_20261121_100000）
状態              : 立ち上げ中（定常稼働の指示を待っています）
状況の更新        : 2026/11/21 10:12:04（1 秒前）
立ち上げ          : 基準時刻 T0 2026/11/21 10:00:02 ／ Ramp-Up の終わり 2026/11/21 10:10:02 ／ 定常稼働の指示を待つ上限 2026/11/21 11:10:02
立ち上がりの判定  : 条件を続けて満たした回数 3 / 3  ◎ 定常稼働へ移行できます（2026/11/21 10:11:02 から）
--- 最新の [監視] の表示（JMeter のコンソールと同じ内容） ---
…
==========================================================================
定常稼働（評価区間）を開始しますか？ 開始する場合は y を入力して Enter [y/N]: y
指示のファイルを作成しました: …/results/P1_20261121_100000/steady_P1_20261121_100000.flag
定常稼働の指示が受け付けられました: 評価区間の開始 2026/11/21 10:12:34 ／ 試験の終了予定 2026/11/21 11:12:34
```

- **立ち上がりの推移と判定**: `MONITOR_SEC` 秒ごと（既定 30 秒）に、API 別の Active スレッド数・達成率（送信 ÷ 目標）・平均応答時間の直近 6 回分と、スレッドの使用率（応答を待っていた割合。80% 以上は `[注意]`）を表示します。判定の条件は、**全スレッドが起動済み** ／ **送信量が目標の ±`TOLERANCE_PCT`%（既定 5%）以内**（全体と API 別）／ **エラー率が `READY_ERROR_PCT`%（既定 1%）以下** です。`READY_COUNT` 回（既定 3 回）続けて満たすと `◎ 立ち上がりの条件を満たしました` を、満たさなくなると `△` を表示します。件数の少ない API は、直近 `READY_COUNT` 回分の合計で確かめます（送信の間隔による 1～2 件の差で外れないように）。`◎` は目安で、移行するかは人が判断します（`◎` の前でも指示できます。`steady` はそのとき `[注意]` を表示します）。
- **新しいプロパティ**（`props/JMX名_env.properties` に記入済み。`-J` でも指定可）: `STARTUP_WAIT_SEC`（指示を待つ上限の秒数。Ramp-Up の終わりから。既定 3600。過ぎると試験を終了し、集計 CSV は出力）、`READY_COUNT`（既定 3）、`READY_ERROR_PCT`（既定 1）。perf_manual では `MONITOR_SEC` は 1 以上です（立ち上がりの判定もこの間隔で行うため）。入力値の誤りは、JMeter を起動する前に止めます。
- **実行計画**: 「定常稼働への移行」「立ち上がりの判定」の行と、所要時間（指示の時刻 S ＋ 定常 × 段階 ＋ 段階間 Ramp-Up。最短 = Ramp-Up の終わりに指示した場合 ／ 最長 = 指示を待つ上限の直前に指示した場合）を表示します。段階ごとの定常の時刻は `S+0:00:00～S+1:00:00` のように、指示の時刻 S からの経過で表示します。
- **実行結果**: 終了後に「定常稼働への移行」（指示を受け付けた時刻・評価区間の開始・終了予定、または移行しなかった理由）と、立ち上がり・定常稼働の出来事（`▲` `●` `◎` `△` `★` `◆` `■`）の一覧を表示します。`perf_plan_<RUN_ID>.txt` には、指示を受け付けたときに確定した区間と総実行時間を追記します。Excel レポート（`jmeter_report.ps1`）は、定常稼働の指示を受け付けずに終わった試験（評価区間が無い）を問題点 **R20**（警告）で知らせます。
- **しくみ**: JMeter のプロセスは 1 つのまま（1 回目の起動の JMeter が最後まで動きます）で、2 回目の起動は結果フォルダに指示のファイル（`steady_<RUN_ID>.flag` / `stop_<RUN_ID>.flag`）を作るだけです。JMX の C00 の **`C01_負荷倍率・ステージ更新・定常稼働の指示の受け付け`** が約 1 秒ごとに指示のファイルを確かめ、受け付けた時刻から区間（RAMP → SETTLE（指示を待った時間）→ EVAL …）を確定し、区間時刻表（`perf_windows_<RUN_ID>.csv`）を書き直して、各スレッドの終了時刻を設定し直します（JMeter 5.6.3 のスレッドグループの内部を参照。参照できない場合は、終了予定の時刻に停止を指示します）。状況は `perf_status_<RUN_ID>.txt` に約 2 秒ごとに書き、`steady` / `status` / `stop` が読み取ります（更新が 30 秒より前の試験は、実行中とみなしません）。表示は **`C02_実行中の状況表示（API別Activeスレッド数の推移・立ち上がりの判定）`** が行います。その他の要素（スレッドグループ・HTTP リクエスト・集計・後処理）は perf 構成と同じです。
- **安全のため**: この試験の開始より前に作られた指示のファイルは使いません。指示を待つ上限（`STARTUP_WAIT_SEC`）を過ぎた場合・`stop` の場合は、実行中のリクエストの完了を待って止め、集計 CSV・HTML レポート・zip を作ります。perf_manual の実行スクリプトは perf 構成の JMX では開始せず、perf の実行スクリプトのまま perf_manual で generate し直した場合（またはその逆）は、既にある `run/` のファイルを上書きせずに警告します（`-f` / `-Force` で作り直します）。perf 構成と同じく、`generate -u`（`-UpdateJmx`）・`merge` には対応していません。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（共通データ SPEC の `perf.manual`（S01・C01・C02 のスクリプト、実行スクリプト・env.properties・負荷パターンのひな形、Linux / Windows 用手順書）、設定 `jmx_structure` の選択肢、perf_manual の生成処理）、`jmeter_report.ps1`（perf_manual の実行計画の読み取り・R20）、`input/api_definition.xlsx` / `_settings.csv`（設定の説明）、`input/stb4/api_definition_stb4_manual_settings.csv`・`output/stb4_manual/`（記入例とサンプル）、`docs/JMeter_Usage_Guide.md` / `.xlsx`・`docs/JMeter_Perf_Usage_Guide.md` / `.xlsx`・`docs/JMeter_Report_Metrics_Guide.xlsx`（と Base64 文字列）、`tests/`（下記「テスト」）。
- `docs/JMeter_Perf_Usage_Guide.xlsx` の不具合の修正: 前の版で「13.実行」シートに加えたコンソールの表示例の区切りの行（`=====…`）が数式として保存されていたため、Excel でファイルを開けませんでした。文字列として保存し直しました（`tests/test_regressions.py` で、xlsx に数式のセルが無いこと・Base64 文字列と同じ内容であることを確かめます）。

## 追加: 実行中のコンソール表示（API 別の Active スレッド数・定常状態への移行）

perf 構成の実行スクリプト（`run\run_JMX名.bat` → `.ps1`、`run/run_JMX名.sh`）で試験を開始すると、JMeter のコンソールには、これまでの summary の行（30 秒ごとの全体の集計。`Active:` は全スレッドグループの合計）に続けて、**`[監視]` の行**で次の内容を表示するようになりました。スレッドグループ（API）ごとの Active スレッド数で、動作中の API の数を確かめられます。また、Ramp-Up の進み具合と、定常状態に移行したタイミングを、予定の時刻だけでなく実際の状態で確かめられます。

```text
[監視] 10:05:02  経過 0:05:00 / 1:10:00  ステージ1 RAMP: Ramp-Up 中 50%。定常状態の予定 10:10:02（あと 0:05:00）
       負荷倍率 計測 1.000・背景 1.000 ／ 動作中の API 10 / 10 ／ Active スレッド 243 / 483（API 242 / 482 ＋ 負荷倍率コントローラ 1。起動待ち 240・終了 0）
       直近 30 秒: 送信 64.12 件/s（目標 132.10 件/s の 48.5%）／ エラー 0 件 ／ 平均応答 25 ms
  API    区分  グループ  Active /  計画  起動待ち   終了  状態            送信 件/s   目標 件/s  達成率  エラー  平均 ms  名前
  API01  計測  IN           110 /   220       110      0  起動中             30.597      61.111     50%       0       25  販売条件チェック
  API02  計測  IN           110 /   220       110      0  起動中             30.565      61.111     50%       0       27  例表シミュレーション算出
  …
[監視] 10:09:59 ● 全スレッドが起動しました（Ramp-Up 完了）: 起動 482 / 482 スレッド（Active 482） ／ 動作中の API 10 / 10（経過 0:09:57）
====================================================================================================
[監視] 10:10:02 ★ 定常状態に移行しました（ステージ1・負荷倍率 計測 1.000・背景 1.000。経過 0:10:00）
       起動 482 / 482 スレッド（Active 482） ／ 動作中の API 10 / 10 ／ 直近 30 秒の送信量 128.90 件/s（目標 132.10 件/s の 97.6%）。目標の ±5% 以内
       安定待ち（SETTLE）～10:15:02 → 評価区間（EVAL）10:15:02～11:10:02（この区間の送信量を目標の ±5% で判定します）
====================================================================================================
[監視] 10:15:02 ◆ ステージ1 の評価区間（EVAL）を開始しました: 10:15:02～11:10:02（この区間の送信量を目標の ±5% で判定します）
```

- **定期の表示**（`MONITOR_SEC` 秒ごと。既定 30 秒・summary の行の約 2 秒後）: 経過時間・区間（RAMP / SETTLE / EVAL / TRANS）と Ramp-Up の進み具合・定常状態の予定の時刻・負荷倍率・**動作中の API の数**・Active スレッド数の合計と、**API ごとの Active スレッド数（動作中）/ 計画 / 起動待ち / 終了**・状態（起動待ち / 起動中 / 動作中 / 一部終了 / 終了。連続実行モードの API は M00 の値）・直近の送信量と目標（達成率）・エラー件数・平均応答時間。Active スレッド数は、JMeter 5.6.3 のスレッドグループの値（summary の `Active:` と同じ数え方）を読みます。
- **出来事**（起きたときに表示）: `▲` 試験の開始（ステージごとの Ramp-Up と定常状態の予定の時刻）・段階間 Ramp-Up の開始、`●` 全スレッドの起動（Ramp-Up 完了）、`★` **定常状態への移行**、`■` 予定の時刻になったが定常状態になるのを待っている（その理由）・全区間の終わり、`◆` 評価区間の開始、`[注意]` 定常状態を確認できないまま評価区間に入った、`[警告]` スレッドが予定より早く終了した。
- **定常状態への移行（★）の判定**: Ramp-Up（P3 は段階間 Ramp-Up）の予定の時刻を過ぎ、**全スレッドが起動済み**で、**直近 30 秒の送信量が目標の ±`TOLERANCE_PCT`%（既定 5%）以内**になったときに表示します（直近の目標の件数が 20 件未満の場合は送信量では確かめません）。予定の時刻より遅れた場合は、その時間も表示します。応答が遅く送信量が目標に届かない場合は ★ を表示せず、`■` で理由を示します。
- **送信量の少ない API のスレッドの終了**: 1 スレッドの送信間隔（スレッド数 ÷ 件/s）が残りの時間より長くなると、送信の後にスレッドが終了します（JMeter の仕様: 定スループットタイマーの待ち時間が終了時刻を越えるスレッドは止まります。p0 や短い試験・全区間の終わりの直前に起こります）。この終了は正常のため、表の「終了」に `*` を付けて理由（送信間隔）を表示し、警告しません。送信間隔が残りの時間より短いのに終了した場合だけ `[警告]` を表示します。
- **表示の間隔（`MONITOR_SEC`）**: 新しいプロパティです（既定 30。`-JMONITOR_SEC=60` や `props/JMX名_env.properties` の `#MONITOR_SEC=30` の `#` を外して変更。0 = 定期の表示なし（出来事は表示））。負の数・数値でない値は、他のプロパティと同じく入力エラーとして JMeter を起動する前に止めます（JMX の S01 と実行スクリプトの両方で確認）。実行計画には「実行中の表示」の行で、間隔とその指定元を表示します。
- **記録**: 出来事は jmeter.log に「`PERF 監視`」の行で残し、実行スクリプトは終了後の実行結果に「立ち上がり・定常状態」として一覧を表示します（`run_summary_<RUN_ID>.txt` にも残ります）。定期の表示は jmeter.log に「`監視`」の行で残します（Excel レポートの PERF のログには載せません）。jmeter.log は Java の既定の文字コード（日本語の Windows は MS932）で書かれるため、実行スクリプトは UTF-8 で読めない場合に MS932 として読みます。
- **しくみ**: JMX の C00（負荷倍率コントローラ）に、C01 の後に約 1 秒ごとに動く **`C02_実行中の状況表示（API別Activeスレッド数・定常状態への移行）`**（JSR223 PreProcessor）を追加しました。負荷の制御（C01）は変えていません（基準時刻 T0 も従来どおり）。C02 は表示だけの要素のため、無効にしても負荷の制御は変わらず、表示に失敗した場合も警告を 1 回だけ jmeter.log に出して試験を続けます。jmeter コマンドを直接使う場合も同じように表示します。
- **文字コード**: 表示する文字は Windows のコンソール（MS932）で表せる文字だけです。Linux はロケールの文字コード（未設定の場合は UTF-8）、Git Bash で動かす `run_JMX名.sh` は、端末と同じ UTF-8 で表示するよう JMeter に `-Dsun.stdout.encoding=UTF-8` を渡します。
- **既に生成した一式の更新**: JMX は `generate` のたびに作り直すため、`generate` し直すと C02 が入ります（前の版の実行スクリプトのままでも、コンソールの表示は出ます）。実行計画の「実行中の表示」と終了後の一覧を出すには、実行スクリプトも作り直します（`props/` を残す場合は `run/` のファイルを削除してから `generate`。すべて作り直す場合は `-f` / `-Force`）。前の版の JMX を新しい実行スクリプトで実行した場合は、実行計画に「summary の行だけです」と表示します（エラーにはしません）。
- 変更したファイル: `jmeter_api_tool.sh` / `.ps1`（共通データ SPEC の C02 のスクリプト・S01 の入力確認・共通変数 `MONITOR_SEC`・実行スクリプトのひな形・env.properties のひな形・Linux / Windows 用手順書・利用方法と、C00 に C02 を置く生成処理）、`output/stb4/`、`docs/JMeter_Usage_Guide.md` / `.xlsx`（と Base64 文字列）、`docs/JMeter_Perf_Usage_Guide.md` / `.xlsx`（と Base64 文字列）、`tests/`（`groovy/monitor_scenario.groovy` を追加。`test_perf_scripts.py`・`test_run_scripts.py`・`test_jmeter.py` にテストを追加）。

## カスタムエラー文字列によるアサーション（HTTP 200 のエラー検出）

HTTP ステータスが `200` の場合でも、レスポンス本文にエラーを示す文字列（例: `ERROR`、`エラー`、`FAILED`）が含まれるときに JMeter のアサーション失敗（エラー）として扱えます。`standard` / `perf` の両構成に対応しています。

- **API 単位の設定（`api_definition.xlsx` の「API一覧」シート / `api_definition.csv`）**:
  - **`カスタムエラー有効`**（`Y` / `N`）: API 単位の初期設定です（空欄 = カスタムエラー文字列があれば `Y`、無ければ `N`）。
  - **`カスタムエラー文字列`**: 応答本文に含まれるとエラーにする文字列を指定します。複数指定する場合はカンマ（`,`）区切りで記入します（いずれか 1 つでも含まれるとエラー。文字としてのカンマは `\,` と記入。`${変数名}` も使用可）。
- **実行時の有効/無効切替（`-J` プロパティ / `props/*_env.properties`）**:
  - **API 単位（最優先）**: `-JAPIxx_CUSTOM_ERROR=true|false`（例: `-JAPI01_CUSTOM_ERROR=false`、`-JAPI02_CUSTOM_ERROR=true`）
  - **全 API 一括**: `-JCUSTOM_ERROR=true|false`（例: `-JCUSTOM_ERROR=false` で全 API を無効化）
  - **優先順位**: `-JAPIxx_CUSTOM_ERROR`（明示指定） ＞ `-JCUSTOM_ERROR`（明示指定） ＞ `api_definition.xlsx` の「カスタムエラー有効」の初期設定（未指定または空欄のとき）

## API ごとの可変ヘッダと入力データの送信比率

Excel の **「ヘッダデータ」** と **「入力パターン」** シートを、API一覧の **No** で紐付けます。同じ API名でも No が異なれば別々に管理できます。standard / perf の両構成で使用できます。

「ヘッダデータ」は `No / ヘッダ名 / データファイル`（と任意の列 `指定文字列 / 開始番号 / 終了番号`）です。例: `1 / User-ID / data/API01_headers.csv`。指定した項目だけが CSV によって変動します。ヘッダ名は設定で変更でき、同じ API の複数項目は同じ CSV の列として指定できます。未指定のヘッダは従来の固定値・明示した変数の設定を保持します。ヘッダ名を変える場合は API一覧とこのシートの両方を修正します。

`generate` は、ヘッダ名を1行目、API一覧に記入した値を2行目とする CSV を初期出力します（指定文字列・開始番号・終了番号を記入したヘッダは、2行目以降を「指定文字列 + 開始番号～終了番号」の連番にします。上の「追加: 可変ヘッダの値の連番」）。既定の出力先なら `output/data/APIxx_headers.csv`、`-o output/stb4` なら `output/stb4/data/APIxx_headers.csv` です。値を行ごとに追加すると、その API の呼び出しごとに順番に読み、最後まで読んだら先頭に戻ります。

「入力パターン」は次のように設定します。同じ No を複数行に記入できます。「ヘッダデータファイル」「指定文字列」「開始番号」「終了番号」は任意の列です（上の「追加: 入力パターンごとのヘッダデータ」「追加: 可変ヘッダの値の連番」）。

| No | 送信量比率(%) | データファイル | ヘッダデータファイル | 指定文字列 | 開始番号 | 終了番号 |
|---|---:|---|---|---|---|---|
| 1 | 33.3 | data/API01_pattern1.csv | data/API01_pattern1.csv | | | |
| 1 | 66.7 | data/API01_pattern2.csv | data/API01_pattern2_headers.csv | USER | 0001 | 0200 |
| 2 | 100.0 | data/API02.csv | | | | |

- 比率は数値 `33.3` の形式で入力します（Excel のパーセント書式は使いません）。小数点第1位まで、API ごとの合計は100.0です。0.0のファイルは選びません。
- このシートに設定した API は、API一覧のデータファイル列よりこちらを優先します。設定のない API は従来どおりです。テンプレートの `#例` 行は無効な記入例です。
- 未作成の各CSVに、紐付くAPIのボディから同じ列名と初期値を書き出します。変数指定のないボディは従来どおり全項目を変数化します。明示した変数があるボディは、変数名と固定値を保持します。
- 全スレッドでAPIごとの割当順を共有し、1,000回の割当ごとに指定比率になるよう順番を平準化します。短い試験では件数の丸めが生じます。選ばれたパターンの CSV（ボディCSV・ヘッダデータファイル）のみ次の行に進み、API のヘッダCSVはそれを読むパターン（ヘッダデータファイルが空欄）を選んだとき（入力パターンの無い API は毎回）進みます。並列実行で通信が完了する順序は保証しません。分散実行では各JMeter実行機ごとの割当です。
- 既存CSVは `-f` / `-Force` でも上書きしません。必要な列の不足や不正な形式は生成エラーです。実行時の読込失敗は試験を停止します。ヘッダCSVはAPI・パターンごとに分け、ボディCSVと別ファイルにしてください（パターンのヘッダデータファイルを自分のデータファイルと同じにする場合を除く）。
- CSV定義で使う場合は、同じフォルダの `<入力名>_headers.csv` / `<入力名>_patterns.csv` が設定シートに相当します。パスは出力先からの相対パス、形式はUTF-8・カンマ区切りです。
- 実行時の変更は `-JAPIxx_HEADER_FILE`、ボディが1ファイルなら `-JAPIxx_DATA_FILE`、複数ならシートの順番で `-JAPIxx_DATA_FILE_1`・`_2`…、パターンのヘッダデータファイル（別の CSV）は同じ番号の `-JAPIxx_HEADER_FILE_1`・`_2`…を使用します。perf の `props/*_env.properties` にも出力します。この設定を使うJMXは `-u` 更新・`merge` の対象外のため、`generate` で再生成してください。

STb4の記入例は、M02を含む10件のボディデータを `output/stb4/data/*.csv` に変更し、各APIの初期比率を100.0に設定しています。User-ID は、背景負荷 API 8 件は API ごとのヘッダCSV（ヘッダデータシートの連番 `U00001`～`U00100`）から、計測対象 API 2 件（M01・M02）は入力パターンのヘッダデータファイル（連番 `U10001`～`U11000` / `U20001`～`U21000`）から読みます。

## 追加: perf 構成の Windows Server 用実行手順

`jmx_structure=perf` の JMX を生成すると、既存の `JMX名_linux_cmd.txt` に加えて、同じ出力フォルダに **`JMX名_windows_cmd.txt`** を自動出力します。Windows の `jmeter_api_tool.bat` / `.ps1` と Linux の `jmeter_api_tool.sh` のどちらで生成しても同じ手順書を作成します。`-Split` / `--split` では JMX ごとに出力します。

Windows 用手順書は、サーバへの ZIP 転送・`C:\jmeter_test` への展開・Java / JMeter の環境変数・接続先とデータの設定から、ウォームアップ → 実行計画 → 試験 → 結果回収・停止までを説明します。既存の `run/run_JMX名.bat` → `.ps1` を使う手順、PowerShell スクリプトを直接起動する手順、別の bat から `call` で起動する例を含みます。実行は Linux 版と同じく、計画表示 → 開始確認 → JMeter 実行 → 結果表示 → ZIP 作成の順です。

```powershell
.\jmeter_api_tool.bat generate -i input\stb4\api_definition_stb4.csv -o output\stb4
# 配置・実行手順: output\stb4\STb4_FullPerfCapa_windows_cmd.txt
```

手順書は生成のたびに更新します。既存の `props/`・`run/`・`warmup/` の保持と `-f` / `-Force` による再作成、データファイルを上書きしない規則は従来どおりです。手順書のプロパティ一覧は JMX の既定値で、編集済み設定を含む実行時の値は `--plan` で確認します。`standard` 構成と `linux-cmd` 単独実行は従来の出力のままです。

Windows の実行ランナーは `JMETER_HOME` の配布物から `bin\ApacheJMeter.jar` と `bin\saveservice.properties` を選びます。`CannotResolveClassException: jmeterTestPlan` が出た場合は、計画に表示された定義ファイルに `jmeterTestPlan=org.apache.jmeter.save.ScriptWrapper` があるか、独自の `saveservice_properties` 設定でどのファイルを指定しているかを確認してください。

既に配布した `fast_stb4.jmx` のランナーだけを更新する場合は、修正版ツールのフォルダで次を実行します。出力先には新しいフォルダを指定し、生成された `run\run_fast_stb4.ps1` をサーバの同名ファイルにコピーします。ほかの JMX 名では `-n` にその名前を指定します。

```powershell
.\jmeter_api_tool.bat generate -i input\stb4\api_definition_stb4.csv -n fast_stb4.jmx -o runner-update
```

## 追加: ウォームアップの HTTP チェック（warmup/ の更新）

取り込み元の WarmUp_Script_Tool_Claude の更新（main `5d20fb5`。「Add HTTP check with curl after the warm-up」）を `warmup/` に取り込みました。
名前解決・TCP 接続の確認の後に、HTTP リクエストを実際に送ってステータス `200` が返るかまで確認できるようになりました（下記「ウォームアップ（warmup/）」）。

- **HTTP チェック**: リクエストファイル（スクリプトと同じフォルダの `requests.txt`、または `warmup.sh -r` / `warmup.bat -RequestFile` で指定）があれば、各 HTTP リクエスト（GET / POST。ヘッダ・ボディも指定可）を curl で上から順に 1 回ずつ送信し、ステータス `200` かを確認します（`--- HTTP check ---`）。失敗があっても全件を送信し、リトライはしません（POST を重複して送らないため）。リクエスト先のホストは自動的にウォームアップの対象に加わります。リクエストファイルが無ければ、これまでどおり名前解決・TCP 接続だけを確認します。
- **追加したオプション**: リクエストファイル（`-r FILE` / `-RequestFile FILE`）、HTTP リクエスト 1 件のタイムアウト（`-T SEC` / `-HttpTimeoutSec SEC`。既定 30 秒）、HTTPS のサーバ証明書を検証しない（`-k` / `-SkipCertificateCheck`。自己署名証明書のテストサーバ用）。
- **RESULT: NG の表示**: 失敗した対象・リクエストごとに、失敗内容（最後のエラー・ステータス・転送先）を表示するようになりました。終了コード 2 には、リクエストファイルの書式の誤りと curl が無い場合が加わりました。
- **requests.sample.txt（新規）**: リクエストファイルのサンプル（書式の説明付き）を `warmup/` に追加しました。
- **warmup.ps1 / warmup.bat**: 取り込み元の内容に、このリポジトリでの変更（ヘルプ・エラー時の案内の `warmup.bat`）を引き継ぎ、ヘルプの例と `warmup.bat` の説明に `-RequestFile` を追加しました。前回の取り込み後に加えた Windows PowerShell 5.1 の修正（`.ToArray()`）は取り込み元にも同じ修正が入ったため、取り込み元の記述にそろえました。その後、HTTP チェックでは curl の利用者設定と URL 展開を無効にし、指定した URL に 1 回送るようにしました。
- **generate / linux-cmd**: 出力する `warmup/` のスクリプト（ツールに埋め込んだ写し）を更新しました。出力するファイルの種類と `JMX名_targets.txt`・`JMX名_linux_cmd.txt` の内容は変わりません（`requests.txt` は出力しません。HTTP チェックも行う場合は、JMX のフォルダの `warmup/requests.txt` を作成します）。前の版で出力した `warmup/` がある場合は「この版で生成する内容と違います」と表示されます。スクリプト（`warmup.sh` / `.bat` / `.ps1`）だけを削除してから generate / linux-cmd を実行すると、書き換えた対象の一覧を残したままスクリプトを更新できます（`-f` / `-Force` は対象の一覧も JMX の接続先から作り直します）。
- **サンプル・説明書**: `output/warmup/`・`output/stb4/warmup/` のスクリプト、`warmup/README.md`、`docs/JMeter_Usage_Guide.md` / `.xlsx`（と Base64 文字列）の「JMeter の前のウォームアップ」を更新しました。
- **テスト**: `tests/test_warmup.py` に、ローカルの HTTP サーバに対する HTTP チェックの実行（GET / ヘッダ・ボディ付きの POST・200 以外とリダイレクトの失敗・失敗があっても全件を送信・書式の誤りは何も送信せず終了コード 2）を、warmup.bat（→ warmup.ps1・curl.exe）と warmup.sh（getent・curl のある Linux のみ）で確かめるテストを追加しました。

## 追加: JMeter 実行前のウォームアップ（warmup/）

別プロジェクト（WarmUp_Script_Tool_Claude）で作成していたウォームアップスクリプト（`warmup.sh`・`warmup.ps1`）を、このリポジトリの `warmup/` に取り込みました。
テスト用 LAN に接続した直後などは初回の名前解決に時間がかかり、JMeter が「ホストが見つからない」エラーになることがあるため、
JMeter の前に、接続先の名前解決（と TCP 接続）を成功するまで繰り返して確認します（下記「ウォームアップ（warmup/）」）。

- **warmup.bat（新規）**: 本ツールの `jmeter_api_tool.bat` → `.ps1` と同じ構成で、実行ポリシーを回避して `warmup.ps1` を起動する起動ファイルを追加しました（終了コードもそのまま返します。`-Help` でヘルプ）。
- **generate / linux-cmd / merge / generate -u**: JMX のフォルダの `warmup/` に、スクリプト（`warmup.sh` / `.bat` / `.ps1`）と、JMX の HTTP リクエストの接続先を JMX の既定値で書いた対象の一覧 `JMX名_targets.txt` を出力します（既存ファイルを保持します。作り直す場合は generate または linux-cmd に `-f` / `-Force` を付けます）。
- **JMX名_linux_cmd.txt**: Linux サーバでの手順に、JMeter（perf 構成は実行スクリプト）の前にウォームアップを実行する手順を追加しました。転送用アーカイブに `warmup/` を入れ、展開後に改行コード（LF）と実行権限をそろえます。「3. 実行コマンド」は (A) ウォームアップ → `RESULT: OK` を確認 → (B) JMeter の実行、の順です（`&&` でつなぐ例、`RESULT: NG` の場合の確認先、接続先を変える場合の対象の一覧の書き換えも記載）。Git Bash で手順を確かめる場合は、getent コマンドが無いため `warmup.bat` を使います。
- **warmup.ps1 の修正**: Windows PowerShell 5.1 では、対象の一覧（`List[object]`）を `@()` で配列にする箇所が「Argument types do not match」で止まり、どの対象も確認できていなかったのを修正しました（`.ToArray()`）。ヘルプとエラー時の案内に `warmup.bat` を追記しました（ファイルは ASCII のまま）。
- **管理**: `warmup/` のファイルが元です。ツールを 1 ファイルで持ち運べるよう、generate はツールに埋め込んだ写し（SPEC の `warmup`）から出力するため、`warmup/` のスクリプトを変更したら `python tests/embed_warmup.py` で写しを更新します（`tests/test_warmup.py` が一致を確認します）。
- **サンプル**: `output/warmup/`・`output/stb4/warmup/` を追加し、`output/api_test_linux_cmd.txt`・`output/stb4/STb4_FullPerfCapa_linux_cmd.txt` を更新しました。
- **テスト**: `tests/test_warmup.py`（対象の一覧の作り方・出力の規則・手順の内容・3 つの実装の一致・スクリプトの文字コード / 構文・warmup.bat と warmup.sh の実行）を追加しました。

## v1.4.0 の実行検証での変更（JMeter 5.6.3 での通し実行）

Windows 11 に入れた JMeter 5.6.3 で、`tests/` のすべてのテスト（skip なし）と、perf 構成の通し実行（`run/run_JMX名.sh`（Git Bash）・`.bat` の P0 / P1、`--debug`・`-JSEND_ONLY`・`MEAS_MODE=chain`、shutdown / StopTestNow での途中停止、`perf_report_cmds` の区間別 HTML レポート、`JMX名_linux_cmd.txt` の jmeter の直接実行）→ `jmeter_report.bat` を行い、JMeter の実際の出力で見つかった Excel レポート（`jmeter_report.ps1`）の誤りを修正しました（生成する JMX・props/・run/ は変わりません）。

- **連続実行モード（`MEAS_MODE=chain`）の送信量 NG**: M00 が送信する API は実行計画の「1 スレッドの送信間隔」が 0.00 秒のため、応答が速くても「応答時間が 1 スレッドの送信間隔（0.00 秒）に近い」と判断し、連続実行モードでは使わない `APIxx_THREADS` を案内していました。`M00_THREADS`・`DESIGN_RT_SEC_M` を案内します。
- **API名に空白がある API**: 実行計画（perf_plan）の API の行を読めず、試験情報の実行計画の表に載らない・送信間隔による原因の推定をしない・集計 CSV が無い場合に送信量を判定しない、となっていました。
- **応答の無いエラーの分類**: perf 構成の共通_応答コード検証は応答の無い結果にも失敗のメッセージを付けるため、`Non HTTP response code: java.net.URISyntaxException`（URL に置換されていない変数 `${…}` がある場合など）を「検証エラー（応答内容）」に分類し、「応答は返っていますが…」と案内していました。「その他」に分類し、応答を受け取る前の失敗であることを案内します。
- **停止した試験の検出**: JMeter 5.6.3 が停止時に書くログ（`Command: Shutdown received`（shutdown.sh / shutdown.cmd）・`Shutdown Test detected by thread`（エラー時の動作のテスト停止）・`Stop Test Now detected by thread`（即時停止））を判別できず、実行スクリプトが案内する shutdown で止めた試験でも「停止操作または停止条件で終了」を表示していませんでした。
- **jmeter.log の選び方**: `jmeter.log` と `jmeter_<RUN_ID>.log` がある結果フォルダでは更新日時の新しい方を読んでいたため、結果フォルダで後から `perf_report_cmds` のコマンド（`jmeter -g`。`-j` が無いとカレントフォルダに `jmeter.log` を作る）を実行すると、そのログを試験のログとして読み、テストプラン名・接続先・実行時のプロパティ・ログ分析が誤っていました。`jmeter_<RUN_ID>.log` を優先します。
- 説明書（`docs/JMeter_Report_Metrics_Guide.xlsx` と Base64 文字列）の R15・「1 スレッドの送信間隔」の説明を更新し、`tests/test_report.py` に再発防止のテストを追加しました。

## v1.3.0 の主な変更

- **perf 構成（性能・キャパシティ試験）**: 設定 `jmx_structure` を `perf` にすると、Excel / CSV / OpenAPI 定義の API 一覧から、STb4 全体パフォキャパ検証の JMeter シナリオ設計書と同じ構成の JMX を生成します（既定の `standard` は従来どおりの構成で、出力も変わりません）。下記「性能試験の構成（perf）」。
  - **API ごとのスレッドグループ**（`TG_API01_計測_名前[IN]` など）と、定スループットタイマー（このスレッドのみ）による **API 別の送信量（件/時）の制御**。計測 API が 2 件以上なら、計測 API を 1 反復で順に送る連続実行モード（`TG_M00`、`MEAS_MODE=chain` のときだけ起動）も作ります。
  - **S00（setUp）** が負荷パターン（P0 疎通確認・P1 ピーク負荷・P2 ロングラン・P3 段階増加）・スレッド数（リトルの法則）・総実行時間を計算して入力を検証し、**C00** が負荷倍率を 1 秒ごとに更新（段階増加）、**Z00（tearDown）** が API 別・集計グループ別の集計 CSV（評価区間の ±許容% の判定付き）を出力します。共通_集計タグ付与（JTL の API_ID / CONTAINER / CATEGORY / STAGE_NO / PHASE / TARGET_FACTOR 列）・共通_応答コード検証（2xx）なども設計書どおりです。
  - **プロパティによる外だし**: パラメータはすべて `${__P(名前,既定値)}` で、JMX と一緒に `props/JMX名_env.properties`（接続先・送信量・JTL の形式・HTTP クライアント）と `props/JMX名_p0_smoke～p3_step.properties`（負荷パターン）、実行スクリプト `run/run_JMX名.sh` / `.bat` を出力します（`./run/run_JMX名.sh p1`）。
  - API一覧に perf 構成用の列（**負荷区分**・**送信量(件/時)**・**集計グループ**・**データファイル**）を追加しました。standard 構成では使いません（既存の Excel / CSV はそのまま読み込めます）。
  - **データファイル列**: generate のたびに、記入したファイル（JMX のフォルダからの相対パス）を確認します。無い場合はテストデータのひな形（1 行目 = その API が参照している `${変数名}`、2 行目以降 = 仮のデータ 5 行。リクエストボディ全体が 1 つの変数の JSON の API は仮の JSON）を作成し、ある場合は内容を変えずに（-f / -Force でも上書きしません）、JMeter 5.6.3 の CSV Data Set が正しく読める形式か（文字コード・1 行目の変数名・空行・列の数・引用符）を確かめて、誤りを警告します。下記「性能試験の構成（perf）」。
  - **リクエストボディの値をデータファイルの変数に**: データファイルを指定した API は、リクエストボディに `${変数名}` がある場合は、その変数名を CSV / TSV のヘッダに使い、固定値を保持します（例: `{"id":"${ITEM_ID}","qty":2}` → ヘッダ `ITEM_ID`、qty は 2 のまま）。同じ変数は 1 列にまとめます。変数指定が全く無い場合は、記入した値を、ボディ形式（json / xml / form / multipart / raw）に従って項目ごとの変数 `APIxx_項目名` にし、JMX のリクエストボディからは `${APIxx_項目名}` で参照します。JSON の配列の要素・同じ名前が続く XML の要素・同じ名前の form の項目には 1 からの連番を付けます（例: `{"items":[{"code":"A1"},{"code":"B2"}]}` → `API01_items_1_code` / `API01_items_2_code`）。データファイルが無い場合は、1 行目 = 変数名、2 行目 = 記入した値（初期データ 1 行）で作成するため、生成した JMX は記入したとおりのリクエストを送り、3 行目以降に追加したデータも順に送ります。既にあるデータファイルの 1 行目に無い変数の項目は、記入した値のまま送って警告します。
  - xlsx / CSV / OpenAPI からの生成、アクセストークンの読み込み（スレッドグループごとに配置。トークンはファイルごとに共有）、CSV / Excel データ、API ごとのヘッダ・抽出・検証・前後処理は、standard 構成と同じ仕組みをそのまま使います。
  - 記入例: `input/stb4/`（計測 2・背景 8 API）→ `output/stb4/`（生成した JMX・props/・run/・テストデータのひな形）。
- perf 構成の JMX は `generate -u` / `merge` の対象外です（エラーメッセージで案内します）。

### v1.3.0 の点検での変更（コード全体の見直し）

- **コメントの追記**: `jmeter_api_tool.sh`（bash ラッパ・Python コア）、`jmeter_api_tool.ps1`、`jmeter_report.ps1`、`tests/` の、説明の無かった関数・クラスに日本語のコメント（役割・戻り値・注意点）を追記しました（処理内容は変えていません）。`.bat` は、日本語を書くとコマンドプロンプトの文字コードによって動かなくなるため、ASCII のコメントのままです。
- **perf 構成の生成後の案内**: 「次の手順」に run コマンドを表示しないようにしました（run コマンドは props/ を読み込まず、JMX の既定値 `PATTERN=P1`（約 70 分）で動くため。実行スクリプト `run/run_JMX名.sh` / `.bat` だけを案内します）。
- **run コマンド**: perf 構成の JMX を指定した場合に、実行スクリプトで実行するよう警告を表示します（実行は続けます）。
- **sh**: `--jmeter-home` に JMeter の無いフォルダを指定したとき、エラーが 2 行表示されていたのを 1 行にしました（ps1 版と同じ）。
- **ps1**: `--help` を受け付けます（sh 版の `help` / `-h` / `--help` とそろえました）。
- **使い方の表示**: `-f` / `-Force` の説明に、perf 構成では props/・run/ のファイルも作り直すことを追記しました。
- **資料の追加**: `docs/JMeter_Perf_Sizing_Guide.xlsx`（性能試験 設定値の決め方ガイド）と、その Base64 文字列 `docs/JMeter_Perf_Sizing_Guide_base64.txt`。

### v1.3.0 の実行検証での変更（Windows PowerShell 5.1・JMeter 5.6.3 での通し実行）

Windows 11 で、`tests/` のすべてのテスト（Python・Windows PowerShell 5.1・Git Bash の出力の一致、JMeter 5.6.3 での実通信）と、
PowerShell 版での「生成 → JMeter で実行 → Excel レポート」の通し実行（standard 構成 / perf 構成の P0・P3）を行い、見つかった点を修正しました。

- **Excel レポート（`jmeter_report.ps1`）: 出力していない内容を目次・説明文に書かない**
  - サマリーの「シートの構成」は、各シートが実際に出力した内容の記録から作ります（以前は固定の文で、standard 構成のレポートにも「PERF ログ」「実行計画・区間時刻表」、エラーが無いレポートにも「エラーの例と詳細」などが載っていました）。
  - ログ分析・試験情報・エラー分析・時系列の各シートの見出し・説明文も、その結果にある内容だけを挙げます（summariser・PERF ログ・実行時のプロパティ・実行計画・区間時刻表、JTL にスレッド数の列が無い場合の「スレッド数」など）。
  - perf 構成の「目標件数が 20 件未満のため参考扱いの区間」は、13 件以上あると先頭の 12 件だけを表示して残りの件数を示していませんでした。全体の件数と「ほか n 件」を表示します。
  - 説明の無かった略記（`S1 API03`・`送信量 NG（S1・S2）`）は「ステージ1 API03」「送信量 NG（ステージ1・2）」と表示し、表・グラフに残る `S1`・`S1 EVAL` は、そのシートの説明文で読み方を示します（区間の種類は、その試験にあるものだけ）。1分値推移の「区間」は、ほかのシートと同じ表記（評価区間（EVAL）など）にしました。
  - ステージ別の「変化率」は、値のあるステージが 1 つだけの API には表示しません（比べる相手が無いのに 1.00 倍と表示していました）。
  - `-i` のフォルダ名の末尾に `\` があると（Tab キーの補完で付きます）、RUN ID が空になり、既定のレポート名が `JMeter_Report_.xlsx` になっていたのを修正しました。
- **perf 構成の実行スクリプト（`run/run_JMX名.bat` / `.sh`）**: JMeter を起動できなかった・テストを実行しなかった場合も「done」と結果ファイルの場所を表示していたのを、エラーを表示して終了コード 1 で終わるようにしました（`.bat`: `JMETER_HOME` に JMeter が無い場合・JMeter の終了コードが 0 以外の場合、`.bat` / `.sh`: 結果ファイル（JTL）が作られなかった場合。JMeter は引数の誤りなどでも終了コード 0 で終わることがあります）。既に生成済みの実行スクリプトは、`generate -f` で作り直すと反映されます。
- **テスト**: `test_parity` の表示の比較が、Windows（パスの区切りが `\`、コンソールのコードページで表せない文字）で失敗していたのを修正しました（生成するファイルは 3 つの実装で一致しており、ツールの動作は変わりません）。`test_report` に、レポートの目次・説明文・シートの参照が出力内容と合っていることの確認を追加しました。

## v1.2.0 の主な変更

- **merge コマンド（JMX のマージ）**: Excel / CSV（`api_definition.xlsx` / `.csv` ＋ `api_definition_settings.csv`）から生成した JMX に、OpenAPI 定義（`openapi_config.csv`）から生成した JMX を、**別のスレッドグループ**として追加します（下記「JMX のマージ（merge）」）。
  - 追加する JMX は複数指定でき（`generate --split` で API ごとに出力した JMX もワイルドカードでまとめて指定可）、`--per-api` / `-PerApi` で API（HTTP リクエスト）ごとにスレッドグループを作れます。
  - アクセストークン: スレッドグループごとに「アクセストークン読込」と共通ヘッダ（`Authorization: Bearer ${ACCESS_TOKEN}`）を持ち、フォルダ・ファイルのプロパティは既定値が違えば `ACCESS_TOKEN_DIR_2` / `ACCESS_TOKEN_FILE_2` … に分けます。マージ先のテストプラン直下の共通ヘッダ・クッキー管理は、マージ先のスレッドグループの配下に移します（追加したスレッドグループの API に付かないように）。
  - 接続先・共通変数・Excel データも、既定値が違うものだけ `_2` / `_3` … を付けて分け、同じものは共用します。
- **アクセストークン読込（Groovy）**: 読み込んだトークンを、トークンのファイル（フォルダ + ファイル名）ごとに共有するように変えました。v1.1.0 は 1 つだけ共有していたため、1 つのテスト計画で別のフォルダを使うスレッドグループがあると、読み込みに失敗したときに別のフォルダのトークンを送ることがありました（JMeter 5.6.3 で確認し、`tests/test_jmeter.py` で再発防止）。merge では、v1.1.0 で生成した JMX のスクリプトも現在の版に置き換えます。
- **Excel データ読込**: パラメータの 3 つ目にデータ番号を指定すると、`EXCEL_DATA_2` などに分けて読み込みます（merge で別の Excel を使うスレッドグループを追加した場合に使用）。
- **generate -u**: merge でまとめた JMX は更新できないようにしました（追加したスレッドグループの共通変数などが元に戻るため）。
- **linux-cmd**: `ACCESS_TOKEN_DIR_2` などの番号付きのプロパティと、そのデータファイル・トークンのフォルダも説明・持ち込むファイルに載せます。

## v1.1.0 の主な変更

同じ基準（[ProjectRubyRing/JMeter_API_Generate](https://github.com/ProjectRubyRing/JMeter_API_Generate)）から作られた別の実装（Argon / Grok / Codex 版）と比べ、
JMeter 5.6.3 での実通信で確認したうえで、良い点を取り入れました。

- **クエリの送り方**: 「Parameters」タブに置くのは GET だけにし、それ以外のメソッドは URL に付けます（JMeter 5.6.3 は DELETE の Parameters を URL とボディの両方に送り、HEAD / TRACE の Parameters は送らないため）。TRACE をメソッドとして扱い、ボディは送りません。
- **URL エンコード**: 名前か値に `%XX` を含む組はエンコード済みとして残りの文字だけをエンコードします（`x%20y 日本語` のような混在で JMeter がリクエストを送れなかった問題と、`a%26b` の名前の二重エンコードを修正）。URL のクエリの `+` は空白として、multipart の値は `%XX` を戻して送ります。リクエストボディの前後の空白・改行はそのまま送ります。
- **入力の確認**: 不正な URL（ホスト名なし・http / https 以外・ポート範囲外）は警告してスキップし、`ユーザー:パスワード@` は警告して取り除きます。`${PROTOCOL}://${HOST}/…` の形の URL に対応しました。範囲外の数値設定（スレッド数 0 など）は警告して既定値を使います。CSV の閉じていない引用符や、Excel の計算結果の無い数式・エラー値のセルはエラーにします（使うシートだけ）。Excel の `_xHHHH_` を正しく読み書きし、相対パスのシートも読めます。ヘッダの Cookie がクッキー管理に置き換えられる場合は警告します。
- **OpenAPI**: パスパラメータの style（simple / label / matrix）、explode しない配列・spaceDelimited / pipeDelimited のクエリ（値の中の区切り文字と区別）、フォームの encoding、content で定義したパラメータ、operation / path 単位の servers、`--required-only` での任意のリクエストボディの省略、ワイルドカードを除いた Accept に対応しました。データの生成規則は変えていないため、同じシードなら v1.0.0 と同じテストデータになります。
- **実行時（Groovy）**: Excel データ読込に失敗した場合は失敗として記録してテストを停止します（値の無い変数で API を呼ばない）。アクセストークンの読み込みに失敗したときは前回のトークンを使います。`~/`・`\` のパスに対応し、トークンのキャッシュを開始・終了時に消去します。
- **ファイル**: JMX・API一覧は書き終えてから置き換え（失敗しても元のファイルが残る）、同じ秒の退避ファイルには連番を付けます。`CON.jmx` などの Windows の予約名を避けます。HTML レポートが無い場合の集計は JTL を CSV として読みます。
- **add-curl**: 「Copy all as cURL」などで並べた複数の curl コマンド（改行・`;`・`&` 区切り）を、コマンドごとに 1 行ずつ追加します。
- **テスト**: `tests/` に、Python / PowerShell / bash の出力の一致、不具合の再発防止、JMeter 5.6.3 での実通信を確認するテストを追加しました（下記「テスト」）。

## フォルダ構成

| パス | 内容 |
|---|---|
| `jmeter_api_tool.sh` | RHEL 9.8 用スクリプト |
| `jmeter_api_tool.ps1` / `jmeter_api_tool.bat` | Windows 11 用スクリプト / 起動ファイル（実行ポリシーを回避して .ps1 を起動） |
| `input/api_definition.xlsx` | 入力テンプレート（Excel）：「API一覧」「設定」「ヘッダデータ」「入力パターン」「記入方法」シート |
| `input/api_definition.csv` / `input/api_definition_settings.csv` | 入力テンプレート（CSV）：API 一覧 / 設定 |
| `input/api_definition_headers.csv` / `_patterns.csv` | API ごとのヘッダ名・ヘッダCSV、送信量比率・ボディCSV・パターンごとのヘッダCSV、ヘッダの値の連番（指定文字列・開始番号・終了番号）を指定する設定 |
| `input/openapi_config.csv` | OpenAPI 用設定ファイルのテンプレート：接続先（PROTOCOL / HOST / PORT）・HTTP ヘッダ・アクセストークンのフォルダ・OpenAPI 定義の変数（PUBLIC_BASE_URL / NAME_PREFIX） |
| `output/api_test.jmx` | テンプレートの記入例から生成した JMX（サンプル） |
| `output/api_test_linux_cmd.txt` | Linux サーバで JMeter の CLI を実行するコマンドと各パラメータの説明（サンプル。generate で JMX と一緒に出力。JMeter の前にウォームアップを実行する手順を含む） |
| `output/warmup/` | generate で JMX と一緒に出力したウォームアップのスクリプト（`warmup.sh` / `.bat` / `.ps1`）と、JMX の接続先を書いた対象の一覧（`api_test_targets.txt`）（サンプル） |
| `output/data/testdata.csv` / `testdata.xlsx` | CSV / Excel データ読込のサンプルデータ |
| `input/stb4/api_definition_stb4.csv` / `_settings.csv` | perf 構成（性能・キャパシティ試験）の記入例（STb4 全体パフォキャパ検証: 計測対象 API 2 件・背景負荷 API 8 件） |
| `input/stb4/api_definition_stb4.xlsx` | 記入例の Excel 形式：「API一覧」「設定」「ヘッダデータ」「入力パターン」シート（CSV と `_settings.csv`・`_headers.csv`・`_patterns.csv` に対応し、同じ JMX を生成） |
| `output/stb4/` | 記入例から生成した perf 構成の JMX・`props/`（プロパティファイル）・`run/`（実行スクリプト）・`warmup/`（ウォームアップ）と、テストデータのひな形（`data/*.csv`） |
| `input/stb4/api_definition_stb4_manual_settings.csv` | 記入例の perf_manual 構成の設定（`jmx_structure` = `perf_manual` のほかは `_settings.csv` と同じ。下記「追加: 定常稼働への移行を人が判断する構成（perf_manual）」） |
| `output/stb4_manual/` | 記入例から perf_manual 構成で生成した JMX・`props/`・`run/`（`steady` / `status` / `stop` に対応した実行スクリプト）・`warmup/`・`data/` と手順書 |
| `output/stb4/STb4_FullPerfCapa_windows_cmd.txt` | Windows Server への配置・bat / PowerShell による perf 試験の実行手順（generate で Linux 用手順書と一緒に自動出力） |
| `warmup/warmup.sh` | JMeter 実行前のウォームアップ（Linux サーバ用。bash）: 接続先の名前解決・TCP 接続を、成功するまで繰り返して確認（下記「ウォームアップ（warmup/）」） |
| `warmup/warmup.ps1` / `warmup/warmup.bat` | 同じウォームアップの Windows 11 用スクリプト / 起動ファイル（実行ポリシーを回避して .ps1 を起動） |
| `warmup/targets.sample.txt` / `warmup/requests.sample.txt` / `warmup/README.md` | ウォームアップの対象の一覧のサンプル / HTTP チェックのリクエストファイルのサンプル / ウォームアップの説明 |
| `docs/JMeter_Usage_Guide.xlsx` / `.md` | 利用方法（manual コマンドで再出力できます） |
| `docs/JMeter_Perf_Usage_Guide.xlsx` / `.md` | 性能・キャパシティ試験（perf 構成）利用ガイド（入力の書き方・生成される JMX のしくみ・実行時のプロパティ・結果の読み方・Excel レポート・コマンド解説） |
| `docs/JMeter_Perf_Sizing_Guide.xlsx` | 性能試験 設定値の決め方ガイド（perf 構成のスレッド数・Ramp-Up・待機時間・総実行時間・立ち上がり期間ほか主要な設定の決め方を、歴史と背景・たとえ話・記入例を使った計算実例・自分の値で試せる計算シート付きで説明。Meiryo UI・モノトーン） |
| `docs/JMeter_Perf_Execution_Visual_Guide.xlsx` | JMeter 性能試験 実行・監視・停止・レポート 完全ビジュアルガイド（P0〜P3・SF限定・API 単位サーバ分割実行 5 構成の実画面付き操作標準書。Base64 文字列 `docs/JMeter_Perf_Execution_Visual_Guide_base64.txt` 同梱） |
| `docs/JMeter_Scenario_Build_Guide.xlsx` | JMeter シナリオ組み立てガイド（生成した JMX に、レスポンス値の引継ぎ・CSV データ投入・ランダム ID・特定 API のループを JMeter GUI で組み込む手順） |
| `jmeter_report.ps1` / `jmeter_report.bat` | Windows 11 用: JMeter の実行結果（JTL・CSV・ログ・HTML レポート）または分散実行サーバ別の複数結果 ZIP ファイルから性能試験結果の Excel レポートを作成するスクリプト / 起動ファイル（起動ダイアログで通常出力／複数 ZIP マージ出力を切替可能。下記「実行結果の Excel レポート」） |
| `docs/JMeter_Report_Metrics_Guide.xlsx` | Excel レポートの各数値項目の説明書（Meiryo UI。`jmeter_report.bat -Guide` で再出力できます） |
| `jmeter_csv_editor.ps1` / `jmeter_csv_editor.bat` | Windows 11 用: CSV Data Set Config が読むテストデータ（CSV / TSV）を編集する画面アプリ / 起動ファイル（下記「テストデータの編集」） |
| `xlsx名_base64.txt` | 各 xlsx（`docs/` のガイド（設定値の決め方ガイドを含む）、`input/api_definition.xlsx`、`input/stb4/api_definition_stb4.xlsx`、`output/data/testdata.xlsx`）と同じフォルダに置いた、その xlsx の Base64 文字列（GitHub のコピーボタンでコピーして xlsx に復元する用。改行なしの 1 行。下記「xlsx の Base64 文字列」） |
| `tests/` | テスト（Python の unittest。下記「テスト」）。`tests/embed_warmup.py` は、`warmup/` のスクリプトをツールに埋め込んだ写しに反映する補助スクリプト |

### xlsx の Base64 文字列

xlsx はバイナリのため、同じフォルダに Base64 文字列（`xlsx名_base64.txt`。改行なしの 1 行）も置いています。GitHub の画面でこのファイルを開き、コピーボタン（Copy raw file）でコピーした文字列から xlsx に戻せます（例は利用方法の場合）。

```powershell
# PowerShell（コピーした文字列から）
[IO.File]::WriteAllBytes("$PWD\JMeter_Usage_Guide.xlsx", [Convert]::FromBase64String((Get-Clipboard -Raw).Trim()))
# コマンドプロンプト（文字列を貼り付けて保存したファイルから）
certutil -decode JMeter_Usage_Guide_base64.txt JMeter_Usage_Guide.xlsx
```

```bash
# Linux / macOS
base64 -d JMeter_Usage_Guide_base64.txt > JMeter_Usage_Guide.xlsx
```

`manual` コマンド・`generate`・`init` は xlsx だけを出力します（Base64 文字列は作りません）。xlsx を作り直したときは、Base64 文字列も作り直してください（PowerShell: `[IO.File]::WriteAllText("$PWD\JMeter_Usage_Guide_base64.txt", [Convert]::ToBase64String([IO.File]::ReadAllBytes("$PWD\JMeter_Usage_Guide.xlsx")))`、Linux: `base64 -w 0 JMeter_Usage_Guide.xlsx > JMeter_Usage_Guide_base64.txt`）。`jmeter_report.bat -Guide` は説明書と一緒に Base64 文字列も出力します。

## クイックスタート

### RHEL 9.8

```bash
chmod +x jmeter_api_tool.sh
./jmeter_api_tool.sh init                                   # 入力テンプレートを作成（input/）
./jmeter_api_tool.sh generate -i input/api_definition.xlsx  # JMX を生成（output/）
./jmeter_api_tool.sh generate -i input/api_definition.xlsx -n order_test.jmx   # 出力する JMX のファイル名を指定
./jmeter_api_tool.sh generate -i tests/fixtures/openapi_features.json -n demo.jmx --seed 12345  # OpenAPI 定義（JSON）から JMX を生成
./jmeter_api_tool.sh generate -i tests/fixtures/openapi_features.json -n demo.jmx -c input/openapi_config.csv   # 接続先・ヘッダ・トークンを OpenAPI 用設定ファイルで指定
./jmeter_api_tool.sh add-curl -i input/api_definition.xlsx --curl "curl https://example.test/orders" --dry-run  # 追加予定の行を表示
./jmeter_api_tool.sh generate -i tests/fixtures/openapi_features.json -c input/openapi_config.csv -u output/demo.jmx --dry-run   # 既存の JMX の更新箇所を確認（--dry-run を外すと更新）
./jmeter_api_tool.sh linux-cmd -t output/api_test.jmx       # Linux サーバでの実行コマンドを出力（generate でも出力）
./jmeter_api_tool.sh run -t output/api_test.jmx             # CLI 実行（result/JMX名_日時/）
./jmeter_api_tool.sh run -t output/api_test.jmx --threads 10 --loops 100   # 大量実行
./jmeter_api_tool.sh manual                                 # 利用方法を出力（docs/）
```

### Windows 11

```powershell
.\jmeter_api_tool.bat init
.\jmeter_api_tool.bat generate -i input\api_definition.xlsx
.\jmeter_api_tool.bat generate -i input\api_definition.xlsx -JmxName order_test.jmx
.\jmeter_api_tool.bat generate -i tests\fixtures\openapi_features.json -n demo.jmx -Seed 12345
.\jmeter_api_tool.bat generate -i tests\fixtures\openapi_features.json -n demo.jmx -c input\openapi_config.csv
.\jmeter_api_tool.bat add-curl -i input\api_definition.xlsx -Curl "curl https://example.test/orders" -DryRun
.\jmeter_api_tool.bat generate -i tests\fixtures\openapi_features.json -c input\openapi_config.csv -u output\demo.jmx -DryRun
.\jmeter_api_tool.bat linux-cmd -t output\api_test.jmx
.\jmeter_api_tool.bat run -t output\api_test.jmx
.\jmeter_api_tool.bat run -t output\api_test.jmx -Threads 10 -Loops 100
.\jmeter_api_tool.bat manual
```

`run` コマンドには Java（17 推奨）と JMeter 5.6.3 が必要です（`input/api_definition.xlsx` の「設定」シート / `-s` / `-SettingsFile` の `jmeter_home`・`java_home`・`path`・`heap`、環境変数 `JMETER_HOME`・`JAVA_HOME`・`PATH`・`HEAP`、または `--jmeter-home` / `-JMeterHome`・`--heap` / `-Heap` で指定。`JAVA_HOME` が空欄の場合は既存環境の `JAVA_HOME` を利用します）。perf 構成では `generate` 時に `props/JMX名_env.properties` へ出力され、`run/run_JMX名.*` 起動時に適用されます。
`init` / `generate` / `add-curl` / `merge` / `linux-cmd` / `manual` は JMeter・Java が無くても動作します。

## OpenAPI 定義（JSON）からの生成

`-i` に OpenAPI 3.0.x の JSON（拡張子 `.json`）を指定すると、Excel / CSV と同じ「API一覧」の 1 行 = 1 API に変換してから JMX を生成します。
定義の読み込みとテストデータの生成は JMeter_Tools の `openapi2jmx`（`OpenApi2Jmx.ps1`）と同じ処理で、同じシードなら同じテストデータになります。

| API一覧の列 | OpenAPI から設定する値 |
|---|---|
| No / 有効 / API名 | 定義の順番 / Y / `メソッド パス [operationId]`（ANY は `ANY(GET) パス`） |
| URL | パス（パスパラメータはデータ型に合ったランダム値。style: simple / label / matrix に対応）。接続先は設定 `base_url`（operation / path に servers があればその接続先） |
| クエリパラメータ・ヘッダ・ボディ形式・リクエストボディ | パラメータ・requestBody の定義から生成（style / explode・content、JSON / フォーム（encoding）/ multipart / XML / テキスト） |
| 期待ステータス | 2xx の応答コード（`2XX` だけの場合は空欄） |
| 備考 | 概要・説明・operationId・認可（security）・API Gateway 統合など |

- 設定は Excel / CSV と同じく `-s` または「入力ファイル名_settings.csv」から読み込みます。設定ファイルで空欄の `base_url`（`servers[0].url`。無い場合は `http://localhost:8080`）、`test_plan_name`、`output_file`（`<タイトル>.jmx`）は OpenAPI 定義の値を使います（`output_file` は `-n` / `-JmxName` を指定するとその値が優先）。
- `servers[0].url` のプレースホルダ `${public_base_url}` とタイトル（`info.title`）の `${name_prefix}` は、OpenAPI 用設定ファイルの `PUBLIC_BASE_URL` / `NAME_PREFIX` の値に置き換えます。未設定（既定）の場合は取り除くため、パスの先頭（コンテキストルート）やテストプラン名・JMX のファイル名に `${...}` は残りません（例: `${name_prefix}-orders-api` → `orders-api`）。
- 認証ヘッダ（Authorization・API-Key）はランダム値では通らないため OpenAPI 定義からは生成しません。Authorization は設定 `common_headers`、または下記の OpenAPI 用設定ファイル（`HEADERS` / `TOKEN_DIR`）で指定してください。API-Key は下記の `API_HEADERS` で各 API のヘッダに初期値 `XXXXXXX` を設定するため、`API_HEADERS` の値を実際のキーに書き換えてください（`HEADERS` / `common_headers` に書いた API-Key より、実行時は各 API 側の値が優先されます）。
- 各 API のヘッダ（API ごとの HTTP Header Manager）には、OpenAPI 定義から求めたヘッダに加えて、OpenAPI 用設定ファイルの `API_HEADERS`（既定: `Accept: application/json`・`Transaction-ID: XXXXXXXXX`・`Transaction-Class: 1`・`User-ID: xxxxxxxx`・`API-Key: XXXXXXX`）を初期値として設定します（`-c` を指定しない場合は既定値）。
- OpenAPI 用のオプション（sh / PowerShell）: `-c` / `-OpenApiConfig`（OpenAPI 用設定ファイル。下記）、`--seed` / `-Seed`（乱数シード）、`--any-method` / `-AnyMethod`、`--required-only` / `-RequiredOnly`、`--use-examples` / `-UseExamples`、`--placeholder-value` / `-PlaceholderValue`（意味は JMeter_Tools と同じ）。
- GET / DELETE / HEAD / OPTIONS / TRACE のリクエストボディは Excel / CSV と同じ規則で送信しません（警告を表示）。YAML・Swagger 2.0・外部ファイルへの `$ref` は対象外です。
- operation / path に servers がある API は、その servers[0].url に送ります（相対 URL はドキュメントの接続先のホストを使用）。設定ファイル（`-s`）で `base_url` を指定した場合は、すべての API をその接続先に送ります。
- `--required-only` / `-RequiredOnly` は、任意（required でない）のリクエストボディも生成しません。
- 利用方法（`docs/JMeter_Usage_Guide.xlsx` / `.md`）の「6.OpenAPI定義から生成」にも、手順・変換ルール・OpenAPI 用設定ファイルをまとめています。

### OpenAPI 用設定ファイル（`-c` / `-OpenApiConfig`）

OpenAPI 定義から生成する場合だけ使う設定ファイルです。`init` で作成される `input/openapi_config.csv`（設定 CSV と同じ列: 設定キー / 設定項目 / 設定値 / 既定値 / 説明）の「設定値」を記入し、`generate -i openapi.json -c input/openapi_config.csv` のように指定します。
設定値が空欄の項目は使われず（`API_HEADERS` は既定値を使用）、テンプレートのままなら JMX は指定しない場合と同じです。記入した項目は、設定ファイル（`-s`）・OpenAPI 定義の値より優先します。

| 設定キー | 内容 |
|---|---|
| `PROTOCOL` / `HOST` / `PORT` | 共通変数（User Defined Variables）PROTOCOL / HOST / PORT の既定値。記入した項目だけ `base_url`（`servers[0].url`）と operation / path の servers の接続先を置き換え、パス（例: `/v1`）はそのまま使います。PORT が空欄の場合はポート番号を付けないため（未設定。http は 80 / https は 443 で接続）、ホスト名だけでも指定できます（3 項目とも空欄なら `base_url` のまま）。実行時の `-JPROTOCOL=` `-JHOST=` `-JPORT=` も従来どおり使えます |
| `HEADERS` | 全 API に付ける HTTP ヘッダ（「名前: 値」を改行区切り。例: `X-Api-Key: キーの値`）。共通ヘッダ（HTTP Header Manager）に追加し、設定 `common_headers` と同じ名前のヘッダはこちらを使います |
| `API_HEADERS` | 各 API のヘッダ（API ごとの HTTP Header Manager）に入れる初期値（「名前: 値」を改行区切り）。既定値は `Accept: application/json` / `Transaction-ID: XXXXXXXXX` / `Transaction-Class: 1` / `User-ID: xxxxxxxx` / `API-Key: XXXXXXX` で、空欄の場合も既定値を使います（付けない場合は `なし`）。OpenAPI 定義から求めた同じ名前のヘッダ（応答の形式から求めた `Accept` など）はこちらの値を使います。生成後は JMeter で API ごとに変更でき、`HEADERS`（共通ヘッダ）と同じ名前のヘッダは実行時に API 側が優先されます |
| `TOKEN_DIR` | アクセストークンのフォルダ。指定すると共通ヘッダに `Authorization: Bearer ${ACCESS_TOKEN}` を追加し、JMeter の実行中に API を呼び出すたびに、このフォルダ直下の `*.token` のうち **更新日時が最も新しいファイル** の内容（前後の空白・改行・BOM を除く）を `${ACCESS_TOKEN}` に設定します（`HEADERS` に Authorization を書いた場合はその値を使用） |
| `PUBLIC_BASE_URL` | OpenAPI 定義の `servers[0].url` のプレースホルダ `${public_base_url}` に入れる値。URL（例: `https://api.example.com/v1`）は接続先とパスの先頭に、パス（例: `/v1`）はパスの先頭（コンテキストルート）に使います（`PROTOCOL` / `HOST` / `PORT` を記入した場合は、その項目だけさらに置き換え）。空欄（既定）は未設定とし、`${public_base_url}` を取り除いてパスに付けません |
| `NAME_PREFIX` | OpenAPI 定義のタイトル（`info.title`）のプレースホルダ `${name_prefix}` に入れる値（例: `dev` → テストプラン名 `dev-orders-api 1.0.0（OpenAPI 3.0.1）`、JMX `dev-orders-api.jmx`）。空欄（既定）は未設定とし、`${name_prefix}` を隣の区切り文字（`-` `_` `.` `/` 空白）ごと取り除きます |

- `TOKEN_DIR` の書き方（Windows / Linux 共通）: 区切りは `\` と `/` のどちらでも可。相対パスは JMX のフォルダ基準（例: `tokens`、`..\tokens`）。Windows と Linux のフォルダを `;` で区切って書くと、実行する環境に存在する方を使うため、同じ JMX を両方で使えます（例: `C:\work\tokens;/home/user/tokens`）。実行時に `-JACCESS_TOKEN_DIR=フォルダ` で変更することもできます。
- トークンは JMX には書き込まず、JMeter の実行時に読み込みます。新しい `.token` ファイルを置く・ファイルを書き換えると、実行中でも次の API 呼び出しから切り替わります（フォルダの確認は 1 秒に 1 回）。拡張子が `.token` 以外のファイルは使いません。
- 生成時には、そのとき最新の `.token` ファイル（またはフォルダ・ファイルが無いことの警告）を表示します。
- `PUBLIC_BASE_URL` / `NAME_PREFIX` は OpenAPI 定義（`servers[0].url`・タイトル）に入れる値のため、設定ファイル（`-s`）で `base_url` / `test_plan_name` / `output_file` を指定した場合は、その設定の値を使います。

## curl コマンドからの追加・JMX の差分更新・Linux 用の実行コマンド

- **add-curl**: curl コマンド（ブラウザの「Copy as cURL」など）を解析して、API一覧（Excel は「API一覧」シートの空白行、CSV は末尾）に追加します。「Copy all as cURL」のように複数のコマンドを改行・`;`・`&` で区切って並べると、コマンドごとに 1 行ずつ追加します。メソッド・URL・クエリパラメータ・ヘッダ・ボディ（JSON / フォーム / multipart / テキスト）・Basic 認証（`-u`）・クッキー（`-b`）などを各列に変換し、JMeter で表現できないオプションは警告を表示して無視します。bash・コマンドプロンプト（`^`）・PowerShell（`` ` ``）形式の複数行のコマンドに対応し、元のファイルは `.日時.bak` に退避します。
- **generate -u / -UpdateJmx**: 新しい JMX を作らずに、既存の JMX を入力ファイル（Excel / CSV / OpenAPI）との差分箇所だけ更新します。前回生成した内容（`JMX名.jmx.base.json`）・現在の JMX・今回の定義の 3 つを比べるため、JMeter GUI で追加した要素や変更した値は残ります。更新箇所（[追加] / [変更] / [削除] / [競合] / [維持]）は書き換える前に表示し、`--dry-run` / `-DryRun` では表示だけ行います。更新前の JMX は `.日時.bak` に退避します。
- **JMX名_linux_cmd.txt**: generate で JMX と一緒に、Linux サーバで JMeter の CLI を実行するコマンド（そのまま貼り付けて実行できる形）と、持ち込むファイル・JMeter のオプション・JMX のプロパティ（`-J名前=値`）ごとの説明と既定値を出力します。既存の JMX からは `linux-cmd` コマンドで出力できます。
  JMeter の前に、ウォームアップ（`./warmup/warmup.sh -f warmup/JMX名_targets.txt`）を実行して `RESULT: OK` を確認する手順も含みます（ウォームアップのファイルは JMX のフォルダの `warmup/` に出力。下記「ウォームアップ（warmup/）」）。
- 詳しくは利用方法の「3.JMX生成」（add-curl）・「8.JMXの更新」・「9.実行方法」を参照してください。

## JMX のマージ（merge）

Excel / CSV から生成した JMX（マージ先）に、OpenAPI 定義から生成した JMX を、別のスレッドグループとして追加した JMX（既定: `マージ先の名前_merged.jmx`）を出力します。マージ先・追加する JMX は書き換えません。

同梱の例では、API 一覧の CSV を別名でコピーして、可変ヘッダ・入力パターンの設定を持たない standard 構成を作ります。

```bash
cp -n input/api_definition.csv input/basic.csv
./jmeter_api_tool.sh generate -i input/basic.csv -n basic.jmx                          # マージ先: output/basic.jmx
./jmeter_api_tool.sh generate -i tests/fixtures/openapi_features.json -n OrdersApi.jmx           # 追加する JMX: output/OrdersApi.jmx
./jmeter_api_tool.sh merge -t output/basic.jmx -m output/OrdersApi.jmx           # → output/basic_merged.jmx
./jmeter_api_tool.sh generate -i tests/fixtures/openapi_features.json -n OrdersApi.jmx --split -o output/split
./jmeter_api_tool.sh merge -t output/basic.jmx -m output/split/OrdersApi_API01.jmx -m output/split/OrdersApi_API02.jmx -n first_two.jmx
./jmeter_api_tool.sh merge -t output/basic.jmx -m 'output/split/OrdersApi_API*.jmx' -n all_split.jmx
./jmeter_api_tool.sh merge -t output/basic.jmx -m output/OrdersApi.jmx --per-api       # API ごとにスレッドグループ
```
```powershell
if (-not (Test-Path input\basic.csv)) { Copy-Item input\api_definition.csv input\basic.csv }
.\jmeter_api_tool.bat generate -i input\basic.csv -n basic.jmx
.\jmeter_api_tool.bat generate -i tests\fixtures\openapi_features.json -n OrdersApi.jmx
.\jmeter_api_tool.bat merge -t output\basic.jmx -m output\OrdersApi.jmx
.\jmeter_api_tool.bat generate -i tests\fixtures\openapi_features.json -n OrdersApi.jmx -Split -o output\split
.\jmeter_api_tool.bat merge -t output\basic.jmx -m "output\split\OrdersApi_API01.jmx,output\split\OrdersApi_API02.jmx" -n first_two.jmx
.\jmeter_api_tool.bat merge -t output\basic.jmx -m "output\split\OrdersApi_API*.jmx" -n all_split.jmx
.\jmeter_api_tool.bat merge -t output\basic.jmx -m output\OrdersApi.jmx -PerApi
```

| 要素 | マージのしかた |
|---|---|
| スレッドグループ | 追加する JMX のスレッドグループを `[任意] 追加処理N テストプラン名 (Thread Group)` として追加（`--per-api` / `-PerApi` は API ごとに `追加処理N-1`、`N-2` …）。スレッドグループは同時に実行されます |
| 共通ヘッダ・クッキー管理 | マージ先のテストプラン直下の共通ヘッダ（Authorization）・クッキー管理・認証管理は、マージ先のスレッドグループの配下へ移動。追加する JMX のテストプラン直下の HTTP リクエスト初期値・共通ヘッダ・クッキー管理は、追加するスレッドグループの配下に置きます |
| アクセストークン | スレッドグループごとに、それぞれのフォルダ・ファイルからトークンを読み込みます（トークンはファイルごとに共有。同じフォルダのスレッドグループは同じトークン、別のフォルダとは混ざらない） |
| プロパティ・共通変数 | `${__P(名前,既定値)}` と共通変数は、名前が同じで既定値が違うものだけ `_2` / `_3` … を付けて分けます（`PROTOCOL` / `HOST` / `PORT`、`ACCESS_TOKEN_DIR` / `ACCESS_TOKEN_FILE` などは組で同じ番号）。同じものは共用（`-JTHREADS` などで一緒に変更） |
| Excel データ | マージ先と同じファイル・シートならマージ先のデータを使い、違えばデータ番号を付けて別に読み込みます |
| テスト全体の要素 | テスト開始・終了処理とリスナーはマージ先のものを使います（全スレッドグループの結果を出力） |

- マージした JMX は `generate -u` / `-UpdateJmx` では更新できません。定義を変えた場合は、マージ前の JMX を更新してから merge し直してください。
- 詳しくは利用方法の「15.JMXのマージ」を参照してください。

## 性能試験の構成（perf）

設定（「設定」シート / 設定 CSV）の `jmx_structure` を `perf` にして generate すると、性能・キャパシティ試験用の JMX を生成します。

Windows Server へ配置して実行する場合は、生成先の `JMX名_windows_cmd.txt` を参照してください。Linux 用の `JMX名_linux_cmd.txt` も同時に出力します。

```bash
./jmeter_api_tool.sh generate -i input/stb4/api_definition_stb4.csv -o output/stb4   # 設定は input/stb4/api_definition_stb4_settings.csv
cd output/stb4
./run/run_STb4_FullPerfCapa.sh p0      # P0 疎通確認（10%・約 5 分）→ p1 / p2 / p3
./run/run_STb4_FullPerfCapa.sh p3 -JLOAD_FACTORS=1.0,1.25,1.5,1.75   # 実行時の変更（JMX の修正は不要）
./run/run_STb4_FullPerfCapa.sh p0 --debug   # デバッグモード（リクエストごとの送信先 URL・ステータス・レスポンス・ボディ・ヘッダを書き出す）
./run/run_STb4_FullPerfCapa.sh p1 -JSEND_ONLY=IN:M   # 送信対象の絞り込み（集計グループ IN の計測 API だけを送信・集計。IN / SF / M = 計測 / B = 背景 も指定可）
```
```powershell
.\jmeter_api_tool.bat generate -i input\stb4\api_definition_stb4.csv -o output\stb4
cd output\stb4
run\run_STb4_FullPerfCapa.bat p0
run\run_STb4_FullPerfCapa.bat p0 --debug
run\run_STb4_FullPerfCapa.bat p1 "-JSEND_ONLY=IN:M"
```

| 項目 | 内容 |
|---|---|
| API一覧の列 | `負荷区分`（計測 / 背景。空欄 = 計測）・`送信量(件/時)`（100% 時。空欄 = 設定 `perf_rate_per_hour`、0 = 送信しない）・`集計グループ`（IN / SF など）・`データファイル`（API ごとの TSV / CSV。1 行目 = 変数名。ボディに `${変数名}` があればその名前を列名に使用。無ければ記入した値を項目ごとの変数 `APIxx_項目名`（配列などは連番）にして参照。無ければ generate が作成し（リクエストボディの値の 1 行、またはひな形）、あれば形式を確認） |
| JMX の構成 | テストプラン直下に共通変数（全パラメータ `${__P(名前,既定値)}`）・HTTP リクエスト初期値（HttpClient4）・共通ヘッダ・任意_トレース用ヘッダ（無効）・共通_応答コード検証（2xx）・任意_業務結果コード検証（無効）・共通_集計タグ付与・共通_API別・ステージ別集計・任意_デバッグログ（`-JDEBUG_LOG` 指定時のみ）、S00_準備（setUp）、C00_負荷倍率コントローラ（C01 = 負荷倍率の更新 ／ C02 = 実行中の状況表示（コンソールの `[監視]` の行））、`TG_番号_区分_API名[集計グループ]`（API ごと）、`TG_M00_計測_連続実行モード`、Z00_後処理（tearDown）、リスナー（GUI 用は無効）・任意_リアルタイム監視（無効） |
| HTTP リクエストの名前 | `番号_集計グループ_区分_API名`（例: `API01_IN_計測_販売条件チェック`） |
| 送信量の制御 | スレッド数 = 件/s × 最大の負荷倍率 × 設計応答時間（`DESIGN_RT_SEC_M` / `_B`、既定 3 秒）× 安全係数（`THREAD_SAFETY`、既定 1.2）（リトルの法則）。実行スクリプトは開始前の確認で、API ごとのスレッド数と決め方（自動 = この式に実際の値と設定値の指定元を入れたもの / 手動 = `APIxx_THREADS` の値）を表示します。各スレッドは定スループットタイマー（このスレッドのみ）で一定のペースで送り、Ramp-Up で 0 件/s から直線的に増やします。段階増加（P3）は負荷倍率を 1 秒ごとに直線補間します |
| 実行時のパラメータ | `PATTERN`・`LOAD_FACTORS`・`RAMPUP_SEC`・`HOLD_SEC`・`STEP_RAMP_SEC`・`SETTLE_SEC`・`BG_SCALE_MODE`・`MEAS_MODE`・`CHAIN_GAP_MS`・`SEND_ONLY`・`TOLERANCE_PCT`・`MONITOR_SEC`（実行中の状況表示の間隔）・`APIxx_RATE_PH`・`APIxx_THREADS`・`DEBUG_LOG` など。-q（props/）または -J で変更（優先順位: JMX の既定値 → -q → -J） |
| 送信対象の絞り込み | プロパティ `SEND_ONLY` に条件を指定すると（`-JSEND_ONLY=条件` または `props/JMX名_env.properties`）、条件に当てはまる API だけを送信し、実行計画・ログ・JTL・監視・立ち上がり判定・集計の対象にします（送信量を 0 にしなくても、全サーバ同一資材のまま実行時の指定だけで呼び分けられます）。条件 = **API 番号（`API01` / `API02` 等）**／ **API ラベル**／ 集計グループ（`IN` / `SF` など。空欄の API は `-`）／ 負荷区分（`M` = 計測 / `B` = 背景）／ `集計グループ:負荷区分`（`IN:M`・`IN:B`・`SF:B` など）。カンマ区切りで並べた条件のどれかに当てはまる API が対象です（例: `-JSEND_ONLY=API01`・`-JSEND_ONLY=API02`・`-JSEND_ONLY=B`・`-JSEND_ONLY=SF:B`・`-JSEND_ONLY=IN:B`）。指定時は一時 JMX（`.run_<RUN_ID>__*.jmx`）で非対象 API の ThreadGroup を無効化して起動し（終了後自動削除）、実行計画・`jmeter.log`・JTL・`error_detail.xml`・`[監視]`・`perf_status`・集計 CSV（`perf_summary` / `perf_minutely`）・区間別レポート作成コマンドのすべてを対象 API のみで出力します（非対象 API や不要区分の倍率は出力しません）。未指定（既定）の場合は、すべての API を送信します（これまでと同じ）。送信量による制御（`APIxx_RATE_PH=0`）もそのまま使えます。条件に当てはまる API が無い場合と、連続実行モード（`MEAS_MODE=chain`）で計測 API の一部だけを対象にした場合は、送信前にエラーで停止します |
| デバッグモード | 実行スクリプトに `--debug` を付けると（環境変数 `PERF_DEBUG=1` でも可）、全リクエストの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ（URL のクエリとリクエストボディの値を「項目名=値」で。JSON の形式のままでは書かない）・リクエストヘッダ（エラーの場合はエラー詳細も）を、応答を受け取るたびに 1 リクエスト 1 行で `results/<RUN_ID>/debug_requests_<RUN_ID>.txt` に書き出します（実行中も `tail -f` で確認可）。終了後の実行結果に、ファイルの場所・件数（OK / NG）・API ごとの最初のリクエスト・NG の最初の 3 件を表示します。付けない場合（本番モード。既定）は書き出しません |
| 出力するファイル | JMX、`JMX名_linux_cmd.txt`（Linux サーバでの実行手順・プロパティの説明）、`props/JMX名_env.properties`・`props/JMX名_p0_smoke～p3_step.properties`、`run/run_JMX名.sh` / `.bat`（props/・run/ は既にあれば上書きしない。-f / -Force で作り直し）、`warmup/`（ウォームアップのスクリプトと対象の一覧。実行スクリプトの前に実行）、API一覧のデータファイルが無い場合はテストデータのひな形（既にあるデータファイルは -f / -Force でも上書きしない） |
| 開始前のウォームアップ | 設定 `warmup_target_file` / `warmup_request_file`（props の `WARMUP_TARGET_FILE` / `WARMUP_REQUEST_FILE`）のどちらかを記入すると、実行スクリプトが開始の確認の後、JMeter の前に `warmup/` のスクリプトを実行し、RESULT: OK の場合だけ性能試験を開始する（両方とも空欄 = 実行しない。`--no-warmup` で実行しない。上記「追加: 性能試験の前のウォームアップを実行スクリプトから実行」） |
| 実行後のファイル（RESULT_DIR） | `perf_summary_<RUN_ID>.csv`（API 別・小計・総合計 × 段階 × 区間の件数・件/s・目標差・判定・応答時間）、`perf_minutely_<RUN_ID>.csv`、`perf_windows_<RUN_ID>.csv`、`perf_report_cmds_<RUN_ID>.txt`（区間別・集計グループ別の HTML レポート作成コマンド）、`perf_plan_<RUN_ID>.txt`、`debug_requests_<RUN_ID>.txt`（`--debug` の場合だけ） |

- 明示した変数名は日本語・ドット・ハイフンもそのまま使います。共通変数・連番・抽出値など、ほかで供給される変数は従来どおり列から除きます。JMeter の関数は変数指定に数えません。同じ CSV を使う複数 API のボディの変数は、重複なくまとめます。
- データファイル列のファイルは generate のたびに確認します。無ければテストデータを作成し（リクエストボディに変数指定が無く、変換できる値がある API は `[INFO] データファイルが無いため、リクエストボディの値からテストデータを作成しました`、無い API は `[INFO] データファイルが無いため、テストデータのひな形を作成しました`）、あれば内容を変えずに形式の誤り（UTF-8 以外の文字コード・1 行目の変数名の空欄 / 重複 / 区切り文字の誤り・空行・列の数・カンマ区切りの引用符）を警告します（`[WARN] データファイル パス（APIxx）: …`）。
- 実行後は `jmeter_report.bat -i results\<RUN_ID>` で、送信量の判定・ステージ別の結果を含む Excel レポートを作成できます（下記「実行結果の Excel レポート」）。
- JMeter 5.6.3 で実行してください（5.6～5.6.2 は定スループットタイマーの目標値に変数を使うとエラーになる不具合があります）。
- アクセストークン読込・CSV / Excel データ・連番・乱数・共通前処理 / 後処理は、API ごとのスレッドグループにそれぞれ置きます（設定は standard 構成と同じ）。前の API の応答から抽出した値をほかの API で使う場合は、負荷区分を「計測」にして `MEAS_MODE=chain`（連続実行）で実行してください。待機時間（Constant Timer）は送信量の制御を妨げるため無効で生成します。
- `jmx_structure` を `perf_manual` にすると、Ramp-Up の後に定常稼働の指示を待ち、人が立ち上がりを確認してから評価区間を始める構成になります（上記「追加: 定常稼働への移行を人が判断する構成（perf_manual）」）。
- 詳しくは利用方法の「16.性能試験の構成（perf）」を参照してください。

perf / perf_manual 構成では、負荷倍率と評価区間の基準時刻を負荷倍率コントローラ（C00）の開始時刻に合わせます（`perf`・`perf_manual` とも `startTime` 優先、未設定時は `endTime − PERF_TOTAL_SEC` で逆算）。初回の Groovy コンパイルに時間がかかる環境でも、コンパイル時間の分だけ評価区間の終了予定が後ろにずれることや、コンパイル中サンプルの `RAMPUP_SEC=0` 取りこぼしを防ぎます。既存の JMX に反映するには、修正後のツールで再生成してください。

## 実行結果の Excel レポート（jmeter_report.ps1）

standard 構成・perf 構成の JMX を実行した結果フォルダ（JTL・CSV・ログ・HTML レポート）を読み込み、性能試験結果の Excel レポート（.xlsx）を作成します。
Windows 11 の Windows PowerShell 5.1 / PowerShell 7 で動作し、Excel・追加モジュールは不要です（Meiryo UI・文字色 #333333・アクセント #1A2B4C・警告 / 注意 #800020 のモノトーン）。

```powershell
.\jmeter_report.bat                                           # ダイアログ起動（通常出力（結果フォルダ）／複数 ZIP マージ出力を切替）
.\jmeter_report.bat -i result\api_test_20261108_170251        # standard 構成（run コマンドの結果フォルダ）
.\jmeter_report.bat -i output\stb4\results\P3_20261108_170305 # perf 構成（実行スクリプトの結果フォルダ）
.\jmeter_report.bat -i result                                 # 結果ファイルの無いフォルダ → その中の最も新しい結果フォルダ
.\jmeter_report.bat -MergeZip "srv1_api01.zip,srv2_api02.zip,srv3_bg.zip" -o C:\work\reports  # 分散実行した複数 ZIP をマージして統合レポート出力
.\jmeter_report.bat -i <結果フォルダ> -Percentile 95 -ResponseTimeLimit 2000 -ErrorRateLimit 0.5   # 判定の基準を変更
.\jmeter_report.bat -i <結果フォルダ> -SlowThreshold 800                                          # 周期・スパイク分析の遅延サンプルの基準を指定（既定: API ごとに自動）
.\jmeter_report.bat -i <結果フォルダ> -o C:\work\report.xlsx -Base64                              # 出力先を指定（出力項目一覧は C:\work\report_Items.xlsx）・Base64 も出力
.\jmeter_report.bat -Guide                                    # 各数値項目の説明書（docs\JMeter_Report_Metrics_Guide.xlsx と _base64.txt）を再出力
```

| シート | 内容 |
|---|---|
| サマリー | 総合判定（合格 / 要確認 / 不合格）と理由、試験の概要、主要指標、判定基準と結果、ポイント（数値から読み取れること）、問題点・リスクと推奨対応、API 別の結果 |
| API別統計 | API ごとの件数・エラー率・応答時間（平均・中央値・90/95/99%tile・最大）・スループット・通信量・Latency・Connect・Apdex・判定、応答時間の内訳（接続・処理待ち・受信）のグラフ、スレッドグループ |
| 時系列 | 一定間隔（自動）ごとのスループット・応答時間・エラー・スレッド数の表とグラフ、API 別の平均応答時間の推移 |
| 周期・スパイク分析 | 1 秒単位の遅延の集中（スパイク）の検出、周期・毎分の何秒目か、遅延の内訳（接続・処理待ち・受信）、新規接続と JMeter の再接続（`httpclient4.time_to_live`）、JMeter 側の一時停止の兆候（リクエストの開始の空白）、遅延した API・集計グループ、スパイクの多い 10 分間の 1 秒ごとの推移（上記「追加: Excel レポートの「周期・スパイク分析」シート」） |
| 応答時間分布 | API 別のパーセンタイル・ばらつき・基準以内の割合、度数分布（グラフ）、Apdex の内訳 |
| エラー分析 | エラーの種類別・API 別の件数、応答コードの内訳、エラーの例、error_detail.xml / api_result.log のリクエスト・レスポンスの内容 |
| 送信量判定・ステージ別・1分値推移 | perf 構成のみ: 評価区間の API 別の送信量の判定（perf_summary。無い場合は JTL・perf_plan・perf_windows から再計算）、負荷倍率ごとの応答時間・スループット、1 分値の安定性 |
| ログ分析 / 試験情報 | jmeter.log の実行環境・WARN / ERROR の意味と影響・summariser・PERF ログ / 入力ファイル・件数の照合・判定基準・実行時のプロパティ・実行計画 |

- **総合判定**は、重大な問題があれば「不合格」、重大な問題がなく警告があれば「要確認」、どちらもなければ「合格」です。注意事項と評価できなかった項目（－）は総合判定に影響しません。「判定基準と結果」の補足で理由を確認してください。
- 各シートの表・グラフは、その結果にある内容だけを出力します（例: 応答時間の内訳は JTL に Latency 列がある場合、エラーの種類別・エラーの例はエラーがある場合、summariser・PERF ログは jmeter.log にある場合、実行計画・区間時刻表は perf 構成のファイルがある場合）。サマリーの「シートの構成」と各シートの説明文には、実際に出力した内容だけを表示します。
- **出力項目一覧（`<レポート名>_Items.xlsx`）**には、実際に出力した表・グラフ・項目とその説明を載せます。レポート本体と同じフォルダに保存します。複数の結果を一括出力するときは、本体と項目一覧の名前が別の結果と重ならないように、必要に応じてファイル名に `_2` などの連番を付けます。
  - 「概要」シート: 対象のレポート・判定の基準・総合判定、シート別の表・グラフと項目の数（クリックで項目一覧の該当行へ）、項目一覧の列の意味、文字の色。
  - 「項目一覧」シート: No・シート・表・グラフ・項目（レポートの表記）・種類（列 / 項目 / 指標 / グラフ / 判定項目 / 行 / 判定 / 文章）・単位・説明（意味・算出方法）・見方・目安・注意点・位置（レポートのセル番地）。フィルタ付き。説明の中の基準・パーセンタイル・Apdex のしきい値・送信量の許容誤差は、そのレポートの作成に使った値です。列名が API 名・応答コード・ステージなどで変わる列は 1 行にまとめ、実際の列名を併記します。
  - 説明が登録されていない項目（レポートに表・列を追加した場合など）は、一覧に「説明が未登録です」（太字のバーガンディ）と表示し、実行時に `[WARN]` を出します。説明は `jmeter_report.ps1` の `$script:ItemDescs` に追加します。

- 入力（ファイル名から自動で判別）: standard 構成は `result.jtl`（無い場合は `result_all.jtl`。同じ内容のため二重には集計しません）・`api_result.log`・`error_detail.xml`・`jmeter.log`・`report\statistics.json`、perf 構成は `result_<RUN_ID>.jtl`（`API_ID`・`STAGE_NO`・`PHASE` などの列）・`perf_summary` / `perf_minutely` / `perf_windows_<RUN_ID>.csv`・`perf_plan` / `perf_report_cmds_<RUN_ID>.txt`・`jmeter_<RUN_ID>.log`・`report_all\statistics.json`。先頭の空行は読み飛ばします。CSV 形式の JTL では、エポックミリ秒と日時文字列が混在していても行ごとに時刻を読み取ります。CSV 形式の JTL に `success` 列がない場合は、応答コードが 2xx または 3xx のときだけ成功とみなします。アサーションの成否は判別できません。XML 形式・見出し行なし・タブ区切りの JTL、JTL が無い場合の `api_result.log` にも対応し、ログの文字コード（UTF-8 / Windows の MS932）は自動で判別します。
- `result_<RUN_ID>.jtl` を集計する場合、性能試験の集計 CSV・区間時刻表・実行計画・ログは同じ RUN ID のファイルを使用します（複数実行が混在して一意に決まらない場合は別 RUN ID のログも紐付けません）。評価区間の件数の照合は、集計 CSV に各評価ステージの総合計行がそろっている場合に行います。集計 CSV がなく JTL から再計算した場合や複数 ZIP マージ出力（単一送信元 API は集計 CSV、複数送信元 API・小計は、対応する区間の件数が集計 CSV と一致する場合に統合 JTL から再計算。一部 ZIP のみに `perf_summary` がある場合は全件を統合 JTL から再計算）は、送信量判定シートに算出元を明記し、応答時間のパーセンタイルを小数第 1 位まで表示します。`docs/JMeter_Report_Metrics_Guide.xlsx` も最新仕様に同期しています。
- `perf_summary` がない場合も、実行計画に載っている API は JTL に実績がなくても 0 件として送信量を判定します。計画の件/時を件/秒に換算して小数第 4 位までの表示と一致する場合は、件/時から目標を求めます。たとえば 1,200 件/時の 60 秒間の目標は 20 件で、19～21 件が許容差 ±5% の範囲です。
- 複数 ZIP では、送信元ごとの実績件数と区間長から件/秒を計算して合算します。目標の合算には、送信元の実行計画と負荷倍率から求めた値が `perf_summary` の目標件/秒・目標件数の両方と表示桁まで一致する場合に、丸める前の値を使います。1 分値は全送信元に `perf_minutely` のデータ行がある場合に統合します。ある分の API 件数に欠損や不正値があるときは、その API とその値を含む集計を空欄にし、安定性や最大乖離の計算から除きます。実測の 0 件は計算に含めます。`summariser.interval` は各サーバで同じ値を設定してください。
- 集計に使うタイムスタンプや応答時間が欠けている行、応答時間・送受信バイト数・スレッド数・Latency・Connect のうち記録対象の値が空欄または非負整数でない行は、件数を警告して除外します。任意の列や XML 属性を省略した結果も読み込めます。送受信量・スレッド数・Latency・Connect は、有効なサンプルすべてに値がある指標だけを表示します。統計値は有効な JTL の全件から計算します。パーセンタイルは JMeter の HTML レポートと同じ算出方法（位置 = p ×（件数 + 1）÷ 100 で補間）です。ただし HTML レポートは API ごとに直近 20,000 件だけで計算するため、件数が 20,000 件を超える API は値が異なります（JMeter 5.6.3 で確認）。
- 判定の既定値: エラー率 ≦ 1%（`-ErrorRateLimit`）、90%tile ≦ 3,000 ms（`-Percentile` / `-ResponseTimeLimit`）、perf 構成の送信量は評価区間で目標 ±5%（`TOLERANCE_PCT`）。問題点（重大 / 警告 / 注意）の判定条件・推奨される対応と、各数値の算出方法・見方は `docs/JMeter_Report_Metrics_Guide.xlsx` を参照してください。
- `-ErrorRateLimit` は 0～100、`-ResponseTimeLimit` は 0 以上の有限の値を指定します。`-Interval`、`-ApdexSatisfied`、`-ApdexTolerated` は 0 以上の整数で、0 は既定の設定を使います。エラー率・応答時間・送信量の判定では基準と等しい値を許容します。
- 100 万件の JTL（約 140 MB）は約 35 秒で処理します（Windows PowerShell 5.1 で実測）。
- 説明書は GitHub のコピーボタンでコピーした文字列からも復元できます（`docs/JMeter_Report_Metrics_Guide_base64.txt`）:
  `[IO.File]::WriteAllBytes("$PWD\JMeter_Report_Metrics_Guide.xlsx", [Convert]::FromBase64String((Get-Clipboard -Raw).Trim()))`

## テストデータの編集（jmeter_csv_editor.ps1）

JMeter の **CSV Data Set Config** が読み込む CSV / TSV のテストデータを、安全に編集する Windows 11 用の画面アプリです。
Windows PowerShell 5.1 で動作し、Excel・追加モジュールは不要です（Meiryo UI・文字色 #333333・アクセント #1A2B4C・警告 / 注意 #800020 のモノトーン）。
PowerShell 7 から起動した場合は、Windows PowerShell 5.1 で起動し直します。

```powershell
.\jmeter_csv_editor.bat                                   # 画面を開く（ファイルはメニュー・ドラッグ＆ドロップで開く）
.\jmeter_csv_editor.bat output\data\testdata.csv          # ファイルを開く（.bat にファイルをドラッグ＆ドロップしても開きます）
.\jmeter_csv_editor.bat output\data\testdata.csv -ReadOnly    # 読み取り専用で開く
.\jmeter_csv_editor.bat -Check output\stb4\data\B01_hanbai_joken_check.csv          # 画面を出さずに確認（終了コード 0 / 1 / 2 / 3）
.\jmeter_csv_editor.bat -Check data\users.csv -Jmx plan.jmx -ReportJson result.json  # JMX を指定・結果を JSON で保存
.\jmeter_csv_editor.bat -Analyze output\stb4\data                                    # フォルダ配下の CSV のデータ分布を分析し Excel (.xlsx) 出力
.\jmeter_csv_editor.bat -Analyze output\stb4\data -OutPath dist.xlsx -TopN 15        # 出力先・上位表示件数を指定（-NoRecurse / -IncludeTsv / -MaxSheets / -ReportJson 対応）
.\jmeter_csv_editor.bat -AutoAdd data\users.csv -Column USER_ID -Pattern prefix-seq -Prefix USER_ -Start 1 -Pad 4 -Count 100
.\jmeter_csv_editor.bat -UpdateColumn data\users.csv -Column TOKEN -Pattern random -Charset alnum -Length 16 -Unique
.\jmeter_csv_editor.bat -UpdateColumn data\users.csv -Column ROLE -Pattern list -Values "admin,member,guest" -UpdateMode blank
.\jmeter_csv_editor.bat -UpdateColumn data\users.csv -Column CODE -Pattern range -Start 1 -End 5 -Pad 2 -Order bounce
.\jmeter_csv_editor.bat -Help
```

| 画面 | 内容 |
|---|---|
| JMeter の読み込み設定 | 開いたファイルを読む CSV Data Set を、ファイルのフォルダとその 2 つ上までの `.jmx` から自動で探し、その設定（区切り文字・引用符を解釈するか（quotedData）・変数名・1 行目を読み飛ばすか（ignoreFirstLine）・文字コード）で表示と確認をします。ファイル名の `${__P(名前,既定値)}` は既定値で探します。同じファイルを読む設定の違う CSV Data Set が複数ある場合は選択画面を出し、選んだものを次回も使います。見つからない場合は拡張子から推定します（`.tsv` = タブ区切り・引用符なし、`.csv` = カンマ区切り・引用符あり。`jmeter_api_tool` の生成と同じ）。画面で設定を変えても JMX は変わりません |
| 一覧（左） | 仮想モードの表で、見えている部分だけを描くため、大量の行・列でも滑らかに表示します。列の見出しは「列番号」と「JMeter が使う変数名」（変数名の無い列は「（変数なし）」）。斜線のセル = その行に列がない（JMeter は前の行の値のまま）、薄いネイビー・左上の三角 = 変更した値、バーガンディの行番号と ! = JMeter が正しく読めない行（空行・列の数の違い・引用符の誤り・引用符なしの値の中の改行 / 区切り文字）。改行は ↵、タブは → で表示 |
| 行の詳細（右） | 行を選ぶと、列ごとの 列番号・変数名・値・状態（列なし・変数なし・改行を含む・前後に空白・JSON の形式の誤り・変更あり）を表示します。値の欄を直接編集するか、下の編集欄で編集して［反映］（Ctrl+Enter）。改行・タブを含む値・長い値（300 文字超）は編集欄で編集します。値が `{` / `[` で始まる場合は JSON の形式も確かめます。変数名・値で項目を絞り込め、前の行・次の行（Ctrl+PageUp / PageDown）に移れます |
| 絞り込み・移動 | すべての列 / 指定した列の文字・変更した行・問題のある行で絞り込み、列へ移動（選択列と連動）、検索・置換（Ctrl+F / Ctrl+H）、行へ移動（Ctrl+G。`L120` で元のファイルの行番号）、列の固定 |
| データの自動追加 / 列の一括更新 | ツールバー［自動追加］［一括更新］・メニュー［編集］・一覧 / 列見出しの右クリック・`Ctrl+Shift+A` / `Ctrl+Shift+U` から開く専用ダイアログで、指定列への大量データ自動追加（他列は空白）と既存行の指定列への一括更新（他列は維持）をプレビュー付きで実行します |
| フォルダ内 CSV データ分布分析（Excel 出力） | ツールバー［分布分析］・メニュー［JMeter］・`Ctrl+Shift+D`（または CLI `-Analyze <フォルダ>`）から、指定フォルダ配下の CSV ファイルごとのデータ分布（欠損・重複行・推定型・ユニーク率・最頻値集中度・均等度・文字長・上位値頻度・数値統計/ヒストグラム・JMeter 整合性）を一括分析し、モノトーン基調（Meiryo UI・#333333・アクセント #1A2B4C・警告/注意 #800020）の Excel ブック（.xlsx）に出力します（Excel・追加モジュール不要） |
| ステータスバー | 保存する文字コード・改行（クリックで変更）、区切り・引用符、行 × 列、選択行数 / セル数、変更した行の数、JMeter チェックの結果（クリックで詳細） |

- **数値分布・ヒストグラム**では、各区間の下限を含み、上限は最後の区間だけに含めます。たとえば「0.2 以上 0.3 未満」に 0.3 は含めず、次の「0.3 以上 0.4 未満」に数えます。整数を値ごとに集計した場合は、その値を表示します。

- **行の自動追加 / 列の一括更新（Ctrl+Shift+A / Ctrl+Shift+U）**:
  - **行を自動追加（他列は空白）**: 指定した行数分（最大 100 万行）を末尾 / 選択行の下 / 選択行の上 / 先頭へ自動追加し、指定した列に生成値を設定、その他の列はすべて空白にします。［適用（続けて設定）］や「直前に追加した範囲を別列で一括更新 →」リンクから、追加した範囲の別列へ続けて別のパターンを流し込めます。
  - **列を一括更新（既存行の指定列に反映）**: 追加済みの行の指定列だけへ同じ生成パターンで値を一括反映します（他の列は変更しません）。対象範囲（すべてのデータ行 / 絞り込みで表示中の行 / 選択中の行 / 1 始まりの行番号範囲）と更新条件（すべて上書き / 空白セルのみ / 空白以外のみ）を選べます。
  - **生成パターン（6 種類）**:
    1. **連番（`seq`）**: 開始値・増分（負数で降順）・ゼロ埋め桁数・各値の連続回数
    2. **固定文字列 + 連番（`prefix-seq`）**: 接頭辞（前）・連番・接尾辞（後）・ゼロ埋め桁数・各値の連続回数
    3. **ランダム文字列（`random`）**: 文字種 11 種類（英数字 / 英小文字+数字 / 英大文字+数字 / 英字 / 英小文字 / 英大文字 / 数字 / 16進数(小/大) / UUID / カスタム文字）・最小/最大文字数・接頭辞/接尾辞・重複なし保証・再現シード
    4. **指定した複数文字列の繰り返し（`list`）**: 改行 / カンマ / タブ区切りで複数候補を指定・繰り返し順（先頭に戻る / 往復 / ランダム選択）・各値の連続回数・空候補の保持・再現シード
    5. **指定した範囲数値内での繰り返し（`range`）**: 開始値・終了値（開始 > 終了で降順）・ステップ・ゼロ埋め桁数・繰り返し順（先頭に戻る / 往復 / ランダム選択）・各値の連続回数・接頭辞/接尾辞・再現シード
    6. **固定文字列（`fixed`）**: すべて同じ値を設定（空欄のまま一括更新すると対象セルを一括クリア）
  - 実行前にリアルタイムプレビュー（更新モードでは更新前 → 更新後の差分、引用符なし設定での区切り文字・改行の注意表示）を確認でき、実行後も `Ctrl+Z` / `Ctrl+Y` の 1 回でまとめて元に戻す / やり直しできます。コマンドライン（`-AutoAdd` / `-UpdateColumn`、`-OutPath`、`-ValuesFile`、`-RowStart` / `-RowEnd`、`-UpdateMode`、`-NoBackup`）でも同じ生成パターンでバッチ実行できます。

- **保存前の確認**: 保存（Ctrl+S）の前に、書き出す内容を **JMeter 5.6.3 の CSV Data Set と同じ規則**（`CSVSaveService.csvReadFile`・`JOrphanUtils.split`・`FileServer` の読み方）で読み直し、表に表示している値のとおりに変数へ設定されるかを確かめます。問題がある場合は、ダイアログで内容・場所（データ行・ファイルの行・列）と修正案を示します（修正案は選んで適用でき、Ctrl+Z で戻せます。場所の行をダブルクリックするとその場所を表示）。F5 でいつでも確認できます。

  | 重要度 | 確認すること | 修正案 |
  |---|---|---|
  | エラー | 空行（引用符あり: 1 列目が空・ほかは前の値のまま / 引用符なし: すべて `<EOF>`） | 空行を削除 |
  | エラー | 列が足りない行（足りない列の変数は前の行の値のまま） | 足りない列を空欄で補う |
  | エラー | 引用符の誤り・閉じていない引用符（その行は `<EOF>`、行の残りが次の回に読まれる） | 表の値のまま正しい形式で書き直す |
  | エラー | 引用符を解釈しない設定（.tsv）で、値の中の改行・区切り文字 | 半角スペースに置き換える |
  | エラー | 文字コード: CSV Data Set の文字コードとファイルの文字コードの違い（文字化け）・保存する文字コードで表せない文字 | JMeter の文字コード（UTF-8 など）で保存する |
  | エラー | 1 行目（変数名）の引用符の誤り（テストを開始できない）・変数名が無い・データ行が無い・ファイルが空 | 変数名から引用符を除く |
  | 警告 | 変数の数より多い列（読まれない）・空の変数名・重複した変数名・`${変数名}` で参照できない文字（空白・カンマ・`"` `$` `{` `}` `\`）・1 行目の見出しがデータとして読まれる（ignoreFirstLine=False）・ファイルの 1 行目と JMX の変数名の違い・区切り文字が 2 文字以上（引用符あり）・文字コードが空欄・Java の Shift_JIS で読めない文字（～ ① など）・JSON の形式の誤り | 余分な空の列を削除・1 行目を削除 |
  | 情報 | 前後に空白がある値（JMeter はそのまま送る） | 前後の空白を削除 |

- **安全な保存**: 変更していない行は元のテキストを 1 文字も変えずに書き出します（引用符の付け方・改行・BOM・文字コードも元のまま。何も編集せずに保存すると元のファイルと同じバイト列）。一時ファイルに書いてから置き換えるため、途中で失敗しても元のファイルは壊れません。保存のたびに、保存前のファイルを `%LOCALAPPDATA%\JMeterCsvEditor\backup\` に残します（ファイルごとに 20 世代。ファイル → バックアップのフォルダを開く）。読み込んだ後にほかのアプリでファイルが変更された場合は、上書きする前に確認します。Excel などで開いていて書き込めない場合は、元のファイルを残したままメッセージを出します。
- **編集**: 操作名付きの元に戻す / やり直し（Ctrl+Z / Ctrl+Y / Ctrl+Shift+Z。貼り付け・置換・修正案の適用・自動追加・一括更新も 1 回で戻せます）、行の挿入・複製・削除・移動、列の挿入・削除・列名（変数名）の変更（元に戻した際も列一覧を自動同期）、Excel との間のコピー・貼り付け（Ctrl+C / Ctrl+V。改行・タブを含むセルにも対応）、読み取り専用（誤って編集しないように編集を止める）、新規作成（0 行から作成して自動追加でデータ構築も可能）。
- 対応する文字コード: UTF-8（BOM あり / なし）・Shift_JIS（CP932）・EUC-JP・UTF-16（BOM あり）を自動で判別して読み、元の文字コードで保存します。Excel ブック（.xlsx / .xls）は開けません（CSV として保存してから開いてください）。ファイルの大きさは 256 MB まで。
- 速さの目安（Windows PowerShell 5.1 で実測）: 56 MB・5 万行 × 120 列の CSV の読み込み 約 0.8 秒、JMeter の読み方での全件の確認 約 1.4 秒、編集していない状態の書き出し 約 0.15 秒。行を移るたびの詳細の更新 約 15 ms。
- 画面の設定（ウィンドウの位置・大きさ、最近使ったファイル、選んだ CSV Data Set など）は `%APPDATA%\JMeterCsvEditor\settings.json`、予期しないエラーは同じフォルダの `error.log` に保存します。
- しくみ: 大量のデータを滑らかに扱うため、CSV の解析・JMeter の読み方の再現・データ自動生成エンジン・仮想モードの表は、スクリプトに埋め込んだ C#（起動時に `Add-Type` でコンパイル。約 1 秒）で処理し、画面の構成・ダイアログ・ファイルの操作は PowerShell で書いています。

## 生成される JMX の主な内容

- 既定は 1 スレッド × 1 回。`-JTHREADS` `-JLOOPS` `-JRAMP_UP`（`-JDURATION`）で大量件数の負荷試験に切り替え
- 接続先は `${__P(HOST,...)}` 形式の共通変数（`-JHOST=` で環境切替）
- API ごと: ヘッダ、定数タイマ（待機）、前処理・後処理（JSR223 / Groovy）、正規表現抽出、JSON 抽出、ステータス・本文・応答時間の検証
- 共通: 連番（Counter）、乱数、CSV データ読込、Excel データ読込（Apache POI 不要）、クッキー管理、共通前処理・後処理、スループット制御（既定は無効）
- アクセストークン: 設定 `access_token_dir` を指定すると、そのフォルダ配下のファイル（`access_token_file`、既定 `access_token.txt`）からトークンを読み込み、共通ヘッダに `Authorization: Bearer ${ACCESS_TOKEN}` を付けます（実行中のファイル更新に追従。`-JACCESS_TOKEN_DIR` / `-JACCESS_TOKEN_FILE` で変更可）。`access_token_file` を `*.token` のように `*` を含めて書くと最も新しいファイルを使い、フォルダは `\` / `/` どちらの区切りでも、`;` 区切りで複数（存在する最初のフォルダを使用）でも書けます。読み込んだトークンはファイルごとに共有するため、スレッドグループごとに別のフォルダを使っても混ざりません
- 結果出力: JTL（CSV）、エラー詳細（XML）、結果ログ（api_result.log）、jmeter.log、HTML レポート（run コマンド）
- Excel データ読込は、ファイル・データ行が無いなどで読み込めない場合に失敗として記録し、テストを停止します（Excel を使わない場合は設定 `excel_data` を OFF、実行時だけなら `-JEXCEL_FILE=`）
- 要素名は `[必須]` / `[任意]` で始まり、`[任意]` の要素は JMeter GUI で削除しても他の要素に影響しません。
  生成時に設定で `OFF`（生成しない）/ `DISABLE`（無効状態で生成）も選べます。

## ウォームアップ（warmup/）

JMeter を実行する前に、接続先の名前解決（と、ポートがある場合は TCP 接続）を、成功するまで繰り返して確認するスクリプトです。
リクエストファイルを用意すると、その後に HTTP リクエストを curl で送信し、ステータス `200` が返るかも確認します（HTTP チェック）。
テスト用 LAN に接続して固定 IP・DNS サーバを設定した直後などは、初回の名前解決に時間がかかり、JMeter が「ホストが見つからない」エラーになることがあります。
**最後に `RESULT: OK` と表示されてから** JMeter を実行してください（Linux サーバでの手順は `JMX名_linux_cmd.txt` に書かれています）。

| ファイル | 用途 |
|---|---|
| `warmup/warmup.sh` | Linux サーバ用（bash。`getent`・`timeout` を使います。改行コード LF） |
| `warmup/warmup.ps1` | Windows 11 用の本体（Windows PowerShell 5.1 / PowerShell 7。ファイル全体を ASCII だけで記述） |
| `warmup/warmup.bat` | Windows 11 用の起動ファイル（`-ExecutionPolicy Bypass` で warmup.ps1 を起動。`jmeter_api_tool.bat` → `.ps1` と同じ構成） |
| `warmup/targets.sample.txt` | 対象の一覧のサンプル（スクリプトと同じフォルダに `targets.txt` としてコピーすると、引数なしで読み込みます） |
| `warmup/requests.sample.txt` | HTTP チェックのリクエストファイルのサンプル（スクリプトと同じフォルダに `requests.txt` としてコピーして編集すると、引数なしで読み込みます） |
| `warmup/README.md` | 動作・オプション・リクエストファイルの書式・出力例の詳しい説明 |

動作: 各対象の名前解決（OS のリゾルバ = hosts ファイル + DNS。JMeter（Java）と同じ経路）→ ポートがあれば TCP 接続 → 失敗した対象だけを一定間隔で再試行（既定: 最大 10 回・3 秒間隔）→ 全対象が成功したら、全対象をもう一度確認（`--- verify ---`）→ リクエストファイルがあれば、HTTP チェック（`--- HTTP check ---`）。

HTTP チェック（任意）: リクエストファイル（スクリプトと同じフォルダの `requests.txt`、または `-r` / `-RequestFile` で指定）に書いた HTTP リクエストを、curl（Windows は標準の `curl.exe`）で上から順に 1 回ずつ送信し、ステータス `200` が返るかを確認します。

- GET / POST に対応し、ヘッダとボディ（UTF-8）も指定できます。書式は `POST URL` の行（GET はメソッドを省略可）、続けて `名前: 値` のヘッダの行、空行の後にボディ。`###` で始まる行で区切り、`#` で始まる行はコメントです（例は `warmup/requests.sample.txt`）。
- 失敗したリクエストがあっても（ウォームアップに失敗していても）全件を送信し、リトライはしません（POST を重複して送らないため）。200 以外は `[FAIL]` とステータス・応答ボディの先頭を表示し、リダイレクト（3xx）は追跡せずに転送先を表示します。
- リクエスト先のホストは自動的にウォームアップの対象に加わります（`targets.txt` に書く必要はありません）。
- generate は `requests.txt` を出力しません。JMX のフォルダの `warmup/requests.txt` を作成すると、`JMX名_linux_cmd.txt` の手順のコマンド（`./warmup/warmup.sh -f warmup/JMX名_targets.txt`）のまま読み込みます。
- HTTPS のサーバ証明書は検証します（自己署名証明書のテストサーバでは `-k` / `-SkipCertificateCheck`）。環境変数 `https_proxy` / `http_proxy` があると curl はプロキシ経由で送るため、テスト用 LAN のホストは `no_proxy` に加えてください。

```bash
# Linux（generate が JMX のフォルダに出力した warmup/ を使う場合。JMX のフォルダで実行）
./warmup/warmup.sh -f warmup/api_test_targets.txt
./warmup/warmup.sh -f warmup/api_test_targets.txt && jmeter -n -t api_test.jmx -l result.jtl   # 成功したときだけ JMeter を実行
./warmup/warmup.sh app.test.local api.test.local:8443                                         # 対象を引数で指定
./warmup/warmup.sh -f warmup/api_test_targets.txt -r warmup/requests.txt -k                    # HTTP チェックも行う（自己署名証明書を許可）
```

```bat
rem Windows 11（コマンドプロンプト。Git Bash では ./warmup/warmup.bat -TargetFile warmup/api_test_targets.txt）
warmup\warmup.bat -TargetFile warmup\api_test_targets.txt
warmup\warmup.bat -TargetFile warmup\api_test_targets.txt && jmeter -n -t api_test.jmx -l result.jtl
warmup\warmup.bat -TargetFile warmup\api_test_targets.txt -RequestFile warmup\requests.txt -SkipCertificateCheck
warmup\warmup.bat -Help
```

Windows PowerShell 5.1 には `&&` が無いため、`.\warmup\warmup.bat -TargetFile warmup\api_test_targets.txt; if ($LASTEXITCODE -eq 0) { jmeter -n -t api_test.jmx -l result.jtl }` のように書きます。

| 指定 | warmup.sh | warmup.bat / warmup.ps1 | 既定値 |
|---|---|---|---|
| 対象（複数可） | 引数 | 引数（`-Target`） | - |
| 対象の一覧ファイル | `-f FILE` | `-TargetFile FILE` | スクリプトと同じフォルダの `targets.txt`（対象も一覧ファイルも指定しない場合） |
| 対象ごとの最大試行回数 | `-n N` | `-MaxAttempts N` | 10 |
| 再試行の間隔（秒） | `-i SEC` | `-IntervalSec SEC` | 3 |
| 1 回の確認のタイムアウト（秒） | `-t SEC` | `-TimeoutSec SEC` | 5 |
| HTTP チェックのリクエストファイル | `-r FILE` | `-RequestFile FILE` | スクリプトと同じフォルダの `requests.txt`（無ければ HTTP チェックをしない） |
| HTTP リクエスト 1 件のタイムアウト（秒） | `-T SEC` | `-HttpTimeoutSec SEC` | 30 |
| HTTPS のサーバ証明書を検証しない | `-k` | `-SkipCertificateCheck` | 検証する |
| 再試行の前の DNS キャッシュの消去をしない | - | `-NoFlushDns` | 消去する（`ipconfig /flushdns`。管理者権限は不要） |
| ヘルプ | `-h` | `-Help`（warmup.bat） | - |

- 対象の書き方（1 行に 1 件。`#` から後ろはコメント）: `host`（名前解決だけ）/ `host:port`（名前解決 + TCP 接続）/ `http[s]://host/...`（名前解決 + TCP 接続。ポートを省略すると 80 / 443）。
- 終了コード: 0 = すべての対象（と HTTP リクエスト）が OK / 1 = 1 つ以上の対象（または HTTP リクエスト）が失敗 / 2 = 引数・対象の一覧ファイル・リクエストファイルの指定誤り、curl が無い（warmup.bat もこの値を返します）。`RESULT: NG` の行の後に、失敗した対象・リクエストとその失敗内容を表示します。
- **perf / perf_manual 構成の実行スクリプトからの実行**: 設定 `warmup_target_file`（対象の一覧）/ `warmup_request_file`（リクエストファイル）のどちらかを記入して generate すると、実行スクリプト（`run/run_JMX名.sh`・`.bat`）が開始の確認の後、JMeter を起動する前にウォームアップを実行し、RESULT: OK の場合だけ性能試験を開始します（両方とも空欄 = 実行しない。`--no-warmup` を付けると実行しない。上記「追加: 性能試験の前のウォームアップを実行スクリプトから実行」）。
- **generate が出力する `warmup/JMX名_targets.txt`**: JMX の HTTP リクエスト（空欄は HTTP リクエストの既定値）の接続先を、JMX の既定値で `ホスト:ポート` の形で書きます（例: `postman-echo.com:443    # ${PROTOCOL}://${HOST}:${PORT}`。`#` の後ろは JMX の設定。`${名前}` は共通変数、`${__P(名前,既定値)}` は既定値に置き換えます）。同じ接続先は 1 行にまとめ、無効な HTTP リクエストは除き、JMX の既定値から決められない接続先（未定義の変数など）はコメントとして書きます。実行時に `-JHOST=` や `props/` のプロパティファイルで接続先を変える場合は、このファイルも同じ値に書き換えてください（既にあるファイルは generate でも上書きしません。`-f` / `-Force` で JMX の接続先から作り直します）。warmup.ps1 は BOM の無いファイルを ANSI で読むため、ASCII だけで書きます。
- **取り込み元**: 別プロジェクト WarmUp_Script_Tool_Claude（main `5d20fb5`）の `warmup.sh`・`warmup.ps1`・`targets.sample.txt`・`requests.sample.txt`・`README.md`。このリポジトリでは Windows 起動用の bat とヘルプを追加し、対象 URL の解析と curl の起動方法を更新しています。
- **変更するとき**: `warmup/` のファイルが元です。変更したら `python tests/embed_warmup.py` を実行して、ツール（`jmeter_api_tool.sh` / `.ps1`）に埋め込んだ写しを更新してください（generate はこの写しから出力します。写しが古いと `tests/test_warmup.py` が失敗します）。

## テスト

`tests/` に Python 標準の unittest で書いたテストがあります（テストの実行に使う Python は開発時だけ必要です。利用時に Windows へ Python を入れる必要はありません）。

```bash
cd tests
python -X utf8 -m unittest -v                                             # すべて
JMETER_HOME=/opt/apache-jmeter-5.6.3 python -X utf8 -m unittest -v test_jmeter   # JMeter 5.6.3 での実通信（127.0.0.1 のサーバ。外部の API は呼びません）
GROOVY_JAR=/opt/apache-jmeter-5.6.3/lib/groovy-3.0.20.jar python -X utf8 -m unittest -v test_perf_scripts   # perf 構成の Groovy（JMETER_HOME でも可）
```

| ファイル | 内容 |
|---|---|
| `test_syntax.py` | Python 3.6 の構文、`bash -n`、PowerShell の構文解析、.bat の起動、文字コード・改行コード、両スクリプトの共通データ（SPEC）の一致、版数の一致 |
| `test_windows_cmd.py` | perf 生成時の Windows 用手順の追加・Linux 手順の保持・再生成・分割出力・Windows / UNC パス・未配置ファイル・実装間一致と、手順に記載した ZIP 作成 / 展開・bat / PowerShell 実行コマンドの検証 |
| `test_regressions.py` | Python コアの単体テスト（クエリの置き場所・エンコード・URL・設定・CSV / Excel・OpenAPI の style / servers・add-curl・退避ファイル・JTL の集計、同じシードで同じテストデータになること、merge のスレッドグループ・プロパティ名・トークンの分け方、perf 構成のスレッドグループ・送信量の制御・props / run のファイル（JMeter を起動できない場合に実行スクリプトがエラーで終わること）・-u / merge の対象外、データファイルのひな形の内容と変数名の決め方・既にあるファイルを変えないこと・形式の確認（JMeter の CSV の読み方と同じ結果になること）、リクエストボディの値をデータファイルの変数にすること（JSON / XML / form / multipart / raw・配列などの連番・1 行目に無い変数・解析できない本文・\ の扱い）、環境変数設定（`jmeter_home` / `java_home` / `path` / `heap` の設定シート・CSV・`--heap` / `-Heap` の JVM 引数・python3 不在時の CSV フォールバック・大文字小文字ゆらぎ・異常系）） |
| `test_parity.py` | Python / PowerShell / bash で init・generate・manual・add-curl・generate -u・merge（複数・`--split` の出力・`--per-api`）・perf 構成（Excel / CSV / OpenAPI・`--split`・データファイルのひな形と形式の確認の表示・リクエストボディの値のデータファイルの変数）を実行し、出力が一致することと、`input/`・`output/`（`output/stb4/` を含む）・`docs/` のファイルが最新であること |
| `test_api_data.py` | API ごとの可変ヘッダ・送信比率・全パターンの初期値と変数名、Excel / CSV・Python / PowerShell の一致、設定エラー、既存CSVの保護、従来のデータ読込との共存、入力パターンごとのヘッダデータファイル（データファイルと同じ CSV・別の CSV・空欄の CSV の作成と内容、JMX の設定・コメント・env.properties・手順書、使わない API のヘッダ CSV の警告、定義の誤り 10 通り）、可変ヘッダの値の連番（ヘッダデータ・入力パターンの指定文字列・開始番号・終了番号: 0 埋め・" と , を含む指定文字列・ボディのひな形のくり返し・パターンのヘッダ CSV への引き継ぎ、Python / PowerShell / bash と Excel / CSV の一致、既存の CSV の保護と行数・先頭の値の違いの警告、上限 100,000 行、定義の誤り 14 通り、テンプレートと STb4 の記入例）を確認。実際の順番・比率は `test_jmeter.py` で検証 |
| `test_perf_body_refs.py` | perf 構成のデータファイル: リクエストボディに明示した変数名を優先し、固定値を維持することと、Python / PowerShell / bash の一致を確認 |
| `test_jmeter.py` | 生成した JMX を JMeter 5.6.3 で実行し、ローカルの HTTP サーバが受け取ったリクエスト（URL・ボディ・multipart・ヘッダ）、Excel / CSV データ、トークンの切り替え、Excel 読込失敗時の停止、merge した JMX（2 つのサーバ・2 つのトークンのフォルダ・別の Excel データ、API ごとのスレッドグループ、トークンを読めないときに別のスレッドグループのトークンを使わないこと）、入力パターンごとのヘッダデータファイル（選んだパターンの User-ID を送ること・同じ CSV ならボディと同じ行・別の CSV は選んだときだけ進むこと・空欄は API のヘッダ CSV・ファイルが無い / ヘッダの値に改行がある場合の停止。perf 構成の独立・連続実行モードと比率 0.0 のパターン）、perf 構成（API ごとの送信量・集計 CSV・トークン・TSV データ・generate が作成したデータファイルのひな形・リクエストボディの値をデータファイルから送ること・連続実行モード・入力誤りでの停止・デバッグログ（`-JDEBUG_LOG`）の 1 リクエスト 1 行の内容と、指定しない場合に書かないこと・実行中の状況表示（C02）がコンソールに API 別の Active スレッド数・全スレッドの起動・定常状態への移行（★）・評価区間の開始・全区間の終わりを表示し、jmeter.log に「PERF 監視」の行を残し、負荷の制御が変わらないこと））、run コマンドの終了コードと HTML レポートを確認（`JMETER_HOME` が無い場合は skip） |
| `test_perf_scripts.py` | perf 構成の Groovy（S00 / C00（C01・C02）/ 集計タグ / 集計 / デバッグログ / Z00）を、モックの JMeter 環境（`tests/groovy/`。JMeter のクラスはスタブ）で通しで実行し、負荷パターン別の総実行時間・スレッド数（STb4 設計書の値）・負荷倍率・入力誤りでの停止・集計 CSV の判定と、デバッグログの形式（JSON / XML / form / multipart / raw の値の取り出し・エラーの内容・本番モードで書かないこと）、送信対象の絞り込み（`SEND_ONLY` の条件ごとに、送信する API だけにスレッドを割り当てること・その API だけを集計すること・未指定では全 API のままであること・条件の誤りと連続実行モードでの停止）、実行中の状況表示（C02。`tests/groovy/monitor_scenario.groovy`: 試験の開始・Ramp-Up の途中の API 別の Active / 計画 / 起動待ち / 終了・全スレッドの起動・予定の時刻と定常状態への移行（送信量が目標の ±5% 以内になってから ★）・評価区間の開始・予定より早いスレッドの終了の警告と、送信間隔が長いための終了（* = 正常）・全区間の終わり・連続実行モードと送信しない API・`MONITOR_SEC=0` と入力誤り・表示の失敗が負荷の制御に影響しないこと・表示する文字が MS932 で表せること）を確認（Groovy の jar: 環境変数 `GROOVY_JAR` または `JMETER_HOME/lib`。無い場合は skip） |
| `test_run_scripts.py` | perf 構成の実行スクリプト（`run/run_JMX名.sh`・`.bat` → `.ps1`）を JMeter の代役で実行し、実行計画の表示（.sh と .ps1 で同じ）・確認・結果の表示・zip・失敗時の終了コード・`props/*_env.properties` の環境変数設定（`JMETER_HOME` / `JAVA_HOME` / `ENV_PATH` / `HEAP` の優先適用・未設定時の既存環境保持・終了後の復元・不正値での停止）・デバッグモード（`--debug` で `-JDEBUG_LOG` を渡すこと・デバッグログの場所・件数・API ごとの最初の行の表示、前の版の JMX でのエラー）・送信対象の絞り込み（`-JSEND_ONLY` / props のファイルの条件ごとの「送信対象」「送信対象の内訳」の表示とスレッド数、条件の誤り・前の版の JMX でのエラー、.sh と .ps1 で同じ表示）・実行中の表示（実行計画の「実行中の表示」の行と `MONITOR_SEC` の指定元・入力誤り・前の版の JMX、終了後の「立ち上がり・定常状態」の一覧（jmeter.log が UTF-8 / MS932 のどちらでも）、Git Bash の .sh が `-Dsun.stdout.encoding=UTF-8` を渡すこと、.sh と .ps1 で同じ表示）・開始前のテストデータの確認（入力パターンのヘッダデータファイル `APIxx_HEADER_FILE_n` を含み、比率 0.0 のパターンは除く）を確認 |
| `test_warmup.py` | ウォームアップ（`warmup/`）: JMX の接続先から作る対象の一覧（共通変数・`${__P()}` の既定値・HTTP リクエストの既定値・IPv6・無効な HTTP リクエスト・決められない接続先）、generate / linux-cmd での出力（既にあるファイルを上書きしないこと・前の版のスクリプトの案内・-f）、`JMX名_linux_cmd.txt` の手順（JMeter の前にウォームアップ・アーカイブに warmup/）、Python / PowerShell / bash で対象の一覧が一致すること、ツールに埋め込んだ写しが `warmup/` と同じこと、スクリプトの文字コード・改行・構文、ローカルの TCP サーバに対する warmup.bat（→ warmup.ps1）と warmup.sh の実行と終了コード、ローカルの HTTP サーバに対する HTTP チェック（requests.txt。GET / ヘッダ・ボディ付きの POST・200 以外とリダイレクトの失敗・失敗があっても全件を送信・書式の誤り）（warmup.sh は getent・curl のある Linux のみ） |
| `test_csv_editor.py` | `jmeter_csv_editor.ps1`: 文字コード・改行・構文、埋め込み C# 5.0 / PowerShell の静的検査、.bat の引数走査と起動（`-Help`）、27 通りのファイル（空行・引用符の誤り・閉じていない引用符・引用符の中の改行・CR だけの改行・BOM・1 行目の引用符・変数名の整え方・列の過不足・複数文字の区切り文字・文字コードの違い・JSON など）の確認の結果と、編集せずに書き出した内容が元のファイルと同じバイト列であること、同じファイルを **JMeter 5.6.3 の CSV Data Set で実際に読み、1 回ごとの変数の値が再現した読み方と一致すること**（`JMETER_HOME` が無い場合はこの比較だけ skip）、`-Check`（JMX の自動検出・終了コード・JSON・リポジトリのサンプルデータ）、データ自動生成エンジン（連番・固定文字列+連番・ランダム文字列・複数文字列の繰り返し・範囲数値の繰り返し・固定文字列）と自動追加 / 列一括更新（他列空白 / 他列維持・更新条件・1 回の Undo/Redo）・CLI（`-AutoAdd` / `-UpdateColumn`）、画面外に開いた画面での操作（JMX との連携・編集・保存・バックアップ・元に戻す・修正案・文字コードの変換・ほかのアプリでの変更・ロック中の保存・読み取り専用・絞り込み・検索・置換・行と列の操作・貼り付け・セルの編集・自動追加 / 一括更新ダイアログ）（PowerShell が無い場合は実行系テストを skip・静的検査は常時実行） |
| `test_report.py` | `jmeter_report.ps1`: 文字コード・改行・構文、合成した standard / perf 構成の結果フォルダから作ったレポートの xlsx の構造（整形式・結合セルの重なりなし・フッター）・Excel での表示（時系列のウィンドウ枠を固定しないこと・日時の列が「########」と表示されない幅であること）・API 別の統計値（JMeter と同じパーセンタイル）・判定・ログの解析・件数の照合・Base64、perf_summary が無い場合の送信量の再計算、説明書（docs）と Base64 が最新であること、サマリーの「シートの構成」・各シートの説明文・シートの参照が実際に出力した内容と合っていること（standard / perf / JTL だけの結果フォルダ）、フォルダ名の末尾の `\`、説明書の中の番号の参照、JMeter 5.6.3 の実際の出力の形の perf 構成の結果フォルダ（連続実行モード・API名に空白があるラベル・応答の無いエラー・shutdown での停止・後から作られた jmeter.log）、出力項目一覧（`_Items.xlsx`）がレポートに実際に出力した項目だけを載せること（各項目の位置のセルの表記との照合・説明の未登録なし・判定基準の値の反映・出力しなかった表や列が載らないこと・1分値推移シート・Base64・概要のリンク）（PowerShell が無い場合は skip） |
| `test_check_data.py` | `check-data`（入力データ・入力ヘッダ全行チェック + 送信量比率検定 + Excel 出力）: カイ二乗上側確率 `Q(a, x)` の統計精度（Python / PowerShell 双方）、4 観点（文字数・文字種・データフォーマット・連番状態）＋ CSV 構造・JSON リーフ・ヘッダ改行・日付非連番・重複後偽欠番なし・ゼロ埋め桁あふれ・自然桁増加、送信量比率検定（問題なし・有意差あり・必要件数未達・0.0% 送信検出・単一パターン・JTL＋デバッグログ照合）、Excel 書式監査（Meiryo UI・`#333333` / `#1A2B4C` / `#800020`・モノトーン塗りつぶし・整形式 XML・結合セル重複なし・数式なし・オートフィルタ・印刷設定・Base64）、Python / PowerShell / bash の 3 実装間 Excel XML 完全一致、JMeter 5.6.3 での実通信 E2E（standard / perf / perf_manual / 従来 CSVDataSet / `--calls auto` / 合格・不合格終了コード）、5 万行 CSV の高速処理を確認 |

- perf_manual 構成（定常稼働への移行を人が判断する）のテスト: `test_perf_scripts`（S01・C01・C02 のモック実行。立ち上げ → 指示の受け付け → 評価区間・中止・指示を待つ上限・古い指示のファイル・スレッドの終了時刻を設定できない場合・表示の失敗の切り分け）、`test_run_scripts`（.sh / .bat の実行計画（.sh と .ps1 で同じ）・入力誤り・perf 構成の JMX で開始しないこと・`steady` / `status` / `stop`・実行結果の表示）、`test_jmeter`（JMeter 5.6.3 で、指示のファイルによる定常稼働への移行・中止・指示を待つ上限と、実行スクリプトでの通し実行）、`test_report`（R20）、`test_regressions`（生成物・構成を切り替えたときの警告・-u / merge の拒否）、`test_parity`（`output/stb4_manual/` が最新であること・3 つの実装の一致）。
- 定常期間の推移（[監視] の表示）のテスト: `test_perf_scripts`（`monitor_scenario.groovy`: Ramp-Up の間は表示しないこと・定常期間に入ってから 1 回分ずつ増えること・合計と動作中の API の数・応答の無い API の「送信なし」・送信間隔が長いための終了で Active が 0 になり動作中の API の数が減ること・連続実行モード（M00）・スレッド数を読み取れない場合。`manual_scenario.groovy`: 定常稼働に移行した後は立ち上がりの推移・判定の代わりに表示し、立ち上げの間の値を引き継がないこと・スレッドが終わった API・実行状況のファイル）、`test_jmeter`（JMeter 5.6.3 で、perf / perf_manual のコンソールと perf_status に表示し、API 別の Active・合計・動作中の API の数がスレッドグループの値と一致すること）、`test_regressions`（性能試験の利用ガイドの md と xlsx の説明・表示例）、`test_parity`（`output/stb4/`・`output/stb4_manual/`・`docs/` が最新であること）。
- perf_manual で試験を途中で終えたときの区間（`PERF_SCHED_CUT`）のテスト: `test_jmeter`（JMeter 5.6.3 で、C01 の停止の指示の前に 2 秒待つようにした JMX を中止し、区間を締めた後に送信を始めたサンプルが SETTLE に数えられ、JTL の区間と集計 CSV の件数の合計がそろうこと）、`test_perf_scripts`（`manual_scenario.groovy`: 中止・指示を待つ上限の超過で締めた時刻と、T01 の区間の決め方（締めた後 10 秒まで = 最後の区間・それより後 = END・予定どおりの終わり = END））。あわせて、`manual_scenario.groovy` の定期の表示を明示した時だけにしました（実際の時刻による表示が入ると、負荷の高いときに立ち上がりの判定の回数が変わり、失敗することがありました）。
- 開始前のウォームアップ（設定 `warmup_target_file` / `warmup_request_file`・`--no-warmup`）のテスト: `test_run_scripts`（ローカルの HTTP サーバに対して、実行スクリプトから warmup を実際に実行する（Windows の .bat と Git Bash の .sh は warmup.ps1、Linux の .sh は warmup.sh）: 実行計画の表示・`--plan` と確認で n の場合は実行しないこと・開始の確認の後、JMeter の前に実行して RESULT: OK の場合だけ JMeter を起動すること・`--no-warmup` / `PERF_NO_WARMUP=1`・RESULT: NG と指定の誤り（終了コード 2）で JMeter を起動せず結果フォルダも作らないこと・ファイルが無い場合の停止・片方だけの設定と既定のファイル・未設定・perf_manual の立ち上げの前に実行し `steady` / `status` / `stop` では実行しないこと・.ps1 と .sh で実行計画の行が同じこと）、`test_regressions`（設定の位置と既定値・テンプレートと利用方法の記載・env.properties への書き方（引用符・\ と日本語のエスケープ・空欄は # 付きの記入例）・改行を含む値の警告・generate の表示と、無いファイルの警告）、`test_parity`（env.properties と generate の表示が 3 つの実装で同じこと）。
- v1.5.0 の修正のテスト: `test_perf_scripts`（`histogram_scenario.groovy`: 少ない件数のパーセンタイル（これまでと同じ値）・L01 の区分の件数が int の上限を超えても負にならないこと・1 区分に 30 億件の API / 小計 / 総合計の行。`token_scenario.groovy`: アクセストークンのファイルの削除・空・新しい内容・`*.token` の入れ替え・一度も読めていない場合・ほかのファイルと混ざらないこと（JMeter は使わない）。`debug_scenario.groovy`: 認可情報・Cookie・API キーなどのヘッダと URL の userinfo を `***` にし、マスクする前の値をどこにも書かないこと。`manual_scenario.groovy`: perf_manual で総実行時間を短い見通しにした後に最初のサンプルを数えても、定常稼働の指示の後の分の 1 分値が 0 にならないこと）、`test_jmeter`（JMeter 5.6.3 で、トークンのファイルの削除 → 空 → 新しい内容（固定の名前・`*.token`）の間も前回のトークンを送ること、デバッグログの `Authorization` が `***` で Cookie の値も書かず、サーバには元の値が届くこと。JMeter 5.6.3 は送信したヘッダの一覧に Cookie を含めないため、Cookie の行のマスクは `debug_scenario.groovy` で確認）、`test_windows_cmd`（`ACCESS_TOKEN_DIR=~/tokens;~/../shared/tokens` の Windows 用・Linux 用手順。3 つの実装の一致）、`test_regressions`（PowerShell 版の `-ExtraArgs` の区切り方（引用符・空白・`\`・空の指定）と、閉じていない引用符（`-ExtraArgs`・`JVM_ARGS`）で JMeter を起動しないこと）。
- 定常移行後の標準サマリー表示のみ（`STEADY_SUMMARY_ONLY` / `--steady-summary-only`）および `run_*.ps1` 単一 BOM 修正のテスト: `test_perf_scripts`（`monitor_scenario.groovy` / `manual_scenario.groovy`: 入力検証、perf の `★` 移行後静粛化とフォールバック 2 経路（`SETTLE`→`EVAL` / `SETTLE_SEC=0`）、perf_manual の `steady` 後静粛化と Ramp-Up 中早期 `steady` 時の `◆` 静粛化、`jmeter.log` `PERF 監視` 記録・`■` 表示維持、MS932 互換）、`test_run_scripts`（perf / perf_manual × `.sh` / `.ps1`: 実行計画の「定常移行後の表示」と `.sh`/`.ps1` 一致、優先順位（`-J` > `--steady-summary-only` > `env`）、不正値エラー、旧 JMX エラー、`watch_progress` の `[実行中]` 抑止と `[終了処理 1/4～4/4]`・`[完了]` 維持、生成 `run_*.ps1` の単一 UTF-8 BOM 検証）、`test_jmeter`（JMeter 5.6.3 実通信 E2E で perf / perf_manual 双方の定常移行後コンソールが標準 `summary +`/`summary =` のみになり集計 CSV が正常出力されること）。
- サーバ分割実行（`SEND_ONLY` API 単位指定・非対象 API 完全隔離）および複数 ZIP マージレポート（`jmeter_report.bat` / `jmeter_report.ps1`）のテスト: `test_perf_scripts`（`send_only_scenario.groovy` / `monitor_scenario.groovy` / `manual_scenario.groovy`: API 番号・ラベル・`B`・`SF:B`・`IN:B` での非対象 API 隔離、対象区分倍率のみ表示、`perf_status` の `SEND_ONLY` 記録）、`test_run_scripts`（一時 JMX `.run_<RUN_ID>__*.jmx` の ThreadGroup 無効化・終了後自動削除、実行計画・`--plan` の非対象 API 非表示、`.sh` / `.ps1` 一致）、`test_jmeter`（JMeter 5.6.3 実通信で非対象 API が JTL・`jmeter.log`・`perf_summary`・`perf_minutely` に一切出力されないこと）、`test_report`（`-MergeZip` / `-z` による複数サーバ ZIP 統合・Zip-Slip 検証・スレッド合算・小計/パーセンタイル再計算・`error_detail.xml` と `jmeter.log`（UTF-8 / CP932）統合・元 JMX 名復元・`マージ元 ZIP 一覧`・`_Items.xlsx` 整合）、`test_regressions`（`docs/JMeter_Perf_Execution_Visual_Guide.xlsx` と `_base64.txt` の一致および ZIP 構造検証）。
- 使う実装は環境変数 `TEST_RUNTIMES`（例: `python,powershell`）、PowerShell は `TEST_POWERSHELL`（例: `pwsh` のパス）で変更できます。

## 動作確認済みの環境

| 環境 | 確認内容 |
|---|---|
| RHEL 9.8（Red Hat UBI 9.8 コンテナ、bash 5.1.8、python 3.9.25、OpenJDK 17.0.20、ロケール未設定） | init / generate / manual / run（JMeter 5.6.3 で実行、HTML レポート生成まで） |
| Windows 11（Windows PowerShell 5.1、Java 17.0.11） | init / generate / manual / run（成功・失敗・`-FailOnError`） |
| PowerShell 7（公式コンテナ） | init / generate / manual |
| Windows 11（Windows PowerShell 5.1 / Git Bash + python 3.12） | add-curl（bash・Chrome・コマンドプロンプト・PowerShell 形式など 15 種類の curl、CSV の文字コード 5 種類、Excel で保存した xlsx）/ generate -u（Excel・CSV・OpenAPI、JMeter で保存し直した JMX、CRLF の JMX）/ linux-cmd |
| Ubuntu 22.04（WSL、bash 5.1.16、python 3.10.12） | add-curl / generate -u / linux-cmd（Windows 版と出力が一致） |
| JMeter 5.6.3（`bin/jmeter`、Java 17.0.11） | `JMX名_linux_cmd.txt` の 1 行のコマンドをそのまま実行（add-curl・generate -u で更新した JMX。エラー 0 件・HTML レポート生成） |
| Microsoft Excel（Office 16） | 生成した xlsx の読込（修復なし）、全セルの折り返し高さ（はみ出しなし）、Excel で編集・保存したテンプレートの再読込 |
| Windows 11（Windows PowerShell 5.1 / PowerShell 7.6 / Git Bash + python 3.12、Java 17.0.11、JMeter 5.6.3） | v1.1.0: `tests/` のすべてのテスト（Python・PowerShell・bash の出力の一致、JMeter での実通信） |
| Windows 11（Windows PowerShell 5.1 / Git Bash + python 3.12、Java 17.0.11、JMeter 5.6.3） | v1.2.0: `tests/` のすべてのテスト（merge の Python・PowerShell・bash の出力の一致、merge した JMX の JMeter での実通信） |
| Windows 11（Windows PowerShell 5.1 / Git Bash + python 3.12、Java 17.0.11、Groovy 3.0.22） | v1.3.0: `tests/` の test_syntax・test_regressions・test_parity・test_perf_scripts（perf 構成の Python・PowerShell・bash の出力の一致、perf 構成の Groovy のモック実行）。perf 構成の JMeter 5.6.3 での実通信（test_jmeter）は、この時点では未実施（次の行で実施） |
| Windows 11（Windows PowerShell 5.1 / Git Bash + python 3.12、Java 17.0.11、JMeter 5.6.3） | v1.3.0（実行検証）: `tests/` のすべてのテスト（105 件・skip なし。Python・PowerShell・bash の出力の一致、perf 構成を含む JMeter での実通信、perf 構成の Groovy、Excel レポート）。PowerShell 版での通し実行: standard 構成（init → generate → run → `jmeter_report.bat`。600 件・エラー 0 件）、perf 構成（generate → `run\run_JMX名.bat` の P0・P3（3 ステージ・4,437 件）→ 集計 CSV・HTML レポート → `jmeter_report.bat`）。接続先はローカルの HTTP サーバ（外部の API は呼びません）。PowerShell 7 は未確認 |
| Windows 11（Windows PowerShell 5.1 / Git Bash + python 3.12、Java 17.0.11、JMeter 5.6.3） | v1.4.0（実行検証）: `tests/` のすべてのテスト（135 件・skip なし。test_jmeter は 3 回とも成功）。通し実行: perf 構成の `run/run_JMX名.sh`（Git Bash）・`.bat`（P0・P1 の短縮、`--debug`、`-JSEND_ONLY`、`MEAS_MODE=chain`、`output/stb4/` の 483 スレッド）、shutdown / StopTestNow・エラー時の停止、`perf_report_cmds` の区間別 HTML レポート、`JMX名_linux_cmd.txt` の jmeter の直接実行、bash 版の run コマンド、`jmeter_report.bat`。接続先はローカルの HTTP サーバ（外部の API は呼びません） |
| Windows 11（Windows PowerShell 5.1・.NET Framework 4.8.1 / Git Bash + python 3.12、Java 17.0.11、JMeter 5.6.3） | `jmeter_csv_editor.ps1`: `tests/test_csv_editor.py`（10 件・skip なし。JMeter 5.6.3 での読み込みの比較を含む）、`jmeter_csv_editor.bat` からの起動（コンソールを出さずに画面を開き、正常に終了）、125%（120 DPI）の表示。PowerShell 7 からの起動し直しは未確認 |
| Windows 11（Windows PowerShell 5.1 / Git Bash + python 3.12、Java 17.0.11、JMeter 5.6.3） | 実行中のコンソール表示（C02・`MONITOR_SEC`）: `tests/` のすべてのテスト（227 件。skip は Linux 専用のウォームアップの 2 件。追加したテスト: `test_perf_scripts` の C02 のモック実行、`test_run_scripts` の .bat / .sh の実行計画・入力誤り・終了後の一覧、`test_jmeter` の JMeter 5.6.3 での表示）。生成した `output/stb4/` の一式を、`run\run_JMX名.bat` と Git Bash の `run/run_JMX名.sh` でローカルの HTTP サーバに向けて実行（P0・P1 の短縮、P3 の段階増加、`MEAS_MODE=chain`・`-JSEND_ONLY=IN`）し、[監視] の表示（API 別の Active / 計画 / 起動待ち / 終了・動作中の API の数・送信量の達成率、送信間隔が長いためのスレッドの終了（*）、▲・●・■・★・◆・■ の出来事）、終了後の「立ち上がり・定常状態」の一覧（jmeter.log は MS932）、Git Bash での UTF-8 の表示を確認。接続先はローカルの HTTP サーバ（外部の API は呼びません） |
| Windows 11（Windows PowerShell 5.1 / Git Bash + python 3.12、Java 17.0.11、JMeter 5.6.3） | v1.5.0: `tests/` のすべてのテスト（273 件。skip は Linux 専用のウォームアップの 2 件。メモリ不足を避けるため、モジュール・クラスごとに分けて実行）。PowerShell 7 は、この PC に無いため未確認 |
| RHEL 9.6 コンテナ（bash 5.1.8、python 3.9.25、OpenJDK 21.0.7、JMeter 5.6.3） | v1.1.0: `tests/` のテスト（Python・bash の出力の一致、JMeter での実通信、run コマンド。PowerShell 関連は対象外） |

- RHEL 版と Windows 版の出力（JMX・xlsx の各 XML・md・csv）が、生成日時以外は完全に一致することを確認しています。
  add-curl で追記した CSV・xlsx のシート、generate -u で更新した JMX・基準ファイル、`JMX名_linux_cmd.txt` も同様です。
- v1.1.0 の変更は、Windows 上の Python・Windows PowerShell 5.1・PowerShell 7・Git Bash と RHEL 9.6 コンテナの bash・python 3.9 で出力が一致することと、JMeter 5.6.3 での実通信をテスト（`tests/`）で確認しています。RHEL 9.8 の実機・JMeter GUI・Excel アプリでの確認は v1.0.0 時点のものです。
- 生成した JMX は JMeter 5.6.3 の CLI / GUI で読み込みエラーがないこと、記入例の 4 API がエラー 0 件で実行できることを確認しています
  （記入例は公開サービス postman-echo.com を呼び出すため、インターネット接続が必要です）。

## 注意事項

- RHEL へは改行コード LF のまま転送してください（CRLF になった場合: `sed -i 's/\r$//' jmeter_api_tool.sh`）。
- `.ps1` は UTF-8（BOM 付き）で保存しています。編集する場合も BOM 付き UTF-8 のまま保存してください（Windows PowerShell 5.1 の文字化け防止）。
- generate で JMX と一緒に作られる `JMX名.jmx.base.json` は、JMX の更新（`-u` / `-UpdateJmx`）で JMeter 側の変更を残すために使います。JMX と同じフォルダに置いたままにしてください（無い場合は、JMX と定義を直接比べて定義の内容に更新します）。
- 両スクリプトには同じ定義データ（設定項目・テンプレート・Groovy スクリプト・利用方法の本文）が埋め込まれています。改修する場合は両方を同じ内容に変更してください。
