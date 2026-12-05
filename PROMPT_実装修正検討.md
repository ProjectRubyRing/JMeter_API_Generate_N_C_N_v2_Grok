# JMeter APIテストツール一式の修正検討・実装依頼

> 状態（2026-12-05、`1f074ba` で再確認）: このメモの行番号は別ツリー向けです。ここに書いた 11 件は、現行コードでは対応済みです。CSV と JSON の衝突防止、パターン不明時の比率を判定不能にすること、同一実行のデバッグログだけを結ぶこと、PowerShell 7 の `check-data` コンパイル、ZIP パスの重複排除、`-Alpha` の NaN 拒否、`-Prop` のカンマ、ヘッダ無し JTL、CR 改行の維持、`File.Replace` による置換を確認しました。再実装しないでください。残作業は `PROMPT_バグ修正.md`、`PROMPT_実装改善.md`、`PROMPT_パフォーマンス改善.md`、`PROMPT_レポート出力項目修正.md` です。

このディレクトリの保守を担当するAIへ。最初に、検査だけで入力CSVが失われる問題と、送信したパターンが分からないのに比率検定が合格する問題に取り組んでください。以下の各項目について現行コードと呼び出し元を確認し、再現テストを書き、原因が確認できた範囲で修正してください。既に解消している項目は、該当する実装とテストを示して完了としてください。

調査の基準は `main` の `03c09f1` です。行番号はこの版の目印です。関数名でも検索してください。再現値は使い捨ての合成データから得ました。同梱のサンプルや利用者のCSVで上書きを再現する必要はありません。

## 配置と編集元

調査対象の配布・開発資材は合計195ファイルです。修正時は次の表で原本と生成物の関係を確認してください。

| 場所 | 内容と修正時に追う経路 |
|---|---|
| `jmeter_api_tool.sh`、`jmeter_api_tool.ps1`、`jmeter_api_tool.bat` | 本体は v1.5.0、対象は JMeter 5.6.3。RHEL 9.8 用のLinux版は Bash の起動処理とヒアドキュメント `__PYTHON_CORE__` 内の標準ライブラリだけの Python。Windows のバッチは Windows PowerShell を呼び、`.ps1` に生成処理と検査用 C# を実装している。PowerShell 7 からの直接起動も確認する。 |
| 両本体の `SPEC` / `$script:SpecJson` | 設定67項目、API定義24列、組み込みサンプル、JMX名、Groovy、起動スクリプト、手順書、ウォームアップ、`check-data` 計測用スクリプトを保持する。標準では入力行取得・トークン・リクエスト処理、性能試験では初期化・制御・監視・計測・デバッグ・終了集計をJMXに埋め込む。生成テンプレートの修正は両方のSPECに反映し、一致テストを通す。 |
| `jmeter_csv_editor.bat`、`jmeter_csv_editor.ps1` | v1.2.0。Windows Forms と埋め込み C#。`CsvDoc`・`Codec` が読み書きし、`Jm`・`Validator` が JMX の CSV Data Set 設定に沿って行を解釈・検査する。`-Check` は検査、`-AutoAdd` と `-UpdateColumn` はデータ生成と保存、`-Analyze` は複数ファイルの列分布とExcel出力。GUI とコンソールで起動経路が異なる。 |
| `jmeter_report.bat`、`jmeter_report.ps1` | v1.0.0。結果フォルダの JTL（CSV / XML）、ログ、性能試験の集計・時間窓などを読み、Excel本体と `_Items.xlsx` を生成する。`-MergeZip` は各ZIPを個別に一時展開し、複数送信元を統合する。`-Guide` は指標ガイドを作る。CSVエディタの分布分析、`check-data` の検査帳票とは別の処理。 |
| `input/`（14ファイル） | 標準のExcel・CSV入力、設定・ヘッダ・パターンの関連CSV、OpenAPI用設定、ExcelのBase64。`input/stb4/` に性能試験用の定義と、自動・手動の各設定がある。ExcelとCSVの両入口から生成を確認する。 |
| `output/`（120ファイル） | 標準構成14ファイルには `api_test.jmx`、更新基準の `.base.json`、Linux手順、`data/` と `warmup/` がある。`stb4/` と `stb4_manual/` はそれぞれ53ファイル。各々に JMX、両OSの手順、データ20、プロパティ5、起動関連21、ウォームアップ4を含む。標準サンプルは HTTP サンプラー4個。性能試験は各10種類のAPIを持ち、計測用の配置を含め HTTP サンプラーは各12個。 |
| `warmup/`（6ファイル） | Bash・バッチ・PowerShellの原本、README、接続先とHTTP要求の記入例。DNS、ポート指定時のTCP、任意のGET/POSTのHTTP 200を確認する。変更時は `tests/embed_warmup.py` と生成処理を追い、両SPECと配布用コピーを照合する。 |
| `docs/`（18ファイル） | 標準・性能試験の利用手順Markdown 2本、Excelガイド8冊と各Base64。利用方法、性能試験の利用方法・規模見積り・計画・実行手順、指標、シナリオ構築、コマンド早見表。`manual` が直接生成する利用方法と、`jmeter_report.ps1 -Guide` が生成する指標ガイドの対象を確認して更新する。 |
| `tests/`（26ファイル） | Python `unittest` 13モジュール、`support.py`、ウォームアップ埋め込み用スクリプト、OpenAPIフィクスチャ、Groovy用のランナー・モック・シナリオ。`support.py` は本体のヒアドキュメントから Python コアを取り出し、対応するOS実装の出力と比較する。 |
| トップの文書・管理ファイル | `README.md` は導入とコマンドの案内、`.gitattributes` が配布形式の改行・バイナリ属性を指定する。`.gitignore` と本依頼を含め、調査時のトップ直下は11ファイル。 |

### 入力から実行結果まで

1. `init` で入力雛形を作る。`generate` は `load_input` で Excel（`.xlsx` / `.xlsm`）、CSV系、OpenAPI JSONを読み、`resolve_settings` と `normalize_api` を経て API一覧を組み立てる。設定は明示指定 `-s`、Excelの設定シート、CSVの関連ファイルなど入口に応じて解決する。OpenAPI用設定は `-c`。ヘッダ、API別入力パターン、重み、データ列は後段のJMXと検査の双方が参照する。
2. `prepare_data`、`prepare_api_data`、`perf_data_files` が必要なデータファイルを用意し、構成に対応するJMX・手順・実行資材を出す。既存データの保護条件と強制再生成の意味は各関数で確認する。`add-curl` は curl 記述を解析して入力定義の末尾に追加する。`generate -u` は基準JMXがあれば三者比較でGUI編集を扱い、基準のない旧資材には二者比較の経路がある。`merge` には追加元のスレッドグループと変数・プロパティのスコープ調整がある。更新・マージにおける性能試験構成とヘッダデータ・入力パターンの適用制限を尊重する。
3. `linux-cmd` は既存JMXから手順を出し、JMXに対応するウォームアップ資材も用意する。標準の `run` は Java・JMeter・ヒープを解決し、JTL、ログ、HTMLレポートを出して件数と失敗を集計する。`perf` と `perf_manual` は生成した `run/` の専用スクリプトが入口。P0スモーク、P1ピーク、P2長時間、P3段階負荷、`SEND_ONLY`・`MEAS_MODE`、手動構成の定常運転・状態照会・停止の違いがある。各性能試験構成の16個のバッチプリセットは利用者が選ぶ起動入口である。
4. `check-data` はJMX・プロパティ・関連CSVを解析する。実行モードでは計測用 `check_plan.jmx` を作ってサンプルを送信し、`data_check_trace.tsv` に行・パターンの実績を記録する。`--result-dir` / `-ResultDir` は既存のトレースまたはJTLを読むオフライン経路。Linuxは Python の `dc_*`、Windowsは埋め込み C# の `JmDataCheck.DcEngine` が全行チェックと比率検定を行う。Excelの5シートは「サマリー」「問題行・変更推奨一覧」「送信量比率チェック」「列プロファイル詳細」「実送信結果一覧」。既定のプロパティはJMX内の変数から読み、指定したプロパティファイル、CLIの順で上書きする。性能試験で明示ファイルがない場合は同梱の環境プロパティを自動選択できる。行検査ではCSV構造を確認し、成功・失敗の行対応から基準行を作り、未呼出行の文字数・文字種・形式・連番を検査する。比率の判定を変える場合は、明細、概要、コンソール、終了コードまで追う。
5. 結果をExcelにする `jmeter_report.ps1` は、入力のJTLと性能試験の区間・集計ファイルの有無に応じてシートを組み立てる。`perf_summary` が欠ける場合は `Get-PerfRowsFromJtl` が評価区間 `EVAL` のAPI別件数・件/秒・応答時間を算出する。`PctOf` は整列した応答時間に対して位置 `p × (件数 + 1) / 100` の両側を補間する。`Complete-ReportBook` は本体と、実際に出力した項目の一覧を順に保存する。ZIPの重複はこれらの入力件数に波及する。

## 修正する項目

### 1. 最優先　CSVの検査・分析で入力またはExcelを上書きする

- **再現した結果**　使い捨ての2行のCSVに `jmeter_csv_editor.bat -Check sample.csv -ReportJson sample.csv` を実行すると終了コード0で、元CSVのハッシュが変わり、内容が `issues` を持つJSONに置き換わった。別の合成CSVを `-Analyze` し、`-OutPath result -ReportJson result.xlsx` を指定した場合も終了コード0だった。`result.xlsx` の実体は1ファイル分の分析JSONで、ExcelのZIPシグネチャが消えていた。
- **原因と修正**　`jmeter_csv_editor.ps1` の `Invoke-CheckMode`（8830–8847行付近）は `Resolve-UserPath` で解決した先へ直接書く。`Invoke-AnalyzeMode`（9137–9165、9217–9220行付近）は対象一覧を作成し、`.xlsx` を補ったパスにブックを保存した後でJSONを書く。書き込み前に、実際に使う入力CSV・TSV・JMXと、拡張子補完後のExcel・JSONのパスを突き合わせ、衝突は対象を特定できるエラーと終了コード3にする。Windowsの相対・絶対パス、`.` / `..`、大文字小文字を考慮する。明示の更新操作である `-AutoAdd` と `-UpdateColumn` は別契約として扱う。
- **受入条件**　`test_csv_editor.CheckCommandTests` と `AnalyzeDistributionTests` に、同じ入力を別表記で指定、分析対象の2番目のCSVやTSVを出力先に指定、ExcelとJSONの衝突、別々の正常な出力先を追加する。失敗時の入力・既存出力をバイト比較し、新規の片方だけが残らないことも確認する。

### 2. 最優先　送信実績の分からないデータから比率の合否を出す

- **再現した結果**　1 API、比率50%ずつの2パターン、パターン情報のない成功JTL 20件、トレースとデバッグログなしでオフライン解析した。PythonとWindows PowerShell 5.1の両方で、Excelの観測度数は10件・10件、p値は1、判定は「問題なし（有意な差なし）」になった。このJTLには、どちらが何回送られたかを検証できる記録がない。
- **原因と修正**　`jmeter_api_tool.sh` の `dc_load_calls`（14639–14669行付近）がデバッグ値の照合に失敗すると、設定重みを使った平滑化重み付きラウンドロビンで `pat_idx` と行番号を補う。`dc_analyze_all`（15018–15075行付近）がそれを観測度数に加え、15148行以降の総合判定に流す。`jmeter_api_tool.ps1` の `DcEngine.LoadCalls`（17178行付近）と `AnalyzeAll`（17472行付近）も同じ経路を持つ。各呼び出しにトレース実測、同一実行のログで一意に対応付いた値、推定、特定不能のどれかを持たせる。対応が曖昧な行は実測件数・p値の根拠から外す。推定行を行単位の検査や表示に使う箇所にも由来を反映する。
- **受入条件**　上記20件では総呼び出し20件と入力ファイル自体の構造検査を残し、実測で特定できた件数は0、比率は判定不能、p値は空欄相当とする。一部だけ特定できるケースは、特定件数・不明件数を示し、偏った部分標本から全体の合否を断定しない。明確なトレースを使った適合・偏り・0%なのに送信・必要件数未達は既存の期待値を維持する。`tests/test_check_data.py` の `_make_sample_project` と `RatioCheckTests._run_ratio_case` にあるJTL・トレース・デバッグログのフィクスチャを利用し、5シートとコンソールに矛盾がないこと、`--fail-on-error` の扱いが文書と合うことを確認する。

### 3. 優先度高　別の実行のデバッグログをJTLに結び付ける

- **再現した結果**　項目2と同じ `result_A.jtl` を明示し、異なる実行名の `debug_requests_B.txt` だけを同じフォルダに追加した。20件すべてが片方のパターンに対応するデバッグ値を入れると、Python版の観測度数が20件・0件、p値が約0.00000774、「問題あり（有意な差あり）」に変わった。指定したJTLのバイト列は同一だった。
- **原因と修正**　`dc_load_calls`（14471–14496行付近）と `DcEngine.LoadCalls` は、JTLとデバッグログを独立に名前順で選ぶ。`result_<RUN_ID>.jtl` は同じ識別子の `debug_requests_<RUN_ID>.txt` と組にする。`result.jtl`、`result_all.jtl` と既存の単一実行フォルダについても、対応を説明できる場合にのみ補助ログを使う。個別の呼び出しとログ行で順序・欠損・対応が曖昧な場合は項目2の扱いにする。
- **受入条件**　明示JTL・フォルダ指定の両方でデバッグログ0件、同一ID1件、別IDだけ、複数ID、ログ不足を試す。Aの解析に無関係なBを追加・削除してもAの件数・判定は変わらず、対応が取れる既存ケースでは両OSで同じ観測値を得る。

### 4. 優先度高　PowerShell 7の新規プロセスで `check-data` が起動しない

- **再現した結果**　同じ正常なJMXと既存JTLで、バッチ経由の Windows PowerShell 5.1 は終了コード0でExcelを生成した。Windowsの `pwsh` 7.7.0から `jmeter_api_tool.ps1 check-data` を直接実行すると、`List<>` が見つからないという C# コンパイルエラー `CS0246` で終了コード1。同じ埋め込みC#を別の7.7.0プロセスで `Add-Type` の既定参照でコンパイルすると、`GammQ` の検算値は約0.05になり、その型を読み込んだ状態で同じCLIはExcelを出力した。
- **原因と修正**　`jmeter_api_tool.ps1` の `Initialize-DataCheckEngine`（18693–18703行付近）は実行時の4つの型からアセンブリの場所を集め、明示的に `-ReferencedAssemblies` に渡す。DesktopとCoreで使える参照集合を選び、現行の C# 5 互換と5.1での圧縮・XMLの利用を維持する。
- **受入条件**　`test_check_data.StatMathTests.test_powershell_csharp_gammq_accuracy`（247行付近）にも同じ参照構成を組み立てるテストコードがある。数値検算を維持し、さらに型を事前ロードしていない `powershell.exe` と `pwsh.exe` の各新規プロセスから、同じフィクスチャで公開CLIを起動する。終了コード0、開けるExcel、5シート、主要セルの一致を確認する。

### 5. 優先度高　複数ZIPのレポートに同一ファイルの件数が二重に入る

- **再現した結果**　成功サンプル1件の `result.jtl` を封入した1個のZIPを `-MergeZip one.zip,one.zip` と指定すると、終了コード0でコンソールとExcelの合計が2件になった。
- **原因と修正**　`jmeter_report.ps1` の `Expand-ZipArgList`（4504行付近）は各パスをリストへ追加する。`Invoke-MergedZipReport`（5569–5602行付近）はその長さで2件以上を判定して全要素を集計する。GUIの `Add-ZipPathsToDialog` には重複防止がある。既存のリスト形式・実在パスの解釈後に、正規化した同一パスを一度だけ扱い、異なるZIPが2個未満なら出力前に理由を返す。
- **受入条件**　`test_report.ReportTests` に同一パス、相対・絶対・大小文字違い、A・A・B、区切り記号を含む実在パスを加える。A・A・BはA・Bと同じ件数・送信元数・順序にする。別ファイルの正規の送信元は、内容やRUN_IDが似ていてもそれぞれ集計する。単一ZIP相当の失敗では既存のExcel本体と `_Items.xlsx` を保護する。

### 6. 優先度高　起動引数の値がコンソールと検査用JSONに残る

- **確認した事実**　Bash `cmd_run`（16623–16635行付近）はJMeterへ渡す全引数を `printf '%q'` で表示し、PowerShell `Invoke-Run`（13919–13931行付近）も引数を連結して表示する。Python `dc_inspect_jmx`（12998–12999行付近）は受け取った `cli_props` 自体を計画に保存し、`cmd_dc_prepare`（16065–16066行付近）がそのまま `dc_plan.json` に書く。実送信を伴わない計画生成で、`-J` に与えた架空の識別文字列が結果側JSONに平文で残ることを確認した。
- **修正**　実行用の引数と表示用の情報を分ける。自由に名付けられる `-J` プロパティ、追加引数の機密値、ヒープ引数の表示も対象に追い、診断には必要な名前・パス・件数を残す。計画を次工程で読む箇所を検索し、解析に不要な生の引数一覧の永続化を取り除く。実行に必要で解決済みのプロパティや既存のデバッグ・トレースの役割を確認し、利用者が指定した実値はJMeterへ正しく渡す。
- **受入条件**　実在する認証情報は使わず、識別文字列と引数を受け取るダミー起動処理で検証する。表示先の標準出力・標準エラーと診断用JSONにその値が現れず、実際に渡す値は完全一致すること。通常の起動失敗の原因と出力先は分かること。ヘッダ値のマスキングを検査する既存テストとは別の回帰ケースにする。

### 7. 引数の異常が実送信後に判明する、または `NaN` を受理する

- **確認した事実**　`jmeter_api_tool.sh` の `cmd_check_data` は、実送信経路で `_dc_prepare` に `--min-expected` を渡し、JMeterを起動した後の `_dc_analyze` で初めて `--alpha` と `--max-issues` を数値検証する（16776–16814行付近）。事前に結果フォルダも作られる。これはコードの呼び出し順の確認。別に、Windows PowerShell 5.1ではオフラインの `-Alpha NaN` が終了コード0でExcelを生成した。`Invoke-CheckData`（18745行付近）の範囲比較を `NaN` が通過する。Pythonのオフライン経路は同じ値を拒否する。
- **修正・受入条件**　`alpha` は有限で0より大きく1未満、`min-expected` は1以上、`max-issues` は0以上の整数として、外部プロセス起動・結果生成前に検証する。非数値、負数、境界、`NaN`、無限大、有効な0（`max-issues`）を両実装で試す。不正入力は使用者向けの診断と終了コード1を返す。`test_regressions.EnvSettingsTests` のダミー起動方法と `test_check_data` を使い、起動回数0・新規レポートなしを検査する。オフライン解析はJava・JMeterがなくても利用できるようにする。

### 8. Windowsの `-Prop` がカンマを含む値を分割する

- **再現した結果**　Windowsのバッチから `check-data` に `-Prop "SEND_ONLY=API01,API02"` を一引数として渡すと、`API02` に `=` がないという形式エラーで終了コード1。`Invoke-Run`（13874行付近）と `Invoke-CheckData`（18761行付近）が各配列要素に `.Split(',')` を適用する。Bashの `-J` は同じ値を一つのプロパティとして運ぶ。
- **修正・受入条件**　`-Prop` の配列指定、既存の「複数の名前=値をカンマで渡す」書式、`SEND_ONLY` に複数のAPIを指定する書式を両立させ、`run` と `check-data` に共通の解釈を適用する。区切りの曖昧な書き方と、値にカンマや `=` がある場合の渡し方を短い例で示す。2 APIの選択結果またはJMeterが受け取った値まで検証する。1プロパティ、複数プロパティ、PowerShellからの配列、バッチからの引用付き引数、既存の上書き順も比較する。

### 9. ヘッダのない旧JTLで `run --fail-on-error` の判定が変わる

- **確認した事実**　HTML側の集計が使えないとき、Bashの `_jtl_summary_awk`（16357–16376行付近）は先頭列が数値のタイムスタンプで8列目が `true` / `false` の場合に限り、先頭レコードをデータとして数える。Python `cmd_jtl_summary`（9665行付近）と PowerShell `Show-JtlSummary`（13648行付近）は先頭レコードに `success` 列名がなければ警告して0を返す。8列目が `false` のヘッダなし1件をPythonの集計に渡し、この戻り値を確認した。awk経路には同形式で公開CLIの終了コード2を期待する既存テストがある。
- **修正・受入条件**　既存の旧形式の識別条件を3つの読み取り経路で揃える。失敗1件なら総数1・失敗1、集計の内部戻り値3、公開CLIでは `--fail-on-error` / `-FailOnError` 指定時に2とする。ヘッダ付きの列順入れ替え、引用符内のカンマと改行、ヘッダだけの0件、集計対象外形式の警告、フラグ未指定時の契約も確認する。`test_regressions.EnvSettingsTests.test_sh_run_no_python_jtl_fallback_quoted_csv` に加えてPythonありとWindowsを実行する。

### 10. `add-curl` がCRのみのCSVに異なる改行を追記する

- **再現した結果**　行末がすべてCR、最終行もCR終端の2行CSVに1 APIを追加した。Python・Windows PowerShell 5.1とも終了コード0だが、追加した部分は「LF、追加レコード、LF」だった。元ファイルとの境界はCRLFになり、新しいレコードの終端はLFになった。バックアップには元のバイト列が残った。
- **原因と修正**　`csv_append`（10443–10477行付近）と `Add-CsvRow`（10963、11001行付近）は既存ファイルをバイト列とテキストの両方で読み、追記時にCRLFかLFだけを選ぶ。終端判定でもLFだけを見る。同じ読み取り内容から文字コードとレコード区切りを判別し、CR・LF・CRLF、終端の有無、引用符内の改行を区別する。元ファイル部分、BOM、バックアップの内容を保全する。
- **受入条件**　`test_parity.AddCurlTests` と `test_regressions.CurlTests` に元バイト・追記バイトの直接比較を入れる。UTF-8のBOMあり・なし、CP932、UTF-16の現行対応形式、終端の有無、`--dry-run` を含める。改行を正規化する出力比較だけではこの不具合を検出できない。

### 11. Excel更新の途中失敗で直前の正常ファイルを失う余地がある

- **コードで確認した順序**　`jmeter_report.ps1` の `Write-BytesSafe`（1074–1086行付近）と `jmeter_csv_editor.ps1` の C# `XlsxBook.Save`（7402–7419行付近）は、一時ファイルを書き、既存ファイルを削除してから移動する。削除後に移動失敗やプロセス中断が起きると、旧版が回復できない経路がある。一時書き込み自体も例外後始末の外側にある。調査では障害を注入していない。
- **修正・受入条件**　既存先は同一ディレクトリ内の一時ファイルから、対応環境で旧版を保全できる置換操作を使う。新規と上書きを分け、再実行・同時保存で一時名が衝突せず、処理が捕捉できる失敗は後始末し、書き込み失敗を呼び出し元へ返す。`test_report` と `test_csv_editor` で新規・更新成功と、既存先のロックや置換失敗時の旧版バイトの保全を検証する。レポート本体と `_Items.xlsx` が個別に保存される点も、片方の失敗時に利用者が結果を判断できるか確認する。

## 冗長な実装の修正候補

1. **`merge` が同じ追加元JMXを2回解析する。** Python `cmd_merge` は12203行付近の対象可否判定と12241行付近のマージで `mg_read` を呼ぶ。PowerShell `Invoke-Merge` は13129行付近と13182行付近で `Read-MgJmx` を呼ぶ。大きなJMXでXML解析が重複し、その間にファイルが変わると検証した内容と結合する内容も変わる。追加元ごとに一度読み、対象可否を確かめた同じ木を処理する形を検討する。全入力の成功後に出力を確定し、追加順、変数・プロパティの分離、ワイルドカード、入力と出力の衝突保護、`--dry-run` をテストする。全入力のXMLを一度に保持する必要性も検討する。`test_parity.MergeTests` と `test_regressions.MergeTests` が比較対象。
2. **`check-data` のオフライン経路と実送信後に同じ集計手順がある。** Python の `cmd_dc_analyze`（16091–16099行付近）と `cmd_check_data`（16128–16136行付近）、PowerShell の `Invoke-CheckData` の2か所（18785行、18893行付近）で、実績読込、解析、Excel、任意のBase64、要約、終了コードの決定を繰り返す。項目2・3・7の挙動を先にテストで固定し、各言語内で一箇所にできる部分をまとめる。入力が結果フォルダ・個別JTL・計画JSONのどれかで既定の出力起点が違うので、既定出力先のテストを含める。
3. **別々に配布する理由を確認する。** 両OS単体で動く本体、`perf` と `perf_manual`、手順書・Base64・16個のプリセット、JTL・入力CSV・TSVトレースでは、入口や読み方に異なる契約がある。共通化の対象は同じ責務・同じ結果を求める箇所に絞る。生成されたスクリプトを個別に手直しすると再生成で修正が消えるので、原本を直して該当する生成物を照合する。

## 既に対処されている項目

旧版の依頼にあった3件は、今回の調査時点で実装と回帰テストがある。Bashの `usage` と Python のコマンド一覧には `check-data` があり、`test_syntax.SyntaxTests.test_bash_help_includes_check_data` がある。ヒープ検証は Bash `_prepare_jmeter_env` と PowerShell `Initialize-JMeterRuntime` に集約され、`test_regressions.EnvSettingsTests` に不正値とオフライン分離のケースがある。Pythonがない時のJTL集計は `_jtl_summary_awk` が引用符を解釈し、カンマと改行を含む既存ケースがある。項目9では、この対応を維持したうえで旧JTLの集計結果を揃える。

## 修正後の検証と報告

- 各項目は小さな合成フィクスチャで、修正前の失敗と修正後の通過を対にする。必要な変更を本体、対応する回帰テスト、利用者への説明、影響する配布サンプルに限る。Linux側はPython 3.6互換・外部モジュール不要、Windows側は5.1互換を維持する。本体 `.ps1` のUTF-8 BOM、`warmup.ps1` のASCII、`.gitattributes` の改行規定をファイルごとに守る。GUIを持つCSVエディタの起動要件とメインツールのPowerShell 7対応は個別に検証する。
- Windowsでは下記を `tests/` で実行する。`support.py` は既定で `powershell` を `pwsh` より先に選ぶため、7の検証では実行ファイルを明示する。2つのPowerShell用の設定はこの検証シェル内だけで使う。

```powershell
Set-Location tests
python -m unittest test_syntax.SourceFileTests test_parity.SampleTests
python -m unittest test_csv_editor.CheckCommandTests test_csv_editor.AnalyzeDistributionTests test_report.ReportTests
python -m unittest test_regressions.CurlTests test_parity.AddCurlTests test_regressions.MergeTests test_parity.MergeTests
$env:TEST_RUNTIMES = 'python,powershell'
$env:TEST_POWERSHELL = (Get-Command powershell.exe).Source
python -m unittest test_check_data.StatMathTests test_check_data.RatioCheckTests test_check_data.ParityAndExcelAuditTests
$env:TEST_POWERSHELL = (Get-Command pwsh.exe).Source
python -m unittest test_check_data.StatMathTests test_check_data.RatioCheckTests test_check_data.ParityAndExcelAuditTests
```

- 別のシェルで、利用可能なBashを含む `test_syntax`、`test_regressions.EnvSettingsTests`、`test_run_scripts`、`test_warmup`、変更した部分のテストを実行する。全体はルートから `python -m unittest discover -s tests -p "test_*.py"`。JMeterが必要な統合テストは既存のローカル受信先を使う。どの入口をどのOS・ランタイムで実行したか、成功・失敗・スキップの理由を報告する。
- JMX生成に影響する場合は `test_parity`、`test_api_data`、`test_perf_body_refs`、`test_perf_scripts` と手順書の該当箇所を照合する。標準サンプルでは `output/api_test.jmx.base.json` の `jmx` と対応するJMX、Excelを更新したときは同名の `*_base64.txt` をデコードしたバイト列も比較する。Excel内はシート名だけでなく件数・p値・総合判定など実際のセルを読む。
- この依頼を作成した時点では、選択した既存テスト51件が通過した。そのうち一部はテストの作業先を検証専用フォルダに差し替えて実行した。配布されているExcel 11冊はすべてBase64復元結果とバイト一致し、ZIPのCRC、内部のXMLとリレーションシップ文書も読み取れた。Git BashはこのWindows環境で共有メモリ作成時にアクセス拒否になり、標準の一時ディレクトリを使う一部テストも権限エラーになった。全テスト一式の通過は確認していない。RHEL上の実行、実APIへの負荷送信、GUIの目視確認は未実施。項目ごとの「再現した結果」と「コードで確認した順序」を、今回の検証範囲として扱う。
- 完了報告には、各項目の採否・修正したファイルと関数・修正前後の結果・実際のテストコマンドと終了コードを記載する。見送った項目には理由と残る影響を添える。最後に `git status --short` と `git diff --check`、実際の差分を確認する。
