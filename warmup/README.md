# JMeter ウォームアップスクリプト

JMeter テストを実行する前に、対象ホストの名前解決(と任意で TCP 接続)を済ませておくためのスクリプトです。
ウォームアップの後に、指定した URL へ curl で HTTP リクエスト(GET / POST)を送信し、
ステータス `200` が返ってくるかを確認することもできます。

テスト用 LAN に接続して固定 IP・DNS サーバを設定した直後は、初回の名前解決に時間がかかり、
JMeter が「ホストが見つからない」エラーになることがあります。
本スクリプトを先に実行して **`RESULT: OK` を確認してから** JMeter を起動してください。

| ファイル | 用途 |
| --- | --- |
| `warmup.bat` | Windows 11 用の起動ファイル(実行ポリシーを回避して `warmup.ps1` を起動。終了コードもそのまま返す) |
| `warmup.ps1` | Windows 11 用の本体(Windows PowerShell 5.1 / PowerShell 7) |
| `warmup.sh` | Linux サーバ用(bash) |
| `targets.sample.txt` | 対象ホスト一覧のサンプル |
| `requests.sample.txt` | HTTP チェックで送信するリクエストのサンプル |

`warmup.bat` と `warmup.ps1` は、jmeter_api_tool の `jmeter_api_tool.bat` → `jmeter_api_tool.ps1` と同じ構成です。
Windows では `warmup.bat` から実行してください(`.ps1` の実行が禁止されている環境でも動きます)。

## jmeter_api_tool との関係

このフォルダは、別プロジェクト WarmUp_Script_Tool_Claude(main `5d20fb5`)から jmeter_api_tool のリポジトリに取り込んだものです。

- jmeter_api_tool の generate(と linux-cmd・merge・generate -u)は、JMX のフォルダの `warmup/` に
  `warmup.sh` / `warmup.bat` / `warmup.ps1` と、JMX の接続先を書いた対象の一覧 `JMX名_targets.txt` を出力します。
- 一緒に出力する `JMX名_linux_cmd.txt`(Linux サーバでの手順)は、JMeter の前に
  `./warmup/warmup.sh -f warmup/JMX名_targets.txt` を実行して `RESULT: OK` を確認する手順になっています
  (perf 構成で一緒に出力する `JMX名_windows_cmd.txt` も、同様に `warmup\warmup.bat` / `warmup.ps1` を先に実行する手順です)。
- generate はリクエストファイル(`requests.txt`)を出力しません。HTTP チェックも行う場合は、JMX のフォルダの
  `warmup/requests.txt` を作成してください(`requests.sample.txt` をコピーして編集。スクリプトと同じフォルダにあれば、
  手順のコマンドのまま読み込みます)。
- generate はツールに埋め込んだ写しからスクリプトを出力します。このフォルダのスクリプトを変更したら、
  リポジトリのルートで `python tests/embed_warmup.py` を実行して写しを更新してください。
- 取り込み後の変更: `warmup.bat` の追加、`warmup.ps1` のヘルプ・案内への `warmup.bat` の追記、および
  `warmup.sh` / `warmup.ps1` の対象 URL 解析と curl の起動方法（`-q --globoff` など）の更新。

## 動作

1. 各対象について名前解決を行う。ポートが指定されていれば TCP 接続も行う。
2. 失敗した対象だけを、一定間隔で成功するまでリトライする(既定: 最大 10 回、3 秒間隔)。
3. 全対象が成功したら、最終確認として全対象をもう一度チェックする(`--- verify ---`)。
4. リクエストファイル(`requests.txt`)があれば、各 HTTP リクエストを curl で上から順に 1 回ずつ送信し、
   ステータス `200` が返るかを確認する(`--- HTTP check ---`)。
   失敗したリクエストがあっても(1〜3 で失敗していても)、すべてのリクエストを送信する。
5. すべて成功なら終了コード `0`、1 つでも失敗なら `1` で終了する。
   最後の `RESULT` 行には、成功した場合はその旨を、失敗した場合は失敗した対象・リクエストとその失敗内容を表示する。

名前解決は OS のリゾルバ(hosts ファイル + DNS)を使うため、JMeter (Java) と同じ経路になります。

## 対象の指定

| 書式 | チェック内容 |
| --- | --- |
| `host` | 名前解決のみ |
| `host:port` | 名前解決 + TCP 接続 |
| `http://host/...` `https://host/...` | 名前解決 + TCP 接続(ポート省略時は 80 / 443) |

対象は引数で渡すか、ファイルに 1 行 1 件で書きます(`#` 以降はコメント)。
引数もファイルも指定しなかった場合は、スクリプトと同じフォルダの `targets.txt` を読み込みます。
HTTP チェックのリクエスト先のホストは、自動的に対象に加わります。

```
copy targets.sample.txt targets.txt    (Linux: cp targets.sample.txt targets.txt)
```

## HTTP チェック (requests.txt)

ウォームアップの後に、リクエストファイルに書いた HTTP リクエストを curl で上から順に 1 回ずつ送信し、
ステータス `200` が返ってくるかを確認します。

- GET と POST に対応し、リクエストヘッダとリクエストボディを指定できます。
- 失敗したリクエストがあっても、残りのリクエストもすべて送信します(ウォームアップに失敗した場合も送信します)。
- 成功したリクエストは `[ OK ]` とステータス・応答時間を、失敗したリクエストは `[FAIL]` と失敗内容を表示します。
- リクエスト先のホストは自動的にウォームアップ(名前解決 + TCP 接続)の対象にも加わるので、`targets.txt` に書く必要はありません。

リクエストファイルは `-RequestFile`(Windows)/ `-r`(Linux)で指定します。
指定しなかった場合は、スクリプトと同じフォルダに `requests.txt` があれば読み込みます(なければ HTTP チェックは行いません)。

```
copy requests.sample.txt requests.txt    (Linux: cp requests.sample.txt requests.txt)
```

### 書式

```
### トップページ (GET はメソッドを省略可)
https://web.test.local/

### ヘッダ付きの GET
GET https://web.test.local/login
Accept: text/html

### JSON を POST
POST https://api.test.local:8443/api/login
Content-Type: application/json
Authorization: Bearer test-token

{"user": "test01", "password": "secret"}

### フォームを POST
POST https://web.test.local/search
Content-Type: application/x-www-form-urlencoded

keyword=jmeter&page=1
```

| 行 | 意味 |
| --- | --- |
| `GET URL` / `POST URL` | リクエストの開始。`URL` だけの行は GET |
| `名前: 値` | リクエストヘッダ(リクエスト行の直後に何行でも) |
| 空行より後の行 | リクエストボディ(POST のみ。複数行可) |
| `###` で始まる行 | リクエストの区切り(省略可。見出しを書いておける) |
| `#` で始まる行 | コメント |

- 次のリクエスト行(または `###` の行)までが 1 つのリクエストです。
- URL は `http://` または `https://` で始めてください。
- ボディの前後の空行は無視します。ボディ内の改行は LF で送信します。
- ファイルは UTF-8 で保存してください。ボディは UTF-8 のまま送信します。
- POST で `Content-Type` を指定しなかった場合は、curl の既定の `application/x-www-form-urlencoded` になります。
- 書式に誤りがあると、行番号とエラー内容を表示して終了コード `2` で終了します(リクエストは送信しません)。

### 判定と表示

| 結果 | 表示 |
| --- | --- |
| ステータス 200 | `[ OK ]` とステータス・応答時間(例: `HTTP 200 (85 ms)`) |
| 200 以外のステータス | `[FAIL]` とステータス(例: `HTTP 401 Unauthorized, expected 200`)、次の行に応答ボディの先頭(`response:`) |
| リダイレクト (3xx) | `[FAIL]` とステータス・転送先(例: `HTTP 302 Found, expected 200, Location: https://...`)。転送先は追跡しません |
| 応答なし | `[FAIL]` と curl のエラー(例: `curl: (7) Failed to connect to ...`、`curl: (28) Operation timed out ...`) |

- HTTPS のサーバ証明書は検証します。自己署名証明書のテストサーバでは `-SkipCertificateCheck`(Windows)/ `-k`(Linux)を
  付けてください(JMeter は既定で証明書を検証しないので、それに合わせることになります)。
- 1 リクエストのタイムアウトは 30 秒です(`-HttpTimeoutSec` / `-T` で変更)。
- HTTP リクエストはリトライしません(POST を重複して送らないため)。失敗した場合は原因を取り除いてから再実行してください。
- curl は環境変数 `https_proxy` / `http_proxy` が設定されているとプロキシ経由で送信します。
  テスト用 LAN のホストへ直接送る場合は、環境変数 `no_proxy` にホストを加えてください。

## 使い方 (Windows 11)

```bat
rem targets.txt (と requests.txt) を使う
warmup.bat

rem 引数で指定する
warmup.bat app.test.local api.test.local:8443

rem 対象の一覧ファイルを指定する
warmup.bat -TargetFile targets.txt -MaxAttempts 20

rem リクエストファイルを指定し、自己署名証明書を許可する
warmup.bat -RequestFile requests.txt -SkipCertificateCheck

rem 成功したときだけ JMeter を実行する (コマンドプロンプト / バッチ)
warmup.bat -TargetFile targets.txt && jmeter -n -t test.jmx -l result.jtl

rem ヘルプを表示する
warmup.bat -Help
```

PowerShell から実行する場合は `.\warmup.bat ...` と書きます(Windows PowerShell 5.1 には `&&` が無いため、
成功したときだけ JMeter を実行するには `.\warmup.bat; if ($LASTEXITCODE -eq 0) { jmeter ... }`)。
`.bat` を使わずに `powershell -NoProfile -ExecutionPolicy Bypass -File .\warmup.ps1 ...` で実行することもできます。

| オプション | 既定値 | 説明 |
| --- | --- | --- |
| `-Target` | - | 対象(`-Target` は省略可。複数指定可) |
| `-TargetFile` | `targets.txt` | 対象一覧ファイル |
| `-RequestFile` | `requests.txt` | HTTP チェックのリクエストファイル(ファイルがなければ HTTP チェックなし) |
| `-MaxAttempts` | 10 | 対象ごとの最大試行回数 |
| `-IntervalSec` | 3 | リトライ間隔(秒) |
| `-TimeoutSec` | 5 | 1 回のチェックのタイムアウト(秒) |
| `-HttpTimeoutSec` | 30 | HTTP リクエスト 1 件のタイムアウト(秒) |
| `-SkipCertificateCheck` | - | HTTPS のサーバ証明書を検証しない |
| `-NoFlushDns` | - | リトライ前の `ipconfig /flushdns` を行わない |
| `-Help` | - | ヘルプを表示(`warmup.bat` のみ。`-h`・`/?` も可) |

リトライの前には `ipconfig /flushdns` で DNS キャッシュを消去します。
Windows は失敗した名前解決の結果もキャッシュするため、消去しないと DNS サーバへ再問い合わせされないことがあるためです(管理者権限は不要)。

HTTP チェックには、Windows 10 (1803) 以降に標準で入っている `curl.exe` を使います
(Windows PowerShell の `curl` は `Invoke-WebRequest` の別名なので使いません)。
証明書の失効確認は行いません。テスト用 LAN からは失効情報のサーバに接続できず、失敗することがあるためです(JMeter も失効確認は行いません)。

## 使い方 (Linux)

```bash
# targets.txt (と requests.txt) を使う
./warmup.sh

# 引数で指定する
./warmup.sh app.test.local api.test.local:8443

# リクエストファイルを指定し、自己署名証明書を許可する
./warmup.sh -r requests.txt -k

# 成功したときだけ JMeter を実行する
./warmup.sh -f targets.txt && jmeter -n -t test.jmx -l result.jtl
```

| オプション | 既定値 | 説明 |
| --- | --- | --- |
| `-f FILE` | `targets.txt` | 対象一覧ファイル |
| `-r FILE` | `requests.txt` | HTTP チェックのリクエストファイル(ファイルがなければ HTTP チェックなし) |
| `-n ATTEMPTS` | 10 | 対象ごとの最大試行回数 |
| `-i SEC` | 3 | リトライ間隔(秒) |
| `-t SEC` | 5 | 1 回のチェックのタイムアウト(秒) |
| `-T SEC` | 30 | HTTP リクエスト 1 件のタイムアウト(秒) |
| `-k` | - | HTTPS のサーバ証明書を検証しない |
| `-h` | - | ヘルプを表示 |

`bash`、`getent`、`timeout` が必要です(一般的な Linux ディストリビューションには標準で入っています)。
HTTP チェックを行う場合は `curl` も必要です。

## 出力例

`targets.txt` に `app.test.local`、`api.test.local:8443`、`db.test.local:5432` を、
`requests.txt` に 2 件のリクエストを書いた場合です(`web.test.local:443` はリクエスト先から自動で加わった対象です)。

```
=== JMeter warm-up: 4 target(s), max 10 attempts, interval 3s, timeout 5s ===
DNS servers: 192.168.10.1
[FAIL] app.test.local                 DNS timeout (5s) (attempt 1/10)
[ OK ] api.test.local:8443            DNS 192.168.10.21 (2130 ms), TCP 8443 connected (12 ms) (attempt 1)
[ OK ] db.test.local:5432             DNS 192.168.10.30 (8 ms), TCP 5432 connected (3 ms) (attempt 1)
[ OK ] web.test.local:443             DNS 192.168.10.22 (9 ms), TCP 443 connected (2 ms) (attempt 1)
  ... 1 target(s) not ready, retrying in 3s
[ OK ] app.test.local                 DNS 192.168.10.20 (15 ms) (attempt 2)
--- verify ---
[ OK ] app.test.local                 DNS 192.168.10.20 (1 ms)
[ OK ] api.test.local:8443            DNS 192.168.10.21 (1 ms), TCP 8443 connected (2 ms)
[ OK ] db.test.local:5432             DNS 192.168.10.30 (1 ms), TCP 5432 connected (2 ms)
[ OK ] web.test.local:443             DNS 192.168.10.22 (1 ms), TCP 443 connected (2 ms)
--- HTTP check: 2 request(s), timeout 30s ---
[ OK ] GET  https://web.test.local/login          HTTP 200 (85 ms)
[ OK ] POST https://api.test.local:8443/api/login HTTP 200 (230 ms)
=== RESULT: OK - all 4 target(s) are ready, all 2 HTTP request(s) returned 200. You can start JMeter. ===
```

失敗した場合は `RESULT: NG` と、失敗した対象・リクエストの一覧が失敗内容とともに表示されます。
HTTP チェックで失敗した例です。

```
--- HTTP check: 3 request(s), timeout 30s ---
[ OK ] GET  https://web.test.local/login          HTTP 200 (85 ms)
[FAIL] POST https://api.test.local:8443/api/login HTTP 401 Unauthorized, expected 200 (31 ms)
       response: {"error":"invalid_token","message":"The access token expired"}
[FAIL] GET  https://web.test.local/admin          HTTP 302 Found, expected 200 (12 ms), Location: https://web.test.local/login
=== RESULT: NG - 2 of 3 HTTP request(s) failed: ===
  - POST https://api.test.local:8443/api/login: HTTP 401 Unauthorized, expected 200 (31 ms)
  - GET https://web.test.local/admin: HTTP 302 Found, expected 200 (12 ms), Location: https://web.test.local/login
Check the server status and the HTTP requests in requests.txt, then run again.
```

名前解決・TCP 接続で失敗した場合は、冒頭の `DNS servers:` に表示される DNS サーバ設定、LAN ケーブル、IP アドレス設定を確認してください。
HTTP チェックで失敗した場合は、サーバの状態と `requests.txt` の内容(URL・ヘッダ・ボディ)を確認してください。

## 終了コード

| コード | 意味 |
| --- | --- |
| 0 | すべての対象と HTTP リクエストが OK |
| 1 | 1 つ以上の対象または HTTP リクエストが失敗 |
| 2 | 引数・対象ファイル・リクエストファイルの指定誤り、curl がない |

`warmup.bat` も同じ終了コードを返します(`warmup.ps1` が見つからない場合は 2)。

## 補足

- 画面出力は英語 (ASCII) です(`response:` 行に表示するサーバの応答ボディを除く)。`warmup.ps1` と `warmup.bat` はファイル全体を ASCII のみにしています。
  Windows PowerShell 5.1 は BOM なしのスクリプトを Shift_JIS として読むため、日本語を含めると
  コピー&ペーストなどで文字コードが変わったときに動かなくなるためです。
- HTTP リクエストを送信するのは、リクエストファイルがある場合だけです。それ以外は名前解決と TCP 接続までをチェックします。
