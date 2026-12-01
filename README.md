# ログ削除スクリプト (`cleanup_logs.sh`)

RHEL 9.8 環境でシェルスクリプト単体（Bash + 標準 GNU coreutils / findutils のみ）で動作するログファイル・空ディレクトリ削除スクリプトです。

## 対象ディレクトリと削除条件

ベースディレクトリ（デフォルト: `/mnt/logs`、`-d` で変更可能）配下の以下 8 サービスディレクトリを対象とします。

- `<BASE_DIR>/front/logs/{intra-web,intra-api,sf-api,inter-api}`
- `<BASE_DIR>/back/logs/{intra-web,intra-api,sf-api,inter-api}`

### 削除条件

1. **`mid` ディレクトリ配下を除く配下すべて**
   - 本日（実行日の `00:00:00`）より前に更新されたすべてのファイル群を削除対象とします（ディレクトリは削除しません）。
2. **`mid` ディレクトリ配下**
   - `current` シンボリックリンク自体は削除対象としません。
   - `current` シンボリックリンクが指すディレクトリおよびその配下のファイル・ディレクトリはすべて削除対象としません（相対・絶対・多段シンボリックリンクに対応）。
   - 上記を除き、本日（実行日の `00:00:00`）より前に更新されたすべてのファイル群、およびそれらを削除した場合に空になるディレクトリ（ならびに本日より前に更新された既存の空ディレクトリ）を削除対象とします。`mid` ディレクトリ自体は削除しません。
   - `current` のリンク先がベースディレクトリ、サービスディレクトリ、または `mid` 全体を含む場合は、その範囲の古いファイルを削除せず、スキャン警告に理由を書きます。サービスディレクトリより広い親を含む場合もスキャン警告で、兄弟サービスが残ることを文面で分けます。リンク先が `mid` の外の一部だけの場合は、削除条件はそのままで、`[保護範囲の注意]` に記録します。これはスキャンエラーではありません。

## 使い方

```bash
chmod +x ./cleanup_logs.sh

# デフォルト実行 (対象: /mnt/logs、出力先: スクリプト配置ディレクトリ/delete_target_list.txt)
./cleanup_logs.sh

# 対象ディレクトリ・出力先ディレクトリ・出力ファイル名を指定して実行
./cleanup_logs.sh -d /mnt/logs -o /var/tmp/cleanup_reports -f delete_target_list.txt

# 削除せず、削除対象一覧・ディスク容量・ディレクトリ構造・サイズ・ECSサービス別情報だけを書き出す
./cleanup_logs.sh --report-only -d /mnt/logs -o /var/tmp/cleanup_reports -f delete_target_list.txt

# 構造一覧をベースディレクトリから 4 階層までに制限
./cleanup_logs.sh --report-only --max-depth 4 -d /mnt/logs -o /var/tmp/cleanup_reports

# ヘルプ表示
./cleanup_logs.sh --help
```

### オプション

| オプション | 説明 | デフォルト |
| --- | --- | --- |
| `-d, --target-dir DIR` | ログ出力ベースディレクトリ | `/mnt/logs` |
| `-o, --output-dir DIR` | 削除対象一覧・ディスク容量ファイルの出力先ディレクトリ | 本スクリプト配置ディレクトリ |
| `-f, --output-file NAME` | 出力ファイル名（同名ファイルが存在する場合は上書き） | `delete_target_list.txt` |
| `--max-depth N` | 構造一覧の最大深さ。ベース自身は 0、その直下は 1。0 以上の整数を指定 | 無制限 |
| `-n, --report-only` | 削除確認と削除は行わない。削除対象一覧、ディスク容量、ベースディレクトリ配下のディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を同一テキストへ書き出して終了する | 無効（確認後に削除） |
| `-h, --help` | ヘルプ表示 | - |

## 実行フロー

1. 対象ディレクトリのスキャンおよび `current` シンボリックリンクの保護対象解決
2. ベースディレクトリ配下のディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を取得
3. 削除前ディスク容量の取得（`df -hP` および `du -sh -D`）
4. 削除対象一覧テキストファイル（フルパス一覧・サービス別集計・削除前ディスク容量・構造とサイズ・実行モード）を出力先ディレクトリに上書き出力。スキャン警告、削除の失敗、スキップがあったときは、その内容も同じファイルへ書く
5. 画面に以下を表示
   - サービスごとの削除対象ファイル数・ディレクトリ数
   - `current` シンボリックリンクおよびそのリンク先ディレクトリ配下を削除対象としない旨と検出結果
   - 削除前ディスク容量
   - 削除対象一覧ファイルを出力した旨と出力先フルパス
   - ディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を含む旨
6. 削除実行確認（`y` / `yes` で実行、それ以外はキャンセル）
7. 削除実行後、削除結果および削除後ディスク容量を画面表示・出力ファイルへ追記

`-n` / `--report-only` を指定した場合は、手順 5 の書き出しまでで終了します。削除確認は出さず、ファイルもディレクトリも削除しません。テキストの実行モードは「レポート出力のみ (削除しない)」、末尾は「レポート出力のみ (削除未実行)」です。通常実行の実行モードは「確認後に削除」です。ディスク容量は、その時点の `df -hP` と `du -sh -D` です。ベースディレクトリ自体がシンボリックリンクのときは、そのリンク先の使用量を出します。配下のシンボリックリンクは辿りません。

出力先ディレクトリが `mid` 配下にあり、そのディレクトリや親が削除対象になる場合は、レポートファイルを書くためにそのディレクトリと祖先を残します。ほかの削除対象は通常どおり削除します。

テキストファイルには、削除対象一覧に加えて次を書き出します。サイズは削除実行前のスナップショットです。

- `/mnt/logs` 配下のディレクトリ構造
- ファイルサイズとディレクトリサイズ（見かけのバイト数。シンボリックリンクの先は辿りません）
- ECSサービスごとの件数とディレクトリサイズ
- 実行モード
- スキャン警告の本文（警告があったとき）
- 削除に失敗したパスとスキップしたパス（あったとき）

`--max-depth` 指定時は、構造一覧の行（`find`）をその深さまでしか書き出しません。ディレクトリサイズ（ベースと ECS サービスを含む）は、深さに関係なく配下すべての合計で、`du` で別に集計します（深さが 3 未満でもサービスのサイズは出ます）。`du` は配下全体を読みますが、1 件ずつのシェル処理が要らないため、無制限より大幅に速くなります。一方、ECS サービス別のファイル・ディレクトリ件数と、Excel の削除見込のサイズ、ファイルの上位・経過日数は、指定深さまでの行だけが対象です。保持と削除の内訳、層ごとの削除見込の割合は、深さ制限時は出しません。削除対象の検索、ディスク容量の `du`、実際の削除には深さ制限は適用されません。進捗は標準エラーに表示されます。

機械可読な範囲は `INVENTORY_TSV_BEGIN` から `INVENTORY_TSV_END` までのタブ区切りです。

## Windows で Excel に出力する

Linux 側で出力したテキストを、Tera Term の SSH SCP で Windows へコピーし、Windows PowerShell 5.1 で Excel ブックにします。Microsoft Excel がインストールされている必要があります。

書式は Meiryo UI、本文色 `#333333`、見出しのアクセント `#1A2B4C`（ミッドナイトネイビー）、警告・注意 `#800020`（バーガンディ）です。地色は白とグレーのモノトーンです。見出し行の固定、オートフィルタ、数値書式、印刷設定（A4 横、幅 1 ページ）を設定します。

シートは、概要、分析、ECSサービス、ディレクトリ構造、ディスク容量、削除対象ファイル、削除対象ディレクトリ、currentリンク、削除結果です。概要には所見を書きます。分析には、件数の整合、データ品質、保持と削除の内訳、front と back の比較、経過日数、サイズの大きいファイルとディレクトリ、ディスク使用率、分析の限界を書きます。削除見込は、削除対象ファイルとシンボリックリンクの見かけサイズです。ディレクトリの配下を含む集計サイズは足しません。入れ子になった current のリンク先は、外側のディレクトリサイズだけを足します。経過日数は、削除基準日の日付と更新日の日付の差です。件数はレポートに含まれる全件で、標本抽出ではないため信頼区間は付けません。失敗とスキップのパスがレポートにあれば、削除結果シートに1行ずつ出します。

```powershell
# 設定・進捗ダイアログを起動して変換
powershell.exe -NoProfile -Sta -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -ShowDialog

# コマンドラインから直接変換（階層制限や工程スキップも指定可能）
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile C:\Temp\delete_target_list.txt
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile C:\Temp\delete_target_list.txt -TreeMaxDepth 4 -SkipPageSetup
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile C:\Temp\delete_target_list.txt -SkipTreeSheet -SkipAnalytics
```

エクスプローラーで `Convert-CleanupReportToExcel.bat` をダブルクリック（またはレポートのテキストファイルを bat にドロップ）すると、最初に設定・進捗ダイアログが立ち上がります。ダイアログ画面では以下を設定・確認してから「Excel作成開始」で処理を実行できます。

- 入力レポート（`.txt`）と出力先（`.xlsx`）の指定（画面へのドラッグ＆ドロップにも対応）
- 出力するシートの選択（9 シート個別の ON/OFF、すべて選択・最小構成・すべて解除）
- `ディレクトリ構造` シートの階層の深さ設定（無制限 / 最大深さ 0〜N 階層 / ディレクトリのみ出力）。分析・集計の数値は元レポート全体から計算します
- 処理時間予定（シート別の件数・目安時間と全体の予定時間、長時間見込み時の推奨案内）
- 特定工程のスキップ・高速化（ディレクトリ構造の出力スキップ、削除対象一覧の出力スキップ、詳細分析の集計スキップ、印刷設定のスキップ、条件付き書式・オートフィルタのスキップ、標準／軽量／最速プリセット）
- 出力完了までの進捗バー・パーセンテージ表示（0%〜100%）、経過時間・残り時間目安、実行ログ、途中中止、完了後の Excel／フォルダを開く操作

ダイアログを使わずバッチ変換する場合は `Convert-CleanupReportToExcel.bat -NoDialog <レポート.txt>`（または環境変数 `NO_DIALOG=1`）を指定します。

省略時の出力先は、入力と同じフォルダの同名 `.xlsx` です。`-OutputFile` で変更できます。

Tera Term マクロ `Fetch-CleanupReport.ttl` は、SSH SCP でテキストを受信したあと、同じフォルダの変換スクリプトを 64bit の PowerShell 5.1 で起動します。Tera Term 4.78 以降が必要です。パスワードはマクロに書かず、Tera Term の入力ダイアログを使います。マクロファイルは CP932 (Shift_JIS) で、改行は LF です。受信の前に保存先の同名ファイルを削除します。保存先パスのフォルダ区切りは Shift_JIS の正規表現で解釈します。ユーザー名または秘密鍵のパスに空白があるときだけ引用符で囲みます。

```text
ttpmacro.exe Fetch-CleanupReport.ttl 10.0.0.5 ec2-user /var/tmp/cleanup_reports/delete_target_list.txt C:\Temp\delete_target_list.txt 22
```

秘密鍵を使う場合は、最後にポートと鍵ファイルを追加します。引数を省略するとダイアログで聞きます。

GitHub の Web 画面で `Fetch-CleanupReport.ttl` 自体をコピーすると、CP932 が UTF-8 として読まれて日本語が崩れます。`Fetch-CleanupReport.ttl.b64` を開き、画面のコピーボタンでファイル全体をクリップボードへコピーしてから、`Restore-FetchCleanupReport.bat` をダブルクリックします。クリップボードのテキストをそのまま Base64 デコードし、SHA-256 が一致するときだけ、同じフォルダにバイト列が一致する `Fetch-CleanupReport.ttl` を書き出します。コピー時に付く末尾の改行、CRLF、BOM、ゼロ幅文字は取り除きます。SHA-256 が一致しない場合はファイルを書き換えません。

## テスト実行

```bash
bash tests/test_cleanup_logs.sh
```

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\test_convert_report.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\test_restore_ttl.ps1
```
