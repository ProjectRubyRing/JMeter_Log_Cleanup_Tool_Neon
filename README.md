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

## 使い方

```bash
chmod +x ./cleanup_logs.sh

# デフォルト実行 (対象: /mnt/logs、出力先: スクリプト配置ディレクトリ/delete_target_list.txt)
./cleanup_logs.sh

# 対象ディレクトリ・出力先ディレクトリ・出力ファイル名を指定して実行
./cleanup_logs.sh -d /mnt/logs -o /var/tmp/cleanup_reports -f delete_target_list.txt

# 削除せず、削除対象一覧・ディスク容量・ディレクトリ構造・サイズ・ECSサービス別情報だけを書き出す
./cleanup_logs.sh --report-only -d /mnt/logs -o /var/tmp/cleanup_reports -f delete_target_list.txt

# ヘルプ表示
./cleanup_logs.sh --help
```

### オプション

| オプション | 説明 | デフォルト |
| --- | --- | --- |
| `-d, --target-dir DIR` | ログ出力ベースディレクトリ | `/mnt/logs` |
| `-o, --output-dir DIR` | 削除対象一覧・ディスク容量ファイルの出力先ディレクトリ | 本スクリプト配置ディレクトリ |
| `-f, --output-file NAME` | 出力ファイル名（同名ファイルが存在する場合は上書き） | `delete_target_list.txt` |
| `-n, --report-only` | 削除確認と削除は行わない。削除対象一覧、ディスク容量、ベースディレクトリ配下のディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を同一テキストへ書き出して終了する | 無効（確認後に削除） |
| `-h, --help` | ヘルプ表示 | - |

## 実行フロー

1. 対象ディレクトリのスキャンおよび `current` シンボリックリンクの保護対象解決
2. ベースディレクトリ配下のディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を取得
3. 削除前ディスク容量の取得（`df -hP` および `du -sh`）
4. 削除対象一覧テキストファイル（フルパス一覧・サービス別集計・削除前ディスク容量・構造とサイズ・実行モード）を出力先ディレクトリに上書き出力。スキャン警告、削除の失敗、スキップがあったときは、その内容も同じファイルへ書く
5. 画面に以下を表示
   - サービスごとの削除対象ファイル数・ディレクトリ数
   - `current` シンボリックリンクおよびそのリンク先ディレクトリ配下を削除対象としない旨と検出結果
   - 削除前ディスク容量
   - 削除対象一覧ファイルを出力した旨と出力先フルパス
   - ディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を含む旨
6. 削除実行確認（`y` / `yes` で実行、それ以外はキャンセル）
7. 削除実行後、削除結果および削除後ディスク容量を画面表示・出力ファイルへ追記

`-n` / `--report-only` を指定した場合は、手順 5 の書き出しまでで終了します。削除確認は出さず、ファイルもディレクトリも削除しません。テキストの実行モードは「レポート出力のみ (削除しない)」、末尾は「レポート出力のみ (削除未実行)」です。通常実行の実行モードは「確認後に削除」です。ディスク容量は、その時点の `df -hP` と `du -sh` です。

出力先ディレクトリが `mid` 配下にあり、そのディレクトリや親が削除対象になる場合は、レポートファイルを書くためにそのディレクトリと祖先を残します。ほかの削除対象は通常どおり削除します。

テキストファイルには、削除対象一覧に加えて次を書き出します。サイズは削除実行前のスナップショットです。

- `/mnt/logs` 配下のディレクトリ構造
- ファイルサイズとディレクトリサイズ（見かけのバイト数。シンボリックリンクの先は辿りません）
- ECSサービスごとの件数とディレクトリサイズ
- 実行モード
- スキャン警告の本文（警告があったとき）
- 削除に失敗したパスとスキップしたパス（あったとき）

機械可読な範囲は `INVENTORY_TSV_BEGIN` から `INVENTORY_TSV_END` までのタブ区切りです。

## Windows で Excel に出力する

Linux 側で出力したテキストを、Tera Term の SSH SCP で Windows へコピーし、Windows PowerShell 5.1 で Excel ブックにします。Microsoft Excel がインストールされている必要があります。

書式は Meiryo UI、本文色 `#333333`、見出しのアクセント `#1A2B4C`（ミッドナイトネイビー）、警告・注意 `#800020`（バーガンディ）です。地色は白とグレーのモノトーンです。見出し行の固定、オートフィルタ、数値書式、印刷設定（A4 横、幅 1 ページ）を設定します。

シートは、概要、分析、ECSサービス、ディレクトリ構造、ディスク容量、削除対象ファイル、削除対象ディレクトリ、currentリンク、削除結果です。概要には所見を書きます。分析には、件数の整合、経過日数、サイズの大きいファイルとディレクトリ、ディスク使用率を書きます。削除見込は、削除対象ファイルの見かけサイズです。ディレクトリの配下を含む集計サイズは足しません。失敗とスキップのパスがレポートにあれば、削除結果シートに1行ずつ出します。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Convert-CleanupReportToExcel.ps1 -InputFile C:\Temp\delete_target_list.txt
```

エクスプローラーで `Convert-CleanupReportToExcel.bat` をダブルクリックすると、レポートのテキストファイルを選んで Excel ブックを作ります。テキストファイルをこの bat にドロップしても変換できます。ウィンドウは結果を確認できるまで開いたままです。

省略時の出力先は、入力と同じフォルダの同名 `.xlsx` です。`-OutputFile` で変更できます。

Tera Term マクロ `Fetch-CleanupReport.ttl` は、SSH SCP でテキストを受信したあと、同じフォルダの変換スクリプトを 64bit の PowerShell 5.1 で起動します。パスワードはマクロに書かず、Tera Term の入力ダイアログを使います。マクロファイルは CP932 (Shift_JIS) で、改行は LF です。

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
