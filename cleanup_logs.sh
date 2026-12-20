#!/bin/bash
# ==============================================================================
# cleanup_logs.sh
# RHEL 9.8 環境向け ログファイル・空ディレクトリ削除スクリプト (シェルスクリプト単体動作)
# 削除対象一覧に加え、ベースディレクトリ配下のディレクトリ構造、ファイルサイズ、
# ディレクトリサイズ、ECSサービス別情報を同一テキストへ出力する。
# --report-only (-n) を指定すると削除確認と削除は行わず、そのテキスト出力のみで終了する。
#
# 対象ディレクトリ構成:
#   <BASE_DIR>/front/logs/<ecsサービス名>
#   <BASE_DIR>/back/logs/<ecsサービス名>
#   ※ <ecsサービス名>: intra-web, intra-api, sf-api, inter-api
#
# 削除条件:
#   1. <tier>/logs/<service> 配下の mid ディレクトリ配下を除いた、
#      本日更新されていないすべてのファイル群
#   2. <tier>/logs/<service>/mid 配下で、current シンボリックリンクおよび
#      current シンボリックリンクが指すディレクトリ配下すべてを除いた、
#      本日更新されていないすべてのファイル群、ならびにそれらを削除した際に
#      空になるディレクトリ群
#
# 性能上の注意:
#   bash 5.1 の read / mapfile は NUL 区切りだと 1 バイトずつ read(2) する。
#   find の出力はいったん一時ファイルへ書き、名前に改行が無ければ改行区切りへ変換して
#   バッファ付きで読む (prepare_records)。削除も 1 件ずつ rm を起動せず、まとめて行う。
# ==============================================================================

set -euo pipefail
shopt -s assoc_expand_once
# 呼び出し元の CDPATH による同名ディレクトリへの移動や標準出力の混入を防ぐ。
unset CDPATH

# ------------------------------------------------------------------------------
# 定数定義
# ------------------------------------------------------------------------------
readonly DEFAULT_BASE_DIR="/mnt/logs"
readonly DEFAULT_OUTPUT_FILE_NAME="delete_target_list.txt"
readonly -a TIERS=("front" "back")
readonly -a ECS_SERVICES=("intra-web" "intra-api" "sf-api" "inter-api")
readonly MAX_SYMLINK_HOPS=40
readonly SEPARATOR_LINE="================================================================================"
# 進捗を表示する間隔 (秒)
readonly PROGRESS_INTERVAL=5
# 削除時に 1 回でまとめて扱うパス数。xargs がさらに ARG_MAX に収まるよう分割する
readonly DELETE_CHUNK_SIZE=2000
# TSV でエスケープする文字 (\ TAB LF CR)
readonly TSV_SPECIAL_CHARS=$'\\\t\n\r'

# ------------------------------------------------------------------------------
# スクリプト自身のパス解決
# ------------------------------------------------------------------------------
# コマンド置換は末尾の改行を削る。同名の別パスと取り違えないよう NUL まで読む。
# shellcheck disable=SC2034 # nameref で呼び出し元の変数へ書き込む
read_link_path() {
  local -n destination="$1"
  shift
  IFS= read -r -d '' destination < <(readlink -z "$@")
}

read_link_path SCRIPT_REAL_PATH -f -- "${BASH_SOURCE[0]}"
SCRIPT_DIR="${SCRIPT_REAL_PATH%/*}"
[[ -n "$SCRIPT_DIR" ]] || SCRIPT_DIR="/"

# 起動時の LC_ALL。件数の多いループは関数内だけ LC_ALL=C にして bash の文字列処理を
# 速くする。そこから起動する find には元の値を渡し、エラーメッセージの言語を変えない。
# (空の LC_ALL は未設定と同じ扱いになる)
readonly ORIGINAL_LC_ALL="${LC_ALL-}"

# ------------------------------------------------------------------------------
# グローバル状態変数
# ------------------------------------------------------------------------------
BASE_DIR="$DEFAULT_BASE_DIR"
BASE_DIR_REAL=""
OUTPUT_DIR="$SCRIPT_DIR"
OUTPUT_FILE_NAME="$DEFAULT_OUTPUT_FILE_NAME"
OUTPUT_FILE=""
OUTPUT_FILE_REAL_PATH=""
# 同じベースディレクトリへの同時実行を防ぐロック
LOCK_FILE=""
LOCK_FD=""
LOCK_DIR=""
# 1 のとき削除確認と削除を行わず、同一テキストへの書き出しのみで終了する
REPORT_ONLY=0
# 1 のときスキャン警告が 1 件以上あれば終了コード 3 で終了する (削除失敗の 1 を優先)
FAIL_ON_SCAN_WARNING=0
INVENTORY_MAX_DEPTH=""

TODAY_STR=""
TODAY_EPOCH=0
EXEC_TIMESTAMP=""

# 一時ファイル置き場 (終了時に削除する)
WORK_DIR=""
# 置き換え用の出力先一時ファイル (中断時に残さない)
REPORT_TMP_FILE=""
# 実行中のバックグラウンド find / 削除プロセス (中断時に止める)
BG_PID=""
BG_PGID=""
# prepare_records が設定する、読み取り用ファイルと区切り文字
RECORDS_FILE=""
RECORDS_DELIM=""
# エスケープ結果の受け渡し用 (サブシェルを起動しない)
ESCAPED=""
DISPLAY_WIDTH=0

# レポートの状態。中断時に [削除実行結果] を書くかどうかの判定に使う
REPORT_WRITTEN=0
RESULT_WRITTEN=0
DELETION_STARTED=0
IN_DELETE_CHUNK=0
IN_DELETE_CHUNK_KIND=""
IN_DELETE_CHUNK_COUNT=0
IN_DELETE_CHUNK_TOTAL=0
PROCESSED_DEL_FILES=0
PROCESSED_DEL_DIRS=0

# 構造パス上のシンボリックリンクおよびファイルシステム境界の記録
BASE_DEV=""
declare -A FOLLOWED_STRUCT_LINKS=()
declare -A BLOCKED_STRUCT_PATHS=()
declare -a STRUCT_WALK_ROOTS=()
declare -a STRUCT_WALK_OFFSETS=()
declare -a STRUCT_WALK_REALS=()
XDEV_SKIPPED_COUNT=0
XDEV_FIRST_PATH=""

# current シンボリックリンクおよび保護対象パス (物理パスで保持)
declare -A PROTECTED_EXACT=()
declare -a PROTECTED_TREES=()
declare -A PROTECTED_TREE_SET=()
PROTECT_ALL=0
CURRENT_RECHECK_FAILED=0
RECHECK_NEW_PROTECTIONS=0
declare -a CURRENT_LINK_RECORDS=()
declare -a INTERMEDIATE_LINK_RECORDS=()
declare -A INTERMEDIATE_LINK_SEEN=()
# スキャン後に作られる、または使い続けるファイル (レポート、スクリプト本体、ロック)。
# mid 配下にあっても、その親ディレクトリは空とみなさない
declare -a SAVED_FILE_PATHS=()

# サービスごとの集計結果 (front/back x 4サービス = 8スロット)
declare -a SLOT_LABELS=()
declare -a SLOT_PATHS=()
declare -a SLOT_EXISTS=()
declare -a SLOT_BLOCK_REASON=()
declare -a SLOT_NONMID_FILE_COUNTS=()
declare -a SLOT_MID_FILE_COUNTS=()
declare -a SLOT_TOTAL_FILE_COUNTS=()
declare -a SLOT_DIR_COUNTS=()

# スキャン時のデバイス番号:inode:種別 TAB パスを NUL 区切りで保持する。
DEL_FILES_NUL=""
DEL_DIRS_NUL="" # find -depth の順 (深い階層から親の順) で格納
TOTAL_DEL_FILES=0
TOTAL_DEL_DIRS=0

SCAN_WARNINGS=0
# スキャン中の警告本文。レポートの [スキャン警告詳細] へ書き出す
declare -a WARN_MESSAGES=()
# current が mid の外を守っている記録。スキャンエラーとは分けて書く
declare -a PROTECTION_NOTES=()
# 削除時の失敗・スキップ。KIND, 状態, パス, 理由をタブ区切りで保持する
declare -a DELETE_ISSUE_ROWS=()

# 削除結果の件数 (中断時にも途中までの件数を書けるようグローバルに持つ)
DEL_FILES_DELETED=0
DEL_FILES_SKIPPED=0
DEL_FILES_FAILED=0
DEL_DIRS_DELETED=0
DEL_DIRS_SKIPPED=0
DEL_DIRS_FAILED=0

# ディレクトリ構造・サイズ一覧 (レポート内 TSV。削除実行前のスナップショット)
declare -a INV_SERVICE_ROWS=()
# 人が読めるサービス別サイズ行 (collect_size_inventory が埋める)
declare -a INV_SERVICE_ROWS_HUMAN=()
# 構造行 (E 行) を並べ替えて書いたファイルと行数
INV_ROWS_FILE=""
INV_ENTRY_COUNT=0

# ------------------------------------------------------------------------------
# ヘルプ表示
# ------------------------------------------------------------------------------
usage() {
  cat <<EOF
使用方法: $(basename -- "${BASH_SOURCE[0]}") [オプション]

オプション:
  -d, --target-dir DIR     ログ出力ベースディレクトリを指定します
                           (デフォルト: ${DEFAULT_BASE_DIR})
  -o, --output-dir DIR     削除対象一覧およびディスク容量ファイルの出力先ディレクトリを指定します
                           (デフォルト: スクリプト配置ディレクトリ: ${SCRIPT_DIR})
  -f, --output-file NAME   出力ファイル名を指定します (パス区切り '/' は不可)
                           (デフォルト: ${DEFAULT_OUTPUT_FILE_NAME})
                           ※ 同名ファイルが存在する場合は上書きします
      --max-depth N        構造一覧の深さを制限します (ベース自身は 0、省略時は無制限)
                           ディレクトリサイズは深さに関係なく、配下のファイルと
                           シンボリックリンクの見かけバイト数の合計です (find の %s。
                           ディレクトリ自身のメタデータサイズは含めません)。
                           構造一覧の行とサービス別の件数は制限内のみの部分集計です。
                           削除対象の検索には影響しません。
  -n, --report-only        削除確認と削除は行いません。削除対象一覧、ディスク容量、
                           ベースディレクトリ配下のディレクトリ構造、ファイルサイズ、
                           ディレクトリサイズ、ECSサービス別情報を同一テキストへ
                           書き出して終了します
      --fail-on-scan-warning
                           スキャン警告が 1 件以上ある場合に終了コード 3 で終了します
                           (削除失敗がある場合は終了コード 1 を優先します)
  -h, --help               このヘルプを表示して終了します

対象 ECS サービス:
  ${ECS_SERVICES[*]}

走査範囲:
  削除対象の検索およびディレクトリ構造の取得は、起点のファイルシステム内のみ走査します
  (find -xdev。別ファイルシステムのマウント配下には降りません)。
  ベースディレクトリ、およびサービスディレクトリ / mid に至るパス自身が
  シンボリックリンクの場合はその先を辿りますが、それより深いリンクは辿りません。

終了コード:
  0  正常終了 (削除スキップのみ、キャンセル、または既定でのスキャン警告ありを含む)
  1  実行時エラー (ベースディレクトリ不在、ロック競合、削除失敗など)
  2  コマンドライン引数エラー (不明オプション、不正な値、スクリプト本体への出力指定など)
  3  --fail-on-scan-warning 指定時にスキャン警告が 1 件以上発生 (削除失敗が無い場合)

出力ファイル:
  削除対象一覧、ディスク容量に加え、ベースディレクトリ配下のディレクトリ構造、
  ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を同一テキストへ書き出します。
  サイズは削除実行前のスナップショットです。
  スキャン警告、削除の失敗、スキップがあった場合は、そのパスと理由も同じテキストへ書き出します。
  current が mid の外の一部を守る場合は [保護範囲の注意] を書きます。
  ベースディレクトリ、サービスディレクトリ、別サービス全体、mid 全体を守る場合はスキャン警告にします。
  多段 current リンクの途中にあるリンクは [多段リンクの途中] に書き出します。

削除の直前確認:
  確認から削除までの間に更新されたファイル (本日更新) は削除せず、スキップとして記録します。
  空でなくなったディレクトリも削除しません。中断 (Ctrl+C など) した場合は、その旨を
  [削除実行結果] に記録します。

一時ファイル:
  TMPDIR (既定: /tmp) に作業ディレクトリを作り、終了時に削除します。

同時実行:
  同じベースディレクトリに対する同時実行を防ぐため、ロックファイルを使います。
  /var/lock に書き込めるときは /var/lock/cleanup_logs.<ハッシュ>.lock、
  そうでなければ出力先の .cleanup_logs.<ハッシュ>.lock です。
  flock が使えない場合は、同じパスに .dir を作って代用します。
EOF
}

# ------------------------------------------------------------------------------
# エラー出力ヘルパー
# ------------------------------------------------------------------------------
err() {
  printf '[ERROR] %s\n' "$*" >&2
}

warn() {
  printf '[WARN] %s\n' "$*" >&2
  WARN_MESSAGES+=("$*")
  SCAN_WARNINGS=$(( SCAN_WARNINGS + 1 ))
}

# 削除中のスキップ。スキャン警告件数には含めない
note_skip() {
  printf '[WARN] %s\n' "$*" >&2
}

progress() {
  printf '[進捗] %s\n' "$*" >&2
}

# ------------------------------------------------------------------------------
# コマンドライン引数解析
# ------------------------------------------------------------------------------
parse_args() {
  while (( $# > 0 )); do
    case "$1" in
      -d|--target-dir)
        if (( $# < 2 )) || [[ -z "$2" ]]; then
          err "オプション $1 にはディレクトリパスを指定してください。"
          usage >&2
          exit 2
        fi
        BASE_DIR="$2"
        shift 2
        ;;
      --target-dir=*)
        BASE_DIR="${1#*=}"
        if [[ -z "$BASE_DIR" ]]; then
          err "オプション --target-dir にはディレクトリパスを指定してください。"
          usage >&2
          exit 2
        fi
        shift
        ;;
      -o|--output-dir)
        if (( $# < 2 )) || [[ -z "$2" ]]; then
          err "オプション $1 には出力先ディレクトリパスを指定してください。"
          usage >&2
          exit 2
        fi
        OUTPUT_DIR="$2"
        shift 2
        ;;
      --output-dir=*)
        OUTPUT_DIR="${1#*=}"
        if [[ -z "$OUTPUT_DIR" ]]; then
          err "オプション --output-dir には出力先ディレクトリパスを指定してください。"
          usage >&2
          exit 2
        fi
        shift
        ;;
      -f|--output-file)
        if (( $# < 2 )) || [[ -z "$2" ]]; then
          err "オプション $1 には出力ファイル名を指定してください。"
          usage >&2
          exit 2
        fi
        OUTPUT_FILE_NAME="$2"
        shift 2
        ;;
      --output-file=*)
        OUTPUT_FILE_NAME="${1#*=}"
        if [[ -z "$OUTPUT_FILE_NAME" ]]; then
          err "オプション --output-file には出力ファイル名を指定してください。"
          usage >&2
          exit 2
        fi
        shift
        ;;
      --max-depth|--max-depth=*)
        local depth_arg
        if [[ "$1" == --max-depth ]]; then
          if (( $# < 2 )); then
            err "オプション --max-depth には 0 以上の整数を指定してください。"
            exit 2
          fi
          depth_arg="$2"
          shift 2
        else
          depth_arg="${1#*=}"
          shift
        fi
        if [[ ! "$depth_arg" =~ ^[0-9]+$ ]] || (( ${#depth_arg} > 9 )); then
          err "オプション --max-depth には 0 以上の整数 (9 桁以内) を指定してください: ${depth_arg}"
          exit 2
        fi
        INVENTORY_MAX_DEPTH=$(( 10#$depth_arg ))
        ;;
      -n|--report-only)
        REPORT_ONLY=1
        shift
        ;;
      --fail-on-scan-warning)
        FAIL_ON_SCAN_WARNING=1
        shift
        ;;
      -h|--help)
        usage
        exit 0
        ;;
      *)
        err "不明なオプションまたは引数です: $1"
        usage >&2
        exit 2
        ;;
    esac
  done
}

# ------------------------------------------------------------------------------
# find -path 用のグロブメタ文字エスケープ
# ------------------------------------------------------------------------------
escape_find_pattern() {
  local s="$1"
  s="${s//\\/\\\\}"
  s="${s//\*/\\*}"
  s="${s//\?/\\?}"
  s="${s//\[/\\[}"
  s="${s//\]/\\]}"
  printf '%s' "$s"
}

# ------------------------------------------------------------------------------
# パス検証・正規化
# ------------------------------------------------------------------------------
validate_and_normalize_paths() {
  if [[ ! -d "$BASE_DIR" ]]; then
    err "指定されたベースディレクトリが存在しないか、ディレクトリではありません: ${BASE_DIR}"
    exit 1
  fi

  # ベースディレクトリを論理フルパスへ正規化 (末尾スラッシュ除去)
  local absolute_dir
  if ! IFS= read -r -d '' absolute_dir < <(cd -- "$BASE_DIR" && printf '%s\0' "$PWD"); then
    err "指定されたベースディレクトリへアクセスできません (権限などを確認してください): ${BASE_DIR}"
    exit 1
  fi
  BASE_DIR="$absolute_dir"
  read_link_path BASE_DIR_REAL -f -- "$BASE_DIR"

  # 出力ファイル名の妥当性チェック
  if [[ "$OUTPUT_FILE_NAME" == *"/"* || "$OUTPUT_FILE_NAME" == "." || "$OUTPUT_FILE_NAME" == ".." ]]; then
    err "出力ファイル名にパス区切り '/' や '.' / '..' は指定できません: ${OUTPUT_FILE_NAME} (出力先ディレクトリは -o オプションで指定してください)"
    exit 2
  fi

  # 出力先ディレクトリの作成・検証
  if [[ ! -e "$OUTPUT_DIR" ]]; then
    if ! mkdir -p -- "$OUTPUT_DIR"; then
      err "出力先ディレクトリの作成に失敗しました: ${OUTPUT_DIR}"
      exit 1
    fi
  elif [[ ! -d "$OUTPUT_DIR" ]]; then
    err "指定された出力先がディレクトリではありません: ${OUTPUT_DIR}"
    exit 1
  fi

  if [[ ! -w "$OUTPUT_DIR" ]]; then
    err "出力先ディレクトリへの書き込み権限がありません: ${OUTPUT_DIR}"
    exit 1
  fi

  if ! IFS= read -r -d '' absolute_dir < <(cd -- "$OUTPUT_DIR" && printf '%s\0' "$PWD"); then
    err "出力先ディレクトリへアクセスできません (権限などを確認してください): ${OUTPUT_DIR}"
    exit 1
  fi
  OUTPUT_DIR="$absolute_dir"
  OUTPUT_FILE="${OUTPUT_DIR%/}/${OUTPUT_FILE_NAME}"

  if [[ -d "$OUTPUT_FILE" ]]; then
    err "出力ファイルパスと同名のディレクトリが既に存在します: ${OUTPUT_FILE}"
    exit 1
  fi

  # スクリプト本体および出力ファイル自身の物理パスを誤削除防止用に保護登録
  local out_dir_real
  read_link_path out_dir_real -f -- "$OUTPUT_DIR"
  OUTPUT_FILE_REAL_PATH="${out_dir_real%/}/${OUTPUT_FILE_NAME}"
  # レポートの上書きはリダイレクトなので、削除保護とは別にスクリプト本体を避ける。
  # ハードリンクと、スクリプトを指すシンボリックリンクも同じ実体として拒否する。
  if [[ "$OUTPUT_FILE_REAL_PATH" == "$SCRIPT_REAL_PATH" ]] ||
    { [[ -e "$OUTPUT_FILE" || -L "$OUTPUT_FILE" ]] && [[ "$OUTPUT_FILE" -ef "$SCRIPT_REAL_PATH" ]]; }; then
    err "出力ファイルがスクリプト本体と同じファイルです。別の名前を -f または -o で指定してください: ${OUTPUT_FILE}"
    exit 2
  fi
  PROTECTED_EXACT["$SCRIPT_REAL_PATH"]=1
  PROTECTED_EXACT["$OUTPUT_FILE_REAL_PATH"]=1
  SAVED_FILE_PATHS+=("$OUTPUT_FILE" "$OUTPUT_FILE_REAL_PATH" "$SCRIPT_REAL_PATH")
}

# ------------------------------------------------------------------------------
# 一時ファイル置き場の作成 (終了時に削除する)
# ------------------------------------------------------------------------------
create_work_dir() {
  local tmp_root="${TMPDIR:-/tmp}"
  if ! WORK_DIR="$(mktemp -d "${tmp_root%/}/cleanup_logs.XXXXXXXXXX")"; then
    WORK_DIR=""
    err "一時ディレクトリを作成できません。TMPDIR (現在: ${tmp_root}) に書き込めるか確認してください。"
    exit 1
  fi
  # 一時ディレクトリがベース配下にある特殊な環境でも、作業中のファイルや親ディレクトリを消さない
  local work_real
  work_real="$(readlink -f -- "$WORK_DIR")"
  if path_is_within "$work_real" "$BASE_DIR_REAL"; then
    PROTECTED_TREES+=("$work_real")
    SAVED_FILE_PATHS+=("$WORK_DIR" "$work_real")
  fi
}

# ------------------------------------------------------------------------------
# 保護対象の検索表を作る (collect_all_current_protections の後に呼ぶ)
# ------------------------------------------------------------------------------
build_protection_index() {
  PROTECTED_TREE_SET=()
  PROTECT_ALL=0
  local tree
  for tree in "${PROTECTED_TREES[@]}"; do
    if [[ -z "$tree" || "$tree" == "/" ]]; then
      PROTECT_ALL=1
      continue
    fi
    PROTECTED_TREE_SET["${tree%/}"]=1
  done
}

# ------------------------------------------------------------------------------
# 物理パスが保護対象か判定 (0: 保護対象, 1: 保護対象外)
# 保護ツリーは件数が多くても速いよう、パス自身と祖先を順に検索表で引く。
# ------------------------------------------------------------------------------
is_protected_real_path() {
  local p="$1"

  if [[ -n "${PROTECTED_EXACT["$p"]+x}" ]]; then
    return 0
  fi
  if (( PROTECT_ALL == 1 )); then
    return 0
  fi
  if (( ${#PROTECTED_TREE_SET[@]} == 0 )); then
    return 1
  fi
  while [[ -n "$p" ]]; do
    if [[ -n "${PROTECTED_TREE_SET["$p"]+x}" ]]; then
      return 0
    fi
    p="${p%/*}"
  done
  return 1
}

# ------------------------------------------------------------------------------
# ディレクトリが、スキャン後に作られるレポート、スクリプト本体、ロックの親か
# レポートファイルはスキャンより後に作られる。空に見えても、そのディレクトリと
# 祖先は削除しない。右辺のパターンは引用部をリテラルとして比較する。
# ------------------------------------------------------------------------------
directory_holds_saved_file() {
  local dir candidate
  for dir in "$1" "$2"; do
    dir="${dir%/}"
    if [[ -z "$dir" || "$dir" == "/" ]]; then
      continue
    fi
    for candidate in "${SAVED_FILE_PATHS[@]}"; do
      if [[ -z "$candidate" ]]; then
        continue
      fi
      case "$candidate" in
        "$dir"/*) return 0 ;;
      esac
    done
  done
  return 1
}

# ------------------------------------------------------------------------------
# 指定パス (シンボリックリンク自身を含む) の物理親ディレクトリ付き正規パスを取得
# ------------------------------------------------------------------------------
resolve_entry_real_path() {
  local entry_path="$1"
  local parent_dir base_name parent_real
  if [[ "$entry_path" == */* ]]; then
    parent_dir="${entry_path%/*}"
    [[ -n "$parent_dir" ]] || parent_dir="/"
  else
    parent_dir="."
  fi
  base_name="${entry_path##*/}"
  read_link_path parent_real -m -- "$parent_dir" || return 1
  printf '%s/%s' "${parent_real%/}" "$base_name"
}

# ------------------------------------------------------------------------------
# child が parent 自身、または parent の配下なら 0
# ------------------------------------------------------------------------------
path_is_within() {
  local child="${1%/}"
  local parent="${2%/}"
  if [[ -z "$child" ]]; then
    child="/"
  fi
  if [[ -z "$parent" ]]; then
    parent="/"
  fi
  if [[ "$parent" == "/" ]]; then
    return 0
  fi
  [[ "$child" == "$parent" || "$child" == "$parent"/* ]]
}

# ------------------------------------------------------------------------------
# 構造パス (<base>/{front,back}/logs/{service}/mid) のシンボリックリンクと
# ファイルシステム境界を事前検査し、削除スキャンと構造一覧の辿り方を一致させる
# ------------------------------------------------------------------------------
prepare_structural_paths() {
  FOLLOWED_STRUCT_LINKS=()
  BLOCKED_STRUCT_PATHS=()
  STRUCT_WALK_ROOTS=()
  STRUCT_WALK_OFFSETS=()
  STRUCT_WALK_REALS=()
  XDEV_SKIPPED_COUNT=0
  XDEV_FIRST_PATH=""

  BASE_DEV="$(find -H "$BASE_DIR" -maxdepth 0 -printf '%D' 2>/dev/null || true)"
  local base_prefix="${BASE_DIR%/}"
  local -A seen_walk=()
  local -a walk_d1=() walk_d2=() walk_d3=() walk_d4=()
  local -a walk_r1=() walk_r2=() walk_r3=() walk_r4=()
  local -a walk_target_reals=()
  local -A checked_path=()
  local tier service p par cur_dev p_dev p_real par_real
  local prev_real overlaps_prev wi
  local -a chain_paths=() chain_parents=() chain_depths=()
  local idx d

  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      chain_paths=(
        "${base_prefix}/${tier}"
        "${base_prefix}/${tier}/logs"
        "${base_prefix}/${tier}/logs/${service}"
        "${base_prefix}/${tier}/logs/${service}/mid"
      )
      chain_parents=(
        "$BASE_DIR"
        "${base_prefix}/${tier}"
        "${base_prefix}/${tier}/logs"
        "${base_prefix}/${tier}/logs/${service}"
      )
      chain_depths=(1 2 3 4)
      cur_dev="$BASE_DEV"

      for (( idx = 0; idx < 4; idx++ )); do
        p="${chain_paths[idx]}"
        par="${chain_parents[idx]}"
        d="${chain_depths[idx]}"

        if [[ -n "${BLOCKED_STRUCT_PATHS["$par"]+x}" ]]; then
          BLOCKED_STRUCT_PATHS["$p"]="${BLOCKED_STRUCT_PATHS["$par"]}"
          continue
        fi

        if [[ -n "${checked_path["$p"]+x}" ]]; then
          if [[ -n "${BLOCKED_STRUCT_PATHS["$p"]+x}" ]]; then
            continue
          fi
          if [[ -n "${FOLLOWED_STRUCT_LINKS["$p"]+x}" ]]; then
            cur_dev="$(find -H "$p" -maxdepth 0 -printf '%D' 2>/dev/null || true)"
          fi
          continue
        fi
        checked_path["$p"]=1

        if [[ -L "$p" ]]; then
          if [[ ! -d "$p" ]]; then
            warn "サービスパス上のシンボリックリンクが辿れないかディレクトリではありません: ${p}"
            BLOCKED_STRUCT_PATHS["$p"]="link"
            continue
          fi
          read_link_path p_real -f -- "$p" 2>/dev/null || p_real=""
          read_link_path par_real -f -- "$par" 2>/dev/null || par_real=""
          if [[ -z "$p_real" ]] || { [[ -n "$par_real" ]] && path_is_within "$par_real" "$p_real"; }; then
            warn "サービスパス上のシンボリックリンクが循環または上位ディレクトリを指しているため辿りません: ${p} -> ${p_real:-"(解決不可)"}"
            BLOCKED_STRUCT_PATHS["$p"]="link"
            continue
          fi
          # ベース配下の別パスや他の構造リンク先と重複するリンクは二重計上・二重削除を防ぐため辿らない
          overlaps_prev=0
          if [[ "$BASE_DIR_REAL" != "/" ]] && path_is_within "$p_real" "$BASE_DIR_REAL"; then
            overlaps_prev=1
          else
            for prev_real in "${walk_target_reals[@]}"; do
              if path_is_within "$p_real" "$prev_real" || path_is_within "$prev_real" "$p_real"; then
                overlaps_prev=1
                break
              fi
            done
          fi
          if (( overlaps_prev == 1 )); then
            warn "サービスパス上のシンボリックリンクがベース内または他の構造リンク先と重複するため辿りません: ${p} -> ${p_real}"
            BLOCKED_STRUCT_PATHS["$p"]="link"
            continue
          fi
          FOLLOWED_STRUCT_LINKS["$p"]=1
          walk_target_reals+=("$p_real")
          if [[ -z "${seen_walk["$p"]+x}" ]]; then
            seen_walk["$p"]=1
            case "$d" in
              1) walk_d1+=("$p"); walk_r1+=("$p_real") ;;
              2) walk_d2+=("$p"); walk_r2+=("$p_real") ;;
              3) walk_d3+=("$p"); walk_r3+=("$p_real") ;;
              4) walk_d4+=("$p"); walk_r4+=("$p_real") ;;
            esac
          fi
          cur_dev="$(find -H "$p" -maxdepth 0 -printf '%D' 2>/dev/null || true)"
        elif [[ -d "$p" ]]; then
          p_dev="$(find -H "$p" -maxdepth 0 -printf '%D' 2>/dev/null || true)"
          if [[ -n "$cur_dev" && -n "$p_dev" && "$p_dev" != "$cur_dev" ]]; then
            BLOCKED_STRUCT_PATHS["$p"]="xdev"
            XDEV_SKIPPED_COUNT=$(( XDEV_SKIPPED_COUNT + 1 ))
            if [[ -z "$XDEV_FIRST_PATH" ]]; then
              XDEV_FIRST_PATH="$p"
            fi
          fi
        fi
      done
    done
  done

  # 深いリンクから順に走査し、親ディレクトリの集計へボトムアップに積み上げる
  for (( wi = 0; wi < ${#walk_d4[@]}; wi++ )); do STRUCT_WALK_ROOTS+=("${walk_d4[wi]}"); STRUCT_WALK_OFFSETS+=(4); STRUCT_WALK_REALS+=("${walk_r4[wi]}"); done
  for (( wi = 0; wi < ${#walk_d3[@]}; wi++ )); do STRUCT_WALK_ROOTS+=("${walk_d3[wi]}"); STRUCT_WALK_OFFSETS+=(3); STRUCT_WALK_REALS+=("${walk_r3[wi]}"); done
  for (( wi = 0; wi < ${#walk_d2[@]}; wi++ )); do STRUCT_WALK_ROOTS+=("${walk_d2[wi]}"); STRUCT_WALK_OFFSETS+=(2); STRUCT_WALK_REALS+=("${walk_r2[wi]}"); done
  for (( wi = 0; wi < ${#walk_d1[@]}; wi++ )); do STRUCT_WALK_ROOTS+=("${walk_d1[wi]}"); STRUCT_WALK_OFFSETS+=(1); STRUCT_WALK_REALS+=("${walk_r1[wi]}"); done
}

# ------------------------------------------------------------------------------
# current の保護範囲が mid の外まで広がるとき、理由を分けて記録する
# ベース、サービス、別サービス全体、mid 全体を含む場合は削除がほぼ無効になるためスキャン警告にする。
# mid の外の一部だけを守る場合は、対応自体は仕様どおりなので警告件数には含めない。
# ------------------------------------------------------------------------------
note_protection_scope() {
  local target_real="$1"
  local mid_dir_real="$2"
  local service_dir_real="$3"
  local link_path="$4"
  local base_real="$BASE_DIR_REAL"

  if [[ -z "$target_real" ]]; then
    return 0
  fi
  target_real="${target_real%/}"
  [[ -n "$target_real" ]] || target_real="/"
  if [[ -n "$mid_dir_real" ]]; then
    mid_dir_real="${mid_dir_real%/}"
    [[ -n "$mid_dir_real" ]] || mid_dir_real="/"
  fi
  if [[ -n "$service_dir_real" ]]; then
    service_dir_real="${service_dir_real%/}"
    [[ -n "$service_dir_real" ]] || service_dir_real="/"
  fi
  if [[ -n "$base_real" ]]; then
    base_real="${base_real%/}"
    [[ -n "$base_real" ]] || base_real="/"
  fi

  if [[ "$target_real" == "/" ]] || { [[ -n "$base_real" ]] && path_is_within "$base_real" "$target_real"; }; then
    warn "current のリンク先がベースディレクトリ以上を含むため、スキャン対象の古いファイルは削除しません: ${link_path} -> ${target_real}"
    return 0
  fi
  if [[ -n "$service_dir_real" ]] && path_is_within "$service_dir_real" "$target_real"; then
    if [[ "$target_real" == "$service_dir_real" ]]; then
      warn "current のリンク先がサービスディレクトリ全体を含むため、その配下の古いファイルは削除しません: ${link_path} -> ${target_real}"
    else
      # サービスを含む親を守ると、兄弟サービスも削除されない。文言を分けて気づけるようにする。
      warn "current のリンク先がサービスディレクトリより広い範囲を含むため、その範囲の古いファイルは削除しません: ${link_path} -> ${target_real}"
    fi
    return 0
  fi
  if [[ -n "$mid_dir_real" && "$target_real" == "$mid_dir_real" ]]; then
    warn "current のリンク先が mid ディレクトリ全体です。mid 配下の古いファイルは削除しません: ${link_path} -> ${target_real}"
    return 0
  fi

  # 8 サービスのうち、リンク先が別サービスディレクトリ自身またはその祖先にあたるものを検出
  local -a other_svcs=()
  local ot os odir oreal
  for ot in "${TIERS[@]}"; do
    for os in "${ECS_SERVICES[@]}"; do
      odir="${BASE_DIR%/}/${ot}/logs/${os}"
      if [[ -z "${BLOCKED_STRUCT_PATHS["$odir"]+x}" && -d "$odir" ]]; then
        read_link_path oreal -f -- "$odir" 2>/dev/null || oreal=""
        oreal="${oreal%/}"
        if [[ -n "$oreal" && "$oreal" != "$service_dir_real" ]] && path_is_within "$oreal" "$target_real"; then
          other_svcs+=("${ot}/${os}")
        fi
      fi
    done
  done
  if (( ${#other_svcs[@]} > 0 )); then
    local other_list=""
    local idx
    for (( idx = 0; idx < ${#other_svcs[@]}; idx++ )); do
      if (( idx > 0 )); then
        other_list+=", "
      fi
      other_list+="${other_svcs[idx]}"
    done
    warn "current のリンク先が別のサービスディレクトリ全体 (${other_list}) を含むため、そのサービスの古いファイルは削除しません: ${link_path} -> ${target_real}"
    return 0
  fi

  if [[ -n "$mid_dir_real" ]] && ! path_is_within "$target_real" "$mid_dir_real"; then
    PROTECTION_NOTES+=("current のリンク先が mid の外です。リンク先とその配下は削除しません: ${link_path} -> ${target_real}")
  fi
}

# パス文字列を '/' で分割し、空でない要素を配列 PATH_PARTS へ詰める (改行や空白を壊さない)
declare -a PATH_PARTS=()
split_path_components() {
  local s="$1"
  local seg
  PATH_PARTS=()
  while [[ -n "$s" ]]; do
    if [[ "$s" == */* ]]; then
      seg="${s%%/*}"
      s="${s#*/}"
    else
      seg="$s"
      s=""
    fi
    if [[ -n "$seg" ]]; then
      PATH_PARTS+=("$seg")
    fi
  done
}

# 物理パスが構造リンク先またはベース実パス配下なら、レポート出力用の論理パスへ読み替える
# shellcheck disable=SC2034 # nameref で呼び出し元の変数へ書き込む
real_to_display_path() {
  local p="$1"
  local -n display_path="$2"
  local wi sr
  for (( wi = 0; wi < ${#STRUCT_WALK_REALS[@]}; wi++ )); do
    sr="${STRUCT_WALK_REALS[wi]}"
    if [[ -n "$sr" ]] && path_is_within "$p" "$sr"; then
      display_path="${STRUCT_WALK_ROOTS[wi]%/}${p#"${sr%/}"}"
      return 0
    fi
  done
  if [[ "$BASE_DIR" != "$BASE_DIR_REAL" ]] && path_is_within "$p" "$BASE_DIR_REAL"; then
    display_path="${BASE_DIR%/}${p#"${BASE_DIR_REAL%/}"}"
  else
    display_path="$p"
  fi
}

# ------------------------------------------------------------------------------
# 1 件の current シンボリックリンクをパス要素ごとに辿り、途中リンクも含めて保護登録する
# mode: "scan" (初回スキャン・記録あり) / "recheck" (削除直前の再解決・記録なし)
# ------------------------------------------------------------------------------
resolve_current_link_chain() {
  local link_path="$1"
  local mid_dir="$2"
  local mid_dir_real="$3"
  local service_dir_real="$4"
  local mode="${5:-scan}"

  local link_real="${mid_dir_real%/}${link_path#"$mid_dir"}"
  PROTECTED_EXACT["$link_real"]=1

  local link_parent_real
  if [[ "$link_real" == */* ]]; then
    link_parent_real="${link_real%/*}"
    [[ -n "$link_parent_real" ]] || link_parent_real="/"
  else
    link_parent_real="/"
  fi

  local raw_target=""
  local is_loop=0
  local hops=0
  if read_link_path raw_target -- "$link_path" 2>/dev/null; then
    local resolved
    if [[ "$raw_target" == /* ]]; then
      resolved="/"
    else
      resolved="$link_parent_real"
    fi
    split_path_components "$raw_target"
    local -a queue=("${PATH_PARTS[@]}")
    hops=1

    local comp candidate sub_target disp_path
    while (( ${#queue[@]} > 0 )); do
      comp="${queue[0]}"
      queue=("${queue[@]:1}")
      if [[ "$comp" == "." ]]; then
        continue
      fi
      if [[ "$comp" == ".." ]]; then
        resolved="${resolved%/*}"
        [[ -n "$resolved" ]] || resolved="/"
        continue
      fi
      if [[ "$resolved" == "/" ]]; then
        candidate="/${comp}"
      else
        candidate="${resolved}/${comp}"
      fi

      if [[ -L "$candidate" ]]; then
        PROTECTED_EXACT["$candidate"]=1
        if (( hops >= MAX_SYMLINK_HOPS )); then
          is_loop=1
          break
        fi
        if ! read_link_path sub_target -- "$candidate" 2>/dev/null; then
          if [[ "$mode" == "recheck" ]]; then CURRENT_RECHECK_FAILED=1; fi
          break
        fi
        if [[ "$mode" == "scan" && "$candidate" != "$link_real" && -z "${INTERMEDIATE_LINK_SEEN["$candidate"]+x}" ]]; then
          INTERMEDIATE_LINK_SEEN["$candidate"]=1
          real_to_display_path "$candidate" disp_path
          INTERMEDIATE_LINK_RECORDS+=("${disp_path} -> ${sub_target}")
        fi
        hops=$(( hops + 1 ))
        if [[ "$sub_target" == /* ]]; then
          resolved="/"
        fi
        split_path_components "$sub_target"
        if (( ${#PATH_PARTS[@]} > 0 )); then
          queue=("${PATH_PARTS[@]}" "${queue[@]}")
        fi
      else
        resolved="$candidate"
      fi
    done
  elif [[ "$mode" == "recheck" && -L "$link_path" ]]; then
    CURRENT_RECHECK_FAILED=1
  fi

  if (( is_loop == 1 )); then
    if [[ "$mode" == "scan" ]]; then
      warn "循環シンボリックリンクを検出しました (削除対象から除外します): ${link_path}"
      CURRENT_LINK_RECORDS+=("${link_path} -> (循環シンボリックリンク: リンク自体を除外)")
    fi
  elif [[ -e "$link_path" ]]; then
    local target_real=""
    if read_link_path target_real -f -- "$link_path" 2>/dev/null; then
      PROTECTED_TREES+=("$target_real")
      if [[ "$mode" == "scan" ]]; then
        note_protection_scope "$target_real" "$mid_dir_real" "$service_dir_real" "$link_path"
        CURRENT_LINK_RECORDS+=("${link_path} -> ${target_real}")
      fi
    else
      if [[ "$mode" == "scan" ]]; then
        warn "シンボリックリンク先の解決に失敗しました (リンク自体を除外します): ${link_path}"
        CURRENT_LINK_RECORDS+=("${link_path} -> (解決不可: リンク自体を除外)")
      else
        CURRENT_RECHECK_FAILED=1
      fi
    fi
  else
    # リンク先が存在しない壊れたリンクはリンク自体と途中リンクだけを保護し、
    # readlink -m による .. の文字列畳み込みで既存ディレクトリを誤保護しない
    if [[ "$mode" == "scan" ]]; then
      local broken_target=""
      if read_link_path broken_target -m -- "$link_path" 2>/dev/null; then
        CURRENT_LINK_RECORDS+=("${link_path} -> ${broken_target} (リンク先が存在しません: リンク自体を除外)")
      else
        warn "シンボリックリンク先の解決に失敗しました (リンク自体を除外します): ${link_path}"
        CURRENT_LINK_RECORDS+=("${link_path} -> (解決不可: リンク自体を除外)")
      fi
    fi
  fi
}

# ------------------------------------------------------------------------------
# mid 配下の current シンボリックリンクおよびリンク先ディレクトリを保護登録
# ------------------------------------------------------------------------------
collect_protected_paths_in_mid() {
  local mid_dir="$1"
  local mid_dir_real="$2"
  local service_dir_real="$3"
  local mode="${4:-scan}"
  local link_path find_pid find_rc link_fd

  # リンクの解決でもプロセス置換を使うため、先に find の PID を保存する。
  exec {link_fd}< <(find -H "$mid_dir" -xdev -type l -name 'current' -print0)
  find_pid=$!
  while IFS= read -r -d '' link_path; do
    resolve_current_link_chain "$link_path" "$mid_dir" "$mid_dir_real" "$service_dir_real" "$mode"
  done <&"$link_fd"
  exec {link_fd}<&-
  find_rc=0
  wait "$find_pid" || find_rc=$?
  if (( find_rc != 0 )) && [[ "$mode" == "scan" ]]; then
    warn "current シンボリックリンクの検索中にエラーが発生しました (exit=${find_rc}): ${mid_dir}"
  elif (( find_rc != 0 )); then
    # current は他サービスも保護できる。検索が不完全な状態で削除を続けない。
    err "削除直前の current 検索に失敗しました (exit=${find_rc}): ${mid_dir}"
    CURRENT_RECHECK_FAILED=1
  fi
}

# ------------------------------------------------------------------------------
# 全サービスの current シンボリックリンクを事前収集
# ------------------------------------------------------------------------------
collect_all_current_protections() {
  local mode="${1:-scan}"
  local base_prefix="${BASE_DIR%/}"
  local tier service service_dir mid_dir mid_dir_real service_dir_real

  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      service_dir="${base_prefix}/${tier}/logs/${service}"
      mid_dir="${service_dir}/mid"
      if [[ -n "${BLOCKED_STRUCT_PATHS["$service_dir"]+x}" || -n "${BLOCKED_STRUCT_PATHS["$mid_dir"]+x}" ]]; then
        continue
      fi
      if [[ -d "$mid_dir" ]]; then
        read_link_path mid_dir_real -f -- "$mid_dir"
        read_link_path service_dir_real -f -- "$service_dir"
        collect_protected_paths_in_mid "$mid_dir" "$mid_dir_real" "$service_dir_real" "$mode"
      fi
    done
  done
}

# ------------------------------------------------------------------------------
# 削除直前に current を再解決し、張り替え先の保護を追加する (既存の保護は外さない)
# ------------------------------------------------------------------------------
refresh_current_protections_before_delete() {
  local prev_exact=${#PROTECTED_EXACT[@]}
  local prev_trees=${#PROTECTED_TREE_SET[@]}
  local prev_all=$PROTECT_ALL

  collect_all_current_protections "recheck"
  build_protection_index

  if (( ${#PROTECTED_EXACT[@]} > prev_exact || ${#PROTECTED_TREE_SET[@]} > prev_trees || PROTECT_ALL > prev_all )); then
    RECHECK_NEW_PROTECTIONS=1
  fi
}

# ------------------------------------------------------------------------------
# find の NUL 区切り出力を読むための準備
# 出力に改行が 1 つも無ければ改行区切りへ変換する (read がバッファ付きで読めるため速い)。
# 名前に改行を含むときだけ NUL 区切りのまま読む。結果は RECORDS_FILE と RECORDS_DELIM。
# 使い方: while IFS= read -r -d "$RECORDS_DELIM" rec; do ...; done < "$RECORDS_FILE"
# ------------------------------------------------------------------------------
prepare_records() {
  local raw="$1"
  local lf_count=0
  if [[ -s "$raw" ]]; then
    lf_count="$(tr -cd '\n' < "$raw" | wc -c)"
  fi
  if (( lf_count == 0 )); then
    tr '\0' '\n' < "$raw" > "${raw}.lf"
    RECORDS_FILE="${raw}.lf"
    RECORDS_DELIM=$'\n'
  else
    RECORDS_FILE="$raw"
    RECORDS_DELIM=''
  fi
}

# ------------------------------------------------------------------------------
# コマンドを背景で実行し、標準出力を OUT へ書く。実行中は一定間隔で件数を表示する。
# 件数は出力中の NUL の数を FIELDS で割った値。戻り値はコマンドの終了コード。
# ------------------------------------------------------------------------------
run_with_record_progress() {
  local out="$1" fields="$2" label="$3"
  shift 3
  local rc=0 start=$SECONDS last=$SECONDS nul=0 offset=0 cur_size=0 delta=0
  local has_tail=0
  if command -v tail >/dev/null 2>&1; then
    has_tail=1
  fi
  "$@" > "$out" &
  BG_PID=$!
  while kill -0 "$BG_PID" 2>/dev/null; do
    sleep 0.2
    if (( SECONDS - last >= PROGRESS_INTERVAL )); then
      if (( has_tail == 1 )); then
        cur_size="$(wc -c < "$out" 2>/dev/null || printf '0')"
        if (( cur_size > offset )); then
          delta="$(tail -c +"$(( offset + 1 ))" "$out" | head -c "$(( cur_size - offset ))" | tr -cd '\0' | wc -c)" || delta=0
          nul=$(( nul + delta ))
          offset=$cur_size
        fi
      else
        nul="$(tr -cd '\0' < "$out" | wc -c)" || nul=0
      fi
      progress "$(printf '%s: %d 件 (経過 %d 秒)' "$label" "$(( nul / fields ))" "$(( SECONDS - start ))")"
      last=$SECONDS
    fi
  done
  wait "$BG_PID" || rc=$?
  BG_PID=""
  return "$rc"
}

# ------------------------------------------------------------------------------
# ディスク容量レポート文字列の取得 (機械解析がロケールに依存しないよう C ロケールで実行)
# ------------------------------------------------------------------------------
capture_disk_usage() {
  local label="$1"
  local df_out=""
  local du_out=""
  local du_rc=0

  df_out="$(LC_ALL=C df -hP -- "$BASE_DIR" 2>&1)" || true
  # -D はコマンドライン引数のシンボリックリンクだけを辿る。
  # 付けないと、ベース自体がリンクのとき使用量はリンク自身の 0 バイトになる。
  du_out="$(LC_ALL=C du -sh -D -- "$BASE_DIR" 2>/dev/null)" || du_rc=$?

  printf '[%s]\n' "$label"
  printf '%s\n' "--- ファイルシステム容量 (df -hP) ---"
  printf '%s\n' "$df_out"
  printf '%s\n' "--- 対象ディレクトリ使用量 (du -sh -D) ---"
  if [[ -n "$du_out" ]]; then
    printf '%s\n' "$du_out"
    if (( du_rc != 0 )); then
      printf '%s\n' "(注意: 一部ディレクトリの参照権限不足等により概算値の可能性があります)"
    fi
  else
    printf '%s\n' "(取得失敗)"
  fi
}

# ------------------------------------------------------------------------------
# 指定個数の文字を繰り返し出力するヘルパー
# ------------------------------------------------------------------------------
repeat_char() {
  local ch="$1"
  local count="$2"
  if (( count <= 0 )); then
    return 0
  fi
  local buf
  printf -v buf '%*s' "$count" ''
  printf '%s' "${buf// /$ch}"
}

# ------------------------------------------------------------------------------
# 端末上の表示幅 (ASCII は 1、それ以外は 2 として数える) を DISPLAY_WIDTH に設定
# bash の printf の %-*s はバイト数で詰めるため、日本語を含むと列がずれる。
# ------------------------------------------------------------------------------
display_width() {
  # LC_ALL=C 下では ${#s} がバイト数になり日本語が 3 倍に誤算されるため UTF-8 で数える
  local LC_ALL=C.UTF-8
  local s="$1"
  local ascii="${s//[![:ascii:]]/}"
  DISPLAY_WIDTH=$(( ${#ascii} + 2 * (${#s} - ${#ascii}) ))
}

# 表示幅 width まで右側に空白を埋めて出力する (左寄せ)
print_padded() {
  local s="$1"
  local width="$2"
  display_width "$s"
  printf '%s' "$s"
  repeat_char ' ' $(( width - DISPLAY_WIDTH ))
}

# 表示幅 width まで左側に空白を埋めて出力する (右寄せ)
print_right_padded() {
  local s="$1"
  local width="$2"
  display_width "$s"
  repeat_char ' ' $(( width - DISPLAY_WIDTH ))
  printf '%s' "$s"
}

# ------------------------------------------------------------------------------
# サービス別集計テキスト生成 (画面・ファイル共通)
# ------------------------------------------------------------------------------
format_service_summary() {
  local i
  local total_files=0 total_nonmid=0 total_mid=0 total_dirs=0
  local status_note=""
  local path_col_w=36
  local w_total=14 w_nonmid=14 w_mid=14 w_dirs=25
  local sep_w

  for (( i = 0; i < ${#SLOT_PATHS[@]}; i++ )); do
    display_width "${SLOT_PATHS[i]}"
    if (( DISPLAY_WIDTH > path_col_w )); then
      path_col_w=$DISPLAY_WIDTH
    fi
  done

  sep_w=$(( path_col_w + 2 + w_total + 2 + w_nonmid + 2 + w_mid + 2 + w_dirs ))

  print_padded "対象ディレクトリ" "$path_col_w"
  printf '  '
  print_right_padded "ファイル合計" "$w_total"
  printf '  '
  print_right_padded "(mid以外)" "$w_nonmid"
  printf '  '
  print_right_padded "(mid配下)" "$w_mid"
  printf '  '
  print_right_padded "空になるディレクトリ(mid)" "$w_dirs"
  printf '\n'

  repeat_char '-' "$sep_w"
  printf '\n'

  for (( i = 0; i < ${#SLOT_PATHS[@]}; i++ )); do
    if (( SLOT_EXISTS[i] == 0 )); then
      case "${SLOT_BLOCK_REASON[i]:-}" in
        xdev) status_note=" [別FSのため未走査]" ;;
        link) status_note=" [リンク異常のため未走査]" ;;
        *)    status_note=" [ディレクトリなし]" ;;
      esac
    else
      status_note=""
    fi

    print_padded "${SLOT_PATHS[i]}" "$path_col_w"
    printf '  %*d 件  %*d 件  %*d 件  %*d 件%s\n' \
      $(( w_total - 3 )) "${SLOT_TOTAL_FILE_COUNTS[i]}" \
      $(( w_nonmid - 3 )) "${SLOT_NONMID_FILE_COUNTS[i]}" \
      $(( w_mid - 3 )) "${SLOT_MID_FILE_COUNTS[i]}" \
      $(( w_dirs - 3 )) "${SLOT_DIR_COUNTS[i]}" \
      "$status_note"

    total_files=$(( total_files + SLOT_TOTAL_FILE_COUNTS[i] ))
    total_nonmid=$(( total_nonmid + SLOT_NONMID_FILE_COUNTS[i] ))
    total_mid=$(( total_mid + SLOT_MID_FILE_COUNTS[i] ))
    total_dirs=$(( total_dirs + SLOT_DIR_COUNTS[i] ))
  done

  repeat_char '-' "$sep_w"
  printf '\n'

  print_padded "合計" "$path_col_w"
  printf '  %*d 件  %*d 件  %*d 件  %*d 件\n' \
    $(( w_total - 3 )) "$total_files" \
    $(( w_nonmid - 3 )) "$total_nonmid" \
    $(( w_mid - 3 )) "$total_mid" \
    $(( w_dirs - 3 )) "$total_dirs"
}

# ------------------------------------------------------------------------------
# TSV フィールドのエスケープ (\ -> \\, TAB/LF/CR -> \t \n \r)
# tsv_escape は標準出力へ、escape_tsv_value は ESCAPED へ (サブシェルを起動しない)
# ------------------------------------------------------------------------------
escape_tsv_value() {
  ESCAPED="${1-}"
  if [[ "$ESCAPED" == *["$TSV_SPECIAL_CHARS"]* ]]; then
    ESCAPED="${ESCAPED//\\/\\\\}"
    ESCAPED="${ESCAPED//$'\t'/\\t}"
    ESCAPED="${ESCAPED//$'\n'/\\n}"
    ESCAPED="${ESCAPED//$'\r'/\\r}"
  fi
}

tsv_escape() {
  escape_tsv_value "${1-}"
  printf '%s' "$ESCAPED"
}

# ------------------------------------------------------------------------------
# 見かけバイト数の概算表示 (1024 刻み、小数1桁)
# 表示する単位で小数第 1 位へ四捨五入する。1024.0 になったら次の単位へ繰り上げる。
# 途中の単位で切り捨てず、元のバイト数から 1 回で丸める (二重丸めをしない)。
# ------------------------------------------------------------------------------
human_bytes() {
  local n="${1:-0}"
  if [[ ! "$n" =~ ^[0-9]+$ ]]; then
    printf '%s' "-"
    return 0
  fi
  n=$(( 10#$n ))
  if (( n < 1024 )); then
    printf '%d B' "$n"
    return 0
  fi
  local -a units=('B' 'KB' 'MB' 'GB' 'TB' 'PB')
  local i=1
  local d=1024
  local q r tenths
  while (( i < 5 && n / d >= 1024 )); do
    d=$(( d * 1024 ))
    i=$(( i + 1 ))
  done
  q=$(( n / d ))
  r=$(( n % d ))
  tenths=$(( q * 10 + (r * 10 + d / 2) / d ))
  if (( tenths >= 10240 && i < 5 )); then
    d=$(( d * 1024 ))
    i=$(( i + 1 ))
    q=$(( n / d ))
    r=$(( n % d ))
    tenths=$(( q * 10 + (r * 10 + d / 2) / d ))
  fi
  printf '%d.%d %s' "$(( tenths / 10 ))" "$(( tenths % 10 ))" "${units[i]}"
}

# ------------------------------------------------------------------------------
# ベースディレクトリ配下の構造・サイズ収集と削除対象スキャンを 1 回の走査で行う
# (シンボリックリンクはベース・構造パス上のリンクのみ辿り、それより深いリンクは辿らない)
# ディレクトリサイズは、配下のファイルとシンボリックリンクの見かけバイト数 (%s) の合計。
# ディレクトリ自身のメタデータサイズは合計に含めない (coreutils の du の版差に依存しない)。
#
# find -xdev -depth (子が親より先) で全深度を走査し、子の合計を親へ積み上げると同時に、
# 8 サービス配下の削除対象ファイル・mid 配下の空ディレクトリを NUL 区切りファイルへ書く。
# 深さ制限は構造一覧の行とサービス別件数だけに効き、サイズと削除判定は常に全深度で行う。
# ------------------------------------------------------------------------------
collect_inventory_and_scan() {
  # 件数に比例する処理なので C ロケールにする (base_len もバイト数で数え、
  # ${fpath:base_len+1} の切り出しと単位をそろえる)
  local LC_ALL=C
  INV_SERVICE_ROWS=()
  INV_SERVICE_ROWS_HUMAN=()
  INV_ENTRY_COUNT=0
  INV_ROWS_FILE="${WORK_DIR}/inventory.sorted"

  SLOT_LABELS=()
  SLOT_PATHS=()
  SLOT_EXISTS=()
  SLOT_BLOCK_REASON=()
  SLOT_NONMID_FILE_COUNTS=()
  SLOT_MID_FILE_COUNTS=()
  SLOT_TOTAL_FILE_COUNTS=()
  SLOT_DIR_COUNTS=()

  DEL_FILES_NUL="${WORK_DIR}/del_files.0"
  DEL_DIRS_NUL="${WORK_DIR}/del_dirs.0"
  : > "$DEL_FILES_NUL"
  : > "$DEL_DIRS_NUL"
  TOTAL_DEL_FILES=0
  TOTAL_DEL_DIRS=0

  local base_prefix="${BASE_DIR%/}"
  local base_len=${#base_prefix}
  local rows="${WORK_DIR}/inventory.rows"
  # 1 件につき 3 つの NUL 区切りフィールド:
  # 「種別 TAB サイズ TAB 深さ TAB デバイス:inode TAB エポック時刻 TAB 更新日時」「パス」「リンク先」
  # パスを別フィールドにすると、属性部は TAB を含まない値だけになるため read の IFS 分割で
  # 一度に読める (長いパスを含む文字列を何度も切り出してコピーしない)。
  local fmt='%y\t%s\t%d\t%D:%i\t%T@\t%TY-%Tm-%Td %TH:%TM:%TS\0%p\0%l\0'

  local -A slot_of=()
  local -a slot_tier=() slot_service=() slot_prefix=() slot_bytes=()
  local -a slot_files=() slot_dirs=() slot_links=() slot_others=()
  local -a slot_service_real=() slot_mid_prefix=() slot_mid_real=() slot_mid_valid=()
  local -a slot_mid_unreadable=() slot_nonmid_unreadable=()
  local tier service svc_dir mid_dir slot_count=0
  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      svc_dir="${base_prefix}/${tier}/logs/${service}"
      mid_dir="${svc_dir}/mid"
      slot_of["${tier}/${service}"]=$slot_count
      slot_tier[slot_count]="$tier"
      slot_service[slot_count]="$service"
      slot_prefix[slot_count]="$svc_dir"
      slot_mid_prefix[slot_count]="$mid_dir"
      slot_bytes[slot_count]=0
      slot_files[slot_count]=0
      slot_dirs[slot_count]=0
      slot_links[slot_count]=0
      slot_others[slot_count]=0
      slot_mid_unreadable[slot_count]=0
      slot_nonmid_unreadable[slot_count]=0

      SLOT_LABELS+=("${tier}/${service}")
      SLOT_PATHS+=("$svc_dir")
      SLOT_NONMID_FILE_COUNTS+=(0)
      SLOT_MID_FILE_COUNTS+=(0)
      SLOT_TOTAL_FILE_COUNTS+=(0)
      SLOT_DIR_COUNTS+=(0)

      if [[ -z "${BLOCKED_STRUCT_PATHS["$svc_dir"]+x}" && -d "$svc_dir" ]]; then
        SLOT_EXISTS+=(1)
        SLOT_BLOCK_REASON+=("")
        read_link_path 'slot_service_real[slot_count]' -f -- "$svc_dir"
        if [[ ! -r "$svc_dir" || ! -x "$svc_dir" ]]; then
          slot_nonmid_unreadable[slot_count]=1
        fi
        if [[ -z "${BLOCKED_STRUCT_PATHS["$mid_dir"]+x}" && -d "$mid_dir" ]]; then
          slot_mid_valid[slot_count]=1
          read_link_path 'slot_mid_real[slot_count]' -f -- "$mid_dir"
          if [[ ! -r "$mid_dir" || ! -x "$mid_dir" ]]; then
            slot_mid_unreadable[slot_count]=1
          fi
        else
          slot_mid_valid[slot_count]=0
          slot_mid_real[slot_count]=""
        fi
      else
        SLOT_EXISTS+=(0)
        SLOT_BLOCK_REASON+=("${BLOCKED_STRUCT_PATHS["$svc_dir"]:-}")
        slot_service_real[slot_count]=""
        slot_mid_valid[slot_count]=0
        slot_mid_real[slot_count]=""
      fi
      slot_count=$(( slot_count + 1 ))
    done
  done

  # 走査対象: 構造パス上のシンボリックリンク (深い順) のあと、最後に BASE_DIR 自身
  local -a walk_roots=() walk_offsets=()
  local wi
  for (( wi = 0; wi < ${#STRUCT_WALK_ROOTS[@]}; wi++ )); do
    walk_roots+=("${STRUCT_WALK_ROOTS[wi]}")
    walk_offsets+=("${STRUCT_WALK_OFFSETS[wi]}")
  done
  walk_roots+=("$BASE_DIR")
  walk_offsets+=(0)

  local work_real=""
  if [[ -n "${WORK_DIR:-}" ]]; then
    work_real="$(readlink -f -- "$WORK_DIR" 2>/dev/null || true)"
  fi

  progress "$(printf 'ディレクトリ構造の取得を開始します (削除対象のスキャンを同時実行 / 深さ: %s)。' "${INVENTORY_MAX_DEPTH:-無制限}")"
  local -a walk_raws=() walk_devs=()
  local total_entries=0 any_find_rc=0 base_find_rc=0
  local walk_root depth_offset raw walk_dev walk_real w_logical w_glob w_raw_glob find_rc entries_in_walk
  local -a find_cmd=()

  for (( wi = 0; wi < ${#walk_roots[@]}; wi++ )); do
    walk_root="${walk_roots[wi]}"
    depth_offset="${walk_offsets[wi]}"
    raw="${WORK_DIR}/inventory.${wi}.0"
    walk_raws+=("$raw")
    walk_dev="$(find -H "$walk_root" -maxdepth 0 -printf '%D' 2>/dev/null || true)"
    walk_devs+=("$walk_dev")

    find_cmd=(find -H "$walk_root" -xdev)
    if (( depth_offset > 0 )); then
      find_cmd+=(-mindepth 1)
    fi
    find_cmd+=(-depth)

    # 作業ディレクトリがベース配下にある場合は構造一覧・削除対象から除外する (-depth では -prune が無効なため ! -path を使う)
    if [[ -n "$work_real" ]]; then
      read_link_path walk_real -f -- "$walk_root" 2>/dev/null || walk_real=""
      if [[ -n "$walk_real" ]] && path_is_within "$work_real" "$walk_real"; then
        w_logical="${walk_root%/}${work_real#"${walk_real%/}"}"
        w_glob="$(escape_find_pattern "$w_logical")"
        find_cmd+=(! -path "$w_glob" ! -path "${w_glob}/*")
        if [[ "$WORK_DIR" != "$w_logical" ]] && path_is_within "$WORK_DIR" "$walk_root"; then
          w_raw_glob="$(escape_find_pattern "$WORK_DIR")"
          find_cmd+=(! -path "$w_raw_glob" ! -path "${w_raw_glob}/*")
        fi
      fi
    fi

    find_cmd+=(-printf "$fmt")
    find_rc=0
    run_with_record_progress "$raw" 3 'ディレクトリ構造を取得中' \
      env LC_ALL="$ORIGINAL_LC_ALL" LC_NUMERIC=C "${find_cmd[@]}" || find_rc=$?
    if (( find_rc != 0 )); then
      any_find_rc=$find_rc
      if (( depth_offset == 0 )); then
        base_find_rc=$find_rc
      fi
    fi
    entries_in_walk=0
    if [[ -s "$raw" ]]; then
      entries_in_walk=$(( $(tr -cd '\0' < "$raw" | wc -c) / 3 ))
    fi
    total_entries=$(( total_entries + entries_in_walk ))
  done

  progress "$(printf 'ディレクトリ構造の取得が完了しました: %d 件。ファイルとシンボリックリンクのサイズを集計します。' "$total_entries")"

  local -A agg=()
  local -A dir_kept_count=()
  local -A dir_del_count=()
  local -A parent_prot_cache=()
  local ltarget ftype fsize fdepth file_id ftepoch fmtime fpath parent
  local kind aggregate contrib etier eservice epath elink rel top rest_rel svc_name slot
  local mtime_sec p_real p_parent_real parent_prot kept_cnt del_cnt is_xdev
  local in_mid=0
  # find -depth は同一ディレクトリ内の兄弟を連続して出力するため、直前親をキャッシュして
  # 連想配列への参照・パス分割・保護ツリー探索の反復を大幅に削減する
  local last_parent="" last_parent_agg=0 last_parent_del=0 last_parent_kept=0
  local last_parent_slot="" last_parent_etier="-" last_parent_eservice="-"
  local last_parent_in_mid=0 last_parent_prot=0 last_parent_prot_known=0
  local count=0 emitted=0 start_seconds=$SECONDS last_progress=$SECONDS
  local max_depth="$INVENTORY_MAX_DEPTH"
  local walk_file walk_delim
  local has_followed_links=0
  if (( ${#FOLLOWED_STRUCT_LINKS[@]} > 0 )); then
    has_followed_links=1
  fi
  local has_exact_prot=${#PROTECTED_EXACT[@]}
  local has_tree_prot=${#PROTECTED_TREE_SET[@]}
  local -a del_file_buf=() del_dir_buf=()
  local fd_del_files fd_del_dirs

  exec {fd_del_files}>"$DEL_FILES_NUL"
  exec {fd_del_dirs}>"$DEL_DIRS_NUL"

  for (( wi = 0; wi < ${#walk_roots[@]}; wi++ )); do
    raw="${walk_raws[wi]}"
    depth_offset="${walk_offsets[wi]}"
    walk_dev="${walk_devs[wi]}"
    prepare_records "$raw"
    walk_file="$RECORDS_FILE"
    walk_delim="$RECORDS_DELIM"
    last_parent=""
    last_parent_agg=0
    last_parent_del=0
    last_parent_kept=0
    last_parent_slot=""
    last_parent_etier="-"
    last_parent_eservice="-"
    last_parent_in_mid=0
    last_parent_prot=0
    last_parent_prot_known=0

    # 属性部の各値は空にならず TAB も含まない。パスとリンク先は TAB や改行を含んでもよいので
    # IFS を空にして別に読む。
    while IFS=$'\t' read -r -d "$walk_delim" ftype fsize fdepth file_id ftepoch fmtime &&
      IFS= read -r -d "$walk_delim" fpath &&
      IFS= read -r -d "$walk_delim" ltarget; do
      count=$(( count + 1 ))
      if (( (count & 4095) == 0 && SECONDS - last_progress >= PROGRESS_INTERVAL )); then
        progress "$(printf 'ファイルとシンボリックリンクのサイズを集計中: %d / %d 件 (経過 %d 秒)' "$count" "$total_entries" "$(( SECONDS - start_seconds ))")"
        last_progress=$SECONDS
      fi

      fmtime="${fmtime%%.*}"

      if [[ -z "$fpath" || -z "$fsize" || "$fsize" == *[!0-9]* || -z "$fdepth" || "$fdepth" == *[!0-9]* ]]; then
        warn "サイズ値が不正なためインベントリからスキップしました: ${fpath:-"(空)"}"
        continue
      fi

      fdepth=$(( fdepth + depth_offset ))
      mtime_sec="${ftepoch%%[.,]*}"

      if (( fdepth > 0 )); then
        parent="${fpath%/*}"
        [[ -n "$parent" ]] || parent="/"
      else
        parent=""
      fi

      # 親ディレクトリが変わったときだけキャッシュを書き戻し、新しい親の所属を 1 回だけ計算する
      if [[ "$parent" != "$last_parent" ]]; then
        if [[ -n "$last_parent" ]]; then
          if (( last_parent_agg > 0 )); then
            agg["$last_parent"]=$(( ${agg["$last_parent"]:-0} + last_parent_agg ))
          fi
          if (( last_parent_del > 0 )); then
            dir_del_count["$last_parent"]=$(( ${dir_del_count["$last_parent"]:-0} + last_parent_del ))
          fi
          if (( last_parent_kept > 0 )); then
            dir_kept_count["$last_parent"]=$(( ${dir_kept_count["$last_parent"]:-0} + last_parent_kept ))
          fi
        fi
        last_parent="$parent"
        last_parent_agg=0
        last_parent_del=0
        last_parent_kept=0
        last_parent_slot=""
        last_parent_etier="-"
        last_parent_eservice="-"
        last_parent_in_mid=0
        last_parent_prot=0
        last_parent_prot_known=0

        if (( fdepth >= 4 )); then
          rel="${parent:base_len+1}"
          top="${rel%%/*}"
          rest_rel="${rel#*/}"
          if [[ "$rest_rel" == logs/* ]]; then
            svc_name="${rest_rel#logs/}"
            svc_name="${svc_name%%/*}"
            last_parent_slot="${slot_of["${top}/${svc_name}"]-}"
            if [[ -n "$last_parent_slot" ]]; then
              last_parent_etier="$top"
              last_parent_eservice="$svc_name"
              if (( SLOT_EXISTS[last_parent_slot] == 1 && slot_mid_valid[last_parent_slot] == 1 )); then
                if [[ "$parent" == "${slot_mid_prefix[last_parent_slot]}" || "$parent" == "${slot_mid_prefix[last_parent_slot]}/"* ]]; then
                  last_parent_in_mid=1
                fi
              fi
            fi
          fi
        fi
      fi

      # 別ファイルシステムのマウント境界を検出 (-xdev により配下へは降りない)
      is_xdev=0
      if [[ -n "$walk_dev" && "${file_id%:*}" != "$walk_dev" ]]; then
        if (( has_followed_links == 0 )) || [[ -z "${FOLLOWED_STRUCT_LINKS["$fpath"]+x}" ]]; then
          is_xdev=1
          if [[ -z "${BLOCKED_STRUCT_PATHS["$fpath"]+x}" ]]; then
            XDEV_SKIPPED_COUNT=$(( XDEV_SKIPPED_COUNT + 1 ))
            if [[ -z "$XDEV_FIRST_PATH" ]]; then
              XDEV_FIRST_PATH="$fpath"
            fi
          fi
        fi
      fi

      # contrib は親ディレクトリのサイズへ足す値。ファイルとリンクは自身のサイズ、
      # ディレクトリ (および辿った構造パス上のリンク) は配下の合計。FIFO などその他は足さない。
      if (( has_followed_links == 1 )) && [[ "$ftype" == "l" && -n "${FOLLOWED_STRUCT_LINKS["$fpath"]+x}" ]]; then
        kind='D'
        aggregate="${agg["$fpath"]:-0}"
        contrib="$aggregate"
      else
        case "$ftype" in
          d) kind='D'; aggregate="${agg["$fpath"]:-0}"; contrib="$aggregate" ;;
          f) kind='F'; aggregate="$fsize"; contrib="$fsize" ;;
          l) kind='L'; aggregate="$fsize"; contrib="$fsize" ;;
          *) kind='O'; aggregate="$fsize"; contrib=0 ;;
        esac
      fi
      if (( fdepth > 0 )); then
        last_parent_agg=$(( last_parent_agg + contrib ))
      fi

      # 所属する ECS サービス (<base>/<tier>/logs/<service>/...) を決定する
      if (( fdepth >= 4 )); then
        slot="$last_parent_slot"
        etier="$last_parent_etier"
        eservice="$last_parent_eservice"
        in_mid=$last_parent_in_mid
      elif (( fdepth == 3 )); then
        etier='-'
        eservice='-'
        slot=''
        in_mid=0
        rel="${fpath:base_len+1}"
        top="${rel%%/*}"
        rest_rel="${rel#*/}"
        if [[ "$rest_rel" == logs/* ]]; then
          svc_name="${rest_rel#logs/}"
          svc_name="${svc_name%%/*}"
          slot="${slot_of["${top}/${svc_name}"]-}"
          if [[ -n "$slot" ]]; then
            etier="$top"
            eservice="$svc_name"
            if (( SLOT_EXISTS[slot] == 1 )); then
              slot_bytes[slot]=$contrib
            fi
          fi
        fi
      else
        etier='-'
        eservice='-'
        slot=''
        in_mid=0
      fi

      # 削除対象の判定 (全深度で実行。深さ制限は受けない)
      if [[ -n "$slot" ]] && (( fdepth >= 4 && SLOT_EXISTS[slot] == 1 )); then
        if (( in_mid == 1 )); then
          # mid 配下 (ボトムアップ判定)
          if (( is_xdev == 1 )); then
            last_parent_kept=$(( last_parent_kept + 1 ))
          else
            case "$ftype" in
              f|l)
                if (( mtime_sec < TODAY_EPOCH )); then
                  if (( last_parent_prot_known == 0 )); then
                    if (( PROTECT_ALL == 1 )); then
                      last_parent_prot=1
                    elif (( has_tree_prot > 0 )); then
                      p_parent_real="${slot_mid_real[slot]%/}${parent#"${slot_mid_prefix[slot]}"}"
                      if [[ -n "${parent_prot_cache["$p_parent_real"]+x}" ]]; then
                        last_parent_prot="${parent_prot_cache["$p_parent_real"]}"
                      else
                        if is_protected_real_path "$p_parent_real"; then
                          last_parent_prot=1
                        else
                          last_parent_prot=0
                        fi
                        parent_prot_cache["$p_parent_real"]=$last_parent_prot
                      fi
                    else
                      last_parent_prot=0
                    fi
                    last_parent_prot_known=1
                  fi
                  parent_prot=$last_parent_prot
                  if (( parent_prot == 0 && (has_exact_prot > 0 || has_tree_prot > 0) )); then
                    p_real="${slot_mid_real[slot]%/}${fpath#"${slot_mid_prefix[slot]}"}"
                    if (( has_exact_prot > 0 )) && [[ -n "${PROTECTED_EXACT["$p_real"]+x}" ]]; then
                      parent_prot=1
                    elif (( has_tree_prot > 0 )) && [[ -n "${PROTECTED_TREE_SET["$p_real"]+x}" ]]; then
                      parent_prot=1
                    fi
                  fi
                  if (( parent_prot == 0 )); then
                    del_file_buf+=("${file_id}:${ftype}"$'\t'"$fpath")
                    if (( ${#del_file_buf[@]} >= 512 )); then
                      printf '%s\0' "${del_file_buf[@]}" >&"$fd_del_files"
                      del_file_buf=()
                    fi
                    TOTAL_DEL_FILES=$(( TOTAL_DEL_FILES + 1 ))
                    SLOT_MID_FILE_COUNTS[slot]=$(( SLOT_MID_FILE_COUNTS[slot] + 1 ))
                    last_parent_del=$(( last_parent_del + 1 ))
                  else
                    last_parent_kept=$(( last_parent_kept + 1 ))
                  fi
                else
                  last_parent_kept=$(( last_parent_kept + 1 ))
                fi
                ;;
              d)
                p_real="${slot_mid_real[slot]%/}${fpath#"${slot_mid_prefix[slot]}"}"
                kept_cnt="${dir_kept_count["$fpath"]:-0}"
                del_cnt="${dir_del_count["$fpath"]:-0}"
                if [[ ! -r "$fpath" || ! -x "$fpath" ]]; then
                  slot_mid_unreadable[slot]=1
                  last_parent_kept=$(( last_parent_kept + 1 ))
                elif ! is_protected_real_path "$p_real" &&
                  (( kept_cnt == 0 )) &&
                  { (( del_cnt > 0 )) || (( mtime_sec < TODAY_EPOCH )); } &&
                  ! directory_holds_saved_file "$fpath" "$p_real"; then
                  del_dir_buf+=("${file_id}:${ftype}"$'\t'"$fpath")
                  if (( ${#del_dir_buf[@]} >= 512 )); then
                    printf '%s\0' "${del_dir_buf[@]}" >&"$fd_del_dirs"
                    del_dir_buf=()
                  fi
                  TOTAL_DEL_DIRS=$(( TOTAL_DEL_DIRS + 1 ))
                  SLOT_DIR_COUNTS[slot]=$(( SLOT_DIR_COUNTS[slot] + 1 ))
                  last_parent_del=$(( last_parent_del + 1 ))
                else
                  last_parent_kept=$(( last_parent_kept + 1 ))
                fi
                ;;
              *)
                # FIFO / ソケット / デバイスファイル等は削除対象とせず残存扱いとする
                last_parent_kept=$(( last_parent_kept + 1 ))
                ;;
            esac
          fi
        elif (( fdepth == 4 )) && [[ "$fpath" == "${slot_mid_prefix[slot]}" ]] &&
          { (( slot_mid_valid[slot] == 1 )) || [[ -n "${BLOCKED_STRUCT_PATHS["$fpath"]+x}" ]]; }; then
          # mid ディレクトリ自身 (および異常/別FSでブロックされた mid リンク) は削除対象にしない
          :
        elif (( is_xdev == 0 )); then
          # mid 配下を除くサービス配下 (ファイルとリンクのみ削除、ディレクトリは残す)
          case "$ftype" in
            f|l)
              if (( mtime_sec < TODAY_EPOCH )); then
                if (( last_parent_prot_known == 0 )); then
                  if (( PROTECT_ALL == 1 )); then
                    last_parent_prot=1
                  elif (( has_tree_prot > 0 )); then
                    p_parent_real="${slot_service_real[slot]%/}${parent#"${slot_prefix[slot]}"}"
                    if [[ -n "${parent_prot_cache["$p_parent_real"]+x}" ]]; then
                      last_parent_prot="${parent_prot_cache["$p_parent_real"]}"
                    else
                      if is_protected_real_path "$p_parent_real"; then
                        last_parent_prot=1
                      else
                        last_parent_prot=0
                      fi
                      parent_prot_cache["$p_parent_real"]=$last_parent_prot
                    fi
                  else
                    last_parent_prot=0
                  fi
                  last_parent_prot_known=1
                fi
                parent_prot=$last_parent_prot
                if (( parent_prot == 0 && (has_exact_prot > 0 || has_tree_prot > 0) )); then
                  p_real="${slot_service_real[slot]%/}${fpath#"${slot_prefix[slot]}"}"
                  if (( has_exact_prot > 0 )) && [[ -n "${PROTECTED_EXACT["$p_real"]+x}" ]]; then
                    parent_prot=1
                  elif (( has_tree_prot > 0 )) && [[ -n "${PROTECTED_TREE_SET["$p_real"]+x}" ]]; then
                    parent_prot=1
                  fi
                fi
                if (( parent_prot == 0 )); then
                  del_file_buf+=("${file_id}:${ftype}"$'\t'"$fpath")
                  if (( ${#del_file_buf[@]} >= 512 )); then
                    printf '%s\0' "${del_file_buf[@]}" >&"$fd_del_files"
                    del_file_buf=()
                  fi
                  TOTAL_DEL_FILES=$(( TOTAL_DEL_FILES + 1 ))
                  SLOT_NONMID_FILE_COUNTS[slot]=$(( SLOT_NONMID_FILE_COUNTS[slot] + 1 ))
                fi
              fi
              ;;
            d)
              if [[ ! -r "$fpath" || ! -x "$fpath" ]]; then
                slot_nonmid_unreadable[slot]=1
              fi
              ;;
          esac
        fi
      fi

      # 深さ制限は構造一覧の行とサービス別の件数にだけ効く
      if [[ -n "$max_depth" ]] && (( fdepth > max_depth )); then
        continue
      fi

      epath="$fpath"
      if [[ "$epath" == *["$TSV_SPECIAL_CHARS"]* ]]; then
        epath="${epath//\\/\\\\}"
        epath="${epath//$'\t'/\\t}"
        epath="${epath//$'\n'/\\n}"
        epath="${epath//$'\r'/\\r}"
      fi
      elink="$ltarget"
      if [[ -n "$elink" && "$elink" == *["$TSV_SPECIAL_CHARS"]* ]]; then
        elink="${elink//\\/\\\\}"
        elink="${elink//$'\t'/\\t}"
        elink="${elink//$'\n'/\\n}"
        elink="${elink//$'\r'/\\r}"
      fi
      printf 'E\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\n' \
        "$etier" "$eservice" "$kind" "$epath" "$elink" "$fsize" "$aggregate" "$fmtime" "$fdepth"
      emitted=$(( emitted + 1 ))

      if [[ -n "$slot" ]] && (( SLOT_EXISTS[slot] == 1 )); then
        case "$kind" in
          F) slot_files[slot]=$(( slot_files[slot] + 1 )) ;;
          D) slot_dirs[slot]=$(( slot_dirs[slot] + 1 )) ;;
          L) slot_links[slot]=$(( slot_links[slot] + 1 )) ;;
          *) slot_others[slot]=$(( slot_others[slot] + 1 )) ;;
        esac
      fi
    done < "$walk_file"

    # 走査の最後に残った直前親キャッシュを反映する (構造リンク走査から親走査への引き継ぎに必須)
    if [[ -n "$last_parent" ]]; then
      if (( last_parent_agg > 0 )); then
        agg["$last_parent"]=$(( ${agg["$last_parent"]:-0} + last_parent_agg ))
      fi
      if (( last_parent_del > 0 )); then
        dir_del_count["$last_parent"]=$(( ${dir_del_count["$last_parent"]:-0} + last_parent_del ))
      fi
      if (( last_parent_kept > 0 )); then
        dir_kept_count["$last_parent"]=$(( ${dir_kept_count["$last_parent"]:-0} + last_parent_kept ))
      fi
    fi
    # 処理済みの中間ダンプを即座に解放し、/tmp ピーク使用量を抑える
    rm -f -- "$raw" "${raw}.lf" 2>/dev/null || true
  done > "$rows"

  if (( ${#del_file_buf[@]} > 0 )); then
    printf '%s\0' "${del_file_buf[@]}" >&"$fd_del_files"
    del_file_buf=()
  fi
  if (( ${#del_dir_buf[@]} > 0 )); then
    printf '%s\0' "${del_dir_buf[@]}" >&"$fd_del_dirs"
    del_dir_buf=()
  fi
  exec {fd_del_files}>&-
  exec {fd_del_dirs}>&-
  INV_ENTRY_COUNT=$emitted

  # 走査エラーの警告を出力
  local i slot_warned=0
  if (( any_find_rc != 0 )); then
    for (( i = 0; i < slot_count; i++ )); do
      if (( slot_mid_unreadable[i] == 1 )); then
        warn "mid 配下のログ検索中にエラーが発生しました (exit=${any_find_rc}): ${slot_mid_prefix[i]}"
        slot_warned=1
      fi
      if (( slot_nonmid_unreadable[i] == 1 )); then
        warn "ログ検索中にエラーが発生しました (exit=${any_find_rc}): ${slot_prefix[i]}"
        slot_warned=1
      fi
    done
    if (( base_find_rc != 0 && slot_warned == 0 )); then
      warn "ディレクトリ構造の取得中にエラーが発生しました (exit=${base_find_rc}): ${BASE_DIR}"
    elif (( slot_warned == 0 )); then
      warn "ディレクトリ構造の取得中にエラーが発生しました (exit=${any_find_rc}): ${BASE_DIR}"
    fi
  fi
  if (( XDEV_SKIPPED_COUNT > 0 )); then
    warn "別ファイルシステムのマウント境界が ${XDEV_SKIPPED_COUNT} 箇所あったため、その配下は走査していません (例: ${XDEV_FIRST_PATH})"
  fi

  # サービス別の集計と行
  local exists_flag bytes status_text row human prefix_escaped
  for (( i = 0; i < slot_count; i++ )); do
    SLOT_TOTAL_FILE_COUNTS[i]=$(( SLOT_NONMID_FILE_COUNTS[i] + SLOT_MID_FILE_COUNTS[i] ))
    if (( SLOT_EXISTS[i] == 1 )); then
      exists_flag=1
      bytes="${slot_bytes[i]}"
      status_text='存在'
    else
      exists_flag=0
      bytes=0
      case "${SLOT_BLOCK_REASON[i]:-}" in
        xdev) status_text='別FS(未走査)' ;;
        link) status_text='リンク異常(未走査)' ;;
        *)    status_text='なし' ;;
      esac
    fi
    escape_tsv_value "${slot_prefix[i]}"
    prefix_escaped="$ESCAPED"
    printf -v row 'S\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s' \
      "${slot_tier[i]}" "${slot_service[i]}" "$prefix_escaped" "$exists_flag" "$bytes" \
      "${slot_files[i]}" "${slot_dirs[i]}" "${slot_links[i]}" "${slot_others[i]}"
    INV_SERVICE_ROWS+=("$row")
    # 人が読めるサービス別サイズ (TSV マーカーの外)
    printf -v human '%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s' \
      "${slot_tier[i]}/${slot_service[i]}" "$status_text" "$bytes" "$(human_bytes "$bytes")" \
      "${slot_files[i]}" "${slot_dirs[i]}" "${slot_links[i]}" "${slot_others[i]}" "$prefix_escaped"
    INV_SERVICE_ROWS_HUMAN+=("$human")
  done

  progress "$(printf 'ディレクトリ構造を並べ替えています: %d 件' "$emitted")"
  # 5 列目 (エスケープ済みパス) の / を \x01 にしたキーを先頭に付けて並べ、キーを外す。
  # エスケープ済みなので行の中に改行や TAB 以外の区切りは無く、行の対応はずれない。
  if ! { LC_ALL=C cut -f5 -- "$rows" | LC_ALL=C tr '/' '\001' | LC_ALL=C paste -- - "$rows" |
    LC_ALL=C sort -t $'\t' -k1,1 | LC_ALL=C cut -f2- > "$INV_ROWS_FILE"; }; then
    warn "ディレクトリ構造の並べ替えに失敗しました。取得順のまま出力します"
    cp -- "$rows" "$INV_ROWS_FILE" || : > "$INV_ROWS_FILE"
  fi
  rm -f -- "$rows" 2>/dev/null || true
  progress 'ディレクトリ構造の並べ替えが完了しました。'
}

# ------------------------------------------------------------------------------
# NUL 区切りパス一覧をソートして 1 パス 1 行 (TSV 規則でエスケープ) で書き出す
# 特殊文字 (\ TAB LF CR) を含まない通常時は高速に tr で変換する
# ------------------------------------------------------------------------------
write_sorted_escaped_path_list() {
  local LC_ALL=C
  local nul_file="$1"
  local total="$2"
  if (( total == 0 )) || [[ ! -s "$nul_file" ]]; then
    printf '%s\n' "(なし)"
    return 0
  fi
  # 各レコードに識別情報と TAB が 1 個ある。TAB 以降をパスとしてソートする。
  local special_cnt
  special_cnt="$(tr -cd '\\\t\n\r' < "$nul_file" | wc -c)"
  if (( special_cnt == total )); then
    cut -z -f2- -- "$nul_file" | sort -z | tr '\0' '\n'
  else
    local p sorted="${WORK_DIR}/paths.sorted"
    cut -z -f2- -- "$nul_file" | sort -z > "$sorted"
    prepare_records "$sorted"
    while IFS= read -r -d "$RECORDS_DELIM" p; do
      escape_tsv_value "$p"
      printf '%s\n' "$ESCAPED"
    done < "$RECORDS_FILE"
  fi
}

# ------------------------------------------------------------------------------
# 一時ファイルへ書き出したあと、出力先へ原子的に置き換える
# mktemp は 0600 で作るため、umask に合わせた通常権限を付与してから mv -f する
# ------------------------------------------------------------------------------
apply_umask_file_mode() {
  local target="$1"
  local um mode
  um="$(umask)"
  printf -v mode '%04o' $(( 0666 & ~8#${um} ))
  chmod "$mode" -- "$target" 2>/dev/null || true
}

replace_report_file_atomic() {
  local tmp_file="$1"
  apply_umask_file_mode "$tmp_file"
  if ! mv -fT -- "$tmp_file" "$OUTPUT_FILE"; then
    return 1
  fi
  REPORT_TMP_FILE=""
  return 0
}

# 既存の完成レポートを一時ファイルへコピーして標準入力の追記ブロックを足し、原子的に置き換える
append_report_block_atomic() {
  local block_file
  if [[ -n "${WORK_DIR:-}" && -d "$WORK_DIR" ]]; then
    block_file="${WORK_DIR}/append_block.tmp"
  else
    block_file="${OUTPUT_DIR%/}/.cleanup_block.$$"
  fi
  if ! cat > "$block_file"; then
    rm -f -- "$block_file" 2>/dev/null || true
    return 1
  fi
  local tmp=""
  if ! tmp="$(mktemp "${OUTPUT_DIR%/}/.cleanup_report.tmp.XXXXXXXXXX")"; then
    rm -f -- "$block_file" 2>/dev/null || true
    return 1
  fi
  REPORT_TMP_FILE="$tmp"
  if ! cat -- "$OUTPUT_FILE" "$block_file" > "$tmp"; then
    rm -f -- "$tmp" "$block_file" 2>/dev/null || true
    REPORT_TMP_FILE=""
    return 1
  fi
  rm -f -- "$block_file" 2>/dev/null || true
  if ! replace_report_file_atomic "$tmp"; then
    rm -f -- "$tmp" 2>/dev/null || true
    REPORT_TMP_FILE=""
    return 1
  fi
  return 0
}

# ------------------------------------------------------------------------------
# 削除対象一覧ファイル出力 (一時ファイルへ書いてから原子的に置き換え)
# ------------------------------------------------------------------------------
write_initial_report_file() {
  local disk_before="$1"
  local tmp=""
  if ! tmp="$(mktemp "${OUTPUT_DIR%/}/.cleanup_report.tmp.XXXXXXXXXX")"; then
    err "レポート用の一時ファイルを作成できません: ${OUTPUT_DIR}"
    exit 1
  fi
  REPORT_TMP_FILE="$tmp"

  {
    printf '%s\n' "$SEPARATOR_LINE"
    printf '%s\n' "ログ削除対象一覧・ディスク容量レポート"
    printf '%s\n' "$SEPARATOR_LINE"
    printf '実行日時                : %s\n' "$EXEC_TIMESTAMP"
    if (( REPORT_ONLY == 1 )); then
      printf '実行モード              : レポート出力のみ (削除しない)\n'
    else
      printf '実行モード              : 確認後に削除\n'
    fi
    printf '対象ベースディレクトリ  : %s\n' "$BASE_DIR"
    if [[ "$BASE_DIR" != "$BASE_DIR_REAL" ]]; then
      printf 'ベースの実パス          : %s\n' "$BASE_DIR_REAL"
    fi
    printf '削除基準                : %s 00:00:00 より前に更新されたファイル\n' "$TODAY_STR"
    printf '除外ルール              : current シンボリックリンク自体は削除対象外\n'
    printf '                          current シンボリックリンクの指すディレクトリおよびその配下すべてを削除対象外\n'
    printf '対象範囲                : ベース配下の front/logs および back/logs の各 4 サービス (計 8 ディレクトリ) のみ\n'
    printf '                          mid 以外は古いファイル・シンボリックリンクのみ削除し、ディレクトリは残します\n'
    printf '                          mid 配下のみ、削除により空になるディレクトリおよび既存の古い空ディレクトリを削除します (mid 自身は残します)\n'
    printf '                          FIFO・ソケット・デバイスファイルは残します。存在しないサービス行は [ディレクトリなし] (エラーではありません)\n'
    printf '削除対象ファイル総数    : %d 件\n' "$TOTAL_DEL_FILES"
    printf '削除対象ディレクトリ総数: %d 件\n' "$TOTAL_DEL_DIRS"
    printf 'スキャン警告件数        : %d\n' "$SCAN_WARNINGS"
    printf '\n'

    if (( ${#WARN_MESSAGES[@]} > 0 )); then
      printf '%s\n' "[スキャン警告詳細]"
      local wmsg
      for wmsg in "${WARN_MESSAGES[@]}"; do
        escape_tsv_value "$wmsg"
        printf '  %s\n' "$ESCAPED"
      done
      printf '\n'
    fi

    printf '%s\n' "[検出された current シンボリックリンク (除外対象)]"
    if (( ${#CURRENT_LINK_RECORDS[@]} > 0 )); then
      local rec
      for rec in "${CURRENT_LINK_RECORDS[@]}"; do
        escape_tsv_value "$rec"
        printf '  %s\n' "$ESCAPED"
      done
    else
      printf '%s\n' "  (検出されませんでした)"
    fi
    printf '\n'

    if (( ${#INTERMEDIATE_LINK_RECORDS[@]} > 0 )); then
      printf '%s\n' "[多段リンクの途中]"
      local irec
      for irec in "${INTERMEDIATE_LINK_RECORDS[@]}"; do
        escape_tsv_value "$irec"
        printf '  %s\n' "$ESCAPED"
      done
      printf '\n'
    fi

    if (( ${#PROTECTION_NOTES[@]} > 0 )); then
      printf '%s\n' "[保護範囲の注意]"
      local pnote
      for pnote in "${PROTECTION_NOTES[@]}"; do
        escape_tsv_value "$pnote"
        printf '  %s\n' "$ESCAPED"
      done
      printf '%s\n' "  ※ これはスキャンエラーではありません。current が mid の外を守っている記録です。"
      printf '\n'
    fi

    printf '%s\n' "[サービス別 削除対象件数]"
    format_service_summary
    printf '\n'

    printf '%s\n' "$disk_before"
    printf '\n'

    printf '[削除対象ファイル一覧 (フルパス) : %d 件]\n' "$TOTAL_DEL_FILES"
    write_sorted_escaped_path_list "$DEL_FILES_NUL" "$TOTAL_DEL_FILES"
    printf '\n'

    printf '[削除対象ディレクトリ一覧 (フルパス) : %d 件]\n' "$TOTAL_DEL_DIRS"
    write_sorted_escaped_path_list "$DEL_DIRS_NUL" "$TOTAL_DEL_DIRS"
    printf '\n'

    printf '%s\n' "$SEPARATOR_LINE"
    printf '%s\n' "[ディレクトリ構造・ファイルサイズ・ディレクトリサイズ]"
    printf '%s\n' "$SEPARATOR_LINE"
    printf '%s\n' "取得時点            : 削除実行前"
    printf '%s\n' "サイズの定義        : ファイルとシンボリックリンクの見かけバイト数 (起点のファイルシステムのみ走査。構造パス以外のシンボリックリンク先は辿らない。ディレクトリ自身のメタデータサイズは合計に含めない)"
    printf '%s\n' "並び順              : パスの階層順 (親ディレクトリの直後にその配下が続く)"
    if [[ -n "$INVENTORY_MAX_DEPTH" ]]; then
      printf '構造一覧の最大深さ  : %s (ベースディレクトリ自身は 0)\n' "$INVENTORY_MAX_DEPTH"
      printf '%s\n' "注意                : 構造一覧の行とECSサービス別の件数は指定深さまでの部分集計です。ディレクトリサイズは、深さに関係なく配下のファイルとシンボリックリンクの見かけサイズの合計です。削除対象の検索は深さ制限なしです。"
    else
      printf '%s\n' "構造一覧の最大深さ  : 無制限"
      printf '%s\n' "ディレクトリサイズ  : 配下のファイルとシンボリックリンクの見かけサイズの合計 (ディレクトリ自身のメタデータサイズは含めない)"
    fi
    printf '\n'
    printf '%s\n' "[ECSサービス別 ディレクトリサイズ]"
    printf 'サービス\t状態\tサイズ(バイト)\t表示サイズ\tファイル数\tディレクトリ数\tリンク数\tその他\tパス\n'
    if (( ${#INV_SERVICE_ROWS_HUMAN[@]} > 0 )); then
      printf '%s\n' "${INV_SERVICE_ROWS_HUMAN[@]}"
    else
      printf '%s\n' "(取得できませんでした)"
    fi
    printf '\n'
    printf '%s\n' "INVENTORY_TSV_BEGIN"
    printf 'H\tversion\t1\n'
    printf 'H\tbase_dir\t%s\n' "$(tsv_escape "$BASE_DIR")"
    printf 'H\tbase_dir_real\t%s\n' "$(tsv_escape "$BASE_DIR_REAL")"
    printf 'H\tsize_basis\tapparent_bytes_symlink_not_followed\n'
    printf 'H\tsnapshot\tbefore_delete\n'
    printf 'H\tmax_depth\t%s\n' "${INVENTORY_MAX_DEPTH:-unlimited}"
    printf 'H\tentry_count\t%s\n' "$INV_ENTRY_COUNT"
    if (( ${#INV_SERVICE_ROWS[@]} > 0 )); then
      printf '%s\n' "${INV_SERVICE_ROWS[@]}"
    fi
    if [[ -n "$INV_ROWS_FILE" && -f "$INV_ROWS_FILE" ]]; then
      cat -- "$INV_ROWS_FILE"
    fi
    printf '%s\n' "INVENTORY_TSV_END"
    # 結果が確定している場合は巨大なレポート全体のコピーと再置換を省く。
    if (( REPORT_ONLY == 1 )); then
      print_result_status "レポート出力のみ (削除未実行)"
      RESULT_WRITTEN=1
    elif (( TOTAL_DEL_FILES == 0 && TOTAL_DEL_DIRS == 0 )); then
      print_result_status "削除対象なしのため削除処理スキップ"
      RESULT_WRITTEN=1
    fi
  } > "$tmp"

  if ! replace_report_file_atomic "$tmp"; then
    rm -f -- "$tmp" 2>/dev/null || true
    REPORT_TMP_FILE=""
    err "レポートファイルの書き出しに失敗しました: ${OUTPUT_FILE}"
    exit 1
  fi
  REPORT_WRITTEN=1
}

# ------------------------------------------------------------------------------
# 画面表示 (削除前サマリ + current 除外表示 + ディスク容量 + ファイル出力通知)
# ------------------------------------------------------------------------------
display_summary_before_prompt() {
  local disk_before="$1"

  printf '\n'
  printf '%s\n' "$SEPARATOR_LINE"
  printf '%s\n' "ログ削除対象 確認結果"
  printf '%s\n' "$SEPARATOR_LINE"
  printf '実行日時                : %s\n' "$EXEC_TIMESTAMP"
  printf '対象ベースディレクトリ  : %s\n' "$BASE_DIR"
  if [[ "$BASE_DIR" != "$BASE_DIR_REAL" ]]; then
    printf 'ベースの実パス          : %s\n' "$BASE_DIR_REAL"
  fi
  printf '削除基準                : %s 00:00:00 より前に更新されたファイル (本日更新分は保持)\n' "$TODAY_STR"
  printf '\n'

  printf '%s\n' "[サービスごとの削除対象件数]"
  format_service_summary
  printf '\n'

  printf '%s\n' "[current シンボリックリンクの除外について]"
  printf '%s\n' "  ※ current シンボリックリンクは削除対象としません。"
  printf '%s\n' "  ※ current シンボリックリンクの指すディレクトリとそのディレクトリ配下のファイル群はすべて削除対象としません。"
  if (( ${#CURRENT_LINK_RECORDS[@]} > 0 )); then
    printf '%s\n' "  検出された保護対象 current シンボリックリンク:"
    local rec
    for rec in "${CURRENT_LINK_RECORDS[@]}"; do
      printf '    - %s\n' "$rec"
    done
  else
    printf '%s\n' "  (対象配下に current シンボリックリンクは検出されませんでした)"
  fi
  printf '\n'

  if (( ${#INTERMEDIATE_LINK_RECORDS[@]} > 0 )); then
    printf '%s\n' "[多段リンクの途中]"
    local irec
    for irec in "${INTERMEDIATE_LINK_RECORDS[@]}"; do
      printf '  %s\n' "$irec"
    done
    printf '\n'
  fi

  if (( ${#PROTECTION_NOTES[@]} > 0 )); then
    printf '%s\n' "[保護範囲の注意]"
    local pnote
    for pnote in "${PROTECTION_NOTES[@]}"; do
      printf '  %s\n' "$pnote"
    done
    printf '%s\n' "  ※ これはスキャンエラーではありません。current が mid の外を守っている記録です。"
    printf '\n'
  fi

  printf '%s\n' "$disk_before"
  printf '\n'

  if (( SCAN_WARNINGS > 0 )); then
    # 本文はすでにレポートへ書いた。ここは画面向けの要約なので WARN_MESSAGES には足さない。
    printf '[WARN] スキャン中に %d 件の警告が発生しました。詳細はレポートの [スキャン警告詳細] にあります。\n' \
      "$SCAN_WARNINGS" >&2
    printf '\n'
  fi

  printf '%s\n' "--------------------------------------------------------------------------------"
  printf '指定されたディレクトリに削除対象一覧ファイルを出力しました:\n'
  printf '  %s\n' "$OUTPUT_FILE"
  printf '%s\n' "  (ディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を含みます)"
  printf '%s\n' "--------------------------------------------------------------------------------"
}

# ------------------------------------------------------------------------------
# 削除の失敗・スキップを記録する (画面にも 1 行ずつ出す)
# レポートには「種別 (F/D) TAB 状態 TAB パス TAB 理由」の形で書く。
# ------------------------------------------------------------------------------
record_delete_issue() {
  local kind="$1" status="$2" path="$3" reason="$4"
  local label='ファイル'
  if [[ "$kind" == 'D' ]]; then
    label='ディレクトリ'
  fi
  if [[ "$status" == '失敗' ]]; then
    err "${label}の削除に失敗しました: ${path} (${reason})"
  else
    note_skip "${label}をスキップしました: ${path} (${reason})"
  fi
  local row
  escape_tsv_value "$path"
  printf -v row '%s\t%s\t%s\t%s' "$kind" "$status" "$ESCAPED" "$reason"
  DELETE_ISSUE_ROWS+=("$row")
}

# find の例外出力 (「記号 TAB パス」の NUL 区切り) を連想配列 DELETE_OUTCOME へ読む
read_delete_outcomes() {
  local LC_ALL=C
  local result_file="$1"
  local rec
  DELETE_OUTCOME=()
  prepare_records "$result_file"
  while IFS= read -r -d "$RECORDS_DELIM" rec; do
    DELETE_OUTCOME["${rec#*$'\t'}"]="${rec%%$'\t'*}"
  done < "$RECORDS_FILE"
}
declare -A DELETE_OUTCOME=()

# 親ディレクトリの物理パスをキャッシュして高速にエントリの物理パスを解決する
declare -A ENTRY_PARENT_REAL_CACHE=()
resolve_entry_real_path_cached() {
  local LC_ALL=C
  local entry_path="$1"
  local parent_dir base_name parent_real
  if [[ "$entry_path" == */* ]]; then
    parent_dir="${entry_path%/*}"
    [[ -n "$parent_dir" ]] || parent_dir="/"
  else
    parent_dir="."
  fi
  base_name="${entry_path##*/}"
  if [[ -n "${ENTRY_PARENT_REAL_CACHE["$parent_dir"]+x}" ]]; then
    parent_real="${ENTRY_PARENT_REAL_CACHE["$parent_dir"]}"
  else
    read_link_path parent_real -m -- "$parent_dir" 2>/dev/null || return 1
    ENTRY_PARENT_REAL_CACHE["$parent_dir"]="$parent_real"
  fi
  RESOLVED_ENTRY_REAL="${parent_real%/}/${base_name}"
}
RESOLVED_ENTRY_REAL=""

# コマンドを別プロセスグループ (可能なら setsid) でバックグラウンド実行し wait で待つ
# SIGTERM 等で即座にトラップへ入り、子プロセスグループごと止められるようにする
run_delete_bg() {
  local chunk_file="$1"
  local result_file="$2"
  shift 2
  local rc=0
  if command -v setsid >/dev/null 2>&1; then
    setsid "$@" < "$chunk_file" > "$result_file" &
    BG_PID=$!
    BG_PGID=$BG_PID
  else
    "$@" < "$chunk_file" > "$result_file" &
    BG_PID=$!
    BG_PGID=""
  fi
  wait "$BG_PID" || rc=$?
  BG_PID=""
  BG_PGID=""
  return "$rc"
}

# find -P でも途中のディレクトリがリンクに替わると別の実体に到達する。
# 1 件ずつ stat を起動せず、スキャン時の識別情報とチャンク単位で照合する。
filter_delete_candidates() {
  local LC_ALL=C kind="$1"
  local -n eligible="$2"
  shift 2
  local input="${WORK_DIR}/check.0" result="${WORK_DIR}/check.result"
  local rec path expected actual reason failure rc=0
  printf '%s\0' "${@#*$'\t'}" > "$input"
  # shellcheck disable=SC2016
  run_delete_bg "$input" "$result" \
    xargs -0 -r sh -c 'exec find "$@" -maxdepth 0 -printf "%D:%i:%y\t%p\0"' sh || rc=$?
  read_delete_outcomes "$result"
  for rec in "$@"; do
    path="${rec#*$'\t'}"
    expected="${rec%%$'\t'*}"
    actual="${DELETE_OUTCOME["$path"]-}"
    reason=""
    failure=""
    if (( CURRENT_RECHECK_FAILED == 1 )); then
      failure='削除直前に current の保護範囲を確認できませんでした'
    elif [[ -z "$actual" && ( -e "$path" || -L "$path" ) ]]; then
      failure="削除前の照合に失敗しました (xargs/find 終了コード ${rc})"
    elif [[ -z "$actual" ]]; then
      reason='既に存在しません'
    elif [[ "$actual" != "$expected" ]]; then
      reason='スキャン後に別のファイルまたはディレクトリに置き換わったため'
    elif (( RECHECK_NEW_PROTECTIONS == 1 )); then
      if ! resolve_entry_real_path_cached "$path"; then
        failure='削除直前に親ディレクトリを解決できなかったため'
      elif is_protected_real_path "$RESOLVED_ENTRY_REAL"; then
        reason='削除直前の current のリンク先に入ったため'
      fi
    fi
    if [[ -n "$failure" ]]; then
      record_delete_issue "$kind" '失敗' "$path" "$failure"
      if [[ "$kind" == F ]]; then
        DEL_FILES_FAILED=$(( DEL_FILES_FAILED + 1 ))
      else
        DEL_DIRS_FAILED=$(( DEL_DIRS_FAILED + 1 ))
      fi
      continue
    elif [[ -z "$reason" ]]; then
      eligible+=("$path")
      continue
    fi
    record_delete_issue "$kind" 'スキップ' "$path" "$reason"
    if [[ "$kind" == F ]]; then
      DEL_FILES_SKIPPED=$(( DEL_FILES_SKIPPED + 1 ))
    else
      DEL_DIRS_SKIPPED=$(( DEL_DIRS_SKIPPED + 1 ))
    fi
  done
}

# find -delete は失敗とスキップだけ記号付きで出力する。
delete_file_chunk() {
  local -a present=()
  local f code xrc=0
  local chunk_total=$#
  filter_delete_candidates F present "$@"
  if (( ${#present[@]} == 0 )); then
    PROCESSED_DEL_FILES=$(( PROCESSED_DEL_FILES + chunk_total ))
    return 0
  fi

  local chunk_file="${WORK_DIR}/delete_files.chunk.0"
  local result_file="${WORK_DIR}/delete_files.result"
  local fresh_ref="@$(( TODAY_EPOCH - 1 )).999999999"
  printf '%s\0' "${present[@]}" > "$chunk_file"
  : > "$result_file"

  IN_DELETE_CHUNK=1
  IN_DELETE_CHUNK_KIND='F'
  IN_DELETE_CHUNK_TOTAL=$chunk_total
  IN_DELETE_CHUNK_COUNT=${#present[@]}
  # 絶対パスなので find の式と取り違えない。-P でリンクは辿らずリンク自体を消す。
  # shellcheck disable=SC2016
  run_delete_bg "$chunk_file" "$result_file" \
    xargs -0 -r sh -c 'ref=$1; shift; exec find -P "$@" -maxdepth 0 \( ! -type f ! -type l -printf "X\t%p\0" \) -o \( -newermt "$ref" -printf "N\t%p\0" \) -o -delete -o -printf "F\t%p\0"' sh "$fresh_ref" || xrc=$?
  read_delete_outcomes "$result_file"

  for f in "${present[@]}"; do
    code="${DELETE_OUTCOME["$f"]-}"
    case "$code" in
      N)
        record_delete_issue 'F' 'スキップ' "$f" 'スキャン後に更新されたため削除しませんでした (本日更新)'
        DEL_FILES_SKIPPED=$(( DEL_FILES_SKIPPED + 1 ))
        ;;
      X)
        record_delete_issue 'F' 'スキップ' "$f" '通常ファイルまたはシンボリックリンクではなくなったため'
        DEL_FILES_SKIPPED=$(( DEL_FILES_SKIPPED + 1 ))
        ;;
      F)
        record_delete_issue 'F' '失敗' "$f" '削除できませんでした (権限などを確認してください)'
        DEL_FILES_FAILED=$(( DEL_FILES_FAILED + 1 ))
        ;;
      *)
        if (( xrc != 0 )) && [[ -e "$f" || -L "$f" ]]; then
          record_delete_issue 'F' '失敗' "$f" "削除後も残っています (xargs/find 終了コード ${xrc})"
          DEL_FILES_FAILED=$(( DEL_FILES_FAILED + 1 ))
        else
          DEL_FILES_DELETED=$(( DEL_FILES_DELETED + 1 ))
        fi
        ;;
    esac
    IN_DELETE_CHUNK_COUNT=$(( IN_DELETE_CHUNK_COUNT - 1 ))
  done
  PROCESSED_DEL_FILES=$(( PROCESSED_DEL_FILES + chunk_total ))
  IN_DELETE_CHUNK=0
  IN_DELETE_CHUNK_COUNT=0
  IN_DELETE_CHUNK_TOTAL=0
}

# ------------------------------------------------------------------------------
# 空ディレクトリをまとめて削除する (渡す順は深い階層から親の順)
# 空でなくなったものや直前に保護されたものは残してスキップにする。
# ------------------------------------------------------------------------------
delete_dir_chunk() {
  local -a present=()
  local d code xrc=0
  local chunk_total=$#
  filter_delete_candidates D present "$@"
  if (( ${#present[@]} == 0 )); then
    PROCESSED_DEL_DIRS=$(( PROCESSED_DEL_DIRS + chunk_total ))
    return 0
  fi

  local chunk_file="${WORK_DIR}/delete_dirs.chunk.0"
  local result_file="${WORK_DIR}/delete_dirs.result"
  printf '%s\0' "${present[@]}" > "$chunk_file"
  : > "$result_file"

  IN_DELETE_CHUNK=1
  IN_DELETE_CHUNK_KIND='D'
  IN_DELETE_CHUNK_TOTAL=$chunk_total
  IN_DELETE_CHUNK_COUNT=${#present[@]}
  # -empty は opendir 権限エラー (EACCES) で false になるため、先に ! -readable / ! -executable を失敗として振り分ける
  # shellcheck disable=SC2016
  run_delete_bg "$chunk_file" "$result_file" \
    xargs -0 -r sh -c 'exec find -P "$@" -maxdepth 0 \( ! -type d -printf "X\t%p\0" \) -o \( ! -readable -printf "F\t%p\0" \) -o \( ! -executable -printf "F\t%p\0" \) -o \( ! -empty -printf "E\t%p\0" \) -o -delete -o -printf "F\t%p\0"' sh || xrc=$?
  read_delete_outcomes "$result_file"

  for d in "${present[@]}"; do
    code="${DELETE_OUTCOME["$d"]-}"
    case "$code" in
      X)
        record_delete_issue 'D' 'スキップ' "$d" 'ディレクトリではなくなっていたため削除しませんでした'
        DEL_DIRS_SKIPPED=$(( DEL_DIRS_SKIPPED + 1 ))
        ;;
      E)
        record_delete_issue 'D' 'スキップ' "$d" '空ではないため残しました (配下の削除失敗・スキップ、または新しい項目)'
        DEL_DIRS_SKIPPED=$(( DEL_DIRS_SKIPPED + 1 ))
        ;;
      F)
        record_delete_issue 'D' '失敗' "$d" '削除できませんでした (権限などを確認してください)'
        DEL_DIRS_FAILED=$(( DEL_DIRS_FAILED + 1 ))
        ;;
      *)
        if (( xrc != 0 )) && [[ -e "$d" || -L "$d" ]]; then
          record_delete_issue 'D' '失敗' "$d" "削除後も残っています (xargs/find 終了コード ${xrc})"
          DEL_DIRS_FAILED=$(( DEL_DIRS_FAILED + 1 ))
        else
          DEL_DIRS_DELETED=$(( DEL_DIRS_DELETED + 1 ))
        fi
        ;;
    esac
    IN_DELETE_CHUNK_COUNT=$(( IN_DELETE_CHUNK_COUNT - 1 ))
  done
  PROCESSED_DEL_DIRS=$(( PROCESSED_DEL_DIRS + chunk_total ))
  IN_DELETE_CHUNK=0
  IN_DELETE_CHUNK_COUNT=0
  IN_DELETE_CHUNK_TOTAL=0
}

# 削除結果のステータス文言
deletion_status_text() {
  local failed=$(( DEL_FILES_FAILED + DEL_DIRS_FAILED ))
  local skipped=$(( DEL_FILES_SKIPPED + DEL_DIRS_SKIPPED ))
  if (( failed == 0 && skipped == 0 )); then
    printf '%s' "削除を実行しました"
  else
    printf '削除を実行しました (一部は未削除: 失敗 %d 件, スキップ %d 件。詳細は [削除失敗・スキップ詳細])' "$failed" "$skipped"
  fi
}

# ------------------------------------------------------------------------------
# 削除実行 (NUL 区切りファイルから DELETE_CHUNK_SIZE 件ずつ読む)
# ------------------------------------------------------------------------------
execute_deletion() {
  DELETION_STARTED=1
  PROCESSED_DEL_FILES=0
  PROCESSED_DEL_DIRS=0
  ENTRY_PARENT_REAL_CACHE=()
  local total_files=$TOTAL_DEL_FILES
  local total_dirs=$TOTAL_DEL_DIRS
  local start_seconds=$SECONDS last_progress=$SECONDS
  local list_file list_delim item
  local -a chunk=()

  # 確認待ちの間に張り替えられた current を削除直前に再解決して保護へ追加する
  refresh_current_protections_before_delete

  # 1. 対象ファイルの削除
  if (( total_files > 0 )); then
    progress "$(printf 'ファイルを削除しています: %d 件' "$total_files")"
    prepare_records "$DEL_FILES_NUL"
    list_file="$RECORDS_FILE"
    list_delim="$RECORDS_DELIM"
    chunk=()
    while IFS= read -r -d "$list_delim" item; do
      chunk+=("$item")
      if (( ${#chunk[@]} >= DELETE_CHUNK_SIZE )); then
        delete_file_chunk "${chunk[@]}"
        chunk=()
        if (( SECONDS - last_progress >= PROGRESS_INTERVAL )); then
          progress "$(printf 'ファイルを削除中: %d / %d 件 (経過 %d 秒)' "$PROCESSED_DEL_FILES" "$total_files" "$(( SECONDS - start_seconds ))")"
          last_progress=$SECONDS
        fi
      fi
    done < "$list_file"
    if (( ${#chunk[@]} > 0 )); then
      delete_file_chunk "${chunk[@]}"
      chunk=()
    fi
  fi

  # 2. 空ディレクトリの削除 (DEL_DIRS_NUL は -depth 順のため深い階層から親の順)
  if (( total_dirs > 0 )); then
    refresh_current_protections_before_delete
    ENTRY_PARENT_REAL_CACHE=()
    progress "$(printf '空ディレクトリを削除しています: %d 件' "$total_dirs")"
    prepare_records "$DEL_DIRS_NUL"
    list_file="$RECORDS_FILE"
    list_delim="$RECORDS_DELIM"
    chunk=()
    while IFS= read -r -d "$list_delim" item; do
      chunk+=("$item")
      if (( ${#chunk[@]} >= DELETE_CHUNK_SIZE )); then
        delete_dir_chunk "${chunk[@]}"
        chunk=()
        if (( SECONDS - last_progress >= PROGRESS_INTERVAL )); then
          progress "$(printf '空ディレクトリを削除中: %d / %d 件 (経過 %d 秒)' "$PROCESSED_DEL_DIRS" "$total_dirs" "$(( SECONDS - start_seconds ))")"
          last_progress=$SECONDS
        fi
      fi
    done < "$list_file"
    if (( ${#chunk[@]} > 0 )); then
      delete_dir_chunk "${chunk[@]}"
      chunk=()
    fi
  fi

  local finish_ts disk_after status_text
  finish_ts="$(date '+%Y-%m-%d %H:%M:%S %Z')"
  progress '削除後のディスク容量を取得中です。'
  disk_after="$(capture_disk_usage "削除後のディスク容量")"
  status_text="$(deletion_status_text)"

  # 出力ファイルへ削除結果と削除後ディスク容量を原子的に追記・置き換え
  local report_rc=0
  if {
    printf '\n'
    printf '%s\n' "$SEPARATOR_LINE"
    printf '%s\n' "[削除実行結果]"
    printf 'ステータス: %s\n' "$status_text"
    printf '削除完了日時            : %s\n' "$finish_ts"
    printf '削除済みファイル数      : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
      "$DEL_FILES_DELETED" "$DEL_FILES_SKIPPED" "$DEL_FILES_FAILED"
    printf '削除済みディレクトリ数  : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
      "$DEL_DIRS_DELETED" "$DEL_DIRS_SKIPPED" "$DEL_DIRS_FAILED"
    printf '\n'
    if (( ${#DELETE_ISSUE_ROWS[@]} > 0 )); then
      printf '%s\n' "[削除失敗・スキップ詳細]"
      printf '%s\n' "${DELETE_ISSUE_ROWS[@]}"
      printf '\n'
    fi
    printf '%s\n' "$disk_after"
  } | append_report_block_atomic; then
    RESULT_WRITTEN=1
  else
    err "削除結果のレポート追記に失敗しました: ${OUTPUT_FILE}"
    report_rc=1
  fi

  # 画面にも削除結果と削除後ディスク容量を表示
  printf '\n'
  printf '%s\n' "$SEPARATOR_LINE"
  printf '%s\n' "削除処理 完了"
  printf '%s\n' "$SEPARATOR_LINE"
  printf 'ステータス              : %s\n' "$status_text"
  printf '削除完了日時            : %s\n' "$finish_ts"
  printf '削除済みファイル数      : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
    "$DEL_FILES_DELETED" "$DEL_FILES_SKIPPED" "$DEL_FILES_FAILED"
  printf '削除済みディレクトリ数  : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
    "$DEL_DIRS_DELETED" "$DEL_DIRS_SKIPPED" "$DEL_DIRS_FAILED"
  printf '\n'
  printf '%s\n' "$disk_after"
  printf '\n'
  if (( report_rc == 0 )); then
    printf '削除後のディスク容量を以下のファイルに追記しました:\n'
    printf '  %s\n' "$OUTPUT_FILE"
  fi

  if (( DEL_FILES_FAILED > 0 || DEL_DIRS_FAILED > 0 )); then
    err "一部のファイルまたはディレクトリの削除に失敗しました (ファイル失敗: ${DEL_FILES_FAILED}, ディレクトリ失敗: ${DEL_DIRS_FAILED})。"
    return 1
  fi
  if (( report_rc != 0 )); then
    return 1
  fi

  return 0
}

# ------------------------------------------------------------------------------
# 削除前に終わるときの [削除実行結果] を出力する
# ------------------------------------------------------------------------------
print_result_status() {
  printf '\n%s\n[削除実行結果]\nステータス: %s\n' "$SEPARATOR_LINE" "$1"
}

append_result_status() {
  if print_result_status "$1" | append_report_block_atomic; then
    RESULT_WRITTEN=1
    return 0
  fi
  err "削除結果ステータスのレポート追記に失敗しました: ${OUTPUT_FILE}"
  return 1
}

# ------------------------------------------------------------------------------
# レポート出力のみの終了メッセージ
# ------------------------------------------------------------------------------
finish_report_only() {
  printf '\n'
  if (( TOTAL_DEL_FILES == 0 && TOTAL_DEL_DIRS == 0 )); then
    printf '%s\n' "削除対象のファイルおよびディレクトリはありません。"
  fi
  printf '%s\n' "レポート出力のみのため、削除は実行しませんでした。ファイルおよびディレクトリは削除されていません。"
}

# ------------------------------------------------------------------------------
# 同じベースディレクトリへの同時実行ロック
# 優先: /var/lock (書き込み可能なとき)。次点: 出力先ディレクトリ。
# flock があれば flock -n。無ければ mkdir によるロック (古い PID なら回収する)。
# シンボリックリンク差し替え競合 (TOCTOU) を防ぐため、オープン後にも実パスを確認する。
# ------------------------------------------------------------------------------
release_run_lock() {
  if [[ -n "${LOCK_FD:-}" ]]; then
    exec {LOCK_FD}>&- || true
    LOCK_FD=""
  fi
  if [[ -n "${LOCK_DIR:-}" && -d "$LOCK_DIR" && ! -L "$LOCK_DIR" ]]; then
    if [[ ! -L "${LOCK_DIR}/pid" ]]; then
      rm -f -- "${LOCK_DIR}/pid" 2>/dev/null || true
    fi
    rmdir -- "$LOCK_DIR" 2>/dev/null || true
    LOCK_DIR=""
  fi
}

base_dir_lock_hash() {
  local out=""
  out="$(printf '%s' "$BASE_DIR_REAL" | sha256sum 2>/dev/null)" || out=""
  out="${out%% *}"
  if [[ "$out" =~ ^[0-9a-f]{64}$ ]]; then
    printf '%s' "$out"
    return 0
  fi
  out="$(printf '%s' "$BASE_DIR_REAL" | cksum)"
  local crc="${out%% *}"
  local rest="${out#* }"
  printf 'cksum-%s-%s' "$crc" "${rest%% *}"
}

# ロックのファイルは実行中に使い続ける。スキャン対象の中にあっても消さない
protect_lock_path() {
  local p="$1"
  local p_real
  p_real="$(readlink -m -- "$p")"
  PROTECTED_EXACT["$p_real"]=1
  SAVED_FILE_PATHS+=("$p" "$p_real")
}

verify_lock_fd_path() {
  local expected="$1"
  local fd_real=""
  if [[ -L "$LOCK_FILE" ]]; then
    return 1
  fi
  # /proc/self/fd により、オープン直後に実際に開いた先が期待する実パスか確認する
  # (bash のリダイレクトでは O_NOFOLLOW を指定できないため、TOCTOU 対策として検査する)
  if [[ -e "/proc/self/fd/${LOCK_FD}" ]]; then
    fd_real="$(readlink -f -- "/proc/self/fd/${LOCK_FD}" 2>/dev/null || true)"
    if [[ -z "$fd_real" || "$fd_real" != "$expected" ]]; then
      return 1
    fi
  fi
  return 0
}

acquire_run_lock() {
  local hash candidate lock_expected
  hash="$(base_dir_lock_hash)"
  if [[ -d /var/lock && -w /var/lock ]]; then
    candidate="/var/lock/cleanup_logs.${hash}.lock"
  else
    candidate="${OUTPUT_DIR%/}/.cleanup_logs.${hash}.lock"
  fi
  LOCK_FILE="$candidate"

  # /var/lock が誰でも書ける環境もある。シンボリックリンクや FIFO 等の非通常ファイルを
  # 拒否し、開くときも切り詰めない (追記モードで何も書かない)。
  if [[ -L "$LOCK_FILE" ]] || { [[ -e "$LOCK_FILE" && ! -f "$LOCK_FILE" ]]; }; then
    err "ロックファイルがシンボリックリンクまたは非通常ファイルのため使用できません: ${LOCK_FILE}"
    exit 1
  fi

  lock_expected="$(resolve_entry_real_path "$LOCK_FILE")"

  if command -v flock >/dev/null 2>&1; then
    if ! exec {LOCK_FD}>>"$LOCK_FILE"; then
      LOCK_FD=""
      err "ロックファイルを作成できません: ${LOCK_FILE}"
      exit 1
    fi
    if ! verify_lock_fd_path "$lock_expected"; then
      exec {LOCK_FD}>&- || true
      LOCK_FD=""
      err "ロックファイルがシンボリックリンク等に差し替えられたため使用できません: ${LOCK_FILE}"
      exit 1
    fi
    if ! flock -n "$LOCK_FD"; then
      err "同じベースディレクトリに対する別の実行が進行中です。終了を待つか、ロックファイルを確認してください: ${LOCK_FILE}"
      exec {LOCK_FD}>&- || true
      LOCK_FD=""
      exit 1
    fi
    if ! verify_lock_fd_path "$lock_expected"; then
      exec {LOCK_FD}>&- || true
      LOCK_FD=""
      err "ロック取得後にロックファイルのパスが一致しなくなったため中断します: ${LOCK_FILE}"
      exit 1
    fi
    protect_lock_path "$LOCK_FILE"
    return 0
  fi

  LOCK_DIR="${LOCK_FILE}.dir"
  if [[ -L "$LOCK_DIR" ]]; then
    LOCK_DIR=""
    err "ロックディレクトリがシンボリックリンクのため使用できません: ${LOCK_FILE}.dir"
    exit 1
  fi
  if mkdir -- "$LOCK_DIR" 2>/dev/null; then
    printf '%s\n' "$$" > "${LOCK_DIR}/pid"
    protect_lock_path "${LOCK_DIR}/pid"
    return 0
  fi
  if [[ ! -d "$LOCK_DIR" || -L "$LOCK_DIR" ]]; then
    LOCK_DIR=""
    err "ロックディレクトリが不正 (シンボリックリンクまたは非ディレクトリ) のため使用できません: ${LOCK_FILE}.dir"
    exit 1
  fi
  local oldpid=""
  if [[ ! -L "${LOCK_DIR}/pid" ]]; then
    oldpid="$(cat "${LOCK_DIR}/pid" 2>/dev/null || true)"
  fi
  local old_alive=0
  if [[ "$oldpid" =~ ^[0-9]+$ ]]; then
    if kill -0 "$oldpid" 2>/dev/null || [[ -d "/proc/${oldpid}" ]]; then
      old_alive=1
    fi
  fi
  if [[ "$oldpid" =~ ^[0-9]+$ ]] && (( old_alive == 0 )); then
    if [[ -d "$LOCK_DIR" && ! -L "$LOCK_DIR" ]]; then
      if [[ ! -L "${LOCK_DIR}/pid" ]]; then
        rm -f -- "${LOCK_DIR}/pid"
      fi
      rmdir -- "$LOCK_DIR" 2>/dev/null || true
    fi
    if [[ ! -L "$LOCK_DIR" ]] && mkdir -- "$LOCK_DIR" 2>/dev/null; then
      printf '%s\n' "$$" > "${LOCK_DIR}/pid"
      protect_lock_path "${LOCK_DIR}/pid"
      return 0
    fi
  fi
  # 他の実行のロックなので、このプロセスの終了時に消さない
  LOCK_DIR=""
  err "同じベースディレクトリに対する別の実行が進行中です。終了を待つか、ロックディレクトリを確認してください: ${LOCK_FILE}.dir"
  exit 1
}

# ------------------------------------------------------------------------------
# 終了・中断の後始末
# ------------------------------------------------------------------------------
stop_bg_job() {
  if [[ -n "${BG_PGID:-}" ]]; then
    kill -TERM -- "-${BG_PGID}" 2>/dev/null || true
  fi
  if [[ -n "${BG_PID:-}" ]]; then
    kill -TERM "$BG_PID" 2>/dev/null || true
    wait "$BG_PID" 2>/dev/null || true
    BG_PID=""
  fi
  BG_PGID=""
}

on_exit() {
  stop_bg_job
  if [[ -n "${REPORT_TMP_FILE:-}" && -e "$REPORT_TMP_FILE" ]]; then
    rm -f -- "$REPORT_TMP_FILE" 2>/dev/null || true
    REPORT_TMP_FILE=""
  fi
  release_run_lock
  if [[ -n "${WORK_DIR:-}" && -d "$WORK_DIR" ]]; then
    rm -rf -- "$WORK_DIR" || true
  fi
}

# 中断時に未着手だった候補を「中断のため未実行」としてスキップ記録する
record_interrupted_unstarted() {
  local LC_ALL=C
  local nul_file="$1" kind="$2" skip_count="$3"
  if [[ -z "$nul_file" || ! -s "$nul_file" ]]; then
    return 0
  fi
  prepare_records "$nul_file"
  local list_file="$RECORDS_FILE" list_delim="$RECORDS_DELIM"
  local idx=0 p row
  while IFS= read -r -d "$list_delim" p; do
    idx=$(( idx + 1 ))
    if (( idx <= skip_count )); then
      continue
    fi
    p="${p#*$'\t'}"
    escape_tsv_value "$p"
    printf -v row '%s\tスキップ\t%s\t中断のため未実行' "$kind" "$ESCAPED"
    DELETE_ISSUE_ROWS+=("$row")
    if [[ "$kind" == "F" ]]; then
      DEL_FILES_SKIPPED=$(( DEL_FILES_SKIPPED + 1 ))
    else
      DEL_DIRS_SKIPPED=$(( DEL_DIRS_SKIPPED + 1 ))
    fi
  done < "$list_file"
}

# Ctrl+C などで止まったとき、レポートに中断を記録する (削除の途中かどうかを分ける)
on_signal() {
  local sig="$1"
  local code="$2"
  trap - INT TERM HUP
  stop_bg_job
  if [[ -n "${REPORT_TMP_FILE:-}" && -e "$REPORT_TMP_FILE" ]]; then
    rm -f -- "$REPORT_TMP_FILE" 2>/dev/null || true
    REPORT_TMP_FILE=""
  fi
  if (( REPORT_WRITTEN == 1 && RESULT_WRITTEN == 0 )); then
    if (( DELETION_STARTED == 1 )); then
      local file_skip_offset=$PROCESSED_DEL_FILES
      local dir_skip_offset=$PROCESSED_DEL_DIRS
      local uncounted_note=""
      if (( IN_DELETE_CHUNK == 1 )); then
        if [[ "$IN_DELETE_CHUNK_KIND" == "F" ]]; then
          file_skip_offset=$(( PROCESSED_DEL_FILES + IN_DELETE_CHUNK_TOTAL ))
          if (( IN_DELETE_CHUNK_COUNT > 0 )); then
            uncounted_note="ファイル ${IN_DELETE_CHUNK_COUNT} 件 (中断により実行中チャンクは未集計)"
          fi
        else
          dir_skip_offset=$(( PROCESSED_DEL_DIRS + IN_DELETE_CHUNK_TOTAL ))
          if (( IN_DELETE_CHUNK_COUNT > 0 )); then
            uncounted_note="ディレクトリ ${IN_DELETE_CHUNK_COUNT} 件 (中断により実行中チャンクは未集計)"
          fi
        fi
      fi
      # 未着手の候補をスキップ (中断のため未実行) として記録
      if (( file_skip_offset < TOTAL_DEL_FILES )); then
        record_interrupted_unstarted "$DEL_FILES_NUL" "F" "$file_skip_offset"
      fi
      if (( dir_skip_offset < TOTAL_DEL_DIRS )); then
        record_interrupted_unstarted "$DEL_DIRS_NUL" "D" "$dir_skip_offset"
      fi

      local status_line
      if (( DEL_FILES_DELETED + DEL_DIRS_DELETED > 0 )); then
        status_line="中断 (削除の途中でシグナル ${sig} を受信しました。一部のファイルまたはディレクトリは削除済みです)"
      else
        status_line="中断 (削除の途中でシグナル ${sig} を受信しました。削除を開始したあと、件数に残る削除はありません)"
      fi
      if [[ -n "$uncounted_note" ]]; then
        status_line="${status_line%)}。実行中チャンクは未集計です)"
      fi

      if {
        printf '\n'
        printf '%s\n' "$SEPARATOR_LINE"
        printf '%s\n' "[削除実行結果]"
        printf 'ステータス: %s\n' "$status_line"
        printf '中断日時                : %s\n' "$(date '+%Y-%m-%d %H:%M:%S %Z')"
        printf '削除済みファイル数      : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
          "$DEL_FILES_DELETED" "$DEL_FILES_SKIPPED" "$DEL_FILES_FAILED"
        printf '削除済みディレクトリ数  : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
          "$DEL_DIRS_DELETED" "$DEL_DIRS_SKIPPED" "$DEL_DIRS_FAILED"
        if [[ -n "$uncounted_note" ]]; then
          printf '未集計チャンク          : %s\n' "$uncounted_note"
        fi
        if (( ${#DELETE_ISSUE_ROWS[@]} > 0 )); then
          printf '\n%s\n' "[削除失敗・スキップ詳細]"
          printf '%s\n' "${DELETE_ISSUE_ROWS[@]}"
        fi
      } | append_report_block_atomic 2>/dev/null; then
        RESULT_WRITTEN=1
      else
        err "中断ステータスのレポート追記に失敗しました: ${OUTPUT_FILE}"
      fi
    else
      if {
        printf '\n'
        printf '%s\n' "$SEPARATOR_LINE"
        printf '%s\n' "[削除実行結果]"
        printf 'ステータス: 中断 (削除前にシグナル %s を受信しました。削除は実行していません)\n' "$sig"
      } | append_report_block_atomic 2>/dev/null; then
        RESULT_WRITTEN=1
      else
        err "中断ステータスのレポート追記に失敗しました: ${OUTPUT_FILE}"
      fi
    fi
  fi
  printf '\n[WARN] シグナル %s を受信したため終了します。\n' "$sig" >&2 || true
  exit "$code"
}

exit_with_status() {
  local base_rc="${1:-0}"
  if (( base_rc != 0 )); then
    exit "$base_rc"
  fi
  if (( FAIL_ON_SCAN_WARNING == 1 && SCAN_WARNINGS > 0 )); then
    exit 3
  fi
  exit 0
}

# ------------------------------------------------------------------------------
# メイン処理
# ------------------------------------------------------------------------------
main() {
  parse_args "$@"
  validate_and_normalize_paths
  trap 'on_exit' EXIT
  trap 'on_signal SIGINT 130' INT
  trap 'on_signal SIGTERM 143' TERM
  trap 'on_signal SIGHUP 129' HUP
  acquire_run_lock
  create_work_dir

  # 実行開始時点の日付を 1 回の date 呼び出しで固定 (23:59:59 の日跨ぎズレ防止)
  EXEC_TIMESTAMP="$(date '+%Y-%m-%d %H:%M:%S %Z')"
  TODAY_STR="${EXEC_TIMESTAMP%% *}"
  TODAY_EPOCH="$(date -d "${TODAY_STR} 00:00:00" +%s)"

  # 1. 構造パス上のシンボリックリンクとファイルシステム境界を検査
  prepare_structural_paths

  # 2. すべてのサービスの mid 配下から current シンボリックリンクとリンク先を保護登録
  progress 'current シンボリックリンクを確認しています。'
  collect_all_current_protections "scan"
  build_protection_index

  # 3. ベース配下のディレクトリ構造・サイズと 8 サービスの削除対象を 1 回の走査で収集
  collect_inventory_and_scan

  # 4. 削除前のディスク容量取得
  local disk_before
  progress '削除前のディスク容量を取得中です。'
  disk_before="$(capture_disk_usage "削除前のディスク容量")"

  # 5. 削除対象一覧ファイル出力 (一時ファイルへ書いて原子的に置き換え)
  progress 'レポートを書き出しています。'
  write_initial_report_file "$disk_before"

  # 6. 画面表示 (サービス別件数・current除外・削除前ディスク容量・ファイル出力通知)
  display_summary_before_prompt "$disk_before"

  # 6b. レポート出力のみ。確認プロンプトも削除も行わない
  if (( REPORT_ONLY == 1 )); then
    finish_report_only
    exit_with_status 0
  fi

  # 7. 削除対象が 0 件の場合
  if (( TOTAL_DEL_FILES == 0 && TOTAL_DEL_DIRS == 0 )); then
    printf '\n%s\n' "削除対象のファイルおよびディレクトリはありません。削除処理をスキップします。"
    exit_with_status 0
  fi

  # 8. ユーザーへ削除実行確認
  printf '\n'
  local answer=""
  printf '削除対象ファイル (%d 件) およびディレクトリ (%d 件) を削除しますか？ [y/N]: ' \
    "$TOTAL_DEL_FILES" "$TOTAL_DEL_DIRS"
  if ! read -r answer; then
    answer=""
  fi
  # Windows で作った応答ファイルや一部の端末は末尾に CR を付ける。前後の空白・CR を除き、
  # 大文字小文字を区別せずに y / yes を判定する (それ以外はこれまでどおりキャンセル)。
  answer="${answer//$'\r'/}"
  answer="${answer#"${answer%%[![:space:]]*}"}"
  answer="${answer%"${answer##*[![:space:]]}"}"

  case "${answer,,}" in
    y|yes)
      printf '\n%s\n' "削除処理を開始します..."
      # || で受けると関数内でも errexit が無効になり、一覧の書き込み失敗後も削除が続く。
      execute_deletion
      exit_with_status 0
      ;;
    *)
      printf '\n%s\n' "削除をキャンセルしました。ファイルおよびディレクトリは削除されていません。"
      append_result_status "ユーザー確認によりキャンセル (削除未実行)"
      exit_with_status 0
      ;;
  esac
}

main "$@"
