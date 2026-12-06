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
#   構造一覧の集計は awk で行い (名前に改行を含むときは bash)、保護判定はディレクトリ単位で覚える。
# ==============================================================================

set -euo pipefail
shopt -s assoc_expand_once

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
SCRIPT_REAL_PATH="$(readlink -f -- "${BASH_SOURCE[0]}")"
SCRIPT_DIR="$(dirname -- "$SCRIPT_REAL_PATH")"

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
INVENTORY_MAX_DEPTH=""

TODAY_STR=""
TODAY_EPOCH=0
EXEC_TIMESTAMP=""

# 一時ファイル置き場 (終了時に削除する)
WORK_DIR=""
# 実行中のバックグラウンド find (中断時に止める)
BG_PID=""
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

# current シンボリックリンクおよび保護対象パス (物理パスで保持)
declare -A PROTECTED_EXACT=()
declare -a PROTECTED_TREES=()
declare -A PROTECTED_TREE_SET=()
# is_protected_real_path のディレクトリ単位の判定結果 (0: 保護ツリー配下, 1: 対象外)。
# 同じディレクトリのファイルが多いとき、祖先をたどる処理を 1 回にする
declare -A PROTECTED_DIR_CACHE=()
PROTECT_ALL=0
declare -a CURRENT_LINK_RECORDS=()
# スキャン後に作られる、または使い続けるファイル (レポート、スクリプト本体、ロック)。
# mid 配下にあっても、その親ディレクトリは空とみなさない
declare -a SAVED_FILE_PATHS=()

# サービスごとの集計結果 (front/back x 4サービス = 8スロット)
declare -a SLOT_LABELS=()
declare -a SLOT_PATHS=()
declare -a SLOT_EXISTS=()
declare -a SLOT_NONMID_FILE_COUNTS=()
declare -a SLOT_MID_FILE_COUNTS=()
declare -a SLOT_TOTAL_FILE_COUNTS=()
declare -a SLOT_DIR_COUNTS=()

# 全削除対象リスト
declare -a ALL_DEL_FILES=()
declare -a ALL_DEL_DIRS=() # find -depth の順 (深い階層から親の順) で格納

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
  -h, --help               このヘルプを表示して終了します

対象 ECS サービス:
  ${ECS_SERVICES[*]}

出力ファイル:
  削除対象一覧、ディスク容量に加え、ベースディレクトリ配下のディレクトリ構造、
  ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を同一テキストへ書き出します。
  サイズは削除実行前のスナップショットです。
  スキャン警告、削除の失敗、スキップがあった場合は、そのパスと理由も同じテキストへ書き出します。
  current が mid の外を守る場合は [保護範囲の注意] を書きます。
  ベースディレクトリ、サービスディレクトリ、mid 全体を守る場合はスキャン警告にします。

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
            usage >&2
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
          usage >&2
          exit 2
        fi
        INVENTORY_MAX_DEPTH=$(( 10#$depth_arg ))
        ;;
      -n|--report-only)
        REPORT_ONLY=1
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
  BASE_DIR="$(cd -- "$BASE_DIR" && pwd -L)"
  BASE_DIR_REAL="$(readlink -f -- "$BASE_DIR")"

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

  OUTPUT_DIR="$(cd -- "$OUTPUT_DIR" && pwd -L)"
  OUTPUT_FILE="${OUTPUT_DIR%/}/${OUTPUT_FILE_NAME}"

  if [[ -d "$OUTPUT_FILE" ]]; then
    err "出力ファイルパスと同名のディレクトリが既に存在します: ${OUTPUT_FILE}"
    exit 1
  fi

  # スクリプト本体および出力ファイル自身の物理パスを誤削除防止用に保護登録
  local out_dir_real
  out_dir_real="$(readlink -f -- "$OUTPUT_DIR")"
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
  # 一時ディレクトリがベース配下にある特殊な環境でも、作業中のファイルを消さない
  local work_real
  work_real="$(readlink -f -- "$WORK_DIR")"
  if path_is_within "$work_real" "$BASE_DIR_REAL"; then
    PROTECTED_TREES+=("$work_real")
  fi
}

# ------------------------------------------------------------------------------
# 保護対象の検索表を作る (collect_all_current_protections の後に呼ぶ)
# ------------------------------------------------------------------------------
build_protection_index() {
  PROTECTED_TREE_SET=()
  PROTECTED_DIR_CACHE=()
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
# 祖先側の結果は親ディレクトリごとに PROTECTED_DIR_CACHE へ覚え、同じディレクトリの
# 2 件目以降は 1 回の検索で済ませる (保護ツリーは build_protection_index 以降変わらない)。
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
  if [[ -n "${PROTECTED_TREE_SET["$p"]+x}" ]]; then
    return 0
  fi
  local dir="${p%/*}"
  if [[ "$dir" == "$p" ]]; then
    return 1
  fi
  local cached="${PROTECTED_DIR_CACHE["$dir"]-}"
  if [[ -n "$cached" ]]; then
    return "$cached"
  fi
  local result=1
  p="$dir"
  while [[ -n "$p" ]]; do
    if [[ -n "${PROTECTED_TREE_SET["$p"]+x}" ]]; then
      result=0
      break
    fi
    p="${p%/*}"
  done
  PROTECTED_DIR_CACHE["$dir"]=$result
  return "$result"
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
  parent_real="$(readlink -m -- "$parent_dir")"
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
# current の保護範囲が mid の外まで広がるとき、理由を分けて記録する
# ベース、サービス、mid 全体を含む場合は削除がほぼ無効になるためスキャン警告にする。
# mid の外の一部だけを守る場合は、対応自体は仕様どおりなので警告件数には含めない。
# ------------------------------------------------------------------------------
note_protection_scope() {
  local target_real="${1%/}"
  local mid_dir_real="${2%/}"
  local service_dir_real="${3%/}"
  local link_path="$4"
  local base_real="${BASE_DIR_REAL%/}"

  if [[ -z "$target_real" ]]; then
    return 0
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
  if [[ -n "$mid_dir_real" ]] && ! path_is_within "$target_real" "$mid_dir_real"; then
    PROTECTION_NOTES+=("current のリンク先が mid の外です。リンク先とその配下は削除しません: ${link_path} -> ${target_real}")
  fi
}

# ------------------------------------------------------------------------------
# mid 配下の current シンボリックリンクおよびリンク先ディレクトリを保護登録
# ------------------------------------------------------------------------------
collect_protected_paths_in_mid() {
  local mid_dir="$1"
  local mid_dir_real="$2"
  local service_dir_real="$3"
  local link_path find_pid find_rc

  while IFS= read -r -d '' link_path; do
    # 1. current シンボリックリンク自体を保護登録
    local link_real="${mid_dir_real%/}${link_path#"$mid_dir"}"
    PROTECTED_EXACT["$link_real"]=1

    # 2. 多段シンボリックリンクの中間リンクも削除されないよう辿って保護登録
    local cur_path="$link_path"
    local hops=0
    local is_loop=0
    while [[ -L "$cur_path" ]]; do
      if (( hops >= MAX_SYMLINK_HOPS )); then
        is_loop=1
        break
      fi

      local cur_entry_real
      cur_entry_real="$(resolve_entry_real_path "$cur_path")"
      PROTECTED_EXACT["$cur_entry_real"]=1

      local raw_target
      if ! raw_target="$(readlink -- "$cur_path")"; then
        break
      fi
      # 末尾の / があると、次の [[ -L ]] がリンクを辿った先を調べてしまい、
      # 中間リンクを保護し損ねる。名前としてのリンクを見るために外す。
      while [[ "$raw_target" == */ && "$raw_target" != "/" ]]; do
        raw_target="${raw_target%/}"
      done

      if [[ "$raw_target" == /* ]]; then
        cur_path="$raw_target"
      elif [[ "$cur_path" == */* ]]; then
        cur_path="${cur_path%/*}/${raw_target}"
      else
        cur_path="$raw_target"
      fi
      hops=$(( hops + 1 ))
    done

    # 3. 最終リンク先ディレクトリとその配下すべてを保護登録
    if (( is_loop == 1 )); then
      warn "循環シンボリックリンクを検出しました (削除対象から除外します): ${link_path}"
      CURRENT_LINK_RECORDS+=("${link_path} -> (循環シンボリックリンク: リンク自体を除外)")
    else
      local target_real=""
      if target_real="$(readlink -m -- "$link_path")"; then
        PROTECTED_TREES+=("$target_real")
        note_protection_scope "$target_real" "$mid_dir_real" "$service_dir_real" "$link_path"
        if [[ -e "$link_path" ]]; then
          CURRENT_LINK_RECORDS+=("${link_path} -> ${target_real}")
        else
          CURRENT_LINK_RECORDS+=("${link_path} -> ${target_real} (リンク先が存在しません: リンク自体を除外)")
        fi
      else
        warn "シンボリックリンク先の解決に失敗しました (リンク自体を除外します): ${link_path}"
        CURRENT_LINK_RECORDS+=("${link_path} -> (解決不可: リンク自体を除外)")
      fi
    fi
  done < <(find -H "$mid_dir" -type l -name 'current' -print0)
  find_pid=$!
  find_rc=0
  wait "$find_pid" || find_rc=$?
  if (( find_rc != 0 )); then
    warn "current シンボリックリンクの検索中にエラーが発生しました (exit=${find_rc}): ${mid_dir}"
  fi
}

# ------------------------------------------------------------------------------
# 全サービスの current シンボリックリンクを事前収集
# ------------------------------------------------------------------------------
collect_all_current_protections() {
  local base_prefix="${BASE_DIR%/}"
  local tier service service_dir mid_dir mid_dir_real service_dir_real

  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      service_dir="${base_prefix}/${tier}/logs/${service}"
      mid_dir="${service_dir}/mid"
      if [[ -d "$mid_dir" ]]; then
        mid_dir_real="$(readlink -f -- "$mid_dir")"
        service_dir_real="$(readlink -f -- "$service_dir")"
        collect_protected_paths_in_mid "$mid_dir" "$mid_dir_real" "$service_dir_real"
      fi
    done
  done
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
  local rc=0 start=$SECONDS last=$SECONDS nul=0
  "$@" > "$out" &
  BG_PID=$!
  while kill -0 "$BG_PID" 2>/dev/null; do
    sleep 0.2
    if (( SECONDS - last >= PROGRESS_INTERVAL )); then
      nul="$(tr -cd '\0' < "$out" | wc -c)" || nul=0
      progress "$(printf '%s: %d 件 (経過 %d 秒)' "$label" "$(( nul / fields ))" "$(( SECONDS - start ))")"
      last=$SECONDS
    fi
  done
  wait "$BG_PID" || rc=$?
  BG_PID=""
  return "$rc"
}

# ------------------------------------------------------------------------------
# 1サービス分のスキャン (non-mid + mid)
# ------------------------------------------------------------------------------
scan_service() {
  # 件数に比例する処理なので、bash の文字列処理をバイト単位 (C ロケール) にして速くする。
  # パスはバイト列のまま扱うため、判定結果はロケールに依存しない。
  local LC_ALL=C
  local tier="$1"
  local service="$2"
  local base_prefix="${BASE_DIR%/}"
  local service_dir="${base_prefix}/${tier}/logs/${service}"
  local mid_dir="${service_dir}/mid"

  SLOT_LABELS+=("${tier}/${service}")
  SLOT_PATHS+=("$service_dir")

  if [[ ! -d "$service_dir" ]]; then
    SLOT_EXISTS+=(0)
    SLOT_NONMID_FILE_COUNTS+=(0)
    SLOT_MID_FILE_COUNTS+=(0)
    SLOT_TOTAL_FILE_COUNTS+=(0)
    SLOT_DIR_COUNTS+=(0)
    return 0
  fi

  SLOT_EXISTS+=(1)

  local service_dir_real
  service_dir_real="$(readlink -f -- "$service_dir")"
  # サービスディレクトリ自身か途中の tier / logs がシンボリックリンクのとき、削除対象の
  # スキャンはリンク先をたどるが、ディレクトリ構造一覧 (find -H ベース) はリンクの先へ
  # 入らない。サービス別サイズ・件数が実際より小さく見えるため、警告として残す。
  local expected_real="${BASE_DIR_REAL%/}/${tier}/logs/${service}"
  if [[ "$service_dir_real" != "$expected_real" ]]; then
    warn "サービスディレクトリまたはその親がシンボリックリンクです: ${service_dir} -> ${service_dir_real} (削除対象はリンク先から検索しますが、ディレクトリ構造一覧とサービス別サイズにはリンク先の中身を含みません)"
  fi

  local nonmid_files=0
  local mid_files=0
  local mid_dirs=0
  local raw="${WORK_DIR}/scan.0"
  local record rest ftype fmtime fpath mtime_sec p_real parent find_rc

  # --------------------------------------------------------------------------
  # 1. mid 配下を除いた、本日更新されていないすべてのファイル群
  # --------------------------------------------------------------------------
  local -a nonmid_find_cmd=(find -H "$service_dir")
  if [[ -d "$mid_dir" ]]; then
    local mid_glob
    mid_glob="$(escape_find_pattern "$mid_dir")"
    nonmid_find_cmd+=(-path "$mid_glob" -prune -o)
  fi
  nonmid_find_cmd+=(\( -type f -o -type l \) -printf '%T@\t%p\0')

  find_rc=0
  LC_ALL="$ORIGINAL_LC_ALL" LC_NUMERIC=C "${nonmid_find_cmd[@]}" > "$raw" || find_rc=$?
  if (( find_rc != 0 )); then
    warn "ログ検索中にエラーが発生しました (exit=${find_rc}): ${service_dir}"
  fi
  prepare_records "$raw"
  while IFS= read -r -d "$RECORDS_DELIM" record; do
    fmtime="${record%%$'\t'*}"
    fpath="${record#*$'\t'}"
    mtime_sec="${fmtime%%[.,]*}"
    # 本日更新分は保持する。保護の判定は削除候補だけに行えばよい
    if (( mtime_sec >= TODAY_EPOCH )); then
      continue
    fi
    # サービスディレクトリ配下の物理パスに変換して保護対象チェック
    if is_protected_real_path "${service_dir_real%/}${fpath#"$service_dir"}"; then
      continue
    fi
    ALL_DEL_FILES+=("$fpath")
    nonmid_files=$(( nonmid_files + 1 ))
  done < "$RECORDS_FILE"

  # --------------------------------------------------------------------------
  # 2. mid 配下の対象ファイルおよび空となるディレクトリ (ボトムアップ判定)
  # --------------------------------------------------------------------------
  if [[ -d "$mid_dir" ]]; then
    local mid_dir_real
    mid_dir_real="$(readlink -f -- "$mid_dir")"

    local -A dir_kept_count=()
    local -A dir_del_count=()
    local cur_val kept_cnt del_cnt

    find_rc=0
    LC_ALL="$ORIGINAL_LC_ALL" LC_NUMERIC=C find -H "$mid_dir" -mindepth 1 -depth -printf '%y\t%T@\t%p\0' > "$raw" || find_rc=$?
    if (( find_rc != 0 )); then
      warn "mid 配下のログ検索中にエラーが発生しました (exit=${find_rc}): ${mid_dir}"
    fi
    prepare_records "$raw"

    # -depth により、必ず子エントリをすべて処理した後に親ディレクトリを処理する
    while IFS= read -r -d "$RECORDS_DELIM" record; do
      ftype="${record%%$'\t'*}"
      rest="${record#*$'\t'}"
      fmtime="${rest%%$'\t'*}"
      fpath="${rest#*$'\t'}"

      parent="${fpath%/*}"
      if [[ -z "$parent" ]]; then
        parent="/"
      fi
      mtime_sec="${fmtime%%[.,]*}"

      case "$ftype" in
        f|l)
          # 保護対象 (current リンク自体、中間リンク、リンク先とその配下) は残す
          if (( mtime_sec < TODAY_EPOCH )) &&
            ! is_protected_real_path "${mid_dir_real%/}${fpath#"$mid_dir"}"; then
            ALL_DEL_FILES+=("$fpath")
            mid_files=$(( mid_files + 1 ))
            cur_val="${dir_del_count["$parent"]:-0}"
            dir_del_count["$parent"]=$(( cur_val + 1 ))
          else
            cur_val="${dir_kept_count["$parent"]:-0}"
            dir_kept_count["$parent"]=$(( cur_val + 1 ))
          fi
          ;;
        d)
          p_real="${mid_dir_real%/}${fpath#"$mid_dir"}"
          kept_cnt="${dir_kept_count["$fpath"]:-0}"
          del_cnt="${dir_del_count["$fpath"]:-0}"
          # 残存する子要素が 0 であり、かつ「削除対象を含んでいたため空になる」
          # または「もともと空で本日更新されていない」ディレクトリを削除対象とする。
          # レポート出力先とその祖先は、この後ファイルが作られるため残す。
          # 読めないディレクトリは中身が分からないため、空とみなさない。
          if ! is_protected_real_path "$p_real" &&
            (( kept_cnt == 0 )) &&
            { (( del_cnt > 0 )) || (( mtime_sec < TODAY_EPOCH )); } &&
            ! directory_holds_saved_file "$fpath" "$p_real" &&
            [[ -r "$fpath" && -x "$fpath" ]]; then
            ALL_DEL_DIRS+=("$fpath")
            mid_dirs=$(( mid_dirs + 1 ))
            cur_val="${dir_del_count["$parent"]:-0}"
            dir_del_count["$parent"]=$(( cur_val + 1 ))
          else
            cur_val="${dir_kept_count["$parent"]:-0}"
            dir_kept_count["$parent"]=$(( cur_val + 1 ))
          fi
          ;;
        *)
          # FIFO / ソケット / デバイスファイル等は削除対象とせず残存扱いとする
          cur_val="${dir_kept_count["$parent"]:-0}"
          dir_kept_count["$parent"]=$(( cur_val + 1 ))
          ;;
      esac
    done < "$RECORDS_FILE"
  fi

  SLOT_NONMID_FILE_COUNTS+=("$nonmid_files")
  SLOT_MID_FILE_COUNTS+=("$mid_files")
  SLOT_TOTAL_FILE_COUNTS+=("$(( nonmid_files + mid_files ))")
  SLOT_DIR_COUNTS+=("$mid_dirs")
}

# ------------------------------------------------------------------------------
# ディスク容量レポート文字列の取得
# ------------------------------------------------------------------------------
capture_disk_usage() {
  local label="$1"
  local df_out=""
  local du_out=""
  local du_rc=0

  df_out="$(df -hP -- "$BASE_DIR" 2>&1)" || true
  # -D はコマンドライン引数のシンボリックリンクだけを辿る。
  # 付けないと、ベース自体がリンクのとき使用量はリンク自身の 0 バイトになる。
  du_out="$(du -sh -D -- "$BASE_DIR" 2>/dev/null)" || du_rc=$?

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
# 端末上の表示幅 (ASCII は 1、日本語などは 2 として数える) を DISPLAY_WIDTH に設定
# bash の printf の %-*s はバイト数で詰めるため、日本語を含むと列がずれる。
# ------------------------------------------------------------------------------
display_width() {
  # ロケールに依存しないよう UTF-8 のバイト列として数える (LANG=C で実行しても
  # 日本語 1 文字を 3 バイト = 6 桁と数えて表がずれないようにする)。
  # 先頭バイト 0xC0-0xDF (2 バイト文字) は 1 桁、0xE0 以上 (3 バイト以上、日本語など) は 2 桁。
  local LC_ALL=C
  local s="$1"
  local non_ascii="${s//[[:ascii:]]/}"
  local wide="${non_ascii//[$'\x80'-$'\xdf']/}"
  local narrow="${non_ascii//[$'\x80'-$'\xbf'$'\xe0'-$'\xff']/}"
  DISPLAY_WIDTH=$(( ${#s} - ${#non_ascii} + ${#narrow} + 2 * ${#wide} ))
}

# 表示幅 width まで空白で埋めて出力する
print_padded() {
  local s="$1"
  local width="$2"
  display_width "$s"
  printf '%s' "$s"
  repeat_char ' ' $(( width - DISPLAY_WIDTH ))
}

# ------------------------------------------------------------------------------
# サービス別集計テキスト生成 (画面・ファイル共通)
# ------------------------------------------------------------------------------
format_service_summary() {
  local i
  local total_files=0 total_nonmid=0 total_mid=0 total_dirs=0
  local status_note=""
  local path_col_w=36

  for (( i = 0; i < ${#SLOT_PATHS[@]}; i++ )); do
    display_width "${SLOT_PATHS[i]}"
    if (( DISPLAY_WIDTH > path_col_w )); then
      path_col_w=$DISPLAY_WIDTH
    fi
  done

  print_padded "対象ディレクトリ" "$path_col_w"
  printf '  %s  %s  %s  %s\n' \
    "  ファイル合計" "     (mid以外)" "     (mid配下)" "空ディレクトリ"

  repeat_char '-' $(( path_col_w + 64 ))
  printf '\n'

  for (( i = 0; i < ${#SLOT_PATHS[@]}; i++ )); do
    if (( SLOT_EXISTS[i] == 0 )); then
      status_note=" [ディレクトリなし]"
    else
      status_note=""
    fi

    print_padded "${SLOT_PATHS[i]}" "$path_col_w"
    printf '  %11d 件  %11d 件  %11d 件  %11d 件%s\n' \
      "${SLOT_TOTAL_FILE_COUNTS[i]}" \
      "${SLOT_NONMID_FILE_COUNTS[i]}" \
      "${SLOT_MID_FILE_COUNTS[i]}" \
      "${SLOT_DIR_COUNTS[i]}" \
      "$status_note"

    total_files=$(( total_files + SLOT_TOTAL_FILE_COUNTS[i] ))
    total_nonmid=$(( total_nonmid + SLOT_NONMID_FILE_COUNTS[i] ))
    total_mid=$(( total_mid + SLOT_MID_FILE_COUNTS[i] ))
    total_dirs=$(( total_dirs + SLOT_DIR_COUNTS[i] ))
  done

  repeat_char '-' $(( path_col_w + 64 ))
  printf '\n'

  print_padded "合計" "$path_col_w"
  printf '  %11d 件  %11d 件  %11d 件  %11d 件\n' \
    "$total_files" "$total_nonmid" "$total_mid" "$total_dirs"
  # 列の意味を補足する (Excel 変換は「空ディレクトリ」を含む行を見出しとして読み飛ばす)
  printf '%s\n' "  ※ ファイル件数には削除対象のシンボリックリンク (current を除く) を含みます。"
  printf '%s\n' "  ※ 空ディレクトリは mid 配下だけが対象で、削除により空になるもの、または元から空で本日更新されていないものです。"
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
# collect_size_inventory の集計を行う awk プログラム (改行区切りのレコード用)。
# 1 件は 2 行: 「種別 TAB サイズ TAB 深さ TAB 更新日時 TAB パス」と「リンク先」。
# 出力は bash 版のループと同じ E 行。集計値は stats ファイルへ
#   S TAB スロット番号 TAB バイト TAB ファイル数 TAB ディレクトリ数 TAB リンク数 TAB その他
#   W TAB スキップしたパス / C TAB 出力行数
# を書く。gawk と mawk の両方で動くよう POSIX の機能だけを使い、数値は %.0f で出す
# (mawk の %d は 32bit を超えると桁あふれするため)。
# ------------------------------------------------------------------------------
readonly INVENTORY_AWK_PROGRAM='
function esc(v,    out, c, i, n) {
  if (v !~ /[\\\t\r]/) return v
  out = ""
  n = length(v)
  for (i = 1; i <= n; i++) {
    c = substr(v, i, 1)
    if (c == "\\") out = out "\\\\"
    else if (c == "\t") out = out "\\t"
    else if (c == "\r") out = out "\\r"
    else out = out c
  }
  return out
}
BEGIN {
  stats = ENVIRON["INV_STATS"]
  nslot = split(slot_keys, keys, " ")
  for (i = 1; i <= nslot; i++) {
    slot_of[keys[i]] = i - 1
    sb[i - 1] = 0; sf[i - 1] = 0; sd[i - 1] = 0; sl[i - 1] = 0; so[i - 1] = 0
  }
  use_depth = (max_depth != "")
  maxd = max_depth + 0
  emitted = 0
  count = 0
}
{
  rec = $0
  if ((getline ltarget) <= 0) ltarget = ""
  count++
  if (count % 200000 == 0) {
    printf "[進捗] ファイルとシンボリックリンクのサイズを集計中: %d / %d 件\n", count, total > "/dev/stderr"
  }
  ftype = substr(rec, 1, 1)
  rest = substr(rec, 3)
  p = index(rest, "\t"); fsize = (p ? substr(rest, 1, p - 1) : rest); rest = (p ? substr(rest, p + 1) : rest)
  p = index(rest, "\t"); fdepth = (p ? substr(rest, 1, p - 1) : rest); rest = (p ? substr(rest, p + 1) : rest)
  p = index(rest, "\t"); fmtime = (p ? substr(rest, 1, p - 1) : rest); fpath = (p ? substr(rest, p + 1) : rest)
  p = index(fmtime, "."); if (p) fmtime = substr(fmtime, 1, p - 1)

  if (fpath == "" || fsize == "" || fsize ~ /[^0-9]/ || fdepth == "" || fdepth ~ /[^0-9]/) {
    printf "W\t%s\n", fpath > stats
    next
  }
  depth = fdepth + 0
  if (ftype == "d") { kind = "D"; aggregate = sprintf("%.0f", agg[fpath] + 0); contrib = agg[fpath] + 0; delete agg[fpath] }
  else if (ftype == "f") { kind = "F"; aggregate = fsize; contrib = fsize + 0 }
  else if (ftype == "l") { kind = "L"; aggregate = fsize; contrib = fsize + 0 }
  else { kind = "O"; aggregate = fsize; contrib = 0 }

  if (depth > 0) {
    parent = fpath
    if (match(fpath, /\/[^\/]*$/)) parent = substr(fpath, 1, RSTART - 1)
    if (parent == "") parent = "/"
    agg[parent] += contrib
  }

  etier = "-"; eservice = "-"; slot = ""
  if (depth >= 3) {
    rel = substr(fpath, base_len + 2)
    p = index(rel, "/")
    if (p) { top = substr(rel, 1, p - 1); rest_rel = substr(rel, p + 1) } else { top = rel; rest_rel = rel }
    if (substr(rest_rel, 1, 5) == "logs/") {
      svc = substr(rest_rel, 6)
      p = index(svc, "/"); if (p) svc = substr(svc, 1, p - 1)
      key = top "/" svc
      if (key in slot_of) {
        slot = slot_of[key]
        etier = top; eservice = svc
        if (depth == 3) sb[slot] = contrib
      }
    }
  }

  if (use_depth && depth > maxd) next

  printf "E\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\n", etier, eservice, kind, esc(fpath), (ltarget == "" ? "" : esc(ltarget)), fsize, aggregate, fmtime, fdepth
  emitted++
  if (slot != "") {
    if (kind == "F") sf[slot]++
    else if (kind == "D") sd[slot]++
    else if (kind == "L") sl[slot]++
    else so[slot]++
  }
}
END {
  for (i = 0; i < nslot; i++) {
    printf "S\t%d\t%.0f\t%d\t%d\t%d\t%d\n", i, sb[i], sf[i], sd[i], sl[i], so[i] > stats
  }
  printf "C\t%d\n", emitted > stats
}
'

# collect_size_inventory のスロット順 (TIERS x ECS_SERVICES) を空白区切りで返す
slot_key_list() {
  local tier service out=""
  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      out+="${out:+ }${tier}/${service}"
    done
  done
  printf '%s' "$out"
}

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
# ベースディレクトリ配下の構造と見かけサイズを収集する (シンボリックリンクは辿らない)
# ディレクトリサイズは、配下のファイルとシンボリックリンクの見かけバイト数 (%s) の合計。
# ディレクトリ自身のメタデータサイズは合計に含めない (coreutils の du の版差に依存しない)。
#
# find -depth (子が親より先) で 1 回だけ全深度を走査し、子の合計を親へ積み上げる。
# 深さ制限は構造一覧の行だけに効き、サイズは常に全深度から求める。
# 構造行は「パスの / を \x01 に置き換えたキー」で並べ替え、親の直後に子が続く順にする
# (単純なバイト順だと app.log や app-old が app と app/x の間に入る)。
# ------------------------------------------------------------------------------
collect_size_inventory() {
  # 件数に比例する処理なので C ロケールにする (base_len もバイト数で数え、
  # ${fpath:base_len+1} の切り出しと単位をそろえる)
  local LC_ALL=C
  INV_SERVICE_ROWS=()
  INV_SERVICE_ROWS_HUMAN=()
  INV_ENTRY_COUNT=0
  INV_ROWS_FILE="${WORK_DIR}/inventory.sorted"

  local base_prefix="${BASE_DIR%/}"
  local base_len=${#base_prefix}
  local raw="${WORK_DIR}/inventory.0"
  local rows="${WORK_DIR}/inventory.rows"
  # 1 件につき 2 つの NUL 区切りフィールド: 「種別 TAB サイズ TAB 深さ TAB 更新日時 TAB パス」と「リンク先」
  local fmt='%y\t%s\t%d\t%TY-%Tm-%Td %TH:%TM:%TS\t%p\0%l\0'

  local -A slot_of=()
  local -a slot_tier=() slot_service=() slot_prefix=() slot_bytes=()
  local -a slot_files=() slot_dirs=() slot_links=() slot_others=()
  local tier service slot_count=0
  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      slot_of["${tier}/${service}"]=$slot_count
      slot_tier[slot_count]="$tier"
      slot_service[slot_count]="$service"
      slot_prefix[slot_count]="${base_prefix}/${tier}/logs/${service}"
      slot_bytes[slot_count]=0
      slot_files[slot_count]=0
      slot_dirs[slot_count]=0
      slot_links[slot_count]=0
      slot_others[slot_count]=0
      slot_count=$(( slot_count + 1 ))
    done
  done

  progress "$(printf 'ディレクトリ構造の取得を開始します (深さ: %s)。' "${INVENTORY_MAX_DEPTH:-無制限}")"
  local find_rc=0
  run_with_record_progress "$raw" 2 'ディレクトリ構造を取得中' \
    env LC_ALL="$ORIGINAL_LC_ALL" find -H "$BASE_DIR" -depth -printf "$fmt" || find_rc=$?
  if (( find_rc != 0 )); then
    warn "ディレクトリ構造の取得中にエラーが発生しました (exit=${find_rc}): ${BASE_DIR}"
  fi

  local total_entries=0
  if [[ -s "$raw" ]]; then
    total_entries=$(( $(tr -cd '\0' < "$raw" | wc -c) / 2 ))
  fi
  progress "$(printf 'ディレクトリ構造の取得が完了しました: %d 件。ファイルとシンボリックリンクのサイズを集計します。' "$total_entries")"
  prepare_records "$raw"

  local count=0 emitted=0
  local max_depth="$INVENTORY_MAX_DEPTH"
  local slot

  if [[ "$RECORDS_DELIM" == $'\n' ]] && command -v awk > /dev/null 2>&1; then
    # 名前に改行が無い通常の場合は awk で集計する (5 万件で bash の約 3.7 秒が約 0.2 秒)。
    # 結果は bash 版と同じ行になる。集計値と警告は別ファイルで受け取る。
    local stats="${WORK_DIR}/inventory.stats"
    local stat_line stat_kind stat_rest stat_a stat_b stat_c stat_d stat_e stat_f
    # パスは -v だと \ が解釈されるため環境変数で渡す
    if ! INV_STATS="$stats" LC_ALL=C awk -v base_len="$base_len" -v max_depth="$max_depth" \
      -v slot_keys="$(slot_key_list)" -v total="$total_entries" \
      "$INVENTORY_AWK_PROGRAM" "$RECORDS_FILE" > "$rows"; then
      err "ディレクトリ構造の集計 (awk) に失敗しました"
      exit 1
    fi
    while IFS= read -r stat_line; do
      stat_kind="${stat_line%%$'\t'*}"
      stat_rest="${stat_line#*$'\t'}"
      case "$stat_kind" in
        S)
          IFS=$'\t' read -r stat_a stat_b stat_c stat_d stat_e stat_f <<< "$stat_rest"
          slot_bytes[stat_a]=$stat_b
          slot_files[stat_a]=$stat_c
          slot_dirs[stat_a]=$stat_d
          slot_links[stat_a]=$stat_e
          slot_others[stat_a]=$stat_f
          ;;
        C) emitted=$stat_rest ;;
        W) warn "サイズ値が不正なためインベントリからスキップしました: ${stat_rest:-"(空)"}" ;;
      esac
    done < "$stats"
  else
    local -A agg=()
    local rec ltarget ftype rest fsize fdepth fmtime fpath parent
    local kind aggregate contrib etier eservice epath elink rel top rest_rel svc_name
    local start_seconds=$SECONDS last_progress=$SECONDS

    while IFS= read -r -d "$RECORDS_DELIM" rec && IFS= read -r -d "$RECORDS_DELIM" ltarget; do
      count=$(( count + 1 ))
      if (( (count & 4095) == 0 && SECONDS - last_progress >= PROGRESS_INTERVAL )); then
        progress "$(printf 'ファイルとシンボリックリンクのサイズを集計中: %d / %d 件 (経過 %d 秒)' "$count" "$total_entries" "$(( SECONDS - start_seconds ))")"
        last_progress=$SECONDS
      fi

      # %y は 1 文字。続く数値と日時に TAB は含まれず、パスは最後なので TAB を含んでもよい
      ftype="${rec:0:1}"
      rest="${rec:2}"
      fsize="${rest%%$'\t'*}"
      rest="${rest#*$'\t'}"
      fdepth="${rest%%$'\t'*}"
      rest="${rest#*$'\t'}"
      fmtime="${rest%%$'\t'*}"
      fpath="${rest#*$'\t'}"
      fmtime="${fmtime%%.*}"

      if [[ -z "$fpath" || -z "$fsize" || "$fsize" == *[!0-9]* || -z "$fdepth" || "$fdepth" == *[!0-9]* ]]; then
        warn "サイズ値が不正なためインベントリからスキップしました: ${fpath:-"(空)"}"
        continue
      fi

      # contrib は親ディレクトリのサイズへ足す値。ファイルとリンクは自身のサイズ、
      # ディレクトリは配下の合計。FIFO などその他は足さない。
      case "$ftype" in
        d) kind='D'; aggregate="${agg["$fpath"]:-0}"; contrib="$aggregate" ;;
        f) kind='F'; aggregate="$fsize"; contrib="$fsize" ;;
        l) kind='L'; aggregate="$fsize"; contrib="$fsize" ;;
        *) kind='O'; aggregate="$fsize"; contrib=0 ;;
      esac
      if (( fdepth > 0 )); then
        parent="${fpath%/*}"
        if [[ -z "$parent" ]]; then
          parent="/"
        fi
        agg["$parent"]=$(( ${agg["$parent"]:-0} + contrib ))
      fi

      # 所属する ECS サービス (<base>/<tier>/logs/<service>/...) を判定する
      etier='-'
      eservice='-'
      slot=''
      if (( fdepth >= 3 )); then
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
            if (( fdepth == 3 )); then
              slot_bytes[slot]=$contrib
            fi
          fi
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

      if [[ -n "$slot" ]]; then
        case "$kind" in
          F) slot_files[slot]=$(( slot_files[slot] + 1 )) ;;
          D) slot_dirs[slot]=$(( slot_dirs[slot] + 1 )) ;;
          L) slot_links[slot]=$(( slot_links[slot] + 1 )) ;;
          *) slot_others[slot]=$(( slot_others[slot] + 1 )) ;;
        esac
      fi
    done < "$RECORDS_FILE" > "$rows"
  fi
  INV_ENTRY_COUNT=$emitted

  # サービス別の行
  local i exists_flag bytes status_text row human prefix_escaped
  for (( i = 0; i < slot_count; i++ )); do
    if [[ -d "${slot_prefix[i]}" ]]; then
      exists_flag=1
      bytes="${slot_bytes[i]}"
      status_text='存在'
    else
      exists_flag=0
      bytes=0
      status_text='なし'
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
      "${slot_files[i]}" "${slot_dirs[i]}" "${slot_links[i]}" "${slot_others[i]}" "${slot_prefix[i]}"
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
  progress 'ディレクトリ構造の並べ替えが完了しました。'
}

# ------------------------------------------------------------------------------
# 削除対象一覧ファイル出力 (上書き)
# ------------------------------------------------------------------------------
write_initial_report_file() {
  local disk_before="$1"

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
    printf '削除対象ファイル総数    : %d 件\n' "${#ALL_DEL_FILES[@]}"
    printf '削除対象ディレクトリ総数: %d 件\n' "${#ALL_DEL_DIRS[@]}"
    printf 'スキャン警告件数        : %d\n' "$SCAN_WARNINGS"
    printf '\n'

    if (( ${#WARN_MESSAGES[@]} > 0 )); then
      printf '%s\n' "[スキャン警告詳細]"
      local wmsg
      for wmsg in "${WARN_MESSAGES[@]}"; do
        printf '  %s\n' "$wmsg"
      done
      printf '\n'
    fi

    printf '%s\n' "[検出された current シンボリックリンク (除外対象)]"
    if (( ${#CURRENT_LINK_RECORDS[@]} > 0 )); then
      local rec
      for rec in "${CURRENT_LINK_RECORDS[@]}"; do
        printf '  %s\n' "$rec"
      done
    else
      printf '%s\n' "  (検出されませんでした)"
    fi
    printf '\n'

    if (( ${#PROTECTION_NOTES[@]} > 0 )); then
      printf '%s\n' "[保護範囲の注意]"
      local pnote
      for pnote in "${PROTECTION_NOTES[@]}"; do
        printf '  %s\n' "$pnote"
      done
      printf '\n'
    fi

    printf '%s\n' "[サービス別 削除対象件数]"
    format_service_summary
    printf '\n'

    printf '%s\n' "$disk_before"
    printf '\n'

    printf '[削除対象ファイル一覧 (フルパス) : %d 件]\n' "${#ALL_DEL_FILES[@]}"
    if (( ${#ALL_DEL_FILES[@]} > 0 )); then
      printf '%s\0' "${ALL_DEL_FILES[@]}" | LC_ALL=C sort -z | tr '\0' '\n'
    else
      printf '%s\n' "(なし)"
    fi
    printf '\n'

    printf '[削除対象ディレクトリ一覧 (フルパス) : %d 件]\n' "${#ALL_DEL_DIRS[@]}"
    if (( ${#ALL_DEL_DIRS[@]} > 0 )); then
      printf '%s\0' "${ALL_DEL_DIRS[@]}" | LC_ALL=C sort -z | tr '\0' '\n'
    else
      printf '%s\n' "(なし)"
    fi
    printf '\n'

    printf '%s\n' "$SEPARATOR_LINE"
    printf '%s\n' "[ディレクトリ構造・ファイルサイズ・ディレクトリサイズ]"
    printf '%s\n' "$SEPARATOR_LINE"
    printf '%s\n' "取得時点            : 削除実行前"
    printf '%s\n' "サイズの定義        : ファイルとシンボリックリンクの見かけバイト数 (リンク先は辿らない。ディレクトリ自身のメタデータサイズは合計に含めない)"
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
  } > "$OUTPUT_FILE"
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
  local result_file="$1"
  local rec
  DELETE_OUTCOME=()
  prepare_records "$result_file"
  while IFS= read -r -d "$RECORDS_DELIM" rec; do
    DELETE_OUTCOME["${rec#*$'\t'}"]="${rec%%$'\t'*}"
  done < "$RECORDS_FILE"
}
declare -A DELETE_OUTCOME=()

# ------------------------------------------------------------------------------
# ファイルをまとめて削除する
# 直前に存在と更新日時を確かめる。スキャン後に本日更新されたものは削除しない。
# find -delete は失敗したパスだけ記号付きで出力する (成功は出力しない)。
# ------------------------------------------------------------------------------
delete_file_chunk() {
  local -a present=()
  local f code xrc=0
  for f in "$@"; do
    if [[ -e "$f" || -L "$f" ]]; then
      present+=("$f")
    else
      record_delete_issue 'F' 'スキップ' "$f" '既に存在しません'
      DEL_FILES_SKIPPED=$(( DEL_FILES_SKIPPED + 1 ))
    fi
  done
  if (( ${#present[@]} == 0 )); then
    return 0
  fi

  local result_file="${WORK_DIR}/delete_files.result"
  local fresh_ref="@$(( TODAY_EPOCH - 1 )).999999999"
  # 絶対パスなので find の式と取り違えない。-P でリンクは辿らずリンク自体を消す。
  # shellcheck disable=SC2016
  printf '%s\0' "${present[@]}" |
    xargs -0 -r sh -c 'ref=$1; shift; exec find -P "$@" -maxdepth 0 \( -type d -printf "X\t%p\0" \) -o \( -newermt "$ref" -printf "N\t%p\0" \) -o -delete -o -printf "F\t%p\0"' sh "$fresh_ref" \
    > "$result_file" || xrc=$?
  read_delete_outcomes "$result_file"

  for f in "${present[@]}"; do
    code="${DELETE_OUTCOME["$f"]-}"
    case "$code" in
      N)
        record_delete_issue 'F' 'スキップ' "$f" 'スキャン後に更新されたため削除しませんでした (本日更新)'
        DEL_FILES_SKIPPED=$(( DEL_FILES_SKIPPED + 1 ))
        ;;
      X)
        record_delete_issue 'F' 'スキップ' "$f" 'ディレクトリに置き換わっていたため削除しませんでした'
        DEL_FILES_SKIPPED=$(( DEL_FILES_SKIPPED + 1 ))
        ;;
      F)
        record_delete_issue 'F' '失敗' "$f" '削除できませんでした (権限などを確認してください)'
        DEL_FILES_FAILED=$(( DEL_FILES_FAILED + 1 ))
        ;;
      *)
        if [[ -e "$f" || -L "$f" ]]; then
          record_delete_issue 'F' '失敗' "$f" "削除後も残っています (xargs/find 終了コード ${xrc})"
          DEL_FILES_FAILED=$(( DEL_FILES_FAILED + 1 ))
        else
          DEL_FILES_DELETED=$(( DEL_FILES_DELETED + 1 ))
        fi
        ;;
    esac
  done
}

# ------------------------------------------------------------------------------
# 空ディレクトリをまとめて削除する (渡す順は深い階層から親の順)
# 空でなくなったものは残してスキップにする (配下の削除失敗も含む)。
# ------------------------------------------------------------------------------
delete_dir_chunk() {
  local -a present=()
  local d code xrc=0
  for d in "$@"; do
    if [[ -e "$d" || -L "$d" ]]; then
      present+=("$d")
    else
      record_delete_issue 'D' 'スキップ' "$d" '既に存在しません'
      DEL_DIRS_SKIPPED=$(( DEL_DIRS_SKIPPED + 1 ))
    fi
  done
  if (( ${#present[@]} == 0 )); then
    return 0
  fi

  local result_file="${WORK_DIR}/delete_dirs.result"
  # shellcheck disable=SC2016
  printf '%s\0' "${present[@]}" |
    xargs -0 -r sh -c 'exec find -P "$@" -maxdepth 0 \( ! -type d -printf "X\t%p\0" \) -o \( ! -empty -printf "E\t%p\0" \) -o -delete -o -printf "F\t%p\0"' sh \
    > "$result_file" || xrc=$?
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
        if [[ -e "$d" || -L "$d" ]]; then
          record_delete_issue 'D' '失敗' "$d" "削除後も残っています (xargs/find 終了コード ${xrc})"
          DEL_DIRS_FAILED=$(( DEL_DIRS_FAILED + 1 ))
        else
          DEL_DIRS_DELETED=$(( DEL_DIRS_DELETED + 1 ))
        fi
        ;;
    esac
  done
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
# 削除実行
# ------------------------------------------------------------------------------
execute_deletion() {
  DELETION_STARTED=1
  local total_files=${#ALL_DEL_FILES[@]}
  local total_dirs=${#ALL_DEL_DIRS[@]}
  local i done_count start_seconds=$SECONDS last_progress=$SECONDS

  # 1. 対象ファイルの削除
  if (( total_files > 0 )); then
    progress "$(printf 'ファイルを削除しています: %d 件' "$total_files")"
    for (( i = 0; i < total_files; i += DELETE_CHUNK_SIZE )); do
      delete_file_chunk "${ALL_DEL_FILES[@]:i:DELETE_CHUNK_SIZE}"
      done_count=$(( i + DELETE_CHUNK_SIZE < total_files ? i + DELETE_CHUNK_SIZE : total_files ))
      if (( SECONDS - last_progress >= PROGRESS_INTERVAL )); then
        progress "$(printf 'ファイルを削除中: %d / %d 件 (経過 %d 秒)' "$done_count" "$total_files" "$(( SECONDS - start_seconds ))")"
        last_progress=$SECONDS
      fi
    done
  fi

  # 2. 空ディレクトリの削除 (ALL_DEL_DIRS は -depth 順のため深い階層から親の順)
  if (( total_dirs > 0 )); then
    progress "$(printf '空ディレクトリを削除しています: %d 件' "$total_dirs")"
    for (( i = 0; i < total_dirs; i += DELETE_CHUNK_SIZE )); do
      delete_dir_chunk "${ALL_DEL_DIRS[@]:i:DELETE_CHUNK_SIZE}"
      done_count=$(( i + DELETE_CHUNK_SIZE < total_dirs ? i + DELETE_CHUNK_SIZE : total_dirs ))
      if (( SECONDS - last_progress >= PROGRESS_INTERVAL )); then
        progress "$(printf '空ディレクトリを削除中: %d / %d 件 (経過 %d 秒)' "$done_count" "$total_dirs" "$(( SECONDS - start_seconds ))")"
        last_progress=$SECONDS
      fi
    done
  fi

  local finish_ts disk_after status_text
  finish_ts="$(date '+%Y-%m-%d %H:%M:%S %Z')"
  progress '削除後のディスク容量を取得中です。'
  disk_after="$(capture_disk_usage "削除後のディスク容量")"
  status_text="$(deletion_status_text)"

  # 出力ファイルへ削除結果と削除後ディスク容量を追記
  {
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
  } >> "$OUTPUT_FILE"
  RESULT_WRITTEN=1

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
  printf '削除後のディスク容量を以下のファイルに追記しました:\n'
  printf '  %s\n' "$OUTPUT_FILE"

  if (( DEL_FILES_FAILED > 0 || DEL_DIRS_FAILED > 0 )); then
    err "一部のファイルまたはディレクトリの削除に失敗しました (ファイル失敗: ${DEL_FILES_FAILED}, ディレクトリ失敗: ${DEL_DIRS_FAILED})。"
    return 1
  fi

  return 0
}

# ------------------------------------------------------------------------------
# 削除前に終わるときの [削除実行結果] を追記する
# ------------------------------------------------------------------------------
append_result_status() {
  local status="$1"
  {
    printf '\n'
    printf '%s\n' "$SEPARATOR_LINE"
    printf '%s\n' "[削除実行結果]"
    printf 'ステータス: %s\n' "$status"
  } >> "$OUTPUT_FILE"
  RESULT_WRITTEN=1
}

# ------------------------------------------------------------------------------
# レポート出力のみ: 削除せず、未実行である旨を同一テキストへ追記する
# ------------------------------------------------------------------------------
finish_report_only() {
  printf '\n'
  if (( ${#ALL_DEL_FILES[@]} == 0 && ${#ALL_DEL_DIRS[@]} == 0 )); then
    printf '%s\n' "削除対象のファイルおよびディレクトリはありません。"
  fi
  printf '%s\n' "レポート出力のみのため、削除は実行しませんでした。ファイルおよびディレクトリは削除されていません。"
  append_result_status "レポート出力のみ (削除未実行)"
}

# ------------------------------------------------------------------------------
# 同じベースディレクトリへの同時実行ロック
# 優先: /var/lock (書き込み可能なとき)。次点: 出力先ディレクトリ。
# flock があれば flock -n。無ければ mkdir によるロック (古い PID なら回収する)。
# ------------------------------------------------------------------------------
release_run_lock() {
  if [[ -n "${LOCK_FD:-}" ]]; then
    exec {LOCK_FD}>&- || true
    LOCK_FD=""
  fi
  if [[ -n "${LOCK_DIR:-}" && -d "$LOCK_DIR" ]]; then
    rm -f -- "${LOCK_DIR}/pid"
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

acquire_run_lock() {
  local hash candidate
  hash="$(base_dir_lock_hash)"
  if [[ -d /var/lock && -w /var/lock ]]; then
    candidate="/var/lock/cleanup_logs.${hash}.lock"
  else
    candidate="${OUTPUT_DIR%/}/.cleanup_logs.${hash}.lock"
  fi
  LOCK_FILE="$candidate"

  # /var/lock が誰でも書ける環境もある。シンボリックリンクを辿って別のファイルを
  # 開かないよう拒否し、開くときも切り詰めない (追記モード)。
  if [[ -L "$LOCK_FILE" ]]; then
    err "ロックファイルがシンボリックリンクのため使用できません: ${LOCK_FILE}"
    exit 1
  fi

  if command -v flock >/dev/null 2>&1; then
    if ! : >> "$LOCK_FILE"; then
      err "ロックファイルを作成できません: ${LOCK_FILE}"
      exit 1
    fi
    exec {LOCK_FD}>>"$LOCK_FILE"
    if ! flock -n "$LOCK_FD"; then
      err "同じベースディレクトリに対する別の実行が進行中です。終了を待つか、ロックファイルを確認してください: ${LOCK_FILE}"
      exec {LOCK_FD}>&- || true
      LOCK_FD=""
      exit 1
    fi
    protect_lock_path "$LOCK_FILE"
    return 0
  fi

  LOCK_DIR="${LOCK_FILE}.dir"
  if mkdir -- "$LOCK_DIR" 2>/dev/null; then
    printf '%s\n' "$$" > "${LOCK_DIR}/pid"
    protect_lock_path "${LOCK_DIR}/pid"
    return 0
  fi
  local oldpid=""
  oldpid="$(cat "${LOCK_DIR}/pid" 2>/dev/null || true)"
  if [[ "$oldpid" =~ ^[0-9]+$ ]] && ! kill -0 "$oldpid" 2>/dev/null; then
    rm -f -- "${LOCK_DIR}/pid"
    rmdir -- "$LOCK_DIR" 2>/dev/null || true
    if mkdir -- "$LOCK_DIR" 2>/dev/null; then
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
on_exit() {
  if [[ -n "${BG_PID:-}" ]]; then
    kill "$BG_PID" 2>/dev/null || true
    wait "$BG_PID" 2>/dev/null || true
    BG_PID=""
  fi
  release_run_lock
  if [[ -n "${WORK_DIR:-}" && -d "$WORK_DIR" ]]; then
    rm -rf -- "$WORK_DIR" || true
  fi
}

# Ctrl+C などで止まったとき、レポートに中断を記録する (削除の途中かどうかを分ける)
on_signal() {
  local sig="$1"
  local code="$2"
  trap - INT TERM HUP
  if [[ -n "${BG_PID:-}" ]]; then
    kill "$BG_PID" 2>/dev/null || true
  fi
  if (( REPORT_WRITTEN == 1 && RESULT_WRITTEN == 0 )); then
    {
      printf '\n'
      printf '%s\n' "$SEPARATOR_LINE"
      printf '%s\n' "[削除実行結果]"
      if (( DELETION_STARTED == 1 )); then
        printf 'ステータス: 中断 (削除の途中でシグナル %s を受信しました。一部のファイルまたはディレクトリは削除済みです)\n' "$sig"
        printf '中断日時                : %s\n' "$(date '+%Y-%m-%d %H:%M:%S %Z')"
        printf '削除済みファイル数      : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
          "$DEL_FILES_DELETED" "$DEL_FILES_SKIPPED" "$DEL_FILES_FAILED"
        printf '削除済みディレクトリ数  : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
          "$DEL_DIRS_DELETED" "$DEL_DIRS_SKIPPED" "$DEL_DIRS_FAILED"
        if (( ${#DELETE_ISSUE_ROWS[@]} > 0 )); then
          printf '\n%s\n' "[削除失敗・スキップ詳細]"
          printf '%s\n' "${DELETE_ISSUE_ROWS[@]}"
        fi
      else
        printf 'ステータス: 中断 (削除前にシグナル %s を受信しました。削除は実行していません)\n' "$sig"
      fi
    } >> "$OUTPUT_FILE" 2>/dev/null || true
    RESULT_WRITTEN=1
  fi
  printf '\n[WARN] シグナル %s を受信したため終了します。\n' "$sig" >&2
  exit "$code"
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

  # 実行開始時点の日付を固定 (日跨ぎによる基準ズレ防止)
  TODAY_STR="$(date +%Y-%m-%d)"
  TODAY_EPOCH="$(date -d "${TODAY_STR} 00:00:00" +%s)"
  EXEC_TIMESTAMP="$(date '+%Y-%m-%d %H:%M:%S %Z')"

  # 1. すべてのサービスの mid 配下から current シンボリックリンクとリンク先を保護登録
  progress 'current シンボリックリンクを確認しています。'
  collect_all_current_protections
  build_protection_index

  # 2. front / back x 全 ECS サービスをスキャン
  local tier service slot_no=0 slot_total=$(( ${#TIERS[@]} * ${#ECS_SERVICES[@]} ))
  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      slot_no=$(( slot_no + 1 ))
      progress "$(printf '削除対象をスキャンしています (%d/%d): %s/%s' "$slot_no" "$slot_total" "$tier" "$service")"
      scan_service "$tier" "$service"
    done
  done

  # 3. ディレクトリ構造・ファイルサイズ・ディレクトリサイズ・ECSサービス別情報
  collect_size_inventory

  # 4. 削除前のディスク容量取得
  local disk_before
  progress '削除前のディスク容量を取得中です。'
  disk_before="$(capture_disk_usage "削除前のディスク容量")"

  # 5. 削除対象一覧ファイル出力 (同名ファイルがある場合は上書き)
  progress 'レポートを書き出しています。'
  write_initial_report_file "$disk_before"

  # 6. 画面表示 (サービス別件数・current除外・削除前ディスク容量・ファイル出力通知)
  display_summary_before_prompt "$disk_before"

  # 6b. レポート出力のみ。確認プロンプトも削除も行わない
  if (( REPORT_ONLY == 1 )); then
    finish_report_only
    exit 0
  fi

  # 7. 削除対象が 0 件の場合
  if (( ${#ALL_DEL_FILES[@]} == 0 && ${#ALL_DEL_DIRS[@]} == 0 )); then
    printf '\n%s\n' "削除対象のファイルおよびディレクトリはありません。削除処理をスキップします。"
    append_result_status "削除対象なしのため削除処理スキップ"
    exit 0
  fi

  # 8. ユーザーへ削除実行確認
  printf '\n'
  local answer=""
  printf '削除対象ファイル (%d 件) およびディレクトリ (%d 件) を削除しますか？ [y/N]: ' \
    "${#ALL_DEL_FILES[@]}" "${#ALL_DEL_DIRS[@]}"
  if ! read -r answer; then
    answer=""
  fi

  case "$answer" in
    y|Y|yes|YES|Yes)
      printf '\n%s\n' "削除処理を開始します..."
      execute_deletion
      ;;
    *)
      printf '\n%s\n' "削除をキャンセルしました。ファイルおよびディレクトリは削除されていません。"
      append_result_status "ユーザー確認によりキャンセル (削除未実行)"
      exit 0
      ;;
  esac
}

main "$@"
