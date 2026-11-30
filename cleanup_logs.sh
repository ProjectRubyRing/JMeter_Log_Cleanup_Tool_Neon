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

# ------------------------------------------------------------------------------
# スクリプト自身のパス解決
# ------------------------------------------------------------------------------
SCRIPT_REAL_PATH="$(readlink -f -- "${BASH_SOURCE[0]}")"
SCRIPT_DIR="$(dirname -- "$SCRIPT_REAL_PATH")"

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

# current シンボリックリンクおよび保護対象パス (物理パスで保持)
declare -A PROTECTED_EXACT=()
declare -a PROTECTED_TREES=()
declare -a CURRENT_LINK_RECORDS=()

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
# 削除時の失敗・スキップ。KIND, 状態, パスをタブ区切りで保持する
declare -a DELETE_ISSUE_ROWS=()

# ディレクトリ構造・サイズ一覧 (レポート内 TSV。削除実行前のスナップショット)
declare -a INV_SERVICE_ROWS=()
declare -a INV_ENTRY_ROWS=()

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
  スキャン警告、削除の失敗、スキップがあった場合は、そのパスも同じテキストへ書き出します。
  current が mid の外を守る場合は [保護範囲の注意] を書きます。
  ベースディレクトリ、サービスディレクトリ、mid 全体を守る場合はスキャン警告にします。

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
}

# ------------------------------------------------------------------------------
# 物理パスが保護対象か判定 (0: 保護対象, 1: 保護対象外)
# ------------------------------------------------------------------------------
is_protected_real_path() {
  local p_real="$1"

  if [[ -n "${PROTECTED_EXACT["$p_real"]+x}" ]]; then
    return 0
  fi

  local tree
  for tree in "${PROTECTED_TREES[@]}"; do
    if [[ "$tree" == "/" ]]; then
      return 0
    fi
    if [[ "$p_real" == "$tree" || "$p_real" == "$tree/"* ]]; then
      return 0
    fi
  done

  return 1
}

# ------------------------------------------------------------------------------
# ディレクトリが、スキャン後に作られるレポートまたはスクリプト本体の親か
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
    for candidate in "$OUTPUT_FILE" "$OUTPUT_FILE_REAL_PATH" "$SCRIPT_REAL_PATH"; do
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
  parent_dir="$(dirname -- "$entry_path")"
  base_name="$(basename -- "$entry_path")"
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

      if [[ "$raw_target" == /* ]]; then
        cur_path="$raw_target"
      else
        cur_path="$(dirname -- "$cur_path")/${raw_target}"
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
# 1サービス分のスキャン (non-mid + mid)
# ------------------------------------------------------------------------------
scan_service() {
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

  local nonmid_files=0
  local mid_files=0
  local mid_dirs=0

  # --------------------------------------------------------------------------
  # 1. mid 配下を除いた、本日更新されていないすべてのファイル群
  # --------------------------------------------------------------------------
  local -a nonmid_find_cmd=(find -H "$service_dir")
  if [[ -d "$mid_dir" ]]; then
    local mid_glob
    mid_glob="$(escape_find_pattern "$mid_dir")"
    nonmid_find_cmd+=(-path "$mid_glob" -prune -o)
  fi
  nonmid_find_cmd+=(\( -type f -o -type l \) -printf '%y\t%T@\t%p\0')

  local record ftype rest fmtime fpath mtime_sec p_real
  local find_pid find_rc

  while IFS= read -r -d '' record; do
    ftype="${record%%$'\t'*}"
    rest="${record#*$'\t'}"
    fmtime="${rest%%$'\t'*}"
    fpath="${rest#*$'\t'}"

    # サービスディレクトリ配下の物理パスに変換して保護対象チェック
    p_real="${service_dir_real%/}${fpath#"$service_dir"}"
    if is_protected_real_path "$p_real"; then
      continue
    fi

    mtime_sec="${fmtime%%[.,]*}"
    if (( mtime_sec < TODAY_EPOCH )); then
      ALL_DEL_FILES+=("$fpath")
      nonmid_files=$(( nonmid_files + 1 ))
    fi
  done < <(LC_NUMERIC=C "${nonmid_find_cmd[@]}")
  find_pid=$!
  find_rc=0
  wait "$find_pid" || find_rc=$?
  if (( find_rc != 0 )); then
    warn "ログ検索中にエラーが発生しました (exit=${find_rc}): ${service_dir}"
  fi

  # --------------------------------------------------------------------------
  # 2. mid 配下の対象ファイルおよび空となるディレクトリ (ボトムアップ判定)
  # --------------------------------------------------------------------------
  if [[ -d "$mid_dir" ]]; then
    local mid_dir_real
    mid_dir_real="$(readlink -f -- "$mid_dir")"

    declare -A dir_kept_count=()
    declare -A dir_del_count=()

    local parent cur_val kept_cnt del_cnt

    # -depth により、必ず子エントリをすべて処理した後に親ディレクトリを処理する
    while IFS= read -r -d '' record; do
      ftype="${record%%$'\t'*}"
      rest="${record#*$'\t'}"
      fmtime="${rest%%$'\t'*}"
      fpath="${rest#*$'\t'}"

      parent="${fpath%/*}"
      if [[ -z "$parent" ]]; then
        parent="/"
      fi
      p_real="${mid_dir_real%/}${fpath#"$mid_dir"}"

      # 保護対象 (current リンク自体、中間リンク、リンク先ディレクトリとその配下すべて)
      if is_protected_real_path "$p_real"; then
        cur_val="${dir_kept_count["$parent"]:-0}"
        dir_kept_count["$parent"]=$(( cur_val + 1 ))
        continue
      fi

      mtime_sec="${fmtime%%[.,]*}"

      case "$ftype" in
        f|l)
          if (( mtime_sec < TODAY_EPOCH )); then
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
          kept_cnt="${dir_kept_count["$fpath"]:-0}"
          del_cnt="${dir_del_count["$fpath"]:-0}"
          # 残存する子要素が 0 であり、かつ「削除対象を含んでいたため空になる」
          # または「もともと空で本日更新されていない」ディレクトリを削除対象とする。
          # レポート出力先とその祖先は、この後ファイルが作られるため残す。
          if (( kept_cnt == 0 )) && { (( del_cnt > 0 )) || (( mtime_sec < TODAY_EPOCH )); }; then
            if directory_holds_saved_file "$fpath" "$p_real"; then
              cur_val="${dir_kept_count["$parent"]:-0}"
              dir_kept_count["$parent"]=$(( cur_val + 1 ))
            else
              ALL_DEL_DIRS+=("$fpath")
              mid_dirs=$(( mid_dirs + 1 ))
              cur_val="${dir_del_count["$parent"]:-0}"
              dir_del_count["$parent"]=$(( cur_val + 1 ))
            fi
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
    done < <(LC_NUMERIC=C find -H "$mid_dir" -mindepth 1 -depth -printf '%y\t%T@\t%p\0')
    find_pid=$!
    find_rc=0
    wait "$find_pid" || find_rc=$?
    if (( find_rc != 0 )); then
      warn "mid 配下のログ検索中にエラーが発生しました (exit=${find_rc}): ${mid_dir}"
    fi

    unset dir_kept_count dir_del_count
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
# サービス別集計テキスト生成 (画面・ファイル共通)
# ------------------------------------------------------------------------------
format_service_summary() {
  local i
  local total_files=0 total_nonmid=0 total_mid=0 total_dirs=0
  local status_note=""
  local path_col_w=36

  for (( i = 0; i < ${#SLOT_PATHS[@]}; i++ )); do
    if (( ${#SLOT_PATHS[i]} > path_col_w )); then
      path_col_w=${#SLOT_PATHS[i]}
    fi
  done

  # 「対象ディレクトリ」は全角8文字 = 表示幅16
  printf '%s' "対象ディレクトリ"
  repeat_char ' ' $(( path_col_w - 16 ))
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

    printf '%-*s  %11d 件  %11d 件  %11d 件  %11d 件%s\n' \
      "$path_col_w" \
      "${SLOT_PATHS[i]}" \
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

  # 「合計」は全角2文字 = 表示幅4
  printf '%s' "合計"
  repeat_char ' ' $(( path_col_w - 4 ))
  printf '  %11d 件  %11d 件  %11d 件  %11d 件\n' \
    "$total_files" "$total_nonmid" "$total_mid" "$total_dirs"
}

# ------------------------------------------------------------------------------
# TSV フィールドのエスケープ (\ -> \\, TAB/LF/CR -> \t \n \r)
# ------------------------------------------------------------------------------
tsv_escape() {
  local s="${1-}"
  s="${s//\\/\\\\}"
  s="${s//$'\t'/\\t}"
  s="${s//$'\n'/\\n}"
  s="${s//$'\r'/\\r}"
  printf '%s' "$s"
}

inventory_escape() {
  INV_ESCAPED="${1-}"
  local special=$'\\\t\n\r'
  [[ "$INV_ESCAPED" == *["$special"]* ]] || return 0
  INV_ESCAPED="${INV_ESCAPED//\\/\\\\}"
  INV_ESCAPED="${INV_ESCAPED//$'\t'/\\t}"
  INV_ESCAPED="${INV_ESCAPED//$'\n'/\\n}"
  INV_ESCAPED="${INV_ESCAPED//$'\r'/\\r}"
}

# ------------------------------------------------------------------------------
# 見かけバイト数の概算表示 (1024 刻み、小数1桁)
# ------------------------------------------------------------------------------
human_bytes() {
  local n="${1:-0}"
  if [[ ! "$n" =~ ^[0-9]+$ ]]; then
    printf '%s' "-"
    return 0
  fi
  local -a units=('B' 'KB' 'MB' 'GB' 'TB' 'PB')
  if (( n < 1024 )); then
    printf '%d B' "$n"
    return 0
  fi
  # 表示する単位で小数1桁に四捨五入する。1024.0 ちょうどになったら繰り上げる。
  local i=0
  local whole="$n"
  local rem=0
  local frac=0
  while (( i < 5 )); do
    rem=$(( whole % 1024 ))
    whole=$(( whole / 1024 ))
    i=$(( i + 1 ))
    frac=$(( (rem * 10 + 512) / 1024 ))
    if (( frac >= 10 )); then
      whole=$(( whole + 1 ))
      frac=0
    fi
    if (( whole >= 1024 && i < 5 )); then
      continue
    fi
    printf '%d.%d %s' "$whole" "$frac" "${units[$i]}"
    return 0
  done
}

# ------------------------------------------------------------------------------
# レコード (0x1e 区切り、第5フィールド以降はパス) を INV_F1..INV_F5 へ分解
# ------------------------------------------------------------------------------
split_inventory_record() {
  local rest="$1"
  local rs=$'\x1e'
  INV_F1="${rest%%"$rs"*}"
  rest="${rest#*"$rs"}"
  INV_F2="${rest%%"$rs"*}"
  rest="${rest#*"$rs"}"
  INV_F3="${rest%%"$rs"*}"
  rest="${rest#*"$rs"}"
  INV_F4="${rest%%"$rs"*}"
  INV_F5="${rest#*"$rs"}"
}

# ------------------------------------------------------------------------------
# BASE_DIR からの深さ (BASE_DIR 自身は 0) を INV_DEPTH に設定
# ------------------------------------------------------------------------------
inventory_set_depth() {
  local path="$1"
  local base="${BASE_DIR%/}"
  local rel="${path#"$base"}"
  rel="${rel#/}"
  if [[ -z "$rel" ]]; then
    INV_DEPTH=0
    return 0
  fi
  local slashes="${rel//[!\/]/}"
  INV_DEPTH=$(( ${#slashes} + 1 ))
}

# ------------------------------------------------------------------------------
# パスが属する ECS サービスを INV_TIER / INV_SERVICE に設定 (該当なしは -)
# ------------------------------------------------------------------------------
inventory_assign_service() {
  local path="$1"
  local base="${BASE_DIR%/}"
  local tier service rel
  INV_TIER='-'
  INV_SERVICE='-'
  rel="${path#"$base"/}"
  tier="${rel%%/*}"
  [[ "$tier" == front || "$tier" == back ]] || return 0
  [[ "$rel" == "$tier/logs/"* ]] || return 0
  rel="${rel#"$tier/logs/"}"
  service="${rel%%/*}"
  case "$service" in
    intra-web|intra-api|sf-api|inter-api)
      INV_TIER="$tier"
      INV_SERVICE="$service"
      ;;
  esac
}

# ------------------------------------------------------------------------------
# ベースディレクトリ配下の構造と見かけサイズを収集する (シンボリックリンクは辿らない)
# ディレクトリサイズは、配下のファイルとシンボリックリンクの見かけバイト数 (%s) の合計。
# ディレクトリ自身のメタデータサイズは合計に含めない。深さ制限時も同じ定義で、
# 構造一覧とは別に全深度を走査して集計する (coreutils の du の版差に依存しない)。
# ------------------------------------------------------------------------------
collect_size_inventory() {
  INV_SERVICE_ROWS=()
  INV_ENTRY_ROWS=()
  INV_SERVICE_ROWS_HUMAN=()

  local base_prefix="${BASE_DIR%/}"
  local rs=$'\x1e'
  local fmt="%y${rs}%s${rs}%TY-%Tm-%Td %TH:%TM:%TS${rs}%l${rs}%p\0"

  declare -A AGG_SIZE=()
  declare -A ENTRY_ROW=()
  declare -a ALL_PATHS=()

  declare -A SVC_FILES=()
  declare -A SVC_DIRS=()
  declare -A SVC_LINKS=()
  declare -A SVC_OTHER=()
  declare -A SVC_EXISTS=()

  local tier service key prefix
  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      key="${tier}/${service}"
      prefix="${base_prefix}/${tier}/logs/${service}"
      SVC_FILES["$key"]=0
      SVC_DIRS["$key"]=0
      SVC_LINKS["$key"]=0
      SVC_OTHER["$key"]=0
      if [[ -d "$prefix" ]]; then
        SVC_EXISTS["$key"]=1
      else
        SVC_EXISTS["$key"]=0
      fi
    done
  done

  local record fragment find_pid find_rc find_fd read_rc
  local count=0 start_seconds=$SECONDS last_progress=$SECONDS

  # 深さ制限の有無に関わらず、ファイルとシンボリックリンクの見かけサイズを全深度で集計する。
  printf '[進捗] ファイルとシンボリックリンクのサイズを集計します。\n' >&2
  local size_fd size_pid size_rc=0 size_count=0
  local fsize fpath_size parent
  record=''
  exec {size_fd}< <(LC_ALL=C find -H "$BASE_DIR" \( -type f -o -type l \) -printf "%s${rs}%p\0")
  size_pid=$!
  while :; do
    fragment=''
    read_rc=0
    IFS= read -r -d '' -t 1 -u "$size_fd" fragment || read_rc=$?
    record+="$fragment"
    if (( SECONDS - last_progress >= 5 )); then
      printf '[進捗] ファイルとシンボリックリンクのサイズを集計中: %d 件 (経過 %d 秒)\n' "$size_count" "$(( SECONDS - start_seconds ))" >&2
      last_progress=$SECONDS
    fi
    if (( read_rc > 128 )); then
      continue
    elif (( read_rc != 0 )); then
      break
    fi
    fsize="${record%%"$rs"*}"
    fpath_size="${record#*"$rs"}"
    record=''
    if [[ ! "$fsize" =~ ^[0-9]+$ || -z "$fpath_size" ]]; then
      warn "サイズ値が不正なため集計からスキップしました: ${fpath_size:-"(空)"}"
      continue
    fi
    parent="$fpath_size"
    while :; do
      if [[ "$parent" == "$base_prefix" ]]; then
        AGG_SIZE["$parent"]=$(( ${AGG_SIZE["$parent"]:-0} + fsize ))
        break
      fi
      if [[ "$parent" != "$base_prefix"/* ]]; then
        break
      fi
      AGG_SIZE["$parent"]=$(( ${AGG_SIZE["$parent"]:-0} + fsize ))
      parent="${parent%/*}"
      [[ -n "$parent" ]] || parent="/"
    done
    size_count=$(( size_count + 1 ))
  done
  exec {size_fd}<&-
  wait "$size_pid" || size_rc=$?
  if (( size_rc != 0 )); then
    warn "ファイルとシンボリックリンクのサイズ集計中にエラーが発生しました (exit=${size_rc}): ${BASE_DIR}"
  fi
  last_progress=$SECONDS

  local -a find_cmd=(find -H "$BASE_DIR")
  if [[ -n "$INVENTORY_MAX_DEPTH" ]]; then
    find_cmd+=(-maxdepth "$INVENTORY_MAX_DEPTH")
  fi
  find_cmd+=(-depth -printf "$fmt")
  printf '[進捗] ディレクトリ構造の取得を開始します (深さ: %s)。\n' "${INVENTORY_MAX_DEPTH:-無制限}" >&2
  exec {find_fd}< <(LC_ALL=C "${find_cmd[@]}")
  find_pid=$!
  find_rc=0
  record=''
  while :; do
    fragment=''
    read_rc=0
    IFS= read -r -d '' -t 1 -u "$find_fd" fragment || read_rc=$?
    record+="$fragment"
    if (( SECONDS - last_progress >= 5 )); then
      printf '[進捗] ディレクトリ構造を取得中: %d 件 (経過 %d 秒)\n' "$count" "$(( SECONDS - start_seconds ))" >&2
      last_progress=$SECONDS
    fi
    if (( read_rc > 128 )); then
      continue
    elif (( read_rc != 0 )); then
      break
    fi
    split_inventory_record "$record"
    record=''
    local ftype="$INV_F1"
    local size_raw="$INV_F2"
    local mtime_raw="$INV_F3"
    local link_target="$INV_F4"
    local fpath="$INV_F5"

    if [[ -z "$fpath" ]]; then
      continue
    fi
    if [[ ! "$size_raw" =~ ^[0-9]+$ ]]; then
      warn "サイズ値が不正なためインベントリからスキップしました: ${fpath}"
      continue
    fi

    local kind mtime_text
    case "$ftype" in
      d) kind='D' ;;
      f) kind='F' ;;
      l) kind='L' ;;
      *) kind='O' ;;
    esac
    mtime_text="${mtime_raw%%.*}"

    inventory_set_depth "$fpath"
    inventory_assign_service "$fpath"

    local aggregate escaped_path escaped_link escaped_mtime row
    if [[ "$kind" == 'D' ]]; then
      aggregate="${AGG_SIZE["$fpath"]:-0}"
    else
      aggregate="$size_raw"
    fi
    inventory_escape "$fpath"; escaped_path="$INV_ESCAPED"
    inventory_escape "$link_target"; escaped_link="$INV_ESCAPED"
    inventory_escape "$mtime_text"; escaped_mtime="$INV_ESCAPED"
    printf -v row 'E\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s' \
      "$INV_TIER" "$INV_SERVICE" "$kind" "$escaped_path" "$escaped_link" \
      "$size_raw" "$aggregate" "$escaped_mtime" "$INV_DEPTH"
    ENTRY_ROW["$fpath"]="$row"
    ALL_PATHS+=("$fpath")
    count=$(( count + 1 ))

    if [[ "$INV_TIER" != '-' ]]; then
      key="${INV_TIER}/${INV_SERVICE}"
      case "$kind" in
        F) SVC_FILES["$key"]=$(( SVC_FILES["$key"] + 1 )) ;;
        D) SVC_DIRS["$key"]=$(( SVC_DIRS["$key"] + 1 )) ;;
        L) SVC_LINKS["$key"]=$(( SVC_LINKS["$key"] + 1 )) ;;
        *) SVC_OTHER["$key"]=$(( SVC_OTHER["$key"] + 1 )) ;;
      esac
    fi
  done
  exec {find_fd}<&-
  wait "$find_pid" || find_rc=$?
  if (( find_rc != 0 )); then
    warn "ディレクトリ構造の取得中にエラーが発生しました (exit=${find_rc}): ${BASE_DIR}"
  fi

  printf '[進捗] ディレクトリ構造の取得が完了しました: %d 件。並べ替え中です。\n' "$count" >&2

  local exists_flag bytes status_text files dirs links others
  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      key="${tier}/${service}"
      prefix="${base_prefix}/${tier}/logs/${service}"
      exists_flag="${SVC_EXISTS["$key"]}"
      files="${SVC_FILES["$key"]}"
      dirs="${SVC_DIRS["$key"]}"
      links="${SVC_LINKS["$key"]}"
      others="${SVC_OTHER["$key"]}"
      if [[ "$exists_flag" == 1 ]]; then
        bytes="${AGG_SIZE["$prefix"]:-0}"
        status_text='存在'
      else
        bytes=0
        status_text='なし'
      fi
      INV_SERVICE_ROWS+=(
        "$(printf 'S\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s' \
          "$tier" \
          "$service" \
          "$(tsv_escape "$prefix")" \
          "$exists_flag" \
          "$bytes" \
          "$files" \
          "$dirs" \
          "$links" \
          "$others")"
      )
      # 人が読めるサービス別サイズ (TSV マーカーの外)
      INV_SERVICE_ROWS_HUMAN+=("$(printf '%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s\t%s' \
        "${tier}/${service}" \
        "$status_text" \
        "$bytes" \
        "$(human_bytes "$bytes")" \
        "$files" \
        "$dirs" \
        "$links" \
        "$others" \
        "$prefix")")
    done
  done

  if (( ${#ALL_PATHS[@]} > 0 )); then
    local sorted_path sort_pid sort_rc sort_fd sorted_count=0
    sort_rc=0
    sorted_path=''
    last_progress=$SECONDS
    exec {sort_fd}< <(printf '%s\0' "${ALL_PATHS[@]}" | LC_ALL=C sort -z)
    sort_pid=$!
    while :; do
      fragment=''
      read_rc=0
      IFS= read -r -d '' -t 1 -u "$sort_fd" fragment || read_rc=$?
      sorted_path+="$fragment"
      if (( SECONDS - last_progress >= 5 )); then
        printf '[進捗] ディレクトリ構造を並べ替え中: %d / %d 件\n' "$sorted_count" "$count" >&2
        last_progress=$SECONDS
      fi
      if (( read_rc > 128 )); then
        continue
      elif (( read_rc != 0 )); then
        break
      fi
      INV_ENTRY_ROWS+=("${ENTRY_ROW["$sorted_path"]}")
      sorted_path=''
      sorted_count=$(( sorted_count + 1 ))
    done
    exec {sort_fd}<&-
    wait "$sort_pid" || sort_rc=$?
    if (( sort_rc != 0 )); then
      warn "ディレクトリ構造の並べ替えに失敗しました (exit=${sort_rc})"
    fi
  fi
  printf '[進捗] ディレクトリ構造の並べ替えが完了しました。\n' >&2
}

# 人が読めるサービス別サイズ行 (collect_size_inventory が埋める)
declare -a INV_SERVICE_ROWS_HUMAN=()

# ------------------------------------------------------------------------------
# 削除対象一覧ファイル出力 (上書き)
# ------------------------------------------------------------------------------
write_initial_report_file() {
  local disk_before="$1"

  {
    printf '%s\n' "================================================================================"
    printf '%s\n' "ログ削除対象一覧・ディスク容量レポート"
    printf '%s\n' "================================================================================"
    printf '実行日時                : %s\n' "$EXEC_TIMESTAMP"
    if (( REPORT_ONLY == 1 )); then
      printf '実行モード              : レポート出力のみ (削除しない)\n'
    else
      printf '実行モード              : 確認後に削除\n'
    fi
    printf '対象ベースディレクトリ  : %s\n' "$BASE_DIR"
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

    printf '%s\n' "================================================================================"
    printf '%s\n' "[ディレクトリ構造・ファイルサイズ・ディレクトリサイズ]"
    printf '%s\n' "================================================================================"
    printf '%s\n' "取得時点            : 削除実行前"
    printf '%s\n' "サイズの定義        : ファイルとシンボリックリンクの見かけバイト数 (リンク先は辿らない。ディレクトリ自身のメタデータサイズは合計に含めない)"
    if [[ -n "$INVENTORY_MAX_DEPTH" ]]; then
      printf '構造一覧の最大深さ  : %s (ベースディレクトリ自身は 0)\n' "$INVENTORY_MAX_DEPTH"
      printf '%s\n' "注意                : 構造一覧の行とECSサービス別の件数は指定深さまでの部分集計です。ディレクトリサイズは、深さに関係なく配下のファイルとシンボリックリンクの見かけサイズの合計です。削除対象の検索は深さ制限なしです。"
    else
      printf '%s\n' "構造一覧の最大深さ  : 無制限"
      printf '%s\n' "ディレクトリサイズ  : 配下のファイルとシンボリックリンクの見かけサイズの合計 (ディレクトリ自身のメタデータサイズは含めない)"
    fi
    printf '\n'
    printf '%s\n' "[ECSサービス別 ディレクトリサイズ]"
    printf 'サービス\t状態\tサイズ(bytes)\t表示サイズ\tファイル\tディレクトリ\tリンク\tその他\tパス\n'
    if (( ${#INV_SERVICE_ROWS_HUMAN[@]} > 0 )); then
      printf '%s\n' "${INV_SERVICE_ROWS_HUMAN[@]}"
    else
      printf '%s\n' "(取得できませんでした)"
    fi
    printf '\n'
    printf '%s\n' "INVENTORY_TSV_BEGIN"
    printf 'H\tversion\t1\n'
    printf 'H\tbase_dir\t%s\n' "$(tsv_escape "$BASE_DIR")"
    printf 'H\tsize_basis\tapparent_bytes_symlink_not_followed\n'
    printf 'H\tsnapshot\tbefore_delete\n'
    printf 'H\tmax_depth\t%s\n' "${INVENTORY_MAX_DEPTH:-unlimited}"
    if (( ${#INV_SERVICE_ROWS[@]} > 0 )); then
      printf '%s\n' "${INV_SERVICE_ROWS[@]}"
    fi
    if (( ${#INV_ENTRY_ROWS[@]} > 0 )); then
      printf '%s\n' "${INV_ENTRY_ROWS[@]}"
    fi
    printf '%s\n' "INVENTORY_TSV_END"
  } > "$OUTPUT_FILE"
}

# ------------------------------------------------------------------------------
# 画面表示 (削除前サマリ + current 除外表示 + ディスク容量 + ファイル出力通知)
# ------------------------------------------------------------------------------
display_summary_before_prompt() {
  local disk_before="$1"

  printf '\n'
  printf '%s\n' "================================================================================"
  printf '%s\n' "ログ削除対象 確認結果"
  printf '%s\n' "================================================================================"
  printf '実行日時                : %s\n' "$EXEC_TIMESTAMP"
  printf '対象ベースディレクトリ  : %s\n' "$BASE_DIR"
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
# 削除実行
# ------------------------------------------------------------------------------
execute_deletion() {
  local deleted_files=0
  local skipped_files=0
  local failed_files=0
  local deleted_dirs=0
  local skipped_dirs=0
  local failed_dirs=0

  local f d

  # 1. 対象ファイルの削除
  if (( ${#ALL_DEL_FILES[@]} > 0 )); then
    for f in "${ALL_DEL_FILES[@]}"; do
      if [[ ! -e "$f" && ! -L "$f" ]]; then
        note_skip "既に存在しないためスキップしました: ${f}"
        DELETE_ISSUE_ROWS+=("$(printf 'F\tスキップ\t%s' "$(tsv_escape "$f")")")
        skipped_files=$(( skipped_files + 1 ))
        continue
      fi
      if rm -f -- "$f"; then
        deleted_files=$(( deleted_files + 1 ))
      else
        err "ファイルの削除に失敗しました: ${f}"
        DELETE_ISSUE_ROWS+=("$(printf 'F\t失敗\t%s' "$(tsv_escape "$f")")")
        failed_files=$(( failed_files + 1 ))
      fi
    done
  fi

  # 2. 空ディレクトリの削除 (ALL_DEL_DIRS は -depth 順のため深い階層から親の順に rmdir)
  if (( ${#ALL_DEL_DIRS[@]} > 0 )); then
    for d in "${ALL_DEL_DIRS[@]}"; do
      if [[ ! -d "$d" ]]; then
        note_skip "ディレクトリが既に存在しないためスキップしました: ${d}"
        DELETE_ISSUE_ROWS+=("$(printf 'D\tスキップ\t%s' "$(tsv_escape "$d")")")
        skipped_dirs=$(( skipped_dirs + 1 ))
        continue
      fi
      if rmdir -- "$d"; then
        deleted_dirs=$(( deleted_dirs + 1 ))
      else
        err "ディレクトリの削除に失敗しました (空でない可能性があります): ${d}"
        DELETE_ISSUE_ROWS+=("$(printf 'D\t失敗\t%s' "$(tsv_escape "$d")")")
        failed_dirs=$(( failed_dirs + 1 ))
      fi
    done
  fi

  local finish_ts disk_after
  finish_ts="$(date '+%Y-%m-%d %H:%M:%S %Z')"
  disk_after="$(capture_disk_usage "削除後のディスク容量")"

  # 出力ファイルへ削除結果と削除後ディスク容量を追記
  {
    printf '\n'
    printf '%s\n' "================================================================================"
    printf '%s\n' "[削除実行結果]"
    printf '削除完了日時            : %s\n' "$finish_ts"
    printf '削除済みファイル数      : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
      "$deleted_files" "$skipped_files" "$failed_files"
    printf '削除済みディレクトリ数  : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
      "$deleted_dirs" "$skipped_dirs" "$failed_dirs"
    printf '\n'
    if (( ${#DELETE_ISSUE_ROWS[@]} > 0 )); then
      printf '%s\n' "[削除失敗・スキップ詳細]"
      printf '%s\n' "${DELETE_ISSUE_ROWS[@]}"
      printf '\n'
    fi
    printf '%s\n' "$disk_after"
  } >> "$OUTPUT_FILE"

  # 画面にも削除結果と削除後ディスク容量を表示
  printf '\n'
  printf '%s\n' "================================================================================"
  printf '%s\n' "削除処理 完了"
  printf '%s\n' "================================================================================"
  printf '削除完了日時            : %s\n' "$finish_ts"
  printf '削除済みファイル数      : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
    "$deleted_files" "$skipped_files" "$failed_files"
  printf '削除済みディレクトリ数  : %d 件 (スキップ: %d 件, 失敗: %d 件)\n' \
    "$deleted_dirs" "$skipped_dirs" "$failed_dirs"
  printf '\n'
  printf '%s\n' "$disk_after"
  printf '\n'
  printf '削除後のディスク容量を以下のファイルに追記しました:\n'
  printf '  %s\n' "$OUTPUT_FILE"

  if (( failed_files > 0 || failed_dirs > 0 )); then
    err "一部のファイルまたはディレクトリの削除に失敗しました (ファイル失敗: ${failed_files}, ディレクトリ失敗: ${failed_dirs})。"
    return 1
  fi

  return 0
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
  {
    printf '\n'
    printf '%s\n' "================================================================================"
    printf '%s\n' "[削除実行結果]"
    printf '%s\n' "ステータス: レポート出力のみ (削除未実行)"
  } >> "$OUTPUT_FILE"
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
  local hash=""
  hash="$(printf '%s' "$BASE_DIR_REAL" | sha256sum 2>/dev/null | awk '{print $1}')"
  if [[ "$hash" =~ ^[0-9a-f]{64}$ ]]; then
    printf '%s' "$hash"
    return 0
  fi
  printf '%s' "$BASE_DIR_REAL" | cksum | awk '{printf "cksum-%s-%s", $1, $2}'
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

  if command -v flock >/dev/null 2>&1; then
    if ! : >> "$LOCK_FILE"; then
      err "ロックファイルを作成できません: ${LOCK_FILE}"
      exit 1
    fi
    exec {LOCK_FD}>"$LOCK_FILE"
    if ! flock -n "$LOCK_FD"; then
      err "同じベースディレクトリに対する別の実行が進行中です。終了を待つか、ロックファイルを確認してください: ${LOCK_FILE}"
      exec {LOCK_FD}>&- || true
      LOCK_FD=""
      exit 1
    fi
    return 0
  fi

  LOCK_DIR="${LOCK_FILE}.dir"
  if mkdir -- "$LOCK_DIR" 2>/dev/null; then
    printf '%s\n' "$$" > "${LOCK_DIR}/pid"
    return 0
  fi
  local oldpid=""
  oldpid="$(cat "${LOCK_DIR}/pid" 2>/dev/null || true)"
  if [[ "$oldpid" =~ ^[0-9]+$ ]] && ! kill -0 "$oldpid" 2>/dev/null; then
    rm -f -- "${LOCK_DIR}/pid"
    rmdir -- "$LOCK_DIR" 2>/dev/null || true
    if mkdir -- "$LOCK_DIR" 2>/dev/null; then
      printf '%s\n' "$$" > "${LOCK_DIR}/pid"
      return 0
    fi
  fi
  err "同じベースディレクトリに対する別の実行が進行中です。終了を待つか、ロックディレクトリを確認してください: ${LOCK_DIR}"
  exit 1
}

# ------------------------------------------------------------------------------
# メイン処理
# ------------------------------------------------------------------------------
main() {
  parse_args "$@"
  validate_and_normalize_paths
  trap 'release_run_lock' EXIT
  acquire_run_lock

  # 実行開始時点の日付を固定 (日跨ぎによる基準ズレ防止)
  TODAY_STR="$(date +%Y-%m-%d)"
  TODAY_EPOCH="$(date -d "${TODAY_STR} 00:00:00" +%s)"
  EXEC_TIMESTAMP="$(date '+%Y-%m-%d %H:%M:%S %Z')"

  # 1. すべてのサービスの mid 配下から current シンボリックリンクとリンク先を保護登録
  collect_all_current_protections

  # 2. front / back x 全 ECS サービスをスキャン
  local tier service
  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      scan_service "$tier" "$service"
    done
  done

  # 3. ディレクトリ構造・ファイルサイズ・ディレクトリサイズ・ECSサービス別情報
  collect_size_inventory

  # 4. 削除前のディスク容量取得
  local disk_before
  printf '[進捗] 削除前のディスク容量を取得中です。\n' >&2
  disk_before="$(capture_disk_usage "削除前のディスク容量")"

  # 5. 削除対象一覧ファイル出力 (同名ファイルがある場合は上書き)
  printf '[進捗] レポートを書き出しています。\n' >&2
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
    {
      printf '\n'
      printf '%s\n' "================================================================================"
      printf '%s\n' "[削除実行結果]"
      printf '%s\n' "ステータス: 削除対象なしのため削除処理スキップ"
    } >> "$OUTPUT_FILE"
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
      {
        printf '\n'
        printf '%s\n' "================================================================================"
        printf '%s\n' "[削除実行結果]"
        printf '%s\n' "ステータス: ユーザー確認によりキャンセル (削除未実行)"
      } >> "$OUTPUT_FILE"
      exit 0
      ;;
  esac
}

main "$@"
