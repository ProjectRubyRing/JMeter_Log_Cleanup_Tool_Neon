#!/bin/bash
# ==============================================================================
# cleanup_logs.sh
# RHEL 9.8 環境向け ログファイル・空ディレクトリ削除スクリプト (シェルスクリプト単体動作)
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
OUTPUT_DIR="$SCRIPT_DIR"
OUTPUT_FILE_NAME="$DEFAULT_OUTPUT_FILE_NAME"
OUTPUT_FILE=""
OUTPUT_FILE_REAL_PATH=""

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
  -h, --help               このヘルプを表示して終了します

対象 ECS サービス:
  ${ECS_SERVICES[*]}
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
# mid 配下の current シンボリックリンクおよびリンク先ディレクトリを保護登録
# ------------------------------------------------------------------------------
collect_protected_paths_in_mid() {
  local mid_dir="$1"
  local mid_dir_real="$2"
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
      SCAN_WARNINGS=$(( SCAN_WARNINGS + 1 ))
    else
      local target_real=""
      if target_real="$(readlink -m -- "$link_path")"; then
        PROTECTED_TREES+=("$target_real")
        if [[ -e "$link_path" ]]; then
          CURRENT_LINK_RECORDS+=("${link_path} -> ${target_real}")
        else
          CURRENT_LINK_RECORDS+=("${link_path} -> ${target_real} (リンク先が存在しません: リンク自体を除外)")
        fi
      else
        warn "シンボリックリンク先の解決に失敗しました (リンク自体を除外します): ${link_path}"
        CURRENT_LINK_RECORDS+=("${link_path} -> (解決不可: リンク自体を除外)")
        SCAN_WARNINGS=$(( SCAN_WARNINGS + 1 ))
      fi
    fi
  done < <(find -H "$mid_dir" -type l -name 'current' -print0)
  find_pid=$!
  find_rc=0
  wait "$find_pid" || find_rc=$?
  if (( find_rc != 0 )); then
    warn "current シンボリックリンクの検索中にエラーが発生しました (exit=${find_rc}): ${mid_dir}"
    SCAN_WARNINGS=$(( SCAN_WARNINGS + 1 ))
  fi
}

# ------------------------------------------------------------------------------
# 全サービスの current シンボリックリンクを事前収集
# ------------------------------------------------------------------------------
collect_all_current_protections() {
  local base_prefix="${BASE_DIR%/}"
  local tier service service_dir mid_dir mid_dir_real

  for tier in "${TIERS[@]}"; do
    for service in "${ECS_SERVICES[@]}"; do
      service_dir="${base_prefix}/${tier}/logs/${service}"
      mid_dir="${service_dir}/mid"
      if [[ -d "$mid_dir" ]]; then
        mid_dir_real="$(readlink -f -- "$mid_dir")"
        collect_protected_paths_in_mid "$mid_dir" "$mid_dir_real"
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
    SCAN_WARNINGS=$(( SCAN_WARNINGS + 1 ))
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
          # または「もともと空で本日更新されていない」ディレクトリを削除対象とする
          if (( kept_cnt == 0 )) && { (( del_cnt > 0 )) || (( mtime_sec < TODAY_EPOCH )); }; then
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
    done < <(LC_NUMERIC=C find -H "$mid_dir" -mindepth 1 -depth -printf '%y\t%T@\t%p\0')
    find_pid=$!
    find_rc=0
    wait "$find_pid" || find_rc=$?
    if (( find_rc != 0 )); then
      warn "mid 配下のログ検索中にエラーが発生しました (exit=${find_rc}): ${mid_dir}"
      SCAN_WARNINGS=$(( SCAN_WARNINGS + 1 ))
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
  du_out="$(du -sh -- "$BASE_DIR" 2>/dev/null)" || du_rc=$?

  printf '[%s]\n' "$label"
  printf '%s\n' "--- ファイルシステム容量 (df -hP) ---"
  printf '%s\n' "$df_out"
  printf '%s\n' "--- 対象ディレクトリ使用量 (du -sh) ---"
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
# 削除対象一覧ファイル出力 (上書き)
# ------------------------------------------------------------------------------
write_initial_report_file() {
  local disk_before="$1"

  {
    printf '%s\n' "================================================================================"
    printf '%s\n' "ログ削除対象一覧・ディスク容量レポート"
    printf '%s\n' "================================================================================"
    printf '実行日時                : %s\n' "$EXEC_TIMESTAMP"
    printf '対象ベースディレクトリ  : %s\n' "$BASE_DIR"
    printf '削除基準                : %s 00:00:00 より前に更新されたファイル\n' "$TODAY_STR"
    printf '除外ルール              : current シンボリックリンク自体は削除対象外\n'
    printf '                          current シンボリックリンクの指すディレクトリおよびその配下すべてを削除対象外\n'
    printf '削除対象ファイル総数    : %d 件\n' "${#ALL_DEL_FILES[@]}"
    printf '削除対象ディレクトリ総数: %d 件\n' "${#ALL_DEL_DIRS[@]}"
    printf '\n'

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

  printf '%s\n' "$disk_before"
  printf '\n'

  if (( SCAN_WARNINGS > 0 )); then
    warn "スキャン中に ${SCAN_WARNINGS} 件の警告が発生しました。標準エラー出力を確認してください。"
    printf '\n'
  fi

  printf '%s\n' "--------------------------------------------------------------------------------"
  printf '指定されたディレクトリに削除対象一覧ファイルを出力しました:\n'
  printf '  %s\n' "$OUTPUT_FILE"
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
        warn "既に存在しないためスキップしました: ${f}"
        skipped_files=$(( skipped_files + 1 ))
        continue
      fi
      if rm -- "$f"; then
        deleted_files=$(( deleted_files + 1 ))
      else
        err "ファイルの削除に失敗しました: ${f}"
        failed_files=$(( failed_files + 1 ))
      fi
    done
  fi

  # 2. 空ディレクトリの削除 (ALL_DEL_DIRS は -depth 順のため深い階層から親の順に rmdir)
  if (( ${#ALL_DEL_DIRS[@]} > 0 )); then
    for d in "${ALL_DEL_DIRS[@]}"; do
      if [[ ! -d "$d" ]]; then
        warn "ディレクトリが既に存在しないためスキップしました: ${d}"
        skipped_dirs=$(( skipped_dirs + 1 ))
        continue
      fi
      if rmdir -- "$d"; then
        deleted_dirs=$(( deleted_dirs + 1 ))
      else
        err "ディレクトリの削除に失敗しました (空でない可能性があります): ${d}"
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
# メイン処理
# ------------------------------------------------------------------------------
main() {
  parse_args "$@"
  validate_and_normalize_paths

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

  # 3. 削除前のディスク容量取得
  local disk_before
  disk_before="$(capture_disk_usage "削除前のディスク容量")"

  # 4. 削除対象一覧ファイル出力 (同名ファイルがある場合は上書き)
  write_initial_report_file "$disk_before"

  # 5. 画面表示 (サービス別件数・current除外・削除前ディスク容量・ファイル出力通知)
  display_summary_before_prompt "$disk_before"

  # 6. 削除対象が 0 件の場合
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

  # 7. ユーザーへ削除実行確認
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
