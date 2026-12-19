#!/bin/bash
# ==============================================================================
# test_cleanup_logs.sh
# cleanup_logs.sh 向けの自動検証テストスイート (Linux / Bash 5.1+)
# ==============================================================================

set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd -P)"
PROJECT_ROOT="$(dirname -- "$SCRIPT_DIR")"
TARGET_SCRIPT="${PROJECT_ROOT}/cleanup_logs.sh"

PASS_COUNT=0
FAIL_COUNT=0

# テスト用ルート一時ディレクトリ
TEST_ROOT="$(mktemp -d)"
cleanup_test_root() {
  # 権限テストで変更したパーミッションを戻してから削除
  chmod -R u+rwx "$TEST_ROOT" 2>/dev/null || true
  rm -rf -- "$TEST_ROOT"
}
trap cleanup_test_root EXIT

TODAY="$(date +%Y-%m-%d)"
YESTERDAY="$(date -d 'yesterday' +%Y-%m-%d)"
TWO_DAYS_AGO="$(date -d '2 days ago' +%Y-%m-%d)"
TOMORROW="$(date -d 'tomorrow' +%Y-%m-%d)"

pass() {
  PASS_COUNT=$(( PASS_COUNT + 1 ))
  printf '[PASS] %s\n' "$1"
}

fail() {
  FAIL_COUNT=$(( FAIL_COUNT + 1 ))
  printf '[FAIL] %s\n' "$1" >&2
}

assert_exists() {
  local p="$1" msg="$2"
  if [[ -e "$p" || -L "$p" ]]; then
    pass "$msg"
  else
    fail "$msg (存在しません: $p)"
  fi
}

assert_not_exists() {
  local p="$1" msg="$2"
  if [[ ! -e "$p" && ! -L "$p" ]]; then
    pass "$msg"
  else
    fail "$msg (まだ存在しています: $p)"
  fi
}

assert_contains() {
  local haystack="$1" needle="$2" msg="$3"
  if grep -Fq -- "$needle" <<< "$haystack"; then
    pass "$msg"
  else
    fail "$msg (期待文字列が見つかりません: $needle)"
  fi
}

assert_not_contains() {
  local haystack="$1" needle="$2" msg="$3"
  if ! grep -Fq -- "$needle" <<< "$haystack"; then
    pass "$msg"
  else
    fail "$msg (含まれてはいけない文字列が含まれています: $needle)"
  fi
}

assert_file_contains() {
  local file="$1" needle="$2" msg="$3"
  if grep -Fq -- "$needle" "$file"; then
    pass "$msg"
  else
    fail "$msg (ファイル $file に期待文字列なし: $needle)"
  fi
}

assert_file_not_contains() {
  local file="$1" needle="$2" msg="$3"
  if ! grep -Fq -- "$needle" "$file"; then
    pass "$msg"
  else
    fail "$msg (ファイル $file に不要文字列あり: $needle)"
  fi
}

# 削除対象ファイル/ディレクトリ節だけを見る。構造一覧には保持ファイルも載る。
delete_target_section() {
  local file="$1"
  awk '
    /\[削除対象ファイル一覧/ { capture = 1 }
    /INVENTORY_TSV_BEGIN/ { capture = 0 }
    /\[削除実行結果\]/ { capture = 0 }
    capture { print }
  ' "$file"
}

assert_delete_section_not_contains() {
  local file="$1" needle="$2" msg="$3"
  local section
  section="$(delete_target_section "$file")"
  if ! grep -Fq -- "$needle" <<< "$section"; then
    pass "$msg"
  else
    fail "$msg (削除対象節に不要文字列あり: $needle)"
  fi
}

assert_eq() {
  local actual="$1" expected="$2" msg="$3"
  if [[ "$actual" == "$expected" ]]; then
    pass "$msg"
  else
    fail "$msg (actual=[$actual], expected=[$expected])"
  fi
}

# ディレクトリサイズの期待値。ファイルとシンボリックリンクの見かけサイズだけを合計する。
# ディレクトリ自身のメタデータサイズは含めない (cleanup_logs.sh と同じ定義。du -sb は coreutils の版で変わる)。
sum_file_link_bytes() {
  local dir="$1"
  if [[ ! -e "$dir" && ! -L "$dir" ]]; then
    printf '0'
    return 0
  fi
  find -H "$dir" \( -type f -o -type l \) -printf '%s\n' 2>/dev/null | awk '{ s += $1 } END { print s + 0 }'
}

make_old_file() {
  local p="$1" ts="${2:-${YESTERDAY} 23:59:59.999999999}"
  mkdir -p -- "$(dirname -- "$p")"
  printf 'dummy log data for %s\n' "$p" > "$p"
  touch -d "$ts" -- "$p"
}

make_today_file() {
  local p="$1" ts="${2:-${TODAY} 00:00:00.000000000}"
  mkdir -p -- "$(dirname -- "$p")"
  printf 'today log data for %s\n' "$p" > "$p"
  touch -d "$ts" -- "$p"
}

make_old_symlink() {
  local target="$1" linkpath="$2"
  mkdir -p -- "$(dirname -- "$linkpath")"
  ln -s -- "$target" "$linkpath"
  touch -h -d "${TWO_DAYS_AGO} 10:00:00" -- "$linkpath"
}

# ==============================================================================
# Test 1: フル機能 E2E テスト (削除実行 = y)
# ==============================================================================
run_test_1_full_e2e() {
  printf '\n=== Test 1: フル機能 E2E テスト (削除実行) ===\n'
  local base="${TEST_ROOT}/t1/mnt/logs"
  local out_dir="${TEST_ROOT}/t1/out"

  # 8サービス全ディレクトリを作成
  local tier svc
  for tier in front back; do
    for svc in intra-web intra-api sf-api inter-api; do
      mkdir -p -- "${base}/${tier}/logs/${svc}/mid"
    done
  done

  # --- front/logs/intra-web ---
  local iw="${base}/front/logs/intra-web"
  # non-mid: 旧ファイル (昨日23:59:59.999999999境界含む), ネスト配下, sub/mid/old.log
  make_old_file "${iw}/access_yest_end.log" "${YESTERDAY} 23:59:59.999999999"
  make_old_file "${iw}/sub/nested_old.log" "${TWO_DAYS_AGO} 12:00:00"
  make_old_file "${iw}/sub/mid/non_toplevel_mid_old.log" "${TWO_DAYS_AGO} 12:00:00"
  # non-mid: 本日ファイル (00:00:00.000000000境界, +1ns, 未来)
  make_today_file "${iw}/access_today_exact_zero.log" "${TODAY} 00:00:00.000000000"
  make_today_file "${iw}/access_today_plus_1ns.log" "${TODAY} 00:00:00.000000001"
  make_today_file "${iw}/access_future.log" "${TOMORROW} 01:00:00"

  # mid: current 相対リンク -> 20261125_active (中身はすべて旧ファイルでも保護)
  make_old_file "${iw}/mid/20261125_active/active_old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${iw}/mid/20261125_active/deep/active_deep_old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_symlink "20261125_active" "${iw}/mid/current"

  # mid: 同名プレフィックスだが別ディレクトリ (20261125_active_extra -> 誤保護せず削除!)
  make_old_file "${iw}/mid/20261125_active_extra/old_extra.log" "${TWO_DAYS_AGO} 08:00:00"

  # mid: 多階層すべて旧ファイル -> ファイルと全親ディレクトリ(a/b/c/d)を削除、mid自体は残存
  make_old_file "${iw}/mid/a/b/c/d/deep_old.log" "${TWO_DAYS_AGO} 08:00:00"

  # mid: 混在ディレクトリ (old + today -> oldのみ削除、ディレクトリ残存)
  make_old_file "${iw}/mid/mixed/old_in_mixed.log" "${TWO_DAYS_AGO} 08:00:00"
  make_today_file "${iw}/mid/mixed/today_in_mixed.log" "${TODAY} 01:00:00"
  # mid: mixed配下の旧サブディレクトリ -> サブディレクトリは空になり削除、mixedは残存
  make_old_file "${iw}/mid/mixed/old_sub/old_sub_file.log" "${TWO_DAYS_AGO} 08:00:00"

  # mid: もともと空の旧ディレクトリ -> 削除
  mkdir -p -- "${iw}/mid/empty_old_dir"
  touch -d "${TWO_DAYS_AGO} 05:00:00" -- "${iw}/mid/empty_old_dir"

  # mid: もともと空の本日ディレクトリ -> 保持
  mkdir -p -- "${iw}/mid/empty_today_dir"
  touch -d "${TODAY} 00:00:00" -- "${iw}/mid/empty_today_dir"

  # mid: 旧ファイル + もともと空の旧サブディレクトリ -> 両方削除され親も削除
  make_old_file "${iw}/mid/old_with_empty_old_sub/f.log" "${TWO_DAYS_AGO} 05:00:00"
  mkdir -p -- "${iw}/mid/old_with_empty_old_sub/empty_sub"
  touch -d "${TWO_DAYS_AGO} 05:00:00" -- "${iw}/mid/old_with_empty_old_sub/empty_sub"

  # mid: 旧ファイル + もともと空の本日サブディレクトリ -> 旧ファイルのみ削除、本日サブと親は保持
  make_old_file "${iw}/mid/old_with_empty_today_sub/f.log" "${TWO_DAYS_AGO} 05:00:00"
  mkdir -p -- "${iw}/mid/old_with_empty_today_sub/today_sub"
  touch -d "${TODAY} 00:00:01" -- "${iw}/mid/old_with_empty_today_sub/today_sub"

  # mid: 隠しファイル (旧ドットファイル vs 本日ドットファイル)
  make_old_file "${iw}/mid/hidden_old_dir/.old_dot" "${TWO_DAYS_AGO} 05:00:00"
  make_today_file "${iw}/mid/hidden_today_dir/.today_dot" "${TODAY} 00:00:00"

  # mid: current以外の旧シンボリックリンクと本日シンボリックリンク
  make_old_symlink "dummy_target" "${iw}/mid/old_link_dir/stale_link"
  mkdir -p -- "${iw}/mid/today_link_dir"
  ln -s -- "dummy_target" "${iw}/mid/today_link_dir/fresh_link"
  touch -h -d "${TODAY} 01:00:00" -- "${iw}/mid/today_link_dir/fresh_link"

  # --- front/logs/intra-api: 絶対パス current + 空ディレクトリをcurrentが指すケース ---
  local ia="${base}/front/logs/intra-api"
  mkdir -p -- "${ia}/mid/empty_current_target"
  touch -d "${TWO_DAYS_AGO} 05:00:00" -- "${ia}/mid/empty_current_target"
  make_old_symlink "${ia}/mid/empty_current_target" "${ia}/mid/current"
  make_old_file "${ia}/app_old.log" "${TWO_DAYS_AGO} 05:00:00"

  # --- front/logs/sf-api: 多段シンボリックリンク current -> latest -> actual_run ---
  local sf="${base}/front/logs/sf-api"
  make_old_file "${sf}/mid/actual_run/sf_active_old.log" "${TWO_DAYS_AGO} 05:00:00"
  make_old_symlink "actual_run" "${sf}/mid/latest_link"
  make_old_symlink "latest_link" "${sf}/mid/current"
  make_old_file "${sf}/mid/obsolete_run/sf_old.log" "${TWO_DAYS_AGO} 05:00:00"

  # --- back/logs/inter-api: back配下の non-mid と mid + ネストされた current ---
  local bi="${base}/back/logs/inter-api"
  make_old_file "${bi}/back_old.log" "${YESTERDAY} 23:59:59"
  make_today_file "${bi}/back_today.log" "${TODAY} 00:00:00"
  make_old_file "${bi}/mid/task1/protected_dir/p.log" "${TWO_DAYS_AGO} 05:00:00"
  make_old_symlink "protected_dir" "${bi}/mid/task1/current"
  make_old_file "${bi}/mid/task1/old_run/o.log" "${TWO_DAYS_AGO} 05:00:00"
  make_old_file "${bi}/mid/task2/old_run2/o2.log" "${TWO_DAYS_AGO} 05:00:00"

  # 実行 (確認に 'y' で応答)
  local stdout_out
  stdout_out="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir")"
  local report="${out_dir}/delete_target_list.txt"

  # 画面出力検証
  assert_contains "$stdout_out" "${base}/front/logs/intra-web" "画面出力: front/intra-web 表示"
  assert_contains "$stdout_out" "${base}/front/logs/intra-api" "画面出力: front/intra-api 表示"
  assert_contains "$stdout_out" "${base}/front/logs/sf-api" "画面出力: front/sf-api 表示"
  assert_contains "$stdout_out" "${base}/front/logs/inter-api" "画面出力: front/inter-api 表示"
  assert_contains "$stdout_out" "${base}/back/logs/inter-api" "画面出力: back/inter-api 表示"
  assert_contains "$stdout_out" "current シンボリックリンクは削除対象としません" "画面出力: currentリンク除外メッセージ"
  assert_contains "$stdout_out" "current シンボリックリンクの指すディレクトリとそのディレクトリ配下のファイル群はすべて削除対象としません" "画面出力: currentリンク先除外メッセージ"
  assert_contains "$stdout_out" "削除前のディスク容量" "画面出力: 削除前ディスク容量"
  assert_contains "$stdout_out" "指定されたディレクトリに削除対象一覧ファイルを出力しました" "画面出力: 出力完了通知"
  assert_contains "$stdout_out" "$report" "画面出力: 出力ファイルパス表示"
  assert_contains "$stdout_out" "削除後のディスク容量" "画面出力: 削除後ディスク容量"

  # 出力順序の検証 (current除外説明 -> ファイル出力通知 -> 削除確認プロンプト -> 削除後ディスク容量)
  local line_current line_outmsg line_prompt line_after
  line_current="$(grep -n -F 'current シンボリックリンクは削除対象としません' <<< "$stdout_out" | head -n1 | cut -d: -f1)"
  line_outmsg="$(grep -n -F '指定されたディレクトリに削除対象一覧ファイルを出力しました' <<< "$stdout_out" | head -n1 | cut -d: -f1)"
  line_prompt="$(grep -n -F 'を削除しますか？' <<< "$stdout_out" | head -n1 | cut -d: -f1)"
  line_after="$(grep -n -F '削除後のディスク容量' <<< "$stdout_out" | head -n1 | cut -d: -f1)"
  if (( line_current < line_outmsg && line_outmsg < line_prompt && line_prompt < line_after )); then
    pass "画面出力の表示順序が要件通り (除外説明 -> ファイル出力通知 -> 削除確認 -> 削除後容量)"
  else
    fail "画面出力の表示順序不正 (current=$line_current, out=$line_outmsg, prompt=$line_prompt, after=$line_after)"
  fi

  # レポートファイル検証
  assert_exists "$report" "レポートファイル生成確認"
  assert_file_contains "$report" "削除対象ファイル総数    : 16 件" "レポート: 削除対象ファイル総数が厳密に16件"
  assert_file_contains "$report" "削除対象ディレクトリ総数: 15 件" "レポート: 削除対象ディレクトリ総数が厳密に15件"
  assert_file_contains "$report" "削除済みファイル数      : 16 件 (スキップ: 0 件, 失敗: 0 件)" "レポート: 実削除ファイル数が厳密に16件"
  assert_file_contains "$report" "削除済みディレクトリ数  : 15 件 (スキップ: 0 件, 失敗: 0 件)" "レポート: 実削除ディレクトリ数が厳密に15件"
  assert_file_contains "$report" "[削除前のディスク容量]" "レポート: 削除前ディスク容量あり"
  assert_file_contains "$report" "[削除後のディスク容量]" "レポート: 削除後ディスク容量あり"
  assert_file_contains "$report" "INVENTORY_TSV_BEGIN" "レポート: インベントリTSV開始"
  assert_file_contains "$report" "INVENTORY_TSV_END" "レポート: インベントリTSV終了"
  assert_file_contains "$report" "取得時点            : 削除実行前" "レポート: サイズは削除前スナップショット"
  assert_contains "$stdout_out" "ディレクトリ構造、ファイルサイズ、ディレクトリサイズ、ECSサービス別情報を含みます" "画面出力: サイズ情報を含む旨"
  assert_file_contains "$report" "${iw}/access_yest_end.log" "レポート: non-mid 昨日境界ファイル記載"
  assert_file_contains "$report" "${iw}/sub/mid/non_toplevel_mid_old.log" "レポート: sub/mid配下の旧ファイル記載"
  assert_file_contains "$report" "${iw}/mid/a/b/c/d/deep_old.log" "レポート: mid多階層旧ファイル記載"
  assert_file_contains "$report" "${iw}/mid/a/b/c/d" "レポート: mid多階層空ディレクトリ記載"
  assert_delete_section_not_contains "$report" "${iw}/access_today_exact_zero.log" "レポート: 本日00:00:00境界ファイルは削除対象外"
  assert_delete_section_not_contains "$report" "${iw}/mid/20261125_active/active_old.log" "レポート: current配下ファイルは削除対象外"
  assert_delete_section_not_contains "$report" "${sf}/mid/actual_run/sf_active_old.log" "レポート: 多段current配下ファイルは削除対象外"
  assert_delete_section_not_contains "$report" "${sf}/mid/latest_link" "レポート: 多段current中間リンクは削除対象外"
  assert_file_contains "$report" "${iw}/access_today_exact_zero.log" "レポート: 保持ファイルもディレクトリ構造に含む"
  assert_file_not_contains "$report" "[保護範囲の注意]" "レポート: 通常の current では保護範囲の注意を出さない"
  assert_file_not_contains "$report" "サービスディレクトリ全体" "レポート: 通常の current ではサービス全体保護の警告を出さない"

  # ファイルシステム実状態検証: 削除されたはずのもの
  assert_not_exists "${iw}/access_yest_end.log" "実削除: non-mid 昨日23:59:59.999999999 ファイル削除"
  assert_not_exists "${iw}/sub/nested_old.log" "実削除: non-mid ネスト旧ファイル削除"
  assert_not_exists "${iw}/sub/mid/non_toplevel_mid_old.log" "実削除: non-mid sub/mid旧ファイル削除"
  assert_not_exists "${iw}/mid/20261125_active_extra" "実削除: 同名プレフィックス別ディレクトリ削除"
  assert_not_exists "${iw}/mid/a" "実削除: mid多階層 a/b/c/d すべて削除"
  assert_not_exists "${iw}/mid/mixed/old_in_mixed.log" "実削除: mixed内旧ファイル削除"
  assert_not_exists "${iw}/mid/mixed/old_sub" "実削除: mixed内空サブディレクトリ削除"
  assert_not_exists "${iw}/mid/empty_old_dir" "実削除: もともと空の旧ディレクトリ削除"
  assert_not_exists "${iw}/mid/old_with_empty_old_sub" "実削除: 旧ファイル+空旧サブの親削除"
  assert_not_exists "${iw}/mid/old_with_empty_today_sub/f.log" "実削除: 本日空サブ同居の旧ファイル削除"
  assert_not_exists "${iw}/mid/hidden_old_dir" "実削除: 隠し旧ファイルと親ディレクトリ削除"
  assert_not_exists "${iw}/mid/old_link_dir" "実削除: current以外の旧リンクと親ディレクトリ削除"
  assert_not_exists "${ia}/app_old.log" "実削除: intra-api non-mid旧ファイル削除"
  assert_not_exists "${sf}/mid/obsolete_run" "実削除: sf-api mid旧ディレクトリ削除"
  assert_not_exists "${bi}/back_old.log" "実削除: back/inter-api non-mid旧ファイル削除"
  assert_not_exists "${bi}/mid/task1/old_run" "実削除: back/inter-api mid task1/old_run削除"
  assert_not_exists "${bi}/mid/task2" "実削除: back/inter-api mid task2全削除"

  # ファイルシステム実状態検証: 保持されるべきもの
  assert_exists "${iw}/sub" "保持: non-mid ディレクトリ sub は空でも削除しない"
  assert_exists "${iw}/sub/mid" "保持: non-mid ディレクトリ sub/mid は空でも削除しない"
  assert_exists "${iw}/access_today_exact_zero.log" "保持: 本日00:00:00.000000000境界ファイル"
  assert_exists "${iw}/access_today_plus_1ns.log" "保持: 本日00:00:00.000000001ファイル"
  assert_exists "${iw}/access_future.log" "保持: 未来タイムスタンプファイル"
  assert_exists "${iw}/mid" "保持: midディレクトリ自体は削除しない"
  assert_exists "${iw}/mid/current" "保持: currentシンボリックリンク自体"
  assert_exists "${iw}/mid/20261125_active/active_old.log" "保持: currentリンク先ディレクトリの旧ファイル"
  assert_exists "${iw}/mid/20261125_active/deep/active_deep_old.log" "保持: currentリンク先サブディレクトリの旧ファイル"
  assert_exists "${iw}/mid/mixed" "保持: 本日ファイルが残るmixedディレクトリ"
  assert_exists "${iw}/mid/mixed/today_in_mixed.log" "保持: mixed内本日ファイル"
  assert_exists "${iw}/mid/empty_today_dir" "保持: 本日作成の空ディレクトリ"
  assert_exists "${iw}/mid/old_with_empty_today_sub/today_sub" "保持: 本日作成の空サブディレクトリ"
  assert_exists "${iw}/mid/hidden_today_dir/.today_dot" "保持: 本日隠しファイルと親ディレクトリ"
  assert_exists "${iw}/mid/today_link_dir/fresh_link" "保持: 本日シンボリックリンクと親ディレクトリ"
  assert_exists "${ia}/mid/current" "保持: intra-api 絶対パスcurrentリンク"
  assert_exists "${ia}/mid/empty_current_target" "保持: currentが指す空の旧ディレクトリ"
  assert_exists "${sf}/mid/current" "保持: sf-api 多段currentリンク"
  assert_exists "${sf}/mid/latest_link" "保持: sf-api 多段current中間リンク"
  assert_exists "${sf}/mid/actual_run/sf_active_old.log" "保持: sf-api 多段current最終リンク先ファイル"
  assert_exists "${bi}/back_today.log" "保持: back/inter-api 本日ファイル"
  assert_exists "${bi}/mid/task1" "保持: ネストcurrentが残る親ディレクトリ task1"
  assert_exists "${bi}/mid/task1/current" "保持: ネストcurrentリンク"
  assert_exists "${bi}/mid/task1/protected_dir/p.log" "保持: ネストcurrentリンク先ファイル"
}

# ==============================================================================
# Test 2: キャンセル応答 (n / 空Enter / EOF) で何も削除されないこと
# ==============================================================================
run_test_2_cancel() {
  printf '\n=== Test 2: 削除キャンセル (n / 空Enter / EOF) ===\n'
  local base="${TEST_ROOT}/t2/logs"
  local out_dir="${TEST_ROOT}/t2/out"
  make_old_file "${base}/front/logs/intra-web/old.log" "${TWO_DAYS_AGO} 00:00:00"
  make_old_file "${base}/back/logs/sf-api/mid/old_dir/old_mid.log" "${TWO_DAYS_AGO} 00:00:00"

  local resp out
  for resp in "n" "" "EOF"; do
    if [[ "$resp" == "EOF" ]]; then
      out="$(bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" < /dev/null)"
    else
      out="$(printf '%s\n' "$resp" | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir")"
    fi
    assert_contains "$out" "削除をキャンセルしました" "応答[$resp]: キャンセルメッセージ表示"
    assert_exists "${base}/front/logs/intra-web/old.log" "応答[$resp]: non-mid旧ファイルが残存"
    assert_exists "${base}/back/logs/sf-api/mid/old_dir/old_mid.log" "応答[$resp]: mid旧ファイルが残存"
    assert_file_contains "${out_dir}/delete_target_list.txt" "${base}/front/logs/intra-web/old.log" "応答[$resp]: 対象一覧ファイルは出力済み"
    assert_file_contains "${out_dir}/delete_target_list.txt" "キャンセル" "応答[$resp]: キャンセル記録あり"
  done
}

# ==============================================================================
# Test 3: デフォルト出力先 (スクリプト配置ディレクトリ) と上書き挙動
# ==============================================================================
run_test_3_default_output_and_overwrite() {
  printf '\n=== Test 3: デフォルト出力先 (スクリプト配置先) と上書き ===\n'
  local tool_dir="${TEST_ROOT}/t3/tool_dir"
  local work_dir="${TEST_ROOT}/t3/work_dir"
  local base="${TEST_ROOT}/t3/logs"
  mkdir -p -- "$tool_dir" "$work_dir"
  cp -- "$TARGET_SCRIPT" "${tool_dir}/cleanup_logs.sh"
  chmod +x -- "${tool_dir}/cleanup_logs.sh"

  # 同名の既存ファイルを配置
  printf 'STALE_OLD_CONTENT_MUST_BE_OVERWRITTEN\n' > "${tool_dir}/delete_target_list.txt"
  make_old_file "${base}/front/logs/intra-web/old1.log" "${TWO_DAYS_AGO} 00:00:00"

  # 別ディレクトリから -o なしで実行
  (cd -- "$work_dir" && printf 'n\n' | "${tool_dir}/cleanup_logs.sh" -d "$base" > /dev/null)

  assert_exists "${tool_dir}/delete_target_list.txt" "デフォルト出力先: スクリプト配置ディレクトリに出力"
  assert_not_exists "${work_dir}/delete_target_list.txt" "デフォルト出力先: カレント作業ディレクトリには出力しない"
  assert_file_not_contains "${tool_dir}/delete_target_list.txt" "STALE_OLD_CONTENT_MUST_BE_OVERWRITTEN" "同名ファイル上書き: 旧内容が完全に消去されている"
  assert_file_contains "${tool_dir}/delete_target_list.txt" "${base}/front/logs/intra-web/old1.log" "同名ファイル上書き: 新内容が書き込まれている"
}

# ==============================================================================
# Test 4: 特殊文字を含むパス・ファイル名 (スペース, [], クォート, 先頭ハイフン, 日本語)
# ==============================================================================
run_test_4_special_chars() {
  printf '\n=== Test 4: 特殊文字・スペース・日本語・グロブ文字耐性 ===\n'
  local base="${TEST_ROOT}/t4/dir with [brackets] space/logs"
  local out_dir="${TEST_ROOT}/t4/out dir"
  local svc="${base}/front/logs/intra-web"

  make_old_file "${svc}/file with spaces.log" "${TWO_DAYS_AGO} 00:00:00"
  make_old_file "${svc}/-leading-dash.log" "${TWO_DAYS_AGO} 00:00:00"
  make_old_file "${svc}/日本語ログ_旧.log" "${TWO_DAYS_AGO} 00:00:00"
  make_old_file "${svc}/mid/dir [\$(echo PWN)] name/old 'quoted' \"file\".log" "${TWO_DAYS_AGO} 00:00:00"
  make_old_file "${svc}/mid/active [dir]/keep me.log" "${TWO_DAYS_AGO} 00:00:00"
  make_old_symlink "active [dir]" "${svc}/mid/current"

  local out
  out="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir")"
  assert_not_contains "$out" "PWN" "コマンドインジェクションが発生していないこと"
  assert_not_exists "${svc}/file with spaces.log" "スペース入りファイル削除"
  assert_not_exists "${svc}/-leading-dash.log" "先頭ハイフンファイル削除"
  assert_not_exists "${svc}/日本語ログ_旧.log" "日本語ファイル削除"
  assert_not_exists "${svc}/mid/dir [\$(echo PWN)] name" "グロブ・コマンド置換文字入りディレクトリ削除"
  assert_exists "${svc}/mid/active [dir]/keep me.log" "ブラケット入りcurrentリンク先保護"
}

# ==============================================================================
# Test 5: シンボリックリンク BASE_DIR / 壊れた current / 循環 current / mid外を指す current
# ==============================================================================
run_test_5_symlink_edge_cases() {
  printf '\n=== Test 5: シンボリックリンク異常系・境界ケース ===\n'
  local real_base="${TEST_ROOT}/t5/real_logs"
  local link_base="${TEST_ROOT}/t5/link_logs"
  local out_dir="${TEST_ROOT}/t5/out"

  mkdir -p -- "${real_base}/front/logs/intra-web/mid"
  mkdir -p -- "${real_base}/front/logs/intra-api/mid"
  mkdir -p -- "${real_base}/front/logs/sf-api/mid"
  mkdir -p -- "${real_base}/front/logs/inter-api/mid"
  ln -s -- "$real_base" "$link_base"

  # 1. シンボリックリンク BASE_DIR 経由での通常 current 保護
  make_old_file "${real_base}/front/logs/intra-web/mid/active_real/a.log" "${TWO_DAYS_AGO} 00:00:00"
  make_old_symlink "${real_base}/front/logs/intra-web/mid/active_real" "${real_base}/front/logs/intra-web/mid/current"
  make_old_file "${real_base}/front/logs/intra-web/mid/old_real/b.log" "${TWO_DAYS_AGO} 00:00:00"

  # 2. リンク先が存在しない壊れた current (リンク自体は保護、エラー停止しない)
  make_old_symlink "nonexistent_target_dir" "${real_base}/front/logs/intra-api/mid/current"
  make_old_file "${real_base}/front/logs/intra-api/mid/old_dir/c.log" "${TWO_DAYS_AGO} 00:00:00"

  # 3. 循環 current (current -> loop_a -> current) (無限ループせず保護)
  make_old_symlink "loop_a" "${real_base}/front/logs/sf-api/mid/current"
  make_old_symlink "current" "${real_base}/front/logs/sf-api/mid/loop_a"
  make_old_file "${real_base}/front/logs/sf-api/mid/old_sf/d.log" "${TWO_DAYS_AGO} 00:00:00"

  # 4. mid外のディレクトリを指す current (non-mid配下のリンク先ファイルも保護!)
  make_old_file "${real_base}/front/logs/inter-api/outside_active/keep_outside.log" "${TWO_DAYS_AGO} 00:00:00"
  make_old_symlink "../outside_active" "${real_base}/front/logs/inter-api/mid/current"
  make_old_file "${real_base}/front/logs/inter-api/outside_old.log" "${TWO_DAYS_AGO} 00:00:00"

  local out
  out="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$link_base" -o "$out_dir" 2>&1)"

  assert_exists "${real_base}/front/logs/intra-web/mid/active_real/a.log" "symlink BASE_DIR経由でもcurrent配下保護"
  assert_not_exists "${real_base}/front/logs/intra-web/mid/old_real" "symlink BASE_DIR経由で旧ディレクトリ削除"
  assert_exists "${real_base}/front/logs/intra-api/mid/current" "壊れたcurrentリンク自体は保持"
  assert_not_exists "${real_base}/front/logs/intra-api/mid/old_dir" "壊れたcurrent共存でも他旧ディレクトリ削除"
  assert_exists "${real_base}/front/logs/sf-api/mid/current" "循環currentリンク保持"
  assert_exists "${real_base}/front/logs/sf-api/mid/loop_a" "循環current中間リンク保持"
  assert_not_exists "${real_base}/front/logs/sf-api/mid/old_sf" "循環current共存でも他旧ディレクトリ削除"
  assert_exists "${real_base}/front/logs/inter-api/outside_active/keep_outside.log" "mid外を指すcurrentリンク先ファイル保護"
  assert_not_exists "${real_base}/front/logs/inter-api/outside_old.log" "mid外非保護旧ファイル削除"
  assert_contains "$out" "循環シンボリックリンク" "循環シンボリックリンク警告出力"
  assert_file_contains "${out_dir}/delete_target_list.txt" "[スキャン警告詳細]" "レポート: スキャン警告詳細"
  assert_file_contains "${out_dir}/delete_target_list.txt" "循環シンボリックリンク" "レポート: 循環リンクの警告本文"
  assert_file_contains "${out_dir}/delete_target_list.txt" "スキャン警告件数        : 1" "レポート: スキャン警告は循環の1件"
  assert_file_contains "${out_dir}/delete_target_list.txt" "[保護範囲の注意]" "レポート: mid の外を守る記録"
  assert_file_contains "${out_dir}/delete_target_list.txt" "current のリンク先が mid の外です" "レポート: mid の外である旨"
  assert_file_contains "${out_dir}/delete_target_list.txt" "outside_active" "レポート: mid の外のリンク先"

  # 削除すると du の前後がずれる。レポートのみで、今の du -sh -D と突き合わせる。
  local real2="${TEST_ROOT}/t5/real2"
  local link2="${TEST_ROOT}/t5/link2"
  local out2="${TEST_ROOT}/t5/out2"
  mkdir -p -- "${real2}/front/logs/intra-web"
  printf 'size-me\n' > "${real2}/front/logs/intra-web/a.log"
  ln -s -- "$real2" "$link2"
  bash "$TARGET_SCRIPT" -n -d "$link2" -o "$out2" >/dev/null
  local du_line du_follow du_plain
  du_line="$(awk '/対象ディレクトリ使用量/{getline; print; exit}' "${out2}/delete_target_list.txt")"
  du_follow="$(du -sh -D -- "$link2")"
  du_plain="$(du -sh -- "$link2")"
  assert_eq "$du_line" "$du_follow" "symlink BASE: du はリンク先の使用量"
  if [[ "$du_line" != "$du_plain" ]]; then
    pass "symlink BASE: リンク自身のサイズではない"
  else
    fail "symlink BASE: リンク自身のサイズではない (both [$du_line])"
  fi
}

# ==============================================================================
# Test 6: 一部ディレクトリ欠損・削除対象 0 件・自己保護テスト
# ==============================================================================
run_test_6_zero_targets_and_self_protection() {
  printf '\n=== Test 6: ディレクトリ欠損・削除対象0件・スクリプト自己保護 ===\n'
  local base="${TEST_ROOT}/t6/logs"
  local svc="${base}/front/logs/intra-web"
  mkdir -p -- "$svc"
  make_today_file "${svc}/today_only.log" "${TODAY} 00:00:00"

  # スクリプト本体と出力ファイルをスキャン対象ディレクトリ内に配置し、旧タイムスタンプを付与
  cp -- "$TARGET_SCRIPT" "${svc}/cleanup_logs.sh"
  chmod +x -- "${svc}/cleanup_logs.sh"
  touch -d "${TWO_DAYS_AGO} 00:00:00" -- "${svc}/cleanup_logs.sh"
  printf 'old report\n' > "${svc}/delete_target_list.txt"
  touch -d "${TWO_DAYS_AGO} 00:00:00" -- "${svc}/delete_target_list.txt"

  local out
  out="$("${svc}/cleanup_logs.sh" -d "$base")"
  assert_contains "$out" "削除対象のファイルおよびディレクトリはありません" "0件時スキップメッセージ表示"
  assert_contains "$out" "[ディレクトリなし]" "存在しないサービスの注記表示"
  assert_exists "${svc}/cleanup_logs.sh" "スクリプト本体は自己保護で削除対象外"
  assert_exists "${svc}/delete_target_list.txt" "出力ファイル自身も自己保護で削除対象外"
  assert_file_not_contains "${svc}/delete_target_list.txt" "old report" "0件でも既存出力ファイルは上書きされる"
}

# ==============================================================================
# Test 7: 引数バリデーション・権限エラー時の部分的失敗ハンドリング
# ==============================================================================
run_test_7_errors_and_permissions() {
  printf '\n=== Test 7: 引数エラー・権限エラーハンドリング ===\n'
  local rc

  # --help は exit 0
  rc=0
  bash "$TARGET_SCRIPT" --help > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "--help は exit 0"

  # 存在しないベースディレクトリ -> exit 1
  rc=0
  bash "$TARGET_SCRIPT" -d "${TEST_ROOT}/no_such_dir" > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "1" "存在しないベースディレクトリは exit 1"

  # 出力ファイル名にスラッシュ -> exit 2
  rc=0
  bash "$TARGET_SCRIPT" -d "$TEST_ROOT" -f "sub/out.txt" > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "2" "-f にパス区切り文字は exit 2"

  # 不明オプション -> exit 2
  rc=0
  bash "$TARGET_SCRIPT" --unknown-flag > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "2" "不明オプションは exit 2"

  # 値欠落 -> exit 2
  rc=0
  bash "$TARGET_SCRIPT" -d > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "2" "オプション値欠落は exit 2"

  # 非root環境での削除失敗 (親ディレクトリ書き込み不可) -> 継続実行 + 削除後容量出力 + 非0終了
  if (( EUID != 0 )); then
    local base="${TEST_ROOT}/t7/logs"
    local out_dir="${TEST_ROOT}/t7/out"
    make_old_file "${base}/front/logs/intra-web/ro_dir/locked.log" "${TWO_DAYS_AGO} 00:00:00"
    make_old_file "${base}/front/logs/intra-web/ok_old.log" "${TWO_DAYS_AGO} 00:00:00"
    chmod 555 -- "${base}/front/logs/intra-web/ro_dir"

    rc=0
    local out
    out="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" 2>&1)" || rc=$?
    chmod 755 -- "${base}/front/logs/intra-web/ro_dir"

    assert_eq "$rc" "1" "削除権限エラー発生時は exit 1"
    assert_not_exists "${base}/front/logs/intra-web/ok_old.log" "権限エラーがあっても他の対象ファイルは削除継続"
    assert_exists "${base}/front/logs/intra-web/ro_dir/locked.log" "権限なしファイルは残存"
    assert_contains "$out" "削除後のディスク容量" "部分失敗時でも削除後ディスク容量を出力"
    assert_file_contains "${out_dir}/delete_target_list.txt" "[削除後のディスク容量]" "部分失敗時でもレポートに削除後ディスク容量を追記"
    assert_file_contains "${out_dir}/delete_target_list.txt" "[削除失敗・スキップ詳細]" "部分失敗のパスをレポートへ書く"
    assert_file_contains "${out_dir}/delete_target_list.txt" "locked.log" "部分失敗のファイル名をレポートへ書く"
    assert_file_contains "${out_dir}/delete_target_list.txt" $'F\t失敗\t' "部分失敗は失敗として書く"
  fi
}

# ==============================================================================
# Test 8: ディレクトリ構造・ファイルサイズ・ディレクトリサイズ・ECSサービス別TSV
# ==============================================================================
tsv_unescape_field() {
  local s="$1"
  local out="" i=0 len ch next
  len=${#s}
  while (( i < len )); do
    ch="${s:$i:1}"
    if [[ "$ch" == '\' && $(( i + 1 )) -lt $len ]]; then
      next="${s:$(( i + 1 )):1}"
      case "$next" in
        \\) out+='\' ;;
        t) out+=$'\t' ;;
        n) out+=$'\n' ;;
        r) out+=$'\r' ;;
        *) out+="$ch$next" ;;
      esac
      i=$(( i + 2 ))
    else
      out+="$ch"
      i=$(( i + 1 ))
    fi
  done
  printf '%s' "$out"
}

run_test_8_inventory_sizes() {
  printf '\n=== Test 8: ディレクトリ構造・サイズ・ECSサービス別 TSV ===\n'
  local base="${TEST_ROOT}/t8/logs"
  local out_dir="${TEST_ROOT}/t8/out"
  local svc="${base}/front/logs/intra-web"

  mkdir -p -- "${svc}/mid/sub"
  printf 'hello\n' > "${svc}/hello.log"
  printf 'abc' > "${svc}/mid/sub/old.log"
  printf 'OUTSIDE_CONTENT_12345\n' > "${base}/outside.dat"
  ln -s -- "${base}/outside.dat" "${svc}/mid/current"
  # タブとバックスラッシュを含むファイル名が TSV で壊れないこと
  printf 'xyz' > "${svc}/tab"$'\t'"name.log"
  printf 'Q' > "${svc}/a\\b.log"
  # 本日作成のままだと削除対象が 0 件になり確認プロンプトが出ない
  touch -d "${TWO_DAYS_AGO} 10:00:00" -- \
    "${svc}/hello.log" \
    "${svc}/mid/sub/old.log" \
    "${base}/outside.dat" \
    "${svc}/tab"$'\t'"name.log" \
    "${svc}/a\\b.log"
  touch -h -d "${TWO_DAYS_AGO} 10:00:00" -- "${svc}/mid/current"

  local out
  out="$(printf 'n\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir")"
  local report="${out_dir}/delete_target_list.txt"
  assert_contains "$out" "削除をキャンセルしました" "Test8: 削除はキャンセル"
  assert_exists "$report" "Test8: レポート生成"

  local line_inv line_result
  line_inv="$(grep -n -F 'INVENTORY_TSV_BEGIN' "$report" | head -n1 | cut -d: -f1)"
  line_result="$(grep -n -F '[削除実行結果]' "$report" | head -n1 | cut -d: -f1)"
  if [[ -n "$line_inv" && -n "$line_result" && "$line_inv" -lt "$line_result" ]]; then
    pass "Test8: サイズ一覧は削除結果より前（削除前スナップショット）"
  else
    fail "Test8: サイズ一覧の位置が不正 (inv=$line_inv, result=$line_result)"
  fi

  declare -A ENTRY_KIND=()
  declare -A ENTRY_OWN=()
  declare -A ENTRY_AGG=()
  declare -A ENTRY_LINK=()
  declare -A ENTRY_DEPTH=()
  declare -A ENTRY_MTIME=()
  declare -A SERVICE_EXISTS=()
  declare -A SERVICE_BYTES=()
  local in_block=0 line
  while IFS= read -r line || [[ -n "$line" ]]; do
    if [[ "$line" == "INVENTORY_TSV_BEGIN" ]]; then
      in_block=1
      continue
    fi
    if [[ "$line" == "INVENTORY_TSV_END" ]]; then
      break
    fi
    if (( in_block == 0 )) || [[ -z "$line" || "$line" == \#* ]]; then
      continue
    fi
    # read -a は連続タブ（空のリンク先）を捨てるため、空フィールドを残して分割する
    local -a cols=()
    local rest="$line" part
    while [[ "$rest" == *$'\t'* ]]; do
      part="${rest%%$'\t'*}"
      cols+=("$part")
      rest="${rest#*$'\t'}"
    done
    cols+=("$rest")
    local kind="-"
    local i
    for i in "${!cols[@]}"; do
      cols[$i]="$(tsv_unescape_field "${cols[$i]}")"
    done
    kind="${cols[0]}"
    if [[ "$kind" == "E" && ${#cols[@]} -ge 10 ]]; then
      local path="${cols[4]}"
      ENTRY_KIND["$path"]="${cols[3]}"
      ENTRY_LINK["$path"]="${cols[5]}"
      ENTRY_OWN["$path"]="${cols[6]}"
      ENTRY_AGG["$path"]="${cols[7]}"
      ENTRY_MTIME["$path"]="${cols[8]}"
      ENTRY_DEPTH["$path"]="${cols[9]}"
    elif [[ "$kind" == "S" && ${#cols[@]} -ge 10 ]]; then
      SERVICE_EXISTS["${cols[1]}/${cols[2]}"]="${cols[4]}"
      SERVICE_BYTES["${cols[1]}/${cols[2]}"]="${cols[5]}"
    fi
  done < "$report"

  assert_eq "${ENTRY_KIND["${svc}/hello.log"]:-}" "F" "Test8: hello.log はファイル"
  assert_eq "${ENTRY_OWN["${svc}/hello.log"]:-}" "$(stat -c '%s' -- "${svc}/hello.log")" "Test8: hello.log のサイズが stat と一致"
  assert_eq "${ENTRY_DEPTH["${svc}/hello.log"]:-}" "4" "Test8: hello.log の深さ"
  assert_eq "${ENTRY_KIND["${svc}/mid/current"]:-}" "L" "Test8: current はシンボリックリンク"
  assert_eq "${ENTRY_LINK["${svc}/mid/current"]:-}" "${base}/outside.dat" "Test8: current のリンク先"
  assert_eq "${ENTRY_OWN["${svc}/mid/current"]:-}" "$(stat -c '%s' -- "${svc}/mid/current")" "Test8: リンク自身のサイズ（辿らない）"
  assert_eq "${ENTRY_KIND["${svc}"]:-}" "D" "Test8: サービスディレクトリ"
  assert_eq "${ENTRY_DEPTH["${svc}"]:-}" "3" "Test8: サービスディレクトリの深さ"

  local exp_svc exp_base
  exp_svc="$(sum_file_link_bytes "$svc")"
  exp_base="$(sum_file_link_bytes "$base")"
  assert_eq "${ENTRY_AGG["${svc}"]:-}" "$exp_svc" "Test8: サービスディレクトリサイズがファイルとリンクの合計と一致"
  assert_eq "${SERVICE_BYTES["front/intra-web"]:-}" "$exp_svc" "Test8: ECSサービス行のサイズがファイルとリンクの合計と一致"
  assert_eq "${ENTRY_AGG["${base}"]:-}" "$exp_base" "Test8: ベースディレクトリサイズがファイルとリンクの合計と一致"
  assert_eq "${SERVICE_EXISTS["front/intra-web"]:-}" "1" "Test8: intra-web は存在する"
  assert_eq "${SERVICE_EXISTS["front/intra-api"]:-}" "0" "Test8: 未作成の intra-api はなし"
  assert_eq "${SERVICE_BYTES["front/intra-api"]:-}" "0" "Test8: 未作成サービスのサイズは 0"

  local tab_path="${svc}/tab"$'\t'"name.log"
  local slash_path="${svc}/a\\b.log"
  assert_eq "${ENTRY_KIND["$tab_path"]:-}" "F" "Test8: タブ入りファイル名を復元できる"
  assert_eq "${ENTRY_OWN["$tab_path"]:-}" "$(stat -c '%s' -- "$tab_path")" "Test8: タブ入りファイルのサイズ"
  assert_eq "${ENTRY_KIND["$slash_path"]:-}" "F" "Test8: バックスラッシュ入りファイル名を復元できる"
  assert_eq "${ENTRY_OWN["$slash_path"]:-}" "1" "Test8: バックスラッシュ入りファイルのサイズ"

  local mtime_stat
  mtime_stat="$(stat -c '%y' -- "${svc}/hello.log")"
  assert_eq "${ENTRY_MTIME["${svc}/hello.log"]:-}" "${mtime_stat:0:19}" "Test8: 更新日時が秒まで一致"

  # リンク先の実体はサービス配下のサイズに混ざらない（ファイルとリンクの見かけサイズ合計で担保）。実体自体はベース直下に残る。
  assert_eq "${ENTRY_KIND["${base}/outside.dat"]:-}" "F" "Test8: リンク先ファイルは辿らず別エントリ"
  assert_eq "${ENTRY_OWN["${base}/outside.dat"]:-}" "$(stat -c '%s' -- "${base}/outside.dat")" "Test8: リンク先ファイル自身のサイズ"
}

# ==============================================================================
# Test 9: --report-only / -n は削除せず、同一テキストへ一覧と容量・構造・サイズを書く
# ==============================================================================
run_test_9_report_only() {
  printf '\n=== Test 9: レポート出力のみ (--report-only / -n) ===\n'
  local base="${TEST_ROOT}/t9/logs"
  local out_dir="${TEST_ROOT}/t9/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out_dir}/delete_target_list.txt"

  make_old_file "${svc}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/mid/gone/old_mid.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/mid/active/keep.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_symlink "active" "${svc}/mid/current"
  make_today_file "${svc}/keep_today.log" "${TODAY} 00:00:01"
  mkdir -p -- "${svc}/mid/empty_old"
  touch -d "${TWO_DAYS_AGO} 05:00:00" -- "${svc}/mid/empty_old"

  local help_out
  help_out="$(bash "$TARGET_SCRIPT" --help)"
  assert_contains "$help_out" "--report-only" "ヘルプ: --report-only を表示"
  assert_contains "$help_out" "-n, --report-only" "ヘルプ: -n を表示"
  assert_contains "$help_out" "削除は行いません" "ヘルプ: 削除しない旨"

  local rc=0
  local out
  out="$(bash "$TARGET_SCRIPT" --report-only -d "$base" -o "$out_dir" -f "delete_target_list.txt" < /dev/null)" || rc=$?
  assert_eq "$rc" "0" "--report-only は exit 0"
  assert_not_contains "$out" "を削除しますか？" "--report-only: 削除確認プロンプトを出さない"
  assert_not_contains "$out" "削除処理を開始します" "--report-only: 削除を開始しない"
  assert_not_contains "$out" "削除をキャンセルしました" "--report-only: キャンセル経路に入らない"
  assert_contains "$out" "レポート出力のみのため、削除は実行しませんでした" "--report-only: 未削除メッセージ"
  assert_contains "$out" "指定されたディレクトリに削除対象一覧ファイルを出力しました" "--report-only: 出力通知"
  assert_contains "$out" "$report" "--report-only: 出力先フルパス"
  assert_contains "$out" "[削除前のディスク容量]" "--report-only: 画面にディスク容量"
  assert_contains "$out" "${svc}" "--report-only: 画面にサービス別件数"

  assert_exists "$report" "--report-only: レポートファイル生成"
  assert_exists "${svc}/old.log" "--report-only: non-mid 旧ファイルは残る"
  assert_exists "${svc}/mid/gone/old_mid.log" "--report-only: mid 旧ファイルは残る"
  assert_exists "${svc}/mid/gone" "--report-only: 空になる予定のディレクトリも残る"
  assert_exists "${svc}/mid/empty_old" "--report-only: 空の旧ディレクトリは残る"
  assert_exists "${svc}/mid/active/keep.log" "--report-only: current 配下は残る"
  assert_exists "${svc}/mid/current" "--report-only: current リンクは残る"
  assert_exists "${svc}/keep_today.log" "--report-only: 本日ファイルは残る"

  assert_file_contains "$report" "実行モード              : レポート出力のみ (削除しない)" "レポート: 実行モード"
  assert_file_contains "$report" "ステータス: レポート出力のみ (削除未実行)" "レポート: 削除未実行ステータス"
  assert_file_not_contains "$report" "削除済みファイル数" "レポート: 削除結果の件数は書かない"
  assert_file_not_contains "$report" "[削除後のディスク容量]" "レポート: 削除後ディスク容量は書かない"
  assert_file_not_contains "$report" "ユーザー確認によりキャンセル" "レポート: キャンセル記録ではない"
  assert_file_contains "$report" "[削除前のディスク容量]" "レポート: ディスク容量節"
  assert_file_contains "$report" "--- ファイルシステム容量 (df -hP) ---" "レポート: df -hP"
  assert_file_contains "$report" "--- 対象ディレクトリ使用量 (du -sh -D) ---" "レポート: du -sh -D"
  assert_file_contains "$report" "[ディレクトリ構造・ファイルサイズ・ディレクトリサイズ]" "レポート: 構造とサイズの見出し"
  assert_file_contains "$report" "[ECSサービス別 ディレクトリサイズ]" "レポート: ECSサービス別の見出し"
  assert_file_contains "$report" "INVENTORY_TSV_BEGIN" "レポート: インベントリ開始"
  assert_file_contains "$report" "INVENTORY_TSV_END" "レポート: インベントリ終了"
  assert_file_contains "$report" $'S\tfront\tintra-web\t' "レポート: ECSサービス行"
  assert_file_contains "$report" "${svc}/old.log" "レポート: 削除対象ファイル"
  assert_file_contains "$report" "${svc}/mid/gone/old_mid.log" "レポート: mid 削除対象ファイル"
  assert_file_contains "$report" "${svc}/mid/gone" "レポート: 削除対象ディレクトリ"
  assert_file_contains "$report" "${svc}/mid/empty_old" "レポート: 空ディレクトリも削除対象一覧へ"
  assert_delete_section_not_contains "$report" "${svc}/keep_today.log" "レポート: 本日ファイルは削除対象外"
  assert_delete_section_not_contains "$report" "${svc}/mid/active/keep.log" "レポート: current 配下は削除対象外"
  assert_delete_section_not_contains "$report" "${svc}/mid/current" "レポート: current 自体は削除対象外"
  assert_file_contains "$report" "${svc}/keep_today.log" "レポート: 保持ファイルも構造一覧に含む"

  local own_size
  own_size="$(stat -c '%s' -- "${svc}/old.log")"
  assert_file_contains "$report" $'F\t'"$(printf '%s' "${svc}/old.log")"$'\t\t'"${own_size}"$'\t'"${own_size}" \
    "レポート: old.log のファイルサイズ"

  # 短い -n でも同じ契約。標準入力に y を流しても削除しない。
  local rc_short=0
  local out_short
  out_short="$(printf 'y\n' | bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir")" || rc_short=$?
  assert_eq "$rc_short" "0" "-n は exit 0"
  assert_not_contains "$out_short" "削除処理を開始します" "-n: 確認応答 y でも削除しない"
  assert_contains "$out_short" "レポート出力のみのため、削除は実行しませんでした" "-n: 未削除メッセージ"
  assert_exists "${svc}/old.log" "-n: 旧ファイルは残る"
  assert_exists "${svc}/mid/gone" "-n: 削除対象ディレクトリは残る"
  assert_file_contains "$report" "ステータス: レポート出力のみ (削除未実行)" "-n: 同一ファイルを上書きして未実行を記録"

  # 削除対象 0 件でもプロンプトせず、構造と容量は書く
  local base0="${TEST_ROOT}/t9/logs0"
  local out0="${TEST_ROOT}/t9/out0"
  local svc0="${base0}/front/logs/sf-api"
  make_today_file "${svc0}/today_only.log" "${TODAY} 12:00:00"
  local rc0=0
  local out0_text
  out0_text="$(bash "$TARGET_SCRIPT" --report-only -d "$base0" -o "$out0" < /dev/null)" || rc0=$?
  assert_eq "$rc0" "0" "0件の --report-only は exit 0"
  assert_contains "$out0_text" "削除対象のファイルおよびディレクトリはありません。" "0件: 対象なしを表示"
  assert_contains "$out0_text" "レポート出力のみのため、削除は実行しませんでした" "0件: 未削除メッセージ"
  assert_not_contains "$out0_text" "を削除しますか？" "0件: プロンプトを出さない"
  assert_exists "${svc0}/today_only.log" "0件: 本日ファイルは残る"
  assert_file_contains "${out0}/delete_target_list.txt" "削除対象ファイル総数    : 0 件" "0件レポート: ファイル 0 件"
  assert_file_contains "${out0}/delete_target_list.txt" "INVENTORY_TSV_BEGIN" "0件レポート: 構造を書く"
  assert_file_contains "${out0}/delete_target_list.txt" "[削除前のディスク容量]" "0件レポート: ディスク容量を書く"
  assert_file_contains "${out0}/delete_target_list.txt" "[ECSサービス別 ディレクトリサイズ]" "0件レポート: ECSサービス別を書く"
  assert_file_contains "${out0}/delete_target_list.txt" "ステータス: レポート出力のみ (削除未実行)" "0件レポート: 未実行ステータス"
  assert_file_not_contains "${out0}/delete_target_list.txt" "削除対象なしのため削除処理スキップ" "0件レポート: 通常モードのスキップ記録ではない"
}

# ==============================================================================
# Test 10: mid 配下の古い出力先は、レポート作成後に消さず残す
# ==============================================================================
run_test_10_keep_report_directory() {
  printf '\n=== Test 10: mid 配下の出力先ディレクトリは残す ===\n'
  local base="${TEST_ROOT}/t10/logs"
  local svc="${base}/front/logs/intra-web"
  local out_dir="${svc}/mid/keepchain/reportdir [keep]"
  mkdir -p -- "$out_dir"
  touch -d "2020-01-01 00:00:00" -- "${svc}/mid/keepchain" "$out_dir"
  make_old_file "${svc}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/mid/gone/old.log" "${TWO_DAYS_AGO} 08:00:00"
  mkdir -p -- "${svc}/mid/empty_old"
  touch -d "${TWO_DAYS_AGO} 05:00:00" -- "${svc}/mid/empty_old" "${svc}/mid/gone"

  local report="${out_dir}/delete_target_list.txt"
  local rc=0
  local out
  out="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" 2>&1)" || rc=$?
  assert_eq "$rc" "0" "出力先が mid 配下でも exit 0"
  assert_exists "$report" "レポートファイルが残る"
  assert_exists "$out_dir" "出力先ディレクトリが残る"
  assert_exists "${svc}/mid/keepchain" "出力先の親ディレクトリが残る"
  assert_not_exists "${svc}/old.log" "無関係な旧ファイルは削除する"
  assert_not_exists "${svc}/mid/gone/old.log" "無関係な mid 旧ファイルは削除する"
  assert_not_exists "${svc}/mid/gone" "無関係な空ディレクトリは削除する"
  assert_not_exists "${svc}/mid/empty_old" "兄弟の空ディレクトリは削除する"
  assert_file_contains "$report" "実行モード              : 確認後に削除" "レポート: 確認後に削除"
  assert_delete_section_not_contains "$report" "$out_dir" "削除対象に出力先ディレクトリは無い"
  assert_delete_section_not_contains "$report" "${svc}/mid/keepchain" "削除対象に出力先の親は無い"
  assert_not_contains "$out" "ディレクトリの削除に失敗しました" "出力先の削除失敗を出さない"
}

# ==============================================================================
# Test 11: current の保護範囲。全体を含む場合は警告し、mid の外の一部は注意に分ける
# ==============================================================================
run_test_11_protection_scope() {
  printf '\n=== Test 11: current の保護範囲 ===\n'

  local base="${TEST_ROOT}/t11/logs"
  local out="${TEST_ROOT}/t11/out"
  local own="${base}/front/logs/intra-web"
  local other="${base}/front/logs/intra-api"
  make_old_file "${own}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${other}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  mkdir -p -- "${own}/mid"
  ln -s -- ".." "${own}/mid/current"
  touch -h -d "${TWO_DAYS_AGO} 08:00:00" -- "${own}/mid/current"

  local rc=0
  local text
  text="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out" 2>&1)" || rc=$?
  assert_eq "$rc" "0" "サービス全体を指す current でも exit 0"
  assert_exists "${own}/old.log" "サービス全体保護: 自サービスの古いファイルは残る"
  assert_not_exists "${other}/old.log" "サービス全体保護: 他サービスの古いファイルは消える"
  assert_file_contains "${out}/delete_target_list.txt" "サービスディレクトリ全体を含む" "レポート: サービス全体の警告"
  assert_contains "$text" "サービスディレクトリ全体を含む" "画面: サービス全体の警告"
  assert_file_not_contains "${out}/delete_target_list.txt" "[保護範囲の注意]" "サービス全体は保護範囲の注意ではなくスキャン警告"

  local base2="${TEST_ROOT}/t11/logs2"
  local out2="${TEST_ROOT}/t11/out2"
  local front2="${base2}/front/logs/intra-web"
  local back2="${base2}/back/logs/sf-api"
  make_old_file "${front2}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${back2}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  mkdir -p -- "${front2}/mid"
  ln -s -- "$base2" "${front2}/mid/current"
  touch -h -d "${TWO_DAYS_AGO} 08:00:00" -- "${front2}/mid/current"
  rc=0
  text="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base2" -o "$out2" 2>&1)" || rc=$?
  assert_eq "$rc" "0" "ベース全体を指す current でも exit 0"
  assert_exists "${front2}/old.log" "ベース全体保護: front の古いファイルは残る"
  assert_exists "${back2}/old.log" "ベース全体保護: back の古いファイルは残る"
  assert_file_contains "${out2}/delete_target_list.txt" "ベースディレクトリ以上を含む" "レポート: ベース全体の警告"

  local base3="${TEST_ROOT}/t11/logs3"
  local out3="${TEST_ROOT}/t11/out3"
  local svc3="${base3}/front/logs/intra-web"
  make_old_file "${svc3}/outside_keep/keep.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc3}/remove.log" "${TWO_DAYS_AGO} 08:00:00"
  mkdir -p -- "${svc3}/mid"
  ln -s -- "../outside_keep" "${svc3}/mid/current"
  touch -h -d "${TWO_DAYS_AGO} 08:00:00" -- "${svc3}/mid/current"
  rc=0
  text="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base3" -o "$out3" 2>&1)" || rc=$?
  assert_eq "$rc" "0" "mid の外を指す current は exit 0"
  assert_exists "${svc3}/outside_keep/keep.log" "mid の外: リンク先は残る"
  assert_not_exists "${svc3}/remove.log" "mid の外: リンク先以外は消える"
  assert_file_contains "${out3}/delete_target_list.txt" "[保護範囲の注意]" "レポート: 保護範囲の注意"
  assert_file_contains "${out3}/delete_target_list.txt" "current のリンク先が mid の外です" "レポート: mid の外である旨"
  assert_contains "$text" "これはスキャンエラーではありません" "画面: 保護範囲の注意はスキャンエラーではない"
  assert_file_contains "${out3}/delete_target_list.txt" "スキャン警告件数        : 0" "mid の外だけではスキャン警告にしない"
  assert_file_not_contains "${out3}/delete_target_list.txt" "[スキャン警告詳細]" "mid の外だけでは警告詳細を出さない"

  local base4="${TEST_ROOT}/t11/logs4"
  local out4="${TEST_ROOT}/t11/out4"
  local svc4="${base4}/front/logs/intra-web"
  make_old_file "${svc4}/mid/active/keep.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc4}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  ln -s -- "active" "${svc4}/mid/current"
  touch -h -d "${TWO_DAYS_AGO} 08:00:00" -- "${svc4}/mid/current"
  rc=0
  text="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base4" -o "$out4" 2>&1)" || rc=$?
  assert_eq "$rc" "0" "通常の current は exit 0"
  assert_not_exists "${svc4}/old.log" "通常 current: 古いファイルは消える"
  assert_exists "${svc4}/mid/active/keep.log" "通常 current: リンク先は残る"
  assert_file_not_contains "${out4}/delete_target_list.txt" "[保護範囲の注意]" "通常 current: 保護範囲の注意は無い"
  assert_file_not_contains "${out4}/delete_target_list.txt" "サービスディレクトリ全体" "通常 current: サービス全体の警告は無い"
  assert_file_contains "${out4}/delete_target_list.txt" "スキャン警告件数        : 0" "通常 current: スキャン警告 0"

  local base5="${TEST_ROOT}/t11/logs5"
  local out5="${TEST_ROOT}/t11/out5"
  local svc5="${base5}/front/logs/intra-web"
  make_old_file "${svc5}/mid/old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc5}/outside_mid.log" "${TWO_DAYS_AGO} 08:00:00"
  ln -s -- "." "${svc5}/mid/current"
  touch -h -d "${TWO_DAYS_AGO} 08:00:00" -- "${svc5}/mid/current"
  rc=0
  text="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base5" -o "$out5" 2>&1)" || rc=$?
  assert_eq "$rc" "0" "mid 全体を指す current でも exit 0"
  assert_exists "${svc5}/mid/old.log" "mid 全体保護: mid 配下の古いファイルは残る"
  assert_not_exists "${svc5}/outside_mid.log" "mid 全体保護: mid の外の古いファイルは消える"
  assert_file_contains "${out5}/delete_target_list.txt" "mid ディレクトリ全体です" "レポート: mid 全体の警告"

  local base6="${TEST_ROOT}/t11/logs6"
  local out6="${TEST_ROOT}/t11/out6"
  local own6="${base6}/front/logs/intra-web"
  local sibling6="${base6}/front/logs/intra-api"
  local other6="${base6}/back/logs/sf-api"
  make_old_file "${own6}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${sibling6}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${other6}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  mkdir -p -- "${own6}/mid"
  ln -s -- "../.." "${own6}/mid/current"
  touch -h -d "${TWO_DAYS_AGO} 08:00:00" -- "${own6}/mid/current"
  rc=0
  text="$(printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base6" -o "$out6" 2>&1)" || rc=$?
  assert_eq "$rc" "0" "サービスより広い current でも exit 0"
  assert_exists "${own6}/old.log" "広い保護: 自サービスの古いファイルは残る"
  assert_exists "${sibling6}/old.log" "広い保護: 同じ logs 配下の兄弟サービスも残る"
  assert_not_exists "${other6}/old.log" "広い保護: 範囲外の back は消える"
  assert_file_contains "${out6}/delete_target_list.txt" "サービスディレクトリより広い範囲を含む" "レポート: サービスより広い警告"
  assert_contains "$text" "サービスディレクトリより広い範囲を含む" "画面: サービスより広い警告"
  assert_file_not_contains "${out6}/delete_target_list.txt" "サービスディレクトリ全体を含む" "広い保護はサービス全体の文言と分けない"
  assert_file_not_contains "${out6}/delete_target_list.txt" "[保護範囲の注意]" "広い保護はスキャン警告であり注意ではない"
  assert_file_contains "${out6}/delete_target_list.txt" "スキャン警告件数        : 1" "広い保護: スキャン警告は 1 件"
}

run_test_13_refuse_script_output() {
  printf '\n=== Test 13: 出力先がスクリプト本体なら拒否する ===\n'
  local tool_dir="${TEST_ROOT}/t13/tool"
  local link_dir="${TEST_ROOT}/t13/link"
  local base="${TEST_ROOT}/t13/logs"
  mkdir -p -- "$tool_dir" "$link_dir" "$base"
  local copy="${tool_dir}/cleanup_logs.sh"
  cp -- "$TARGET_SCRIPT" "$copy"
  chmod +x -- "$copy"

  local rc=0
  local text
  text="$(bash "$copy" -d "$base" -o "$tool_dir" -f "cleanup_logs.sh" 2>&1)" || rc=$?
  assert_eq "$rc" "2" "同じパスへの出力は exit 2"
  assert_contains "$text" "スクリプト本体と同じ" "同じパスへの出力を拒否する"
  assert_file_contains "$copy" "#!/bin/bash" "同じパスを拒否したあともスクリプトが残る"

  ln -- "$copy" "${link_dir}/report.txt"
  rc=0
  text="$(bash "$copy" -d "$base" -o "$link_dir" -f "report.txt" 2>&1)" || rc=$?
  assert_eq "$rc" "2" "ハードリンクへの出力は exit 2"
  assert_file_contains "$copy" "#!/bin/bash" "ハードリンクを拒否したあともスクリプトが残る"

  rm -f -- "${link_dir}/report.txt"
  ln -s -- "$copy" "${link_dir}/report.txt"
  rc=0
  text="$(bash "$copy" -d "$base" -o "$link_dir" -f "report.txt" 2>&1)" || rc=$?
  assert_eq "$rc" "2" "スクリプトへのシンボリックリンク出力は exit 2"
  assert_file_contains "$copy" "#!/bin/bash" "シンボリックリンクを拒否したあともスクリプトが残る"
}

run_test_12_inventory_depth() {
  printf '\n=== Test 12: 構造一覧の深さ制限と進捗 ===\n'
  local base="${TEST_ROOT}/t12/logs" out_dir="${TEST_ROOT}/t12/out"
  local svc="${base}/front/logs/intra-web" report="${TEST_ROOT}/t12/out/delete_target_list.txt"
  make_old_file "${svc}/mid/deep/old.log"
  local text depth rc
  for depth in 0 3 4; do
    text="$(bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" --max-depth="$depth" 2>&1)"
    assert_file_contains "$report" $'H\tmax_depth\t'"$depth" "深さ ${depth}: TSV に制限を記録"
    assert_file_contains "$report" "部分集計" "深さ ${depth}: 部分集計を明示"
    assert_contains "$(delete_target_section "$report")" "${svc}/mid/deep/old.log" "深さ ${depth}: 削除対象は全深度"
    assert_contains "$text" "ディレクトリ構造の取得を開始" "深さ ${depth}: 取得開始を表示"
    assert_contains "$text" "ファイルとシンボリックリンクのサイズを集計" "深さ ${depth}: サイズ集計の開始を表示"
    assert_contains "$text" "ディレクトリ構造の並べ替えが完了" "深さ ${depth}: 完了を表示"
    if awk -F '\t' -v max="$depth" '$1 == "E" && $10 > max { bad=1 } END { exit bad }' "$report"; then
      pass "深さ ${depth}: 構造行は上限以内"
    else
      fail "深さ ${depth}: 上限より深い構造行がある"
    fi
  done
  assert_file_contains "$report" $'E\tfront\tintra-web\tD\t'"${svc}/mid"$'\t' "深さ 4: 境界のディレクトリを含む"
  assert_file_not_contains "$report" $'E\tfront\tintra-web\tD\t'"${svc}/mid/deep"$'\t' "深さ 4: 境界より下を含まない"

  local svc_own svc_total root_own root_total
  svc_own="$(stat -c '%s' "$svc")"
  svc_total="$(sum_file_link_bytes "$svc")"
  root_own="$(stat -c '%s' "$base")"
  root_total="$(sum_file_link_bytes "$base")"
  if (( svc_total > 0 && root_total > 0 )); then
    pass "深さ制限の検証データは配下にサイズを持つ"
  else
    fail "深さ制限の検証データは配下にサイズを持つ (svc_own=${svc_own} svc_total=${svc_total} root_own=${root_own} root_total=${root_total})"
  fi

  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" --max-depth 3 >/dev/null 2>&1
  assert_file_contains "$report" $'S\tfront\tintra-web\t'"${svc}"$'\t1\t'"${svc_total}"$'\t0\t1\t0\t0' "深さ 3: サービスのサイズは配下すべての合計、件数は部分集計"
  assert_file_contains "$report" $'E\tfront\tintra-web\tD\t'"${svc}"$'\t\t'"${svc_own}"$'\t'"${svc_total}"$'\t' "深さ 3: ディレクトリの集計サイズはファイルとリンクの合計と一致"

  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" --max-depth 2 >/dev/null 2>&1
  assert_file_contains "$report" $'S\tfront\tintra-web\t'"${svc}"$'\t1\t'"${svc_total}"$'\t0\t0\t0\t0' "深さ 2: 構造に出ないサービスもサイズは合計値"

  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" --max-depth 0 >/dev/null 2>&1
  assert_file_contains "$report" $'E\t-\t-\tD\t'"${base}"$'\t\t'"${root_own}"$'\t'"${root_total}"$'\t' "深さ 0: ベースのサイズは配下すべての合計"

  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" >/dev/null 2>&1
  assert_file_contains "$report" $'S\tfront\tintra-web\t'"${svc}"$'\t1\t'"${svc_total}"$'\t1\t' "深さ無制限: サービスのサイズも同じ値になる"
  assert_file_contains "$report" $'E\t-\t-\tD\t'"${base}"$'\t\t'"${root_own}"$'\t'"${root_total}"$'\t' "深さ無制限: ベースのサイズも同じ値になる"
  for depth in -1 abc '' 9999999999; do
    rc=0
    bash "$TARGET_SCRIPT" --max-depth="$depth" >/dev/null 2>&1 || rc=$?
    assert_eq "$rc" 2 "不正な深さ [${depth}] を拒否"
  done
  rc=0
  bash "$TARGET_SCRIPT" --max-depth >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" 2 "深さの値省略を拒否"

  local bin="${TEST_ROOT}/t12/bin"
  mkdir -p "$bin"
  cat > "${bin}/find" <<'EOF'
#!/bin/bash
for arg in "$@"; do
  if [[ "$arg" == -printf && "$*" == *'%TY-'* ]]; then
    sleep 6
    break
  fi
done
exec /usr/bin/find "$@"
EOF
  chmod +x "${bin}/find"
  text="$(PATH="${bin}:$PATH" bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" --max-depth 0 2>&1)"
  assert_contains "$text" "ディレクトリ構造を取得中: 0 件" "取得待ちの間も進捗を表示"
}


# ==============================================================================
# Test 14: 同じベースディレクトリへの同時実行をロックする
# ==============================================================================
run_test_14_concurrent_lock() {
  printf '\n=== Test 14: 同時実行ロック ===\n'
  local base="${TEST_ROOT}/t14/logs" out_dir="${TEST_ROOT}/t14/out"
  mkdir -p -- "$base" "$out_dir"
  if ! command -v flock >/dev/null 2>&1; then
    # flock が無い環境では、スクリプト側の mkdir フォールバックを直接は検証せずスキップ扱いにしない。
    # ここでは flock なしでも単体実行できることだけ確認する。
    local rc=0
    bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" >/dev/null 2>&1 || rc=$?
    assert_eq "$rc" 0 "flock が無くても単体実行できる"
    return 0
  fi

  local base_real hash lock
  base_real="$(readlink -f -- "$base")"
  hash="$(printf '%s' "$base_real" | sha256sum | awk '{print $1}')"
  if [[ -d /var/lock && -w /var/lock ]]; then
    lock="/var/lock/cleanup_logs.${hash}.lock"
  else
    lock="${out_dir}/.cleanup_logs.${hash}.lock"
  fi
  : >> "$lock"
  local fd
  exec {fd}>"$lock"
  if ! flock -n "$fd"; then
    fail "テスト用にロックを取得できません: ${lock}"
    exec {fd}>&-
    return 0
  fi

  local rc=0 text
  text="$(bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" 2>&1)" || rc=$?
  assert_eq "$rc" 1 "ロック中の実行は exit 1"
  assert_contains "$text" "別の実行が進行中です" "ロック中は同時実行を拒否する"

  exec {fd}>&-
  rc=0
  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" 0 "ロック解放後は実行できる"
}

# レポートの INVENTORY TSV から、E 行のパス (5 列目) を出現順に取り出す (エスケープのまま)
inventory_paths_in_order() {
  awk -F '\t' '/^INVENTORY_TSV_BEGIN/ { f = 1; next } /^INVENTORY_TSV_END/ { f = 0 } f && $1 == "E" { print $5 }' "$1"
}

# 指定した行が、この順で現れるか (間に別の行があってもよい)
assert_lines_in_order() {
  local haystack="$1" msg="$2"
  shift 2
  local expected prev=0 line_no
  for expected in "$@"; do
    line_no="$(grep -n -x -F -- "$expected" <<< "$haystack" | head -n1 | cut -d: -f1)"
    if [[ -z "$line_no" || "$line_no" -le "$prev" ]]; then
      fail "$msg (順序不正または欠落: $expected, 行=${line_no:-なし}, 直前=$prev)"
      return 0
    fi
    prev="$line_no"
  done
  pass "$msg"
}

# レポートが書き終わるまで待つ (最大約 60 秒)
wait_for_report_end() {
  local report="$1" i
  for (( i = 0; i < 600; i++ )); do
    if grep -q '^INVENTORY_TSV_END$' "$report" 2>/dev/null; then
      return 0
    fi
    sleep 0.1
  done
  return 1
}

# ==============================================================================
# Test 15: 構造一覧の階層順・改行を含む名前・表示サイズの丸め
# ==============================================================================
run_test_15_tree_order_and_special_names() {
  printf '\n=== Test 15: 構造一覧の階層順・改行を含む名前・表示サイズの丸め ===\n'
  local base="${TEST_ROOT}/t15/logs"
  local out_dir="${TEST_ROOT}/t15/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out_dir}/delete_target_list.txt"

  make_today_file "${svc}/app/x.log"
  make_today_file "${svc}/app.log"
  make_today_file "${svc}/app-old"
  # 1520436 バイト = 1.45000076 MB。単位ごとに切り捨てて丸めると 1.4 MB になってしまう
  mkdir -p -- "${base}/back/logs/sf-api"
  head -c 1520436 /dev/zero > "${base}/back/logs/sf-api/big.bin"
  # 改行を含む名前 (NUL 区切りで読む経路)
  local lf_file="${svc}/line"$'\n'"break.log"
  local lf_dir="${svc}/mid/run"$'\n'"x"
  make_old_file "$lf_file" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${lf_dir}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  touch -d "${TWO_DAYS_AGO} 08:00:00" -- "$lf_dir"

  local rc=0
  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test15: レポート出力は exit 0"

  local paths
  paths="$(inventory_paths_in_order "$report")"
  assert_lines_in_order "$paths" "Test15: 構造一覧は親の直後に子が続く階層順" \
    "${svc}" "${svc}/app" "${svc}/app/x.log" "${svc}/app-old" "${svc}/app.log"
  assert_lines_in_order "$paths" "Test15: ベースが先頭、サービスはその後" "${base}" "${base}/back" "${base}/front"
  assert_file_contains "$report" $'back/sf-api\t存在\t1520436\t1.5 MB\t' "Test15: 1520436 バイトは 1.5 MB と表示する"
  assert_file_contains "$report" "並び順" "Test15: 構造一覧の並び順を明記"

  assert_file_contains "$report" "${svc}/line\\nbreak.log" "Test15: 改行を含むファイル名は \\n にエスケープして TSV に書く"
  assert_file_contains "$report" "${svc}/mid/run\\nx/old.log" "Test15: 改行を含むディレクトリ配下もエスケープする"
  assert_file_contains "$report" "削除対象ファイル総数    : 2 件" "Test15: 改行を含む名前も削除対象に数える"
  assert_file_contains "$report" "削除対象ディレクトリ総数: 1 件" "Test15: 改行を含むディレクトリも削除対象に数える"

  rc=0
  printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test15: 削除実行は exit 0"
  assert_not_exists "$lf_file" "Test15: 改行を含むファイルを削除"
  assert_not_exists "$lf_dir" "Test15: 改行を含むディレクトリを削除"
  assert_exists "${svc}/app/x.log" "Test15: 本日のファイルは残る"
}

# ==============================================================================
# Test 16: 確認から削除までの間の変化を、削除の直前に確かめる
# ==============================================================================
run_test_16_recheck_before_delete() {
  printf '\n=== Test 16: 削除直前の再確認 (本日更新・消失・空でなくなったディレクトリ) ===\n'
  local base="${TEST_ROOT}/t16/logs"
  local out_dir="${TEST_ROOT}/t16/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out_dir}/delete_target_list.txt"

  make_old_file "${svc}/touched_after_scan.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/normal_old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/mid/gets_new_file/old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/mid/vanishes/old.log" "${TWO_DAYS_AGO} 08:00:00"
  touch -d "${TWO_DAYS_AGO} 08:00:00" -- "${svc}/mid/gets_new_file" "${svc}/mid/vanishes"

  local rc=0 out
  out="$( {
      # レポートを書き終えて確認待ちになってから、スキャン後の変化を起こして y を送る
      wait_for_report_end "$report" || true
      touch -- "${svc}/touched_after_scan.log"
      printf 'new\n' > "${svc}/mid/gets_new_file/new_today.log"
      rm -f -- "${svc}/mid/vanishes/old.log"
      printf 'y\n'
    } | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" 2>&1 )" || rc=$?

  assert_eq "$rc" "0" "Test16: スキップだけなら exit 0"
  assert_exists "${svc}/touched_after_scan.log" "Test16: スキャン後に本日更新されたファイルは削除しない"
  assert_not_exists "${svc}/normal_old.log" "Test16: 変化していない古いファイルは削除する"
  assert_exists "${svc}/mid/gets_new_file/new_today.log" "Test16: 新しく増えたファイルは残る"
  assert_not_exists "${svc}/mid/gets_new_file/old.log" "Test16: 同じディレクトリの古いファイルは削除する"
  assert_exists "${svc}/mid/gets_new_file" "Test16: 空でなくなったディレクトリは残す"
  assert_not_exists "${svc}/mid/vanishes" "Test16: 空のままのディレクトリは削除する"

  assert_file_contains "$report" $'F\tスキップ\t'"${svc}/touched_after_scan.log"$'\tスキャン後に更新' "Test16: 本日更新のスキップ理由を書く"
  assert_file_contains "$report" $'F\tスキップ\t'"${svc}/mid/vanishes/old.log"$'\t既に存在しません' "Test16: 消えていたファイルの理由を書く"
  assert_file_contains "$report" $'D\tスキップ\t'"${svc}/mid/gets_new_file"$'\t空ではない' "Test16: 空でないディレクトリの理由を書く"
  assert_file_contains "$report" "削除済みファイル数      : 2 件 (スキップ: 2 件, 失敗: 0 件)" "Test16: ファイルの件数"
  assert_file_contains "$report" "削除済みディレクトリ数  : 1 件 (スキップ: 1 件, 失敗: 0 件)" "Test16: ディレクトリの件数"
  assert_file_contains "$report" "ステータス: 削除を実行しました (一部は未削除: 失敗 0 件, スキップ 3 件" "Test16: 実行ステータスに未削除の内訳を書く"
  assert_contains "$out" "ファイルをスキップしました: ${svc}/touched_after_scan.log" "Test16: 画面にもスキップを表示"
  assert_not_contains "$out" "削除に失敗しました" "Test16: スキップを失敗として表示しない"
}

# ==============================================================================
# Test 17: 確認待ちで中断されたら [削除実行結果] に中断を記録する
# ==============================================================================
run_test_17_interrupt_records_status() {
  printf '\n=== Test 17: 中断 (SIGTERM) の記録 ===\n'
  local base="${TEST_ROOT}/t17/logs"
  local out_dir="${TEST_ROOT}/t17/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out_dir}/delete_target_list.txt"
  local fifo="${TEST_ROOT}/t17/stdin.fifo"
  make_old_file "${svc}/old.log" "${TWO_DAYS_AGO} 08:00:00"
  mkfifo -- "$fifo"

  bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" < "$fifo" > "${TEST_ROOT}/t17/screen.txt" 2>&1 &
  local pid=$!
  local wfd
  # 書き込み側を開いておくと、スクリプトの read は EOF にならず確認待ちで止まる
  exec {wfd}>"$fifo"
  wait_for_report_end "$report" || true
  sleep 0.5
  kill -TERM "$pid" 2>/dev/null || true
  local rc=0
  wait "$pid" || rc=$?
  exec {wfd}>&-

  assert_eq "$rc" "143" "Test17: SIGTERM では exit 143"
  assert_exists "${svc}/old.log" "Test17: 確認待ちで中断したら削除しない"
  assert_file_contains "$report" "ステータス: 中断 (削除前にシグナル SIGTERM を受信しました。削除は実行していません)" "Test17: 中断をレポートに記録"
  assert_file_contains "${TEST_ROOT}/t17/screen.txt" "シグナル SIGTERM を受信したため終了します" "Test17: 画面にも中断を表示"

  rc=0
  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test17: 中断後もロックは解放されている"
  local leftovers
  leftovers="$(find "${TMPDIR:-/tmp}" -maxdepth 1 -name 'cleanup_logs.*' -newer "$fifo" -type d 2>/dev/null | wc -l)"
  assert_eq "$leftovers" "0" "Test17: 一時ディレクトリを残さない"
}

# ==============================================================================
# Test 18: flock が無いとき (mkdir ロック)。他の実行のロックを消さない
# ==============================================================================
run_test_18_mkdir_lock_fallback() {
  printf '\n=== Test 18: mkdir によるロック (flock なし) ===\n'
  local base="${TEST_ROOT}/t18/logs"
  local out_dir="${TEST_ROOT}/t18/out"
  local fakebin="${TEST_ROOT}/t18/bin"
  mkdir -p -- "$base" "$out_dir" "$fakebin"
  local cmd cmd_path
  for cmd in bash sh env find xargs sort tr wc cut paste cat cp mv chmod mktemp readlink dirname basename \
    date df du sha256sum cksum rm rmdir mkdir sleep head; do
    cmd_path="$(command -v "$cmd")"
    ln -s -- "$cmd_path" "${fakebin}/${cmd}"
  done

  local base_real hash lock_dir
  base_real="$(readlink -f -- "$base")"
  hash="$(printf '%s' "$base_real" | sha256sum | awk '{print $1}')"
  if [[ -d /var/lock && -w /var/lock ]]; then
    lock_dir="/var/lock/cleanup_logs.${hash}.lock.dir"
  else
    lock_dir="${out_dir}/.cleanup_logs.${hash}.lock.dir"
  fi
  rm -rf -- "$lock_dir"

  # 生きている別プロセスのロック
  mkdir -- "$lock_dir"
  printf '%s\n' "$$" > "${lock_dir}/pid"
  local rc=0 text
  text="$(PATH="$fakebin" bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" 2>&1)" || rc=$?
  assert_eq "$rc" "1" "Test18: 他の実行中は exit 1"
  assert_contains "$text" "別の実行が進行中です" "Test18: 同時実行を拒否する"
  assert_exists "${lock_dir}/pid" "Test18: 拒否したとき他の実行のロックを消さない"

  # 終了済みプロセスのロックは回収する
  local stale_pid
  sleep 0 &
  stale_pid=$!
  wait "$stale_pid" || true
  printf '%s\n' "$stale_pid" > "${lock_dir}/pid"
  rc=0
  PATH="$fakebin" bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test18: 古いロックを回収して実行できる"
  assert_not_exists "$lock_dir" "Test18: 実行後に自分のロックを外す"
  rm -rf -- "$lock_dir"
}

# ==============================================================================
# Test 19: ベースがシンボリックリンクのとき実パスを記録する
# ==============================================================================
run_test_19_base_real_path() {
  printf '\n=== Test 19: ベースの実パス ===\n'
  local real="${TEST_ROOT}/t19/real_logs"
  local link="${TEST_ROOT}/t19/link_logs"
  local out_dir="${TEST_ROOT}/t19/out"
  local report="${out_dir}/delete_target_list.txt"
  mkdir -p -- "${real}/front/logs/intra-web"
  ln -s -- "$real" "$link"
  local real_resolved
  real_resolved="$(readlink -f -- "$real")"

  bash "$TARGET_SCRIPT" -n -d "$link" -o "$out_dir" > /dev/null 2>&1
  assert_file_contains "$report" "ベースの実パス          : ${real_resolved}" "Test19: 実パスを見出しに書く"
  assert_file_contains "$report" $'H\tbase_dir_real\t'"${real_resolved}" "Test19: 実パスを TSV の見出しに書く"

  bash "$TARGET_SCRIPT" -n -d "$real" -o "$out_dir" > /dev/null 2>&1
  assert_file_not_contains "$report" "ベースの実パス" "Test19: 実パスと同じなら書かない"
}

# ==============================================================================
# Test 20: current のリンク先の末尾に / があっても中間リンクを守る
# ==============================================================================
run_test_20_trailing_slash_chain() {
  printf '\n=== Test 20: 末尾 / 付きの多段 current ===\n'
  local base="${TEST_ROOT}/t20/logs"
  local out_dir="${TEST_ROOT}/t20/out"
  local svc="${base}/front/logs/intra-web"
  make_old_file "${svc}/mid/actual/a.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_symlink "actual" "${svc}/mid/latest"
  make_old_symlink "latest/" "${svc}/mid/current"
  make_old_file "${svc}/mid/obsolete/b.log" "${TWO_DAYS_AGO} 08:00:00"

  local rc=0
  printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test20: exit 0"
  assert_exists "${svc}/mid/latest" "Test20: 中間リンク latest は削除しない"
  assert_exists "${svc}/mid/actual/a.log" "Test20: 最終リンク先は削除しない"
  assert_exists "${svc}/mid/current" "Test20: current は削除しない"
  assert_not_exists "${svc}/mid/obsolete" "Test20: 無関係な古いディレクトリは削除する"
}

# ==============================================================================
# Test 21: まとめて削除するときの区切り (2000 件) をまたいでも正しく削除する
# ==============================================================================
run_test_21_batch_delete() {
  printf '\n=== Test 21: 大量削除 (区切りをまたぐ件数) ===\n'
  local base="${TEST_ROOT}/t21/logs"
  local out_dir="${TEST_ROOT}/t21/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out_dir}/delete_target_list.txt"
  mkdir -p -- "${svc}/bulk" "${svc}/mid/chain" "${svc}/mid/deep/a/b/c"
  local i
  for (( i = 1; i <= 2500; i++ )); do
    : > "${svc}/bulk/f_${i}.log"
  done
  mkdir -- "${svc}/mid/chain/d_"{1..2100}
  find "${svc}/bulk" "${svc}/mid" -mindepth 1 -exec touch -d "${TWO_DAYS_AGO} 08:00:00" -- {} +

  local rc=0
  printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" > /dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test21: exit 0"
  assert_file_contains "$report" "削除対象ファイル総数    : 2500 件" "Test21: ファイル 2500 件が対象"
  assert_file_contains "$report" "削除対象ディレクトリ総数: 2105 件" "Test21: ディレクトリ 2105 件が対象"
  assert_file_contains "$report" "削除済みファイル数      : 2500 件 (スキップ: 0 件, 失敗: 0 件)" "Test21: ファイルをすべて削除"
  assert_file_contains "$report" "削除済みディレクトリ数  : 2105 件 (スキップ: 0 件, 失敗: 0 件)" "Test21: 子から親の順にすべて削除"
  assert_file_contains "$report" "ステータス: 削除を実行しました" "Test21: 実行ステータスを書く"
  assert_exists "${svc}/bulk" "Test21: mid 以外のディレクトリは残す"
  assert_exists "${svc}/mid" "Test21: mid 自体は残す"
  assert_not_exists "${svc}/mid/chain" "Test21: 空になった親も削除"
  assert_not_exists "${svc}/mid/deep" "Test21: 入れ子の空ディレクトリも削除"
  local remaining
  remaining="$(find "${svc}/bulk" -type f | wc -l)"
  assert_eq "$remaining" "0" "Test21: 古いファイルは残っていない"
}

# ==============================================================================
# Test 22: 読めない mid 配下のディレクトリは、空とみなして削除対象にしない
# ==============================================================================
run_test_22_unreadable_dir_not_empty() {
  printf '\n=== Test 22: 読めないディレクトリ ===\n'
  if (( EUID == 0 )); then
    pass "Test22: root では読み取り権限の検証を省略"
    return 0
  fi
  local base="${TEST_ROOT}/t22/logs"
  local out_dir="${TEST_ROOT}/t22/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out_dir}/delete_target_list.txt"
  make_old_file "${svc}/mid/locked_dir/inner.log" "${TWO_DAYS_AGO} 08:00:00"
  touch -d "${TWO_DAYS_AGO} 08:00:00" -- "${svc}/mid/locked_dir"
  chmod 000 -- "${svc}/mid/locked_dir"
  local rc=0
  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" > /dev/null 2>&1 || rc=$?
  chmod 755 -- "${svc}/mid/locked_dir"
  assert_eq "$rc" "0" "Test22: exit 0"
  assert_delete_section_not_contains "$report" "${svc}/mid/locked_dir" "Test22: 中身が分からないディレクトリは削除対象にしない"
  assert_file_contains "$report" "mid 配下のログ検索中にエラーが発生しました" "Test22: 読めなかったことはスキャン警告に書く"
}

# ==============================================================================
# Test 23: 別サービス全体保護のスキャン警告 (Bug 1) と --fail-on-scan-warning (改善 3)
# ==============================================================================
run_test_23_other_service_warning_and_exit3() {
  printf '\n=== Test 23: 別サービス全体保護の警告と --fail-on-scan-warning ===\n'

  # 1. 兄弟サービス全体 (front/intra-web -> front/intra-api)
  local base1="${TEST_ROOT}/t23/logs1" out1="${TEST_ROOT}/t23/out1"
  make_old_file "${base1}/front/logs/intra-web/own_old.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${base1}/front/logs/intra-api/sibling_old.log" "${TWO_DAYS_AGO} 08:00:00"
  mkdir -p -- "${base1}/front/logs/intra-web/mid"
  make_old_symlink "../../intra-api" "${base1}/front/logs/intra-web/mid/current"

  local rc=0
  printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base1" -o "$out1" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test23: 兄弟サービス全体保護 (既定) は exit 0"
  assert_exists "${base1}/front/logs/intra-api/sibling_old.log" "Test23: 兄弟サービスの古いファイルは残る"
  assert_not_exists "${base1}/front/logs/intra-web/own_old.log" "Test23: 自サービスの古いファイルは削除"
  assert_file_contains "${out1}/delete_target_list.txt" "別のサービスディレクトリ全体" "Test23: 兄弟サービス全体保護の警告文"
  assert_file_contains "${out1}/delete_target_list.txt" "front/intra-api" "Test23: 対象サービス名を列挙"
  assert_file_contains "${out1}/delete_target_list.txt" "スキャン警告件数        : 1" "Test23: スキャン警告 1 件"
  assert_file_not_contains "${out1}/delete_target_list.txt" "[保護範囲の注意]" "Test23: 兄弟サービス全体は保護範囲の注意に入れない"

  # --fail-on-scan-warning 有りで exit 3
  rc=0
  bash "$TARGET_SCRIPT" -n --fail-on-scan-warning -d "$base1" -o "$out1" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "3" "Test23: --fail-on-scan-warning 指定で警告ありは exit 3"

  # 2. 別 tier の logs (back/intra-web -> front/logs)
  local base2="${TEST_ROOT}/t23/logs2" out2="${TEST_ROOT}/t23/out2"
  make_old_file "${base2}/front/logs/intra-web/f1.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${base2}/front/logs/sf-api/f2.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${base2}/back/logs/intra-web/b1.log" "${TWO_DAYS_AGO} 08:00:00"
  mkdir -p -- "${base2}/back/logs/intra-web/mid"
  make_old_symlink "../../../../front/logs" "${base2}/back/logs/intra-web/mid/current"

  rc=0
  printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base2" -o "$out2" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test23: 別 tier logs 保護は exit 0"
  assert_exists "${base2}/front/logs/intra-web/f1.log" "Test23: front/intra-web が残る"
  assert_exists "${base2}/front/logs/sf-api/f2.log" "Test23: front/sf-api が残る"
  assert_not_exists "${base2}/back/logs/intra-web/b1.log" "Test23: back 側は削除"
  assert_file_contains "${out2}/delete_target_list.txt" "別のサービスディレクトリ全体" "Test23: 別 tier logs も別サービス全体警告"
  assert_file_contains "${out2}/delete_target_list.txt" "スキャン警告件数        : 1" "Test23: 複数サービスでも警告 1 件にまとめる"
  assert_file_not_contains "${out2}/delete_target_list.txt" "[保護範囲の注意]" "Test23: 別 tier logs は注意ではない"

  # 3. 別サービスの一部サブディレクトリのみ -> [保護範囲の注意]、警告 0、--fail-on-scan-warning でも exit 0
  local base3="${TEST_ROOT}/t23/logs3" out3="${TEST_ROOT}/t23/out3"
  make_old_file "${base3}/front/logs/intra-api/sub/keep.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${base3}/front/logs/intra-api/remove.log" "${TWO_DAYS_AGO} 08:00:00"
  mkdir -p -- "${base3}/front/logs/intra-web/mid"
  make_old_symlink "../../intra-api/sub" "${base3}/front/logs/intra-web/mid/current"

  rc=0
  printf 'y\n' | bash "$TARGET_SCRIPT" --fail-on-scan-warning -d "$base3" -o "$out3" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test23: 別サービスの一部だけなら警告 0 で --fail-on-scan-warning も exit 0"
  assert_exists "${base3}/front/logs/intra-api/sub/keep.log" "Test23: サブディレクトリ配下は残る"
  assert_not_exists "${base3}/front/logs/intra-api/remove.log" "Test23: サブディレクトリ外は削除"
  assert_file_contains "${out3}/delete_target_list.txt" "[保護範囲の注意]" "Test23: 一部サブディレクトリは保護範囲の注意"
  assert_file_contains "${out3}/delete_target_list.txt" "これはスキャンエラーではありません" "Test23: ファイル側にもスキャンエラーでない旨を書く"
  assert_file_contains "${out3}/delete_target_list.txt" "スキャン警告件数        : 0" "Test23: スキャン警告 0"

  # 4. ヘルプに終了コード表があること
  local help_txt
  help_txt="$(bash "$TARGET_SCRIPT" --help)"
  assert_contains "$help_txt" "--fail-on-scan-warning" "Test23: ヘルプに --fail-on-scan-warning"
  assert_contains "$help_txt" "終了コード:" "Test23: ヘルプに終了コード表"
}

# ==============================================================================
# Test 24: 改行・CR・TAB・バックスラッシュを含むパスの一覧エスケープ (Bug 2) と出力項目 (出力 1)
# ==============================================================================
run_test_24_escaped_lists_and_report_header() {
  printf '\n=== Test 24: 特殊文字パスの一覧 1 行エスケープとレポート対象範囲 ===\n'
  local base="${TEST_ROOT}/t24/logs" out="${TEST_ROOT}/t24/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out}/delete_target_list.txt"
  local f_lf="${svc}/has"$'\n'"lf.log"
  local f_cr="${svc}/has"$'\r'"cr.log"
  local f_tab="${svc}/has"$'\t'"tab.log"
  local f_bs="${svc}/has\\bs.log"
  local d_cr="${svc}/mid/dir"$'\r'"cr"
  make_old_file "$f_lf" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "$f_cr" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "$f_tab" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "$f_bs" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${d_cr}/inner.log" "${TWO_DAYS_AGO} 08:00:00"
  touch -d "${TWO_DAYS_AGO} 08:00:00" -- "$d_cr"

  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out" >/dev/null 2>&1
  assert_file_contains "$report" "削除対象ファイル総数    : 5 件" "Test24: ファイル総数 5 件"
  assert_file_contains "$report" "削除対象ディレクトリ総数: 1 件" "Test24: ディレクトリ総数 1 件"
  assert_file_contains "$report" "対象範囲                :" "Test24: レポート先頭に対象範囲を記載"
  assert_file_contains "$report" "空になるディレクトリ(mid)" "Test24: サービス別表の列名変更"

  local file_lines dir_lines
  file_lines="$(awk '/^\[削除対象ファイル一覧/{f=1;next} /^$/{if(f) exit} f{c++} END{print c+0}' "$report")"
  dir_lines="$(awk '/^\[削除対象ディレクトリ一覧/{f=1;next} /^$/{if(f) exit} f{c++} END{print c+0}' "$report")"
  assert_eq "$file_lines" "5" "Test24: 削除対象ファイル一覧の行数が総数 5 と厳密一致"
  assert_eq "$dir_lines" "1" "Test24: 削除対象ディレクトリ一覧の行数が総数 1 と厳密一致"
  assert_file_contains "$report" "${svc}/has\\nlf.log" "Test24: LF が \\n にエスケープ"
  assert_file_contains "$report" "${svc}/has\\rcr.log" "Test24: CR が \\r にエスケープ"
  assert_file_contains "$report" "${svc}/has\\ttab.log" "Test24: TAB が \\t にエスケープ"
  assert_file_contains "$report" "${svc}/has\\\\bs.log" "Test24: \\ が \\\\ にエスケープ"
}

# ==============================================================================
# Test 25: 確認待ち中の current 張り替え保護 (Bug 3)
# ==============================================================================
run_test_25_retarget_current_during_prompt() {
  printf '\n=== Test 25: 確認待ち中の current 張り替え ===\n'
  local base="${TEST_ROOT}/t25/logs" out="${TEST_ROOT}/t25/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out}/delete_target_list.txt"

  make_old_file "${svc}/mid/gen1/a.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/mid/gen2/b.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/mid/gen3/c.log" "${TWO_DAYS_AGO} 08:00:00"
  touch -d "${TWO_DAYS_AGO} 08:00:00" -- "${svc}/mid/gen1" "${svc}/mid/gen2" "${svc}/mid/gen3"
  make_old_symlink "gen1" "${svc}/mid/current"

  local rc=0
  {
    wait_for_report_end "$report" || true
    # 確認待ち中に current を gen1 -> gen2 へ張り替える
    ln -sfn -- "gen2" "${svc}/mid/current"
    printf 'y\n'
  } | bash "$TARGET_SCRIPT" -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?

  assert_eq "$rc" "0" "Test25: exit 0"
  assert_exists "${svc}/mid/gen1/a.log" "Test25: スキャン時のリンク先 gen1 は残る"
  assert_exists "${svc}/mid/gen2/b.log" "Test25: 張り替え先 gen2 の古いファイルも残る"
  assert_exists "${svc}/mid/gen2" "Test25: 張り替え先 gen2 ディレクトリも残る"
  assert_not_exists "${svc}/mid/gen3" "Test25: 無関係な gen3 は削除される"
  assert_file_contains "$report" "削除直前の current のリンク先に入ったため" "Test25: スキップ理由を記録"
}

# ==============================================================================
# Test 26: 構造パス上のシンボリックリンク (mid / front) と深いリンク非追跡 (Bug 4)
# ==============================================================================
run_test_26_structural_symlinks() {
  printf '\n=== Test 26: 構造パス上のシンボリックリンク (mid / front) ===\n'
  local base="${TEST_ROOT}/t26/logs" out="${TEST_ROOT}/t26/out"
  local ext_mid="${TEST_ROOT}/t26/ext_mid"
  local ext_deep="${TEST_ROOT}/t26/ext_deep"
  local svc="${base}/front/logs/intra-web"
  local report="${out}/delete_target_list.txt"

  mkdir -p -- "$svc" "$ext_mid" "$ext_deep"
  make_old_file "${ext_mid}/old_in_mid.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${ext_deep}/deep_outside.log" "${TWO_DAYS_AGO} 08:00:00"
  ln -s -- "$ext_mid" "${svc}/mid"
  # 深い無関係なリンク (辿ってはいけない)
  ln -s -- "$ext_deep" "${svc}/unrelated_link"
  touch -h -d "${TODAY} 01:00:00" -- "${svc}/unrelated_link"

  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out" >/dev/null 2>&1
  local expected_mid_file_size expected_link_size expected_svc_size
  expected_mid_file_size="$(stat -c '%s' -- "${ext_mid}/old_in_mid.log")"
  expected_link_size="$(stat -c '%s' -- "${svc}/unrelated_link")"
  expected_svc_size=$(( expected_mid_file_size + expected_link_size ))

  assert_contains "$(delete_target_section "$report")" "${svc}/mid/old_in_mid.log" "Test26: リンク mid 先の古いファイルが削除対象"
  assert_file_contains "$report" $'E\tfront\tintra-web\tF\t'"${svc}/mid/old_in_mid.log"$'\t' "Test26: リンク mid 先のファイルが E 行に含まれる"
  assert_file_contains "$report" $'S\tfront\tintra-web\t'"${svc}"$'\t1\t'"${expected_svc_size}"$'\t' "Test26: サービスサイズがリンク mid 先のファイルサイズを含む"
  assert_file_not_contains "$report" "deep_outside.log" "Test26: 無関係な深いリンク先は構造に含めない"

  # front がシンボリックリンクの場合
  local base2="${TEST_ROOT}/t26/logs2" out2="${TEST_ROOT}/t26/out2"
  local ext_front="${TEST_ROOT}/t26/ext_front"
  local report2="${out2}/delete_target_list.txt"
  mkdir -p -- "$base2" "${ext_front}/logs/sf-api"
  make_old_file "${ext_front}/logs/sf-api/a.log" "${TWO_DAYS_AGO} 08:00:00"
  ln -s -- "$ext_front" "${base2}/front"
  local a_sz
  a_sz="$(stat -c '%s' -- "${ext_front}/logs/sf-api/a.log")"

  bash "$TARGET_SCRIPT" -n -d "$base2" -o "$out2" >/dev/null 2>&1
  assert_file_contains "$report2" "削除対象ファイル総数    : 1 件" "Test26: リンク front 先の古いファイルを削除対象に数える"
  assert_file_contains "$report2" $'S\tfront\tsf-api\t'"${base2}/front/logs/sf-api"$'\t1\t'"${a_sz}"$'\t' "Test26: リンク front 先のサービスサイズと一致"

  # 壊れたサービスパスリンク -> スキャン警告
  local base3="${TEST_ROOT}/t26/logs3" out3="${TEST_ROOT}/t26/out3"
  mkdir -p -- "${base3}/front/logs/intra-web"
  ln -s -- "${TEST_ROOT}/t26/no_such_target" "${base3}/front/logs/intra-web/mid"
  bash "$TARGET_SCRIPT" -n -d "$base3" -o "$out3" >/dev/null 2>&1
  assert_file_contains "${out3}/delete_target_list.txt" "サービスパス上のシンボリックリンク" "Test26: 壊れた mid リンクはスキャン警告"
}

# ==============================================================================
# Test 27: パス途中リンクの保護と [多段リンクの途中] (Bug 5 + 改善 6)
# ==============================================================================
run_test_27_intermediate_path_symlink() {
  printf '\n=== Test 27: パス途中のシンボリックリンク保護と [多段リンクの途中] ===\n'
  local base="${TEST_ROOT}/t27/logs" out="${TEST_ROOT}/t27/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out}/delete_target_list.txt"

  make_old_file "${svc}/mid/real_parent/child/keep.log" "${TWO_DAYS_AGO} 08:00:00"
  make_old_symlink "real_parent" "${svc}/mid/linkdir"
  make_old_symlink "linkdir/child" "${svc}/mid/current"
  make_old_file "${svc}/mid/unrelated/drop.log" "${TWO_DAYS_AGO} 08:00:00"
  touch -d "${TWO_DAYS_AGO} 08:00:00" -- "${svc}/mid/real_parent" "${svc}/mid/real_parent/child" "${svc}/mid/unrelated"

  local rc=0
  printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test27: exit 0"
  assert_exists "${svc}/mid/linkdir" "Test27: 途中リンク linkdir 自体が残る"
  assert_exists "${svc}/mid/real_parent/child/keep.log" "Test27: child 配下が残る"
  assert_not_exists "${svc}/mid/unrelated" "Test27: 無関係な古いファイル・ディレクトリは削除"
  assert_file_contains "$report" "[多段リンクの途中]" "Test27: [多段リンクの途中] セクションを出力"
  assert_file_contains "$report" "${svc}/mid/linkdir -> real_parent" "Test27: 途中リンクが明示される"
  assert_file_contains "$report" "スキャン警告件数        : 0" "Test27: 途中リンクはスキャン警告に含めない"
  local section_count link_lines
  section_count="$(grep -c -- '^\[多段リンクの途中\]$' "$report" || true)"
  assert_eq "$section_count" "1" "Test27: [多段リンクの途中] は 1 回だけ"
  link_lines="$(awk '/^\[多段リンクの途中\]$/{f=1;next} /^\[/{f=0} f && /^  /{c++} END{print c+0}' "$report")"
  assert_eq "$link_lines" "1" "Test27: 途中リンクの記載はエスケープ済みの 1 行だけ"
}

# ==============================================================================
# Test 28: 削除ループ中の中断 (SIGTERM) と件数整合 (Bug 6)
# ==============================================================================
run_test_28_interrupt_during_deletion() {
  printf '\n=== Test 28: 削除ループ中の中断 (SIGTERM) ===\n'
  local base="${TEST_ROOT}/t28/logs" out="${TEST_ROOT}/t28/out"
  local svc="${base}/front/logs/intra-web"
  local report="${out}/delete_target_list.txt"
  local bin="${TEST_ROOT}/t28/bin"
  mkdir -p -- "$svc" "$bin"

  local i
  for (( i = 1; i <= 20; i++ )); do
    make_old_file "${svc}/f_${i}.log" "${TWO_DAYS_AGO} 08:00:00"
  done

  # 削除時の find -P -delete だけ少し遅らせて SIGTERM を確実に削除中へ届ける
  local marker="${TEST_ROOT}/t28/deleting.started"
  cat > "${bin}/find" <<EOF
#!/bin/bash
if [[ "\$1" == "-P" ]]; then
  : > "${marker}"
  sleep 5
fi
exec /usr/bin/find "\$@"
EOF
  chmod +x "${bin}/find"

  PATH="${bin}:$PATH" bash "$TARGET_SCRIPT" -d "$base" -o "$out" <<< $'y\n' >/dev/null 2>&1 &
  local pid=$!
  local waited=0
  while [[ ! -e "$marker" && $waited -lt 100 ]]; do
    sleep 0.1
    waited=$(( waited + 1 ))
  done
  kill -TERM "$pid" 2>/dev/null || true
  local rc=0
  wait "$pid" || rc=$?

  assert_eq "$rc" "143" "Test28: 削除中の SIGTERM は exit 143"
  local remaining
  remaining="$(find "$svc" -maxdepth 1 -name 'f_*.log' | wc -l)"
  if (( remaining > 0 )); then
    pass "Test28: 全件削除する前に止められた (残存 ${remaining} / 20 件)"
  else
    fail "Test28: 中断したのに全件削除されてしまった"
  fi
  local reported_del actual_del
  reported_del="$(awk -F'[: ]+' '/^削除済みファイル数/{print $2; exit}' "$report")"
  actual_del=$(( 20 - remaining ))
  if [[ -n "$reported_del" ]] && (( reported_del <= actual_del )); then
    pass "Test28: レポート削除済み件数 (${reported_del}) が実削除件数 (${actual_del}) を超えていない"
  else
    fail "Test28: レポート削除済み件数 (${reported_del:-空}) が実削除件数 (${actual_del}) を超過"
  fi
  assert_file_contains "$report" "未集計" "Test28: 中断時の実行中チャンクを未集計と記載"
  assert_file_contains "$report" "件数に残る削除はありません" "Test28: 0 件時は削除済みですと誤記しない"
}

# ==============================================================================
# Test 29: TMPDIR がベース配下でも構造一覧に含めない (Bug 7)
# ==============================================================================
run_test_29_tmpdir_inside_base() {
  printf '\n=== Test 29: TMPDIR がベース配下のとき構造一覧から除外 ===\n'
  local base="${TEST_ROOT}/t29/logs" out="${TEST_ROOT}/t29/out"
  local inner_tmp="${base}/inner_tmp"
  mkdir -p -- "${base}/front/logs/intra-web" "$inner_tmp"
  make_today_file "${base}/front/logs/intra-web/ok.log"
  local report="${out}/delete_target_list.txt"

  TMPDIR="$inner_tmp" bash "$TARGET_SCRIPT" -n -d "$base" -o "$out" >/dev/null 2>&1
  assert_file_not_contains "$report" "cleanup_logs." "Test29: 作業ディレクトリが E 行・レポートに含まれない"
  assert_exists "$inner_tmp" "Test29: inner_tmp 自体は残る"
}

# ==============================================================================
# Test 30: 原子的レポート置換 (改善 1)、LC_ALL=C (改善 2)、-xdev (改善 4)、ロックリンク拒否 (改善 5)
# ==============================================================================
run_test_30_hardening_improvements() {
  printf '\n=== Test 30: 原子的置換・ロケール・-xdev・ロックリンク対策 ===\n'

  # 1. 原子的置換失敗時に元レポートが残る
  local base="${TEST_ROOT}/t30/logs" out="${TEST_ROOT}/t30/out"
  local bin="${TEST_ROOT}/t30/bin_nomv"
  mkdir -p -- "${base}/front/logs/intra-web" "$out" "$bin"
  printf 'ORIGINAL_COMPLETED_REPORT\n' > "${out}/delete_target_list.txt"
  cat > "${bin}/mv" <<'EOF'
#!/bin/bash
exit 1
EOF
  chmod +x "${bin}/mv"
  local rc=0
  PATH="${bin}:$PATH" bash "$TARGET_SCRIPT" -n -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "1" "Test30: mv 失敗時は exit 1"
  assert_file_contains "${out}/delete_target_list.txt" "ORIGINAL_COMPLETED_REPORT" "Test30: 置換失敗時も元レポートを壊さない"
  local leftover_tmps
  leftover_tmps="$(find "$out" -name '.cleanup_report.tmp.*' | wc -l)"
  assert_eq "$leftover_tmps" "0" "Test30: 置換失敗時に一時ファイルを残さない"

  # 2. -xdev が find に渡されること (およびヘルプ記載)
  local bin_xdev="${TEST_ROOT}/t30/bin_xdev"
  local find_log="${TEST_ROOT}/t30/find_args.log"
  mkdir -p -- "$bin_xdev"
  cat > "${bin_xdev}/find" <<EOF
#!/bin/bash
printf '%s\n' "\$*" >> "${find_log}"
exec /usr/bin/find "\$@"
EOF
  chmod +x "${bin_xdev}/find"
  PATH="${bin_xdev}:$PATH" bash "$TARGET_SCRIPT" -n -d "$base" -o "$out" >/dev/null 2>&1
  assert_file_contains "$find_log" "-xdev" "Test30: find に -xdev を渡している"
  assert_contains "$(bash "$TARGET_SCRIPT" --help)" "-xdev" "Test30: ヘルプに -xdev の走査範囲を記載"
  assert_file_contains "${out}/delete_target_list.txt" "Filesystem" "Test30: df は C ロケール (Filesystem ヘッダ)"

  # 3. ロックパスがシンボリックリンクなら拒否しリンク先を変えない
  local lock_base="${TEST_ROOT}/t30/lock_base" lock_out="${TEST_ROOT}/t30/lock_out"
  mkdir -p -- "$lock_base" "$lock_out"
  local victim="${TEST_ROOT}/t30/victim.txt"
  printf 'DO_NOT_TOUCH\n' > "$victim"
  local lb_real lb_hash lock_path
  lb_real="$(readlink -f -- "$lock_base")"
  lb_hash="$(printf '%s' "$lb_real" | sha256sum | awk '{print $1}')"
  if [[ -d /var/lock && -w /var/lock ]]; then
    lock_path="/var/lock/cleanup_logs.${lb_hash}.lock"
  else
    lock_path="${lock_out}/.cleanup_logs.${lb_hash}.lock"
  fi
  rm -f -- "$lock_path"
  ln -s -- "$victim" "$lock_path"
  rc=0
  bash "$TARGET_SCRIPT" -n -d "$lock_base" -o "$lock_out" >/dev/null 2>&1 || rc=$?
  rm -f -- "$lock_path"
  assert_eq "$rc" "1" "Test30: シンボリックリンクのロックファイルは exit 1"
  assert_eq "$(cat "$victim")" "DO_NOT_TOUCH" "Test30: リンク先のファイル内容が変わっていない"
}

# ==============================================================================
# Test 31: current -> / はスキャン警告になり --fail-on-scan-warning で exit 3
# ==============================================================================
run_test_31_current_root_warning() {
  printf '\n=== Test 31: current -> / のスキャン警告 ===\n'
  local base="${TEST_ROOT}/t31/logs" out="${TEST_ROOT}/t31/out"
  mkdir -p -- "${base}/front/logs/intra-web/mid" "$out"
  ln -s / "${base}/front/logs/intra-web/mid/current"
  make_old_file "${base}/front/logs/intra-web/old.log" "${YESTERDAY} 12:00:00"

  local rc=0
  bash "$TARGET_SCRIPT" -n --fail-on-scan-warning -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "3" "Test31: current -> / で --fail-on-scan-warning は exit 3"
  local rep="${out}/delete_target_list.txt"
  assert_contains "$(cat "$rep")" "削除対象ファイル総数    : 0 件" "Test31: 削除対象は 0 件"
  assert_contains "$(cat "$rep")" "スキャン警告件数        : 1" "Test31: スキャン警告 1 件"
  assert_contains "$(cat "$rep")" "ベースディレクトリ以上を含む" "Test31: ベース以上を含む警告本文が出る"
}

# ==============================================================================
# Test 32: 壊れた mid リンクは削除されない & 壊れた current -> missing/.. で誤保護しない
# ==============================================================================
run_test_32_broken_mid_and_dotdot_current() {
  printf '\n=== Test 32: 壊れた mid リンク非削除 & missing/.. の current 非誤保護 ===\n'
  local base="${TEST_ROOT}/t32/logs" out="${TEST_ROOT}/t32/out"
  mkdir -p -- "${base}/front/logs/intra-web" "${base}/front/logs/intra-api/mid" "$out"

  # 1) 古い mtime の壊れた mid シンボリックリンク
  ln -s /nonexistent_t32_mid "${base}/front/logs/intra-web/mid"
  touch -h -d "${YESTERDAY} 12:00:00" "${base}/front/logs/intra-web/mid"

  # 2) missing_dir/.. を指す壊れた current リンク (readlink -m だと mid を指してしまう)
  ln -s "missing_dir/.." "${base}/front/logs/intra-api/mid/current"
  make_old_file "${base}/front/logs/intra-api/mid/old_should_delete.log" "${YESTERDAY} 12:00:00"

  local rc=0
  printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test32: 正常終了"
  assert_exists "${base}/front/logs/intra-web/mid" "Test32: 壊れた mid リンク自身は削除されない"
  assert_not_exists "${base}/front/logs/intra-api/mid/old_should_delete.log" "Test32: 壊れた current(missing/..) で mid 配下が誤保護されず削除される"
  assert_exists "${base}/front/logs/intra-api/mid/current" "Test32: 壊れた current リンク自体は残る"
  local rep
  rep="$(cat "${out}/delete_target_list.txt")"
  assert_contains "$rep" "リンク先が存在しません: リンク自体を除外" "Test32: 壊れた current の記録が残る"
  assert_not_contains "$rep" "[保護範囲の注意]" "Test32: 壊れた current で不要な保護範囲の注意を出さない"
}

# ==============================================================================
# Test 33: ベース内別パスを指す構造シンボリックリンクは重複走査しない
# ==============================================================================
run_test_33_overlapping_structural_symlink() {
  printf '\n=== Test 33: ベース内重複の構造シンボリックリンク拒否 ===\n'
  local base="${TEST_ROOT}/t33/logs" out="${TEST_ROOT}/t33/out"
  mkdir -p -- "${base}/front/logs/intra-api/mid" "${base}/front/logs/intra-web" "$out"
  make_old_file "${base}/front/logs/intra-api/mid/one.log" "${YESTERDAY} 12:00:00"
  ln -s ../intra-api/mid "${base}/front/logs/intra-web/mid"

  local rc=0
  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test33: -n 正常終了"
  local rep
  rep="$(cat "${out}/delete_target_list.txt")"
  assert_contains "$rep" "削除対象ファイル総数    : 1 件" "Test33: ファイルが二重計上されない (1件)"
  assert_contains "$rep" "重複するため辿りません" "Test33: 重複構造リンクのスキャン警告が出る"

  # サービス自身が無効な構造リンクのとき [ディレクトリなし] ではなく [リンク異常のため未走査]
  local base2="${TEST_ROOT}/t33/logs2" out2="${TEST_ROOT}/t33/out2"
  mkdir -p -- "${base2}/front/logs" "$out2"
  ln -s /nonexistent_t33_svc "${base2}/front/logs/intra-web"
  bash "$TARGET_SCRIPT" -n -d "$base2" -o "$out2" >/dev/null 2>&1
  local rep2
  rep2="$(cat "${out2}/delete_target_list.txt")"
  assert_contains "$rep2" "[リンク異常のため未走査]" "Test33: リンク異常サービスは [リンク異常のため未走査] 表示"
  assert_contains "$rep2" "リンク異常(未走査)" "Test33: ECSサービス表でも リンク異常(未走査)"
}

# ==============================================================================
# Test 34: 削除時に chmod 000 になった空ディレクトリはスキップではなく失敗 (exit 1)
# ==============================================================================
run_test_34_unreadable_empty_dir_fails() {
  printf '\n=== Test 34: chmod 000 空ディレクトリ削除は失敗 ===\n'
  if (( $(id -u) == 0 )); then
    printf '  [SKIP] root 実行のため chmod 000 権限テストをスキップ\n'
    return 0
  fi
  local base="${TEST_ROOT}/t34/logs" out="${TEST_ROOT}/t34/out"
  mkdir -p -- "${base}/front/logs/intra-web/mid/lockme" "$out"
  touch -d "${YESTERDAY} 12:00:00" "${base}/front/logs/intra-web/mid/lockme"

  local fifo="${TEST_ROOT}/t34/in.fifo"
  mkfifo "$fifo"
  local rc=0
  bash "$TARGET_SCRIPT" -d "$base" -o "$out" < "$fifo" >/dev/null 2>&1 &
  local spid=$!
  exec 3>"$fifo"
  local i
  for (( i = 0; i < 100; i++ )); do
    if [[ -f "${out}/delete_target_list.txt" ]]; then
      break
    fi
    sleep 0.1
  done
  chmod 000 "${base}/front/logs/intra-web/mid/lockme"
  printf 'y\n' >&3
  exec 3>&-
  wait "$spid" || rc=$?
  chmod 755 "${base}/front/logs/intra-web/mid/lockme" 2>/dev/null || true

  assert_eq "$rc" "1" "Test34: chmod 000 空ディレクトリは exit 1 (失敗)"
  local rep
  rep="$(cat "${out}/delete_target_list.txt")"
  assert_contains "$rep" "削除済みディレクトリ数  : 0 件 (スキップ: 0 件, 失敗: 1 件)" "Test34: スキップではなく失敗 1 件"
  assert_contains "$rep" $'D\t失敗\t' "Test34: 削除失敗詳細に D 失敗 として記録"
}

# ==============================================================================
# Test 35: TMPDIR が mid 配下でも TMPDIR 自身を削除対象にしない & LC_ALL=C の表整列
# ==============================================================================
run_test_35_tmpdir_in_mid_and_c_locale_align() {
  printf '\n=== Test 35: mid 配下の TMPDIR 保護 & LC_ALL=C 表整列 ===\n'
  local base="${TEST_ROOT}/t35/logs" out="${TEST_ROOT}/t35/out"
  local mid_tmp="${base}/front/logs/intra-web/mid/my_tmp"
  mkdir -p -- "$mid_tmp" "$out"
  make_old_file "${mid_tmp}/old.log" "${YESTERDAY} 12:00:00"
  touch -d "${YESTERDAY} 12:00:00" "$mid_tmp"

  local rc=0
  LC_ALL=C TMPDIR="$mid_tmp" bash "$TARGET_SCRIPT" -n -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test35: LC_ALL=C + TMPDIR in mid で正常終了"
  local rep
  rep="$(cat "${out}/delete_target_list.txt")"
  assert_contains "$rep" "削除対象ファイル総数    : 1 件" "Test35: 古いファイルは削除対象"
  assert_contains "$rep" "削除対象ディレクトリ総数: 0 件" "Test35: TMPDIR 親ディレクトリは削除対象に入らない"
  local hdr_line total_line
  hdr_line="$(grep '^対象ディレクトリ' "${out}/delete_target_list.txt" | head -n 1)"
  total_line="$(grep '^合計' "${out}/delete_target_list.txt" | head -n 1)"
  assert_contains "$hdr_line" "  空になるディレクトリ(mid)" "Test35: LC_ALL=C でも見出し列間に余白がある"
  if [[ "$total_line" == *"合計  "* ]]; then
    pass "Test35: LC_ALL=C でも合計ラベルが適切にパディングされる"
  else
    fail "Test35: LC_ALL=C で合計ラベルのパディングが壊れている ($total_line)"
  fi
}

# ==============================================================================
# Test 36: 構造リンク配下の多段 current で論理パスへ読み替え & 画面表示に出る
# ==============================================================================
run_test_36_struct_link_intermediate_display() {
  printf '\n=== Test 36: 構造リンク配下の多段 current 論理パス表示 ===\n'
  local base="${TEST_ROOT}/t36/logs" ext_mid="${TEST_ROOT}/t36/ext_mid" out="${TEST_ROOT}/t36/out"
  mkdir -p -- "${base}/front/logs/intra-web" "${ext_mid}/keep_dir" "$out"
  ln -s "$ext_mid" "${base}/front/logs/intra-web/mid"
  ln -s keep_dir "${ext_mid}/hop1"
  ln -s hop1 "${ext_mid}/current"
  make_old_file "${ext_mid}/keep_dir/k.log" "${YESTERDAY} 12:00:00"
  touch -h -d "${YESTERDAY} 12:00:00" "${ext_mid}/hop1" "${ext_mid}/current"

  local stdout_out
  stdout_out="$(bash "$TARGET_SCRIPT" -n -d "$base" -o "$out" 2>/dev/null)"
  local rep
  rep="$(cat "${out}/delete_target_list.txt")"
  assert_contains "$rep" "${base}/front/logs/intra-web/mid/hop1 -> keep_dir" "Test36: 構造リンク配下の途中リンクが論理パスへ読み替えられる"
  assert_contains "$stdout_out" "[多段リンクの途中]" "Test36: 画面表示にも [多段リンクの途中] が出る"
  assert_contains "$stdout_out" "${base}/front/logs/intra-web/mid/hop1 -> keep_dir" "Test36: 画面表示の途中リンクも論理パス"
  local section_count
  section_count="$(grep -c -- '^\[多段リンクの途中\]$' "${out}/delete_target_list.txt" || true)"
  assert_eq "$section_count" "1" "Test36: レポートの [多段リンクの途中] は 1 回だけ"
}

# ==============================================================================
# Test 37: 削除結果の追記に失敗したときは、削除していても終了コード 1
# ==============================================================================
run_test_37_result_append_failure_exits_1() {
  printf '\n=== Test 37: 削除結果の追記失敗は exit 1 ===\n'
  if (( $(id -u) == 0 )); then
    printf '  [SKIP] root 実行のため出力先の書き込み拒否を検証できません\n'
    return 0
  fi
  local base="${TEST_ROOT}/t37/logs" out="${TEST_ROOT}/t37/out"
  local svc="${base}/front/logs/intra-web"
  mkdir -p -- "$svc" "$out"
  make_old_file "${svc}/old.log" "${TWO_DAYS_AGO} 08:00:00"

  local fifo="${TEST_ROOT}/t37/in.fifo"
  mkfifo "$fifo"
  local rc=0
  bash "$TARGET_SCRIPT" -d "$base" -o "$out" < "$fifo" >"${TEST_ROOT}/t37/stdout" 2>"${TEST_ROOT}/t37/stderr" &
  local spid=$!
  exec 3>"$fifo"
  local i
  for (( i = 0; i < 150; i++ )); do
    if [[ -f "${out}/delete_target_list.txt" ]]; then
      break
    fi
    sleep 0.1
  done
  if [[ ! -f "${out}/delete_target_list.txt" ]]; then
    printf 'n\n' >&3 || true
    exec 3>&-
    wait "$spid" || true
    fail "Test37: 確認前にレポートが出ない"
    return 0
  fi
  chmod a-w -- "$out"
  printf 'y\n' >&3
  exec 3>&-
  wait "$spid" || rc=$?
  chmod u+rwx -- "$out" || true

  assert_eq "$rc" "1" "Test37: 結果追記に失敗したら exit 1"
  assert_file_contains "${TEST_ROOT}/t37/stderr" "削除結果のレポート追記に失敗しました" "Test37: 追記失敗をエラー表示"
  assert_not_exists "${svc}/old.log" "Test37: 追記に失敗しても削除自体は行われている"
}

run_test_38_replaced_entries() {
  printf '\n=== Test 38: 確認中の親リンク・同名ファイル・特殊ファイル・ディレクトリの差し替え ===\n'
  local base="${TEST_ROOT}/t38/logs" out="${TEST_ROOT}/t38/out"
  local svc="${base}/front/logs/intra-web" outside="${TEST_ROOT}/t38/outside"
  local report="${out}/delete_target_list.txt" rc=0
  local old="${TWO_DAYS_AGO} 08:00:00"
  make_old_file "${svc}/mid/bulk/item" "$old"
  make_old_file "${outside}/item" "$old"
  make_old_file "${svc}/normal" "$old"
  make_old_file "${svc}/replace" "$old"
  make_old_file "${svc}/pipe" "$old"
  mkdir -p -- "${svc}/mid/empty"
  touch -d "$old" -- "${svc}/mid/empty"
  {
    wait_for_report_end "$report" || exit 1
    mv -- "${svc}/mid/bulk" "${svc}/mid/moved"
    ln -s -- "$outside" "${svc}/mid/bulk"
    mv -- "${svc}/replace" "${svc}/saved"
    make_old_file "${svc}/replace" "$old"
    mv -- "${svc}/pipe" "${svc}/saved_pipe"
    mkfifo -- "${svc}/pipe"
    touch -d "$old" -- "${svc}/pipe"
    mv -- "${svc}/mid/empty" "${svc}/mid/old_empty"
    mkdir -- "${svc}/mid/empty"
    printf 'y\n'
  } | bash "$TARGET_SCRIPT" -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "0" "Test38: 差し替えはスキップ"
  assert_exists "${outside}/item" "Test38: 新しいリンク先のファイルを残す"
  assert_exists "${svc}/replace" "Test38: 同名で古い別ファイルを残す"
  assert_exists "${svc}/pipe" "Test38: FIFO を残す"
  assert_exists "${svc}/mid/empty" "Test38: 別の空ディレクトリを残す"
  assert_not_exists "${svc}/normal" "Test38: 変更のない候補は削除"
  assert_file_contains "$report" '削除済みファイル数      : 1 件 (スキップ: 3 件, 失敗: 0 件)' "Test38: ファイルの件数"
  assert_file_contains "$report" '削除済みディレクトリ数  : 0 件 (スキップ: 2 件, 失敗: 0 件)' "Test38: ディレクトリの件数"
}

run_test_39_newline_current() {
  printf '\n=== Test 39: current のリンク先と中間リンクの末尾が改行 ===\n'
  local base="${TEST_ROOT}/t39/logs" out="${TEST_ROOT}/t39/out"
  local mid="${base}/back/logs/intra-api/mid" dest=$'gen\n' hop=$'hop\n'
  local external="${TEST_ROOT}/t39/"$'external\n'
  mkdir -p -- "${mid%/*}" "$external"
  ln -s -- "$external" "$mid"
  mkdir -p -- "${mid}/${dest}"
  touch -d "${TWO_DAYS_AGO} 08:00:00" -- "${mid}/${dest}/keep"
  make_old_file "${mid}/gen/drop" "${TWO_DAYS_AGO} 08:00:00"
  make_old_symlink "$dest" "${mid}/${hop}"
  make_old_symlink "$hop" "${mid}/current"
  printf 'yes\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out" >/dev/null 2>&1
  assert_exists "${mid}/${dest}/keep" "Test39: 末尾改行を含むリンク先を保護"
  assert_exists "${mid}/${hop}" "Test39: 中間リンクを保護"
  assert_not_exists "${mid}/gen/drop" "Test39: 改行のない別パスは削除"
  assert_file_contains "${out}/delete_target_list.txt" "${mid}/current -> ${TEST_ROOT}/t39/external\n/gen\n" "Test39: リンク先の末尾をエスケープ"
  assert_file_contains "${out}/delete_target_list.txt" "${mid}/hop\n -> gen\n" "Test39: 途中リンクの改行も維持"
}

run_test_40_recheck_failure() {
  printf '\n=== Test 40: 削除直前の current 検索失敗 ===\n'
  local base="${TEST_ROOT}/t40/logs" out="${TEST_ROOT}/t40/out" bin="${TEST_ROOT}/t40/bin"
  local svc="${base}/front/logs/intra-web" report="${out}/delete_target_list.txt" rc=0
  mkdir -p -- "${svc}/mid" "$bin"
  make_old_file "${svc}/old" "${TWO_DAYS_AGO} 08:00:00"
  cat > "${bin}/find" <<'EOF'
#!/bin/bash
if [[ -f "$REPORT" && "$*" == *'-name current'* ]]; then exit 1; fi
exec /usr/bin/find "$@"
EOF
  chmod +x "${bin}/find"
  printf 'y\n' | REPORT="$report" PATH="${bin}:$PATH" bash "$TARGET_SCRIPT" -d "$base" -o "$out" >/dev/null 2>&1 || rc=$?
  assert_eq "$rc" "1" "Test40: 保護範囲を確認できない場合は失敗"
  assert_exists "${svc}/old" "Test40: mid 外を含めて削除しない"
  assert_file_contains "$report" 'current の保護範囲を確認できませんでした' "Test40: 失敗理由を記録"
}

run_test_41_newline_base() {
  printf '\n=== Test 41: 末尾が改行のベースと出力先 ===\n'
  local root="${TEST_ROOT}/t41" svc="front/logs/intra-web"
  local base="${root}/logs"$'\n' out="${root}/out"$'\n'
  make_old_file "${root}/logs/${svc}/untouched"
  make_old_file "${base}/${svc}/old"
  mkdir -p -- "${root}/out"
  printf 'y\n' | bash "$TARGET_SCRIPT" -d "$base" -o "$out" >/dev/null 2>&1
  assert_exists "${root}/logs/${svc}/untouched" "Test41: 末尾改行がない別のベースは変更しない"
  assert_not_exists "${base}/${svc}/old" "Test41: 指定したベースの古いログだけを削除"
  assert_exists "${out}/delete_target_list.txt" "Test41: 出力先の末尾改行も維持"
  assert_file_contains "${out}/delete_target_list.txt" "${root}/logs\n/${svc}/old" "Test41: 一覧に正しいパスがある"
}

# ==============================================================================
# Test 42: 確認応答の前後の空白・CR と大文字小文字
# ==============================================================================
run_test_42_answer_normalization() {
  printf '\n=== Test 42: 確認応答の正規化 (CR・空白・大文字小文字) ===\n'
  local resp idx=0 base out_dir out
  for resp in $'y\r' $'yes\r' ' y ' 'YeS' $'\ty'; do
    idx=$(( idx + 1 ))
    base="${TEST_ROOT}/t42_${idx}/logs"
    out_dir="${TEST_ROOT}/t42_${idx}/out"
    make_old_file "${base}/front/logs/intra-web/old.log" "${TWO_DAYS_AGO} 00:00:00"
    out="$(printf '%s\n' "$resp" | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" 2>/dev/null)" || true
    assert_contains "$out" "削除処理を開始します" "Test42[${idx}]: 応答を削除の承認として扱う"
    assert_not_exists "${base}/front/logs/intra-web/old.log" "Test42[${idx}]: 古いファイルを削除"
  done
  # y で始まるだけの語や n はキャンセルのまま
  for resp in 'yy' 'no' $'n\r' 'y es'; do
    idx=$(( idx + 1 ))
    base="${TEST_ROOT}/t42_${idx}/logs"
    out_dir="${TEST_ROOT}/t42_${idx}/out"
    make_old_file "${base}/front/logs/intra-web/old.log" "${TWO_DAYS_AGO} 00:00:00"
    out="$(printf '%s\n' "$resp" | bash "$TARGET_SCRIPT" -d "$base" -o "$out_dir" 2>/dev/null)" || true
    assert_contains "$out" "削除をキャンセルしました" "Test42[${idx}]: y / yes 以外はキャンセル"
    assert_exists "${base}/front/logs/intra-web/old.log" "Test42[${idx}]: キャンセル時は残す"
  done
}

# ==============================================================================
# Test 43: 構造一覧の属性とパスの読み取り (TAB・改行・空白・\ を含む名前)
# 属性部とパスを別フィールドで読むため、名前の文字で属性がずれないことを確かめる。
# ==============================================================================
run_test_43_record_fields_with_special_names() {
  printf '\n=== Test 43: 特殊文字を含む名前の属性読み取り ===\n'
  local base="${TEST_ROOT}/t43/logs"
  local out_dir="${TEST_ROOT}/t43/out"
  local svc="${base}/back/logs/sf-api"
  local report="${out_dir}/delete_target_list.txt"
  local name
  mkdir -p -- "${svc}/mid/d1"
  for name in $'a\tb.log' $'c\nd.log' 'e\f.log' ' lead.log' 'trail.log ' $'\t' '12345'; do
    printf '1234567' > "${svc}/${name}"
    touch -d "${TWO_DAYS_AGO} 01:02:03" -- "${svc}/${name}"
    printf '12' > "${svc}/mid/d1/${name}"
    touch -d "${TODAY} 00:00:01" -- "${svc}/mid/d1/${name}"
  done
  bash "$TARGET_SCRIPT" -n -d "$base" -o "$out_dir" > /dev/null 2>&1
  assert_file_contains "$report" $'E\tback\tsf-api\tF\t'"${svc}"$'/a\\tb.log\t\t7\t7\t'"${TWO_DAYS_AGO} 01:02:03"$'\t4' "Test43: TAB を含む名前の属性"
  assert_file_contains "$report" $'E\tback\tsf-api\tF\t'"${svc}"$'/c\\nd.log\t\t7\t7\t' "Test43: 改行を含む名前の属性"
  assert_file_contains "$report" $'E\tback\tsf-api\tF\t'"${svc}"$'/e\\\\f.log\t\t7\t7\t' "Test43: \\ を含む名前の属性"
  assert_file_contains "$report" $'E\tback\tsf-api\tF\t'"${svc}"$'/\\t\t\t7\t7\t' "Test43: TAB だけの名前の属性"
  assert_file_contains "$report" $'E\tback\tsf-api\tF\t'"${svc}"$'/ lead.log\t\t7\t7\t' "Test43: 先頭空白の名前"
  assert_file_contains "$report" $'E\tback\tsf-api\tF\t'"${svc}"$'/trail.log \t\t7\t7\t' "Test43: 末尾空白の名前"
  assert_file_contains "$report" $'E\tback\tsf-api\tF\t'"${svc}"$'/mid/d1/12345\t\t2\t2\t'"${TODAY} 00:00:01"$'\t6' "Test43: 数字だけの名前"
  assert_file_contains "$report" '削除対象ファイル総数    : 7 件' "Test43: 古い 7 件だけを削除対象にする"
  assert_file_contains "$report" '削除対象ディレクトリ総数: 0 件' "Test43: 本日更新のファイルがある mid ディレクトリは残す"
  assert_file_contains "$report" $'H\tentry_count\t' "Test43: entry_count を書く"
  local entries
  entries="$(awk '/^INVENTORY_TSV_BEGIN$/ { f = 1; next } /^INVENTORY_TSV_END$/ { f = 0 } f && /^E\t/ { n++ } END { print n + 0 }' "$report")"
  assert_file_contains "$report" $'H\tentry_count\t'"$entries" "Test43: entry_count と E 行数が一致"
}

# ==============================================================================
# テスト実行
# ==============================================================================
run_test_1_full_e2e
run_test_2_cancel
run_test_3_default_output_and_overwrite
run_test_4_special_chars
run_test_5_symlink_edge_cases
run_test_6_zero_targets_and_self_protection
run_test_7_errors_and_permissions
run_test_8_inventory_sizes
run_test_9_report_only
run_test_10_keep_report_directory
run_test_11_protection_scope
run_test_12_inventory_depth
run_test_13_refuse_script_output
run_test_14_concurrent_lock
run_test_15_tree_order_and_special_names
run_test_16_recheck_before_delete
run_test_17_interrupt_records_status
run_test_18_mkdir_lock_fallback
run_test_19_base_real_path
run_test_20_trailing_slash_chain
run_test_21_batch_delete
run_test_22_unreadable_dir_not_empty
run_test_23_other_service_warning_and_exit3
run_test_24_escaped_lists_and_report_header
run_test_25_retarget_current_during_prompt
run_test_26_structural_symlinks
run_test_27_intermediate_path_symlink
run_test_28_interrupt_during_deletion
run_test_29_tmpdir_inside_base
run_test_30_hardening_improvements
run_test_31_current_root_warning
run_test_32_broken_mid_and_dotdot_current
run_test_33_overlapping_structural_symlink
run_test_34_unreadable_empty_dir_fails
run_test_35_tmpdir_in_mid_and_c_locale_align
run_test_36_struct_link_intermediate_display
run_test_37_result_append_failure_exits_1
run_test_38_replaced_entries
run_test_39_newline_current
run_test_40_recheck_failure
run_test_41_newline_base
run_test_42_answer_normalization
run_test_43_record_fields_with_special_names

printf '\n================================================================================\n'
printf 'テスト結果サマリ: PASS=%d, FAIL=%d\n' "$PASS_COUNT" "$FAIL_COUNT"
printf '================================================================================\n'

if (( FAIL_COUNT > 0 )); then
  exit 1
fi
exit 0
