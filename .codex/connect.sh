#!/usr/bin/env bash
set -euo pipefail

repo_url="${EXCEL_REPO_URL:-https://github.com/dumarstoft-ship-it/excel.git}"
repo_dir="${EXCEL_REPO_DIR:-/workspace/excel-dumarstoft}"
default_branch="${EXCEL_REPO_BRANCH:-main}"
export GIT_TERMINAL_PROMPT=0

git_cmd=(git)
if command -v gh >/dev/null 2>&1; then
  git_cmd+=(-c 'credential.helper=!gh auth git-credential')
fi

fail() {
  printf '連接儲存庫失敗：%s\n' "$1" >&2
  exit 1
}

command -v git >/dev/null 2>&1 || fail '找不到 git。'

if [[ ! -e "$repo_dir" && ! -L "$repo_dir" ]]; then
  mkdir -p -- "$(dirname -- "$repo_dir")"
  "${git_cmd[@]}" clone --filter=blob:none --branch "$default_branch" "$repo_url" "$repo_dir"
else
  [[ -d "$repo_dir" ]] || fail "目標路徑不是目錄：$repo_dir"
  repo_dir="$(cd -- "$repo_dir" && pwd -P)"
  git_root="$("${git_cmd[@]}" -C "$repo_dir" rev-parse --show-toplevel 2>/dev/null)" \
    || fail "目標目錄不是 Git 工作區：$repo_dir"
  [[ "$git_root" == "$repo_dir" ]] \
    || fail '目標目錄不是儲存庫根目錄，已保留現有檔案。'
  origin_url="$("${git_cmd[@]}" -C "$repo_dir" remote get-url origin 2>/dev/null)" \
    || fail '現有儲存庫未設定 origin。'
  [[ "$origin_url" == "$repo_url" ]] \
    || fail '現有儲存庫的 origin 與目標不同，未修改遠端位址。'

  "${git_cmd[@]}" -C "$repo_dir" fetch origin
  current_branch="$("${git_cmd[@]}" -C "$repo_dir" symbolic-ref --quiet --short HEAD || true)"
  if [[ "$current_branch" == "$default_branch" ]] \
      && [[ -z "$("${git_cmd[@]}" -C "$repo_dir" status --porcelain)" ]]; then
    "${git_cmd[@]}" -C "$repo_dir" merge --ff-only "refs/remotes/origin/$default_branch"
  else
    printf '已取得遠端更新；保留目前分支與本地修改，未自動合併。\n'
  fi
fi

printf '工作儲存庫：%s\n' "$repo_url"
printf '工作目錄：%s\n' "$repo_dir"
printf '使用前請閱讀根目錄的 AGENTS.md 與 CLAUDE.md。\n'
