#!/usr/bin/env bash
set -euo pipefail

REPO_URL="${1:-}"
BRANCH="${2:-main}"
COMMIT_MSG="${3:-OmniOffice v2.0 (Windows + Android + Workflows)}"

echo "=== OmniOffice -> GitHub Push ==="

if ! command -v git >/dev/null 2>&1; then
  echo "Ошибка: git не установлен." >&2
  exit 1
fi

if [ ! -d ".git" ]; then
  git init
  git branch -M "$BRANCH"
fi

if [ -n "$REPO_URL" ]; then
  if git remote | grep -qx "origin"; then
    git remote set-url origin "$REPO_URL"
  else
    git remote add origin "$REPO_URL"
  fi
fi

ORIGIN_URL="$(git remote get-url origin 2>/dev/null || true)"
if [ -z "$ORIGIN_URL" ]; then
  echo "Укажите URL репозитория: ./scripts/push-to-github.sh https://github.com/OWNER/REPO.git" >&2
  exit 1
fi

if command -v gh >/dev/null 2>&1; then
  if ! gh auth status >/dev/null 2>&1; then
    gh auth login -s repo,workflow
  else
    gh auth refresh -h github.com -s workflow >/dev/null 2>&1 || true
  fi
  gh auth setup-git >/dev/null 2>&1 || true
fi

git add -A
if [ -n "$(git status --porcelain)" ]; then
  git commit -m "$COMMIT_MSG"
fi

git push -u origin "$BRANCH"
echo "Готово! Все файлы (включая .github/workflows/) отправлены в $ORIGIN_URL ($BRANCH)."
