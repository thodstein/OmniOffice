param(
  [string]$RepoUrl = "",
  [string]$Branch = "main",
  [string]$CommitMessage = "OmniOffice v2.0 (Windows + Android + Workflows)"
)

$ErrorActionPreference = "Stop"
Write-Host "=== OmniOffice -> GitHub Push (Windows) ===" -ForegroundColor Cyan

if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
  Write-Error "Git не найден. Установите Git for Windows: https://git-scm.com/download/win"
}

if (-not (Test-Path ".git")) {
  git init
  git branch -M $Branch
}

if ($RepoUrl) {
  $existing = git remote 2>$null
  if ($existing -contains "origin") {
    git remote set-url origin $RepoUrl
  } else {
    git remote add origin $RepoUrl
  }
}

$originUrl = git remote get-url origin 2>$null
if (-not $originUrl) {
  Write-Error "Укажите URL репозитория: .\scripts\push-to-github.ps1 -RepoUrl https://github.com/OWNER/REPO.git"
}

if (Get-Command gh -ErrorAction SilentlyContinue) {
  Write-Host "Проверка авторизации GitHub CLI (включая scope workflow)..." -ForegroundColor Yellow
  gh auth status 2>$null
  if ($LASTEXITCODE -ne 0) {
    gh auth login -s repo,workflow
  } else {
    gh auth refresh -h github.com -s workflow 2>$null
  }
  gh auth setup-git 2>$null
}

git add -A
$status = git status --porcelain
if (-not $status) {
  Write-Host "Нет новых локальных изменений для коммита. Отправляем текущую ветку..." -ForegroundColor Yellow
} else {
  git commit -m $CommitMessage
}

git push -u origin $Branch
Write-Host "Готово! Все файлы (включая .github/workflows/) отправлены в $originUrl ($Branch)." -ForegroundColor Green
