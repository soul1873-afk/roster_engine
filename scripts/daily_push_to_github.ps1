# 매일 작업 내용을 GitHub에 자동 커밋·푸시하는 스크립트
# 사용법: PowerShell에서 .\scripts\daily_push_to_github.ps1
# 또는 작업 스케줄러에 등록하여 매일 실행

$ErrorActionPreference = "Stop"
# 스크립트가 scripts\ 폴더 안에 있으므로, 프로젝트 루트 = scripts의 부모
$ProjectRoot = Split-Path -Parent $PSScriptRoot
if (-not (Test-Path (Join-Path $ProjectRoot ".git"))) {
    Write-Host "Git 저장소가 없습니다. 먼저 프로젝트 폴더에서 다음을 실행하세요:"
    Write-Host "  git init"
    Write-Host "  git remote add origin https://github.com/사용자명/저장소명.git"
    exit 1
}

Set-Location $ProjectRoot

# 변경 사항이 없으면 커밋 건너뛰기
$status = git status --porcelain 2>$null
if ([string]::IsNullOrWhiteSpace($status)) {
    Write-Host "변경 사항 없음. 푸시만 시도합니다."
    git push 2>$null
    if ($LASTEXITCODE -ne 0) { git push -u origin main 2>$null }; if ($LASTEXITCODE -ne 0) { git push -u origin master 2>$null }
    exit 0
}

$dateStr = Get-Date -Format "yyyy-MM-dd HH:mm"
git add -A
git commit -m "daily: $dateStr" 2>$null
if ($LASTEXITCODE -ne 0) {
    # nothing to commit (already committed) 등
    Write-Host "커밋 생략 (변경 없음 또는 이미 커밋됨)"
}
git push 2>$null
if ($LASTEXITCODE -ne 0) { git push -u origin main 2>$null }
if ($LASTEXITCODE -ne 0) { git push -u origin master 2>$null }
if ($LASTEXITCODE -eq 0) { Write-Host "푸시 완료: $dateStr" } else { Write-Host "푸시 실패. remote/브랜치 확인 필요." }
