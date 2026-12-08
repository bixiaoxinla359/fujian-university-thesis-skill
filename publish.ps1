# 双向同步并推送（仓库为 README/CHANGELOG/INSTALL/publish.ps1 的真相源）
# 用法：pwsh -File publish.ps1 -Message "更新说明"

param(
    [string]$Message = "chore: sync skill updates",
    [string]$SkillDir = "$env:USERPROFILE\.dsh\skills\fujian-university-thesis"
)

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path $SkillDir)) {
    throw "找不到 skill 目录：$SkillDir"
}

# ---------- 1) 反向同步：仓库侧维护的四个文件 + workflows → 本地 skill ----------
$repoOnly = @("README.md", "CHANGELOG.md", "INSTALL.md", "publish.ps1")
foreach ($f in $repoOnly) {
    if (Test-Path (Join-Path $PSScriptRoot $f)) {
        Copy-Item (Join-Path $PSScriptRoot $f) (Join-Path $SkillDir $f) -Force
    }
}
if (Test-Path (Join-Path $PSScriptRoot "workflows")) {
    robocopy "$PSScriptRoot\workflows" "$SkillDir\workflows" /MIR /NJH /NJS /NP | Out-Null
}

# ---------- 2) 正向同步：skill → 仓库 ----------
robocopy $SkillDir . SKILL.md selfcheck.py /NJH /NJS /NP | Out-Null
robocopy "$SkillDir\references" ".\references" /MIR /XD __pycache__ 精读报告 /NJH /NJS /NP | Out-Null
robocopy "$SkillDir\scripts" ".\scripts" /MIR /XD __pycache__ /XF frontmatter.py /NJH /NJS /NP | Out-Null
robocopy "$SkillDir\templates" ".\templates" /MIR /XD __pycache__ /NJH /NJS /NP | Out-Null
robocopy "$SkillDir\workflows" ".\workflows" /MIR /NJH /NJS /NP | Out-Null

# ---------- 3) 提交并推送 ----------
git add -A
$changed = (git status --porcelain | Measure-Object).Count
if ($changed -eq 0) {
    Write-Host "没有变化，无需推送。"
    exit 0
}
git -c user.name="bixiaoxinla359" -c user.email="bixiaoxinla359@users.noreply.github.com" commit -q -m $Message
git push origin main
Write-Host "已推送 $changed 个文件的变更。"
