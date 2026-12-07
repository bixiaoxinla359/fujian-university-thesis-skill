﻿﻿# 从本机 skill 目录同步到本仓库并推送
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

# 只同步内容，不同步 __pycache__ / 个人 frontmatter / assets 大文件
robocopy $SkillDir . SKILL.md selfcheck.py /NJH /NJS /NP | Out-Null
robocopy "$SkillDir\references" ".\references" /MIR /XD __pycache__ 精读报告 /NJH /NJS /NP | Out-Null
robocopy "$SkillDir\scripts" ".\scripts" /MIR /XD __pycache__ /XF frontmatter.py /NJH /NJS /NP | Out-Null
robocopy "$SkillDir\templates" ".\templates" /MIR /XD __pycache__ /NJH /NJS /NP | Out-Null

git add -A
$changed = (git status --porcelain | Measure-Object).Count
if ($changed -eq 0) {
    Write-Host "没有变化，无需推送。"
    exit 0
}
git -c user.name="OolleyW" -c user.email="OolleyW@users.noreply.github.com" commit -q -m $Message
git push origin main
Write-Host "已推送 $changed 个文件的变更。"
