# 安装到豆包 Skill 目录（Windows）：先备份旧版，再整目录复制。
$ErrorActionPreference = "Stop"
$src = Split-Path -Parent $MyInvocation.MyCommand.Path
$name = "math-lesson-plan-template"
$dest = Join-Path $env:LOCALAPPDATA "Doubao\Default\.doubao\agent_mode\workspace\.user_skills\$name"

if (Test-Path $dest) {
  $bak = "$dest.bak." + (Get-Date -Format "yyyyMMddHHmmss")
  Move-Item $dest $bak
  Write-Host "已备份旧版：$bak"
}

New-Item -ItemType Directory -Force -Path $dest | Out-Null
Copy-Item "$src\SKILL.md" $dest
Copy-Item "$src\references" $dest -Recurse
Copy-Item "$src\scripts" $dest -Recurse
Copy-Item "$src\assets" $dest -Recurse
foreach ($f in @("VERSION","README.md","CHANGELOG.md","NOTICE.md","MANIFEST.sha256")) {
  $p = Join-Path $src $f
  if (Test-Path $p) { Copy-Item $p $dest }
}

Write-Host "安装完成：$dest"
Get-ChildItem $dest | Select-Object -ExpandProperty Name
