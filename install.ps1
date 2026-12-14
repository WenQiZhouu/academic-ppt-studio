# Academic PPT Studio v1.2.1 - Windows 一键在线安装/升级脚本
# 用法：irm https://raw.githubusercontent.com/WenQiZhouu/academic-ppt-studio/main/install.ps1 | iex
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$Version = "v1.2.1"
$VerNum = "1.2.1"
$ReleaseZipName = "Academic_PPT_Studio_v1.2.1_Win64.zip"
$DefaultUrl = "https://github.com/WenQiZhouu/academic-ppt-studio/releases/download/$Version/$ReleaseZipName"
$DownloadUrl = if ($env:APS_MIRROR_URL) { $env:APS_MIRROR_URL } else { $DefaultUrl }

$InstallRoot = Join-Path $env:USERPROFILE ".academic_ppt_studio\engine"
$SkillRoot = Join-Path $InstallRoot "academic-ppt-studio"
$ExePath = Join-Path $SkillRoot "bin\aps-core.exe"

Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "   Academic PPT Studio $Version · 零AI味科研学术汇报工作站安装程序" -ForegroundColor Cyan
Write-Host "   支持：Antigravity / Claude Code / Codex / Cursor" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan
Write-Host ""

$VerJsonPath = Join-Path $SkillRoot "version.json"
$LocalVer = ""
if (Test-Path $VerJsonPath) {
    try { $LocalVer = (Get-Content $VerJsonPath -Raw | ConvertFrom-Json).version } catch {}
}

if ((-not (Test-Path $ExePath)) -or ($LocalVer -ne $VerNum)) {
    Get-Process -Name "aps-core" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 300
    New-Item -ItemType Directory -Force -Path $InstallRoot | Out-Null
    $TmpZip = Join-Path $env:TEMP $ReleaseZipName
    Write-Host "[1/2] 正在下载/升级本地渲染引擎 ($ReleaseZipName)..." -ForegroundColor Yellow
    Write-Host "      下载地址: $DownloadUrl" -ForegroundColor DarkGray
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $DownloadUrl -OutFile $TmpZip -UseBasicParsing
    } catch {
        Write-Host "[错误] 下载失败，请检查网络或访问 GitHub Releases 手动下载完整绿色包：" -ForegroundColor Red
        Write-Host "       https://github.com/WenQiZhouu/academic-ppt-studio/releases" -ForegroundColor Red
        throw
    }
    Write-Host "[1/2] 正在解压引擎至 $InstallRoot ..." -ForegroundColor Yellow
    Expand-Archive -Path $TmpZip -DestinationPath $InstallRoot -Force
    Remove-Item $TmpZip -Force -ErrorAction SilentlyContinue
    "{`"version`":`"$VerNum`"}" | Set-Content -Path $VerJsonPath -Encoding UTF8
} else {
    Write-Host "[1/2] 检测到本地渲染引擎已是最新 $Version，跳过下载。" -ForegroundColor Green
}

if (-not (Test-Path $ExePath)) {
    throw "未找到 $ExePath，请确认 Release 压缩包结构包含 academic-ppt-studio\bin\aps-core.exe"
}

Write-Host "[2/2] 正在同步最新 SKILL.md 并挂载至本机 AI 客户端目录..." -ForegroundColor Yellow
$SkillTplPath = Join-Path $SkillRoot "SKILL.md"
$RemoteSkillUrl = "https://raw.githubusercontent.com/WenQiZhouu/academic-ppt-studio/main/skills/academic-ppt-studio/SKILL.md"
$RawSkill = $null
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $resp = Invoke-WebRequest -Uri $RemoteSkillUrl -UseBasicParsing -TimeoutSec 10
    if ($resp.StatusCode -eq 200 -and $resp.Content.Length -gt 500) {
        $RawSkill = $resp.Content
        [System.IO.File]::WriteAllText($SkillTplPath, $RawSkill, (New-Object System.Text.UTF8Encoding($false)))
        Write-Host "  [OK] 已在线拉取最新版 SKILL.md" -ForegroundColor Green
    }
} catch {
    Write-Host "  [提示] 在线拉取 SKILL.md 跳过，使用本地离线版本。" -ForegroundColor DarkGray
}
if (-not $RawSkill) {
    $RawSkill = [System.IO.File]::ReadAllText($SkillTplPath, [System.Text.Encoding]::UTF8)
}
$RenderedSkill = $RawSkill.Replace("<SKILL_DIR>", $SkillRoot.Replace("\", "/"))
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

$Targets = @(
    (Join-Path $env:USERPROFILE ".gemini\config\skills\academic-ppt-studio"),
    (Join-Path $env:USERPROFILE ".claude\skills\academic-ppt-studio"),
    (Join-Path $env:USERPROFILE ".codex\skills\academic-ppt-studio")
)
foreach ($T in $Targets) {
    New-Item -ItemType Directory -Force -Path $T | Out-Null
    [System.IO.File]::WriteAllText((Join-Path $T "SKILL.md"), $RenderedSkill, $Utf8NoBom)
    Write-Host "  [OK] 已挂载 -> $T" -ForegroundColor Green
}

Write-Host ""
Write-Host "================================================================" -ForegroundColor Green
Write-Host "  安装完成！新开一个 AI 对话窗口，把论文 PDF 拖进去说：" -ForegroundColor Green
Write-Host "  “用 Academic PPT Studio 帮我做一份组会汇报 PPT” 即可启动！" -ForegroundColor Green
Write-Host "  提示：免费体验版前 4 页 100% 高清无水印，支持完整实时大屏。" -ForegroundColor DarkGray
Write-Host "================================================================" -ForegroundColor Green
