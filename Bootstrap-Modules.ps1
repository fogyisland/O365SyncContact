# Bootstrap-Modules.ps1 — 把脚本依赖的 PowerShell 模块下载到当前目录的 ./module/
# 用法：以管理员(或普通用户) PowerShell 执行:  .\Bootstrap-Modules.ps1
# 作用：Sync-MailContacts.ps1 启动时会把 ./module/ 优先加入 PSModulePath,
#       避免污染系统全局模块表。
[CmdletBinding()]
param(
    [string]$Path = (Join-Path $PSScriptRoot 'module'),
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

# 需要的模块清单
$modules = @(
    @{ Name = 'ExchangeOnlineManagement'; Required = $true  ; Note = 'EXO V3 模块（Connect/New/Set/Remove-MailContact 等）' }
    @{ Name = 'ImportExcel';              Required = $false ; Note = '可选：仅当 SourceFile 是 .xlsx 时需要' }
)

if (-not (Test-Path -LiteralPath $Path)) {
    New-Item -ItemType Directory -Path $Path -Force | Out-Null
    Write-Host "已创建模块目录: $Path" -ForegroundColor Cyan
} elseif ($Force) {
    Write-Host "Force 模式:清理 $Path ..." -ForegroundColor Yellow
    Get-ChildItem -LiteralPath $Path -Force | Remove-Item -Recurse -Force
    New-Item -ItemType Directory -Path $Path -Force | Out-Null
}

# 优先使用 PSGallery;若失败则提示检查网络
try {
    $repo = Get-PSRepository -Name PSGallery -ErrorAction Stop
    if ($repo.InstallationPolicy -ne 'Trusted') {
        Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction SilentlyContinue
    }
} catch {
    throw '未找到 PSGallery 仓库。请确认 PowerShellGet 已就绪(Win10/11 自带;Win Server 2016 需先行: Install-PackageProvider NuGet -Force)'
}

foreach ($m in $modules) {
    $saved = Get-ChildItem -LiteralPath $Path -Directory -Filter $m.Name -ErrorAction SilentlyContinue
    if ($saved -and -not $Force) {
        Write-Host "  [已存在] $($m.Name) ($($saved.Count) 个版本)" -ForegroundColor DarkGray
        continue
    }
    Write-Host "  [下载中] $($m.Name) ..." -ForegroundColor Cyan
    try {
        Save-Module -Name $m.Name -Path $Path -Force -ErrorAction Stop
        Write-Host "  [OK]      $($m.Name)" -ForegroundColor Green
    } catch {
        if ($m.Required) {
            Write-Host "  [FAIL]    $($m.Name) 必装模块下载失败: $($_.Exception.Message)" -ForegroundColor Red
            throw
        } else {
            Write-Host "  [跳过]    $($m.Name) (非必需,下载失败不影响): $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
}

Write-Host ""
Write-Host "完成。模块已下载到: $Path" -ForegroundColor Green
Write-Host "下次运行 .\Sync-MailContacts.ps1 时,脚本会自动把 $Path 加入 PSModulePath。" -ForegroundColor Green
