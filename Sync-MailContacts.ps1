[CmdletBinding()]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'config.psd1'),
    [string]$DisplayNameTag = ''   # 空串 = 用 config.DisplayNameTag
)

# --- 优先使用 ./module/ 下的模块（不污染系统全局 PowerShell）---
$localModulePath = Join-Path $PSScriptRoot 'module'
if (Test-Path -LiteralPath $localModulePath) {
    $env:PSModulePath = "$localModulePath$([IO.Path]::PathSeparator)$env:PSModulePath"
}

# --- 中文编码：控制台输出 ---
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'MailContactSync.psm1') -Force
$Config = Import-PowerShellDataFile -LiteralPath $ConfigPath

# --- 日志（UTF-8）---
if (-not (Test-Path $Config.LogPath)) { New-Item -ItemType Directory -Path $Config.LogPath -Force | Out-Null }
$logFile = Join-Path $Config.LogPath ("sync-{0:yyyyMMdd-HHmmss}.log" -f (Get-Date))
function Log([string]$m) {
    $line = "{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $m
    Write-Host $line
    $line | Out-File -LiteralPath $logFile -Append -Encoding UTF8
}

# --- DisplayNameTag：CLI 覆盖 config；校验括号 ---
if ([string]::IsNullOrEmpty($DisplayNameTag)) {
    $tag = [string]$Config.DisplayNameTag
} else {
    $tag = $DisplayNameTag
}
if ($tag.Length -lt 2 -or -not $tag.StartsWith('(') -or -not $tag.EndsWith(')')) {
    throw "DisplayNameTag '$tag' 必须以 '(' 开头、')' 结尾（含括号），例如 '(coremail)' / '(sync)'"
}
Log "DisplayName 标签: $tag"

$connected = $false
try {
    Log "连接 Exchange Online ..."
    Connect-ExchangeOnline -AppId $Config.AppId -CertificateThumbprint $Config.CertificateThumbprint `
        -Organization $Config.Organization -ShowBanner:$false
    $connected = $true

    Log "读取源文件: $($Config.SourceFile)"
    $source = Import-ContactFile -Path $Config.SourceFile
    Log "源文件有效 $($source.Valid.Count) 行，无效 $($source.Invalid.Count) 行"

    Log "应用 DisplayName 标签 '$tag' ..."
    $tagged = Add-DisplayNameTag -Contacts $source.Valid -Tag $tag

    Log "拉取托管联系人 (CustomAttribute2='$($Config.ManagedTag)') ..."
    $existing = Get-ManagedContacts -ManagedTag $Config.ManagedTag

    $diff = Compare-ContactSets -Desired $tagged -Existing $existing
    Log "比对结果：新增 $($diff.ToCreate.Count) / 修改 $($diff.ToUpdate.Count) / 删除 $($diff.ToDelete.Count)"

    $apply = Invoke-ContactChanges -Diff $diff -ManagedTag $Config.ManagedTag
    $allInvalid = @($source.Invalid) + @($apply.Failed)
    Log "执行完成，失败/跳过 $($allInvalid.Count) 项"

    $html = Format-SyncReport -Diff $diff -Invalid $allInvalid -Timestamp (Get-Date)
    $subject = "O365联系人同步 [$tag] 新增$($diff.ToCreate.Count)/改$($diff.ToUpdate.Count)/删$($diff.ToDelete.Count)/败$($allInvalid.Count)"
    Send-SyncReport -Config $Config -HtmlBody $html -Subject $subject
    Log "报告邮件已发送"
}
catch {
    $err = $_.Exception.Message
    Log "严重错误: $err"
    try {
        $failDiff = [pscustomobject]@{ ToCreate = @(); ToUpdate = @(); ToDelete = @() }
        $failInvalid = @([pscustomobject]@{ Reason = $err })
        $body = Format-SyncReport -Diff $failDiff -Invalid $failInvalid -Timestamp (Get-Date)
        $failSubject = "O365联系人同步 [$tag] [失败]"
        Send-SyncReport -Config $Config -HtmlBody $body -Subject $failSubject
    } catch { Log "告警邮件发送失败: $($_.Exception.Message)" }
    exit 1
}
finally {
    if ($connected) { Disconnect-ExchangeOnline -Confirm:$false }
}
