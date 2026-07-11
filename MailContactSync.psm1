# MailContactSync.psm1 — Office 365 邮件联系人同步逻辑
Set-StrictMode -Version Latest

function Import-ContactCsv {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "CSV 文件不存在: $Path"
    }
    $rows = Import-Csv -LiteralPath $Path -Encoding UTF8
    $valid = New-Object System.Collections.Generic.List[object]
    $invalid = New-Object System.Collections.Generic.List[object]
    $emailRegex = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

    foreach ($r in $rows) {
        $email = ("$($r.Email)").Trim().ToLowerInvariant()
        $display = ("$($r.DisplayName)").Trim()
        if (-not $email) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = '缺少 Email' }); continue
        }
        if ($email -notmatch $emailRegex) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = "邮箱格式非法: $email" }); continue
        }
        if (-not $display) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = "缺少 DisplayName: $email" }); continue
        }
        $valid.Add([pscustomobject]@{
            Email       = $email
            DisplayName = $display
            FirstName   = ("$($r.FirstName)").Trim()
            LastName    = ("$($r.LastName)").Trim()
            Company     = ("$($r.Company)").Trim()
            Department  = ("$($r.Department)").Trim()
            Title       = ("$($r.Title)").Trim()
            Phone       = ("$($r.Phone)").Trim()
            MobilePhone = ("$($r.MobilePhone)").Trim()
        })
    }
    return @{ Valid = $valid.ToArray(); Invalid = $invalid.ToArray() }
}

function Compare-ContactSets {
    [CmdletBinding()]
    param(
        [object[]]$Desired = @(),
        [object[]]$Existing = @()
    )
    $fields = 'DisplayName','FirstName','LastName','Company','Department','Title','Phone','MobilePhone'
    $existingMap = @{}
    foreach ($e in $Existing) { $existingMap[$e.Email] = $e }
    $desiredMap = @{}
    foreach ($d in $Desired) { $desiredMap[$d.Email] = $d }

    $toCreate = New-Object System.Collections.Generic.List[object]
    $toUpdate = New-Object System.Collections.Generic.List[object]
    $toDelete = New-Object System.Collections.Generic.List[object]

    foreach ($d in $Desired) {
        if (-not $existingMap.ContainsKey($d.Email)) {
            $toCreate.Add($d)
        } else {
            $ex = $existingMap[$d.Email]
            $changed = New-Object System.Collections.Generic.List[string]
            foreach ($f in $fields) {
                $dv = ("$($d.$f)").Trim()
                $ev = ("$($ex.$f)").Trim()
                if ($dv -ne $ev) { $changed.Add($f) }
            }
            if ($changed.Count -gt 0) {
                $toUpdate.Add([pscustomobject]@{ Desired = $d; ChangedFields = $changed.ToArray() })
            }
        }
    }
    foreach ($e in $Existing) {
        if (-not $desiredMap.ContainsKey($e.Email)) { $toDelete.Add($e) }
    }
    return [pscustomobject]@{
        ToCreate = $toCreate.ToArray()
        ToUpdate = $toUpdate.ToArray()
        ToDelete = $toDelete.ToArray()
    }
}

function Add-DisplayNameTag {
    [CmdletBinding()]
    param(
        [object[]]$Contacts = @(),
        [string]$Tag = '(coremail)'
    )
    if (-not $Contacts -or $Contacts.Count -eq 0) { return @() }
    $suffix = " $Tag"
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($c in $Contacts) {
        $getProp = {
            param($Obj, $Name)
            $p = $Obj.PSObject.Properties[$Name]
            if ($p) { "$($p.Value)" } else { '' }
        }
        $name = & $getProp $c 'DisplayName'
        if ($name.EndsWith($suffix, [System.StringComparison]::Ordinal)) {
            $newName = $name
        } else {
            $newName = "$name$suffix"
        }
        $result.Add([pscustomobject]@{
            Email        = (& $getProp $c 'Email').Trim()
            DisplayName  = $newName
            FirstName    = (& $getProp $c 'FirstName').Trim()
            LastName     = (& $getProp $c 'LastName').Trim()
            Company      = (& $getProp $c 'Company').Trim()
            Department   = (& $getProp $c 'Department').Trim()
            Title        = (& $getProp $c 'Title').Trim()
            Phone        = (& $getProp $c 'Phone').Trim()
            MobilePhone  = (& $getProp $c 'MobilePhone').Trim()
        })
    }
    return $result.ToArray()
}

function Format-SyncReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Diff,
        [object[]]$Invalid = @(),
        [datetime]$Timestamp = (Get-Date)
    )
    function Enc([string]$s) { [System.Web.HttpUtility]::HtmlEncode($s) }
    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    $cCreate = $Diff.ToCreate.Count
    $cUpdate = $Diff.ToUpdate.Count
    $cDelete = $Diff.ToDelete.Count
    $cFail   = $Invalid.Count

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("<html><body style='font-family:Segoe UI,Microsoft YaHei,sans-serif'>")
    [void]$sb.Append("<h2>Office 365 邮件联系人同步报告</h2>")
    [void]$sb.Append("<p>执行时间：$($Timestamp.ToString('yyyy-MM-dd HH:mm:ss'))</p>")
    [void]$sb.Append("<p>汇总：<b style='color:#2e7d32'>新增 $cCreate</b> / <b style='color:#ef6c00'>修改 $cUpdate</b> / <b style='color:#c62828'>删除 $cDelete</b> / <b>失败 $cFail</b></p>")

    if (($cCreate + $cUpdate + $cDelete) -eq 0) {
        [void]$sb.Append("<p><i>本次无变更。</i></p>")
    }

    function Section($title, $color, $rowsHtml) {
        if (-not $rowsHtml) { return '' }
        "<h3 style='color:$color'>$title</h3><table border='1' cellpadding='6' cellspacing='0' style='border-collapse:collapse'>$rowsHtml</table>"
    }

    if ($cCreate) {
        $rows = "<tr><th>DisplayName</th><th>Email</th></tr>"
        foreach ($c in $Diff.ToCreate) { $rows += "<tr><td>$(Enc $c.DisplayName)</td><td>$(Enc $c.Email)</td></tr>" }
        [void]$sb.Append((Section '新增' '#2e7d32' $rows))
    }
    if ($cUpdate) {
        $rows = "<tr><th>DisplayName</th><th>Email</th><th>改动字段</th></tr>"
        foreach ($u in $Diff.ToUpdate) { $rows += "<tr><td>$(Enc $u.Desired.DisplayName)</td><td>$(Enc $u.Desired.Email)</td><td>$(Enc ($u.ChangedFields -join ', '))</td></tr>" }
        [void]$sb.Append((Section '修改' '#ef6c00' $rows))
    }
    if ($cDelete) {
        $rows = "<tr><th>DisplayName</th><th>Email</th></tr>"
        foreach ($c in $Diff.ToDelete) { $rows += "<tr><td>$(Enc $c.DisplayName)</td><td>$(Enc $c.Email)</td></tr>" }
        [void]$sb.Append((Section '删除' '#c62828' $rows))
    }
    if ($cFail) {
        $rows = "<tr><th>原因</th></tr>"
        foreach ($i in $Invalid) { $rows += "<tr><td>$(Enc $i.Reason)</td></tr>" }
        [void]$sb.Append((Section '失败/跳过' '#616161' $rows))
    }
    [void]$sb.Append("</body></html>")
    return $sb.ToString()
}

Export-ModuleMember -Function *-*
