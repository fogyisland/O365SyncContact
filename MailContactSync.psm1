# MailContactSync.psm1 — Office 365 邮件联系人同步逻辑
Set-StrictMode -Version Latest

function Import-ContactFile {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "源文件不存在: $Path"
    }

    $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    $rows = switch ($ext) {
        '.csv'  { Import-Csv -LiteralPath $Path -Encoding UTF8 }
        '.xlsx' {
            if (-not (Get-Module -ListAvailable ImportExcel)) {
                throw "未找到 ImportExcel 模块，无法读取 Excel 文件 $Path。请先以管理员 PowerShell 运行: Install-Module ImportExcel -Scope AllUsers"
            }
            Import-Module ImportExcel -ErrorAction Stop
            # 不传 -WorksheetName,ImportExcel 默认取第一张工作表(传 $null 会被 ImportExcel 7.x 参数验证拒绝)
            # 用 -Path(ImportExcel 7.x 没有 -LiteralPath)
            Import-Excel -Path $Path
        }
        default { throw "不支持的源文件扩展名 '$ext'（仅支持 .csv / .xlsx）: $Path" }
    }

    if ($null -eq $rows) { $rows = @() }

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
    $getProp = {
        param($Obj, $Name)
        $p = $Obj.PSObject.Properties[$Name]
        if ($p) { "$($p.Value)" } else { '' }
    }
    foreach ($c in $Contacts) {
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
    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue
    function Enc([string]$s) { [System.Web.HttpUtility]::HtmlEncode($s) }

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

function Get-ManagedContacts {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ManagedTag)

    $mailContacts = Get-MailContact -ResultSize Unlimited -Filter "CustomAttribute2 -eq '$ManagedTag'"
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($mc in $mailContacts) {
        $c = Get-Contact -Identity $mc.Identity
        $out.Add([pscustomobject]@{
            Email       = ("$($mc.ExternalEmailAddress)" -replace '^SMTP:','').Trim().ToLowerInvariant()
            Identity    = $mc.Identity
            DisplayName = "$($mc.DisplayName)"
            FirstName   = "$($c.FirstName)"
            LastName    = "$($c.LastName)"
            Company     = "$($c.Company)"
            Department  = "$($c.Department)"
            Title       = "$($c.Title)"
            Phone       = "$($c.Phone)"
            MobilePhone = "$($c.MobilePhone)"
        })
    }
    return $out.ToArray()
}

function Invoke-ContactChanges {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Diff,
        [Parameter(Mandatory)][string]$ManagedTag
    )
    $failed = New-Object System.Collections.Generic.List[object]

    foreach ($c in $Diff.ToCreate) {
        try {
            New-MailContact -Name $c.DisplayName -DisplayName $c.DisplayName `
                -ExternalEmailAddress $c.Email -FirstName $c.FirstName -LastName $c.LastName -ErrorAction Stop | Out-Null
            Set-MailContact -Identity $c.Email -CustomAttribute2 $ManagedTag -ErrorAction Stop
            Set-Contact -Identity $c.Email -Company $c.Company -Department $c.Department `
                -Title $c.Title -Phone $c.Phone -MobilePhone $c.MobilePhone -ErrorAction Stop
        } catch {
            $failed.Add([pscustomobject]@{ Email=$c.Email; Reason="新建失败: $($_.Exception.Message)" })
        }
    }
    foreach ($u in $Diff.ToUpdate) {
        $d = $u.Desired
        try {
            Set-MailContact -Identity $d.Email -DisplayName $d.DisplayName -ErrorAction Stop
            Set-Contact -Identity $d.Email -FirstName $d.FirstName -LastName $d.LastName `
                -Company $d.Company -Department $d.Department -Title $d.Title `
                -Phone $d.Phone -MobilePhone $d.MobilePhone -ErrorAction Stop
        } catch {
            $failed.Add([pscustomobject]@{ Email=$d.Email; Reason="更新失败: $($_.Exception.Message)" })
        }
    }
    foreach ($c in $Diff.ToDelete) {
        try {
            Remove-MailContact -Identity $c.Email -Confirm:$false -ErrorAction Stop
        } catch {
            $failed.Add([pscustomobject]@{ Email=$c.Email; Reason="删除失败: $($_.Exception.Message)" })
        }
    }
    return @{ Failed = $failed.ToArray() }
}

function Send-SyncReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Config,
        [Parameter(Mandatory)][string]$HtmlBody,
        [Parameter(Mandatory)][string]$Subject
    )
    $params = @{
        SmtpServer  = $Config.SmtpServer
        Port        = $Config.SmtpPort
        From        = $Config.SmtpFrom
        To          = $Config.SmtpTo
        Subject     = $Subject
        Body        = $HtmlBody
        BodyAsHtml  = $true
        Encoding       = [System.Text.Encoding]::UTF8
        SubjectEncoding = [System.Text.Encoding]::UTF8
        BodyEncoding    = [System.Text.Encoding]::UTF8
    }
    if ($Config.SmtpUseSsl) { $params.UseSsl = $true }
    if ($Config.SmtpCredentialPath -and (Test-Path -LiteralPath $Config.SmtpCredentialPath)) {
        $params.Credential = Import-Clixml -LiteralPath $Config.SmtpCredentialPath
    }
    Send-MailMessage @params
}

Export-ModuleMember -Function *-*
