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

Export-ModuleMember -Function *-*
