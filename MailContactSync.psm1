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

Export-ModuleMember -Function *-*
