BeforeAll {
    $modulePath = Join-Path (Join-Path $PSScriptRoot '..') 'MailContactSync.psm1'
    Import-Module $modulePath -Force
}

Describe 'Module loads' {
    It 'imports without error' {
        Get-Module MailContactSync | Should -Not -BeNullOrEmpty
    }
}

Describe 'Send-SyncReport' {
    BeforeAll {
        # 桩必须有全部编码/相关参数，让 Pester ParameterFilter 能取值
        function global:Send-MailMessage {
            [CmdletBinding()]
            param(
                [Parameter()][string]$SmtpServer,
                [Parameter()][int]$Port,
                [Parameter()][string]$From,
                [Parameter()][string[]]$To,
                [Parameter()][string]$Subject,
                [Parameter()][string]$Body,
                [Parameter()][switch]$BodyAsHtml,
                [Parameter()][System.Text.Encoding]$Encoding,
                [Parameter()][System.Text.Encoding]$SubjectEncoding,
                [Parameter()][System.Text.Encoding]$BodyEncoding,
                [Parameter()][switch]$UseSsl,
                [Parameter()][pscredential]$Credential
            )
        }
        Mock -ModuleName MailContactSync Send-MailMessage { }
    }
    It 'sends UTF-8 mail with configured params' {
        $cfg = @{ SmtpServer='smtp.x.com'; SmtpPort=25; SmtpUseSsl=$false;
                  SmtpFrom='from@x.com'; SmtpTo=@('to@x.com'); SmtpCredentialPath='' }
        Send-SyncReport -Config $cfg -HtmlBody '<html>中文</html>' -Subject '同步报告'
        Should -Invoke -ModuleName MailContactSync Send-MailMessage -Times 1 -ParameterFilter {
            $Encoding -eq ([System.Text.Encoding]::UTF8) -and
            $SubjectEncoding -eq ([System.Text.Encoding]::UTF8) -and
            $BodyEncoding -eq ([System.Text.Encoding]::UTF8) -and
            $BodyAsHtml -eq $true
        }
    }
}

Describe 'Import-ContactCsv' {
    BeforeAll {
        $tmp = Join-Path $TestDrive 'c.csv'
        $lines = @(
            'Email,DisplayName,FirstName,LastName,Company,Department,Title,Phone,MobilePhone'
            'ZHANG.San@Partner.com , 张三,三,张,合作伙伴科技,采购部,采购经理,010-1,138'
            'bad-email,李四,四,李,公司,部门,职位,021,139'
            ',无邮箱,,,,,,'
        )
        [System.IO.File]::WriteAllLines($tmp, $lines, (New-Object System.Text.UTF8Encoding($true)))
        $script:result = Import-ContactCsv -Path $tmp
    }

    It 'keeps the valid Chinese row' {
        $script:result.Valid.Count | Should -Be 1
        $script:result.Valid[0].DisplayName | Should -Be '张三'
    }
    It 'normalizes email to lowercase and trims' {
        $script:result.Valid[0].Email | Should -Be 'zhang.san@partner.com'
    }
    It 'rejects invalid email and missing email' {
        $script:result.Invalid.Count | Should -Be 2
    }
    It 'emits Chinese Reason text without mojibake' {
        ($script:result.Invalid.Reason -join ' ') | Should -Match '邮箱格式非法'
    }
}

Describe 'Compare-ContactSets' {
    BeforeAll {
        $desired = @(
            [pscustomobject]@{ Email='a@x.com'; DisplayName='新增甲'; FirstName='';LastName='';Company='';Department='';Title='';Phone='';MobilePhone='' }
            [pscustomobject]@{ Email='b@x.com'; DisplayName='乙改'; FirstName='';LastName='';Company='新公司';Department='';Title='';Phone='';MobilePhone='' }
        )
        $existing = @(
            [pscustomobject]@{ Email='b@x.com'; DisplayName='乙改'; FirstName='';LastName='';Company='旧公司';Department='';Title='';Phone='';MobilePhone='' }
            [pscustomobject]@{ Email='c@x.com'; DisplayName='待删丙'; FirstName='';LastName='';Company='';Department='';Title='';Phone='';MobilePhone='' }
        )
        $script:diff = Compare-ContactSets -Desired $desired -Existing $existing
    }
    It 'detects create' { $script:diff.ToCreate.Email | Should -Be 'a@x.com' }
    It 'detects delete' { $script:diff.ToDelete.Email | Should -Be 'c@x.com' }
    It 'detects update with changed field' {
        $script:diff.ToUpdate.Count | Should -Be 1
        $script:diff.ToUpdate[0].ChangedFields | Should -Contain 'Company'
    }
    It 'ignores unchanged contact' {
        # b only Company changes; DisplayName same should not be reported
        $script:diff.ToUpdate[0].ChangedFields | Should -Not -Contain 'DisplayName'
    }
}

Describe 'Format-SyncReport' {
    It 'renders colored sections and counts' {
        $diff = [pscustomobject]@{
            ToCreate = @([pscustomobject]@{ Email='a@x.com'; DisplayName='新增甲' })
            ToUpdate = @([pscustomobject]@{ Desired=[pscustomobject]@{ Email='b@x.com'; DisplayName='乙' }; ChangedFields=@('Company') })
            ToDelete = @([pscustomobject]@{ Email='c@x.com'; DisplayName='丙' })
        }
        $html = Format-SyncReport -Diff $diff -Invalid @() -Timestamp ([datetime]'2026-07-11T09:00:00')
        $html | Should -Match '新增甲'
        $html | Should -Match '#2e7d32'   # 绿
        $html | Should -Match '#ef6c00'   # 橙
        $html | Should -Match '#c62828'   # 红
        $html | Should -Match 'Company'
    }
    It 'shows no-change notice when empty' {
        $empty = [pscustomobject]@{ ToCreate=@(); ToUpdate=@(); ToDelete=@() }
        $html = Format-SyncReport -Diff $empty -Invalid @() -Timestamp (Get-Date)
        $html | Should -Match '本次无变更'
    }
}

Describe 'Add-DisplayNameTag' {
    BeforeAll {
        $script:contacts = @(
            [pscustomobject]@{ Email='a@x.com'; DisplayName='张三' }
            [pscustomobject]@{ Email='b@x.com'; DisplayName='John Doe' }
            [pscustomobject]@{ Email='c@x.com'; DisplayName='王五 (coremail)' }
            [pscustomobject]@{ Email='d@x.com'; DisplayName='Alice (coremail)' }
        )
        $script:tagged = Add-DisplayNameTag -Contacts $script:contacts
    }
    It 'appends tag to plain Chinese name' {
        ($script:tagged | Where-Object Email -EQ 'a@x.com').DisplayName | Should -Be '张三 (coremail)'
    }
    It 'appends tag to plain English name' {
        ($script:tagged | Where-Object Email -EQ 'b@x.com').DisplayName | Should -Be 'John Doe (coremail)'
    }
    It 'is idempotent: does not double-append Chinese name with tag' {
        ($script:tagged | Where-Object Email -EQ 'c@x.com').DisplayName | Should -Be '王五 (coremail)'
    }
    It 'is idempotent: does not double-append English name with tag' {
        ($script:tagged | Where-Object Email -EQ 'd@x.com').DisplayName | Should -Be 'Alice (coremail)'
    }
    It 'does not mutate the input objects' {
        # 输入对象保持原样（防回归：实现不应就地改写）
        ($script:contacts | Where-Object Email -EQ 'a@x.com').DisplayName | Should -Be '张三'
    }
    It 'preserves the count and email keys' {
        $script:tagged.Count | Should -Be 4
        ($script:tagged.Email -join ',') | Should -Be 'a@x.com,b@x.com,c@x.com,d@x.com'
    }
    It 'handles empty input' {
        Add-DisplayNameTag -Contacts @() | Should -BeNullOrEmpty
    }
    It 'honors a custom tag' {
        $one = @([pscustomobject]@{ Email='e@x.com'; DisplayName='丙' })
        (Add-DisplayNameTag -Contacts $one -Tag '(sync)')[0].DisplayName | Should -Be '丙 (sync)'
    }
}

Describe 'Invoke-ContactChanges' {
    BeforeAll {
        # 在模块作用域内 Mock Exchange cmdlet
        # 定义 stub 以便 Mock -ModuleName 找到目标 cmdlet（EXO module 不存在）——
        # 这些 stub 必须有 param() 让 PowerShell 绑定参数，Pester 才能在 ParameterFilter 中取值
        function global:New-MailContact {
            [CmdletBinding()]
            param(
                [Parameter()][string]$Name,
                [Parameter()][string]$DisplayName,
                [Parameter()][string]$ExternalEmailAddress,
                [Parameter()][string]$FirstName,
                [Parameter()][string]$LastName
            )
        }
        function global:Set-MailContact {
            [CmdletBinding()]
            param(
                [Parameter()][string]$Identity,
                [Parameter()][string]$CustomAttribute2,
                [Parameter()][string]$DisplayName
            )
        }
        function global:Set-Contact {
            [CmdletBinding()]
            param(
                [Parameter()][string]$Identity,
                [Parameter()][string]$FirstName,
                [Parameter()][string]$LastName,
                [Parameter()][string]$Company,
                [Parameter()][string]$Department,
                [Parameter()][string]$Title,
                [Parameter()][string]$Phone,
                [Parameter()][string]$MobilePhone
            )
        }
        function global:Remove-MailContact {
            [CmdletBinding()]
            param(
                [Parameter()][string]$Identity,
                [Parameter()][switch]$Confirm
            )
        }
        function global:Get-MailContact {
            [CmdletBinding()]
            param(
                [Parameter()][string]$Identity,
                [Parameter()][string]$Filter,
                [Parameter()][int]$ResultSize
            )
        }
        function global:Get-Contact {
            [CmdletBinding()]
            param([Parameter()][string]$Identity)
        }
        Mock -ModuleName MailContactSync New-MailContact { }
        Mock -ModuleName MailContactSync Set-MailContact { }
        Mock -ModuleName MailContactSync Set-Contact { }
        Mock -ModuleName MailContactSync Remove-MailContact { }
    }
    It 'calls New/Set/Remove per diff and tags new contacts' {
        $diff = [pscustomobject]@{
            ToCreate = @([pscustomobject]@{ Email='a@x.com'; DisplayName='甲'; FirstName='';LastName='';Company='';Department='';Title='';Phone='';MobilePhone='' })
            ToUpdate = @([pscustomobject]@{ Desired=[pscustomobject]@{ Email='b@x.com'; DisplayName='乙'; FirstName='';LastName='';Company='C';Department='';Title='';Phone='';MobilePhone='' }; ChangedFields=@('Company') })
            ToDelete = @([pscustomobject]@{ Email='c@x.com'; DisplayName='丙' })
        }
        $res = Invoke-ContactChanges -Diff $diff -ManagedTag 'CSVSync'
        Should -Invoke -ModuleName MailContactSync New-MailContact -Times 1
        Should -Invoke -ModuleName MailContactSync Set-MailContact -Times 1 -ParameterFilter { $CustomAttribute2 -eq 'CSVSync' }
        Should -Invoke -ModuleName MailContactSync Remove-MailContact -Times 1
        $res.Failed.Count | Should -Be 0
    }
}
