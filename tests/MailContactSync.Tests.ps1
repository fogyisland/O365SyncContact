BeforeAll {
    $modulePath = Join-Path (Join-Path $PSScriptRoot '..') 'MailContactSync.psm1'
    Import-Module $modulePath -Force
}

Describe 'Module loads' {
    It 'imports without error' {
        Get-Module MailContactSync | Should -Not -BeNullOrEmpty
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
