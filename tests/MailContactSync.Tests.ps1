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
        $csvLines = @(
            'Email,DisplayName,FirstName,LastName,Company,Department,Title,Phone,MobilePhone'
            'ZHANG.San@Partner.com , 寮犱笁,涓?寮?鍚堜綔浼欎即绉戞妧,閲囪喘閮?閲囪喘缁忕悊,010-1,138'
            'bad-email,鏉庡洓,鍥?鏉?鍏徃,閮ㄩ棬,鑱屼綅,021,139'
            ',鏃犻偖绠?,,,,,'
        )
        [System.IO.File]::WriteAllLines($tmp, $csvLines, (New-Object System.Text.UTF8Encoding($true)))
        $script:result = Import-ContactCsv -Path $tmp
    }

    It 'keeps the valid Chinese row' {
        $script:result.Valid.Count | Should -Be 1
        $script:result.Valid[0].DisplayName | Should -Be '寮犱笁'
    }
    It 'normalizes email to lowercase and trims' {
        $script:result.Valid[0].Email | Should -Be 'zhang.san@partner.com'
    }
    It 'rejects invalid email and missing email' {
        $script:result.Invalid.Count | Should -Be 2
    }
}

Describe 'Compare-ContactSets' {
    BeforeAll {
        $desired = @(
            [pscustomobject]@{ Email='a@x.com'; DisplayName='NewA'; FirstName='';LastName='';Company='';Department='';Title='';Phone='';MobilePhone='' }
            [pscustomobject]@{ Email='b@x.com'; DisplayName='B-Modified'; FirstName='';LastName='';Company='NewCo';Department='';Title='';Phone='';MobilePhone='' }
        )
        $existing = @(
            [pscustomobject]@{ Email='b@x.com'; DisplayName='B-Modified'; FirstName='';LastName='';Company='OldCo';Department='';Title='';Phone='';MobilePhone='' }
            [pscustomobject]@{ Email='c@x.com'; DisplayName='DeleteC'; FirstName='';LastName='';Company='';Department='';Title='';Phone='';MobilePhone='' }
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