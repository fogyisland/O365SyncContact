BeforeAll {
    $modulePath = Join-Path (Join-Path $PSScriptRoot '..') 'MailContactSync.psm1'
    Import-Module $modulePath -Force
}

Describe 'Module loads' {
    It 'imports without error' {
        Get-Module MailContactSync | Should -Not -BeNullOrEmpty
    }
}
