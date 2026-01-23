BeforeAll {
    $moduleRoot = "$PSScriptRoot/../src"
    Import-Module "$moduleRoot/MailTemplaterCLI.psm1" -Force
}

Describe "Get-OutlookAccounts" {
    It "Skipped: requires Outlook COM" {
        Set-ItResult -Skipped -Because "Outlook COM testing requires Win32 COM objects"
    }
}

Describe "Test-MsgFileValidity" {
    It "should return false if file doesn't exist" {
        $result = Test-MsgFileValidity -MsgPath "C:\NonExistent\file.msg"
        $result | Should -Be $false
    }
}

Describe "Test-OutlookAvailable" {
    It "should work with Outlook available or not" {
        $result = Test-OutlookAvailable
        $result | Should -BeOfType bool
    }
}
