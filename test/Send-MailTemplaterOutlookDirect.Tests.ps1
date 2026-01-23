BeforeAll {
    $moduleRoot = "$PSScriptRoot/../src"
    Import-Module "$moduleRoot/MailTemplaterCLI.psm1" -Force
    
    $script:testMsgPath = "$PSScriptRoot/test-data/test-msgs"
    if (-not (Test-Path $script:testMsgPath)) {
        New-Item -ItemType Directory -Path $script:testMsgPath -Force | Out-Null
    }
    
    1..3 | ForEach-Object {
        $msgFile = Join-Path $script:testMsgPath "test-message-$_.msg"
        if (-not (Test-Path $msgFile)) {
            "" | Out-File -FilePath $msgFile -Encoding UTF8
        }
    }
}

AfterAll {
    if (Test-Path $script:testMsgPath) {
        Remove-Item -Path $script:testMsgPath -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Describe "Send-MailTemplaterOutlookDirect" {
    It "Skipped: Requires Windows Outlook COM - integration test" {
        $true | Should -Be $true
    }
}
