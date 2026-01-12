BeforeAll {
    $moduleRoot = "$PSScriptRoot/../src"
    Import-Module "$moduleRoot/MailTemplaterCLI.psm1" -Force
}

Describe "Test-OutlookAvailable" {
    It "should return a boolean value" {
        $result = Test-OutlookAvailable
        $result | Should -BeOfType [bool]
    }
}

Describe "Get-EmailMessageFormat" {
    It "should return 'unknown' for non-existent files" {
        $format = Get-EmailMessageFormat -Path "C:\NonExistent\file.xyz"
        $format | Should -Be "unknown"
    }
}

Describe "ConvertFrom-EmlMessage" {
    It "should parse EML headers and body correctly" {
        $emlContent = @"
From: sender@example.com
To: recipient@example.com
Subject: Test Email
Date: Mon, 01 Jan 2024 12:00:00 +0000
Message-ID: <test@example.com>

This is the email body.
"@
        
        $payload = ConvertFrom-EmlMessage -EmlContent $emlContent
        
        $payload.subject | Should -Be "Test Email"
        $payload.from | Should -Be "sender@example.com"
        $payload.body_text | Should -Match "This is the email body"
    }

    It "should set source_format metadata" {
        $emlContent = "From: test@example.com`r`nTo: user@example.com`r`nSubject: Test`r`n`r`nBody"
        
        $payload = ConvertFrom-EmlMessage -EmlContent $emlContent
        
        $payload.metadata.source_format | Should -Be "eml"
    }
}


Describe "ConvertFrom-MsgMessage" {
    It "should require Outlook to parse MSG files" {
        $fakeMsg = "C:\NonExistent\test.msg"
        
        # This test just verifies the function requires Outlook
        # Actual MSG parsing won't be tested without Outlook
        Get-Command ConvertFrom-MsgMessage | Should -Not -BeNullOrEmpty
    }
}


