# Tests/OneNotePOSH.Module.Tests.ps1
# Pester 5+ tests - module manifest, loading, exports, COM interop type, and helpers

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', '')]param()

BeforeAll {
    $modulePath = (Resolve-Path (Join-Path $PSScriptRoot '..\OneNotePOSH\OneNotePOSH.psd1')).Path
}

Describe 'OneNotePOSH Module' {
    Context 'Module manifest' {
        It 'Manifest file exists' {
            Test-Path $modulePath | Should -BeTrue
        }

        It 'Manifest is valid' {
            { Test-ModuleManifest -Path $modulePath -ErrorAction Stop } | Should -Not -Throw
        }

        It 'Manifest has correct RootModule' {
            (Test-ModuleManifest -Path $modulePath).RootModule | Should -Be 'OneNotePOSH.psm1'
        }
    }

    Context 'Module loads and exports' {
        BeforeAll {
            Get-Module OneNotePOSH -ErrorAction SilentlyContinue | Remove-Module -Force
            Import-Module $modulePath -Force -ErrorAction Stop
        }

        AfterAll {
            Get-Module OneNotePOSH -ErrorAction SilentlyContinue | Remove-Module -Force
        }

        It 'Module is loaded with version matching manifest' {
            $manifest = Test-ModuleManifest -Path $modulePath
            (Get-Module OneNotePOSH).Version | Should -Be $manifest.Version
        }

        It 'Exports every function listed in manifest (42 functions)' {
            $manifest = Test-ModuleManifest -Path $modulePath
            $exported = @((Get-Module OneNotePOSH).ExportedFunctions.Keys | Sort-Object)
            $expected = @($manifest.ExportedFunctions.Keys | Sort-Object)
            $exported.Count | Should -Be 42
            $exported | Should -Be $expected
        }

        It 'Does not leak private helper functions' {
            $exported = (Get-Module OneNotePOSH).ExportedFunctions.Keys
            foreach ($priv in @('Connect-OneNoteSession', 'Disconnect-OneNoteSession', 'Test-OneNoteAlive', 'Format-OneNoteOutput', 'Resolve-OneNoteEnum', 'Get-OneNoteHierarchyDoc')) {
                $exported | Should -Not -Contain $priv
            }
        }

        It 'Loads embedded ComImport interop types' {
            ([System.Management.Automation.PSTypeName]'OneNotePoshInterop.IOneNoteApp').Type | Should -Not -BeNullOrEmpty
            ([System.Management.Automation.PSTypeName]'OneNotePoshInterop.OneNoteFactory').Type | Should -Not -BeNullOrEmpty
        }

        It 'HTML escape and plain-text extraction helpers work' {
            $mod = Get-Module OneNotePOSH
            & $mod {
                ConvertTo-OneNoteEscapedHtml 'A & B <tag>' | Should -Be 'A &amp; B &lt;tag&gt;'
                ConvertFrom-OneNoteHtml "<span style='font-weight:bold'>Hello &amp; World</span>" | Should -Be 'Hello & World'
            }
        }
    }
}
