# The Word writer is the source that other projects copy. Each copying project keeps the files below
# unchanged, records their hashes and has a test that fails when its copy differs. This test is the other
# half: it fails when one of the files changes here, so that a change is never made without the copies
# being told.
#
# When this fails and the change is meant: put the new hash in the table below in the same pull request,
# and say in the pull request text which file changed, so that the projects holding a copy can copy it again
# and update their own recorded hash.
#
# The hash is the SHA-256 of the file as it is in the repository (with its byte order mark and with line
# feeds as line ends). Carriage returns are left out before hashing, so a Windows checkout gives the same
# value.
Describe 'Word writer source files' {
    BeforeDiscovery {
        $writerFiles = @(
            @{ Name = 'ConvertTo-MtWordText.ps1'; Hash = '2d48415aba6227fb62c2686f23b955e67df4cd226eff4185c4f94790c266cc95' }
            @{ Name = 'Get-MtWordRun.ps1'; Hash = 'ff5a97ff1cd9eb674032809aec5cc41ff0c72fa6506bf14ee8068636e9f5edb2' }
            @{ Name = 'Get-MtWordParagraph.ps1'; Hash = 'e06e62233068df33e5a0f3e8215fda49502178cdb0d7c279a12176bd387c030c' }
            @{ Name = 'Get-MtWordTable.ps1'; Hash = '4440afbf7b853cd0f1eef4938b994d0c50133e21cbe7c16a64a89c2dfb8b6467' }
            @{ Name = 'Export-MtWordDocument.ps1'; Hash = 'daed4671842a6ce83cb97189bd2b39d51577689c3f5df5230872d56b98c2182c' }
            @{ Name = 'Get-MtWordLink.ps1'; Hash = '89f86ae8d24f0cf3faae28aa358ed8e9b10a42ef2ef9809ad21cc45bd79a090e' }
            @{ Name = 'Get-MtWordImageSize.ps1'; Hash = '9d7d7af73e6820fe205e3d7fc8244bd857739969207600a5c5fcae28a5941583' }
        )
    }

    BeforeAll {
        $script:WriterFolder = (Resolve-Path "$PSScriptRoot/../../internal/report/word").Path

        function Get-WriterFileHash {
            param([string] $Path)
            $bytes = [System.IO.File]::ReadAllBytes($Path)
            $withoutCarriageReturns = [byte[]]@($bytes | Where-Object { $_ -ne 13 })
            $sha = [System.Security.Cryptography.SHA256]::Create()
            try {
                -join ($sha.ComputeHash($withoutCarriageReturns) | ForEach-Object { $_.ToString('x2') })
            } finally {
                $sha.Dispose()
            }
        }
    }

    It '<Name> is unchanged, or its recorded hash was updated with it' -ForEach $writerFiles {
        $path = Join-Path -Path $script:WriterFolder -ChildPath $Name
        $path | Should -Exist
        Get-WriterFileHash -Path $path | Should -Be $Hash -Because "$Name is copied by other projects: update the hash in this test and name the file in the pull request text so the copies can follow"
    }
}
