# Tests/AgentDocs.Tests.ps1
# Verifies every *-Outlook* command and parameter in .github/**/*.md exists in OutlookPOSH

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', '')]param()

BeforeDiscovery {
    $repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    $docs = Get-ChildItem (Join-Path $repoRoot '.github') -Recurse -Filter '*.md'
    $script:DocParamCases = [System.Collections.Generic.List[hashtable]]::new()
    $script:DocCmdCases   = [System.Collections.Generic.List[hashtable]]::new()

    foreach ($d in $docs) {
        $raw = Get-Content -LiteralPath $d.FullName -Raw
        $blocks = [regex]::Matches($raw, '(?s)```powershell\r?\n(.*?)```')
        foreach ($b in $blocks) {
            $ast = [System.Management.Automation.Language.Parser]::ParseInput($b.Groups[1].Value, [ref]$null, [ref]$null)
            foreach ($c in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                $name = $c.GetCommandName()
                if ($name -like '*-Outlook*') {
                    $script:DocCmdCases.Add(@{ File = $d.Name; Cmd = $name })
                    foreach ($p in ($c.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] })) {
                        $script:DocParamCases.Add(@{ File = $d.Name; Cmd = $name; Param = $p.ParameterName })
                    }
                }
            }
        }
    }
}

BeforeAll {
    $modulePath = (Resolve-Path (Join-Path $PSScriptRoot '..\OutlookPOSH\OutlookPOSH.psd1')).Path
    Get-Module OutlookPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -DisableNameChecking -ErrorAction Stop
}

AfterAll {
    Get-Module OutlookPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'Agent docs match OutlookPOSH module signatures' {
    It '<File>: command <Cmd> exists' -ForEach $script:DocCmdCases {
        Get-Command $Cmd -Module OutlookPOSH -ErrorAction SilentlyContinue | Should -Not -BeNullOrEmpty
    }

    It '<File>: <Cmd> -<Param> exists' -ForEach $script:DocParamCases {
        $cmdInfo = Get-Command $Cmd -Module OutlookPOSH -ErrorAction SilentlyContinue
        $cmdInfo | Should -Not -BeNullOrEmpty
        $cmdInfo.Parameters.Keys | Should -Contain $Param
    }
}
