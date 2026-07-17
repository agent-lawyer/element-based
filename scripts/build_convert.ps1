# element-based/scripts/build_convert.ps1
# 把 _build/raw/*.doc 批量另存为 assets/templates/*.docx（Word COM）
#
# PowerShell 5.1 COM notes:
#   - SaveAs2() avoids [ref] type issues with SaveAs().
#   - Use a regular foreach loop (not ForEach-Object pipeline) so $_ is
#     not clobbered inside catch blocks.
#   - Set AutomationSecurity + ConfirmConversions to prevent blocking dialogs.
$ErrorActionPreference = "Stop"
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent   # → d:\Project\yaosushi_skill
$src  = Join-Path $root "_build\raw"
$dst  = Join-Path $root "element-based\assets\templates"
New-Item -ItemType Directory -Force -Path $dst | Out-Null

$word = New-Object -ComObject Word.Application
$word.Visible = $false
# wdAlertsNone = 0: suppress ALL dialogs
$word.DisplayAlerts = 0
# Disable macro security dialogs (msoAutomationSecurityForceDisable = 3)
try { $word.AutomationSecurity = 3 } catch {}
# Don't ask about format conversion
try { $word.Options.ConfirmConversions = $false } catch {}

$ok = 0
$fail = [System.Collections.Generic.List[string]]::new()

try {
    $docFiles = Get-ChildItem (Join-Path $src "*.doc")
    foreach ($file in $docFiles) {
        $srcPath = $file.FullName
        $outPath = Join-Path $dst ($file.BaseName + ".docx")
        try {
            # Open(FileName, ConfirmConversions=false, ReadOnly=false)
            # ReadOnly=$false so SaveAs2 won't complain about saving over a read-only doc
            $doc = $word.Documents.Open($srcPath, $false, $false)
            # SaveAs2(FileName, FileFormat=16) — 16 = wdFormatXMLDocument (.docx)
            $doc.SaveAs2($outPath, 16)
            $doc.Close($false)
            $ok++
        } catch {
            $errMsg = $_.Exception.Message
            $fail.Add("$($file.Name): $errMsg")
        }
    }
} finally {
    try { $word.Quit() } catch {}
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}

Write-Output "converted $ok file(s)"
foreach ($f in $fail) {
    Write-Output "  FAIL $f"
}
