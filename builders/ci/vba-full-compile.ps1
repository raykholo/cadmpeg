# Full compile of VBA modules in 64-bit Excel: CompileOnDemand off, so every procedure is compiled, not only the ones a
# test entry touches. Host types (SolidWorks, Inventor, Solid Edge) are rewritten to Object first, so a module that
# early-binds still compiles outside its host. Prints one line per module: OK or FAIL (with the error when Excel gives one).
param([Parameter(Mandatory=$true)][string]$Dir)
$k = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
$c = 'HKCU:\Software\Microsoft\VBA\7.1\Common'
if (-not (Test-Path $c)) { New-Item -Path $c -Force | Out-Null }
$old = (Get-ItemProperty $k -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
$oldC = (Get-ItemProperty $c -Name CompileOnDemand -ErrorAction SilentlyContinue).CompileOnDemand
Set-ItemProperty $k -Name AccessVBOM -Value 1 -Type DWord
Set-ItemProperty $c -Name CompileOnDemand -Value 0 -Type DWord
$hostTypes = 'SldWorks|ModelDoc2|PartDoc|AssemblyDoc|DrawingDoc|Feature|FeatureManager|SketchManager|SelectionMgr|ModelDocExtension|Body2|Face2|Edge|Entity|Component2|Configuration|SketchSegment|Sketch|View|Sheet|MathUtility|MathPoint|MathVector|MathTransform|CustomPropertyManager|Dimension|DisplayDimension|Note|Annotation|Mate2|IModelDoc2|ISldWorks|swconst\.\w+|SwConst\.\w+|Inventor\.\w+|SolidEdge\w*\.\w+'
$fail = 0
try {
  foreach ($f in Get-ChildItem -Path $Dir -Filter *.bas) {
    $src = Get-Content -Raw -Path $f.FullName
    $src = [regex]::Replace($src, "\bAs\s+(New\s+)?(SldWorks|SwConst|swconst|SwCommands|Inventor|SolidEdge\w*)\.\w+(\.\w+)?", 'As Object')
    $src = [regex]::Replace($src, "\bAs\s+(New\s+)?($hostTypes)\b", 'As Object')
    $src = [regex]::Replace($src, "\bIs\s+(SldWorks|SwConst|swconst|Inventor|SolidEdge\w*)\.\w+", 'Is Object')
    # In Excel, Application is Excel's and early-bound: reach the host's members late, as the host would.
    $src = [regex]::Replace($src, "\bApplication\.(SldWorks|ActiveDocument|ThisApplication)\b", 'CallByName(Application, "$1", VbGet)')
    $tmp = Join-Path $env:TEMP ("vbac-" + $f.Name)
    [IO.File]::WriteAllText($tmp, $src, [Text.Encoding]::GetEncoding(1252))
    $before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
    $job = Start-Job -ScriptBlock {
      param($tmp)
      $xl = New-Object -ComObject Excel.Application; $xl.DisplayAlerts = $false
      try {
        $wb = $xl.Workbooks.Add()
        $comp = $wb.VBProject.VBComponents.Import($tmp)
        # The probe goes into the imported module itself: VBA compiles per module, so a probe elsewhere proves nothing.
        $comp.CodeModule.AddFromString("Public Sub ZzCompileProbe()`r`nEnd Sub")
        $null = $xl.Run("'" + $wb.Name + "'!" + $comp.Name + ".ZzCompileProbe")
        "OK"
        $wb.Close($false)
      } catch { "FAIL " + $_.Exception.Message } finally { $xl.Quit() }
    } -ArgumentList $tmp
    if (Wait-Job $job -Timeout 120) { $r = (Receive-Job $job) -join ' ' } else {
      $r = 'FAIL compile error (Excel showed a compile-error dialog)'
      Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | Stop-Process -Force
    }
    Remove-Job $job -Force; Remove-Item $tmp -ErrorAction SilentlyContinue
    if ($r -notmatch '^OK') { $fail++ }
    "{0}: {1}" -f $f.Name, $r
  }
} finally {
  if ($null -eq $old) { Remove-ItemProperty $k -Name AccessVBOM -ErrorAction SilentlyContinue } else { Set-ItemProperty $k -Name AccessVBOM -Value $old -Type DWord }
  if ($null -eq $oldC) { Remove-ItemProperty $c -Name CompileOnDemand -ErrorAction SilentlyContinue } else { Set-ItemProperty $c -Name CompileOnDemand -Value $oldC -Type DWord }
}
exit $fail
