# Runs inside Windows. The arguments are fixed here because prlctl exec handles complex ones badly.
# The Mac side puts the files in \\Mac\windows-check\run and reads the results from
# \\Mac\windows-check\results.
$ErrorActionPreference = "Stop"
$py = "$env:LOCALAPPDATA\Programs\Python\Python312-arm64\python.exe"
$share = "\\Mac\windows-check"
$work = "C:\xlpivot-check"
# Right after a resume the shared folder can take a moment to appear.
for ($i = 0; $i -lt 30 -and -not (Test-Path "$share\run"); $i++) { Start-Sleep -Seconds 2 }
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
New-Item -ItemType Directory -Path "$work\in", "$work\out" | Out-Null
Copy-Item "$share\run\*.xlsx" "$work\in"
Copy-Item "$share\run\expected.json" "$work\in"
Copy-Item "$share\tools\excel_check.py" "$work\excel_check.py"
& $py "$work\excel_check.py" "$work\in" "$work\out" --limit 120
$code = $LASTEXITCODE
if (Test-Path "$share\results") { Remove-Item -Recurse -Force "$share\results" }
New-Item -ItemType Directory -Path "$share\results" | Out-Null
Copy-Item "$work\out\*" "$share\results"
exit $code
