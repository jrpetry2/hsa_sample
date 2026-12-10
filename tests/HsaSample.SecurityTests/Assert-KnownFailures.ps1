$ErrorActionPreference = "Stop"
$project = Join-Path $PSScriptRoot "HsaSample.SecurityTests.csproj"
$results = Join-Path $PSScriptRoot "TestResults"
$knownPath = Join-Path $PSScriptRoot "known-failures.txt"

if (Test-Path $results) { Remove-Item -Recurse -Force $results }
New-Item -ItemType Directory -Path $results | Out-Null

& dotnet test $project --configuration Release --logger "trx;LogFileName=results.trx" --results-directory $results
if ($LASTEXITCODE -ne 0 -and -not (Test-Path (Join-Path $results "results.trx"))) {
  throw "dotnet test failed before writing results."
}

$known = New-Object "System.Collections.Generic.HashSet[string]"
Get-Content $knownPath | ForEach-Object {
  $line = $_.Trim()
  if ($line -and -not $line.StartsWith("#")) { [void]$known.Add($line) }
}

[xml]$trx = Get-Content (Join-Path $results "results.trx")
$ns = New-Object System.Xml.XmlNamespaceManager($trx.NameTable)
$ns.AddNamespace("t", "http://microsoft.com/schemas/VisualStudio/TeamTest/2010")

$definitions = @{}
foreach ($unit in $trx.SelectNodes("//t:UnitTest", $ns)) {
  $method = $unit.SelectSingleNode("t:TestMethod", $ns)
  $definitions[$unit.id] = "$($method.className).$($method.name)"
}

$failed = New-Object System.Collections.Generic.List[string]
$passedKnown = New-Object System.Collections.Generic.List[string]
$seen = New-Object "System.Collections.Generic.HashSet[string]"
foreach ($result in $trx.SelectNodes("//t:UnitTestResult", $ns)) {
  $name = $definitions[$result.testId]
  if (-not $name) { $name = $result.testName }
  [void]$seen.Add($name)
  if ($result.outcome -eq "Failed") { $failed.Add($name) }
  elseif ($result.outcome -eq "Passed" -and $known.Contains($name)) { $passedKnown.Add($name) }
}

$unexpected = @($failed | Where-Object { -not $known.Contains($_) })
$missing = @($known | Where-Object { -not $seen.Contains($_) })

if ($unexpected.Count -gt 0) {
  Write-Output "New security test failure:"
  $unexpected | ForEach-Object { Write-Output "  $_" }
  exit 1
}
if ($passedKnown.Count -gt 0) {
  Write-Output "These known failures now pass. Remove them from known-failures.txt:"
  $passedKnown | ForEach-Object { Write-Output "  $_" }
  exit 1
}
if ($missing.Count -gt 0) {
  Write-Output "known-failures.txt names a test that did not run:"
  $missing | ForEach-Object { Write-Output "  $_" }
  exit 1
}

Write-Output "Security check passed. Known failures: $($failed.Count). New failures: 0."
exit 0
