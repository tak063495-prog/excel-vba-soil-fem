param([Parameter(Mandatory=$true)][string]$Book,[Parameter(Mandatory=$true)][string]$Out,[string]$StartAt='')
$ErrorActionPreference='Stop'
$Book=(Resolve-Path -LiteralPath $Book).Path
$destination=[IO.Path]::GetFullPath($Out)
if(Test-Path -LiteralPath $destination){throw 'Preserve existing evidence; choose a new output directory.'}
New-Item -ItemType Directory -Path $destination | Out-Null
foreach($fixture in (Get-ChildItem -LiteralPath "$PSScriptRoot/tmp/issues108_109_fixtures" -Filter '*.json' | Where-Object {$_.BaseName -ge $StartAt} | Sort-Object Name)){
 $extra=@()
 if($fixture.BaseName -like 'issue109_*'){$extra=@('-Resume','-ResumeState','C000006','-ReopenResume')}
 Write-Output "START $($fixture.BaseName)"
 & pwsh -NoProfile -File "$PSScriptRoot/run_groundwater_fixture.ps1" -Book $Book -Fixture $fixture.FullName -Out (Join-Path $destination $fixture.BaseName) -Native OFF @extra *> (Join-Path $destination ($fixture.BaseName+'.log'))
 if($LASTEXITCODE -ne 0){throw "Failed $($fixture.BaseName); inspect the case log."}
 Write-Output "PASS $($fixture.BaseName)"
}
Write-Output 'PASS all Issue #108/#109 fixture executions'
