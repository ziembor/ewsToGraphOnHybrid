# Shared output helpers for the verification scripts. Dot-sourced, not run directly.

$script:Checks = New-Object System.Collections.Generic.List[object]

function Add-Check {
    param(
        [Parameter(Mandatory = $true)][ValidateSet("OK", "WARN", "FAIL", "INFO")][string]$Status,
        [Parameter(Mandatory = $true)][string]$Target,
        [Parameter(Mandatory = $true)][string]$Check,
        [string]$Detail = "",
        [string]$NextStep = ""
    )

    $script:Checks.Add([pscustomobject]@{
            Status = $Status; Target = $Target; Check = $Check; Detail = $Detail; NextStep = $NextStep
        })

    $color = @{ OK = "Green"; WARN = "Yellow"; FAIL = "Red"; INFO = "Cyan" }[$Status]
    Write-Host ("[{0,-4}] " -f $Status) -ForegroundColor $color -NoNewline
    Write-Host ("{0}: {1}" -f $Target, $Check) -NoNewline
    if ($Detail) { Write-Host (" - {0}" -f $Detail) } else { Write-Host "" }
}

function Show-NextStep {
    param([string[]]$WhenClean)

    $fail = @($script:Checks | Where-Object { $_.Status -eq "FAIL" })
    $warn = @($script:Checks | Where-Object { $_.Status -eq "WARN" })

    Write-Host ""
    Write-Host ("Result: {0} failed, {1} warnings, {2} checks in total" -f $fail.Count, $warn.Count, $script:Checks.Count)
    Write-Host ""
    Write-Host "Possible next steps" -ForegroundColor Cyan

    # Failures first, then warnings and notes. The same step is listed once, with every target it applies to.
    $number = 0
    $steps = [ordered]@{}
    foreach ($status in "FAIL", "WARN", "INFO", "OK") {
        foreach ($item in ($script:Checks | Where-Object { $_.Status -eq $status -and $_.NextStep })) {
            if (-not $steps.Contains($item.NextStep)) { $steps[$item.NextStep] = @() }
            if ($steps[$item.NextStep] -notcontains $item.Target) { $steps[$item.NextStep] += $item.Target }
        }
    }
    foreach ($step in $steps.Keys) {
        $number++
        Write-Host ("  {0}. [{1}] {2}" -f $number, ($steps[$step] -join ", "), $step)
    }

    if ($fail.Count -eq 0) {
        foreach ($step in $WhenClean) {
            $number++
            Write-Host ("  {0}. {1}" -f $number, $step)
        }
    } else {
        Write-Host "  Fix the failed checks, then run this script again."
    }
    Write-Host ""
    Write-Host "This script only reads the current state. It changed nothing."
}

function ConvertTo-BuildVersion {
    # "15.02.2562.058" -> 15.2.2562.58
    param([string]$Text)
    $version = $null
    if ([version]::TryParse($Text, [ref]$version)) { return $version }
    return $null
}

function Get-EwsShutdownDaysLeft {
    return [int][math]::Floor(([datetime]"2027-04-01" - (Get-Date).Date).TotalDays)
}
