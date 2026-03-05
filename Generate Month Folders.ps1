# Get the current year
$year = (Get-Date).Year

# Base path where everything will be created
$basePath = $PSScriptRoot
if (-not $basePath) {
    $basePath = Split-Path -Parent $MyInvocation.MyCommand.Path
}


# Ensure base path exists
if (!(Test-Path $basePath)) {
    New-Item -ItemType Directory -Path $basePath | Out-Null
}

# Loop through all 12 months
for ($month = 1; $month -le 12; $month++) {

    # Get month name
    $monthName = (Get-Culture).DateTimeFormat.GetMonthName($month)

    # Create month folder: "1. January"
    $monthFolder = Join-Path $basePath "$month. $monthName"
    New-Item -ItemType Directory -Path $monthFolder -Force | Out-Null

    # Get all days in the month
    $daysInMonth = [DateTime]::DaysInMonth($year, $month)

    $currentStart = $null

    for ($day = 1; $day -le $daysInMonth; $day++) {

        $date = Get-Date -Year $year -Month $month -Day $day

        # Check if weekday (Mon–Fri)
        if ($date.DayOfWeek -in 'Monday','Tuesday','Wednesday','Thursday','Friday') {

            # Start of a new weekday block
            if (-not $currentStart) {
                $currentStart = $day
            }

            # If it's the last day of the month OR tomorrow is weekend
            $tomorrow = $date.AddDays(1)
            $endBlock = $tomorrow.Month -ne $month -or $tomorrow.DayOfWeek -in 'Saturday','Sunday'

            if ($endBlock) {
                $rangeName = "$currentStart-$day $($date.ToString('MMM').ToUpper())"
                $rangeFolder = Join-Path $monthFolder $rangeName
                New-Item -ItemType Directory -Path $rangeFolder -Force | Out-Null

                # Create subfolders
                foreach ($sub in @("NEEDS RESEARCH","NEEDS MOVMENT","COMPLETED", "MOVEMENT VAL CW")) {
                    New-Item -ItemType Directory -Path (Join-Path $rangeFolder $sub) -Force | Out-Null
                }

                # Reset for next block
                $currentStart = $null
            }
        }
        else {
            # Reset if weekend
            $currentStart = $null
        }
    }
}
