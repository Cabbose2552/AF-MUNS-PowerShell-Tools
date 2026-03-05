<#
    © 2025 Nathan Thomas Nolan
    CC BY-SA 4.0
    nolanit43@gmail.com
    nathan.nolan@us.af.mil
    +81 090-9803-2552
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Define filters as name => array of allowed headers
$filters = @{
	"1. MSP" = @("Structure", "Grid Location", "DODIC", "NSN", "Noun","Quantity","Condition Code","Lot/WSN","Serial/WSN","ADR Number","CIIC","Hazard Class","Storage Compat","Customer")
	"2. MSP/Cont" = @("Structure", "Grid Location", "Outer Container", "Container", "DODIC", "NSN", "Noun","Quantity","Condition Code","Lot/WSN","Serial/WSN","ADR Number","CIIC","Hazard Class","Storage Compat","Customer")
	"3. THR" = @("#Operation Date","Structure","Grid Location","DODIC","NSN","Noun","Operation No","Created By","Last Changed By","To Structure","Lot","Serial No","Container","To Grid Location","Unit Price","Unit Cost","Quanity")
}

# Create form
$form = New-Object System.Windows.Forms.Form
$form.Text = "CSV File Loader"
$form.Size = New-Object System.Drawing.Size(600,400)
$form.StartPosition = "CenterScreen"

# Folder selection
$folderLabel = New-Object System.Windows.Forms.Label
$folderLabel.Text = "Directory:"
$folderLabel.Location = New-Object System.Drawing.Point(10,10)
$folderLabel.AutoSize = $true
$form.Controls.Add($folderLabel)

$folderPathBox = New-Object System.Windows.Forms.TextBox
$folderPathBox.Size = New-Object System.Drawing.Size(400,20)
$folderPathBox.Location = New-Object System.Drawing.Point(80,10)
$folderPathBox.Text = [System.IO.Path]::Combine($env:USERPROFILE, "Downloads")
$form.Controls.Add($folderPathBox)

$browseButton = New-Object System.Windows.Forms.Button
$browseButton.Text = "Browse"
$browseButton.Location = New-Object System.Drawing.Point(490, 10)
$browseButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    if ($dialog.ShowDialog() -eq "OK") {
        $folderPathBox.Text = $dialog.SelectedPath
        RefreshFileList
    }
})
$form.Controls.Add($browseButton)

# List box
$listBox = New-Object System.Windows.Forms.ListBox
$listBox.Size = New-Object System.Drawing.Size(560,150)
$listBox.Location = New-Object System.Drawing.Point(10,40)
$form.Controls.Add($listBox)

# Sort the keys based on the numeric prefix
$sortedKeys = $filters.Keys | Sort-Object { ($_ -split '\.')[0] -as [int] }

$comboBox = New-Object System.Windows.Forms.ComboBox
$comboBox.Location = New-Object System.Drawing.Point(10, 200)
$comboBox.Size = New-Object System.Drawing.Size(200, 20)
$comboBox.Items.AddRange($sortedKeys)
$comboBox.SelectedIndex = 0
$form.Controls.Add($comboBox)


# Load button
$loadButton = New-Object System.Windows.Forms.Button
$loadButton.Text = "Load in Excel"
$loadButton.Location = New-Object System.Drawing.Point(10, 240)
$loadButton.Add_Click({
    $selectedFile = $listBox.SelectedItem
    if ($selectedFile -and $comboBox.SelectedItem) {
        $fullPath = Join-Path $folderPathBox.Text $selectedFile
        $selectedFilter = $comboBox.SelectedItem
        ProcessCsvInExcel -filePath $fullPath -allowedHeaders $filters[$selectedFilter]
    }
})
$form.Controls.Add($loadButton)

function RefreshFileList {
    $listBox.Items.Clear()
    if (Test-Path $folderPathBox.Text) {
        Get-ChildItem -Path $folderPathBox.Text -Filter "*.csv" | Sort-Object LastWriteTime -Descending | ForEach-Object {
            $listBox.Items.Add($_.Name)
        }
    }
}
RefreshFileList

function ProcessCsvInExcel {
    param (
        [string]$filePath,
        [string[]]$allowedHeaders
    )
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $workbook = $excel.Workbooks.Open($filePath)
    $sheet = $workbook.Sheets.Item(1)

    $usedRange = $sheet.UsedRange
    $colCount = $usedRange.Columns.Count

    # Delete columns not in allowedHeaders
    for ($i = $colCount; $i -ge 1; $i--) {
        $header = $sheet.Cells.Item(1, $i).Text
        if (-not ($allowedHeaders -contains $header)) {
            $sheet.Columns.Item($i).Delete()
        }
    }

    # Format columns with long numeric values
    $usedRange = $sheet.UsedRange
    $rowCount = $usedRange.Rows.Count
    $colCount = $usedRange.Columns.Count

    for ($i = 1; $i -le $colCount; $i++) {
        $isLongNumeric = $false

        # Check first few rows for long numbers
        for ($j = 2; $j -le [math]::Min($rowCount, 10); $j++) {
            $cellText = $sheet.Cells.Item($j, $i).Text
            if ($cellText -match '^\d{9,}$') {
                $isLongNumeric = $true
                break
            }
        }
        $columnRange = $sheet.Range(
            $sheet.Cells.Item(2, $i),
            $sheet.Cells.Item($rowCount, $i)
        )
        $columnRange.NumberFormat = "0"
        if ($isLongNumeric) {
            for ($j = 2; $j -le $rowCount; $j++) {
                $cell = $sheet.Cells.Item($j, $i)
                if ($cell.Value2 -is [double] -or $cell.Value2 -is [int]) {
                    # Shift decimal
                    $newVal = [double]$cell.Value2 / 100

                    # Set value and format immediately after
                    $cell.Value2 = $newVal
                    $cell.NumberFormat = "0"
                }
            }
        }
    }

    $usedRange.Columns.AutoFit()

    # Print settings
    $sheet.PageSetup.Orientation = 2 # Landscape
    $sheet.PageSetup.LeftMargin = $excel.InchesToPoints(0.25)
    $sheet.PageSetup.RightMargin = $excel.InchesToPoints(0.25)
    $sheet.PageSetup.TopMargin = $excel.InchesToPoints(0.25)
    $sheet.PageSetup.BottomMargin = $excel.InchesToPoints(0.25)
    $sheet.PageSetup.Zoom = $false
    $sheet.PageSetup.FitToPagesWide = 1
    $sheet.PageSetup.FitToPagesTall = $false

    $sheet.PrintOut(
    [Type]::Missing,   # From
    [Type]::Missing,   # To
    1,                 # Copies
    $true,             # Preview
    [Type]::Missing,   # ActivePrinter
    $false,            # PrintToFile
    $false,            # Collate
    [Type]::Missing    # PrToFileName
)
}

[void]$form.ShowDialog()