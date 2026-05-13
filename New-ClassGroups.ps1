<#
.SYNOPSIS
    Randomizes D2L CSV into groups with a re-roll option and Word Export.
#>

# --- 1. Initial Setup & Prompts ---
Write-Host "--- Class List Randomizer & Word Export ---" -ForegroundColor Cyan
$InputPath = Read-Host "Drag and drop your D2L CSV file here"
$CsvPath = $InputPath.Trim('"').Trim("'")

$TargetSizeInput = Read-Host "Enter desired group size"
[int]$TargetSize = [int]$TargetSizeInput

# Resolve Path and Import Data
$ResolvedPath = Resolve-Path -Path $CsvPath -ErrorAction SilentlyContinue
if (-not $ResolvedPath) {
    Write-Host "Error: File not found." -ForegroundColor Red; pause; return
}

# Import and filter out empty rows
$rawList = Import-Csv -Path $ResolvedPath.Path -Encoding UTF8 | Where-Object { $_."Last Name" -ne $null -and $_."Last Name" -ne "" }
$totalStudents = $rawList.Count

if ($totalStudents -eq 0) {
    Write-Host "No students found. Check CSV headers." -ForegroundColor Red; pause; return
}

# --- 2. The Randomization Loop ---
$satisfied = $false
$finalGroups = @()

while (-not $satisfied) {
    # Shuffle
    $shuffledStudents = $rawList | Get-Random -Count $totalStudents
    
    # Math
    $numGroups = [Math]::Floor($totalStudents / $TargetSize)
    if ($numGroups -eq 0) { $numGroups = 1 }
    $remainder = $totalStudents % $TargetSize

    Clear-Host
    Write-Host "--- PREVIEW: Current Shuffled Groups ---" -ForegroundColor Cyan
    
    $tempGroups = @()
    $currentIdx = 0
    $currentRemainder = $remainder

    for ($g = 1; $g -le $numGroups; $g++) {
        $groupName = "Group $($g)"
        $members = @()
        
        $currentGroupSize = $TargetSize
        if ($currentRemainder -gt 0) { $currentGroupSize++; $currentRemainder-- }

        Write-Host "$groupName" -ForegroundColor Yellow
        for ($i = 0; $i -lt $currentGroupSize; $i++) {
            if ($currentIdx -lt $totalStudents) {
                $s = $shuffledStudents[$currentIdx]
                $fullName = "$($s.'First Name') $($s.'Last Name')"
                $members += $fullName
                Write-Host "  - $fullName"
                $currentIdx++
            }
        }
        $tempGroups += [PSCustomObject]@{ Name = $groupName; Members = $members }
        Write-Host ""
    }

    $choice = Read-Host "Satisfied? [Y] Yes (Export to Word) | [R] Re-randomize | [Q] Quit"
    if ($choice -eq 'y') { 
        $satisfied = $true 
        $finalGroups = $tempGroups
    } elseif ($choice -eq 'q') {
        return
    }
}

# --- 3. Export to Microsoft Word ---
Write-Host "Opening Word and creating document..." -ForegroundColor Cyan

try {
    $Word = New-Object -ComObject Word.Application
    $Word.Visible = $true
    $Doc = $Word.Documents.Add()
    $Selection = $Word.Selection

    # Title
    $Selection.Font.Size = 18
    $Selection.Font.Bold = $true
    $Selection.TypeText("Class Groups - $(Get-Date -Format 'MMMM dd, yyyy')")
    $Selection.TypeParagraph()
    $Selection.Font.Size = 12
    $Selection.Font.Bold = $false
    $Selection.TypeParagraph()

    foreach ($group in $finalGroups) {
        # Group Header
        $Selection.Font.Bold = $true
        $Selection.Font.Underline = 1 # wdUnderlineSingle
        $Selection.TypeText($group.Name)
        $Selection.TypeParagraph()
        
        # Members
        $Selection.Font.Bold = $false
        $Selection.Font.Underline = 0 # wdUnderlineNone
        foreach ($member in $group.Members) {
            $Selection.TypeText("• $member")
            $Selection.TypeParagraph()
        }
        $Selection.TypeParagraph()
    }
    
    Write-Host "Export Complete!" -ForegroundColor Green
} catch {
    Write-Host "Error: Could not start Microsoft Word. Is it installed?" -ForegroundColor Red
}

pause