Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# --- Startup SoundBox Desktop Shortcut Check (Desktop ONLY) ---
$desktop = [Environment]::GetFolderPath("Desktop")
$soundBoxShortcutUser = Join-Path $desktop "SoundBox.lnk"

if (-not (Test-Path $soundBoxShortcutUser)) {
    [System.Windows.Forms.MessageBox]::Show(
        "SoundBox shortcut not found on your Desktop.`n`nPlease create a SoundBox shortcut on your Desktop (not the Public Desktop) and run this tool again.",
        "Meeting Times for OnlyT and SoundBox",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    ) | Out-Null
    return
}

# --- Pre-launch confirmation ---
$onlyTProc    = Get-Process -Name "OnlyT" -ErrorAction SilentlyContinue
$soundBoxProc = Get-Process -Name "SoundBox2014" -ErrorAction SilentlyContinue

if ($onlyTProc -or $soundBoxProc) {
    $result = [System.Windows.Forms.MessageBox]::Show(
        "OnlyT and SoundBox must be closed before proceeding. `nTo automatically close both applications, click OK.",
        "Meeting Times for OnlyT and SoundBox",
        [System.Windows.Forms.MessageBoxButtons]::OKCancel,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    )
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        if ($onlyTProc) {
            $onlyTProc.CloseMainWindow() | Out-Null
            Start-Sleep 1
            if (-not $onlyTProc.HasExited) { $onlyTProc.Kill() }
        }
        if ($soundBoxProc) {
            $soundBoxProc.CloseMainWindow() | Out-Null
            Start-Sleep 1
            if (-not $soundBoxProc.HasExited) { $soundBoxProc.Kill() }
        }
    } else { return }
} else {
    $result = [System.Windows.Forms.MessageBox]::Show(
        "Please ensure OnlyT and SoundBox are closed, then click OK.",
        "Meeting Times for OnlyT and SoundBox",
        [System.Windows.Forms.MessageBoxButtons]::OKCancel,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )
    if ($result -ne [System.Windows.Forms.DialogResult]::OK) { return }
}

# --- Paths (Roaming only) ---
$desktop         = [Environment]::GetFolderPath("Desktop")
$desktopShortcut = Join-Path $desktop "SoundBox.lnk"
$taskbarShortcut = Join-Path $env:AppData "Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar\SoundBox.lnk"
$onlyTPath       = Join-Path $env:AppData "OnlyT\1\options.json"

function Get-ShortcutValues($path) {
    if (Test-Path $path) {
        try {
            $wsh = New-Object -ComObject WScript.Shell
            $sc  = $wsh.CreateShortcut($path)
            $args = $sc.Arguments
            $midweek = if ($args -match "/midweekStart=(\S+)") { $matches[1] } else { "" }
            $weekend = if ($args -match "/weekendStart=(\S+)") { $matches[1] } else { "" }
            return @{ Shortcut = $sc; Midweek = $midweek; Weekend = $weekend }
        } catch { return $null }
    }
    return $null
}

$desktopVals    = Get-ShortcutValues $desktopShortcut
$midweekCurrent = if ($desktopVals -and $desktopVals.Midweek) { $desktopVals.Midweek } else { "" }
$weekendCurrent = if ($desktopVals -and $desktopVals.Weekend) { $desktopVals.Weekend } else { "" }

# Strict HH:mm regex
$timeRegex = '^(?:[01]\d|2[0-3]):[0-5]\d$'

# --- Main form ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "Meeting Times for OnlyT and SoundBox"
$form.AutoSize = $false

# Fonts
$labelFont = New-Object System.Drawing.Font("Segoe UI",9)
$noteFont  = New-Object System.Drawing.Font("Segoe UI",10,[System.Drawing.FontStyle]::Bold)
$inputFont = New-Object System.Drawing.Font("Segoe UI",10)
$sectionLabelFont = New-Object System.Drawing.Font("Segoe UI",10)

# Prepare label texts and day items
$labelTexts = @(
    "Midweek Meeting Start Time (HH:mm):",
    "Weekend Meeting Start Time (HH:mm):",
    "Midweek Meeting Day:",
    "Weekend Meeting Day:"
)
$dayItems = @("","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday")

# Measure widest label
$maxLabelWidth = 0
foreach ($t in $labelTexts) {
    $size = [System.Windows.Forms.TextRenderer]::MeasureText($t, $labelFont)
    if ($size.Width -gt $maxLabelWidth) { $maxLabelWidth = $size.Width }
}

# Measure widest day item
$maxDayTextWidth = 0
foreach ($d in $dayItems) {
    $s = [System.Windows.Forms.TextRenderer]::MeasureText($d, $inputFont)
    if ($s.Width -gt $maxDayTextWidth) { $maxDayTextWidth = $s.Width }
}
$dayComboPadding = 44
$measuredDayComboWidth = [int]($maxDayTextWidth + $dayComboPadding)

# Control sizes
$tbWidth = 36
$tbHeight = 22
$colonWidth = 10
$gapBetweenBoxes = 6

# Layout
$labelX = 10
$controlsGap = 12
$labelToControlExtra = 18
$controlsX = $labelX + $maxLabelWidth + $controlsGap + $labelToControlExtra

$hourBoxX = $controlsX
$colonX = $hourBoxX + $tbWidth + $gapBetweenBoxes
$minBoxX = $colonX + $colonWidth + $gapBetweenBoxes

$rightMargin = $labelX

# Day combo width
$maxComboAllowed = ($minBoxX + $tbWidth) - $controlsX
if ($maxComboAllowed -lt 90) { $maxComboAllowed = 90 }
$dayComboWidth = [int]([Math]::Min($measuredDayComboWidth, $maxComboAllowed))

# Form size
$neededWidth = $controlsX + $dayComboWidth + $rightMargin
$form.ClientSize = New-Object System.Drawing.Size([int]$neededWidth, 250)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.MinimizeBox = $false
# Digit-only handler
$digitOnlyHandler = {
    if (-not [char]::IsDigit($_.KeyChar) -and $_.KeyChar -ne [char]8) { $_.Handled = $true }
}

# Select-all on focus
$selectAllOnEnter = { param($sender,$e) try { $sender.SelectAll() } catch {} }

# Prevent mouse caret placement
$preventMouseDown = {
    param($sender,$e)
    if (-not $sender.Focused) { $e.Handled = $true; $sender.Focus() }
}

# Note label
$noteLabel = New-Object System.Windows.Forms.Label
$noteLabel.Text = "Enter Times in 24-Hour Format"
$noteLabel.Font = $noteFont
$noteLabel.Location = New-Object System.Drawing.Point($labelX,10)
$noteLabel.AutoSize = $true
$form.Controls.Add($noteLabel)

# Spacer
$spacer = New-Object System.Windows.Forms.Label
$spacer.Location = New-Object System.Drawing.Point($labelX,34)
$spacer.Size = New-Object System.Drawing.Size(10,8)
$form.Controls.Add($spacer)

# Pre-split existing times
$midweekParts = if ($midweekCurrent -and $midweekCurrent.Contains(":")) { $midweekCurrent.Split(":") } else { @() }
$weekendParts = if ($weekendCurrent -and $weekendCurrent.Contains(":")) { $weekendCurrent.Split(":") } else { @() }

# --- Midweek Day ---
$dayLabelMid = New-Object System.Windows.Forms.Label
$dayLabelMid.Text = "Midweek Meeting Day:"
$dayLabelMid.Font = $sectionLabelFont
$dayLabelMid.Location = New-Object System.Drawing.Point($labelX,44)
$dayLabelMid.AutoSize = $true
$form.Controls.Add($dayLabelMid)

$comboMidweekDay = New-Object System.Windows.Forms.ComboBox
$comboMidweekDay.DropDownStyle = 'DropDownList'
$comboMidweekDay.Location = New-Object System.Drawing.Point($controlsX,42)
$comboMidweekDay.Size = New-Object System.Drawing.Size($dayComboWidth,22)
$comboMidweekDay.Font = $inputFont
$comboMidweekDay.Items.AddRange(@("","Monday","Tuesday","Wednesday","Thursday","Friday")) | Out-Null
$comboMidweekDay.SelectedIndex = 0
$comboMidweekDay.TabIndex = 1
$form.Controls.Add($comboMidweekDay)

# --- Midweek Time ---
$label1 = New-Object System.Windows.Forms.Label
$label1.Text = "Midweek Meeting Start Time (HH:mm):"
$label1.Font = $sectionLabelFont
$label1.Location = New-Object System.Drawing.Point($labelX,80)
$label1.AutoSize = $true
$form.Controls.Add($label1)

$textBoxMidweekHour = New-Object System.Windows.Forms.TextBox
$textBoxMidweekHour.Location = New-Object System.Drawing.Point($hourBoxX,78)
$textBoxMidweekHour.Size = New-Object System.Drawing.Size($tbWidth,$tbHeight)
$textBoxMidweekHour.MaxLength = 2
$textBoxMidweekHour.Font = $inputFont
$textBoxMidweekHour.Text = if ($midweekParts.Count -ge 1) { $midweekParts[0] } else { "" }
$textBoxMidweekHour.Add_KeyPress($digitOnlyHandler)
$textBoxMidweekHour.Add_Enter($selectAllOnEnter)
$textBoxMidweekHour.Add_MouseDown($preventMouseDown)
$textBoxMidweekHour.TabIndex = 2
$form.Controls.Add($textBoxMidweekHour)

$colonLabel1 = New-Object System.Windows.Forms.Label
$colonLabel1.Text = ":"
$colonLabel1.Location = New-Object System.Drawing.Point($colonX,78)
$colonLabel1.Size = New-Object System.Drawing.Size($colonWidth,$tbHeight)
$colonLabel1.TextAlign = 'MiddleCenter'
$form.Controls.Add($colonLabel1)

$textBoxMidweekMin = New-Object System.Windows.Forms.TextBox
$textBoxMidweekMin.Location = New-Object System.Drawing.Point($minBoxX,78)
$textBoxMidweekMin.Size = New-Object System.Drawing.Size($tbWidth,$tbHeight)
$textBoxMidweekMin.MaxLength = 2
$textBoxMidweekMin.Font = $inputFont
$textBoxMidweekMin.Text = if ($midweekParts.Count -ge 2) { $midweekParts[1] } else { "" }
$textBoxMidweekMin.Add_KeyPress($digitOnlyHandler)
$textBoxMidweekMin.Add_Enter($selectAllOnEnter)
$textBoxMidweekMin.Add_MouseDown($preventMouseDown)
$textBoxMidweekMin.TabIndex = 3
$form.Controls.Add($textBoxMidweekMin)

# --- Weekend Day ---
$dayLabelWeekend = New-Object System.Windows.Forms.Label
$dayLabelWeekend.Text = "Weekend Meeting Day:"
$dayLabelWeekend.Font = $sectionLabelFont
$dayLabelWeekend.Location = New-Object System.Drawing.Point($labelX,140)
$dayLabelWeekend.AutoSize = $true
$form.Controls.Add($dayLabelWeekend)

$comboWeekendDay = New-Object System.Windows.Forms.ComboBox
$comboWeekendDay.DropDownStyle = 'DropDownList'
$comboWeekendDay.Location = New-Object System.Drawing.Point($controlsX,138)
$comboWeekendDay.Size = New-Object System.Drawing.Size($dayComboWidth,22)
$comboWeekendDay.Font = $inputFont
$comboWeekendDay.Items.AddRange(@("","Friday","Saturday","Sunday")) | Out-Null
$comboWeekendDay.SelectedIndex = 0
$comboWeekendDay.TabIndex = 4
$form.Controls.Add($comboWeekendDay)

# --- Weekend Time ---
$label2 = New-Object System.Windows.Forms.Label
$label2.Text = "Weekend Meeting Start Time (HH:mm):"
$label2.Font = $sectionLabelFont
$label2.Location = New-Object System.Drawing.Point($labelX,176)
$label2.AutoSize = $true
$form.Controls.Add($label2)

$textBoxWeekendHour = New-Object System.Windows.Forms.TextBox
$textBoxWeekendHour.Location = New-Object System.Drawing.Point($hourBoxX,174)
$textBoxWeekendHour.Size = New-Object System.Drawing.Size($tbWidth,$tbHeight)
$textBoxWeekendHour.MaxLength = 2
$textBoxWeekendHour.Font = $inputFont
$textBoxWeekendHour.Text = if ($weekendParts.Count -ge 1) { $weekendParts[0] } else { "" }
$textBoxWeekendHour.Add_KeyPress($digitOnlyHandler)
$textBoxWeekendHour.Add_Enter($selectAllOnEnter)
$textBoxWeekendHour.Add_MouseDown($preventMouseDown)
$textBoxWeekendHour.TabIndex = 5
$form.Controls.Add($textBoxWeekendHour)

$colonLabel2 = New-Object System.Windows.Forms.Label
$colonLabel2.Text = ":"
$colonLabel2.Location = New-Object System.Drawing.Point($colonX,174)
$colonLabel2.Size = New-Object System.Drawing.Size($colonWidth,$tbHeight)
$colonLabel2.TextAlign = 'MiddleCenter'
$form.Controls.Add($colonLabel2)

$textBoxWeekendMin = New-Object System.Windows.Forms.TextBox
$textBoxWeekendMin.Location = New-Object System.Drawing.Point($minBoxX,174)
$textBoxWeekendMin.Size = New-Object System.Drawing.Size($tbWidth,$tbHeight)
$textBoxWeekendMin.MaxLength = 2
$textBoxWeekendMin.Font = $inputFont
$textBoxWeekendMin.Text = if ($weekendParts.Count -ge 2) { $weekendParts[1] } else { "" }
$textBoxWeekendMin.Add_KeyPress($digitOnlyHandler)
$textBoxWeekendMin.Add_Enter($selectAllOnEnter)
$textBoxWeekendMin.Add_MouseDown($preventMouseDown)
$textBoxWeekendMin.TabIndex = 6
$form.Controls.Add($textBoxWeekendMin)
# Pre-populate day dropdowns from OnlyT options.json and times from SoundBox shortcut
try {
    if ($midweekCurrent -and $midweekCurrent.Contains(":")) {
        $parts = $midweekCurrent.Split(":")
        if ($parts.Count -ge 2) {
            $textBoxMidweekHour.Text = $parts[0]
            $textBoxMidweekMin.Text  = $parts[1]
        }
    }
    if ($weekendCurrent -and $weekendCurrent.Contains(":")) {
        $parts = $weekendCurrent.Split(":")
        if ($parts.Count -ge 2) {
            $textBoxWeekendHour.Text = $parts[0]
            $textBoxWeekendMin.Text  = $parts[1]
        }
    }

    if (Test-Path $onlyTPath) {
        try {
            $opts = Get-Content $onlyTPath -Raw | ConvertFrom-Json
            $times = $opts.MeetingStartTimes.Times
            if ($times) {
                function NumToDayName($n) {
                    if ($null -eq $n) { return $null }
                    switch ($n) {
                        0 { return "Sunday" }
                        1 { return "Monday" }
                        2 { return "Tuesday" }
                        3 { return "Wednesday" }
                        4 { return "Thursday" }
                        5 { return "Friday" }
                        6 { return "Saturday" }
                        default { return $null }
                    }
                }

                if ($times.Count -ge 1) {
                    $d0 = NumToDayName $times[0].DayOfWeek
                    if ($d0) { $comboMidweekDay.SelectedItem = $d0 } else { $comboMidweekDay.SelectedIndex = 0 }
                } else { $comboMidweekDay.SelectedIndex = 0 }

                if ($times.Count -ge 2) {
                    $d1 = NumToDayName $times[1].DayOfWeek
                    if ($d1) { $comboWeekendDay.SelectedItem = $d1 } else { $comboWeekendDay.SelectedIndex = 0 }
                } else { $comboWeekendDay.SelectedIndex = 0 }
            } else {
                $comboMidweekDay.SelectedIndex = 0
                $comboWeekendDay.SelectedIndex = 0
            }
        } catch {
            $comboMidweekDay.SelectedIndex = 0
            $comboWeekendDay.SelectedIndex = 0
        }
    } else {
        $comboMidweekDay.SelectedIndex = 0
        $comboWeekendDay.SelectedIndex = 0
    }
} catch {
    $comboMidweekDay.SelectedIndex = 0
    $comboWeekendDay.SelectedIndex = 0
}

# --- Enforce requested vertical gap ---
$topGap = $comboMidweekDay.Location.Y - $noteLabel.Location.Y
$label2Bottom = $label2.Location.Y + $label2.Height
$desiredOkY = $label2Bottom + $topGap

$buttonHeight = 36
$bottomMargin = 12
$requiredHeight = $desiredOkY + $buttonHeight + $bottomMargin
if ($requiredHeight -gt $form.ClientSize.Height) {
    $form.ClientSize = New-Object System.Drawing.Size($form.ClientSize.Width, [int]$requiredHeight)
}

# Update button
$okButton = New-Object System.Windows.Forms.Button
$okButton.Text = "Update"
$okButton.Size = New-Object System.Drawing.Size(110,$buttonHeight)
$okButton.Font = New-Object System.Drawing.Font("Segoe UI",11,[System.Drawing.FontStyle]::Bold)
$okX = [int](($form.ClientSize.Width - $okButton.Width) / 2)
$okY = [int]$desiredOkY
$okButton.TabIndex = 7
$okButton.Location = New-Object System.Drawing.Point($okX, $okY)
$form.Controls.Add($okButton)

# --- Update logic ---
$okButton.Add_Click({
    # STRICT FORMAT VALIDATION
    if ($textBoxMidweekHour.Text.Length -ne 2 -or
        $textBoxMidweekMin.Text.Length  -ne 2 -or
        $textBoxWeekendHour.Text.Length -ne 2 -or
        $textBoxWeekendMin.Text.Length  -ne 2) {
        [System.Windows.Forms.MessageBox]::Show(
            "Please enter valid times in HH:mm format.`nFor example: 19:00 and 09:30",
            "Meeting Times for OnlyT and SoundBox",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
        return
    }

    $midweekHHMM = "$($textBoxMidweekHour.Text):$($textBoxMidweekMin.Text)"
    $weekendHHMM = "$($textBoxWeekendHour.Text):$($textBoxWeekendMin.Text)"

    if ($midweekHHMM -notmatch $timeRegex -or $weekendHHMM -notmatch $timeRegex) {
        [System.Windows.Forms.MessageBox]::Show(
            "Please enter valid times in HH:mm format.`nFor example: 19:00 and 09:30",
            "Meeting Times for OnlyT and SoundBox",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
        return
    }

    # Build 12-hour format strings without leading zero
    try {
        $midweek12 = [DateTime]::ParseExact($midweekHHMM,"HH:mm",$null).ToString("h:mm tt")
        $weekend12 = [DateTime]::ParseExact($weekendHHMM,"HH:mm",$null).ToString("h:mm tt")
    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Failed to parse times. Please re-enter.",
            "Meeting Times for OnlyT and SoundBox",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
        return
    }

    # Prepare day display values for confirmation
    $midweekDayDisplay = if ($comboMidweekDay.SelectedItem -and $comboMidweekDay.SelectedItem -ne "") {
        $comboMidweekDay.SelectedItem
    } else {
        "<day not set>"
    }

    $weekendDayDisplay = if ($comboWeekendDay.SelectedItem -and $comboWeekendDay.SelectedItem -ne "") {
        $comboWeekendDay.SelectedItem
    } else {
        "<day not set>"
    }

    # Confidence popup
    $msg = "Please confirm the entered days and times:`n`nMidweek Meeting: $midweekDayDisplay $midweek12`nWeekend Meeting: $weekendDayDisplay $weekend12`n`nAre these correct?"
    $result = [System.Windows.Forms.MessageBox]::Show(
        $msg,
        "Confirm Meeting Days and Times",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    if ($result -eq [System.Windows.Forms.DialogResult]::No) { return }

    # --- Update SoundBox shortcuts (desktop AND taskbar) ---

    # Update desktop shortcut if present
    if ($desktopVals) {
        try {
            $desktopVals.Shortcut.Arguments = "/midweekStart=$midweekHHMM /weekendStart=$weekendHHMM"
            $desktopVals.Shortcut.Save()
        } catch {
            [System.Windows.Forms.MessageBox]::Show(
                "Failed to update desktop SoundBox shortcut arguments. Error: $($_.Exception.Message)",
                "Meeting Times for OnlyT and SoundBox",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }
    }

    # Update taskbar shortcut if present
    $taskbarVals = Get-ShortcutValues $taskbarShortcut
    if ($taskbarVals) {
        try {
            $taskbarVals.Shortcut.Arguments = "/midweekStart=$midweekHHMM /weekendStart=$weekendHHMM"
            $taskbarVals.Shortcut.Save()
        } catch {
            [System.Windows.Forms.MessageBox]::Show(
                "Failed to update taskbar SoundBox shortcut arguments. Error: $($_.Exception.Message)",
                "Meeting Times for OnlyT and SoundBox",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }
    }
    # --- Update OnlyT options.json (SAFE: only update Times array) ---
    try {
        # Load existing JSON or create a new object if missing
        $json = if (Test-Path $onlyTPath) {
            try { Get-Content $onlyTPath -Raw | ConvertFrom-Json } catch { [pscustomobject]@{} }
        } else {
            [pscustomobject]@{}
        }

        # Ensure MeetingStartTimes exists
        if (-not $json.PSObject.Properties.Name -contains 'MeetingStartTimes') {
            $json | Add-Member -MemberType NoteProperty -Name MeetingStartTimes -Value ([pscustomobject]@{ Times = @() })
        }

        # Ensure Times array exists
        if (-not $json.MeetingStartTimes.PSObject.Properties.Name -contains 'Times') {
            $json.MeetingStartTimes | Add-Member -MemberType NoteProperty -Name Times -Value @()
        }

        # Convert day names to numeric values
        function Get-DayOfWeekNumeric($dayName) {
            switch ($dayName) {
                "Sunday"    { 0 }
                "Monday"    { 1 }
                "Tuesday"   { 2 }
                "Wednesday" { 3 }
                "Thursday"  { 4 }
                "Friday"    { 5 }
                "Saturday"  { 6 }
                default     { $null }
            }
        }

        $midweekDayNumeric = Get-DayOfWeekNumeric $comboMidweekDay.SelectedItem
        $weekendDayNumeric = Get-DayOfWeekNumeric $comboWeekendDay.SelectedItem

        # Convert HH:mm to HH:mm:ss
        $midweekTimeFull = [DateTime]::ParseExact($midweekHHMM, "HH:mm", $null).ToString("HH:mm:ss")
        $weekendTimeFull = [DateTime]::ParseExact($weekendHHMM, "HH:mm", $null).ToString("HH:mm:ss")

        # --- SAFE UPDATE: Only replace the Times array ---
        $json.MeetingStartTimes.Times = @(
            [pscustomobject]@{ DayOfWeek = $midweekDayNumeric; StartTime = $midweekTimeFull },
            [pscustomobject]@{ DayOfWeek = $weekendDayNumeric; StartTime = $weekendTimeFull }
        )

        # Save JSON back without touching anything else
        $json | ConvertTo-Json -Depth 12 | Set-Content -Path $onlyTPath -Encoding UTF8

    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Failed to update OnlyT options.json.`nPath: $onlyTPath`nError: $($_.Exception.Message)",
            "Meeting Times for OnlyT and SoundBox",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
        return
    }

    # --- Final confirmation window (OK/Close) ---
    $confirmForm = New-Object System.Windows.Forms.Form
    $confirmForm.Text = "Meeting Times for OnlyT and SoundBox"
    $confirmForm.StartPosition = "CenterScreen"
    $confirmForm.FormBorderStyle = "FixedDialog"
    $confirmForm.MaximizeBox = $false
    $confirmForm.MinimizeBox = $false
    $confirmForm.Size = New-Object System.Drawing.Size(560,205)

    $msgLabel = New-Object System.Windows.Forms.Label
    $msgLabel.Text = "Meeting times updated successfully.`n`nIf this is a one-time change, please remember to set the regular times prior to the next meeting.`n`nClick OK to automatically open OnlyT and SoundBox. Otherwise, click Close."
    $msgLabel.Location = New-Object System.Drawing.Point(12,12)
    $msgLabel.Size = New-Object System.Drawing.Size(530,95)
    $msgLabel.AutoSize = $false
    $msgLabel.Font = New-Object System.Drawing.Font("Segoe UI",9)
    $confirmForm.Controls.Add($msgLabel)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "OK"
    $okBtn.Size = New-Object System.Drawing.Size(85,30)
    $confirmForm.Controls.Add($okBtn)

    $closeBtn = New-Object System.Windows.Forms.Button
    $closeBtn.Text = "Close"
    $closeBtn.Size = New-Object System.Drawing.Size(85,30)
    $confirmForm.Controls.Add($closeBtn)

    $confirmForm.Add_Load({
        $okBtn.Location    = New-Object System.Drawing.Point([int](($confirmForm.ClientSize.Width / 2) - $okBtn.Width - 10), 125)
        $closeBtn.Location = New-Object System.Drawing.Point([int](($confirmForm.ClientSize.Width / 2) + 10), 125)
    })

    # --- FINAL: Launch OnlyT from Program Files, SoundBox from Desktop shortcut ---
    $okBtn.Add_Click({
        # OnlyT direct EXE
        $onlyTExePath = "C:\Program Files\OnlyT\OnlyT.exe"

        # SoundBox Desktop shortcut
        $soundBoxShortcutUser = Join-Path $desktop "SoundBox.lnk"

        # Launch OnlyT
        if (Test-Path $onlyTExePath) {
            try {
                Start-Process -FilePath $onlyTExePath
            } catch {
                [System.Windows.Forms.MessageBox]::Show(
                    "Unable to launch OnlyT from:`n$onlyTExePath`n`nError: $($_.Exception.Message)",
                    "Meeting Times for OnlyT and SoundBox",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                ) | Out-Null
            }
        } else {
            [System.Windows.Forms.MessageBox]::Show(
                "OnlyT executable not found at:`n$onlyTExePath",
                "Meeting Times for OnlyT and SoundBox",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }

        # Launch SoundBox from Desktop shortcut ONLY
        if (Test-Path $soundBoxShortcutUser) {
            try {
                Start-Process $soundBoxShortcutUser
            } catch {
                [System.Windows.Forms.MessageBox]::Show(
                    "Unable to launch SoundBox from your Desktop shortcut.`n`nError: $($_.Exception.Message)",
                    "Meeting Times for OnlyT and SoundBox",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                ) | Out-Null
            }
        } else {
            [System.Windows.Forms.MessageBox]::Show(
                "SoundBox shortcut not found on your Desktop.`n`nPlease create a SoundBox shortcut on your Desktop (not Public Desktop).",
                "Meeting Times for OnlyT and SoundBox",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }

        $confirmForm.Close()
        $form.Close()
    })

    $closeBtn.Add_Click({
        $confirmForm.Close()
        $form.Close()
    })

    $confirmForm.ShowDialog() | Out-Null
})

# Show the main form
$form.ShowDialog() | Out-Null