<#
=====================================================================
  Safe Way to Recall Mails  -  Search, Track & Destroy mis-sent mail
  For Microsoft Exchange Server 2016 / 2019 (tested design: 2019 CU15)

  HOW TO RUN
    1. Open "Exchange Management Shell" as Administrator on the Exchange server
       (or any PC with EMS). Run:   .\MailAvenger.ps1
       If scripts are blocked:      powershell -ExecutionPolicy Bypass -File .\MailAvenger.ps1
    2. Account needs roles: "Mailbox Search" + "Mailbox Import Export"
       (button 1 can grant them, then restart the shell).

  SAFETY
    - DELETE stays locked until you SCAN (estimate) with the same query.
    - Subject is mandatory, so the query can never be "everything from sender".
    - Every deleted item is copied to an AUDIT mailbox first (restore possible).
    - You must type DELETE to confirm. Everything is written to a log file.
    - External recipients (e.g. Gmail) cannot be deleted by Exchange: the tool
      flags them so you can report them to Information Security.
=====================================================================
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic
[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------------------------------------------------------------- theme
function C([string]$hex) { [System.Drawing.ColorTranslator]::FromHtml($hex) }
$cNavy  = C '#0B132B'
$cPanel = C '#1C2541'
$cSteel = C '#3A506B'
$cRed   = C '#E63946'
$cGold  = C '#FFC857'
$cText  = C '#F1FAEE'
$cGreen = C '#4ADE80'
$cBlue  = C '#5BC0EB'
function P([int]$x, [int]$y) { New-Object System.Drawing.Point($x, $y) }
function S([int]$w, [int]$h) { New-Object System.Drawing.Size($w, $h) }

$logDir = if ($PSScriptRoot) { $PSScriptRoot } else { $env:TEMP }
$script:LogFile   = Join-Path $logDir ("MailAvenger_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))
$script:Estimated = $null      # query that was scanned (unlocks DELETE)

# ---------------------------------------------------------------- form
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Safe Way to Recall Mails - Exchange mis-sent mail removal'
$form.Size = S 1200 860
$form.MinimumSize = S 1200 860
$form.StartPosition = 'CenterScreen'
$form.BackColor = $cNavy
$form.ForeColor = $cText
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

# header with shield logo
$pnlHead = New-Object System.Windows.Forms.Panel
$pnlHead.Dock = 'Top'
$pnlHead.Height = 66
$pnlHead.BackColor = $cPanel
$pnlHead.Add_Paint({
    param($s, $e)
    $g = $e.Graphics
    $g.SmoothingMode = 'AntiAlias'
    $pts = [System.Drawing.Point[]]@(
        [System.Drawing.Point]::new(14, 8), [System.Drawing.Point]::new(56, 8),
        [System.Drawing.Point]::new(56, 36), [System.Drawing.Point]::new(35, 58),
        [System.Drawing.Point]::new(14, 36))
    $g.FillPolygon((New-Object System.Drawing.SolidBrush $cRed), $pts)
    $g.DrawPolygon((New-Object System.Drawing.Pen($cGold, 3)), $pts)
    $f = New-Object System.Drawing.Font('Impact', 20)
    $g.DrawString('M', $f, (New-Object System.Drawing.SolidBrush $cGold), 21, 11)
})
$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = 'Safe Way to Recall Mails'
$lblTitle.Font = New-Object System.Drawing.Font('Impact', 24)
$lblTitle.ForeColor = $cGold
$lblTitle.Location = P 70 4
$lblTitle.AutoSize = $true
$lblSub = New-Object System.Windows.Forms.Label
$lblSub.Text = 'Search  |  Track  |  Destroy  -  Exchange Server 2019 mis-sent mail removal'
$lblSub.ForeColor = $cText
$lblSub.Location = P 74 44
$lblSub.AutoSize = $true
$pnlHead.Controls.AddRange(@($lblTitle, $lblSub))
$form.Controls.Add($pnlHead)

# ---------------------------------------------------------------- inputs
function New-Label($text, $x, $y) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.Location = P $x $y; $l.AutoSize = $true; $l.ForeColor = $cGold
    $l
}
function New-Text($x, $y, $w, $text = '', $multi = $false, $h = 24) {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = P $x $y; $t.Size = S $w $h; $t.Text = $text
    $t.BackColor = $cPanel; $t.ForeColor = $cText; $t.BorderStyle = 'FixedSingle'
    if ($multi) { $t.Multiline = $true; $t.ScrollBars = 'Vertical' }
    $t
}

$grp = New-Object System.Windows.Forms.GroupBox
$grp.Text = ' MISSION BRIEF '
$grp.ForeColor = $cRed
$grp.Location = P 12 74
$grp.Size = S 1160 190
$form.Controls.Add($grp)

$grp.Controls.Add((New-Label 'Sender (from)' 14 26))
$txtSender = New-Text 14 44 330 'Example@YourDomain.com'
$grp.Controls.Add((New-Label 'Subject (required, exact words)' 14 74))
$txtSubject = New-Text 14 92 330 ''
$grp.Controls.Add((New-Label 'Sent from' 14 122))
$dtFrom = New-Object System.Windows.Forms.DateTimePicker
$dtFrom.Format = 'Custom'; $dtFrom.CustomFormat = 'yyyy-MM-dd'
$dtFrom.Location = P 14 140; $dtFrom.Size = S 150 24
$dtFrom.Value = [datetime]'2026-12-08'
$grp.Controls.Add((New-Label 'Sent to' 190 122))
$dtTo = New-Object System.Windows.Forms.DateTimePicker
$dtTo.Format = 'Custom'; $dtTo.CustomFormat = 'yyyy-MM-dd'
$dtTo.Location = P 190 140; $dtTo.Size = S 154 24
$dtTo.Value = [datetime]'2026-12-08'

$grp.Controls.Add((New-Label 'Distribution groups (comma separated)' 370 26))
$txtGroups = New-Text 370 44 360 'Example@YourDomain.com'
$grp.Controls.Add((New-Label 'Extra mailboxes / addresses (one per line)' 370 74))
$txtExtra = New-Text 370 92 360 "Example@YourDomain.com`r`nExample@YourDomain.com`r`nExample@YourDomain.com" $true 72

$grp.Controls.Add((New-Label 'AUDIT mailbox (backup target, NOT a recipient)' 760 26))
$txtAudit = New-Text 760 44 380 ''
$grp.Controls.Add((New-Label 'Backup folder base name' 760 74))
$txtFolder = New-Text 760 92 250 ('MisSent-{0:yyyyMMdd}' -f (Get-Date))
$grp.Controls.Add((New-Label 'Max items / mailbox' 1030 74))
$numMax = New-Object System.Windows.Forms.NumericUpDown
$numMax.Location = P 1030 92; $numMax.Size = S 110 24
$numMax.Minimum = 1; $numMax.Maximum = 50; $numMax.Value = 1
$numMax.BackColor = $cPanel; $numMax.ForeColor = $cText
$grp.Controls.Add((New-Label 'Query preview' 760 122))
$lblQuery = New-Object System.Windows.Forms.Label
$lblQuery.Location = P 760 140; $lblQuery.Size = S 385 44
$lblQuery.ForeColor = $cBlue
$lblQuery.Font = New-Object System.Drawing.Font('Consolas', 8.5)

$grp.Controls.AddRange(@($txtSender, $txtSubject, $dtFrom, $dtTo, $txtGroups, $txtExtra, $txtAudit, $txtFolder, $numMax, $lblQuery))

# ---------------------------------------------------------------- buttons
function New-Btn($text, $x, $color) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text; $b.Location = P $x 274; $b.Size = S 120 44
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderColor = $cGold
    $b.BackColor = $color; $b.ForeColor = $cText
    $b.Font = New-Object System.Drawing.Font('Segoe UI', 8.5, [System.Drawing.FontStyle]::Bold)
    $b
}
$btnPower   = New-Btn "1  CHECK`nPOWERS"       12   $cSteel
$btnTrack   = New-Btn "2  TRACK`nMESSAGE"      142  $cSteel
$btnTargets = New-Btn "3  LOAD`nTARGETS"       272  $cSteel
$btnScan    = New-Btn "4  SCAN`n(estimate)"    402  $cSteel
$btnLog     = New-Btn "5  LOG RUN`n(copy only)" 532 $cSteel
$btnDelete  = New-Btn "6  DELETE`n(with backup)" 662 $cRed
$btnVerify  = New-Btn "7  VERIFY"              792  $cSteel
$btnRestore = New-Btn "8  RESTORE"             922  $cSteel
$btnExport  = New-Btn "EXPORT`nREPORT"         1052 $cSteel
$btnDelete.Add_EnabledChanged({ $btnDelete.BackColor = if ($btnDelete.Enabled) { $cRed } else { $cSteel } })
$btnDelete.Enabled = $false
$form.Controls.AddRange(@($btnPower, $btnTrack, $btnTargets, $btnScan, $btnLog, $btnDelete, $btnVerify, $btnRestore, $btnExport))

# ---------------------------------------------------------------- tabs + grids
function New-Grid {
    $g = New-Object System.Windows.Forms.DataGridView
    $g.Dock = 'Fill'
    $g.ReadOnly = $true
    $g.AllowUserToAddRows = $false
    $g.RowHeadersVisible = $false
    $g.AutoSizeColumnsMode = 'Fill'
    $g.SelectionMode = 'FullRowSelect'
    $g.BackgroundColor = $cNavy
    $g.BorderStyle = 'None'
    $g.EnableHeadersVisualStyles = $false
    $g.ColumnHeadersDefaultCellStyle.BackColor = $cSteel
    $g.ColumnHeadersDefaultCellStyle.ForeColor = $cGold
    $g.DefaultCellStyle.BackColor = $cPanel
    $g.DefaultCellStyle.ForeColor = $cText
    $g.DefaultCellStyle.SelectionBackColor = $cSteel
    $g.DefaultCellStyle.SelectionForeColor = $cGold
    $g.GridColor = $cNavy
    $g
}

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Location = P 12 326
$tabs.Size = S 1160 258
$tabs.Anchor = 'Top,Left,Right'
$tabT = New-Object System.Windows.Forms.TabPage; $tabT.Text = 'TARGET MAILBOXES'; $tabT.BackColor = $cNavy
$tabK = New-Object System.Windows.Forms.TabPage; $tabK.Text = 'MESSAGE TRACKING'; $tabK.BackColor = $cNavy
$tabs.TabPages.AddRange(@($tabT, $tabK))
$form.Controls.Add($tabs)

$dt = New-Object System.Data.DataTable
[void]$dt.Columns.Add('Mailbox', [string])
[void]$dt.Columns.Add('Status', [string])
$colFound = New-Object System.Data.DataColumn('Found', [int]); $colFound.DefaultValue = 0
$dt.Columns.Add($colFound)
$gridT = New-Grid
$gridT.DataSource = $dt
$tabT.Controls.Add($gridT)

$dtTrack = New-Object System.Data.DataTable
foreach ($c in 'Time', 'Event', 'Server', 'Recipient', 'Scope', 'Subject') { [void]$dtTrack.Columns.Add($c, [string]) }
$gridK = New-Grid
$gridK.DataSource = $dtTrack
$tabK.Controls.Add($gridK)

$gridT.Add_CellFormatting({
    param($s, $e)
    if ($e.ColumnIndex -eq 1 -and $e.Value) {
        switch -wildcard ([string]$e.Value) {
            'DELETED*'  { $e.CellStyle.ForeColor = $cGreen }
            'CLEAN*'    { $e.CellStyle.ForeColor = $cGreen }
            'FOUND*'    { $e.CellStyle.ForeColor = $cGold }
            'EXTERNAL*' { $e.CellStyle.ForeColor = $cRed }
            'ERROR*'    { $e.CellStyle.ForeColor = $cRed }
        }
    }
})
$gridK.Add_CellFormatting({
    param($s, $e)
    if ($e.ColumnIndex -eq 4 -and [string]$e.Value -eq 'EXTERNAL') {
        $e.CellStyle.ForeColor = $cRed
        $e.CellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    }
})

# ---------------------------------------------------------------- log + progress
$progress = New-Object System.Windows.Forms.ProgressBar
$progress.Location = P 12 590
$progress.Size = S 1160 10
$progress.Anchor = 'Top,Left,Right'
$form.Controls.Add($progress)

$rtb = New-Object System.Windows.Forms.RichTextBox
$rtb.Location = P 12 606
$rtb.Size = S 1160 210
$rtb.Anchor = 'Top,Bottom,Left,Right'
$rtb.ReadOnly = $true
$rtb.BackColor = C '#050A18'
$rtb.ForeColor = $cText
$rtb.BorderStyle = 'None'
$rtb.Font = New-Object System.Drawing.Font('Consolas', 9)
$form.Controls.Add($rtb)

function Write-Log([string]$msg, [string]$level = 'INFO') {
    $line = '{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}' -f (Get-Date), $level, $msg
    try { Add-Content -Path $script:LogFile -Value $line -Encoding UTF8 } catch { }
    $col = switch ($level) { 'OK' { $cGreen } 'WARN' { $cGold } 'ERR' { $cRed } default { $cText } }
    $rtb.SelectionStart = $rtb.TextLength
    $rtb.SelectionColor = $col
    $rtb.AppendText($line + "`r`n")
    $rtb.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}
function Show-Msg([string]$text, [string]$icon = 'Information') {
    [void][System.Windows.Forms.MessageBox]::Show($form, $text, 'Mail Avenger', 'OK', $icon)
}

# ---------------------------------------------------------------- helpers
function Get-Query {
    $s = $txtSender.Text.Trim()
    $subj = $txtSubject.Text.Trim().Replace('"', '')
    if (-not $s -or -not $subj) { return $null }
    $d1 = $dtFrom.Value.ToString('yyyy-MM-dd')
    $d2 = $dtTo.Value.ToString('yyyy-MM-dd')
    $date = if ($d1 -eq $d2) { "sent:$d1" } else { "sent>=$d1 AND sent<=$d2" }
    return ('from:{0} AND {1} AND subject:"{2}"' -f $s, $date, $subj)
}
function Reset-Lock {
    $script:Estimated = $null
    $btnDelete.Enabled = $false
    $q = Get-Query
    $lblQuery.Text = if ($q) { $q } else { '(enter sender and subject)' }
}
foreach ($c in @($txtSender, $txtSubject, $txtGroups, $txtExtra, $txtAudit, $txtFolder)) { $c.Add_TextChanged({ Reset-Lock }) }
foreach ($c in @($dtFrom, $dtTo, $numMax)) { $c.Add_ValueChanged({ Reset-Lock }) }

function Confirm-Typed([string]$title, [string]$message, [string]$word) {
    $f = New-Object System.Windows.Forms.Form
    $f.Text = $title; $f.Size = S 600 380; $f.StartPosition = 'CenterParent'
    $f.BackColor = $cNavy; $f.ForeColor = $cText
    $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $message; $l.Location = P 16 14; $l.Size = S 556 200
    $l.Font = New-Object System.Drawing.Font('Consolas', 9)
    $l2 = New-Object System.Windows.Forms.Label
    $l2.Text = "Type  $word  to confirm:"; $l2.Location = P 16 226; $l2.AutoSize = $true; $l2.ForeColor = $cGold
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = P 16 248; $t.Size = S 250 24; $t.BackColor = $cPanel; $t.ForeColor = $cText
    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'EXECUTE'; $ok.Location = P 330 290; $ok.Size = S 120 34
    $ok.FlatStyle = 'Flat'; $ok.BackColor = $cRed; $ok.Enabled = $false
    $ok.DialogResult = 'OK'
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'ABORT'; $cancel.Location = P 460 290; $cancel.Size = S 110 34
    $cancel.FlatStyle = 'Flat'; $cancel.BackColor = $cSteel
    $cancel.DialogResult = 'Cancel'
    $t.Add_TextChanged({ $ok.Enabled = ($t.Text -ceq $word) }.GetNewClosure())
    $f.Controls.AddRange(@($l, $l2, $t, $ok, $cancel))
    $f.CancelButton = $cancel
    $r = $f.ShowDialog($form)
    $f.Dispose()
    return ($r -eq 'OK')
}

# ---------------------------------------------------------------- 1 CHECK POWERS
$btnPower.Add_Click({
    $form.Cursor = 'WaitCursor'
    try {
        if (-not (Get-Command Search-Mailbox -ErrorAction SilentlyContinue)) {
            Write-Log 'Exchange cmdlets not found in this shell.' 'WARN'
            $srv = [Microsoft.VisualBasic.Interaction]::InputBox('Exchange server FQDN to connect to (leave empty to cancel):', 'Connect to Exchange', '')
            if ($srv) {
                Write-Log "Connecting to $srv ..."
                $sess = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri "http://$srv/PowerShell/" -Authentication Kerberos -ErrorAction Stop
                Import-Module (Import-PSSession $sess -DisableNameChecking -AllowClobber) -Global -DisableNameChecking
                Write-Log 'Connected to Exchange.' 'OK'
            }
        }
        if (Get-Command Search-Mailbox -ErrorAction SilentlyContinue) {
            Write-Log 'Search-Mailbox is available: roles OK.' 'OK'
            Get-ExchangeServer | ForEach-Object { Write-Log ("Server {0}  version {1}" -f $_.Name, $_.AdminDisplayVersion) }
        }
        else {
            $me = "$env:USERDOMAIN\$env:USERNAME"
            $a = [System.Windows.Forms.MessageBox]::Show($form, "Search-Mailbox is not available for your account.`nGrant 'Mailbox Search' and 'Mailbox Import Export' to $me ?`n(You must restart the shell afterwards.)", 'Mail Avenger', 'YesNo', 'Question')
            if ($a -eq 'Yes') {
                New-ManagementRoleAssignment -Role 'Mailbox Search' -User $me -ErrorAction Stop | Out-Null
                New-ManagementRoleAssignment -Role 'Mailbox Import Export' -User $me -ErrorAction Stop | Out-Null
                Write-Log "Roles granted to $me. Close this tool, restart Exchange Management Shell, run it again." 'OK'
            }
        }
    }
    catch { Write-Log $_.Exception.Message 'ERR' }
    $form.Cursor = 'Default'
})

# ---------------------------------------------------------------- 2 TRACK
$btnTrack.Add_Click({
    $sender = $txtSender.Text.Trim()
    if (-not $sender) { Show-Msg 'Enter the sender first.' 'Warning'; return }
    $form.Cursor = 'WaitCursor'
    $dtTrack.Rows.Clear()
    try {
        $start = $dtFrom.Value.Date
        $end = $dtTo.Value.Date.AddDays(1)
        Write-Log "Tracking mail from $sender between $start and $end ..."
        $accepted = @(Get-AcceptedDomain | ForEach-Object { ([string]$_.DomainName).TrimStart('*', '.').ToLower() })
        $params = @{ Sender = $sender; Start = $start; End = $end; ResultSize = 'Unlimited'; ErrorAction = 'Stop' }
        if ($txtSubject.Text.Trim()) { $params['MessageSubject'] = $txtSubject.Text.Trim() }
        $events = Get-TransportService | Get-MessageTrackingLog @params |
            Where-Object { $_.EventId -in 'SEND', 'DELIVER', 'FAIL', 'DSN' }
        $external = New-Object System.Collections.Generic.HashSet[string]
        foreach ($ev in $events) {
            foreach ($r in $ev.Recipients) {
                $dom = ([string]$r).Split('@')[-1].ToLower()
                $scope = if ($accepted -contains $dom) { 'internal' } else { 'EXTERNAL' }
                if ($scope -eq 'EXTERNAL' -and $ev.EventId -eq 'SEND') { [void]$external.Add([string]$r) }
                [void]$dtTrack.Rows.Add($ev.Timestamp.ToString('yyyy-MM-dd HH:mm:ss'), [string]$ev.EventId, [string]$ev.ServerHostname, [string]$r, $scope, [string]$ev.MessageSubject)
            }
        }
        $tabs.SelectedTab = $tabK
        Write-Log ("{0} tracking rows found." -f $dtTrack.Rows.Count) 'OK'
        if ($external.Count -gt 0) {
            Write-Log ("EXTERNAL DELIVERY: " + ($external -join ', ') + "  - Exchange cannot delete these. Report to Information Security.") 'WARN'
        }
        elseif ($dtTrack.Rows.Count -gt 0) { Write-Log 'No external delivery found for this message.' 'OK' }
    }
    catch { Write-Log $_.Exception.Message 'ERR' }
    $form.Cursor = 'Default'
})

# ---------------------------------------------------------------- 3 LOAD TARGETS
function Expand-Group([string]$id, [System.Collections.Generic.HashSet[string]]$seen, $result) {
    if (-not $seen.Add($id.ToLower())) { return }
    foreach ($m in (Get-DistributionGroupMember $id -ResultSize Unlimited -ErrorAction Stop)) {
        if ([string]$m.RecipientTypeDetails -match 'Group') { Expand-Group ([string]$m.PrimarySmtpAddress) $seen $result }
        elseif ([string]$m.RecipientTypeDetails -match 'Mailbox') { [void]$result.Add([string]$m.PrimarySmtpAddress) }
        else { Write-Log ("Skipped {0} ({1}) - not a mailbox." -f $m.PrimarySmtpAddress, $m.RecipientTypeDetails) 'WARN' }
    }
}
$btnTargets.Add_Click({
    $form.Cursor = 'WaitCursor'
    $dt.Rows.Clear()
    Reset-Lock
    try {
        $list = New-Object System.Collections.Generic.HashSet[string] ([System.StringComparer]::OrdinalIgnoreCase)
        $seen = New-Object System.Collections.Generic.HashSet[string]
        foreach ($g in ($txtGroups.Text -split '[,;\r\n]+' | Where-Object { $_.Trim() })) {
            Write-Log "Expanding group $($g.Trim()) ..."
            Expand-Group $g.Trim() $seen $list
        }
        $external = @()
        foreach ($x in ($txtExtra.Text -split '[,;\r\n]+' | Where-Object { $_.Trim() })) {
            $mb = Get-Mailbox $x.Trim() -ErrorAction SilentlyContinue
            if ($mb) { [void]$list.Add([string]$mb.PrimarySmtpAddress) } else { $external += $x.Trim() }
        }
        $audit = $txtAudit.Text.Trim()
        if ($audit) {
            $am = Get-Mailbox $audit -ErrorAction SilentlyContinue
            if ($am) { [void]$list.Remove([string]$am.PrimarySmtpAddress) } else { Write-Log "Audit mailbox '$audit' not found." 'WARN' }
        }
        foreach ($mb in ($list | Sort-Object)) { [void]$dt.Rows.Add($mb, 'READY', 0) }
        foreach ($x in $external) { [void]$dt.Rows.Add($x, 'EXTERNAL - cannot be deleted by Exchange', 0) }
        $tabs.SelectedTab = $tabT
        Write-Log ("{0} internal mailboxes loaded, {1} external address(es) flagged." -f $list.Count, $external.Count) 'OK'
        foreach ($x in $external) { Write-Log "EXTERNAL: $x - report to Information Security." 'WARN' }
    }
    catch { Write-Log $_.Exception.Message 'ERR' }
    $form.Cursor = 'Default'
})

# ---------------------------------------------------------------- scan engine
function Invoke-Scan([string]$mode) {
    $q = Get-Query
    if (-not $q) { Show-Msg 'Sender and Subject are required.' 'Warning'; return $false }
    if ($dt.Rows.Count -eq 0) { Show-Msg 'Load targets first (button 3).' 'Warning'; return $false }
    $audit = $txtAudit.Text.Trim()
    $base = $txtFolder.Text.Trim()
    if ($mode -ne 'estimate') {
        if (-not $audit -or -not $base) { Show-Msg 'AUDIT mailbox and backup folder name are required.' 'Warning'; return $false }
        if (-not (Get-Mailbox $audit -ErrorAction SilentlyContinue)) { Show-Msg "Audit mailbox '$audit' was not found." 'Warning'; return $false }
        foreach ($r in $dt.Rows) { if ($r.Mailbox -ieq $audit) { Show-Msg 'The audit mailbox must NOT be one of the targets.' 'Warning'; return $false } }
    }
    $folder = switch ($mode) { 'log' { "$base-LOG" } 'delete' { "$base-BACKUP" } default { '' } }
    $form.Cursor = 'WaitCursor'
    $progress.Maximum = [Math]::Max(1, $dt.Rows.Count)
    $progress.Value = 0
    Write-Log ("MODE {0}  QUERY: {1}" -f $mode.ToUpper(), $q)
    $total = 0; $maxPer = 0; $errors = 0
    foreach ($row in $dt.Rows) {
        $mb = [string]$row.Mailbox
        if ([string]$row.Status -like 'EXTERNAL*') { $progress.Value = [Math]::Min($progress.Maximum, $progress.Value + 1); continue }
        if ($mode -eq 'delete' -and [int]$row.Found -le 0) { $progress.Value = [Math]::Min($progress.Maximum, $progress.Value + 1); continue }
        try {
            $r = switch ($mode) {
                'estimate' { Search-Mailbox -Identity $mb -SearchQuery $q -EstimateResultOnly -WarningAction SilentlyContinue -ErrorAction Stop }
                'log'      { Search-Mailbox -Identity $mb -SearchQuery $q -TargetMailbox $audit -TargetFolder $folder -LogOnly -LogLevel Full -WarningAction SilentlyContinue -ErrorAction Stop }
                'delete'   { Search-Mailbox -Identity $mb -SearchQuery $q -TargetMailbox $audit -TargetFolder $folder -DeleteContent -Force -WarningAction SilentlyContinue -ErrorAction Stop }
            }
            $n = [int]$r.ResultItemsCount
            $row.Found = $n
            $total += $n
            if ($n -gt $maxPer) { $maxPer = $n }
            $row.Status = switch ($mode) {
                'estimate' { if ($n -gt 0) { 'FOUND' } else { 'CLEAN' } }
                'log'      { if ($n -gt 0) { 'FOUND - logged' } else { 'CLEAN' } }
                'delete'   { if ($n -gt 0) { 'DELETED' } else { 'CLEAN' } }
            }
            Write-Log ("{0}: {1} item(s)" -f $mb, $n)
        }
        catch {
            $errors++
            $row.Status = 'ERROR: ' + $_.Exception.Message.Substring(0, [Math]::Min(80, $_.Exception.Message.Length))
            Write-Log ("{0}: {1}" -f $mb, $_.Exception.Message) 'ERR'
        }
        $progress.Value = [Math]::Min($progress.Maximum, $progress.Value + 1)
        [System.Windows.Forms.Application]::DoEvents()
    }
    $form.Cursor = 'Default'
    $script:LastTotal = $total
    $script:LastMax = $maxPer
    Write-Log ("DONE: {0} item(s) total, max {1} per mailbox, {2} error(s)." -f $total, $maxPer, $errors) $(if ($errors) { 'WARN' } else { 'OK' })
    return ($errors -eq 0)
}

# ---------------------------------------------------------------- 4 SCAN
$btnScan.Add_Click({
    Reset-Lock
    if (Invoke-Scan 'estimate') {
        if ($script:LastTotal -eq 0) { Write-Log 'Nothing matches. Check subject / dates.' 'WARN'; return }
        if ($script:LastMax -gt [int]$numMax.Value) {
            Write-Log ("A mailbox has {0} matches (limit {1})." -f $script:LastMax, $numMax.Value) 'WARN'
            $ans = [System.Windows.Forms.MessageBox]::Show($form, ("One mailbox has {0} matching items but the limit is {1}.`n`nThis is normal for the sender (Sent Items + another copy). Use button 5 (LOG RUN) to inspect the items in the audit mailbox first if unsure.`n`nRaise the limit to {0} and unlock DELETE?" -f $script:LastMax, $numMax.Value), 'Mail Avenger', 'YesNo', 'Question')
            if ($ans -ne 'Yes' -or $script:LastMax -gt $numMax.Maximum) { Write-Log 'DELETE stays locked. Refine the subject / dates or raise the limit.' 'WARN'; return }
            $numMax.Value = $script:LastMax
        }
        $script:Estimated = Get-Query
        $btnDelete.Enabled = $true
        Write-Log 'Scan accepted. DELETE is now unlocked.' 'OK'
    }
})

# ---------------------------------------------------------------- 5 LOG RUN
$btnLog.Add_Click({ [void](Invoke-Scan 'log') })

# ---------------------------------------------------------------- 6 DELETE
$btnDelete.Add_Click({
    $q = Get-Query
    if (-not $q -or $q -ne $script:Estimated) { Show-Msg 'Query changed since the scan. Scan again (button 4).' 'Warning'; Reset-Lock; return }
    $hit = @($dt.Rows | Where-Object { [int]$_.Found -gt 0 }).Count
    $msg = "PERMANENT DELETE`r`n`r`nMailboxes with a match : $hit`r`nItems to delete        : $($script:LastTotal)`r`nBackup to audit mbx    : $($txtAudit.Text.Trim())`r`nBackup folder          : $($txtFolder.Text.Trim())-BACKUP`r`n`r`nQuery:`r`n$q"
    if (-not (Confirm-Typed 'Confirm deletion' $msg 'DELETE')) { Write-Log 'Deletion aborted by operator.' 'WARN'; return }
    $btnDelete.Enabled = $false
    if (Invoke-Scan 'delete') {
        Write-Log 'Deletion finished. Running verification ...' 'OK'
        [void](Invoke-Scan 'estimate')
        if ($script:LastTotal -eq 0) { Write-Log 'MISSION COMPLETE - 0 copies remain in internal mailboxes.' 'OK' }
        else { Write-Log ("{0} item(s) still found - check holds / Recoverable Items." -f $script:LastTotal) 'WARN' }
    }
    $script:Estimated = $null
})

# ---------------------------------------------------------------- 7 VERIFY
$btnVerify.Add_Click({
    if (Invoke-Scan 'estimate') {
        if ($script:LastTotal -eq 0) { Write-Log 'VERIFIED - no copies remain.' 'OK' } else { Write-Log ("{0} copy(ies) still present." -f $script:LastTotal) 'WARN' }
    }
})

# ---------------------------------------------------------------- 8 RESTORE
$btnRestore.Add_Click({
    $q = Get-Query
    $audit = $txtAudit.Text.Trim()
    if (-not $q -or -not $audit) { Show-Msg 'Query and audit mailbox are required.' 'Warning'; return }
    $user = [Microsoft.VisualBasic.Interaction]::InputBox("Restore backed-up copies of this message to which mailbox?`n(All matching copies in the audit mailbox are restored; duplicates are possible.)", 'Restore', '')
    if (-not $user) { return }
    $a = [System.Windows.Forms.MessageBox]::Show($form, "Restore matching items from '$audit' to '$user' ?", 'Mail Avenger', 'YesNo', 'Question')
    if ($a -ne 'Yes') { return }
    $form.Cursor = 'WaitCursor'
    try {
        $r = Search-Mailbox -Identity $audit -SearchQuery $q -TargetMailbox $user -TargetFolder ('RESTORED-{0:yyyyMMdd-HHmm}' -f (Get-Date)) -WarningAction SilentlyContinue -ErrorAction Stop
        Write-Log ("Restored {0} item(s) to {1}." -f $r.ResultItemsCount, $user) 'OK'
    }
    catch { Write-Log $_.Exception.Message 'ERR' }
    $form.Cursor = 'Default'
})

# ---------------------------------------------------------------- EXPORT
$btnExport.Add_Click({
    $path = Join-Path $logDir ("MailAvenger_report_{0:yyyyMMdd_HHmmss}.csv" -f (Get-Date))
    try {
        $dt | Select-Object Mailbox, Status, Found | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
        if ($dtTrack.Rows.Count -gt 0) {
            $tp = $path -replace '\.csv$', '_tracking.csv'
            $dtTrack | Select-Object Time, Event, Server, Recipient, Scope, Subject | Export-Csv -Path $tp -NoTypeInformation -Encoding UTF8
            Write-Log "Tracking report saved: $tp" 'OK'
        }
        Write-Log "Report saved: $path" 'OK'
    }
    catch { Write-Log $_.Exception.Message 'ERR' }
})

# ---------------------------------------------------------------- go
Reset-Lock
Write-Log "Mail Avenger ready. Log file: $script:LogFile"
Write-Log 'Order: 1 powers > 2 track > 3 targets > 4 scan > (5 log run) > 6 delete > 7 verify.'
[void]$form.ShowDialog()
