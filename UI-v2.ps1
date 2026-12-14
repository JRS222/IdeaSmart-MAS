################################################################################
#                                                                              #
#                     Parts Management System UI                               #
#                                                                              #
################################################################################

################################################################################
#                          Required .NET Assemblies                            #
################################################################################

# Load required assemblies for the Windows Forms GUI
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.Office.Interop.Excel

# Modern animated progress bar
Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -TypeDefinition @"
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

public class ModernProgressBar : Control
{
    private int _value = 0;
    private int _maximum = 100;
    private int _minimum = 0;
    private bool _marquee = false;
    private int _marqueeOffset = 0;
    private Timer _marqueeTimer;
    private float _glowPhase = 0f;
    private Timer _glowTimer;

    public Color BarColorStart = Color.FromArgb(52, 152, 219);   // blue
    public Color BarColorEnd   = Color.FromArgb(155, 89, 182);   // purple
    public Color TrackColor    = Color.FromArgb(226, 232, 240);
    public bool  ShowPercentage = true;

    public int Minimum { get { return _minimum; } set { _minimum = value; Invalidate(); } }
    public int Maximum { get { return _maximum; } set { _maximum = value; Invalidate(); } }
    public int Value {
        get { return _value; }
        set { _value = Math.Max(_minimum, Math.Min(_maximum, value)); Invalidate(); }
    }

    // Drop-in compatibility with System.Windows.Forms.ProgressBar
    public ProgressBarStyle Style {
        get { return _marquee ? ProgressBarStyle.Marquee : ProgressBarStyle.Blocks; }
        set {
            if (value == ProgressBarStyle.Marquee) { Marquee = true;  ShowPercentage = false; }
            else                                   { Marquee = false; ShowPercentage = true;  }
        }
    }

    public bool Marquee {
        get { return _marquee; }
        set {
            _marquee = value;
            if (_marquee) _marqueeTimer.Start();
            else { _marqueeTimer.Stop(); Invalidate(); }
        }
    }

    public ModernProgressBar()
    {
        SetStyle(ControlStyles.AllPaintingInWmPaint
               | ControlStyles.OptimizedDoubleBuffer
               | ControlStyles.UserPaint
               | ControlStyles.ResizeRedraw
               | ControlStyles.SupportsTransparentBackColor, true);
        Height = 26;
        BackColor = Color.Transparent;

        _marqueeTimer = new Timer { Interval = 25 };
        _marqueeTimer.Tick += (s, e) => {
            _marqueeOffset = (_marqueeOffset + 6) % (Width + 140);
            Invalidate();
        };

        _glowTimer = new Timer { Interval = 35 };
        _glowTimer.Tick += (s, e) => {
            _glowPhase += 0.09f;
            if (_glowPhase > (float)(Math.PI * 2)) _glowPhase -= (float)(Math.PI * 2);
            if (!_marquee) Invalidate();
        };
        _glowTimer.Start();
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;

        int radius = Height / 2;
        var trackRect = new Rectangle(0, 0, Width - 1, Height - 1);

        using (var path  = RoundedRect(trackRect, radius))
        using (var brush = new SolidBrush(TrackColor))
            g.FillPath(brush, path);

        if (!_marquee)
        {
            double pct = (_maximum > _minimum)
                ? (double)(_value - _minimum) / (_maximum - _minimum) : 0;
            int fillWidth = (int)((Width - 2) * pct);

            if (fillWidth > 0)
            {
                var fillRect   = new Rectangle(1, 1, fillWidth, Height - 2);
                int fillRadius = Math.Min(radius, fillWidth / 2);

                using (var path = RoundedRect(fillRect, fillRadius))
                using (var brush = new LinearGradientBrush(
                    new Rectangle(0, 0, Math.Max(1, fillWidth), Height),
                    BarColorStart, BarColorEnd, LinearGradientMode.Horizontal))
                    g.FillPath(brush, path);

                // Subtle top shine
                var shineRect = new Rectangle(1, 1, fillWidth, Math.Max(1, Height / 2 - 1));
                using (var path = RoundedRect(fillRect, fillRadius))
                using (var shine = new LinearGradientBrush(
                    shineRect,
                    Color.FromArgb(95, 255, 255, 255),
                    Color.FromArgb(0, 255, 255, 255),
                    LinearGradientMode.Vertical))
                {
                    var state = g.Save();
                    g.SetClip(path);
                    g.FillRectangle(shine, shineRect);
                    g.Restore(state);
                }

                // Pulsing leading-edge glow
                float alpha = 0.30f + 0.30f * (float)Math.Sin(_glowPhase);
                int glowWidth = Math.Min(32, fillWidth);
                int glowX     = fillWidth - glowWidth + 1;
                if (glowX >= 0)
                {
                    var glowRect = new Rectangle(glowX, 1, glowWidth, Height - 2);
                    using (var path = RoundedRect(glowRect, Math.Min(radius, glowWidth / 2)))
                    using (var glowBrush = new LinearGradientBrush(
                        glowRect,
                        Color.FromArgb((int)(alpha * 255), 255, 255, 255),
                        Color.FromArgb(0, 255, 255, 255),
                        LinearGradientMode.Horizontal))
                        g.FillPath(glowBrush, path);
                }
            }
        }
        else
        {
            // Marquee: sliding gradient block
            int blockWidth = Math.Max(90, Width / 3);
            int x = _marqueeOffset - blockWidth;
            var clipRect  = new Rectangle(x, 1, blockWidth, Height - 2);
            var intersect = Rectangle.Intersect(clipRect, new Rectangle(1, 1, Width - 2, Height - 2));
            if (intersect.Width > 0)
            {
                using (var path = RoundedRect(new Rectangle(1, 1, Width - 2, Height - 2), radius))
                using (var brush = new LinearGradientBrush(
                    clipRect, BarColorStart, BarColorEnd, LinearGradientMode.Horizontal))
                {
                    var state = g.Save();
                    g.SetClip(path);
                    g.FillRectangle(brush, clipRect);
                    g.Restore(state);
                }
            }
        }

        // Thin outline
        using (var path = RoundedRect(trackRect, radius))
        using (var pen  = new Pen(Color.FromArgb(28, 0, 0, 0), 1))
            g.DrawPath(pen, path);

        // Percentage overlay
        if (ShowPercentage && !_marquee)
        {
            double pct = (_maximum > _minimum)
                ? (double)(_value - _minimum) / (_maximum - _minimum) : 0;
            string text = ((int)Math.Round(pct * 100)) + "%";
            using (var fmt = new StringFormat {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center })
            using (var font = new Font("Segoe UI", 9, FontStyle.Bold))
            {
                using (var shadow = new SolidBrush(Color.FromArgb(110, 0, 0, 0)))
                    g.DrawString(text, font, shadow, new RectangleF(1, 1, Width, Height), fmt);
                using (var fg = new SolidBrush(Color.White))
                    g.DrawString(text, font, fg, new RectangleF(0, 0, Width, Height), fmt);
            }
        }
    }

    private GraphicsPath RoundedRect(Rectangle bounds, int radius)
    {
        var path = new GraphicsPath();
        if (radius <= 0) { path.AddRectangle(bounds); return path; }
        int d = radius * 2;
        path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
        path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
        path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
        path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
    }
}
"@ -ErrorAction Stop

################################################################################
#                    Backend Engine (PowerShell 5.1 classes)                   #
################################################################################
# Pure-logic classes used by the data layer below.  IMPORTANT: PS 5.1 class
# methods are real .NET methods — they cannot reach $script: scope and cannot
# call PowerShell functions, so everything here is self-contained.  Thin
# adapter functions further down bridge these classes to the script's state.
# This is the ONLY place where class types are defined: put new shared logic
# here, never in one-off closures.

Add-Type -AssemblyName System.IO.Compression.FileSystem

# ---- Stopwatch timer state machine ------------------------------------------
# One implementation for BOTH timer families (PM task timers and job timers),
# which previously duplicated the same start/pause/resume/finish/elapsed math.
# Persistence shapes are preserved exactly (PascalCase keys for PM sessions,
# camelCase keys on job objects) so existing session/Jobs files round-trip.
class PmTimer {
    [string]$State        = 'idle'      # idle | running | paused | finished
    [string]$StartedAt    = $null       # ISO-8601 ("o") strings, as before
    [string]$PausedAt     = $null
    [int]$PausedTotalSecs = 0
    [string]$EndedAt      = $null

    [void] Reset() {
        $this.State = 'idle'
        $this.StartedAt = $null
        $this.PausedAt  = $null
        $this.PausedTotalSecs = 0
        $this.EndedAt   = $null
    }

    [void] Start([datetime]$When) {
        $this.State = 'running'
        $this.StartedAt = $When.ToString('o')
        $this.PausedAt  = $null
        $this.PausedTotalSecs = 0
        $this.EndedAt   = $null
    }

    [void] Pause([datetime]$When) {
        if ($this.State -ne 'running') { return }
        $this.PausedAt = $When.ToString('o')
        $this.State = 'paused'
    }

    [void] Resume([datetime]$When) {
        if ($this.State -ne 'paused') { return }
        # NOTE: local names must not collide with property names (PS 5.1
        # class parser treats such variables as property references).
        $pausePoint = $When
        if (-not [string]::IsNullOrWhiteSpace($this.PausedAt)) {
            try { $pausePoint = [datetime]::Parse($this.PausedAt) } catch { }
        }
        $extra = [int](($When - $pausePoint).TotalSeconds)
        if ($extra -lt 0) { $extra = 0 }
        $this.PausedTotalSecs += $extra
        $this.PausedAt = $null
        $this.State = 'running'
    }

    [void] Finish([datetime]$When) {
        if ($this.State -notin @('running','paused')) { return }
        $pausedTotal = $this.PausedTotalSecs
        if ($this.State -eq 'paused') {
            $pausePoint = $When
            if (-not [string]::IsNullOrWhiteSpace($this.PausedAt)) {
                try { $pausePoint = [datetime]::Parse($this.PausedAt) } catch { }
            }
            $extra = [int](($When - $pausePoint).TotalSeconds)
            if ($extra -gt 0) { $pausedTotal += $extra }
        }
        $this.PausedTotalSecs = $pausedTotal
        $this.PausedAt = $null
        $this.EndedAt  = $When.ToString('o')
        $this.State    = 'finished'
    }

    [int] GetElapsedSeconds([datetime]$Now) {
        if ($this.State -notin @('running','paused','finished')) { return 0 }
        if ([string]::IsNullOrWhiteSpace($this.StartedAt)) { return 0 }
        $startPoint = $null
        try { $startPoint = [datetime]::Parse($this.StartedAt) } catch { return 0 }
        $endPoint = $Now
        switch ($this.State) {
            'paused' {
                if ([string]::IsNullOrWhiteSpace($this.PausedAt)) { $endPoint = $Now }
                else { try { $endPoint = [datetime]::Parse($this.PausedAt) } catch { $endPoint = $Now } }
                break
            }
            'finished' {
                if ([string]::IsNullOrWhiteSpace($this.EndedAt)) { return 0 }
                try { $endPoint = [datetime]::Parse($this.EndedAt) } catch { return 0 }
                break
            }
        }
        $secs = ($endPoint - $startPoint).TotalSeconds - $this.PausedTotalSecs
        if ($secs -lt 0) { $secs = 0 }
        return [int]$secs
    }

    # ---- persistence shapes (keys identical to the pre-refactor code) ----
    [hashtable] ToPmTaskEntry() {
        return @{
            TimerState           = $this.State
            TimerStartedAt       = $this.StartedAt
            TimerPausedAt        = $this.PausedAt
            TimerPausedTotalSecs = $this.PausedTotalSecs
            TimerEndedAt         = $this.EndedAt
        }
    }

    static [PmTimer] FromPmTaskEntry($Entry) {
        $t = [PmTimer]::new()
        if ($null -eq $Entry) { return $t }
        if ($Entry.ContainsKey('TimerState') -and $Entry['TimerState']) { $t.State = "$($Entry['TimerState'])" }
        if ($Entry.ContainsKey('TimerStartedAt')) { $t.StartedAt = $Entry['TimerStartedAt'] }
        if ($Entry.ContainsKey('TimerPausedAt'))  { $t.PausedAt  = $Entry['TimerPausedAt'] }
        if ($Entry.ContainsKey('TimerPausedTotalSecs')) {
            $n = 0; [void][int]::TryParse("$($Entry['TimerPausedTotalSecs'])", [ref]$n); $t.PausedTotalSecs = $n
        }
        if ($Entry.ContainsKey('TimerEndedAt'))   { $t.EndedAt   = $Entry['TimerEndedAt'] }
        return $t
    }

    static [PmTimer] FromJob($Job) {
        $t = [PmTimer]::new()
        if ($null -eq $Job) { return $t }
        if ($Job.PSObject.Properties['timerState'] -and -not [string]::IsNullOrWhiteSpace("$($Job.timerState)")) {
            $t.State = "$($Job.timerState)"
        }
        if ($Job.PSObject.Properties['timerStartedAt']) { $t.StartedAt = $Job.timerStartedAt }
        if ($Job.PSObject.Properties['timerPausedAt'])  { $t.PausedAt  = $Job.timerPausedAt }
        if ($Job.PSObject.Properties['timerPausedTotalSeconds']) {
            $n = 0; [void][int]::TryParse("$($Job.timerPausedTotalSeconds)", [ref]$n); $t.PausedTotalSecs = $n
        }
        if ($Job.PSObject.Properties['timerEndedAt'])   { $t.EndedAt   = $Job.timerEndedAt }
        return $t
    }

    [void] WriteToJob($Job) {
        Add-Member -InputObject $Job -NotePropertyName 'timerState'              -NotePropertyValue $this.State           -Force
        Add-Member -InputObject $Job -NotePropertyName 'timerStartedAt'          -NotePropertyValue $this.StartedAt       -Force
        Add-Member -InputObject $Job -NotePropertyName 'timerPausedAt'           -NotePropertyValue $this.PausedAt        -Force
        Add-Member -InputObject $Job -NotePropertyName 'timerPausedTotalSeconds' -NotePropertyValue $this.PausedTotalSecs -Force
        Add-Member -InputObject $Job -NotePropertyName 'timerEndedAt'            -NotePropertyValue $this.EndedAt         -Force
    }
}

# ---- Compiled part-search criteria -------------------------------------------
# One matcher for the NSN/OEM/description criteria that were previously
# copy-pasted into four separate filter blocks (Search tab availability,
# same-day, cross-reference, and the Part Picker).  Normalization rules are
# unchanged: NSN = digits only, OEM = alphanumerics uppercase, description =
# normalized tokens that must all be present.
class PmPartMatcher {
    hidden [string]   $NsnPattern
    hidden [string]   $OemPattern
    hidden [string[]] $DescTokens
    hidden [bool] $NsnActive
    hidden [bool] $OemActive
    hidden [bool] $DescActive
    hidden [bool] $NoMatch

    PmPartMatcher() { $this.Init('', '', '', $false) }
    PmPartMatcher([string]$Nsn, [string]$Oem, [string]$Description) {
        $this.Init($Nsn, $Oem, $Description, $false)
    }
    PmPartMatcher([string]$Nsn, [string]$Oem, [string]$Description, [bool]$StarMeansNoMatch) {
        $this.Init($Nsn, $Oem, $Description, $StarMeansNoMatch)
    }

    [void] Init([string]$Nsn, [string]$Oem, [string]$Description, [bool]$StarMeansNoMatch) {
        $this.NsnPattern = ''
        $this.OemPattern = ''
        $this.DescTokens = @()
        $this.NsnActive  = $false
        $this.OemActive  = $false
        $this.DescActive = $false
        $this.NoMatch    = $false

        if (-not [string]::IsNullOrWhiteSpace($Nsn)) {
            $cleaned = $Nsn -replace '[^0-9*]', ''
            if ([string]::IsNullOrEmpty($cleaned) -or ($StarMeansNoMatch -and $cleaned -eq '*')) {
                if ($StarMeansNoMatch) { $this.NoMatch = $true }
            } else {
                $this.NsnPattern = ([regex]::Escape($cleaned)) -replace '\\\*', '.*'
                $this.NsnActive  = $true
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($Oem)) {
            $cleaned = ($Oem -replace '[^A-Za-z0-9*]', '').ToUpper()
            if ([string]::IsNullOrEmpty($cleaned) -or $cleaned -eq '*') {
                $this.NoMatch = $true
            } else {
                $this.OemPattern = ([regex]::Escape($cleaned)) -replace '\\\*', '.*'
                $this.OemActive  = $true
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($Description)) {
            $tokens = @(($Description -replace '[^A-Za-z0-9]', ' ').ToLower() -split '\s+' | Where-Object { $_ -ne '' })
            if ($tokens.Count -gt 0) {
                $this.DescTokens = [string[]]$tokens
                $this.DescActive = $true
            }
        }
    }

    [bool] Matches([string]$NsnValue, [string[]]$OemValues, [string]$DescValue) {
        if ($this.NoMatch) { return $false }
        if ($this.NsnActive) {
            $rowNsn = ([string]$NsnValue) -replace '[^0-9]', ''
            if ($rowNsn -notmatch $this.NsnPattern) { return $false }
        }
        if ($this.OemActive) {
            $ok = $false
            if ($null -ne $OemValues) {
                foreach ($v in $OemValues) {
                    $rowOem = ([string]$v -replace '[^A-Za-z0-9]', '').ToUpper()
                    if ($rowOem -and $rowOem -match $this.OemPattern) { $ok = $true; break }
                }
            }
            if (-not $ok) { return $false }
        }
        if ($this.DescActive) {
            $rowDesc = (([string]$DescValue -replace '[^A-Za-z0-9]', ' ').ToLower() -replace '\s+', ' ').Trim()
            foreach ($t in $this.DescTokens) {
                if (-not $rowDesc.Contains($t)) { return $false }
            }
        }
        return $true
    }

    [bool] GetNoMatch() { return $this.NoMatch }
}

# ---- Plain CSV reader (RFC-4180-style) ---------------------------------------
# The spreadsheet viewer renders .csv files without launching Excel, and this
# parser (quote-aware, newline-in-quotes-aware, unlike Import-Csv's quirks)
# feeds it.
class PmCsvReader {
    static [object] ReadFile([string]$Path) {
        $lines   = New-Object System.Collections.Generic.List[object[]]
        $headers = $null
        $sr = New-Object System.IO.StreamReader($Path)
        try {
            $field    = New-Object System.Text.StringBuilder
            $cells    = New-Object System.Collections.Generic.List[string]
            $inQuotes = $false
            $firstRow = $true
            $buf = New-Object char[] 4096
            while ($true) {
                $n = $sr.Read($buf, 0, $buf.Length)
                if ($n -le 0) { break }
                for ($i = 0; $i -lt $n; $i++) {
                    $ch = $buf[$i]
                    if ($inQuotes) {
                        if ($ch -eq '"') {
                            if (($i + 1) -lt $n) {
                                if ($buf[$i + 1] -eq '"') { [void]$field.Append('"'); $i++; continue }
                            }
                            $inQuotes = $false
                        } else { [void]$field.Append($ch) }
                    } else {
                        if     ($ch -eq '"')  { $inQuotes = $true }
                        elseif ($ch -eq ',')  { $cells.Add($field.ToString()); [void]$field.Clear() }
                        elseif ($ch -eq "`r") { }
                        elseif ($ch -eq "`n") {
                            $cells.Add($field.ToString()); [void]$field.Clear()
                            if ($firstRow) { $headers = [string[]]$cells.ToArray(); $firstRow = $false }
                            else           { $lines.Add([object[]]$cells.ToArray()) }
                            $cells.Clear()
                        }
                        else { [void]$field.Append($ch) }
                    }
                }
            }
            # trailing record without a final newline
            if ($field.Length -gt 0 -or $cells.Count -gt 0) {
                $cells.Add($field.ToString()); [void]$field.Clear()
                if ($firstRow) { $headers = [string[]]$cells.ToArray() }
                else           { $lines.Add([object[]]$cells.ToArray()) }
            }
        } finally { $sr.Dispose() }
        if ($null -eq $headers) { $headers = @('A') }
        return [pscustomobject]@{ Name = 'Sheet1'; Headers = $headers; Rows = $lines }
    }

    static [string[]] ParseLine([string]$Line) {
        $cells = New-Object System.Collections.Generic.List[string]
        $sb    = New-Object System.Text.StringBuilder
        $inQuotes = $false
        $i = 0
        while ($i -lt $Line.Length) {
            $ch = $Line[$i]
            if ($inQuotes) {
                if ($ch -eq '"') {
                    if (($i + 1) -lt $Line.Length -and $Line[$i + 1] -eq '"') { [void]$sb.Append('"'); $i++ }
                    else { $inQuotes = $false }
                } else { [void]$sb.Append($ch) }
            } else {
                if     ($ch -eq '"')  { $inQuotes = $true }
                elseif ($ch -eq ',')  { $cells.Add($sb.ToString()); [void]$sb.Clear() }
                else                  { [void]$sb.Append($ch) }
            }
            $i++
        }
        $cells.Add($sb.ToString())
        return [string[]]$cells.ToArray()
    }
}

# ---- XLSX reader (no Excel required) -----------------------------------------
# An .xlsx file is a ZIP of XML parts.  This reads workbook.xml (sheet names),
# the relationship table (sheet files), sharedStrings.xml (string table), and
# each worksheet's cells, and returns the same {Name, Headers, Rows} shape as
# PmCsvReader so one viewer renders both formats.  Cell styling is not
# reproduced (values only) — this is a viewer, not a writer.
class PmXlsxReader {
    static [object] OpenZip([string]$Path) {
        # PS 5.1 resolves type literals inside class bodies at PARSE time,
        # before any Add-Type / using-assembly statement can execute, so
        # [System.IO.Compression.ZipFile] is unreachable here.  The types are
        # obtained via reflection instead (GAC load, .NET Framework).
        #
        # The file is opened with FileShare.ReadWrite: when Excel (or the
        # Excel COM automation) still holds the workbook, ZipFile.OpenRead's
        # stricter FileShare.Read request fails with "being used by another
        # process".  Reading with a permissive share lets the in-app viewer
        # open workbooks that are simultaneously open in Excel.
        $asm = [System.Reflection.Assembly]::Load(
            'System.IO.Compression, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089')
        $zipArchiveType = $asm.GetType('System.IO.Compression.ZipArchive')
        if ($null -eq $zipArchiveType) {
            # Fallback: some .NET Framework builds forward this type through
            # the FileSystem companion assembly instead.
            $asm2 = [System.Reflection.Assembly]::Load(
                'System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089')
            $zipArchiveType = $asm2.GetType('System.IO.Compression.ZipArchive')
        }
        if ($null -eq $zipArchiveType) { throw "Could not load System.IO.Compression.ZipArchive." }
        $fs = [System.IO.File]::Open(
            $Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $ctor = $zipArchiveType.GetConstructor([System.Type[]]@([System.IO.Stream]))
        # Single-arg Invoke overload = ConstructorInfo.Invoke(object[]);
        # passing a null target binds the MethodBase.Invoke overload, which
        # throws "Non-static method requires a target" for constructors.
        return $ctor.Invoke(@($fs))
    }

    static [object[]] ReadWorkbook([string]$Path) {
        $zip = [PmXlsxReader]::OpenZip($Path)
        $sheets = New-Object System.Collections.Generic.List[object]
        try {
            $shared = [PmXlsxReader]::ReadSharedStrings($zip)
            $wbXml  = [PmXlsxReader]::ReadEntryText($zip, 'xl/workbook.xml')
            $rels   = [PmXlsxReader]::ReadEntryText($zip, 'xl/_rels/workbook.xml.rels')
            $relMap = @{}
            foreach ($m in [regex]::Matches($rels, '(?is)<Relationship\b[^>]*\bId\s*=\s*"([^"]+)"[^>]*\bTarget\s*=\s*"([^"]+)"')) {
                $target = $m.Groups[2].Value
                if ($target -notmatch '^xl/') { $target = 'xl/' + $target }
                $relMap[$m.Groups[1].Value] = $target
            }
            # workbook.xml can list <sheet> elements in reverse UI order, so
            # capture sheetId and sort by it to match the tab order in Excel.
            $defs = New-Object System.Collections.Generic.List[object]
            foreach ($m in [regex]::Matches($wbXml, '(?is)<sheet\b(?<attrs>[^>]*)>')) {
                $attrs = $m.Groups['attrs'].Value
                $name = ''; $rid = ''; $sid = 0
                if ($attrs -match '\bname\s*=\s*"([^"]+)"')  { $name = $Matches[1] }
                if ($attrs -match '\br:id\s*=\s*"([^"]+)"')  { $rid  = $Matches[1] }
                if ($attrs -match '\bsheetId\s*=\s*"(\d+)"') { [int]::TryParse($Matches[1], [ref]$sid) | Out-Null }
                $defs.Add([pscustomobject]@{ Name = $name; Rid = $rid; SheetId = $sid })
            }
            $defs = $defs | Sort-Object -Property SheetId
            foreach ($d in $defs) {
                $entryPath = $relMap[$d.Rid]
                if (-not $entryPath) { continue }
                $sheet = [PmXlsxReader]::ReadSheet($zip, $entryPath, $d.Name, $shared)
                if ($null -ne $sheet) { $sheets.Add($sheet) }
            }
        } finally { $zip.Dispose() }
        return $sheets.ToArray()
    }

    static [string] ReadEntryText($Zip, [string]$EntryPath) {
        $entry = $null
        foreach ($e in $Zip.Entries) {
            if ([string]::Equals($e.FullName, $EntryPath, [System.StringComparison]::OrdinalIgnoreCase)) {
                $entry = $e; break
            }
        }
        if ($null -eq $entry) { return '' }
        $sr = New-Object System.IO.StreamReader($entry.Open())
        try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
    }

    static [hashtable] ReadSharedStrings($Zip) {
        $out = @{}
        $text = [PmXlsxReader]::ReadEntryText($Zip, 'xl/sharedStrings.xml')
        if (-not $text) { return $out }
        $doc = New-Object System.Xml.XmlDocument
        try { $doc.LoadXml($text) } catch { return $out }
        $idx = 0
        foreach ($si in $doc.SelectNodes('//*[local-name()="si"]')) {
            $sb = New-Object System.Text.StringBuilder
            foreach ($tn in $si.SelectNodes('.//*[local-name()="t"]')) { [void]$sb.Append($tn.InnerText) }
            $out[$idx] = $sb.ToString()
            $idx++
        }
        return $out
    }

    static [int] ColLettersToIndex([string]$Letters) {
        $n = 0
        foreach ($ch in $Letters.ToUpper().ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
        return $n   # 1-based
    }

    static [object] ReadSheet($Zip, [string]$EntryPath, [string]$Name, [hashtable]$Shared) {
        $xmlText = [PmXlsxReader]::ReadEntryText($Zip, $EntryPath)
        if ([string]::IsNullOrWhiteSpace($xmlText)) { return $null }
        $doc = New-Object System.Xml.XmlDocument
        try { $doc.LoadXml($xmlText) } catch { return $null }

        $rowMap = @{}
        $maxRow = 0
        $maxCol = 0
        foreach ($rowNode in $doc.SelectNodes('//*[local-name()="row"]')) {
            $r = 0
            try { $r = [int]$rowNode.GetAttribute('r') } catch { continue }
            if ($r -le 0) { continue }
            $rowCells = @{}
            foreach ($cNode in $rowNode.SelectNodes('*[local-name()="c"]')) {
                $ref = $cNode.GetAttribute('r')
                if (-not $ref) { continue }
                $m = [regex]::Match($ref, '^([A-Za-z]+)(\d+)$')
                if (-not $m.Success) { continue }
                $colIdx = [PmXlsxReader]::ColLettersToIndex($m.Groups[1].Value)
                $t      = $cNode.GetAttribute('t')
                $vNode  = $cNode.SelectSingleNode('*[local-name()="v"]')
                $value  = ''
                if ($t -eq 's') {
                    if ($vNode) {
                        $si = 0
                        if ([int]::TryParse($vNode.InnerText, [ref]$si) -and $Shared.ContainsKey($si)) { $value = $Shared[$si] }
                    }
                } elseif ($t -eq 'inlineStr') {
                    $isNode = $cNode.SelectSingleNode('*[local-name()="is"]')
                    if ($isNode) {
                        $sb = New-Object System.Text.StringBuilder
                        foreach ($tn in $isNode.SelectNodes('.//*[local-name()="t"]')) { [void]$sb.Append($tn.InnerText) }
                        $value = $sb.ToString()
                    }
                } elseif ($t -eq 'b') {
                    $value = if ($vNode -and $vNode.InnerText -eq '1') { 'TRUE' } else { 'FALSE' }
                } elseif ($vNode) {
                    $value = $vNode.InnerText
                }
                $rowCells[$colIdx] = $value
                if ($colIdx -gt $maxCol) { $maxCol = $colIdx }
            }
            $rowMap[$r] = $rowCells
            if ($r -gt $maxRow) { $maxRow = $r }
        }

        if ($maxRow -eq 0) { $maxRow = 1 }
        if ($maxCol -lt 1) { $maxCol = 1 }   # avoid the PS "1..0" gotcha on empty sheets
        $headers = @()
        if ($rowMap.ContainsKey(1)) {
            foreach ($c in 1..$maxCol) {
                $h = $rowMap[1][$c]
                $headers += $(if ($h) { "$h" } else { '' })
            }
        }
        for ($c = 1; $c -le $maxCol; $c++) {
            if ([string]::IsNullOrWhiteSpace($headers[$c - 1])) { $headers[$c - 1] = "Column $c" }
        }

        $rows = New-Object System.Collections.Generic.List[object[]]
        for ($r = 2; $r -le $maxRow; $r++) {
            if (-not $rowMap.ContainsKey($r)) { $rowMap[$r] = @{} }
            $rowArr = New-Object object[] $maxCol
            for ($c = 0; $c -lt $maxCol; $c++) {
                $v = $rowMap[$r][$c + 1]
                $rowArr[$c] = $(if ($null -ne $v) { "$v" } else { '' })
            }
            $rows.Add($rowArr)
        }
        return [pscustomobject]@{ Name = $Name; Headers = $headers; Rows = $rows }
    }
}

################################################################################
#                           Global Variables                                   #
################################################################################

# Make sure this dictionary always exists before anything tries to read it
if ($null -eq $script:pmSuppressEvents)      { $script:pmSuppressEvents = $false }
if ($null -eq $script:pmTotalSelectedHours)  { $script:pmTotalSelectedHours = 0.0 }

################################################################################
#                   Responsive Layout Engine (PowerShell 5.1)                  #
################################################################################
# The main window rescales every tab proportionally when the user resizes the
# window: absolutely-positioned controls and their fonts scale with the client
# area, docked/filling elements keep adapting absolutely, toolbar strips keep a
# fixed size (and scroll horizontally when needed), and any tab content that
# overflows gets a scrollbar. This lets the window run anywhere from roughly
# 2.6" x 3.9" up to full screen.
#
# IMPORTANT (PowerShell 5.1): inside a .GetNewClosure() block, $script: refers
# to the CLOSURE's own (empty) script scope, not the main script scope. The
# event handlers below therefore capture everything they need as locals
# ($state, $Form, $timer), and every engine function takes the state object
# explicitly instead of relying on scope.

$script:responsiveLayout = $null

function Initialize-ResponsiveLayout {
    param([System.Windows.Forms.Form]$Form)

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 90

    $state = [PSCustomObject]@{
        Form          = $Form
        DesignW       = $Form.Width
        DesignH       = $Form.Height
        MinScale      = 0.15
        MaxScale      = 4.0
        LastSx        = 1.0
        LastSy        = 1.0
        LastFontScale = 1.0
        Base          = @{}
        Timer         = $timer
        Busy          = $false
        Dirty         = $true
    }
    $script:responsiveLayout = $state

    # Debounced apply: the resize event restarts the timer; the tick does the work.
    # The design size is captured from the form's size right here: a freshly
    # created WinForms window does not raise a Resize event for its initial
    # size, so an event-based capture would keep the wrong baseline.
    $timer.Add_Tick({
        if ($null -eq $state -or $state.Busy) { return }
        $state.Busy = $true
        try { Invoke-ResponsiveRescale -State $state -Force } catch { }
        $state.Busy = $false
        $timer.Stop()
    }.GetNewClosure())

    $Form.Add_Resize({
        if ($null -eq $state -or $state.Busy) { return }
        try { $timer.Stop(); $timer.Start() } catch { }
    }.GetNewClosure())
}

function Invoke-ResponsiveRefresh {
    # Call after dynamically building tab content so new controls adopt the
    # current window scale immediately. (Runs in the main script scope.)
    $rl = $script:responsiveLayout
    if (-not $rl -or $rl.DesignW -le 0) { return }
    $rl.Dirty = $true
    Invoke-ResponsiveRescale -State $rl -Force
}

function Invoke-ResponsiveRescale {
    param([Parameter(Mandatory)]$State, [switch]$Force)

    if ($null -eq $State.Form -or $State.Form.IsDisposed) { return }
    if ($State.DesignW -le 0 -or $State.DesignH -le 0) { return }

    $cw = $State.Form.Width
    $ch = $State.Form.Height
    if ($cw -le 0 -or $ch -le 0) { return }

    $sx = [Math]::Max($State.MinScale, [Math]::Min($State.MaxScale, [double]$cw / $State.DesignW))
    $sy = [Math]::Max($State.MinScale, [Math]::Min($State.MaxScale, [double]$ch / $State.DesignH))
    $fs = [Math]::Max($State.MinScale, [Math]::Min($State.MaxScale, [Math]::Min($sx, $sy)))

    if (-not $Force -and -not $State.Dirty -and
        [Math]::Abs($sx - $State.LastSx) -lt 0.0005 -and [Math]::Abs($sy - $State.LastSy) -lt 0.0005) { return }

    $State.Busy = $true
    try {
        Scale-ResponsiveControlTree -State $State -Collection $State.Form.Controls -Sx $sx -Sy $sy -FontScale $fs
        Rescale-ResponsiveSplitters -Collection $State.Form.Controls -OldSx $State.LastSx -NewSx $sx -OldSy $State.LastSy -NewSy $sy
        $State.LastSx        = $sx
        $State.LastSy        = $sy
        $State.LastFontScale = $fs
        $State.Dirty         = $false
    } catch {
        try { Write-Log "Responsive layout error: $($_.Exception.Message)" } catch { }
    } finally {
        $State.Busy = $false
    }
}

function Get-ResponsiveBase {
    # Remember a control's design-time bounds/font size the first time we see
    # it, so every rescale is computed from the ORIGINAL layout (no drift).
    param($State, $Key, [System.Drawing.Rectangle]$Bounds, [float]$FontSize)

    if (-not $State.Base.ContainsKey($Key)) {
        $State.Base[$Key] = [PSCustomObject]@{
            Bounds   = $Bounds
            FontSize = $FontSize
        }
    }
}

function Scale-ResponsiveControlTree {
    param($State, $Collection, [double]$Sx, [double]$Sy, [double]$FontScale)

    foreach ($c in @($Collection)) {
        if ($null -eq $c) { continue }
        if ($c -is [System.Windows.Forms.Form]) { continue }

        $dock = [System.Windows.Forms.DockStyle]::None
        try { $dock = $c.Dock } catch { }

        # Horizontal toolbar strips keep their own absolute layout (they scroll).
        # Children of vertical (TopDown) flow panels — settings groups, action
        # buttons — scale with everything else so they never overflow their
        # container at any window size.
        $parentIsToolbar = ($null -ne $c.Parent) -and
            ($c.Parent -is [System.Windows.Forms.FlowLayoutPanel]) -and
            ($c.Parent.FlowDirection -eq [System.Windows.Forms.FlowDirection]::LeftToRight) -and
            (-not $c.Parent.WrapContents)

        # ---- Absolutely positioned controls: move + resize proportionally ----
        if ($dock -eq [System.Windows.Forms.DockStyle]::None -and -not $parentIsToolbar) {
            $fsNow = if ($c.Font) { [float]($c.Font.SizeInPoints) } else { 9.0 }
            Get-ResponsiveBase -State $State -Key $c -Bounds $c.Bounds -FontSize $fsNow
            $b  = $State.Base[$c].Bounds
            $x  = [int][Math]::Round($b.X * $Sx)
            $y  = [int][Math]::Round($b.Y * $Sy)
            $w  = [int][Math]::Max(1, [Math]::Round($b.Width  * $Sx))
            $h  = [int][Math]::Max(1, [Math]::Round($b.Height * $Sy))
            if ($c.Left -ne $x -or $c.Top -ne $y -or $c.Width -ne $w -or $c.Height -ne $h) {
                try { $c.SetBounds($x, $y, $w, $h) } catch { }
            }
        }
        elseif ($dock -eq [System.Windows.Forms.DockStyle]::Top -or $dock -eq [System.Windows.Forms.DockStyle]::Bottom) {
            # Docked header/footer bars: the dock owns the width; scale the height.
            if (-not ($c -is [System.Windows.Forms.FlowLayoutPanel]) -and -not ($c -is [System.Windows.Forms.TableLayoutPanel])) {
                $fsNow = if ($c.Font) { [float]($c.Font.SizeInPoints) } else { 9.0 }
                Get-ResponsiveBase -State $State -Key $c -Bounds $c.Bounds -FontSize $fsNow
                $bh = $State.Base[$c].Bounds.Height
                $nh = [int][Math]::Max(1, [Math]::Round($bh * $Sy))
                if ($c.Height -ne $nh) { try { $c.Height = $nh } catch { } }
            }
        }

        # ---- ListView columns scale with the horizontal factor ----
        if ($c -is [System.Windows.Forms.ListView]) {
            foreach ($col in @($c.Columns)) {
                Get-ResponsiveBase -State $State -Key $col -Bounds (New-Object System.Drawing.Rectangle(0, 0, $col.Width, 0)) -FontSize 9.0
                $bw = $State.Base[$col].Bounds.Width
                $nw = [int][Math]::Max(12, [Math]::Round($bw * $Sx))
                if ($col.Width -ne $nw) { try { $col.Width = $nw } catch { } }
            }
        }

        # ---- TableLayoutPanel absolute column/row styles scale with the grid ----
        if ($c -is [System.Windows.Forms.TableLayoutPanel]) {
            foreach ($cs in @($c.ColumnStyles)) {
                if ($cs.SizeType -eq [System.Windows.Forms.SizeType]::Absolute) {
                    Get-ResponsiveBase -State $State -Key $cs -Bounds (New-Object System.Drawing.Rectangle(0, 0, [int]$cs.Width, 0)) -FontSize 9.0
                    $bw = $State.Base[$cs].Bounds.Width
                    $nw = [float][Math]::Max(12, [Math]::Round($bw * $Sx))
                    if ([Math]::Abs([float]$cs.Width - $nw) -ge 1) { try { $cs.Width = $nw } catch { } }
                }
            }
            foreach ($rs in @($c.RowStyles)) {
                if ($rs.SizeType -eq [System.Windows.Forms.SizeType]::Absolute) {
                    Get-ResponsiveBase -State $State -Key $rs -Bounds (New-Object System.Drawing.Rectangle(0, 0, 0, [int]$rs.Height)) -FontSize 9.0
                    $bh = $State.Base[$rs].Bounds.Height
                    $nh = [float][Math]::Max(12, [Math]::Round($bh * $Sy))
                    if ([Math]::Abs([float]$rs.Height - $nh) -ge 1) { try { $rs.Height = $nh } catch { } }
                }
            }
        }

        # ---- Fonts scale with the smallest axis factor ----
        if (-not $parentIsToolbar -and $null -ne $c.Font) {
            $fsNow = [float]($c.Font.SizeInPoints)
            Get-ResponsiveBase -State $State -Key $c -Bounds $c.Bounds -FontSize $fsNow
            $baseSize = $State.Base[$c].FontSize
            $newSize  = [float][Math]::Max(3.0, $baseSize * $FontScale)
            if ([Math]::Abs($newSize - [float]($c.Font.SizeInPoints)) -ge 0.15) {
                try {
                    # Do not dispose the old font: some controls share inherited
                    # font instances, and Font has a finalizer anyway.
                    $newFont = New-Object System.Drawing.Font($c.Font.FontFamily, $newSize, $c.Font.Style)
                    $c.Font  = $newFont
                } catch { }
            }
        }

        # ---- Recurse ----
        if ($c -is [System.Windows.Forms.TabControl]) {
            foreach ($page in @($c.TabPages)) {
                Scale-ResponsiveControlTree -State $State -Collection $page.Controls -Sx $Sx -Sy $Sy -FontScale $FontScale
            }
        }
        elseif ($c.Controls -and $c.Controls.Count -gt 0) {
            Scale-ResponsiveControlTree -State $State -Collection $c.Controls -Sx $Sx -Sy $Sy -FontScale $FontScale
        }
    }
}

function Rescale-ResponsiveSplitters {
    # Splitter distances are scaled DELTA-style so the user's own splitter
    # drags survive window resizes.
    param($Collection, [double]$OldSx, [double]$NewSx, [double]$OldSy, [double]$NewSy)

    foreach ($c in @($Collection)) {
        if ($null -eq $c) { continue }
        if ($c -is [System.Windows.Forms.SplitContainer] -and $OldSx -gt 0 -and $NewSx -gt 0 -and $OldSy -gt 0 -and $NewSy -gt 0) {
            try {
                if ($c.Orientation -eq [System.Windows.Forms.Orientation]::Vertical) {
                    $d = [int][Math]::Round($c.SplitterDistance * ($NewSx / $OldSx))
                } else {
                    $d = [int][Math]::Round($c.SplitterDistance * ($NewSy / $OldSy))
                }
                # Panel minimum sizes scale too, so neither panel can be
                # crushed out of existence at small window sizes.
                $m1 = [int][Math]::Max(20, [Math]::Min(400, [Math]::Round($c.Panel1MinSize * ($NewSy / $OldSy))))
                $m2 = [int][Math]::Max(20, [Math]::Min(400, [Math]::Round($c.Panel2MinSize * ($NewSy / $OldSy))))
                if ($c.Panel1MinSize -ne $m1) { try { $c.Panel1MinSize = $m1 } catch { } }
                if ($c.Panel2MinSize -ne $m2) { try { $c.Panel2MinSize = $m2 } catch { } }
                if ($d -lt $m1) { $d = $m1 }
                $maxD = if ($c.Orientation -eq [System.Windows.Forms.Orientation]::Vertical) { $c.Width - $m2 } else { $c.Height - $m2 }
                if ($d -gt $maxD) { $d = $maxD }
                if ($d -lt $m1) { $d = $m1 }
                $c.SplitterDistance = $d
            } catch { }
        }
        if ($c.Controls -and $c.Controls.Count -gt 0) {
            Rescale-ResponsiveSplitters -Collection $c.Controls -OldSx $OldSx -NewSx $NewSx -OldSy $OldSy -NewSy $NewSy
        }
    }
}

################################################################################
#                          UI Theme Engine (PowerShell 5.1)                    #
################################################################################
# Three themes: Default (as designed), Dark, and Postal (USPS-style).
# Colors are swapped by exact-RGB mapping, so no existing layout code changes.
# BackColor and ForeColor are mapped independently (e.g., white button text
# stays white in every theme).

# ============================================================
# BUILD-TIME THEME CONSTANT
# The line right after this block ($script:theme = ...) is the ONLY
# place a theme is chosen.  The Settings-tab theme picker was removed:
# re-theming a live PowerShell/WinForms window is too slow.  Each theme
# ships as its own hardcoded script, generated from this file:
#   UI-Script.ps1          -> 'Default'
#   UI-Script-Dark.ps1     -> 'Dark'
#   UI-Script-Postal.ps1   -> 'Postal'
# After editing this file, regenerate the themed copies:
#   .\Build-ThemedScripts.ps1
# ============================================================
$script:theme = 'Default'

# Remembers every control's DESIGN-TIME colors so themes always translate from
# the original palette (switching Dark -> XP -> Default never compounds).
$script:themeBase = @{}

$script:themeBackMaps = @{
    Dark = @{
        '236,240,241' = [System.Drawing.Color]::FromArgb(30, 30, 30)     # window bg
        '245,247,250' = [System.Drawing.Color]::FromArgb(37, 37, 38)     # panels / pages
        '226,232,240' = [System.Drawing.Color]::FromArgb(60, 60, 62)     # progress track / status bars
        '255,255,255' = [System.Drawing.Color]::FromArgb(45, 45, 48)     # white surfaces (lists, textboxes)
        '220,225,232' = [System.Drawing.Color]::FromArgb(60, 60, 62)     # splitter back
        '189,195,199' = [System.Drawing.Color]::FromArgb(66, 66, 68)     # secondary / ghost buttons
        '236,240,242' = [System.Drawing.Color]::FromArgb(66, 66, 68)     # ghost buttons alt
        '240,240,240' = [System.Drawing.Color]::FromArgb(45, 45, 48)     # Control gray (tab strip area, group boxes)
    }
    Postal = @{
        '236,240,241' = [System.Drawing.Color]::FromArgb(232, 236, 242)  # light postal gray-blue window
        '245,247,250' = [System.Drawing.Color]::FromArgb(240, 243, 247)  # light postal panels
        '226,232,240' = [System.Drawing.Color]::FromArgb(214, 222, 232)  # track / status bars
        '255,255,255' = [System.Drawing.Color]::FromArgb(255, 255, 255)  # white surfaces stay white
        '220,225,232' = [System.Drawing.Color]::FromArgb(196, 206, 220)  # splitter back
        '189,195,199' = [System.Drawing.Color]::FromArgb(163, 178, 196)  # secondary buttons
        '236,240,242' = [System.Drawing.Color]::FromArgb(163, 178, 196)  # ghost buttons alt
        '240,240,240' = [System.Drawing.Color]::FromArgb(232, 236, 242)  # Control gray (tab strip area, group boxes)
        '52,152,219'  = [System.Drawing.Color]::FromArgb(0, 75, 135)     # Postal Blue (#004B87)
        '39,174,96'   = [System.Drawing.Color]::FromArgb(39, 174, 96)    # green kept
        '231,76,60'   = [System.Drawing.Color]::FromArgb(218, 41, 28)    # USPS red (#DA291C)
    }
}

$script:themeForeMaps = @{
    Dark = @{
        '44,62,80'    = [System.Drawing.Color]::FromArgb(225, 228, 232)  # dark text -> light
        '90,100,115'  = [System.Drawing.Color]::FromArgb(150, 156, 163)  # muted text
        '120,130,145' = [System.Drawing.Color]::FromArgb(150, 156, 163)  # muted text
        '160,170,185' = [System.Drawing.Color]::FromArgb(118, 124, 131)  # faint hint text
        '179,38,30'   = [System.Drawing.Color]::FromArgb(255, 130, 120)  # error text
        '0,0,0'       = [System.Drawing.Color]::FromArgb(230, 230, 230)  # black text
    }
    Postal = @{
        '44,62,80'    = [System.Drawing.Color]::FromArgb(27, 43, 64)     # postal navy text
        '90,100,115'  = [System.Drawing.Color]::FromArgb(96, 110, 128)
        '120,130,145' = [System.Drawing.Color]::FromArgb(96, 110, 128)
        '160,170,185' = [System.Drawing.Color]::FromArgb(130, 140, 155)
        '179,38,30'   = [System.Drawing.Color]::FromArgb(218, 41, 28)    # USPS red
    }
}

function Get-ThemeMappedColor {
    param([System.Drawing.Color]$Color, $Map)
    if ($null -eq $Color -or $null -eq $Map) { return $null }
    $key = "{0},{1},{2}" -f $Color.R, $Color.G, $Color.B
    if ($Map.ContainsKey($key)) { return $Map[$key] }
    return $null
}

################################################################################
# Owner-draw handlers: tab headers and ListView headers/rows are drawn by the
# OS, so they can only follow a theme when we draw them ourselves.
################################################################################

$script:themeTabPaint = {
    # TabControl.BackColor is ignored by the OS control in 5.1, so the strip
    # area behind the tabs is filled here instead.
    param($sender, $e)
    try {
        if ($script:theme -eq 'Default') { return }
        $c = if ($script:theme -eq 'Dark') { [System.Drawing.Color]::FromArgb(37, 37, 38) }
             else { [System.Drawing.Color]::FromArgb(232, 236, 242) }
        $b = New-Object System.Drawing.SolidBrush($c)
        $e.Graphics.FillRectangle($b, $sender.ClientRectangle)
        $b.Dispose()
    } catch { }
}

$script:themeTabDraw = {
    param($sender, $e)
    try {
        $g = $e.Graphics
        if ($e.Index -lt 0 -or $e.Index -ge $sender.TabPages.Count) { return }
        $page = $sender.TabPages[$e.Index]
        $r = $e.Bounds
        $selected = ($e.State -band [System.Windows.Forms.DrawItemState]::Selected) -ne 0
        switch ($script:theme) {
            'Dark' {
                $back = if ($selected) { [System.Drawing.Color]::FromArgb(70, 70, 74) } else { [System.Drawing.Color]::FromArgb(45, 45, 48) }
                $txt  = [System.Drawing.Color]::FromArgb(225, 228, 232)
                $edge = [System.Drawing.Color]::FromArgb(22, 22, 24)
                $acc  = [System.Drawing.Color]::FromArgb(52, 152, 219)
            }
            'Postal' {
                $back = if ($selected) { [System.Drawing.Color]::White } else { [System.Drawing.Color]::FromArgb(214, 222, 232) }
                $txt  = [System.Drawing.Color]::FromArgb(27, 43, 64)
                $edge = [System.Drawing.Color]::FromArgb(163, 178, 196)
                $acc  = [System.Drawing.Color]::FromArgb(0, 75, 135)
            }
            default { return }
        }
        $brush = New-Object System.Drawing.SolidBrush($back)
        $pen   = New-Object System.Drawing.Pen($edge)
        try {
            $g.FillRectangle($brush, $r)
            if ($selected) {
                $ab = New-Object System.Drawing.SolidBrush($acc)
                $g.FillRectangle($ab, $r.X, $r.Y, $r.Width, 3)
                $ab.Dispose()
                $g.DrawLine($pen, $r.X, $r.Y + 1, $r.X, $r.Bottom - 1)
                $g.DrawLine($pen, $r.Right - 1, $r.Y + 1, $r.Right - 1, $r.Bottom - 1)
            }
            $fmt = New-Object System.Drawing.StringFormat
            $fmt.Alignment = [System.Drawing.StringAlignment]::Center
            $fmt.LineAlignment = [System.Drawing.StringAlignment]::Center
            $fmt.Trimming = [System.Drawing.StringTrimming]::EllipsisCharacter
            $textBrush = New-Object System.Drawing.SolidBrush($txt)
            # DrawString needs a RectangleF in PowerShell 5.1 (a Rectangle fails to bind)
            $rf = New-Object System.Drawing.RectangleF($r.X, $r.Y, $r.Width, $r.Height)
            $g.DrawString($page.Text, $sender.Font, $textBrush, $rf, $fmt)
            $textBrush.Dispose(); $fmt.Dispose()
        } finally {
            $brush.Dispose(); $pen.Dispose()
        }
    } catch { }
}

$script:themeLvHeaderDraw = {
    param($sender, $e)
    try {
        $g = $e.Graphics
        $col = $sender.Columns[$e.ColumnIndex]
        $r = $e.Bounds
        switch ($script:theme) {
            'Dark'   { $back = [System.Drawing.Color]::FromArgb(58, 58, 60);  $txt = [System.Drawing.Color]::FromArgb(205, 209, 214); $line = [System.Drawing.Color]::FromArgb(88, 88, 92) }
            'Postal' { $back = [System.Drawing.Color]::FromArgb(0, 75, 135);   $txt = [System.Drawing.Color]::White;                  $line = [System.Drawing.Color]::FromArgb(0, 56, 102) }
            default  { $back = [System.Drawing.Color]::FromArgb(240, 242, 245); $txt = [System.Drawing.Color]::FromArgb(44, 62, 80);   $line = [System.Drawing.Color]::FromArgb(200, 205, 212) }
        }
        $brush = New-Object System.Drawing.SolidBrush($back)
        $g.FillRectangle($brush, $r)
        $brush.Dispose()
        $tb = New-Object System.Drawing.SolidBrush($txt)
        $fmt = New-Object System.Drawing.StringFormat
        $fmt.Alignment = [System.Drawing.StringAlignment]::Center
        $fmt.LineAlignment = [System.Drawing.StringAlignment]::Center
        $fmt.Trimming = [System.Drawing.StringTrimming]::EllipsisCharacter
        # DrawString needs a RectangleF in PowerShell 5.1 (a Rectangle fails to bind)
        $rf = New-Object System.Drawing.RectangleF($r.X, $r.Y, $r.Width, $r.Height)
        $g.DrawString($col.Text, $sender.Font, $tb, $rf, $fmt)
        $tb.Dispose(); $fmt.Dispose()
        $pen = New-Object System.Drawing.Pen($line)
        $g.DrawLine($pen, $r.Right - 1, $r.Top, $r.Right - 1, $r.Bottom - 1)
        $g.DrawLine($pen, $r.Left, $r.Bottom - 1, $r.Right - 1, $r.Bottom - 1)
        $pen.Dispose()
    } catch { }
}

$script:themeLvItemDraw = {
    param($sender, $e)
    try {
        $g = $e.Graphics
        $r = $e.Bounds
        $item = $e.Item
        $grid = if ($script:theme -eq 'Dark') { [System.Drawing.Color]::FromArgb(70, 70, 72) }
                elseif ($script:theme -eq 'Postal') { [System.Drawing.Color]::FromArgb(214, 222, 232) }
                else { [System.Drawing.Color]::FromArgb(200, 205, 212) }
        if ($item.Selected) {
            $sel = if ($script:theme -eq 'Dark') { [System.Drawing.Color]::FromArgb(70, 96, 130) }
                   elseif ($script:theme -eq 'Postal') { [System.Drawing.Color]::FromArgb(0, 105, 180) }
                   else { [System.Drawing.Color]::FromArgb(0, 120, 215) }
            $b = New-Object System.Drawing.SolidBrush($sel)
            $g.FillRectangle($b, $r)
            $b.Dispose()
        } else {
            $back = $item.BackColor
            if ($back.ToArgb() -eq 0) { $back = $sender.BackColor }
            elseif ($script:theme -eq 'Dark') {
                # Status-tint rows (orange/green/yellow/white) are authored
                # for light surfaces; on the dark list they would sit behind
                # light text unreadably, so blend them toward the dark surface.
                $lum = (0.299 * $back.R + 0.587 * $back.G + 0.114 * $back.B)
                if ($lum -gt 140) {
                    $back = [System.Drawing.Color]::FromArgb(
                        [int]($back.R * 0.30), [int]($back.G * 0.30), [int]($back.B * 0.30))
                }
            }
            $b = New-Object System.Drawing.SolidBrush($back)
            $g.FillRectangle($b, $r)
            $b.Dispose()
        }
        # checkbox for checkable lists (PM task lists)
        if ($sender.CheckBoxes) {
            $cb = New-Object System.Drawing.Rectangle(($r.X + 3), ($r.Y + [int](($r.Height - 13) / 2)), 13, 13)
            $boxCol = if ($script:theme -eq 'Dark') { [System.Drawing.Color]::FromArgb(200, 202, 206) } else { [System.Drawing.Color]::White }
            $wb = New-Object System.Drawing.SolidBrush($boxCol)
            $g.FillRectangle($wb, $cb)
            $wb.Dispose()
            $cp = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(120, 124, 130))
            $g.DrawRectangle($cp, $cb)
            $cp.Dispose()
            if ($item.Checked) {
                $xp = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(0, 120, 60), 2)
                $g.DrawLine($xp, ($cb.X + 2), ($cb.Y + 7), ($cb.X + 5), ($cb.Y + 10))
                $g.DrawLine($xp, ($cb.X + 5), ($cb.Y + 10), ($cb.X + 11), ($cb.Y + 3))
                $xp.Dispose()
            }
        }
        $gp = New-Object System.Drawing.Pen($grid)
        $g.DrawLine($gp, $r.Left, $r.Bottom - 1, $r.Right - 1, $r.Bottom - 1)
        $gp.Dispose()
    } catch { }
}

$script:themeLvSubItemDraw = {
    param($sender, $e)
    try {
        $g = $e.Graphics
        $sub = $e.SubItem
        $r = $e.Bounds
        $txtColor = $sub.ForeColor
        if ($txtColor.ToArgb() -eq 0) { $txtColor = $sender.ForeColor }
        elseif ($script:theme -eq 'Dark') {
            # Dark accent text (navy values, blue links, red flags) becomes
            # unreadable on the dark list surface — lighten it.
            $lum = (0.299 * $txtColor.R + 0.587 * $txtColor.G + 0.114 * $txtColor.B)
            if ($lum -lt 130) {
                $txtColor = [System.Drawing.Color]::FromArgb(
                    [int](255 - (255 - $txtColor.R) * 0.45),
                    [int](255 - (255 - $txtColor.G) * 0.45),
                    [int](255 - (255 - $txtColor.B) * 0.45))
            }
        }
        if ($e.Item.Selected -and $txtColor.ToArgb() -eq $sender.ForeColor.ToArgb()) {
            $txtColor = [System.Drawing.Color]::White
        }
        $fmt = New-Object System.Drawing.StringFormat
        $fmt.LineAlignment = [System.Drawing.StringAlignment]::Center
        $fmt.Trimming = [System.Drawing.StringTrimming]::EllipsisCharacter
        $pad = if ($sender.CheckBoxes -and $e.ColumnIndex -eq 0) { 20 } else { 4 }
        $textRect = New-Object System.Drawing.RectangleF(($r.X + $pad), $r.Y, ($r.Width - $pad - 4), $r.Height)
        $tb = New-Object System.Drawing.SolidBrush($txtColor)
        $font = if ($sub.Font) { $sub.Font } else { $sender.Font }
        $g.DrawString($sub.Text, $font, $tb, $textRect, $fmt)
        $tb.Dispose(); $fmt.Dispose()
        $grid = if ($script:theme -eq 'Dark') { [System.Drawing.Color]::FromArgb(70, 70, 72) }
                elseif ($script:theme -eq 'Postal') { [System.Drawing.Color]::FromArgb(214, 222, 232) }
                else { [System.Drawing.Color]::FromArgb(200, 205, 212) }
        $pen = New-Object System.Drawing.Pen($grid)
        $g.DrawLine($pen, $r.Right - 1, $r.Top, $r.Right - 1, $r.Bottom - 1)
        $pen.Dispose()
    } catch { }
}

################################################################################
# Native window chrome (title bar, frame, scrollbars) — drawn by the OS, so it
# can only follow a theme through the DWM API (Windows 10 1809+ / Windows 11).
################################################################################

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class ThemeNative
{
    [DllImport("dwmapi.dll")]
    public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
    [DllImport("dwmapi.dll")]
    public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref uint value, int size);
}
"@ -ErrorAction SilentlyContinue

Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

// PmSearchEngine — compiled hot path for the flattened search.
//
// PowerShell spent ~25 s per session building the per-book search indexes and
// scanning ~150k handbook rows.  The same work in C# takes well under a second,
// and can warm up on a background thread while the UI loads.
//
// Row columns (string[] of 11):
//   0 book  1 section name  2 section key  3 NO.  4 REF.  5 STOCK NO.
//   6 PART NO.  7 description  8 CAGE  9 Location  10 QTY
public class PmSearchEngine
{
    public const int C_BOOK = 0, C_SECNAME = 1, C_SECKEY = 2, C_NO = 3, C_REF = 4,
                     C_STOCK = 5, C_PART = 6, C_DESC = 7, C_CAGE = 8, C_LOC = 9, C_QTY = 10;

    private static readonly object _sync = new object();
    private static readonly List<string[]> _rows = new List<string[]>();
    private static readonly List<string> _nsnDigits = new List<string>();
    private static readonly List<string> _oemNorm = new List<string>();
    private static readonly List<string> _descNorm = new List<string>();
    private static volatile bool _ready = false;
    private static volatile int _booksDone = 0;
    private static volatile int _booksTotal = 0;
    private static volatile string _lastError = "";
    private static readonly ManualResetEvent _loaded = new ManualResetEvent(false);

    public static bool IsReady { get { return _ready; } }
    public static int BooksDone { get { return _booksDone; } }
    public static int BooksTotal { get { return _booksTotal; } }
    public static int RowCount { get { lock (_sync) { return _rows.Count; } } }
    public static string LastError { get { return _lastError; } }

    // Blocks until the warm-up thread has finished (or the timeout expires).
    public static bool WaitReady(int timeoutMs)
    {
        if (_booksTotal == 0) return false;   // warm-up was never started
        try { _loaded.WaitOne(timeoutMs); } catch { }
        return _ready;
    }

    // ---------- index file (TSV) ----------
    // #PMBOOKINDEX1
    // S<TAB><section key><TAB><section display name>
    // R<TAB><key><TAB><NO.><TAB><REF.><TAB><STOCK NO.><TAB><PART NO.><TAB><desc><TAB><Location><TAB><QTY><TAB><CAGE>

    public static string BuildIndex(string bookDir, string[] sectionKeys, string[] sectionNames)
    {
        if (string.IsNullOrEmpty(bookDir)) return null;
        string tsv = Path.Combine(bookDir, "BookIndex.tsv");
        try
        {
            StringBuilder sb = new StringBuilder(1 << 18);
            sb.Append("#PMBOOKINDEX1\n");
            if (sectionKeys != null)
            {
                for (int s = 0; s < sectionKeys.Length; s++)
                {
                    string key = sectionKeys[s] ?? "";
                    string name = (sectionNames != null && s < sectionNames.Length && sectionNames[s] != null) ? sectionNames[s] : key;
                    string csv = Path.Combine(Path.Combine(bookDir, "CombinedSections"), key + ".csv");
                    if (!File.Exists(csv)) continue;
                    List<string[]> rows = ReadCsv(csv);
                    if (rows.Count < 2) continue;
                    sb.Append("S\t").Append(Tsv(key)).Append('\t').Append(Tsv(name)).Append('\n');
                    string[] header = rows[0];
                    int iNo = FindCol(header, "NO."), iDesc = FindCol(header, "PART DESCRIPTION"), iRef = FindCol(header, "REF."),
                        iStock = FindCol(header, "STOCK NO."), iPart = FindCol(header, "PART NO."), iCage = FindCol(header, "CAGE"),
                        iLoc = FindCol(header, "LOCATION"), iQty = FindCol(header, "QTY");
                    for (int r = 1; r < rows.Count; r++)
                    {
                        string[] row = rows[r];
                        if (row == null || row.Length == 0) continue;
                        sb.Append('R').Append('\t').Append(Tsv(key))
                          .Append('\t').Append(Cell(row, iNo))
                          .Append('\t').Append(Cell(row, iRef))
                          .Append('\t').Append(Cell(row, iStock))
                          .Append('\t').Append(Cell(row, iPart))
                          .Append('\t').Append(Cell(row, iDesc))
                          .Append('\t').Append(Cell(row, iLoc))
                          .Append('\t').Append(Cell(row, iQty))
                          .Append('\t').Append(Cell(row, iCage))
                          .Append('\n');
                    }
                }
            }
            File.WriteAllText(tsv, sb.ToString(), new UTF8Encoding(true));
            return tsv;
        }
        catch (Exception ex)
        {
            _lastError = ex.Message;
            return null;
        }
    }

    // ---------- loading ----------

    public static void StartWarm(string[] tsvPaths, string[] bookNames)
    {
        if (tsvPaths == null || tsvPaths.Length == 0) { _ready = false; _booksTotal = 0; return; }
        _loaded.Reset();
        lock (_sync) { _rows.Clear(); _nsnDigits.Clear(); _oemNorm.Clear(); _descNorm.Clear(); _booksDone = 0; _booksTotal = tsvPaths.Length; _ready = false; _lastError = ""; }
        Thread t = new Thread(delegate() { LoadCore(tsvPaths, bookNames, true); });
        t.IsBackground = true;
        t.Priority = ThreadPriority.BelowNormal;
        t.Start();
    }

    public static void LoadNow(string[] tsvPaths, string[] bookNames)
    {
        if (tsvPaths == null || tsvPaths.Length == 0) { _ready = true; _booksTotal = 0; return; }
        _loaded.Reset();
        lock (_sync) { _rows.Clear(); _nsnDigits.Clear(); _oemNorm.Clear(); _descNorm.Clear(); _booksDone = 0; _booksTotal = tsvPaths.Length; _ready = false; }
        LoadCore(tsvPaths, bookNames, false);
    }

    private static void LoadCore(string[] tsvPaths, string[] bookNames, bool async)
    {
        try
        {
            List<string[]> rows = new List<string[]>();
            List<string> nsn = new List<string>();
            List<string> oem = new List<string>();
            List<string> desc = new List<string>();
            int total = tsvPaths.Length;
            for (int b = 0; b < total; b++)
            {
                string path = tsvPaths[b];
                string book = (bookNames != null && b < bookNames.Length) ? (bookNames[b] ?? "") : "";
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                {
                    using (StreamReader sr = new StreamReader(path, Encoding.UTF8, true))
                    {
                        string line;
                        string curName = "";
                        while ((line = sr.ReadLine()) != null)
                        {
                            if (line.Length < 1) continue;
                            char type = line[0];
                            if (type == 'S')
                            {
                                string[] p = line.Split('\t');
                                if (p.Length >= 3) curName = p[2];
                                continue;
                            }
                            if (type != 'R') continue;
                            string[] c = line.Split('\t');
                            if (c.Length < 9) continue;
                            string[] row = new string[11];
                            row[C_BOOK] = book;
                            row[C_SECNAME] = curName;
                            row[C_SECKEY] = c[1];
                            row[C_NO] = c[2];
                            row[C_REF] = c[3];
                            row[C_STOCK] = c[4];
                            row[C_PART] = c[5];
                            row[C_DESC] = c[6];
                            row[C_LOC] = c[7];
                            row[C_QTY] = c[8];
                            row[C_CAGE] = c.Length > 9 ? c[9] : "";
                            rows.Add(row);
                            nsn.Add(Regex.Replace(row[C_STOCK] ?? "", "[^0-9]", ""));
                            oem.Add(Regex.Replace(row[C_PART] ?? "", "[^A-Za-z0-9]", "").ToUpperInvariant());
                            desc.Add(" " + Regex.Replace(row[C_DESC] ?? "", "[^A-Za-z0-9]", " ").ToLowerInvariant() + " ");
                        }
                    }
                }
                _booksDone = b + 1;
            }
            lock (_sync)
            {
                _rows.AddRange(rows);
                _nsnDigits.AddRange(nsn);
                _oemNorm.AddRange(oem);
                _descNorm.AddRange(desc);
            }
            _ready = true;
        }
        catch (Exception ex)
        {
            _lastError = ex.Message;
            _ready = false;
            if (!async) throw;
        }
        finally { _loaded.Set(); }
    }

    // ---------- queries ----------

    private static bool RowMatches(int i, string nsnPat, bool nsnActive, string oemPat, bool oemActive, string[] tokens, bool descActive)
    {
        if (nsnActive && !Regex.IsMatch(_nsnDigits[i], nsnPat)) return false;
        if (oemActive)
        {
            string o = _oemNorm[i];
            if (o.Length == 0 || !Regex.IsMatch(o, oemPat)) return false;
        }
        if (descActive)
        {
            string d = _descNorm[i];
            for (int t = 0; t < tokens.Length; t++) { if (d.IndexOf(tokens[t], StringComparison.Ordinal) < 0) return false; }
        }
        return true;
    }

    public static List<string[]> Search(string nsn, string oem, string desc, string bookFilter, string sectionFilter, int max, bool starMeansNoMatch)
    {
        if (!_ready) return null;
        bool noMatch = false, nsnActive = false, oemActive = false, descActive = false;
        string nsnPat = "", oemPat = "";
        string[] tokens = new string[0];
        if (!string.IsNullOrEmpty(nsn))
        {
            string cleaned = Regex.Replace(nsn, "[^0-9*]", "");
            if (cleaned.Length == 0) { if (starMeansNoMatch) noMatch = true; }
            else if (starMeansNoMatch && cleaned == "*") noMatch = true;
            else { nsnPat = Regex.Escape(cleaned).Replace("\\*", ".*"); nsnActive = true; }
        }
        if (!string.IsNullOrEmpty(oem))
        {
            string cleaned = Regex.Replace(oem, "[^A-Za-z0-9*]", "").ToUpperInvariant();
            if (cleaned.Length == 0 || cleaned == "*") noMatch = true;
            else { oemPat = Regex.Escape(cleaned).Replace("\\*", ".*"); oemActive = true; }
        }
        if (!string.IsNullOrEmpty(desc))
        {
            string low = Regex.Replace(desc, "[^A-Za-z0-9]", " ").ToLowerInvariant();
            string[] parts = low.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length > 0) { tokens = parts; descActive = true; }
        }
        List<string[]> outRows = new List<string[]>();
        if (noMatch) return outRows;

        bool filterBook = !string.IsNullOrEmpty(bookFilter) && bookFilter != "(All Books)";
        bool filterSec = !string.IsNullOrEmpty(sectionFilter) && sectionFilter != "(All Sections)";
        int n = _rows.Count;
        for (int i = 0; i < n; i++)
        {
            string[] r = _rows[i];
            if (filterBook && !string.Equals(r[C_BOOK], bookFilter, StringComparison.OrdinalIgnoreCase)) continue;
            if (filterSec && !string.Equals(r[C_SECKEY], sectionFilter, StringComparison.OrdinalIgnoreCase)) continue;
            if (!RowMatches(i, nsnPat, nsnActive, oemPat, oemActive, tokens, descActive)) continue;
            outRows.Add(r);
            if (max > 0 && outRows.Count >= max) break;
        }
        return outRows;
    }

    public static List<string[]> FindUsage(string partNumber, string oemNumber, int max)
    {
        if (!_ready) return null;
        string a = (partNumber ?? "").Trim(), b = (oemNumber ?? "").Trim();
        List<string[]> outRows = new List<string[]>();
        if (a.Length == 0 && b.Length == 0) return outRows;
        int n = _rows.Count;
        for (int i = 0; i < n; i++)
        {
            string[] r = _rows[i];
            string stock = (r[C_STOCK] ?? "").Trim(), part = (r[C_PART] ?? "").Trim();
            bool hit = false;
            if (a.Length > 0 && (string.Equals(stock, a, StringComparison.OrdinalIgnoreCase) || string.Equals(part, a, StringComparison.OrdinalIgnoreCase))) hit = true;
            if (!hit && b.Length > 0 && (string.Equals(stock, b, StringComparison.OrdinalIgnoreCase) || string.Equals(part, b, StringComparison.OrdinalIgnoreCase))) hit = true;
            if (!hit) continue;
            outRows.Add(r);
            if (max > 0 && outRows.Count >= max) break;
        }
        return outRows;
    }

    // ---------- helpers ----------

    private static string Tsv(string s)
    {
        if (s == null) return "";
        return s.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ').Trim();
    }

    private static string Cell(string[] row, int idx)
    {
        if (idx < 0 || row == null || idx >= row.Length) return "";
        return Tsv(row[idx]);
    }

    private static int FindCol(string[] header, string name)
    {
        for (int i = 0; i < header.Length; i++)
        {
            if (string.Equals((header[i] ?? "").Trim().Trim('"').Trim(), name, StringComparison.OrdinalIgnoreCase)) return i;
        }
        return -1;
    }

    private static List<string[]> ReadCsv(string path)
    {
        List<string[]> rows = new List<string[]>();
        string text;
        using (StreamReader sr = new StreamReader(path, Encoding.Default, true))
        {
            text = sr.ReadToEnd();
        }
        int i = 0, n = text.Length;
        List<string> fields = new List<string>();
        StringBuilder cur = new StringBuilder();
        bool inQ = false;
        while (i < n)
        {
            char c = text[i];
            if (inQ)
            {
                if (c == '"')
                {
                    if (i + 1 < n && text[i + 1] == '"') { cur.Append('"'); i += 2; continue; }
                    inQ = false; i++; continue;
                }
                cur.Append(c); i++; continue;
            }
            if (c == '"') { inQ = true; i++; continue; }
            if (c == ',') { fields.Add(cur.ToString()); cur.Length = 0; i++; continue; }
            if (c == '\r' || c == '\n')
            {
                if (c == '\r' && i + 1 < n && text[i + 1] == '\n') { i++; }
                fields.Add(cur.ToString()); cur.Length = 0;
                rows.Add(fields.ToArray()); fields.Clear();
                i++;
                continue;
            }
            cur.Append(c); i++;
        }
        if (cur.Length > 0 || fields.Count > 0) { fields.Add(cur.ToString()); rows.Add(fields.ToArray()); }
        return rows;
    }
}

"@ -ErrorAction SilentlyContinue

Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

// PmRoomEngine — compiled Parts Room search (local + Same Day).
//
// PowerShell loaded 43,684 rows (local + 3 same-day sites) and called
// Add-Member three times per row: ~22 s on the first search of a session.
// This class parses the CSVs, caches match keys and scans in C# (~10 ms).
//
// Result row columns (string[13]):
//   0 Kind ("Availability"|"SameDay")  1 Part (NSN)  2 Description  3 QTY
//   4 13 Period Usage  5 Location  6 OEM 1  7 OEM 2  8 OEM 3
//   9 Changed Part (NSN)  10 SiteName  11 Source  12 InStock ("1"/"0")
public class PmRoomEngine
{
    private static readonly object _sync = new object();
    private static readonly List<string[]> _rows = new List<string[]>();
    private static readonly List<string> _nsn = new List<string>();
    private static readonly List<string> _oem1 = new List<string>();
    private static readonly List<string> _oem2 = new List<string>();
    private static readonly List<string> _oem3 = new List<string>();
    private static readonly List<string> _desc = new List<string>();
    private static readonly List<string> _chg = new List<string>();
    private static volatile bool _ready = false;
    private static volatile int _filesDone = 0;
    private static volatile int _filesTotal = 0;
    private static volatile string _lastError = "";
    private static readonly ManualResetEvent _loaded = new ManualResetEvent(false);

    public static bool IsReady { get { return _ready; } }
    public static int FilesDone { get { return _filesDone; } }
    public static int FilesTotal { get { return _filesTotal; } }
    public static int RowCount { get { lock (_sync) { return _rows.Count; } } }
    public static string LastError { get { return _lastError; } }

    public static bool WaitReady(int timeoutMs)
    {
        if (_filesTotal == 0) return false;   // warm-up was never started
        try { _loaded.WaitOne(timeoutMs); } catch { }
        return _ready;
    }

    public static void StartWarm(string[] csvPaths, string[] siteNames, bool[] sameDay)
    {
        if (csvPaths == null || csvPaths.Length == 0) { _ready = false; _filesTotal = 0; return; }
        _loaded.Reset();
        lock (_sync) { ClearLists(); _filesDone = 0; _filesTotal = csvPaths.Length; _ready = false; _lastError = ""; }
        Thread t = new Thread(delegate() { LoadCore(csvPaths, siteNames, sameDay, true); });
        t.IsBackground = true;
        t.Priority = ThreadPriority.BelowNormal;
        t.Start();
    }

    public static void LoadNow(string[] csvPaths, string[] siteNames, bool[] sameDay)
    {
        if (csvPaths == null || csvPaths.Length == 0) { _ready = true; _filesTotal = 0; return; }
        _loaded.Reset();
        lock (_sync) { ClearLists(); _filesDone = 0; _filesTotal = csvPaths.Length; _ready = false; }
        LoadCore(csvPaths, siteNames, sameDay, false);
    }

    private static void ClearLists()
    {
        _rows.Clear(); _nsn.Clear(); _oem1.Clear(); _oem2.Clear(); _oem3.Clear(); _desc.Clear(); _chg.Clear();
    }

    private static void LoadCore(string[] csvPaths, string[] siteNames, bool[] sameDay, bool async)
    {
        try
        {
            List<string[]> rows = new List<string[]>();
            List<string> nsn = new List<string>(), o1 = new List<string>(), o2 = new List<string>(), o3 = new List<string>(), desc = new List<string>(), chg = new List<string>();
            for (int f = 0; f < csvPaths.Length; f++)
            {
                string path = csvPaths[f];
                string site = (siteNames != null && f < siteNames.Length) ? (siteNames[f] ?? "") : "";
                bool same = sameDay != null && f < sameDay.Length && sameDay[f];
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                {
                    List<string[]> csv = ReadCsv(path);
                    if (csv.Count > 1)
                    {
                        string[] h = csv[0];
                        int iNsn = Col(h, "Part (NSN)"), iDesc = Col(h, "Description"), iQty = Col(h, "QTY"),
                            iUsage = Col(h, "13 Period Usage"), iLoc = Col(h, "Location"),
                            iO1 = Col(h, "OEM 1"), iO2 = Col(h, "OEM 2"), iO3 = Col(h, "OEM 3"),
                            iChg = Col(h, "Changed Part (NSN)");
                        for (int r = 1; r < csv.Count; r++)
                        {
                            string[] c = csv[r];
                            if (c == null || c.Length == 0) continue;
                            string[] row = new string[13];
                            row[0] = same ? "SameDay" : "Availability";
                            row[1] = Cell(c, iNsn);
                            row[2] = Cell(c, iDesc);
                            row[3] = Cell(c, iQty);
                            row[4] = Cell(c, iUsage);
                            row[5] = Cell(c, iLoc);
                            row[6] = Cell(c, iO1);
                            row[7] = Cell(c, iO2);
                            row[8] = Cell(c, iO3);
                            row[9] = Cell(c, iChg);
                            row[10] = site;
                            row[11] = same ? (site + " (Same Day)") : "Local Parts Room";
                            int q = 0;
                            int.TryParse(row[3], out q);
                            row[12] = q > 0 ? "1" : "0";
                            rows.Add(row);
                            nsn.Add(Regex.Replace(row[1], "[^0-9]", ""));
                            o1.Add(NormOem(row[6])); o2.Add(NormOem(row[7])); o3.Add(NormOem(row[8]));
                            desc.Add(" " + Regex.Replace(row[2], "[^A-Za-z0-9]", " ").ToLowerInvariant() + " ");
                            chg.Add(Regex.Replace(row[9], "[^0-9]", ""));
                        }
                    }
                }
                _filesDone = f + 1;
            }
            lock (_sync)
            {
                _rows.AddRange(rows); _nsn.AddRange(nsn); _oem1.AddRange(o1); _oem2.AddRange(o2); _oem3.AddRange(o3); _desc.AddRange(desc); _chg.AddRange(chg);
            }
            _ready = true;
        }
        catch (Exception ex)
        {
            _lastError = ex.Message;
            _ready = false;
            if (!async) throw;
        }
        finally { _loaded.Set(); }
    }

    private static string NormOem(string s)
    {
        if (s == null) return "";
        return Regex.Replace(s, "[^A-Za-z0-9]", "").ToUpperInvariant();
    }

    // Mirrors PmPartMatcher.Matches(NSN, OEMs, Description) for one row.
    // testChanged=true replays the "Changed Part (NSN)" probe, where the PS
    // caller passes an empty OEM list (so an OEM-filtered query cannot match).
    private static bool RowMatches(int i, string nsnPat, bool nsnActive, string oemPat, bool oemActive, string[] tokens, bool descActive, bool testChanged)
    {
        if (nsnActive && !Regex.IsMatch(testChanged ? _chg[i] : _nsn[i], nsnPat)) return false;
        if (oemActive)
        {
            if (testChanged) return false;
            string a = _oem1[i], b = _oem2[i], c = _oem3[i];
            bool ok = (a.Length > 0 && Regex.IsMatch(a, oemPat)) || (b.Length > 0 && Regex.IsMatch(b, oemPat)) || (c.Length > 0 && Regex.IsMatch(c, oemPat));
            if (!ok) return false;
        }
        if (descActive)
        {
            string d = _desc[i];
            for (int t = 0; t < tokens.Length; t++) { if (d.IndexOf(tokens[t], StringComparison.Ordinal) < 0) return false; }
        }
        return true;
    }

    public static List<string[]> Search(string nsn, string oem, string desc, bool includeZero, int max)
    {
        if (!_ready) return null;
        bool noMatch = false, nsnActive = false, oemActive = false, descActive = false;
        string nsnPat = "", oemPat = "";
        string[] tokens = new string[0];
        if (!string.IsNullOrEmpty(nsn))
        {
            string cleaned = Regex.Replace(nsn, "[^0-9*]", "");
            if (cleaned.Length > 0) { nsnPat = Regex.Escape(cleaned).Replace("\\*", ".*"); nsnActive = true; }
        }
        if (!string.IsNullOrEmpty(oem))
        {
            string cleaned = Regex.Replace(oem, "[^A-Za-z0-9*]", "").ToUpperInvariant();
            if (cleaned.Length == 0 || cleaned == "*") noMatch = true;
            else { oemPat = Regex.Escape(cleaned).Replace("\\*", ".*"); oemActive = true; }
        }
        if (!string.IsNullOrEmpty(desc))
        {
            string low = Regex.Replace(desc, "[^A-Za-z0-9]", " ").ToLowerInvariant();
            string[] parts = low.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length > 0) { tokens = parts; descActive = true; }
        }
        List<string[]> outRows = new List<string[]>();
        if (noMatch) return outRows;

        int n = _rows.Count;
        for (int i = 0; i < n; i++)
        {
            string[] r = _rows[i];
            if (!includeZero && r[12] != "1") continue;
            bool ok = RowMatches(i, nsnPat, nsnActive, oemPat, oemActive, tokens, descActive, false);
            if (!ok && _chg[i].Length > 0) ok = RowMatches(i, nsnPat, nsnActive, oemPat, oemActive, tokens, descActive, true);
            if (!ok) continue;
            outRows.Add(r);
            if (max > 0 && outRows.Count >= max) break;
        }
        return outRows;
    }

    // ---------- helpers ----------

    private static string Cell(string[] row, int idx)
    {
        if (idx < 0 || row == null || idx >= row.Length) return "";
        return (row[idx] ?? "").Trim();
    }

    private static int Col(string[] header, string name)
    {
        for (int i = 0; i < header.Length; i++)
        {
            if (string.Equals((header[i] ?? "").Trim().Trim('"').Trim(), name, StringComparison.OrdinalIgnoreCase)) return i;
        }
        return -1;
    }

    private static List<string[]> ReadCsv(string path)
    {
        List<string[]> rows = new List<string[]>();
        string text;
        using (StreamReader sr = new StreamReader(path, Encoding.Default, true)) { text = sr.ReadToEnd(); }
        int i = 0, n = text.Length;
        List<string> fields = new List<string>();
        StringBuilder cur = new StringBuilder();
        bool inQ = false;
        while (i < n)
        {
            char c = text[i];
            if (inQ)
            {
                if (c == '"')
                {
                    if (i + 1 < n && text[i + 1] == '"') { cur.Append('"'); i += 2; continue; }
                    inQ = false; i++; continue;
                }
                cur.Append(c); i++; continue;
            }
            if (c == '"') { inQ = true; i++; continue; }
            if (c == ',') { fields.Add(cur.ToString()); cur.Length = 0; i++; continue; }
            if (c == '\r' || c == '\n')
            {
                if (c == '\r' && i + 1 < n && text[i + 1] == '\n') { i++; }
                fields.Add(cur.ToString()); cur.Length = 0;
                rows.Add(fields.ToArray()); fields.Clear();
                i++;
                continue;
            }
            cur.Append(c); i++;
        }
        if (cur.Length > 0 || fields.Count > 0) { fields.Add(cur.ToString()); rows.Add(fields.ToArray()); }
        return rows;
    }
}

"@ -ErrorAction SilentlyContinue

function Set-ThemeWindowChrome {
    # Colors the title bar, window frame, and (via immersive dark mode) the
    # native scrollbars for one top-level window.
    param($Form)

    if ($null -eq $Form -or -not ($Form -is [System.Windows.Forms.Form])) { return }
    try {
        if (-not $Form.IsHandleCreated) { return }
    } catch { return }

    $hwnd = $Form.Handle
    try {
        if ($script:theme -eq 'Dark') {
            # Immersive dark mode: darkens the title bar, frame, AND scrollbars.
            $v = 1
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 20, [ref]$v, 4)   # 20H1+
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 19, [ref]$v, 4)   # pre-20H1
            # Windows 11 caption/border/text colors (ignored on older builds)
            $cap = [uint32]0x00262626   # COLORREF (BGR) dark charcoal
            $brd = [uint32]0x00101010
            $txt = [uint32]0x00E8E8E8
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 35, [ref]$cap, 4)
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 34, [ref]$brd, 4)
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 36, [ref]$txt, 4)
        }
        elseif ($script:theme -eq 'Postal') {
            $v = 0
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 20, [ref]$v, 4)
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 19, [ref]$v, 4)
            # Postal-blue caption + frame with white text (Windows 11)
            $cap = [uint32]0x00874B00   # BGR of RGB(0, 75, 135)
            $brd = [uint32]0x003E6FA9
            $txt = [uint32]0x00FFFFFF
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 35, [ref]$cap, 4)
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 34, [ref]$brd, 4)
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 36, [ref]$txt, 4)
        }
        else {
            # Default: back to the standard light chrome.
            $v = 0
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 20, [ref]$v, 4)
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 19, [ref]$v, 4)
            $cap = [uint32]0x00FFFFFF
            $brd = [uint32]0x00FFFFFF
            $txt = [uint32]0x00000000
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 35, [ref]$cap, 4)
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 34, [ref]$brd, 4)
            [void][ThemeNative]::DwmSetWindowAttribute($hwnd, 36, [ref]$txt, 4)
        }
    } catch { }
}

function Set-ThemedControlColors {
    # Themes ONE control (BackColor, ForeColor, button hover shades, progress
    # bar surfaces), translating from its stored design-time colors so themes
    # can be switched back and forth without compounding.
    param($c)

    if ($null -eq $c) { return }

    $isBar = $false
    try { $isBar = ($c -is [ModernProgressBar]) } catch { $isBar = $false }

    # Capture the control's original (design-time) colors on first sight.
    if (-not $script:themeBase.ContainsKey($c)) {
        $track  = if ($isBar) { $c.TrackColor }    else { [System.Drawing.Color]::Empty }
        $start  = if ($isBar) { $c.BarColorStart } else { [System.Drawing.Color]::Empty }
        $end    = if ($isBar) { $c.BarColorEnd }   else { [System.Drawing.Color]::Empty }
        $script:themeBase[$c] = [PSCustomObject]@{
            Back = $c.BackColor; Fore = $c.ForeColor
            Track = $track; BarStart = $start; BarEnd = $end
        }
    }
    $orig = $script:themeBase[$c]

    $mapBack = $script:themeBackMaps[$script:theme]
    $mapFore = $script:themeForeMaps[$script:theme]

    # BackColor: themed value when the design color has a mapping, otherwise
    # the original (this also restores the Default look).
    try {
        $nb = if ($mapBack) { Get-ThemeMappedColor -Color $orig.Back -Map $mapBack } else { $null }
        if ($null -eq $nb) { $nb = $orig.Back }
        if ($c.BackColor.ToArgb() -ne $nb.ToArgb()) { $c.BackColor = $nb }
    } catch { }
    try {
        $nf = if ($mapFore) { Get-ThemeMappedColor -Color $orig.Fore -Map $mapFore } else { $null }
        if ($null -eq $nf) { $nf = $orig.Fore }
        if ($c.ForeColor.ToArgb() -ne $nf.ToArgb()) { $c.ForeColor = $nf }
    } catch { }

    # Buttons: re-derive hover/pressed shades from the themed base color,
    # exactly like New-Button does.
    if ($c -is [System.Windows.Forms.ButtonBase]) {
        try {
            $b = $c.BackColor
            $c.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(
                [Math]::Min(255, $b.R + 25), [Math]::Min(255, $b.G + 25), [Math]::Min(255, $b.B + 25))
            $c.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(
                [Math]::Max(0, $b.R - 25), [Math]::Max(0, $b.G - 25), [Math]::Max(0, $b.B - 25))
        } catch { }
    }

    # Custom progress bar surfaces
    if ($isBar) {
        try {
            $nt = if ($mapBack) { Get-ThemeMappedColor -Color $orig.Track -Map $mapBack } else { $null }
            if ($null -eq $nt) { $nt = $orig.Track }
            if ($c.TrackColor.ToArgb() -ne $nt.ToArgb()) { $c.TrackColor = $nt }
            $ns = if ($mapBack) { Get-ThemeMappedColor -Color $orig.BarStart -Map $mapBack } else { $null }
            if ($null -eq $ns) { $ns = $orig.BarStart }
            if ($c.BarColorStart.ToArgb() -ne $ns.ToArgb()) { $c.BarColorStart = $ns }
            $ne = if ($mapBack) { Get-ThemeMappedColor -Color $orig.BarEnd -Map $mapBack } else { $null }
            if ($null -eq $ne) { $ne = $orig.BarEnd }
            if ($c.BarColorEnd.ToArgb() -ne $ne.ToArgb()) { $c.BarColorEnd = $ne }
        } catch { }
    }

    # Tab strips and ListView headers/rows are OS-drawn; switch them to
    # owner-draw in themed modes so they follow the theme as well.
    if ($c -is [System.Windows.Forms.TabControl]) {
        try {
            if ($script:theme -eq 'Default') {
                if ($c.DrawMode -ne [System.Windows.Forms.TabDrawMode]::Normal) {
                    $c.DrawMode = [System.Windows.Forms.TabDrawMode]::Normal
                }
            } else {
                if ($c.DrawMode -ne [System.Windows.Forms.TabDrawMode]::OwnerDrawFixed) {
                    $c.DrawMode = [System.Windows.Forms.TabDrawMode]::OwnerDrawFixed
                    $c.ItemSize = New-Object System.Drawing.Size(112, [Math]::Max(24, $c.Font.Height + 14))
                }
                if (-not $script:themeBase[$c].TabWired) {
                    $c.Add_DrawItem($script:themeTabDraw)
                    $c.Add_Paint($script:themeTabPaint)
                    # Add-Member -Force: plain property assignment on a new
                    # member fails in PS 5.1 for objects held in hashtables.
                    $script:themeBase[$c] | Add-Member -NotePropertyName 'TabWired' -NotePropertyValue $true -Force
                }
            }
        } catch { }
    }
    if ($c -is [System.Windows.Forms.ListView]) {
        try {
            $want = ($script:theme -ne 'Default')
            if ($c.OwnerDraw -ne $want) { $c.OwnerDraw = $want }
            if ($want -and -not $script:themeBase[$c].LvWired) {
                $c.Add_DrawColumnHeader($script:themeLvHeaderDraw)
                $c.Add_DrawItem($script:themeLvItemDraw)
                $c.Add_DrawSubItem($script:themeLvSubItemDraw)
                $script:themeBase[$c] | Add-Member -NotePropertyName 'LvWired' -NotePropertyValue $true -Force
            }
        } catch { }
    }
}

function Apply-ThemeControlTree {
    param($Collection)

    foreach ($c in @($Collection)) {
        if ($null -eq $c) { continue }
        if ($c -is [System.Windows.Forms.Form]) { continue }

        Set-ThemedControlColors -c $c

        if ($c -is [System.Windows.Forms.TabControl]) {
            foreach ($page in @($c.TabPages)) {
                Set-ThemedControlColors -c $page   # theme the tab page surface itself
                Apply-ThemeControlTree -Collection $page.Controls
            }
        }
        elseif ($c.Controls -and $c.Controls.Count -gt 0) {
            Apply-ThemeControlTree -Collection $c.Controls
        }
    }
}

function Apply-UiTheme {
    param($Root = $null)

    if ($null -eq $Root) {
        if ($script:responsiveLayout -and $null -ne $script:responsiveLayout.Form) {
            $Root = $script:responsiveLayout.Form
        }
    }
    if ($null -eq $Root -or $Root.IsDisposed) { return }
    Set-ThemedControlColors -c $Root   # theme the window itself too
    Apply-ThemeControlTree -Collection $Root.Controls

    # Native chrome (title bar / frame / scrollbars) for top-level windows.
    if ($Root -is [System.Windows.Forms.Form]) {
        try {
            # Capture the function as a CommandInfo local BEFORE the closure.
            # Inside .GetNewClosure() the $script: scope is empty, so a bare
            # call to Set-ThemeWindowChrome would not resolve at fire time.
            $chromeFn = Get-Command -Name Set-ThemeWindowChrome -CommandType Function -ErrorAction SilentlyContinue

            if (-not $script:themeBase[$Root].ChromeWired) {
                $Root.Add_HandleCreated({
                    param($sender, $e)
                    try {
                        if ($null -ne $chromeFn) { & $chromeFn -Form $sender }
                    } catch { }
                }.GetNewClosure())
                $script:themeBase[$Root] | Add-Member -NotePropertyName 'ChromeWired' -NotePropertyValue $true -Force
            }
            Set-ThemeWindowChrome -Form $Root
        } catch { }
    }

    try { $Root.Refresh() } catch { }
    Write-Log "Theme applied: $script:theme"
}

function Set-UiTheme {
    # DELETED — themes are now build-time constants (see the BUILD-TIME
    # THEME CONSTANT block).  The live theme picker was removed because
    # re-theming a running WinForms window in PowerShell is too slow;
    # run the themed script copy (UI-Script-Dark.ps1 / UI-Script-Postal.ps1)
    # instead.
    param([string]$Name)
    throw "Runtime theme switching is not supported. Run the themed script build instead."
}

################################################################################
#                            Core Utilities                                    #
################################################################################

$script:configPath = Join-Path $PSScriptRoot 'PartsMgmt\Config.json'

#UI Log
# Buffered: the old Write-Log opened and appended UI.log on EVERY call, which
# made hot loops (row-by-row HTML parsing, section merging) spend most of
# their time on disk I/O.  Lines are now queued in memory and flushed in
# batches; Flush-PmLog is also called at the end of the script and whenever
# an error path wants the log up to date.  Encoding stays Unicode (UTF-16LE)
# to match the historical UI.log files written by Out-File -Append.
$script:pmLogBuffer = New-Object System.Collections.ArrayList

function Flush-PmLog {
    if (-not $script:pmLogBuffer -or $script:pmLogBuffer.Count -eq 0) { return }
    $text = ($script:pmLogBuffer -join "`r`n") + "`r`n"
    $script:pmLogBuffer.Clear()
    # Add-Content resolves "UI.log" through the PowerShell location provider,
    # exactly like the original Out-File did (a bare .NET StreamWriter would
    # use the process CWD, which can differ from the PS location).
    try { Add-Content -Path "UI.log" -Value $text -Encoding Unicode } catch { }
}

function Write-Log {
    param([string]$message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Write-Host "$timestamp - $message"
    [void]$script:pmLogBuffer.Add("$timestamp - $message")
    if ($script:pmLogBuffer.Count -ge 25) { Flush-PmLog }
}

# Writes the config object (or $script:config by default) back to Config.json.
# Replaces the ~10 identical ConvertTo-Json | Set-Content blocks.
function Save-PmConfig {
    param($Cfg = $null, [int]$Depth = 12)
    if ($null -eq $Cfg) { $Cfg = $script:config }
    if ($null -eq $Cfg) { throw "Save-PmConfig: no config object to save." }
    $json = $Cfg | ConvertTo-Json -Depth $Depth
    $json | Set-Content -Path $script:configPath -Encoding UTF8
    Write-Log "Save-PmConfig: wrote $($json.Length) chars to $script:configPath"
}

function Initialize-PmErrorLogging {
    # Routes otherwise-silent failures (event-handler exceptions, unhandled
    # exceptions) into UI.log with full detail, so a crash leaves evidence
    # instead of vanishing.
    if ($script:pmErrorHooksInstalled) { return }
    $script:pmErrorHooksInstalled = $true

    try {
        [System.Windows.Forms.Application]::add_ThreadException({
            param($sender, $e)
            try {
                $ex = $e.Exception
                Write-Log "UNHANDLED UI EXCEPTION: $($ex.GetType().FullName): $($ex.Message)"
                if ($ex.InnerException) { Write-Log "  inner: $($ex.InnerException.GetType().FullName): $($ex.InnerException.Message)" }
                Write-Log "  stack: $($ex.StackTrace)"
                Flush-PmLog
                [System.Windows.Forms.MessageBox]::Show(
                    "An unexpected error occurred:`r`n$($ex.Message)`r`n`r`nDetails were written to UI.log.",
                    "Parts Management", "OK", "Error")
            } catch { }
        })
    } catch { Write-Log "Initialize-PmErrorLogging: could not hook ThreadException: $($_.Exception.Message)" }

    try {
        [AppDomain]::CurrentDomain.add_UnhandledException({
            param($sender, $e)
            try {
                $ex = $e.ExceptionObject
                Write-Log "UNHANDLED EXCEPTION: $($ex.GetType().FullName): $($ex.Message)"
                Write-Log "  stack: $($ex.StackTrace)"
                Flush-PmLog
            } catch { }
        })
    } catch { }
}

function Write-PmDiagnostics {
    # Dumps an environment + data snapshot into UI.log.  Used by the
    # "Diagnostics" button so a support log contains everything needed to
    # diagnose path/data problems.
    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    Write-Log "===== DIAGNOSTICS $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') ====="
    Write-Log "PowerShell: $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition)); OS: $([System.Environment]::OSVersion.VersionString)"
    Write-Log "Script: $PSCommandPath ; theme: $script:theme"
    Write-Log "User: $env:USERNAME @ $env:COMPUTERNAME ; CWD: $((Get-Location).Path)"
    $logPath = Join-Path ((Get-Location).Path) 'UI.log'
    Write-Log "Log file: $logPath exists=$(Test-Path $logPath)"
    if ($null -eq $cfg) { Write-Log "Config: NOT LOADED"; Flush-PmLog; return }

    foreach ($p in @(
        @{ N = 'Root';        V = "$($cfg.RootDirectory)" },
        @{ N = 'PartsRoom';   V = "$($cfg.PartsRoomDirectory)" },
        @{ N = 'PartsBooks';  V = "$($cfg.PartsBooksDirectory)" },
        @{ N = 'DropdownCsvs';V = "$($cfg.DropdownCsvsDirectory)" })) {
        Write-Log ("Path {0}: '{1}' exists={2}" -f $p.N, $p.V, (Test-Path $p.V))
    }
    if ($cfg.Books) {
        $total = 0; $ok = 0
        foreach ($bp in $cfg.Books.PSObject.Properties) {
            $total++
            $bd = Get-PmBookDirectory -BookName $bp.Name -VolumesToUrlCsvPath $bp.Value.VolumesToUrlCsvPath -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"
            $has = Test-Path (Join-Path $bd 'CombinedSections')
            if ($has) { $ok++ }
            $sec = @(Get-ChildItem (Join-Path $bd 'CombinedSections') -Filter 'Section *.csv' -File -ErrorAction SilentlyContinue).Count
            Write-Log ("Book '{0}': dir='{1}' combinedSections={2} sections={3}" -f $bp.Name, $bd, $has, $sec)
        }
        Write-Log "Books: total=$total withData=$ok"
    }
    $prCsv = @(Get-ChildItem -Path "$($cfg.PartsRoomDirectory)" -Filter '*.csv' -File -ErrorAction SilentlyContinue)
    Write-Log "Parts Room CSVs: $($prCsv.Count) -> $(($prCsv | ForEach-Object { "$($_.Name) ($([Math]::Round($_.Length/1KB)) KB)" }) -join '; ')"
    Write-Log "eDAC URL configured: $(-not [string]::IsNullOrWhiteSpace("$($cfg.WorkTracking.eDacUrl)"))"
    Write-Log "eMARS: origin='$($cfg.WorkTracking.EmarsOrigin)' site='$($cfg.WorkTracking.EmarsSite)' subsite='$($cfg.WorkTracking.EmarsSubsite)' user='$($cfg.WorkTracking.EmarsUser)'"
    Write-Log "Jobs: $(@(Get-Jobs).Count) ; Breaks: $(@(Get-Breaks).Count) ; Historian: $(@(Get-HistorianEvents).Count)"
    $wsDir = "$($cfg.WorkTracking.WeeklyWorksheetsDirectory)"
    Write-Log "Worksheet dir: '$wsDir' exists=$(Test-Path $wsDir) files=$(@(Get-ChildItem $wsDir -Filter '*.json' -File -ErrorAction SilentlyContinue).Count)"
    $pmDir = "$($cfg.WorkTracking.PmChecklistsDirectory)"
    Write-Log "PM archive dir: '$pmDir' exists=$(Test-Path $pmDir) json=$(@(Get-ChildItem $pmDir -Filter '*.json' -File -ErrorAction SilentlyContinue).Count)"
    Write-Log "===== END DIAGNOSTICS ====="
    Flush-PmLog
}

# HTML DOM helpers — one implementation of the COM HTMLFile load with the
# IHTMLDocument2_write / raw-write fallback that was copy-pasted into four
# parsers, plus the matching cleanup.
function New-PmHtmlDoc {
    param([string]$Content)
    if ([string]::IsNullOrWhiteSpace($Content)) { throw "New-PmHtmlDoc: empty HTML content." }
    $doc = New-Object -ComObject "HTMLFile"
    try {
        $doc.IHTMLDocument2_write($Content)
    } catch {
        $bytes = [System.Text.Encoding]::Unicode.GetBytes($Content)
        $doc.write($bytes)
    }
    return $doc
}

function Remove-PmHtmlDoc {
    param($Doc)
    if ($null -eq $Doc) { return }
    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Doc) | Out-Null } catch { }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# Resolves the on-disk folder for a parts book from its config entry
# (Volumes-to-URL.csv location wins; otherwise <PartsBooksDirectory>\<name>).
# This derivation was copy-pasted in six places.
function Get-PmBookDirectory {
    param([string]$BookName, [string]$VolumesToUrlCsvPath = '', [string]$PartsBooksDirectory = '')
    if ($VolumesToUrlCsvPath) { return (Split-Path -Path $VolumesToUrlCsvPath -Parent) }
    if ([string]::IsNullOrWhiteSpace($PartsBooksDirectory)) {
        $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
        $PartsBooksDirectory = if ($cfg) { "$($cfg.PartsBooksDirectory)" } else { '' }
    }
    return (Join-Path $PartsBooksDirectory $BookName)
}

# Normalized view of Dropdown CSVs\Sites.csv: the rows plus the resolved
# Site-ID / Full-Name column names (some machines have different headers).
function Get-PmSitesCsv {
    $out = @{ Rows = @(); SiteIdColumn = 'Site ID'; FullNameColumn = 'Full Name'; Path = '' }
    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    if (-not $cfg) { return $out }
    $path = Join-Path $cfg.DropdownCsvsDirectory 'Sites.csv'
    $out.Path = $path
    if (-not (Test-Path $path)) { return $out }
    try {
        $rows = @(Import-Csv -Path $path)
        $out.Rows = $rows
        if ($rows.Count -gt 0) {
            $names = @($rows[0].PSObject.Properties.Name)
            if ($names -notcontains 'Site ID')  { if ($names.Count -ge 1) { $out.SiteIdColumn = $names[0] } }
            if ($names -notcontains 'Full Name'){ if ($names.Count -ge 2) { $out.FullNameColumn = $names[1] } }
        }
    } catch {
        Write-Log "Get-PmSitesCsv: read failed — $($_.Exception.Message)"
    }
    return $out
}

# ============================================================
# Automatic retrieval helpers (Sites + Parts Volumes)
# ============================================================
#
# Both the eMARS sites-criteria page and the MTSC parts-search page
# expose their dropdown data either inline (<select> in the served
# HTML) or via a lazy AJAX call.  These helpers fetch the page,
# look for the inline case, and if that fails scan the page's JS for
# candidate AJAX endpoints and try them in turn.

function Invoke-PmHttpGet {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Url,
        [int]$TimeoutSec = 30,
        [switch]$UseDefaultCredentials
    )

    $params = @{
        Uri             = $Url
        UseBasicParsing = $true
        TimeoutSec      = $TimeoutSec
    }
    if ($UseDefaultCredentials) { $params.UseDefaultCredentials = $true }

    Write-Log "Invoke-PmHttpGet: GET $Url"
    try {
        $resp = Invoke-WebRequest @params
    } catch {
        Write-Log "Invoke-PmHttpGet: FAILED $Url — $($_.Exception.Message)"
        throw
    }
    Write-Log "Invoke-PmHttpGet: $($resp.StatusCode) — $($resp.Content.Length) char(s)"
    return $resp.Content
}

function Invoke-PmHttpPost {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Url,
        [Parameter(Mandatory)][hashtable]$Form,
        [int]$TimeoutSec = 30,
        [switch]$UseDefaultCredentials
    )

    $params = @{
        Uri             = $Url
        Method          = 'Post'
        Body            = $Form
        ContentType     = 'application/x-www-form-urlencoded'
        UseBasicParsing = $true
        TimeoutSec      = $TimeoutSec
    }
    if ($UseDefaultCredentials) { $params.UseDefaultCredentials = $true }

    Write-Log "Invoke-PmHttpPost: POST $Url"
    try {
        $resp = Invoke-WebRequest @params
    } catch {
        Write-Log "Invoke-PmHttpPost: FAILED $Url — $($_.Exception.Message)"
        throw
    }
    Write-Log "Invoke-PmHttpPost: $($resp.StatusCode) — $($resp.Content.Length) char(s)"
    return $resp.Content
}

function Resolve-RelativeUrl {
    param([string]$Base, [string]$Relative)
    if ([string]::IsNullOrWhiteSpace($Relative)) { return $null }

    $absUri = $null
    if ([System.Uri]::TryCreate($Relative, [System.UriKind]::Absolute, [ref]$absUri)) {
        return $absUri.AbsoluteUri
    }

    $baseUri = $null
    if ([System.Uri]::TryCreate($Base, [System.UriKind]::Absolute, [ref]$baseUri)) {
        $relUri = $null
        if ([System.Uri]::TryCreate($Relative, [System.UriKind]::Relative, [ref]$relUri)) {
            return ([System.Uri]::new($baseUri, $relUri)).AbsoluteUri
        }
    }
    return $Relative
}

function Save-DebugHtml {
    param([string]$Html, [string]$Tag)

    $dir = Join-Path $script:config.RootDirectory 'Debug Dumps'
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $safe = ($Tag -replace '[^\w\-]', '_')
    $path = Join-Path $dir ("$safe-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.html')
    [System.IO.File]::WriteAllText($path, $Html, (New-Object System.Text.UTF8Encoding($false)))
    Write-Log "Save-DebugHtml: wrote $path"
    return $path
}

function Find-SelectBlock {
    # Returns the outer HTML of the first <select> whose opening tag or
    # body matches any of $Hints.  Returns $null if none match.
    param([string]$Html, [string[]]$Hints = @())
    if ([string]::IsNullOrWhiteSpace($Html)) { return $null }

    $blocks = [regex]::Matches($Html, '(?is)<select\b[^>]*>.*?</select>')
    if ($blocks.Count -eq 0) { return $null }

    # Pass 1: match against the opening tag (select name= / id=)
    foreach ($b in $blocks) {
        $openTag = [regex]::Match($b.Value, '(?is)^<select\b[^>]*>').Value
        foreach ($h in $Hints) {
            if ($openTag -match [regex]::Escape($h)) { return $b.Value }
        }
    }
    # Pass 2: match against the whole block (option values etc.)
    foreach ($b in $blocks) {
        foreach ($h in $Hints) {
            if ($b.Value -match [regex]::Escape($h)) { return $b.Value }
        }
    }
    return $null
}

function Find-AjaxEndpoints {
    param([string]$Html, [string]$Keyword = '')

    $found = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($Html)) { return ,@() }

    $patterns = @(
        '\.(?:get|post|ajax)\s*\(\s*[''"](?<url>[^''"\s]{3,300})[''"]',
        '\burl\s*:\s*[''"](?<url>[^''"\s]{3,300})[''"]',
        '\bfetch\s*\(\s*[''"](?<url>[^''"\s]{3,300})[''"]',
        '\bopen\s*\(\s*[''"](?:GET|POST)[''"]\s*,\s*[''"](?<url>[^''"\s]{3,300})[''"]',
        '\.load\s*\(\s*[''"](?<url>[^''"\s]{3,300})[''"]'     # jQuery .load()
    )

    foreach ($p in $patterns) {
        foreach ($m in [regex]::Matches($Html, $p, 'IgnoreCase')) {
            $u = $m.Groups['url'].Value.Trim()
            if ($u.Length -lt 3) { continue }
            if ($Keyword -and ($u -notmatch [regex]::Escape($Keyword))) { continue }
            if (-not $found.Contains($u)) { [void]$found.Add($u) }
        }
    }
    return ,$found.ToArray()
}

function New-DefaultConfigObject {
    # Returns a fresh config object for the given root.
    param([string]$Root, [string]$ScriptsDir)

    if ([string]::IsNullOrWhiteSpace($Root))       { throw "Root is required." }
    if ([string]::IsNullOrWhiteSpace($ScriptsDir)) { $ScriptsDir = $PSScriptRoot }

    $dd  = Join-Path $Root 'Dropdown CSVs'
    $pr  = Join-Path $Root 'Parts Room'
    $pb  = Join-Path $Root 'Parts Books'
    $wt  = Join-Path $Root 'Work Tracking'

    return [ordered]@{
        RootDirectory         = $Root
        DropdownCsvsDirectory = $dd
        PartsRoomDirectory    = $pr
        PartsBooksDirectory   = $pb

        Books                 = @{}
        SameDayPartsRooms     = @()

        PrerequisiteFiles     = [ordered]@{
            Machines  = Join-Path $dd 'Machines.csv'
        }

        SupervisorEmail       = 'default@example.com'

        WorkTracking          = [ordered]@{
            JobsFile                   = 'Work Tracking/Jobs.json'
            HistorianFile              = 'Work Tracking/Historian.jsonl'
            WeeklyWorksheetsDirectory  = 'Work Tracking/Weekly Worksheets'
            PmChecklistsDirectory      = 'Work Tracking/PM Checklists'
            ReportsDirectory           = 'Work Tracking/Reports'
            eDacUrl                    = ''
            EmarsOrigin                = 'http://emarssu3.eng.usps.gov'
            EmarsUser                  = ''
            EmarsSite                  = ''
            EmarsSubsite               = '01'
            EmarsFacId                 = ''
            ReactiveToWorkOrderMinutes = 15
            TechnicianName             = ''
            WorkBudget                 = [ordered]@{
                DayLengthHours        = 8.5
                LunchMinutes          = 30
                WashupMinutes         = 15
                StartupMinutes        = 15
                PaidBreaksMinutes     = @(15, 15)
                EndOfDayWashupMinutes = 15
                PaperworkMinutes      = 15
                WorkTargetHours       = 6.5
            }
        }
    }
}

#Initialize the config
function Initialize-Config {
    if (Test-Path $configPath) {
        $config = Get-Content -Path $script:configPath | ConvertFrom-Json
        if (-not ($config.PSObject.Properties.Name -contains 'SameDayPartsRooms')) {
            $config | Add-Member -NotePropertyName 'SameDayPartsRooms' -NotePropertyValue @()
            Write-Log "Backfilled missing SameDayPartsRooms key."
        }
        if (-not ($config.PSObject.Properties.Name -contains 'Books')) {
            $config | Add-Member -NotePropertyName 'Books' -NotePropertyValue @{}
            Write-Log "Backfilled missing Books key."
        }
        if (-not ($config.PSObject.Properties.Name -contains 'WorkTracking')) {
            $defaults = New-DefaultConfigObject -Root $config.RootDirectory -ScriptsDir $PSScriptRoot
            $config | Add-Member -NotePropertyName 'WorkTracking' -NotePropertyValue $defaults.WorkTracking
            Write-Log "Backfilled missing WorkTracking key."
        }
        if ($config.WorkTracking) {
            $wtDefaults = (New-DefaultConfigObject -Root $config.RootDirectory -ScriptsDir $PSScriptRoot).WorkTracking
            foreach ($wtKey in @('EmarsOrigin', 'EmarsUser', 'EmarsSite', 'EmarsSubsite', 'EmarsFacId')) {
                if (-not ($config.WorkTracking.PSObject.Properties.Name -contains $wtKey)) {
                    $config.WorkTracking | Add-Member -NotePropertyName $wtKey -NotePropertyValue $wtDefaults.$wtKey
                    Write-Log "Backfilled missing WorkTracking.$wtKey key."
                }
            }
        }
        if (-not ($config.PSObject.Properties.Name -contains 'SupervisorEmail')) {
            $config | Add-Member -NotePropertyName 'SupervisorEmail' -NotePropertyValue 'default@example.com'
            Write-Log "Backfilled missing SupervisorEmail key."
        }
        if (-not ($config.PSObject.Properties.Name -contains 'UiTheme')) {
            $config | Add-Member -NotePropertyName 'UiTheme' -NotePropertyValue 'Default'
            Write-Log "Backfilled missing UiTheme key."
        }
        Write-Log "Config loaded successfully"
    } else {
        Write-Log "Config file not found. Using default configuration."
        $config = New-DefaultConfigObject -Root $PSScriptRoot -ScriptsDir $PSScriptRoot
    }

    return $config
}

$config = Initialize-Config
$global:PMConfig = $config
# Theme is a build-time constant (see the BUILD-TIME THEME CONSTANT block);
# any UiTheme value in Config.json is deliberately ignored so each themed
# script copy stays fixed to its theme.
Write-Log "Active UI theme: $script:theme"

# Helper function to create buttons with optional color styles
function New-Button {
    param(
        [string]$text,
        [scriptblock]$action,
        [object]$Tag = $null,
        [ValidateSet('Primary','Success','Danger','Secondary','Ghost')]
        [string]$Style = 'Primary',
        [int]$Width = 450,
        [int]$Height = 36,
        [System.Drawing.ContentAlignment]$TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    )

    $button = New-Object System.Windows.Forms.Button
    $button.Text = $text
    $button.Width = $Width
    $button.Height = $Height
    $button.AutoSize = $false
    # Uniform margin on all sides: horizontal toolbars line up (every button has
    # the same top offset) AND vertical button columns keep a gap between rows.
    # Mismatched per-call-site margins were what made toolbars look misaligned.
    $button.Margin = New-Object System.Windows.Forms.Padding(6)
    $button.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $button.FlatAppearance.BorderSize = 0
    $button.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    $button.Cursor = [System.Windows.Forms.Cursors]::Hand
    $button.TextAlign = $TextAlign
    # Left-aligned buttons get a text inset; centred ones must have no padding
    # so the caption is truly centred.
    if ($TextAlign -eq [System.Drawing.ContentAlignment]::MiddleCenter) {
        $button.Padding = New-Object System.Windows.Forms.Padding(0)
    } else {
        $button.Padding = New-Object System.Windows.Forms.Padding(10, 0, 0, 0)
    }
    $button.UseVisualStyleBackColor = $false

    switch ($Style) {
        'Primary'   { $base = [System.Drawing.Color]::FromArgb(52,152,219);  $button.ForeColor = [System.Drawing.Color]::White }
        'Success'   { $base = [System.Drawing.Color]::FromArgb(39,174,96);   $button.ForeColor = [System.Drawing.Color]::White }
        'Danger'    { $base = [System.Drawing.Color]::FromArgb(231,76,60);   $button.ForeColor = [System.Drawing.Color]::White }
        'Secondary' { $base = [System.Drawing.Color]::FromArgb(189,195,199); $button.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80) }
        'Ghost'     { $base = [System.Drawing.Color]::FromArgb(236,240,241); $button.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80) }
    }
    $button.BackColor = $base

    # Native flat-button hover/pressed states — no event-handler closures needed
    $button.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(
        [Math]::Min(255, $base.R + 25),
        [Math]::Min(255, $base.G + 25),
        [Math]::Min(255, $base.B + 25))
    $button.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(
        [Math]::Max(0, $base.R - 25),
        [Math]::Max(0, $base.G - 25),
        [Math]::Max(0, $base.B - 25))

    if ($Tag -ne $null) { $button.Tag = $Tag }
    $button.Add_Click($action)
    return $button
}

# Helper: make every button in a toolbar panel line up (same height, gap and
# centring).  Orientation-aware: horizontal toolbars get a right-hand gap,
# vertical button columns get a bottom gap.  Buttons built by New-Button
# already default to a uniform margin, but call sites that tweak sizes/styles
# individually still drift — this normalises them after the panel is populated.
function Set-PmToolbarButtons {
    param(
        [System.Windows.Forms.Control]$Toolbar,
        [int]$ButtonHeight = 28,
        [int]$Gap = 6
    )
    if ($null -eq $Toolbar) { return }
    $vertical = $false
    try {
        if ($Toolbar -is [System.Windows.Forms.FlowLayoutPanel]) {
            $vertical = ($Toolbar.FlowDirection -eq [System.Windows.Forms.FlowDirection]::TopDown)
        }
    } catch { }
    foreach ($c in @($Toolbar.Controls)) {
        if ($c -is [System.Windows.Forms.Button]) {
            $c.AutoSize = $false
            $c.Height = $ButtonHeight
            if ($vertical) {
                $c.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, $Gap)
            } else {
                $c.Margin = New-Object System.Windows.Forms.Padding(0, 0, $Gap, 0)
            }
            $c.Padding = New-Object System.Windows.Forms.Padding(0)
            $c.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
        }
    }
}

# Helper to apply a consistent ListView style
function Set-ListViewStyle {
    param([System.Windows.Forms.ListView]$ListView)
    $ListView.View = [System.Windows.Forms.View]::Details
    $ListView.FullRowSelect = $true
    $ListView.GridLines = $true
    $ListView.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $ListView.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $ListView.BackColor = [System.Drawing.Color]::White
    $ListView.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $ListView.HideSelection = $false
}

################################################################################
#                       In-App Viewers (HTML + Spreadsheet)                    #
################################################################################
# Drawings (parts-book figures, archived PM checklists, the Historian report)
# render in an embedded WebBrowser instead of launching a browser, and the
# generated .xlsx/.csv files open in a read-only DataGridView instead of
# launching Excel.  "Open in Browser" / "Open in Excel" remain one click away
# inside each viewer for anyone who wants the external app.

function Set-PmWebBrowserEmulation {
    # One-time, per-user (HKCU) hint so the embedded WebBrowser control uses
    # the modern (IE11 Edge) engine.  Without it the control defaults to IE7
    # mode and modern CSS (flexbox etc.) mis-renders.  Idempotent + harmless.
    try {
        $key = 'HKCU:\Software\Microsoft\Internet Explorer\Main\FeatureControl\FEATURE_BROWSER_EMULATION'
        if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
        foreach ($app in @('powershell.exe', 'ise.exe', 'pwsh.exe')) {
            $cur = (Get-ItemProperty -Path $key -Name $app -ErrorAction SilentlyContinue).$app
            if ("$cur" -ne '11001') { Set-ItemProperty -Path $key -Name $app -Value 11001 -Type DWord }
        }
    } catch { }
}

function New-PmFigureHighlightHtml {
    # Injects the figure-view helpers into a parts-book figure page:
    #   - initial row highlight (item numbers opened from a book row);
    #   - a zoom toolbar (+ / - / Reset, Ctrl+wheel) that scales the drawing;
    #   - clickable item numbers inside the SVG: clicking one highlights the
    #     matching row in the figure's parts table (NO. column);
    #   - a LOCATION column filled from the merged section data (local stock);
    #   - figure-to-figure links: a reference like "See Figure 18-7" inside the
    #     parts table opens that figure in the app (href="pmfig:18-7" is
    #     intercepted by the viewer's Navigating handler).
    # $Items = item numbers to highlight on load (may be empty).
    # $Stock = objects { no; loc; qty } for the LOCATION and QTY columns.
    param([string]$RawHtml, $Items, $Stock)

    $itemJson = ConvertTo-PmJsStringArray $Items
    $stockJson = ConvertTo-PmStockJson $Stock

    $inject = @'
<style>
tr.pm-highlight-row, tr.pm-highlight-row td { background-color: #fff3b0 !important; }
#pmZoomBar { position: fixed; top: 6px; right: 10px; z-index: 99999;
  font-family: "Segoe UI", Arial, sans-serif; font-size: 12px;
  background: #f2f5f8; border: 1px solid #b8c2cc; border-radius: 4px;
  padding: 3px 6px; box-shadow: 0 1px 3px rgba(0,0,0,0.25); }
#pmZoomBar button { font-size: 13px; margin: 0 2px; padding: 1px 7px; cursor: pointer; }
#pmZoomBar span { margin-left: 6px; color: #333; }
text.pm-num { cursor: pointer; }
text.pm-num:hover { fill: #c0392b !important; }
a.pm-figlink { color: #0066cc; text-decoration: underline; cursor: pointer; }
/* ---- one coherent look for the parts table (page markup is inconsistent) ---- */
table.pm-parts-table { border-collapse: collapse !important; }
table.pm-parts-table td, table.pm-parts-table th {
  border: 1px solid #c3ccd8 !important;
  padding: 3px 7px !important;
  font-family: "Segoe UI", Arial, sans-serif !important;
  font-size: 12px !important;
  color: #1f2933 !important;
  background: #ffffff !important;
  vertical-align: middle !important;
  line-height: 1.25 !important;
}
table.pm-parts-table tr.pm-head-row td, table.pm-parts-table tr.pm-head-row th {
  background: #e7edf5 !important; font-weight: 600 !important; text-align: center !important;
}
table.pm-parts-table td.pm-qty, table.pm-parts-table th.pm-qty { text-align: center !important; }
table.pm-parts-table td.pm-loc, table.pm-parts-table th.pm-loc { white-space: nowrap !important; }
table.pm-parts-table td:first-child { text-align: center !important; }
/* the row highlight must win over the per-cell rules above */
table.pm-parts-table tr.pm-highlight-row td, table.pm-parts-table tr.pm-highlight-row th,
tr.pm-highlight-row td { background-color: #fff3b0 !important; }
</style>
<script>
(function () {
    function norm(s) { return (s || '').replace(/\u00a0/g, ' ').replace(/^\s+|\s+$/g, ''); }
    function esc(s) { return (s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

    // Highlights the parts-table row whose NO. cell matches n.
    function highlightNumber(n, scroll) {
        var key = norm(n);
        if (!key) { return false; }
        var found = false;
        var rows = document.getElementsByTagName('tr');
        for (var i = 0; i < rows.length; i++) {
            var c = (rows[i].cells && rows[i].cells.length) ? rows[i].cells[0] : null;
            if (!c) { continue; }
            if (norm(c.innerText || c.textContent || '') === key) {
                rows[i].className = (rows[i].className || '') + ' pm-highlight-row';
                if (scroll && rows[i].scrollIntoView) { rows[i].scrollIntoView(true); }
                found = true;
            }
        }
        return found;
    }

    function applyHighlight(items) {
        if (!items || !items.length) { return; }
        for (var k = 0; k < items.length; k++) { highlightNumber(items[k], false); }
    }

    // ---- zoom (scales the SVG drawing; the table stays at 100%) ----
    // The figure SVGs are usually width="100%" height="100%", so scale by
    // setting an explicit pixel size (measured once at load) — CSS "zoom" is
    // not reliable on SVG elements in the embedded browser.
    var svg = document.getElementById('svgAll') || document.querySelector('svg');
    var scale = 1.0, baseW = 0, baseH = 0;
    if (svg) {
        var rect = svg.getBoundingClientRect ? svg.getBoundingClientRect() : null;
        if (rect && rect.width && rect.height) {
            baseW = rect.width; baseH = rect.height;
        } else {
            baseW = parseFloat(svg.getAttribute('width')) || 0;
            baseH = parseFloat(svg.getAttribute('height')) || 0;
        }
    }
    function applyZoom() {
        if (!svg || !baseW || !baseH) { return; }
        var wpx = Math.round(baseW * scale) + 'px';
        var hpx = Math.round(baseH * scale) + 'px';
        try { svg.style.width = wpx; svg.style.height = hpx; }
        catch (e) {
            try {
                svg.setAttribute('width', Math.round(baseW * scale));
                svg.setAttribute('height', Math.round(baseH * scale));
            } catch (e1) { }
        }
        try { svg.style.cursor = (scale > 1.001) ? 'move' : 'default'; } catch (eCur) { }
        var lbl = document.getElementById('pmZoomVal');
        if (lbl) { lbl.innerHTML = Math.round(scale * 100) + '%'; }
    }

    // ---- click-and-drag panning while zoomed in ----
    var panning = false, panX = 0, panY = 0;
    function listen(el, ev, fn) {
        if (!el) { return; }
        if (el.addEventListener) { el.addEventListener(ev, fn, false); }
        else { try { el['on' + ev] = fn; } catch (eL) { } }
    }
    if (svg) {
        listen(svg, 'mousedown', function (ev) {
            if (scale <= 1.001) { return; }
            var t = (ev && ev.target) || null;
            var tn = (t && t.tagName) ? (t.tagName + '').toLowerCase() : '';
            if (tn === 'text' || tn === 'tspan') { return; }   // keep number clicks working
            panning = true;
            panX = ev.clientX; panY = ev.clientY;
            try { document.body.style.cursor = 'move'; } catch (eP) { }
            if (ev.preventDefault) { ev.preventDefault(); }
        });
        listen(document, 'mousemove', function (ev) {
            if (!panning) { return; }
            var dx = panX - ev.clientX, dy = panY - ev.clientY;
            panX = ev.clientX; panY = ev.clientY;
            try { window.scrollBy(dx, dy); } catch (eM) { }
            if (ev.preventDefault) { ev.preventDefault(); }
        });
        listen(document, 'mouseup', function () {
            if (!panning) { return; }
            panning = false;
            try { document.body.style.cursor = ''; } catch (eU) { }
        });
    }
    function setZoom(z) {
        if (!svg) { return; }
        scale = Math.max(0.2, Math.min(8, z));
        applyZoom();
    }
    function mkBtn(text, title, fn) {
        var b = document.createElement('button');
        b.type = 'button'; b.innerHTML = text; b.title = title;
        b.onclick = function (ev) { if (ev && ev.preventDefault) { ev.preventDefault(); } fn(); return false; };
        return b;
    }
    function buildBar() {
        if (document.getElementById('pmZoomBar') || !svg) { return; }
        var bar = document.createElement('div');
        bar.id = 'pmZoomBar';
        bar.appendChild(mkBtn('+', 'Zoom in', function () { setZoom(scale * 1.25); }));
        bar.appendChild(mkBtn('&minus;', 'Zoom out', function () { setZoom(scale / 1.25); }));
        bar.appendChild(mkBtn('Reset', 'Reset zoom to 100%', function () { setZoom(1); }));
        var lbl = document.createElement('span');
        lbl.id = 'pmZoomVal'; lbl.innerHTML = '100%';
        bar.appendChild(lbl);
        document.body.appendChild(bar);
    }
    buildBar();
    try {
        document.addEventListener('wheel', function (e) {
            if (!e || !e.ctrlKey) { return; }
            if (e.preventDefault) { e.preventDefault(); }
            setZoom(scale * ((e.deltaY || 0) < 0 ? 1.15 : (1 / 1.15)));
        }, false);
    } catch (e2) { }

    // ---- clickable item numbers inside the drawing ----
    if (svg && svg.getElementsByTagName) {
        var texts = svg.getElementsByTagName('text');
        for (var ti = 0; ti < texts.length; ti++) {
            var t = texts[ti];
            var content = norm(t.textContent || t.innerText || '');
            if (!/^[0-9]{1,3}(\s*[,.\-\/]\s*[0-9]{1,3})*$/.test(content)) { continue; }
            t.setAttribute('class', (t.getAttribute('class') || '') + ' pm-num');
            try { t.style.cursor = 'pointer'; } catch (e3) { }
            t.onclick = function (ev) {
                var toks = (norm(this.textContent || this.innerText || '')).match(/[0-9]+/g) || [];
                for (var j = 0; j < toks.length; j++) { highlightNumber(toks[j], true); }
                try { this.style.setProperty('fill', '#c0392b', 'important'); } catch (e4) { }
                if (ev && ev.stopPropagation) { ev.stopPropagation(); }
                if (ev && ev.preventDefault) { ev.preventDefault(); }
                return false;
            };
        }
    }
    // ---- local stock: LOCATION + QTY columns from the merged section data ----
    // Cells are CLONED from the page's own cells so the new columns look native
    // (same classes/attributes), and colspan rows (title / description lines)
    // are widened so the header row spans the two extra columns too.
    function closestTable(el) {
        var p = el;
        while (p && (p.tagName || '').toLowerCase() !== 'table') { p = p.parentNode; }
        return p;
    }

    function rowSpanTotal(tr) {
        var n = 0;
        for (var i = 0; i < tr.cells.length; i++) { n += (tr.cells[i].colSpan || 1); }
        return n;
    }

    function cloneCell(tr, text, cls) {
        var last = (tr.cells && tr.cells.length) ? tr.cells[tr.cells.length - 1] : null;
        var cell = last ? last.cloneNode(false) : document.createElement('td');
        try { cell.colSpan = 1; } catch (e0) { }
        try { cell.rowSpan = 1; } catch (e1) { }
        if (cls) { cell.className = (((cell.className || '') + ' ' + cls)).replace(/^\s+/, ''); }
        cell.innerHTML = esc(text || '');
        tr.appendChild(cell);
        return cell;
    }

    function applyStockData(stock) {
        if (!stock || !stock.length) { return; }

        // A drawing can repeat an item number for two different parts, so keep
        // an exact (NO.|STOCK NO.|PART NO.) index and a NO.-only fallback.
        var byExact = {}, byNo = {};
        for (var li = 0; li < stock.length; li++) {
            var s = stock[li];
            var key = norm(s.no) + '|' + norm(s.stock) + '|' + norm(s.part);
            byExact[key] = s;
            if (!byNo[norm(s.no)]) { byNo[norm(s.no)] = s; }
        }

        var rows = document.getElementsByTagName('tr'), headerRow = null, partsTable = null;
        for (var ri = 0; ri < rows.length && !headerRow; ri++) {
            var cs = rows[ri].cells;
            if (!cs || !cs.length) { continue; }
            for (var ci = 0; ci < cs.length; ci++) {
                if (norm(cs[ci].innerText || cs[ci].textContent || '') === 'NO.') {
                    headerRow = rows[ri]; partsTable = closestTable(rows[ri]); break;
                }
            }
        }
        if (!partsTable || !headerRow) { return; }
        partsTable.className = (((partsTable.className || '') + ' pm-parts-table')).replace(/^\s+/, '');
        headerRow.className = (((headerRow.className || '') + ' pm-head-row')).replace(/^\s+/, '');
        if (partsTable.getAttribute('data-pm-stock') === '1') { return; }
        partsTable.setAttribute('data-pm-stock', '1');

        // Column positions of STOCK NO. / PART NO. in the page's own header row.
        var stockIdx = -1, partIdx = -1, noIdx = -1;
        for (var hi = 0; hi < headerRow.cells.length; hi++) {
            var ht = norm(headerRow.cells[hi].innerText || headerRow.cells[hi].textContent || '').toUpperCase();
            if (ht === 'NO.' || ht === 'NO') { noIdx = hi; }
            else if (ht.indexOf('STOCK NO') === 0) { stockIdx = hi; }
            else if (ht.indexOf('PART NO') === 0) { partIdx = hi; }
        }

        var originalCols = originalColsOf(partsTable, headerRow);
        cloneCell(headerRow, 'LOCATION', 'pm-loc');
        cloneCell(headerRow, 'QTY', 'pm-qty');

        var trs = partsTable.getElementsByTagName('tr');
        for (var k = 0; k < trs.length; k++) {
            var tr = trs[k];
            if (tr === headerRow) { continue; }
            var cells = tr.cells;
            if (!cells || !cells.length) { continue; }
            var total = rowSpanTotal(tr);
            // The table title row: a single cell spanning the whole table.
            if (cells.length === 1 && total >= originalCols) {
                cells[0].colSpan = total + 2;
                continue;
            }
            var cellAt = function (idx) {
                if (idx >= 0 && idx < cells.length) { return norm(cells[idx].innerText || cells[idx].textContent || ''); }
                return '';
            };
            var no = norm(cells[0].innerText || cells[0].textContent || '');
            var isData = /^[0-9]{1,4}$/.test(no);
            var stockNo = (stockIdx >= 0) ? cellAt(stockIdx) : '';
            var partNo  = (partIdx >= 0) ? cellAt(partIdx) : '';
            var hit = null;
            if (isData) {
                hit = byExact[no + '|' + stockNo + '|' + partNo] || byNo[no] || null;
            }
            var fill = Math.max(0, originalCols - total);
            for (var f = 0; f < fill; f++) { cloneCell(tr, '', ''); }
            cloneCell(tr, hit ? (hit.loc || '') : '', 'pm-loc');
            cloneCell(tr, hit ? (hit.qty || '') : '', 'pm-qty');
        }
    }

    var __pmOrigCols = 0;
    function originalColsOf(table, headerRow) {
        if (__pmOrigCols) { return __pmOrigCols; }
        __pmOrigCols = headerRow.cells.length;
        return __pmOrigCols;
    }


    // ---- figure-to-figure links inside the parts table ----
    function linkifyFigureRefs() {
        var re = /((?:see\s+)?figure\s*([0-9]+)\s*-\s*([0-9]+))/gi;
        var tds = document.getElementsByTagName('td');
        for (var i = 0; i < tds.length; i++) {
            var c = tds[i];
            var cl = (c.className || '') + '';
            if (cl.indexOf('pm-loc') >= 0 || cl.indexOf('pm-qty') >= 0) { continue; }
            if (c.getElementsByTagName('a').length > 0) { continue; }
            if (c.getElementsByTagName('*').length > 0) { continue; }
            var txt = norm(c.textContent || c.innerText || '');
            if (!txt || txt.length > 300) { continue; }
            re.lastIndex = 0;
            if (!re.test(txt)) { continue; }
            re.lastIndex = 0;
            var html = '', last = 0, m;
            while ((m = re.exec(txt))) {
                html += esc(txt.substring(last, m.index));
                var no = m[2] + '-' + m[3];
                html += '<a class="pm-figlink" href="pmfig:' + no + '" title="Open Figure ' + no + '">' + esc(m[1]) + '</a>';
                last = m.index + m[1].length;
            }
            html += esc(txt.substring(last));
            c.innerHTML = html;
        }
    }

    // ---- dynamic entry point (the host calls this after the page loads) ----
    window.pmApply = function (items, stock) {
        try { applyHighlight(items); } catch (eA) { }
        try { applyStockData(stock); } catch (eB) { }
        try { linkifyFigureRefs(); } catch (eC) { }
        return true;
    };
    // Legacy inline call (pages injected at view time): items/stock literals.
    window.pmApply([__PM_INITIAL_ITEMS__], [__PM_STOCK__]);
})();
</script>
'@

    $inject = $inject.Replace('__PM_INITIAL_ITEMS__', $itemJson)
    $inject = $inject.Replace('__PM_STOCK__', $stockJson)

    if ($RawHtml -match '(?i)</body>') {
        return ([regex]::Replace($RawHtml, '(?i)</body>', "$inject`r`n</body>", 1))
    }
    return ($RawHtml + "`r`n" + $inject)
}

function ConvertTo-PmJsStringArray {
    # Item numbers -> JS array literal of strings.
    param($Items)
    return (@($Items) | ForEach-Object { '"' + ([string]$_).Replace('"', '\"') + '"' }) -join ','
}

function ConvertTo-PmStockJson {
    # Stock entries -> JS array literal (no / stock / part / loc / qty).
    param($Stock)
    return (@($Stock) | Where-Object { $_ -and "$($_.no)" } | ForEach-Object {
        '{"no":"' + ([string]$_.no).Replace('\', '\\').Replace('"', '\"') +
        '","stock":"' + ([string]$_.stock).Replace('\', '\\').Replace('"', '\"') +
        '","part":"' + ([string]$_.part).Replace('\', '\\').Replace('"', '\"') +
        '","loc":"' + ([string]$_.loc).Replace('\', '\\').Replace('"', '\"') +
        '","qty":"' + ([string]$_.qty).Replace('\', '\\').Replace('"', '\"') + '"}'
    }) -join ','
}

function Test-PmFigureHtmlProcessed {
    # True when a figure page already carries the static figure-view block
    # (i.e. it went through Optimize-PmFigureHtmlFile at download time).
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path $Path)) { return $false }
    try {
        $len = (Get-Item $Path).Length
        if ($len -le 0) { return $false }
        $tailLen = [int][Math]::Min(4096, $len)
        $buffer = New-Object byte[] $tailLen
        $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try {
            [void]$fs.Seek(-$tailLen, [System.IO.SeekOrigin]::End)
            [void]$fs.Read($buffer, 0, $tailLen)
        } finally { $fs.Dispose() }
        $tail = [System.Text.Encoding]::ASCII.GetString($buffer)
        return ($tail -match 'pm-figure-view:4')
    } catch {
        return $false
    }
}

function Optimize-PmFigureHtmlFile {
    # ONE-TIME build-time processing of a downloaded figure page:
    #   1. remove the legacy "charset=iso-8859-1" meta tag (the pages are UTF-8),
    #   2. normalise the file to UTF-8 WITH BOM,
    #   3. embed the static figure-view block once (zoom bar, clickable item
    #      numbers, figure links, stock-column helpers).
    # Opening a processed figure is then just loading the file plus ONE small
    # JS call (window.pmApply) — no per-open copy or page rebuilding.
    param([string]$Path, [switch]$Force)

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path $Path)) { return 'missing' }
    if (-not $Force -and (Test-PmFigureHtmlProcessed -Path $Path)) { return 'skipped' }

    try {
        $bytes = [System.IO.File]::ReadAllBytes($Path)
        if ($bytes.Length -eq 0) { return 'empty' }
        $hasBom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)
        if ($hasBom) {
            $text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
        } else {
            try {
                $strict = New-Object System.Text.UTF8Encoding($false, $true)
                $text = $strict.GetString($bytes)
            } catch {
                $text = [System.Text.Encoding]::GetEncoding(1252).GetString($bytes)
            }
        }
        $text = [regex]::Replace($text, '(?is)<meta\s+[^>]*charset\s*=\s*"?\s*(?:iso-8859-1|latin-?1|windows-1252)\s*"?[^>]*>', '')
        # Remove any previously injected figure-view block (older versions)
        # so the file always carries exactly one, current block.
        $text = [regex]::Replace($text, '(?is)<style>\s*tr\.pm-highlight-row.*?<!--\s*pm-figure-view:\d+\s*-->', '')
        $block = New-PmFigureHighlightHtml -RawHtml '' -Items @() -Stock @()
        # marker goes AFTER the block so the cheap tail check can see it
        if ($text -match '(?is)</body>') {
            $text = [regex]::Replace($text, '(?is)</body>', "$block`r`n<!-- pm-figure-view:4 -->`r`n</body>", 1)
        } else {
            $text = $text + "`r`n" + $block + "`r`n<!-- pm-figure-view:4 -->"
        }
        [System.IO.File]::WriteAllText($Path, $text, (New-Object System.Text.UTF8Encoding($true)))
        return 'processed'
    } catch {
        Write-Log "Optimize-PmFigureHtmlFile: failed for '$Path' — $($_.Exception.Message)"
        return 'failed'
    }
}

function Optimize-PmFigureFolder {
    # Process every figure HTML in a book's "HTML and CSV Files" folder.
    param([string]$BookDir, [switch]$Force)

    $result = [pscustomobject]@{ Processed = 0; Skipped = 0; Failed = 0 }
    if ([string]::IsNullOrWhiteSpace($BookDir)) { return $result }
    $htmlDir = Join-Path $BookDir 'HTML and CSV Files'
    if (-not (Test-Path $htmlDir)) { return $result }
    foreach ($f in @(Get-ChildItem -Path $htmlDir -Filter '*.html' -File -ErrorAction SilentlyContinue)) {
        $state = Optimize-PmFigureHtmlFile -Path $f.FullName -Force:$Force
        if ($state -eq 'processed') { $result.Processed++ }
        elseif ($state -eq 'skipped') { $result.Skipped++ }
        elseif ($state -eq 'failed') { $result.Failed++ }
    }
    Write-Log "Optimize-PmFigureFolder: '$BookDir' processed=$($result.Processed) skipped=$($result.Skipped) failed=$($result.Failed)"
    return $result
}

function ConvertTo-PmJsonString {
    # Minimal JSON string escaper (PS 5.1 has no native equivalent).
    param([string]$Value)
    if ($null -eq $Value) { return '""' }
    $v = [string]$Value
    $v = $v.Replace('\', '\\').Replace('"', '\"')
    $v = $v.Replace("`r", '\r').Replace("`n", '\n').Replace("`t", '\t')
    $v = [regex]::Replace($v, '[\x00-\x1F]', '')
    return '"' + $v + '"'
}

function Write-PmBookDatabase {
    # Builds <BookDir>\BookData.json — ONE pre-cross-referenced file per book:
    #   Sections -> headers + rows (already joined with the Parts Room
    #               Location/QTY), with the display name from Config.SectionMap
    #   Figures  -> figure number -> title + section (from Volumes-to-URL.csv)
    # Rendering therefore reads a single structured source instead of joining
    # section CSVs, SectionNames, Volumes-to-URL and the parts-room data.
    # JSON is written by hand: PS 5.1's ConvertTo-Json is far too slow for
    # 50k+ row arrays.
    param([string]$BookDir, [string]$BookName = '')

    if ([string]::IsNullOrWhiteSpace($BookDir) -or -not (Test-Path $BookDir)) { return $null }
    $combDir = Join-Path $BookDir 'CombinedSections'
    if (-not (Test-Path $combDir)) { return $null }

    $names = Get-PmBookSectionNames -BookName $BookName -BookDir $BookDir
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('{"Version":2,"Book":').Append((ConvertTo-PmJsonString $BookName))
    [void]$sb.Append(',"GeneratedUtc":').Append((ConvertTo-PmJsonString ((Get-Date).ToUniversalTime().ToString('o'))))

    # ---- sections ----
    [void]$sb.Append(',"Sections":[')
    $collectedSections = @()
    $sectionFiles = @(Get-ChildItem -Path $combDir -Filter 'Section *.csv' -File -ErrorAction SilentlyContinue |
        Sort-Object -Property @{ Expression = { if ($_.BaseName -match '^Section (\d+)$') { [int]$Matches[1] } else { 9999 } } })
    $first = $true
    foreach ($file in $sectionFiles) {
        $rows = @()
        try { $rows = @(Import-Csv -Path $file.FullName) } catch { Write-Log "Write-PmBookDatabase: read failed '$($file.Name)' — $($_.Exception.Message)"; continue }
        $headers = @()
        if ($rows.Count -gt 0) { $headers = @($rows[0].PSObject.Properties.Name) }
        $key = $file.BaseName
        $display = $key
        if ($names.ContainsKey($key) -and $names[$key]) { $display = "$key - $($names[$key])" }
        if (-not $first) { [void]$sb.Append(',') }
        $first = $false
        [void]$sb.Append('{"Key":').Append((ConvertTo-PmJsonString $key))
        [void]$sb.Append(',"Name":').Append((ConvertTo-PmJsonString $display))
        $collectedSections += [pscustomobject]@{ Key = $key; Name = $display; Headers = $headers; Rows = $rows }
        [void]$sb.Append(',"Headers":[').Append((($headers | ForEach-Object { ConvertTo-PmJsonString $_ }) -join ',')).Append(']')
        [void]$sb.Append(',"Rows":[')
        $firstRow = $true
        foreach ($r in $rows) {
            if (-not $firstRow) { [void]$sb.Append(',') }
            $firstRow = $false
            [void]$sb.Append('[')
            for ($c = 0; $c -lt $headers.Count; $c++) {
                if ($c -gt 0) { [void]$sb.Append(',') }
                [void]$sb.Append((ConvertTo-PmJsonString "$($r.($headers[$c]))"))
            }
            [void]$sb.Append(']')
        }
        [void]$sb.Append(']}')
    }
    [void]$sb.Append(']')

    # ---- figure index (number -> title + section) ----
    [void]$sb.Append(',"Figures":[')
    $volPath = Join-Path $BookDir 'Volumes-to-URL.csv'
    $firstFig = $true
    if (Test-Path $volPath) {
        try {
            foreach ($row in @(Import-Csv -Path $volPath)) {
                $figNo = "$($row.'Figure No.')".Trim()
                if (-not $figNo) { continue }
                if (-not $firstFig) { [void]$sb.Append(',') }
                $firstFig = $false
                $secNo = "$($row.'Section No.')".Trim()
                [void]$sb.Append('{"No":').Append((ConvertTo-PmJsonString $figNo))
                [void]$sb.Append(',"Title":').Append((ConvertTo-PmJsonString "$($row.Name)".Trim()))
                [void]$sb.Append(',"Section":').Append((ConvertTo-PmJsonString $(if ($secNo) { "Section $secNo" } else { '' })))
                [void]$sb.Append('}')
            }
        } catch { Write-Log "Write-PmBookDatabase: volumes index read failed — $($_.Exception.Message)" }
    }
    [void]$sb.Append(']}')

    # Flat search index alongside the DB (fast "search every book").

    $dbPath = Join-Path $BookDir 'BookData.json'
    try {
        [System.IO.File]::WriteAllText($dbPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
        # C# search index alongside the DB (fast "search every book").
        $null = Build-PmSearchIndexForBook -BookDir $BookDir -Sections $collectedSections
        Write-Log "Write-PmBookDatabase: $BookName -> $dbPath ($([Math]::Round($sb.Length / 1MB, 2)) MB, $($sectionFiles.Count) section(s))"
        return $dbPath
    } catch {
        Write-Log "Write-PmBookDatabase: write failed for '$BookName' — $($_.Exception.Message)"
        return $null
    }
}

function Get-PmBookDatabase {
    # Reads (and session-caches) a book's pre-cross-referenced BookData.json.
    # Returns $null when the book has no database yet (callers fall back to the
    # section CSVs / Volumes-to-URL).
    param([string]$BookDir)

    if ([string]::IsNullOrWhiteSpace($BookDir)) { return $null }

    $dbPath = Join-Path $BookDir 'BookData.json'
    if (-not (Test-Path $dbPath)) { return $null }
    if (-not $script:pmBookDbCache) { $script:pmBookDbCache = @{} }
    $stamp = 0
    try { $stamp = (Get-Item $dbPath).LastWriteTimeUtc.Ticks } catch { $stamp = 0 }
    $key = "$dbPath|$stamp"
    if ($script:pmBookDbCache.ContainsKey($key)) { return $script:pmBookDbCache[$key] }
    try {
        $json = [System.IO.File]::ReadAllText($dbPath)
        $db = $json | ConvertFrom-Json
        $script:pmBookDbCache[$key] = $db
        if ($script:pmBookDbCache.Count -gt 8) { $script:pmBookDbCache = @{ $key = $db } }
        return $db
    } catch {
        Write-Log "Get-PmBookDatabase: parse failed for '$dbPath' — $($_.Exception.Message)"
        return $null
    }
}

function Find-PmBookFigureHtml {
    # Resolves "Figure 3-1" / "See Figure 3-5" / "Figure 3-1.csv" to the
    # figure's HTML file inside a book folder.  Returns $null when the
    # reference is not a figure or the file is absent.
    param([string]$BookDir, [string]$FigureRef)

    if ([string]::IsNullOrWhiteSpace($BookDir) -or [string]::IsNullOrWhiteSpace($FigureRef)) { return $null }
    $m = [regex]::Match("$FigureRef", '(?i)figure\s*(\d+)\s*-\s*(\d+)')
    if (-not $m.Success) { return $null }
    $figName = "Figure $($m.Groups[1].Value)-$($m.Groups[2].Value)"
    $dir = Join-Path $BookDir 'HTML and CSV Files'
    $path = Join-Path $dir "$figName.html"
    if (Test-Path $path) { return $path }
    # Case/spacing tolerant fallback (BaseName comparison is case-insensitive).
    if (Test-Path $dir) {
        foreach ($f in @(Get-ChildItem -Path $dir -Filter '*.html' -File -ErrorAction SilentlyContinue)) {
            if ($f.BaseName -eq $figName) { return $f.FullName }
        }
    }
    return $null
}

function Get-PmFigureTitle {
    # Human-readable figure name from the book's Volumes-to-URL.csv
    # ("Figure No.,Name,Section No.,MS Book No,Volume,URL").  Cached per
    # book folder so repeated clicks do no I/O.
    param([string]$BookDir, [string]$FigureRef)
    if (-not $BookDir -or -not $FigureRef) { return '' }
    $m = [regex]::Match("$FigureRef", '(?i)figure\s*(\d+)\s*-\s*(\d+)')
    if (-not $m.Success) { return '' }
    $key = "$($m.Groups[1].Value)-$($m.Groups[2].Value)"

    # Pre-cross-referenced database first (figure index is already in memory).
    $db = Get-PmBookDatabase -BookDir $BookDir
    if ($db -and $db.Figures) {
        foreach ($f in @($db.Figures)) {
            if ("$($f.No)" -eq $key) { return "$($f.Title)" }
        }
    }

    if (-not $script:pmFigureTitleCache) { $script:pmFigureTitleCache = @{} }
    $vol = Join-Path $BookDir 'Volumes-to-URL.csv'
    $stamp = 0
    if (Test-Path $vol) {
        try { $stamp = (Get-Item $vol).LastWriteTimeUtc.Ticks } catch { $stamp = 0 }
    }
    $cacheKey = "$BookDir|$stamp"
    if (-not $script:pmFigureTitleCache.ContainsKey($cacheKey)) {
        $map = @{}
        if (Test-Path $vol) {
            try {
                foreach ($row in @(Import-Csv -Path $vol)) {
                    $k = "$($row.'Figure No.')".Trim()
                    $n = "$($row.Name)".Trim()
                    if ($k -and $n -and -not $map.ContainsKey($k)) { $map[$k] = $n }
                }
            } catch {
                Write-Log "Get-PmFigureTitle: could not read '$vol' — $($_.Exception.Message)"
            }
        }
        $script:pmFigureTitleCache[$cacheKey] = $map
        if ($script:pmFigureTitleCache.Count -gt 200) {
            $script:pmFigureTitleCache = @{ $cacheKey = $map }
        }
    }
    $cache = $script:pmFigureTitleCache[$cacheKey]
    if ($cache.ContainsKey($key)) { return $cache[$key] }
    return ''
}

function Get-PmFigureStockInfo {
    # Local stock (Location + QTY) for the rows of ONE figure, taken from the
    # book's merged section data (CombinedSections\Section N.csv, whose rows
    # carry the Location/QTY columns matched against the parts-room CSV).
    # Returns one entry per distinct (NO., STOCK NO., PART NO.) — a drawing can
    # repeat an item number for two different parts, so callers must match on
    # the stock/part identity when possible, not on NO. alone.
    # Cached per section-file version.
    param([string]$BookDir, [string]$BookName = '', [string]$FigureRef = '')

    $out = @()
    $m = [regex]::Match("$FigureRef", '(?i)figure\s*(\d+)\s*-\s*(\d+)')
    if (-not $m.Success -or [string]::IsNullOrWhiteSpace($BookDir)) { return $out }
    $figKey = "Figure $($m.Groups[1].Value)-$($m.Groups[2].Value)"
    $secKey = "Section $($m.Groups[1].Value)"

    # Pre-cross-referenced database first: rows already carry Location/QTY.
    $db = Get-PmBookDatabase -BookDir $BookDir
    if ($db -and $db.Sections) {
        foreach ($sec in @($db.Sections)) {
            if ("$($sec.Key)" -ne $secKey) { continue }
            $headers = @($sec.Headers)
            $ix = @{}
            for ($c = 0; $c -lt $headers.Count; $c++) { $ix["$($headers[$c])".ToUpperInvariant()] = $c }
            $iRef   = $ix['REF.']
            $iNo    = $ix['NO.']
            $iStock = $ix['STOCK NO.']
            $iPart  = $ix['PART NO.']
            $iLoc   = $ix['LOCATION']
            $iQty   = $ix['QTY']
            $seenDb = @{}
            foreach ($r in @($sec.Rows)) {
                $rv = @($r)
                $ref = if ($null -ne $iRef -and $iRef -lt $rv.Count) { "$($rv[$iRef])" } else { '' }
                if ($ref -and $ref -notmatch [regex]::Escape($figKey)) { continue }
                $no = if ($null -ne $iNo -and $iNo -lt $rv.Count) { "$($rv[$iNo])".Trim() } else { '' }
                if (-not $no) { continue }
                $stock = if ($null -ne $iStock -and $iStock -lt $rv.Count) { "$($rv[$iStock])".Trim() } else { '' }
                $part  = if ($null -ne $iPart  -and $iPart  -lt $rv.Count) { "$($rv[$iPart])".Trim() } else { '' }
                $loc   = if ($null -ne $iLoc   -and $iLoc   -lt $rv.Count) { "$($rv[$iLoc])".Trim() } else { '' }
                $qty   = if ($null -ne $iQty   -and $iQty   -lt $rv.Count) { "$($rv[$iQty])".Trim() } else { '' }
                if (-not $loc -and -not $qty) { continue }
                $dk = "$no|$stock|$part"
                if ($seenDb.ContainsKey($dk)) { continue }
                $seenDb[$dk] = $true
                $out += [pscustomobject]@{ no = $no; stock = $stock; part = $part; loc = $loc; qty = $qty }
            }
            return $out
        }
    }

    $secFile = Join-Path $BookDir ("CombinedSections\Section {0}.csv" -f $m.Groups[1].Value)
    if (-not (Test-Path $secFile)) { return $out }

    if (-not $script:pmFigStockCache) { $script:pmFigStockCache = @{} }
    $stamp = 0
    try { $stamp = (Get-Item $secFile).LastWriteTimeUtc.Ticks } catch { $stamp = 0 }
    $cacheKey = "$secFile|$figKey|$stamp"
    if ($script:pmFigStockCache.ContainsKey($cacheKey)) { return $script:pmFigStockCache[$cacheKey] }

    $seen = @{}
    try {
        foreach ($row in @(Import-Csv -Path $secFile)) {
            $ref = "$($row.'REF.')"
            if ($ref -and $ref -notmatch [regex]::Escape($figKey)) { continue }
            $no    = "$($row.'NO.')".Trim()
            if (-not $no) { continue }
            $stock = "$($row.'STOCK NO.')".Trim()
            $part  = "$($row.'PART NO.')".Trim()
            $loc   = "$($row.'Location')".Trim()
            $qty   = "$($row.'QTY')".Trim()
            if (-not $loc -and -not $qty) { continue }
            $key = "$no|$stock|$part"
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true
            $out += [pscustomobject]@{ no = $no; stock = $stock; part = $part; loc = $loc; qty = $qty }
        }
    } catch {
        Write-Log "Get-PmFigureStockInfo: read failed for '$secFile' — $($_.Exception.Message)"
    }
    $script:pmFigStockCache[$cacheKey] = $out
    if ($script:pmFigStockCache.Count -gt 60) { $script:pmFigStockCache = @{ $cacheKey = $out } }
    return $out
}

function New-PmFigureViewHtml {
    # Builds the patched figure page the in-app viewer renders:
    #   zoom bar, clickable SVG item numbers, LOCATION + QTY columns from the
    #   merged section data, and figure-to-figure links (pmfig:X-Y).
    # Returns the temp .html path (UTF-8 WITH BOM), or $null when the figure
    # HTML cannot be found.
    param(
        [string]$BookDir,
        [string]$BookName = '',
        [string]$FigureRef = '',
        [string[]]$No = @(),
        [string]$HtmlPath = ''
    )

    if (-not $HtmlPath) { $HtmlPath = Find-PmBookFigureHtml -BookDir $BookDir -FigureRef $FigureRef }
    if (-not $HtmlPath) { return $null }

    $items = @($No | ForEach-Object { "$_".Trim() } | Where-Object { $_ })
    $raw = [System.IO.File]::ReadAllText($HtmlPath)
    $stockInfo = @(Get-PmFigureStockInfo -BookDir $BookDir -BookName $BookName -FigureRef $FigureRef)
    $patched = New-PmFigureHighlightHtml -RawHtml $raw -Items $items -Stock $stockInfo

    $tempDir = Join-Path ([System.IO.Path]::GetTempPath()) 'PartsMgmt_FigViews'
    if (-not (Test-Path $tempDir)) { New-Item -ItemType Directory -Path $tempDir -Force | Out-Null }
    $figLabel = [System.IO.Path]::GetFileNameWithoutExtension($HtmlPath)
    $safeFig = ($figLabel -replace '[^\w\-]', '_')
    $tmpPath = Join-Path $tempDir ("$safeFig-" + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.html')
    # BOM required: the figure pages are UTF-8 but also carry a legacy
    # iso-8859-1 meta tag; IE only picks UTF-8 when the BOM is present.
    [System.IO.File]::WriteAllText($tmpPath, $patched, (New-Object System.Text.UTF8Encoding($true)))
    return $tmpPath
}

function Open-PmBookFigure {
    # THE single entry point for showing a parts-book figure in-app.
    # Used by: book REF. links, "View Figure", the parts-room figure picker,
    # the cross-reference list/menu and the Search tab's "Open Figures" — so
    # every path gets the same view (zoom, LOCATION/QTY columns, clickable
    # drawing numbers, figure-to-figure links and the figure title).
    # -No accepts one item number or several (all matching rows are highlighted).
    # Returns the viewer form (useful for tests), or $null on failure.
    param(
        [string]$BookName = '',
        [string]$BookDir = '',
        [string]$FigureRef = '',
        [string[]]$No = @()
    )

    # Robustness: some call paths can hand us an empty BookDir (e.g. a viewer
    # window created by an older app instance).  Re-resolve it from the book
    # name so a REF click can never dead-end on a blank path.
    if ([string]::IsNullOrWhiteSpace($BookDir) -or -not (Test-Path (Join-Path $BookDir 'HTML and CSV Files'))) {
        $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
        $resolved = $null
        if ($BookName -and $cfg -and $cfg.Books) {
            $bp = $cfg.Books.PSObject.Properties[$BookName]
            if ($bp) {
                $cand = Split-Path -Path "$($bp.Value.VolumesToUrlCsvPath)" -Parent
                if ($cand -and (Test-Path (Join-Path $cand 'HTML and CSV Files'))) { $resolved = $cand }
            }
            if (-not $resolved -and "$($cfg.PartsBooksDirectory)" -and (Test-Path "$($cfg.PartsBooksDirectory)")) {
                $want = @($BookName, (Sanitize-BookFolderName $BookName))
                foreach ($d in @(Get-ChildItem -Path "$($cfg.PartsBooksDirectory)" -Directory -ErrorAction SilentlyContinue)) {
                    if ($want -contains $d.Name -and (Test-Path (Join-Path $d.FullName 'HTML and CSV Files'))) {
                        $resolved = $d.FullName
                        break
                    }
                }
            }
        }
        if ($resolved) {
            Write-Log "Open-PmBookFigure: resolved book folder for '$BookName' -> '$resolved' (caller passed '$BookDir')"
            $BookDir = $resolved
        } else {
            Write-Log "Open-PmBookFigure: could not resolve a book folder (book='$BookName', given='$BookDir')"
        }
    }

    $htmlPath = Find-PmBookFigureHtml -BookDir $BookDir -FigureRef $FigureRef
    if (-not $htmlPath) {
        Write-Log "Open-PmBookFigure: no HTML for ref '$FigureRef' in '$BookDir'"
        if (-not $global:PM_HEADLESS) {
            [System.Windows.Forms.MessageBox]::Show(
                "Figure not found for '$FigureRef' in:`r`n$BookDir",
                "Parts Book", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        }
        return $null
    }

    try {
        $figLabel = [System.IO.Path]::GetFileNameWithoutExtension($htmlPath)
        $figNo = ($figLabel -replace '^(?i)figure\s*', '').Trim()
        $figTitle = Get-PmFigureTitle -BookDir $BookDir -FigureRef $FigureRef
        $winTitle = if ($figTitle) { "Figure $figNo - $figTitle — $BookName" } else { "Figure $figNo — $BookName" }

        # Figure-to-figure links inside the page open in-app (same book).
        $nav = {
            param($figNo)
            try {
                Open-PmBookFigure -BookName $BookName -BookDir $BookDir -FigureRef "Figure $figNo" | Out-Null
            } catch {
                Write-Log "Open-PmBookFigure: follow-up figure $figNo failed — $($_.Exception.Message)"
            }
        }.GetNewClosure()

        # PROCESSED page (Optimize-PmFigureHtmlFile ran at download time):
        # load the file directly and hand the dynamic data (row highlight +
        # LOCATION/QTY) to the page's own window.pmApply — no per-open copy.
        if (Test-PmFigureHtmlProcessed -Path $htmlPath) {
            $itemsJson = ConvertTo-PmJsStringArray $No
            $stockInfo = @(Get-PmFigureStockInfo -BookDir $BookDir -BookName $BookName -FigureRef $FigureRef)
            $stockJson = ConvertTo-PmStockJson $stockInfo
            $jsCall = "if (window.pmApply) { window.pmApply([$itemsJson], [$stockJson]); }"
            $afterLoad = {
                param($browser)
                try {
                    if ($browser -and $browser.Document -and $browser.Document.DomDocument) {
                        $browser.Document.DomDocument.parentWindow.execScript($jsCall, 'javascript')
                    }
                } catch {
                    Write-Log "Open-PmBookFigure: pmApply failed — $($_.Exception.Message)"
                }
            }.GetNewClosure()
            return (Show-PmHtmlViewer -Title $winTitle -Path $htmlPath -FigureNavigator $nav -AfterLoad $afterLoad)
        }

        # Legacy (unprocessed) page: patched temp copy with everything inlined.
        $tmpPath = New-PmFigureViewHtml -BookDir $BookDir -BookName $BookName -FigureRef $FigureRef -No $No -HtmlPath $htmlPath
        if (-not $tmpPath) { throw "could not build the figure view for '$FigureRef'" }
        return (Show-PmHtmlViewer -Title $winTitle -Path $tmpPath -FigureNavigator $nav)
    } catch {
        Write-Log "Open-PmBookFigure failed: $($_.Exception.GetType().Name): $($_.Exception.Message)"
        if (-not $global:PM_HEADLESS) {
            [System.Windows.Forms.MessageBox]::Show(
                "Failed to open figure:`r`n$($_.Exception.Message)",
                "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
        return $null
    }
}

function Open-PmFigureForCrossRefRow {
    # Opens the drawing for ONE cross-reference result row (handbook +
    # REF. figure) in the in-app viewer with that row's "NO." highlighted.
    # Used by the right-click menu on the Cross Reference list.
    param($Item)
    if ($null -eq $Item) { return }

    $handbook = "$($Item.SubItems[0].Text)"
    $no       = "$($Item.SubItems[2].Text)"
    $ref      = "$($Item.SubItems[4].Text)"
    if ([string]::IsNullOrWhiteSpace($handbook) -or [string]::IsNullOrWhiteSpace($ref)) { return }

    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    $bookProp = if ($cfg -and $cfg.Books) { $cfg.Books.PSObject.Properties[$handbook] } else { $null }
    $volumesCsvPath = if ($bookProp) { $bookProp.Value.VolumesToUrlCsvPath } else { '' }
    $bookDir = Get-PmBookDirectory -BookName $handbook -VolumesToUrlCsvPath $volumesCsvPath -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"
    Open-PmBookFigure -BookName $handbook -BookDir $bookDir -FigureRef $ref -No $no | Out-Null
}

function Show-PmHtmlViewer {
    # In-app HTML viewer.  -Path loads a file; -Html renders a string.
    # -FigureNavigator is an optional scriptblock invoked with "18-7" when the
    # page requests a figure link (href="pmfig:18-7"), letting the figure view
    # open another figure in-app instead of navigating away.
    # -AfterLoad runs once the document has loaded (used to hand dynamic data
    # to a processed figure page via its window.pmApply helper).
    param(
        [Parameter(Mandatory)][string]$Title,
        [string]$Path = '',
        [string]$Html = '',
        [scriptblock]$FigureNavigator = $null,
        [scriptblock]$AfterLoad = $null
    )

    if ([string]::IsNullOrWhiteSpace($Path) -and [string]::IsNullOrWhiteSpace($Html)) {
        throw "Show-PmHtmlViewer: pass -Path or -Html."
    }
    Set-PmWebBrowserEmulation

    # Reuse an already-open viewer for the same document.
    if (-not $script:pmHtmlViewers) { $script:pmHtmlViewers = @{} }
    $key = if ($Path) { "p:$Path" } else { "h:$Title" }
    if ($script:pmHtmlViewers.ContainsKey($key)) {
        $existing = $script:pmHtmlViewers[$key]
        if ($existing -and -not $existing.IsDisposed) {
            $existing.WindowState = 'Normal'; $existing.Activate(); $existing.BringToFront(); return
        }
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(1100, 780)
    $form.MinimumSize = New-Object System.Drawing.Size(640, 480)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'Sizable'
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # Dock order: Fill first, then Bottom, then Top LAST (see notes elsewhere).
    $wb = New-Object System.Windows.Forms.WebBrowser
    $wb.Dock = 'Fill'
    $wb.ScriptErrorsSuppressed = $true
    $wb.IsWebBrowserContextMenuEnabled = $true
    $wb.AllowWebBrowserDrop = $false
    $form.Controls.Add($wb)

    $status = New-Object System.Windows.Forms.Label
    $status.Dock = 'Bottom'
    $status.Height = 22
    $status.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $status.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $status.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $status.Padding = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)
    $form.Controls.Add($status)

    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Dock = 'Top'
    $toolbar.Height = 46
    $toolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $toolbar.WrapContents = $false
    $toolbar.AutoScroll = $true
    $toolbar.Padding = New-Object System.Windows.Forms.Padding(8, 7, 8, 0)
    $toolbar.BackColor = [System.Drawing.Color]::FromArgb(236,240,241)
    $form.Controls.Add($toolbar)

    $btnBack = New-Button "Back" { try { $wb.GoBack() } catch { } } -Style 'Ghost' -Width 70 -Height 28 -TextAlign MiddleCenter
    $btnBack.Enabled = $false
    $btnBack.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnBack)

    $btnFwd = New-Button "Forward" { try { $wb.GoForward() } catch { } } -Style 'Ghost' -Width 80 -Height 28 -TextAlign MiddleCenter
    $btnFwd.Enabled = $false
    $btnFwd.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnFwd)

    $btnPrint = New-Button "Print" {
        try { $wb.ShowPrintDialog() | Out-Null } catch { }
    } -Style 'Secondary' -Width 80 -Height 28 -TextAlign MiddleCenter
    $btnPrint.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnPrint)

    $btnBrowser = New-Button "Open in Browser" {
        try {
            $target = $Path
            if (-not $target) {
                $target = Join-Path ([System.IO.Path]::GetTempPath()) 'PartsMgmt_HtmlView.html'
                [System.IO.File]::WriteAllText($target, $Html, (New-Object System.Text.UTF8Encoding($false)))
            }
            Start-Process $target
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Could not open browser: $($_.Exception.Message)", $Title, "OK", "Warning")
        }
    } -Style 'Secondary' -Width 130 -Height 28 -TextAlign MiddleCenter
    $btnBrowser.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnBrowser)

    $btnClose = New-Button "Close" { try { $form.Close() } catch { } } -Style 'Secondary' -Width 90 -Height 28 -TextAlign MiddleCenter
    $toolbar.Controls.Add($btnClose)
    Set-PmToolbarButtons -Toolbar $toolbar

    $wb.Add_Navigated({
        param($sender, $e)
        $btnBack.Enabled = $sender.CanGoBack
        $btnFwd.Enabled  = $sender.CanGoForward
        $status.Text = "$($sender.Url)"
    }.GetNewClosure())
    $afterLoadHandler = $AfterLoad
    $wb.Add_DocumentCompleted({
        param($sender, $e)
        $status.Text = "$($sender.Url)  —  ready"
        if ($null -ne $afterLoadHandler) {
            try { & $afterLoadHandler $sender } catch { Write-Log "Show-PmHtmlViewer: AfterLoad failed — $($_.Exception.Message)" }
        }
    }.GetNewClosure())

    if ($null -ne $FigureNavigator) {
        $nav = $FigureNavigator
        $wb.Add_Navigating({
            param($sender, $e)
            try {
                $u = "$($e.Url)"
                if ($u -match '(?i)pmfig:([0-9]+)-([0-9]+)') {
                    $e.Cancel = $true
                    $figNo = "$($Matches[1])-$($Matches[2])"
                    Write-Log "Show-PmHtmlViewer: figure link -> Figure $figNo"
                    & $nav $figNo
                }
            } catch {
                Write-Log "Show-PmHtmlViewer: figure navigation failed — $($_.Exception.Message)"
            }
        }.GetNewClosure())
    }

    if ($Path) {
        $uri = $Path
        try { $uri = (New-Object System.Uri -ArgumentList $Path).AbsoluteUri } catch { }
        $wb.Navigate($uri)
        $status.Text = "Loading $Path ..."
    } else {
        $wb.DocumentText = $Html
        $status.Text = "In-app HTML view — click Open in Browser for an external window."
    }

    $viewers = $script:pmHtmlViewers
    $form.Add_FormClosed({
        try { if ($viewers) { [void]$viewers.Remove($key) } } catch { }
    }.GetNewClosure())

    $script:pmHtmlViewers[$key] = $form
    Apply-UiTheme -Root $form
    if ($global:PM_HEADLESS) { return $form }
    $form.Show()
}

function Show-PmSpreadsheetViewer {
    # In-app read-only viewer for the generated .xlsx/.csv files.  .xlsx is
    # read directly from the ZIP/XML parts (no Excel involved); .csv goes
    # through the quote-aware PmCsvReader.  One tab per worksheet.
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path $Path)) {
        [System.Windows.Forms.MessageBox]::Show("File not found:`r`n$Path", "Spreadsheet Viewer", "OK", "Warning")
        return
    }

    # Reuse an already-open viewer for the same file.
    if (-not $script:pmSpreadViewers) { $script:pmSpreadViewers = @{} }
    $key = $Path.ToLowerInvariant()
    if ($script:pmSpreadViewers.ContainsKey($key)) {
        $existing = $script:pmSpreadViewers[$key]
        if ($existing -and -not $existing.IsDisposed) {
            $existing.WindowState = 'Normal'; $existing.Activate(); $existing.BringToFront(); return
        }
    }

    $ext    = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    $sheets = @()
    try {
        if ($ext -eq '.xlsx') { $sheets = @([PmXlsxReader]::ReadWorkbook($Path)) }
        else                  { $sheets = @([PmCsvReader]::ReadFile($Path)) }
    } catch {
        Write-Log "Show-PmSpreadsheetViewer: read failed for $Path — $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show("Could not read spreadsheet:`r`n$($_.Exception.Message)", "Spreadsheet Viewer", "OK", "Error")
        return
    }
    if ($sheets.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("No sheets found in:`r`n$Path", "Spreadsheet Viewer", "OK", "Warning")
        return
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "$([System.IO.Path]::GetFileName($Path)) — Parts Management Viewer"
    $form.Size = New-Object System.Drawing.Size(1100, 760)
    $form.MinimumSize = New-Object System.Drawing.Size(640, 480)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'Sizable'
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # Dock order: Fill first, then Bottom, then Top LAST.
    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = 'Fill'
    $tabs.Multiline = $true
    $tabs.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $form.Controls.Add($tabs)

    $status = New-Object System.Windows.Forms.Label
    $status.Dock = 'Bottom'
    $status.Height = 22
    $status.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $status.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $status.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $status.Padding = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)
    $form.Controls.Add($status)

    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Dock = 'Top'
    $toolbar.Height = 46
    $toolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $toolbar.WrapContents = $false
    $toolbar.AutoScroll = $true
    $toolbar.Padding = New-Object System.Windows.Forms.Padding(8, 7, 8, 0)
    $toolbar.BackColor = [System.Drawing.Color]::FromArgb(236,240,241)
    $form.Controls.Add($toolbar)

    $btnExcel = New-Button "Open in Excel" {
        try { Start-Process $Path } catch {
            [System.Windows.Forms.MessageBox]::Show("Could not open Excel: $($_.Exception.Message)", "Spreadsheet Viewer", "OK", "Warning")
        }
    } -Style 'Secondary' -Width 120 -Height 28 -TextAlign MiddleCenter
    $btnExcel.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnExcel)

    $btnRefresh = New-Button "Reload" {
        try {
            $updated = if ($ext -eq '.xlsx') { @([PmXlsxReader]::ReadWorkbook($Path)) } else { @([PmCsvReader]::ReadFile($Path)) }
            if ($updated.Count -gt 0) {
                $tabs.TabPages.Clear()
                Add-PmSheetTabs -Tabs $tabs -Sheets $updated -StatusLabel $status -GridDecorator $spreadDecorator
            }
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Reload failed: $($_.Exception.Message)", "Spreadsheet Viewer", "OK", "Error")
        }
    } -Style 'Ghost' -Width 90 -Height 28 -TextAlign MiddleCenter
    $btnRefresh.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnRefresh)

    $btnClose = New-Button "Close" { try { $form.Close() } catch { } } -Style 'Secondary' -Width 90 -Height 28 -TextAlign MiddleCenter
    $toolbar.Controls.Add($btnClose)
    Set-PmToolbarButtons -Toolbar $toolbar

    # ---- search / filter box -------------------------------------------
    $lblFind = New-Object System.Windows.Forms.Label
    $lblFind.Text = "Find:"
    $lblFind.AutoSize = $true
    $lblFind.Margin = New-Object System.Windows.Forms.Padding(10, 8, 2, 0)
    $lblFind.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $toolbar.Controls.Add($lblFind)

    $txtFind = New-Object System.Windows.Forms.TextBox
    $txtFind.Width = 220
    $txtFind.Margin = New-Object System.Windows.Forms.Padding(0, 3, 6, 0)
    $toolbar.Controls.Add($txtFind)

    $btnFindClear = New-Button "Clear" {
        $txtFind.Text = ''
    } -Style 'Ghost' -Width 60 -Height 28 -TextAlign MiddleCenter
    $btnFindClear.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 0)
    $toolbar.Controls.Add($btnFindClear)

    # One decorator for both the initial load and Reload: copy menu, figure
    # links in book columns, double-click/double-right-click to pick figures.
    $spreadDecorator = {
        param($Grid, $SheetName)
        Add-PmGridCopyMenu -Grid $Grid -ExtraBuilder {
            param($Menu)
            $sep = New-Object System.Windows.Forms.ToolStripSeparator
            [void]$Menu.Items.Add($sep)
            $miOpenFig = New-Object System.Windows.Forms.ToolStripMenuItem("Open Figure(s) in This Cell…")
            [void]$Menu.Items.Add($miOpenFig)
            $miOpenFig.Add_Click({
                try {
                    if ($Grid.SelectedCells.Count -eq 0) { return }
                    $cell = $Grid.SelectedCells[0]
                    $colHeader = "$($Grid.Columns[$cell.ColumnIndex].HeaderText)"
                    Open-PmPartsRoomFigures -CellText "$($cell.Value)" -BookName $colHeader
                } catch {
                    Write-Log "Parts Room figure open failed: $($_.Exception.Message)"
                }
            }.GetNewClosure())
        }.GetNewClosure()

        # Figure-bearing cells are styled as links.
        $Grid.Add_CellFormatting({
            param($s, $e)
            try {
                if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
                if (Test-PmFigureCellText "$($e.Value)") {
                    $e.CellStyle.ForeColor = [System.Drawing.Color]::FromArgb(0, 102, 204)
                    $e.CellStyle.Font = New-Object System.Drawing.Font($s.Font.FontFamily, $s.Font.Size, [System.Drawing.FontStyle]::Underline)
                }
            } catch { }
        }.GetNewClosure())

        # Double-click a figure cell to choose which drawings to open.
        $Grid.Add_CellDoubleClick({
            param($s, $e)
            try {
                if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
                $v = "$($s.Rows[$e.RowIndex].Cells[$e.ColumnIndex].Value)"
                if (-not (Test-PmFigureCellText $v)) { return }
                $colHeader = "$($s.Columns[$e.ColumnIndex].HeaderText)"
                Open-PmPartsRoomFigures -CellText $v -BookName $colHeader
            } catch {
                Write-Log "Parts Room figure open failed: $($_.Exception.Message)"
            }
        }.GetNewClosure())
    }.GetNewClosure()

    $txtFind.Add_TextChanged({
        try { Set-PmGridFilter -TabControl $tabs -Text "$($txtFind.Text)" -StatusLabel $status } catch { }
    }.GetNewClosure())
    $tabs.Add_SelectedIndexChanged({
        try { Set-PmGridFilter -TabControl $tabs -Text "$($txtFind.Text)" -StatusLabel $status } catch { }
    }.GetNewClosure())

    Add-PmSheetTabs -Tabs $tabs -Sheets $sheets -StatusLabel $status -GridDecorator $spreadDecorator
    $status.Text = "Read-only view — $([System.IO.Path]::GetFullPath($Path)) — use Open in Excel to edit. Double-click a figure cell to open drawings."

    $viewers = $script:pmSpreadViewers
    $form.Add_FormClosed({
        try { if ($viewers) { [void]$viewers.Remove($key) } } catch { }
    }.GetNewClosure())

    $script:pmSpreadViewers[$key] = $form
    Apply-UiTheme -Root $form
    if ($global:PM_HEADLESS) { return $form }
    $form.Show()
}

function New-PmSectionMapFromNamesFile {
    # Builds an ordered "Section N" -> "<name>" map from a SectionNames.txt
    # (lines look like "Section 3 ICS-3 Reader System Components").
    # Stored into Config.json at book-creation time so the app never needs
    # to re-read the txt for new books.
    param([string]$Path)

    $map = [ordered]@{}
    if (-not $Path -or -not (Test-Path $Path)) { return $map }
    foreach ($line in (Get-Content -Path $Path -ErrorAction SilentlyContinue)) {
        if ("$line" -match '^Section\s+(\d+)\s*[-:]?\s*(.*)$') {
            $map["Section $($Matches[1])"] = "$($Matches[2])".Trim()
        }
    }
    return $map
}

function Get-PmBookSectionNames {
    # Section display names for a book, cheapest source first:
    #   1. Config.json -> Books.<book>.SectionMap  (written at download time;
    #      already in memory, zero file I/O)
    #   2. the legacy SectionNames.txt (parsed once per file version, cached)
    # Returns a hashtable: "Section 3" -> "<name>".
    param([string]$BookName, [string]$BookDir = '')

    $map = @{}
    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }

    if ($BookName -and $cfg -and $cfg.Books) {
        $bp = $cfg.Books.PSObject.Properties[$BookName]
        if ($bp -and $bp.Value.PSObject.Properties['SectionMap'] -and $bp.Value.SectionMap) {
            foreach ($p in $bp.Value.SectionMap.PSObject.Properties) {
                if (-not [string]::IsNullOrWhiteSpace("$($p.Value)")) { $map["$($p.Name)"] = "$($p.Value)" }
            }
            if ($map.Count -gt 0) { return $map }
        }
    }

    if (-not $BookDir) {
        $vol = ''
        if ($BookName -and $cfg -and $cfg.Books -and $cfg.Books.PSObject.Properties[$BookName]) {
            $vol = "$($cfg.Books.PSObject.Properties[$BookName].Value.VolumesToUrlCsvPath)"
        }
        $pbd = if ($cfg) { "$($cfg.PartsBooksDirectory)" } else { '' }
        $BookDir = Get-PmBookDirectory -BookName $BookName -VolumesToUrlCsvPath $vol -PartsBooksDirectory $pbd
    }

    $namesFile = Join-Path $BookDir 'SectionNames.txt'
    if (-not (Test-Path $namesFile)) { return $map }

    # Cache by path + version so repeated viewer opens cost nothing.
    if (-not $script:pmSectionNameCache) { $script:pmSectionNameCache = @{} }
    try { $stamp = (Get-Item $namesFile).LastWriteTimeUtc.Ticks } catch { $stamp = 0 }
    $cacheKey = "$namesFile|$stamp"
    if ($script:pmSectionNameCache.ContainsKey($cacheKey)) { return $script:pmSectionNameCache[$cacheKey] }

    foreach ($line in (Get-Content -Path $namesFile -ErrorAction SilentlyContinue)) {
        if ("$line" -match '^Section\s+(\d+)\s*[-:]?\s*(.*)$') {
            $map["Section $($Matches[1])"] = "$($Matches[2])".Trim()
        }
    }
    $script:pmSectionNameCache[$cacheKey] = $map
    if ($script:pmSectionNameCache.Count -gt 200) {
        $script:pmSectionNameCache = @{ $cacheKey = $map }   # prune old versions
    }
    return $map
}

function Get-PmBookSectionSheets {
    # Builds the {Name, Headers, Rows} sheet shape for every CombinedSections
    # CSV of a parts book — the exact data the .xlsx workbooks mirror.  This
    # is the "excel-less" source for the in-app book view: no Excel, no file
    # locks, and it reflects the same CSVs Update-PartsBooks refreshes.
    #
    # Returns sheets as NORMAL pipeline output (callers wrap with @(...)).
    # Do NOT add a unary comma here — double-wrapping collapsed every
    # multi-section book into one bogus "sheet" in the viewer.
    param(
        [Parameter(Mandatory)][string]$BookName,
        [string]$VolumesToUrlCsvPath = '',
        [string]$BookDirectory = ''
    )

    $bookDir = if ($BookDirectory) { $BookDirectory }
               else { Get-PmBookDirectory -BookName $BookName -VolumesToUrlCsvPath $VolumesToUrlCsvPath }
    $dir = Join-Path $bookDir 'CombinedSections'
    $sheets = New-Object System.Collections.ArrayList
    if (-not (Test-Path $dir)) { return $sheets.ToArray() }

    $files = @(Get-ChildItem -Path $dir -Filter 'Section *.csv' -File |
        Sort-Object -Property @{ Expression = { if ($_.BaseName -match '^Section (\d+)$') { [int]$Matches[1] } else { 9999 } } })

    # Pre-cross-referenced database first: one JSON per book already carries the
    # section display names AND the joined Location/QTY, so rendering needs no
    # CSV read and no parts-room lookup.
    $db = Get-PmBookDatabase -BookDir $bookDir
    if ($db -and $db.Sections) {
        foreach ($sec in @($db.Sections)) {
            $headers = [string[]]@($sec.Headers)
            $rows = New-Object System.Collections.Generic.List[object[]]
            if ($sec.Rows) {
                foreach ($r in @($sec.Rows)) {
                    $rv = @($r)
                    $vals = New-Object object[] $headers.Count
                    for ($c = 0; $c -lt $headers.Count; $c++) {
                        $vals[$c] = if ($c -lt $rv.Count) { "$($rv[$c])" } else { '' }
                    }
                    $rows.Add($vals)
                }
            }
            [void]$sheets.Add([pscustomobject]@{
                Name    = "$($sec.Name)"
                Headers = $(if ($headers.Count -gt 0) { $headers } else { @('(malformed)') })
                Rows    = $rows
                Empty   = ($rows.Count -eq 0)
            })
        }
        if ($sheets.Count -gt 0) { return $sheets.ToArray() }
    }

    # Section display names come from config (SectionMap, written at download
    # time) or the legacy SectionNames.txt — see Get-PmBookSectionNames.
    # Viewer tabs show "Section 3 - <name>".
    $sectionNames = Get-PmBookSectionNames -BookName $BookName -BookDir $bookDir

    foreach ($f in $files) {
        $headers = $null
        $rows = New-Object System.Collections.Generic.List[object[]]
        try {
            $data = @(Import-Csv -Path $f.FullName)
            if ($data.Count -gt 0) {
                $headers = [string[]]@($data[0].PSObject.Properties.Name)
                # A header row that is entirely blank means the CSV is
                # malformed (e.g. a `""` first line) — treat it as unparsable
                # instead of rendering a "(blank)" column.
                $named = @($headers | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                if ($named.Count -eq 0) { $headers = $null; $data = @() }
            }
            if ($null -ne $headers) {
                foreach ($row in $data) {
                    $vals = New-Object object[] $headers.Count
                    for ($c = 0; $c -lt $headers.Count; $c++) { $vals[$c] = "$($row.($headers[$c]))" }
                    $rows.Add($vals)
                }
            }
        } catch {
            Write-Log "Get-PmBookSectionSheets: $($f.Name) read failed — $($_.Exception.Message)"
        }
        $key = $f.BaseName
        $display = $key
        if ($sectionNames.ContainsKey($key) -and $sectionNames[$key]) {
            $display = "$key - $($sectionNames[$key])"
        }
        [void]$sheets.Add([pscustomobject]@{
            Name    = $display
            Headers = $(if ($headers) { $headers } else { @('(malformed)') })
            Rows    = $rows
            Empty   = ($rows.Count -eq 0)
        })
    }
    return $sheets.ToArray()
}

function Show-PmBookTableViewer {
    # In-app, excel-less view of one parts book: one tab per CombinedSections
    # CSV, rendered directly from the CSVs (the .xlsx workbooks are only a
    # mirror of these files).  This avoids Excel entirely for viewing — no
    # COM startup cost and no "file in use" locks.  Right-click offers
    # Copy / Select all / View Figure (REF. -> the figure HTML).
    param(
        [Parameter(Mandatory)][string]$BookName,
        [string]$VolumesToUrlCsvPath = '',
        [string]$BookDirectory = ''
    )

    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }

    # ---- Resolve the book folder, with fallbacks -------------------------
    # 1) explicit directory  2) passed Volumes path  3) <PartsBooks>\<name>
    # 4) the config's own Volumes path for this book
    # 5) a folder whose name matches the book name or its sanitized form.
    $bookDir = $null
    if ($BookDirectory) { $bookDir = $BookDirectory }
    elseif ($VolumesToUrlCsvPath) { $bookDir = Split-Path -Path $VolumesToUrlCsvPath -Parent }
    if (-not $bookDir) {
        $bookDir = Get-PmBookDirectory -BookName $BookName -VolumesToUrlCsvPath '' -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"
    }
    if (-not (Test-Path (Join-Path $bookDir 'CombinedSections'))) {
        Write-Log "Show-PmBookTableViewer: '$BookName' not found at '$bookDir' — trying config entry / folder search."
        $bp = $null
        if ($cfg -and $cfg.Books) { $bp = $cfg.Books.PSObject.Properties[$BookName] }
        if ($bp -and "$($bp.Value.VolumesToUrlCsvPath)") {
            $try = Split-Path -Path "$($bp.Value.VolumesToUrlCsvPath)" -Parent
            if (Test-Path (Join-Path $try 'CombinedSections')) { $bookDir = $try }
        }
    }
    if (-not (Test-Path (Join-Path $bookDir 'CombinedSections'))) {
        $wantNames = @($BookName, (Sanitize-BookFolderName $BookName))
        $booksRoot = "$($cfg.PartsBooksDirectory)"
        if ($booksRoot -and (Test-Path $booksRoot)) {
            foreach ($d in @(Get-ChildItem -Path $booksRoot -Directory -ErrorAction SilentlyContinue)) {
                if ($wantNames -contains $d.Name -and (Test-Path (Join-Path $d.FullName 'CombinedSections'))) {
                    $bookDir = $d.FullName
                    break
                }
            }
        }
    }
    Write-Log "Show-PmBookTableViewer: book='$BookName' dir='$bookDir' combinedSections=$((Test-Path (Join-Path $bookDir 'CombinedSections')))"

    # Reuse an already-open viewer for the same book.
    if (-not $script:pmBookViewers) { $script:pmBookViewers = @{} }
    $key = $BookName.ToLowerInvariant()
    if ($script:pmBookViewers.ContainsKey($key)) {
        $existing = $script:pmBookViewers[$key]
        if ($existing -and -not $existing.IsDisposed) {
            $existing.WindowState = 'Normal'; $existing.Activate(); $existing.BringToFront(); return
        }
    }

    $sheets = @(Get-PmBookSectionSheets -BookName $BookName -VolumesToUrlCsvPath $VolumesToUrlCsvPath -BookDirectory $bookDir)
    if ($sheets.Count -eq 0) {
        Write-Log "Show-PmBookTableViewer: no CombinedSections data for '$BookName' (bookDir=$bookDir)"
        if (-not $global:PM_HEADLESS) {
            [System.Windows.Forms.MessageBox]::Show(
                "No section data found for:`r`n$BookName`r`n`r`nBook folder:`r`n$bookDir`r`n`r`nRun 'Update Parts Books' or 'Create Parts Book' first.",
                "Parts Book", "OK", "Warning")
        }
        return
    }

    # Optional legacy workbook for the "Open in Excel" escape hatch.
    $xlsxPath = Get-ChildItem -Path $bookDir -Filter "*.xlsx" -File -ErrorAction SilentlyContinue |
                Select-Object -First 1 -ExpandProperty FullName

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "$BookName — Parts Book"
    $form.Size = New-Object System.Drawing.Size(1100, 760)
    $form.MinimumSize = New-Object System.Drawing.Size(640, 480)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'Sizable'
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # Dock order: Fill first, then Bottom, then Top LAST.
    # Single-row tabs: WinForms stacks MULTILINE tab rows bottom-up (the
    # newest row is inserted ABOVE the previous one), so a multi-row strip
    # cannot be shown in row-major order.  Navigation for books with many
    # sections happens through the ordered Section selector in the toolbar.
    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = 'Fill'
    $tabs.Multiline = $false
    $tabs.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $form.Controls.Add($tabs)

    $status = New-Object System.Windows.Forms.Label
    $status.Dock = 'Bottom'
    $status.Height = 22
    $status.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $status.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $status.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $status.Padding = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)
    $form.Controls.Add($status)

    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Dock = 'Top'
    $toolbar.Height = 46
    $toolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $toolbar.WrapContents = $false
    $toolbar.AutoScroll = $true
    $toolbar.Padding = New-Object System.Windows.Forms.Padding(8, 7, 8, 0)
    $toolbar.BackColor = [System.Drawing.Color]::FromArgb(236,240,241)
    $form.Controls.Add($toolbar)

    if ($xlsxPath) {
        $btnExcel = New-Button "Open in Excel" {
            try { Start-Process $xlsxPath } catch {
                [System.Windows.Forms.MessageBox]::Show("Could not open Excel: $($_.Exception.Message)", "Parts Book", "OK", "Warning")
            }
        } -Style 'Secondary' -Width 120 -Height 28 -TextAlign MiddleCenter
        $btnExcel.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
        $toolbar.Controls.Add($btnExcel)
    }

    $btnFolder = New-Button "Open Book Folder" {
        try { if (Test-Path $bookDir) { Start-Process $bookDir } }
        catch { }
    } -Style 'Ghost' -Width 140 -Height 28 -TextAlign MiddleCenter
    $btnFolder.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnFolder)

    $btnReload = New-Button "Reload" {
        try {
            # Re-resolve through the viewer's own folder logic, so a book that
            # was located via the fallback search reloads from the same dir.
            $fresh = @(Get-PmBookSectionSheets -BookName $BookName -VolumesToUrlCsvPath $VolumesToUrlCsvPath -BookDirectory $bookDir)
            if ($fresh.Count -gt 0) {
                $tabs.TabPages.Clear()
                Add-PmSheetTabs -Tabs $tabs -Sheets $fresh -StatusLabel $status -GridDecorator $gridDecorator
                Update-PmSectionSelector -Combo $cmbSection -Sheets $fresh
            }
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Reload failed: $($_.Exception.Message)", "Parts Book", "OK", "Error")
        }
    } -Style 'Ghost' -Width 90 -Height 28 -TextAlign MiddleCenter
    $btnReload.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnReload)

    # Repair path: re-convert the figure HTMLs to CSVs and re-merge the
    # sections WITHOUT re-downloading anything.  Useful when a book was built
    # while figure pages were unreachable/changed, leaving empty sections.
    $btnRebuild = New-Button "Rebuild Book Data" {
        try {
            $hdir = Join-Path $bookDir 'HTML and CSV Files'
            $converted = 0; $skipped = 0; $failed = 0
            if (Test-Path $hdir) {
                foreach ($fh in @(Get-ChildItem $hdir -Filter '*.html' -File)) {
                    try {
                        # Re-embed the view block; the merged data is rebuilt
                        # from the HTML itself (no per-figure CSV any more).
                        Optimize-PmFigureHtmlFile -Path $fh.FullName -Force | Out-Null
                        $converted++
                    } catch {
                        # Drawing-only pages (SVG, no parts table) legitimately
                        # have nothing to convert.
                        $failed++
                    }
                }
            }
            $prCsv = Get-ChildItem -Path $script:config.PartsRoomDirectory -Filter '*.csv' -File -ErrorAction SilentlyContinue |
                     Select-Object -First 1 -ExpandProperty FullName
            $combined = Merge-PartsBookSections -SourceDir $bookDir -SiteCsvPath $prCsv -PartsBookName (Sanitize-BookFolderName $BookName)
            # refresh the pre-cross-referenced database for this book
            Write-PmBookDatabase -BookDir $bookDir -BookName $BookName | Out-Null

            # One-time migration: persist section names into Config.json so
            # the legacy SectionNames.txt file is no longer needed.
            try {
                $cfgNow = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
                $bpEntry = if ($cfgNow -and $cfgNow.Books) { $cfgNow.Books.PSObject.Properties[$BookName] } else { $null }
                if ($bpEntry -and -not $bpEntry.Value.PSObject.Properties['SectionMap']) {
                    $map = New-PmSectionMapFromNamesFile -Path (Join-Path $bookDir 'SectionNames.txt')
                    if ($map.Count -gt 0) {
                        $bpEntry.Value | Add-Member -NotePropertyName SectionMap -NotePropertyValue $map -Force
                        Save-PmConfig
                        Write-Log "Book rebuild: persisted SectionMap for '$BookName' ($($map.Count) section(s)) into Config.json"
                    }
                }
            } catch { Write-Log "Book rebuild: SectionMap persist skipped — $($_.Exception.Message)" }

            $fresh = @(Get-PmBookSectionSheets -BookName $BookName -VolumesToUrlCsvPath $VolumesToUrlCsvPath -BookDirectory $BookDirectory)
            if ($fresh.Count -gt 0) {
                $tabs.TabPages.Clear()
                Add-PmSheetTabs -Tabs $tabs -Sheets $fresh -StatusLabel $status -GridDecorator $gridDecorator
                Update-PmSectionSelector -Combo $cmbSection -Sheets $fresh
            }
            Write-Log "Book rebuild: $BookName — pages refreshed=$converted failed=$failed, sections=$($fresh.Count)"
            [System.Windows.Forms.MessageBox]::Show(
                "Rebuilt from the downloaded HTML:`r`n`r`nFigure pages refreshed: $converted`r`nPages without a parts table: $failed`r`nSections: $($fresh.Count)",
                "Rebuild Book", "OK", "Information")
        } catch {
            Write-Log "Book rebuild failed for $($BookName): $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show("Rebuild failed:`r`n$($_.Exception.Message)", "Rebuild Book", "OK", "Error")
        }
    } -Style 'Secondary' -Width 140 -Height 28 -TextAlign MiddleCenter
    $btnRebuild.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($btnRebuild)

    $btnClose = New-Button "Close" { try { $form.Close() } catch { } } -Style 'Secondary' -Width 90 -Height 28 -TextAlign MiddleCenter
    $toolbar.Controls.Add($btnClose)
    Set-PmToolbarButtons -Toolbar $toolbar

    # ---- search / filter box -------------------------------------------
    $lblFind = New-Object System.Windows.Forms.Label
    $lblFind.Text = "Find:"
    $lblFind.AutoSize = $true
    $lblFind.Margin = New-Object System.Windows.Forms.Padding(10, 8, 2, 0)
    $lblFind.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $toolbar.Controls.Add($lblFind)

    $txtFind = New-Object System.Windows.Forms.TextBox
    $txtFind.Width = 220
    $txtFind.Margin = New-Object System.Windows.Forms.Padding(0, 3, 6, 0)
    $toolbar.Controls.Add($txtFind)

    $btnFindClear = New-Button "Clear" {
        $txtFind.Text = ''
    } -Style 'Ghost' -Width 60 -Height 28 -TextAlign MiddleCenter
    $btnFindClear.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 0)
    $toolbar.Controls.Add($btnFindClear)

    $txtFind.Add_TextChanged({
        try { Set-PmGridFilter -TabControl $tabs -Text "$($txtFind.Text)" -StatusLabel $status } catch { }
    }.GetNewClosure())
    $tabs.Add_SelectedIndexChanged({
        try { Set-PmGridFilter -TabControl $tabs -Text "$($txtFind.Text)" -StatusLabel $status } catch { }
    }.GetNewClosure())

    # Ordered section selector — the reliable way to jump between sections of
    # a book with many sections (the tab strip stays a single ordered row).
    $lblSection = New-Object System.Windows.Forms.Label
    $lblSection.Text = "Section:"
    $lblSection.AutoSize = $true
    $lblSection.Margin = New-Object System.Windows.Forms.Padding(10, 8, 2, 0)
    $lblSection.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $toolbar.Controls.Add($lblSection)

    $cmbSection = New-Object System.Windows.Forms.ComboBox
    $cmbSection.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbSection.Width = 320
    $cmbSection.Margin = New-Object System.Windows.Forms.Padding(0, 3, 6, 0)
    $toolbar.Controls.Add($cmbSection)

    $cmbSection.Add_SelectedIndexChanged({
        try {
            if ($cmbSection.SelectedIndex -ge 0 -and $cmbSection.SelectedIndex -lt $tabs.TabPages.Count -and
                $tabs.SelectedIndex -ne $cmbSection.SelectedIndex) {
                $tabs.SelectedIndex = $cmbSection.SelectedIndex
            }
        } catch { }
    }.GetNewClosure())
    $tabs.Add_SelectedIndexChanged({
        try {
            if ($cmbSection.SelectedIndex -ne $tabs.SelectedIndex -and
                $tabs.SelectedIndex -ge 0 -and $tabs.SelectedIndex -lt $cmbSection.Items.Count) {
                $cmbSection.SelectedIndex = $tabs.SelectedIndex
            }
        } catch { }
    }.GetNewClosure())

    # ---- per-grid behavior: copy menu, clickable REF. links, View Figure --
    # The REF. column is rendered as a link (never shows the .csv suffix);
    # clicking it opens the figure HTML — for the row's own figure with that
    # row highlighted, and for "See Figure x-y" rows the referenced figure.
    $gridDecorator = {
        param($Grid, $SheetName)
        # Attach the book context to the CONTROL itself.  Handlers then read
        # the grid's Tag instead of relying on closure capture, which makes
        # REF clicks work no matter how the window was created.
        $Grid.Tag = @{ BookName = $BookName; BookDir = $bookDir }
        Add-PmGridCopyMenu -Grid $Grid -ExtraBuilder {
            param($Menu)
            $sep = New-Object System.Windows.Forms.ToolStripSeparator
            [void]$Menu.Items.Add($sep)
            $miFig = New-Object System.Windows.Forms.ToolStripMenuItem("View Figure for Row")
            [void]$Menu.Items.Add($miFig)
            $miFig.Add_Click({
                try {
                    if ($Grid.SelectedCells.Count -eq 0) { return }
                    $refCol = -1
                    for ($c = 0; $c -lt $Grid.Columns.Count; $c++) {
                        if ("$($Grid.Columns[$c].HeaderText)" -match '^REF\.?') { $refCol = $c; break }
                    }
                    if ($refCol -lt 0) {
                        if (-not $global:PM_HEADLESS) { [System.Windows.Forms.MessageBox]::Show("This sheet has no REF. column.", "Parts Book", "OK", "Information") }
                        return
                    }
                    $rowIdx = $Grid.SelectedCells[0].RowIndex
                    $v = "$($Grid.Rows[$rowIdx].Cells[$refCol].Value)"
                    if ($v -notmatch '(?i)figure\s*\d+\s*-\s*\d+') {
                        if (-not $global:PM_HEADLESS) { [System.Windows.Forms.MessageBox]::Show("This row has no figure reference.", "Parts Book", "OK", "Information") }
                        return
                    }
                    $no = ''
                    for ($c = 0; $c -lt $Grid.Columns.Count; $c++) {
                        if ("$($Grid.Columns[$c].HeaderText)" -match '^NO\.?$') { $no = "$($Grid.Rows[$rowIdx].Cells[$c].Value)"; break }
                    }
                    if ($v -match '(?i)^\s*see\s') { $no = '' }   # pointer row: referenced figure, no highlight
                    $tag = if ($Grid.Tag -is [hashtable]) { $Grid.Tag } else { @{ BookName = $BookName; BookDir = $bookDir } }
                    Write-Log "Book figure menu: ref='$v' no='$no' book='$($tag.BookName)' dir='$($tag.BookDir)'"
                    $refs = @(Get-PmFigureRefsFromCell $v)
                    if ($refs.Count -gt 1) {
                        # A cell can list several figures — let the technician choose.
                        $pick = Show-PmFigurePicker -Title "Open Figures — $($tag.BookName)" -Figures $refs
                        if ($null -eq $pick) { return }
                        foreach ($r2 in @($pick)) {
                            Open-PmBookFigure -BookName "$($tag.BookName)" -BookDir "$($tag.BookDir)" -FigureRef $r2 | Out-Null
                        }
                        return
                    }
                    Open-PmBookFigure -BookName "$($tag.BookName)" -BookDir "$($tag.BookDir)" -FigureRef $v -No $no | Out-Null
                } catch {
                    Write-Log "Parts Book figure view failed: $($_.Exception.Message)"
                }
            }.GetNewClosure())
        }.GetNewClosure()

        # REF. cells render as links (strip the .csv suffix for display only).
        $Grid.Add_CellFormatting({
            param($s, $e)
            try {
                if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
                if ("$($s.Columns[$e.ColumnIndex].HeaderText)" -notmatch '^REF\.?$') { return }
                $v = "$($e.Value)"
                if ($v -match '(?i)figure\s*\d+\s*-\s*\d+') {
                    $disp = ($v -replace '\.csv$', '')
                    # Books merged before the converter fix contain glued
                    # refs ("See Figure 18-1Figure 18-2"); separate them for
                    # display so the cell reads "See Figure 18-1 | Figure 18-2".
                    $disp = $disp -replace '\s*\|\s*', ' | '
                    $disp = [regex]::Replace($disp, '(?i)(figure\s*\d+\s*-\s*\d+)(?=figure\s*\d+\s*-\s*\d+)', '$1 | ')
                    $e.Value = $disp.Trim()
                    $e.CellStyle.ForeColor = [System.Drawing.Color]::FromArgb(0, 102, 204)
                    $e.CellStyle.Font = New-Object System.Drawing.Font($s.Font.FontFamily, $s.Font.Size, [System.Drawing.FontStyle]::Underline)
                }
            } catch { }
        }.GetNewClosure())

        # Clicking a REF. cell opens the figure.
        $Grid.Add_CellClick({
            param($s, $e)
            try {
                if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
                if ("$($s.Columns[$e.ColumnIndex].HeaderText)" -notmatch '^REF\.?$') { return }
                $ref = "$($s.Rows[$e.RowIndex].Cells[$e.ColumnIndex].Value)"
                if ($ref -notmatch '(?i)figure\s*\d+\s*-\s*\d+') { return }
                $no = ''
                for ($c = 0; $c -lt $s.Columns.Count; $c++) {
                    if ("$($s.Columns[$c].HeaderText)" -match '^NO\.?$') { $no = "$($s.Rows[$e.RowIndex].Cells[$c].Value)"; break }
                }
                if ($ref -match '(?i)^\s*see\s') { $no = '' }
                $tag = if ($s.Tag -is [hashtable]) { $s.Tag } else { @{ BookName = $BookName; BookDir = $bookDir } }
                Write-Log "Book REF click: ref='$ref' no='$no' book='$($tag.BookName)' dir='$($tag.BookDir)'"
                $refs = @(Get-PmFigureRefsFromCell $ref)
                if ($refs.Count -gt 1) {
                    $pick = Show-PmFigurePicker -Title "Open Figures — $($tag.BookName)" -Figures $refs
                    if ($null -eq $pick) { return }
                    foreach ($r2 in @($pick)) {
                        Open-PmBookFigure -BookName "$($tag.BookName)" -BookDir "$($tag.BookDir)" -FigureRef $r2 | Out-Null
                    }
                    return
                }
                Open-PmBookFigure -BookName "$($tag.BookName)" -BookDir "$($tag.BookDir)" -FigureRef $ref -No $no | Out-Null
            } catch {
                Write-Log "Parts Book REF link failed: $($_.Exception.Message)"
            }
        }.GetNewClosure())
    }.GetNewClosure()

    Add-PmSheetTabs -Tabs $tabs -Sheets $sheets -StatusLabel $status -GridDecorator $gridDecorator
    Update-PmSectionSelector -Combo $cmbSection -Sheets $sheets
    $hdir     = Join-Path $bookDir 'HTML and CSV Files'
    $htmlN    = @(Get-ChildItem $hdir -Filter '*.html' -File -ErrorAction SilentlyContinue).Count
    $figCsvN  = @(Get-ChildItem $hdir -Filter 'Figure *.csv' -File -ErrorAction SilentlyContinue).Count
    $emptyN   = @($sheets | Where-Object { $_.Empty }).Count
    $status.Text = "Sections: $($sheets.Count)  •  figures: $figCsvN csv / $htmlN html  •  empty sections: $emptyN  •  click a REF. to open the drawing; right-click for Copy / View Figure."
    if ($emptyN -gt 0) {
        $status.ForeColor = [System.Drawing.Color]::FromArgb(179,38,30)
        $status.Text += "   (empty sections: use 'Rebuild Book Data')"
    }

    $viewers = $script:pmBookViewers
    $form.Add_FormClosed({
        try { if ($viewers) { [void]$viewers.Remove($key) } } catch { }
    }.GetNewClosure())

    $script:pmBookViewers[$key] = $form
    Apply-UiTheme -Root $form
    if ($global:PM_HEADLESS) { return $form }
    $form.Show()
}

function Update-PmPartsBookButtons {
    # Adds a button (to the Parts Books tab panel) for every configured book
    # that has a CombinedSections folder and does not have a button yet.
    # Called at startup, by the "Refresh Books" button, and right after the
    # Parts Book Creator closes — so a newly created book appears without an
    # app restart.  Returns the number of buttons added.
    param($Panel)
    if ($null -eq $Panel -or $Panel.IsDisposed) { return 0 }

    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    if ($null -eq $cfg -or $null -eq $cfg.Books) { return 0 }

    $existing = @{}
    foreach ($c in $Panel.Controls) {
        if ($c -is [System.Windows.Forms.Button] -and $c.Tag -is [hashtable] -and $c.Tag.ContainsKey('Name')) {
            $existing["$($c.Tag.Name)"] = $true
        }
    }

    $added = 0
    foreach ($bookProp in $cfg.Books.PSObject.Properties) {
        $bookName = $bookProp.Name
        if ($existing.ContainsKey($bookName)) { continue }
        $volumesCsvPath = "$($bookProp.Value.VolumesToUrlCsvPath)"
        $bookDir = Get-PmBookDirectory -BookName $bookName -VolumesToUrlCsvPath $volumesCsvPath -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"
        if (-not (Test-Path (Join-Path $bookDir 'CombinedSections'))) {
            Write-Log "Update-PmPartsBookButtons: skipping '$bookName' — no CombinedSections folder at '$bookDir'"
            continue
        }
        # The Tag carries BOTH the display name and the config's Volumes-to-URL
        # path: the viewer then resolves the folder exactly the same way the
        # button list did (folder names may differ from config keys when
        # Sanitize-BookFolderName rewrote invalid characters).
        $button = New-Button $bookName -Action {
            $tag = $this.Tag
            Write-Log "Button clicked for book: $($tag.Name) (volumesCsv='$($tag.Volumes)')"
            try {
                Show-PmBookTableViewer -BookName $tag.Name -VolumesToUrlCsvPath $tag.Volumes
            } catch {
                Write-Log "Book view failed for $($tag.Name): $($_.Exception.GetType().Name): $($_.Exception.Message)"
                Write-Log "Book view stack: $($_.ScriptStackTrace)"
                [System.Windows.Forms.MessageBox]::Show(
                    "Could not open book view:`r`n$($_.Exception.Message)", "Parts Book", "OK", "Error")
            }
        } -Tag @{ Name = $bookName; Volumes = $volumesCsvPath } -Style 'Ghost'
        $Panel.Controls.Add($button)
        $added++
    }
    if ($added -gt 0) {
        Write-Log "Parts Books tab: added $added book button(s)."
        try { Invoke-ResponsiveRefresh } catch { }
    }
    return $added
}

function Update-PmSectionSelector {
    # Fills the ordered Section combo from the current sheet list (initial
    # load, Reload and Rebuild all go through here).
    param($Combo, $Sheets)
    if ($null -eq $Combo) { return }
    try {
        $Combo.SelectedIndex = -1
        $Combo.Items.Clear()
        foreach ($s in @($Sheets)) { [void]$Combo.Items.Add("$($s.Name)") }
        if ($Combo.Items.Count -gt 0) { $Combo.SelectedIndex = 0 }
    } catch { }
}

function Add-PmSheetTabs {
    # Builds one read-only DataGridView tab per sheet (shared by the initial
    # load and the Reload button).  Rows are capped so a pathological file
    # can't hang the UI.  $GridDecorator (optional) is invoked once per grid
    # as  & $GridDecorator $grid <sheetName>  so callers can attach context
    # menus or extra wiring.
    param($Tabs, $Sheets, $StatusLabel, [int]$MaxRows = 20000, [scriptblock]$GridDecorator = $null)

    foreach ($sheet in @($Sheets)) {
        $dt = New-Object System.Data.DataTable
        $used = @{}
        foreach ($h in @($sheet.Headers)) {
            $name = "$h"
            if ([string]::IsNullOrWhiteSpace($name)) { $name = '(blank)' }
            if ($used.ContainsKey($name)) {
                $used[$name]++
                $name = "$name ($($used[$name]))"
            } else {
                $used[$name] = 0
            }
            [void]$dt.Columns.Add($name)
        }
        $colCount = $dt.Columns.Count
        if ($colCount -eq 0) { [void]$dt.Columns.Add('A') }

        $truncated = $false
        $rowNo = 0
        foreach ($row in @($sheet.Rows)) {
            if ($rowNo -ge $MaxRows) { $truncated = $true; break }
            # pad/trim ragged rows to the column count (DataTable.Rows.Add
            # throws when the value array is longer than the columns)
            $vals = New-Object object[] $colCount
            for ($c = 0; $c -lt $colCount; $c++) {
                $vals[$c] = $(if ($c -lt $row.Count) { "$($row[$c])" } else { '' })
            }
            [void]$dt.Rows.Add($vals)
            $rowNo++
        }

        $grid = New-Object System.Windows.Forms.DataGridView
        $grid.Dock = 'Fill'
        # Bind a DataView (not the DataTable) so the viewer search can set a
        # RowFilter without rebuilding the grid.
        $view = New-Object System.Data.DataView($dt)
        $grid.DataSource = $view
        $grid.ReadOnly = $true
        $grid.AllowUserToAddRows = $false
        $grid.AllowUserToDeleteRows = $false
        $grid.AllowUserToOrderColumns = $true
        $grid.RowHeadersVisible = $false
        $grid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::CellSelect
        $grid.BackgroundColor = [System.Drawing.Color]::White
        $grid.GridColor = [System.Drawing.Color]::FromArgb(200,205,212)
        $grid.BorderStyle = [System.Windows.Forms.BorderStyle]::None
        $grid.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells
        $grid.AutoSizeRowsMode = [System.Windows.Forms.DataGridViewAutoSizeRowsMode]::None

        if ($null -ne $GridDecorator) { & $GridDecorator $grid "$($sheet.Name)" }

        $tab = New-Object System.Windows.Forms.TabPage
        $tab.Text = "$($sheet.Name)"
        if ($sheet.PSObject.Properties['Empty'] -and $sheet.Empty) { $tab.Text += " — empty" }
        if ($truncated) { $tab.Text += " *" }
        $tab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
        $tab.Controls.Add($grid)
        $Tabs.TabPages.Add($tab) | Out-Null
    }
    if ($StatusLabel -and @($Sheets).Count -gt 0) {
        $first = @($Sheets)[0]
        $StatusLabel.Text = "Sheet: $($first.Name) — $($first.Headers.Count) columns"
    }
}

function Set-PmClipboardText {
    # Clipboard write with a retry — the clipboard can transiently fail when
    # another process (Explorer, Excel) holds it.
    param([string]$Text)
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try { [System.Windows.Forms.Clipboard]::SetText($Text); return $true }
        catch { Start-Sleep -Milliseconds 80 }
    }
    return $false
}

function Add-PmGridCopyMenu {
    # Right-click menu for the in-app table grids: copy the selected cells,
    # copy the row under the cursor, select all.  $ExtraBuilder (optional)
    # is invoked with the ContextMenuStrip so callers can add their own
    # items (e.g. "View Figure").
    param([System.Windows.Forms.DataGridView]$Grid, [scriptblock]$ExtraBuilder = $null)

    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $miCopyCells = New-Object System.Windows.Forms.ToolStripMenuItem("Copy selected cell(s)")
    $miCopyRow   = New-Object System.Windows.Forms.ToolStripMenuItem("Copy entire row")
    $miSelectAll = New-Object System.Windows.Forms.ToolStripMenuItem("Select all")

    $miCopyCells.Add_Click({
        try {
            if ($Grid.SelectedCells.Count -eq 0) { return }
            $content = $Grid.GetClipboardContent()
            if ($content) { [System.Windows.Forms.Clipboard]::SetDataObject($content, $true) }
        } catch { }
    }.GetNewClosure())
    $miCopyRow.Add_Click({
        try {
            if ($Grid.SelectedCells.Count -eq 0) { return }
            $rowIdx = $Grid.SelectedCells[0].RowIndex
            $cells  = @()
            foreach ($cell in $Grid.Rows[$rowIdx].Cells) {
                $cells += "$($cell.Value)"
            }
            [void](Set-PmClipboardText -Text ($cells -join "`t"))
        } catch { }
    }.GetNewClosure())
    $miSelectAll.Add_Click({
        try { $Grid.SelectAll() } catch { }
    }.GetNewClosure())

    [void]$menu.Items.Add($miCopyCells)
    [void]$menu.Items.Add($miCopyRow)
    [void]$menu.Items.Add($miSelectAll)
    if ($null -ne $ExtraBuilder) { & $ExtraBuilder $menu }
    $Grid.ContextMenuStrip = $menu
}

function Test-PmFigureCellText {
    # True when a cell looks like a figure reference list.  Handles
    #   "Figure 3-1", "See Figure 3-5", "Figure 2-3 | Figure 3-1",
    #   and the bare-pair legacy form "Figure 2-11|2-8" or "2-16|2-19".
    param([string]$Text)
    $t = "$Text".Trim()
    if (-not $t) { return $false }
    if ($t -match '(?i)figure\s*\d+\s*-\s*\d+') { return $true }
    if ($t -match '^\s*\d+\s*-\s*\d+\s*(\s*[|,;]\s*\d+\s*-\s*\d+\s*)*$') { return $true }
    return $false
}

function Set-PmGridFilter {
    # Applies a LIKE filter across every column of the ACTIVE tab's grid.
    # Tokens are ANDed; each token matches ANY column (case-insensitive,
    # courtesy of DataView LIKE).  Clearing the text restores all rows.
    param($TabControl, [string]$Text, $StatusLabel = $null)

    if ($null -eq $TabControl -or $TabControl.TabPages.Count -eq 0) { return }
    $page = $TabControl.SelectedTab
    # Before the control is shown, SelectedTab can be null — fall back to the
    # first page so filtering also works for programmatic use.
    if ($null -eq $page) { $page = $TabControl.TabPages[0] }
    if ($null -eq $page) { return }
    $grid = $page.Controls | Where-Object { $_ -is [System.Windows.Forms.DataGridView] } | Select-Object -First 1
    if ($null -eq $grid) { return }

    $view = $grid.DataSource
    if (-not ($view -is [System.Data.DataView])) {
        if ($view -is [System.Data.DataTable]) {
            $view = New-Object System.Data.DataView($view)
            $grid.DataSource = $view
        } else { return }
    }

    $text = "$Text".Trim()
    try {
        if ([string]::IsNullOrWhiteSpace($text)) {
            $view.RowFilter = ''
        } else {
            $clauses = @()
            foreach ($tok in @($text -split '\s+' | Where-Object { $_ })) {
                $safe = $tok -replace "'", "''"
                $parts = @()
                foreach ($col in $view.Table.Columns) {
                    $cn = ("$($col.ColumnName)" -replace '\[', '[[]' -replace '\]', '[]]')
                    $parts += "[$cn] LIKE '%$safe%'"
                }
                if ($parts.Count -gt 0) { $clauses += '(' + ($parts -join ' OR ') + ')' }
            }
            $view.RowFilter = ($clauses -join ' AND ')
        }
    } catch {
        Write-Log "Set-PmGridFilter: '$text' failed — $($_.Exception.Message)"
    }

    if ($StatusLabel) {
        $n = $view.Count
        if ([string]::IsNullOrWhiteSpace($text)) { $StatusLabel.Text = "All rows: $n" }
        else { $StatusLabel.Text = "Find '$text' — $n matching row(s)" }
    }
}

function Show-PmFigurePicker {
    # Lists the figures found in one parts-room cell and lets the technician
    # choose which drawings to open.  Returns a string[] of "Figure X-Y"
    # refs, or $null on cancel.  (PM_HEADLESS returns the dialog itself.)
    param([string]$Title = 'Open Figures', [string[]]$Figures = @())

    $figs = @(@($Figures) | Where-Object { -not [string]::IsNullOrWhiteSpace("$_") } | Select-Object -Unique)
    if ($figs.Count -eq 0) { return $null }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(420, 400)
    $form.MinimumSize = New-Object System.Drawing.Size(320, 260)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Dock = 'Top'
    $lbl.Height = 30
    $lbl.Text = "Select the figure(s) to open:"
    $lbl.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lbl.Padding = New-Object System.Windows.Forms.Padding(10, 0, 0, 0)
    $form.Controls.Add($lbl)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $lb = New-Object System.Windows.Forms.ListBox
    $lb.Dock = 'Fill'
    $lb.SelectionMode = [System.Windows.Forms.SelectionMode]::MultiExtended
    $lb.IntegralHeight = $false
    $lb.Font = New-Object System.Drawing.Font("Consolas", 10)
    foreach ($f in $figs) { [void]$lb.Items.Add($f) }
    if ($lb.Items.Count -gt 0) { $lb.SelectedIndex = 0 }
    $form.Controls.Add($lb)
    $lb.BringToFront()

    $allBtn = New-Object System.Windows.Forms.Button
    $allBtn.Text = "Select All"
    $allBtn.Size = New-Object System.Drawing.Size(90, 30)
    $allBtn.Location = New-Object System.Drawing.Point(10, 10)
    $allBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $allBtn.FlatAppearance.BorderSize = 0
    $allBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $allBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $allBtn.Add_Click({
        for ($i = 0; $i -lt $lb.Items.Count; $i++) { $lb.SetSelected($i, $true) }
    })
    $btnBar.Controls.Add($allBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "Open Selected"
    $okBtn.Size = New-Object System.Drawing.Size(120, 30)
    $okBtn.Location = New-Object System.Drawing.Point(110, 10)
    $okBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Add_Click({
        $sel = @()
        foreach ($i in $lb.SelectedItems) { $sel += "$i" }
        if ($sel.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("Select at least one figure.", "Open Figures", "OK", "Information")
            return
        }
        $form.Tag = ,$sel
        $form.Close()
    })
    $btnBar.Controls.Add($okBtn)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 30)
    $cancelBtn.Location = New-Object System.Drawing.Point(240, 10)
    $cancelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    $form.AcceptButton = $okBtn
    $form.CancelButton = $cancelBtn
    Apply-UiTheme -Root $form
    if ($global:PM_HEADLESS) { return $form }
    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function Get-PmFigureRefsFromCell {
    # Extracts normalized "Figure X-Y" refs from a table cell.  Handles
    #   "Figure 2-11 | Figure 2-8", the legacy "Figure 2-11|2-8" form,
    #   and free-form text containing figure mentions.
    param([string]$Text)

    $refs = @()
    foreach ($tok in @("$Text" -split '\s*[|,;]\s*')) {
        $t = "$tok".Trim()
        if (-not $t) { continue }
        $m = [regex]::Match($t, '(?i)^\s*(?:figure\s*)?(\d+)\s*-\s*(\d+)\s*$')
        if ($m.Success) {
            $r = "Figure $($m.Groups[1].Value)-$($m.Groups[2].Value)"
            if ($refs -notcontains $r) { $refs += $r }
        }
    }
    if ($refs.Count -eq 0) {
        foreach ($m in [regex]::Matches("$Text", '(?i)figure\s*(\d+)\s*-\s*(\d+)')) {
            $r = "Figure $($m.Groups[1].Value)-$($m.Groups[2].Value)"
            if ($refs -notcontains $r) { $refs += $r }
        }
    }
    return $refs
}

function Open-PmPartsRoomFigures {
    # A Parts Room cell in a book column lists the figures that part appears
    # in ("Figure 2-3 | Figure 3-1").  Resolve the book from the column name
    # (falling back to a search of every book) and let the technician pick
    # which drawings to open.
    param([string]$CellText, [string]$BookName = '')

    $refs = @(Get-PmFigureRefsFromCell "$CellText")
    if ($refs.Count -eq 0) {
        if (-not $global:PM_HEADLESS) {
            [System.Windows.Forms.MessageBox]::Show("This cell has no figure references.", "Open Figures", "OK", "Information")
        }
        return
    }

    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    $bookDir = $null

    if ($BookName -and $cfg -and $cfg.Books) {
        # Book columns are the sanitized book name (e.g. parens stripped), so
        # match on a normalized form first, then on a prefix.
        $normWant = ($BookName -replace '[^A-Za-z0-9]', '').ToLower()
        $matchedName = $null
        foreach ($bp in $cfg.Books.PSObject.Properties) {
            if (($bp.Name -replace '[^A-Za-z0-9]', '').ToLower() -eq $normWant) { $matchedName = $bp.Name; break }
        }
        if (-not $matchedName) {
            foreach ($bp in $cfg.Books.PSObject.Properties) {
                $nb = ($bp.Name -replace '[^A-Za-z0-9]', '').ToLower()
                if ($nb.StartsWith($normWant) -or $normWant.StartsWith($nb)) { $matchedName = $bp.Name; break }
            }
        }
        if ($matchedName) {
            $BookName = $matchedName
            $bp2 = $cfg.Books.PSObject.Properties[$matchedName]
            $bookDir = Get-PmBookDirectory -BookName $matchedName -VolumesToUrlCsvPath "$($bp2.Value.VolumesToUrlCsvPath)" -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"
            Write-Log "Open-PmPartsRoomFigures: column '$BookName' matched book '$matchedName' -> '$bookDir'"
        }
    }

    # Fallback: find the book that actually contains the first figure.
    if (-not $bookDir -or -not (Test-Path (Join-Path $bookDir 'HTML and CSV Files'))) {
        if ($cfg -and $cfg.Books) {
            foreach ($bp in $cfg.Books.PSObject.Properties) {
                $d = Get-PmBookDirectory -BookName $bp.Name -VolumesToUrlCsvPath "$($bp.Value.VolumesToUrlCsvPath)" -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"
                if (Find-PmBookFigureHtml -BookDir $d -FigureRef $refs[0]) {
                    $bookDir = $d
                    $BookName = $bp.Name
                    break
                }
            }
        }
    }

    if (-not $bookDir) {
        Write-Log "Open-PmPartsRoomFigures: could not resolve a book folder for figures: $($refs -join ', ')"
        if (-not $global:PM_HEADLESS) {
            [System.Windows.Forms.MessageBox]::Show(
                "Could not find the book folder for:`r`n$($refs -join ', ')",
                "Open Figures", "OK", "Warning")
        }
        return
    }

    Write-Log "Open-PmPartsRoomFigures: book='$BookName' dir='$bookDir' figures=$($refs -join ', ')"
    $sel = Show-PmFigurePicker -Title "Open Figures — $BookName" -Figures $refs
    if ($null -eq $sel) { return }
    $sel = @($sel)
    if ($sel.Count -gt 6) {
        $ans = [System.Windows.Forms.MessageBox]::Show(
            "Open $($sel.Count) figure windows?", "Open Figures",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    }
    foreach ($r in $sel) {
        Open-PmBookFigure -BookName $BookName -BookDir $bookDir -FigureRef $r | Out-Null
    }
}

function Add-PmListRightClickSelect {
    # Makes right-click select the row under the cursor first, so context
    # menus act on the row the user actually clicked.
    param([System.Windows.Forms.ListView]$ListView)
    $ListView.Add_MouseUp({
        param($sender, $e)
        if ($e.Button -ne [System.Windows.Forms.MouseButtons]::Right) { return }
        $hit = $sender.HitTest($e.Location)
        if ($hit.Item) {
            $hit.Item.Selected = $true
            $hit.Item.Focused = $true
        }
    })
}

function New-PmContextMenuItem {
    # One right-click menu item.  $Def is a hashtable:
    #   @{ Text='Copy NSN'; Column=3; Copy=$true }          -> copies that column
    #   @{ Text='Do X'; Script={ param($Lv) ... } }         -> script gets the ListView
    #   @{ Text='-' }                                       -> separator
    # This lives in its own function so every invocation gets a fresh scope —
    # the click handler then captures THIS call's $Def/$Lv/$col instead of a
    # loop variable that would be overwritten by the next iteration.
    param($ParentMenu, $Def, [System.Windows.Forms.ListView]$Lv)

    if ("$($Def.Text)" -eq '-') {
        [void]$ParentMenu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
        return
    }
    $mi  = New-Object System.Windows.Forms.ToolStripMenuItem("$($Def.Text)")
    $col = if ($Def.ContainsKey('Column')) { [int]$Def.Column } else { 0 }
    if ($Def.Copy) {
        $mi.Add_Click({
            try {
                $sel = $Lv.SelectedItems
                if ($sel.Count -gt 0) { [void](Set-PmClipboardText -Text "$($sel[0].SubItems[$col].Text)") }
            } catch { }
        })
    } elseif ($Def.Script) {
        $mi.Add_Click({
            try { & $Def.Script $Lv }
            catch { Write-Log "Context menu action failed: $($_.Exception.Message)" }
        })
    }
    [void]$ParentMenu.Items.Add($mi)
}

function Add-PmListViewContextMenu {
    # Builds + attaches a right-click menu to a ListView from a list of
    # item definitions (see New-PmContextMenuItem).  Right-click first
    # selects the row under the cursor.
    param([System.Windows.Forms.ListView]$ListView, [array]$Items)

    Add-PmListRightClickSelect -ListView $ListView
    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    foreach ($def in @($Items)) {
        New-PmContextMenuItem -ParentMenu $menu -Def $def -Lv $ListView
    }
    $ListView.ContextMenuStrip = $menu
}

################################################################################
#                    Data Normalization and Search                             #
################################################################################

# Function to normalize NSNs by removing non-digit characters except '*'
function Normalize-NSN {
    param([string]$nsn)
    if ($nsn -ne $null) {
        return ($nsn -replace '[^\d*]', '')
    } else {
        return ''
    }
}

# Function to normalize OEM numbers by removing common delimiters and converting to uppercase
function Normalize-OEM {
    param([string]$oem)
    if ($oem -ne $null) {
        return ($oem -replace '[\.\-\/\s]', '').ToUpper()
    } else {
        return ''
    }
}

# Function to check if a string matches a pattern with wildcards
function Test-WildcardMatch {
    param(
        [string]$InputString,
        [string]$Pattern
    )
    
    Write-Log "Testing match: Input='$InputString' Pattern='$Pattern'"
    
    if ([string]::IsNullOrWhiteSpace($InputString) -or [string]::IsNullOrWhiteSpace($Pattern)) {
        return $false
    }
    
    # Convert the wildcard pattern to a regex pattern
    # First escape any regex special characters
    $regexPattern = [regex]::Escape($Pattern)
    # Then replace * with .*
    $regexPattern = $regexPattern.Replace('\*', '.*')
    # Add start and end anchors
    $regexPattern = "^$regexPattern$"
    
    Write-Log "Regex pattern: $regexPattern"
    
    $result = $InputString -match $regexPattern
    Write-Log "Match result: $result"
    return $result
}

function Get-SectionsForBook {
    param([string]$BookName)

    $out = @()
    if ([string]::IsNullOrWhiteSpace($BookName)) { return ,$out }
    # Read from the global so calls inside .GetNewClosure() see it.
    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    if (-not $cfg -or -not $cfg.Books) { return ,$out }

    $bookProp = $cfg.Books.PSObject.Properties[$BookName]
    if (-not $bookProp) { return ,$out }

    $volumesCsvPath = $bookProp.Value.VolumesToUrlCsvPath
    $bookDir = Get-PmBookDirectory -BookName $BookName -VolumesToUrlCsvPath $volumesCsvPath -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"

    $combinedDir = Join-Path $bookDir "CombinedSections"
    if (-not (Test-Path $combinedDir)) { return ,$out }

    # Config SectionMap first, legacy SectionNames.txt as cached fallback.
    $sectionNames = Get-PmBookSectionNames -BookName $BookName -BookDir $bookDir

    $files = Get-ChildItem -Path $combinedDir -Filter "Section *.csv" -File |
             Sort-Object -Property @{ Expression = {
                 if ($_.BaseName -match '^Section (\d+)$') { [int]$matches[1] } else { 9999 }
             }}

    foreach ($f in $files) {
        $key = $f.BaseName
        $display = $key
        if ($sectionNames.ContainsKey($key) -and $sectionNames[$key]) {
            $display = "$key - $($sectionNames[$key])"
        }
        $out += [PSCustomObject]@{ Key = $key; Display = $display; FilePath = $f.FullName }
    }
    return ,$out
}

function Get-SearchableBooks {
    $books = @()
    if (-not $script:config -or -not $script:config.Books) { return ,$books }
    foreach ($bp in $script:config.Books.PSObject.Properties) {
        $volumesCsvPath = $bp.Value.VolumesToUrlCsvPath
        $bookDir = Get-PmBookDirectory -BookName $bp.Name -VolumesToUrlCsvPath $volumesCsvPath -PartsBooksDirectory $script:config.PartsBooksDirectory
        if (Test-Path (Join-Path $bookDir "CombinedSections")) {
            $books += $bp.Name
        }
    }
    return ,$books
}

# Simple helper function to search parts
# ============================================================
# Search backend: session caches + flattened cross reference
# ============================================================
# The old search handler re-imported the Parts Room CSV (~21k rows) and every
# book section CSV (all 18 handbooks) on EVERY press.  These helpers read each
# source once per session and re-read only when the underlying file changes.

$script:pmSearchPartsCache = @{ Stamp = ''; Local = @(); SameDay = @() }
$script:pmSearchBookIndexCache = @{}

function Get-PmSearchPartsRoomRows {
    # Cached Parts Room data (local site + Same Day).  Returns
    # @{ Stamp = '...'; Local = @(rows); SameDay = @(rows) }.
    # Rows carry SiteName, InStock and ChangedPart helper properties.
    param([switch]$Refresh)

    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    if (-not $cfg) { return @{ Stamp = ''; Local = @(); SameDay = @() } }

    $localFiles   = @(Get-ChildItem -Path (Join-Path $cfg.PartsRoomDirectory '*.csv') -File -ErrorAction SilentlyContinue)
    $sameDayDir   = Join-Path $cfg.PartsRoomDirectory 'Same Day Parts Room'
    $sameDayFiles = @()
    if (Test-Path $sameDayDir) { $sameDayFiles = @(Get-ChildItem -Path $sameDayDir -Filter '*.csv' -File -ErrorAction SilentlyContinue) }

    $stampParts = @()
    foreach ($f in @($localFiles) + @($sameDayFiles)) { $stampParts += "$($f.FullName)|$($f.Length)|$($f.LastWriteTimeUtc.Ticks)" }
    $stamp = ($stampParts -join ';')

    if (-not $Refresh -and $stamp -and $script:pmSearchPartsCache.Stamp -eq $stamp) {
        return $script:pmSearchPartsCache
    }

    $local   = New-Object System.Collections.ArrayList
    $sameDay = New-Object System.Collections.ArrayList
    foreach ($f in $localFiles) {
        try {
            foreach ($row in @(Import-Csv -Path $f.FullName)) {
                $qty = 0; [void][int]::TryParse("$($row.QTY)", [ref]$qty)
                $row | Add-Member -NotePropertyName 'SiteName'    -NotePropertyValue '' -Force
                $row | Add-Member -NotePropertyName 'InStock'     -NotePropertyValue ($qty -gt 0) -Force
                $row | Add-Member -NotePropertyName 'ChangedPart' -NotePropertyValue "$($row.'Changed Part (NSN)')" -Force
                [void]$local.Add($row)
            }
        } catch { Write-Log "Search cache: parts-room read failed '$($f.Name)' — $($_.Exception.Message)" }
    }
    foreach ($f in $sameDayFiles) {
        $site = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
        try {
            foreach ($row in @(Import-Csv -Path $f.FullName)) {
                $qty = 0; [void][int]::TryParse("$($row.QTY)", [ref]$qty)
                $row | Add-Member -NotePropertyName 'SiteName'    -NotePropertyValue $site -Force
                $row | Add-Member -NotePropertyName 'InStock'     -NotePropertyValue ($qty -gt 0) -Force
                $row | Add-Member -NotePropertyName 'ChangedPart' -NotePropertyValue "$($row.'Changed Part (NSN)')" -Force
                [void]$sameDay.Add($row)
            }
        } catch { Write-Log "Search cache: same-day read failed '$($f.Name)' — $($_.Exception.Message)" }
    }

    $result = @{ Stamp = $stamp; Local = $local.ToArray(); SameDay = $sameDay.ToArray() }
    $script:pmSearchPartsCache = $result
    Write-Log "Search cache: loaded local=$($local.Count) sameDay=$($sameDay.Count) row(s)"
    return $result
}

function Get-PmSearchBookIndex {
    # Per-book row index built from the pre-cross-referenced BookData.json
    # (CSV fallback), cached for the session.  Warm searches then cost ~1 s
    # across all 18 handbooks.
    param([string]$BookName)

    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    if (-not $cfg -or -not $cfg.Books) { return $null }
    $bp = $cfg.Books.PSObject.Properties["$BookName"]
    if (-not $bp) { return $null }
    $bookDir = Get-PmBookDirectory -BookName "$BookName" -VolumesToUrlCsvPath "$($bp.Value.VolumesToUrlCsvPath)" -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"
    if (-not $bookDir) { return $null }

    $dbPath  = Join-Path $bookDir 'BookData.json'
    $combDir = Join-Path $bookDir 'CombinedSections'
    $stamp = ''
    if (Test-Path $dbPath) {
        try { $stamp = 'db|' + (Get-Item $dbPath).LastWriteTimeUtc.Ticks } catch { $stamp = 'db' }
    } elseif (Test-Path $combDir) {
        try {
            $stamp = 'csv|' + (@(Get-ChildItem $combDir -Filter '*.csv' -File | Sort-Object Name |
                ForEach-Object { "$($_.Length)/$($_.LastWriteTimeUtc.Ticks)" }) -join ',')
        } catch { $stamp = 'csv' }
    } else { return $null }

    $cacheKey = "$BookName|$stamp"
    if ($script:pmSearchBookIndexCache.ContainsKey($cacheKey)) { return $script:pmSearchBookIndexCache[$cacheKey] }

    $sections = New-Object System.Collections.ArrayList
    $db = Get-PmBookDatabase -BookDir $bookDir
    if ($db -and $db.Sections) {
        foreach ($sec in @($db.Sections)) {
            [void]$sections.Add([pscustomobject]@{ Key = "$($sec.Key)"; Name = "$($sec.Name)"; Headers = @($sec.Headers); Rows = @($sec.Rows) })
        }
    } else {
        foreach ($sheet in @(Get-PmBookSectionSheets -BookName "$BookName" -BookDirectory $bookDir)) {
            [void]$sections.Add([pscustomobject]@{ Key = "$($sheet.Name)"; Name = "$($sheet.Name)"; Headers = @($sheet.Headers); Rows = @($sheet.Rows) })
        }
    }
    $index = [pscustomobject]@{ Book = "$BookName"; Dir = $bookDir; Sections = $sections.ToArray() }
    $script:pmSearchBookIndexCache[$cacheKey] = $index
    return $index
}

# ============================================================
# C# search engine glue (PmSearchEngine — see the Add-Type block)
# ============================================================

function ConvertFrom-PmEngineRow {
    # C# row (11 cols) -> the cross-reference row shape the UI/harness expects.
    param([string[]]$Row)
    $ref = "$($Row[4])" -replace '\.csv$', ''
    [pscustomobject]@{
        'Handbook'         = "$($Row[0])"
        'Book'             = "$($Row[0])"
        'Section Name'     = "$($Row[1])"
        'Section Key'      = "$($Row[2])"
        'NO.'              = "$($Row[3])"
        'PART DESCRIPTION' = "$($Row[7])"
        'REF.'             = $ref
        'STOCK NO.'        = "$($Row[5])"
        'PART NO.'         = "$($Row[6])"
        'CAGE'             = "$($Row[8])"
        'Location'         = "$($Row[9])"
        'QTY'              = "$($Row[10])"
    }
}

function ConvertFrom-PmEngineUsageRow {
    param([string[]]$Row)
    $ref = "$($Row[4])"
    $fig = ''
    $fm = [regex]::Match($ref, '(?i)figure\s*(\d+)\s*-\s*(\d+)')
    if ($fm.Success) { $fig = "Figure $($fm.Groups[1].Value)-$($fm.Groups[2].Value)" }
    [pscustomobject]@{
        Book        = "$($Row[0])"
        Section     = "$($Row[1])"
        SectionKey  = "$($Row[2])"
        Figure      = $fig
        No          = "$($Row[3])"
        StockNo     = "$($Row[5])"
        PartNo      = "$($Row[6])"
        Description = "$($Row[7])"
        Location    = "$($Row[9])"
        Qty         = "$($Row[10])"
    }
}

function Get-PmSearchIndexStatus {
    # @{ Ready; BooksDone; BooksTotal; Rows; Text } — for the Search tab status line.
    $ready = [PmSearchEngine]::IsReady
    $done  = [PmSearchEngine]::BooksDone
    $total = [PmSearchEngine]::BooksTotal
    $rows  = [PmSearchEngine]::RowCount
    $text = if ($ready) { "engine index ready: $rows row(s) from $total book(s)" } else { "engine index warming: $done/$total book(s)" }
    [pscustomobject]@{
        Ready      = $ready
        BooksDone  = $done
        BooksTotal = $total
        Rows       = $rows
        Text       = $text
    }
}

function Get-PmSearchIndexTargets {
    # One entry per searchable book that already has a BookIndex.tsv.
    $out = New-Object System.Collections.ArrayList
    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    if (-not $cfg -or -not $cfg.Books) { return $out.ToArray() }
    foreach ($book in (Get-SearchableBooks)) {
        $bp = $cfg.Books.PSObject.Properties["$book"]
        if (-not $bp) { continue }
        $bookDir = Get-PmBookDirectory -BookName "$book" -VolumesToUrlCsvPath "$($bp.Value.VolumesToUrlCsvPath)" -PartsBooksDirectory "$($cfg.PartsBooksDirectory)"
        if (-not $bookDir) { continue }
        $tsv = Join-Path $bookDir 'BookIndex.tsv'
        if (Test-Path $tsv) { [void]$out.Add([pscustomobject]@{ Book = "$book"; Tsv = $tsv }) }
    }
    return $out.ToArray()
}

function Start-PmSearchIndexWarm {
    # Kick off the C# index load on a background thread.  Safe to call at
    # startup: until it finishes, searches use the PowerShell index fallback
    # (same results, slower first press).
    try {
        $targets = @(Get-PmSearchIndexTargets)
        if ($targets.Count -eq 0) { Write-Log "Search index warm: no BookIndex.tsv files yet"; return }
        $paths = @($targets | ForEach-Object { $_.Tsv })
        $names = @($targets | ForEach-Object { $_.Book })
        [PmSearchEngine]::StartWarm([string[]]$paths, [string[]]$names)
        Write-Log "Search index warm started: $($paths.Count) book(s)"
    } catch { Write-Log "Search index warm failed: $($_.Exception.Message)" }

    # Parts-room cache (local + Same Day) warms on the same background path.
    try {
        $roomPaths = @(); $roomSites = @(); $roomSame = @()
        $cfgW = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
        if ($cfgW -and $cfgW.PartsRoomDirectory) {
            foreach ($f in @(Get-ChildItem -Path (Join-Path $cfgW.PartsRoomDirectory '*.csv') -File -ErrorAction SilentlyContinue)) {
                $roomPaths += $f.FullName; $roomSites += ''; $roomSame += $false
            }
            $sdDir = Join-Path $cfgW.PartsRoomDirectory 'Same Day Parts Room'
            if (Test-Path $sdDir) {
                foreach ($f in @(Get-ChildItem -Path $sdDir -Filter '*.csv' -File -ErrorAction SilentlyContinue)) {
                    $roomPaths += $f.FullName
                    $roomSites += [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
                    $roomSame += $true
                }
            }
        }
        if ($roomPaths.Count -gt 0) {
            [PmRoomEngine]::StartWarm([string[]]$roomPaths, [string[]]$roomSites, [bool[]]$roomSame)
            Write-Log "Parts-room warm started: $($roomPaths.Count) file(s)"
        }
    } catch { Write-Log "Parts-room warm failed: $($_.Exception.Message)" }
}

function Build-PmSearchIndexForBook {
    # Builds <bookDir>\BookIndex.tsv from the merged section CSVs (C# fast path).
    param([string]$BookDir, $Sections)
    if ([string]::IsNullOrWhiteSpace($BookDir) -or -not $Sections -or @($Sections).Count -eq 0) { return $null }
    try {
        $keys  = @($Sections | ForEach-Object { "$($_.Key)" })
        $names = @($Sections | ForEach-Object { "$($_.Name)" })
        return [PmSearchEngine]::BuildIndex($BookDir, [string[]]$keys, [string[]]$names)
    } catch {
        Write-Log "Build-PmSearchIndexForBook failed for '$BookDir': $($_.Exception.Message)"
        return $null
    }
}

function Search-PmBookRows {
    # Flattened cross-reference scan.  Uses the compiled C# engine when it is
    # ready (~5 ms over 150k rows); otherwise falls back to the PowerShell
    # per-book index scan below (same results, slower first press).
    param(
        $Matcher,
        [string]$NSN = '',
        [string]$Oem = '',
        [string]$Description = '',
        [string]$BookFilter = '',
        [string]$SectionFilter = '',
        [int]$Max = 2000
    )

    # C# fast path: compiled index scan (see PmSearchEngine Add-Type block).
    # If the startup warm-up is still running, give it a moment instead of
    # falling back to the slow PowerShell scan.
    if (-not [PmSearchEngine]::IsReady) { [void][PmSearchEngine]::WaitReady(4000) }
    if ([PmSearchEngine]::IsReady) {
        $engineRows = [PmSearchEngine]::Search($NSN, $Oem, $Description, $BookFilter, $SectionFilter, $Max, $false)
        if ($null -ne $engineRows) {
            $fast = New-Object System.Collections.ArrayList
            foreach ($r in $engineRows) { [void]$fast.Add((ConvertFrom-PmEngineRow -Row $r)) }
            return $fast.ToArray()
        }
    }

    $out = New-Object System.Collections.ArrayList
    $books = if ($BookFilter -and $BookFilter -ne '(All Books)') { @($BookFilter) } else { @(Get-SearchableBooks) }
    # Get-SearchableBooks returns a preserved array: unwrap it defensively.
    if ($books.Count -eq 1 -and $books[0] -is [array]) { $books = @($books[0]) }
    foreach ($book in $books) {
        $idx = Get-PmSearchBookIndex -BookName "$book"
        if (-not $idx) { continue }
        foreach ($sec in @($idx.Sections)) {
            if ($SectionFilter -and $SectionFilter -ne '(All Sections)' -and "$($sec.Key)" -ne "$SectionFilter") { continue }
            $headers = @($sec.Headers)
            $col = @{}
            for ($c = 0; $c -lt $headers.Count; $c++) { $col["$($headers[$c])".ToUpperInvariant()] = $c }
            $iNo = $col['NO.']; $iDesc = $col['PART DESCRIPTION']; $iRef = $col['REF.']
            $iStock = $col['STOCK NO.']; $iPart = $col['PART NO.']; $iCage = $col['CAGE']
            $iLoc = $col['LOCATION']; $iQty = $col['QTY']
            foreach ($row in @($sec.Rows)) {
                $rv = @($row)
                $stock = if ($null -ne $iStock -and $iStock -ge 0 -and $iStock -lt $rv.Count) { "$($rv[$iStock])" } else { '' }
                $part  = if ($null -ne $iPart  -and $iPart  -ge 0 -and $iPart  -lt $rv.Count) { "$($rv[$iPart])" }  else { '' }
                $desc  = if ($null -ne $iDesc  -and $iDesc  -ge 0 -and $iDesc  -lt $rv.Count) { "$($rv[$iDesc])" }  else { '' }
                if (-not $Matcher.Matches($stock, @($part), $desc)) { continue }
                $ref = if ($null -ne $iRef -and $iRef -ge 0 -and $iRef -lt $rv.Count) { "$($rv[$iRef])" } else { '' }
                if ($ref) { $ref = $ref -replace '\.csv$', '' }
                [void]$out.Add([pscustomobject]@{
                    'Handbook'         = "$book"
                    'Book'             = "$book"
                    'Section Name'     = "$($sec.Name)"
                    'Section Key'      = "$($sec.Key)"
                    'NO.'              = $(if ($null -ne $iNo -and $iNo -ge 0 -and $iNo -lt $rv.Count) { "$($rv[$iNo])" } else { '' })
                    'PART DESCRIPTION' = $desc
                    'REF.'             = $ref
                    'STOCK NO.'        = $stock
                    'PART NO.'         = $part
                    'CAGE'             = $(if ($null -ne $iCage -and $iCage -ge 0 -and $iCage -lt $rv.Count) { "$($rv[$iCage])" } else { '' })
                    'Location'         = $(if ($null -ne $iLoc -and $iLoc -ge 0 -and $iLoc -lt $rv.Count) { "$($rv[$iLoc])" } else { '' })
                    'QTY'              = $(if ($null -ne $iQty -and $iQty -ge 0 -and $iQty -lt $rv.Count) { "$($rv[$iQty])" } else { '' })
                })
                if ($Max -gt 0 -and $out.Count -ge $Max) { return $out.ToArray() }
            }
        }
    }
    return $out.ToArray()
}

function Find-PmPartsFigureUsage {
    # "Where is this part used?" — every book/section/figure row whose STOCK NO.
    # or PART NO. equals the supplied part/OEM number, across all books.
    param(
        [string]$PartNumber,
        [string]$OemNumber = '',
        [string]$Description = '',
        [int]$Max = 200
    )

    $out = New-Object System.Collections.ArrayList
    $want = @()
    if (-not [string]::IsNullOrWhiteSpace($PartNumber)) { $want += "$PartNumber".Trim() }
    if (-not [string]::IsNullOrWhiteSpace($OemNumber))  { $want += "$OemNumber".Trim() }
    $want = @($want | Where-Object { $_ })
    if ($want.Count -eq 0) { return $out.ToArray() }

    # C# fast path: compiled index lookup.
    if ([PmSearchEngine]::IsReady) {
        $engineRows = [PmSearchEngine]::FindUsage($PartNumber, $OemNumber, $Max)
        if ($null -ne $engineRows) {
            $fastU = New-Object System.Collections.ArrayList
            foreach ($r in $engineRows) { [void]$fastU.Add((ConvertFrom-PmEngineUsageRow -Row $r)) }
            return $fastU.ToArray()
        }
    }

    # No @() around Get-SearchableBooks: it returns a preserved array and
    # wrapping would iterate the array itself (the old where-used bug).
    foreach ($book in (Get-SearchableBooks)) {
        $idx = Get-PmSearchBookIndex -BookName "$book"
        if (-not $idx) { continue }
        foreach ($sec in @($idx.Sections)) {
            $headers = @($sec.Headers)
            $col = @{}
            for ($c = 0; $c -lt $headers.Count; $c++) { $col["$($headers[$c])".ToUpperInvariant()] = $c }
            $iNo = $col['NO.']; $iDesc = $col['PART DESCRIPTION']; $iRef = $col['REF.']
            $iStock = $col['STOCK NO.']; $iPart = $col['PART NO.']
            $iLoc = $col['LOCATION']; $iQty = $col['QTY']
            foreach ($row in @($sec.Rows)) {
                $rv = @($row)
                $stock = if ($null -ne $iStock -and $iStock -ge 0 -and $iStock -lt $rv.Count) { "$($rv[$iStock])".Trim() } else { '' }
                $part  = if ($null -ne $iPart  -and $iPart  -ge 0 -and $iPart  -lt $rv.Count) { "$($rv[$iPart])".Trim() }  else { '' }
                $hit = $false
                foreach ($w in $want) { if ($w -and ($stock -eq $w -or $part -eq $w)) { $hit = $true; break } }
                if (-not $hit) { continue }
                $ref = if ($null -ne $iRef -and $iRef -ge 0 -and $iRef -lt $rv.Count) { "$($rv[$iRef])" } else { '' }
                $fig = ''
                $fm = [regex]::Match($ref, '(?i)figure\s*(\d+)\s*-\s*(\d+)')
                if ($fm.Success) { $fig = "Figure $($fm.Groups[1].Value)-$($fm.Groups[2].Value)" }
                [void]$out.Add([pscustomobject]@{
                    Book        = "$book"
                    Section     = "$($sec.Name)"
                    SectionKey  = "$($sec.Key)"
                    Figure      = $fig
                    No          = $(if ($null -ne $iNo -and $iNo -ge 0 -and $iNo -lt $rv.Count) { "$($rv[$iNo])" } else { '' })
                    StockNo     = $stock
                    PartNo      = $part
                    Location    = $(if ($null -ne $iLoc -and $iLoc -ge 0 -and $iLoc -lt $rv.Count) { "$($rv[$iLoc])" } else { '' })
                    Qty         = $(if ($null -ne $iQty -and $iQty -ge 0 -and $iQty -lt $rv.Count) { "$($rv[$iQty])" } else { '' })
                    Description = $(if ($null -ne $iDesc -and $iDesc -ge 0 -and $iDesc -lt $rv.Count) { "$($rv[$iDesc])" } else { '' })
                })
                if ($Max -gt 0 -and $out.Count -ge $Max) { return $out.ToArray() }
            }
        }
    }
    return $out.ToArray()
}

function Search-Parts {
    param(
        [string]$NSN,
        [string]$Description,
        [string]$BookFilter = '',
        [string]$SectionFilter = '',
        [string]$Oem = '',
        [switch]$IncludeOutOfStock,
        [switch]$NoCrossReference,
        [int]$MaxCrossReference = 2000
    )

    $results = New-Object System.Collections.ArrayList

    # Compiled criteria (shared PmPartMatcher: NSN digits + '*', normalized OEM,
    # token-AND description).  A bare '*' means "no NSN filter" here.
    $matcher = [PmPartMatcher]::new($NSN, $Oem, $Description, $false)

    # ---- 1+2) Parts Room (local + Same Day) ----
    # Compiled C# scan when the room cache is warm (~10 ms over 44k rows);
    # otherwise fall back to the PowerShell loader/scan below.
    $engineRoomDone = $false
    if (-not [PmRoomEngine]::IsReady) { [void][PmRoomEngine]::WaitReady(2500) }
    if ([PmRoomEngine]::IsReady) {
        $fastRoom = [PmRoomEngine]::Search($NSN, $Oem, $Description, [bool]$IncludeOutOfStock, 0)
        if ($null -ne $fastRoom) {
            $engineRoomDone = $true
            foreach ($r in $fastRoom) {
                $qtyR = 0; [void][int]::TryParse("$($r[3])", [ref]$qtyR)
                [void]$results.Add([pscustomobject]@{
                    Kind        = "$($r[0])"
                    PartNumber  = "$($r[1])"
                    Description = "$($r[2])"
                    Quantity    = $qtyR
                    Usage       = "$($r[4])"
                    Location    = "$($r[5])"
                    OEM1        = "$($r[6])"
                    OEM2        = "$($r[7])"
                    OEM3        = "$($r[8])"
                    OEMNumber   = "$($r[6])"
                    ChangedPart = "$($r[9])"
                    SiteName    = $(if ("$($r[0])" -eq 'SameDay') { "$($r[10])" } else { '' })
                    InStock     = ($qtyR -gt 0)
                    Source      = "$($r[11])"
                })
            }
        }
    }

    if (-not $engineRoomDone) {
    $room = Get-PmSearchPartsRoomRows

    # ---- 1) Local Parts Room (cached) ----
    foreach ($row in @($room.Local)) {
        $qty = 0; [void][int]::TryParse("$($row.QTY)", [ref]$qty)
        if (-not $IncludeOutOfStock -and $qty -le 0) { continue }
        $changed = "$($row.ChangedPart)"
        $ok = $matcher.Matches("$($row.'Part (NSN)')",
                               @("$($row.'OEM 1')", "$($row.'OEM 2')", "$($row.'OEM 3')"),
                               "$($row.Description)")
        # A superseded NSN still finds the row (Changed Part (NSN) column).
        if (-not $ok -and $changed) { $ok = $matcher.Matches($changed, @(), "$($row.Description)") }
        if (-not $ok) { continue }
        [void]$results.Add([pscustomobject]@{
            Kind        = 'Availability'
            PartNumber  = "$($row.'Part (NSN)')"
            Description = "$($row.Description)"
            Quantity    = $qty
            Usage       = "$($row.'13 Period Usage')"
            Location    = "$($row.Location)"
            OEM1        = "$($row.'OEM 1')"
            OEM2        = "$($row.'OEM 2')"
            OEM3        = "$($row.'OEM 3')"
            OEMNumber   = "$($row.'OEM 1')"
            ChangedPart = $changed
            SiteName    = ''
            InStock     = ($qty -gt 0)
            Source      = 'Local Parts Room'
        })
    }

    # ---- 2) Same Day Parts Room (cached) ----
    foreach ($row in @($room.SameDay)) {
        $qty = 0; [void][int]::TryParse("$($row.QTY)", [ref]$qty)
        if (-not $IncludeOutOfStock -and $qty -le 0) { continue }
        if (-not $matcher.Matches("$($row.'Part (NSN)')",
                                  @("$($row.'OEM 1')", "$($row.'OEM 2')", "$($row.'OEM 3')"),
                                  "$($row.Description)")) { continue }
        $site = "$($row.SiteName)"
        [void]$results.Add([pscustomobject]@{
            Kind        = 'SameDay'
            PartNumber  = "$($row.'Part (NSN)')"
            Description = "$($row.Description)"
            Quantity    = $qty
            Usage       = "$($row.'13 Period Usage')"
            Location    = "$($row.Location)"
            OEM1        = "$($row.'OEM 1')"
            OEM2        = "$($row.'OEM 2')"
            OEM3        = "$($row.'OEM 3')"
            OEMNumber   = "$($row.'OEM 1')"
            ChangedPart = "$($row.ChangedPart)"
            SiteName    = $site
            InStock     = ($qty -gt 0)
            Source      = "$site (Same Day)"
        })
    }

    }

    # ---- 3) Cross Reference — every book unless narrowed by Book/Section ----
    if (-not $NoCrossReference) {
        foreach ($cr in @(Search-PmBookRows -Matcher $matcher -NSN $NSN -Oem $Oem -Description $Description -BookFilter $BookFilter -SectionFilter $SectionFilter -Max $MaxCrossReference)) {
            $qty = 0; [void][int]::TryParse("$($cr.QTY)", [ref]$qty)
            $cr | Add-Member -NotePropertyName 'Kind'    -NotePropertyValue 'CrossRef' -Force
            $cr | Add-Member -NotePropertyName 'InStock' -NotePropertyValue ($qty -gt 0) -Force
            $cr | Add-Member -NotePropertyName 'Source'  -NotePropertyValue "Book: $($cr.Book) / $($cr.'Section Name')" -Force
            [void]$results.Add($cr)
        }
    }

    return $results.ToArray()
}

# Data retrieval logic
function Search-CrossReferenceData {
    param ($NSN, $OEM, $Description)

    $crossRefResults = @()

    foreach ($book in $config.Books.PSObject.Properties) {
        $bookName = $book.Name
        $volumesCsvPath = $book.Value.VolumesToUrlCsvPath
        $bookDir = Get-PmBookDirectory -BookName $bookName -VolumesToUrlCsvPath $volumesCsvPath -PartsBooksDirectory $config.PartsBooksDirectory
        $combinedSectionsDir = Join-Path $bookDir "CombinedSections"

        if (-not (Test-Path $combinedSectionsDir)) {
            Write-Log "CombinedSections directory not found for $bookName"
            continue
        }

        $sectionCsvFiles = Get-ChildItem -Path $combinedSectionsDir -Filter "*.csv" -File
        Write-Log "Found $($sectionCsvFiles.Count) CSV files in $bookName"

        foreach ($csvFile in $sectionCsvFiles) {
            $csvFilePath = $csvFile.FullName
            $sourceFileName = [System.IO.Path]::GetFileNameWithoutExtension($csvFile.Name)

            try {
                $sectionData = Import-Csv -Path $csvFilePath
                Write-Log "Processed $($sectionData.Count) rows from $($csvFile.Name)"
            } catch {
                Write-Log "Failed to read CSV file $csvFilePath. Error: $_"
                continue
            }

            $filteredSectionData = $sectionData | Where-Object {
                ($NSN -eq '' -or $_.'STOCK NO.' -like "*$NSN*") -and
                ($OEM -eq '' -or $_.'PART NO.' -like "*$OEM*") -and
                ($Description -eq '' -or $_.'PART DESCRIPTION' -like "*$Description*")
            }

            foreach ($item in $filteredSectionData) {
                $resultItem = [PSCustomObject]@{
                    Handbook = $bookName
                    SectionName = [System.IO.Path]::GetFileNameWithoutExtension($csvFile.Name)
                    NO = if ($item.PSObject.Properties['NO']) { $item.NO } else { "" }
                    PartDescription = if ($item.PSObject.Properties['PART DESCRIPTION']) { $item.'PART DESCRIPTION' } else { "" }
                    REF = if ($item.PSObject.Properties['REF.']) { $item.'REF.' } else { "" }
                    StockNo = if ($item.PSObject.Properties['STOCK NO.']) { $item.'STOCK NO.' } else { "" }
                    PartNo = if ($item.PSObject.Properties['PART NO.']) { $item.'PART NO.' } else { "" }
                    Location = if ($item.PSObject.Properties['Location']) { $item.Location } else { "" }
                    Source = $sourceFileName
                }
                $crossRefResults += $resultItem
            }
        }
    }

    return $crossRefResults
}

################################################################################
#                           File Management                                    #
################################################################################

# Function to create and format Excel file from CSV
function Create-ExcelFromCsv {
    param(
        [string]$siteName,
        [string]$csvDirectory,
        [string]$excelDirectory,
        [string]$tableName = "My_Parts_Room",
        [switch]$NoAutoOpen
    )

    $excel = $null
    $workbook = $null
    $progressForm = $null

    try {

        # Add timing diagnostics
        $startTime = Get-Date

        # Show progress form if not already visible
        $progressForm = New-Object System.Windows.Forms.Form
        $progressForm.Text = "Creating Parts Room Excel"
        $progressForm.Size = New-Object System.Drawing.Size(400, 150)
        $progressForm.StartPosition = 'CenterScreen'

        $progressBar = New-Object ModernProgressBar
        $progressBar.Size = New-Object System.Drawing.Size(360, 24)
        $progressBar.Location = New-Object System.Drawing.Point(10, 12)
        $progressForm.Controls.Add($progressBar)

        $progressLabel = New-Object System.Windows.Forms.Label
        $progressLabel.Size = New-Object System.Drawing.Size(360, 40)
        $progressLabel.Location = New-Object System.Drawing.Point(10, 44)
        $progressForm.Controls.Add($progressLabel)

        $timeLabel = New-Object System.Windows.Forms.Label
        $timeLabel.Size = New-Object System.Drawing.Size(360, 20)
        $timeLabel.Location = New-Object System.Drawing.Point(10, 92)
        $progressForm.Controls.Add($timeLabel)

        $progressForm.Show()
        $progressForm.Refresh()

        $csvFilePath = Join-Path $csvDirectory "$siteName.csv"
        $excelFilePath = Join-Path $excelDirectory "$siteName.xlsx"

        $progressLabel.Text = "Verifying CSV file..."
        $progressBar.Value = 5
        $progressForm.Refresh()

        if (-not (Test-Path $csvFilePath)) {
            throw "CSV file not found at $csvFilePath"
        }

        $progressLabel.Text = "Creating Excel application..."
        $progressBar.Value = 10
        $progressForm.Refresh()

        # Create Excel
        $excelStart = Get-Date
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excelDuration = ((Get-Date) - $excelStart).TotalSeconds
        Write-Log "Excel application created in $excelDuration seconds"
        $timeLabel.Text = "Excel app created in $excelDuration seconds"
        $progressForm.Refresh()

        # ============================================================
        # Load the CSV directly.  This is the load-bearing change.
        #
        # Prior versions built a .NET 2D array and assigned it to
        # Range.Value2 in one shot.  That works in a standalone script
        # but throws "Unable to cast object of type 'System.Object[,]'
        # to type 'System.String'" inside UI-Script.ps1, because
        # PowerShell 5.1's COM adapter marshals the array as a scalar
        # in some contexts.  We cannot reliably control that from the
        # caller's side, so we sidestep it entirely: Excel reads the
        # CSV file with its own native parser, no array ever crosses
        # the PowerShell/COM boundary.
        # ============================================================
        $progressLabel.Text = "Loading CSV into Excel..."
        $progressBar.Value = 30
        $progressForm.Refresh()

        $loadStart = Get-Date
        # Open(FilePath, UpdateLinks, ReadOnly).  We pass 0 for UpdateLinks
        # (no external links to refresh) and $false for ReadOnly (we intend
        # to SaveAs the loaded workbook to a new path).
        $workbook = $excel.Workbooks.Open($csvFilePath, 0, $false)
        $loadDuration = ((Get-Date) - $loadStart).TotalSeconds
        Write-Log "CSV loaded into Excel in $loadDuration seconds"
        $timeLabel.Text = "CSV loaded in $loadDuration seconds"
        $progressForm.Refresh()

        $worksheet = $workbook.Worksheets.Item(1)
        $worksheet.Name = "Parts Data"

        # Row 1 holds the header row (Export-Csv wrote it).  Data starts at
        # row 2.  We only need $headers so the "Importing data..." column
        # cleanup can find columns by name.
        $usedRange = $worksheet.UsedRange
        $rowCount = [int]$usedRange.Rows.Count - 1     # minus the header
        $colCount = [int]$usedRange.Columns.Count
        Write-Log "Loaded sheet size: $rowCount data rows x $colCount columns"

        $headers = @()
        for ($col = 1; $col -le $colCount; $col++) {
            $headers += "$($worksheet.Cells.Item(1, $col).Value2)"
        }

        # ============================================================
        # Formatting — identical to before, applied to the loaded sheet.
        # ============================================================

        $progressLabel.Text = "Formatting table..."
        $progressBar.Value = 70
        $progressForm.Refresh()

        $formatStart = Get-Date
        if ($worksheet.ListObjects.Count -gt 0) {
            $worksheet.ListObjects.Item(1).Unlist()
        }
        $listObject = $worksheet.ListObjects.Add(
            [Microsoft.Office.Interop.Excel.XlListObjectSourceType]::xlSrcRange,
            $usedRange, $null,
            [Microsoft.Office.Interop.Excel.XlYesNoGuess]::xlYes)
        $listObject.Name = $tableName
        $listObject.TableStyle = "TableStyleMedium2"
        Write-Log "Table formatting completed in $(((Get-Date) - $formatStart).TotalSeconds) seconds"

        $progressLabel.Text = "Applying cell formatting..."
        $progressBar.Value = 80
        $progressForm.Refresh()

        $cellFormatStart = Get-Date
        $usedRange.Cells.VerticalAlignment   = -4108   # xlCenter
        $usedRange.Cells.HorizontalAlignment = -4108   # xlCenter
        $usedRange.Cells.WrapText            = $false
        $usedRange.Cells.Font.Name           = "Courier New"
        $usedRange.Cells.Font.Size           = 12
        Write-Log "Cell formatting completed in $(((Get-Date) - $cellFormatStart).TotalSeconds) seconds"

        $progressLabel.Text = "Auto-fitting columns..."
        $progressBar.Value = 90
        $progressForm.Refresh()

        $autoFitStart = Get-Date
        $usedRange.Columns.AutoFit() | Out-Null
        Write-Log "Column auto-fit completed in $(((Get-Date) - $autoFitStart).TotalSeconds) seconds"

        # Left-align the Description column if it exists
        try {
            $descriptionColumn = $listObject.ListColumns | Where-Object { $_.Name -eq "Description" }
            if ($descriptionColumn) {
                $descriptionColumn.Range.Offset(1, 0).HorizontalAlignment = -4131   # xlLeft
            }
        } catch {
            Write-Log "Error while formatting Description column: $_"
        }

        # Remove any columns named "Importing data..."
        try {
            for ($col = $colCount; $col -ge 1; $col--) {
                $columnHeader = "$($worksheet.Cells.Item(1, $col).Value2)"
                if ($columnHeader -eq "Importing data...") {
                    $worksheet.Columns.Item($col).Delete()
                    Write-Log "Removed 'Importing data...' column at position $col"
                }
            }
        } catch {
            Write-Log "Error while removing columns: $_"
        }

        $progressLabel.Text = "Saving Excel file..."
        $progressBar.Value = 95
        $progressForm.Refresh()

        # Save and close.  SaveAs to xlsx with an explicit format so the
        # file lands as .xlsx regardless of any Excel default-format setting.
        $saveStart = Get-Date
        $workbook.SaveAs($excelFilePath, [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbook)
        $workbook.Close($false)
        $workbook = $null
        $excel.Quit()
        $excel = $null
        $saveDuration = ((Get-Date) - $saveStart).TotalSeconds
        Write-Log "Excel file saved in $saveDuration seconds"

        $endTime = Get-Date
        $totalDuration = ($endTime - $startTime).TotalSeconds
        Write-Log "Excel file created successfully at $excelFilePath in total time: $totalDuration seconds"

        $progressBar.Value = 100
        $progressLabel.Text = "Excel file created successfully!"
        $timeLabel.Text = "Total time: $totalDuration seconds"
        $progressForm.Refresh()
        Start-Sleep -Seconds 2
        $progressForm.Close()

        # Open the result in the built-in spreadsheet viewer (no Excel needed;
        # the viewer's "Open in Excel" button keeps the external option).
        # Callers that build several artifacts (e.g. the Parts Book Creator)
        # pass -NoAutoOpen to avoid surprise windows.
        if (-not $NoAutoOpen -and $excelFilePath -and (Test-Path $excelFilePath)) {
            try { Show-PmSpreadsheetViewer -Path $excelFilePath } catch { }
        }
    }
    catch {
        Write-Log "Error during Excel file creation: $($_.Exception.Message)"
        if ($progressForm -and $progressForm.Visible) {
            $progressLabel.Text = "Error: $($_.Exception.Message)"
            $progressForm.Refresh()
            Start-Sleep -Seconds 3
            $progressForm.Close()
        }
    }
    finally {
        if ($null -ne $workbook) {
            try { $workbook.Close($false) } catch { }
        }
        if ($null -ne $excel) {
            try { $excel.Quit() } catch { }
            try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }
        }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

# ============================================================
# Parts Book figure → parts-table rows (in memory)
# ============================================================
# The figure HTML is the SOURCE OF TRUTH.  These helpers parse a page's parts
# table straight into objects, so the merge no longer needs per-figure CSV
# files (the old "Convert-HtmlFigureToCsv" step).  CSVs are still produced on
# demand for Excel export / debugging via Convert-HtmlFigureToCsv.

function ConvertFrom-PmFigureCellHtml {
    # One table cell's HTML -> plain cell text.
    # Line/block boundaries become " | " so a REF. cell listing several figures
    # reads "Figure 18-1 | Figure 18-2" instead of running together.
    param([string]$CellHtml)
    $text = "$CellHtml"
    $text = [regex]::Replace($text, '(?is)<br\s*/?>', ' | ')
    $text = [regex]::Replace($text, '(?is)</(?:div|p|li|tr|td|th|h[1-6])\s*>', ' | ')
    $text = [regex]::Replace($text, '(?is)<[^>]+>', '')
    $text = $text -replace '&nbsp;', ' '
    $text = $text -replace '&amp;',  '&'
    $text = $text -replace '&lt;',   '<'
    $text = $text -replace '&gt;',   '>'
    $text = $text -replace '&quot;', '"'
    $text = $text -replace '&#39;',  "'"
    $text = ($text -replace '\s+', ' ').Trim()
    $text = $text -replace '(\s*\|\s*)+', ' | '
    $text = $text -replace '^[\s|]+|[\s|]+$', ''
    $cut = $text.IndexOf('<')
    if ($cut -ge 0) { $text = $text.Substring(0, $cut).Trim() }
    return $text
}

function Get-PmFigurePartsTableHtml {
    # Locates and cleans the inner HTML of a figure page's parts table.
    # Strips <script>/<style> (the embedded view block is not data) and drops
    # TOTALS rows (their markup used to leak into neighbouring cells).
    param([string]$HtmlContent, [string]$HtmlPath = '')

    if ([string]::IsNullOrWhiteSpace($HtmlContent)) { return $null }
    $content = [regex]::Replace($HtmlContent, '(?is)<script[^>]*>.*?</script>', ' ')
    $content = [regex]::Replace($content, '(?is)<style[^>]*>.*?</style>', ' ')

    # Classic markup: <TABLE BORDER="1" COLS="5" BORDERCOLOR="#808080">
    $patterns = @(
        '(?is)<table[^>]*border\s*=\s*"?#?1"?[^>]*cols\s*=\s*"?#?5"?[^>]*bordercolor\s*=\s*"?#?808080"?[^>]*>(.*?)</table>',
        '(?is)<table[^>]*bordercolor\s*=\s*"?#?808080"?[^>]*cols\s*=\s*"?#?5"?[^>]*>(.*?)</table>',
        '(?is)<table[^>]*cols\s*=\s*"?#?5"?[^>]*>(.*?)</table>'
    )
    $tableHtml = $null
    foreach ($p in $patterns) {
        $m = [regex]::Match($content, $p)
        if ($m.Success) { $tableHtml = $m.Groups[1].Value; break }
    }
    if ($null -eq $tableHtml) {
        # Fallback: the table whose rows carry the most cells (>=5 per row),
        # so differently-marked-up volumes still parse.
        $bestCells = $null
        $bestRows  = 0
        foreach ($tm in [regex]::Matches($content, '(?is)<table\b[^>]*>(.*?)</table>')) {
            $body = $tm.Groups[1].Value
            $goodRows = 0
            foreach ($rm in [regex]::Matches($body, '(?is)<tr[^>]*>(.*?)</tr>')) {
                $cells = [regex]::Matches($rm.Groups[1].Value, '(?is)<(td|th)\b[^>]*>')
                if ($cells.Count -ge 5) { $goodRows++ }
            }
            if ($goodRows -gt $bestRows) { $bestRows = $goodRows; $bestCells = $body }
        }
        if ($null -ne $bestCells -and $bestRows -ge 1) { $tableHtml = $bestCells }
    }
    if ($null -eq $tableHtml) { return $null }
    $tableHtml = [regex]::Replace($tableHtml, '(?is)<tr[^>]*class\s*=\s*"?[^">]*TOTALS[^">]*"?[^>]*>.*?</tr>', '')
    return $tableHtml
}

function ConvertFrom-PmFigurePartsTableHtml {
    # Table HTML -> row objects with the standard six columns.
    param([string]$TableHtml, [string]$HtmlPath = '')

    $rows = New-Object System.Collections.ArrayList
    if ([string]::IsNullOrWhiteSpace($TableHtml)) { return $rows }
    $headers = @('NO.','PART DESCRIPTION','REF.','STOCK NO.','PART NO.','CAGE')
    $rowMatches = [regex]::Matches($TableHtml, '(?is)<tr[^>]*>(.*?)</tr>')
    # Skip the two header rows, same as the original converter.
    for ($r = 2; $r -lt $rowMatches.Count; $r++) {
        $cellMatches = [regex]::Matches($rowMatches[$r].Groups[1].Value, '(?is)<(?:td|th)\b[^>]*>(.*?)</(?:td|th)>')
        if ($cellMatches.Count -eq 0) { continue }
        $values = New-Object System.Collections.ArrayList
        foreach ($cm in $cellMatches) { [void]$values.Add((ConvertFrom-PmFigureCellHtml $cm.Groups[1].Value)) }
        $allEmpty = $true
        foreach ($v in $values) { if ("$v" -ne '') { $allEmpty = $false; break } }
        if ($allEmpty) { continue }
        $obj = [ordered]@{}
        for ($c = 0; $c -lt $headers.Count; $c++) {
            $obj[$headers[$c]] = if ($c -lt $values.Count) { "$($values[$c])" } else { '' }
        }
        [void]$rows.Add([pscustomobject]$obj)
    }
    return $rows
}

function Get-PmFigureTableRows {
    # In-memory parse of one figure page (HTML) -> row objects.
    # Throws when the page has no parts table (drawing-only pages).
    param(
        [string]$HtmlPath,
        [string]$HtmlContent = ''
    )
    if ([string]::IsNullOrWhiteSpace($HtmlContent)) {
        if (-not (Test-Path $HtmlPath)) { throw "HTML file not found: $HtmlPath" }
        $HtmlContent = Get-Content -Path $HtmlPath -Raw -ErrorAction Stop
    }
    if ([string]::IsNullOrWhiteSpace($HtmlContent)) { throw "Empty HTML: $HtmlPath" }
    $tableHtml = Get-PmFigurePartsTableHtml -HtmlContent $HtmlContent -HtmlPath $HtmlPath
    if ($null -eq $tableHtml) { throw "Data table not found in $HtmlPath" }
    return (ConvertFrom-PmFigurePartsTableHtml -TableHtml $tableHtml -HtmlPath $HtmlPath)
}

function Convert-HtmlFigureToCsv {
    # Optional artifact writer (Excel export / debugging / tests).  The merge
    # itself parses HTML directly — no per-figure CSV files are required.
    param(
        [string]$HtmlPath,
        [string]$CsvPath = $null
    )

    if (-not (Test-Path $HtmlPath)) { throw "HTML file not found: $HtmlPath" }
    if ([string]::IsNullOrWhiteSpace($CsvPath)) {
        $CsvPath = [System.IO.Path]::ChangeExtension($HtmlPath, '.csv')
    }

    $rows = @(Get-PmFigureTableRows -HtmlPath $HtmlPath)
    if ($rows.Count -eq 0) { throw "Data table has no data rows in $HtmlPath" }

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('"NO.","PART DESCRIPTION","REF.","STOCK NO.","PART NO.","CAGE"')
    foreach ($row in $rows) {
        $cells = foreach ($col in @('NO.','PART DESCRIPTION','REF.','STOCK NO.','PART NO.','CAGE')) {
            '"' + (("$($row.$col)") -replace '"', '""') + '"'
        }
        $lines.Add(($cells -join ','))
    }

    $csvDir = Split-Path -Path $CsvPath -Parent
    if ($csvDir -and -not (Test-Path $csvDir)) {
        New-Item -ItemType Directory -Path $csvDir -Force | Out-Null
    }

    # UTF-8 without BOM — PS 5.1's Out-File -Encoding UTF8 writes a BOM
    [System.IO.File]::WriteAllLines(
        $CsvPath, $lines, (New-Object System.Text.UTF8Encoding($false)))

    Write-Log "Convert-HtmlFigureToCsv: $($rows.Count) row(s) -> $CsvPath"
    return $rows.Count
}

function Convert-FigureFolderToCsv {
    param(
        [string]$HtmlDir,
        [switch]$Overwrite
    )

    if (-not (Test-Path $HtmlDir)) { throw "Folder not found: $HtmlDir" }

    $converted = 0; $skipped = 0; $failed = 0; $errors = @()

    $files = @(Get-ChildItem -Path $HtmlDir -Filter "*.html" -File |
        Sort-Object -Property @{
            Expression = { if ($_.BaseName -match 'Figure (\d+)-(\d+)') { [int]$matches[1] * 10000 + [int]$matches[2] } else { 0 } }
        })

    foreach ($f in $files) {
        $csv = [System.IO.Path]::ChangeExtension($f.FullName, '.csv')
        if ((Test-Path $csv) -and -not $Overwrite) { $skipped++; continue }
        try {
            Convert-HtmlFigureToCsv -HtmlPath $f.FullName -CsvPath $csv | Out-Null
            $converted++
        } catch {
            $failed++
            $errors += "$($f.Name): $($_.Exception.Message)"
        }
    }

    return [PSCustomObject]@{
        Converted = $converted
        Skipped   = $skipped
        Failed    = $failed
        Errors    = $errors
    }
}

function Show-FigureConvertDialog {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Convert Figure HTML to CSV'
    $form.Size = New-Object System.Drawing.Size(600, 340)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblIntro = New-Object System.Windows.Forms.Label
    $lblIntro.Text = "Converts figure HTML files from a parts book into CSVs. The CSVs are written alongside the HTMLs."
    $lblIntro.Location = New-Object System.Drawing.Point(14, 14)
    $lblIntro.Size = New-Object System.Drawing.Size(560, 40)
    $lblIntro.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $form.Controls.Add($lblIntro)

    $lblDir = New-Object System.Windows.Forms.Label
    $lblDir.Text = "Figure folder:"
    $lblDir.Location = New-Object System.Drawing.Point(14, 70)
    $lblDir.Size = New-Object System.Drawing.Size(100, 24)
    $lblDir.TextAlign = 'MiddleRight'
    $lblDir.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($lblDir)

    $txtDir = New-Object System.Windows.Forms.TextBox
    $txtDir.Location = New-Object System.Drawing.Point(120, 70)
    $txtDir.Size = New-Object System.Drawing.Size(360, 24)
    $form.Controls.Add($txtDir)

    $btnBrowse = New-Object System.Windows.Forms.Button
    $btnBrowse.Text = "Browse..."
    $btnBrowse.Location = New-Object System.Drawing.Point(486, 70)
    $btnBrowse.Size = New-Object System.Drawing.Size(90, 24)
    $btnBrowse.FlatStyle = 'Flat'
    $btnBrowse.FlatAppearance.BorderSize = 0
    $btnBrowse.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $btnBrowse.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $btnBrowse.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnBrowse.Cursor = 'Hand'
    $btnBrowse.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Pick the folder containing figure HTML files"
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtDir.Text = $dlg.SelectedPath
        }
    })
    $form.Controls.Add($btnBrowse)

    $chkOverwrite = New-Object System.Windows.Forms.CheckBox
    $chkOverwrite.Text = "Overwrite existing CSVs"
    $chkOverwrite.Location = New-Object System.Drawing.Point(120, 102)
    $chkOverwrite.Size = New-Object System.Drawing.Size(200, 24)
    $chkOverwrite.Checked = $false
    $form.Controls.Add($chkOverwrite)

    $txtResult = New-Object System.Windows.Forms.TextBox
    $txtResult.Multiline = $true
    $txtResult.ReadOnly = $true
    $txtResult.ScrollBars = 'Vertical'
    $txtResult.Location = New-Object System.Drawing.Point(14, 136)
    $txtResult.Size = New-Object System.Drawing.Size(560, 130)
    $txtResult.Font = New-Object System.Drawing.Font("Consolas", 9)
    $txtResult.BackColor = [System.Drawing.Color]::White
    $txtResult.Text = "(no run yet)"
    $form.Controls.Add($txtResult)

    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = "Convert Folder"
    $btnRun.Location = New-Object System.Drawing.Point(14, 276)
    $btnRun.Size = New-Object System.Drawing.Size(140, 30)
    $btnRun.FlatStyle = 'Flat'
    $btnRun.FlatAppearance.BorderSize = 0
    $btnRun.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $btnRun.ForeColor = [System.Drawing.Color]::White
    $btnRun.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnRun.Cursor = 'Hand'
    $btnRun.Add_Click({
        $dir = $txtDir.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($dir) -or -not (Test-Path $dir)) {
            $txtResult.Text = "Pick a valid folder first."
            return
        }
        try {
            $r = Convert-FigureFolderToCsv -HtmlDir $dir -Overwrite:$chkOverwrite.Checked
            $msg = "Converted: $($r.Converted)`r`nSkipped:   $($r.Skipped)`r`nFailed:    $($r.Failed)"
            if ($r.Errors.Count -gt 0) {
                $msg += "`r`n`r`nErrors:`r`n" + (($r.Errors | Select-Object -First 5) -join "`r`n")
                if ($r.Errors.Count -gt 5) { $msg += "`r`n... ($($r.Errors.Count - 5) more, see UI.log)" }
            }
            $txtResult.Text = $msg
        } catch {
            $txtResult.Text = "Failed: $($_.Exception.Message)"
        }
    })
    $form.Controls.Add($btnRun)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = "Close"
    $btnClose.Location = New-Object System.Drawing.Point(474, 276)
    $btnClose.Size = New-Object System.Drawing.Size(100, 30)
    $btnClose.FlatStyle = 'Flat'
    $btnClose.FlatAppearance.BorderSize = 0
    $btnClose.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $btnClose.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $btnClose.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnClose.Cursor = 'Hand'
    $btnClose.Add_Click({ $form.Close() })
    $form.Controls.Add($btnClose)

    $form.CancelButton = $btnClose
    $form.ShowDialog() | Out-Null
}

# ============================================================
# Parts Book Creator — helpers
# ============================================================

function Get-BookKey {
    param([string]$FullName)
    return ($FullName -replace '[^\w\s-]', '' -replace '\s+', ' ').Trim()
}

function Sanitize-BookFolderName {
    param([string]$Name)
    $invalid = [System.IO.Path]::GetInvalidFileNameChars() + [System.IO.Path]::GetInvalidPathChars()
    foreach ($c in $invalid) { $Name = $Name -replace [regex]::Escape($c), '-' }
    return $Name
}

function New-PartsBookProgressForm {
    param([string]$Title = 'Processing Parts Books')

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(520, 200)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $bar = New-Object ModernProgressBar
    $bar.Location = New-Object System.Drawing.Point(12, 12)
    $bar.Size = New-Object System.Drawing.Size(480, 26)
    $form.Controls.Add($bar)

    $label = New-Object System.Windows.Forms.Label
    $label.Location = New-Object System.Drawing.Point(12, 46)
    $label.Size = New-Object System.Drawing.Size(480, 44)
    $label.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($label)

    $bookLabel = New-Object System.Windows.Forms.Label
    $bookLabel.Location = New-Object System.Drawing.Point(12, 94)
    $bookLabel.Size = New-Object System.Drawing.Size(480, 22)
    $bookLabel.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $bookLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $form.Controls.Add($bookLabel)

    return [PSCustomObject]@{ Form = $form; Bar = $bar; Label = $label; BookLabel = $bookLabel }
}

function Update-PartsBookProgress {
    param($Handle, [string]$Message, $Percent, [string]$Book = '')

    if (-not $Handle) { return }
    $pct = 0
    try {
        if ($Percent -is [array]) { if ($Percent.Count -gt 0) { $pct = [int][double]$Percent[0] } }
        elseif ($null -ne $Percent -and "$Percent" -ne '') { $pct = [int][double]$Percent }
    } catch { $pct = 0 }
    if ($pct -lt 0) { $pct = 0 }; if ($pct -gt 100) { $pct = 100 }

    $Handle.Bar.Value = $pct
    $Handle.Label.Text = $Message
    if ($Book) { $Handle.BookLabel.Text = "Current book: $Book" }
    $Handle.Form.Refresh()
    [System.Windows.Forms.Application]::DoEvents()
}

function Get-PartsBookTreeHtml {
    param([string]$BookName)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Paste Parts Book Tree HTML — $BookName"
    $form.Size = New-Object System.Drawing.Size(900, 700)
    $form.MinimumSize = New-Object System.Drawing.Size(700, 500)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblHead = New-Object System.Windows.Forms.Label
    $lblHead.Text = "In the browser window that opened: View Page Source (Ctrl+U), Ctrl+A, Ctrl+C, paste below."
    $lblHead.Dock = 'Top'
    $lblHead.Height = 28
    $lblHead.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 0)
    $lblHead.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblHead)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(680, 10)
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 32)
    $cancelBtn.Anchor = 'Top,Right'
    $cancelBtn.FlatStyle = 'Flat'
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = 'Hand'
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "Accept"
    $okBtn.Location = New-Object System.Drawing.Point(780, 10)
    $okBtn.Size = New-Object System.Drawing.Size(100, 32)
    $okBtn.Anchor = 'Top,Right'
    $okBtn.FlatStyle = 'Flat'
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Cursor = 'Hand'
    $okBtn.Add_Click({
        if ([string]::IsNullOrWhiteSpace($txtPaste.Text)) { return }
        $form.Tag = $txtPaste.Text
        $form.Close()
    })
    $btnBar.Controls.Add($okBtn)

    $txtPaste = New-Object System.Windows.Forms.TextBox
    $txtPaste.Multiline = $true
    $txtPaste.MaxLength = 0
    $txtPaste.Dock = 'Fill'
    $txtPaste.ScrollBars = 'Both'
    $txtPaste.WordWrap = $false
    $txtPaste.Font = New-Object System.Drawing.Font("Consolas", 8)
    $txtPaste.AcceptsReturn = $true
    $txtPaste.Padding = New-Object System.Windows.Forms.Padding(8)
    $form.Controls.Add($txtPaste)
    $txtPaste.BringToFront()

    # Offline path: import a previously saved <select> page or text dump.
    Add-PmPasteFileLoader -Bar $btnBar -TextBox $txtPaste | Out-Null

    $form.CancelButton = $cancelBtn
    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function ConvertFrom-PartsBookTree {
    param(
        [string]$HtmlContent,
        $Row,
        [string]$DirectoryPath
    )

    if ([string]::IsNullOrWhiteSpace($HtmlContent)) { throw "Empty HTML." }
    if (-not (Test-Path $DirectoryPath)) { New-Item -ItemType Directory -Path $DirectoryPath -Force | Out-Null }

    $htmlDoc = $null
    try {
        $htmlDoc = New-PmHtmlDoc -Content $HtmlContent

        $msBookNo = "$($Row.'MS Book No')"
        $volume   = "$($Row.Volume)"

        if ([string]::IsNullOrWhiteSpace($msBookNo) -or [string]::IsNullOrWhiteSpace($volume)) {
            $titleEl = $htmlDoc.getElementById("book_title")
            if ($titleEl -and $titleEl.innerText -match "MS(\d+)\s+VOLUME\s+([A-Z])") {
                $msBookNo = $matches[1]; $volume = $matches[2]
            }
        }
        if ([string]::IsNullOrWhiteSpace($msBookNo) -or [string]::IsNullOrWhiteSpace($volume)) {
            throw "Could not determine MS Book No / Volume for this book."
        }

        $volumesToUrlPath  = Join-Path $DirectoryPath "Volumes-to-URL.csv"
        $sectionNamesPath  = Join-Path $DirectoryPath "SectionNames.txt"

        "Figure No.,Name,Section No.,MS Book No,Volume,URL" |
            Out-File -FilePath $volumesToUrlPath -Encoding UTF8

        $container = $htmlDoc.getElementById("Ryan_fault")
        if (-not $container) {
            foreach ($d in $htmlDoc.getElementsByTagName("div")) {
                try {
                    $s = $d.getAttribute("style")
                    if ($s -and $s -like "*height:100%*overflow-y:scroll*") { $container = $d; break }
                } catch { }
            }
        }
        if (-not $container) { throw "Could not find phbk content container." }

        $treeUl = $null
        foreach ($u in $container.getElementsByTagName("ul")) {
            try {
                if ($u.id -eq "phbk_tree" -or $u.className -eq "treeview") { $treeUl = $u; break }
            } catch { }
        }
        if (-not $treeUl) { throw "Could not find phbk_tree." }

        # Collect sections, then sort numerically ascending
        $sectionData = @()
        foreach ($secLi in @($treeUl.getElementsByTagName("li") | Where-Object { $_.getAttribute("sno") })) {
            $sectionNo = $secLi.getAttribute("sno")
            $secSpan   = $secLi.getElementsByTagName("span") | Where-Object { $_.className -ne "go_fig" } | Select-Object -First 1
            if (-not $secSpan) { continue }

            $secText  = $secSpan.innerText -replace '^Section \d+\s+', ''
            $secName  = "Section $sectionNo $secText"
            $figList  = $secLi.getElementsByTagName("ul") | Select-Object -First 1

            $figures = @()
            if ($figList) {
                foreach ($figLi in @($figList.getElementsByTagName("li") | Where-Object { $_.getAttribute("figno") })) {
                    $figno = $figLi.getAttribute("figno")
                    if (-not $figno) { continue }
                    $figSpan = $figLi.getElementsByTagName("span") | Where-Object { $_.className -eq "go_fig" } | Select-Object -First 1
                    if (-not $figSpan) { continue }
                    $figures += [PSCustomObject]@{
                        Figno = $figno
                        Name  = ($figSpan.innerText -replace "^\d+-\d+\s+", "")
                    }
                }
            }

            $sectionData += [PSCustomObject]@{
                Number  = [int]$sectionNo
                Name    = $secName
                Figures = $figures
            }
        }

        $sectionData = @($sectionData | Sort-Object -Property Number)

        $sectionNames = @()
        $figCount     = 0

        foreach ($sec in $sectionData) {
            $sectionNames += $sec.Name

            # Sort figures numerically within the section too
            $orderedFigs = @($sec.Figures | Sort-Object -Property @{
                Expression = { if ($_.Figno -match '-(\d+)$') { [int]$matches[1] } else { 0 } }
            })

            foreach ($fig in $orderedFigs) {
                $url = "https://www1.mtsc.usps.gov/apps/phbk/content/printfigandtable.php?msbookno=$msBookNo&volno=$volume&secno=$($sec.Number)&figno=$($fig.Figno)&viewerflag=d&layout=L11"
                "$($fig.Figno),`"$($fig.Name)`",$($sec.Number),$msBookNo,$volume,$url" |
                    Out-File -FilePath $volumesToUrlPath -Encoding UTF8 -Append
                $figCount++
            }
        }

        # Section names now live in Config.json (SectionMap) — no text file.
        $sectionMap = [ordered]@{}
        foreach ($sec in $sectionData) {
            if ("$($sec.Name)" -and "$($sec.Number)") { $sectionMap["Section $($sec.Number)"] = "$($sec.Name)".Trim() }
        }

        return [PSCustomObject]@{
            VolumesToUrlPath = $volumesToUrlPath
            SectionNamesPath = ''
            SectionMap       = $sectionMap
            FigureCount      = $figCount
            MsBookNo         = $msBookNo
            Volume           = $volume
        }
    } finally {
        Remove-PmHtmlDoc -Doc $htmlDoc
    }
}

function ConvertFrom-PartsBookTreeFallback {
    param([string]$HtmlContent, $Row, [string]$DirectoryPath)

    $msBookNo = "$($Row.'MS Book No')"
    $volume   = "$($Row.Volume)"

    $volumesToUrlPath = Join-Path $DirectoryPath "Volumes-to-URL.csv"
    $sectionNamesPath = Join-Path $DirectoryPath "SectionNames.txt"

    "Figure No.,Name,Section No.,MS Book No,Volume,URL" |
        Out-File -FilePath $volumesToUrlPath -Encoding UTF8

    $sectionNames = @()
    $figCount = 0

    $secRx = '<li[^>]*sno="(\d+)"[^>]*><div[^>]*></div><span[^>]*>(.*?)</span>'
    $secMatches = [regex]::Matches($HtmlContent, $secRx)

    $parsed = @()
    foreach ($sm in $secMatches) {
        $parsed += [PSCustomObject]@{
            Number = [int]$sm.Groups[1].Value
            Text   = $sm.Groups[2].Value
        }
    }
    $parsed = @($parsed | Sort-Object -Property Number)

    foreach ($sec in $parsed) {
        $sectionNo = $sec.Number
        $secText   = $sec.Text -replace '^Section \d+\s+', ''
        $sectionNames += "Section $sectionNo $secText"
        $figRx = '<li[^>]*figno="' + $sectionNo + '-(\d+)"[^>]*><span\s+class="go_fig">(.*?)</span>'
        $figMatches = [regex]::Matches($HtmlContent, $figRx)
        $figMatches = @($figMatches | Sort-Object -Property @{ Expression = { [int]$_.Groups[1].Value } })

        foreach ($fm in $figMatches) {
            $figno = "$sectionNo-$($fm.Groups[1].Value)"
            $cleanFigName = ($fm.Groups[2].Value -replace "^\d+-\d+\s+", "")
            $url = "https://www1.mtsc.usps.gov/apps/phbk/content/printfigandtable.php?msbookno=$msBookNo&volno=$volume&secno=$sectionNo&figno=$figno&viewerflag=d&layout=L11"
            "$figno,`"$cleanFigName`",$sectionNo,$msBookNo,$volume,$url" |
                Out-File -FilePath $volumesToUrlPath -Encoding UTF8 -Append
            $figCount++
        }
    }

    # Section names travel in Config.json now (SectionMap) — no text file.
    $sectionMap = [ordered]@{}
    foreach ($sec in $parsed) {
        $secText = $sec.Text -replace '^Section \d+\s+', ''
        $sectionMap["Section $($sec.Number)"] = "$secText".Trim()
    }

    return [PSCustomObject]@{
        VolumesToUrlPath = $volumesToUrlPath
        SectionNamesPath = ''
        SectionMap       = $sectionMap
        FigureCount      = $figCount
        MsBookNo         = $msBookNo
        Volume           = $volume
    }
}

function Get-PartsBookSections {
    # Extracts section entries (sno + display name) from handbook tree HTML,
    # whether that HTML came from the phbk index page or from the
    # build_Tree_sections.php AJAX response.
    param([string]$Html)

    $out = @()
    if ([string]::IsNullOrWhiteSpace($Html)) { return $out }

    foreach ($m in [regex]::Matches($Html, '(?is)<li\b(?<attrs>[^>]*\bsno\s*=\s*["''](?<sno>\d+)[^>]*)>(?<body>.*?)</li>')) {
        $span = [regex]::Match($m.Groups['body'].Value, '(?is)<span\b[^>]*>(?<t>.*?)</span>')
        if (-not $span.Success) { continue }
        $name = [System.Net.WebUtility]::HtmlDecode(($span.Groups['t'].Value -replace '(?is)<[^>]+>', ''))
        $name = ($name -replace '\s+', ' ').Trim()
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        $out += [PSCustomObject]@{ Number = $m.Groups['sno'].Value; Name = $name }
    }
    return $out
}

function Get-PartsBookFigures {
    # Extracts figure entries (figno + name) from a section_figures.php
    # AJAX response.
    param([string]$Html)

    $out = @()
    if ([string]::IsNullOrWhiteSpace($Html)) { return $out }

    foreach ($m in [regex]::Matches($Html, '(?is)<li\b(?<attrs>[^>]*\bfigno\s*=\s*["''](?<figno>[\w.-]+)[^>]*)>(?<body>.*?)</li>')) {
        $span = [regex]::Match($m.Groups['body'].Value, '(?is)<span\b[^>]*>(?<t>.*?)</span>')
        if (-not $span.Success) { continue }
        $name = [System.Net.WebUtility]::HtmlDecode(($span.Groups['t'].Value -replace '(?is)<[^>]+>', ''))
        $name = ($name -replace '\s+', ' ').Trim()
        $name = $name -replace '^[\w]+-\d+\s+', ''
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        $out += [PSCustomObject]@{ Figno = $m.Groups['figno'].Value; Name = $name }
    }
    return $out
}

function Get-PartsBookTreeFromWeb {
    # Auto-fetches the handbook tree (sections + figures) for one book and
    # returns a synthetic HTML document shaped like the pasted page, so the
    # existing ConvertFrom-PartsBookTree / -Fallback parsers work unchanged.
    #
    # Endpoints (from the phbk viewer's own treeControl.js / main.js):
    #   GET  index.php?msbookno=N&volno=V        — shell; may render sections
    #   POST content/build_Tree_sections.php     — section <li>s  {booknum, vol}
    #   POST ajax/section_figures.php            — figure <li>s   {booknum, vol, section}
    param(
        [Parameter(Mandatory)][string]$MsBookNo,
        [Parameter(Mandatory)][string]$Volume,
        [int]$TimeoutSec = 30
    )

    $phbkBase = 'https://www1.mtsc.usps.gov/apps/phbk'

    # 1. Sections — index page first, then the AJAX tree builder as fallback.
    $sections = @()
    $sectionHtml = ''
    try {
        $page = Invoke-PmHttpGet -Url "$phbkBase/index.php?msbookno=$MsBookNo&volno=$Volume" -TimeoutSec $TimeoutSec
        $sectionHtml = $page
        $sections = @(Get-PartsBookSections -Html $page)
    } catch {
        Write-Log "Get-PartsBookTreeFromWeb: index page failed: $($_.Exception.Message)"
    }

    if ($sections.Count -eq 0) {
        $treeResp = Invoke-PmHttpPost -Url "$phbkBase/content/build_Tree_sections.php" -Form @{ booknum = $MsBookNo; vol = $Volume } -TimeoutSec $TimeoutSec
        $sectionHtml = $treeResp
        $sections = @(Get-PartsBookSections -Html $treeResp)
    }
    if ($sections.Count -eq 0) {
        $dump = Save-DebugHtml -Html $sectionHtml -Tag 'phbk-tree'
        throw "No sections found in the handbook tree for MS-$MsBookNo Vol $Volume. Debug dump: $dump"
    }
    Write-Log "Get-PartsBookTreeFromWeb: found $($sections.Count) section(s)"

    # 2. Figures per section via the lazy-load endpoint.
    $sb = New-Object System.Text.StringBuilder
    $figureCount = 0
    foreach ($sec in $sections) {
        [void]$sb.Append('<li sno="' + $sec.Number + '" special_char="' + $sec.Number + '"><div class="hitarea"></div><span>' + [System.Net.WebUtility]::HtmlEncode($sec.Name) + '</span><ul>')
        # Section 1 is the handbook front page (section_1.php) and carries no
        # figures, so only query the figure endpoint for sections >= 2.
        if ([int]$sec.Number -ge 2) {
            try {
                $figResp = Invoke-PmHttpPost -Url "$phbkBase/ajax/section_figures.php" -Form @{ booknum = $MsBookNo; vol = $Volume; section = $sec.Number } -TimeoutSec $TimeoutSec
                foreach ($fig in @(Get-PartsBookFigures -Html $figResp)) {
                    [void]$sb.Append('<li figno="' + $fig.Figno + '"><span class="go_fig">' + $fig.Figno + ' ' + [System.Net.WebUtility]::HtmlEncode($fig.Name) + '</span></li>')
                    $figureCount++
                }
            } catch {
                Write-Log "Get-PartsBookTreeFromWeb: figures for section $($sec.Number) failed: $($_.Exception.Message)"
            }
        }
        [void]$sb.Append('</ul></li>')
    }

    if ($figureCount -eq 0) {
        $dump = Save-DebugHtml -Html $sectionHtml -Tag 'phbk-tree'
        throw "No figures found for MS-$MsBookNo Vol $Volume. Debug dump: $dump"
    }

    Write-Log "Get-PartsBookTreeFromWeb: fetched $figureCount figure(s)"
    return '<html><body><div id="Ryan_fault"><ul id="phbk_tree" class="treeview">' + $sb.ToString() + '</ul></div></body></html>'
}

function Export-PartsBookFigures {
    param(
        $VolumesToUrlData,
        [string]$DirectoryPath,
        [string]$BookName,
        $ProgressHandle
    )

    $htmlCsvDir = Join-Path $DirectoryPath "HTML and CSV Files"
    if (-not (Test-Path $htmlCsvDir)) { New-Item -ItemType Directory -Path $htmlCsvDir -Force | Out-Null }

    # Sort numerically: section first, then figure within section
    $rows = @(ConvertTo-FlatArray -Source $VolumesToUrlData) |
        Sort-Object -Property @{
            Expression = {
                $fn = "$($_.'Figure No.')"
                if ($fn -match '^(\d+)-(\d+)$') { [int]$matches[1] * 10000 + [int]$matches[2] }
                else { 0 }
            }
        }

    $total = $rows.Count
    if ($total -eq 0) { return 0 }

    $done = 0
    foreach ($row in $rows) {
        $done++
        Update-PartsBookProgress -Handle $ProgressHandle `
            -Message "Downloading figure $done of $total" `
            -Percent ([double]$done / $total * 100) `
            -Book $BookName

        $figno = "$($row.'Figure No.')" -replace '[^\w\d-]', '_'
        $url   = "$($row.URL)"
        if ([string]::IsNullOrWhiteSpace($url)) { continue }

        $htmlPath = Join-Path $htmlCsvDir "Figure $figno.html"
        try {
            $resp = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 30
            if ($resp.StatusCode -eq 200) {
                Set-Content -Path $htmlPath -Value $resp.Content -Encoding UTF8
                # Build-time processing (encoding cleanup + static view block).
                # No figure CSV is produced: the merge parses the HTML directly.
                Optimize-PmFigureHtmlFile -Path $htmlPath | Out-Null
            }
        } catch {
            Write-Log "Export-PartsBookFigures: failed $figno : $($_.Exception.Message)"
        }
    }
    return $done
}

function Merge-PartsBookSections {
    param(
        [string]$SourceDir,
        [string]$SiteCsvPath,
        [string]$PartsBookName,
        $ProgressHandle = $null
    )

    $mergeStart = Get-Date

    $combinedDir = Join-Path $SourceDir "CombinedSections"
    if (-not (Test-Path $combinedDir)) { New-Item -ItemType Directory -Path $combinedDir -Force | Out-Null }

    # The figure HTML is the source of truth: parse it directly.  A folder that
    # still has CSV-only figures (legacy) mixes both — prefer the page, fall
    # back to the CSV — so nothing is lost while older books migrate.
    $byBase = @{}
    foreach ($f in @(Get-ChildItem -Path (Join-Path $SourceDir "HTML and CSV Files") -Filter "Figure *.html" -File -ErrorAction SilentlyContinue)) {
        $byBase[$f.BaseName] = $f
    }
    foreach ($f in @(Get-ChildItem -Path (Join-Path $SourceDir "HTML and CSV Files") -Filter "Figure *.csv" -File -ErrorAction SilentlyContinue)) {
        if (-not $byBase.ContainsKey($f.BaseName)) { $byBase[$f.BaseName] = $f }
    }
    $csvFiles = @($byBase.Values | Sort-Object -Property BaseName)
    Write-Log "Merge: found $($csvFiles.Count) figure page(s) to combine"

    # Numeric ascending group sort (Section 2, 3, ..., 9, 10, ..., 20)
    $groups = @(
        $csvFiles |
            Group-Object { $_.BaseName -replace 'Figure (\d+)-\d+', '$1' } |
            Sort-Object -Property @{ Expression = { [int]$_.Name } }
    )
    Write-Log "Merge: $($groups.Count) section group(s) to process"

    # ---- Load site data and pre-add columns ONCE ----
    $siteData = $null
    $bookCol  = $null
    if ($SiteCsvPath -and (Test-Path $SiteCsvPath)) {
        $loadStart = Get-Date
        # @() keeps a ONE-row site CSV an array (Import-Csv returns a bare
        # object for a single row, and .Count would then be $null → no index
        # built → everything falls through to "Not Stocked Locally").
        $siteData = @(Import-Csv -Path $SiteCsvPath)
        if ($siteData.Count -gt 0) {
            if (-not $siteData[0].PSObject.Properties['Changed Part (NSN)']) {
                $siteData | ForEach-Object { $_ | Add-Member -NotePropertyName 'Changed Part (NSN)' -NotePropertyValue '' -Force }
            }
            $bookCol = $PartsBookName -replace '[^\w\s-]', '' -replace '\s+', ' '
            if (-not $siteData[0].PSObject.Properties[$bookCol]) {
                $siteData | ForEach-Object { $_ | Add-Member -NotePropertyName $bookCol -NotePropertyValue '' -Force }
            }
        }
        Write-Log "Merge: loaded $($siteData.Count) site row(s) in $([int]((Get-Date)-$loadStart).TotalSeconds)s; bookCol='$bookCol'"
    }

    # ---- Hashtable indexes over the site data ----------------------------
    # Previously every figure row ran two full `$siteData | Where-Object`
    # scans (NSN, then OEM 1/2/3).  With ~21k site rows and ~87k combined
    # book rows that was ~2 billion row comparisons per full update.  These
    # first-match-wins indexes make each lookup O(1); behavior is identical
    # to the old "first matching row in file order" semantics.
    $nsnIndex = @{}
    $oemIndex = @{}
    if ($siteData -and $siteData.Count -gt 0) {
        $siteIdx = 0
        foreach ($part in $siteData) {
            $nsn = "$($part.'Part (NSN)')"
            if (-not [string]::IsNullOrEmpty($nsn) -and -not $nsnIndex.ContainsKey($nsn)) {
                $nsnIndex[$nsn] = $siteIdx
            }
            foreach ($oemCol in @('OEM 1','OEM 2','OEM 3')) {
                $oemVal = "$($part.$oemCol)"
                if (-not [string]::IsNullOrEmpty($oemVal) -and -not $oemIndex.ContainsKey($oemVal)) {
                    $oemIndex[$oemVal] = $siteIdx
                }
            }
            $siteIdx++
        }
        Write-Log "Merge: indexed $($nsnIndex.Count) NSN(s) and $($oemIndex.Count) OEM(s) from $($siteData.Count) site row(s)"
    }

    $groupIdx = 0
    foreach ($group in $groups) {
        $groupIdx++
        $groupStart = Get-Date
        $figNum = $group.Name
        $sectionFile = Join-Path $combinedDir "Section $figNum.csv"

        # Pump the message queue so the UI doesn't go gray
        Update-PartsBookProgress -Handle $ProgressHandle `
            -Message "Merging section $figNum ($groupIdx of $($groups.Count))..." `
            -Percent (($groupIdx - 1) / [double]$groups.Count * 100) `
            -Book $PartsBookName

        Write-Log "Merge: section $figNum start ($($group.Group.Count) figure file(s))"

        $allRows = @()

        # Numeric ascending within a section (2-1, 2-2, ..., 2-10)
        $orderedFiles = @($group.Group | Sort-Object -Property @{
            Expression = { if ($_.BaseName -match 'Figure \d+-(\d+)') { [int]$matches[1] } else { 0 } }
        })

        foreach ($file in $orderedFiles) {
            try {
                if ($file.Extension -ieq '.html') {
                    $csvContent = @(Get-PmFigureTableRows -HtmlPath $file.FullName)
                } else {
                    $csvContent = @(Import-Csv -Path $file.FullName)
                }
            } catch {
                # Drawing-only pages have no parts table — that is not an error.
                Write-Log "Merge: skipping $($file.Name) — $($_.Exception.Message)"
                continue
            }
            if ($csvContent.Count -eq 0) { continue }

            if (-not $csvContent[0].PSObject.Properties['Location']) {
                $csvContent | ForEach-Object { $_ | Add-Member -NotePropertyName 'Location' -NotePropertyValue '' -Force }
            }
            if (-not $csvContent[0].PSObject.Properties['QTY']) {
                $csvContent | ForEach-Object { $_ | Add-Member -NotePropertyName 'QTY' -NotePropertyValue '' -Force }
            }

            foreach ($row in $csvContent) {
                if ($row.'STOCK NO.' -eq "" -and $row.'PART NO.' -eq "" -and $row.'CAGE' -eq "" -and $row.'Location' -eq "") { continue }
                if (-not $row.'REF.') { $row.'REF.' = "Figure $($file.BaseName -replace '^Figure\s+', '')" }

                if ($siteData) {
                    $stockNo = "$($row.'STOCK NO.')"
                    $partNo  = "$($row.'PART NO.')"

                    $matchIdx = -1
                    if (-not [string]::IsNullOrEmpty($stockNo) -and $nsnIndex.ContainsKey($stockNo)) {
                        $matchIdx = $nsnIndex[$stockNo]
                    }
                    if ($matchIdx -ge 0) {
                        $match = $siteData[$matchIdx]
                        $row.'Location' = Format-PmCellText $match.'Location'
                        $row.'QTY'      = Format-PmCellText $match.'QTY'
                        $figRef = "Figure " + ($row.'REF.' -replace '^Figure\s+', '' -replace '\.csv$', '')
                        $existing = "$($siteData[$matchIdx].$bookCol)"
                        if ([string]::IsNullOrEmpty($existing)) { $siteData[$matchIdx].$bookCol = $figRef }
                        elseif ($existing -notmatch [regex]::Escape($figRef)) { $siteData[$matchIdx].$bookCol = "$existing | $figRef" }
                    } else {
                        $oemIdx = -1
                        if (-not [string]::IsNullOrEmpty($partNo) -and $oemIndex.ContainsKey($partNo)) {
                            $oemIdx = $oemIndex[$partNo]
                        }
                        if ($oemIdx -ge 0) {
                            $prev = $siteData[$oemIdx].'Part (NSN)'
                            if ($stockNo -eq "NSL" -or [string]::IsNullOrEmpty($stockNo)) {
                                $siteData[$oemIdx].'Changed Part (NSN)' = 'No standard NSN'
                            } else {
                                $siteData[$oemIdx].'Changed Part (NSN)' = $prev
                                $siteData[$oemIdx].'Part (NSN)' = $stockNo
                            }
                            $row.'Location' = Format-PmCellText $siteData[$oemIdx].'Location'
                            $row.'QTY'      = Format-PmCellText $siteData[$oemIdx].'QTY'
                            $figRef = "Figure " + ($row.'REF.' -replace '^Figure\s+', '' -replace '\.csv$', '')
                            $existing = "$($siteData[$oemIdx].$bookCol)"
                            if ([string]::IsNullOrEmpty($existing)) { $siteData[$oemIdx].$bookCol = $figRef }
                            elseif ($existing -notmatch [regex]::Escape($figRef)) { $siteData[$oemIdx].$bookCol = "$existing | $figRef" }
                        } else {
                            $row.'Location' = 'Not Stocked Locally'
                        }
                    }
                } else {
                    $row.'Location' = 'Site data not available'
                }

                $allRows += $row
            }
        }

        $allRows | Export-Csv -Path $sectionFile -NoTypeInformation
        Write-Log "Merge: section $figNum done — $($allRows.Count) row(s) in $([int]((Get-Date)-$groupStart).TotalSeconds)s"
    }

    if ($siteData -and (Test-Path $SiteCsvPath)) {
        $siteData | Export-Csv -Path $SiteCsvPath -NoTypeInformation
        Write-Log "Merge-PartsBookSections: updated $SiteCsvPath"
    }

    Write-Log "Merge-PartsBookSections: TOTAL $([int]((Get-Date)-$mergeStart).TotalSeconds)s"
    return $combinedDir
}

function New-PartsBookExcel {
    param(
        [string]$SourceDir,
        [string]$CombinedCsvDir,
        [string]$BookName,
        $ProgressHandle
    )

    $excelPath = Join-Path $SourceDir "$((Split-Path $SourceDir -Leaf)).xlsx"
    $excel = $null; $workbook = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Add()

        while ($workbook.Sheets.Count -gt 1) { $workbook.Sheets.Item(1).Delete() }

        $sectionCsvFiles = @(Get-ChildItem -Path $CombinedCsvDir -Filter "Section *.csv" -ErrorAction SilentlyContinue)
        if ($sectionCsvFiles.Count -eq 0) { throw "No section CSVs in $CombinedCsvDir" }

        # Numeric ascending (Section 2, 3, ..., 20)
        $sectionCsvFiles = @($sectionCsvFiles | Sort-Object -Property @{
            Expression = { if ($_.BaseName -match '^Section (\d+)$') { [int]$matches[1] } else { 0 } }
        })

        $total = [int]$sectionCsvFiles.Count
        $i = 0

        foreach ($file in $sectionCsvFiles) {
            $i++
            Update-PartsBookProgress -Handle $ProgressHandle `
                -Message "Building worksheet $i of $total : $($file.BaseName)" `
                -Percent ([double]$i / $total * 100) `
                -Book $BookName

            $csvContent = @(Import-Csv -Path $file.FullName)
			$ws = $workbook.Sheets.Add([System.Reflection.Missing]::Value,
									   $workbook.Sheets.Item($workbook.Sheets.Count))
			$ws.Name = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)

            $headers = @('NO.','STOCK NO.','PART DESCRIPTION','PART NO.','REF.','QTY','LOCATION','CAGE')
            for ($c = 0; $c -lt $headers.Count; $c++) { $ws.Cells.Item(1, $c + 1) = $headers[$c] }

            $rowCount = $csvContent.Count
            if ($rowCount -gt 0) {
                $arr = New-Object 'object[,]' $rowCount, $headers.Count
                for ($r = 0; $r -lt $rowCount; $r++) {
                    for ($c = 0; $c -lt $headers.Count; $c++) {
                        $arr[$r, $c] = $csvContent[$r].$($headers[$c])
                    }
                }
                $rng = $ws.Range($ws.Cells.Item(2, 1), $ws.Cells.Item($rowCount + 1, $headers.Count))
                $rng.Value2 = $arr
            }

            $used = $ws.UsedRange
            if ($ws.ListObjects.Count -gt 0) { $ws.ListObjects.Item(1).Unlist() }
            $lo = $ws.ListObjects.Add(
                [Microsoft.Office.Interop.Excel.XlListObjectSourceType]::xlSrcRange,
                $used, $null,
                [Microsoft.Office.Interop.Excel.XlYesNoGuess]::xlYes)
            $lo.Name = "$($ws.Name)Table"
            $lo.TableStyle = "TableStyleMedium2"

            foreach ($col in $lo.ListColumns) {
                $col.Range.EntireColumn.AutoFit() | Out-Null
                $col.Range.VerticalAlignment = -4108
                if ($col.Name -eq 'PART DESCRIPTION') {
                    $col.Range.Cells(1,1).HorizontalAlignment = -4108
                    $col.Range.Offset(1,0).HorizontalAlignment = -4131
                } else {
                    $col.Range.HorizontalAlignment = -4108
                }
            }

            $refIdx = -1
            for ($c = 0; $c -lt $headers.Count; $c++) { if ($headers[$c] -eq 'REF.') { $refIdx = $c + 1; break } }
            if ($refIdx -gt 0 -and $rowCount -gt 0) {
                for ($r = 2; $r -le $rowCount + 1; $r++) {
                    $v = $ws.Cells.Item($r, $refIdx).Value2
                    if ($v -and "$v" -match 'Figure \d+-\d+') {
                        # REF. stores the CSV filename (e.g. "Figure 2-1.csv").
                        # Strip the extension so we look for the HTML that
                        # Export-PartsBookFigures wrote alongside it.
                        $figName  = ("$v" -replace '\.csv$', '').Trim()
                        $htmlPath = Join-Path $SourceDir "HTML and CSV Files\$figName.html"
                        if (Test-Path $htmlPath) {
                            # file:/// URI so paths with spaces
                            # ("HTML and CSV Files") survive intact.
                            try {
                                $uri = (New-Object System.Uri -ArgumentList $htmlPath).AbsoluteUri
                            } catch {
                                $uri = $htmlPath
                            }
                            $cell = $ws.Cells.Item($r, $refIdx)
                            $ws.Hyperlinks.Add($cell, $uri, "", "", $figName) | Out-Null
                        }
                    }
                }
            }
        }

        Update-PartsBookProgress -Handle $ProgressHandle -Message "Saving workbook..." -Percent 95 -Book $BookName
        $workbook.SaveAs($excelPath, [Microsoft.Office.Interop.Excel.XlFileFormat]::xlOpenXMLWorkbook)
        return $excelPath
    } finally {
        if ($workbook) { try { $workbook.Close($false) } catch { } }
        if ($excel) {
            try { $excel.Quit() } catch { }
            try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }
        }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

function Repair-PartsBookFigureHyperlinks {
    # Walks every worksheet in the workbook, finds the REF. column, and
    # normalizes any figure hyperlink to point at the real ".html" file
    # sitting next to its ".csv".  Handles all four historical states:
    #   (a) bare text "Figure 2-1.csv", no hyperlink      -> add hyperlink
    #   (b) hyperlink -> "Figure 2-1.csv"                 -> retarget to .html
    #   (c) hyperlink -> "Figure 2-1.html", display dirty -> clean display
    #   (d) hyperlink -> "Figure 2-1.html", display clean -> skip
    # Returns the number of cells repaired.  Idempotent.
    param(
        [string]$ExcelPath,
        [string]$SourceDir
    )

    if (-not (Test-Path $ExcelPath)) { return 0 }
    $htmlCsvDir = Join-Path $SourceDir "HTML and CSV Files"
    if (-not (Test-Path $htmlCsvDir)) { return 0 }

    $repairs = 0
    $excel = $null; $wb = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open($ExcelPath)

        foreach ($ws in @($wb.Worksheets)) {
            # Locate the REF. column (case-insensitive, tolerant of trailing space)
            $refCol = 0
            $lastCol = [Math]::Max(20, [int]$ws.UsedRange.Columns.Count)
            for ($c = 1; $c -le $lastCol; $c++) {
                $hdr = "$($ws.Cells.Item(1, $c).Value2)".Trim()
                if ($hdr -ieq 'REF.') { $refCol = $c; break }
            }
            if ($refCol -eq 0) { continue }

            $lastRow = [int]$ws.UsedRange.Rows.Count
            if ($lastRow -lt 2) { continue }

            for ($r = 2; $r -le $lastRow; $r++) {
                if (($r % 100) -eq 0) {
                    try { [System.Windows.Forms.Application]::DoEvents() } catch { }
                }

                $cell = $ws.Cells.Item($r, $refCol)
                $val  = "$($cell.Value2)"
                if ($val -notmatch 'Figure\s+\d+-\d+') { continue }

                # Canonical display text: "Figure 2-1" (no extension)
                $figName = ($val -replace '\.csv$', '' -replace '\.html$', '').Trim()
                $htmlPath = Join-Path $htmlCsvDir "$figName.html"
                if (-not (Test-Path $htmlPath)) { continue }   # nothing to link to

                try {
                    $uri = (New-Object System.Uri -ArgumentList $htmlPath).AbsoluteUri
                } catch {
                    $uri = $htmlPath
                }

                # Inspect the current state of this cell
                $existing = $null
                try {
                    if ($cell.Hyperlinks.Count -gt 0) { $existing = $cell.Hyperlinks.Item(1) }
                } catch { }

                $needsFix = $false
                if ($null -eq $existing) {
                    $needsFix = $true
                } else {
                    $target = "$($existing.Address)"
                    $targetIsHtml = ($target -match '\.html($|\?)')
                    $displayClean = ($val -eq $figName)
                    if (-not $targetIsHtml -or -not $displayClean) { $needsFix = $true }
                }

                if (-not $needsFix) { continue }

                # Delete any existing hyperlink(s) on the cell, then add a
                # clean one.  Excel won't let us mutate the address in place.
                try {
                    if ($cell.Hyperlinks.Count -gt 0) { $cell.Hyperlinks.Delete() }
                } catch { }

                $ws.Hyperlinks.Add($cell, $uri, "", "", $figName) | Out-Null
                $cell.Value2 = $figName        # belt & suspenders
                $repairs++
            }
        }

        if ($repairs -gt 0) { $wb.Save() }
    } catch {
        Write-Log "Repair-PartsBookFigureHyperlinks error: $($_.Exception.Message)"
    } finally {
        if ($wb) {
            try { $wb.Close($false) } catch { }    # we already Save()'d above if needed
        }
        if ($excel) {
            try { $excel.Quit() } catch { }
            try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }
        }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }

    return $repairs
}

function Rename-PartsBookWorksheets {
    param([string]$ExcelFilePath, [hashtable]$SectionNameMap)

    $excel = $null; $wb = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open($ExcelFilePath)

        foreach ($sheet in @($wb.Sheets)) {
            $cur = $sheet.Name
            if ($cur -eq 'Sheet1') { $sheet.Delete(); continue }

            $target = $null
            if ($SectionNameMap.ContainsKey($cur)) { $target = $SectionNameMap[$cur] }
            elseif ($cur -match '^Section (\d+)') {
                $prefix = "Section $($matches[1])"
                foreach ($k in $SectionNameMap.Keys) {
                    if ($k -match "^$prefix") { $target = $SectionNameMap[$k]; break }
                }
            }

            if ($target) {
                $safe = $target.Substring(0, [Math]::Min(31, $target.Length)) -replace '[:\\/?*\[\]]', ''
                if (-not [string]::IsNullOrWhiteSpace($safe)) { $sheet.Name = $safe }
            }
        }

        $wb.Save()
    } finally {
        if ($wb) { try { $wb.Close($false) } catch { } }
        if ($excel) {
            try { $excel.Quit() } catch { }
            try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }
        }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

function Get-ConfigBooks {
    $books = @{}
    if (-not $script:config -or -not ($script:config.PSObject.Properties.Name -contains 'Books')) { return $books }
    $b = $script:config.Books
    if ($null -eq $b) { return $books }
    foreach ($prop in @($b.PSObject.Properties)) { $books[$prop.Name] = $prop.Value }
    return $books
}

function Save-ConfigBooks {
    param([hashtable]$NewBooks)

    if (-not ($script:config.PSObject.Properties.Name -contains 'Books') -or $null -eq $script:config.Books) {
        $script:config | Add-Member -NotePropertyName 'Books' -NotePropertyValue @{} -Force
    }
    foreach ($k in $NewBooks.Keys) {
        if ($script:config.Books.PSObject.Properties[$k]) {
            $script:config.Books.$k = $NewBooks[$k]
        } else {
            $script:config.Books | Add-Member -NotePropertyName $k -NotePropertyValue $NewBooks[$k] -Force
        }
    }
    Save-PmConfig
}

function Show-PartsBookCreatorDialog {

    $parsedCsvPath = Join-Path $script:config.DropdownCsvsDirectory "Parsed-Parts-Volumes.csv"
    if (-not (Test-Path $parsedCsvPath) -or (Get-Item $parsedCsvPath).Length -eq 0) {
        $choice = [System.Windows.Forms.MessageBox]::Show(
            "Parsed-Parts-Volumes.csv is missing or empty.`r`n`r`nGenerate it now?",
            "Parts Book Creator",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($choice -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        if (-not (Show-PartsVolumesWizard)) { return }
    }

    $csvData = Import-Csv $parsedCsvPath
    if ($csvData.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Parsed-Parts-Volumes.csv contains no rows.", "Parts Book Creator", "OK", "Warning")
        return
    }

    $existingBooks = Get-ConfigBooks

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Create Parts Books"
    $form.Size = New-Object System.Drawing.Size(800, 600)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblHead = New-Object System.Windows.Forms.Label
    $lblHead.Text = "Check the books you want to build, then click Process Selected."
    $lblHead.Dock = 'Top'
    $lblHead.Height = 26
    $lblHead.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 0)
    $lblHead.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblHead)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $closeBtn = New-Object System.Windows.Forms.Button
    $closeBtn.Text = "Close"
    $closeBtn.Size = New-Object System.Drawing.Size(100, 32)
    $closeBtn.Location = New-Object System.Drawing.Point(680, 10)
    $closeBtn.Anchor = 'Top,Right'
    $closeBtn.FlatStyle = 'Flat'
    $closeBtn.FlatAppearance.BorderSize = 0
    $closeBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $closeBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $closeBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $closeBtn.Cursor = 'Hand'
    $closeBtn.Add_Click({ $form.Close() })
    $btnBar.Controls.Add($closeBtn)

    $processBtn = New-Object System.Windows.Forms.Button
    $processBtn.Text = "Process Selected"
    $processBtn.Size = New-Object System.Drawing.Size(160, 32)
    $processBtn.Location = New-Object System.Drawing.Point(510, 10)
    $processBtn.Anchor = 'Top,Right'
    $processBtn.FlatStyle = 'Flat'
    $processBtn.FlatAppearance.BorderSize = 0
    $processBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $processBtn.ForeColor = [System.Drawing.Color]::White
    $processBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $processBtn.Cursor = 'Hand'
    $btnBar.Controls.Add($processBtn)

    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock = 'Fill'
    $lv.CheckBoxes = $true
    $lv.Columns.Add("Full Name", 420)  | Out-Null
    $lv.Columns.Add("MS Book No", 100) | Out-Null
    $lv.Columns.Add("Volume", 80)      | Out-Null
    $lv.Columns.Add("Status", 130)     | Out-Null
    Set-ListViewStyle -ListView $lv
    $form.Controls.Add($lv)
    $lv.BringToFront()

    foreach ($row in $csvData) {
        $key = Get-BookKey $row.'Full Name'
        $it = New-Object System.Windows.Forms.ListViewItem("$($row.'Full Name')")
        $it.SubItems.Add("$($row.'MS Book No')") | Out-Null
        $it.SubItems.Add("$($row.Volume)")       | Out-Null
        if ($existingBooks.ContainsKey($key)) {
            $it.SubItems.Add("already installed") | Out-Null
            $it.ForeColor = [System.Drawing.Color]::FromArgb(140,150,165)
        } else {
            $it.SubItems.Add("") | Out-Null
        }
        $it.Tag = $row
        $lv.Items.Add($it) | Out-Null
    }

    $processBtn.Add_Click({
        $selected = @($lv.CheckedItems | Where-Object {
            (Get-BookKey $_.Tag.'Full Name') -notin $existingBooks.Keys
        })
        if ($selected.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show(
                "Select at least one book that isn't already installed.",
                "Parts Book Creator", "OK", "Warning")
            return
        }

        $form.Hide()

        $progress = New-PartsBookProgressForm -Title "Creating Parts Books"
        $progress.Form.Show()
        $progress.Form.Refresh()

        $newBooks = @{}
        $partsRoomCsv = Get-ChildItem -Path $script:config.PartsRoomDirectory -Filter "*.csv" -File -ErrorAction SilentlyContinue |
                        Select-Object -First 1 -ExpandProperty FullName

        $failures = @()
        $lastExcelPath = $null
        try {
            $idx = 0
            foreach ($item in $selected) {
                $idx++
                $row = $item.Tag
                $bookName = "$($row.'Full Name')"
                $safeName = Sanitize-BookFolderName $bookName
                $bookDir = Join-Path $script:config.PartsBooksDirectory $safeName
                if (-not (Test-Path $bookDir)) { New-Item -ItemType Directory -Path $bookDir -Force | Out-Null }

                Update-PartsBookProgress -Handle $progress `
                    -Message "Book $idx of $($selected.Count): $bookName" `
                    -Percent ([double]($idx-1) / $selected.Count * 100) `
                    -Book $bookName

                # ---- 1. handbook tree (auto-fetch, manual paste fallback) ----
                try {
                    $html = $null
                    try {
                        $html = Get-PartsBookTreeFromWeb -MsBookNo "$($row.'MS Book No')" -Volume "$($row.Volume)"
                        Write-Log "Parts Book Creator: auto-fetched tree for $bookName"
                    } catch {
                        Write-Log "Parts Book Creator: tree auto-fetch failed for $bookName — $($_.Exception.Message); falling back to manual paste"
                        $url = "https://www1.mtsc.usps.gov/apps/phbk/index.php?msbookno=$($row.'MS Book No')&volno=$($row.Volume)"
                        Start-Process $url
                        $html = Get-PartsBookTreeHtml -BookName $bookName
                    }
                    if ([string]::IsNullOrWhiteSpace($html)) {
                        Write-Log "Parts Book Creator: skipped $bookName (no HTML pasted)"
                        continue
                    }
                    try {
                        $tree = ConvertFrom-PartsBookTree -HtmlContent $html -Row $row -DirectoryPath $bookDir
                    } catch {
                        Write-Log "Parts Book Creator: DOM parse failed for $bookName, trying fallback: $($_.Exception.Message)"
                        $tree = ConvertFrom-PartsBookTreeFallback -HtmlContent $html -Row $row -DirectoryPath $bookDir
                    }
                } catch {
                    $failures += "$bookName — tree: $($_.Exception.Message)"
                    Write-Log "Parts Book Creator: $bookName tree failed — $($_.Exception.Message)"
                    continue
                }

                # Register the book as soon as the tree is known, so it shows
                # up on the Parts Books tab even if a later step fails (the
                # view renders straight from the CSVs).
                # SectionMap is persisted INTO Config.json here (download
                # time) so readers never need the SectionNames.txt file.
                $newBooks[(Get-BookKey $bookName)] = @{
                    VolumesToUrlCsvPath = $tree.VolumesToUrlPath
                    SectionNamesCsvPath = ''
                    SectionMap          = $tree.SectionMap
                }

                # ---- 2. figures (per-figure failures are logged inside) ----
                try {
                    $figData = @(Import-Csv -Path $tree.VolumesToUrlPath)
                    Export-PartsBookFigures -VolumesToUrlData $figData -DirectoryPath $bookDir -BookName $bookName -ProgressHandle $progress | Out-Null
                } catch {
                    $failures += "$bookName — figures: $($_.Exception.Message)"
                    Write-Log "Parts Book Creator: $bookName figure export failed — $($_.Exception.Message)"
                }

                # ---- 3. merge sections ----
                $combined = $null
                try {
                    $combined = Merge-PartsBookSections -SourceDir $bookDir -SiteCsvPath $partsRoomCsv -PartsBookName $safeName -ProgressHandle $progress
                # pre-cross-referenced database (sections + figure index)
                try { Write-PmBookDatabase -BookDir $bookDir -BookName $bookName | Out-Null } catch { Write-Log "Parts Book Creator: $bookName database write skipped — $($_.Exception.Message)" }
                } catch {
                    $failures += "$bookName — merge: $($_.Exception.Message)"
                    Write-Log "Parts Book Creator: $bookName merge failed — $($_.Exception.Message)"
                }

                # ---- 4. workbook + sheet names (OPTIONAL: the in-app view
                #         reads the CSVs, so an Excel/COM failure no longer
                #         aborts the book) ----
                if ($combined) {
                    try {
                        $excelPath = New-PartsBookExcel -SourceDir $bookDir -CombinedCsvDir $combined -BookName $bookName -ProgressHandle $progress
                        $lastExcelPath = $excelPath
                        try {
                            $sectionMap = @{}
                            if ($tree.SectionMap) {
                                foreach ($smKey in @($tree.SectionMap.Keys)) {
                                    $sectionMap["$smKey"] = "$smKey $($tree.SectionMap[$smKey])"
                                }
                            }
                            Rename-PartsBookWorksheets -ExcelFilePath $excelPath -SectionNameMap $sectionMap
                        } catch {
                            Write-Log "Parts Book Creator: $bookName worksheet rename skipped — $($_.Exception.Message)"
                        }
                    } catch {
                        Write-Log "Parts Book Creator: $bookName workbook skipped (CSV view still available) — $($_.Exception.Message)"
                        $failures += "$bookName — workbook skipped: $($_.Exception.Message)"
                    }
                }
            }

            Save-ConfigBooks -NewBooks $newBooks
            Write-Log "Parts Book Creator: registered $($newBooks.Count) book(s) in config."

            if ($partsRoomCsv) {
                $siteName = [System.IO.Path]::GetFileNameWithoutExtension($partsRoomCsv)
                Create-ExcelFromCsv -siteName $siteName `
                    -csvDirectory $script:config.PartsRoomDirectory `
                    -excelDirectory $script:config.PartsRoomDirectory `
                    -NoAutoOpen
            }

            $progress.Form.Close()
            $summary = "Created $($newBooks.Count) book(s) and added them to the Parts Books tab."
            if ($failures.Count -gt 0) {
                $summary += "`r`n`r`nIssues ($($failures.Count)):`r`n" + (($failures | Select-Object -First 8) -join "`r`n")
                if ($failures.Count -gt 8) { $summary += "`r`n... ($($failures.Count - 8) more in UI.log)" }
            }
            [System.Windows.Forms.MessageBox]::Show($summary, "Parts Book Creator", "OK", "Information")
        } catch {
            $progress.Form.Close()
            Write-Log "Parts Book Creator: fatal: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show(
                "Failed:`r`n$($_.Exception.Message)", "Parts Book Creator", "OK", "Error")
        } finally {
            $form.Close()
        }
    })

    $form.CancelButton = $closeBtn
    $form.ShowDialog() | Out-Null
}

# Helper function to parse HTML content into CSV data
function Update-SinglePartsRoomFromUrl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SiteID,
        [Parameter(Mandatory)][string]$SiteName,
        [Parameter(Mandatory)][string]$TargetCsvPath
    )

    Write-Log "=== Update-SinglePartsRoomFromUrl: $SiteName (ID $SiteID) ==="

    $targetDir = Split-Path -Path $TargetCsvPath -Parent
    if (-not (Test-Path $targetDir)) {
        New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
    }
    $htmlFilePath = Join-Path $targetDir "$SiteName.html"
    $url = "http://emarssu3.eng.usps.gov/pemarsnp/nm_national_stock.stockroom_by_site?p_site_id=$SiteID&p_search_type=DESC&p_search_string=&p_boh_radio=-1"

    # 1. Download fresh HTML
    try {
        Write-Log "Downloading $SiteName from $url"
        $htmlContent = Invoke-WebRequest -Uri $url -UseBasicParsing
        Set-Content -Path $htmlFilePath -Value $htmlContent.Content -Encoding UTF8
        Write-Log "Saved HTML to $htmlFilePath"
    } catch {
        Write-Log "Download failed for $SiteName : $($_.Exception.Message)"
        return $null
    }

    # 2. Parse (reuses the existing Parse-HTMLToCSV function)
    $parsedData = @(Parse-HTMLToCSV -htmlFilePath $htmlFilePath -siteName $SiteName)
    if ($parsedData.Count -eq 0) {
        Write-Log "No data parsed for $SiteName"
        return $null
    }

    # 3. Merge with existing CSV (preserving any book-reference columns)
    $result = [PSCustomObject]@{
        SiteName    = $SiteName
        TotalParsed = $parsedData.Count
        Updated     = 0
        New         = 0
        Removed     = 0
    }

    $baseColumns = @('Part (NSN)','Description','QTY','13 Period Usage','Location','OEM 1','OEM 2','OEM 3')

    if (Test-Path $TargetCsvPath) {
        $existingData = @(Import-Csv -Path $TargetCsvPath)

        $extraColumns = @()
        if ($existingData.Count -gt 0) {
            $extraColumns = @($existingData[0].PSObject.Properties.Name |
                              Where-Object { $baseColumns -notcontains $_ })
        }

        foreach ($row in $parsedData) {
            foreach ($col in $extraColumns) {
                if ($row.PSObject.Properties.Name -notcontains $col) {
                    $row | Add-Member -NotePropertyName $col -NotePropertyValue '' -Force
                }
            }
        }

        $existingDict = @{}
        foreach ($item in $existingData) {
            $nsn = $item.'Part (NSN)'
            if (-not [string]::IsNullOrEmpty($nsn)) { $existingDict[$nsn] = $item }
        }

        $incoming = @{}
        foreach ($item in $parsedData) {
            if (-not [string]::IsNullOrEmpty($item.'Part (NSN)')) { $incoming[$item.'Part (NSN)'] = $true }
        }

        $merged = New-Object System.Collections.ArrayList
        foreach ($existing in $existingData) { [void]$merged.Add($existing) }

        foreach ($newItem in $parsedData) {
            $nsn = $newItem.'Part (NSN)'
            if ([string]::IsNullOrEmpty($nsn)) { continue }

            if ($existingDict.ContainsKey($nsn)) {
                $existing = $existingDict[$nsn]
                $changed = $false

                if ("$($existing.QTY)" -ne "$($newItem.QTY)") {
                    $existing.QTY = $newItem.QTY; $changed = $true
                }
                if ("$($existing.Location)" -ne "$($newItem.Location)") {
                    $existing.Location = $newItem.Location; $changed = $true
                }
                if ("$($existing.'13 Period Usage')" -ne "$($newItem.'13 Period Usage')") {
                    $existing.'13 Period Usage' = $newItem.'13 Period Usage'
                }
                if ($changed) { $result.Updated++ }

                foreach ($oem in 'OEM 1','OEM 2','OEM 3') {
                    if ([string]::IsNullOrEmpty($existing.$oem) -and
                        -not [string]::IsNullOrEmpty($newItem.$oem)) {
                        $existing.$oem = $newItem.$oem
                    }
                }
            } else {
                [void]$merged.Add($newItem)
                $existingDict[$nsn] = $newItem
                $result.New++
            }
        }

        foreach ($existing in $existingData) {
            $nsn = $existing.'Part (NSN)'
            if (-not [string]::IsNullOrEmpty($nsn) -and -not $incoming.ContainsKey($nsn)) {
                if ("$($existing.QTY)" -ne '0') {
                    $existing.QTY = '0'
                    $existing.Location = 'Not in current inventory'
                    $result.Removed++
                }
            }
        }

        $merged | Export-Csv -Path $TargetCsvPath -NoTypeInformation
    } else {
        $parsedData | Export-Csv -Path $TargetCsvPath -NoTypeInformation
        $result.New = $parsedData.Count
    }

    Write-Log "Updated $SiteName : $($result.Updated) updated, $($result.New) new, $($result.Removed) removed"
    return $result
}

function Format-PmCellText {
    # Cleans a value scraped from an eMARS/eDAC HTML table cell:
    #  - strips any leftover markup tags,
    #  - cuts at a stray '<' (a malformed TOTALS row used to leak
    #    "<TR class=""TOTALS""" into the Location column of the Parts Room CSV),
    #  - collapses whitespace / newlines so one record stays on one CSV line.
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    $t = [string]$Text
    $t = [regex]::Replace($t, '(?is)<[^>]*>', ' ')
    $cut = $t.IndexOf('<')
    if ($cut -ge 0) { $t = $t.Substring(0, $cut) }
    $t = $t -replace '\s+', ' '
    return $t.Trim()
}

function Parse-HTMLToCSV {
    param(
        [string]$htmlFilePath,
        [string]$siteName
    )

    Write-Log "Processing the downloaded HTML file for $siteName..."

    $logPath = Join-Path $config.PartsRoomDirectory "error_log.txt"

    try {
        Write-Log "Reading HTML content from file $htmlFilePath"
        $htmlContent = Get-Content -Path $htmlFilePath -Raw -ErrorAction Stop

        if ([string]::IsNullOrWhiteSpace($htmlContent)) {
            throw "HTML content is empty or null"
        }

        Write-Log "HTML content read successfully. Parsing content..."
        # ArrayList avoids the O(n^2) cost of `$array += ...` over ~20k rows;
        # per-row Write-Log calls were removed (the old code wrote 3+ log
        # lines per row, which dominated parse time and grew UI.log to
        # hundreds of KB per update).
        $parsedData = New-Object System.Collections.ArrayList
        $rows = @($htmlContent -split '<TR CLASS="MAIN"')

        Write-Log "Number of rows found: $($rows.Count)"

        if ($rows.Count -le 1) {
            throw "No data rows found in HTML content"
        }

        $insufficientCells = 0

        for ($i = 1; $i -lt $rows.Count; $i++) {
            $row = $rows[$i]

            if ($null -eq $row) { continue }

            $cells = @($row -split '<TD')

            if ($cells.Count -ge 7) {
                try {
                    $partNSN = if ($cells[1]) { ($cells[1] -replace '>|</TD>').Trim() } else { "" }
                    $description = if ($cells[2]) { ($cells[2] -replace '>|</TD>').Trim() } else { "" }
                    $qty = if ($cells[3]) { ($cells[3] -replace '>|</TD>|style="text-align:right;"').Trim() } else { "0" }
                    $usage = if ($cells[4]) { ($cells[4] -replace '>|</TD>|style="text-align:right;"').Trim() } else { "0" }

                    $oemData = if ($cells[5]) { $cells[5] -replace '<DIV>|</DIV>|<SPAN.*?>|</SPAN>' } else { "" }
                    $oems = @($oemData -split 'OEM:' | Select-Object -Skip 1)
                    $oem1 = if ($oems.Count -gt 0 -and $oems[0]) { ($oems[0] -split ' ', 2)[1].Trim() -replace '</TD>' } else { "" }
                    $oem2 = if ($oems.Count -gt 1 -and $oems[1]) { ($oems[1] -split ' ', 2)[1].Trim() -replace '</TD>' } else { "" }
                    $oem3 = if ($oems.Count -gt 2 -and $oems[2]) { ($oems[2] -split ' ', 2)[1].Trim() -replace '</TD>' } else { "" }

                    $location = if ($cells[6]) { ($cells[6] -replace '>|</TD>|</TR>').Trim() } else { "" }

                    # Scraper cleanup: never let markup or line breaks reach the CSV.
                    $partNSN     = Format-PmCellText $partNSN
                    $description = Format-PmCellText $description
                    $location    = Format-PmCellText $location
                    $oem1        = Format-PmCellText $oem1
                    $oem2        = Format-PmCellText $oem2
                    $oem3        = Format-PmCellText $oem3
                    $qty         = Format-PmCellText $qty
                    $usage       = Format-PmCellText $usage

                    [void]$parsedData.Add([PSCustomObject]@{
                        "Part (NSN)" = $partNSN
                        "Description" = $description
                        "QTY" = [int]($qty -replace '[^\d]')
                        "13 Period Usage" = [int]($usage -replace '[^\d]')
                        "Location" = $location
                        "OEM 1" = $oem1
                        "OEM 2" = $oem2
                        "OEM 3" = $oem3
                    })

                }
                catch {
                    Write-Log "Error processing row ${i}: $($_.Exception.Message)"
                }
            }
            else {
                $insufficientCells++
            }
        }
        if ($insufficientCells -gt 0) {
            Write-Log "Skipped $insufficientCells row(s) with too few cells"
        }

        Write-Log "Number of parsed data entries: $($parsedData.Count)"

        if ($parsedData.Count -eq 0) {
            throw "No data parsed from HTML content"
        }

        return $parsedData
    }
    catch {
        Write-Log "Error: $($_.Exception.Message)"
        Write-Log "Stack Trace: $($_.ScriptStackTrace)"
        [System.Windows.Forms.MessageBox]::Show("An error occurred while parsing the HTML for $siteName. Please check the log for details.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return @()
    }
}

function Update-AllFiles {
    Write-Log "=== Starting Update-AllFiles ==="

    $progressForm = New-Object System.Windows.Forms.Form
    $progressForm.Text = "Update Files"
    $progressForm.Size = New-Object System.Drawing.Size(520, 220)
    $progressForm.StartPosition = 'CenterScreen'
    $progressForm.FormBorderStyle = 'FixedDialog'
    $progressForm.MaximizeBox = $false
    $progressForm.MinimizeBox = $false

    $progressLabel = New-Object System.Windows.Forms.Label
    $progressLabel.Location = New-Object System.Drawing.Point(10, 10)
    $progressLabel.Size = New-Object System.Drawing.Size(490, 40)
    $progressLabel.Text = "Starting..."
    $progressForm.Controls.Add($progressLabel)

	$progressBar = New-Object ModernProgressBar
	$progressBar.Location = New-Object System.Drawing.Point(10, 55)
	$progressBar.Size = New-Object System.Drawing.Size(490, 26)
	$progressForm.Controls.Add($progressBar)

    $detailLabel = New-Object System.Windows.Forms.Label
    $detailLabel.Location = New-Object System.Drawing.Point(10, 85)
    $detailLabel.Size = New-Object System.Drawing.Size(490, 90)
    $detailLabel.Text = ""
    $progressForm.Controls.Add($detailLabel)

    $progressForm.Show()
    $progressForm.Refresh()
    [System.Windows.Forms.Application]::DoEvents()

    $summary = New-Object System.Collections.ArrayList

    try {
        # ===== Phase 1: Same Day Parts Rooms =====
        $sameDayDir = Join-Path $config.PartsRoomDirectory "Same Day Parts Room"
        if (-not (Test-Path $sameDayDir)) {
            New-Item -ItemType Directory -Path $sameDayDir -Force | Out-Null
        }

        $sameDaySites = @()
        if ($config.SameDayPartsRooms) { $sameDaySites = @($config.SameDayPartsRooms) }

        $progressBar.Maximum = $sameDaySites.Count + 2
        $progressBar.Value = 0

        $i = 0
        foreach ($site in $sameDaySites) {
            $i++
            $progressBar.Value = $i
            $progressLabel.Text = "Same Day Parts Room $i of $($sameDaySites.Count): $($site.FullName)"
            $progressForm.Refresh()
            [System.Windows.Forms.Application]::DoEvents()

            $csvPath = Join-Path $sameDayDir "$($site.FullName).csv"
            $r = Update-SinglePartsRoomFromUrl -SiteID $site.SiteID -SiteName $site.FullName -TargetCsvPath $csvPath
            if ($r) {
                [void]$summary.Add("Same Day - $($site.FullName): $($r.Updated) updated, $($r.New) new, $($r.Removed) removed")
            } else {
                [void]$summary.Add("Same Day - $($site.FullName): FAILED (see log)")
            }
        }

        # ===== Phase 2: Local Parts Room =====
        $progressBar.Value = $sameDaySites.Count + 1
        $progressLabel.Text = "Local Parts Room..."
        $progressForm.Refresh()
        [System.Windows.Forms.Application]::DoEvents()

        $localCsvFiles = @(Get-ChildItem -Path $config.PartsRoomDirectory -Filter "*.csv" -File -ErrorAction SilentlyContinue)
        $localCsvPath = $null
        $localSiteName = $null
        $localSiteID = $null

        if ($localCsvFiles.Count -eq 1) {
            $localCsvPath = $localCsvFiles[0].FullName
            $localSiteName = [System.IO.Path]::GetFileNameWithoutExtension($localCsvFiles[0].Name)

            $sitesPath = Join-Path $config.DropdownCsvsDirectory "Sites.csv"
            if (Test-Path $sitesPath) {
                $sites = @(Import-Csv -Path $sitesPath)
                if ($sites.Count -gt 0) {
                    $SiteIDColumn = if ($sites[0].PSObject.Properties.Name -contains 'Site ID') { 'Site ID' } else { $sites[0].PSObject.Properties.Name[0] }
                    $fullNameColumn = if ($sites[0].PSObject.Properties.Name -contains 'Full Name') { 'Full Name' } else { $sites[0].PSObject.Properties.Name[1] }
                    $match = $sites | Where-Object { $_.$fullNameColumn -eq $localSiteName } | Select-Object -First 1
                    if ($match) { $localSiteID = $match.$SiteIDColumn }
                }
            }

            if ($localSiteID) {
                $r = Update-SinglePartsRoomFromUrl -SiteID $localSiteID -SiteName $localSiteName -TargetCsvPath $localCsvPath
                if ($r) {
                    [void]$summary.Add("Local Parts Room - ${localSiteName}: $($r.Updated) updated, $($r.New) new, $($r.Removed) removed")
                } else {
                    [void]$summary.Add("Local Parts Room - ${localSiteName}: FAILED (see log)")
                }
            } else {
                [void]$summary.Add("Local Parts Room - ${localSiteName}: Site ID not found in Sites.csv, skipped")
            }
        } else {
            [void]$summary.Add("Local Parts Room: expected 1 CSV, found $($localCsvFiles.Count) - skipped")
        }

        # ===== Phase 3: Parts Books =====
        $progressBar.Value = $sameDaySites.Count + 2
        $progressLabel.Text = "Updating Parts Books..."
        $progressForm.Refresh()
        [System.Windows.Forms.Application]::DoEvents()

        if ($localCsvPath -and (Test-Path $localCsvPath)) {
            $progressForm.Hide()
            try {
                Update-PartsBooks -sourceCSVPath $localCsvPath | Out-Null
                [void]$summary.Add("Parts Books: updated from $localSiteName data")
            } catch {
                Write-Log "Update-PartsBooks failed: $($_.Exception.Message)"
                [void]$summary.Add("Parts Books: FAILED - $($_.Exception.Message)")
            } finally {
                $progressForm.Show()
            }
        } else {
            [void]$summary.Add("Parts Books: skipped (no local parts room CSV)")
        }

        $progressLabel.Text = "Complete."
        $detailLabel.Text = ($summary -join "`r`n")
        $progressForm.Refresh()
        Start-Sleep -Seconds 2

        $fullSummary = "Update Files complete:`r`n`r`n" + ($summary -join "`r`n")
        [System.Windows.Forms.MessageBox]::Show(
            $fullSummary,
            "Update Files Complete",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information)
    }
    catch {
        Write-Log "Update-AllFiles error: $($_.Exception.Message)"
        Write-Log "Stack: $($_.ScriptStackTrace)"
        [System.Windows.Forms.MessageBox]::Show(
            "Error: $($_.Exception.Message)",
            "Update Files Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error)
    }
    finally {
        $progressForm.Close()
    }

    Write-Log "=== Update-AllFiles complete ==="
}

################################################################################
#                          Parts Management                                    #
################################################################################

# Simple helper function to get quantity
function Get-PartQuantity {
    param(
        [string]$PartNumber,
        [int]$MaxQty
    )
    
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Enter Quantity for $PartNumber"
    $form.Size = New-Object System.Drawing.Size(300, 150)
    $form.StartPosition = "CenterParent"
    
    $label = New-Object System.Windows.Forms.Label
    $label.Text = "Quantity (Max: $MaxQty):"
    $label.Location = New-Object System.Drawing.Point(10, 20)
    $label.Size = New-Object System.Drawing.Size(150, 20)
    $form.Controls.Add($label)
    
    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Text = "1"
    $textBox.Location = New-Object System.Drawing.Point(160, 20)
    $textBox.Size = New-Object System.Drawing.Size(100, 20)
    $form.Controls.Add($textBox)
    
    $okButton = New-Object System.Windows.Forms.Button
    $okButton.Text = "OK"
    $okButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $okButton.Location = New-Object System.Drawing.Point(60, 70)
    $okButton.Size = New-Object System.Drawing.Size(75, 23)
    $form.Controls.Add($okButton)
    
    $cancelButton = New-Object System.Windows.Forms.Button
    $cancelButton.Text = "Cancel"
    $cancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $cancelButton.Location = New-Object System.Drawing.Point(150, 70)
    $cancelButton.Size = New-Object System.Drawing.Size(75, 23)
    $form.Controls.Add($cancelButton)
    
    $form.AcceptButton = $okButton
    $form.CancelButton = $cancelButton
    
    $result = $form.ShowDialog()
    
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        $qty = 0
        if ([int]::TryParse($textBox.Text, [ref]$qty)) {
            if ($qty -gt 0 -and $qty -le $MaxQty) {
                return $qty
            } else {
                [System.Windows.Forms.MessageBox]::Show("Please enter a valid quantity between 1 and $MaxQty", "Invalid Quantity", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                return 0
            }
        } else {
            [System.Windows.Forms.MessageBox]::Show("Please enter a valid number", "Invalid Input", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return 0
        }
    }
    
    return 0
}

################################################################################
#                     External Systems Integration                             #
################################################################################

# Function to make an MTSC ticket
function Make-MTSCTicket {
    Write-Log "Navigating to MTSC login page..."
    [System.Windows.Forms.MessageBox]::Show("Navigating to MTSC login page.", "Information", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
    
    # Open the MTSC ticket webpage in the default browser
    Start-Process "https://tickets.mtsc.usps.gov/login.php"
}

# Function to search the knowledge base
function Search-KnowledgeBase {
    Write-Log "Searching knowledge base..."
    $searchForm = New-Object System.Windows.Forms.Form
    $searchForm.Text = "Search Knowledge Base"
    $searchForm.Size = New-Object System.Drawing.Size(300, 150)
    $searchForm.StartPosition = 'CenterScreen'

    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Location = New-Object System.Drawing.Point(10, 20)
    $textBox.Size = New-Object System.Drawing.Size(260, 20)
    $searchForm.Controls.Add($textBox)

    $searchButton = New-Object System.Windows.Forms.Button
    $searchButton.Location = New-Object System.Drawing.Point(100, 60)
    $searchButton.Size = New-Object System.Drawing.Size(75, 23)
    $searchButton.Text = "Search"
    $searchButton.Add_Click({
        $searchTerms = $textBox.Text
        if (-not [string]::IsNullOrWhiteSpace($searchTerms)) {
            $baseUrl = "https://mtscprod.servicenowservices.com/kb?id=kb_search&query="
            $formattedTerms = $searchTerms -replace ' ', '%20'
            $spaceCount = ($searchTerms -split ' ').Count - 1
            $fullUrl = "${baseUrl}${formattedTerms}&spa=${spaceCount}"
            Start-Process $fullUrl
            Write-Log "Searched Knowledge Base for: $searchTerms"
        }
        $searchForm.Close()
    })
    $searchForm.Controls.Add($searchButton)

    $searchForm.ShowDialog()
}

################################################################################
#                       UI Setup and Components                                #
################################################################################

function ConvertFrom-eDacWorksheet {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$HtmlPath,
        [Parameter(Mandatory)][string]$TargetDate
    )

    if (-not (Test-Path $HtmlPath)) { throw "eDAC HTML not found: $HtmlPath" }

    $htmlDoc = $null
    try {
        $content = Get-Content -Path $HtmlPath -Raw
        $htmlDoc = New-PmHtmlDoc -Content $content

        $rows = $htmlDoc.getElementsByTagName("tr")
        $edacList = @()

        $inTargetSection = $false
        $lastWasDataRow  = $false

        for ($i = 0; $i -lt $rows.length; $i++) {
            $row  = $rows.item($i)
            $text = ($row.innerText -replace '\s+', ' ').Trim()
            if ([string]::IsNullOrWhiteSpace($text)) { $lastWasDataRow = $false; continue }

            if ($text -match 'Scheduled\s*Date\s*:') {
                # Compare as DATES, not plain strings — the page may render the
                # date in a different format than the caller's TargetDate.
                $inTargetSection = $text.Contains($TargetDate)
                if (-not $inTargetSection) {
                    $cand = $null
                    $dm = [regex]::Match($text, '(\d{1,2}-[A-Za-z]{3}-\d{2,4})|(\d{1,2}/\d{1,2}/\d{2,4})|(\d{4}-\d{2}-\d{2})')
                    if ($dm.Success) { $cand = $dm.Value.Trim() }
                    if ($cand) {
                        $formats = @('dd-MMM-yy','dd-MMM-yyyy','M/d/yyyy','M/d/yy','MM/dd/yyyy','yyyy-MM-dd')
                        $d1 = $null; $d2 = $null
                        foreach ($fmt in $formats) {
                            if (-not $d1) { try { $d1 = [DateTime]::ParseExact($cand, $fmt, [System.Globalization.CultureInfo]::InvariantCulture) } catch { } }
                        }
                        foreach ($fmt in $formats) {
                            if (-not $d2) { try { $d2 = [DateTime]::ParseExact($TargetDate, $fmt, [System.Globalization.CultureInfo]::InvariantCulture) } catch { } }
                        }
                        if ($d1 -and $d2) { $inTargetSection = ($d1.Date -eq $d2.Date) }
                    }
                }
                $lastWasDataRow  = $false
                continue
            }
            if (-not $inTargetSection) { continue }

            if ($text -match 'PM Description\s*:\s*(.+)') {
                if ($lastWasDataRow -and $edacList.Count -gt 0) {
                    $edacList[$edacList.Count - 1].PmDescription = $matches[1].Trim()
                }
                $lastWasDataRow = $false
                continue
            }

            $cells = $row.getElementsByTagName("td")
            if ($null -eq $cells -or $cells.length -lt 10) { $lastWasDataRow = $false; continue }

            $rowType = $cells.item(0).innerText.Trim()
            if ($rowType -notin @('W','A','B')) { $lastWasDataRow = $false; continue }

            $acronymCl = $cells.item(3).innerText.Trim()
            $acronym   = $acronymCl
            $classCode = ''
            if ($acronymCl -match '^([^-]+)-(.+)$') {
                $acronym   = $matches[1].Trim()
                $classCode = $matches[2].Trim()
            }

            $estText = $cells.item(10).innerText.Trim()
            $estHrs  = 0.0
            if ($estText -match '[\d.]+') { $estHrs = [double]$matches[0] }

            $desc    = $cells.item(9).innerText.Trim()
            $checkNo = ''
            if ($desc -match 'Checklist No\.:\s*(\d+)') { $checkNo = $matches[1] }

            $edacList += [PSCustomObject]@{
                RowType       = $rowType
                WorkOrderNo   = $cells.item(1).innerText.Trim()
                WorkCode      = $cells.item(2).innerText.Trim()
                Acronym       = $acronym
                ClassCode     = $classCode
                Equipment     = $cells.item(4).innerText.Trim()
                Route         = $cells.item(5).innerText.Trim()
                Frequency     = $cells.item(6).innerText.Trim()
                Priority      = $cells.item(7).innerText.Trim()
                DueDate       = $cells.item(8).innerText.Trim()
                Description   = $desc
                ChecklistNo   = $checkNo
                EstimatedHrs  = $estHrs
                PmDescription = ''
            }
            $lastWasDataRow = $true
        }

        return $edacList
    }
    finally {
        Remove-PmHtmlDoc -Doc $htmlDoc
    }
}

function Get-SafeCellText {
    param($Cells, [int]$Index)
    if ($null -eq $Cells)         { return '' }
    if ($Index -ge $Cells.length) { return '' }
    $cell = $Cells.item($Index)
    if ($null -eq $cell)          { return '' }
    $t = $cell.innerText
    if ($null -eq $t)             { return '' }
    return $t.Trim()
}

function Get-SafeCellHtml {
    param($Cells, [int]$Index)
    if ($null -eq $Cells)         { return '' }
    if ($Index -ge $Cells.length) { return '' }
    $cell = $Cells.item($Index)
    if ($null -eq $cell)          { return '' }
    $h = $cell.innerHTML
    if ($null -eq $h)             { return '' }
    return $h
}

function ConvertFrom-PmChecklist {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$HtmlPath)

    if (-not (Test-Path $HtmlPath)) { throw "PM Checklist HTML not found: $HtmlPath" }

    $htmlDoc = $null
    try {
        $content = Get-Content -Path $HtmlPath -Raw
        $htmlDoc = New-PmHtmlDoc -Content $content

        $allRows   = $htmlDoc.getElementsByTagName("tr")
        $allTables = $htmlDoc.getElementsByTagName("table")

        # ---------- Identification ----------
        $acronym       = ''
        $workCode      = ''
        $classCode     = ''
        $idNumber      = ''
        $type          = ''
        $equipmentNo   = ''
        $siteName      = ''
        $checklistDate = ''
        $checklistNo   = ''
        $skills        = ''
        $generatedOn   = ''

        for ($i = 0; $i -lt $allRows.length; $i++) {
            $tr   = $allRows.item($i)
            $text = ($tr.innerText -replace '\s+', ' ').Trim()

            if ($text -match 'Equipment Acronym') {
                $next  = $allRows.item($i + 1)
                $cells = $next.getElementsByTagName("th")
                if ($cells.length -eq 0) { $cells = $next.getElementsByTagName("td") }
                if ($cells.length -ge 5) {
                    $workCode  = $cells.item(0).innerText.Trim()
                    $acronym   = $cells.item(1).innerText.Trim()
                    $classCode = $cells.item(2).innerText.Trim()
                    $idNumber  = $cells.item(3).innerText.Trim()
                    $type      = $cells.item(4).innerText.Trim()
                }
            }

            if ($text -match 'Site Name') {
                $next  = $allRows.item($i + 1)
                $cells = $next.getElementsByTagName("th")
                if ($cells.length -eq 0) { $cells = $next.getElementsByTagName("td") }
                if ($cells.length -ge 3) {
                    $equipmentNo   = $cells.item(0).innerText.Trim()
                    $siteName      = $cells.item(1).innerText.Trim()
                    $checklistDate = $cells.item(2).innerText.Trim()
                }
            }

            if ($text -match 'Checklist No\.\s*:\s*(\d+)') { $checklistNo = $matches[1] }
            if ($text -match 'Skill\(s\)\s*:\s*([^,]+)')  { $skills = $matches[1].Trim() }
            if ($text -match 'Time\s*:\s*([^)]+?)\s*\)')  { $generatedOn = $matches[1].Trim() }
        }

        # ---------- Totals ----------
        $estOpen     = 0.0
        $estDueToday = 0.0
        for ($i = 0; $i -lt $allRows.length; $i++) {
            $t = $allRows.item($i).innerText
            if ($t -match 'for All Open Tasks:\s*([\d.]+)')  { $estOpen     = [double]$matches[1] }
            if ($t -match 'for Tasks Due Today:\s*([\d.]+)') { $estDueToday = [double]$matches[1] }
        }

        # ---------- Locate task tables ----------
        $pmTaskTables = @()
        for ($t = 0; $t -lt $allTables.length; $t++) {
            $table = $allTables.item($t)
            $trows = $table.getElementsByTagName("tr")
            if ($trows.length -lt 2) { continue }
            $headerText = ($trows.item(0).innerText -replace '\s+', ' ')
            if ($headerText -match 'Item No' -and $headerText -match 'Task Statement and Instruction') {
                $pmTaskTables += $table
            }
        }

        

        # ---------- Parse task rows ----------
        $pmTasks = @()
        $tableIdx = 0
        foreach ($table in $pmTaskTables) {
            if ($tableIdx -eq 0) { $powerState = 'Power Off' } else { $powerState = 'Power On' }
            $tableIdx++

            $trows = $table.getElementsByTagName("tr")

            for ($r = 1; $r -lt $trows.length; $r++) {
                $cells = $trows.item($r).getElementsByTagName("td")
                if ($null -eq $cells -or $cells.length -lt 7) { continue }

                $itemNo = Get-SafeCellText -Cells $cells -Index 0
                if ([string]::IsNullOrWhiteSpace($itemNo)) { continue }

                $componentText = Get-SafeCellText -Cells $cells -Index 1
                $estText       = Get-SafeCellText -Cells $cells -Index 2
                $skillText     = Get-SafeCellText -Cells $cells -Index 3
                $bypassText    = Get-SafeCellText -Cells $cells -Index 4
                $dueDateText   = Get-SafeCellText -Cells $cells -Index 5

                $estMin = 0
                if ($estText -match '[\d.]+') { $estMin = [int][double]$matches[0] }

                $rawHtml = Get-SafeCellHtml -Cells $cells -Index 6
                $cleanText = $rawHtml -replace '(?i)<br\s*/?>', "`n"
                $cleanText = $cleanText -replace '(?i)</(p|li|ol|ul|div|h\d)>', "`n"
                $cleanText = $cleanText -replace '(?s)<[^>]+>', ''
                $cleanText = [System.Net.WebUtility]::HtmlDecode($cleanText)
                $cleanText = $cleanText -replace '[ \t]+', ' '
                $cleanText = ($cleanText -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }) -join "`n"

                $taskObject = [PSCustomObject]@{
                    PowerState      = $powerState
                    ItemNo          = $itemNo
                    Component       = $componentText
                    EstTimeMin      = $estMin
                    MinSkillLevel   = $skillText
                    BypassCode      = $bypassText
                    DueDate         = $dueDateText
                    InstructionText = $cleanText
                    InstructionHtml = $rawHtml
                }

                $pmTasks += $taskObject
            }
        }

        return [PSCustomObject]@{
            Meta = [PSCustomObject]@{
                ChecklistNo      = $checklistNo
                Skills           = $skills
                GeneratedOn      = $generatedOn
                WorkCode         = $workCode
                Acronym          = $acronym
                ClassCode        = $classCode
                IdNumber         = $idNumber
                Type             = $type
                EquipmentNo      = $equipmentNo
                SiteName         = $siteName
                ChecklistDate    = $checklistDate
                EstOpenHours     = $estOpen
                EstDueTodayHours = $estDueToday
            }
            Tasks = $pmTasks
        }
    }
    finally {
        Remove-PmHtmlDoc -Doc $htmlDoc
    }
}

# ============================================================
# Work Tracking — data layer
# ============================================================

function Format-MachineId {
    # Canonicalizes "dbcs-49", "DBCS_0049", "DBCS 49" -> "DBCS 49".
    # Bare digits "49" -> "MNO 49".  Returns $null on unparseable input.
    param([string]$Raw)

    if ([string]::IsNullOrWhiteSpace($Raw)) { return $null }
    $t = $Raw.Trim()

    if ($t -match '^([A-Za-z]+)[\s\-_]*0*(\d+)$') {
        $acr = $matches[1].ToUpper()
        $mno = [int]$matches[2]
        return [PSCustomObject]@{
            Acronym   = $acr
            Mno       = $mno.ToString()
            Canonical = "$acr $mno"
            IsNamed   = $true
        }
    }

    if ($t -match '^0*(\d+)$') {
        $mno = [int]$matches[1]
        return [PSCustomObject]@{
            Acronym   = ''
            Mno       = $mno.ToString()
            Canonical = "MNO $mno"
            IsNamed   = $false
        }
    }

    return $null
}

function Register-MachineIfNew {
    # Appends <Acronym,Mno> to Machines.csv if that exact pair isn't already
    # present.  Same MNO with a *different* acronym is allowed — e.g.
    # ASD 47 and DBCS 47 can both exist.
    param(
        [string]$Acronym,
        [string]$Mno
    )

    if ([string]::IsNullOrWhiteSpace($Acronym) -or [string]::IsNullOrWhiteSpace($Mno)) { return }

    $mnoInt = 0
    if (-not [int]::TryParse($Mno, [ref]$mnoInt)) { return }

    $path = Join-Path $script:config.DropdownCsvsDirectory "Machines.csv"
    $existing = @()
    if (Test-Path $path) {
        try { $existing = @(Import-Csv -Path $path) } catch { $existing = @() }
    } else {
        "Machine Acronym,Machine Number" | Out-File -FilePath $path -Encoding utf8
    }

    $acrUpper = $Acronym.Trim().ToUpper()

    foreach ($row in $existing) {
        $rowMno = 0
        if (-not [int]::TryParse($row.'Machine Number', [ref]$rowMno)) { continue }
        if ($rowMno -ne $mnoInt) { continue }

        $rowAcr = "$($row.'Machine Acronym')".Trim().ToUpper()
        if ($rowAcr -eq $acrUpper) {
            return   # exact (Acronym, MNO) pair already registered
        }
        # else: same MNO, different acronym — fall through and add
    }

    "$acrUpper,$mnoInt" | Out-File -FilePath $path -Append -Encoding utf8
    Write-Log "Registered new machine: $acrUpper $mnoInt"
}

function Get-JobsFilePath {
    $rel = $script:config.WorkTracking.JobsFile
    if ([string]::IsNullOrWhiteSpace($rel)) { throw "WorkTracking.JobsFile is not set in config." }
    if ([System.IO.Path]::IsPathRooted($rel)) { return $rel }
    return Join-Path $script:config.RootDirectory $rel
}

function Get-Jobs {
    $path = Get-JobsFilePath
    if (-not (Test-Path $path)) { return ,@() }
    try {
        $raw = Get-Content -Path $path -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return ,@() }

        $data = $raw | ConvertFrom-Json
        if ($null -eq $data) { return ,@() }

        # Flatten any nested arrays from earlier bad saves.
        $flat = New-Object System.Collections.ArrayList
        $stack = New-Object System.Collections.Stack
        $stack.Push($data)
        while ($stack.Count -gt 0) {
            $item = $stack.Pop()
            if ($null -eq $item) { continue }
            if ($item -is [System.Array]) {
                for ($i = $item.Count - 1; $i -ge 0; $i--) { $stack.Push($item[$i]) }
            } else {
                [void]$flat.Add($item)
            }
        }

        Write-Log "Get-Jobs: read $($flat.Count) job(s) from $path"
        return ,$flat.ToArray()
    } catch {
        Write-Log "Error reading jobs: $($_.Exception.Message)"
        return ,@()
    }
}

function Save-Jobs {
    param([array]$Jobs)

    $path = Get-JobsFilePath
    $dir  = Split-Path -Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $tmp = "$path.tmp"
    try {
        # Flatten input — guarantees we never write a nested array
        $flat = New-Object System.Collections.ArrayList
        if ($null -ne $Jobs) {
            $stack = New-Object System.Collections.Stack
            $stack.Push($Jobs)
            while ($stack.Count -gt 0) {
                $item = $stack.Pop()
                if ($null -eq $item) { continue }
                if ($item -is [System.Array]) {
                    for ($i = $item.Count - 1; $i -ge 0; $i--) { $stack.Push($item[$i]) }
                } else {
                    [void]$flat.Add($item)
                }
            }
        }

        $arr = $flat.ToArray()
        Write-Log "Save-Jobs: writing $($arr.Count) job(s) to $path"

        $json = if ($arr.Count -eq 0) { "[]" } else {
            $j = ConvertTo-Json -InputObject $arr -Depth 12
            if (-not $j.TrimStart().StartsWith('[')) { $j = "[$j]" }
            $j
        }

        $json | Set-Content -Path $tmp -Encoding UTF8
        Move-Item -Path $tmp -Destination $path -Force
        return $true
    } catch {
        Write-Log "Error saving jobs: $($_.Exception.Message)"
        if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
        return $false
    }
}

# ============================================================
# Installation management
# ============================================================

$script:installSubdirs = @(
    'Scripts'
    'Dropdown CSVs'
    'Parts Room'
    'Parts Books'
    'Work Tracking'
    'Work Tracking\Weekly Worksheets'
    'Work Tracking\PM Checklists'
    'Work Tracking\Reports'
)

$script:installCsvFiles = @(
    'Sites.csv'
    'Parsed-Parts-Volumes.csv'
    'Machines.csv'
)

$script:installCsvHeaders = @{
    'Sites.csv'                  = 'Site ID,Full Name'
    'Parsed-Parts-Volumes.csv'   = 'Full Name,MS Book No,Volume'
    'Machines.csv'               = 'Machine Acronym,Machine Number'
}

function New-InstallationTree {
    # Creates the full folder tree under $Root. Returns the count created.
    param([string]$Root)

    if ([string]::IsNullOrWhiteSpace($Root)) { throw "Root is required." }
    if (-not (Test-Path $Root)) { New-Item -ItemType Directory -Path $Root -Force | Out-Null }

    $created = 0
    foreach ($sub in $script:installSubdirs) {
        $full = Join-Path $Root $sub
        if (-not (Test-Path $full)) {
            New-Item -ItemType Directory -Path $full -Force | Out-Null
            $created++
        }
    }

    # Same Day Parts Room lives under Parts Room
    $sameDay = Join-Path $Root 'Parts Room\Same Day Parts Room'
    if (-not (Test-Path $sameDay)) {
        New-Item -ItemType Directory -Path $sameDay -Force | Out-Null
        $created++
    }

    return $created
}

function Copy-DropdownTemplates {
    # Copies CSVs from $SourceDir into <Root>\Dropdown CSVs\, only if missing.
    # Creates header-only blanks for any not found in $SourceDir.
    # Returns @{ Copied = N; Seeded = N }
    param([string]$Root, [string]$SourceDir)

    $destDir = Join-Path $Root 'Dropdown CSVs'
    if (-not (Test-Path $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }

    $copied = 0
    $seeded = 0

    foreach ($name in $script:installCsvFiles) {
        $dest = Join-Path $destDir $name
        if (Test-Path $dest) { continue }   # don't overwrite

        $src = $null
        if (-not [string]::IsNullOrWhiteSpace($SourceDir)) {
            $candidate = Join-Path $SourceDir $name
            if (Test-Path $candidate) { $src = $candidate }
        }

        if ($src) {
            Copy-Item -Path $src -Destination $dest -Force
            $copied++
        } else {
            $hdr = $script:installCsvHeaders[$name]
            if ($hdr) { $hdr | Out-File -FilePath $dest -Encoding UTF8 }
            $seeded++
        }
    }

    return [PSCustomObject]@{ Copied = $copied; Seeded = $seeded }
}

function Write-DefaultConfigFile {
    param([string]$Root, [string]$ScriptsDir)

    if (-not (Test-Path $Root)) { New-Item -ItemType Directory -Path $Root -Force | Out-Null }

    $cfg  = New-DefaultConfigObject -Root $Root -ScriptsDir $ScriptsDir
    $path = Join-Path $Root 'Config.json'
    $cfg | ConvertTo-Json -Depth 12 | Set-Content -Path $path -Encoding UTF8
    return $path
}

function Get-PmEmarsIdentityFromText {
    # Extracts ONLY the user's own p_user and p_site from a pasted eMARS URL or
    # an applet <param> block.  Nothing else is read — no cookies, no session,
    # no other fields.  Returns @{ User = ''; Site = '' }.
    param([string]$Text)
    $ident = @{ User = ''; Site = '' }
    if ([string]::IsNullOrWhiteSpace($Text)) { return $ident }
    $t = "$Text"

    $userMatch = [regex]::Match($t, '(?is)p_user\s*["'']?\s*[=>]\s*["'']?([^"''&>\s]+)')
    if (-not $userMatch.Success) {
        # applet form: <param name="p_user" value="...">
        $userMatch = [regex]::Match($t, '(?is)name\s*=\s*["'']?p_user["'']?[^>]*value\s*=\s*["'']([^"'']+)')
    }
    if ($userMatch.Success) { $ident.User = $userMatch.Groups[1].Value.Trim() }

    # p_site (exact), not p_site_id or p_site_name.
    $siteMatch = [regex]::Match($t, '(?i)(?<![\w])p_site\s*["'']?\s*[=>]\s*["'']?([^"''&>\s]+)')
    if (-not $siteMatch.Success) {
        $siteMatch = [regex]::Match($t, '(?is)name\s*=\s*["'']?p_site["'']?[^>]*value\s*=\s*["'']([^"'']+)')
    }
    if ($siteMatch.Success) { $ident.Site = $siteMatch.Groups[1].Value.Trim() }

    return $ident
}

function Show-PmEmarsLoginHelper {
    # Instructions + paste box.  The user signs in to eMARS themselves and
    # pastes the URL (or the applet <param> block) of the page they see; ONLY
    # their p_user and p_site are read from that text.  Returns
    # @{ User; Site } when saved, $null when cancelled.  PM_HEADLESS returns
    # the form instead (for tests).
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Set my eMARS user & site'
    $form.Size = New-Object System.Drawing.Size(760, 560)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $form.Tag = $null

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 10)
    $lbl.Size = New-Object System.Drawing.Size(720, 96)
    $lbl.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $lbl.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lbl.Text = "Sign in to eMARS in your browser with YOUR OWN account, open the stockroom page,`r`n" +
                "then copy the page address from the address bar (it contains p_user=… and p_site=…)`r`n" +
                "or right-click → Inspect and copy the <param> block holding p_user / p_site.`r`n`r`n" +
                "Paste that text below. ONLY your p_user and p_site are read — nothing else is captured."
    $form.Controls.Add($lbl)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Multiline = $true
    $txt.ScrollBars = 'Both'
    $txt.WordWrap = $false
    $txt.Font = New-Object System.Drawing.Font('Consolas', 9)
    $txt.Location = New-Object System.Drawing.Point(16, 112)
    $txt.Size = New-Object System.Drawing.Size(720, 340)
    $form.Controls.Add($txt)

    $btnLoad = Add-PmPasteFileLoader -Bar $form -TextBox $txt -X 16 -Y 458
    $btnLoad.Size = New-Object System.Drawing.Size(130, 30)

    $btnSave = New-Object System.Windows.Forms.Button
    $btnSave.Text = 'Parse & Save'
    $btnSave.Location = New-Object System.Drawing.Point(610, 458)
    $btnSave.Size = New-Object System.Drawing.Size(126, 32)
    $btnSave.FlatStyle = 'Flat'
    $btnSave.FlatAppearance.BorderSize = 0
    $btnSave.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $btnSave.ForeColor = [System.Drawing.Color]::White
    $btnSave.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $btnSave.Cursor = 'Hand'
    $btnSave.Add_Click({
        $ident = Get-PmEmarsIdentityFromText -Text $txt.Text
        if (-not $ident.User -and -not $ident.Site) {
            [System.Windows.Forms.MessageBox]::Show(
                "No p_user / p_site found in the pasted text.`r`nPaste the page URL or the <param> block that names them.",
                'eMARS identity', 'OK', 'Warning')
            return
        }
        $form.Tag = $ident
        $form.Close()
    }.GetNewClosure())
    $form.Controls.Add($btnSave)

    $form.AcceptButton = $btnSave
    if ($global:PM_HEADLESS) { return $form }
    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function Show-InstallationWizard {
    # Guided setup. Returns $true if config was written, $false otherwise.
    param([string]$InitialRoot = '')

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Installation Setup'
    $form.Size = New-Object System.Drawing.Size(640, 480)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = 'Installation Setup'
    $lblTitle.Location = New-Object System.Drawing.Point(20, 14)
    $lblTitle.Size = New-Object System.Drawing.Size(600, 26)
    $lblTitle.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $lblTitle.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblTitle)

    $lblIntro = New-Object System.Windows.Forms.Label
    $lblIntro.Text = "This will create (or verify) the folder tree and seed the dropdown CSVs.`r`nExisting data is never overwritten."
    $lblIntro.Location = New-Object System.Drawing.Point(20, 44)
    $lblIntro.Size = New-Object System.Drawing.Size(600, 40)
    $lblIntro.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $form.Controls.Add($lblIntro)

    # --- Root row ---
    $lblRoot = New-Object System.Windows.Forms.Label
    $lblRoot.Text = "Data root:"
    $lblRoot.Location = New-Object System.Drawing.Point(20, 100)
    $lblRoot.Size = New-Object System.Drawing.Size(80, 24)
    $lblRoot.TextAlign = 'MiddleRight'
    $lblRoot.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($lblRoot)

    $txtRoot = New-Object System.Windows.Forms.TextBox
    $txtRoot.Location = New-Object System.Drawing.Point(108, 100)
    $txtRoot.Size = New-Object System.Drawing.Size(400, 24)
    $txtRoot.Text = $InitialRoot
    $form.Controls.Add($txtRoot)

    $btnBrowseRoot = New-Object System.Windows.Forms.Button
    $btnBrowseRoot.Text = "Browse..."
    $btnBrowseRoot.Location = New-Object System.Drawing.Point(516, 100)
    $btnBrowseRoot.Size = New-Object System.Drawing.Size(90, 24)
    $btnBrowseRoot.FlatStyle = 'Flat'
    $btnBrowseRoot.FlatAppearance.BorderSize = 0
    $btnBrowseRoot.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $btnBrowseRoot.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $btnBrowseRoot.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnBrowseRoot.Cursor = 'Hand'
    $btnBrowseRoot.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Select or create the data root folder"
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtRoot.Text = $dlg.SelectedPath
        }
    })
    $form.Controls.Add($btnBrowseRoot)

    # --- Source CSVs row (optional) ---
    $lblSrc = New-Object System.Windows.Forms.Label
    $lblSrc.Text = "CSV source (opt):"
    $lblSrc.Location = New-Object System.Drawing.Point(20, 136)
    $lblSrc.Size = New-Object System.Drawing.Size(80, 24)
    $lblSrc.TextAlign = 'MiddleRight'
    $lblSrc.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($lblSrc)

    $txtSrc = New-Object System.Windows.Forms.TextBox
    $txtSrc.Location = New-Object System.Drawing.Point(108, 136)
    $txtSrc.Size = New-Object System.Drawing.Size(400, 24)
    $txtSrc.Text = ''
    $form.Controls.Add($txtSrc)

    $btnBrowseSrc = New-Object System.Windows.Forms.Button
    $btnBrowseSrc.Text = "Browse..."
    $btnBrowseSrc.Location = New-Object System.Drawing.Point(516, 136)
    $btnBrowseSrc.Size = New-Object System.Drawing.Size(90, 24)
    $btnBrowseSrc.FlatStyle = 'Flat'
    $btnBrowseSrc.FlatAppearance.BorderSize = 0
    $btnBrowseSrc.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $btnBrowseSrc.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $btnBrowseSrc.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnBrowseSrc.Cursor = 'Hand'
    $btnBrowseSrc.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Folder containing Sites.csv, Causes.csv, etc. (optional)"
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtSrc.Text = $dlg.SelectedPath
        }
    })
    $form.Controls.Add($btnBrowseSrc)

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Text = "If left blank, blank CSVs with headers are created. You can fill them in later."
    $lblHint.Location = New-Object System.Drawing.Point(108, 162)
    $lblHint.Size = New-Object System.Drawing.Size(500, 20)
    $lblHint.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
    $lblHint.ForeColor = [System.Drawing.Color]::FromArgb(140,150,165)
    $form.Controls.Add($lblHint)

    # --- Summary ---
    $lblSum = New-Object System.Windows.Forms.Label
    $lblSum.Location = New-Object System.Drawing.Point(20, 200)
    $lblSum.Size = New-Object System.Drawing.Size(600, 170)
    $lblSum.Font = New-Object System.Drawing.Font("Consolas", 9)
    $lblSum.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblSum.Text = ''
    $form.Controls.Add($lblSum)

    $updateSummary = {
        $root = $txtRoot.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($root)) {
            $lblSum.Text = "Select a data root to continue."
            return
        }
        $exists = Test-Path $root
        $files  = if ($exists) { @(Get-ChildItem -Path $root -File -Recurse -ErrorAction SilentlyContinue).Count } else { 0 }
        $dirs   = if ($exists) { @(Get-ChildItem -Path $root -Directory -Recurse -ErrorAction SilentlyContinue).Count } else { 0 }

        $src = $txtSrc.Text.Trim()
        $srcSummary = if ($src) { "CSV source: $src" } else { "CSV source: (none - blanks will be created)" }

        $lines = @()
        $lines += "Root:         $root"
        $lines += "Scripts dir:  $PSScriptRoot"
        $lines += "Status:       $(if ($exists) { "folder exists ($dirs subdirs, $files files)" } else { "will be created" })"
        $lines += $srcSummary
        $lines += ""
        $lines += "Will create:"
        foreach ($s in $script:installSubdirs) { $lines += "  $s" }
        $lines += "  Parts Room\Same Day Parts Room"
        $lblSum.Text = ($lines -join "`r`n")
    }

    $txtRoot.Add_TextChanged($updateSummary)
    $txtSrc.Add_TextChanged($updateSummary)
    & $updateSummary

    # --- Buttons ---
    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Size = New-Object System.Drawing.Size(100, 32)
    $cancelBtn.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 220), 10)
    $cancelBtn.Anchor = 'Top,Right'
    $cancelBtn.FlatStyle = 'Flat'
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = 'Hand'
    $cancelBtn.Add_Click({ $form.Tag = $false; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "Create / Verify"
    $okBtn.Size = New-Object System.Drawing.Size(120, 32)
    $okBtn.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 116), 10)
    $okBtn.Anchor = 'Top,Right'
    $okBtn.FlatStyle = 'Flat'
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Cursor = 'Hand'
    $okBtn.Add_Click({
        $root = $txtRoot.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($root)) {
            [System.Windows.Forms.MessageBox]::Show("Pick a data root first.", "Installation Setup", "OK", "Warning")
            return
        }

        try {
            $dirsCreated = New-InstallationTree -Root $root
            $csvResult   = Copy-DropdownTemplates -Root $root -SourceDir $txtSrc.Text.Trim()
            $configPath  = Write-DefaultConfigFile -Root $root -ScriptsDir $PSScriptRoot

            $msg = @()
            $msg += "Installation ready."
            $msg += ""
            $msg += "Root:            $root"
            $msg += "Folders created: $dirsCreated"
            $msg += "CSVs copied:     $($csvResult.Copied)"
            $msg += "CSVs seeded:     $($csvResult.Seeded)"
            $msg += "Config written:  $configPath"

            [System.Windows.Forms.MessageBox]::Show(($msg -join "`r`n"), "Installation Setup", "OK", "Information")

            Write-Log "Installation wizard: root=$root, dirs=$dirsCreated, csvCopied=$($csvResult.Copied), csvSeeded=$($csvResult.Seeded)"

            $form.Tag = $true
            $form.Close()
        } catch {
            Write-Log "Installation wizard error: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show("Setup failed:`r`n$($_.Exception.Message)", "Installation Setup", "OK", "Error")
        }
    })
    $btnBar.Controls.Add($okBtn)

    $form.AcceptButton = $okBtn
    $form.CancelButton = $cancelBtn
    $form.ShowDialog() | Out-Null
    return [bool]$form.Tag
}

# ============================================================
# Handbook Parts-Volumes creator
# ============================================================

function New-PartsVolumesCsv {
    param(
        [string]$Html,
        [string]$TargetPath
    )

    if ([string]::IsNullOrWhiteSpace($Html))       { throw "No HTML supplied." }
    if ([string]::IsNullOrWhiteSpace($TargetPath)) { throw "No target path supplied." }

    # The closing </option> tag is optional in the wild (eMARS/MTSC pages emit
    # unclosed <option> elements); stop at the next <option>, </select>, or EOF.
    $optionMatches = [regex]::Matches(
        $Html,
        '(?is)<option\b(?<attrs>[^>]*)>(?<text>.*?)(?=</option>|<option\b|</select>|\z)')

    Write-Log "New-PartsVolumesCsv: matched $($optionMatches.Count) <option> element(s)"
    if ($optionMatches.Count -eq 0) {
        throw "No <option> elements matched. Confirm you pasted the entire <select> block."
    }

    $dir = Split-Path -Path $TargetPath -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("MS Book No,Volume,Full Name")

    $written = 0
    $seen = @{}
    foreach ($m in $optionMatches) {
        $attrs = $m.Groups['attrs'].Value
        $text  = $m.Groups['text'].Value

        $msBook = $null
        if     ($attrs -match '\bvalue\s*=\s*"([^"]*)"')  { $msBook = $matches[1] }
        elseif ($attrs -match "\bvalue\s*=\s*'([^']*)'")  { $msBook = $matches[1] }
        elseif ($attrs -match '\bvalue\s*=\s*([^\s>]+)')  { $msBook = $matches[1] }

        $volNo = $null
        if     ($attrs -match '\bvolno\s*=\s*"([^"]*)"')  { $volNo = $matches[1] }
        elseif ($attrs -match "\bvolno\s*=\s*'([^']*)'")  { $volNo = $matches[1] }
        elseif ($attrs -match '\bvolno\s*=\s*([^\s>]+)')  { $volNo = $matches[1] }

        if ([string]::IsNullOrWhiteSpace($msBook) -or [string]::IsNullOrWhiteSpace($volNo)) { continue }
        # Skip placeholder entries ("All MS Handbooks" / "--Select--").
        if ($msBook -ieq 'all' -or $volNo -ieq 'all') { continue }

        $display = [regex]::Replace($text, '(?is)<[^>]+>', '')
        $display = [System.Net.WebUtility]::HtmlDecode($display)
        $display = ($display -replace '\s+', ' ').Trim()
        if ([string]::IsNullOrWhiteSpace($display)) { continue }

        $key = "$msBook|$volNo"
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true

        $esc = $display.Replace('"', '""')
        $lines.Add("$msBook,$volNo,""$esc""")
        $written++
    }

    $lines | Out-File -LiteralPath $TargetPath -Encoding UTF8
    Write-Log "New-PartsVolumesCsv: wrote $written row(s) to $TargetPath"
    return $written
}

# ---- Parts Volumes ----

function Get-PartsVolumesCsvFromWeb {
    param([Parameter(Mandatory)][string]$TargetPath)

    $override = ''
    if ($script:config.PSObject.Properties['PartsVolumesEndpointUrl']) {
        $override = "$($script:config.PartsVolumesEndpointUrl)".Trim()
    }

    $baseUrl = 'https://www1.mtsc.usps.gov/apps/mtsc/index.php'
    $targetUrl = $baseUrl
    if ($override) { $targetUrl = $override }
    $html = Invoke-PmHttpGet -Url $targetUrl

    # (a) inline <select>?
    $selectHtml = Find-SelectBlock -Html $html -Hints @('msbookSelect', 'msbookno', 'volno', 'booklist', 'Volume', 'Handbook')
    if ($selectHtml) {
        Write-Log "Get-PartsVolumesCsvFromWeb: found inline <select>"
        return (New-PartsVolumesCsv -Html $selectHtml -TargetPath $TargetPath)
    }

    # (a2) known lazy-load content pages — the MTSC shell loads these via the
    # menu; they are server-rendered and carry the handbook dropdown inline.
    foreach ($page in @(
        'contents/partsSearch_information.php',
        'contents/msbook_information.php'
    )) {
        $pageUrl = Resolve-RelativeUrl -Base $baseUrl -Relative $page
        try {
            $pageHtml = Invoke-PmHttpGet -Url $pageUrl -TimeoutSec 20
        } catch {
            Write-Log "  content page $pageUrl failed: $($_.Exception.Message)"
            continue
        }
        $sel = Find-SelectBlock -Html $pageHtml -Hints @('msbookSelect', 'msbookno', 'volno', 'booklist', 'Volume', 'Handbook')
        if ($sel) {
            Write-Log "Get-PartsVolumesCsvFromWeb: content page $pageUrl yielded a <select>"
            return (New-PartsVolumesCsv -Html $sel -TargetPath $TargetPath)
        }
        if ($pageHtml -match '(?i)<option\b' -and $pageHtml -match '(?i)volno|msbook') {
            Write-Log "Get-PartsVolumesCsvFromWeb: content page $pageUrl yielded raw <option>s"
            return (New-PartsVolumesCsv -Html $pageHtml -TargetPath $TargetPath)
        }
    }

    $candidates = New-Object System.Collections.Generic.List[string]
    $addCandidate = {
        param([string]$u)
        if (-not [string]::IsNullOrWhiteSpace($u) -and -not $candidates.Contains($u)) {
            [void]$candidates.Add($u)
        }
    }

    # (b) URLs already sitting in the shell page
    foreach ($u in (Find-AjaxEndpoints -Html $html)) { & $addCandidate $u }

    # (c) walk every linked script and scan it too
    $scriptSrcs = @()
    foreach ($m in [regex]::Matches($html, '(?is)<script\b[^>]*\bsrc\s*=\s*[''"](?<src>[^''"]+)[''"]')) {
        $scriptSrcs += $m.Groups['src'].Value
    }
    Write-Log "Get-PartsVolumesCsvFromWeb: $($scriptSrcs.Count) linked script(s) to scan"

    foreach ($src in $scriptSrcs) {
        $lower = $src.ToLowerInvariant()
        # Chase anything plausibly parts-search related; skip pure vendor libs.
        if ($lower -match '(jquery|datatables|highcharts|colorbox|layerslider|maskedinput|simplepagination|hash\.js|feedback\.js|videos\.js)') { continue }

        $jsUrl = Resolve-RelativeUrl -Base $baseUrl -Relative $src
        try {
            $js = Invoke-PmHttpGet -Url $jsUrl -TimeoutSec 15
        } catch {
            Write-Log "  script scan failed $jsUrl : $($_.Exception.Message)"
            continue
        }
        $hits = Find-AjaxEndpoints -Html $js
        if ($hits.Count -gt 0) {
            Write-Log "  $jsUrl -> $($hits.Count) URL(s)"
            foreach ($h in $hits) { Write-Log "     $h" }
        }
        foreach ($u in $hits) { & $addCandidate $u }
    }

    # (d) final fallback: the known content pages plus a handful of plausible paths
    foreach ($u in @(
        'contents/partsSearch_information.php',
        'contents/msbook_information.php',
        'contents/parts_search/parts_search.php',
        'contents/parts_search/partssearch.php',
        'contents/partsSearch/partsSearch.php',
        'contents/partssearch.php',
        'contents/mtsc/parts_search.php'
    )) { & $addCandidate $u }

    Write-Log "Get-PartsVolumesCsvFromWeb: $($candidates.Count) candidate URL(s)"
    foreach ($c in $candidates) { Write-Log "  -> $c" }

    $dumpPath = Save-DebugHtml -Html $html -Tag 'parts-search'
    Write-Log "Get-PartsVolumesCsvFromWeb: page dump -> $dumpPath"

    foreach ($candidate in $candidates) {
        # Ignore anything obviously not content
        if ($candidate -match '\.(js|css|png|jpg|jpeg|gif|ico|svg|woff\d?)(\?|$)') { continue }
        if ($candidate -match '^javascript:|^#') { continue }

        $resolved = Resolve-RelativeUrl -Base $baseUrl -Relative $candidate
        if (-not $resolved) { continue }

        try {
            $body = Invoke-PmHttpGet -Url $resolved -TimeoutSec 20
        } catch {
            Write-Log "  candidate $resolved failed: $($_.Exception.Message)"
            continue
        }

        $sel = Find-SelectBlock -Html $body -Hints @('msbookSelect', 'msbookno', 'volno', 'booklist', 'Volume')
        if ($sel) {
            Write-Log "  candidate $resolved yielded a <select>"
            return (New-PartsVolumesCsv -Html $sel -TargetPath $TargetPath)
        }
        if ($body -match '(?i)<option\b' -and $body -match '(?i)volno|msbookno') {
            Write-Log "  candidate $resolved yielded raw <option>s"
            return (New-PartsVolumesCsv -Html $body -TargetPath $TargetPath)
        }
        try {
            $json = $body | ConvertFrom-Json
            $count = New-PartsVolumesCsvFromJson -Json $json -TargetPath $TargetPath
            if ($count -gt 0) {
                Write-Log "  candidate $resolved yielded JSON with $count row(s)"
                return $count
            }
        } catch { }
    }

    throw "Could not locate the parts-book dropdown. Debug dump: $dumpPath"
}

function New-PartsVolumesCsvFromJson {
    # Best-effort JSON parser for the parts-book dropdown payload.
    # Looks for objects that carry a book number, a volume, and a name.
    param($Json, [string]$TargetPath)

    $rows = New-Object System.Collections.ArrayList
    $seen = @{}

    $stack = New-Object System.Collections.Stack
    $stack.Push($Json)
    while ($stack.Count -gt 0) {
        $node = $stack.Pop()
        if ($null -eq $node) { continue }

        if ($node -is [System.Collections.IEnumerable] -and $node -isnot [string]) {
            foreach ($child in $node) { $stack.Push($child) }
            continue
        }
        if ($node -isnot [PSCustomObject]) { continue }

        $props = @($node.PSObject.Properties)
        $bProp = $props | Where-Object { $_.Name -match '(?i)ms.?book|^book$|bookno' } | Select-Object -First 1
        $vProp = $props | Where-Object { $_.Name -match '(?i)^vol|volume|volno'      } | Select-Object -First 1
        $nProp = $props | Where-Object { $_.Name -match '(?i)full.?name|^name$|label|text' } | Select-Object -First 1

        if ($bProp -and $vProp -and $nProp) {
            $key = "$($bProp.Value)|$($vProp.Value)"
            if (-not $seen.ContainsKey($key)) {
                $seen[$key] = $true
                [void]$rows.Add([PSCustomObject]@{
                    MsBook   = "$($bProp.Value)".Trim()
                    Volume   = "$($vProp.Value)".Trim()
                    FullName = "$($nProp.Value)".Trim()
                })
            }
        }
    }

    if ($rows.Count -eq 0) { return 0 }

    $dir = Split-Path -Path $TargetPath -Parent
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('MS Book No,Volume,Full Name')
    foreach ($r in $rows) {
        $esc = $r.FullName.Replace('"', '""')
        $lines.Add("$($r.MsBook),$($r.Volume),`"$esc`"")
    }
    $lines | Out-File -LiteralPath $TargetPath -Encoding UTF8
    Write-Log "New-PartsVolumesCsvFromJson: wrote $($rows.Count) row(s) to $TargetPath"
    return $rows.Count
}

function Show-PartsVolumesWizard {
    $targetPath = Join-Path $script:config.DropdownCsvsDirectory 'Parsed-Parts-Volumes.csv'

    if (Test-Path $targetPath) {
        $ans = [System.Windows.Forms.MessageBox]::Show(
            "Parsed-Parts-Volumes.csv already exists:`r`n$targetPath`r`n`r`nReplace it?",
            "Parts Volumes List",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }
    }

    # ---- Try automatic fetch first ----
    try {
        $count = Get-PartsVolumesCsvFromWeb -TargetPath $targetPath
        [System.Windows.Forms.MessageBox]::Show(
            "Fetched and wrote $count entries to:`r`n$targetPath",
            "Parts Volumes List", "OK", "Information")
        return $true
    } catch {
        Write-Log "Show-PartsVolumesWizard: auto-fetch failed: $($_.Exception.Message)"
        $fallback = [System.Windows.Forms.MessageBox]::Show(
            "Automatic fetch failed.`r`n`r`n$($_.Exception.Message)`r`n`r`nFall back to the manual paste workflow?",
            "Parts Volumes List",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($fallback -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }
    }

    # ---- Manual paste fallback (existing flow, unchanged) ----
    try {
        Start-Process "https://www1.mtsc.usps.gov/apps/mtsc/index.php#Doc&partssearch&0&NA"
    } catch {
        Write-Log "Parts-Volumes wizard: could not open browser: $($_.Exception.Message)"
    }

    [System.Windows.Forms.MessageBox]::Show(
        "In the browser window that just opened:`r`n`r`n" +
        "  1. Navigate to the Parts Search page.`r`n" +
        "  2. Right-click the parts-book dropdown and choose Inspect.`r`n" +
        "  3. Copy the entire <select> element's HTML.`r`n" +
        "  4. Paste it into the next window.",
        "Parts Volumes List",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Paste Parts Handbook HTML"
    $form.Size = New-Object System.Drawing.Size(900, 700)
    $form.MinimumSize = New-Object System.Drawing.Size(700, 500)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblHead = New-Object System.Windows.Forms.Label
    $lblHead.Text = "Paste the entire <select> block from the MTSC Parts Search page."
    $lblHead.Dock = 'Top'
    $lblHead.Height = 28
    $lblHead.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 0)
    $lblHead.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblHead)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(680, 10)
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 32)
    $cancelBtn.Anchor = 'Top,Right'
    $cancelBtn.FlatStyle = 'Flat'
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = 'Hand'
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "Parse & Save"
    $okBtn.Location = New-Object System.Drawing.Point(780, 10)
    $okBtn.Size = New-Object System.Drawing.Size(100, 32)
    $okBtn.Anchor = 'Top,Right'
    $okBtn.FlatStyle = 'Flat'
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Cursor = 'Hand'
    $okBtn.Add_Click({
        if ([string]::IsNullOrWhiteSpace($txtPaste.Text)) { return }
        $form.Tag = $txtPaste.Text
        $form.Close()
    })
    $btnBar.Controls.Add($okBtn)

    $txtPaste = New-Object System.Windows.Forms.TextBox
    $txtPaste.Multiline = $true
    $txtPaste.MaxLength = 0
    $txtPaste.Dock = 'Fill'
    $txtPaste.ScrollBars = 'Both'
    $txtPaste.WordWrap = $false
    $txtPaste.Font = New-Object System.Drawing.Font("Consolas", 8)
    $txtPaste.AcceptsReturn = $true
    $txtPaste.Padding = New-Object System.Windows.Forms.Padding(8)
    $form.Controls.Add($txtPaste)
    $txtPaste.BringToFront()

    # Offline path: import a previously saved <select> page or text dump.
    Add-PmPasteFileLoader -Bar $btnBar -TextBox $txtPaste | Out-Null

    $form.CancelButton = $cancelBtn
    $form.ShowDialog() | Out-Null

    $html = $form.Tag
    if ([string]::IsNullOrWhiteSpace($html)) { return $false }

    try {
        $count = New-PartsVolumesCsv -Html $html -TargetPath $targetPath
        [System.Windows.Forms.MessageBox]::Show(
            "Wrote $count entries to:`r`n$targetPath",
            "Parts Volumes List", "OK", "Information")
        return $true
    } catch {
        Write-Log "Show-PartsVolumesWizard: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show(
            "Failed:`r`n$($_.Exception.Message)",
            "Parts Volumes List", "OK", "Error")
        return $false
    }
}

# ============================================================
# Sites list creator
# ============================================================

function New-SitesCsv {
    param(
        [string]$Html,
        [string]$TargetPath
    )

    if ([string]::IsNullOrWhiteSpace($Html))       { throw "No HTML supplied." }
    if ([string]::IsNullOrWhiteSpace($TargetPath)) { throw "No target path supplied." }

    # Match every <option …>…</option>.  Attributes are captured as one
    # blob and parsed separately, so we tolerate: uppercase tags, attribute
    # order, single/double/no quotes, multiline display text, and unclosed
    # <option> tags (the closing tag is optional in HTML).
    $optionMatches = [regex]::Matches(
        $Html,
        '(?is)<option\b(?<attrs>[^>]*)>(?<text>.*?)(?=</option>|<option\b|</select>|\z)')

    Write-Log "New-SitesCsv: matched $($optionMatches.Count) <option> element(s)"
    if ($optionMatches.Count -eq 0) {
        throw "No <option> elements matched. Confirm you pasted the entire <select> block."
    }

    $dir = Split-Path -Path $TargetPath -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('Site ID,Full Name')

    $seen = @{}
    $written = 0
    foreach ($m in $optionMatches) {
        $attrs = $m.Groups['attrs'].Value
        $text  = $m.Groups['text'].Value

        $val = $null
        if     ($attrs -match '\bvalue\s*=\s*"([^"]*)"')   { $val = $matches[1] }
        elseif ($attrs -match "\bvalue\s*=\s*'([^']*)'")   { $val = $matches[1] }
        elseif ($attrs -match '\bvalue\s*=\s*([^\s>]+)')   { $val = $matches[1] }

        if ([string]::IsNullOrWhiteSpace($val)) { continue }

        $display = [regex]::Replace($text, '(?is)<[^>]+>', '')
        $display = [System.Net.WebUtility]::HtmlDecode($display)
        $display = ($display -replace '\s+', ' ').Trim()
        if ([string]::IsNullOrWhiteSpace($display)) { continue }

        $siteId = $val.Trim()
        if ([string]::IsNullOrWhiteSpace($siteId)) { continue }
        if ($seen.ContainsKey($siteId)) { continue }
        $seen[$siteId] = $true

        $safeName = $display.Replace('"', '""')
        $lines.Add("$siteId,""$safeName""")
        $written++
    }

    $lines | Out-File -LiteralPath $TargetPath -Encoding UTF8
    Write-Log "New-SitesCsv: wrote $written row(s) to $TargetPath"
    return $written
}

# ---- Sites ----

function Get-SitesCsvFromCriteriaPage {
    # Automatic retrieval of the sites list.  Returns the row count, or throws.
    param([Parameter(Mandatory)][string]$TargetPath)

    # Config override wins, if the user has hardcoded a discovered endpoint
    $override = ''
    if ($script:config.PSObject.Properties['SitesListEndpointUrl']) {
        $override = "$($script:config.SitesListEndpointUrl)".Trim()
    }

    $url = if ($override) {
        $override
    } else {
        'http://emarssu3.eng.usps.gov/pemarsnp/nm_national_stock.stockroom_criteria'
    }

    $html = Invoke-PmHttpGet -Url $url -UseDefaultCredentials

    # (a) inline <select>?
    $selectHtml = Find-SelectBlock -Html $html -Hints @(
        'Site ID', 'site_id', 'p_site_id', 'Full Name', 'FullName', 'siteid'
    )
    if ($selectHtml) {
        Write-Log "Get-SitesCsvFromCriteriaPage: found inline <select> ($($selectHtml.Length) chars)"
        try {
            return (New-SitesCsv -Html $selectHtml -TargetPath $TargetPath)
        } catch {
            $dump = Save-DebugHtml -Html $selectHtml -Tag 'sites-select'
            Write-Log "Get-SitesCsvFromCriteriaPage: select parse failed — dump saved: $dump"
            throw
        }
    }

    # (b) AJAX endpoint scan
    Write-Log "Get-SitesCsvFromCriteriaPage: no inline <select>; scanning JS for endpoints"
    $candidates = @(
        Find-AjaxEndpoints -Html $html -Keyword 'site'
        Find-AjaxEndpoints -Html $html -Keyword 'stockroom'
    ) | Select-Object -Unique

    Write-Log "Get-SitesCsvFromCriteriaPage: $($candidates.Count) candidate endpoint(s):"
    foreach ($c in $candidates) { Write-Log "  -> $c" }

    $dumpPath = Save-DebugHtml -Html $html -Tag 'sites-criteria'
    Write-Log "Get-SitesCsvFromCriteriaPage: page dump -> $dumpPath"

    foreach ($candidate in $candidates) {
        $resolved = Resolve-RelativeUrl -Base $url -Relative $candidate
        if (-not $resolved) { continue }
        try {
            $body = Invoke-PmHttpGet -Url $resolved -UseDefaultCredentials
        } catch {
            Write-Log "  candidate $resolved failed: $($_.Exception.Message)"
            continue
        }

        $sel = Find-SelectBlock -Html $body -Hints @(
            'Site ID', 'site_id', 'p_site_id', 'Full Name'
        )
        if ($sel) {
            Write-Log "  candidate $resolved yielded a <select>"
            return (New-SitesCsv -Html $sel -TargetPath $TargetPath)
        }
        if ($body -match '(?i)<option\b') {
            Write-Log "  candidate $resolved yielded raw <option>s"
            return (New-SitesCsv -Html $body -TargetPath $TargetPath)
        }
    }

    throw "Could not locate the sites dropdown. Debug dump: $dumpPath"
}

function Add-PmPasteFileLoader {
    # Adds a "Load from file…" button to a manual-paste wizard form so a
    # previously saved <select> page (or plain-text dump) can be imported
    # without the intranet.  Returns the button.
    param(
        [System.Windows.Forms.Control]$Bar,
        [System.Windows.Forms.TextBox]$TextBox,
        [int]$X = 12,
        [int]$Y = 8
    )
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text = 'Load from file…'
    $btn.Location = New-Object System.Drawing.Point($X, $Y)
    $btn.Size = New-Object System.Drawing.Size(130, 28)
    $btn.FlatStyle = 'Flat'
    $btn.FlatAppearance.BorderSize = 0
    $btn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $btn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $btn.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $btn.Cursor = 'Hand'
    $btn.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = 'HTML or text (*.html;*.htm;*.txt)|*.html;*.htm;*.txt|All files (*.*)|*.*'
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            try { $TextBox.Text = [System.IO.File]::ReadAllText($dlg.FileName) } catch { }
        }
    }.GetNewClosure())
    $Bar.Controls.Add($btn)
    $btn.BringToFront()
    return $btn
}

function Show-SitesWizard {
    $targetPath = Join-Path $script:config.DropdownCsvsDirectory 'Sites.csv'

    if (Test-Path $targetPath) {
        $ans = [System.Windows.Forms.MessageBox]::Show(
            "Sites.csv already exists:`r`n$targetPath`r`n`r`nReplace it?",
            "Sites List",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }
    }

    # ---- Try automatic fetch first ----
    try {
        $count = Get-SitesCsvFromCriteriaPage -TargetPath $targetPath
        [System.Windows.Forms.MessageBox]::Show(
            "Fetched and wrote $count entries to:`r`n$targetPath",
            "Sites List", "OK", "Information")
        return $true
    } catch {
        Write-Log "Show-SitesWizard: auto-fetch failed: $($_.Exception.Message)"
        $fallback = [System.Windows.Forms.MessageBox]::Show(
            "Automatic fetch failed.`r`n`r`n$($_.Exception.Message)`r`n`r`nFall back to the manual paste workflow?",
            "Sites List",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($fallback -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }
    }

    # ---- Manual paste fallback (existing flow, unchanged) ----
    try {
        Start-Process "http://emarssu3.eng.usps.gov/pemarsnp/nm_national_stock.stockroom_criteria"
    } catch {
        Write-Log "Sites wizard: could not open browser: $($_.Exception.Message)"
    }

    [System.Windows.Forms.MessageBox]::Show(
        "In the browser window that just opened:`r`n`r`n" +
        "  1. Navigate to the Site criteria page.`r`n" +
        "  2. Right-click the sites dropdown and choose Inspect.`r`n" +
        "  3. Copy the entire <select> element's HTML.`r`n" +
        "  4. Paste it into the next window.",
        "Sites List",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Paste Sites Dropdown HTML"
    $form.Size = New-Object System.Drawing.Size(900, 700)
    $form.MinimumSize = New-Object System.Drawing.Size(700, 500)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblHead = New-Object System.Windows.Forms.Label
    $lblHead.Text = "Paste the entire <select> block from the site criteria page."
    $lblHead.Dock = 'Top'
    $lblHead.Height = 28
    $lblHead.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 0)
    $lblHead.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblHead)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(680, 10)
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 32)
    $cancelBtn.Anchor = 'Top,Right'
    $cancelBtn.FlatStyle = 'Flat'
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = 'Hand'
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "Parse & Save"
    $okBtn.Location = New-Object System.Drawing.Point(780, 10)
    $okBtn.Size = New-Object System.Drawing.Size(100, 32)
    $okBtn.Anchor = 'Top,Right'
    $okBtn.FlatStyle = 'Flat'
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Cursor = 'Hand'
    $okBtn.Add_Click({
        if ([string]::IsNullOrWhiteSpace($txtPaste.Text)) { return }
        $form.Tag = $txtPaste.Text
        $form.Close()
    })
    $btnBar.Controls.Add($okBtn)

    $txtPaste = New-Object System.Windows.Forms.TextBox
    $txtPaste.Multiline = $true
    $txtPaste.MaxLength = 0
    $txtPaste.Dock = 'Fill'
    $txtPaste.ScrollBars = 'Both'
    $txtPaste.WordWrap = $false
    $txtPaste.Font = New-Object System.Drawing.Font("Consolas", 8)
    $txtPaste.AcceptsReturn = $true
    $txtPaste.Padding = New-Object System.Windows.Forms.Padding(8)
    $form.Controls.Add($txtPaste)
    $txtPaste.BringToFront()

    # Offline path: import a previously saved <select> page or text dump.
    Add-PmPasteFileLoader -Bar $btnBar -TextBox $txtPaste | Out-Null

    $form.CancelButton = $cancelBtn
    $form.ShowDialog() | Out-Null

    $html = $form.Tag
    if ([string]::IsNullOrWhiteSpace($html)) { return $false }

    try {
        $count = New-SitesCsv -Html $html -TargetPath $targetPath
        [System.Windows.Forms.MessageBox]::Show(
            "Wrote $count entries to:`r`n$targetPath",
            "Sites List", "OK", "Information")
        return $true
    } catch {
        Write-Log "Show-SitesWizard: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show(
            "Failed:`r`n$($_.Exception.Message)",
            "Sites List", "OK", "Error")
        return $false
    }
}

# ============================================================
# Work Tracking — Historian (append-only JSONL)
# ============================================================

function Get-HistorianFilePath {
    $rel = $script:config.WorkTracking.HistorianFile
    if ([string]::IsNullOrWhiteSpace($rel)) { throw "WorkTracking.HistorianFile not set." }
    if ([System.IO.Path]::IsPathRooted($rel)) { return $rel }
    return Join-Path $script:config.RootDirectory $rel
}

function Add-HistorianEvent {
    # Appends one JSON object as a single line to Historian.jsonl.
    # Returns the event with .id and .capturedAt populated.
    param($Event)

    if ($null -eq $Event) { throw "Add-HistorianEvent: null event." }

    $path = Get-HistorianFilePath
    $dir  = Split-Path -Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    # Populate envelope fields if missing
    if (-not ($Event.PSObject.Properties.Name -contains 'id') -or [string]::IsNullOrWhiteSpace("$($Event.id)")) {
        $Event | Add-Member -NotePropertyName 'id' -NotePropertyValue ([guid]::NewGuid().ToString()) -Force
    }
    if (-not ($Event.PSObject.Properties.Name -contains 'capturedAt') -or [string]::IsNullOrWhiteSpace("$($Event.capturedAt)")) {
        $Event | Add-Member -NotePropertyName 'capturedAt' -NotePropertyValue (Get-Date).ToString("o") -Force
    }
    if (-not ($Event.PSObject.Properties.Name -contains 'capturedBy')) {
        $tech = "$($script:config.WorkTracking.TechnicianName)".Trim()
        $Event | Add-Member -NotePropertyName 'capturedBy' -NotePropertyValue $tech -Force
    }

    # Serialize onto one line (ConvertTo-Json puts nested objects on multiple
    # lines, so we compact by removing all CR/LF pairs)
    $line = $Event | ConvertTo-Json -Depth 12 -Compress
    $line = $line -replace "[\r\n]+", ' '

    try {
        Add-Content -Path $path -Value $line -Encoding UTF8
        Write-Log "Historian: appended event kind=$($Event.kind) id=$($Event.id)"
        return $Event
    } catch {
        Write-Log "Historian append failed: $($_.Exception.Message)"
        throw
    }
}

function Send-JobToHistorian {
    # Returns $true on success, $false on validation failure.
    param($Job)

    if ($null -eq $Job) { return $false }

    $errs = Test-JobFields -Job $Job
    if (@($errs).Count -gt 0) {
        Write-Log "Send-JobToHistorian: '$($Job.id)' failed validation: $($errs -join '; ')"
        return $false
    }

    $hours = Get-JobHours $Job
    if ($null -eq $hours) { $hours = 0 }

    $label = if ($Job.kind -eq 'workorder') { 'Work order' } else { 'Reactive call' }
    $woLabel = if (-not [string]::IsNullOrWhiteSpace($Job.workOrderNo)) { " · WO $($Job.workOrderNo)" } else { '' }

    $detailLines = @()
    $detailLines += "Window: $($Job.startTime) → $($Job.endTime)  ($($hours.ToString('F2')) h)"
    if (-not [string]::IsNullOrWhiteSpace($Job.workOrderNo)) { $detailLines += "WO#:    $($Job.workOrderNo)" }
    if (-not [string]::IsNullOrWhiteSpace($Job.description)) { $detailLines += "Notes:  $($Job.description)" }
    if (@($Job.parts).Count -gt 0) {
        $detailLines += "Parts used:"
        foreach ($p in @($Job.parts)) {
            $detailLines += "  • $($p.PartNumber)  $($p.Description)  qty=$($p.Quantity)"
        }
    }

    $evt = [PSCustomObject]@{
        source     = 'work_tracking'
        kind       = $Job.kind
        machineId  = "$($Job.machineId)"
        eventTime  = $Job.createdAt
        summary    = "$label — $($Job.machineId) · $($hours.ToString('F2'))h$woLabel"
        detail     = ($detailLines -join "`n")
        payload    = [PSCustomObject]@{
            job = $Job
        }
    }

    try {
        $saved = Add-HistorianEvent -Event $evt
        return $saved.id
    } catch {
        Write-Log "Send-JobToHistorian: append failed for '$($Job.id)': $($_.Exception.Message)"
        return $false
    }
}

function Set-HistorianEventLww {
    # Shared last-write-wins compactor for Historian.jsonl: rewrites the file,
    # dropping every existing line for which $Predicate returns $true and
    # appending $NewLine at the end.  Returns the number of dropped lines.
    # (Save-PmChecklistEvent / Save-BreakMissedEvent / Save-WorksheetEvent all
    # used to carry their own copy of this read/filter/write loop.)
    param([string]$NewLine, [scriptblock]$Predicate)

    $path = Get-HistorianFilePath
    $dir  = Split-Path -Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $kept    = New-Object System.Collections.Generic.List[string]
    $dropped = 0
    if (Test-Path $path) {
        foreach ($line in (Get-Content -Path $path -Encoding UTF8)) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            if (& $Predicate $line) { $dropped++; continue }
            $kept.Add($line) | Out-Null
        }
    }

    $tmp = "$path.tmp"
    try {
        $kept.Add($NewLine) | Out-Null
        $kept | Set-Content -Path $tmp -Encoding UTF8
        Move-Item -Path $tmp -Destination $path -Force
        return $dropped
    } catch {
        if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
        throw
    }
}

function Save-PmChecklistEvent {
    # Idempotent write for a pm.checklist event.  Any prior event with the
    # same (machineId, checklistNo, work date) is dropped from the file,
    # then this event is appended.  Other lines in Historian.jsonl are
    # preserved unchanged.
    param($Event)

    if ($null -eq $Event) { throw "Save-PmChecklistEvent: null event." }

    $path = Get-HistorianFilePath
    $dir  = Split-Path -Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    # Populate envelope fields. capturedAt is always refreshed so the
    # Historian shows when the current version was written.
    if (-not ($Event.PSObject.Properties.Name -contains 'id') -or
        [string]::IsNullOrWhiteSpace("$($Event.id)")) {
        $Event | Add-Member -NotePropertyName 'id' -NotePropertyValue ([guid]::NewGuid().ToString()) -Force
    }
    $Event | Add-Member -NotePropertyName 'capturedAt' -NotePropertyValue (Get-Date).ToString("o") -Force
    $tech = "$($script:config.WorkTracking.TechnicianName)".Trim()
    $Event | Add-Member -NotePropertyName 'capturedBy' -NotePropertyValue $tech -Force

    $machineId   = "$($Event.payload.machineId)"
    $checklistNo = "$($Event.payload.checklistNo)"
    $targetDate  = $null
    try { $targetDate = ([DateTime]$Event.payload.checklistDate).Date } catch { }

    $newLine = $Event | ConvertTo-Json -Depth 12 -Compress
    $newLine = $newLine -replace "[\r\n]+", ' '

    $dropped = Set-HistorianEventLww -NewLine $newLine -Predicate {
        param($line)
        $e = $null
        try { $e = $line | ConvertFrom-Json } catch { }
        if ($null -ne $e -and "$($e.kind)" -eq 'pm.checklist' -and $e.payload) {
            if ("$($e.machineId)" -eq $machineId -and
                "$($e.payload.checklistNo)" -eq $checklistNo) {
                $match = $true
                if ($targetDate) {
                    $evDate = Get-HistorianEventWorkDate -Event $e
                    $match = ($evDate -and $evDate.Date -eq $targetDate)
                }
                if ($match) { return $true }
            }
        }
        return $false
    }

    Write-Log "Historian: saved pm.checklist machine=$machineId no=$checklistNo date=$(if ($targetDate) { $targetDate.ToString('yyyy-MM-dd') } else { '' }) (superseded $dropped prior)"
    return $Event
}

function Save-BreakMissedEvent {
    # Idempotent LWW write for a break.missed event keyed on payload.date.
    # Any prior break.missed event for the same date is compacted out.
    param($Event)

    if ($null -eq $Event) { throw "Save-BreakMissedEvent: null event." }

    $path = Get-HistorianFilePath
    $dir  = Split-Path -Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    if (-not ($Event.PSObject.Properties.Name -contains 'id') -or
        [string]::IsNullOrWhiteSpace("$($Event.id)")) {
        $Event | Add-Member -NotePropertyName 'id' -NotePropertyValue ([guid]::NewGuid().ToString()) -Force
    }
    $Event | Add-Member -NotePropertyName 'capturedAt' -NotePropertyValue (Get-Date).ToString("o") -Force
    $tech = "$($script:config.WorkTracking.TechnicianName)".Trim()
    $Event | Add-Member -NotePropertyName 'capturedBy' -NotePropertyValue $tech -Force

    $targetDate = $null
    try { $targetDate = ([DateTime]$Event.payload.date).Date } catch { }
    if (-not $targetDate) { throw "Save-BreakMissedEvent: event has no usable payload.date." }

    $newLine = $Event | ConvertTo-Json -Depth 12 -Compress
    $newLine = $newLine -replace "[\r\n]+", ' '

    $dropped = Set-HistorianEventLww -NewLine $newLine -Predicate {
        param($line)
        $e = $null
        try { $e = $line | ConvertFrom-Json } catch { }
        if ($null -ne $e -and "$($e.kind)" -eq 'break.missed' -and $e.payload) {
            $evDate = $null
            try { $evDate = ([DateTime]$e.payload.date).Date } catch { }
            if ($evDate -and $evDate -eq $targetDate) { return $true }
        }
        return $false
    }

    Write-Log "Historian: saved break.missed date=$($targetDate.ToString('yyyy-MM-dd')) (superseded $dropped prior)"
    return $Event
}

function Save-WorksheetEvent {
    # Idempotent LWW write for a worksheet event keyed on payload.date.
    # Any prior worksheet event for the same date is compacted out.
    param($Event)

    if ($null -eq $Event) { throw "Save-WorksheetEvent: null event." }

    $path = Get-HistorianFilePath
    $dir  = Split-Path -Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    if (-not ($Event.PSObject.Properties.Name -contains 'id') -or
        [string]::IsNullOrWhiteSpace("$($Event.id)")) {
        $Event | Add-Member -NotePropertyName 'id' -NotePropertyValue ([guid]::NewGuid().ToString()) -Force
    }
    $Event | Add-Member -NotePropertyName 'capturedAt' -NotePropertyValue (Get-Date).ToString("o") -Force
    $tech = "$($script:config.WorkTracking.TechnicianName)".Trim()
    $Event | Add-Member -NotePropertyName 'capturedBy' -NotePropertyValue $tech -Force

    $targetDate = $null
    try { $targetDate = ([DateTime]$Event.payload.date).Date } catch { }
    if (-not $targetDate) { throw "Save-WorksheetEvent: event has no usable payload.date." }

    $newLine = $Event | ConvertTo-Json -Depth 12 -Compress
    $newLine = $newLine -replace "[\r\n]+", ' '

    $dropped = Set-HistorianEventLww -NewLine $newLine -Predicate {
        param($line)
        $e = $null
        try { $e = $line | ConvertFrom-Json } catch { }
        if ($null -ne $e -and "$($e.kind)" -eq 'worksheet' -and $e.payload) {
            $evDate = $null
            try { $evDate = ([DateTime]$e.payload.date).Date } catch { }
            if ($evDate -and $evDate -eq $targetDate) { return $true }
        }
        return $false
    }

    Write-Log "Historian: saved worksheet date=$($targetDate.ToString('yyyy-MM-dd')) (superseded $dropped prior)"
    return $Event
}

function Send-BreakMissedToHistorian {
    # Wraps Save-BreakMissedEvent with a payload builder.  Returns the saved
    # event or $null on failure.
    param([DateTime]$Date, [array]$Missed)

    if ($null -eq $Missed -or @($Missed).Count -eq 0) { return $null }

    $totalScheduled = ($Missed | Measure-Object -Property ScheduledMin -Sum).Sum

    $detailLines = @()
    $detailLines += "Date:     $($Date.ToString('yyyy-MM-dd'))"
    $detailLines += "Missed:   $(@($Missed).Count) of the day's configured breaks"
    $detailLines += ""
    foreach ($m in $Missed) {
        $detailLines += ("  - {0,-20} scheduled {1,3} min" -f $m.Type, $m.ScheduledMin)
    }

    $evt = [PSCustomObject]@{
        source    = 'work_tracking'
        kind      = 'break.missed'
        machineId = 'WORKSHEET'
        eventTime = (Get-Date).ToString("o")
        summary   = "Missed breaks — $($Date.ToString('yyyy-MM-dd')) · $(@($Missed).Count) of the day's configured breaks"
        detail    = ($detailLines -join "`n")
        payload   = [PSCustomObject]@{
            date              = $Date.ToString("yyyy-MM-dd")
            missed            = @($Missed | ForEach-Object {
                [PSCustomObject]@{ type = $_.Type; scheduledMin = [int]$_.ScheduledMin }
            })
            totalScheduledMin = [int]$totalScheduled
        }
    }

    try {
        return Save-BreakMissedEvent -Event $evt
    } catch {
        Write-Log "Send-BreakMissedToHistorian: $($_.Exception.Message)"
        return $null
    }
}

function Send-PmChecklistToHistorian {
    # Writes one event per machine for the given date.  Any prior event for
    # the same machine + checklist number + date is replaced, so a second
    # send corrects the first rather than duplicating it.
    param([DateTime]$Date)

    $written = 0
    $blank   = 0

    foreach ($m in @($script:pmMachines)) {
        if (-not $m.SortDate -or $m.SortDate.Date -ne $Date.Date) { continue }
        if (-not $m.State) { continue }

        $selected = @()
        foreach ($t in @($m.Parsed.Tasks)) {
            $e = $m.State[$t.ItemNo]
            if (-not $e -or -not $e.Selected) { continue }
            $min = if ($null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { [int]$t.EstTimeMin }
            $selected += [PSCustomObject]@{
                ItemNo        = $t.ItemNo
                Component     = $t.Component
                PowerState    = $t.PowerState
                DueDate       = $t.DueDate
                MinSkillLevel = $t.MinSkillLevel
                EstTimeMin    = $t.EstTimeMin
                ActualTimeMin = $min
                Override      = ($null -ne $e.CustomTimeMin)
            }
        }

        if ($selected.Count -eq 0) { $blank++; continue }

        $totalMin = ($selected | Measure-Object -Property ActualTimeMin -Sum).Sum
        $hours    = [Math]::Round($totalMin / 60.0, 2)

        $detailLines = @()
        $detailLines += "Checklist No: $($m.ChecklistNo)"
        $detailLines += "Date:         $($m.ChecklistDate)"
        $detailLines += "Est Open:     $($m.EstOpen) h"
        $detailLines += "Est Today:    $($m.EstDueToday) h"
        $detailLines += "Selected:     $($selected.Count) of $($m.TaskCount) tasks  ($hours h)"
        $detailLines += ""
        foreach ($s in $selected) {
            $flag = if ($s.Override) { '*' } else { ' ' }
            $detailLines += ("  {0} {1,-6} {2,-6} {3,4}min  {4}" -f $flag, $s.ItemNo, $s.PowerState, $s.ActualTimeMin, $s.Component)
        }

        $evt = [PSCustomObject]@{
            source    = 'work_tracking'
            kind      = 'pm.checklist'
            machineId = "$($m.MachineId)"
            eventTime = (Get-Date).ToString("o")
            summary   = "PM Checklist — $($m.MachineId) · $($selected.Count) task$(if ($selected.Count -ne 1) { 's' }) · $($hours.ToString('F2')) h"
            detail    = ($detailLines -join "`n")
            payload   = [PSCustomObject]@{
                machineId     = "$($m.MachineId)"
                checklistNo   = $m.ChecklistNo
                checklistDate = $m.ChecklistDate
                estOpenHours  = $m.EstOpen
                estDueToday   = $m.EstDueToday
                selectedTasks = $selected
                totalHours    = $hours
            }
        }

        try {
            Save-PmChecklistEvent -Event $evt | Out-Null
            $written++
        } catch {
            Write-Log "Send-PmChecklistToHistorian: write failed for $($m.MachineId): $($_.Exception.Message)"
        }
    }

    return [PSCustomObject]@{
        Written = $written
        Blank   = $blank
    }
}

function Send-WorksheetDayToHistorian {
    # Sends one event for the loaded worksheet day.
    # Skips rows still marked NeedsAudit and reports them in the summary.
    param([DateTime]$Date, $Worksheet)

    if ($null -eq $Worksheet -or $null -eq $Worksheet.Rows) { return $null }

    $rows = @($Worksheet.Rows)
    $audit = @($rows | Where-Object { $_.NeedsAudit })

    $sumEst = 0.0; $sumAct = 0.0
    foreach ($r in $rows) {
        $e = 0.0
        [void][double]::TryParse("$($r.EstimatedHrs)", [ref]$e)
        $sumEst += $e
        if ($null -ne $r.ActualTime) { $sumAct += [double]$r.ActualTime }
    }

    $detailLines = @()
    $detailLines += "Date:     $($Worksheet.Date)"
    $detailLines += "Rows:     $($rows.Count)"
    if ($audit.Count -gt 0) {
        $detailLines += "NeedsAudit: $($audit.Count) row(s) — NOT included as sent"
    }
    $detailLines += "Est:      $("{0:F2}" -f $sumEst) h"
    $detailLines += "Actual:   $("{0:F2}" -f $sumAct) h"
    $detailLines += ("Diff:     {0}{1:F2} h" -f $(if (($sumAct - $sumEst) -ge 0) { '+' } else { '' }), ($sumAct - $sumEst))
    $detailLines += ""
    foreach ($r in $rows) {
        $flag = if ($r.NeedsAudit) { 'AUDIT' } else { '     ' }
        $act  = if ($null -ne $r.ActualTime) { ("{0:F2}" -f [double]$r.ActualTime) } else { '  -- ' }
        $detailLines += ("  {0}  {1,-10}  {2,-5} {3,-4}  est {4,-5}  act {5}" -f `
            $flag, $r.WorkOrderNo, $r.Acronym, $r.Equipment, $r.EstimatedHrs, $act)
    }

    $evt = [PSCustomObject]@{
        source    = 'work_tracking'
        kind      = 'worksheet'
        machineId = 'WORKSHEET'
        eventTime = (Get-Date).ToString("o")
        summary   = "Worksheet — $($Date.ToString('yyyy-MM-dd')) · $($rows.Count) rows · est $("{0:F2}" -f $sumEst)h vs actual $("{0:F2}" -f $sumAct)h$(if ($audit.Count -gt 0) { " · $($audit.Count) needs audit" } else { '' })"
        detail    = ($detailLines -join "`n")
        payload   = [PSCustomObject]@{
            date       = $Worksheet.Date
            rowCount   = $rows.Count
            estHours   = [Math]::Round($sumEst, 2)
            actHours   = [Math]::Round($sumAct, 2)
            auditCount = $audit.Count
            rows       = $rows
        }
    }

    try {
        return Save-WorksheetEvent -Event $evt
    } catch {
        Write-Log "Send-WorksheetDayToHistorian: $($_.Exception.Message)"
        return $null
    }
}

function Send-AllReadyJobs {
    # Returns a summary object with Sent/Skipped/Failed counts.

    $jobs = Get-Jobs
    if ($null -eq $jobs) { $jobs = @() }

    $sent = 0; $skipped = 0; $failed = 0
    $skippedReasons = @()

    for ($i = 0; $i -lt $jobs.Count; $i++) {
        $job = $jobs[$i]
        if ($job.sentToHistorian) { continue }

        $errs = Test-JobFields -Job $job
        if (@($errs).Count -gt 0) {
            $skipped++
            $skippedReasons += "$($job.machineId) $($job.startTime): $($errs[0])"
            continue
        }

        $eventId = Send-JobToHistorian -Job $job
        if ($eventId) {
            $jobs[$i].sentToHistorian = $true
            $jobs[$i].sentAt          = (Get-Date).ToString("o")
            $jobs[$i] | Add-Member -NotePropertyName 'historianEventId' -NotePropertyValue $eventId -Force
            $sent++
        } else {
            $failed++
        }
    }

    if ($sent -gt 0) { Save-Jobs -Jobs $jobs | Out-Null }

    return [PSCustomObject]@{
        Sent    = $sent
        Skipped = $skipped
        Failed  = $failed
        Reasons = $skippedReasons
    }
}

function Get-HistorianEvents {
    # Reads the whole JSONL file, tolerates blank/garbled lines.
    # Returns an array of PSCustomObjects sorted newest first.
    $path = Get-HistorianFilePath
    if (-not (Test-Path $path)) { return ,@() }

    $events = @()
    $lineNo = 0
    foreach ($line in (Get-Content -Path $path -Encoding UTF8)) {
        $lineNo++
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        try {
            $events += ($line | ConvertFrom-Json)
        } catch {
            Write-Log "Historian: skipped unparseable line $lineNo"
        }
    }
    return ,@($events | Sort-Object -Property capturedAt -Descending)
}

$script:histEventCache      = $null
$script:histEventCacheStamp = ''

function Get-HistorianEventsCached {
    # Same as Get-HistorianEvents, but re-reads the file only when its
    # length/last-write actually changed.  The Historian tab re-filtered the
    # whole JSONL on EVERY keystroke of the search box and every filter
    # change; with this cache those UI events only re-run the in-memory
    # filter.  Pass -Force after a deliberate refresh.
    param([switch]$Force)

    $path  = Get-HistorianFilePath
    $stamp = ''
    if (Test-Path $path) {
        try {
            $fi = Get-Item -Path $path
            $stamp = "$($fi.Length)|$($fi.LastWriteTimeUtc.Ticks)"
        } catch { }
    }

    if (-not $Force -and $null -ne $script:histEventCache -and $script:histEventCacheStamp -eq $stamp) {
        # Unary comma: `return $array` would enumerate the cache into a fresh
        # array on every call, defeating the point of the cache.
        return ,$script:histEventCache
    }

    $events = Get-HistorianEvents
    $script:histEventCache      = $events
    $script:histEventCacheStamp = $stamp
    return ,$events
}

function ConvertTo-FlatArray {
    param($Source)
    if ($null -eq $Source) { return ,@() }
    $out = New-Object System.Collections.ArrayList
    $stack = New-Object System.Collections.Stack
    $stack.Push($Source)
    while ($stack.Count -gt 0) {
        $x = $stack.Pop()
        if ($null -eq $x) { continue }
        if ($x -is [System.Array] -or $x -is [System.Collections.IList]) {
            for ($i = $x.Count - 1; $i -ge 0; $i--) { $stack.Push($x[$i]) }
        } else {
            [void]$out.Add($x)
        }
    }
    return ,$out.ToArray()
}

function Test-HistorianLayer {
    # Small standalone validation — run manually before trusting the layer.
    # Does NOT touch the real Historian.jsonl; uses a temp file.

    $savedPath = $script:config.WorkTracking.HistorianFile
    $tempFile  = Join-Path ([System.IO.Path]::GetTempPath()) ("hist_test_" + [guid]::NewGuid().ToString() + ".jsonl")
    try {
        $script:config.WorkTracking.HistorianFile = $tempFile

        $e1 = Add-HistorianEvent -Event ([PSCustomObject]@{
            kind = 'job'; machineId = 'DBCS 49'; eventTime = (Get-Date).ToString("o")
            summary = 'Reactive call — DBCS 49 · 0.50h'
        })
        $e2 = Add-HistorianEvent -Event ([PSCustomObject]@{
            kind = 'pm.checklist'; machineId = 'DBCS 49'; eventTime = (Get-Date).ToString("o")
            summary = 'PM Checklist — 3 tasks selected, 1.25h'
        })
        $e3 = Add-HistorianEvent -Event ([PSCustomObject]@{
            kind = 'worksheet'; machineId = 'WORKSHEET'; eventTime = (Get-Date).ToString("o")
            summary = 'Worksheet — 15 rows, est 8.20h vs actual 7.10h'
        })

        $all = Get-HistorianEvents
        $result = [PSCustomObject]@{
            AppendedCount = 3
            ReadCount     = @($all).Count
            Kinds         = @($all | ForEach-Object { $_.kind }) -join ', '
            HasIds        = (@($all | Where-Object { $_.id }) | Measure-Object).Count -eq 3
            HasCapturedAt = (@($all | Where-Object { $_.capturedAt }) | Measure-Object).Count -eq 3
            Path          = $tempFile
        }
        return $result
    } finally {
        $script:config.WorkTracking.HistorianFile = $savedPath
        if (Test-Path $tempFile) { Remove-Item $tempFile -Force -ErrorAction SilentlyContinue }
    }
}

# ============================================================
# Work Tracking — PM Checklist archive + import
# ============================================================

function Get-PmArchiveRoot {
    $rel = $script:config.WorkTracking.PmChecklistsDirectory
    if ([string]::IsNullOrWhiteSpace($rel)) { throw "WorkTracking.PmChecklistsDirectory not set." }
    if ([System.IO.Path]::IsPathRooted($rel)) { return $rel }
    return Join-Path $script:config.RootDirectory $rel
}

function Get-PmArchiveDir {
    # Flat archive: <Root>/Work Tracking/PM Checklists/  (no date subfolder)
    $root = Get-PmArchiveRoot
    if (-not (Test-Path $root)) {
        New-Item -ItemType Directory -Path $root -Force | Out-Null
    }
    return $root
}

function Import-PmChecklist {
    # Parses pasted HTML, archives raw HTML + parsed JSON flat, returns
    # a summary object.  Throws on parse failure.
    param([string]$Html)

    if ([string]::IsNullOrWhiteSpace($Html)) { throw "No HTML provided." }

    # Parse via a temp file (the existing parser is file-based)
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ("pm_import_" + [guid]::NewGuid().ToString() + ".html")
    try {
        [System.IO.File]::WriteAllText($temp, $Html, [System.Text.Encoding]::UTF8)
        $parsed = ConvertFrom-PmChecklist -HtmlPath $temp
    } finally {
        if (Test-Path $temp) { Remove-Item $temp -Force -ErrorAction SilentlyContinue }
    }

    # Determine the checklist date for the filename — prefer parsed, fall
    # back to today if the parse didn't yield a usable value.
    $dateStamp = (Get-Date).ToString("yyyy-MM-dd")
    if (-not [string]::IsNullOrWhiteSpace($parsed.Meta.ChecklistDate)) {
        try { $dateStamp = ([DateTime]$parsed.Meta.ChecklistDate).ToString("yyyy-MM-dd") } catch {}
    }

    $archiveDir = Get-PmArchiveDir   # flat

    # Safe filename components
    $acr = if ($parsed.Meta.Acronym)     { ($parsed.Meta.Acronym     -replace '[^\w]', '') } else { 'UNKNOWN' }
    $mno = if ($parsed.Meta.EquipmentNo) { ($parsed.Meta.EquipmentNo -replace '[^\w]', '') } else { '0' }
    $cn  = if ($parsed.Meta.ChecklistNo) { ($parsed.Meta.ChecklistNo -replace '[^\w]', '') } else { '0' }

    $baseName = "${acr}_${mno}_${cn}_${dateStamp}"

    $htmlPath = Join-Path $archiveDir "$baseName.html"
    $jsonPath = Join-Path $archiveDir "$baseName.json"

    [System.IO.File]::WriteAllText($htmlPath, $Html, [System.Text.Encoding]::UTF8)
    $parsed | ConvertTo-Json -Depth 12 | Set-Content -Path $jsonPath -Encoding UTF8

    Write-Log "Imported PM Checklist: $baseName -> $archiveDir"

    return [PSCustomObject]@{
        MachineId     = "$($parsed.Meta.Acronym) $($parsed.Meta.EquipmentNo)"
        Acronym       = $parsed.Meta.Acronym
        Mno           = $parsed.Meta.EquipmentNo
        ChecklistNo   = $parsed.Meta.ChecklistNo
        ChecklistDate = $parsed.Meta.ChecklistDate
        DateStamp     = $dateStamp
        GeneratedOn   = $parsed.Meta.GeneratedOn
        Skills        = $parsed.Meta.Skills
        EstOpen       = $parsed.Meta.EstOpenHours
        EstDueToday   = $parsed.Meta.EstDueTodayHours
        TaskCount     = @($parsed.Tasks).Count
        HtmlPath      = $htmlPath
        JsonPath      = $jsonPath
        Parsed        = $parsed
    }
}

# ============================================================
# Work Tracking — PM Checklist auto-fetch from eMARS (eCBM)
# ============================================================
#
# The eCBM "print checklist with task details" popup is assembled
# client-side (ECBM_SUBMIT_LIST.js) from several XML endpoints.
# These helpers call the same endpoints directly and build the
# identical canonical { Meta, Tasks } object that the paste parser
# (ConvertFrom-PmChecklist) produces, so the rest of the PM pipeline
# is unchanged.
#
# All calls below are plain GETs and read-only — nothing is ever
# written back to eMARS.  Creating a checklist (when none is open)
# is still done by the technician in eCBM, one click per machine.

function Get-EmarsSetting {
    # Reads one WorkTracking eMARS setting, '' when missing.
    param([string]$Name)
    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    if ($null -eq $cfg) { return '' }
    $wt = $cfg.WorkTracking
    if ($null -eq $wt) { return '' }
    $p = $wt.PSObject.Properties[$Name]
    if ($null -eq $p) { return '' }
    return "$($p.Value)".Trim()
}

function Get-EmarsBaseUrl {
    # eCBM lives under <origin>/pemars.
    $origin = Get-EmarsSetting -Name 'EmarsOrigin'
    if ([string]::IsNullOrWhiteSpace($origin)) { $origin = 'http://emarssu3.eng.usps.gov' }
    return "$($origin.TrimEnd('/'))/pemars"
}

function Invoke-EmarsXmlGet {
    # GETs an eCBM endpoint and parses the ROWSET XML.  Throws a
    # friendly error when the endpoint is unreachable or returns
    # something that isn't XML (sign-in page, error page, ...).
    param(
        [Parameter(Mandatory)][string]$Proc,   # e.g. 'ecbm.ecbm_checklist.getAChecklist'
        [string]$Query,                        # e.g. 'p_machineid=827433&p_site=345'
        [string]$Label = ''
    )

    $base = Get-EmarsBaseUrl
    $url  = "$base/$Proc"
    if (-not [string]::IsNullOrWhiteSpace($Query)) { $url += "?$Query" }
    if ([string]::IsNullOrWhiteSpace($Label)) { $Label = $Proc }

    $content = Invoke-PmHttpGet -Url $url -TimeoutSec 25
    $content = "$content".Trim()

    if ([string]::IsNullOrWhiteSpace($content)) {
        throw "eMARS returned an empty response for $Label."
    }
    if ($content -notmatch '^\s*<\?xml' -and $content -notmatch '^\s*<\s*ROWSET') {
        # HTML error page or redirect — keep it for diagnosis.
        Save-DebugHtml -Html $content -Tag ("emars-" + ($Proc -replace '[^\w]', '_'))
        throw "eMARS endpoint '$Label' did not return XML (response saved to Debug Dumps)."
    }

    $xml = New-Object System.Xml.XmlDocument
    try {
        $xml.LoadXml($content)
    } catch {
        Save-DebugHtml -Html $content -Tag ("emars-" + ($Proc -replace '[^\w]', '_'))
        throw "Could not parse the XML returned by '$Label': $($_.Exception.Message)"
    }
    return $xml
}

function Get-EmarsRows {
    # All ROW elements of a ROWSET document (or element).
    # The unary comma preserves the array for single-row results
    # (otherwise PowerShell unwraps it to the bare element).
    param($Doc)
    if ($null -eq $Doc) { return ,@() }
    return ,@($Doc.SelectNodes('//ROW'))
}

function Get-EmarsElementText {
    # Text of the Nth ELEMENT child of a ROW.  Whitespace text nodes
    # are skipped, mirroring MSXML's default behaviour that
    # ECBM_SUBMIT_LIST.js relies on for its childList[n] indexing.
    param($Row, [int]$Index)
    $i = 0
    foreach ($child in $Row.ChildNodes) {
        if ($child.NodeType -eq [System.Xml.XmlNodeType]::Element) {
            if ($i -eq $Index) { return "$($child.InnerText)".Trim() }
            $i++
        }
    }
    return ''
}

function Get-EmarsFieldNode {
    # Returns the element node for a field: by tag name when one of
    # $Names matches, otherwise by child position ($Index), the same
    # order eCBM's own JS uses.
    param($Row, [string[]]$Names, [int]$Index)
    foreach ($n in $Names) {
        $node = $Row.SelectSingleNode("./$n")
        if ($null -ne $node) { return $node }
    }
    $i = 0
    foreach ($child in $Row.ChildNodes) {
        if ($child.NodeType -eq [System.Xml.XmlNodeType]::Element) {
            if ($i -eq $Index) { return $child }
            $i++
        }
    }
    return $null
}

function Get-EmarsField {
    # Text of a field (see Get-EmarsFieldNode).
    param($Row, [string[]]$Names, [int]$Index)
    $node = Get-EmarsFieldNode -Row $Row -Names $Names -Index $Index
    if ($null -eq $node) { return '' }
    return "$($node.InnerText)".Trim()
}

function Get-EmarsMachineList {
    # ecbm.ecbm_report_j.getAllChecklists -> machines for site+acronym.
    # Returns PSCustomObjects {Ptr,No,Acronym,ClassCode,SiteName}.
    # Several subsite values are tried because not every site uses '01'.
    param([string]$Acronym)

    $site = Get-EmarsSetting -Name 'EmarsSite'
    if ([string]::IsNullOrWhiteSpace($site)) {
        throw "eMARS Site ID is not configured. Set it under Settings -> Work Tracking."
    }

    $subsites = @()
    $ss = Get-EmarsSetting -Name 'EmarsSubsite'
    if (-not [string]::IsNullOrWhiteSpace($ss)) { $subsites += $ss }
    foreach ($extra in @('01', '1', '00', '0')) {
        if ($subsites -notcontains $extra) { $subsites += $extra }
    }

    $lastError = $null
    foreach ($candidate in $subsites) {
        try {
            $xml = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_report_j.getAllChecklists' `
                -Query "pSiteID=$site&pSubsiteID=$candidate&pAcronym=$Acronym" `
                -Label "getAllChecklists($Acronym, subsite $candidate)"
            $rows = Get-EmarsRows -Doc $xml
            if ($rows.Count -eq 0) { continue }

            $machines = @()
            foreach ($r in $rows) {
                $ptr      = Get-EmarsField -Row $r -Names @('machineid', 'MACHINEID', 'PTR') -Index 0
                $no       = Get-EmarsField -Row $r -Names @('machineno', 'MACHINENO', 'NO') -Index 1
                $acr      = Get-EmarsField -Row $r -Names @('machinetype', 'MACHINETYPE', 'ACRONYM') -Index 2
                $cls      = Get-EmarsField -Row $r -Names @('classcode', 'CLASSCODE') -Index 3
                $siteName = Get-EmarsField -Row $r -Names @('sitename', 'SITENAME') -Index 4
                if ([string]::IsNullOrWhiteSpace($ptr)) { continue }
                $machines += [PSCustomObject]@{
                    Ptr       = $ptr
                    No        = $no
                    Acronym   = $acr
                    ClassCode = $cls
                    SiteName  = $siteName
                }
            }
            if ($machines.Count -gt 0) { return $machines }
        } catch {
            $lastError = $_.Exception.Message
            Write-Log "Get-EmarsMachineList: subsite $candidate failed — $lastError"
        }
    }
    throw "Could not load the machine list for acronym '$Acronym'. $lastError"
}

function Get-EmarsUserList {
    param([string]$SiteId = '')

    if ([string]::IsNullOrWhiteSpace($SiteId)) { $SiteId = Get-EmarsSetting -Name 'EmarsSite' }
    if ([string]::IsNullOrWhiteSpace($SiteId)) { throw "eMARS Site ID is not set." }

    # Preferred path: ask eMARS.  This endpoint is a placeholder — if it
    # 404s or returns HTML, we fall back to EmarsUsers.csv (below).
    $users = @()
    try {
        $xml = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_user.getUsers' `
            -Query "p_site=$SiteId" `
            -Label "getUsers(site $SiteId)"
        foreach ($row in (Get-EmarsRows -Doc $xml)) {
            $userId = Get-EmarsField -Row $row -Names @('USERID','USER_ID','P_USER') -Index 0
            $name   = Get-EmarsField -Row $row -Names @('USERNAME','FULLNAME','NAME') -Index 1
            if ([string]::IsNullOrWhiteSpace($userId)) { continue }
            $users += [PSCustomObject]@{
                UserId = $userId
                Name   = if ($name) { $name } else { $userId }
            }
        }
        if ($users.Count -gt 0) { return ,$users }
    } catch {
        Write-Log "Get-EmarsUserList: eMARS endpoint failed — $($_.Exception.Message); trying CSV fallback."
    }

    # Fallback path: Dropdown CSVs\EmarsUsers.csv with header
    #   Site ID,User ID,Full Name
    $cfg = if ($global:PMConfig) { $global:PMConfig } else { $script:config }
    if ($cfg) {
        $csvPath = Join-Path $cfg.DropdownCsvsDirectory 'EmarsUsers.csv'
        if (Test-Path $csvPath) {
            try {
                $rows = Import-Csv -Path $csvPath
                foreach ($r in @($rows | Where-Object { "$($_.'Site ID')" -eq $SiteId })) {
                    $uid = "$($r.'User ID')".Trim()
                    if ([string]::IsNullOrWhiteSpace($uid)) { continue }
                    $users += [PSCustomObject]@{
                        UserId = $uid
                        Name   = if ("$($r.'Full Name')".Trim()) { "$($r.'Full Name')".Trim() } else { $uid }
                    }
                }
                if ($users.Count -gt 0) {
                    Write-Log "Get-EmarsUserList: loaded $($users.Count) user(s) from EmarsUsers.csv for site $SiteId."
                } else {
                    Write-Log "Get-EmarsUserList: EmarsUsers.csv has no rows for site $SiteId."
                }
            } catch {
                Write-Log "Get-EmarsUserList: EmarsUsers.csv read failed — $($_.Exception.Message)"
            }
        }
    }
    return ,$users
}

function Get-EmarsOpenChecklist {
    # ecbm.ecbm_checklist.getOpenlist -> the machine's open checklist.
    # Row children (per ECBM_SUBMIT_LIST.js): [0]=trackno, [4]=open_yn,
    # [7]=created date.  Returns $null when no checklist is open.
    # Tries a few p_facid values because the WHEP facility id is not
    # always the same as the site id.
    param([string]$MachinePtr, [string]$Acronym, [string]$ClassCode)

    $site = Get-EmarsSetting -Name 'EmarsSite'
    $fac  = Get-EmarsSetting -Name 'EmarsFacId'
    if ([string]::IsNullOrWhiteSpace($fac)) { $fac = $site }

    $queries = @()
    $queries += "p_machine_id=$MachinePtr&p_site=$site&p_facid=$fac"
    if ($fac -ne $site) { $queries += "p_machine_id=$MachinePtr&p_site=$site&p_facid=$site" }
    $queries += "p_machine_id=$MachinePtr&p_site=$site"

    $lastError = $null
    foreach ($q in $queries) {
        try {
            $xml  = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getOpenlist' -Query $q -Label "getOpenlist($MachinePtr)"
            $rows = Get-EmarsRows -Doc $xml
            if ($rows.Count -eq 0) { return $null }

            $r       = $rows[0]
            $trackno = Get-EmarsField -Row $r -Names @('TRACKNO', 'LISTNO', 'CHECKLIST_NO') -Index 0
            $openYn  = Get-EmarsField -Row $r -Names @('OPEN_YN', 'OPENYN') -Index 4
            $created = Get-EmarsField -Row $r -Names @('DATE_CREATED', 'CREATED', 'REQUEST_DATE', 'CHKLST_DATE') -Index 7

            if ([string]::IsNullOrWhiteSpace($trackno)) { return $null }
            if ($openYn -eq '0') { return $null }   # row exists but checklist is closed

            return [PSCustomObject]@{
                TrackNo     = $trackno
                OpenYn      = $openYn
                CreatedDate = $created
            }
        } catch {
            $lastError = $_.Exception.Message
            Write-Log "Get-EmarsOpenChecklist: query '$q' failed — $lastError"
        }
    }
    throw "Could not query open checklists for machine $MachinePtr. $lastError"
}

function Get-EmarsMachineDesc {
    # ecbm.ECBM_CHECKLIST.getMachineDesc -> plain-text equipment name.
    param([string]$MachinePtr, [string]$Acronym, [string]$ClassCode)

    $site = Get-EmarsSetting -Name 'EmarsSite'
    $url  = "$(Get-EmarsBaseUrl)/ecbm.ECBM_CHECKLIST.getMachineDesc" +
            "?p_machineid=$MachinePtr&p_siteid=$site&p_acronym=$Acronym&p_classcode=$ClassCode"
    $content = Invoke-PmHttpGet -Url $url -TimeoutSec 25

    $desc = "$content".Trim()
    $desc = $desc -replace '(?s)<[^>]+>', ' '          # may come back as an HTML fragment
    $desc = [System.Net.WebUtility]::HtmlDecode($desc)
    $desc = ($desc -replace '\s+', ' ').Trim()
    return $desc
}

function Get-EmarsWoColIndex {
    # Column index for the first header that matches one of $Names.
    # Matching is tolerant — exact, then case-insensitive, then
    # "normalized contains" (ignores spaces/punctuation) — so header
    # variations like 'Dt Due', 'DT DUE', 'Due Date', 'Due' all resolve.
    # Without this, a header rename silently disabled the date-window
    # filter and the lookup returned work orders outside the criteria.
    param($Idx, [string[]]$Names)
    if ($null -eq $Idx -or $Idx.Count -eq 0) { return -1 }
    $keys = @($Idx.Keys)

    foreach ($n in $Names) {
        if ($Idx.ContainsKey($n)) { return [int]$Idx[$n] }
    }
    foreach ($n in $Names) {
        foreach ($k in $keys) {
            if ([string]::Equals("$k", $n, [System.StringComparison]::OrdinalIgnoreCase)) { return [int]$Idx[$k] }
        }
    }
    foreach ($n in $Names) {
        $nn = ("$n" -replace '[^A-Za-z0-9]', '').ToUpper()
        if (-not $nn) { continue }
        foreach ($k in $keys) {
            $kk = ("$k" -replace '[^A-Za-z0-9]', '').ToUpper()
            if ($kk -eq $nn -or $kk.Contains($nn)) { return [int]$Idx[$k] }
        }
    }
    return -1
}

function ConvertFrom-EmarsWoSearchResponse {
    # Parses the em_work_pkg.em_getWOData response: an applet-<param> page
    # where each grid row is <param name="rowNtext" value="..."> with
    # delimiter-separated cells, colheadertext carries the column names,
    # and cell 14 (0-indexed) is the 18-char Oracle ROWID used by
    # em_getWO?p_rowid= for the full record.
    param(
        [string]$Content,
        [string]$SiteId,
        [string]$Tag = 'search',
        [string]$FilterMode = 'Due',
        [DateTime]$WindowFrom = [DateTime]::MinValue,
        [DateTime]$WindowTo   = [DateTime]::MinValue,
        [int]$MaxRows = 0
    )

    if ([string]::IsNullOrWhiteSpace($Content)) { return ,@() }
    $Content = "$Content".Trim()

    $paramMatches = [regex]::Matches(
        $Content,
        '(?is)<param\b[^>]*?\bname\s*=\s*["''](?<name>[^"'']+)["''][^>]*?\bvalue\s*=\s*["''](?<val>[^"'']*)["'']'
    )
    if ($paramMatches.Count -eq 0) {
        Write-Log "ConvertFrom-EmarsWoSearchResponse[$Tag]: no <param> elements ($($Content.Length) bytes)"
        Save-DebugHtml -Html $Content -Tag "WoSearch_$Tag" | Out-Null
        return ,@()
    }

    $rowParams = @{}
    $headers   = @()
    $keyParams = @{}
    foreach ($m in $paramMatches) {
        $pname = $m.Groups['name'].Value.Trim()
        $pval  = [System.Net.WebUtility]::HtmlDecode($m.Groups['val'].Value)
        if ($pname -match '^row(\d+)text$') {
            $rowParams[[int]$matches[1]] = $pval
        } elseif ($pname -ieq 'colheadertext') {
            $headers = @($pval -split ',' | ForEach-Object { $_.Trim() })
        } else {
            $keyParams[$pname] = $pval
        }
    }
    if ($rowParams.Count -eq 0) { return ,@() }

    $headerCount = $headers.Count
    $sortedKeys  = @($rowParams.Keys | Sort-Object { [int]$_ })

    # ---- Delimiter detection ----
    $separator = $null
    foreach ($sk in (@($sortedKeys | Select-Object -First 10))) {
        $rawTest = "$($rowParams[$sk])"
        foreach ($sep in @(',', '|', ';', '~', "`t")) {
            if (@($rawTest -split [regex]::Escape($sep)).Count -ge $headerCount) { $separator = $sep; break }
        }
        if ($separator) { break }
    }
    if (-not $separator) { $separator = ',' }

    # ---- Column index map (tolerant aliases: eMARS header spellings vary) ----
    $idx = @{}
    for ($i = 0; $i -lt $headerCount; $i++) { $idx[$headers[$i]] = $i }
    $colReg    = Get-EmarsWoColIndex $idx @('Reg No','RegNo','Register','Reg')
    $colWoNo   = Get-EmarsWoColIndex $idx @('WO No','WONo','WO Number','WO#','Wo')
    $colWC     = Get-EmarsWoColIndex $idx @('WC','Work Code')
    $colAcro   = Get-EmarsWoColIndex $idx @('Acronym','Acr')
    $colCC     = Get-EmarsWoColIndex $idx @('CC','Class Code')
    $colEquip  = Get-EmarsWoColIndex $idx @('Equip No','Equip','Equipment','EquipNo')
    $colStts   = Get-EmarsWoColIndex $idx @('Stts','Status','St')
    $colCrew   = Get-EmarsWoColIndex $idx @('Crew','Crew ID')
    $colIssued = Get-EmarsWoColIndex $idx @('Dt Issued','Date Issued','Issued','Issued Date','Dt Iss')
    $colDue    = Get-EmarsWoColIndex $idx @('Dt Due','Due Date','Due','Due Dt')
    $colDesc   = Get-EmarsWoColIndex $idx @('WO Description','Description','Desc')

    $filterCol = -1
    if ($FilterMode -eq 'Due')    { $filterCol = $colDue }
    if ($FilterMode -eq 'Issued') { $filterCol = $colIssued }
    $applyFilter = ($filterCol -ge 0 -and $WindowFrom -ne [DateTime]::MinValue -and $WindowTo -ne [DateTime]::MinValue)
    $winFrom = $WindowFrom.Date
    $winTo   = $WindowTo.Date
    Write-Log "ConvertFrom-EmarsWoSearchResponse[$Tag]: headers=$headerCount wo=$colWoNo reg=$colReg acr=$colAcro equip=$colEquip due=$colDue issued=$colIssued; filterMode=$FilterMode applyFilter=$applyFilter"
    if ($WindowFrom -ne [DateTime]::MinValue -and -not $applyFilter) {
        Write-Log "  WARNING: date window requested but the '$FilterMode' date column was not found — rows cannot be date-filtered. Headers: $($headers -join ' | ')"
    }

    # ---- Parse loop ----
    $out = @()
    $total = $sortedKeys.Count
    $processed = 0
    $preFiltered = 0

    foreach ($rowIdx in $sortedKeys) {
        $processed++
        if (($processed % 50000) -eq 0) {
            Write-Log "ConvertFrom-EmarsWoSearchResponse[$Tag]: processed $processed / $total, kept $($out.Count)"
        }

        $raw = "$($rowParams[$rowIdx])"
        $cells = @($raw -split [regex]::Escape($separator))
        if ($cells.Count -lt 3) { continue }

        # Fast date filter while parsing (the full grid can be 140K+ rows).
        if ($applyFilter -and $filterCol -lt $cells.Count) {
            $dtStr = "$($cells[$filterCol])".Trim()
            if ($dtStr.Length -lt 6) { $preFiltered++; continue }
            $dt = $dtStr -as [DateTime]
            if ($null -eq $dt) { $preFiltered++; continue }
            if ($dt.Date -lt $winFrom -or $dt.Date -gt $winTo) { $preFiltered++; continue }
        }

        # WoPtr: cell 14 (0-indexed) = 18-char Oracle ROWID; fall back to
        # scanning the hidden tail cells (11..N).
        $woPtr = ''
        if ($cells.Count -ge 15) {
            $c14 = "$($cells[14])".Trim()
            if ($c14 -match '^[A-Za-z0-9+/=]{10,}$') { $woPtr = $c14 }
        }
        if (-not $woPtr -and $cells.Count -gt 11) {
            for ($i = $cells.Count - 1; $i -ge 11; $i--) {
                $cv = "$($cells[$i])".Trim()
                if ($cv -match '^[A-Za-z0-9+/=]{15,}$') { $woPtr = $cv; break }
            }
        }

        $out += [PSCustomObject]@{
            WoPtr       = $woPtr
            RegisterNo  = if ($colReg    -ge 0 -and $colReg    -lt $cells.Count) { "$($cells[$colReg])".Trim()    } else { '' }
            WorkOrderNo = if ($colWoNo   -ge 0 -and $colWoNo   -lt $cells.Count) { "$($cells[$colWoNo])".Trim()   } else { '' }
            WorkCode    = if ($colWC     -ge 0 -and $colWC     -lt $cells.Count) { "$($cells[$colWC])".Trim()     } else { '' }
            Acronym     = if ($colAcro   -ge 0 -and $colAcro   -lt $cells.Count) { "$($cells[$colAcro])".Trim()   } else { '' }
            ClassCode   = if ($colCC     -ge 0 -and $colCC     -lt $cells.Count) { "$($cells[$colCC])".Trim()     } else { '' }
            Equipment   = if ($colEquip  -ge 0 -and $colEquip  -lt $cells.Count) { "$($cells[$colEquip])".Trim()  } else { '' }
            Status      = if ($colStts   -ge 0 -and $colStts   -lt $cells.Count) { "$($cells[$colStts])".Trim()   } else { '' }
            Crew        = if ($colCrew   -ge 0 -and $colCrew   -lt $cells.Count) { "$($cells[$colCrew])".Trim()   } else { '' }
            DateIssued  = if ($colIssued -ge 0 -and $colIssued -lt $cells.Count) { "$($cells[$colIssued])".Trim() } else { '' }
            DueDate     = if ($colDue    -ge 0 -and $colDue    -lt $cells.Count) { "$($cells[$colDue])".Trim()    } else { '' }
            Description = if ($colDesc   -ge 0 -and $colDesc   -lt $cells.Count) { "$($cells[$colDesc])".Trim()   } else { '' }
            SiteId      = $SiteId
            RawCells    = $cells
        }

        if ($MaxRows -gt 0 -and $out.Count -ge $MaxRows) {
            Write-Log "ConvertFrom-EmarsWoSearchResponse[$Tag]: MaxRows ($MaxRows) reached"
            break
        }
    }

    Write-Log "ConvertFrom-EmarsWoSearchResponse[$Tag]: kept $($out.Count) / $processed (dropped $preFiltered by date filter)"
    return $out
}

function Get-EmarsWorkOrders {
    # Searches em_getWOData for one status and optional register / WO number.
    # Date-window and machine filters are applied client-side.
    param(
        [string]$SiteId,
        [string[]]$Status = @('E'),
        [string]$Register = '',
        [string]$WONo = '',
        [string]$FilterMode = 'Due',
        [DateTime]$WindowFrom = [DateTime]::MinValue,
        [DateTime]$WindowTo   = [DateTime]::MinValue,
        [int]$MaxRows = 3000
    )

    $site = "$SiteId".Trim()
    if ([string]::IsNullOrWhiteSpace($site)) { $site = Get-EmarsSetting -Name 'EmarsSite' }
    if ([string]::IsNullOrWhiteSpace($site)) {
        throw "eMARS Site ID is not configured. Set it under Settings -> Work Tracking."
    }

    $out = @()
    $seen = @{}
    foreach ($st in $Status) {
        $q = "pSite=$site&pWOStatus=$st&pRegNo=$Register&pWONo=$WONo"
        $content = Invoke-PmHttpGet -Url "$(Get-EmarsBaseUrl)/em_work_pkg.em_getWOData?$q" -TimeoutSec 90
        foreach ($wo in @(ConvertFrom-EmarsWoSearchResponse -Content $content -SiteId $site -Tag "ui_${st}" -FilterMode $FilterMode -WindowFrom $WindowFrom -WindowTo $WindowTo -MaxRows $MaxRows)) {
            if ([string]::IsNullOrWhiteSpace($wo.WorkOrderNo)) { continue }
            if ($seen.ContainsKey($wo.WorkOrderNo)) { continue }
            $seen[$wo.WorkOrderNo] = $true
            $out += $wo
            if ($MaxRows -gt 0 -and $out.Count -ge $MaxRows) { break }
        }
        if ($MaxRows -gt 0 -and $out.Count -ge $MaxRows) { break }
    }
    return $out
}

function Get-EmarsWoDetailFields {
    # em_getWO?p_rowid=<ROWID>&pSiteID=<site> -> XML ROWSET.  Every element
    # child of the ROW is a form field (lowercased widget name).
    # Returns a hashtable name -> value, or $null when there is no pointer.
    param([string]$WoPtr, [string]$SiteId, [string]$WoNo = '')

    if ([string]::IsNullOrWhiteSpace($WoPtr)) { return $null }

    $site = "$SiteId".Trim()
    if ([string]::IsNullOrWhiteSpace($site)) { $site = Get-EmarsSetting -Name 'EmarsSite' }

    $rowid = [uri]::EscapeDataString("$WoPtr".Trim())
    $xml = Invoke-EmarsXmlGet -Proc 'em_work_pkg.em_getWO' -Query "p_rowid=$rowid&pSiteID=$site" -Label "Work order $(if ($WoNo) { $WoNo } else { 'detail' })"
    $rows = Get-EmarsRows -Doc $xml
    if ($rows.Count -eq 0) { throw "No record returned for this work order." }

    $fields = @{}
    foreach ($child in $rows[0].ChildNodes) {
        if ($child.NodeType -eq [System.Xml.XmlNodeType]::Element) {
            $fields[$child.Name.ToLower()] = "$($child.InnerText)".Trim()
        }
    }
    return $fields
}

function Show-EmarsWoDetailDialog {
    # Read-only field grid for one work order's em_getWO record.
    param($WoRow, $Fields)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Work Order $($WoRow.WorkOrderNo) — Details"
    $form.Size = New-Object System.Drawing.Size(560, 620)
    $form.MinimumSize = New-Object System.Drawing.Size(480, 420)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock = 'Fill'
    Set-ListViewStyle -ListView $lv
    $lv.Columns.Add("Field", 210) | Out-Null
    $lv.Columns.Add("Value", 320) | Out-Null
    $lv.FullRowSelect = $true
    $form.Controls.Add($lv)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $closeBtn = New-Object System.Windows.Forms.Button
    $closeBtn.Text = "Close"
    $closeBtn.Size = New-Object System.Drawing.Size(100, 32)
    $closeBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $closeBtn.FlatAppearance.BorderSize = 0
    $closeBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $closeBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $closeBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $closeBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $closeBtn.Location = New-Object System.Drawing.Point(12, 10)
    $closeBtn.Add_Click({ $form.Close() })
    $btnBar.Controls.Add($closeBtn)

    # Field order mirrors the form: identity first, then logistics, then audit.
    $order = @('wo_no','reg_no','subsite_id','standing_flag','wo_status','acronym','equip_no','class_code',
               'wo_desc','work_code','priority_code','crew_id','dept_code','project_id','whep_fac_id',
               'date_issued','date_due','date_closed','est_hours','hours_to_date','wo_comment',
               'past_due_reason_code','modification_no','react_id','cm_active',
               'create_user','create_date','mod_user','mod_date','wo_ptr')
    $seen = @{}
    foreach ($key in $order) {
        if ($Fields.ContainsKey($key)) { $seen[$key] = $true }
    }
    foreach ($key in (@($Fields.Keys | Sort-Object))) {
        if (-not $seen.ContainsKey($key)) { $order += $key; $seen[$key] = $true }
    }
    foreach ($key in $order) {
        if (-not $Fields.ContainsKey($key)) { continue }
        $it = New-Object System.Windows.Forms.ListViewItem($key)
        $it.SubItems.Add("$($Fields[$key])") | Out-Null
        $lv.Items.Add($it) | Out-Null
    }

    $form.ShowDialog() | Out-Null
}

function Add-EmarsWoToJobLog {
    # Opens the job editor pre-filled from an eMARS work order, saves the
    # job into Jobs.json, and syncs today's weekly worksheet so the WO
    # shows up on the daily worksheet tab.  Returns $true on save.
    param($WoRow, $DetailFields)

    $machineId = "$($WoRow.Acronym) $($WoRow.Equipment)"
    if ($DetailFields) {
        if (-not [string]::IsNullOrWhiteSpace("$($DetailFields['acronym'])")) {
            $machineId = "$($DetailFields['acronym']) $($DetailFields['equip_no'])"
        }
    }
    $canon = Format-MachineId "$machineId"
    $machineId = if ($canon) { $canon.Canonical } else { "$machineId".Trim() }

    $job = New-JobObject -Kind 'workorder'
    $job.machineId   = $machineId
    $job.workOrderNo = "$($WoRow.WorkOrderNo)"
    if ($DetailFields -and -not [string]::IsNullOrWhiteSpace("$($DetailFields['wo_no'])")) {
        $job.workOrderNo = "$($DetailFields['wo_no'])"
    }
    $desc = "$($WoRow.Description)"
    if ($DetailFields -and -not [string]::IsNullOrWhiteSpace("$($DetailFields['wo_desc'])")) {
        $desc = "$($DetailFields['wo_desc'])"
    }
    $job.description = $desc

    $result = Show-JobEditor -Job $job -Kind 'workorder'
    if ($null -eq $result -or $result.Action -ne 'save') { return $false }
    $newJob = $result.Job

    # Duplicate guard: same WO# already logged for today?
    $today = (Get-Date).Date
    $existingJobs = Get-Jobs
    if ($null -eq $existingJobs) { $existingJobs = @() }
    foreach ($j in @($existingJobs)) {
        if ([string]::IsNullOrWhiteSpace("$($newJob.workOrderNo)")) { continue }
        if ("$($j.workOrderNo)" -ne "$($newJob.workOrderNo)") { continue }
        $jd = $null
        if ($j.createdAt) { try { $jd = ([DateTime]$j.createdAt).Date } catch { } }
        if ($jd -and $jd -eq $today) {
            [System.Windows.Forms.MessageBox]::Show(
                "Work order $($newJob.workOrderNo) is already in the job log for today.",
                "Work Order Lookup", "OK", "Information")
            return $false
        }
    }

    $jobs = Get-Jobs
    if ($null -eq $jobs) { $jobs = @() }
    $jobs += $newJob
    Save-Jobs -Jobs $jobs | Out-Null
    Refresh-JobLogList
    Refresh-WorkBudget

    # Land it on the daily worksheet tab too (via the normal sync path).
    try {
        $ws = Get-WeeklyWorksheet -Date $today
        if ($null -ne $ws -and $ws.Rows) {
            Sync-WorksheetJobHours -Worksheet $ws -Date $today
            Save-WeeklyWorksheet -Date $today -Worksheet $ws | Out-Null
            $script:wsWorksheet = $ws
            if ($script:wsDatePicker) { $script:wsDatePicker.Value = $today }
            Refresh-WeeklyWorksheetList
            Write-Log "Work Order Lookup: WO $($newJob.workOrderNo) synced to today's worksheet."
        }
    } catch {
        Write-Log "Work Order Lookup: worksheet sync failed: $($_.Exception.Message)"
    }
    return $true
}

function Show-WorkOrderLookupDialog {
    # Actions-tab entry point: search eMARS work orders and add one to the
    # job log + daily worksheet.
    if ([string]::IsNullOrWhiteSpace((Get-EmarsSetting -Name 'EmarsSite'))) {
        [System.Windows.Forms.MessageBox]::Show(
            "eMARS Site ID is not configured.`r`n`r`nSet it under Settings -> Work Tracking, then save.",
            "Work Order Lookup", "OK", "Information")
        return
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Look Up Work Orders (eMARS)"
    $form.Size = New-Object System.Drawing.Size(1000, 640)
    $form.MinimumSize = New-Object System.Drawing.Size(820, 520)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # --- top bar -------------------------------------------------------
    $topBar = New-Object System.Windows.Forms.Panel
    $topBar.Dock = 'Top'
    $topBar.Height = 128
    $topBar.BackColor = [System.Drawing.Color]::White
    $topBar.Padding = New-Object System.Windows.Forms.Padding(12, 10, 12, 0)
    # Added to the form LAST (after Fill + Bottom) — see the note in
    # Show-PmFetchEmarsDialog: a Top panel added first gets overlapped
    # by the Fill control and its contents become invisible.

    $lblFrom = New-Object System.Windows.Forms.Label
    $lblFrom.Text = "From:"; $lblFrom.Location = New-Object System.Drawing.Point(12, 16); $lblFrom.Size = New-Object System.Drawing.Size(36, 24); $lblFrom.TextAlign = 'MiddleLeft'
    $topBar.Controls.Add($lblFrom)

    $dtpFrom = New-Object System.Windows.Forms.DateTimePicker
    $dtpFrom.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
    $dtpFrom.Value = (Get-Date).Date.AddDays(-7)
    $dtpFrom.Location = New-Object System.Drawing.Point(50, 16)
    $dtpFrom.Size = New-Object System.Drawing.Size(110, 24)
    $topBar.Controls.Add($dtpFrom)

    $lblTo = New-Object System.Windows.Forms.Label
    $lblTo.Text = "To:"; $lblTo.Location = New-Object System.Drawing.Point(170, 16); $lblTo.Size = New-Object System.Drawing.Size(26, 24); $lblTo.TextAlign = 'MiddleLeft'
    $topBar.Controls.Add($lblTo)

    $dtpTo = New-Object System.Windows.Forms.DateTimePicker
    $dtpTo.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
    $dtpTo.Value = (Get-Date).Date
    $dtpTo.Location = New-Object System.Drawing.Point(200, 16)
    $dtpTo.Size = New-Object System.Drawing.Size(110, 24)
    $topBar.Controls.Add($dtpTo)

    $lblFilter = New-Object System.Windows.Forms.Label
    $lblFilter.Text = "Filter by:"; $lblFilter.Location = New-Object System.Drawing.Point(322, 16); $lblFilter.Size = New-Object System.Drawing.Size(52, 24); $lblFilter.TextAlign = 'MiddleLeft'
    $topBar.Controls.Add($lblFilter)

    $cmbFilter = New-Object System.Windows.Forms.ComboBox
    $cmbFilter.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbFilter.Items.AddRange(@('Due','Issued'))
    $cmbFilter.SelectedIndex = 0
    $cmbFilter.Location = New-Object System.Drawing.Point(376, 16)
    $cmbFilter.Size = New-Object System.Drawing.Size(90, 24)
    $topBar.Controls.Add($cmbFilter)

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = "Status:"; $lblStatus.Location = New-Object System.Drawing.Point(476, 16); $lblStatus.Size = New-Object System.Drawing.Size(44, 24); $lblStatus.TextAlign = 'MiddleLeft'
    $topBar.Controls.Add($lblStatus)

    $cmbStatus = New-Object System.Windows.Forms.ComboBox
    $cmbStatus.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbStatus.Items.AddRange(@('E','C','O','W','L'))
    $cmbStatus.SelectedIndex = 0
    $cmbStatus.Location = New-Object System.Drawing.Point(522, 16)
    $cmbStatus.Size = New-Object System.Drawing.Size(70, 24)
    $topBar.Controls.Add($cmbStatus)

    $lblReg = New-Object System.Windows.Forms.Label
    $lblReg.Text = "Register:"; $lblReg.Location = New-Object System.Drawing.Point(12, 48); $lblReg.Size = New-Object System.Drawing.Size(52, 24); $lblReg.TextAlign = 'MiddleLeft'
    $topBar.Controls.Add($lblReg)

    $txtReg = New-Object System.Windows.Forms.TextBox
    $txtReg.Location = New-Object System.Drawing.Point(66, 48)
    $txtReg.Size = New-Object System.Drawing.Size(80, 24)
    $topBar.Controls.Add($txtReg)

    $lblWo = New-Object System.Windows.Forms.Label
    $lblWo.Text = "WO #:"; $lblWo.Location = New-Object System.Drawing.Point(156, 48); $lblWo.Size = New-Object System.Drawing.Size(38, 24); $lblWo.TextAlign = 'MiddleLeft'
    $topBar.Controls.Add($lblWo)

    $txtWo = New-Object System.Windows.Forms.TextBox
    $txtWo.Location = New-Object System.Drawing.Point(196, 48)
    $txtWo.Size = New-Object System.Drawing.Size(80, 24)
    $topBar.Controls.Add($txtWo)

    $lblMach = New-Object System.Windows.Forms.Label
    $lblMach.Text = "Machine:"; $lblMach.Location = New-Object System.Drawing.Point(286, 48); $lblMach.Size = New-Object System.Drawing.Size(54, 24); $lblMach.TextAlign = 'MiddleLeft'
    $topBar.Controls.Add($lblMach)

    $txtMach = New-Object System.Windows.Forms.TextBox
    $txtMach.Location = New-Object System.Drawing.Point(342, 48)
    $txtMach.Size = New-Object System.Drawing.Size(140, 24)
    $topBar.Controls.Add($txtMach)

    $searchBtn = New-Object System.Windows.Forms.Button
    $searchBtn.Text = "Search"
    $searchBtn.Location = New-Object System.Drawing.Point(522, 46)
    $searchBtn.Size = New-Object System.Drawing.Size(110, 28)
    $searchBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $searchBtn.FlatAppearance.BorderSize = 0
    $searchBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $searchBtn.ForeColor = [System.Drawing.Color]::White
    $searchBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $searchBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $topBar.Controls.Add($searchBtn)

    $statusLabel = New-Object System.Windows.Forms.Label
    $statusLabel.Text = "Leave Register and WO # blank to search everything, then narrow with the date window and machine filter."
    $statusLabel.Location = New-Object System.Drawing.Point(12, 82)
    $statusLabel.Size = New-Object System.Drawing.Size(960, 24)
    $statusLabel.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    $topBar.Controls.Add($statusLabel)

    # --- results grid ---------------------------------------------------
    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock = 'Fill'
    Set-ListViewStyle -ListView $lv
    $lv.Columns.Add("WO No", 70)     | Out-Null
    $lv.Columns.Add("Reg", 60)       | Out-Null
    $lv.Columns.Add("Acronym", 90)   | Out-Null
    $lv.Columns.Add("Equip", 80)     | Out-Null
    $lv.Columns.Add("Stts", 50)      | Out-Null
    $lv.Columns.Add("Crew", 60)      | Out-Null
    $lv.Columns.Add("Dt Issued", 90) | Out-Null
    $lv.Columns.Add("Dt Due", 90)    | Out-Null
    $lv.Columns.Add("Description", 380) | Out-Null
    $lv.FullRowSelect = $true
    $form.Controls.Add($lv)

    # --- bottom bar -----------------------------------------------------
    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    # Dock order: Fill first, then Bottom, then Top LAST.
    $form.Controls.Add($topBar)

    $detailBtn = New-Object System.Windows.Forms.Button
    $detailBtn.Text = "View Details"
    $detailBtn.Size = New-Object System.Drawing.Size(130, 32)
    $detailBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $detailBtn.FlatAppearance.BorderSize = 0
    $detailBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $detailBtn.ForeColor = [System.Drawing.Color]::White
    $detailBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $detailBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $detailBtn.Location = New-Object System.Drawing.Point(12, 10)
    $detailBtn.Enabled = $false
    $btnBar.Controls.Add($detailBtn)

    $addBtn = New-Object System.Windows.Forms.Button
    $addBtn.Text = "Add to Job Log"
    $addBtn.Size = New-Object System.Drawing.Size(150, 32)
    $addBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $addBtn.FlatAppearance.BorderSize = 0
    $addBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $addBtn.ForeColor = [System.Drawing.Color]::White
    $addBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $addBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $addBtn.Location = New-Object System.Drawing.Point(152, 10)
    $addBtn.Enabled = $false
    $btnBar.Controls.Add($addBtn)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Close"
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 32)
    $cancelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cancelBtn.Location = New-Object System.Drawing.Point(880, 10)
    $cancelBtn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $cancelBtn.Add_Click({ $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    # --- wiring ---------------------------------------------------------
    $script:woLookupRows = @()

    $lv.Add_SelectedIndexChanged({
        $hasSel = ($lv.SelectedItems.Count -gt 0)
        $detailBtn.Enabled = $hasSel
        $addBtn.Enabled   = $hasSel
    })

    $searchBtn.Add_Click({
        $lv.Items.Clear()
        $detailBtn.Enabled = $false
        $addBtn.Enabled = $false
        $script:woLookupRows = @()

        $fromDate = $dtpFrom.Value.Date
        $toDate   = $dtpTo.Value.Date
        if ($toDate -lt $fromDate) { $toDate = $fromDate }
        $statusLabel.Text = "Searching eMARS... (a full search can take ~15 s)"
        $form.Refresh()

        try {
            $rows = @(Get-EmarsWorkOrders `
                        -Status @("$($cmbStatus.SelectedItem)") `
                        -Register "$($txtReg.Text)".Trim() `
                        -WONo "$($txtWo.Text)".Trim() `
                        -FilterMode "$($cmbFilter.SelectedItem)" `
                        -WindowFrom $fromDate -WindowTo $toDate)
        } catch {
            $statusLabel.Text = "Search failed: $($_.Exception.Message)"
            Write-Log "Work Order Lookup: search failed — $($_.Exception.Message)"
            return
        }

        # Client-side enforcement of EVERY criterion: the eMARS query
        # parameters are best-effort (the server may ignore or prefix-match
        # them), so a row that fails a filter the user actually set is never
        # shown.
        $machineFilter = "$($txtMach.Text)".Trim()
        $regFilter     = "$($txtReg.Text)".Trim()
        $woFilter      = "$($txtWo.Text)".Trim()
        $norm = {
            param($s)
            return ("$s" -replace '[^A-Za-z0-9]', '').ToUpper()
        }
        $shown = 0
        $rejected = 0
        foreach ($row in $rows) {
            if ($regFilter) {
                if (-not (& $norm $row.RegisterNo).Contains((& $norm $regFilter))) { $rejected++; continue }
            }
            if ($woFilter) {
                if (-not (& $norm $row.WorkOrderNo).Contains((& $norm $woFilter))) { $rejected++; continue }
            }
            if ($machineFilter) {
                $mid  = "$($row.Acronym) $($row.Equipment)"
                $mid2 = "$($row.Acronym)-$($row.Equipment)"
                $isMatch = ($mid -match [regex]::Escape($machineFilter)) -or
                           ($mid2 -match [regex]::Escape($machineFilter)) -or
                           ("$($row.Equipment)" -eq $machineFilter) -or
                           ("$($row.Acronym)" -eq $machineFilter)
                if (-not $isMatch) { $rejected++; continue }
            }
            $it = New-Object System.Windows.Forms.ListViewItem("$($row.WorkOrderNo)")
            $it.SubItems.Add("$($row.RegisterNo)") | Out-Null
            $it.SubItems.Add("$($row.Acronym)")    | Out-Null
            $it.SubItems.Add("$($row.Equipment)")  | Out-Null
            $it.SubItems.Add("$($row.Status)")     | Out-Null
            $it.SubItems.Add("$($row.Crew)")       | Out-Null
            $it.SubItems.Add("$($row.DateIssued)") | Out-Null
            $it.SubItems.Add("$($row.DueDate)")    | Out-Null
            $it.SubItems.Add("$($row.Description)")| Out-Null
            $it.Tag = $row
            $lv.Items.Add($it) | Out-Null
            $script:woLookupRows += $row
            $shown++
        }
        Write-Log "Work Order Lookup: fetched=$($rows.Count) shown=$shown rejectedByClientFilters=$rejected (reg='$regFilter' wo='$woFilter' machine='$machineFilter' filter=$($cmbFilter.SelectedItem) $($fromDate.ToString('yyyy-MM-dd'))..$($toDate.ToString('yyyy-MM-dd')))"
        $filterNote = if ($rejected -gt 0) { " ($rejected row(s) excluded by Register/WO#/Machine)" } else { "" }
        $statusLabel.Text = "$shown work order(s) in window$filterNote. Double-click to view details, or select one and Add to Job Log."
    })

    $lv.Add_DoubleClick({
        if ($lv.SelectedItems.Count -eq 0) { return }
        $row = $lv.SelectedItems[0].Tag
        if ($null -eq $row) { return }
        try {
            $fields = Get-EmarsWoDetailFields -WoPtr $row.WoPtr -SiteId $row.SiteId -WoNo $row.WorkOrderNo
            if ($null -eq $fields) {
                [System.Windows.Forms.MessageBox]::Show(
                    "This work order has no database pointer, so its detail cannot be fetched.",
                    "Work Order Lookup", "OK", "Warning")
                return
            }
            Show-EmarsWoDetailDialog -WoRow $row -Fields $fields
        } catch {
            [System.Windows.Forms.MessageBox]::Show(
                "Detail fetch failed:`r`n$($_.Exception.Message)",
                "Work Order Lookup", "OK", "Error")
            Write-Log "Work Order Lookup: detail failed for WO $($row.WorkOrderNo) — $($_.Exception.Message)"
        }
    })

    $detailBtn.Add_Click({
        if ($lv.SelectedItems.Count -eq 0) { return }
        $row = $lv.SelectedItems[0].Tag
        if ($null -eq $row) { return }
        try {
            $fields = Get-EmarsWoDetailFields -WoPtr $row.WoPtr -SiteId $row.SiteId -WoNo $row.WorkOrderNo
            if ($null -eq $fields) {
                [System.Windows.Forms.MessageBox]::Show(
                    "This work order has no database pointer, so its detail cannot be fetched.",
                    "Work Order Lookup", "OK", "Warning")
                return
            }
            Show-EmarsWoDetailDialog -WoRow $row -Fields $fields
        } catch {
            [System.Windows.Forms.MessageBox]::Show(
                "Detail fetch failed:`r`n$($_.Exception.Message)",
                "Work Order Lookup", "OK", "Error")
            Write-Log "Work Order Lookup: detail failed for WO $($row.WorkOrderNo) — $($_.Exception.Message)"
        }
    })

    $addBtn.Add_Click({
        if ($lv.SelectedItems.Count -eq 0) { return }
        $row = $lv.SelectedItems[0].Tag
        if ($null -eq $row) { return }

        # Fetch the detail first so the job editor is pre-filled with the
        # authoritative record (fall back to the search row if that fails).
        $fields = $null
        try { $fields = Get-EmarsWoDetailFields -WoPtr $row.WoPtr -SiteId $row.SiteId -WoNo $row.WorkOrderNo } catch {
            Write-Log "Work Order Lookup: detail prefill failed for WO $($row.WorkOrderNo) — $($_.Exception.Message)"
        }

        if (Add-EmarsWoToJobLog -WoRow $row -DetailFields $fields) {
            $statusLabel.Text = "Work order $($row.WorkOrderNo) added to the job log (and today's worksheet if it exists)."
        }
    })

    $form.ShowDialog() | Out-Null
}

function Test-EmarsConnection {
    # Smoke-tests the eCBM endpoints used by the PM checklist fetch
    # (all read-only GETs).  Returns an array of result lines and
    # logs each step — handy for a first run from the USPS intranet.
    $results = @()

    $site = Get-EmarsSetting -Name 'EmarsSite'
    if ([string]::IsNullOrWhiteSpace($site)) {
        return ,@("eMARS Site ID is not set — fill it in (and save) first.")
    }

    # 1) bypass codes — parameterless, pure reachability check.
    try {
        $xml = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getBypassCodes' -Label 'getBypassCodes (test)'
        $n = (Get-EmarsRows -Doc $xml).Count
        $results += "getBypassCodes: OK ($n code(s))"
    } catch {
        $results += "getBypassCodes: FAILED — $($_.Exception.Message)"
    }

    # 2) machine list — needs Site + Subsite + an acronym.
    $acr = 'DBCS'
    try {
        $machinesCsv = $script:config.PrerequisiteFiles.Machines
        if ([string]::IsNullOrWhiteSpace($machinesCsv)) {
            $machinesCsv = Join-Path $script:config.DropdownCsvsDirectory 'Machines.csv'
        }
        if (Test-Path $machinesCsv) {
            $first = Import-Csv -Path $machinesCsv | Select-Object -First 1
            $a = "$($first.'Machine Acronym')".Trim()
            if ($a) { $acr = $a.ToUpper() }
        }
    } catch {
        Write-Log "Test-EmarsConnection: could not read Machines.csv ($($_.Exception.Message))"
    }

    try {
        $machines = @(Get-EmarsMachineList -Acronym $acr)
        $results += "getAllChecklists($acr): OK ($($machines.Count) machine(s))"

        $m = $machines | Select-Object -First 1
        if ($null -ne $m) {
            # 3) open checklist for the first machine.
            try {
                $open = Get-EmarsOpenChecklist -MachinePtr $m.Ptr -Acronym $m.Acronym -ClassCode $m.ClassCode
                if ($null -eq $open) {
                    $results += "getOpenlist($($m.Acronym) $($m.No)): OK (no open checklist right now — normal)"
                } else {
                    $results += "getOpenlist($($m.Acronym) $($m.No)): OK (checklist $($open.TrackNo))"

                    # 4) task rows for that checklist (full chain).
                    try {
                        $siteId = Get-EmarsSetting -Name 'EmarsSite'
                        $tXml = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getAChecklist' `
                            -Query "p_machineid=$($m.Ptr)&p_machinetype=$($m.Acronym)&p_classcode=$($m.ClassCode)&p_site=$siteId&p_trackno=$($open.TrackNo)" `
                            -Label "getAChecklist($($open.TrackNo)) (test)"
                        $tRows = Get-EmarsRows -Doc $tXml
                        $results += "getAChecklist($($open.TrackNo)): OK ($($tRows.Count) task(s))"
                    } catch {
                        $results += "getAChecklist($($open.TrackNo)): FAILED — $($_.Exception.Message)"
                    }
                }
            } catch {
                $results += "getOpenlist($($m.Acronym) $($m.No)): FAILED — $($_.Exception.Message)"
            }
        }
    } catch {
        $results += "getAllChecklists($acr): FAILED — $($_.Exception.Message)"
    }

    return ,$results
}

function ConvertTo-PmDateStamp {
    # Normalizes eCBM date strings to 'yyyy-MM-dd'; $null when the
    # text cannot be parsed.
    param([string]$Text)
    $t = "$Text".Trim()
    if ([string]::IsNullOrWhiteSpace($t)) { return $null }

    $formats = @('M/d/yyyy', 'MM/dd/yyyy', 'yyyy-MM-dd', 'M/d/yy', 'yyyyMMdd')
    try { return ([DateTime]$t).ToString('yyyy-MM-dd') } catch {}
    foreach ($f in $formats) {
        try {
            return [DateTime]::ParseExact($t, $f, [System.Globalization.CultureInfo]::InvariantCulture).ToString('yyyy-MM-dd')
        } catch {}
    }
    return $null
}

function ConvertFrom-EmarsChecklistXml {
    # Converts getAChecklist ROW nodes to the canonical
    # { Meta, Tasks } shape produced by ConvertFrom-PmChecklist.
    #
    # Field order mirrors ECBM_SUBMIT_LIST.js buildPMTasksNew():
    #   [0]=stepid  [1]=component  [2]=instruction html  [3]=-
    #   [4]=note    [5]=minutes    [6]=-                 [7]=skill
    #   [8]=power on/off  [9]=preroute  [10]=due date    [11]=status
    #   [12]=D2L    [13]=route type [14]=per-unit  [15]=item no
    #   [16]=category  [17]=critical
    param(
        [object[]]$Rows,
        [string]$Acronym,
        [string]$MachinePtr,
        [string]$MachineNo,
        [string]$ClassCode,
        [string]$SiteName,
        [string]$TrackNo,
        [string]$CreatedDate,
        [string]$MachineDesc
    )

    # Bypass codes are shown comma-joined on every row of the real
    # popup; fetch the same list (best effort — not fatal if it fails).
    $bypassCodes = ''
    try {
        $bcXml = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getBypassCodes' -Label 'getBypassCodes'
        $codes = @()
        foreach ($bcRow in (Get-EmarsRows -Doc $bcXml)) {
            $code = Get-EmarsElementText -Row $bcRow -Index 0
            if (-not [string]::IsNullOrWhiteSpace($code)) { $codes += $code }
        }
        $bypassCodes = ($codes -join ',')
    } catch {
        Write-Log "PM fetch: bypass codes unavailable ($($_.Exception.Message))"
    }

    $tasks   = @()
    $estOpen = 0.0
    $estDue  = 0.0

    foreach ($r in $Rows) {
        $rowStatus = (Get-EmarsField -Row $r -Names @('STATUS', 'TASKSTATUS') -Index 11).ToLower()

        $minutes = 0
        $minTxt  = Get-EmarsField -Row $r -Names @('MINUTES', 'ESTMINUTES') -Index 5
        if ($minTxt -match '[\d.]+') { $minutes = [int][double]$matches[0] }

        $d2l = 9999
        $d2lTxt = Get-EmarsField -Row $r -Names @('D2L', 'DAYSTOLIVE') -Index 12
        if ($d2lTxt -match '[\d.-]+') { $d2l = [double]$matches[0] }

        # Est totals count pending tasks only, like the eCBM popup.
        if ($rowStatus -eq 'pending') {
            $estOpen += $minutes
            if ($d2l -le 1) { $estDue += $minutes }
        }

        $powerRaw = (Get-EmarsField -Row $r -Names @('POWERONOFF') -Index 8).ToUpper()
        $power = 'Power Off'
        if ($powerRaw -match 'ON') { $power = 'Power On' }

        # Instruction: the STEP element holds HTML-encoded markup.
        # InnerText resolves the entities while keeping the markup.
        $instNode = Get-EmarsFieldNode -Row $r -Names @('STEP', 'INSTRUCTION') -Index 2
        $instHtml = ''
        if ($null -ne $instNode) {
            $instHtml = $instNode.InnerText
            if ($instHtml -notmatch '<') {
                $instHtml = [System.Net.WebUtility]::HtmlDecode($instNode.InnerXml)
            }
            $instHtml = $instHtml -replace '&#0?39;', "'"
        }

        $instText = $instHtml -replace '(?i)<br\s*/?>', "`n"
        $instText = $instText -replace '(?i)</(p|li|ol|ul|div|h\d)>', "`n"
        $instText = $instText -replace '(?s)<[^>]+>', ''
        $instText = [System.Net.WebUtility]::HtmlDecode($instText)
        $instText = $instText -replace '[ \t]+', ' '
        $instText = ($instText -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }) -join "`n"

        # The popup shows "COMPONENT - CATEGORY" in one cell.
        $component = Get-EmarsField -Row $r -Names @('COMPONENT', 'PARTDESC', 'COMPONENTDESC') -Index 1
        $cat       = Get-EmarsField -Row $r -Names @('CAT', 'CATEGORY') -Index 16
        if (-not [string]::IsNullOrWhiteSpace($cat) -and $component -notmatch ([regex]::Escape(" - $cat") + '$')) {
            $component = "$component - $cat"
        }

        $itemNo   = Get-EmarsField -Row $r -Names @('ITEMNO', 'MMOITEMNO', 'TASKITEMNO') -Index 15
        $skill    = Get-EmarsField -Row $r -Names @('SKILLDESC', 'SKILL') -Index 7
        $dueDate  = Get-EmarsField -Row $r -Names @('DATE_DUE', 'DUEDATE') -Index 10

        $tasks += [PSCustomObject]@{
            PowerState      = $power
            ItemNo          = $itemNo
            Component       = $component
            EstTimeMin      = $minutes
            MinSkillLevel   = $skill
            BypassCode      = $bypassCodes
            DueDate         = $dueDate
            InstructionText = $instText
            InstructionHtml = $instHtml
        }
    }

    $checklistDate = ConvertTo-PmDateStamp -Text $CreatedDate
    if ([string]::IsNullOrWhiteSpace($checklistDate)) {
        $checklistDate = (Get-Date).ToString('yyyy-MM-dd')
    }

    $meta = [PSCustomObject]@{
        ChecklistNo      = "$TrackNo"
        Skills           = 'All'
        GeneratedOn      = (Get-Date).ToString('MM/dd/yyyy HH:mm:ss')
        WorkCode         = '24'
        Acronym          = "$Acronym"
        ClassCode        = "$ClassCode"
        IdNumber         = "$MachinePtr"
        Type             = 'Preventive Maintenance'
        EquipmentNo      = "$MachineNo"
        SiteName         = "$SiteName"
        ChecklistDate    = $checklistDate
        EstOpenHours     = [Math]::Round($estOpen / 60.0, 2)
        EstDueTodayHours = [Math]::Round($estDue / 60.0, 2)
    }

    return [PSCustomObject]@{
        Meta  = $meta
        Tasks = $tasks
    }
}

function ConvertTo-EmarsChecklistHtml {
    # Renders the canonical checklist back into popup-style HTML that
    # mirrors the eCBM "print checklist with task details" window.
    # The archived .html file stays human-readable and re-parses
    # through the same paste parser if it ever needs to.
    param($Meta, $Tasks)

    function Escape-Html {
        param([string]$S)
        $S = "$S" -replace '&', '&amp;'
        $S = $S -replace '<', '&lt;'
        $S = $S -replace '>', '&gt;'
        return $S
    }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"></head><body>')
    [void]$sb.AppendLine('<table align="center" width="790">')
    [void]$sb.AppendLine("<tr id=`"title`"><th align=`"center`">$($Meta.Acronym) PM Checklist</th></tr>")
    [void]$sb.AppendLine("<tr align=`"center`" style=`"font-size:80%;`"><td>(<b>Checklist No. :</b> $($Meta.ChecklistNo), <b>Skill(s) :</b> $($Meta.Skills), <b>Time :</b>$($Meta.GeneratedOn))</td></tr>")
    [void]$sb.AppendLine('</table>')
    [void]$sb.AppendLine('<br>')

    # --- formal MMO header (mirrors buildFormalHeader in eCBM) ---
    [void]$sb.AppendLine('<table cellspacing="0" cellpadding="0" border="1" rules="none" align="center" width="790">')
    [void]$sb.AppendLine('<tr><td width="40%" align="center" height="100%">' +
        '<table cellspacing="0" cellpadding="0" border="1" rules="none" align="center" height="100%" width="100%">' +
        '<tr align="center"><td valign="top">U.S. Postal Service</td></tr>' +
        '<tr align="center"><td valign="middle"><H3>Maintenance Checklist</h3></td></tr>' +
        '</table></td>' +
        '<td align="center" width="60%" height="100%">' +
        '<table cellspacing="0" cellpadding="0" border="1" rules="" align="center" height="100%" width="100%">' +
        '<tr align="center"><td colspan="5">IDENTIFICATION</td></tr>' +
        '<tr align="center"><td>Work Code</td><td>Equipment Acronym</td><td>Class Code</td><td>ID</td><td>Type</td></tr>' +
        "<tr align=`"center`"><th>$($Meta.WorkCode)</th><th>$($Meta.Acronym)</th><th>$($Meta.ClassCode)</th><th>$($Meta.IdNumber)</th><th>$($Meta.Type)</th></tr>" +
        '</table></td></tr>')
    [void]$sb.AppendLine('<tr><td width="40%" align="center" height="100%">' +
        '<table cellspacing="0" cellpadding="0" border="1" rules="none" align="center" height="100%" width="100%">' +
        '<tr align="left"><td valign="top">Equipment Nomenclature</td></tr>' +
        "<tr align=`"center`"><td valign=`"bottom`"><H5>$($Meta.Type)</h5></td></tr>" +
        '</table></td>' +
        '<td align="center" width="60%" height="100%">' +
        '<table cellspacing="0" cellpadding="0" border="1" rules="cols" align="center" height="100%" width="100%">' +
        '<tr align="left" valign="top"><td>Eq`t No.</td><td>Site Name</td><td>Checklist Date</td></tr>' +
        "<tr align=`"center`"><th>$($Meta.EquipmentNo)</th><th>$($Meta.SiteName)</th><th>$($Meta.ChecklistDate)</th></tr>" +
        '</table></td></tr>')
    [void]$sb.AppendLine('</table>')
    [void]$sb.AppendLine('<br>')

    # --- task tables (Power Off, then Power On) ---
    $taskHeader = '<table cellspacing="0" cellpadding="0" border="2" rules="all" align="center" width="790">' +
        '<tr><th width="5%" align="center" height="100%">Item No</th>' +
        '<th width="10%" align="center" height="100%">Part or Component</th>' +
        '<th width="5%" align="center" height="100%">Est. Time Req`d (min)</th>' +
        '<th width="5%" align="center" height="100%">Min. Skill Level</th>' +
        '<th width="5%" align="center" height="100%">Task Bypass Code</th>' +
        '<th width="5%" align="center" height="100%">Due Date</th>' +
        '<th width="65%" align="center" height="100%">Task Statement and Instruction <br>(Comply with all current safety precautions)</th></tr>'

    foreach ($power in @('Power Off', 'Power On')) {
        $subset = @($Tasks | Where-Object { $_.PowerState -eq $power })
        [void]$sb.AppendLine($taskHeader)
        if ($subset.Count -eq 0) {
            [void]$sb.AppendLine("<tr align=`"center`"><th colspan=`"7`">No $($power.ToLower()) tasks required at this time.</th></tr>")
        } else {
            foreach ($t in $subset) {
                [void]$sb.AppendLine("<tr bgcolor=`"#E6E6E6`" valign=`"top`">" +
                    "<td width=`"5%`" align=`"right`">$(Escape-Html $t.ItemNo)</td>" +
                    "<td width=`"10%`" height=`"100%`" align=`"left`">$(Escape-Html $t.Component)</td>" +
                    "<td width=`"5%`" align=`"right`">$($t.EstTimeMin)</td>" +
                    "<td width=`"5%`" align=`"left`">$(Escape-Html $t.MinSkillLevel)</td>" +
                    "<td width=`"5%`" align=`"left`">$(Escape-Html $t.BypassCode)</td>" +
                    "<td width=`"5%`" height=`"100%`" align=`"right`">$(Escape-Html $t.DueDate)</td>" +
                    "<td width=`"65%`" align=`"left`">$($t.InstructionHtml)</td>" +
                    '</tr>')
            }
        }
        [void]$sb.AppendLine('</table>')
        [void]$sb.AppendLine('<br>')
    }

    # --- totals (mirrors the userInfo block) ---
    [void]$sb.AppendLine('<table cellspacing="2" cellpadding="3" border="0" align="center" width="600">')
    [void]$sb.AppendLine("<tr valign=`"middle`"><td><b>Est. Time Req`d  <br />    for All Open Tasks:</b>&nbsp;$($Meta.EstOpenHours) (hours) &nbsp;" +
        "<br /><b>Est. Time Req`d  <br />    for Tasks Due Today:</b> &nbsp;$($Meta.EstDueTodayHours) (hours) &nbsp;</td>" +
        '<td><b>Actual Time Spent: ________</b>(hours)</td></tr>')
    [void]$sb.AppendLine('</table>')
    [void]$sb.AppendLine('</body></html>')

    return $sb.ToString()
}

function Import-PmChecklistFromEmars {
    # Fetches one machine's PM checklist from eMARS (read-only),
    # converts it to the canonical structure and archives it exactly
    # like Import-PmChecklist does.  Returns the same summary shape.
    #
    # Resolution order for the checklist to fetch:
    #   1. $TrackNo when given — the Weekly Worksheet's "Reg-WO No"
    #      column holds the PM checklist number, so a worksheet row's
    #      WorkOrderNo value is used first.
    #   2. The machine's open checklist (getOpenlist).
    param(
        [Parameter(Mandatory)][object]$Machine,   # {Ptr,No,Acronym,ClassCode,SiteName}
        [string]$TrackNo = '',
        [string]$WorksheetChecklistNo = ''
    )

    $acr  = "$($Machine.Acronym)".Trim().ToUpper()
    $ptr  = "$($Machine.Ptr)".Trim()
    $cls  = "$($Machine.ClassCode)".Trim()
    $mno  = "$($Machine.No)".Trim()
    $site = "$($Machine.SiteName)".Trim()

    if ([string]::IsNullOrWhiteSpace($acr) -or [string]::IsNullOrWhiteSpace($ptr)) {
        throw "Machine row is missing acronym or machine id."
    }

    $siteId = Get-EmarsSetting -Name 'EmarsSite'

    $open = $null

    # 1a) Explicit checklist number from the worksheet's Reg-WO No column.
    $wsNo = "$TrackNo".Trim()
    if ($wsNo -match '^\d+$') {
        try {
            $xml = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getAChecklist' `
                -Query "p_machineid=$ptr&p_machinetype=$acr&p_classcode=$cls&p_site=$siteId&p_trackno=$wsNo" `
                -Label "getAChecklist($wsNo)"
            $wsRows = Get-EmarsRows -Doc $xml
            if ($wsRows.Count -gt 0) {
                $open = [PSCustomObject]@{ TrackNo = $wsNo; CreatedDate = ''; Rows = $wsRows; Source = 'worksheet' }
            }
        } catch {
            Write-Log "Import-PmChecklistFromEmars: worksheet no $wsNo failed — $($_.Exception.Message)"
        }
    }

    # 1b) Fall back to the machine's open checklist.
    if ($null -eq $open) {
        $openList = Get-EmarsOpenChecklist -MachinePtr $ptr -Acronym $acr -ClassCode $cls
        if ($null -ne $openList) {
            $open = [PSCustomObject]@{ TrackNo = $openList.TrackNo; CreatedDate = $openList.CreatedDate; Rows = $null; Source = 'open' }
        }
    }

    if ($null -eq $open) {
        if ("$WorksheetChecklistNo".Trim() -eq '000') {
            throw "No checklist for $acr $mno yet (worksheet shows Checklist No. 000).`r`n`r`nOpen eCBM, click [Checklist] for this machine once,`r`nthen fetch again. This app never creates checklists on eMARS."
        }
        throw "No open checklist for $acr $mno in eMARS.`r`n`r`nOpen eCBM, click [Checklist] for this machine (one click),`r`nthen fetch again. This app never creates checklists on eMARS."
    }

    # 2) Task rows for that checklist.
    if ($null -eq $open.Rows) {
        $xml = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getAChecklist' `
            -Query "p_machineid=$ptr&p_machinetype=$acr&p_classcode=$cls&p_site=$siteId&p_trackno=$($open.TrackNo)" `
            -Label "getAChecklist($($open.TrackNo))"
        $rows = Get-EmarsRows -Doc $xml
    } else {
        $rows = $open.Rows
    }
    if ($rows.Count -eq 0) {
        throw "Checklist $($open.TrackNo) for $acr $mno contains no task rows."
    }

    # Diagnostic: log the actual element order of a getAChecklist row.
    # If the positional mapping ever drifts from eCBM's JS, this line
    # in UI.log shows the real field names immediately.
    $rowFields = @($rows[0].ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element } | ForEach-Object { $_.Name }) -join ','
    Write-Log "getAChecklist($($open.TrackNo)) ROW field order: $rowFields"

    # 3) Machine description (best effort — not fatal).
    $desc = ''
    try {
        $desc = Get-EmarsMachineDesc -MachinePtr $ptr -Acronym $acr -ClassCode $cls
    } catch {
        Write-Log "PM fetch: machine description unavailable ($($_.Exception.Message))"
    }

    # 4) Canonical object + archive (same layout as Import-PmChecklist).
    $parsed = ConvertFrom-EmarsChecklistXml -Rows $rows -Acronym $acr -MachinePtr $ptr `
        -MachineNo $mno -ClassCode $cls -SiteName $site -TrackNo $open.TrackNo `
        -CreatedDate $open.CreatedDate -MachineDesc $desc

    $dateStamp = "$($parsed.Meta.ChecklistDate)"
    if ([string]::IsNullOrWhiteSpace($dateStamp)) { $dateStamp = (Get-Date).ToString('yyyy-MM-dd') }

    $archiveDir = Get-PmArchiveDir   # flat

    $acrSafe = ($acr -replace '[^\w]', '')
    $mnoSafe = ($mno -replace '[^\w]', '')
    $cnSafe  = ("$($parsed.Meta.ChecklistNo)" -replace '[^\w]', '')
    if ([string]::IsNullOrWhiteSpace($acrSafe)) { $acrSafe = 'UNKNOWN' }
    if ([string]::IsNullOrWhiteSpace($mnoSafe)) { $mnoSafe = '0' }
    if ([string]::IsNullOrWhiteSpace($cnSafe))  { $cnSafe  = '0' }

    $baseName = "${acrSafe}_${mnoSafe}_${cnSafe}_${dateStamp}"
    $htmlPath = Join-Path $archiveDir "$baseName.html"
    $jsonPath = Join-Path $archiveDir "$baseName.json"

    $html = ConvertTo-EmarsChecklistHtml -Meta $parsed.Meta -Tasks $parsed.Tasks
    [System.IO.File]::WriteAllText($htmlPath, $html, (New-Object System.Text.UTF8Encoding($false)))
    $parsed | ConvertTo-Json -Depth 12 | Set-Content -Path $jsonPath -Encoding UTF8

    Write-Log "Imported PM Checklist from eMARS: $baseName -> $archiveDir"

    return [PSCustomObject]@{
        MachineId     = "$($parsed.Meta.Acronym) $($parsed.Meta.EquipmentNo)"
        Acronym       = $parsed.Meta.Acronym
        Mno           = $parsed.Meta.EquipmentNo
        ChecklistNo   = $parsed.Meta.ChecklistNo
        ChecklistDate = $parsed.Meta.ChecklistDate
        DateStamp     = $dateStamp
        GeneratedOn   = $parsed.Meta.GeneratedOn
        Skills        = $parsed.Meta.Skills
        EstOpen       = $parsed.Meta.EstOpenHours
        EstDueToday   = $parsed.Meta.EstDueTodayHours
        TaskCount     = @($parsed.Tasks).Count
        HtmlPath      = $htmlPath
        JsonPath      = $jsonPath
        Parsed        = $parsed
    }
}

function Load-PmMachines {
    # Scans the flat archive for all *.json, returns everything sorted by
    # checklist date desc (newest first).  Each entry carries a real
    # [DateTime] sortable field plus the raw Meta from the parsed file.
    $dir = Get-PmArchiveDir
    if (-not (Test-Path $dir)) { return ,@() }

    $files = @(Get-ChildItem -Path $dir -Filter "*.json" -File)
    Write-Log "Load-PmMachines: dir=$dir fileCount=$($files.Count)"

    $machines = @()
    foreach ($jsonFile in $files) {
        try {
            $data = Get-Content -Path $jsonFile.FullName -Raw -Encoding UTF8 | ConvertFrom-Json

            $dt = [DateTime]::MinValue
            if (-not [string]::IsNullOrWhiteSpace($data.Meta.ChecklistDate)) {
                try { $dt = [DateTime]$data.Meta.ChecklistDate } catch {}
            }

            $machines += [PSCustomObject]@{
                MachineId     = "$($data.Meta.Acronym) $($data.Meta.EquipmentNo)"
                Acronym       = $data.Meta.Acronym
                Mno           = $data.Meta.EquipmentNo
                ChecklistNo   = $data.Meta.ChecklistNo
                ChecklistDate = $data.Meta.ChecklistDate
                DateStamp     = if ($dt -ne [DateTime]::MinValue) { $dt.ToString("yyyy-MM-dd") } else { '' }
                SortDate      = $dt
                GeneratedOn   = $data.Meta.GeneratedOn
                Skills        = $data.Meta.Skills
                EstOpen       = $data.Meta.EstOpenHours
                EstDueToday   = $data.Meta.EstDueTodayHours
                TaskCount     = @($data.Tasks).Count
                HtmlPath      = ($jsonFile.FullName -replace '\.json$', '.html')
                JsonPath      = $jsonFile.FullName
                Parsed        = $data
            }
        } catch {
            Write-Log "Error loading PM machine from $($jsonFile.Name): $($_.Exception.Message)"
        }
    }

    return ,@($machines | Sort-Object -Property SortDate -Descending)
}

function Get-PmSessionPath {
    param([string]$JsonPath)
    return ($JsonPath -replace '\.json$', '.session.json')
}

function Get-PmSession {
    param($Machine)
    $path = Get-PmSessionPath -JsonPath $Machine.JsonPath
    $empty = @{ Selections = @{} }
    if (-not (Test-Path $path)) { return $empty }
    try {
        $raw = Get-Content -Path $path -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return $empty }
        $data = $raw | ConvertFrom-Json
        $selections = @{}
        if ($data.Selections) {
            foreach ($prop in $data.Selections.PSObject.Properties) {
                $entry = $prop.Value
                $selections[$prop.Name] = @{
                    Selected             = [bool]$entry.Selected
                    CustomTimeMin        = if ($null -ne $entry.CustomTimeMin) { [int]$entry.CustomTimeMin } else { $null }
                    TimerState           = if ($entry.PSObject.Properties['TimerState'])           { "$($entry.TimerState)" } else { 'idle' }
                    TimerStartedAt       = if ($entry.PSObject.Properties['TimerStartedAt'])       { $entry.TimerStartedAt }  else { $null }
                    TimerPausedAt        = if ($entry.PSObject.Properties['TimerPausedAt'])        { $entry.TimerPausedAt }   else { $null }
                    TimerPausedTotalSecs = if ($entry.PSObject.Properties['TimerPausedTotalSecs']) { [int]$entry.TimerPausedTotalSecs } else { 0 }
                    TimerEndedAt         = if ($entry.PSObject.Properties['TimerEndedAt'])         { $entry.TimerEndedAt }    else { $null }
                }
            }
        }
        return @{ Selections = $selections }
    } catch {
        Write-Log "Get-PmSession: read error: $($_.Exception.Message)"
        return $empty
    }
}

function Save-PmSession {
    param($Machine)
    if (-not $Machine -or -not $Machine.State) { return }
    $path = Get-PmSessionPath -JsonPath $Machine.JsonPath

    $selObj = [ordered]@{}
    foreach ($key in $Machine.State.Keys) {
        $e = $Machine.State[$key]
        $selObj[$key] = [PSCustomObject]@{
            Selected             = [bool]$e.Selected
            CustomTimeMin        = if ($null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { $null }
            TimerState           = if ($e.ContainsKey('TimerState') -and $e['TimerState']) { "$($e['TimerState'])" } else { 'idle' }
            TimerStartedAt       = if ($e.ContainsKey('TimerStartedAt'))       { $e['TimerStartedAt'] }       else { $null }
            TimerPausedAt        = if ($e.ContainsKey('TimerPausedAt'))        { $e['TimerPausedAt'] }        else { $null }
            TimerPausedTotalSecs = if ($e.ContainsKey('TimerPausedTotalSecs')) { [int]$e['TimerPausedTotalSecs'] } else { 0 }
            TimerEndedAt         = if ($e.ContainsKey('TimerEndedAt'))         { $e['TimerEndedAt'] }         else { $null }
        }
    }

    $payload = [PSCustomObject]@{
        machineId     = $Machine.MachineId
        checklistDate = $Machine.ChecklistDate
        checklistNo   = $Machine.ChecklistNo
        updatedAt     = (Get-Date).ToString("o")
        selections    = $selObj
    }
    try { $payload | ConvertTo-Json -Depth 6 | Set-Content -Path $path -Encoding UTF8 }
    catch { Write-Log "Save-PmSession: error: $($_.Exception.Message)" }
}

function Update-PmSelectedHoursTotal {
    # Counts selected tasks for machines whose checklist date == today.
    # Feeds the Work Budget panel.
    $today = (Get-Date).Date
    $total = 0.0
    foreach ($m in @($script:pmMachines)) {
        if (-not $m.State) { continue }
        if ($m.SortDate.Date -ne $today) { continue }
        foreach ($task in @($m.Parsed.Tasks)) {
            $e = $m.State[$task.ItemNo]
            if (-not $e -or -not $e.Selected) { continue }
            $min = if ($null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { [int]$task.EstTimeMin }
            $total += ($min / 60.0)
        }
    }
    $script:pmTotalSelectedHours = [Math]::Round($total, 2)

    if (Get-Command Refresh-WorkBudget -ErrorAction SilentlyContinue) {
        try { Refresh-WorkBudget } catch { }
    }
    if ($script:pmGrandTotalLabel) {
        $count = 0
        foreach ($m in @($script:pmMachines)) {
            if (-not $m.State -or $m.SortDate.Date -ne $today) { continue }
            foreach ($t in @($m.Parsed.Tasks)) {
                $e = $m.State[$t.ItemNo]
                if ($e -and $e.Selected) { $count++ }
            }
        }
        $script:pmGrandTotalLabel.Text = "Today: $count task$(if ($count -ne 1) { 's' }) / $($script:pmTotalSelectedHours) h"
    }
}

function Get-PmTaskTimerState {
    param($Entry)
    return ([PmTimer]::FromPmTaskEntry($Entry)).State
}

function Get-PmTaskTimerElapsedSeconds {
    param($Entry)
    return ([PmTimer]::FromPmTaskEntry($Entry)).GetElapsedSeconds((Get-Date))
}

function Start-PmTaskTimer {
    param($Machine, $Task)
    if (-not $Machine -or -not $Task) { return }
    $taskId = "$($Task.ItemNo)"
    $existing = $Machine.State[$taskId]
    $selected  = if ($existing) { [bool]$existing.Selected } else { $false }
    $customMin = if ($existing -and $null -ne $existing.CustomTimeMin) { [int]$existing.CustomTimeMin } else { $null }
    $now = Get-Date
    $timer = [PmTimer]::new()
    $timer.Start($now)
    $entry = $timer.ToPmTaskEntry()
    $entry.Selected      = $selected
    $entry.CustomTimeMin = $customMin
    $Machine.State[$taskId] = $entry
    Save-PmSession -Machine $Machine
    Write-Log "PM task timer started: $($Machine.MachineId) task $taskId at $($now.ToString('HH:mm:ss'))"
}

function Pause-PmTaskTimer {
    param($Machine, $Task)
    if (-not $Machine -or -not $Task) { return }
    $taskId = "$($Task.ItemNo)"
    $e = $Machine.State[$taskId]
    if (-not $e -or (Get-PmTaskTimerState -Entry $e) -ne 'running') { return }
    $timer = [PmTimer]::FromPmTaskEntry($e)
    $timer.Pause((Get-Date))
    $e.TimerState     = $timer.State
    $e.TimerPausedAt  = $timer.PausedAt
    Save-PmSession -Machine $Machine
}

function Resume-PmTaskTimer {
    param($Machine, $Task)
    if (-not $Machine -or -not $Task) { return }
    $taskId = "$($Task.ItemNo)"
    $e = $Machine.State[$taskId]
    if (-not $e -or (Get-PmTaskTimerState -Entry $e) -ne 'paused') { return }
    $timer = [PmTimer]::FromPmTaskEntry($e)
    $timer.Resume((Get-Date))
    $e.TimerState           = $timer.State
    $e.TimerPausedAt        = $timer.PausedAt
    $e.TimerPausedTotalSecs = $timer.PausedTotalSecs
    Save-PmSession -Machine $Machine
}

function Finish-PmTaskTimer {
    param($Machine, $Task)
    if (-not $Machine -or -not $Task) { return }
    $taskId = "$($Task.ItemNo)"
    $e = $Machine.State[$taskId]
    if (-not $e) { return }
    $timer = [PmTimer]::FromPmTaskEntry($e)
    if ($timer.State -notin @('running','paused')) { return }

    $now = Get-Date
    $timer.Finish($now)
    $workedSecs = $timer.GetElapsedSeconds($now)
    # The resulting time OVERWRITES the task's actual time (CustomTimeMin).
    $mins = [int][Math]::Max(1, [Math]::Round($workedSecs / 60.0))

    $e.CustomTimeMin        = $mins
    $e.TimerState           = $timer.State
    $e.TimerPausedAt        = $timer.PausedAt
    $e.TimerPausedTotalSecs = $timer.PausedTotalSecs
    $e.TimerEndedAt         = $timer.EndedAt
    Save-PmSession -Machine $Machine
    Update-PmSelectedHoursTotal
    Write-Log "PM task timer finished: $($Machine.MachineId) task $taskId — $mins min (actual time updated)"
}

function Reset-PmTaskTimer {
    param($Machine, $Task)
    if (-not $Machine -or -not $Task) { return }
    $taskId = "$($Task.ItemNo)"
    $e = $Machine.State[$taskId]
    if (-not $e) { return }
    $timer = [PmTimer]::new()
    $e.TimerState           = $timer.State
    $e.TimerStartedAt       = $timer.StartedAt
    $e.TimerPausedAt        = $timer.PausedAt
    $e.TimerPausedTotalSecs = $timer.PausedTotalSecs
    $e.TimerEndedAt         = $timer.EndedAt
    Save-PmSession -Machine $Machine
    Update-PmSelectedHoursTotal
}

function Refresh-PmTaskRow {
    param($Machine, $Task)
    if (-not $script:pmMachineListViews) { return }
    $lv = $script:pmMachineListViews[$Machine.MachineId]
    if (-not $lv -or $lv.IsDisposed) { return }
    $taskId = "$($Task.ItemNo)"
    foreach ($item in $lv.Items) {
        if ("$($item.Tag.ItemNo)" -ne $taskId) { continue }
        $e = $Machine.State[$taskId]
        $state = Get-PmTaskTimerState -Entry $e
        $sec = Get-PmTaskTimerElapsedSeconds -Entry $e
        $str = Format-JobTimerElapsed -Seconds $sec
        switch ($state) {
            'running'  { $item.SubItems[8].Text = "> $str";  $item.SubItems[8].ForeColor = [System.Drawing.Color]::FromArgb(52,152,219) }
            'paused'   { $item.SubItems[8].Text = "II $str"; $item.SubItems[8].ForeColor = [System.Drawing.Color]::FromArgb(243,156,18) }
            'finished' {
                $item.SubItems[8].Text = "OK $str"
                $item.SubItems[8].ForeColor = [System.Drawing.Color]::FromArgb(39,174,96)
                if ($e -and $null -ne $e.CustomTimeMin) { $item.SubItems[6].Text = "$($e.CustomTimeMin)" }
            }
            default    { $item.SubItems[8].Text = "START"; $item.SubItems[8].ForeColor = [System.Drawing.Color]::FromArgb(39,174,96) }
        }
        break
    }
    if ($lv.Parent) { Update-PmMachineTabTotals -Machine $Machine -Tab $lv.Parent }
}

function Show-PmTaskTimerForm {
    param([Parameter(Mandatory)]$Machine, [Parameter(Mandatory)]$Task)

    $taskId  = "$($Task.ItemNo)"
    $formKey = "$($Machine.MachineId)|$taskId"
    if (-not $script:pmTaskTimerForms) { $script:pmTaskTimerForms = @{} }
    if ($script:pmTaskTimerForms.ContainsKey($formKey)) {
        $existing = $script:pmTaskTimerForms[$formKey]
        if ($existing -and -not $existing.IsDisposed) {
            $existing.WindowState = 'Normal'; $existing.Activate(); $existing.BringToFront(); return
        }
    }

    $entry = $Machine.State[$taskId]
    if ((Get-PmTaskTimerState -Entry $entry) -eq 'idle') {
        Start-PmTaskTimer -Machine $Machine -Task $Task
        Refresh-PmTaskRow -Machine $Machine -Task $Task
        $entry = $Machine.State[$taskId]
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "PM Task Timer — $($Task.ItemNo) $($Task.Component)"
    $form.Size = New-Object System.Drawing.Size(560, 460)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $true
    $form.ShowInTaskbar = $true
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = "$($Task.ItemNo) — $($Task.Component)"
    $lblTitle.Location = New-Object System.Drawing.Point(12, 14)
    $lblTitle.Size = New-Object System.Drawing.Size(520, 30)
    $lblTitle.Font = New-Object System.Drawing.Font("Segoe UI", 13, [System.Drawing.FontStyle]::Bold)
    $lblTitle.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblTitle.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblTitle)

    $lblMachine = New-Object System.Windows.Forms.Label
    $lblMachine.Text = "$($Machine.MachineId) — Checklist $($Machine.ChecklistNo)"
    $lblMachine.Location = New-Object System.Drawing.Point(12, 44)
    $lblMachine.Size = New-Object System.Drawing.Size(520, 20)
    $lblMachine.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblMachine.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $lblMachine.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    $form.Controls.Add($lblMachine)

    $lblElapsed = New-Object System.Windows.Forms.Label
    $lblElapsed.Text = "0:00"
    $lblElapsed.Location = New-Object System.Drawing.Point(12, 72)
    $lblElapsed.Size = New-Object System.Drawing.Size(520, 100)
    $lblElapsed.Font = New-Object System.Drawing.Font("Consolas", 52, [System.Drawing.FontStyle]::Bold)
    $lblElapsed.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblElapsed)

    $lblState = New-Object System.Windows.Forms.Label
    $lblState.Location = New-Object System.Drawing.Point(12, 174)
    $lblState.Size = New-Object System.Drawing.Size(520, 30)
    $lblState.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $lblState.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblState)

    $lblInfo = New-Object System.Windows.Forms.Label
    $lblInfo.Location = New-Object System.Drawing.Point(12, 208)
    $lblInfo.Size = New-Object System.Drawing.Size(520, 44)
    $lblInfo.Font = New-Object System.Drawing.Font("Consolas", 9)
    $lblInfo.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    $lblInfo.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblInfo)

    $pauseResumeBtn = New-Object System.Windows.Forms.Button
    $pauseResumeBtn.Text = "Pause"
    $pauseResumeBtn.Size = New-Object System.Drawing.Size(130, 44)
    $pauseResumeBtn.Location = New-Object System.Drawing.Point(120, 268)
    $pauseResumeBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $pauseResumeBtn.FlatAppearance.BorderSize = 0
    $pauseResumeBtn.ForeColor = [System.Drawing.Color]::White
    $pauseResumeBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $pauseResumeBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $form.Controls.Add($pauseResumeBtn)

    $finishBtn = New-Object System.Windows.Forms.Button
    $finishBtn.Text = "Finish && Log"
    $finishBtn.Size = New-Object System.Drawing.Size(140, 44)
    $finishBtn.Location = New-Object System.Drawing.Point(260, 268)
    $finishBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $finishBtn.FlatAppearance.BorderSize = 0
    $finishBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $finishBtn.ForeColor = [System.Drawing.Color]::White
    $finishBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $finishBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $form.Controls.Add($finishBtn)

    $resetBtn = New-Object System.Windows.Forms.Button
    $resetBtn.Text = "Reset Timer"
    $resetBtn.Size = New-Object System.Drawing.Size(140, 44)
    $resetBtn.Location = New-Object System.Drawing.Point(200, 268)
    $resetBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $resetBtn.FlatAppearance.BorderSize = 0
    $resetBtn.BackColor = [System.Drawing.Color]::FromArgb(231,76,60)
    $resetBtn.ForeColor = [System.Drawing.Color]::White
    $resetBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $resetBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $resetBtn.Visible = $false
    $form.Controls.Add($resetBtn)

    $cancelTimerBtn = New-Object System.Windows.Forms.Button
    $cancelTimerBtn.Text = "Cancel Timer"
    $cancelTimerBtn.Size = New-Object System.Drawing.Size(150, 44)
    $cancelTimerBtn.Location = New-Object System.Drawing.Point(395, 268)
    $cancelTimerBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelTimerBtn.FlatAppearance.BorderSize = 0
    $cancelTimerBtn.BackColor = [System.Drawing.Color]::FromArgb(231,76,60)
    $cancelTimerBtn.ForeColor = [System.Drawing.Color]::White
    $cancelTimerBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $cancelTimerBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cancelTimerBtn.Visible = $false
    $form.Controls.Add($cancelTimerBtn)
	
	$startBtn = New-Object System.Windows.Forms.Button
	$startBtn.Text = "Start Timer"
	$startBtn.Size = New-Object System.Drawing.Size(140, 44)
	$startBtn.Location = New-Object System.Drawing.Point(180, 246)
	$startBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
	$startBtn.FlatAppearance.BorderSize = 0
	$startBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
	$startBtn.ForeColor = [System.Drawing.Color]::White
	$startBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
	$startBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
	$startBtn.Visible = $false
	$form.Controls.Add($startBtn)

	$startBtn.Add_Click({
		try {
			$curEntry = $Machine.State[$taskId]
			if ((Get-PmTaskTimerState -Entry $curEntry) -eq 'idle') {
				Start-PmTaskTimer -Machine $Machine -Task $Task
				Refresh-PmTaskRow -Machine $Machine -Task $Task
			}
			& $refreshDisplay
		} catch { Write-Log "PM Start Timer error: $($_.Exception.Message)" }
	}.GetNewClosure())

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Text = "Closing this window keeps the timer running — click the timer column again to reopen. Finish logs the time; Cancel discards it."
    $lblHint.Location = New-Object System.Drawing.Point(12, 322)
    $lblHint.Size = New-Object System.Drawing.Size(520, 22)
    $lblHint.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblHint.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
    $lblHint.ForeColor = [System.Drawing.Color]::FromArgb(160,170,185)
    $form.Controls.Add($lblHint)

    $closeBtn = New-Object System.Windows.Forms.Button
    $closeBtn.Text = "Close"
    $closeBtn.Size = New-Object System.Drawing.Size(100, 34)
    $closeBtn.Location = New-Object System.Drawing.Point(230, 356)
    $closeBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $closeBtn.FlatAppearance.BorderSize = 0
    $closeBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $closeBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $closeBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $closeBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    # Close ONLY this window. The timer keeps running and can be reopened
    # from the list. GetNewClosure is required for $form in PowerShell 5.1;
    # without it the handler throws on a null $form and can kill the app.
    $closeBtn.Add_Click({
        try { $form.Close() } catch { try { $form.Dispose() } catch { } }
    }.GetNewClosure())
    $form.Controls.Add($closeBtn)

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 500

    $refreshDisplay = {
        if ($form.IsDisposed) { return }
        $curEntry = $Machine.State[$taskId]
        $state = Get-PmTaskTimerState -Entry $curEntry
        $sec = Get-PmTaskTimerElapsedSeconds -Entry $curEntry
        $lblElapsed.Text = Format-JobTimerElapsed -Seconds $sec

        switch ($state) {
            'running' {
                $lblState.Text = "Running"; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
                $lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
                $pauseResumeBtn.Text = "Pause"; $pauseResumeBtn.BackColor = [System.Drawing.Color]::FromArgb(243,156,18)
                $pauseResumeBtn.Visible = $true; $finishBtn.Visible = $true
                $resetBtn.Visible = $false; $cancelTimerBtn.Visible = $true
				$startBtn.Visible = $false
            }
            'paused' {
                $lblState.Text = "Paused"; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(243,156,18)
                $lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(160,160,160)
                $pauseResumeBtn.Text = "Resume"; $pauseResumeBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
                $pauseResumeBtn.Visible = $true; $finishBtn.Visible = $true
                $resetBtn.Visible = $false; $cancelTimerBtn.Visible = $true
				$startBtn.Visible = $false
            }
            'finished' {
                $lblState.Text = "Finished"; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(39,174,96)
                $lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
                $pauseResumeBtn.Visible = $false; $finishBtn.Visible = $false
                $resetBtn.Visible = $true; $cancelTimerBtn.Visible = $false
				$startBtn.Visible = $false
            }
			default {
				$lblState.Text = "Idle — not started"; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
				$lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(160,160,160)
				$pauseResumeBtn.Visible = $false; $finishBtn.Visible = $false
				$resetBtn.Visible = $false; $cancelTimerBtn.Visible = $false
				$startBtn.Visible = $true
			}
        }

        $info = @()
        if ($curEntry -and $curEntry.TimerStartedAt) {
            try { $info += "Started: $(([DateTime]::Parse("$($curEntry.TimerStartedAt)")).ToString('HH:mm:ss'))" } catch { }
        }
        if ($curEntry -and $null -ne $curEntry.CustomTimeMin) { $info += "Actual: $($curEntry.CustomTimeMin) min" }
        $pt = 0; if ($curEntry) { [void][int]::TryParse("$($curEntry.TimerPausedTotalSecs)", [ref]$pt) }
        if ($pt -gt 0) { $info += "Paused: $([Math]::Round($pt / 60.0, 1)) min" }
        $lblInfo.Text = ($info -join "     ")
    }.GetNewClosure()

    $pauseResumeBtn.Add_Click({
        try {
            $curEntry = $Machine.State[$taskId]
            $state = Get-PmTaskTimerState -Entry $curEntry
            if ($state -eq 'running')  { Pause-PmTaskTimer  -Machine $Machine -Task $Task }
            elseif ($state -eq 'paused') { Resume-PmTaskTimer -Machine $Machine -Task $Task }
            Refresh-PmTaskRow -Machine $Machine -Task $Task
            & $refreshDisplay
        } catch { Write-Log "PM timer pause/resume error: $($_.Exception.Message)" }
    }.GetNewClosure())

    $finishBtn.Add_Click({
        try {
            $curEntry = $Machine.State[$taskId]
            $state = Get-PmTaskTimerState -Entry $curEntry
            if ($state -notin @('running','paused')) { return }
            $sec = Get-PmTaskTimerElapsedSeconds -Entry $curEntry
            $hms = Format-JobTimerElapsed -Seconds $sec
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "Finish this timer?`r`n`r`nWorked time: $hms`r`n`r`nThis will OVERWRITE the task's actual time (CustomTimeMin) with the rounded minutes.",
                "Finish PM Task Timer",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            Finish-PmTaskTimer -Machine $Machine -Task $Task
            Refresh-PmTaskRow -Machine $Machine -Task $Task
            & $refreshDisplay
        } catch { Write-Log "PM timer finish error: $($_.Exception.Message)" }
    }.GetNewClosure())

    $resetBtn.Add_Click({
        try {
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "Reset this timer? The actual time stays at its current value.",
                "Reset PM Task Timer",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            Reset-PmTaskTimer -Machine $Machine -Task $Task
            Refresh-PmTaskRow -Machine $Machine -Task $Task
            & $refreshDisplay
        } catch { Write-Log "PM timer reset error: $($_.Exception.Message)" }
    }.GetNewClosure())

    $cancelTimerBtn.Add_Click({
        try {
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "Cancel this timer?`r`n`r`nThe timer will reset to idle. Elapsed time will NOT be recorded.",
                "Cancel Timer",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            Reset-PmTaskTimer -Machine $Machine -Task $Task
            Refresh-PmTaskRow -Machine $Machine -Task $Task
            & $refreshDisplay
        } catch { Write-Log "PM timer cancel error: $($_.Exception.Message)" }
    }.GetNewClosure())

    $timer.Add_Tick({
        try { & $refreshDisplay }
        catch { Write-Log "PM timer display error: $($_.Exception.Message)" }
    }.GetNewClosure())
    $timer.Start()

    $form.Add_FormClosing({
        try { $timer.Stop() } catch { }
    }.GetNewClosure())

    $pmForms = $script:pmTaskTimerForms
    $form.Add_FormClosed({
        try { $timer.Stop(); $timer.Dispose() } catch { }
        if ($pmForms) { [void]$pmForms.Remove($formKey) }
    }.GetNewClosure())

    $script:pmTaskTimerForms[$formKey] = $form
    & $refreshDisplay
    Apply-UiTheme -Root $form
    $form.Show()
}

function Show-PmTaskEditor {
    param($Machine, $Task)

    $state = $Machine.State[$Task.ItemNo]
    if (-not $state) { $state = @{ Selected = $false; CustomTimeMin = $null } }
    $defaultTime = if ($null -ne $state.CustomTimeMin) { [int]$state.CustomTimeMin } else { [int]$Task.EstTimeMin }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "$($Task.ItemNo) — $($Task.Component)"
    $form.Size = New-Object System.Drawing.Size(940, 720)
    $form.MinimumSize = New-Object System.Drawing.Size(720, 500)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 32)
    $cancelBtn.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 200), 10)
    $cancelBtn.Anchor = 'Top,Right'
    $cancelBtn.FlatStyle = 'Flat'
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = 'Hand'
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "Save"
    $okBtn.Size = New-Object System.Drawing.Size(100, 32)
    $okBtn.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 104), 10)
    $okBtn.Anchor = 'Top,Right'
    $okBtn.FlatStyle = 'Flat'
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Cursor = 'Hand'
    $okBtn.Add_Click({
        $form.Tag = [PSCustomObject]@{
            Selected      = [bool]$chkDone.Checked
            CustomTimeMin = if ($chkOverride.Checked) { [int]$numTime.Value } else { $null }
        }
        $form.Close()
    })
    $btnBar.Controls.Add($okBtn)

    # View the task instruction as formatted HTML (in-app viewer) instead of
    # the plain-text box.
    $viewInstBtn = New-Object System.Windows.Forms.Button
    $viewInstBtn.Text = "View as Formatted"
    $viewInstBtn.Size = New-Object System.Drawing.Size(150, 32)
    $viewInstBtn.Location = New-Object System.Drawing.Point(12, 10)
    $viewInstBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $viewInstBtn.FlatAppearance.BorderSize = 0
    $viewInstBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $viewInstBtn.ForeColor = [System.Drawing.Color]::White
    $viewInstBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $viewInstBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $viewInstBtn.Add_Click({
        $doc = '<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"></head><body style="font-family:Segoe UI, Arial, sans-serif; font-size:12pt; margin:16px;">' + "$($Task.InstructionHtml)" + '</body></html>'
        Show-PmHtmlViewer -Title "Instruction — $($Task.ItemNo) $($Task.Component)" -Html $doc
    }.GetNewClosure())
    $btnBar.Controls.Add($viewInstBtn)

    # Top: metadata block
    $top = New-Object System.Windows.Forms.Panel
    $top.Dock = 'Top'
    $top.Height = 160
    $top.BackColor = [System.Drawing.Color]::White
    $top.Padding = New-Object System.Windows.Forms.Padding(14)
    $form.Controls.Add($top)

    $meta = New-Object System.Windows.Forms.Label
    $meta.Dock = 'Fill'
    $meta.Font = New-Object System.Drawing.Font("Consolas", 9)
    $meta.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $meta.Text = @(
        "Machine:      $($Machine.MachineId)"
        "Item No:      $($Task.ItemNo)"
        "Component:    $($Task.Component)"
        "Power State:  $($Task.PowerState)"
        "Min Skill:    $($Task.MinSkillLevel)"
        "Due Date:     $($Task.DueDate)"
        "Est. Time:    $($Task.EstTimeMin) min"
    ) -join "`r`n"
    $top.Controls.Add($meta)

    # Middle: edit controls
    $mid = New-Object System.Windows.Forms.Panel
    $mid.Dock = 'Top'
    $mid.Height = 56
    $mid.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Controls.Add($mid)

    $chkDone = New-Object System.Windows.Forms.CheckBox
    $chkDone.Text = "Completed"
    $chkDone.Location = New-Object System.Drawing.Point(14, 16)
    $chkDone.Size = New-Object System.Drawing.Size(120, 24)
    $chkDone.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $chkDone.Checked = [bool]$state.Selected
    $mid.Controls.Add($chkDone)

    $chkOverride = New-Object System.Windows.Forms.CheckBox
    $chkOverride.Text = "Override est. time:"
    $chkOverride.Location = New-Object System.Drawing.Point(180, 16)
    $chkOverride.Size = New-Object System.Drawing.Size(160, 24)
    $chkOverride.Checked = ($null -ne $state.CustomTimeMin)
    $mid.Controls.Add($chkOverride)

    $numTime = New-Object System.Windows.Forms.NumericUpDown
    $numTime.Location = New-Object System.Drawing.Point(346, 17)
    $numTime.Size = New-Object System.Drawing.Size(80, 24)
    $numTime.Minimum = 0
    $numTime.Maximum = 9999
    $numTime.Value = [Math]::Min(9999, [Math]::Max(0, $defaultTime))
    $numTime.Enabled = $chkOverride.Checked
    $mid.Controls.Add($numTime)

    $lblMin = New-Object System.Windows.Forms.Label
    $lblMin.Text = "min"
    $lblMin.Location = New-Object System.Drawing.Point(432, 20)
    $lblMin.Size = New-Object System.Drawing.Size(30, 22)
    $mid.Controls.Add($lblMin)

    $chkOverride.Add_CheckedChanged({ $numTime.Enabled = $chkOverride.Checked })

    # Instructions
    $lblInst = New-Object System.Windows.Forms.Label
    $lblInst.Text = "Task Statement and Instruction"
    $lblInst.Dock = 'Top'
    $lblInst.Height = 24
    $lblInst.Padding = New-Object System.Windows.Forms.Padding(14, 4, 0, 0)
    $lblInst.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblInst.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblInst)

    $txtInst = New-Object System.Windows.Forms.TextBox
    $txtInst.Multiline = $true
    $txtInst.ReadOnly = $true
    $txtInst.ScrollBars = 'Both'
    $txtInst.WordWrap = $true
    $txtInst.Dock = 'Fill'
    $txtInst.Font = New-Object System.Drawing.Font("Consolas", 9)
    $txtInst.BackColor = [System.Drawing.Color]::White
    $txtInst.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $txtInst.Text = "$($Task.InstructionText)"
    $form.Controls.Add($txtInst)
    $txtInst.BringToFront()

    $form.AcceptButton = $okBtn
    $form.CancelButton = $cancelBtn

    Apply-UiTheme -Root $form
    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function Get-PmTaskRowColor {
    # Returns a [System.Drawing.Color] for the row, or $null to leave default.
    #  overdue + Power Off -> orange
    #  overdue + Power On  -> green
    #  future  (either)    -> yellow
    param($Task, [DateTime]$Today)

    if ([string]::IsNullOrWhiteSpace($Task.DueDate)) { return $null }

    $due = [DateTime]::MinValue
    try { $due = [DateTime]$Task.DueDate } catch { return $null }

    $overdue   = $due.Date -le $Today.Date
    $isPowerOn = ($Task.PowerState -eq 'Power On')

    if ($overdue) {
        if ($isPowerOn) { return [System.Drawing.Color]::FromArgb(200, 235, 200) }   # green
        else            { return [System.Drawing.Color]::FromArgb(255, 205, 155) }   # orange
    } else {
        return [System.Drawing.Color]::FromArgb(255, 245, 190)                        # yellow
    }
}

function Set-PmTaskRowColors {
    param($Item, $RowColor, [bool]$TimeIsOverridden)

    if ($null -ne $RowColor) {
        $Item.UseItemStyleForSubItems = $false
        foreach ($sub in $Item.SubItems) { $sub.BackColor = $RowColor }
    }
    if ($TimeIsOverridden) {
        $Item.UseItemStyleForSubItems = $false
        $Item.SubItems[6].ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
        $Item.SubItems[6].Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    }
}

function Sync-PmArchive {
    # Parses non-canonical HTML in the archive, renames to the canonical
    # schema, writes the companion .json.  Canonical files with a matching
    # .json are skipped.  Duplicates are collapsed onto the canonical name.
    # Returns a small summary object.
    $dir = Get-PmArchiveDir
    if (-not (Test-Path $dir)) { return [PSCustomObject]@{ Processed = 0; Removed = 0 } }

    $processed = 0
    $schemaPattern = '^([A-Za-z0-9]+)_([A-Za-z0-9]+)_([A-Za-z0-9]+)_(\d{4}-\d{2}-\d{2})\.html$'

    # --- Phase 1: parse any HTML that isn't yet canonically named ---
    foreach ($htmlFile in @(Get-ChildItem -Path $dir -Filter "*.html" -File)) {
        $companionJson = Join-Path $dir ($htmlFile.BaseName + ".json")
        $isCanonical = ($htmlFile.Name -match $schemaPattern) -and (Test-Path $companionJson)
        if ($isCanonical) { continue }

        try {
            Write-Log "Sync-PmArchive: parsing $($htmlFile.Name)"
            $parsed = ConvertFrom-PmChecklist -HtmlPath $htmlFile.FullName

            $dateStamp = (Get-Date).ToString("yyyy-MM-dd")
            if (-not [string]::IsNullOrWhiteSpace($parsed.Meta.ChecklistDate)) {
                try { $dateStamp = ([DateTime]$parsed.Meta.ChecklistDate).ToString("yyyy-MM-dd") } catch {}
            }
            $acr = if ($parsed.Meta.Acronym)     { ($parsed.Meta.Acronym     -replace '[^\w]', '') } else { 'UNKNOWN' }
            $mno = if ($parsed.Meta.EquipmentNo) { ($parsed.Meta.EquipmentNo -replace '[^\w]', '') } else { '0' }
            $cn  = if ($parsed.Meta.ChecklistNo) { ($parsed.Meta.ChecklistNo -replace '[^\w]', '') } else { '0' }
            $baseName = "${acr}_${mno}_${cn}_${dateStamp}"

            $targetHtml = Join-Path $dir "$baseName.html"
            $targetJson = Join-Path $dir "$baseName.json"

            if ($htmlFile.FullName -ne $targetHtml) {
                # Overwrite — no timestamp suffixes, ever.
                if (Test-Path $targetHtml) { Remove-Item -Path $targetHtml -Force }
                Move-Item -Path $htmlFile.FullName -Destination $targetHtml -Force
            }
            $parsed | ConvertTo-Json -Depth 12 | Set-Content -Path $targetJson -Encoding UTF8
            Write-Log "Sync-PmArchive: imported -> $baseName"
            $processed++
        } catch {
            Write-Log "Sync-PmArchive: FAILED on $($htmlFile.Name): $($_.Exception.Message)"
        }
    }

    # --- Phase 2: collapse duplicate JSONs that share a logical identity ---
    $removed = 0
    $groups = @{}

    foreach ($jf in @(Get-ChildItem -Path $dir -Filter "*.json" -File -Exclude "*.session.json")) {        try {
            $data = Get-Content -Path $jf.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
            $acr = ($data.Meta.Acronym     -replace '[^\w]', '')
            $mno = ($data.Meta.EquipmentNo -replace '[^\w]', '')
            $cn  = ($data.Meta.ChecklistNo -replace '[^\w]', '')
            $dateStamp = (Get-Date).ToString("yyyy-MM-dd")
            if (-not [string]::IsNullOrWhiteSpace($data.Meta.ChecklistDate)) {
                try { $dateStamp = ([DateTime]$data.Meta.ChecklistDate).ToString("yyyy-MM-dd") } catch {}
            }
            $key = "${acr}_${mno}_${cn}_${dateStamp}"
            if (-not $groups.ContainsKey($key)) { $groups[$key] = @() }
            $groups[$key] += $jf
        } catch {
            # Unparseable JSON — mark for deletion
            if (-not $groups.ContainsKey('__orphan__')) { $groups['__orphan__'] = @() }
            $groups['__orphan__'] += $jf
        }
    }

    foreach ($key in $groups.Keys) {
        $files = @($groups[$key] | Sort-Object -Property LastWriteTime -Descending)

        if ($key -eq '__orphan__') {
            foreach ($f in $files) {
                Remove-Item -Path $f.FullName -Force -ErrorAction SilentlyContinue
                $removed++
            }
            continue
        }

        $canonicalJson = Join-Path $dir "$key.json"
        $canonicalHtml = Join-Path $dir "$key.html"

        # Pick the newest JSON; if it isn't at the canonical path, move it there
        $newest = $files[0]
        if ($newest.FullName -ne $canonicalJson) {
            if (Test-Path $canonicalJson) { Remove-Item -Path $canonicalJson -Force }
            Move-Item -Path $newest.FullName -Destination $canonicalJson -Force
        }

        # Delete every other JSON in the group
        foreach ($f in $files | Select-Object -Skip 1) {
            Remove-Item -Path $f.FullName -Force -ErrorAction SilentlyContinue
            $removed++
        }

        # Do the same for HTMLs that share this base name (with or without suffix)
        $htmlCandidates = @(Get-ChildItem -Path $dir -Filter "$key*.html" -File |
                            Sort-Object -Property LastWriteTime -Descending)
        if ($htmlCandidates.Count -gt 0) {
            $newestHtml = $htmlCandidates[0]
            if ($newestHtml.FullName -ne $canonicalHtml) {
                if (Test-Path $canonicalHtml) { Remove-Item -Path $canonicalHtml -Force }
                Move-Item -Path $newestHtml.FullName -Destination $canonicalHtml -Force
            }
            foreach ($f in $htmlCandidates | Select-Object -Skip 1) {
                Remove-Item -Path $f.FullName -Force -ErrorAction SilentlyContinue
                $removed++
            }
        }
    }

    Write-Log "Sync-PmArchive: processed=$processed removed=$removed"
    return [PSCustomObject]@{ Processed = $processed; Removed = $removed }
}

function Open-PmArchivedHtml {
    # Opens an archived PM checklist (the eMARS/eCBM "print checklist"
    # page) in the in-app viewer instead of launching a browser.
    param([string]$Path)
    if (-not (Test-Path $Path)) {
        [System.Windows.Forms.MessageBox]::Show("Archived HTML not found:`n$Path", "Missing File", "OK", "Warning")
        return
    }
    Show-PmHtmlViewer -Title "PM Checklist — $([System.IO.Path]::GetFileNameWithoutExtension($Path))" -Path $Path
}

# ============================================================
# Work Tracking — Breaks + Work Budget
# ============================================================

# Initialised once; the PM Checklist sub-tab will later set this.
if ($null -eq $script:pmTotalSelectedHours) { $script:pmTotalSelectedHours = 0.0 }

# Canonical break types, in chronological order through a shift.
# Must stay in sync with Get-ConfiguredBreakSchedule below.
# Legacy names kept at the bottom so old records still round-trip cleanly
# through the editor.
$script:breakTypes = @(
    'Startup',
    'Paid Break 1',
    'Lunch',
    'Wash-up (lunch)',
    'Paid Break 2',
    'Wash-up (end)',
    'Paperwork',
    'Paid Break',
    'Wash-up',
    'End-of-Day Wash-up',
    'Other'
)

function Get-StandingWorkOrdersPath {
    $jobsPath = Get-JobsFilePath
    $dir = Split-Path $jobsPath -Parent
    return (Join-Path $dir "StandingWorkOrders.json")
}

function Get-FiscalYearKey {
    # USPS fiscal year begins Oct 1.  Oct 2026 – Sep 2027 => "FY2027".
    param([DateTime]$Date)
    $fy = if ($Date.Month -ge 10) { $Date.Year + 1 } else { $Date.Year }
    return "FY$fy"
}

function Get-StandingWorkOrderCache {
    # Returns a hashtable keyed by FY string, each value a hashtable of
    # acronym -> standing WO number.
    $path = Get-StandingWorkOrdersPath
    if (-not (Test-Path $path)) { return @{} }
    try {
        $raw = Get-Content -Path $path -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return @{} }
        $data = $raw | ConvertFrom-Json
        $out = @{}
        if ($data) {
            foreach ($fyProp in $data.PSObject.Properties) {
                $inner = @{}
                foreach ($aProp in $fyProp.Value.PSObject.Properties) {
                    $inner[$aProp.Name] = "$($aProp.Value)"
                }
                $out[$fyProp.Name] = $inner
            }
        }
        return $out
    } catch {
        Write-Log "Get-StandingWorkOrderCache: $($_.Exception.Message)"
        return @{}
    }
}

function Save-StandingWorkOrderCache {
    param([hashtable]$Cache)

    $path = Get-StandingWorkOrdersPath
    $dir  = Split-Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $tmp = "$path.tmp"
    try {
        $obj = [ordered]@{}
        foreach ($fy in ($Cache.Keys | Sort-Object)) {
            $inner = [ordered]@{}
            foreach ($acr in ($Cache[$fy].Keys | Sort-Object)) {
                $inner[$acr] = "$($Cache[$fy][$acr])"
            }
            $obj[$fy] = $inner
        }
        ($obj | ConvertTo-Json -Depth 6) | Set-Content -Path $tmp -Encoding UTF8
        Move-Item -Path $tmp -Destination $path -Force
        return $true
    } catch {
        Write-Log "Save-StandingWorkOrderCache: $($_.Exception.Message)"
        if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
        return $false
    }
}

function Update-StandingWorkOrderCacheFromWorksheet {
    # Learns acronym -> WO for the day's REACTIVE MAINTENANCE standing rows.
    # A standing row is Ty=W, Acronym-CL=ADMIN-AA, and Description contains
    # "REACTIVE".  The machine-type acronym lives in the Equip No column.
    param($Worksheet, [DateTime]$Date)

    if ($null -eq $Worksheet -or $null -eq $Worksheet.Rows) { return 0 }

    $fy = Get-FiscalYearKey -Date $Date
    $cache = Get-StandingWorkOrderCache
    if (-not $cache.ContainsKey($fy)) { $cache[$fy] = @{} }

    $added = 0
    foreach ($row in @($Worksheet.Rows)) {
        if ("$($row.Acronym)"   -ne 'ADMIN') { continue }
        if ("$($row.ClassCode)" -ne 'AA')    { continue }

        $desc = "$($row.Description)".ToUpper()
        if ($desc -notmatch 'REACTIVE') { continue }

        $acr = "$($row.Equipment)".ToUpper()
        $wo  = "$($row.WorkOrderNo)"
        if ([string]::IsNullOrWhiteSpace($acr) -or [string]::IsNullOrWhiteSpace($wo)) { continue }

        if (-not $cache[$fy].ContainsKey($acr)) {
            $cache[$fy][$acr] = $wo
            $added++
        }
    }

    if ($added -gt 0) {
        Save-StandingWorkOrderCache -Cache $cache | Out-Null
        Write-Log "StandingWorkOrders: learned $added entries for $fy"
    }
    return $added
}

function Test-AutoWorksheetRow {
    # True for rows created by Sync-WorksheetJobHours (job-derived rows),
    # whether or not they carry the AutoRow flag.  Older versions of this
    # script omitted the flag on work-order rows, which let stale rows be
    # re-imported into Jobs.json as phantom duplicates.
    param($Row)

    if ($null -eq $Row) { return $false }
    if ($Row.PSObject.Properties['AutoRow'] -and $Row.AutoRow) { return $true }

    # Fingerprint of the job-derived templates (reactive and WO variants).
    # eDAC rows are created with NeedsAudit=$false, so they can never match.
    if ("$($Row.WorkCode)"  -ne '07') { return $false }
    if ("$($Row.Route)"     -ne '#')  { return $false }
    if ("$($Row.Frequency)" -ne '`')  { return $false }
    if ("$($Row.Priority)"  -ne 'D')  { return $false }
    $est = 0.0
    [void][double]::TryParse("$($Row.EstimatedHrs)", [ref]$est)
    if ($est -gt 0) { return $false }
    if (-not [string]::IsNullOrWhiteSpace("$($Row.ChecklistNo)"))   { return $false }
    if (-not [string]::IsNullOrWhiteSpace("$($Row.PmDescription)")) { return $false }
    if (-not ($Row.PSObject.Properties['NeedsAudit'] -and $Row.NeedsAudit)) { return $false }
    return $true
}

function Sync-WorksheetJobHours {
    # Applies today's reactive calls and work orders to the worksheet.
    #
    # Reactive calls aggregate by machine-type acronym into the
    # "<ACRONYM> REACTIVE MAINTENANCE" standing row's ActualTime.  If no
    # standing row exists, one is appended with a placeholder WO.
    #
    # Work orders land on their own row keyed on WorkOrderNo.
    #
    # Idempotent: values are SET to the summed hours, not added.
    param($Worksheet, [DateTime]$Date)

    if ($null -eq $Worksheet -or $null -eq $Worksheet.Rows) { return }

    $jobs = ConvertTo-FlatArray -Source (Get-Jobs)
	
	   # ---- Build the set of WO#s that should exist as rows ----
    $currentWos = @{}
    foreach ($job in @($jobs)) {
        if ($null -eq $job) { continue }
        if ("$($job.kind)" -ne 'workorder') { continue }
        $jd = $null
        if ($job.createdAt) { try { $jd = ([DateTime]$job.createdAt).Date } catch { } }
        if (-not $jd -or $jd -ne $Date.Date) { continue }
        $wo = "$($job.workOrderNo)"
        if ([string]::IsNullOrWhiteSpace($wo)) { continue }
        $currentWos[$wo] = $true
    }

    # ---- Prune our own auto-added rows whose WO# is no longer live ----
    $kept = New-Object System.Collections.ArrayList
    foreach ($row in @($Worksheet.Rows)) {
        $isAuto = Test-AutoWorksheetRow -Row $row
        if ($isAuto) {
            $rwo = "$($row.WorkOrderNo)"
            if (-not $currentWos.ContainsKey($rwo)) {
                Write-Log "Sync-WorksheetJobHours: pruning stale auto row WO=$rwo"
                continue
            }
        }
        [void]$kept.Add($row)
    }
    $Worksheet.Rows = $kept.ToArray()

    # ---- Aggregate reactive calls by machine-type acronym ----
    $reactiveByAcr = @{}
    foreach ($job in @($jobs)) {
        if ($null -eq $job) { continue }
        if ("$($job.kind)" -ne 'reactive') { continue }
        $jd = $null
        if ($job.createdAt) { try { $jd = ([DateTime]$job.createdAt).Date } catch { } }
        if (-not $jd -or $jd -ne $Date.Date) { continue }

        $mid = "$($job.machineId)"
        $acr = ($mid -split '\s+')[0].ToUpper()
        if ([string]::IsNullOrWhiteSpace($acr)) { continue }

        $h = Get-JobHours $job
        if ($null -eq $h) { $h = 0.0 }

        if (-not $reactiveByAcr.ContainsKey($acr)) { $reactiveByAcr[$acr] = 0.0 }
        $reactiveByAcr[$acr] = [Math]::Round($reactiveByAcr[$acr] + [double]$h, 2)
    }

    # ---- Apply reactive hours ----
    $fy    = Get-FiscalYearKey -Date $Date
    $cache = Get-StandingWorkOrderCache
    $fyMap = if ($cache.ContainsKey($fy)) { $cache[$fy] } else { @{} }

    foreach ($acr in $reactiveByAcr.Keys) {
        $hours = $reactiveByAcr[$acr]

        $target = $null
        foreach ($row in @($Worksheet.Rows)) {
            if ("$($row.Acronym)"   -ne 'ADMIN') { continue }
            if ("$($row.ClassCode)" -ne 'AA')    { continue }
            if ("$($row.Equipment)".ToUpper() -ne $acr) { continue }
            if ("$($row.Description)".ToUpper() -notmatch 'REACTIVE') { continue }
            $target = $row
            break
        }

        if ($target) {
            if ($target.ManualOverride) {
                Write-Log "Sync-WorksheetJobHours: reactive $acr has manual override ($($target.ActualTime) h); skipping."
                continue
            }
            if ("$($target.WorkOrderNo)" -eq 'NEW' -and $fyMap.ContainsKey($acr)) {
                $target.WorkOrderNo = "$($fyMap[$acr])"
            }
            $target.ActualTime     = [Math]::Round($hours, 2)
            $target.AutoValue      = [Math]::Round($hours, 2)
            $target.ManualOverride = $false
        } else {
            $wo = if ($fyMap.ContainsKey($acr)) { "$($fyMap[$acr])" } else { 'NEW' }
            $newRow = [PSCustomObject]@{
                RowType        = 'W'
                WorkOrderNo    = $wo
                WorkCode       = '07'
                Acronym        = 'ADMIN'
                ClassCode      = 'AA'
                Equipment      = $acr
                Route          = '#'
                Frequency      = '`'
                Priority       = 'D'
                DueDate        = ''
                Description    = "$acr REACTIVE MAINTENANCE"
                ChecklistNo    = ''
                EstimatedHrs   = 0.0
                PmDescription  = ''
                ActualTime     = [Math]::Round($hours, 2)
                AutoValue      = [Math]::Round($hours, 2)
                ManualOverride = $false
                NeedsAudit     = $true
                AutoRow        = $true
            }
            $Worksheet.Rows = @($Worksheet.Rows) + $newRow
        }
    }

    # ---- Apply work-order hours (one row per WO#) ----
    foreach ($job in @($jobs)) {
        if ($null -eq $job) { continue }
        if ("$($job.kind)" -ne 'workorder') { continue }
        $jd = $null
        if ($job.createdAt) { try { $jd = ([DateTime]$job.createdAt).Date } catch { } }
        if (-not $jd -or $jd -ne $Date.Date) { continue }

        $wo = "$($job.workOrderNo)"
        if ([string]::IsNullOrWhiteSpace($wo)) { continue }

        $h = Get-JobHours $job
        if ($null -eq $h) { $h = 0.0 }

        $target = $null
        foreach ($row in @($Worksheet.Rows)) {
            if ("$($row.WorkOrderNo)" -eq $wo) { $target = $row; break }
        }

        if ($target) {
            if ($target.ManualOverride) {
                Write-Log "Sync-WorksheetJobHours: WO $wo has manual override ($($target.ActualTime) h); skipping."
                continue
            }
            $target.ActualTime     = [Math]::Round([double]$h, 2)
            $target.AutoValue      = [Math]::Round([double]$h, 2)
            $target.ManualOverride = $false
        } else {
            $mid   = "$($job.machineId)"
            $parts = @($mid -split '\s+')
            $acr   = if ($parts.Count -ge 1) { $parts[0].ToUpper() } else { '' }
            $mno   = if ($parts.Count -ge 2) { $parts[1] }           else { '' }

            $newRow = [PSCustomObject]@{
                RowType        = 'W'
                WorkOrderNo    = $wo
                WorkCode       = '07'
                Acronym        = $acr
                ClassCode      = ''
                Equipment      = $mno
                Route          = '#'
                Frequency      = '`'
                Priority       = 'D'
                DueDate        = ''
                Description    = "$($job.description)"
                ChecklistNo    = ''
                EstimatedHrs   = 0.0
                PmDescription  = ''
                ActualTime     = [Math]::Round([double]$h, 2)
                AutoValue      = [Math]::Round([double]$h, 2)
                ManualOverride = $false
                NeedsAudit     = $true
                AutoRow        = $true
            }
            $Worksheet.Rows = @($Worksheet.Rows) + $newRow
        }
    }
}

function Get-BreaksFilePath {
    $jobsPath = Get-JobsFilePath
    $dir = Split-Path $jobsPath -Parent
    return (Join-Path $dir "Breaks.json")
}

function Get-Breaks {
    $path = Get-BreaksFilePath
    if (-not (Test-Path $path)) { return ,@() }
    try {
        $raw = Get-Content -Path $path -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return ,@() }
        $data = $raw | ConvertFrom-Json
        if ($null -eq $data) { return ,@() }
        return ,@($data)
    } catch {
        Write-Log "Error reading breaks: $($_.Exception.Message)"
        return ,@()
    }
}

function Save-Breaks {
    param([array]$Breaks)

    $path = Get-BreaksFilePath
    $dir  = Split-Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $tmp = "$path.tmp"
    try {
        $arr = if ($null -eq $Breaks) { @() } else { @($Breaks) }
        $json = if ($arr.Count -eq 0) { "[]" } else {
            $j = ConvertTo-Json -InputObject $arr -Depth 8
            if (-not $j.TrimStart().StartsWith('[')) { $j = "[$j]" }
            $j
        }
        $json | Set-Content -Path $tmp -Encoding UTF8
        Move-Item -Path $tmp -Destination $path -Force
        Write-Log "Save-Breaks: wrote $($arr.Count) break(s)"
        return $true
    } catch {
        Write-Log "Error saving breaks: $($_.Exception.Message)"
        if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
        return $false
    }
}

function Get-TodaysBreaks {
    $today = (Get-Date).ToString("yyyy-MM-dd")
    $all = Get-Breaks
    return @($all | Where-Object { "$($_.date)" -eq $today })
}

function Get-ConfiguredBreakSchedule {
    # Returns the day's break schedule from WorkBudget config, filtered to
    # entries with a nonzero duration.  Order is chronological.
    # Used both to seed today's placeholder rows and (later) to detect
    # missed breaks.
    $wb = $script:config.WorkTracking.WorkBudget
    if (-not $wb) { return @() }

    $out = @()
    $v = 0.0

    if ([double]::TryParse("$($wb.StartupMinutes)", [ref]$v) -and $v -gt 0) {
        $out += [PSCustomObject]@{ Type = 'Startup'; DefaultMinutes = $v }
    }
    $pbm = @($wb.PaidBreaksMinutes)
    if ($pbm.Count -ge 1) {
        $v = 0.0
        if ([double]::TryParse("$($pbm[0])", [ref]$v) -and $v -gt 0) {
            $out += [PSCustomObject]@{ Type = 'Paid Break 1'; DefaultMinutes = $v }
        }
    }
    $v = 0.0
    if ([double]::TryParse("$($wb.LunchMinutes)", [ref]$v) -and $v -gt 0) {
        $out += [PSCustomObject]@{ Type = 'Lunch'; DefaultMinutes = $v }
    }
    $v = 0.0
    if ([double]::TryParse("$($wb.WashupMinutes)", [ref]$v) -and $v -gt 0) {
        $out += [PSCustomObject]@{ Type = 'Wash-up (lunch)'; DefaultMinutes = $v }
    }
    if ($pbm.Count -ge 2) {
        $v = 0.0
        if ([double]::TryParse("$($pbm[1])", [ref]$v) -and $v -gt 0) {
            $out += [PSCustomObject]@{ Type = 'Paid Break 2'; DefaultMinutes = $v }
        }
    }
    $v = 0.0
    if ([double]::TryParse("$($wb.EndOfDayWashupMinutes)", [ref]$v) -and $v -gt 0) {
        $out += [PSCustomObject]@{ Type = 'Wash-up (end)'; DefaultMinutes = $v }
    }
    $v = 0.0
    if ([double]::TryParse("$($wb.PaperworkMinutes)", [ref]$v) -and $v -gt 0) {
        $out += [PSCustomObject]@{ Type = 'Paperwork'; DefaultMinutes = $v }
    }

    return @($out)
}

function Initialize-TodaysBreaks {
    # Ensures each configured break type has a row for today.  Existing
    # rows (placeholders or filled in) are left untouched.  Returns the
    # number of rows added.
    $today = (Get-Date).ToString("yyyy-MM-dd")
    $all = Get-Breaks
    if ($null -eq $all) { $all = @() }

    $existingTypes = @{}
    foreach ($b in $all) {
        if ("$($b.date)" -ne $today) { continue }
        $t = "$($b.type)"
        if (-not [string]::IsNullOrWhiteSpace($t)) { $existingTypes[$t] = $true }
    }

    $schedule = @(Get-ConfiguredBreakSchedule)
    if ($schedule.Count -eq 0) { return 0 }

    $added = 0
    foreach ($item in $schedule) {
        if ($existingTypes.ContainsKey($item.Type)) { continue }
        $all += [PSCustomObject]@{
            id          = [guid]::NewGuid().ToString()
            date        = $today
            startTime   = ''
            durationMin = 0
            type        = $item.Type
            notes       = ''
        }
        $added++
    }

    if ($added -gt 0) {
        Save-Breaks -Breaks $all | Out-Null
        Write-Log "Initialize-TodaysBreaks: seeded $added placeholder row(s) for $today"
    }
    return $added
}

function Test-MissedBreaksForDate {
    param([DateTime]$Date)
    $sched = @(Get-ConfiguredBreakSchedule)
    if ($sched.Count -eq 0) { return ,@() }
    $dateStr = $Date.ToString("yyyy-MM-dd")
    $all = Get-Breaks
    if ($null -eq $all) { return ,@() }

    # Map type -> state: -1 = in progress, 0 = untouched, >0 = logged
    $logged = @{}
    foreach ($b in $all) {
        if ("$($b.date)" -ne $dateStr) { continue }
        $d = 0; [void][int]::TryParse("$($b.durationMin)", [ref]$d)
        $hasStart = -not [string]::IsNullOrWhiteSpace("$($b.startTime)")
        $logged["$($b.type)"] = if ($hasStart -and $d -le 0) { -1 } else { $d }
    }

    $missed = @()
    foreach ($item in $sched) {
        if (-not $logged.ContainsKey($item.Type)) { continue }
        if ($logged[$item.Type] -ne 0) { continue }
        $missed += [PSCustomObject]@{ Type = $item.Type; ScheduledMin = [int]$item.DefaultMinutes }
    }
    return ,$missed
}

function Get-TodaysJobHours {
    $today = (Get-Date).ToString("yyyy-MM-dd")
    $total = 0.0
    foreach ($job in @(Get-Jobs)) {
        if ($null -eq $job) { continue }
        $jd = ''
        if ($job.createdAt) {
            try { $jd = ([DateTime]$job.createdAt).ToString("yyyy-MM-dd") }
            catch { $jd = "$($job.createdAt)".Split('T')[0] }
        }
        if ($jd -ne $today) { continue }
        $h = Get-JobHours $job
        if ($null -ne $h) { $total += $h }
    }
    return [Math]::Round($total, 2)
}

function Refresh-BreaksList {
    if (-not $script:breaksListView) { return }
    $script:breaksListView.BeginUpdate()
    try {
        $script:breaksListView.Items.Clear()
        foreach ($b in @(Get-TodaysBreaks)) {
            $dur = 0
            [void][int]::TryParse("$($b.durationMin)", [ref]$dur)
            $hasStart = -not [string]::IsNullOrWhiteSpace("$($b.startTime)")
            $state = if ($dur -gt 0) { 'complete' } elseif ($hasStart) { 'active' } else { 'placeholder' }

            # Columns: [Action] [Type] [Start] [Min] [Notes]
            $it = New-Object System.Windows.Forms.ListViewItem("")
            $it.SubItems.Add("$($b.type)")        | Out-Null
            $it.SubItems.Add("$($b.startTime)")   | Out-Null
            $it.SubItems.Add("$($b.durationMin)") | Out-Null
            $it.SubItems.Add("$($b.notes)")       | Out-Null
            $it.Tag = $b

            switch ($state) {
                'placeholder' {
                    $it.SubItems[0].Text = "Start"
                    $it.UseItemStyleForSubItems = $false
                    $it.SubItems[0].ForeColor = [System.Drawing.Color]::FromArgb(39,174,96)
                    $it.SubItems[0].Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
                    foreach ($i in 1..4) { $it.SubItems[$i].ForeColor = [System.Drawing.Color]::FromArgb(150, 160, 175) }
                }
                'active' {
                    $it.SubItems[0].Text = [string][char]0x25CF   # ●
                    $it.UseItemStyleForSubItems = $false
                    $it.SubItems[0].ForeColor = [System.Drawing.Color]::FromArgb(243,156,18)
                    $it.SubItems[0].Font = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
                    $it.SubItems[3].Text = "running"
                    $it.SubItems[3].ForeColor = [System.Drawing.Color]::FromArgb(243,156,18)
                }
            }
            $script:breaksListView.Items.Add($it) | Out-Null
        }
    } finally {
        $script:breaksListView.EndUpdate()
    }
}

function Refresh-WorkBudget {
    if (-not $script:wtBudgetLabel) { return }

    $wb = $script:config.WorkTracking.WorkBudget
    if (-not $wb) {
        $script:wtBudgetLabel.Text = "WorkBudget not configured."
        return
    }

    # --- Scheduled non-work (skip any component set to 0) ---
    $components = [ordered]@{
        'Lunch'             = [double]$wb.LunchMinutes
        'Wash-up (lunch)'   = [double]$wb.WashupMinutes
        'Startup'           = [double]$wb.StartupMinutes
        'Paid Break 1'      = if (@($wb.PaidBreaksMinutes).Count -ge 1) { [double]$wb.PaidBreaksMinutes[0] } else { 0 }
        'Paid Break 2'      = if (@($wb.PaidBreaksMinutes).Count -ge 2) { [double]$wb.PaidBreaksMinutes[1] } else { 0 }
        'Wash-up (end)'     = [double]$wb.EndOfDayWashupMinutes
        'Paperwork'         = [double]$wb.PaperworkMinutes
    }

    $nonWorkMin = 0
    foreach ($v in $components.Values) { $nonWorkMin += $v }
    $nonWorkH = $nonWorkMin / 60.0

    $target   = [double]$wb.WorkTargetHours
    $dayTotal = $target + $nonWorkH

    # --- Actuals for today ---
    $breakMin = 0
    foreach ($b in @(Get-TodaysBreaks)) { $breakMin += [int]$b.durationMin }
    $breakHrs = [Math]::Round($breakMin / 60.0, 2)

    $jobHours  = Get-TodaysJobHours
    $pmHours   = [double]$script:pmTotalSelectedHours
    $work      = [Math]::Round($jobHours + $pmHours, 2)
    $over      = [Math]::Round($work - $target, 2)
    $remaining = [Math]::Round($target - $work, 2)

    # --- Build text ---
    $lines = @()
    $lines += "Work Budget — $(Get-Date -Format 'yyyy-MM-dd')"
    $lines += ""
    $lines += "Scheduled non-work"
    foreach ($pair in $components.GetEnumerator()) {
        if ($pair.Value -le 0) {
            $lines += ("  {0,-18} {1,6}" -f $pair.Key, "  --")
        } else {
            $lines += ("  {0,-18} {1,6:F2} h" -f $pair.Key, ($pair.Value / 60.0))
        }
    }
    $lines += ("  {0,-18} {1,6:F2} h" -f "  Subtotal", $nonWorkH)
    $lines += ("  {0,-18} {1,6:F2} h" -f "  Work target", $target)
    $lines += ("  {0,-18} {1,6:F2} h" -f "  = Day total", $dayTotal)
    $lines += ""
    $lines += "Today so far"
    $lines += ("  PM tasks           {0,6:F2} h" -f $pmHours)
    $lines += ("  Reactive/WO        {0,6:F2} h" -f $jobHours)
    $lines += ("  Work total         {0,6:F2} h" -f $work)
    $lines += ("  Breaks logged      {0,6:F2} h" -f $breakHrs)
    $lines += "  -------------------------"
    if ($over -gt 0) {
        $lines += ("  OVER BY            {0,6:F2} h" -f $over)
    } else {
        $lines += ("  Remaining          {0,6:F2} h" -f $remaining)
    }

    # --- Grievance hint ---
    $grievance = $false
    if ($over -gt 0) {
        $grievance = $true
        $lines += ""
        $lines += "  ! Work has exceeded your $($target.ToString('F2'))h target."
        $lines += "    If non-work time was skipped to complete this"
        $lines += "    work, it may be grievance-worthy per your local"
        $lines += "    agreement. Note the skipped components and notify"
        $lines += "    your steward."
    }

    # --- Highlight over-day-length case (distinct from over-target) ---
    $grandTotal = $work + $breakHrs
    if ($grandTotal -gt $dayTotal) {
        $lines += ""
        $lines += ("  ! Total time {0:F2}h exceeds day length {1:F2}h." -f $grandTotal, $dayTotal)
    }

    $script:wtBudgetLabel.Text = ($lines -join "`r`n")
    if ($grievance) {
        $script:wtBudgetLabel.ForeColor = [System.Drawing.Color]::FromArgb(179,38,30)
    } else {
        $script:wtBudgetLabel.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    }
}

function Show-BreakTimerForm {
    param(
        [Parameter(Mandatory)][object]$BreakRecord,
        [Parameter(Mandatory)][int]$DefaultMinutes
    )

    $breakId   = "$($BreakRecord.id)"
    $startedAt = Get-Date
    $startHHmm = $startedAt.ToString('HH:mm')
    $totalSecs = $DefaultMinutes * 60

    # Persist start time NOW (durationMin stays 0 = "in progress")
    $rows = Get-Breaks
    if ($null -eq $rows) { $rows = @() }
    foreach ($b in $rows) { if ("$($b.id)" -eq $breakId) { $b.startTime = $startHHmm } }
    Save-Breaks -Breaks $rows | Out-Null
    if (Get-Command Refresh-BreaksList -ErrorAction SilentlyContinue) {
        try { Refresh-BreaksList } catch { }
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Break Timer — $($BreakRecord.type)"
    $form.Size = New-Object System.Drawing.Size(500, 380)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.ShowInTaskbar = $true
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblType = New-Object System.Windows.Forms.Label
    $lblType.Text = "$($BreakRecord.type)"
    $lblType.Location = New-Object System.Drawing.Point(12, 12)
    $lblType.Size = New-Object System.Drawing.Size(460, 36)
    $lblType.Font = New-Object System.Drawing.Font("Segoe UI", 18, [System.Drawing.FontStyle]::Bold)
    $lblType.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblType.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblType)

    $lblCountdown = New-Object System.Windows.Forms.Label
    $lblCountdown.Text = ("{0}:00" -f $DefaultMinutes)
    $lblCountdown.Location = New-Object System.Drawing.Point(12, 52)
    $lblCountdown.Size = New-Object System.Drawing.Size(460, 110)
    $lblCountdown.Font = New-Object System.Drawing.Font("Consolas", 56, [System.Drawing.FontStyle]::Bold)
    $lblCountdown.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $lblCountdown.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblCountdown)

    $lblStarted = New-Object System.Windows.Forms.Label
    $lblStarted.Text = "Started: $($startedAt.ToString('HH:mm:ss'))   Target: $DefaultMinutes min"
    $lblStarted.Location = New-Object System.Drawing.Point(12, 168)
    $lblStarted.Size = New-Object System.Drawing.Size(460, 22)
    $lblStarted.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblStarted.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    $form.Controls.Add($lblStarted)

    $lblElapsed = New-Object System.Windows.Forms.Label
    $lblElapsed.Text = "Elapsed: 0:00"
    $lblElapsed.Location = New-Object System.Drawing.Point(12, 194)
    $lblElapsed.Size = New-Object System.Drawing.Size(460, 26)
    $lblElapsed.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblElapsed.Font = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
    $lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblElapsed)

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Text = "You can keep using the app while this runs."
    $lblHint.Location = New-Object System.Drawing.Point(12, 224)
    $lblHint.Size = New-Object System.Drawing.Size(460, 20)
    $lblHint.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblHint.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
    $lblHint.ForeColor = [System.Drawing.Color]::FromArgb(160,170,185)
    $form.Controls.Add($lblHint)

    $alarmed = $false

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 500

    $doFinish = {
        param([bool]$Log)
        $elapsedMin = ((Get-Date) - $startedAt).TotalMinutes
        $all = Get-Breaks
        if ($null -eq $all) { $all = @() }
        foreach ($b in $all) {
            if ("$($b.id)" -ne $breakId) { continue }
            if ($Log) { $b.durationMin = [int][Math]::Max(1, [Math]::Round($elapsedMin)) }
            else      { $b.startTime = ''; $b.durationMin = 0 }
        }
        Save-Breaks -Breaks $all | Out-Null
        if (Get-Command Refresh-BreaksList -ErrorAction SilentlyContinue) { try { Refresh-BreaksList } catch { } }
        if (Get-Command Refresh-WorkBudget  -ErrorAction SilentlyContinue) { try { Refresh-WorkBudget  } catch { } }
        $form.Tag = 'closing'
        $form.Close()
    }.GetNewClosure()

    $timer.Add_Tick({
        $elapsedSec = ((Get-Date) - $startedAt).TotalSeconds
        $remaining  = $totalSecs - $elapsedSec
        if ($remaining -gt 0) {
            $mm = [int]($remaining / 60); $ss = [int]($remaining % 60)
            $lblCountdown.Text = "{0}:{1:00}" -f $mm, $ss
            $lblCountdown.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
        } else {
            if (-not $alarmed) {
                $alarmed = $true
                try { [System.Media.SystemSounds]::Exclamation.Play() } catch { }
                try { $form.WindowState = 'Normal'; $form.Activate(); $form.BringToFront() } catch { }
                $form.Text = "Break Over — $($BreakRecord.type)"
            }
            $over = [Math]::Abs($remaining)
            $mm = [int]($over / 60); $ss = [int]($over % 60)
            $lblCountdown.Text = "-{0}:{1:00}" -f $mm, $ss
            $lblCountdown.ForeColor = [System.Drawing.Color]::FromArgb(231,76,60)
        }
        $em = [int]($elapsedSec / 60); $es = [int]($elapsedSec % 60)
        $lblElapsed.Text = "Elapsed: {0}:{1:00}" -f $em, $es
    }.GetNewClosure())
    $timer.Start()

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"; $cancelBtn.Size = New-Object System.Drawing.Size(140, 40)
    $cancelBtn.Location = New-Object System.Drawing.Point(150, 258)
    $cancelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cancelBtn.Add_Click({
        $elapsedMin = ((Get-Date) - $startedAt).TotalMinutes
        $elapsedRounded = [int][Math]::Max(1, [Math]::Round($elapsedMin))
        $answer = [System.Windows.Forms.MessageBox]::Show(
            "Log this break ($elapsedRounded min) or discard it?`r`n`r`nYes    — Log it`r`nNo     — Discard`r`nCancel — Keep the timer running",
            "Cancel Break Timer",
            [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($answer -eq [System.Windows.Forms.DialogResult]::Cancel) { return }
        if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) { & $doFinish $true } else { & $doFinish $false }
    }.GetNewClosure())
    $form.Controls.Add($cancelBtn)

    $finishBtn = New-Object System.Windows.Forms.Button
    $finishBtn.Text = "Finish && Log"; $finishBtn.Size = New-Object System.Drawing.Size(160, 40)
    $finishBtn.Location = New-Object System.Drawing.Point(300, 258)
    $finishBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $finishBtn.FlatAppearance.BorderSize = 0
    $finishBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $finishBtn.ForeColor = [System.Drawing.Color]::White
    $finishBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $finishBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $finishBtn.Add_Click({ & $doFinish $true }.GetNewClosure())
    $form.Controls.Add($finishBtn)

    $form.Add_FormClosing({
        param($sender, $e)
        if ($sender.Tag -ne 'closing') {
            $e.Cancel = $true
            $elapsedMin = ((Get-Date) - $startedAt).TotalMinutes
            $elapsedRounded = [int][Math]::Max(1, [Math]::Round($elapsedMin))
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "Close the timer and log this break ($elapsedRounded min)?`r`n`r`nYes    — Log and close`r`nNo     — Discard and close`r`nCancel — Keep the timer running",
                "Close Break Timer",
                [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
                [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($answer -eq [System.Windows.Forms.DialogResult]::Cancel) { return }
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) { & $doFinish $true } else { & $doFinish $false }
        }
        $timer.Stop()
    }.GetNewClosure())

    $activeBreaks = $script:activeBreakTimers
    $form.Add_FormClosed({
        try { $timer.Stop(); $timer.Dispose() } catch { }
        if ($null -ne $activeBreaks) { [void]$activeBreaks.Remove($breakId) }
    }.GetNewClosure())

    Apply-UiTheme -Root $form
    $form.Show()   # modeless
}

function Show-BreakEditor {
    param($Break = $null)

    if ($null -eq $Break) {
        $Break = [PSCustomObject]@{
            id = [guid]::NewGuid().ToString()
            date = (Get-Date).ToString("yyyy-MM-dd")
            startTime = (Get-Date).ToString("HH:mm")
            durationMin = 15
            type = 'Paid Break'
            notes = ''
        }
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Break"
    $form.Size = New-Object System.Drawing.Size(420, 300)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $mkLabel = {
        param($t, $y)
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $t
        $l.Location = New-Object System.Drawing.Point(16, $y)
        $l.Size = New-Object System.Drawing.Size(100, 24)
        $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
        $l.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
        $l.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
        return $l
    }

    $form.Controls.Add((& $mkLabel "Type:" 20))
    $cmbType = New-Object System.Windows.Forms.ComboBox
    $cmbType.Location = New-Object System.Drawing.Point(124, 20)
    $cmbType.Size = New-Object System.Drawing.Size(260, 24)
    $cmbType.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    foreach ($t in $script:breakTypes) { [void]$cmbType.Items.Add($t) }
    if ($cmbType.Items.Contains($Break.type)) { $cmbType.SelectedItem = $Break.type } else { $cmbType.SelectedIndex = 0 }
    $form.Controls.Add($cmbType)

    $form.Controls.Add((& $mkLabel "Start:" 60))
    $dtpStart = New-Object System.Windows.Forms.DateTimePicker
    $dtpStart.Format = [System.Windows.Forms.DateTimePickerFormat]::Custom
    $dtpStart.CustomFormat = "HH:mm"
    $dtpStart.ShowUpDown = $true
    $dtpStart.Location = New-Object System.Drawing.Point(124, 60)
    $dtpStart.Size = New-Object System.Drawing.Size(90, 24)
    try { $dtpStart.Value = [DateTime]::ParseExact($Break.startTime, 'HH:mm', [System.Globalization.CultureInfo]::InvariantCulture) }
    catch { $dtpStart.Value = Get-Date }
    $form.Controls.Add($dtpStart)

    $btnNow = New-Object System.Windows.Forms.Button
    $btnNow.Text = "Now"
    $btnNow.Location = New-Object System.Drawing.Point(220, 60)
    $btnNow.Size = New-Object System.Drawing.Size(56, 24)
    $btnNow.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnNow.FlatAppearance.BorderSize = 0
    $btnNow.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $btnNow.ForeColor = [System.Drawing.Color]::White
    $btnNow.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
    $btnNow.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnNow.Add_Click({ $dtpStart.Value = Get-Date }.GetNewClosure())
    $form.Controls.Add($btnNow)

    $form.Controls.Add((& $mkLabel "Duration (min):" 100))
    $numDur = New-Object System.Windows.Forms.NumericUpDown
    $numDur.Location = New-Object System.Drawing.Point(124, 100)
    $numDur.Size = New-Object System.Drawing.Size(90, 24)
    $numDur.Minimum = 1
    $numDur.Maximum = 480
    $numDur.Value = if ([int]$Break.durationMin -gt 0) { [int]$Break.durationMin } else { 15 }
    $form.Controls.Add($numDur)

    $form.Controls.Add((& $mkLabel "Notes:" 140))
    $txtNotes = New-Object System.Windows.Forms.TextBox
    $txtNotes.Location = New-Object System.Drawing.Point(124, 140)
    $txtNotes.Size = New-Object System.Drawing.Size(260, 60)
    $txtNotes.Multiline = $true
    $txtNotes.Text = "$($Break.notes)"
    $form.Controls.Add($txtNotes)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(180, 220)
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 30)
    $cancelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $form.Controls.Add($cancelBtn)

    $saveBtn = New-Object System.Windows.Forms.Button
    $saveBtn.Text = "Save"
    $saveBtn.Location = New-Object System.Drawing.Point(280, 220)
    $saveBtn.Size = New-Object System.Drawing.Size(100, 30)
    $saveBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $saveBtn.FlatAppearance.BorderSize = 0
    $saveBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $saveBtn.ForeColor = [System.Drawing.Color]::White
    $saveBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $saveBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $saveBtn.Add_Click({
        $form.Tag = [PSCustomObject]@{
            id          = $Break.id
            date        = $Break.date
            startTime   = $dtpStart.Value.ToString('HH:mm')
            durationMin = [int]$numDur.Value
            type        = "$($cmbType.SelectedItem)"
            notes       = $txtNotes.Text.Trim()
        }
        $form.Close()
    })
    $form.Controls.Add($saveBtn)

    $form.AcceptButton = $saveBtn
    $form.CancelButton = $cancelBtn

    Apply-UiTheme -Root $form
    $form.ShowDialog() | Out-Null
    return $form.Tag
}

# ============================================================
# Work Tracking — Job Log sub-tab
# ============================================================

function Get-JobById {
    param([string]$JobId)
    if ([string]::IsNullOrWhiteSpace($JobId)) { return $null }
    if ($script:wtJobs) {
        foreach ($j in @($script:wtJobs)) { if ("$($j.id)" -eq $JobId) { return $j } }
    }
    foreach ($j in @(Get-Jobs)) { if ("$($j.id)" -eq $JobId) { return $j } }
    return $null
}

function Get-JobTimerState {
    param($Job)
    return ([PmTimer]::FromJob($Job)).State
}

function Get-JobTimerElapsedSeconds {
    param($Job)
    return ([PmTimer]::FromJob($Job)).GetElapsedSeconds((Get-Date))
}

function Format-JobTimerElapsed {
    param([int]$Seconds)
    if ($Seconds -lt 0) { $Seconds = 0 }
    $h = [int]($Seconds / 3600); $m = [int](($Seconds % 3600) / 60); $s = [int]($Seconds % 60)
    if ($h -gt 0) { return "{0}:{1:00}:{2:00}" -f $h, $m, $s }
    return "{0}:{1:00}" -f $m, $s
}

function Start-JobTimer {
    param([string]$JobId)
    $jobs = Get-Jobs; if ($null -eq $jobs) { $jobs = @() }
    $now = Get-Date
    foreach ($j in $jobs) {
        if ("$($j.id)" -ne $JobId) { continue }
        $timer = [PmTimer]::new()
        $timer.Start($now)
        $timer.WriteToJob($j)
        Add-Member -InputObject $j -NotePropertyName 'timerComputedHours' -NotePropertyValue $null -Force
        $j.startTime = $now.ToString('HH:mm'); $j.endTime = $null
        Write-Log "Start-JobTimer: started $JobId at $($now.ToString('HH:mm:ss'))"
    }
    Save-Jobs -Jobs $jobs | Out-Null
    if (Get-Command Refresh-JobLogList -ErrorAction SilentlyContinue) { try { Refresh-JobLogList } catch { } }
}

function Pause-JobTimer {
    param([string]$JobId)
    $jobs = Get-Jobs; if ($null -eq $jobs) { $jobs = @() }
    $now = Get-Date
    foreach ($j in $jobs) {
        if ("$($j.id)" -ne $JobId) { continue }
        $timer = [PmTimer]::FromJob($j)
        if ($timer.State -ne 'running') { return }
        $timer.Pause($now)
        $timer.WriteToJob($j)
        Write-Log "Pause-JobTimer: paused $JobId at $($now.ToString('HH:mm:ss'))"
    }
    Save-Jobs -Jobs $jobs | Out-Null
    if (Get-Command Refresh-JobLogList -ErrorAction SilentlyContinue) { try { Refresh-JobLogList } catch { } }
}

function Resume-JobTimer {
    param([string]$JobId)
    $jobs = Get-Jobs; if ($null -eq $jobs) { $jobs = @() }
    $now = Get-Date
    foreach ($j in $jobs) {
        if ("$($j.id)" -ne $JobId) { continue }
        $timer = [PmTimer]::FromJob($j)
        if ($timer.State -ne 'paused') { return }
        $timer.Resume($now)
        $timer.WriteToJob($j)
        Write-Log "Resume-JobTimer: resumed $JobId at $($now.ToString('HH:mm:ss'))"
    }
    Save-Jobs -Jobs $jobs | Out-Null
    if (Get-Command Refresh-JobLogList -ErrorAction SilentlyContinue) { try { Refresh-JobLogList } catch { } }
}

function Finish-JobTimer {
    param([string]$JobId)
    $jobs = Get-Jobs; if ($null -eq $jobs) { $jobs = @() }
    $now = Get-Date
    foreach ($j in $jobs) {
        if ("$($j.id)" -ne $JobId) { continue }
        $timer = [PmTimer]::FromJob($j)
        if ($timer.State -notin @('running','paused')) { return }
        $timer.Finish($now)
        $workedHours = [Math]::Round($timer.GetElapsedSeconds($now) / 3600.0, 2)
        $timer.WriteToJob($j)
        Add-Member -InputObject $j -NotePropertyName 'timerComputedHours' -NotePropertyValue $workedHours -Force
        $j.endTime = $now.ToString('HH:mm')
        Write-Log "Finish-JobTimer: finished $JobId at $($now.ToString('HH:mm:ss')) — $workedHours h"
    }
    Save-Jobs -Jobs $jobs | Out-Null
    if (Get-Command Refresh-JobLogList -ErrorAction SilentlyContinue) { try { Refresh-JobLogList } catch { } }
    if (Get-Command Refresh-WorkBudget  -ErrorAction SilentlyContinue) { try { Refresh-WorkBudget  } catch { } }
}

function Reset-JobTimer {
    param([string]$JobId)
    $jobs = Get-Jobs; if ($null -eq $jobs) { $jobs = @() }
    foreach ($j in $jobs) {
        if ("$($j.id)" -ne $JobId) { continue }
        $timer = [PmTimer]::new()   # idle
        $timer.WriteToJob($j)
        Add-Member -InputObject $j -NotePropertyName 'timerComputedHours' -NotePropertyValue $null -Force
        $j.startTime = ''; $j.endTime = ''
        Write-Log "Reset-JobTimer: reset $JobId"
    }
    Save-Jobs -Jobs $jobs | Out-Null
    if (Get-Command Refresh-JobLogList -ErrorAction SilentlyContinue) { try { Refresh-JobLogList } catch { } }
    if (Get-Command Refresh-WorkBudget  -ErrorAction SilentlyContinue) { try { Refresh-WorkBudget  } catch { } }
}

function Show-JobTimerForm {
    param([Parameter(Mandatory)][string]$JobId)
    if (-not $script:jobTimerForms) { $script:jobTimerForms = @{} }
    if ($script:jobTimerForms.ContainsKey($JobId)) {
        $existing = $script:jobTimerForms[$JobId]
        if ($existing -and -not $existing.IsDisposed) {
            $existing.WindowState = 'Normal'; $existing.Activate(); $existing.BringToFront(); return
        }
    }
	$job = Get-JobById -JobId $JobId
	if ($null -eq $job) { return }
	# Do NOT auto-start. The user clicks Start Timer inside the form.
	$kindLabel = if ("$($job.kind)" -eq 'workorder') { 'Work Order' } else { 'Reactive Call' }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Timer — $($job.machineId) ($kindLabel)"
    $form.Size = New-Object System.Drawing.Size(540, 430)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $true
    $form.ShowInTaskbar = $true
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = "$($job.machineId) — $kindLabel"
    $lblTitle.Location = New-Object System.Drawing.Point(12, 14)
    $lblTitle.Size = New-Object System.Drawing.Size(500, 30)
    $lblTitle.Font = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
    $lblTitle.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblTitle.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblTitle)

    $lblElapsed = New-Object System.Windows.Forms.Label
    $lblElapsed.Text = "0:00"
    $lblElapsed.Location = New-Object System.Drawing.Point(12, 48)
    $lblElapsed.Size = New-Object System.Drawing.Size(500, 100)
    $lblElapsed.Font = New-Object System.Drawing.Font("Consolas", 52, [System.Drawing.FontStyle]::Bold)
    $lblElapsed.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblElapsed)

    $lblState = New-Object System.Windows.Forms.Label
    $lblState.Location = New-Object System.Drawing.Point(12, 150)
    $lblState.Size = New-Object System.Drawing.Size(500, 30)
    $lblState.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $lblState.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblState)

    $lblInfo = New-Object System.Windows.Forms.Label
    $lblInfo.Location = New-Object System.Drawing.Point(12, 184)
    $lblInfo.Size = New-Object System.Drawing.Size(500, 44)
    $lblInfo.Font = New-Object System.Drawing.Font("Consolas", 9)
    $lblInfo.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    $lblInfo.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $form.Controls.Add($lblInfo)

    $pauseResumeBtn = New-Object System.Windows.Forms.Button
    $pauseResumeBtn.Text = "Pause"
    $pauseResumeBtn.Size = New-Object System.Drawing.Size(130, 44)
    $pauseResumeBtn.Location = New-Object System.Drawing.Point(115, 246)
    $pauseResumeBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $pauseResumeBtn.FlatAppearance.BorderSize = 0
    $pauseResumeBtn.ForeColor = [System.Drawing.Color]::White
    $pauseResumeBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $pauseResumeBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $form.Controls.Add($pauseResumeBtn)

    $finishBtn = New-Object System.Windows.Forms.Button
    $finishBtn.Text = "Finish && Log"
    $finishBtn.Size = New-Object System.Drawing.Size(140, 44)
    $finishBtn.Location = New-Object System.Drawing.Point(255, 246)
    $finishBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $finishBtn.FlatAppearance.BorderSize = 0
    $finishBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $finishBtn.ForeColor = [System.Drawing.Color]::White
    $finishBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $finishBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $form.Controls.Add($finishBtn)

    $resetBtn = New-Object System.Windows.Forms.Button
    $resetBtn.Text = "Reset Timer"
    $resetBtn.Size = New-Object System.Drawing.Size(140, 44)
    $resetBtn.Location = New-Object System.Drawing.Point(200, 246)
    $resetBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $resetBtn.FlatAppearance.BorderSize = 0
    $resetBtn.BackColor = [System.Drawing.Color]::FromArgb(231,76,60)
    $resetBtn.ForeColor = [System.Drawing.Color]::White
    $resetBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $resetBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $resetBtn.Visible = $false
    $form.Controls.Add($resetBtn)

    $cancelTimerBtn = New-Object System.Windows.Forms.Button
    $cancelTimerBtn.Text = "Cancel Timer"
    $cancelTimerBtn.Size = New-Object System.Drawing.Size(130, 44)
    $cancelTimerBtn.Location = New-Object System.Drawing.Point(395, 246)
    $cancelTimerBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelTimerBtn.FlatAppearance.BorderSize = 0
    $cancelTimerBtn.BackColor = [System.Drawing.Color]::FromArgb(231,76,60)
    $cancelTimerBtn.ForeColor = [System.Drawing.Color]::White
    $cancelTimerBtn.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $cancelTimerBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cancelTimerBtn.Visible = $false
    $form.Controls.Add($cancelTimerBtn)

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Text = "Closing this window keeps the timer running — click the Timer column again to reopen. Finish logs the time; Cancel discards it."
    $lblHint.Location = New-Object System.Drawing.Point(12, 300)
    $lblHint.Size = New-Object System.Drawing.Size(500, 22)
    $lblHint.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblHint.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
    $lblHint.ForeColor = [System.Drawing.Color]::FromArgb(160,170,185)
    $form.Controls.Add($lblHint)

    $closeBtn = New-Object System.Windows.Forms.Button
    $closeBtn.Text = "Close"; $closeBtn.Size = New-Object System.Drawing.Size(100, 34)
    $closeBtn.Location = New-Object System.Drawing.Point(220, 330)
    $closeBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $closeBtn.FlatAppearance.BorderSize = 0
    $closeBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $closeBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $closeBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $closeBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    # Close ONLY this window. The timer keeps running and can be reopened
    # from the Timer column. GetNewClosure is required for $form in
    # PowerShell 5.1; without it the handler throws on a null $form and
    # can take the whole app down.
    $closeBtn.Add_Click({
        try { $form.Close() } catch { try { $form.Dispose() } catch { } }
    }.GetNewClosure())
    $form.Controls.Add($closeBtn)

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 500

    $refreshDisplay = {
        if ($form.IsDisposed) { return }
        $currentJob = Get-JobById -JobId $JobId
        if ($null -eq $currentJob) { try { $form.Close() } catch { }; return }
        $state = Get-JobTimerState -Job $currentJob
        $sec = Get-JobTimerElapsedSeconds -Job $currentJob
        $lblElapsed.Text = Format-JobTimerElapsed -Seconds $sec

        switch ($state) {
            'running' {
                $lblState.Text = "Running"; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
                $lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
                $pauseResumeBtn.Text = "Pause"; $pauseResumeBtn.BackColor = [System.Drawing.Color]::FromArgb(243,156,18)
                $pauseResumeBtn.Visible = $true; $finishBtn.Visible = $true
                $resetBtn.Visible = $false; $cancelTimerBtn.Visible = $true
            }
            'paused' {
                $lblState.Text = "Paused"; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(243,156,18)
                $lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(160,160,160)
                $pauseResumeBtn.Text = "Resume"; $pauseResumeBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
                $pauseResumeBtn.Visible = $true; $finishBtn.Visible = $true
                $resetBtn.Visible = $false; $cancelTimerBtn.Visible = $true
            }
            'finished' {
                $lblState.Text = "Finished"; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(39,174,96)
                $lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
                $pauseResumeBtn.Visible = $false; $finishBtn.Visible = $false
                $resetBtn.Visible = $true; $cancelTimerBtn.Visible = $false
            }
            default {
                $lblState.Text = "Idle"; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
                $lblElapsed.ForeColor = [System.Drawing.Color]::FromArgb(160,160,160)
                $pauseResumeBtn.Visible = $false; $finishBtn.Visible = $false
                $resetBtn.Visible = $false; $cancelTimerBtn.Visible = $false
            }
        }

        $info = @()
        if ($currentJob.startTime) { $info += "Started: $($currentJob.startTime)" }
        if ($currentJob.endTime)   { $info += "Ended: $($currentJob.endTime)" }
        $pt = 0; [void][int]::TryParse("$($currentJob.timerPausedTotalSeconds)", [ref]$pt)
        if ($pt -gt 0) { $info += "Paused: $([Math]::Round($pt / 60.0, 1)) min" }
        $lblInfo.Text = ($info -join "     ")
    }.GetNewClosure()

    $pauseResumeBtn.Add_Click({
        try {
            $currentJob = Get-JobById -JobId $JobId
            if ($null -eq $currentJob) { return }
            $state = Get-JobTimerState -Job $currentJob
            if ($state -eq 'running')  { Pause-JobTimer  -JobId $JobId }
            elseif ($state -eq 'paused') { Resume-JobTimer -JobId $JobId }
            & $refreshDisplay
        } catch { Write-Log "Job timer pause/resume error: $($_.Exception.Message)" }
    }.GetNewClosure())

    $finishBtn.Add_Click({
        try {
            $currentJob = Get-JobById -JobId $JobId
            if ($null -eq $currentJob) { return }
            $state = Get-JobTimerState -Job $currentJob
            if ($state -notin @('running','paused')) { return }
            $sec = Get-JobTimerElapsedSeconds -Job $currentJob
            $hms = Format-JobTimerElapsed -Seconds $sec
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "Finish this timer?`r`n`r`nWorked time: $hms`r`n`r`nThe end time will be recorded and this duration used for the job.",
                "Finish Timer",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            Finish-JobTimer -JobId $JobId
            & $refreshDisplay
        } catch { Write-Log "Job timer finish error: $($_.Exception.Message)" }
    }.GetNewClosure())

    $resetBtn.Add_Click({
        try {
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "Reset this timer? This clears the start time, end time, and computed hours for this job.",
                "Reset Timer",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            Reset-JobTimer -JobId $JobId
            & $refreshDisplay
        } catch { Write-Log "Job timer reset error: $($_.Exception.Message)" }
    }.GetNewClosure())

    $cancelTimerBtn.Add_Click({
        try {
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "Cancel this timer?`r`n`r`nThe timer will reset to idle. Elapsed time will NOT be recorded.",
                "Cancel Timer",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            Reset-JobTimer -JobId $JobId
            & $refreshDisplay
        } catch { Write-Log "Job timer cancel error: $($_.Exception.Message)" }
    }.GetNewClosure())

    $timer.Add_Tick({
        try { & $refreshDisplay }
        catch { Write-Log "Job timer display error: $($_.Exception.Message)" }
    }.GetNewClosure())
    $timer.Start()

    $form.Add_FormClosing({
        try { $timer.Stop() } catch { }
    }.GetNewClosure())

    $jobForms = $script:jobTimerForms
    $form.Add_FormClosed({
        try { $timer.Stop(); $timer.Dispose() } catch { }
        if ($jobForms) { [void]$jobForms.Remove($JobId) }
    }.GetNewClosure())

    $script:jobTimerForms[$JobId] = $form
    & $refreshDisplay
    Apply-UiTheme -Root $form
    $form.Show()
}

function Get-JobHours {
    param($Job)
    if ($null -eq $Job) { return $null }
    if ($null -ne $Job.hoursOverride -and "$($Job.hoursOverride)" -ne '') {
        $h = 0.0
        if ([double]::TryParse("$($Job.hoursOverride)", [ref]$h)) { return $h }
    }
    if ($Job.PSObject.Properties['timerComputedHours'] -and
        $null -ne $Job.timerComputedHours -and
        "$($Job.timerComputedHours)" -ne '') {
        $h = 0.0
        if ([double]::TryParse("$($Job.timerComputedHours)", [ref]$h)) { return $h }
    }
    if ([string]::IsNullOrWhiteSpace($Job.startTime) -or [string]::IsNullOrWhiteSpace($Job.endTime)) { return $null }
    try {
        $s = [DateTime]::ParseExact($Job.startTime, 'HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
        $e = [DateTime]::ParseExact($Job.endTime,   'HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
        if ($e -lt $s) { $e = $e.AddDays(1) }
        return [Math]::Round(($e - $s).TotalHours, 2)
    } catch { return $null }
}

function Refresh-JobTotals {
    if (-not $script:jobTotalsLabel) { return }

    $today = (Get-Date).Date
    $jobs  = ConvertTo-FlatArray -Source (Get-Jobs)

    $reactives = @()
    $wos       = @()

    foreach ($job in @($jobs)) {
        if ($null -eq $job) { continue }
        $jd = $null
        if ($job.createdAt) {
            try { $jd = ([DateTime]$job.createdAt).Date } catch { }
        }
        if (-not $jd -or $jd -ne $today) { continue }

        $h = Get-JobHours $job
        if ($null -eq $h) { $h = 0.0 }

        if ("$($job.kind)" -eq 'workorder') { $wos       += [PSCustomObject]@{ Job = $job; Hours = [double]$h } }
        else                                 { $reactives += [PSCustomObject]@{ Job = $job; Hours = [double]$h } }
    }

    $lines = @()
    $lines += "Reactive calls — $(Get-Date -Format 'yyyy-MM-dd')"
    $lines += ""

    if ($reactives.Count -eq 0) {
        $lines += "  (no reactive calls today)"
    } else {
        # one line per call, then per-acronym subtotals
        foreach ($r in $reactives) {
            $acr = "$($r.Job.machineId)".Split(' ')[0]
            $lines += ("  {0,-12} {1,7:F2} h   {2}" -f "$($r.Job.machineId)", $r.Hours, "$($r.Job.description)")
        }
        $lines += "  ---- by acronym ----"
        $byAcr = $reactives | Group-Object { "$($_.Job.machineId)".Split(' ')[0] }
        foreach ($g in ($byAcr | Sort-Object Name)) {
            $sum = ($g.Group | Measure-Object -Property Hours -Sum).Sum
            $lines += ("  {0,-12} reactive work  {1,7:F2} h" -f "$($g.Name)", $sum)
        }
        $reactiveTotal = ($reactives | Measure-Object -Property Hours -Sum).Sum
        $lines += ("  REACTIVE TOTAL           {0,7:F2} h" -f $reactiveTotal)
    }

    $lines += ""
    $lines += "Work orders — $(Get-Date -Format 'yyyy-MM-dd')"
    if ($wos.Count -eq 0) {
        $lines += "  (no work orders today)"
    } else {
        foreach ($w in $wos) {
            $wo = if ($w.Job.workOrderNo) { $w.Job.workOrderNo } else { '(no WO#)' }
            $lines += ("  {0,-12} {1,-12} {2,7:F2} h   {3}" -f `
                "$($w.Job.machineId)", $wo, $w.Hours, "$($w.Job.description)")
        }
        $woTotal = ($wos | Measure-Object -Property Hours -Sum).Sum
        $lines += ("  WO TOTAL                 {0,7:F2} h" -f $woTotal)
    }

    $script:jobTotalsLabel.Text = ($lines -join "`r`n")
}

function Refresh-JobLogList {
    if (-not $script:jobLogListView) { return }
    $allJobs = Get-Jobs; if ($null -eq $allJobs) { $allJobs = @() }
    $script:wtJobs = $allJobs
    $selected = if ($script:jobLogDatePicker) { $script:jobLogDatePicker.Value.Date } else { (Get-Date).Date }

    $jobs = @()
    foreach ($job in $allJobs) {
        $jobDate = $null
        if ($job.createdAt) { try { $jobDate = ([DateTime]$job.createdAt).Date } catch { } }
        $onSelected  = ($null -ne $jobDate) -and ($jobDate -eq $selected)
        $unsent      = (-not $job.sentToHistorian)
        $timerActive = (Get-JobTimerState -Job $job) -in @('running','paused')
        if ($onSelected -or $unsent -or $timerActive) { $jobs += $job }
    }

    $script:jobLogListView.BeginUpdate()
    try {
        $script:jobLogListView.Items.Clear()
        foreach ($job in $jobs) {
            $kindText = if ($job.kind -eq 'workorder') { 'WORK ORDER' } else { 'REACTIVE' }
            $dateText = ''
            if ($job.createdAt) {
                try { $dateText = ([DateTime]$job.createdAt).ToString("yyyy-MM-dd") }
                catch { $dateText = "$($job.createdAt)".Split('T')[0] }
            }
            $hrsText = ''
            $h = Get-JobHours $job
            if ($null -ne $h) { $hrsText = $h.ToString("F2") }
            $partsCount = if ($job.parts) { @($job.parts).Count } else { 0 }
            $statusText = if ($job.sentToHistorian) { 'SENT' } else { 'DRAFT' }

            $tState = Get-JobTimerState -Job $job
            $tSec = Get-JobTimerElapsedSeconds -Job $job
            $tStr = Format-JobTimerElapsed -Seconds $tSec
            switch ($tState) {
                'running'  { $timerText = "> $tStr";   $timerColor = [System.Drawing.Color]::FromArgb(52,152,219) }
                'paused'   { $timerText = "II $tStr";  $timerColor = [System.Drawing.Color]::FromArgb(243,156,18) }
                'finished' { $timerText = "OK $tStr";  $timerColor = [System.Drawing.Color]::FromArgb(39,174,96)  }
                default    { $timerText = "START";     $timerColor = [System.Drawing.Color]::FromArgb(52,152,219) }
            }

            $item = New-Object System.Windows.Forms.ListViewItem($kindText)
            $item.SubItems.Add("$($job.machineId)")   | Out-Null
            $item.SubItems.Add($dateText)             | Out-Null
            $item.SubItems.Add("$($job.startTime)")   | Out-Null
            $item.SubItems.Add("$($job.endTime)")     | Out-Null
            $item.SubItems.Add($hrsText)              | Out-Null
            $item.SubItems.Add("$($job.workOrderNo)") | Out-Null
            $item.SubItems.Add("$partsCount")         | Out-Null
            $item.SubItems.Add("$($job.description)") | Out-Null
            $item.SubItems.Add($statusText)           | Out-Null
            $item.SubItems.Add($timerText)            | Out-Null  # index 10
            $item.Tag = $job
            $item.UseItemStyleForSubItems = $false
            $item.SubItems[10].ForeColor = $timerColor
            $item.SubItems[10].Font = New-Object System.Drawing.Font("Consolas", 10, [System.Drawing.FontStyle]::Bold)
            $script:jobLogListView.Items.Add($item) | Out-Null
        }
    } finally {
        $script:jobLogListView.EndUpdate()
    }

    if ($script:jobLogStatusLabel) {
        $shown  = @($jobs).Count
        $total  = @($allJobs).Count
        $drafts = @($jobs | Where-Object { -not $_.sentToHistorian }).Count
        $selStr = $selected.ToString('yyyy-MM-dd')
        $script:jobLogStatusLabel.Text = "Showing $shown of $total — $selStr — $drafts draft$(if ($drafts -ne 1) { 's' })"
    }
    Refresh-JobTotals
}
function Setup-JobLogSubTab {
    param($parentTab)

    $parentTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $parentTab.Padding = New-Object System.Windows.Forms.Padding(0)

    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'
    $root.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $parentTab.Controls.Add($root)

    # Status bar (bottom-most)
    $statusBar = New-Object System.Windows.Forms.Panel
    $statusBar.Dock = 'Bottom'
    $statusBar.Height = 26
    $statusBar.BackColor = [System.Drawing.Color]::FromArgb(236,240,241)
    $statusBar.Padding = New-Object System.Windows.Forms.Padding(8, 3, 8, 3)
    $root.Controls.Add($statusBar)

    $script:jobLogStatusLabel = New-Object System.Windows.Forms.Label
    $script:jobLogStatusLabel.Dock = 'Fill'
    $script:jobLogStatusLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $script:jobLogStatusLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $script:jobLogStatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $script:jobLogStatusLabel.Text = "0 jobs"
    $statusBar.Controls.Add($script:jobLogStatusLabel)

    # Splitter: job list on top, breaks/budget on bottom
    $script:jobLogSplitInitialized = $false
    $split = New-Object System.Windows.Forms.SplitContainer
    $split.Dock = 'Fill'
    $split.Orientation = [System.Windows.Forms.Orientation]::Horizontal
    $split.SplitterWidth = 4
    $split.BackColor = [System.Drawing.Color]::FromArgb(220,225,232)

    # Give it a real height BEFORE setting the panel min-sizes, otherwise
    # WinForms' validation math sees Height - Panel2MinSize < Panel1MinSize
    # and throws.
    $split.Height = 600
    $split.Panel1MinSize = 220
    $split.Panel2MinSize = 240
    $split.SplitterDistance = 340   # any value between Panel1MinSize and (Height - Panel2MinSize)

    $root.Controls.Add($split)
    $split.BringToFront()

    $split.Add_SizeChanged({
        if (-not $script:jobLogSplitInitialized -and $this.Height -gt 100) {
            $this.SplitterDistance = [int]($this.Height * 0.58)
            $script:jobLogSplitInitialized = $true
        }
    })

    # ---- Top panel: toolbar + job list ----
    $topPanel = $split.Panel1
    $topPanel.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)

    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Dock = 'Top'
    $toolbar.Height = 52
    $toolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $toolbar.WrapContents = $false
    $toolbar.AutoScroll = $true   # tiny windows: toolbar scrolls instead of clipping
    $toolbar.BackColor = [System.Drawing.Color]::Transparent
    $toolbar.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $topPanel.Controls.Add($toolbar)

    $newReactiveBtn = New-Button "+ New Reactive Call" {
        $result = Show-JobEditor -Job $null -Kind 'reactive'
        if ($null -ne $result -and $result.Action -eq 'save') {
            $jobs = Get-Jobs; if ($null -eq $jobs) { $jobs = @() }
            $jobs += $result.Job
            Save-Jobs -Jobs $jobs | Out-Null
            Refresh-JobLogList; Refresh-WorkBudget
            if ($result.StartTimer) { Show-JobTimerForm -JobId "$($result.Job.id)" }
        }
    } -Style 'Primary' -Width 180 -Height 32 -TextAlign MiddleCenter
    $newReactiveBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($newReactiveBtn)

    $newWoBtn = New-Button "+ New Work Order" {
        $result = Show-JobEditor -Job $null -Kind 'workorder'
        if ($null -ne $result -and $result.Action -eq 'save') {
            $jobs = Get-Jobs; if ($null -eq $jobs) { $jobs = @() }
            $jobs += $result.Job
            Save-Jobs -Jobs $jobs | Out-Null
            Refresh-JobLogList; Refresh-WorkBudget
            if ($result.StartTimer) { Show-JobTimerForm -JobId "$($result.Job.id)" }
        }
    } -Style 'Primary' -Width 170 -Height 32 -TextAlign MiddleCenter
    $newWoBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($newWoBtn)

    $refreshBtn = New-Button "Refresh" {
        Refresh-JobLogList
        Refresh-BreaksList
        Refresh-WorkBudget
    } -Style 'Ghost' -Width 100 -Height 32 -TextAlign MiddleCenter
    $refreshBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($refreshBtn)

    $sendAllBtn = New-Button "Send all ready" {
        $result = Send-AllReadyJobs
        Refresh-JobLogList

        $msg = "Sent: $($result.Sent)   Skipped: $($result.Skipped)   Failed: $($result.Failed)"
        if (@($result.Reasons).Count -gt 0) {
            $msg += "`r`n`r`nSkipped reasons:`r`n" + (($result.Reasons | Select-Object -First 10) -join "`r`n")
            if ($result.Reasons.Count -gt 10) { $msg += "`r`n... ($($result.Reasons.Count - 10) more)" }
        }
        [System.Windows.Forms.MessageBox]::Show($msg, "Send all ready", "OK", "Information")
    } -Style 'Success' -Width 150 -Height 32 -TextAlign MiddleCenter
    $sendAllBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($sendAllBtn)
	    # ---- Date filter ----
    $lblDate = New-Object System.Windows.Forms.Label
    $lblDate.Text = "Date:"
    $lblDate.Size = New-Object System.Drawing.Size(44, 32)
    $lblDate.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblDate.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblDate.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblDate.Margin = New-Object System.Windows.Forms.Padding(12,0,4,0)
    $toolbar.Controls.Add($lblDate)

    $script:jobLogDatePicker = New-Object System.Windows.Forms.DateTimePicker
    $script:jobLogDatePicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
    $script:jobLogDatePicker.Size = New-Object System.Drawing.Size(120, 26)
    $script:jobLogDatePicker.Value = (Get-Date).Date
    $script:jobLogDatePicker.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $script:jobLogDatePicker.Margin = New-Object System.Windows.Forms.Padding(0,4,6,0)
    $script:jobLogDatePicker.Add_ValueChanged({ Refresh-JobLogList })
    $toolbar.Controls.Add($script:jobLogDatePicker)

    $todayBtn = New-Button "Today" {
        $script:jobLogDatePicker.Value = (Get-Date).Date
    } -Style 'Ghost' -Width 70 -Height 32 -TextAlign MiddleCenter
    $todayBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($todayBtn)

    $script:jobLogListView = New-Object System.Windows.Forms.ListView
    $script:jobLogListView.Dock = 'Fill'
    $script:jobLogListView.Columns.Add("Kind", 90)         | Out-Null
    $script:jobLogListView.Columns.Add("Machine", 110)     | Out-Null
    $script:jobLogListView.Columns.Add("Date", 100)        | Out-Null
    $script:jobLogListView.Columns.Add("Start", 60)        | Out-Null
    $script:jobLogListView.Columns.Add("End", 60)          | Out-Null
    $script:jobLogListView.Columns.Add("Hrs", 50)          | Out-Null
    $script:jobLogListView.Columns.Add("WO#", 110)         | Out-Null
    $script:jobLogListView.Columns.Add("Parts", 50)        | Out-Null
    $script:jobLogListView.Columns.Add("Description", 320) | Out-Null
    $script:jobLogListView.Columns.Add("Status", 70)       | Out-Null
    $script:jobLogListView.Columns.Add("Timer", 110)       | Out-Null
    Set-ListViewStyle -ListView $script:jobLogListView
    $topPanel.Controls.Add($script:jobLogListView)
    $script:jobLogListView.BringToFront()
	
    $script:jobLogListView.Add_MouseClick({
        param($sender, $e)
        try {
            if ($sender.Columns.Count -lt 11) { return }
            $timerColX = 0
            for ($i = 0; $i -lt 10; $i++) { $timerColX += $sender.Columns[$i].Width }
            if ($e.X -lt $timerColX) { return }
            if ($e.X -gt ($timerColX + $sender.Columns[10].Width)) { return }
            $hit = $sender.HitTest($e.Location)
            if (-not $hit.Item) { return }
            $job = $hit.Item.Tag
            if ($null -eq $job) { return }
            $jobId = "$($job.id)"
            if ([string]::IsNullOrWhiteSpace($jobId)) { return }

            if ($script:jobTimerForms -and $script:jobTimerForms.ContainsKey($jobId)) {
                $existing = $script:jobTimerForms[$jobId]
                if ($existing -and -not $existing.IsDisposed) {
                    $existing.WindowState = 'Normal'; $existing.Activate(); $existing.BringToFront(); return
                }
            }
			Write-Log "Job timer column clicked: id=$jobId"
			Show-JobTimerForm -JobId $jobId
        } catch {
            Write-Log "Job timer column click error: $($_.Exception.Message)"
        }
    })

    # ---- Bottom panel: budget (left) + breaks (right) ----
    $bottomPanel = $split.Panel2
    $bottomPanel.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)

    $bottomGrid = New-Object System.Windows.Forms.TableLayoutPanel
    $bottomGrid.Dock = 'Fill'
    $bottomGrid.ColumnCount = 3
    $bottomGrid.RowCount = 1
    # Percent-based columns: every panel keeps its share at ANY window width
    # (absolute pixel columns used to squeeze the Breaks panel to zero).
    $bottomGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 25.0))) | Out-Null
    $bottomGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 32.0))) | Out-Null
    $bottomGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 43.0))) | Out-Null
    $bottomPanel.Controls.Add($bottomGrid)

    # Left: Work Budget
    $gbBudget = New-Object System.Windows.Forms.GroupBox
    $gbBudget.Text = "Work Budget (Today)"
    $gbBudget.Dock = 'Fill'
    $gbBudget.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $gbBudget.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $gbBudget.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 0)

    $script:wtBudgetLabel = New-Object System.Windows.Forms.Label
    $script:wtBudgetLabel.Dock = 'Fill'
    $script:wtBudgetLabel.Font = New-Object System.Drawing.Font("Consolas", 9)
    $script:wtBudgetLabel.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $script:wtBudgetLabel.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
    $script:wtBudgetLabel.Text = "Loading..."
    $gbBudget.Controls.Add($script:wtBudgetLabel)

    $bottomGrid.Controls.Add($gbBudget, 0, 0)

    # Right: Breaks
    $gbBreaks = New-Object System.Windows.Forms.GroupBox
    $gbBreaks.Text = "Breaks & Non-Work Time (Today)"
    $gbBreaks.Dock = 'Fill'
    $gbBreaks.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $gbBreaks.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $gbBreaks.Margin = New-Object System.Windows.Forms.Padding(0)

    $breaksToolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $breaksToolbar.Dock = 'Bottom'
    $breaksToolbar.Height = 36
    $breaksToolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $breaksToolbar.Padding = New-Object System.Windows.Forms.Padding(6, 4, 6, 4)
    $breaksToolbar.BackColor = [System.Drawing.Color]::Transparent
    $gbBreaks.Controls.Add($breaksToolbar)

    $addBreakBtn = New-Object System.Windows.Forms.Button
    $addBreakBtn.Text = "+ Add Break"
    $addBreakBtn.Size = New-Object System.Drawing.Size(110, 26)
    $addBreakBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $addBreakBtn.FlatAppearance.BorderSize = 0
    $addBreakBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $addBreakBtn.ForeColor = [System.Drawing.Color]::White
    $addBreakBtn.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
    $addBreakBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $addBreakBtn.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 0)
    $breaksToolbar.Controls.Add($addBreakBtn)

    $rmBreakBtn = New-Object System.Windows.Forms.Button
    $rmBreakBtn.Text = "Remove"
    $rmBreakBtn.Size = New-Object System.Drawing.Size(90, 26)
    $rmBreakBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $rmBreakBtn.FlatAppearance.BorderSize = 0
    $rmBreakBtn.BackColor = [System.Drawing.Color]::FromArgb(231,76,60)
    $rmBreakBtn.ForeColor = [System.Drawing.Color]::White
    $rmBreakBtn.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
    $rmBreakBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $breaksToolbar.Controls.Add($rmBreakBtn)

    $script:breaksListView = New-Object System.Windows.Forms.ListView
    $script:breaksListView.Dock = 'Fill'
    $script:breaksListView.Columns.Add("", 55)       | Out-Null   # Start column
    $script:breaksListView.Columns.Add("Type", 110)  | Out-Null
    $script:breaksListView.Columns.Add("Start", 55)  | Out-Null
    $script:breaksListView.Columns.Add("Min", 40)    | Out-Null
    $script:breaksListView.Columns.Add("Notes", 200) | Out-Null
    Set-ListViewStyle -ListView $script:breaksListView
    $gbBreaks.Controls.Add($script:breaksListView)
    $script:breaksListView.BringToFront()

    $bottomGrid.Controls.Add($gbBreaks, 2, 0)
	
	 # Middle: Reactive / WO totals
    $gbTotals = New-Object System.Windows.Forms.GroupBox
    $gbTotals.Text = "Today's Reactive / WO Hours"
    $gbTotals.Dock = 'Fill'
    $gbTotals.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $gbTotals.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $gbTotals.Margin = New-Object System.Windows.Forms.Padding(6, 0, 6, 0)

    $script:jobTotalsLabel = New-Object System.Windows.Forms.Label
    $script:jobTotalsLabel.Dock = 'Fill'
    $script:jobTotalsLabel.Font = New-Object System.Drawing.Font("Consolas", 9)
    $script:jobTotalsLabel.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $script:jobTotalsLabel.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
    $script:jobTotalsLabel.Text = "(no jobs yet today)"
    $gbTotals.Controls.Add($script:jobTotalsLabel)

    $bottomGrid.Controls.Add($gbTotals, 1, 0)

    # ---- Break editor wiring ----
    $addBreakBtn.Add_Click({
        $result = Show-BreakEditor
        if ($null -eq $result) { return }
        $all = Get-Breaks
        if ($null -eq $all) { $all = @() }

        # If an empty placeholder for the same date+type already exists,
        # replace it instead of creating a duplicate.
        $replaced = $false
        for ($i = 0; $i -lt $all.Count; $i++) {
            $b = $all[$i]
            if ("$($b.date)" -ne "$($result.date)") { continue }
            if ("$($b.type)" -ne "$($result.type)") { continue }
            $d = 0
            [void][int]::TryParse("$($b.durationMin)", [ref]$d)
            $hasStart = -not [string]::IsNullOrWhiteSpace("$($b.startTime)")
            if ($d -gt 0 -or $hasStart) { continue }

            $result | Add-Member -NotePropertyName 'id' -NotePropertyValue "$($b.id)" -Force
            $all[$i] = $result
            $replaced = $true
            break
        }
        if (-not $replaced) { $all += $result }

        Save-Breaks -Breaks $all | Out-Null
        Refresh-BreaksList
        Refresh-WorkBudget
    })

    $doRemoveBreak = {
        param($Lv)
        $sel = $Lv.SelectedItems
        if ($sel.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("Select a break to remove.", "Breaks", "OK", "Information")
            return
        }
        $breakId = "$($sel[0].Tag.id)"
        if ([string]::IsNullOrWhiteSpace($breakId)) { return }
        $answer = [System.Windows.Forms.MessageBox]::Show(
            "Remove this break?", "Confirm",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }

        $all = Get-Breaks
        $kept = @($all | Where-Object { "$($_.id)" -ne $breakId })
        Save-Breaks -Breaks $kept | Out-Null
        Refresh-BreaksList
        Refresh-WorkBudget
        Write-Log "Break removed via context menu: $breakId"
    }
    $rmBreakBtn.Add_Click({ & $doRemoveBreak $script:breaksListView })
	
    $script:breaksListView.Add_MouseClick({
        param($sender, $e)
        if ($sender.Columns.Count -lt 1) { return }
        if ($e.X -gt $sender.Columns[0].Width) { return }
        $hit = $sender.HitTest($e.Location)
        if (-not $hit.Item) { return }
        $break = $hit.Item.Tag
        if ($null -eq $break) { return }

        $dur = 0; [void][int]::TryParse("$($break.durationMin)", [ref]$dur)
        $hasStart = -not [string]::IsNullOrWhiteSpace("$($break.startTime)")
        if ($dur -gt 0 -or $hasStart) { return }   # complete or already running

        if ($null -eq $script:activeBreakTimers) { $script:activeBreakTimers = @{} }
        $breakId = "$($break.id)"
        if ($script:activeBreakTimers.ContainsKey($breakId)) { return }

        $defaultMin = 15
        foreach ($s in @(Get-ConfiguredBreakSchedule)) {
            if ("$($s.Type)" -eq "$($break.type)") { $defaultMin = [int]$s.DefaultMinutes; break }
        }

        $script:activeBreakTimers[$breakId] = $true
        try { Show-BreakTimerForm -BreakRecord $break -DefaultMinutes $defaultMin }
        catch {
            [void]$script:activeBreakTimers.Remove($breakId)
            Write-Log "Failed to open break timer: $($_.Exception.Message)"
        }
    })	

    $doEditBreak = {
        param($Lv)
        $sel = $Lv.SelectedItems
        if ($sel.Count -eq 0) { return }
        $break = $sel[0].Tag
        if ($null -eq $break) { return }

        $result = Show-BreakEditor -Break $break
        if ($null -eq $result) { return }

        $all = Get-Breaks
        if ($null -eq $all) { $all = @() }

        $updated = @()
        $found = $false
        foreach ($b in $all) {
            if ("$($b.id)" -eq "$($result.id)") {
                $updated += $result
                $found = $true
            } else {
                $updated += $b
            }
        }
        if (-not $found) { $updated += $result }

        Save-Breaks -Breaks $updated | Out-Null
        Refresh-BreaksList
        Refresh-WorkBudget
    }
    $script:breaksListView.Add_DoubleClick({ & $doEditBreak $script:breaksListView })

    Add-PmListViewContextMenu -ListView $script:breaksListView -Items @(
        @{ Text = 'Edit Break';  Script = $doEditBreak },
        @{ Text = 'Remove Break';Script = $doRemoveBreak },
        @{ Text = '-' },
        @{ Text = 'Copy Type';   Column = 1; Copy = $true },
        @{ Text = 'Copy Notes';  Column = 4; Copy = $true }
    )
	
    # Double-click job list — edit (shared with the right-click menu)
    $doEditJob = {
        param($Lv)
        $sel = $Lv.SelectedItems
        if ($sel.Count -eq 0) { return }

        $original = $sel[0].Tag
        if ($null -eq $original) {
            Write-Log "JobLog edit: null Tag, aborting."
            return
        }

        $origId = "$($original.id)"
        if ([string]::IsNullOrWhiteSpace($origId)) {
            [System.Windows.Forms.MessageBox]::Show(
                "This job has no id and cannot be edited safely.`r`nDelete it and re-create.",
                "Job Editor", "OK", "Warning")
            return
        }

        $result = Show-JobEditor -Job $original -Kind $original.kind
        if ($null -eq $result) { return }

        $jobs = Get-Jobs
        if ($null -eq $jobs) { $jobs = @() }

        if ($result.Action -eq 'delete') {
            $kept = New-Object System.Collections.ArrayList
            foreach ($j in $jobs) {
                if ("$($j.id)" -ne $origId) { [void]$kept.Add($j) }
            }
            $jobs = $kept.ToArray()
        } elseif ($result.Action -eq 'save') {
            $result.Job.id = $origId
            $replaced = $false
            for ($i = 0; $i -lt $jobs.Count; $i++) {
                if ("$($jobs[$i].id)" -eq $origId) {
                    $jobs[$i] = $result.Job
                    $replaced = $true
                    break
                }
            }
            if (-not $replaced) {
                Write-Log "JobLog edit: id '$origId' not found in Jobs.json; appending instead."
                $jobs = @($jobs) + $result.Job
            }
        }

        Save-Jobs -Jobs $jobs | Out-Null
        Refresh-JobLogList
        Refresh-WorkBudget
    }
    $script:jobLogListView.Add_DoubleClick({
        & $doEditJob $script:jobLogListView
    })

    # Right-click menu: edit / delete / copy
    $doDeleteJob = {
        param($Lv)
        $sel = $Lv.SelectedItems
        if ($sel.Count -eq 0) { return }
        $job = $sel[0].Tag
        if ($null -eq $job) { return }
        $jobId = "$($job.id)"
        if ([string]::IsNullOrWhiteSpace($jobId)) {
            [System.Windows.Forms.MessageBox]::Show(
                "This job has no id and cannot be deleted safely.",
                "Delete Job", "OK", "Warning")
            return
        }
        $answer = [System.Windows.Forms.MessageBox]::Show(
            "Delete this job?`r`n`r`n$($job.kind) — $($job.machineId) — $($job.workOrderNo)`r`nThis cannot be undone.",
            "Delete Job",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        $jobs = Get-Jobs
        if ($null -eq $jobs) { $jobs = @() }
        $kept = @($jobs | Where-Object { "$($_.id)" -ne $jobId })
        Save-Jobs -Jobs $kept | Out-Null
        Refresh-JobLogList
        Refresh-WorkBudget
        Write-Log "Job deleted via context menu: $jobId"
    }
    Add-PmListViewContextMenu -ListView $script:jobLogListView -Items @(
        @{ Text = 'Edit Job';        Script = $doEditJob },
        @{ Text = 'Delete Job';      Script = $doDeleteJob },
        @{ Text = '-' },
        @{ Text = 'Copy WO #';       Column = 6; Copy = $true },
        @{ Text = 'Copy Description';Column = 8; Copy = $true },
        @{ Text = 'Copy Machine';    Column = 1; Copy = $true }
    )

    # Initial loads
	
	# Seed today's break placeholders from the Work Budget config.
    try { [void](Initialize-TodaysBreaks) }
    catch { Write-Log "Initialize-TodaysBreaks failed: $($_.Exception.Message)" }
	
    # Initial loads
    Refresh-JobLogList
    Refresh-BreaksList
    Refresh-WorkBudget

    if (-not $script:jobTimerListTicker) {
        $script:jobTimerListTicker = New-Object System.Windows.Forms.Timer
        $script:jobTimerListTicker.Interval = 1000
        $script:jobTimerListTicker.Add_Tick({
            if (-not $script:jobLogListView) { return }
            if ($script:jobLogListView.Columns.Count -lt 11) { return }
            foreach ($item in $script:jobLogListView.Items) {
                $job = $item.Tag
                if ($null -eq $job) { continue }
                if ((Get-JobTimerState -Job $job) -ne 'running') { continue }
                $sec = Get-JobTimerElapsedSeconds -Job $job
                $item.SubItems[10].Text = "> " + (Format-JobTimerElapsed -Seconds $sec)
            }
        })
        $script:jobTimerListTicker.Start()
    }

    Write-Log "Job Log sub-tab setup completed."
}

function Show-PmChecklistPasteDialog {
    # Modal with a large paste box.  Returns the pasted HTML string, or $null.
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Import PM Checklist"
    $form.Size = New-Object System.Drawing.Size(900, 700)
    $form.MinimumSize = New-Object System.Drawing.Size(700, 500)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblHead = New-Object System.Windows.Forms.Label
    $lblHead.Text = "Paste the raw HTML from the PM Checklist popup (Ctrl-U in the popup, Ctrl-A, Ctrl-C)."
    $lblHead.Dock = 'Top'
    $lblHead.Height = 28
    $lblHead.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 0)
    $lblHead.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblHead.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblHead)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(680, 10)
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 32)
    $cancelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cancelBtn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "Import"
    $okBtn.Location = New-Object System.Drawing.Point(780, 10)
    $okBtn.Size = New-Object System.Drawing.Size(100, 32)
    $okBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $okBtn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $okBtn.Add_Click({
        if ([string]::IsNullOrWhiteSpace($txtPaste.Text)) { return }
        $form.Tag = $txtPaste.Text
        $form.Close()
    })
    $btnBar.Controls.Add($okBtn)

    $txtPaste = New-Object System.Windows.Forms.TextBox
    $txtPaste.Multiline = $true
    $txtPaste.MaxLength = 0
    $txtPaste.Dock = 'Fill'
    $txtPaste.ScrollBars = [System.Windows.Forms.ScrollBars]::Both
    $txtPaste.WordWrap = $false
    $txtPaste.Font = New-Object System.Drawing.Font("Consolas", 8)
    $txtPaste.AcceptsReturn = $true
    $txtPaste.AcceptsTab = $true
    $txtPaste.Padding = New-Object System.Windows.Forms.Padding(8)
    $form.Controls.Add($txtPaste)
    $txtPaste.BringToFront()

    # Offline path: import a previously saved <select> page or text dump.
    Add-PmPasteFileLoader -Bar $btnBar -TextBox $txtPaste | Out-Null

    # Do NOT set AcceptButton — Enter must insert newlines
    $form.CancelButton = $cancelBtn

    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function Get-WorksheetPmRows {
    # PM rows of the Weekly Worksheet for a date: RowType A/B with a
    # numeric equipment number.  Returns an array of row objects
    # (preserving the array even when empty).
    param([DateTime]$Date)

    $ws = Get-WeeklyWorksheet -Date $Date
    if ($null -eq $ws) {
        Write-Log "Get-WorksheetPmRows: no worksheet file for $($Date.ToString('yyyy-MM-dd'))"
        return ,@()
    }

    $rows = @()
    $nonPmRows = 0
    foreach ($row in @($ws.Rows)) {
        if ("$($row.RowType)" -notin @('A', 'B')) { $nonPmRows++; continue }
        $mno = "$($row.Equipment)".Trim()
        $mnoInt = 0
        if (-not [int]::TryParse($mno, [ref]$mnoInt)) { $nonPmRows++; continue }
        $rows += $row
    }
    Write-Log "Get-WorksheetPmRows: date=$($Date.ToString('yyyy-MM-dd')) totalRows=$(@($ws.Rows).Count) pmRows=$($rows.Count) skipped=$nonPmRows"
    return ,$rows
}

function Show-PmFetchEmarsDialog {
    # Worksheet-driven picker.  Reads the Weekly Worksheet for the PM
    # tab's selected date, matches its PM rows (RowType A/B) against
    # the eMARS machine list, and fetches those checklists (read-only).
    # The checklist number comes from the worksheet's "Reg-WO No"
    # column (stored as WorkOrderNo); when that number does not
    # resolve, the machine's open checklist is used instead.
    # Returns the Import-PmChecklistFromEmars summary (single fetch),
    # an ARRAY of summaries (bulk fetch), or $null on cancel.
    if ([string]::IsNullOrWhiteSpace((Get-EmarsSetting -Name 'EmarsSite'))) {
        Write-Log "Show-PmFetchEmarsDialog: blocked — EmarsSite is not configured."
        [System.Windows.Forms.MessageBox]::Show(
            "eMARS Site ID is not configured.`r`n`r`nSet it under Settings -> Work Tracking -> eMARS (PM Checklist Fetch).",
            "Fetch from eMARS", "OK", "Information")
        return $null
    }

    # Only machines listed on the Weekly Worksheet for the date the
    # PM Checklist tab is currently showing are gathered.
    $filterDate = (Get-Date).Date
    if ($script:pmDatePicker) { $filterDate = $script:pmDatePicker.Value.Date }
    $filterDateStr = $filterDate.ToString('yyyy-MM-dd')

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Fetch PM Checklists from eMARS (Weekly Worksheet)"
    $form.Size = New-Object System.Drawing.Size(880, 560)
    $form.MinimumSize = New-Object System.Drawing.Size(700, 460)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # --- top bar -------------------------------------------------------
    $topBar = New-Object System.Windows.Forms.Panel
    $topBar.Dock = 'Top'
    $topBar.Height = 104
    $topBar.BackColor = [System.Drawing.Color]::White
    $topBar.Padding = New-Object System.Windows.Forms.Padding(12, 10, 12, 0)
    # NOTE: topBar is added to the form LAST (after the Fill ListView and the
    # Bottom bar).  WinForms docks controls in reverse add-order, so adding a
    # Top panel BEFORE a Fill control makes the Fill control overlap it and
    # the panel (and its buttons) become invisible/unclickable.

    $loadBtn = New-Object System.Windows.Forms.Button
    $loadBtn.Text = "Load Worksheet PMs"
    $loadBtn.Location = New-Object System.Drawing.Point(12, 10)
    $loadBtn.Size = New-Object System.Drawing.Size(180, 30)
    $loadBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $loadBtn.FlatAppearance.BorderSize = 0
    $loadBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $loadBtn.ForeColor = [System.Drawing.Color]::White
    $loadBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $loadBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $topBar.Controls.Add($loadBtn)

    $hint = New-Object System.Windows.Forms.Label
    $hint.Text = "PM rows of the Weekly Worksheet for $filterDateStr, matched against eMARS. Fetch Selected fetches one machine; Fetch All Listed gathers every machine below."
    $hint.Location = New-Object System.Drawing.Point(12, 46)
    $hint.Size = New-Object System.Drawing.Size(840, 22)
    $hint.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    $topBar.Controls.Add($hint)

    $status = New-Object System.Windows.Forms.Label
    $status.Text = ""
    $status.Location = New-Object System.Drawing.Point(12, 70)
    $status.Size = New-Object System.Drawing.Size(840, 24)
    $status.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $status.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $topBar.Controls.Add($status)

    # --- worksheet PM machine list ---------------------------------------
    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock = 'Fill'
    Set-ListViewStyle -ListView $lv
    $lv.Columns.Add("Equip", 60)      | Out-Null
    $lv.Columns.Add("Acronym", 90)    | Out-Null
    $lv.Columns.Add("Class", 60)      | Out-Null
    $lv.Columns.Add("Reg-WO No", 120) | Out-Null
    $lv.Columns.Add("Machine ID", 110)| Out-Null
    $lv.Columns.Add("Site", 300)      | Out-Null
    $lv.FullRowSelect = $true
    $form.Controls.Add($lv)

    # --- bottom bar ------------------------------------------------------
    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $fetchBtn = New-Object System.Windows.Forms.Button
    $fetchBtn.Text = "Fetch Selected"
    $fetchBtn.Size = New-Object System.Drawing.Size(140, 32)
    $fetchBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $fetchBtn.FlatAppearance.BorderSize = 0
    $fetchBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $fetchBtn.ForeColor = [System.Drawing.Color]::White
    $fetchBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $fetchBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $fetchBtn.Location = New-Object System.Drawing.Point(12, 10)
    $fetchBtn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
    $fetchBtn.Enabled = $false
    $btnBar.Controls.Add($fetchBtn)

    $fetchAllBtn = New-Object System.Windows.Forms.Button
    $fetchAllBtn.Text = "Fetch All Listed"
    $fetchAllBtn.Size = New-Object System.Drawing.Size(160, 32)
    $fetchAllBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $fetchAllBtn.FlatAppearance.BorderSize = 0
    $fetchAllBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $fetchAllBtn.ForeColor = [System.Drawing.Color]::White
    $fetchAllBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $fetchAllBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $fetchAllBtn.Location = New-Object System.Drawing.Point(160, 10)
    $fetchAllBtn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
    $fetchAllBtn.Enabled = $false
    $btnBar.Controls.Add($fetchAllBtn)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 32)
    $cancelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cancelBtn.Location = New-Object System.Drawing.Point(760, 10)
    $cancelBtn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    # Dock order: Fill first, then Bottom, then Top LAST (see note above).
    $form.Controls.Add($topBar)

    # --- wiring ----------------------------------------------------------
    $doFetchOne = {
        $sel = $lv.SelectedItems
        if ($sel.Count -eq 0) { return }
        $entry = $sel[0].Tag          # @{ Row = <worksheet row>; Machine = <eMARS machine> }
        if ($null -eq $entry) { return }
        $m = $entry.Machine
        $status.Text = "Fetching checklist for $($m.Acronym) $($m.No) ..."
        $form.Refresh()
        try {
            $summary = Import-PmChecklistFromEmars -Machine $m `
                -TrackNo "$($entry.Row.WorkOrderNo)" `
                -WorksheetChecklistNo "$($entry.Row.ChecklistNo)"
            $form.Tag = $summary
            $form.Close()
        } catch {
            Write-Log "Show-PmFetchEmarsDialog: fetch failed — $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show(
                "Fetch failed:`r`n$($_.Exception.Message)",
                "Fetch from eMARS", "OK", "Error")
            $status.Text = "Fetch failed — see message above."
        }
    }

    $doFetchAll = {
        $entries = @()
        foreach ($item in $lv.Items) { $entries += $item.Tag }
        if ($entries.Count -eq 0) {
            $status.Text = "No machines listed. Click Load Worksheet PMs first."
            return
        }

        $imported = @()
        $skipped  = @()
        $failed   = @()
        foreach ($entry in $entries) {
            $m = $entry.Machine
            $label = "$($m.Acronym) $($m.No)"
            $status.Text = "Fetching checklist for $label ..."
            $form.Refresh()
            try {
                $imported += (Import-PmChecklistFromEmars -Machine $m `
                    -TrackNo "$($entry.Row.WorkOrderNo)" `
                    -WorksheetChecklistNo "$($entry.Row.ChecklistNo)")
            } catch {
                $msg = $_.Exception.Message
                Write-Log "Show-PmFetchEmarsDialog: $label failed — $msg"
                if ($msg -match 'Checklist No\. 000') {
                    $skipped += "$label (not created yet)"
                } elseif ($msg -match 'No open checklist') {
                    $skipped += "$label (none open)"
                } else {
                    $failed += "$label — $msg"
                }
            }
        }

        $lines = @()
        if ($imported.Count -gt 0) { $lines += "Imported: $($imported.Count)" }
        if ($skipped.Count  -gt 0) { $lines += "Skipped: $($skipped -join ', ')" }
        if ($failed.Count   -gt 0) { $lines += "Failed: $($failed -join '; ')" }
        [System.Windows.Forms.MessageBox]::Show(($lines -join "`r`n"), "Fetch All Complete", "OK", "Information")
        $status.Text = ($lines -join '  |  ')

        if ($imported.Count -gt 0) {
            $form.Tag = ,@($imported)
            $form.Close()
        }
    }

    $doLoad = {
        $status.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
        $status.Text = "Reading Weekly Worksheet for $filterDateStr ..."
        $form.Refresh()

        $pmRows = Get-WorksheetPmRows -Date $filterDate
        Write-Log "Show-PmFetchEmarsDialog: Load Worksheet PMs — date=$filterDateStr pmRows=$($pmRows.Count)"
        if ($pmRows.Count -eq 0) {
            $status.Text = "No PM rows on the Weekly Worksheet for $filterDateStr.`r`nFetch the worksheet first (Work Tracking -> Weekly Worksheet -> Fetch from eDAC), then load again."
            $status.ForeColor = [System.Drawing.Color]::FromArgb(231,76,60)
            $lv.Items.Clear()
            $fetchBtn.Enabled    = $false
            $fetchAllBtn.Enabled = $false
            return
        }

        # Machine list per acronym (cached; one GET per acronym)
        $machineCache = @{}
        $listed   = 0
        $unmatched = 0
        $lv.Items.Clear()
        $fetchBtn.Enabled    = $false
        $fetchAllBtn.Enabled = $false

        foreach ($row in $pmRows) {
            $acr = "$($row.Acronym)".Trim().ToUpper()
            if ([string]::IsNullOrWhiteSpace($acr)) { $unmatched++; continue }
            $eq = 0
            if (-not [int]::TryParse("$($row.Equipment)".Trim(), [ref]$eq)) { $unmatched++; continue }

            if (-not $machineCache.ContainsKey($acr)) {
                try {
                    $status.Text = "Loading eMARS machine list for $acr ..."
                    $form.Refresh()
                    $machineCache[$acr] = @(Get-EmarsMachineList -Acronym $acr)
                } catch {
                    Write-Log "Show-PmFetchEmarsDialog: $acr machine list failed — $($_.Exception.Message)"
                    $machineCache[$acr] = @()
                }
            }

            $machine = $null
            foreach ($m in $machineCache[$acr]) {
                $mNo = 0
                if (-not [int]::TryParse("$($m.No)", [ref]$mNo)) { continue }
                if ($mNo -eq $eq) { $machine = $m; break }
            }
            if ($null -eq $machine) { $unmatched++; continue }

            $it = New-Object System.Windows.Forms.ListViewItem("$eq")
            $it.SubItems.Add("$acr")                   | Out-Null
            $it.SubItems.Add("$($machine.ClassCode)")  | Out-Null
            $it.SubItems.Add("$($row.WorkOrderNo)")    | Out-Null
            $it.SubItems.Add("$($machine.Ptr)")        | Out-Null
            $it.SubItems.Add("$($machine.SiteName)")   | Out-Null
            $it.Tag = @{ Row = $row; Machine = $machine }
            $lv.Items.Add($it) | Out-Null
            $listed++
        }

        $fetchAllBtn.Enabled = ($listed -gt 0)

        if ($listed -eq 0) {
            $status.Text = "No worksheet PM machines matched the eMARS machine list ($unmatched unmatched)."
            $status.ForeColor = [System.Drawing.Color]::FromArgb(231,76,60)
        } else {
            $status.Text = "$listed worksheet PM machine(s) listed"
            if ($unmatched -gt 0) { $status.Text += "  ($unmatched could not be matched to eMARS)" }
            $status.Text += ". Select one and Fetch Selected, or Fetch All Listed."
        }
    }

    $loadBtn.Add_Click($doLoad)
    # Auto-populate the list the moment the window opens so the dialog is
    # never empty and dead — the worksheet rows load without a manual click.
    $form.Add_Shown({ & $doLoad })

    $lv.Add_ItemSelectionChanged({
        $fetchBtn.Enabled = ($lv.SelectedItems.Count -gt 0)
    })

    $lv.Add_DoubleClick($doFetchOne)
    $fetchBtn.Add_Click($doFetchOne)
    $fetchAllBtn.Add_Click($doFetchAll)
    $form.AcceptButton = $fetchBtn
    $form.CancelButton = $cancelBtn

    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function Update-PmMachineTabTotals {
    param($Machine, [System.Windows.Forms.Control]$Tab)
    if (-not $Machine -or -not $Machine.State) { return }

    $d = 0; $mins = 0
    foreach ($t in @($Machine.Parsed.Tasks)) {
        $e = $Machine.State[$t.ItemNo]
        if ($e -and $e.Selected) {
            $d++
            $mins += if ($null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { [int]$t.EstTimeMin }
        }
    }
    $tl = $Tab.Controls |
          Where-Object { $_ -is [System.Windows.Forms.Label] -and $_.Dock -eq 'Bottom' } |
          Select-Object -First 1
    if ($tl) {
        $tl.Text = "Done: $d of $($Machine.TaskCount)  •  $([Math]::Round($mins/60.0, 2)) h"
    }

    Update-PmSelectedHoursTotal
}

function Handle-PmCheckboxChanged {
    param(
        [System.Windows.Forms.ListView]$Sender,
        [System.Windows.Forms.ItemCheckedEventArgs]$Event
    )
    if ($script:pmSuppressEvents) { return }
    $machine = $Sender.Tag
    if (-not $machine -or -not $machine.State) { return }
    $item = $Event.Item
    if (-not $item) { return }
    $task = $item.Tag
    if (-not $task) { return }

    $taskId = "$($task.ItemNo)"
    $entry = $machine.State[$taskId]
    if ($null -eq $entry) {
        $entry = @{
            Selected             = $false
            CustomTimeMin        = $null
            TimerState           = 'idle'
            TimerStartedAt       = $null
            TimerPausedAt        = $null
            TimerPausedTotalSecs = 0
            TimerEndedAt         = $null
        }
        $machine.State[$taskId] = $entry
    }
    $entry.Selected = [bool]$item.Checked
    Save-PmSession -Machine $machine
    Update-PmMachineTabTotals -Machine $machine -Tab $Sender.Parent
}

function Handle-PmItemDoubleClick {
    param(
        [System.Windows.Forms.ListView]$Sender,
        [System.EventArgs]$Event
    )
    if ($script:pmSuppressEvents) { return }
    $machine = $Sender.Tag
    if (-not $machine -or -not $machine.State) { return }
    $sel = $Sender.SelectedItems
    if ($sel.Count -eq 0) { return }
    $item = $sel[0]
    $task = $item.Tag
    if (-not $task) { return }

    $result = Show-PmTaskEditor -Machine $machine -Task $task
    if ($null -eq $result) { return }

    $taskId = "$($task.ItemNo)"
    $entry = $machine.State[$taskId]
    if ($null -eq $entry) {
        $entry = @{
            Selected             = $false
            CustomTimeMin        = $null
            TimerState           = 'idle'
            TimerStartedAt       = $null
            TimerPausedAt        = $null
            TimerPausedTotalSecs = 0
            TimerEndedAt         = $null
        }
        $machine.State[$taskId] = $entry
    }
    $entry.Selected      = [bool]$result.Selected
    $entry.CustomTimeMin = $result.CustomTimeMin
    Save-PmSession -Machine $machine

    $item.Checked = [bool]$result.Selected
    $displayMin = if ($null -ne $result.CustomTimeMin) { [int]$result.CustomTimeMin } else { [int]$task.EstTimeMin }
    $item.SubItems[6].Text = "$displayMin"

    $rowColor = Get-PmTaskRowColor -Task $task -Today (Get-Date).Date
    Set-PmTaskRowColors -Item $item -RowColor $rowColor -TimeIsOverridden ($null -ne $result.CustomTimeMin)
    Update-PmMachineTabTotals -Machine $machine -Tab $Sender.Parent
}


function Refresh-PmMachineTabs {
    if (-not $script:pmMachineTabs) { return }
    if (-not $script:pmDatePicker)   { return }

    $script:pmSuppressEvents = $true
    $script:pmMachineTabs.TabPages.Clear()

    $selected = $script:pmDatePicker.Value.Date
    $all = @($script:pmMachines)
    $shown = @()
    foreach ($m in $all) {
        if ($m.SortDate.Date -eq $selected) { $shown += $m }
    }

    Write-Log "Refresh-PmMachineTabs: selected=$($selected.ToString('yyyy-MM-dd')) all=$($all.Count) shown=$($shown.Count)"
    if ($shown.Count -eq 0) {
        $emptyTab = New-Object System.Windows.Forms.TabPage
        $emptyTab.Text = "(none)"
        $emptyTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
        $emptyTab.AutoScroll = $true
        $dateStr = $selected.ToString("yyyy-MM-dd")
        $hint = if ($all.Count -gt 0) {
            "No PM Checklists for $dateStr.`r`n`r`n$($all.Count) archived checklist(s) exist on other dates.`r`nTry a different date, click 'Scan Archive', '+ Fetch from eMARS', or '+ Import PM Checklist'."
        } else {
            "No PM Checklists for $dateStr.`r`n`r`nClick '+ Fetch from eMARS' to download today's open checklist,`r`nclick 'Scan Archive' to look for HTML files,`r`nor '+ Import PM Checklist' to paste one in."
        }
        $msg = New-Object System.Windows.Forms.Label
        $msg.Text = $hint
        $msg.Dock = 'Fill'
        $msg.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
        $msg.Font = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Italic)
        $msg.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
        $emptyTab.Controls.Add($msg)
        $script:pmMachineTabs.TabPages.Add($emptyTab) | Out-Null
        $script:pmSuppressEvents = $false
        Invoke-ResponsiveRefresh
        Apply-UiTheme
        Update-PmSelectedHoursTotal
        return
    }

    foreach ($m in $shown) {
        # Load session on first render
        if (-not $m.State) {
            $sess = Get-PmSession -Machine $m
            $m | Add-Member -NotePropertyName State -NotePropertyValue $sess.Selections -Force
        }

        $tab = New-Object System.Windows.Forms.TabPage
        $tab.Text = "$($m.MachineId)  ($($m.TaskCount))"
        $tab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
        $tab.Padding = New-Object System.Windows.Forms.Padding(12)
        $tab.AutoScroll = $true   # task list scrolls when the window is tiny

        # Top metadata
        $meta = New-Object System.Windows.Forms.Label
        $meta.Dock = 'Top'
        $meta.Height = 120
        $meta.Font = New-Object System.Drawing.Font("Consolas", 9)
        $meta.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
        $meta.Text = @(
            "Machine:        $($m.MachineId)"
            "Checklist No:   $($m.ChecklistNo)"
            "Checklist Date: $($m.ChecklistDate)"
            "Generated On:   $($m.GeneratedOn)"
            "Skills:         $($m.Skills)"
            "Tasks:          $($m.TaskCount)"
            "Est Open:       $($m.EstOpen) h"
            "Est Due Today:  $($m.EstDueToday) h"
        ) -join "`r`n"
        $tab.Controls.Add($meta)

        $openBtn = New-Object System.Windows.Forms.Button
        $openBtn.Text = "Open Original HTML"
        $openBtn.Size = New-Object System.Drawing.Size(160, 30)
        $openBtn.FlatStyle = 'Flat'
        $openBtn.FlatAppearance.BorderSize = 0
        $openBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
        $openBtn.ForeColor = [System.Drawing.Color]::White
        $openBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
        $openBtn.Cursor = 'Hand'
        $openBtn.Location = New-Object System.Drawing.Point(12, 128)
        $openBtn.Add_Click({ Open-PmArchivedHtml -Path $m.HtmlPath }.GetNewClosure())
        $tab.Controls.Add($openBtn)

        # Totals line at bottom
        $totals = New-Object System.Windows.Forms.Label
        $totals.Dock = 'Bottom'
        $totals.Height = 28
        $totals.Padding = New-Object System.Windows.Forms.Padding(6, 4, 0, 0)
        $totals.Font = New-Object System.Drawing.Font("Consolas", 9, [System.Drawing.FontStyle]::Bold)
        $totals.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
        $totals.Text = ""
        $tab.Controls.Add($totals)

        # Task ListView
        $lv = New-Object System.Windows.Forms.ListView
        $lv.Location = New-Object System.Drawing.Point(12, 168)
        $lv.Size = New-Object System.Drawing.Size(900, 380)
        $lv.Anchor = 'Top,Left,Right,Bottom'
        $lv.CheckBoxes = $true
        $lv.Columns.Add("", 30)          | Out-Null
        $lv.Columns.Add("Item", 70)      | Out-Null
        $lv.Columns.Add("Component", 240)| Out-Null
        $lv.Columns.Add("Power", 70)     | Out-Null
        $lv.Columns.Add("Skill", 60)     | Out-Null
        $lv.Columns.Add("Est", 50)       | Out-Null
        $lv.Columns.Add("Time", 60)      | Out-Null
        $lv.Columns.Add("Due", 90)       | Out-Null
        $lv.Columns.Add("Timer", 110)    | Out-Null   # index 8
        Set-ListViewStyle -ListView $lv
        $lv.Tag = $m          # for event handlers

        $doneCount = 0
        $selectedMinutes = 0

        foreach ($task in @($m.Parsed.Tasks)) {
            $e = $m.State[$task.ItemNo]
            $isDone = if ($e) { [bool]$e.Selected } else { $false }
            $displayMin = if ($e -and $null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { [int]$task.EstTimeMin }
            $isOverridden = ($e -and $null -ne $e.CustomTimeMin)

            if ($isDone) {
                $doneCount++
                $selectedMinutes += $displayMin
            }

            $it = New-Object System.Windows.Forms.ListViewItem("")
            $it.Checked = $isDone
            $it.SubItems.Add("$($task.ItemNo)")        | Out-Null
            $it.SubItems.Add("$($task.Component)")     | Out-Null
            $it.SubItems.Add("$($task.PowerState)")    | Out-Null
            $it.SubItems.Add("$($task.MinSkillLevel)") | Out-Null
            $it.SubItems.Add("$($task.EstTimeMin)")    | Out-Null
            $it.SubItems.Add("$displayMin")            | Out-Null
            $it.SubItems.Add("$($task.DueDate)")       | Out-Null
            # Timer column
            $tState = Get-PmTaskTimerState -Entry $e
            $tSec = Get-PmTaskTimerElapsedSeconds -Entry $e
            $tStr = Format-JobTimerElapsed -Seconds $tSec
            switch ($tState) {
                'running'  { $timerText = "> $tStr";  $timerColor = [System.Drawing.Color]::FromArgb(52,152,219) }
                'paused'   { $timerText = "II $tStr"; $timerColor = [System.Drawing.Color]::FromArgb(243,156,18) }
                'finished' { $timerText = "OK $tStr"; $timerColor = [System.Drawing.Color]::FromArgb(39,174,96) }
                default    { $timerText = "START";    $timerColor = [System.Drawing.Color]::FromArgb(39,174,96) }
            }
            $it.SubItems.Add($timerText) | Out-Null
            $it.Tag = $task

            $rowColor = Get-PmTaskRowColor -Task $task -Today (Get-Date).Date
            Set-PmTaskRowColors -Item $it -RowColor $rowColor -TimeIsOverridden $isOverridden

            $lv.Items.Add($it) | Out-Null
        }

        $totals.Text = "Done: $doneCount of $($m.TaskCount)  •  $([Math]::Round($selectedMinutes/60.0, 2)) h"


        $lv.Add_ItemChecked({
            param($sender, $e)
            Handle-PmCheckboxChanged -Sender $sender -Event $e
        })

        $lv.Add_DoubleClick({
            param($sender, $e)
            Handle-PmItemDoubleClick -Sender $sender -Event $e
        })

        $it.UseItemStyleForSubItems = $false
        $it.SubItems[8].ForeColor = $timerColor
        $it.SubItems[8].Font = New-Object System.Drawing.Font("Consolas", 9, [System.Drawing.FontStyle]::Bold)

        # Store the ListView so timers can refresh specific rows
        if (-not $script:pmMachineListViews) { $script:pmMachineListViews = @{} }
        $script:pmMachineListViews[$m.MachineId] = $lv

        $lv.Add_MouseClick({
            param($sender, $e)
            if ($sender.Columns.Count -lt 9) { return }
            $timerColX = 0
            for ($i = 0; $i -lt 8; $i++) { $timerColX += $sender.Columns[$i].Width }
            if ($e.X -lt $timerColX) { return }
            if ($e.X -gt ($timerColX + $sender.Columns[8].Width)) { return }
            $hit = $sender.HitTest($e.Location)
            if (-not $hit.Item) { return }
            $task = $hit.Item.Tag
            $machine = $sender.Tag
            if (-not $task -or -not $machine) { return }
            Show-PmTaskTimerForm -Machine $machine -Task $task
        })

        # Right-click: edit the task (same flow as double-click) or copy.
        Add-PmListViewContextMenu -ListView $lv -Items @(
            @{ Text = 'Edit Task'; Script = {
                param($Lv)
                Handle-PmItemDoubleClick -Sender $Lv -Event $null
            } },
            @{ Text = '-' },
            @{ Text = 'Copy Item No.';  Column = 1; Copy = $true },
            @{ Text = 'Copy Component'; Column = 2; Copy = $true }
        )

        $tab.Controls.Add($lv)
        $script:pmMachineTabs.TabPages.Add($tab) | Out-Null
    }

    $script:pmSuppressEvents = $false
    # Newly built machine tabs must adopt the current window scale and theme.
    Invoke-ResponsiveRefresh
    Apply-UiTheme
    Update-PmSelectedHoursTotal
}

function Setup-PmChecklistSubTab {
    param($parentTab)

    $parentTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $parentTab.Padding = New-Object System.Windows.Forms.Padding(0)

    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'
    $root.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $root.AutoScroll = $true   # PM checklist content scrolls when the window is tiny
    $parentTab.Controls.Add($root)

    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Dock = 'Top'
    $toolbar.Height = 52
    $toolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $toolbar.WrapContents = $false
    $toolbar.AutoScroll = $true   # tiny windows: toolbar scrolls instead of clipping
    $toolbar.BackColor = [System.Drawing.Color]::Transparent
    $toolbar.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $root.Controls.Add($toolbar)

    # Import (paste)
    $importBtn = New-Button "+ Import PM Checklist" {
        $html = Show-PmChecklistPasteDialog
        if ($null -eq $html) { return }
        try {
            $summary = Import-PmChecklist -Html $html

            # Ensure the date picker matches the imported checklist's date
            $importDate = (Get-Date).Date
            if (-not [string]::IsNullOrWhiteSpace($summary.DateStamp)) {
                try { $importDate = [DateTime]$summary.DateStamp } catch {}
            }
            if ($script:pmDatePicker) { $script:pmDatePicker.Value = $importDate }

            $script:pmMachines = Load-PmMachines
            Refresh-PmMachineTabs

            [System.Windows.Forms.MessageBox]::Show(
                "Imported $($summary.MachineId)  ($($summary.DateStamp))`r`n$($summary.TaskCount) tasks`r`nArchived to:`r`n$($summary.HtmlPath)",
                "Import Complete", "OK", "Information")
        } catch {
            Write-Log "Import failed: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show("Import failed:`r`n$($_.Exception.Message)", "Error", "OK", "Error")
        }
    } -Style 'Primary' -Width 200 -Height 32 -TextAlign MiddleCenter
    $importBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($importBtn)

    # Import (fetch from eMARS — read-only; no paste needed)
    $fetchBtn = New-Button "+ Fetch from eMARS" {
        $result = Show-PmFetchEmarsDialog
        if ($null -eq $result) { return }
        try {
            $isBulk    = ($result -is [System.Array])
            $summaries = @($result)
            if ($summaries.Count -eq 0) { return }

            # Ensure the date picker matches the fetched checklist's date
            # (single fetch only; bulk keeps the worksheet date).
            $importDate = (Get-Date).Date
            if (-not $isBulk -and -not [string]::IsNullOrWhiteSpace($summaries[0].DateStamp)) {
                try { $importDate = [DateTime]$summaries[0].DateStamp } catch {}
            }
            if ($script:pmDatePicker) { $script:pmDatePicker.Value = $importDate }

            $script:pmMachines = Load-PmMachines
            Refresh-PmMachineTabs

            if (-not $isBulk) {
                $summary = $summaries[0]
                [System.Windows.Forms.MessageBox]::Show(
                    "Fetched $($summary.MachineId)  ($($summary.DateStamp))`r`n$($summary.TaskCount) tasks`r`nArchived to:`r`n$($summary.HtmlPath)",
                    "Fetch Complete", "OK", "Information")
            } else {
                Write-Log "Fetch from eMARS (bulk): imported $($summaries.Count) checklist(s)."
            }
        } catch {
            Write-Log "Fetch from eMARS failed: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show("Fetch from eMARS failed:`r`n$($_.Exception.Message)", "Error", "OK", "Error")
        }
    } -Style 'Primary' -Width 200 -Height 32 -TextAlign MiddleCenter
    $fetchBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($fetchBtn)

    # Scan archive for new raw HTML files
    $scanBtn = New-Button "Scan Archive" {
        try {
            $result = Sync-PmArchive
            $script:pmMachines = Load-PmMachines
            Refresh-PmMachineTabs
            $parts = @()
            if ($result.Processed -gt 0) { $parts += "$($result.Processed) new file$(if ($result.Processed -ne 1) { 's' }) imported" }
            if ($result.Removed   -gt 0) { $parts += "$($result.Removed) duplicate$(if ($result.Removed -ne 1) { 's' }) removed" }
            if ($parts.Count -eq 0)      { $parts += "Archive is clean" }
            [System.Windows.Forms.MessageBox]::Show(($parts -join ". ") + ".", "Scan Complete", "OK", "Information")
        } catch {
            Write-Log "Scan failed: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show("Scan failed:`r`n$($_.Exception.Message)", "Error", "OK", "Error")
        }
    } -Style 'Success' -Width 140 -Height 32 -TextAlign MiddleCenter
    $scanBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($scanBtn)

    # Reload (re-reads JSONs from disk without scanning for new files)
    $reloadBtn = New-Button "Reload" {
        $script:pmMachines = Load-PmMachines
        Refresh-PmMachineTabs
        Write-Log "PM Checklist: reloaded $($script:pmMachines.Count) machine(s)."
    } -Style 'Ghost' -Width 90 -Height 32 -TextAlign MiddleCenter
    $reloadBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($reloadBtn)

    $sendPmBtn = New-Button "Send Checklist" {
        $date   = $script:pmDatePicker.Value.Date
        $result = Send-PmChecklistToHistorian -Date $date

        if ($result.Written -eq 0) {
            [System.Windows.Forms.MessageBox]::Show(
                "Nothing to send for $($date.ToString('yyyy-MM-dd')).`r`n`r`nNo tasks are marked complete for that date.",
                "Send Checklist", "OK", "Information")
        } else {
            $msg = "Sent $($result.Written) machine checklist$(if ($result.Written -ne 1) { 's' }) to Historian for $($date.ToString('yyyy-MM-dd'))."
            $msg += "`r`n`r`nSending again for the same date will replace the previous version."
            [System.Windows.Forms.MessageBox]::Show($msg, "Send Checklist", "OK", "Information")
        }
        Write-Log "PM Checklist: sent $($result.Written) machine(s) for $($date.ToString('yyyy-MM-dd'))."
    } -Style 'Success' -Width 150 -Height 32 -TextAlign MiddleCenter
    $sendPmBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($sendPmBtn)

    # Date picker
    $lblDate = New-Object System.Windows.Forms.Label
    $lblDate.Text = "Date:"
    $lblDate.Size = New-Object System.Drawing.Size(44, 32)
    $lblDate.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblDate.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblDate.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblDate.Margin = New-Object System.Windows.Forms.Padding(0,0,4,0)
    $toolbar.Controls.Add($lblDate)

    $script:pmDatePicker = New-Object System.Windows.Forms.DateTimePicker
    $script:pmDatePicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
    $script:pmDatePicker.Size = New-Object System.Drawing.Size(120, 26)
    $script:pmDatePicker.Value = (Get-Date).Date
    $script:pmDatePicker.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $script:pmDatePicker.Margin = New-Object System.Windows.Forms.Padding(0,4,6,0)
    $script:pmDatePicker.Add_ValueChanged({ Refresh-PmMachineTabs })
    $toolbar.Controls.Add($script:pmDatePicker)

    $todayBtn = New-Button "Today" {
        $script:pmDatePicker.Value = (Get-Date).Date
    } -Style 'Ghost' -Width 70 -Height 32 -TextAlign MiddleCenter
    $todayBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($todayBtn)

    # Open archive folder
    $openFolderBtn = New-Button "Open Archive Folder" {
        $dir = Get-PmArchiveDir
        Start-Process $dir
    } -Style 'Ghost' -Width 170 -Height 32 -TextAlign MiddleCenter
    $openFolderBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($openFolderBtn)

    $script:pmGrandTotalLabel = New-Object System.Windows.Forms.Label
    $script:pmGrandTotalLabel.Text = "Today: 0 tasks / 0 h"
    $script:pmGrandTotalLabel.Size = New-Object System.Drawing.Size(200, 32)
    $script:pmGrandTotalLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $script:pmGrandTotalLabel.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $script:pmGrandTotalLabel.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $toolbar.Controls.Add($script:pmGrandTotalLabel)

    # Machine tabs
    $script:pmMachineTabs = New-Object System.Windows.Forms.TabControl
    $script:pmMachineTabs.Dock = 'Fill'
    $script:pmMachineTabs.Multiline = $true   # wrap machine-tab headers when tiny
    $script:pmMachineTabs.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $root.Controls.Add($script:pmMachineTabs)
    $script:pmMachineTabs.BringToFront()

    # Initial state: sync first, then load, then render today
    try {
        [void](Sync-PmArchive)
    } catch {
        Write-Log "Startup sync failed: $($_.Exception.Message)"
    }
    $script:pmMachines = Load-PmMachines
    Refresh-PmMachineTabs

    if (-not $script:pmTaskTimerTicker) {
        $script:pmTaskTimerTicker = New-Object System.Windows.Forms.Timer
        $script:pmTaskTimerTicker.Interval = 1000
        $script:pmTaskTimerTicker.Add_Tick({
            if (-not $script:pmMachineListViews) { return }
            foreach ($machineId in $script:pmMachineListViews.Keys) {
                $lv = $script:pmMachineListViews[$machineId]
                if (-not $lv -or $lv.IsDisposed) { continue }
                $machine = $lv.Tag
                if (-not $machine -or -not $machine.State) { continue }
                foreach ($item in $lv.Items) {
                    $task = $item.Tag
                    if (-not $task) { continue }
                    $e = $machine.State["$($task.ItemNo)"]
                    if ((Get-PmTaskTimerState -Entry $e) -ne 'running') { continue }
                    $sec = Get-PmTaskTimerElapsedSeconds -Entry $e
                    $item.SubItems[8].Text = "> " + (Format-JobTimerElapsed -Seconds $sec)
                }
            }
        })
        $script:pmTaskTimerTicker.Start()
    }

    Write-Log "PM Checklist sub-tab setup completed."
}

function Refresh-WeeklyWorksheetList {
    if (-not $script:wsListView) { return }
    if (-not $script:wsDatePicker) { return }

    $script:wsListView.BeginUpdate()
    try {
        $script:wsListView.Items.Clear()

        $date = $script:wsDatePicker.Value.Date
        $ws = $script:wsWorksheet
        if ($null -eq $ws -or $null -eq $ws.Rows) {
            if ($script:wsStatusLabel) {
                $script:wsStatusLabel.Text = "No worksheet loaded for $($date.ToString('yyyy-MM-dd'))."
            }
            return
        }

        $shown = 0
        foreach ($row in @($ws.Rows)) {
            $actual = if ($null -ne $row.ActualTime) { ("{0:F2}" -f [double]$row.ActualTime) } else { '' }
            $isAuto = ($null -ne $row.AutoValue) -and (-not $row.ManualOverride)

            $it = New-Object System.Windows.Forms.ListViewItem("$($row.WorkOrderNo)")
            $it.SubItems.Add("$($row.Acronym)")      | Out-Null
            $it.SubItems.Add("$($row.ClassCode)")    | Out-Null
            $it.SubItems.Add("$($row.Equipment)")    | Out-Null
            $it.SubItems.Add("$($row.DueDate)")      | Out-Null
            $it.SubItems.Add("$($row.PmDescription)")| Out-Null
            $it.SubItems.Add("$($row.Description)")  | Out-Null
            $it.SubItems.Add("$($row.EstimatedHrs)") | Out-Null
            $flash = if ($isAuto) { [string][char]0x26A1 } else { '' }
            $auditFlag = if ($row.NeedsAudit) { 'AUDIT' } else { '' }
            $it.SubItems.Add([string]$actual)   | Out-Null
            $it.SubItems.Add($flash)            | Out-Null
            $it.SubItems.Add($auditFlag)        | Out-Null
            $it.Tag = $row

            if ($row.NeedsAudit) {
                $it.UseItemStyleForSubItems = $false
                foreach ($sub in $it.SubItems) {
                    $sub.BackColor = [System.Drawing.Color]::FromArgb(255, 245, 190)
                }
            } elseif ($isAuto) {
                $it.UseItemStyleForSubItems = $false
                $it.SubItems[8].ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
                $it.SubItems[8].Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
            }

            $script:wsListView.Items.Add($it) | Out-Null
            $shown++
        }

        # Totals
        $sumEst = 0.0; $sumAct = 0.0; $sumReactive = 0.0; $audit = 0
        foreach ($row in @($ws.Rows)) {
            [void][double]::TryParse("$($row.EstimatedHrs)", [ref]$sumEst)
            if ($null -ne $row.ActualTime) {
                $sumAct += [double]$row.ActualTime
                if ("$($row.Acronym)" -eq 'ADMIN' -and "$($row.ClassCode)" -eq 'AA') {
                    $sumReactive += [double]$row.ActualTime
                }
            }
            if ($row.NeedsAudit) { $audit++ }
        }
        $diff = $sumAct - $sumEst
        $diffStr = if ($diff -ge 0) { "+{0:F2}" -f $diff } else { "{0:F2}" -f $diff }

        if ($script:wsStatusLabel) {
            $script:wsStatusLabel.Text = (
                "Rows: $shown" +
                "   Est: $("{0:F2}" -f $sumEst) h" +
                "   Actual: $("{0:F2}" -f $sumAct) h" +
                "   Reactive: $("{0:F2}" -f $sumReactive) h" +
                "   Diff: $diffStr h" +
                $(if ($audit -gt 0) { "   |   $audit NEEDS AUDIT" } else { '' })
            )
        }
    } finally {
        $script:wsListView.EndUpdate()
    }
}

function Show-WorksheetPasteDialog {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Paste eDAC Worksheet HTML"
    $form.Size = New-Object System.Drawing.Size(900, 700)
    $form.MinimumSize = New-Object System.Drawing.Size(700, 500)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $lblHead = New-Object System.Windows.Forms.Label
    $lblHead.Text = "Paste the raw HTML from the eDAC Weekly Assignment Worksheet (Ctrl-U, Ctrl-A, Ctrl-C)."
    $lblHead.Dock = 'Top'
    $lblHead.Height = 28
    $lblHead.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 0)
    $lblHead.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblHead)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(680, 10)
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 32)
    $cancelBtn.FlatStyle = 'Flat'
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = 'Hand'
    $cancelBtn.Anchor = 'Top,Right'
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $btnBar.Controls.Add($cancelBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "Import"
    $okBtn.Location = New-Object System.Drawing.Point(780, 10)
    $okBtn.Size = New-Object System.Drawing.Size(100, 32)
    $okBtn.FlatStyle = 'Flat'
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Cursor = 'Hand'
    $okBtn.Anchor = 'Top,Right'
    $okBtn.Add_Click({
        if ([string]::IsNullOrWhiteSpace($txtPaste.Text)) { return }
        $form.Tag = $txtPaste.Text
        $form.Close()
    })
    $btnBar.Controls.Add($okBtn)

    $txtPaste = New-Object System.Windows.Forms.TextBox
    $txtPaste.Multiline = $true
    $txtPaste.MaxLength = 0
    $txtPaste.Dock = 'Fill'
    $txtPaste.ScrollBars = 'Both'
    $txtPaste.WordWrap = $false
    $txtPaste.Font = New-Object System.Drawing.Font("Consolas", 8)
    $txtPaste.AcceptsReturn = $true
    $txtPaste.Padding = New-Object System.Windows.Forms.Padding(8)
    $form.Controls.Add($txtPaste)
    $txtPaste.BringToFront()

    # Offline path: import a previously saved <select> page or text dump.
    Add-PmPasteFileLoader -Bar $btnBar -TextBox $txtPaste | Out-Null

    $form.CancelButton = $cancelBtn
    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function Setup-WeeklyWorksheetSubTab {
    param($parentTab)

    $parentTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $parentTab.Padding = New-Object System.Windows.Forms.Padding(0)

    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'
    $root.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $root.AutoScroll = $true   # worksheet content scrolls when the window is tiny
    $parentTab.Controls.Add($root)

    # Bottom status bar
    $statusBar = New-Object System.Windows.Forms.Panel
    $statusBar.Dock = 'Bottom'
    $statusBar.Height = 26
    $statusBar.BackColor = [System.Drawing.Color]::FromArgb(236,240,241)
    $statusBar.Padding = New-Object System.Windows.Forms.Padding(8, 3, 8, 3)
    $root.Controls.Add($statusBar)

    $script:wsStatusLabel = New-Object System.Windows.Forms.Label
    $script:wsStatusLabel.Dock = 'Fill'
    $script:wsStatusLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $script:wsStatusLabel.Font = New-Object System.Drawing.Font("Consolas", 9)
    $script:wsStatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $script:wsStatusLabel.Text = "No worksheet loaded."
    $statusBar.Controls.Add($script:wsStatusLabel)

    # Toolbar
    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Dock = 'Top'
    $toolbar.Height = 52
    $toolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $toolbar.WrapContents = $false
    $toolbar.AutoScroll = $true   # tiny windows: toolbar scrolls instead of clipping
    $toolbar.BackColor = [System.Drawing.Color]::Transparent
    $toolbar.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $root.Controls.Add($toolbar)

    $fetchBtn = New-Button "Fetch from eDAC" {
        $url = "$($script:config.WorkTracking.eDacUrl)".Trim()
        Write-Log "eDAC fetch: starting (url configured: $(-not [string]::IsNullOrWhiteSpace($url)))"
        if ([string]::IsNullOrWhiteSpace($url)) {
            [System.Windows.Forms.MessageBox]::Show(
                "No eDAC URL configured.`r`n`r`nSet WorkTracking.eDacUrl in the Settings tab, or use Paste HTML.",
                "No URL", "OK", "Warning")
            return
        }
        $resp = $null
        $html = $null
        try {
            Write-Log "eDAC fetch: GET $url"
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            $resp = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 30
            $sw.Stop()
            $html = "$($resp.Content)"
            Write-Log "eDAC fetch: HTTP $($resp.StatusCode) in $($sw.ElapsedMilliseconds) ms, $($html.Length) chars (content-type '$($resp.Headers['Content-Type'])')"
            # Keep the raw page on disk for diagnosis (overwritten each fetch).
            $dump = Save-DebugHtml -Html $html -Tag 'edac-last'
            Write-Log "eDAC fetch: raw page dumped to $dump"

            $summary = New-WorksheetFromHtml -Html $html -Source 'url'
            $script:wsWorksheet = Get-WeeklyWorksheet -Date $script:wsDatePicker.Value.Date
            Refresh-WeeklyWorksheetList
			Refresh-JobLogList
            Write-Log "Weekly Worksheet: imported $($summary.DatesParsed) date(s), $($summary.TotalRows) total row(s)."
            $msg = "Imported $($summary.DatesParsed) date(s):`r`n" +
                   (($summary.Saved | ForEach-Object { "  $($_.Date) — $($_.Rows) row(s)" }) -join "`r`n")
            [System.Windows.Forms.MessageBox]::Show($msg, "Fetch Complete", "OK", "Information")
        } catch {
            $ex = $_.Exception
            Write-Log "eDAC fetch FAILED: $($ex.GetType().FullName): $($ex.Message)"
            if ($ex.InnerException) { Write-Log "eDAC fetch inner: $($ex.InnerException.GetType().FullName): $($ex.InnerException.Message)" }
            Write-Log "eDAC fetch stack: $($_.ScriptStackTrace)"
            if ($html) {
                $dump = Save-DebugHtml -Html $html -Tag 'edac-failed'
                Write-Log "eDAC fetch: failing page saved to $dump"
            }
            Flush-PmLog
            [System.Windows.Forms.MessageBox]::Show(
                "Fetch failed:`r`n$($ex.Message)`r`n`r`nDetails are in UI.log (and any fetched page is in the Debug Dumps folder).",
                "Error", "OK", "Error")
        }
    } -Style 'Primary' -Width 160 -Height 32 -TextAlign MiddleCenter
    $fetchBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($fetchBtn)

    $pasteBtn = New-Button "Paste HTML" {
        $html = Show-WorksheetPasteDialog
        if ($null -eq $html) { return }
        try {
            $summary = New-WorksheetFromHtml -Html $html -Source 'paste'
            $script:wsWorksheet = Get-WeeklyWorksheet -Date $script:wsDatePicker.Value.Date
            Refresh-WeeklyWorksheetList
			Refresh-JobLogList
            Write-Log "Weekly Worksheet: imported $($summary.DatesParsed) date(s), $($summary.TotalRows) total row(s)."
            $msg = "Imported $($summary.DatesParsed) date(s):`r`n" +
                   (($summary.Saved | ForEach-Object { "  $($_.Date) — $($_.Rows) row(s)" }) -join "`r`n")
            [System.Windows.Forms.MessageBox]::Show($msg, "Import Complete", "OK", "Information")
        } catch {
            Write-Log "Weekly Worksheet paste import failed: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show("Import failed:`r`n$($_.Exception.Message)", "Error", "OK", "Error")
        }
    } -Style 'Primary' -Width 130 -Height 32 -TextAlign MiddleCenter
    $pasteBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($pasteBtn)

    $syncBtn = New-Button "Sync Actual Times" {
        if ($null -eq $script:wsWorksheet) {
            [System.Windows.Forms.MessageBox]::Show("No worksheet loaded.", "Sync", "OK", "Information")
            return
        }
        Sync-WorksheetActualTimes -Worksheet $script:wsWorksheet -Date $script:wsDatePicker.Value.Date
        Import-WorksheetJobsToJobLog -Worksheet $script:wsWorksheet -Date $script:wsDatePicker.Value.Date | Out-Null
        Sync-WorksheetJobHours   -Worksheet $script:wsWorksheet -Date $script:wsDatePicker.Value.Date
        Add-WorksheetPlaceholders -Worksheet $script:wsWorksheet -Date $script:wsDatePicker.Value.Date
        Refresh-WeeklyWorksheetList
        Write-Log "Weekly Worksheet: manual sync."
    } -Style 'Success' -Width 160 -Height 32 -TextAlign MiddleCenter
    $syncBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($syncBtn)

    $sendDayBtn = New-Button "Send Day" {
        $date = $script:wsDatePicker.Value.Date
        $ws = $script:wsWorksheet
        if ($null -eq $ws) {
            [System.Windows.Forms.MessageBox]::Show("No worksheet loaded for $($date.ToString('yyyy-MM-dd')).", "Send Day", "OK", "Warning")
            return
        }

        # ---- 1. Audit-rows confirmation ----
        $auditCount = @(@($ws.Rows) | Where-Object { $_.NeedsAudit }).Count
        if ($auditCount -gt 0) {
            $confirmAudit = "Send worksheet for $($date.ToString('yyyy-MM-dd')) to Historian?`r`n`r`n$auditCount row(s) still need audit and will be excluded from the summary but included in the file with an AUDIT flag."
            $answerAudit = [System.Windows.Forms.MessageBox]::Show($confirmAudit, "Send Day",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($answerAudit -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        }

        # ---- 2. Missed-break check ----
        $missedBreaks = @(Test-MissedBreaksForDate -Date $date)
        $flagMissed = $false

        if ($missedBreaks.Count -gt 0) {
            $listText = ($missedBreaks | ForEach-Object { "  · $($_.Type)  ($($_.ScheduledMin) min)" }) -join "`r`n"
            $msg = @"
Unlogged breaks for $($date.ToString('yyyy-MM-dd')):

$listText

YES   — Mark these as MISSED. They will be recorded in the Historian.
NO    — I am still working and will take them. Nothing recorded.
CANCEL — Do not send yet.
"@
            $answerMissed = [System.Windows.Forms.MessageBox]::Show($msg, "Missed Breaks",
                [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
                [System.Windows.Forms.MessageBoxIcon]::Warning)

            if ($answerMissed -eq [System.Windows.Forms.DialogResult]::Cancel) { return }
            if ($answerMissed -eq [System.Windows.Forms.DialogResult]::Yes)    { $flagMissed = $true }
        }

        # ---- 3. Write the break.missed event first (if flagged) ----
        if ($flagMissed) {
            $bme = Send-BreakMissedToHistorian -Date $date -Missed $missedBreaks
            if ($null -eq $bme) {
                Write-Log "Send Day: break.missed write failed; continuing with worksheet send."
            }
        }

        # ---- 4. Send the worksheet ----
        $evt = Send-WorksheetDayToHistorian -Date $date -Worksheet $ws
        if ($null -eq $evt) {
            [System.Windows.Forms.MessageBox]::Show("Send failed. See log.", "Send Day", "OK", "Error")
        } else {
            $tail = if ($flagMissed) { "`r`n`r`nMissed breaks were recorded." } else { '' }
            [System.Windows.Forms.MessageBox]::Show("Sent to Historian.$tail", "Send Day", "OK", "Information")
        }
    } -Style 'Success' -Width 110 -Height 32 -TextAlign MiddleCenter
    $sendDayBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($sendDayBtn)

    $reloadBtn = New-Button "Reload" {
        $script:wsWorksheet = Get-WeeklyWorksheet -Date $script:wsDatePicker.Value.Date
        Refresh-WeeklyWorksheetList
    } -Style 'Ghost' -Width 90 -Height 32 -TextAlign MiddleCenter
    $reloadBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($reloadBtn)

    # Date picker
    $lblDate = New-Object System.Windows.Forms.Label
    $lblDate.Text = "Date:"
    $lblDate.Size = New-Object System.Drawing.Size(44, 32)
    $lblDate.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblDate.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblDate.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblDate.Margin = New-Object System.Windows.Forms.Padding(0,0,4,0)
    $toolbar.Controls.Add($lblDate)

    $script:wsDatePicker = New-Object System.Windows.Forms.DateTimePicker
    $script:wsDatePicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
    $script:wsDatePicker.Size = New-Object System.Drawing.Size(120, 26)
    $script:wsDatePicker.Value = (Get-Date).Date
    $script:wsDatePicker.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $script:wsDatePicker.Margin = New-Object System.Windows.Forms.Padding(0,4,6,0)
    $script:wsDatePicker.Add_ValueChanged({
        $script:wsWorksheet = Get-WeeklyWorksheet -Date $script:wsDatePicker.Value.Date
        Refresh-WeeklyWorksheetList
    })
    $toolbar.Controls.Add($script:wsDatePicker)

    $todayBtn = New-Button "Today" {
        $script:wsDatePicker.Value = (Get-Date).Date
    } -Style 'Ghost' -Width 70 -Height 32 -TextAlign MiddleCenter
    $todayBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($todayBtn)

    # ListView
    $script:wsListView = New-Object System.Windows.Forms.ListView
    $script:wsListView.Dock = 'Fill'
    $script:wsListView.Columns.Add("W/O #", 90)          | Out-Null
    $script:wsListView.Columns.Add("Acronym", 70)        | Out-Null
    $script:wsListView.Columns.Add("Class", 60)          | Out-Null
    $script:wsListView.Columns.Add("Equip", 60)          | Out-Null
    $script:wsListView.Columns.Add("Due", 85)            | Out-Null
    $script:wsListView.Columns.Add("PM Description", 220)| Out-Null
    $script:wsListView.Columns.Add("Description", 220)   | Out-Null
    $script:wsListView.Columns.Add("Est", 55)            | Out-Null
    $script:wsListView.Columns.Add("Act", 60)            | Out-Null
    $script:wsListView.Columns.Add("", 26)               | Out-Null
    $script:wsListView.Columns.Add("Flag", 60)           | Out-Null
    Set-ListViewStyle -ListView $script:wsListView
    $root.Controls.Add($script:wsListView)
    $script:wsListView.BringToFront()

    $doEditRow = {
        param($Lv)
        $sel = $Lv.SelectedItems
        if ($sel.Count -eq 0) { return }
        $row = $sel[0].Tag
        if (-not $row) { return }

        $result = Show-WorksheetRowEditor -Row $row
        if ($null -eq $result) { return }

        if ($result.Action -eq 'clear') {
            $row.ActualTime     = $null
            $row.AutoValue      = $null
            $row.ManualOverride = $false
            $row.NeedsAudit     = $false
        } elseif ($result.Action -eq 'save') {
            $row.ActualTime     = [double]$result.Value
            $row.ManualOverride = $true
            $row.NeedsAudit     = $false
        }

        Save-WeeklyWorksheet -Date $script:wsDatePicker.Value.Date -Worksheet $script:wsWorksheet | Out-Null
        Refresh-WeeklyWorksheetList
    }
    $script:wsListView.Add_DoubleClick({ & $doEditRow $script:wsListView })

    $doClearRow = {
        param($Lv)
        $sel = $Lv.SelectedItems
        if ($sel.Count -eq 0) { return }
        $row = $sel[0].Tag
        if (-not $row) { return }
        $answer = [System.Windows.Forms.MessageBox]::Show(
            "Clear the actual-time value for this row?`r`n(The auto value will be recomputed on the next sync.)",
            "Clear Auto Value",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        $row.ActualTime     = $null
        $row.AutoValue      = $null
        $row.ManualOverride = $false
        $row.NeedsAudit     = $false
        Save-WeeklyWorksheet -Date $script:wsDatePicker.Value.Date -Worksheet $script:wsWorksheet | Out-Null
        Refresh-WeeklyWorksheetList
    }
    Add-PmListViewContextMenu -ListView $script:wsListView -Items @(
        @{ Text = 'Edit Actual Hours'; Script = $doEditRow },
        @{ Text = 'Clear Auto Value';  Script = $doClearRow },
        @{ Text = '-' },
        @{ Text = 'Copy W/O #';      Column = 0; Copy = $true },
        @{ Text = 'Copy Description';Column = 6; Copy = $true }
    )

    # Initial load
    $script:wsWorksheet = Get-WeeklyWorksheet -Date $script:wsDatePicker.Value.Date
    Refresh-WeeklyWorksheetList

    Write-Log "Weekly Worksheet sub-tab setup completed."
}

# ============================================================
# Work Tracking — Historian sub-tab
# ============================================================

function Get-HistorianKindLabel {
    param([string]$Kind)
    switch ("$Kind") {
        'reactive'      { return 'Reactive' }
        'workorder'     { return 'Work Order' }
        'pm.checklist'  { return 'PM Checklist' }
        'worksheet'     { return 'Worksheet' }
        default         { return "$Kind" }
    }
}

# ============================================================
# Historian <-> parts-book insight layer
# ============================================================
# The pre-cross-referenced book data lets historian events (jobs, worksheets,
# PM checklists) be tied back to the exact figures/rows their parts came from.

function Resolve-PmHistorianContext {
    # Maps ONE historian event to related parts-book entries.
    # Part numbers (payload.job.parts / payload.parts) are looked up across the
    # books' section data (pre-cross-referenced DB first, CSV fallback).
    # Returns objects: Part, Book, Figure, No, Location, Qty (empty = no links).
    # -Books limits the scan (used by tests; the UI scans every searchable book).
    param($Event, [string[]]$Books = @())

    $out = @()
    if ($null -eq $Event) { return $out }

    $wanted = @()
    $jobParts = @()
    try {
        if ($Event.payload -and $Event.payload.job) { $jobParts = @($Event.payload.job.parts) }
        elseif ($Event.payload -and $Event.payload.parts) { $jobParts = @($Event.payload.parts) }
    } catch { }
    foreach ($p in $jobParts) {
        if ($null -eq $p) { continue }
        foreach ($k in @('PartNumber','PartNo','PART NO.','StockNo','STOCK NO.','NSN')) {
            try { $v = "$($p.$k)".Trim() } catch { $v = '' }
            if ($v -and $wanted -notcontains $v) { $wanted += $v }
        }
    }
    # Figure refs mentioned in the free text (resolved only via part matches —
    # a bare figure number exists in many books, so it never resolves alone).
    foreach ($txt in @("$($Event.summary)", "$($Event.detail)", "$($Event.payload.description)")) {
        foreach ($mm in [regex]::Matches($txt, '(?i)(?:figure\s*)?(\d+)\s*-\s*(\d+)')) {
            $r = "Figure $($mm.Groups[1].Value)-$($mm.Groups[2].Value)"
            if ($wanted -notcontains $r) { $wanted += $r }
        }
    }
    $partWanted = @($wanted | Where-Object { $_ -notmatch '^Figure \d+-\d+$' })
    if ($partWanted.Count -eq 0) { return $out }

    if (-not $script:pmHistSheetsCache) { $script:pmHistSheetsCache = @{} }
    if (-not $script:pmHistPartIndex)  { $script:pmHistPartIndex  = @{} }

    $scanBooks = if ($Books.Count -gt 0) { @($Books) } else { @(Get-SearchableBooks) }

    foreach ($book in $scanBooks) {
        # Prefer the book's own configured Volumes path so the folder resolves
        # even when it doesn't live directly under PartsBooksDirectory.
        $bpEntry = $null
        if ($script:config -and $script:config.Books) { $bpEntry = $script:config.Books.PSObject.Properties["$book"] }
        $volPath = if ($bpEntry) { "$($bpEntry.Value.VolumesToUrlCsvPath)" } else { '' }
        $bookDir = Get-PmBookDirectory -BookName "$book" -VolumesToUrlCsvPath $volPath -PartsBooksDirectory "$($script:config.PartsBooksDirectory)"
        if (-not $bookDir) { continue }
        if (-not $script:pmHistSheetsCache.ContainsKey($bookDir)) {
            try { $script:pmHistSheetsCache[$bookDir] = @(Get-PmBookSectionSheets -BookName "$book" -BookDirectory $bookDir) }
            catch { $script:pmHistSheetsCache[$bookDir] = @() }
        }
        foreach ($sheet in @($script:pmHistSheetsCache[$bookDir])) {
            $col = @{}
            for ($c = 0; $c -lt @($sheet.Headers).Count; $c++) { $col["$(@($sheet.Headers)[$c])".ToUpperInvariant()] = $c }
            $iPart  = $col['PART NO.']
            $iStock = $col['STOCK NO.']
            $iRef   = $col['REF.']
            $iNo    = $col['NO.']
            $iLoc   = $col['LOCATION']
            $iQty   = $col['QTY']
            foreach ($row in @($sheet.Rows)) {
                $rv = @($row)
                $part  = if ($null -ne $iPart  -and $iPart  -lt $rv.Count) { "$($rv[$iPart])".Trim() }  else { '' }
                $stock = if ($null -ne $iStock -and $iStock -lt $rv.Count) { "$($rv[$iStock])".Trim() } else { '' }
                $matched = $null
                foreach ($w in $partWanted) {
                    if ($w -and ($part -eq $w -or $stock -eq $w)) { $matched = $w; break }
                }
                if ($null -eq $matched) { continue }
                $ref = if ($null -ne $iRef -and $iRef -lt $rv.Count) { "$($rv[$iRef])" } else { '' }
                $fig = ''
                $fm = [regex]::Match($ref, '(?i)figure\s*(\d+)\s*-\s*(\d+)')
                if ($fm.Success) { $fig = "Figure $($fm.Groups[1].Value)-$($fm.Groups[2].Value)" }
                $dedupe = "$book|$fig|$part|$stock"
                if ($script:pmHistPartIndex.ContainsKey($dedupe)) { continue }
                $script:pmHistPartIndex[$dedupe] = $true
                $out += [pscustomobject]@{
                    Part     = $matched
                    Book     = "$book"
                    Figure   = $fig
                    No       = if ($null -ne $iNo  -and $iNo  -lt $rv.Count) { "$($rv[$iNo])" }  else { '' }
                    Location = if ($null -ne $iLoc -and $iLoc -lt $rv.Count) { "$($rv[$iLoc])" } else { '' }
                    Qty      = if ($null -ne $iQty -and $iQty -lt $rv.Count) { "$($rv[$iQty])" } else { '' }
                }
            }
        }
        # stop early once every wanted part has at least one hit
        $allFound = $true
        foreach ($w in $partWanted) {
            $hit = $false
            foreach ($o in $out) { if ($o.Part -eq $w) { $hit = $true; break } }
            if (-not $hit) { $allFound = $false; break }
        }
        if ($allFound) { break }
    }
    return $out
}

function Refresh-HistorianList {
    param([switch]$Force)
    if (-not $script:histListView) { return }

    $script:histListView.BeginUpdate()
    try {
        $script:histListView.Items.Clear()

        $events = Get-HistorianEventsCached -Force:$Force
        if ($null -eq $events) { $events = @() }

        # Apply filters
        $kindFilter    = if ($script:histKindFilter)    { "$($script:histKindFilter.SelectedItem)" } else { 'All' }
        $machineFilter = if ($script:histMachineFilter -and $script:histMachineFilter.SelectedItem) { "$($script:histMachineFilter.SelectedItem)" } else { '(any)' }
        $textFilter    = if ($script:histTextFilter)    { "$($script:histTextFilter.Text)".Trim().ToLower() } else { '' }
        $today         = (Get-Date).Date

        $shown = 0
        foreach ($e in $events) {
            if ($kindFilter -ne 'All') {
                if ("$($e.kind)" -ne $kindFilter) { continue }
            }
            if ($machineFilter -ne '(any)') {
                if ("$($e.machineId)" -ne $machineFilter) { continue }
            }
            if ($textFilter) {
                $hay = "$($e.summary) $($e.detail)".ToLower()
                if (-not $hay.Contains($textFilter)) { continue }
            }

            # Parse capturedAt for column display
            $when = ''
            $whenDate = [DateTime]::MinValue
            if ($e.capturedAt) {
                try { $whenDate = [DateTime]$e.capturedAt; $when = $whenDate.ToString("yyyy-MM-dd HH:mm") }
                catch { $when = "$($e.capturedAt)" }
            }

            $evtTime = ''
            if ($e.eventTime) {
                try { $evtTime = ([DateTime]$e.eventTime).ToString("MM-dd HH:mm") }
                catch { $evtTime = "$($e.eventTime)" }
            }

            $it = New-Object System.Windows.Forms.ListViewItem($when)
            $it.SubItems.Add((Get-HistorianKindLabel -Kind "$($e.kind)")) | Out-Null
            $it.SubItems.Add("$($e.machineId)") | Out-Null
            $it.SubItems.Add($evtTime)          | Out-Null
            $it.SubItems.Add("$($e.capturedBy)")| Out-Null
            $it.SubItems.Add("$($e.summary)")   | Out-Null
            $it.Tag = $e

            # Color: today's events get a subtle accent
            if ($whenDate -ne [DateTime]::MinValue -and $whenDate.Date -eq $today) {
                $it.UseItemStyleForSubItems = $false
                $it.SubItems[0].ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
                $it.SubItems[0].Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
            }

            $script:histListView.Items.Add($it) | Out-Null
            $shown++
        }

        if ($script:histStatusLabel) {
            $script:histStatusLabel.Text = "$shown of $(@($events).Count) event$(if (@($events).Count -ne 1) { 's' }) shown."
        }
    } finally {
        $script:histListView.EndUpdate()
    }
}

function Refresh-HistorianMachineFilter {
    param([switch]$Force)
    if (-not $script:histMachineFilter) { return }

    $previous = ''
    if ($script:histMachineFilter.SelectedItem) {
        $previous = "$($script:histMachineFilter.SelectedItem)"
    }

    $script:histMachineFilter.Items.Clear()
    [void]$script:histMachineFilter.Items.Add('(any)')

    $kindFilter = 'All'
    if ($script:histKindFilter -and $script:histKindFilter.SelectedItem) {
        $kindFilter = "$($script:histKindFilter.SelectedItem)"
    }

    $machines = @{}
    $eventItems = ConvertTo-FlatArray -Source (Get-HistorianEventsCached -Force:$Force)
    foreach ($e in @($eventItems)) {        if ($null -eq $e) { continue }
        if ($kindFilter -ne 'All' -and "$($e.kind)" -ne $kindFilter) { continue }
        $m = "$($e.machineId)".Trim()
        if ([string]::IsNullOrWhiteSpace($m)) { continue }
        $machines[$m] = $true
    }

    $sorted = @($machines.Keys | Sort-Object)
    Write-Host "[Historian] machine filter: kind='$kindFilter' -> $($sorted.Count) machine(s): $($sorted -join ', ')" -ForegroundColor Cyan

    foreach ($m in $sorted) {
        [void]$script:histMachineFilter.Items.Add($m)
    }

    if ($previous -and $script:histMachineFilter.Items.Contains($previous)) {
        $script:histMachineFilter.SelectedItem = $previous
    } else {
        $script:histMachineFilter.SelectedIndex = 0
    }
}

function Show-HistorianDebug {
    Write-Host ""
    Write-Host "===== HISTORIAN DEBUG =====" -ForegroundColor Cyan

    Write-Host "Kind dropdown:"
    if ($script:histKindFilter) {
        Write-Host "  Items.Count = $($script:histKindFilter.Items.Count)"
        for ($i = 0; $i -lt $script:histKindFilter.Items.Count; $i++) {
            $it = $script:histKindFilter.Items[$i]
            $tn = if ($null -eq $it) { '<null>' } else { $it.GetType().Name }
            Write-Host "    [$i] '$it'  (type=$tn)"
        }
        Write-Host "  SelectedIndex = $($script:histKindFilter.SelectedIndex)"
        Write-Host "  SelectedItem  = '$($script:histKindFilter.SelectedItem)'"
        Write-Host "  SelectedItem type = $($script:histKindFilter.SelectedItem.GetType().Name)"
    } else {
        Write-Host "  (script:histKindFilter is NULL)"
    }

    Write-Host "Machine dropdown:"
    if ($script:histMachineFilter) {
        Write-Host "  Items.Count = $($script:histMachineFilter.Items.Count)"
        for ($i = 0; $i -lt $script:histMachineFilter.Items.Count; $i++) {
            $it = $script:histMachineFilter.Items[$i]
            $tn = if ($null -eq $it) { '<null>' } else { $it.GetType().Name }
            Write-Host "    [$i] '$it'  (type=$tn)"
        }
        Write-Host "  SelectedIndex = $($script:histMachineFilter.SelectedIndex)"
        Write-Host "  SelectedItem  = '$($script:histMachineFilter.SelectedItem)'"
    } else {
        Write-Host "  (script:histMachineFilter is NULL)"
    }

    Write-Host "Raw events from Get-HistorianEvents:"
    $evs = Get-HistorianEvents
    Write-Host "  Total: $(@($evs).Count)"
    $i = 0
    foreach ($e in @($evs)) {
        $i++
        $k = "$($e.kind)"
        $m = "$($e.machineId)"
        Write-Host "  [$i] kind='$k'  machineId='$m'"
    }

    Write-Host "===========================" -ForegroundColor Cyan
    Write-Host ""
}

function Show-HistorianEventDetail {
    param($Event)

    if ($null -eq $Event) { return }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Historian Event"
    $form.Size = New-Object System.Drawing.Size(820, 620)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $closeBtn = New-Object System.Windows.Forms.Button
    $closeBtn.Text = "Close"
    $closeBtn.Size = New-Object System.Drawing.Size(100, 32)
    $closeBtn.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 112), 10)
    $closeBtn.Anchor = 'Top,Right'
    $closeBtn.FlatStyle = 'Flat'
    $closeBtn.FlatAppearance.BorderSize = 0
    $closeBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $closeBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $closeBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $closeBtn.Cursor = 'Hand'
    $closeBtn.Add_Click({ $form.Close() })
    $btnBar.Controls.Add($closeBtn)

    $top = New-Object System.Windows.Forms.Panel
    $top.Dock = 'Top'
    $top.Height = 110
    $top.BackColor = [System.Drawing.Color]::White
    $top.Padding = New-Object System.Windows.Forms.Padding(14)
    $form.Controls.Add($top)

    $meta = New-Object System.Windows.Forms.Label
    $meta.Dock = 'Fill'
    $meta.Font = New-Object System.Drawing.Font("Consolas", 9)
    $meta.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $meta.Text = @(
        "Kind:        $(Get-HistorianKindLabel -Kind "$($Event.kind)")"
        "Machine:     $($Event.machineId)"
        "Captured:    $($Event.capturedAt)  by $($Event.capturedBy)"
        "Event time:  $($Event.eventTime)"
        "Summary:     $($Event.summary)"
    ) -join "`r`n"
    $top.Controls.Add($meta)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Multiline = $true
    $txt.ReadOnly = $true
    $txt.ScrollBars = 'Both'
    $txt.WordWrap = $false
    $txt.Dock = 'Fill'
    $txt.Font = New-Object System.Drawing.Font("Consolas", 9)
    $txt.BackColor = [System.Drawing.Color]::White
    $txt.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $txt.Text = "$($Event.detail)"
    $form.Controls.Add($txt)
    $txt.BringToFront()

    $form.CancelButton = $closeBtn
    $form.ShowDialog() | Out-Null
}

function Get-HistorianEventWorkDate {
    # Returns the [DateTime] the event is "about" (work date), or $null.
    param($Event)
    if ($null -eq $Event) { return $null }

    $kind = "$($Event.kind)"

    if ($kind -eq 'worksheet' -and $Event.payload -and $Event.payload.date) {
        try { return ([DateTime]$Event.payload.date).Date } catch {}
    }
    if ($kind -eq 'pm.checklist' -and $Event.payload -and $Event.payload.checklistDate) {
        try { return ([DateTime]$Event.payload.checklistDate).Date } catch {}
    }
    if ($Event.eventTime) {
        try { return ([DateTime]$Event.eventTime).Date } catch {}
    }
    if ($Event.capturedAt) {
        try { return ([DateTime]$Event.capturedAt).Date } catch {}
    }
    return $null
}

function Format-HistorianTableRow {
    param(
        [string[]]$Cells,
        [int[]]$Widths,
        [string[]]$Aligns     # 'L' or 'R' per column
    )
    $parts = @()
    for ($i = 0; $i -lt $Cells.Count; $i++) {
        $c = "$($Cells[$i])"
        $w = $Widths[$i]
        if ($c.Length -gt $w) { $c = $c.Substring(0, [Math]::Max(0, $w - 3)) + '...' }
        if ($Aligns[$i] -eq 'R') { $parts += $c.PadLeft($w) }
        else                     { $parts += $c.PadRight($w) }
    }
    return ('  ' + ($parts -join '  '))
}

function Format-HistorianReport {
    param(
        [DateTime]$From,
        [DateTime]$To,
        [hashtable]$Sections,   # @{ Jobs=bool; Pm=bool; Worksheet=bool; Budget=bool }
        [array]$Events          # pre-filtered to range by caller
    )

    $W    = 100
    $sb   = New-Object System.Text.StringBuilder
    $eq   = '=' * $W
    $add  = { param($s) [void]$sb.AppendLine("$s") }

    # ---- Header ----
    & $add $eq
    $title = 'WORK TRACKING REPORT'
    $padL  = [Math]::Floor(($W - $title.Length) / 2)
    $padR  = $W - $title.Length - $padL
    & $add ((' ' * $padL) + $title + (' ' * $padR))
    & $add $eq

    $tech = "$($script:config.WorkTracking.TechnicianName)".Trim()
    if ([string]::IsNullOrWhiteSpace($tech)) { $tech = '(not set)' }

    & $add ("  Range:      {0}  to  {1}" -f $From.ToString('yyyy-MM-dd'), $To.ToString('yyyy-MM-dd'))
    & $add ("  Technician: {0}" -f $tech)
    & $add ("  Generated:  {0}" -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))
    & $add ("  Events:     {0}" -f @($Events).Count)
    & $add $eq
    & $add ''

    # ---------- [1] JOBS ----------
    if ($Sections.Jobs) {
        $jobEvents = @($Events | Where-Object { "$($_.kind)" -in @('reactive','workorder') })
        $reactive  = @($jobEvents | Where-Object { "$($_.kind)" -eq 'reactive' })
        $wos       = @($jobEvents | Where-Object { "$($_.kind)" -eq 'workorder' })

        & $add '[1] JOBS'
        & $add $eq
        & $add ''

        $widths = @(10, 12, 5, 5, 5, 8, 3, 38)
        $aligns = @('L','L','L','L','R','L','R','L')
        $head   = @('Date','Machine','Start','End','Hrs','WO#','Prt','Description')

        foreach ($pair in @(
            @{ Label = 'REACTIVE CALLS'; Items = $reactive }
            @{ Label = 'WORK ORDERS';    Items = $wos      }
        )) {
            if (@($pair.Items).Count -eq 0) { continue }
            & $add ("  $($pair.Label) ($(@($pair.Items).Count))")
            & $add ''
            & $add (Format-HistorianTableRow -Cells $head -Widths $widths -Aligns $aligns)
            & $add ('  ' + (($widths | ForEach-Object { '-' * $_ }) -join '  '))

            $sub = 0.0
            foreach ($e in $pair.Items) {
                $job  = if ($e.payload) { $e.payload.job } else { $null }
                $h    = if ($job) { Get-JobHours -Job $job } else { $null }
                if ($null -eq $h) { $h = 0 }
                $sub += $h

                $pdate = Get-HistorianEventWorkDate -Event $e
                $pdateStr = if ($pdate) { $pdate.ToString('yyyy-MM-dd') } else { '' }
                $prtCount = if ($job -and $job.parts) { @($job.parts).Count } else { 0 }

                & $add (Format-HistorianTableRow -Cells @(
                    $pdateStr,
                    "$($e.machineId)",
                    "$($job.startTime)",
                    "$($job.endTime)",
                    ("{0:F2}" -f $h),
                    "$($job.workOrderNo)",
                    "$prtCount",
                    "$($job.description)"
                ) -Widths $widths -Aligns $aligns)
            }
            & $add ''
            & $add ("  Subtotal:  {0} item{1}  ·  {2:F2} h" -f @($pair.Items).Count, $(if (@($pair.Items).Count -ne 1) { 's' } else { '' }), $sub)
            & $add ''
        }

        $reactiveH = 0.0
        foreach ($e in $reactive) {
            $h = Get-JobHours -Job $e.payload.job
            if ($null -ne $h) { $reactiveH += $h }
        }
        $woH = 0.0
        foreach ($e in $wos) {
            $h = Get-JobHours -Job $e.payload.job
            if ($null -ne $h) { $woH += $h }
        }
        & $add ("  JOBS TOTAL:  {0} item{1}  ·  {2:F2} h" -f $jobEvents.Count, $(if ($jobEvents.Count -ne 1) { 's' } else { '' }), ($reactiveH + $woH))
        & $add ''
    }

    # ---------- [2] PM CHECKLISTS ----------
    if ($Sections.Pm) {
        $pmEvents = @($Events | Where-Object { "$($_.kind)" -eq 'pm.checklist' })

        & $add '[2] PM CHECKLISTS'
        & $add $eq
        & $add ''

        if ($pmEvents.Count -eq 0) {
            & $add '  (none)'
            & $add ''
        } else {
            $widths = @(10, 12, 11, 7, 7)
            $aligns = @('L','L','L','R','R')
            $head   = @('Date','Machine','Checklist','Tasks','Hours')

            & $add (Format-HistorianTableRow -Cells $head -Widths $widths -Aligns $aligns)
            & $add ('  ' + (($widths | ForEach-Object { '-' * $_ }) -join '  '))

            $sub = 0.0
            foreach ($e in $pmEvents) {
                $p = $e.payload
                $dt = Get-HistorianEventWorkDate -Event $e
                $dtStr = if ($dt) { $dt.ToString('yyyy-MM-dd') } else { '' }
                $taskCount = if ($p -and $p.selectedTasks) { @($p.selectedTasks).Count } else { 0 }
                $hrs = if ($p -and $null -ne $p.totalHours) { [double]$p.totalHours } else { 0 }
                $sub += $hrs

                & $add (Format-HistorianTableRow -Cells @(
                    $dtStr, "$($e.machineId)", "$($p.checklistNo)", "$taskCount", ("{0:F2}" -f $hrs)
                ) -Widths $widths -Aligns $aligns)

                & $add ''

                # Per-task detail lines
                if ($p -and $p.selectedTasks) {
                    $taskWidths = @(8, 26, 12, 10, 6)
                    $taskAligns = @('L','L','L','R','R')
                    foreach ($t in @($p.selectedTasks)) {
                        $ovr  = if ($t.Override) { '*' } else { ' ' }
                        $due  = if ([string]::IsNullOrWhiteSpace("$($t.DueDate)")) { '--' } else { "$($t.DueDate)" }
                        $component = "$($t.Component)"
                        if ($component.Length -gt 26) { $component = $component.Substring(0, 23) + '...' }

                        & $add (Format-HistorianTableRow -Cells @(
                            ("   $ovr$($t.ItemNo)"),
                            $component,
                            $due,
                            "$($t.MinSkillLevel)",
                            ("{0:F2}" -f ($t.ActualTimeMin / 60.0))
                        ) -Widths $taskWidths -Aligns $taskAligns)
                    }
                    & $add ''
                }
            }
            & $add ''
            & $add ("  Subtotal:  {0} checklist{1}  ·  {2:F2} h" -f $pmEvents.Count, $(if ($pmEvents.Count -ne 1) { 's' } else { '' }), $sub)
            & $add ''
        }
    }

    # ---------- [3] WEEKLY WORKSHEETS ----------
    if ($Sections.Worksheet) {
        $wsEvents = @($Events | Where-Object { "$($_.kind)" -eq 'worksheet' })

        & $add '[3] WEEKLY WORKSHEETS'
        & $add $eq
        & $add ''

        if ($wsEvents.Count -eq 0) {
            & $add '  (none)'
            & $add ''
        } else {
            $widths = @(10, 6, 8, 8, 8, 6)
            $aligns = @('L','R','R','R','R','R')
            $head   = @('Date','Rows','Est','Act','Diff','Audit')

            & $add (Format-HistorianTableRow -Cells $head -Widths $widths -Aligns $aligns)
            & $add ('  ' + (($widths | ForEach-Object { '-' * $_ }) -join '  '))

            $sumE = 0.0; $sumA = 0.0
            foreach ($e in $wsEvents) {
                $p = $e.payload
                $dt = "$($p.date)"
                $diff = [double]$p.actHours - [double]$p.estHours
                $sumE += [double]$p.estHours
                $sumA += [double]$p.actHours
                & $add (Format-HistorianTableRow -Cells @(
                    $dt, "$($p.rowCount)",
                    ("{0:F2}" -f [double]$p.estHours),
                    ("{0:F2}" -f [double]$p.actHours),
                    ("{0}{1:F2}" -f $(if ($diff -ge 0) { '+' } else { '' }), $diff),
                    "$($p.auditCount)"
                ) -Widths $widths -Aligns $aligns)
            }
            & $add ''
            & $add ("  Subtotal:  {0} day{1}  ·  est {2:F2} h  ·  act {3:F2} h" -f $wsEvents.Count, $(if ($wsEvents.Count -ne 1) { 's' } else { '' }), $sumE, $sumA)
            & $add ''
        }
    }

    # ---------- [4] WORK BUDGET ROLL-UP ----------
    if ($Sections.Budget) {
        & $add '[4] WORK BUDGET ROLL-UP'
        & $add $eq
        & $add ''

        $wb = $script:config.WorkTracking.WorkBudget
        $target = if ($wb -and $wb.WorkTargetHours) { [double]$wb.WorkTargetHours } else { 6.5 }

        # Bucket job hours by date from source Jobs.json
        $jobsByDay = @{}
        $jobItems = ConvertTo-FlatArray -Source (Get-Jobs)
        foreach ($job in @($jobItems)) {
            if ($null -eq $job) { continue }
            $jd = ''
            if ($job.createdAt) {
                try { $jd = ([DateTime]$job.createdAt).Date.ToString('yyyy-MM-dd') }
                catch { $jd = "$($job.createdAt)".Split('T')[0] }
            }
            if ([string]::IsNullOrWhiteSpace($jd)) { continue }
            if (-not $jobsByDay.ContainsKey($jd)) { $jobsByDay[$jd] = 0.0 }
            $h = Get-JobHours -Job $job
            if ($null -ne $h) { $jobsByDay[$jd] += $h }
        }

        # Bucket PM hours by date from historian events
        $pmByDay = @{}
        foreach ($e in @($Events | Where-Object { "$($_.kind)" -eq 'pm.checklist' })) {
            $d = Get-HistorianEventWorkDate -Event $e
            if (-not $d) { continue }
            $key = $d.ToString('yyyy-MM-dd')
            if (-not $pmByDay.ContainsKey($key)) { $pmByDay[$key] = 0.0 }
            if ($e.payload -and $null -ne $e.payload.totalHours) {
                $pmByDay[$key] += [double]$e.payload.totalHours
            }
        }

        # Bucket breaks by date
        $breaksByDay = @{}
        $breakItems = ConvertTo-FlatArray -Source (Get-Breaks)
        foreach ($b in @($breakItems)) {
            if ($null -eq $b) { continue }
            $d = "$($b.date)"
            if ([string]::IsNullOrWhiteSpace($d)) { continue }

            $dm = $b.durationMin
            while ($dm -is [System.Array]) {
                if ($dm.Count -eq 0) { $dm = 0; break }
                $dm = $dm[0]
            }

            if (-not $breaksByDay.ContainsKey($d)) { $breaksByDay[$d] = 0 }
            $breaksByDay[$d] += [int]$dm
        }

        # Collect only days with activity in the range
        $activeDays = New-Object System.Collections.ArrayList
        $d = $From.Date
        while ($d -le $To.Date) {
            $key = $d.ToString('yyyy-MM-dd')
            $jH = if ($jobsByDay.ContainsKey($key))   { [Math]::Round($jobsByDay[$key], 2) }   else { 0.0 }
            $pH = if ($pmByDay.ContainsKey($key))     { [Math]::Round($pmByDay[$key], 2) }     else { 0.0 }
            $bM = if ($breaksByDay.ContainsKey($key)) { [int]$breaksByDay[$key] }              else { 0 }
            if ($jH -gt 0 -or $pH -gt 0 -or $bM -gt 0) {
                [void]$activeDays.Add([PSCustomObject]@{
                    Date       = $key
                    Jobs       = $jH
                    Pm         = $pH
                    BreakMin   = $bM
                    Work       = [Math]::Round($jH + $pH, 2)
                })
            }
            $d = $d.AddDays(1)
        }

        if ($activeDays.Count -eq 0) {
            & $add '  (no tracked work in this range)'
            & $add ''
        } else {
            $widths = @(10, 8, 7, 7, 7, 7, 7, 8)
            $aligns = @('L','R','R','R','R','R','R','L')
            $head   = @('Date','Jobs','PM','Work','Break','Target','Diff','Status')

            & $add (Format-HistorianTableRow -Cells $head -Widths $widths -Aligns $aligns)
            & $add ('  ' + (($widths | ForEach-Object { '-' * $_ }) -join '  '))

            $rangeWork = 0.0
            $rangeTarget = 0.0
            $rangeBreak = 0
            foreach ($row in $activeDays) {
                $diff = [Math]::Round($row.Work - $target, 2)
                $status = if ($diff -gt 0) { 'OVER' } else { 'OK' }
                $rangeWork   += $row.Work
                $rangeTarget += $target
                $rangeBreak  += $row.BreakMin

                & $add (Format-HistorianTableRow -Cells @(
                    $row.Date,
                    ("{0:F2}" -f $row.Jobs),
                    ("{0:F2}" -f $row.Pm),
                    ("{0:F2}" -f $row.Work),
                    ("{0:F2}" -f ($row.BreakMin / 60.0)),
                    ("{0:F2}" -f $target),
                    ("{0}{1:F2}" -f $(if ($diff -ge 0) { '+' } else { '' }), $diff),
                    $status
                ) -Widths $widths -Aligns $aligns)
            }

            & $add ''
            & $add ("  ACTIVE DAYS:  {0}   WORK: {1:F2} h   TARGET: {2:F2} h   DIFF: {3}{4:F2} h" -f `
                $activeDays.Count, $rangeWork, $rangeTarget,
                $(if (($rangeWork - $rangeTarget) -ge 0) { '+' } else { '' }),
                ($rangeWork - $rangeTarget))
            & $add ("  BREAKS LOGGED: {0:F2} h" -f ($rangeBreak / 60.0))
            & $add ''
        }
    }

    # ---- Footer ----
    & $add $eq
    $end = 'END OF REPORT'
    $padL = [Math]::Floor(($W - $end.Length) / 2)
    $padR = $W - $end.Length - $padL
    & $add ((' ' * $padL) + $end + (' ' * $padR))
    & $add $eq

    return $sb.ToString()
}

function Get-HistorianReportDirectory {
    $rel = $script:config.WorkTracking.ReportsDirectory
    if ([string]::IsNullOrWhiteSpace($rel)) { return (Join-Path $script:config.RootDirectory 'Work Tracking\Reports') }
    if ([System.IO.Path]::IsPathRooted($rel)) { return $rel }
    return (Join-Path $script:config.RootDirectory $rel)
}

function ConvertTo-HistorianReportHtml {
    # Wraps the ASCII report text in a minimal HTML page.  The <pre> tag
    # preserves column alignment; all we do on top of that is apply a
    # monospace font and a card-style frame.
    param(
        [string]$Text,
        [string]$Title = 'Work Tracking Report'
    )

    if ($null -eq $Text) { $Text = '' }

    $encoded = $Text.
        Replace('&', '&amp;').
        Replace('<', '&lt;').
        Replace('>', '&gt;')

    $safeTitle = [System.Net.WebUtility]::HtmlEncode($Title)

    # CSS is a literal here-string (single-quoted) — no interpolation.
    # Font stack: Consolas on Windows, Courier New as fallback.  Print
    # rules strip the card chrome so Ctrl+P gives clean monospace output.
    $css = @'
* { box-sizing: border-box; }

html {
  background: #4a5568;
}

body {
  margin: 0;
  padding: 24px;
  min-height: 100vh;
  display: flex;
  justify-content: center;
  align-items: flex-start;
  font-family: "Segoe UI", Tahoma, sans-serif;
  font-size: 13px;
}

.page {
  width: 8.5in;
  min-height: 11in;
  padding: 0.5in 0.4in;
  background: #ffffff;
  box-shadow: 0 10px 30px rgba(0, 0, 0, 0.35);
  border-radius: 2px;
  display: flex;
  justify-content: center;
  align-items: flex-start;
  overflow: hidden;
}

pre {
  margin: 0;
  padding: 0;
  font-family: Consolas, "Liberation Mono", "Courier New", monospace;
  font-size: 8.5pt;
  line-height: 1.35;
  white-space: pre;
  color: #1a2332;
  text-align: left;
  overflow-x: auto;
  max-width: 100%;
}

@media print {
  @page { size: letter portrait; margin: 0.5in; }

  html, body {
    background: #ffffff;
    padding: 0;
    margin: 0;
    display: block;
    text-align: center;
    min-height: auto;
  }

  .page {
    display: inline-block;
    width: auto;
    min-height: auto;
    padding: 0;
    margin: 0 auto;
    box-shadow: none;
    border-radius: 0;
    text-align: left;
    overflow: visible;
  }

  pre {
    font-size: 8.5pt;
    line-height: 1.3;
    overflow: visible;
    max-width: none;
    margin: 0;
  }
}
'@

    return @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>$safeTitle</title>
<style>
$css
</style>
</head>
<body>
<div class="page">
<pre>$encoded</pre>
</div>
</body>
</html>
"@
}

function Show-HistorianReportDialog {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Generate Report'
    $form.Size = New-Object System.Drawing.Size(1000, 760)
    $form.MinimumSize = New-Object System.Drawing.Size(700, 500)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $true
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # ---------- bottom bar ----------
    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $form.Controls.Add($btnBar)

    $closeBtn = New-Object System.Windows.Forms.Button
    $closeBtn.Text = "Close"
    $closeBtn.Size = New-Object System.Drawing.Size(90, 32)
    $closeBtn.Location = New-Object System.Drawing.Point(880, 10)
    $closeBtn.Anchor = 'Top,Right'
    $closeBtn.FlatStyle = 'Flat'
    $closeBtn.FlatAppearance.BorderSize = 0
    $closeBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $closeBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $closeBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $closeBtn.Cursor = 'Hand'
    $closeBtn.Add_Click({ $form.Close() })
    $btnBar.Controls.Add($closeBtn)

    $previewBtn = New-Object System.Windows.Forms.Button
    $previewBtn.Text = "Preview"
    $previewBtn.Size = New-Object System.Drawing.Size(150, 32)
    $previewBtn.Location = New-Object System.Drawing.Point(400, 10)
    $previewBtn.Anchor = 'Top,Right'
    $previewBtn.FlatStyle = 'Flat'
    $previewBtn.FlatAppearance.BorderSize = 0
    $previewBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $previewBtn.ForeColor = [System.Drawing.Color]::White
    $previewBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $previewBtn.Cursor = 'Hand'
    $btnBar.Controls.Add($previewBtn)

    $copyBtn = New-Object System.Windows.Forms.Button
    $copyBtn.Text = "Copy to Clipboard"
    $copyBtn.Size = New-Object System.Drawing.Size(150, 32)
    $copyBtn.Location = New-Object System.Drawing.Point(710, 10)
    $copyBtn.Anchor = 'Top,Right'
    $copyBtn.FlatStyle = 'Flat'
    $copyBtn.FlatAppearance.BorderSize = 0
    $copyBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $copyBtn.ForeColor = [System.Drawing.Color]::White
    $copyBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $copyBtn.Cursor = 'Hand'
    $btnBar.Controls.Add($copyBtn)

    $saveBtn = New-Object System.Windows.Forms.Button
    $saveBtn.Text = "Save to File"
    $saveBtn.Size = New-Object System.Drawing.Size(140, 32)
    $saveBtn.Location = New-Object System.Drawing.Point(560, 10)
    $saveBtn.Anchor = 'Top,Right'
    $saveBtn.FlatStyle = 'Flat'
    $saveBtn.FlatAppearance.BorderSize = 0
    $saveBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $saveBtn.ForeColor = [System.Drawing.Color]::White
    $saveBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $saveBtn.Cursor = 'Hand'
    $btnBar.Controls.Add($saveBtn)

    # ---------- top options ----------
    $top = New-Object System.Windows.Forms.Panel
    $top.Dock = 'Top'
    $top.Height = 90
    $top.BackColor = [System.Drawing.Color]::White
    $top.Padding = New-Object System.Windows.Forms.Padding(12)
    $form.Controls.Add($top)

    $lblFrom = New-Object System.Windows.Forms.Label
    $lblFrom.Text = "From:"
    $lblFrom.Location = New-Object System.Drawing.Point(12, 22)
    $lblFrom.Size = New-Object System.Drawing.Size(46, 22)
    $lblFrom.TextAlign = 'MiddleRight'
    $lblFrom.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $top.Controls.Add($lblFrom)

    $dtpFrom = New-Object System.Windows.Forms.DateTimePicker
    $dtpFrom.Format = 'Short'
    $dtpFrom.Location = New-Object System.Drawing.Point(64, 20)
    $dtpFrom.Size = New-Object System.Drawing.Size(120, 24)
    $dtpFrom.Value = (Get-Date).Date.AddDays(-6)
    $top.Controls.Add($dtpFrom)

    $lblTo = New-Object System.Windows.Forms.Label
    $lblTo.Text = "To:"
    $lblTo.Location = New-Object System.Drawing.Point(200, 22)
    $lblTo.Size = New-Object System.Drawing.Size(30, 22)
    $lblTo.TextAlign = 'MiddleRight'
    $lblTo.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $top.Controls.Add($lblTo)

    $dtpTo = New-Object System.Windows.Forms.DateTimePicker
    $dtpTo.Format = 'Short'
    $dtpTo.Location = New-Object System.Drawing.Point(236, 20)
    $dtpTo.Size = New-Object System.Drawing.Size(120, 24)
    $dtpTo.Value = (Get-Date).Date
    $top.Controls.Add($dtpTo)

    $lblSections = New-Object System.Windows.Forms.Label
    $lblSections.Text = "Sections:"
    $lblSections.Location = New-Object System.Drawing.Point(380, 22)
    $lblSections.Size = New-Object System.Drawing.Size(70, 22)
    $lblSections.TextAlign = 'MiddleRight'
    $lblSections.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $top.Controls.Add($lblSections)

    $cbJobs = New-Object System.Windows.Forms.CheckBox
    $cbJobs.Text = "Jobs"; $cbJobs.Checked = $true
    $cbJobs.Location = New-Object System.Drawing.Point(456, 20)
    $cbJobs.Size = New-Object System.Drawing.Size(60, 24)
    $top.Controls.Add($cbJobs)

    $cbPm = New-Object System.Windows.Forms.CheckBox
    $cbPm.Text = "PM"; $cbPm.Checked = $true
    $cbPm.Location = New-Object System.Drawing.Point(520, 20)
    $cbPm.Size = New-Object System.Drawing.Size(60, 24)
    $top.Controls.Add($cbPm)

    $cbWs = New-Object System.Windows.Forms.CheckBox
    $cbWs.Text = "Worksheet"; $cbWs.Checked = $true
    $cbWs.Location = New-Object System.Drawing.Point(580, 20)
    $cbWs.Size = New-Object System.Drawing.Size(100, 24)
    $top.Controls.Add($cbWs)

    $cbBudget = New-Object System.Windows.Forms.CheckBox
    $cbBudget.Text = "Budget"; $cbBudget.Checked = $true
    $cbBudget.Location = New-Object System.Drawing.Point(690, 20)
    $cbBudget.Size = New-Object System.Drawing.Size(80, 24)
    $top.Controls.Add($cbBudget)

    $generateBtn = New-Object System.Windows.Forms.Button
    $generateBtn.Text = "Generate"
    $generateBtn.Location = New-Object System.Drawing.Point(64, 52)
    $generateBtn.Size = New-Object System.Drawing.Size(120, 28)
    $generateBtn.FlatStyle = 'Flat'
    $generateBtn.FlatAppearance.BorderSize = 0
    $generateBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $generateBtn.ForeColor = [System.Drawing.Color]::White
    $generateBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $generateBtn.Cursor = 'Hand'
    $top.Controls.Add($generateBtn)

    # ---------- preview ----------
    $txtPreview = New-Object System.Windows.Forms.TextBox
    $txtPreview.Multiline = $true
    $txtPreview.ReadOnly = $true
    $txtPreview.ScrollBars = 'Both'
    $txtPreview.WordWrap = $false
    $txtPreview.MaxLength = 0
    $txtPreview.Dock = 'Fill'
    $txtPreview.Font = New-Object System.Drawing.Font("Consolas", 9)
    $txtPreview.BackColor = [System.Drawing.Color]::White
    $txtPreview.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $txtPreview.Text = "(Click Generate)"
    $form.Controls.Add($txtPreview)
    $txtPreview.BringToFront()

    # ---------- state ----------
    $script:__hr_lastText = ''
    $script:__hr_lastRange = ''

    $doGenerate = {
        $from = $dtpFrom.Value.Date
        $to   = $dtpTo.Value.Date
        if ($to -lt $from) {
            [System.Windows.Forms.MessageBox]::Show("'To' must be on or after 'From'.", "Generate", "OK", "Warning")
            return
        }

        # Filter events to range (force a re-read so a just-written event
        # is always included even if the UI cache hasn't refreshed yet)
        $all = Get-HistorianEventsCached -Force
        $filtered = @()
        foreach ($e in @($all)) {
            $d = Get-HistorianEventWorkDate -Event $e
            if ($null -eq $d) { continue }
            if ($d -ge $from -and $d -le $to) { $filtered += $e }
        }

        $sections = @{
            Jobs      = $cbJobs.Checked
            Pm        = $cbPm.Checked
            Worksheet = $cbWs.Checked
            Budget    = $cbBudget.Checked
        }

        $text = Format-HistorianReport -From $from -To $to -Sections $sections -Events $filtered
        $txtPreview.Text = $text
        $script:__hr_lastText = $text
        $script:__hr_lastRange = "$($from.ToString('yyyy-MM-dd'))_to_$($to.ToString('yyyy-MM-dd'))"
    }

    $generateBtn.Add_Click($doGenerate)

    $previewBtn.Add_Click({
        if ([string]::IsNullOrWhiteSpace($script:__hr_lastText)) {
            [System.Windows.Forms.MessageBox]::Show("Generate a report first.", "Preview", "OK", "Warning")
            return
        }
        try {
            $tempHtml = Join-Path ([System.IO.Path]::GetTempPath()) 'PartsMgmt_ReportPreview.html'
            $html = ConvertTo-HistorianReportHtml -Text $script:__hr_lastText
            [System.IO.File]::WriteAllText($tempHtml, $html, (New-Object System.Text.UTF8Encoding($false)))
            # In-app preview (WebBrowser); "Open in Browser" lives in the viewer.
            Show-PmHtmlViewer -Title "Work Tracking Report — $($script:__hr_lastRange)" -Path $tempHtml
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Preview failed: $($_.Exception.Message)", "Preview", "OK", "Error")
        }
    })

    $copyBtn.Add_Click({
        if ([string]::IsNullOrWhiteSpace($script:__hr_lastText)) {
            [System.Windows.Forms.MessageBox]::Show("Generate a report first.", "Copy", "OK", "Warning")
            return
        }
        try {
            [System.Windows.Forms.Clipboard]::SetText($script:__hr_lastText)
            [System.Windows.Forms.MessageBox]::Show("Report copied to clipboard.", "Copy", "OK", "Information")
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Copy failed: $($_.Exception.Message)", "Copy", "OK", "Error")
        }
    })

    $saveBtn.Add_Click({
        if ([string]::IsNullOrWhiteSpace($script:__hr_lastText)) {
            [System.Windows.Forms.MessageBox]::Show("Generate a report first.", "Save", "OK", "Warning")
            return
        }
        $dir = Get-HistorianReportDirectory
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

        $defaultName = "Report_$(Get-Date -Format 'yyyy-MM-dd_HHmmss').html"
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = "HTML Report (*.html)|*.html|Text file (*.txt)|*.txt"
        $dlg.InitialDirectory = $dir
        $dlg.FileName = $defaultName
        $dlg.Title = "Save Report"
        if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

        try {
            $ext = [System.IO.Path]::GetExtension($dlg.FileName).ToLowerInvariant()
            if ($ext -eq '.html' -or $ext -eq '.htm') {
                $html = ConvertTo-HistorianReportHtml -Text $script:__hr_lastText
                [System.IO.File]::WriteAllText(
                    $dlg.FileName, $html,
                    (New-Object System.Text.UTF8Encoding($false)))
            } else {
                $script:__hr_lastText | Set-Content -Path $dlg.FileName -Encoding UTF8
            }

            $open = [System.Windows.Forms.MessageBox]::Show(
                "Saved to:`r`n$($dlg.FileName)`r`n`r`nOpen it now?",
                "Save", [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Information)
            if ($open -eq [System.Windows.Forms.DialogResult]::Yes) {
                if ($ext -eq '.html' -or $ext -eq '.htm') {
                    Show-PmHtmlViewer -Title "Work Tracking Report — $([System.IO.Path]::GetFileName($dlg.FileName))" -Path $dlg.FileName
                } else {
                    Start-Process $dlg.FileName
                }
            }
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Save failed: $($_.Exception.Message)", "Save", "OK", "Error")
        }
    })

    $form.CancelButton = $closeBtn

    $form.Add_Shown({ & $doGenerate })

    $form.ShowDialog() | Out-Null
}

function Setup-HistorianSubTab {
    param($parentTab)

    $parentTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $parentTab.Padding = New-Object System.Windows.Forms.Padding(0)

    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'
    $root.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $root.AutoScroll = $true   # historian content scrolls when the window is tiny
    $parentTab.Controls.Add($root)

    # Status bar
    $statusBar = New-Object System.Windows.Forms.Panel
    $statusBar.Dock = 'Bottom'
    $statusBar.Height = 26
    $statusBar.BackColor = [System.Drawing.Color]::FromArgb(236,240,241)
    $statusBar.Padding = New-Object System.Windows.Forms.Padding(8, 3, 8, 3)
    $root.Controls.Add($statusBar)

    $script:histStatusLabel = New-Object System.Windows.Forms.Label
    $script:histStatusLabel.Dock = 'Fill'
    $script:histStatusLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $script:histStatusLabel.Font = New-Object System.Drawing.Font("Consolas", 9)
    $script:histStatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $script:histStatusLabel.Text = "0 events"
    $statusBar.Controls.Add($script:histStatusLabel)

    # Toolbar
    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Dock = 'Top'
    $toolbar.Height = 52
    $toolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $toolbar.WrapContents = $false
    $toolbar.AutoScroll = $true   # tiny windows: toolbar scrolls instead of clipping
    $toolbar.BackColor = [System.Drawing.Color]::Transparent
    $toolbar.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $root.Controls.Add($toolbar)

    $refreshBtn = New-Button "Refresh" {
        Refresh-HistorianMachineFilter -Force
        Refresh-HistorianList -Force
    } -Style 'Primary' -Width 100 -Height 32 -TextAlign MiddleCenter
    $refreshBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($refreshBtn)

    $openFileBtn = New-Button "Open Historian File" {
        $p = Get-HistorianFilePath
        if (Test-Path $p) { Start-Process $p }
        else { [System.Windows.Forms.MessageBox]::Show("Historian file not found.", "Historian", "OK", "Warning") }
    } -Style 'Ghost' -Width 160 -Height 32 -TextAlign MiddleCenter
    $openFileBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($openFileBtn)

    $lblKind = New-Object System.Windows.Forms.Label
    $lblKind.Text = "Kind:"
    $lblKind.Size = New-Object System.Drawing.Size(40, 32)
    $lblKind.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblKind.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblKind.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblKind.Margin = New-Object System.Windows.Forms.Padding(0,0,4,0)
    $toolbar.Controls.Add($lblKind)

    $script:histKindFilter = New-Object System.Windows.Forms.ComboBox
    $script:histKindFilter.DropDownStyle = 'DropDownList'
    $script:histKindFilter.Size = New-Object System.Drawing.Size(130, 26)
    $script:histKindFilter.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $script:histKindFilter.Margin = New-Object System.Windows.Forms.Padding(0,4,6,0)
    foreach ($k in @('All','reactive','workorder','pm.checklist','worksheet')) {
        [void]$script:histKindFilter.Items.Add($k)
    }
    $script:histKindFilter.SelectedIndex = 0
    $script:histKindFilter.Add_SelectedIndexChanged({
        Refresh-HistorianMachineFilter
        Refresh-HistorianList
    })
    $toolbar.Controls.Add($script:histKindFilter)

    $lblMachine = New-Object System.Windows.Forms.Label
    $lblMachine.Text = "Machine:"
    $lblMachine.Size = New-Object System.Drawing.Size(66, 32)
    $lblMachine.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblMachine.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblMachine.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblMachine.Margin = New-Object System.Windows.Forms.Padding(0,0,4,0)
    $toolbar.Controls.Add($lblMachine)

    $script:histMachineFilter = New-Object System.Windows.Forms.ComboBox
    $script:histMachineFilter.DropDownStyle = 'DropDownList'
    $script:histMachineFilter.Size = New-Object System.Drawing.Size(140, 26)
    $script:histMachineFilter.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $script:histMachineFilter.Margin = New-Object System.Windows.Forms.Padding(0,4,6,0)
    [void]$script:histMachineFilter.Items.Add('(any)')
    $script:histMachineFilter.SelectedIndex = 0
    $script:histMachineFilter.Add_SelectedIndexChanged({ Refresh-HistorianList })
    $toolbar.Controls.Add($script:histMachineFilter)

    $lblText = New-Object System.Windows.Forms.Label
    $lblText.Text = "Search:"
    $lblText.Size = New-Object System.Drawing.Size(56, 32)
    $lblText.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblText.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblText.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblText.Margin = New-Object System.Windows.Forms.Padding(0,0,4,0)
    $toolbar.Controls.Add($lblText)

    $script:histTextFilter = New-Object System.Windows.Forms.TextBox
    $script:histTextFilter.Size = New-Object System.Drawing.Size(220, 26)
    $script:histTextFilter.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $script:histTextFilter.Margin = New-Object System.Windows.Forms.Padding(0,4,6,0)
    $script:histTextFilter.Add_TextChanged({ Refresh-HistorianList })
    $toolbar.Controls.Add($script:histTextFilter)

    $debugBtn = New-Button "Debug Dump" {
        Show-HistorianDebug
    } -Style 'Ghost' -Width 110 -Height 32 -TextAlign MiddleCenter
    $debugBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($debugBtn)

    $reportBtn = New-Button "Generate Report" {
        Show-HistorianReportDialog
    } -Style 'Success' -Width 140 -Height 32 -TextAlign MiddleCenter
    $reportBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($reportBtn)

    $clearBtn = New-Button "Clear Filters" {
        $script:histKindFilter.SelectedIndex = 0
        $script:histMachineFilter.SelectedIndex = 0
        $script:histTextFilter.Text = ''
        Refresh-HistorianList
    } -Style 'Ghost' -Width 110 -Height 32 -TextAlign MiddleCenter
    $clearBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $toolbar.Controls.Add($clearBtn)

    # ListView
    $script:histListView = New-Object System.Windows.Forms.ListView
    $script:histListView.Dock = 'Fill'
    $script:histListView.Columns.Add("Captured", 140)    | Out-Null
    $script:histListView.Columns.Add("Kind", 110)        | Out-Null
    $script:histListView.Columns.Add("Machine", 110)     | Out-Null
    $script:histListView.Columns.Add("Event Time", 110)  | Out-Null
    $script:histListView.Columns.Add("By", 100)          | Out-Null
    $script:histListView.Columns.Add("Summary", 480)     | Out-Null
    Set-ListViewStyle -ListView $script:histListView
    $root.Controls.Add($script:histListView)
    $script:histListView.BringToFront()

    $script:histListView.Add_DoubleClick({
        param($sender, $e)
        $sel = $sender.SelectedItems
        if ($sel.Count -eq 0) { return }
        Show-HistorianEventDetail -Event $sel[0].Tag
    })

    Add-PmListViewContextMenu -ListView $script:histListView -Items @(
        @{ Text = 'View Event Details'; Script = {
            param($Lv)
            if ($Lv.SelectedItems.Count -gt 0) { Show-HistorianEventDetail -Event $Lv.SelectedItems[0].Tag }
        } },
        @{ Text = 'Open Related Figure(s)…'; Script = {
            param($Lv)
            if ($Lv.SelectedItems.Count -eq 0) { return }
            try {
                $ctx = @(Resolve-PmHistorianContext -Event $Lv.SelectedItems[0].Tag)
                if ($ctx.Count -eq 0) {
                    [System.Windows.Forms.MessageBox]::Show("No parts-book references found in this event.", "Historian", "OK", "Information")
                    return
                }
                $labels = @($ctx | Sort-Object Book, Figure, No | ForEach-Object {
                    "$($_.Book) — $($_.Figure) (NO. $($_.No), loc $($_.Location), qty $($_.Qty))"
                })
                if ($labels.Count -eq 1) {
                    Open-PmBookFigure -BookName $ctx[0].Book -FigureRef $ctx[0].Figure -No $ctx[0].No | Out-Null
                } else {
                    $pick = Show-PmFigurePicker -Title 'Open Related Figure' -Figures $labels
                    if ($pick) {
                        $idx = [array]::IndexOf($labels, "$(@($pick)[0])")
                        if ($idx -ge 0) {
                            Open-PmBookFigure -BookName $ctx[$idx].Book -FigureRef $ctx[$idx].Figure -No $ctx[$idx].No | Out-Null
                        }
                    }
                }
            } catch {
                Write-Log "Historian figure link failed: $($_.Exception.Message)"
            }
        } },
        @{ Text = '-' },
        @{ Text = 'Copy Summary';  Column = 5; Copy = $true },
        @{ Text = 'Copy Machine';  Column = 2; Copy = $true },
        @{ Text = 'Copy Captured'; Column = 0; Copy = $true }
    )

    # Initial load
    Refresh-HistorianMachineFilter
    Refresh-HistorianList

    Write-Log "Historian sub-tab setup completed."
}

function New-JobObject {
    param([string]$Kind)
    return [PSCustomObject]@{
        id              = [guid]::NewGuid().ToString()
        kind            = $Kind
        machineId       = ''
        startTime       = ''
        endTime         = ''
        hoursOverride   = $null
        description     = ''
        workOrderNo     = ''
        parts           = @()
        createdAt       = (Get-Date).ToString("o")
        sentToHistorian = $false
        sentAt          = $null
        timerState              = 'idle'
        timerStartedAt          = $null
        timerPausedAt           = $null
        timerPausedTotalSeconds = 0
        timerEndedAt            = $null
        timerComputedHours      = $null
    }
}

function Test-JobFields {
    # Returns a string[] of validation errors (empty array = valid).
    param($Job)

    $errs = @()
    if ($null -eq $Job) { return @('No job to validate.') }

    $m = Format-MachineId "$($Job.machineId)"
    if ($null -eq $m) { $errs += 'Machine ID must look like "DBCS 49".' }

    # A running or paused timer legitimately has no end time yet.
    $timerActive = (Get-JobTimerState -Job $Job) -in @('running','paused')

    if ([string]::IsNullOrWhiteSpace($Job.startTime)) { $errs += 'Start time is required.' }
    if (-not $timerActive -and [string]::IsNullOrWhiteSpace($Job.endTime)) {
        $errs += 'End time is required.'
    }

    $h = Get-JobHours $Job
    if ($null -ne $h -and $h -le 0) { $errs += 'End time must be after start time.' }

    $needsDetail = ($null -ne $h -and $h -gt 0.5) -or (@($Job.parts).Count -gt 0)
    if ($needsDetail) {
        if ([string]::IsNullOrWhiteSpace($Job.description)) { $errs += 'Description required (>30 min or parts used).' }
        if ([string]::IsNullOrWhiteSpace($Job.workOrderNo)) { $errs += 'Work order # required (>30 min or parts used).' }
    }

    return ,$errs
}

function Show-JobEditor {
    # Returns:
    #   $null                              - cancelled
    #   [PSCustomObject]@{Action='save';   Job=$job} - save this job
    #   [PSCustomObject]@{Action='delete'; Job=$job} - delete this job
    param(
        [PSCustomObject]$Job,
        [string]$Kind
    )

    if ($null -eq $Job) { $Job = New-JobObject -Kind $Kind }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = if ($Job.kind -eq 'workorder') { 'Work Order' } else { 'Reactive Call' }
    $form.Size = New-Object System.Drawing.Size(720, 620)
    $form.MinimumSize = New-Object System.Drawing.Size(720, 620)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # ---------- bottom button bar ----------
    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $btnBar.BackColor = [System.Drawing.Color]::Transparent
    $btnBar.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 12)
    $form.Controls.Add($btnBar)

    $deleteBtn = New-Object System.Windows.Forms.Button
    $deleteBtn.Text = "Delete"
    $deleteBtn.Location = New-Object System.Drawing.Point(12, 10)
    $deleteBtn.Size = New-Object System.Drawing.Size(90, 32)
    $deleteBtn.BackColor = [System.Drawing.Color]::FromArgb(231,76,60)
    $deleteBtn.ForeColor = [System.Drawing.Color]::White
    $deleteBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $deleteBtn.FlatAppearance.BorderSize = 0
    $deleteBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $deleteBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    if (-not [string]::IsNullOrWhiteSpace($Job.id) -and (Get-Jobs | Where-Object { $_.id -eq $Job.id })) {
        $btnBar.Controls.Add($deleteBtn)
    }

    $startTimerBtn = New-Object System.Windows.Forms.Button
    $startTimerBtn.Text = "Start Timer"
    $startTimerBtn.Location = New-Object System.Drawing.Point(110, 10)
    $startTimerBtn.Size = New-Object System.Drawing.Size(110, 32)
    $startTimerBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $startTimerBtn.ForeColor = [System.Drawing.Color]::White
    $startTimerBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $startTimerBtn.FlatAppearance.BorderSize = 0
    $startTimerBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $startTimerBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnBar.Controls.Add($startTimerBtn)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(480, 10)
    $cancelBtn.Size = New-Object System.Drawing.Size(100, 32)
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cancelBtn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnBar.Controls.Add($cancelBtn)

    $saveBtn = New-Object System.Windows.Forms.Button
    $saveBtn.Text = "Save"
    $saveBtn.Location = New-Object System.Drawing.Point(590, 10)
    $saveBtn.Size = New-Object System.Drawing.Size(110, 32)
    $saveBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $saveBtn.ForeColor = [System.Drawing.Color]::White
    $saveBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $saveBtn.FlatAppearance.BorderSize = 0
    $saveBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $saveBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $saveBtn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnBar.Controls.Add($saveBtn)

    # ---------- top fields panel ----------
    $top = New-Object System.Windows.Forms.Panel
    $top.Dock = 'Top'
    $top.Height = 340
    $top.BackColor = [System.Drawing.Color]::White
    $top.Padding = New-Object System.Windows.Forms.Padding(16)
    $form.Controls.Add($top)
    $top.BringToFront()

    $mklabel = {
        param($text, $y)
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $text
        $l.Location = New-Object System.Drawing.Point(16, ($y + 4))
        $l.Size = New-Object System.Drawing.Size(120, 22)
        $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
        $l.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
        $l.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
        return $l
    }

    # Machine ID
    $top.Controls.Add((& $mklabel "Machine ID:" 20))
    $txtMachine = New-Object System.Windows.Forms.TextBox
    $txtMachine.Location = New-Object System.Drawing.Point(144, 20)
    $txtMachine.Size = New-Object System.Drawing.Size(180, 24)
    $txtMachine.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtMachine.Text = "$($Job.machineId)"
    $top.Controls.Add($txtMachine)

    $lblParsed = New-Object System.Windows.Forms.Label
    $lblParsed.Location = New-Object System.Drawing.Point(334, 24)
    $lblParsed.Size = New-Object System.Drawing.Size(320, 22)
    $lblParsed.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $lblParsed.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    $top.Controls.Add($lblParsed)

    # Start / End
    $top.Controls.Add((& $mklabel "Start:" 60))
    $dtpStart = New-Object System.Windows.Forms.DateTimePicker
    $dtpStart.Format = [System.Windows.Forms.DateTimePickerFormat]::Custom
    $dtpStart.CustomFormat = "HH:mm"
    $dtpStart.ShowUpDown = $true
    $dtpStart.Location = New-Object System.Drawing.Point(144, 60)
    $dtpStart.Size = New-Object System.Drawing.Size(90, 24)
    $top.Controls.Add($dtpStart)

    $btnStartNow = New-Object System.Windows.Forms.Button
    $btnStartNow.Text = "Now"
    $btnStartNow.Location = New-Object System.Drawing.Point(240, 60)
    $btnStartNow.Size = New-Object System.Drawing.Size(50, 24)
    $btnStartNow.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnStartNow.FlatAppearance.BorderSize = 0
    $btnStartNow.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $btnStartNow.ForeColor = [System.Drawing.Color]::White
    $btnStartNow.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
    $btnStartNow.Cursor = [System.Windows.Forms.Cursors]::Hand
    $top.Controls.Add($btnStartNow)

    $top.Controls.Add((& $mklabel "End:" 100))
    $dtpEnd = New-Object System.Windows.Forms.DateTimePicker
    $dtpEnd.Format = [System.Windows.Forms.DateTimePickerFormat]::Custom
    $dtpEnd.CustomFormat = "HH:mm"
    $dtpEnd.ShowUpDown = $true
    $dtpEnd.Location = New-Object System.Drawing.Point(144, 100)
    $dtpEnd.Size = New-Object System.Drawing.Size(90, 24)
    $top.Controls.Add($dtpEnd)

    $btnEndNow = New-Object System.Windows.Forms.Button
    $btnEndNow.Text = "Now"
    $btnEndNow.Location = New-Object System.Drawing.Point(240, 100)
    $btnEndNow.Size = New-Object System.Drawing.Size(50, 24)
    $btnEndNow.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnEndNow.FlatAppearance.BorderSize = 0
    $btnEndNow.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $btnEndNow.ForeColor = [System.Drawing.Color]::White
    $btnEndNow.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
    $btnEndNow.Cursor = [System.Windows.Forms.Cursors]::Hand
    $top.Controls.Add($btnEndNow)

    # Hours (calculated, read-only)
    $top.Controls.Add((& $mklabel "Hours:" 140))
    $lblHours = New-Object System.Windows.Forms.Label
    $lblHours.Location = New-Object System.Drawing.Point(144, 144)
    $lblHours.Size = New-Object System.Drawing.Size(180, 22)
    $lblHours.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $lblHours.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $lblHours.Text = "--"
    $top.Controls.Add($lblHours)

    # Work Order #
    $top.Controls.Add((& $mklabel "Work Order #:" 180))
    $txtWo = New-Object System.Windows.Forms.TextBox
    $txtWo.Location = New-Object System.Drawing.Point(144, 180)
    $txtWo.Size = New-Object System.Drawing.Size(180, 24)
    $txtWo.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtWo.Text = "$($Job.workOrderNo)"
    $top.Controls.Add($txtWo)

    $lblWoHint = New-Object System.Windows.Forms.Label
    $lblWoHint.Text = "required if >30 min or parts used"
    $lblWoHint.Location = New-Object System.Drawing.Point(334, 184)
    $lblWoHint.Size = New-Object System.Drawing.Size(340, 22)
    $lblWoHint.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
    $lblWoHint.ForeColor = [System.Drawing.Color]::FromArgb(160,170,185)
    $top.Controls.Add($lblWoHint)

    # Description
    $top.Controls.Add((& $mklabel "Description:" 220))
    $txtDesc = New-Object System.Windows.Forms.TextBox
    $txtDesc.Location = New-Object System.Drawing.Point(144, 220)
    $txtDesc.Size = New-Object System.Drawing.Size(530, 88)
    $txtDesc.Multiline = $true
    $txtDesc.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $txtDesc.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtDesc.Text = "$($Job.description)"
    $top.Controls.Add($txtDesc)

    # ---------- parts panel ----------
    $mid = New-Object System.Windows.Forms.Panel
    $mid.Dock = 'Fill'
    $mid.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $mid.Padding = New-Object System.Windows.Forms.Padding(16, 8, 16, 8)
    $form.Controls.Add($mid)
    $mid.BringToFront()

    $lblPartsHead = New-Object System.Windows.Forms.Label
    $lblPartsHead.Text = "Parts Used"
    $lblPartsHead.Dock = 'Top'
    $lblPartsHead.Height = 22
    $lblPartsHead.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblPartsHead.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $mid.Controls.Add($lblPartsHead)

    $partsToolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $partsToolbar.Dock = 'Bottom'
    $partsToolbar.Height = 34
    $partsToolbar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $partsToolbar.Padding = New-Object System.Windows.Forms.Padding(0, 4, 0, 0)
    $mid.Controls.Add($partsToolbar)

    $addPartBtn = New-Object System.Windows.Forms.Button
    $addPartBtn.Text = "+ Add Part"
    $addPartBtn.Size = New-Object System.Drawing.Size(110, 26)
    $addPartBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $addPartBtn.FlatAppearance.BorderSize = 0
    $addPartBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $addPartBtn.ForeColor = [System.Drawing.Color]::White
    $addPartBtn.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
    $addPartBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $addPartBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,6,0)
    $partsToolbar.Controls.Add($addPartBtn)

    $rmPartBtn = New-Object System.Windows.Forms.Button
    $rmPartBtn.Text = "Remove"
    $rmPartBtn.Size = New-Object System.Drawing.Size(90, 26)
    $rmPartBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $rmPartBtn.FlatAppearance.BorderSize = 0
    $rmPartBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $rmPartBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $rmPartBtn.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
    $rmPartBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $partsToolbar.Controls.Add($rmPartBtn)

    $lvParts = New-Object System.Windows.Forms.ListView
    $lvParts.Dock = 'Fill'
    $lvParts.Columns.Add("Part Number", 140) | Out-Null
    $lvParts.Columns.Add("Description", 260) | Out-Null
    $lvParts.Columns.Add("Qty", 50)          | Out-Null
    $lvParts.Columns.Add("OEM", 120)         | Out-Null
    $lvParts.Columns.Add("Source", 140)      | Out-Null
    Set-ListViewStyle -ListView $lvParts
    $mid.Controls.Add($lvParts)
    $lvParts.BringToFront()

    # ---------- validation label ----------
    $lblVal = New-Object System.Windows.Forms.Label
    $lblVal.Location = New-Object System.Drawing.Point(120, 16)
    $lblVal.Size = New-Object System.Drawing.Size(340, 24)
    $lblVal.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblVal.ForeColor = [System.Drawing.Color]::FromArgb(179,38,30)
    $btnBar.Controls.Add($lblVal)

    # ---------- internal state ----------
    # ---------- internal state ----------
    $script:__je_parts = @()
    foreach ($p in @($Job.parts)) { $script:__je_parts += $p }

    $renderParts = {
        $lvParts.Items.Clear()
        foreach ($p in $script:__je_parts) {
            $it = New-Object System.Windows.Forms.ListViewItem("$($p.PartNumber)")
            $it.SubItems.Add("$($p.Description)") | Out-Null
            $it.SubItems.Add("$($p.Quantity)")    | Out-Null
            $it.SubItems.Add("$($p.OEMNumber)")   | Out-Null
            $it.SubItems.Add("$($p.Source)")      | Out-Null
            $lvParts.Items.Add($it) | Out-Null
        }
    }

    $recalcHours = {
        $tmp = [PSCustomObject]@{
            startTime = $dtpStart.Value.ToString('HH:mm')
            endTime   = $dtpEnd.Value.ToString('HH:mm')
            hoursOverride = $null
        }
        $h = Get-JobHours $tmp
        if ($null -ne $h) { $lblHours.Text = "$($h.ToString('F2')) hrs" } else { $lblHours.Text = "--" }
    }

    $updateParsed = {
        $m = Format-MachineId $txtMachine.Text
        if ($null -eq $m) {
            $lblParsed.Text = ''
            $lblParsed.ForeColor = [System.Drawing.Color]::FromArgb(160,170,185)
        } elseif ($m.IsNamed) {
            $lblParsed.Text = "-> $($m.Canonical)"
            $lblParsed.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
        } else {
            $lblParsed.Text = "-> $($m.Canonical)  (unnamed MNO)"
            $lblParsed.ForeColor = [System.Drawing.Color]::FromArgb(230,126,34)
        }
    }

    # prime datetime pickers from the job (fall back to "now")
    $nowHHmm = Get-Date -Format 'HH:mm'
    $startStr = if (-not [string]::IsNullOrWhiteSpace($Job.startTime)) { $Job.startTime } else { $nowHHmm }
    $endStr   = if (-not [string]::IsNullOrWhiteSpace($Job.endTime))   { $Job.endTime }   else { $nowHHmm }
    try {
        $dtpStart.Value = [DateTime]::ParseExact($startStr, 'HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
    } catch {}
    $__timerStateForEditor = Get-JobTimerState -Job $Job
    if ($__timerStateForEditor -in @('running','paused','finished')) {
        $dtpStart.Enabled = $false; $dtpEnd.Enabled = $false
        $btnStartNow.Enabled = $false; $btnEndNow.Enabled = $false
        $lblHours.ForeColor = [System.Drawing.Color]::FromArgb(52,152,219)
    }
    # When the timer is active, the Start Timer button becomes Stop Timer so the
    # timer can always be stopped right here in the editor.
    if ($__timerStateForEditor -in @('running','paused')) {
        $startTimerBtn.Text = "Stop Timer"
        $startTimerBtn.BackColor = [System.Drawing.Color]::FromArgb(231,76,60)
    }
    try {
        $dtpEnd.Value = [DateTime]::ParseExact($endStr, 'HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
    } catch {}

    & $renderParts
    & $recalcHours
    & $updateParsed

    # ---------- events ----------
    $btnStartNow.Add_Click({ $dtpStart.Value = Get-Date }.GetNewClosure())
    $btnEndNow.Add_Click({ $dtpEnd.Value = Get-Date }.GetNewClosure())
    $dtpStart.Add_ValueChanged({ & $recalcHours })
    $dtpEnd.Add_ValueChanged({ & $recalcHours })
    $txtMachine.Add_TextChanged({ & $updateParsed })

    $addPartBtn.Add_Click({
        $picked = Show-PartPicker -InitialParts @()
        if ($null -eq $picked) { return }
        foreach ($p in @($picked)) { $script:__je_parts += $p }
        & $renderParts
    })

    $rmPartBtn.Add_Click({
        if ($lvParts.SelectedIndices.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("Select a part to remove.", "Job Editor", "OK", "Information")
            return
        }
        $idx = $lvParts.SelectedIndices[0]
        $newList = @()
        for ($i = 0; $i -lt $script:__je_parts.Count; $i++) {
            if ($i -ne $idx) { $newList += $script:__je_parts[$i] }
        }
        $script:__je_parts = $newList
        & $renderParts
    })

    $cancelBtn.Add_Click({
        $form.Tag = $null
        $form.Close()
    })

	$startTimerBtn.Add_Click({
		# ---- Stop branch: reset ONLY the timer, keep the user's other edits ----
		if ((Get-JobTimerState -Job $Job) -in @('running','paused')) {
			$answer = [System.Windows.Forms.MessageBox]::Show(
				"Stop this timer?`r`n`r`nThe elapsed time will NOT be recorded.`r`nYour other edits (description, WO#, parts) will be saved.",
				"Stop Timer",
				[System.Windows.Forms.MessageBoxButtons]::YesNo,
				[System.Windows.Forms.MessageBoxIcon]::Warning)
			if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }

			$reset = [PSCustomObject]@{
				id              = $Job.id
				kind            = $Job.kind
				machineId       = $txtMachine.Text.Trim()
				startTime       = ''
				endTime         = ''
				hoursOverride   = $Job.hoursOverride
				description     = $txtDesc.Text.Trim()
				workOrderNo     = $txtWo.Text.Trim()
				parts           = $script:__je_parts
				createdAt       = $Job.createdAt
				sentToHistorian = $Job.sentToHistorian
				sentAt          = $Job.sentAt
				timerState              = 'idle'
				timerStartedAt          = $null
				timerPausedAt           = $null
				timerPausedTotalSeconds = 0
				timerEndedAt            = $null
				timerComputedHours      = $null
			}

			$m = Format-MachineId $reset.machineId
			if ($m) {
				$reset.machineId = $m.Canonical
				if ($m.IsNamed) { Register-MachineIfNew -Acronym $m.Acronym -Mno $m.Mno }
			}

			$form.Tag = [PSCustomObject]@{ Action = 'save'; Job = $reset }
			$form.Close()
			return
		}

		# ---- Start branch: enter running state FIRST, then validate ----
		$candidate = [PSCustomObject]@{
			id              = $Job.id
			kind            = $Job.kind
			machineId       = $txtMachine.Text.Trim()
			startTime       = $dtpStart.Value.ToString('HH:mm')
			endTime         = $dtpEnd.Value.ToString('HH:mm')
			hoursOverride   = $Job.hoursOverride
			description     = $txtDesc.Text.Trim()
			workOrderNo     = $txtWo.Text.Trim()
			parts           = $script:__je_parts
			createdAt       = $Job.createdAt
			sentToHistorian = $Job.sentToHistorian
			sentAt          = $Job.sentAt
			timerState              = if ($Job.PSObject.Properties['timerState'])              { $Job.timerState }              else { 'idle' }
			timerStartedAt          = if ($Job.PSObject.Properties['timerStartedAt'])          { $Job.timerStartedAt }          else { $null }
			timerPausedAt           = if ($Job.PSObject.Properties['timerPausedAt'])           { $Job.timerPausedAt }           else { $null }
			timerPausedTotalSeconds = if ($Job.PSObject.Properties['timerPausedTotalSeconds']) { $Job.timerPausedTotalSeconds } else { 0 }
			timerEndedAt            = if ($Job.PSObject.Properties['timerEndedAt'])            { $Job.timerEndedAt }            else { $null }
			timerComputedHours      = if ($Job.PSObject.Properties['timerComputedHours'])      { $Job.timerComputedHours }      else { $null }
		}

		if ((Get-JobTimerState -Job $Job) -notin @('running','paused','finished')) {
			$now = Get-Date
			$candidate.startTime               = $now.ToString('HH:mm')
			$candidate.endTime                 = $null
			$candidate.timerState              = 'running'
			$candidate.timerStartedAt          = $now.ToString("o")
			$candidate.timerPausedAt           = $null
			$candidate.timerPausedTotalSeconds = 0
			$candidate.timerEndedAt            = $null
			$candidate.timerComputedHours      = $null
		}

		$errs = Test-JobFields -Job $candidate
		if ($errs.Count -gt 0) { $lblVal.Text = "! " + $errs[0]; return }
		$lblVal.Text = ''

		$m = Format-MachineId $candidate.machineId
		if ($null -eq $m) {
			$lblVal.Text = "! Machine ID must look like 'DBCS 49'."
			return
		}
		$candidate.machineId = $m.Canonical
		if ($m.IsNamed) { Register-MachineIfNew -Acronym $m.Acronym -Mno $m.Mno }

		$form.Tag = [PSCustomObject]@{ Action = 'save'; Job = $candidate; StartTimer = $true }
		$form.Close()
	})

    $deleteBtn.Add_Click({
        $answer = [System.Windows.Forms.MessageBox]::Show(
            "Delete this job? This cannot be undone.",
            "Confirm Delete",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        $form.Tag = [PSCustomObject]@{ Action = 'delete'; Job = $Job }
        $form.Close()
    })

    $saveBtn.Add_Click({
        $candidate = [PSCustomObject]@{
            id              = $Job.id
            kind            = $Job.kind
            machineId       = $txtMachine.Text.Trim()
            startTime       = $dtpStart.Value.ToString('HH:mm')
            endTime         = $dtpEnd.Value.ToString('HH:mm')
            hoursOverride   = $Job.hoursOverride
            description     = $txtDesc.Text.Trim()
            workOrderNo     = $txtWo.Text.Trim()
            parts           = $script:__je_parts
            createdAt       = $Job.createdAt
            sentToHistorian = $Job.sentToHistorian
            sentAt          = $Job.sentAt
            timerState              = if ($Job.PSObject.Properties['timerState'])              { $Job.timerState }              else { 'idle' }
            timerStartedAt          = if ($Job.PSObject.Properties['timerStartedAt'])          { $Job.timerStartedAt }          else { $null }
            timerPausedAt           = if ($Job.PSObject.Properties['timerPausedAt'])           { $Job.timerPausedAt }           else { $null }
            timerPausedTotalSeconds = if ($Job.PSObject.Properties['timerPausedTotalSeconds']) { $Job.timerPausedTotalSeconds } else { 0 }
            timerEndedAt            = if ($Job.PSObject.Properties['timerEndedAt'])            { $Job.timerEndedAt }            else { $null }
            timerComputedHours      = if ($Job.PSObject.Properties['timerComputedHours'])      { $Job.timerComputedHours }      else { $null }
        }

        $errs = Test-JobFields -Job $candidate
        if ($errs.Count -gt 0) {
            $lblVal.Text = "! " + $errs[0]
            return
        }
        $lblVal.Text = ''

        $m = Format-MachineId $candidate.machineId
        $candidate.machineId = $m.Canonical
        if ($m.IsNamed) { Register-MachineIfNew -Acronym $m.Acronym -Mno $m.Mno }

        $form.Tag = [PSCustomObject]@{ Action = 'save'; Job = $candidate }
        $form.Close()
    })

    $form.AcceptButton = $saveBtn
    $form.CancelButton = $cancelBtn

    Apply-UiTheme -Root $form
    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function Show-PartPicker {
    # Modal dialog. Search parts, pick rows, enter quantities, return an
    # array of part objects.  Returns $null on cancel, empty array on OK
    # with nothing chosen.
    param(
        [array]$InitialParts = @()
    )

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Add Parts"
	$form.Size = New-Object System.Drawing.Size(880, 760)
	$form.MinimumSize = New-Object System.Drawing.Size(880, 760)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # ---------- bottom bar ----------
    $btnBar = New-Object System.Windows.Forms.Panel
    $btnBar.Dock = 'Bottom'
    $btnBar.Height = 52
    $btnBar.BackColor = [System.Drawing.Color]::Transparent
    $form.Controls.Add($btnBar)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(650, 10)
    $cancelBtn.Size = New-Object System.Drawing.Size(100, 32)
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnBar.Controls.Add($cancelBtn)

    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = "OK"
    $okBtn.Location = New-Object System.Drawing.Point(760, 10)
    $okBtn.Size = New-Object System.Drawing.Size(100, 32)
    $okBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $okBtn.ForeColor = [System.Drawing.Color]::White
    $okBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $okBtn.FlatAppearance.BorderSize = 0
    $okBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $okBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnBar.Controls.Add($okBtn)

    # ---------- search panel ----------
	$searchPanel = New-Object System.Windows.Forms.Panel
	$searchPanel.Location = New-Object System.Drawing.Point(10, 10)
	$searchPanel.Size = New-Object System.Drawing.Size(850, 130)
	$searchPanel.BackColor = [System.Drawing.Color]::White
	$form.Controls.Add($searchPanel)

    $lblNSN = New-Object System.Windows.Forms.Label
    $lblNSN.Text = "Part/NSN:"
    $lblNSN.Location = New-Object System.Drawing.Point(14, 14)
    $lblNSN.Size = New-Object System.Drawing.Size(80, 22)
    $lblNSN.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $searchPanel.Controls.Add($lblNSN)

    $txtNSN = New-Object System.Windows.Forms.TextBox
    $txtNSN.Location = New-Object System.Drawing.Point(96, 12)
    $txtNSN.Size = New-Object System.Drawing.Size(180, 24)
    $searchPanel.Controls.Add($txtNSN)

    $lblDesc = New-Object System.Windows.Forms.Label
    $lblDesc.Text = "Description:"
    $lblDesc.Location = New-Object System.Drawing.Point(290, 14)
    $lblDesc.Size = New-Object System.Drawing.Size(84, 22)
    $lblDesc.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $searchPanel.Controls.Add($lblDesc)

    $txtDesc = New-Object System.Windows.Forms.TextBox
    $txtDesc.Location = New-Object System.Drawing.Point(376, 12)
    $txtDesc.Size = New-Object System.Drawing.Size(260, 24)
    $searchPanel.Controls.Add($txtDesc)

    $searchBtn = New-Object System.Windows.Forms.Button
    $searchBtn.Text = "Search"
    $searchBtn.Location = New-Object System.Drawing.Point(650, 10)
    $searchBtn.Size = New-Object System.Drawing.Size(110, 28)
    $searchBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $searchBtn.ForeColor = [System.Drawing.Color]::White
    $searchBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $searchBtn.FlatAppearance.BorderSize = 0
    $searchBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $searchBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $searchPanel.Controls.Add($searchBtn)
	
	# --- Book dropdown ---
	$lblBook = New-Object System.Windows.Forms.Label
	$lblBook.Text = "Book:"
	$lblBook.Location = New-Object System.Drawing.Point(14, 46)
	$lblBook.Size = New-Object System.Drawing.Size(80, 22)
	$lblBook.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
	$searchPanel.Controls.Add($lblBook)

	$cmbBook = New-Object System.Windows.Forms.ComboBox
	$cmbBook.Location = New-Object System.Drawing.Point(96, 44)
	$cmbBook.Size = New-Object System.Drawing.Size(180, 24)
	$cmbBook.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
	$searchPanel.Controls.Add($cmbBook)
	foreach ($b in (Get-SearchableBooks)) { [void]$cmbBook.Items.Add($b) }

	# --- Section dropdown ---
	$lblSection = New-Object System.Windows.Forms.Label
	$lblSection.Text = "Section:"
	$lblSection.Location = New-Object System.Drawing.Point(290, 46)
	$lblSection.Size = New-Object System.Drawing.Size(84, 22)
	$lblSection.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
	$searchPanel.Controls.Add($lblSection)

	$cmbSection = New-Object System.Windows.Forms.ComboBox
	$cmbSection.Location = New-Object System.Drawing.Point(376, 44)
	$cmbSection.Size = New-Object System.Drawing.Size(260, 24)
	$cmbSection.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
	$searchPanel.Controls.Add($cmbSection)

	# Search button moves down to the second row
	$searchBtn.Location = New-Object System.Drawing.Point(650, 44)

	$script:ppSectionKeyMap = @{}
	$cmbBook.Add_SelectedIndexChanged({
		$cmbSection.Items.Clear()
		$cmbSection.SelectedIndex = -1
		$script:ppSectionKeyMap = @{}
		$b = "$($cmbBook.SelectedItem)"
		if ([string]::IsNullOrWhiteSpace($b)) { return }
		foreach ($sec in (Get-SectionsForBook -BookName $b)) {
			[void]$cmbSection.Items.Add($sec.Display)
			$script:ppSectionKeyMap[$sec.Display] = $sec.Key
		}
		if ($cmbSection.Items.Count -gt 0) { $cmbSection.SelectedIndex = 0 }
		$searchBtn.Enabled = ($cmbBook.SelectedIndex -ge 0 -and $cmbSection.SelectedIndex -ge 0)
	}.GetNewClosure())

	$cmbSection.Add_SelectedIndexChanged({
		$searchBtn.Enabled = ($cmbBook.SelectedIndex -ge 0 -and $cmbSection.SelectedIndex -ge 0)
	}.GetNewClosure())

    # ---------- results ----------
    $lblResults = New-Object System.Windows.Forms.Label
    $lblResults.Text = "Search Results"
    $lblResults.Location = New-Object System.Drawing.Point(14, 88)
    $lblResults.Size = New-Object System.Drawing.Size(200, 20)
    $lblResults.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblResults.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblResults)

    $lvResults = New-Object System.Windows.Forms.ListView
    $lvResults.Location = New-Object System.Drawing.Point(14, 110)
    $lvResults.Size = New-Object System.Drawing.Size(846, 220)
    $lvResults.CheckBoxes = $true
    $lvResults.Columns.Add("Part Number", 130) | Out-Null
    $lvResults.Columns.Add("Description", 260) | Out-Null
    $lvResults.Columns.Add("Qty", 55)          | Out-Null
    $lvResults.Columns.Add("Location", 110)    | Out-Null
    $lvResults.Columns.Add("OEM", 120)         | Out-Null
    $lvResults.Columns.Add("Source", 150)      | Out-Null
    Set-ListViewStyle -ListView $lvResults
    $form.Controls.Add($lvResults)

    # ---------- move buttons ----------
    $addSelBtn = New-Object System.Windows.Forms.Button
    $addSelBtn.Text = "Add Selected  v"
    $addSelBtn.Location = New-Object System.Drawing.Point(14, 338)
    $addSelBtn.Size = New-Object System.Drawing.Size(150, 30)
    $addSelBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $addSelBtn.ForeColor = [System.Drawing.Color]::White
    $addSelBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $addSelBtn.FlatAppearance.BorderSize = 0
    $addSelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $addSelBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $form.Controls.Add($addSelBtn)

    # ---------- chosen list ----------
    $lblChosen = New-Object System.Windows.Forms.Label
    $lblChosen.Text = "Selected Parts"
    $lblChosen.Location = New-Object System.Drawing.Point(14, 378)
    $lblChosen.Size = New-Object System.Drawing.Size(200, 20)
    $lblChosen.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblChosen.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $form.Controls.Add($lblChosen)

    $lvChosen = New-Object System.Windows.Forms.ListView
    $lvChosen.Location = New-Object System.Drawing.Point(14, 400)
    $lvChosen.Size = New-Object System.Drawing.Size(846, 200)
    $lvChosen.Columns.Add("Part Number", 130) | Out-Null
    $lvChosen.Columns.Add("Description", 260) | Out-Null
    $lvChosen.Columns.Add("Qty", 55)          | Out-Null
    $lvChosen.Columns.Add("Location", 110)    | Out-Null
    $lvChosen.Columns.Add("OEM", 120)         | Out-Null
    $lvChosen.Columns.Add("Source", 150)      | Out-Null
    Set-ListViewStyle -ListView $lvChosen
    $form.Controls.Add($lvChosen)

    $rmChosenBtn = New-Object System.Windows.Forms.Button
    $rmChosenBtn.Text = "Remove"
    $rmChosenBtn.Location = New-Object System.Drawing.Point(170, 338)
    $rmChosenBtn.Size = New-Object System.Drawing.Size(100, 30)
    $rmChosenBtn.BackColor = [System.Drawing.Color]::FromArgb(231,76,60)
    $rmChosenBtn.ForeColor = [System.Drawing.Color]::White
    $rmChosenBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $rmChosenBtn.FlatAppearance.BorderSize = 0
    $rmChosenBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $rmChosenBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $form.Controls.Add($rmChosenBtn)

    # ---------- state ----------
    $script:__pp_chosen = @()
    foreach ($p in @($InitialParts)) { $script:__pp_chosen += $p }

    $renderChosen = {
        $lvChosen.Items.Clear()
        foreach ($p in $script:__pp_chosen) {
            $it = New-Object System.Windows.Forms.ListViewItem("$($p.PartNumber)")
            $it.SubItems.Add("$($p.Description)") | Out-Null
            $it.SubItems.Add("$($p.Quantity)")    | Out-Null
            $it.SubItems.Add("$($p.Location)")    | Out-Null
            $it.SubItems.Add("$($p.OEMNumber)")   | Out-Null
            $it.SubItems.Add("$($p.Source)")      | Out-Null
            $lvChosen.Items.Add($it) | Out-Null
        }
    }

    & $renderChosen

    # ---------- events ----------
	$searchBtn.Add_Click({
		$bookName       = "$($cmbBook.SelectedItem)".Trim()
		$sectionDisplay = "$($cmbSection.SelectedItem)".Trim()
		$sectionKey     = $script:ppSectionKeyMap[$sectionDisplay]

		if ([string]::IsNullOrWhiteSpace($bookName) -or [string]::IsNullOrWhiteSpace($sectionKey)) {
			[System.Windows.Forms.MessageBox]::Show(
				"Select a Parts Book and a Section first.",
				"Add Parts", "OK", "Information")
			return
		}

		$lvResults.Items.Clear()
		$nsn = $txtNSN.Text.Trim()
		$dsc = $txtDesc.Text.Trim()
		try {
			$found = Search-Parts -NSN $nsn -Description $dsc -BookFilter $bookName -SectionFilter $sectionKey
		} catch {
			[System.Windows.Forms.MessageBox]::Show("Search failed: $($_.Exception.Message)", "Error", "OK", "Error")
			return
		}
		foreach ($part in @($found)) {
			$it = New-Object System.Windows.Forms.ListViewItem("$($part.PartNumber)")
			$it.SubItems.Add("$($part.Description)") | Out-Null
			$it.SubItems.Add("$($part.Quantity)")    | Out-Null
			$it.SubItems.Add("$($part.Location)")    | Out-Null
			$it.SubItems.Add("$($part.OEMNumber)")   | Out-Null
			$it.SubItems.Add("$($part.Source)")      | Out-Null
			$it.Tag = $part
			$lvResults.Items.Add($it) | Out-Null
		}
	}.GetNewClosure())

    $addSelBtn.Add_Click({
        foreach ($it in $lvResults.CheckedItems) {
            $p = $it.Tag
            if ($null -eq $p) { continue }
            $qty = Get-PartQuantity -PartNumber $p.PartNumber -MaxQty ([int]$p.Quantity)
            if ($qty -le 0) { continue }

            $chosenPart = [PSCustomObject]@{
                PartNumber = $p.PartNumber
                Description = $p.Description
                Quantity   = $qty
                OEMNumber  = $p.OEMNumber
                Source     = $p.Source
                Location   = $p.Location
            }
            $script:__pp_chosen += $chosenPart
        }
        & $renderChosen
    })

    $rmChosenBtn.Add_Click({
        if ($lvChosen.SelectedIndices.Count -eq 0) { return }
        $idx = $lvChosen.SelectedIndices[0]
        $newList = @()
        for ($i = 0; $i -lt $script:__pp_chosen.Count; $i++) {
            if ($i -ne $idx) { $newList += $script:__pp_chosen[$i] }
        }
        $script:__pp_chosen = $newList
        & $renderChosen
    })

    $cancelBtn.Add_Click({
        $form.Tag = $null
        $form.Close()
    })

    $okBtn.Add_Click({
        $form.Tag = $script:__pp_chosen
        $form.Close()
    })

    $form.AcceptButton = $okBtn
    $form.CancelButton = $cancelBtn

    Apply-UiTheme -Root $form
    $form.ShowDialog() | Out-Null
    return $form.Tag
}

# ============================================================
# Work Tracking mega-tab
# ============================================================

function New-SubTab {
    param(
        [string]$Title,
        [string]$PlaceholderText = "Coming soon."
    )
    $tab = New-Object System.Windows.Forms.TabPage
    $tab.Text = $Title
    $tab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $tab.Padding = New-Object System.Windows.Forms.Padding(12)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $PlaceholderText
    $lbl.Dock = 'Fill'
    $lbl.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lbl.Font = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Italic)
    $lbl.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    $tab.Controls.Add($lbl)

    return $tab
}

# ============================================================
# Work Tracking — Weekly Worksheet (eDAC)
# ============================================================

function Format-eDacDate {
    param([DateTime]$Date)
    $months = @('JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC')
    return "$($Date.Day.ToString('00'))-$($months[$Date.Month - 1])-$($Date.ToString('yy'))"
}

function Get-WeeklyWorksheetDir {
    $rel = $script:config.WorkTracking.WeeklyWorksheetsDirectory
    if ([string]::IsNullOrWhiteSpace($rel)) { throw "WorkTracking.WeeklyWorksheetsDirectory not set." }
    # Both relative and absolute paths must be ensured to exist — the old
    # code only created the folder in the relative branch, so an absolute
    # path pointing at a missing folder made every save fail.
    $dir = if ([System.IO.Path]::IsPathRooted($rel)) { $rel } else { Join-Path $script:config.RootDirectory $rel }
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    return $dir
}

function Get-WeeklyWorksheetPath {
    param([DateTime]$Date)
    return (Join-Path (Get-WeeklyWorksheetDir) ($Date.ToString("yyyy-MM-dd") + ".json"))
}

function Get-WeeklyWorksheet {
    param([DateTime]$Date)

    $path = Get-WeeklyWorksheetPath -Date $Date
    if (-not (Test-Path $path)) {
        Write-Log "Get-WeeklyWorksheet: no file for $($Date.ToString('yyyy-MM-dd')) at $path"
        return $null
    }
    try {
        $raw = Get-Content -Path $path -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
        return ($raw | ConvertFrom-Json)
    } catch {
        Write-Log "Get-WeeklyWorksheet: read error: $($_.Exception.Message)"
        return $null
    }
}

function Save-WeeklyWorksheet {
    param([DateTime]$Date, $Worksheet)

    $path = Get-WeeklyWorksheetPath -Date $Date
    $dir  = Split-Path -Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $tmp  = "$path.tmp"
    try {
        $Worksheet | ConvertTo-Json -Depth 12 | Set-Content -Path $tmp -Encoding UTF8
        Move-Item -Path $tmp -Destination $path -Force
        return $true
    } catch {
        Write-Log "Save-WeeklyWorksheet: $($_.Exception.Message)"
        if (Test-Path $tmp) { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
        return $false
    }
}

function Test-PmMachineExistsFor {
    param($Acronym, $Mno, [DateTime]$Date)
    if ([string]::IsNullOrWhiteSpace($Acronym)) { return $false }
    $mnoInt = 0
    if (-not [int]::TryParse("$Mno", [ref]$mnoInt)) { return $false }
    foreach ($m in @($script:pmMachines)) {
        if (-not $m.SortDate -or $m.SortDate.Date -ne $Date.Date) { continue }
        if ("$($m.Acronym)" -ne "$Acronym") { continue }
        $pmMno = 0
        if (-not [int]::TryParse("$($m.Mno)", [ref]$pmMno)) { continue }
        if ($pmMno -eq $mnoInt) { return $true }
    }
    return $false
}

function Get-PmSelectedHoursFor {
    param($Acronym, $Mno, [DateTime]$Date)
    $totalMin = 0.0
    $mnoInt = 0
    if (-not [int]::TryParse("$Mno", [ref]$mnoInt)) { return 0.0 }
    foreach ($m in @($script:pmMachines)) {
        if (-not $m.SortDate -or $m.SortDate.Date -ne $Date.Date) { continue }
        if ("$($m.Acronym)" -ne "$Acronym") { continue }
        $pmMno = 0
        if (-not [int]::TryParse("$($m.Mno)", [ref]$pmMno)) { continue }
        if ($pmMno -ne $mnoInt) { continue }

        # Lazy-load State if this machine was never rendered (i.e. the PM
        # Checklist tab was showing a different date when it was loaded).
        if (-not $m.State) {
            $sess = Get-PmSession -Machine $m
            $m | Add-Member -NotePropertyName State `
                            -NotePropertyValue $sess.Selections -Force
        }

        foreach ($t in @($m.Parsed.Tasks)) {
            $e = $m.State[$t.ItemNo]
            if (-not $e -or -not $e.Selected) { continue }
            $min = if ($null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { [int]$t.EstTimeMin }
            $totalMin += $min
        }
    }
    return [Math]::Round($totalMin / 60.0, 2)
}

function Sync-WorksheetActualTimes {
    # D1 rule:
    #   row.ChecklistNo == '000' and PM data exists -> sum selected PM hours
    #   no PM data for that machine -> copy estimated hours
    #   otherwise -> leave alone (manual entry stays)
    # Manual overrides are respected until user clicks Sync (which we call here).
    param($Worksheet, [DateTime]$Date)

    foreach ($row in @($Worksheet.Rows)) {
        $acr = "$($row.Acronym)"
        $mno = "$($row.Equipment)"
        $checkNo = "$($row.ChecklistNo)"

        $hasPm = Test-PmMachineExistsFor -Acronym $acr -Mno $mno -Date $Date

        if ($hasPm -and $checkNo -eq '000') {
            $hours = Get-PmSelectedHoursFor -Acronym $acr -Mno $mno -Date $Date
            $row.ActualTime    = $hours
            $row.AutoValue     = $hours
            $row.ManualOverride = $false
        }
        elseif (-not $hasPm -and "$($row.RowType)" -eq 'B') {
            $est = 0.0
            [void][double]::TryParse("$($row.EstimatedHrs)", [ref]$est)
            $row.ActualTime    = [Math]::Round($est, 2)
            $row.AutoValue     = [Math]::Round($est, 2)
            $row.ManualOverride = $false
        }
        elseif ($null -ne $row.AutoValue -and -not $row.ManualOverride) {
            # Auto source disappeared; clear unless user typed over
            $row.AutoValue     = $null
            $row.ActualTime    = $null
            $row.ManualOverride = $false
        }
    }
}

function Add-WorksheetPlaceholders {
    # For every PM machine on the given date with no matching worksheet row,
    # append a NeedsAudit placeholder row.
    param($Worksheet, [DateTime]$Date)

    $existing = @($Worksheet.Rows)
    foreach ($m in @($script:pmMachines)) {
        if (-not $m.SortDate -or $m.SortDate.Date -ne $Date.Date) { continue }
        $pmMno = 0
        if (-not [int]::TryParse("$($m.Mno)", [ref]$pmMno)) { continue }

        $found = $false
        foreach ($r in $existing) {
            if ("$($r.Acronym)" -ne "$($m.Acronym)") { continue }
            $rmno = 0
            if (-not [int]::TryParse("$($r.Equipment)", [ref]$rmno)) { continue }
            if ($rmno -eq $pmMno) { $found = $true; break }
        }
        if ($found) { continue }

        $existing += [PSCustomObject]@{
            RowType        = 'PM'
            WorkOrderNo    = ''
            WorkCode       = ''
            Acronym        = $m.Acronym
            ClassCode      = ''
            Equipment      = $m.Mno
            Route          = ''
            Frequency      = ''
            Priority       = ''
            DueDate        = $m.ChecklistDate
            Description    = "PM Checklist (no worksheet row)"
            ChecklistNo    = $m.ChecklistNo
            EstimatedHrs   = 0.0
            PmDescription  = ''
            ActualTime     = $null
            AutoValue      = $null
            ManualOverride = $false
            NeedsAudit     = $true
        }
    }
    $Worksheet.Rows = $existing
}

function Import-WorksheetJobsToJobLog {
    # Reads a worksheet's rows and adds any non-standing work order rows
    # to Jobs.json.  Idempotent: a row whose WO# + date already exists in
    # the job log is skipped, so re-fetching the same worksheet is safe.
    #
    # "Standing" rows are excluded by acronym:  both the reactive
    # maintenance template and the feeder-hardware template carry
    # Acronym='ADMIN', ClassCode='AA'.  Real assigned WOs carry the
    # machine-type acronym (DBCS, CIOSS, ...) and no class code.
    #
    # Job-derived rows (AutoRow flag or template fingerprint) are excluded —
    # those came *from* the job log via Sync-WorksheetJobHours and don't
    # need to round-trip back.
    param($Worksheet, [DateTime]$Date)

    if ($null -eq $Worksheet -or $null -eq $Worksheet.Rows) { return 0 }

    $jobs = Get-Jobs
    if ($null -eq $jobs) { $jobs = @() }

    $existingKeys = @{}
    foreach ($j in @($jobs)) {
        $wo = "$($j.workOrderNo)"
        if ([string]::IsNullOrWhiteSpace($wo)) { continue }
        $jd = ''
        if ($j.createdAt) {
            try { $jd = ([DateTime]$j.createdAt).Date.ToString('yyyy-MM-dd') } catch { }
        }
        if ($jd) { $existingKeys["$wo|$jd"] = $true }
    }

    $dateKey = $Date.Date.ToString('yyyy-MM-dd')
    $added   = 0
    $out     = New-Object System.Collections.ArrayList
    foreach ($j in @($jobs)) { [void]$out.Add($j) }

    foreach ($row in @($Worksheet.Rows)) {
        if ("$($row.RowType)" -ne 'W')                  { continue }
        if ("$($row.Acronym)"   -eq 'ADMIN')            { continue }
        if ("$($row.Description)".ToUpper() -match 'REACTIVE') { continue }
        if (Test-AutoWorksheetRow -Row $row)            { continue }

        $wo = "$($row.WorkOrderNo)"
        if ([string]::IsNullOrWhiteSpace($wo)) { continue }

        $key = "$wo|$dateKey"
        if ($existingKeys.ContainsKey($key)) { continue }

        $acr = "$($row.Acronym)"
        $mno = "$($row.Equipment)"
        $machineId = if ($mno) { "$acr $mno" } else { $acr }

        $newJob = [PSCustomObject]@{
            id              = [guid]::NewGuid().ToString()
            kind            = 'workorder'
            machineId       = $machineId
            startTime       = ''
            endTime         = ''
            hoursOverride   = $null
            description     = "$($row.Description)"
            workOrderNo     = $wo
            parts           = @()
            createdAt       = $Date.Date.ToString("o")
            sentToHistorian = $false
            sentAt          = $null
        }
        [void]$out.Add($newJob)
        $existingKeys[$key] = $true
        $added++
    }

    if ($added -gt 0) {
        Save-Jobs -Jobs $out.ToArray() | Out-Null
        Write-Log "Import-WorksheetJobsToJobLog: added $added job(s) for $dateKey"
    }
    return $added
}

function New-WorksheetFromHtml {
    # Parses the full eDAC HTML, extracts EVERY Scheduled Date section,
    # saves one JSON per date, and returns a summary.
    param([string]$Html, [string]$Source)

    if ([string]::IsNullOrWhiteSpace($Html)) { throw "No HTML provided." }
    Write-Log "New-WorksheetFromHtml: received $($Html.Length) chars from source '$Source'"

    # Detect all Scheduled Date values in the file.
    #
    # The attribute-value pair on the <TD> is deliberately not matched:
    # eMARS renders some pages with align=left (unquoted) and others with
    # align="left" (quoted), and pinning the pattern to either form breaks
    # the other.  [^>]*> swallows whatever attributes are present.
    $datePattern = 'Scheduled Date:\s*</TH>\s*<TD[^>]*>\s*(\d{2}-[A-Z]{3}-\d{2})'
    $foundDates = @()
    $matches = [regex]::Matches($Html, $datePattern, 'IgnoreCase')
    Write-Log "New-WorksheetFromHtml: date pattern found $($matches.Count) match(es)"

    foreach ($m in $matches) {
        $v = $m.Groups[1].Value.Trim()
        if ($v -and $foundDates -notcontains $v) { $foundDates += $v }
    }

    # Tolerant fallback: look in the 300 chars after every "Scheduled Date"
    # label for any common date form (the page markup/format varies).
    if ($foundDates.Count -eq 0) {
        $labelHits = [regex]::Matches($Html, '(?i)Scheduled\s*Date')
        foreach ($lh in $labelHits) {
            $start = $lh.Index + $lh.Length
            $len   = [Math]::Min(300, $Html.Length - $start)
            if ($len -le 0) { continue }
            $chunk = $Html.Substring($start, $len)
            $dm = [regex]::Match($chunk, '(\d{1,2}-[A-Za-z]{3}-\d{2,4})|(\d{1,2}/\d{1,2}/\d{2,4})|(\d{4}-\d{2}-\d{2})')
            if (-not $dm.Success) { continue }
            $cand = $dm.Value.Trim()
            foreach ($fmt in @('dd-MMM-yy','dd-MMM-yyyy','M/d/yyyy','M/d/yy','MM/dd/yyyy','yyyy-MM-dd')) {
                try {
                    $dtProbe = [DateTime]::ParseExact($cand, $fmt, [System.Globalization.CultureInfo]::InvariantCulture)
                    $norm = $dtProbe.ToString('dd-MMM-yy', [System.Globalization.CultureInfo]::InvariantCulture).ToUpper()
                    if ($foundDates -notcontains $norm) { $foundDates += $norm }
                    Write-Log "New-WorksheetFromHtml: tolerant date '$cand' -> '$norm'"
                    break
                } catch { }
            }
        }
        if ($foundDates.Count -gt 0) {
            Write-Log "New-WorksheetFromHtml: using tolerant date detection ($($foundDates.Count) date(s))."
        }
    }

    if ($foundDates.Count -eq 0) {
        # Diagnostic: show what header text IS present so future breakage
        # is diagnosable from the log alone.
        $headerProbe = [regex]::Matches($Html, 'Scheduled Date[^<]{0,40}')
        Write-Log "New-WorksheetFromHtml: no dates matched. Header probe ($($headerProbe.Count) hit(s)):"
        foreach ($hp in ($headerProbe | Select-Object -First 3)) {
            Write-Log "  -> '$($hp.Value)'"
        }
        throw "No 'Scheduled Date' sections found in the HTML."
    }

    Write-Log "New-WorksheetFromHtml: found dates: $($foundDates -join ', ')"

    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ("edac_" + [guid]::NewGuid().ToString() + ".html")
    $saved = @()
    try {
        [System.IO.File]::WriteAllText($temp, $Html, [System.Text.Encoding]::UTF8)

        foreach ($target in $foundDates) {
            # Convert 20-SEP-26 -> 2026-09-20
            $dt = $null
            foreach ($fmt in @('dd-MMM-yy','dd-MMM-yyyy','M/d/yyyy','M/d/yy','MM/dd/yyyy','yyyy-MM-dd')) {
                if ($dt) { break }
                try { $dt = [DateTime]::ParseExact($target, $fmt, [System.Globalization.CultureInfo]::InvariantCulture) } catch { }
            }
            if (-not $dt) {
                Write-Log "New-WorksheetFromHtml: could not parse date '$target' — skipping"
                continue
            }

            $rows = @(ConvertFrom-eDacWorksheet -HtmlPath $temp -TargetDate $target)
            Write-Log "New-WorksheetFromHtml: date $target -> $($rows.Count) data row(s)"

            $decorated = @()
            foreach ($r in $rows) {
                $decorated += [PSCustomObject]@{
                    RowType        = $r.RowType
                    WorkOrderNo    = $r.WorkOrderNo
                    WorkCode       = $r.WorkCode
                    Acronym        = $r.Acronym
                    ClassCode      = $r.ClassCode
                    Equipment      = $r.Equipment
                    Route          = $r.Route
                    Frequency      = $r.Frequency
                    Priority       = $r.Priority
                    DueDate        = $r.DueDate
                    Description    = $r.Description
                    ChecklistNo    = $r.ChecklistNo
                    EstimatedHrs   = $r.EstimatedHrs
                    PmDescription  = $r.PmDescription
                    ActualTime     = $null
                    AutoValue      = $null
                    ManualOverride = $false
                    NeedsAudit     = $false
                }
            }

            $ws = [PSCustomObject]@{
                Date      = $dt.ToString("yyyy-MM-dd")
                FetchedAt = (Get-Date).ToString("o")
                Source    = $Source
                Rows      = $decorated
            }

            try {
				Sync-WorksheetActualTimes -Worksheet $ws -Date $dt
			} catch {
				Write-Log "New-WorksheetFromHtml: Sync-WorksheetActualTimes failed for $target — $($_.Exception.Message) at $($_.InvocationInfo.ScriptLineNumber)"
				throw
			}
			try {
                Update-StandingWorkOrderCacheFromWorksheet -Worksheet $ws -Date $dt
            } catch {
                Write-Log "New-WorksheetFromHtml: cache update failed for $target — $($_.Exception.Message)"
            }
            try {
                Sync-WorksheetJobHours -Worksheet $ws -Date $dt
            } catch {
                Write-Log "New-WorksheetFromHtml: Sync-WorksheetJobHours failed for $target — $($_.Exception.Message)"
            }
            try {
				Add-WorksheetPlaceholders -Worksheet $ws -Date $dt
			} catch {
				Write-Log "New-WorksheetFromHtml: Add-WorksheetPlaceholders failed for $target — $($_.Exception.Message) at $($_.InvocationInfo.ScriptLineNumber)"
				throw
			}

            Save-WeeklyWorksheet -Date $dt -Worksheet $ws | Out-Null

            try {
                Import-WorksheetJobsToJobLog -Worksheet $ws -Date $dt | Out-Null
            } catch {
                Write-Log "New-WorksheetFromHtml: job import failed for $target — $($_.Exception.Message)"
            }

            $saved += [PSCustomObject]@{ Date = $dt.ToString("yyyy-MM-dd"); Rows = $decorated.Count }
		} 
	
	} finally {
        if (Test-Path $temp) { Remove-Item $temp -Force -ErrorAction SilentlyContinue }
    }

    return [PSCustomObject]@{
        Saved        = $saved
        DatesParsed  = $foundDates.Count
        TotalRows    = ($saved | Measure-Object -Property Rows -Sum).Sum
    }
}

function Show-WorksheetRowEditor {
    param($Row)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Worksheet row — $($Row.WorkOrderNo)"
    $form.Size = New-Object System.Drawing.Size(560, 300)
    $form.StartPosition = 'CenterParent'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $meta = New-Object System.Windows.Forms.Label
    $meta.Location = New-Object System.Drawing.Point(12, 12)
    $meta.Size = New-Object System.Drawing.Size(520, 90)
    $meta.Font = New-Object System.Drawing.Font("Consolas", 9)
    $meta.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $meta.Text = @(
        "Machine:   $($Row.Acronym) $($Row.Equipment)"
        "W/O #:     $($Row.WorkOrderNo)"
        "Due:       $($Row.DueDate)"
        "Est. hrs:  $($Row.EstimatedHrs)"
        "Description:"
        "  $($Row.Description)"
    ) -join "`r`n"
    $form.Controls.Add($meta)

    $lblAct = New-Object System.Windows.Forms.Label
    $lblAct.Text = "Actual Hours:"
    $lblAct.Location = New-Object System.Drawing.Point(12, 118)
    $lblAct.Size = New-Object System.Drawing.Size(100, 22)
    $lblAct.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblAct.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($lblAct)

    $numAct = New-Object System.Windows.Forms.NumericUpDown
    $numAct.Location = New-Object System.Drawing.Point(120, 118)
    $numAct.Size = New-Object System.Drawing.Size(90, 24)
    $numAct.Minimum = 0
    $numAct.Maximum = 24
    $numAct.DecimalPlaces = 2
    $numAct.Increment = 0.25
    if ($null -ne $Row.ActualTime) { $numAct.Value = [decimal]$Row.ActualTime }
    $form.Controls.Add($numAct)

    $lblAuto = New-Object System.Windows.Forms.Label
    $lblAuto.Location = New-Object System.Drawing.Point(220, 122)
    $lblAuto.Size = New-Object System.Drawing.Size(320, 22)
    $lblAuto.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
    $lblAuto.ForeColor = [System.Drawing.Color]::FromArgb(120,130,145)
    if ($null -ne $Row.AutoValue) {
        $lblAuto.Text = "auto value: $($Row.AutoValue) h"
    } else {
        $lblAuto.Text = "no auto value"
    }
    $form.Controls.Add($lblAuto)

    if ($Row.NeedsAudit) {
        $lblAudit = New-Object System.Windows.Forms.Label
        $lblAudit.Location = New-Object System.Drawing.Point(12, 150)
        $lblAudit.Size = New-Object System.Drawing.Size(520, 22)
        $lblAudit.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
        $lblAudit.ForeColor = [System.Drawing.Color]::FromArgb(200,120,0)
        $lblAudit.Text = "! Needs Audit — this row was created from a PM checklist with no worksheet counterpart."
        $form.Controls.Add($lblAudit)
    }

    $clearAutoBtn = New-Object System.Windows.Forms.Button
    $clearAutoBtn.Text = "Clear Auto"
    $clearAutoBtn.Location = New-Object System.Drawing.Point(120, 180)
    $clearAutoBtn.Size = New-Object System.Drawing.Size(100, 30)
    $clearAutoBtn.FlatStyle = 'Flat'
    $clearAutoBtn.FlatAppearance.BorderSize = 0
    $clearAutoBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $clearAutoBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $clearAutoBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $clearAutoBtn.Cursor = 'Hand'
    $clearAutoBtn.Add_Click({
        $form.Tag = [PSCustomObject]@{ Action = 'clear' }
        $form.Close()
    })
    $form.Controls.Add($clearAutoBtn)

    $cancelBtn = New-Object System.Windows.Forms.Button
    $cancelBtn.Text = "Cancel"
    $cancelBtn.Location = New-Object System.Drawing.Point(340, 230)
    $cancelBtn.Size = New-Object System.Drawing.Size(90, 30)
    $cancelBtn.FlatStyle = 'Flat'
    $cancelBtn.FlatAppearance.BorderSize = 0
    $cancelBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $cancelBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $cancelBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $cancelBtn.Cursor = 'Hand'
    $cancelBtn.Add_Click({ $form.Tag = $null; $form.Close() })
    $form.Controls.Add($cancelBtn)

    $saveBtn = New-Object System.Windows.Forms.Button
    $saveBtn.Text = "Save"
    $saveBtn.Location = New-Object System.Drawing.Point(440, 230)
    $saveBtn.Size = New-Object System.Drawing.Size(90, 30)
    $saveBtn.FlatStyle = 'Flat'
    $saveBtn.FlatAppearance.BorderSize = 0
    $saveBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $saveBtn.ForeColor = [System.Drawing.Color]::White
    $saveBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $saveBtn.Cursor = 'Hand'
    $saveBtn.Add_Click({
        $form.Tag = [PSCustomObject]@{ Action = 'save'; Value = [double]$numAct.Value }
        $form.Close()
    })
    $form.Controls.Add($saveBtn)

    $form.AcceptButton = $saveBtn
    $form.CancelButton = $cancelBtn

    $form.ShowDialog() | Out-Null
    return $form.Tag
}

function Setup-WorkTrackingTab {
    param($parentTab)

    $parentTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $parentTab.Padding = New-Object System.Windows.Forms.Padding(6)

    $subTabs = New-Object System.Windows.Forms.TabControl
    $subTabs.Dock = 'Fill'
    $subTabs.Multiline = $true   # wrap sub-tab headers when the window is tiny
    $subTabs.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $subTabs.Padding = New-Object System.Drawing.Point(14, 4)
    $parentTab.Controls.Add($subTabs)

    $jobLogTab = New-Object System.Windows.Forms.TabPage
    $jobLogTab.Text = "Job Log"
    $subTabs.TabPages.Add($jobLogTab)
    Setup-JobLogSubTab -parentTab $jobLogTab
    $pmChecklistTab = New-Object System.Windows.Forms.TabPage
    $pmChecklistTab.Text = "PM Checklist"
    $subTabs.TabPages.Add($pmChecklistTab)
    Setup-PmChecklistSubTab -parentTab $pmChecklistTab

    $worksheetTab = New-Object System.Windows.Forms.TabPage
    $worksheetTab.Text = "Weekly Worksheet"
    $subTabs.TabPages.Add($worksheetTab)
    Setup-WeeklyWorksheetSubTab -parentTab $worksheetTab    
    $historianTab = New-Object System.Windows.Forms.TabPage
    $historianTab.Text = "Historian"
    $subTabs.TabPages.Add($historianTab)
    Setup-HistorianSubTab -parentTab $historianTab
}

# ============================================================
# Settings tab
# ============================================================

function New-SettingRow {
    param(
        [System.Windows.Forms.Control]$Parent,
        [int]$Top,
        [string]$LabelText,
        [System.Windows.Forms.Control]$InputControl
    )

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $LabelText
    $lbl.Location = New-Object System.Drawing.Point(12, ($Top + 4))
    $lbl.Size = New-Object System.Drawing.Size(240, 22)
    $lbl.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lbl.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lbl.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $Parent.Controls.Add($lbl)

    $InputControl.Location = New-Object System.Drawing.Point(260, $Top)
    $Parent.Controls.Add($InputControl)
}

# ============================================================
# Settings tab — computed Work Target helpers
# ============================================================

function Get-ComputedWorkTargetHours {
    # Target = day length − (all non-work components, minutes → hours)
    param($Settings)
    if (-not $Settings) { return 0.0 }

    $dayHours = [double]$Settings.DayLenBox.Value

    $nonWorkMinutes = 0.0
    foreach ($box in @(
        $Settings.LunchBox,
        $Settings.WashupBox,
        $Settings.StartupBox,
        $Settings.Break1Box,
        $Settings.Break2Box,
        $Settings.EndWashBox,
        $Settings.PaperBox
    )) {
        $nonWorkMinutes += [double]$box.Value
    }

    $target = $dayHours - ($nonWorkMinutes / 60.0)
    if ($target -lt 0)  { $target = 0 }
    if ($target -gt 24) { $target = 24 }
    return [Math]::Round($target, 2)
}

function Update-WorkTargetDisplay {
    if (-not $script:wtSettings) { return }
    if (-not $script:wtSettings.TargetBox) { return }
    $t = Get-ComputedWorkTargetHours -Settings $script:wtSettings
    $script:wtSettings.TargetBox.Value = [decimal]$t
}

function Load-WtSettingsValues {
    if (-not $script:wtSettings) { return }
    if (-not $script:config)     { return }

    $c  = $script:wtSettings
    $wt = $script:config.WorkTracking

    Write-Log "Load-WtSettingsValues: configPath='$script:configPath'"

    if (-not $wt) {
        Write-Log "Load-WtSettingsValues: WorkTracking is null — skipping."
        return
    }

    # --- Direct inputs ---
    $c.TechNameBox.Text   = if ($wt.TechnicianName)       { "$($wt.TechnicianName)" }       else { '' }
    $c.EmailBox.Text      = if ($script:config.SupervisorEmail) { "$($script:config.SupervisorEmail)" } else { '' }
    $c.EdacUrlBox.Text    = if ($wt.eDacUrl)              { "$($wt.eDacUrl)" }              else { '' }
    $c.EmarsOriginBox.Text  = if ($wt.EmarsOrigin)        { "$($wt.EmarsOrigin)" }         else { 'http://emarssu3.eng.usps.gov' }
    $c.EmarsUserBox.Text    = if ($wt.EmarsUser)          { "$($wt.EmarsUser)" }           else { '' }
    $c.EmarsSiteBox.Text    = if ($wt.EmarsSite)          { "$($wt.EmarsSite)" }           else { '' }
    $c.EmarsSubsiteBox.Text = if ($wt.EmarsSubsite)       { "$($wt.EmarsSubsite)" }        else { '01' }
    $c.EmarsFacBox.Text     = if ($wt.EmarsFacId)         { "$($wt.EmarsFacId)" }          else { '' }
    $c.ThresholdBox.Value = if ($wt.ReactiveToWorkOrderMinutes) { [int]$wt.ReactiveToWorkOrderMinutes } else { 15 }
    if ($c.ThemeBox) {
        $c.ThemeBox.Text = "$script:theme (fixed in this build)"
    }

    Write-Log "Load-WtSettingsValues: techName='$($c.TechNameBox.Text)' email='$($c.EmailBox.Text)'"

    # --- Work budget inputs ---
    $wb = $wt.WorkBudget
    if ($wb) {
        $c.DayLenBox.Value  = if ($wb.DayLengthHours) { [decimal]$wb.DayLengthHours } else { [decimal]8.5 }
        $c.LunchBox.Value   = if ($wb.LunchMinutes)   { [decimal]$wb.LunchMinutes }   else { [decimal]30 }
        $c.WashupBox.Value  = if ($wb.WashupMinutes)  { [decimal]$wb.WashupMinutes }  else { [decimal]15 }
        $c.StartupBox.Value = if ($wb.StartupMinutes) { [decimal]$wb.StartupMinutes } else { [decimal]15 }
        $pbm = @($wb.PaidBreaksMinutes)
        $c.Break1Box.Value  = if ($pbm.Count -ge 1 -and $pbm[0]) { [decimal]$pbm[0] } else { [decimal]15 }
        $c.Break2Box.Value  = if ($pbm.Count -ge 2 -and $pbm[1]) { [decimal]$pbm[1] } else { [decimal]15 }
        $c.EndWashBox.Value = if ($wb.EndOfDayWashupMinutes) { [decimal]$wb.EndOfDayWashupMinutes } else { [decimal]15 }
        $c.PaperBox.Value   = if ($wb.PaperworkMinutes)      { [decimal]$wb.PaperworkMinutes }      else { [decimal]15 }
    }

    # Work Target is derived — always recompute from loaded inputs.
    Update-WorkTargetDisplay
}

function Setup-SettingsTab {
    param($parentTab)

    Write-Log "Setting up Settings tab..."

    $parentTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $parentTab.Padding = New-Object System.Windows.Forms.Padding(0)

    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'
    $root.AutoScroll = $true
    $root.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $root.Padding = New-Object System.Windows.Forms.Padding(16)
    $parentTab.Controls.Add($root)

    # --- Bottom save bar ---
    $saveBar = New-Object System.Windows.Forms.FlowLayoutPanel
    $saveBar.Dock = 'Bottom'
    $saveBar.Height = 52
    $saveBar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $saveBar.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $saveBar.BackColor = [System.Drawing.Color]::Transparent
    $root.Controls.Add($saveBar)

    $saveBtn = New-Object System.Windows.Forms.Button
    $saveBtn.Text = "Save Settings"
    $saveBtn.Size = New-Object System.Drawing.Size(160, 36)
    $saveBtn.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $saveBtn.ForeColor = [System.Drawing.Color]::White
    $saveBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $saveBtn.FlatAppearance.BorderSize = 0
    $saveBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $saveBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $saveBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,8,0)
    $saveBar.Controls.Add($saveBtn)

    $reloadBtn = New-Object System.Windows.Forms.Button
    $reloadBtn.Text = "Reload from File"
    $reloadBtn.Size = New-Object System.Drawing.Size(160, 36)
    $reloadBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $reloadBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $reloadBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $reloadBtn.FlatAppearance.BorderSize = 0
    $reloadBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $reloadBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $reloadBtn.Margin = New-Object System.Windows.Forms.Padding(0,0,8,0)
    $saveBar.Controls.Add($reloadBtn)

    # --- Body ---
    $body = New-Object System.Windows.Forms.FlowLayoutPanel
    $body.Dock = 'Fill'
    $body.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
    $body.WrapContents = $false
    $body.AutoScroll = $true
    $body.BackColor = [System.Drawing.Color]::Transparent
    $body.Padding = New-Object System.Windows.Forms.Padding(0, 0, 0, 60)
    $root.Controls.Add($body)
    $body.BringToFront()

    # --- Identity group ---
    $gIdentity = New-Object System.Windows.Forms.GroupBox
    $gIdentity.Text = "Identity"
    $gIdentity.Width = 720
    $gIdentity.Height = 146
    $gIdentity.Padding = New-Object System.Windows.Forms.Padding(12)
    $gIdentity.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $gIdentity.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $gIdentity.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12)
    $body.Controls.Add($gIdentity)

    $techNameBox = New-Object System.Windows.Forms.TextBox
    $techNameBox.Size = New-Object System.Drawing.Size(440, 24)
    New-SettingRow -Parent $gIdentity -Top 28 -LabelText "Technician Name:" -InputControl $techNameBox

    $emailBox = New-Object System.Windows.Forms.TextBox
    $emailBox.Size = New-Object System.Drawing.Size(440, 24)
    New-SettingRow -Parent $gIdentity -Top 62 -LabelText "Supervisor Email:" -InputControl $emailBox

    $themeBox = New-Object System.Windows.Forms.Label
    $themeBox.Text = "$script:theme (fixed in this build)"
    $themeBox.Size = New-Object System.Drawing.Size(320, 24)
    $themeBox.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $themeBox.AutoEllipsis = $true
    $themeBox.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    New-SettingRow -Parent $gIdentity -Top 96 -LabelText "UI Theme:" -InputControl $themeBox

    # --- Work Tracking group ---
    $gWorkTrack = New-Object System.Windows.Forms.GroupBox
    $gWorkTrack.Text = "Work Tracking"
    $gWorkTrack.Width = 720
    $gWorkTrack.Height = 110
    $gWorkTrack.Padding = New-Object System.Windows.Forms.Padding(12)
    $gWorkTrack.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $gWorkTrack.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $gWorkTrack.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12)
    $body.Controls.Add($gWorkTrack)

    $edacUrlBox = New-Object System.Windows.Forms.TextBox
    $edacUrlBox.Size = New-Object System.Drawing.Size(440, 24)
    New-SettingRow -Parent $gWorkTrack -Top 28 -LabelText "eDAC Worksheet URL:" -InputControl $edacUrlBox

    $thresholdBox = New-Object System.Windows.Forms.NumericUpDown
    $thresholdBox.Size = New-Object System.Drawing.Size(100, 24)
    $thresholdBox.Minimum = 1
    $thresholdBox.Maximum = 600
    New-SettingRow -Parent $gWorkTrack -Top 62 -LabelText "Reactive -> WO threshold (min):" -InputControl $thresholdBox

    # --- eMARS group (PM Checklist auto-fetch) ---
    $gEmars = New-Object System.Windows.Forms.GroupBox
    $gEmars.Text = "eMARS (PM Checklist Fetch)"
    $gEmars.Width = 720
    $gEmars.Height = 40 + (7 * 34)
    $gEmars.Padding = New-Object System.Windows.Forms.Padding(12)
    $gEmars.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $gEmars.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $gEmars.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12)
    $body.Controls.Add($gEmars)

    $emarsOriginBox = New-Object System.Windows.Forms.TextBox
    $emarsOriginBox.Size = New-Object System.Drawing.Size(440, 24)
    New-SettingRow -Parent $gEmars -Top 28 -LabelText "eMARS origin (host):" -InputControl $emarsOriginBox

	$emarsUserBox = New-Object System.Windows.Forms.ComboBox
	$emarsUserBox.Size = New-Object System.Drawing.Size(440, 24)
	# DropDown (editable) so a saved ID survives even when the endpoint or
	# EmarsUsers.csv cannot supply the current list.  User picks from the list
	# when it works, types freely when it doesn't.
	$emarsUserBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDown
	New-SettingRow -Parent $gEmars -Top 62 -LabelText "eMARS User ID (p_user):" -InputControl $emarsUserBox

    $emarsSiteBox = New-Object System.Windows.Forms.TextBox
    $emarsSiteBox.Size = New-Object System.Drawing.Size(440, 24)
    New-SettingRow -Parent $gEmars -Top 96 -LabelText "eMARS Site ID (p_site):" -InputControl $emarsSiteBox

    $emarsSubsiteBox = New-Object System.Windows.Forms.TextBox
    $emarsSubsiteBox.Size = New-Object System.Drawing.Size(440, 24)
    New-SettingRow -Parent $gEmars -Top 130 -LabelText "eMARS Subsite ID (usually 01):" -InputControl $emarsSubsiteBox

    $emarsFacBox = New-Object System.Windows.Forms.TextBox
    $emarsFacBox.Size = New-Object System.Drawing.Size(440, 24)
    New-SettingRow -Parent $gEmars -Top 164 -LabelText "eMARS Facility ID (blank = Site ID):" -InputControl $emarsFacBox

    $emarsLoginBtn = New-Object System.Windows.Forms.Button
    $emarsLoginBtn.Text = "Paste my eMARS user & site…"
    $emarsLoginBtn.Size = New-Object System.Drawing.Size(220, 26)
    $emarsLoginBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $emarsLoginBtn.FlatAppearance.BorderSize = 0
    $emarsLoginBtn.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $emarsLoginBtn.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $emarsLoginBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $emarsLoginBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $emarsLoginBtn.Add_Click({
        # The helper reads ONLY the user's own p_user / p_site from text they
        # paste themselves (their own signed-in page).  Nothing else is used.
        $ident = Show-PmEmarsLoginHelper
        if ($ident -and ($ident.User -or $ident.Site)) {
            $c = $script:wtSettings
            if ($ident.User) { $c.EmarsUserBox.Text = "$($ident.User)" }
            if ($ident.Site) { $c.EmarsSiteBox.Text = "$($ident.Site)" }
            [System.Windows.Forms.MessageBox]::Show(
                "Captured from YOUR eMARS page:`r`n  p_user = $($ident.User)`r`n  p_site = $($ident.Site)`r`n`r`nClick 'Test eMARS Connection' to save and verify.",
                'eMARS identity', 'OK', 'Information')
        }
    }.GetNewClosure())
    New-SettingRow -Parent $gEmars -Top 198 -LabelText "From your eMARS page:" -InputControl $emarsLoginBtn

    $emarsTestBtn = New-Object System.Windows.Forms.Button
    $emarsTestBtn.Text = "Test eMARS Connection"
    $emarsTestBtn.Size = New-Object System.Drawing.Size(200, 26)
    $emarsTestBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $emarsTestBtn.FlatAppearance.BorderSize = 0
    $emarsTestBtn.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $emarsTestBtn.ForeColor = [System.Drawing.Color]::White
    $emarsTestBtn.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $emarsTestBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    New-SettingRow -Parent $gEmars -Top 232 -LabelText "Connectivity check:" -InputControl $emarsTestBtn

	$emarsTestBtn.Add_Click({
		try {
			$c = $script:wtSettings
			if (-not $c) { throw "Settings controls are not initialized yet." }

			$cfg = $script:config
			$global:PMConfig = $script:config
			$cfg.WorkTracking.EmarsOrigin  = "$($c.EmarsOriginBox.Text)".Trim()
			$cfg.WorkTracking.EmarsUser    = "$($c.EmarsUserBox.Text)".Trim()
			$cfg.WorkTracking.EmarsSite    = "$($c.EmarsSiteBox.Text)".Trim()
			$cfg.WorkTracking.EmarsSubsite = "$($c.EmarsSubsiteBox.Text)".Trim()
			$cfg.WorkTracking.EmarsFacId   = "$($c.EmarsFacBox.Text)".Trim()
			Save-PmConfig -Cfg $cfg
			$script:config = $cfg

			Write-Log "Test eMARS Connection: values applied and saved; running endpoint checks..."
			$results = Test-EmarsConnection
			foreach ($line in $results) { Write-Log "Test eMARS Connection: $line" }
			[System.Windows.Forms.MessageBox]::Show(
				("eMARS connectivity check:`r`n`r`n" + ($results -join "`r`n") + "`r`n`r`n(Details are also in UI.log)"),
				"eMARS Test", "OK", "Information")
		} catch {
			Write-Log "Test eMARS Connection failed: $($_.Exception.Message)"
			[System.Windows.Forms.MessageBox]::Show("Test failed: $($_.Exception.Message)", "eMARS Test", "OK", "Error")
		}
	})

    # --- Work Budget group ---
    $gBudget = New-Object System.Windows.Forms.GroupBox
    $gBudget.Text = "Work Budget"
    $gBudget.Width = 720
    $gBudget.Height = 40 + (9 * 34)
    $gBudget.Padding = New-Object System.Windows.Forms.Padding(12)
    $gBudget.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $gBudget.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $gBudget.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12)
    $body.Controls.Add($gBudget)

    $newNum = {
        param([decimal]$Min, [decimal]$Max, [decimal]$Inc = 1, [int]$Decimals = 0)
        $n = New-Object System.Windows.Forms.NumericUpDown
        $n.Size = New-Object System.Drawing.Size(100, 24)
        $n.Minimum = $Min
        $n.Maximum = $Max
        $n.Increment = $Inc
        $n.DecimalPlaces = $Decimals
        return $n
    }

    $dayLenBox  = & $newNum 1 24 0.25 2
    $lunchBox   = & $newNum 0 120
    $washupBox  = & $newNum 0 60
    $startupBox = & $newNum 0 60
    $break1Box  = & $newNum 0 60
    $break2Box  = & $newNum 0 60
    $endWashBox = & $newNum 0 60
    $paperBox   = & $newNum 0 60
    $targetBox  = & $newNum 0 24 0.25 2

    # Work Target is derived, not user-editable.
    $targetBox.Enabled   = $false
    $targetBox.BackColor = [System.Drawing.Color]::FromArgb(236,240,241)

    New-SettingRow -Parent $gBudget -Top  28 -LabelText "Day Length (hours):"                  -InputControl $dayLenBox
    New-SettingRow -Parent $gBudget -Top  62 -LabelText "Lunch (min, 0=skip):"                 -InputControl $lunchBox
    New-SettingRow -Parent $gBudget -Top  96 -LabelText "Wash-up at Lunch (min):"              -InputControl $washupBox
    New-SettingRow -Parent $gBudget -Top 130 -LabelText "Startup (min):"                       -InputControl $startupBox
    New-SettingRow -Parent $gBudget -Top 164 -LabelText "Paid Break 1 (min):"                  -InputControl $break1Box
    New-SettingRow -Parent $gBudget -Top 198 -LabelText "Paid Break 2 (min):"                  -InputControl $break2Box
    New-SettingRow -Parent $gBudget -Top 232 -LabelText "Wash-up End-of-Day (min):"            -InputControl $endWashBox
    New-SettingRow -Parent $gBudget -Top 266 -LabelText "Paperwork (min):"                     -InputControl $paperBox
    New-SettingRow -Parent $gBudget -Top 300 -LabelText "Work Target (hours, auto-computed):"  -InputControl $targetBox

    # --- Installation group ---
    $gInstall = New-Object System.Windows.Forms.GroupBox
    $gInstall.Text = "Installation"
    $gInstall.Width = 720
    $gInstall.Height = 168
    $gInstall.Padding = New-Object System.Windows.Forms.Padding(12)
    $gInstall.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $gInstall.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $gInstall.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12)
    $body.Controls.Add($gInstall)

    $currentRootLabel = New-Object System.Windows.Forms.Label
    $currentRootLabel.Location = New-Object System.Drawing.Point(12, 28)
    $currentRootLabel.Size = New-Object System.Drawing.Size(690, 22)
    $currentRootLabel.Font = New-Object System.Drawing.Font("Consolas", 9)
    $currentRootLabel.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $currentRootLabel.Text = "Current root: $($script:config.RootDirectory)"
    $gInstall.Controls.Add($currentRootLabel)

    $installColX  = @(12, 240, 468)
    $installRowY  = @(58, 98)
    $installBtnW  = 220
    $installBtnH  = 32

    $btnSetupWizard = New-Object System.Windows.Forms.Button
    $btnSetupWizard.Text = "Run Installation Wizard"
    $btnSetupWizard.Location = New-Object System.Drawing.Point($installColX[0], $installRowY[0])
    $btnSetupWizard.Size = New-Object System.Drawing.Size($installBtnW, $installBtnH)
    $btnSetupWizard.FlatStyle = 'Flat'
    $btnSetupWizard.FlatAppearance.BorderSize = 0
    $btnSetupWizard.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $btnSetupWizard.ForeColor = [System.Drawing.Color]::White
    $btnSetupWizard.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnSetupWizard.Cursor = 'Hand'
    $btnSetupWizard.Add_Click({
        $initial = Join-Path $PSScriptRoot 'PartsMgmt'
        $ok = Show-InstallationWizard -InitialRoot $initial
        if ($ok) {
            try {
                $script:config = Get-Content -Path $script:configPath -Raw | ConvertFrom-Json
				$global:PMConfig = $script:config
                $currentRootLabel.Text = "Current root: $($script:config.RootDirectory)"
                Load-WtSettingsValues
            } catch {
                Write-Log "Post-wizard config reload failed: $($_.Exception.Message)"
            }
        }
    })
    $gInstall.Controls.Add($btnSetupWizard)

    $btnOpenRoot = New-Object System.Windows.Forms.Button
    $btnOpenRoot.Text = "Open Root Folder"
    $btnOpenRoot.Location = New-Object System.Drawing.Point($installColX[1], $installRowY[0])
    $btnOpenRoot.Size = New-Object System.Drawing.Size($installBtnW, $installBtnH)
    $btnOpenRoot.FlatStyle = 'Flat'
    $btnOpenRoot.FlatAppearance.BorderSize = 0
    $btnOpenRoot.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $btnOpenRoot.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $btnOpenRoot.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnOpenRoot.Cursor = 'Hand'
    $btnOpenRoot.Add_Click({
        $r = "$($script:config.RootDirectory)"
        if (Test-Path $r) { Start-Process $r }
        else { [System.Windows.Forms.MessageBox]::Show("Root folder not found: $r", "Settings", "OK", "Warning") }
    })
    $gInstall.Controls.Add($btnOpenRoot)

    $btnOpenScripts = New-Object System.Windows.Forms.Button
    $btnOpenScripts.Text = "Open Scripts Folder"
    $btnOpenScripts.Location = New-Object System.Drawing.Point($installColX[2], $installRowY[0])
    $btnOpenScripts.Size = New-Object System.Drawing.Size($installBtnW, $installBtnH)
    $btnOpenScripts.FlatStyle = 'Flat'
    $btnOpenScripts.FlatAppearance.BorderSize = 0
    $btnOpenScripts.BackColor = [System.Drawing.Color]::FromArgb(189,195,199)
    $btnOpenScripts.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $btnOpenScripts.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnOpenScripts.Cursor = 'Hand'
    $btnOpenScripts.Add_Click({
        if (Test-Path $PSScriptRoot) { Start-Process $PSScriptRoot }
    })
    $gInstall.Controls.Add($btnOpenScripts)

    $btnPartsVolumes = New-Object System.Windows.Forms.Button
    $btnPartsVolumes.Text = "Regenerate Parts Volumes List"
    $btnPartsVolumes.Location = New-Object System.Drawing.Point($installColX[0], $installRowY[1])
    $btnPartsVolumes.Size = New-Object System.Drawing.Size($installBtnW, $installBtnH)
    $btnPartsVolumes.FlatStyle = 'Flat'
    $btnPartsVolumes.FlatAppearance.BorderSize = 0
    $btnPartsVolumes.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $btnPartsVolumes.ForeColor = [System.Drawing.Color]::White
    $btnPartsVolumes.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnPartsVolumes.Cursor = 'Hand'
    $btnPartsVolumes.Add_Click({ [void](Show-PartsVolumesWizard) })
    $gInstall.Controls.Add($btnPartsVolumes)

    $btnSitesWizard = New-Object System.Windows.Forms.Button
    $btnSitesWizard.Text = "Regenerate Sites List"
    $btnSitesWizard.Location = New-Object System.Drawing.Point($installColX[1], $installRowY[1])
    $btnSitesWizard.Size = New-Object System.Drawing.Size($installBtnW, $installBtnH)
    $btnSitesWizard.FlatStyle = 'Flat'
    $btnSitesWizard.FlatAppearance.BorderSize = 0
    $btnSitesWizard.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $btnSitesWizard.ForeColor = [System.Drawing.Color]::White
    $btnSitesWizard.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnSitesWizard.Cursor = 'Hand'
    $btnSitesWizard.Add_Click({ [void](Show-SitesWizard) })
    $gInstall.Controls.Add($btnSitesWizard)

    $btnFigureConvert = New-Object System.Windows.Forms.Button
    $btnFigureConvert.Text = "Convert Figure HTML -> CSV"
    $btnFigureConvert.Location = New-Object System.Drawing.Point($installColX[2], $installRowY[1])
    $btnFigureConvert.Size = New-Object System.Drawing.Size($installBtnW, $installBtnH)
    $btnFigureConvert.FlatStyle = 'Flat'
    $btnFigureConvert.FlatAppearance.BorderSize = 0
    $btnFigureConvert.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $btnFigureConvert.ForeColor = [System.Drawing.Color]::White
    $btnFigureConvert.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $btnFigureConvert.Cursor = 'Hand'
    $btnFigureConvert.Add_Click({ Show-FigureConvertDialog })
    $gInstall.Controls.Add($btnFigureConvert)

    # --- Store control references ---
    $script:wtSettings = @{
        TechNameBox  = $techNameBox
        EmailBox     = $emailBox
        EdacUrlBox   = $edacUrlBox
        ThresholdBox = $thresholdBox
        ThemeBox     = $themeBox
        EmarsOriginBox  = $emarsOriginBox
        EmarsUserBox    = $emarsUserBox
        EmarsSiteBox    = $emarsSiteBox
        EmarsSubsiteBox = $emarsSubsiteBox
        EmarsFacBox     = $emarsFacBox
        DayLenBox    = $dayLenBox
        LunchBox     = $lunchBox
        WashupBox    = $washupBox
        StartupBox   = $startupBox
        Break1Box    = $break1Box
        Break2Box    = $break2Box
        EndWashBox   = $endWashBox
        PaperBox     = $paperBox
        TargetBox    = $targetBox
    }

    # Wire auto-recompute on any budget input.
    foreach ($box in @($dayLenBox, $lunchBox, $washupBox, $startupBox,
                       $break1Box, $break2Box, $endWashBox, $paperBox)) {
        $box.Add_ValueChanged({ Update-WorkTargetDisplay })
    }

    # Capture script state + functions as locals BEFORE creating the closure.
    # (.GetNewClosure() gets an empty $script: scope in PS 5.1 — the file's
    #  own comment near Initialize-ResponsiveLayout explains this.)
    $wt          = $script:wtSettings
    $getUsersFn  = Get-Command -Name Get-EmarsUserList -CommandType Function
    $logFn       = Get-Command -Name Write-Log        -CommandType Function
    $cfgForUsers = $script:config

    $refreshEmarsUsers = {
        try {
            $box = $wt.EmarsUserBox
            $keepText = "$($box.Text)".Trim()
            $box.Items.Clear()
            $site = "$($wt.EmarsSiteBox.Text)".Trim()
            if (-not [string]::IsNullOrWhiteSpace($site)) {
                $list = @(& $getUsersFn -SiteId $site)
                foreach ($u in $list) {
                    [void]$box.Items.Add("$($u.UserId)  —  $($u.Name)")
                }
                & $logFn "refreshEmarsUsers: site='$site', loaded $($list.Count) user(s)"
            }

            if ([string]::IsNullOrWhiteSpace($keepText)) {
                $src = if ($global:PMConfig) { $global:PMConfig } else { $cfgForUsers }
                if ($src) { $keepText = "$($src.WorkTracking.EmarsUser)".Trim() }
            }
            if (-not [string]::IsNullOrWhiteSpace($keepText)) {
                $matched = $false
                for ($i = 0; $i -lt $box.Items.Count; $i++) {
                    if ("$($box.Items[$i])".StartsWith("$keepText ")) {
                        $box.SelectedIndex = $i; $matched = $true; break
                    }
                }
                if (-not $matched) { $box.Text = $keepText }
            }
        } catch {
            & $logFn "Get-EmarsUserList failed: $($_.Exception.Message)"
        }
    }.GetNewClosure()

    # --- Initial load ---
    Load-WtSettingsValues

    # Attach the user-list refresh at setup time.
    $emarsSiteBox.Add_TextChanged($refreshEmarsUsers)
    & $refreshEmarsUsers

    # --- Save handler ---
    $saveBtn.Add_Click({
        try {
            $c   = $script:wtSettings
            $cfg = $script:config
			$global:PMConfig = $script:config
            if (-not $cfg.WorkTracking) { throw "WorkTracking section missing from config." }

            $techName  = "$($c.TechNameBox.Text)".Trim()
            $email     = "$($c.EmailBox.Text)".Trim()
            $edacUrl   = "$($c.EdacUrlBox.Text)".Trim()
            $threshold = [int]$c.ThresholdBox.Value

            $emarsOrigin  = "$($c.EmarsOriginBox.Text)".Trim()
			# Combo can carry "USERID  —  Full Name" (from list selection) or
			# just "USERID" (typed).  Split off the display suffix either way.
			$emarsUserRaw = "$($c.EmarsUserBox.Text)".Trim()
			$emarsUser    = ($emarsUserRaw -split '\s+—\s+', 2)[0].Trim()
			if ([string]::IsNullOrWhiteSpace($emarsUser)) { $emarsUser = $emarsUserRaw }
            $emarsSite    = "$($c.EmarsSiteBox.Text)".Trim()
            $emarsSubsite = "$($c.EmarsSubsiteBox.Text)".Trim()
            $emarsFac     = "$($c.EmarsFacBox.Text)".Trim()

            Write-Log "Save: path='$script:configPath' techName='$techName' email='$email'"

            $cfg.WorkTracking.TechnicianName             = $techName
            $cfg.SupervisorEmail                         = $email
            $cfg.WorkTracking.eDacUrl                    = $edacUrl
            $cfg.WorkTracking.ReactiveToWorkOrderMinutes = $threshold
            $cfg.WorkTracking.EmarsOrigin                = $emarsOrigin
            $cfg.WorkTracking.EmarsUser                  = $emarsUser
            $cfg.WorkTracking.EmarsSite                  = $emarsSite
            $cfg.WorkTracking.EmarsSubsite               = $emarsSubsite
            $cfg.WorkTracking.EmarsFacId                 = $emarsFac
            $cfg.UiTheme                                 = "$script:theme"

            $cfg.WorkTracking.WorkBudget.DayLengthHours        = [double]$c.DayLenBox.Value
            $cfg.WorkTracking.WorkBudget.LunchMinutes          = [int]$c.LunchBox.Value
            $cfg.WorkTracking.WorkBudget.WashupMinutes         = [int]$c.WashupBox.Value
            $cfg.WorkTracking.WorkBudget.StartupMinutes        = [int]$c.StartupBox.Value
            $cfg.WorkTracking.WorkBudget.PaidBreaksMinutes     = @([int]$c.Break1Box.Value, [int]$c.Break2Box.Value)
            $cfg.WorkTracking.WorkBudget.EndOfDayWashupMinutes = [int]$c.EndWashBox.Value
            $cfg.WorkTracking.WorkBudget.PaperworkMinutes      = [int]$c.PaperBox.Value
            $cfg.WorkTracking.WorkBudget.WorkTargetHours       = [double]$c.TargetBox.Value

            $json = $cfg | ConvertTo-Json -Depth 12
            Save-PmConfig -Cfg $cfg
            $script:config = $cfg

            Write-Log "Save: wrote $($json.Length) chars to $script:configPath"

            [System.Windows.Forms.MessageBox]::Show("Settings saved.", "Settings", "OK", "Information")
        } catch {
            Write-Log "Error saving settings: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show("Error saving settings: $($_.Exception.Message)", "Error", "OK", "Error")
        }
    })

    # --- Reload handler ---
    $reloadBtn.Add_Click({
        try {
            Write-Log "Reload: path='$script:configPath' exists=$(Test-Path $script:configPath)"

            if (-not (Test-Path $script:configPath)) {
                throw "Config file not found at $script:configPath"
            }

            $raw = Get-Content -Path $script:configPath -Raw -Encoding UTF8
            Write-Log "Reload: read $($raw.Length) chars"

            $fresh = $raw | ConvertFrom-Json
            $script:config = $fresh
			$global:PMConfig = $script:config

            $techRead = "$($script:config.WorkTracking.TechnicianName)"
            Write-Log "Reload: parsed techName='$techRead'"

            Load-WtSettingsValues
            & $refreshEmarsUsers
            Write-Log "Reload: UI updated"
            [System.Windows.Forms.MessageBox]::Show("Settings reloaded.", "Settings", "OK", "Information")
        } catch {
            Write-Log "Error reloading settings: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show("Error reloading settings: $($_.Exception.Message)", "Error", "OK", "Error")
        }
    })

    Write-Log "Settings tab setup completed."
}

# Function to set up the Search tab with enhanced debugging
function Setup-SearchTab {
    param($parentTab, $config)

    Write-Log "Setting up Search tab..."

    $searchPanel = New-Object System.Windows.Forms.Panel
    $searchPanel.Dock = 'Fill'
    $searchPanel.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $searchPanel.Padding = New-Object System.Windows.Forms.Padding(12)
    $searchPanel.AutoScroll = $true   # search fields scroll when the window is tiny
    $parentTab.Controls.Add($searchPanel)

    # ---- Bottom bar (Dock=Bottom) ----
    $bottomBar = New-Object System.Windows.Forms.FlowLayoutPanel
    $bottomBar.Dock = 'Bottom'
    $bottomBar.Height = 52
    $bottomBar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $bottomBar.WrapContents = $false
    $bottomBar.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $bottomBar.BackColor = [System.Drawing.Color]::Transparent
    $searchPanel.Controls.Add($bottomBar)

    # ---- Top search controls (Dock=Top) ----
    $topPanel = New-Object System.Windows.Forms.Panel
    $topPanel.Dock = 'Top'
    $topPanel.Height = 130
    $topPanel.BackColor = [System.Drawing.Color]::White
    $topPanel.Padding = New-Object System.Windows.Forms.Padding(10)
    $searchPanel.Controls.Add($topPanel)

    # NSN
    $labelNSN = New-Object System.Windows.Forms.Label
    $labelNSN.Text = "NSN:"
    $labelNSN.Location = New-Object System.Drawing.Point(15, 18)
    $labelNSN.Size = New-Object System.Drawing.Size(90, 22)
    $labelNSN.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $labelNSN.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $topPanel.Controls.Add($labelNSN)

    $script:textBoxNSN = New-Object System.Windows.Forms.TextBox
    $script:textBoxNSN.Location = New-Object System.Drawing.Point(110, 15)
    $script:textBoxNSN.Size = New-Object System.Drawing.Size(250, 25)
    $script:textBoxNSN.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $topPanel.Controls.Add($script:textBoxNSN)

    # OEM
    $labelOEM = New-Object System.Windows.Forms.Label
    $labelOEM.Text = "OEM:"
    $labelOEM.Location = New-Object System.Drawing.Point(15, 52)
    $labelOEM.Size = New-Object System.Drawing.Size(90, 22)
    $labelOEM.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $labelOEM.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $topPanel.Controls.Add($labelOEM)

    $script:textBoxOEM = New-Object System.Windows.Forms.TextBox
    $script:textBoxOEM.Location = New-Object System.Drawing.Point(110, 49)
    $script:textBoxOEM.Size = New-Object System.Drawing.Size(250, 25)
    $script:textBoxOEM.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $topPanel.Controls.Add($script:textBoxOEM)

    # Description
    $labelDescription = New-Object System.Windows.Forms.Label
    $labelDescription.Text = "Description:"
    $labelDescription.Location = New-Object System.Drawing.Point(15, 86)
    $labelDescription.Size = New-Object System.Drawing.Size(90, 22)
    $labelDescription.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $labelDescription.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $topPanel.Controls.Add($labelDescription)

    $script:textBoxDescription = New-Object System.Windows.Forms.TextBox
    $script:textBoxDescription.Location = New-Object System.Drawing.Point(110, 83)
    $script:textBoxDescription.Size = New-Object System.Drawing.Size(250, 25)
    $script:textBoxDescription.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $topPanel.Controls.Add($script:textBoxDescription)
	
	# --- Book dropdown ---
	$labelBook = New-Object System.Windows.Forms.Label
	$labelBook.Text = "Book:"
	$labelBook.Location = New-Object System.Drawing.Point(520, 18)
	$labelBook.Size = New-Object System.Drawing.Size(60, 22)
	$labelBook.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
	$labelBook.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
	$topPanel.Controls.Add($labelBook)

	$script:comboBook = New-Object System.Windows.Forms.ComboBox
	$script:comboBook.Location = New-Object System.Drawing.Point(590, 15)
	$script:comboBook.Size = New-Object System.Drawing.Size(190, 25)
	$script:comboBook.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
	$script:comboBook.Font = New-Object System.Drawing.Font("Segoe UI", 9)
	[void]$script:comboBook.Items.Add('(All Books)')
	foreach ($b in (Get-SearchableBooks)) { [void]$script:comboBook.Items.Add($b) }
	$topPanel.Controls.Add($script:comboBook)

	# --- Section dropdown ---
	$labelSection = New-Object System.Windows.Forms.Label
	$labelSection.Text = "Section:"
	$labelSection.Location = New-Object System.Drawing.Point(520, 52)
	$labelSection.Size = New-Object System.Drawing.Size(60, 22)
	$labelSection.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
	$labelSection.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
	$topPanel.Controls.Add($labelSection)

	$script:comboSection = New-Object System.Windows.Forms.ComboBox
	$script:comboSection.Location = New-Object System.Drawing.Point(590, 49)
	$script:comboSection.Size = New-Object System.Drawing.Size(190, 25)
	$script:comboSection.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
	$script:comboSection.Font = New-Object System.Drawing.Font("Segoe UI", 9)
	[void]$script:comboSection.Items.Add('(All Sections)')
	$topPanel.Controls.Add($script:comboSection)

	$script:searchSectionKeyMap = @{}

	# Populate sections on book change.
	$script:comboBook.Add_SelectedIndexChanged({
		$script:comboSection.Items.Clear()
		[void]$script:comboSection.Items.Add('(All Sections)')
		$script:comboSection.SelectedIndex = 0
		$script:searchSectionKeyMap = @{}
		$bookName = "$($script:comboBook.SelectedItem)"
		if ([string]::IsNullOrWhiteSpace($bookName) -or $bookName -eq '(All Books)') { return }
		foreach ($sec in (Get-SectionsForBook -BookName $bookName)) {
			[void]$script:comboSection.Items.Add($sec.Display)
			$script:searchSectionKeyMap[$sec.Display] = $sec.Key
		}
	})

	# Default to (All Books) / (All Sections) so search works immediately.
	$script:comboBook.SelectedIndex = 0
	$script:comboSection.SelectedIndex = 0


	

    # Search button
    $searchButton = New-Object System.Windows.Forms.Button
    $searchButton.Text = "Search"
    $searchButton.Location = New-Object System.Drawing.Point(380, 47)
    $searchButton.Size = New-Object System.Drawing.Size(120, 36)
    $searchButton.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $searchButton.ForeColor = [System.Drawing.Color]::White
    $searchButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $searchButton.FlatAppearance.BorderSize = 0
    $searchButton.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $searchButton.Cursor = [System.Windows.Forms.Cursors]::Hand
    $topPanel.Controls.Add($searchButton)

    # Depth: out-of-stock rows are hidden by default in the old code; the new
    # search shows them (greyed) unless this box is cleared.
    $script:chkShowZeroQty = New-Object System.Windows.Forms.CheckBox
    $script:chkShowZeroQty.Text = 'Show 0-qty parts'
    $script:chkShowZeroQty.Location = New-Object System.Drawing.Point(380, 90)
    $script:chkShowZeroQty.Size = New-Object System.Drawing.Size(150, 22)
    $script:chkShowZeroQty.Checked = $true
    $script:chkShowZeroQty.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $script:chkShowZeroQty.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $topPanel.Controls.Add($script:chkShowZeroQty)

    # Flattening: counts + timing feedback for every search.
    $script:searchStatusLabel = New-Object System.Windows.Forms.Label
    $script:searchStatusLabel.Location = New-Object System.Drawing.Point(15, 112)
    $script:searchStatusLabel.Size = New-Object System.Drawing.Size(760, 18)
    $script:searchStatusLabel.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $script:searchStatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(90,100,115)
    $script:searchStatusLabel.Text = 'Ready — press Enter in any box to search, double-click a result to open it.'
    $topPanel.Controls.Add($script:searchStatusLabel)
	
	$updateSearchEnabled = {
	$searchButton.Enabled = $true
	}.GetNewClosure()

	$script:comboBook.Add_SelectedIndexChanged($updateSearchEnabled)
	$script:comboSection.Add_SelectedIndexChanged($updateSearchEnabled)

	# Pre-select first book so the tab is usable as soon as it opens.
	if ($script:comboBook.Items.Count -gt 0) {
		$script:comboBook.SelectedIndex = 0
	}
	$searchButton.Enabled = ($script:comboBook.SelectedIndex -ge 0 -and $script:comboSection.SelectedIndex -ge 0)

    # Tooltips
    $tooltip = New-Object System.Windows.Forms.ToolTip
    $tooltip.SetToolTip($script:textBoxNSN, "Use * as a wildcard. E.g., 1234*567")
    $tooltip.SetToolTip($script:textBoxOEM, "Use * as a wildcard. E.g., ABC*123")
    $tooltip.SetToolTip($script:textBoxDescription, "Use * as a wildcard in your description search.")

    # ---- Middle: 3 stacked list views via TableLayoutPanel (Dock=Fill) ----
    $listContainer = New-Object System.Windows.Forms.TableLayoutPanel
    $listContainer.Dock = 'Fill'
    $listContainer.ColumnCount = 1
    $listContainer.RowCount = 3
    $listContainer.Padding = New-Object System.Windows.Forms.Padding(0, 10, 0, 10)
    $listContainer.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 33.0))) | Out-Null
    $listContainer.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 33.0))) | Out-Null
    $listContainer.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 34.0))) | Out-Null
    $searchPanel.Controls.Add($listContainer)
    $listContainer.BringToFront()

    # Availability
    $availPanel = New-Object System.Windows.Forms.Panel
    $availPanel.Dock = 'Fill'
    $availPanel.Padding = New-Object System.Windows.Forms.Padding(0, 0, 0, 6)

    $labelAvailability = New-Object System.Windows.Forms.Label
    $labelAvailability.Text = "Availability"
    $labelAvailability.Dock = 'Top'
    $labelAvailability.Height = 22
    $labelAvailability.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $labelAvailability.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $availPanel.Controls.Add($labelAvailability)
    $script:lblAvailability = $labelAvailability

    $script:listViewAvailability = New-Object System.Windows.Forms.ListView
    $script:listViewAvailability.Dock = 'Fill'
    $script:listViewAvailability.CheckBoxes = $true
    $script:listViewAvailability.Columns.Add("Part (NSN)", 110)          | Out-Null
    $script:listViewAvailability.Columns.Add("Description", 220)         | Out-Null
    $script:listViewAvailability.Columns.Add("QTY", 55)                  | Out-Null
    $script:listViewAvailability.Columns.Add("13 Period Usage", 110)     | Out-Null
    $script:listViewAvailability.Columns.Add("Location", 110)            | Out-Null
    $script:listViewAvailability.Columns.Add("OEM 1", 110)               | Out-Null
    $script:listViewAvailability.Columns.Add("OEM 2", 110)               | Out-Null
    $script:listViewAvailability.Columns.Add("OEM 3", 110)               | Out-Null
    $script:listViewAvailability.Columns.Add("Changed Part (NSN)", 130)  | Out-Null
    Set-ListViewStyle -ListView $script:listViewAvailability
    $availPanel.Controls.Add($script:listViewAvailability)
    $script:listViewAvailability.BringToFront()
    $listContainer.Controls.Add($availPanel, 0, 0)

    # Same Day
    $sameDayPanel = New-Object System.Windows.Forms.Panel
    $sameDayPanel.Dock = 'Fill'
    $sameDayPanel.Padding = New-Object System.Windows.Forms.Padding(0, 0, 0, 6)

    $labelSameDayAvailability = New-Object System.Windows.Forms.Label
    $labelSameDayAvailability.Text = "Same Day Parts Availability"
    $labelSameDayAvailability.Dock = 'Top'
    $labelSameDayAvailability.Height = 22
    $labelSameDayAvailability.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $labelSameDayAvailability.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $sameDayPanel.Controls.Add($labelSameDayAvailability)
    $script:lblSameDay = $labelSameDayAvailability

    $script:listViewSameDayAvailability = New-Object System.Windows.Forms.ListView
    $script:listViewSameDayAvailability.Dock = 'Fill'
    $script:listViewSameDayAvailability.CheckBoxes = $true
    $script:listViewSameDayAvailability.Columns.Add("Part (NSN)", 110)          | Out-Null
    $script:listViewSameDayAvailability.Columns.Add("Description", 220)         | Out-Null
    $script:listViewSameDayAvailability.Columns.Add("QTY", 55)                  | Out-Null
    $script:listViewSameDayAvailability.Columns.Add("13 Period Usage", 110)     | Out-Null
    $script:listViewSameDayAvailability.Columns.Add("Location", 110)            | Out-Null
    $script:listViewSameDayAvailability.Columns.Add("OEM 1", 110)               | Out-Null
    $script:listViewSameDayAvailability.Columns.Add("OEM 2", 110)               | Out-Null
    $script:listViewSameDayAvailability.Columns.Add("OEM 3", 110)               | Out-Null
    $script:listViewSameDayAvailability.Columns.Add("Site Name", 130)           | Out-Null
    Set-ListViewStyle -ListView $script:listViewSameDayAvailability
    $sameDayPanel.Controls.Add($script:listViewSameDayAvailability)
    $script:listViewSameDayAvailability.BringToFront()
    $listContainer.Controls.Add($sameDayPanel, 0, 1)

    # Cross Reference
    $crossRefPanel = New-Object System.Windows.Forms.Panel
    $crossRefPanel.Dock = 'Fill'
    $crossRefPanel.Padding = New-Object System.Windows.Forms.Padding(0, 0, 0, 6)

    $labelCrossRef = New-Object System.Windows.Forms.Label
    $labelCrossRef.Text = "Cross Reference"
    $labelCrossRef.Dock = 'Top'
    $labelCrossRef.Height = 22
    $labelCrossRef.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $labelCrossRef.ForeColor = [System.Drawing.Color]::FromArgb(44,62,80)
    $crossRefPanel.Controls.Add($labelCrossRef)
    $script:lblCrossRef = $labelCrossRef

    $script:listViewCrossRef = New-Object System.Windows.Forms.ListView
    $script:listViewCrossRef.Dock = 'Fill'
    $script:listViewCrossRef.CheckBoxes = $true
    $script:listViewCrossRef.Columns.Add("Handbook", 110)         | Out-Null
    $script:listViewCrossRef.Columns.Add("Section Name", 160)     | Out-Null
    $script:listViewCrossRef.Columns.Add("NO.", 50)               | Out-Null
    $script:listViewCrossRef.Columns.Add("PART DESCRIPTION", 220) | Out-Null
    $script:listViewCrossRef.Columns.Add("REF.", 100)             | Out-Null
    $script:listViewCrossRef.Columns.Add("STOCK NO.", 110)        | Out-Null
    $script:listViewCrossRef.Columns.Add("PART NO.", 110)         | Out-Null
    $script:listViewCrossRef.Columns.Add("CAGE", 60)              | Out-Null
    $script:listViewCrossRef.Columns.Add("Location", 110)         | Out-Null
    $script:listViewCrossRef.Columns.Add("QTY", 55)               | Out-Null
    Set-ListViewStyle -ListView $script:listViewCrossRef
    $crossRefPanel.Controls.Add($script:listViewCrossRef)
    $script:listViewCrossRef.BringToFront()
    $listContainer.Controls.Add($crossRefPanel, 0, 2)

    # Flattened hop: a stock row -> the handbook figures that use that part.
    $openWhereUsed = {
        param($lv)
        if (-not $lv -or $lv.SelectedItems.Count -eq 0) { return }
        $r = $lv.SelectedItems[0].Tag
        if ($null -eq $r) { return }
        try {
            $usage = @(Find-PmPartsFigureUsage -PartNumber "$($r.PartNumber)" -OemNumber "$($r.OEM1)" -Description "$($r.Description)")
            if ($usage.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("No handbook rows found for '$($r.PartNumber)'.", "Where used", "OK", "Information")
                return
            }
            if ($usage.Count -eq 1) {
                Open-PmBookFigure -BookName $usage[0].Book -FigureRef $usage[0].Figure -No $usage[0].No | Out-Null
                return
            }
            $labels = @($usage | ForEach-Object { "$($_.Book) — $($_.Figure) (NO. $($_.No), loc $($_.Location))" })
            $pick = Show-PmFigurePicker -Title "Where used: $($r.PartNumber)" -Figures $labels
            if ($pick) {
                $i = [array]::IndexOf($labels, "$(@($pick)[0])")
                if ($i -ge 0) { Open-PmBookFigure -BookName $usage[$i].Book -FigureRef $usage[$i].Figure -No $usage[$i].No | Out-Null }
            }
        } catch { Write-Log "Where-used failed: $($_.Exception.Message)" }
    }

    # ---- Right-click context menus for the three result lists ----
    Add-PmListViewContextMenu -ListView $script:listViewAvailability -Items @(
        @{ Text = 'Where used (figures)…'; Script = { param($Lv) & $openWhereUsed $Lv }.GetNewClosure() },
        @{ Text = '-' },
        @{ Text = 'Copy Part (NSN)';   Column = 0; Copy = $true },
        @{ Text = 'Copy Description';  Column = 1; Copy = $true },
        @{ Text = 'Copy OEM 1';        Column = 5; Copy = $true }
    )
    Add-PmListViewContextMenu -ListView $script:listViewSameDayAvailability -Items @(
        @{ Text = 'Where used (figures)…'; Script = { param($Lv) & $openWhereUsed $Lv }.GetNewClosure() },
        @{ Text = '-' },
        @{ Text = 'Copy Part (NSN)';   Column = 0; Copy = $true },
        @{ Text = 'Copy Description';  Column = 1; Copy = $true },
        @{ Text = 'Copy Site Name';    Column = 8; Copy = $true }
    )
    Add-PmListViewContextMenu -ListView $script:listViewCrossRef -Items @(
        @{ Text = 'Copy STOCK NO.';    Column = 5; Copy = $true },
        @{ Text = 'Copy PART NO.';     Column = 6; Copy = $true },
        @{ Text = 'Copy Description';  Column = 3; Copy = $true },
        @{ Text = '-' },
        @{ Text = 'Open Figure (this row)'; Script = {
            param($Lv)
            if ($Lv.SelectedItems.Count -gt 0) { Open-PmFigureForCrossRefRow -Item $Lv.SelectedItems[0] }
        } }
    )

    # ---- Bottom buttons ----
    $script:openFiguresButton = New-Object System.Windows.Forms.Button
    $script:openFiguresButton.Text = "Open Figures"
    $script:openFiguresButton.Size = New-Object System.Drawing.Size(140, 36)
    $script:openFiguresButton.BackColor = [System.Drawing.Color]::FromArgb(52,152,219)
    $script:openFiguresButton.ForeColor = [System.Drawing.Color]::White
    $script:openFiguresButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $script:openFiguresButton.FlatAppearance.BorderSize = 0
    $script:openFiguresButton.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $script:openFiguresButton.Cursor = [System.Windows.Forms.Cursors]::Hand
    $script:openFiguresButton.Margin = New-Object System.Windows.Forms.Padding(0,0,8,0)
    $bottomBar.Controls.Add($script:openFiguresButton)

    $script:takePartOutButton = New-Object System.Windows.Forms.Button
    $script:takePartOutButton.Text = "Take Part(s) Out"
    $script:takePartOutButton.Size = New-Object System.Drawing.Size(140, 36)
    $script:takePartOutButton.BackColor = [System.Drawing.Color]::FromArgb(39,174,96)
    $script:takePartOutButton.ForeColor = [System.Drawing.Color]::White
    $script:takePartOutButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $script:takePartOutButton.FlatAppearance.BorderSize = 0
    $script:takePartOutButton.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $script:takePartOutButton.Cursor = [System.Windows.Forms.Cursors]::Hand
    $script:takePartOutButton.Enabled = $false
    $bottomBar.Controls.Add($script:takePartOutButton)

    # ---------- Event handlers ----------
    $takePartOutButton = $script:takePartOutButton
    $openFiguresButton = $script:openFiguresButton

    $takePartOutButton.Add_Click({
        $selectedParts = $script:listViewAvailability.CheckedItems + $script:listViewSameDayAvailability.CheckedItems | ForEach-Object { $_.SubItems[0].Text }
        if ($selectedParts) {
            Write-Log "Selected parts to take out: $($selectedParts -join ', ')"
            [System.Windows.Forms.MessageBox]::Show("Selected parts to take out: $($selectedParts -join ', ')", "Parts Selected", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        } else {
            Write-Log "No parts selected to take out."
            [System.Windows.Forms.MessageBox]::Show("No parts selected to take out.", "Information", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        }
    })

    $openFiguresButton.Add_Click({
        $checkedItems = $script:listViewCrossRef.CheckedItems
        if ($checkedItems.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("Please select at least one item to open figures.", "Information", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            return
        }

        # Group checked rows by figure so a figure referenced from multiple
        # rows opens once, with every matching "NO." highlighted.
        # CrossRef ListView columns:
        #   [0] Handbook  [1] Section Name  [2] NO.  [3] PART DESCRIPTION
        #   [4] REF.  [5] STOCK NO.  [6] PART NO.  [7] CAGE  [8] Location  [9] QTY
        $byFigure = @{}
        foreach ($item in $checkedItems) {
            $handbook = $item.SubItems[0].Text
            $no       = $item.SubItems[2].Text     # NO. — identifies the row inside the figure
            $ref      = $item.SubItems[4].Text     # REF. — ".csv" already stripped by search

            if ([string]::IsNullOrWhiteSpace($handbook) -or [string]::IsNullOrWhiteSpace($ref)) { continue }

            $key = "$handbook|$ref"
            if (-not $byFigure.ContainsKey($key)) {
                $byFigure[$key] = [PSCustomObject]@{
                    Handbook = $handbook
                    Figure   = $ref
                    Items    = New-Object System.Collections.ArrayList
                }
            }
            if (-not [string]::IsNullOrWhiteSpace($no)) {
                [void]$byFigure[$key].Items.Add($no)
            }
        }

        if ($byFigure.Count -eq 0) { return }

        # One shared implementation for every figure view: Open-PmBookFigure
        # handles book-folder resolution, the patched page (zoom, LOCATION/QTY,
        # clickable numbers, figure links), the title and the in-app viewer.
        $cfgS = if ($script:config) { $script:config } else { $config }
        foreach ($entry in $byFigure.Values) {
            $bookProp = if ($cfgS -and $cfgS.Books) { $cfgS.Books.PSObject.Properties[$entry.Handbook] } else { $null }
            $volumesCsvPath = if ($bookProp) { $bookProp.Value.VolumesToUrlCsvPath } else { '' }
            $bookDir = Get-PmBookDirectory -BookName $entry.Handbook -VolumesToUrlCsvPath $volumesCsvPath -PartsBooksDirectory "$($cfgS.PartsBooksDirectory)"
            Open-PmBookFigure -BookName $entry.Handbook -BookDir $bookDir -FigureRef $entry.Figure -No @($entry.Items) | Out-Null
            Write-Log "Opened figure from Search: $($entry.Handbook) / $($entry.Figure) (items: $($entry.Items -join ','))"
        }
    })

    $script:listViewAvailability.Add_ItemChecked({
        $script:takePartOutButton.Enabled = ($script:listViewAvailability.CheckedItems.Count -gt 0 -or $script:listViewSameDayAvailability.CheckedItems.Count -gt 0)
    })

    $script:listViewSameDayAvailability.Add_ItemChecked({
        $script:takePartOutButton.Enabled = ($script:listViewAvailability.CheckedItems.Count -gt 0 -or $script:listViewSameDayAvailability.CheckedItems.Count -gt 0)
    })

    $script:listViewCrossRef.Add_ItemChecked({
        $script:openFiguresButton.Enabled = ($script:listViewCrossRef.CheckedItems.Count -gt 0)
    })

    # ---------------- Search logic ----------------
    $searchButton.Add_Click({
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $nsnSearch         = $script:textBoxNSN.Text.Trim()
        $oemSearch         = $script:textBoxOEM.Text.Trim()
        $descriptionSearch = $script:textBoxDescription.Text.Trim()

        $selectedBookName       = "$($script:comboBook.SelectedItem)".Trim()
        $selectedSectionDisplay = "$($script:comboSection.SelectedItem)".Trim()
        $selectedSectionKey     = $script:searchSectionKeyMap[$selectedSectionDisplay]
        $bookFilter = if ([string]::IsNullOrWhiteSpace($selectedBookName) -or $selectedBookName -eq '(All Books)') { '' } else { $selectedBookName }
        $secFilter  = if ([string]::IsNullOrWhiteSpace($selectedSectionKey)) { '' } else { $selectedSectionKey }
        $includeZero = ($null -ne $script:chkShowZeroQty -and $script:chkShowZeroQty.Checked)

        Write-Log "Search: nsn='$nsnSearch' oem='$oemSearch' desc='$descriptionSearch' book='$bookFilter' section='$secFilter' includeZero=$includeZero"

        $all = @()
        try {
            $all = @(Search-Parts -NSN $nsnSearch -Oem $oemSearch -Description $descriptionSearch `
                                  -BookFilter $bookFilter -SectionFilter $secFilter `
                                  -IncludeOutOfStock:$includeZero)
        } catch {
            Write-Log "Search failed: $($_.Exception.Message)"
            if ($script:searchStatusLabel) { $script:searchStatusLabel.Text = "Search failed: $($_.Exception.Message)" }
            return
        }

        $availRows   = @($all | Where-Object { $_.Kind -eq 'Availability' })
        $sameDayRows = @($all | Where-Object { $_.Kind -eq 'SameDay' })
        $crossRows   = @($all | Where-Object { $_.Kind -eq 'CrossRef' })

        # ---- Availability ----
        $script:listViewAvailability.BeginUpdate()
        try {
            $script:listViewAvailability.Items.Clear()
            $added = 0
            foreach ($r in $availRows) {
                if ($added -ge 3000) { break }
                $item = New-Object System.Windows.Forms.ListViewItem("$($r.PartNumber)")
                $item.SubItems.Add("$($r.Description)") | Out-Null
                $item.SubItems.Add("$($r.Quantity)")    | Out-Null
                $item.SubItems.Add("$($r.Usage)")       | Out-Null
                $item.SubItems.Add("$($r.Location)")    | Out-Null
                $item.SubItems.Add("$($r.OEM1)")        | Out-Null
                $item.SubItems.Add("$($r.OEM2)")        | Out-Null
                $item.SubItems.Add("$($r.OEM3)")        | Out-Null
                $item.SubItems.Add("$($r.ChangedPart)") | Out-Null
                $item.Tag = $r
                if (-not $r.InStock) { $item.ForeColor = [System.Drawing.Color]::FromArgb(150,150,150) }
                [void]$script:listViewAvailability.Items.Add($item)
                $added++
            }
        } finally { $script:listViewAvailability.EndUpdate() }

        # ---- Same Day ----
        $script:listViewSameDayAvailability.BeginUpdate()
        try {
            $script:listViewSameDayAvailability.Items.Clear()
            $added = 0
            foreach ($r in $sameDayRows) {
                if ($added -ge 3000) { break }
                $item = New-Object System.Windows.Forms.ListViewItem("$($r.PartNumber)")
                $item.SubItems.Add("$($r.Description)") | Out-Null
                $item.SubItems.Add("$($r.Quantity)")    | Out-Null
                $item.SubItems.Add("$($r.Usage)")       | Out-Null
                $item.SubItems.Add("$($r.Location)")    | Out-Null
                $item.SubItems.Add("$($r.OEM1)")        | Out-Null
                $item.SubItems.Add("$($r.OEM2)")        | Out-Null
                $item.SubItems.Add("$($r.OEM3)")        | Out-Null
                $item.SubItems.Add("$($r.SiteName)")    | Out-Null
                $item.Tag = $r
                if (-not $r.InStock) { $item.ForeColor = [System.Drawing.Color]::FromArgb(150,150,150) }
                [void]$script:listViewSameDayAvailability.Items.Add($item)
                $added++
            }
        } finally { $script:listViewSameDayAvailability.EndUpdate() }

        # ---- Cross Reference ----
        $script:listViewCrossRef.BeginUpdate()
        try {
            $script:listViewCrossRef.Items.Clear()
            $added = 0
            foreach ($r in $crossRows) {
                if ($added -ge 2000) { break }
                $item = New-Object System.Windows.Forms.ListViewItem("$($r.Book)")
                $item.SubItems.Add("$($r.'Section Name')")      | Out-Null
                $item.SubItems.Add("$($r.'NO.')")               | Out-Null
                $item.SubItems.Add("$($r.'PART DESCRIPTION')")  | Out-Null
                $item.SubItems.Add("$($r.'REF.')")              | Out-Null
                $item.SubItems.Add("$($r.'STOCK NO.')")         | Out-Null
                $item.SubItems.Add("$($r.'PART NO.')")          | Out-Null
                $item.SubItems.Add("$($r.'CAGE')")              | Out-Null
                $item.SubItems.Add("$($r.Location)")            | Out-Null
                $item.SubItems.Add("$($r.QTY)")                 | Out-Null
                $item.Tag = $r
                [void]$script:listViewCrossRef.Items.Add($item)
                $added++
            }
        } finally { $script:listViewCrossRef.EndUpdate() }

        $script:openFiguresButton.Enabled = ($script:listViewCrossRef.Items.Count -gt 0)
        $script:takePartOutButton.Enabled = ($script:listViewAvailability.Items.Count -gt 0 -or $script:listViewSameDayAvailability.Items.Count -gt 0)

        if ($script:lblAvailability) { $script:lblAvailability.Text = "Availability ($($availRows.Count))" }
        if ($script:lblSameDay)      { $script:lblSameDay.Text      = "Same Day Parts Availability ($($sameDayRows.Count))" }
        if ($script:lblCrossRef)     { $script:lblCrossRef.Text     = "Cross Reference ($($crossRows.Count))" }
        if ($script:searchStatusLabel) {
            $idxNote = if ([PmSearchEngine]::IsReady) { "C# index ($([PmSearchEngine]::RowCount) rows)" } else { 'PS fallback (index warming)' }
            $script:searchStatusLabel.Text = ("{0} result(s) — local {1}, same-day {2}, cross-ref {3} — {4} ms — {5} — {6}" -f `
                $all.Count, $availRows.Count, $sameDayRows.Count, $crossRows.Count, $sw.ElapsedMilliseconds, (Get-Date).ToString('HH:mm:ss'), $idxNote)
        }
        Write-Log "Search complete."
    })

    # Enter in any filter box runs the search (no need to reach for the button).
    $script:searchButton = $searchButton
    foreach ($tb in @($script:textBoxNSN, $script:textBoxOEM, $script:textBoxDescription)) {
        if ($null -ne $tb) {
            $tb.Add_KeyDown({
                param($s, $e)
                if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
                    $e.SuppressKeyPress = $true
                    if ($script:searchButton) { $script:searchButton.PerformClick() }
                }
            }.GetNewClosure())
        }
    }

    # Double-click: cross-ref row -> that figure; stock row -> where used.
    $script:listViewCrossRef.Add_DoubleClick({
        param($s, $e)
        if ($s.SelectedItems.Count -gt 0) { Open-PmFigureForCrossRefRow -Item $s.SelectedItems[0] }
    }.GetNewClosure())
    $script:listViewAvailability.Add_DoubleClick({ param($s, $e) & $openWhereUsed $s }.GetNewClosure())
    $script:listViewSameDayAvailability.Add_DoubleClick({ param($s, $e) & $openWhereUsed $s }.GetNewClosure())
    Write-Log "Search tab setup completed."
}

# Function to get or set the supervisor email
function Get-SupervisorEmail {
    if (-not $config.SupervisorEmail) {
        $emailForm = New-Object System.Windows.Forms.Form
        $emailForm.Text = "Supervisor Email"
        $emailForm.Size = New-Object System.Drawing.Size(300, 150)
        $emailForm.StartPosition = 'CenterScreen'

        $label = New-Object System.Windows.Forms.Label
        $label.Location = New-Object System.Drawing.Point(10,20)
        $label.Size = New-Object System.Drawing.Size(280,20)
        $label.Text = "Please enter the supervisor's email address:"
        $emailForm.Controls.Add($label)

        $textBox = New-Object System.Windows.Forms.TextBox
        $textBox.Location = New-Object System.Drawing.Point(10,50)
        $textBox.Size = New-Object System.Drawing.Size(260,20)
        $emailForm.Controls.Add($textBox)

        $okButton = New-Object System.Windows.Forms.Button
        $okButton.Location = New-Object System.Drawing.Point(100,80)
        $okButton.Size = New-Object System.Drawing.Size(75,23)
        $okButton.Text = "OK"
        $okButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $emailForm.Controls.Add($okButton)

        $emailForm.AcceptButton = $okButton

        $result = $emailForm.ShowDialog()

        if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
            $email = $textBox.Text.Trim()
            if ($email -match "^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$") {
                $config | Add-Member -NotePropertyName SupervisorEmail -NotePropertyValue $email -Force
                Save-PmConfig
                Write-Log "Supervisor email updated to: $email"
                return $email
            } else {
                [System.Windows.Forms.MessageBox]::Show("Invalid email format. Please try again.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
                return Get-SupervisorEmail
            }
        } else {
            return $null
        }
    } else {
        return $config.SupervisorEmail
    }
}

################################################################################
#                     Parts Room and Books Management                          #
################################################################################

# Function to update Parts Books with the latest inventory data
function Update-PartsBooks {
    param(
        [string]$sourceCSVPath
    )

    Write-Log "Starting Parts Books update process..."

    $progressForm = New-Object System.Windows.Forms.Form
    $progressForm.Text = "Updating Parts Books"
    $progressForm.Size = New-Object System.Drawing.Size(400, 150)
    $progressForm.StartPosition = 'CenterScreen'

    $progressLabel = New-Object System.Windows.Forms.Label
    $progressLabel.Location = New-Object System.Drawing.Point(10, 20)
    $progressLabel.Size = New-Object System.Drawing.Size(370, 20)
    $progressLabel.Text = "Loading source data..."
    $progressForm.Controls.Add($progressLabel)

	$progressBar = New-Object ModernProgressBar
	$progressBar.Location = New-Object System.Drawing.Point(10, 50)
	$progressBar.Size = New-Object System.Drawing.Size(370, 26)
	$progressForm.Controls.Add($progressBar)

    $bookLabel = New-Object System.Windows.Forms.Label
    $bookLabel.Location = New-Object System.Drawing.Point(10, 80)
    $bookLabel.Size = New-Object System.Drawing.Size(370, 20)
    $bookLabel.Text = ""
    $progressForm.Controls.Add($bookLabel)

    $progressForm.Show()
    $progressForm.Refresh()

    if (-not (Test-Path $sourceCSVPath)) {
        Write-Log "Error: Source CSV file not found at $sourceCSVPath"
        [System.Windows.Forms.MessageBox]::Show("Source CSV file not found at $sourceCSVPath", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        $progressForm.Close()
        return $false
    }

    $sourceData = Import-Csv -Path $sourceCSVPath

    $nsnDict = @{}
    $oemDict = @{}

    foreach ($part in $sourceData) {
        if (-not [string]::IsNullOrEmpty($part.'Part (NSN)')) {
            $nsnDict[$part.'Part (NSN)'] = $part
        }
        if (-not [string]::IsNullOrEmpty($part.'OEM 1')) {
            $normalizedOEM = Normalize-OEM -oem $part.'OEM 1'
            if (-not [string]::IsNullOrEmpty($normalizedOEM)) { $oemDict[$normalizedOEM] = $part }
        }
        if (-not [string]::IsNullOrEmpty($part.'OEM 2')) {
            $normalizedOEM = Normalize-OEM -oem $part.'OEM 2'
            if (-not [string]::IsNullOrEmpty($normalizedOEM)) { $oemDict[$normalizedOEM] = $part }
        }
        if (-not [string]::IsNullOrEmpty($part.'OEM 3')) {
            $normalizedOEM = Normalize-OEM -oem $part.'OEM 3'
            if (-not [string]::IsNullOrEmpty($normalizedOEM)) { $oemDict[$normalizedOEM] = $part }
        }
    }

    $progressLabel.Text = "Loaded $($sourceData.Count) parts from source CSV"
    $progressForm.Refresh()
    Write-Log "Loaded $($sourceData.Count) parts, $($nsnDict.Count) unique NSNs, $($oemDict.Count) unique OEMs"

    if (-not $config.Books -or $config.Books.PSObject.Properties.Count -eq 0) {
        Write-Log "No parts books found in configuration"
        [System.Windows.Forms.MessageBox]::Show("No parts books found in configuration", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        $progressForm.Close()
        return $false
    }

    # Collect books to process. Derive the folder from the config's stored
    # VolumesToUrlCsvPath so folder names containing ( ) . work.
    $booksToProcess = @()
    foreach ($bookProp in $config.Books.PSObject.Properties) {
        $bookName = $bookProp.Name
        $volumesCsvPath = $bookProp.Value.VolumesToUrlCsvPath
        $bookDir = Get-PmBookDirectory -BookName $bookName -VolumesToUrlCsvPath $volumesCsvPath -PartsBooksDirectory $config.PartsBooksDirectory

        $combinedSectionsDir = Join-Path $bookDir "CombinedSections"
        $excelFile = Get-ChildItem -Path $bookDir -Filter "*.xlsx" -ErrorAction SilentlyContinue |
                     Select-Object -First 1 -ExpandProperty FullName

        if (Test-Path $combinedSectionsDir) {
            $booksToProcess += @{
                Name = $bookName
                Directory = $bookDir
                CombinedSectionsDir = $combinedSectionsDir
                ExcelPath = $excelFile
            }
        } else {
            Write-Log "Warning: CombinedSections directory not found for book: $bookName (looked in $bookDir)"
        }
    }

    $totalBooks = $booksToProcess.Count
    if ($totalBooks -eq 0) {
        Write-Log "No parts books with combined sections found to update"
        [System.Windows.Forms.MessageBox]::Show("No parts books with combined sections found to update", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        $progressForm.Close()
        return $false
    }

    $progressBar.Maximum = 100
    $progressBar.Value = 0
    $totalUpdatedCSVs = 0
    $totalUpdatedParts = 0

    for ($bookIndex = 0; $bookIndex -lt $totalBooks; $bookIndex++) {
        $book = $booksToProcess[$bookIndex]
        $progressBar.Value = [Math]::Min([int](($bookIndex / [double]$totalBooks) * 100), 100)
        $bookLabel.Text = "Processing book: $($book.Name)"
        $progressLabel.Text = "Scanning sections..."
        $progressForm.Refresh()

        Write-Log "Processing book: $($book.Name)"

        $sectionFiles = Get-ChildItem -Path $book.CombinedSectionsDir -Filter "Section *.csv"
        if ($sectionFiles.Count -eq 0) {
            Write-Log "No section CSV files found for book: $($book.Name)"
            continue
        }

        $sectionsWithChanges = @()
        $bookUpdatedParts = 0

        foreach ($sectionFile in $sectionFiles) {
            $sectionName = $sectionFile.BaseName
            $progressLabel.Text = "Processing section: $sectionName"
            $progressForm.Refresh()

            try {
                $sectionData = Import-Csv -Path $sectionFile.FullName
                $sectionUpdated = $false
                $sectionUpdatedParts = 0

                foreach ($part in $sectionData) {
                    $stockNo = $part.'STOCK NO.'
                    $partNo = $part.'PART NO.'

                    if (-not [string]::IsNullOrEmpty($stockNo) -and $stockNo -ne "NSL") {
                        if ($nsnDict.ContainsKey($stockNo)) {
                            $sourcePart = $nsnDict[$stockNo]
                            if ($part.QTY -ne $sourcePart.QTY -or $part.Location -ne $sourcePart.Location) {
                                $part.QTY = $sourcePart.QTY
                                $part.Location = $sourcePart.Location
                                $sectionUpdated = $true
                                $sectionUpdatedParts++
                            }
                        } else {
                            if ($part.QTY -ne "0" -or $part.Location -ne "Not in current inventory") {
                                $part.QTY = "0"
                                $part.Location = "Not in current inventory"
                                $sectionUpdated = $true
                                $sectionUpdatedParts++
                            }
                        }
                    }
                    elseif (-not [string]::IsNullOrEmpty($partNo)) {
                        $normalizedPartNo = Normalize-OEM -oem $partNo
                        if (-not [string]::IsNullOrEmpty($normalizedPartNo) -and $oemDict.ContainsKey($normalizedPartNo)) {
                            $sourcePart = $oemDict[$normalizedPartNo]
                            if ($part.QTY -ne $sourcePart.QTY -or $part.Location -ne $sourcePart.Location) {
                                $part.QTY = $sourcePart.QTY
                                $part.Location = $sourcePart.Location
                                $sectionUpdated = $true
                                $sectionUpdatedParts++
                            }
                        } else {
                            if ($part.QTY -ne "0" -or $part.Location -ne "Not in current inventory") {
                                $part.QTY = "0"
                                $part.Location = "Not in current inventory"
                                $sectionUpdated = $true
                                $sectionUpdatedParts++
                            }
                        }
                    }
                }

                if ($sectionUpdated) {
                    $sectionData | Export-Csv -Path $sectionFile.FullName -NoTypeInformation
                    $sectionsWithChanges += $sectionName
                    $bookUpdatedParts += $sectionUpdatedParts
                    $totalUpdatedCSVs++
                    $totalUpdatedParts += $sectionUpdatedParts
                    Write-Log "Updated section $sectionName with $sectionUpdatedParts changes"
                }
            } catch {
                Write-Log "Error processing section $sectionName : $($_.Exception.Message)"
            }
        }

        if ($sectionsWithChanges.Count -gt 0 -and $book.ExcelPath -and (Test-Path $book.ExcelPath)) {
            $progressLabel.Text = "Updating Excel workbook..."
            $bookLabel.Text = "Processing book: $($book.Name) - Excel update"
            $progressForm.Refresh()

            $excel = $null
            $workbook = $null

            try {
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $false
                $excel.DisplayAlerts = $false

                $workbook = $excel.Workbooks.Open($book.ExcelPath)

                $baseProgress = $bookIndex / $totalBooks * 100
                $progressWeight = 100 / $totalBooks / 2
                $totalOperations = $sectionsWithChanges.Count * 10
                $currentOperation = 0

                foreach ($sectionName in $sectionsWithChanges) {
                    try {
                        $currentOperation += 5
                        $sectionProgress = $currentOperation / $totalOperations * $progressWeight
                        $totalProgress = $baseProgress + $sectionProgress
                        $progressBar.Value = [Math]::Min([int]$totalProgress, 100)
                        $progressLabel.Text = "Processing section: $sectionName"
                        $progressForm.Refresh()

                        $possibleNames = @()
                        $possibleNames += $sectionName
                        $truncatedName = $sectionName.Substring(0, [Math]::Min(31, $sectionName.Length)) -replace '[:\\/?*\[\]]', ''
                        $possibleNames += $truncatedName
                        if ($sectionName -match '^(Section \d+)') {
                            $possibleNames += $matches[1]
                        }

                        $worksheet = $null
                        foreach ($nameVariant in $possibleNames) {
                            try {
                                $worksheet = $workbook.Worksheets.Item($nameVariant)
                                Write-Log "Found worksheet using name variant: $nameVariant"
                                break
                            } catch {
                                continue
                            }
                        }

                        if ($worksheet -eq $null) {
                            Write-Log "Could not find exact worksheet match for $sectionName, trying fuzzy matching..."
                            foreach ($ws in $workbook.Worksheets) {
                                if ($sectionName -match '^(Section \d+)' -and
                                    $ws.Name -match "^$($matches[1])") {
                                    $worksheet = $ws
                                    Write-Log "Found worksheet using fuzzy match: $($ws.Name)"
                                    break
                                }
                            }
                        }

                        $currentOperation += 5
                        $progressBar.Value = [Math]::Min([int]($baseProgress + $currentOperation / $totalOperations * $progressWeight), 100)
                        $progressForm.Refresh()

                        if ($worksheet -ne $null) {
                            $qtyCol = $null
                            $locationCol = $null
                            $lastCol = 20
                            for ($col = 1; $col -le $lastCol; $col++) {
                                $colName = $worksheet.Cells.Item(1, $col).Text
                                if ($colName -eq "QTY") { $qtyCol = $col }
                                elseif ($colName -eq "LOCATION") { $locationCol = $col }
                                if ($qtyCol -and $locationCol) { break }
                            }

                            $stockNoCol = $null
                            $partNoCol = $null
                            for ($col = 1; $col -le $lastCol; $col++) {
                                $colName = $worksheet.Cells.Item(1, $col).Text
                                if ($colName -eq "STOCK NO.") { $stockNoCol = $col }
                                elseif ($colName -eq "PART NO.") { $partNoCol = $col }
                                if ($stockNoCol -and $partNoCol) { break }
                            }

                            if ($stockNoCol -or $partNoCol) {
                                if ($qtyCol -and $locationCol) {
                                    $sectionFile = Get-ChildItem -Path $book.CombinedSectionsDir -Filter "$sectionName.csv" | Select-Object -First 1
                                    if ($sectionFile) {
                                        $sectionData = Import-Csv -Path $sectionFile.FullName

                                        $sectionDict = @{}
                                        foreach ($part in $sectionData) {
                                            $stockNo = $part.'STOCK NO.'
                                            if (-not [string]::IsNullOrEmpty($stockNo)) { $sectionDict[$stockNo] = $part }
                                            $partNo = $part.'PART NO.'
                                            if (-not [string]::IsNullOrEmpty($partNo)) { $sectionDict[$partNo] = $part }
                                        }

                                        $lastRow = $worksheet.UsedRange.Rows.Count
                                        for ($row = 2; $row -le $lastRow; $row++) {
                                            if (($row % 10) -eq 0 -or $row -eq $lastRow) {
                                                $rowProgress = ($row - 2) / ($lastRow - 2) * 10
                                                $currentOperation += $rowProgress
                                                $cellProgress = $currentOperation / $totalOperations * $progressWeight
                                                $totalProgress = $baseProgress + $cellProgress
                                                $progressBar.Value = [Math]::Min([int]$totalProgress, 100)
                                                $progressLabel.Text = "Processing section: $sectionName - Row $row of $lastRow"
                                                $progressForm.Refresh()
                                                [System.Windows.Forms.Application]::DoEvents()
                                            }

                                            $key = $null
                                            if ($stockNoCol) {
                                                $stockNo = $worksheet.Cells.Item($row, $stockNoCol).Text
                                                if (-not [string]::IsNullOrEmpty($stockNo)) { $key = $stockNo }
                                            }
                                            if (-not $key -and $partNoCol) {
                                                $partNo = $worksheet.Cells.Item($row, $partNoCol).Text
                                                if (-not [string]::IsNullOrEmpty($partNo)) { $key = $partNo }
                                            }
                                            if ($key -and $sectionDict.ContainsKey($key)) {
                                                $part = $sectionDict[$key]
                                                $worksheet.Cells.Item($row, $qtyCol).Value2 = $part.QTY
                                                $worksheet.Cells.Item($row, $locationCol).Value2 = $part.Location
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    } catch {
                        Write-Log "Error updating worksheet ${sectionName}: $($_.Exception.Message)"
                    }
                }

                $progressBar.Value = [Math]::Min([int]($baseProgress + $progressWeight), 100)
                $progressLabel.Text = "Saving Excel workbook..."
                $progressForm.Refresh()
                $workbook.Save()
                $workbook.Close($false)
                $workbook = $null
                $excel.Quit()
                $excel = $null
            } catch {
                Write-Log "Error updating Excel workbook: $($_.Exception.Message)"
            } finally {
                if ($null -ne $workbook) { try { $workbook.Close($false) } catch { } }
                if ($null -ne $excel) {
                    try { $excel.Quit() } catch { }
                    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }
                }
                [System.GC]::Collect()
                [System.GC]::WaitForPendingFinalizers()
            }
        }
        # ---- Repair figure hyperlinks in the workbook ----
        # Runs unconditionally (not just when CSV data changed) so that
        # older workbooks with ".csv" references get normalized to the
        # real ".html" files.  Idempotent: already-correct links are
        # left alone.
        if ($book.ExcelPath -and (Test-Path $book.ExcelPath)) {
            $progressLabel.Text = "Repairing figure hyperlinks..."
            $bookLabel.Text = "Processing book: $($book.Name) - link repair"
            $progressForm.Refresh()
            [System.Windows.Forms.Application]::DoEvents()
            try {
                $fixed = Repair-PartsBookFigureHyperlinks `
                    -ExcelPath $book.ExcelPath `
                    -SourceDir $book.Directory
                if ($fixed -gt 0) {
                    Write-Log "Repaired $fixed figure hyperlink(s) in $($book.Name)"
                }
            } catch {
                Write-Log "Hyperlink repair failed for $($book.Name): $($_.Exception.Message)"
            }
        }

        Write-Log "Completed updating book $($book.Name) - Updated $bookUpdatedParts parts"
    }

    $progressForm.Close()

    $message = "Parts Books update completed:`n"
    $message += "- Updated $totalUpdatedParts parts`n"
    $message += "- Updated $totalUpdatedCSVs section CSV files`n"
    $message += "- Processed $totalBooks books"

    Write-Log $message
    [System.Windows.Forms.MessageBox]::Show($message, "Update Complete", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)

    return $true
}

function Update-PartsRoom {
    Write-Log "Starting Parts Room update process..."
    
    # Get the configuration
    if (-not $config) {
        Write-Log "Error: Configuration not available"
        [System.Windows.Forms.MessageBox]::Show("Configuration not available. Cannot update Parts Room.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return
    }
    
    # Check if a previously selected site exists in the config
    $selectedSiteName = $null
    $selectedSiteID = $null
    
    # Check parts room directory for existing CSV files
    $existingCsvFile = Get-ChildItem -Path $config.PartsRoomDirectory -Filter "*.csv" | Select-Object -First 1
    if ($existingCsvFile) {
        $selectedSiteName = [System.IO.Path]::GetFileNameWithoutExtension($existingCsvFile.Name)
        Write-Log "Found existing Parts Room data for site: $selectedSiteName"
        
        # Get the site ID from Sites.csv
        $sitesInfo = Get-PmSitesCsv
        if ($sitesInfo.Rows.Count -gt 0) {
            $matchingSite = @($sitesInfo.Rows | Where-Object { $_.($sitesInfo.FullNameColumn) -eq $selectedSiteName } | Select-Object -First 1)
            if ($matchingSite.Count -gt 0) {
                $selectedSiteID = $matchingSite[0].($sitesInfo.SiteIdColumn)
                Write-Log "Found Site ID for ${selectedSiteName}: ${selectedSiteID}"
            }
        }
    }
    
    # Ask user if they want to update the existing site or select a new one
    $dialogResult = [System.Windows.Forms.DialogResult]::Yes
    if ($selectedSiteName) {
        $dialogResult = [System.Windows.Forms.MessageBox]::Show(
            "Do you want to update the existing Parts Room data for $selectedSiteName?`n`nClick 'Yes' to update the existing site.`nClick 'No' to select a different site.",
            "Update Parts Room",
            [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
            [System.Windows.Forms.MessageBoxIcon]::Question)
    }
    
    if ($dialogResult -eq [System.Windows.Forms.DialogResult]::Cancel) {
        Write-Log "Parts Room update cancelled by user"
        return
    }
    
    # If user wants to select a new site, or no existing site was found
    if ($dialogResult -eq [System.Windows.Forms.DialogResult]::No -or -not $selectedSiteName) {
        # Load the sites from the CSV
        Write-Log "Loading Sites from CSV..."
        
        if ($sitesInfo.Rows.Count -eq 0) {
            Write-Log "Error: Sites.csv not found or empty at $($sitesInfo.Path)"
            [System.Windows.Forms.MessageBox]::Show("Sites CSV file not found. Cannot update Parts Room.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }
        
        $sites = $sitesInfo.Rows
        $SiteIDColumn = $sitesInfo.SiteIdColumn
        $fullNameColumn = $sitesInfo.FullNameColumn
        Write-Log "Site ID Column: $SiteIDColumn, Full Name Column: $fullNameColumn"
        
        # Create the form for site selection
        Write-Log "Creating form for site selection..."
        $form = New-Object System.Windows.Forms.Form
        $form.Text = "Select Facility"
        $form.Size = New-Object System.Drawing.Size(400, 200)
        $form.StartPosition = "CenterScreen"
        
        # Create the dropdown menu
        $dropdown = New-Object System.Windows.Forms.ComboBox
        $dropdown.Location = New-Object System.Drawing.Point(10, 20)
        $dropdown.Size = New-Object System.Drawing.Size(360, 20)
        $dropdown.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
        
        # Populate the dropdown with the full names
        foreach ($site in $sites) {
            $fullName = $site.$fullNameColumn
            if (![string]::IsNullOrWhiteSpace($fullName)) {
                $dropdown.Items.Add($fullName)
            }
        }
        
        Write-Log "Dropdown populated with site names."
        $form.Controls.Add($dropdown)
        
        # Create the "Select" button
        $button = New-Object System.Windows.Forms.Button
        $button.Location = New-Object System.Drawing.Point(150, 60)
        $button.Size = New-Object System.Drawing.Size(75, 23)
        $button.Text = "Select"
        $button.Add_Click({
            $form.Tag = $dropdown.SelectedItem
            $form.Close()
        })
        $form.Controls.Add($button)
        
        # Show the form and get the selected site
        Write-Log "Showing form for site selection..."
        $form.ShowDialog()
        $selectedSiteName = $form.Tag
        
        if (-not $selectedSiteName) {
            Write-Log "No site selected, cancelling operation."
            return
        }
        
        Write-Log "Selected Site: $selectedSiteName"
        $selectedRow = $sites | Where-Object { $_.$fullNameColumn -eq $selectedSiteName }
        $selectedSiteID = $selectedRow.$SiteIDColumn
    }
    
    # Now we have a site name and ID, proceed with downloading and processing the data
    if (-not $selectedSiteID) {
        Write-Log "Error: Cannot determine site ID for $selectedSiteName"
        [System.Windows.Forms.MessageBox]::Show("Cannot determine site ID for $selectedSiteName. Update cancelled.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return
    }
    
    # Construct the URL for the selected site
    $url = "http://emarssu3.eng.usps.gov/pemarsnp/nm_national_stock.stockroom_by_site?p_site_id=$selectedSiteID&p_search_type=DESC&p_search_string=&p_boh_radio=-1"
    Write-Log "URL for site ${selectedSiteName}: $url"
    
    # Download HTML content
    Write-Log "Downloading HTML content for $selectedSiteName..."
    try {
        $progressForm = New-Object System.Windows.Forms.Form
        $progressForm.Text = "Updating Parts Room"
        $progressForm.Size = New-Object System.Drawing.Size(400, 150)
        $progressForm.StartPosition = 'CenterScreen'
        
        $progressLabel = New-Object System.Windows.Forms.Label
        $progressLabel.Location = New-Object System.Drawing.Point(10, 20)
        $progressLabel.Size = New-Object System.Drawing.Size(370, 20)
        $progressLabel.Text = "Downloading data for $selectedSiteName..."
        $progressForm.Controls.Add($progressLabel)
        
		$progressBar = New-Object ModernProgressBar
		$progressBar.Location = New-Object System.Drawing.Point(10, 50)
		$progressBar.Size = New-Object System.Drawing.Size(370, 26)
		$progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
		$progressForm.Controls.Add($progressBar)
        
        # Show the progress form
        $progressForm.Show()
        $progressForm.Refresh()
        
        # Download the HTML content
        $htmlContent = Invoke-WebRequest -Uri $url -UseBasicParsing
        $htmlFilePath = Join-Path $config.PartsRoomDirectory "$selectedSiteName.html"
        Write-Log "Saving HTML content to $htmlFilePath..."
        Set-Content -Path $htmlFilePath -Value $htmlContent.Content -Encoding UTF8
        
        # Update the progress label
        $progressLabel.Text = "Processing HTML data..."
        $progressForm.Refresh()
        
        # Process the HTML content
        Write-Log "Processing the downloaded HTML file for $selectedSiteName using DOM..."
        
        $logPath = Join-Path $config.PartsRoomDirectory "error_log.txt"
        $htmlDoc = $null
        
        try {
            # Read the HTML file content and load it into the DOM
            # (shared helper with the IHTMLDocument2_write fallback).
            $htmlFileContent = Get-Content -Path $htmlFilePath -Raw -ErrorAction Stop
            if ([string]::IsNullOrWhiteSpace($htmlFileContent)) {
                throw "HTML file content is empty or null"
            }
            $htmlDoc = New-PmHtmlDoc -Content $htmlFileContent
            
            Write-Log "HTML document loaded into DOM successfully."
            
            # Find the main table with the parts data
            $tables = $htmlDoc.getElementsByTagName("table")
            $mainTable = $null
            
            Write-Log "Found $($tables.length) tables in the document."
            
            # Try multiple methods to find the main table
            foreach ($table in $tables) {
                # Try with className
                if ($table.className -eq "MAIN") {
                    $mainTable = $table
                    Write-Log "Found main table using className property."
                    break
                }
                
                # Try with getAttribute
                try {
                    if ($table.getAttribute("class") -eq "MAIN") {
                        $mainTable = $table
                        Write-Log "Found main table using getAttribute method."
                        break
                    }
                } catch {
                    # Ignore errors with getAttribute
                }
                
                # Check if it's a wide table with borders and multiple columns
                try {
                    if ($table.border -eq "1" -and $table.summary -match "stock") {
                        $mainTable = $table
                        Write-Log "Found main table by border and summary attributes."
                        break
                    }
                } catch {
                    # Ignore errors with border/summary checks
                }
            }
            
            if ($null -eq $mainTable) {
                # Last resort: find a table with at least 6 columns
                foreach ($table in $tables) {
                    try {
                        $headerRow = $table.rows.item(0)
                        if ($headerRow -and $headerRow.cells.length -ge 6) {
                            $mainTable = $table
                            Write-Log "Found table with $($headerRow.cells.length) columns, using as main table."
                            break
                        }
                    } catch {
                        # Ignore errors with checking rows/cells
                    }
                }
            }
            
            if ($null -eq $mainTable) {
                throw "Could not find the main parts table in the HTML content"
            }
            
            # Get all rows from the table
            $rows = $mainTable.getElementsByTagName("tr")
            Write-Log "Number of rows found: $($rows.length)"
            
            # Initialize array to hold parsed data
            $parsedData = New-Object System.Collections.ArrayList

            # Update the progress bar
            $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
            $progressBar.Maximum = $rows.length
            $progressBar.Value = 0

            # Process each row (skip first row which is the header).
            # UI/label updates are throttled and per-row logging was removed:
            # 21k-row downloads used to spend most of their time repainting
            # and appending log lines.
            for ($i = 1; $i -lt $rows.length; $i++) {
                if (($i % 25) -eq 0) {
                    $progressBar.Value = $i
                    $progressLabel.Text = "Processing row $i of $($rows.length)..."
                    $progressForm.Refresh()
                    [System.Windows.Forms.Application]::DoEvents()
                }

                try {
                    $row = $rows.item($i)
                    if ($null -eq $row) { continue }

                    # Skip rows that don't have the MAIN class or enough cells
                    $rowClass = try { $row.className } catch { "" }
                    if ($rowClass -ne "MAIN" -and $rowClass -ne "HILITE") { continue }
                    
                    # Get all cells in the row
                    $cells = $row.getElementsByTagName("td")
                    
                    if ($null -eq $cells -or $cells.length -lt 6) {
                        Write-Log "Skipping row $i - insufficient cells (found: $(if ($null -eq $cells) { "null" } else { $cells.length }))"
                        continue
                    }
                    
                    # Extract part information from cells safely
                    $partNSN = try { $cells.item(0).innerText.Trim() } catch { "" }
                    $description = try { $cells.item(1).innerText.Trim() } catch { "" }
                    $qtyText = try { $cells.item(2).innerText } catch { "0" }
                    $usageText = try { $cells.item(3).innerText } catch { "0" }
                    $location = try { $cells.item(5).innerText.Trim() } catch { "" }

                    # Scraper cleanup: no markup / newlines in the CSV values.
                    $partNSN     = Format-PmCellText $partNSN
                    $description = Format-PmCellText $description
                    $location    = Format-PmCellText $location
                    $qtyText     = Format-PmCellText $qtyText
                    $usageText   = Format-PmCellText $usageText
                    
                    # Use regex to extract digits only
                    $qty = [int]($qtyText -replace '[^\d]', '')
                    $usage = [int]($usageText -replace '[^\d]', '')
                    
                    # Extract OEM information from cell 4 safely
                    $oem1 = ""
                    $oem2 = ""
                    $oem3 = ""
                    
                    try {
                        $oemCell = $cells.item(4)
                        if ($oemCell) {
                            $oemDivs = $oemCell.getElementsByTagName("div")
                            
                            if ($oemDivs -and $oemDivs.length -gt 0) {
                                # Process each div to extract OEM information
                                for ($j = 0; $j -lt $oemDivs.length; $j++) {
                                    try {
                                        $oemDiv = $oemDivs.item($j)
                                        if ($oemDiv) {
                                            $oemText = $oemDiv.innerText.Trim()
                                            
                                            # Extract OEM number from text like "OEM:1 12345"
                                            if ($oemText -match "OEM:1\s+(.+)") {
                                                $oem1 = $matches[1]
                                            } elseif ($oemText -match "OEM:2\s+(.+)") {
                                                $oem2 = $matches[1]
                                            } elseif ($oemText -match "OEM:3\s+(.+)") {
                                                $oem3 = $matches[1]
                                            }
                                        }
                                    } catch {
                                        Write-Log "Warning: Error processing OEM div $j in row $i : $($_.Exception.Message)"
                                    }
                                }
                            }
                        }
                    } catch {
                        Write-Log "Warning: Error processing OEM cell in row $i : $($_.Exception.Message)"
                    }
                    
                    # Create object with parsed data
                    [void]$parsedData.Add([PSCustomObject]@{
                        "Part (NSN)" = $partNSN
                        "Description" = $description
                        "QTY" = $qty
                        "13 Period Usage" = $usage
                        "Location" = $location
                        "OEM 1" = $oem1
                        "OEM 2" = $oem2
                        "OEM 3" = $oem3
                    })
                } catch {
                    Write-Log "Error processing row $i : $($_.Exception.Message)"
                    # Continue with next row instead of stopping
                }
            }
            
            Write-Log "Number of parsed data entries: $($parsedData.Count)"
            
            if ($parsedData.Count -eq 0) {
                throw "No data parsed from HTML content"
            }
            
            # Check if there's an existing CSV file with parts book data that we need to preserve
            $tempCsvPath = Join-Path $config.PartsRoomDirectory "temp_$selectedSiteName.csv"
            $csvFilePath = Join-Path $config.PartsRoomDirectory "$selectedSiteName.csv"
            $existingData = $null
            
            if (Test-Path $csvFilePath) {
                Write-Log "Found existing CSV file. Will merge with new data..."
                $progressLabel.Text = "Merging with existing data..."
                $progressForm.Refresh()
                
                # Load the existing data
                $existingData = Import-Csv -Path $csvFilePath
                
                # Identify column names from book references (any column not in the base set)
                $baseColumns = @("Part (NSN)", "Description", "QTY", "13 Period Usage", "Location", "OEM 1", "OEM 2", "OEM 3", "Changed Part (NSN)")
                $bookColumns = $existingData[0].PSObject.Properties.Name | Where-Object { $baseColumns -notcontains $_ }
                Write-Log "Found book reference columns: $($bookColumns -join ', ')"
                
                # First, export the new data to a temporary file
                $parsedData | Export-Csv -Path $tempCsvPath -NoTypeInformation
                
                # Now read it back to ensure formatting is consistent
                $newData = Import-Csv -Path $tempCsvPath
                
                # Add any missing columns from the existing data to the new data
                foreach ($column in $bookColumns) {
                    if ($newData[0].PSObject.Properties.Name -notcontains $column) {
                        $newData | ForEach-Object { $_ | Add-Member -NotePropertyName $column -NotePropertyValue "" }
                    }
                }
                
                # Add 'Changed Part (NSN)' column if it doesn't exist
                if ($newData[0].PSObject.Properties.Name -notcontains 'Changed Part (NSN)') {
                    $newData | ForEach-Object { $_ | Add-Member -NotePropertyName 'Changed Part (NSN)' -NotePropertyValue "" }
                }
                
                # Update progress for the merge operation
                $progressBar.Value = 0
                $progressBar.Maximum = $newData.Count
                
                # Create a dictionary for faster lookups of existing data
                $existingDict = @{}
                foreach ($item in $existingData) {
                    if (-not [string]::IsNullOrEmpty($item.'Part (NSN)')) {
                        $existingDict[$item.'Part (NSN)'] = $item
                    }
                }
                
                # Counters for stats
                $updatedCount = 0
                $newCount = 0
                
                # Process each item in the new data
                for ($i = 0; $i -lt $newData.Count; $i++) {
                    $progressBar.Value = $i
                    if ($i % 10 -eq 0) {  # Update the label less frequently for performance
                        $progressLabel.Text = "Merging item $i of $($newData.Count)..."
                        $progressForm.Refresh()
                    }
                    
                    $item = $newData[$i]
                    $partNSN = $item.'Part (NSN)'
                    
                    # Skip items with no Part (NSN)
                    if ([string]::IsNullOrEmpty($partNSN)) {
                        continue
                    }
                    
                    # Check if this part exists in the existing data
                    if ($existingDict.ContainsKey($partNSN)) {
                        # Update QTY and Location from new data
                        $existingItem = $existingDict[$partNSN]
                        
                        # Check if QTY or Location has changed
                        if ($existingItem.QTY -ne $item.QTY -or $existingItem.Location -ne $item.Location) {
                            $existingItem.QTY = $item.QTY
                            $existingItem.Location = $item.Location
                            $existingItem.'13 Period Usage' = $item.'13 Period Usage'
                            $updatedCount++
                            Write-Log "Updated part ${partNSN}: QTY=$($item.QTY), Location=$($item.Location)"
                        }
                        
                        # Update OEM information if it's more complete in the new data
                        if ([string]::IsNullOrEmpty($existingItem.'OEM 1') -and -not [string]::IsNullOrEmpty($item.'OEM 1')) {
                            $existingItem.'OEM 1' = $item.'OEM 1'
                        }
                        if ([string]::IsNullOrEmpty($existingItem.'OEM 2') -and -not [string]::IsNullOrEmpty($item.'OEM 2')) {
                            $existingItem.'OEM 2' = $item.'OEM 2'
                        }
                        if ([string]::IsNullOrEmpty($existingItem.'OEM 3') -and -not [string]::IsNullOrEmpty($item.'OEM 3')) {
                            $existingItem.'OEM 3' = $item.'OEM 3'
                        }
                    } else {
                        # This is a new part, add it to the existing data with empty book references
                        foreach ($column in $bookColumns) {
                            if ($item.PSObject.Properties.Name -notcontains $column) {
                                $item | Add-Member -NotePropertyName $column -NotePropertyValue ""
                            }
                        }
                        
                        # Add to the dictionary for future reference
                        $existingDict[$partNSN] = $item
                        
                        # Add to the existing data list
                        $existingData += $item
                        $newCount++
                        Write-Log "Added new part: $partNSN"
                    }
                }
                
                # Now check for parts that exist in the existing data but not in the new data
                # They might have been removed from inventory.
                # (Hashtable lookup — the old nested scan was O(existing × new).)
                $incomingNsn = @{}
                foreach ($newItem in $newData) {
                    $nsn = "$($newItem.'Part (NSN)')"
                    if (-not [string]::IsNullOrEmpty($nsn)) { $incomingNsn[$nsn] = $true }
                }
                $removedParts = New-Object System.Collections.ArrayList
                foreach ($existingItem in $existingData) {
                    $partNSN = $existingItem.'Part (NSN)'
                    if (-not [string]::IsNullOrEmpty($partNSN)) {
                        if (-not $incomingNsn.ContainsKey($partNSN)) {
                            # Mark this part as potentially removed from inventory
                            $existingItem.QTY = "0"
                            $existingItem.Location = "Not in current inventory"
                            [void]$removedParts.Add($partNSN)
                        }
                    }
                }
                
                if ($removedParts.Count -gt 0) {
                    Write-Log "Marked $($removedParts.Count) parts as not in current inventory"
                }
                
                # Export the updated data back to the main CSV file
                $progressLabel.Text = "Saving updated data..."
                $progressForm.Refresh()
                
                $existingData | Export-Csv -Path $csvFilePath -NoTypeInformation
                
                # Clean up the temporary file
                if (Test-Path $tempCsvPath) {
                    Remove-Item -Path $tempCsvPath -Force
                }
                
                Write-Log "Merged data successfully: Updated $updatedCount parts, added $newCount new parts, marked $($removedParts.Count) parts as not in current inventory"
                [System.Windows.Forms.MessageBox]::Show("Parts Room data updated successfully:`n- Updated $updatedCount existing parts`n- Added $newCount new parts`n- Marked $($removedParts.Count) parts as not in current inventory", "Update Complete", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            } else {
                # No existing file, just save the new data
                $progressLabel.Text = "Saving data to CSV..."
                $progressForm.Refresh()
                
                # Export parsed data to CSV
                $parsedData | Export-Csv -Path $csvFilePath -NoTypeInformation
                Write-Log "Created new CSV file at $csvFilePath with $($parsedData.Count) parts"
                [System.Windows.Forms.MessageBox]::Show("Parts Room data has been created successfully with $($parsedData.Count) parts.", "Update Complete", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            }
            
            # Now check if we need to update the Excel file
            $excelFilePath = Join-Path $config.PartsRoomDirectory "$selectedSiteName.xlsx"
            if (Test-Path $excelFilePath) {
                $updateExcel = [System.Windows.Forms.MessageBox]::Show(
                    "Do you want to update the Excel file with the new data?`n`nNote: This will create a new Excel file. Your existing links to figures in parts books will be preserved in the CSV file.",
                    "Update Excel",
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Question)
                
                if ($updateExcel -eq [System.Windows.Forms.DialogResult]::Yes) {
                    $progressLabel.Text = "Updating Excel file..."
                    $progressForm.Refresh()
                    Create-ExcelFromCsv -siteName $selectedSiteName `
                      -csvDirectory (Split-Path $csvFilePath -Parent) `
                      -excelDirectory (Split-Path $excelFilePath -Parent)
                }
            } else {
                $createExcel = [System.Windows.Forms.MessageBox]::Show(
                    "Do you want to create an Excel file with the new data?",
                    "Create Excel",
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Question)
                
                if ($createExcel -eq [System.Windows.Forms.DialogResult]::Yes) {
                    $progressLabel.Text = "Creating Excel file..."
                    $progressForm.Refresh()
                    Create-ExcelFromCsv -siteName $selectedSiteName `
                      -csvDirectory (Split-Path $csvFilePath -Parent) `
                      -excelDirectory (Split-Path $excelFilePath -Parent)
                }
            }
            
            # Ask if the user wants to update parts books with the latest QTY and Location data
            $updatePartsBooks = [System.Windows.Forms.MessageBox]::Show(
                "Do you want to update Parts Books with the latest quantity and location information?",
                "Update Parts Books",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question)
                
            if ($updatePartsBooks -eq [System.Windows.Forms.DialogResult]::Yes) {
                $progressLabel.Text = "Updating Parts Books..."
                $progressForm.Refresh()
                Update-PartsBooks -sourceCSVPath $csvFilePath
            }
        } catch {
            Write-Log "Error: $($_.Exception.Message)"
            Write-Log "Stack Trace: $($_.ScriptStackTrace)"
            $errorMessage = "Error: $($_.Exception.Message)`r`nStack Trace: $($_.ScriptStackTrace)"
            $errorMessage | Out-File -FilePath $logPath -Append
            [System.Windows.Forms.MessageBox]::Show("An error occurred. Please check the error log at $logPath for details.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        } finally {
            # Clean up COM objects (shared helper)
            Remove-PmHtmlDoc -Doc $htmlDoc
            
            # Close the progress form
            $progressForm.Close()
        }
    } catch {
        Write-Log "Error downloading HTML content: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show("Failed to download HTML content: $($_.Exception.Message)", "Download Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# Function to get Excel files (Parts Books)
function Get-ExcelFiles {
    $excelFiles = @()
    if ($config.Books) {
        Write-Log "Processing Books from config:"
        foreach ($book in $config.Books.PSObject.Properties) {
		  $volumesCsvPath = $book.Value.VolumesToUrlCsvPath
		  $bookDir = Get-PmBookDirectory -BookName $book.Name -VolumesToUrlCsvPath $volumesCsvPath -PartsBooksDirectory $config.PartsBooksDirectory
		  if (-not (Test-Path $bookDir)) { Write-Log "Directory not found for: $($book.Name)"; continue }
		  $excelFilePath = Get-ChildItem -Path $bookDir -Filter "*.xlsx" -ErrorAction SilentlyContinue |
						   Select-Object -First 1 -ExpandProperty FullName
            Write-Log "Checking file: $excelFilePath"
            if ($excelFilePath -and (Test-Path $excelFilePath)) {
                $excelFiles += @{
                    Name = $book.Name
                    Path = $excelFilePath
                }
                Write-Log "Added file: $($book.Name)"
            } else {
                Write-Log "File not found for: $($book.Name)"
            }
        }
    }
    return $excelFiles
}

function Add-SameDayPartsRoom {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Add Same Day Parts Room'
    $form.Size = New-Object System.Drawing.Size(500,600)
    $form.StartPosition = 'CenterScreen'

    $listView = New-Object System.Windows.Forms.ListView
    $listView.Location = New-Object System.Drawing.Point(10,10)
    $listView.Size = New-Object System.Drawing.Size(460,500)
    $listView.View = [System.Windows.Forms.View]::Details
    $listView.FullRowSelect = $true
    $listView.CheckBoxes = $true
    $listView.Columns.Add("Site ID", 100) | Out-Null
    $listView.Columns.Add("Full Name", 340) | Out-Null
    $form.Controls.Add($listView)

    $addButton = New-Object System.Windows.Forms.Button
    $addButton.Location = New-Object System.Drawing.Point(200,520)
    $addButton.Size = New-Object System.Drawing.Size(100,30)
    $addButton.Text = 'Add Selected'
    $form.Controls.Add($addButton)

    # Load sites from CSV
    $sitesPath = Join-Path -Path $config.DropdownCsvsDirectory -ChildPath "Sites.csv"
    if (Test-Path $sitesPath) {
        $sites = Import-Csv -Path $sitesPath

        # Exclude sites already in SameDayPartsRooms
		if (-not $config.SameDayPartsRooms) {
			$config | Add-Member -NotePropertyName SameDayPartsRooms -NotePropertyValue @() -Force
		}
        $existingSites = $config.SameDayPartsRooms | ForEach-Object { $_.SiteID }
        $sitesToAdd = $sites | Where-Object { $existingSites -notcontains $_.'Site ID' }

        foreach ($site in $sitesToAdd) {
            $item = New-Object System.Windows.Forms.ListViewItem($site.'Site ID')
            $item.SubItems.Add($site.'Full Name')
            $listView.Items.Add($item)
        }
    } else {
        [System.Windows.Forms.MessageBox]::Show("Sites.csv file not found at $sitesPath", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return
    }

    $addButton.Add_Click({
        $selectedSites = $listView.CheckedItems | ForEach-Object {
            @{
                SiteID = $_.Text
                FullName = $_.SubItems[1].Text
                Email = ""  # Placeholder for future use
            }
        }

        if ($selectedSites.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("No sites selected.", "Information", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            return
        }

        # Update the configuration
        if (-not $config.SameDayPartsRooms) {
            $config | Add-Member -NotePropertyName SameDayPartsRooms -NotePropertyValue @()
        }
        $config.SameDayPartsRooms += $selectedSites

        # Save the updated configuration
        Save-PmConfig

        # Create subdirectory for Same Day Parts Room
        $sameDayPartsRoomDir = Join-Path $config.PartsRoomDirectory "Same Day Parts Room"
        if (-not (Test-Path $sameDayPartsRoomDir)) {
            New-Item -Path $sameDayPartsRoomDir -ItemType Directory | Out-Null
            Write-Log "Created directory: $sameDayPartsRoomDir"
        }

        # Process each selected site
        foreach ($site in $selectedSites) {
            $SiteID = $site.SiteID
            $siteName = $site.FullName

            # Get site URL from Sites.csv
            $siteInfo = $sites | Where-Object { $_.'Site ID' -eq $SiteID }
            if ($siteInfo) {
                $siteUrl = "http://emarssu3.eng.usps.gov/pemarsnp/nm_national_stock.stockroom_by_site?p_site_id=$($SiteID)&p_search_type=DESC&p_search_string=&p_boh_radio=-1"

                if ($siteUrl) {
                    # Download HTML
                    Write-Log "Downloading HTML content for site $siteName..."
                    $htmlContent = Invoke-WebRequest -Uri $siteUrl -UseBasicParsing

                    # Save HTML to a file
                    $htmlFilePath = Join-Path $sameDayPartsRoomDir "$siteName.html"
                    $htmlContent.Content | Out-File -FilePath $htmlFilePath -Encoding UTF8
                    Write-Log "Downloaded HTML for site $siteName to $htmlFilePath"

                    # Parse HTML into CSV
                    $parsedData = Parse-HTMLToCSV -htmlFilePath $htmlFilePath -siteName $siteName

                    # Save CSV file named after the site
                    $csvFilePath = Join-Path $sameDayPartsRoomDir "$siteName.csv"
                    $parsedData | Export-Csv -Path $csvFilePath -NoTypeInformation
                    Write-Log "Parsed HTML and saved CSV for site $siteName to $csvFilePath"
                } else {
                    Write-Log "URL not found for site $SiteID"
                }
            } else {
                Write-Log "Site information not found for site $SiteID"
            }
        }

        [System.Windows.Forms.MessageBox]::Show("Selected sites have been added and processed.", "Success", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        $form.Close()
    })

    $form.ShowDialog()
}

function Add-PartsBookFromCatalog {
    param($config)

    $parsedCsvPath = Join-Path $config.DropdownCsvsDirectory "Parsed-Parts-Volumes.csv"
    if (-not (Test-Path $parsedCsvPath) -or (Get-Item $parsedCsvPath).Length -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "Parsed-Parts-Volumes.csv is missing or empty. Run Handbook-Dropdowns-CSV-Creator first.",
            "Cannot Add Books",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning)
        return
    }

    $csvData = Import-Csv $parsedCsvPath
    $alreadyHave = if ($config.Books) { $config.Books.PSObject.Properties.Name } else { @() }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Add Parts Book"
    $form.Size = New-Object System.Drawing.Size(720, 520)
    $form.StartPosition = 'CenterScreen'

    $checkedList = New-Object System.Windows.Forms.CheckedListBox
    $checkedList.Location = New-Object System.Drawing.Point(10, 10)
    $checkedList.Size = New-Object System.Drawing.Size(690, 430)
    $checkedList.CheckOnClick = $true

    foreach ($row in $csvData) {
        $bookKey = ($row.'Full Name' -replace '[^\w\s-]', '' -replace '\s+', ' ').Trim()
        $display = "$($row.'Full Name')   MS$($row.'MS Book No') Vol $($row.Volume)"
        if ($alreadyHave -contains $bookKey) { $display += "   [already installed]" }
        $checkedList.Items.Add($display) | Out-Null
    }
    $form.Controls.Add($checkedList)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = "Add Selected"
    $ok.Location = New-Object System.Drawing.Point(520, 450)
    $ok.Size = New-Object System.Drawing.Size(180, 30)
    $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $form.Controls.Add($ok)

    if ($form.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

    if (-not $config.Books) {
        $config | Add-Member -NotePropertyName Books -NotePropertyValue @{} -Force
    }

    # Helper: build a folder name the same way Parts-Books-Creator's Sanitize-Name does,
    # so the config path and the on-disk folder agree.
    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars() + [System.IO.Path]::GetInvalidPathChars()

    $added = 0
    foreach ($idx in $checkedList.CheckedIndices) {
        $row = $csvData[$idx]
        $bookKey = ($row.'Full Name' -replace '[^\w\s-]', '' -replace '\s+', ' ').Trim()
        if ($alreadyHave -contains $bookKey) { continue }

        $folderName = $row.'Full Name'
        foreach ($c in $invalidChars) {
            $folderName = $folderName -replace [regex]::Escape($c), '-'
        }
        $bookDir = Join-Path $config.PartsBooksDirectory $folderName
        New-Item -ItemType Directory -Force -Path $bookDir | Out-Null

        $config.Books | Add-Member -NotePropertyName $bookKey -NotePropertyValue @{
            VolumesToUrlCsvPath = Join-Path $bookDir "Volumes-to-URL.csv"
            SectionNamesCsvPath = Join-Path $bookDir "SectionNames.txt"
        } -Force
        $added++
    }

    Save-PmConfig
    Write-Log "Added $added book(s) to config."

    [System.Windows.Forms.MessageBox]::Show(
        "Added $added book(s). Use 'Create Parts Book' to download and index their contents.",
        "Books Added",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information)
}

function Remove-PartsBook {
    param($config)

    $books = if ($config.Books) { @($config.Books.PSObject.Properties.Name) } else { @() }
    if ($books.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("No books configured.", "Nothing to Remove")
        return
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Remove Parts Book"
    $form.Size = New-Object System.Drawing.Size(500, 350)
    $form.StartPosition = 'CenterScreen'

    $list = New-Object System.Windows.Forms.CheckedListBox
    $list.Location = New-Object System.Drawing.Point(10, 10)
    $list.Size = New-Object System.Drawing.Size(470, 240)
    foreach ($b in $books) { $list.Items.Add($b) | Out-Null }
    $form.Controls.Add($list)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = "Remove Selected from Config"
    $ok.Location = New-Object System.Drawing.Point(270, 260)
    $ok.Size = New-Object System.Drawing.Size(210, 30)
    $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $form.Controls.Add($ok)

    if ($form.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

    $removed = 0
    foreach ($idx in $list.CheckedIndices) {
        $name = $list.Items[$idx]
        $config.Books.PSObject.Properties.Remove($name)
        $removed++
    }

    Save-PmConfig -Depth 6
    Write-Log "Removed $removed book(s) from config. Files on disk preserved."

    [System.Windows.Forms.MessageBox]::Show(
        "Removed $removed book(s) from config. The downloaded files were left on disk.",
        "Books Removed",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information)
}

function Remove-SameDayPartsRoom {
    param($config)

    if (-not $config.SameDayPartsRooms -or $config.SameDayPartsRooms.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("No Same Day sites configured.", "Nothing to Remove")
        return
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Remove Same Day Parts Room Site"
    $form.Size = New-Object System.Drawing.Size(500, 350)
    $form.StartPosition = 'CenterScreen'

    $list = New-Object System.Windows.Forms.CheckedListBox
    $list.Location = New-Object System.Drawing.Point(10, 10)
    $list.Size = New-Object System.Drawing.Size(470, 240)
    foreach ($s in $config.SameDayPartsRooms) {
        $list.Items.Add("$($s.SiteID)   $($s.FullName)") | Out-Null
    }
    $form.Controls.Add($list)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = "Remove Selected"
    $ok.Location = New-Object System.Drawing.Point(270, 260)
    $ok.Size = New-Object System.Drawing.Size(210, 30)
    $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $form.Controls.Add($ok)

    if ($form.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

    $keep = @()
    $remove = @{}
    foreach ($idx in $list.CheckedIndices) {
        $remove[$config.SameDayPartsRooms[$idx].SiteID] = $true
    }
    foreach ($s in $config.SameDayPartsRooms) {
        if (-not $remove.ContainsKey($s.SiteID)) { $keep += $s }
    }
    $config.SameDayPartsRooms = $keep

    Save-PmConfig
    Write-Log "Removed $($remove.Count) Same Day site(s) from config. Files preserved."

    [System.Windows.Forms.MessageBox]::Show(
        "Removed $($remove.Count) site(s) from config. The cached CSVs were left on disk.",
        "Sites Removed",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information)
}

################################################################################
#                           Needs Category                                     #
################################################################################

# Ensure RootDirectory is set
if (-not $config.RootDirectory) {
    $config.RootDirectory = $PSScriptRoot
}

# Ensure all required paths are set
$requiredPaths = @('RootDirectory', 'PartsRoomDirectory', 'DropdownCsvsDirectory', 'PartsBooksDirectory')
foreach ($path in $requiredPaths) {
    if (-not $config.$path) {
        Write-Log "Error: $path is not set in the configuration"
        throw "$path is missing from the configuration"
    }
}

$script:unacknowledgedEntries = @{}



# Define and set default paths if not specified in config
$defaultPaths = @{
    PartsRoomDirectory = "PartsRoom"
    PartsBooksDirectory = "PartsBooks"
    DropdownCsvsDirectory = "DropdownCsvs"
}

$configUpdated = $false

foreach ($key in $defaultPaths.Keys) {
    if (-not $config.$key) {
        $config | Add-Member -NotePropertyName $key -NotePropertyValue (Join-Path $config.RootDirectory $defaultPaths[$key])
        $configUpdated = $true
    }
}

# Check and create required directories
$requiredDirs = @($config.PartsRoomDirectory, $config.PartsBooksDirectory, $config.DropdownCsvsDirectory)

# Save updated config if changes were made
if ($configUpdated) {
    Save-PmConfig
    Write-Log "Config file updated with default paths"
}

################################################################################
#                           Main Execution                                     #
################################################################################

# Function to create and show the main form
function Show-MainForm {
    if (-not (Test-Path $script:configPath)) {
        $suggested = Join-Path $PSScriptRoot 'PartsMgmt'
        $ok = Show-InstallationWizard -InitialRoot $suggested
        if (-not $ok) { return }
        $script:config = Get-Content -Path $script:configPath -Raw | ConvertFrom-Json
		$global:PMConfig = $script:config
    }

    # Warm the C# search index on a background thread while the UI builds.
    try { Start-PmSearchIndexWarm } catch { }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Parts Management System'
    $form.Size = New-Object System.Drawing.Size(1280, 900)
    # Resizable from ~2.6" x 3.9" up to full screen (responsive layout engine
    # scales every tab to whatever size the window becomes).
    $form.MinimumSize = New-Object System.Drawing.Size(240, 360)
    $form.StartPosition = 'CenterScreen'
    $form.BackColor = [System.Drawing.Color]::FromArgb(236,240,241)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $tabControl = New-Object System.Windows.Forms.TabControl
    $tabControl.Dock = 'Fill'
    $tabControl.Multiline = $true   # wrap tab headers when the window is tiny
    $tabControl.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    $tabControl.Padding = New-Object System.Drawing.Point(16, 6)
    $form.Controls.Add($tabControl)

    # ---- Parts Books Tab ----
    $partsBookTab = New-Object System.Windows.Forms.TabPage
    $partsBookTab.Text = "Parts Books"
    $partsBookTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $partsBookTab.Padding = New-Object System.Windows.Forms.Padding(12)
    $tabControl.TabPages.Add($partsBookTab)

    $partsBookPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $partsBookPanel.Dock = 'Fill'
    $partsBookPanel.FlowDirection = 'TopDown'
    $partsBookPanel.WrapContents = $false
    $partsBookPanel.AutoScroll = $true
    $partsBookPanel.BackColor = [System.Drawing.Color]::Transparent
    $partsBookTab.Controls.Add($partsBookPanel)

    # ---- Work Tracking Tab ----
    $workTrackingTab = New-Object System.Windows.Forms.TabPage
    $workTrackingTab.Text = "Work Tracking"
    $tabControl.TabPages.Add($workTrackingTab)
    Setup-WorkTrackingTab -parentTab $workTrackingTab

    # ---- Open Parts Room ----
	$openPartsRoomButton = New-Button "Open Parts Room" {
		$partsRoomFilePath = Get-ChildItem -Path $config.PartsRoomDirectory -Filter "*.xlsx" -File -ErrorAction SilentlyContinue |
							 Select-Object -First 1 -ExpandProperty FullName

		if ($partsRoomFilePath -and (Test-Path $partsRoomFilePath)) {
			Show-PmSpreadsheetViewer -Path $partsRoomFilePath
			return
		}

		$csvPath = Get-ChildItem -Path $config.PartsRoomDirectory -Filter "*.csv" -File -ErrorAction SilentlyContinue |
				   Select-Object -First 1 -ExpandProperty FullName

		if ($csvPath) {
			$ans = [System.Windows.Forms.MessageBox]::Show(
				"No Parts Room Excel file found.`r`n`r`nOpen the CSV in the built-in viewer instead?`r`n$csvPath",
				"Parts Room",
				[System.Windows.Forms.MessageBoxButtons]::YesNo,
				[System.Windows.Forms.MessageBoxIcon]::Question)
			if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
				Show-PmSpreadsheetViewer -Path $csvPath
			}
		} else {
			[System.Windows.Forms.MessageBox]::Show(
				"No Parts Room data found in:`r`n$($config.PartsRoomDirectory)`r`n`r`nRun 'Update Parts Room' from the Actions tab first.",
				"Parts Room",
				[System.Windows.Forms.MessageBoxButtons]::OK,
				[System.Windows.Forms.MessageBoxIcon]::Information)
		}
	} -Style 'Primary'
    $partsBookPanel.Controls.Add($openPartsRoomButton)

    # ---- Create Parts Book ----
    $createPartsBookButton = New-Button "Create Parts Book" {
        Show-PartsBookCreatorDialog
        # A newly created book must appear on this tab without a restart.
        Update-PmPartsBookButtons -Panel $partsBookPanel | Out-Null
        $form.Refresh()
    } -Style 'Primary'
    $partsBookPanel.Controls.Add($createPartsBookButton)

    # ---- Refresh Books (re-reads config; picks up newly created books) ----
    $refreshBooksButton = New-Button "Refresh Books" {
        $n = Update-PmPartsBookButtons -Panel $partsBookPanel
        if ($n -eq 0) {
            [System.Windows.Forms.MessageBox]::Show(
                "No new books found.`r`n`r`nBooks appear here once they are registered in Config.json and their CombinedSections folder exists.",
                "Parts Books", "OK", "Information")
        }
    } -Style 'Secondary'
    $partsBookPanel.Controls.Add($refreshBooksButton)

    # ---- Parts book views (excel-less: rendered from the section CSVs) ----
    # Every configured book with a CombinedSections folder gets a button —
    # including books that never had a .xlsx workbook generated.  The view
    # itself needs no Excel at all (the .xlsx is only an optional mirror).
    Update-PmPartsBookButtons -Panel $partsBookPanel | Out-Null

    # ---- Actions Tab ----
    $actionsTab = New-Object System.Windows.Forms.TabPage
    $actionsTab.Text = "Actions"
    $actionsTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $actionsTab.Padding = New-Object System.Windows.Forms.Padding(12)
    $tabControl.TabPages.Add($actionsTab)

    $actionsPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $actionsPanel.Dock = 'Fill'
    $actionsPanel.FlowDirection = 'TopDown'
    $actionsPanel.WrapContents = $false
    $actionsPanel.AutoScroll = $true
    $actionsPanel.BackColor = [System.Drawing.Color]::Transparent
    $actionsTab.Controls.Add($actionsPanel)

    # Search tab needs to exist before "Search for a Part" action can switch to it
    $searchTab = New-Object System.Windows.Forms.TabPage
    $searchTab.Text = "Search"
    $searchTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $searchTab.Padding = New-Object System.Windows.Forms.Padding(12)
    $tabControl.TabPages.Add($searchTab)
    Setup-SearchTab -parentTab $searchTab -config $config

    # ---- Settings Tab ----
    $settingsTab = New-Object System.Windows.Forms.TabPage
    $settingsTab.Text = "Settings"
    $settingsTab.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $settingsTab.Padding = New-Object System.Windows.Forms.Padding(12)
    $tabControl.TabPages.Add($settingsTab)
    Setup-SettingsTab -parentTab $settingsTab

    # Style per action
    $actionButtons = @(
        @{Text="Update Files";                   Action={ Update-AllFiles };                                      Style='Success' }
        @{Text="Update Parts Books";             Action={ Update-PartsBooks };                                    Style='Primary' }
        @{Text="Update Parts Room";              Action={ Update-PartsRoom };                                     Style='Primary' }
        @{Text="Look Up Work Orders";            Action={ Show-WorkOrderLookupDialog };                           Style='Primary' }
        @{Text="Search for a Part";              Action={ $tabControl.SelectedTab = $searchTab };                 Style='Primary' }
        @{Text="Make an MTSC Ticket";            Action={ Make-MTSCTicket };                                      Style='Secondary' }
        @{Text="Search Knowledge Base";          Action={ Search-KnowledgeBase };                                 Style='Secondary' }
        @{Text="Add Parts Book";                 Action={ Add-PartsBookFromCatalog -config $config };             Style='Success' }
        @{Text="Remove Parts Book";              Action={ Remove-PartsBook -config $config };                     Style='Danger' }
        @{Text="Add Same Day Parts Room";        Action={ Add-SameDayPartsRoom };                                 Style='Success' }
        @{Text="Remove Same Day Parts Room";     Action={ Remove-SameDayPartsRoom -config $config };              Style='Danger' }
        @{Text="Diagnostics → UI.log";           Action={
            try {
                Write-PmDiagnostics
                $logPath = Join-Path ((Get-Location).Path) 'UI.log'
                if (Test-Path $logPath) { Start-Process $logPath }
                else {
                    [System.Windows.Forms.MessageBox]::Show(
                        "Diagnostics written, but UI.log was not found at:`r`n$logPath",
                        "Diagnostics", "OK", "Warning")
                }
            } catch {
                [System.Windows.Forms.MessageBox]::Show("Diagnostics failed: $($_.Exception.Message)", "Diagnostics", "OK", "Error")
            }
        };                                                                                                        Style='Ghost' }
    )

    foreach ($actionButton in $actionButtons) {
        $button = New-Button $actionButton.Text $actionButton.Action -Style $actionButton.Style
        $actionsPanel.Controls.Add($button)
    }

    Write-Log "UI setup completed"
    # Capture otherwise-silent event-handler failures into UI.log.
    Initialize-PmErrorLogging
    # Responsive layout: rescale every tab when the window is resized
    # (2.6" x 3.9" minimum up to full screen).
    Initialize-ResponsiveLayout -Form $form
    # Apply the selected UI theme (Default / Dark / Postal).
    Apply-UiTheme -Root $form
    if ($global:PM_HEADLESS) { return $form }   # test hook — builds the whole UI without showing it
    $form.ShowDialog()
}


# Main execution
Show-MainForm
Write-Log "Application closed"
# Persist any buffered log lines (Write-Log is now batched).
Flush-PmLog















