param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [ValidateSet("auto", "flowchart", "sequence")]
    [string]$DiagramType = "auto",

    [string]$Title = "",

    [switch]$NoInferActivations,

    [switch]$ExportPng
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Get-FullPath {
    param([Parameter(Mandatory = $true)][string]$Path)
    if ([System.IO.Path]::IsPathRooted($Path)) {
        return [System.IO.Path]::GetFullPath($Path)
    }
    return [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $Path))
}

function Set-CellFormula {
    param(
        [Parameter(Mandatory = $true)]$Shape,
        [Parameter(Mandatory = $true)][string]$Cell,
        [Parameter(Mandatory = $true)][string]$Formula
    )
    try {
        $Shape.CellsU($Cell).FormulaU = $Formula
    } catch {
        # ShapeSheet cells vary by shape type; optional styling should not stop generation.
    }
}

function Set-TextCommon {
    param(
        [Parameter(Mandatory = $true)]$Shape,
        [double]$Size = 12,
        [bool]$Bold = $false,
        [ValidateSet("Left", "Center", "Right")] [string]$Align = "Center",
        [ValidateSet("Top", "Middle", "Bottom")] [string]$Valign = "Middle"
    )
    Set-CellFormula $Shape "Char.Font" "FONT(`"Arial`")"
    Set-CellFormula $Shape "Char.Size" ("{0} pt" -f $Size)
    if ($Bold) {
        Set-CellFormula $Shape "Char.Style" "1"
    } else {
        Set-CellFormula $Shape "Char.Style" "0"
    }

    $alignValue = switch ($Align) {
        "Left" { "0" }
        "Center" { "1" }
        "Right" { "2" }
    }
    $valignValue = switch ($Valign) {
        "Top" { "0" }
        "Middle" { "1" }
        "Bottom" { "2" }
    }

    Set-CellFormula $Shape "Para.HorzAlign" $alignValue
    Set-CellFormula $Shape "VerticalAlign" $valignValue
    Set-CellFormula $Shape "LeftMargin" "0.04 in"
    Set-CellFormula $Shape "RightMargin" "0.04 in"
    Set-CellFormula $Shape "TopMargin" "0.03 in"
    Set-CellFormula $Shape "BottomMargin" "0.03 in"
}

function Add-Box {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [double]$Left,
        [double]$Bottom,
        [double]$Right,
        [double]$Top,
        [string]$Text,
        [double]$TextSize = 12,
        [bool]$Bold = $false,
        [string]$Fill = "RGB(255,255,255)",
        [string]$Line = "RGB(8,42,120)"
    )
    $shape = $Page.DrawRectangle($Left, $Bottom, $Right, $Top)
    $shape.Text = $Text
    Set-CellFormula $shape "LineColor" $Line
    Set-CellFormula $shape "LineWeight" "1.25 pt"
    Set-CellFormula $shape "FillForegnd" $Fill
    Set-CellFormula $shape "FillPattern" "1"
    Set-CellFormula $shape "Rounding" "0.06 in"
    Set-TextCommon $shape $TextSize $Bold "Center" "Middle"
    return $shape
}

function Add-Text {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [double]$Left,
        [double]$Bottom,
        [double]$Right,
        [double]$Top,
        [string]$Text,
        [double]$TextSize = 10,
        [bool]$Bold = $false,
        [ValidateSet("Left", "Center", "Right")] [string]$Align = "Center",
        [ValidateSet("Top", "Middle", "Bottom")] [string]$Valign = "Middle"
    )
    $shape = $Page.DrawRectangle($Left, $Bottom, $Right, $Top)
    $shape.Text = $Text
    Set-CellFormula $shape "LinePattern" "0"
    Set-CellFormula $shape "FillPattern" "0"
    Set-TextCommon $shape $TextSize $Bold $Align $Valign
    return $shape
}

function Add-Line {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [double]$X1,
        [double]$Y1,
        [double]$X2,
        [double]$Y2,
        [bool]$EndArrow = $true,
        [bool]$BeginArrow = $false,
        [int]$LinePattern = 1
    )
    $shape = $Page.DrawLine($X1, $Y1, $X2, $Y2)
    Set-CellFormula $shape "LineColor" "RGB(0,0,0)"
    Set-CellFormula $shape "LineWeight" "1.1 pt"
    Set-CellFormula $shape "LinePattern" ([string]$LinePattern)
    if ($EndArrow) {
        Set-CellFormula $shape "EndArrow" "4"
        Set-CellFormula $shape "EndArrowSize" "2"
    }
    if ($BeginArrow) {
        Set-CellFormula $shape "BeginArrow" "4"
        Set-CellFormula $shape "BeginArrowSize" "2"
    }
    return $shape
}

function Add-ActivationBar {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [double]$CenterX,
        [double]$TopY,
        [double]$BottomY,
        [int]$Depth = 0
    )
    $barW = 0.13
    $offset = $Depth * 0.08
    $x = $CenterX + $offset
    if ($TopY -lt $BottomY) {
        $tmp = $TopY
        $TopY = $BottomY
        $BottomY = $tmp
    }
    if (($TopY - $BottomY) -lt 0.08) {
        $BottomY = $TopY - 0.08
    }
    $shape = $Page.DrawRectangle(($x - $barW / 2.0), $BottomY, ($x + $barW / 2.0), $TopY)
    Set-CellFormula $shape "LineColor" "RGB(0,0,0)"
    Set-CellFormula $shape "LineWeight" "0.8 pt"
    Set-CellFormula $shape "FillForegnd" "RGB(245,247,252)"
    Set-CellFormula $shape "FillPattern" "1"
    return $shape
}

function Clean-Label {
    param([string]$Value)
    $label = $Value.Trim()
    $label = $label -replace '(?i)<br\s*/?>', "`r`n"
    $label = $label -replace '\\n', "`r`n"
    if (($label.StartsWith('"') -and $label.EndsWith('"')) -or ($label.StartsWith("'") -and $label.EndsWith("'"))) {
        $label = $label.Substring(1, $label.Length - 2)
    }
    return $label
}

function Parse-NodeSpec {
    param([Parameter(Mandatory = $true)][string]$Spec)
    $s = $Spec.Trim().TrimEnd(";").Trim()
    $patterns = @(
        '^(?<id>[A-Za-z0-9_.:-]+)\s*\["(?<label>.*?)"\]$',
        "^(?<id>[A-Za-z0-9_.:-]+)\s*\['(?<label>.*?)'\]$",
        '^(?<id>[A-Za-z0-9_.:-]+)\s*\[(?<label>.*?)\]$',
        '^(?<id>[A-Za-z0-9_.:-]+)\s*\("(?<label>.*?)"\)$',
        "^(?<id>[A-Za-z0-9_.:-]+)\s*\('(?<label>.*?)'\)$",
        '^(?<id>[A-Za-z0-9_.:-]+)\s*\((?<label>.*?)\)$',
        '^(?<id>[A-Za-z0-9_.:-]+)\s*\{(?<label>.*?)\}$',
        '^(?<id>[A-Za-z0-9_.:-]+)$'
    )
    foreach ($pattern in $patterns) {
        if ($s -match $pattern) {
            $id = $Matches["id"]
            if ($Matches.ContainsKey("label") -and $null -ne $Matches["label"] -and $Matches["label"].Length -gt 0) {
                $label = Clean-Label $Matches["label"]
            } else {
                $label = $id
            }
            return [pscustomobject]@{ Id = $id; Label = $label }
        }
    }

    $fallbackId = ($s -replace '[^A-Za-z0-9_.:-]', '_').Trim("_")
    if ([string]::IsNullOrWhiteSpace($fallbackId)) {
        $fallbackId = "node"
    }
    return [pscustomobject]@{ Id = $fallbackId; Label = (Clean-Label $s) }
}

function Ensure-Node {
    param(
        [Parameter(Mandatory = $true)]$Nodes,
        [Parameter(Mandatory = $true)]$Node
    )
    if (-not $Nodes.Contains($Node.Id)) {
        $Nodes[$Node.Id] = [pscustomobject]@{
            Id = $Node.Id
            Label = $Node.Label
            Order = $Nodes.Count
        }
    } elseif ($Nodes[$Node.Id].Label -eq $Node.Id -and $Node.Label -ne $Node.Id) {
        $Nodes[$Node.Id].Label = $Node.Label
    }
}

function Get-MermaidLines {
    param([string]$Text)
    $normalized = $Text -replace "`r`n", "`n"
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($raw in $normalized.Split("`n")) {
        $line = $raw.Trim()
        if ($line -eq "" -or $line -eq '```' -or $line -eq '```mermaid') {
            continue
        }
        if ($line.StartsWith("%%")) {
            continue
        }
        $lines.Add($line)
    }
    return $lines
}

function Parse-Flowchart {
    param([Parameter(Mandatory = $true)]$Lines)

    $orientation = "TD"
    $nodes = [ordered]@{}
    $edges = New-Object System.Collections.Generic.List[object]

    foreach ($line in $Lines) {
        if ($line -match '^(graph|flowchart)\s+(?<dir>TD|TB|BT|LR|RL)\b') {
            $orientation = $Matches["dir"]
            continue
        }
        if ($line -match '^(classDef|class|style|click|linkStyle|subgraph|end)\b') {
            continue
        }

        $clean = ($line -replace '\s+%%.*$', '').Trim().TrimEnd(";").Trim()
        if ($clean -eq "") {
            continue
        }

        $edgePattern = '^(?<left>.+?)\s*(?<op>-->|---|-.->|==>|--x|--o|--)\s*(?:\|(?<label>[^|]+)\|)?\s*(?<right>.+)$'
        if ($clean -match $edgePattern) {
            $left = Parse-NodeSpec $Matches["left"]
            $right = Parse-NodeSpec $Matches["right"]
            Ensure-Node $nodes $left
            Ensure-Node $nodes $right
            $edgeLabel = ""
            if ($Matches.ContainsKey("label")) {
                $edgeLabel = Clean-Label $Matches["label"]
            }
            $edges.Add([pscustomobject]@{
                From = $left.Id
                To = $right.Id
                Label = $edgeLabel
                Pattern = $(if ($Matches["op"] -eq "-.->") { 2 } else { 1 })
                Arrow = $($Matches["op"] -ne "---" -and $Matches["op"] -ne "--")
            })
            continue
        }

        $node = Parse-NodeSpec $clean
        Ensure-Node $nodes $node
    }

    if ($nodes.Count -eq 0) {
        throw "No supported Mermaid flowchart nodes were found."
    }

    return [pscustomobject]@{
        Type = "flowchart"
        Orientation = $orientation
        Nodes = $nodes
        Edges = $edges
    }
}

function Parse-Sequence {
    param([Parameter(Mandatory = $true)]$Lines)

    $participants = [ordered]@{}
    $messages = New-Object System.Collections.Generic.List[object]
    $events = New-Object System.Collections.Generic.List[object]

    foreach ($line in $Lines) {
        if ($line -match '^sequenceDiagram\b' -or $line -match '^(autonumber|title)\b') {
            continue
        }
        if ($line -match '^(participant|actor)\s+(?<id>[A-Za-z0-9_.:-]+)(?:\s+as\s+(?<label>.+))?$') {
            $id = $Matches["id"]
            $label = $id
            if ($Matches.ContainsKey("label") -and $Matches["label"].Length -gt 0) {
                $label = Clean-Label $Matches["label"]
            }
            if (-not $participants.Contains($id)) {
                $participants[$id] = [pscustomobject]@{ Id = $id; Label = $label; Order = $participants.Count }
            }
            continue
        }
        if ($line -match '^activate\s+(?<id>[A-Za-z0-9_.:-]+)$') {
            $id = $Matches["id"]
            if (-not $participants.Contains($id)) {
                $participants[$id] = [pscustomobject]@{ Id = $id; Label = $id; Order = $participants.Count }
            }
            $events.Add([pscustomobject]@{ Kind = "Activate"; Id = $id })
            continue
        }
        if ($line -match '^deactivate\s+(?<id>[A-Za-z0-9_.:-]+)$') {
            $id = $Matches["id"]
            if (-not $participants.Contains($id)) {
                $participants[$id] = [pscustomobject]@{ Id = $id; Label = $id; Order = $participants.Count }
            }
            $events.Add([pscustomobject]@{ Kind = "Deactivate"; Id = $id })
            continue
        }
        if ($line -match '^(?<from>.+?)\s*(?<arrow>-{1,2}(?:>>|>|x|\)))(?<activation>[+-]?)\s*(?<to>[A-Za-z0-9_.:-]+)\s*:\s*(?<label>.*)$') {
            $from = $Matches["from"].Trim()
            $to = $Matches["to"]
            foreach ($id in @($from, $to)) {
                if (-not $participants.Contains($id)) {
                    $participants[$id] = [pscustomobject]@{ Id = $id; Label = $id; Order = $participants.Count }
                }
            }
            $message = [pscustomobject]@{
                From = $from
                To = $to
                Label = (Clean-Label $Matches["label"])
                Dashed = $Matches["arrow"].StartsWith("--")
                ActivateTarget = $($Matches["activation"] -eq "+")
                DeactivateSource = $($Matches["activation"] -eq "-")
            }
            $messages.Add($message)
            $events.Add([pscustomobject]@{ Kind = "Message"; Message = $message })
            continue
        }
    }

    if ($participants.Count -eq 0) {
        throw "No supported Mermaid sequence participants were found."
    }

    return [pscustomobject]@{
        Type = "sequence"
        Participants = $participants
        Messages = $messages
        Events = $events
    }
}

function Get-RectEdgePoint {
    param(
        [double]$CenterX,
        [double]$CenterY,
        [double]$Width,
        [double]$Height,
        [double]$TargetX,
        [double]$TargetY
    )
    $dx = $TargetX - $CenterX
    $dy = $TargetY - $CenterY
    if ([Math]::Abs($dx) -lt 0.0001 -and [Math]::Abs($dy) -lt 0.0001) {
        return [pscustomobject]@{ X = $CenterX; Y = $CenterY }
    }
    if ([Math]::Abs($dx) -lt 0.0001) {
        $scaleX = [double]::PositiveInfinity
    } else {
        $scaleX = ($Width / 2.0) / [Math]::Abs($dx)
    }
    if ([Math]::Abs($dy) -lt 0.0001) {
        $scaleY = [double]::PositiveInfinity
    } else {
        $scaleY = ($Height / 2.0) / [Math]::Abs($dy)
    }
    $scale = [Math]::Min($scaleX, $scaleY)
    return [pscustomobject]@{
        X = $CenterX + ($dx * $scale)
        Y = $CenterY + ($dy * $scale)
    }
}

function Render-Flowchart {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [Parameter(Mandatory = $true)]$Model,
        [string]$Title
    )

    $nodes = $Model.Nodes
    $edges = $Model.Edges
    $boxW = 1.85
    $boxH = 0.72
    $nodeGap = 0.7
    $rankGap = 1.0
    $margin = 0.65

    $adj = @{}
    $indeg = @{}
    foreach ($id in $nodes.Keys) {
        $adj[$id] = New-Object System.Collections.Generic.List[string]
        $indeg[$id] = 0
    }
    foreach ($edge in $edges) {
        if ($adj.ContainsKey($edge.From) -and $indeg.ContainsKey($edge.To)) {
            $adj[$edge.From].Add($edge.To)
            $indeg[$edge.To] = $indeg[$edge.To] + 1
        }
    }

    $ranks = @{}
    $queue = New-Object System.Collections.Generic.Queue[string]
    foreach ($id in $nodes.Keys) {
        if ($indeg[$id] -eq 0) {
            $queue.Enqueue($id)
            $ranks[$id] = 0
        }
    }
    if ($queue.Count -eq 0) {
        foreach ($id in $nodes.Keys) {
            $ranks[$id] = 0
        }
    } else {
        while ($queue.Count -gt 0) {
            $id = $queue.Dequeue()
            foreach ($next in $adj[$id]) {
                $candidate = $ranks[$id] + 1
                if (-not $ranks.ContainsKey($next) -or $ranks[$next] -lt $candidate) {
                    $ranks[$next] = $candidate
                }
                $indeg[$next] = $indeg[$next] - 1
                if ($indeg[$next] -eq 0) {
                    $queue.Enqueue($next)
                }
            }
        }
        foreach ($id in $nodes.Keys) {
            if (-not $ranks.ContainsKey($id)) {
                $ranks[$id] = 0
            }
        }
    }

    $maxRank = 0
    foreach ($rank in $ranks.Values) {
        if ($rank -gt $maxRank) {
            $maxRank = $rank
        }
    }
    $rankGroups = @{}
    foreach ($id in $nodes.Keys) {
        $rank = $ranks[$id]
        if (-not $rankGroups.ContainsKey($rank)) {
            $rankGroups[$rank] = New-Object System.Collections.Generic.List[string]
        }
        $rankGroups[$rank].Add($id)
    }

    $maxGroup = 1
    foreach ($group in $rankGroups.Values) {
        if ($group.Count -gt $maxGroup) {
            $maxGroup = $group.Count
        }
    }

    $horizontal = $Model.Orientation -eq "LR" -or $Model.Orientation -eq "RL"
    if ($horizontal) {
        $pageW = [Math]::Max(7.5, ($margin * 2) + (($maxRank + 1) * $boxW) + ($maxRank * $rankGap))
        $pageH = [Math]::Max(5.0, ($margin * 2) + ($maxGroup * $boxH) + (($maxGroup - 1) * $nodeGap) + 0.6)
    } else {
        $pageW = [Math]::Max(7.5, ($margin * 2) + ($maxGroup * $boxW) + (($maxGroup - 1) * $nodeGap))
        $pageH = [Math]::Max(5.0, ($margin * 2) + (($maxRank + 1) * $boxH) + ($maxRank * $rankGap) + 0.7)
    }
    $Page.PageSheet.CellsU("PageWidth").FormulaU = ("{0} in" -f $pageW)
    $Page.PageSheet.CellsU("PageHeight").FormulaU = ("{0} in" -f $pageH)

    if (-not [string]::IsNullOrWhiteSpace($Title)) {
        [void](Add-Text $Page 0.5 ($pageH - 0.45) ($pageW - 0.5) ($pageH - 0.08) $Title 16 $true "Center" "Middle")
    }

    $positions = @{}
    for ($rank = 0; $rank -le $maxRank; $rank++) {
        if (-not $rankGroups.ContainsKey($rank)) {
            continue
        }
        $group = $rankGroups[$rank]
        if ($horizontal) {
            if ($Model.Orientation -eq "RL") {
                $x = $pageW - $margin - ($boxW / 2.0) - ($rank * ($boxW + $rankGap))
            } else {
                $x = $margin + ($boxW / 2.0) + ($rank * ($boxW + $rankGap))
            }
            $totalH = ($group.Count * $boxH) + (($group.Count - 1) * $nodeGap)
            $startY = (($pageH - $totalH) / 2.0) + ($boxH / 2.0)
            for ($i = 0; $i -lt $group.Count; $i++) {
                $id = $group[$i]
                $y = $pageH - ($startY + ($i * ($boxH + $nodeGap)))
                $positions[$id] = [pscustomobject]@{ X = $x; Y = $y }
            }
        } else {
            $y = $pageH - $margin - ($boxH / 2.0) - ($rank * ($boxH + $rankGap))
            if ($Model.Orientation -eq "BT") {
                $y = $margin + ($boxH / 2.0) + ($rank * ($boxH + $rankGap))
            }
            $totalW = ($group.Count * $boxW) + (($group.Count - 1) * $nodeGap)
            $startX = (($pageW - $totalW) / 2.0) + ($boxW / 2.0)
            for ($i = 0; $i -lt $group.Count; $i++) {
                $id = $group[$i]
                $x = $startX + ($i * ($boxW + $nodeGap))
                $positions[$id] = [pscustomobject]@{ X = $x; Y = $y }
            }
        }
    }

    foreach ($id in $nodes.Keys) {
        $p = $positions[$id]
        [void](Add-Box $Page ($p.X - $boxW / 2.0) ($p.Y - $boxH / 2.0) ($p.X + $boxW / 2.0) ($p.Y + $boxH / 2.0) $nodes[$id].Label 11 $false)
    }

    foreach ($edge in $edges) {
        if (-not $positions.ContainsKey($edge.From) -or -not $positions.ContainsKey($edge.To)) {
            continue
        }
        $from = $positions[$edge.From]
        $to = $positions[$edge.To]
        $start = Get-RectEdgePoint $from.X $from.Y $boxW $boxH $to.X $to.Y
        $end = Get-RectEdgePoint $to.X $to.Y $boxW $boxH $from.X $from.Y
        [void](Add-Line $Page $start.X $start.Y $end.X $end.Y $edge.Arrow $false $edge.Pattern)
        if (-not [string]::IsNullOrWhiteSpace($edge.Label)) {
            $mx = ($start.X + $end.X) / 2.0
            $my = ($start.Y + $end.Y) / 2.0
            [void](Add-Text $Page ($mx - 0.55) ($my + 0.05) ($mx + 0.55) ($my + 0.34) $edge.Label 8 $false "Center" "Middle")
        }
    }
}

function Render-Sequence {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [Parameter(Mandatory = $true)]$Model,
        [string]$Title
    )

    $participants = @($Model.Participants.Values | Sort-Object Order)
    $messages = $Model.Messages
    $events = $Model.Events
    $n = $participants.Count
    $leftMargin = 0.75
    $rightMargin = 0.75
    $topMargin = 0.75
    $bottomMargin = 0.65
    $boxW = 1.45
    $boxH = 0.44
    $stepY = 0.56
    $pageW = [Math]::Max(8.5, $leftMargin + $rightMargin + (($n - 1) * 2.0) + $boxW)
    $pageH = [Math]::Max(5.5, $topMargin + $bottomMargin + 1.1 + ($messages.Count * $stepY) + 0.8)
    $Page.PageSheet.CellsU("PageWidth").FormulaU = ("{0} in" -f $pageW)
    $Page.PageSheet.CellsU("PageHeight").FormulaU = ("{0} in" -f $pageH)

    if (-not [string]::IsNullOrWhiteSpace($Title)) {
        [void](Add-Text $Page 0.5 ($pageH - 0.42) ($pageW - 0.5) ($pageH - 0.08) $Title 16 $true "Center" "Middle")
    }

    $xById = @{}
    $usableW = $pageW - $leftMargin - $rightMargin - $boxW
    for ($i = 0; $i -lt $participants.Count; $i++) {
        if ($participants.Count -eq 1) {
            $x = $pageW / 2.0
        } else {
            $x = $leftMargin + ($boxW / 2.0) + (($usableW / ($participants.Count - 1)) * $i)
        }
        $xById[$participants[$i].Id] = $x
        [void](Add-Box $Page ($x - $boxW / 2.0) ($pageH - $topMargin - $boxH) ($x + $boxW / 2.0) ($pageH - $topMargin) $participants[$i].Label 10 $true)
        [void](Add-Line $Page $x ($pageH - $topMargin - $boxH) $x $bottomMargin $false $false 2)
    }

    $y = $pageH - $topMargin - $boxH - 0.45
    $messageRows = New-Object System.Collections.Generic.List[object]
    foreach ($message in $messages) {
        $messageRows.Add([pscustomobject]@{ Message = $message; Y = $y })
        $y -= $stepY
    }

    $yByMessage = @{}
    foreach ($row in $messageRows) {
        $yByMessage[$row.Message] = $row.Y
    }

    $hasExplicitActivation = $false
    foreach ($event in $events) {
        if ($event.Kind -eq "Activate" -or $event.Kind -eq "Deactivate") {
            $hasExplicitActivation = $true
            break
        }
        if ($event.Kind -eq "Message" -and ($event.Message.ActivateTarget -or $event.Message.DeactivateSource)) {
            $hasExplicitActivation = $true
            break
        }
    }

    $inferActivations = (-not $NoInferActivations) -and (-not $hasExplicitActivation)
    $segments = New-Object System.Collections.Generic.List[object]
    $activeStacks = @{}
    foreach ($p in $participants) {
        $activeStacks[$p.Id] = New-Object System.Collections.Generic.Stack[object]
    }

    function Start-Activation {
        param([string]$Id, [double]$AtY)
        if (-not $activeStacks.ContainsKey($Id)) {
            return
        }
        $depth = $activeStacks[$Id].Count
        $activeStacks[$Id].Push([pscustomobject]@{ TopY = $AtY; Depth = $depth })
    }

    function Stop-Activation {
        param([string]$Id, [double]$AtY)
        if (-not $activeStacks.ContainsKey($Id) -or $activeStacks[$Id].Count -eq 0) {
            return
        }
        $start = $activeStacks[$Id].Pop()
        $segments.Add([pscustomobject]@{ Id = $Id; TopY = $start.TopY; BottomY = $AtY; Depth = $start.Depth })
    }

    $lastMessageY = $pageH - $topMargin - $boxH - 0.45
    foreach ($event in $events) {
        if ($event.Kind -eq "Message") {
            $lastMessageY = $yByMessage[$event.Message]
            if ($inferActivations) {
                if ($event.Message.Dashed) {
                    Stop-Activation $event.Message.From ($lastMessageY - 0.08)
                } else {
                    Start-Activation $event.Message.To ($lastMessageY + 0.08)
                }
            } else {
                if ($event.Message.ActivateTarget) {
                    Start-Activation $event.Message.To ($lastMessageY + 0.08)
                }
                if ($event.Message.DeactivateSource) {
                    Stop-Activation $event.Message.From ($lastMessageY - 0.08)
                }
            }
            continue
        }
        if ($event.Kind -eq "Activate") {
            Start-Activation $event.Id ($lastMessageY + 0.16)
            continue
        }
        if ($event.Kind -eq "Deactivate") {
            Stop-Activation $event.Id ($lastMessageY - 0.16)
            continue
        }
    }

    foreach ($p in $participants) {
        while ($activeStacks[$p.Id].Count -gt 0) {
            Stop-Activation $p.Id ($bottomMargin + 0.18)
        }
    }

    foreach ($segment in $segments) {
        [void](Add-ActivationBar $Page $xById[$segment.Id] $segment.TopY $segment.BottomY $segment.Depth)
    }

    function Get-MessageEndpointX {
        param(
            [string]$Id,
            [double]$AtY,
            [int]$Direction
        )
        $baseX = $xById[$Id]
        $barHalf = 0.065
        $bestDepth = -1
        foreach ($segment in $segments) {
            if ($segment.Id -ne $Id) {
                continue
            }
            if ($AtY -le $segment.TopY -and $AtY -ge $segment.BottomY -and $segment.Depth -gt $bestDepth) {
                $bestDepth = $segment.Depth
            }
        }
        if ($bestDepth -lt 0) {
            return $baseX
        }
        $barCenter = $baseX + ($bestDepth * 0.08)
        if ($Direction -ge 0) {
            return $barCenter + $barHalf
        }
        return $barCenter - $barHalf
    }

    foreach ($message in $messages) {
        $y = $yByMessage[$message]
        $fromBaseX = $xById[$message.From]
        $toBaseX = $xById[$message.To]
        $pattern = $(if ($message.Dashed) { 2 } else { 1 })
        if ([Math]::Abs($fromBaseX - $toBaseX) -lt 0.0001) {
            $x1 = Get-MessageEndpointX $message.From $y 1
            $loopX = $x1 + 0.75
            [void](Add-Line $Page $x1 $y $loopX $y $false $false $pattern)
            [void](Add-Line $Page $loopX $y $loopX ($y - 0.22) $false $false $pattern)
            [void](Add-Line $Page $loopX ($y - 0.22) $x1 ($y - 0.22) $true $false $pattern)
            [void](Add-Text $Page ($x1 + 0.10) ($y + 0.05) ($loopX + 0.9) ($y + 0.31) $message.Label 8 $false "Left" "Middle")
        } else {
            $direction = $(if ($toBaseX -gt $fromBaseX) { 1 } else { -1 })
            $x1 = Get-MessageEndpointX $message.From $y $direction
            $x2 = Get-MessageEndpointX $message.To $y (-1 * $direction)
            [void](Add-Line $Page $x1 $y $x2 $y $true $false $pattern)
            $left = [Math]::Min($x1, $x2)
            $right = [Math]::Max($x1, $x2)
            [void](Add-Text $Page ($left + 0.05) ($y + 0.05) ($right - 0.05) ($y + 0.31) $message.Label 8 $false "Center" "Middle")
        }
    }
}

$inputFull = Get-FullPath $InputPath
$outputFull = Get-FullPath $OutputPath
if (-not (Test-Path -LiteralPath $inputFull)) {
    throw "Input file not found: $inputFull"
}
$outDir = Split-Path -Parent $outputFull
if (-not (Test-Path -LiteralPath $outDir)) {
    [void][System.IO.Directory]::CreateDirectory($outDir)
}

$content = Get-Content -LiteralPath $inputFull -Raw -Encoding UTF8
$lines = Get-MermaidLines $content
if ($lines.Count -eq 0) {
    throw "Input file does not contain Mermaid content."
}

if ($DiagramType -eq "auto") {
    $first = $lines[0]
    if ($first -match '^sequenceDiagram\b') {
        $DiagramType = "sequence"
    } elseif ($first -match '^(graph|flowchart)\b') {
        $DiagramType = "flowchart"
    } else {
        throw "Could not auto-detect Mermaid type. Use -DiagramType flowchart or -DiagramType sequence."
    }
}

if ([string]::IsNullOrWhiteSpace($Title)) {
    $Title = [System.IO.Path]::GetFileNameWithoutExtension($inputFull)
}

$model = if ($DiagramType -eq "sequence") {
    Parse-Sequence $lines
} else {
    Parse-Flowchart $lines
}

$visio = $null
$document = $null
try {
    $visio = New-Object -ComObject Visio.Application
    $visio.Visible = $false
    $visio.AlertResponse = 1
    $document = $visio.Documents.Add("")
    $page = $visio.ActivePage
    $page.Name = [System.IO.Path]::GetFileNameWithoutExtension($outputFull)

    if ($model.Type -eq "sequence") {
        Render-Sequence $page $model $Title
    } else {
        Render-Flowchart $page $model $Title
    }

    $document.SaveAs($outputFull)
    Write-Output ("VSDX={0}" -f $outputFull)
    if ($ExportPng) {
        $pngPath = [System.IO.Path]::ChangeExtension($outputFull, ".png")
        $page.Export($pngPath)
        Write-Output ("PNG={0}" -f $pngPath)
    }
} finally {
    if ($null -ne $document) {
        $document.Close()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($document)
    }
    if ($null -ne $visio) {
        $visio.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($visio)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
