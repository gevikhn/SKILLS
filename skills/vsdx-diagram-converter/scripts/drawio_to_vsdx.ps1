param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [double]$Scale = 0.01,

    [double]$Margin = 0.3,

    [switch]$ExportPng
)

Set-StrictMode -Off
$ErrorActionPreference = "Stop"

function Get-FullPath {
    param([Parameter(Mandatory = $true)][string]$Path)
    if ([System.IO.Path]::IsPathRooted($Path)) {
        return [System.IO.Path]::GetFullPath($Path)
    }
    return [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $Path))
}

function Get-StyleMap {
    param([string]$Style)
    $map = @{}
    if ([string]::IsNullOrWhiteSpace($Style)) {
        return $map
    }
    foreach ($part in ($Style -split ';')) {
        $p = $part.Trim()
        if ($p -eq "") {
            continue
        }
        $idx = $p.IndexOf('=')
        if ($idx -ge 0) {
            $map[$p.Substring(0, $idx)] = $p.Substring($idx + 1)
        } else {
            $map[$p] = "1"
        }
    }
    return $map
}

function Get-StyleValue {
    param(
        [Parameter(Mandatory = $true)]$Map,
        [Parameter(Mandatory = $true)][string]$Key,
        [object]$Default = $null
    )
    if ($Map.ContainsKey($Key)) {
        return $Map[$Key]
    }
    return $Default
}

function Convert-Label {
    param([string]$Value)
    if ($null -eq $Value) {
        return ""
    }
    $text = [System.Net.WebUtility]::HtmlDecode($Value)
    $text = $text -replace '(?i)<br\s*/?>', "`r`n"
    $text = $text -replace '(?i)</div>\s*<div>', "`r`n"
    $text = $text -replace '<[^>]+>', ''
    $text = $text -replace "`n", "`r`n"
    $text = $text -replace "(`r`n){2,}", "`r`n"
    return $text.Trim()
}

function Convert-ColorFormula {
    param(
        [string]$Color,
        [string]$Default = "RGB(0,0,0)"
    )
    if ([string]::IsNullOrWhiteSpace($Color) -or $Color -eq "none") {
        return $Default
    }
    if ($Color -match '^#(?<r>[0-9a-fA-F]{2})(?<g>[0-9a-fA-F]{2})(?<b>[0-9a-fA-F]{2})$') {
        $r = [Convert]::ToInt32($Matches["r"], 16)
        $g = [Convert]::ToInt32($Matches["g"], 16)
        $b = [Convert]::ToInt32($Matches["b"], 16)
        return "RGB($r,$g,$b)"
    }
    return $Default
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
        # ShapeSheet cells differ across Visio shape types. Optional styling should not fail export.
    }
}

function Set-TextCommon {
    param(
        [Parameter(Mandatory = $true)]$Shape,
        [double]$Size = 8.5,
        [bool]$Bold = $false,
        [ValidateSet("Left", "Center", "Right")][string]$Align = "Center",
        [ValidateSet("Top", "Middle", "Bottom")][string]$Valign = "Middle"
    )
    Set-CellFormula $Shape "Char.Font" "FONT(`"Microsoft YaHei`")"
    Set-CellFormula $Shape "Char.Size" ("{0:0.###} pt" -f $Size)
    Set-CellFormula $Shape "Char.Style" ($(if ($Bold) { "1" } else { "0" }))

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
    Set-CellFormula $Shape "LeftMargin" "0.02 in"
    Set-CellFormula $Shape "RightMargin" "0.02 in"
    Set-CellFormula $Shape "TopMargin" "0.015 in"
    Set-CellFormula $Shape "BottomMargin" "0.015 in"
}

function Get-FontSize {
    param($StyleMap, [double]$Default = 8.5)
    $fontSize = Get-StyleValue $StyleMap "fontSize" $null
    if ($null -ne $fontSize -and $fontSize -match '^-?\d+(\.\d+)?$') {
        return [Math]::Max(6.0, ([double]$fontSize * 0.75))
    }
    return $Default
}

function Set-LineStyle {
    param(
        [Parameter(Mandatory = $true)]$Shape,
        [Parameter(Mandatory = $true)]$StyleMap
    )
    $lineColor = Convert-ColorFormula (Get-StyleValue $StyleMap "strokeColor" "#000000")
    Set-CellFormula $Shape "LineColor" $lineColor

    $weight = 0.75
    $strokeWidth = Get-StyleValue $StyleMap "strokeWidth" $null
    if ($null -ne $strokeWidth -and $strokeWidth -match '^-?\d+(\.\d+)?$') {
        $weight = [Math]::Max(0.4, [double]$strokeWidth * 0.75)
    }
    Set-CellFormula $Shape "LineWeight" ("{0:0.###} pt" -f $weight)

    if ((Get-StyleValue $StyleMap "dashed" "0") -eq "1") {
        $dash = Get-StyleValue $StyleMap "dashPattern" ""
        if ($dash -eq "1 3") {
            Set-CellFormula $Shape "LinePattern" "3"
        } else {
            Set-CellFormula $Shape "LinePattern" "2"
        }
    } else {
        Set-CellFormula $Shape "LinePattern" "1"
    }
}

function Get-MxPoint {
    param($Point)
    if ($null -eq $Point) {
        return $null
    }
    return [pscustomobject]@{
        X = [double]$Point.x
        Y = [double]$Point.y
    }
}

$inputFull = Get-FullPath $InputPath
$outputFull = Get-FullPath $OutputPath
if (-not (Test-Path -LiteralPath $inputFull)) {
    throw "Input file not found: $inputFull"
}

$xml = [xml](Get-Content -LiteralPath $inputFull -Raw -Encoding UTF8)
$cells = @($xml.mxfile.diagram.mxGraphModel.root.mxCell)
$cellsById = @{}
foreach ($cell in $cells) {
    $cellsById[$cell.id] = $cell
}

$absCache = @{}
function Get-AbsRect {
    param([Parameter(Mandatory = $true)][string]$Id)
    if ($absCache.ContainsKey($Id)) {
        return $absCache[$Id]
    }
    if (-not $cellsById.ContainsKey($Id)) {
        throw "Unknown cell id: $Id"
    }
    $cell = $cellsById[$Id]
    $geometry = $cell.mxGeometry
    $x = 0.0
    $y = 0.0
    $w = 0.0
    $h = 0.0
    if ($null -ne $geometry) {
        if ($geometry.x -ne $null -and $geometry.x -ne "") { $x = [double]$geometry.x }
        if ($geometry.y -ne $null -and $geometry.y -ne "") { $y = [double]$geometry.y }
        if ($geometry.width -ne $null -and $geometry.width -ne "") { $w = [double]$geometry.width }
        if ($geometry.height -ne $null -and $geometry.height -ne "") { $h = [double]$geometry.height }
    }
    if ($cell.parent -and $cell.parent -ne "1" -and $cellsById.ContainsKey($cell.parent)) {
        $parentStyle = [string]$cellsById[$cell.parent].style
        if ($parentStyle -notlike "edgeLabel*" -and [string]$cellsById[$cell.parent].edge -ne "1") {
            $parent = Get-AbsRect $cell.parent
            $x += $parent.X
            $y += $parent.Y
        }
    }
    $rect = [pscustomobject]@{ X = $x; Y = $y; W = $w; H = $h }
    $absCache[$Id] = $rect
    return $rect
}

function Get-ConnectionPoint {
    param(
        [string]$CellId,
        [Parameter(Mandatory = $true)]$StyleMap,
        [ValidateSet("source", "target")][string]$Role,
        $Fallback
    )
    if (-not [string]::IsNullOrWhiteSpace($CellId) -and $cellsById.ContainsKey($CellId)) {
        $rect = Get-AbsRect $CellId
        $prefix = if ($Role -eq "source") { "exit" } else { "entry" }
        $fx = Get-StyleValue $StyleMap ($prefix + "X") $null
        $fy = Get-StyleValue $StyleMap ($prefix + "Y") $null
        if ($null -ne $fx -and $null -ne $fy -and $fx -match '^-?\d+(\.\d+)?$' -and $fy -match '^-?\d+(\.\d+)?$') {
            return [pscustomobject]@{
                X = $rect.X + ([double]$fx * $rect.W)
                Y = $rect.Y + ([double]$fy * $rect.H)
            }
        }
        return [pscustomobject]@{
            X = $rect.X + ($rect.W / 2.0)
            Y = $rect.Y + ($rect.H / 2.0)
        }
    }
    return $Fallback
}

$extentPoints = New-Object System.Collections.Generic.List[object]
foreach ($cell in $cells) {
    $style = [string]$cell.style
    if ([string]$cell.vertex -eq "1" -and $style -notlike "edgeLabel*") {
        $r = Get-AbsRect $cell.id
        $extentPoints.Add([pscustomobject]@{ X = $r.X; Y = $r.Y })
        $extentPoints.Add([pscustomobject]@{ X = $r.X + $r.W; Y = $r.Y + $r.H })
    }
    if ([string]$cell.edge -eq "1") {
        foreach ($point in $cell.mxGeometry.SelectNodes(".//mxPoint")) {
            $p = Get-MxPoint $point
            if ($null -ne $p) {
                $extentPoints.Add($p)
            }
        }
    }
}

if ($extentPoints.Count -eq 0) {
    throw "No diagram geometry found."
}

$minX = ($extentPoints | Measure-Object -Property X -Minimum).Minimum
$maxX = ($extentPoints | Measure-Object -Property X -Maximum).Maximum
$minY = ($extentPoints | Measure-Object -Property Y -Minimum).Minimum
$maxY = ($extentPoints | Measure-Object -Property Y -Maximum).Maximum

function To-VisioX {
    param([double]$X)
    return $Margin + (($X - $minX) * $Scale)
}

function To-VisioY {
    param([double]$Y)
    return $Margin + (($maxY - $Y) * $Scale)
}

function Get-VisioRect {
    param([Parameter(Mandatory = $true)]$Rect)
    return [pscustomobject]@{
        Left = To-VisioX $Rect.X
        Right = To-VisioX ($Rect.X + $Rect.W)
        Top = To-VisioY $Rect.Y
        Bottom = To-VisioY ($Rect.Y + $Rect.H)
    }
}

function Add-TextOnly {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [Parameter(Mandatory = $true)]$Rect,
        [string]$Text,
        [double]$Size = 8.0,
        [bool]$Bold = $false
    )
    $v = Get-VisioRect $Rect
    $shape = $Page.DrawRectangle($v.Left, $v.Bottom, $v.Right, $v.Top)
    $shape.Text = $Text
    Set-CellFormula $shape "LinePattern" "0"
    Set-CellFormula $shape "FillPattern" "0"
    Set-TextCommon $shape $Size $Bold "Center" "Middle"
    return $shape
}

function Add-BoxShape {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [Parameter(Mandatory = $true)]$Rect,
        [string]$Text,
        [Parameter(Mandatory = $true)]$StyleMap
    )
    $v = Get-VisioRect $Rect
    $shape = $Page.DrawRectangle($v.Left, $v.Bottom, $v.Right, $v.Top)
    $shape.Text = $Text
    Set-LineStyle $shape $StyleMap

    if ((Get-StyleValue $StyleMap "rounded" "0") -eq "1") {
        Set-CellFormula $shape "Rounding" "0.08 in"
    } else {
        Set-CellFormula $shape "Rounding" "0 in"
    }

    $fill = Get-StyleValue $StyleMap "fillColor" $null
    if ($fill -eq "none" -or (Get-StyleValue $StyleMap "dashed" "0") -eq "1" -or [string]::IsNullOrWhiteSpace($Text)) {
        Set-CellFormula $shape "FillPattern" "0"
    } else {
        Set-CellFormula $shape "FillForegnd" (Convert-ColorFormula $fill "RGB(255,255,255)")
        Set-CellFormula $shape "FillPattern" "1"
    }

    Set-TextCommon $shape (Get-FontSize $StyleMap 8.5) $false "Center" "Middle"

    if ((Get-StyleValue $StyleMap "textDirection" "") -eq "vertical-rl") {
        Set-TextCommon $shape (Get-FontSize $StyleMap 20.0) $false "Center" "Middle"
        Set-CellFormula $shape "TxtWidth" "Height"
        Set-CellFormula $shape "TxtHeight" "Width"
        Set-CellFormula $shape "TxtPinX" "Width*0.5"
        Set-CellFormula $shape "TxtPinY" "Height*0.5"
        Set-CellFormula $shape "TxtAngle" "-90 deg"
    }

    return $shape
}

function Get-EdgePoints {
    param([Parameter(Mandatory = $true)]$Cell)
    $styleMap = Get-StyleMap ([string]$Cell.style)
    $sourcePoint = $null
    $targetPoint = $null
    $points = New-Object System.Collections.Generic.List[object]

    foreach ($point in $Cell.mxGeometry.SelectNodes("./mxPoint")) {
        if ($point.as -eq "sourcePoint") { $sourcePoint = Get-MxPoint $point }
        if ($point.as -eq "targetPoint") { $targetPoint = Get-MxPoint $point }
    }
    $sourcePoint = Get-ConnectionPoint ([string]$Cell.source) $styleMap "source" $sourcePoint
    $targetPoint = Get-ConnectionPoint ([string]$Cell.target) $styleMap "target" $targetPoint

    if ($null -ne $sourcePoint) {
        $points.Add($sourcePoint)
    }
    foreach ($point in $Cell.mxGeometry.SelectNodes("./Array[@as='points']/mxPoint")) {
        $p = Get-MxPoint $point
        if ($null -ne $p) {
            $points.Add($p)
        }
    }
    if ($null -ne $targetPoint) {
        $points.Add($targetPoint)
    }
    return $points
}

function Add-Edge {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [Parameter(Mandatory = $true)]$Cell
    )
    $styleMap = Get-StyleMap ([string]$Cell.style)
    $points = @(Get-EdgePoints $Cell)
    if ($points.Count -lt 2) {
        return $null
    }

    $segments = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt ($points.Count - 1); $i++) {
        $p1 = $points[$i]
        $p2 = $points[$i + 1]
        $x1 = To-VisioX $p1.X
        $y1 = To-VisioY $p1.Y
        $x2 = To-VisioX $p2.X
        $y2 = To-VisioY $p2.Y
        $line = $Page.DrawLine($x1, $y1, $x2, $y2)
        Set-LineStyle $line $styleMap
        if ($i -eq 0 -and (Get-StyleValue $styleMap "startArrow" "none") -ne "none") {
            Set-CellFormula $line "BeginArrow" "4"
            Set-CellFormula $line "BeginArrowSize" "2"
        }
        if ($i -eq ($points.Count - 2) -and (Get-StyleValue $styleMap "endArrow" "classic") -ne "none") {
            Set-CellFormula $line "EndArrow" "4"
            Set-CellFormula $line "EndArrowSize" "2"
        }
        $segments.Add($line)
    }
    return [pscustomobject]@{ Points = $points; Segments = $segments }
}

function Get-PolylineMidpoint {
    param([object[]]$Points)
    if ($Points.Count -eq 0) {
        return $null
    }
    if ($Points.Count -eq 1) {
        return $Points[0]
    }

    $total = 0.0
    for ($i = 0; $i -lt ($Points.Count - 1); $i++) {
        $dx = $Points[$i + 1].X - $Points[$i].X
        $dy = $Points[$i + 1].Y - $Points[$i].Y
        $total += [Math]::Sqrt(($dx * $dx) + ($dy * $dy))
    }
    $half = $total / 2.0
    $walked = 0.0
    for ($i = 0; $i -lt ($Points.Count - 1); $i++) {
        $p1 = $Points[$i]
        $p2 = $Points[$i + 1]
        $dx = $p2.X - $p1.X
        $dy = $p2.Y - $p1.Y
        $len = [Math]::Sqrt(($dx * $dx) + ($dy * $dy))
        if (($walked + $len) -ge $half -and $len -gt 0) {
            $t = ($half - $walked) / $len
            return [pscustomobject]@{
                X = $p1.X + ($dx * $t)
                Y = $p1.Y + ($dy * $t)
            }
        }
        $walked += $len
    }
    return $Points[$Points.Count - 1]
}

function Add-EdgeLabel {
    param(
        [Parameter(Mandatory = $true)]$Page,
        [Parameter(Mandatory = $true)][string]$Text,
        [Parameter(Mandatory = $true)]$Point
    )
    $w = 56
    $h = 18
    $rect = [pscustomobject]@{
        X = $Point.X - ($w / 2.0)
        Y = $Point.Y - ($h / 2.0)
        W = $w
        H = $h
    }
    [void](Add-TextOnly $Page $rect $Text 6.2 $false)
}

$outDir = Split-Path -Parent $outputFull
if (-not (Test-Path -LiteralPath $outDir)) {
    [void][System.IO.Directory]::CreateDirectory($outDir)
}
if (Test-Path -LiteralPath $outputFull) {
    Remove-Item -LiteralPath $outputFull -Force
}
$pngPath = [System.IO.Path]::ChangeExtension($outputFull, ".png")
if (Test-Path -LiteralPath $pngPath) {
    Remove-Item -LiteralPath $pngPath -Force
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
    $pageW = (($maxX - $minX) * $Scale) + (2 * $Margin)
    $pageH = (($maxY - $minY) * $Scale) + (2 * $Margin)
    $page.PageSheet.CellsU("PageWidth").FormulaU = ("{0:0.###} in" -f $pageW)
    $page.PageSheet.CellsU("PageHeight").FormulaU = ("{0:0.###} in" -f $pageH)

    $textCells = New-Object System.Collections.Generic.List[object]
    $edgeLabelCells = New-Object System.Collections.Generic.List[object]

    foreach ($cell in $cells) {
        $styleText = [string]$cell.style
        if ([string]$cell.vertex -ne "1") {
            continue
        }
        if ($styleText -like "edgeLabel*") {
            $edgeLabelCells.Add($cell)
            continue
        }
        if ($styleText -like "group*") {
            continue
        }
        $styleMap = Get-StyleMap $styleText
        $rect = Get-AbsRect $cell.id
        $label = Convert-Label ([string]$cell.value)
        if ($styleText -like "text*") {
            $textCells.Add([pscustomobject]@{ Cell = $cell; Rect = $rect; Label = $label; Style = $styleMap })
        } else {
            [void](Add-BoxShape $page $rect $label $styleMap)
        }
    }

    $edgeDrawn = @{}
    foreach ($cell in $cells) {
        if ([string]$cell.edge -eq "1") {
            $edgeDrawn[$cell.id] = Add-Edge $page $cell
        }
    }

    foreach ($item in $textCells) {
        $size = Get-FontSize $item.Style 7.2
        [void](Add-TextOnly $page $item.Rect $item.Label $size $false)
    }

    foreach ($labelCell in $edgeLabelCells) {
        $label = Convert-Label ([string]$labelCell.value)
        if ([string]::IsNullOrWhiteSpace($label)) {
            continue
        }
        $parent = [string]$labelCell.parent
        if (-not $edgeDrawn.ContainsKey($parent) -or $null -eq $edgeDrawn[$parent]) {
            continue
        }
        $mid = Get-PolylineMidpoint @($edgeDrawn[$parent].Points)
        if ($null -ne $mid) {
            [void](Add-EdgeLabel $page $label $mid)
        }
    }

    $document.SaveAs($outputFull)
    Write-Output ("VSDX={0}" -f $outputFull)
    if ($ExportPng) {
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
