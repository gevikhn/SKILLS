# VSDX Conversion Workflow

## Visio COM generation

Use Visio COM on Windows when available:

```powershell
$visio = New-Object -ComObject Visio.Application
$visio.Visible = $false
$doc = $visio.Documents.Add("")
$page = $visio.ActivePage
```

Set page size before placing shapes:

```powershell
$page.PageSheet.CellsU("PageWidth").FormulaU = "13.4 in"
$page.PageSheet.CellsU("PageHeight").FormulaU = "10 in"
```

Use these ShapeSheet cells frequently:

- `LineColor`, `LineWeight`, `FillForegnd`, `FillPattern`
- `Rounding`
- `Char.Size`, `Char.Style`, `Char.Font`
- `Para.HorzAlign`, `VerticalAlign`
- `BeginArrow`, `EndArrow`, `BeginArrowSize`, `EndArrowSize`

For fonts, prefer a formula such as:

```powershell
$shape.CellsU("Char.Font").FormulaU = "FONT(`"Arial`")"
```

Do not depend on `$visio.Fonts` being enumerable in automation contexts.

## Image-to-VSDX reconstruction

For screenshots or raster diagrams, treat the image as a visual reference:

1. Identify repeated components such as cards, containers, lanes, lifelines, and arrows.
2. Assign page coordinates in inches. Keep one source of truth for page width, page height, margins, and card sizes.
3. Build helper functions such as `New-Box`, `New-Text`, and `New-Line`.
4. Create all major shape blocks first, then add connector lines last if arrowheads would otherwise be hidden.
5. Export a PNG preview with `$page.Export($outputPng)` and visually inspect it.

Unless explicitly requested, do not paste the original image into the Visio page. The user usually wants editable Visio objects.

## Mermaid conversion notes

The bundled `scripts/mermaid_to_vsdx.ps1` intentionally supports a conservative Mermaid subset. If Mermaid contains subgraphs, HTML labels, class definitions, styling blocks, icons, or nested syntax:

- Preserve the diagram meaning.
- Reduce the input to simple nodes and edges.
- Carry important edge labels into connector labels.
- Mention any omitted visual styling in the final response.

For sequence diagrams, include activation bars. The script supports explicit Mermaid activation syntax (`activate A`, `deactivate A`, `A->>+B`, `B-->>-A`) and also infers basic call/return activation bars when no explicit activation syntax is present. Use `-NoInferActivations` only when the user specifically wants lifelines without activation bars.

## Verification

Perform at least these checks:

1. File exists and has nonzero length.
2. `.vsdx` opens as a ZIP package.
3. `visio/document.xml` exists.
4. `visio/pages/page1.xml` exists and contains multiple `<Shape ` entries.
5. PNG preview is nonblank and visually matches the requested structure.
