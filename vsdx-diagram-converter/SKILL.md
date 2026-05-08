---
name: vsdx-diagram-converter
description: Convert diagrams from attached images, screenshots, hand-drawn architecture sketches, or Mermaid source into editable Microsoft Visio .vsdx files. Use when Codex needs to create, reconstruct, or export Visio diagrams from image references or Mermaid flowchart/sequenceDiagram text, including requests for editable Visio output, VSDX generation, diagram redraws, or image-to-Visio conversion.
---

# VSDX Diagram Converter

## Goal

Create editable Visio `.vsdx` diagrams from either:

- Mermaid `graph` / `flowchart` / `sequenceDiagram` source.
- An image or screenshot that should be redrawn as Visio shapes, not embedded as a raster image.

Prefer Microsoft Visio COM automation on Windows when Visio is installed. Always export a PNG preview when possible and inspect it before delivery.

## Decision Tree

1. If the input is Mermaid source, write it to a `.mmd` file and run `scripts/mermaid_to_vsdx.ps1`.
2. If the input is an image, visually identify the diagram objects, then generate a small Visio COM script that recreates boxes, labels, connectors, and arrowheads as editable shapes.
3. If Visio is unavailable, report that true `.vsdx` generation is blocked unless a valid OOXML `.vsdx` package generator is implemented or Visio is made available. Do not silently deliver SVG/PNG as a substitute for `.vsdx`.

## Mermaid Workflow

Use the bundled script for straightforward Mermaid:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "<skill-dir>\scripts\mermaid_to_vsdx.ps1" `
  -InputPath ".\diagram.mmd" `
  -OutputPath ".\diagram.vsdx" `
  -ExportPng
```

Supported Mermaid subset:

- `graph TD`, `graph TB`, `graph LR`, `graph RL`
- `flowchart TD`, `flowchart TB`, `flowchart LR`, `flowchart RL`
- Simple edges such as `A[Client] --> B[Proxy]`, `A -->|TLS| B`, `A --- B`, `A -.-> B`
- `sequenceDiagram` with `participant` / `actor`, messages such as `A->>B: request`, activation bars from `activate` / `deactivate` or `A->>+B` / `B-->>-A`, and inferred basic activation bars when explicit activation syntax is absent.

For complex Mermaid syntax, preprocess into the supported subset rather than hand-editing `.vsdx` XML directly.

## Image Workflow

When converting an image:

1. Reconstruct the diagram structure: page title, containers, cards, text blocks, arrows, labels, colors, and relative spacing.
2. Create a task-local PowerShell generator that uses Visio COM primitives:
   - `DrawRectangle` for boxes and containers.
   - Separate transparent text shapes when text placement needs precision.
   - `DrawLine` with `BeginArrow` / `EndArrow` for connectors.
   - ShapeSheet cells for line color, fill color, line weight, rounding, text size, bold, and font.
3. Save the final `.vsdx`, export a `.png` preview, and inspect the preview visually.
4. Deliver both the `.vsdx` and the preview path. State whether the output is fully redrawn/editable or whether any raster image was embedded.

Do not use OCR-only extraction as the output. OCR and loaders can help verify text, but the deliverable must be a Visio drawing unless the user explicitly asks for text extraction.

## Validation

After generating `.vsdx`:

- Verify the file exists and has nonzero length.
- Open it as a ZIP package and confirm it contains `visio/document.xml` and at least one `visio/pages/page*.xml`.
- Count `<Shape ` entries in the page XML as a quick sanity check.
- Export and view a PNG preview from Visio when possible.

Useful command:

```powershell
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead((Resolve-Path ".\diagram.vsdx"))
try {
  $page = $zip.GetEntry("visio/pages/page1.xml")
  "entries=$($zip.Entries.Count)"
  "page1.xml=$($page.Length)"
} finally {
  $zip.Dispose()
}
```

## Reference

For implementation details and pitfalls, read `references/conversion-workflow.md` only when needed.
