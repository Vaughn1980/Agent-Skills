# Current-agent recognition and local output

The current conversation model reads the reference and authors its geometry. A Python/PowerShell script does not access that model directly and must not pretend it performed vision inference. No additional credentials, recognition endpoint, upload, credit policy or dependency update is part of this workflow.

## Master SVG

Use a finite positive `viewBox`, normally matching the image pixel dimensions. Place separate shapes and labels in the original canvas coordinates and source paint order. For a new design, choose a canvas suitable for the intended figure.

The bundled parser supports `path`, `rect`, `circle`, `ellipse`, `line`, `polyline`, `polygon`, plain `text`, groups and simple transforms. Use inline solid fill/stroke colors and explicit text font properties. Use `Times New Roman` for requested English scientific lettering; keep text as text rather than outlines. Use unique element IDs.

Expand SVG `use` references, markers and arrows into ordinary geometry. Express subscripts/superscripts as separate live text runs with their own positions and sizes when needed; `tspan` is unsupported. Avoid raster `image`, embedded CSS/classes, gradients, masks, filters, arbitrary clipping, text paths and linked resources in an all-editable SVG. If a compound shape uses even-odd fill, normalize its winding or explain the unsupported case; do not replace a hole with a white cover.

Use the untouched image as reference. Transcribe visible text carefully. Recreate geometric diagrams directly without first editing or erasing text in the raster. If an optional separate text manifest is useful, follow [text-workflow.md](text-workflow.md); never merge labels twice.

## Local scripts

`run_image_ppt.py --input-svg master.svg --output-root output --host-application <powerpoint|wps>`

The script validates SVG, prepares geometry and removes redundant duplicates. Windows uses actual native creation in the explicitly selected PowerPoint/WPS editor; --mode file writes native OOXML. To draw while still composing geometry, start the incremental session before authoring the complete SVG; see [live-authoring.md](live-authoring.md). The original source and any input deck remain unchanged. It reopens the resulting PPTX with the document library; that structural check does not by itself prove visual fidelity.

`run_image_ppt.py --input-image reference.png --output-root output --host-application <powerpoint|wps>`

This creates a local handoff only. It returns `ok: false`, `status: needs_codex_vision`, the original image path, image dimensions and a job name. The agent then views the image and authors SVG, and resumes:

`run_image_ppt.py --input-image reference.png --recognized-svg master.svg --output-root output --job-name image_ppt_1 --host-application <powerpoint|wps>`

With `--text-manifest text.json`, the recognized SVG must contain geometry only. Without it, include the live text in the recognized SVG itself. `--input-svg` can also consume a manifest under the same no-duplicate-label rule.

## Verification

Check native paths, live text, compound holes, source order and source aspect ratio. Open or render a result where possible and compare against the reference. A photo/SEM/raw heatmap panel should remain genuine source imagery if rebuilding it as vector would alter data; it can be inserted separately with editable labels through a suitable local authoring route, clearly distinguished from an all-vector diagram.

Do not report a handoff request, an SVG, a cache, a dry run or an unopened output path as a completed editable PPT. Deliver the final file only after the actual renderer succeeds.
