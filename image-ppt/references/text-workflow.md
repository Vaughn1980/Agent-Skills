# Native editable text

The current agent reads text from the original reference while recognizing geometry. Normally write each label directly as an SVG `<text>` element. Do not rasterize labels or draw their glyph outlines. A separate text-erasing model or service is unnecessary.

For diagrams with many labels, a separate UTF-8 manifest can be merged into a geometry-only SVG. Preserve original canvas coordinates, label baselines, text boxes, rotation and source depth. Do not merge a manifest into SVG that already contains those labels.

```json
{
  "schema_version": "1.0",
  "source_canvas": {"width": 1200, "height": 800},
  "text_elements": [{
    "id": "label-1", "content": "SiC/Ag",
    "source_bbox": [300, 300, 140, 50],
    "x": 300, "y": 320, "coordinate_space": "pixels",
    "font_size": 20, "font_size_space": "pixels",
    "font_family": "Times New Roman", "font_weight": "normal",
    "font_style": "normal", "fill": "#111111",
    "text_anchor": "start", "rotation": 0, "paint_order": 9999
  }]
}
```

Pixel coordinates map through `source_canvas` to the SVG viewBox. The `y` anchor is the baseline, not the bounding-box top. Source bounding boxes are retained for comparison. Normalized coordinates are supported. Correct font substitutions and actual baseline placement after checking the rendered result.
