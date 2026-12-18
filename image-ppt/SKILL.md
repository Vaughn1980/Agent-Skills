---
name: image-ppt
description: "作者：抖音 萌猪过河。用当前模型识图，在微软 PowerPoint、WPS PPT 或 Adobe Illustrator 中重绘可编辑科研图、流程图和示意图。无需配置识图 API。"
---

# image-ppt

Use the model serving this conversation to read images and design geometry. Recognition stays in the conversation; local helpers create native objects. No additional recognition service, key, fixed model or subprocess agent is needed.

## Choose the drawing application

For a new image redraw, ask the user to choose before starting an application. Offer the two presentation editors for a PPTX request. Offer these three choices for an editable vector drawing.

1. 微软 PowerPoint
2. WPS PPT
3. Adobe Illustrator

Use a concise choice question and wait for the answer. If the user already names an editor for this task, use it. Reuse the selection throughout the drawing. The choice belongs to this task. Report an unavailable editor and retain the current image and work.

Translate choice 1 to --host-application powerpoint and choice 2 to --host-application wps. Presentation scripts return needs_host_selection when the choice is missing. For choice 3, read [Illustrator authoring](references/illustrator-authoring.md) and use its native bridge.

## Live drawing on Windows

The default is actual incremental authoring in a new visible document in the selected editor. Start an empty canvas before composing the complete figure; submit new shapes and text as each part is ready. The slide's native object count grows while the agent works. Do not substitute animation, a prebuilt hidden deck, a slideshow or visibility toggles for live drawing.

Use the Python executable in runtime-profile.json or .venv/Scripts/python.exe:

1. Inspect the source canvas and labels. Start the live session with `scripts/live_session.py start --output-root <output> --view-box 0 0 <width> <height> --host-application <powerpoint|wps>`. It opens a blank slide, returns session_dir, and keeps a local worker waiting for geometry.
2. Author a small SVG fragment containing only the next new objects, with the same viewBox and unique IDs. Send it with `scripts/live_session.py append-svg --session <session_dir> --svg <fragment.svg>`. Continue constructing and submitting the figure in paint order. Do not resend previously submitted objects in cumulative fragments.
3. Submit `scripts/live_session.py finish --session <session_dir>`. If the worker is still drawing, inspect status until it reports completed. The finished diagram stays open in the selected editor for the user to save. Inspect live geometry and optionally export a preview without saving the presentation.

Live mode defaults to manual saving. Do not call Save, SaveAs, checkpoint saves, final saves or failure/partial saves. Leave the document open; the user saves it. Do not change either editor's global AutoSave/AutoRecover settings. Only an explicit request to save permits --save-mode final or checkpoints. A completed unsaved drawing is not a saved PPTX; return its open presentation name and an optional suggested save path without claiming the file exists.

Read [live authoring details](references/live-authoring.md) for the queue schema, checkpoints and failure handling. Read [the SVG contract](references/workflow.md) before composing fragments. Figure planning and recognition may precede drawing; describe only actual object creation as live drawing.

If a complete approved SVG already exists, `scripts/run_image_ppt.py --input-svg <master.svg> --output-root <output> --mode live --host-application <powerpoint|wps>` creates its native objects one by one in a visible new document in the selected editor. This is live construction from a plan; it does not claim recognition occurred during construction.

## Other output routes

- `--mode file` uses local OOXML for editable PPTX without desktop automation. It preserves compound contours and holes. Use it when PowerPoint is unavailable, on macOS/Linux, for unsupported live contours, or with `--input-pptx <saved-deck>` and optional `--slide-index <1-based-index>`; 0 appends a blank slide. Preserve the original file. File-only output does not show live drawing.
- For image jobs, `run_image_ppt.py --input-image <reference> --recognized-svg <agent-authored.svg> --output-root <output> --host-application <powerpoint|wps>` records provenance. Without --recognized-svg it returns needs_codex_vision, a handoff for this agent; no recognition or completed PPTX has occurred.
- `--text-manifest <json>` merges live labels into geometry-only SVG. Do not merge the same labels twice.
- WPS uses bounded-error editable polylines for curves. See [WPS compatibility](references/wps-compatibility.md).

## Editable output and verification

Keep diagram paths, arrows, shapes and text editable. Preserve source order, aspect ratio, transparency and genuine holes. The live bridge converts strokes and necessary complex fills to editable vector outlines, recording its 0.02 source-unit approximation budget and source-to-object mapping. Do not hide holes with white paint or flatten the diagram to an image. SEM, photographs and measured heatmaps retain genuine image data where vector replacement would invent information; distinguish these from editable annotations.

Never modify an unrelated open presentation. Live sessions create a new document and retain partial work visibly in memory on error, without automatic saving. Explicit recovery may attach only to the exact already-open document identified by its FullName. Unsupported live geometry must stop with an explicit reason; explain any file-only fallback. Compare geometry and labels with the source, check native object counts and confirm that live output contains no animation timeline used to fake drawing.

Read or regenerate runtime-profile.json with scripts/configure_runtime.py when the runtime changes. Keep the included MIT license with redistributed code.
