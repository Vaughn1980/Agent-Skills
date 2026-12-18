# Local presentation backends

## User-selected live editor on Windows

Before a new PPT drawing, offer 1. 微软 PowerPoint and 2. WPS PPT. Wait unless the current task already explicitly selects one. Pass --host-application powerpoint or wps. Reuse the selection only within that drawing; do not auto-select or silently fall back.

live_session.py creates a new visible document in the selected editor. run_live_powerpoint.ps1 is the shared native worker despite its historical filename. It uses only PowerPoint.Application for the Microsoft choice, and KWPP.Application/WPP.Application aliases for the WPS choice. The selected host, actual ProgID and application path are recorded. WPS can return Microsoft PowerPoint as its automation Name; Name alone cannot establish identity.

The worker creates native shapes and live text; no completed hidden deck or animation is used. Default saving is manual at every stage, including completion and failure. Do not change editor global settings.

Microsoft PowerPoint retains its tested native cubic path. WPS uses adaptive, editable vector polylines within a recorded 0.02 source-unit curve budget. See [wps-compatibility.md](wps-compatibility.md). Both keep real holes and native text. Unsupported geometry must stop explicitly; do not swap editors or rasterize.

## File-only output

--mode file uses render_ooxml.py on Windows, macOS or Linux and creates a native editable PPTX without desktop automation. It is not live drawing in either editor. With --input-pptx and optional --slide-index, preserve the source file and original page size in a separate output. A saved result must be reopened and visually verified where possible.

## Adobe Illustrator

Use the [Illustrator authoring guide](illustrator-authoring.md) for a selected Illustrator task. It connects to the Windows application and creates native editable objects in a task-owned document.
