# WPS live drawing compatibility

Locally verified on Windows with WPS Office 12.1.0.28043. Microsoft PowerPoint 16 was also regression-tested. Select the host explicitly; never substitute one for the other.

The WPS route uses KWPP.Application (or WPP.Application when that alias is registered). WPS may report Microsoft PowerPoint as Application.Name for compatibility. Record the selected host, actual ProgID and Path; do not identify the application from Name alone.

This WPS build accepts native cubic calls but renders their geometry incorrectly. Its tested line route is BuildFreeform(0,x,y), then AddNodes(0,0,x,y). The bridge adapts remaining curves to editable native polyline nodes within a recorded 0.02 source-unit geometric budget. Microsoft PowerPoint keeps its separate native cubic route. Raw curved caches are rejected before WPS drawing unless adapted.

WPS Combine succeeds for native auto-shapes but rejects freeform pairs. Effective filled contours are therefore joined by zero-width out-and-return bridges into one native filled path, with no bridge stroke. This retains real holes and disjoint regions without white covers, pictures or animations. The original contour geometry and source mappings stay in the session files.

Native text, RGB/transparency, rotation, grouping, editable path geometry, true holes, PNG export and both animation sequence counters were tested. WPS text frames use full-width glyph estimates and the requested Far East font to avoid unwanted CJK wrapping. Simple property writes use explicit Single coordinates where required by WPS COM.

The normal workflow is live_session.py or run_image_ppt.py with --host-application wps. The older run_native_powerpoint.ps1 raw-cache helper is not the WPS route and rejects that selection with guidance to use the adapted bridge.

Default saving stays manual: no initial, per-object, completion or failure Save/SaveAs calls. Verification may export a PNG without saving the PPT. A failed drawing stays visibly open and unsaved. Only attach for recovery to the exact open FullName in the selected application. Do not change editor global settings or close unrelated documents.

Unsupported future WPS APIs must fail explicitly. A successful method return alone does not prove geometry fidelity; verify native counts, editing and rendered appearance.
