# Incremental PowerPoint authoring

Use live_session.py start, followed by multiple append-svg calls while composing the figure, then finish. All fragments share the canvas and contain only newly authored geometry. Keep fragments as audit sources. The local worker does not call an inference endpoint.

`start --output-root out --view-box 0 0 1200 700 --host-application <powerpoint|wps>` returns the session directory and starts an empty visible slide. `append-svg --session <dir> --svg <fragment>` validates the fragment, prepares geometry and sends atoms. `append-cache --session <dir> --cache <geometry-cache.json>` accepts a schema-3 cache. `status --session <dir>` reads progress; `status --wait-seconds 20` waits for completion/failure. `finish --session <dir> --wait-seconds 30` sends the final marker. Default result is completed_unsaved: the diagram stays open for manual saving. A pending status is not completion, and no saved PPTX may be claimed in manual mode.

Select the editor first. The worker requires -HostApplication powerpoint or wps and accepts -QueuePath or -GeometryCache, plus -OutputPptx (suggested target only in manual mode), -StatusPath, -EventsPath, -StepDelayMs, -Foreground, -QueueTimeoutSeconds and -SaveMode. Manual is the default: no initial, per-object, final or failure saves occur. Native objects update in PowerPoint without artificial delays by default. Only if the user explicitly asks to save may final or checkpoints be selected; checkpoint frequency is then explicit. The helper console is hidden; the selected editor is visible. The worker does not use the clipboard.

The UTF-8 JSONL queue contains complete lines in paint order:

```json
{"type":"canvas","view_box":[0,0,1200,700]}
{"type":"atom","atom":{"kind":"text","objectName":"label-1","text":{"contents":"Example","position":[50,70],"fontSize":24,"fontFamily":"Arial","fontWeight":"normal","fontStyle":"normal","textAnchor":"start","rotationDegrees":0,"fillColor":[0,0,0],"opacity":100}}}
{"type":"finish"}
```

Use the geometry-cache helpers for path atoms. One producer appends to a session at a time; the Python helper enforces a short append lock. Draw events record object counts before and after creation, source identity and time. The initial ready status records an empty canvas. Checkpoints and status distinguish active, completed and failed sessions.

Native freeforms support curves and live text. The Python bridge normalizes SVG fills when necessary and expands strokes into editable vector outlines, preserving source cap/join/miter behavior. It records a 0.02 source-unit approximation budget for converted curves; supported ordinary fills retain their original cubic controls. Every submission saves source/native geometry, a normalization report and the mapping to live object names. No bitmap or white cover replaces a hole. Legitimate fragments with no visible output are logged as no-ops.

The low-level native worker accepts simple nested/disjoint compound contours. The bridge resolves supported source intersections into that form before submission. Remaining ambiguous/unsupported input is rejected explicitly; use --mode file with a clear explanation. Do not describe file-only fallback as live drawing.

On error, retain the unsaved partial document in memory and record status only. Do not save it automatically, close unrelated windows, quit a shared application, clear the clipboard or retry into completed output. Explicit resume uses -ResumePresentationPath to match one already-open FullName and never opens a file; completed object names are skipped. Incomplete temporary contours cause an explicit error rather than deletion. Inspect stale append locks after producer crashes. Idle queue waiting is bounded.

WPS curves are adapted after ordinary normalization; only native line anchors reach the WPS worker. Every session records its selected host, so append/finish/resume cannot infer a different editor. See [wps-compatibility.md](wps-compatibility.md).
