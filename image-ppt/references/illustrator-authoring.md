# Illustrator authoring on Windows

Use an installed and activated Adobe Illustrator. The bridge uses the local application and pywin32. Use the Python environment configured for the skill when it can import `win32com.client`, or the Python runtime already bundled with the user's 研算 installation. The active model reads the source image and writes the SVG.

1. After the user selects Illustrator, run `illustrator_bridge.py connect` with `{}` as JSON on stdin. `inspect` with `{}` checks the application without starting it. Use the exact `identity` returned by the connection. If the application is unavailable or the window cannot be verified, retain the editing choice and report the reason.
2. Read the current source image, enlarge critical regions and measure spacing, relative sizes, corners and text baselines. Write `master.svg` inside the selected local workspace using the [SVG contract](workflow.md). Keep labels as `<text>` and preserve paint order and editable vector objects.
3. Call `illustrator_bridge.py render` with the workspace absolute path, a fresh UUID `requestId`, the relative SVG path `source` and `expectedIdentity` set to the returned identity. The bridge creates one task-owned Illustrator document and draws it in native batches. For an already accepted request, use `status` with `workspace` and the original `requestId`. Keep the existing document and receipt when the result is unclear.
4. Read the native `preview.png` from the run output. Compare the original and the exported preview at the same positions and scale. Deliver `design.ai`, `master.svg` and `preview.png` only when the native receipt confirms their creation. Report any remaining geometry, text or ordering differences. This command handles initial drawing, and an already saved document requires a separate editable revision workflow.

Keep unrelated document windows and global preferences intact. A dry run, generated SVG or an unverified installation check is intermediate work.
