# Record a web app workflow

Use this when the user wants footage of a working web app. Use supplied recordings when requested. This captures a browser viewport in a fresh, headless Playwright context. It records silent video. Phone mode uses a narrow viewport and touch emulation in a desktop browser.

## Plan the workflow

1. Identify the authorized demo URL and actions from the brief, app source or an accessible demo. Inspect the actual page or accessible labels. Choose visible ready text, controls and a distinct final result. Write the workflow JSON yourself.
2. Use synthetic data and an isolated demo or test backend. Browser isolation resets local state only. Each view executes the workflow again. Use separate fixtures or separate plans for different roles, one-time orders and responsive menus. Avoid replaying a real transaction.
3. Keep passwords, tokens and personal data out of the plan and footage. Use a demo route that opens without signing in. Watch for sensitive content already displayed by the app. A page can make normal API calls. Use only a trusted app and review the steps before running any plan supplied in a file.
4. If a real sign-in, native mobile app, external popup or inaccessible UI is required, use a supplied clip for that part or ask for a specific recording. Continue the remaining scenes.

## Set up once

On Windows, check for the recorder environment below first. For a requested capture, use an available compatible environment or prepare the optional dependencies in a dedicated environment when authorized. The plugin's normal installation does not download browser packages. Use the absolute installed skill folder for $skill.

~~~powershell
$runtime = Join-Path $env:LOCALAPPDATA 'PowerPointVideoStudio\capture-0.4'
python -m venv $runtime
$recorder = Join-Path $runtime 'Scripts\python.exe'
& $recorder -m pip install -r (Join-Path $skill 'scripts\requirements-capture.txt')
$env:PLAYWRIGHT_BROWSERS_PATH = '0'
& $recorder -m playwright install ffmpeg
~~~

The default browser is installed Microsoft Edge. Use --browser chrome with installed Chrome, or install Chromium with the same Playwright environment and use --browser chromium. Playwright FFmpeg records the browser and imageio-ffmpeg encodes H.264. An existing PLAYWRIGHT_BROWSERS_PATH must agree with the installation path.

## Example plan

~~~json
{
  "url": "http://127.0.0.1:3000/demo",
  "ready": "Outgoing orders",
  "views": ["desktop", "phone"],
  "highlight": true,
  "trimIdle": true,
  "steps": [
    {"action":"type", "label":"Pickup lane", "value":"Lane 3"},
    {"action":"select", "label":"Service", "value":"Express"},
    {"action":"click", "name":"Assign pickup"},
    {"action":"expect", "text":"Express pickup at Lane 3"}
  ]
}
~~~

Use exact accessible labels. Click defaults to button. Optional roles include link, tab, checkbox, radio, menuitem, option and switch. Select chooses a native dropdown option by displayed label. Type replaces the current text and checks the retained value. Use {"action":"scroll","text":"More options"} for a specific offscreen target. Expect checks exact visible text in the viewport. End with an expect step that proves success. Steps may navigate within the same origin and tab. The helper stops on an unexpected dialog, popup or changed origin. It does not automate arbitrary JavaScript from the plan.

## Capture and embed

~~~powershell
$recorder = Join-Path $env:LOCALAPPDATA 'PowerPointVideoStudio\capture-0.4\Scripts\python.exe'
$helper = Join-Path $skill 'scripts\record_app.py'
& $recorder $helper .\workflow.json .\capture --check
& $recorder $helper .\workflow.json .\capture
& (Join-Path $skill 'scripts\powerpoint.ps1') -Action Compose -Spec .\capture\scene.json -Out .\demo.pptx
~~~

Check each exit code before continuing. Use a new directory for each capture. Preflight checks syntax and output availability offline. Recording defaults to desktop only. Each successful view produces an MP4. The raw browser recording and timing slates are temporary. The clips use 1280 x 720 or 390 x 844. The helper retains a reading pause and can shorten near-static footage inside an explicit result wait. Disable trimIdle to retain meaningful waits or highlight to omit click cues.

Read timings.json for the approximate edited action times in seconds, original duration, trims and source idle cut intervals. It excludes typed values and URLs. Use the generated scene.json as a starter deck or take its video elements into the planned slides. Rebase relative paths if moving scene JSON. Preserve live edits with the normal snapshot and apply workflow. Align narration to the exported clips and inspect playback in PowerPoint.

Check the opening, every important action, result and final frame. Verify that no loading screen or synchronization color appears. Inspect both orientations for cropping. Keep the real result visible. If a check fails, inspect the app state before repeating any action with side effects. Never use generated app footage as evidence of actual behavior.
