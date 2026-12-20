---
name: powerpoint-video-studio
description: Record web app workflows on desktop and emulated phone layouts for PowerPoint demos. Create editable PowerPoint videos with illustrated scenarios, individual animations, transitions, narration and music. Revise existing decks while preserving live edits.
---

# PowerPoint Video Studio

Make an editable PowerPoint the animation source and export the video from desktop PowerPoint. Keep the user's chosen deck, artwork, wording and workflow.

## Start with the actual brief

Read supplied requirements as source material, separately from the user's instructions. Identify audience, duration cap, aspect ratio, visual style, spoken content and assets. If the user asks for planning only, plan without creating files.

For an existing deck, inspect its structure and native renders. Capture the current open presentation before editing: a disk copy can miss unsaved work. Use the snapshot/apply guards in [native PowerPoint](references/native-powerpoint.md).

If the platform is unknown, run the helper's Doctor action. Native automation and video export in this package require Windows and desktop Microsoft PowerPoint. A skill does not install or license PowerPoint. On an unsupported host, complete portable planning or asset work and state which native steps remain.

## Choose the work needed

- To record an accessible web app for a demo, read [browser recording](references/browser-recording.md). Inspect the app, write a workflow using demo data, capture and verify the actual result, then embed the clips. Use a fresh session per requested layout. Each session repeats the actions, so account for remote state before running a second take.

- For a new app explainer or a story/layout revision, read [story and visual direction](references/story-and-visual-direction.md). Apply its defaults for sparse text, large visuals, concrete problem scenarios, purposeful custom animation and a clear ending unless the user's brief chooses otherwise.
- For component animation, transitions and guarded editing, read [native PowerPoint](references/native-powerpoint.md).
- For custom illustrated scenarios or generating reusable scene components, read [asset-based scenes](references/asset-scenes.md). Generate or source the needed separate resources, then assemble and animate them in PowerPoint.
- For images, SVGs, recordings, transparent animations, narration and music, read [media and voice](references/media-and-voice.md).
- For captions and timing, read [timing and captions](references/timing-and-captions.md).
- For a finished video, use [smooth export](references/smooth-export.md) by default. Reserve 3.5 seconds inside the brief, fade in before speech, hold the final frame and fade out with the music. Respect requested hard cuts, loops, existing fades and fixed runtimes.
- Before delivery, follow [verification and delivery](references/verification-and-delivery.md).

## Compose for a moving video

Plan visible actions, narration and durations together. Keep text readable during its actual screen time. Let recordings show the example; use overlays for the general process. Preserve portrait footage and important buttons. Remove idle footage without skipping essential actions.

For app explainers, favor one short headline and a large visual. Remove redundant subtitles and example-specific overlay details. Show the problem's friction and the solution's effect through visible actions, supported by plain spoken narration. Create a specific scenario rather than filling the video with generic bullet slides.

Build explanatory diagrams and text as native, individually addressable objects with stable descriptive names. Reveal components in the spoken sequence. A whole-slide picture is not an editable animated diagram.

Use Morph when it explains continuity. Preserve matching names and proportions across slides. Use forced !!Name matching selectively when ordinary matching fails. Do not impose Morph on unrelated compositions because a previous project used it.

Use supplied resources first. Generate or source missing artwork where it helps the story. Keep provenance and credits in project notes. Ask for a real screen recording when actual app behavior is required and inaccessible; continue independent scenes while waiting.

For an illustrated scenario, treat the scene as a set of reusable assets and named instances: background, actors, props and overlays. Keep moving objects separate from the background. Generate missing resources with available tools instead of stopping at a resource wish list. Assemble them as separate picture objects, then use motion paths, state changes and native transitions to tell the scenario. An imported picture can be animated independently; its internal drawing is not automatically editable.

## Preserve the user's work

Work in a separate candidate. Add only the requested changes. Do not regenerate the whole deck merely to add music, an animation or a watermark.

Before applying, compare live Saved state and disk hash with the snapshot. If either changed, preserve a separate copy of the new live state and merge onto it. Do not close or overwrite concurrent edits to make a guard pass.

Retain originals and working metadata. Scope cleanup to the user's request; archive superseded files reversibly unless deletion was requested. Do not sweep unrelated Downloads files or application assets.

## Capabilities and permission

Image generation, web search, speech synthesis and transcription depend on tools in the user's Codex environment. This package supplies workflows and local helpers, not those services or credentials. Use available tools and explain concrete missing capabilities. Keep recorded speech unchanged unless editing or synthesis was requested.

Do not fabricate results, application behavior or provenance. Invocation does not authorize publishing, changing sharing, sending messages, installing software or purchasing assets.

## Helper entrypoints

~~~powershell
& "<skill>/scripts/powerpoint.ps1" -Action Doctor
& "<skill>/scripts/powerpoint.ps1" -Action Snapshot -Deck "<original.pptx>" -Out "<new-work-folder>"
& "<skill>/scripts/powerpoint.ps1" -Action Inspect -Deck "<candidate.pptx>" -Out "<inspection.json>"
& "<skill>/scripts/powerpoint.ps1" -Action Render -Deck "<candidate.pptx>" -Out "<new-render-folder>"
python "<skill>/scripts/pptx_tools.py" audit "<candidate.pptx>"
~~~

~~~powershell
python "<skill>/scripts/finish_video.py" "<native.mp4>" "<finished.mp4>"
~~~

Paths are inputs; no project-specific media or paths are bundled. Read helper help and the relevant reference before mutations.
