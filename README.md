# PowerPoint Video Studio

A skills-only Codex plugin for making editable PowerPoint videos. Version 0.5.0.

It packages a reusable workflow plus local helpers. The skill plans scenes, creates native text and diagrams, animates individual components, adds Morph/fade transitions, prepares visual resources, integrates recordings and voice, adds music and subtitles, preserves edits in an open presentation, and exports an MP4 through desktop PowerPoint.

## Watch the demo

[![Watch the 26-second PowerPoint Video Studio rocket launch demo](demo/pvs-thumbnail.png)](https://cdn.jsdelivr.net/gh/Kavee-ginty/powerpoint-video-studio@main/demo/pvs-rocket.mp4)

[Watch or download the 26-second rocket launch (MP4)](https://github.com/Kavee-ginty/powerpoint-video-studio/raw/refs/heads/main/demo/pvs-rocket.mp4) · [Captions](demo/pvs-rocket.srt)

A presenter asks for a rocket launch. The demo shows how Codex plans the scene, then PowerPoint animates the countdown and liftoff. The finished video uses a one-second opening fade, a short hold and a gradual fade out. Music by BerryDeep. The demo and captions are separate from the installed skill.

## More videos made with PowerPoint Video Studio

| [Omashu demo](https://youtu.be/YcQVI_foToc) | [KindBite demo](https://youtu.be/h7vkRQJCXrE) |
| :---: | :---: |
| [![Watch the Omashu demo on YouTube](https://i.ytimg.com/vi/YcQVI_foToc/maxresdefault.jpg)](https://youtu.be/YcQVI_foToc) | [![Watch the KindBite demo on YouTube](https://i.ytimg.com/vi/h7vkRQJCXrE/maxresdefault.jpg)](https://youtu.be/h7vkRQJCXrE) |

## Smooth openings and endings

Use [the finishing helper](skills/powerpoint-video-studio/references/smooth-export.md) on a fresh PowerPoint export. It adds 3.5 seconds and can mix a separate music track and shift SRT captions with the narration.

## Install with one agent prompt

Copy this into a Codex chat with local terminal access:

> Install PowerPoint Video Studio from https://github.com/Kavee-ginty/powerpoint-video-studio as a Codex plugin. Run "codex plugin marketplace add Kavee-ginty/powerpoint-video-studio", then "codex plugin add powerpoint-video-studio@powerpoint-video-studio". Verify that it is installed.

If the client does not support plugin installation, install the standalone skill instead:

> Use $skill-installer to install https://github.com/Kavee-ginty/powerpoint-video-studio/tree/main/skills/powerpoint-video-studio.

Both forms provide the same workflow. Install one form, not both. Installation does not install or license Microsoft PowerPoint.

## Requirements

- Windows with installed, activated desktop Microsoft PowerPoint for native automation and rendering.
- Codex with permission to execute local PowerShell and Python 3.10+.
- Optional image-generation, image-search, transcription or speech tools in the user's Codex environment.
- FFmpeg or imageio-ffmpeg for optional smooth exports, media trimming and sound preparation.

PowerPoint for the web is not the native rendering engine. The plugin does not include PowerPoint, a Microsoft license, image models, speech models, API keys or a hosted renderer. Non-Windows users can use the planning and portable XML/subtitle helpers; the included native driver is Windows-only.

## Install the standalone skill

Extract this package and run:

~~~powershell
& ".\install-skill.ps1"
~~~

It copies the bundled skill into the current user's .agents/skills directory, verifies file hashes, and refuses to overwrite an existing skill. For a project-specific installation, pass an explicit path:

~~~powershell
& ".\install-skill.ps1" -Destination "C:\MyProject\.agents\skills\powerpoint-video-studio"
~~~

It is available on the next Codex turn. Restart Codex if it does not appear.

Example prompt:

> Use $powerpoint-video-studio to create a 60-second product explainer with individually animated editable shapes, smooth transitions and my recorded voice. Preserve edits I make in the open PowerPoint.

## Install as a local plugin

The package includes a portable plugin.json, a Codex compatibility manifest and a marketplace catalog.

With a Codex CLI version that supports marketplace management:

~~~powershell
codex plugin marketplace add Kavee-ginty/powerpoint-video-studio
codex plugin add powerpoint-video-studio@powerpoint-video-studio
~~~

These commands register the GitHub marketplace and install its plugin on supporting Codex versions. If the CLI can register marketplaces but cannot install plugins, open the desktop Plugins Directory, choose the PowerPoint Video Studio source and install it there. The standalone skill installation is an alternative that needs no marketplace configuration.

Do not install both forms unless you intentionally want two copies listed.

## Share with others

Share https://github.com/Kavee-ginty/powerpoint-video-studio and the installation prompt above. Other users can install the standalone skill or add the repository as a marketplace.

The GitHub repository is a distribution source, not a listing in the public OpenAI Plugins Directory. Public-directory submission is a separate process. No release license has been selected.

Official documentation:

- https://learn.chatgpt.com/docs/build-skills
- https://developers.openai.com/plugins/build/plugins
- https://developers.openai.com/plugins/deploy/submission

## What is automated

- Browser capture in desktop and emulated phone layouts, with click cues, result checks and timed MP4 clips.
- Native deck composition from scene JSON, rendering and video export.
- Additive timed fades, appear/disappear effects and motion paths.
- Native Morph/fade transition markup.
- Embedded local images, video, narration and cross-slide background music.
- Asset-library resolution into independent picture instances, with aspect-ratio preservation, rotation and mirroring.
- Live-deck snapshots and guarded application of validated changes.
- Structural package checks and SRT generation from timed cues.

Codex uses the skill's references to orchestrate the creative work. The deterministic helpers are not a one-command director, a transcription engine or a complete PowerPoint SDK. Resource generation and advanced styling use available Codex tools and the user's brief.

## Record a working web app

> Use $powerpoint-video-studio to record the pickup workflow in my local demo app. Inspect the controls, enter sample data, select a service and show the confirmation. Record desktop and phone views, trim idle waits, and embed both clips in an editable PowerPoint.

Codex prepares a workflow from the accessible app. The recorder runs it in a fresh browser session per layout, so use a demo environment where actions can safely repeat. It checks the expected visible result, highlights interactions and trims nearly still footage during explicit waits. Each capture includes silent H.264 clips, an action timing map and a scene file. Add voice and music separately.

Browser recording uses optional Playwright and imageio-ffmpeg dependencies. The [setup and workflow guide](skills/powerpoint-video-studio/references/browser-recording.md) includes a sample plan. Existing installs can refresh the marketplace with `codex plugin marketplace upgrade powerpoint-video-studio` and then run the plugin add command above.

The recorder supports a single browser tab on one app origin. Phone mode emulates the mobile web layout. Use supplied footage for native device screens, sign-ins and multi-window flows.

## Generate resources and animate custom scenarios

Ask for a visual scenario rather than preparing every picture yourself:

> Use $powerpoint-video-studio to illustrate the problem my app solves. Generate the missing actors, props and background in a consistent style, keep moving objects on separate transparent images, and assemble and animate the scene in PowerPoint.

The skill plans independently moving components, reuses suitable supplied resources, generates or sources missing ones through available Codex tools, records them in a local asset library, and builds each instance as its own PowerPoint picture object. It then adds motion paths, timed state swaps and transitions.

For example, a congestion scene can have a background, shelves, two separately moving vehicles, workers and route overlays. Another app might use customers, documents, devices or service counters. Resource creation follows the requested scenario and style rather than a fixed warehouse template.

Image-generation access is supplied by the user's Codex environment. The plugin does not bundle a model or require an API key of its own. If a required tool is unavailable, Codex explains the missing capability and uses supplied resources or completes the independent work. A picture is independently animatable, but its internal drawing is not automatically editable as native PowerPoint paths.

See [the asset-scene workflow](skills/powerpoint-video-studio/references/asset-scenes.md) for generation prompts, library/scene JSON and assembly commands.

## Default direction for app videos

App explainers now use a [visual storytelling guide](skills/powerpoint-video-studio/references/story-and-visual-direction.md): short headlines, fewer subtitles, large recordings and illustrations, visible problem scenarios, purposeful component animation, plain narration and a clear ending. Overlays explain the general process while the recording supplies the example. Credits and disclosures are consolidated when requirements allow.

These are creative defaults, not a fixed slide template. Ask for another style when needed. Small edits to existing presentations preserve their approved design.

> Use $powerpoint-video-studio to make an app explainer. Follow its default visual direction: show the problem through a custom animated scenario, use an early solution hook, keep text sparse, enlarge the real workflow recordings, reveal decisions in order, and end with a clear benefit.

## Testing

Portable checks can be run with:

~~~powershell
python -m unittest discover -s tests -v
~~~

After setting up the recorder, run the isolated browser test with the recorder Python interpreter. It starts a temporary loopback demo and requires a fresh output folder.

~~~powershell
& "$env:LOCALAPPDATA\PowerPointVideoStudio\capture-0.4\Scripts\python.exe" -B tests/browser_smoke.py .\test-output\browser
~~~

Native checks require Windows, desktop PowerPoint and Python. Use a new disposable output directory:

~~~powershell
& ".\tests\native_smoke.ps1" -Out "C:\Temp\powerpoint-video-studio-test"
~~~

The native test covers animation-pane editability, media settings, UTF-8 text, snapshots, conflict guards, backups, rendering, MP4 export and SRT creation. Use `-SkillRoot` to test a separately installed skill. It does not close unrelated presentations. Review the resulting video too; file creation alone does not prove correct motion or audio timing.

See [the verification record](TESTING.md) for tested behavior and limits.

## Privacy and scope

The package includes no assets, paths, recordings or private information from the project that inspired it. It has no server, telemetry, hooks or bundled credentials. It does not publish a video or change cloud sharing. Source recordings and live user edits are preserved by the workflow.

The native driver only closes presentations it opened, except an explicitly authorized Apply operation replacing its guarded original. It does not quit PowerPoint or other applications.
