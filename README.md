# PowerPoint Video Studio

A skills-only Codex plugin for making editable PowerPoint videos. Version 0.1.0.

It packages a reusable workflow plus local helpers. The skill plans scenes, creates native text and diagrams, animates individual components, adds Morph/fade transitions, prepares visual resources, integrates recordings and voice, adds music and subtitles, preserves edits in an open presentation, and exports an MP4 through desktop PowerPoint.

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
- Optional FFmpeg for media trimming, sound preparation and export inspection.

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

- Native deck composition from scene JSON, rendering and video export.
- Additive timed fades, appear/disappear effects and motion paths.
- Native Morph/fade transition markup.
- Embedded local images, video, narration and cross-slide background music.
- Live-deck snapshots and guarded application of validated changes.
- Structural package checks and SRT generation from timed cues.

Codex uses the skill's references to orchestrate the creative work. The deterministic helpers are not a one-command director, a transcription engine or a complete PowerPoint SDK. Resource generation and advanced styling use available Codex tools and the user's brief.

## Privacy and scope

The package includes no assets, paths, recordings or private information from the project that inspired it. It has no server, telemetry, hooks or bundled credentials. It does not publish a video or change cloud sharing. Source recordings and live user edits are preserved by the workflow.

The native driver only closes presentations it opened, except an explicitly authorized Apply operation replacing its guarded original. It does not quit PowerPoint or other applications.
