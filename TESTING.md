# Verification record

Version 0.3.1, tested on 14 December 2026 with Windows, desktop PowerPoint 16.0, Windows PowerShell 5.1 and Python 3.12. Disposable presentations and isolated install directories were used.

## Automated and native checks

| Area | Result |
| --- | --- |
| Portable suite | 27 tests passed: resource resolution, reused instances, local media path relocation, source preservation, animation effects, repeated animation passes, transitions, relationships, malformed XML and SRT validation. |
| Native smoke suite | 13 assertions passed: Animation Pane editability, UTF-8 content, narration/music settings, live snapshots, changed-source rejection, conflict copies, backups, unrelated unsaved presentations and nonempty MP4 export. |
| Extended media export | Four-slide deck exported through PowerPoint at 720p with generated transparent PNG artwork, separate animated objects, all five supported component effects, Morph/fade/none transitions, portrait and landscape video, per-slide audio and cross-slide music. |
| Rendered timing | Decoded audio confirmed requested narration offsets and continuous music across transitions. Pixel checks confirmed outgoing/return motion, appearance/disappearance and changing frames in both recordings. |
| Native round trip | Opening and saving the animated deck in PowerPoint retained all component effects in the Animation Pane and preserved media playback. The round-tripped file exported successfully. |
| Visual direction | A separate sparse three-scene illustrated scenario exported at 1080p. It shows a queue, a cleared obstruction and movement, with separate reusable actors and a concluding benefit. Its generated image and test footage are not bundled. |
| Existing outputs | Compose, Inspect, Render and Export rejected existing output paths and left the existing files/directories unchanged. |
| Installation | Standalone installation verified copied hashes and rejected an existing destination. GitHub marketplace/plugin installation was checked in an isolated Codex home. |

## Corrections made during testing

- Place absolute-time additions alongside the existing initial playback effects so media does not delay them and the native Animation Pane retains them.
- Configure media in two passes so adding another recording or soundtrack does not reset earlier start times or volumes.
- Read scene JSON explicitly as UTF-8 on Windows PowerShell 5.1.
- Rebase existing local picture/audio/video paths when resolving a scene into a different directory.
- Check XML throughout the package and references whose entire relationship part is missing. Validate a candidate before creating its output file.
- Reject nonfinite motion coordinates and subtitle video durations.
- Hash files with .NET directly, so snapshots and installer verification work even when a child PowerShell inherits an incompatible module search path.

## Reproduce

~~~powershell
python -B -m unittest discover -s tests -v
& ".\tests\native_smoke.ps1" -Out "C:\Temp\powerpoint-video-studio-test"
~~~

The native output directory must be new. To test an installed copy, pass `-SkillRoot` with its `powerpoint-video-studio` skill directory. The script creates a test SVG and calibration audio locally, requires no image or speech service, and does not quit PowerPoint.

## Limits of this record

This verifies the included helpers and observed native exports on the host above. It does not establish compatibility with every PowerPoint edition, codec or image/speech provider. Generated transparent PNG and supplied SVG workflows were exercised; transparency in every video container was not.

Image generation was exercised through an available Codex tool. Hosted transcription and speech synthesis are optional external capabilities, not implementations supplied by this plugin. Calibration tones verify playback timing and levels; they are not a listening assessment of a user's narration.

The extended export lasted about 19.74 seconds against a 19.5-second native timing estimate. Native frame rounding requires checking the final MP4 when a brief has a strict duration cap. Visual direction remains subject to the user's brief and review; passing functional tests does not certify the creative quality of every future video.
