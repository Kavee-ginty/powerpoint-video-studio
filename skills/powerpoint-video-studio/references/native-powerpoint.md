# Native PowerPoint

The PowerShell helper uses Windows desktop PowerPoint COM automation. It requires local execution permission and does not install services or alter global application settings.

## Actions

- **Doctor** reports version and automation availability.
- **Snapshot** saves an open original and creates a source copy, or copies a closed original. It writes original path and hashes to snapshot.json. The output directory must be new.
- **Compose** creates a new deck from JSON with native text/boxes, supplied images and embedded media. It refuses to overwrite.
- **Inspect** reports timing, shape IDs/names, geometry, media and animation counts.
- **Render** exports every slide to PNG in a new directory.
- **Export** renders an MP4 with recorded timings. Use a fresh path on every attempt.
- **Apply** applies a validated candidate using snapshot.json. It preserves a backup; changed source content or unsaved edits produce a conflict copy and stop.

Use pptx_tools.py animate for additive, absolute-time fade/appear/motion effects without rewriting existing timing.

## Scene specification

Paths are relative to the JSON file unless absolute. Geometry and font sizes are PowerPoint points.

~~~json
{
  "width":960, "height":540,
  "slides":[
    {
      "duration":6, "background":"#F0F0EA",
      "transition":{"type":"none","duration":0},
      "elements":[
        {"kind":"text","name":"Title","text":"A better next trip","x":40,"y":35,"w":820,"h":65,"fontSize":36,"bold":true},
        {"kind":"box","name":"Receiving","text":"Receive","x":70,"y":225,"w":200,"h":100,"fill":"#D4FF3A","fontSize":28}
      ]
    },
    {
      "duration":6, "transition":{"type":"morph","duration":1},
      "elements":[
        {"kind":"text","name":"Title","text":"A better next trip","x":40,"y":35,"w":820,"h":65,"fontSize":36,"bold":true},
        {"kind":"box","name":"Receiving","text":"Receive","x":400,"y":225,"w":200,"h":100,"fill":"#D4FF3A","fontSize":28}
      ]
    }
  ]
}
~~~

Picture elements use kind picture and path,x,y,w,h. Images default to fit contain, centered inside the supplied frame while preserving source proportions; use fit stretch only when intentional. Optional rotation (degrees), flipHorizontal and flipVertical transform the placed instance. Element order is back-to-front. [Asset-based scenes](asset-scenes.md) resolve reusable generated or supplied resources into these picture elements.

Audio/video use a local path and embed it, with optional start, volume (0 to 1), and audio acrossSlides. Audio is hidden during playback.

Compose is a focused bootstrap, not a complete layout engine. Use available presentation tools or project-local native scripts for advanced work. Native explanatory diagrams are appropriate; do not approximate decorative photographs with primitives.

~~~powershell
& "<skill>/scripts/powerpoint.ps1" -Action Compose -Spec "<scene.json>" -Out "<new-source.pptx>"
~~~

## Precise component effects

~~~json
{
  "effects":[
    {"slide":1,"shape":"Receiving","kind":"fade-in","start":0.4,"duration":0.45},
    {"slide":1,"shape":"Receiving","kind":"motion","start":2,"duration":1.2,"dx":180,"dy":0}
  ],
  "transitions":[{"slide":2,"type":"morph","duration":1}]
}
~~~

~~~powershell
python "<skill>/scripts/pptx_tools.py" animate "<source.pptx>" "<effects.json>" "<new-candidate.pptx>"
~~~

Starts are absolute seconds after the incoming transition. Motion dx,dy are endpoint offsets from the shape's original position in PowerPoint points. Optional fromDx,fromDy set a leg's starting offsets (default zero), so a later return leg can begin at the previous endpoint. Supported effects: fade-in, fade-out, appear, disappear and motion. Effects append to automatic timing. Inspect existing entrances before adding another one to the same shape.

Morph uses native markup supported by current desktop PowerPoint. Older editions may not support it. Fade and none are also supported.

## Complex existing timelines

Native deletion/recreation of animated shapes can rewrite neighboring animation references. Prefer small OOXML edits or native edits on a disposable candidate, then compare original shape and timing records.

For new media XML, derive shape, relationships and playback nodes from a disposable native file made by the installed PowerPoint version. Keep shape IDs, time-node IDs, relationship IDs and targets consistent. Preserve video playback nodes. Empty r:id attributes on action hyperlinks can be removed for strict validation; legitimate media links must remain.

An animated GIF derived from a supplied alpha MOV can be a useful fallback when transparent video does not render correctly. Verify alpha and timing in the native export.

## Guarded application

~~~powershell
& "<skill>/scripts/powerpoint.ps1" -Action Apply -Deck "<validated.pptx>" -Snapshot "<work>/snapshot.json"
~~~

Audit, render and verify relevant playback before Apply. The guard stops on dirty live state or changed disk content. Merge onto the conflict copy instead of forcing replacement.
