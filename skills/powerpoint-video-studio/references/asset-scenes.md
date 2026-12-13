# Custom scenes from visual assets

Use this workflow for illustrated problem scenarios, process demonstrations, animated characters/vehicles, or a custom scene built from generated pictures and supplied artwork. It extends native slide authoring; it does not require a new rendering engine.

## Plan the action before generating resources

Describe what the viewer should observe: an actor moves, reaches an obstacle, waits, repeats work, exchanges an object, or takes a better route. Translate that into scene layers and independently moving parts.

For example, a warehouse congestion scene could use a floor background, shelves, two separate vehicle pictures, a worker picture and a route overlay. Animate the vehicles meeting and waiting. Do not generate a single warehouse picture with the actors baked into it and call that a component animation.

A small local asset library should record each asset's ID, path, role and source. Record relevant perspective/style constraints and state variants. Separate the library's asset ID from each placed instance's shape name: two actors may reuse one image while moving independently.

## Generate or acquire the missing parts

Prefer suitable supplied resources. Reuse an existing project asset library when it matches the requested scene. For missing resources, use available image generation, design or image-search tools and follow their own usage instructions.

When the request authorizes scene creation and generation tools are available, create the required resources and continue into assembly. Do not hand the user a list of images to make themselves. Ask for a source only when it must be real, user-specific or unavailable with current tools.

Choose a common visual brief: viewing angle, drawing style, palette, lighting direction, outline weight and scale relationships. Use generated reference images or supplied artwork to maintain consistency when supported.

Generate independently moving actors and props as separate transparent PNGs where possible. Request the whole object, clean silhouette, consistent view, no background, no baked-in labels, and clearance around edges. Keep text as native PowerPoint text. Use actual SVG resources when available; do not rename a generated raster file to .svg.

Background images should leave needed paths and working areas clear. Animated actors must not appear a second time baked into the background.

Example generation brief:

> Create one complete side-view delivery vehicle as an isolated transparent PNG, facing right. Match the supplied reference's flat illustration style, palette and outline weight. No ground plane, background, caption or cropped edges. This will be a separate moving object in a PowerPoint scene.

Generate only useful variants: loaded/empty, open/closed or another pose when the visible action needs it. Keep variants' framing and proportions aligned so a swap does not jump. For an approved real logo or product, use the supplied source rather than inventing a replacement.

## Inspect and prepare

View every resource before use. Check actual alpha, edge quality, cropping, perspective and consistency. A file extension or an alpha-capable PNG format does not prove that the background is transparent.

If an available image tool supports editing, request background removal or a matching variant through that tool. Preserve source files. Use cropping/conversion tools only when appropriate to the resource; do not silently erase image details or claim a raster became a native editable drawing.

Record provenance separately from the drawing. Web assets need source and relevant attribution/usage information. Generated actors are illustrative resources, not evidence of a real app state.

## Library and scene specification

The portable scene_assets.py helper resolves image asset references into the picture elements accepted by Compose. It checks local files and stable names. It does not generate images, download URLs or edit the image pixels.

library.json:

~~~json
{
  "assets": [
    {"id":"vehicle","path":"assets/vehicle.png","role":"actor","view":"side","style":"flat illustration","origin":{"kind":"generated","tool":"image generation"}},
    {"id":"obstacle","path":"assets/obstacle.svg","role":"prop","view":"side","style":"flat illustration","origin":{"kind":"provided"}}
  ]
}
~~~

scene.json:

~~~json
{
  "width":960,
  "height":540,
  "slides":[{
    "duration":6,
    "background":"#F0F0EA",
    "elements":[
      {"asset":"obstacle","name":"Obstacle","x":500,"y":260,"w":100,"h":100},
      {"asset":"vehicle","name":"Vehicle-1","x":100,"y":270,"w":200,"h":90,"fit":"contain"},
      {"asset":"vehicle","name":"Vehicle-2","x":650,"y":270,"w":200,"h":90,"flipHorizontal":true}
    ]
  }]
}
~~~

Library paths resolve from the library JSON location. Local picture/audio/video paths already in the scene resolve from the original scene JSON and are rebased when the output is written elsewhere. Scene element order is back-to-front. Each instance remains an independent image shape. Use fit contain for actors; stretch is explicit and should be reserved for intentional deformation or backgrounds that were designed to match the frame. Rotation and horizontal/vertical flips apply to the individual instance, not the shared source file.

~~~powershell
python "<skill>/scripts/scene_assets.py" check "<library.json>"
python "<skill>/scripts/scene_assets.py" compose "<library.json>" "<scene.json>" "<new-resolved-scene.json>"
& "<skill>/scripts/powerpoint.ps1" -Action Compose -Spec "<new-resolved-scene.json>" -Out "<new-scene.pptx>"
~~~

## Animate the scenario

Use the existing timed animation helper with the placed instance names:

~~~json
{
  "effects":[
    {"slide":1,"shape":"Vehicle-1","kind":"motion","start":0.4,"duration":2,"dx":180,"dy":0},
    {"slide":1,"shape":"Vehicle-2","kind":"motion","start":0.4,"duration":2,"dx":-140,"dy":0},
    {"slide":1,"shape":"Obstacle","kind":"fade-in","start":0.1,"duration":0.3}
  ]
}
~~~

A wait can simply be a pause between movements. For an object's new state, place aligned variant images and time disappear/appear effects. For repeated effort, show distinct outgoing/return trips. Motion endpoints are relative to the shape's original position. For a return after moving 180 points right, add a later motion with fromDx 180 and dx 0; without fromDx a new leg starts at the original position. Match fromDy/dy for vertical legs. Use successive scene states when that is clearer, and verify the whole path in native playback.

Use separate layers for routes and explanatory overlays; native editable diagram elements are useful for these. For multi-object continuity across slides, preserve names and asset proportions and use Morph when appropriate.

Preview the actual native export. Check actor clearance, layer order, aligned pivots, image visibility, motion direction, pauses and whether the difficulty/solution is visually understandable. If a scene has too many moving parts, simplify the composition rather than increasing explanatory text.
