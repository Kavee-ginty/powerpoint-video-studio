# Resources, recordings and sound

## Visual resources

For generating separate actors/props and turning them into custom animated scenes, use [asset-based scenes](asset-scenes.md). This includes the library format and the generation-to-PowerPoint workflow.

Prefer supplied logos, screenshots and artwork. For new images use available image-generation or search tools. Inspect local source art before editing it. Preserve alpha and proportions. Keep attribution and usage conditions in notes. Do not bundle another user's private or branded resources into the skill.

An SVG picture has crisp edges but is not automatically a set of individually animated shapes. Split meaningful components or use native diagram objects when independent animation is needed. Do not invent app screenshots as evidence.

## Recordings

For new web app footage, follow [browser recording](browser-recording.md). Use the generated timing map to align editable narration. Check the real click, wait and result in the rendered slide.

Inspect footage before choosing cuts. Identify the full required action sequence and remove idle intervals. Preserve relevant clicks, confirmations, role changes and completion states. Store source intervals in a cut map. Do not call accelerated or rearranged clips an uninterrupted recording.

Preserve portrait footage and enlarge it vertically. Retain desktop footage's useful width and controls. Keep overlays short enough to follow the recording.

When real actions are inaccessible, ask for a specific recording and provide tabs, actions and fields to show. Continue other scene work while waiting.

## Voice

Use recorded wording as the source of truth. A script is context, not permission to restore lines the user shortened or changed.

If cleanup was authorized, remove repeated takes and idle gaps, preserving speed by default. Retain the source and cut map. Use short anti-click fades. Do not synthesize or clone a voice beyond the requested scope and supported authorized tools.

Per-slide narration is easier to align than a monolithic master. Embed one supported audio clip on each spoken slide and play at content time zero after the incoming transition. Apply local speech offsets once, either inside the clip or in playback delay.

Check retained takes. Correct caption recognition errors in proper names and technical terms without treating automatic spellings as pronunciation evidence.

## Music

Measure or listen to music against the voice. A commercial track may be much louder than a quiet recording. A useful starting point is music 15 to 20 dB below narration loudness, adjusted by listening.

For continuity, embed a prepared continuous soundtrack with acrossSlides, hidden during playback. Use soft joins and start/end fades when repeating a shorter track. Keep narration independently editable when practical.

Use FFmpeg when available for clipping, audio preparation and transparent animation conversion. Resolve the executable; do not hardcode the author's installation. Bounded decoding threads can reduce memory pressure on Windows.

Native export retries need a fresh output path: a failed attempt may leave a zero-byte file. Test supported formats and native behavior before changing speech or rebuilding a whole deck.

## Transparency and backgrounds

Check source alpha and actual native export. A MOV container does not guarantee transparency survives the playback route. GIF/image-sequence or correctly composited video can be fallbacks; explain relevant limitations.

Coordinate canvas, recording margins and illustration fills. Keep the website footage distinct when requested rather than recoloring its pixels just to match a slide.
