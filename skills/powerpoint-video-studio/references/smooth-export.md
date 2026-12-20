# Smooth export

Keep the editable deck and native MP4. Finish a copy after desktop PowerPoint renders the animation. Use FFmpeg on PATH or the optional Python package imageio-ffmpeg. If unavailable, arrange entrance and exit fades and music timing in the deck and verify the rendered result.

## Timing

Reserve 3.5 seconds before storyboarding. Start at the background colour and fade up to the first frame over one second. Delay the complete source audio, visuals and captions by that second. After the source ends, hold the final frame for 0.85 seconds, then fade to the background colour over 1.65 seconds. Keep a readable first and last frame in the source. Remove any automatic blank end slide before export.

Skip this pass for existing fades or seamless loops. For a fixed runtime with no spare time, use available silent handles or adjust the scene plan with the user. Preserve spoken words, pauses and speed.

## Command

Run from the skill directory with a fresh MP4 name. Use the SRT timed to the unpadded export. Omit unused options.

~~~powershell
python scripts/finish_video.py native.mp4 final.mp4 --captions native.srt --music bed.mp3 --music-db -18 --color 101D3B
~~~

The helper renders H.264 at 30 fps and writes final.srt alongside the video when captions are provided. The colour is a six-digit RGB hex value. Choose a colour from the design. The source can be silent, narrated or already mixed.

Use --music only with silent or voice-only exports. Choose a continuous section long enough for the entire finished video. The music starts at zero, fades up over a second and fades down over the final 2.5 seconds. Short tracks are padded with silence. Music gain is relative to the supplied recording. Check it against speech and adjust without abrupt boosts. For a premixed source, omit --music and prepare the music fades before mixing. The helper preserves the existing audio timing relative to the animation and cannot extend an embedded music bed independently.

Check the first word, sync at a visible action, final word, music tail and final frame in the finished MP4. Verify duration and caption offsets. If captions were prepared from the finished video, use them directly without shifting again. Deliver the native editable deck and clarify that the finishing pass applies to the MP4.
