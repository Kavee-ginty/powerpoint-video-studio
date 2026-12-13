# Timing and captions

Track planned narration, native slide/transition timing, and rendered MP4 timestamps separately. Native export can introduce per-slide rounding. Do not mux an old schedule-aligned master onto a separately rendered video without checking boundaries.

Inspect reports raw and effective transition duration: effective is zero for no transition. Its total is an estimate. Verify actual rendered duration against the user's cap.

Transcribe retained audio rather than the earlier script. Correct clear recognition errors. Map words through audio cuts and final rendered slide/audio starts, including local gaps and separate takes.

Use one or two lines, about 42 characters per line, with natural phrase breaks. Avoid orphan words and captions held over long silent scenes. Check ordering, overlap, reading rate and ending. Manually review names and percentages.

The helper writes and validates prepared timed cues; it does not transcribe audio or discover synchronization.

~~~json
{"cues":[
  {"start":6.2,"end":8.8,"text":"The first spoken phrase."},
  {"start":8.9,"end":11.5,"text":"The next phrase continues here."}
]}
~~~

~~~powershell
python "<skill>/scripts/pptx_tools.py" srt "<cues.json>" "<captions.srt>" --video-duration 120
~~~

Deliver sidecar SRT unless burned-in captions were requested. SRT does not create hosting-platform chapters. Verify current platform support when advising on hosting.
