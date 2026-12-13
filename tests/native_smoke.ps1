<# Run on Windows with desktop PowerPoint and Python. All files are disposable. #>
[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$Out,[string]$Python='python',[string]$SkillRoot)
$ErrorActionPreference='Stop'
$root=[IO.Path]::GetFullPath($Out)
if(Test-Path -LiteralPath $root){throw 'Test output must be a new directory'}
New-Item -ItemType Directory -Path $root|Out-Null
$repo=Split-Path -Parent $PSScriptRoot
if(-not $SkillRoot){$SkillRoot=Join-Path $repo 'skills\powerpoint-video-studio'}
$driver=Join-Path $SkillRoot 'scripts\powerpoint.ps1'
$portable=Join-Path $SkillRoot 'scripts\pptx_tools.py'
$checks=@()
function Assert($ok,[string]$message){if(-not $ok){throw $message};$script:checks+=$message;Write-Output "PASS: $message"}
function FileHash([string]$Path){
 $stream=[IO.File]::OpenRead($Path);$sha=[Security.Cryptography.SHA256]::Create()
 try{return ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-','')}
 finally{$sha.Dispose();$stream.Dispose()}
}
function ReadSlide([string]$path){
 Add-Type -AssemblyName System.IO.Compression.FileSystem
 $zip=[IO.Compression.ZipFile]::OpenRead($path)
 try{$reader=New-Object IO.StreamReader($zip.GetEntry('ppt/slides/slide1.xml').Open());try{return $reader.ReadToEnd()}finally{$reader.Dispose()}}finally{$zip.Dispose()}
}
@'
import json, math, struct, sys, wave
from pathlib import Path
r=Path(sys.argv[1])
(r/'actor.svg').write_text('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 100"><path d="M0 20H130V0L200 50L130 100V80H0Z" fill="#2866aa"/></svg>')
for name,hz,seconds in [('voice',440,2),('music',110,12)]:
 with wave.open(str(r/(name+'.wav')),'wb') as w:
  w.setparams((1,2,24000,0,'NONE','not compressed'))
  w.writeframes(b''.join(struct.pack('<h',round(8000*math.sin(2*math.pi*hz*i/24000))) for i in range(24000*seconds)))
actor={'kind':'picture','name':'!!Actor','path':'actor.svg','x':50,'y':200,'w':200,'h':200}
title={'kind':'text','name':'Title','text':'Caf\u00e9 \u65e5\u672c\u8a9e native test','x':40,'y':30,'w':800,'h':60}
scene={'width':960,'height':540,'slides':[
 {'duration':4,'transition':{'type':'none'},'elements':[title,actor,
  {'kind':'audio','name':'Voice','path':'voice.wav','start':.5,'volume':.65},
  {'kind':'audio','name':'Music','path':'music.wav','start':0,'volume':.1,'acrossSlides':2}]},
 {'duration':4,'transition':{'type':'morph','duration':.5},'elements':[title,dict(actor,x=650)]}]}
(r/'scene.json').write_text(json.dumps(scene,ensure_ascii=False),encoding='utf-8')
effects={'effects':[
 {'slide':1,'shape':'Title','kind':'fade-in','start':.1,'duration':.4},
 {'slide':1,'shape':'!!Actor','kind':'motion','start':1,'duration':1,'dx':200},
 {'slide':1,'shape':'!!Actor','kind':'motion','start':2.5,'duration':1,'fromDx':200,'dx':0}]}
(r/'effects.json').write_text(json.dumps(effects))
(r/'cues.json').write_text(json.dumps({'cues':[{'start':.5,'end':2.5,'text':'A disposable native playback test.'}]}))
'@ | & $Python - $root
if($LASTEXITCODE -ne 0){throw 'Fixture creation failed'}
& $driver -Action Doctor
& $driver -Action Compose -Spec (Join-Path $root 'scene.json') -Out (Join-Path $root 'source.pptx')
& $Python $portable animate (Join-Path $root 'source.pptx') (Join-Path $root 'effects.json') (Join-Path $root 'animated.pptx')
if($LASTEXITCODE -ne 0){throw 'Animation failed'}
$app=New-Object -ComObject PowerPoint.Application
$prior=@($app.Presentations|ForEach-Object FullName)
$sentinel=$null
try{
 $p=$app.Presentations.Open((Join-Path $root 'animated.pptx'),-1,0,0)
 Assert ($p.Slides.Item(1).TimeLine.MainSequence.Count -eq 5) 'Component effects remain editable beside media playback'
 $p.SaveCopyAs((Join-Path $root 'roundtrip.pptx'),24);$p.Close()
 $xml=[xml](ReadSlide (Join-Path $root 'roundtrip.pptx'))
 Assert ($xml.get_InnerText().Contains(('Caf'+[char]0xE9+' '+[char]0x65E5+[char]0x672C+[char]0x8A9E))) 'UTF-8 scene text survives Windows PowerShell 5.1'
 $ns=New-Object Xml.XmlNamespaceManager($xml.NameTable);$ns.AddNamespace('p','http://schemas.openxmlformats.org/presentationml/2006/main')
 $volumes=@($xml.SelectNodes('//p:cMediaNode/@vol',$ns)|ForEach-Object Value)
 Assert ($volumes -contains '65000' -and $volumes -contains '10000') 'Adding music preserves narration volume'
 Assert ($null -ne $xml.SelectSingleNode('//p:cTn[@presetClass="mediacall"]/p:stCondLst/p:cond[@delay="500"]',$ns)) 'Narration retains its requested delayed start'
 $sentinel=$app.Presentations.Add(0)
 $s=$sentinel.Slides.Add(1,12);$s.Shapes.AddTextbox(1,10,10,300,100).TextFrame.TextRange.Text='Unrelated unsaved test'
 $original=Join-Path $root 'original.pptx'
 Copy-Item -LiteralPath (Join-Path $root 'roundtrip.pptx') -Destination $original
 $live=$app.Presentations.Open($original,0,0,0)
 $live.Slides.Item(1).Shapes.Item('Title').TextFrame.TextRange.Text='Live edit before snapshot'
 & $driver -Action Snapshot -Deck $original -Out (Join-Path $root 'snapshot')
 Assert ((ReadSlide (Join-Path $root 'snapshot\source-live.pptx')) -match 'Live edit before snapshot') 'Snapshot captures unsaved live text'
 $candidate=Join-Path $root 'candidate.pptx';$live.SaveCopyAs($candidate,24)
 $before=FileHash $original
 $live.Slides.Item(1).Shapes.Item('Title').TextFrame.TextRange.Text='Later unsaved user edit'
 $blocked=$false
 try{& $driver -Action Apply -Deck $candidate -Snapshot (Join-Path $root 'snapshot\snapshot.json')}catch{$blocked=$_.Exception.Message -match 'Source changed'}
 Assert ($blocked -and $live.Saved -ne -1) 'Apply rejects later unsaved user edits'
 Assert ((FileHash $original) -eq $before) 'Rejected apply leaves disk original intact'
 $conflicts=@(Get-ChildItem -LiteralPath (Join-Path $root 'snapshot') -Filter 'concurrent-user-edits-*.pptx')
 Assert ($conflicts.Count -eq 1 -and (ReadSlide $conflicts[0].FullName) -match 'Later unsaved user edit') 'Conflict copy preserves latest text'
 & $driver -Action Snapshot -Deck $original -Out (Join-Path $root 'fresh-snapshot')
 $live.SaveCopyAs((Join-Path $root 'latest-candidate.pptx'),24)
 & $driver -Action Apply -Deck (Join-Path $root 'latest-candidate.pptx') -Snapshot (Join-Path $root 'fresh-snapshot\snapshot.json')
 Assert ((ReadSlide $original) -match 'Later unsaved user edit') 'Clean apply preserves latest captured user edit'
 Assert (@(Get-ChildItem -LiteralPath $root -Filter '.ppt-video-backup-*.pptx').Count -eq 1) 'Apply creates a backup'
 Assert ($sentinel.Saved -ne -1 -and $sentinel.Slides.Item(1).Shapes.Item(1).TextFrame.TextRange.Text -eq 'Unrelated unsaved test') 'Unrelated live presentation remains unchanged'
 $current=@($app.Presentations|Where-Object FullName -eq $original);$current[0].Close()
 & $driver -Action Snapshot -Deck $original -Out (Join-Path $root 'disk-snapshot')
 $disk=$app.Presentations.Open($original,0,0,0)
 $disk.Slides.Item(1).Shapes.Item('Title').TextFrame.TextRange.Text='Concurrent disk edit';$disk.Save();$disk.Close()
 $blocked=$false
 try{& $driver -Action Apply -Deck $candidate -Snapshot (Join-Path $root 'disk-snapshot\snapshot.json')}catch{$blocked=$_.Exception.Message -match 'Source changed'}
 Assert ($blocked -and (ReadSlide $original) -match 'Concurrent disk edit') 'Apply rejects concurrent disk edits'
 foreach($path in $prior){Assert (@($app.Presentations|Where-Object FullName -eq $path).Count -eq 1) 'Pre-existing presentation stays open'}
}finally{
 foreach($p in @($app.Presentations)){
  try{if($p -eq $sentinel -or ($p.Path -and $p.FullName.StartsWith($root+[IO.Path]::DirectorySeparatorChar,[StringComparison]::OrdinalIgnoreCase))){$p.Saved=-1;$p.Close()}}catch{}
 }
}
& $driver -Action Inspect -Deck (Join-Path $root 'roundtrip.pptx') -Out (Join-Path $root 'inspection.json')
& $driver -Action Render -Deck (Join-Path $root 'roundtrip.pptx') -Out (Join-Path $root 'renders') -Height 720
& $driver -Action Export -Deck (Join-Path $root 'roundtrip.pptx') -Out (Join-Path $root 'preview.mp4') -Height 720 -Fps 24
& $Python $portable audit (Join-Path $root 'roundtrip.pptx')
if($LASTEXITCODE -ne 0){throw 'Native roundtrip audit failed'}
& $Python $portable srt (Join-Path $root 'cues.json') (Join-Path $root 'captions.srt') --video-duration 8.5
if($LASTEXITCODE -ne 0){throw 'Caption creation failed'}
Assert ((Get-Item -LiteralPath (Join-Path $root 'preview.mp4')).Length -gt 0) 'Native MP4 export is nonempty'
$checks|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $root 'passed-checks.json') -Encoding utf8
Write-Output 'Native smoke checks passed. Inspect the MP4 for visual motion and audio; export success alone does not verify playback.'
