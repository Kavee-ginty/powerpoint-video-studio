<#
.SYNOPSIS
Native PowerPoint build, inspect, snapshot, guarded apply and export helpers.
.EXAMPLE
.\powerpoint.ps1 -Action Compose -Spec .\scene.json -Out .\new.pptx
.EXAMPLE
.\powerpoint.ps1 -Action Export -Deck .\new.pptx -Out .\new-video.mp4
#>
[CmdletBinding()]
param(
 [Parameter(Mandatory=$true)]
 [ValidateSet('Doctor','Snapshot','Compose','Inspect','Render','Export','Apply')]
 [string]$Action,
 [string]$Deck,
 [string]$Out,
 [string]$Spec,
 [string]$Snapshot,
 [ValidateSet(480,720,1080,2160)][int]$Height=1080,
 [ValidateRange(1,60)][int]$Fps=30,
 [ValidateRange(1,100)][int]$Quality=85,
 [ValidateRange(30,7200)][int]$TimeoutSeconds=900
)
$ErrorActionPreference='Stop'
if([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT){
 throw 'Native PowerPoint automation requires Windows and installed desktop PowerPoint.'
}
function Full([string]$Path){
 if([string]::IsNullOrWhiteSpace($Path)){throw 'A required path is missing'}
 return [IO.Path]::GetFullPath($Path)
}
function Fresh([string]$Path){
 $resolved=Full $Path
 if(Test-Path -LiteralPath $resolved){throw "Output already exists; choose a new path: $resolved"}
 $parent=Split-Path -Parent $resolved
 if(-not(Test-Path -LiteralPath $parent)){New-Item -ItemType Directory -Path $parent -Force|Out-Null}
 return $resolved
}
function Hash([string]$Path){
 $stream=[IO.File]::OpenRead($Path);$sha=[Security.Cryptography.SHA256]::Create()
 try{return ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-','').ToLowerInvariant()}
 finally{$sha.Dispose();$stream.Dispose()}
}
function JsonFile($Object,[string]$Path){
 $Object|ConvertTo-Json -Depth 16|Set-Content -LiteralPath $Path -Encoding utf8
}
function Value($Object,[string]$Key,$Default){
 if($null -ne $Object -and $Object.PSObject.Properties.Name -contains $Key){return $Object.$Key}
 return $Default
}
function Color([string]$Hex){
 $h=$Hex.TrimStart('#')
 if($h -notmatch '^[0-9a-fA-F]{6}$'){throw "Invalid color: $Hex"}
 return [Convert]::ToInt32($h.Substring(0,2),16)+
  256*[Convert]::ToInt32($h.Substring(2,2),16)+
  65536*[Convert]::ToInt32($h.Substring(4,2),16)
}
function Existing($App,[string]$Path){
 foreach($item in $App.Presentations){
  try {if($item.Path -and $item.FullName -eq $Path){return $item}}catch{}
 }
 return $null
}
function Conflict($Presentation,[string]$Folder){
 $path=Join-Path $Folder ('concurrent-user-edits-'+[Guid]::NewGuid().ToString('N')+'.pptx')
 if($null -ne $Presentation){$Presentation.SaveCopyAs($path,24)}
 return $path
}
function Shapes($Collection){
 $rows=@()
 foreach($shape in $Collection){
  $row=[ordered]@{id=[int]$shape.Id;name=$shape.Name;type=[int]$shape.Type;
   x=[double]$shape.Left;y=[double]$shape.Top;w=[double]$shape.Width;h=[double]$shape.Height}
  if($shape.HasTextFrame -eq -1){$row.text=$shape.TextFrame.TextRange.Text}
  if($shape.Type -eq 16){
   $row.mediaType=[int]$shape.MediaType
   try{$row.mediaMilliseconds=[int]$shape.MediaFormat.Length}catch{}
  }
  if($shape.Type -eq 6){$row.children=@(Shapes $shape.GroupItems)}
  $rows += [pscustomobject]$row
 }
 return $rows
}
try{$app=New-Object -ComObject PowerPoint.Application}catch{
 throw 'Desktop PowerPoint COM automation is unavailable. Install/activate PowerPoint or use a supported Windows host.'
}
if($Action -eq 'Doctor'){
 [pscustomobject]@{available=$true;platform='Windows';powerPointVersion=$app.Version;
  nativeExport=$true;note='Export still depends on media codecs and the installed PowerPoint version.'}|ConvertTo-Json
 exit 0
}
if($Action -eq 'Snapshot'){
 $original=Full $Deck
 if(-not(Test-Path -LiteralPath $original)){throw "Missing original: $original"}
 $folder=Fresh $Out
 New-Item -ItemType Directory -Path $folder|Out-Null
 $source=Join-Path $folder 'source-live.pptx'
 $live=Existing $app $original
 if($null -ne $live){$live.Save();$live.SaveCopyAs($source,24)}else{Copy-Item -LiteralPath $original -Destination $source}
 $manifest=[pscustomobject]@{original=$original;originalSha256=(Hash $original);
  source=$source;sourceSha256=(Hash $source);capturedUtc=[DateTime]::UtcNow.ToString('o')}
 JsonFile $manifest (Join-Path $folder 'snapshot.json')
 $manifest|ConvertTo-Json
 exit 0
}
if($Action -eq 'Apply'){
 $manifestPath=Full $Snapshot
 $manifest=Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8|ConvertFrom-Json
 $candidate=Full $Deck
 $original=Full $manifest.original
 if($candidate -eq $original){throw 'Candidate must be a separate file'}
 if(-not(Test-Path -LiteralPath $candidate)){throw 'Candidate does not exist'}
 $folder=Split-Path -Parent $manifestPath
 $live=Existing $app $original
 if(($null -ne $live -and $live.Saved -ne -1) -or (Hash $original) -ne $manifest.originalSha256){
  $conflict=Conflict $live $folder
  throw "Source changed. Live state preserved when open: $conflict. Merge onto the latest state before applying."
 }
 $stamp=[Guid]::NewGuid().ToString('N')
 $backup=Join-Path (Split-Path -Parent $original) ('.ppt-video-backup-'+$stamp+'.pptx')
 $staging=Join-Path (Split-Path -Parent $original) ('.ppt-video-staging-'+$stamp+'.pptx')
 Copy-Item -LiteralPath $original -Destination $backup
 Copy-Item -LiteralPath $candidate -Destination $staging
 $index=1;$wasOpen=$null -ne $live
 if(($wasOpen -and $live.Saved -ne -1) -or (Hash $original) -ne $manifest.originalSha256){
  $conflict=Conflict $live $folder
  throw "New edits arrived before applying; preserved at $conflict. Staging file retained at $staging."
 }
 if($wasOpen){
  try{$index=$live.Windows.Item(1).View.Slide.SlideIndex}catch{}
  $live.Close()
 }
 try{
  [IO.File]::Replace($staging,$original,$backup)
  if((Hash $original) -ne (Hash $candidate)){throw 'Applied file hash mismatch'}
 }catch{
  Copy-Item -LiteralPath $backup -Destination $original -Force
  throw
 }finally{
  if($wasOpen){
   $opened=$app.Presentations.Open($original,0,0,-1)
   $opened.Windows.Item(1).View.GotoSlide([Math]::Min($index,$opened.Slides.Count))
  }
 }
 [pscustomobject]@{applied=$original;backup=$backup;sha256=(Hash $original)}|ConvertTo-Json
 exit 0
}
$presentation=$null;$owned=$false
try{
 if($Action -eq 'Compose'){
  $output=Fresh $Out
  $specPath=Full $Spec
  $data=Get-Content -LiteralPath $specPath -Raw -Encoding UTF8|ConvertFrom-Json
  if(-not $data.slides -or $data.slides.Count -lt 1){throw 'Scene specification needs slides'}
  $presentation=$app.Presentations.Add(0);$owned=$true
  $presentation.PageSetup.SlideWidth=[single](Value $data 'width' 960)
  $presentation.PageSetup.SlideHeight=[single](Value $data 'height' 540)
  foreach($scene in $data.slides){
   $slide=$presentation.Slides.Add($presentation.Slides.Count+1,12)
   $slide.FollowMasterBackground=0
   $slide.Background.Fill.Solid()
   $slide.Background.Fill.ForeColor.RGB=Color (Value $scene 'background' '#FFFFFF')
   $duration=[double](Value $scene 'duration' 5)
   if($duration -le 0){throw 'Slide duration must be greater than zero'}
   $slide.SlideShowTransition.AdvanceOnClick=0
   $slide.SlideShowTransition.AdvanceOnTime=-1
   $slide.SlideShowTransition.AdvanceTime=[single]$duration
   $transition=Value $scene 'transition' $null
   $type=Value $transition 'type' 'fade'
   $effect=@{none=0;fade=1793;morph=3954}[$type]
   if($null -eq $effect){throw "Unsupported transition: $type"}
   $slide.SlideShowTransition.EntryEffect=$effect
   if($effect -ne 0){$slide.SlideShowTransition.Duration=[single](Value $transition 'duration' .6)}
   $names=@{}
   $media=@()
   foreach($element in $scene.elements){
    $kind=$element.kind;$name=[string]$element.name
    if(-not $name -or $names.ContainsKey($name)){throw 'Element names must be present and unique within each slide'}
    $names[$name]=$true
    $x=[single](Value $element 'x' 0);$y=[single](Value $element 'y' 0)
    $w=[single](Value $element 'w' 1);$h=[single](Value $element 'h' 1)
    if($w -le 0 -or $h -le 0){throw "Invalid bounds: $name"}
    if($kind -in @('picture','audio','video')){
     $asset=[string]$element.path
     if(-not [IO.Path]::IsPathRooted($asset)){$asset=Join-Path (Split-Path -Parent $specPath) $asset}
     $asset=Full $asset
     if(-not(Test-Path -LiteralPath $asset)){throw "Missing asset: $asset"}
    }
    switch($kind){
     'text' {$shape=$slide.Shapes.AddTextbox(1,$x,$y,$w,$h)}
     'box' {
      $shape=$slide.Shapes.AddShape(1,$x,$y,$w,$h)
      $shape.Fill.Solid();$shape.Fill.ForeColor.RGB=Color (Value $element 'fill' '#EEEEEE')
      $shape.Line.Visible=0
     }
     'picture' {
      $fit=Value $element 'fit' 'contain'
      if($fit -notin @('contain','stretch')){throw "Unsupported picture fit: $fit"}
      if($fit -eq 'stretch'){
       $shape=$slide.Shapes.AddPicture($asset,0,-1,$x,$y,$w,$h)
      }else{
       $shape=$slide.Shapes.AddPicture($asset,0,-1,$x,$y,-1,-1)
       $nativeW=[double]$shape.Width;$nativeH=[double]$shape.Height
       if($nativeW -le 0 -or $nativeH -le 0){throw "Invalid image dimensions: $asset"}
       $scale=[Math]::Min($w/$nativeW,$h/$nativeH)
       $shape.LockAspectRatio=-1
       $shape.Width=[single]($nativeW*$scale)
       $shape.Left=[single]($x+($w-$shape.Width)/2)
       $shape.Top=[single]($y+($h-$shape.Height)/2)
      }
     }
     {$_ -in @('audio','video')} {
      if($kind -eq 'audio'){$x=0;$y=0;$w=1;$h=1}
      $shape=$slide.Shapes.AddMediaObject2($asset,0,-1,$x,$y,$w,$h)
      $volume=[double](Value $element 'volume' 1)
      if($volume -lt 0 -or $volume -gt 1){throw 'Volume must be between zero and one'}
      $start=[double](Value $element 'start' 0)
      if([double]::IsNaN($start) -or [double]::IsInfinity($start) -or $start -lt 0){throw 'Media start must be finite and >= zero'}
      $media += [pscustomobject]@{shape=$shape;kind=$kind;volume=$volume;start=$start;across=[int](Value $element 'acrossSlides' 1)}
     }
     default {throw "Unsupported element kind: $kind"}
    }
    $shape.Name=$name
    $shape.Rotation=[single](Value $element 'rotation' 0)
    if(Value $element 'flipHorizontal' $false){$shape.Flip(0)}
    if(Value $element 'flipVertical' $false){$shape.Flip(1)}
    if($kind -in @('text','box')){
     $shape.TextFrame.TextRange.Text=[string](Value $element 'text' '')
     $shape.TextFrame.WordWrap=-1
     $margin=if($kind -eq 'box'){8}else{0}
     $shape.TextFrame.MarginLeft=$margin;$shape.TextFrame.MarginRight=$margin
     $shape.TextFrame.MarginTop=$margin;$shape.TextFrame.MarginBottom=$margin
     $font=$shape.TextFrame.TextRange.Font
     $font.Name=[string](Value $element 'font' 'Arial')
     $font.Size=[single](Value $element 'fontSize' 24)
     $font.Bold=if(Value $element 'bold' $false){-1}else{0}
     $font.Color.RGB=Color (Value $element 'color' '#0D0E10')
     $opacity=[double](Value $element 'opacity' 1)
     if($opacity -lt 0 -or $opacity -gt 1){throw 'Opacity must be between zero and one'}
     if($opacity -ne 1){$shape.TextFrame2.TextRange.Font.Fill.Transparency=[single](1-$opacity)}
    }
   }
   # Adding another media object can rebuild earlier playback effects. Configure
   # all playback first, then restore every volume and absolute start together.
   foreach($item in $media){
    $item.shape.AnimationSettings.PlaySettings.PlayOnEntry=-1
    if($item.kind -eq 'audio'){$item.shape.AnimationSettings.PlaySettings.HideWhileNotPlaying=-1}
    $item.shape.AnimationSettings.PlaySettings.StopAfterSlides=$item.across
   }
   foreach($item in $media){
    $item.shape.MediaFormat.Volume=[single]$item.volume
    foreach($animation in $slide.TimeLine.MainSequence){
     if($animation.Shape.Id -eq $item.shape.Id){
      $animation.Timing.TriggerType=2
      $animation.Timing.TriggerDelayTime=[single]$item.start
     }
    }
   }
  }
  $presentation.SaveAs($output,24)
  [pscustomobject]@{created=$output;slides=$presentation.Slides.Count}|ConvertTo-Json
  exit 0
 }
 $path=Full $Deck
 if(-not(Test-Path -LiteralPath $path)){throw "Missing deck: $path"}
 $presentation=Existing $app $path
 if($null -eq $presentation){$presentation=$app.Presentations.Open($path,-1,0,0);$owned=$true}
 switch($Action){
  'Inspect'{
   $rows=@();$time=0.
   foreach($slide in $presentation.Slides){
    $raw=[double]$slide.SlideShowTransition.Duration
    $effective=if($slide.SlideShowTransition.EntryEffect -eq 0){0.}else{$raw}
    $advance=[double]$slide.SlideShowTransition.AdvanceTime
    $rows += [pscustomobject]@{slide=$slide.SlideIndex;start=$time;contentStart=$time+$effective;
     advance=$advance;transition=$raw;effectiveTransition=$effective;
     transitionEffect=[int]$slide.SlideShowTransition.EntryEffect;
     effects=$slide.TimeLine.MainSequence.Count;shapes=@(Shapes $slide.Shapes)}
    $time+=$effective+$advance
   }
   $result=[pscustomobject]@{deck=$path;width=[double]$presentation.PageSetup.SlideWidth;
    height=[double]$presentation.PageSetup.SlideHeight;estimatedSeconds=$time;slides=$rows}
   if($Out){JsonFile $result (Fresh $Out)}else{$result|ConvertTo-Json -Depth 16}
  }
  'Render'{
   $folder=Fresh $Out;New-Item -ItemType Directory -Path $folder|Out-Null
   $width=[int][Math]::Round($Height*$presentation.PageSetup.SlideWidth/$presentation.PageSetup.SlideHeight)
   foreach($slide in $presentation.Slides){$slide.Export((Join-Path $folder ('slide-'+$slide.SlideIndex+'.png')),'PNG',$width,$Height)}
   [pscustomobject]@{folder=$folder;slides=$presentation.Slides.Count;width=$width;height=$Height}|ConvertTo-Json
  }
  'Export'{
   $output=Fresh $Out
   $presentation.CreateVideo($output,$true,5,$Height,$Fps,$Quality)
   $clock=[Diagnostics.Stopwatch]::StartNew();$lastReport=0
   do{
    Start-Sleep -Milliseconds 750
    $status=[int]$presentation.CreateVideoStatus
    if($clock.Elapsed.TotalSeconds -gt $TimeoutSeconds){throw "Native export timed out; status $status"}
    if($clock.Elapsed.TotalSeconds-$lastReport -ge 10){
     Write-Information ("PowerPoint export status {0}, elapsed {1}s" -f $status,[int]$clock.Elapsed.TotalSeconds) -InformationAction Continue
     $lastReport=$clock.Elapsed.TotalSeconds
    }
   }while($status -in @(0,1,2))
   if($status -ne 3){throw "PowerPoint video export failed with status $status; use a new output path for a retry"}
   if(-not(Test-Path -LiteralPath $output) -or (Get-Item -LiteralPath $output).Length -eq 0){throw 'Export completed without a non-empty video'}
   [pscustomobject]@{video=$output;bytes=(Get-Item -LiteralPath $output).Length;height=$Height;nativeStatus=$status}|ConvertTo-Json
  }
 }
}finally{
 if($owned -and $null -ne $presentation){
  try{$presentation.Saved=-1;$presentation.Close()}catch{Write-Warning "Could not close owned working presentation: $_"}
 }
}
