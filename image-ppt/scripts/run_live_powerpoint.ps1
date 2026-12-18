#requires -Version 5.1
<#
Native, visible, incremental PowerPoint/WPS renderer for geometry-cache schema 3.
Manual save is the default: no Save/SaveAs call is made at any stage.
Resume attaches only an already-open presentation by exact FullName; no file is opened.
No animation or clipboard is used.

Queue protocol: append complete UTF-8 JSON lines (each terminated by LF):
  {"type":"canvas","view_box":[0,0,800,600],"background":[255,255,255]}
  {"type":"atom","atom":{...one schema-3 atom...}}
  {"type":"finish"}
"end" is an alias for "finish". One canvas must precede atoms.

Compound fills: simple, strictly nested or disjoint closed contours are validated
before creating that atom. Native MergeShapes Combine applies XOR to the effective
boundaries after nonzero/evenodd winding classification. Intersecting, touching,
self-intersecting or numerically ambiguous contours are explicitly rejected; use
the separate editable OOXML/file route for such input. Curves are flattened only
for topology validation; COM receives the original cubic control points.
#>
[CmdletBinding(DefaultParameterSetName='Cache')]
param(
    [Parameter(Mandatory=$true,ParameterSetName='Cache')][string]$GeometryCache,
    [Parameter(Mandatory=$true,ParameterSetName='Queue')][string]$QueuePath,
    [Parameter(ParameterSetName='Cache')][switch]$PreflightOnly,
    [Parameter(Mandatory=$true)][string]$OutputPptx,
    [string]$StatusPath,
    [string]$EventsPath,
    [Parameter(Mandatory=$true)][ValidateSet('powerpoint','wps')][string]$HostApplication,
    [ValidateSet('manual','final','checkpoints')][string]$SaveMode='manual',
    [string]$ResumePresentationPath,
    [ValidateRange(0,10000)][int]$StepDelayMs=0,
    [ValidateRange(1,86400)][int]$QueueTimeoutSeconds=600,
    [ValidateRange(0,10000)][int]$CheckpointEvery=0,
    [switch]$Foreground,
    [switch]$Overwrite
)
$ErrorActionPreference='Stop'
$script:app=$null; $script:presentation=$null; $script:slide=$null
$script:hostIdentity=$null
$script:atomCount=0; $script:objectCount=0; $script:canvas=$null
$script:names=@{}; $script:started=[DateTime]::UtcNow
$script:session=[Guid]::NewGuid().ToString('N').Substring(0,12)
$script:lastSaved=$null; $script:checkpoint=$null; $script:partial=$null
$script:savedByWorker=$false;$script:skippedExisting=0;$script:resumed=$false
$script:status='starting'; $script:lastError=$null
$script:output=[IO.Path]::GetFullPath($OutputPptx)
if ([IO.Path]::GetExtension($script:output).ToLowerInvariant() -ne '.pptx') { throw 'OutputPptx must end in .pptx.' }
$outputDir=[IO.Path]::GetDirectoryName($script:output)
[IO.Directory]::CreateDirectory($outputDir) | Out-Null
$stem=[IO.Path]::GetFileNameWithoutExtension($script:output)
$script:checkpoint=Join-Path $outputDir ($stem+'.'+$script:session+'.checkpoint.pptx')
$script:partial=Join-Path $outputDir ($stem+'.'+$script:session+'.partial.pptx')
if (-not $StatusPath) { $StatusPath=$script:output+'.status.json' }
if (-not $EventsPath) { $EventsPath=$script:output+'.events.jsonl' }
$script:statusFile=[IO.Path]::GetFullPath($StatusPath)
$script:eventsFile=[IO.Path]::GetFullPath($EventsPath)
foreach ($p in @($script:statusFile,$script:eventsFile)) { [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($p)) | Out-Null }
$script:utf8=New-Object Text.UTF8Encoding($false)

function Write-Event([string]$Type,$Data) {
    $entry=[ordered]@{type=$Type;timestamp_utc=[DateTime]::UtcNow.ToString('o');elapsed_ms=[math]::Round(([DateTime]::UtcNow-$script:started).TotalMilliseconds,1);session=$script:session}
    if ($Data) { foreach ($key in $Data.Keys) { $entry[$key]=$Data[$key] } }
    $entry['host_application']=$HostApplication
    $json=$entry | ConvertTo-Json -Depth 20 -Compress
    [IO.File]::AppendAllText($script:eventsFile,$json+[Environment]::NewLine,$script:utf8)
    Write-Output $json
}
function Write-Status([string]$Value,[string]$ErrorText='') {
    $script:status=$Value
    if ($ErrorText) { $script:lastError=$ErrorText }
    if ($null -ne $script:slide) { try { $script:objectCount=[int]$script:slide.Shapes.Count } catch {} }
    $presentationName=$null;$presentationFullName=$null;$presentationSaved=$null
    if ($null -ne $script:presentation) { try { $presentationName=[string]$script:presentation.Name;$presentationFullName=[string]$script:presentation.FullName;$presentationSaved=($script:presentation.Saved -eq -1) } catch {} }
    $s=[ordered]@{status=$Value;object_count=$script:objectCount;atom_count=$script:atomCount;output_pptx=$script:output;checkpoint_path=$script:lastSaved;partial_path=$null;events_path=$script:eventsFile;session=$script:session;timestamp_utc=[DateTime]::UtcNow.ToString('o');error=$script:lastError;save_mode=$SaveMode;saved_by_worker=$script:savedByWorker;presentation_name=$presentationName;presentation_full_name=$presentationFullName;presentation_saved=$presentationSaved;resumed=$script:resumed;skipped_existing_count=$script:skippedExisting}
    $s['host_application']=$HostApplication
    $s['host_identity']=$script:hostIdentity
    if ($script:lastSaved -eq $script:partial) { $s.partial_path=$script:partial }
    $temporary=$script:statusFile+'.'+$script:session+'.tmp'
    [IO.File]::WriteAllText($temporary,($s | ConvertTo-Json -Depth 10),$script:utf8)
    # Same-directory replace keeps readers from seeing half a status document.
    # Local fix: a concurrent status reader can hold the target without
    # FILE_SHARE_DELETE, so retry the replace before giving up.
    $written=$false
    for($attempt=0;$attempt -lt 40 -and -not $written;$attempt++){
        try {
            if ([IO.File]::Exists($script:statusFile)) { $backup=$script:statusFile+'.'+$script:session+'.bak';[IO.File]::Replace($temporary,$script:statusFile,$backup);try{[IO.File]::Delete($backup)}catch{} }
            else { [IO.File]::Move($temporary,$script:statusFile) }
            $written=$true
        } catch { Start-Sleep -Milliseconds 75 }
    }
    if(-not $written){ [IO.File]::Copy($temporary,$script:statusFile,$true);try{[IO.File]::Delete($temporary)}catch{} }
}
function Invoke-Office([scriptblock]$Action) {
    for ($attempt=0; $attempt -lt 30; $attempt++) {
        try { return (& $Action) }
        catch {
            $code=$_.Exception.HResult
            if ($_.Exception.InnerException) { $code=$_.Exception.InnerException.HResult }
            if (($code -eq -2147418111 -or $code -eq -2147417846) -and $attempt -lt 29) { Start-Sleep -Milliseconds 100; continue }
            throw
        }
    }
}
function Get-Rgb($Color) {
    if (@($Color).Count -ne 3) { throw 'A color must contain three RGB components.' }
    $v=@($Color | ForEach-Object { [int][math]::Max(0,[math]::Min(255,[double]$_)) })
    return [int]($v[0]+256*$v[1]+65536*$v[2])
}
function Get-Opacity($Paint) {
    if ($null -eq $Paint.opacity) { return 100.0 }
    return [math]::Max(0,[math]::Min(100,[double]$Paint.opacity))
}
function Test-PointEqual($A,$B) { return [math]::Abs([double]$A[0]-[double]$B[0]) -lt 0.0000001 -and [math]::Abs([double]$A[1]-[double]$B[1]) -lt 0.0000001 }
function Map-Point($Point) { return [double[]]@((([double]$Point[0]-$script:canvas[0])*$script:scale),(([double]$Point[1]-$script:canvas[1])*$script:scale)) }

try {
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class ImagePptLiveGeometry {
 public struct P { public double X,Y; public P(double x,double y){X=x;Y=y;} }
 [DllImport("user32.dll")] public static extern bool RedrawWindow(IntPtr hwnd,IntPtr rect,IntPtr region,uint flags);
 static double Cross(P a,P b,P c){return (b.X-a.X)*(c.Y-a.Y)-(b.Y-a.Y)*(c.X-a.X);}
 static double Dist(P a,P b){double x=a.X-b.X,y=a.Y-b.Y;return Math.Sqrt(x*x+y*y);}
 static P Mid(P a,P b){return new P((a.X+b.X)/2,(a.Y+b.Y)/2);}
 static double PointSegment(P p,P a,P b){double x=b.X-a.X,y=b.Y-a.Y,l=x*x+y*y;if(l==0)return Dist(p,a);double t=Math.Max(0,Math.Min(1,((p.X-a.X)*x+(p.Y-a.Y)*y)/l));return Dist(p,new P(a.X+t*x,a.Y+t*y));}
 static void Cubic(List<P> list,P a,P b,P c,P d,double t,int depth){
  if(depth>=20 || Math.Max(PointSegment(b,a,d),PointSegment(c,a,d))<=t){list.Add(d);return;}
  P ab=Mid(a,b),bc=Mid(b,c),cd=Mid(c,d),abc=Mid(ab,bc),bcd=Mid(bc,cd),m=Mid(abc,bcd);
  Cubic(list,a,ab,abc,m,t,depth+1);Cubic(list,m,bcd,cd,d,t,depth+1);
 }
 public static double[] Flatten(double[] nodes,bool closed,double tolerance){
  int n=nodes.Length/6;List<P> list=new List<P>();list.Add(new P(nodes[0],nodes[1]));
  for(int i=1;i<n+(closed?1:0);i++){int prev=(i-1)%n,cur=i%n;P a=new P(nodes[prev*6],nodes[prev*6+1]),b=new P(nodes[prev*6+4],nodes[prev*6+5]),c=new P(nodes[cur*6+2],nodes[cur*6+3]),d=new P(nodes[cur*6],nodes[cur*6+1]);Cubic(list,a,b,c,d,tolerance,0);}
  if(closed && list.Count>1 && Dist(list[0],list[list.Count-1])<tolerance*0.01)list.RemoveAt(list.Count-1);
  List<double> result=new List<double>();for(int i=0;i<list.Count;i++){if(i>0 && Dist(list[i],list[i-1])<tolerance*0.0001)continue;result.Add(list[i].X);result.Add(list[i].Y);}return result.ToArray();
 }
 static P At(double[] p,int i){return new P(p[2*i],p[2*i+1]);}
 static bool Hit(P a,P b,P c,P d,double eps){
  if(Math.Max(a.X,b.X)+eps<Math.Min(c.X,d.X)||Math.Max(c.X,d.X)+eps<Math.Min(a.X,b.X)||Math.Max(a.Y,b.Y)+eps<Math.Min(c.Y,d.Y)||Math.Max(c.Y,d.Y)+eps<Math.Min(a.Y,b.Y))return false;
  double c1=Cross(a,b,c),c2=Cross(a,b,d),c3=Cross(c,d,a),c4=Cross(c,d,b);
  if(((c1<0&&c2>0)||(c1>0&&c2<0))&&((c3<0&&c4>0)||(c3>0&&c4<0)))return true;
  return Math.Min(Math.Min(PointSegment(a,c,d),PointSegment(b,c,d)),Math.Min(PointSegment(c,a,b),PointSegment(d,a,b)))<=eps;
 }
 static bool Contains(double[] poly,P q){bool inside=false;int n=poly.Length/2;for(int i=0,j=n-1;i<n;j=i++){P a=At(poly,i),b=At(poly,j);if((a.Y>q.Y)!=(b.Y>q.Y)&&q.X<(b.X-a.X)*(q.Y-a.Y)/(b.Y-a.Y)+a.X)inside=!inside;}return inside;}
 public static int[] Boundaries(double[][] polys,string fillRule,double tolerance){
  int n=polys.Length;double[] area=new double[n];int[] parent=new int[n];
  for(int k=0;k<n;k++){
   parent[k]=-1;int count=polys[k].Length/2;if(count<3)throw new Exception("LIVE_TOPOLOGY_REJECTED|A filled contour is degenerate; use the editable OOXML/file route.");
   for(int i=0;i<count;i++){P a=At(polys[k],i),b=At(polys[k],(i+1)%count);area[k]+=a.X*b.Y-b.X*a.Y;
    for(int j=i+1;j<count;j++){if(j==i+1||(i==0&&j==count-1))continue;if(Hit(a,b,At(polys[k],j),At(polys[k],(j+1)%count),tolerance*3))throw new Exception("LIVE_TOPOLOGY_REJECTED|Self-intersecting or numerically ambiguous contour; use the editable OOXML/file route.");}
   }
   if(Math.Abs(area[k])<=tolerance*tolerance)throw new Exception("LIVE_TOPOLOGY_REJECTED|Zero-area contour; use the editable OOXML/file route.");
  }
  for(int a=0;a<n;a++)for(int b=a+1;b<n;b++){
   for(int i=0;i<polys[a].Length/2;i++)for(int j=0;j<polys[b].Length/2;j++)if(Hit(At(polys[a],i),At(polys[a],(i+1)%(polys[a].Length/2)),At(polys[b],j),At(polys[b],(j+1)%(polys[b].Length/2)),tolerance*3))throw new Exception("LIVE_TOPOLOGY_REJECTED|Contours intersect, touch, or are too close for a reliable native Boolean; use the editable OOXML/file route.");
  }
  for(int k=0;k<n;k++)for(int p=0;p<n;p++)if(k!=p&&Math.Abs(area[p])>Math.Abs(area[k])&&Contains(polys[p],At(polys[k],0))&&(parent[k]<0||Math.Abs(area[p])<Math.Abs(area[parent[k]])))parent[k]=p;
  List<int> effective=new List<int>();for(int k=0;k<n;k++){int before=0,depth=0,p=parent[k];while(p>=0){before+=area[p]>0?1:-1;depth++;if(depth>n)throw new Exception("LIVE_TOPOLOGY_REJECTED|Containment cycle.");p=parent[p];}int after=before+(area[k]>0?1:-1);if(fillRule=="evenodd"||(before==0)!=(after==0))effective.Add(k);}return effective.ToArray();
 }
}
'@
try { Add-Type -AssemblyName System.Windows.Forms } catch {}
} catch {
    $initializationError=$_.Exception.Message
    Write-Status 'failed' $initializationError
    Write-Event 'failed' @{error=$initializationError;stage='initialization'}
    Write-Error -Message $initializationError -ErrorAction Continue
    exit 1
}

function Refresh-Live {
    try { [Windows.Forms.Application]::DoEvents() } catch {}
    try { if ($script:app.HWND) { [void][ImagePptLiveGeometry]::RedrawWindow([IntPtr]$script:app.HWND,[IntPtr]::Zero,[IntPtr]::Zero,0x181) } } catch {}
    if ($StepDelayMs -gt 0) { Start-Sleep -Milliseconds $StepDelayMs }
}
function Save-Checkpoint([string]$Path) {
    if ($SaveMode -eq 'manual') { return }
    if ($null -eq $script:presentation) { return }
    $oldAlerts=$script:app.DisplayAlerts
    try {
        $script:app.DisplayAlerts=1
        Invoke-Office { $script:presentation.SaveAs($Path,24) } | Out-Null
    } finally { try { $script:app.DisplayAlerts=$oldAlerts } catch {} }
    if (-not [IO.File]::Exists($Path) -or (Get-Item -LiteralPath $Path).Length -lt 1000) { throw "Checkpoint did not save: $Path" }
    $script:lastSaved=$Path
    $script:savedByWorker=$true
    Write-Event 'checkpoint' @{path=$Path;object_count=[int]$script:slide.Shapes.Count;bytes=(Get-Item -LiteralPath $Path).Length}
}
function Test-Canvas($ViewBox) {
    if (@($ViewBox).Count -ne 4) { throw 'canvas.view_box must contain x,y,width,height.' }
    foreach ($v in $ViewBox) { if ([double]::IsNaN([double]$v) -or [double]::IsInfinity([double]$v)) { throw 'Non-finite canvas coordinate.' } }
    if ([double]$ViewBox[2] -le 0 -or [double]$ViewBox[3] -le 0) { throw 'Canvas width and height must be positive.' }
    if ([math]::Min([double]$ViewBox[2],[double]$ViewBox[3])/[math]::Max([double]$ViewBox[2],[double]$ViewBox[3]) -lt 0.002) { throw 'Canvas aspect ratio exceeds PowerPoint page-size limits.' }
}
function Open-SelectedHost {
    $ids=if($HostApplication -eq 'wps'){@('KWPP.Application','WPP.Application')}else{@('PowerPoint.Application')}
    $errors=New-Object 'System.Collections.Generic.List[string]'
    foreach($id in $ids){
        try{
            $candidate=New-Object -ComObject $id
            $script:hostIdentity=[ordered]@{selected_host=$HostApplication;prog_id=$id;automation_name=[string]$candidate.Name;version=[string]$candidate.Version;path=[string]$candidate.Path}
            return $candidate
        }catch{$errors.Add($id+': '+$_.Exception.Message)}
    }
    throw ('HOST_UNAVAILABLE|Selected '+$HostApplication+' could not be started; no other editor was tried. '+($errors -join ' | '))
}
function Start-Canvas($ViewBox,$Background) {
    if ($null -ne $script:presentation) { throw 'The queue may contain only one canvas.' }
    Test-Canvas $ViewBox
    $script:canvas=[double[]]@($ViewBox)
    # Office accepts 1..4032 pt per dimension. Keep the full source canvas,
    # without a letterbox margin, and scale both dimensions uniformly.
    $script:scale=960.0/[math]::Max($script:canvas[2],$script:canvas[3])
    $minDimension=[math]::Min($script:canvas[2],$script:canvas[3])*$script:scale
    if ($minDimension -lt 1) { $script:scale=1.0/[math]::Min($script:canvas[2],$script:canvas[3]) }
    $script:app=Open-SelectedHost
    Invoke-Office { $script:app.Visible=-1 } | Out-Null
    if ($ResumePresentationPath) {
        $matches=New-Object 'System.Collections.Generic.List[object]'
        for($presentationIndex=1;$presentationIndex -le $script:app.Presentations.Count;$presentationIndex++){
            $candidate=$script:app.Presentations.Item($presentationIndex)
            if ([string]::Equals([string]$candidate.FullName,$ResumePresentationPath,[StringComparison]::OrdinalIgnoreCase)) { $matches.Add($candidate) }
        }
        if ($matches.Count -ne 1) { throw "RESUME_NOT_OPEN|Expected exactly one already-open presentation with FullName '$ResumePresentationPath'; found $($matches.Count). No file was opened." }
        $script:presentation=$matches[0]
        if ($script:presentation.Slides.Count -ne 1) { throw 'RESUME_SLIDE_COUNT|The dedicated live presentation must have exactly one slide.' }
        $slideWidth=[double]$script:presentation.PageSetup.SlideWidth;$slideHeight=[double]$script:presentation.PageSetup.SlideHeight
        $ratio=$script:canvas[2]/$script:canvas[3]
        # Office quantizes page dimensions (observed: 513.566... -> 513.625 pt).
        # Allow one eighth of a point, while rejecting actual page-size changes.
        if ([math]::Abs($slideHeight-($slideWidth/$ratio)) -gt 0.13) { throw 'RESUME_CANVAS_MISMATCH|The open presentation aspect ratio differs from the supplied view_box; no page size was changed.' }
        $script:scale=$slideWidth/$script:canvas[2]
        $script:slide=$script:presentation.Slides.Item(1)
        $script:resumed=$true
        for($shapeIndex=1;$shapeIndex -le $script:slide.Shapes.Count;$shapeIndex++){$existing=$script:slide.Shapes.Item($shapeIndex);$script:names[[string]$existing.Name]=$true}
        # Interrupted temporary contour names are not completed source atoms.
        $incompleteNames=@($script:names.Keys | Where-Object { $_ -match '_(?:F\d+(?:_C\d+)?|S\d+_C\d+|WPS_COMPOUND)$' })
        if ($incompleteNames.Count -gt 0) { throw ('RESUME_INCOMPLETE_ATOM|The interrupted document contains unfinished contour shapes; no shape was deleted or recreated: '+($incompleteNames -join ', ')) }
        $script:atomCount=$script:names.Count
        $script:objectCount=[int]$script:slide.Shapes.Count
        Write-Event 'resumed_existing' @{presentation_full_name=[string]$script:presentation.FullName;object_count=$script:objectCount;source_atom_count=$script:atomCount;existing_names=@($script:names.Keys)}
    } else {
        $script:presentation=Invoke-Office { $script:app.Presentations.Add(-1) }
        $script:presentation.PageSetup.SlideWidth=[single]($script:canvas[2]*$script:scale)
        $script:presentation.PageSetup.SlideHeight=[single]($script:canvas[3]*$script:scale)
        $script:slide=Invoke-Office { $script:presentation.Slides.Add(1,12) }
        if ($script:slide.Shapes.Count -ne 0) { throw 'New blank presentation unexpectedly contains shapes.' }
        if ($Background) { $script:slide.FollowMasterBackground=0;$script:slide.Background.Fill.Solid();$script:slide.Background.Fill.ForeColor.RGB=Get-Rgb $Background }
    }
    try { $window=$script:presentation.Windows.Item(1);$window.WindowState=1;$window.ViewType=9 } catch {}
    if ($Foreground) { try { $script:app.Activate() } catch {};try { $script:presentation.Windows.Item(1).Activate() } catch {} }
    if ($SaveMode -eq 'checkpoints') { Save-Checkpoint $script:checkpoint }
    Write-Status 'ready'
    Write-Event 'canvas_ready' @{before_count=[int]$script:slide.Shapes.Count;after_count=[int]$script:slide.Shapes.Count;view_box=$script:canvas;slide_width=[double]$script:presentation.PageSetup.SlideWidth;slide_height=[double]$script:presentation.PageSetup.SlideHeight;checkpoint_path=$script:lastSaved;save_mode=$SaveMode;saved_by_worker=$script:savedByWorker;presentation_name=[string]$script:presentation.Name;resumed=$script:resumed}
    Refresh-Live
}
function Get-AtomPlan($Atom) {
    if ($null -ne $Atom.sourceSubpathIndex) { throw 'REBUILD_CACHE_REQUIRED|The cache split compound contours. Rebuild from the original SVG.' }
    if (-not $Atom.objectName) { throw 'Each atom needs a unique objectName.' }
    if ($script:names.ContainsKey([string]$Atom.objectName)) { return [pscustomobject]@{atom=$Atom;fills=@();skip_existing=$true} }
    if ($Atom.kind -eq 'text') {
        if ($null -eq $Atom.text -or @($Atom.text.position).Count -ne 2 -or [double]$Atom.text.fontSize -le 0) { throw 'Invalid text geometry.' }
        Get-Rgb $Atom.text.fillColor | Out-Null
        foreach ($v in @($Atom.text.position)+@($Atom.text.fontSize,$Atom.text.rotationDegrees)) { if ($null -ne $v -and ([double]::IsNaN([double]$v) -or [double]::IsInfinity([double]$v))) { throw 'Non-finite text geometry.' } }
        return [pscustomobject]@{atom=$Atom;fills=@()}
    }
    if ($Atom.kind -ne 'path') { throw "Unsupported atom kind: $($Atom.kind)" }
    if($HostApplication -eq 'wps'){
        foreach($subpath in $Atom.subpaths){foreach($point in $subpath.points){
            if(-not(Test-PointEqual $point.a $point.l) -or -not(Test-PointEqual $point.a $point.r)){
                throw 'WPS_CURVE_ADAPTATION_REQUIRED|Use live_session to flatten cubic contours to bounded-error native polylines before WPS drawing.'
            }
        }}
    }
    if (@($Atom.subpaths).Count -eq 0 -or @($Atom.paintParts).Count -eq 0) { throw 'Path atom needs subpaths and paintParts.' }
    $flat=New-Object 'System.Collections.Generic.List[double[]]'
    $closedIndices=New-Object 'System.Collections.Generic.List[int]'
    $tol=[math]::Max(0.00001,[math]::Max($script:canvas[2],$script:canvas[3])*0.000001)
    for ($i=0;$i -lt $Atom.subpaths.Count;$i++) {
        $s=$Atom.subpaths[$i]
        if (@($s.points).Count -lt 2) { throw 'A subpath requires at least two anchors.' }
        $nodes=New-Object 'System.Collections.Generic.List[double]'
        foreach ($p in $s.points) { foreach ($k in @('a','l','r')) { if (@($p.$k).Count -ne 2) { throw 'Each anchor needs a,l,r coordinate pairs.' };foreach ($v in $p.$k) { $d=[double]$v;if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { throw 'Non-finite path geometry.' };$nodes.Add($d) } } }
        if ($s.closed) { $flat.Add([ImagePptLiveGeometry]::Flatten($nodes.ToArray(),$true,$tol));$closedIndices.Add($i) }
    }
    $fills=New-Object 'System.Collections.Generic.List[object]'
    foreach ($paint in $Atom.paintParts) {
        if ($paint.filled) {
            Get-Rgb $paint.fillColor | Out-Null
            if ($closedIndices.Count -ne $Atom.subpaths.Count) { throw 'LIVE_TOPOLOGY_REJECTED|Filled open subpaths require explicit closure; use editable OOXML/file route or close the source path.' }
            $rule=if ($paint.fillRule) { [string]$paint.fillRule } else { 'nonzero' }
            if ($rule -notin @('nonzero','evenodd')) { throw "Unsupported fill rule: $rule" }
            $effective=[ImagePptLiveGeometry]::Boundaries($flat.ToArray(),$rule,$tol)
            $indices=@($effective | ForEach-Object { $closedIndices[$_] })
            $fills.Add($indices)
        } else { $fills.Add(@()) }
        if ($paint.stroked) {
            Get-Rgb $paint.strokeColor | Out-Null
            if ($null -ne $paint.strokeWidth -and [double]$paint.strokeWidth -lt 0) { throw 'Negative stroke width.' }
            if ($paint.strokeCap -and $paint.strokeCap -ne 'butt') { throw 'LIVE_STYLE_REJECTED|COM cannot preserve SVG round/square stroke caps reliably; expand stroke or use editable OOXML/file route.' }
            if ($paint.strokeJoin -and $paint.strokeJoin -ne 'miter') { throw 'LIVE_STYLE_REJECTED|COM cannot preserve this stroke join reliably; expand stroke or use editable OOXML/file route.' }
        }
    }
    return [pscustomobject]@{atom=$Atom;fills=$fills.ToArray()}
}
function New-Freeform($Subpath,[string]$Name,$Paint,[bool]$Filled,[bool]$Stroked) {
    $before=[int]$script:slide.Shapes.Count
    $first=$Subpath.points[0];$p=Map-Point $first.a
    $editing=if($HostApplication -eq 'wps'){0}else{1}
    $builder=Invoke-Office { $script:slide.Shapes.BuildFreeform($editing,[single]$p[0],[single]$p[1]) }
    $count=$Subpath.points.Count
    $limit=$count;if ($Subpath.closed) { $limit++ }
    for ($j=1;$j -lt $limit;$j++) {
        $prev=$Subpath.points[($j-1)%$count];$curr=$Subpath.points[$j%$count];$p=Map-Point $curr.a
        if ((Test-PointEqual $prev.r $prev.a) -and (Test-PointEqual $curr.l $curr.a)) { Invoke-Office { $builder.AddNodes(0,$editing,[single]$p[0],[single]$p[1]) } | Out-Null }
        else { $c1=Map-Point $prev.r;$c2=Map-Point $curr.l;Invoke-Office { $builder.AddNodes(1,1,[single]$c1[0],[single]$c1[1],[single]$c2[0],[single]$c2[1],[single]$p[0],[single]$p[1]) } | Out-Null }
    }
    $shape=Invoke-Office { $builder.ConvertToShape() }
    $shape.Name=$Name
    Set-Paint $shape $Paint $Filled $Stroked
    Write-Event 'native_created' @{name=$Name;native_type='freeform';before_count=$before;after_count=[int]$script:slide.Shapes.Count} | Out-Null
    Refresh-Live
    return $shape
}
function Set-Paint($Shape,$Paint,[bool]$Filled,[bool]$Stroked) {
    $alpha=[single](1.0-(Get-Opacity $Paint)/100.0)
    if ($Filled) { $Shape.Fill.Visible=-1;$Shape.Fill.Solid();$Shape.Fill.ForeColor.RGB=Get-Rgb $Paint.fillColor;$Shape.Fill.Transparency=$alpha }
    else { $Shape.Fill.Visible=0 }
    if ($Stroked) { $Shape.Line.Visible=-1;$Shape.Line.ForeColor.RGB=Get-Rgb $Paint.strokeColor;$Shape.Line.Weight=[single]([double]$Paint.strokeWidth*$script:scale);$Shape.Line.Transparency=$alpha }
    else { $Shape.Line.Visible=0 }
}
function New-Text($Atom) {
    $t=$Atom.text;$pos=Map-Point $t.position;$size=[double]$t.fontSize*$script:scale
    $width=[math]::Max($size*2,$size*([string]$t.contents).Length*0.7);$height=$size*1.5
    if($HostApplication -eq 'wps'){
        # WPS may wrap CJK despite WordWrap=0. Allow full-width glyph advances.
        $units=0.0
        foreach($ch in ([string]$t.contents).ToCharArray()){
            $cp=[int]$ch
            if(($cp -ge 0x2E80 -and $cp -le 0xA4CF) -or ($cp -ge 0xAC00 -and $cp -le 0xD7AF) -or ($cp -ge 0xF900 -and $cp -le 0xFFEF)){$units+=1.15}
            elseif('MW@%'.Contains([string]$ch)){$units+=1.05}
            else{$units+=0.7}
        }
        $width=[math]::Max($width,$size*$units)
    }
    $left=$pos[0];if ($t.textAnchor -eq 'middle') { $left-=$width/2 } elseif ($t.textAnchor -eq 'end') { $left-=$width }
    $top=$pos[1]-$size*1.05
    if ($t.dominantBaseline -in @('middle','central')) { $top=$pos[1]-$height/2 }
    elseif ($t.dominantBaseline -in @('hanging','text-before-edge','before-edge')) { $top=$pos[1] }
    elseif ($t.dominantBaseline -in @('text-after-edge','after-edge')) { $top=$pos[1]-$height }
    $rotation=[double]$t.rotationDegrees
    if ($rotation -ne 0) { $angle=$rotation*[math]::PI/180;$dx=$left+$width/2-$pos[0];$dy=$top+$height/2-$pos[1];$left=$pos[0]+$dx*[math]::Cos($angle)-$dy*[math]::Sin($angle)-$width/2;$top=$pos[1]+$dx*[math]::Sin($angle)+$dy*[math]::Cos($angle)-$height/2 }
    $before=[int]$script:slide.Shapes.Count
    $s=Invoke-Office { $script:slide.Shapes.AddTextbox(1,[single]$left,[single]$top,[single]$width,[single]$height) }
    $s.Name=[string]$Atom.objectName;$s.Fill.Visible=0;$s.Line.Visible=0
    $f=$s.TextFrame2;$f.AutoSize=0;$f.MarginLeft=0;$f.MarginRight=0;$f.MarginTop=0;$f.MarginBottom=0;$f.WordWrap=0
    if($HostApplication -eq 'wps'){try{$s.TextFrame.WordWrap=0;$s.TextFrame.AutoSize=0}catch{}}
    $f.TextRange.Text=[string]$t.contents
    $f.TextRange.ParagraphFormat.Alignment=if ($t.textAnchor -eq 'middle') { 2 } elseif ($t.textAnchor -eq 'end') { 3 } else { 1 }
    $f.TextRange.Font.Name=if ($t.fontFamily) { [string]$t.fontFamily } else { 'Arial' }
    if($HostApplication -eq 'wps' -and $t.fontFamily){try{$f.TextRange.Font.NameFarEast=[string]$t.fontFamily}catch{}}
    $f.TextRange.Font.Size=[single]$size;$f.TextRange.Font.Bold=if ([string]$t.fontWeight -match 'bold|[6-9]00') { -1 } else { 0 };$f.TextRange.Font.Italic=if ($t.fontStyle -eq 'italic') { -1 } else { 0 }
    $f.TextRange.Font.Fill.ForeColor.RGB=Get-Rgb $t.fillColor;$f.TextRange.Font.Fill.Transparency=[single](1-(Get-Opacity $t)/100)
    if ($null -ne $t.letterSpacing -and [double]$t.letterSpacing -ne 0) { $f.TextRange.Font.Spacing=[single]([double]$t.letterSpacing*$script:scale) }
    $s.Rotation=[single]$rotation
    Write-Event 'native_created' @{name=[string]$Atom.objectName;native_type='textbox';before_count=$before;after_count=[int]$script:slide.Shapes.Count} | Out-Null
    Refresh-Live
    return $s
}
function Draw-Atom($Plan) {
    if ($null -eq $script:presentation) { throw 'A canvas command is required before atom commands.' }
    $a=$Plan.atom;$name=[string]$a.objectName;$before=[int]$script:slide.Shapes.Count;$watch=[Diagnostics.Stopwatch]::StartNew()
    if ($script:names.ContainsKey($name)) {
        $script:skippedExisting++
        Write-Event 'skipped_existing' @{name=$name;before_count=$before;after_count=$before;source_atom_count=$script:atomCount}
        Write-Status 'ready'
        return
    }
    Write-Status 'drawing'
    Write-Event 'before_create' @{atom_index=$script:atomCount;name=$name;before_count=$before}
    $created=New-Object 'System.Collections.Generic.List[string]'
    if ($a.kind -eq 'text') { $shape=New-Text $a;$created.Add([string]$shape.Name) }
    else {
        for ($pi=0;$pi -lt $a.paintParts.Count;$pi++) {
            $paint=$a.paintParts[$pi]
            $fillIndices=@($Plan.fills[$pi]);$fillNames=New-Object 'System.Collections.Generic.List[string]'
            if ($paint.filled) {
                if($HostApplication -eq 'wps' -and $fillIndices.Count -gt 1){
                    # WPS Combine rejects freeforms. Preserve the effective fill
                    # contours with zero-width out-and-return bridges in one path.
                    # Bridges have no stroke and add no filled area or white cover.
                    $joined=New-Object 'System.Collections.Generic.List[object]'
                    $rootPoint=$a.subpaths[[int]$fillIndices[0]].points[0]
                    $contourIndex=0
                    foreach($si in $fillIndices){
                        $sourceContour=$a.subpaths[[int]$si]
                        foreach($point in $sourceContour.points){$joined.Add($point)}
                        $joined.Add($sourceContour.points[0])
                        if($contourIndex -gt 0){$joined.Add($rootPoint)}
                        $contourIndex++
                    }
                    $bridgePath=[pscustomobject]@{points=$joined.ToArray();closed=$false}
                    $shape=New-Freeform $bridgePath ($name+'_WPS_COMPOUND') $paint $true $false
                    $fillNames.Add([string]$shape.Name)
                    Write-Event 'native_compound' @{name=[string]$shape.Name;operation='zero-width-return-bridges';source_contours=$fillIndices.Count;white_cover=$false}
                } else {
                    foreach ($si in $fillIndices) {
                        $shape=New-Freeform $a.subpaths[[int]$si] ($name+'_F'+$pi+'_C'+$si) $paint $true $false
                        $fillNames.Add([string]$shape.Name)
                    }
                }
                if ($fillNames.Count -gt 1) {
                    $mergeBefore=[int]$script:slide.Shapes.Count
                    $shapeRange=$script:slide.Shapes.Range([object[]]$fillNames.ToArray())
                    $primaryShape=$shapeRange.Item(1)
                    Invoke-Office { $shapeRange.MergeShapes(2,$primaryShape) } | Out-Null
                    $shape=$script:slide.Shapes.Item($script:slide.Shapes.Count)
                    $shape.Name=$name+'_F'+$pi
                    Set-Paint $shape $paint $true $false
                    Write-Event 'native_boolean' @{name=[string]$shape.Name;operation='combine-effective-boundaries';before_count=$mergeBefore;after_count=[int]$script:slide.Shapes.Count;source_contours=$fillNames.Count}
                    Refresh-Live
                } elseif ($fillNames.Count -eq 1) { $shape=$script:slide.Shapes.Item($fillNames[0]);$shape.Name=$name+'_F'+$pi }
                else { throw 'LIVE_TOPOLOGY_REJECTED|The filled atom produced no effective boundary.' }
                $created.Add([string]$shape.Name)
            }
            if ($paint.stroked) {
                for ($si=0;$si -lt $a.subpaths.Count;$si++) { $shape=New-Freeform $a.subpaths[$si] ($name+'_S'+$pi+'_C'+$si) $paint $false $true;$created.Add([string]$shape.Name) }
            }
        }
        if ($created.Count -eq 1) { $script:slide.Shapes.Item($created[0]).Name=$name }
        elseif ($created.Count -gt 1) { $group=$script:slide.Shapes.Range([object[]]$created.ToArray()).Group();$group.Name=$name;Write-Event 'native_group' @{name=$name;members=$created.Count;after_count=[int]$script:slide.Shapes.Count} }
    }
    $script:names[$name]=$true;$script:atomCount++;$script:objectCount=[int]$script:slide.Shapes.Count
    if ($script:objectCount -ne $before+1) { throw "Native object count invariant failed for $name : $before -> $script:objectCount" }
    if ($SaveMode -eq 'checkpoints' -and $CheckpointEvery -gt 0 -and ($script:atomCount % $CheckpointEvery) -eq 0) { Save-Checkpoint $script:checkpoint }
    $watch.Stop()
    Write-Status 'ready'
    Write-Event 'after_create' @{atom_index=$script:atomCount-1;name=$name;before_count=$before;after_count=$script:objectCount;duration_ms=$watch.Elapsed.TotalMilliseconds;checkpoint_path=$script:lastSaved}
    Refresh-Live
}
function Finish-Drawing {
    if ($null -eq $script:presentation) { throw 'No canvas was received.' }
    if ($script:slide.TimeLine.MainSequence.Count -ne 0 -or $script:slide.TimeLine.InteractiveSequences.Count -ne 0) { throw 'Unexpected animation in new presentation.' }
    if ($SaveMode -in @('final','checkpoints')) { Save-Checkpoint $script:output }
    Write-Status 'completed'
    Write-Event 'completed' @{object_count=[int]$script:slide.Shapes.Count;atom_count=$script:atomCount;output_pptx=$script:output;animation_count=0;save_mode=$SaveMode;saved_by_worker=$script:savedByWorker;presentation_name=[string]$script:presentation.Name;presentation_full_name=[string]$script:presentation.FullName;presentation_saved=($script:presentation.Saved -eq -1);skipped_existing_count=$script:skippedExisting}
}
try {
    if ($SaveMode -ne 'manual' -and [IO.File]::Exists($script:output) -and -not $Overwrite) { throw "Output already exists. Use -Overwrite: $script:output" }
    Write-Status 'starting';Write-Event 'started' @{mode=$PSCmdlet.ParameterSetName;step_delay_ms=$StepDelayMs;output_pptx=$script:output;save_mode=$SaveMode;checkpoint_every=$CheckpointEvery;resume_presentation_path=$ResumePresentationPath}
    if ($PSCmdlet.ParameterSetName -eq 'Cache') {
        $cache=Get-Content -LiteralPath $GeometryCache -Raw -Encoding UTF8 | ConvertFrom-Json
        if ([int]$cache.schema_version -ne 3) { throw 'Unsupported geometry cache schema; expected 3.' }
        Test-Canvas $cache.view_box
        $script:canvas=[double[]]@($cache.view_box)
        # Full preflight happens before opening PowerPoint in cache mode.
        $plans=New-Object 'System.Collections.Generic.List[object]';$preflightNames=@{}
        $rejections=New-Object 'System.Collections.Generic.List[string]'
        foreach ($atom in $cache.atoms) {
            try {
                if ($preflightNames.ContainsKey([string]$atom.objectName)) { throw "Duplicate atom objectName: $($atom.objectName)" }
                $plan=Get-AtomPlan $atom;$plans.Add($plan);$preflightNames[[string]$atom.objectName]=$true
            } catch {
                $reason='ATOM_PREFLIGHT_REJECTED|sourceId='+[string]$atom.sourceId+'|objectName='+[string]$atom.objectName+'|'+$_.Exception.Message
                if (-not $PreflightOnly) { throw $reason }
                $rejections.Add($reason);Write-Event 'preflight_rejected' @{source_id=[string]$atom.sourceId;name=[string]$atom.objectName;error=$_.Exception.Message}
            }
        }
        if ($rejections.Count -gt 0) { throw ($rejections -join [Environment]::NewLine) }
        Write-Event 'preflight_passed' @{atom_count=$plans.Count}
        if ($PreflightOnly) { Write-Status 'validated';Write-Event 'validated' @{atom_count=$plans.Count;powerpoint_started=$false} }
        else { Start-Canvas $cache.view_box $cache.background;foreach ($plan in $plans) { Draw-Atom $plan };Finish-Drawing }
    } else {
        $queue=[IO.Path]::GetFullPath($QueuePath);$offset=0L;$buffer='';$decoder=$script:utf8.GetDecoder();$lastCommand=[DateTime]::UtcNow;$finished=$false
        while (-not $finished) {
            if (([DateTime]::UtcNow-$lastCommand).TotalSeconds -gt $QueueTimeoutSeconds) { throw "QUEUE_TIMEOUT|No complete command received for $QueueTimeoutSeconds seconds." }
            if ([IO.File]::Exists($queue)) {
                $stream=[IO.File]::Open($queue,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::ReadWrite)
                try {
                    if ($stream.Length -lt $offset) { throw 'Queue must be append-only; it was truncated.' }
                    [void]$stream.Seek($offset,[IO.SeekOrigin]::Begin)
                    $bytes=New-Object byte[] 65536
                    while (($read=$stream.Read($bytes,0,$bytes.Length)) -gt 0) { $offset+=$read;$chars=New-Object char[] ($script:utf8.GetMaxCharCount($read));$n=$decoder.GetChars($bytes,0,$read,$chars,0,$false);$buffer+=New-Object string($chars,0,$n) }
                } finally { $stream.Dispose() }
                while (($lf=$buffer.IndexOf("`n")) -ge 0) {
                    if ($lf -gt 16777216) { throw 'Queue line exceeds 16 MiB; send smaller atoms.' }
                    $line=$buffer.Substring(0,$lf).Trim().TrimStart([char]0xFEFF);$buffer=$buffer.Substring($lf+1)
                    if (-not $line) { continue }
                    $command=$line | ConvertFrom-Json;$lastCommand=[DateTime]::UtcNow
                    switch ([string]$command.type) {
                        'canvas' { Start-Canvas $command.view_box $command.background }
                        'atom' { if ($null -eq $script:presentation) { throw 'canvas must precede atom.' };try { $plan=Get-AtomPlan $command.atom } catch { throw ('ATOM_PREFLIGHT_REJECTED|sourceId='+[string]$command.atom.sourceId+'|objectName='+[string]$command.atom.objectName+'|'+$_.Exception.Message) };Draw-Atom $plan }
                        { $_ -in @('finish','end') } { Finish-Drawing;$finished=$true }
                        default { throw "Unknown queue command type: $($command.type)" }
                    }
                    $lastCommand=[DateTime]::UtcNow
                    if ($finished) { break }
                }
                if ($buffer.Length -gt 16777216) { throw 'Queue line exceeds 16 MiB; send smaller atoms.' }
            }
            if (-not $finished) { Start-Sleep -Milliseconds 50 }
        }
    }
} catch {
    $message=$_.Exception.Message
    try { Write-Event 'failed' @{error=$message;object_count=$script:objectCount} } catch {}
    if ($SaveMode -eq 'checkpoints' -and $null -ne $script:presentation) { try { Save-Checkpoint $script:partial } catch { $message+=' | Partial-save error: '+$_.Exception.Message } }
    try { Write-Status 'failed' $message } catch {}
    # Keep this run's partial presentation visible for diagnosis. Never close
    # presentations, quit the application, or touch another user's document.
    Write-Error -Message $message -ErrorAction Continue
    exit 1
} finally {
    if ($null -ne $script:slide) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:slide) } catch {} }
    if ($null -ne $script:presentation) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:presentation) } catch {} }
    if ($null -ne $script:app) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:app) } catch {} }
}
