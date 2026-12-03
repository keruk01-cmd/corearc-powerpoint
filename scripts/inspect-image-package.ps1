param([string]$File,[string]$Output)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Drawing
$zip=[IO.Compression.ZipFile]::OpenRead((Resolve-Path -LiteralPath $File))
function XmlPart($name){$entry=$zip.GetEntry($name);if(!$entry){return $null};$reader=New-Object IO.StreamReader($entry.Open());try{return [xml]$reader.ReadToEnd()}finally{$reader.Dispose()}}
function Relations($part){$folder=[IO.Path]::GetDirectoryName($part).Replace('\','/');$rel=XmlPart ($folder+'/_rels/'+[IO.Path]::GetFileName($part)+'.rels');$map=@{};if($rel){foreach($r in $rel.DocumentElement.ChildNodes){$target=$r.Target;if($r.TargetMode -ne 'External'){$target=([Uri]::new([Uri]('http://package/'+$part),$target)).AbsolutePath.TrimStart('/')};$map[$r.Id]=@{Target=$target;External=($r.TargetMode -eq 'External')}}};return $map}
$media=@{};$rows=@()
try {
 $presentation=XmlPart 'ppt/presentation.xml';$pr=Relations 'ppt/presentation.xml';$number=0
 foreach($id in $presentation.SelectNodes('/*[local-name()="presentation"]/*[local-name()="sldIdLst"]/*[local-name()="sldId"]')) {
  $number++;$rid=$id.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships');$part=$pr[$rid].Target;$slide=XmlPart $part;$rels=Relations $part
  $title=($slide.SelectNodes('//*[local-name()="t"]') | ForEach-Object {$_.InnerText}) -join ' '
  foreach($pic in $slide.SelectNodes('//*[local-name()="pic"]')) {
   $nv=$pic.SelectSingleNode('./*[local-name()="nvPicPr"]/*[local-name()="cNvPr"]');$blip=$pic.SelectSingleNode('./*[local-name()="blipFill"]/*[local-name()="blip"]');$embed=$blip.GetAttribute('embed','http://schemas.openxmlformats.org/officeDocument/2006/relationships');$link=$blip.GetAttribute('link','http://schemas.openxmlformats.org/officeDocument/2006/relationships');$target=$null;if($rels.ContainsKey($embed)){$target=$rels[$embed].Target}
   if($target -and !$media.ContainsKey($target)) {
    $entry=$zip.GetEntry($target);$info=@{Part=$target;Error=$null;Width=0;Height=0;DpiX=0;DpiY=0;Hash=$null;Bytes=0}
    if(!$entry){$info.Error='missing media'}else{
     $memory=New-Object IO.MemoryStream;$stream=$entry.Open();try{$stream.CopyTo($memory)}finally{$stream.Dispose()};$bytes=$memory.ToArray();$info.Bytes=$bytes.Length;$sha=[Security.Cryptography.SHA256]::Create();try{$info.Hash=([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-','')}finally{$sha.Dispose()}
     try{$memory.Position=0;$img=[Drawing.Image]::FromStream($memory,$false,$true);try{$info.Width=$img.Width;$info.Height=$img.Height;$info.DpiX=$img.HorizontalResolution;$info.DpiY=$img.VerticalResolution}finally{$img.Dispose()}}catch{$info.Error=$_.Exception.Message};$memory.Dispose()
    };$media[$target]=$info
   }
   $tags=@{};foreach($tagNode in $pic.SelectNodes('.//*[local-name()="tags"]')){$tagId=$tagNode.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships');if($rels.ContainsKey($tagId)){$tx=XmlPart $rels[$tagId].Target;foreach($tag in $tx.SelectNodes('//*[local-name()="tag"]')){$tags[$tag.name]=$tag.val}}}
   $crop=$pic.SelectSingleNode('./*[local-name()="blipFill"]/*[local-name()="srcRect"]');$l=0.;$r=0.;$t=0.;$b=0.;if($crop){$l=[double]$crop.GetAttribute('l')/100000;$r=[double]$crop.GetAttribute('r')/100000;$t=[double]$crop.GetAttribute('t')/100000;$b=[double]$crop.GetAttribute('b')/100000}
   $x=$pic.SelectSingleNode('./*[local-name()="spPr"]/*[local-name()="xfrm"]');$ext=$x.SelectSingleNode('./*[local-name()="ext"]');$sx=1.;$sy=1.;$parent=$pic.ParentNode
   while($parent -and $parent.LocalName -eq 'grpSp'){$gx=$parent.SelectSingleNode('./*[local-name()="grpSpPr"]/*[local-name()="xfrm"]');if($gx){$ge=$gx.SelectSingleNode('./*[local-name()="ext"]');$gc=$gx.SelectSingleNode('./*[local-name()="chExt"]');if($gc -and [double]$gc.cx -ne 0 -and [double]$gc.cy -ne 0){$sx*=[double]$ge.cx/[double]$gc.cx;$sy*=[double]$ge.cy/[double]$gc.cy}};$parent=$parent.ParentNode}
   $ratio=$null;$stretch=$null;$info=$null;if($target){$info=$media[$target]};if($ext -and [double]$ext.cy -ne 0 -and (1-$l-$r) -ne 0){$ratio=([double]$ext.cx*$sx/([double]$ext.cy*$sy))*(1-$t-$b)/(1-$l-$r);if($info -and $info.Height -gt 0){$stretch=$ratio/($info.Width/$info.Height)}}
   $rows+=[pscustomobject]@{Slide=$number;SlideId=$id.id;Part=$part;Id=$nv.id;Name=$nv.name;Title=$title;Media=$target;Embed=$embed;Link=$link;Info=$info;Crop=@{L=$l;R=$r;T=$t;B=$b};Frame=@{Width=$ext.cx;Height=$ext.cy;ScaleX=$sx;ScaleY=$sy};PictureRatio=$ratio;Stretch=$stretch;Tags=$tags}
  }
 }
 $result=@{File=(Resolve-Path -LiteralPath $File).Path;Slides=$number;Pictures=$rows;Media=@($media.Values)}
 $result | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $Output -Encoding UTF8
 Write-Output ('Slides='+$number+' Pictures='+$rows.Count+' Media='+$media.Count)
 $rows | Where-Object {$_.Info.Error -or !$_.Media -or ($_.Stretch -and [Math]::Abs($_.Stretch-1) -gt .035)} | Select-Object Slide,Id,Name,Media,@{N='Pixels';E={''+$_.Info.Width+'x'+$_.Info.Height}},@{N='DPI';E={''+$_.Info.DpiX+'/'+$_.Info.DpiY}},Stretch,@{N='Error';E={$_.Info.Error}} | Format-Table -AutoSize
}finally{$zip.Dispose()}
