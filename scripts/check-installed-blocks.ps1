param([ValidateSet('Native','Keyboard')][string]$UndoInput='Native')
$ErrorActionPreference='Stop'
if(Get-Process POWERPNT -ErrorAction SilentlyContinue){throw 'Close PowerPoint before isolated installed-addin QA.'}
$workspace=Split-Path $PSScriptRoot -Parent
$output=Join-Path $workspace ('qa\installed-blocks-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $output -Force | Out-Null
Start-Transcript -Path (Join-Path $output 'result.txt') | Out-Null
Add-Type -TypeDefinition 'using System; using System.Text; using System.Runtime.InteropServices; public static class ForegroundProbe { [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow(); [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr window,StringBuilder text,int count); public static bool IsPowerPoint(){var text=new StringBuilder(128);GetClassName(GetForegroundWindow(),text,128);return text.ToString()=="PPTFrameClass";} }'
$app=$null;$doc=$null
try {
    $app=New-Object -ComObject PowerPoint.Application
    if(!$app.COMAddIns.Item('BYX.PowerPointTools').Connect){throw 'Installed add-in failed to connect'}
    $doc=$app.Presentations.Add(-1)
    $slide=$doc.Slides.Add(1,12)
    $box=$slide.Shapes.AddShape(1,60,60,160,90)
    $label=$slide.Shapes.AddTextbox(1,80,80,120,40)
    $label.TextFrame.TextRange.Text='before'
    $group=$slide.Shapes.Range(@($box.Name,$label.Name)).Group()
    $group.Tags.Add('COREARC_BLOCK_ID',[Guid]::NewGuid().ToString('N'))
    $group.Tags.Add('COREARC_BLOCK_NAME','Installed timer check')
    $copy=$group.Duplicate().Item(1);$copy.Left=360
    $doc.Windows.Item(1).ViewType=9
    Write-Output 'READY: activate the QA PowerPoint window'
    for($i=0;$i -lt 120 -and ![ForegroundProbe]::IsPowerPoint();$i++){Start-Sleep -Milliseconds 500}
    if(![ForegroundProbe]::IsPowerPoint()){throw 'PowerPoint was not activated'}
    Start-Sleep -Seconds 3
    $app.ActiveWindow.Selection.Unselect()
    # No test assembly, session API, direct synchronization call, or replaced
    # timer: only the automatically loaded installed add-in can update copies.
    foreach($expected in @('installed first edit','installed second edit')) {
        $group.GroupItems.Item(2).TextFrame.TextRange.Text=$expected
        $passed=$false
        for($attempt=0;$attempt -lt 20;$attempt++) {
            Start-Sleep -Milliseconds 600
            $texts=@(for($j=1;$j -le $slide.Shapes.Count;$j++){$shape=$slide.Shapes.Item($j);if($shape.Type -eq 6){$shape.GroupItems.Item(2).TextFrame.TextRange.Text}})
            if($texts.Count -eq 2 -and @($texts | Where-Object {$_ -ne $expected}).Count -eq 0){$passed=$true;break}
        }
        if(!$passed){throw ('Installed add-in did not propagate: '+($texts -join ' | '))}
        Write-Output ('PASS installed automatic block propagation: '+$expected)
    }
    $group.GroupItems.Item(2).Select(-1)
    $app.CommandBars.ExecuteMso('Bold')
    $app.ActiveWindow.Selection.Unselect()
    foreach($operation in @('propagate','Undo','Redo')) {
        if($operation -ne 'propagate'){
            if($UndoInput -eq 'Keyboard'){Write-Output ('READY keyboard '+$operation+': send actual Ctrl+'+$(if($operation -eq 'Undo'){'Z'}else{'Y'}))}
            else{$app.CommandBars.ExecuteMso($operation)}
        }
        $expectedBold=if($operation -eq 'Undo'){0}else{-1}
        $passed=$false
        $maxAttempts=if($UndoInput -eq 'Keyboard' -and $operation -ne 'propagate'){100}else{20}
        for($attempt=0;$attempt -lt $maxAttempts;$attempt++) {
            Start-Sleep -Milliseconds 600
            $values=@(for($j=1;$j -le $slide.Shapes.Count;$j++){$shape=$slide.Shapes.Item($j);if($shape.Type -eq 6){[int]$shape.GroupItems.Item(2).TextFrame.TextRange.Font.Bold}})
            if($values.Count -eq 2 -and @($values | Where-Object {$_ -ne $expectedBold}).Count -eq 0){$passed=$true;break}
        }
        if(!$passed){throw ('Installed '+$operation+' failed: '+($values -join ','))}
        Write-Output ('PASS installed '+$UndoInput+' '+$operation+' restores all linked blocks')
    }
    $doc.SaveCopyAs((Join-Path $output 'installed-blocks.pptx'),24)
    Write-Output $output
} catch {
    Write-Output ('FAIL '+$_.Exception.Message)
    Write-Output ('PowerPoint foreground: '+[ForegroundProbe]::IsPowerPoint())
    if($doc){try{$doc.SaveCopyAs((Join-Path $output 'failed-blocks.pptx'),24)}catch{Write-Warning ('Could not save failure snapshot: '+$_.Exception.Message)}}
    throw
} finally {
    if($doc){$doc.Saved=-1;$doc.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc)}
    if($app){if($app.Presentations.Count -eq 0){$app.Quit()};[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
    Stop-Transcript | Out-Null
}
