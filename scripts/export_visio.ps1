#Requires -Version 5.1
<#
.SYNOPSIS
Open an empty Visio desktop window first. Run in Windows PowerShell 5.1. Each job requires a new output folder.
.EXAMPLE
.\export_visio.ps1 -Source .\drawing.vsdx -OutputDir .\review-1 -Format vsd
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string[]]$Source,
    [Parameter(Mandatory)][string]$OutputDir,
    [ValidateSet('vsd','vsdx','vdx')][string]$Format='vsd',
    [switch]$RebuildXml,
    [string]$Python = 'python'
)
$ErrorActionPreference='Stop'
$Format=$Format.ToLowerInvariant()
$dest=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDir)
if (Test-Path -LiteralPath $dest) { throw 'Choose a new output directory. Existing files are protected.' }
$files=foreach($path in $Source){
    $file=Get-Item -LiteralPath $path
    if($file.PSProvider.Name -ne 'FileSystem' -or $file.Length -eq 0){throw "Expected a non-empty file: $path"}
    if($file.PSIsContainer -or $file.Extension -notin '.vsd','.vdx','.vsdx'){ throw "Unsupported input: $path" }
    if(($RebuildXml -or $Format -eq 'vdx') -and $file.Extension -ne '.vsdx'){throw 'XML rebuild requires VSDX input'}
    $file
}
if(@($files.BaseName | Sort-Object -Unique).Count -ne @($files).Count){throw 'Duplicate output names'}
function Read-ShapeTree($Collection,[string]$Parent) {
    $index=0
    foreach($item in $Collection){
        $node="$Parent/$index"
        $values=foreach($cell in 'PinX','PinY','Width','Height','Angle'){
            [math]::Round($item.CellsU($cell).ResultIU,5)
        }
        [pscustomobject]@{Path=$node;Type=$item.Type;Text=[string]$item.Text;Box=($values -join ',')}
        if($item.Type -eq 2){Read-ShapeTree $item.Shapes $node}
        $index++
    }
}
function Get-DrawingSnapshot($Document){
    foreach($page in $Document.Pages){
        $sheet=$page.PageSheet
        $size=foreach($key in 'PageWidth','PageHeight'){[math]::Round($sheet.CellsU($key).ResultIU,5)}
        [pscustomobject]@{Page=$page.Name;Size=($size -join ',');Shapes=@(Read-ShapeTree $page.Shapes '')}
    }
}
$job=New-Item -ItemType Directory -Path $dest
$stage=New-Item -ItemType Directory -Path (Join-Path $job.FullName '_check')
$app=$null
$events=$null
try {
    if($Format -ne 'vdx'){
        if($PSVersionTable.PSEdition -ne 'Desktop'){throw 'Use Windows PowerShell 5.1 (powershell.exe) with Visio open.'}
        try { $app=[Runtime.InteropServices.Marshal]::GetActiveObject("Visio.Application") }
        catch {throw 'Open an empty Visio window for VSD/VSDX output. For simple vector VSDX, try -Format vdx.'}
        if(!$app.Version -or $app.Documents.Count -ne 0){throw "Start with an empty, responsive Visio window and close any startup prompts."}
        $events=$app.EventsEnabled
        $app.EventsEnabled=0
    }
    foreach($file in $files){
        $stem=$file.BaseName
        $src=$file.FullName
        $sourceHash=(Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash
        if($RebuildXml -or $Format -eq 'vdx'){
            $src=Join-Path $stage.FullName "$stem.vdx"
            & $Python -B "$PSScriptRoot\visio_rebuild_vdx.py" $file.FullName $src
            if($LASTEXITCODE -ne 0){throw "VDX rebuild failed: $stem"}
            if($Format -eq 'vdx'){
                if ($sourceHash -ne (Get-FileHash -LiteralPath $file.FullName).Hash){throw "Input changed: $stem"}
                [pscustomobject]@{
                    sourceHash=$sourceHash; outputHash=(Get-FileHash -LiteralPath $src).Hash
                    format='vdx'; check='xml-only'; renderMatch=$null
                } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $stage.FullName "$stem.json") -Encoding UTF8
                continue
            }
        }
        $tmp=Join-Path $stage.FullName "$stem.$Format"
        # Read-only + hidden + macros disabled. Only process files opened by this job.
        $doc=$app.Documents.OpenEx($src,202)
        try {
            $before=@(Get-DrawingSnapshot $doc)
            for($i=1;$i -le $before.Count;$i++){
                $doc.Pages.Item($i).Export((Join-Path $stage.FullName "$stem-p$i-before.png"))
            }
            $null=$doc.SaveAs($tmp)
        } finally { $doc.Close() }
        if($Format -eq 'vsd'){
            $stream=[IO.File]::OpenRead($tmp)
            try {
                $header=New-Object byte[] 8
                $null=$stream.Read($header,0,8)
                if([BitConverter]::ToString($header) -ne 'D0-CF-11-E0-A1-B1-1A-E1'){throw 'Expected OLE VSD'}
            } finally {$stream.Dispose()}
        }
        $doc=$app.Documents.OpenEx($tmp,202)
        try {
            $after=@(Get-DrawingSnapshot $doc)
            if((ConvertTo-Json -InputObject $before -Depth 8 -Compress) -cne (ConvertTo-Json -InputObject $after -Depth 8 -Compress)){
                throw "Changed page, shape, geometry or text in $stem"
            }
            for($i=1;$i -le $after.Count;$i++){
                $png=Join-Path $stage.FullName "$stem-p$i.png"
                $doc.Pages.Item($i).Export($png)
                $a=(Get-FileHash -LiteralPath (Join-Path $stage.FullName "$stem-p$i-before.png")).Hash
                if($a -ne (Get-FileHash -LiteralPath $png).Hash){throw "Preview changed: $stem page $i. Inspect _check."}
            }
            $count=0
            foreach ($page in $after) { $count += @($page.Shapes).Count }
            if(!$count){throw 'No shapes detected'}
            Write-Output "$stem verified: $($after.Count) pages, $count objects, identical renders."
        } finally {$doc.Close()}
        # Bind the native reopen evidence to the exact saved bytes, not just the input.
        if ($sourceHash -ne (Get-FileHash -LiteralPath $file.FullName).Hash){throw "Input changed: $stem"}
        [pscustomobject]@{
            sourceHash=$sourceHash
            comparedFrom=[IO.Path]::GetExtension($src)
            outputHash=(Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash
            objects=$count; pages=$after.Count; format=$Format; visio=$app.Version; renderMatch=$true
        } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $stage.FullName "$stem.json") -Encoding UTF8
    }
    foreach($file in $files){
        $name="$($file.BaseName).$Format"
        [IO.File]::Move((Join-Path $stage.FullName $name),(Join-Path $job.FullName $name))
    }
    Write-Output $job.FullName
} finally {
    if($null -ne $app){
        if($null -ne $events){$app.EventsEnabled=$events}

    }
}
