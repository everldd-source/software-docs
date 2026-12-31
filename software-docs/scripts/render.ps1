# Run in Windows PowerShell -STA. Only pass locally generated, trusted documents.
param([Parameter(Mandatory)][string]$InputDoc,[Parameter(Mandatory)][string]$OutputDoc,[switch]$Batch)
$ErrorActionPreference = "Stop"
$source = (Resolve-Path -LiteralPath $InputDoc).Path
$target = [IO.Path]::GetFullPath($OutputDoc)
if ($Batch) {
    if (!(Test-Path -LiteralPath $source -PathType Container) -or !(Test-Path -LiteralPath $target -PathType Container)) {
        throw 'Batch requires input and output directories'
    }
    $jobs = @(Get-ChildItem -LiteralPath $source -File -Filter '*.docx' |
        Where-Object { $_.Name -notlike '~$*' } | Sort-Object Name | ForEach-Object {
            [PSCustomObject]@{ Source = $_.FullName; Target = [IO.Path]::Combine($target, $_.Name) }
        })
    if (!$jobs.Count) { throw 'No documents' }
} else {
    $jobs = @([PSCustomObject]@{ Source = $source; Target = $target })
}
foreach ($job in $jobs) {
    $pdf = [IO.Path]::ChangeExtension($job.Target,'pdf')
    if ([IO.Path]::GetExtension($job.Target) -ne '.docx' -or (Test-Path -LiteralPath $job.Target) -or (Test-Path -LiteralPath $pdf)) {
        throw "Choose unused DOCX and PDF paths"
    }
}
$exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE').'(default)'
if ((Split-Path $exe -Leaf) -ne 'WINWORD.EXE') { throw "Microsoft Word unavailable" }
Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class DocumentInstance {
    private delegate bool Each(IntPtr h, IntPtr data);
    [DllImport("user32.dll")] static extern bool EnumWindows(Each fn, IntPtr v);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, Each fn, IntPtr v);
    [DllImport("user32.dll")] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(
        IntPtr h, uint obj, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] out object window);
    public static uint Owner(IntPtr h) {uint id; GetWindowThreadProcessId(h,out id); return id;}
    static string Kind(IntPtr h){var b=new StringBuilder(80); GetClassName(h,b,80);return b.ToString();}
    public static object Find(uint pid) {
        object found=null;
        EnumWindows((h,v)=>{
            if(Owner(h)==pid && Kind(h)=="OpusApp") {
                EnumChildWindows(h,(c,z)=>{
                    if(Owner(c)==pid && Kind(c)=="_WwG") {
                        var iid=new Guid("00020400-0000-0000-C000-000000000046");
                        object o;
                        if(AccessibleObjectFromWindow(c,0xfffffff0,ref iid,out o)==0) found=o;
                    }
                    return found==null;
                },IntPtr.Zero);
            }
            return found==null;
        },IntPtr.Zero);
        return found;
    }
}
'@
$proc = Start-Process -FilePath $exe -ArgumentList '/w','/q','/a' -WindowStyle Hidden -PassThru
$app = $null
$doc = $null
$blank = $null
try {
    $limit = (Get-Date).AddSeconds(35)
    do {
        Start-Sleep -Milliseconds 350
        $win = [DocumentInstance]::Find($proc.Id)
        if ($proc.HasExited) { throw 'Word redirected launch' }
    } until ($win -or (Get-Date) -gt $limit)
    if (!$win -or [DocumentInstance]::Owner([IntPtr]$win.Hwnd) -ne $proc.Id) { throw 'No private Word window' }
    $app = $win.Application
    [void][Reflection.Assembly]::LoadWithPartialName('Microsoft.Office.Interop.Word')
    do {
        $first = $app.ActiveDocument
        if ($first -and $first.Saved -and $first.Content.Characters.Count -eq 1) { break }
        Start-Sleep -Milliseconds 450
    } until ((Get-Date) -gt $limit)
    if ($app.Documents.Count -ne 1 -or $first.Path -or !$first.Saved -or $first.Content.Characters.Count -ne 1) { throw "Unexpected document in PID $($proc.Id)" }
    $blank = $first
    $app.Visible = $false
    $app.DisplayAlerts = 0
    $app.AutomationSecurity = 3
    foreach ($job in $jobs) {
        $source = $job.Source
        $target = $job.Target
        $pdf = [IO.Path]::ChangeExtension($target,'pdf')
        Write-Verbose "Rendering $source to $target"
        $doc = $app.Documents.Open($source,$false,$true,$false)
        if ($doc.FullName -ne $source -or [DocumentInstance]::Owner([IntPtr]$doc.Windows.Item(1).Hwnd) -ne $proc.Id) {
            throw 'Word file identity mismatch'
        }
        $doc.SaveAs2($target,16)
        $last = ''
        for ($pass=1; $pass -le 4; $pass++) {
            foreach ($story in $doc.StoryRanges) {
                $seg = $story
                while ($seg) {
                    [void]$seg.Fields.Update()
                    $seg = $seg.NextStoryRange
                }
            }
            foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
            $doc.Repaginate()
            $state = [string]$doc.ComputeStatistics(2)
            foreach ($toc in $doc.TablesOfContents) {
                $toc.UpdatePageNumbers()
                $state += $toc.Range.Text
            }
            if ($last -eq $state) { break }
            $last = $state
        }
        if ($pass -gt 4) { throw 'Pagination did not stabilize' }
        $doc.Save()
        $doc.ExportAsFixedFormat($pdf,17)
        Write-Output "WINWORD $($app.Version) PID $($proc.Id) pages $($doc.ComputeStatistics(2))"
        $doc.Close(0)
        $doc = $null
    }
} finally {
    if ($doc) { $doc.Close(0) }
    if ($app -and !$proc.HasExited -and $app.Documents.Count -eq 0) {
        $app.Quit(0)
    } elseif ($blank -and $blank.Saved -and !$blank.Path) {
        if ($app.Documents.Count -eq 1) { $app.Quit(0) } else { $blank.Close(0) }
    }
}
