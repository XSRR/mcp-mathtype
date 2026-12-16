$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = [Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;

[ComImport, Guid("00000016-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int ticks, IntPtr info);
    [PreserveSig] int RetryRejectedCall(IntPtr callee, int ticks, int reject);
    [PreserveSig] int MessagePending(IntPtr callee, int ticks, int kind);
}
public class WordCalls : IOleMessageFilter {
    [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter current,out IOleMessageFilter previous);
    public static void Install() {
        IOleMessageFilter previous;
        Marshal.ThrowExceptionForHR(CoRegisterMessageFilter(new WordCalls(),out previous));
    }
    public int HandleInComingCall(int type,IntPtr caller,int ticks,IntPtr info) { return 0; }
    public int RetryRejectedCall(IntPtr callee,int ticks,int reject) { return ticks < 4500 && (reject==1 || reject==2) ? 200 : -1; }
    public int MessagePending(IntPtr callee,int ticks,int kind) { return 2; }
}

public class WordWindow {
    delegate bool EnumProc(IntPtr hwnd, IntPtr data);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr data);
    [DllImport("user32.dll")] static extern int GetClassName(IntPtr hwnd, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int id);
    [DllImport("user32.dll")] public static extern uint GetClipboardSequenceNumber();
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] out object obj);
    public static object Native(IntPtr top) {
        object result=null;
        EnumChildWindows(top, (h,d)=>{
            var cls=new StringBuilder(64);
            GetClassName(h,cls,64);
            if(cls.ToString()=="_WwG"){
                var iid=new Guid("00020400-0000-0000-C000-000000000046");
                if(AccessibleObjectFromWindow(h,0xfffffff0,ref iid,out result)==0 && result!=null) return false;
            }
            return true;
        }, IntPtr.Zero);
        return result;
    }
}
"@
function Start-WordSession {
    $exe = (Get-Item 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe').GetValue('').Trim('"')
    if ([IO.Path]::GetFileName($exe) -ine 'WINWORD.EXE') { throw 'Microsoft Word is required' }
    $process = Start-Process -FilePath $exe -ArgumentList '/x','/a','/q','/w' -PassThru
    for ($i=0; $i -lt 80; $i++) {
        Start-Sleep -Milliseconds 250
        $process.Refresh()
        if ($process.HasExited) { throw 'Word instance exited' }
        if ($process.MainWindowHandle -eq 0) { continue }
        try {
            $window = [WordWindow]::Native($process.MainWindowHandle)
            if (!$window) { $last="No Word content window, hwnd=$($process.MainWindowHandle)"; continue }
            $app = $window.Application
            $owner = 0
            [void][WordWindow]::GetWindowThreadProcessId([IntPtr]([int]$window.Hwnd),[ref]$owner)
            if ($owner -ne $process.Id -or $app.Name -ne 'Microsoft Word') { throw 'wrong host' }
            if ($app.Documents.Count -ne 1) { $last="Count=$($app.Documents.Count)";continue }
            $empty = $window.Document
            if (!$empty.Saved -or $empty.Path -or $empty.Content.Text.Length -gt 1) { $last="Saved=$($empty.Saved) Length=$($empty.Content.Text.Length)";continue }
            $app.AutomationSecurity = 3
            $app.DisplayAlerts = 0
            $empty.Close(0)
            return $app
        } catch { $last = $_.Exception.Message }
    }
    throw "Cannot bind isolated WINWORD.EXE $($process.Id) $last"
}

function Write-Event($data) {
    [Console]::Out.WriteLine(($data | ConvertTo-Json -Depth 5 -Compress))
    [Console]::Out.Flush()
}
function Enter-Stage([string]$name) {
    $script:stage = $name
    Write-Event @{stage=$name}
}
function Receive-Reply {
    $line = [Console]::In.ReadLine()
    if (!$line) { throw 'Controller disconnected' }
    return ($line | ConvertFrom-Json)
}
function Get-Context($doc, $start, $end) {
    $context = @()
    foreach ($pos in @(([int]$start - 1),[int]$end)) {
        if ($pos -lt 0 -or $pos -ge $doc.Content.End) { continue }
        $ch = $doc.Range($pos,($pos+1))
        $font = $ch.Font
        $para = $ch.ParagraphFormat
        $context += @($ch.Text,$font.Name,$font.NameFarEast,$font.Size,$font.Bold,
            $font.Italic,$font.Color,$font.Underline,$para.Alignment,$para.LeftIndent,
            $para.RightIndent,$para.SpaceBefore,$para.SpaceAfter,$para.LineSpacing)
    }
    return ($context | ConvertTo-Json -Compress)
}
function Test-Target {
    for ($tryNo=0; $tryNo -lt 16; $tryNo++) {
        try { return (Read-Target) }
        catch {
            if ($tryNo -eq 15 -or $_.Exception.Message -notmatch '80010001|8001010A') { throw }
            Start-Sleep -Milliseconds 300
        }
    }
}
function Read-Target {
    # An embedded MathType field spans more than one Word character position.
    $stop = $doc.Content.End - $tailLength
    if ($stop -le $start) { throw 'Insertion range is empty' }
    $range = $doc.Range($start,$stop)
    if ($range.InlineShapes.Count -ne 1 -or $doc.InlineShapes.Count -ne ($count+1)) {
        throw "Expected one new inline shape at $start..$stop"
    }
    $shape = $range.InlineShapes.Item(1)
    if ($shape.Range.Start -ne $start -or $shape.Range.End -ne $stop -or
        $shape.Type -ne 1 -or $shape.OLEFormat.ProgID -cne 'Equation.DSMT4') {
        throw 'Wrong OLE type or position'
    }
    if ($doc.Range(0,$start).Text -cne $prefix -or
        $doc.Range($stop,$doc.Content.End).Text -cne $suffix) {
        throw 'Surrounding text changed'
    }
    if ((Get-Context $doc $start $stop) -cne $context) { throw 'Neighbor formatting changed' }
    return $shape
}
$word = $doc = $null
$stage = 'word_start'
try {
    $request = Receive-Reply
    if ($request.focus_protocol -ne 1) {
        throw 'MathType MCP was updated. Reconnect the server before inserting equations.'
    }
    $path = $request.path
    $marker = $request.marker
    Enter-Stage 'word_start'
    [WordCalls]::Install()
    $word = Start-WordSession
    Enter-Stage 'word_open'
    $doc = $word.Documents.Open($path,$false,$false,$false)
    if ($doc.ReadOnly -or $doc.FullName -ine $path -or $doc.ProtectionType -ne -1 -or $doc.TrackRevisions) {
        throw "ReadOnly=$($doc.ReadOnly), pathMatch=$($doc.FullName -ieq $path), protection=$($doc.ProtectionType), tracking=$($doc.TrackRevisions), Word: $($word.Caption)"
    }
    Enter-Stage 'word_find'
    $body = $doc.Content
    $text = $body.Text
    $offset = $text.IndexOf($marker,[StringComparison]::Ordinal)
    if ($offset -lt 0 -or $text.IndexOf($marker,($offset+1),[StringComparison]::Ordinal) -ge 0) {
        throw 'Marker is missing or ambiguous in main story'
    }
    $hit = $body.Duplicate
    $find = $hit.Find
    $find.ClearFormatting()
    if (!$find.Execute($marker.Replace('^','^^'),$true,$false,$false,$false,$false,$true,0,$false) -or
        $hit.Text -cne $marker -or $hit.InlineShapes.Count -or $hit.Fields.Count) {
        throw 'Cannot resolve exact literal range in main story'
    }
    $start = $hit.Start
    $prefix = $doc.Range(0,$start).Text
    $tailLength = $body.End - $hit.End
    $suffix = $doc.Range($hit.End,$body.End).Text
    $context = Get-Context $doc $start $hit.End
    $count = $doc.InlineShapes.Count
    Write-Event @{stage='convert';start=$start}
    $reply = Receive-Reply
    Enter-Stage 'word_paste'
    if ($hit.Text -cne $marker -or !$reply.sequence -or
        [WordWindow]::GetClipboardSequenceNumber() -ne $reply.sequence) { throw 'Clipboard or target changed' }
    $hit.Text = ''
    $point = $doc.Range($start,$start)
    if ([WordWindow]::GetClipboardSequenceNumber() -ne $reply.sequence) { throw 'Clipboard changed' }
    $doc.Activate()
    $point.Select()
    if ($word.Selection.Start -ne $start -or $word.Selection.End -ne $start -or
        $word.ActiveDocument.FullName -ine $path -or $doc.InlineShapes.Count -ne $count -or
        [WordWindow]::GetClipboardSequenceNumber() -ne $reply.sequence) { throw 'Selection or clipboard changed' }
    $word.Selection.PasteSpecial([Type]::Missing,$false,0,$false,0)
    Enter-Stage 'word_verify'
    Start-Sleep -Milliseconds 650
    $shape = Test-Target
    Enter-Stage 'word_save'
    $doc.Save()
    if (!$doc.Saved) { throw 'Word did not save' }
    $doc.Close(0)
    $doc = $null
    Enter-Stage 'word_reopen'
    $doc = $word.Documents.Open($path,$false,$false,$false)
    if ($doc.FullName -ine $path -or $doc.ReadOnly) { throw "Cannot reopen for editing: ReadOnly=$($doc.ReadOnly), Word: $($word.Caption)" }
    $shape = Test-Target
    $win = $doc.ActiveWindow
    $owner = 0
    [void][WordWindow]::GetWindowThreadProcessId([IntPtr]([int]$win.Hwnd),[ref]$owner)
    Write-Event @{stage='word_focus';window=$win.Hwnd;pid=$owner}
    $reply = Receive-Reply
    if (!$reply.ready) { throw 'Word focus not confirmed' }
    $script:stage = 'double_click'
    for ($attempt=1; $attempt -le 2; $attempt++) {
        if ($doc.FullName -ine $path -or $word.ActiveWindow.Hwnd -ne $win.Hwnd -or
            $word.ActiveDocument.FullName -ine $path -or !$doc.Saved) {
            throw 'Active document changed before double-click'
        }
        $shape = Test-Target
        $win.ScrollIntoView($shape.Range,$true)
        Start-Sleep -Milliseconds 450
        [int]$x=0; [int]$y=0; [int]$w=0; [int]$h=0
        $win.GetPoint([ref]$x,[ref]$y,[ref]$w,[ref]$h,$shape.Range)
        $check = $win.RangeFromPoint([int]($x+$w/2),[int]($y+$h/2))
        if (!$check -or ($check.Range.Start -ne $start -and
            ($null -eq $check.Start -or $check.Start -lt $start -or $check.Start -ge $shape.Range.End))) {
            throw "Point $x $y $w $h did not hit the new equation"
        }
        Write-Event @{stage='double_click';window=$win.Hwnd;x=$x;y=$y;width=$w;height=$h;attempt=$attempt}
        $reply = Receive-Reply
        if ($reply.verified) { break }
        if (!$reply.retry -or $attempt -ge 2) { throw 'Editor verification failed' }
    }
    $doc.Close(0)
    $doc=$null
    if (!$word.Documents.Count) { $word.Quit(0) }
    $word=$null
    Write-Event @{stage='done';start=$start;before=$count;after=($count+1);host='Microsoft Word'}
} catch {
    Write-Event @{stage=$stage;error=$_.Exception.Message;line=$_.InvocationInfo.ScriptLineNumber}
    exit 1
} finally {
    if ($doc) { try { $doc.Close(0) } catch {} }
    if ($word) { try { if (!$word.Documents.Count) { $word.Quit(0) } } catch {} }
}
