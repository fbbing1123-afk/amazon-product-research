param([Parameter(Mandatory=$true)][string]$Plan)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$job = Get-Content -LiteralPath $Plan -Encoding UTF8 -Raw | ConvertFrom-Json
$folder = Split-Path -Parent $Plan
$copy = Join-Path $folder 'preview-copy.xlsx'
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class WpsPreviewProcess {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr handle, out uint process);
}
'@
# 只使用新进程的隐藏空白实例，绝不接管已有窗口。
$before = @(Get-Process | Select-Object -ExpandProperty Id)
$app = $null
$book = $null
$owned = $false
try {
    $app = New-Object -ComObject ket.Application
    [uint32]$ownerId = 0
    [void][WpsPreviewProcess]::GetWindowThreadProcessId([IntPtr]([long]$app.Hwnd), [ref]$ownerId)
    if (!$ownerId -or $before -contains $ownerId -or $app.Visible -or $app.Workbooks.Count -ne 0) {
        throw '未获得独立的隐藏空白 WPS 实例，停止渲染。'
    }
    $owned = $true
    $app.DisplayAlerts = $false
    $app.EnableEvents = $false
    $book = $app.Workbooks.Open($copy, 0, $true)
    if (!$book.ReadOnly -or $app.Visible -or $app.Workbooks.Count -ne 1) {throw 'WPS 未按隐藏只读方式打开独立副本。'}
    foreach ($part in $job.parts) {
        $sheet = $book.Worksheets.Item([string]$part.sheet)
        $setup = $sheet.PageSetup
        $setup.PrintArea = [string]$part.area
        $setup.PaperSize = 8
        $setup.Orientation = [int]$part.orientation
        $range = $sheet.Range([string]$part.area)
        $zoom = [Math]::Floor(100 * [Math]::Min(780 / $range.Width,1100 / $range.Height))
        $setup.Zoom = [int][Math]::Min(100.0, $zoom)
        Write-Output "$($part.id) $($range.Width) $($range.Height) $zoom"
        $setup.PrintTitleRows = ''
        $setup.PrintTitleColumns = ''
        $setup.LeftMargin = 8
        $setup.RightMargin = 8
        $setup.TopMargin = 8
        $setup.BottomMargin = 8
        $pdf = Join-Path $folder ($part.id + '.pdf')
        $sheet.ExportAsFixedFormat(0, $pdf, 0, $false, $false)
        if (!(Test-Path -LiteralPath $pdf)) {throw "WPS 未生成预览 $pdf"}
    }
} finally {
    if ($null -ne $book) { $book.Close($false) }
    if ($owned -and !$app.Visible -and $app.Workbooks.Count -eq 0) { $app.Quit() }
    if ($null -ne $app) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
}
# 使用系统自带 PDF 渲染器，预览仅保存在本批目录。
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$storage = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$document = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
$streamType = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
$optionsType = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
$extensions = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
$generic = $extensions | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq ('IAsyncOperation' + [char]96 + '1') } | Select-Object -First 1
function Wait-PreviewResult($Operation, [type]$Type) {
    $task = $generic.MakeGenericMethod($Type).Invoke($null, @($Operation))
    return $task.GetAwaiter().GetResult()
}
foreach ($part in $job.parts) {
    $pdf = Join-Path $folder ($part.id + '.pdf')
    $file = Wait-PreviewResult ($storage::GetFileFromPathAsync($pdf)) $storage
    $doc = Wait-PreviewResult ($document::LoadFromFileAsync($file)) $document
    if ($doc.PageCount -ne 1) {throw "预览分页异常 $pdf，页数 $($doc.PageCount)"}
    $page = $doc.GetPage(0)
    $stream = [Activator]::CreateInstance($streamType)
    try {
        $options = [Activator]::CreateInstance($optionsType)
        $options.DestinationWidth = [uint32]$part.width
        $operation = $page.RenderToStreamAsync($stream,$options)
        $action = $extensions | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
        [void]$action.Invoke($null, @($operation)).GetAwaiter().GetResult()
        $stream.Seek(0)
        $reader = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($stream)
        $output = [IO.File]::Create((Join-Path $folder ($part.id + '.png')))
        try { $reader.CopyTo($output) } finally { $output.Dispose(); $reader.Dispose() }
    } finally { $stream.Dispose(); $page.Dispose() }
}
