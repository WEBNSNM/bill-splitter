import json
import os
import subprocess
from pathlib import Path


WINDOWS_OCR = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
$null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime]
$actionType = [Windows.Foundation.IAsyncAction, Windows.Foundation, ContentType=WindowsRuntime]
$asActionTask = [System.WindowsRuntimeSystemExtensions].GetMethod('AsTask', [type[]]@($actionType))
$asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
} | Select-Object -First 1
function Resolve-Operation($operation, [type]$type) {
    $task = $asTask.MakeGenericMethod($type).Invoke($null, @($operation))
    $task.GetAwaiter().GetResult()
}
$language = [Windows.Globalization.Language]::new('zh-Hans-CN')
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($language)
if ($null -eq $engine) {
    [Console]::WriteLine('{"error":"missing_language"}')
    exit
}
$file = Resolve-Operation ([Windows.Storage.StorageFile]::GetFileFromPathAsync($env:BILL_SPLITTER_OCR_PDF)) ([Windows.Storage.StorageFile])
$document = Resolve-Operation ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
$pages = @(
    for ($i = 0; $i -lt $document.PageCount; $i++) {
        $page = $document.GetPage($i)
        $stream = [Windows.Storage.Streams.InMemoryRandomAccessStream]::new()
        try {
            $options = [Windows.Data.Pdf.PdfPageRenderOptions]::new()
            $scale = [Windows.Media.Ocr.OcrEngine]::MaxImageDimension / [Math]::Max($page.Size.Width, $page.Size.Height)
            $options.DestinationWidth = [uint32][Math]::Floor($page.Size.Width * $scale)
            $null = $asActionTask.Invoke($null, @($page.RenderToStreamAsync($stream, $options))).GetAwaiter().GetResult()
            $stream.Seek(0)
            $decoder = Resolve-Operation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
            $bitmap = Resolve-Operation ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType=WindowsRuntime])
            try {
                $result = Resolve-Operation ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType=WindowsRuntime])
                ($result.Lines | ForEach-Object { $_.Text }) -join "`n"
            } finally { $bitmap.Dispose() }
        } finally {
            $stream.Dispose()
            $page.Dispose()
        }
    }
)
ConvertTo-Json -InputObject @{ pages = $pages } -Compress
"""


def read_invoice_images(path):
    if os.name != 'nt':
        raise ValueError('图片型 PDF 的文字识别需要 Windows')
    powershell = Path(os.environ['SystemRoot']) / 'System32/WindowsPowerShell/v1.0/powershell.exe'
    try:
        result = subprocess.run(
            [str(powershell), '-NoProfile', '-NonInteractive', '-Command', WINDOWS_OCR],
            env={**os.environ, 'BILL_SPLITTER_OCR_PDF': str(path.resolve())},
            capture_output=True, encoding='utf-8', errors='replace',
            creationflags=subprocess.CREATE_NO_WINDOW, timeout=60, check=True,
        )
        data = json.loads(result.stdout)
    except subprocess.TimeoutExpired as exc:
        raise ValueError('图片文字识别超时') from exc
    except (OSError, subprocess.CalledProcessError, ValueError) as exc:
        raise ValueError('Windows 无法识别此 PDF 的图片文字') from exc
    if data.get('error') == 'missing_language':
        raise ValueError('Windows 缺少简体中文 OCR，可在语言设置中安装简体中文的光学字符识别功能')
    return data['pages']
