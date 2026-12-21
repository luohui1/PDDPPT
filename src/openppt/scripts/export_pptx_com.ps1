param(
    [Parameter(Mandatory=$true)][string]$JobsJsonPath
)

$ErrorActionPreference = "Stop"
# The caller decodes stdout as UTF-8: localized COM errors (Chinese Windows) must not arrive as cp936 bytes.
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$jobs = Get-Content -LiteralPath $JobsJsonPath -Encoding UTF8 | ConvertFrom-Json
if ($jobs -isnot [System.Array]) { $jobs = @($jobs) }

$wasRunning = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject PowerPoint.Application
try {
    try { $app.DisplayAlerts = 1 } catch {}
    $results = @()
    foreach ($job in $jobs) {
        $inPath = [System.IO.Path]::GetFullPath($job.input)
        $outDir = [System.IO.Path]::GetFullPath($job.outdir)
        if (-not (Test-Path -LiteralPath $outDir)) {
            New-Item -ItemType Directory -Path $outDir -Force | Out-Null
        }
        $pres = $null
        try {
            $pres = $app.Presentations.Open($inPath, -1, 0, 0)
            $exported = @()
            $pagesToExport = if ($job.pages) { @($job.pages) } else { 1..($pres.Slides.Count) }
            foreach ($p in $pagesToExport) {
                if ($p -lt 1 -or $p -gt $pres.Slides.Count) { continue }
                $slide = $pres.Slides.Item([int]$p)
                $fileName = ("slide_{0:D3}.png" -f [int]$p)
                $outPng = Join-Path $outDir $fileName
                $slide.Export($outPng, "PNG", 1920, 1080)
                $exported += $outPng
            }
            $results += [pscustomobject]@{
                input = $inPath
                outdir = $outDir
                total_slides = $pres.Slides.Count
                exported = $exported
                status = "ok"
                error = $null
            }
        } catch {
            $results += [pscustomobject]@{
                input = $inPath
                outdir = $outDir
                total_slides = 0
                exported = @()
                status = "error"
                error = $_.Exception.Message
            }
        } finally {
            if ($pres -ne $null) {
                try { $pres.Close() } catch {}
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres)
            }
        }
    }
    $results | ConvertTo-Json -Depth 5
} finally {
    if (-not $wasRunning -and $app -ne $null) {
        try { $app.Quit() } catch {}
    }
    if ($app -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
