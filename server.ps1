param(
    [int]$Port = 8765,
    [switch]$NoBrowser
)

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$RootDir = $PSScriptRoot
if (-not $RootDir) { $RootDir = (Get-Location).Path }

$MimeTypes = @{
    ".html" = "text/html; charset=utf-8"
    ".css"  = "text/css; charset=utf-8"
    ".js"   = "application/javascript; charset=utf-8"
    ".json" = "application/json; charset=utf-8"
    ".svg"  = "image/svg+xml"
    ".png"  = "image/png"
    ".jpg"  = "image/jpeg"
    ".ico"  = "image/x-icon"
    ".xlsx" = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
}

function Send-JsonResponse {
    param(
        [System.Net.HttpListenerResponse]$Response,
        [int]$StatusCode,
        [hashtable]$Payload
    )
    $json = $Payload | ConvertTo-Json -Depth 5 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $Response.StatusCode = $StatusCode
    $Response.ContentType = "application/json; charset=utf-8"
    $Response.Headers.Add("Access-Control-Allow-Origin", "*")
    $Response.ContentLength64 = $bytes.Length
    $Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $Response.OutputStream.Close()
}

function Try-DownloadXlsx {
    param([string]$Url)

    try {
        $req = [System.Net.HttpWebRequest]::Create($Url)
        $req.Method = "GET"
        $req.AllowAutoRedirect = $true
        $req.MaximumAutomaticRedirections = 10
        $req.Timeout = 25000
        $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"

        $resp = $req.GetResponse()
        $stream = $resp.GetResponseStream()
        $ms = New-Object System.IO.MemoryStream
        $buffer = New-Object byte[] 65536
        while (($read = $stream.Read($buffer, 0, $buffer.Length)) -gt 0) {
            $ms.Write($buffer, 0, $read)
        }
        $bytes = $ms.ToArray()
        $disposition = $resp.Headers["Content-Disposition"]
        $contentType = $resp.ContentType
        $stream.Close()
        $resp.Close()
        $ms.Close()

        # Check ZIP/XLSX magic bytes: 'P' 'K' (0x50 0x4B)
        if ($bytes.Length -gt 100 -and $bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B) {
            $fileName = "Progress-Kapal.xlsx"
            if ($disposition -match 'filename\*=UTF-8''''([^;]+)') {
                $fileName = [System.Uri]::UnescapeDataString($matches[1].Trim('"'))
            } elseif ($disposition -match 'filename="?([^";]+)"?') {
                $fileName = $matches[1].Trim('"')
            }
            return @{
                Ok       = $true
                Bytes    = $bytes
                FileName = $fileName
            }
        }
        return @{
            Ok          = $false
            Reason      = "Respons bukan file Excel (.xlsx), kemungkinan file belum disetel publik."
            ContentType = $contentType
        }
    } catch {
        return @{
            Ok     = $false
            Reason = $_.Exception.Message
        }
    }
}

function Build-CandidateUrls {
    param([string]$InputUrl)

    $trimmed = $InputUrl.Trim()
    $candidates = New-Object System.Collections.ArrayList

    if ($trimmed -match 'docs\.google\.com/spreadsheets/d/([a-zA-Z0-9_-]+)') {
        $id = $matches[1]
        [void]$candidates.Add("https://docs.google.com/spreadsheets/d/$id/export?format=xlsx")
        [void]$candidates.Add("https://drive.google.com/uc?export=download&id=$id")
        [void]$candidates.Add("https://drive.usercontent.google.com/download?id=$id&export=download&confirm=t")
    } elseif ($trimmed -match 'drive\.google\.com/file/d/([a-zA-Z0-9_-]+)') {
        $id = $matches[1]
        [void]$candidates.Add("https://drive.google.com/uc?export=download&id=$id")
        [void]$candidates.Add("https://drive.usercontent.google.com/download?id=$id&export=download&confirm=t")
        [void]$candidates.Add("https://docs.google.com/spreadsheets/d/$id/export?format=xlsx")
    } elseif ($trimmed -match 'drive\.google\.com/(?:open|uc)\?[^#]*id=([a-zA-Z0-9_-]+)') {
        $id = $matches[1]
        [void]$candidates.Add("https://drive.google.com/uc?export=download&id=$id")
        [void]$candidates.Add("https://drive.usercontent.google.com/download?id=$id&export=download&confirm=t")
        [void]$candidates.Add("https://docs.google.com/spreadsheets/d/$id/export?format=xlsx")
    } else {
        [void]$candidates.Add($trimmed)
    }

    return $candidates
}

$prefix = "http://localhost:$Port/"
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add($prefix)

try {
    $listener.Start()
} catch {
    Write-Host "Gagal menjalankan server di port $Port : $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  ShipProgress Presentasi - Server Lokal Aktif" -ForegroundColor Green
Write-Host "  Buka di browser: $prefix" -ForegroundColor Yellow
Write-Host "  Tekan Ctrl+C untuk menghentikan server." -ForegroundColor Gray
Write-Host "============================================================" -ForegroundColor Cyan

if (-not $NoBrowser) {
    Start-Process $prefix
}

try {
    while ($listener.IsListening) {
        $context = $listener.GetContext()
        $request = $context.Request
        $response = $context.Response

        try {
            $path = $request.Url.AbsolutePath

            if ($path -eq "/api/health") {
                Send-JsonResponse -Response $response -StatusCode 200 -Payload @{
                    ok      = $true
                    service = "ship-progress-presentation"
                }
                continue
            }

            if ($path -eq "/api/fetch-excel") {
                $targetUrl = $request.QueryString["url"]
                if ([string]::IsNullOrWhiteSpace($targetUrl)) {
                    Send-JsonResponse -Response $response -StatusCode 400 -Payload @{
                        ok    = $false
                        error = "Link Google Drive / Google Sheets belum diisi."
                    }
                    continue
                }

                $candidates = Build-CandidateUrls -InputUrl $targetUrl
                $result = $null
                $lastReason = "Gagal mengunduh file."

                foreach ($cand in $candidates) {
                    $tryRes = Try-DownloadXlsx -Url $cand
                    if ($tryRes.Ok) {
                        $result = $tryRes
                        break
                    } else {
                        $lastReason = $tryRes.Reason
                    }
                }

                if ($null -ne $result) {
                    $bytes = $result.Bytes
                    $response.StatusCode = 200
                    $response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    $response.Headers.Add("Access-Control-Allow-Origin", "*")
                    $response.Headers.Add("Access-Control-Expose-Headers", "X-File-Name")
                    $response.Headers.Add("X-File-Name", [System.Uri]::EscapeDataString($result.FileName))
                    $response.ContentLength64 = $bytes.Length
                    $response.OutputStream.Write($bytes, 0, $bytes.Length)
                    $response.OutputStream.Close()
                } else {
                    Send-JsonResponse -Response $response -StatusCode 400 -Payload @{
                        ok    = $false
                        error = "File Excel tidak bisa diambil dari link tersebut. Pastikan di Google Drive akses umum disetel ke 'Siapa saja yang memiliki link' dan link benar. Detail: $lastReason"
                    }
                }
                continue
            }

            # Static files
            if ($path -eq "/" -or $path -eq "") {
                $relPath = "index.html"
            } else {
                $relPath = $path.TrimStart("/").Replace("/", "\")
            }

            $fullPath = [System.IO.Path]::GetFullPath((Join-Path $RootDir $relPath))
            if (-not $fullPath.StartsWith($RootDir, [System.StringComparison]::OrdinalIgnoreCase)) {
                $response.StatusCode = 403
                $response.OutputStream.Close()
                continue
            }

            if (Test-Path -LiteralPath $fullPath -PathType Leaf) {
                $ext = [System.IO.Path]::GetExtension($fullPath).ToLowerInvariant()
                $contentType = if ($MimeTypes.ContainsKey($ext)) { $MimeTypes[$ext] } else { "application/octet-stream" }
                $bytes = [System.IO.File]::ReadAllBytes($fullPath)
                $response.StatusCode = 200
                $response.ContentType = $contentType
                $response.Headers.Add("Cache-Control", "no-cache")
                $response.ContentLength64 = $bytes.Length
                $response.OutputStream.Write($bytes, 0, $bytes.Length)
                $response.OutputStream.Close()
            } else {
                $response.StatusCode = 404
                $msg = [System.Text.Encoding]::UTF8.GetBytes("404 Not Found")
                $response.OutputStream.Write($msg, 0, $msg.Length)
                $response.OutputStream.Close()
            }
        } catch {
            try {
                Send-JsonResponse -Response $response -StatusCode 500 -Payload @{
                    ok    = $false
                    error = $_.Exception.Message
                }
            } catch {}
        }
    }
} finally {
    $listener.Stop()
    $listener.Close()
}
