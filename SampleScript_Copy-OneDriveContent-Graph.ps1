#Requires -Version 7.2
#Requires -Modules Microsoft.Graph.Authentication
<#
.DISCLAIMER
 The sample scripts are provided AS IS without warranty of any kind. 
    Microsoft further disclaims all implied warranties including, without limitation, 
    any implied warranties of merchantability or of fitness for a particular purpose. 
    The entire risk arising out of the use or performance of the sample scripts and documentation remains with you. 
    In no event shall Microsoft, its authors, or anyone else involved in the creation, 
    production, or delivery of the scripts be liable for any damages whatsoever 
    (including, without limitation, damages for loss of business profits, business interruption, 
    loss of business information, or other pecuniary loss) arising out of the use of or inability 
    to use the sample scripts or documentation, even if Microsoft has been advised of the possibility of such damages.
.SYNOPSIS
  Server-side copy of one OneDrive's content to another OneDrive in the SAME tenant,
  using the Microsoft Graph PowerShell SDK with Entra ID app-only (certificate) authentication.

.DESCRIPTION
  All copies are executed server-side by SharePoint Online (Graph driveItem: copy). No file
  content ever flows through the machine running the script.

  Modes
    Bulk   = first copy into an EMPTY target folder. The library is split into many parallel
             server-side copy jobs (largest items first; folders larger than -SplitFolderGB are
             split into their children). If the target already has content, the script falls
             back to Folder mode.
    Folder = same parallel copy, but top-level items that already exist in the target are skipped.
    File   = incremental (delta) run. Source and target are inventoried with Graph delta queries,
             compared by quickXorHash (size as fallback). Folders missing from the target are
             copied WHOLE in one job each (no per-file work); only new/changed files inside
             folders that already exist are copied one by one (changed files are replaced).

  Speed
    * Rows from a CSV run in parallel (-ParallelRows), each in its own PowerShell process.
    * Up to -MaxConcurrentJobs server-side copy jobs run at once per row.
    * Large folders are split so no single copy job becomes the bottleneck.
    * Copy-job status is polled quickly at first (1 s) and backs off to 15 s for long jobs.
    * No fixed delay between calls: pacing only kicks in after SharePoint signals throttling.

  Throttling protection (SharePoint Online / Microsoft Graph)
    * Every request is decorated with a User-Agent per Microsoft throttling guidance.
    * Adaptive request pacing: no delay by default; after a 429/503 a delay is added that
      doubles on each throttle and recovers gradually after successful calls.
    * Retry-After header honored on 429/503/504; exponential back-off with jitter otherwise.
    * Bounded concurrency for async copy jobs (MaxConcurrentJobs) and back-off polling of
      copy monitor URLs (which also honor Retry-After).
    * Server-side inventory via delta + $select (minimal calls, minimal payload).

.PARAMETER InputCsv
  CSV file for bulk runs (one OneDrive pair per row). Required columns: SourceUrl, TargetUrl.
  Optional columns: TargetSubFolder, Mode, SourceLibrary, TargetLibrary (blank = script default).
  Rows run in parallel (see -ParallelRows); a failure on one row is logged and other rows continue.
.PARAMETER SourceUrl
  (Single-pair run) OneDrive URL of the source, e.g. https://contoso-my.sharepoint.com/personal/jdoe1_contoso_com
.PARAMETER TargetUrl
  (Single-pair run) OneDrive URL of the target, e.g. https://contoso-my.sharepoint.com/personal/jdoe_contoso_com
.PARAMETER TargetSubFolder
  Optional folder path in the target library (e.g. "Copied from jdoe1"). Blank = library root.
.PARAMETER IgnoreVersionHistory
  Copy the latest version only. By default, version history is copied (includeAllVersionHistory).
.PARAMETER ReportOnly
  Inventory and log what WOULD be copied. Nothing is created or copied.

.PARAMETER ParallelRows
  Number of CSV rows (OneDrive pairs) copied at the same time, each in its own PowerShell
  process (default 4). Per-row console output is saved to a temp folder shown at start.
  Use 1 to process rows one after another in this window.
.PARAMETER MaxConcurrentJobs
  Server-side copy jobs running at once for each row (default 10, max 50).
.PARAMETER SplitFolderGB
  Folders larger than this (GB) are split into their children so they copy in parallel
  (default 5). 0 = never split.
.PARAMETER MaxSplitDepth
  How many folder levels deep splitting may go (default 3).
.PARAMETER RequestDelayMs
  Minimum delay between API calls in ms (default 0 = adaptive only).

.PARAMETER ConsoleOutput
  How much is shown on screen while the script runs (the CSV logs are always complete):
    Quiet    = row headers, the row result, warnings and errors only
    Normal   = (default) every step, scan counts, each item copied/failed, copy-job heartbeat
    Detailed = Normal plus every skipped item, folder check and pacing/retry detail

.EXAMPLE
  # Bulk run from CSV
  .\Copy-OneDriveContent-Graph.ps1 -InputCsv .\input.csv -Mode Bulk -ReportOnly

  input.csv:
    SourceUrl,TargetUrl,TargetSubFolder
    https://contoso-my.sharepoint.com/personal/jdoe1_contoso_com,https://contoso-my.sharepoint.com/personal/jdoe_contoso_com,Copied from jdoe1
    https://contoso-my.sharepoint.com/personal/asmith1_contoso_com,https://contoso-my.sharepoint.com/personal/asmith_contoso_com,

.EXAMPLE
  # Single pair
  .\Copy-OneDriveContent-Graph.ps1 `
     -SourceUrl https://contoso-my.sharepoint.com/personal/jdoe1_contoso_com `
     -TargetUrl https://contoso-my.sharepoint.com/personal/jdoe_contoso_com `
     -TargetSubFolder "Copied from jdoe1" -Mode Bulk -ReportOnly

.NOTES
  Entra ID app registration (app-only, certificate credential - no client secret):
    Microsoft Graph  > Application > Sites.ReadWrite.All   (or Sites.Selected + 'write' grant on both OneDrives)
    SharePoint       > Application > Sites.FullControl.All (or Sites.Selected + grant on both OneDrives)
  Grant admin consent. Upload the public key (.cer) to the app registration; the certificate
  with its private key must be in CurrentUser\My or LocalMachine\My on the machine running this.

  Graph copy limits: a single copy operation is limited to 30,000 driveItems. Splitting
  (-SplitFolderGB) keeps jobs small; lower it if a very large folder of small files fails.
  Copying version history (the default) is much slower than -IgnoreVersionHistory. Metadata and permissions are
  not retained by a copy; copied items inherit the target folder's permissions.

  Output: a detailed per-item log (LogPath) and a per-row summary (SummaryPath). Both are
  appended after every row, so a long bulk run keeps its results even if it is interrupted.

  Requires: PowerShell 7.2+, Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
#>
[CmdletBinding(DefaultParameterSetName = "Csv")]
param(
    # ----- Bulk (CSV) input -----
    [Parameter(Mandatory, ParameterSetName = "Csv")]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })] [string] $InputCsv,

    # ----- Single-pair input -----
    [Parameter(Mandatory, ParameterSetName = "Single")] [ValidatePattern('^https://')] [string] $SourceUrl,
    [Parameter(Mandatory, ParameterSetName = "Single")] [ValidatePattern('^https://')] [string] $TargetUrl,
    [Parameter(ParameterSetName = "Single")] [string] $TargetSubFolder = "",

    # ----- Defaults (a CSV row can override Mode / libraries) -----
    [string] $SourceLibrary   = "Documents",
    [string] $TargetLibrary   = "Documents",
    [ValidateSet("Folder", "File", "Bulk")] [string] $Mode = "Folder",
    [switch] $IgnoreVersionHistory,
    [switch] $ReportOnly,
    [ValidateRange(1, 16)]    [int] $ParallelRows       = 4,     # CSV rows copied at the same time
    [ValidateRange(1, 50)]    [int] $MaxConcurrentJobs  = 10,    # parallel async copy jobs (per row)
    [ValidateRange(0, 1000)]  [double] $SplitFolderGB   = 5,     # split folders bigger than this; 0 = off
    [ValidateRange(0, 10)]    [int] $MaxSplitDepth      = 3,
    [ValidateRange(0, 5000)]  [int] $RequestDelayMs     = 0,     # base pacing (0 = adaptive only)
    [ValidateRange(1, 20)]    [int] $MaxRetries         = 8,
    [ValidateRange(5, 1440)]  [int] $JobTimeoutMinutes  = 240,
    [ValidateSet("Quiet", "Normal", "Detailed")] [string] $ConsoleOutput = "Normal",
    [string] $LogPath     = ".\OD-Copy-$(Get-Date -Format yyyyMMdd-HHmmss).csv",
    [string] $SummaryPath = ".\OD-Copy-Summary-$(Get-Date -Format yyyyMMdd-HHmmss).csv",
    [Parameter(DontShow)] [int] $RowNumber = 0                   # internal: set for parallel row workers
)

#region ================= Tenant / App registration configuration =================
$TenantId         = "00000000-0000-0000-0000-000000000000"        # Entra ID tenant (directory) ID
$ClientId         = "00000000-0000-0000-0000-000000000000"        # App registration (client) ID
$CertThumbprint   = "0000000000000000000000000000000000000000"    # Certificate thumbprint
$SpoAdminUrl      = "https://contoso-admin.sharepoint.com"        # SharePoint Online Admin Center URL
$GraphEnvironment = "Global"                                      # Global | USGov (GCC High) | USGovDoD
$AppUserAgent     = "NONISV|Contoso|OneDriveCopy-Graph/2.0"       # Traffic decoration (throttling guidance)
#endregion =========================================================================

$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest
Import-Module Microsoft.Graph.Authentication
$ParamSetName = $PSCmdlet.ParameterSetName   # "Csv" or "Single"

#region ----------------------------- Environment ---------------------------------
$LoginHost = switch ($GraphEnvironment) {
    "Global"   { "https://login.microsoftonline.com" }
    "USGov"    { "https://login.microsoftonline.us" }
    "USGovDoD" { "https://login.microsoftonline.us" }
    default    { throw "Unsupported GraphEnvironment '$GraphEnvironment'" }
}
$SpoAdminUri = [uri]$SpoAdminUrl
if ($SpoAdminUri.Host -notmatch '^(?<tenant>[^.]+)-admin\.(?<suffix>.+)$') {
    throw "SpoAdminUrl must look like https://<tenant>-admin.sharepoint.com"
}
$SpoTenantName = $Matches.tenant
$SpoSuffix     = $Matches.suffix
$SpoRootUrl    = "https://$SpoTenantName.$SpoSuffix"
$SpoMyHost     = "$SpoTenantName-my.$SpoSuffix"

function Test-OneDriveUrl([string]$Url) {
    # True when the URL is a OneDrive (personal site) in THIS tenant.
    if ([string]::IsNullOrWhiteSpace($Url)) { return $false }
    $u = $null
    if (-not [uri]::TryCreate($Url.Trim(), [UriKind]::Absolute, [ref]$u)) { return $false }
    return ($u.Scheme -eq "https" -and $u.Host -eq $SpoMyHost -and $u.AbsolutePath -match '^/personal/[^/]+')
}
#endregion

#region ----------------------------- Input pairs ---------------------------------
function Get-CsvValue($Row, [string]$Name, [string]$Default = "") {
    $prop = $Row.PSObject.Properties[$Name]
    if ($prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) { return ([string]$prop.Value).Trim() }
    return $Default
}

function Get-CopyPairs {
    if ($ParamSetName -eq "Single") {
        return ,@([pscustomobject]@{
            Row = 1; SourceUrl = $SourceUrl.Trim(); TargetUrl = $TargetUrl.Trim(); TargetSubFolder = $TargetSubFolder.Trim().Trim('/')
            Mode = $Mode; SourceLibrary = $SourceLibrary; TargetLibrary = $TargetLibrary
        })
    }
    $rows = @(Import-Csv -LiteralPath $InputCsv)
    if ($rows.Count -eq 0) { throw "Input CSV '$InputCsv' has no rows." }
    $cols = $rows[0].PSObject.Properties.Name
    foreach ($req in "SourceUrl", "TargetUrl") {
        if ($cols -notcontains $req) { throw "Input CSV is missing required column '$req'. Found: $($cols -join ', ')" }
    }
    $pairs = [System.Collections.Generic.List[object]]::new()
    $n = 1                                       # header = line 1
    foreach ($r in $rows) {
        $n++
        $src = Get-CsvValue $r "SourceUrl"
        $tgt = Get-CsvValue $r "TargetUrl"
        if (-not $src -and -not $tgt) { continue }   # blank line
        $pairs.Add([pscustomobject]@{
            Row             = $n
            SourceUrl       = $src
            TargetUrl       = $tgt
            TargetSubFolder = (Get-CsvValue $r "TargetSubFolder").Trim('/')
            Mode            = Get-CsvValue $r "Mode" $Mode
            SourceLibrary   = Get-CsvValue $r "SourceLibrary" $SourceLibrary
            TargetLibrary   = Get-CsvValue $r "TargetLibrary" $TargetLibrary
        })
    }
    if ($RowNumber -gt 0) { foreach ($x in $pairs) { $x.Row = $RowNumber } }   # parallel worker keeps the parent's row number
    return ,$pairs.ToArray()
}

function Test-CopyPair($Pair) {
    # Returns $null when valid, otherwise the reason the row is rejected.
    if (-not (Test-OneDriveUrl $Pair.SourceUrl)) { return "SourceUrl is not a OneDrive URL in this tenant (expected https://$SpoMyHost/personal/...)" }
    if (-not (Test-OneDriveUrl $Pair.TargetUrl)) { return "TargetUrl is not a OneDrive URL in this tenant (expected https://$SpoMyHost/personal/...)" }
    if ($Pair.SourceUrl.TrimEnd('/') -eq $Pair.TargetUrl.TrimEnd('/') -and $Pair.SourceLibrary -eq $Pair.TargetLibrary) {
        return "SourceUrl and TargetUrl are the same OneDrive/library"
    }
    if ($Pair.Mode -notin "Folder", "File", "Bulk") { return "Invalid Mode '$($Pair.Mode)' (use Folder, File or Bulk)" }
    if ($Pair.TargetSubFolder -match '[\\:*?"<>|]') { return "TargetSubFolder contains characters not allowed in OneDrive: $($Pair.TargetSubFolder)" }
    return $null
}
#endregion

#region ----------------------------- Console output -----------------------------
# Timestamped, colour-coded progress on screen. Written with Write-Host, so it never mixes
# into function return values. -ConsoleOutput controls how much is shown.
$script:RunStarted = [datetime]::Now
$script:ConsoleLevel = @{ Quiet = 0; Normal = 1; Detailed = 2 }[$ConsoleOutput]

function Format-Bytes([double]$Bytes) {
    if ($Bytes -ge 1TB) { return "{0:N2} TB" -f ($Bytes / 1TB) }
    if ($Bytes -ge 1GB) { return "{0:N2} GB" -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return "{0:N1} MB" -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return "{0:N0} KB" -f ($Bytes / 1KB) }
    return "{0:N0} B" -f $Bytes
}

function Format-Elapsed([timespan]$Span) {
    if ($Span.TotalHours -ge 1) { return "{0}h {1:00}m {2:00}s" -f [int][math]::Floor($Span.TotalHours), $Span.Minutes, $Span.Seconds }
    if ($Span.TotalMinutes -ge 1) { return "{0}m {1:00}s" -f $Span.Minutes, $Span.Seconds }
    return "{0}s" -f [int]$Span.TotalSeconds
}

function Write-Step {
    # Level: Header | Step | Info | Success | Warn | Error | Detail
    param([Parameter(Mandatory)][string]$Message, [string]$Level = "Step")
    $min = switch ($Level) { "Header" { 0 } "Warn" { 0 } "Error" { 0 } "Detail" { 2 } default { 1 } }
    if ($script:ConsoleLevel -lt $min) { return }
    $style = switch ($Level) {
        "Header"  { @{ Tag = "====";  Color = "Cyan" } }
        "Step"    { @{ Tag = "STEP";  Color = "White" } }
        "Info"    { @{ Tag = "    ";  Color = "Gray" } }
        "Success" { @{ Tag = " OK ";  Color = "Green" } }
        "Warn"    { @{ Tag = "WARN";  Color = "Yellow" } }
        "Error"   { @{ Tag = "FAIL";  Color = "Red" } }
        "Detail"  { @{ Tag = "  ..";  Color = "DarkGray" } }
        default   { @{ Tag = "    ";  Color = "Gray" } }
    }
    Write-Host ("[{0:HH:mm:ss}] [{1}] {2}" -f (Get-Date), $style.Tag, $Message) -ForegroundColor $style.Color
}
#endregion

#region ----------------------------- Logging -------------------------------------
# Entries are buffered per row and appended to the CSV after each row (crash-safe for long runs).
$log = [System.Collections.Generic.List[object]]::new()
$script:CurrentPair = $null
function Write-Log([string]$Path, [string]$Status, [string]$Detail = "") {
    $p = $script:CurrentPair
    $log.Add([pscustomobject]@{
        Time      = Get-Date
        Row       = if ($p) { $p.Row } else { "" }
        SourceUrl = if ($p) { $p.SourceUrl } else { "" }
        TargetUrl = if ($p) { $p.TargetUrl } else { "" }
        Path      = $Path
        Status    = $Status
        Detail    = $Detail
    })
    Write-Verbose "[Row $(if ($p) { $p.Row })] $Status  $Path  $Detail"

    # Echo item results to the screen (RowError is reported by the main loop itself)
    $text = "$Status  $Path$(if ($Detail) { "  ($Detail)" })"
    switch ($Status) {
        { $_ -in "Copied", "Overwritten", "FolderCreated" }        { Write-Step $text "Success" }
        { $_ -in "Error", "FolderError", "Timeout" }               { Write-Step $text "Error" }
        "Warning"                                                  { Write-Step $text "Warn" }
        { $_ -in "WouldCopy", "WouldCreateFolder", "Submitted" }   { Write-Step $text "Info" }
        { $_ -in "Skipped", "SkippedExists", "FolderOK" }          { Write-Step $text "Detail" }
    }
}

function Save-PairResults($Pair, [datetime]$Started, [string]$FatalError = "") {
    $entries = @($log)
    $count = { param([string[]]$s) @($entries | Where-Object { $_.Status -in $s }).Count }
    $errors = & $count "Error", "FolderError", "Timeout", "RowError"
    $result = if ($FatalError) { "Failed" } elseif ($errors) { "CompletedWithErrors" } elseif ($ReportOnly) { "ReportOnly" } else { "Completed" }
    $summary = [pscustomobject]@{
        Row             = $Pair.Row
        SourceUrl       = $Pair.SourceUrl
        TargetUrl       = $Pair.TargetUrl
        TargetSubFolder = $Pair.TargetSubFolder
        Mode            = $Pair.Mode
        Result          = $result
        Copied          = & $count "Copied", "Overwritten"
        WouldCopy       = & $count "WouldCopy"
        Skipped         = & $count "Skipped", "SkippedExists"
        Errors          = $errors
        Minutes         = [math]::Round(([datetime]::Now - $Started).TotalMinutes, 1)
        Detail          = $FatalError
    }
    if ($entries.Count) { $entries | Export-Csv -LiteralPath $LogPath -NoTypeInformation -Encoding UTF8 -Append }
    $summary | Export-Csv -LiteralPath $SummaryPath -NoTypeInformation -Encoding UTF8 -Append
    $log.Clear()
    return $summary
}
#endregion

#region ----------------------- Throttling-aware request layer ---------------------
$script:BaseDelayMs    = $RequestDelayMs
$script:CurrentDelayMs = $RequestDelayMs
$script:NextAllowedUtc = [datetime]::UtcNow
$script:ThrottleEvents = 0

function Wait-Pace {
    # Global pacing gate: guarantees a minimum gap between calls and enforces Retry-After windows.
    $wait = ($script:NextAllowedUtc - [datetime]::UtcNow).TotalMilliseconds
    if ($wait -gt 0) { Start-Sleep -Milliseconds ([int][math]::Ceiling($wait)) }
    $script:NextAllowedUtc = [datetime]::UtcNow.AddMilliseconds($script:CurrentDelayMs)
}

function Register-Success {
    # Recover gradually toward the base pace after throttling.
    if ($script:CurrentDelayMs -gt $script:BaseDelayMs) {
        $script:CurrentDelayMs = [math]::Max($script:BaseDelayMs, [int]($script:CurrentDelayMs * 0.9))
    }
}

function Register-Throttle([int]$Seconds) {
    $script:ThrottleEvents++
    $script:CurrentDelayMs = [math]::Min(10000, [math]::Max(500, $script:CurrentDelayMs * 2))
    $resume = [datetime]::UtcNow.AddSeconds($Seconds)
    if ($resume -gt $script:NextAllowedUtc) { $script:NextAllowedUtc = $resume }
}

function Get-StatusCode($ErrorRecord) {
    $resp = $ErrorRecord.Exception.PSObject.Properties['Response']
    if ($resp -and $resp.Value) { try { return [int]$resp.Value.StatusCode } catch {} }
    if ($ErrorRecord.Exception.Message -match '\b(429|503|504|404|409)\b') { return [int]$Matches[1] }
    return 0
}

function Get-RetryAfterSeconds($ErrorRecord, [int]$Attempt) {
    $seconds = 0
    try {
        $resp = $ErrorRecord.Exception.Response
        if ($resp.Headers.RetryAfter.Delta) { $seconds = [int][math]::Ceiling($resp.Headers.RetryAfter.Delta.TotalSeconds) }
        elseif ($resp.Headers.RetryAfter.Date) { $seconds = [int][math]::Ceiling(($resp.Headers.RetryAfter.Date - [datetimeoffset]::UtcNow).TotalSeconds) }
    } catch {}
    if ($seconds -le 0) {
        # Exponential back-off with jitter when the service does not send Retry-After
        $seconds = [int][math]::Min(300, [math]::Pow(2, $Attempt)) + (Get-Random -Minimum 0 -Maximum 4)
    }
    return [math]::Max(1, $seconds)
}

function Invoke-Graph {
    [CmdletBinding()]
    param(
        [string] $Method = "GET",
        [Parameter(Mandatory)] [string] $Uri,
        $Body,
        [switch] $ReturnHeaders
    )
    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        Wait-Pace
        try {
            $p = @{
                Method      = $Method
                Uri         = $Uri
                Headers     = @{ "User-Agent" = $AppUserAgent }
                OutputType  = "PSObject"
                ErrorAction = "Stop"
            }
            if ($null -ne $Body) {
                $p.Body        = ($Body | ConvertTo-Json -Depth 10 -Compress)
                $p.ContentType = "application/json"
            }
            if ($ReturnHeaders) { $p.ResponseHeadersVariable = "respHeaders"; $p.StatusCodeVariable = "respCode" }

            $result = Invoke-MgGraphRequest @p
            Register-Success
            if ($ReturnHeaders) { return [pscustomobject]@{ Body = $result; Headers = $respHeaders; StatusCode = $respCode } }
            return $result
        }
        catch {
            $code = Get-StatusCode $_
            $transient = ($code -in 429, 503, 504) -or ($code -eq 0 -and $attempt -lt 3)
            if (-not $transient -or $attempt -eq $MaxRetries) { throw }
            $wait = Get-RetryAfterSeconds $_ $attempt
            Register-Throttle $wait
            Write-Step "Throttled/transient response ($code) - pausing $wait s before retry $attempt/$MaxRetries (pace now $($script:CurrentDelayMs) ms between calls)" "Warn"
            Write-Step "$Method $Uri" "Detail"
        }
    }
}

function Get-GraphPaged([string]$Uri) {
    $next = $Uri
    while ($next) {
        $page = Invoke-Graph -Uri $next
        foreach ($v in $page.value) { $v }
        $next = if ($page.PSObject.Properties['@odata.nextLink']) { $page.'@odata.nextLink' } else { $null }
    }
}

function Get-HeaderValue($Headers, [string]$Name) {
    if (-not $Headers) { return $null }
    foreach ($k in $Headers.Keys) { if ($k -eq $Name) { return @($Headers[$k])[0] } }
    return $null
}
#endregion

#region ------------------- SharePoint REST (app-only, certificate) -----------------
function Get-AppCertificate {
    $cert = Get-Item "Cert:\CurrentUser\My\$CertThumbprint" -ErrorAction SilentlyContinue
    if (-not $cert) { $cert = Get-Item "Cert:\LocalMachine\My\$CertThumbprint" -ErrorAction SilentlyContinue }
    if (-not $cert)               { throw "Certificate $CertThumbprint not found in CurrentUser\My or LocalMachine\My." }
    if (-not $cert.HasPrivateKey) { throw "Certificate $CertThumbprint has no private key." }
    return $cert
}

$script:SpoTokens = @{}
function Get-SpoAppOnlyToken([string]$ResourceHost) {
    # SharePoint REST requires certificate-based app-only tokens (client secrets are not accepted).
    $cached = $script:SpoTokens[$ResourceHost]
    if ($cached -and $cached.Expires -gt [datetime]::UtcNow.AddMinutes(5)) { return $cached.Token }

    $cert   = Get-AppCertificate
    $b64url = { param([byte[]]$b) [Convert]::ToBase64String($b).TrimEnd('=').Replace('+', '-').Replace('/', '_') }
    $now    = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $tokenEndpoint = "$LoginHost/$TenantId/oauth2/v2.0/token"

    $header  = @{ alg = "RS256"; typ = "JWT"; x5t = (& $b64url $cert.GetCertHash()) } | ConvertTo-Json -Compress
    $payload = @{ aud = $tokenEndpoint; iss = $ClientId; sub = $ClientId; jti = [guid]::NewGuid().ToString(); nbf = $now; exp = $now + 600 } | ConvertTo-Json -Compress
    $unsigned = (& $b64url ([Text.Encoding]::UTF8.GetBytes($header))) + "." + (& $b64url ([Text.Encoding]::UTF8.GetBytes($payload)))
    $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
    $sig = $rsa.SignData([Text.Encoding]::UTF8.GetBytes($unsigned),
                         [Security.Cryptography.HashAlgorithmName]::SHA256,
                         [Security.Cryptography.RSASignaturePadding]::Pkcs1)

    $resp = Invoke-RestMethod -Method Post -Uri $tokenEndpoint -ContentType "application/x-www-form-urlencoded" -Body @{
        client_id             = $ClientId
        scope                 = "https://$ResourceHost/.default"
        grant_type            = "client_credentials"
        client_assertion_type = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"
        client_assertion      = "$unsigned." + (& $b64url $sig)
    }
    $script:SpoTokens[$ResourceHost] = @{ Token = $resp.access_token; Expires = [datetime]::UtcNow.AddSeconds([int]$resp.expires_in) }
    return $resp.access_token
}

function Invoke-SpoRest([string]$Url) {
    $resourceHost = ([uri]$Url).Host
    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        Wait-Pace
        try {
            $r = Invoke-RestMethod -Method Get -Uri $Url -Headers @{
                Authorization = "Bearer $(Get-SpoAppOnlyToken $resourceHost)"
                Accept        = "application/json;odata=nometadata"
                "User-Agent"  = $AppUserAgent
            }
            Register-Success
            return $r
        }
        catch {
            $code = Get-StatusCode $_
            if ($code -notin 429, 503 -or $attempt -eq $MaxRetries) { throw }
            $wait = Get-RetryAfterSeconds $_ $attempt
            Register-Throttle $wait
            Write-Warning "SharePoint throttled ($code) - backing off $wait s"
        }
    }
}
#endregion

#region ------------------------------ Drive helpers ------------------------------
function ConvertTo-GraphPath([string]$RelPath) {
    (($RelPath.Trim('/') -split '/') | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/'
}

function Resolve-OneDriveLibrary([string]$Url, [string]$LibraryName) {
    $u    = [uri]$Url
    $path = $u.AbsolutePath.TrimEnd('/')
    try {
        $site = Invoke-Graph -Uri "v1.0/sites/$($u.Host):$($path)?`$select=id,webUrl"
    }
    catch {
        throw "OneDrive not found at $Url. Check the URL in the CSV, that the user's OneDrive is provisioned, and that the app has access to it. ($($_.Exception.Message))"
    }

    # Make sure Graph resolved the exact OneDrive that was asked for (not a parent or different site)
    $want = [uri]::UnescapeDataString($Url.TrimEnd('/'))
    $got  = [uri]::UnescapeDataString(([string]$site.webUrl).TrimEnd('/'))
    if ($got -ne $want) {
        throw "URL $Url resolved to a different site ($($site.webUrl)). Check the OneDrive URL in the CSV."
    }

    # A OneDrive's 'Documents' library is the site's default drive. Ask for it directly so the
    # lookup does not depend on the library's display name or the OneDrive's language.
    $drive = $null
    if ([string]::IsNullOrWhiteSpace($LibraryName) -or $LibraryName -eq "Documents") {
        try { $drive = Invoke-Graph -Uri "v1.0/sites/$($site.id)/drive?`$select=id,name,webUrl,quota" } catch { $drive = $null }
    }

    # Any other library (or if the default drive could not be read): match by name or URL segment
    if (-not $drive) {
        $drives = @(Get-GraphPaged "v1.0/sites/$($site.id)/drives?`$select=id,name,webUrl,quota")
        $drive  = $drives | Where-Object {
                      $_.name -eq $LibraryName -or
                      [uri]::UnescapeDataString(([uri]$_.webUrl).AbsolutePath.TrimEnd('/').Split('/')[-1]) -eq $LibraryName
                  } | Select-Object -First 1
        if (-not $drive) {
            $names = ($drives | ForEach-Object { $_.name }) -join ", "
            if (-not $names) { $names = "(none - check that the app has been granted access to this OneDrive)" }
            throw "Library '$LibraryName' not found on $($site.webUrl). Libraries the app can see: $names"
        }
    }

    $root = Invoke-Graph -Uri "v1.0/drives/$($drive.id)/root?`$select=id"
    $q = $drive.quota
    $quotaText = if ($q -and $q.PSObject.Properties['used']) { "$(Format-Bytes $q.used) used of $(Format-Bytes $q.total)" } else { "quota not reported" }
    Write-Step "Found library '$($drive.name)' on $($site.webUrl) ($quotaText)" "Success"
    [pscustomobject]@{ Url = $Url; SiteId = $site.id; DriveId = $drive.id; RootId = $root.id; Quota = $drive.quota }
}

function Get-ItemByPath([string]$DriveId, [string]$RelPath) {
    try { Invoke-Graph -Uri "v1.0/drives/$DriveId/root:/$(ConvertTo-GraphPath $RelPath)?`$select=id,name,folder,file,size" }
    catch { if ((Get-StatusCode $_) -eq 404) { return $null } else { throw } }
}

$script:FolderCache = @{}   # target-relative path (lower) -> folder item id (reset per row)
function Confirm-TargetFolder([string]$RelPath) {
    # Returns the target folder id, creating missing segments (no-op in ReportOnly).
    $RelPath = $RelPath.Trim('/')
    if (-not $RelPath) { return $Tgt.RootId }
    $key = $RelPath.ToLowerInvariant()
    if ($script:FolderCache.ContainsKey($key)) { return $script:FolderCache[$key] }

    $idx      = $RelPath.LastIndexOf('/')
    $parent   = if ($idx -ge 0) { $RelPath.Substring(0, $idx) } else { "" }
    $name     = $RelPath.Substring($idx + 1)
    $parentId = Confirm-TargetFolder $parent
    if ($ReportOnly -or -not $parentId) {
        $existing = Get-ItemByPath $Tgt.DriveId $RelPath
        $id = if ($existing) { $existing.id } else { $null }
        $script:FolderCache[$key] = $id
        return $id
    }
    try {
        $f = Invoke-Graph -Method POST -Uri "v1.0/drives/$($Tgt.DriveId)/items/$parentId/children" -Body @{
            name = $name; folder = @{}; "@microsoft.graph.conflictBehavior" = "fail"
        }
        $id = $f.id
    }
    catch {
        if ((Get-StatusCode $_) -ne 409) { throw }
        $id = (Get-ItemByPath $Tgt.DriveId $RelPath).id     # already exists
    }
    $script:FolderCache[$key] = $id
    return $id
}

function Get-DriveInventory($Drive) {
    # One paged delta call returns the whole tree; paths are rebuilt from parent ids.
    $byId = @{}
    $scanned = 0
    $scanStart = [datetime]::Now
    foreach ($it in Get-GraphPaged "v1.0/drives/$($Drive.DriveId)/root/delta?`$select=id,name,size,file,folder,parentReference,deleted") {
        if ($it.PSObject.Properties['deleted'] -and $it.deleted) { continue }
        if ($it.id -eq $Drive.RootId) { continue }
        $byId[$it.id] = $it
        $scanned++
        if ($scanned % 500 -eq 0) {
            Write-Progress -Id 2 -ParentId 1 -Activity "Scanning $($Drive.Url)" -Status "$scanned items read"
            if ($scanned % 5000 -eq 0) { Write-Step "  ...$scanned items read so far" "Info" }
        }
    }
    Write-Progress -Id 2 -Activity "Scanning" -Completed
    $pathOf = @{ $Drive.RootId = "" }
    $resolve = {
        param($id)
        if ($pathOf.ContainsKey($id)) { return $pathOf[$id] }
        $node = $byId[$id]
        if (-not $node) { return $null }                       # orphan / outside tree
        $parentPath = & $resolve $node.parentReference.id
        if ($null -eq $parentPath) { return $null }
        $p = if ($parentPath) { "$parentPath/$($node.name)" } else { $node.name }
        $pathOf[$id] = $p
        return $p
    }
    $script:ScanFolders = 0; $script:ScanFiles = 0; $script:ScanBytes = [int64]0
    foreach ($id in @($byId.Keys)) {
        $it   = $byId[$id]
        $path = & $resolve $id
        if ($null -eq $path) { continue }
        $isFolder = [bool]($it.PSObject.Properties['folder'] -and $it.folder)
        $hash = $null
        if (-not $isFolder -and $it.PSObject.Properties['file'] -and $it.file -and
            $it.file.PSObject.Properties['hashes'] -and $it.file.hashes.PSObject.Properties['quickXorHash']) {
            $hash = $it.file.hashes.quickXorHash
        }
        $cut = $path.LastIndexOf('/')
        if ($isFolder) { $script:ScanFolders++ } else { $script:ScanFiles++; $script:ScanBytes += [int64]$it.size }
        [pscustomobject]@{ Id = $id; Path = $path; ParentPath = $(if ($cut -ge 0) { $path.Substring(0, $cut) } else { "" })
                           IsFolder = $isFolder; Size = [int64]$it.size; Hash = $hash }
    }
    Write-Step ("Scan complete: {0:N0} folders, {1:N0} files, {2} ({3})" -f $script:ScanFolders, $script:ScanFiles, (Format-Bytes $script:ScanBytes), (Format-Elapsed ([datetime]::Now - $scanStart))) "Success"
}
#endregion

#region ----------------------- Async copy job pool --------------------------------
$jobs = [System.Collections.Generic.List[object]]::new()
$script:JobStats = @{ Submitted = 0; Done = 0; Failed = 0 }
$script:LastHeartbeat = [datetime]::MinValue
$HeartbeatSeconds = 30

function Start-CopyJob([string]$SourceItemId, [string]$DestParentId, [string]$DestPath,
                       [string]$Conflict = "fail", [switch]$ChildrenOnly, [string]$SuccessStatus = "Copied", [string]$Detail = "") {
    $body = @{
        parentReference          = @{ driveId = $Tgt.DriveId; id = $DestParentId }
        includeAllVersionHistory = (-not $IgnoreVersionHistory.IsPresent)
    }
    if ($ChildrenOnly) { $body.childrenOnly = $true }
    try {
        $r = Invoke-Graph -Method POST -ReturnHeaders -Body $body `
             -Uri "v1.0/drives/$($Src.DriveId)/items/$SourceItemId/copy?@microsoft.graph.conflictBehavior=$Conflict"
        $monitor = Get-HeaderValue $r.Headers "Location"
        if (-not $monitor) { throw "Copy accepted but no monitor URL was returned." }
        $jobs.Add([pscustomobject]@{
            Path = $DestPath; Monitor = $monitor; Started = [datetime]::UtcNow
            NextPoll = [datetime]::UtcNow.AddSeconds(1); Interval = 1
            SuccessStatus = $SuccessStatus; Detail = $Detail; Percent = 0
        })
        $script:JobStats.Submitted++
        Write-Step "Copy job submitted: $DestPath$(if ($Detail) { " ($Detail)" }) - $($jobs.Count) running" "Detail"
    }
    catch { Write-Log $DestPath "Error" $_.Exception.Message }
}

function Get-CopyMonitorStatus([string]$Monitor) {
    # Monitor URLs are pre-authorized; no token is sent. Redirect (303) = completed.
    # Not routed through the Graph pacing gate: monitors have their own Retry-After handling.
    $r = Invoke-WebRequest -Uri $Monitor -Method Get -MaximumRedirection 0 -SkipHttpErrorCheck `
                           -Headers @{ "User-Agent" = $AppUserAgent } -ErrorAction Stop
    $code = [int]$r.StatusCode
    if ($code -in 301, 302, 303) { return [pscustomobject]@{ status = "completed"; retryAfter = 0 } }
    if ($code -in 429, 503) {
        $ra = 0; [void][int]::TryParse((@($r.Headers['Retry-After'])[0]), [ref]$ra)
        return [pscustomobject]@{ status = "throttled"; retryAfter = [math]::Max(5, $ra) }
    }
    if ($code -ge 400) { return [pscustomobject]@{ status = "monitorError"; retryAfter = 0; detail = "HTTP $code" } }
    $json = $r.Content | ConvertFrom-Json
    $json | Add-Member -NotePropertyName retryAfter -NotePropertyValue 0 -Force
    return $json
}

function Wait-CopyJobs([int]$MaxActive) {
    # Blocks until fewer than $MaxActive jobs are running (use 1 to drain everything).
    while ($jobs.Count -ge $MaxActive -and $jobs.Count -gt 0) {
        $progressed = $false
        foreach ($j in @($jobs)) {
            if ([datetime]::UtcNow -lt $j.NextPoll) { continue }
            try { $s = Get-CopyMonitorStatus $j.Monitor }
            catch { $s = [pscustomobject]@{ status = "monitorError"; retryAfter = 0; detail = $_.Exception.Message } }

            switch ($s.status) {
                "completed" {
                    $script:JobStats.Done++
                    Write-Log $j.Path $j.SuccessStatus "$($j.Detail)$(if ($j.Detail) { ', ' })took $(Format-Elapsed ([datetime]::UtcNow - $j.Started))"
                    [void]$jobs.Remove($j); $progressed = $true
                }
                "failed" {
                    $msg = if ($s.PSObject.Properties['error'] -and $s.error) {
                        $d = if ($s.error.PSObject.Properties['details'] -and $s.error.details) { ($s.error.details | ForEach-Object { $_.code } | Sort-Object -Unique) -join ',' } else { "" }
                        "$($s.error.code) $($s.error.message) $d".Trim()
                    } else { "Copy job failed" }
                    $script:JobStats.Failed++
                    Write-Log $j.Path "Error" $msg
                    [void]$jobs.Remove($j); $progressed = $true
                }
                "throttled" {
                    Register-Throttle $s.retryAfter
                    $j.NextPoll = [datetime]::UtcNow.AddSeconds($s.retryAfter)
                }
                default {
                    if ($s.PSObject.Properties['percentageComplete'] -and $null -ne $s.percentageComplete) { $j.Percent = [double]$s.percentageComplete }
                    if (([datetime]::UtcNow - $j.Started).TotalMinutes -gt $JobTimeoutMinutes) {
                        $script:JobStats.Failed++
                        Write-Log $j.Path "Timeout" "Job still running server-side after $JobTimeoutMinutes min; verify later"
                        [void]$jobs.Remove($j); $progressed = $true
                        continue
                    }
                    # Back-off polling: 1s -> 1.5s -> 2.3s ... capped at 15s
                    $j.Interval = [math]::Min(15, $j.Interval * 1.5)
                    $j.NextPoll = [datetime]::UtcNow.AddSeconds($j.Interval)
                }
            }
        }
        Show-JobHeartbeat
        if (-not $progressed -and $jobs.Count) {
            # Sleep only until the next job is due for a status check (100 ms - 1 s)
            $nextDue = ($jobs | Sort-Object NextPoll | Select-Object -First 1).NextPoll
            $ms = [int][math]::Min(1000, [math]::Max(100, ($nextDue - [datetime]::UtcNow).TotalMilliseconds))
            Start-Sleep -Milliseconds $ms
        }
    }
}

function Show-JobHeartbeat([switch]$Force) {
    # Progress bar for in-flight server-side copies + a periodic status line on screen.
    if ($jobs.Count -eq 0) { Write-Progress -Id 2 -Activity "Server-side copy jobs" -Completed; return }
    $pctSum = 0.0; foreach ($jb in $jobs) { $pctSum += [double]$jb.Percent }
    $avg = [math]::Round($pctSum / [math]::Max(1, $jobs.Count), 0)
    $oldest = ($jobs | Sort-Object Started | Select-Object -First 1)
    Write-Progress -Id 2 -ParentId 1 -Activity "Server-side copy jobs" `
        -Status ("{0} running | done {1} | failed {2} | oldest: {3} ({4})" -f $jobs.Count, $script:JobStats.Done, $script:JobStats.Failed, $oldest.Path, (Format-Elapsed ([datetime]::UtcNow - $oldest.Started))) `
        -PercentComplete ([math]::Min(100, [math]::Max(0, $avg)))
    if ($Force -or ([datetime]::Now - $script:LastHeartbeat).TotalSeconds -ge $HeartbeatSeconds) {
        $script:LastHeartbeat = [datetime]::Now
        $list = ($jobs | ForEach-Object { "{0} ({1}%)" -f $_.Path, [int]$_.Percent }) -join "; "
        Write-Step ("Waiting on {0} copy job(s) | done {1}, failed {2} of {3} submitted | {4}" -f $jobs.Count, $script:JobStats.Done, $script:JobStats.Failed, $script:JobStats.Submitted, $list) "Info"
    }
}
#endregion

#region ----------------------- Parallel split copy -------------------------------
function New-WorkItem([string]$SrcId, [int64]$Size, [bool]$IsFolder, [string]$TgtParentId, [string]$DestPath,
                      [int]$Depth = 0, [string]$Conflict = "fail", [string]$SuccessStatus = "Copied") {
    [pscustomobject]@{ SrcId = $SrcId; Size = $Size; IsFolder = $IsFolder; TgtParentId = $TgtParentId
                       DestPath = $DestPath.Trim('/'); Depth = $Depth; Conflict = $Conflict; SuccessStatus = $SuccessStatus }
}

function Invoke-SplitCopy([object[]]$WorkItems) {
    # Submits server-side copy jobs, largest first, keeping $MaxConcurrentJobs running.
    # Folders bigger than $SplitFolderGB are created in the target and their children are
    # queued instead, so one huge folder does not become a single slow job.
    $splitBytes = [int64]($SplitFolderGB * 1GB)
    $queue = [System.Collections.Generic.Queue[object]]::new()
    foreach ($w in ($WorkItems | Sort-Object Size -Descending)) { $queue.Enqueue($w) }
    while ($queue.Count -gt 0) {
        $w = $queue.Dequeue()
        $canSplit = $w.IsFolder -and $splitBytes -gt 0 -and $w.Size -gt $splitBytes -and $w.Depth -lt $MaxSplitDepth
        if ($canSplit -and -not $ReportOnly) {
            try {
                $children = @(Get-GraphPaged "v1.0/drives/$($Src.DriveId)/items/$($w.SrcId)/children?`$select=id,name,folder,file,size&`$top=999")
                if ($children.Count -gt 1) {
                    $folderId = Confirm-TargetFolder $w.DestPath
                    Write-Step ("Splitting large folder /{0} ({1}) into {2} parallel copy jobs" -f $w.DestPath, (Format-Bytes $w.Size), $children.Count) "Info"
                    $kids = foreach ($c in $children) {
                        New-WorkItem $c.id ([int64]$c.size) ([bool]($c.PSObject.Properties['folder'] -and $c.folder)) $folderId `
                                     "$($w.DestPath)/$($c.name)" ($w.Depth + 1) $w.Conflict $w.SuccessStatus
                    }
                    # Re-queue: new children (largest first) ahead of the remaining smaller items
                    $rest = @($queue.ToArray()); $queue.Clear()
                    foreach ($k in ($kids | Sort-Object Size -Descending)) { $queue.Enqueue($k) }
                    foreach ($r in $rest) { $queue.Enqueue($r) }
                    continue
                }
            }
            catch { Write-Log "/$($w.DestPath)" "Error" "Could not split folder: $($_.Exception.Message)"; continue }
        }
        $detail = "$(Format-Bytes $w.Size)$(if ($w.IsFolder) { ', whole folder' })"
        if ($ReportOnly) { Write-Log "/$($w.DestPath)" "WouldCopy" $detail; continue }
        Wait-CopyJobs -MaxActive $MaxConcurrentJobs
        Start-CopyJob -SourceItemId $w.SrcId -DestParentId $w.TgtParentId -DestPath "/$($w.DestPath)" `
                      -Conflict $w.Conflict -SuccessStatus $w.SuccessStatus -Detail $detail
    }
}
#endregion

#region =============================== MAIN ======================================
function Invoke-PairCopy($Pair) {
    # Copies ONE source OneDrive to ONE target. All state is reset per row.
    $script:FolderCache = @{}
    $jobs.Clear()
    $script:JobStats = @{ Submitted = 0; Done = 0; Failed = 0 }
    $script:LastHeartbeat = [datetime]::Now
    $pairMode = $Pair.Mode

    try {
        Write-Step "Resolving source library '$($Pair.SourceLibrary)'..."
        $script:Src = Resolve-OneDriveLibrary $Pair.SourceUrl $Pair.SourceLibrary
        Write-Step "Resolving target library '$($Pair.TargetLibrary)'..."
        $script:Tgt = Resolve-OneDriveLibrary $Pair.TargetUrl $Pair.TargetLibrary
        $TgtSub = $Pair.TargetSubFolder
        Write-Step "Running pre-flight checks (target lock state, storage quota)..."

        # ---------- Pre-flight: SharePoint REST (app-only) + Graph quota ----------
        try {
            $siteInfo = Invoke-SpoRest "$($Pair.TargetUrl.TrimEnd('/'))/_api/site?`$select=ReadOnly"
            if ($siteInfo.ReadOnly) { throw "Target OneDrive is read-only/locked. Unlock it in the SharePoint admin center ($SpoAdminUrl) before copying." }
            Write-Step "Target OneDrive is writable" "Success"
        }
        catch { if ($_.Exception.Message -like "Target OneDrive is read-only*") { throw } else { Write-Step "SharePoint pre-flight check skipped: $($_.Exception.Message)" "Warn" } }

        try {
            if ([int64]$Tgt.Quota.remaining -lt [int64]$Src.Quota.used) {
                $msg = "Target remaining quota ({0:N1} GB) is less than source used ({1:N1} GB)." -f ($Tgt.Quota.remaining / 1GB), ($Src.Quota.used / 1GB)
                Write-Log "/" "Warning" $msg
            }
            else { Write-Step ("Target has enough space: {0} free, source uses {1}" -f (Format-Bytes $Tgt.Quota.remaining), (Format-Bytes $Src.Quota.used)) "Success" }
        } catch { Write-Verbose "Quota check skipped: $($_.Exception.Message)" }

        # ---------- Ensure target subfolder ----------
        if ($TgtSub) { Write-Step "$(if ($ReportOnly) { 'Checking' } else { 'Preparing' }) target folder '$TgtSub'..." }
        $tgtRootId = if ($TgtSub) { Confirm-TargetFolder $TgtSub } else { $Tgt.RootId }
        if (-not $tgtRootId -and -not $ReportOnly) { throw "Unable to create/resolve target folder '$TgtSub'." }
        $destPrefix = if ($TgtSub) { "$TgtSub/" } else { "" }
        if ($TgtSub) { Write-Step "Target folder '$TgtSub' $(if ($tgtRootId) { 'is ready' } else { 'does not exist yet (would be created)' })" "Success" }
        Write-Step "Copy mode: $pairMode$(if ($ReportOnly) { ' (REPORT ONLY - nothing will be copied)' })$(if ($IgnoreVersionHistory) { ', latest version only' } else { ', with version history' })"

        # ---------- Bulk: parallel copy into an EMPTY target ----------
        if ($pairMode -eq "Bulk") {
            Write-Step "Checking that the target folder is empty..."
            $tgtHasContent = $false
            if ($tgtRootId) {
                $probe = Invoke-Graph -Uri "v1.0/drives/$($Tgt.DriveId)/items/$tgtRootId/children?`$select=id&`$top=1"
                $tgtHasContent = @($probe.value).Count -gt 0
            }
            if ($tgtHasContent) {
                Write-Step "Target folder is not empty - switching to Folder mode (existing top-level items are skipped)" "Warn"
                $pairMode = "Folder"
            }
        }

        # ---------- Bulk / Folder: parallel jobs per top-level item, large folders split ----------
        if ($pairMode -in "Bulk", "Folder") {
            Write-Step "Listing top-level items in the source$(if ($pairMode -eq 'Folder') { ' and target' })..."
            $topItems = @(Get-GraphPaged "v1.0/drives/$($Src.DriveId)/root/children?`$select=id,name,folder,file,size&`$top=999")
            $existing = @{}
            if ($pairMode -eq "Folder" -and $tgtRootId) {
                Get-GraphPaged "v1.0/drives/$($Tgt.DriveId)/items/$tgtRootId/children?`$select=name&`$top=999" |
                    ForEach-Object { $existing[$_.name.ToLowerInvariant()] = $true }
            }
            $work = [System.Collections.Generic.List[object]]::new()
            foreach ($item in $topItems) {
                $dest = "$destPrefix$($item.name)"
                if ($existing.ContainsKey($item.name.ToLowerInvariant())) { Write-Log "/$dest" "SkippedExists" "Re-run with -Mode File to sync"; continue }
                $work.Add((New-WorkItem $item.id ([int64]$item.size) ([bool]($item.PSObject.Properties['folder'] -and $item.folder)) $tgtRootId $dest))
            }
            # Sum with a loop: Measure-Object returns no 'Sum' property for an empty list (fails under StrictMode)
            $totalBytes = [int64]0
            foreach ($w in $work) { $totalBytes += [int64]$w.Size }
            if ($work.Count -eq 0) {
                Write-Step ("Nothing new to copy: all {0} top-level item(s) already exist in the target. Use -Mode File to pick up new or changed files inside them." -f $topItems.Count) "Success"
            }
            else {
                Write-Step ("Source has {0} top-level item(s); {1} already in target, {2} to {3} ({4})" -f $topItems.Count, ($topItems.Count - $work.Count), $work.Count,
                    $(if ($ReportOnly) { 'report' } else { "copy, $MaxConcurrentJobs jobs at a time" }), (Format-Bytes $totalBytes)) "Info"
                Invoke-SplitCopy $work.ToArray()
                if ($jobs.Count) { Write-Step "All items submitted - waiting for $($jobs.Count) remaining copy job(s) to finish..." }
                Wait-CopyJobs -MaxActive 1
            }
        }

        # ---------- File: delta inventory, hash/size compare, incremental ----------
        if ($pairMode -eq "File") {
            Write-Step "Scanning source OneDrive (full inventory)..."
            $srcInv = @(Get-DriveInventory $Src)
            Write-Step "Scanning target OneDrive (full inventory)..."
            $tgtInv = @(Get-DriveInventory $Tgt)

            $tgtFiles = @{}
            foreach ($t in $tgtInv) {
                if ($t.IsFolder) { $script:FolderCache[$t.Path.ToLowerInvariant()] = $t.Id }
                else             { $tgtFiles[$t.Path.ToLowerInvariant()] = $t }
            }

            # Folders missing from the target are copied WHOLE (one server-side job each) instead
            # of creating every folder and copying every file one by one.
            $srcFolders = @($srcInv | Where-Object IsFolder | Sort-Object { ($_.Path -split '/').Count })
            $covered = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $folderWork = [System.Collections.Generic.List[object]]::new()
            foreach ($f in $srcFolders) {
                if ($f.ParentPath -and $covered.Contains($f.ParentPath)) { [void]$covered.Add($f.Path); continue }
                $dest = "$destPrefix$($f.Path)"
                if ($script:FolderCache.ContainsKey($dest.ToLowerInvariant())) { Write-Log "/$dest" "FolderOK"; continue }
                [void]$covered.Add($f.Path)
                $parentId = if ($f.ParentPath) { $script:FolderCache["$destPrefix$($f.ParentPath)".ToLowerInvariant()] } else { $tgtRootId }
                $folderWork.Add((New-WorkItem $f.Id $f.Size $true $parentId $dest))
            }
            $files = @($srcInv | Where-Object { -not $_.IsFolder })
            $coveredFiles = @($files | Where-Object { $_.ParentPath -and $covered.Contains($_.ParentPath) }).Count
            if ($folderWork.Count) {
                Write-Step ("{0:N0} folder(s) are missing from the target - {1} them whole ({2:N0} files inside), {3} jobs at a time" -f `
                    $folderWork.Count, $(if ($ReportOnly) { 'would copy' } else { 'copying' }), $coveredFiles, $MaxConcurrentJobs)
                Invoke-SplitCopy $folderWork.ToArray()
            }
            else { Write-Step "All source folders already exist in the target" "Success" }

            $files = @($files | Where-Object { -not ($_.ParentPath -and $covered.Contains($_.ParentPath)) })
            Write-Step "Comparing $($files.Count) file(s) in existing folders with the target (hash, then size)..."
            $cmpSkipped = 0; $cmpQueued = 0
            $i = 0
            foreach ($file in $files) {
                $i++
                $dest = "$destPrefix$($file.Path)"
                if ($i % 25 -eq 0 -or $i -eq $files.Count) {
                    Write-Progress -Id 1 -ParentId 0 -Activity "Copying (file mode)" -Status "$i / $($files.Count): $($file.Path)" -PercentComplete (($i / [math]::Max(1, $files.Count)) * 100)
                }
                $match = $tgtFiles[$dest.ToLowerInvariant()]
                if ($match) {
                    $same = if ($file.Hash -and $match.Hash) { $file.Hash -eq $match.Hash } else { $file.Size -eq $match.Size }
                    if ($same) { $cmpSkipped++; Write-Log "/$dest" "Skipped" ($(if ($file.Hash -and $match.Hash) { "Same hash" } else { "Same size" })); continue }
                }
                $cmpQueued++
                if ($ReportOnly) { Write-Log "/$dest" "WouldCopy" "$($file.Size) bytes"; continue }

                try {
                    $parentRel = if ($file.ParentPath) { "$destPrefix$($file.ParentPath)" } else { $TgtSub }
                    $parentId  = Confirm-TargetFolder $parentRel
                    Wait-CopyJobs -MaxActive $MaxConcurrentJobs
                    Start-CopyJob -SourceItemId $file.Id -DestParentId $parentId -DestPath "/$dest" -Conflict "replace" `
                                  -SuccessStatus ($(if ($match) { "Overwritten" } else { "Copied" })) -Detail "$($file.Size) bytes"
                }
                catch { Write-Log "/$dest" "Error" $_.Exception.Message }
                if ($i % 100 -eq 0) { Write-Step ("Checked {0:N0} / {1:N0} files - {2:N0} unchanged, {3:N0} {4}" -f $i, $files.Count, $cmpSkipped, $cmpQueued, $(if ($ReportOnly) { 'would copy' } else { 'queued for copy' })) "Info" }
            }
            Write-Step ("Compare complete: {0:N0} unchanged, {1:N0} {2}" -f $cmpSkipped, $cmpQueued, $(if ($ReportOnly) { 'would copy' } else { 'new/changed queued for copy' })) "Success"
            if ($cmpQueued -eq 0 -and $folderWork.Count -eq 0) { Write-Step "Nothing new to copy: the target is already up to date with the source." "Success" }
            if ($jobs.Count) { Write-Step "Waiting for $($jobs.Count) remaining copy job(s) to finish..." }
            Wait-CopyJobs -MaxActive 1
        }
    }
    finally {
        Write-Progress -Id 2 -Activity "Server-side copy jobs" -Completed
        Write-Progress -Id 1 -Activity "Copying" -Completed
        foreach ($j in @($jobs)) { Write-Log $j.Path "Submitted" "Script stopped before job finished; monitor: $($j.Monitor)" }
        $jobs.Clear()
    }
}

function Write-RowResult($Pair, $Summary, [datetime]$Started, [int]$Left) {
    $lvl = switch ($Summary.Result) { "Failed" { "Error" } "CompletedWithErrors" { "Warn" } default { "Header" } }
    Write-Step ("Row {0} {1}: copied {2}, would copy {3}, skipped {4}, errors {5} | {6} | run elapsed {7} | {8} row(s) left" -f `
        $Pair.Row, $Summary.Result, $Summary.Copied, $Summary.WouldCopy, $Summary.Skipped, $Summary.Errors, (Format-Elapsed ([datetime]::Now - $Started)),
        (Format-Elapsed ([datetime]::Now - $script:RunStarted)), $Left) $lvl
}

function Invoke-ParallelRows($Pairs) {
    # Runs each CSV row in its own PowerShell process (separate Graph session and pacing),
    # up to $ParallelRows at a time, then merges every row's log and summary into this run's files.
    $runDir = Join-Path ([IO.Path]::GetTempPath()) "OD-Copy-$(Get-Date -Format yyyyMMdd-HHmmss)-$PID"
    New-Item -ItemType Directory -Path $runDir -Force | Out-Null
    $exe = (Get-Process -Id $PID).Path

    $pending = [System.Collections.Generic.Queue[object]]::new()
    foreach ($p in $Pairs) {
        $invalid = Test-CopyPair $p
        if ($invalid) {
            $script:CurrentPair = $p
            Write-Log "" "RowError" $invalid
            Write-Step "Row $($p.Row) skipped: $invalid" "Error"
            $summaries.Add((Save-PairResults $p ([datetime]::Now) $invalid))
            continue
        }
        $pending.Enqueue($p)
    }
    $total = $pending.Count; $done = 0
    $running = [System.Collections.Generic.List[object]]::new()
    Write-Step "Copying $total row(s), $ParallelRows at a time, each in its own PowerShell process" "Info"
    Write-Step "Live console output for each row: $runDir\rowNNNN-console.txt" "Info"
    $lastBeat = [datetime]::Now

    try {
        while ($pending.Count -or $running.Count) {
            # Start rows until the parallel limit is reached
            while ($pending.Count -and $running.Count -lt $ParallelRows) {
                $p = $pending.Dequeue()
                $base = Join-Path $runDir ("row{0:D4}" -f [int]$p.Row)
                $p | Select-Object SourceUrl, TargetUrl, TargetSubFolder, Mode, SourceLibrary, TargetLibrary |
                    Export-Csv -LiteralPath "$base-input.csv" -NoTypeInformation -Encoding UTF8
                $argList = @("-NoProfile", "-NonInteractive", "-File", "`"$PSCommandPath`"",
                    "-InputCsv", "`"$base-input.csv`"", "-RowNumber", $p.Row, "-ParallelRows", 1,
                    "-MaxConcurrentJobs", $MaxConcurrentJobs, "-RequestDelayMs", $RequestDelayMs,
                    "-SplitFolderGB", $SplitFolderGB.ToString([cultureinfo]::InvariantCulture), "-MaxSplitDepth", $MaxSplitDepth,
                    "-MaxRetries", $MaxRetries, "-JobTimeoutMinutes", $JobTimeoutMinutes, "-ConsoleOutput", $ConsoleOutput,
                    "-LogPath", "`"$base-log.csv`"", "-SummaryPath", "`"$base-summary.csv`"")
                if ($IgnoreVersionHistory) { $argList += "-IgnoreVersionHistory" }
                if ($ReportOnly)           { $argList += "-ReportOnly" }
                $proc = Start-Process -FilePath $exe -ArgumentList ($argList -join ' ') -NoNewWindow -PassThru `
                            -RedirectStandardOutput "$base-console.txt" -RedirectStandardError "$base-errors.txt"
                $null = $proc.Handle            # keeps the exit code readable after the process ends
                $running.Add([pscustomobject]@{ Pair = $p; Proc = $proc; Base = $base; Started = [datetime]::Now })
                Write-Step "Row $($p.Row) started [$($p.Mode)]: $($p.SourceUrl) -> $($p.TargetUrl)$(if ($p.TargetSubFolder) { " / $($p.TargetSubFolder)" })"
            }

            # Collect finished rows
            foreach ($r in @($running)) {
                if (-not $r.Proc.HasExited) { continue }
                [void]$running.Remove($r); $done++
                $script:CurrentPair = $r.Pair
                $logFile = "$($r.Base)-log.csv"; $sumFile = "$($r.Base)-summary.csv"
                if (Test-Path -LiteralPath $logFile) { Import-Csv -LiteralPath $logFile | Export-Csv -LiteralPath $LogPath -NoTypeInformation -Encoding UTF8 -Append }
                if (Test-Path -LiteralPath $sumFile) {
                    $s = Import-Csv -LiteralPath $sumFile | Select-Object -Last 1
                    $s | Export-Csv -LiteralPath $SummaryPath -NoTypeInformation -Encoding UTF8 -Append
                }
                else {
                    $errText = if (Test-Path -LiteralPath "$($r.Base)-errors.txt") { ((Get-Content -LiteralPath "$($r.Base)-errors.txt" -Tail 3) -join ' ').Trim() } else { "" }
                    $why = "Row process ended (exit code $($r.Proc.ExitCode)) without a summary. $errText See $($r.Base)-console.txt"
                    Write-Log "" "RowError" $why
                    $s = Save-PairResults $r.Pair $r.Started $why
                }
                $summaries.Add($s)
                Write-RowResult $r.Pair $s $r.Started ($total - $done)
            }

            Write-Progress -Id 0 -Activity "OneDrive bulk copy ($ParallelRows rows at a time)" `
                -Status "$done of $total rows finished | running: $(($running | ForEach-Object { "Row $($_.Pair.Row)" }) -join ', ')" `
                -PercentComplete ([math]::Min(100, ($done / [math]::Max(1, $total)) * 100))

            # Heartbeat: latest console line of every running row
            if ($running.Count -and ([datetime]::Now - $lastBeat).TotalSeconds -ge $HeartbeatSeconds) {
                $lastBeat = [datetime]::Now
                foreach ($r in $running) {
                    $last = Get-Content -LiteralPath "$($r.Base)-console.txt" -Tail 1 -ErrorAction SilentlyContinue
                    Write-Step ("Row {0} ({1}): {2}" -f $r.Pair.Row, (Format-Elapsed ([datetime]::Now - $r.Started)), $(if ($last) { $last.Trim() } else { "starting..." })) "Info"
                }
            }
            if ($running.Count) { Start-Sleep -Seconds 2 }
        }
    }
    finally {
        foreach ($r in @($running)) {
            if (-not $r.Proc.HasExited) { Write-Step "Row $($r.Pair.Row) is still running in process $($r.Proc.Id); its output: $($r.Base)-console.txt" "Warn" }
        }
    }
}

$mgContext = $null
$summaries = [System.Collections.Generic.List[object]]::new()
if ($RowNumber -gt 0) { $ProgressPreference = "SilentlyContinue" }   # parallel worker: no progress bars
try {
    Write-Step "OneDrive copy started $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | default mode $Mode$(if ($ReportOnly) { ' | REPORT ONLY' }) | $MaxConcurrentJobs jobs/row$(if ($RowNumber -eq 0 -and $ParamSetName -eq 'Csv') { ", $ParallelRows rows at a time" })$(if ($IgnoreVersionHistory) { ' | latest versions only' } else { ' | with version history' }) | console: $ConsoleOutput" "Header"
    Write-Step "Reading input$(if ($InputCsv) { " from $InputCsv" })..."
    $pairs = Get-CopyPairs
    Write-Step "Loaded $($pairs.Count) OneDrive pair(s)" "Success"

    # Warn when several rows write into the same target folder
    $pairs | Group-Object { "$($_.TargetUrl.TrimEnd('/').ToLowerInvariant())|$($_.TargetLibrary)|$($_.TargetSubFolder.ToLowerInvariant())" } |
        Where-Object Count -gt 1 |
        ForEach-Object { Write-Step "Rows $(($_.Group.Row) -join ', ') copy into the same target folder - later rows may skip/replace items from earlier rows." "Warn" }

    if ($ParamSetName -eq "Csv" -and $ParallelRows -gt 1 -and $pairs.Count -gt 1 -and $RowNumber -eq 0) {
        Invoke-ParallelRows $pairs
        return
    }

    # One app-only Graph connection for the whole run (token refreshes automatically)
    Write-Step "Connecting to Microsoft Graph ($GraphEnvironment) as app $ClientId with certificate $CertThumbprint..."
    Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertThumbprint `
                    -Environment $GraphEnvironment -NoWelcome
    $mgContext = Get-MgContext
    if ($mgContext.AuthType -ne "AppOnly") { throw "Expected app-only authentication, got '$($mgContext.AuthType)'." }
    Write-Step "Connected (app-only) to tenant $($mgContext.TenantId)" "Success"
    Write-Step "Application permissions in token: $(if ($mgContext.Scopes) { ($mgContext.Scopes | Sort-Object) -join ', ' } else { '(none reported)' })" "Detail"
    try { Set-MgRequestContext -MaxRetry 3 -RetryDelay 5 | Out-Null } catch {}

    $n = 0
    foreach ($pair in $pairs) {
        $n++
        $script:CurrentPair = $pair
        $started = [datetime]::Now
        $fatal   = ""
        Write-Progress -Id 0 -Activity "OneDrive bulk copy" -Status "Row $($pair.Row) ($n / $($pairs.Count)): $($pair.SourceUrl) -> $($pair.TargetUrl)" -PercentComplete ((($n - 1) / $pairs.Count) * 100)
        Write-Host ""
        Write-Step "[$n/$($pairs.Count)] Row $($pair.Row) | mode $($pair.Mode)" "Header"
        Write-Step "  Source: $($pair.SourceUrl) [$($pair.SourceLibrary)]" "Header"
        Write-Step "  Target: $($pair.TargetUrl) [$($pair.TargetLibrary)]$(if ($pair.TargetSubFolder) { " / $($pair.TargetSubFolder)" })" "Header"
        Write-Step "Validating row..."

        $invalid = Test-CopyPair $pair
        if ($invalid) {
            Write-Log "" "RowError" $invalid
            $fatal = $invalid
            Write-Step "Row $($pair.Row) skipped: $invalid" "Error"
        }
        else {
            try { Invoke-PairCopy $pair }
            catch {
                $fatal = $_.Exception.Message
                Write-Log "" "RowError" $fatal
                Write-Step "Row $($pair.Row) failed: $fatal" "Error"
            }
        }
        $s = Save-PairResults $pair $started $fatal
        $summaries.Add($s)
        Write-RowResult $pair $s $started ($pairs.Count - $n)
    }
}
finally {
    # Persist anything still buffered (e.g. Ctrl+C mid-row), then report.
    if ($log.Count) { $log | Export-Csv -LiteralPath $LogPath -NoTypeInformation -Encoding UTF8 -Append; $log.Clear() }
    Write-Progress -Id 0 -Activity "OneDrive bulk copy" -Completed
    Write-Host ""
    Write-Step "Run finished in $(Format-Elapsed ([datetime]::Now - $script:RunStarted)) | rows processed: $($summaries.Count)" "Header"
    if ($summaries.Count) {
        $summaries | Format-Table Row, Result, Copied, WouldCopy, Skipped, Errors, Minutes, SourceUrl -AutoSize
        Write-Host "Item log : $LogPath"     -ForegroundColor Green
        Write-Host "Summary  : $SummaryPath" -ForegroundColor Green
    }
    if ($script:ThrottleEvents) { Write-Step "Throttling back-offs during run: $($script:ThrottleEvents)" "Warn" }
    if ($mgContext) { Disconnect-MgGraph | Out-Null }
}
#endregion
