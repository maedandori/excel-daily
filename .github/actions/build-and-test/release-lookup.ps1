# Compatible with Windows PowerShell 5.1. A missing tag is an expected HTTP
# response, not a native-process stderr error. Other failures are fatal.
function Test-GitHubReleaseExists {
    param([Parameter(Mandatory=$true)][string]$Tag)
    if ($Tag -notmatch '^v\d+\.\d+\.\d+$') { throw 'Invalid release tag' }
    if ([string]::IsNullOrWhiteSpace($env:GH_TOKEN)) { throw 'Missing GitHub token' }
    if ($env:GITHUB_REPOSITORY -notmatch '^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$') { throw 'Invalid GitHub repository' }
    $uri = "$($env:GITHUB_API_URL)/repos/$($env:GITHUB_REPOSITORY)/releases/tags/$Tag"
    $headers = @{
        Authorization = "Bearer $($env:GH_TOKEN)"
        Accept = 'application/vnd.github+json'
        'X-GitHub-Api-Version' = '2022-11-28'
    }
    try {
        $response = Invoke-WebRequest -Uri $uri -Headers $headers -UseBasicParsing -ErrorAction Stop
        if ([int]$response.StatusCode -ne 200) { throw 'Unexpected release lookup status' }
        return $true
    } catch {
        if ($null -ne $_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 404) {
            return $false
        }
        throw
    }
}
