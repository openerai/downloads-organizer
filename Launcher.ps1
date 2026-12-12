# 다운로드 정리 실행기 - GitHub에서 새 버전이 있으면 받아서 교체한 뒤 실행한다.
# 업데이트 확인만 하고, 스캔은 프로그램 안에서 버튼을 눌러야 시작한다.
# 오프라인이거나 업데이트에 실패하면 현재 버전으로 그대로 실행한다.

$Owner = 'openerai'
$Repo = 'downloads-organizer'
$Branch = 'main'
$BaseUrl = "https://raw.githubusercontent.com/$Owner/$Repo/$Branch"
$AppDir = $PSScriptRoot
if (-not $AppDir) { $AppDir = Join-Path $env:LOCALAPPDATA 'DownloadsOrganizer' }
$AppPath = Join-Path $AppDir 'DownloadsOrganizer.ps1'
$VersionPath = Join-Path $AppDir 'version.txt'

function Get-LocalVersion {
    try {
        if (Test-Path -LiteralPath $VersionPath) {
            return (Get-Content -LiteralPath $VersionPath -Raw).Trim()
        }
    } catch { }
    return '0.0.0'
}

try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $remote = Invoke-RestMethod -Uri "$BaseUrl/version.json" -TimeoutSec 5 -Headers @{ 'Cache-Control' = 'no-cache' }
    $localVersion = [version](Get-LocalVersion)
    $remoteVersion = [version]$remote.version
    if ($remoteVersion -gt $localVersion) {
        $tempPath = Join-Path $env:TEMP "DownloadsOrganizer-$($remote.version).ps1"
        Invoke-WebRequest -Uri "$BaseUrl/DownloadsOrganizer.ps1" -OutFile $tempPath -TimeoutSec 30 -Headers @{ 'Cache-Control' = 'no-cache' }
        $hash = (Get-FileHash -LiteralPath $tempPath -Algorithm SHA256).Hash.ToLowerInvariant()
        if (-not $remote.sha256 -or $hash -eq $remote.sha256.ToLowerInvariant()) {
            if (Test-Path -LiteralPath $AppPath) {
                Copy-Item -LiteralPath $AppPath -Destination "$AppPath.bak" -Force
            }
            Copy-Item -LiteralPath $tempPath -Destination $AppPath -Force
            # 실행기 자신도 새 버전으로 교체 (다음 실행부터 적용)
            try {
                $launcherTemp = Join-Path $env:TEMP "Launcher-$($remote.version).ps1"
                Invoke-WebRequest -Uri "$BaseUrl/Launcher.ps1" -OutFile $launcherTemp -TimeoutSec 30 -Headers @{ 'Cache-Control' = 'no-cache' }
                Copy-Item -LiteralPath $launcherTemp -Destination (Join-Path $AppDir 'Launcher.ps1') -Force
            } catch { }
            Set-Content -LiteralPath $VersionPath -Value $remote.version -Encoding ASCII
        }
    }
} catch {
    # 업데이트 실패 시 현재 버전으로 실행
}

& $AppPath
