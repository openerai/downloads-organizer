$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\DownloadsOrganizer.ps1" -NoShow
$script:ExifTool = $null
function Assert-Equal($actual, $expected) {
    if ($actual -ne $expected) { throw "Expected [$expected], got [$actual] at $((Get-PSCallStack)[1].ScriptLineNumber)" }
}
function Write-TestPng($name,$type,$value) {
    $path = Join-Path $script:Downloads $name
    $data = [Text.Encoding]::UTF8.GetBytes($value)
    $size = [BitConverter]::GetBytes([Net.IPAddress]::HostToNetworkOrder($data.Length))
    [IO.File]::WriteAllBytes($path,([byte[]](137,80,78,71,13,10,26,10) + $size + [Text.Encoding]::ASCII.GetBytes($type) + $data + (0,0,0,0)))
    return Get-Item -LiteralPath $path
}
$root = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$script:SettingsDir = Join-Path $root 'config'
$script:Downloads = Join-Path $root '01_이미지'
try {
    $null = [IO.Directory]::CreateDirectory("$root\01_이미지\Udio")
    $null = [IO.Directory]::CreateDirectory("$root\01_이미지\Midjourney")
    $null = $Form.Handle
    $null = $List.Handle
    $name = 'artist_studio_12341234-abcd-5678-9abc-123456789012_1.png'
    $f = Write-TestPng "Udio\$name" IDAT 'Udio YuE Grok'
    Assert-Equal (Get-Destination $f).Dest '01_이미지\Midjourney'
    $null = Write-TestPng "Midjourney\$name" IDAT 'existing'
    $f = Write-TestPng 'a.png' IDAT 'Software OpenAI MiniMax'
    Assert-Equal (Get-Destination $f).Basis '미상'
    $f = Write-TestPng 'b.png' tEXt 'Software Udio YuE'
    Assert-Equal (Get-Destination $f).Basis '미상'
    $f = Write-TestPng 'PixVerse_test.png' eXIf '{"ContentProducer":"MiniMax"}'
    Assert-Equal (Get-Destination $f).Basis '확인 필요 · Hailuo-MiniMax'
    $f = Write-TestPng 'd.png' iTXt 'Made with Google AI'
    Assert-Equal (Get-Destination $f).Dest '01_이미지\Google AI'
    Assert-Equal (Get-ModelName ([IO.FileInfo]'studio_audio.wav') $AudioModels) ''
    Assert-Equal (Get-ModelName ([IO.FileInfo]'Udio_song.wav') $AudioModels) 'Udio'
    Invoke-Scan
    Assert-Equal $List.CheckedItems.Count 2
    Assert-Equal $script:Reviews.Count 3
    $IncludeUnknown.Checked = $true
    Assert-Equal $List.CheckedItems.Count 5
    $IncludeUnknown.Checked = $false
    Assert-Equal $List.CheckedItems.Count 2
    Invoke-Scan
    Assert-Equal $List.CheckedItems.Count 2
    $targets = @($List.CheckedItems | ForEach-Object { $_.Tag })
    Move-Plan $targets
    Assert-Equal (Test-Path -LiteralPath "$root\01_이미지\Midjourney\$([IO.Path]::GetFileNameWithoutExtension($name)) (1).png") $true
    Assert-Equal (Test-Path -LiteralPath "$root\01_이미지\Udio") $false
    $rows = @(Get-ChildItem "$root\01_이미지\00_정리로그" -Filter *.csv | ForEach-Object { Import-Csv -LiteralPath $_.FullName })
    Assert-Equal $rows.Count 2
    $null = Restore-Plan $rows
    Assert-Equal (Test-Path -LiteralPath "$root\01_이미지\Udio\$name") $true
    Assert-Equal (Test-Path -LiteralPath "$root\01_이미지\d.png") $true
    $IncludeOrganized.Checked = $false
    Assert-Equal $BtnRun.Enabled $false
    'PASS'
} finally {
    $Form.Dispose()
    if ((Split-Path $root -Parent) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and
        (Split-Path $root -Leaf) -match '^[0-9a-f-]{36}$') {
        Remove-Item -LiteralPath $root -Recurse -Force
    }
}
