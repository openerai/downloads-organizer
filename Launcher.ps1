# 앱을 먼저 열고 업데이트 확인은 본체에서 진행합니다.
$AppPath = Join-Path $PSScriptRoot 'DownloadsOrganizer.ps1'
if (!(Test-Path -LiteralPath $AppPath -PathType Leaf)) {
    Add-Type -AssemblyName System.Windows.Forms
    [void][System.Windows.Forms.MessageBox]::Show(
        'DownloadsOrganizer.ps1 파일을 찾지 못했습니다. 프로그램을 다시 설치해 주세요.',
        '다운로드 정리 실행 실패', 'OK', 'Warning')
    exit 1
}
& $AppPath
