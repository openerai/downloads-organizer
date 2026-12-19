param([switch]$SkipJunctionTest)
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
    Assert-Equal $List.CheckedItems.Count 1
    Assert-Equal $script:Reviews.Count 3
    Assert-Equal $List.Items.Count 4
    Set-Checks $true
    Assert-Equal $List.CheckedItems.Count 1
    $null = Write-TestPng $name IDAT 'new'
    Invoke-Scan
    Assert-Equal $List.CheckedItems.Count 2
    $targets = @($List.CheckedItems | ForEach-Object { $_.Tag })
    Move-Plan $targets
    Assert-Equal (Test-Path -LiteralPath "$root\01_이미지\Midjourney\$([IO.Path]::GetFileNameWithoutExtension($name)) (1).png") $true
    Assert-Equal (Test-Path -LiteralPath "$root\01_이미지\Udio\$name") $true
    $rows = @(Get-ChildItem "$root\01_이미지\00_정리로그" -Filter *.csv | ForEach-Object { Import-Csv -LiteralPath $_.FullName })
    Assert-Equal $rows.Count 2
    $null = Restore-Plan $rows
    Assert-Equal (Test-Path -LiteralPath "$root\01_이미지\$name") $true
    Assert-Equal (Test-Path -LiteralPath "$root\01_이미지\d.png") $true

    function New-Sample($rel,$text='sample') {
        $file = Join-Path $script:Downloads $rel
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($file))
        [IO.File]::WriteAllText($file,$text)
        return [IO.FileInfo]::new($file)
    }
    function New-Box($type,[byte[]]$payload) {
        $size = [BitConverter]::GetBytes([Net.IPAddress]::HostToNetworkOrder([int]($payload.Length+8)))
        return ,([byte[]]($size + [Text.Encoding]::GetEncoding(28591).GetBytes($type) + $payload))
    }
    function Get-Entry($name) {
        return ($List.Items | Where-Object { $_.Text -eq $name } | Select-Object -First 1).Tag
    }
    $script:Downloads = Join-Path $root 'media'
    $f = New-Sample 'random.mp4'
    $mdat = New-Box 'mdat' ([Text.Encoding]::ASCII.GetBytes('Software yue#8- xai Grok Kling Udio'))
    [IO.File]::WriteAllBytes($f.FullName,$mdat)
    Assert-Equal (Get-Destination $f).Dest '02_영상\99_모델미상'
    foreach ($model in 'YuE','Kling') {
        $tag = New-Box 'data' ([byte[]](0,0,0,1,0,0,0,0)+[Text.Encoding]::UTF8.GetBytes($model))
        $info = New-Box 'meta' ([byte[]](0,0,0,0)+(New-Box 'ilst' (New-Box '©too' $tag)))
        [IO.File]::WriteAllBytes($f.FullName,($mdat+(New-Box 'moov' (New-Box 'udta' $info))))
        $expected = if ($model -eq 'Kling') { '02_영상\Kling' } else { '02_영상\99_모델미상' }
        Assert-Equal (Get-Destination $f).Dest $expected
    }
    Assert-Equal (Get-Destination (New-Sample 'ChatGPT Image.png')).Dest '01_이미지\GPT image'
    Assert-Equal (Get-Destination (New-Sample 'vivix-video-123.mp4')).Dest '02_영상\Vivix'
    Assert-Equal (Get-Destination (New-Sample 'YuE2_01.mp3')).Dest '03_오디오\YuE-SongGen'
    Assert-Equal (Get-Destination (New-Sample 'YuE2_01.mp4')).Dest '02_영상\99_모델미상'
    Assert-Equal (Get-Destination (New-Sample 'raw.webm' 'Grok YuE Xai')).Dest '02_영상\99_모델미상'

    Assert-Equal (Get-Destination (New-Sample 'graph.json' '{"last_node_id":1,"nodes":[{}],"links":[]}')).Dest '05_AI모델-워크플로\ComfyUI workflow'
    Assert-Equal (Get-Destination (New-Sample 'floral.pdf')).Dest '04_문서'
    Assert-Equal (Get-Destination (New-Sample 'notes.html')).Dest '11_웹페이지'

    $download = New-Sample 'clip.mp4'
    if ([IO.DriveInfo]::new([IO.Path]::GetPathRoot($root)).DriveFormat -eq 'NTFS') {
        Set-Content -LiteralPath $download.FullName -Stream Zone.Identifier -Value '[ZoneTransfer]', 'HostUrl=https://platform.vivix.ai/example' -Encoding ASCII
        Assert-Equal (Get-Destination $download).Dest '02_영상\Vivix'
        Set-Content -LiteralPath $download.FullName -Stream Zone.Identifier -Value '[ZoneTransfer]', 'HostUrl=https://example.org/?src=platform.vivix.ai' -Encoding ASCII
        Assert-Equal (Get-Destination $download).Dest '02_영상\99_모델미상'
    }

    # Safety takes precedence over profile rules. No subfolder contents in a plan.
    $inbox = Join-Path $root 'inbox'
    $script:Downloads = $inbox
    $folders = @('260101 촬영','기획 2026-01-02','Promo-20260104T123456Z','2026. 2. 5. 편집',
        'work','project','library','custom','skill [beta]','tool','site_files')
    foreach ($dir in $folders) { $null = New-Sample "$dir\asset.pdf" }
    foreach ($path in @('work\package.json','project\.git\config','library\metadata.json','library\.refs\voice.wav',
        'custom\.organizer-ignore','tool\DownloadsOrganizer.ps1','site.html','skill [beta]\SKILL.md','skill [beta]\agents\openai.yaml',
        'skill [beta]\examples.md','260101 촬영\SKILL.md','ordinary\src\code.js','archive\picture.png')) {
        $null = New-Sample $path
    }
    Invoke-Scan
    Assert-Equal $List.Items.Count 0
    $IncludeSkills.Checked = $true
    Invoke-Scan
    Assert-Equal $List.Items.Count 1
    Set-Checks $true
    Assert-Equal $List.CheckedItems.Count 0
    $entry = Get-Entry 'skill [beta]'
    Assert-Equal $entry.IsFolder $true
    Assert-Equal $entry.Dest '06_스킬-지침'
    Move-Plan @($entry)
    Assert-Equal ([IO.File]::Exists("$inbox\06_스킬-지침\skill [beta]\agents\openai.yaml")) $true
    $rows = @(Get-ChildItem -LiteralPath "$inbox\00_정리로그" -Filter *.csv | ForEach-Object { Import-Csv -LiteralPath $_.FullName })
    Assert-Equal $rows[0].유형 '폴더'
    $null = Restore-Plan $rows
    Assert-Equal ([IO.File]::Exists("$inbox\skill [beta]\examples.md")) $true
    $null = New-Sample '06_스킬-지침\skill [beta]\do-not-merge.txt'
    Invoke-Scan
    Assert-Equal $List.Items.Count 0
    foreach ($dir in ($folders + 'skill [beta]\agents')) {
        $script:Downloads = Join-Path $inbox $dir
        Invoke-Scan
        Assert-Equal $List.Items.Count 0
        Assert-Equal $BtnRun.Enabled $false
    }

    $script:Downloads = $inbox
    $null = New-Sample 'invoice.pdf'
    $null = New-Sample 'draft-invoice.pdf'
    $null = New-Sample 'other.PDF'
    $pic = New-Sample 'grok-image.png'
    $null = New-Sample 'file.txt'
    Invoke-Scan
    Assert-Equal (Get-Entry 'grok-image.png').Dest '01_이미지\Grok'
    $settings = [pscustomobject]@{ Mode='type'; Rules=@(
        [pscustomobject]@{Kind='keep'; Value='draft'; Dest=''}
        [pscustomobject]@{Kind='contains'; Value='invoice'; Dest='Finance/Receipts'}
        [pscustomobject]@{Kind='extension'; Value='.pdf'; Dest='Reading'}
        [pscustomobject]@{Kind='extension'; Value='txt'; Dest='work'}
    ) }
    Save-FolderProfile $inbox $settings
    Assert-Equal (Get-FolderProfile $root).Mode 'model'
    Invoke-Scan
    Assert-Equal $List.Items.Count 3
    Assert-Equal (Get-Entry 'invoice.pdf').Dest 'Finance\Receipts'
    Assert-Equal (Get-Entry 'other.PDF').Dest 'Reading'
    Assert-Equal (Get-Entry 'grok-image.png').Dest '01_이미지'
    Assert-Equal (Get-Entry 'draft-invoice.pdf') $null
    Assert-Equal (Get-Entry 'file.txt') $null
    $settings.Mode = 'month'
    Save-FolderProfile $inbox $settings
    Invoke-Scan
    Assert-Equal (Get-Entry 'grok-image.png').Dest ('수정 월별\'+$pic.LastWriteTime.ToString('yyyy-MM'))
    $settings = New-DefaultProfile
    Save-FolderProfile $inbox $settings
    Invoke-Scan
    Assert-Equal (Get-Entry 'grok-image.png').Dest '01_이미지\Grok'
    $entry = Get-Entry 'invoice.pdf'
    $null = New-Sample 'invoice.pdf' 'longer than before'
    Move-Plan @($entry)
    Assert-Equal ([IO.File]::Exists("$inbox\invoice.pdf")) $true
    $entry = Get-Entry 'other.PDF'
    $null = New-Sample '04_문서\SKILL.md'
    Move-Plan @($entry)
    Assert-Equal ([IO.File]::Exists("$inbox\other.PDF")) $true
    $IncludeSkills.Checked = $false
    Assert-Equal $BtnRun.Enabled $false
    foreach ($bad in @('..','..\outside','C:\tmp','\root','a\\b','bad.','aux.txt','00_정리로그','.git','a:b','*','a/../b')) {
        Assert-Equal (Test-RelativeFolder $bad) $false
    }
    Assert-Equal (Test-SafePath "$inbox\..\x") $false
    Assert-Equal (Test-SafePath "$root\inbox2\x") $false
    Assert-Equal (Test-RouteFolder '260101 촬영\작업' 'model') $false
    Assert-Equal (Test-RouteFolder '2026-01' 'month') $false
    Assert-Equal (Test-RouteFolder '수정 월별\2026-01' 'month') $true
    $invalid = [pscustomobject]@{Mode='type';Rules=@([pscustomobject]@{Kind='extension';Value='png';Dest='..\escape'})}
    $rejected = $false
    try { Save-FolderProfile $inbox $invalid } catch { $rejected = $true }
    Assert-Equal $rejected $true
    Assert-Equal (Get-FolderProfile $inbox).Mode 'model'
    Assert-Equal (Get-RelativeDestination '01_이미지\GPT image' "$root\01_이미지\GPT image") ''
    # A previous release could split a project. An explicit legacy undo can still restore it.
    $legacy = New-Sample '04_문서\old.md'
    $legacyOriginal = "$inbox\260101 촬영\old.md"
    $null = Restore-Plan @([pscustomobject]@{이동위치=$legacy.FullName; 원래위치=$legacyOriginal})
    Assert-Equal ([IO.File]::Exists($legacyOriginal)) $true
    $outside = New-Sample 'outside-project\keep.txt'
    $null = Restore-Plan @([pscustomobject]@{이동위치=$outside.FullName; 원래위치="$root\outside.txt"})
    Assert-Equal ([IO.File]::Exists($outside.FullName)) $true
    # Only the built-in monthly classifier may use its designated dated path.
    $month = $pic.LastWriteTime.ToString('yyyy-MM')
    $monthly = [pscustomobject]@{ Mode='month'; Rules=@(
        [pscustomobject]@{ Kind='extension'; Value='txt'; Dest="수정 월별\$month" }
    )}
    Save-FolderProfile $inbox $monthly
    Invoke-Scan
    Assert-Equal (Get-Entry 'file.txt') $null
    Assert-Equal (Get-Entry $pic.Name).Dest "수정 월별\$month"
    Save-FolderProfile $inbox (New-DefaultProfile)

    # Templates are independent drafts. Transfer only rules and mode.
    function Assert-Rejected([scriptblock]$action) {
        $failed = $false
        try { $null = & $action } catch { $failed = $true }
        if (!$failed) { throw "Unexpectedly accepted $action" }
    }
    $templates = @(Get-ProfileTemplates)
    Assert-Equal $templates.Count 5
    $json = Join-Path $root 'rules.json'
    foreach ($sample in $templates) {
        Assert-Profile $sample.Profile
        Export-RuleProfile $sample.Profile $json
        $loaded = Import-RuleProfile $json
        Assert-Equal ($loaded | ConvertTo-Json -Depth 5) ($sample.Profile | ConvertTo-Json -Depth 5)
    }
    Assert-Equal (Get-UserRoute ([IO.FileInfo]'PROMPT_scene.txt') $templates[0].Profile).Dest '05_AI모델-워크플로\프롬프트'
    Assert-Equal (Get-UserRoute ([IO.FileInfo]'계약서.pdf') $templates[1].Profile).Dest '업무\계약서'
    Assert-Equal (Get-UserRoute ([IO.FileInfo]'과제_논문.pdf') $templates[4].Profile).Dest '학습\과제'
    $draft = New-DefaultProfile
    $draft | Add-Member -NotePropertyName Root -NotePropertyValue $inbox
    Export-RuleProfile $draft $json
    Assert-Equal (Import-RuleProfile $json).Rules.Count 0
    Assert-Equal ([IO.File]::ReadAllText($json).Contains('Root')) $false
    foreach ($badJson in @(
        '{"Schema":"downloads-organizer.rules","Version":2,"Mode":"type","Rules":[]}',
        '{"Schema":"downloads-organizer.rules","Version":1,"Mode":"type","Rules":[{"Kind":"contains","Value":"a","Dest":"../escape"}]}',
        '{"Schema":"downloads-organizer.rules","Version":1,"Mode":"type","Rules":[],"History":[]}',
        '{"Schema":"downloads-organizer.rules","Version":1,"Mode":"type","Rules":[{"Kind":"unknown","Value":"a","Dest":"x"}]}'
    )) {
        [IO.File]::WriteAllText($json,$badJson)
        Assert-Rejected { Import-RuleProfile $json }
    }
    [IO.File]::WriteAllText($json,('x' * (256KB+1)))
    Assert-Rejected { Import-RuleProfile $json }

    # Recognition, manual overrides, and recommendations share the same safety boundary.
    $base = $script:Downloads = Join-Path $root 'patterns'
    foreach ($rel in 'game\Assets\a.png','game\ProjectSettings\game.txt','dev\.venv\config','data\src\code.py',
            'data\requirements.txt','studio\ComfyUI\main.py','studio\python_embeded\env.txt','docs\SKILL.md') {
        $null = New-Sample $rel
    }
    foreach ($n in 1..3) {
        foreach ($folder in 'game','dev','data','studio','docs','2026-03-05 촬영','other\nested','00_정리로그') {
            $null = New-Sample "$folder\Secret_$n.dat"
        }
        $null = New-Sample "Finance\Invoice_$n.pdf"
        $null = New-Sample "Charts\$n.xlsx"
        $null = New-Sample "Mixed\Shared_$n.csv"
    }
    $null = New-Sample 'Elsewhere\Shared_4.csv'
    foreach ($folder in 'game\Assets','dev','data\src','studio','docs') {
        $script:Downloads = Join-Path $base $folder
        Invoke-Scan
        Assert-Equal $List.Items.Count 0
        Assert-Equal $Summary.Text '이 폴더는 보호됩니다'
        Assert-Equal @(Get-RuleSuggestions $script:Downloads $script:Profile).Count 0
    }
    # A downloaded marker must not lock Downloads itself. It stays put, and nested projects stay protected.
    $savedDefault = $script:DefaultDownloads
    try {
        $inboxRoot = $script:DefaultDownloads = $script:Downloads = Join-Path $root 'Downloads'
        foreach ($rel in 'SKILL.md','package.json','metadata.json','src\a.py','requirements.txt','clip.pdf',
                'plain\note.pdf','app\package.json','app\read.pdf') { $null = New-Sample $rel }
        Invoke-Scan
        Assert-Equal (Get-RootBlock) ''
        Assert-Equal (Get-Entry 'clip.pdf').Dest '04_문서'
        foreach ($name in 'SKILL.md','package.json','metadata.json') { Assert-Equal (Get-Entry $name) $null }
        Move-Plan @((Get-Entry 'clip.pdf'))
        Assert-Equal ([IO.File]::Exists("$inboxRoot\04_문서\clip.pdf")) $true
        Assert-Equal ([IO.File]::Exists("$inboxRoot\SKILL.md")) $true
        Assert-Equal (Test-RouteFolder 'app\etc' 'manual') $false
        $script:Downloads = Join-Path $inboxRoot 'plain'
        Invoke-Scan
        Assert-Equal $List.Items.Count 1
        $script:Downloads = Join-Path $inboxRoot 'app'
        Invoke-Scan
        Assert-Equal $List.Items.Count 0
        Assert-Equal ($Empty.Text.Contains('package.json') -and $Empty.Text.Contains($script:Downloads)) $true
        # A deliberate opt-out or a repository still protects the whole folder.
        $script:Downloads = $inboxRoot
        foreach ($marker in '.organizer-ignore','.git') {
            $null = New-Sample $marker
            Invoke-Scan
            Assert-Equal $List.Items.Count 0
            Assert-Equal $Summary.Text '이 폴더는 보호됩니다'
            Assert-Equal $Empty.Text.Contains($marker) $true
            [IO.File]::Delete("$inboxRoot\$marker")
        }
        # The exemption covers only the real Downloads folder.
        $script:DefaultDownloads = $savedDefault
        Invoke-Scan
        Assert-Equal $List.Items.Count 0
        Assert-Equal $Empty.Text.Contains('SKILL.md') $true
    } finally { $script:DefaultDownloads = $savedDefault }
    $script:Downloads = $base
    $draft = New-DefaultProfile
    $candidates = @(Get-RuleSuggestions $base $draft)
    Assert-Equal $candidates.Count 2
    Assert-Equal $candidates[0].Value 'Invoice_'
    Assert-Equal $candidates[0].Dest 'Finance'
    Assert-Equal $candidates[1].Value 'xlsx'
    Assert-Equal $draft.Rules.Count 0
    Assert-Equal ([IO.File]::Exists((Get-ProfilePath $base))) $false
    Assert-Equal (Get-CorrectionPrefix 'IMG_99.jpg') ''
    Assert-Equal (Get-CorrectionPrefix '납품-01.png') '납품-'
    $first = New-Sample '납품-01.png'
    $second = New-Sample '납품-02.png'
    $null = New-Sample '납품-추가.pdf'
    $null = New-Sample '납품-보관.png'
    $null = New-Sample 'other-납품-00.png'
    Invoke-Scan
    $row = $List.Items | Where-Object { $_.Text -eq $first.Name }
    $row.Selected = $true
    Assert-Equal $BtnChange.Enabled $true
    $once = [pscustomobject]@{ Dest='의뢰\최종'; Rule=$null; Remember=$false }
    $reviewsBefore = $script:Reviews.Count
    Set-PreviewDestination $row $once
    Assert-Equal $row.Checked $true
    Assert-Equal $row.SubItems[2].Text $once.Dest
    Assert-Equal $row.Tag.Unknown $false
    Assert-Equal $script:Reviews.Count ($reviewsBefore - 1)
    Assert-Equal ([IO.File]::Exists((Get-CorrectionPath $base))) $false
    Assert-Equal ([IO.File]::Exists((Get-ProfilePath $base))) $false
    Assert-Equal ([IO.Directory]::Exists("$base\의뢰")) $false
    Invoke-Scan
    Assert-Equal ((Get-Entry $first.Name).Dest -ne $once.Dest) $true
    Assert-Rejected { Set-PreviewDestination $row $once }
    $once.Remember = $true
    $row = $List.Items | Where-Object { $_.Text -eq $first.Name }
    foreach ($bad in 'game\etc','dev','2026-03-05 촬영','../exit','docs','00_정리로그') {
        Assert-Rejected { Set-PreviewDestination $row ([pscustomobject]@{Dest=$bad;Remember=$true}) }
    }
    Set-PreviewDestination $row $once
    Set-PreviewDestination $row $once
    Assert-Equal @(Get-RuleSuggestions $base $draft).Count 2
    $row2 = $List.Items | Where-Object { $_.Text -eq $second.Name }
    Set-PreviewDestination $row2 $once
    $candidates = @(Get-RuleSuggestions $base $draft)
    Assert-Equal $candidates.Count 3
    Assert-Equal $candidates[0].Value '납품-'
    Assert-Equal $candidates[0].Count 2
    Assert-Equal $candidates[0].Dest $once.Dest
    $history = [IO.File]::ReadAllText((Get-CorrectionPath $base))
    Assert-Equal ($history -match '납품-01|납품-02|patterns|\.png') $false
    Save-CorrectionHint $base $first '다른 위치'
    Assert-Equal @(Get-RuleSuggestions $base $draft).Count 2
    Clear-CorrectionHints $base
    Assert-Equal ([IO.File]::Exists((Get-CorrectionPath $base))) $false
    $draft.Rules = @([pscustomobject]@{Kind='keep'; Value='보관'; Dest=''})
    Save-FolderProfile $base $draft
    $rule = [pscustomobject]@{Kind='prefix'; Value='납품-'; Dest='클라이언트'}
    $save = [pscustomobject]@{Dest=$rule.Dest; Rule=$rule; Remember=$false}
    $auto = $List.Items | Where-Object { $_.Text -eq '납품-추가.pdf' }
    Assert-Equal $auto.Checked $true
    Set-PreviewDestination $row $save
    Assert-Equal $auto.Checked $false
    Assert-Equal $auto.Tag.Dest $save.Dest
    Assert-Equal $auto.Tag.Unknown $true
    Assert-Equal $row.Tag.Dest $save.Dest
    Assert-Equal $row2.Tag.Dest $once.Dest
    Assert-Equal ([IO.File]::Exists($first.FullName)) $true
    $rule.Dest = $save.Dest = '프로젝트별\최종'
    Set-PreviewDestination $row $save
    Assert-Equal (Get-FolderProfile $base).Rules.Count 2
    Invoke-Scan
    Assert-Equal (Get-Entry $first.Name).Dest $save.Dest
    Assert-Equal (Get-Entry $second.Name).Dest $save.Dest
    Assert-Equal (Get-Entry '납품-보관.png') $null
    Assert-Equal ((Get-Entry 'other-납품-00.png').Dest -ne $save.Dest) $true
    Move-Plan @((Get-Entry $first.Name))
    Assert-Equal ([IO.File]::Exists("$base\프로젝트별\최종\납품-01.png")) $true
    Assert-Equal ([IO.File]::Exists($second.FullName)) $true
    $script:Downloads = $inbox

    if (!$SkipJunctionTest -and [IO.DriveInfo]::new([IO.Path]::GetPathRoot($root)).DriveFormat -eq 'NTFS') {
        $link = Join-Path $inbox 'linked'
        $targetDir = [IO.Directory]::CreateDirectory("$root\separate")
        $null = New-Item -ItemType Junction -Path $link -Target $targetDir.FullName -ErrorAction Stop
        try {
            Assert-Equal (Test-SafePath "$link\file.txt") $false
            Assert-Equal (Test-RouteFolder 'linked' 'type') $false
            $script:Downloads = $link
            Invoke-Scan
            Assert-Equal $List.Items.Count 0
            Assert-Equal $Summary.Text '이 폴더는 보호됩니다'
        } finally {
            # Remove only the junction object before cleaning the isolated fixtures.
            [IO.Directory]::Delete($link,$false)
        }
    }
    # The subtitle must never paint over or intercept clicks on the row of header buttons.
    $originalSize = $Form.Size
    foreach ($size in @($originalSize,[Drawing.Size]::new(1050,680),$Form.MinimumSize,$originalSize)) {
        $Form.Size = $size
        $Form.PerformLayout()
        foreach ($action in $BtnOrganize,$BtnSearch,$BtnUpdate,$BtnProfile,$BtnUndo,$BtnOpen) {
            $null = $action.Handle
            Assert-Equal ($Subtitle.Bounds.IntersectsWith($action.Bounds)) $false
            Assert-Equal ($Title.Bounds.IntersectsWith($action.Bounds)) $false
            $point = [Drawing.Point]::new(($action.Left+40),($action.Bottom-4))
            Assert-Equal ($Form.GetChildAtPoint($point) -eq $action) $true
        }
        Assert-Equal ($Subtitle.Bottom -lt $PathLabel.Top) $true
    }
    # A startup hint never auto-installs, and a scan cannot be interrupted by an update.
    Set-UpdateBadge ([pscustomobject]@{Version='99.0.0'})
    Assert-Equal $BtnUpdate.Primary $true
    Set-Busy $true
    Assert-Equal $BtnUpdate.Enabled $false
    Set-Busy $false
    Assert-Equal $BtnUpdate.Enabled $true
    Set-UpdateBadge ([pscustomobject]@{Version=$script:Version})
    Assert-Equal $BtnUpdate.Text '업데이트 확인'
    Assert-Equal $BtnUpdate.Primary $false
    Assert-Equal $script:CheckRequest $null
    # The published checksum must match bytes from both the checkout and release ZIP.
    $info = ConvertTo-UpdateInfo ([IO.File]::ReadAllText("$PSScriptRoot\version.json"))
    $body = [IO.File]::ReadAllBytes("$PSScriptRoot\DownloadsOrganizer.ps1")
    Assert-Equal (Get-UpdateHash $body) $info.Sha256
    Assert-Equal (Get-AppScriptVersion $body) $info.Version
    Assert-Equal $script:Version $info.Version
    # Exercise the offline updater in a private app directory without running its payload.
    Assert-Equal (Test-NewVersion '1.10.0' '1.9.9') $true
    Assert-Equal (Test-NewVersion '1.5.0' '1.5.0') $false
    Assert-Equal (Test-NewVersion '1.4.9' '1.5.0') $false
    $appDir = "$root\업데이트 테스트"
    [void][IO.Directory]::CreateDirectory($appDir)
    $app = "$appDir\DownloadsOrganizer.ps1"
    $stamp = "$appDir\version.txt"
    $settingsFile = "$appDir\settings.json"
    [IO.File]::WriteAllText($settingsFile,'{"keep":true}')
    function New-TestUpdate($version,$extra='',$bom=$true) {
        $payload = "$root\sample.ps1"
        $source = '$script:Version = ''{0}''' -f $version
        [IO.File]::WriteAllText($payload,$source + [Environment]::NewLine + $extra,[Text.UTF8Encoding]::new($bom))
        $hash = (Get-FileHash -LiteralPath $payload).Hash.ToLowerInvariant()
        $json = @{version=$version;sha256=$hash;notes=@('업데이트 확인')} | ConvertTo-Json
        [pscustomobject]@{ Bytes=[IO.File]::ReadAllBytes($payload); Info=(ConvertTo-UpdateInfo $json); Json=$json }
    }
    # Legacy installations may leave a zero-byte marker after the handle closes.
    $marker = Join-Path $appDir 'DownloadsOrganizer.update.lock'
    [IO.File]::WriteAllText($marker,'keep')
    Assert-Rejected { Open-UpdateLock $appDir }
    Assert-Equal ([IO.File]::ReadAllText($marker)) 'keep'
    [IO.File]::WriteAllBytes($marker,[byte[]]@())
    foreach ($pass in 1..2) {
        $guard = Open-UpdateLock $appDir
        try {
            Assert-Equal $guard.IsAsync $false
            Assert-Rejected { Open-UpdateLock $appDir }
        } finally { $guard.Dispose() }
        Assert-Equal ([IO.File]::Exists($marker)) $false
    }
    $old = New-TestUpdate '1.5.0'
    $next = New-TestUpdate '1.5.1'
    Assert-Equal $next.Info.Notes[0] '업데이트 확인'
    foreach ($bad in @($next.Json.Replace('1.5.1','1.5.x'),($next.Json -replace '[0-9a-f]{64}','bad'),
        ($next.Json -replace '\[\s*"업데이트 확인"\s*\]','123'))) {
        Assert-Rejected { ConvertTo-UpdateInfo $bad }
    }
    foreach ($badNotes in '[]','["line\nbreak"]',('["'+('x'*241)+'"]'),('["x"'+(',"x"'*8)+']')) {
        $invalidManifest = $next.Json -replace '\[\s*"업데이트 확인"\s*\]',$badNotes
        Assert-Rejected { ConvertTo-UpdateInfo $invalidManifest }
    }
    [IO.File]::WriteAllBytes($app,$old.Bytes)
    [IO.File]::WriteAllText($stamp,'1.5.0')
    $broken = New-TestUpdate '1.5.1' 'if ('
    $noBom = New-TestUpdate '1.5.1' '' $false
    $mismatch = New-TestUpdate '1.5.2'
    $wrongInfo = ConvertTo-UpdateInfo ($mismatch.Json.Replace('1.5.2','1.5.1'))
    Assert-Rejected { Install-AppUpdate $appDir $next.Info $mismatch.Bytes }
    Assert-Rejected { Install-AppUpdate $appDir $broken.Info $broken.Bytes }
    Assert-Rejected { Install-AppUpdate $appDir $noBom.Info $noBom.Bytes }
    Assert-Rejected { Install-AppUpdate $appDir $wrongInfo $mismatch.Bytes }
    Assert-Equal (Get-FileHash -LiteralPath $app).Hash $old.Info.Sha256
    Assert-Equal ([IO.File]::ReadAllText($stamp).Trim()) '1.5.0'
    $null = Install-AppUpdate $appDir $next.Info $next.Bytes
    Assert-Equal (Get-FileHash -LiteralPath "$app.bak").Hash $old.Info.Sha256
    Assert-Equal ([IO.File]::ReadAllText($stamp).Trim()) '1.5.1'
    Assert-Rejected { Install-AppUpdate $appDir $old.Info $old.Bytes }
    Assert-Equal (Get-FileHash -LiteralPath $app).Hash $next.Info.Sha256
    [IO.File]::WriteAllBytes($app,$mismatch.Bytes)
    Assert-Rejected { Restore-AppUpdate $appDir $next.Info }
    Assert-Equal (Get-FileHash -LiteralPath $app).Hash $mismatch.Info.Sha256
    [IO.File]::WriteAllBytes($app,$next.Bytes)
    $null = Restore-AppUpdate $appDir $next.Info
    Assert-Equal (Get-FileHash -LiteralPath $app).Hash $old.Info.Sha256
    Assert-Equal ([IO.File]::ReadAllText($stamp).Trim()) '1.5.0'
    Assert-Equal ([IO.File]::ReadAllText($settingsFile)) '{"keep":true}'
    # Simulate two consecutive portable updates. The backup should always be the immediate predecessor.
    [IO.File]::Delete($stamp)
    Install-AppUpdate $appDir $next.Info $next.Bytes
    Install-AppUpdate $appDir $mismatch.Info $mismatch.Bytes
    Assert-Equal (Get-FileHash -LiteralPath "$app.bak").Hash $next.Info.Sha256
    Assert-Equal ([IO.File]::ReadAllText($stamp).Trim()) '1.5.2'
    # Exercise only the local search engine in this isolated fixture.
    $searchFixture = Join-Path $root 'search'
    $searchNested = Join-Path $searchFixture '작업 기록'
    [void][IO.Directory]::CreateDirectory($searchNested)
    foreach ($sampleName in '작업 기록\회계 보고서.PDF','작업 기록\회계 중간 보고서.pdf','작업 기록\자료.csv','페이지.pdf.txt','notes') {
        [IO.File]::WriteAllText((Join-Path $searchFixture $sampleName),'contentOnlyToken')
    }
    $localTestIndex = [JournalUI.LocalIndex]::new()
    function Start-TestIndex($scope) {
        $localTestIndex.Start([string[]]@($scope))
        $clock = [Diagnostics.Stopwatch]::StartNew()
        while ($localTestIndex.IsIndexing) {
            if ($clock.ElapsedMilliseconds -gt 5000) { throw 'Local indexing timed out' }
            Start-Sleep -Milliseconds 5
        }
        Assert-Equal $localTestIndex.Warning $null
    }
    function Read-TestPage($query,$limit=20,$offset=0) {
        $localTestIndex.Search($query,$limit,$offset)
        $clock = [Diagnostics.Stopwatch]::StartNew()
        while ($null -eq ($page = $localTestIndex.Poll())) {
            if ($clock.ElapsedMilliseconds -gt 5000) { throw "Local search timed out for $query" }
            Start-Sleep -Milliseconds 5
        }
        Assert-Equal $page.Error $null
        Assert-Equal ($localTestIndex.Poll()) $null
        return $page
    }
    try {
        Start-TestIndex $searchFixture
        Assert-Equal $localTestIndex.Indexed 6
        Assert-Equal (Read-TestPage 'file:').Total 5
        Assert-Equal (Read-TestPage 'folder: 작업').Folders[0] $true
        Assert-Equal (Read-TestPage '회계 보고서').Total 2
        Assert-Equal (Read-TestPage '"회계 보고서"').Paths[0] "$searchNested\회계 보고서.PDF"
        Assert-Equal (Read-TestPage 'ext:pdf;CSV').Total 3
        Assert-Equal (Read-TestPage '*.pdf').Total 2
        Assert-Equal (Read-TestPage 'path: 작업 ext:csv').Total 1
        Assert-Equal (Read-TestPage '작업 ext:csv').Total 0
        Assert-Equal (Read-TestPage 'contentOnlyToken').Total 0
        $secondPage = Read-TestPage '*' 2 4
        Assert-Equal $secondPage.Offset 4
        Assert-Equal $secondPage.Paths.Length 2
        Assert-Equal $secondPage.Total 6
        $localTestIndex.Search('notes',20)
        Assert-Equal (Read-TestPage '자료').Paths[0] "$searchNested\자료.csv"
        Start-TestIndex $searchNested
        Assert-Equal (Read-TestPage 'notes').Total 0
        if (!$SkipJunctionTest -and [IO.DriveInfo]::new([IO.Path]::GetPathRoot($root)).DriveFormat -eq 'NTFS') {
            $searchJunction = Join-Path $searchFixture 'linked'
            $null = New-Item -ItemType Junction -Path $searchJunction -Target $searchNested -ErrorAction Stop
            try {
                Start-TestIndex $searchFixture
                Assert-Equal (Read-TestPage '자료').Total 1
                Start-TestIndex $searchJunction
                Assert-Equal $localTestIndex.Indexed 0
            } finally { [IO.Directory]::Delete($searchJunction,$false) }
        }
    } finally { $localTestIndex.Dispose() }
    Assert-Equal $localTestIndex.IsIndexing $false
    # The same typed text must be literal on the Everything side, not a content command.
    Assert-Equal ([JournalUI.SearchFilter]::new('content:secret').ForEverything()) '"content:secret"'
    Assert-Equal ([JournalUI.SearchFilter]::new('자료 *.pdf').ForEverything()) 'file: ext:pdf "자료"'
    Assert-Equal ([JournalUI.SearchFilter]::new('path: 작업').ForEverything()) 'path:"작업"'
    # Search controls use an independent plan. Never call the PC-wide engine during tests.
    function Wait-SearchResult {
        $timer = [Diagnostics.Stopwatch]::StartNew()
        while ($script:Find.Waiting) {
            Read-SearchPage
            if ($timer.ElapsedMilliseconds -gt 5000) { throw 'Search panel timed out' }
            Start-Sleep -Milliseconds 5
        }
    }
    $selectedBefore=$List.CheckedItems.Count
    $originalFolder=$script:Downloads
    $null=$FindRows.Handle
    Set-SearchView $true
    Assert-Equal $script:Find.Engine $null
    Reset-SearchScope $searchFixture
    $FindInput.Text='회계'
    Start-NameSearch
    Wait-SearchResult
    Assert-Equal $FindRows.Items.Count 2
    $FindRows.Items[0].Selected=$true
    Assert-Equal (Get-SearchSelection).Parent $searchNested
    $FindInput.Text='이름없는항목'
    Start-NameSearch
    Wait-SearchResult
    Assert-Equal $FindRows.Items.Count 0
    Assert-Equal $FindReveal.Enabled $false
    $FindInput.Text='자료'
    Start-NameSearch
    Wait-SearchResult
    Assert-Equal $FindRows.Items.Count 1
    Assert-Equal $script:Downloads $originalFolder
    foreach ($sz in @($Form.MinimumSize,$originalSize)) {
        $Form.Size=$sz
        $Form.PerformLayout()
        $FindPanel.PerformLayout()
        Assert-Equal ($FindPath.Bounds.IntersectsWith($FindConnect.Bounds)) $false
        Assert-Equal ($FindNext.Bounds.IntersectsWith($FindCopy.Bounds)) $false
        Assert-Equal ($BtnSearch.Bounds.IntersectsWith($BtnFindFolder.Bounds)) $false
        Assert-Equal ($FindBox.Bounds.IntersectsWith($FindPC.Bounds)) $false
    }
    $FindInput.Text=''
    $script:Find.Kind=4
    Start-NameSearch
    Wait-SearchResult
    # Two PDFs, a CSV and a TXT file.
    Assert-Equal $FindRows.Items.Count 4
    Assert-Equal (($FindRows.Items | ForEach-Object { $_.SubItems[2].Text } | Sort-Object) -join ',') 'CSV,PDF,PDF,TXT'
    $completedIndex=$script:Find.Engine
    Set-SearchView $false
    Set-SearchView $true
    Wait-SearchResult
    Assert-Equal $script:Find.Engine $completedIndex
    Set-SearchView $false
    Stop-SearchIndex
    Assert-Equal $script:Find.Engine $null
    Assert-Equal $List.CheckedItems.Count $selectedBefore
    Assert-Equal $script:Downloads $originalFolder
    Assert-Equal ([IO.File]::Exists("$searchNested\자료.csv")) $true
    'PASS'
} finally {
    $Form.Dispose()
    if ((Split-Path $root -Parent) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and
        (Split-Path $root -Leaf) -match '^[0-9a-f-]{36}$') {
        Remove-Item -LiteralPath $root -Recurse -Force
    }
}
