# 다운로드 정리 - 이미지/영상/오디오를 모델 종류별로 세분화
# 삭제 없음 / 미리보기 후 실행 / 이동 내역 CSV 기록 / 마지막 정리 되돌리기 지원

param([switch]$LibraryOnly, [switch]$NoShow)
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
trap {
    if ($LibraryOnly -or $NoShow) { throw $_ }
    $errText = $_.Exception.Message + "`r`n" + $_.ScriptStackTrace
    try {
        $logPath = Join-Path ([Environment]::GetFolderPath('Desktop')) '다운로드정리-오류로그.txt'
        $errText | Set-Content -LiteralPath $logPath -Encoding UTF8
    } catch { }
    [void][System.Windows.Forms.MessageBox]::Show(
        "실행 중 오류가 났어요. 바탕화면에 오류로그를 남겼어요.`r`n`r`n" + $_.Exception.Message,
        '다운로드 정리 오류')
    break
}

# ---------- Downloads 경로 ----------
try {
    $script:Downloads = (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path
} catch {
    $script:Downloads = Join-Path $env:USERPROFILE 'Downloads'
}

$script:DefaultDownloads = $script:Downloads
$script:SettingsDir = Join-Path $env:LOCALAPPDATA 'DownloadsOrganizer'
$script:SettingsPath = Join-Path $script:SettingsDir 'settings.json'
try {
    if (Test-Path -LiteralPath $script:SettingsPath) {
        $saved = Get-Content -LiteralPath $script:SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($saved.TargetFolder -and (Test-Path -LiteralPath $saved.TargetFolder)) {
            $script:Downloads = $saved.TargetFolder
        }
    }
} catch { }

function Save-Settings {
    try {
        New-Item -ItemType Directory -Path $script:SettingsDir -Force | Out-Null
        @{ TargetFolder = $script:Downloads } | ConvertTo-Json |
            Set-Content -LiteralPath $script:SettingsPath -Encoding UTF8
    } catch { }
}

# ---------- 확장자 분류 ----------
$ImageExt = @('.jpg','.jpeg','.png','.gif','.webp','.bmp','.tif','.tiff','.heic','.heif','.avif','.svg','.ico','.raw','.cr2','.cr3','.nef','.arw','.dng')
$VideoExt = @('.mp4','.mov','.mkv','.avi','.webm','.wmv','.flv','.m4v','.mpg','.mpeg','.3gp','.mts','.m2ts')
$AudioExt = @('.mp3','.wav','.flac','.aac','.ogg','.m4a','.wma','.aiff','.opus','.mid','.midi')

$OtherCategories = [ordered]@{
    '04_문서'                = @('.pdf','.doc','.docx','.xls','.xlsx','.ppt','.pptx','.hwp','.hwpx','.txt','.md','.rtf','.odt','.ods','.odp','.csv','.epub')
    '05_AI모델-워크플로'     = @('.safetensors','.ckpt','.pt','.pth','.onnx','.gguf','.vae','.lora','.embedding')
    '06_디자인-편집프로젝트' = @('.psd','.ai','.indd','.fig','.xd','.sketch','.prproj','.aep','.drp','.blend','.max','.ma','.mb','.c4d','.obj','.fbx','.stl','.glb','.gltf')
    '07_압축파일'            = @('.zip','.rar','.7z','.tar','.gz','.bz2','.xz','.zst','.iso','.img')
    '08_설치파일'            = @('.exe','.msi','.msix','.appx','.dmg','.pkg','.deb','.rpm','.apk')
    '09_폰트'                = @('.ttf','.otf','.woff','.woff2','.eot')
    '10_코드-데이터'         = @('.py','.js','.ts','.tsx','.jsx','.html','.htm','.css','.json','.xml','.yaml','.yml','.toml','.ini','.sh','.ps1','.ipynb','.sql','.db','.sqlite')
}

# ---------- 모델 판별 규칙 (파일명 기준, 위에서부터 먼저 맞는 것) ----------
$ImageModels = @(
    @{ Name = 'Midjourney'; Pattern = '(?i)^.+_.+_[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}_[0-3](?: \(\d+\))?$' }
    @{ Name = 'PixVerse'; Pattern = '(?i)^pixverse[-_ ]' }
    @{ Name = '캡처-사진';            Pattern = '(?i)screenshot|screen[\s_-]?shot|스크린샷|캡처|capture|kakaotalk|^img_|^dsc|^pxl_|사진' }
    @{ Name = 'Nano Banana';          Pattern = '(?i)nano[\s_-]?banana|nanobanana|\bnb3\b|gemini.*(image|img)' }
    @{ Name = 'Midjourney';           Pattern = '(?i)midjourney|\bmj\b|mj[-_]|--v[0-9]' }
    @{ Name = 'FLUX';                 Pattern = '(?i)flux' }
    @{ Name = 'Ideogram';             Pattern = '(?i)ideogram' }
    @{ Name = 'DALL-E-ChatGPT';       Pattern = '(?i)dall[\s_-]?e|chatgpt|openai|gpt[\s_-]?image|gpt-4o.*image' }
    @{ Name = 'Imagen';               Pattern = '(?i)imagen' }
    @{ Name = 'Seedream';             Pattern = '(?i)seedream' }
    @{ Name = 'Qwen Image';           Pattern = '(?i)qwen' }
    @{ Name = 'Stable Diffusion-ComfyUI'; Pattern = '(?i)comfy|stable[\s_-]?diffusion|sdxl|sd3|automatic1111|a1111|invokeai' }
    @{ Name = 'Firefly';              Pattern = '(?i)firefly' }
    @{ Name = 'Leonardo';             Pattern = '(?i)leonardo' }
    @{ Name = 'Recraft';              Pattern = '(?i)recraft' }
    @{ Name = 'Krea';                 Pattern = '(?i)krea' }
    @{ Name = 'Higgsfield';           Pattern = '(?i)higgsfield' }
    @{ Name = 'Grok';                 Pattern = '(?i)grok' }
    @{ Name = 'Freepik-Magnific';     Pattern = '(?i)freepik|magnific' }
    @{ Name = 'Topaz-업스케일';       Pattern = '(?i)topaz|upscale|업스케일' }
    @{ Name = 'HiDream';              Pattern = '(?i)hidream' }
    @{ Name = 'Chroma';               Pattern = '(?i)chroma' }
    @{ Name = 'Reve';                 Pattern = '(?i)\breve\b' }
    @{ Name = 'Sana';                 Pattern = '(?i)\bsana\b' }
    @{ Name = 'Kolors';               Pattern = '(?i)kolors' }
    @{ Name = 'Hunyuan Image';        Pattern = '(?i)hunyuan' }
    @{ Name = 'PixArt';               Pattern = '(?i)pixart' }
    @{ Name = 'Wand Vega';            Pattern = '(?i)wand[\s_-]?vega|\bvega\b' }
    @{ Name = 'MAGI';                 Pattern = '(?i)\bmagi\b|magi[-_]' }
    @{ Name = 'Kling';                Pattern = '(?i)kling' }
    @{ Name = 'Runway';               Pattern = '(?i)runway' }
    @{ Name = 'Wan';                  Pattern = '(?i)\bwan\b|wan2|happyw[ae]n' }
    @{ Name = 'Hailuo-MiniMax';       Pattern = '(?i)hailuo|minimax' }
    @{ Name = 'Dreamina';             Pattern = '(?i)dreamina|jimeng' }
    @{ Name = 'Seedance';             Pattern = '(?i)seedance' }
)

$VideoModels = @(
    @{ Name = '화면녹화';             Pattern = '(?i)screen[\s_-]?recording|화면녹화|녹화|bandicam|\bobs\b' }
    @{ Name = 'SNS-다운로드';         Pattern = '(?i)instagram|reels|tiktok|youtube|yt-dlp|인스타|릴스|틱톡|유튜브' }
    @{ Name = 'HappyWan';             Pattern = '(?i)happyw[ae]n|happy[\s_-]?wan' }
    @{ Name = 'Wan';                  Pattern = '(?i)\bwan\b|wan2|wan[\s_-]?video' }
    @{ Name = 'Kling';                Pattern = '(?i)kling' }
    @{ Name = 'Runway';               Pattern = '(?i)runway|gen-?[34]' }
    @{ Name = 'Veo';                  Pattern = '(?i)\bveo\b|veo[0-9]' }
    @{ Name = 'Sora';                 Pattern = '(?i)sora' }
    @{ Name = 'FLUX Video';           Pattern = '(?i)flux' }
    @{ Name = 'Seedance';             Pattern = '(?i)seedance' }
    @{ Name = 'Hailuo-MiniMax';       Pattern = '(?i)hailuo|minimax' }
    @{ Name = 'Pika';                 Pattern = '(?i)pika' }
    @{ Name = 'Luma-Dream Machine';   Pattern = '(?i)luma|dream[\s_-]?machine' }
    @{ Name = 'Vidu';                 Pattern = '(?i)vidu' }
    @{ Name = 'PixVerse';             Pattern = '(?i)pixverse' }
    @{ Name = 'Higgsfield';           Pattern = '(?i)higgsfield' }
    @{ Name = 'Midjourney Video';     Pattern = '(?i)midjourney|\bmj\b' }
    @{ Name = 'Grok';                 Pattern = '(?i)grok' }
    @{ Name = 'LTX';                  Pattern = '(?i)\bltx\b|ltx-video' }
    @{ Name = 'Hunyuan';              Pattern = '(?i)hunyuan' }
    @{ Name = 'CogVideo-Mochi';       Pattern = '(?i)cogvideo|mochi' }
    @{ Name = 'Agnes';                Pattern = '(?i)agnes' }
    @{ Name = 'ComfyUI-로컬생성';     Pattern = '(?i)comfy|stable[\s_-]?diffusion|sdxl' }
    @{ Name = 'MAGI';                 Pattern = '(?i)\bmagi\b|magi[-_]' }
    @{ Name = 'Wand Vega';            Pattern = '(?i)wand[\s_-]?vega|\bvega\b' }
    @{ Name = 'SkyReels';             Pattern = '(?i)skyreels' }
    @{ Name = 'FramePack';            Pattern = '(?i)framepack' }
    @{ Name = 'Cosmos';               Pattern = '(?i)cosmos' }
    @{ Name = 'Kandinsky';            Pattern = '(?i)kandinsky' }
    @{ Name = 'AnimateDiff';          Pattern = '(?i)animatediff' }
    @{ Name = 'Stable Video Diffusion'; Pattern = '(?i)stable[\s_-]?video|\bsvd\b' }
    @{ Name = 'Open-Sora-StepVideo';  Pattern = '(?i)open[\s_-]?sora|stepvideo' }
    @{ Name = 'Pyramid Flow-Allegro'; Pattern = '(?i)pyramid[\s_-]?flow|allegro' }
    @{ Name = 'Dreamina';             Pattern = '(?i)dreamina|jimeng' }
    @{ Name = 'Haiper-Morph-Genmo';   Pattern = '(?i)haiper|\bmorph\b|genmo' }
    @{ Name = '편집본';               Pattern = '(?i)capcut|premiere|davinci|final[\s_-]?cut|편집|export' }
    @{ Name = 'Nano Banana';          Pattern = '(?i)nano[\s_-]?banana|nanobanana' }
    @{ Name = 'Ideogram';             Pattern = '(?i)ideogram' }
    @{ Name = 'DALL-E-ChatGPT';       Pattern = '(?i)dall[\s_-]?e|chatgpt|openai' }
    @{ Name = 'Imagen';               Pattern = '(?i)imagen' }
    @{ Name = 'Seedream';             Pattern = '(?i)seedream' }
    @{ Name = 'Qwen';                 Pattern = '(?i)qwen' }
    @{ Name = 'Firefly';              Pattern = '(?i)firefly' }
    @{ Name = 'Krea';                 Pattern = '(?i)krea' }
)

$AudioModels = @(
    @{ Name = 'Suno';                 Pattern = '(?i)suno' }
    @{ Name = 'Udio';                 Pattern = '(?i)(?<![a-z0-9])udio(?![a-z])' }
    @{ Name = 'ElevenLabs';           Pattern = '(?i)elevenlabs|eleven[\s_-]?labs' }
    @{ Name = 'Fish Audio';           Pattern = '(?i)fish[\s_-]?audio|fish-audio' }
    @{ Name = 'Lyria';                Pattern = '(?i)lyria' }
    @{ Name = 'Stable Audio';         Pattern = '(?i)stable[\s_-]?audio' }
    @{ Name = 'MusicGen-AudioCraft';  Pattern = '(?i)musicgen|audiocraft' }
    @{ Name = 'Mureka';               Pattern = '(?i)mureka' }
    @{ Name = 'Riffusion-ACE-Step';   Pattern = '(?i)riffusion|ace[\s_-]?step|diffrhythm' }
    @{ Name = '보이스-TTS';           Pattern = '(?i)\btts\b|voice|narration|내레이션|보이스|음성|speech' }
    @{ Name = '효과음-SFX';           Pattern = '(?i)\bsfx\b|sound[\s_-]?effect|효과음' }
    @{ Name = 'BGM-음악';             Pattern = '(?i)\bbgm\b|music|song|노래|음악|instrumental' }
    @{ Name = 'YuE-SongGen';          Pattern = '(?i)\byue\b|songgen' }
    @{ Name = 'Bark-XTTS-CosyVoice';  Pattern = '(?i)\bbark\b|xtts|cosyvoice|gpt-sovits|\brvc\b' }
    @{ Name = 'AudioLDM';             Pattern = '(?i)audioldm' }
    @{ Name = 'MiniMax Music';        Pattern = '(?i)minimax.*music|music.*minimax' }
    @{ Name = '녹음';                 Pattern = '(?i)recording|녹음|voice[\s_-]?memo' }
)

$KnownRoots = @('01_이미지','02_영상','03_오디오','04_문서','05_AI모델-워크플로','06_디자인-편집프로젝트','07_압축파일','08_설치파일','09_폰트','10_코드-데이터','99_기타')
$SkipExtensions = @('.crdownload','.part','.tmp','.download','.opdownload')
$SkipNames = @('desktop.ini','DownloadsOrganizer.ps1','Organize-Downloads.ps1','Organize-Downloads.bat')

# Read only metadata segments. Never decode compressed pixels as text.
function Read-ImageMetadata($stream, $ext) {
    $reader = [IO.BinaryReader]::new($stream)
    $header = [BitConverter]::ToString($reader.ReadBytes(12))
    $png = $header.StartsWith('89-50-4E-47-0D-0A-1A-0A')
    $jpeg = $header.StartsWith('FF-D8-FF')
    $webp = $header -like '52-49-46-46-*-57-45-42-50'
    if ($png) { $stream.Position = 8 }
    elseif ($jpeg) { $stream.Position = 2 }
    elseif (!$webp) {
        if ($ext -eq '.svg') {
            $stream.Position = 0
            $xml = [Text.Encoding]::UTF8.GetString($reader.ReadBytes(256KB))
            return ([regex]::Matches($xml,'(?is)<metadata\b.*?</metadata>').Value -join "`n")
        }
        return ''
    }
    $parts = [Collections.Generic.List[string]]::new()
    $budget = 4MB
    for ($i=0; $i -lt 8192 -and $stream.Position + 8 -le $stream.Length; $i++) {
        $pad = 0
        if ($png) {
            $len = [Net.IPAddress]::NetworkToHostOrder($reader.ReadInt32())
            $type = [Text.Encoding]::ASCII.GetString($reader.ReadBytes(4))
            if ($type -ceq 'IEND') { break }
            $keep = $type -cin @('tEXt','iTXt','zTXt','eXIf','caBX')
            $pad = 4
        } elseif ($jpeg) {
            if ($reader.ReadByte() -ne 255) { break }
            $marker = $reader.ReadByte()
            if ($marker -in 218,217) { break }
            $len = 256 * [int]$reader.ReadByte() + $reader.ReadByte() - 2
            $keep = $marker -in 225,235,237,254
        } else {
            $type = [Text.Encoding]::ASCII.GetString($reader.ReadBytes(4))
            $len = $reader.ReadInt32()
            $keep = $type -cin @('EXIF','XMP ','C2PA')
            $pad = $len % 2
        }
        $next = $stream.Position + $len + $pad
        if ($len -lt 0 -or $next -gt $stream.Length) { break }
        if ($keep -and $len -gt 0 -and $len -le $budget) {
            $budget -= $len
            $data = $reader.ReadBytes($len)
            if ($png -and $type -in 'zTXt','iTXt') {
                $zero = [Array]::IndexOf($data,[byte]0)
                if ($zero -ge 0 -and ($type -eq 'zTXt' -or $data[$zero+1] -eq 1)) {
                    $start = $zero + 2
                    if ($type -eq 'iTXt') {
                        $start++
                        for ($j=0;$j -lt 2;$j++) { $start = 1 + [Array]::IndexOf($data,[byte]0,$start) }
                    }
                    $start += 2
                    try {
                        $ms = [IO.MemoryStream]::new($data,$start,($len-$start))
                        $zip = [IO.Compression.DeflateStream]::new($ms,[IO.Compression.CompressionMode]::Decompress)
                        try {
                            $buf = [byte[]]::new([Math]::Min(1048576,$budget))
                            $n = 0
                            while ($n -lt $buf.Length) {
                                $read = $zip.Read($buf,$n,($buf.Length-$n))
                                if (!$read) { break }
                                $n += $read
                            }
                            $budget -= $n
                            $parts.Add([Text.Encoding]::UTF8.GetString($buf,0,$n))
                        } finally { $zip.Dispose() }
                    } catch {}
                    $stream.Position = $next
                    continue
                }
            }
            $parts.Add([Text.Encoding]::UTF8.GetString($data))
        }
        $stream.Position = $next
    }
    return ($parts -join "`n")
}

function Get-ImageOrigin($File) {
    # Only exact hostnames, never store the URL or inspect query strings.
    try {
        $zone = Get-Content -LiteralPath $File.FullName -Stream Zone.Identifier -Raw -ErrorAction Stop
        foreach ($m in [regex]::Matches($zone,'(?im)^(?:ReferrerUrl|HostUrl)=(https?://[^\s]+)')) {
            switch (([uri]$m.Groups[1].Value).DnsSafeHost) {
                { $_ -in 'www.midjourney.com','midjourney.com','cdn.midjourney.com' } { return 'Midjourney' }
                'hailuoai.video' { return 'Hailuo-MiniMax' }
                'grok.com' { return 'Grok' }
                'chatgpt.com' { return 'DALL-E-ChatGPT' }
                'www.recraft.ai' { return 'Recraft' }
                'app.pixverse.ai' { return 'PixVerse' }
                'kling.ai' { return 'Kling' }
                'dreamina.capcut.com' { return 'Dreamina' }
            }
        }
    } catch {}
}

function Get-MetadataText($File) {
    try {
        $ext = $File.Extension.ToLowerInvariant()
        $isImage = $ImageExt -contains $ext
        $stream = [System.IO.File]::OpenRead($File.FullName)
        try {
            if ($isImage) { return Read-ImageMetadata $stream $ext }
            $chunk = 2097152
            $headLen = [int][Math]::Min($stream.Length, $chunk)
            $head = New-Object byte[] $headLen
            [void]$stream.Read($head, 0, $headLen)
            $bytes = $head
            if ($stream.Length -gt ($chunk * 2)) {
                $tail = New-Object byte[] $chunk
                [void]$stream.Seek(-$chunk, [System.IO.SeekOrigin]::End)
                [void]$stream.Read($tail, 0, $chunk)
                $bytes = $head + $tail
            }
        } finally { $stream.Dispose() }
        $ascii = [System.Text.Encoding]::GetEncoding(28591).GetString($bytes)
        $strings = [regex]::Matches($ascii, '[\x20-\x7e]{6,}') | ForEach-Object { $_.Value }
        $text = ($strings -join "`n")
        if ($AudioExt -contains $ext) {
            $utf16 = [System.Text.Encoding]::Unicode.GetString($bytes)
            $strings16 = [regex]::Matches($utf16, '[ -~가-힣]{4,}') | ForEach-Object { $_.Value }
            $text = $text + "`n" + ($strings16 -join "`n")
        }
        return $text
    } catch { return '' }
}

# 메타데이터에서만 쓰는 엄격한 판별 패턴 (프롬프트 속 단어 오탐 방지)
$DistinctiveModels = @(
    @{ Name = 'Nano Banana';    Pattern = '(?i)nano[\s_-]?banana|nanobanana|gemini[\s_-]?(image|flash image|pro image)' }
    @{ Name = 'Midjourney';     Pattern = '(?i)midjourney' }
    @{ Name = 'FLUX';           Pattern = '(?i)flux[\s._-]?([0-9]|dev|pro|kontext|schnell|video)|black forest labs' }
    @{ Name = 'Ideogram';       Pattern = '(?i)ideogram' }
    @{ Name = 'DALL-E-ChatGPT'; Pattern = '(?i)dall[\s_-]?e|openai|chatgpt|gpt[\s_-]?image|gpt-4o' }
    @{ Name = 'Leonardo';       Pattern = '(?i)leonardo[\s_-]?(ai|phoenix|alchemy|diffusion)' }
    @{ Name = 'Recraft';        Pattern = '(?i)recraft[\s_-]?ai|recraft\.ai' }
    @{ Name = 'Imagen';         Pattern = '(?i)imagen[\s_-]?[0-9]|google imagen' }
    @{ Name = 'Seedream';       Pattern = '(?i)seedream' }
    @{ Name = 'Seedance';       Pattern = '(?i)seedance' }
    @{ Name = 'Qwen';           Pattern = '(?i)qwen[\s_-]?(image|video)' }
    @{ Name = 'Stable Diffusion-ComfyUI'; Pattern = '(?i)comfyui|stable[\s_-]?diffusion|sdxl' }
    @{ Name = 'Firefly';        Pattern = '(?i)adobe firefly|firefly' }
    @{ Name = 'Kling';          Pattern = '(?i)klingai|kling[\s_-]?(ai|video|image|[0-9])|kuaishou' }
    @{ Name = 'Runway';         Pattern = '(?i)runwayml|runway[\s_-]?(gen|ai)' }
    @{ Name = 'HappyWan';       Pattern = '(?i)happyw[ae]n' }
    @{ Name = 'Wan';            Pattern = '(?i)wan2[\s._]?[0-9]|wan[\s_-]?video|alibaba.*wan' }
    @{ Name = 'Veo';            Pattern = '(?i)veo[\s_-]?[0-9]|google veo' }
    @{ Name = 'Sora';           Pattern = '(?i)openai sora|\bsora[\s_-]?[0-9]' }
    @{ Name = 'Hailuo-MiniMax'; Pattern = '(?i)hailuo|minimax' }
    @{ Name = 'Pika';           Pattern = '(?i)pika[\s_-]?(labs|ai|[0-9])' }
    @{ Name = 'Luma-Dream Machine'; Pattern = '(?i)luma[\s_-]?ai|dream[\s_-]?machine' }
    @{ Name = 'Vidu';           Pattern = '(?i)vidu[\s_-]?(ai|[0-9])' }
    @{ Name = 'PixVerse';       Pattern = '(?i)pixverse' }
    @{ Name = 'Higgsfield';     Pattern = '(?i)higgsfield' }
    @{ Name = 'SkyReels';       Pattern = '(?i)skyreels' }
    @{ Name = 'FramePack';      Pattern = '(?i)framepack' }
    @{ Name = 'Dreamina';       Pattern = '(?i)dreamina|jimeng' }
    @{ Name = 'MAGI';           Pattern = '(?i)magi[\s_-]?[0-9]|sand[\s_-]?ai' }
    @{ Name = 'Wand Vega';      Pattern = '(?i)wand[\s_-]?vega' }
    @{ Name = 'Grok';           Pattern = '(?i)grok[\s_-]?(ai|image|video)|(?<![a-z0-9])x\.?ai(?![a-z0-9])' }
    @{ Name = 'Krea';           Pattern = '(?i)krea[\s_-]?ai' }
    @{ Name = 'Suno';           Pattern = '(?i)suno[\s_-]?(ai|music)' }
    @{ Name = 'Udio';           Pattern = '(?i)(?<![a-z0-9])udio(?![a-z])' }
    @{ Name = 'ElevenLabs';     Pattern = '(?i)elevenlabs|eleven[\s_-]?labs' }
    @{ Name = 'Fish Audio';     Pattern = '(?i)fish[\s_-]?audio' }
    @{ Name = 'Lyria';          Pattern = '(?i)lyria' }
    @{ Name = 'Stable Audio';   Pattern = '(?i)stable[\s_-]?audio' }
    @{ Name = 'Mureka';         Pattern = '(?i)mureka' }
    @{ Name = 'HiDream';        Pattern = '(?i)hidream' }
    @{ Name = 'Chroma';         Pattern = '(?i)chroma[\s_-]?(ai|model|diffusion)' }
    @{ Name = 'Kolors';         Pattern = '(?i)kolors' }
    @{ Name = 'Hunyuan';        Pattern = '(?i)hunyuan' }
    @{ Name = 'PixArt';         Pattern = '(?i)pixart' }
    @{ Name = 'Cosmos';         Pattern = '(?i)nvidia cosmos|cosmos[\s_-]?(world|video|predict)' }
    @{ Name = 'Kandinsky';      Pattern = '(?i)kandinsky' }
    @{ Name = 'AnimateDiff';    Pattern = '(?i)animatediff' }
    @{ Name = 'LTX';            Pattern = '(?i)ltx[\s_-]?video|ltxv' }
    @{ Name = 'CogVideo-Mochi'; Pattern = '(?i)cogvideo|genmo mochi' }
    @{ Name = 'Agnes';          Pattern = '(?i)agnes[\s_-]?(ai|video)' }
    @{ Name = 'Topaz-업스케일'; Pattern = '(?i)topaz[\s_-]?(ai|labs|photo|video|gigapixel)' }
    @{ Name = 'Freepik-Magnific'; Pattern = '(?i)freepik|magnific[\s_-]?ai' }
    @{ Name = 'Canva';          Pattern = '(?i)canva[\s_-]?(ai|magic)' }
    @{ Name = 'Bing-Microsoft Designer'; Pattern = '(?i)bing image creator|microsoft designer' }
    @{ Name = 'Meta AI';        Pattern = '(?i)meta[\s_-]?ai|imagine with meta' }
    @{ Name = 'YuE-SongGen';    Pattern = '(?i)\byue\b|songgen' }
    @{ Name = 'Bark-XTTS-CosyVoice'; Pattern = '(?i)xtts|cosyvoice|gpt-sovits|suno bark' }
    @{ Name = 'AudioLDM';       Pattern = '(?i)audioldm' }
    @{ Name = 'Riffusion-ACE-Step'; Pattern = '(?i)riffusion|ace[\s_-]?step|diffrhythm' }
    @{ Name = 'MusicGen-AudioCraft'; Pattern = '(?i)musicgen|audiocraft' }
)

$ModelKeywords = @('banana','midjourney','flux','ideogram','dall','openai','imagen','seed','qwen','comfy','firefly','kling','runway','wan','veo','sora','hailuo','minimax','pika','luma','vidu','pixverse','higgsfield','skyreels','framepack','dreamina','magi','vega','grok','krea','suno','udio','eleven','fish','lyria','mureka','leonardo','recraft','gemini','bing','meta','hidream','chroma','kolors','hunyuan','cosmos','kandinsky','animatediff','topaz','freepik','magnific','canva','ltx','cogvideo','mochi','agnes','pixart','yue','songgen','xtts','cosyvoice','audioldm','riffusion','musicgen','chatgpt','xai','x.ai','sdxl','stable','jimeng','kuaishou','alibaba','adobe','google','microsoft')
function Test-ModelKeyword($Text) {
    $lower = $Text.ToLowerInvariant()
    foreach ($kw in $ModelKeywords) {
        if ($lower.Contains($kw)) { return $true }
    }
    return $false
}

function Find-ModelInText($Text) {
    if (-not (Test-ModelKeyword $Text)) { return '' }
    foreach ($rule in $DistinctiveModels) {
        if ($Text -match $rule.Pattern) { return $rule.Name }
    }
    return ''
}

# 생성자 필드(C2PA softwareAgent, CreatorTool 등) 안에서만 쓰는 넓은 패턴.
# 필드 값이 "Gemini", "Grok", "Luma"처럼 모델명 단독으로 적히는 경우가 많아서,
# 프롬프트 오탐이 없는 이 맥락에서만 단독 표기를 인정한다.
$StrongContextModels = @(
    @{ Name = 'Bing-Microsoft Designer'; Pattern = '(?i)bing image creator|microsoft designer|designer\.microsoft' }
    @{ Name = 'Meta AI';          Pattern = '(?i)meta[\s_-]?ai|imagine with meta' }
    @{ Name = 'Nano Banana';      Pattern = '(?i)\bgemini\b' }
    @{ Name = 'DALL-E-ChatGPT';   Pattern = '(?i)gpt[\s_-]?(image|4o|5)' }
    @{ Name = 'FLUX';             Pattern = '(?i)\bflux\b' }
    @{ Name = 'Imagen';           Pattern = '(?i)\bimagen\b' }
    @{ Name = 'Grok';             Pattern = '(?i)\bgrok\b' }
    @{ Name = 'Luma-Dream Machine'; Pattern = '(?i)\bluma\b' }
    @{ Name = 'Vidu';             Pattern = '(?i)\bvidu\b' }
    @{ Name = 'Runway';           Pattern = '(?i)\brunway\b' }
    @{ Name = 'Pika';             Pattern = '(?i)\bpika\b' }
    @{ Name = 'Krea';             Pattern = '(?i)\bkrea\b' }
    @{ Name = 'Leonardo';         Pattern = '(?i)\bleonardo\b' }
    @{ Name = 'Recraft';          Pattern = '(?i)\brecraft\b' }
    @{ Name = 'Suno';             Pattern = '(?i)\bsuno\b' }
    @{ Name = 'Kling';            Pattern = '(?i)\bkling\b' }
    @{ Name = 'Wan';              Pattern = '(?i)\bwan\b' }
)

function Find-ModelInStrongText($Text) {
    foreach ($rule in $StrongContextModels) {
        if ($Text -match $rule.Pattern) { return $rule.Name }
    }
    return (Find-ModelInText $Text)
}

function Get-MetadataModelFromText($File, $Rules, $meta) {
    if (-not $meta) { return $null }

    if ($meta -match 'ContentProducer"\s*:\s*"MiniMax"') {
        return @{ Model = 'Hailuo-MiniMax'; Source = '제작자 태그' }
    }
    if ($meta -match 'Made with Google AI') {
        return @{ Model = 'Google AI'; Source = '제작자 태그' }
    }
    # 1) 워크플로 안 체크포인트 파일명
    foreach ($m in [regex]::Matches($meta, '(?i)[A-Za-z0-9._-]+\.(safetensors|ckpt|gguf)')) {
        $found = Find-ModelInText $m.Value
        if ($found) { return @{ Model = $found; Source = '체크포인트' } }
        foreach ($rule in $Rules) {
            if ($m.Value -match $rule.Pattern) { return @{ Model = $rule.Name; Source = '체크포인트' } }
        }
    }

    # 2) 강한 근거 키: C2PA claim_generator/softwareAgent, EXIF/XMP CreatorTool·Software, 인코더 태그
    # C2PA(CBOR)는 키와 값이 바이너리로 끊겨 서로 다른 줄에 오므로 줄바꿈을 넘어 300자까지 본다.
    $strongKeys = 'claim_generator|softwareAgent|software_agent|CreatorTool|creator_tool|Software|encoder|model_name|generator|digitalSourceType|trainedAlgorithmicMedia|content_credentials|c2pa|producedBy|photoshop:Credit|dc:creator|quicktime.software|encoding_tool|Writing application|muxing application'
    foreach ($m in [regex]::Matches($meta, "(?is)($strongKeys).{0,300}")) {
        $found = Find-ModelInStrongText $m.Value
        if ($found) {
            $source = if ($m.Value -match '(?i)c2pa|claim_generator|softwareAgent') { 'C2PA' } else { 'EXIF/XMP' }
            return @{ Model = $found; Source = $source }
        }
    }

    # 3) "generated/created with 모델" 문구
    foreach ($m in [regex]::Matches($meta, '(?i)(generated|created|made) (with|by|using)[^\n]{0,120}')) {
        $found = Find-ModelInText $m.Value
        if ($found) { return @{ Model = $found; Source = '생성 정보' } }
    }

    # 4) 엄격 패턴으로 전체 메타데이터 검색
    $found = Find-ModelInText $meta
    if ($found) { return @{ Model = $found; Source = '메타데이터' } }
    return $null
}


$script:ExifTool = $null
foreach ($candidate in @(
    (Join-Path $PSScriptRoot 'exiftool.exe'),
    (Join-Path $env:LOCALAPPDATA 'DownloadsOrganizer\exiftool.exe')
)) {
    if ($candidate -and (Test-Path -LiteralPath $candidate)) { $script:ExifTool = $candidate; break }
}
if (-not $script:ExifTool) {
    $cmd = Get-Command exiftool.exe -ErrorAction SilentlyContinue
    if ($cmd) { $script:ExifTool = $cmd.Source }
}

function Get-MetadataModel($File, $Rules) {
    $result = Get-MetadataModelFromText $File $Rules (Get-MetadataText $File)
    if ($result) { return $result }
    # ExifTool이 설치돼 있으면 미상 파일에만 정식 파서로 한 번 더 확인
    if ($script:ExifTool) {
        try {
            $json = & $script:ExifTool -json -s -Software -CreatorTool -Credit -Artist -Copyright -Encoder -Model -Comment -Description -- $File.FullName 2>$null
            if ($json) {
                $tags = ($json -join "`n") | ConvertFrom-Json
                $values = foreach ($key in 'Software','CreatorTool','Credit','Artist','Copyright','Encoder','Model') { $tags.$key }
                $found = Find-ModelInStrongText ($values -join "`n")
                if ($found) { return @{ Model = $found; Source = 'ExifTool' } }
            }
        } catch { }
    }
    return $null
}

function Get-ModelName($File, $Rules) {
    foreach ($rule in $Rules) {
        if ($File.BaseName -match $rule.Pattern) { return $rule.Name }
    }
    return ''
}

function Get-Destination($File) {
    $ext = $File.Extension.ToLowerInvariant()
    $media = $null
    if ($ImageExt -contains $ext) { $media = @{ Folder = '01_이미지'; Rules = $ImageModels } }
    elseif ($VideoExt -contains $ext) { $media = @{ Folder = '02_영상'; Rules = $VideoModels } }
    elseif ($AudioExt -contains $ext) { $media = @{ Folder = '03_오디오'; Rules = $AudioModels } }

    if ($media) {
        $model = Get-ModelName $File $media.Rules
        if ($ext -in $ImageExt) {
            $basis = '파일명'
            if (!$model) {
                $model = Get-ImageOrigin $File
                $basis = '다운로드 출처'
            }
            if ($model) {
                $text = Get-MetadataText $File
                $producer = if ($text -match 'ContentProducer"\s*:\s*"MiniMax"|Made with Google AI') {
                    Get-MetadataModelFromText $File $media.Rules $text
                }
                if ($producer -and $producer.Model -ne $model -and
                    !($producer.Model -eq 'Google AI' -and $model -in 'Nano Banana','Imagen')) {
                    $basis = "확인 필요 · $($producer.Model)"
                }
                return @{ Dest = "01_이미지\$model"; Basis = $basis }
            }
        }
        if ($model) { return @{ Dest = "$($media.Folder)\$model"; Basis = '파일명' } }
        $metaResult = Get-MetadataModel $File $media.Rules
        if ($metaResult -and $ext -in $ImageExt -and
            $metaResult.Model -notin ($ImageModels.Name + @('Google AI','Qwen','Hunyuan','Meta AI','Bing-Microsoft Designer','Canva','Kandinsky'))) {
            $metaResult = $null
        }
        if ($metaResult) {
            # 파일명 판별 폴더명과 통일해 같은 모델이 두 폴더로 갈라지지 않게 한다
            $metaModel = $metaResult.Model
            if ($media.Folder -eq '01_이미지' -and $metaModel -eq 'Qwen') { $metaModel = 'Qwen Image' }
            if ($media.Folder -eq '02_영상' -and $metaModel -eq 'FLUX') { $metaModel = 'FLUX Video' }
            if ($media.Folder -eq '02_영상' -and $metaModel -eq 'Midjourney') { $metaModel = 'Midjourney Video' }
            return @{ Dest = "$($media.Folder)\$metaModel"; Basis = "메타데이터($($metaResult.Source))" }
        }
        return @{ Dest = "$($media.Folder)\99_모델미상"; Basis = '미상' }
    }
    if ($File.Name -match '(?i)comfy|workflow|lora|checkpoint') {
        return @{ Dest = '05_AI모델-워크플로'; Basis = '파일명' }
    }
    foreach ($cat in $OtherCategories.Keys) {
        if ($OtherCategories[$cat] -contains $ext) { return @{ Dest = $cat; Basis = '확장자' } }
    }
    return @{ Dest = '99_기타'; Basis = '미상' }
}

function Format-Size($Bytes) {
    if ($Bytes -ge 1GB) { return ('{0:N1} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N0} KB' -f ($Bytes / 1KB)) }
    return "$Bytes B"
}

# ---------- 화면 ----------
function Get-RelativeDestination($Dest, $Root) {
    $category, $leaf = $Dest -split '\\',2
    if ($category -eq (Split-Path -Leaf $Root)) {
        if ($leaf) { return $leaf }
        return ''
    }
    return $Dest
}

if ($LibraryOnly) { return }

# Journal palette and native controls. Keep the launcher update self-contained.
if (!('JournalUI.Pill' -as [type])) {
Add-Type -ReferencedAssemblies System.Drawing,System.Windows.Forms -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace JournalUI {
    public static class PaintKit {
        [DllImport("gdi32.dll")]
        public static extern IntPtr AddFontMemResourceEx(byte[] data, uint length, IntPtr reserved, out uint count);
        [DllImport("dwmapi.dll")]
        public static extern int DwmSetWindowAttribute(IntPtr handle,int attribute,ref int value,int size);
        public static Color Hex(string s) { return ColorTranslator.FromHtml(s); }
        public static readonly Color Bg=Hex("#171420"), Panel=Hex("#221F2D"),
            Ink=Hex("#F6F4FC"), Soft=Hex("#BFB9CE"), Lavender=Hex("#B69BFF"),
            Deep=Hex("#171126"), Purple=Hex("#946BFF"), Bar=Hex("#302B3E");
        public static GraphicsPath Round(Rectangle r,int d) {
            var p=new GraphicsPath();
            p.AddArc(r.X,r.Y,d,d,180,90);
            p.AddArc(r.Right-d,r.Y,d,d,270,90);
            p.AddArc(r.Right-d,r.Bottom-d,d,d,0,90);
            p.AddArc(r.X,r.Bottom-d,d,d,90,90);
            p.CloseFigure();
            return p;
        }
        public static void Label(Graphics g,string s,Font font,Rectangle r,Color c,bool right=false,bool center=false) {
            TextRenderer.DrawText(g,s,font,r,c,TextFormatFlags.EndEllipsis|TextFormatFlags.SingleLine|
                TextFormatFlags.VerticalCenter|TextFormatFlags.NoPrefix|
                (right ? TextFormatFlags.Right : center ? TextFormatFlags.HorizontalCenter : TextFormatFlags.Left));
        }
        public static void Tick(Graphics g,int x,int y,bool on,bool active) {
            g.SmoothingMode=SmoothingMode.AntiAlias;
            using(var p=Round(new Rectangle(x,y,16,16),8))
            using(var b=new SolidBrush(active ? Lavender : Soft))
            using(var pen=new Pen(active ? Soft : Bar,1.4f)) {
                if(on) {
                    g.FillPath(b,p);
                    pen.Color=Deep; pen.Width=2;
                    g.DrawLines(pen,new[]{new Point(x+4,y+8),new Point(x+7,y+11),new Point(x+12,y+5)});
                } else g.DrawPath(pen,p);
            }
        }
    }
    public class Pill : Button {
        bool hover, down, primary;
        public bool Primary { get{return primary;} set{primary=value;Invalidate();} }
        public bool Quiet {get;set;}
        public Pill(){ FlatStyle=FlatStyle.Flat; DoubleBuffered=true; Cursor=Cursors.Hand; }
        protected override void OnMouseEnter(EventArgs e){base.OnMouseEnter(e);hover=true;Invalidate();}
        protected override void OnMouseLeave(EventArgs e){base.OnMouseLeave(e);hover=down=false;Invalidate();}
        protected override void OnMouseDown(MouseEventArgs e){base.OnMouseDown(e);down=true;Invalidate();}
        protected override void OnMouseUp(MouseEventArgs e){base.OnMouseUp(e);down=false;Invalidate();}
        protected override void OnPaint(PaintEventArgs e) {
            var g=e.Graphics;
            g.Clear(Parent.BackColor);
            g.SmoothingMode=SmoothingMode.AntiAlias;
            var c=primary ? (down ? PaintKit.Purple : hover ? PaintKit.Hex("#CFBDFF") : PaintKit.Lavender)
                          : down ? PaintKit.Panel : hover ? PaintKit.Hex("#494159") : Quiet ? Parent.BackColor : PaintKit.Hex("#353044");
            if(!Enabled) c=Quiet ? Parent.BackColor : PaintKit.Panel;
            var r=Rectangle.Inflate(ClientRectangle,-3,-3);
            using(var p=PaintKit.Round(r,r.Height))
            using(var b=new SolidBrush(c)) g.FillPath(b,p);
            if(Focused && ShowFocusCues) {
                r.Inflate(2,2);
                using(var p=PaintKit.Round(r,r.Height))
                using(var pen=new Pen(PaintKit.Lavender,2)) g.DrawPath(pen,p);
            }
            PaintKit.Label(g,Text,Font,ClientRectangle,!Enabled ? PaintKit.Hex("#928BA4") :
                primary ? PaintKit.Deep : Quiet ? PaintKit.Soft : PaintKit.Ink,false,true);
        }
    }
    public class Option : CheckBox {
        public Option(){ DoubleBuffered=true;Cursor=Cursors.Hand; }
        protected override void OnPaint(PaintEventArgs e) {
            e.Graphics.Clear(Parent.BackColor);
            PaintKit.Tick(e.Graphics,2,Height/2-8,Checked,Enabled);
            PaintKit.Label(e.Graphics,Text,Font,new Rectangle(24,0,Width-24,Height),Enabled?PaintKit.Ink:PaintKit.Soft);
            if(Focused && ShowFocusCues) ControlPaint.DrawFocusRectangle(e.Graphics,ClientRectangle);
        }
    }
    public class Files : ListView {
        public Files(){ DoubleBuffered=true; OwnerDraw=true; }
        protected override void OnDrawItem(DrawListViewItemEventArgs e) {}
        protected override void OnDrawSubItem(DrawListViewSubItemEventArgs e) {
            var r=e.Bounds;
            if(e.ColumnIndex==0) r.Width=Columns[0].Width;
            using(var b=new SolidBrush(e.Item.Selected ? PaintKit.Hex("#423455") : PaintKit.Panel))
                e.Graphics.FillRectangle(b,r);
            using(var p=new Pen(PaintKit.Bar)) e.Graphics.DrawLine(p,r.Left,r.Bottom-1,r.Right,r.Bottom-1);
            r.Inflate(-8,0);
            if(e.ColumnIndex==0) {
                PaintKit.Tick(e.Graphics,r.X+2,r.Y+r.Height/2-8,e.Item.Checked,Enabled);
                r.X+=32; r.Width-=32;
            }
            var color=e.ColumnIndex==0 ? PaintKit.Ink : e.ColumnIndex==2 ? PaintKit.Lavender :
                e.ColumnIndex==3 && e.SubItem.Text.StartsWith("확인 필요") ? PaintKit.Hex("#FFCA83") : PaintKit.Soft;
            PaintKit.Label(e.Graphics,e.SubItem.Text,Font,r,color,e.ColumnIndex==4);
        }
    }
    public class Meter : Control {
        int n;
        public int Maximum {get;set;}
        public int Value {get{return n;} set{n=value;Invalidate();}}
        public Meter(){DoubleBuffered=true;Maximum=1;}
        protected override void OnPaint(PaintEventArgs e) {
            e.Graphics.Clear(PaintKit.Bar);
            using(var b=new SolidBrush(PaintKit.Purple))e.Graphics.FillRectangle(b,0,0,Width*(float)n/Math.Max(1,Maximum),Height);
        }
    }
}
'@
}
$script:Fonts = [Drawing.Text.PrivateFontCollection]::new()
foreach ($face in 'Medium','SemiBold','Bold') {
    $fontPath = Join-Path $PSScriptRoot "fonts\Pretendard-$face.otf"
    if (Test-Path -LiteralPath $fontPath) {
        try {
            $bytes = [IO.File]::ReadAllBytes($fontPath)
            [uint32]$count = 0
            [void][JournalUI.PaintKit]::AddFontMemResourceEx($bytes,$bytes.Length,[IntPtr]::Zero,[ref]$count)
            $script:Fonts.AddFontFile($fontPath)
        } catch { }
    }
}
function New-JournalFont($Size, $Weight='Medium') {
    $name = if ($Weight -eq 'Bold') { 'Pretendard' } else { "Pretendard $Weight" }
    $style = if ($Weight -eq 'Bold') { 'Bold' } else { 'Regular' }
    foreach ($family in $script:Fonts.Families) {
        if ($family.Name -eq $name) { return [Drawing.Font]::new($family,$Size,$style,'Pixel') }
    }
    $font = [Drawing.Font]::new($name,$Size,$style,'Pixel')
    if ($font.Name -notlike 'Pretendard*') {
        $font.Dispose()
        return [Drawing.Font]::new('Malgun Gothic',$Size,$style,'Pixel')
    }
    return $font
}

$Form = [Windows.Forms.Form]::new()
$script:Version = '1.2.1'
$Form.Add_HandleCreated({
    $dark = 1
    [void][JournalUI.PaintKit]::DwmSetWindowAttribute($Form.Handle,20,[ref]$dark,4)
})
$Form.Text = "다운로드 정리 v$script:Version"
$Form.ClientSize = [Drawing.Size]::new(1120,736)
$Form.MinimumSize = [Drawing.Size]::new(960,600)
$Form.StartPosition = 'CenterScreen'
$Form.BackColor = [JournalUI.PaintKit]::Bg
$Form.ForeColor = [JournalUI.PaintKit]::Ink
$Form.Font = New-JournalFont 15
$soft = [JournalUI.PaintKit]::Soft
$accent = [JournalUI.PaintKit]::Lavender
$buttonFont = New-JournalFont 15 SemiBold
function New-Caption($Text,$X,$Y,$Width,$Height,$Font,$Color,$Anchor='Top,Left') {
    $label = [Windows.Forms.Label]::new()
    $label.SetBounds($X,$Y,$Width,$Height)
    $label.Font = $Font
    $label.ForeColor = $Color
    $label.Text = $Text
    $label.TextAlign = 'MiddleLeft'
    $label.AutoEllipsis = $true
    $label.UseMnemonic = $false
    $label.Anchor = $Anchor
    $Form.Controls.Add($label)
    return $label
}
function New-Action($Text,$X,$Y,$Width,$Height,$Anchor='Top,Right',$Quiet=$false) {
    $button = [JournalUI.Pill]::new()
    $button.Text = $Text
    $button.Font = $buttonFont
    $button.Quiet = $Quiet
    $button.SetBounds($X,$Y,$Width,$Height)
    $button.Anchor = $Anchor
    $Form.Controls.Add($button)
    return $button
}
$Title = New-Caption '다운로드 정리' 28 20 230 44 (New-JournalFont 32 Bold) $Form.ForeColor
$Subtitle = New-Caption '정리할 폴더를 창에 끌어오거나 직접 선택하세요.' 30 64 530 24 $Form.Font $soft
$BtnUndo = New-Action '마지막 이동 되돌리기' 770 26 172 44 'Top,Right' $true
$BtnOpen = New-Action '폴더 열기' 956 26 136 44
$PathLabel = New-Caption $script:Downloads 32 104 758 48 (New-JournalFont 16 SemiBold) $accent 'Top,Left,Right'
$PathLabel.BackColor = [JournalUI.PaintKit]::Panel
$PathLabel.Padding = [Windows.Forms.Padding]::new(16,0,12,0)
$BtnDefaultFolder = New-Action '다운로드로 초기화' 804 104 152 48 'Top,Right' $true
$BtnFolder = New-Action '폴더 선택' 960 104 132 48

$Summary = New-Caption '이동 미리보기' 30 166 770 40 (New-JournalFont 17 SemiBold) $Form.ForeColor 'Top,Left,Right'
$BtnAll = New-Action '모두 선택' 878 166 104 40 'Top,Right' $true
$BtnNone = New-Action '선택 해제' 984 166 108 40 'Top,Right' $true
$List = [JournalUI.Files]::new()
$List.View = 'Details'
$List.FullRowSelect = $true
$List.SetBounds(32,252,1056,350)
$List.Anchor = 'Top,Bottom,Left,Right'
$List.BackColor = [JournalUI.PaintKit]::Panel
$List.ForeColor = $Form.ForeColor
$List.BorderStyle = 'None'
$List.CheckBoxes = $true
$List.ShowItemToolTips = $true
$List.HideSelection = $false
$List.HeaderStyle = 'None'
$List.SmallImageList = [Windows.Forms.ImageList]::new()
$List.SmallImageList.ImageSize = [Drawing.Size]::new(1,40)
[void]$List.Columns.Add('파일명',330)
[void]$List.Columns.Add('현재 폴더',160)
[void]$List.Columns.Add('이동할 폴더',204)
[void]$List.Columns.Add('판별 근거',228)
[void]$List.Columns.Add('크기',104,'Right')
$headings = foreach ($column in $List.Columns) {
    $h = New-Caption $column.Text 32 216 100 36 $buttonFont $soft
    $h.BackColor = [JournalUI.PaintKit]::Bar
    $h.Padding = [Windows.Forms.Padding]::new(8,0,8,0)
    $h
}
$headings[0].Padding = [Windows.Forms.Padding]::new(40,0,8,0)
$headings[4].TextAlign = 'MiddleRight'
$headings[4].Padding = [Windows.Forms.Padding]::new(8,0,32,0)
function Resize-Columns {
    $List.Columns[0].Width = [Math]::Max(154,$List.Width - 720)
    $left = $List.Left
    for ($i=0; $i -lt 5; $i++) {
        $width = if ($i -eq 4) { $List.Right - $left } else { $List.Columns[$i].Width }
        $headings[$i].SetBounds($left,216,$width,36)
        $left += $width
    }
}
$List.Add_Resize({ Resize-Columns })
Resize-Columns
$Form.Controls.Add($List)
$Empty = New-Caption '스캔을 시작하면 파일별 이동 경로와 분류 근거가 표시됩니다.' 48 288 1024 216 (New-JournalFont 17 SemiBold) $soft 'Top,Bottom,Left,Right'
$Empty.BackColor = $List.BackColor
$Empty.TextAlign = 'MiddleCenter'
$Empty.SetBounds(32,252,1056,350)
$Empty.BringToFront()

$IncludeOrganized = [JournalUI.Option]::new()
$IncludeOrganized.Text = '하위 폴더 포함'
$IncludeOrganized.Checked = $true
$IncludeOrganized.SetBounds(32,625,148,36)
$IncludeUnknown = [JournalUI.Option]::new()
$IncludeUnknown.Text = '검토 항목 일괄 선택'
$IncludeUnknown.SetBounds(198,625,198,36)
foreach ($option in $IncludeOrganized,$IncludeUnknown) {
    $option.Anchor = 'Bottom,Left'
    $Form.Controls.Add($option)
}
$BtnScan = New-Action '스캔 시작' 756 616 144 54 'Bottom,Right'
$BtnRun = New-Action '선택 파일 이동' 908 616 184 54 'Bottom,Right'
$BtnRun.Primary = $true
$Status = New-Caption '스캔만으로 파일이 이동하지 않습니다. 근거가 부족한 파일은 기본 선택에서 제외합니다.' 30 682 1058 28 $Form.Font $soft 'Bottom,Left,Right'
$Progress = [JournalUI.Meter]::new()
$Progress.SetBounds(32,602,1056,3)
$Progress.Anchor = 'Bottom,Left,Right'
$Form.Controls.Add($Progress)
function Update-Actions {
    $ready = !$script:Busy -and $List.Items.Count -gt 0
    $BtnScan.Primary = !$BtnRun.Enabled
    $BtnScan.Text = if ($ready) { '다시 스캔' } else { '스캔 시작' }
    $BtnAll.Enabled = $BtnNone.Enabled = $ready
    $IncludeUnknown.Enabled = $ready -and $script:Reviews.Count -gt 0
    $List.Visible = $ready -or $script:Busy
    $Empty.Visible = !$ready -and !$script:Busy
}


function Update-Selection {
    $count = $List.CheckedItems.Count
    $script:SyncChecks = $true
    try {
        $IncludeUnknown.Checked = $script:Reviews.Count -gt 0 -and !($script:Reviews | Where-Object { !$_.Checked } | Select-Object -First 1)
    } finally { $script:SyncChecks = $false }
    $BtnRun.Enabled = $count -gt 0 -and !$script:Busy
    $BtnRun.Text = "$($count)개 이동"
    $Summary.Text = "이동 후보 $($List.Items.Count)개    /    선택 $($count)개    /    검토 $($script:Reviews.Count)개    /    제자리 $($script:AlreadyOk)개"
    Update-Actions
}

function Set-Checks($Checked, $UnknownOnly = $false) {
    $script:Batch = $true
    $List.BeginUpdate()
    try {
        foreach ($row in $List.Items) {
            if (!$UnknownOnly -or $row.Tag.Unknown) { $row.Checked = $Checked }
        }
    } finally {
        $List.EndUpdate()
        Resize-Columns
        $script:Batch = $false
        Update-Selection
    }
}

$List.Add_ItemChecked({ if (!$script:Batch) { Update-Selection; $List.Invalidate() } })
$BtnAll.Add_Click({ Set-Checks $true })
$BtnNone.Add_Click({ Set-Checks $false })
$IncludeUnknown.Add_CheckedChanged({ if (!$script:SyncChecks) { Set-Checks $IncludeUnknown.Checked $true } })

function Set-Busy($Busy) {
    $script:Busy = $Busy
    foreach ($c in @($BtnFolder,$BtnDefaultFolder,$BtnScan,$BtnAll,$BtnNone,$BtnUndo,$IncludeOrganized,$IncludeUnknown,$List)) {
        $c.Enabled = !$Busy
    }
    $BtnRun.Enabled = !$Busy -and $List.CheckedItems.Count -gt 0
    Update-Actions
}
$Form.Add_FormClosing({ if ($script:Busy) { $_.Cancel = $true } })

function Clear-Preview {
    $script:Reviews = [Collections.Generic.List[object]]::new()
    $List.Items.Clear()
    $script:SyncChecks = $true
    $IncludeUnknown.Checked = $false
    $script:SyncChecks = $false
    $BtnRun.Enabled = $false
    $Empty.Text = '스캔을 시작하면 파일별 이동 경로와 분류 근거가 표시됩니다.'
    Update-Actions
}

function Set-TargetFolder($Path) {
    if ($script:Busy -or -not $Path -or -not (Test-Path -LiteralPath $Path)) { return }
    $full = (Get-Item -LiteralPath $Path).FullName
    $root = [System.IO.Path]::GetPathRoot($full)
    if ($full -eq $root -or $full -eq $env:SystemRoot) {
        [void][System.Windows.Forms.MessageBox]::Show('드라이브 전체나 Windows 폴더는 정리 대상으로 고를 수 없어요.', '다운로드 정리')
        return
    }
    $script:Downloads = $full
    $PathLabel.Text = $full
    Save-Settings
    Clear-Preview
    $BtnRun.Text = '선택 파일 이동'
    $BtnRun.Enabled = $false
    $Summary.Text = '이동 미리보기'
    $Status.Text = '폴더가 변경되었습니다. 스캔을 시작하세요.'
}

$BtnFolder.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = '정리할 폴더를 고르세요'
    $dialog.SelectedPath = $script:Downloads
    $dialog.ShowNewFolderButton = $false
    if ($dialog.ShowDialog() -eq 'OK') { Set-TargetFolder $dialog.SelectedPath }
})
$BtnDefaultFolder.Add_Click({ Set-TargetFolder $script:DefaultDownloads })

# 폴더를 창에 끌어다 놓아도 대상 폴더가 바뀐다
foreach ($control in @($Form, $List, $Empty)) {
    $control.AllowDrop = $true
    $control.Add_DragEnter({
        if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        }
    })
    $control.Add_DragDrop({
        $items = $_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        foreach ($item in $items) {
            if (Test-Path -LiteralPath $item -PathType Container) {
                Set-TargetFolder $item
                break
            }
        }
    })
}

function Invoke-Scan {
    Set-Busy $true
    try { Read-Plan } finally { Set-Busy $false }
}

function Read-Plan {
    $BtnRun.Enabled = $false
    $BtnRun.Text = '선택 파일 이동'
    $BtnScan.Enabled = $false
    Clear-Preview
    if (-not (Test-Path -LiteralPath $script:Downloads)) {
        $Summary.Text = '대상 폴더를 찾지 못했어요. 폴더 선택으로 다시 골라주세요.'
        $BtnScan.Enabled = $true
        return
    }
    if ($IncludeOrganized.Checked) {
        # 고른 폴더의 하위 폴더까지 전부 다시 스캔 (정리 로그 폴더만 제외)
        $files = @(Get-ChildItem -LiteralPath $script:Downloads -File -Recurse -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -notmatch '\\00_정리로그\\' })
    } else {
        $files = @(Get-ChildItem -LiteralPath $script:Downloads -File)
    }
    $files = @($files | Where-Object {
        ($SkipExtensions -notcontains $_.Extension.ToLowerInvariant()) -and
        ($SkipNames -notcontains $_.Name)
    })
    $script:AlreadyOk = 0
    $planList = New-Object System.Collections.ArrayList
    $index = 0
    $cache = @{}
    $cachePath = Join-Path $script:SettingsDir 'scan-cache.json'
    try {
        if (Test-Path -LiteralPath $cachePath) {
            $savedCache = Get-Content -LiteralPath $cachePath -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($savedCache.Version -eq '5') {
                foreach ($prop in $savedCache.Entries.PSObject.Properties) {
                    $cache[$prop.Name] = @{ Dest = $prop.Value.Dest; Basis = $prop.Value.Basis }
                }
            }
        }
    } catch { $cache = @{} }
    $newCache = @{}
    $Progress.Maximum = [Math]::Max(1,$files.Count)
    foreach ($f in $files) {
        $index++
        if ($index % 20 -eq 1) {
            $Progress.Value = $index
            $Summary.Text = "스캔 중... $index / $($files.Count)개"
            [System.Windows.Forms.Application]::DoEvents()
        }
        $current = ''
        if ($f.DirectoryName.Length -gt $script:Downloads.Length) {
            $current = $f.DirectoryName.Substring($script:Downloads.Length).TrimStart('\')
        }
        $cacheKey = "$($f.FullName)|$($f.Length)|$($f.LastWriteTimeUtc.Ticks)"
        if ($cache.ContainsKey($cacheKey)) {
            $d = $cache[$cacheKey]
        } else {
            $d = Get-Destination $f
        }
        $newCache[$cacheKey] = $d
        $dest = Get-RelativeDestination $d.Dest $script:Downloads
        if (!$dest) { $dest = '.'; if (!$current) { $current = '.' } }
        if ($current -eq $dest) {
            $script:AlreadyOk++
        } else {
            [void]$planList.Add([PSCustomObject]@{
                File = $f; Dest = $dest; Basis = $d.Basis; Current = $current
                Unknown = $d.Basis -eq '미상' -or $d.Basis -like '확인 필요*'
            })
        }
    }
    $script:Batch = $true
    $List.BeginUpdate()
    try {
        foreach ($entry in ($planList | Sort-Object Unknown, Dest, Current)) {
            $item = [Windows.Forms.ListViewItem]::new($entry.File.Name)
            $item.Tag = $entry
            $item.ToolTipText = $entry.File.FullName
            $here = if ($entry.Current) { $entry.Current } else { '선택한 폴더' }
            [void]$item.SubItems.Add($here)
            [void]$item.SubItems.Add($entry.Dest)
            [void]$item.SubItems.Add($entry.Basis)
            [void]$item.SubItems.Add((Format-Size $entry.File.Length))
            $item.Checked = !$entry.Unknown
            if ($entry.Unknown) {
                $script:Reviews.Add($item)
                $item.SubItems[3].Text = if ($entry.Basis -eq '미상') { '확인 필요 · 미상' } else { $entry.Basis }
                $item.ToolTipText += "`n$($item.SubItems[3].Text)"
            }
            [void]$List.Items.Add($item)
        }
    } finally {
        $List.EndUpdate()
        Resize-Columns
        $script:Batch = $false
    }
    Update-Selection
    try {
        New-Item -ItemType Directory -Path $script:SettingsDir -Force | Out-Null
        @{ Version = '5'; Entries = $newCache } | ConvertTo-Json -Depth 4 |
            Set-Content -LiteralPath $cachePath -Encoding UTF8
    } catch { }
    $Empty.Text = '이동할 파일이 없습니다. 다른 폴더를 선택하거나 스캔 범위를 변경하세요.'
    $Progress.Value = 0
    $Status.Text = if ($List.Items.Count) {
        '체크한 파일만 이동합니다. 다운로드 출처는 서비스 기준이며 생성 모델과 다를 수 있습니다.'
    } else { '이동할 파일이 없습니다. 다른 폴더를 선택하거나 하위 폴더를 포함해 보세요.' }
}

$BtnScan.Add_Click({ Invoke-Scan })
$IncludeOrganized.Add_CheckedChanged({
    Clear-Preview
    $BtnRun.Enabled = $false
    $BtnRun.Text = '선택 파일 이동'
    $Summary.Text = '범위가 바뀌었습니다. 다시 스캔하세요.'
    $Status.Text = '이전 미리보기를 지웠습니다.'
})

$BtnOpen.Add_Click({
    if (Test-Path -LiteralPath $script:Downloads) { Start-Process explorer.exe $script:Downloads }
})

$BtnRun.Add_Click({
    $targets = @($List.CheckedItems | ForEach-Object { $_.Tag })
    if ($targets.Count -eq 0) {
        [void][System.Windows.Forms.MessageBox]::Show('이동할 파일이 없어요.', '다운로드 정리')
        return
    }
    $reviewCount = @($targets | Where-Object { $_.Unknown }).Count
    $msg = "파일 $($targets.Count)개를 미리보기 분류대로 이동할까요?`r`n삭제는 하지 않고, 같은 이름이 있으면 (1)을 붙여요."
    if ($reviewCount) { $msg += "`r`n검토가 필요한 파일 $($reviewCount)개가 포함되어 있습니다." }
    $answer = [System.Windows.Forms.MessageBox]::Show($msg, '정리 실행', 'YesNo', 'Question')
    if ($answer -ne 'Yes') { return }

    Set-Busy $true
    try { Move-Plan $targets } finally { Set-Busy $false }
    Invoke-Scan
    $Status.Text = $script:MoveStatus
    [void][System.Windows.Forms.MessageBox]::Show($script:MoveStatus, '다운로드 정리')
})

function Move-Plan($targets) {
    $logDir = Join-Path $script:Downloads '00_정리로그'
    [void][IO.Directory]::CreateDirectory($logDir)
    $logPath = Join-Path $logDir ("정리내역-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss-fff'))
    $log = [Collections.Generic.List[object]]::new(); $moved = 0; $failed = 0; $i = 0
    $Progress.Maximum = $targets.Count

    foreach ($t in $targets) {
        $i++; $Progress.Value = $i
        $destDir = [IO.Path]::GetFullPath((Join-Path $script:Downloads $t.Dest))
        if ($destDir -ne $script:Downloads -and !$destDir.StartsWith(($script:Downloads + '\'),[StringComparison]::OrdinalIgnoreCase)) {
            $failed++
            continue
        }
        try {
            $now = Get-Item -LiteralPath $t.File.FullName -ErrorAction Stop
            if ($now.PSIsContainer -or $now.Length -ne $t.File.Length -or $now.LastWriteTimeUtc -ne $t.File.LastWriteTimeUtc) {
                $failed++
                continue
            }
            [void][IO.Directory]::CreateDirectory($destDir)
        } catch { $failed++; continue }
        $dest = Join-Path $destDir $t.File.Name
        $n = 1
        while (Test-Path -LiteralPath $dest) {
            $dest = Join-Path $destDir ("{0} ({1}){2}" -f $t.File.BaseName, $n, $t.File.Extension)
            $n++
        }
        try {
            Move-Item -LiteralPath $t.File.FullName -Destination $dest -ErrorAction Stop
            $log.Add([PSCustomObject]@{ 원래위치 = $t.File.FullName; 이동위치 = $dest; 분류 = $t.Dest })
            $moved++
        } catch { $failed++ }
        [System.Windows.Forms.Application]::DoEvents()
    }
    if ($log.Count) { $log | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8 }
    # 재정리로 비게 된 원래 폴더만 정리 (대상 폴더 자체와 로그 폴더는 제외)
    $sourceDirs = @($log | ForEach-Object { Split-Path $_.원래위치 -Parent } | Select-Object -Unique)
    foreach ($dir in ($sourceDirs | Sort-Object { $_.Length } -Descending)) {
        $currentDir = $dir
        while ($currentDir -and $currentDir.Length -gt $script:Downloads.Length -and
               $currentDir.StartsWith($script:Downloads) -and
               $currentDir -notmatch '\\00_정리로그$') {
            if (Get-ChildItem -LiteralPath $currentDir -Force -ErrorAction SilentlyContinue) { break }
            Remove-Item -LiteralPath $currentDir -Force -ErrorAction SilentlyContinue
            $currentDir = Split-Path $currentDir -Parent
        }
    }
    $script:MoveStatus = "$($moved)개 이동, $($failed)개 실패"
}

$BtnUndo.Add_Click({
    $logDir = Join-Path $script:Downloads '00_정리로그'
    $latest = Get-ChildItem -LiteralPath $logDir -Filter '정리내역-*.csv' -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $latest) {
        [void][System.Windows.Forms.MessageBox]::Show('되돌릴 정리 내역이 없어요.', '다운로드 정리')
        return
    }
    $rows = @(Import-Csv -LiteralPath $latest.FullName)
    $msg = "마지막 정리($($latest.Name))의 파일 $($rows.Count)개를 원래 자리로 되돌릴까요?"
    $answer = [System.Windows.Forms.MessageBox]::Show($msg, '되돌리기', 'YesNo', 'Question')
    if ($answer -ne 'Yes') { return }
    $result = Restore-Plan $rows
    Invoke-Scan
    $Status.Text = $result
})

function Restore-Plan($rows) {
    $back = 0; $skip = 0
    foreach ($row in $rows) {
        $prefix = $script:Downloads + '\'
        if (![IO.Path]::GetFullPath($row.원래위치).StartsWith($prefix,[StringComparison]::OrdinalIgnoreCase) -or
            ![IO.Path]::GetFullPath($row.이동위치).StartsWith($prefix,[StringComparison]::OrdinalIgnoreCase)) {
            $skip++
            continue
        }
        if ((Test-Path -LiteralPath $row.이동위치 -PathType Leaf) -and -not (Test-Path -LiteralPath $row.원래위치)) {
            try {
                [void][IO.Directory]::CreateDirectory((Split-Path -Parent $row.원래위치))
                Move-Item -LiteralPath $row.이동위치 -Destination $row.원래위치 -ErrorAction Stop
                $back++
            }
            catch { $skip++ }
        } else { $skip++ }
    }
    return "되돌리기 완료 · $($back)개 복귀, $($skip)개 건너뜀"
}

$BtnRun.Enabled = $false
Update-Actions
if (!$NoShow) { [void]$Form.ShowDialog() }
