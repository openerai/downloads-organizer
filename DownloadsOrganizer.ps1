# 다운로드 정리 - 이미지/영상/오디오를 모델 종류별로 세분화
# 삭제 없음 / 미리보기 후 실행 / 이동 내역 CSV 기록 / 마지막 정리 되돌리기 지원

param([switch]$LibraryOnly, [switch]$NoShow, [string]$UpdateSignal)
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
trap {
    if ($LibraryOnly -or $NoShow -or $UpdateSignal) { throw $_ }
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
    if (!$LibraryOnly -and !$NoShow -and (Test-Path -LiteralPath $script:SettingsPath)) {
        $saved = Get-Content -LiteralPath $script:SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($saved.TargetFolder -and (Test-Path -LiteralPath $saved.TargetFolder)) {
            $savedPath = [IO.Path]::GetFullPath($saved.TargetFolder)
            if ($savedPath -ne [IO.Path]::GetPathRoot($savedPath)) {
                $script:Downloads = $savedPath.TrimEnd('\')
            }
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
    '11_웹페이지'            = @('.html','.htm','.xhtml')
    '10_코드-데이터'         = @('.py','.js','.ts','.tsx','.jsx','.css','.json','.xml','.yaml','.yml','.toml','.ini','.sh','.ps1','.ipynb','.sql','.db','.sqlite')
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
    @{ Name = 'GPT image';            Pattern = '(?i)dall[\s_-]?e|chatgpt|openai|gpt[\s_-]?image|gpt-4o.*image' }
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
    @{ Name = 'Vivix';                Pattern = '(?i)^vivix[-_ ]video(?:[-_ ]|$)' }
    @{ Name = 'Xbrush';               Pattern = '(?i)^xbrush(?:[-_ ]|$)' }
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
    @{ Name = 'Qwen';                 Pattern = '(?i)qwen' }
    @{ Name = 'Firefly';              Pattern = '(?i)firefly' }
    @{ Name = 'Krea';                 Pattern = '(?i)krea' }
)

$AudioModels = @(
    @{ Name = 'YuE-SongGen';          Pattern = '(?i)(?<![a-z0-9])yue\d*(?![a-z0-9])|songgen' }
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

# Exact download hosts indicate the service, not necessarily the generator.
# Never search URL parameters or persist the original URL.
$ImageOrigins = @{
    'www.midjourney.com'='Midjourney'; 'midjourney.com'='Midjourney'; 'cdn.midjourney.com'='Midjourney'
    'hailuoai.video'='Hailuo-MiniMax'; 'grok.com'='Grok'; 'chatgpt.com'='GPT image'
    'www.recraft.ai'='Recraft'; 'app.pixverse.ai'='PixVerse'; 'kling.ai'='Kling'
    'dreamina.capcut.com'='Dreamina'
}
$VideoOrigins = @{
    'platform.vivix.ai'='Vivix'; 'xbrush.ai'='Xbrush'; 'assets.xbrush.ai'='Xbrush'
    'grok.com'='Grok'; 'kling.ai'='Kling'; 'app.pixverse.ai'='PixVerse'
    'dreamina.capcut.com'='Dreamina'; 'hailuoai.video'='Hailuo-MiniMax'
    'app.beeble.ai'='Beeble'; 'cdn.beeble.ai'='Beeble'; 'www.happyoyster.com'='HappyOyster'
    'www.imagine.art'='ImagineArt'; 'www.newtake.ai'='Newtake'; 'www.bach.art'='Bach'
    'video.twimg.com'='SNS-다운로드'
}
$AudioOrigins = @{
    'fish.audio'='Fish Audio'; 'www.runninghub.ai'='RunningHub'
    'suno.com'='Suno'; 'www.udio.com'='Udio'; 'elevenlabs.io'='ElevenLabs'
}

function Get-MediaOrigin($File) {
    $hosts = if ($File.Extension -in $ImageExt) { $ImageOrigins }
             elseif ($File.Extension -in $VideoExt) { $VideoOrigins }
             else { $AudioOrigins }
    try {
        $zone = Get-Content -LiteralPath $File.FullName -Stream Zone.Identifier -TotalCount 32 -ErrorAction Stop
        foreach ($line in $zone) {
            if ($line -match '^(?:ReferrerUrl|HostUrl)=(https?://[^\s]+)$') {
                $uri = $null
                if ([Uri]::TryCreate($Matches[1], [UriKind]::Absolute, [ref]$uri) -and $hosts.ContainsKey($uri.DnsSafeHost)) {
                    return $hosts[$uri.DnsSafeHost]
                }
            }
        }
    } catch {}
}

# Inspect only encoder metadata in ISO BMFF. Seek past mdat and other payloads,
# including a large mdat preceding moov. Unknown or malformed boxes fail closed.
function Read-Mp4Encoder($reader, [long]$end, $parent, $budget) {
    $s = $reader.BaseStream
    while ($s.Position + 8 -le $end -and $budget.Boxes -gt 0) {
        $budget.Boxes--
        $start = $s.Position
        $size = [long][Net.IPAddress]::NetworkToHostOrder($reader.ReadInt32()) -band 4294967295L
        $type = [Text.Encoding]::GetEncoding(28591).GetString($reader.ReadBytes(4))
        if ($size -eq 1) {
            if ($s.Position + 8 -gt $end) { return }
            $size = [Net.IPAddress]::NetworkToHostOrder($reader.ReadInt64())
        } elseif ($size -eq 0) { $size = $end - $start }
        if ($size -lt ($s.Position - $start) -or $size -gt ($end - $start)) { return }
        $next = $start + $size
        $length = $next - $s.Position
        if (($parent -eq 'file' -and $type -ceq 'moov') -or
            ($parent -eq 'moov' -and $type -ceq 'udta') -or
            ($parent -in 'moov','udta' -and $type -ceq 'meta') -or
            ($parent -eq 'meta' -and $type -ceq 'ilst') -or
            ($parent -eq 'ilst' -and $type -cin '©too','©swr')) {
            if ($type -ceq 'meta') { $s.Position += 4 } # version and flags
            Read-Mp4Encoder $reader $next $type $budget
        } elseif ($parent -in '©too','©swr' -and $type -ceq 'data' -and $length -gt 8 -and $length -le 4096) {
            $encoding = [Net.IPAddress]::NetworkToHostOrder($reader.ReadInt32())
            $s.Position += 4 # locale
            if ($encoding -eq 1) {
                'encoder=' + [Text.Encoding]::UTF8.GetString($reader.ReadBytes($length - 8))
            }
        }
        $s.Position = $next
    }
}

function Get-MetadataText($File) {
    try {
        $ext = $File.Extension.ToLowerInvariant()
        $stream = [System.IO.File]::OpenRead($File.FullName)
        try {
            if ($ext -in $ImageExt) { return Read-ImageMetadata $stream $ext }
            if ($ext -in '.mp4','.mov','.m4v','.m4a','.3gp') {
                $reader = [IO.BinaryReader]::new($stream)
                $fields = Read-Mp4Encoder $reader $stream.Length 'file' @{ Boxes = 2048 }
                return ($fields -join "`n")
            }
            # Other containers require an actual tag parser (ExifTool below).
            return ''
        } finally { $stream.Dispose() }
    } catch { return '' }
}

# 메타데이터에서만 쓰는 엄격한 판별 패턴 (프롬프트 속 단어 오탐 방지)
$DistinctiveModels = @(
    @{ Name = 'Sora';           Pattern = '(?i)openai sora|\bsora[\s_-]?[0-9]' }
    @{ Name = 'Nano Banana';    Pattern = '(?i)nano[\s_-]?banana|nanobanana|gemini[\s_-]?(image|flash image|pro image)' }
    @{ Name = 'Midjourney';     Pattern = '(?i)midjourney' }
    @{ Name = 'FLUX';           Pattern = '(?i)flux[\s._-]?([0-9]|dev|pro|kontext|schnell|video)|black forest labs' }
    @{ Name = 'Ideogram';       Pattern = '(?i)ideogram' }
    @{ Name = 'GPT image';      Pattern = '(?i)dall[\s_-]?e|openai|chatgpt|gpt[\s_-]?image|gpt-4o' }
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
    @{ Name = 'YuE-SongGen';    Pattern = '(?i)(?<![a-z0-9])yue\d*(?![a-z0-9])|songgen' }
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
    @{ Name = 'Vivix';            Pattern = '(?i)\bvivix\b' }
    @{ Name = 'Xbrush';           Pattern = '(?i)\bxbrush\b' }
    @{ Name = 'Sora';             Pattern = '(?i)\bsora\b' }
    @{ Name = 'Meta AI';          Pattern = '(?i)meta[\s_-]?ai|imagine with meta' }
    @{ Name = 'Nano Banana';      Pattern = '(?i)\bgemini\b' }
    @{ Name = 'GPT image';        Pattern = '(?i)gpt[\s_-]?(image|4o|5)' }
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
    if ($File.Extension -notin $ImageExt) {
        if ($meta -notmatch '^encoder=') { return $null }
        $found = Find-ModelInStrongText $meta
        if ($found -and ($found -in $Rules.Name -or
            ($File.Extension -in $VideoExt -and $found -in 'FLUX','Midjourney','Stable Diffusion-ComfyUI'))) {
            return @{ Model = $found; Source = '인코더 태그' }
        }
        return $null
    }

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
                $model = Get-MediaOrigin $File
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
        if ($metaResult) {
            # Only use labels valid for this media type, including ExifTool results.
            $metaModel = $metaResult.Model
            $allowed = $media.Rules.Name
            if ($ext -in $ImageExt) {
                if ($metaModel -eq 'Qwen') { $metaModel = 'Qwen Image' }
                if ($metaModel -eq 'Hunyuan') { $metaModel = 'Hunyuan Image' }
                $allowed += @('Google AI','Meta AI','Bing-Microsoft Designer','Canva','Kandinsky')
            } elseif ($ext -in $VideoExt) {
                if ($metaModel -eq 'FLUX') { $metaModel = 'FLUX Video' }
                if ($metaModel -eq 'Midjourney') { $metaModel = 'Midjourney Video' }
                if ($metaModel -eq 'Stable Diffusion-ComfyUI') { $metaModel = 'ComfyUI-로컬생성' }
            }
            if ($metaModel -in $allowed) {
                $basis = if ($metaResult.Source -eq '메타데이터') { '메타데이터' } else { "메타데이터($($metaResult.Source))" }
                return @{ Dest = "$($media.Folder)\$metaModel"; Basis = $basis }
            }
        }
        if ($ext -notin $ImageExt) {
            $origin = Get-MediaOrigin $File
            if ($origin) { return @{ Dest = "$($media.Folder)\$origin"; Basis = '다운로드 출처' } }
        }
        return @{ Dest = "$($media.Folder)\99_모델미상"; Basis = '미상' }
    }
    if ($ext -eq '.json' -and $File.Length -lt 2MB) {
        try {
            $graph = [IO.File]::ReadAllText($File.FullName) | ConvertFrom-Json -ErrorAction Stop
            if ($graph.nodes -is [array] -and $graph.links -is [array] -and $null -ne $graph.last_node_id) {
                return @{ Dest='05_AI모델-워크플로\ComfyUI workflow'; Basis='워크플로 구조' }
            }
        } catch { }
    }
    if ($ext -in '.json','.safetensors','.ckpt','.pt','.gguf','.onnx' -and $File.Name -match '(?i)comfy|workflow|lora|checkpoint') {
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
    if ($Root.TrimEnd('\').EndsWith(('\'+$Dest),[StringComparison]::OrdinalIgnoreCase)) { return '' }
    $category, $leaf = $Dest -split '\\',2
    if ($category -eq (Split-Path -Leaf $Root)) {
        if ($leaf) { return $leaf }
        return ''
    }
    return $Dest
}

# 정리 방식은 선택 폴더별로 로컬에 저장한다. 저장소/다운로드 폴더에서 설정을 가져오지 않는다.
function New-DefaultProfile {
    return [pscustomobject]@{ Mode = 'model'; Rules = @() }
}

function Get-ProfilePath($Folder) {
    $key = [IO.Path]::GetFullPath($Folder).TrimEnd('\').ToUpperInvariant()
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $id = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($key))).Replace('-','') }
    finally { $sha.Dispose() }
    return Join-Path $script:SettingsDir "profiles\$id.json"
}

function Test-RelativeFolder([string]$Name) {
    if (!$Name -or $Name -match '[<>:"|?*\x00-\x1f]') { return $false }
    foreach ($part in $Name -split '[\\/]') {
        if (!$part -or $part -ne $part.Trim() -or $part.EndsWith('.') -or $part.Length -gt 255 -or
            $part -match '^(?:con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\.|$)' -or
            $part -in '00_정리로그','.git','.svn','.hg') { return $false }
    }
    return $true
}

function Assert-Profile($Profile) {
    if ($Profile.Mode -isnot [string] -or $Profile.Mode -notin 'model','type','month' -or $Profile.Rules -isnot [array]) {
        throw '정리 방식이나 규칙 목록을 읽을 수 없습니다.'
    }
    $i=0
    foreach ($rule in $Profile.Rules) {
        $i++
        if ($rule.Kind -isnot [string] -or $rule.Kind -notin 'keep','contains','extension','prefix' -or $rule.Value -isnot [string] -or
            [string]::IsNullOrWhiteSpace($rule.Value) -or $rule.Value -ne $rule.Value.Trim() -or
            $rule.Value -match '[\\/:*?"<>|\x00-\x1f]') {
            throw "$i 번째 규칙의 조건을 확인하세요. 와일드카드 없이 실제 글자를 입력하세요."
        }
        if ($rule.Kind -eq 'extension' -and $rule.Value -notmatch '^\.?[^.\s]+$') {
            throw "$i 번째 규칙에는 확장자 하나만 입력하세요. 예시  pdf"
        }
        if ($rule.Kind -ne 'keep' -and ($rule.Dest -isnot [string] -or !(Test-RelativeFolder $rule.Dest))) {
            throw "$i 번째 규칙의 이동 위치는 선택 폴더 아래의 유효한 폴더명이어야 합니다."
        }
    }
}

function Get-FolderProfile($Folder) {
    $path = Get-ProfilePath $Folder
    if (![IO.File]::Exists($path)) { return New-DefaultProfile }
    $profile = [IO.File]::ReadAllText($path) | ConvertFrom-Json -ErrorAction Stop
    Assert-Profile $profile
    return $profile
}

function Save-FolderProfile($Folder, $Profile) {
    Assert-Profile $Profile
    $path = Get-ProfilePath $Folder
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    $temp = "$path.$([guid]::NewGuid()).tmp"
    try {
        [IO.File]::WriteAllText($temp, (ConvertTo-Json -InputObject $Profile -Depth 5), [Text.Encoding]::UTF8)
        if ([IO.File]::Exists($path)) { [IO.File]::Replace($temp,$path,"$path.bak") }
        else { [IO.File]::Move($temp,$path) }
    } finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
}

# 실제 존재하는 모든 경로 구성 요소를 검사한다. 아직 만들지 않은 대상은 허용한다.
function Test-SafePath([string]$Path) {
    try {
        if (!$Path -or ![IO.Path]::IsPathRooted($Path) -or $Path -match '(^|[\\/])\.\.?([\\/]|$)|^\\\\[?.]\\') { return $false }
        $base = [IO.Path]::GetFullPath($script:Downloads).TrimEnd('\')
        $full = [IO.Path]::GetFullPath($Path).TrimEnd('\')
        if ($base -eq [IO.Path]::GetPathRoot($base).TrimEnd('\') -or $base -eq $env:SystemRoot -or
            ($full -ne $base -and !$full.StartsWith($base+'\',[StringComparison]::OrdinalIgnoreCase))) { return $false }
        $drive = [IO.Path]::GetPathRoot($full)
        $prefix = $drive
        foreach ($part in $full.Substring($drive.Length).Split('\')) {
            if (!$part -or $part.EndsWith('.') -or $part.EndsWith(' ') -or $part.Contains(':')) { return $false }
            $prefix = [IO.Path]::Combine($prefix,$part)
            try {
                if ([IO.File]::GetAttributes($prefix) -band [IO.FileAttributes]::ReparsePoint) { return $false }
            } catch [IO.FileNotFoundException] { break }
              catch [IO.DirectoryNotFoundException] { break }
        }
        return $true
    } catch { return $false }
}

function Test-DateFolder($Name) {
    # YYMMDD, YYYYMMDD, ISO, Korean and dotted dates, timestamped exports
    return $Name -match '(?<!\d)(?:19|20)?\d{2}(?:(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])|[-._년 ]+\s*(?:0?[1-9]|1[0-2])[-._월 ]+\s*(?:0?[1-9]|[12]\d|3[01]))(?:[T_ -]?\d{6})?(?!\d)' -or
        $Name -match '^(?:19|20)\d{2}[-._년 ]+\s*(?:0?[1-9]|1[0-2])(?:월|\b|_)'
}

function Test-ProjectFolder([string]$Folder) {
    foreach ($marker in @('SKILL.md','.git','.hg','.svn','package.json','pyproject.toml','Cargo.toml','go.mod',
            'DownloadsOrganizer.ps1','project.godot','metadata.json','.refs','.thumbs',
            'job.json','media_manifest.json','download_summary.csv','.organizer-ignore',
            '.idea','.venv','node_modules','tsconfig.json','pnpm-workspace.yaml','composer.json','Gemfile',
            'pom.xml','gradlew','build.gradle','build.gradle.kts','CMakeLists.txt','pubspec.yaml','Package.swift',
            'Pipfile','uv.lock','poetry.lock','environment.yml','renv.lock','project.pbxproj',
            'settings.gradle','mix.exs')) {
        $child = [IO.Path]::Combine($Folder,$marker)
        if ([IO.File]::Exists($child) -or [IO.Directory]::Exists($child)) { return $true }
    }
    # Only inspect direct markers. A loose script or a folder named Assets alone is insufficient.
    if ([IO.Directory]::Exists([IO.Path]::Combine($Folder,'Assets')) -and
        [IO.Directory]::Exists([IO.Path]::Combine($Folder,'ProjectSettings'))) { return $true }
    if ([IO.Directory]::Exists([IO.Path]::Combine($Folder,'src')) -and
        ([IO.File]::Exists([IO.Path]::Combine($Folder,'requirements.txt')) -or
         [IO.File]::Exists([IO.Path]::Combine($Folder,'Makefile')))) { return $true }
    if ([IO.Directory]::Exists([IO.Path]::Combine($Folder,'ComfyUI')) -and
        [IO.Directory]::Exists([IO.Path]::Combine($Folder,'python_embeded'))) { return $true }
    return $false
}

function Get-RootBlock {
    if (!(Test-SafePath $script:Downloads) -or ![IO.Directory]::Exists($script:Downloads)) {
        return '연결된 경로, 드라이브 전체 또는 접근할 수 없는 폴더입니다.'
    }
    $dir = [IO.DirectoryInfo]::new($script:Downloads)
    while ($dir -and $dir.Parent) {
        if ($dir.FullName -eq $env:USERPROFILE -and $dir.FullName -ne $script:Downloads) { break }
        if (Test-DateFolder $dir.Name) { return '날짜별 작업 폴더는 원래 구조를 유지합니다.' }
        if ($dir.Name -match '^(00_정리로그|\.git|\.refs|\.thumbs)$|(_files|\.files|_파일)$' -or (Test-ProjectFolder $dir.FullName)) {
            return '프로젝트, 스킬 또는 연결된 자료 폴더는 원래 구조를 유지합니다.'
        }
        if ($dir.FullName -eq $script:DefaultDownloads -or $dir.FullName -eq $env:USERPROFILE) { break }
        $dir = $dir.Parent
    }
    return ''
}

function Test-LooseFile($File) {
    if ($File.Name.StartsWith('~$') -or $File.Name -in $SkipNames -or $File.Extension -in $SkipExtensions -or
        $File.Attributes -band ([IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System)) { return $false }
    if ($File.Extension -in '.htm','.html','.xhtml') {
        foreach ($suffix in '_files','.files','_파일') {
            if ([IO.Directory]::Exists([IO.Path]::Combine($File.DirectoryName, $File.BaseName+$suffix))) { return $false }
        }
    }
    return $true
}

function Test-SkillBundle($Dir) {
    if ($Dir.Name -in '00_정리로그','06_스킬-지침','.git','.hg','.svn' -or $Dir.Name -match '(_files|\.files|_파일)$' -or (Test-DateFolder $Dir.Name) -or
        !(Test-SafePath $Dir.FullName) -or ![IO.File]::Exists([IO.Path]::Combine($Dir.FullName,'SKILL.md'))) { return $false }
    # Inspect names and attributes only. Never descend through a link or split a bundle.
    try {
        $todo = [Collections.Generic.Stack[IO.DirectoryInfo]]::new()
        $todo.Push($Dir)
        while ($todo.Count) {
            foreach ($child in $todo.Pop().EnumerateFileSystemInfos()) {
                if ($child.Attributes -band [IO.FileAttributes]::ReparsePoint -or $child.Name -in '.organizer-ignore','00_정리로그','.git','.hg','.svn') { return $false }
                if ($child -is [IO.DirectoryInfo]) {
                    if (Test-DateFolder $child.Name) { return $false }
                    $todo.Push($child)
                }
            }
        }
        return $true
    } catch { return $false }
}

function Test-RouteFolder($Relative, $Mode) {
    if (!(Test-RelativeFolder $Relative)) { return $false }
    $path = [IO.Path]::Combine($script:Downloads,$Relative)
    if (!(Test-SafePath $path)) { return $false }
    while ($path -ne $script:Downloads) {
        if (!$path -or [IO.File]::Exists($path)) { return $false }
        $leaf = [IO.Path]::GetFileName($path)
        if ($leaf -match '(_files|\.files|_파일)$') { return $false }
        if ((Test-DateFolder $leaf) -and !($Mode -eq 'month' -and $Relative -match '^수정 월별\\\d{4}-\d{2}$')) { return $false }
        if ([IO.Directory]::Exists($path) -and (Test-ProjectFolder $path)) { return $false }
        $path = [IO.Path]::GetDirectoryName($path)
    }
    return $true
}

function Get-UserRoute($File, $Profile) {
    # A saved exception must survive adding a broader rule from the preview.
    foreach ($rule in $Profile.Rules) {
        if ($rule.Kind -eq 'keep' -and $File.Name.IndexOf($rule.Value,[StringComparison]::OrdinalIgnoreCase) -ge 0) {
            return @{ Keep = $true }
        }
    }
    foreach ($rule in $Profile.Rules) {
        if ($rule.Kind -eq 'keep') { continue }
        if ($rule.Kind -eq 'prefix') {
            if (!$File.Name.StartsWith($rule.Value,[StringComparison]::OrdinalIgnoreCase)) { continue }
        } elseif ($rule.Kind -eq 'extension') {
            if ($File.Extension -ne ('.'+$rule.Value.TrimStart('.'))) { continue }
        } elseif ($File.Name.IndexOf($rule.Value,[StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        return @{ Dest = $rule.Dest.Replace('/','\'); Basis = "내 규칙 · $($rule.Value)" }
    }
    if ($Profile.Mode -eq 'month') {
        $month = $File.LastWriteTime.ToString('yyyy-MM',[Globalization.CultureInfo]::InvariantCulture)
        return @{ Dest = "수정 월별\$month"; Basis = '수정 월' }
    }
    if ($Profile.Mode -eq 'type') {
        if ($File.Extension -in $ImageExt) { return @{ Dest='01_이미지'; Basis='확장자' } }
        if ($File.Extension -in $VideoExt) { return @{ Dest='02_영상'; Basis='확장자' } }
        if ($File.Extension -in $AudioExt) { return @{ Dest='03_오디오'; Basis='확장자' } }
        foreach ($category in $OtherCategories.Keys) {
            if ($File.Extension -in $OtherCategories[$category]) { return @{ Dest=$category; Basis='확장자' } }
        }
        return @{ Dest='99_기타'; Basis='미상' }
    }
    return $null
}

function Test-AllowedSource($Entry) {
    $routeMode = if ($Entry.Basis -eq '수정 월') { $script:Profile.Mode } else { 'manual' }
    if ($Entry.Root -ne $script:Downloads -or (Get-RootBlock) -or !(Test-SafePath $Entry.File.FullName) -or
        [IO.Path]::GetDirectoryName($Entry.File.FullName) -ne $script:Downloads -or
        !(Test-RouteFolder $Entry.Dest $routeMode)) { return $false }
    if ($Entry.IsFolder) {
        return $IncludeSkills.Checked -and $Entry.Dest -eq '06_스킬-지침' -and (Test-SkillBundle $Entry.File)
    }
    if (!(Test-LooseFile ([IO.FileInfo]::new($Entry.File.FullName)))) { return $false }
    $rule = Get-UserRoute $Entry.File $script:Profile
    return !$rule.Keep
}


function Get-ProfileTemplates {
    function New-TemplateRule($Kind, $Value, $Dest = '') {
        [pscustomobject]@{ Kind = $Kind; Value = $Value; Dest = $Dest }
    }
    [pscustomobject]@{
        Name = 'AI 크리에이터'
        Description = '프롬프트와 모델 파일을 따로 모으고, 미디어는 AI 모델별로 나눕니다.'
        Profile = [pscustomobject]@{ Mode = 'model'; Rules = @(
            New-TemplateRule keep '작업중'
            New-TemplateRule prefix '프롬프트_' '05_AI모델-워크플로\프롬프트'
            New-TemplateRule prefix 'prompt_' '05_AI모델-워크플로\프롬프트'
            foreach ($ext in 'safetensors','ckpt','gguf','onnx') {
                New-TemplateRule extension $ext '05_AI모델-워크플로\모델'
            }
        ) }
    }
    [pscustomobject]@{
        Name = '사무직'
        Description = '영수증과 계약서 등은 용도별로, 나머지 문서는 형식별로 모읍니다.'
        Profile = [pscustomobject]@{ Mode = 'type'; Rules = @(
            New-TemplateRule keep '보관'
            New-TemplateRule contains '영수증' '경비\영수증'
            New-TemplateRule contains '세금계산서' '경비\세금계산서'
            New-TemplateRule contains '계약서' '업무\계약서'
            New-TemplateRule contains '회의록' '업무\회의록'
            New-TemplateRule extension 'xlsx' '업무\스프레드시트'
            New-TemplateRule extension 'pptx' '업무\발표 자료'
            New-TemplateRule extension 'pdf' '업무\PDF'
        ) }
    }
    [pscustomobject]@{
        Name = '사진작가'
        Description = 'RAW 원본과 XMP를 함께 모으고, 편집 파일은 따로 나눕니다.'
        Profile = [pscustomobject]@{ Mode = 'type'; Rules = @(
            foreach ($ext in 'raw','cr2','cr3','nef','arw','dng','orf','raf','rw2','xmp') {
                New-TemplateRule extension $ext '사진\원본'
            }
            foreach ($ext in 'psd','psb','tif','tiff') {
                New-TemplateRule extension $ext '사진\편집본'
            }
        ) }
    }
    [pscustomobject]@{
        Name = '개발자'
        Description = '환경 설정은 남겨 두고, 노트북과 데이터 파일을 구분합니다.'
        Profile = [pscustomobject]@{ Mode = 'type'; Rules = @(
            New-TemplateRule keep '.env'
            New-TemplateRule keep 'requirements.txt'
            New-TemplateRule keep 'package-lock.json'
            New-TemplateRule extension 'ipynb' '개발\노트북'
            foreach ($ext in 'csv','tsv','parquet','jsonl') {
                New-TemplateRule extension $ext '개발\데이터'
            }
            New-TemplateRule extension 'sql' '개발\SQL'
        ) }
    }
    [pscustomobject]@{
        Name = '학생'
        Description = '과제와 강의 자료, 논문을 먼저 구분한 뒤 나머지 PDF를 모읍니다.'
        Profile = [pscustomobject]@{ Mode = 'type'; Rules = @(
            New-TemplateRule keep '작성중'
            New-TemplateRule prefix '과제_' '학습\과제'
            New-TemplateRule contains '강의' '학습\강의 자료'
            New-TemplateRule contains '논문' '학습\논문'
            New-TemplateRule extension 'pdf' '학습\읽을 자료'
        ) }
    }
}

function Export-RuleProfile($Profile, [string]$Path) {
    Assert-Profile $Profile
    if ($Profile.Rules.Count -gt 200) { throw '한 번에 공유할 수 있는 규칙은 최대 200개입니다.' }
    # 선택한 폴더 경로, 이동 기록, 기타 설정은 내보내지 않는다.
    $document = [pscustomobject]@{
        Schema = 'downloads-organizer.rules'
        Version = 1
        Mode = $Profile.Mode.ToLowerInvariant()
        Rules = @(foreach ($rule in $Profile.Rules) {
            $dest = if ($rule.Kind -eq 'keep') { '' } else { $rule.Dest }
            [pscustomobject]@{ Kind = $rule.Kind.ToLowerInvariant(); Value = $rule.Value; Dest = $dest }
        })
    }
    $json = ConvertTo-Json -InputObject $document -Depth 5 -ErrorAction Stop
    $utf8 = [Text.UTF8Encoding]::new($false, $true)
    if ($utf8.GetByteCount($json) -gt 256KB) { throw '규칙 파일은 256KB 이하여야 합니다.' }
    [IO.File]::WriteAllText($Path, $json, $utf8)
}

function Import-RuleProfile([string]$Path) {
    $stream = [IO.File]::OpenRead($Path)
    try {
        if ($stream.Length -gt 256KB) { throw '규칙 파일은 256KB 이하여야 합니다.' }
        $utf8 = [Text.UTF8Encoding]::new($false, $true)
        $reader = [IO.StreamReader]::new($stream, $utf8, $false)
        try {
            $json = $reader.ReadToEnd().TrimStart([char]0xFEFF).TrimStart()
            if (!$json.StartsWith('{')) { throw 'JSON 객체가 필요합니다.' }
            $document = ConvertFrom-Json -InputObject $json -ErrorAction Stop
        } catch { throw '올바른 UTF-8 JSON 규칙 파일을 선택하세요.' }
        finally { $reader.Dispose() }
    } finally { $stream.Dispose() }
    if ($document -isnot [pscustomobject] -or
        @($document.PSObject.Properties.Name | Where-Object { $_ -cnotin 'Schema','Version','Mode','Rules' }).Count -or
        $document.Schema -isnot [string] -or $document.Schema -cne 'downloads-organizer.rules' -or
        ($document.Version -isnot [int] -and $document.Version -isnot [long]) -or $document.Version -ne 1 -or
        $document.Rules -isnot [array] -or $document.Rules.Count -gt 200) {
        throw '호환되는 규칙 파일이 아닙니다. 버전 1, 최대 200개의 규칙을 지원합니다.'
    }
    Assert-Profile $document
    $rules = @(foreach ($rule in $document.Rules) {
        if ($rule -isnot [pscustomobject] -or
            @($rule.PSObject.Properties.Name | Where-Object { $_ -cnotin 'Kind','Value','Dest' }).Count -or
            $rule.Dest -isnot [string] -or ($rule.Kind -eq 'keep' -and $rule.Dest.Length)) {
            throw '규칙에 허용되지 않는 항목이 있습니다.'
        }
        [pscustomobject]@{ Kind = $rule.Kind.ToLowerInvariant(); Value = $rule.Value; Dest = $rule.Dest }
    })
    return [pscustomobject]@{ Mode = $document.Mode.ToLowerInvariant(); Rules = $rules }
}

# 추천은 사용자가 요청할 때만 계산한다. 파일 내용은 읽지 않고 프로필도 바꾸지 않는다.
function Get-CorrectionPrefix($File) {
    $name = if ($File -is [string]) { [IO.Path]::GetFileName($File) } else { $File.Name }
    $stem = [IO.Path]::GetFileNameWithoutExtension($name)
    if ($stem -notmatch '^(\p{L}{2,32})([-_])(?=.+)') { return '' }
    $word = $Matches[1]
    $tag = $word + $Matches[2]
    if (($word.Length -lt 3 -and $word -match '^[a-z]+$') -or $word -match '^[a-f]{8,}$' -or
        $word -match '^(img|image[s]?|pic[s]?|photo[s]?|vid|video|audio|mov|dsc\w?|pxl|file[s]?|doc[us]?|document|untitled|screenshot|screen|capture|export|final|copy|new|download[s]?|temp|test|scan|data|output|사진|동영상|영상|파일|이미지|스크린샷|캡처|문서|제목|다운로드|최종|복사본|테스트)$') { return '' }
    return $tag
}

function Get-CorrectionPath($Folder) {
    return [IO.Path]::ChangeExtension((Get-ProfilePath $Folder),'hints.json')
}

# 파일별 중복 확인은 앱을 닫을 때까지만 유지한다. 디스크에는 조건, 상대 목적지, 횟수만 남긴다.
$script:CorrectionSeen = @{}
function Clear-CorrectionHints($Folder) {
    $path = Get-CorrectionPath $Folder
    if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) }
    $script:CorrectionSeen.Remove($path)
}

function Read-CorrectionHints($Path) {
    if (![IO.File]::Exists($Path)) { return }
    try {
        if ([IO.FileInfo]::new($Path).Length -gt 2MB) { throw 'size' }
        $rows = [IO.File]::ReadAllText($Path) | ConvertFrom-Json -ErrorAction Stop
        foreach ($row in $rows) {
            if ($row.Kind -isnot [string] -or $row.Kind -ne 'prefix' -or
                $row.Value -isnot [string] -or !$row.Value -or $row.Dest -isnot [string] -or
                !(Test-RelativeFolder $row.Dest) -or ($row.Count -isnot [int] -and $row.Count -isnot [long]) -or
                $row.Count -lt 1 -or $row.Count -gt 10000000) { throw 'schema' }
            if ((Get-CorrectionPrefix ($row.Value+'1.txt')) -ne $row.Value) { throw 'prefix' }
            [pscustomobject]@{ Kind=$row.Kind; Value=$row.Value; Dest=$row.Dest.Replace('/','\'); Count=[int]$row.Count }
        }
    } catch { throw '수정 기록을 읽지 못했습니다. 이 폴더의 수정 기록을 초기화한 후 다시 시도하세요.' }
}

function Test-HintDestination($Folder, $Dest) {
    if (!(Test-RelativeFolder $Dest)) { return $false }
    $path = $Folder
    foreach ($part in $Dest -split '[\\/]') {
        $path = [IO.Path]::Combine($path,$part)
        if ($part -match '^\.|(_files|\.files|_파일)$' -or (Test-DateFolder $part) -or
            !(Test-SafePath $path) -or [IO.File]::Exists($path)) { return $false }
        if ([IO.Directory]::Exists($path) -and
            (([IO.File]::GetAttributes($path) -band [IO.FileAttributes]'Hidden,System,ReparsePoint') -or
            (Test-ProjectFolder $path))) { return $false }
    }
    return $true
}

function Save-CorrectionHint($Folder, $File, [string]$Dest) {
    if ($Folder -ne $script:Downloads -or (Get-RootBlock) -or !(Test-HintDestination $Folder $Dest)) { return }
    $name = if ($File -is [string]) { [IO.Path]::GetFileName($File) } else { $File.Name }
    if (!$name -or $File -is [IO.DirectoryInfo] -or ($File -is [IO.FileInfo] -and !(Test-LooseFile $File))) { return }
    $kind = 'prefix'
    $value = Get-CorrectionPrefix $name
    if (!$value) { return }
    $path = Get-CorrectionPath $Folder
    if (!$script:CorrectionSeen.ContainsKey($path)) { $script:CorrectionSeen[$path] = @{} }
    $seen = $script:CorrectionSeen[$path]
    $Dest = $Dest.Replace('/','\')
    if ($seen[$name] -eq $Dest) { return }
    $rows = @(Read-CorrectionHints $path)
    $found = $false
    foreach ($row in $rows) {
        if ($row.Kind -ne $kind -or $row.Value -ne $value) { continue }
        if ($row.Dest -eq $seen[$name]) { $row.Count-- }
        if ($row.Dest -eq $Dest) { $row.Count++; $found = $true }
    }
    $rows = @($rows | Where-Object { $_.Count -gt 0 })
    if (!$found) { $rows += [pscustomobject]@{ Kind=$kind; Value=$value; Dest=$Dest; Count=1 } }
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    $temp = "$path.$([guid]::NewGuid()).tmp"
    try {
        [IO.File]::WriteAllText($temp,(ConvertTo-Json -InputObject $rows -Depth 3),[Text.Encoding]::UTF8)
        if ([IO.File]::Exists($path)) { [IO.File]::Replace($temp,$path,[System.Management.Automation.Language.NullString]::Value) }
        else { [IO.File]::Move($temp,$path) }
        $seen[$name] = $Dest
    } finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
}

# 바로 아래 폴더의 파일 이름만 집계한다. 일부만 보면 잘못된 추천이 생겨 한도 초과 시 전체 추론을 생략한다.
function Get-FolderEvidence($Folder,$Diagnostics) {
    $patterns = @{}
    $folders = $entries = 0
    try {
        foreach ($dir in [IO.DirectoryInfo]::new($Folder).EnumerateFileSystemInfos()) {
            if (++$entries -gt 5000) { $Diagnostics.Skipped = '확인할 항목이 5,000개를 넘었습니다.'; return }
            if ($dir -isnot [IO.DirectoryInfo]) { continue }
            if (++$folders -gt 80) { $Diagnostics.Skipped = '하위 폴더가 80개를 넘었습니다.'; return }
            if (!(Test-HintDestination $Folder $dir.Name)) { continue }
            foreach ($child in $dir.EnumerateFileSystemInfos()) {
                if (++$entries -gt 5000) { $Diagnostics.Skipped = '확인할 항목이 5,000개를 넘었습니다.'; return }
                if ($child -isnot [IO.FileInfo] -or $child.Name.StartsWith('.') -or !(Test-LooseFile $child)) { continue }
                $prefix = Get-CorrectionPrefix $child
                $extension = $child.Extension.TrimStart('.').ToLowerInvariant()
                foreach ($kind in 'prefix','extension') {
                    $value = if ($kind -eq 'prefix') { $prefix } else { $extension }
                    if (!$value -or ($kind -eq 'extension' -and $value -notmatch '^[a-z][a-z0-9]{0,15}$')) { continue }
                    $key = "$kind|$value"
                    if (!$patterns.ContainsKey($key)) {
                        $patterns[$key] = [pscustomobject]@{ Kind=$kind; Value=$value; Dest=$dir.Name; Count=0; Common=$prefix }
                    }
                    $row = $patterns[$key]
                    if ($row.Dest -ne $dir.Name) { $row.Dest = '' }
                    if ($prefix -ne $row.Common) { $row.Common = '' }
                    $row.Count++
                }
            }
        }
    } catch { $Diagnostics.Skipped = '일부 폴더에 접근할 수 없습니다.'; return }
    return $patterns
}

function Get-RuleSuggestions($Folder, $Profile, $Diagnostics=@{}) {
    if ($Folder -ne $script:Downloads -or (Get-RootBlock)) { return }
    $patterns = Get-FolderEvidence $Folder $Diagnostics
    if (!$patterns) { $patterns = @{} }
    $hints = @{}
    foreach ($row in (Read-CorrectionHints (Get-CorrectionPath $Folder))) {
        $key = "$($row.Kind)|$($row.Value)"
        if ($hints.ContainsKey($key) -or ($patterns.ContainsKey($key) -and $patterns[$key].Dest -ne $row.Dest)) {
            $row.Dest = ''
        }
        $hints[$key] = $row
    }
    $suggestions = foreach ($row in (@($hints.Values) + @($patterns.Values))) {
        if (!$row.Dest) { continue }
        $key = "$($row.Kind)|$($row.Value)"
        $manual = $hints[$key] -eq $row
        if ($manual) {
            if ($row.Count -lt 2) { continue }
            $reason = "직접 수정 $($row.Count)회"
        } else {
            if ($row.Count -lt 3 -or ($row.Kind -eq 'extension' -and $row.Common)) { continue }
            if ($hints.ContainsKey($key) -and ($hints[$key].Count -ge 2 -or $hints[$key].Dest -ne $row.Dest)) { continue }
            $reason = "기존 폴더에서 $($row.Count)개 일치"
        }
        $covered = $false
        foreach ($rule in $Profile.Rules) {
            if (($row.Kind -eq 'extension' -and $rule.Kind -eq 'extension' -and $rule.Value.TrimStart('.') -eq $row.Value) -or
                ($row.Kind -eq 'prefix' -and $rule.Kind -eq 'prefix' -and $row.Value.StartsWith($rule.Value,[StringComparison]::OrdinalIgnoreCase)) -or
                ($rule.Kind -in 'keep','contains' -and $row.Value.IndexOf($rule.Value,[StringComparison]::OrdinalIgnoreCase) -ge 0)) {
                $covered = $true; break
            }
        }
        if ($covered -or !(Test-HintDestination $Folder $row.Dest)) { continue }
        [pscustomobject]@{ Kind=$row.Kind; Value=$row.Value; Dest=$row.Dest; Reason=$reason; Count=$row.Count }
    }
    $suggestions | Sort-Object @{Expression={ $_.Reason -like '직접*' };Descending=$true},
        @{Expression={ $_.Kind -eq 'prefix' };Descending=$true},@{Expression='Count';Descending=$true},Value | Select-Object -First 12
}

# Keep the manifest and the executable separate. Never accept a download URL from JSON.
$script:Version = '1.5.1'
$script:UpdateBase = 'https://raw.githubusercontent.com/openerai/downloads-organizer'
function Test-NewVersion([string]$RemoteVersion,[string]$LocalVersion) {
    return [version]$RemoteVersion -gt [version]$LocalVersion
}

function ConvertTo-UpdateInfo([string]$Json) {
    $document = ConvertFrom-Json -InputObject $Json -ErrorAction Stop
    if (!$Json.TrimStart().StartsWith('{') -or $document.version -isnot [string] -or
        $document.version -notmatch '^(0|[1-9][0-9]{0,5})\.(0|[1-9][0-9]{0,5})\.(0|[1-9][0-9]{0,5})\z' -or
        $document.sha256 -isnot [string] -or $document.sha256 -notmatch '^[0-9a-f]{64}\z' -or
        $document.notes -isnot [array] -or $document.notes.Count -lt 1 -or $document.notes.Count -gt 8) {
        throw '버전 정보가 올바르지 않습니다.'
    }
    foreach ($line in $document.notes) {
        if ($line -isnot [string] -or [string]::IsNullOrWhiteSpace($line) -or
            $line.Length -gt 240 -or $line -match '[\x00-\x1f\x7f]') { throw '업데이트 설명을 확인할 수 없습니다.' }
    }
    return [pscustomobject]@{ Version=$document.version; Sha256=$document.sha256; Notes=$document.notes }
}

function New-UpdateRequest($Info=$null) {
    Add-Type -AssemblyName System.Net.Http -ErrorAction Stop
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $handler = [Net.Http.HttpClientHandler]::new()
    $handler.AllowAutoRedirect = $false
    $client = [Net.Http.HttpClient]::new($handler)
    try {
        if ($Info) {
            if ($Info.Version -notmatch '^[0-9]+\.[0-9]+\.[0-9]+\z') { throw '잘못된 버전입니다.' }
            $uri = "$script:UpdateBase/v$($Info.Version)/DownloadsOrganizer.ps1"
            $client.MaxResponseContentBufferSize = 4MB
            $client.Timeout = [TimeSpan]::FromSeconds(45)
        } else {
            $uri = "$script:UpdateBase/main/version.json?check=$([DateTime]::UtcNow.Ticks)"
            $client.MaxResponseContentBufferSize = 32KB
            $client.Timeout = [TimeSpan]::FromSeconds(10)
        }
        $client.DefaultRequestHeaders.UserAgent.ParseAdd("DownloadsOrganizer/$script:Version")
        return [pscustomobject]@{ Client=$client; Task=$client.GetByteArrayAsync($uri) }
    } catch { $client.Dispose(); throw }
}

function Read-UpdateResponse($Request) {
    try {
        $bytes = $Request.Task.GetAwaiter().GetResult()
        $text = [Text.UTF8Encoding]::new($false,$true).GetString($bytes).TrimStart([char]0xFEFF)
        return ConvertTo-UpdateInfo $text
    } finally { $Request.Client.Dispose() }
}

function Get-UpdateHash([byte[]]$Bytes) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-','') }
    finally { $sha.Dispose() }
}

function Get-AppScriptVersion([byte[]]$Bytes) {
    if ($Bytes.Length -lt 3 -or $Bytes[0] -ne 239 -or $Bytes[1] -ne 187 -or $Bytes[2] -ne 191) {
        throw '앱 파일의 인코딩을 확인할 수 없습니다.'
    }
    $source = [Text.UTF8Encoding]::new($false,$true).GetString($Bytes,3,($Bytes.Length-3))
    $found = [regex]::Matches($source,'(?m)^\$script:Version\s*=\s*''([0-9]+\.[0-9]+\.[0-9]+)''\s*$')
    if ($found.Count -ne 1) { throw '앱 버전을 확인할 수 없습니다.' }
    $parseErrors = $null
    [void][Management.Automation.Language.Parser]::ParseInput($source,[ref]$null,[ref]$parseErrors)
    if ($parseErrors.Count) { throw '현재 PowerShell에서 새 앱 파일을 읽을 수 없습니다.' }
    return $found[0].Groups[1].Value
}

function Write-UpdateStamp($AppDir,$Version) {
    $path = [IO.Path]::Combine($AppDir,'version.txt')
    $temp = "$path.$([guid]::NewGuid()).tmp"
    try {
        [IO.File]::WriteAllText($temp,$Version,[Text.Encoding]::ASCII)
        if ([IO.File]::Exists($path)) {
            [IO.File]::Replace($temp,$path,[System.Management.Automation.Language.NullString]::Value)
        } else { [IO.File]::Move($temp,$path) }
    } finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
}

function Restore-AppUpdate($AppDir,$Info) {
    $path = [IO.Path]::Combine($AppDir,'DownloadsOrganizer.ps1')
    if ((Get-UpdateHash ([IO.File]::ReadAllBytes($path))) -ne $Info.Sha256) {
        throw '다른 버전이 이미 설치되어 이전 파일로 덮어쓰지 않았습니다.'
    }
    $old = [IO.File]::ReadAllBytes("$path.bak")
    $version = Get-AppScriptVersion $old
    if (!(Test-NewVersion $Info.Version $version)) { throw '이전 버전의 백업을 확인하세요.' }
    [IO.File]::Replace("$path.bak",$path,[System.Management.Automation.Language.NullString]::Value)
    Write-UpdateStamp $AppDir $version
}

function Install-AppUpdate($AppDir,$Info,[byte[]]$Bytes) {
    if (!$Bytes.Length -or $Bytes.Length -gt 4MB -or (Get-UpdateHash $Bytes) -ne $Info.Sha256) {
        throw '새 파일의 SHA-256이 일치하지 않습니다. 잠시 후 다시 확인하세요.'
    }
    if ((Get-AppScriptVersion $Bytes) -ne $Info.Version) { throw '다운로드한 앱의 버전이 일치하지 않습니다.' }
    $path = [IO.Path]::Combine($AppDir,'DownloadsOrganizer.ps1')
    if (Test-Path -LiteralPath ([IO.Path]::Combine($AppDir,'.git'))) {
        throw '소스 저장소에서는 파일을 교체하지 않습니다. 설치본이나 압축을 푼 실행본을 사용하세요.'
    }
    foreach ($file in $path,"$path.bak",([IO.Path]::Combine($AppDir,'version.txt'))) {
        if ([IO.File]::Exists($file) -and ([IO.File]::GetAttributes($file) -band [IO.FileAttributes]::ReparsePoint)) {
            throw '연결된 파일은 업데이트할 수 없습니다.'
        }
    }
    $installed = Get-AppScriptVersion ([IO.File]::ReadAllBytes($path))
    if (!(Test-NewVersion $Info.Version $installed)) { throw '이미 같거나 더 높은 버전이 설치되어 있습니다. 앱을 다시 여세요.' }

    # Stage beside the executable so replacement and backup happen in one filesystem operation.
    $temp = "$path.$([guid]::NewGuid()).tmp"
    try {
        [IO.File]::WriteAllBytes($temp,$Bytes)
        [IO.File]::Replace($temp,$path,"$path.bak")
        try { Write-UpdateStamp $AppDir $Info.Version }
        catch {
            Restore-AppUpdate $AppDir $Info
            throw '버전 기록을 저장하지 못했습니다. 폴더 쓰기 권한을 확인하세요.'
        }
    } finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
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
function New-Caption($Text,$X,$Y,$Width,$Height,$Font,$Color,$Anchor='Top,Left',$Parent=$Form) {
    $label = [Windows.Forms.Label]::new()
    $label.SetBounds($X,$Y,$Width,$Height)
    $label.Font = $Font
    $label.ForeColor = $Color
    $label.Text = $Text
    $label.TextAlign = 'MiddleLeft'
    $label.AutoEllipsis = $true
    $label.UseMnemonic = $false
    $label.Anchor = $Anchor
    $Parent.Controls.Add($label)
    return $label
}
function New-Action($Text,$X,$Y,$Width,$Height,$Anchor='Top,Right',$Quiet=$false,$Parent=$Form) {
    $button = [JournalUI.Pill]::new()
    $button.Text = $Text
    $button.Font = $buttonFont
    $button.Quiet = $Quiet
    $button.SetBounds($X,$Y,$Width,$Height)
    $button.Anchor = $Anchor
    $Parent.Controls.Add($button)
    return $button
}
$Title = New-Caption '다운로드 정리' 28 20 230 44 (New-JournalFont 32 Bold) $Form.ForeColor
$Subtitle = New-Caption '정리할 폴더를 창에 끌어오거나 직접 선택하세요.' 30 ($Title.Bottom + 4) 530 24 $Form.Font $soft
$BtnUpdate = New-Action '업데이트 확인' 450 $Title.Top 166 $Title.Height
$BtnProfile = New-Action '정리 설정' 626 $Title.Top 132 $Title.Height
$BtnUndo = New-Action '마지막 이동 되돌리기' 770 $Title.Top 172 $Title.Height 'Top,Right' $true
$BtnOpen = New-Action '폴더 열기' 956 $Title.Top 136 $Title.Height
$PathLabel = New-Caption $script:Downloads 32 104 758 48 (New-JournalFont 16 SemiBold) $accent 'Top,Left,Right'
$PathLabel.BackColor = [JournalUI.PaintKit]::Panel
$PathLabel.Padding = [Windows.Forms.Padding]::new(16,0,12,0)
$BtnDefaultFolder = New-Action '다운로드로 초기화' 804 104 152 48 'Top,Right' $true
$BtnFolder = New-Action '폴더 선택' 960 104 132 48

$Summary = New-Caption '이동 미리보기' 30 166 700 40 (New-JournalFont 17 SemiBold) $Form.ForeColor 'Top,Left,Right'
$BtnChange = New-Action '위치 변경' 750 166 122 40
$BtnChange.AccessibleDescription = '미리보기에서 파일 하나를 선택하고 F2를 눌러도 됩니다.'
$BtnAll = New-Action '추천 선택' 878 166 104 40 'Top,Right' $true
$BtnNone = New-Action '선택 해제' 984 166 108 40 'Top,Right' $true
$List = [JournalUI.Files]::new()
$List.View = 'Details'
$List.FullRowSelect = $true
$List.MultiSelect = $false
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
[void]$List.Columns.Add('항목명',330)
[void]$List.Columns.Add('수정일',160)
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
$Empty = New-Caption '스캔을 시작하면 항목별 이동 경로와 분류 근거가 표시됩니다.' 48 288 1024 216 (New-JournalFont 17 SemiBold) $soft 'Top,Bottom,Left,Right'
$Empty.BackColor = $List.BackColor
$Empty.TextAlign = 'MiddleCenter'
$Empty.SetBounds(32,252,1056,350)
$Empty.BringToFront()

$IncludeSkills = [JournalUI.Option]::new()
$IncludeSkills.Text = '스킬 폴더도 통째로 이동 제안'
$IncludeSkills.SetBounds(32,625,276,36)
$IncludeSkills.Anchor = 'Bottom,Left'
$Form.Controls.Add($IncludeSkills)
$BtnScan = New-Action '스캔 시작' 756 616 144 54 'Bottom,Right'
$BtnRun = New-Action '선택 항목 이동' 908 616 184 54 'Bottom,Right'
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
    $BtnChange.Enabled = $ready -and $List.SelectedItems.Count -eq 1 -and !$List.SelectedItems[0].Tag.IsFolder
    $List.Visible = $ready -or $script:Busy
    $Empty.Visible = !$ready -and !$script:Busy
}


function Update-Selection {
    $count = $List.CheckedItems.Count
    $BtnRun.Enabled = $count -gt 0 -and !$script:Busy
    $BtnRun.Text = "$($count)개 이동"
    $Summary.Text = "이동 후보 $($List.Items.Count)개    /    선택 $($count)개    /    검토 $($script:Reviews.Count)개    /    유지 $($script:Protected + $script:AlreadyOk)개"
    Update-Actions
}

function Set-Checks($Checked) {
    $script:Batch = $true
    $List.BeginUpdate()
    try {
        foreach ($row in $List.Items) {
            $row.Checked = $Checked -and !$row.Tag.Unknown
        }
    } finally {
        $List.EndUpdate()
        Resize-Columns
        $script:Batch = $false
        Update-Selection
    }
}

$List.Add_SelectedIndexChanged({ Update-Actions })
$List.Add_ItemChecked({ if (!$script:Batch) { Update-Selection; $List.Invalidate() } })
$BtnAll.Add_Click({ Set-Checks $true })
$BtnNone.Add_Click({ Set-Checks $false })

function Set-Busy($Busy) {
    $script:Busy = $Busy
    foreach ($c in @($BtnFolder,$BtnDefaultFolder,$BtnUpdate,$BtnScan,$BtnAll,$BtnNone,$BtnUndo,$BtnProfile,$IncludeSkills,$List)) {
        $c.Enabled = !$Busy
    }
    $BtnRun.Enabled = !$Busy -and $List.CheckedItems.Count -gt 0
    Update-Actions
}
$Form.Add_FormClosing({ if ($script:Busy) { $_.Cancel = $true } })

# Only show a badge at startup. The user chooses whether to download and restart.
function Set-UpdateBadge($Info) {
    $available = $Info -and (Test-NewVersion $Info.Version $script:Version)
    $BtnUpdate.Primary = [bool]$available
    $BtnUpdate.Text = if ($available) { "새 버전 v$($Info.Version)" } else { '업데이트 확인' }
}

function Stop-BackgroundCheck {
    if ($script:CheckTimer) {
        $script:CheckTimer.Stop()
        $script:CheckTimer.Dispose()
        $script:CheckTimer = $null
    }
    if ($script:CheckRequest) {
        $script:CheckRequest.Client.Dispose()
        $script:CheckRequest = $null
    }
}

function Start-BackgroundCheck {
    try {
        $script:CheckRequest = New-UpdateRequest
        $script:CheckTimer = [Windows.Forms.Timer]::new()
        $script:CheckTimer.Interval = 250
        $script:CheckTimer.Add_Tick({
            if (!$script:CheckRequest -or !$script:CheckRequest.Task.IsCompleted) { return }
            try { Set-UpdateBadge (Read-UpdateResponse $script:CheckRequest) }
            catch { } # Offline startup must not interrupt the organizer.
            finally { Stop-BackgroundCheck }
        })
        $script:CheckTimer.Start()
    } catch { Stop-BackgroundCheck }
}

function Start-UpdatedApp($AppDir,$State) {
    $id = [guid]::NewGuid().ToString('N')
    $State.Signal = [Threading.EventWaitHandle]::new($false,'ManualReset',"Local\DownloadsOrganizer-$id")
    $app = [IO.Path]::Combine($AppDir,'DownloadsOrganizer.ps1')
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $arguments = '-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $app + '" -UpdateSignal ' + $id
    $State.Process = Start-Process -FilePath $ps -ArgumentList $arguments -WorkingDirectory $AppDir -WindowStyle Hidden -PassThru -ErrorAction Stop
    $State.Watch = [Diagnostics.Stopwatch]::StartNew()
}

function Show-UpdateDialog {
    Stop-BackgroundCheck
    $window = [Windows.Forms.Form]::new()
    $window.Text = '업데이트 확인'
    $window.StartPosition = 'CenterParent'
    $window.FormBorderStyle = 'FixedDialog'
    $window.ClientSize = [Drawing.Size]::new(620,416)
    $window.MaximizeBox = $window.MinimizeBox = $window.ShowInTaskbar = $false
    $window.Font = $Form.Font
    $window.BackColor = [JournalUI.PaintKit]::Bg
    $window.ForeColor = [JournalUI.PaintKit]::Ink
    $window.Add_HandleCreated({
        $dark = 1
        [void][JournalUI.PaintKit]::DwmSetWindowAttribute($window.Handle,20,[ref]$dark,4)
    })
    $headingFont = New-JournalFont 24 Bold
    $heading = New-Caption '새 버전을 확인하고 있습니다' 24 20 572 38 $headingFont $window.ForeColor -Parent $window
    $versions = New-Caption "현재 버전    v$script:Version" 24 62 572 28 $buttonFont $accent -Parent $window
    $details = [Windows.Forms.TextBox]::new()
    $details.Multiline = $details.ReadOnly = $true
    $details.BorderStyle = 'None'
    $details.ScrollBars = 'Vertical'
    $details.BackColor = [JournalUI.PaintKit]::Panel
    $details.ForeColor = $window.ForeColor
    $details.AccessibleName = '변경 내용'
    $details.SetBounds(14,16,540,128)
    $frame = [Windows.Forms.Panel]::new()
    $frame.SetBounds(26,106,568,160)
    $frame.BackColor = $details.BackColor
    $frame.Controls.Add($details)
    $window.Controls.Add($frame)
    $hint = New-Caption '' 24 276 572 54 $window.Font $soft -Parent $window
    $closeUpdate = New-Action '닫기' 292 346 110 46 -Parent $window
    $closeUpdate.DialogResult = 'Cancel'
    $window.CancelButton = $closeUpdate
    $install = New-Action '확인 중' 406 346 192 46 -Parent $window
    $install.Primary = $true
    $install.Enabled = $false
    $state = @{ Phase='Idle'; Replaced=$false; Request=$null; Info=$null }
    $poll = [Windows.Forms.Timer]::new()
    $poll.Interval = 150
    function Close-UpdateHandles {
        if ($state.Request) { $state.Request.Client.Dispose(); $state.Request = $null }
        foreach ($name in 'Signal','Process','Lock') {
            if ($state[$name]) { $state[$name].Dispose(); $state[$name] = $null }
        }
    }
    function Show-UpdateFailure($Reason) {
        $poll.Stop()
        $heading.Text = '업데이트를 완료하지 못했습니다'
        if ($state.Replaced) {
            if ($state.Signal) { $state.Signal.Dispose(); $state.Signal = $null }
            try {
                Restore-AppUpdate $PSScriptRoot $state.Info
                $Reason += [Environment]::NewLine + '이전 버전으로 복구했습니다.'
            } catch { $Reason += [Environment]::NewLine + "복구 상태를 확인하세요. $($_.Exception.Message)" }
            $state.Replaced = $false
        }
        Close-UpdateHandles
        $state.Phase = 'Error'
        $details.Text = $Reason
        $hint.Text = '현재 창은 계속 사용할 수 있습니다.'
        $closeUpdate.Enabled = $true
        $install.Text = '다시 확인'
        $install.Enabled = $true
    }
    function Begin-UpdateCheck {
        $state.Phase = 'Check'
        $heading.Text = '새 버전을 확인하고 있습니다'
        $details.Text = 'GitHub에서 버전 정보와 변경 내용을 확인합니다.'
        $hint.Text = '업데이트를 설치하기 전까지 앱 파일은 바뀌지 않습니다.'
        $install.Text = '확인 중'
        $install.Enabled = $false
        try { $state.Request = New-UpdateRequest; $poll.Start() }
        catch { Show-UpdateFailure '인터넷 연결을 확인하고 다시 시도하세요.' }
    }
    function Show-UpdateInfo($Info) {
        $state.Info = $Info
        Set-UpdateBadge $Info
        $install.Enabled = $true
        $versions.Text = "현재 버전    v$script:Version      /      공개 버전    v$($Info.Version)"
        $details.Lines = @("v$($Info.Version) 변경 내용",'') + @($Info.Notes | ForEach-Object { "•  $_" })
        if (Test-NewVersion $Info.Version $script:Version) {
            $state.Phase = 'Ready'
            $heading.Text = '새 버전을 사용할 수 있습니다'
            $hint.Text = '재시작하면 현재 미리보기와 이번만 적용한 변경은 사라집니다.' + [Environment]::NewLine + '저장한 설정과 규칙, 이동 기록은 유지됩니다.'
            $closeUpdate.Text = '나중에'
            $install.Text = '업데이트 후 재시작'
        } else {
            $state.Phase = 'Current'
            $heading.Text = '이미 최신 버전입니다'
            $hint.Text = '앱을 열 때 새 버전이 있으면 상단 버튼에 표시됩니다.'
            $closeUpdate.Visible = $false
            $install.Text = '확인'
        }
    }
    $window.Add_FormClosing({
        if ($state.Phase -in 'Download','Restart') { $_.Cancel = $true }
    })
    $install.Add_Click({
        if ($state.Phase -eq 'Current') { $window.Close(); return }
        if ($state.Phase -eq 'Error') { Begin-UpdateCheck; return }
        if ($state.Phase -ne 'Ready') { return }
        $state.Phase = 'Download'
        $heading.Text = '새 버전을 받고 있습니다'
        $hint.Text = '받은 파일을 검증하고 현재 버전을 백업합니다.'
        $closeUpdate.Enabled = $install.Enabled = $false
        $install.Text = '업데이트 중'
        try { $state.Request = New-UpdateRequest $state.Info; $poll.Start() }
        catch { Show-UpdateFailure '새 버전을 받을 수 없습니다. 인터넷 연결을 확인하세요.' }
    })
    $poll.Add_Tick({
        if ($state.Phase -eq 'Restart') {
            if ($state.Signal.WaitOne(0)) {
                $poll.Stop()
                $state.Phase = 'Done'
                $window.DialogResult = 'OK'
            } elseif ($state.Process.HasExited -or $state.Watch.Elapsed.TotalSeconds -gt 45) {
                Show-UpdateFailure '새 버전의 창을 열지 못했습니다.'
            }
            return
        }
        if (!$state.Request -or !$state.Request.Task.IsCompleted) { return }
        $poll.Stop()
        if ($state.Phase -eq 'Check') {
            try { Show-UpdateInfo (Read-UpdateResponse $state.Request) }
            catch { Show-UpdateFailure 'GitHub에서 버전 정보를 확인하지 못했습니다. 인터넷 연결을 확인하고 다시 시도하세요.' }
            return
        }
        if ($state.Phase -ne 'Download') { return }
        try { $bytes = $state.Request.Task.GetAwaiter().GetResult() }
        catch { Show-UpdateFailure '새 버전을 받을 수 없습니다. 잠시 후 다시 확인하세요.'; return }
        finally { if ($state.Request) { $state.Request.Client.Dispose(); $state.Request = $null } }
        try {
            $lockPath = [IO.Path]::Combine($PSScriptRoot,'DownloadsOrganizer.update.lock')
            $state.Lock = [IO.FileStream]::new($lockPath,'CreateNew','ReadWrite','None',1,'DeleteOnClose')
            Install-AppUpdate $PSScriptRoot $state.Info $bytes
            $state.Replaced = $true
            $state.Phase = 'Restart'
            $heading.Text = '새 창을 열고 있습니다'
            $hint.Text = '새 버전이 열리면 이 창이 자동으로 닫힙니다.'
            Start-UpdatedApp $PSScriptRoot $state
            $poll.Start()
        } catch { Show-UpdateFailure $_.Exception.Message }
    })
    $window.Add_Shown({ Begin-UpdateCheck })
    try {
        if ($window.ShowDialog($Form) -eq 'OK') { $Form.Close() }
    } finally {
        $poll.Stop()
        $poll.Dispose()
        Close-UpdateHandles
        $window.Dispose()
        $headingFont.Dispose()
    }
}

$BtnUpdate.Add_Click({ if (!$script:Busy) { Show-UpdateDialog } })
$Form.Add_FormClosed({ Stop-BackgroundCheck })
$Form.Add_Shown({
    if ($NoShow -or $LibraryOnly) { return }
    if (!$UpdateSignal) { Start-BackgroundCheck; return }
    # Only acknowledge a real, fully initialized window to the old process.
    try {
        if ($UpdateSignal -notmatch '^[a-f0-9]{32}\z') { throw '잘못된 재시작 요청입니다.' }
        $ready = [Threading.EventWaitHandle]::OpenExisting("Local\DownloadsOrganizer-$UpdateSignal")
        try { [void]$ready.Set() } finally { $ready.Dispose() }
        $Status.Text = "v$script:Version 업데이트를 완료했습니다. 저장된 설정과 규칙을 유지했습니다."
        $Form.Activate()
    } catch { $Form.Close() }
})

function Clear-Preview {
    $script:Reviews = [Collections.Generic.List[object]]::new()
    $List.Items.Clear()
    $BtnRun.Text = '선택 항목 이동'
    $BtnRun.Enabled = $false
    $Empty.Text = '스캔을 시작하면 항목별 이동 경로와 분류 근거가 표시됩니다.'
    Update-Actions
}

function Show-OverrideDialog($Entry) {
    if ($Entry.IsFolder) { return }
    $file = $Entry.File
    $prefix = Get-CorrectionPrefix $file
    $dialog = [Windows.Forms.Form]::new()
    $dialog.Text = '이동 위치 변경'
    $dialog.StartPosition = 'CenterParent'
    $dialog.FormBorderStyle = 'FixedDialog'
    $dialog.ClientSize = [Drawing.Size]::new(644,454)
    $dialog.MaximizeBox = $dialog.MinimizeBox = $dialog.ShowInTaskbar = $false
    $dialog.Font = $Form.Font
    $dialog.BackColor = [JournalUI.PaintKit]::Bg
    $dialog.ForeColor = $ink = [JournalUI.PaintKit]::Ink
    $dialog.Add_HandleCreated({
        $dark = 1
        [void][JournalUI.PaintKit]::DwmSetWindowAttribute($dialog.Handle,20,[ref]$dark,4)
    })
    function New-OverrideField($Name,$X,$Y,$Width) {
        $field = [Windows.Forms.TextBox]::new()
        $field.SetBounds($X,$Y,$Width,28)
        $field.BorderStyle = 'FixedSingle'
        $field.BackColor = [JournalUI.PaintKit]::Panel
        $field.ForeColor = $ink
        $field.AccessibleName = $Name
        $dialog.Controls.Add($field)
        return $field
    }
    $heading = New-JournalFont 24 Bold
    [void](New-Caption '이동 위치 변경' 24 18 596 32 $heading $ink -Parent $dialog)
    [void](New-Caption $file.Name 24 52 596 26 $buttonFont $accent -Parent $dialog)
    [void](New-Caption '이동할 폴더' 24 94 100 26 $buttonFont $ink -Parent $dialog)
    [void](New-Caption $script:Downloads 128 94 492 26 $dialog.Font $soft -Parent $dialog)
    $target = New-OverrideField '이동할 하위 폴더' 26 132 472
    $target.Text = $Entry.Dest
    $browse = New-Action '폴더 선택' 506 122 116 42 -Parent $dialog
    $browse.Add_Click({
        $picker = [Windows.Forms.FolderBrowserDialog]::new()
        try {
            $picker.Description = '정리할 폴더 안에서 이동할 하위 폴더를 선택하세요.'
            $picker.ShowNewFolderButton = $false
            $picker.SelectedPath = $script:Downloads
            if ($picker.ShowDialog($dialog) -ne 'OK') { return }
            $root = $script:Downloads.TrimEnd('\') + '\'
            $selected = [IO.Path]::GetFullPath($picker.SelectedPath).TrimEnd('\')
            if (!$selected.StartsWith($root,[StringComparison]::OrdinalIgnoreCase)) {
                throw '정리할 폴더 안의 하위 폴더를 선택하세요.'
            }
            $target.Text = $selected.Substring($root.Length)
        } catch {
            [void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'폴더 확인','OK','Warning')
        } finally { $picker.Dispose() }
    })
    [void](New-Caption '새 폴더는 경로를 직접 입력하세요. 예시   업무\영수증' 24 162 596 26 $dialog.Font $soft -Parent $dialog)

    [void](New-Caption '적용 범위' 24 207 116 30 $buttonFont $ink -Parent $dialog)
    $once = New-Action '이번만 적용' 140 200 152 42 -Parent $dialog
    $always = New-Action '규칙으로 저장' 296 200 152 42 -Parent $dialog
    $hint = New-Caption '' 24 248 596 26 $dialog.Font $soft -Parent $dialog
    $remember = [JournalUI.Option]::new()
    $remember.SetBounds(26,284,592,30)
    $remember.Font = $buttonFont
    $remember.Text = '다음 추천을 위해 이 패턴 기록'
    $dialog.Controls.Add($remember)
    $history = New-Caption '' 24 318 596 48 $dialog.Font $soft -Parent $dialog
    $history.Text = if ($prefix) {
        "이 PC에 이동 위치와 횟수, 아래 파일명 시작 문구를 저장합니다.`r`n$prefix"
    } else { '일정한 시작 문구를 찾지 못해 추천 기록을 남길 수 없습니다.' }

    $kinds = @('prefix','contains','extension')
    $condition = [Windows.Forms.ComboBox]::new()
    $condition.SetBounds(26,286,168,28)
    $condition.AccessibleName = '규칙 조건'
    $condition.FlatStyle = 'Flat'
    $condition.DropDownStyle = 'DropDownList'
    $condition.BackColor = [JournalUI.PaintKit]::Panel
    $condition.ForeColor = $ink
    $condition.Items.AddRange(@('파일명 시작','파일명 포함','확장자 일치'))
    $dialog.Controls.Add($condition)
    $value = New-OverrideField '규칙에 사용할 문구 또는 확장자' 206 286 412
    $condition.Add_SelectedIndexChanged({
        $value.Text = switch ($kinds[$condition.SelectedIndex]) {
            'prefix'    { if ($prefix) { $prefix } else { $file.BaseName } }
            'contains'  { $file.BaseName }
            'extension' { $file.Extension.TrimStart('.') }
        }
    })
    $condition.SelectedIndex = if ($prefix) { 0 } else { 1 }
    $ruleHint = New-Caption '같은 조건의 규칙은 교체합니다. 이번만 직접 지정한 다른 파일은 그대로 둡니다.' 24 318 596 28 $dialog.Font $soft -Parent $dialog
    $cancel = New-Action '취소' 360 388 96 44 -Parent $dialog
    $cancel.DialogResult = 'Cancel'
    $dialog.CancelButton = $cancel
    $apply = New-Action '위치 변경' 460 388 162 44 -Parent $dialog
    $apply.Primary = $true
    $dialog.AcceptButton = $apply
    function Set-OverrideMode($saveRule) {
        $once.Primary = !$saveRule
        $always.Primary = $saveRule
        $once.AccessibleDescription = if ($saveRule) { '' } else { '선택됨' }
        $always.AccessibleDescription = if ($saveRule) { '선택됨' } else { '' }
        $condition.Visible = $value.Visible = $ruleHint.Visible = $saveRule
        $remember.Visible = $history.Visible = !$saveRule
        $remember.Enabled = !$saveRule -and !!$prefix
        if (!$remember.Enabled) { $remember.Checked = $false }
        $hint.Text = if ($saveRule) { '유지 규칙 다음에 적용합니다. 위치가 함께 바뀐 다른 파일은 선택 해제됩니다.' }
                     else { '현재 미리보기에서 이 파일의 위치만 바꿉니다. 다시 스캔하면 초기화됩니다.' }
        $apply.Text = if ($saveRule) { '규칙 저장' } else { '위치 변경' }
    }
    $once.Add_Click({ Set-OverrideMode $false })
    $always.Add_Click({ Set-OverrideMode $true })
    Set-OverrideMode $false
    $apply.Add_Click({
        try {
            $dest = $target.Text.Trim().Replace('/','\')
            if (!(Test-RelativeFolder $dest)) { throw '하위 폴더 이름을 입력하세요. 예시   업무\영수증' }
            if (!(Test-RouteFolder $dest 'manual')) { throw '이 위치는 사용할 수 없습니다. 날짜 폴더와 프로젝트는 보호됩니다.' }
            $rule = $null
            if ($always.Primary) {
                $rule = [pscustomobject]@{ Kind=$kinds[$condition.SelectedIndex]; Value=$value.Text.Trim(); Dest=$dest }
                $test = [pscustomobject]@{ Mode='model'; Rules=@($rule) }
                [void](Assert-Profile $test)
                if (!(Get-UserRoute $file $test)) { throw '조건이 선택한 파일과 일치하지 않습니다.' }
            }
            $dialog.Tag = [pscustomobject]@{ Dest=$dest; Rule=$rule; Remember=$remember.Checked }
            $dialog.DialogResult = 'OK'
        } catch {
            [void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'이동 위치 확인','OK','Warning')
        }
    })
    try {
        if ($dialog.ShowDialog($Form) -eq 'OK') { return $dialog.Tag }
    } finally {
        $dialog.Dispose()
        $heading.Dispose()
    }
}

function Set-PreviewDestination($Item,$Result) {
    $entry = $Item.Tag
    $dest = $Result.Dest
    if ($script:Busy -or $Item.ListView -ne $List -or $entry.IsFolder -or $entry.Root -ne $script:Downloads -or
        (Get-RootBlock) -or !(Test-RouteFolder $dest 'manual')) {
        throw '이 항목이나 이동 위치가 보호되어 있습니다. 다시 스캔하세요.'
    }
    $file = [IO.FileInfo]::new($entry.File.FullName)
    if ($file.DirectoryName -ne $script:Downloads -or !$file.Exists -or !(Test-LooseFile $file) -or
        $file.LastWriteTimeUtc.Ticks -ne $entry.SnapshotTicks -or $file.Length -ne $entry.SnapshotSize) {
        throw '파일이 변경되었습니다. 다시 스캔하세요.'
    }
    $profileNow = Get-FolderProfile $script:Downloads
    if ((Get-UserRoute $file $profileNow).Keep) { throw '이 파일에는 유지 규칙이 적용됩니다.' }
    $basis = '직접 지정'
    $message = '이번 미리보기에만 적용했습니다. 이동 버튼을 누르기 전까지 파일은 그대로입니다.'
    if ($Result.Rule) {
        $rule = $Result.Rule
        $single = [pscustomobject]@{ Mode='model'; Rules=@($rule) }
        Assert-Profile $single
        if ($rule.Kind -eq 'keep' -or (Get-UserRoute $file $single).Dest -ne $dest) { throw '선택 파일과 규칙이 일치하지 않습니다.' }
        $others = @($profileNow.Rules | Where-Object {
            $_.Kind -ne $rule.Kind -or $(if ($rule.Kind -eq 'extension') {
                $_.Value.TrimStart('.') -ne $rule.Value.TrimStart('.')
            } else { $_.Value -ne $rule.Value })
        })
        $profileNow.Rules = @($rule) + $others
        Save-FolderProfile $script:Downloads $profileNow
        $script:Profile = $profileNow
        Show-ProfileSummary
        $basis = "내 규칙 · $($rule.Value)"
        # Refresh other matches without silently selecting a new destination for them.
        $changed = 0
        $script:Batch = $true
        $List.BeginUpdate()
        try {
            foreach ($other in $List.Items) {
                $target = $other.Tag
                if ($other -eq $Item -or $target.IsFolder -or $target.Basis -eq '직접 지정' -or
                    $target.Dest -eq $dest -or !(Get-UserRoute $target.File $single)) { continue }
                $target.Dest = $dest
                $target.Basis = "확인 필요 · $($rule.Value)"
                if (!$target.Unknown) { $script:Reviews.Add($other) }
                $target.Unknown = $true
                $other.SubItems[2].Text = $dest
                $other.SubItems[3].Text = $target.Basis
                $other.ToolTipText = "$($target.File.Name)   →   $dest"
                $other.Checked = $false
                $changed++
            }
        } finally { $List.EndUpdate(); $script:Batch = $false }
        $message = if ($changed) { "규칙을 저장했습니다. 위치가 함께 바뀐 다른 파일 $($changed)개는 검토 후 체크하세요." }
            else { '규칙을 저장했습니다. 다음 스캔부터 일치하는 파일에 자동으로 적용됩니다.' }
    } elseif ($Result.Remember) {
        if (!(Get-CorrectionPrefix $file) -or !(Test-HintDestination $script:Downloads $dest)) {
            throw '추천용 기록을 남길 수 없습니다. 기록 옵션을 끄고 다시 시도하세요.'
        }
        Save-CorrectionHint $script:Downloads $file $dest
        $message = '이번 미리보기에 적용하고 시작 문구를 기록했습니다. 정리 설정에서 규칙 추천을 확인하세요.'
    }
    $entry.Dest = $dest
    $entry.Basis = $basis
    $entry.Unknown = $false
    [void]$script:Reviews.Remove($Item)
    $Item.SubItems[2].Text = $dest
    $Item.SubItems[3].Text = $basis
    $Item.ToolTipText = "$($file.Name)   →   $dest"
    $Item.Checked = $true
    Update-Selection
    $Status.Text = $message
}
$BtnChange.Add_Click({
    if (!$BtnChange.Enabled) { return }
    $item = $List.SelectedItems[0]
    try {
        $result = Show-OverrideDialog $item.Tag
        if ($result) { Set-PreviewDestination $item $result }
    } catch { [void][Windows.Forms.MessageBox]::Show($Form,$_.Exception.Message,'위치 변경 실패','OK','Warning') }
})
$List.Add_KeyDown({
    if ($_.KeyCode -eq 'F2') {
        $_.SuppressKeyPress = $true
        $BtnChange.PerformClick()
    }
})

function Show-RulePicker($Owner,$Items,[switch]$Suggestions) {
    $pick = [Windows.Forms.Form]::new()
    $pick.Text = if ($Suggestions) { '규칙 추천' } else { '업무별 템플릿' }
    $pick.StartPosition = 'CenterParent'
    $pick.FormBorderStyle = 'FixedDialog'
    $listHeight = 72 * [Math]::Min(5, $Items.Count)
    $pick.ClientSize = [Drawing.Size]::new(712,($listHeight+172))
    $pick.MaximizeBox = $pick.MinimizeBox = $pick.ShowInTaskbar = $false
    $pick.BackColor = $Owner.BackColor
    $pick.ForeColor = $Owner.ForeColor
    $pick.Font = $Owner.Font
    $pick.Add_HandleCreated({
        $dark = 1
        [void][JournalUI.PaintKit]::DwmSetWindowAttribute($pick.Handle,20,[ref]$dark,4)
    })
    $heading = New-JournalFont 24 Bold
    [void](New-Caption $pick.Text 24 18 664 32 $heading $pick.ForeColor -Parent $pick)
    $help = if ($Suggestions) { '선택한 규칙을 목록 끝에 추가합니다. 순서를 확인하고 설정을 저장하세요.' }
        else { '한 가지를 선택해 현재 편집 내용을 교체합니다. 저장하기 전에 수정하거나 취소할 수 있습니다.' }
    [void](New-Caption $help 24 52 664 28 $pick.Font $soft -Parent $pick)
    $panel = [Windows.Forms.Panel]::new()
    $panel.SetBounds(26,94,660,$listHeight)
    $panel.AutoScroll = $true
    $pick.Controls.Add($panel)
    $cancelPick = New-Action '취소' 432 ($listHeight+106) 96 44 -Parent $pick
    $cancelPick.DialogResult = 'Cancel'
    $pick.CancelButton = $cancelPick
    $confirm = New-Action '템플릿 사용' 532 ($listHeight+106) 158 44 -Parent $pick
    if ($Suggestions) { $confirm.Text = '목록에 추가' }
    $confirm.Primary = $true
    $confirm.Enabled = $false
    $confirm.DialogResult = 'OK'
    $options = @(for ($n=0; $n -lt $Items.Count; $n++) {
        $candidate = $Items[$n]
        $tile = [Windows.Forms.Panel]::new()
        $tile.SetBounds(0,(72*$n),$(if ($Items.Count -gt 5) {636} else {660}),68)
        $tile.BackColor = [JournalUI.PaintKit]::Panel
        $panel.Controls.Add($tile)
        $option = [JournalUI.Option]::new()
        $option.Tag = $candidate
        $option.SetBounds(12,4,($tile.Width-24),32)
        $option.Font = $buttonFont
        if ($Suggestions) {
            $label = if ($candidate.Kind -eq 'prefix') { '파일명 시작' } else { '확장자 일치' }
            $option.Text = "$label    $($candidate.Value)     →     $($candidate.Dest)"
            $detail = $candidate.Reason
        } else {
            $option.Text = "$($candidate.Name)     ·     규칙 $($candidate.Profile.Rules.Count)개"
            $detail = $candidate.Description
        }
        $option.AccessibleDescription = $detail
        $tile.Controls.Add($option)
        $info = New-Caption $detail 36 34 ($tile.Width-48) 26 $pick.Font $soft -Parent $tile
        $info.Cursor = 'Hand'
        $info.Tag = $option
        $info.Add_Click({ $this.Tag.Checked = !$this.Tag.Checked })
        $option.Add_CheckedChanged({
            if (!$Suggestions -and $this.Checked) {
                foreach ($other in $options) { if ($other -ne $this) { $other.Checked = $false } }
            }
            $this.Parent.BackColor = if ($this.Checked) { [JournalUI.PaintKit]::Hex('#423455') } else { [JournalUI.PaintKit]::Panel }
            $this.Invalidate()
            $checked = @($options | Where-Object { $_.Checked }).Count
            $confirm.Enabled = $checked -gt 0
            if ($Suggestions) { $confirm.Text = "$checked" + '개 규칙 추가' }
        })
        $option
    })
    try {
        if ($pick.ShowDialog($Owner) -eq 'OK') {
            foreach ($option in $options) { if ($option.Checked) { $option.Tag } }
        }
    } finally { $pick.Dispose(); $heading.Dispose() }
}

function Show-ProfileDialog($Profile) {
    $editor = [Windows.Forms.Form]::new()
    $editor.Text = '폴더별 정리 설정'
    $editor.StartPosition = 'CenterParent'
    $editor.FormBorderStyle = 'FixedDialog'
    $editor.ClientSize = [Drawing.Size]::new(776,610)
    $editor.MaximizeBox = $editor.MinimizeBox = $editor.ShowInTaskbar = $false
    $editor.Font = $Form.Font
    $editor.BackColor = [JournalUI.PaintKit]::Bg
    $editor.ForeColor = [JournalUI.PaintKit]::Ink
    $editor.Add_HandleCreated({
        $dark = 1
        [void][JournalUI.PaintKit]::DwmSetWindowAttribute($editor.Handle,20,[ref]$dark,4)
    })
    $titleFont = New-JournalFont 24 Bold
    function Add-ProfileLabel($Text,$Y,$Width,$Font,$Color) {
        $label = [Windows.Forms.Label]::new()
        $label.SetBounds(26,$Y,$Width,30)
        $label.TextAlign = 'MiddleLeft'
        $label.Text = $Text
        $label.Font = $Font
        $label.ForeColor = $Color
        $label.AutoEllipsis = $true
        $label.UseMnemonic = $false
        $editor.Controls.Add($label)
    }
    function New-ProfileButton($Text,$X,$Y,$Width) {
        $button = [JournalUI.Pill]::new()
        $button.SetBounds($X,$Y,$Width,42)
        $button.Text = $Text
        $button.Font = $buttonFont
        $editor.Controls.Add($button)
        return $button
    }
    Add-ProfileLabel '이 폴더의 정리 방식' 22 720 $titleFont $editor.ForeColor
    Add-ProfileLabel $script:Downloads 54 720 $editor.Font $accent
    Add-ProfileLabel '기본 분류' 96 112 $buttonFont $editor.ForeColor
    $modes = @('model','type','month')
    $modeNames = @('AI 모델별','파일 종류별','수정 월별 (yyyy-MM)')
    function Select-ProfileMode($key) {
        foreach ($button in $modeButtons) {
            $button.Primary = $button.Tag -eq $key
            $button.AccessibleDescription = if ($button.Primary) { '선택됨' } else { '' }
        }
    }
    $modeButtons = @(for ($i=0; $i -lt $modes.Count; $i++) {
        $button = New-ProfileButton $modeNames[$i] (138+204*$i) 90 204
        $button.Tag = $modes[$i]
        $button.Add_Click({ Select-ProfileMode $this.Tag })
        $button
    })
    $template = New-ProfileButton '업무별 템플릿' 24 140 158
    $suggest = New-ProfileButton '규칙 추천' 186 140 132
    $import = New-ProfileButton '가져오기' 506 140 120
    $export = New-ProfileButton '내보내기' 630 140 120
    $forget = New-ProfileButton '수정 기록 삭제' 156 546 152
    $forget.Quiet = $true
    $forget.Enabled = [IO.File]::Exists((Get-CorrectionPath $script:Downloads))

    Add-ProfileLabel '우선 규칙' 196 112 $buttonFont $editor.ForeColor
    $add = New-ProfileButton '규칙 추가' 366 190 108
    $up = New-ProfileButton '위로' 478 190 84
    $down = New-ProfileButton '아래로' 566 190 88
    $remove = New-ProfileButton '삭제' 658 190 92
    Add-ProfileLabel '유지 조건이 최우선입니다. 이동 규칙은 위에서 처음 맞는 하나를 적용합니다.' 233 724 $editor.Font $soft
    $grid = [Windows.Forms.DataGridView]::new()
    $grid.SetBounds(28,272,720,194)
    $grid.AccessibleName = '우선 규칙 목록'
    $grid.AllowUserToAddRows = $grid.AllowUserToDeleteRows = $grid.AllowUserToResizeRows = $false
    $grid.MultiSelect = $grid.RowHeadersVisible = $grid.EnableHeadersVisualStyles = $false
    $grid.BorderStyle = 'None'
    $grid.SelectionMode = 'FullRowSelect'
    $grid.EditMode = 'EditOnEnter'
    $grid.BackgroundColor = $grid.DefaultCellStyle.BackColor = [JournalUI.PaintKit]::Panel
    $grid.DefaultCellStyle.ForeColor = $grid.DefaultCellStyle.SelectionForeColor = $editor.ForeColor
    $grid.DefaultCellStyle.SelectionBackColor = [JournalUI.PaintKit]::Hex('#423455')
    $grid.DefaultCellStyle.Padding = [Windows.Forms.Padding]::new(4,0,4,0)
    $grid.GridColor = $grid.ColumnHeadersDefaultCellStyle.BackColor = [JournalUI.PaintKit]::Bar
    $grid.ColumnHeadersDefaultCellStyle.ForeColor = $soft
    $grid.ColumnHeadersHeight = 34
    $grid.RowTemplate.Height = 32
    $grid.AutoSizeColumnsMode = 'Fill'
    $kinds = @('contains','extension','keep','prefix')
    $kindNames = @('파일명 포함','확장자 일치','파일명 포함 시 유지','파일명 시작')
    $choices = [Windows.Forms.DataGridViewComboBoxColumn]::new()
    $choices.Name = 'Kind'
    $choices.HeaderText = '조건'
    $choices.FlatStyle = 'Flat'
    $choices.Items.AddRange([object[]]$kindNames)
    [void]$grid.Columns.Add($choices)
    [void]$grid.Columns.Add('Value','검색어 또는 확장자')
    [void]$grid.Columns.Add('Dest','이동할 하위 폴더')
    foreach ($column in $grid.Columns) { $column.SortMode = 'NotSortable' }
    $grid.Columns[0].FillWeight = 88
    $grid.Columns[2].FillWeight = 123
    $editor.Controls.Add($grid)
    function Update-RuleControls {
        $i = $grid.CurrentCellAddress.Y
        $up.Enabled = $i -gt 0
        $down.Enabled = $i -ge 0 -and $i -lt ($grid.RowCount - 1)
        $remove.Enabled = $i -ge 0
    }
    function Set-RuleDestination($row) {
        $cell = $row.Cells[2]
        $cell.ReadOnly = $row.Cells[0].Value -eq $kindNames[2]
        if ($cell.ReadOnly) {
            $cell.Value = $null
            $cell.Style.NullValue = '이동 안 함'
        }
        if (!$cell.ReadOnly) { $cell.Style.NullValue = '' }
        $cell.Style.BackColor = if ($cell.ReadOnly) { $editor.BackColor } else { $grid.BackgroundColor }
    }
    function Add-RuleRow($kind,$value,$dest) {
        $i = $grid.Rows.Add([object[]]@($kind,$value,$dest))
        Set-RuleDestination $grid.Rows[$i]
    }
    function Move-RuleRow($step) {
        if (!$grid.EndEdit()) { return }
        $i = $grid.CurrentCellAddress.Y
        $j = $i + $step
        if ($i -lt 0 -or $j -lt 0 -or $j -ge $grid.RowCount) { return }
        $row = $grid.Rows[$i]
        $grid.Rows.RemoveAt($i)
        $grid.Rows.Insert($j,$row)
        $grid.CurrentCell = $grid.Rows[$j].Cells[1]
    }
    $grid.Add_CurrentCellDirtyStateChanged({
        if ($grid.IsCurrentCellDirty -and $grid.CurrentCellAddress.X -eq 0) {
            [void]$grid.CommitEdit([Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })
    $grid.Add_CellValueChanged({
        if ($_.ColumnIndex -eq 0 -and $_.RowIndex -ge 0) { Set-RuleDestination $grid.Rows[$_.RowIndex] }
    })
    $grid.Add_SelectionChanged({ Update-RuleControls })
    function Get-EditorProfile {
        if (!$grid.EndEdit()) { throw '편집 중인 규칙을 확인하세요.' }
        $rules = @(foreach ($row in $grid.Rows) {
            $kind = $kinds[[array]::IndexOf($kindNames,$row.Cells[0].Value)]
            [pscustomobject]@{
                Kind = $kind
                Value = ([string]$row.Cells[1].Value).Trim()
                Dest = ([string]$row.Cells[2].Value).Trim()
            }
        })
        $draft = [pscustomobject]@{ Mode=($modeButtons | Where-Object { $_.Primary }).Tag; Rules=$rules }
        if (@($rules | Where-Object { !$_.Value -or ($_.Kind -ne 'keep' -and !$_.Dest) }).Count) {
            throw '비어 있는 규칙을 채우거나 삭제하세요. 유지 규칙은 검색어만 입력합니다.'
        }
        Assert-Profile $draft
        return $draft
    }
    function Add-EditorRules($Rules) {
        foreach ($rule in $Rules) {
            Add-RuleRow $kindNames[[array]::IndexOf($kinds,$rule.Kind.ToLowerInvariant())] $rule.Value $rule.Dest
        }
        Update-RuleControls
    }
    function Set-EditorProfile($Draft) {
        $grid.Rows.Clear()
        Select-ProfileMode $Draft.Mode
        Add-EditorRules $Draft.Rules
    }
    Set-EditorProfile $Profile
    $template.Add_Click({
        $choice = Show-RulePicker $editor @(Get-ProfileTemplates)
        if ($choice) { Set-EditorProfile $choice.Profile }
    })
    $suggest.Add_Click({
        try {
            $draft = Get-EditorProfile
            $block = Get-RootBlock
            if ($block) { throw $block }
            $editor.UseWaitCursor = $true
            $info = @{}
            try { $matchesFound = @(Get-RuleSuggestions $script:Downloads $draft $info) }
            finally { $editor.UseWaitCursor = $false }
            if ($info.Skipped) {
                $reason = "$($info.Skipped) 기존 폴더 분석을 생략했습니다. 수정 기록에서 규칙 $($matchesFound.Count)개를 찾았습니다."
                [void][Windows.Forms.MessageBox]::Show($editor,$reason,'규칙 추천','OK','Information')
                if (!$matchesFound.Count) { return }
            }
            if (!$matchesFound.Count) {
                [void][Windows.Forms.MessageBox]::Show($editor,
                    '새로 추천할 규칙이 없습니다. 한 하위 폴더에만 모인 파일 3개 이상이나 같은 시작 문구로 2회 이상 기록한 수정이 필요합니다.',
                    '규칙 추천','OK','Information')
                return
            }
            $chosen = @(Show-RulePicker $editor $matchesFound -Suggestions)
            if ($chosen.Count) {
                $start = $grid.RowCount
                Add-EditorRules $chosen
                $grid.CurrentCell = $grid.Rows[$start].Cells[1]
            }
        } catch { [void][Windows.Forms.MessageBox]::Show($editor,$_.Exception.Message,'규칙 추천','OK','Warning') }
    })
    $forget.Add_Click({
        $msg = '이 폴더의 추천용 수정 기록을 지금 삭제할까요? 저장된 규칙과 이동 내역은 그대로 남습니다.'
        if ([Windows.Forms.MessageBox]::Show($editor,$msg,'수정 기록 삭제','YesNo','Question','Button2') -ne 'Yes') { return }
        try {
            Clear-CorrectionHints $script:Downloads
            $forget.Enabled = $false
        } catch { [void][Windows.Forms.MessageBox]::Show($editor,$_.Exception.Message,'삭제 실패') }
    })
    $export.Add_Click({
        $fileDialog = [Windows.Forms.SaveFileDialog]::new()
        try {
            $draft = Get-EditorProfile
            $fileDialog.Title = '편집 중인 설정 내보내기'
            $fileDialog.Filter = '정리 규칙 (*.json)|*.json'
            $fileDialog.FileName = '정리 규칙.json'
            $fileDialog.OverwritePrompt = $true
            if ($fileDialog.ShowDialog($editor) -eq 'OK') { Export-RuleProfile $draft $fileDialog.FileName }
        } catch { [void][Windows.Forms.MessageBox]::Show($editor,$_.Exception.Message,'내보내기 실패','OK','Warning') }
        finally { $fileDialog.Dispose() }
    })
    $import.Add_Click({
        $fileDialog = [Windows.Forms.OpenFileDialog]::new()
        try {
            $fileDialog.Title = '정리 규칙 가져오기'
            $fileDialog.Filter = '정리 규칙 (*.json)|*.json'
            if ($fileDialog.ShowDialog($editor) -ne 'OK') { return }
            $draft = Import-RuleProfile $fileDialog.FileName
            $msg = "기본 분류와 규칙 $($draft.Rules.Count)개로 현재 편집 내용을 교체할까요? 설정 저장 전에는 적용되지 않습니다."
            if ([Windows.Forms.MessageBox]::Show($editor,$msg,'규칙 가져오기','YesNo','Question') -eq 'Yes') {
                Set-EditorProfile $draft
            }
        } catch { [void][Windows.Forms.MessageBox]::Show($editor,$_.Exception.Message,'가져오기 실패','OK','Warning') }
        finally { $fileDialog.Dispose() }
    })

    $add.Add_Click({
        Add-RuleRow $kindNames[0] '' ''
        $grid.CurrentCell = $grid.Rows[$grid.RowCount-1].Cells[1]
        [void]$grid.Focus()
    })
    $up.Add_Click({ Move-RuleRow -1 })
    $down.Add_Click({ Move-RuleRow 1 })
    $remove.Add_Click({
        $i = $grid.CurrentCellAddress.Y
        if ($i -ge 0) { $grid.Rows.RemoveAt($i) }
        Update-RuleControls
    })
    Add-ProfileLabel '예시   파일명 포함  ·  영수증  ·  경비\영수증        확장자 일치  ·  pdf  ·  읽을 자료' 473 720 $editor.Font $soft
    Add-ProfileLabel '날짜 폴더와 프로젝트는 보호됩니다. 설정을 저장해도 파일은 이동하지 않습니다.' 506 720 $editor.Font $soft
    $reset = New-ProfileButton '기본값 복원' 22 546 130
    $reset.Quiet = $true
    $reset.Add_Click({ $grid.Rows.Clear(); Select-ProfileMode 'model'; Update-RuleControls })
    $cancel = New-ProfileButton '취소' 522 546 92
    $cancel.DialogResult = 'Cancel'
    $editor.CancelButton = $cancel
    $save = New-ProfileButton '설정 저장' 620 546 132
    $save.Primary = $true
    $save.Add_Click({
        try {
            $editor.Tag = Get-EditorProfile
            $editor.DialogResult = 'OK'
        } catch {
            [void][Windows.Forms.MessageBox]::Show($editor,$_.Exception.Message,'규칙 확인','OK','Warning')
        }
    })
    try {
        if ($editor.ShowDialog($Form) -eq 'OK') { return $editor.Tag }
    } finally {
        $editor.Dispose()
        $titleFont.Dispose()
    }
}


function Show-ProfileSummary {
    $mode = @{model='AI 모델별'; type='파일 종류별'; month='수정 월별'}[$script:Profile.Mode]
    $Subtitle.Text = "$mode    ·    우선 규칙 $($script:Profile.Rules.Count)개    ·    선택 폴더 바로 아래만 정리"
}

function Read-CurrentProfile {
    try {
        $script:Profile = Get-FolderProfile $script:Downloads
        Show-ProfileSummary
    } catch {
        $script:Profile = New-DefaultProfile
        $Subtitle.Text = '설정을 읽지 못했습니다. 정리 설정에서 다시 저장하세요.'
    }
}

$BtnProfile.Add_Click({
    $result = Show-ProfileDialog $script:Profile
    if ($result) {
        try {
            Save-FolderProfile $script:Downloads $result
            $script:Profile = $result
            Show-ProfileSummary
            Clear-Preview
            $Summary.Text = '정리 방식이 변경되었습니다. 다시 스캔하세요.'
            $Status.Text = '이 폴더에만 적용하는 규칙을 저장했습니다.'
        } catch {
            [void][Windows.Forms.MessageBox]::Show($Form,$_.Exception.Message,'설정 저장 실패')
        }
    }
})



function Set-TargetFolder($Path) {
    if ($script:Busy -or -not $Path -or -not (Test-Path -LiteralPath $Path)) { return }
    $full = (Get-Item -LiteralPath $Path).FullName
    $root = [System.IO.Path]::GetPathRoot($full)
    if ($full -eq $root -or $full -eq $env:SystemRoot) {
        [void][System.Windows.Forms.MessageBox]::Show('드라이브 전체나 Windows 폴더는 정리 대상으로 고를 수 없어요.', '다운로드 정리')
        return
    }
    $script:Downloads = $full.TrimEnd('\')
    $PathLabel.Text = $script:Downloads
    $IncludeSkills.Checked = $false
    Read-CurrentProfile
    Save-Settings
    Clear-Preview
    $BtnRun.Text = '선택 항목 이동'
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
    try { Read-Plan } catch {
        Clear-Preview
        if ($NoShow) { throw }
        $Summary.Text = '스캔을 완료하지 못했습니다.'
        $Status.Text = $_.Exception.Message
        $Empty.Text = '정리 설정과 폴더 접근 권한을 확인하세요.'
    } finally {
        $Progress.Value = 0
        Set-Busy $false
    }
}

function Read-Plan {
    Clear-Preview
    $script:AlreadyOk = $script:Protected = 0
    $script:Profile = Get-FolderProfile $script:Downloads
    Show-ProfileSummary
    $block = Get-RootBlock
    if ($block) {
        $Summary.Text = '이 폴더는 보호됩니다'
        $Empty.Text = $block
        $Status.Text = '기존 폴더 구조는 바뀌지 않습니다. 정리할 파일이 따로 있는 폴더를 선택하세요.'
        return
    }
    $items = @(Get-ChildItem -LiteralPath $script:Downloads -ErrorAction Stop)
    $planList = [Collections.Generic.List[object]]::new()
    $cache = @{}
    $newCache = @{}
    $routeChecks = @{}
    # Cache only automatic classifications. Folder protection and rules are always re-evaluated.
    $cachePath = Join-Path $script:SettingsDir 'scan-cache.json'
    try {
        if ($script:Profile.Mode -eq 'model' -and [IO.File]::Exists($cachePath)) {
            $savedCache = [IO.File]::ReadAllText($cachePath) | ConvertFrom-Json -ErrorAction Stop
            if ($savedCache.Version -eq '6') {
                foreach ($prop in $savedCache.Entries.PSObject.Properties) { $cache[$prop.Name] = $prop.Value }
            }
        }
    } catch { $cache = @{} }
    $Progress.Maximum = [Math]::Max(1,$items.Count)
    $index = 0
    foreach ($f in $items) {
        $index++
        if ($index % 20 -eq 1) {
            $Progress.Value = $index
            $Summary.Text = "스캔 중   $index / $($items.Count)"
            [System.Windows.Forms.Application]::DoEvents()
        }
        $folder = $f.PSIsContainer
        $size = $null
        if ($folder) {
            if (!$IncludeSkills.Checked -or !(Test-SkillBundle $f)) { $script:Protected++; continue }
            $f.Refresh()
            $d = @{ Dest = '06_스킬-지침'; Basis = '확인 필요 · 스킬 폴더 전체' }
            $dest = Get-RelativeDestination $d.Dest $script:Downloads
            if (!$dest) { $script:AlreadyOk++; continue }
            if (Test-Path -LiteralPath ([IO.Path]::Combine($script:Downloads,$dest,$f.Name))) {
                $script:Protected++; continue
            }
        } else {
            if (!(Test-LooseFile $f)) { $script:Protected++; continue }
            $size = $f.Length
            $d = Get-UserRoute $f $script:Profile
            if ($d.Keep) { $script:Protected++; continue }
            if (!$d) {
                $key = "$($f.FullName)|$size|$($f.LastWriteTimeUtc.Ticks)"
                $d = $cache[$key]
                if (!$d -or !$d.Dest -or !$d.Basis) { $d = Get-Destination $f }
                $newCache[$key] = @{ Dest=$d.Dest; Basis=$d.Basis }
            }
            $dest = if ($d.Basis -like '내 규칙*') { $d.Dest } else { Get-RelativeDestination $d.Dest $script:Downloads }
            if (!$dest) { $script:AlreadyOk++; continue }
        }
        $routeMode = if ($d.Basis -eq '수정 월') { $script:Profile.Mode } else { 'manual' }
        $checkKey = "$routeMode|$dest"
        if (!$routeChecks.ContainsKey($checkKey)) { $routeChecks[$checkKey] = Test-RouteFolder $dest $routeMode }
        if (!$routeChecks[$checkKey]) { $script:Protected++; continue }
        $planList.Add([pscustomobject]@{
            File=$f; IsFolder=$folder; Root=$script:Downloads; Dest=$dest; Current=''; Basis=$d.Basis
            SnapshotTicks=$f.LastWriteTimeUtc.Ticks; SnapshotSize=$size
            Unknown=($folder -or $d.Basis -eq '미상' -or $d.Basis -like '확인 필요*')
        })
    }
    $script:Batch = $true
    $List.BeginUpdate()
    try {
        foreach ($entry in ($planList | Sort-Object Unknown,Dest)) {
            $item = [Windows.Forms.ListViewItem]::new($entry.File.Name)
            $item.Tag = $entry
            $item.ToolTipText = $entry.File.FullName
            [void]$item.SubItems.Add($entry.File.LastWriteTime.ToString('yyyy-MM-dd'))
            [void]$item.SubItems.Add($entry.Dest)
            [void]$item.SubItems.Add($entry.Basis)
            $displaySize = if ($entry.IsFolder) { '폴더 전체' } else { Format-Size $entry.File.Length }
            [void]$item.SubItems.Add($displaySize)
            $item.Checked = !$entry.Unknown
            if ($entry.Unknown) {
                $script:Reviews.Add($item)
                if ($entry.Basis -eq '미상') { $item.SubItems[3].Text = '확인 필요 · 미상' }
            }
            [void]$List.Items.Add($item)
        }
    } finally {
        $List.EndUpdate()
        Resize-Columns
        $script:Batch = $false
    }
    Update-Selection
    if ($newCache.Count) {
        try {
            [void][IO.Directory]::CreateDirectory($script:SettingsDir)
            @{ Version = '6'; Entries = $newCache } | ConvertTo-Json -Depth 4 |
                Set-Content -LiteralPath $cachePath -Encoding UTF8 -ErrorAction Stop
        } catch { }
    }
    $Empty.Text = '이동할 항목이 없습니다. 기존 폴더와 보호된 항목은 그대로 유지합니다.'
    $Status.Text = '파일 한 줄을 선택하고 「위치 변경」 또는 F2를 누르세요. 주황색 항목은 검토 후 직접 체크하세요.'
}



$BtnScan.Add_Click({ Invoke-Scan })
$IncludeSkills.Add_CheckedChanged({
    Clear-Preview
    $BtnRun.Enabled = $false
    $BtnRun.Text = '선택 항목 이동'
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
    $folderCount = @($targets | Where-Object { $_.IsFolder }).Count
    $msg = "선택한 항목 $($targets.Count)개를 이동할까요?"
    if ($folderCount) { $msg += "`r`n스킬 폴더 $($folderCount)개는 내부 파일까지 함께 이동합니다. 같은 이름의 폴더는 건너뜁니다." }
    if ($reviewCount) { $msg += "`r`n검토 항목 $($reviewCount)개가 포함되어 있습니다." }
    $answer = [System.Windows.Forms.MessageBox]::Show($msg, '정리 실행', 'YesNo', 'Question')
    if ($answer -ne 'Yes') { return }

    Set-Busy $true
    try { Move-Plan $targets } finally { Set-Busy $false }
    Invoke-Scan
    $Status.Text = $script:MoveStatus
    [void][System.Windows.Forms.MessageBox]::Show($script:MoveStatus, '다운로드 정리')
})

function Move-Plan($targets) {
    $moved = 0; $skipped = 0; $i = 0
    $Progress.Maximum = $targets.Count
    $journal = $null
    try {
        $logDir = Join-Path $script:Downloads '00_정리로그'
        $logPath = Join-Path $logDir ("정리내역-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss-fff'))
        if (!(Test-SafePath $logPath)) { throw '정리 로그 경로를 확인하세요.' }

        foreach ($t in $targets) {
            $i++
            $Progress.Value = $i
            [System.Windows.Forms.Application]::DoEvents()
            try {
                $src = $t.File.FullName
                if (!(Test-SafePath $src) -or !(Test-AllowedSource $t)) { throw '보호된 항목' }
                $now = Get-Item -LiteralPath $src -ErrorAction Stop
                $ticks = if ($null -ne $t.SnapshotTicks) { $t.SnapshotTicks } else { $t.File.LastWriteTimeUtc.Ticks }
                $size = if ($null -ne $t.SnapshotSize) { $t.SnapshotSize } elseif (!$t.IsFolder) { $t.File.Length }
                if ($now.PSIsContainer -ne [bool]$t.IsFolder -or
                    $now.LastWriteTimeUtc.Ticks -ne $ticks -or
                    (!$t.IsFolder -and $now.Length -ne $size)) { throw '미리보기 이후 변경됨' }

                $dir = [IO.Path]::GetFullPath([IO.Path]::Combine($script:Downloads,$t.Dest))
                $dest = [IO.Path]::Combine($dir,$now.Name)
                if (!(Test-SafePath $dest) -or $dest -eq $src -or
                    $dest.StartsWith(($src + '\'),[StringComparison]::OrdinalIgnoreCase)) { throw '잘못된 경로' }
                $n = 1
                while (Test-Path -LiteralPath $dest -ErrorAction Stop) {
                    if ($t.IsFolder) { throw '같은 이름의 폴더는 합치지 않습니다.' }
                    $dest = [IO.Path]::Combine($dir,("{0} ({1}){2}" -f $now.BaseName,$n,$now.Extension))
                    if (!(Test-SafePath $dest)) { throw '보호된 경로' }
                    $n++
                }
            } catch { $skipped++; continue }

            # 먼저 기록을 디스크에 저장합니다. 이동에 실패하면 그 행만 취소합니다.
            if (!$journal) {
                if (!(Test-SafePath $logPath)) { throw '로그 경로 변경' }
                [void][IO.Directory]::CreateDirectory($logDir)
                $journal = [IO.File]::Open($logPath,'CreateNew','Write','None')
            }
            $offset = $journal.Position
            $row = [PSCustomObject]@{
                원래위치 = $src; 이동위치 = $dest; 분류 = $t.Dest
                유형 = if ($t.IsFolder) { '폴더' } else { '파일' }
                수정시각 = $now.LastWriteTimeUtc.Ticks
                크기 = if (!$t.IsFolder) { $now.Length }
            }
            $csv = @($row | ConvertTo-Csv -NoTypeInformation)
            $line = if ($offset -eq 0) { [char]0xFEFF + ($csv -join [Environment]::NewLine) } else { $csv[-1] }
            $bytes = [Text.Encoding]::UTF8.GetBytes($line + [Environment]::NewLine)
            $journal.Write($bytes,0,$bytes.Length)
            $journal.Flush($true)
            try {
                if (!(Test-SafePath $src) -or !(Test-SafePath $dest)) { throw '경로 변경' }
                [void][IO.Directory]::CreateDirectory($dir)
                if ($t.IsFolder) { [IO.Directory]::Move($src,$dest) }
                else { [IO.File]::Move($src,$dest) }
                $moved++
            } catch {
                $journal.SetLength($offset)
                $journal.Position = $offset
                $journal.Flush($true)
                $skipped++
            }
        }
        $script:MoveStatus = "$($moved)개 이동, $($skipped)개 건너뜀"
    } catch {
        $script:MoveStatus = "$($moved)개 이동 후 중단했습니다. 정리 로그 경로와 쓰기 권한을 확인하세요."
    } finally {
        if ($journal) { $journal.Dispose() }
    }
}

$BtnUndo.Add_Click({
    $logDir = Join-Path $script:Downloads '00_정리로그'
    try {
        if (!(Test-SafePath $logDir)) { throw '안전하지 않은 경로' }
        $latest = Get-ChildItem -LiteralPath $logDir -File -Filter '정리내역-*.csv' -ErrorAction SilentlyContinue |
            Where-Object { $_.Length -gt 0 -and (Test-SafePath $_.FullName) } |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if (!$latest) { throw '내역 없음' }
        $rows = @(Import-Csv -LiteralPath $latest.FullName -Encoding UTF8 -ErrorAction Stop)
        if (!$rows.Count) { throw '빈 내역' }
    } catch {
        [void][System.Windows.Forms.MessageBox]::Show('읽을 수 있는 정리 내역이 없습니다.', '다운로드 정리')
        return
    }
    $msg = "마지막 정리($($latest.Name))의 항목 $($rows.Count)개를 원래 자리로 되돌릴까요?"
    $answer = [System.Windows.Forms.MessageBox]::Show($msg, '되돌리기', 'YesNo', 'Question')
    if ($answer -ne 'Yes') { return }
    Set-Busy $true
    try { $result = Restore-Plan $rows } finally { Set-Busy $false }
    Invoke-Scan
    $Status.Text = $result
})

function Restore-Plan($rows) {
    $back = 0; $skip = 0
    foreach ($row in $rows) {
        try {
            $src = $row.이동위치
            $dest = $row.원래위치
            if (!$src -or !$dest -or $src -eq $script:Downloads -or $dest -eq $script:Downloads -or !(Test-SafePath $src) -or !(Test-SafePath $dest) -or
                (Test-Path -LiteralPath $dest -ErrorAction Stop)) { throw '원위치 복구 불가' }
            $now = Get-Item -LiteralPath $src -ErrorAction Stop
            $folder = $row.유형 -eq '폴더'
            # 이전 버전에는 파일의 이동 경로만 저장되어 있습니다.
            if ($folder -and (!(Test-SkillBundle $now) -or $now.Parent.Name -ne '06_스킬-지침' -or
                [IO.Path]::GetDirectoryName($dest) -ne $script:Downloads -or [IO.Path]::GetFileName($dest) -ne $now.Name)) {
                throw '스킬 폴더의 위치나 구성이 변경되었습니다.'
            }
            if ($now.PSIsContainer -ne $folder -or
                ($row.수정시각 -and $row.수정시각 -ne [string]$now.LastWriteTimeUtc.Ticks) -or
                (!$folder -and $row.크기 -and $row.크기 -ne [string]$now.Length)) { throw '유형 또는 내용 변경' }
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($dest))
            if ($folder) { [IO.Directory]::Move($src,$dest) }
            else { [IO.File]::Move($src,$dest) }
            $back++
        } catch { $skip++ }
    }
    return "되돌리기 완료 · $($back)개 복귀, $($skip)개 건너뜀"
}

$BtnRun.Enabled = $false
if ($NoShow) { $script:Profile = New-DefaultProfile; Show-ProfileSummary }
else { Read-CurrentProfile }
Update-Actions
if (!$NoShow) { [void]$Form.ShowDialog() }
