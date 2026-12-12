# 다운로드 정리 - 이미지/영상/오디오를 모델 종류별로 세분화
# 삭제 없음 / 미리보기 후 실행 / 이동 내역 CSV 기록 / 마지막 정리 되돌리기 지원

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
trap {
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
    @{ Name = '캡처-사진';            Pattern = '(?i)screenshot|screen[\s_-]?shot|스크린샷|캡처|capture|kakaotalk|^img_|^dsc|^pxl_|사진' }
    @{ Name = 'Nano Banana';          Pattern = '(?i)nano[\s_-]?banana|nanobanana|\bnb3\b|gemini.*(image|img)' }
    @{ Name = 'Midjourney';           Pattern = '(?i)midjourney|\bmj\b|mj[-_]|--v[0-9]' }
    @{ Name = 'FLUX';                 Pattern = '(?i)flux' }
    @{ Name = 'Ideogram';             Pattern = '(?i)ideogram' }
    @{ Name = 'DALL-E-ChatGPT';       Pattern = '(?i)dall|chatgpt|openai|gpt[\s_-]?image|gpt-4o.*image' }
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
    @{ Name = 'DALL-E-ChatGPT';       Pattern = '(?i)dall|chatgpt|openai' }
    @{ Name = 'Imagen';               Pattern = '(?i)imagen' }
    @{ Name = 'Seedream';             Pattern = '(?i)seedream' }
    @{ Name = 'Qwen';                 Pattern = '(?i)qwen' }
    @{ Name = 'Firefly';              Pattern = '(?i)firefly' }
    @{ Name = 'Krea';                 Pattern = '(?i)krea' }
)

$AudioModels = @(
    @{ Name = 'Suno';                 Pattern = '(?i)suno' }
    @{ Name = 'Udio';                 Pattern = '(?i)udio' }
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

function Get-PngChunkText($Bytes) {
    # PNG tEXt/zTXt/iTXt 청크(생성 정보, 워크플로)를 직접 파싱
    $out = @()
    try {
        if ($Bytes.Length -lt 8) { return '' }
        $offset = 8
        while ($offset + 12 -le $Bytes.Length) {
            $lenBytes = [byte[]]$Bytes[$offset..($offset + 3)]
            [Array]::Reverse($lenBytes)
            $len = [BitConverter]::ToUInt32($lenBytes, 0)
            if ($len -gt 67108864) { break }
            $type = [System.Text.Encoding]::ASCII.GetString($Bytes, $offset + 4, 4)
            $dataStart = $offset + 8
            if ($dataStart + $len -gt $Bytes.Length) { break }
            if ($type -eq 'tEXt' -or $type -eq 'iTXt') {
                $out += [System.Text.Encoding]::UTF8.GetString($Bytes, $dataStart, $len)
            } elseif ($type -eq 'zTXt') {
                $nullAt = [Array]::IndexOf($Bytes, [byte]0, $dataStart, $len)
                if ($nullAt -ge 0) {
                    $compStart = $nullAt + 4  # 널 + 압축방식 1바이트 + zlib 헤더 2바이트
                    $compLen = $dataStart + $len - $compStart
                    if ($compLen -gt 0) {
                        try {
                            $ms = New-Object System.IO.MemoryStream($Bytes, $compStart, $compLen)
                            $deflate = New-Object System.IO.Compression.DeflateStream(
                                $ms, [System.IO.Compression.CompressionMode]::Decompress)
                            $reader = New-Object System.IO.StreamReader($deflate)
                            $out += $reader.ReadToEnd()
                            $reader.Dispose()
                        } catch { }
                    }
                }
            }
            if ($type -eq 'IEND') { break }
            $offset = $dataStart + $len + 4
        }
    } catch { }
    return ($out -join "`n")
}

function Get-MetadataText($File, $Full = $false) {
    # 메타데이터 엔진: C2PA(Content Credentials), EXIF/XMP, PNG 생성 정보,
    # MP4/MOV 태그, ID3/WAV/FLAC 코멘트에서 문자열을 추출한다.
    # 이미지는 전체(40MB 이하), 영상/오디오는 앞/뒤 8MB를 읽는다.
    try {
        $ext = $File.Extension.ToLowerInvariant()
        $isImage = $ImageExt -contains $ext
        $stream = [System.IO.File]::OpenRead($File.FullName)
        try {
            if ($Full -and $stream.Length -le 41943040) {
                $bytes = New-Object byte[] ([int]$stream.Length)
                [void]$stream.Read($bytes, 0, $bytes.Length)
            } else {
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
            }
        } finally { $stream.Dispose() }
        $ascii = [System.Text.Encoding]::ASCII.GetString($bytes)
        $strings = [regex]::Matches($ascii, '[ -~]{4,}') | ForEach-Object { $_.Value }
        $text = ($strings -join "`n")
        if ($AudioExt -contains $ext) {
            $utf16 = [System.Text.Encoding]::Unicode.GetString($bytes)
            $strings16 = [regex]::Matches($utf16, '[ -~가-힣]{4,}') | ForEach-Object { $_.Value }
            $text = $text + "`n" + ($strings16 -join "`n")
        }
        if ($ext -eq '.png') { $text = $text + "`n" + (Get-PngChunkText $bytes) }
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
    @{ Name = 'Grok';           Pattern = '(?i)grok[\s_-]?(ai|image|video)|xai' }
    @{ Name = 'Krea';           Pattern = '(?i)krea[\s_-]?ai' }
    @{ Name = 'Suno';           Pattern = '(?i)suno[\s_-]?(ai|music)' }
    @{ Name = 'Udio';           Pattern = '(?i)udio' }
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

$ModelKeywords = @('banana','midjourney','flux','ideogram','dall','openai','imagen','seed','qwen','comfy','firefly','kling','runway','wan','veo','sora','hailuo','minimax','pika','luma','vidu','pixverse','higgsfield','skyreels','framepack','dreamina','magi','vega','grok','krea','suno','udio','eleven','fish','lyria','mureka','leonardo','recraft','gemini','bing','meta','hidream','chroma','kolors','hunyuan','cosmos','kandinsky','animatediff','topaz','freepik','magnific','canva','ltx','cogvideo','mochi','agnes','pixart','yue','songgen','xtts','cosyvoice','audioldm','riffusion','musicgen','chatgpt','jimeng','kuaishou','alibaba','adobe','google','microsoft')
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
    # 빠른 구간에서 못 찾은 이미지만 전체를 한 번 더 읽는다
    $ext = $File.Extension.ToLowerInvariant()
    if (($ImageExt -contains $ext) -and $File.Length -gt 4194304 -and $File.Length -le 41943040) {
        $result = Get-MetadataModelFromText $File $Rules (Get-MetadataText $File $true)
        if ($result) { return $result }
    }
    # ExifTool이 설치돼 있으면 미상 파일에만 정식 파서로 한 번 더 확인
    if ($script:ExifTool) {
        try {
            $json = & $script:ExifTool -json -s -Software -CreatorTool -Credit -Artist -Copyright -Encoder -Model -Comment -Description -- $File.FullName 2>$null
            if ($json) {
                $found = Find-ModelInStrongText ($json -join "`n")
                if ($found) { return @{ Model = $found; Source = 'ExifTool' } }
            }
        } catch { }
    }
    return $null
}

function Get-FileNameModelToken($File) {
    # 규칙에 없는 새 모델만: "..._모델명-버전_..." 에서 추출.
    # UUID/해시 조각(a05c54db-da14 같은 것)은 모델명으로 취급하지 않는다.
    if ($File.BaseName -match '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-') { return '' }
    $stop = @('video','image','img','photo','final','copy','download','sec','second','seconds','clip','output','result','test','new','edit','version','ver','draft','render','export','file','part','scene','shot','take','frame','upscale','picture','movie','audio','music','song')
    $m = [regex]::Match($File.BaseName, '(?i)(?:^|_)([a-z]{2,}(?:-[a-z]{2,}){0,2})-(\d+(?:\.\d+)?)(?=[-_\s]|$)')
    if (-not $m.Success) { return '' }
    $parts = $m.Groups[1].Value.ToLowerInvariant() -split '-'
    foreach ($part in $parts) {
        if ($stop -contains $part) { return '' }
        if ($part -notmatch '[aeiouy]') { return '' }          # 모음 없는 조각은 해시로 본다
        if ($part.Length -ge 7 -and $part -match '^[a-f]+$') { return '' }  # 16진수 조각
    }
    $acronyms = @{ 'magi'='MAGI'; 'ltx'='LTX'; 'wan'='Wan'; 'veo'='Veo'; 'sora'='Sora'; 'mj'='MJ'; 'sd'='SD'; 'ai'='AI' }
    $titled = foreach ($part in $parts) {
        if ($acronyms.ContainsKey($part)) { $acronyms[$part] }
        else { $part.Substring(0,1).ToUpperInvariant() + $part.Substring(1) }
    }
    return ($titled -join ' ')
}

function Get-ModelName($File, $Rules) {
    foreach ($rule in $Rules) {
        if ($File.Name -match $rule.Pattern) { return $rule.Name }
    }
    return ''
}

function Get-Destination($File, $Current = '') {
    $ext = $File.Extension.ToLowerInvariant()
    $media = $null
    if ($ImageExt -contains $ext) { $media = @{ Folder = '01_이미지'; Rules = $ImageModels } }
    elseif ($VideoExt -contains $ext) { $media = @{ Folder = '02_영상'; Rules = $VideoModels } }
    elseif ($AudioExt -contains $ext) { $media = @{ Folder = '03_오디오'; Rules = $AudioModels } }

    if ($media) {
        $model = Get-ModelName $File $media.Rules
        if ($model) { return @{ Dest = "$($media.Folder)\$model"; Basis = '파일명' } }
        # 이미 모델 폴더에 들어가 있으면 메타데이터를 다시 읽지 않고 기존 분류 유지
        if ($Current -like "$($media.Folder)\*") {
            $leaf = ($Current -split '\\')[-1]
            if ($leaf -notmatch '\d' -and $leaf -ne '99_모델미상') {
                return @{ Dest = $Current; Basis = '기존 분류 유지' }
            }
        }
        $metaResult = Get-MetadataModel $File $media.Rules
        if ($metaResult) {
            # 파일명 판별 폴더명과 통일해 같은 모델이 두 폴더로 갈라지지 않게 한다
            $metaModel = $metaResult.Model
            if ($media.Folder -eq '01_이미지' -and $metaModel -eq 'Qwen') { $metaModel = 'Qwen Image' }
            if ($media.Folder -eq '02_영상' -and $metaModel -eq 'FLUX') { $metaModel = 'FLUX Video' }
            if ($media.Folder -eq '02_영상' -and $metaModel -eq 'Midjourney') { $metaModel = 'Midjourney Video' }
            return @{ Dest = "$($media.Folder)\$metaModel"; Basis = "메타데이터($($metaResult.Source))" }
        }
        $model = Get-FileNameModelToken $File
        if ($model) { return @{ Dest = "$($media.Folder)\$model"; Basis = '파일명 패턴' } }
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
$Form = New-Object System.Windows.Forms.Form
$script:Version = '1.0.0'
$Form.Text = "다운로드 정리 v$script:Version"
$Form.Size = New-Object System.Drawing.Size(1020, 700)
$Form.StartPosition = 'CenterScreen'
$Form.BackColor = [System.Drawing.Color]::FromArgb(17, 24, 39)
$Form.ForeColor = [System.Drawing.Color]::White
$Form.Font = New-Object System.Drawing.Font('Malgun Gothic', 10)
$Form.MinimumSize = New-Object System.Drawing.Size(860, 560)

$Title = New-Object System.Windows.Forms.Label
$Title.Text = '다운로드 정리'
$Title.Font = New-Object System.Drawing.Font('Malgun Gothic', 22, [System.Drawing.FontStyle]::Bold)
$Title.Location = New-Object System.Drawing.Point(28, 20)
$Title.AutoSize = $true
$Form.Controls.Add($Title)

$Subtitle = New-Object System.Windows.Forms.Label
$Subtitle.Text = '이미지 · 영상 · 오디오는 모델 종류별로, 나머지는 용도별로 나눠요'
$Subtitle.ForeColor = [System.Drawing.Color]::FromArgb(156, 163, 175)
$Subtitle.Location = New-Object System.Drawing.Point(30, 62)
$Subtitle.AutoSize = $true
$Form.Controls.Add($Subtitle)

$PathLabel = New-Object System.Windows.Forms.Label
$PathLabel.Text = $script:Downloads
$PathLabel.ForeColor = [System.Drawing.Color]::FromArgb(129, 140, 248)
$PathLabel.Location = New-Object System.Drawing.Point(30, 90)
$PathLabel.Size = New-Object System.Drawing.Size(650, 22)
$PathLabel.AutoEllipsis = $true
$Form.Controls.Add($PathLabel)

$Summary = New-Object System.Windows.Forms.Label
$Summary.Text = '폴더를 확인하고 스캔 시작을 눌러주세요'
$Summary.Font = New-Object System.Drawing.Font('Malgun Gothic', 11, [System.Drawing.FontStyle]::Bold)
$Summary.Location = New-Object System.Drawing.Point(30, 118)
$Summary.AutoSize = $true
$Form.Controls.Add($Summary)

$List = New-Object System.Windows.Forms.ListView
$List.View = 'Details'
$List.FullRowSelect = $true
$List.Location = New-Object System.Drawing.Point(28, 152)
$List.Size = New-Object System.Drawing.Size(948, 380)
$List.Anchor = 'Top,Bottom,Left,Right'
$List.BackColor = [System.Drawing.Color]::FromArgb(31, 41, 55)
$List.ForeColor = [System.Drawing.Color]::White
$List.BorderStyle = 'None'
[void]$List.Columns.Add('분류 폴더', 300)
[void]$List.Columns.Add('파일', 80)
[void]$List.Columns.Add('용량', 110)
[void]$List.Columns.Add('판별 근거', 120)
[void]$List.Columns.Add('예시 파일', 330)
$Form.Controls.Add($List)

$IncludeUnknown = New-Object System.Windows.Forms.CheckBox
$IncludeUnknown.Text = '모델미상 파일도 99_모델미상 폴더로 이동'
$IncludeUnknown.Checked = $true
$IncludeUnknown.Location = New-Object System.Drawing.Point(30, 534)
$IncludeUnknown.AutoSize = $true
$IncludeUnknown.Anchor = 'Bottom,Left'
$Form.Controls.Add($IncludeUnknown)

$IncludeOrganized = New-Object System.Windows.Forms.CheckBox
$IncludeOrganized.Text = '하위 폴더까지 전부 다시 스캔해서 재정렬'
$IncludeOrganized.Checked = $true
$IncludeOrganized.Location = New-Object System.Drawing.Point(30, 558)
$IncludeOrganized.AutoSize = $true
$IncludeOrganized.Anchor = 'Bottom,Left'
$Form.Controls.Add($IncludeOrganized)

$Status = New-Object System.Windows.Forms.Label
$Status.Text = '켜자마자 스캔하지 않아요. 준비되면 스캔 시작을 눌러주세요.'
$Status.ForeColor = [System.Drawing.Color]::FromArgb(156, 163, 175)
$Status.Location = New-Object System.Drawing.Point(30, 586)
$Status.AutoSize = $true
$Status.Anchor = 'Bottom,Left'
$Form.Controls.Add($Status)

$Progress = New-Object System.Windows.Forms.ProgressBar
$Progress.Location = New-Object System.Drawing.Point(30, 612)
$Progress.Size = New-Object System.Drawing.Size(560, 14)
$Progress.Anchor = 'Bottom,Left'
$Form.Controls.Add($Progress)

function New-Button($Text, $X, $Width, $BackColor) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, 540)
    $b.Size = New-Object System.Drawing.Size($Width, 44)
    $b.Anchor = 'Bottom,Right'
    $b.FlatStyle = 'Flat'
    $b.FlatAppearance.BorderSize = 0
    $b.BackColor = $BackColor
    $b.ForeColor = [System.Drawing.Color]::White
    $b.Font = New-Object System.Drawing.Font('Malgun Gothic', 10, [System.Drawing.FontStyle]::Bold)
    $b.Cursor = 'Hand'
    $Form.Controls.Add($b)
    return $b
}

$BtnUndo   = New-Button '되돌리기' 470 110 ([System.Drawing.Color]::FromArgb(75, 85, 99))
$BtnOpen   = New-Button '폴더 열기' 590 110 ([System.Drawing.Color]::FromArgb(75, 85, 99))
$BtnScan   = New-Button '스캔 시작' 710 110 ([System.Drawing.Color]::FromArgb(75, 85, 99))
$BtnRun    = New-Button '정리 실행' 830 146 ([System.Drawing.Color]::FromArgb(99, 102, 241))

function New-TopButton($Text, $X, $Width) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, 82)
    $b.Size = New-Object System.Drawing.Size($Width, 36)
    $b.Anchor = 'Top,Right'
    $b.FlatStyle = 'Flat'
    $b.FlatAppearance.BorderSize = 0
    $b.BackColor = [System.Drawing.Color]::FromArgb(55, 65, 81)
    $b.ForeColor = [System.Drawing.Color]::White
    $b.Font = New-Object System.Drawing.Font('Malgun Gothic', 9, [System.Drawing.FontStyle]::Bold)
    $b.Cursor = 'Hand'
    $Form.Controls.Add($b)
    return $b
}
$BtnFolder = New-TopButton '폴더 선택' 696 120
$BtnDefaultFolder = New-TopButton '다운로드로 초기화' 826 150

function Set-TargetFolder($Path) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return }
    $full = (Get-Item -LiteralPath $Path).FullName
    $root = [System.IO.Path]::GetPathRoot($full)
    if ($full -eq $root -or $full -eq $env:SystemRoot) {
        [void][System.Windows.Forms.MessageBox]::Show('드라이브 전체나 Windows 폴더는 정리 대상으로 고를 수 없어요.', '다운로드 정리')
        return
    }
    $script:Downloads = $full
    $PathLabel.Text = $full
    Save-Settings
    $List.Items.Clear()
    $script:Plan = @()
    $BtnRun.Enabled = $false
    $Summary.Text = '폴더를 바꿨어요. 스캔 시작을 눌러주세요'
    $Status.Text = '아직 스캔하지 않았어요.'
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
foreach ($control in @($Form, $List)) {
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

$script:Plan = @()

function Invoke-Scan {
    $BtnRun.Enabled = $false
    $BtnScan.Enabled = $false
    $List.Items.Clear()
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
            if ($savedCache.Version -eq '3') {
                foreach ($prop in $savedCache.Entries.PSObject.Properties) {
                    $cache[$prop.Name] = @{ Dest = $prop.Value.Dest; Basis = $prop.Value.Basis }
                }
            }
        }
    } catch { $cache = @{} }
    $newCache = @{}
    foreach ($f in $files) {
        $index++
        if ($index % 200 -eq 0) {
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
            $d = Get-Destination $f $current
        }
        $newCache[$cacheKey] = $d
        if ($current -eq $d.Dest) {
            $script:AlreadyOk++
        } elseif (($d.Dest -match '모델미상$' -or $d.Dest -eq '99_기타') -and $current -and
                  ($current -notmatch '모델미상$') -and ((($current -split '\\')[-1]) -notmatch '\d')) {
            # 이미 모델 폴더에 들어가 있는 파일은 판별이 안 된다고 모델미상으로 끌어내리지 않는다
            $script:AlreadyOk++
        } else {
            [void]$planList.Add([PSCustomObject]@{ File = $f; Dest = $d.Dest; Basis = $d.Basis })
        }
    }
    $script:Plan = @($planList)
    $totalSize = ($script:Plan | ForEach-Object { $_.File.Length } | Measure-Object -Sum).Sum
    if (-not $totalSize) { $totalSize = 0 }
    $Summary.Text = "이동할 파일 $($script:Plan.Count)개 · $(Format-Size $totalSize) · 이미 제자리인 파일 $($script:AlreadyOk)개는 제외"

    $groups = $script:Plan | Group-Object Dest | Sort-Object Name
    foreach ($g in $groups) {
        $size = ($g.Group | ForEach-Object { $_.File.Length } | Measure-Object -Sum).Sum
        $item = New-Object System.Windows.Forms.ListViewItem($g.Name)
        [void]$item.SubItems.Add("$($g.Count)개")
        [void]$item.SubItems.Add((Format-Size $size))
        [void]$item.SubItems.Add((($g.Group | ForEach-Object { $_.Basis } | Select-Object -Unique) -join ', '))
        [void]$item.SubItems.Add($g.Group[0].File.Name)
        if ($g.Name -match '모델미상|99_기타') {
            $item.ForeColor = [System.Drawing.Color]::FromArgb(251, 191, 36)
        }
        [void]$List.Items.Add($item)
    }
    try {
        New-Item -ItemType Directory -Path $script:SettingsDir -Force | Out-Null
        @{ Version = '3'; Entries = $newCache } | ConvertTo-Json -Depth 4 |
            Set-Content -LiteralPath $cachePath -Encoding UTF8
    } catch { }
    $Progress.Value = 0
    $Status.Text = '미리보기만으로는 아무것도 이동하지 않아요.'
    $BtnScan.Enabled = $true
    $BtnRun.Enabled = $true
}

$BtnScan.Add_Click({ Invoke-Scan })
$IncludeOrganized.Add_CheckedChanged({ $Status.Text = '설정을 바꿨어요. 스캔 시작을 다시 눌러주세요.' })

$BtnOpen.Add_Click({
    if (Test-Path -LiteralPath $script:Downloads) { Start-Process explorer.exe $script:Downloads }
})

$BtnRun.Add_Click({
    $targets = @($script:Plan | Where-Object {
        $IncludeUnknown.Checked -or ($_.Dest -notmatch '모델미상')
    })
    if ($targets.Count -eq 0) {
        [void][System.Windows.Forms.MessageBox]::Show('이동할 파일이 없어요.', '다운로드 정리')
        return
    }
    $msg = "파일 $($targets.Count)개를 미리보기 분류대로 이동할까요?`r`n삭제는 하지 않고, 같은 이름이 있으면 (1)을 붙여요."
    $answer = [System.Windows.Forms.MessageBox]::Show($msg, '정리 실행', 'YesNo', 'Question')
    if ($answer -ne 'Yes') { return }

    $logDir = Join-Path $script:Downloads '00_정리로그'
    New-Item -ItemType Directory -Path $logDir -Force | Out-Null
    $logPath = Join-Path $logDir ("정리내역-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $log = @(); $moved = 0; $failed = 0; $i = 0
    $Progress.Maximum = $targets.Count

    foreach ($t in $targets) {
        $i++; $Progress.Value = $i
        $destDir = Join-Path $script:Downloads $t.Dest
        New-Item -ItemType Directory -Path $destDir -Force | Out-Null
        $dest = Join-Path $destDir $t.File.Name
        $n = 1
        while (Test-Path -LiteralPath $dest) {
            $dest = Join-Path $destDir ("{0} ({1}){2}" -f $t.File.BaseName, $n, $t.File.Extension)
            $n++
        }
        try {
            Move-Item -LiteralPath $t.File.FullName -Destination $dest
            $log += [PSCustomObject]@{ 원래위치 = $t.File.FullName; 이동위치 = $dest; 분류 = $t.Dest }
            $moved++
        } catch { $failed++ }
        [System.Windows.Forms.Application]::DoEvents()
    }
    $log | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8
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
    Invoke-Scan
    $Status.Text = "완료: $moved개 이동, $failed개 실패 · 내역은 00_정리로그에 저장했어요."
    [void][System.Windows.Forms.MessageBox]::Show("완료했어요. $moved개 이동, $failed개 실패.", '다운로드 정리')
})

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
    $back = 0; $skip = 0
    foreach ($row in $rows) {
        if ((Test-Path -LiteralPath $row.이동위치) -and -not (Test-Path -LiteralPath $row.원래위치)) {
            try { Move-Item -LiteralPath $row.이동위치 -Destination $row.원래위치; $back++ }
            catch { $skip++ }
        } else { $skip++ }
    }
    Invoke-Scan
    $Status.Text = "되돌리기 완료: $back개 복귀, $skip개 건너뜀."
})

$List.Add_DoubleClick({
    if ($List.SelectedItems.Count -gt 0) {
        $folder = Join-Path $script:Downloads $List.SelectedItems[0].Text
        if (Test-Path -LiteralPath $folder) { Start-Process explorer.exe $folder }
    }
})


# ---------- 다크 테마 보정 ----------
# 라벨/체크박스는 기본 배경이 흰색이라 투명으로, 버튼은 시각 스타일 배경을 끈다
foreach ($control in $Form.Controls) {
    if ($control -is [System.Windows.Forms.Label] -or $control -is [System.Windows.Forms.CheckBox]) {
        $control.BackColor = [System.Drawing.Color]::Transparent
    }
    if ($control -is [System.Windows.Forms.Button]) {
        $control.UseVisualStyleBackColor = $false
    }
}
$Title.ForeColor = [System.Drawing.Color]::White
$Summary.ForeColor = [System.Drawing.Color]::White
$IncludeUnknown.ForeColor = [System.Drawing.Color]::White
$IncludeOrganized.ForeColor = [System.Drawing.Color]::White

# 목록 머리글/행도 어두운 배경에 흰 글씨로 직접 그린다
$List.OwnerDraw = $true
$List.Add_DrawColumnHeader({
    $brush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(55, 65, 81))
    $_.Graphics.FillRectangle($brush, $_.Bounds)
    $brush.Dispose()
    $flags = [System.Windows.Forms.TextFormatFlags]::Left -bor
             [System.Windows.Forms.TextFormatFlags]::VerticalCenter
    $rect = $_.Bounds
    $rect.X += 6
    [System.Windows.Forms.TextRenderer]::DrawText(
        $_.Graphics, $_.Header.Text, $List.Font, $rect,
        [System.Drawing.Color]::White, $flags)
})
$List.Add_DrawItem({ })
$List.Add_DrawSubItem({
    if ($_.Item.Selected) {
        $back = [System.Drawing.Color]::FromArgb(79, 70, 229)
    } else {
        $back = [System.Drawing.Color]::FromArgb(31, 41, 55)
    }
    $brush = New-Object System.Drawing.SolidBrush($back)
    $_.Graphics.FillRectangle($brush, $_.Bounds)
    $brush.Dispose()
    $flags = [System.Windows.Forms.TextFormatFlags]::Left -bor
             [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor
             [System.Windows.Forms.TextFormatFlags]::EndEllipsis
    $rect = $_.Bounds
    $rect.X += 6
    [System.Windows.Forms.TextRenderer]::DrawText(
        $_.Graphics, $_.SubItem.Text, $List.Font, $rect,
        $_.Item.ForeColor, $flags)
})

$BtnRun.Enabled = $false
[void]$Form.ShowDialog()
