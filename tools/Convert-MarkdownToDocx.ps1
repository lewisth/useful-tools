param(
    [string]$SourcePath = "..\",
    [string]$OutputPath = ".\WordDocs",
    [switch]$Recurse,
    [switch]$Overwrite,
    [string]$PandocPath,
    [string]$ReferenceDoc,
    [switch]$InitReferenceDoc,
    [switch]$PreferSvg
)

# If -SourcePath is not provided, default to current directory recursively
if (-not $PSBoundParameters.ContainsKey('SourcePath') -or [string]::IsNullOrWhiteSpace($SourcePath)) {
    $SourcePath = "."
    $Recurse = $true
}

function Get-PandocExecutablePath {
    param([string]$ExplicitPath)
    if ($ExplicitPath) {
        if (Test-Path -LiteralPath $ExplicitPath) {
            return (Resolve-Path -LiteralPath $ExplicitPath).Path
        }
        throw "Pandoc not found at provided path: $ExplicitPath"
    }
    $cmd = Get-Command pandoc -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    # Also check a local tools folder if previously downloaded
    $localTools = Join-Path -Path "." -ChildPath ".tools\\pandoc"
    if (Test-Path -LiteralPath $localTools) {
        $localExe = Get-ChildItem -Path $localTools -Filter pandoc.exe -File -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($localExe) { return $localExe.FullName }
    }
    return $null
}

function Download-PandocPortable {
    param(
        [string]$DestinationRoot = ".\\.tools\\pandoc"
    )
    try {
        if (-not (Test-Path -LiteralPath $DestinationRoot)) {
            New-Item -ItemType Directory -Path $DestinationRoot | Out-Null
        }
        # Ensure TLS 1.2 for GitHub
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
        $headers = @{ "User-Agent" = "PowerShell" }
        $release = Invoke-RestMethod -Uri "https://api.github.com/repos/jgm/pandoc/releases/latest" -Headers $headers -ErrorAction Stop
        $asset = $release.assets | Where-Object { $_.name -match "windows-x86_64\.zip$" } | Select-Object -First 1
        if (-not $asset) { throw "Could not find a Windows x86_64 portable zip in latest release." }
        $zipPath = Join-Path -Path $DestinationRoot -ChildPath $asset.name
        Write-Host ("Downloading Pandoc: {0}" -f $asset.name) -ForegroundColor Cyan
        Invoke-WebRequest -Uri $asset.browser_download_url -OutFile $zipPath -UseBasicParsing
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $extractDirName = [IO.Path]::GetFileNameWithoutExtension($asset.name)
        $extractDir = Join-Path -Path $DestinationRoot -ChildPath $extractDirName
        if (Test-Path -LiteralPath $extractDir) {
            Remove-Item -LiteralPath $extractDir -Recurse -Force
        }
        [IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $extractDir)
        $exe = Get-ChildItem -Path $extractDir -Filter pandoc.exe -File -Recurse | Select-Object -First 1
        if ($exe) { return $exe.FullName }
        throw "Downloaded and extracted Pandoc, but pandoc.exe was not found."
    } catch {
        Write-Error ("Portable Pandoc download failed: {0}" -f $_.Exception.Message)
        return $null
    }
}

$pandocExe = Get-PandocExecutablePath -ExplicitPath $PandocPath
if (-not $pandocExe) {
    Write-Host "Pandoc not found on PATH. Attempting portable download from GitHub releases..." -ForegroundColor Yellow
    $pandocExe = Download-PandocPortable
}
if (-not $pandocExe) {
    Write-Error "Pandoc is required but was not found or downloaded. Install manually (e.g., Chocolatey: choco install pandoc) or specify -PandocPath."
    exit 1
}

# Optionally initialize a reference.docx for styling (e.g., enforce table borders)
if ($InitReferenceDoc) {
    $refPath = Join-Path -Path (Get-Location) -ChildPath "reference.docx"
    if ((Test-Path -LiteralPath $refPath) -and -not $Overwrite) {
        Write-Host "reference.docx already exists. Use -Overwrite to replace it." -ForegroundColor Yellow
        exit 0
    }
    Write-Host "Creating default reference.docx using Pandoc..." -ForegroundColor Cyan
    try {
        if (Test-Path -LiteralPath $refPath) { Remove-Item -LiteralPath $refPath -Force }
        Start-Process -FilePath $pandocExe -ArgumentList @("--print-default-data-file=reference.docx") -NoNewWindow -RedirectStandardOutput $refPath -Wait
        if (Test-Path -LiteralPath $refPath) {
            Write-Host "Created: $refPath" -ForegroundColor Green
            Write-Host "Open 'reference.docx' in Word, insert a table, apply 'Table Grid' with all borders, then update the table style so all future tables use full borders. Save and re-run this script." -ForegroundColor Cyan
            exit 0
        } else {
            throw "reference.docx was not created."
        }
    } catch {
        Write-Error ("Failed to create reference.docx: {0}" -f $_.Exception.Message)
        exit 1
    }
}

# Auto-use a local reference.docx if present and none explicitly provided
if (-not $ReferenceDoc) {
    $autoRef = Join-Path -Path (Get-Location) -ChildPath "reference.docx"
    if (Test-Path -LiteralPath $autoRef) {
        $ReferenceDoc = $autoRef
        Write-Host "Using local reference: $ReferenceDoc" -ForegroundColor DarkCyan
    }
}

function Get-WordApplication {
    try {
        $word = New-Object -ComObject Word.Application -ErrorAction Stop
        $word.Visible = $false
        $word.DisplayAlerts = 0
        return $word
    } catch {
        Write-Host "Microsoft Word automation is unavailable. Cover merging and border enforcement will be skipped." -ForegroundColor Yellow
        return $null
    }
}

function Supports-SvgToDocx {
    try {
        $ink = Get-Command inkscape -ErrorAction SilentlyContinue
        if ($ink) { return $true }
        $rsvg = Get-Command rsvg-convert -ErrorAction SilentlyContinue
        if ($rsvg) { return $true }
    } catch {}
    return $false
}

function Get-InkscapePath {
    try {
        $ink = Get-Command inkscape -ErrorAction SilentlyContinue
        if ($ink) { return $ink.Source }
    } catch {}
    return $null
}

function Convert-SvgWithInkscape {
    param(
        [Parameter(Mandatory=$true)][string]$SvgPath,
        [Parameter(Mandatory=$true)][string]$OutPath,
        [ValidateSet('emf','png')][string]$Target = 'emf',
        [switch]$TextToPath
    )
    $ink = Get-InkscapePath
    if (-not $ink) { return $false }
    try {
        # Prefer Inkscape 1.x syntax
        $args = @()
        $args += $SvgPath
        $args += ("--export-type={0}" -f $Target)
        $args += ("--export-filename={0}" -f $OutPath)
        if ($TextToPath) { $args += "--export-text-to-path" }
        & $ink @args | Out-Null
        if (Test-Path -LiteralPath $OutPath) { return $true }
    } catch {}
    try {
        # Legacy syntax fallback
        $legacySwitch = if ($Target -eq 'emf') { "--export-emf" } else { "--export-png" }
        $legacyArgs = @()
        $legacyArgs += ("{0}={1}" -f $legacySwitch, $OutPath)
        if ($TextToPath) { $legacyArgs += "--export-text-to-path" }
        $legacyArgs += $SvgPath
        & $ink @legacyArgs | Out-Null
        if (Test-Path -LiteralPath $OutPath) { return $true }
    } catch {}
    return $false
}

function Ensure-MermaidFontInit {
    param(
        [Parameter(Mandatory=$true)][string]$DiagramText
    )
    $initRegex = [regex]'\A\s*%%\{.*?\}%%'
    if ($initRegex.IsMatch($DiagramText)) { return $DiagramText }
    $init = '%%{init: { "themeVariables": { "fontFamily": "Segoe UI, Arial, Calibri, sans-serif" } }}%%'
    return ($init + [Environment]::NewLine + $DiagramText)
}

function Get-MermaidConfigPath {
    param(
        [Parameter(Mandatory=$true)][string]$OutputDir,
        [Parameter(Mandatory=$true)][string]$BaseName
    )
    try {
        if (-not (Test-Path -LiteralPath $OutputDir)) {
            New-Item -ItemType Directory -Path $OutputDir | Out-Null
        }
        $cfgPath = Join-Path -Path $OutputDir -ChildPath ("{0}.mmd.config.json" -f $BaseName)
        $cfgJson = @{
            theme = "default"
            themeVariables = @{
                fontFamily = "Segoe UI, Arial, Calibri, sans-serif"
                textColor = "#000000"
                primaryTextColor = "#000000"
                lineColor = "#000000"
                primaryColor = "#ffffff"
                secondaryColor = "#ffffff"
                tertiaryColor = "#ffffff"
                fontSize = "16px"
                primaryFontSize = "18px"
                secondaryFontSize = "16px"
                tertiaryFontSize = "14px"
            }
            flowchart = @{
                nodeSpacing = 50
                rankSpacing = 50
                curve = "basis"
            }
            sequence = @{
                diagramMarginX = 50
                diagramMarginY = 10
                actorMargin = 50
                width = 150
                height = 65
                boxMargin = 10
                boxTextMargin = 5
                noteMargin = 10
                messageMargin = 35
                mirrorActors = $true
                bottomMarginAdj = 1
                useMaxWidth = $true
            }
        } | ConvertTo-Json -Depth 6 -Compress
        Set-Content -LiteralPath $cfgPath -Value $cfgJson -Encoding UTF8
        return (Resolve-Path -LiteralPath $cfgPath).Path
    } catch { return $null }
}

function Render-MermaidBlock {
    param(
        [Parameter(Mandatory=$true)][string]$DiagramText,
        [Parameter(Mandatory=$true)][string]$OutputDir,
        [Parameter(Mandatory=$true)][string]$BaseName,
        [Parameter(Mandatory=$true)][int]$Index,
        [ValidateSet('png','svg')][string]$Format = 'png'
    )
    try {
        if (-not (Test-Path -LiteralPath $OutputDir)) {
            New-Item -ItemType Directory -Path $OutputDir | Out-Null
        }
        $mmdPath = Join-Path -Path $OutputDir -ChildPath ("{0}.mmd.{1:D3}.mmd" -f $BaseName, $Index)
        $outSvg = Join-Path -Path $OutputDir -ChildPath ("{0}.mmd.{1:D3}.svg" -f $BaseName, $Index)
        $outPng = Join-Path -Path $OutputDir -ChildPath ("{0}.mmd.{1:D3}.png" -f $BaseName, $Index)
        $diagramWithInit = Ensure-MermaidFontInit -DiagramText $DiagramText
        Set-Content -LiteralPath $mmdPath -Value $diagramWithInit -Encoding UTF8

        $mmdc = Get-Command mmdc -ErrorAction SilentlyContinue
        $trySvgFirst = ($Format -eq 'svg')
        $attempts = @()
        if ($trySvgFirst) { $attempts += @{ ext='svg'; path=$outSvg; kroki='svg' } }
        $attempts += @{ ext='png'; path=$outPng; kroki='png' }
        if (-not $trySvgFirst) { $attempts = $attempts } else { $attempts = $attempts }

        foreach ($a in $attempts) {
            if ($mmdc) {
                try {
                    $cfg = Get-MermaidConfigPath -OutputDir $OutputDir -BaseName $BaseName
                    $mmdcArgs = @('-i', $mmdPath, '-o', $a.path, '--backgroundColor', 'white', '--theme', 'default', '--width', '1200', '--height', '800')
                    if ($cfg) { $mmdcArgs += @('--configFile', $cfg) }
                    & $mmdc.Source @mmdcArgs | Out-Null
                    if (Test-Path -LiteralPath $a.path) {
                        if ($a.ext -eq 'svg') {
                            try {
                                $svgContent = Get-Content -LiteralPath $a.path -Raw -ErrorAction Stop
                                if ($svgContent -notmatch '<text[\s>]' -and $svgContent -notmatch 'font-family') {
                                    Remove-Item -LiteralPath $a.path -Force -ErrorAction SilentlyContinue
                                } else {
                                    return (Resolve-Path -LiteralPath $a.path).Path
                                }
                            } catch { return (Resolve-Path -LiteralPath $a.path).Path }
                        } else {
                            return (Resolve-Path -LiteralPath $a.path).Path
                        }
                    }
                } catch {}
            }
            # Fallback to online rendering via Kroki if mermaid-cli is unavailable
            try {
                try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
                Invoke-WebRequest -Uri ("https://kroki.io/mermaid/{0}" -f $a.kroki) -Method Post -ContentType "text/plain" -Body $diagramWithInit -OutFile $a.path -UseBasicParsing -ErrorAction Stop
                if (Test-Path -LiteralPath $a.path) {
                    if ($a.ext -eq 'svg') {
                        try {
                            $svgContent = Get-Content -LiteralPath $a.path -Raw -ErrorAction Stop
                            if ($svgContent -notmatch '<text[\s>]' -and $svgContent -notmatch 'font-family') {
                                Remove-Item -LiteralPath $a.path -Force -ErrorAction SilentlyContinue
                            } else {
                                return (Resolve-Path -LiteralPath $a.path).Path
                            }
                        } catch { return (Resolve-Path -LiteralPath $a.path).Path }
                    } else {
                        return (Resolve-Path -LiteralPath $a.path).Path
                    }
                }
            } catch {}
        }

        return $null
    } catch {
        return $null
    }
}

function Preprocess-MarkdownMermaid {
    param(
        [Parameter(Mandatory=$true)][string]$InputPath,
        [Parameter(Mandatory=$true)][string]$OutputDir,
        [switch]$PreferSvg
    )
    try {
        $content = Get-Content -LiteralPath $InputPath -Raw -ErrorAction Stop
    } catch {
        return $InputPath
    }

    $regex = [regex]'(?ms)```mermaid[^\r\n]*\r?\n(.*?)(?:\r?\n```|\Z)'
    $matches = $regex.Matches($content)
    if ($matches.Count -eq 0) { return $InputPath }

    $sb = New-Object System.Text.StringBuilder
    $lastIndex = 0
    $index = 1
    $baseName = [IO.Path]::GetFileNameWithoutExtension($InputPath)

    $inkscapePath = Get-InkscapePath
    $canVectorDocx = $PreferSvg.IsPresent -and ($inkscapePath -ne $null)
    $targetFormat = if ($canVectorDocx) { 'svg' } else { 'png' }

    foreach ($m in $matches) {
        [void]$sb.Append($content.Substring($lastIndex, $m.Index - $lastIndex))
        $diagram = $m.Groups[1].Value
        $imgPath = $null
        if ($canVectorDocx) {
            # Render to SVG first, then convert to EMF (vector) for Word
            $svgPath = Render-MermaidBlock -DiagramText $diagram -OutputDir $OutputDir -BaseName $baseName -Index $index -Format 'svg'
            if ($svgPath) {
                $emfPath = Join-Path -Path $OutputDir -ChildPath ("{0}.mmd.{1:D3}.emf" -f $baseName, $index)
                if (Convert-SvgWithInkscape -SvgPath $svgPath -OutPath $emfPath -Target 'emf') {
                    $imgPath = $emfPath
                } else {
                    # Fall back to PNG via Inkscape, then general PNG
                    $pngPath = Join-Path -Path $OutputDir -ChildPath ("{0}.mmd.{1:D3}.png" -f $baseName, $index)
                    if (Convert-SvgWithInkscape -SvgPath $svgPath -OutPath $pngPath -Target 'png') {
                        $imgPath = $pngPath
                    } else {
                        $imgPath = Render-MermaidBlock -DiagramText $diagram -OutputDir $OutputDir -BaseName $baseName -Index $index -Format 'png'
                    }
                }
            } else {
                $imgPath = Render-MermaidBlock -DiagramText $diagram -OutputDir $OutputDir -BaseName $baseName -Index $index -Format 'png'
            }
        } else {
            $imgPath = Render-MermaidBlock -DiagramText $diagram -OutputDir $OutputDir -BaseName $baseName -Index $index -Format $targetFormat
        }

        if ($imgPath) {
            try {
                $uri = [System.Uri]::new($imgPath)
                $imgUri = $uri.AbsoluteUri
            } catch { $imgUri = $imgPath }
            [void]$sb.Append("![]($imgUri)")
            $index++
        } else {
            # Keep original block if rendering failed
            [void]$sb.Append($m.Value)
        }
        $lastIndex = $m.Index + $m.Length
    }
    [void]$sb.Append($content.Substring($lastIndex))

    $outPath = Join-Path -Path $OutputDir -ChildPath ("{0}.pre.md" -f $baseName)
    Set-Content -LiteralPath $outPath -Value $sb.ToString() -Encoding UTF8
    return $outPath
}

function Merge-And-FixTables {
    param(
        [Parameter(Mandatory=$true)][object]$Word,
        [Parameter(Mandatory=$false)][string]$ReferencePath,
        [Parameter(Mandatory=$true)][string]$InputPath,
        [Parameter(Mandatory=$true)][string]$OutputPath,
        [Parameter(Mandatory=$false)][string]$DocumentTitle,
        [Parameter(Mandatory=$false)][string]$DocumentKeywords
    )
    $refDoc = $null
    $finalDoc = $null
    try {
        # Build final document: paste first page of reference as cover, then append content
        if ($ReferencePath -and (Test-Path -LiteralPath $ReferencePath)) {
            $refDoc = $Word.Documents.Open((Resolve-Path -LiteralPath $ReferencePath).Path)
            $refDoc.Activate() | Out-Null
            $sel = $Word.Selection
            # Go to start of page 1
            $null = $sel.GoTo(1,1,1)
            $startPos = $sel.Range.Start
            # Try to go to start of page 2; if not present, use end of story
            $endPos = $refDoc.StoryRanges(1).End
            try {
                $null = $sel.GoTo(1,1,2)
                if ($sel.Range.Start -gt $startPos) { $endPos = $sel.Range.Start }
            } catch {}
            $refRange = $refDoc.Range($startPos, $endPos)
            $refRange.Copy()
        }

        $finalDoc = $Word.Documents.Add()
        $sel = $Word.Selection
        $coverStart = $sel.Start
        if ($ReferencePath -and (Test-Path -LiteralPath $ReferencePath)) {
            $sel.Paste()
            $coverEnd = $sel.Start
            # Replace <document_title> within the cover range only
            try {
                $coverRange = $finalDoc.Range($coverStart, $coverEnd)
                if ($DocumentTitle) {
                    $null = $coverRange.Find.Execute('<document_title>', $false, $false, $false, $false, $false, $true, 0, $false, $DocumentTitle, 2)
                }
            } catch {}
            # Insert a section break (Next Page) to force content to start on page 2 (2 = wdSectionBreakNextPage)
            $sel.EndKey(6)
            $sel.InsertBreak(2)
        } else {
            $coverStart = $null
            $coverEnd = $null
        }
        # Append the converted content
        $sel.EndKey(6)
        $sel.InsertFile([string](Resolve-Path -LiteralPath $InputPath).Path)

        # Determine the range of page 1 in the final document
        try {
            $null = $sel.GoTo(1,1,1)
            $page1Start = $sel.Range.Start
            $page1End = $finalDoc.StoryRanges(1).End
            try {
                $null = $sel.GoTo(1,1,2)
                if ($sel.Range.Start -gt $page1Start) { $page1End = $sel.Range.Start }
            } catch {}
        } catch {
            $page1Start = $null
            $page1End = $null
        }

        foreach ($tbl in @($finalDoc.Tables)) {
            $tStart = $tbl.Range.Start
            $tEnd = $tbl.Range.End
            $isOnPage1 = $false
            if ($page1Start -ne $null -and $page1End -ne $null) {
                if ($tStart -ge $page1Start -and $tEnd -le $page1End) { $isOnPage1 = $true }
            }
            if ($isOnPage1) {
                # Apply solid white borders to tables on page 1
                $tbl.Borders.OutsideLineStyle = 1
                $tbl.Borders.InsideLineStyle = 1
                $tbl.Borders.OutsideColor = 16777215
                $tbl.Borders.InsideColor = 16777215
            } else {
                # Apply solid black borders to tables on subsequent pages
                $tbl.Borders.OutsideLineStyle = 1
                $tbl.Borders.InsideLineStyle = 1
                $tbl.Borders.OutsideColor = 0
                $tbl.Borders.InsideColor = 0
            }
        }

        # Set document keywords if provided (both direct and built-in props)
        try {
            if ($DocumentKeywords -and $finalDoc) {
                try { $finalDoc.Keywords = $DocumentKeywords } catch {}
                try {
                    $builtin = $finalDoc.BuiltInDocumentProperties
                    $kwProp = $builtin.Item("Keywords")
                    if ($kwProp) { $kwProp.Value = $DocumentKeywords }
                } catch {}
            }
        } catch {}

        $absOutput = [System.IO.Path]::GetFullPath($OutputPath)
        $finalDoc.SaveAs([ref]$absOutput)

        # Ensure keywords persisted after SaveAs as well
        try {
            if ($DocumentKeywords -and $finalDoc) {
                try { $finalDoc.Keywords = $DocumentKeywords } catch {}
                try {
                    $builtin = $finalDoc.BuiltInDocumentProperties
                    $kwProp = $builtin.Item("Keywords")
                    if ($kwProp) { $kwProp.Value = $DocumentKeywords }
                } catch {}
                try { $finalDoc.Save() } catch {}
            }
        } catch {}
        return $true
    } catch {
        Write-Host ("Word post-processing failed: {0}" -f $_.Exception.Message) -ForegroundColor Yellow
        return $false
    } finally {
        if ($refDoc) { $refDoc.Close() | Out-Null }
        if ($finalDoc) { $finalDoc.Close() | Out-Null }
    }
}

function Get-DocumentKeywordsForFile {
    param(
        [Parameter(Mandatory=$true)][string]$SourceFile
    )
    try {
        $dir = [System.IO.Path]::GetDirectoryName($SourceFile)
        $tagsPath = Join-Path -Path $dir -ChildPath "document_tags.md"
        if (-not (Test-Path -LiteralPath $tagsPath)) { return $null }
        $lines = Get-Content -LiteralPath $tagsPath -ErrorAction Stop
        $tags = @()
        foreach ($ln in $lines) {
            if ($null -eq $ln) { continue }
            $t = ($ln.Trim())
            if ([string]::IsNullOrWhiteSpace($t)) { continue }
            $tags += $t
        }
        if ($tags.Count -gt 0) { return ($tags -join "; ") } else { return $null }
    } catch { return $null }
}

function Set-DocxKeywordsCoreProps {
    param(
        [Parameter(Mandatory=$true)][string]$DocxPath,
        [Parameter(Mandatory=$true)][string]$Keywords
    )
    try {
        if (-not (Test-Path -LiteralPath $DocxPath)) { return $false }
        if ([string]::IsNullOrWhiteSpace($Keywords)) { return $false }
        try { Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue } catch {}

        $fs = [System.IO.File]::Open($DocxPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        try {
            $mode = [System.IO.Compression.ZipArchiveMode]::Update
            $archive = New-Object System.IO.Compression.ZipArchive($fs, $mode, $true)
            try {
                $entry = $archive.GetEntry("docProps/core.xml")
                if (-not $entry) { return $false }
                # Read existing core.xml
                $streamIn = $entry.Open()
                $sr = New-Object System.IO.StreamReader($streamIn, [Text.Encoding]::UTF8, $true, 1024, $true)
                $xmlText = $sr.ReadToEnd()
                $sr.Dispose(); $streamIn.Dispose()

                $xmlDoc = New-Object System.Xml.XmlDocument
                $xmlDoc.PreserveWhitespace = $true
                $xmlDoc.LoadXml($xmlText)
                $nsmgr = New-Object System.Xml.XmlNamespaceManager($xmlDoc.NameTable)
                $nsmgr.AddNamespace("cp", "http://schemas.openxmlformats.org/package/2006/metadata/core-properties")
                $root = $xmlDoc.SelectSingleNode("//cp:coreProperties", $nsmgr)
                if (-not $root) { return $false }
                $kw = $xmlDoc.SelectSingleNode("//cp:coreProperties/cp:keywords", $nsmgr)
                if (-not $kw) {
                    $kw = $xmlDoc.CreateElement("cp", "keywords", "http://schemas.openxmlformats.org/package/2006/metadata/core-properties")
                    [void]$root.AppendChild($kw)
                }
                $kw.InnerText = $Keywords

                # Replace the entry with updated XML
                $entry.Delete()
                $newEntry = $archive.CreateEntry("docProps/core.xml")
                $streamOut = $newEntry.Open()
                $sw = New-Object System.IO.StreamWriter($streamOut, [Text.Encoding]::UTF8)
                $xmlDoc.Save($sw)
                $sw.Dispose(); $streamOut.Dispose()
                return $true
            } finally { $archive.Dispose() }
        } finally { $fs.Dispose() }
    } catch { return $false }
}

if (-not (Test-Path -LiteralPath $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath | Out-Null
}

$sourceRootFull = [System.IO.Path]::GetFullPath($SourcePath)

$files = if ($Recurse) {
    Get-ChildItem -Path $SourcePath -Filter *.md -File -Recurse | Where-Object { $_.Name -ine 'instuctions.md' -and $_.Name -ine 'document_tags.md' }
} else {
    Get-ChildItem -Path $SourcePath -Filter *.md -File | Where-Object { $_.Name -ine 'instuctions.md' -and $_.Name -ine 'document_tags.md' }
}

if (-not $files -or $files.Count -eq 0) {
    Write-Host "No .md files found in '$SourcePath'" -ForegroundColor Yellow
    exit 0
}

$successCount = 0
$skipCount = 0
$failCount = 0

$wordApp = Get-WordApplication
$tmpDir = Join-Path -Path $OutputPath -ChildPath "_tmp"
if (-not (Test-Path -LiteralPath $tmpDir)) { New-Item -ItemType Directory -Path $tmpDir | Out-Null }
# Normalize temp directory to an absolute path for reliable resource references
$tmpDir = [System.IO.Path]::GetFullPath($tmpDir)

foreach ($file in $files) {
    $relativePath = [System.IO.Path]::GetRelativePath($sourceRootFull, $file.FullName)
    $relativeDir = [System.IO.Path]::GetDirectoryName($relativePath)
    $targetDir = if ([string]::IsNullOrWhiteSpace($relativeDir)) { $OutputPath } else { Join-Path -Path $OutputPath -ChildPath $relativeDir }
    if (-not (Test-Path -LiteralPath $targetDir)) { New-Item -ItemType Directory -Path $targetDir -Force | Out-Null }

    $tmpSubDir = if ([string]::IsNullOrWhiteSpace($relativeDir)) { $tmpDir } else { Join-Path -Path $tmpDir -ChildPath $relativeDir }
    if (-not (Test-Path -LiteralPath $tmpSubDir)) { New-Item -ItemType Directory -Path $tmpSubDir -Force | Out-Null }

    $outputFile = Join-Path -Path $targetDir -ChildPath ("{0}.docx" -f $file.BaseName)
    $intermediateFile = Join-Path -Path $tmpSubDir -ChildPath ("{0}.docx" -f $file.BaseName)

    if ((Test-Path -LiteralPath $outputFile) -and -not $Overwrite) {
        Write-Host "Skipping existing: $outputFile (use -Overwrite to replace)" -ForegroundColor DarkYellow
        $skipCount++
        continue
    }

    # Compute document keywords from per-folder document_tags.md
    $docKeywords = Get-DocumentKeywordsForFile -SourceFile $file.FullName

    # Preprocess Markdown to replace ```mermaid blocks with rendered images
    $mdForPandoc = Preprocess-MarkdownMermaid -InputPath $file.FullName -OutputDir $tmpSubDir -PreferSvg:$PreferSvg

    $args = @()
    $args += $mdForPandoc
    $args += "--from=gfm"
    $args += "--standalone"
    $args += "--output=$intermediateFile"
    if ($ReferenceDoc) { $args += "--reference-doc=$ReferenceDoc" }

    & $pandocExe @args
    if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $intermediateFile)) {
        $postOk = $false
        if ($wordApp) {
            $docTitle = ($file.BaseName -replace '_',' ')
            $postOk = Merge-And-FixTables -Word $wordApp -ReferencePath $ReferenceDoc -InputPath $intermediateFile -OutputPath $outputFile -DocumentTitle $docTitle -DocumentKeywords $docKeywords
        }
        if (-not $wordApp) {
            # Fallback: no Word, just move the intermediate to final
            Move-Item -Force -LiteralPath $intermediateFile -Destination $outputFile
            # Inject keywords into core properties if available
            if ($docKeywords) {
                [void](Set-DocxKeywordsCoreProps -DocxPath $outputFile -Keywords $docKeywords)
            }
            $postOk = $true
        }
        if ($postOk -and (Test-Path -LiteralPath $outputFile)) {
            # Ensure keywords exist in core properties regardless of automation path
            if ($docKeywords) { [void](Set-DocxKeywordsCoreProps -DocxPath $outputFile -Keywords $docKeywords) }
            Write-Host "Converted: $($file.FullName) -> $outputFile" -ForegroundColor Green
            $successCount++
        } else {
            Write-Host "Failed during post-processing: $($file.FullName)" -ForegroundColor Red
            $failCount++
        }
    } else {
        Write-Host "Failed: $($file.FullName)" -ForegroundColor Red
        $failCount++
    }
}

Write-Host "" 
Write-Host ("Done. Converted: {0}, Skipped: {1}, Failed: {2}" -f $successCount, $skipCount, $failCount) -ForegroundColor Cyan
Write-Host ("Output folder: {0}" -f (Resolve-Path -LiteralPath $OutputPath).Path) -ForegroundColor Cyan

if ($wordApp) { $wordApp.Quit() | Out-Null }

# Robust cleanup helpers and temp removal
function Remove-DirectoryRobust {
    param([Parameter(Mandatory=$true)][string]$Path)
    try {
        if (-not (Test-Path -LiteralPath $Path)) { return $true }
        $maxAttempts = 5
        for ($i = 1; $i -le $maxAttempts; $i++) {
            try {
                if (Test-Path -LiteralPath $Path) {
                    # Clear attributes to avoid ReadOnly issues
                    Get-ChildItem -LiteralPath $Path -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object {
                        try { $_.Attributes = 'Normal' } catch {}
                    }
                    try {
                        $dirInfo = Get-Item -LiteralPath $Path -ErrorAction SilentlyContinue
                        if ($dirInfo) { $dirInfo.Attributes = 'Directory' }
                    } catch {}
                    Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
                }
                return $true
            } catch {
                if ($i -lt $maxAttempts) { Start-Sleep -Milliseconds (200 * $i) } else { return $false }
            }
        }
    } catch { return $false }
}

try {
    # Fully release Word COM before deleting temp files
    try {
        if ($wordApp) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wordApp)
            $wordApp = $null
            [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        }
    } catch {}
    if (Test-Path -LiteralPath $tmpDir) { [void](Remove-DirectoryRobust -Path $tmpDir) }
} catch {}


