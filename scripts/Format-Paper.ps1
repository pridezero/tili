[CmdletBinding()]
param(
    [Parameter(Mandatory, Position = 0, ParameterSetName = 'Format')][string]$InputPath,
    [Parameter(Position = 1, ParameterSetName = 'Format')][string]$OutputPath,
    [Parameter(ParameterSetName = 'Format')][string]$ProfilePath,
    [Parameter(ParameterSetName = 'Format')][ValidateNotNullOrEmpty()][string]$Journal,
    [Parameter(Mandatory, ParameterSetName = 'List')][switch]$ListJournals
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships'
$officeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
$order = @{
    pPr = 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange' -split ' '
    rPr = 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange' -split ' '
    sectPr = 'footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange' -split ' '
    footnotePr = 'pos numFmt numStart numRestart' -split ' '
    p = @('pPr')
    r = @('rPr')
}

function Merge-Profile($target, $changes, $location) {
    if ($changes -isnot [pscustomobject]) { throw "$location 必须是 JSON 对象。" }
    foreach ($property in $changes.PSObject.Properties) {
        $name = $property.Name
        $key = "$location.$name"
        $value = $property.Value
        if ($location -match '^profile\.roles\.[^.]+$') {
            $optional = @('bold', 'widthScalePercent', 'hangingChars')
            if ($location -eq 'profile.roles.footnote') { $optional += 'markSizePt' }
            if ($name -cnotin ($profile.paragraph.PSObject.Properties.Name + $optional)) { throw "未知版式字段：$key" }
        } elseif ($name -cnotin $target.PSObject.Properties.Name -and
            -not ($location -eq 'profile.page' -and $name -ceq 'singleColumn')) {
            throw "未知版式字段：$key"
        }
        if ($target.$name -is [pscustomobject]) {
            Merge-Profile $target.$name $value $key
            continue
        }
        $valid = switch -Regex ($name) {
            '^(eastAsia|latin)$' { $value -is [string] -and -not [string]::IsNullOrWhiteSpace($value) }
            '^alignment$' { $value -cin @('left', 'center', 'right', 'both') }
            '^lineRule$' { $value -cin @('auto', 'exact', 'atLeast') }
            '^footnoteNumbering$' { $value -cin @('preserve', 'circled-each-page', 'circled-continuous', 'decimal-continuous') }
            '^(width|height)Mm$' { (Test-Number $value) -and $value -ge 25 -and $value -le 558.8 }
            '^(top|bottom|left|right)Mm$' { (Test-Number $value) -and $value -ge 0 -and $value -le 558.8 }
            '^(sizePt|markSizePt)$' { (Test-Number $value) -and $value -ge 1 -and $value -le 1638 }
            '^(bold|singleColumn)$' { $value -is [bool] }
            '^widthScalePercent$' { (Test-Number $value) -and $value -ge 1 -and $value -le 600 }
            '^(before|after)Pt$' { (Test-Number $value) -and $value -ge 0 -and $value -le 1584 }
            '^line$' { (Test-Number $value) -and $value -ge 0.1 -and $value -le 1584 }
            'Chars$' { (Test-Number $value) -and $value -ge 0 -and $value -le 100 }
        }
        if (-not $valid) { throw "无效版式值：$key" }
        if ($null -eq $target.PSObject.Properties[$name]) {
            $target | Add-Member -NotePropertyName $name -NotePropertyValue $value
        } else { $target.$name = $value }
    }
}

function Test-Number($value) {
    return ($value -is [long] -or $value -is [int] -or $value -is [double] -or $value -is [decimal])
}

function Get-JournalKey([string]$name) {
    return ($name.Normalize([Text.NormalizationForm]::FormKC) -replace '\s', '' -replace '^《(.+)》$', '$1')
}

function Find-Journal($catalog, [string]$name) {
    $key = Get-JournalKey $name
    foreach ($alias in $catalog.aliases.PSObject.Properties) {
        if ($key -eq (Get-JournalKey $alias.Name)) { $key = $alias.Value; break }
    }
    foreach ($entry in $catalog.profiles) {
        if ($key -eq $entry.id -or $key -eq (Get-JournalKey $entry.name)) { return $entry }
    }
    throw "找不到期刊或版式「$name」。请使用 -ListJournals 查看可用名称和代号。"
}

function Get-Format($role) {
    $format = @{}
    foreach ($property in $profile.paragraph.PSObject.Properties) { $format[$property.Name] = $property.Value }
    if ($null -ne $profile.roles.$role) {
        foreach ($property in $profile.roles.$role.PSObject.Properties) { $format[$property.Name] = $property.Value }
    }
    if ($format.lineRule -eq 'auto' -and $format.line -gt 10) { throw "$role 的倍数行距须在 0.1 至 10 之间。" }
    return $format
}

function Get-Part($zip, [string]$name) {
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) { throw "DOCX 缺少部件：$name" }
    $readerSettings = [Xml.XmlReaderSettings]::new()
    $readerSettings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
    $readerSettings.XmlResolver = $null
    $stream = $entry.Open()
    try {
        $reader = [Xml.XmlReader]::Create($stream, $readerSettings)
        try {
            $xml = [Xml.XmlDocument]::new()
            $xml.PreserveWhitespace = $true
            $xml.XmlResolver = $null
            $xml.Load($reader)
            return $xml
        } finally { $reader.Dispose() }
    } finally { $stream.Dispose() }
}

function Save-Part($zip, [string]$name, $xml) {
    $entry = $zip.GetEntry($name)
    $timestamp = $entry.LastWriteTime
    $entry.Delete()
    $entry = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
    $entry.LastWriteTime = $timestamp
    $stream = $entry.Open()
    try { $xml.Save($stream) } finally { $stream.Dispose() }
}

function Find-Relationship($relationships, $type) {
    foreach ($relationship in $relationships.DocumentElement.ChildNodes) {
        if ($relationship.NamespaceURI -eq $packageRels -and $relationship.LocalName -eq 'Relationship' -and
            $relationship.GetAttribute('Type') -eq $type) { return $relationship }
    }
}

function Get-Target($relationship, [string]$parent) {
    if ($relationship.GetAttribute('TargetMode') -eq 'External') { throw 'DOCX 部件不能引用外部目标。' }
    $base = [uri]::new("https://local.invalid/$parent")
    $target = [uri]::new($base, $relationship.GetAttribute('Target'))
    if ($target.Scheme -ne $base.Scheme -or $target.Authority -ne $base.Authority -or
        $target.Fragment -or $target.Query -or $target.AbsolutePath -eq '/') { throw 'DOCX 部件路径无效。' }
    return [uri]::UnescapeDataString($target.AbsolutePath.TrimStart('/'))
}

function Get-Namespace($xml) {
    $manager = [Xml.XmlNamespaceManager]::new($xml.NameTable)
    $manager.AddNamespace('w', $word)
    return ,$manager
}

function Set-Attribute($node, [string]$name, $value) {
    $attribute = $node.OwnerDocument.CreateAttribute('w', $name, $word)
    $attribute.Value = [string]$value
    [void]$node.Attributes.SetNamedItem($attribute)
}

function Get-Property($parent, [string]$name, $ns) {
    $node = $parent.SelectSingleNode("w:$name", $ns)
    if ($null -ne $node) { return $node }
    $node = $parent.OwnerDocument.CreateElement('w', $name, $word)
    if ($parent.LocalName -in @('p', 'r')) {
        [void]$parent.PrependChild($node)
        return $node
    }
    $sequence = $order[$parent.LocalName]
    $index = [array]::IndexOf($sequence, $name)
    foreach ($child in $parent.ChildNodes) {
        if ($child.NamespaceURI -eq $word -and [array]::IndexOf($sequence, $child.LocalName) -gt $index) {
            [void]$parent.InsertBefore($node, $child)
            return $node
        }
    }
    [void]$parent.AppendChild($node)
    return $node
}

function Set-Value($parent, [string]$name, $value, $ns) {
    Set-Attribute (Get-Property $parent $name $ns) 'val' $value
}

function Get-Value($parent, [string]$xpath, $ns) {
    $node = $parent.SelectSingleNode($xpath, $ns)
    if ($null -ne $node) { return $node.GetAttribute('val', $word) }
}

function Get-Rounded($value) { return [int][math]::Round($value, [MidpointRounding]::AwayFromZero) }

function Set-Paragraph($paragraph, $format, $ns, [bool]$keepIndent) {
    $properties = Get-Property $paragraph 'pPr' $ns
    Set-Value $properties 'snapToGrid' 0 $ns
    Set-Value $properties 'contextualSpacing' 0 $ns
    $space = Get-Property $properties 'spacing' $ns
    foreach ($field in @('beforeLines', 'afterLines', 'beforeAutospacing', 'afterAutospacing')) {
        $space.RemoveAttribute($field, $word)
    }
    Set-Attribute $space 'before' (Get-Rounded ($format.beforePt * 20))
    Set-Attribute $space 'after' (Get-Rounded ($format.afterPt * 20))
    $lineUnit = if ($format.lineRule -eq 'auto') { 240 } else { 20 }
    Set-Attribute $space 'line' (Get-Rounded ($format.line * $lineUnit))
    Set-Attribute $space 'lineRule' $format.lineRule
    if (-not $keepIndent) {
        $indent = Get-Property $properties 'ind' $ns
        foreach ($field in @('start', 'end', 'startChars', 'endChars', 'leftChars', 'rightChars', 'hanging', 'hangingChars', 'firstLine', 'firstLineChars')) {
            $indent.RemoveAttribute($field, $word)
        }
        $hangingChars = if ($null -ne $format.hangingChars -and $format.hangingChars -gt 0) { [double]$format.hangingChars } else { 0 }
        $leftChars = [double]$format.leftChars
        if ($hangingChars -gt 0 -and $leftChars -lt $hangingChars) { $leftChars = $hangingChars }
        $leftTwips = Get-Rounded ($leftChars * $format.sizePt * 20)
        $rightTwips = Get-Rounded ($format.rightChars * $format.sizePt * 20)
        Set-Attribute $indent 'left' $leftTwips
        Set-Attribute $indent 'right' $rightTwips
        if ($hangingChars -gt 0) {
            $hangingTwips = Get-Rounded ($hangingChars * $format.sizePt * 20)
            Set-Attribute $indent 'hanging' $hangingTwips
            $tabs = Get-Property $properties 'tabs' $ns
            foreach ($oldTab in @($tabs.SelectNodes('w:tab', $ns))) { [void]$tabs.RemoveChild($oldTab) }
            $tab = $paragraph.OwnerDocument.CreateElement('w', 'tab', $word)
            Set-Attribute $tab 'val' 'left'
            Set-Attribute $tab 'pos' $leftTwips
            [void]$tabs.AppendChild($tab)
        } else {
            Set-Attribute $indent 'firstLine' (Get-Rounded ($format.firstLineChars * $format.sizePt * 20))
        }
    }
    Set-Value $properties 'jc' $format.alignment $ns
    $runs = $paragraph.SelectNodes('.//w:r[(w:t or w:footnoteRef or w:tab) and not(ancestor::w:txbxContent or ancestor::w:del or ancestor::w:moveFrom or ancestor::w:ruby or ancestor::w:sdt)]', $ns)
    $runProperties = @(Get-Property $properties 'rPr' $ns)
    foreach ($run in $runs) { $runProperties += Get-Property $run 'rPr' $ns }
    foreach ($runProperty in $runProperties) {
        $fonts = Get-Property $runProperty 'rFonts' $ns
        foreach ($theme in @('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme')) {
            $fonts.RemoveAttribute($theme, $word)
        }
        Set-Attribute $fonts 'hint' 'eastAsia'
        Set-Attribute $fonts 'eastAsia' $format.eastAsia
        foreach ($scriptType in @('ascii', 'hAnsi', 'cs')) { Set-Attribute $fonts $scriptType $format.latin }
        if ($null -ne $format.bold) {
            Set-Value $runProperty 'b' ([int]$format.bold) $ns
            Set-Value $runProperty 'bCs' ([int]$format.bold) $ns
        }
        if ($null -ne $format.widthScalePercent) {
            Set-Value $runProperty 'w' (Get-Rounded $format.widthScalePercent) $ns
        }
        $sizePt = $format.sizePt
        if ($null -ne $format.markSizePt -and $runProperty.ParentNode.SelectSingleNode('w:footnoteRef', $ns)) {
            $sizePt = $format.markSizePt
        }
        $size = Get-Rounded ($sizePt * 2)
        Set-Value $runProperty 'sz' $size $ns
        Set-Value $runProperty 'szCs' $size $ns
    }
}

function Get-StyleChain([string]$id, $styles) {
    $visited = @{}
    while ($id -and $styles.ContainsKey($id) -and -not $visited.ContainsKey($id)) {
        $visited[$id] = $true
        $styles[$id]
        $id = $styles[$id].base
    }
}

function Get-Role($paragraph, [string]$text, $chain, $ns, [bool]$first) {
    foreach ($style in $chain) {
        switch -Regex ($style.name) {
            'subtitle|副标题|副題|副题' { return 'subtitle' }
            '^(title|论文题目|篇名|正标题|标题)$|正标题$' { return 'title' }
            '^(author|affiliation)$|作者|单位' { return 'author' }
            '^(caption)$|题注|^[图表][题注]$' { return 'caption' }
            'quote|quotation|独立引文|块引文' { return 'quote' }
            '^(reference(s)?|bibliography|参考文献(条目)?)$' { return 'skip' }
            '^(heading\s*[1-9]|标题\s*[1-9]|[一二三四五六七八九]级标题)$|[一二三四五六七八九]级标题$' {
                if ($style.name -match '1$|一级标题$') { return 'heading1' }
                return 'heading2'
            }
        }
    }
    if ($text -match '^(?:[【\[]\s*(?:摘\s*要|内容提要|abstract)\s*[】\]]|(?:摘\s*要|内容提要|abstract)(?:\s*[:：]|\s+|$))') { return 'abstract' }
    if ($text -match '^(?:[【\[]\s*(?:关\s*键\s*[词字]|key\s*words)\s*[】\]]|(?:关\s*键\s*[词字]|key\s*words)(?:\s*[:：]|\s+))') { return 'keywords' }
    if ($text -match '^[图表]\s*[0-9０-９一二三四五六七八九十]+(?:[.．-][0-9０-９]+)?(?:\s|[:：])' -and $text.Length -le 120) { return 'caption' }
    $outline = Get-Value $paragraph 'w:pPr/w:outlineLvl' $ns
    if ($outline -notmatch '^[0-9]$') {
        $styleWithOutline = $chain | Where-Object { $_.outline -match '^[0-9]$' } | Select-Object -First 1
        $outline = $styleWithOutline.outline
    }
    if ($outline -eq '0') { return 'heading1' }
    if ($outline -match '^[1-8]$') { return 'heading2' }
    if ($text.Length -le 80 -and $text -notmatch '[。！？；!?;]$') {
        if ($text -match '^[一二三四五六七八九十]+、' -or $text -match '^(引言|导言|序言|结语|结论|参考文献|References|Bibliography)$') { return 'heading1' }
        if ($text -match '^[（(][一二三四五六七八九十0-9]+[）)]') { return 'heading2' }
        if ($first) { return 'title' }
    }
    return 'body'
}

function Set-Section($section, $ns, [bool]$hasFootnotes) {
    $size = Get-Property $section 'pgSz' $ns
    $landscape = $size.GetAttribute('orient', $word) -eq 'landscape'
    $width = if ($landscape) { $profile.page.heightMm } else { $profile.page.widthMm }
    $height = if ($landscape) { $profile.page.widthMm } else { $profile.page.heightMm }
    if (($profile.page.leftMm + $profile.page.rightMm -ge $width) -or
        ($profile.page.topMm + $profile.page.bottomMm -ge $height)) { throw '纸张尺寸必须大于对应边距之和。' }
    Set-Attribute $size 'w' (Get-Rounded ($width * 1440 / 25.4))
    Set-Attribute $size 'h' (Get-Rounded ($height * 1440 / 25.4))
    $size.RemoveAttribute('code', $word)
    $margins = Get-Property $section 'pgMar' $ns
    foreach ($side in @('top', 'right', 'bottom', 'left')) {
        Set-Attribute $margins $side (Get-Rounded ($profile.page."${side}Mm" * 1440 / 25.4))
    }
    foreach ($side in @('header', 'footer', 'gutter')) {
        if (-not $margins.HasAttribute($side, $word)) {
            $distance = if ($side -eq 'gutter') { 0 } else { 720 }
            Set-Attribute $margins $side $distance
        }
    }
    if ($profile.page.singleColumn) {
        $columns = Get-Property $section 'cols' $ns
        Set-Attribute $columns 'num' 1
        $columns.RemoveAttribute('equalWidth', $word)
        $columns.RemoveAttribute('sep', $word)
        foreach ($column in $columns.SelectNodes('w:col', $ns)) { [void]$columns.RemoveChild($column) }
    }
    $grid = $section.SelectSingleNode('w:docGrid', $ns)
    if ($null -ne $grid) { [void]$section.RemoveChild($grid) }
    if ($hasFootnotes -and $profile.footnoteNumbering -ne 'preserve') {
        $noteProperties = Get-Property $section 'footnotePr' $ns
        $format = if ($profile.footnoteNumbering -eq 'decimal-continuous') { 'decimal' } else { 'decimalEnclosedCircleChinese' }
        $restart = if ($profile.footnoteNumbering -eq 'circled-each-page') { 'eachPage' } else { 'continuous' }
        Set-Value $noteProperties 'numFmt' $format $ns
        Set-Value $noteProperties 'numStart' 1 $ns
        Set-Value $noteProperties 'numRestart' $restart $ns
    }
}

function Get-NoteText($note, $ns) {
    return (($note.SelectNodes('.//w:t[not(ancestor::w:del or ancestor::w:moveFrom)]', $ns) | ForEach-Object InnerText) -join '').Trim()
}

function Get-Snippet([string]$text, [int]$limit) {
    if ($text.Length -le $limit) { return $text }
    return $text.Substring(0, $limit) + '…'
}

$profilesDirectory = Join-Path $PSScriptRoot '../profiles'
$journalEntry = $null
if ($PSCmdlet.ParameterSetName -eq 'List' -or $Journal) {
    $catalog = Get-Content -LiteralPath (Join-Path $profilesDirectory 'journals.json') -Encoding UTF8 -Raw | ConvertFrom-Json
    if ($PSCmdlet.ParameterSetName -eq 'List') {
        $catalog.profiles | Select-Object Id, Name
        return
    }
    $journalEntry = Find-Journal $catalog $Journal
}
$profile = Get-Content -LiteralPath (Join-Path $profilesDirectory 'default.json') -Encoding UTF8 -Raw | ConvertFrom-Json
if ($journalEntry) {
    Merge-Profile $profile $catalog.submission 'profile'
    if ($journalEntry.format) { Merge-Profile $profile $journalEntry.format 'profile' }
}
if ($ProfilePath) {
    $custom = Get-Content -LiteralPath $ProfilePath -Encoding UTF8 -Raw | ConvertFrom-Json
    Merge-Profile $profile $custom 'profile'
}
$formats = @{}
foreach ($role in @('body') + $profile.roles.PSObject.Properties.Name) { $formats[$role] = Get-Format $role }

$source = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($InputPath)
if ([IO.Path]::GetExtension($source) -ine '.docx' -or -not [IO.File]::Exists($source)) { throw "找不到 DOCX 原稿：$source" }
if (-not $OutputPath) {
    $suffix = if ($journalEntry) { " - $($journalEntry.id) 排版.docx" } else { ' - 排版.docx' }
    $OutputPath = Join-Path ([IO.Path]::GetDirectoryName($source)) ([IO.Path]::GetFileNameWithoutExtension($source) + $suffix)
}
$destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
$parent = [IO.Path]::GetDirectoryName($destination)
if ([IO.Path]::GetExtension($destination) -ine '.docx' -or -not [IO.Directory]::Exists($parent)) { throw "输出必须是现有目录中的 DOCX 路径：$destination" }
if ([IO.File]::Exists($destination)) { throw "输出已存在，不会覆盖：$destination" }

$scratch = Join-Path $parent ('.' + [guid]::NewGuid() + '.tmp')
$roleCounts = [ordered]@{}
try {
    [IO.File]::Copy($source, $scratch)
    [IO.File]::SetAttributes($scratch, [IO.FileAttributes]::Normal)
    $zip = [IO.Compression.ZipFile]::Open($scratch, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $rootRelationships = Get-Part $zip '_rels/.rels'
        if (Find-Relationship $rootRelationships "$packageRels/digital-signature/origin") {
            throw '不会改动带数字签名的 DOCX。'
        }
        $documentRelationship = Find-Relationship $rootRelationships "${officeRels}officeDocument"
        if ($null -eq $documentRelationship) { throw '只支持普通 Word DOCX。' }
        $mainName = Get-Target $documentRelationship ''
        $main = Get-Part $zip $mainName
        $ns = Get-Namespace $main
        $body = $main.SelectSingleNode('/w:document/w:body', $ns)
        if ($null -eq $body) { throw '未找到受支持的 DOCX 正文。' }

        $lastSlash = $mainName.LastIndexOf('/')
        $relsName = $mainName.Substring(0, $lastSlash + 1) + '_rels/' + $mainName.Substring($lastSlash + 1) + '.rels'
        $styles = @{}
        $notesName = $null
        if ($null -ne $zip.GetEntry($relsName)) {
            $relationships = Get-Part $zip $relsName
            if (Find-Relationship $relationships 'http://schemas.microsoft.com/office/2006/relationships/vbaProject') {
                throw '不会排版包含宏的 DOCX。'
            }
            $styleRelationship = Find-Relationship $relationships "${officeRels}styles"
            if ($null -ne $styleRelationship) {
                $definitions = Get-Part $zip (Get-Target $styleRelationship $mainName)
                foreach ($style in $definitions.SelectNodes('/w:styles/w:style[@w:type="paragraph"]', $ns)) {
                    $styles[$style.GetAttribute('styleId', $word)] = @{
                        name = Get-Value $style 'w:name' $ns
                        base = Get-Value $style 'w:basedOn' $ns
                        outline = Get-Value $style 'w:pPr/w:outlineLvl' $ns
                        numbered = $null -ne $style.SelectSingleNode('w:pPr/w:numPr', $ns)
                    }
                }
            }
            $notesRelationship = Find-Relationship $relationships "${officeRels}footnotes"
            if ($null -ne $notesRelationship) { $notesName = Get-Target $notesRelationship $mainName }
        }

        $footnotes = @()
        if ($notesName) {
            $notes = Get-Part $zip $notesName
            $footnotes = $notes.SelectNodes('/w:footnotes/w:footnote[not(@w:type) or @w:type="normal"]', $ns)
            $useHanging = $null -ne $formats.footnote.hangingChars -and $formats.footnote.hangingChars -gt 0
            $continuationFormat = $formats.footnote.Clone()
            if ($useHanging) {
                if ($continuationFormat.leftChars -lt $continuationFormat.hangingChars) {
                    $continuationFormat.leftChars = $continuationFormat.hangingChars
                }
                $continuationFormat.hangingChars = 0
                $continuationFormat.firstLineChars = 0
            }
            foreach ($note in $footnotes) {
                foreach ($paragraph in $note.SelectNodes('w:p', $ns)) {
                    $refRun = $paragraph.SelectSingleNode('w:r[w:footnoteRef]', $ns)
                    if ($useHanging -and $null -ne $refRun) {
                        $afterRef = $refRun.NextSibling
                        $hasTab = $null -ne $refRun.SelectSingleNode('w:tab', $ns)
                        while (-not $hasTab -and $null -ne $afterRef) {
                            $nextSibling = $afterRef.NextSibling
                            if ($afterRef.NamespaceURI -eq $word -and $afterRef.LocalName -eq 'r') {
                                if ($null -ne $afterRef.SelectSingleNode('w:tab', $ns)) {
                                    $hasTab = $true
                                    break
                                }
                                $firstText = $afterRef.SelectSingleNode('w:t', $ns)
                                if ($null -ne $firstText) {
                                    $trimmed = $firstText.InnerText -replace '^[ \t\u00A0\u2002\u2003\u3000\uFEFF]+', ''
                                    if ($trimmed -cne $firstText.InnerText) {
                                        $firstText.InnerText = $trimmed
                                        if ($trimmed -eq '') {
                                            [void]$afterRef.ParentNode.RemoveChild($afterRef)
                                            $afterRef = $nextSibling
                                            continue
                                        }
                                    }
                                    break
                                }
                            }
                            $afterRef = $nextSibling
                        }
                        if (-not $hasTab) {
                            $tabRun = $paragraph.OwnerDocument.CreateElement('w', 'r', $word)
                            [void]$tabRun.AppendChild($paragraph.OwnerDocument.CreateElement('w', 'tab', $word))
                            [void]$paragraph.InsertAfter($tabRun, $refRun)
                        }
                        Set-Paragraph $paragraph $formats.footnote $ns $false
                    } elseif ($useHanging) {
                        Set-Paragraph $paragraph $continuationFormat $ns $false
                    } else {
                        Set-Paragraph $paragraph $formats.footnote $ns $false
                    }
                }
            }
            if ($footnotes.Count -gt 0) { Save-Part $zip $notesName $notes }
        }

        $first = $true
        $expectAbstractBody = $false
        $hasReferences = $false
        $inReferences = $false
        foreach ($paragraph in $body.SelectNodes('w:p | w:ins/w:p | w:moveTo/w:p', $ns)) {
            $text = (($paragraph.SelectNodes('.//w:t[not(ancestor::w:txbxContent or ancestor::w:del or ancestor::w:moveFrom or ancestor::w:sdt)]', $ns) |
                ForEach-Object InnerText) -join '').Trim()
            if (-not $text) { continue }
            $styleId = Get-Value $paragraph 'w:pPr/w:pStyle' $ns
            $chain = @(Get-StyleChain $styleId $styles)
            $role = Get-Role $paragraph $text $chain $ns $first
            $first = $false
            if ($expectAbstractBody -and $role -eq 'body') {
                $role = 'abstract'
            }
            $expectAbstractBody = ($text -match '^(?:[【\[]\s*(?:摘\s*要|内容提要|abstract)\s*[】\]]|(?:摘\s*要|内容提要|abstract)\s*[:：]?)$')
            if ($text -match '^(参考文献|References|Bibliography)\s*[:：]?$') {
                $hasReferences = $true
                $inReferences = $true
                $role = 'heading1'
            } elseif ($inReferences) {
                if ($text.Length -le 40 -and $text -notmatch '[。！？；!?;]$' -and
                    $text -match '^(附录|附记|致谢|后记|鸣谢|Appendix|Acknowledgements?|Acknowledgments)(?:\s*[一二三四五六七八九十0-9]*|\s*[:：].*)?$') {
                    $inReferences = $false
                    $role = 'heading1'
                } else { continue }
            } elseif ($role -eq 'skip') { continue }
            $numbered = ($null -ne $paragraph.SelectSingleNode('w:pPr/w:numPr', $ns)) -or
                ($null -ne ($chain | Where-Object numbered | Select-Object -First 1))
            Set-Paragraph $paragraph $formats[$role] $ns $numbered
            $roleCounts[$role] = 1 + $roleCounts[$role]
        }

        $lintWarnings = [System.Collections.Generic.List[string]]::new()
        $citation = if ($journalEntry) { $journalEntry.citation } else { $null }

        $endnoteCount = $body.SelectNodes('.//w:endnoteReference[not(ancestor::w:del or ancestor::w:moveFrom or ancestor::w:txbxContent)]', $ns).Count
        if ($endnoteCount -gt 0) {
            if ($citation -and $citation.noEndnotes) {
                $lintWarnings.Add("检测到 $endnoteCount 处尾注。$($journalEntry.name)明确不用尾注，请逐条人工改为脚注，机械转换不可靠。")
            } else {
                $lintWarnings.Add("检测到 $endnoteCount 处尾注。文史类刊物普遍要求页下脚注，尾注无法机械转换，请逐条人工处理。")
            }
        }
        if ($hasReferences) {
            if ($citation -and $citation.dropReferences) {
                $lintWarnings.Add("检测到文末「参考文献」部分。$($journalEntry.name)要求注释与参考文献均作当页脚注、文末取消参考文献，需人工逐条转写为脚注。")
            } else {
                $lintWarnings.Add('检测到文末「参考文献」部分。脚注体系刊物一般不要求文末文献表，请对照目标刊物确认其去留与格式。')
            }
        }

        $missingPages = @()
        $mergedNotes = @()
        foreach ($note in $footnotes) {
            $noteText = Get-NoteText $note $ns
            if ($noteText.Length -lt 4) { continue }
            $snippet = Get-Snippet $noteText 42
            if ($noteText -match '(19|20)\d{2}\s*年' -and $noteText -match '《' -and
                $noteText -notmatch '第\s*[0-9０-９]+(?:[—–-]\s*[0-9０-９]+)?\s*页' -and $noteText -notmatch '\bpp?\.\s*\d') {
                $missingPages += $snippet
            }
            $pairHits = [regex]::Matches($noteText, '：《').Count
            $pageHits = [regex]::Matches($noteText, '第\s*[0-9０-９]+(?:[—–-]\s*[0-9０-９]+)?\s*页').Count + [regex]::Matches($noteText, '\bpp?\.\s*\d').Count
            if ($pageHits -ge 2 -or ($pairHits -ge 2 -and $noteText -match '[；;]')) { $mergedNotes += $snippet }
        }
        if ($missingPages.Count -gt 0) {
            $lintWarnings.Add("$($missingPages.Count) 条脚注看似现代出版物引文却未检测到页码（第X页 或 p.X），请确认是否漏注：$(($missingPages | Select-Object -First 3) -join ' ／ ')")
        }
        if ($mergedNotes.Count -gt 0) {
            $mergedAdvice = if ($citation -and $citation.noMergedNotes) { "；$($journalEntry.name)明确不采用合并注号，须逐条拆分" } else { '；部分刊物禁止合并注号，请对照目标刊物确认（说明性注释可忽略此提醒）' }
            $lintWarnings.Add("$($mergedNotes.Count) 条脚注可能含多条文献（并注）$mergedAdvice：$(($mergedNotes | Select-Object -First 3) -join ' ／ ')")
        }

        if ($citation -and $citation.noteMarker) {
            $beforeJournal = $citation.noteMarker -eq 'before-punctuation'
            $markerViolations = @()
            $paragraphsWithRefs = $body.SelectNodes('.//w:p[.//w:footnoteReference]', $ns)
            foreach ($paragraph in $paragraphsWithRefs) {
                $builder = [System.Text.StringBuilder]::new()
                $streamNodes = $paragraph.SelectNodes('.//w:t[not(ancestor::w:del or ancestor::w:moveFrom or ancestor::w:sdt or ancestor::w:txbxContent)] | .//w:footnoteReference[not(ancestor::w:del or ancestor::w:moveFrom or ancestor::w:txbxContent)]', $ns)
                foreach ($node in $streamNodes) {
                    if ($node.LocalName -eq 't') { [void]$builder.Append($node.InnerText) } else { [void]$builder.Append([char]1) }
                }
                $stream = $builder.ToString()
                foreach ($hit in [regex]::Matches($stream, [string][char]1)) {
                    $index = $hit.Index
                    if ($index -eq 0) { continue }
                    $previous = [string]$stream[$index - 1]
                    if ($previous -ceq [string][char]1) { continue }
                    $isViolation = $false
                    if ($beforeJournal) {
                        if ($previous -match '[。，、；：？！]') { $isViolation = $true }
                    } elseif ($index + 1 -lt $stream.Length) {
                        $next = [string]$stream[$index + 1]
                        if ($next -cne [string][char]1 -and $previous -match '[0-9A-Za-z㐀-鿿]' -and $next -match '[。，、；：？！]') {
                            $isViolation = $true
                        }
                    }
                    if ($isViolation) {
                        $start = [Math]::Max(0, $index - 12)
                        $length = [Math]::Min($stream.Length - $start, 25)
                        $markerViolations += $stream.Substring($start, $length).Replace([string][char]1, '※')
                    }
                }
            }
            if ($markerViolations.Count -gt 0) {
                $examples = ($markerViolations | Select-Object -First 3) -join ' ／ '
                if ($beforeJournal) {
                    $markerMessage = "检测到 $($markerViolations.Count) 处注号出现在标点之后（※为注号位置）。$($journalEntry.name)要求正文注号置于标点之前"
                    if ($journalEntry.id -eq 'wsz') { $markerMessage += '；注意该刊独立引文的注号反而在标点之后，被报告位置若处于独立引文中可忽略' }
                    $lintWarnings.Add("$markerMessage：$examples")
                } else {
                    $lintWarnings.Add("检测到 $($markerViolations.Count) 处注号疑似置于标点之前（※为注号位置）。$($journalEntry.name)要求注号统一置于标点之后，请人工核对：$examples")
                }
            }
        }

        if ($citation -and $citation.traditionalCharacters) {
            $bodyText = (($body.SelectNodes('.//w:t[not(ancestor::w:del or ancestor::w:moveFrom or ancestor::w:sdt or ancestor::w:txbxContent)]', $ns) | ForEach-Object InnerText) -join '')
            $footnoteText = (($footnotes | ForEach-Object { Get-NoteText $_ $ns }) -join ' ')
            $allText = (@($bodyText, $footnoteText) | Where-Object { $_ }) -join ' '
            $simplifiedHits = [regex]::Matches($allText, '[们这会说国书发学为现历观汉时间义与长开]')
            if ($simplifiedHits.Count -gt 0) {
                $firstIndex = $simplifiedHits[0].Index
                $start = [Math]::Max(0, $firstIndex - 10)
                $length = [Math]::Min($allText.Length - $start, 21)
                $lintWarnings.Add("检测到约 $($simplifiedHits.Count) 处简体字。$($journalEntry.name)要求标准繁体字，且明确警示勿用简繁转换工具简单转换，请自行转换并逐字校对。首见：…$($allText.Substring($start, $length))…")
            }
        }

        if ($null -eq $body.SelectSingleNode('w:sectPr', $ns)) {
            [void]$body.AppendChild($main.CreateElement('w', 'sectPr', $word))
        }
        $sections = $body.SelectNodes('.//w:sectPr[not(ancestor::w:pPrChange or ancestor::w:sectPrChange or ancestor::w:del or ancestor::w:moveFrom or ancestor::w:txbxContent)]', $ns)
        foreach ($section in $sections) { Set-Section $section $ns ($footnotes.Count -gt 0) }
        Save-Part $zip $mainName $main
    } finally { $zip.Dispose() }
    [IO.File]::Move($scratch, $destination)
} finally {
    if ([IO.File]::Exists($scratch)) { [IO.File]::Delete($scratch) }
}

if ($lintWarnings.Count -gt 0) {
    Write-Host ''
    Write-Host '---- 引注核对提醒（只报告，未改动任何文字） ----'
    foreach ($warning in $lintWarnings) { Write-Host "· $warning" }
    Write-Host '以上为机械检测，可能有误报或漏报；著录格式请对照 references/citation-rules.md 与该刊规范全文逐条人工核对。'
    Write-Host ''
}

[pscustomobject]@{
    OutputPath = $destination
    JournalId = $journalEntry.id
    JournalName = $journalEntry.name
    Sections = $sections.Count
    Footnotes = $footnotes.Count
    ParagraphsByRole = $roleCounts
    CitationWarnings = @($lintWarnings)
}
