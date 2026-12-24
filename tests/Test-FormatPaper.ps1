[CmdletBinding()]
param([string]$SamplePath, [string]$SampleOutput)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$formatter = Join-Path $PSScriptRoot '../scripts/Format-Paper.ps1'
$word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$opc = 'http://schemas.openxmlformats.org/package/2006/relationships'
$work = Join-Path ([IO.Path]::GetTempPath()) ('paper-test-' + [guid]::NewGuid())

function Assert($condition, [string]$message) {
    if (-not $condition) { throw $message }
}

function Test-Failure([scriptblock]$operation, [string]$expected) {
    try { & $operation | Out-Null } catch {
        Assert ($_.Exception.Message.Contains($expected)) "预期错误：$expected；实际错误：$_"
        return
    }
    throw "预期失败：$expected"
}

function Read-Parts($path) {
    $parts = @{}
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        foreach ($entry in $zip.Entries) {
            $reader = [IO.StreamReader]::new($entry.Open())
            try { $parts[$entry.FullName] = $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
    } finally { $zip.Dispose() }
    return $parts
}

function Make-UnsignedDocx($path) {
    $content = @{
        '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'
        '_rels/.rels' = "<Relationships xmlns=`"$opc`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
        'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$opc`"><Relationship Id=`"rId1`" Type=`"$office/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId2`" Type=`"$office/footnotes`" Target=`"footnotes.xml`"/><Relationship Id=`"rId3`" Type=`"$office/footer`" Target=`"footer1.xml`"/><Relationship Id=`"rId4`" Type=`"$office/endnotes`" Target=`"endnotes.xml`"/></Relationships>"
        'word/styles.xml' = "<w:styles xmlns:w=`"$word`"><w:style w:type=`"paragraph`" w:styleId=`"heading`"><w:name w:val=`"Heading 1`"/></w:style><w:style w:type=`"paragraph`" w:styleId=`"derived`"><w:name w:val=`"custom`"/><w:basedOn w:val=`"heading`"/></w:style><w:style w:type=`"paragraph`" w:styleId=`"quote`"><w:name w:val=`"Quote`"/></w:style></w:styles>"
        'word/footer1.xml' = "<w:ftr xmlns:w=`"$word`"><w:p><w:r><w:t>原稿页脚</w:t></w:r></w:p></w:ftr>"
        'word/document.xml' = @"
<w:document xmlns:w="$word" xmlns:r="$office"><w:body>
<w:p><w:r><w:t>测试论文的标题</w:t></w:r></w:p>
<w:p><w:r><w:t>摘  要：内容</w:t></w:r></w:p>
<w:p><w:r><w:t>关键词：学术</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="derived"/></w:pPr><w:r><w:t>已有标题样式</w:t></w:r></w:p>
<w:p><w:pPr><w:spacing w:afterLines="100" w:afterAutospacing="1"/><w:ind w:hanging="200"/></w:pPr><w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/><w:i/></w:rPr><w:t>正文示例。</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r><w:r><w:t>后续论述</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="3"/></w:r><w:r><w:t>，需要核对。</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="1"/></w:r><w:del w:id="3" w:author="A"><w:r><w:delText>原修订</w:delText></w:r></w:del></w:p>
<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>表内内容</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
<w:p><w:r><w:t>图 1：示例</w:t></w:r></w:p>
<w:p><w:r><w:t>（一）二级标题</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="quote"/></w:pPr><w:r><w:t>独立引文示例。</w:t></w:r></w:p>
<w:p><w:r><w:t>参考文献</w:t></w:r></w:p>
<w:p><w:r><w:t>保留文献条目。</w:t></w:r></w:p>
<w:sectPr><w:footerReference w:type="default" r:id="rId3"/><w:footnotePr><w:numFmt w:val="decimal"/><w:numRestart w:val="eachSect"/></w:footnotePr><w:pgSz w:w="16000" w:h="11000" w:orient="landscape"/><w:cols w:num="2" w:equalWidth="0" w:sep="1"><w:col w:w="6100" w:space="600"/><w:col w:w="6420"/></w:cols><w:docGrid w:linePitch="300"/></w:sectPr>
</w:body></w:document>
"@
        'word/footnotes.xml' = @"
<w:footnotes xmlns:w="$word"><w:footnote w:id="-1" w:type="separator"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>原来的脚注。</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>张三：《测试著作》，北京：测试出版社，2020年。</w:t></w:r></w:p></w:footnote><w:footnote w:id="4"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>李四：《甲书》，北京：甲出版社，2020年，第3—5页；王五：《乙书》，上海：乙出版社，2021年，第7页。</w:t></w:r></w:p></w:footnote></w:footnotes>
"@
        'word/endnotes.xml' = @"
<w:endnotes xmlns:w="$word"><w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t>原尾注。</w:t></w:r></w:p></w:endnote></w:endnotes>
"@
    }
    $zip = [IO.Compression.ZipFile]::Open($path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($item in $content.GetEnumerator()) {
            $writer = [IO.StreamWriter]::new($zip.CreateEntry($item.Key).Open())
            try { $writer.Write($item.Value) } finally { $writer.Dispose() }
        }
    } finally { $zip.Dispose() }
}

function Get-WordNamespace($xml) {
    $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
    $ns.AddNamespace('w', $word)
    return ,$ns
}

function Assert-Unchanged($before, $after) {
    Assert (($before.Keys | Sort-Object) -join ',' -ceq (($after.Keys | Sort-Object) -join ',')) '部件清单发生变化'
    foreach ($key in $before.Keys) {
        if ($key -in @('word/document.xml', 'word/footnotes.xml')) { continue }
        Assert ($before[$key] -ceq $after[$key]) "非排版部件发生变化：$key"
    }
    foreach ($key in @('word/document.xml', 'word/footnotes.xml')) {
        if (-not $before.ContainsKey($key)) { continue }
        [xml]$original = $before[$key]
        [xml]$formatted = $after[$key]
        $ns = Get-WordNamespace $original
        $preserve = '//w:t | //w:delText | //w:instrText | //w:footnoteReference | //w:footnoteRef | //w:endnoteReference | //w:footnote/@w:id | //w:commentReference | //w:tbl | //w:drawing | //w:del'
        $left = ($original.SelectNodes($preserve, $ns) | ForEach-Object OuterXml) -join "`n"
        $right = ($formatted.SelectNodes($preserve, $ns) | ForEach-Object OuterXml) -join "`n"
        Assert ($left -ceq $right) "文字、注号或文稿结构发生变化：$key"
    }
}

function Assert-WordValue($xml, $ns, [string]$path, [string]$expected, [string]$id) {
    $actual = $xml.SelectSingleNode($path, $ns).Value
    Assert ($actual -ceq $expected) "$id $path 实际为 $actual，预期为 $expected"
}

function Assert-JournalProfile($id, $parts, $ns) {
    [xml]$main = $parts['word/document.xml']
    [xml]$notes = $parts['word/footnotes.xml']
    $sect = '//w:sectPr'
    Assert-WordValue $main $ns "$sect/w:pgSz/@w:w" 16838 $id
    Assert-WordValue $main $ns "$sect/w:pgSz/@w:h" 11906 $id
    foreach ($side in 'top', 'right', 'bottom', 'left') {
        Assert-WordValue $main $ns "$sect/w:pgMar/@w:$side" 1440 $id
    }
    $singleColumn = $id -in @('lsjx', 'gdwm')
    $columnCount = if ($singleColumn) { 1 } else { 2 }
    Assert-WordValue $main $ns "$sect/w:cols/@w:num" $columnCount $id
    $columnDefinitions = if ($singleColumn) { 0 } else { 2 }
    Assert ($main.SelectNodes("$sect/w:cols/w:col", $ns).Count -eq $columnDefinitions) "$id 分栏宽度设置错误"
    $columnSeparator = $main.SelectSingleNode("$sect/w:cols/@w:sep", $ns)
    Assert (($null -eq $columnSeparator) -eq $singleColumn) "$id 分栏分隔线设置错误"

    $bodyPath = '//w:body/w:p[5]'
    $bodySize = if ($id -in @('wsz', 'shilin', 'gdwm')) { 21 } else { 24 }
    $bodyLine = switch ($id) {
        'shilin' { 240 }
        'wsz' { 276 }
        default { 360 }
    }
    Assert-WordValue $main $ns "$bodyPath/w:pPr/w:spacing/@w:line" $bodyLine $id
    Assert-WordValue $main $ns "$bodyPath/w:pPr/w:spacing/@w:lineRule" auto $id
    Assert-WordValue $main $ns "$bodyPath/w:r[1]/w:rPr/w:sz/@w:val" $bodySize $id
    Assert-WordValue $main $ns "$bodyPath/w:r[1]/w:rPr/w:rFonts/@w:eastAsia" 宋体 $id

    $headingParagraphs = 1,4,7
    $headingSizes = if ($id -eq 'shilin') { 44,28,21 } else { 36,28,24 }
    $headingFont = if ($id -eq 'shilin') { '宋体' } else { '黑体' }
    for ($i = 0; $i -lt $headingParagraphs.Count; $i++) {
        $headingPath = "//w:body/w:p[$($headingParagraphs[$i])]"
        $strongHeading = $id -eq 'shilin' -and $i -lt 2
        $alignment = if ($i -eq 0 -or $strongHeading) { 'center' } else { 'left' }
        Assert-WordValue $main $ns "$headingPath/w:r/w:rPr/w:rFonts/@w:eastAsia" $headingFont $id
        Assert-WordValue $main $ns "$headingPath/w:r/w:rPr/w:sz/@w:val" $headingSizes[$i] $id
        Assert-WordValue $main $ns "$headingPath/w:pPr/w:jc/@w:val" $alignment $id
        Assert-WordValue $main $ns "$headingPath/w:pPr/w:spacing/@w:lineRule" auto $id
        if ($strongHeading) { Assert-WordValue $main $ns "$headingPath/w:r/w:rPr/w:b/@w:val" 1 $id }
    }

    $quotePath = '//w:body/w:p[8]'
    Assert-WordValue $main $ns "$quotePath/w:r/w:rPr/w:rFonts/@w:eastAsia" 楷体 $id
    Assert-WordValue $main $ns "$quotePath/w:r/w:rPr/w:sz/@w:val" $bodySize $id
    if ($id -in @('shilin', 'wsz')) {
        $quoteFirst = if ($id -eq 'shilin') { 420 } else { 0 }
        Assert-WordValue $main $ns "$quotePath/w:pPr/w:ind/@w:left" 420 $id
        Assert-WordValue $main $ns "$quotePath/w:pPr/w:ind/@w:right" 0 $id
        Assert-WordValue $main $ns "$quotePath/w:pPr/w:ind/@w:firstLine" $quoteFirst $id
        Assert-WordValue $main $ns "$quotePath/w:pPr/w:spacing/@w:before" 0 $id
        Assert-WordValue $main $ns "$quotePath/w:pPr/w:spacing/@w:after" 0 $id
    }
    if ($id -eq 'wenshi') {
        Assert-WordValue $main $ns "$quotePath/w:pPr/w:ind/@w:left" 480 $id
        Assert-WordValue $main $ns "$quotePath/w:pPr/w:ind/@w:right" 0 $id
        Assert-WordValue $main $ns "$quotePath/w:pPr/w:ind/@w:firstLine" 480 $id
    }
    $abstractIndent = [string]($bodySize * 20)
    Assert-WordValue $main $ns '//w:body/w:p[2]/w:r/w:rPr/w:rFonts/@w:eastAsia' 仿宋 $id
    Assert-WordValue $main $ns '//w:body/w:p[2]/w:pPr/w:ind/@w:left' $abstractIndent $id
    Assert-WordValue $main $ns '//w:body/w:p[2]/w:pPr/w:ind/@w:right' $abstractIndent $id
    Assert-WordValue $main $ns '//w:body/w:p[2]/w:pPr/w:ind/@w:firstLine' $abstractIndent $id
    $captionPath = '//w:body/w:p[6]'
    $captionSize = if ($id -in @('shilin', 'tsinghua')) { 18 } else { 21 }
    $captionFont = if ($id -eq 'tsinghua') { '黑体' } else { '宋体' }
    Assert-WordValue $main $ns "$captionPath/w:r/w:rPr/w:sz/@w:val" $captionSize $id
    Assert-WordValue $main $ns "$captionPath/w:r/w:rPr/w:rFonts/@w:eastAsia" $captionFont $id
    if ($id -eq 'shilin') {
        Assert-WordValue $main $ns "$captionPath/w:r/w:rPr/w:b/@w:val" 1 $id
        Assert-WordValue $main $ns "$captionPath/w:pPr/w:jc/@w:val" center $id
    }

    $noteRestart = if ($id -eq 'zgsh') { 'eachSect' } else { 'eachPage' }
    $noteNumber = if ($id -eq 'zgsh') { 'decimal' } else { 'decimalEnclosedCircleChinese' }
    Assert-WordValue $main $ns "$sect/w:footnotePr/w:numRestart/@w:val" $noteRestart $id
    Assert-WordValue $main $ns "$sect/w:footnotePr/w:numFmt/@w:val" $noteNumber $id
    $notePath = '//w:footnote[@w:id="2"]/w:p'
    $noteFont = if ($id -eq 'zgshkx') { '仿宋' } else { '宋体' }
    $noteSize = if ($id -eq 'zgshkx') { 21 } else { 18 }
    $noteHang = if ($id -eq 'zgshkx') { '336' } else { '288' }
    Assert-WordValue $notes $ns "$notePath/w:r[w:t]/w:rPr/w:rFonts/@w:eastAsia" $noteFont $id
    Assert-WordValue $notes $ns "$notePath/w:r[w:t]/w:rPr/w:sz/@w:val" $noteSize $id
    Assert-WordValue $notes $ns "$notePath/w:pPr/w:ind/@w:hanging" $noteHang $id
    Assert-WordValue $notes $ns "$notePath/w:pPr/w:tabs/w:tab/@w:pos" $noteHang $id
    Assert-WordValue $notes $ns "$notePath/w:pPr/w:spacing/@w:line" 276 $id
    Assert-WordValue $notes $ns "$notePath/w:pPr/w:spacing/@w:lineRule" auto $id
}

Assert ([IO.Directory]::Exists([IO.Path]::GetTempPath())) '找不到临时目录'
[void][IO.Directory]::CreateDirectory($work)
try {
    $source = Join-Path $work '测试 原稿.docx'
    Make-UnsignedDocx $source
    $hash = (Get-FileHash -LiteralPath $source).Hash
    $result = & $formatter -InputPath $source
    Assert ($result.OutputPath -ceq (Join-Path $work '测试 原稿 - 排版.docx')) '默认输出路径错误'
    Assert ($result.Sections -eq 1 -and $result.Footnotes -eq 3 -and $result.ParagraphsByRole.heading1 -eq 2) '排版统计错误'
    Assert ((Get-FileHash -LiteralPath $source).Hash -eq $hash) '原稿已被改动'
    $before = Read-Parts $source
    $after = Read-Parts $result.OutputPath
    Assert-Unchanged $before $after
    [xml]$main = $after['word/document.xml']
    [xml]$notes = $after['word/footnotes.xml']
    $ns = Get-WordNamespace $main
    Assert ($main.SelectSingleNode('//w:sectPr/w:pgSz/@w:w', $ns).Value -eq '16838') '横向纸张尺寸错误'
    Assert ($main.SelectSingleNode('//w:sectPr/w:pgMar/@w:left', $ns).Value -eq '1800') '页边距错误'
    Assert-WordValue $main $ns '//w:sectPr/w:cols/@w:num' 2 '默认版式'
    Assert ($null -eq $main.SelectSingleNode('//w:sectPr/w:docGrid', $ns)) '未关闭文档网格'
    Assert ($main.SelectSingleNode('//w:sectPr/w:footnotePr/w:numRestart/@w:val', $ns).Value -eq 'eachPage') '脚注未逐页重编'
    Assert ($main.SelectSingleNode('//w:sectPr/w:footnotePr/w:numFmt/@w:val', $ns).Value -eq 'decimalEnclosedCircleChinese') '带圈注号错误'
    Assert ($notes.SelectSingleNode('//w:footnote[@w:id="2"]/w:p/w:pPr/w:spacing/@w:line', $ns).Value -eq '260') '脚注行距错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[1]/*[1]', $ns).LocalName -eq 'pPr') '段落属性顺序错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[1]/w:r/*[1]', $ns).LocalName -eq 'rPr') '文字属性顺序错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[1]/w:r/w:rPr/w:rFonts/@w:eastAsia', $ns).Value -eq '黑体') '标题字体错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[1]/w:r/w:rPr/w:sz/@w:val', $ns).Value -eq '36') '标题字号错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[5]/w:pPr/w:spacing/@w:line', $ns).Value -eq '360') '正文倍数行距错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[5]/w:pPr/w:ind/@w:firstLine', $ns).Value -eq '480') '正文首行缩进错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[5]/w:r[1]/w:rPr/w:rFonts/@w:hint', $ns).Value -eq 'eastAsia') '未设置东亚标点字体提示（hint=eastAsia）'
    Assert ($main.SelectSingleNode('//w:body/w:p[2]/w:r/w:rPr/w:rFonts/@w:eastAsia', $ns).Value -eq '仿宋') '摘要字体应为仿宋'
    Assert ($main.SelectSingleNode('//w:body/w:p[2]/w:pPr/w:ind/@w:left', $ns).Value -eq '480') '摘要左缩进错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[2]/w:pPr/w:ind/@w:right', $ns).Value -eq '480') '摘要右缩进错误'
    Assert ($main.SelectSingleNode('//w:body/w:p[2]/w:pPr/w:ind/@w:firstLine', $ns).Value -eq '480') '摘要首行缩进错误'
    Assert ($notes.SelectSingleNode('//w:footnote[@w:id="2"]/w:p/w:pPr/w:ind/@w:hanging', $ns).Value -eq '288') '脚注悬挂缩进错误'
    Assert ($notes.SelectSingleNode('//w:footnote[@w:id="2"]/w:p/w:pPr/w:ind/@w:left', $ns).Value -eq '288') '脚注左缩进错误'
    Assert ($notes.SelectSingleNode('//w:footnote[@w:id="2"]/w:p/w:pPr/w:tabs/w:tab/@w:pos', $ns).Value -eq '288') '脚注制表位错误'
    Assert ($null -ne $notes.SelectSingleNode('//w:footnote[@w:id="2"]/w:p/w:r[w:tab]', $ns)) '脚注编号后缺少对齐制表符'
    Assert ($notes.SelectSingleNode('//w:footnote[@w:id="2"]/w:p/w:r[w:t]/w:rPr/w:rFonts/@w:hint', $ns).Value -eq 'eastAsia') '脚注未设置东亚标点字体提示'
    Assert ($null -eq $main.SelectSingleNode('//w:body/w:p[5]/w:pPr/w:spacing/@w:afterLines', $ns)) '遗留段后行数未清除'
    Assert ($null -eq $main.SelectSingleNode('//w:body/w:p[5]/w:r/w:rPr/w:rFonts/@w:asciiTheme', $ns)) '遗留主题字体未清除'
    Assert ($null -ne $main.SelectSingleNode('//w:body/w:p[5]/w:r/w:rPr/w:i', $ns)) '斜体丢失'
    Assert ($null -eq $main.SelectSingleNode('//w:body/w:p[last()]/w:pPr', $ns)) '参考文献条目被排版'

    $profile = Join-Path $work '投稿设置.json'
    $customOutput = Join-Path $work '自定义.docx'
    Set-Content -LiteralPath $profile -Encoding UTF8 -Value '{"page":{"leftMm":30},"roles":{"heading1":{"sizePt":15,"latin":"Arial"}},"footnoteNumbering":"preserve"}'
    & $formatter $source $customOutput -ProfilePath $profile | Out-Null
    [xml]$custom = (Read-Parts $customOutput)['word/document.xml']
    Assert ($custom.SelectSingleNode('//w:sectPr/w:footnotePr/w:numRestart/@w:val', $ns).Value -eq 'eachSect') '未保留原有注号重编设定'
    Assert ($custom.SelectSingleNode('//w:body/w:p[4]/w:r/w:rPr/w:sz/@w:val', $ns).Value -eq '30') '标题字号未覆盖'
    Assert ($custom.SelectSingleNode('//w:body/w:p[4]/w:r/w:rPr/w:rFonts/@w:ascii', $ns).Value -eq 'Arial') '不能覆盖角色继承的字体'
    Assert ($custom.SelectSingleNode('//w:sectPr/w:pgMar/@w:left', $ns).Value -eq '1701') '自定义页边距错误'
    Test-Failure { & $formatter $source } '不会覆盖'
    Test-Failure { & $formatter $source $source } '不会覆盖'
    Set-Content -LiteralPath $profile -Encoding UTF8 -Value '{"paragraph":{"typo":8}}'
    Test-Failure { & $formatter $source $customOutput -ProfilePath $profile } '未知版式字段'
    Set-Content -LiteralPath $profile -Encoding UTF8 -Value '{"page":{"leftMm":200,"rightMm":200}}'
    $invalidOutput = Join-Path $work '不会生成.docx'
    Test-Failure { & $formatter $source $invalidOutput -ProfilePath $profile } '纸张尺寸必须大于对应边距之和'
    Assert (-not [IO.File]::Exists($invalidOutput)) '排版失败后残留输出'
    Assert (@(Get-ChildItem -LiteralPath $work -Filter '*.tmp' -Force).Count -eq 0) '排版失败后残留临时文件'
    'PASS: synthetic DOCX, optional profile, content preservation, no overwrite and failed-write cleanup'

    $catalog = Get-Content -LiteralPath (Join-Path $PSScriptRoot '../profiles/journals.json') -Encoding UTF8 -Raw | ConvertFrom-Json
    $listed = @(& $formatter -ListJournals)
    Assert ($listed.Count -eq 24 -and @($listed.Id | Select-Object -Unique).Count -eq 24) '版式清单数量或代号错误'
    foreach ($entry in $catalog.profiles) {
        $journalResult = & $formatter $source -Journal $entry.name
        Assert ($journalResult.JournalId -ceq $entry.id -and $journalResult.JournalName -ceq $entry.name) '按刊名查询错误'
        Assert ($journalResult.OutputPath -ceq (Join-Path $work "测试 原稿 - $($entry.id) 排版.docx")) '期刊输出路径错误'
        $journalParts = Read-Parts $journalResult.OutputPath
        Assert-Unchanged $before $journalParts
        Assert-JournalProfile $entry.id $journalParts $ns
    }
    Test-Failure { & $formatter $source -Journal '不存在的期刊' } '-ListJournals'
    $combinedOutput = Join-Path $work '期刊及覆盖.docx'
    Set-Content -LiteralPath $profile -Encoding UTF8 -Value '{"roles":{"title":{"sizePt":24,"bold":true}},"footnoteNumbering":"decimal-continuous"}'
    $combined = & $formatter $source $combinedOutput -Journal '《北京大学学报(哲学社会科学版)》' -ProfilePath $profile
    [xml]$combinedMain = (Read-Parts $combinedOutput)['word/document.xml']
    Assert ($combined.JournalId -eq 'pku') '未识别带书名号和半角括号的刊名别名'
    Assert ($combinedMain.SelectSingleNode('//w:body/w:p[1]/w:r/w:rPr/w:sz/@w:val', $ns).Value -eq '48') '自定义字号未覆盖期刊预设'
    Assert ($combinedMain.SelectSingleNode('//w:body/w:p[1]/w:r/w:rPr/w:b/@w:val', $ns).Value -eq '1') '自定义字重未覆盖期刊预设'
    Assert ($combinedMain.SelectSingleNode('//w:body/w:p[5]/w:pPr/w:spacing/@w:line', $ns).Value -eq '360') '覆盖后丢失未指定的期刊正文行距'
    Assert ($combinedMain.SelectSingleNode('//w:sectPr/w:footnotePr/w:numFmt/@w:val', $ns).Value -eq 'decimal') '自定义脚注格式未覆盖期刊预设'
    Set-Content -LiteralPath $profile -Encoding UTF8 -Value '{"page":{"singleColumn":false}}'
    $columnsOverride = & $formatter $source (Join-Path $work '保留分栏.docx') -Journal 'gdwm' -ProfilePath $profile
    [xml]$columnsMain = (Read-Parts $columnsOverride.OutputPath)['word/document.xml']
    Assert-WordValue $columnsMain $ns '//w:sectPr/w:cols/@w:num' 2 '自定义分栏'
    $alias = & $formatter $source (Join-Path $work '别名.docx') -Journal 'LISHI-YANJIU'
    Assert ($alias.JournalId -eq 'lsyj') '未识别英文别名'
    'PASS: all 24 A4 submission presets, journal-specific formatting, columns, aliases and profile precedence'

    $defaultWarnings = @($result.CitationWarnings)
    Assert ($defaultWarnings.Count -eq 4) "默认版式应报告 4 类通用提醒，实际 $($defaultWarnings.Count)：$($defaultWarnings -join '|')"
    Assert (@($defaultWarnings | Where-Object { $_ -match '尾注' }).Count -eq 1) '未报告尾注'
    Assert (@($defaultWarnings | Where-Object { $_ -match '参考文献' }).Count -eq 1) '未报告参考文献节'
    Assert (@($defaultWarnings | Where-Object { $_ -match '页码' -and $_ -match '测试著作' }).Count -eq 1) '未报告缺页码脚注'
    Assert (@($defaultWarnings | Where-Object { $_ -match '并注' -and $_ -match '甲书' }).Count -eq 1) '未报告并注脚注'
    Assert (@($defaultWarnings | Where-Object { $_ -match '标点' }).Count -eq 0) '未指定期刊时不应检查注号位置'
    Assert (@($defaultWarnings | Where-Object { $_ -match '简体' }).Count -eq 0) '未指定期刊时不应检查简体字'

    $lintAfter = & $formatter $source (Join-Path $work 'lint-after.docx') -Journal 'lsyj'
    $afterWarnings = @($lintAfter.CitationWarnings)
    Assert (@($afterWarnings | Where-Object { $_ -match '注号疑似置于标点之前' -and $_ -match '1 处' }).Count -eq 1) "标点后刊物注号位置检查错误：$($afterWarnings -join '|')"
    Assert (@($afterWarnings | Where-Object { $_ -match '后续论述※，' }).Count -eq 1) '注号位置提醒未给出上下文'

    $lintBefore = & $formatter $source (Join-Path $work 'lint-before.docx') -Journal 'wenshi'
    $beforeWarnings = @($lintBefore.CitationWarnings)
    Assert (@($beforeWarnings | Where-Object { $_ -match '注号出现在标点之后' -and $_ -match '1 处' }).Count -eq 1) "标点前刊物注号位置检查错误：$($beforeWarnings -join '|')"
    Assert (@($beforeWarnings | Where-Object { $_ -match '简体字' }).Count -eq 1) '繁体刊物未报告简体字'

    $lintWsz = & $formatter $source (Join-Path $work 'lint-wsz.docx') -Journal 'wsz'
    Assert (@(@($lintWsz.CitationWarnings) | Where-Object { $_ -match '独立引文' }).Count -eq 1) '文史哲注号提醒缺少独立引文例外说明'

    $lintPku = & $formatter $source (Join-Path $work 'lint-pku.docx') -Journal 'pku'
    Assert (@(@($lintPku.CitationWarnings) | Where-Object { $_ -match '文末取消参考文献' }).Count -eq 1) '北大未报告取消参考文献要求'

    $lintZglsdl = & $formatter $source (Join-Path $work 'lint-zglsdl.docx') -Journal 'zglsdl'
    Assert (@(@($lintZglsdl.CitationWarnings) | Where-Object { $_ -match '不用尾注' }).Count -eq 1) '地理论丛未报告不用尾注'

    $lintZhwslc = & $formatter $source (Join-Path $work 'lint-zhwslc.docx') -Journal 'zhwslc'
    Assert (@(@($lintZhwslc.CitationWarnings) | Where-Object { $_ -match '明确不采用合并注号' }).Count -eq 1) '中华文史论丛未报告禁止并注'
    Assert (@(@($lintZhwslc.CitationWarnings) | Where-Object { $_ -match '简体字' }).Count -eq 1) '中华文史论丛未报告简体字'

    $edgeDoc = Join-Path $work '边界测试.docx'
    $edgeContent = @{
        '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'
        '_rels/.rels' = "<Relationships xmlns=`"$opc`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
        'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$opc`"><Relationship Id=`"rId1`" Type=`"$office/footnotes`" Target=`"footnotes.xml`"/></Relationships>"
        'word/document.xml' = @"
<w:document xmlns:w="$word"><w:body>
<w:p><w:r><w:t>古籍考訂</w:t></w:r></w:p>
<w:p><w:r><w:t>段尾句號後出注。</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r></w:p>
<w:p><w:r><w:t>参考文献</w:t></w:r></w:p>
<w:p><w:r><w:t>未排條目。</w:t></w:r></w:p>
<w:p><w:r><w:t>附录</w:t></w:r></w:p>
<w:p><w:r><w:t>附錄正文。</w:t></w:r></w:p>
<w:sectPr/>
</w:body></w:document>
"@
        'word/footnotes.xml' = @"
<w:footnotes xmlns:w="$word"><w:footnote w:id="-1" w:type="separator"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>学术文献，时间待考。</w:t></w:r></w:p></w:footnote></w:footnotes>
"@
    }
    $edgeZip = [IO.Compression.ZipFile]::Open($edgeDoc, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($item in $edgeContent.GetEnumerator()) {
            $writer = [IO.StreamWriter]::new($edgeZip.CreateEntry($item.Key).Open())
            try { $writer.Write($item.Value) } finally { $writer.Dispose() }
        }
    } finally { $edgeZip.Dispose() }

    $edgeWenshi = & $formatter $edgeDoc (Join-Path $work 'edge-wenshi.docx') -Journal 'wenshi'
    $edgeWenshiWarnings = @($edgeWenshi.CitationWarnings)
    Assert (@($edgeWenshiWarnings | Where-Object { $_ -match '注号出现在标点之后' -and $_ -match '段尾句號後出注。※' }).Count -eq 1) "段尾注号位置未检出：$($edgeWenshiWarnings -join '|')"
    Assert (@($edgeWenshiWarnings | Where-Object { $_ -match '简体字' -and $_ -match '学术文献' }).Count -eq 1) "脚注中的简体字未检出：$($edgeWenshiWarnings -join '|')"
    [xml]$edgeMain = (Read-Parts $edgeWenshi.OutputPath)['word/document.xml']
    Assert ($null -eq $edgeMain.SelectSingleNode('//w:body/w:p[4]/w:pPr', $ns)) '参考文献条目不应被排版'
    Assert ($edgeMain.SelectSingleNode('//w:body/w:p[5]/w:r/w:rPr/w:rFonts/@w:eastAsia', $ns).Value -eq '黑体') '参考文献后的附录标题未恢复排版'
    Assert ($edgeMain.SelectSingleNode('//w:body/w:p[6]/w:r/w:rPr/w:rFonts/@w:eastAsia', $ns).Value -eq '宋体') '参考文献后的附录正文未恢复排版'

    $edgeLsyj = & $formatter $edgeDoc (Join-Path $work 'edge-lsyj.docx') -Journal 'lsyj'
    Assert (@(@($edgeLsyj.CitationWarnings) | Where-Object { $_ -match '注号' }).Count -eq 0) '标点后刊物不应误报段尾合法注号'

    $absDoc = Join-Path $work '摘要与脚注空格测试.docx'
    $absContent = @{
        '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'
        '_rels/.rels' = "<Relationships xmlns=`"$opc`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
        'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$opc`"><Relationship Id=`"rId1`" Type=`"$office/footnotes`" Target=`"footnotes.xml`"/></Relationships>"
        'word/document.xml' = @"
<w:document xmlns:w="$word"><w:body>
<w:p><w:r><w:t>论文标题</w:t></w:r></w:p>
<w:p><w:r><w:t>【内容提要】本文考察“近代史”与——制度变迁……</w:t></w:r></w:p>
<w:p><w:r><w:t>【关键词】历史研究；制度</w:t></w:r></w:p>
<w:p><w:r><w:t>正文段落。</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r></w:p>
<w:sectPr/>
</w:body></w:document>
"@
        'word/footnotes.xml' = @"
<w:footnotes xmlns:w="$word"><w:footnote w:id="-1" w:type="separator"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> 参见张三：《测试著作》，北京：测试出版社，2020年，第12页。</w:t></w:r></w:p></w:footnote></w:footnotes>
"@
    }
    $absZip = [IO.Compression.ZipFile]::Open($absDoc, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($item in $absContent.GetEnumerator()) {
            $writer = [IO.StreamWriter]::new($absZip.CreateEntry($item.Key).Open())
            try { $writer.Write($item.Value) } finally { $writer.Dispose() }
        }
    } finally { $absZip.Dispose() }
    $absOut = & $formatter $absDoc (Join-Path $work 'abs-lsyj.docx') -Journal 'lsyj'
    $absParts = Read-Parts $absOut.OutputPath
    [xml]$absMain = $absParts['word/document.xml']
    [xml]$absNotes = $absParts['word/footnotes.xml']
    Assert ($absMain.SelectSingleNode('//w:body/w:p[2]/w:r/w:rPr/w:rFonts/@w:eastAsia', $ns).Value -eq '仿宋') '【内容提要】未识别为仿宋摘要'
    Assert ($absMain.SelectSingleNode('//w:body/w:p[2]/w:pPr/w:ind/@w:firstLine', $ns).Value -eq '480') '【内容提要】未设置首行缩进 2 字'
    Assert ($absMain.SelectSingleNode('//w:body/w:p[3]/w:r/w:rPr/w:rFonts/@w:eastAsia', $ns).Value -eq '仿宋') '【关键词】未识别为仿宋关键词'
    Assert ($absNotes.SelectSingleNode('//w:footnote[@w:id="2"]/w:p/w:r[w:t]/w:t', $ns).InnerText -ceq '参见张三：《测试著作》，北京：测试出版社，2020年，第12页。') '脚注编号后前导空格未规范为制表符对齐'
    Assert ($null -ne $absNotes.SelectSingleNode('//w:footnote[@w:id="2"]/w:p/w:r[w:tab]', $ns)) '脚注缺少对齐制表符'
    'PASS: citation lint warnings for markers, endnotes, references, missing pages, merged notes and simplified characters'

    if ($SamplePath) {
        if (-not $SampleOutput) { $SampleOutput = Join-Path $work '排版样稿.docx' }
        $oldHash = (Get-FileHash -LiteralPath $SamplePath).Hash
        $sample = & $formatter -InputPath $SamplePath -OutputPath $SampleOutput -Journal 'shilin'
        Assert ((Get-FileHash -LiteralPath $SamplePath).Hash -eq $oldHash) '样稿原件已被改动'
        Assert-Unchanged (Read-Parts $SamplePath) (Read-Parts $sample.OutputPath)
        Assert ($sample.Footnotes -gt 0 -and $sample.ParagraphsByRole.title -eq 2 -and $sample.ParagraphsByRole.heading1 -eq 4) '样稿段落识别或脚注检查失败'
        "PASS: sample DOCX; journal=$($sample.JournalId); source SHA256=$oldHash; sections=$($sample.Sections); footnotes=$($sample.Footnotes); roles=$($sample.ParagraphsByRole | ConvertTo-Json -Compress); output=$($sample.OutputPath)"
    }
} finally {
    Remove-Item -LiteralPath $work -Recurse -Force
}
