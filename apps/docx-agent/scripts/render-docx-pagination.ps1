param(
  [Parameter(Mandatory = $true)][string]$InputPath,
  [Parameter(Mandatory = $true)][string]$OutputJson,
  [Parameter(Mandatory = $true)][string]$PdfPath
)

$ErrorActionPreference = 'Stop'
$InputPath = [IO.Path]::GetFullPath($InputPath)
$OutputJson = [IO.Path]::GetFullPath($OutputJson)
$PdfPath = [IO.Path]::GetFullPath($PdfPath)

$wdExportFormatPDF = 17
$wdStatisticPages = 2
$wdActiveEndPageNumber = 3
$wdActiveEndAdjustedPageNumber = 1
$wdCollapseStart = 1
$wdActiveEndSectionNumber = 2
$wdHorizontalPositionRelativeToPage = 5
$wdVerticalPositionRelativeToPage = 6

function Clean-Text([object]$value) {
  if ($null -eq $value) { return '' }
  return (([string]$value) -replace '[\r\a\v]', '').Trim()
}

function Safe-Information([object]$range, [int]$kind) {
  try {
    $value = [int]$range.Information($kind)
    if ($value -lt 0 -or $value -gt 1000000) { return $null }
    return $value
  } catch { return $null }
}

function Safe-Number([object]$value) {
  try {
    if ($null -eq $value) { return $null }
    $number = [double]$value
    if ([double]::IsNaN($number) -or [double]::IsInfinity($number)) { return $null }
    return [math]::Round($number, 2)
  } catch { return $null }
}

function Safe-Property([object]$object, [string]$name) {
  try { return $object.$name } catch { return $null }
}

function Page-Span([object]$document, [object]$range) {
  $start = [int]$range.Start
  $end = [int]$range.End
  # Range.End 不属于当前范围，直接查询可能取到下一段的位置。
  $last = [math]::Max($start, $end - 1)
  $firstPage = Safe-Information ($document.Range($start, $start)) $wdActiveEndPageNumber
  $lastPage = Safe-Information ($document.Range($last, $last)) $wdActiveEndPageNumber
  return @{ startPage = $firstPage; endPage = $lastPage }
}

function Find-ParagraphIndex([object]$paragraphs, [object]$position) {
  if ($null -eq $position) { return $null }
  try { $start = [int]$position } catch { return $null }
  foreach ($paragraph in $paragraphs) {
    try {
      if ($null -ne $paragraph.start -and $null -ne $paragraph.end -and $start -ge [int]$paragraph.start -and $start -lt [int]$paragraph.end) {
        return [int]$paragraph.paragraphIndex
      }
    } catch {}
  }
  return $null
}

function Field-TypeFromCode([string]$code) {
  if ($code -match '(?i)^\s*(REF|PAGEREF|NOTEREF)\b') { return $Matches[1].ToUpperInvariant() }
  if ($code -match '(?i)^\s*([A-Z][A-Z0-9_]*)\b') { return $Matches[1].ToUpperInvariant() }
  return $null
}

function Story-Name([object]$storyType) {
  try { return [string]$storyType } catch { return $null }
}

$word = $null
$document = $null
$options = $null
$savedOptions = @{}
$stage = 'start'
try {
  $stage = 'open-word'
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $word.AutomationSecurity = 3
  $options = $word.Options
  foreach ($name in @('UpdateLinksAtOpen', 'UpdateFieldsAtPrint', 'UpdateLinksAtPrint')) {
    $savedOptions[$name] = $options.$name
    $options.$name = $false
  }
  $stage = 'open-document'
  $document = $word.Documents.Open($InputPath, $false, $true, $false)
  $stage = 'repaginate'
  $document.Repaginate()
  # 等待打印布局完成后再读取各对象页码，避免把打开时的临时单页布局当成最终证据。
  $layoutPages = [int]$document.ComputeStatistics($wdStatisticPages, $false)

  $stage = 'paragraphs'
  $paragraphs = New-Object System.Collections.Generic.List[object]
  for ($i = 1; $i -le $document.Paragraphs.Count; $i++) {
    $paragraph = $document.Paragraphs.Item($i)
    $range = $paragraph.Range
    $text = Clean-Text $range.Text
    $paragraphs.Add([pscustomobject]@{
      paragraphIndex = $i
      text = $text
      style = (Safe-Property $paragraph.Style 'NameLocal')
      outlineLevel = (Safe-Property $paragraph 'OutlineLevel')
      page = (Safe-Information $range $wdActiveEndPageNumber)
      section = (Safe-Information $range $wdActiveEndSectionNumber)
      leftPt = (Safe-Information $range $wdHorizontalPositionRelativeToPage)
      topPt = (Safe-Information $range $wdVerticalPositionRelativeToPage)
      start = (Safe-Property $range 'Start')
      end = (Safe-Property $range 'End')
      inTable = (Safe-Information $range 12)
    })
  }

  $stage = 'bookmarks'
  $bookmarks = New-Object System.Collections.Generic.List[object]
  $document.Bookmarks.ShowHidden = $true
  for ($i = 1; $i -le $document.Bookmarks.Count; $i++) {
    $bookmark = $document.Bookmarks.Item($i)
    $range = $bookmark.Range
    $point = $range.Duplicate
    $point.Collapse($wdCollapseStart)
    $bookmarks.Add([pscustomobject]@{
      name = [string]$bookmark.Name
      text = (Clean-Text $range.Text)
      page = (Safe-Information $point $wdActiveEndPageNumber)
      adjustedPage = (Safe-Information $point $wdActiveEndAdjustedPageNumber)
      story = (Story-Name (Safe-Property $range 'StoryType'))
      paragraphIndex = (Find-ParagraphIndex $paragraphs (Safe-Property $range 'Start'))
      start = (Safe-Property $range 'Start')
      end = (Safe-Property $range 'End')
    })
  }

  $stage = 'fields'
  $fields = New-Object System.Collections.Generic.List[object]
  $fieldKeys = New-Object System.Collections.Generic.HashSet[string]
  for ($i = 1; $i -le $document.Fields.Count; $i++) {
    $field = $document.Fields.Item($i)
    $code = Clean-Text (Safe-Property $field.Code 'Text')
    $result = Clean-Text (Safe-Property $field.Result 'Text')
    $target = $null
    if ($code -match '(?i)^\s*(REF|PAGEREF|NOTEREF)\s+(?:"([^"]+)"|([^\s\\"]+))') {
      $target = if ($Matches[2]) { $Matches[2] } else { $Matches[3] }
    }
    $fields.Add([pscustomobject]@{
      index = $i
      type = [string](Safe-Property $field 'Type')
      fieldType = (Field-TypeFromCode $code)
      story = 'main'
      code = $code
      result = $result
      target = $target
      page = (Safe-Information $field.Result $wdActiveEndPageNumber)
      paragraphIndex = (Find-ParagraphIndex $paragraphs (Safe-Property $field.Result 'Start'))
      start = (Safe-Property $field.Result 'Start')
      end = (Safe-Property $field.Result 'End')
    })
    [void]$fieldKeys.Add(('main:{0}' -f (Safe-Property $field.Result 'Start')))
  }

  # Document.Fields covers the main story. Add header, footer, footnote and
  # text-box fields so cross-reference evidence has an explicit story scope.
  try {
    $storyCount = [int](Safe-Property $document.StoryRanges 'Count')
    for ($storyIndex = 1; $storyIndex -le $storyCount; $storyIndex++) {
      $storyRange = $document.StoryRanges.Item($storyIndex)
      while ($null -ne $storyRange) {
        $storyName = Story-Name (Safe-Property $storyRange 'StoryType')
        if ($storyName -in @('1', 'wdMainTextStory', 'MainTextStory')) {
          $storyRange = Safe-Property $storyRange 'NextStoryRange'
          continue
        }
        $storyFields = Safe-Property $storyRange 'Fields'
        $storyFieldCount = [int](Safe-Property $storyFields 'Count')
        for ($fieldIndex = 1; $fieldIndex -le $storyFieldCount; $fieldIndex++) {
          $field = $storyFields.Item($fieldIndex)
          $code = Clean-Text (Safe-Property $field.Code 'Text')
          $result = Clean-Text (Safe-Property $field.Result 'Text')
          $start = Safe-Property $field.Result 'Start'
          $key = '{0}:{1}' -f $storyName, $start
          if ($fieldKeys.Contains($key)) { continue }
          $target = $null
          if ($code -match '(?i)^\s*(REF|PAGEREF|NOTEREF)\s+(?:"([^"]+)"|([^\s\\"]+))') {
            $target = if ($Matches[2]) { $Matches[2] } else { $Matches[3] }
          }
          $fields.Add([pscustomobject]@{
            index = $fields.Count + 1
            type = [string](Safe-Property $field 'Type')
            fieldType = (Field-TypeFromCode $code)
            story = $storyName
            code = $code
            result = $result
            target = $target
            page = (Safe-Information $field.Result $wdActiveEndPageNumber)
            paragraphIndex = $null
            start = $start
            end = (Safe-Property $field.Result 'End')
          })
          [void]$fieldKeys.Add($key)
        }
        $storyRange = Safe-Property $storyRange 'NextStoryRange'
      }
    }
  } catch {}

  $stage = 'toc'
  $toc = New-Object System.Collections.Generic.List[object]
  for ($i = 1; $i -le $document.TablesOfContents.Count; $i++) {
    $table = $document.TablesOfContents.Item($i)
    $entries = New-Object System.Collections.Generic.List[object]
    $tableRange = $table.Range
    for ($j = 1; $j -le $tableRange.Paragraphs.Count; $j++) {
      $p = $tableRange.Paragraphs.Item($j)
      $start = [Math]::Max([int]$tableRange.Start, [int]$p.Range.Start)
      $end = [Math]::Min([int]$tableRange.End, [int]$p.Range.End)
      if ($end -le $start) { continue }
      $range = $document.Range($start, $end)
      $display = Clean-Text $range.Text
      if (-not $display) { continue }
      $parts = $display -split '\t'
      $label = $null
      $entryText = $display
      if ($parts.Count -gt 1 -and $parts[-1].Trim() -match '^(?:[0-9]+|[ivxlcdm]+)$') {
        $label = $parts[-1].Trim()
        $entryText = ($parts[0..($parts.Count-2)] -join ' ').Trim()
      }
      $targets = New-Object System.Collections.Generic.HashSet[string] ([StringComparer]::OrdinalIgnoreCase)
      for ($k = 1; $k -le $range.Hyperlinks.Count; $k++) {
        $link = $range.Hyperlinks.Item($k)
        if ([int]$link.Range.Start -lt $start -or [int]$link.Range.End -gt $end) { continue }
        $sub = [string](Safe-Property $link 'SubAddress')
        if ($sub -and -not (Safe-Property $link 'Address')) { [void]$targets.Add($sub) }
      }
      # PAGEREF may be nested under the TOC field and absent from Document.Fields.
      for ($k = 1; $k -le $range.Fields.Count; $k++) {
        $field = $range.Fields.Item($k)
        if ([int]$field.Result.Start -lt $start -or [int]$field.Result.End -gt $end) { continue }
        $code = Clean-Text (Safe-Property $field.Code 'Text')
        if ($code -match '(?i)^\s*PAGEREF\s+(?:"([^"]+)"|([^\s\\"]+))') {
          $name = if ($Matches[1]) { $Matches[1] } else { $Matches[2] }
          [void]$targets.Add($name)
        }
      }
      $entries.Add([pscustomobject]@{
        index = $entries.Count + 1
        text = $entryText
        displayText = $display
        pageNumber = $label
        targets = @($targets | ForEach-Object { $_ })
        page = (Safe-Information $range $wdActiveEndPageNumber)
        start = (Safe-Property $range 'Start')
        end = (Safe-Property $range 'End')
      })
    }
    $toc.Add([pscustomobject]@{
      index = $i
      page = (Safe-Information $tableRange $wdActiveEndPageNumber)
      start = $tableRange.Start
      end = $tableRange.End
      entries = $entries.ToArray()
    })
  }

  $stage = 'images'
  $images = New-Object System.Collections.Generic.List[object]
  for ($i = 1; $i -le $document.InlineShapes.Count; $i++) {
    $shape = $document.InlineShapes.Item($i)
    $anchor = $shape.Range
    $images.Add([pscustomobject]@{
      index = $i
      kind = 'inline'
      page = (Safe-Information $anchor $wdActiveEndPageNumber)
      paragraphIndex = (Find-ParagraphIndex $paragraphs (Safe-Property $anchor 'Start'))
      anchorStart = (Safe-Property $anchor 'Start')
      anchorEnd = (Safe-Property $anchor 'End')
      anchorText = (Clean-Text $anchor.Text)
      altText = (Safe-Property $shape 'AlternativeText')
      title = (Safe-Property $shape 'Title')
      leftPt = (Safe-Number (Safe-Information $anchor $wdHorizontalPositionRelativeToPage))
      topPt = (Safe-Number (Safe-Information $anchor $wdVerticalPositionRelativeToPage))
      widthPt = (Safe-Number (Safe-Property $shape 'Width'))
      heightPt = (Safe-Number (Safe-Property $shape 'Height'))
      start = (Safe-Property $anchor 'Start')
      end = (Safe-Property $anchor 'End')
    })
  }
  for ($i = 1; $i -le $document.Shapes.Count; $i++) {
    $shape = $document.Shapes.Item($i)
    $anchor = $shape.Anchor
    $images.Add([pscustomobject]@{
      index = $i
      kind = 'floating'
      page = (Safe-Information $anchor $wdActiveEndPageNumber)
      paragraphIndex = (Find-ParagraphIndex $paragraphs (Safe-Property $anchor 'Start'))
      anchorStart = (Safe-Property $anchor 'Start')
      anchorEnd = (Safe-Property $anchor 'End')
      anchorText = (Clean-Text $anchor.Text)
      altText = (Safe-Property $shape 'AlternativeText')
      title = (Safe-Property $shape 'Title')
      leftPt = (Safe-Number (Safe-Property $shape 'Left'))
      topPt = (Safe-Number (Safe-Property $shape 'Top'))
      widthPt = (Safe-Number (Safe-Property $shape 'Width'))
      heightPt = (Safe-Number (Safe-Property $shape 'Height'))
      start = (Safe-Property $anchor 'Start')
      end = (Safe-Property $anchor 'End')
    })
  }

  $stage = 'table-pagination'
  $tables = New-Object System.Collections.Generic.List[object]
  for ($i = 1; $i -le $document.Tables.Count; $i++) {
    $item = $document.Tables.Item($i)
    $rowHeaders = New-Object System.Collections.Generic.List[object]
    $rowEvidenceComplete = $true
    try {
      for ($j = 1; $j -le $item.Rows.Count; $j++) {
        $row = $item.Rows.Item($j)
        $heading = [int]$row.HeadingFormat
        if ($heading -ne 0 -and $heading -ne -1) { $rowEvidenceComplete = $false }
        $rowHeaders.Add(($heading -eq -1))
      }
      if (!$rowHeaders.Count) { $rowEvidenceComplete = $false }
    } catch { $rowEvidenceComplete = $false }
    $range = $item.Range
    # 表格 Range 的末尾是行结束标记，不是可打印内容。用最后一个单元格的段尾取证。
    $span = @{ startPage = $null; endPage = $null }
    try {
      $cells = $range.Cells
      $lastCell = $cells.Item($cells.Count).Range
      $span = Page-Span $document ($document.Range([int]$range.Start, [int]$lastCell.End - 1))
      # 同行较长的单元格可能延伸到后一页，不能只看最右侧单元格。
      $from = [int]$range.Start
      $to = [int]$range.End
      if ($null -ne $span.endPage) {
        foreach ($p in $paragraphs) {
          if ($p.start -ge $from -and $p.end -le $to -and $p.page -gt $span.endPage) { $span.endPage = $p.page }
        }
      }
    } catch { $span.endPage = $null }
    $tables.Add([pscustomobject]@{
      tableOrdinal = $i - 1
      nestingLevel = (Safe-Property $item 'NestingLevel')
      start = $range.Start
      end = $range.End
      startPage = $span.startPage
      endPage = $span.endPage
      rowHeaders = $rowHeaders.ToArray()
      rowEvidenceComplete = $rowEvidenceComplete
    })
  }

  $stage = 'sections'
  $sections = New-Object System.Collections.Generic.List[object]
  for ($i = 1; $i -le $document.Sections.Count; $i++) {
    $section = $document.Sections.Item($i)
    $setup = $section.PageSetup
    $span = Page-Span $document $section.Range
    $sections.Add([pscustomobject]@{
      index = $i
      widthPt = (Safe-Number $setup.PageWidth)
      heightPt = (Safe-Number $setup.PageHeight)
      orientation = [string](Safe-Property $setup 'Orientation')
      topMarginPt = (Safe-Number $setup.TopMargin)
      rightMarginPt = (Safe-Number $setup.RightMargin)
      bottomMarginPt = (Safe-Number $setup.BottomMargin)
      leftMarginPt = (Safe-Number $setup.LeftMargin)
      startPage = $span.startPage
      endPage = $span.endPage
      startKind = (Safe-Property $setup 'SectionStart')
    })
  }

  $stage = 'export-pdf'
  $document.ExportAsFixedFormat($PdfPath, $wdExportFormatPDF)
  $stage = 'pages'
  $pageCount = [int]$document.ComputeStatistics($wdStatisticPages, $false)
  if ($layoutPages -ne $pageCount) { throw '导出前后 Word 分页不一致，请重新取证。' }
  $pages = New-Object System.Collections.Generic.List[object]
  for ($page = 1; $page -le $pageCount; $page++) {
    $pageParagraphs = @($paragraphs | Where-Object { $_.page -eq $page })
    $sectionIndex = if ($pageParagraphs.Count) { $pageParagraphs[0].section } else { 1 }
    $section = $sections | Where-Object { $_.index -eq $sectionIndex } | Select-Object -First 1
    $pages.Add([pscustomobject]@{
      number = $page
      section = $sectionIndex
      widthPt = $section.widthPt
      heightPt = $section.heightPt
      paragraphCount = $pageParagraphs.Count
      firstParagraphIndex = if ($pageParagraphs.Count) { $pageParagraphs[0].paragraphIndex } else { $null }
      lastParagraphIndex = if ($pageParagraphs.Count) { $pageParagraphs[-1].paragraphIndex } else { $null }
    })
  }

  $stage = 'write-json'
  $output = [ordered]@{
    engine = 'Microsoft Word COM'
    exact = $true
    pdf = [pscustomobject]@{ pages = $pageCount; sha256 = $null }
    paragraphs = @($paragraphs | ForEach-Object { $_ | Select-Object * })
    bookmarks = @($bookmarks | ForEach-Object { $_ | Select-Object * })
    fields = @($fields | ForEach-Object { $_ | Select-Object * })
    toc = @($toc | ForEach-Object { $_ | Select-Object * })
    images = @($images | ForEach-Object { $_ | Select-Object * })
    tables = $tables.ToArray()
    sections = @($sections | ForEach-Object { $_ | Select-Object * })
    pages = @($pages | ForEach-Object { $_ | Select-Object * })
  }
  $json = [string]($output | ConvertTo-Json -Depth 12)
  Set-Content -LiteralPath $OutputJson -Value $json -Encoding UTF8
} catch {
  throw "Word pagination failed at stage '$stage': $($_.Exception.Message)"
} finally {
  if ($document) { try { $document.Close($false) | Out-Null } catch {} }
  if ($options) {
    foreach ($name in $savedOptions.Keys) { try { $options.$name = $savedOptions[$name] } catch {} }
  }
  if ($word) { try { $word.Quit() | Out-Null } catch {} }
  [gc]::Collect()
  [gc]::WaitForPendingFinalizers()
}
