<#
.SYNOPSIS
  Generates theme_layout_chart_smartart.pptx, the deck the slide HTML tests
  and the slide review read, through PowerPoint COM.

.DESCRIPTION
  The deck uses the Ion design theme that ships with Office: a dark colour
  map (tx1 maps to lt1), a background that comes from the theme's background
  fill styles, decorative shapes on the master and theme fonts. Its slides:

    1  title slide
    2  title and content with two bullet levels, a bold run and a run in the
       theme colour accent 2
    3  a numbered list
    4  a table with the default table style
    5  a clustered column chart
    6  a SmartArt diagram
    7  shapes: a filled rectangle with text, an ellipse, a rotated rounded
       rectangle, a line and a text box with its own colour
    8  a slide with a background of its own
    9  a section header, whose layout has a background of its own
   10  a cropped picture

  Rerun only when the deck needs to change; the generated file is committed.
  PowerPoint and Excel (for the chart data) must be installed.
#>
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$DeckPath = Join-Path $PSScriptRoot 'theme_layout_chart_smartart.pptx'
$ThemeFolder = Join-Path $env:ProgramFiles 'Microsoft Office\root\Document Themes 16'
$ThemePath = Join-Path $ThemeFolder 'Ion.thmx'
$SampleAuthor = 'Voorbeeldauteur'

$ppLayoutTitle = 1
$ppLayoutText = 2
$ppLayoutTitleOnly = 11
$ppLayoutSectionHeader = 33
$ppSaveAsOpenXMLPresentation = 24
$ppBulletNumbered = 2
$ppBulletArabicPeriod = 3
$xlColumnClustered = 51
$msoFalse = 0
$msoTrue = -1
$msoShapeRectangle = 1
$msoShapeRoundedRectangle = 5
$msoShapeOval = 9
$msoTextOrientationHorizontal = 1
$msoThemeColorAccent2 = 6

function Release-ComObject($ComObject) {
  if ($null -ne $ComObject) {
    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObject)
  }
}

function New-SamplePicture([string] $Path) {
  $bitmap = New-Object System.Drawing.Bitmap 400, 200
  $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
  try {
    $graphics.Clear([System.Drawing.Color]::FromArgb(230, 230, 230))
    $left = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(200, 30, 30))
    $right = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(30, 80, 200))
    $graphics.FillRectangle($left, 0, 0, 100, 200)
    $graphics.FillRectangle($right, 300, 0, 100, 200)
    $graphics.FillEllipse($right, 150, 50, 100, 100)
    $left.Dispose()
    $right.Dispose()
    $bitmap.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
  }
  finally {
    $graphics.Dispose()
    $bitmap.Dispose()
  }
}

function Set-Placeholder($Slide, [int] $Index, [string] $Text) {
  $Slide.Shapes.Placeholders.Item($Index).TextFrame.TextRange.Text = $Text
}

function Find-CustomLayout($Presentation, [string] $Name) {
  foreach ($layout in $Presentation.SlideMaster.CustomLayouts) {
    if ($layout.Name -eq $Name) {
      return $layout
    }
  }
  throw "The design has no layout named '$Name'."
}

function Add-ContentSlide($Presentation) {
  $slide = $Presentation.Slides.Add(2, $ppLayoutText)
  Set-Placeholder $slide 1 'Overerving uit de layout'
  $body = $slide.Shapes.Placeholders.Item(2).TextFrame.TextRange
  $body.Text = "Eerste niveau`rTweede niveau`rWeer het eerste niveau met nadruk"
  $body.Paragraphs(2).IndentLevel = 2
  $third = $body.Paragraphs(3)
  $third.Words(5).Font.Bold = $msoTrue
  $third.Words(6).Font.Color.ObjectThemeColor = $msoThemeColorAccent2
}

function Add-NumberedSlide($Presentation) {
  $slide = $Presentation.Slides.Add(3, $ppLayoutText)
  Set-Placeholder $slide 1 'Genummerd'
  $body = $slide.Shapes.Placeholders.Item(2).TextFrame.TextRange
  $body.Text = "Lezen`rKiezen`rDoen"
  $body.ParagraphFormat.Bullet.Type = $ppBulletNumbered
  $body.ParagraphFormat.Bullet.Style = $ppBulletArabicPeriod
}

function Add-TableSlide($Presentation) {
  $slide = $Presentation.Slides.Add(4, $ppLayoutTitleOnly)
  Set-Placeholder $slide 1 'Tabel'
  $table = $slide.Shapes.AddTable(3, 3, 80, 180, 600, 150).Table
  $cells = @(@('Hoofdstuk', 'Minuten', 'Woorden'), @('Inleiding', '5', '1200'), @('Verdieping', '12', '3400'))
  for ($row = 0; $row -lt 3; $row++) {
    for ($column = 0; $column -lt 3; $column++) {
      $table.Cell($row + 1, $column + 1).Shape.TextFrame.TextRange.Text = $cells[$row][$column]
    }
  }
}

function Add-ChartSlide($Presentation) {
  $slide = $Presentation.Slides.Add(5, $ppLayoutTitleOnly)
  Set-Placeholder $slide 1 'Grafiek'
  $chartShape = $slide.Shapes.AddChart2(-1, $xlColumnClustered, 80, 160, 560, 320)
  $chartShape.Name = 'Grafiek minuten'

  # PowerPoint opens the chart data in Excel; close it again so Excel quits.
  $workbook = $chartShape.Chart.ChartData.Workbook
  $excel = $workbook.Application
  $workbook.Close()
  $excel.Quit()
  Release-ComObject $workbook
  Release-ComObject $excel
}

function Add-SmartArtSlide($Presentation, $PowerPoint) {
  $slide = $Presentation.Slides.Add(6, $ppLayoutTitleOnly)
  Set-Placeholder $slide 1 'SmartArt'
  $smartArt = $slide.Shapes.AddSmartArt($PowerPoint.SmartArtLayouts.Item(1), 80, 160, 560, 320)
  $smartArt.Name = 'Stappen'
  $nodes = $smartArt.SmartArt.AllNodes
  $texts = @('Lezen', 'Kiezen', 'Doen', 'Vieren', 'Delen')
  for ($index = 1; $index -le $nodes.Count; $index++) {
    $nodes.Item($index).TextFrame2.TextRange.Text = $texts[$index - 1]
  }
}

function Add-ShapesSlide($Presentation) {
  $slide = $Presentation.Slides.Add(7, $ppLayoutTitleOnly)
  Set-Placeholder $slide 1 'Vormen'

  $rectangle = $slide.Shapes.AddShape($msoShapeRectangle, 60, 170, 200, 100)
  $rectangle.Name = 'Rechthoek'
  $rectangle.TextFrame.TextRange.Text = 'Vlak met tekst'

  $oval = $slide.Shapes.AddShape($msoShapeOval, 300, 170, 140, 100)
  $oval.Name = 'Ovaal'

  $rounded = $slide.Shapes.AddShape($msoShapeRoundedRectangle, 480, 170, 180, 100)
  $rounded.Name = 'Gedraaid'
  $rounded.Rotation = 15
  $rounded.TextFrame.TextRange.Text = 'Gedraaid'

  $line = $slide.Shapes.AddLine(60, 320, 660, 380)
  $line.Name = 'Lijn'

  $textBox = $slide.Shapes.AddTextbox($msoTextOrientationHorizontal, 60, 400, 600, 50)
  $textBox.Name = 'Eigen kleur'
  $textBox.TextFrame.TextRange.Text = 'Tekst in een eigen kleur'
  $textBox.TextFrame.TextRange.Font.Color.RGB = 0x00C0FF
}

function Add-OwnBackgroundSlide($Presentation) {
  $slide = $Presentation.Slides.Add(8, $ppLayoutTitleOnly)
  Set-Placeholder $slide 1 'Eigen achtergrond'
  $slide.FollowMasterBackground = $msoFalse
  $slide.Background.Fill.Solid()
  $slide.Background.Fill.ForeColor.RGB = 0x203040
}

function Add-SectionHeaderSlide($Presentation) {
  $layout = Find-CustomLayout $Presentation 'Section Header'
  $layout.FollowMasterBackground = $msoFalse
  $layout.Background.Fill.Solid()
  $layout.Background.Fill.ForeColor.RGB = 0x5A3A1E

  $slide = $Presentation.Slides.AddSlide(9, $layout)
  Set-Placeholder $slide 1 'Achtergrond uit de layout'
  Set-Placeholder $slide 2 'De dia zelf heeft geen achtergrond'
}

function Add-PictureSlide($Presentation, [string] $PicturePath) {
  $slide = $Presentation.Slides.Add(10, $ppLayoutTitleOnly)
  Set-Placeholder $slide 1 'Bijgesneden beeld'
  $picture = $slide.Shapes.AddPicture($PicturePath, $msoFalse, $msoTrue, 80, 170, 400, 200)
  $picture.Name = 'Bijgesneden'
  $picture.PictureFormat.CropLeft = 100
  $picture.PictureFormat.CropRight = 100
}

function Build-Deck($PowerPoint, [string] $PicturePath) {
  # A chart can only be inserted into a presentation that has a window.
  $presentation = $PowerPoint.Presentations.Add($msoTrue)
  $presentation.ApplyTheme($ThemePath)

  $titleSlide = $presentation.Slides.Add(1, $ppLayoutTitle)
  Set-Placeholder $titleSlide 1 'Dia-getrouwheid'
  Set-Placeholder $titleSlide 2 'Layout, master en thema'

  Add-ContentSlide $presentation
  Add-NumberedSlide $presentation
  Add-TableSlide $presentation
  Add-ChartSlide $presentation
  Add-SmartArtSlide $presentation $PowerPoint
  Add-ShapesSlide $presentation
  Add-OwnBackgroundSlide $presentation
  Add-SectionHeaderSlide $presentation
  Add-PictureSlide $presentation $PicturePath
  return $presentation
}

# PowerPoint puts the Office user name in dc:creator and cp:lastModifiedBy.
# The deck is published with the library, so both get the sample author.
function Set-SampleAuthor([string] $PackagePath) {
  $zip = [System.IO.Compression.ZipFile]::Open($PackagePath, [System.IO.Compression.ZipArchiveMode]::Update)
  try {
    $entry = $zip.GetEntry('docProps/core.xml')
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    $xml = $reader.ReadToEnd()
    $reader.Dispose()

    $xml = [regex]::Replace($xml, '(<dc:creator>)[^<]*(</dc:creator>)', "`${1}$SampleAuthor`${2}")
    $xml = [regex]::Replace($xml, '(<cp:lastModifiedBy>)[^<]*(</cp:lastModifiedBy>)', "`${1}$SampleAuthor`${2}")

    $entry.Delete()
    $writer = New-Object System.IO.StreamWriter($zip.CreateEntry('docProps/core.xml').Open(), (New-Object System.Text.UTF8Encoding($false)))
    $writer.Write($xml)
    $writer.Dispose()
  }
  finally {
    $zip.Dispose()
  }
}

if (-not (Test-Path $ThemePath)) {
  throw "Design theme not found: $ThemePath"
}

$picture = Join-Path ([System.IO.Path]::GetTempPath()) ("fidelity-sample-{0}.png" -f [guid]::NewGuid())
New-SamplePicture $picture

$powerPoint = $null
$powerPointWasRunning = $null -ne (Get-Process POWERPNT -ErrorAction SilentlyContinue)
try {
  $powerPoint = New-Object -ComObject PowerPoint.Application
  $presentation = Build-Deck $powerPoint $picture
  try {
    $presentation.SaveAs($DeckPath, $ppSaveAsOpenXMLPresentation)
  }
  finally {
    $presentation.Close()
    Release-ComObject $presentation
  }
  Set-SampleAuthor $DeckPath
  Write-Host "Written $DeckPath"
}
finally {
  if ($null -ne $powerPoint) {
    if (-not $powerPointWasRunning) {
      $powerPoint.Quit()
    }
    Release-ComObject $powerPoint
  }
  Remove-Item $picture -ErrorAction SilentlyContinue
  [System.GC]::Collect()
  [System.GC]::WaitForPendingFinalizers()
}
