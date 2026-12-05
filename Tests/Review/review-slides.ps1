<#
.SYNOPSIS
  Puts PowerPoint's own image of every sample slide next to a screenshot of
  the HTML TPowerPointSlideHtml renders for it, for review by eye.

.DESCRIPTION
  For every deck in Tests/Samples/PowerPoint the script
    1. renders each slide to HTML with SlideReview (built here with MSBuild),
    2. exports each slide to PNG through PowerPoint COM (Slide.Export),
    3. screenshots each HTML page at 1920 x 1080 with Playwright (Chromium),
  and writes Tests/out/index.html with both images per slide side by side
  and the warnings the renderer gave. Tests/out is not under version control.

  Needs RAD Studio (rsvars.bat), PowerPoint, Node.js and the Chromium build
  of Playwright (npx playwright install chromium). The Playwright package is
  installed into Tests/out/.tools on the first run.

.PARAMETER SkipBuild
  Use the SlideReview.exe that is already built.
#>
[CmdletBinding()]
param(
  [switch] $SkipBuild,
  [string] $RadStudioBin = 'C:\Program Files (x86)\Embarcadero\Studio\37.0\bin',
  [string] $PlaywrightVersion = '1.58.2'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$TestsDir = Split-Path $PSScriptRoot -Parent
$SamplesDir = Join-Path $TestsDir 'Samples\PowerPoint'
$OutputDir = Join-Path $TestsDir 'out'
$ToolsDir = Join-Path $OutputDir '.tools'
$ReviewProject = Join-Path $PSScriptRoot 'SlideReview.dproj'
$ReviewExe = Join-Path $PSScriptRoot 'Win64\Release\SlideReview.exe'
$CanvasHeight = 1080
$ppSaveAsPng = 'PNG'
$msoTrue = -1
$msoFalse = 0

function Invoke-Build {
  $rsvars = Join-Path $RadStudioBin 'rsvars.bat'
  $command = "call `"$rsvars`" >nul && msbuild `"$ReviewProject`" /t:Build /p:Config=Release /p:Platform=Win64 /v:minimal /nologo"
  & cmd.exe /c $command
  if ($LASTEXITCODE -ne 0) {
    throw 'Building SlideReview failed.'
  }
}

function Install-Playwright {
  $package = Join-Path $ToolsDir 'node_modules\playwright\package.json'
  if (Test-Path $package) {
    return
  }
  New-Item -ItemType Directory -Force $ToolsDir | Out-Null
  $env:PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD = '1'
  & npm install --prefix $ToolsDir --no-save --no-audit --no-fund "playwright@$PlaywrightVersion" | Out-Null
  if ($LASTEXITCODE -ne 0) {
    throw 'Installing Playwright failed.'
  }
}

function Write-ScreenshotScript {
  $script = Join-Path $ToolsDir 'screenshot.js'
  $source = @'
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');
const { pathToFileURL } = require('url');

(async () => {
  const pages = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1920, height: 1080 } });
  for (const file of pages) {
    await page.goto(pathToFileURL(file).href, { waitUntil: 'load' });
    await page.evaluate(() => document.fonts.ready);
    await page.screenshot({ path: file + '.png' });
  }
  await browser.close();
})().catch(error => { console.error(error); process.exit(1); });
'@
  Set-Content -Path $script -Value $source -Encoding UTF8
  return $script
}

function Export-PowerPointSlides($PowerPoint, [string] $DeckPath, [string] $DeckOutput) {
  $presentation = $PowerPoint.Presentations.Open($DeckPath, $msoTrue, $msoFalse, $msoFalse)
  try {
    $ratio = $presentation.PageSetup.SlideWidth / $presentation.PageSetup.SlideHeight
    $width = [int][math]::Round($CanvasHeight * $ratio)
    foreach ($slide in $presentation.Slides) {
      $name = 'slide-{0:D2}.pptx.png' -f $slide.SlideIndex
      $slide.Export((Join-Path $DeckOutput $name), $ppSaveAsPng, $width, $CanvasHeight)
    }
  }
  finally {
    $presentation.Close()
    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($presentation)
  }
}

function Get-Warnings([string] $DeckOutput) {
  $warnings = @{}
  $file = Join-Path $DeckOutput 'warnings.txt'
  if (-not (Test-Path $file)) {
    return $warnings
  }
  foreach ($line in Get-Content $file -Encoding UTF8) {
    if ([string]::IsNullOrWhiteSpace($line)) {
      continue
    }
    $slide, $detail = $line -split "`t", 2
    if (-not $warnings.ContainsKey($slide)) {
      $warnings[$slide] = @()
    }
    $warnings[$slide] += $detail
  }
  return $warnings
}

function Write-Index([object[]] $Decks) {
  $html = New-Object System.Text.StringBuilder
  [void]$html.Append('<!DOCTYPE html><html lang="nl"><head><meta charset="utf-8"><title>Dia-review</title><style>')
  [void]$html.Append('body{font-family:Segoe UI,Arial,sans-serif;margin:24px;background:#f4f4f4;color:#222}')
  [void]$html.Append('h2{margin-top:40px}table{border-collapse:collapse;width:100%}')
  [void]$html.Append('td,th{vertical-align:top;padding:8px;text-align:left}img{width:100%;border:1px solid #bbb;background:#fff}')
  [void]$html.Append('.warning{color:#a14d00}</style></head><body><h1>Dia-review</h1>')
  [void]$html.Append('<p>Links het beeld dat PowerPoint zelf maakt, rechts de HTML van TPowerPointSlideHtml.</p>')

  foreach ($deck in $Decks) {
    $warnings = Get-Warnings $deck.Output
    [void]$html.Append("<h2>$($deck.Name)</h2><table><tr><th></th><th>PowerPoint</th><th>HTML</th></tr>")
    foreach ($page in Get-ChildItem $deck.Output -Filter 'slide-*.html' | Sort-Object Name) {
      $number = [int]($page.BaseName -replace 'slide-', '')
      $relative = "$($deck.Name)/$($page.BaseName)"
      [void]$html.Append("<tr><td>$number</td><td><img src=`"$relative.pptx.png`"></td><td><img src=`"$relative.html.png`">")
      if ($warnings.ContainsKey([string]$number)) {
        foreach ($detail in $warnings[[string]$number]) {
          [void]$html.Append("<div class=`"warning`">$([System.Net.WebUtility]::HtmlEncode($detail))</div>")
        }
      }
      [void]$html.Append('</td></tr>')
    }
    [void]$html.Append('</table>')
  }

  [void]$html.Append('</body></html>')
  $index = Join-Path $OutputDir 'index.html'
  Set-Content -Path $index -Value $html.ToString() -Encoding UTF8
  return $index
}

if (-not $SkipBuild) {
  Invoke-Build
}
if (-not (Test-Path $ReviewExe)) {
  throw "SlideReview.exe not found: $ReviewExe"
}

New-Item -ItemType Directory -Force $OutputDir | Out-Null
Install-Playwright
$screenshotScript = Write-ScreenshotScript

$decks = @()
foreach ($deckFile in Get-ChildItem $SamplesDir -Filter '*.pptx' | Sort-Object Name) {
  $deckOutput = Join-Path $OutputDir $deckFile.BaseName
  if (Test-Path $deckOutput) {
    Remove-Item $deckOutput -Recurse -Force
  }
  & $ReviewExe $deckFile.FullName $deckOutput
  if ($LASTEXITCODE -ne 0) {
    throw "SlideReview failed on $($deckFile.Name)."
  }
  $decks += [pscustomobject]@{ Name = $deckFile.BaseName; Path = $deckFile.FullName; Output = $deckOutput }
}

$powerPoint = $null
$powerPointWasRunning = $null -ne (Get-Process POWERPNT -ErrorAction SilentlyContinue)
try {
  $powerPoint = New-Object -ComObject PowerPoint.Application
  foreach ($deck in $decks) {
    Export-PowerPointSlides $powerPoint $deck.Path $deck.Output
  }
}
finally {
  if ($null -ne $powerPoint) {
    if (-not $powerPointWasRunning) {
      $powerPoint.Quit()
    }
    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($powerPoint)
  }
  [System.GC]::Collect()
  [System.GC]::WaitForPendingFinalizers()
}

$pages = @($decks | ForEach-Object { Get-ChildItem $_.Output -Filter 'slide-*.html' } | ForEach-Object { $_.FullName })
$pageList = Join-Path $ToolsDir 'pages.json'
[System.IO.File]::WriteAllText($pageList, (ConvertTo-Json -InputObject $pages), (New-Object System.Text.UTF8Encoding($false)))
& node $screenshotScript $pageList
if ($LASTEXITCODE -ne 0) {
  throw 'Taking the screenshots failed.'
}

$index = Write-Index $decks
Write-Host "Review written to $index"
