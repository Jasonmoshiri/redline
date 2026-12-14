<#
.SYNOPSIS
  Optional cross-check with Microsoft Word (Windows, Word installed).

.DESCRIPTION
  For every case folder under -Dir that holds redline.docx, Word opens a copy
  read-only and records the text of each story (body, footnotes, headers,
  footers) after Reject All and after Accept All, plus how many revisions it
  counted and whether it could open the file at all. Reject All and Accept All
  run story by story: Word's Document.Revisions covers only the main text.

  With -Compare it also makes Word's own redline: it accepts all changes and
  saves word-clean.docx, then runs Word's Compare of original.docx against it
  and saves word-compare.docx, so verify can be tried on a redline that
  redline didn't make. Word's own Reject All and Accept All of that redline are
  recorded too, which tells a verify false alarm from a defect in Word's redline.

  Word runs hidden with alerts off. Inputs are never saved over, nothing is
  added to Word's recent files, and only the Word process this script started
  is closed.

.EXAMPLE
  pwsh bench/word_check.ps1 -Dir bench/out/cases -Compare
#>
param(
  [Parameter(Mandatory)] [string] $Dir,
  [switch] $Compare,
  [int] $Limit = 0
)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
$word.Visible = $false
$word.DisplayAlerts = 0          # wdAlertsNone
$word.Options.CheckSpellingAsYouType = $false
$word.Options.CheckGrammarAsYouType = $false

function Open-Doc([string] $path) {
  # FileName, ConfirmConversions, ReadOnly, AddToRecentFiles
  $word.Documents.Open($path, $false, $true, $false)
}

function Get-Ranges($doc) {
  # Every story range, including the second and later headers, footers and notes.
  foreach ($story in $doc.StoryRanges) {
    $range = $story
    while ($null -ne $range) {
      $range
      $range = $range.NextStoryRange
    }
  }
}

function Get-StoryText($doc) {
  $out = [ordered]@{}
  foreach ($story in $doc.StoryRanges) {
    $type = [int] $story.StoryType
    if (@(1, 2, 3, 6, 7, 8, 9, 10, 11) -notcontains $type) { continue }
    $text = ''
    $range = $story
    while ($null -ne $range) {
      $range.TextRetrievalMode.IncludeHiddenText = $true
      $range.TextRetrievalMode.IncludeFieldCodes = $false
      $text += $range.Text
      $range = $range.NextStoryRange
    }
    $out["$type"] = $text
  }
  $out
}

function Get-RevisionInfo($doc) {
  $count = 0
  $authors = @{}
  foreach ($range in Get-Ranges $doc) {
    foreach ($rev in $range.Revisions) {
      $count++
      $authors[[string] $rev.Author] = $true
    }
  }
  [ordered]@{ count = $count; authors = @($authors.Keys | Sort-Object) }
}

function Invoke-AllStories($doc, [string] $how) {
  foreach ($range in Get-Ranges $doc) {
    if ($range.Revisions.Count -eq 0) { continue }
    if ($how -eq 'reject') { $range.Revisions.RejectAll() } else { $range.Revisions.AcceptAll() }
  }
}

function Read-Redline([string] $path, [string] $saveAccepted = '') {
  # Word's reading of a redline: revisions, then the text after Reject All and after Accept All.
  $r = [ordered]@{ revisions = -1; authors = @(); reject = $null; accept = $null }
  $doc = Open-Doc $path
  try {
    $info = Get-RevisionInfo $doc
    $r.revisions = $info.count
    $r.authors = $info.authors
    Invoke-AllStories $doc 'reject'
    $r.reject = Get-StoryText $doc
  } finally { $doc.Close(0) }
  $doc = Open-Doc $path
  try {
    Invoke-AllStories $doc 'accept'
    $r.accept = Get-StoryText $doc
    if ($saveAccepted) { $doc.SaveAs2($saveAccepted, 12, $false, '', $false) }   # wdFormatXMLDocument, no recent-files entry
  } finally { $doc.Close(0) }
  $r
}

$cases = Get-ChildItem -Path $Dir -Directory | Sort-Object Name
if ($Limit -gt 0) { $cases = $cases | Select-Object -First $Limit }
$done = 0
try {
  foreach ($case in $cases) {
    $redline = Join-Path $case.FullName 'redline.docx'
    if (-not (Test-Path $redline)) { continue }
    $result = [ordered]@{ case = $case.Name; opened = $false; error = ''; revisions = -1; authors = @(); reject = $null; accept = $null }
    try {
      $clean = Join-Path $case.FullName 'word-clean.docx'
      $mineRead = Read-Redline $redline ($(if ($Compare) { $clean } else { '' }))
      $result.opened = $true
      foreach ($k in 'revisions', 'authors', 'reject', 'accept') { $result[$k] = $mineRead[$k] }
      if ($Compare) {
        $orig = Open-Doc (Join-Path $case.FullName 'original.docx')
        $cleanDoc = Open-Doc $clean
        try {
          # Original, Revised, Destination=new, Granularity=word, formatting, case, whitespace, tables, headers,
          # footnotes, textboxes, fields, comments, moves, revised author, ignore warnings
          $cmp = $word.CompareDocuments($orig, $cleanDoc, 2, 1, $true, $true, $true, $true, $true, $true, $true, $true, $true, $false, 'Word Compare', $true)
          $cmp.SaveAs2((Join-Path $case.FullName 'word-compare.docx'), 12, $false, '', $false)
          $cmp.Close(0)
        } finally { $orig.Close(0); $cleanDoc.Close(0) }
        $result.compare = Read-Redline (Join-Path $case.FullName 'word-compare.docx')
      }
    } catch {
      $result.error = $_.Exception.Message
      foreach ($d in @($word.Documents)) { try { $d.Close(0) } catch {} }
    }
    $result | ConvertTo-Json -Depth 5 -Compress | Set-Content -Path (Join-Path $case.FullName 'word.json') -Encoding utf8
    $done++
  }
} finally {
  try { $word.Quit(0) } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
  Start-Sleep -Milliseconds 800
  foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
}
Write-Output "word checked $done case(s)"
