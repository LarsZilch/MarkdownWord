# Integration test of the installed add-in in a separate, invisible Word instance.
# Requires tools\install-addin.ps1 to have been run. Leaves the user's Word windows alone.
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
$work = Join-Path $env:TEMP ("mdw-addin-test-" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory $work | Out-Null
$failures = 0

function Check($name, $condition, $detail = "") {
    if ($condition) { "  ok    $name" } else { "  FAIL  $name $detail"; $script:failures++ }
}
function Norm($s) { ($s -replace "`r`n", "`n").TrimEnd() -replace "\| :---", "| ----" }  # Word drops explicit left alignment

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$own = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id | Where-Object { $before -notcontains $_ })
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $addin = $word.COMAddIns.Item("MarkdownWord.Connect")
    Check "add-in connected" $addin.Connect
    $mdw = $addin.Object
    Check "automation object" ($null -ne $mdw)
    "  info  version $($mdw.GetVersion()), ribbon loaded: $($mdw.IsRibbonLoaded())"

    # 1. Open each corpus file and convert it straight back.
    foreach ($file in Get-ChildItem (Join-Path $root "tests\MarkdownWord.Core.Tests\Corpus\*.md")) {
        $copy = Join-Path $work $file.Name
        Copy-Item $file.FullName $copy
        $mdw.OpenMarkdown($copy)
        $doc = $word.ActiveDocument
        $back = $mdw.DocumentMarkdown()
        Check "open $($file.Name) round trip" ((Norm $back) -eq (Norm (Get-Content $copy -Raw))) (Compare-Object ((Norm (Get-Content $copy -Raw)) -split "`n") ((Norm $back) -split "`n") | Out-String)
        Check "linked to $($file.Name)" ($mdw.MarkdownPath() -eq $copy)
        $doc.Saved = $true
        $doc.Close(0)
    }

    # 2. Edit an opened file, save with Word's own Save -> Markdown is written.
    $copy = Join-Path $work "basics.md"
    $mdw.OpenMarkdown($copy)
    $doc = $word.ActiveDocument
    $end = $doc.Content
    $end.Collapse(0)
    $end.Select()
    $mdw.PasteMarkdown("Added **after** opening.`n")
    # Our DocumentBeforeSave handler cancels Word's own save (and writes Markdown),
    # which Word reports to automation callers as an error.
    try { $doc.Save() } catch { }
    $saved = Get-Content $copy -Raw
    Check "Save writes Markdown" ($saved -match "Added \*\*after\*\* opening\.")
    Check "Save keeps front matter" ($saved.StartsWith("---"))
    Check "no .docx next to the .md" (-not (Test-Path (Join-Path $work "basics.docx")))
    $doc.Saved = $true
    $doc.Close(0)

    # 3. New Word document: styles from the ribbon, save as Markdown.
    $doc = $word.Documents.Add()
    $sel = $word.Selection
    $sel.TypeText("Titel")
    $mdw.ApplyBlockStyle("h1")
    $sel.TypeParagraph()
    $mdw.ApplyBlockStyle("normal")
    $sel.TypeText("Text mit ")
    $start = $sel.Start
    $sel.TypeText("code")
    $sel.SetRange($start, $sel.End)
    $mdw.ToggleInlineCode()
    $sel.Collapse(0)
    $mdw.ToggleInlineCode()   # no-op on a collapsed selection
    $sel.TypeParagraph()
    $sel.TypeText("var x = 1;")
    $mdw.ApplyBlockStyle("code")
    $sel.TypeParagraph()
    $mdw.ApplyBlockStyle("quote")
    $sel.TypeText("Zitat")
    $mdw.InsertHorizontalLine()
    $sel.TypeText("Ende")
    $out = Join-Path $work "neu.md"
    $mdw.SaveAsMarkdown($out)
    $expected = @('# Titel', '', 'Text mit `code`', '', '```', 'var x = 1;', '```', '', '> Zitat', '', '---', '', 'Ende') -join "`n"
    $actual = Norm (Get-Content $out -Raw)
    Check "new document as Markdown" ($actual -eq $expected) "`n$actual"
    $doc.Saved = $true
    $doc.Close(0)

    # 4. Paste Markdown into a document and copy the selection back.
    $doc = $word.Documents.Add()
    $word.Selection.TypeText("vorher")
    $word.Selection.TypeParagraph()
    $mdw.PasteMarkdown("## Liste`n`n- a`n- b`n`n| x | y |`n| - | - |`n| 1 | 2 |`n")
    $word.Selection.TypeText("nachher")
    $doc.Content.Select()
    $copied = Norm $mdw.SelectionMarkdown()
    Check "paste + copy" ($copied -eq "vorher`n`n## Liste`n`n- a`n`n- b`n`n| x   | y   |`n| --- | --- |`n| 1   | 2   |`n`nnachher") "`n$copied"
    $doc.Saved = $true
    $doc.Close(0)
}
finally {
    if ($own.Count -gt 0) { $word.Quit(0) }
    [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}
if ($failures) { "$failures check(s) failed"; exit 1 } else { "all checks passed" }
