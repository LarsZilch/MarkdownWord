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

# The add-in converts after Word has finished opening the file, so wait for it.
function Wait-Converted($path) {
    for ($i = 0; $i -lt 40; $i++) {
        try { if ($mdw.MarkdownPath() -eq $path -and $word.Documents.Count -eq 1) { return $true } } catch { }
        Start-Sleep -Milliseconds 250
    }
    return $false
}
function Close-All {
    while ($word.Documents.Count -gt 0) {
        $d = $word.Documents.Item(1)
        $d.Saved = $true
        $d.Close(0)
    }
}

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$own = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id | Where-Object { $before -notcontains $_ })
if (-not $own) { throw "Word did not start a separate instance." }   # Close-All must never touch the user's documents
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
    Check "new document is linked" ($mdw.MarkdownPath() -eq $out)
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

    # 5. Markdown opened with Word's own Open (plain text) is converted by the add-in.
    $copy = Join-Path $work "native.md"
    Copy-Item (Join-Path $root "tests\MarkdownWord.Core.Tests\Corpus\blocks.md") $copy
    $null = $word.Documents.Open($copy, $false, $false, $false)
    $converted = Wait-Converted $copy
    Check "Word's Open is converted" $converted
    if ($converted) {
        $doc = $word.ActiveDocument
        Check "plain text document closed" ($word.Documents.Count -eq 1) "($($word.Documents.Count) open)"
        Check "converted content" ((Norm $mdw.DocumentMarkdown()) -eq (Norm (Get-Content $copy -Raw)))
        $png = Join-Path $work "src.png"
        [IO.File]::WriteAllBytes($png, [Convert]::FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="))
        $at = $doc.Tables.Item(1).Range.End
        $null = $doc.InlineShapes.AddPicture($png, $false, $true, $doc.Range($at, $at))
        try { $doc.Save() } catch { }
        Check "picture reference saved" ((Get-Content $copy -Raw) -match "!\[[^\]]*\]\(media/image1\.png\)")
        Check "picture file saved" (Test-Path (Join-Path $work "media\image1.png"))
    }
    Close-All

    # 6. Files in the Windows code page keep their umlauts.
    $copy = Join-Path $work "ansi.md"
    [IO.File]::WriteAllBytes($copy, [byte[]](0x23, 0x20, 0xDC, 0x62, 0x65, 0x72, 0x0A))   # "# Über" in Windows-1252
    $null = $word.Documents.Open($copy, $false, $false, $false)
    Check "ANSI file is converted" (Wait-Converted $copy)
    if ($mdw.MarkdownPath() -eq $copy) {
        Check "ANSI umlauts" ((Norm $mdw.DocumentMarkdown()) -eq "# $([char]0xDC)ber") (Norm $mdw.DocumentMarkdown())
    }
    Close-All

    # 7. Other text files stay plain text.
    $copy = Join-Path $work "notes.txt"
    Set-Content $copy "# no Markdown file"
    $null = $word.Documents.Open($copy, $false, $false, $false)
    Start-Sleep -Seconds 2
    Check ".txt is left alone" ($word.ActiveDocument.FullName -eq $copy)
    Close-All

    # 8. Existing Word documents are only exported: Save keeps writing the Word file.
    foreach ($type in @{ Ext = "docx"; Format = 12 }, @{ Ext = "docm"; Format = 13 }) {
        $ext = $type.Ext
        $file = Join-Path $work "bericht.$ext"
        $out = Join-Path $work "bericht-$ext.md"
        $doc = $word.Documents.Add()
        $sel = $word.Selection
        $sel.TypeText("Kapitel")
        $mdw.ApplyBlockStyle("h1")
        $sel.TypeParagraph()
        $mdw.ApplyBlockStyle("normal")
        $sel.TypeText("Text")
        $doc.SaveAs2($file, $type.Format)

        $mdw.SaveAsMarkdown($out)
        Check "$ext export keeps a saved document saved" $doc.Saved

        $sel.TypeText(" neu")
        $mdw.SaveAsMarkdown($out)
        $actual = Norm (Get-Content $out -Raw)
        Check "$ext export content" ($actual -eq "# Kapitel`n`nText neu") "`n$actual"
        Check "$ext export does not link" ($mdw.MarkdownPath() -eq "") "($($mdw.MarkdownPath()))"
        Check "$ext export keeps unsaved changes unsaved" (-not $doc.Saved)

        $sel.TypeText(" spaeter")
        try { $doc.Save() } catch { }
        Check "$ext Save leaves the .md alone" ((Norm (Get-Content $out -Raw)) -eq "# Kapitel`n`nText neu")
        Close-All
        $doc = $word.Documents.Open($file, $false, $true, $false)
        Check "$ext Save writes the Word file" ($doc.Content.Text -match "Text neu spaeter") "($($doc.Content.Text))"
        Close-All
    }

    # 9. Images on network paths are not loaded (uses only this computer's own administrative share).
    $png = Join-Path $work "unc.png"
    [IO.File]::WriteAllBytes($png, [Convert]::FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="))
    $unc = "//localhost/" + $png.Replace(":", "$").Replace("\", "/")
    Check "network test image is reachable" (Test-Path $unc.Replace("/", "\")) "($unc; without it the next checks prove nothing)"
    $text = "![unc]($unc)`n`n![local](unc.png)`n"
    $copy = Join-Path $work "unc.md"
    [IO.File]::WriteAllText($copy, $text)
    $mdw.OpenMarkdown($copy)
    Check "open: only the local image is loaded" ($word.ActiveDocument.InlineShapes.Count -eq 1) "($($word.ActiveDocument.InlineShapes.Count))"
    Check "open: blocked image stays in the Markdown" ((Norm $mdw.DocumentMarkdown()) -eq (Norm $text)) (Norm $mdw.DocumentMarkdown())
    $word.ActiveDocument.Content.Delete() | Out-Null
    $mdw.PasteMarkdown($text)
    Check "paste: only the local image is loaded" ($word.ActiveDocument.InlineShapes.Count -eq 1) "($($word.ActiveDocument.InlineShapes.Count))"
    Close-All
}
finally {
    if ($own.Count -gt 0) { $word.Quit(0) }
    [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}
if ($failures) { "$failures check(s) failed"; exit 1 } else { "all checks passed" }
