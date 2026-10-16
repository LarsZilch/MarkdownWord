param(
    [Parameter(Mandatory)] [string]$Markdown,
    [string]$OutDir = (Join-Path $env:TEMP "mdw-roundtrip")
)
# Integration check against real Word:
#   .md -> .docx (MarkdownWord) -> opened and re-saved by Word (+ PDF) -> .md
# and prints the differences between the original and the final Markdown.
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
$cli = Join-Path $root "src\MarkdownWord.Cli"
New-Item -ItemType Directory -Force $OutDir | Out-Null

$name = [IO.Path]::GetFileNameWithoutExtension($Markdown)
$docx = Join-Path $OutDir "$name.docx"
$wordDocx = Join-Path $OutDir "$name.word.docx"
$pdf = Join-Path $OutDir "$name.pdf"
$back = Join-Path (Split-Path (Resolve-Path $Markdown)) "$name.back.md"

dotnet run --project $cli -- md2docx $Markdown $docx
if ($LASTEXITCODE) { throw "md2docx failed" }

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$own = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id | Where-Object { $before -notcontains $_ })
try {
    $doc = $word.Documents.Open($docx, $false, $true)
    "Word: paragraphs=$($doc.Paragraphs.Count) tables=$($doc.Tables.Count) footnotes=$($doc.Footnotes.Count) images=$($doc.InlineShapes.Count) lists=$($doc.Lists.Count)"
    $doc.SaveAs2($wordDocx, 16)
    $doc.ExportAsFixedFormat($pdf, 17)
    $doc.Close($false)
}
finally {
    # Never quit a Word instance the user is working in.
    if ($own.Count -gt 0 -and $word.Documents.Count -eq 0) { $word.Quit() }
    [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}

dotnet run --no-build --project $cli -- docx2md $wordDocx $back
"PDF: $pdf"
"Back: $back"
Compare-Object (Get-Content $Markdown) (Get-Content $back) -SyncWindow 3
Remove-Item $back
