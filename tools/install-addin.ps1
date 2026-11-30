param(
    [switch]$Uninstall,
    [string]$Configuration = "Release"
)
# Installs the MarkdownWord Word add-in for the current user (no admin rights needed):
#   1. builds it, 2. copies it to %LOCALAPPDATA%\MarkdownWord\Addin,
#   3. writes the COM registration and the Word add-in entry under HKCU.
# Word must be closed; the add-in is loaded at the next Word start.
$ErrorActionPreference = "Stop"

$clsid = "{65183615-370A-4473-8A95-07DB4F9AC26E}"
$progId = "MarkdownWord.Connect"
$className = "MarkdownWord.Addin.Connect"
$dest = Join-Path $env:LOCALAPPDATA "MarkdownWord\Addin"
$addinKey = "HKCU:\Software\Microsoft\Office\Word\Addins\$progId"
# 32-bit Office on 64-bit Windows reads the Wow6432Node view; write both.
$clsidKeys = @("HKCU:\Software\Classes\CLSID\$clsid", "HKCU:\Software\Classes\Wow6432Node\CLSID\$clsid")
$progIdKey = "HKCU:\Software\Classes\$progId"

function Remove-Registration {
    foreach ($k in $clsidKeys + @($progIdKey, $addinKey)) {
        if (Test-Path $k) { Remove-Item $k -Recurse -Force }
    }
}

if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    Write-Warning "Word läuft. Bitte Word schließen, sonst können die Dateien nicht ersetzt werden."
}

if ($Uninstall) {
    Remove-Registration
    if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
    "MarkdownWord wurde entfernt."
    return
}

$root = Split-Path $PSScriptRoot -Parent
$project = Join-Path $root "src\MarkdownWord.Addin\MarkdownWord.Addin.csproj"
dotnet build $project -c $Configuration --nologo -v q
if ($LASTEXITCODE) { throw "Build fehlgeschlagen." }
$bin = Join-Path $root "src\MarkdownWord.Addin\bin\$Configuration\net48"

New-Item -ItemType Directory -Force $dest | Out-Null
Copy-Item (Join-Path $bin "*") $dest -Recurse -Force

$dll = Join-Path $dest "MarkdownWord.Addin.dll"
$assembly = [Reflection.AssemblyName]::GetAssemblyName($dll)
$codeBase = ([Uri]$dll).AbsoluteUri
$version = $assembly.Version.ToString()

Remove-Registration
foreach ($k in $clsidKeys) {
    New-Item -Path $k -Value $progId -Force | Out-Null
    New-Item -Path "$k\ProgId" -Value $progId -Force | Out-Null
    New-Item -Path "$k\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" -Force | Out-Null
    foreach ($server in @("$k\InprocServer32", "$k\InprocServer32\$version")) {
        New-Item -Path $server -Value "mscoree.dll" -Force | Out-Null
        if ($server -like "*InprocServer32") { Set-ItemProperty $server -Name ThreadingModel -Value "Both" }
        Set-ItemProperty $server -Name Class -Value $className
        Set-ItemProperty $server -Name Assembly -Value $assembly.FullName
        Set-ItemProperty $server -Name RuntimeVersion -Value "v4.0.30319"
        Set-ItemProperty $server -Name CodeBase -Value $codeBase
    }
}
New-Item -Path $progIdKey -Value $progId -Force | Out-Null
New-Item -Path "$progIdKey\CLSID" -Value $clsid -Force | Out-Null

New-Item -Path $addinKey -Force | Out-Null
Set-ItemProperty $addinKey -Name FriendlyName -Value "MarkdownWord"
Set-ItemProperty $addinKey -Name Description -Value "Markdown-Dateien in Word öffnen, bearbeiten und speichern"
Set-ItemProperty $addinKey -Name LoadBehavior -Value 3 -Type DWord

"MarkdownWord $version installiert nach $dest"
"Beim nächsten Start von Word erscheint die Registerkarte 'Markdown'."
