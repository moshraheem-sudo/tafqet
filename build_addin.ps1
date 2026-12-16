$ErrorActionPreference = 'Stop'
$gac = 'C:\Windows\assembly'
$names = @('Microsoft.Office.Interop.Word', 'Microsoft.Office.Interop.Excel', 'Microsoft.Office.Interop.PowerPoint', 'office', 'Extensibility')
$references = foreach ($name in $names) {
    $file = Get-ChildItem $gac -Recurse -Filter "$name.dll" -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
    if (-not $file -and $name -eq 'office') {
        $file = Get-ChildItem $gac -Recurse -Filter 'OFFICE.DLL' -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
    }
    if (-not $file) { throw "Office interop assembly missing: $name" }
    "/reference:$file"
}
$csc = "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { throw 'NET Framework C# compiler missing' }
$source = Get-ChildItem "$PSScriptRoot\addin_src" -Filter '*.cs' | Select-Object -ExpandProperty FullName
& $csc /nologo /target:library "/out:$PSScriptRoot\bin\TafqeetOffice.dll" @references /reference:System.Windows.Forms.dll /reference:System.Drawing.dll @source
if ($LASTEXITCODE -ne 0) { throw 'Office add-in compilation failed' }
