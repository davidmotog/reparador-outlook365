param([string]$Salida = (Join-Path $PSScriptRoot "Reparador Outlook365.exe"))

$ErrorActionPreference = "Stop"
$framework = [Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()
$compilador = Join-Path $framework "csc.exe"
$argumentos = @(
    "/nologo", "/target:winexe", "/platform:anycpu", "/optimize+", "/codepage:65001", "/out:$Salida"
    "/reference:System.Windows.Forms.dll", "/reference:System.Drawing.dll"
    (Join-Path $PSScriptRoot "Programa.cs"), (Join-Path $PSScriptRoot "Motor.cs")
    (Join-Path $PSScriptRoot "Office.cs")
)
& $compilador @argumentos
if ($LASTEXITCODE -ne 0) { throw "No se pudo compilar Reparador Outlook365." }
Get-Item -LiteralPath $Salida
