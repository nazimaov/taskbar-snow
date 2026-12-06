$ErrorActionPreference = "Stop"

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
    throw "Компилятор C# не найден по пути: $csc"
}

$source = Join-Path $PSScriptRoot "Program.cs"
$output = Join-Path $PSScriptRoot "TaskbarSnow.exe"

& $csc `
    /target:winexe `
    /optimize+ `
    /nologo `
    /utf8output `
    /out:"$output" `
    /r:System.dll `
    /r:System.Drawing.dll `
    /r:System.Windows.Forms.dll `
    "$source"

if ($LASTEXITCODE -ne 0) {
    throw "Ошибка компиляции (код $LASTEXITCODE)"
}

Write-Output "Сборка успешно завершена: $output"
