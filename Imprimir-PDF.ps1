param(
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$Paths
)

$ErrorActionPreference = "Stop"

$files = @(
    foreach ($path in $Paths) {
        if (Test-Path -LiteralPath $path -PathType Leaf) {
            $item = Get-Item -LiteralPath $path
            if ($item.Extension -ieq ".pdf") {
                $item.FullName
            }
        }
    }
) | Select-Object -Unique

Add-Type -AssemblyName System.Windows.Forms

if ($files.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show(
        "Nenhum arquivo PDF valido foi recebido.",
        "Imprimir PDF",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
    exit 1
}

# Procura o SumatraPDF: primeiro no PATH e em locais comuns; depois no registro.
$sumatra = $null
$cmd = Get-Command "SumatraPDF.exe" -ErrorAction SilentlyContinue
if ($cmd) { $sumatra = $cmd.Source }

$candidates = @(
    "$env:LOCALAPPDATA\SumatraPDF\SumatraPDF.exe",
    "$env:LOCALAPPDATA\Programs\SumatraPDF\SumatraPDF.exe",
    "$env:ProgramFiles\SumatraPDF\SumatraPDF.exe",
    "${env:ProgramFiles(x86)}\SumatraPDF\SumatraPDF.exe"
)

foreach ($key in @(
    "HKCU:\Software\Microsoft\Windows\CurrentVersion\App Paths\SumatraPDF.exe",
    "HKLM:\Software\Microsoft\Windows\CurrentVersion\App Paths\SumatraPDF.exe",
    "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\SumatraPDF.exe"
)) {
    try {
        $value = (Get-Item -LiteralPath $key -ErrorAction Stop).GetValue("")
        if ($value) { $candidates += $value }
    } catch {}
}

if (-not $sumatra) {
    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate -PathType Leaf)) {
            $sumatra = $candidate
            break
        }
    }
}

if (-not $sumatra) {
    [System.Windows.Forms.MessageBox]::Show(
        "Nao encontrei o SumatraPDF.exe. Verifique se o SumatraPDF esta instalado.",
        "Imprimir PDF",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    exit 1
}

$printed = 0
$errors = New-Object System.Collections.Generic.List[string]

foreach ($file in $files) {
    try {
        # Cada PDF e enviado separadamente; -Wait evita iniciar o proximo antes
        # de o Sumatra terminar o comando atual. A impressao vai para a impressora padrao.
        $quotedFile = '"' + $file.Replace('"', '\"') + '"'
        $args = "-print-to-default -silent -exit-when-done $quotedFile"
        $process = Start-Process -FilePath $sumatra -ArgumentList $args -Wait -PassThru
        if ($process.ExitCode -eq 0) {
            $printed++
        } else {
            $errors.Add(("{0}: SumatraPDF retornou codigo {1}." -f [IO.Path]::GetFileName($file), $process.ExitCode))
        }
    }
    catch {
        $errors.Add(("{0}: {1}" -f [IO.Path]::GetFileName($file), $_.Exception.Message))
    }
}

if ($errors.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show(
        "$printed PDF(s) enviado(s) para a impressora padrao.",
        "Imprimir PDF",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
}
else {
    $message = "$printed PDF(s) enviados.`r`n`r`nFalhas:`r`n" + ($errors -join "`r`n")
    [System.Windows.Forms.MessageBox]::Show(
        $message,
        "Imprimir PDF - alguns arquivos falharam",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    ) | Out-Null
}
