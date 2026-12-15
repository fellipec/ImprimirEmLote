param(
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$Paths
)

$ErrorActionPreference = "Stop"

# Expande os caminhos recebidos pelo menu "Enviar para" e ignora arquivos temporarios do Word.
$files = @(
    foreach ($path in $Paths) {
        if (Test-Path -LiteralPath $path -PathType Leaf) {
            $item = Get-Item -LiteralPath $path
            if ($item.Extension -ieq ".docx" -and $item.Name -notlike "~$*") {
                $item.FullName
            }
        }
    }
) | Select-Object -Unique

if ($files.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show(
        "Nenhum arquivo DOCX valido foi recebido.",
        "Imprimir DOCX",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
    exit 1
}

$word = $null
$documents = $null
$printed = 0
$errors = New-Object System.Collections.Generic.List[string]

try {
    # Inicia uma instancia propria do Word; nao fecha uma sessao que o usuario ja esteja usando.
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $documents = $word.Documents

    foreach ($file in $files) {
        $doc = $null
        try {
            $doc = $documents.Open($file, $false, $true, $false)
            # Background=false faz o Word aguardar o processamento do trabalho de impressao.
            $doc.PrintOut($false)
            $printed++
        }
        catch {
            $errors.Add(("{0}: {1}" -f [IO.Path]::GetFileName($file), $_.Exception.Message))
        }
        finally {
            if ($null -ne $doc) {
                try { $doc.Close(0) } catch {}
                try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
            }
        }
    }
}
catch {
    $errors.Add("Nao foi possivel iniciar ou controlar o Microsoft Word: " + $_.Exception.Message)
}
finally {
    if ($null -ne $word) {
        try { $word.Quit(0) } catch {}
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($documents) } catch {}
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Add-Type -AssemblyName System.Windows.Forms
if ($errors.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show(
        "$printed documento(s) enviado(s) para a impressora padrao.",
        "Imprimir DOCX",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
}
else {
    $message = "$printed documento(s) enviado(s).`r`n`r`nFalhas:`r`n" + ($errors -join "`r`n")
    [System.Windows.Forms.MessageBox]::Show(
        $message,
        "Imprimir DOCX - alguns arquivos falharam",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    ) | Out-Null
}
