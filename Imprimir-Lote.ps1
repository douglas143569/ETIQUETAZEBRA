# =====================================================================
#  Imprimir-Lote.ps1  -  Imprime varias etiquetas coladas do Excel
#  Abra pelo atalho "Imprimir Lote.bat".
#
#  Cole as linhas da planilha (Ctrl+C no Excel). Colunas separadas por TAB.
#  Ordem das colunas:
#    CONTABIL | SERIE | EQUIPAMENTO | MARCA | MODELO | SOLUCAO | ATENDIMENTO | COLABORADOR
# =====================================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
. (Join-Path $PSScriptRoot "ZplBuilder.ps1")

# Pega coluna pelo indice com seguranca
function Col($arr, $i) { if ($i -lt $arr.Count) { return [string]$arr[$i] } else { return "" } }

# ---------- Janela ----------
$form = New-Object System.Windows.Forms.Form
$form.Text = "Imprimir Etiquetas em Lote - Zebra ZT230"
$form.Size = New-Object System.Drawing.Size(720, 560)
$form.StartPosition = "CenterScreen"
$form.MinimumSize = New-Object System.Drawing.Size(640, 480)

# Data do lote
$lblData = New-Object System.Windows.Forms.Label
$lblData.Text = "Data (vale para todas):"
$lblData.Location = '15,18'; $lblData.AutoSize = $true
$lblData.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($lblData)

$tbData = New-Object System.Windows.Forms.TextBox
$tbData.Location = '180,15'; $tbData.Size = '110,26'
$tbData.Font = New-Object System.Drawing.Font("Segoe UI", 11)
$tbData.Text = (Get-Date -Format "dd/MM/yy")
$form.Controls.Add($tbData)

# Copias por etiqueta
$lblCop = New-Object System.Windows.Forms.Label
$lblCop.Text = "Copias por etiqueta:"; $lblCop.Location = '330,18'; $lblCop.AutoSize = $true
$lblCop.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($lblCop)

$tbCop = New-Object System.Windows.Forms.TextBox
$tbCop.Location = '470,15'; $tbCop.Size = '50,26'
$tbCop.Font = New-Object System.Drawing.Font("Segoe UI", 11); $tbCop.Text = "1"
$form.Controls.Add($tbCop)

# Instrucao
$lblHelp = New-Object System.Windows.Forms.Label
$lblHelp.Text = "Cole as linhas do Excel abaixo (uma etiqueta por linha). Ordem das colunas:`r`nCONTABIL | SERIE | EQUIPAMENTO | MARCA | MODELO | SOLUCAO | ATENDIMENTO | COLABORADOR"
$lblHelp.Location = '15,52'; $lblHelp.Size = '680,40'
$lblHelp.Font = New-Object System.Drawing.Font("Segoe UI", 8)
$form.Controls.Add($lblHelp)

# Caixa de colar (cabecalho automatico ignorado)
$txt = New-Object System.Windows.Forms.TextBox
$txt.Location = '15,95'; $txt.Size = '680,330'
$txt.Multiline = $true; $txt.ScrollBars = "Both"; $txt.WordWrap = $false
$txt.Font = New-Object System.Drawing.Font("Consolas", 10)
$txt.Anchor = "Top,Bottom,Left,Right"
$txt.AcceptsTab = $false
$form.Controls.Add($txt)

# Status
$lblStat = New-Object System.Windows.Forms.Label
$lblStat.Location = '15,432'; $lblStat.Size = '480,40'
$lblStat.Anchor = "Bottom,Left,Right"
$lblStat.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$form.Controls.Add($lblStat)

# Botao
$btn = New-Object System.Windows.Forms.Button
$btn.Text = "IMPRIMIR TODAS"
$btn.Location = '510,430'; $btn.Size = '185,48'
$btn.Anchor = "Bottom,Right"
$btn.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
$btn.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
$btn.ForeColor = [System.Drawing.Color]::White
$form.Controls.Add($btn)

$btn.Add_Click({
    $data = $tbData.Text.Trim()
    $cop = 1; [int]::TryParse($tbCop.Text.Trim(), [ref]$cop) | Out-Null
    if ($cop -lt 1) { $cop = 1 }

    $linhas = $txt.Text -split "`r?`n"
    $itens = @()
    $ignoradas = 0
    foreach ($linha in $linhas) {
        if ($linha.Trim() -eq "") { continue }
        $c = $linha -split "`t"
        # Ignora linha de cabecalho
        if ((Col $c 0).Trim().ToUpper() -eq "CONTABIL") { continue }
        if ($c.Count -lt 2) { $ignoradas++; continue }
        $itens += ,$c
    }

    if ($itens.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Nenhuma linha valida para imprimir.`nCole os dados do Excel (colunas separadas por TAB).",
            "Atencao", "OK", "Warning") | Out-Null
        return
    }

    $total = $itens.Count * $cop
    $r = [System.Windows.Forms.MessageBox]::Show(
        "Imprimir $($itens.Count) etiqueta(s)" + $(if ($cop -gt 1) { " x $cop copias = $total impressoes" } else { "" }) + "?",
        "Confirmar", "YesNo", "Question")
    if ($r -ne "Yes") { return }

    $ok = 0; $erros = 0
    foreach ($c in $itens) {
        try {
            $zpl = New-EtiquetaZpl `
                -Contabil    (Col $c 0) `
                -Serie       (Col $c 1) `
                -Equipamento (Col $c 2) `
                -Marca       (Col $c 3) `
                -Modelo      (Col $c 4) `
                -Solucao     (Col $c 5) `
                -Atendimento (Col $c 6) `
                -Tecnico     (Col $c 7) `
                -Data        $data `
                -Copias      $cop
            Send-Zpl $zpl
            $ok++
        }
        catch {
            $erros++
        }
    }

    $msg = "Enviadas: $ok etiqueta(s)."
    if ($ignoradas -gt 0) { $msg += "  Linhas ignoradas (sem colunas): $ignoradas." }
    if ($erros -gt 0) {
        $msg += "  FALHAS de envio: $erros (impressora ligada? IP $($Global:ZebraIP))."
        [System.Windows.Forms.MessageBox]::Show($msg, "Concluido com erros", "OK", "Warning") | Out-Null
    } else {
        [System.Windows.Forms.MessageBox]::Show($msg, "Concluido", "OK", "Information") | Out-Null
    }
    $lblStat.Text = $msg
})

[void]$form.ShowDialog()
