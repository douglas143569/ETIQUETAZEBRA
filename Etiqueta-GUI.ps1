# =====================================================================
#  Etiqueta-GUI.ps1  -  Janela para imprimir UMA etiqueta na Zebra ZT230
#  Abra pelo atalho "Imprimir Etiqueta.bat".
#  (Para imprimir varias de uma vez, use "Imprimir Lote.bat".)
# =====================================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
. (Join-Path $PSScriptRoot "ZplBuilder.ps1")

$form = New-Object System.Windows.Forms.Form
$form.Text = "Imprimir Etiqueta - Zebra ZT230"
$form.Size = New-Object System.Drawing.Size(460, 730)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$fonte = New-Object System.Drawing.Font("Segoe UI", 10)

function AddLabel($txt, $y) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $txt; $l.Location = New-Object System.Drawing.Point(20, $y)
    $l.Size = New-Object System.Drawing.Size(410, 20)
    $l.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($l)
}
function AddBox($y, $h, $val, $multi) {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point(22, $y)
    $t.Size = New-Object System.Drawing.Size(400, $h)
    $t.Font = $fonte; $t.Text = $val
    if ($multi) { $t.Multiline = $true; $t.ScrollBars = "Vertical" }
    $form.Controls.Add($t)
    return $t
}

AddLabel "Equipamento:" 10;  $tbEqui = AddBox 30 26 "" $false
AddLabel "Marca:" 60;        $tbMarca = AddBox 80 26 "" $false
AddLabel "Modelo:" 110;      $tbMod = AddBox 130 26 "" $false
AddLabel "Colaborador (Tecnico):" 160; $tbTec = AddBox 180 26 "DOUGLAS" $false
AddLabel "Data:" 210;        $tbData = AddBox 230 26 (Get-Date -Format "dd/MM/yy") $false
AddLabel "Atendimento:" 260; $tbAtd = AddBox 280 26 "ESTOQUE" $false
AddLabel "Solucao:" 310;     $tbSol = AddBox 330 55 "" $true
AddLabel "Configuracoes (em branco p/ escrever a mao):" 388; $tbCfg = AddBox 408 50 "" $true
AddLabel "Contabil:" 462;    $tbCont = AddBox 482 26 "" $false
AddLabel "Serie:" 512;       $tbSer = AddBox 532 26 "" $false
AddLabel "Copias:" 562;      $tbCop = AddBox 582 26 "1" $false

$btn = New-Object System.Windows.Forms.Button
$btn.Text = "IMPRIMIR"
$btn.Location = New-Object System.Drawing.Point(22, 620)
$btn.Size = New-Object System.Drawing.Size(400, 48)
$btn.Font = New-Object System.Drawing.Font("Segoe UI", 13, [System.Drawing.FontStyle]::Bold)
$btn.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
$btn.ForeColor = [System.Drawing.Color]::White
$form.Controls.Add($btn)

$btn.Add_Click({
    $cont = $tbCont.Text.Trim(); $ser = $tbSer.Text.Trim()
    if ($cont -eq "" -or $ser -eq "") {
        [System.Windows.Forms.MessageBox]::Show("Preencha CONTABIL e SERIE.", "Atencao", "OK", "Warning") | Out-Null
        return
    }
    $cop = 1; [int]::TryParse($tbCop.Text.Trim(), [ref]$cop) | Out-Null
    if ($cop -lt 1) { $cop = 1 }
    try {
        $zpl = New-EtiquetaZpl -Equipamento $tbEqui.Text -Marca $tbMarca.Text -Modelo $tbMod.Text `
            -Tecnico $tbTec.Text -Data $tbData.Text -Atendimento $tbAtd.Text `
            -Solucao $tbSol.Text -Config $tbCfg.Text -Contabil $cont -Serie $ser -Copias $cop
        Send-Zpl $zpl
        [System.Windows.Forms.MessageBox]::Show("Etiqueta enviada! ($cop copia(s))", "OK", "OK", "Information") | Out-Null
        $tbCont.Text = ""; $tbSer.Text = ""; $tbSol.Text = ""; $tbCfg.Text = ""
        $tbEqui.Focus()
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Falha ao imprimir:`n$($_.Exception.Message)`n`nImpressora ligada? (IP $($Global:ZebraIP))",
            "Erro", "OK", "Error") | Out-Null
    }
})

$form.Topmost = $true
[void]$form.ShowDialog()
