# =====================================================================
#  Etiquetas.ps1  -  Aplicativo unico de impressao (Zebra ZT230)
#  Abas: Uma Etiqueta | Lote (Excel) | Configuracoes
#  Abra pelo atalho "Etiquetas Zebra.bat".
# =====================================================================
param([switch]$SmokeTest)
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
. (Join-Path $PSScriptRoot "ZplBuilder.ps1")

# ---- Paleta / fontes ----
$corPrim   = [System.Drawing.Color]::FromArgb(0, 120, 215)
$corPrimEsc= [System.Drawing.Color]::FromArgb(0, 90, 158)
$corFundo  = [System.Drawing.Color]::FromArgb(245, 246, 248)
$corTexto  = [System.Drawing.Color]::FromArgb(32, 32, 32)
$fLabel    = New-Object System.Drawing.Font("Segoe UI", 9,  [System.Drawing.FontStyle]::Bold)
$fInput    = New-Object System.Drawing.Font("Segoe UI", 11)
$fMono     = New-Object System.Drawing.Font("Consolas", 10)

# ---- Helpers de UI ----
function NewLabel($parent, $text, $x, $y, $w) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.Size = New-Object System.Drawing.Size($w, 20); $l.Font = $fLabel
    $l.ForeColor = $corTexto; $parent.Controls.Add($l); return $l
}
function NewText($parent, $x, $y, $w, $h, $val, $multi) {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point($x, $y)
    $t.Size = New-Object System.Drawing.Size($w, $h); $t.Font = $fInput; $t.Text = $val
    if ($multi) { $t.Multiline = $true; $t.ScrollBars = "Vertical" }
    $parent.Controls.Add($t); return $t
}
function StyleButton($b, $primary) {
    $b.FlatStyle = "Flat"; $b.FlatAppearance.BorderSize = 0
    $b.Font = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $b.ForeColor = [System.Drawing.Color]::White
    if ($primary) { $b.BackColor = $corPrim } else { $b.BackColor = [System.Drawing.Color]::FromArgb(120, 130, 140) }
    $b.Cursor = "Hand"
}

# ---------- Janela ----------
$form = New-Object System.Windows.Forms.Form
$form.Text = "Impressao de Etiquetas - Zebra ZT230"
$form.Size = New-Object System.Drawing.Size(780, 660)
$form.MinimumSize = New-Object System.Drawing.Size(780, 660)
$form.StartPosition = "CenterScreen"
$form.BackColor = $corFundo

# TabControl (adicionado antes do header p/ o docking funcionar)
$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = "Fill"; $tabs.Padding = New-Object System.Drawing.Point(14, 6)
$tabs.Font = New-Object System.Drawing.Font("Segoe UI", 10)
$form.Controls.Add($tabs)

# Header
$header = New-Object System.Windows.Forms.Panel
$header.Dock = "Top"; $header.Height = 62; $header.BackColor = $corPrimEsc
$form.Controls.Add($header)

$hTitle = New-Object System.Windows.Forms.Label
$hTitle.Text = "  Impressao de Etiquetas  -  Zebra ZT230"
$hTitle.Dock = "Left"; $hTitle.AutoSize = $true
$hTitle.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 15, [System.Drawing.FontStyle]::Bold)
$hTitle.ForeColor = [System.Drawing.Color]::White; $hTitle.TextAlign = "MiddleLeft"
$hTitle.Padding = New-Object System.Windows.Forms.Padding(6, 16, 0, 0)
$header.Controls.Add($hTitle)

$hStatus = New-Object System.Windows.Forms.Label
$hStatus.Dock = "Right"; $hStatus.Width = 250; $hStatus.TextAlign = "MiddleRight"
$hStatus.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$hStatus.ForeColor = [System.Drawing.Color]::White
$hStatus.Padding = New-Object System.Windows.Forms.Padding(0, 0, 12, 0)
$header.Controls.Add($hStatus)
function AtualizaStatus { $hStatus.Text = "Impressora: $($Global:ZebraIP):$($Global:ZebraPorta)" }
AtualizaStatus

# =====================================================================
#  ABA 1 - UMA ETIQUETA
# =====================================================================
$tab1 = New-Object System.Windows.Forms.TabPage; $tab1.Text = "  Uma Etiqueta  "
$tab1.BackColor = [System.Drawing.Color]::White; $tabs.TabPages.Add($tab1)

# Coluna esquerda
NewLabel $tab1 "Equipamento:" 22 18 200            | Out-Null
$eEqui = NewText $tab1 22 40 300 26 "" $false
NewLabel $tab1 "Marca:" 22 76 200                  | Out-Null
$eMarca = NewText $tab1 22 98 300 26 "" $false
NewLabel $tab1 "Modelo:" 22 134 200                | Out-Null
$eMod = NewText $tab1 22 156 300 26 "" $false
NewLabel $tab1 "Colaborador (Tecnico):" 22 192 300 | Out-Null
$eTec = NewText $tab1 22 214 300 26 "DOUGLAS" $false

# Coluna direita
NewLabel $tab1 "Contabil (codigo de barras):" 360 18 320 | Out-Null
$eCont = NewText $tab1 360 40 340 26 "" $false
NewLabel $tab1 "Serie (codigo de barras):" 360 76 320    | Out-Null
$eSer = NewText $tab1 360 98 340 26 "" $false
NewLabel $tab1 "Data:" 360 134 150                | Out-Null
$eData = NewText $tab1 360 156 150 26 (Get-Date -Format "dd/MM/yy") $false
NewLabel $tab1 "Atendimento:" 520 134 180         | Out-Null
$eAtd = NewText $tab1 520 156 180 26 "ESTOQUE" $false
NewLabel $tab1 "Copias:" 360 192 100              | Out-Null
$eCop = NewText $tab1 360 214 80 26 "1" $false

# Campos largos
NewLabel $tab1 "Solucao:" 22 250 300              | Out-Null
$eSol = NewText $tab1 22 272 678 56 "" $true
NewLabel $tab1 "Configuracoes (deixe em branco para escrever a mao):" 22 336 500 | Out-Null
$eCfg = NewText $tab1 22 358 678 52 "" $true

# Botoes
$bImp1 = New-Object System.Windows.Forms.Button
$bImp1.Text = "IMPRIMIR ETIQUETA"; $bImp1.Location = '22,432'; $bImp1.Size = '470,52'
StyleButton $bImp1 $true; $tab1.Controls.Add($bImp1)

$bLimpa = New-Object System.Windows.Forms.Button
$bLimpa.Text = "LIMPAR"; $bLimpa.Location = '510,432'; $bLimpa.Size = '190,52'
StyleButton $bLimpa $false; $tab1.Controls.Add($bLimpa)

$bLimpa.Add_Click({
    $eEqui.Text=""; $eMarca.Text=""; $eMod.Text=""; $eCont.Text=""; $eSer.Text=""
    $eSol.Text=""; $eCfg.Text=""; $eEqui.Focus()
})

$bImp1.Add_Click({
    if ($eCont.Text.Trim() -eq "" -or $eSer.Text.Trim() -eq "") {
        [System.Windows.Forms.MessageBox]::Show("Preencha CONTABIL e SERIE.", "Atencao", "OK", "Warning") | Out-Null
        return
    }
    $cop = 1; [int]::TryParse($eCop.Text.Trim(), [ref]$cop) | Out-Null
    if ($cop -lt 1) { $cop = 1 }
    try {
        $zpl = New-EtiquetaZpl -Equipamento $eEqui.Text -Marca $eMarca.Text -Modelo $eMod.Text `
            -Tecnico $eTec.Text -Data $eData.Text -Atendimento $eAtd.Text `
            -Solucao $eSol.Text -Config $eCfg.Text -Contabil $eCont.Text.Trim() -Serie $eSer.Text.Trim() -Copias $cop
        Send-Zpl $zpl
        [System.Windows.Forms.MessageBox]::Show("Etiqueta enviada! ($cop copia(s))", "OK", "OK", "Information") | Out-Null
        $eCont.Text=""; $eSer.Text=""; $eSol.Text=""; $eCfg.Text=""; $eEqui.Focus()
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Falha ao imprimir:`n$($_.Exception.Message)`n`nImpressora ligada? (IP $($Global:ZebraIP))", "Erro", "OK", "Error") | Out-Null
    }
})

# =====================================================================
#  ABA 2 - LOTE (EXCEL)
# =====================================================================
$tab2 = New-Object System.Windows.Forms.TabPage; $tab2.Text = "  Lote (Excel)  "
$tab2.BackColor = [System.Drawing.Color]::White; $tabs.TabPages.Add($tab2)

# Caixa de colar (Fill) - adicionada PRIMEIRO para o docking dar certo
$lTxt = New-Object System.Windows.Forms.TextBox
$lTxt.Dock = "Fill"; $lTxt.Multiline = $true; $lTxt.ScrollBars = "Both"; $lTxt.WordWrap = $false
$lTxt.Font = $fMono; $lTxt.BorderStyle = "FixedSingle"
$tab2.Controls.Add($lTxt)

# Painel do topo (data / copias / instrucao)
$topP = New-Object System.Windows.Forms.Panel
$topP.Dock = "Top"; $topP.Height = 96; $topP.BackColor = [System.Drawing.Color]::White
$tab2.Controls.Add($topP)
NewLabel $topP "Data (vale para todas):" 14 14 200 | Out-Null
$lData = NewText $topP 200 11 120 26 (Get-Date -Format "dd/MM/yy") $false
NewLabel $topP "Copias por etiqueta:" 360 14 160 | Out-Null
$lCop = NewText $topP 520 11 60 26 "1" $false
$lHelp = New-Object System.Windows.Forms.Label
$lHelp.Text = "Cole as linhas do Excel abaixo (Ctrl+V). Uma etiqueta por linha. O cabecalho e ignorado.`r`nOrdem: CONTABIL | SERIE | EQUIPAMENTO | MARCA | MODELO | SOLUCAO | ATENDIMENTO | COLABORADOR"
$lHelp.Location = '14,50'; $lHelp.Size = '720,40'; $lHelp.Font = New-Object System.Drawing.Font("Segoe UI", 8)
$topP.Controls.Add($lHelp)

# Painel do rodape (status + botao IMPRIMIR TODAS) - sempre visivel
$botP = New-Object System.Windows.Forms.Panel
$botP.Dock = "Bottom"; $botP.Height = 70; $botP.BackColor = [System.Drawing.Color]::White
$tab2.Controls.Add($botP)

$lStat = New-Object System.Windows.Forms.Label
$lStat.Location = '14,14'; $lStat.Size = '470,44'
$lStat.Font = New-Object System.Drawing.Font("Segoe UI", 9); $botP.Controls.Add($lStat)

$bLote = New-Object System.Windows.Forms.Button
$bLote.Text = "IMPRIMIR TODAS"; $bLote.Size = New-Object System.Drawing.Size(220, 52)
$bLote.Location = New-Object System.Drawing.Point(500, 9)
StyleButton $bLote $true; $botP.Controls.Add($bLote)

# Reposiciona o botao/status conforme a largura real do rodape (sempre visivel)
$reflow = {
    $bLote.Left = [Math]::Max(240, $botP.ClientSize.Width - $bLote.Width - 16)
    $bLote.Top  = [int](($botP.ClientSize.Height - $bLote.Height) / 2)
    $lStat.Left = 14
    $lStat.Width = [Math]::Max(120, $bLote.Left - 28)
}
$botP.Add_SizeChanged($reflow)
& $reflow

function Col($arr, $i) { if ($i -lt $arr.Count) { return [string]$arr[$i] } else { return "" } }

$bLote.Add_Click({
    $data = $lData.Text.Trim()
    $cop = 1; [int]::TryParse($lCop.Text.Trim(), [ref]$cop) | Out-Null
    if ($cop -lt 1) { $cop = 1 }
    $itens = @(); $ign = 0
    foreach ($linha in ($lTxt.Text -split "`r?`n")) {
        if ($linha.Trim() -eq "") { continue }
        $c = $linha -split "`t"
        if ((Col $c 0).Trim().ToUpper() -eq "CONTABIL") { continue }
        if ($c.Count -lt 2) { $ign++; continue }
        $itens += ,$c
    }
    if ($itens.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Nenhuma linha valida. Cole os dados do Excel (colunas separadas por TAB).", "Atencao", "OK", "Warning") | Out-Null
        return
    }
    $total = $itens.Count * $cop
    $extra = if ($cop -gt 1) { " x $cop = $total impressoes" } else { "" }
    if ([System.Windows.Forms.MessageBox]::Show("Imprimir $($itens.Count) etiqueta(s)$extra?", "Confirmar", "YesNo", "Question") -ne "Yes") { return }
    $ok = 0; $erros = 0
    foreach ($c in $itens) {
        try {
            $zpl = New-EtiquetaZpl -Contabil (Col $c 0) -Serie (Col $c 1) -Equipamento (Col $c 2) `
                -Marca (Col $c 3) -Modelo (Col $c 4) -Solucao (Col $c 5) -Atendimento (Col $c 6) `
                -Tecnico (Col $c 7) -Data $data -Copias $cop
            Send-Zpl $zpl; $ok++
        } catch { $erros++ }
    }
    $msg = "Enviadas: $ok etiqueta(s)."
    if ($ign -gt 0) { $msg += "  Ignoradas: $ign." }
    if ($erros -gt 0) {
        $msg += "  FALHAS: $erros (impressora ligada? IP $($Global:ZebraIP))."
        [System.Windows.Forms.MessageBox]::Show($msg, "Concluido com erros", "OK", "Warning") | Out-Null
    } else {
        [System.Windows.Forms.MessageBox]::Show($msg, "Concluido", "OK", "Information") | Out-Null
    }
    $lStat.Text = $msg
})

# =====================================================================
#  ABA 3 - CONFIGURACOES
# =====================================================================
$tab3 = New-Object System.Windows.Forms.TabPage; $tab3.Text = "  Configuracoes  "
$tab3.BackColor = [System.Drawing.Color]::White; $tabs.TabPages.Add($tab3)

NewLabel $tab3 "IP da impressora:" 22 30 200 | Out-Null
$cIP = NewText $tab3 22 52 250 26 $Global:ZebraIP $false
NewLabel $tab3 "Porta:" 300 30 120 | Out-Null
$cPorta = NewText $tab3 300 52 100 26 "$($Global:ZebraPorta)" $false

$bTest = New-Object System.Windows.Forms.Button
$bTest.Text = "TESTAR CONEXAO"; $bTest.Location = '22,100'; $bTest.Size = '230,46'
StyleButton $bTest $false; $tab3.Controls.Add($bTest)

$bSalvar = New-Object System.Windows.Forms.Button
$bSalvar.Text = "SALVAR"; $bSalvar.Location = '270,100'; $bSalvar.Size = '160,46'
StyleButton $bSalvar $true; $tab3.Controls.Add($bSalvar)

$cStat = New-Object System.Windows.Forms.Label
$cStat.Location = '22,162'; $cStat.Size = '600,30'; $cStat.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$tab3.Controls.Add($cStat)

$cInfo = New-Object System.Windows.Forms.Label
$cInfo.Text = "A impressora Zebra usa a porta 9100 (RAW/ZPL). O IP fica salvo em 'impressora.cfg'.`r`nModelo da etiqueta: 4 x 7 cm (300 dpi). Se precisar trocar o tamanho, me avise."
$cInfo.Location = '22,210'; $cInfo.Size = '700,60'; $cInfo.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$cInfo.ForeColor = [System.Drawing.Color]::FromArgb(90,90,90); $tab3.Controls.Add($cInfo)

$bSalvar.Add_Click({
    $porta = 9100; [int]::TryParse($cPorta.Text.Trim(), [ref]$porta) | Out-Null
    Save-ZebraConfig $cIP.Text.Trim() $porta
    AtualizaStatus
    $cStat.ForeColor = [System.Drawing.Color]::FromArgb(0,140,0)
    $cStat.Text = "Salvo: $($Global:ZebraIP):$($Global:ZebraPorta)"
})
$bTest.Add_Click({
    $porta = 9100; [int]::TryParse($cPorta.Text.Trim(), [ref]$porta) | Out-Null
    $Global:ZebraIP = $cIP.Text.Trim(); $Global:ZebraPorta = $porta
    $cStat.Text = "Testando..."; $cStat.Refresh()
    if (Test-Zebra) {
        $cStat.ForeColor = [System.Drawing.Color]::FromArgb(0,140,0)
        $cStat.Text = "Conexao OK com $($Global:ZebraIP):$($Global:ZebraPorta)"
    } else {
        $cStat.ForeColor = [System.Drawing.Color]::FromArgb(200,0,0)
        $cStat.Text = "SEM conexao com $($Global:ZebraIP):$($Global:ZebraPorta) (ligada? na rede?)"
    }
    AtualizaStatus
})

$eEqui.Select()
if ($SmokeTest) {
    $form.StartPosition = "Manual"; $form.Location = New-Object System.Drawing.Point(-3000, -3000)
    $form.ShowInTaskbar = $false; $tabs.SelectedTab = $tab2
    $form.Show(); [System.Windows.Forms.Application]::DoEvents()
    $bmp = New-Object System.Drawing.Bitmap($form.Width, $form.Height)
    $form.DrawToBitmap($bmp, (New-Object System.Drawing.Rectangle(0, 0, $form.Width, $form.Height)))
    $out = Join-Path $env:TEMP "etiq_smoke.png"; $bmp.Save($out); $bmp.Dispose()
    Write-Host ("SmokeTest: botao '{0}' visivel={1} bounds={2} | PNG={3}" -f $bLote.Text, $bLote.Visible, $bLote.Bounds, $out)
    $form.Close(); $form.Dispose()
}
else { [void]$form.ShowDialog() }
