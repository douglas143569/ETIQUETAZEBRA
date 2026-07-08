# =====================================================================
#  ZplBuilder.ps1  -  Funcoes compartilhadas (modelo da etiqueta + envio)
#  Usado por Etiqueta-GUI.ps1, Imprimir-Lote.ps1 e Imprimir-Etiqueta.ps1
# =====================================================================

# ---- Impressora Zebra ZT230 300dpi de rede ----
$Global:ZebraIP    = "10.0.84.16"
$Global:ZebraPorta = 9100

# Carrega IP/porta salvos (se existir arquivo de config)
$Global:ZebraCfgFile = Join-Path $PSScriptRoot "impressora.cfg"
if (Test-Path $Global:ZebraCfgFile) {
    $l = @(Get-Content $Global:ZebraCfgFile)
    if ($l.Count -ge 1 -and $l[0].Trim() -ne "") { $Global:ZebraIP = $l[0].Trim() }
    if ($l.Count -ge 2 -and $l[1].Trim() -ne "") { $Global:ZebraPorta = [int]$l[1].Trim() }
}

# Salva IP/porta para os proximos usos
function Save-ZebraConfig([string]$ip, [int]$porta) {
    Set-Content -Path $Global:ZebraCfgFile -Value @($ip, $porta) -Encoding ASCII
    $Global:ZebraIP = $ip
    $Global:ZebraPorta = $porta
}

# Testa a conexao TCP com a impressora (timeout 2s)
function Test-Zebra {
    try {
        $c = New-Object System.Net.Sockets.TcpClient
        $iar = $c.BeginConnect($Global:ZebraIP, $Global:ZebraPorta, $null, $null)
        $ok = $iar.AsyncWaitHandle.WaitOne(2000, $false)
        $conectou = ($ok -and $c.Connected)
        if ($conectou) { $c.EndConnect($iar) }
        $c.Close()
        return $conectou
    } catch { return $false }
}

# Limpa caracteres de controle do ZPL e converte quebras de linha
function San([string]$t) {
    if ($null -eq $t) { return "" }
    $t = $t -replace '[\^~]', ' '
    $t = $t -replace "`r`n", '\&' -replace "`n", '\&' -replace "`r", '\&'
    return $t.Trim()
}

# Largura (em pontos) de um codigo de barras Code 128
function BcWidth128([string]$data, [int]$mod) {
    if ($null -eq $data) { $data = "" }
    $len = $data.Length
    if ($data -match '^\d+$') {
        if ($len % 2 -eq 0) { $n = $len / 2 } else { $n = [int](($len - 1) / 2) + 2 }
    } else {
        $n = $len
    }
    if ($n -lt 1) { $n = 1 }
    return ((11 * $n + 35) * $mod)   # start + dados + check + stop
}

# Posicao X para centralizar uma largura na etiqueta
function CenterX([int]$width, [int]$pw = 472) {
    $x = [int](($pw - $width) / 2)
    if ($x -lt 0) { $x = 0 }
    return $x
}

# Monta o ZPL de UMA etiqueta (4 x 7 cm, 300 dpi)
function New-EtiquetaZpl {
    param(
        [string]$Equipamento = "",
        [string]$Marca       = "",
        [string]$Modelo      = "",
        [string]$Tecnico     = "",
        [string]$Data        = "",
        [string]$Atendimento = "",
        [string]$Solucao     = "",
        [string]$Config      = "",
        [string]$Contabil    = "",
        [string]$Serie       = "",
        [int]   $Copias      = 1
    )
    $titulo = (San (("$Equipamento $Marca $Modelo") -replace '\s+', ' '))
    $sol = San $Solucao
    $cfg = San $Config
    $atd = San $Atendimento
    $tec = San $Tecnico
    $mod = 2
    $xC = CenterX (BcWidth128 $Contabil $mod)
    $xS = CenterX (BcWidth128 $Serie    $mod)
    $cnt = San $Contabil
    $srl = San $Serie
@"
^XA
^CI28
^PW472
^LL827
^LH0,0

^FO0,8^A0N,32,20^FB472,1,0,C^FDEQUIPAMENTO LIBERADO^FS
^FO0,44^A0N,26,17^FB472,2,2,C^FD$titulo^FS

^FO0,110^A0N,23,21^FB472,1,0,C^FDTECNICO: $tec^FS
^FO0,136^A0N,23,21^FB472,1,0,C^FDDATA: $Data^FS
^FO0,162^A0N,23,19^FB472,1,0,C^FDATENDIMENTO: $atd^FS

^FO0,210^A0N,24,19^FB472,1,0,C^FDSOLUCAO^FS
^FO11,236^GB450,95,2^FS
^FO11,244^A0N,21,19^FB450,3,2,C^FD$sol^FS

^FO0,340^A0N,22,16^FB472,1,0,C^FDCONFIGURACOES DO EQUIPAMENTO^FS
^FO11,364^GB450,90,2^FS
^FO11,372^A0N,21,19^FB450,3,2,C^FD$cfg^FS

^FO0,460^A0N,38,36^FB472,1,0,C^FDCONTABIL^FS
^FO$xC,505^BY$mod,3,90^BCN,90,N,N,N^FD$Contabil^FS
^FO0,600^A0N,30,28^FB472,1,0,C^FD$cnt^FS

^FO0,652^A0N,38,36^FB472,1,0,C^FDSERIE^FS
^FO$xS,697^BY$mod,3,90^BCN,90,N,N,N^FD$Serie^FS
^FO0,792^A0N,28,26^FB472,1,0,C^FD$srl^FS

^PQ$Copias
^XZ
"@
}

# Envia um bloco ZPL para a impressora via TCP 9100
function Send-Zpl([string]$zpl) {
    $client = New-Object System.Net.Sockets.TcpClient
    $client.Connect($Global:ZebraIP, $Global:ZebraPorta)
    $stream = $client.GetStream()
    $bytes  = [System.Text.Encoding]::GetEncoding(1252).GetBytes($zpl)
    $stream.Write($bytes, 0, $bytes.Length)
    $stream.Flush(); $stream.Close(); $client.Close()
}
