# =====================================================================
#  Imprimir-Etiqueta.ps1  -  Imprime UMA etiqueta pela linha de comando.
#
#  Exemplo:
#   .\Imprimir-Etiqueta.ps1 -Contabil "902831" -Serie "EST6PETK24004766" `
#        -Equipamento "FORTINET" -Marca "FORTIGATE" -Modelo "60F" `
#        -Solucao "ATUALIZACAO DA FIRMWARE" -Atendimento "ESTOQUE" -Tecnico "DOUGLAS"
# =====================================================================

param(
    [string]$Equipamento = "",
    [string]$Marca       = "",
    [string]$Modelo      = "",
    [string]$Tecnico     = "DOUGLAS",
    [string]$Data        = (Get-Date -Format "dd/MM/yy"),
    [string]$Atendimento = "ESTOQUE",
    [string]$Solucao     = "",
    [string]$Config      = "",
    [string]$Contabil    = "",
    [string]$Serie       = "",
    [int]   $Copias      = 1,
    [switch]$Salvar
)

. (Join-Path $PSScriptRoot "ZplBuilder.ps1")

$zpl = New-EtiquetaZpl -Equipamento $Equipamento -Marca $Marca -Modelo $Modelo `
    -Tecnico $Tecnico -Data $Data -Atendimento $Atendimento `
    -Solucao $Solucao -Config $Config -Contabil $Contabil -Serie $Serie -Copias $Copias

if ($Salvar) {
    $out = Join-Path $PSScriptRoot "etiqueta_gerada.zpl"
    [System.IO.File]::WriteAllText($out, $zpl, [System.Text.Encoding]::GetEncoding(1252))
    Write-Host "ZPL salvo em: $out"
}

try {
    Send-Zpl $zpl
    Write-Host "Etiqueta enviada com sucesso ($Copias copia(s))." -ForegroundColor Green
}
catch {
    Write-Warning "Falha ao enviar para $($Global:ZebraIP):$($Global:ZebraPorta) -> $($_.Exception.Message)"
}
