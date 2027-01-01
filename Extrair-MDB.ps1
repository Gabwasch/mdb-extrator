<#
.SYNOPSIS
    Desbloqueia, valida e extrai o conteudo de arquivos .mdb/.accdb para CSV.

.DESCRIPTION
    Nao exige Microsoft Access nem o Access Database Engine instalados.
    Usa o provider Jet 4.0 que ja vem no Windows (msjet40.dll), disponivel
    somente em 32 bits -- por isso o script se relanca sozinho em 32-bit.
    Se houver ACE instalado, ele e usado como alternativa (e para .accdb).

    Para cada arquivo o script:
      1. remove o Mark of the Web (arquivos vindos de SharePoint/Teams/web);
      2. identifica o formato pelo cabecalho (Jet 3 / Jet 4 / ACE);
      3. detecta protecao por senha;
      4. exporta cada tabela de usuario para um CSV (UTF-8, delimitador ';');
      5. gera _INVENTARIO.csv e _TABELAS.csv com o resumo.

    Abre os bancos sempre em modo somente leitura -- nao altera os originais.

.PARAMETER Pasta
    Pasta com os arquivos. Padrao: a pasta onde o script esta.

.PARAMETER Saida
    Pasta de destino dos CSVs. Padrao: <Pasta>\_extraido

.PARAMETER Xlsx
    Alem dos CSVs, consolida tudo em uma planilha unica (exige Excel instalado).

.PARAMETER SemDesbloqueio
    Nao remove o Mark of the Web dos arquivos.

.EXAMPLE
    .\Extrair-MDB.ps1

.EXAMPLE
    .\Extrair-MDB.ps1 -Pasta "D:\bases" -Saida "D:\saida" -Xlsx
#>
[CmdletBinding()]
param(
    [string]$Pasta = $PSScriptRoot,
    [string]$Saida,
    [switch]$Xlsx,
    [switch]$SemDesbloqueio
)

# ---------------------------------------------------------------------------
# Relanca em 32 bits: o provider Jet 4.0 nativo do Windows so existe em 32-bit.
# ---------------------------------------------------------------------------
if ([Environment]::Is64BitProcess) {
    $ps32 = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $ps32)) {
        Write-Error 'PowerShell 32-bit nao encontrado neste Windows.'
        exit 1
    }
    Write-Host '[i] Relancando em PowerShell 32-bit (necessario para o Jet 4.0)...' -ForegroundColor DarkGray
    $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath)
    if ($PSBoundParameters.ContainsKey('Pasta')) { $a += @('-Pasta', $Pasta) }
    if ($PSBoundParameters.ContainsKey('Saida')) { $a += @('-Saida', $Saida) }
    if ($Xlsx)           { $a += '-Xlsx' }
    if ($SemDesbloqueio) { $a += '-SemDesbloqueio' }
    & $ps32 $a
    exit $LASTEXITCODE
}

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

# ---------------------------------------------------------------------------
# Funcoes
# ---------------------------------------------------------------------------

function Get-FormatoBanco {
    param([Parameter(Mandatory)][string]$Caminho)
    $buf   = New-Object byte[] 24
    $lidos = 0
    $fs = [System.IO.File]::Open($Caminho, 'Open', 'Read', 'ReadWrite')
    try { $lidos = $fs.Read($buf, 0, 24) } finally { $fs.Dispose() }

    if ($lidos -lt 24) {
        return [pscustomobject]@{ Valido = $false; Formato = 'arquivo truncado ou vazio'; Versao = -1 }
    }
    $magica = [System.Text.Encoding]::ASCII.GetString($buf, 4, 15)
    if ($magica -ne 'Standard Jet DB' -and $magica -ne 'Standard ACE DB') {
        return [pscustomobject]@{ Valido = $false; Formato = "nao e um banco Access (magica='$magica')"; Versao = -1 }
    }
    $v = $buf[20]
    switch ($v) {
        0       { $nome = 'Jet 3 - Access 97' }
        1       { $nome = 'Jet 4 - Access 2000-2003' }
        2       { $nome = 'ACE 12 - Access 2007' }
        3       { $nome = 'ACE 14 - Access 2010+' }
        4       { $nome = 'ACE 16 - Access 2016+' }
        5       { $nome = 'ACE 17' }
        default { $nome = ('desconhecido (0x{0:X2})' -f $v) }
    }
    [pscustomobject]@{ Valido = $true; Formato = $nome; Versao = $v }
}

function Open-Banco {
    param([Parameter(Mandatory)][string]$Caminho)
    $ext = [System.IO.Path]::GetExtension($Caminho).ToLowerInvariant()
    if ($ext -eq '.accdb') {
        # Jet 4.0 nao le .accdb -- precisa de ACE.
        $provs = @('Microsoft.ACE.OLEDB.16.0', 'Microsoft.ACE.OLEDB.12.0')
    } else {
        # Jet 4.0 primeiro: nao exige instalacao e ainda le Access 97 (que o ACE recusa).
        $provs = @('Microsoft.Jet.OLEDB.4.0', 'Microsoft.ACE.OLEDB.12.0', 'Microsoft.ACE.OLEDB.16.0')
    }
    $erro = 'nenhum provider OLEDB disponivel'
    foreach ($p in $provs) {
        try {
            $cn = New-Object System.Data.OleDb.OleDbConnection("Provider=$p;Data Source=$Caminho;Mode=Read")
            $cn.Open()
            return [pscustomobject]@{ Conexao = $cn; Provider = $p; Erro = $null }
        } catch {
            $erro = $_.Exception.Message
            # Senha nao se resolve trocando de provider.
            if ($erro -match 'senha|password|palavra-passe') { break }
        }
    }
    [pscustomobject]@{ Conexao = $null; Provider = $null; Erro = $erro }
}

function ConvertTo-NomeSeguro {
    param([string]$Texto, [int]$Max = 80)
    $invalidos = [System.IO.Path]::GetInvalidFileNameChars()
    $sb = New-Object System.Text.StringBuilder
    foreach ($c in $Texto.ToCharArray()) {
        if ($invalidos -contains $c) { [void]$sb.Append('_') } else { [void]$sb.Append($c) }
    }
    $r = $sb.ToString().Trim()
    if ($r.Length -gt $Max) { $r = $r.Substring(0, $Max) }
    if ([string]::IsNullOrWhiteSpace($r)) { $r = 'tabela' }
    $r
}

function Get-NomeAba {
    # Excel limita nomes de aba a 31 caracteres. Cortar so o fim apagaria
    # justamente o que diferencia arquivos como "...estoque 01" e "...estoque 14",
    # entao o corte e no meio, preservando inicio e fim.
    # AllowEmptyCollection: sem isso o PowerShell recusa o HashSet vazio da 1a chamada.
    param(
        [string]$Texto,
        [AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$Usados
    )
    $n = $Texto -replace '[\\/\*\?\[\]:]', '_'
    $n = $n.Trim("'").Trim()
    if ([string]::IsNullOrWhiteSpace($n)) { $n = 'aba' }
    if ($n.Length -gt 31) { $n = $n.Substring(0, 13) + '~' + $n.Substring($n.Length - 17) }
    $base = $n
    $i = 2
    while (-not $Usados.Add($n)) {
        $sufixo = "($i)"
        $corte  = [Math]::Min($base.Length, 31 - $sufixo.Length)
        $n = $base.Substring(0, $corte) + $sufixo
        $i++
    }
    $n
}

function Export-TabelaCsv {
    param(
        [Parameter(Mandatory)][System.Data.DataTable]$Tabela,
        [Parameter(Mandatory)][string]$Destino
    )
    $cols = @($Tabela.Columns | ForEach-Object { $_.ColumnName })
    if ($Tabela.Rows.Count -gt 0) {
        $Tabela.Rows | Select-Object -Property $cols |
            Export-Csv -LiteralPath $Destino -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    } else {
        # Tabela vazia: Export-Csv nao escreveria nem o cabecalho, e o cabecalho
        # (o layout das colunas) costuma ser justamente o que interessa.
        $hdr = ($cols | ForEach-Object { '"' + ($_ -replace '"', '""') + '"' }) -join ';'
        [System.IO.File]::WriteAllText($Destino, $hdr + "`r`n", (New-Object System.Text.UTF8Encoding($true)))
    }
}

# ---------------------------------------------------------------------------
# Preparacao
# ---------------------------------------------------------------------------

if ([string]::IsNullOrWhiteSpace($Pasta)) { $Pasta = (Get-Location).Path }
if (-not (Test-Path -LiteralPath $Pasta)) { Write-Error "Pasta nao encontrada: $Pasta"; exit 1 }
$Pasta = (Resolve-Path -LiteralPath $Pasta).Path

if ([string]::IsNullOrWhiteSpace($Saida)) { $Saida = Join-Path $Pasta '_extraido' }
if (-not (Test-Path -LiteralPath $Saida)) { New-Item -ItemType Directory -Path $Saida -Force | Out-Null }
$Saida = (Resolve-Path -LiteralPath $Saida).Path

$arquivos = @(Get-ChildItem -LiteralPath $Pasta -File |
    Where-Object { $_.Extension -match '^\.(mdb|accdb)$' } | Sort-Object Name)

Write-Host ''
Write-Host "Pasta de origem : $Pasta"
Write-Host "Pasta de saida  : $Saida"
Write-Host "Arquivos        : $($arquivos.Count)"
Write-Host ''
if ($arquivos.Count -eq 0) { Write-Warning 'Nenhum .mdb/.accdb encontrado na pasta.'; exit 0 }

$inventario = New-Object System.Collections.ArrayList
$detalhe    = New-Object System.Collections.ArrayList

# ---------------------------------------------------------------------------
# Processamento
# ---------------------------------------------------------------------------

foreach ($arq in $arquivos) {
    Write-Host ("-> {0}" -f $arq.Name) -ForegroundColor Cyan

    # 1. Mark of the Web
    $tinhaMotw = $false
    try {
        Get-Content -LiteralPath $arq.FullName -Stream Zone.Identifier -ErrorAction Stop | Out-Null
        $tinhaMotw = $true
    } catch { }
    if ($tinhaMotw -and -not $SemDesbloqueio) {
        try {
            Unblock-File -LiteralPath $arq.FullName
            Write-Host '   [ok] Mark of the Web removido' -ForegroundColor DarkGray
        } catch {
            Write-Host "   [!] falha ao desbloquear: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }

    # 2. Formato pelo cabecalho
    try { $fmt = Get-FormatoBanco -Caminho $arq.FullName }
    catch { $fmt = [pscustomobject]@{ Valido = $false; Formato = "erro de leitura: $($_.Exception.Message)"; Versao = -1 } }
    Write-Host ("   formato: {0}" -f $fmt.Formato) -ForegroundColor DarkGray

    if ($tinhaMotw) { $motwTxt = 'sim' } else { $motwTxt = 'nao' }
    $linhaInv = [ordered]@{
        Arquivo     = $arq.Name
        TamanhoKB   = [math]::Round($arq.Length / 1KB, 1)
        Formato     = $fmt.Formato
        MOTW        = $motwTxt
        Provider    = ''
        Status      = ''
        Tabelas     = 0
        TotalLinhas = 0
        Observacao  = ''
    }

    if (-not $fmt.Valido) {
        $linhaInv.Status = 'FALHA'
        $linhaInv.Observacao = $fmt.Formato
        [void]$inventario.Add([pscustomobject]$linhaInv)
        Write-Host '   [X] ignorado' -ForegroundColor Red
        continue
    }

    # 3. Conexao / senha
    $res = Open-Banco -Caminho $arq.FullName
    if (-not $res.Conexao) {
        if ($res.Erro -match 'senha|password|palavra-passe') {
            $linhaInv.Status = 'SENHA'
            $linhaInv.Observacao = 'protegido por senha'
            Write-Host '   [X] protegido por senha' -ForegroundColor Yellow
        } else {
            $linhaInv.Status = 'FALHA'
            $linhaInv.Observacao = $res.Erro
            Write-Host "   [X] $($res.Erro)" -ForegroundColor Red
        }
        [void]$inventario.Add([pscustomobject]$linhaInv)
        continue
    }
    $linhaInv.Provider = $res.Provider
    Write-Host ("   provider: {0}" -f $res.Provider) -ForegroundColor DarkGray

    $cn = $res.Conexao
    try {
        $schema = $cn.GetOleDbSchemaTable([System.Data.OleDb.OleDbSchemaGuid]::Tables, @($null, $null, $null, 'TABLE'))
        $nomes  = @($schema.Rows | ForEach-Object { $_['TABLE_NAME'] })
        $linhaInv.Tabelas = $nomes.Count

        if ($nomes.Count -eq 0) {
            $linhaInv.Observacao = 'sem tabelas de usuario'
            Write-Host '   [!] nenhuma tabela de usuario' -ForegroundColor Yellow
        }

        $baseNome = ConvertTo-NomeSeguro ([System.IO.Path]::GetFileNameWithoutExtension($arq.Name))
        $destDir  = Join-Path $Saida $baseNome
        if ($nomes.Count -gt 0 -and -not (Test-Path -LiteralPath $destDir)) {
            New-Item -ItemType Directory -Path $destDir -Force | Out-Null
        }

        foreach ($t in $nomes) {
            $dt = New-Object System.Data.DataTable
            try {
                $cmd = $cn.CreateCommand()
                $cmd.CommandText = "SELECT * FROM [$t]"
                $da = New-Object System.Data.OleDb.OleDbDataAdapter($cmd)
                [void]$da.Fill($dt)
            } catch {
                $obsTab = $_.Exception.Message
                Write-Host ("   [X] tabela '{0}': {1}" -f $t, $obsTab) -ForegroundColor Red
                [void]$detalhe.Add([pscustomobject]@{
                    Arquivo = $arq.Name; Tabela = $t; Colunas = 0; Linhas = 0; Csv = ''; Colunas_Nomes = $obsTab })
                $dt.Dispose()
                continue
            }

            $linhas = $dt.Rows.Count
            $csv = Join-Path $destDir ((ConvertTo-NomeSeguro $t) + '.csv')
            Export-TabelaCsv -Tabela $dt -Destino $csv
            $linhaInv.TotalLinhas += $linhas

            if ($linhas -eq 0) { $marca = '  (vazia - so o layout)' } else { $marca = '' }
            Write-Host ("   [ok] {0}: {1} col, {2} linhas{3}" -f $t, $dt.Columns.Count, $linhas, $marca) -ForegroundColor Green

            [void]$detalhe.Add([pscustomobject]@{
                Arquivo       = $arq.Name
                Tabela        = $t
                Colunas       = $dt.Columns.Count
                Linhas        = $linhas
                Csv           = $csv.Substring($Saida.Length).TrimStart('\')
                Colunas_Nomes = (@($dt.Columns | ForEach-Object { $_.ColumnName }) -join ' | ')
            })
            $dt.Dispose()
        }
        if ([string]::IsNullOrEmpty($linhaInv.Status)) { $linhaInv.Status = 'OK' }
    } catch {
        $linhaInv.Status = 'FALHA'
        $linhaInv.Observacao = $_.Exception.Message
        Write-Host "   [X] $($_.Exception.Message)" -ForegroundColor Red
    } finally {
        if ($cn.State -ne 'Closed') { $cn.Close() }
        $cn.Dispose()
    }
    [void]$inventario.Add([pscustomobject]$linhaInv)
}

# ---------------------------------------------------------------------------
# Relatorios
# ---------------------------------------------------------------------------

$invCsv = Join-Path $Saida '_INVENTARIO.csv'
$tabCsv = Join-Path $Saida '_TABELAS.csv'
$inventario | Export-Csv -LiteralPath $invCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';'
if ($detalhe.Count -gt 0) {
    $detalhe | Export-Csv -LiteralPath $tabCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';'
}

Write-Host ''
Write-Host '=========================== RESUMO ===========================' -ForegroundColor White
$inventario | Format-Table Arquivo, Formato, MOTW, Status, Tabelas, TotalLinhas -AutoSize
$ok    = @($inventario | Where-Object { $_.Status -eq 'OK' }).Count
$senha = @($inventario | Where-Object { $_.Status -eq 'SENHA' }).Count
$falha = @($inventario | Where-Object { $_.Status -eq 'FALHA' }).Count
Write-Host ("OK: {0}   com senha: {1}   falha: {2}" -f $ok, $senha, $falha)
Write-Host ''
Write-Host "Inventario : $invCsv"
if ($detalhe.Count -gt 0) { Write-Host "Tabelas    : $tabCsv" }
Write-Host "CSVs       : $Saida"

# ---------------------------------------------------------------------------
# Consolidacao opcional em planilha unica (requer Excel instalado)
# ---------------------------------------------------------------------------

if ($Xlsx) {
    Write-Host ''
    Write-Host 'Consolidando em planilha unica...' -ForegroundColor Cyan
    $xl = $null
    try { $xl = New-Object -ComObject Excel.Application }
    catch { Write-Warning 'Excel nao encontrado nesta maquina -- os CSVs continuam validos.' }

    if ($xl) {
        try {
            $xl.Visible = $false
            $xl.DisplayAlerts = $false
            $wb = $xl.Workbooks.Add()
            while ($wb.Sheets.Count -gt 1) { $wb.Sheets.Item($wb.Sheets.Count).Delete() }

            $usados = New-Object System.Collections.Generic.HashSet[string]
            $lista  = New-Object System.Collections.ArrayList

            # Relatorios primeiro.
            [void]$lista.Add([pscustomobject]@{ Caminho = $invCsv; Rotulo = '_INVENTARIO' })
            if (Test-Path -LiteralPath $tabCsv) {
                [void]$lista.Add([pscustomobject]@{ Caminho = $tabCsv; Rotulo = '_TABELAS' })
            }

            # Uma aba por tabela, nomeada pelo ARQUIVO de origem -- com 14 bases
            # de nome parecido, o nome da tabela sozinho nao distingue nada.
            $porArquivo = $detalhe | Group-Object Arquivo
            foreach ($g in $porArquivo) {
                foreach ($d in $g.Group) {
                    if ([string]::IsNullOrEmpty($d.Csv)) { continue }
                    $rot = [System.IO.Path]::GetFileNameWithoutExtension($d.Arquivo)
                    if ($g.Count -gt 1) { $rot = "$rot - $($d.Tabela)" }
                    [void]$lista.Add([pscustomobject]@{ Caminho = (Join-Path $Saida $d.Csv); Rotulo = $rot })
                }
            }

            $primeiro = $true
            foreach ($item in $lista) {
                if (-not (Test-Path -LiteralPath $item.Caminho)) { continue }
                $nomeAba = Get-NomeAba -Texto $item.Rotulo -Usados $usados

                if ($primeiro) { $ws = $wb.Sheets.Item(1); $primeiro = $false }
                else { $ws = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wb.Sheets.Item($wb.Sheets.Count)) }
                $ws.Name = $nomeAba

                # Importa respeitando UTF-8 e o delimitador ';'
                $qt = $ws.QueryTables.Add("TEXT;$($item.Caminho)", $ws.Range('A1'))
                $qt.TextFilePlatform             = 65001   # UTF-8
                $qt.TextFileParseType            = 1       # delimitado
                $qt.TextFileSemicolonDelimiter   = $true
                $qt.TextFileCommaDelimiter       = $false
                $qt.TextFileConsecutiveDelimiter = $false
                $qt.AdjustColumnWidth            = $true
                [void]$qt.Refresh($false)
                $qt.Delete()
                $ws.Rows.Item(1).Font.Bold = $true
            }

            $destXlsx = Join-Path $Saida '_CONSOLIDADO.xlsx'
            if (Test-Path -LiteralPath $destXlsx) { Remove-Item -LiteralPath $destXlsx -Force }
            $wb.SaveAs($destXlsx, 51)   # 51 = xlOpenXMLWorkbook
            $wb.Close($false)
            Write-Host "Planilha   : $destXlsx" -ForegroundColor Green
        } catch {
            Write-Warning "Falha ao consolidar: $($_.Exception.Message)"
        } finally {
            if ($xl) {
                $xl.Quit()
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
            }
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    }
}

Write-Host ''
