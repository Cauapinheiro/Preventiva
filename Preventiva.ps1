# =============================================================================
# PREVENTIVA WINDOWS SERVER - v8.0
# Novidades: Acoes Recomendadas + Comparacao com execucao anterior
# Requer: PowerShell 5.1+ | Executar como Administrador
# =============================================================================

#Requires -Version 5.1

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding            = [System.Text.Encoding]::UTF8

# =============================================================================
# BLOCO 0 — PARAMETROS CONFIGURÁVEIS
# =============================================================================
$Config = @{
    Raiz              = "C:\Preventiva"
    DiscoLivreCritico = 10
    DiscoLivreAlerta  = 20
    RamLivreCritico   = 10
    RamLivreAlerta    = 20
    CpuCritico        = 90
    CpuAlerta         = 70
    EventosDias       = 30
    UptimeDias        = 180
    UpdateCriticoDias = 60
    UpdateAlertaDias  = 30
    MaxRelatorios     = 30
    ServicosCriticos  = @("W32Time", "Dnscache", "LanmanServer", "Spooler")

    # E-mail (deixe SmtpServidor vazio para nao enviar)
    SmtpServidor      = ""
    SmtpPorta         = 587
    SmtpSsl           = $true
    SmtpUsuario       = ""
    SmtpSenha         = ""
    EmailDe           = ""
    EmailPara         = ""
}

# =============================================================================
# BLOCO 1 — INICIALIZAÇÃO
# =============================================================================
$VersaoScript  = "8.0"
$DataExec      = Get-Date
$TimeStamp     = $DataExec.ToString("yyyyMMdd-HHmm")
$Identificador = $env:COMPUTERNAME

$LogDir      = "$($Config.Raiz)\Logs"
$RepoDir     = "$($Config.Raiz)\Relatorios"
$SnapshotDir = "$($Config.Raiz)\Snapshots"

foreach ($P in @($Config.Raiz, $LogDir, $RepoDir, $SnapshotDir)) {
    if (!(Test-Path $P)) { New-Item -Path $P -ItemType Directory -Force | Out-Null }
}

$LogTecnico      = "$LogDir\Log-$Identificador-$TimeStamp.txt"
$HtmlExec        = "$RepoDir\Preventiva-$Identificador-$TimeStamp.html"
$SnapshotAtual   = "$SnapshotDir\Snapshot-$Identificador-$TimeStamp.json"
$SnapshotPattern = "$SnapshotDir\Snapshot-$Identificador-*.json"

$LogBuffer = [System.Collections.Generic.List[string]]::new()
function Write-Log {
    param([string]$Msg, [string]$Nivel = "INFO")
    $Linha = "[$((Get-Date).ToString('HH:mm:ss'))] [$Nivel] $Msg"
    $LogBuffer.Add($Linha)
    Write-Host $Linha -ForegroundColor $(if ($Nivel -eq "ERRO") {"Red"} elseif ($Nivel -eq "AVISO") {"Yellow"} else {"Cyan"})
}

$IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $IsAdmin) { Write-Log "Sem privilegio de Administrador. Alguns dados podem estar incompletos." "AVISO" }

Write-Log "Iniciando Preventiva v$VersaoScript em $Identificador"

# =============================================================================
# BLOCO 2 — CARREGAR SNAPSHOT ANTERIOR
# =============================================================================
$SnapshotAnterior = $null
$SnapshotAnteriorData = $null

$ArquivosSnap = Get-ChildItem -Path $SnapshotDir -Filter "Snapshot-$Identificador-*.json" -ErrorAction SilentlyContinue |
                Sort-Object LastWriteTime -Descending

if ($ArquivosSnap.Count -gt 0) {
    try {
        $ConteudoSnap = Get-Content $ArquivosSnap[0].FullName -Raw -Encoding UTF8
        $SnapshotAnterior = $ConteudoSnap | ConvertFrom-Json -ErrorAction Stop
        if (-not $SnapshotAnterior.itens -or -not $SnapshotAnterior.data) {
            throw "Estrutura invalida: faltam campos 'itens' ou 'data'"
        }
        $SnapshotAnteriorData = $ArquivosSnap[0].LastWriteTime.ToString('dd/MM/yyyy HH:mm')
        Write-Log "Snapshot anterior carregado: $($ArquivosSnap[0].Name)"
    } catch {
        Write-Log "Snapshot anterior invalido ou corrompido, iniciando sem historico: $($_.Exception.Message)" "AVISO"
        $SnapshotAnterior = $null
    }
} else {
    Write-Log "Nenhum snapshot anterior encontrado. Esta e a primeira execucao." "AVISO"
}

# =============================================================================
# BLOCO 3 — FUNÇÕES AUXILIARES
# =============================================================================
function Format-Bytes {
    param([long]$Bytes)
    if ($Bytes -ge 1TB) { return "{0:N1} TB" -f ($Bytes / 1TB) }
    if ($Bytes -ge 1GB) { return "{0:N1} GB" -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return "{0:N1} MB" -f ($Bytes / 1MB) }
    return "{0:N0} KB" -f ($Bytes / 1KB)
}

function Get-StatusNivel {
    param([decimal]$Valor, [decimal]$Critico, [decimal]$Alerta, [bool]$InverterLogica = $false)
    if ($InverterLogica) {
        if ($Valor -ge $Critico) { return "CRITICO" }
        if ($Valor -ge $Alerta)  { return "OBSERVACAO" }
        return "OPERACIONAL"
    } else {
        if ($Valor -le $Critico) { return "CRITICO" }
        if ($Valor -le $Alerta)  { return "OBSERVACAO" }
        return "OPERACIONAL"
    }
}

# Compara status atual com anterior e retorna tendencia
function Get-Tendencia {
    param([string]$Chave, [string]$StatusAtual)
    if ($null -eq $SnapshotAnterior) { return "novo" }
    $Anterior = $SnapshotAnterior.itens.$Chave
    if ($null -eq $Anterior) { return "novo" }
    $Ordem = @{ "OPERACIONAL" = 0; "OBSERVACAO" = 1; "CRITICO" = 2 }
    $DifOrdem = $Ordem[$StatusAtual] - $Ordem[$Anterior.status]
    if ($DifOrdem -lt 0) { return "melhorou" }
    if ($DifOrdem -gt 0) { return "piorou" }
    return "estavel"
}

# =============================================================================
# BLOCO 4 — COLETA DE DADOS
# =============================================================================
$Itens         = [System.Collections.Generic.List[hashtable]]::new()
$SnapshotDados = @{ itens = @{} }
$Acoes         = [System.Collections.Generic.List[hashtable]]::new()

$TotalCritico    = 0
$TotalObservacao = 0
$TotalOperacional = 0

function Add-Item {
    param(
        [string]$Chave,
        [string]$Nome,
        [string]$Status,
        [string]$Icone,
        [string]$Desc,
        [string]$Detalhe,
        [string]$Categoria,
        [decimal]$ValorNum = -1,
        [string]$Descricao = ""
    )

    $Tendencia = Get-Tendencia -Chave $Chave -StatusAtual $Status

    $Itens.Add(@{
        Chave     = $Chave
        Nome      = $Nome
        Status    = $Status
        Icone     = $Icone
        Desc      = $Desc
        Detalhe   = $Detalhe
        Descricao = $Descricao
        ModalData = ""        # preenchido depois para logs de Event Viewer
        Categoria = $Categoria
        Tendencia = $Tendencia
    })

    # Salva no snapshot
    $SnapshotDados.itens[$Chave] = @{
        status = $Status
        valor  = $ValorNum
        desc   = $Desc
    }

    switch ($Status) {
        "CRITICO"    { $script:TotalCritico++ }
        "OBSERVACAO" { $script:TotalObservacao++ }
        default      { $script:TotalOperacional++ }
    }
}

function Add-Acao {
    param(
        [string]$Prioridade,   # URGENTE | PROGRAMADA | RESOLVIDA
        [string]$Item,
        [string]$AcaoTecnica,
        [string]$AcaoGestora,
        [string]$Icone = "&#128295;"
    )
    $Acoes.Add(@{
        Prioridade  = $Prioridade
        Item        = $Item
        AcaoTecnica = $AcaoTecnica
        AcaoGestora = $AcaoGestora
        Icone       = $Icone
    })
}

# ------------------------------------------------------------------
# 4.1 UPTIME
# ------------------------------------------------------------------
Write-Log "Coletando uptime..."
try {
    $OS     = Get-CimInstance Win32_OperatingSystem
    $Uptime = $DataExec - $OS.LastBootUpTime
    $UptimeStr = "{0}d {1}h {2}m" -f [math]::Floor($Uptime.TotalDays), $Uptime.Hours, $Uptime.Minutes
    $UptimeStatus = if ($Uptime.TotalDays -gt $Config.UptimeDias) { "OBSERVACAO" } else { "OPERACIONAL" }
    $UptimeDetalhe = "Ligado desde: $($OS.LastBootUpTime.ToString('dd/MM/yyyy HH:mm')) | SO: $($OS.Caption)"
    Add-Item "Uptime" "Uptime" $UptimeStatus "&#9200;" $UptimeStr $UptimeDetalhe "Sistema" ([math]::Round($Uptime.TotalDays,0)) -Descricao $(if($UptimeStatus -eq "OBSERVACAO"){"O servidor est&aacute; h&aacute; mais de $($Config.UptimeDias) dias sem reiniciar. Servidores que ficam muito tempo ligados podem acumular falhas de mem&oacute;ria e instabilidades. Recomendamos agendar uma janela de manuten&ccedil;&atilde;o."}else{"O servidor est&aacute; ligado h&aacute; $([math]::Floor($Uptime.TotalDays)) dia(s) sem interrup&ccedil;&otilde;es. Reinicializac&otilde;es recentes indicam que patches e manuten&ccedil;&otilde;es est&atilde;o sendo aplicados corretamente."})

    if ($UptimeStatus -eq "OBSERVACAO") {
        Add-Acao "PROGRAMADA" "Uptime" `
            "Servidor ha mais de $($Config.UptimeDias) dias sem reiniciar. Agendar janela de manutencao para aplicar patches e reiniciar." `
            "O servidor esta ligado ha muito tempo sem reiniciar. Isso pode causar instabilidade. Precisamos agendar uma manutencao programada." `
            "&#9200;"
    }
} catch {
    Write-Log "Erro uptime (linha $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)" "ERRO"
    Add-Item "Uptime" "Uptime" "OBSERVACAO" "&#9200;" "N/D" "Erro ao coletar dado" "Sistema"
}

# ------------------------------------------------------------------
# 4.2 CPU
# ------------------------------------------------------------------
Write-Log "Coletando CPU..."
try {
    $CpuAmostras = 1..3 | ForEach-Object {
        (Get-CimInstance Win32_Processor | Measure-Object -Property LoadPercentage -Average).Average
        Start-Sleep -Seconds 1
    }
    $CpuMedia  = [math]::Round(($CpuAmostras | Measure-Object -Average).Average, 1)
    $CpuStatus = Get-StatusNivel -Valor $CpuMedia -Critico $Config.CpuCritico -Alerta $Config.CpuAlerta -InverterLogica $true
    $CpuInfo   = Get-CimInstance Win32_Processor | Select-Object -First 1
    Add-Item "CPU" "CPU" $CpuStatus "&#128202;" "$CpuMedia% de uso" "Modelo: $($CpuInfo.Name.Trim()) | N&uacute;cleos: $($CpuInfo.NumberOfCores) | L&oacute;gicos: $($CpuInfo.NumberOfLogicalProcessors)" "Desempenho" $CpuMedia -Descricao $(switch($CpuStatus){"CRITICO"{"CPU acima de $($Config.CpuCritico)% ($CpuMedia%). O servidor est&aacute; sobrecarregado. Usu&aacute;rios podem estar sentindo lentid&atilde;o. &Eacute; preciso identificar qual processo est&aacute; consumindo o processador."};"OBSERVACAO"{"CPU em $CpuMedia%, acima do normal. Ainda n&atilde;o &eacute; cr&iacute;tico, mas deve ser monitorado. Picos tempor&aacute;rios s&atilde;o normais, por&eacute;m uso elevado cont&iacute;nuo indica necessidade de investiga&ccedil;&atilde;o."}; default{"CPU operando em $CpuMedia%, dentro do esperado. Nenhuma a&ccedil;&atilde;o necess&aacute;ria."}})

    if ($CpuStatus -eq "CRITICO") {
        Add-Acao "URGENTE" "CPU" `
            "CPU acima de $($Config.CpuCritico)%. Identificar processo consumidor via Task Manager ou Get-Process. Avaliar upgrade de hardware ou redistribuicao de carga." `
            "O servidor esta com processamento em nivel critico ($CpuMedia%). Ha risco de lentidao ou queda de servicos. Precisamos investigar imediatamente." `
            "&#128202;"
    } elseif ($CpuStatus -eq "OBSERVACAO") {
        Add-Acao "PROGRAMADA" "CPU" `
            "CPU em nivel de atencao ($CpuMedia%). Monitorar tendencia nas proximas execucoes. Verificar processos agendados no horario de pico." `
            "O servidor esta com processamento elevado ($CpuMedia%). Nao e critico agora, mas requer acompanhamento para evitar problemas futuros." `
            "&#128202;"
    }
} catch {
    Write-Log "Erro CPU (linha $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)" "ERRO"
    Add-Item "CPU" "CPU" "OBSERVACAO" "&#128202;" "N/D" "Erro ao coletar dado" "Desempenho"
}

# ------------------------------------------------------------------
# 4.3 MEMÓRIA RAM
# ------------------------------------------------------------------
Write-Log "Coletando RAM..."
try {
    $OS2        = Get-CimInstance Win32_OperatingSystem
    $RamTotal   = $OS2.TotalVisibleMemorySize * 1KB
    $RamLivre   = $OS2.FreePhysicalMemory * 1KB
    $RamUsada   = $RamTotal - $RamLivre
    $RamPercLivre = [math]::Round(($RamLivre / $RamTotal) * 100, 1)
    $RamPercUsada = 100 - $RamPercLivre
    $RamStatus  = Get-StatusNivel -Valor $RamPercLivre -Critico $Config.RamLivreCritico -Alerta $Config.RamLivreAlerta
    Add-Item "RAM" "Mem&oacute;ria RAM" $RamStatus "&#129504;" "$RamPercUsada% em uso ($RamPercLivre% livre)" "Usada: $(Format-Bytes $RamUsada) | Livre: $(Format-Bytes $RamLivre) | Total: $(Format-Bytes $RamTotal)" "Desempenho" $RamPercLivre -Descricao $(switch($RamStatus){"CRITICO"{"Menos de $($Config.RamLivreCritico)% de mem&oacute;ria dispon&iacute;vel ($RamPercLivre% livre). Quando a RAM esgota, o sistema passa a usar o disco como mem&oacute;ria, causando lentid&atilde;o severa ou travamento."};"OBSERVACAO"{"Mem&oacute;ria com $RamPercLivre% livre. Ainda funcional, mas com margem reduzida. Verifique se h&aacute; processos com vazamento de mem&oacute;ria (memory leak)."}; default{"Mem&oacute;ria em $RamPercUsada% de uso, dentro do esperado. $(Format-Bytes $RamLivre) dispon&iacute;veis para novas opera&ccedil;&otilde;es."}})

    if ($RamStatus -eq "CRITICO") {
        Add-Acao "URGENTE" "Mem&oacute;ria RAM" `
            "RAM com menos de $($Config.RamLivreCritico)% livre ($RamPercLivre% disponivel). Identificar processo consumidor, reiniciar servicos com vazamento de memoria ou adicionar RAM." `
            "A memoria do servidor esta quase esgotada ($RamPercUsada% em uso). Isso pode causar travamentos e queda de servicos. Acao imediata necessaria." `
            "&#129504;"
    } elseif ($RamStatus -eq "OBSERVACAO") {
        Add-Acao "PROGRAMADA" "Mem&oacute;ria RAM" `
            "RAM com $RamPercLivre% livre. Monitorar crescimento. Verificar se ha servicos com vazamento de memoria (memory leak)." `
            "A memoria do servidor esta com uso elevado ($RamPercUsada%). Requer acompanhamento para evitar problemas." `
            "&#129504;"
    }
} catch {
    Write-Log "Erro RAM (linha $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)" "ERRO"
    Add-Item "RAM" "Mem&oacute;ria RAM" "OBSERVACAO" "&#129504;" "N/D" "Erro ao coletar dado" "Desempenho"
}

# ------------------------------------------------------------------
# 4.4 DISCOS
# ------------------------------------------------------------------
Write-Log "Coletando discos..."
try {
    $Discos = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3"
    foreach ($D in $Discos) {
        if ($D.Size -eq 0) { continue }
        $Perc      = [math]::Round(($D.FreeSpace / $D.Size) * 100, 1)
        $PercUsado = 100 - $Perc
        $StatusD   = Get-StatusNivel -Valor $Perc -Critico $Config.DiscoLivreCritico -Alerta $Config.DiscoLivreAlerta
        $Detalhe   = "Usado: $(Format-Bytes ($D.Size - $D.FreeSpace)) | Livre: $(Format-Bytes $D.FreeSpace) | Total: $(Format-Bytes $D.Size)"
        $Letra     = $D.DeviceID.Replace(":", "")
        $DescDisco = switch ($StatusD) {
            "CRITICO"    { "O disco $($D.DeviceID) tem apenas $Perc% livre ($(Format-Bytes $D.FreeSpace)). Quando um disco enche completamente o servidor pode parar de funcionar, servi&ccedil;os travam e dados podem ser corrompidos. A&ccedil;&atilde;o imediata necess&aacute;ria." }
            "OBSERVACAO" { "O disco $($D.DeviceID) est&aacute; com $PercUsado% ocupado. Ainda h&aacute; espa&ccedil;o, mas a tend&ecirc;ncia de crescimento deve ser monitorada. Planejar limpeza ou expans&atilde;o preventiva." }
            default      { "O disco $($D.DeviceID) est&aacute; com $PercUsado% ocupado e $Perc% livre ($(Format-Bytes $D.FreeSpace) dispon&iacute;veis). Dentro dos par&acirc;metros normais de opera&ccedil;&atilde;o." }
        }
        Add-Item "Disco_$Letra" "Disco $($D.DeviceID)" $StatusD "&#128190;" "$PercUsado% usado ($Perc% livre)" $Detalhe "Armazenamento" $Perc -Descricao $DescDisco

        if ($StatusD -eq "CRITICO") {
            Add-Acao "URGENTE" "Disco $($D.DeviceID)" `
                "Disco com apenas $Perc% livre ($(Format-Bytes $D.FreeSpace)). Limpar arquivos temporarios, logs antigos e lixeira. Avaliar expansao do volume ou adicao de disco." `
                "O disco $($D.DeviceID) esta quase cheio ($PercUsado% ocupado). Se encher completamente, o servidor pode parar de funcionar. Precisamos agir imediatamente." `
                "&#128190;"
        } elseif ($StatusD -eq "OBSERVACAO") {
            Add-Acao "PROGRAMADA" "Disco $($D.DeviceID)" `
                "Disco com $Perc% livre. Programar limpeza preventiva: arquivos temporarios, logs antigos, desfragmentacao se necessario." `
                "O disco $($D.DeviceID) esta com $PercUsado% de uso. Nao e urgente, mas devemos planejar uma limpeza ou expansao em breve." `
                "&#128190;"
        }
    }
} catch {
    Write-Log "Erro discos (linha $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)" "ERRO"
    Add-Item "Disco" "Discos" "OBSERVACAO" "&#128190;" "N/D" "Erro ao coletar dado" "Armazenamento"
}

# ------------------------------------------------------------------
# 4.5 ANTIVÍRUS
# ------------------------------------------------------------------
Write-Log "Coletando antivirus..."
try {
    $SvcAV     = Get-Service | Where-Object { ($_.DisplayName -match "Antivirus|Endpoint|Protection|Defender|CrowdStrike|Symantec|Kaspersky|McAfee|Trend|Sophos") -and ($_.DisplayName -notmatch "Audio|Sound") }
    $AVRunning = $SvcAV | Where-Object { $_.Status -eq "Running" }
    $AVStatus  = if ($AVRunning) { "OPERACIONAL" } else { "CRITICO" }
    $AVDetalhe = if ($AVRunning) { ($AVRunning | Select-Object -First 3 | ForEach-Object { $_.DisplayName }) -join " | " } else { "Nenhuma protecao ativa detectada" }
    Add-Item "Antivirus" "Seguran&ccedil;a Endpoint" $AVStatus "&#128737;" "Prote&ccedil;&atilde;o antiv&iacute;rus" $AVDetalhe "Seguran&ccedil;a" -Descricao $(if($AVStatus -eq "CRITICO"){"Nenhuma prote&ccedil;&atilde;o antiv&iacute;rus ativa detectada. O servidor est&aacute; vulner&aacute;vel a malwares, ransomwares e ataques. Isso &eacute; um risco de seguran&ccedil;a cr&iacute;tico que deve ser resolvido imediatamente."}else{"Prote&ccedil;&atilde;o antiv&iacute;rus ativa e funcionando. O servidor est&aacute; monitorado contra amea&ccedil;as. Certifique-se de que as defini&ccedil;&otilde;es de v&iacute;rus est&atilde;o atualizadas."})

    if ($AVStatus -eq "CRITICO") {
        Add-Acao "URGENTE" "Antiv&iacute;rus" `
            "Nenhum servico de antivirus ativo detectado. Verificar e iniciar o servico imediatamente. Checar se nao foi desativado por atualizacao ou conflito." `
            "O servidor esta sem protecao contra virus ativa. Este e um risco de seguranca critico que precisa ser resolvido agora." `
            "&#128737;"
    }
} catch {
    Write-Log "Erro AV (linha $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)" "ERRO"
    Add-Item "Antivirus" "Seguran&ccedil;a Endpoint" "OBSERVACAO" "&#128737;" "N/D" "Erro ao coletar dado" "Seguran&ccedil;a"
}

# ------------------------------------------------------------------
# 4.6 WINDOWS UPDATE
# ------------------------------------------------------------------
Write-Log "Coletando Windows Update..."
try {
    $UpdateSession = New-Object -ComObject Microsoft.Update.Session
    $Searcher      = $UpdateSession.CreateUpdateSearcher()
    $HistCount     = $Searcher.GetTotalHistoryCount()
    if ($HistCount -gt 0) {
        $UltimoUpdate = $Searcher.QueryHistory(0, 1) | Select-Object -First 1
        $DiasDesde    = [math]::Round(($DataExec - $UltimoUpdate.Date).TotalDays, 0)
        $UpdateStatus = if ($DiasDesde -gt $Config.UpdateCriticoDias) { "CRITICO" } elseif ($DiasDesde -gt $Config.UpdateAlertaDias) { "OBSERVACAO" } else { "OPERACIONAL" }
        $DescUpdate = switch ($UpdateStatus) {
            "CRITICO"    { "Sem atualiza&ccedil;&otilde;es h&aacute; <strong>$DiasDesde dias</strong>. O servidor est&aacute; exposto a vulnerabilidades de seguran&ccedil;a conhecidas. Patches de seguran&ccedil;a s&atilde;o cr&iacute;ticos para proteger contra ataques e explora&ccedil;&otilde;es." }
            "OBSERVACAO" { "O servidor est&aacute; h&aacute; $DiasDesde dias sem atualiza&ccedil;&otilde;es. Recomend&aacute;vel agendar uma janela de patch nas pr&oacute;ximas semanas para manter a seguran&ccedil;a em dia." }
            default      { "&Uacute;ltima atualiza&ccedil;&atilde;o h&aacute; $DiasDesde dia(s). O servidor est&aacute; atualizado com os patches de seguran&ccedil;a mais recentes. Continue agendando atualiza&ccedil;&otilde;es regularmente." }
        }
        Add-Item "WindowsUpdate" "Windows Update" $UpdateStatus "&#128260;" "Atualizado h&aacute; $DiasDesde dias" "&Uacute;ltimo patch: $($UltimoUpdate.Date.ToString('dd/MM/yyyy')) | $($UltimoUpdate.Title.Substring(0, [Math]::Min(60,$UltimoUpdate.Title.Length)))..." "Seguran&ccedil;a" $DiasDesde -Descricao $DescUpdate

        if ($UpdateStatus -eq "CRITICO") {
            Add-Acao "URGENTE" "Windows Update" `
                "Servidor sem atualizacoes ha $DiasDesde dias. Agendar janela de manutencao para aplicar patches de seguranca. Verificar se o Windows Update esta habilitado." `
                "O servidor esta ha $DiasDesde dias sem receber atualizacoes de seguranca. Isso deixa o sistema vulneravel. Precisamos agendar uma atualizacao com urgencia." `
                "&#128260;"
        } elseif ($UpdateStatus -eq "OBSERVACAO") {
            Add-Acao "PROGRAMADA" "Windows Update" `
                "Servidor sem atualizacoes ha $DiasDesde dias. Planejar janela de patch nas proximas semanas." `
                "O servidor esta a $DiasDesde dias sem atualizacoes. Recomendamos agendar uma manutencao para manter a seguranca em dia." `
                "&#128260;"
        }
    } else {
        Add-Item "WindowsUpdate" "Windows Update" "OBSERVACAO" "&#128260;" "Sem hist&oacute;rico" "Nenhuma atualizacao encontrada no historico" "Seguran&ccedil;a"
    }
} catch {
    Write-Log "Erro Windows Update: $_" "AVISO"
    Add-Item "WindowsUpdate" "Windows Update" "OBSERVACAO" "&#128260;" "N/D" "Acesso restrito. Execute como Admin." "Seguran&ccedil;a"
}

# ------------------------------------------------------------------
# 4.7 SERVIÇOS CRÍTICOS
# ------------------------------------------------------------------
Write-Log "Verificando servicos criticos..."
$SvcParados = @()
foreach ($Svc in $Config.ServicosCriticos) {
    try {
        $S = Get-Service -Name $Svc -ErrorAction SilentlyContinue
        if ($S -and $S.Status -ne "Running") { $SvcParados += $S.DisplayName }
    } catch {}
}
$SvcStatus  = if ($SvcParados.Count -gt 0) { "CRITICO" } else { "OPERACIONAL" }
$SvcDetalhe = if ($SvcParados.Count -gt 0) { "Parados: " + ($SvcParados -join " | ") } else { "Todos os $($Config.ServicosCriticos.Count) servicos monitorados estao ativos" }
Add-Item "ServicosCriticos" "Servi&ccedil;os Cr&iacute;ticos" $SvcStatus "&#9881;" "$($SvcParados.Count) servico(s) com problema" $SvcDetalhe "Sistema" -Descricao $(if($SvcStatus -eq "CRITICO"){"Servi&ccedil;os essenciais est&atilde;o parados: $($SvcParados -join ", "). Isso pode estar impactando usu&aacute;rios e outros sistemas que dependem deste servidor."}else{"Todos os $($Config.ServicosCriticos.Count) servi&ccedil;os monitorados est&atilde;o em execu&ccedil;&atilde;o. Nenhuma a&ccedil;&atilde;o necess&aacute;ria."})

if ($SvcStatus -eq "CRITICO") {
    Add-Acao "URGENTE" "Servi&ccedil;os" `
        "Servicos parados: $($SvcParados -join ', '). Iniciar manualmente com Start-Service ou via services.msc. Verificar log de eventos para causa raiz." `
        "Servicos essenciais do servidor estao parados: $($SvcParados -join ', '). Isso pode estar afetando usuarios. Precisamos restabelecer imediatamente." `
        "&#9881;"
}

# ------------------------------------------------------------------
# 4.8 REDE
# ------------------------------------------------------------------
Write-Log "Coletando rede..."
try {
    $Adaptadores = Get-CimInstance Win32_NetworkAdapterConfiguration | Where-Object { $_.IPEnabled -eq $true }
    $IPs         = ($Adaptadores | ForEach-Object { $_.IPAddress | Where-Object { $_ -match '\d+\.\d+\.\d+\.\d+' } }) -join " | "
    $PingGW      = Test-Connection -ComputerName "8.8.8.8" -Count 1 -Quiet -ErrorAction SilentlyContinue
    $PingDNS     = Test-Connection -ComputerName "1.1.1.1"  -Count 1 -Quiet -ErrorAction SilentlyContinue
    $ConStatus   = if ($PingGW -and $PingDNS) { "OPERACIONAL" } elseif ($PingGW -or $PingDNS) { "OBSERVACAO" } else { "CRITICO" }
    $ConDetalhe  = "IPs: $IPs | Google DNS: $(if($PingGW){'OK'}else{'FALHA'}) | Cloudflare: $(if($PingDNS){'OK'}else{'FALHA'})"
    Add-Item "Rede" "Conectividade" $ConStatus "&#127760;" "Rede e DNS" $ConDetalhe "Rede" -Descricao $(switch($ConStatus){"CRITICO"{"Servidor sem conectividade com a internet. Isso impede atualiza&ccedil;&otilde;es, comunica&ccedil;&atilde;o com sistemas externos e monitoramento remoto."};"OBSERVACAO"{"Conectividade parcial detectada. Um dos provedores de DNS est&aacute; inacess&iacute;vel. Pode ser intermitente ou indicar problema na configura&ccedil;&atilde;o de rede."}; default{"Conectividade com a internet funcionando normalmente. DNS respondendo em ambos os provedores testados."}})

    if ($ConStatus -eq "CRITICO") {
        Add-Acao "URGENTE" "Rede" `
            "Servidor sem conectividade externa. Verificar cabo, switch, configuracao de IP e gateway. Checar firewall e DNS." `
            "O servidor esta sem acesso a internet. Isso pode impedir comunicacao com sistemas externos e atualizacoes. Acao imediata necessaria." `
            "&#127760;"
    }
} catch {
    Write-Log "Erro rede (linha $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)" "ERRO"
    Add-Item "Rede" "Conectividade" "OBSERVACAO" "&#127760;" "N/D" "Erro ao coletar dado" "Rede"
}

# ------------------------------------------------------------------
# 4.9 TAREFAS AGENDADAS
# ------------------------------------------------------------------
Write-Log "Verificando tarefas agendadas..."
try {
    $TarefasFalha = Get-ScheduledTask | Where-Object { $_.State -ne "Disabled" -and $_.TaskPath -notmatch "^\\Microsoft\\" } | ForEach-Object {
        $Info = $_ | Get-ScheduledTaskInfo -ErrorAction SilentlyContinue
        if ($Info -and $Info.LastTaskResult -ne 0 -and $Info.LastRunTime -gt (Get-Date).AddDays(-7)) { $_.TaskName }
    } | Where-Object { $_ }
    $TarefaStatus  = if ($TarefasFalha.Count -gt 0) { "OBSERVACAO" } else { "OPERACIONAL" }
    $TarefaDetalhe = if ($TarefasFalha.Count -gt 0) { "Falhas (7 dias): " + (($TarefasFalha | Select-Object -First 3) -join " | ") } else { "Nenhuma falha recente em tarefas agendadas" }
    Add-Item "TarefasAgendadas" "Tarefas Agendadas" $TarefaStatus "&#128197;" "$($TarefasFalha.Count) tarefa(s) com falha" $TarefaDetalhe "Sistema" -Descricao $(if($TarefaStatus -eq "OBSERVACAO"){"$($TarefasFalha.Count) tarefa(s) agendada(s) falharam nos &uacute;ltimos 7 dias. Podem ser backups, limpezas ou sincronizac&otilde;es que n&atilde;o executaram. Verifique o Agendador de Tarefas para o motivo da falha."}else{"Todas as tarefas agendadas executaram com sucesso nos &uacute;ltimos 7 dias. Backups e manuten&ccedil;&otilde;es autom&aacute;ticas est&atilde;o funcionando normalmente."})

    if ($TarefaStatus -eq "OBSERVACAO") {
        Add-Acao "PROGRAMADA" "Tarefas Agendadas" `
            "Tarefas com falha: $($TarefasFalha -join ', '). Verificar no Task Scheduler o motivo da falha e corrigir permissoes ou configuracoes." `
            "Algumas tarefas automaticas do servidor falharam recentemente. Podem ser backups ou manutencoes que nao executaram como esperado." `
            "&#128197;"
    }
} catch {
    Write-Log "Erro tarefas: $_" "AVISO"
    Add-Item "TarefasAgendadas" "Tarefas Agendadas" "OBSERVACAO" "&#128197;" "N/D" "Acesso restrito. Execute como Admin." "Sistema"
}

# ------------------------------------------------------------------
# 4.10 EVENT VIEWER — TODOS OS LOGS COM MODAL DE DETALHES
# ------------------------------------------------------------------
Write-Log "Coletando Event Viewer com detalhes para modal..."
Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

function Escape-Html {
    param([string]$s)
    try   { [System.Web.HttpUtility]::HtmlEncode($s) }
    catch { $s.Replace("&","&amp;").Replace("<","&lt;").Replace(">","&gt;").Replace('"',"&quot;") }
}

# Monta o resumo curto exibido no card (top 3 IDs)
function Build-CardSummary {
    param([object[]]$Eventos, [string]$LogName)
    if (-not $Eventos -or $Eventos.Count -eq 0) { return "" }
    $Agrupados = $Eventos | Group-Object Id | Sort-Object Count -Descending | Select-Object -First 3
    $Html = "<ul>"
    foreach ($G in $Agrupados) {
        $MsgRaw   = $G.Group[0].Message
        if (-not $MsgRaw) { $MsgRaw = "Sem descritivo disponivel" }
        $MsgLimpa = $MsgRaw.Replace("`r`n"," ").Replace("`n"," ").Replace("`r"," ").Trim()
        $MsgCurta = if ($MsgLimpa.Length -gt 100) { $MsgLimpa.Substring(0,97) + "..." } else { $MsgLimpa }
        $NivelIcon = switch ($G.Group[0].Level) { 1{"&#128308;"} 2{"&#128993;"} 3{"&#128997;"} default{"&#9899;"} }
        $Html += "<li>$NivelIcon <strong>ID $($G.Name) ($($G.Count)x):</strong> $(Escape-Html $MsgCurta)</li>"
    }
    $Html += "</ul>"
    return $Html
}

# Monta a tabela completa para o modal (todos os eventos individuais)
function Build-ModalTable {
    param([object[]]$EvtsCrit, [object[]]$EvtsErr, [object[]]$EvtsAviso, [string]$LogName)

    $Todos = @()
    if ($EvtsCrit)  { $Todos += $EvtsCrit  }
    if ($EvtsErr)   { $Todos += $EvtsErr   }
    if ($EvtsAviso) { $Todos += $EvtsAviso }
    $Todos = $Todos | Where-Object { $_ } | Sort-Object TimeCreated -Descending

    if ($Todos.Count -eq 0) { return "<p style='color:#636e72;padding:20px'>Nenhum evento encontrado.</p>" }

    # Agrupa por ID para tabela de resumo
    $Agrupados = $Todos | Group-Object Id | Sort-Object Count -Descending

    $Tabela = @"
<div class="modal-section-title">Resumo por ID de Evento</div>
<table class="modal-table">
<thead><tr>
  <th>N&iacute;vel</th>
  <th>ID</th>
  <th>Ocorr&ecirc;ncias</th>
  <th>Fonte</th>
  <th>&Uacute;ltima Ocorr&ecirc;ncia</th>
  <th>Mensagem</th>
</tr></thead>
<tbody>
"@
    foreach ($G in $Agrupados) {
        $Primeiro    = $G.Group[0]
        $Ultimo      = $G.Group | Sort-Object TimeCreated -Descending | Select-Object -First 1
        $NivelLabel  = switch ($Primeiro.Level) { 1{"<span class='nlvl critico'>Cr&iacute;tico</span>"} 2{"<span class='nlvl erro'>Erro</span>"} 3{"<span class='nlvl aviso'>Aviso</span>"} default{"<span class='nlvl info'>Info</span>"} }
        $MsgRaw      = $Primeiro.Message
        if (-not $MsgRaw) { $MsgRaw = "Sem descritivo" }
        $MsgLimpa    = $MsgRaw.Replace("`r`n"," ").Replace("`n"," ").Replace("`r"," ").Trim()
        $MsgCurta    = if ($MsgLimpa.Length -gt 80) { $MsgLimpa.Substring(0,77) + "..." } else { $MsgLimpa }
        $MsgEscFull  = Escape-Html $MsgLimpa
        $MsgEscCurta = Escape-Html $MsgCurta
        $IdRow       = "modal_row_$($LogName)_$($G.Name)"
        $DataUlt     = if ($Ultimo.TimeCreated) { $Ultimo.TimeCreated.ToString('dd/MM/yyyy HH:mm') } else { "N/D" }
        $Fonte       = Escape-Html ($Primeiro.ProviderName)

        $Tabela += @"
<tr>
  <td>$NivelLabel</td>
  <td><strong>$($G.Name)</strong></td>
  <td><span class="badge-count">$($G.Count)</span></td>
  <td class="fonte-cell">$Fonte</td>
  <td class="data-cell">$DataUlt</td>
  <td class="msg-cell">
    <span id="${IdRow}_s">$MsgEscCurta$(if($MsgLimpa.Length -gt 80){" <a href='#' class='expand-link' onclick=""toggleRow('$IdRow');return false;"">ver mais</a>"})</span>
    $(if($MsgLimpa.Length -gt 80){"<span id='${IdRow}_f' style='display:none'>$MsgEscFull <a href='#' class='expand-link' onclick=""toggleRow('$IdRow');return false;"">ver menos</a></span>"})
  </td>
</tr>
"@
    }
    $Tabela += "</tbody></table>"

    # Linha do tempo: ultimos 10 eventos individuais
    $Ultimos10 = $Todos | Select-Object -First 10
    $Timeline = "<div class='modal-section-title' style='margin-top:24px'>&#128336; &Uacute;ltimos eventos (cronol&oacute;gico)</div><div class='timeline'>"
    foreach ($E in $Ultimos10) {
        $NivelCls = switch ($E.Level) { 1{"critico"} 2{"erro"} 3{"aviso"} default{"info"} }
        $NivelLbl = switch ($E.Level) { 1{"CR&Iacute;TICO"} 2{"ERRO"} 3{"AVISO"} default{"INFO"} }
        $TMsg     = $E.Message
        if (-not $TMsg) { $TMsg = "Sem descritivo" }
        $TMsg     = (Escape-Html ($TMsg.Replace("`r`n"," ").Replace("`n"," ").Trim()))
        if ($TMsg.Length -gt 150) { $TMsg = $TMsg.Substring(0,147) + "..." }
        $TData    = if ($E.TimeCreated) { $E.TimeCreated.ToString('dd/MM/yyyy HH:mm:ss') } else { "N/D" }
        $Timeline += "<div class='tl-item $NivelCls'><div class='tl-dot'></div><div class='tl-body'><span class='tl-nivel'>$NivelLbl</span> <span class='tl-id'>ID $($E.Id)</span> <span class='tl-data'>$TData</span><div class='tl-msg'>$TMsg</div></div></div>"
    }
    $Timeline += "</div>"

    return $Tabela + $Timeline
}

$LogsNames = @("System", "Application", "Security", "Setup")
foreach ($L in $LogsNames) {
    try {
        $DataLimite = (Get-Date).AddDays(-$Config.EventosDias)
        $EvtsCrit = $null; $EvtsErr = $null; $EvtsAviso = $null
        try { $EvtsCrit  = Get-WinEvent -FilterHashtable @{LogName=$L; Level=1; StartTime=$DataLimite} -MaxEvents 100 -EA Stop } catch { Write-Log "Log $L - criticos: $($_.Exception.Message)" "AVISO" }
        try { $EvtsErr   = Get-WinEvent -FilterHashtable @{LogName=$L; Level=2; StartTime=$DataLimite} -MaxEvents 100 -EA Stop } catch { Write-Log "Log $L - erros: $($_.Exception.Message)" "AVISO" }
        try { $EvtsAviso = Get-WinEvent -FilterHashtable @{LogName=$L; Level=3; StartTime=$DataLimite} -MaxEvents  50 -EA Stop } catch { Write-Log "Log $L - avisos: $($_.Exception.Message)" "AVISO" }

        $QtdCrit  = if ($EvtsCrit)  { $EvtsCrit.Count  } else { 0 }
        $QtdErr   = if ($EvtsErr)   { $EvtsErr.Count   } else { 0 }
        $QtdAviso = if ($EvtsAviso) { $EvtsAviso.Count } else { 0 }

        if ($QtdCrit -gt 0) {
            $StatusEvt  = "CRITICO"
            $DescStatus = "Existem <strong>$QtdCrit evento(s) cr&iacute;tico(s)</strong> registrados. Podem indicar falhas de hardware, servi&ccedil;os encerrados abruptamente ou corrompimento de dados. Requer investiga&ccedil;&atilde;o imediata."
            $ResumoCont = "Cr&iacute;ticos: <strong style='color:#d63031'>$QtdCrit</strong> | Erros: <strong>$QtdErr</strong> | Avisos: $QtdAviso &mdash; &uacute;ltimos $($Config.EventosDias) dias"
            $EvtsCard   = @($EvtsCrit) + @($EvtsErr) | Where-Object { $_ }
        } elseif ($QtdErr -gt 0) {
            $StatusEvt  = "OBSERVACAO"
            $DescStatus = "Nenhum evento cr&iacute;tico, mas h&aacute; <strong>$QtdErr erro(s)</strong> registrados. O sistema est&aacute; funcional, por&eacute;m algum componente encontrou problemas que n&atilde;o interromperam o servi&ccedil;o."
            $ResumoCont = "Cr&iacute;ticos: 0 | Erros: <strong style='color:#e17055'>$QtdErr</strong> | Avisos: $QtdAviso &mdash; &uacute;ltimos $($Config.EventosDias) dias"
            $EvtsCard   = @($EvtsErr) | Where-Object { $_ }
        } else {
            $StatusEvt  = "OPERACIONAL"
            $DescStatus = "Nenhum evento cr&iacute;tico ou de erro encontrado nos &uacute;ltimos $($Config.EventosDias) dias. O log est&aacute; limpo. $(if($QtdAviso -gt 0){"H&aacute; <strong>$QtdAviso aviso(s)</strong> informativos que n&atilde;o representam falha."} else {"Nenhum aviso registrado."})"
            $ResumoCont = "Cr&iacute;ticos: 0 | Erros: 0 | Avisos: $QtdAviso &mdash; &uacute;ltimos $($Config.EventosDias) dias"
            $EvtsCard   = @($EvtsAviso) | Where-Object { $_ }
        }

        $ListaCard  = Build-CardSummary -Eventos $EvtsCard -LogName $L
        $Detalhe    = "$ResumoCont$ListaCard"
        $ModalData  = Build-ModalTable -EvtsCrit $EvtsCrit -EvtsErr $EvtsErr -EvtsAviso $EvtsAviso -LogName $L

        # Adiciona item e logo depois injeta o ModalData (campo extra)
        Add-Item "Log_$L" "Log: $L" $StatusEvt "&#128221;" "Integridade do log $L" $Detalhe "Logs" ($QtdCrit + $QtdErr) -Descricao $DescStatus
        $Itens[$Itens.Count - 1].ModalData = $ModalData

    } catch {
        $DescErr = "N&atilde;o foi poss&iacute;vel acessar este log. Isso ocorre quando o script n&atilde;o &eacute; executado como Administrador ou o log est&aacute; vazio."
        Add-Item "Log_$L" "Log: $L" "OBSERVACAO" "&#128221;" "Log restrito" "Acesso negado ou log vazio" "Logs" -Descricao $DescErr
    }
}

# ------------------------------------------------------------------
# DETECTAR ITENS QUE MELHORARAM (para secao de conquistas)
# ------------------------------------------------------------------
$Resolvidos = @()
if ($null -ne $SnapshotAnterior) {
    foreach ($Item in $Itens) {
        if ($Item.Tendencia -eq "melhorou" -and $Item.Status -eq "OPERACIONAL") {
            $Resolvidos += $Item.Nome
        }
    }
}

# =============================================================================
# BLOCO 5 — SALVAR SNAPSHOT ATUAL
# =============================================================================
$SnapshotDados.data       = $DataExec.ToString("yyyy-MM-dd HH:mm")
$SnapshotDados.criticos   = $TotalCritico
$SnapshotDados.observacoes = $TotalObservacao
$SnapshotDados.operacionais = $TotalOperacional
$SnapshotDados.versao     = $VersaoScript

$SnapshotJson = $SnapshotDados | ConvertTo-Json -Depth 5
$Utf8NoBom    = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($SnapshotAtual, $SnapshotJson, $Utf8NoBom)
Write-Log "Snapshot salvo: $SnapshotAtual"

# Rotacionar snapshots antigos (manter os 10 ultimos)
Get-ChildItem -Path $SnapshotDir -Filter "Snapshot-$Identificador-*.json" |
    Sort-Object LastWriteTime -Descending | Select-Object -Skip 10 |
    ForEach-Object { Remove-Item $_.FullName -Force }

# =============================================================================
# BLOCO 6 — GERAÇÃO DO HTML
# =============================================================================
Write-Log "Gerando HTML..."

$Ordem = @{ "CRITICO" = 0; "OBSERVACAO" = 1; "OPERACIONAL" = 2 }
$ItensOrdenados = $Itens | Sort-Object { $Ordem[$_.Status] }

$TotalItens    = $Itens.Count
$DataFormatada = $DataExec.ToString('dd/MM/yyyy HH:mm')
$Score         = [math]::Round((($TotalOperacional / $TotalItens) * 100), 0)
$ScoreLabel    = if ($TotalCritico -gt 0) { "Aten&ccedil;&atilde;o Imediata" } elseif ($TotalObservacao -gt 0) { "Monitorar" } else { "Saud&aacute;vel" }

$ComparacaoInfo = if ($null -ne $SnapshotAnterior) {
    $DifCrit = $TotalCritico - $SnapshotAnterior.criticos
    $DifObs  = $TotalObservacao - $SnapshotAnterior.observacoes
    $DifStr  = ""
    if ($DifCrit -lt 0)    { $DifStr += "<span style='color:#00b894'>&#9660; $([math]::Abs($DifCrit)) cr&iacute;tico(s) resolvido(s)</span> &nbsp;" }
    elseif ($DifCrit -gt 0){ $DifStr += "<span style='color:#d63031'>&#9650; $DifCrit cr&iacute;tico(s) novo(s)</span> &nbsp;" }
    if ($DifObs -lt 0)     { $DifStr += "<span style='color:#00b894'>&#9660; $([math]::Abs($DifObs)) observa&ccedil;&atilde;o(es) resolvida(s)</span>" }
    elseif ($DifObs -gt 0) { $DifStr += "<span style='color:#fdcb6e'>&#9650; $DifObs observa&ccedil;&atilde;o(es) nova(s)</span>" }
    if ($DifStr -eq "")    { $DifStr  = "<span style='color:#b2bec3'>Sem alteracoes desde a ultima execucao</span>" }
    "Comparado com ${SnapshotAnteriorData}: $DifStr"
} else {
    "<span style='color:#b2bec3'>Primeira execu&ccedil;&atilde;o &mdash; pr&oacute;xima ter&aacute; comparativo</span>"
}

# HTML das acoes recomendadas
$AcoesUrgentes    = $Acoes | Where-Object { $_.Prioridade -eq "URGENTE" }
$AcoesProgramadas = $Acoes | Where-Object { $_.Prioridade -eq "PROGRAMADA" }

$HtmlAcoes = ""
if ($Acoes.Count -gt 0 -or $Resolvidos.Count -gt 0) {
    $HtmlAcoes += '<div class="acoes-section">'
    $HtmlAcoes += '<h2 class="secao-titulo">&#128203; A&ccedil;&otilde;es Recomendadas</h2>'

    if ($AcoesUrgentes.Count -gt 0) {
        $HtmlAcoes += '<div class="acoes-grupo"><div class="acoes-grupo-titulo urgente">&#128308; A&ccedil;&atilde;o Imediata</div>'
        foreach ($A in $AcoesUrgentes) {
            $HtmlAcoes += @"
            <div class="acao-card urgente">
                <div class="acao-item">$($A.Icone) <strong>$($A.Item)</strong></div>
                <div class="acao-dupla">
                    <div class="acao-col">
                        <div class="acao-label tecnico">&#128187; Para o T&eacute;cnico</div>
                        <div class="acao-texto">$($A.AcaoTecnica)</div>
                    </div>
                    <div class="acao-col">
                        <div class="acao-label gestor">&#128084; Para o Gestor</div>
                        <div class="acao-texto">$($A.AcaoGestora)</div>
                    </div>
                </div>
            </div>
"@
        }
        $HtmlAcoes += '</div>'
    }

    if ($AcoesProgramadas.Count -gt 0) {
        $HtmlAcoes += '<div class="acoes-grupo"><div class="acoes-grupo-titulo programada">&#128993; Programar em Breve</div>'
        foreach ($A in $AcoesProgramadas) {
            $HtmlAcoes += @"
            <div class="acao-card programada">
                <div class="acao-item">$($A.Icone) <strong>$($A.Item)</strong></div>
                <div class="acao-dupla">
                    <div class="acao-col">
                        <div class="acao-label tecnico">&#128187; Para o T&eacute;cnico</div>
                        <div class="acao-texto">$($A.AcaoTecnica)</div>
                    </div>
                    <div class="acao-col">
                        <div class="acao-label gestor">&#128084; Para o Gestor</div>
                        <div class="acao-texto">$($A.AcaoGestora)</div>
                    </div>
                </div>
            </div>
"@
        }
        $HtmlAcoes += '</div>'
    }

    if ($Resolvidos.Count -gt 0) {
        $HtmlAcoes += '<div class="acoes-grupo"><div class="acoes-grupo-titulo resolvido">&#9989; Resolvido desde a &uacute;ltima execu&ccedil;&atilde;o</div>'
        foreach ($R in $Resolvidos) {
            $HtmlAcoes += "<div class='acao-card resolvido'>&#10003; <strong>$R</strong> &mdash; normalizado</div>"
        }
        $HtmlAcoes += '</div>'
    }

    $HtmlAcoes += '</div>'
}

# HTML das tendencias por card
function Get-TendenciaHtml {
    param([string]$T)
    switch ($T) {
        "melhorou" { return '<span class="tend melhorou" title="Melhorou desde a ultima execucao">&#9650; Melhorou</span>' }
        "piorou"   { return '<span class="tend piorou"   title="Piorou desde a ultima execucao">&#9660; Piorou</span>' }
        "estavel"  { return '<span class="tend estavel"  title="Estavel">&#8594; Est&aacute;vel</span>' }
        "novo"     { return '<span class="tend novo"     title="Novo item">&#10022; Novo</span>' }
        default    { return '' }
    }
}

$Html = @"
<!DOCTYPE html>
<html lang="pt-br">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Preventiva $Identificador &mdash; $DataFormatada</title>
    <style>
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: 'Segoe UI', Roboto, Arial, sans-serif; background: #f0f2f5; color: #2d3436; padding: 30px 20px; }
        .container { max-width: 1100px; margin: auto; }

        /* HEADER */
        .header {
            background: linear-gradient(135deg, #1e272e 0%, #0984e3 100%);
            color: white; padding: 36px 40px; border-radius: 20px;
            box-shadow: 0 12px 40px rgba(9,132,227,0.3); margin-bottom: 20px;
            display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 20px;
        }
        .header h1   { font-size: 26px; font-weight: 700; }
        .header p    { opacity: 0.8; margin-top: 8px; font-size: 13px; line-height: 1.7; }
        .header-comp { margin-top: 10px; font-size: 12px; background: rgba(255,255,255,0.1); padding: 8px 14px; border-radius: 8px; }
        .score-circle {
            width: 110px; height: 110px; border-radius: 50%;
            border: 4px solid rgba(255,255,255,0.3);
            display: flex; flex-direction: column; align-items: center; justify-content: center;
            background: rgba(255,255,255,0.1); flex-shrink: 0; text-align: center;
        }
        .score-num { font-size: 30px; font-weight: 800; }
        .score-lbl { font-size: 10px; opacity: 0.8; margin-top: 2px; text-transform: uppercase; letter-spacing: 1px; }

        /* RESUMO */
        .resumo { display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; margin-bottom: 24px; }
        .resumo-card { background: white; border-radius: 14px; padding: 18px 22px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); display: flex; align-items: center; gap: 14px; }
        .resumo-icon { font-size: 28px; }
        .resumo-num  { font-size: 28px; font-weight: 800; line-height: 1; }
        .resumo-desc { font-size: 11px; color: #636e72; text-transform: uppercase; letter-spacing: 0.5px; margin-top: 2px; }

        /* SECAO ACOES */
        .secao-titulo { font-size: 18px; font-weight: 700; color: #2d3436; margin-bottom: 16px; }
        .acoes-section { margin-bottom: 28px; }
        .acoes-grupo { margin-bottom: 18px; }
        .acoes-grupo-titulo { font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: 1px; padding: 6px 14px; border-radius: 50px; display: inline-block; margin-bottom: 10px; }
        .acoes-grupo-titulo.urgente   { background: #ffeaa7; color: #d63031; }
        .acoes-grupo-titulo.programada{ background: #dfe6e9; color: #636e72; }
        .acoes-grupo-titulo.resolvido { background: #d1f2eb; color: #00b894; }

        .acao-card { background: white; border-radius: 14px; padding: 18px 22px; margin-bottom: 10px; box-shadow: 0 2px 8px rgba(0,0,0,0.04); border-left: 4px solid transparent; }
        .acao-card.urgente   { border-left-color: #d63031; }
        .acao-card.programada{ border-left-color: #fdcb6e; }
        .acao-card.resolvido { border-left-color: #00b894; background: #f0fff8; color: #00b894; font-size: 14px; padding: 12px 18px; }
        .acao-item  { font-size: 14px; margin-bottom: 12px; }
        .acao-dupla { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
        .acao-col   { background: #f8f9fa; border-radius: 10px; padding: 12px 14px; }
        .acao-label { font-size: 10px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 6px; }
        .acao-label.tecnico { color: #0984e3; }
        .acao-label.gestor  { color: #6c5ce7; }
        .acao-texto { font-size: 13px; color: #636e72; line-height: 1.5; }

        /* FILTROS */
        .filtros { display: flex; gap: 10px; margin-bottom: 18px; flex-wrap: wrap; }
        .filtro-btn { padding: 7px 16px; border-radius: 50px; border: 2px solid #dfe6e9; background: white; cursor: pointer; font-size: 12px; font-weight: 600; color: #636e72; transition: all 0.2s; }
        .filtro-btn:hover, .filtro-btn.ativo { border-color: #0984e3; color: #0984e3; background: #f0f8ff; }

        /* CARDS */
        .grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 18px; }
        .card { background: white; padding: 22px; border-radius: 16px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); border-left: 4px solid transparent; transition: transform 0.2s, box-shadow 0.2s; }
        .card:hover { transform: translateY(-4px); box-shadow: 0 10px 24px rgba(0,0,0,0.09); }
        .card[data-status="CRITICO"]    { border-left-color: #d63031; }
        .card[data-status="OBSERVACAO"] { border-left-color: #fdcb6e; }
        .card[data-status="OPERACIONAL"]{ border-left-color: #00b894; }

        .card-top    { display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 12px; }
        .card-icon   { font-size: 20px; }
        .card-titulo { font-size: 11px; font-weight: 700; color: #b2bec3; text-transform: uppercase; letter-spacing: 1px; margin-top: 2px; }
        .card-valor  { font-size: 18px; font-weight: 700; color: #2d3436; margin: 6px 0; }
        .card-det    { font-size: 12px; color: #636e72; background: #f8f9fa; padding: 8px 10px; border-radius: 8px; line-height: 1.5; }
        .card-det ul { list-style: none; padding: 0; margin: 8px 0 0 0; }
        .card-det li { border-bottom: 1px dotted #dee2e6; padding: 6px 0; font-size: 11px; color: #444; line-height: 1.4; }
        .card-det li:last-child { border-bottom: none; }
        .card-det li strong { color: #d63031; }
        .expand-link { color: #0984e3; font-size: 10px; font-weight: 700; margin-left: 4px; text-decoration: none; white-space: nowrap; }
        .expand-link:hover { text-decoration: underline; }

        /* BOTAO VER DETALHES */
        .btn-detalhes {
            display: inline-flex; align-items: center; gap: 6px;
            margin-top: 12px; padding: 7px 16px; border-radius: 8px;
            border: 1.5px solid #0984e3; background: transparent;
            color: #0984e3; font-size: 12px; font-weight: 700;
            cursor: pointer; transition: all 0.2s; letter-spacing: 0.3px;
        }
        .btn-detalhes:hover { background: #0984e3; color: white; }
        .card[data-status="CRITICO"]    .btn-detalhes { border-color:#d63031; color:#d63031; }
        .card[data-status="CRITICO"]    .btn-detalhes:hover { background:#d63031; color:white; }
        .card[data-status="OBSERVACAO"] .btn-detalhes { border-color:#e17055; color:#e17055; }
        .card[data-status="OBSERVACAO"] .btn-detalhes:hover { background:#e17055; color:white; }

        /* OVERLAY E MODAL */
        .modal-overlay {
            display: none; position: fixed; inset: 0;
            background: rgba(0,0,0,0.55); z-index: 1000;
            align-items: flex-start; justify-content: center;
            padding: 40px 16px; overflow-y: auto;
        }
        .modal-overlay.aberto { display: flex; }
        .modal {
            background: white; border-radius: 20px; width: 100%;
            max-width: 860px; box-shadow: 0 30px 80px rgba(0,0,0,0.3);
            overflow: hidden; animation: slideUp 0.25s ease;
        }
        @keyframes slideUp { from { transform: translateY(30px); opacity:0; } to { transform:translateY(0); opacity:1; } }
        .modal-header {
            padding: 24px 28px; display: flex; justify-content: space-between;
            align-items: center; border-bottom: 1px solid #f0f2f5;
        }
        .modal-header-left h3  { font-size: 18px; font-weight: 700; margin: 0; }
        .modal-header-left p   { font-size: 12px; color: #636e72; margin: 4px 0 0 0; }
        .modal-close {
            width: 36px; height: 36px; border-radius: 50%; border: none;
            background: #f0f2f5; cursor: pointer; font-size: 18px; color: #636e72;
            display: flex; align-items: center; justify-content: center;
            transition: background 0.2s;
        }
        .modal-close:hover { background: #dfe6e9; }
        .modal-body { padding: 24px 28px; max-height: 70vh; overflow-y: auto; }
        .modal-section-title {
            font-size: 12px; font-weight: 700; text-transform: uppercase;
            letter-spacing: 1px; color: #636e72; margin-bottom: 12px;
        }

        /* TABELA DO MODAL */
        .modal-table { width: 100%; border-collapse: collapse; font-size: 12px; }
        .modal-table thead th {
            background: #f8f9fa; padding: 10px 12px; text-align: left;
            font-size: 11px; font-weight: 700; color: #636e72;
            text-transform: uppercase; letter-spacing: 0.5px;
            border-bottom: 2px solid #f0f2f5;
        }
        .modal-table tbody tr { border-bottom: 1px solid #f8f9fa; }
        .modal-table tbody tr:hover { background: #fafbfc; }
        .modal-table td { padding: 10px 12px; vertical-align: top; }
        .msg-cell   { max-width: 320px; color: #2d3436; line-height: 1.5; }
        .fonte-cell { color: #636e72; font-size: 11px; max-width: 120px; word-break: break-all; }
        .data-cell  { color: #636e72; font-size: 11px; white-space: nowrap; }
        .badge-count {
            background: #f0f2f5; color: #2d3436; font-weight: 700;
            padding: 2px 8px; border-radius: 50px; font-size: 11px;
        }
        .nlvl { font-size: 10px; font-weight: 800; padding: 2px 8px; border-radius: 50px; color: white; }
        .nlvl.critico { background: #d63031; }
        .nlvl.erro    { background: #e17055; }
        .nlvl.aviso   { background: #fdcb6e; color: #2d3436; }
        .nlvl.info    { background: #b2bec3; }

        /* TIMELINE */
        .timeline { display: flex; flex-direction: column; gap: 0; }
        .tl-item  {
            display: flex; gap: 14px; padding: 10px 0;
            border-bottom: 1px solid #f0f2f5; align-items: flex-start;
        }
        .tl-item:last-child { border-bottom: none; }
        .tl-dot {
            width: 10px; height: 10px; border-radius: 50%; flex-shrink: 0;
            margin-top: 4px;
        }
        .tl-item.critico .tl-dot { background: #d63031; }
        .tl-item.erro    .tl-dot { background: #e17055; }
        .tl-item.aviso   .tl-dot { background: #fdcb6e; }
        .tl-item.info    .tl-dot { background: #b2bec3; }
        .tl-body  { flex: 1; }
        .tl-nivel { font-size: 10px; font-weight: 800; }
        .tl-item.critico .tl-nivel { color: #d63031; }
        .tl-item.erro    .tl-nivel { color: #e17055; }
        .tl-item.aviso   .tl-nivel { color: #e17055; }
        .tl-id    { font-size: 11px; font-weight: 700; color: #2d3436; margin-left: 6px; }
        .tl-data  { font-size: 11px; color: #b2bec3; margin-left: 8px; }
        .tl-msg   { font-size: 12px; color: #636e72; margin-top: 3px; line-height: 1.4; }
        .card-footer { display: flex; justify-content: space-between; align-items: center; margin-top: 10px; }
        .card-descricao {
            font-size: 12px; color: #636e72; border-top: 1px solid #f0f2f5;
            margin-top: 12px; padding-top: 10px; line-height: 1.5;
        }
        .card-descricao-label {
            font-size: 10px; font-weight: 700; text-transform: uppercase;
            letter-spacing: 0.5px; margin-bottom: 4px;
        }
        .card[data-status="CRITICO"]    .card-descricao-label { color: #d63031; }
        .card[data-status="OBSERVACAO"] .card-descricao-label { color: #e17055; }
        .card[data-status="OPERACIONAL"] .card-descricao-label { color: #00b894; }

        .badge { font-size: 9px; font-weight: 800; padding: 3px 9px; border-radius: 50px; color: white; text-transform: uppercase; }
        .badge-OPERACIONAL { background: #00b894; }
        .badge-OBSERVACAO  { background: #fdcb6e; color: #2d3436; }
        .badge-CRITICO     { background: #d63031; }

        .tend { font-size: 10px; font-weight: 700; padding: 3px 8px; border-radius: 50px; }
        .tend.melhorou { background: #d1f2eb; color: #00b894; }
        .tend.piorou   { background: #ffeaa7; color: #d63031; }
        .tend.estavel  { background: #f0f2f5; color: #636e72; }
        .tend.novo     { background: #e8f4fd; color: #0984e3; }

        .footer { margin-top: 50px; text-align: center; font-size: 11px; color: #b2bec3; }

        @media (max-width: 650px) {
            .resumo { grid-template-columns: 1fr; }
            .acao-dupla { grid-template-columns: 1fr; }
            .header { flex-direction: column; }
        }
    </style>
</head>
<body>
<div class="container">

    <div class="header">
        <div class="header-left">
            <h1>&#129657; Sa&uacute;de do Sistema</h1>
            <p>
                Servidor: <strong>$Identificador</strong> &nbsp;|&nbsp; Preventiva T&eacute;cnica v$VersaoScript<br>
                Gerado em $DataFormatada &nbsp;|&nbsp; Admin: $(if($IsAdmin){'Sim'}else{'N&atilde;o'})
            </p>
            <div class="header-comp">$ComparacaoInfo</div>
        </div>
        <div class="score-circle">
            <span class="score-num">$Score%</span>
            <span class="score-lbl">$ScoreLabel</span>
        </div>
    </div>

    <div class="resumo">
        <div class="resumo-card">
            <span class="resumo-icon">&#128308;</span>
            <div><div class="resumo-num" style="color:#d63031">$TotalCritico</div><div class="resumo-desc">Cr&iacute;tico(s)</div></div>
        </div>
        <div class="resumo-card">
            <span class="resumo-icon">&#128993;</span>
            <div><div class="resumo-num" style="color:#e17055">$TotalObservacao</div><div class="resumo-desc">Observa&ccedil;&atilde;o</div></div>
        </div>
        <div class="resumo-card">
            <span class="resumo-icon">&#128994;</span>
            <div><div class="resumo-num" style="color:#00b894">$TotalOperacional</div><div class="resumo-desc">Operacional(is)</div></div>
        </div>
    </div>

    $HtmlAcoes

    <h2 class="secao-titulo">&#128202; Detalhe por Item</h2>

    <div class="filtros">
        <button class="filtro-btn ativo" onclick="filtrar('todos',this)">Todos ($TotalItens)</button>
        <button class="filtro-btn" onclick="filtrar('CRITICO',this)">&#128308; Cr&iacute;tico ($TotalCritico)</button>
        <button class="filtro-btn" onclick="filtrar('OBSERVACAO',this)">&#128993; Observa&ccedil;&atilde;o ($TotalObservacao)</button>
        <button class="filtro-btn" onclick="filtrar('OPERACIONAL',this)">&#128994; Operacional ($TotalOperacional)</button>
    </div>

    <div class="grid" id="grid">
"@

# ModalJs nao necessario — dados ficam em elementos <template> no DOM
$ModalJs = "// modal via DOM"


foreach ($Item in $ItensOrdenados) {
    $TendHtml = Get-TendenciaHtml -T $Item.Tendencia

    # Descricao de status
    $DescHtml = ""
    if ($Item.Descricao -ne "") {
        $LabelStatus = switch ($Item.Status) {
            "CRITICO"    { "&#128308; O que isso significa" }
            "OBSERVACAO" { "&#128993; O que isso significa" }
            default      { "&#128994; O que isso significa" }
        }
        $DescHtml = @"
            <div class="card-descricao">
                <div class="card-descricao-label">$LabelStatus</div>
                $($Item.Descricao)
            </div>
"@
    }

    # Botao "Ver detalhes" — apenas para cards de log com modal data
    $BtnDetalhes = ""
    if ($Item.ModalData -ne "") {
        $NomeEscapado = $Item.Nome.Replace("'","'")
        $BtnDetalhes = "<button class='btn-detalhes' onclick=""abrirModal('$($Item.Chave)','$NomeEscapado','$($Item.Desc)')"">&#128269; Ver detalhes dos eventos</button>"
        # HTML do modal fica em elemento <template> oculto no DOM — sem JS inline
        $BtnDetalhes += "<template id='tpl_$($Item.Chave)'>$($Item.ModalData)</template>"
    }

    $Html += @"
        <div class="card" data-status="$($Item.Status)">
            <div class="card-top">
                <div>
                    <span class="card-icon">$($Item.Icone)</span>
                    <div class="card-titulo">$($Item.Nome)</div>
                </div>
                <span class="badge badge-$($Item.Status)">$($Item.Status)</span>
            </div>
            <div class="card-valor">$($Item.Desc)</div>
            <div class="card-det">$($Item.Detalhe)</div>$DescHtml
            $BtnDetalhes
            <div class="card-footer">$TendHtml</div>
        </div>
"@
}

$Html += @"
    </div>

    <div class="footer">
        Preventiva v$VersaoScript &mdash; $DataFormatada &mdash; $Identificador<br>
        Gerado via Automa&ccedil;&atilde;o PowerShell
    </div>
</div>

<!-- MODAL DE DETALHES DO LOG -->
<div class="modal-overlay" id="modalOverlay" onclick="fecharModal(event)">
    <div class="modal" id="modalBox">
        <div class="modal-header">
            <div class="modal-header-left">
                <h3 id="modalTitulo">Detalhes do Log</h3>
                <p id="modalSubtitulo"></p>
            </div>
            <button class="modal-close" onclick="fecharModalDireto()">&#10005;</button>
        </div>
        <div class="modal-body" id="modalCorpo"></div>
    </div>
</div>

<script>
    $ModalJs

    // --- FILTRO DE CARDS ---
    function filtrar(status, btn) {
        document.querySelectorAll('.filtro-btn').forEach(b => b.classList.remove('ativo'));
        btn.classList.add('ativo');
        document.querySelectorAll('.card').forEach(card => {
            card.style.display = (status === 'todos' || card.dataset.status === status) ? '' : 'none';
        });
    }

    // --- EXPAND INLINE (resumo do card) ---
    function toggleEvt(id) {
        var s = document.getElementById(id + '_s');
        var f = document.getElementById(id + '_f');
        if (s && f) {
            var exp = f.style.display !== 'none';
            s.style.display = exp ? '' : 'none';
            f.style.display = exp ? 'none' : '';
        }
    }
    function toggleRow(id) { toggleEvt(id); }

    // --- MODAL ---
    function abrirModal(chave, nome, subtitulo) {
        var tpl = document.getElementById('tpl_' + chave);
        var html = tpl ? tpl.innerHTML : '<p style="color:#636e72;padding:20px">Sem dados disponíveis.</p>';
        document.getElementById('modalTitulo').textContent   = nome;
        document.getElementById('modalSubtitulo').textContent = subtitulo;
        document.getElementById('modalCorpo').innerHTML = html;
        document.getElementById('modalOverlay').classList.add('aberto');
        document.body.style.overflow = 'hidden';
    }
    function fecharModalDireto() {
        document.getElementById('modalOverlay').classList.remove('aberto');
        document.body.style.overflow = '';
    }
    function fecharModal(e) {
        if (e.target === document.getElementById('modalOverlay')) fecharModalDireto();
    }
    document.addEventListener('keydown', function(e) {
        if (e.key === 'Escape') fecharModalDireto();
    });
</script>
</body>
</html>
"@

# =============================================================================
# BLOCO 7 — SALVAR HTML E LOG
# =============================================================================
[System.IO.File]::WriteAllText($HtmlExec, $Html, $Utf8NoBom)
[System.IO.File]::WriteAllLines($LogTecnico, $LogBuffer.ToArray(), $Utf8NoBom)

# =============================================================================
# BLOCO 8 — ROTAÇÃO DE RELATÓRIOS
# =============================================================================
Get-ChildItem -Path $RepoDir -Filter "*.html" | Sort-Object LastWriteTime -Descending |
    Select-Object -Skip $Config.MaxRelatorios | ForEach-Object { Remove-Item $_.FullName -Force }

# =============================================================================
# BLOCO 9 — E-MAIL OPCIONAL
# =============================================================================
if ($Config.SmtpServidor -ne "") {
    if (-not $Config.SmtpUsuario -or -not $Config.SmtpSenha) {
        Write-Log "SMTP configurado mas SmtpUsuario ou SmtpSenha estao vazios. E-mail nao sera enviado." "AVISO"
    } else {
        try {
            $Senha   = ConvertTo-SecureString $Config.SmtpSenha -AsPlainText -Force
            $Cred    = New-Object System.Management.Automation.PSCredential($Config.SmtpUsuario, $Senha)
            $Assunto = "Preventiva $Identificador | $DataFormatada | $TotalCritico critico(s) | $TotalObservacao observacao(oes)"
            Send-MailMessage -From $Config.EmailDe -To $Config.EmailPara -Subject $Assunto `
                -Body "Relatorio em anexo." -Attachments $HtmlExec `
                -SmtpServer $Config.SmtpServidor -Port $Config.SmtpPorta -UseSsl:$Config.SmtpSsl -Credential $Cred
            Write-Log "E-mail enviado."
        } catch { Write-Log "Falha no e-mail (linha $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)" "ERRO" }
    }
}

# =============================================================================
# BLOCO 10 — RESUMO FINAL E CÓDIGO DE SAÍDA
# =============================================================================
Write-Log "=== RESUMO FINAL ==="
Write-Log "Criticos:    $TotalCritico"
Write-Log "Observacao:  $TotalObservacao"
Write-Log "Operacional: $TotalOperacional"
Write-Log "Acoes geradas: $($Acoes.Count)"
Write-Log "Relatorio:   $HtmlExec"
Write-Log "Snapshot:    $SnapshotAtual"
Write-Log "Preventiva v$VersaoScript concluida."

if     ($TotalCritico   -gt 0) { exit 2 }
elseif ($TotalObservacao -gt 0) { exit 1 }
else                            { exit 0 }