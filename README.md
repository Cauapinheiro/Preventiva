# Preventiva — Monitoramento de Saúde de Servidores Windows

Script PowerShell que coleta métricas críticas de um servidor Windows, gera relatórios HTML interativos com comparativo histórico e recomendações de ação para técnicos e gestores.

**Por que criei:** a manutenção preventiva de servidores era feita conferindo item por item à mão. Este script faz a checagem completa em segundos, classifica cada ponto (OPERACIONAL / OBSERVAÇÃO / CRÍTICO), compara com a execução anterior para mostrar se a situação melhorou ou piorou e devolve um código de saída que pode ser lido pelo Zabbix ou Nagios.

**Destaques:** PowerShell 5.1 sem dependências externas · 10 verificações (CPU, RAM, discos, antivírus, Windows Update, serviços, rede, tarefas agendadas, Event Viewer, uptime) · relatório HTML interativo com score de saúde de 0 a 100% · histórico em JSON · envio por e-mail opcional.

---

## Estrutura de Pastas

```
C:\Preventiva\
├── Preventiva.ps1      Script principal
├── README.md           Esta documentação
├── Logs\               Logs técnicos de cada execução (txt)
├── Relatorios\         Relatórios HTML gerados
└── Snapshots\          Dados JSON para comparação histórica
```

---

## Requisitos

| Requisito | Detalhe |
|-----------|---------|
| PowerShell | 5.1 ou superior |
| Permissão | Administrador (recomendado para coleta completa) |
| SO | Windows Server 2012 R2+ ou Windows 10+ |

Sem dependências externas — usa apenas APIs nativas do Windows (WMI/CIM, WinEvent, COM do Windows Update).

---

## Como Executar

**Manual (PowerShell como Administrador):**
```powershell
& "C:\Preventiva\Preventiva.ps1"
```

**Agendamento automático via Task Scheduler:**
```powershell
$Action  = New-ScheduledTaskAction -Execute powershell.exe `
           -Argument '-NoProfile -ExecutionPolicy Bypass -File "C:\Preventiva\Preventiva.ps1"'
$Trigger = New-ScheduledTaskTrigger -Daily -At 18:00
Register-ScheduledTask -TaskName "Preventiva" -Action $Action -Trigger $Trigger -RunLevel Highest
```

---

## Configuração

Edite o bloco `$Config` no início de `Preventiva.ps1`:

| Parâmetro | Padrão | Descrição |
|-----------|--------|-----------|
| `Raiz` | `C:\Preventiva` | Diretório raiz do projeto |
| `DiscoLivreCritico` | `10` | % livre abaixo disso → CRÍTICO |
| `DiscoLivreAlerta` | `20` | % livre abaixo disso → OBSERVAÇÃO |
| `RamLivreCritico` | `10` | % RAM livre abaixo disso → CRÍTICO |
| `RamLivreAlerta` | `20` | % RAM livre abaixo disso → OBSERVAÇÃO |
| `CpuCritico` | `90` | % CPU acima disso → CRÍTICO |
| `CpuAlerta` | `70` | % CPU acima disso → OBSERVAÇÃO |
| `EventosDias` | `30` | Janela de análise do Event Viewer (dias) |
| `UptimeDias` | `180` | Uptime acima disso → OBSERVAÇÃO |
| `UpdateCriticoDias` | `60` | Dias sem update acima disso → CRÍTICO |
| `UpdateAlertaDias` | `30` | Dias sem update acima disso → OBSERVAÇÃO |
| `MaxRelatorios` | `30` | Quantidade máxima de relatórios mantidos |
| `ServicosCriticos` | `@("W32Time","Dnscache","LanmanServer","Spooler")` | Serviços monitorados |
| `SmtpServidor` | `""` | Servidor SMTP (deixar vazio para não enviar) |
| `SmtpPorta` | `587` | Porta SMTP |
| `SmtpSsl` | `$true` | Usar TLS/SSL |
| `SmtpUsuario` | `""` | Usuário SMTP |
| `SmtpSenha` | `""` | Senha SMTP |
| `EmailDe` | `""` | Endereço de origem do e-mail |
| `EmailPara` | `""` | Destinatário(s) do e-mail |

---

## Métricas Coletadas

### 1. Uptime
- Tempo desde o último boot no formato `Xd Yh Zm`
- **OBSERVAÇÃO** se > `UptimeDias` dias (padrão: 180)
- Ação: agendar reinicialização para aplicar patches

### 2. CPU
- Média de 3 amostras em intervalos de 1 segundo
- **CRÍTICO** se ≥ `CpuCritico`% | **OBSERVAÇÃO** se ≥ `CpuAlerta`%
- Coleta: modelo, núcleos e processadores lógicos

### 3. Memória RAM
- Percentual de RAM livre e usada
- **CRÍTICO** se livre ≤ `RamLivreCritico`% | **OBSERVAÇÃO** se ≤ `RamLivreAlerta`%

### 4. Discos
- Espaço livre por unidade (apenas discos físicos, DriveType=3)
- **CRÍTICO** se livre ≤ `DiscoLivreCritico`% | **OBSERVAÇÃO** se ≤ `DiscoLivreAlerta`%
- Cada disco gera um card independente no relatório

### 5. Antivírus / Segurança Endpoint
- Detecta serviços ativos: Defender, CrowdStrike, Symantec, Kaspersky, McAfee, Sophos, Trend
- **CRÍTICO** se nenhum serviço de proteção estiver rodando

### 6. Windows Update
- Dias desde a última atualização instalada (via COM `Microsoft.Update.Session`)
- **CRÍTICO** se > `UpdateCriticoDias` dias | **OBSERVAÇÃO** se > `UpdateAlertaDias` dias

### 7. Serviços Críticos
- Verifica status dos serviços em `ServicosCriticos`
- **CRÍTICO** se qualquer serviço estiver parado

### 8. Rede / Conectividade
- Ping para `8.8.8.8` (Google DNS) e `1.1.1.1` (Cloudflare)
- **CRÍTICO** se ambos falharem | **OBSERVAÇÃO** se apenas um falhar
- Lista os IPs configurados nas interfaces ativas

### 9. Tarefas Agendadas
- Tarefas não-desabilitadas com falha nos últimos 7 dias
- **OBSERVAÇÃO** se houver falhas

### 10. Event Viewer (System, Application, Security, Setup)
- Analisa os últimos `EventosDias` dias
- **CRÍTICO** se houver eventos de nível 1 | **OBSERVAÇÃO** se houver nível 2
- O relatório HTML inclui modal com tabela de resumo por ID e linha do tempo dos últimos 10 eventos

---

## Arquivos de Saída

### Relatório HTML (`Relatorios\`)
- Nome: `Preventiva-{SERVIDOR}-{YYYYMMDD-HHmm}.html`
- Relatório visual com cards por métrica, filtros interativos e modais de detalhes
- Inclui seção de ações recomendadas separadas por técnico e gestor
- Score de saúde de 0-100% no cabeçalho

### Snapshot JSON (`Snapshots\`)
- Nome: `Snapshot-{SERVIDOR}-{YYYYMMDD-HHmm}.json`
- Armazena status e valores numéricos de cada métrica
- Usado na próxima execução para calcular tendências (melhorou / piorou / estável)
- Mantém os 10 mais recentes automaticamente

### Log Técnico (`Logs\`)
- Nome: `Log-{SERVIDOR}-{YYYYMMDD-HHmm}.txt`
- Registro passo a passo da execução com timestamp e nível (INFO / AVISO / ERRO)
- Erros incluem número da linha para facilitar o diagnóstico

---

## Fluxo de Execução

```
1. Inicialização        — cria diretórios, define variáveis
2. Carrega snapshot     — lê JSON da execução anterior para comparação
3. Coleta de dados      — executa os 10 blocos de monitoramento
4. Processa tendências  — compara status atual com anterior
5. Salva snapshot       — grava JSON com dados atuais; remove antigos
6. Gera HTML            — monta relatório interativo completo
7. Salva arquivos       — escreve HTML e log; rotaciona relatórios antigos
8. E-mail (opcional)    — envia relatório se SMTP configurado
9. Código de saída      — exit 0 (ok) / 1 (observações) / 2 (críticos)
```

---

## Código de Saída

| Código | Significado |
|--------|-------------|
| `0` | Tudo operacional |
| `1` | Há itens em observação |
| `2` | Há itens críticos |

Útil para integração com Zabbix, Nagios ou outros sistemas de monitoramento.

---

## Troubleshooting

| Sintoma | Causa provável | Solução |
|---------|---------------|---------|
| "Sem privilégio de Administrador" | Script não executado como Admin | Clique direito → Executar como administrador |
| Snapshot inválido / corrompido | Arquivo JSON danificado | O script ignora o snapshot e continua sem histórico |
| Windows Update: "N/D" | Sem privilégio de Admin | Executar como Administrador |
| Event Viewer: acesso negado | Sem privilégio de Admin | Executar como Administrador |
| E-mail não enviado | Usuário ou senha em branco | Preencher `SmtpUsuario` e `SmtpSenha` em `$Config` |

---

## Integração com Monitoramento Externo

Os snapshots JSON podem ser importados em ferramentas de BI (Power BI, Tableau) ou analisados por script:

```powershell
$snap = Get-Content "C:\Preventiva\Snapshots\Snapshot-*.json" | ConvertFrom-Json
$snap.itens | ForEach-Object { $_.PSObject.Properties | Select-Object Name, Value }
```

Para integrar com Zabbix/Nagios, use o código de saída do script como métrica de healthcheck.
