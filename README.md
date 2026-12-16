# Infrastructure Inventory & Compliance Audit Dashboard (PowerShell)

Solução nativa em PowerShell desenvolvida para descoberta, inventário técnico e auditoria de conformidade de segurança em estações de trabalho e servidores Windows (localmente ou em paralelo via WinRM), consolidando métricas críticas em um **Dashboard HTML interativo e autônomo**, além de bases estruturadas em **JSON** e **CSV**.

---

## Preview do Dashboard e Relatório

> 🔗 **[Clique aqui para visualizar a amostra interativa do relatório HTML online](https://edyoliveira.github.io/powershell-infra-inventory-audit/samples/relatorio-exemplo.html)** *(requer GitHub Pages ativado na branch `main`)*

*(Opcional: após subir uma captura de tela em `samples/dashboard-preview.png`, descomente a linha abaixo)*
<!-- ![Preview do Dashboard](samples/dashboard-preview.png) -->

---

## Problema Resolvido

Em ambientes corporativos híbridos e distribuídos, depender apenas de levantamentos manuais ou ferramentas pesadas dificulta a visibilidade rápida sobre a postura de segurança e o ciclo de vida dos ativos. Esta solução resolve os seguintes desafios:

* **Dispositivos Desprotegidos (Hardening de Sistema):** Identificação imediata do status de criptografia **BitLocker**, presença e prontidão do chip **TPM** e integridade do **Secure Boot (UEFI)**.
* **Exposição de Rede e Protocolos Legados:** Detecção de perfis desativados no **Windows Defender Firewall**, habilitação insegura do protocolo **SMBv1** (vetor crítico de movimentação lateral/ransomware) e **certificados digitais** vencidos ou próximos da expiração.
* **Segurança de Borda Inoperante:** Identificação de estações ou servidores com **Antivírus / EDR** desativado ou com assinaturas desatualizadas.
* **Uptime Excessivo sem Reinicialização:** Mapeamento automático de hosts acima do limite de dias definido (`-MaxUptimeDays`), sinalizando pendência de reinicialização para aplicação de patches.
* **Privilégios Excessivos:** Auditoria direta dos membros do grupo local de **Administradores** via SID universal (`S-1-5-32-544`).
* **Inventário Físico e Periféricos:** Levantamento preciso de hardware (soma de módulos físicos de RAM, saúde e barramento NVMe/SSD/HDD) e leitura de **monitores conectados (EDID)** para planejamento de upgrade.

---

## Recursos do Dashboard HTML

A exportação HTML gera tanto relatórios individuais detalhados por máquina quanto um painel executivo consolidado (**`Dashboard_Geral.html`**):

* **KPI Cards Clicáveis:** Indicadores no topo com atalhos de navegação direta para as seções de Antivírus/EDR, BitLocker, Hardening de Rede/Certificados, Tempo de Atividade (Uptime), Administradores Locais e Falhas de Coleta.
* **Semáforo Visual (Badges):** Classificação automática por criticidade em **Verde** (Conforme/OK), **Amarelo** (Alerta/Atenção) e **Vermelho** (Crítico/Ação Imediata).
* **Busca e Filtro Offline Instantâneo:** Barra de pesquisa embutida em JavaScript nativo puro, sem dependência de bibliotecas externas ou internet, operando perfeitamente em redes isoladas (*Air-Gapped*).
* **Multi-Formato (`HTML`, `JSON`, `CSV`):** Além dos dashboards visuais, gera arquivos JSON estruturados e planilhas CSV prontas para ingestão em Power BI, SIEM ou CMDB.

---

## Escopo Detalhado da Coleta

* **Hardware & Sistema:** Hostname, usuário logado, fabricante, modelo, número de série (BIOS), processador, memória RAM total com detalhamento por pente (`Win32_PhysicalMemory`), versão/build do Windows e tempo de atividade contínua (Uptime).
* **Armazenamento Físico:** Modelo, tipo de mídia (`SSD`/`HDD`), barramento (`NVMe`/`SATA`), capacidade em GB e status de saúde (`Healthy`).
* **Periféricos (Monitores EDID):** Decodificação via `WmiMonitorID` de fabricante, modelo, número de série e ano de fabricação.
* **Hardening de Sistema & Rede:**
  * Status do **BitLocker** no volume do sistema, módulo **TPM** e **Secure Boot (UEFI)**;
  * Estado dos perfis do **Windows Defender Firewall** (Domínio, Privado, Público);
  * Auditoria de **SMBv1** (`Get-SmbServerConfiguration` / Registro);
  * Varredura de **Certificados Digitais** (`Cert:\LocalMachine\My`) vencidos ou expirando dentro da janela configurada (`-CertWarningDays`).
* **Segurança & Governança:**
  * Status de **Antivírus / EDR** via `root\SecurityCenter2` com fallback automático para `Get-MpComputerStatus` (Windows Server);
  * Membros do grupo local de Administradores via SID `S-1-5-32-544` (independente do idioma do SO);
  * Histórico das últimas 10 atualizações instaladas (**HotFixes**).
* **Rede & Softwares:** Interfaces ativas (IPv4, MAC Address, Gateway, DNS) e catálogo completo de softwares instalados (Registro x64 e x86).

---

## Estrutura do Projeto

```text
powershell-infra-inventory-audit/
├── .github/workflows/
│   └── gemini-review.yml        # Esteira automatizada de Code Review com Gemini CLI
├── docs/
│   └── implantacao-gpo.md       # Guia de implantação em escala via AD / GPO e NTFS Drop-Box
├── samples/
│   └── relatorio-exemplo.html   # Amostra sanitizada da saída visual gerada pela ferramenta
├── scripts/
│   └── Get-InfraInventory.ps1   # Script principal de coleta paralela e geração de relatórios
└── README.md                    # Documentação técnica do projeto
```

---

## Guia de Execução

### 1. Execução Local (Modo Diagnóstico)

Abra o PowerShell como **Administrador** e execute o comando abaixo. O relatório individual e o `Dashboard_Geral.html` serão salvos no diretório padrão (`C:\Temp\InventarioTI`):

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\scripts\Get-InfraInventory.ps1
```

### 2. Coleta Remota Paralela via WinRM (Múltiplos Hosts)

Para auditar diversas estações ou servidores simultaneamente, informe a lista de alvos, o limite de sessões paralelas e os formatos de saída desejados:

```powershell
.\scripts\Get-InfraInventory.ps1 `
    -ComputerName "WKS-CORP-001", "WKS-CORP-002", "SRV-APP-01" `
    -ExportFormat HTML, JSON, CSV `
    -ThrottleLimit 20 `
    -MaxUptimeDays 30 `
    -CertWarningDays 30 `
    -OutputPath "C:\Temp\InventarioTI"
```

### 3. Execução Centralizada em Rede (GPO / Compartilhamento)

Para coleta distribuída gravando diretamente em um compartilhamento administrativo centralizado (consulte `docs/implantacao-gpo.md` para permissões NTFS recomendadas):

```powershell
.\scripts\Get-InfraInventory.ps1 -OutputPath "\\SRV-FILES01\InventarioHTML$" -MaxUptimeDays 30
```
