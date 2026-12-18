# Infrastructure Inventory & Compliance Audit Dashboard (PowerShell)

Solução nativa em PowerShell para inventário técnico e auditoria de segurança em estações de trabalho e servidores Windows. O projeto realiza coletas locais ou remotas em paralelo (via WinRM) e transforma telemetria bruta em um **ecossistema visual de dashboards HTML** — composto por um painel executivo consolidado da frota (`Dashboard_Geral.html`) e relatórios individuais por máquina — além de exportar bases estruturadas em **JSON** e **CSV** prontas para integração com Power BI, Excel ou CMDBs.

---

## Preview do Dashboard e Relatórios

> 🔗 **[Acesse a amostra interativa do relatório online](https://edyoliveira.github.io/powershell-infra-inventory-audit/samples/relatorio-exemplo.html)** *(disponível via GitHub Pages na branch `main`)*

<img width="1433" height="495" alt="image" src="https://github.com/user-attachments/assets/fffe7f1a-70b3-4b35-99c1-4a7f15c1b829" />

<img width="1404" height="870" alt="image" src="https://github.com/user-attachments/assets/b600dde1-992c-409f-a7f4-7c6a81afecdd" />


<!-- 
### Visão Consolidada da Frota (`Dashboard_Geral.html`)
![Preview do Dashboard Geral](samples/dashboard-geral-preview.png)

### Diagnóstico Detalhado por Ativo (`HOST_TIMESTAMP.html`)
![Preview do Relatório Individual](samples/relatorio-individual-preview.png)
-->

---

## Por que este projeto existe?

Em ambientes corporativos distribuídos, levantar o estado real de conformidade dos endpoints sem depender de agentes pesados ou ferramentas complexas costuma ser um processo lento e fragmentado. Este script resolve esse gargalo oferecendo visibilidade imediata sobre riscos operacionais e ciclo de vida dos ativos:

- **Hardening de Sistema:** Verifica se o **BitLocker** está protegendo o volume do sistema, se o módulo **TPM** está presente e pronto e se o **Secure Boot (UEFI)** encontra-se ativo.
- **Exposição de Rede e Protocolos Legados:** Identifica perfis desativados no **Windows Defender Firewall**, detecta o uso inseguro de **SMBv1** (vetor crítico para ransomware e movimentação lateral) e alerta sobre **certificados digitais** vencidos ou próximos da expiração.
- **Proteção de Endpoint:** Audita o status em tempo real e a atualização de assinaturas do **Antivírus / EDR** instalado.
- **Ciclo de Patching e Disponibilidade:** Sinaliza máquinas que ultrapassaram o limite de dias sem reinicialização (`-MaxUptimeDays`), indicando pendências de aplicação de atualizações.
- **Governança de Acessos:** Lista todos os membros do grupo local de **Administradores** via SID universal (`S-1-5-32-544`), funcionando independentemente do idioma do Windows.
- **Inventário Físico e Periféricos:** Mapeia especificações reais de hardware (soma por pente de memória RAM, tipo e saúde de discos NVMe/SSD/HDD) e decodifica dados **EDID de monitores** conectados para apoiar planos de renovação de parque.

---

## Experiência Visual nos Dashboards HTML

Ao executar a coleta em modo HTML, a ferramenta entrega duas camadas de visualização autônomas (sem dependências externas ou necessidade de internet):

1. **Dashboard Consolidado (`Dashboard_Geral.html`):** Reúne a visão executiva de todos os hosts auditados em uma única tela, destacando totais de ativos coletados, pendências de BitLocker, alertas de rede/certificados, máquinas com uptime crítico e eventuais falhas de comunicação WinRM.
2. **Relatórios Individuais por Ativo (`HOST_TIMESTAMP.html`):** Acessíveis diretamente pela tabela do painel geral, detalham cada componente técnico da máquina com botão de retorno rápido ao dashboard principal.

**Recursos interativos embutidos:**
- **Cards KPI Clicáveis:** Cartões no topo da página com rolagem suave direta para a seção correspondente do relatório.
- **Semáforo de Criticidade:** Classificação visual automática por badges em **Verde** (Conforme), **Amarelo** (Atenção) e **Vermelho** (Crítico).
- **Filtro Instantâneo Offline:** Barra de busca em JavaScript puro para filtrar hosts na visão da frota ou pesquisar centenas de softwares instalados por nome, versão ou fabricante, mesmo em redes isoladas (*Air-Gapped*).

---

## Escopo Técnico da Coleta

- **Hardware & Sistema:** Hostname, usuário logado, fabricante, modelo, número de série (BIOS), processador, capacidade e frequência de cada pente de RAM (`Win32_PhysicalMemory`), versão/build do SO e tempo de atividade contínua (Uptime).
- **Armazenamento Físico:** Modelo, tipo de mídia (`SSD`/`HDD`), barramento (`NVMe`/`SATA`), capacidade em GB e status de saúde (`Healthy`), com fallback automático para `Win32_DiskDrive`.
- **Periféricos (Monitores EDID):** Fabricante, modelo, número de série e ano de fabricação via `WmiMonitorID`.
- **Hardening de Sistema & Rede:**
  - Status do **BitLocker**, **TPM** e **Secure Boot (UEFI)**;
  - Perfis do **Windows Defender Firewall** (Domínio, Privado e Público);
  - Auditoria do protocolo legado **SMBv1** (`Get-SmbServerConfiguration` / Registro);
  - Varredura de **Certificados Digitais** (`Cert:\LocalMachine\My`) vencidos ou expirando dentro da janela configurada (`-CertWarningDays`).
- **Segurança & Atualizações:**
  - Status de **Antivírus / EDR** via `root\SecurityCenter2` com fallback nativo para `Get-MpComputerStatus` em servidores;
  - Membros do grupo local de Administradores (`S-1-5-32-544`);
  - Histórico das últimas 10 atualizações instaladas (**HotFixes**).
- **Rede & Softwares:** Interfaces ativas (IPv4, MAC Address, Gateway e DNS) e inventário completo de aplicações instaladas (Registro x64 e x86).

---

## Estrutura do Repositório

```text
powershell-infra-inventory-audit/
├── .github/workflows/
│   └── gemini-review.yml        # Esteira automatizada de Code Review com Gemini CLI
├── docs/
│   └── implantacao-gpo.md       # Guia de implantação em escala via AD / GPO e NTFS Drop-Box
├── samples/
│   └── relatorio-exemplo.html   # Amostra sanitizada do relatório HTML gerado pela ferramenta
├── scripts/
│   └── Get-InfraInventory.ps1   # Script principal de coleta paralela e geração dos dashboards
└── README.md                    # Documentação técnica do projeto
