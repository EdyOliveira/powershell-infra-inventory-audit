# Automação de Inventário e Auditoria de Infraestrutura Windows (PowerShell)

Solução nativa em **PowerShell** desenvolvida para coletar informações detalhadas de hardware, software, conformidade de segurança e configurações de rede em estações de trabalho e servidores Windows, consolidando os resultados em relatórios **HTML** legíveis e centralizados.

---

## Problema Resolvido

Em ambientes corporativos híbridos e distribuídos, depender apenas de inventários manuais ou ferramentas pesadas dificulta a identificação rápida de:
* Estações com antivírus desatualizado ou inativo;
* Sistemas operacionais sem patches críticos recentes;
* Usuários com privilégios indevidos no grupo local **Administradores**;
* Parque de monitores (EDID/número de série) e especificações reais de hardware para planejamento de upgrade.

---

## O que o Script Coleta

* **Hardware & Sistema:** Fabricante, modelo, número de série (BIOS), processador, memória RAM total/disponível, discos e versão/build do Windows.
* **Periféricos (Monitores):** Leitura via WMI/EDID de fabricante, modelo e número de série de múltiplos monitores conectados.
* **Segurança & Conformidade:**
  * Status e produto de Antivírus/EDR registrado na Central de Segurança;
  * Listagem de membros do grupo local `Administrators` / `Administradores`;
  * Histórico recente de atualizações instaladas (Windows Update / HotFixes).
* **Software & Rede:** Aplicativos instalados, endereçamento IP, MAC Address e servidor DNS configurado.

---

## Estrutura do Projeto

* [`scripts/Get-InfraInventory.ps1`](scripts/Get-InfraInventory.ps1) — Script principal de coleta e geração do relatório HTML.
* [`samples/relatorio-exemplo.html`](samples/relatorio-exemplo.html) — Exemplo sanitizado da saída visual gerada pela ferramenta.
* [`docs/implantacao-gpo.md`](docs/implantacao-gpo.md) — Guia de implantação em escala via GPO (Startup Script ou Scheduled Task).

---

## Como Executar

### 1. Execução Local (Teste)
Abra o PowerShell como Administrador e execute:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\scripts\Get-InfraInventory.ps1 -OutputPath "C:\Temp\Inventario"
