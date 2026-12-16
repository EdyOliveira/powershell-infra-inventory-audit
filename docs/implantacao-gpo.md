# Guia de Implantação em Escala via GPO (Group Policy Object)

Este documento descreve a metodologia de engenharia para distribuição corporativa do script `Get-InfraInventory.ps1` em múltiplos computadores de domínio Active Directory, utilizando Group Policy Preferences (GPP) e permissões de segurança restritivas.

## 1. Topologia de Compartilhamento e Permissões NTFS

A centralização dos relatórios requer a criação de uma pasta compartilhada segura no servidor de arquivos (ex.: `SRV-FILES01`).

### Compartilhamento (Share Permissions)

* `\\SRV-FILES01\InventarioHTML$`
* Permissão de Compartilhamento: `Everyone` -> **Full Control**. A segurança granular será regida exclusivamente pelo sistema de arquivos NTFS.

### Permissões de Pasta (NTFS Advanced Permissions)

O objetivo de segurança é garantir o modelo de **Write-Only/Drop-Box**: as máquinas gravam ou atualizam apenas seu próprio relatório e não conseguem listar nem ler relatórios das demais estações.

| Entidade de Segurança | Escopo de Aplicação | Permissões Concedidas |
| :--- | :--- | :--- |
| `SYSTEM` | This folder, subfolders and files | Full Control |
| `Domain Admins` | This folder, subfolders and files | Full Control |
| `Domain Computers` | This folder only | Traverse folder / execute file<br>Create files / write data<br>Write attributes<br>Read attributes |
| `Domain Users` | N/A | Nenhuma (Remover herança e acessos) |

> **Nota de Segurança:** Assegure-se de que a permissão `List folder / read data` NÃO esteja atribuída a `Domain Computers` no escopo da raiz da pasta, mitigando a visibilidade horizontal entre dispositivos da rede.

## 2. Configuração da Tarefa Agendada via GPO

1. Abra o console **Group Policy Management** (`gpmc.msc`).
2. Crie ou edite uma GPO vinculada à Unidade Organizacional (OU) contendo as estações de trabalho ou servidores alvo (ex.: `GPO_Deploy_InfraInventory`).
3. Navegue até:
   `Computer Configuration` -> `Preferences` -> `Control Panel Settings` -> `Scheduled Tasks`.
4. Clique com o botão direito -> **New** -> **Scheduled Task (At least Windows 7)**.

### Aba General

* **Name:** `Audit-InfraInventory`
* **User Account:** `NT AUTHORITY\SYSTEM`
* **Privilégios:** Marcar `Run with highest privileges`.
* **Configure for:** `Windows 7, Windows Server 2008 R2` ou superior.

### Aba Triggers

* **Begin the task:** `On a schedule` ou `At startup`.
* **Settings:** Daily (Diariamente) às `08:00`.
* **Advanced settings:**
  * Habilitar: **Randomize delay for up to (random delay): 30 minutes**.
  * *Justificativa Técnica:* A introdução do retardo randômico impede picos simultâneos de I/O de disco no servidor de arquivos e contenção de banda de rede causados por centenas de computadores iniciando o script no mesmo segundo.

### Aba Actions

* **Action:** `Start a program`
* **Program/script:** `powershell.exe`
* **Add arguments:**

```text
-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "\\SRV-FILES01\Scripts$\Get-InfraInventory.ps1" -OutputPath "\\SRV-FILES01\InventarioHTML$" -MaxUptimeDays 30
```

### Aba Conditions & Settings

* Desmarcar a opção de interromper caso o computador entre em bateria.
* Marcar: `Run task as soon as possible after a scheduled start is missed`.
