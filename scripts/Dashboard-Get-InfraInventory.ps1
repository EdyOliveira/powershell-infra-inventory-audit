<#
.SYNOPSIS
    Coleta paralela de inventário técnico, hardware, software e hardening via WinRM com exportação HTML, JSON e CSV.

.DESCRIPTION
    Executa auditoria local ou remota paralela em estações e servidores Windows usando CIM e WinRM.
    Inclui auditoria de BitLocker, TPM, Secure Boot, Firewall (Domain/Private/Public), protocolo SMBv1
    e certificados digitais próximos do vencimento. Exporta relatórios visuais em HTML (com navegação
    rápida nos cards KPI e Dashboard_Geral.html) e dados estruturados limpos em JSON e CSV para Power BI,
    Excel ou GLPI.

.PARAMETER ComputerName
    Lista de computadores alvo (aceita array, pipeline ou caminho para arquivo .txt). Padrão: máquina local.

.PARAMETER ExportFormat
    Formatos de saída desejados. Aceita combinação de: HTML, JSON, CSV (ex: "HTML,JSON,CSV"). Padrão: HTML.

.PARAMETER ThrottleLimit
    Número máximo de conexões WinRM simultâneas. Padrão: 15.

.PARAMETER Credential
    Credenciais alternativas (PSCredential) para autenticação remota via WinRM.

.PARAMETER OutputPath
    Diretório local ou compartilhamento UNC onde os relatórios e logs serão salvos. Padrão: C:\Temp\InventarioTI.

.PARAMETER MaxUptimeDays
    Limite de dias sem reinicialização antes de sinalizar alerta. Padrão: 45.

.PARAMETER CertWarningDays
    Antecedência em dias para alertar sobre certificados digitais próximos do vencimento. Padrão: 30.

.EXAMPLE
    .\Get-InfraInventory.ps1

.EXAMPLE
    .\Get-InfraInventory.ps1 -ExportFormat "HTML,JSON,CSV"

.EXAMPLE
    .\Get-InfraInventory.ps1 -ComputerName "WKS-01","SRV-APP01" -ExportFormat "HTML,CSV" -OutputPath "\\SRV-FILES01\Inventario$"
#>

[CmdletBinding()]
param (
    [Parameter(ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true)]
    [Alias("CN", "HostName")]
    [string[]]$ComputerName = @($env:COMPUTERNAME),

    [Parameter()]
    [string[]]$ExportFormat = @("HTML"),

    [Parameter()]
    [ValidateRange(1, 64)]
    [int]$ThrottleLimit = 15,

    [Parameter()]
    [System.Management.Automation.PSCredential]$Credential,

    [Parameter()]
    [string]$OutputPath = "C:\Temp\InventarioTI",

    [Parameter()]
    [int]$MaxUptimeDays = 45,

    [Parameter()]
    [int]$CertWarningDays = 30
)

begin {
    $ErrorActionPreference = 'SilentlyContinue'

    if (-not (Test-Path -Path $OutputPath)) {
        New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
    }

    $TargetList     = New-Object System.Collections.Generic.List[string]
    $FileTimestamp  = Get-Date -Format "yyyyMMdd_HHmmss"
    $CollectionDate = Get-Date -Format "dd/MM/yyyy HH:mm:ss"
    $ErrorLogFile   = Join-Path -Path $OutputPath -ChildPath "erros_coleta.log"

    # Normaliza formatos (aceita -ExportFormat HTML,JSON,CSV ou -ExportFormat "HTML, JSON, CSV")
    $Formats = @(
        $ExportFormat |
        ForEach-Object { $_ -split ',' } |
        ForEach-Object { $_.Trim().ToUpper() } |
        Where-Object { $_ -in @("HTML", "JSON", "CSV") } |
        Select-Object -Unique
    )
    if ($Formats.Count -eq 0) { $Formats = @("HTML") }

    # --- Funções Auxiliares de Renderização e Higienização ---
    function Remove-HtmlTags {
        param ([string]$Text)
        if ([string]::IsNullOrEmpty($Text)) { return "" }
        $clean = $Text -replace '<[^>]+>', ''
        return [System.Net.WebUtility]::HtmlDecode($clean).Trim()
    }

    function ConvertTo-CleanObjects {
        param ([array]$Items)
        if (-not $Items) { return @() }
        foreach ($item in $Items) {
            $ordered = [ordered]@{}
            foreach ($prop in $item.PSObject.Properties) {
                $val = $prop.Value
                if ($val -is [string]) {
                    $ordered[$prop.Name] = Remove-HtmlTags -Text $val
                } else {
                    $ordered[$prop.Name] = $val
                }
            }
            [PSCustomObject]$ordered
        }
    }

    function New-StatusBadge {
        param (
            [string]$Text,
            [ValidateSet("ok", "warn", "crit", "neutral")]
            [string]$Level = "neutral"
        )
        $safeText = [System.Net.WebUtility]::HtmlEncode($Text)
        return "<span class='badge badge-$Level'>$safeText</span>"
    }

    function ConvertTo-StyledTable {
        param (
            [Parameter(Mandatory = $true)]
            [AllowEmptyCollection()]
            [array]$Data,
            [string]$TableId = "",
            [string[]]$RawHtmlColumns = @()
        )
        if (-not $Data -or $Data.Count -eq 0) {
            return "<p class='empty-msg'>Nenhum registro encontrado.</p>"
        }

        $idAttr = if ($TableId) { " id='$TableId'" } else { "" }
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine("<table class='data-table'$idAttr>")
        [void]$sb.AppendLine("<thead><tr>")

        $headers = $Data[0].PSObject.Properties.Name
        foreach ($h in $headers) {
            $safeHeader = [System.Net.WebUtility]::HtmlEncode($h)
            [void]$sb.AppendLine("<th>$safeHeader</th>")
        }
        [void]$sb.AppendLine("</tr></thead><tbody>")

        foreach ($row in $Data) {
            [void]$sb.AppendLine("<tr>")
            foreach ($h in $headers) {
                $val = [string]$row.$h
                if ($val -like "<span class='badge *" -or $h -in $RawHtmlColumns) {
                    [void]$sb.AppendLine("<td>$val</td>")
                } else {
                    $safeVal = [System.Net.WebUtility]::HtmlEncode($val)
                    [void]$sb.AppendLine("<td>$safeVal</td>")
                }
            }
            [void]$sb.AppendLine("</tr>")
        }

        [void]$sb.AppendLine("</tbody></table>")
        return $sb.ToString()
    }

    $SharedCss = @"
<style>
    :root {
        --bg: #f1f5f9; --card: #ffffff; --text: #1e293b; --muted: #64748b;
        --primary: #0f172a; --accent: #2563eb; --border: #e2e8f0;
    }
    * { box-sizing: border-box; }
    html { scroll-behavior: smooth; }
    body { font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; background-color: var(--bg); color: var(--text); margin: 0; padding: 24px; }
    .container { max-width: 1360px; margin: 0 auto; }
    .header { background: var(--primary); color: #fff; padding: 20px 24px; border-radius: 10px; margin-bottom: 20px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; }
    .header h1 { margin: 0 0 6px 0; font-size: 22px; }
    .header p { margin: 0; font-size: 13px; color: #cbd5e1; }
    .back-link { color: #93c5fd; text-decoration: none; font-size: 13px; font-weight: 600; border: 1px solid #334155; padding: 6px 12px; border-radius: 6px; }
    .back-link:hover { background: #1e293b; }
    .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 16px; margin-bottom: 24px; }
    .kpi-card { display: block; text-decoration: none; color: inherit; background: var(--card); padding: 16px 20px; border-radius: 10px; border-left: 5px solid var(--muted); box-shadow: 0 1px 3px rgba(0,0,0,0.06); transition: transform 0.15s ease, box-shadow 0.15s ease; }
    a.kpi-card:hover { transform: translateY(-2px); box-shadow: 0 6px 14px rgba(15, 23, 42, 0.1); cursor: pointer; }
    .kpi-card .kpi-header { display: flex; justify-content: space-between; align-items: center; }
    .kpi-card .kpi-title { font-size: 12px; text-transform: uppercase; color: var(--muted); font-weight: 600; }
    .kpi-card .kpi-arrow { font-size: 12px; color: var(--accent); font-weight: 700; opacity: 0.75; }
    a.kpi-card:hover .kpi-arrow { opacity: 1; }
    .kpi-card .kpi-value { font-size: 17px; font-weight: 700; margin-top: 6px; color: var(--primary); }
    .kpi-ok { border-left-color: #16a34a; }
    .kpi-warn { border-left-color: #d97706; }
    .kpi-crit { border-left-color: #dc2626; }
    .section { background: var(--card); padding: 20px; border-radius: 10px; margin-bottom: 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.06); overflow-x: auto; scroll-margin-top: 20px; }
    .section:target { outline: 2px solid var(--accent); box-shadow: 0 0 0 4px rgba(37, 99, 235, 0.12); }
    .section h2 { margin: 0 0 14px 0; font-size: 16px; color: var(--primary); border-bottom: 1px solid var(--border); padding-bottom: 8px; }
    .sub-title { font-size: 14px; color: #334155; margin: 18px 0 8px 0; font-weight: 600; }
    .data-table { width: 100%; border-collapse: collapse; font-size: 13px; }
    .data-table th, .data-table td { text-align: left; padding: 10px 12px; border-bottom: 1px solid var(--border); }
    .data-table th { background-color: #f8fafc; font-weight: 600; color: var(--primary); }
    .data-table tr:hover { background-color: #f8fafc; }
    .badge { display: inline-block; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 600; }
    .badge-ok { background: #dcfce7; color: #166534; }
    .badge-warn { background: #fef3c7; color: #92400e; }
    .badge-crit { background: #fee2e2; color: #991b1b; }
    .badge-neutral { background: #e2e8f0; color: #334155; }
    .btn-report { display: inline-block; padding: 4px 10px; background: var(--accent); color: #fff; text-decoration: none; border-radius: 5px; font-size: 12px; font-weight: 600; }
    .btn-report:hover { background: #1d4ed8; }
    .search-bar { display: flex; justify-content: space-between; align-items: center; gap: 12px; margin-bottom: 12px; flex-wrap: wrap; }
    .search-input { padding: 8px 12px; border: 1px solid var(--border); border-radius: 6px; width: 340px; max-width: 100%; outline: none; font-size: 13px; }
    .search-input:focus { border-color: var(--accent); box-shadow: 0 0 0 2px rgba(37,99,235,0.15); }
    .counter-text { font-size: 12px; color: var(--muted); }
    .empty-msg { font-size: 13px; color: var(--muted); margin: 4px 0; }
    .footer { font-size: 12px; color: var(--muted); margin-top: 28px; text-align: right; }
</style>
"@

    # --- ScriptBlock Autocontido Executado nos Hosts Alvo ---
    $RemoteCollectorBlock = {
        param([int]$MaxUptime, [int]$CertDaysLimit)
        $ErrorActionPreference = 'SilentlyContinue'

        function ConvertFrom-EdidBytes {
            param ([uint16[]]$Bytes)
            if (-not $Bytes) { return "N/D" }
            $chars = foreach ($b in $Bytes) { if ($b -gt 0) { [char]$b } }
            return (-join $chars).Trim()
        }

        function New-LocalBadge {
            param ([string]$Text, [string]$Level = "neutral")
            $safeText = [System.Net.WebUtility]::HtmlEncode($Text)
            return "<span class='badge badge-$Level'>$safeText</span>"
        }

        $HostName = $env:COMPUTERNAME
        $CS   = Get-CimInstance -ClassName Win32_ComputerSystem
        $BIOS = Get-CimInstance -ClassName Win32_BIOS
        $CPU  = Get-CimInstance -ClassName Win32_Processor | Select-Object -First 1
        $OS   = Get-CimInstance -ClassName Win32_OperatingSystem

        $UptimeDays  = [math]::Round(((Get-Date) - $OS.LastBootUpTime).TotalDays, 1)
        $UptimeLevel = if ($UptimeDays -gt $MaxUptime) { "crit" } elseif ($UptimeDays -gt ($MaxUptime * 0.75)) { "warn" } else { "ok" }
        $UptimeLabel = if ($UptimeDays -gt $MaxUptime) { "$UptimeDays dias (Alerta > $MaxUptime d)" } else { "$UptimeDays dias (OK)" }

        $RamModules = Get-CimInstance -ClassName Win32_PhysicalMemory
        $TotalRamGB = [math]::Round(($RamModules | Measure-Object -Property Capacity -Sum).Sum / 1GB, 2)
        $RamDetails = ($RamModules | ForEach-Object { "$([math]::Round($_.Capacity / 1GB, 0)) GB ($($_.Speed) MHz)" }) -join " + "

        $SystemInfo = @([PSCustomObject]@{
            Hostname       = $HostName
            UsuarioLogado  = if ($CS.UserName) { $CS.UserName } else { "$env:USERDOMAIN\$env:USERNAME" }
            Fabricante     = $CS.Manufacturer
            Modelo         = $CS.Model
            SerialBIOS     = $BIOS.SerialNumber
            Processador    = $CPU.Name.Trim()
            MemoriaTotal   = "$TotalRamGB GB [$RamDetails]"
            SistemaOp      = "$($OS.Caption) ($($OS.OSArchitecture) - Build $($OS.BuildNumber))"
            TempoAtividade = (New-LocalBadge -Text $UptimeLabel -Level $UptimeLevel)
        })

        # Armazenamento Físico (com fallback para Win32_DiskDrive)
        $DisksRaw = Get-PhysicalDisk
        $Disks = if ($DisksRaw) {
            foreach ($d in $DisksRaw) {
                $hLvl = if ($d.HealthStatus -eq "Healthy") { "ok" } else { "crit" }
                [PSCustomObject]@{
                    Modelo       = $d.FriendlyName
                    TipoMidia    = $d.MediaType
                    Barramento   = $d.BusType
                    CapacidadeGB = [math]::Round($d.Size / 1GB, 2)
                    Saude        = (New-LocalBadge -Text $d.HealthStatus -Level $hLvl)
                }
            }
        } else {
            $Win32Disks = Get-CimInstance -ClassName Win32_DiskDrive
            if ($Win32Disks) {
                foreach ($d in $Win32Disks) {
                    $hLvl = if ($d.Status -eq "OK") { "ok" } else { "crit" }
                    [PSCustomObject]@{
                        Modelo       = $d.Model
                        TipoMidia    = $d.MediaType
                        Barramento   = $d.InterfaceType
                        CapacidadeGB = [math]::Round($d.Size / 1GB, 2)
                        Saude        = (New-LocalBadge -Text $d.Status -Level $hLvl)
                    }
                }
            } else {
                @([PSCustomObject]@{ Modelo = "N/D"; TipoMidia = "-"; Barramento = "-"; CapacidadeGB = 0; Saude = (New-LocalBadge -Text "N/D" -Level "neutral") })
            }
        }

        # Monitores EDID
        $MonitorsRaw = Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID
        $Monitors = @(foreach ($m in $MonitorsRaw) {
            [PSCustomObject]@{
                Fabricante    = ConvertFrom-EdidBytes -Bytes $m.ManufacturerName
                Modelo        = ConvertFrom-EdidBytes -Bytes $m.UserFriendlyName
                NumeroSerie   = ConvertFrom-EdidBytes -Bytes $m.SerialNumberID
                AnoFabricacao = $m.YearOfManufacture
            }
        })
        if ($Monitors.Count -eq 0) {
            $Monitors = @([PSCustomObject]@{ Fabricante = "N/D"; Modelo = "Nenhum monitor EDID detectado"; NumeroSerie = "-"; AnoFabricacao = "-" })
        }

        # Rede
        $Network = @(Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter "IPEnabled = True" | ForEach-Object {
            [PSCustomObject]@{
                Adaptador     = $_.Description
                EnderecoIP    = ($_.IPAddress | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' }) -join ", "
                MACAddress    = $_.MACAddress
                Gateway       = ($_.DefaultIPGateway) -join ", "
                ServidoresDNS = ($_.DNSServerSearchOrder) -join ", "
            }
        })
        $PrimaryIP = ($Network | Select-Object -First 1).EnderecoIP

        # Antivírus / EDR
        $AVProducts = Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntiVirusProduct
        $KpiAvText  = "Não Detectado"
        $KpiAvLevel = "crit"

        $Antivirus = if ($AVProducts) {
            foreach ($av in $AVProducts) {
                $hexState   = "{0:X6}" -f $av.productState
                $isActive   = $hexState.Substring(2, 2) -in @("10", "11")
                $isUpToDate = $hexState.Substring(4, 2) -eq "00"
                if ($isActive) { $KpiAvText = $av.displayName; $KpiAvLevel = "ok" }
                [PSCustomObject]@{
                    Solucao     = $av.displayName
                    EstadoHex   = "0x$hexState"
                    ProtecaoRT  = if ($isActive) { New-LocalBadge -Text "Ativo" -Level "ok" } else { New-LocalBadge -Text "Inativo" -Level "crit" }
                    Assinaturas = if ($isUpToDate) { New-LocalBadge -Text "Atualizado" -Level "ok" } else { New-LocalBadge -Text "Desatualizado" -Level "warn" }
                }
            }
        } else {
            $Def = Get-MpComputerStatus -ErrorAction SilentlyContinue
            if ($Def) {
                $KpiAvText  = "Microsoft Defender"
                $KpiAvLevel = if ($Def.RealTimeProtectionEnabled) { "ok" } else { "crit" }
                @([PSCustomObject]@{
                    Solucao     = "Microsoft Defender Antivirus"
                    EstadoHex   = "Nativo"
                    ProtecaoRT  = if ($Def.RealTimeProtectionEnabled) { New-LocalBadge -Text "Ativo" -Level "ok" } else { New-LocalBadge -Text "Inativo" -Level "crit" }
                    Assinaturas = (New-LocalBadge -Text "Atualizado em $($Def.AntivirusSignatureLastUpdated.ToString('dd/MM/yyyy'))" -Level "ok")
                })
            } else {
                @([PSCustomObject]@{ Solucao = "Não identificado"; EstadoHex = "-"; ProtecaoRT = (New-LocalBadge -Text "Verificar" -Level "crit"); Assinaturas = (New-LocalBadge -Text "N/D" -Level "neutral") })
            }
        }

        # Hardening de Sistema (BitLocker, TPM, Secure Boot)
        $HardeningItems = @()
        $KpiBlText  = "Desativado"
        $KpiBlLevel = "crit"
        try {
            $BlVol = Get-BitLockerVolume -MountPoint $env:SystemDrive -ErrorAction Stop
            if ($BlVol.ProtectionStatus -eq "On") {
                $KpiBlText  = "Protegido ($($BlVol.EncryptionPercentage)%)"
                $KpiBlLevel = "ok"
                $blBadge    = New-LocalBadge -Text "Ativo" -Level "ok"
            } else {
                $KpiBlText  = "Desprotegido"
                $KpiBlLevel = "crit"
                $blBadge    = New-LocalBadge -Text "Inativo" -Level "crit"
            }
            $blDetail = "Volume $env:SystemDrive | Criptografado: $($BlVol.EncryptionPercentage)% | Método: $($BlVol.EncryptionMethod)"
        } catch {
            $KpiBlText  = "Indisponível"
            $KpiBlLevel = "warn"
            $blBadge    = New-LocalBadge -Text "Módulo N/D" -Level "warn"
            $blDetail   = "Feature BitLocker não instalada ou permissão insuficiente"
        }
        $HardeningItems += [PSCustomObject]@{ Controle = "Criptografia BitLocker"; Status = $blBadge; Detalhes = $blDetail }

        try {
            $Tpm = Get-Tpm -ErrorAction Stop
            if ($Tpm.TpmPresent -and $Tpm.TpmReady) {
                $tpmBadge  = New-LocalBadge -Text "Pronto" -Level "ok"
                $tpmDetail = "TPM Presente e Habilitado (ManufacturerId: $($Tpm.ManufacturerIdTxt))"
            } else {
                $tpmBadge  = New-LocalBadge -Text "Não Pronto" -Level "warn"
                $tpmDetail = "Presente: $($Tpm.TpmPresent) | Pronto: $($Tpm.TpmReady)"
            }
        } catch {
            $tpmBadge  = New-LocalBadge -Text "Indisponível" -Level "warn"
            $tpmDetail = "Não foi possível consultar o chip TPM"
        }
        $HardeningItems += [PSCustomObject]@{ Controle = "Módulo TPM"; Status = $tpmBadge; Detalhes = $tpmDetail }

        try {
            $SbState = Confirm-SecureBootUEFI -ErrorAction Stop
            if ($SbState) {
                $sbBadge  = New-LocalBadge -Text "Habilitado" -Level "ok"
                $sbDetail = "Inicialização Segura UEFI ativa"
            } else {
                $sbBadge  = New-LocalBadge -Text "Desabilitado" -Level "crit"
                $sbDetail = "UEFI detectado, mas Secure Boot está desligado"
            }
        } catch {
            $sbBadge  = New-LocalBadge -Text "Legacy / N/D" -Level "warn"
            $sbDetail = "Firmware Legacy BIOS ou VM sem UEFI"
        }
        $HardeningItems += [PSCustomObject]@{ Controle = "Secure Boot (UEFI)"; Status = $sbBadge; Detalhes = $sbDetail }

        # --- Hardening Avançado de Rede (Firewall, SMBv1 e Certificados) ---
        $NetHardeningIssues = 0

        $FwProfilesRaw = Get-NetFirewallProfile -ErrorAction SilentlyContinue
        $FirewallProfiles = if ($FwProfilesRaw) {
            foreach ($fp in $FwProfilesRaw) {
                $isEnabled = [bool]$fp.Enabled
                if (-not $isEnabled) { $NetHardeningIssues++ }
                [PSCustomObject]@{
                    Perfil        = $fp.Name
                    Estado        = if ($isEnabled) { New-LocalBadge -Text "Ativo" -Level "ok" } else { New-LocalBadge -Text "Desativado" -Level "crit" }
                    EntradaPadrao = $fp.DefaultInboundAction
                    SaidaPadrao   = $fp.DefaultOutboundAction
                }
            }
        } else {
            @([PSCustomObject]@{ Perfil = "N/D"; Estado = (New-LocalBadge -Text "Indisponível" -Level "warn"); EntradaPadrao = "-"; SaidaPadrao = "-" })
        }

        $Smb1Active = $false
        $Smb1Detail = "Protocolo SMBv1 desabilitado (Conforme)"
        try {
            $SmbCfg = Get-SmbServerConfiguration -ErrorAction Stop
            if ($SmbCfg.EnableSMB1Protocol) {
                $Smb1Active = $true
                $Smb1Detail = "SMB1Protocol ativo no serviço LanmanServer (Risco crítico de movimentação lateral/ransomware)"
            }
        } catch {
            $RegSmb = Get-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Services\LanmanServer\Parameters" -Name "SMB1" -ErrorAction SilentlyContinue
            if ($RegSmb -and $RegSmb.SMB1 -eq 1) {
                $Smb1Active = $true
                $Smb1Detail = "Chave de Registro LanmanServer\Parameters\SMB1 = 1"
            }
        }
        if ($Smb1Active) { $NetHardeningIssues++ }

        $SmbAudit = @([PSCustomObject]@{
            Protocolo = "SMBv1 (CIFS Legado)"
            Status    = if ($Smb1Active) { New-LocalBadge -Text "Ativo (Vulnerável)" -Level "crit" } else { New-LocalBadge -Text "Desativado (Seguro)" -Level "ok" }
            Detalhes  = $Smb1Detail
        })

        $Now       = Get-Date
        $LimitDate = $Now.AddDays($CertDaysLimit)
        $CertsRaw  = Get-ChildItem -Path "Cert:\LocalMachine\My" -ErrorAction SilentlyContinue |
            Where-Object { $_.NotAfter -le $LimitDate } |
            Sort-Object NotAfter

        $ExpiringCerts = @(foreach ($c in $CertsRaw) {
            $daysLeft = [math]::Round(($c.NotAfter - $Now).TotalDays, 0)
            $NetHardeningIssues++
            if ($daysLeft -lt 0) {
                $cBadge = New-LocalBadge -Text "Vencido há $([math]::Abs($daysLeft)) d" -Level "crit"
            } else {
                $cBadge = New-LocalBadge -Text "Vence em $daysLeft d" -Level "warn"
            }
            [PSCustomObject]@{
                Assunto    = $c.Subject
                Emissor    = $c.Issuer
                ExpiraEm   = $c.NotAfter.ToString("dd/MM/yyyy")
                Thumbprint = $c.Thumbprint.Substring(0, 12) + "..."
                Situacao   = $cBadge
            }
        })

        $KpiNetHardLevel = if ($NetHardeningIssues -eq 0) { "ok" } elseif ($Smb1Active -or ($FwProfilesRaw | Where-Object { -not $_.Enabled })) { "crit" } else { "warn" }
        $KpiNetHardText  = if ($NetHardeningIssues -eq 0) { "Conforme (0 alertas)" } else { "$NetHardeningIssues alerta(s)" }

        # Administradores Locais (SID S-1-5-32-544)
        $AdminGroup  = Get-LocalGroup -SID "S-1-5-32-544"
        $LocalAdmins = @(Get-LocalGroupMember -Group $AdminGroup.Name | Select-Object `
            @{Name = "Conta"; Expression = { $_.Name } },
            @{Name = "TipoObjeto"; Expression = { $_.ObjectClass } },
            @{Name = "Origem"; Expression = { $_.PrincipalSource } })
        $AdminCount    = $LocalAdmins.Count
        $KpiAdminLevel = if ($AdminCount -le 2) { "ok" } elseif ($AdminCount -le 4) { "warn" } else { "crit" }

        # HotFixes
        $Updates = @(Get-HotFix | Sort-Object InstalledOn -Descending | Select-Object -First 10 `
            @{Name = "HotFixID"; Expression = { $_.HotFixID } },
            @{Name = "Descricao"; Expression = { $_.Description } },
            @{Name = "InstaladoEm"; Expression = { if ($_.InstalledOn) { $_.InstalledOn.ToString("dd/MM/yyyy") } else { "N/D" } } })

        # Softwares (Registro x64 e x86)
        $RegPaths = @(
            "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
            "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
        )
        $Software = @(Get-ItemProperty $RegPaths |
            Where-Object { $_.DisplayName -and $_.SystemComponent -ne 1 } |
            Select-Object `
                @{Name = "Aplicativo"; Expression = { $_.DisplayName } },
                @{Name = "Versao"; Expression = { $_.DisplayVersion } },
                @{Name = "Fabricante"; Expression = { $_.Publisher } } |
            Sort-Object Aplicativo -Unique)

        return [PSCustomObject]@{
            Hostname         = $HostName
            Manufacturer     = $CS.Manufacturer
            Model            = $CS.Model
            SerialBIOS       = $BIOS.SerialNumber
            OSCaption        = $OS.Caption
            OSBuild          = $OS.BuildNumber
            CPUName          = $CPU.Name.Trim()
            PrimaryIP        = $PrimaryIP
            PrimaryMAC       = ($Network | Select-Object -First 1).MACAddress
            TotalRamGB       = $TotalRamGB
            UptimeDays       = $UptimeDays
            UptimeLevel      = $UptimeLevel
            KpiAvText        = $KpiAvText
            KpiAvLevel       = $KpiAvLevel
            KpiBlText        = $KpiBlText
            KpiBlLevel       = $KpiBlLevel
            KpiNetHardText   = $KpiNetHardText
            KpiNetHardLevel  = $KpiNetHardLevel
            NetHardIssues    = $NetHardeningIssues
            AdminCount       = $AdminCount
            KpiAdminLevel    = $KpiAdminLevel
            SoftwareCount    = $Software.Count
            SystemInfo       = $SystemInfo
            Disks            = $Disks
            Monitors         = $Monitors
            Network          = $Network
            Antivirus        = $Antivirus
            HardeningItems   = $HardeningItems
            FirewallProfiles = $FirewallProfiles
            SmbAudit         = $SmbAudit
            ExpiringCerts    = $ExpiringCerts
            LocalAdmins      = $LocalAdmins
            Updates          = $Updates
            Software         = $Software
        }
    }
}

process {
    foreach ($item in $ComputerName) {
        if (-not [string]::IsNullOrWhiteSpace($item)) {
            $TargetList.Add($item.Trim())
        }
    }
}

end {
    $UniqueTargets = $TargetList | Select-Object -Unique
    $Results       = New-Object System.Collections.Generic.List[object]
    $FailedHosts   = New-Object System.Collections.Generic.List[string]

    Write-Host "Iniciando coleta em $($UniqueTargets.Count) host(s) | Formatos: $($Formats -join ', ')..." -ForegroundColor Cyan

    $LocalTargets  = @($UniqueTargets | Where-Object { $_ -in @($env:COMPUTERNAME, "localhost", "127.0.0.1", ".") })
    $RemoteTargets = @($UniqueTargets | Where-Object { $_ -notin @($env:COMPUTERNAME, "localhost", "127.0.0.1", ".") })

    if ($LocalTargets.Count -gt 0) {
        try {
            $localData = & $RemoteCollectorBlock -MaxUptime $MaxUptimeDays -CertDaysLimit $CertWarningDays
            $Results.Add($localData)
        } catch {
            $msg = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] LOCALHOST ($env:COMPUTERNAME) - Falha na coleta local: $($_.Exception.Message)"
            Add-Content -Path $ErrorLogFile -Value $msg -Encoding UTF8
            $FailedHosts.Add($env:COMPUTERNAME)
        }
    }

    if ($RemoteTargets.Count -gt 0) {
        $InvokeParams = @{
            ComputerName  = $RemoteTargets
            ScriptBlock   = $RemoteCollectorBlock
            ArgumentList  = @($MaxUptimeDays, $CertWarningDays)
            ThrottleLimit = $ThrottleLimit
            ErrorAction   = 'SilentlyContinue'
            ErrorVariable = 'WinRmErrors'
        }
        if ($Credential) {
            $InvokeParams['Credential'] = $Credential
        }

        $RemoteData = Invoke-Command @InvokeParams
        foreach ($rd in $RemoteData) {
            if ($rd.Hostname) {
                $Results.Add($rd)
            }
        }

        foreach ($err in $WinRmErrors) {
            $targetErr = if ($err.TargetObject) { $err.TargetObject } else { "HostDesconhecido" }
            $logLine   = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $targetErr - Falha WinRM: $($err.Exception.Message)"
            Add-Content -Path $ErrorLogFile -Value $logLine -Encoding UTF8
            if ($targetErr -notin $FailedHosts) {
                $FailedHosts.Add($targetErr)
            }
        }
    }

    $SortedResults = @($Results | Sort-Object Hostname)

    # =========================================================================
    # EXPORTAÇÃO 1: FORMATO HTML (Relatórios Individuais + Dashboard_Geral.html)
    # =========================================================================
    if ("HTML" -in $Formats) {
        $FleetSummary = New-Object System.Collections.Generic.List[object]

        $JsIndividual = @"
<script>
    function filterSoftware() {
        const input = document.getElementById('softSearch');
        const filter = input.value.toLowerCase();
        const table = document.getElementById('softwareTable');
        if (!table) return;
        const rows = table.getElementsByTagName('tr');
        let visible = 0;
        for (let i = 1; i < rows.length; i++) {
            const match = rows[i].textContent.toLowerCase().includes(filter);
            rows[i].style.display = match ? '' : 'none';
            if (match) visible++;
        }
        const counter = document.getElementById('softCount');
        if (counter) counter.textContent = 'Exibindo ' + visible + ' de ' + (rows.length - 1) + ' aplicativos';
    }
</script>
"@

        foreach ($r in $SortedResults) {
            $ReportFileName = "$($r.Hostname)_${FileTimestamp}.html"
            $ReportFullPath = Join-Path -Path $OutputPath -ChildPath $ReportFileName

            $HtmlSys   = ConvertTo-StyledTable -Data $r.SystemInfo
            $HtmlDisk  = ConvertTo-StyledTable -Data $r.Disks
            $HtmlMon   = ConvertTo-StyledTable -Data $r.Monitors
            $HtmlNet   = ConvertTo-StyledTable -Data $r.Network
            $HtmlAv    = ConvertTo-StyledTable -Data $r.Antivirus
            $HtmlHard  = ConvertTo-StyledTable -Data $r.HardeningItems
            $HtmlFw    = ConvertTo-StyledTable -Data $r.FirewallProfiles
            $HtmlSmb   = ConvertTo-StyledTable -Data $r.SmbAudit
            $HtmlCert  = if ($r.ExpiringCerts.Count -gt 0) {
                ConvertTo-StyledTable -Data $r.ExpiringCerts
            } else {
                "<p class='empty-msg'><span class='badge badge-ok'>OK</span> Nenhum certificado vencido ou expirando nos próximos $CertWarningDays dias em LocalMachine\My.</p>"
            }
            $HtmlAdm   = ConvertTo-StyledTable -Data $r.LocalAdmins
            $HtmlUpd   = ConvertTo-StyledTable -Data $r.Updates
            $HtmlSoft  = ConvertTo-StyledTable -Data $r.Software -TableId "softwareTable"

            $HostHtml = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Inventário e Auditoria - $($r.Hostname)</title>
    $SharedCss
</head>
<body>
    <div class="container">
        <div class="header">
            <div>
                <h1>Dashboard de Inventário e Conformidade — $($r.Hostname)</h1>
                <p>Coletado em: $CollectionDate | SO: $($r.OSCaption) | Softwares: $($r.SoftwareCount)</p>
            </div>
            <a href="Dashboard_Geral.html" class="back-link">&larr; Voltar ao Dashboard Geral</a>
        </div>

        <div class="kpi-grid">
            <a href="#sec-av" class="kpi-card kpi-$($r.KpiAvLevel)" title="Ir para Proteção Antivírus / EDR">
                <div class="kpi-header"><span class="kpi-title">Antivírus / EDR</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$($r.KpiAvText)</div>
            </a>
            <a href="#sec-hardening" class="kpi-card kpi-$($r.KpiBlLevel)" title="Ir para Hardening de Sistema (BitLocker, TPM, Secure Boot)">
                <div class="kpi-header"><span class="kpi-title">BitLocker (Sistema)</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$($r.KpiBlText)</div>
            </a>
            <a href="#sec-net-hardening" class="kpi-card kpi-$($r.KpiNetHardLevel)" title="Ir para Hardening Avançado de Rede">
                <div class="kpi-header"><span class="kpi-title">Hardening Rede / Certs</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$($r.KpiNetHardText)</div>
            </a>
            <a href="#sec-sys" class="kpi-card kpi-$($r.UptimeLevel)" title="Ir para Sistema Operacional e Hardware">
                <div class="kpi-header"><span class="kpi-title">Tempo de Atividade</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$($r.UptimeDays) dias</div>
            </a>
            <a href="#sec-admins" class="kpi-card kpi-$($r.KpiAdminLevel)" title="Ir para Administradores Locais">
                <div class="kpi-header"><span class="kpi-title">Administradores Locais</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$($r.AdminCount) conta(s)</div>
            </a>
        </div>

        <div id="sec-sys" class="section"><h2>1. Sistema Operacional e Hardware</h2>$HtmlSys</div>
        <div id="sec-disk" class="section"><h2>2. Armazenamento Físico</h2>$HtmlDisk</div>
        <div id="sec-mon" class="section"><h2>3. Monitores Conectados (EDID)</h2>$HtmlMon</div>
        <div id="sec-net" class="section"><h2>4. Interfaces de Rede Ativas</h2>$HtmlNet</div>
        <div id="sec-av" class="section"><h2>5. Proteção Antivírus / EDR</h2>$HtmlAv</div>
        <div id="sec-hardening" class="section"><h2>6. Hardening de Sistema (BitLocker, TPM e Secure Boot)</h2>$HtmlHard</div>
        <div id="sec-net-hardening" class="section">
            <h2>7. Hardening Avançado de Rede (Firewall, SMBv1 e Certificados)</h2>
            <div class="sub-title">Perfis do Windows Defender Firewall</div>
            $HtmlFw
            <div class="sub-title">Auditoria de Protocolo Legado (SMBv1)</div>
            $HtmlSmb
            <div class="sub-title">Certificados Digitais (Vencidos ou Expirando em &le; $CertWarningDays dias)</div>
            $HtmlCert
        </div>
        <div id="sec-admins" class="section"><h2>8. Administradores Locais (SID S-1-5-32-544)</h2>$HtmlAdm</div>
        <div id="sec-updates" class="section"><h2>9. Últimas Atualizações do Windows (HotFixes)</h2>$HtmlUpd</div>

        <div id="sec-software" class="section">
            <h2>10. Softwares Instalados</h2>
            <div class="search-bar">
                <input type="text" id="softSearch" class="search-input" onkeyup="filterSoftware()" placeholder="Filtrar por nome, versão ou fabricante...">
                <span id="softCount" class="counter-text">Exibindo $($r.SoftwareCount) de $($r.SoftwareCount) aplicativos</span>
            </div>
            $HtmlSoft
        </div>

        <div class="footer">Gerado automaticamente via Get-InfraInventory.ps1 | Saída: $OutputPath</div>
    </div>
    $JsIndividual
</body>
</html>
"@
            $HostHtml | Out-File -FilePath $ReportFullPath -Encoding UTF8

            $FleetSummary.Add([PSCustomObject]@{
                Hostname      = $r.Hostname
                EnderecoIP    = if ($r.PrimaryIP) { $r.PrimaryIP } else { "N/D" }
                SistemaOp     = $r.OSCaption
                Antivirus     = (New-StatusBadge -Text $r.KpiAvText -Level $r.KpiAvLevel)
                BitLocker     = (New-StatusBadge -Text $r.KpiBlText -Level $r.KpiBlLevel)
                HardeningRede = (New-StatusBadge -Text $r.KpiNetHardText -Level $r.KpiNetHardLevel)
                Uptime        = (New-StatusBadge -Text "$($r.UptimeDays) d" -Level $r.UptimeLevel)
                AdminsLocais  = (New-StatusBadge -Text "$($r.AdminCount)" -Level $r.KpiAdminLevel)
                Relatorio     = "<a href='$ReportFileName' class='btn-report'>Abrir Detalhes</a>"
            })
        }

        $TotalOk       = $SortedResults.Count
        $TotalFail     = $FailedHosts.Count
        $NoBitLocker   = @($SortedResults | Where-Object { $_.KpiBlLevel -ne "ok" }).Count
        $NetHardAlerts = @($SortedResults | Where-Object { $_.NetHardIssues -gt 0 }).Count
        $HighUptime    = @($SortedResults | Where-Object { $_.UptimeLevel -eq "crit" }).Count

        $KpiBlFleetLvl  = if ($NoBitLocker -eq 0 -and $TotalOk -gt 0) { "ok" } elseif ($NoBitLocker -gt 0) { "crit" } else { "neutral" }
        $KpiNhFleetLvl  = if ($NetHardAlerts -eq 0 -and $TotalOk -gt 0) { "ok" } elseif ($NetHardAlerts -gt 0) { "crit" } else { "neutral" }
        $KpiUpFleetLvl  = if ($HighUptime -eq 0 -and $TotalOk -gt 0) { "ok" } elseif ($HighUptime -gt 0) { "crit" } else { "neutral" }
        $KpiErrFleetLvl = if ($TotalFail -eq 0) { "ok" } else { "warn" }

        $HtmlFleetTable = ConvertTo-StyledTable -Data $FleetSummary -TableId "fleetTable" -RawHtmlColumns @("Relatorio")

        $FailedSection = ""
        if ($TotalFail -gt 0) {
            $FailedItems = $FailedHosts | ForEach-Object {
                [PSCustomObject]@{
                    HostAlvo = $_
                    Status   = (New-StatusBadge -Text "Inacessível / Erro WinRM" -Level "crit")
                    Detalhes = "Verifique o arquivo erros_coleta.log para diagnóstico detalhado."
                }
            }
            $HtmlFailedTable = ConvertTo-StyledTable -Data $FailedItems
            $FailedSection = "<div id='sec-failed' class='section'><h2>Hosts com Falha na Coleta Remota</h2>$HtmlFailedTable</div>"
        }

        $JsFleet = @"
<script>
    function filterFleet() {
        const input = document.getElementById('fleetSearch');
        const filter = input.value.toLowerCase();
        const table = document.getElementById('fleetTable');
        if (!table) return;
        const rows = table.getElementsByTagName('tr');
        let visible = 0;
        for (let i = 1; i < rows.length; i++) {
            const match = rows[i].textContent.toLowerCase().includes(filter);
            rows[i].style.display = match ? '' : 'none';
            if (match) visible++;
        }
        const counter = document.getElementById('fleetCount');
        if (counter) counter.textContent = 'Exibindo ' + visible + ' de ' + (rows.length - 1) + ' ativos';
    }
</script>
"@

        $MasterHtml = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Dashboard Geral de Inventário — Frota Windows</title>
    $SharedCss
</head>
<body>
    <div class="container">
        <div class="header">
            <div>
                <h1>Dashboard Consolidado de Inventário e Conformidade</h1>
                <p>Execução em: $CollectionDate | Ativos Inventariados: $TotalOk | Limite Uptime: $MaxUptimeDays d | Alerta Certs: $CertWarningDays d</p>
            </div>
        </div>

        <div class="kpi-grid">
            <a href="#sec-fleet" class="kpi-card kpi-ok">
                <div class="kpi-header"><span class="kpi-title">Ativos Coletados</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$TotalOk / $($UniqueTargets.Count)</div>
            </a>
            <a href="#sec-fleet" class="kpi-card kpi-$KpiBlFleetLvl">
                <div class="kpi-header"><span class="kpi-title">BitLocker Pendente</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$NoBitLocker ativo(s)</div>
            </a>
            <a href="#sec-fleet" class="kpi-card kpi-$KpiNhFleetLvl">
                <div class="kpi-header"><span class="kpi-title">Alertas Firewall/SMB/Cert</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$NetHardAlerts ativo(s)</div>
            </a>
            <a href="#sec-fleet" class="kpi-card kpi-$KpiUpFleetLvl">
                <div class="kpi-header"><span class="kpi-title">Uptime Crítico (&gt;$MaxUptimeDays d)</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$HighUptime ativo(s)</div>
            </a>
            <a href="#sec-failed" class="kpi-card kpi-$KpiErrFleetLvl">
                <div class="kpi-header"><span class="kpi-title">Falhas WinRM / Offline</span><span class="kpi-arrow">Ver &rarr;</span></div>
                <div class="kpi-value">$TotalFail ativo(s)</div>
            </a>
        </div>

        <div id="sec-fleet" class="section">
            <h2>Visão Executiva da Frota</h2>
            <div class="search-bar">
                <input type="text" id="fleetSearch" class="search-input" onkeyup="filterFleet()" placeholder="Filtrar por hostname, IP, SO ou status...">
                <span id="fleetCount" class="counter-text">Exibindo $($FleetSummary.Count) de $($FleetSummary.Count) ativos</span>
            </div>
            $HtmlFleetTable
        </div>

        $FailedSection

        <div class="footer">Gerado automaticamente via Get-InfraInventory.ps1 | Log de Erros: erros_coleta.log</div>
    </div>
    $JsFleet
</body>
</html>
"@

        $MasterReportFile = Join-Path -Path $OutputPath -ChildPath "Dashboard_Geral.html"
        $MasterHtml | Out-File -FilePath $MasterReportFile -Encoding UTF8
        Write-Host "[HTML] Dashboard Geral gerado em: $MasterReportFile" -ForegroundColor Green
    }

    # =========================================================================
    # EXPORTAÇÃO 2: FORMATO JSON (Individual + Consolidado da Frota)
    # =========================================================================
    if ("JSON" -in $Formats) {
        $FleetJsonObjects = New-Object System.Collections.Generic.List[object]

        foreach ($r in $SortedResults) {
            $CleanHostObj = [PSCustomObject]@{
                ColetadoEm       = $CollectionDate
                Hostname         = $r.Hostname
                KPIs             = [PSCustomObject]@{
                    Antivirus       = $r.KpiAvText
                    AntivirusStatus = $r.KpiAvLevel
                    BitLocker       = $r.KpiBlText
                    BitLockerStatus = $r.KpiBlLevel
                    HardeningRede   = $r.KpiNetHardText
                    HardeningStatus = $r.KpiNetHardLevel
                    UptimeDias      = $r.UptimeDays
                    UptimeStatus    = $r.UptimeLevel
                    AdminsLocaisQtd = $r.AdminCount
                    AdminsStatus    = $r.KpiAdminLevel
                    SoftwaresTotal  = $r.SoftwareCount
                }
                SistemaHardware  = @(ConvertTo-CleanObjects -Items $r.SystemInfo)
                Armazenamento    = @(ConvertTo-CleanObjects -Items $r.Disks)
                MonitoresEDID    = @(ConvertTo-CleanObjects -Items $r.Monitors)
                Rede             = @(ConvertTo-CleanObjects -Items $r.Network)
                AntivirusEDR     = @(ConvertTo-CleanObjects -Items $r.Antivirus)
                HardeningSistema = @(ConvertTo-CleanObjects -Items $r.HardeningItems)
                FirewallPerfis   = @(ConvertTo-CleanObjects -Items $r.FirewallProfiles)
                AuditoriaSMBv1   = @(ConvertTo-CleanObjects -Items $r.SmbAudit)
                Certificados     = @(ConvertTo-CleanObjects -Items $r.ExpiringCerts)
                AdminsLocais     = @(ConvertTo-CleanObjects -Items $r.LocalAdmins)
                HotFixes         = @(ConvertTo-CleanObjects -Items $r.Updates)
                Softwares        = @(ConvertTo-CleanObjects -Items $r.Software)
            }

            $HostJsonPath = Join-Path -Path $OutputPath -ChildPath "$($r.Hostname)_${FileTimestamp}.json"
            $CleanHostObj | ConvertTo-Json -Depth 6 | Out-File -FilePath $HostJsonPath -Encoding UTF8
            $FleetJsonObjects.Add($CleanHostObj)
        }

        $FleetJsonPayload = [PSCustomObject]@{
            DataExecucao   = $CollectionDate
            TotalAlvos     = $UniqueTargets.Count
            TotalColetados = $SortedResults.Count
            TotalFalhas    = $FailedHosts.Count
            HostsComFalha  = @($FailedHosts)
            Ativos         = $FleetJsonObjects
        }

        $FleetJsonPath = Join-Path -Path $OutputPath -ChildPath "Inventario_Frota_${FileTimestamp}.json"
        $FleetJsonPayload | ConvertTo-Json -Depth 6 | Out-File -FilePath $FleetJsonPath -Encoding UTF8
        Write-Host "[JSON] Base consolidada gerada em: $FleetJsonPath" -ForegroundColor Green
    }

    # =========================================================================
    # EXPORTAÇÃO 3: FORMATO CSV (Frota Plana + Inventário de Softwares)
    # =========================================================================
    if ("CSV" -in $Formats) {
        $CsvFleetRows    = New-Object System.Collections.Generic.List[object]
        $CsvSoftwareRows = New-Object System.Collections.Generic.List[object]

        foreach ($r in $SortedResults) {
            $disksSummary = ($r.Disks | ForEach-Object { "$($_.Modelo) ($($_.CapacidadeGB) GB - $($_.Barramento))" }) -join " | "
            $monsSummary  = ($r.Monitors | ForEach-Object { "$($_.Fabricante) $($_.Modelo) [SN:$($_.NumeroSerie)]" }) -join " | "
            $adminsList   = ($r.LocalAdmins | ForEach-Object { $_.Conta }) -join " | "
            $fwDisabled   = @($r.FirewallProfiles | Where-Object { $_.Estado -match "Desativado" } | ForEach-Object { $_.Perfil }) -join ", "
            $smbClean     = ($r.SmbAudit | Select-Object -First 1).Status
            $smbText      = Remove-HtmlTags -Text $smbClean

            $CsvFleetRows.Add([PSCustomObject]@{
                DataColeta         = $CollectionDate
                Hostname           = $r.Hostname
                Fabricante         = $r.Manufacturer
                Modelo             = $r.Model
                SerialBIOS         = $r.SerialBIOS
                SistemaOperacional = $r.OSCaption
                BuildSO            = $r.OSBuild
                Processador        = $r.CPUName
                MemoriaRAM_GB      = $r.TotalRamGB
                EnderecoIP         = $r.PrimaryIP
                MACAddress         = $r.PrimaryMAC
                UptimeDias         = $r.UptimeDays
                StatusUptime       = $r.UptimeLevel.ToUpper()
                Antivirus          = $r.KpiAvText
                BitLocker          = $r.KpiBlText
                ProtocoloSMBv1     = $smbText
                FirewallDesativado = if ($fwDisabled) { $fwDisabled } else { "Nenhum" }
                CertificadosAlerta = $r.ExpiringCerts.Count
                AdminsLocaisQtd    = $r.AdminCount
                AdminsLocaisLista  = $adminsList
                DiscosFisicos      = $disksSummary
                MonitoresEDID      = $monsSummary
                TotalSoftwares     = $r.SoftwareCount
            })

            foreach ($sw in $r.Software) {
                $CsvSoftwareRows.Add([PSCustomObject]@{
                    DataColeta = $CollectionDate
                    Hostname   = $r.Hostname
                    Aplicativo = $sw.Aplicativo
                    Versao     = $sw.Versao
                    Fabricante = $sw.Fabricante
                })
            }
        }

        $FleetCsvPath = Join-Path -Path $OutputPath -ChildPath "Inventario_Frota_${FileTimestamp}.csv"
        $SoftCsvPath  = Join-Path -Path $OutputPath -ChildPath "Softwares_Frota_${FileTimestamp}.csv"

        if ($CsvFleetRows.Count -gt 0) {
            $CsvFleetRows | Export-Csv -Path $FleetCsvPath -NoTypeInformation -Delimiter ";" -Encoding UTF8
            Write-Host "[CSV]  Planilha de ativos gerada em: $FleetCsvPath" -ForegroundColor Green
        }
        if ($CsvSoftwareRows.Count -gt 0) {
            $CsvSoftwareRows | Export-Csv -Path $SoftCsvPath -NoTypeInformation -Delimiter ";" -Encoding UTF8
            Write-Host "[CSV]  Catálogo de softwares gerado em: $SoftCsvPath" -ForegroundColor Green
        }
    }

    Write-Host "Execução finalizada! Sucesso: $($SortedResults.Count) | Falhas: $($FailedHosts.Count)" -ForegroundColor Cyan
}
