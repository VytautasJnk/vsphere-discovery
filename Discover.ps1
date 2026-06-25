#!/usr/bin/env pwsh
# vCenter inventory discovery -> JSON (one file per category). Read-only against
# vCenter (Get/Query/Retrieve only). Standalone: needs only PowerShell 7+ and
# network access to vCenter — VMware PowerCLI is installed automatically on first
# run. The Python twin (discover.py) produces the same JSON set; run either one.
#
# Prompts for vCenter / user / password (or via params / env: VC_FQDN, VC_USER,
# VC_PASS). Output lands in ./output/<vcenter-fqdn>/<run-start-UTC>/ next to this
# script (override with -Output). See README.md.

[CmdletBinding()]
param(
    [string]$VCenter = $env:VC_FQDN,
    [string]$User    = $env:VC_USER,
    [string]$Password= $env:VC_PASS,
    [string]$Env     = $env:DISCOVERY_ENV,
    [string]$Output  = (Join-Path $PSScriptRoot 'output'),
    [switch]$NoRaw
)

$ErrorActionPreference = "Stop"

# --- Ensure VMware PowerCLI is available (standalone self-bootstrap) -----------
# Mirrors the Python collector: on a host with only PowerShell, install PowerCLI
# from the PSGallery on first run (CurrentUser scope — no admin rights needed).
if (-not (Get-Command Connect-VIServer -ErrorAction SilentlyContinue)) {
    $mod = @('VCF.PowerCLI','VMware.PowerCLI') |
        Where-Object { Get-Module -ListAvailable -Name $_ } | Select-Object -First 1
    if (-not $mod) {
        Write-Host "[discover] VMware PowerCLI not found - installing from PSGallery (CurrentUser, a few minutes)..."
        try {
            if (-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue)) {
                Install-PackageProvider -Name NuGet -Scope CurrentUser -Force | Out-Null
            }
            if ((Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue).InstallationPolicy -ne 'Trusted') {
                Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
            }
            $mod = if (Find-Module VCF.PowerCLI -ErrorAction SilentlyContinue) { 'VCF.PowerCLI' } else { 'VMware.PowerCLI' }
            Install-Module -Name $mod -Scope CurrentUser -Force -AllowClobber
        } catch {
            throw "Could not install PowerCLI automatically ($_). Install it manually, then re-run:`n  Install-Module VMware.PowerCLI -Scope CurrentUser"
        }
    }
    Import-Module $mod
}

Set-PowerCLIConfiguration -InvalidCertificateAction Ignore -ParticipateInCeip $false -Confirm:$false -Scope Session | Out-Null

if (-not $VCenter)  { $VCenter  = Read-Host "vCenter FQDN" }
if (-not $User)     { $User     = Read-Host "Username" }
if (-not $Password) { $sec = Read-Host "Password" -AsSecureString
                      $Password = [Runtime.InteropServices.Marshal]::PtrToStringAuto(
                          [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)) }
# No "environment" prompt — output is auto-organized per vCenter FQDN.

function GB($b) { if ($b) { [math]::Round($b / 1GB, 2) } else { 0 } }
# Map PowerCLI HBA type enum → the lowercase tokens the Python twin emits
# (fc/fcoe/iscsi/sas/parallel/block/nvme), so the Storage Map protocol join matches.
$HbaTypeMap = @{ 'FibreChannel'='fc'; 'FibreChannelOverEthernet'='fcoe'; 'IScsi'='iscsi';
                 'SerialAttached'='sas'; 'ParallelScsi'='parallel'; 'Block'='block'; 'Nvme'='nvme' }
function HbaType($t) { $s = "$t"; if ($HbaTypeMap.ContainsKey($s)) { $HbaTypeMap[$s] } else { $s.ToLower() } }
# Datacenter name of any inventory object via a parent walk — works for vDS /
# portgroups, which can't be piped into Get-Datacenter in this PowerCLI version.
function DcOf($entity) {
    if (-not $entity) { return $null }
    $p = $entity.ExtensionData.Parent
    while ($p) {
        $pv = Get-View $p -ErrorAction SilentlyContinue
        if (-not $pv) { break }
        if ($pv -is [VMware.Vim.Datacenter]) { return $pv.Name }
        $p = $pv.Parent
    }
    return $null
}
function JsonSafe {
    param($Value, [int]$Depth = 12)
    if ($null -eq $Value) { return $null }
    if ($Value -is [string] -or $Value -is [bool] -or $Value -is [int] -or $Value -is [long] -or
        $Value -is [double] -or $Value -is [decimal] -or $Value -is [single]) { return $Value }
    if ($Value -is [datetime]) { return $Value.ToString('s') }
    if ($Depth -le 0) { return "$Value" }
    if ($Value -is [System.Collections.IDictionary]) {
        $o = [ordered]@{}; foreach ($k in $Value.Keys) { $o["$k"] = JsonSafe $Value[$k] ($Depth - 1) }; return $o
    }
    if ($Value -is [System.Collections.IEnumerable]) {
        return @(foreach ($i in $Value) { JsonSafe $i ($Depth - 1) })
    }
    $notes = @($Value.PSObject.Properties | Where-Object { $_.MemberType -eq 'NoteProperty' })
    if ($notes.Count -gt 0) {
        $o = [ordered]@{}; foreach ($p in $notes) { $o[$p.Name] = JsonSafe $p.Value ($Depth - 1) }; return $o
    }
    return "$Value"
}
function Dump($name, $data) {
    $path = Join-Path $OutDir $name
    $rows = @($data) | Where-Object { $null -ne $_ }
    if (@($rows).Count -eq 0) {
        '[]' | Set-Content -Path $path
    } else {
        $stamped = $rows | ForEach-Object {
            $o = [ordered]@{ source_vcenter = $VCenter }
            foreach ($p in ($_.PSObject.Properties | Where-Object { $_.MemberType -eq 'NoteProperty' })) {
                $o[$p.Name] = JsonSafe $p.Value
            }
            $o
        }
        $stamped | ConvertTo-Json -Depth 12 -AsArray | Set-Content -Path $path
    }
    "  {0,-24} {1}" -f $name, @($rows).Count | Write-Host
}
    "  {0,-24} {1}" -f $name, @($rows).Count | Write-Host
}

Write-Host "[discover] connecting to $VCenter as $User"
$vc = Connect-VIServer -Server $VCenter -User $User -Password $Password
# Output is auto-organized as <vcenter-fqdn>/<run-start-UTC>/ — the per-run
# timestamp folder makes every run immutable (never overwritten).
$RunStarted = (Get-Date).ToUniversalTime()
$RunTs = $RunStarted.ToString("yyyy-MM-ddTHH-mm-ssZ")
$subdir = if ($Env) { $Env } else { ($VCenter -replace '[^A-Za-z0-9._-]','_') }
$OutDir = Join-Path (Join-Path $Output $subdir) $RunTs
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
Write-Host "[discover] writing JSON into $OutDir"

try {
    # vcenter
    Dump "vcenter.json" ([pscustomobject]@{
        fqdn=$VCenter; version=$vc.Version; build=$vc.Build; api_type="VirtualCenter"
        instance_uuid=$vc.InstanceUuid; sso_domain=$null
        collected_at=$RunStarted.ToString("s") + "Z"
        collector="powercli"
    })

    # Registered solutions/extensions (VCF Operations, NSX, SRM/Live Recovery, …)
    $em = Get-View ExtensionManager
    Dump "vcenter_extensions.json" ($em.ExtensionList | ForEach-Object {
        [pscustomobject]@{
            key=$_.Key; label=$_.Description.Label; summary=$_.Description.Summary
            version=$_.Version; company=$_.Company
            last_heartbeat=$(if ($_.LastHeartbeatTime) { "$($_.LastHeartbeatTime)" } else { $null })
            server_url=$(if ($_.Server) { $_.Server[0].Url } else { $null }) } })

    $dcs = Get-Datacenter
    Dump "datacenters.json" ($dcs | ForEach-Object {
        [pscustomobject]@{ name=$_.Name; moref=$_.Id } })

    Dump "clusters.json" (Get-Cluster | ForEach-Object {
        $vmh = $_ | Get-VMHost; $cex=$_.ExtensionData.ConfigurationEx
        $das=$cex.DasConfig; $drs=$cex.DrsConfig; $dvs=$das.DefaultVmSettings; $ac=$das.AdmissionControlPolicy
        [pscustomobject]@{
            name=$_.Name; datacenter=($_ | Get-Datacenter).Name
            ha_enabled=$_.HAEnabled; ha_admission_control=$_.HAAdmissionControlEnabled
            ha_admission_policy=$(if($ac){($ac.GetType().Name -replace 'ClusterFailover','' -replace 'AdmissionControlPolicy','')}else{$null})
            ha_host_monitoring="$($das.HostMonitoring)"; ha_vm_monitoring="$($das.VmMonitoring)"
            ha_isolation_response="$($dvs.IsolationResponse)"; ha_restart_priority="$($dvs.RestartPriority)"
            drs_enabled=$_.DrsEnabled; drs_automation="$($_.DrsAutomationLevel)"
            drs_migration_threshold=$drs.VmotionRate
            evc_mode=$_.EVCMode; vsan_enabled=$_.VsanEnabled
            num_hosts=@($vmh).Count
            total_cpu_cores=(($vmh | Measure-Object NumCpu -Sum).Sum)
            total_cpu_ghz=[math]::Round((($vmh | Measure-Object CpuTotalMhz -Sum).Sum)/1000,1)
            total_memory_gb=[math]::Round((($vmh | Measure-Object MemoryTotalGB -Sum).Sum),2)
        } })

    Dump "hosts.json" (Get-VMHost | ForEach-Object {
        $h=$_; $v=$h.ExtensionData; $hw=$v.Hardware
        $net=$v.Config.Network
        # memory tiering split (hardware.MemoryTierInfo): DRAM + (NVMe/PMem) tier;
        # MemorySize is the tiered total. Surfacing the split exposes uneven tiering.
        $dram_gb=$null; $tier_gb=$null; $tiering=$null
        if ($hw.MemoryTierInfo) {
            $dram=($hw.MemoryTierInfo | Where-Object {"$($_.Type)".ToUpper() -eq 'DRAM'} | Measure-Object Size -Sum).Sum
            $tier=($hw.MemoryTierInfo | Where-Object {"$($_.Type)".ToUpper() -ne 'DRAM'} | Measure-Object Size -Sum).Sum
            $dram_gb=$(if($dram){GB $dram}else{$null}); $tier_gb=(GB $tier); $tiering=([bool]($tier -gt 0)) }
        $placeholders=@('','default string','none','to be filled by o.e.m.','system serial number')
        $st=$hw.SystemInfo.SerialNumber
        if (-not $st -or $placeholders -contains "$st".ToLower()) {
            foreach ($k in 'ServiceTag','SerialNumberTag','EnclosureSerialNumberTag') {
                $val=($hw.SystemInfo.OtherIdentifyingInfo | Where-Object { $_.IdentifierType.Key -eq $k } | Select-Object -First 1).IdentifierValue
                if ($val -and $placeholders -notcontains "$val".ToLower()) { $st=$val; break } } }
        [pscustomobject]@{
            name=$h.Name; fqdn=$h.Name
            datacenter=($h | Get-Datacenter).Name; cluster=($h | Get-Cluster).Name
            connection_state="$($h.ConnectionState)"; power_state="$($h.PowerState)"
            esxi_version=$h.Version; esxi_build=$h.Build
            vendor=$hw.SystemInfo.Vendor; model=$hw.SystemInfo.Model; serial=$st
            bios_version=$hw.BiosInfo.BiosVersion; bios_date=$(if($hw.BiosInfo.ReleaseDate){$hw.BiosInfo.ReleaseDate.ToString('s')}else{$null})
            bmc_ip=$v.Config.Ipmi.BmcIpAddress; bmc_mac=$v.Config.Ipmi.BmcMacAddress
            power_policy=$v.Config.PowerSystemInfo.CurrentPolicy.ShortName
            cpu_model=($hw.CpuPkg[0].Description).Trim()
            cpu_sockets=$hw.CpuInfo.NumCpuPackages; cpu_cores=$hw.CpuInfo.NumCpuCores
            cpu_threads=$hw.CpuInfo.NumCpuThreads
            cpu_mhz=[int]($hw.CpuInfo.Hz/1000000)
            memory_gb=(GB $hw.MemorySize)
            memory_dram_gb=$dram_gb; memory_tier_gb=$tier_gb; memory_tiering=$tiering
            num_pnics=@($net.Pnic).Count; num_hbas=@($v.Config.StorageDevice.HostBusAdapter).Count
            dns_servers=@($net.DnsConfig.Address); ntp_servers=@($v.Config.DateTimeInfo.NtpConfig.Server)
            domain=$net.DnsConfig.DomainName
            maintenance_mode=$v.Runtime.InMaintenanceMode
            uptime_hours=[math]::Round(($v.Summary.QuickStats.Uptime/3600),1)
        } })

    $dvpgNames=@{}; Get-VDPortgroup -ErrorAction SilentlyContinue | ForEach-Object { $dvpgNames[$_.Key]=$_.Name }
    $dvsByUuid=@{}; Get-VDSwitch -ErrorAction SilentlyContinue | ForEach-Object { $dvsByUuid[$_.ExtensionData.Uuid]=$_.ExtensionData }
    $pnics=@(); $vmks=@()
    foreach ($h in Get-VMHost) {
        $v=$h.ExtensionData; $net=$v.Config.Network
        $pci=@{}; foreach ($d in $v.Hardware.PciDevice) { $pci[$d.Id]=$d }   # bdf -> device
        foreach ($p in $net.Pnic) {
            $pd=$pci[$p.Pci]
            $pnics += [pscustomobject]@{
                host=$h.Name; device=$p.Device; driver=$p.Driver; mac=$p.Mac
                link_speed_mb=$(if($p.LinkSpeed){$p.LinkSpeed.SpeedMb}else{$null})
                link_up=[bool]$p.LinkSpeed; switch=$null; uplink=$null; vmnic_pci=$p.Pci
                pci_vendor=$(if($pd){"$($pd.VendorName)".Trim()}else{$null})
                pci_device=$(if($pd){"$($pd.DeviceName)".Trim()}else{$null}) } }
        # vmk service tags from VirtualNicManagerInfo
        $svc=@{}
        foreach ($nc in $v.Config.VirtualNicManagerInfo.NetConfig) {
            $keymap=@{}; foreach ($c in $nc.CandidateVnic){ $keymap[$c.Key]=$c.Device }
            foreach ($k in $nc.SelectedVnic){ if($keymap.ContainsKey($k)){
                if(-not $svc[$keymap[$k]]){$svc[$keymap[$k]]=@()}; $svc[$keymap[$k]]+=$nc.NicType } } }
        foreach ($vnic in $net.Vnic) {
            $s = if($svc[$vnic.Device]){$svc[$vnic.Device]}else{@()}
            $ip=$vnic.Spec.Ip
            $pg=$vnic.Portgroup
            if (-not $pg -and $vnic.Spec.DistributedVirtualPort) {
                $dvp=$vnic.Spec.DistributedVirtualPort
                $k=$dvp.PortgroupKey
                # NSX system-owned vmk: bound by PortKey, no PortgroupKey → resolve the port.
                # (Guard hashtable lookups: PowerShell throws on a $null index key.)
                if (-not $k -and $dvp.PortKey -and $dvp.SwitchUuid -and $dvsByUuid.ContainsKey($dvp.SwitchUuid)) {
                    try {
                        $crit=New-Object VMware.Vim.DistributedVirtualSwitchPortCriteria
                        $crit.PortKey=@($dvp.PortKey)
                        $ports=$dvsByUuid[$dvp.SwitchUuid].FetchDVPorts($crit)
                        if ($ports){ $k=$ports[0].PortgroupKey } } catch {} }
                $pg=$(if($k -and $dvpgNames.ContainsKey($k)){$dvpgNames[$k]}else{$k}) }
            $vmks += [pscustomobject]@{
                host=$h.Name; device=$vnic.Device; portgroup=$pg
                netstack=$vnic.Spec.NetStackInstanceKey
                system_owned=[bool]$vnic.Spec.SystemOwned
                ip=$ip.IpAddress; netmask=$ip.SubnetMask; mac=$vnic.Spec.Mac; mtu=$vnic.Spec.Mtu
                dhcp=$ip.Dhcp
                service_management=($s -contains "management"); service_vmotion=($s -contains "vmotion")
                service_provisioning=($s -contains "vSphereProvisioning")
                service_fault_tolerance=($s -contains "faultToleranceLogging")
                service_vsan=($s -contains "vsan"); service_vsan_witness=($s -contains "vsanWitness")
                service_replication=($s -contains "vSphereReplication")
                service_replication_nfc=($s -contains "vSphereReplicationNFC")
                service_backup_nfc=($s -contains "vSphereBackupNFC")
                service_nvme_tcp=($s -contains "nvmeTcp"); service_nvme_rdma=($s -contains "nvmeRdma")
                service_ptp=($s -contains "ptp") } }
    }
    Dump "host_pnics.json" $pnics
    Dump "host_vmks.json" $vmks

    # Per-host TCP/IP stacks (gateway/DNS/routing per stack)
    $netstacks=@()
    foreach ($h in Get-VMHost) {
        foreach ($ns in $h.ExtensionData.Config.Network.NetStackInstance) {
            $rc=$ns.IpRouteConfig; $dc=$ns.DnsConfig
            $netstacks += [pscustomobject]@{
                host=$h.Name; key=$ns.Key; name=$ns.Name
                default_gateway=$rc.DefaultGateway; ipv6_gateway=$rc.IpV6DefaultGateway
                dns_servers=@($dc.Address); search_domains=@($dc.SearchDomain)
                congestion_algorithm=$ns.CongestionControlAlgorithm
                max_connections=$ns.RequestedMaxNumberOfConnections
                ipv6_enabled=$ns.IpV6Enabled } } }
    Dump "host_netstacks.json" $netstacks

    # Every advanced (VMkernel) setting per host — raw key/value + default.
    $advopts=@()
    foreach ($h in Get-VMHost) {
        $defs=@{}; $vals=$h.ExtensionData.Config.Option
        try { $av=Get-View $h.ExtensionData.ConfigManager.AdvancedOption -ErrorAction SilentlyContinue
              foreach ($od in $av.SupportedOption) { $defs[$od.Key]=$od.OptionType.DefaultValue }
              # QueryOptions returns the full live set incl. module opts (Mem.TierNvmePct)
              $q=$av.QueryOptions($null); if ($q) { $vals=$q } } catch {}
        foreach ($ov in $vals) {
            $d=$defs[$ov.Key]
            $advopts += [pscustomobject]@{
                host=$h.Name; key=$ov.Key; value="$($ov.Value)"
                default=$(if($null -ne $d){"$d"}else{$null})
                is_default=$(if($null -ne $d){[bool]("$($ov.Value)" -eq "$d")}else{$null}) } } }
    Dump "host_advanced_options.json" $advopts

    # Installed VIBs / software packages per host (incl. driver VIB versions).
    $sw=@()
    foreach ($h in Get-VMHost) {
        try {
            $icm=Get-View $h.ExtensionData.ConfigManager.ImageConfigManager -ErrorAction SilentlyContinue
            foreach ($p in $icm.FetchSoftwarePackages()) {
                $sw += [pscustomobject]@{
                    host=$h.Name; name=$p.Name; version=$p.Version; vendor=$p.Vendor
                    type=$p.Type; acceptance_level=$p.AcceptanceLevel
                    creation_date=$(if($p.CreationDate){$p.CreationDate.ToString('s')}else{$null})
                    summary=$p.Summary } } } catch {} }
    Dump "host_software.json" $sw

    $vdsMtu=@{}
    Dump "vdswitches.json" (Get-VDSwitch | ForEach-Object {
        $vdsMtu[$_.Name]=$_.Mtu; $cfg=$_.ExtensionData.Config
        [pscustomobject]@{
            name=$_.Name; datacenter=(DcOf $_); version=$_.Version
            mtu=$_.Mtu; num_uplinks=$_.NumUplinkPorts; num_ports=$_.NumPorts
            num_hosts=@($_ | Get-VMHost).Count
            hosts=@(($_ | Get-VMHost).Name); uplink_names=@($cfg.UplinkPortPolicy.UplinkPortName)
            nioc_enabled=$cfg.NetworkResourceManagementEnabled
            nioc_version=$cfg.NetworkResourceControlVersion
            discovery_protocol="$($_.LinkDiscoveryProtocol)"
            discovery_operation="$($_.LinkDiscoveryProtocolOperation)"
            lacp_api_version=$cfg.LacpApiVersion } })

    $pgs = Get-VDPortgroup | Where-Object { -not $_.IsUplink } | ForEach-Object {
        $t = $_ | Get-VDUplinkTeamingPolicy -ErrorAction SilentlyContinue
        $s = $_ | Get-VDSecurityPolicy -ErrorAction SilentlyContinue
        [pscustomobject]@{
            name=$_.Name; kind="dvs"; switch=$_.VDSwitch.Name
            datacenter=(DcOf $_.VDSwitch)
            vlan="$($_.VlanConfiguration.VlanId)"; vlan_type="$($_.VlanConfiguration.VlanType)"
            mtu=$vdsMtu[$_.VDSwitch.Name]; port_binding="$($_.PortBinding)"; num_ports=$_.NumPorts
            load_balancing=$(if($t){"$($t.LoadBalancingPolicy)"}else{$null})
            failover_detection=$(if($t){"$($t.FailoverDetectionPolicy)"}else{$null})
            notify_switches=$(if($t){$t.NotifySwitches}else{$null})
            failback=$(if($t){$t.EnableFailback}else{$null})
            active_uplinks=$(if($t){@($t.ActiveUplinkPort)}else{$null})
            standby_uplinks=$(if($t){@($t.StandbyUplinkPort)}else{$null})
            promiscuous=$(if($s){$s.AllowPromiscuous}else{$null})
            forged_transmits=$(if($s){$s.ForgedTransmits}else{$null})
            mac_changes=$(if($s){$s.MacChanges}else{$null}) }
    }
    $pgs += Get-VirtualPortGroup -Standard -ErrorAction SilentlyContinue | ForEach-Object {
        $vs = $_.VirtualSwitch
        $t = $_ | Get-NicTeamingPolicy -ErrorAction SilentlyContinue
        $s = $_ | Get-SecurityPolicy -ErrorAction SilentlyContinue
        [pscustomobject]@{
            name=$_.Name; kind="standard"; switch=$_.VirtualSwitchName
            datacenter=$null; vlan="$($_.VLanId)"; vlan_type="vlan"; mtu=$vs.Mtu
            port_binding=$null; num_ports=$null
            load_balancing=$(if($t){"$($t.LoadBalancingPolicy)"}else{$null})
            failover_detection=$(if($t){"$($t.NetworkFailoverDetectionPolicy)"}else{$null})
            notify_switches=$(if($t){$t.NotifySwitches}else{$null})
            failback=$(if($t){$t.FailbackEnabled}else{$null})
            active_uplinks=$(if($t){@($t.ActiveNic)}else{$null})
            standby_uplinks=$(if($t){@($t.StandbyNic)}else{$null})
            promiscuous=$(if($s){$s.AllowPromiscuous}else{$null})
            forged_transmits=$(if($s){$s.ForgedTransmits}else{$null})
            mac_changes=$(if($s){$s.MacChanges}else{$null}) }
    }
    Dump "portgroups.json" $pgs

    # Standard vSwitches
    Dump "host_vswitches.json" (Get-VMHost | ForEach-Object {
        $h=$_; Get-VirtualSwitch -VMHost $h -Standard -ErrorAction SilentlyContinue | ForEach-Object {
            $t=$_ | Get-NicTeamingPolicy -ErrorAction SilentlyContinue
            $s=$_ | Get-SecurityPolicy -ErrorAction SilentlyContinue
            [pscustomobject]@{
                host=$h.Name; name=$_.Name; mtu=$_.Mtu; num_ports=$_.NumPorts
                uplinks=@($_.Nic)
                load_balancing=$(if($t){"$($t.LoadBalancingPolicy)"}else{$null})
                failover_detection=$(if($t){"$($t.NetworkFailoverDetectionPolicy)"}else{$null})
                notify_switches=$(if($t){$t.NotifySwitches}else{$null})
                failback=$(if($t){$t.FailbackEnabled}else{$null})
                promiscuous=$(if($s){$s.AllowPromiscuous}else{$null})
                forged_transmits=$(if($s){$s.ForgedTransmits}else{$null})
                mac_changes=$(if($s){$s.MacChanges}else{$null}) } } })

    Dump "datastores.json" (Get-Datastore | ForEach-Object {
        $used=$_.CapacityGB - $_.FreeSpaceGB; $info=$_.ExtensionData.Info
        $vmfsVer=$null; $numExt=$null
        $nfsServer=$null;$nfsPath=$null;$nfsVer=$null;$nfsSec=$null;$nfsConn=$null
        if ($info -is [VMware.Vim.VmfsDatastoreInfo]) { $vmfsVer=$info.Vmfs.Version; $numExt=@($info.Vmfs.Extent).Count }
        elseif ($info -is [VMware.Vim.NasDatastoreInfo]) {
            $nas=$info.Nas; $nfsServer=$nas.RemoteHost; $nfsPath=$nas.RemotePath
            $nfsVer=$nas.Type; $nfsSec=$nas.SecurityType }  # nConnect not exposed -> leave null
        [pscustomobject]@{
            name=$_.Name; type=$_.Type; vmfs_version=$vmfsVer; num_extents=$numExt
            nfs_server=$nfsServer; nfs_path=$nfsPath; nfs_version=$nfsVer
            nfs_security=$nfsSec; nfs_connections=$nfsConn
            capacity_gb=[math]::Round($_.CapacityGB,2); free_gb=[math]::Round($_.FreeSpaceGB,2)
            used_pct=$(if($_.CapacityGB){[math]::Round(100*$used/$_.CapacityGB,1)}else{$null})
            accessible=$_.ExtensionData.Summary.Accessible
            backing=$_.ExtensionData.Summary.Url
            num_vms=@($_ | Get-VM).Count; num_hosts=@($_ | Get-VMHost).Count
            cluster=$null; datastore_cluster=$(if($_.ParentFolderId -like "StoragePod*"){($_ | Get-DatastoreCluster).Name}else{$null}) } })

    # device canonical name -> datastore name (VMFS extents), for cross-linking
    $devDs=@{}
    foreach ($ds in (Get-Datastore -ErrorAction SilentlyContinue)) {
        $i=$ds.ExtensionData.Info
        if ($i -is [VMware.Vim.VmfsDatastoreInfo]) { foreach ($e in $i.Vmfs.Extent) { $devDs[$e.DiskName]=$ds.Name } } }
    # Storage adapters (FC/iSCSI/NVMe/SAS), iSCSI targets, devices/LUNs, paths, vSAN
    $hbas=@(); $iscsiTargets=@(); $stdev=@(); $stpaths=@(); $vsanDg=@()
    foreach ($h in Get-VMHost) {
        $iscsiMgr=$null
        try { if ($h.ExtensionData.ConfigManager.IscsiManager) { $iscsiMgr=Get-View $h.ExtensionData.ConfigManager.IscsiManager -ErrorAction SilentlyContinue } } catch {}
        $pci=@{}; foreach ($d in $h.ExtensionData.Hardware.PciDevice) { $pci[$d.Id]=$d }
        foreach ($hba in (Get-VMHostHba -VMHost $h -ErrorAction SilentlyContinue)) {
            $bvmk=$null
            if ($hba.Type -eq "IScsi" -and $iscsiMgr) {
                try { $bv=$iscsiMgr.QueryBoundVnics($hba.Device); if ($bv) { $bvmk=($bv | ForEach-Object { $_.VnicDevice }) -join ',' } } catch {} }
            $hpci=$pci[$hba.ExtensionData.Pci]
            $hbas += [pscustomobject]@{
                host=$h.Name; device=$hba.Device; type=(HbaType $hba.Type); model=$hba.Model
                driver=$hba.Driver
                pci=$(if($hba.ExtensionData.Pci){$hba.ExtensionData.Pci}else{$null})
                pci_vendor=$(if($hpci){"$($hpci.VendorName)".Trim()}else{$null})
                pci_device=$(if($hpci){"$($hpci.DeviceName)".Trim()}else{$null})
                status="$($hba.Status)"; iqn=$hba.IScsiName
                wwnn=$(if ($hba.NodeWorldWideName) { '{0:x}' -f $hba.NodeWorldWideName } else { $null })
                wwpn=$(if ($hba.PortWorldWideName) { '{0:x}' -f $hba.PortWorldWideName } else { $null })
                link_speed_gb=$hba.Speed; transport=(HbaType $hba.Type); bound_vmk=$bvmk }
            if ($hba.Type -eq "IScsi") {
                $aauth=$hba.ExtensionData.AuthenticationProperties
                foreach ($t in (Get-IScsiHbaTarget -IScsiHba $hba -ErrorAction SilentlyContinue)) {
                    $au=$t.ExtensionData.AuthenticationProperties; if(-not $au){$au=$aauth}
                    $iscsiTargets += [pscustomobject]@{
                        host=$h.Name; adapter=$hba.Device; target_iqn=$t.IScsiName
                        address=$t.Address; port=$t.Port; discovery="$($t.Type)".ToLower()
                        chap=$(if($au){$au.ChapAuthEnabled}else{$null})
                        chap_method=$(if($au){"$($au.ChapAuthenticationType)"}else{$null})
                        chap_name=$(if($au){$au.ChapName}else{$null})
                        mutual_chap=$(if($au){"$($au.MutualChapAuthenticationType)"}else{$null}) } } }
        }
        foreach ($lun in (Get-ScsiLun -VmHost $h -LunType disk -ErrorAction SilentlyContinue)) {
            $paths = @(Get-ScsiLunPath -ScsiLun $lun -ErrorAction SilentlyContinue)
            $stdev += [pscustomobject]@{
                host=$h.Name; device=$lun.CanonicalName; display_name=$lun.Name
                vendor=$lun.Vendor; model=$lun.Model; size_gb=[math]::Round($lun.CapacityGB,2)
                device_type="$($lun.LunType)"; transport=$null; ssd=$lun.IsSsd
                datastore=$devDs[$lun.CanonicalName]
                multipath_policy="$($lun.MultipathPolicy)"; satp=$null; num_paths=$paths.Count
                queue_depth=$null }
            foreach ($p in $paths) {
                # path name is "<vmhba>:C#:T#:L#" → first segment is the adapter,
                # so storage_paths joins host_hbas (parity with the Python collector).
                $padapter=$null; if ($p.Name -match '^(vmhba\d+)') { $padapter=$Matches[1] }
                $stpaths += [pscustomobject]@{
                    host=$h.Name; device=$lun.CanonicalName; path=$p.Name; adapter=$padapter
                    state="$($p.State)"; working=$p.Preferred; transport=$null
                    policy="$($lun.MultipathPolicy)" } } }
        foreach ($dg in (Get-VsanDiskGroup -VMHost $h -ErrorAction SilentlyContinue)) {
            foreach ($d in (Get-VsanDisk -VsanDiskGroup $dg -ErrorAction SilentlyContinue)) {
                $vsanDg += [pscustomobject]@{
                    host=$h.Name; cluster=($h | Get-Cluster -ErrorAction SilentlyContinue).Name
                    disk_group=$dg.Uuid; role=$(if ($d.IsCacheDisk) {"cache"} else {"capacity"})
                    device=$d.CanonicalName; size_gb=$null; ssd=$d.IsSsd } } }
    }
    Dump "host_hbas.json" $hbas
    Dump "storage_devices.json" $stdev
    Dump "storage_paths.json" $stpaths
    Dump "iscsi_targets.json" $iscsiTargets
    Dump "vsan_diskgroups.json" $vsanDg

    Dump "resourcepools.json" (Get-ResourcePool | Where-Object {$_.Name -ne "Resources"} | ForEach-Object {
        [pscustomobject]@{
            name=$_.Name; path=$null; cluster=($_ | Get-Cluster -ErrorAction SilentlyContinue).Name
            cpu_shares=$_.CpuSharesLevel; cpu_reservation_mhz=$_.CpuReservationMHz
            cpu_limit_mhz=$_.CpuLimitMHz; cpu_expandable=$_.CpuExpandableReservation
            mem_shares=$_.MemSharesLevel; mem_reservation_mb=$_.MemReservationMB
            mem_limit_mb=$_.MemLimitMB; mem_expandable=$_.MemExpandableReservation } })

    Dump "folders.json" (Get-Folder | ForEach-Object {
        [pscustomobject]@{ name=$_.Name; path=$null; type="$($_.Type)"; parent=$_.Parent.Name } })

    # DRS groups + affinity/anti-affinity rules
    $drsGroups=@(); $drsRules=@()
    foreach ($cl in Get-Cluster) {
        foreach ($g in (Get-DrsClusterGroup -Cluster $cl -ErrorAction SilentlyContinue)) {
            $drsGroups += [pscustomobject]@{
                cluster=$cl.Name; name=$g.Name
                type=$(if ($g.GroupType -eq "VMGroup") {"vm"} else {"host"})
                members=@($g.Member | ForEach-Object { $_.Name }) } }
        foreach ($r in (Get-DrsRule -Cluster $cl -ErrorAction SilentlyContinue)) {
            $drsRules += [pscustomobject]@{
                cluster=$cl.Name; name=$r.Name
                type=$(if ($r.KeepTogether) {"vm_affinity"} else {"vm_anti_affinity"})
                enabled=$r.Enabled; mandatory=$null
                vms=@($r.VMIds | ForEach-Object { (Get-VM -Id $_ -ErrorAction SilentlyContinue).Name })
                vm_group=$null; host_group=$null
                affinity=$(if ($r.KeepTogether) {"affinity"} else {"anti_affinity"}) } }
        foreach ($r in (Get-DrsVMHostRule -Cluster $cl -ErrorAction SilentlyContinue)) {
            $drsRules += [pscustomobject]@{
                cluster=$cl.Name; name=$r.Name; type="vm_host"; enabled=$r.Enabled
                mandatory=("$($r.Type)" -like "Must*"); vms=$null
                vm_group=$r.VMGroup; host_group=$r.VMHostGroup; affinity="$($r.Type)" } }
    }
    Dump "drs_groups.json" $drsGroups
    Dump "drs_rules.json" $drsRules

    $disks=@(); $nics=@(); $snaps=@()
    $vms = Get-VM | ForEach-Object {
        $vm=$_; $v=$vm.ExtensionData
        foreach ($d in (Get-HardDisk -VM $vm)) {
            $prov = switch ("$($d.StorageFormat)") {
                "Thin" {"thin"} "Thick" {"thick_lazy"} "EagerZeroedThick" {"thick_eager"} default {"unknown"} }
            $disks += [pscustomobject]@{
                vm=$vm.Name; label=$d.Name; size_gb=[math]::Round($d.CapacityGB,2)
                datastore=($d.Filename -replace '^\[(.+?)\].*','$1'); provisioning=$prov
                disk_mode=$d.Persistence; sharing="$($d.ExtensionData.Backing.Sharing)"
                controller=$null; unit_number=$null; vmdk_path=$d.Filename } }
        $vmSnaps = @(Get-Snapshot -VM $vm -ErrorAction SilentlyContinue)
        foreach ($snap in $vmSnaps) {
            $snaps += [pscustomobject]@{
                vm=$vm.Name; name=$snap.Name; description=$snap.Description
                created=$(if ($snap.Created) { $snap.Created.ToString('s') } else { $null })
                state="$($snap.PowerState)"; is_current=$snap.IsCurrent; quiesced=$snap.Quiesced
                size_gb=[math]::Round($snap.SizeGB,2); snapshot_id="$($snap.Id)" } }
        foreach ($n in (Get-NetworkAdapter -VM $vm)) {
            $nics += [pscustomobject]@{
                vm=$vm.Name; label=$n.Name; adapter_type="$($n.Type)"; mac=$n.MacAddress
                portgroup=$n.NetworkName; vlan=$null; switch=$null
                connected=$n.ConnectionState.Connected; start_connected=$n.ConnectionState.StartConnected
                ip_addresses=@($vm.Guest.Nics | Where-Object {$_.MacAddress -eq $n.MacAddress} | ForEach-Object {$_.IPAddress}) } }
        # OVA/vApp product identity — non-name signal for "is this an appliance".
        $appl = $null
        if ($v.Config.VAppConfig -and $v.Config.VAppConfig.Product) { $appl = $v.Config.VAppConfig.Product[0] }
        [pscustomobject]@{
            name=$vm.Name; uuid=$v.Config.Uuid; power_state="$($vm.PowerState)"
            guest_os=$v.Config.GuestId; guest_os_full=$v.Config.GuestFullName
            vcpu=$vm.NumCpu; cores_per_socket=$vm.CoresPerSocket; memory_gb=$vm.MemoryGB
            host=$vm.VMHost.Name; cluster=($vm | Get-Cluster -ErrorAction SilentlyContinue).Name
            folder=$vm.Folder.Name; resource_pool=$vm.ResourcePool.Name
            datastores=@(($vm | Get-Datastore -ErrorAction SilentlyContinue).Name)
            num_disks=@(Get-HardDisk -VM $vm).Count; num_nics=@(Get-NetworkAdapter -VM $vm).Count
            num_snapshots=$vmSnaps.Count
            provisioned_gb=[math]::Round(($vm.ProvisionedSpaceGB),2); used_gb=[math]::Round(($vm.UsedSpaceGB),2)
            vmx_version=$vm.HardwareVersion; tools_status="$($v.Guest.ToolsStatus)"
            tools_running_status="$($v.Guest.ToolsRunningStatus)"
            tools_version=$v.Guest.ToolsVersion
            tools_version_status="$($v.Guest.ToolsVersionStatus2)"
            tools_install_type="$($v.Guest.ToolsInstallType)"
            ip_address=$vm.Guest.IPAddress[0]; dns_name=$vm.Guest.HostName
            all_ip_addresses=@($vm.Guest.IPAddress)
            appliance_product=$(if($appl){$appl.Name}else{$null})
            appliance_vendor=$(if($appl){$appl.Vendor}else{$null})
            appliance_version=$(if($appl){if($appl.FullVersion){$appl.FullVersion}else{$appl.Version}}else{$null})
            annotation=$vm.Notes }
    }
    Dump "vms.json" $vms
    Dump "vm_disks.json" $disks
    Dump "vm_nics.json" $nics
    Dump "vm_snapshots.json" $snaps

    # Infrastructure view — appliances by their vApp/OVA product identity (NOT VM
    # names). Role = the product's own name; connected vCenter always included.
    $vvf = @([pscustomobject]@{
        component=$VCenter; role="vCenter Server"; fqdn=$VCenter; ip=$null; version=$vc.Version
        vcpu=$null; memory_gb=$null; disk_gb=$null; cluster=$null; datastore=$null
        portgroup=$null; vlan=$null; source="connected vCenter"; notes="build $($vc.Build)" })
    foreach ($vm in $vms) {
        if (-not $vm.appliance_product) { continue }
        $vvf += [pscustomobject]@{
            component=$vm.name; role=$vm.appliance_product; fqdn=$vm.dns_name; ip=$vm.ip_address
            version=$vm.appliance_version; vcpu=$vm.vcpu; memory_gb=$vm.memory_gb
            disk_gb=$vm.provisioned_gb; cluster=$vm.cluster
            datastore=$null; portgroup=$null; vlan=$null; source="vApp product"; notes=$vm.appliance_vendor }
    }
    Dump "vvf_components.json" $vvf

    # Focused raw extracts for subsystems that can't always be exercised here —
    # NVMe-over-TCP (storageDevice.NvmeTopology) and vSAN (host + cluster config).
    if (-not $NoRaw) {
        $rawdir = Join-Path $OutDir "raw"; New-Item -ItemType Directory -Force -Path $rawdir | Out-Null
        $hs=@(); $hv=@()
        foreach ($h in Get-VMHost) {
            $v=$h.ExtensionData
            $hs += [pscustomobject]@{ source_vcenter=$VCenter; host=$h.Name; storage_device=$v.Config.StorageDevice }
            $vsanCfg=$null
            try { $vss=Get-View $v.ConfigManager.VsanSystem -ErrorAction SilentlyContinue; if ($vss) { $vsanCfg=$vss.Config } } catch {}
            $hv += [pscustomobject]@{ source_vcenter=$VCenter; host=$h.Name
                vsan_host_config=$v.Config.VsanHostConfig; vsan_system_config=$vsanCfg } }
        ($hs | ConvertTo-Json -Depth 12) | Set-Content -Path (Join-Path $rawdir "host_storage.json")
        ($hv | ConvertTo-Json -Depth 12) | Set-Content -Path (Join-Path $rawdir "host_vsan.json")
        $cv=@(); $climg=@()
        foreach ($cl in Get-Cluster) {
            $cv += [pscustomobject]@{ source_vcenter=$VCenter; cluster=$cl.Name
                vsan_config=$cl.ExtensionData.ConfigurationEx.VsanConfigInfo }
            $climg += [pscustomobject]@{ source_vcenter=$VCenter; cluster=$cl.Name
                desired_software_spec=$cl.ExtensionData.ConfigurationEx.DesiredSoftwareSpec } }
        ($cv | ConvertTo-Json -Depth 12) | Set-Content -Path (Join-Path $rawdir "cluster_vsan.json")
        $(if(@($climg).Count){@($climg)|ConvertTo-Json -Depth 12}else{'[]'}) | Set-Content -Path (Join-Path $rawdir "cluster_image.json")
        # Full PCIe address→device map + the passthrough list (capable/enabled/active).
        $pcimap=@()
        foreach ($h in Get-VMHost) {
            $v=$h.ExtensionData
            $pcimap += [pscustomobject]@{ source_vcenter=$VCenter; host=$h.Name
                pci_devices=$v.Hardware.PciDevice; pci_passthru=$v.Config.PciPassthruInfo } }
        ($pcimap | ConvertTo-Json -Depth 8) | Set-Content -Path (Join-Path $rawdir "host_pci.json")
        # esxcli-only firmware/connectivity the standard API doesn't expose:
        # per-pNIC driver+firmware version, and the BMC (iDRAC/iLO) details.
        $nicfw=@(); $bmc=@()
        foreach ($h in Get-VMHost) {
            try { $e=Get-EsxCli -VMHost $h -V2
                foreach ($p in $h.ExtensionData.Config.Network.Pnic) {
                    try { $g=$e.network.nic.get.Invoke(@{nicname=$p.Device})
                        $nicfw += [pscustomobject]@{ source_vcenter=$VCenter; host=$h.Name; nic=$p.Device
                            driver=$g.DriverInfo.Driver; driver_version=$g.DriverInfo.Version
                            firmware_version=$g.DriverInfo.FirmwareVersion } } catch {} }
                try { $b=$e.hardware.ipmi.bmc.get.Invoke()
                    $bmc += [pscustomobject]@{ source_vcenter=$VCenter; host=$h.Name
                        bmc_ipv4=$b.IPv4Address; bmc_mac=$b.MACAddress; firmware=$b.BMCFirmwareVersion } } catch {} }
            catch {} }
        $(if(@($nicfw).Count){@($nicfw)|ConvertTo-Json -Depth 6}else{'[]'}) | Set-Content -Path (Join-Path $rawdir "host_nic_firmware.json")
        $(if(@($bmc).Count){@($bmc)|ConvertTo-Json -Depth 6}else{'[]'}) | Set-Content -Path (Join-Path $rawdir "host_bmc.json")
        Write-Host "  raw/host_storage.json $($hs.Count); raw/host_vsan.json $($hv.Count); raw/cluster_vsan.json $($cv.Count); raw/host_nic_firmware.json $($nicfw.Count); raw/host_bmc.json $($bmc.Count)"
    }
    Write-Host "[discover] done"
}
finally {
    Disconnect-VIServer -Server $vc -Confirm:$false | Out-Null
}
