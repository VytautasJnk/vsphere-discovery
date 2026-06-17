#!/usr/bin/env python3
"""vCenter inventory discovery → JSON (one file per category).

Prompts for vCenter FQDN / user / password (or via flags/env), connects with
pyvmomi, and writes one JSON file per category into
output/<vcenter-fqdn>/<run-start-UTC>/. Read-only against vCenter — only
Retrieve* / Query* calls.

Standalone: needs only Python 3.8+ and network access to vCenter — pyvmomi is
installed automatically on first run. The PowerShell twin (Discover.ps1)
produces the same JSON set; run either one. See README.md.

Env fallbacks: VC_FQDN, VC_USER, VC_PASS, DISCOVERY_ENV.
"""
import argparse
import getpass
import json
import os
import re
import ssl
import subprocess
import sys
from datetime import datetime, timezone


def ensure(pkg, module):
    """Import `module`, transparently `pip install`-ing `pkg` if missing.

    Makes the script portable: `python3 discover.py` runs on any host with only
    Python — it bootstraps its own dependency on first use. (Inside the container
    the package is already present, so this is a no-op.)"""
    try:
        __import__(module)
        return
    except ImportError:
        pass
    print(f"[discover] {module} not installed — installing {pkg} …", file=sys.stderr)
    base = [sys.executable, "-m", "pip", "install", "-q", "--disable-pip-version-check"]
    for extra in ([], ["--user"]):                 # plain env first, then --user
        if subprocess.call(base + extra + [pkg]) != 0:
            continue
        import importlib
        import site
        us = site.getusersitepackages()
        if us and us not in sys.path:
            sys.path.append(us)
        importlib.invalidate_caches()
        try:
            __import__(module)
            return
        except ImportError:
            continue
    raise SystemExit(f"[discover] could not install {pkg}; run:  pip install {pkg}")


ensure("pyvmomi", "pyVmomi")

from pyVim.connect import SmartConnect, Disconnect  # noqa: E402
from pyVmomi import vim  # noqa: E402


# ── helpers ──────────────────────────────────────────────────────────────
GB = 1024 ** 3
MB = 1024 ** 2


def gb(b, dp=2):
    return round(b / GB, dp) if b else 0.0


def _mem_tiers(hw):
    """(dram_gb, tier_gb, tiering_on) from hardware.memoryTierInfo.

    ESX memory tiering presents DRAM + a (NVMe/PMem) tier; hardware.memorySize is
    the *tiered total*. Surfacing the split makes an uneven tiering config obvious
    (a host with only a DRAM tier is not tiered, even if its peers are)."""
    tiers = getattr(hw, "memoryTierInfo", None) if hw else None
    if not tiers:
        return None, None, None
    dram = sum(t.size for t in tiers if (t.type or "").upper() == "DRAM")
    tier = sum(t.size for t in tiers if (t.type or "").upper() != "DRAM")
    return (gb(dram) if dram else None), gb(tier), tier > 0


_VIEW_CACHE = {}


def view(content, vimtype):
    """All managed objects of a type. Cached per run — every collector that
    enumerates the same type (HostSystem is hit ~14×) reuses one server query."""
    if vimtype not in _VIEW_CACHE:
        v = content.viewManager.CreateContainerView(content.rootFolder, [vimtype], True)
        try:
            _VIEW_CACHE[vimtype] = list(v.view)
        finally:
            v.Destroy()
    return _VIEW_CACHE[vimtype]


def g(obj, *path, default=None):
    """Safely walk an attribute path: g(h, 'config', 'network', 'dnsConfig').
    Returns `default` if any step is None/missing — replaces fragile
    `x.y.z if x and x.y else None` chains and guards intermediate Nones."""
    for name in path:
        if obj is None:
            return default
        obj = getattr(obj, name, None)
    return default if obj is None else obj


def name_of(mo):
    return mo.name if mo else None


def parent_dc(mo):
    """Walk up to the owning Datacenter."""
    p = getattr(mo, "parent", None)
    while p:
        if isinstance(p, vim.Datacenter):
            return p.name
        p = getattr(p, "parent", None)
    return None


def cluster_of(host):
    p = getattr(host, "parent", None)
    if isinstance(p, vim.ClusterComputeResource):
        return p.name
    return None


def folder_path(mo):
    parts, p = [], getattr(mo, "parent", None)
    while p and not isinstance(p, vim.Datacenter):
        if isinstance(p, vim.Folder):
            parts.append(p.name)
        p = getattr(p, "parent", None)
    return "/".join(reversed(parts)) if parts else None


def _bp(p):
    """BoolPolicy -> bool/None."""
    return p.value if p is not None and hasattr(p, "value") else None


def _vlan(v):
    if isinstance(v, vim.dvs.VmwareDistributedVirtualSwitch.VlanIdSpec):
        return v.vlanId, "vlan"
    if isinstance(v, vim.dvs.VmwareDistributedVirtualSwitch.TrunkVlanSpec):
        return ",".join(f"{r.start}-{r.end}" for r in v.vlanId), "trunk"
    if isinstance(v, vim.dvs.VmwareDistributedVirtualSwitch.PvlanSpec):
        return v.pvlanId, "pvlan"
    return None, None


def _dv_security(dpc):
    if not dpc:
        return {}
    # macManagementPolicy (8.0+) uses DIRECT booleans; older securityPolicy uses BoolPolicy.
    mm = getattr(dpc, "macManagementPolicy", None)
    if mm and mm.allowPromiscuous is not None:
        return {"promiscuous": mm.allowPromiscuous,
                "forged": mm.forgedTransmits, "mac_changes": mm.macChanges}
    sp = getattr(dpc, "securityPolicy", None)
    if sp:
        return {"promiscuous": _bp(sp.allowPromiscuous),
                "forged": _bp(sp.forgedTransmits), "mac_changes": _bp(sp.macChanges)}
    return {}


def _std_security(sec):
    if not sec:
        return {}
    return {"promiscuous": sec.allowPromiscuous, "forged": sec.forgedTransmits,
            "mac_changes": sec.macChanges}


def _detection(fc):
    if not fc:
        return None
    cb = fc.checkBeacon
    cb = cb.value if hasattr(cb, "value") else cb
    return "beacon" if cb else "link"


def _dvpg_names(content):
    """dvportgroup key -> human-readable name."""
    return {pg.key: pg.name for pg in view(content, vim.dvs.DistributedVirtualPortgroup)}


def _pnic_switch_map(host):
    """pnic device -> (switch_name, uplink_name)."""
    m, net = {}, host.config.network
    for vs in (net.vswitch or []):
        for pk in (vs.pnic or []):
            m[pk.split("-")[-1]] = (vs.name, None)
    for ps in (net.proxySwitch or []):
        uln = {u.key: u.value for u in (ps.uplinkPort or [])}
        backing = getattr(ps.spec, "backing", None)
        specs = getattr(backing, "pnicSpec", []) if backing else []
        upmap = {p.pnicDevice: uln.get(p.uplinkPortKey, p.uplinkPortKey) for p in (specs or [])}
        for pk in (ps.pnic or []):
            dev = pk.split("-")[-1]
            m[dev] = (ps.dvsName, upmap.get(dev))
    return m


PLACEHOLDER_SERIALS = {"", "default string", "none", "to be filled by o.e.m.", "system serial number"}


def _host_serial(hw):
    sn = g(hw, "systemInfo", "serialNumber")
    if sn and sn.strip().lower() not in PLACEHOLDER_SERIALS:
        return sn
    pref = ["ServiceTag", "SerialNumberTag", "EnclosureSerialNumberTag", "AssetTag"]
    found = {i.identifierType.key: i.identifierValue
             for i in (g(hw, "systemInfo", "otherIdentifyingInfo", default=[]))
             if i.identifierType}
    for k in pref:
        v = found.get(k)
        if v and v.strip().lower() not in PLACEHOLDER_SERIALS:
            return v
    # last resort: return whatever ServiceTag holds (even placeholder), else None
    return found.get("ServiceTag") or sn


# ── collectors ───────────────────────────────────────────────────────────
def c_vcenter(content, args):
    a = content.about
    return {
        "fqdn": args.host, "version": a.version, "build": a.build,
        "api_type": a.apiType, "instance_uuid": a.instanceUuid,
        "sso_domain": None,
        "collected_at": (RUN_STARTED or datetime.now(timezone.utc)).isoformat(timespec="seconds"),
        "collector": "python/pyvmomi",
    }


def c_datacenters(content):
    return [{"name": d.name, "moref": str(d._moId)} for d in view(content, vim.Datacenter)]


def c_vcenter_extensions(content):
    """Registered solutions/extensions (VCF Operations, NSX, SRM/Live Recovery,
    etc.) — the management-services view available through vCenter."""
    out = []
    em = content.extensionManager
    if not em:
        return out
    for ext in (em.extensionList or []):
        desc = ext.description
        srv = ext.server[0] if ext.server else None
        out.append({
            "key": ext.key,
            "label": desc.label if desc else None,
            "summary": desc.summary if desc else None,
            "version": ext.version, "company": ext.company,
            "last_heartbeat": str(ext.lastHeartbeatTime) if ext.lastHeartbeatTime else None,
            "server_url": srv.url if srv else None,
        })
    return out


def c_clusters(content):
    out = []
    for cl in view(content, vim.ClusterComputeResource):
        s = cl.summary
        cex = cl.configurationEx
        das = cex.dasConfig if cex else None
        drs = cex.drsConfig if cex else None
        evc = getattr(cl.summary, "currentEVCModeKey", None)
        dvs = das.defaultVmSettings if das else None
        ac = das.admissionControlPolicy if das else None
        out.append({
            "name": cl.name, "datacenter": parent_dc(cl),
            "ha_enabled": bool(das.enabled) if das else None,
            "ha_admission_control": bool(das.admissionControlEnabled) if das else None,
            "ha_admission_policy": type(ac).__name__.split(".")[-1].replace("Failover", "").replace("AdmissionControlPolicy", "") if ac else None,
            "ha_host_monitoring": getattr(das, "hostMonitoring", None),
            "ha_vm_monitoring": getattr(das, "vmMonitoring", None),
            "ha_isolation_response": getattr(dvs, "isolationResponse", None) if dvs else None,
            "ha_restart_priority": getattr(dvs, "restartPriority", None) if dvs else None,
            "drs_enabled": bool(drs.enabled) if drs else None,
            "drs_automation": str(drs.defaultVmBehavior) if drs and drs.enabled else None,
            "drs_migration_threshold": getattr(drs, "vmotionRate", None) if drs and drs.enabled else None,
            "evc_mode": evc,
            "vsan_enabled": bool(cl.configurationEx.vsanConfigInfo.enabled)
                if getattr(cl.configurationEx, "vsanConfigInfo", None) else False,
            "num_hosts": s.numHosts,
            "total_cpu_cores": s.numCpuCores,
            "total_cpu_ghz": round((s.totalCpu or 0) / 1000.0, 1),
            "total_memory_gb": gb(s.totalMemory),
        })
    return out


def c_hosts(content):
    out = []
    for h in view(content, vim.HostSystem):
        hw, s, cfg = h.hardware, h.summary, h.config
        dns = g(cfg, "network", "dnsConfig", "address", default=[])
        domain = g(cfg, "network", "dnsConfig", "domainName")
        ntp = g(cfg, "dateTimeInfo", "ntpConfig", "server", default=[])
        prod = g(cfg, "product") or g(s, "config", "product")
        cpu = g(hw, "cpuPkg", default=[])
        hz = g(hw, "cpuInfo", "hz")
        dram_gb, tier_gb, tiering = _mem_tiers(hw)
        out.append({
            "name": h.name, "fqdn": h.name,
            "datacenter": parent_dc(h), "cluster": cluster_of(h),
            "connection_state": str(g(s, "runtime", "connectionState")),
            "power_state": str(g(s, "runtime", "powerState")),
            "esxi_version": g(prod, "version"), "esxi_build": g(prod, "build"),
            "vendor": g(hw, "systemInfo", "vendor"),
            "model": g(hw, "systemInfo", "model"),
            "serial": _host_serial(hw),
            "bios_version": g(hw, "biosInfo", "biosVersion"),
            "bios_date": str(g(hw, "biosInfo", "releaseDate")) if g(hw, "biosInfo", "releaseDate") else None,
            # BMC / out-of-band mgmt (iDRAC/iLO) — null on boards without a BMC.
            "bmc_ip": g(cfg, "ipmi", "bmcIpAddress"),
            "bmc_mac": g(cfg, "ipmi", "bmcMacAddress"),
            "power_policy": g(cfg, "powerSystemInfo", "currentPolicy", "shortName"),
            "cpu_model": cpu[0].description.strip() if cpu else None,
            "cpu_sockets": g(hw, "cpuInfo", "numCpuPackages"),
            "cpu_cores": g(hw, "cpuInfo", "numCpuCores"),
            "cpu_threads": g(hw, "cpuInfo", "numCpuThreads"),
            "cpu_mhz": hz // 1_000_000 if hz else None,
            "memory_gb": gb(hw.memorySize) if hw else None,
            "memory_dram_gb": dram_gb, "memory_tier_gb": tier_gb,
            "memory_tiering": tiering,
            "num_pnics": len(g(cfg, "network", "pnic", default=[])) or None,
            "num_hbas": len(g(cfg, "storageDevice", "hostBusAdapter", default=[])) or None,
            "dns_servers": list(dns), "ntp_servers": list(ntp), "domain": domain,
            "maintenance_mode": bool(g(s, "runtime", "inMaintenanceMode")),
            "uptime_hours": round((g(s, "quickStats", "uptime", default=0)) / 3600.0, 1)
                if g(s, "quickStats") else None,
        })
    return out


def _vmk_services(host):
    """device -> set(service names) from VirtualNicManager netConfig."""
    svc = {}
    for nc in g(host, "config", "virtualNicManagerInfo", "netConfig", default=[]):
        # selectedVnic holds candidateVnic keys; fall back to the trailing
        # device segment if a selection isn't in the keymap.
        keymap = {c.key: c.device for c in (nc.candidateVnic or [])}
        for k in nc.selectedVnic or []:
            dev = keymap.get(k) or (k.split("-")[-1] if "-" in k else k)
            svc.setdefault(dev, set()).add(nc.nicType)
    return svc


def _pci_map(host):
    """pci BDF address -> (vendor, device) names from hardware.pciDevice."""
    return {d.id: ((d.vendorName or "").strip(), (d.deviceName or "").strip())
            for d in (g(host, "hardware", "pciDevice", default=[]))}


def c_host_software(content):
    """Installed VIBs / software packages per host — the software inventory,
    including **driver VIB versions** (e.g. nvmetcp, lsi-mr3, atlantic). Standard
    API (HostImageConfigManager); a read-only role suffices."""
    out = []
    for h in view(content, vim.HostSystem):
        icm = g(h, "configManager", "imageConfigManager")
        try:
            pkgs = icm.FetchSoftwarePackages() if icm else []
        except Exception:                          # noqa: BLE001
            continue
        for p in (pkgs or []):
            out.append({
                "host": h.name, "name": p.name, "version": p.version,
                "vendor": p.vendor, "type": getattr(p, "type", None),
                "acceptance_level": getattr(p, "acceptanceLevel", None),
                "creation_date": str(p.creationDate) if getattr(p, "creationDate", None) else None,
                "summary": getattr(p, "summary", None),
            })
    return out


def c_host_pnics(content):
    out = []
    for h in view(content, vim.HostSystem):
        if not (h.config and h.config.network):
            continue
        pmap = _pnic_switch_map(h)
        pci = _pci_map(h)
        for p in h.config.network.pnic or []:
            ls = p.linkSpeed
            sw, uplink = pmap.get(p.device, (None, None))
            pv, pd = pci.get(p.pci, (None, None))
            out.append({
                "host": h.name, "device": p.device, "driver": p.driver,
                "mac": p.mac,
                "link_speed_mb": ls.speedMb if ls else None,
                "link_up": bool(ls) if ls is not None else False,
                "switch": sw, "uplink": uplink, "vmnic_pci": p.pci,
                "pci_vendor": pv or None, "pci_device": pd or None,
            })
    return out


def _dvport_pg_map(content):
    """(switchUuid, portKey) -> portgroupKey for vmks bound to a specific dvPort.

    NSX system-owned vmks (vxlan/TEP `vmk10`, hyperbus `vmk50`) connect by
    `portKey` with no `portgroupKey` in the vmk spec, so the normal portgroupKey
    lookup misses them. Resolve the port → its portgroup via FetchDVPorts (only
    the handful of needed ports are fetched)."""
    need = {}
    for h in view(content, vim.HostSystem):
        if not (h.config and h.config.network):
            continue
        for vnic in h.config.network.vnic or []:
            dvp = getattr(vnic.spec, "distributedVirtualPort", None)
            if dvp and dvp.portKey and not dvp.portgroupKey:
                need.setdefault(dvp.switchUuid, set()).add(dvp.portKey)
    if not need:
        return {}
    by_uuid = {d.uuid: d for d in view(content, vim.DistributedVirtualSwitch)}
    out = {}
    for uuid, keys in need.items():
        dvs = by_uuid.get(uuid)
        if not dvs:
            continue
        try:
            crit = vim.dvs.PortCriteria(portKey=list(keys))
            for p in dvs.FetchDVPorts(crit):
                out[(uuid, p.key)] = p.portgroupKey
        except Exception:                          # noqa: BLE001
            continue
    return out


def c_host_vmks(content):
    dvpg = _dvpg_names(content)
    portmap = _dvport_pg_map(content)
    out = []
    for h in view(content, vim.HostSystem):
        if not (h.config and h.config.network):
            continue
        svc = _vmk_services(h)
        for vnic in h.config.network.vnic or []:
            s = svc.get(vnic.device, set())
            ipc = vnic.spec.ip
            pg = vnic.portgroup
            dvp = getattr(vnic.spec, "distributedVirtualPort", None)
            if not pg and dvp:                    # dvs-backed vmk → resolve PG name
                pgkey = dvp.portgroupKey or portmap.get((dvp.switchUuid, dvp.portKey))
                pg = dvpg.get(pgkey, pgkey)
            out.append({
                "host": h.name, "device": vnic.device, "portgroup": pg,
                "netstack": getattr(vnic.spec, "netStackInstanceKey", None),
                # NSX overlay vmks (vxlan/TEP, hyperbus) are system-owned and live on
                # NSX-managed segment ports — no vCenter portgroup/VLAN exists for them.
                "system_owned": bool(getattr(vnic.spec, "systemOwned", False)),
                "ip": ipc.ipAddress if ipc else None,
                "netmask": ipc.subnetMask if ipc else None,
                "mac": vnic.spec.mac, "mtu": vnic.spec.mtu,
                "dhcp": bool(ipc.dhcp) if ipc else None,
                "service_management": "management" in s,
                "service_vmotion": "vmotion" in s,
                "service_provisioning": "vSphereProvisioning" in s,
                "service_fault_tolerance": "faultToleranceLogging" in s,
                "service_vsan": "vsan" in s,
                "service_vsan_witness": "vsanWitness" in s,
                "service_replication": "vSphereReplication" in s,
                "service_replication_nfc": "vSphereReplicationNFC" in s,
                "service_backup_nfc": "vSphereBackupNFC" in s,
                "service_nvme_tcp": "nvmeTcp" in s,
                "service_nvme_rdma": "nvmeRdma" in s,
                "service_ptp": "ptp" in s,
            })
    return out


def c_host_advanced_options(content):
    """Every ESXi advanced (VMkernel) setting per host — raw key/value for
    later analysis (e.g. `Mem.TierNvmePct`, `Net.*`, `NFS.*`), with each
    option's default so drift from default is obvious.

    NOTE: esxcli **kernel settings** (`MemoryTiering`) and the **memtier**
    namespace (the actual NVMe memory-tier enable) are *separate* esxcli
    namespaces not exposed in `config.option`; capture those via PowerCLI/esxcli
    if needed."""
    out = []
    for h in view(content, vim.HostSystem):
        opt = h.configManager.advancedOption if h.configManager else None
        if not opt:
            continue
        defaults = {}
        try:
            for od in (opt.supportedOption or []):
                ot = getattr(od, "optionType", None)
                defaults[od.key] = getattr(ot, "defaultValue", None) if ot else None
        except Exception:                              # noqa: BLE001
            pass
        # QueryOptions() returns the full live set incl. module options (e.g.
        # Mem.TierNvmePct) that config.option omits.
        try:
            vals = opt.QueryOptions()
        except Exception:                              # noqa: BLE001
            vals = (h.config.option if h.config else None) or []
        for ov in (vals or []):
            d = defaults.get(ov.key)
            out.append({
                "host": h.name, "key": ov.key, "value": ov.value, "default": d,
                "is_default": (str(ov.value) == str(d)) if d is not None else None,
            })
    return out


def c_host_netstacks(content):
    """Per-host TCP/IP stacks: gateway / DNS / routing per stack (default,
    vmotion, vxlan, provisioning, …) — feeds vMotion-stack + VLSR routing."""
    out = []
    for h in view(content, vim.HostSystem):
        net = h.config.network if h.config else None
        if not net:
            continue
        for ns in (net.netStackInstance or []):
            rc, dc = ns.ipRouteConfig, ns.dnsConfig
            out.append({
                "host": h.name, "key": ns.key, "name": ns.name or ns.key,
                "default_gateway": rc.defaultGateway if rc else None,
                "ipv6_gateway": rc.ipV6DefaultGateway if rc else None,
                "dns_servers": list(dc.address) if dc and dc.address else [],
                "search_domains": list(dc.searchDomain) if dc and dc.searchDomain else [],
                "congestion_algorithm": ns.congestionControlAlgorithm,
                "max_connections": ns.requestedMaxNumberOfConnections,
                "ipv6_enabled": bool(ns.ipV6Enabled) if ns.ipV6Enabled is not None else None,
            })
    return out


def c_vdswitches(content):
    out = []
    for d in view(content, vim.DistributedVirtualSwitch):
        cfg = d.config
        ld = getattr(cfg, "linkDiscoveryProtocolConfig", None)
        out.append({
            "name": d.name, "datacenter": parent_dc(d),
            "version": g(d, "summary", "productInfo", "version"),
            "mtu": getattr(cfg, "maxMtu", None),
            "num_uplinks": len(cfg.uplinkPortPolicy.uplinkPortName)
                if getattr(cfg, "uplinkPortPolicy", None) else None,
            "num_ports": getattr(cfg, "numPorts", None),
            "num_hosts": len(cfg.host) if getattr(cfg, "host", None) else 0,
            "hosts": [m.config.host.name for m in (cfg.host or [])
                      if m.config and m.config.host],
            "uplink_names": list(cfg.uplinkPortPolicy.uplinkPortName)
                if getattr(cfg, "uplinkPortPolicy", None) else None,
            "nioc_enabled": bool(getattr(cfg, "networkResourceManagementEnabled", False)),
            "nioc_version": getattr(cfg, "networkResourceControlVersion", None),
            "discovery_protocol": ld.protocol if ld else None,
            "discovery_operation": ld.operation if ld else None,
            "lacp_api_version": getattr(cfg, "lacpApiVersion", None),
        })
    return out


PG_BINDING = {"earlyBinding": "static", "lateBinding": "dynamic", "ephemeral": "ephemeral"}


def c_portgroups(content):
    # vDS default config (MTU + the inherited security every PG falls back to).
    vds = {}
    for d in view(content, vim.DistributedVirtualSwitch):
        vds[d.name] = {"mtu": getattr(d.config, "maxMtu", None),
                       "sec": _dv_security(d.config.defaultPortConfig)}
    out = []
    for pg in view(content, vim.dvs.DistributedVirtualPortgroup):
        cfg = pg.config
        dpc = cfg.defaultPortConfig
        vlan_id, vlan_type = _vlan(dpc.vlan if dpc else None)
        team = dpc.uplinkTeamingPolicy if dpc else None
        order = team.uplinkPortOrder if team and team.uplinkPortOrder else None
        sw = cfg.distributedVirtualSwitch.name if cfg.distributedVirtualSwitch else None
        sec = _dv_security(dpc)
        if not any(sec.get(k) is not None for k in ("promiscuous", "forged", "mac_changes")):
            sec = vds.get(sw, {}).get("sec", {})   # inherited from the switch default
        out.append({
            "name": pg.name, "kind": "dvs", "switch": sw, "datacenter": parent_dc(pg),
            "vlan": vlan_id, "vlan_type": vlan_type, "mtu": vds.get(sw, {}).get("mtu"),
            "port_binding": PG_BINDING.get(getattr(cfg, "type", None), getattr(cfg, "type", None)),
            "num_ports": cfg.numPorts,
            "load_balancing": team.policy.value if team and team.policy else None,
            "failover_detection": _detection(team.failureCriteria) if team else None,
            "notify_switches": _bp(team.notifySwitches) if team else None,
            "failback": (not _bp(team.rollingOrder))
                if team and team.rollingOrder is not None else None,
            "active_uplinks": list(order.activeUplinkPort) if order else None,
            "standby_uplinks": list(order.standbyUplinkPort) if order else None,
            "promiscuous": sec.get("promiscuous"), "forged_transmits": sec.get("forged"),
            "mac_changes": sec.get("mac_changes"),
        })
    for h in view(content, vim.HostSystem):
        if not (h.config and h.config.network):
            continue
        sw_mtu = {v.name: v.mtu for v in (h.config.network.vswitch or [])}
        for pg in h.config.network.portgroup or []:
            spec, pol = pg.spec, pg.spec.policy
            sec = _std_security(pol.security if pol else None)
            team = pol.nicTeaming if pol else None
            nicorder = team.nicOrder if team and team.nicOrder else None
            out.append({
                "name": spec.name, "kind": "standard", "switch": spec.vswitchName,
                "datacenter": parent_dc(h), "vlan": spec.vlanId, "vlan_type": "vlan",
                "mtu": sw_mtu.get(spec.vswitchName), "port_binding": None, "num_ports": None,
                "load_balancing": team.policy if team else None,
                "failover_detection": _detection(team.failureCriteria) if team else None,
                "notify_switches": team.notifySwitches if team else None,
                "failback": (not team.rollingOrder)
                    if team and team.rollingOrder is not None else None,
                "active_uplinks": list(nicorder.activeNic) if nicorder else None,
                "standby_uplinks": list(nicorder.standbyNic) if nicorder else None,
                "promiscuous": sec.get("promiscuous"), "forged_transmits": sec.get("forged"),
                "mac_changes": sec.get("mac_changes"),
            })
    return out


def c_host_vswitches(content):
    out = []
    for h in view(content, vim.HostSystem):
        if not (h.config and h.config.network):
            continue
        for v in h.config.network.vswitch or []:
            pol = v.spec.policy if v.spec else None
            sec = _std_security(pol.security if pol else None)
            team = pol.nicTeaming if pol else None
            out.append({
                "host": h.name, "name": v.name, "mtu": v.mtu, "num_ports": v.numPorts,
                "uplinks": [p.split("-")[-1] for p in (v.pnic or [])],
                "load_balancing": team.policy if team else None,
                "failover_detection": _detection(team.failureCriteria) if team else None,
                "notify_switches": team.notifySwitches if team else None,
                "failback": (not team.rollingOrder)
                    if team and team.rollingOrder is not None else None,
                "promiscuous": sec.get("promiscuous"), "forged_transmits": sec.get("forged"),
                "mac_changes": sec.get("mac_changes"),
            })
    return out


def c_datastores(content):
    out = []
    for ds in view(content, vim.Datastore):
        s = ds.summary
        info = ds.info
        backing, vmfs_version, num_extents = None, None, None
        nfs_server = nfs_path = nfs_version = nfs_security = nfs_connections = None
        if isinstance(info, vim.host.VmfsDatastoreInfo) and info.vmfs:
            vmfs_version = info.vmfs.version
            num_extents = len(info.vmfs.extent or [])
            if info.vmfs.extent:
                backing = info.vmfs.extent[0].diskName
        elif isinstance(info, vim.host.NasDatastoreInfo) and info.nas:
            nas = info.nas
            nfs_server, nfs_path = nas.remoteHost, nas.remotePath
            nfs_version, nfs_security = nas.type, getattr(nas, "securityType", None)
            # nConnect (connection count) is NOT exposed via the API → leave for manual entry.
            nfs_connections = None
            backing = f"{nfs_server}:{nfs_path}"
        elif s.type and "vsan" in s.type.lower():
            backing = "vsan"
        used = (s.capacity - s.freeSpace) if s.capacity else 0
        dsc = ds.parent.name if isinstance(ds.parent, vim.StoragePod) else None
        out.append({
            "name": ds.name, "type": s.type, "vmfs_version": vmfs_version,
            "num_extents": num_extents,
            "nfs_server": nfs_server, "nfs_path": nfs_path, "nfs_version": nfs_version,
            "nfs_security": nfs_security, "nfs_connections": nfs_connections,
            "capacity_gb": gb(s.capacity), "free_gb": gb(s.freeSpace),
            "used_pct": round(100 * used / s.capacity, 1) if s.capacity else None,
            "accessible": bool(s.accessible), "backing": backing,
            "num_vms": len(ds.vm), "num_hosts": len(ds.host),
            "cluster": None, "datastore_cluster": dsc,
        })
    return out


def _hba_type(hba):
    # isinstance is robust regardless of how pyvmomi renders the class name.
    if isinstance(hba, vim.host.InternetScsiHba):
        return "iscsi"
    if isinstance(hba, vim.host.FibreChannelOverEthernetHba):
        return "fcoe"
    if isinstance(hba, vim.host.FibreChannelHba):
        return "fc"
    if isinstance(hba, vim.host.SerialAttachedHba):
        return "sas"
    if isinstance(hba, vim.host.ParallelScsiHba):
        return "parallel"
    if isinstance(hba, vim.host.BlockHba):
        return "block"
    drv = (hba.driver or "").lower()
    if "nvme" in drv:
        return "nvme"
    return type(hba).__name__.split(".")[-1].replace("Hba", "").lower()


def c_host_hbas(content):
    out = []
    for h in view(content, vim.HostSystem):
        sd = h.config.storageDevice if h.config else None
        if not sd:
            continue
        iscsi_mgr = h.configManager.iscsiManager
        pci = _pci_map(h)
        for hba in sd.hostBusAdapter or []:
            pv, pd = pci.get(getattr(hba, "pci", None), (None, None))
            row = {"host": h.name, "device": hba.device, "type": _hba_type(hba),
                   "model": hba.model, "driver": hba.driver, "status": hba.status,
                   "pci": getattr(hba, "pci", None) or None,
                   "pci_vendor": pv or None, "pci_device": pd or None,
                   "iqn": None, "wwnn": None, "wwpn": None,
                   "link_speed_gb": None, "transport": _hba_type(hba),
                   "bound_vmk": None}  # VMkernel port binding (iSCSI / NVMe-TCP)
            if isinstance(hba, vim.host.InternetScsiHba):
                row["iqn"] = hba.iScsiName
                try:                       # iSCSI port binding → bound vmknic(s)
                    bound = iscsi_mgr.QueryBoundVnics(iScsiHbaName=hba.device) if iscsi_mgr else None
                    if bound:
                        row["bound_vmk"] = ",".join(b.vnicDevice for b in bound)
                except Exception:
                    pass
            elif isinstance(hba, vim.host.FibreChannelHba):
                row["wwnn"] = format(hba.nodeWorldWideName, "x") if hba.nodeWorldWideName else None
                row["wwpn"] = format(hba.portWorldWideName, "x") if hba.portWorldWideName else None
                row["link_speed_gb"] = getattr(hba, "speed", None)
            out.append(row)
    return out


def c_iscsi_targets(content):
    out = []
    for h in view(content, vim.HostSystem):
        sd = h.config.storageDevice if h.config else None
        if not sd:
            continue
        for hba in sd.hostBusAdapter or []:
            if not isinstance(hba, vim.host.InternetScsiHba):
                continue
            adapter_auth = getattr(hba, "authenticationProperties", None)
            for disc, targets in (("send", hba.configuredSendTarget or []),
                                  ("static", hba.configuredStaticTarget or [])):
                for t in targets:
                    auth = getattr(t, "authenticationProperties", None) or adapter_auth
                    out.append({
                        "host": h.name, "adapter": hba.device,
                        "target_iqn": getattr(t, "iScsiName", None),
                        "address": t.address, "port": t.port, "discovery": disc,
                        "chap": bool(auth.chapAuthEnabled) if auth else None,
                        "chap_method": getattr(auth, "chapAuthenticationType", None) if auth else None,
                        "chap_name": getattr(auth, "chapName", None) if auth else None,
                        "mutual_chap": getattr(auth, "mutualChapAuthenticationType", None) if auth else None,
                    })
    return out


def _device_datastore_map(content):
    """LUN canonical name -> datastore name (VMFS extents) for cross-linking."""
    m = {}
    for ds in view(content, vim.Datastore):
        info = ds.info
        if isinstance(info, vim.host.VmfsDatastoreInfo) and info.vmfs:
            for ext in (info.vmfs.extent or []):
                m[ext.diskName] = ds.name
    return m


def c_storage_devices(content):
    dsmap = _device_datastore_map(content)
    out = []
    for h in view(content, vim.HostSystem):
        sd = h.config.storageDevice if h.config else None
        if not sd:
            continue
        hbatype = {hba.key: _hba_type(hba) for hba in (sd.hostBusAdapter or [])}
        lun_transport = {}
        if sd.scsiTopology:
            for ad in (sd.scsiTopology.adapter or []):
                t = hbatype.get(ad.adapter)
                for tgt in (ad.target or []):
                    for l in (tgt.lun or []):
                        lun_transport[l.scsiLun] = t
        mp = {}
        if sd.multipathInfo:
            for lun in (sd.multipathInfo.lun or []):
                mp[lun.id] = {
                    "policy": lun.policy.policy if lun.policy else None,
                    "satp": lun.storageArrayTypePolicy.policy if lun.storageArrayTypePolicy else None,
                    "num_paths": len(lun.path or []),
                }
        for lun in (sd.scsiLun or []):
            cap = getattr(lun, "capacity", None)
            size = (cap.block * cap.blockSize) if cap else None
            m = mp.get(lun.uuid, {})
            out.append({
                "host": h.name, "device": lun.canonicalName,
                "display_name": lun.displayName,
                "vendor": (lun.vendor or "").strip(), "model": (lun.model or "").strip(),
                "size_gb": gb(size) if size else None,
                "device_type": lun.deviceType,
                "transport": lun_transport.get(lun.key),
                "ssd": bool(getattr(lun, "ssd", False)),
                "datastore": dsmap.get(lun.canonicalName),
                "multipath_policy": m.get("policy"), "satp": m.get("satp"),
                "num_paths": m.get("num_paths"),
                "queue_depth": getattr(lun, "queueDepth", None),
            })
    return out


def c_storage_paths(content):
    """Per-device multipath paths: adapter, runtime name, state, transport."""
    out = []
    for h in view(content, vim.HostSystem):
        sd = h.config.storageDevice if h.config else None
        if not sd or not sd.multipathInfo:
            continue
        hbadev = {hba.key: hba.device for hba in (sd.hostBusAdapter or [])}
        # multipath LogicalUnit.lun references ScsiLun.key → resolve to the
        # canonical name so storage_paths.device joins storage_devices.device.
        keymap = {l.key: l.canonicalName for l in (sd.scsiLun or [])}
        for lun in (sd.multipathInfo.lun or []):
            policy = lun.policy.policy if lun.policy else None
            device = keymap.get(lun.lun, lun.id)
            for p in (lun.path or []):
                m = re.search(r"(vmhba\d+)", p.adapter or "")
                adapter = m.group(1) if m else hbadev.get(p.adapter, p.adapter)
                tt = type(p.transport).__name__ if p.transport else None
                out.append({
                    "host": h.name, "device": device, "path": p.name,
                    "adapter": adapter, "state": p.pathState,
                    "working": bool(getattr(p, "isWorkingPath", False)),
                    "transport": tt.replace("Host", "").replace("TargetTransport", "").lower()
                        if tt else None,
                    "policy": policy,
                })
    return out


def c_vsan_diskgroups(content):
    out = []
    for h in view(content, vim.HostSystem):
        vsan = getattr(h.config, "vsanHostConfig", None) if h.config else None
        if not vsan or not vsan.storageInfo:
            continue
        for dm in (vsan.storageInfo.diskMapping or []):
            cache = dm.ssd
            dg = (cache.vsanDiskInfo.vsanUuid if cache and cache.vsanDiskInfo
                  else (cache.canonicalName if cache else None))
            if cache:
                cc = getattr(cache, "capacity", None)
                out.append({"host": h.name, "cluster": cluster_of(h), "disk_group": dg,
                            "role": "cache", "device": cache.canonicalName,
                            "size_gb": gb(cc.block * cc.blockSize) if cc else None, "ssd": True})
            for cap in (dm.nonSsd or []):
                cc = getattr(cap, "capacity", None)
                out.append({"host": h.name, "cluster": cluster_of(h), "disk_group": dg,
                            "role": "capacity", "device": cap.canonicalName,
                            "size_gb": gb(cc.block * cc.blockSize) if cc else None,
                            "ssd": bool(getattr(cap, "ssd", False))})
    return out


def c_resourcepools(content):
    out = []
    for rp in view(content, vim.ResourcePool):
        if rp.name == "Resources":   # hidden root pool
            continue
        cfg = rp.config
        cpu, mem = cfg.cpuAllocation, cfg.memoryAllocation
        owner = rp.owner.name if rp.owner else None
        out.append({
            "name": rp.name, "path": folder_path(rp), "cluster": owner,
            "cpu_shares": cpu.shares.shares if cpu and cpu.shares else None,
            "cpu_reservation_mhz": cpu.reservation if cpu else None,
            "cpu_limit_mhz": cpu.limit if cpu else None,
            "cpu_expandable": bool(cpu.expandableReservation) if cpu else None,
            "mem_shares": mem.shares.shares if mem and mem.shares else None,
            "mem_reservation_mb": mem.reservation if mem else None,
            "mem_limit_mb": mem.limit if mem else None,
            "mem_expandable": bool(mem.expandableReservation) if mem else None,
        })
    return out


def c_drs_groups(content):
    out = []
    for cl in view(content, vim.ClusterComputeResource):
        for g in (cl.configurationEx.group or []):
            if isinstance(g, vim.cluster.VmGroup):
                out.append({"cluster": cl.name, "name": g.name, "type": "vm",
                            "members": [vm.name for vm in (g.vm or [])]})
            elif isinstance(g, vim.cluster.HostGroup):
                out.append({"cluster": cl.name, "name": g.name, "type": "host",
                            "members": [h.name for h in (g.host or [])]})
    return out


def c_drs_rules(content):
    out = []
    for cl in view(content, vim.ClusterComputeResource):
        for r in (cl.configurationEx.rule or []):
            base = {"cluster": cl.name, "name": r.name,
                    "enabled": bool(r.enabled), "mandatory": bool(r.mandatory)}
            if isinstance(r, vim.cluster.AffinityRuleSpec):
                out.append({**base, "type": "vm_affinity",
                            "vms": [vm.name for vm in (r.vm or [])],
                            "vm_group": None, "host_group": None, "affinity": "affinity"})
            elif isinstance(r, vim.cluster.AntiAffinityRuleSpec):
                out.append({**base, "type": "vm_anti_affinity",
                            "vms": [vm.name for vm in (r.vm or [])],
                            "vm_group": None, "host_group": None, "affinity": "anti_affinity"})
            elif isinstance(r, vim.cluster.VmHostRuleSpec):
                hg = r.affineHostGroupName or r.antiAffineHostGroupName
                aff = ("must_" if r.mandatory else "should_") + \
                      ("run_on" if r.affineHostGroupName else "not_run_on")
                out.append({**base, "type": "vm_host", "vms": None,
                            "vm_group": r.vmGroupName, "host_group": hg, "affinity": aff})
            else:
                out.append({**base, "type": type(r).__name__, "vms": None,
                            "vm_group": None, "host_group": None, "affinity": None})
    return out


def c_folders(content):
    out = []
    for f in view(content, vim.Folder):
        ctype = f.childType[0] if f.childType else None
        kind = {"VirtualMachine": "vm", "HostSystem": "host",
                "Datastore": "datastore", "Network": "network"}.get(ctype, ctype)
        out.append({
            "name": f.name, "path": folder_path(f), "type": kind,
            "parent": name_of(getattr(f, "parent", None)),
        })
    return out


def _walk_snaps(vmname, tree, current, out, depth=0):
    n = 0
    if depth > 100:                  # snapshot chains are short; guard runaway recursion
        return n
    for s in tree:
        out.append({
            "vm": vmname, "name": s.name, "description": s.description,
            "created": str(s.createTime) if s.createTime else None,
            "state": str(s.state), "is_current": (s.snapshot == current),
            "quiesced": bool(s.quiesced), "size_gb": None, "snapshot_id": s.id,
        })
        n += 1 + (_walk_snaps(vmname, s.childSnapshotList, current, out, depth + 1)
                  if s.childSnapshotList else 0)
    return n


def _dvpg_info(content):
    """dvportgroup key -> (name, vlan_id)."""
    m = {}
    for pg in view(content, vim.dvs.DistributedVirtualPortgroup):
        dpc = pg.config.defaultPortConfig
        vlan_id, _ = _vlan(dpc.vlan if dpc else None)
        m[pg.key] = (pg.name, vlan_id)
    return m


def c_vms(content, disks_out, nics_out, snaps_out):
    dvpg = _dvpg_info(content)
    out = []
    for vm in view(content, vim.VirtualMachine):
        # Build this VM's rows locally and commit atomically — one bad VM is
        # skipped (with a warning) instead of aborting the whole collector and
        # leaving a truncated vm_disks/nics/snapshots set.
        try:
            row, vdisks, vnics, vsnaps = _vm_record(vm, dvpg)
        except Exception as e:                              # noqa: BLE001
            print(f"  ! vms: skipped {getattr(vm, 'name', '?')}: "
                  f"{type(e).__name__}: {e}", file=sys.stderr)
            continue
        out.append(row)
        disks_out.extend(vdisks)
        nics_out.extend(vnics)
        snaps_out.extend(vsnaps)
    return out


def _vm_record(vm, dvpg):
    """(row, disks, nics, snapshots) for one VM — pure, raises on bad data."""
    cfg, rt, gi, s = vm.config, vm.runtime, vm.guest, vm.summary
    devs = g(cfg, "hardware", "device", default=[])
    disks = [d for d in devs if isinstance(d, vim.vm.device.VirtualDisk)]
    nics = [d for d in devs if isinstance(d, vim.vm.device.VirtualEthernetCard)]
    ctrl_label = {d.key: g(d, "deviceInfo", "label") for d in devs}
    snaps = []
    nsnap = (_walk_snaps(vm.name, vm.snapshot.rootSnapshotList,
                         g(vm, "snapshot", "currentSnapshot"), snaps)
             if g(vm, "snapshot", "rootSnapshotList") else 0)
    is_tmpl = bool(g(cfg, "template"))
    # OVA/vApp product identity — the non-name signal for "is this an appliance"
    # (e.g. nsx-unified-appliance, VCF Operations Appliance). May be absent.
    appl = (g(cfg, "vAppConfig", "product", default=[]) or [None])[0]
    row = {
        "name": vm.name, "uuid": g(cfg, "uuid"),
        "power_state": "template" if is_tmpl else str(g(rt, "powerState")),
        "guest_os": g(cfg, "guestId"), "guest_os_full": g(cfg, "guestFullName"),
        "vcpu": g(cfg, "hardware", "numCPU"),
        "cores_per_socket": g(cfg, "hardware", "numCoresPerSocket"),
        "memory_gb": round((g(cfg, "hardware", "memoryMB", default=0)) / 1024.0, 2) if cfg else None,
        "host": g(rt, "host", "name"),
        "cluster": cluster_of(rt.host) if g(rt, "host") else None,
        "folder": folder_path(vm), "resource_pool": name_of(vm.resourcePool),
        "datastores": [ds.name for ds in (vm.datastore or [])],
        "num_disks": len(disks), "num_nics": len(nics), "num_snapshots": nsnap,
        "provisioned_gb": gb((g(s, "storage", "committed", default=0))
                             + (g(s, "storage", "uncommitted", default=0))) if g(s, "storage") else None,
        "used_gb": gb(g(s, "storage", "committed")) if g(s, "storage") else None,
        "vmx_version": g(cfg, "version"),
        "tools_status": str(g(gi, "toolsStatus")) if gi else None,
        "tools_running_status": str(g(gi, "toolsRunningStatus")) if gi else None,
        "tools_version": g(gi, "toolsVersion"),
        "tools_version_status": str(g(gi, "toolsVersionStatus2")) if gi else None,
        "tools_install_type": str(g(gi, "toolsInstallType")) if g(gi, "toolsInstallType") else None,
        "ip_address": g(gi, "ipAddress"), "dns_name": g(gi, "hostName"),
        "all_ip_addresses": sorted({a for nic in (g(gi, "net", default=[]))
                                    for a in (nic.ipAddress or [])}),
        "appliance_product": g(appl, "name"),
        "appliance_vendor": g(appl, "vendor"),
        "appliance_version": g(appl, "fullVersion") or g(appl, "version"),
        "annotation": g(cfg, "annotation") or None,
    }
    out_disks = []
    for d in disks:
        b = d.backing
        prov = "unknown"
        if hasattr(b, "thinProvisioned"):
            prov = "thin" if b.thinProvisioned else (
                "thick_eager" if getattr(b, "eagerlyScrub", False) else "thick_lazy")
        out_disks.append({
            "vm": vm.name, "label": g(d, "deviceInfo", "label"),
            "size_gb": round((d.capacityInKB or 0) / (1024.0 * 1024.0), 2),
            "datastore": g(b, "datastore", "name"), "provisioning": prov,
            "disk_mode": getattr(b, "diskMode", None),
            "sharing": getattr(b, "sharing", None),
            "controller": ctrl_label.get(d.controllerKey),
            "unit_number": d.unitNumber, "vmdk_path": getattr(b, "fileName", None),
        })
    out_nics = []
    for n in nics:
        bk = n.backing
        pg, vlan = None, None
        if isinstance(bk, vim.vm.device.VirtualEthernetCard.DistributedVirtualPortBackingInfo):
            key = bk.port.portgroupKey
            pg, vlan = dvpg.get(key, (key, None))           # resolve key -> UI name + VLAN
        elif isinstance(bk, vim.vm.device.VirtualEthernetCard.NetworkBackingInfo):
            pg = bk.deviceName
        conn = n.connectable
        # correlate guest IPs by MAC, but never match a missing MAC to itself
        out_nics.append({
            "vm": vm.name, "label": g(n, "deviceInfo", "label"),
            "adapter_type": type(n).__name__.replace("Virtual", ""),
            "mac": n.macAddress, "portgroup": pg, "vlan": vlan, "switch": None,
            "connected": bool(conn.connected) if conn else None,
            "start_connected": bool(conn.startConnected) if conn else None,
            "ip_addresses": [a.ipAddress for gnic in (g(gi, "net", default=[]))
                             if n.macAddress and gnic.macAddress == n.macAddress
                             for a in (gnic.ipConfig.ipAddress if gnic.ipConfig else [])],
        })
    return row, out_disks, out_nics, snaps


def c_vvf_components(vms, vc):
    """Infrastructure View — management appliances identified by their **vApp/OVA
    product identity** (`config.vAppConfig.product`), not by VM name. The role is
    the product's own name (e.g. `nsx-unified-appliance`, `VCF Operations
    Appliance`). The connected vCenter is always included as a known fact.

    Appliances that don't expose vApp product metadata (some strip it post-deploy)
    won't auto-list here yet — extend identification via guest OVF env, vCenter
    extensions, or tags (see schema notes) rather than hardcoding VM-name patterns.
    """
    vc = vc if isinstance(vc, dict) else {}
    out = [{
        "component": vc.get("fqdn"), "role": "vCenter Server", "fqdn": vc.get("fqdn"),
        "ip": None, "version": vc.get("version"), "vcpu": None, "memory_gb": None,
        "disk_gb": None, "cluster": None, "datastore": None, "portgroup": None,
        "vlan": None, "source": "connected vCenter",
        "notes": f"build {vc.get('build')}" if vc.get("build") else None,
    }]
    for vm in vms:
        product = vm.get("appliance_product")
        if not product:                            # not an OVA-deployed appliance
            continue
        out.append({
            "component": vm["name"], "role": product,
            "fqdn": vm.get("dns_name"), "ip": vm.get("ip_address"),
            "version": vm.get("appliance_version"),
            "vcpu": vm.get("vcpu"), "memory_gb": vm.get("memory_gb"),
            "disk_gb": vm.get("provisioned_gb"), "cluster": vm.get("cluster"),
            "datastore": None, "portgroup": None, "vlan": None,
            "source": "vApp product", "notes": vm.get("appliance_vendor"),
        })
    return out


# ── main ─────────────────────────────────────────────────────────────────
SRC_VCENTER = None  # stamped into every row for provenance
RUN_STARTED = None  # discovery start (UTC); names the run folder + collected_at


def write(outdir, name, data):
    if isinstance(data, dict):
        data = {"source_vcenter": SRC_VCENTER, **data}
    else:
        data = [{"source_vcenter": SRC_VCENTER, **row} for row in data]
    path = os.path.join(outdir, name)
    with open(path, "w") as f:
        json.dump(data, f, indent=2, default=str)
    n = 1 if isinstance(data, dict) else len(data)
    print(f"  {name:24} {n}")


def cw(outdir, name, fn, empty=None):
    """Collect (fn) + write, but never let one category abort the whole run.

    On failure the category is written with `empty` (default []) and a warning is
    logged, so partial environments still produce a full, reviewable file set.
    Pass empty={} for the single-object files (e.g. vcenter.json) so a failure
    keeps the JSON shape consumers expect.
    """
    try:
        data = fn()
    except Exception as e:                                   # noqa: BLE001
        print(f"  ! {name}: {type(e).__name__}: {e} — wrote empty", file=sys.stderr)
        data = empty if empty is not None else []
    write(outdir, name, data)
    return data


# ── raw capture (whatever the API exposes; analyze later) ─────────────────
def _raw(obj, depth=0):
    """Best-effort serialize a pyVmomi value to plain JSON structures.

    DataObjects (config/summary/etc.) are expanded property-by-property;
    ManagedObject references are emitted as `Type:moid` strings and NOT
    followed, which keeps the dump bounded and avoids large server round-trips.
    """
    if obj is None or isinstance(obj, (str, int, float, bool)):
        return obj
    if depth > 60:
        return str(obj)
    if isinstance(obj, datetime):
        return obj.isoformat()
    if isinstance(obj, (list, tuple)):
        return [_raw(x, depth + 1) for x in obj]
    if isinstance(obj, vim.ManagedObject):       # reference only — do not recurse
        try:
            return f"{type(obj).__name__}:{obj._moId}"
        except Exception:                        # noqa: BLE001
            return str(obj)
    if hasattr(obj, "_GetPropertyList"):         # vmodl DataObject → dict
        d = {"_type": type(obj).__name__}
        for p in obj._GetPropertyList():
            try:
                val = getattr(obj, p.name)
            except Exception:                    # noqa: BLE001
                continue
            if val is None or (isinstance(val, (list, tuple)) and not val):
                continue
            d[p.name] = _raw(val, depth + 1)
        return d
    return str(obj)                              # enums and everything else


def _rawattr(obj, *path):
    """_raw(g(obj, *path)) but never raises — server-side property fetches on
    managed objects (e.g. vsanSystem.config) can fault; capture that, don't abort."""
    try:
        return _raw(g(obj, *path))
    except Exception as e:                       # noqa: BLE001
        return f"<error: {type(e).__name__}: {e}>"


def dump_raw(content, outdir):
    """Dump the full config/summary DataObjects of the major managed objects, plus
    focused extracts for subsystems that can't always be exercised in a given
    environment — **NVMe-over-TCP** and **vSAN** (see host_storage/host_vsan/
    cluster_vsan below). Best-effort; not consumed by the workbook.
    """
    rawdir = os.path.join(outdir, "raw")
    os.makedirs(rawdir, exist_ok=True)
    hosts = view(content, vim.HostSystem)
    clusters = view(content, vim.ClusterComputeResource)

    def dump(name, items, fields):
        out = []
        for mo in items:
            rec = {"source_vcenter": SRC_VCENTER,
                   "name": getattr(mo, "name", None),
                   "moref": f"{type(mo).__name__}:{mo._moId}"}
            for f in fields:
                rec[f] = _rawattr(mo, f)
            out.append(rec)
        with open(os.path.join(rawdir, name), "w") as fh:
            json.dump(out, fh, indent=2, default=str)
        print(f"  raw/{name:19} {len(out)}")

    def dump_rows(name, rows):
        with open(os.path.join(rawdir, name), "w") as fh:
            json.dump(rows, fh, indent=2, default=str)
        print(f"  raw/{name:19} {len(rows)}")

    dump("hosts.json", hosts, ["summary", "config", "hardware", "runtime"])
    dump("clusters.json", clusters, ["summary", "configurationEx"])
    dump("datastores.json", view(content, vim.Datastore),
         ["summary", "info", "host"])
    dump("vdswitches.json", view(content, vim.DistributedVirtualSwitch),
         ["config", "summary"])
    dump("resourcepools.json", view(content, vim.ResourcePool),
         ["summary", "config"])

    # ── focused extracts for hard-to-validate subsystems ──────────────────
    # Storage incl. NVMe-over-TCP: storageDevice carries hostBusAdapter,
    # scsiLun, scsiTopology, **nvmeTopology** (adapter→controller→namespace),
    # multipathInfo, plugStoreTopology — the full raw storage stack per host.
    dump_rows("host_storage.json", [{
        "source_vcenter": SRC_VCENTER, "host": h.name,
        "storage_device": _rawattr(h, "config", "storageDevice"),
        "iscsi_software_enabled": g(h, "config", "storageDevice",
                                    "softwareInternetScsiEnabled"),
    } for h in hosts])
    # vSAN host: config.vsanHostConfig + the dedicated vsanSystem.config MO.
    dump_rows("host_vsan.json", [{
        "source_vcenter": SRC_VCENTER, "host": h.name,
        "vsan_host_config": _rawattr(h, "config", "vsanHostConfig"),
        "vsan_system_config": _rawattr(h, "configManager", "vsanSystem", "config"),
    } for h in hosts])
    # vSAN cluster: configurationEx.vsanConfigInfo.
    dump_rows("cluster_vsan.json", [{
        "source_vcenter": SRC_VCENTER, "cluster": cl.name,
        "vsan_config": _rawattr(cl, "configurationEx", "vsanConfigInfo"),
    } for cl in clusters])
    # Full PCIe address→device map + the passthrough list (capable/enabled/active).
    dump_rows("host_pci.json", [{
        "source_vcenter": SRC_VCENTER, "host": h.name,
        "pci_devices": _rawattr(h, "hardware", "pciDevice"),
        "pci_passthru": _rawattr(h, "config", "pciPassthruInfo"),
    } for h in hosts])
    # vLCM desired image (cluster software spec) — present only when the cluster
    # is image-managed via vCenter (VCF may manage the image out-of-band → null).
    dump_rows("cluster_image.json", [{
        "source_vcenter": SRC_VCENTER, "cluster": cl.name,
        "desired_software_spec": _rawattr(cl, "configurationEx", "desiredSoftwareSpec"),
    } for cl in clusters])


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--host", default=os.environ.get("VC_FQDN"))
    ap.add_argument("--user", default=os.environ.get("VC_USER"))
    ap.add_argument("--password", default=os.environ.get("VC_PASS"))
    ap.add_argument("--env", default=os.environ.get("DISCOVERY_ENV"),
                    help="optional output subdir override (default: the vCenter FQDN)")
    ap.add_argument("--output", default="output",
                    help="output root (default ./output)")
    ap.add_argument("--insecure", dest="insecure", action="store_true", default=True,
                    help="skip TLS verification (default)")
    ap.add_argument("--verify-tls", dest="insecure", action="store_false",
                    help="enable TLS certificate verification")
    ap.add_argument("--no-raw", dest="raw", action="store_false", default=True,
                    help="skip the raw API dump (output/<vc>/raw/)")
    args = ap.parse_args()

    if not args.host:
        args.host = input("vCenter FQDN: ").strip()
    if not args.user:
        args.user = input("Username: ").strip()
    if not args.password:
        args.password = getpass.getpass("Password: ")
    # Output is auto-organized as <vcenter-fqdn>/<run-start-UTC>/ — the
    # per-run timestamp folder makes every run immutable (never overwritten).
    global SRC_VCENTER, RUN_STARTED
    SRC_VCENTER = args.host
    RUN_STARTED = datetime.now(timezone.utc)
    host_dir = args.env or re.sub(r"[^A-Za-z0-9._-]", "_", args.host)
    run_ts = RUN_STARTED.strftime("%Y-%m-%dT%H-%M-%SZ")

    ctx = ssl._create_unverified_context() if args.insecure else None
    print(f"[discover] connecting to {args.host} as {args.user}")
    si = SmartConnect(host=args.host, user=args.user, pwd=args.password, sslContext=ctx)
    try:
        content = si.RetrieveContent()
        outdir = os.path.join(args.output, host_dir, run_ts)
        os.makedirs(outdir, exist_ok=True)
        print(f"[discover] writing JSON into {outdir}")

        vc = cw(outdir, "vcenter.json", lambda: c_vcenter(content, args), empty={})
        cw(outdir, "vcenter_extensions.json", lambda: c_vcenter_extensions(content))
        cw(outdir, "datacenters.json", lambda: c_datacenters(content))
        cw(outdir, "clusters.json", lambda: c_clusters(content))
        cw(outdir, "hosts.json", lambda: c_hosts(content))
        cw(outdir, "host_pnics.json", lambda: c_host_pnics(content))
        cw(outdir, "host_vmks.json", lambda: c_host_vmks(content))
        cw(outdir, "host_netstacks.json", lambda: c_host_netstacks(content))
        cw(outdir, "host_advanced_options.json", lambda: c_host_advanced_options(content))
        cw(outdir, "host_software.json", lambda: c_host_software(content))
        cw(outdir, "host_vswitches.json", lambda: c_host_vswitches(content))
        cw(outdir, "vdswitches.json", lambda: c_vdswitches(content))
        cw(outdir, "portgroups.json", lambda: c_portgroups(content))
        cw(outdir, "datastores.json", lambda: c_datastores(content))
        cw(outdir, "host_hbas.json", lambda: c_host_hbas(content))
        cw(outdir, "storage_devices.json", lambda: c_storage_devices(content))
        cw(outdir, "storage_paths.json", lambda: c_storage_paths(content))
        cw(outdir, "iscsi_targets.json", lambda: c_iscsi_targets(content))
        cw(outdir, "vsan_diskgroups.json", lambda: c_vsan_diskgroups(content))
        cw(outdir, "resourcepools.json", lambda: c_resourcepools(content))
        cw(outdir, "drs_groups.json", lambda: c_drs_groups(content))
        cw(outdir, "drs_rules.json", lambda: c_drs_rules(content))
        cw(outdir, "folders.json", lambda: c_folders(content))
        disks, nics, snaps = [], [], []
        vms = cw(outdir, "vms.json", lambda: c_vms(content, disks, nics, snaps))
        write(outdir, "vm_disks.json", disks)
        write(outdir, "vm_nics.json", nics)
        write(outdir, "vm_snapshots.json", snaps)
        cw(outdir, "vvf_components.json",
           lambda: c_vvf_components(vms, vc) if isinstance(vc, dict) else [])
        if args.raw:
            print("[discover] raw API dump → raw/")
            try:
                dump_raw(content, outdir)
            except Exception as e:                          # noqa: BLE001
                print(f"  ! raw dump: {type(e).__name__}: {e}", file=sys.stderr)
        print("[discover] done")
    finally:
        Disconnect(si)


if __name__ == "__main__":
    sys.exit(main())
