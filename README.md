# vSphere Discovery Kit

A small, **read-only** tool that collects an inventory of your VMware
vCenter / vSphere environment into a set of JSON files. You run it once and send
the result back to us — our architects use it as design input.

There are **two scripts that do exactly the same thing**; run **whichever one
fits your environment**:

- **`discover.py`** — needs only **Python 3.8+**
- **`Discover.ps1`** — needs only **PowerShell 7+** (uses VMware PowerCLI)

You do **not** need both. Pick one.

Either script can be run **directly** (the basic, recommended way — below) or,
if you'd rather not install Python / PowerShell, **inside a container you build
locally** (optional — see [Running in a container](#running-in-a-container-optional)).

---

## What it does

- Connects to your vCenter, reads the inventory (hosts, clusters, networking,
  storage, datastores, VMs, …) and writes one JSON file per category.
- **Read-only.** Only `Get` / `Query` / `Retrieve` calls are made — it never
  creates, changes, or deletes anything. A **Read-Only** vCenter role is enough.
- **No credentials are stored.** Only the vCenter FQDN is recorded in the
  output; the username and password are used in memory and then discarded.

## What you need

- A machine that can reach your vCenter over **HTTPS (TCP 443)**.
- A vCenter account with at least the **Read-only** role assigned at the top
  (vCenter) level so it can see the whole inventory.
- **Either** Python 3.8+ **or** PowerShell 7+ (see the two options below) —
  **or**, instead of either, a container engine (**Docker** or **Podman**) if
  you prefer the [container option](#running-in-a-container-optional).
- Internet access **on first run only** *(recommended)*: each script installs
  its one dependency automatically (and a container build downloads its base
  image + dependencies). If the machine is offline, install that dependency
  first — see [Offline machines](#offline-machines).

---

## Option A — Python

```bash
python3 discover.py
```

It prompts for the vCenter FQDN, username, and password (the password is
hidden). To skip the prompts:

```bash
python3 discover.py --host vcenter.example.com --user 'readonly@vsphere.local'
```

> On first run it automatically installs `pyvmomi` (the VMware Python SDK).

## Option B — PowerShell (PowerCLI)

```powershell
pwsh ./Discover.ps1
```

(On Windows you can also open PowerShell 7 and run `.\Discover.ps1`.) It prompts
the same way. To skip the prompts:

```powershell
./Discover.ps1 -VCenter vcenter.example.com -User 'readonly@vsphere.local'
```

> On first run it automatically installs **VMware PowerCLI** for your user
> account (no admin rights needed) — this can take a few minutes.

---

## Running in a container (optional)

If you'd rather not install Python or PowerShell on the machine, you can build a
**self-contained image on your own machine** ("end station") and run the
collector from there. The image bundles the script and its dependencies, so the
only thing you mount is a folder for the results.

Works with **Docker** or **Podman** — the commands are identical; just use
`podman` in place of `docker` if that's what you have. Run everything from
**inside this folder**:

```bash
cd customer-discovery
```

### Python image

Build once:

```bash
docker build -t vsphere-discovery-py -f containers/python/Containerfile .
```

Run (interactive — prompts for FQDN / user / password):

```bash
docker run --rm -it -v "$PWD/output:/out" vsphere-discovery-py
```

…or non-interactive:

```bash
docker run --rm -it -v "$PWD/output:/out" vsphere-discovery-py \
    --host vcenter.example.com --user 'readonly@vsphere.local'
```

### PowerCLI image

Build once (installs VMware PowerCLI — takes a few minutes):

```bash
docker build -t vsphere-discovery-pwsh -f containers/powercli/Containerfile .
```

Run:

```bash
docker run --rm -it -v "$PWD/output:/out" vsphere-discovery-pwsh \
    -VCenter vcenter.example.com -User 'readonly@vsphere.local'
```

### Notes for the container option

- The `-v "$PWD/output:/out"` part maps the container's `/out` to a local
  `output/` folder, so the results appear on your machine exactly as with the
  basic run. Zip and return that folder the same way.
- **Podman on SELinux** (RHEL / Fedora / Rocky): append `:Z` to the mount —
  `-v "$PWD/output:/out:Z"`.
- **On Linux**, files written through the mount may be owned by `root`. If you
  can't read/zip them as your user, fix ownership once with
  `sudo chown -R "$(id -u):$(id -g)" output`.
- **Windows**: in PowerShell `$PWD` works as shown; in `cmd.exe` use
  `-v "%cd%\output:/out"`.

---

## What a run looks like

```text
[discover] connecting to vcenter.example.com as readonly@vsphere.local
[discover] writing JSON into output/vcenter.example.com/2026-06-17T09-14-02Z
  vcenter.json               1
  clusters.json              2
  hosts.json                 8
  host_pnics.json           64
  host_vmks.json            40
  vdswitches.json            2
  portgroups.json           37
  datastores.json           12
  host_hbas.json            24
  storage_devices.json     180
  vms.json                 213
  vm_disks.json            260
  vm_nics.json             221
  ...
[discover] raw API dump -> raw/
[discover] done
```

The number after each filename is the count of items written. A run takes from
under a minute (small environment) to several minutes (hundreds of VMs).

## Where the results go

Everything is written under a per-vCenter, per-run folder. Re-running **never
overwrites** a previous run — each run gets its own UTC-timestamped folder:

```text
output/
└── vcenter.example.com/             <- your vCenter's FQDN
    └── 2026-06-17T09-14-02Z/        <- one folder per run (UTC start time)
        ├── vcenter.json
        ├── clusters.json
        ├── hosts.json
        ├── …  (~28 JSON files — see the table below)
        └── raw/                     <- extra raw API captures
```

## What's collected

| File(s) | Contents |
|---|---|
| `vcenter.json` | vCenter version / build |
| `vcenter_extensions.json` | Registered solutions (NSX, SRM / Live Recovery, VCF Operations, backup, …) |
| `datacenters.json`, `clusters.json` | Datacenters; clusters with HA / DRS / EVC / vSAN settings |
| `hosts.json` | ESXi hosts — CPU / RAM, vendor / model / serial, BIOS, DNS / NTP, BMC (iDRAC/iLO) |
| `host_pnics.json`, `host_vmks.json`, `host_netstacks.json` | Physical NICs; VMkernel ports + their services; per-host TCP/IP stacks |
| `host_vswitches.json`, `vdswitches.json`, `portgroups.json` | Standard & distributed switches; portgroups (VLAN, MTU, teaming, security) |
| `host_software.json`, `host_advanced_options.json` | Installed VIBs / driver versions; ESXi advanced settings |
| `datastores.json` | Datastores (VMFS / NFS / vSAN) with capacity and usage |
| `host_hbas.json`, `storage_devices.json`, `storage_paths.json`, `iscsi_targets.json` | Storage adapters (FC / iSCSI / NVMe), LUNs, multipath paths, iSCSI targets |
| `vsan_diskgroups.json` | vSAN disk groups (if vSAN is in use) |
| `resourcepools.json`, `folders.json` | Resource pools; inventory folder structure |
| `drs_groups.json`, `drs_rules.json` | DRS groups and affinity / anti-affinity rules |
| `vms.json`, `vm_disks.json`, `vm_nics.json`, `vm_snapshots.json` | VMs (sizing, guest OS, VMware Tools, IPs); virtual disks; NICs; snapshots |
| `vvf_components.json` | Management appliances overview (vCenter, NSX, …) |
| `raw/` | Unparsed API captures for deeper analysis (vSAN, NVMe-over-TCP, PCI, NIC / BMC firmware) |

## Sending the results back to us

1. Locate the latest run folder under `output/<your-vcenter>/`.
2. **Zip the `output/` folder** (or just that one run folder).
3. Return the zip over the secure channel we agreed on.

To produce a smaller package without the `raw/` captures, re-run with
`--no-raw` (Python) or `-NoRaw` (PowerShell).

---

## Notes & safety

- **Read-only / safe to run in production.** No write, power, or configuration
  calls are made.
- **The output is sensitive.** It contains IP addresses, hostnames, and
  inventory detail. Treat the zip accordingly and share it only over an agreed
  secure channel.
- **TLS certificates are not verified by default**, for convenience in
  environments with self-signed vCenter certificates. With the Python script you
  can enforce verification by adding `--verify-tls`.

### Offline machines

If the machine running the script has no internet access, pre-install the one
dependency first, then run the script:

- Python: `pip install pyvmomi`
- PowerShell: `Install-Module VMware.PowerCLI -Scope CurrentUser`

Building a container image also needs internet. For a fully offline target, build
the image on a connected machine, then transfer it:
`docker save vsphere-discovery-py | gzip > img.tgz`, copy it over, and
`docker load < img.tgz` on the offline machine before running.

### Troubleshooting

- **`Connection refused` / timeout** — the machine cannot reach vCenter on
  TCP 443. Check network / firewall, and that you used the vCenter FQDN (not an
  ESXi host).
- **`Login failed` / permission errors** — verify the username
  (e.g. `user@vsphere.local`) and that the account has the **Read-only** role at
  the vCenter level.
- **PowerShell won't run the script** — start PowerShell 7 and, if needed:
  `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass`, then re-run.
