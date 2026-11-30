# vm_protection_report.py

Inventories every VMware VM visible to every Cohesity cluster connected to Helios and reports whether each one is protected. The purpose is to find **VMs that exist in vCenter but are not being backed up**.

Authentication is **Helios-only** (API key). The script discovers every connected cluster and routes per-cluster calls through Helios. The key is stored in the OS keychain after the first run.

Required packages:
```bash
pip install requests openpyxl keyring
```

**Version:** 1.1

---

## Usage

```bash
# First run — prompts for Helios API key, saves to keychain:
python3 vm_protection_report.py

# One-time Helios key override (not saved):
python3 vm_protection_report.py --apikey <key>

# Only clusters whose Helios name contains "prod":
python3 vm_protection_report.py --cluster prod

# Ignore vCLS agent VMs and templates:
python3 vm_protection_report.py --exclude-name '^vCLS' --exclude-templates

# Only an exact tag name counts as an intentional exclusion (default: any tag containing "exclude"):
python3 vm_protection_report.py --exclude-tag '^backup_exclude$'

# Last Backup in local time instead of UTC:
python3 vm_protection_report.py --timezone America/Chicago

# Remove stored Helios API key:
python3 vm_protection_report.py --clear-credentials
```

Output file is created automatically as `vm_protection_report_v<ver>_YYYYMMDD_HHMMSS.xlsx` in the directory where the script is run.

---

## CLI Options

| Option | Description |
|--------|-------------|
| `--apikey` | Helios API key (optional — keychain used if omitted, or you will be prompted) |
| `--cluster` | Only process clusters whose Helios name contains this text |
| `--output` | Output Excel filename |
| `--num-runs N` | Recent runs scanned per protection group to find each VM's last successful backup (default: `10`) |
| `--exclude-name REGEX` | Skip VMs whose name matches this regex (case-insensitive), e.g. `'^vCLS'` |
| `--exclude-tag REGEX` | Tag-name regex (case-insensitive) marking VMs intentionally left out of backup. Default: `exclude` (matches e.g. `backup_exclude`). Pass `''` to disable |
| `--exclude-templates` | Leave VM templates out of the report |
| `--timezone IANA_TZ` | Timezone for `Last Backup` (default: `UTC`) |
| `--clear-credentials` | Remove the stored Helios API key from the OS keychain and exit |
| `--ca-bundle PATH` | PEM CA bundle for TLS verification (corporate proxy / custom PKI) |
| `--insecure` | Disable TLS certificate verification — **not recommended** |

---

## Workbook Tabs

| Tab | Contents |
|-----|----------|
| **About** | Command, parameters, notes, field reference, APIs used |
| **Summary** | Total / Protected / Unprotected / Excluded (Tag) / Unprotected, Not Excluded VM counts per Cohesity cluster + vCenter, and a collection status per cluster (`OK`, `PARTIAL`, `SKIPPED`) |
| **Unprotected VMs** | The action list — one row per VM that **no** Cohesity cluster in the report protects |
| **VM Inventory** | One row per VM per Cohesity cluster (all VMs, protected and unprotected) |

All tabs are set to 130% zoom; data tabs have a frozen header and auto-filter. `Protection Status` is colour-coded (green = Protected, red = Unprotected).

---

## Report Fields (VM Inventory)

| Column | Description |
|--------|-------------|
| Cohesity Cluster | Cluster name as registered in Helios |
| vCenter | Registered VMware source (vCenter or standalone ESXi host) |
| Datacenter | vSphere datacenter (blank if not available) |
| ESXi Cluster | vSphere compute cluster. Blank for VMs on non-clustered hosts |
| ESXi Host | ESXi host, when the source tree exposes it |
| VM Name | Virtual machine name |
| Tags | vSphere tags as `Category: Tag`, semicolon-separated |
| Exclude Tag | `Yes` if any tag on the VM matches `--exclude-tag` (default: tag name contains `exclude`) |
| Protection Status | `Protected` / `Unprotected` on this Cohesity cluster |
| Protected On Any Cluster | `Yes` if any cluster in the report protects the same VM (matched on vCenter name + VM UUID) |
| Protection Group(s) | Protection group(s) backing up the VM |
| Policy | Protection policy name(s) |
| Last Backup | Start time of the most recent **successful** local snapshot within the runs scanned. Real Excel date/time |
| Days Since Last Backup | Age of `Last Backup` at report time |
| Last Run Status | Status of the VM in its most recent backup attempt |
| Power State | Power / connection state if reported by the cluster |
| Is Template | `Yes` if the object is a VM template |
| OS Type | Guest OS family |
| VM UUID | vSphere instance UUID |

The **Unprotected VMs** tab drops the per-cluster protection columns and adds `Seen By Cohesity Cluster(s)`.

---

## Reconciling unprotected VMs against exclude tags (Summary tab)

| Column | Meaning |
|--------|---------|
| Unprotected | VMs not protected on this cluster |
| Excluded (Tag) | VMs carrying an exclude tag — protected or not |
| Unprotected, Not Excluded | Unprotected VMs **without** an exclude tag. This is the real gap; `0` means every unprotected VM is an intentional exclusion |

`Unprotected = Excluded (Tag)` with `Unprotected, Not Excluded = 0` is the clean state. If `Excluded (Tag)` is larger than `Unprotected`, some exclude-tagged VMs are still being backed up — filter VM Inventory on `Exclude Tag = Yes` and `Protection Status = Protected`.

---

## How protection status is determined

A VM is `Protected` on a cluster if **any** of these is true:

1. It is in the cluster's protected-object list for its vCenter (`protectedObjects`).
2. It appears as an object in one of the last `--num-runs` runs of an active VMware protection group.
3. The source tree flags the VM node as protected (`protectedSourcesSummary.leavesCount > 0`) — this is what catches VMs covered by tag / folder auto-protect that have not run yet.

Otherwise it is `Unprotected`.

---

## Things to know

- **Same vCenter on several Cohesity clusters** produces one Inventory row per cluster. Use the *Unprotected VMs* tab (or filter `Protected On Any Cluster = No`) for the true gap list.
- **Protected but blank `Last Backup`** means no successful backup in the scanned window — worth investigating. Raise `--num-runs` for groups that run many times a day.
- **Inventory freshness** — the VM list is the cluster's last refresh of the vCenter source, not a live vCenter query. Very recently created VMs may be missing.
- **Skipped clusters** (disconnected from Helios, or source tree fetch failed) are listed on the Summary tab and printed at the end of the run. Their VMs are not in the report.
- **Replicated-in (inactive) protection groups** are ignored; a replica copy on a DR cluster does not count as protection there.
- vCLS agent VMs and templates are included by default — exclude with `--exclude-name '^vCLS'` / `--exclude-templates`.

---

## APIs Used

| API | Endpoint | Purpose |
|-----|----------|---------|
| Helios | `GET /mcm/clusters/connectionStatus` | Discover connected clusters |
| v1 | `GET /irisservices/api/v1/public/protectionSources?environments=kVMware` | VMware hierarchy, VMs, tags |
| v1 | `GET /irisservices/api/v1/public/protectionSources/protectedObjects` | Protected VMs per vCenter with group and policy |
| v2 | `GET /v2/data-protect/protection-groups?environments=kVMware` | Active VMware protection groups |
| v2 | `GET /v2/data-protect/protection-groups/{id}/runs?includeObjectDetails=true` | Per-VM last backup time and status |

All per-cluster calls go to `helios.cohesity.com` with the `accessClusterId` header.

---

## Version History

| Version | Date | Changes |
|---------|------|---------|
| 1.1 | 2026-11-30 | feat: `--exclude-tag`; `Exclude Tag` column; Summary `Excluded (Tag)` and `Unprotected, Not Excluded` columns |
| 1.0 | 2026-11-26 | feat: initial release — VM protection coverage across all Helios-connected clusters |
