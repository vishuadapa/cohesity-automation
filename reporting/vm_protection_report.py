#!/usr/bin/env python3
# =============================================================================
# DISCLAIMER: This code is provided on a best-effort basis and is not in any
# way officially supported or sanctioned by Cohesity. The code is intentionally
# kept simple to retain value as example code. The code in this repository is
# provided as-is and the author accepts no liability for damages resulting
# from its use.
# =============================================================================
"""
vm_protection_report.py
-----------------------
Inventories every VMware VM visible to every Cohesity cluster connected to
Helios and reports whether each VM is protected, so VMs that exist in vCenter
but are NOT being backed up can be identified.

Authentication is Helios-only: one API key against helios.cohesity.com. The
script discovers every connected cluster, then routes per-cluster API calls
through Helios with the accessClusterId header.

Per cluster it collects:
  1. The VMware source tree (vCenter → Datacenter → ESXi cluster → host → VM,
     plus tags)                    GET /public/protectionSources
  2. The protected-object list per vCenter (group + policy per VM)
                                   GET /public/protectionSources/protectedObjects
  3. Recent runs of every VMware protection group (last backup per VM)
                                   GET /v2/data-protect/protection-groups[/{id}/runs]

Output is a single Excel workbook:
  About            — run info, field reference, APIs used
  Summary          — VM / protected / unprotected counts per cluster + vCenter
  Unprotected VMs  — one row per VM that is not protected on ANY cluster
  VM Inventory     — one row per VM per Cohesity cluster (all VMs)

Version history:
  1.0 (2026-11-26) — Initial release.
  1.1 (2026-11-30) — Exclude-tag awareness. VMs carrying a vSphere tag that
                     matches --exclude-tag (default: any tag containing
                     "exclude", e.g. backup_exclude) are flagged in a new
                     "Exclude Tag" column. Summary tab gains "Excluded (Tag)"
                     and "Unprotected, Not Excluded" columns so the
                     unprotected count can be reconciled against intentional
                     exclusions at a glance.

Usage:
  python3 vm_protection_report.py                       # key from keychain / prompt
  python3 vm_protection_report.py --apikey <key>
  python3 vm_protection_report.py --cluster prod-east   # name filter (substring)
  python3 vm_protection_report.py --exclude-name '^vCLS'
  python3 vm_protection_report.py --exclude-tag '^backup_exclude$'
  python3 vm_protection_report.py --ca-bundle /path/to/ca.pem
"""

__version__ = "1.1"

import argparse
import getpass
import os
import re
import sys
import time
from datetime import datetime, timezone
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import requests

HELIOS_HOST     = "helios.cohesity.com"
_KR_SVC_HELIOS  = "cohesity_helios"
_KR_USER_HELIOS = "apikey"

_verify = True   # overridden in main() via --insecure / --ca-bundle

_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")

STATUS_PROTECTED   = "Protected"
STATUS_UNPROTECTED = "Unprotected"

# Object snapshot statuses that count as a usable backup
_OK_STATUSES = {"kSuccessful", "kWarning", "Succeeded", "SucceededWithWarning"}


def _safe_cell(val):
    """Neutralise Excel formula injection from API-supplied strings."""
    if isinstance(val, str) and val and val[0] in _FORMULA_PREFIXES:
        return "'" + val
    return val


# ---------------------------------------------------------------------------
# Credential store  (OS keychain via keyring)
# ---------------------------------------------------------------------------

def _keyring_available() -> bool:
    try:
        import keyring          # noqa: F401
        return True
    except ImportError:
        return False


def get_api_key(cli_key: str = None) -> str:
    """
    Return the Helios API key. Priority:
      1. --apikey CLI argument (one-time use, not stored)
      2. Key stored in the OS keychain
      3. Interactive prompt — key is saved to keychain for future runs
    """
    if cli_key:
        return cli_key

    if _keyring_available():
        import keyring
        stored = keyring.get_password(_KR_SVC_HELIOS, _KR_USER_HELIOS)
        if stored:
            print("[*] Using Helios API key stored in system keychain.")
            return stored
        print("[*] No stored Helios API key found.")
    else:
        print("    NOTE: 'keyring' not installed — key will not be saved.")
        print("          Install with:  pip install keyring")

    key = getpass.getpass("    Enter Helios API key (will be saved to keychain): ").strip()
    if not key:
        print("ERROR: API key cannot be empty.")
        sys.exit(1)

    if _keyring_available():
        import keyring
        keyring.set_password(_KR_SVC_HELIOS, _KR_USER_HELIOS, key)
        print("[*] Helios API key saved to system keychain.")
    return key


def clear_stored_credentials():
    if not _keyring_available():
        print("ERROR: 'keyring' package not installed. Nothing to clear.")
        sys.exit(1)
    import keyring
    if keyring.get_password(_KR_SVC_HELIOS, _KR_USER_HELIOS):
        keyring.delete_password(_KR_SVC_HELIOS, _KR_USER_HELIOS)
        print("[*] Stored Helios API key removed from system keychain.")
    else:
        print("[*] No stored Helios API key found — nothing to clear.")


def default_output_path() -> str:
    """Auto-generate output path: <script_name>_v<ver>_YYYYMMDD_HHMMSS.xlsx in cwd."""
    timestamp   = datetime.now().strftime("%Y%m%d_%H%M%S")
    script_name = os.path.splitext(os.path.basename(__file__))[0]
    return os.path.join(os.getcwd(), f"{script_name}_v{__version__}_{timestamp}.xlsx")


# ---------------------------------------------------------------------------
# Helios plumbing
# ---------------------------------------------------------------------------

def helios_headers(api_key: str, cluster_id=None) -> dict:
    """'accessClusterId' routes the call to a specific Helios-connected cluster."""
    h = {
        "apiKey":       api_key,
        "Accept":       "application/json",
        "Content-Type": "application/json",
    }
    if cluster_id is not None:
        h["accessClusterId"] = str(cluster_id)
    return h


class ApiError(Exception):
    pass


def api_get(path: str, headers: dict, params: dict = None, timeout: int = 120,
            retries: int = 3):
    """
    GET https://helios.cohesity.com/<path> and return parsed JSON.
    Retries on connection errors, timeouts, 429 and 5xx. Raises ApiError
    (status code only — response bodies are never echoed) on final failure.
    """
    url = f"https://{HELIOS_HOST}/{path.lstrip('/')}"
    last = "unknown error"
    for attempt in range(1, retries + 1):
        try:
            r = requests.get(url, headers=headers, params=params,
                             verify=_verify, timeout=timeout)
            if r.status_code == 429 or r.status_code >= 500:
                last = f"HTTP {r.status_code}"
            elif r.status_code >= 400:
                raise ApiError(f"HTTP {r.status_code}")
            else:
                return r.json() if r.content else {}
        except requests.exceptions.SSLError as e:
            raise ApiError(f"TLS verification failed ({type(e).__name__}) — "
                           f"see --ca-bundle") from None
        except (requests.exceptions.ConnectionError,
                requests.exceptions.Timeout) as e:
            last = type(e).__name__
        except ValueError:
            raise ApiError("response was not valid JSON") from None
        if attempt < retries:
            time.sleep(2 * attempt)
    raise ApiError(last)


def get_helios_clusters(api_key: str, filter_name: str = None) -> list:
    """
    Return the raw Helios cluster list.
    Endpoint: GET /mcm/clusters/connectionStatus
    """
    try:
        clusters = api_get("mcm/clusters/connectionStatus", helios_headers(api_key),
                           timeout=30)
    except ApiError as e:
        print(f"ERROR: Could not list Helios clusters ({e}). "
              f"Check your API key and network/VPN.")
        sys.exit(1)

    if not isinstance(clusters, list):
        clusters = clusters.get("clusterList", [])

    if filter_name:
        clusters = [c for c in clusters
                    if filter_name.lower() in (c.get("name") or "").lower()]
        if not clusters:
            print(f"ERROR: No cluster found matching '{filter_name}'")
            sys.exit(1)

    clusters.sort(key=lambda c: (c.get("name") or "").lower())
    print(f"[+] Helios: found {len(clusters)} cluster(s)")
    return clusters


# ---------------------------------------------------------------------------
# VMware source tree
# ---------------------------------------------------------------------------

def get_vmware_sources(headers: dict) -> list:
    """
    Fetch the full VMware source hierarchy (one root node per registered
    vCenter / standalone ESXi host).
    Endpoint: GET /irisservices/api/v1/public/protectionSources?environments=kVMware
    """
    data = api_get("irisservices/api/v1/public/protectionSources", headers,
                   params={"environments": "kVMware"}, timeout=600)
    return data if isinstance(data, list) else []


def _leaves(summary) -> int:
    return sum(int(s.get("leavesCount") or 0) for s in (summary or []))


def walk_vcenter(root: dict) -> list:
    """
    Flatten one vCenter tree into a list of VM dicts, carrying the
    datacenter / ESXi cluster / host context down from parent nodes.
    Iterative (explicit stack) so very deep folder trees cannot hit the
    Python recursion limit.
    """
    root_src     = root.get("protectionSource") or {}
    vcenter_name = root_src.get("name", "")
    vcenter_id   = root_src.get("id")

    vms      = {}    # source id → vm dict
    tag_cats = {}    # tag source id → category name

    stack = [(root, {"datacenter": "", "cluster": "", "host": ""}, "")]
    while stack:
        node, ctx, tag_cat = stack.pop()
        src   = node.get("protectionSource") or {}
        vmw   = src.get("vmWareProtectionSource") or {}
        ntype = vmw.get("type", "")
        name  = src.get("name", "")

        if ntype == "kDatacenter":
            ctx = dict(ctx, datacenter=name)
        elif ntype == "kClusterComputeResource":
            ctx = dict(ctx, cluster=name)
        elif ntype in ("kHostSystem", "kStandaloneHost"):
            ctx = dict(ctx, host=name)
        elif ntype == "kComputeResource" and not ctx["host"]:
            # Non-clustered ESXi host: the compute resource carries the host name
            ctx = dict(ctx, host=name)
        elif ntype == "kTagCategory":
            tag_cat = name
        elif ntype == "kTag":
            if src.get("id") is not None:
                tag_cats[src["id"]] = tag_cat
        elif ntype == "kVirtualMachine":
            vm_id = src.get("id")
            prev  = vms.get(vm_id)
            # A VM can appear more than once in the tree; keep the entry
            # with the richest placement context.
            if prev is None or (not prev["esxi_cluster"] and ctx["cluster"]):
                vms[vm_id] = {
                    "source_id":    vm_id,
                    "vcenter":      vcenter_name,
                    "vcenter_id":   vcenter_id,
                    "datacenter":   ctx["datacenter"],
                    "esxi_cluster": ctx["cluster"],
                    "esxi_host":    ctx["host"],
                    "vm_name":      name,
                    "vm_uuid":      (vmw.get("id") or {}).get("uuid", ""),
                    "_tags":        vmw.get("tagAttributes") or [],
                    "power_state":  _strip_k(vmw.get("powerState")
                                             or vmw.get("connectionState") or ""),
                    "is_template":  "Yes" if vmw.get("isVmTemplate") else "No",
                    "os_type":      _strip_k(vmw.get("hostType") or ""),
                    "_tree_protected": _leaves(node.get("protectedSourcesSummary")) > 0,
                }

        for child in node.get("nodes") or []:
            stack.append((child, ctx, tag_cat))

    # Resolve tags to "Category: Tag" now that every kTag node has been seen
    for vm in vms.values():
        labels = []
        vm["tag_names"] = []
        for t in vm.pop("_tags"):
            tname = t.get("name") or ""
            if not tname:
                continue
            vm["tag_names"].append(tname)
            cat = tag_cats.get(t.get("id"), "")
            labels.append(f"{cat}: {tname}" if cat else tname)
        vm["tags"] = "; ".join(sorted(set(labels), key=str.lower))
    return list(vms.values())


def _strip_k(val: str) -> str:
    """kPoweredOn → PoweredOn"""
    return val[1:] if isinstance(val, str) and len(val) > 1 and val[0] == "k" \
        and val[1].isupper() else (val or "")


# ---------------------------------------------------------------------------
# Protection data
# ---------------------------------------------------------------------------

def get_protected_objects(headers: dict, vcenter_id) -> dict:
    """
    Return {vm source id: {"groups": set, "policies": set}} for one vCenter.
    Endpoint: GET /irisservices/api/v1/public/protectionSources/protectedObjects
    """
    data = api_get("irisservices/api/v1/public/protectionSources/protectedObjects",
                   headers, params={"environment": "kVMware", "id": vcenter_id},
                   timeout=300)
    out = {}
    for obj in data if isinstance(data, list) else []:
        sid = (obj.get("protectionSource") or {}).get("id")
        if sid is None:
            continue
        entry = out.setdefault(sid, {"groups": set(), "policies": set()})
        for j in obj.get("protectionJobs") or []:
            if j.get("name"):
                entry["groups"].add(j["name"])
        for p in obj.get("protectionPolicies") or []:
            if p.get("name"):
                entry["policies"].add(p["name"])
    return out


def get_vmware_groups(headers: dict) -> list:
    """
    Active, non-deleted VMware protection groups on the cluster.
    Endpoint: GET /v2/data-protect/protection-groups
    """
    data = api_get("v2/data-protect/protection-groups", headers,
                   params={"environments": "kVMware", "isDeleted": "false",
                           "isActive": "true", "includeTenants": "true"})
    return data.get("protectionGroups") or []


def get_last_backups(headers: dict, groups: list, num_runs: int) -> tuple:
    """
    Scan the most recent `num_runs` runs of each group and return
      ({vm source id: {"last_ok_usecs", "last_status", "last_attempt_usecs",
                       "groups": set}}, failed_group_count)
    Endpoint: GET /v2/data-protect/protection-groups/{id}/runs
    """
    info   = {}
    failed = 0
    for i, g in enumerate(groups, start=1):
        gname = g.get("name", "")
        print(f"      [{i}/{len(groups)}] runs: {gname}")
        try:
            data = api_get(f"v2/data-protect/protection-groups/{g.get('id')}/runs",
                           headers,
                           params={"numRuns": num_runs,
                                   "includeObjectDetails": "true",
                                   "excludeNonRestorableRuns": "false",
                                   "includeTenants": "true"},
                           timeout=300)
        except ApiError as e:
            failed += 1
            print(f"      WARNING: could not fetch runs for '{gname}' ({e})")
            continue

        for run in data.get("runs") or []:
            run_local = run.get("localBackupInfo") or {}
            for o in run.get("objects") or []:
                oid = (o.get("object") or {}).get("id")
                if oid is None:
                    continue
                snap   = (o.get("localSnapshotInfo") or {}).get("snapshotInfo") or {}
                status = snap.get("status") or ""
                start  = snap.get("startTimeUsecs") or run_local.get("startTimeUsecs") or 0
                if not status and not start:
                    continue     # object listed but no local backup task
                e = info.setdefault(oid, {"last_ok_usecs": 0, "last_status": "",
                                          "last_attempt_usecs": 0, "groups": set()})
                e["groups"].add(gname)
                if start >= e["last_attempt_usecs"]:
                    e["last_attempt_usecs"] = start
                    e["last_status"]        = _strip_k(status)
                if status in _OK_STATUSES and start > e["last_ok_usecs"]:
                    e["last_ok_usecs"] = start
    return info, failed


# ---------------------------------------------------------------------------
# Per-cluster collection
# ---------------------------------------------------------------------------

def collect_cluster(api_key: str, cluster: dict, num_runs: int, tz,
                    exclude_re, include_templates: bool,
                    exclude_tag_re=None) -> tuple:
    """Return (rows, notes) for one cluster. Raises ApiError if the tree fetch fails."""
    cname   = cluster.get("name", "Unknown")
    headers = helios_headers(api_key, cluster.get("clusterId"))
    notes   = []

    print("    Fetching VMware source tree ...")
    roots = get_vmware_sources(headers)
    if not roots:
        return [], ["No VMware sources registered"]

    vms = []
    protected_objs = {}
    for root in roots:
        src = root.get("protectionSource") or {}
        found = walk_vcenter(root)
        print(f"    vCenter {src.get('name', '?')}: {len(found)} VM(s)")
        vms.extend(found)
        try:
            protected_objs.update(get_protected_objects(headers, src.get("id")))
        except ApiError as e:
            notes.append(f"protectedObjects failed for {src.get('name', '?')} ({e})")
            print(f"    WARNING: protectedObjects lookup failed ({e})")

    backups = {}
    try:
        groups = get_vmware_groups(headers)
        print(f"    Found {len(groups)} VMware protection group(s)")
        backups, failed = get_last_backups(headers, groups, num_runs)
        if failed:
            notes.append(f"Runs unavailable for {failed} protection group(s)")
    except ApiError as e:
        notes.append(f"Protection groups lookup failed ({e})")
        print(f"    WARNING: protection groups lookup failed ({e})")

    now_usecs = int(time.time() * 1_000_000)
    rows = []
    for vm in vms:
        if exclude_re and exclude_re.search(vm["vm_name"]):
            continue
        if not include_templates and vm["is_template"] == "Yes":
            continue
        sid = vm["source_id"]
        po  = protected_objs.get(sid)
        bk  = backups.get(sid)

        protected = vm.pop("_tree_protected") or bool(po) or bool(bk)
        groups_set   = set(po["groups"] if po else ()) | set(bk["groups"] if bk else ())
        last_ok      = bk["last_ok_usecs"] if bk else 0

        vm.update({
            "cohesity_cluster":  cname,
            "excluded":          "Yes" if _has_exclude_tag(vm, exclude_tag_re) else "No",
            "status":            STATUS_PROTECTED if protected else STATUS_UNPROTECTED,
            "groups":            "; ".join(sorted(groups_set, key=str.lower)),
            "policies":          "; ".join(sorted(po["policies"], key=str.lower)) if po else "",
            "last_backup":       _usecs_to_dt(last_ok, tz),
            "days_since":        round((now_usecs - last_ok) / 86_400_000_000, 1)
                                 if last_ok else None,
            "last_run_status":   bk["last_status"] if bk else "",
        })
        rows.append(vm)
    return rows, notes


def _has_exclude_tag(vm: dict, exclude_tag_re) -> bool:
    """True if any tag name on the VM (the tag itself, not its category) matches."""
    return bool(exclude_tag_re) and any(
        exclude_tag_re.search(t) for t in vm.get("tag_names") or ())


def _usecs_to_dt(usecs: int, tz):
    """Microsecond epoch → naive datetime in the report timezone (Excel-sortable)."""
    if not usecs:
        return None
    return (datetime.fromtimestamp(usecs / 1_000_000, tz=timezone.utc)
            .astimezone(tz).replace(tzinfo=None, microsecond=0))


def _vm_key(row: dict) -> tuple:
    """Identity of a VM across Cohesity clusters (same vCenter registered twice)."""
    return (row["vcenter"].lower(), row["vm_uuid"] or row["vm_name"].lower())


def mark_cross_cluster(rows: list):
    """Set 'protected_anywhere' / 'protected_on' on every row."""
    protected_on = {}
    for r in rows:
        if r["status"] == STATUS_PROTECTED:
            protected_on.setdefault(_vm_key(r), set()).add(r["cohesity_cluster"])
    for r in rows:
        on = protected_on.get(_vm_key(r), set())
        r["protected_anywhere"] = "Yes" if on else "No"
        r["protected_on"]       = "; ".join(sorted(on, key=str.lower))


def unprotected_everywhere(rows: list) -> list:
    """One row per VM that no cluster protects; lists every cluster that sees it."""
    merged = {}
    for r in rows:
        if r["protected_anywhere"] == "Yes":
            continue
        k = _vm_key(r)
        if k not in merged:
            merged[k] = dict(r, _seen={r["cohesity_cluster"]})
        else:
            merged[k]["_seen"].add(r["cohesity_cluster"])
    out = []
    for m in merged.values():
        m["seen_by"] = "; ".join(sorted(m.pop("_seen"), key=str.lower))
        out.append(m)
    return out


# ---------------------------------------------------------------------------
# Excel output
# ---------------------------------------------------------------------------

GREEN = "70AD47"
WHITE = "FFFFFF"

INVENTORY_COLUMNS = [
    ("Cohesity Cluster",          "cohesity_cluster"),
    ("vCenter",                   "vcenter"),
    ("Datacenter",                "datacenter"),
    ("ESXi Cluster",              "esxi_cluster"),
    ("ESXi Host",                 "esxi_host"),
    ("VM Name",                   "vm_name"),
    ("Tags",                      "tags"),
    ("Exclude Tag",               "excluded"),
    ("Protection Status",         "status"),
    ("Protected On Any Cluster",  "protected_anywhere"),
    ("Protection Group(s)",       "groups"),
    ("Policy",                    "policies"),
    ("Last Backup",               "last_backup"),
    ("Days Since Last Backup",    "days_since"),
    ("Last Run Status",           "last_run_status"),
    ("Power State",               "power_state"),
    ("Is Template",               "is_template"),
    ("OS Type",                   "os_type"),
    ("VM UUID",                   "vm_uuid"),
]

UNPROTECTED_COLUMNS = [
    ("vCenter",                   "vcenter"),
    ("Datacenter",                "datacenter"),
    ("ESXi Cluster",              "esxi_cluster"),
    ("ESXi Host",                 "esxi_host"),
    ("VM Name",                   "vm_name"),
    ("Tags",                      "tags"),
    ("Exclude Tag",               "excluded"),
    ("Protection Status",         "status"),
    ("Seen By Cohesity Cluster(s)", "seen_by"),
    ("Power State",               "power_state"),
    ("Is Template",               "is_template"),
    ("OS Type",                   "os_type"),
    ("VM UUID",                   "vm_uuid"),
]

_FIELD_REF = [
    ("Cohesity Cluster", "Cluster name as registered in Helios",
     "name", "GET /mcm/clusters/connectionStatus"),
    ("vCenter", "Registered VMware source (vCenter or standalone ESXi host)",
     "[root].protectionSource.name", "GET /public/protectionSources"),
    ("Datacenter", "vSphere datacenter containing the VM (blank if not available)",
     "ancestor node of type kDatacenter", "GET /public/protectionSources"),
    ("ESXi Cluster", "vSphere compute cluster. Blank for VMs on non-clustered hosts",
     "ancestor node of type kClusterComputeResource", "GET /public/protectionSources"),
    ("ESXi Host", "ESXi host the VM is placed on, when the tree exposes it",
     "ancestor node of type kHostSystem / kComputeResource", "GET /public/protectionSources"),
    ("VM Name", "Virtual machine name", "protectionSource.name",
     "GET /public/protectionSources"),
    ("Tags", "vSphere tags on the VM as 'Category: Tag', semicolon-separated",
     "vmWareProtectionSource.tagAttributes[].name (+ kTagCategory parent)",
     "GET /public/protectionSources"),
    ("Exclude Tag",
     "Yes if any of the VM's tags matches the --exclude-tag pattern (default: tag "
     "name contains 'exclude', e.g. backup_exclude) — i.e. the VM is intentionally "
     "left out of backup", "Computed from Tags", "Computed"),
    ("Protection Status",
     "Protected if the VM is in the cluster's protected-object list, appears in a "
     "recent protection group run, or the source tree flags it as protected. "
     "Otherwise Unprotected.",
     "protectedObjects[] / runs[].objects[] / protectedSourcesSummary[].leavesCount",
     "All three per-cluster endpoints"),
    ("Protected On Any Cluster",
     "Yes if any Cohesity cluster in this report protects the same VM "
     "(matched on vCenter name + VM UUID)", "Computed", "Computed"),
    ("Protection Group(s)", "Protection group(s) backing up the VM",
     "protectionJobs[].name / protectionGroups[].name",
     "GET /public/protectionSources/protectedObjects, GET /v2/data-protect/protection-groups"),
    ("Policy", "Protection policy name(s)", "protectionPolicies[].name",
     "GET /public/protectionSources/protectedObjects"),
    ("Last Backup",
     "Start time of the most recent successful local snapshot of the VM, within "
     "the runs scanned (--num-runs). Blank = no successful backup in that window.",
     "runs[].objects[].localSnapshotInfo.snapshotInfo.startTimeUsecs",
     "GET /v2/data-protect/protection-groups/{id}/runs"),
    ("Days Since Last Backup", "Age of Last Backup at report time", "Computed", "Computed"),
    ("Last Run Status", "Status of the VM in its most recent backup attempt",
     "runs[].objects[].localSnapshotInfo.snapshotInfo.status",
     "GET /v2/data-protect/protection-groups/{id}/runs"),
    ("Power State", "Power / connection state if reported by the cluster",
     "vmWareProtectionSource.powerState | connectionState", "GET /public/protectionSources"),
    ("Is Template", "Yes if the object is a VM template",
     "vmWareProtectionSource.isVmTemplate", "GET /public/protectionSources"),
    ("OS Type", "Guest OS family", "vmWareProtectionSource.hostType",
     "GET /public/protectionSources"),
    ("VM UUID", "vSphere instance UUID", "vmWareProtectionSource.id.uuid",
     "GET /public/protectionSources"),
    ("Seen By Cohesity Cluster(s)",
     "(Unprotected VMs tab) every cluster whose registered vCenter contains the VM",
     "Computed", "Computed"),
]

_API_REF = [
    ("Helios", "GET /mcm/clusters/connectionStatus", "Helios (no cluster routing)",
     "Discover clusters connected to Helios"),
    ("v1", "GET /irisservices/api/v1/public/protectionSources?environments=kVMware",
     "accessClusterId header", "VMware hierarchy: vCenter, datacenter, cluster, host, VM, tags"),
    ("v1", "GET /irisservices/api/v1/public/protectionSources/protectedObjects",
     "accessClusterId header", "Protected VMs per vCenter with group and policy names"),
    ("v2", "GET /v2/data-protect/protection-groups?environments=kVMware",
     "accessClusterId header", "List active VMware protection groups"),
    ("v2", "GET /v2/data-protect/protection-groups/{id}/runs?includeObjectDetails=true",
     "accessClusterId header", "Per-VM last backup time and status"),
]


def _set_zoom(ws):
    try:
        ws.sheet_view.zoomScale = 130
    except Exception:
        pass


def _write_table(ws, columns: list, rows: list, status_key: str = "status"):
    """Header + data rows with green header, status colouring, filter, autofit."""
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill(fill_type="solid", fgColor=GREEN)
    red_fill  = PatternFill(fill_type="solid", fgColor="F8CBAD")
    ok_fill   = PatternFill(fill_type="solid", fgColor="C6EFCE")
    left      = Alignment(horizontal="left", vertical="center")

    for ci, (label, _) in enumerate(columns, start=1):
        c = ws.cell(1, ci, label)
        c.font      = Font(bold=True, color=WHITE)
        c.fill      = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")

    keys       = [k for _, k in columns]
    status_col = keys.index(status_key) + 1 if status_key in keys else None
    widths     = [len(label) + 4 for label, _ in columns]

    for ri, r in enumerate(rows, start=2):
        for ci, k in enumerate(keys, start=1):
            v = r.get(k)
            c = ws.cell(ri, ci, _safe_cell(v) if isinstance(v, str) else v)
            c.alignment = left
            if isinstance(v, datetime):
                c.number_format = "yyyy-mm-dd hh:mm:ss"
                vlen = 19
            else:
                vlen = len(str(v)) if v is not None else 0
            if vlen + 2 > widths[ci - 1]:
                widths[ci - 1] = vlen + 2
        if status_col:
            ws.cell(ri, status_col).fill = (
                ok_fill if r.get(status_key) == STATUS_PROTECTED else red_fill)

    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = min(w, 60)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(ws.max_row, 1)}"
    _set_zoom(ws)


def _sheet_summary(wb, rows: list, cluster_results: list):
    from openpyxl.styles import Font

    ws = wb.create_sheet("Summary")
    columns = [
        ("Cohesity Cluster", "cluster"), ("vCenter", "vcenter"),
        ("Total VMs", "total"), ("Protected", "protected"),
        ("Unprotected", "unprotected"),
        ("Excluded (Tag)", "excluded"),
        ("Unprotected, Not Excluded", "unprot_not_excl"),
        ("Unprotected On Every Cluster", "unprot_all"),
        ("% Protected", "pct"), ("Collection Status", "note"),
    ]
    agg = {}
    for r in rows:
        a = agg.setdefault((r["cohesity_cluster"], r["vcenter"]),
                           {"total": 0, "protected": 0, "unprot_all": 0,
                            "excluded": 0, "unprot_not_excl": 0})
        a["total"] += 1
        if r["status"] == STATUS_PROTECTED:
            a["protected"] += 1
        elif r["excluded"] != "Yes":
            a["unprot_not_excl"] += 1
        if r["excluded"] == "Yes":
            a["excluded"] += 1
        if r["protected_anywhere"] == "No":
            a["unprot_all"] += 1

    table = []
    for res in cluster_results:
        keys = sorted(k for k in agg if k[0] == res["name"])
        note = res["note"]
        if not keys:
            table.append({"cluster": res["name"], "vcenter": "", "note": note})
        for k in keys:
            a = agg[k]
            table.append({
                "cluster": k[0], "vcenter": k[1], "total": a["total"],
                "protected": a["protected"],
                "unprotected": a["total"] - a["protected"],
                "excluded": a["excluded"],
                "unprot_not_excl": a["unprot_not_excl"],
                "unprot_all": a["unprot_all"],
                "pct": round(100 * a["protected"] / a["total"], 1) if a["total"] else None,
                "note": note,
            })
    _write_table(ws, columns, table, status_key="")

    # Totals row — unique VMs are counted on the Unprotected VMs tab instead
    tr = ws.max_row + 2
    ws.cell(tr, 1, "Total (rows; a VM seen by two clusters counts twice)").font = Font(bold=True)
    for ci, key in ((3, "total"), (4, "protected"), (5, "unprotected"),
                    (6, "excluded"), (7, "unprot_not_excl")):
        ws.cell(tr, ci, sum(t.get(key) or 0 for t in table)).font = Font(bold=True)


def _sheet_about(wb, meta: dict):
    """'About' sheet at position 0: run info, field reference, API reference."""
    from openpyxl.styles import Font, PatternFill, Alignment

    ws    = wb.create_sheet(title="About", index=0)
    fill  = PatternFill(fill_type="solid", fgColor=GREEN)
    wrap  = Alignment(wrap_text=True, vertical="top")
    state = {"row": 1}

    def _banner(text, size):
        r = state["row"]
        c = ws.cell(r, 1, text)
        c.font      = Font(bold=True, size=size, color=WHITE)
        c.fill      = fill
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws.merge_cells(f"A{r}:D{r}")
        ws.row_dimensions[r].height = 20
        state["row"] += 1

    def _section(text):
        state["row"] += 1
        _banner(text, 11)

    def _header_row(labels):
        for ci, h in enumerate(labels, start=1):
            c = ws.cell(state["row"], ci, h)
            c.font      = Font(bold=True, color=WHITE)
            c.fill      = fill
            c.alignment = Alignment(horizontal="center")
        state["row"] += 1

    def _line(values, bold_first=False):
        for ci, v in enumerate(values, start=1):
            c = ws.cell(state["row"], ci, _safe_cell(v) if isinstance(v, str) else v)
            c.alignment = wrap
            if bold_first and ci == 1:
                c.font = Font(bold=True)
        state["row"] += 1

    def _merged(text, height):
        r = state["row"]
        ws.cell(r, 1, text).alignment = wrap
        ws.merge_cells(f"A{r}:D{r}")
        ws.row_dimensions[r].height = height
        state["row"] += 1

    _banner(f"VM Protection Report  v{__version__}  —  Run Information", 13)

    _section("Command")
    _merged(meta["command"], 18)

    _section("Parameters")
    for k, v in [
        ("Script Version",      __version__),
        ("Generated",           meta["generated"]),
        ("Timezone",            meta["tz_name"]),
        ("Cluster Filter",      meta["cluster_filter"]),
        ("Runs Scanned / Group", meta["num_runs"]),
        ("Exclude Name Regex",  meta["exclude"]),
        ("Exclude Tag Regex",   meta["exclude_tag"]),
        ("Templates Included",  meta["templates"]),
        ("Clusters Reported",   meta["clusters_ok"]),
        ("Clusters Skipped",    meta["clusters_skipped"]),
    ]:
        _line([k, v], bold_first=True)

    _section("Notes")
    _merged(
        "Unprotected VMs tab: one row per VM that NO Cohesity cluster in this report "
        "protects — this is the action list. VM Inventory tab: one row per VM per "
        "Cohesity cluster, so a vCenter registered on two clusters produces two rows "
        "per VM. 'Last Backup' is the most recent SUCCESSFUL local snapshot found in "
        "the last N runs of each protection group (N = Runs Scanned / Group); a "
        "Protected VM with a blank Last Backup has had no successful backup in that "
        "window and deserves attention. Inventory reflects each cluster's last "
        "vCenter source refresh, so very recently created VMs may be missing. "
        "Skipped clusters (see Summary) are not represented at all. "
        "Summary reconciliation: 'Excluded (Tag)' counts VMs carrying a tag that matches "
        "the Exclude Tag Regex (protected or not); 'Unprotected, Not Excluded' counts "
        "unprotected VMs WITHOUT such a tag and should be 0 when every unprotected VM is "
        "an intentional exclusion. If Excluded (Tag) is larger than Unprotected, some "
        "exclude-tagged VMs are still being backed up — filter VM Inventory on "
        "Exclude Tag = Yes and Protection Status = Protected.", 170)

    _section("Report Fields")
    _header_row(["Column Name", "Description", "Source Field Path", "API Endpoint"])
    for ref in _FIELD_REF:
        _line(ref, bold_first=True)

    _section("APIs Used")
    _header_row(["API", "Endpoint", "Routing", "Purpose"])
    for ref in _API_REF:
        _line(ref, bold_first=True)

    for col, width in (("A", 30), ("B", 70), ("C", 55), ("D", 60)):
        ws.column_dimensions[col].width = width
    _set_zoom(ws)


def write_excel(rows: list, cluster_results: list, output_file: str, meta: dict):
    try:
        from openpyxl import Workbook
    except ImportError:
        print("ERROR: openpyxl is required.  Install with:  pip install openpyxl")
        sys.exit(1)

    sort_key = lambda r: (r["vcenter"].lower(), r["datacenter"].lower(),      # noqa: E731
                          r["esxi_cluster"].lower(), r["vm_name"].lower())
    inventory   = sorted(rows, key=lambda r: (r["cohesity_cluster"].lower(),) + sort_key(r))
    unprotected = sorted(unprotected_everywhere(rows), key=sort_key)

    wb = Workbook()
    wb.remove(wb.active)
    _sheet_summary(wb, rows, cluster_results)
    _write_table(wb.create_sheet("Unprotected VMs"), UNPROTECTED_COLUMNS, unprotected)
    _write_table(wb.create_sheet("VM Inventory"), INVENTORY_COLUMNS, inventory)
    _sheet_about(wb, meta)

    wb.save(output_file)
    print(f"\n[+] Report saved to: {output_file}")
    print(f"    VM Inventory rows:            {len(inventory)}")
    print(f"    Unprotected on every cluster: {len(unprotected)}")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def parse_args():
    parser = argparse.ArgumentParser(
        description="VMware VM protection coverage report across all "
                    "Helios-connected Cohesity clusters (Excel).",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  First run — prompts for Helios API key, saves to keychain:
    python3 vm_protection_report.py

  One-time Helios key override (not saved):
    python3 vm_protection_report.py --apikey <key>

  Only clusters whose name contains 'prod':
    python3 vm_protection_report.py --cluster prod

  Ignore vSphere Cluster Services agent VMs:
    python3 vm_protection_report.py --exclude-name '^vCLS'

  Clear stored Helios API key:
    python3 vm_protection_report.py --clear-credentials
        """
    )
    parser.add_argument("--apikey", default=None,
                        help="Helios API key (optional — keychain used if omitted)")
    parser.add_argument("--cluster", default=None,
                        help="Only clusters whose Helios name contains this text")
    parser.add_argument("--output", default=None,
                        help="Output Excel filename (default: "
                             "vm_protection_report_v<ver>_YYYYMMDD_HHMMSS.xlsx in cwd)")
    parser.add_argument("--num-runs", dest="num_runs", type=int, default=10, metavar="N",
                        help="Recent runs to scan per protection group when looking "
                             "for each VM's last successful backup (default: 10)")
    parser.add_argument("--exclude-name", dest="exclude_name", default=None, metavar="REGEX",
                        help="Skip VMs whose name matches this regex (case-insensitive), "
                             "e.g. '^vCLS'")
    parser.add_argument("--exclude-tag", dest="exclude_tag", default="exclude",
                        metavar="REGEX",
                        help="Tag-name regex (case-insensitive) marking VMs that are "
                             "intentionally not backed up. Drives the 'Exclude Tag' and "
                             "Summary 'Excluded (Tag)' columns. Default: 'exclude' "
                             "(matches e.g. backup_exclude). Pass '' to disable.")
    parser.add_argument("--exclude-templates", dest="exclude_templates", action="store_true",
                        help="Leave VM templates out of the report")
    parser.add_argument("--timezone", default="UTC", metavar="IANA_TZ",
                        help="Timezone for Last Backup, e.g. America/Chicago (default: UTC)")
    parser.add_argument("--clear-credentials", action="store_true", dest="clear_creds",
                        help="Remove the stored Helios API key from the keychain and exit")
    parser.add_argument("--ca-bundle", dest="ca_bundle", default=None, metavar="PATH",
                        help="Path to CA bundle for TLS verification (e.g. corporate proxy cert)")
    parser.add_argument("--insecure", action="store_true",
                        help="Disable TLS certificate verification (NOT recommended)")
    return parser.parse_args()


def main():
    args = parse_args()

    global _verify
    if args.insecure:
        _verify = False
        print("=" * 65)
        print("  WARN: --insecure — TLS certificate validation DISABLED.")
        print("        Credentials and tokens may be intercepted (MITM).")
        print("=" * 65)
        try:
            import urllib3 as _u3
            _u3.disable_warnings(_u3.exceptions.InsecureRequestWarning)
        except ImportError:
            requests.packages.urllib3.disable_warnings()
    elif args.ca_bundle:
        _verify = args.ca_bundle

    if args.clear_creds:
        clear_stored_credentials()
        sys.exit(0)

    try:
        tz = ZoneInfo(args.timezone)
    except (ZoneInfoNotFoundError, ValueError):
        print(f"ERROR: Unknown timezone '{args.timezone}' (use an IANA name, "
              f"e.g. America/Chicago).")
        sys.exit(1)

    exclude_re = None
    if args.exclude_name:
        try:
            exclude_re = re.compile(args.exclude_name, re.IGNORECASE)
        except re.error as e:
            print(f"ERROR: Invalid --exclude-name regex: {e}")
            sys.exit(1)

    exclude_tag_re = None
    if args.exclude_tag:
        try:
            exclude_tag_re = re.compile(args.exclude_tag, re.IGNORECASE)
        except re.error as e:
            print(f"ERROR: Invalid --exclude-tag regex: {e}")
            sys.exit(1)

    if args.num_runs < 1:
        print("ERROR: --num-runs must be at least 1.")
        sys.exit(1)

    output_path = args.output or default_output_path()
    print(f"\n[*] VM protection report  v{__version__}")
    print(f"[*] Output: {output_path}")

    api_key = get_api_key(args.apikey)
    print(f"[*] Helios mode — connecting to {HELIOS_HOST}")
    clusters = get_helios_clusters(api_key, filter_name=args.cluster)

    all_rows        = []
    cluster_results = []     # [{name, note}] — drives the Summary tab
    for c in clusters:
        cname = c.get("name", "Unknown")
        print(f"\n[*] Processing cluster: {cname} (id={c.get('clusterId')})")
        if c.get("connectedToCluster") is False:
            print("    SKIPPED: cluster is not currently connected to Helios")
            cluster_results.append({"name": cname, "ok": False,
                                    "note": "SKIPPED — not connected to Helios"})
            continue
        try:
            rows, notes = collect_cluster(api_key, c, args.num_runs, tz, exclude_re,
                                          include_templates=not args.exclude_templates,
                                          exclude_tag_re=exclude_tag_re)
        except ApiError as e:
            print(f"    SKIPPED: could not read VMware sources ({e})")
            cluster_results.append({"name": cname, "ok": False,
                                    "note": f"SKIPPED — source tree fetch failed ({e})"})
            continue
        all_rows.extend(rows)
        unprot = sum(1 for r in rows if r["status"] == STATUS_UNPROTECTED)
        print(f"    {len(rows)} VM(s), {unprot} unprotected on this cluster")
        cluster_results.append({"name": cname, "ok": True,
                                "note": "OK" if not notes else "PARTIAL — " + "; ".join(notes)})

    if not all_rows:
        print("\nNo VMware VMs found on any reachable cluster — no report written.")
        sys.exit(1)

    mark_cross_cluster(all_rows)

    skipped = [r["name"] for r in cluster_results if not r["ok"]]
    meta = {
        "command":          " ".join(_redact_argv(sys.argv)),
        "generated":        datetime.now(tz).strftime("%Y-%m-%d %H:%M:%S"),
        "tz_name":          args.timezone,
        "cluster_filter":   args.cluster or "(all clusters)",
        "num_runs":         args.num_runs,
        "exclude":          args.exclude_name or "(none)",
        "exclude_tag":      args.exclude_tag or "(disabled)",
        "templates":        "No" if args.exclude_templates else "Yes",
        "clusters_ok":      len(cluster_results) - len(skipped),
        "clusters_skipped": ", ".join(skipped) if skipped else "(none)",
    }
    write_excel(all_rows, cluster_results, output_path, meta)

    if skipped:
        print(f"\n[!] {len(skipped)} cluster(s) skipped — their VMs are NOT in this "
              f"report: {', '.join(skipped)}")


def _redact_argv(argv: list) -> list:
    """Never write the API key into the workbook's Command line."""
    out, hide = [], False
    for a in argv:
        if hide:
            out.append("***")
            hide = False
        elif a == "--apikey":
            out.append(a)
            hide = True
        elif a.startswith("--apikey="):
            out.append("--apikey=***")
        else:
            out.append(a)
    return out


if __name__ == "__main__":
    main()
