# Reporting

Scripts that pull data from Cohesity clusters and generate Excel reports for operational reporting, capacity planning, and customer engagements.

**API:** Uses Cohesity v2 REST API endpoints. Supports direct cluster and Helios authentication.

## Scripts

| Script | README | Description | Auth |
|--------|--------|-------------|------|
| `protection_group_report.py` | [docs](protection_group_report.md) | Protection group run status, timing, object counts, data sizes, replication/archive status, storage consumed | Direct / Helios |
| `fortknox_vault_report.py` | [docs](fortknox_vault_report.md) | FortKnox (RPaaS) vault activity by protection group — transfer sizes, run status, vault expiry, object counts, vault storage consumed | Direct / Helios |
| `vm_protection_report.py` | [docs](vm_protection_report.md) | VMware VM inventory across all Helios clusters with protection status, tags, and last backup — identifies VMs in vCenter that are not protected | Helios |

---

## Common auth pattern

```bash
# Helios (all clusters):
python3 <script>.py --apikey <key>

# Helios (one cluster):
python3 <script>.py --apikey <key> --cluster <cluster-name>

# Direct cluster:
python3 <script>.py --cluster <ip> --username admin --domain LOCAL
```

---

## TLS / certificate options

All scripts support the following flags for environments with custom PKI or self-signed certificates:

| Flag | Description |
|------|-------------|
| `--ca-bundle PATH` | Path to a PEM-format CA bundle (`.pem`; extension does not matter, file must be PEM-encoded). Use for self-signed cluster certs or corporate HTTPS-inspection proxies |
| `--insecure` | Disable TLS certificate verification — **not recommended for production** |

**Example:**
```bash
python3 protection_group_report.py --days 30 --ca-bundle /path/to/ca.pem
python3 fortknox_vault_report.py --days 30 --ca-bundle /path/to/ca.pem
```
