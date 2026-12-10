# OneDrive Recycle Bin Cleaner

Permanently delete everything in [OneDrive for Business](https://www.microsoft.com/en-us/microsoft-365/onedrive/online-storage) recycle bins — both the first-stage "Recycle bin" and the second-stage "Deleted from end-user Recycle bin".

> **WARNING:** Deleted items **cannot be recovered** afterwards. Dry-run is the default to prevent accidental data loss.

## Features

- Supports multiple user sites in a single run
- Two-stage recycle bin cleanup (first-stage → second-stage)
- Dry-run mode by default — lists what would be deleted without making changes
- Batched deletion to avoid throttling errors on large bins
- Certificate-based or password-based authentication via Microsoft Entra ID (Azure AD)
- Certificate material can be fetched from HashiCorp Vault or loaded from local files
- Secrets (passphrases, passwords) are read from environment variables, never stored in JSON

## Installation

```bash
pip install -r requirements.txt
```

**Dependencies:**

| Package | Purpose |
|---|---|
| `Office365-REST-Python-Client` | Microsoft Graph / SharePoint API client |
| `hvac` | HashiCorp Vault Python client (required only for Vault-based auth) |

## Configuration

Copy `config_sample.json` to `config.json` and fill in the values.

### Example (Vault-based certificate auth)

```json
{
  "auth_method": "certificate",
  "tenant": "00000000-0000-0000-0000-000000000000",
  "client_id": "11111111-1111-1111-1111-111111111111",
  "site_urls": [
    "https://contoso-my.sharepoint.com/personal/jdoe_contoso_com"
  ],
  "certificate": {
    "vault": {
      "path": "onedrive/cleanup-cert",
      "url": "https://vault.example.com:8200",
      "kv": "secret",
      "token": "hvs.xxxxxxxxxxxxxxxx",
      "ca_path": "/etc/pki/vault-ca.pem"
    }
  }
}
```

### Example (File-based certificate auth)

```json
{
  "auth_method": "certificate",
  "tenant": "00000000-0000-0000-0000-000000000000",
  "client_id": "11111111-1111-1111-1111-111111111111",
  "site_urls": [
    "https://contoso-my.sharepoint.com/personal/jdoe_contoso_com",
    "https://contoso-my.sharepoint.com/personal/asmith_contoso_com"
  ],
  "certificate": {
    "key_path": "/path/to/private-key.pem",
    "cer_path": "/path/to/certificate.cer",
    "passphrase_env": "CERT_PASSPHRASE"
  }
}
```

### Example (Password-based auth)

```json
{
  "auth_method": "password",
  "tenant": "00000000-0000-0000-0000-000000000000",
  "client_id": "11111111-1111-1111-1111-111111111111",
  "site_urls": "https://contoso-my.sharepoint.com/personal/jdoe_contoso_com",
  "user_auth": {
    "username": "jdoe@contoso.com",
    "password_env": "ONEDRIVE_PASSWORD"
  }
}
```

### Config fields

| Field | Required | Description |
|---|---|---|
| `auth_method` | Yes | `"certificate"` or `"password"` |
| `tenant` | Yes | Microsoft Entra (Azure AD) tenant ID |
| `client_id` | Yes | App registration (client) ID |
| `site_urls` | Yes | Single URL (string) or multiple URLs (array) |
| `certificate` | For cert auth | Contains `vault` block **or** `key_path` + `cer_path` |
| `user_auth` | For password auth | Contains `username` and optionally `password_env` |

## Usage

```
# Dry run (lists what would be deleted)
python empty_onedrive_recycle_bin.py config.json

# Actually delete (asks you to type DELETE first)
python empty_onedrive_recycle_bin.py config.json --execute

# Actually delete, no prompt (for scheduled / automated jobs)
python empty_onedrive_recycle_bin.py config.json --execute --yes

# Vault server with a private CA
python empty_onedrive_recycle_bin.py config.json --vault-ca /path/to/ca.pem
```

### Command-line flags

| Flag | Description |
|---|---|
| `config` | Path to the JSON config file (required) |
| `--execute` | Actually delete items (without this, only a dry run) |
| `--yes` | Skip the confirmation prompt (use with `--execute`) |
| `--vault-ca` | Path to CA certificate for Vault server TLS |

## Security

- **Secrets are never stored in JSON.** Passphrases and passwords are read from environment variables named in the config (e.g. `CERT_PASSPHRASE`, `ONEDRIVE_PASSWORD`).
- **Vault certificate material** is held in memory only and never written to disk.
- When using file-based certificates, protect the private key file with strict permissions (`chmod 600`).
- The confirmation prompt (`--execute` without `--yes`) requires typing `DELETE` to prevent accidental deletion.

## License

[MIT License](LICENSE) — Copyright (c) 2024 LearningToPi
