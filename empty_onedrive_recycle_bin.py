#!/usr/bin/env python3
"""
Permanently delete everything in OneDrive for Business recycle bins
(first-stage "Recycle bin" and second-stage "Deleted from end-user Recycle bin").

WARNING: Deleted items cannot be recovered afterwards. Dry-run is the default.

Install:
    pip install Office365-REST-Python-Client

Usage:
    # Dry run (lists what would be deleted)
    python empty_onedrive_recycle_bin.py config.json

    # Vault server with a private CA (or set certificate.vault.ca_path in the JSON)
    python empty_onedrive_recycle_bin.py config.json --vault-ca /path/to/ca.pem

    # Actually delete (asks you to type DELETE first)
    python empty_onedrive_recycle_bin.py config.json --execute

    # Actually delete, no prompt (for scheduled jobs)
    python empty_onedrive_recycle_bin.py config.json --execute --yes

The JSON config supplies the certificate either from HashiCorp Vault (the
secret's 'password' field holds "<PEM cert>||||<PEM private key>") or from
files on disk (.cer public certificate and PEM private key). Protect the key file with strict file permissions (e.g.
chmod 600) or have your vault tooling write it to a temporary location just
before the run. An encrypted key's passphrase and the user password (if used)
are read from environment variables named in the config, never stored in JSON.
See config.sample.json.
"""
import argparse
import getpass
import hashlib
import json
import os
import ssl
import sys

from office365.runtime.queries.service_operation import ServiceOperationQuery
from office365.sharepoint.client_context import ClientContext


def load_config(path: str) -> dict:
    try:
        with open(path, encoding="utf-8") as fh:
            cfg = json.load(fh)
    except FileNotFoundError:
        sys.exit(f"Config file not found: {path}")
    except json.JSONDecodeError as exc:
        sys.exit(f"Config file is not valid JSON: {exc}")

    # Accept either "site_urls" (list) or "site_url" (string)
    urls = cfg.get("site_urls") or ([cfg["site_url"]] if cfg.get("site_url") else [])
    if not urls:
        sys.exit("Config must contain 'site_urls' (list) or 'site_url' (string).")
    cfg["site_urls"] = urls

    for key in ("auth_method", "tenant", "client_id"):
        if not cfg.get(key):
            sys.exit(f"Config is missing required key: '{key}'")
    if cfg["auth_method"] not in ("certificate", "password"):
        sys.exit("'auth_method' must be 'certificate' or 'password'.")
    return cfg


def env_value(env_name, what, required=True):
    """Read a secret from the environment variable whose NAME is given in config."""
    if not env_name:
        if required:
            sys.exit(f"Config must name an environment variable for {what}.")
        return None
    value = os.environ.get(env_name)
    if not value and required:
        sys.exit(f"Environment variable '{env_name}' ({what}) is not set.")
    return value


def thumbprint_from_cer(cer_path: str) -> str:
    """SHA-1 thumbprint (hex, upper-case) of a .cer file (DER or PEM)."""
    try:
        with open(cer_path, "rb") as fh:
            data = fh.read()
    except OSError as exc:
        sys.exit(f"Cannot read certificate file '{cer_path}': {exc}")
    if b"-----BEGIN CERTIFICATE-----" in data:
        data = ssl.PEM_cert_to_DER_cert(data.decode("ascii", "ignore").strip())
    return hashlib.sha1(data).hexdigest().upper()


def _normalize_pem(text: str) -> str:
    """Strip whitespace and turn literal '\\n' sequences into real newlines."""
    text = text.strip()
    if "\\n" in text and "\n" not in text:
        text = text.replace("\\n", "\n")
    return text


def thumbprint_from_pem_text(pem_text: str) -> str:
    """SHA-1 thumbprint (hex, upper-case) of a PEM certificate given as text."""
    der = ssl.PEM_cert_to_DER_cert(_normalize_pem(pem_text))
    return hashlib.sha1(der).hexdigest().upper()


def fetch_cert_from_vault(vault_cfg: dict):
    """Return (thumbprint, private_key_pem) read from Vault.

    The secret's 'password' field must contain "<cert>||||<key>" (cert first).
    The material is held in memory only and never written to disk.
    """
    missing = [k for k in ("url", "token", "path", "kv") if not vault_cfg.get(k)]
    if missing:
        sys.exit(f"Config 'certificate.vault' is missing: {', '.join(missing)}")
    try:
        import hvac  # imported lazily so file-based auth doesn't need it
    except ImportError:
        sys.exit("The 'hvac' package is required for Vault access: pip install hvac")

    ca_path = vault_cfg.get("ca_path")
    try:
        client = hvac.Client(url=vault_cfg["url"], token=vault_cfg["token"],
                             verify=ca_path if ca_path else True)
        if not client.is_authenticated():
            sys.exit(f"Failed to authenticate to Vault at {vault_cfg['url']}")
        client.auth.token.renew_self()
        resp = client.secrets.kv.read_secret_version(
            path=vault_cfg["path"], mount_point=vault_cfg["kv"],
            raise_on_deleted_version=True)
    except SystemExit:
        raise
    except Exception as exc:
        sys.exit(f"Error reading certificate from Vault: {exc.__class__.__name__}: {exc}")

    value = resp.get("data", {}).get("data", {}).get("password")
    if not value:
        sys.exit("Vault secret has no 'password' field.")
    if "||||" not in value:
        sys.exit("Vault 'password' field must contain '<cert>||||<key>' (separator '||||').")
    cert_text, key_text = value.split("||||", 1)
    key_pem = _normalize_pem(key_text)
    if "PRIVATE KEY" not in key_pem:
        sys.exit("Second part of the Vault secret does not look like a PEM private key "
                 "(is the order cert||||key?).")
    try:
        thumbprint = thumbprint_from_pem_text(cert_text)
    except Exception as exc:
        sys.exit(f"First part of the Vault secret is not a valid PEM certificate: {exc}")
    return thumbprint, key_pem


def build_context(cfg: dict, site_url: str) -> ClientContext:
    ctx = ClientContext(site_url)

    if cfg["auth_method"] == "certificate":
        cert = cfg.get("certificate", {})
        kwargs = dict(tenant=cfg["tenant"], client_id=cfg["client_id"])

        if cert.get("vault"):
            # Fetch once and reuse across all sites
            if "_vault_cert" not in cfg:
                cfg["_vault_cert"] = fetch_cert_from_vault(cert["vault"])
            thumbprint, key_pem = cfg["_vault_cert"]
            kwargs.update(thumbprint=thumbprint, private_key=key_pem)
        else:
            key_path = cert.get("key_path")
            cer_path = cert.get("cer_path")
            if not key_path:
                sys.exit("Config 'certificate' needs a 'vault' block or 'key_path' "
                         "(PEM private key file).")
            if not os.path.isfile(key_path):
                sys.exit(f"Private key file not found: {key_path}")
            thumbprint = cert.get("thumbprint") or (thumbprint_from_cer(cer_path) if cer_path else None)
            if not thumbprint:
                sys.exit("Config 'certificate' needs 'cer_path' or an explicit 'thumbprint'.")
            kwargs.update(thumbprint=thumbprint, cert_path=key_path)

        kwargs["thumbprint"] = kwargs["thumbprint"].replace(":", "").replace(" ", "").upper()
        passphrase = env_value(cert.get("passphrase_env"), "certificate passphrase", required=False)
        if passphrase:
            kwargs["passphrase"] = passphrase
        return ctx.with_client_certificate(**kwargs)

    # auth_method == "password"
    user = cfg.get("user_auth", {})
    username = user.get("username")
    if not username:
        sys.exit("Config 'user_auth.username' is required for password auth.")
    password = env_value(user.get("password_env"), "user password", required=False) \
        or getpass.getpass(f"Password for {username}: ")
    return ctx.with_username_and_password(cfg["tenant"], cfg["client_id"], username, password)


def list_bin(label, bin_items, ctx, max_show=50):
    """Load a recycle bin, print a preview, and return the list of item ids."""
    ctx.load(bin_items)
    ctx.execute_query()
    print(f"\n{label}: {len(bin_items)} item(s)")
    for item in bin_items[:max_show]:
        print(f"  - {item.properties.get('LeafName')}  "
              f"({item.properties.get('DirName')})  "
              f"deleted {item.properties.get('DeletedDate')}")
    if len(bin_items) > max_show:
        print(f"  ... and {len(bin_items) - max_show} more")
    return [str(i.properties.get("Id")) for i in bin_items if i.properties.get("Id")]


def execute_with_retry(ctx):
    """Run the queued query, using the library's retry (re-queues the failed
    query, backs off with jitter and honours the server's Retry-After header
    on 429/503 and other transient errors)."""
    ctx.execute_query_retry(max_retry=8, timeout_secs=5, max_delay=120)


def delete_in_batches(label, get_bin, ids, ctx, batch_size=200):
    """Permanently delete items by id in small batches (avoids 503s on huge bins)."""
    done = 0
    for start in range(0, len(ids), batch_size):
        chunk = ids[start:start + batch_size]
        # Build the DeleteByIds call ourselves: the library's delete_by_ids() wraps the
        # ids in a verbose-OData {"results": [...]} object, which SharePoint rejects
        # with "StartObject ... 'StartArray' was expected". A plain JSON array works.
        ctx.add_query(ServiceOperationQuery(get_bin(), "DeleteByIds", None, {"ids": chunk}))
        execute_with_retry(ctx)
        done += len(chunk)
        print(f"  {label}: deleted {done}/{len(ids)}")


def process_site(cfg, site_url, execute, assume_yes):
    print(f"\n=== {site_url} ===")
    ctx = build_context(cfg, site_url)

    first_ids = list_bin("First-stage recycle bin", ctx.web.recycle_bin, ctx)
    second_ids = list_bin("Second-stage recycle bin", ctx.site.recycle_bin, ctx)
    total = len(first_ids) + len(second_ids)

    if total == 0:
        print("Nothing to delete.")
        return
    if not execute:
        print("Dry run only. Re-run with --execute to permanently delete these items.")
        return
    if not assume_yes:
        answer = input(f"\nPermanently delete {total} item(s) from {site_url}? "
                       f"This cannot be undone. Type 'DELETE' to confirm: ")
        if answer.strip() != "DELETE":
            print("Skipped.")
            return

    batch = cfg.get("batch_size", 200)

    if first_ids:
        delete_in_batches("First stage", lambda: ctx.web.recycle_bin, first_ids, ctx, batch)
        print("First-stage recycle bin emptied.")

    # Re-read the second stage: deleting first-stage items moves them here
    second_ids = list_bin("Second-stage recycle bin (refreshed)", ctx.site.recycle_bin, ctx, max_show=0)
    if second_ids:
        delete_in_batches("Second stage", lambda: ctx.site.recycle_bin, second_ids, ctx, batch)
    print("Second-stage recycle bin emptied.")


def main():
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("config", help="Path to the JSON config file")
    p.add_argument("--execute", action="store_true",
                   help="Actually delete. Without this flag the script only lists items.")
    p.add_argument("--yes", action="store_true", help="Skip the confirmation prompt.")
    p.add_argument("--vault-ca", help="Path to the CA certificate for the Vault server "
                   "(overrides certificate.vault.ca_path in the config)")
    args = p.parse_args()

    cfg = load_config(args.config)
    if args.vault_ca:
        cfg.setdefault("certificate", {}).setdefault("vault", {})["ca_path"] = args.vault_ca
    for url in cfg["site_urls"]:
        try:
            process_site(cfg, url, args.execute, args.yes)
        except Exception as exc:  # keep going if one site fails
            print(f"ERROR processing {url}: {exc}", file=sys.stderr)


if __name__ == "__main__":
    main()