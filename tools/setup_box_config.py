#!/usr/bin/env python3
"""Create or refresh the 'M365 Lab' configuration of microsoft-graph-mail-v2 on a box.

Idempotent: upserts by name. Reads the tenant values from the local env file;
never prints secrets. Does NOT install or replace the connector bundle (see the
plan notes: replace=True on a different version removed the stock record on the lab box).

Usage: setup_box_config.py --env /path/to/.env.m365   (PYFSR_INSTANCE, required)
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from live_runs import client, load_env, CONNECTOR, CONFIG_NAME  # noqa: E402

VERSION = "1.5.0"


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--env", required=True)
    p.add_argument("--recreate", action="store_true",
                   help="delete the named configuration and create it again; a new configuration mints a token "
                        "with the app's current roles (use after granting application permissions)")
    args = p.parse_args()
    env = load_env(args.env)
    body = {
        "auth_type": "Without a User - Application Permission",
        "resource": "https://graph.microsoft.com",
        "tenant_id": env["M365_TENANT_ID"],
        "client_id": env["M365_CLIENT_ID"],
        "client_secret": env["M365_CLIENT_SECRET"],
        "verify_ssl": True,
    }
    c = client()
    if args.recreate:
        for row in c.connectors.list_configurations(connector=CONNECTOR):
            if row.name == CONFIG_NAME:
                c.connectors.delete_configuration(row.config_id)
                print("deleted", CONFIG_NAME, row.config_id)
    cfg = c.connectors.upsert_configuration(CONNECTOR, body, name=CONFIG_NAME, version=VERSION, validate=True)
    print("config", CONFIG_NAME, "id", getattr(cfg, "id", None), "config_id", getattr(cfg, "config_id", None))
    print(c.connectors.healthcheck(CONNECTOR, config=CONFIG_NAME))


if __name__ == "__main__":
    main()
