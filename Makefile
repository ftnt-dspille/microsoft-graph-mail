# Test, seed and live targets for microsoft-graph-mail-v2.
#   make test                                  offline pytest with a coverage gate (no tenant)
#   make seed INSTANCE=<alias>                 idempotent-in-spirit: writes scratch/seed.json (probe mail, ids)
#   make live INSTANCE=<alias>                 live run on one box (instance is required)
#   make purge-partial INSTANCE=<alias>        the purge partial close-out (one mid-run delete), after make seed
#   make ingestion-setup INSTANCE=<alias>      set up the Data Ingestion Wizard (schedule left DISABLED)
#   make ingestion INSTANCE=<alias>            live proof of the ingestion playbooks (C1 to C4)
# Mailboxes and credentials load from an envrun file (never printed):
#   make live INSTANCE=<alias> LIVE_ENV=~/path/to/.env.m365
# Setup: see README "Setting up a test environment".

VENV ?= .venv
PY ?= python3
PYTHON := $(VENV)/bin/python
PYFSR ?= pyfsr
# Offline gate. tests/test_microsoft_api_auth.py drives the token flows (app and delegated, both config
# stores) against a faked msal token endpoint, so the auth module is no longer tenant-only.
COV_MIN ?= 80
INSTANCE ?=
LIVE_ENV ?=
GRAPH_MAIL_PROTECTED_PREFIXES ?= bob

ENVRUN := $(if $(LIVE_ENV),envrun $(LIVE_ENV) --,)

.PHONY: setup test seed live purge-partial ingestion-setup ingestion

setup: $(VENV)/.installed

$(VENV)/.installed: requirements.txt
	$(PY) -m venv $(VENV)
	$(VENV)/bin/pip install -q -r requirements.txt pytest pytest-cov jinja2 $(PYFSR)
	@touch $@

test: setup
	$(PYTHON) -m pytest -q --cov=. --cov-config=.coveragerc --cov-report=term --cov-fail-under=$(COV_MIN)

seed: setup
	@test -n "$(INSTANCE)" || { echo "usage: make seed INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env PYFSR_INSTANCE=$(INSTANCE) GRAPH_MAIL_PROTECTED_PREFIXES="$(GRAPH_MAIL_PROTECTED_PREFIXES)" \
		$(PYTHON) tools/seed_graph_mail.py --instance $(INSTANCE)

live: setup
	@test -n "$(INSTANCE)" || { echo "usage: make live INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env $(PYTHON) -m pyfsr.connector_live --instance $(INSTANCE)

purge-partial: setup
	@test -n "$(INSTANCE)" || { echo "usage: make purge-partial INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env $(PYTHON) tools/live_purge_partial.py --instance $(INSTANCE)

ingestion-setup: setup
	@test -n "$(INSTANCE)" || { echo "usage: make ingestion-setup INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env PYFSR_INSTANCE=$(INSTANCE) $(PYTHON) tools/ingestion_setup.py

ingestion: setup
	@test -n "$(INSTANCE)" || { echo "usage: make ingestion INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env PYFSR_INSTANCE=$(INSTANCE) $(PYTHON) tools/live_ingestion.py
