# Test, seed and live targets for microsoft-graph-mail-v2.
#   make test                                  offline pytest with a coverage gate (no tenant)
#   make seed INSTANCE=<alias>                 idempotent-in-spirit: writes scratch/seed.json (probe mail, ids)
#   make live INSTANCE=<alias>                 live run on one box (instance is required)
#   make purge-partial INSTANCE=<alias>        the purge partial close-out (one mid-run delete), after make seed
# Mailboxes and credentials load from an envrun file (never printed):
#   make live INSTANCE=<alias> LIVE_ENV=~/path/to/.env.m365
# Setup: see README "Setting up a test environment".

VENV ?= .venv
PY ?= python3
PYTHON := $(VENV)/bin/python
PYFSR ?= pyfsr
# 75: microsoft_api_auth.py (token flows) and the connector's bootstrap paths run only against a tenant;
# the offline suite covers the rest. Raise it when a loopback token fake lands.
COV_MIN ?= 75
INSTANCE ?=
LIVE_ENV ?=
GRAPH_MAIL_PROTECTED_PREFIXES ?= bob

ENVRUN := $(if $(LIVE_ENV),envrun $(LIVE_ENV) --,)

.PHONY: setup test seed live purge-partial

setup: $(VENV)/.installed

$(VENV)/.installed: requirements.txt
	$(PY) -m venv $(VENV)
	$(VENV)/bin/pip install -q -r requirements.txt pytest pytest-cov $(PYFSR)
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
