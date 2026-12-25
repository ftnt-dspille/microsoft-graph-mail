---
title: "Microsoft Graph Mail v2: evidence"
weight: 1
---

The Graph Mail connector ingests reported messages as `Phishing` alerts. The
phishing report triage playbook reads the reported message from the mailbox. The
playbook run on this page used a mock Microsoft service, not a real tenant.

The connector's Configurations tab with the lab configuration selected.

<!-- step: ev01-01-configuration -->
![graph-mail-01-configuration](graph-mail-01-configuration.png?height=600px)

The Data Ingestion row. The lab keeps ingestion schedules disabled, so this is
the live proof of the wizard and schedule state, not a running timer.

<!-- step: ev01-02-ingestion -->
![graph-mail-02-ingestion](graph-mail-02-ingestion.png?height=600px)

One ingested message as a FortiSOAR alert, with the mapped `Phishing`
type and the message's source identifier.

The OUTPUT pane of the Fetch Reported Message step, the message from the mock
service.

<!-- step: ev01-05-step-output -->
![graph-mail-05-step-output](graph-mail-05-step-output.png?height=600px)

The ingested alert, with its mapped type, status and source ID.

<!-- step: ev01-03-ingested-alert -->
![graph-mail-03-ingested-alert](graph-mail-03-ingested-alert.png?height=600px)

The Graph Mail - Phishing report triage run, FINISHED, against a mock Microsoft
service. The message was cleared.

<!-- step: ev01-04-usecase-run -->
![graph-mail-04-usecase-run](graph-mail-04-usecase-run.png?height=600px)
