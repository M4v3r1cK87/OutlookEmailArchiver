# Security

## Reporting

Do not open a public issue containing mailbox data, EntryID, StoreID, email
addresses, folder names, message metadata, log files, CSV reports, or
quarantine JSON.

Report security concerns privately to the repository maintainer.

## Sensitive runtime files

The script deliberately does not log subject, body, sender, recipients, or
attachment names. Runtime files can still contain mailbox identifiers and
folder paths. Treat these files as confidential:

- `*.jsonl`
- `*-preview.csv`
- `pending-move*.json`

## Credentials

The script does not request, store, or transmit credentials. Authentication is
provided by the existing Outlook profile.

