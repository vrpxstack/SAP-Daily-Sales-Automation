# SAP Daily Sales Automation

A Python-based automation project for SAP Business One sales reporting.

The intended workflow is to:

1. Connect to an approved SAP HANA tenant using a dedicated read-only database account.
2. Execute a locally maintained SQL report with a user-selected date range.
3. Save the extracted report as a raw Excel file.
4. Pass that file to the existing SAP Sales Cleaner workflow.
5. Produce cleaned output and validation results in separate folders.

## Project status

**Initial repository setup — v0.1.0 planning baseline.** The extraction and orchestration modules are not implemented yet. The exact company SQL report and cleaner integration will be added only after their local source files and dependencies are verified.

## Security and data handling

This repository is public. Do not commit:

- HANA usernames, passwords, tokens, or connection strings.
- Internal server addresses, tenant details, or company-specific infrastructure information.
- Company SQL queries or other confidential business logic.
- Raw SAP exports, cleaned reports, validation files, or other company data.
- Local configuration files.

Keep the actual SQL report and credentials on the approved office computer. Use a dedicated read-only HANA account; do not use the HANA `SYSTEM` account for the application. Store credentials in Windows Credential Manager or another approved local secret store.

The repository's `.gitignore` excludes common local configuration, SQL, and output files. This is a safeguard, not a substitute for checking every file before committing.

## Planned structure

```text
SAP-Daily-Sales-Automation/
├── src/
│   ├── extractor/
│   └── automation/
├── sql/
│   └── README.md
├── config/
│   └── config.example.json
├── output/
│   ├── raw/
│   ├── cleaned/
│   └── validation/
├── tests/
├── .env.example
├── .gitignore
├── CHANGELOG.md
├── README.md
└── requirements.txt
```

Actual company SQL, local credentials, and generated output are intentionally excluded from version control.

## Prerequisites

- Windows workstation with approved access to the company network or VPN.
- SAP HANA Client / Python HANA driver compatible with the company's SAP HANA environment.
- Python version to be confirmed during implementation.
- Access credentials for a dedicated read-only HANA database user.
- The existing SAP Sales Cleaner source and its verified dependency list.

## Development approach

The automation will be developed independently of the existing SAP Sales Cleaner repository. The cleaner's source code will not be copied or redistributed in this public repository until its licensing and reuse permissions are confirmed. Integration will preserve the cleaner's existing processing logic.

## Versioning

The first planned milestone is **v0.1.0**. A formal Git tag will be created after the initial implementation baseline is reviewed and committed.

## Disclaimer

This project is intended for authorized internal business use. Ensure that database access, SQL execution, report handling, and any redistribution of third-party or existing project code comply with company policies and applicable licenses.
