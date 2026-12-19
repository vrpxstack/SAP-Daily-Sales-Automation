# Changelog

All notable changes to this project will be documented in this file.

The format follows Keep a Changelog principles. Versioning uses Semantic Versioning where practical.

## [Unreleased]

### Added
- Initial project documentation and repository structure.
- Security guidance for local SAP HANA configuration, company SQL, and generated reports.

### Planned
- SAP HANA extraction using an approved tenant connection and read-only account.
- Date-range-driven execution of the approved daily sales SQL report.
- Raw Excel export.
- Adapter to pass the raw export to the separately maintained SAP Sales Cleaner.
- Cleaned Excel output, validation reporting, and run status.
- Automated tests and a Windows launch workflow.

## [0.1.0] - Initial project baseline

- Created the public project repository.
- Added project overview, intended workflow, security boundaries, and development plan.
- No production extraction or cleaner integration is included in this baseline yet.
