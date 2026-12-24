# Migration repository instructions

This repository migrates KeyVisions eSite portals to Spin the Web outputs. Its
README and [design document](docs/design.md) describe source data, supported
conversions, outputs, and manual-review cases.

- Preserve deterministic transformations where the design defines them.
  Surface unsupported or ambiguous conversions in the migration report;
  never silently claim a lossless migration.
- Protect source portal data, credentials, and generated user/configuration
  outputs. Keep credentials and portal paths in local configuration as
  documented; do not commit generated or customer-specific data.
- WBOL output targets the documented version and must pass Migration's
  validator, the schema in `schemas`, and Webspinner parser/layout validation.
  The migration design documents these cross-repository dependencies; verify
  them before changing output semantics.
- Run `npm test` for code changes. Run a migration only when explicitly
  requested, with explicit source and output locations; do not blindly invoke
  a manifest script that may contain a machine-specific default path.
- Record data-integrity, compatibility, and manual-review requirements for
  changes that affect conversion behavior.

For cross-repository principles and decision approval, explicitly consult the
central [AGENTS.md](https://github.com/spintheweb/project/blob/main/AGENTS.md)
and its linked decision workflow; those instructions are not automatically
inherited by this repository. Do not implement architectural changes without
an accepted central ADR, or commit/push without separate requester approval.
