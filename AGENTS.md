# Migration repository instructions

This repository migrates KeyVisions eSite portals to Spin the Web outputs. Its
README and [design document](docs/design.md) describe source data, supported
conversions, outputs, and manual-review cases.

- The final WBOL documents are ontology-grounded learning examples for the
  Studio Assistant's training.
- Preserve deterministic transformations where the design defines them.
  Surface unsupported or ambiguous conversions in the migration report;
  never silently claim a lossless migration.
- Protect source portal data, credentials, and generated user/configuration
  outputs. Keep credentials and portal paths in local configuration as
  documented; do not commit generated or customer-specific data.
- WBOL output targets the documented version (`schemas/wbol.xsd`). Automated
  validation in `src/validate.js` checks outputs with Webspinner's `WBOL`
  parser, `STWLayout` compiler, and referential checks; run external XSD 1.0
  validation against `schemas/wbol.xsd` separately when schema compliance is
  under test. Verify cross-repository dependencies before changing output
  semantics.
- Migrated WBOL output must rely on standard Webspinner runtime behavior and
  `stwCommon` components; never add webbase- or migration-specific code to
  `stwClient.js`.
- Run `npm test` for code changes. Run a migration only when explicitly
  requested, with explicit `--portal` / `PORTAL_PATH` and output locations.
- Record data-integrity, compatibility, and manual-review requirements for
  changes that affect conversion behavior.

For cross-repository principles and decision approval, explicitly consult the
central [AGENTS.md](https://github.com/spintheweb/project/blob/main/AGENTS.md)
and its linked decision workflow; those instructions are not automatically
inherited by this repository. Do not implement architectural changes without
an accepted central ADR, or commit/push without separate requester approval.
