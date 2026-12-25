# Spin the Web Migration — Architecture Design

## 1. Workflow & CLI Interface

1. Define `connectors.json` at the repo root (or pass `--connectors <path>` / `CONNECTORS_PATH` in `.env`) containing the `webbase` SQL Server connection and any domain connectors (e.g. `data`).
2. Point `--portal` (or `PORTAL_PATH` in `.env`) to the eSite portal UNC share (or local folder) so `default.asp` and `global.asa` are read in place without copying portal files into the repository.
3. Run the migration CLI:

```bash
npm run migrate
# or:
node src/migrate.js [--portal "\\server\share\portal"] [--connectors ./connectors.json] [--out ./output] [--dry-run] [--no-common] [--keep-webbase]
```

### Outputs (`migration/output/`)

- `webbase.wbol` — WBOL 1.1 portal definition (`schemas/wbol.xsd`)
- `users.json` — PBKDF2-SHA-256 user records (`stwSecurity.js` format)
- `connectors.json` — Spin the Web runtime connectors
- `migration-report.md` — structured report of stats, errors, auto-conversions, `stwCommon` replacements, and manual review items

---

## 2. Runtime Stack & Dependencies

- **Node.js ESM (`>= 22.18`)**, matching `webspinner` and `assistant`.
- **SQL Server access**: `mssql` + `msnodesqlv8` (matching Webspinner's `mssql://host/db;windowsAuth=true;odbcDriver=...` connector string format).
- **Validation**: Imports Webspinner's `WBOL` parser (`../webspinner/stwComponents/stwWBOL.js`) and `STWLayout` compiler (`../webspinner/stwComponents/stwWBLL.js`) in `src/validate.js`; emitted WBOL targets `../schemas/wbol.xsd` (validated externally with an XSD 1.0 validator).

---

## 3. Pipeline & Module Architecture (`src/`)

The pipeline executes five deterministic stages:

```text
extract (SQL Server + UNC portal path) -> transform -> emit -> validate -> report
```

### `src/migrate.js`
CLI argument parser and pipeline orchestrator.

### `src/db/extract.js`
- Resolves `connectors.json` (`--connectors`, `CONNECTORS_PATH`, repo root `./connectors.json`, `<portalDir>/connectors.json`, or legacy `./portal/connectors.json`), connects to the `webbase` database, and loads the 11 `eSite*` tables (`eSiteSites`, `eSiteAreas`, `eSitePages`, `eSiteContents`, `eSiteTexts`, `eSiteLinks`, `eSiteDataSources`, `eSiteEntities`, `eSiteRelations`, `eSiteAuthorizations`, `eSiteImageMaps`) into an in-memory `EsiteSnapshot` (skipping transient `eSiteParameters`).
- When `--portal` / `PORTAL_PATH` is provided (including Windows UNC paths `\\server\share\...`), verifies the directory is accessible and optionally parses `default.asp` for `section` ID -> STW section name mapping (`1=header`, `2=leftPanel`, `3=main`, `4=rightPanel`, `5=footer`, `0` / negative = unsectioned) and `global.asa` for `eSitePwdCipher`.

### `src/transform/ids.js`
- Deterministically converts each `fGUID` to a Webspinner 23-char base62 UUID (`[wapc]<22 chars>` matching `stwIds.js`, with a SHA-256 fallback if `fGUID` is null).
- Generates `SlugType` slugs (`[a-z0-9]+([.-][a-z0-9]+)*`) with sibling deduplication.
- Normalizes custom group names to `CustomRoleIdType` (`[A-Za-z][A-Za-z0-9_-]*`).

### `src/transform/security.js`
- Maps built-in eSite groups (`-4` -> `administrator`, `-2` -> `guest`, `-1` -> `user`, `-8` -> `developer`, `-6` -> `seo`, `-7` -> `developer`) and custom groups.
- Builds the root `<visibility>` role registry (all mandatory STW roles + all custom roles) and per-element `<visibility>` elements from `eSiteAuthorizations` (`0` -> `false`, non-zero -> `true`).
- Generates `users.json` from `eSiteEntities` (`fGroup=0`, excluding built-in `Guest`/`-3`) and `eSiteRelations`, hashing passwords with PBKDF2-SHA-256 (100,000 iterations, random 128-bit salt, `saltHex:hashHex`) and preserving numeric `id` (`fId`) for `@@stwloginid`.

### `src/transform/connectors.js`
- Generates `output/connectors.json` from `connectors.json` while auditing `eSiteDataSources`:
  - Drops internal `eSite` and unsupported `search` (`search.collatordso`).
  - Keeps domain connectors (`data`, etc.).
  - Excludes `webbase` by default unless `--keep-webbase` is passed.
  - Flags any queries still referencing `eSiteEntities`, `eSiteRelations`, or `eSiteAuthorizations`.

### `src/transform/stwCommon.js`
- Detects legacy auth, account, user-admin, and self-profile pages/contents (`esite;logon`, `esite;changepwd`, `esite;setpwd`, `eSiteEntities`/`eSiteRelations` admin & self-profile pages) and maps them to `stwCommon.wbol` shortcuts (`<page ref="p62eCggnWTgLCY38i1hS3Mo">`, `<page ref="p6Pi26Pas1d6yjlGSUVUi3s">`, or `<content type="shortcut" ref="...">`) unless `--no-common` is set.

### `src/transform/wbpl.js`
- Rewrites `@@eSite*` -> `@@stw*` case-insensitively (`@@eSiteLoginId` -> `@@stwloginid`, `@@eSiteLogin` -> `@@stwlogin`, `@@eSiteLoginFullName` -> `@@stwloginname`, `@@eSiteSessionLanguage` -> `@@stwlanguage`, `@@eSiteLanguage` -> `@@stwdefaultlanguage`, `@@eSiteKeyValue` -> `@@stwkeyvalue`, `@@eSiteCurrentContent` -> `@@stworigin`), `@*o<id>` -> `@orderby`, and `@*l<id>` -> `@letter`.
- Rewrites SQL `EXISTS(SELECT ... FROM ...eSiteRelations... WHERE fChildId = @@stwloginid AND fParentId ...)` membership checks into `('role' IN ('@@stwroles'...) OR 'root' IN ('@@stwroles'...))` using `groupIdToRole`.
- Sanitizes invalid XML 1.0 control characters (`0x00`–`0x08`, `0x0B`, `0x0C`, `0x0E`–`0x1F`).
- Audits unquoted SQL string placeholders.

### `src/transform/wbll.js`
- Tokenizer-based eSite WBLL -> STW WBLL transformer implementing [esite-vs-stw-diff.md](esite-vs-stw-diff.md):
  - `\;` unescaping/quoting.
  - Lowercasing unsupported uppercase symbols (`E, F, M, N, R, T, U, V, W`), adding `required` to `\a(...)` for uppercase form inputs (`E, M, W, U, R`) when not already present.
  - `e('|type')` -> `e('type')`; `m('name;val')` -> `m(';name;val')`.
  - `:d` stripping and 3-column `(value, group, label)` -> `(value, label, group)` swap for choice controls.
  - 1-based inline `n('1;...')` index adjustment; `v('hidden;...')` -> `k(...)` (preserving session-variable semantics; `h(...)` only submits a temporary hidden form field).
  - `b(...)` redesign (`stw*` actions + explicit SQL CUD connector/command + `t('caption')`).
  - Integer page/content ID -> slash-separated path (`/area/page`, `/area/page/content`) rewriting in `a`/`A`/`b`/`o` (with UUID fallback), rewriting callers targeting `export.asp`/`none.asp` pages (resolving chained `p('section;N')`, defaulting to `1000`) directly to the target resource path and dropping `p('section;N')`, plus static `default.asp?*p=<id>` link rewriting.
  - Client JS rewriting (`eSiteSC`/`eSiteGC`/`eSiteCC` -> `stwSC`/`stwGC`/`stwCC`, static `eSiteRefresh`/`eSitePopup` `*r=<id>` -> `stwWS.send(JSON.stringify({ method: "PATCH", resource: "<uuid>", ... }))` with `options: { section: "modal" }` for `eSitePopup`).
  - Simple table-backed `data-list` pickers whose `eSitePopupListResponse(event, '@dest', ...)` arguments are field placeholders use the `stwCommon` modal picker (`c7l3gqALNq91WR27SuDuPp7`). The migrated input becomes `readonly` with an adjacent `fa-list` trigger button carrying named mappings (`data-stw-picker-map="dest=field, ..."`). The modal supplies the search bar and refreshes the embedded result table in place via WebSocket `PATCH`; the result table exposes named fields via `data-stw-field="name"` (using hidden `v(';;@@name')` spans so no extra header columns or inline row JS are added). Callback-based responses, tags, missing targets, and conflicting input event handlers remain unchanged and are reported for manual migration. `--no-common` disables this conversion. The migrated portal requires a Webspinner version containing the updated `stwCommon` picker.
  - `\s(...)` translation (`period` -> `mode`, `image` -> `src`, omitting redundant `header`/`caption` inside `tabs` panels, converting `esite;ismember;...` / `esite;isnotmember;...` -> `stwismember;...` / `stwisnotmember;...`, flagging unsupported settings).
  - Recurring VBScript idiom conversion (`=Now()` -> `@@stwnow`, bitwise `cint(...) and N`), `\A(...)` conversion/flagging, and pure WBLL fallback for `IndexedLinks` (`-103`).

### `src/transform/wbol.js`
- Builds the WBOL 1.1 XML document (`<webbase>`, `<visibility>`, `<name>`, `<metadata>`, `<children>` with nested `<area>`, `<page>`, `<content>`, `<options>` from `eSiteLinks` preserving bit-packed `fSequence` nesting for `PageLinks` and content refs for `Tabs`, and `Shortcut` `ref` from `fIdRef`).
- Migrates `Object` (`-900`) and `Text` (`-100`) contents on `export.asp` / `none.asp` pages to unsectioned `type="text"` resources with inferred slug extensions (`.json`, `.xml`, `.csv`, `.txt`) and prepends `\s('disposition="attachment" filename="{{@filename}<ext>}"')` for `export.asp`.
- Rounds `sequence` attributes to at most 2 decimal places (stripping SQL Server `real` float noise), promotes unsectioned `eSitePopup` target contents to `section="modal"`, and builds `elementLines` mapping element IDs/UUIDs to 1-based line numbers in `webbase.wbol`.

### `src/validate.js`
- Validates `webbase.wbol` with Webspinner's `WBOL` parser, compiles every migrated layout through `STWLayout`, and checks referential integrity (`mainpage`, `ref`, role IDs, sibling slugs, XML 1.0 characters).

### `src/report.js`
- Writes `output/migration-report.md` grouped into **Summary Stats**, **Errors**, **Manual Review Required**, **Auto-Converted Items**, and **`stwCommon` Replacements**, with clickable links (`webbase.wbol#L<n>`) pointing to the migrated WBOL elements.

---

## 4. Open Design Decisions

1. **Source of connection strings**: Use `connectors.json` (repo root or `--connectors`) as primary source and exclude `webbase` from `output/connectors.json` by default unless `--keep-webbase` is passed.
2. **Default `stwCommon` replacement**: Auto-replace legacy auth/profile/users pages with `stwCommon` shortcuts by default, with `--no-common` to opt out.
3. **Negative / custom `fSection` values** (`-1`, `-3`, `1000` in `WebCSAVI`): Negative sections (`< 0`) mean no section (unsectioned, same as `0`), so omit `section` silently; only unknown positive custom sections (`> 0` not in `sectionMap`) are flagged with `custom-section-omitted` on standard pages.
4. **Custom role-name normalization**: `Livello 1` -> `Livello_1` vs. `livello-1`.
