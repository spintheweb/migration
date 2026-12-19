# KeyVisions eSite vs Spin the Web — Technical Diff

Code-verified comparison between **KeyVisions eSite** ([reference/esite.chm](../reference/esite.chm), [reference/WebPage.cls](../reference/WebPage.cls), and the `WebCSAVI` SQL Server database) and **Spin the Web** (`schemas/wbol.xsd` v1.1, `webspinner/stwComponents/*`, `webspinner/stwElements/*`, `webspinner/stwContents/*`).

---

## 1. Webbase Structure & Elements (`WebCSAVI` vs `schemas/wbol.xsd`)

### Identifiers & Routing

- **eSite**: Integer IDs (`fId`: `W0`, `A33`, `P82`, `C5178`) plus `fGUID`, routed via query string (`default.asp?*p=<pageId>`, `*r=<contentId>`, `*s<id>`, `*o<id>`, `*e<id>`, `*v=on`).
- **Spin the Web (STW)**: Typed UUIDs (`w...`, `a...`, `p...`, `c...` matching `[wapc][0-9A-Za-z]+`) plus localized URL slugs (`[a-z0-9]+([.-][a-z0-9]+)*`), routed via slash-separated paths (`/area/page`) or UUIDs. Every `<area>`, `<page>`, and `<content>` requires an `origin` attribute.

### Content Types (`eSiteContents.fRenderAs` -> WBOL `type`)

| `fRenderAs` | eSite Rendering | `WebCSAVI` Count | STW `ContentKindType` | Migration Notes |
| ---: | --- | ---: | --- | --- |
| `-100` | Text | 1 | `text` | Raw HTML/text layout |
| `-101` | AreaLinks | 0 | `menus` | Area navigation options |
| `-102` | PageLinks | 4 | `menus` | `<options>` from `eSiteLinks`, preserving bit-packed `fSequence` nesting |
| `-103` | IndexedLinks | 0 | `form` (or `list`) | Pure WBLL fallback: `a('.')q('.')p('letter;')t('*') a('.')q('.')p('letter;A')t('A') ... a('.')q('.')p('letter;Z')t('Z')`; rewrite `@*l<id>` in queries to `@letter` |
| `-104` | PathLinks | 0 | `breadcrumbs` | Breadcrumb trail |
| `-105` | Tabs | 6 | `tabs` | `<options>` referencing contents from `eSiteLinks` / `fToPage` |
| `-200` | List | 0 | `list` | Ordered/bulleted list |
| `-300` | Table | 62 | `table` | Tabular data, search/filter, inline edit |
| `-301` | Cube | 0 | `pivot` | OLAP/pivot view |
| `-400` | Tree | 0 | `tree` | Hierarchical tree |
| `-500` | Form | 126 | `form` | Data entry / search / logon / actions |
| `-600` | Graph | 0 | `chart` / `graph` | Chart or node-edge graph |
| `-601` | ImageMap | 0 | `imagemap` | `eSiteImageMaps` has 20 rows in `WebCSAVI` |
| `-700` | Shortcut | 63 | `shortcut` | `ref="<targetContentUuid>"` mapped from `fIdRef` |
| `-800` | Calendar | 2 | `calendar` | Month/week/day calendar |
| `-900` | Object | 4 | `api` (or `text` on `export.asp` / `none.asp`) | In `WebCSAVI` used for CSV/JSON endpoints on `export.asp` / `none.asp`, migrated to unsectioned `type="text"` resources with inferred slug extensions |
| `-901` | ServerCode | 0 | `serverside` | VBScript in eSite vs Node.js in STW |
| `-902` | ClientCode | 9 | `clientside` / `script` | Client-side JS/HTML |

### Page Sections (`eSiteContents.fSection` -> WBOL `section`)

Per [portal/default.asp](../portal/default.asp) and `wbol.xsd` (`SectionType`: `header`, `footer`, `main`, `leftPanel`, `rightPanel`, `modeless`, `modal`, `alert`, `warning`, `messages`):

| `fSection` | `WebCSAVI` Count | STW `section` | Migration Notes |
| ---: | ---: | --- | --- |
| `1` | 7 | `header` | Top heading band |
| `2` | 57 | `leftPanel` | Left sidebar |
| `3` | 102 | `main` | Main body |
| `4` | 28 | `rightPanel` | Right sidebar |
| `5` | 0 | `footer` | Bottom footer band (used by some portals) |
| `0`, `< 0` (`-1`, `-3`, ...) | 76 (`0`), 6 (`-1`: 2, `-3`: 4) | *(omitted)* | Unsectioned / embedded (`o(...)`), modal/popup, or helper content. Negative `fSection` means no section — conventionally `-N` records that a content originally lived in section `N` and is no longer rendered automatically on the page (only when referenced via `o(...)`, `eSiteRefresh()`, `eSitePopup()`, etc.); promote popup targets to `section="modal"` |
| `> 5` (e.g., `1000`) | 1 (`1000`: 1) | *(omitted / review)* | Unknown/custom positive section; used on `export.asp` / `none.asp` resources or flagged with `custom-section-omitted` on standard pages |

### Page Templates (`eSitePages.fTemplate`)

- `WebCSAVI`: `default.asp` (57), `export.asp` (2), `none.asp` (1).
- STW: `template` defaults to `index.html`; `export.asp` / `none.asp` `Object` (`-900`) and `Text` (`-100`) contents migrate to unsectioned `type="text"` resources with inferred slug extensions (`.json`, `.xml`, `.csv`, `.txt`) — plus `\s('disposition="attachment" filename="{{@filename}<ext>}"')` for `export.asp` — leveraging `STWText` automatic CSV/JSON/XML empty-layout serialization.

### Localization & Texts (`eSiteTexts`)

- **eSite**: Centralized `(fLanguage, fId)` table. `eSiteContents.fId` doubles as its layout's `fId`; system texts (`T-1005`..`T-2013`, `T-1100`..`T-1103`) live in `eSiteTexts` under negative IDs.
- **STW**: Inline `<name><text xml:lang="..." slug="...">`, `<layout><text xml:lang="...">`, and `<metadata><text xml:lang="...">{...}</text></metadata>` JSON metadata. System UI strings and icons are built into Webspinner.

---

## 2. WBLL Symbols & Syntax (`esite.chm` + `WebPage.cls` vs `stwWBLL.js`)

### Global Syntax Differences

1. **Uppercase `.Special` variants**: eSite supports uppercase variants for almost all symbols (`A, C, D, E, F, L, M, N, O, R, S, T, U, V, W`). Capitalized form symbols (`E`, `M`, `W`, `U`, `R`, etc.) were originally conceived as a shortcut for `required` (e.g. `e\a('required')`). STW **only** supports uppercase **`A`** (`target="_blank"`), **`C`** (`data-stw-tristate`), **`D`** (no blank option), **`L`** (wrapping `<label>` without `for`), **`O`** (`<iframe>`), **`S`** (multiselect, no blank option), and **`\A`** (alias for `\n`). Uppercase **`E, F, M, N, R, T, U, V, W` throw `SyntaxError` in STW** (`WebCSAVI` uses `M(...)` in content `647`); the migrator should lowercase unsupported uppercase form symbols (`E`, `M`, `W`, `U`, `R`) and ensure `required` is present in their `\a(...)` attributes when not already specified.
2. **Semicolon escaping (`\;`)**: eSite uses `\;` to escape literal semicolons inside arguments (24 layouts in `WebCSAVI`). STW splits arguments on `;` only outside double quotes `"..."` and does **not** unescape `\;` (leaving literal `\;` in CSS/JS unless converted).
3. **Comments & `j()` escaping**: STW adds `//` and `/* ... */` comments in WBLL and `\'` escaping inside `j('...')`.

### Symbol-by-Symbol Comparison

| Symbol | eSite (`WebPage.cls` / `esite.chm`) | Spin the Web (`stwWBLL.js`) | `WebCSAVI` Impact & Migration Action |
| --- | --- | --- | --- |
| `a` / `A` | Integer page ID, `.`, URL, or `*t` (new tab); chained `p('k;v')`/`p('.')` + child `f\|i\|t\|n\|v`. | Typed UUID (`p...`), slug path (`/area/page`), or URL; `A` adds `target="_blank"`; supports `p(...)`, `q(...)`, and `d\|e\|f\|i\|n\|t\|v\|x\|y\|z`. | `A(` in 40 layouts. Map integer page IDs to target page UUIDs or slug paths; `*t` -> `A(...)`. |
| `b` | `b('[dest];caption;[image];obj;routine[;args]')` | `b('[dest];stwAction[;connector;cmd...]')t('caption')` | **Major redesign** (see Section 4). |
| `e` / `E` | `e('[format\|type;name;default]')`; leading `\|` denotes HTML5 input type (e.g. `e('\|date')`, `e('\|search;txt;@txt')`). `E` supported. | Drops leading `\|` (`e('date')`, `e('search;txt;@txt')`); supports numeric/date format masks and arg[3]+ inline (`1;...`) or connector datalists. `E` removed. | `e('\|...')` in 20 layouts. Strip leading `\|`; lowercase `E` -> `e`. |
| `m` / `M` | `m('name;value')` (2 args, default `rows='5' cols='50'`). `M` supported. | `m('format;name;value')` (arg[0] is editor format: `""\|text\|textarea\|wysiwyg\|javascript\|html\|css\|json\|wbll\|sql`). `M` removed. | **Breaking arg shift + `M` removed** (content `647`). Prepend leading `;` (`m(';name;value')`) and lowercase `M` -> `m` to avoid `EditorFormatError`. |
| `d` / `D`, `s` / `S`, `c` / `C`, `r` / `R` | 3-col optgroup order is `(value, group, label)`. Supports `:d` grid column hint (`2:4;...`), `vbscript;` source, and uppercase `R`. | 3-col optgroup order is `(value, label, group)`. Accepts only `"1"`, `"2"`, `"3"`, or `<connector>;<query>`. `C` = `data-stw-tristate`; `R` removed. | Swap cols 2 & 3 on 3-col queries; strip `:d` hints (e.g. `2:4;` -> `2;`, content `647`); replace `vbscript;` sources; lowercase `R` -> `r`. |
| `n` / `N` | `n('1;a;b;c')` is **1-based** for inline lists (`action(value)` where `action(0)="1"`), **0-based** for SQL `rs.Move`. `N` supported. | `n('1;a;b;c')` is **0-based** (`options[index]`). `N` removed. | **Index base difference** (5 layouts). Adjust 1-based inline list values or prepend dummy item; lowercase `N` -> `n`. |
| `f` / `F` | VB `FormatField` formatting. `F` supported. | `Intl.NumberFormat` / `Intl.DateTimeFormat` with masks (`0#,`, `yyyy`, `MM`, `dd`, `HH`, `mm`, `ss`). `F` removed. | `f(` in 2 layouts. Verify format masks and lowercase `F` -> `f`. |
| `v` / `V` | `v('format;name;valueExpr')`; supports `=VBScript` (e.g. `v(';;=Now')`) and `v('hidden;name;val')`. `V` supported. | `v('format;name;value')`; WBPL only (no `=VBScript`), formats number/date, sets `@@name`. No `hidden` mode; `V` removed. | `v(` in 5 layouts. Convert `v('hidden;...')` (content `670`) to `k(...)` (session variable, unlike `h` which is a temporary hidden form input); convert `=Now`/`=Now()` to `@@stwnow` and replace other `=VBScript`; lowercase `V` -> `v`. |
| `h` | `h('name;value')` -> `<input type="hidden">` | Same (`h('name;value')`) | 34 layouts; compatible after placeholder/expression migration. |
| `k` | `k('name;value')` -> sets `@@name` | Same (ignores names starting with `stw`) | 6 layouts; compatible. |
| `w` / `W` | `w('name;value')` -> `<input type="password">`. `W` supported. | Same (`w('name;value')`). `W` removed. | 2 layouts; lowercase `W` -> `w`. |
| `u` / `U` | `u('name;saveas')` -> `<input type="file">`. `U` supported. | `u('name;saveas')` (max 2 args); binds upload defs into signed `data-stw-action-token`; supports `multiple` via `\a('multiple')`. `U` removed. | 3 layouts; lowercase `U` -> `u`. |
| `i` | `i('selectionExpr')` or image field | `i('src')` or `i('1\|2\|connector;...')` (1–2 col lookup -> `src`) | 2 layouts; verify image paths/lookups. |
| `l` / `L` | `l('text;orderbyField')` (2 args); `L` supported. | Adds 3rd arg `l('text;orderbyField;footerSummary')` for `tfoot` summary (`FLAGS.stwsummary`); `L` emits wrapping `<label>` without `for`. | 91 layouts; compatible. |
| `o` / `O` | `o('contentId')` embeds content by integer ID; `O` supported. | `o('uuidOrPath')` embeds local content (`<article href="...">`) or fetches URL; `O('url')` renders `<iframe>`. | 6 layouts; map integer content IDs to UUIDs/paths. |
| `p` | `p('name;value')` and `p('.')` (preserve current querystring). | Same; defers `@@stwkeyvalue` inside `b(...)p('id;@@stwkeyvalue')` until after SQL insert. | 6 layouts use `p('.')`; compatible. |
| `q` | `q('layoutExpr')` = dynamic layout evaluation. | `q('qs')` / `q('.')` = chained querystring modifier on `a`/`A`/`b`/`o`/`O`. | **Completely different meaning** (0 uses in `WebCSAVI`). |
| `j` | Inline `<script>`. | `runtime.Scripts` (`<script>`); supports `\'` escaping; skipped in `thead`/`tfoot`/editing modes. | 14 layouts; convert `\;` and review DOM/API calls. |
| `t` / `T` | Literal text/HTML (`t('...')`). `T` supported. | Literal text/HTML (`t('...')`). `T` removed. | 109 layouts; lowercase `T` -> `t`. |
| `x` / `y` / `z` | Graph coordinates. | Chart axes (`ChartAxes`); `x` also renders a `progressbar` when value is in `[0, 1]`. | 0 uses in `WebCSAVI`. |
| `\a` / `\A` | `\a` = cell/control HTML attributes; `\A` = `<tr>` row attributes (with `=VBScript` or bare field CSS class). | `\a('attrs')` attaches HTML attrs to preceding symbol (or wraps in `<span>`); `\A('attrs')` is an alias for `\n('attrs')`. | **Breaking**: `\a(` in 161 layouts, `\A(` in 40 layouts. Convert `\A(...)` row attributes and strip `\;`. |
| `\n`, `\r`, `\t`, `<`, `>` | Line/row break, tab/cell, field cursor movement. | Forms: `\n` = flex `<div class="stwLine">`, `\r` = flex break `<div>` (table: `<br>`), `\t` = `<span class="stwTab">` (table: `<td>`); `<`/`>` move `FldIndex`. | Compatible. |

---

## 3. `\s(...)` Settings Diff (`esite.chm` + `WebPage.cls` vs Webspinner)

| Setting | `WebCSAVI` Count | eSite Behavior | STW Status & Notes |
| --- | ---: | --- | --- |
| `caption` | 41 | Heading before content | **Supported** (`<h1...>`) |
| `header` | 3 | Content header | **Supported** (`<header>`) |
| `footer` | 0 | Content footer | **Supported** (`<footer>`) |
| `nodata` | 8 | Empty-recordset message | **Supported** (`class="stwNoData"`) |
| `key` | 20 | Record key field(s) for table CRUD | **Supported** (single key field; drives table & keyed-form CRUD) |
| `rows` | 6 | Max rows per page (default 25) | **Supported** (`stwTable.js`, `stwList.js`) |
| `rownumber` | 0 | Numbered list (`<ol>`) | **Supported** (`stwList.js`) |
| `collapsible` | 0 | Collapsible heading | **Supported** (`stwToggleCollapse`) |
| `disabled` | 0 | Disables form/table editing | **Supported** (`parseSettingBoolean`) |
| `enabled` | 7 | Evaluated via `Evaluate()` (VBScript / `esite;ismember;...`) | **Supported (with caveat — see below)** |
| `visible` | 11 | Evaluated via `Evaluate()` (overrides RBV) | **Supported (with caveat — see below)** |
| `period` | 2 | Calendar mode (`month\|week\|day`) | **Renamed**: STW Calendar uses `mode="month\|week\|day"` (plus `field`, `date`) |
| `image` | 0 | Imagemap image | **Renamed**: STW Imagemap uses `src="..."` (plus `alt`, `field`, `key`) |
| `cols` | 0 | Multi-form columns / tree depth | **Changed**: STW Pivot uses `cols` for pivot columns; forms use CSS/layout |
| `error` | 2 | Inline error message: evaluates expression (looking up numeric IDs via `LocalizedText`), emits `<div class='eSiteErr'>...</div>` after rendering, and resets `Session("eSiteErr")` / `Session("eSiteErrDescription")` | **Not supported** (low/no impact notice; STW uses `stwError` content/dialogs) |
| `break` | 2 | Table grouping header row on field change (e.g. `5192`) | **Supported** (`<tr class="stwTableBreakRow"><td colspan="...">value</td></tr>` in `stwTable.js`, case-insensitive field lookup) |
| `short` | 2 | Compact rendering (default `True`): in Calendars uses short weekday names (`"ddd"` vs `"dddd"`); also hides single-tab bar in Tabs, lazy-prunes collapsed Tree branches, omits unlinked PathLinks areas, and suppresses non-leaf PageLinks anchors | **Not supported** (low/no impact notice) |
| `refresh` | 1 | AJAX partial-content update flag (default `False`): appends `*r=<id>` / `eSiteLoad(...)` / `class='eSiteRefreshable'` + `*aAJAX=1` on Tabs (on-demand tab loading), Forms/Tables with buttons, sorting, paging, Calendar scroll, and Tree expand | **Not supported** (low/no impact notice; STW uses `stwWS` / WebSocket partial updates) |
| `reload` | 0 | Repopulates form/hidden/key fields from `eSiteParameters` saved on POST for the session/content (or session ID when `Val(reload) > 1`); deletes saved rows when falsy | **Not supported** (low/no impact notice) |
| `live`, `grid`, `transpose`, `frame`, `pages`, `attributes`, `id`, `form` | 0 | Various eSite layout/rendering flags | **Not supported / Obsolete** (`grid` inline table editing in STW is driven automatically by `key="..."` + CUD buttons or bulk edit) |

### Critical `WebCSAVI` Caveats

1. **`enabled` & `visible` evaluation**: eSite runs `Evaluate()` on `enabled` and `visible` (supporting VBScript and `esite;ismember;Group1,Group2` — e.g. `WebCSAVI` contents `4954`, `5235`, `5273`, `5275` use `enabled="esite;ismember;Livello 3,Livello 4,CSA"`). STW runs `WBPL` on `\s(...)` and natively evaluates `stwismember;role1,role2` and `stwisnotmember;role1,role2` (with `root` bypassing `stwismember`) into `"true"`/`"false"`, which drives `settings.get("visible") === "false"` and `parseSettingBoolean(enabled)`. Custom VBScript expressions still require SQL-computed flags (`@@fEnabled`) or WBOL `<visibility>` rules.
2. **Quotes inside `\s('...')`**: `WebCSAVI` contains single quotes inside `\s('...')` (e.g. `\s('caption='<i class="..."></i> Ticket' key="fid" ')`). STW's regex `/(\\[aAs])(?:\('([^]*?)'\))/` matches up to `')` and `readSettings` accepts `"..."`, `'...'`, or bare tokens, but double-quoting outer values (`caption="..."` with single-quoted inner HTML attributes) is much safer.

---

## 4. Form Buttons & Actions (`b(...)`)

### Syntax Change

- **eSite**: `b('[destPage];caption;[image];object;routine[;arg1;arg2...]')` + optional `p(...)`
- **STW**: `b('[destUuidOrPath];stwAction[;connector;command...]')p(...)t('caption')` (server-signed via HMAC `data-stw-action-token`)

### Action Mapping (`WebCSAVI` counts)

| eSite Action | `WebCSAVI` Count | STW Action (`stwActions.js`) | Notes |
| --- | ---: | --- | --- |
| `esite;insert` | 45 | `stwinsert;<connector>;<SELECT or EXEC>` | SQL CUD **requires** explicit connector & command + `\s('key="..."')` |
| `esite;update` | 1 | `stwupdate;<connector>;<SELECT or EXEC>` | Same requirement |
| `esite;delete` | 3 | `stwdelete;<connector>;<SELECT or EXEC>` | Same requirement |
| `esite;filter` | 6 | `stwfilter` | Merges non-`stw*` fields into querystring |
| `esite;find` | 0 | `stwsearch` | Replaces querystring with non-`stw*` fields |
| `esite;reset` | 0 | `stwreset` | HTML `<button type="reset">` |
| `esite;logon` | 3 | `stwlogon` (or `stwlogoff` if empty credentials) | Prefer `stwCommon` Log on (`c5NFNrQaPOxr4yZ4Po3oMwV`) / Log off (`c3E8j7GKWTKU1z92E74cWfk`) shortcuts; `b('82;Esci;;esite;logon;;')` in `WebCSAVI` is a logoff button |
| `esite;changepwd` | 1 | `stwpwdreset` | Prefer `stwCommon` Profile (`p6Pi26Pas1d6yjlGSUVUi3s`) / Change password (`c7vfs2nNIc8Vf5mA0E1GJNx`) |
| `esite;setpwd`, `esite;checkpwd`, `esite;oslogon`, `esite;dslogon` | 1 (`setpwd`) | *(no direct 1:1 action)* | User/password admin is handled by `stwCommon` Users (`p62eCggnWTgLCY38i1hS3Mo`) / Studio / `STWSecurity` |
| `esite;go` | 6 | `stwsubmit` | Direct 1:1 equivalent (submits form / navigates to destination) |
| `<datasource>;<proc>` (`webbase;spEsiteHandleEntity`, `webbase;spEsiteResetPassword`) | 2 | `stwsubmit;<connector>;EXEC <proc> ...` | Review procs targeting `eSiteEntities` against `users.json` / `STWSecurity` |
| `vbscript;<func>` (`vbscript;HandleEntity`) | 1 | Node connector or Studio user management | VBScript is not executed in STW |

- **Framework field prefix**: eSite reserved `eSite*` (e.g. `eSiteKeyValue`); STW reserves `stw*` (stripped before passing fields to connectors).

---

## 5. WBPL (Placeholders & Query Expansion)

Comparing `ExpParse` / `ExpValue` / `ExpClean` in [reference/WebPage.cls](../reference/WebPage.cls) and `query.htm` in [reference/esite.chm](../reference/esite.chm) against `webspinner/stwComponents/stwWBPL.js` and `stwSession.js` (note: eSite WBPL is slightly more flexible than STW WBPL):

1. **Placeholder prefixes**: eSite uses `@` (query/cookie), `@@` (form/record/session/app/server), and `@*` (system query params like `@*o113`, `@*p` — 3 queries in `WebCSAVI`). STW's regex matches `@`, `@@`, `@@@` (`@@@` was an exploratory idea and is unused in practice), with no `*` in identifiers (`@*o...` becomes `@orderby`). Migration targets `@` and `@@` only, normalizing eSite-only forms (`@*...`, unquoted `...` lists, and unquoted SQL string placeholders).
2. **Case-insensitivity**: Both are case-insensitive (`Option Compare Text` vs `PlaceholderMap` lowercasing).
3. **Value lists (`...`)**: eSite supports unquoted `@x...` and arbitrary single-character delimiters (`'@x'...`, `|@x|...`). STW supports quoted (`'@x'...`, `"@x"...`) and unquoted (`@x...`) value lists (3 queries in `WebCSAVI` use `...`), but not arbitrary single-character delimiters like `|@x|...`.
4. **SQL single-quote escaping**:
   - eSite (`IsSQL=True`) doubles `'` on **all** `@`/`@@` expansions except when wrapped in pipes `|@param|` (0 uses in `WebCSAVI`).
   - STW (`stwWBPL.js`) doubles quotes **only** when the placeholder itself is quoted (`'@ph'` / `"@ph"`); **unquoted** `@ph` (and `@ph...`) is substituted raw. Audit unquoted placeholders in SQL queries during migration.
5. **Optional clauses `[...]` and `{...}`** (58 queries in `WebCSAVI`):
   - Both evaluate `[...]` before `{...}` with `{` / `}` acting as operator boundaries, dropping `[...]` + adjacent operator word when empty and dropping `{...}` when all contained placeholders are empty.
6. **Default parameters (`fParameters`)**: eSite evaluates `;name=defaultExpr;` (including `=VBScript`). STW stores `parameters` on `<query>`; `WebCSAVI` has 0 contents using `fParameters`.

### `eSite*` -> `stw*` Placeholder Mapping

| eSite Placeholder | STW Placeholder | `WebCSAVI` Count | Notes |
| --- | --- | ---: | --- |
| `@@eSiteLoginId` | `@@stwloginid` | 24 | Persistent user ID (`-3` for Guest) |
| `@@eSiteLogin` | `@@stwlogin` | 8 | Login username |
| `@@eSiteLoginFullName` | `@@stwloginname` | 3 | Full name |
| `@@eSiteSessionLanguage` | `@@stwlanguage` | 2 | Active session language |
| `@@eSiteLanguage` | `@@stwdefaultlanguage` | 0 | Portal default language |
| `@@eSiteKeyValue` | `@@stwkeyvalue` | 14 | Last inserted/updated/deleted record key |
| `@@eSiteErr` / `@@eSiteErrDescription` | *(runtime error handling)* | 5 (+1 `@@eSiteErroDescription` typo) | Replaced by `stwError` / action results |
| `@@eSiteCurrentContent` | *(content context)* | 2 | No direct 1:1 placeholder |
| `@@eSiteCurrent`, `@@eSiteSessionID`, `@@eSiteSessionDecimalSeparator`, `@@eSiteQueryColumns`, `@@eSiteFileName`, `@@eSiteFileSize`, `@@eSiteFileType`, `@@eSitePresetFileName`, `@@eSiteManage`, `@@eSiteVerbose`, `@@eSiteDisableForms`, `@@eSiteParameters`, `@@eSiteKeyExpires`, `@@eAttribute*` | *(various / obsolete)* | 0 | STW adds `@@stwnow`, `@@stwrows`, `@@query_string`, `@@stwversion`, `@@stwallow_ai` |

---

## 6. Security, Users, RBV, Connectors & Non-WBLL Gaps

### Built-in Account & Utility Components (`stwCommon` Webbaselet)

Logon, logoff, password recovery, profile, change password, and user administration are already provided by the built-in **STW Common** webbaselet (`webbaselets/stwCommon.wbol`, `uuid="a5HkpiOOQZesbwiQfOyF7hB"`, slug `stwc`). Map eSite account/auth/user-admin pages and contents to `shortcut` / `<option ref="...">` references to `stwCommon` UUIDs rather than migrating legacy `eSiteEntities` SQL forms:

- **Log on**: `c5NFNrQaPOxr4yZ4Po3oMwV` (`/stwc/account/logon`)
- **Log off / signed-in user bar**: `c3E8j7GKWTKU1z92E74cWfk` (`/stwc/account/log-off`)
- **Password recovery (modal)**: `c3FBW4GyPw2N8DhxtFncwNT` (`/stwc/account/password-recovery`)
- **Profile page**: `p6Pi26Pas1d6yjlGSUVUi3s` (`/stwc/account/profile`)
- **Change password**: `c7vfs2nNIc8Vf5mA0E1GJNx`
- **Users admin page**: `p62eCggnWTgLCY38i1hS3Mo` (`/stwc/admin/users`)
- **Reusable widgets**: Search (`c5hu0R0BOZqvwaeyvZ9Q0Mh`), Languages (`c71FTIWQJ1oO1U7tbtJi1Gj`), Breadcrumbs (`c5frCCWxZlrOqrWFI3Mb0wd`), Message modal (`c8HsLk3VqP0aWm2NyR6DfZ`).

### Users (`eSiteEntities` -> `users.json`)

- `WebCSAVI` has **32 users** (`fGroup=0`, 31 with plaintext passwords since `eSitePwdCipher=False` in [portal/global.asa](../portal/global.asa), 0 disabled) and **11 groups** (`fGroup=1`).
- Target `users.json` record shape (`stwSecurity.js`):
  `{ user, name, password ("saltHex:hashHex", PBKDF2-SHA-256, 100,000 iterations), roles ("comma,separated"), email, [externalId], [id] }`
- Preserve numeric `id` from `eSiteEntities.fId` (`stwSecurity.js` reads `person.id` into `@@stwloginid`) so existing `DataCSAVI` foreign keys (`fUserId`, etc.) remain valid.

### Roles & Built-in Group Mapping

- **Mandatory STW roles** (`stwSecurity.js`): `root`, `administrator`, `guest`, `user`, `developer`, `leaddeveloper`, `seo`, `ai_agent` (`guest` and `ai_agent` are exclusive; implications: `root` -> `user, leaddeveloper, administrator`; `administrator` -> `user`; `developer` -> `user`; `seo` -> `user`; `leaddeveloper` -> `developer, seo`).
- **eSite built-in groups**: `-4 Administrators` -> `administrator`, `-2 Guests` -> `guest`, `-1 Users` -> `user`, `-8 Developers` -> `developer`, `-6 Webmasters` -> `seo`, `-7 Translators` -> `developer`.
- **Custom `WebCSAVI` groups**: `Livello 1`, `Livello 2`, `Livello 3`, `Livello 4`, `CSA` — normalize spaces to match WBOL `CustomRoleIdType` (`[A-Za-z][A-Za-z0-9_-]*`, e.g. `Livello_1` / `livello-1`, `CSA`).

### RBV Visibility (`eSiteAuthorizations` -> `<visibility>`)

- **Same evaluation model**: Both climb Content -> Page -> Area hierarchy -> Portal, apply logical OR across the session's roles at the first level where any role matches, and treat the portal `mainpage` (`fHomePage`) as visible by default.
- eSite `fVisibility`: `0` -> `visibility="false"`, non-zero (`-1` or `1`) -> `visibility="true"`.
- STW webbase root `<visibility>` must declare all mandatory roles plus every custom role referenced anywhere in the document (`portalRoleIds` keyref in `wbol.xsd`).

### Connectors (`eSiteDataSources` -> `connectors.json`)

`WebCSAVI` has 4 rows in `eSiteDataSources`:

- `eSite`: Internal webbase datasource — obsolete once migrated to `webbase.wbol` + `users.json`, **except** `WebCSAVI` has queries referencing `eSiteEntities` (18), `eSiteRelations` (12), and `eSiteAuthorizations` (2) that need review.
- `data`: `DataCSAVI` OLE DB -> `mssql://localhost/DataCSAVI;windowsAuth=true;...`
- `webbase`: `WebCSAVI` OLE DB -> keep only if transitional queries still target it.
- `search`: Windows Indexing Service (`search.collatordso`) — unsupported in STW.

### Scripting, ASP & Client-Side Gaps

- **VBScript scope & strategy**: VBScript has been kept to a minimum (if not zero) in portals over the last 15 years. Rather than building a full VBScript transpiler, the migrator will deterministically auto-convert recurring idioms (`=Now()` -> `@@stwnow`, bitwise `cint(...) and N`, `esite;ismember;...`) and report any rare custom VBScript for manual conversion to SQL, client `j(...)`, or a `node` connector script.
- `eSiteTexts` `fLanguage='vbscript'` (`HandleEntity`, `Max`, `IIf`, `SendMail` via CDO SMTP) -> STW `stwMailConnector.js` / Studio user management.
- Client/ASP files in [portal/](../portal): `scripts/esite.js` (`eSitePopup`, `eSiteRefresh`, `eSiteGC`, `eSiteSC`, `eSitePopupList`, `eSiteSetupPopupList`, `eSitePopupListResponse`), `kv-jsonform.js`, `kvSchedule.js`, `kvTags.js`, `styles/site.css.asp`, `download.asp`, `export.asp`, `print.asp`, `state.asp`.
  - `eSitePopupListResponse(event, dest, value, label, ...)` works with `eSitePopupList` / `eSiteSetupPopupList` to open a popup content for choice selection and write the selected value/label back into the calling form element.
- **17 layouts** in `WebCSAVI` contain `=VBScript` expressions (e.g. `=Now` -> `@@stwnow`, `=cint("0@etype") and 1`) that must be rewritten to SQL/WBPL/JS.
- **XML sanitization**: `portale.csavi.it.xml` contained 8 `0x1F` control characters; sanitize text pulled from `WebCSAVI` before emitting `webbase.wbol`.
