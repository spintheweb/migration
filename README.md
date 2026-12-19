# Spin the Web Migration

Tooling and documentation to migrate **KeyVisions eSite** (`esite`) portals to **Spin the Web** portals.

## Background

1. **Spin the Web** is the evolution of **KeyVisions eSite** (`esite`).
2. `esite` was coded in **VB6**, **Classic ASP**, and **VBScript**, built to work on **IIS** (dating back to **1998**).
3. `esite` is **case-insensitive** (`Option Compare Text` in [WebPage.cls](reference/WebPage.cls)).
4. `esite.dll` is the eSite counterpart to **Webspinner**: a COM component (source in [reference/WebPage.cls](reference/WebPage.cls), class `eSite.WebPage`) exposing the public interface:
   - `Section(SectionId, [pageId])`
   - `Content(ContentId, [Parameters])`
   - `Attributes(AttributeNum, [pageId], [standard])`
   - `eSiteConnectionString` (`Get` / `Let`)
5. `esite.dll` is registered on IIS and initialized/used in the portal's `global.asa`.
6. `esite.dll`'s public methods are also called from the portal's `default.asp` to stream sections, contents, and attributes.
7. **KeyVisions eSite Manager** (`eSiteManager.exe`) is the predecessor of **Spin the Web Studio**, which already covers all of eSite Manager's capabilities and more.
8. KeyVisions eSite is based on **WBDL (Webbase Description Language)**, which is very similar to **WBOL (Webbase Ontology Language)**. However, instead of being stored in an XML file, it is stored in a relational database (**MS SQL Server**). `esite.dll` (also known as the **interpreter**) maintained a persistent connection to the `webbase` database, generating ongoing SQL command traffic between the DB and the interpreter, whereas **Webspinner** loads and keeps the entire webbase in memory.
9. `eSiteManager.exe` is capable of exporting **WBDL (Webbase Description Language)**, which is very similar to **WBOL**.

## Objective

Given a KeyVisions eSite portal (via its MS SQL Server `webbase` database and/or WBDL export), generate the corresponding Spin the Web portal files:

- `webbase.wbol`
- `users.json`
- `connectors.json`

## Placeholders (`eSite*` -> `stw*`)

Examined from `ExpValue`, `Session`, and `Application` references in [reference/WebPage.cls](reference/WebPage.cls), the `WebCSAVI` database, and Webspinner (`stwSession.js` / `stwActions.js` / `stwSecurity.js`):

| eSite Placeholder / Key | Spin the Web Equivalent | Notes / Usage in `WebCSAVI` |
| --- | --- | --- |
| `@@eSiteLoginId` | `@@stwloginid` | Persistent user ID (`-3` for Guest; 24 uses) |
| `@@eSiteLogin` | `@@stwlogin` | Login username (8 uses) |
| `@@eSiteLoginFullName` | `@@stwloginname` | Full name (3 uses) |
| `@@eSiteSessionLanguage` | `@@stwlanguage` | Active session language (2 uses) |
| `@@eSiteLanguage` | `@@stwdefaultlanguage` | Portal default language from `Application` |
| `@@eSiteKeyValue` | `@@stwkeyvalue` | Last inserted/updated/deleted record key (14 uses) |
| `@@eSiteErr` / `@@eSiteErrDescription` | Runtime error number / message | 5 uses (plus 1 source typo `@@eSiteErroDescription`) |
| `@@eSiteCurrentContent` | `@@stworigin` | Current content UUID (`this.uuid`; 2 uses) |

Additional `WebPage.cls` placeholders and session/application keys (not all mapped 1:1):

- Session/runtime keys: `@@eSiteCurrent`, `@@eSiteSessionID`, `@@eSiteSessionDecimalSeparator`, `@@eSiteQueryColumns`, `@@eSiteFileName`, `@@eSiteFileSize`, `@@eSiteFileType`, `@@eSitePresetFileName`, `@@eSiteManage`, `@@eSiteVerbose`, `@@eSiteDisableForms`, `@@eSiteParameters`, `@@eSiteKeyExpires` (legacy licensing, obsolete).
- Page/area/site attribute placeholders: `@@eAttributeSiteName`, `@@eAttributeSiteIcon`, `@@eAttributeSiteImage`, `@@eAttributeSiteInfo`, `@@eAttributeAreaName`, `@@eAttributeAreaIcon`, `@@eAttributeAreaImage`, `@@eAttributePageTitle`, `@@eAttributePageIcon`.
- Built-in form action target `esite;...` (`insert`, `update`, `delete`, `logon`, `find`, `filter`, `reset`, `submit`, etc.) and client JS helpers (`eSiteRefresh` fetches a content to replace/insert in the DOM -> `stwWS.send` `PATCH` request; `eSitePopup` wraps the fetched content in a modal dialog -> `stwWS.send` `PATCH` request with `options: { section: "modal" }`; `eSiteGC`/`eSiteSC` -> `stwGC`/`stwSC`).
- Server-side `=VBScript` expressions were executed via an eSite VBScript session (`=Now()` maps to `@@stwnow`; other VBScript expressions are obsolete/antique in modern portals); Windows Indexing Service (`search.collatordso`) is likewise obsolete (superseded by Windows Search).

## Example Databases (`connectors.json`)

[connectors.json](connectors.json) defines two MS SQL Server connectors:

### `webbase` (`WebCSAVI`)

Relational webbase definition consisting of **12 base tables** and **6 views** (`eSiteViewAreas`, `eSiteViewContents`, `eSiteViewLinks`, `eSiteViewPages`, `eSiteViewProperties`, `eSiteViewTexts`):

| Table | Rows | Purpose |
| --- | ---: | --- |
| `eSiteSites` | 1 | Root portal metadata (`fId`, `fName`, `fURL`, `fHomePage`, `fLanguage`, `fProtocol`, `fKeywords`, `fDescription`, `fCodeBehind`, `fGUID`) |
| `eSiteAreas` | 15 | Area hierarchy via `fParentArea`, `fSiteId`, `fMainPage`, `fSequence`, `fGUID` |
| `eSitePages` | 60 | Pages within areas (`fAreaId`, `fTitle`, `fIcon`, `fTemplate` [`default.asp`, `export.asp`, `none.asp`], `fSettings`, `fKeywords`, `fDescription`, `fCodeBehind`, `fGUID`) |
| `eSiteContents` | 277 | Page contents (`fPageId`, `fSection`, `fSequence`, `fRenderAs`, `fCSSClass`, `fDataSource`, `fQuery`, `fParameters`, `fCodeBehind`, `fIdRef` for shortcuts, `fGUID`) |
| `eSiteTexts` | 445 | Localized text & layout store keyed by `(fLanguage, fId)` (`it`, `en`, plus special `vbscript`/`schema` entries). Localized fields reference `eSiteTexts.fId`, and each content's layout string is stored under `fId = eSiteContents.fId` |
| `eSiteLinks` | 59 | Navigation links (`fFromContent`, `fToPage`, `fLinkTitle`, `fParameters`, `fSequence` with bit-packed menu nesting levels) |
| `eSiteDataSources` | 4 | Data sources (`eSite`, `data`, `webbase`, `search`) -> target `connectors.json` |
| `eSiteEntities` | 43 | Users (`fGroup=0`) and groups (`fGroup=1`), including built-in negative IDs (`-8` Developers, `-7` Translators, `-6` Webmasters, `-5` Administrator, `-4` Administrators, `-3` Guest, `-2` Guests, `-1` Users) -> target `users.json` and webbase `<visibility>` roles |
| `eSiteRelations` | 57 | User/group membership (`fParentId`, `fChildId`) |
| `eSiteAuthorizations` | 228 | Visibility rules (`fEntityId`, `fSiteId`, `fAreaId`, `fPageId`, `fContentId`, `fVisibility` where `0` = hidden and non-zero `-1`/`1` = visible; evaluated Content -> Page -> Area hierarchy -> Site, OR'd across a user's groups) |
| `eSiteImageMaps` | 20 | Imagemap regions (`fImage`, `fKeyValue`, `fShape`, `fCoords`) |
| `eSiteParameters` | 3 | Transient session parameter storage (runtime only, not migrated) |

#### Key `eSiteContents` Conventions

- **`fRenderAs` enum** (`WebPage.cls`): `-100` Text, `-101` AreaLinks, `-102` PageLinks, `-103` IndexedLinks, `-104` PathLinks, `-105` Tabs, `-200` List, `-300` Table, `-301` Cube, `-400` Tree, `-500` Form, `-600` Graph, `-601` ImageMap, `-700` Shortcut, `-800` Calendar, `-900` Object, `-901` ServerCode, `-902` ClientCode.
- **`fSection` mapping** (`default.asp`): `1` = heading, `2` = left sidebar, `3` = main, `4` = right sidebar, `0` = inline/hidden (plus negative/custom sections).

### `data` (`DataCSAVI`)

Application domain database supporting the portal's runtime functionality:

- **23** user tables
- **11** views
- **22** stored procedures
- **17** functions (14 scalar, 2 table-valued, 1 inline table-valued)
- **10** triggers

## Usage

Define `connectors.json` at the repo root (or pass `--connectors <path>` / `CONNECTORS_PATH` in `.env`) and point `--portal` (or `PORTAL_PATH` in `.env`) to the eSite portal UNC share or local directory so `default.asp` and `global.asa` are read directly without copying portal files:

```bash
node src/migrate.js --portal "\\server\share\portal"
# or with PORTAL_PATH in .env:
npm run migrate
```

## Repository Layout

- `docs/` — migration specifications and architecture ([eSite vs Spin the Web Diff](docs/esite-vs-stw-diff.md), [Migration Design](docs/design.md)).
- `reference/` — eSite COM component source, binary, and documentation (`WebPage.cls`, `esite.dll`, `esite.chm`).
- `connectors.json` — database connector definitions (`webbase`, `data`, etc.).

> [!NOTE]
> Keep MS SQL Server connection credentials and optional `PORTAL_PATH` / `CONNECTORS_PATH` overrides in a local `.env` file (excluded by `.gitignore`).
