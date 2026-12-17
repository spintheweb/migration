import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, mkdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { extractPortalSnapshot, resolveConnectorsPath, resolvePortalPath } from "../src/db/extract.js";
import { parseArgs } from "../src/migrate.js";
import { resolveWebspinnerDir } from "../src/webspinner.js";
import { dedupeSlug, guidToUuid, normalizeRoleId, toSlug } from "../src/transform/ids.js";
import { rewritePlaceholders, sanitizeXmlText, transformQuery } from "../src/transform/wbpl.js";
import { buildIndexedLinksFallback, rewriteEsiteClientJs, transformWbll } from "../src/transform/wbll.js";
import { migrateSecurity } from "../src/transform/security.js";
import { buildWbol, formatSequence } from "../src/transform/wbol.js";
import { buildMigrationReport, classifyReviewItems } from "../src/report.js";
import { validateMigrationOutput } from "../src/validate.js";
import { STWLayout } from "../../webspinner/stwComponents/stwWBLL.js";

function newFindings() {
	return { manualReview: [], autoConverted: [], stwCommonReplacements: [] };
}

test("ids: guidToUuid, toSlug, dedupeSlug, normalizeRoleId", () => {
	const u1 = guidToUuid("w", "{765368B7-8041-4383-9F07-29723280E8CE}", "site:0");
	const u2 = guidToUuid("w", "765368b7-8041-4383-9f07-29723280e8ce", "site:0");
	assert.equal(u1, u2);
	assert.match(u1, /^w[0-9A-Za-z]{22}$/);

	const fallback = guidToUuid("c", null, "content:1");
	assert.match(fallback, /^c[0-9A-Za-z]{22}$/);

	assert.equal(toSlug('<i class="fas fa-user"></i> Utenti & Gruppi'), "utenti-gruppi");
	assert.equal(toSlug("stwc"), "stwc-page");

	const used = new Set();
	assert.equal(dedupeSlug("info", used), "info");
	assert.equal(dedupeSlug("info", used), "info-2");

	assert.equal(normalizeRoleId(-6, "Webmasters"), "seo");
	assert.equal(normalizeRoleId(-7, "Translators"), "developer");
	assert.equal(normalizeRoleId(5, "Livello 1"), "Livello_1");
});

test("wbpl: placeholder rewriting and XML 1.0 sanitization", () => {
	const findings = newFindings();
	const { text, strippedCount } = sanitizeXmlText("abc\u001Fdef\u0007");
	assert.equal(text, "abcdef");
	assert.equal(strippedCount, 2);

	const q = transformQuery(
		"SELECT * FROM t WHERE u = @@eSiteLoginId AND lang = '@@eSiteSessionLanguage' {ORDER BY [@*o113]}",
		{ location: "test" },
		findings
	);
	assert.equal(q, "SELECT * FROM t WHERE u = @@stwloginid AND lang = '@@stwlanguage' {ORDER BY [@orderby]}");

	const q2 = rewritePlaceholders("WHERE l LIKE '@*l5%' AND kv = '@@eSiteKeyValue' AND c = '@@eSiteCurrentContent'", { location: "test" }, findings);
	assert.equal(q2, "WHERE l LIKE '@letter%' AND kv = '@@stwkeyvalue' AND c = '@@stworigin'");
});

test("wbll: transforms symbols, uppercase + required, choices, buttons, settings, and compiles with STWLayout", async () => {
	const findings = newFindings();
	const pageIdToUuid = new Map([[914, "p0000000000000000000914"], [82, "p0000000000000000000082"]]);
	const contentIdToUuid = new Map([[500, "c0000000000000000000500"]]);
	const pageIdToPath = new Map([[914, "/main-area/home"], [82, "/main-area/sub"]]);
	const contentIdToPath = new Map([[500, "/main-area/home/embed"]]);
	const ctx = {
		location: "test:wbll",
		renderAs: -500,
		pageId: 914,
		connector: "data",
		query: "SELECT * FROM dbo.tTicket",
		pageIdToPath,
		contentIdToPath,
		pageIdToUuid,
		contentIdToUuid,
		isTabPanel: false
	};

	const raw = [
		`\\s('caption="<i>Test</i>" period="month" error="err" ')`,
		`v('hidden;fGroup;0')`,
		`l('Data')e('|date;fData')`,
		`l('Note')M('fNote')\\a('style="width:100%\\; height:5em"')`,
		`l('Tipo')r(';4;2:4;1;A;2;B')`,
		`l('Cat')d(';;3;v1;g1;l1;v2;g1;l2')`,
		`a('82')t('Go')`,
		`a('*t')t('Here')`,
		`o('500')`,
		`b('914;Salva;;esite;insert')`,
		`b('82;Esci;;esite;logon;;')`,
		`b('82;Go;;esite;go')`
	].join("\n");

	const transformed = transformWbll(raw, ctx, findings);
	assert.match(transformed, /\\s\('caption="<i>Test<\/i>" mode="month"'\)/);
	assert.match(transformed, /k\('fGroup;0'\)/);
	assert.match(transformed, /e\('date;fData'\)/);
	assert.match(transformed, /m\(';fNote'\)\\a\('style="width:100%; height:5em" required'\)/);
	assert.match(transformed, /r\(';4;2;1;A;2;B'\)/);
	assert.match(transformed, /d\(';;3;v1;l1;g1;v2;l2;g1'\)/);
	assert.match(transformed, /a\('\/main-area\/sub'\)t\('Go'\)/);
	assert.match(transformed, /A\('\/main-area\/home'\)t\('Here'\)/);
	assert.match(transformed, /o\('\/main-area\/home\/embed'\)/);
	assert.match(transformed, /b\('\/main-area\/home;stwinsert;data;SELECT \* FROM dbo\.tTicket'\)t\('Salva'\)/);
	assert.match(transformed, /b\('\/main-area\/sub;stwlogoff'\)t\('Esci'\)/);
	assert.match(transformed, /b\('\/main-area\/sub;stwsubmit'\)t\('Go'\)/);
	assert.ok(findings.autoConverted.some((a) => a.rule === "esite-go-button"));

	// Must compile cleanly in Webspinner's real STWLayout
	assert.doesNotThrow(() => new STWLayout(transformed));
	const wbllSession = { sessionId: "test-session", placeholders: new Map([["@@stwlanguage", "en"]]), baseurl: "", tz: "UTC" };
	await new STWLayout("k('fGroup;0')").render([], new Map(), wbllSession, "");
	assert.equal(wbllSession.placeholders.get("@@fgroup"), "0");

	// Tab panel omits redundant header/caption
	const tabPanelOut = transformWbll(`\\s('caption="Info" header="Sub" key="fId"')l('X')f`, { ...ctx, isTabPanel: true }, findings);
	assert.equal(tabPanelOut, `\\s('key="fId"')l('X')f`);
	assert.doesNotThrow(() => new STWLayout(tabPanelOut));

	// IndexedLinks fallback compiles cleanly
	const idxLayout = buildIndexedLinksFallback();
	assert.doesNotThrow(() => new STWLayout(idxLayout));
});

test("wbll: collapses \\n\\A(...) -> \\n(...), keeps \\A on List/Table/Form without warnings, and flags non-applicable", async () => {
	const findings = newFindings();
	const formOut = transformWbll(`\\A('class="band"')l('A')e\\n  \\A('class="stickyBottom"')b(';Save')`, {
		location: "test:form",
		renderAs: -500
	}, findings);
	assert.equal(formOut, `\\A('class="band"')l('A')e\\n('class="stickyBottom"')b(';stwsubmit')t('Save')`);
	assert.ok(findings.autoConverted.some((a) => a.rule === "newline-row-attrs"));
	assert.equal(findings.manualReview.length, 0);
	assert.doesNotThrow(() => new STWLayout(formOut));

	const tableFindings = newFindings();
	const tableOut = transformWbll(`\\A('style="opacity:0.3"')l('Name')f`, {
		location: "test:table",
		renderAs: -300
	}, tableFindings);
	assert.equal(tableOut, `\\A('style="opacity:0.3"')l('Name')f`);
	assert.equal(tableFindings.manualReview.length, 0);
	const rendered = await new STWLayout(tableOut).render(["name"], new Map([["@@name", "Alice"]]), {
		placeholders: new Map([["@@stwlanguage", "en"]]),
		baseurl: "",
		tz: "UTC"
	}, "tbody");
	assert.equal(rendered.HTML, `<tr style="opacity:0.3"><td>Alice</td></tr>`);

	const calFindings = newFindings();
	transformWbll(`\\A('class="x"')f`, { location: "test:cal", renderAs: -800 }, calFindings);
	assert.ok(calFindings.manualReview.some((m) => m.rule === "row-attributes-non-applicable"));

	// esite;ismember -> stwismember with role normalization and Webspinner evaluation
	const memberFindings = newFindings();
	const memberOut = transformWbll(`\\s('enabled="esite;ismember;Livello 3,Administrators,CSA"')e(';code')`, {
		location: "test:member",
		renderAs: -500
	}, memberFindings);
	assert.equal(memberOut, `\\s('enabled="stwismember;Livello_3,administrator,CSA"')e(';code')`);
	assert.ok(memberFindings.autoConverted.some((a) => a.rule === "setting-ismember"));
	assert.equal(memberFindings.manualReview.length, 0);
	const makeSess = (roles) => ({ sessionId: "test-session", roles, placeholders: new Map([["@@stwlanguage", "en"]]), baseurl: "", tz: "UTC" });
	assert.doesNotMatch((await new STWLayout(memberOut).render([], new Map(), makeSess(["Livello_3"]), "")).HTML, /\bdisabled\b/);
	assert.doesNotMatch((await new STWLayout(memberOut).render([], new Map(), makeSess(["root"]), "")).HTML, /\bdisabled\b/);
	assert.match((await new STWLayout(memberOut).render([], new Map(), makeSess(["Livello_1"]), "")).HTML, /\bdisabled\b/);
});

test("wbol & wbll: formatSequence rounds to <=2 decimals and rewriteEsiteClientJs converts refresh/popup/cookies", () => {
	assert.equal(formatSequence(1.100000023841858), "1.1");
	assert.equal(formatSequence(2.0999999046325684), "2.1");
	assert.equal(formatSequence(3.256), "3.26");
	assert.equal(formatSequence(2), "2");
	assert.equal(formatSequence(-0.0001), "0");

	const findings = newFindings();
	const contentIdToUuid = new Map([
		[645, "c0000000000000000000645"],
		[666, "c0000000000000000000666"],
		[5064, "c0000000000000000005064"],
		[5173, "c0000000000000000005173"],
		[5177, "c0000000000000000005177"]
	]);
	const ctx = { location: "test:js", contentIdToUuid };

	const js = [
		`eSiteSC(what, eSiteGC(what) ^ value);`,
		`eSiteRefresh('?*p=115&*r=645', 645);`,
		`eSiteRefresh('default.asp?*r=666', 666);`,
		`eSitePopup("/?*r=5064&idGruppo={@idGruppo}" + (id ? "&fId=" + id : ""), eSiteSetupPopupList);`,
		`eSitePopup("/?*r=" + idContent);`
	].join("\n");

	const outJs = rewriteEsiteClientJs(js, ctx, findings, { inWbllAttr: false });
	assert.match(outJs, /stwSC\(what, stwGC\(what\) \^ value\);/);
	assert.match(outJs, /fetch\("\/c0000000000000000000645"\);/);
	assert.match(outJs, /fetch\("\/c0000000000000000000666"\);/);
	assert.match(outJs, /fetch\("\/c0000000000000000005064\?idGruppo=\{@idGruppo\}" \+ \(id \? "&fId=" \+ id : ""\)\);/);
	assert.match(outJs, /eSitePopup\("\/\?\*r=" \+ idContent\);/);
	assert.ok(findings.manualReview.some((m) => m.rule === "legacy-esite-js-dynamic"));

	// Inside \a('...'), literal ') must never appear and STWLayout must compile cleanly
	const wbllPopup = [
		`b(';stwsearch')t('Del')\\a('onclick="eSitePopup('/?*r=5173&fId={@@fId}', function(){kvSchedule()}); return false"')`,
		`t(' ')a('.')\\a('onclick=\\'eSitePopup("/default.asp?*r=5177"); return false\\'')`
	].join("\n");
	const outWbll = transformWbll(wbllPopup, { ...ctx, renderAs: -500, pageId: 1 }, findings);
	assert.match(outWbll, /fetch\('\/c0000000000000000005173\?fId=\{@@fId\}' \)\.then\(function\(\)\{kvSchedule\(\)\}\)/);
	assert.match(outWbll, /fetch\("\/c0000000000000000005177"\)/);
	assert.doesNotThrow(() => new STWLayout(outWbll));
});

test("security & wbol: builds valid WBOL, users.json, and passes Webspinner validation", () => {
	const findings = newFindings();
	const snapshot = {
		sectionMap: new Map([[1, "header"], [2, "leftPanel"], [3, "main"], [4, "rightPanel"]]),
		sites: [{ fId: 0, fName: 1, fURL: "example.test/", fHomePage: 10, fLanguage: "en", fProtocol: "https://", fGUID: "{11111111-1111-1111-1111-111111111111}" }],
		areas: [{ fId: 1, fParentArea: null, fName: 2, fMainPage: 10, fSequence: 1, fGUID: "{22222222-2222-2222-2222-222222222222}" }],
		pages: [
			{ fId: 10, fAreaId: 1, fTitle: 3, fTemplate: "default.asp", fGUID: "{33333333-3333-3333-3333-333333333333}" },
			{ fId: 11, fAreaId: 1, fTitle: 4, fTemplate: "default.asp", fGUID: "{44444444-4444-4444-4444-444444444444}" }
		],
		contents: [
			{ fId: 100, fDescription: "Menu", fPageId: 10, fSection: 2, fSequence: 1, fRenderAs: -102, fDataSource: 1, fGUID: "{55555555-5555-5555-5555-555555555555}" },
			{ fId: 101, fDescription: "Draft", fPageId: 10, fSection: -3, fSequence: 1.100000023841858, fRenderAs: -500, fDataSource: 2, fQuery: "SELECT fId, fName FROM t", fGUID: "{66666666-6666-6666-6666-666666666666}" },
			{ fId: 102, fDescription: "PopupTarget", fPageId: 10, fSection: 0, fSequence: 3, fRenderAs: -500, fDataSource: 2, fQuery: "SELECT fId FROM t", fGUID: "{77777777-7777-7777-7777-777777777777}" }
		],
		texts: [
			{ fLanguage: "en", fId: 1, fText: "Test Site" },
			{ fLanguage: "en", fId: 2, fText: "Main Area" },
			{ fLanguage: "en", fId: 3, fText: "Home" },
			{ fLanguage: "en", fId: 4, fText: "Sub" },
			{ fLanguage: "en", fId: 5, fText: "Go Sub" },
			{ fLanguage: "en", fId: 101, fText: "\\s('key=\"fId\"')hl('Name')e b('11;Salva;;esite;update') a('.')\\a('onclick=\"eSitePopup('/?*r=102', eSiteSetupPopupList); return false\"')t('Open')" },
			{ fLanguage: "en", fId: 102, fText: "\\s('key=\"fId\"')hl('ID')e" }
		],
		links: [
			{ fFromContent: 100, fToPage: 10, fLinkTitle: 3, fParameters: "", fSequence: 0x1000000 },
			{ fFromContent: 100, fToPage: 11, fLinkTitle: 5, fParameters: "", fSequence: 0x1040000 }
		],
		dataSources: [
			{ fId: 1, fName: "eSite" },
			{ fId: 2, fName: "data" }
		],
		entities: [
			{ fId: -4, fName: "Administrators", fGroup: 1, fDisabled: 0 },
			{ fId: -3, fName: "Guest", fGroup: 0, fDisabled: 0 },
			{ fId: -2, fName: "Guests", fGroup: 1, fDisabled: 0 },
			{ fId: -1, fName: "Users", fGroup: 1, fDisabled: 0 },
			{ fId: 5, fName: "Livello 1", fGroup: 1, fDisabled: 0 },
			{ fId: 10, fName: "alice", fFullName: "Alice", fPassword: "secret", fDisabled: 0, fGroup: 0, fEmail: "a@test.it" }
		],
		relations: [
			{ fParentId: 5, fChildId: 10 }
		],
		authorizations: [
			{ fEntityId: 5, fSiteId: null, fAreaId: 1, fPageId: null, fContentId: null, fVisibility: -1 }
		],
		imageMaps: []
	};

	const security = migrateSecurity(snapshot, { pwdCipher: false }, findings);
	assert.equal(security.users.length, 1);
	assert.equal(security.users[0].id, "10");
	assert.equal(security.users[0].roles, "Livello_1");
	assert.match(security.users[0].password, /^[0-9a-f]{32}:[0-9a-f]{64}$/);

	const { xml, stats } = buildWbol(snapshot, security, { useCommon: true }, findings);
	assert.equal(stats.areas, 1);
	assert.equal(stats.pages, 2);
	assert.equal(stats.contents, 3);
	// Negative fSection=-3 must omit section attribute on Draft content
	assert.doesNotMatch(xml, /section="-3"/);
	// Float sequence noise rounded to <= 2 decimals
	assert.match(xml, /sequence="1\.1"/);
	assert.doesNotMatch(xml, /sequence="1\.1000/);
	// eSitePopup target content with fSection=0 promoted to section="modal"
	assert.match(xml, /section="modal"/);
	// Layout button target uses slash path instead of UUID
	assert.match(xml, /b\('\/main-area\/sub;stwupdate;data;SELECT fId, fName FROM t'\)/);

	const validation = validateMigrationOutput({
		wbolXml: xml,
		users: security.users,
		connectors: [{ id: "data", name: "data", language: "sql", connection: "mssql://localhost/DataTest" }]
	});
	assert.equal(validation.valid, true, JSON.stringify(validation.errors));
	assert.equal(validation.layoutsChecked, 2);
	assert.equal(validation.layoutsPassed, 2);

	const report = buildMigrationReport(stats, validation, findings, new Date("2026-12-17T06:22:45.000Z"));
	assert.match(report, /^# KeyVisions eSite -> Spin the Web Migration Report\n\nGenerated: `2026-12-17T06:22:45\.000Z`/);
	const extraFindings = {
		manualReview: [
			{ location: "content:1", rule: "custom-section-omitted", detail: "Omitted section" },
			{ location: "content:2", rule: "unsupported-setting", detail: "Dropped error setting" },
			{ location: "content:3", rule: "legacy-esite-table-query", detail: "References eSiteEntities" }
		],
		autoConverted: [],
		stwCommonReplacements: []
	};
	const classified = classifyReviewItems(extraFindings.manualReview);
	assert.equal(classified.notices.length, 2);
	assert.equal(classified.actionRequired.length, 1);
	const groupedReport = buildMigrationReport(stats, validation, extraFindings, new Date("2026-12-17T06:22:45.000Z"));
	assert.match(groupedReport, /## Action Required\n\nInspect each item below; Webspinner may interpret or render these differently\.\n\n### `legacy-esite-table-query` \(1\)\n\n1\. \*\*content:3\*\*/);
	assert.match(groupedReport, /## Notices \(Low \/ No Impact\)\n\n### `custom-section-omitted` \(1\)\n\n1\. \*\*content:1\*\*/);
});

test("extract & cli: resolves UNC portal paths, connectors.json, env fallbacks, and reports inaccessible portals", async () => {
	assert.equal(resolvePortalPath(""), "");
	assert.equal(resolvePortalPath("   "), "");
	assert.equal(resolvePortalPath("\\\\fileserver\\portals\\csavi\\"), "\\\\fileserver\\portals\\csavi");
	assert.equal(resolvePortalPath("//fileserver/portals/csavi/"), "\\\\fileserver\\portals\\csavi");
	assert.equal(resolvePortalPath("./local-portal"), resolve("./local-portal"));

	assert.deepEqual(
		parseArgs([], { PORTAL_PATH: "\\\\srv\\share\\site", CONNECTORS_PATH: "./custom.json", OUT_PATH: "./dist" }),
		{ portal: "\\\\srv\\share\\site", connectors: "./custom.json", out: "./dist", dryRun: false, useCommon: true, keepWebbase: false }
	);
	assert.deepEqual(
		parseArgs(["--portal", "\\\\other\\share\\app", "--connectors", "./c.json", "--dry-run"], { PORTAL_PATH: "\\\\srv\\share\\site" }),
		{ portal: "\\\\other\\share\\app", connectors: "./c.json", out: "./output", dryRun: true, useCommon: true, keepWebbase: false }
	);

	const tempRoot = await mkdtemp(join(tmpdir(), "stw-mig-"));
	try {
		const rootConnectors = join(tempRoot, "connectors.json");
		const portalDir = join(tempRoot, "remote-portal");
		const portalConnectors = join(portalDir, "connectors.json");
		const explicitConnectors = join(tempRoot, "explicit.json");
		await mkdir(portalDir, { recursive: true });
		await writeFile(portalConnectors, "[]", "utf8");
		await writeFile(explicitConnectors, "[]", "utf8");

		assert.equal(await resolveConnectorsPath({ connectorsPath: explicitConnectors, cwd: tempRoot }), explicitConnectors);
		assert.equal(await resolveConnectorsPath({ portalDir, cwd: tempRoot }), portalConnectors);

		await writeFile(rootConnectors, "[]", "utf8");
		assert.equal(await resolveConnectorsPath({ portalDir, cwd: tempRoot }), rootConnectors);

		await assert.rejects(
			() => resolveConnectorsPath({ connectorsPath: join(tempRoot, "missing.json"), cwd: tempRoot }),
			/Connectors file not found/
		);
		await assert.rejects(
			() => extractPortalSnapshot({ portalDir: join(tempRoot, "does-not-exist"), cwd: tempRoot }),
			/Portal directory is unreachable/
		);

		// Monorepo sibling layout resolves to d:\Projects\spintheweb\webspinner
		const siblingWebspinner = resolveWebspinnerDir({ env: {} });
		assert.equal(siblingWebspinner, resolve(process.cwd(), "..", "webspinner"));

		// Installed layout (<InstallDir>/migration) resolves parent <InstallDir>
		const installedRoot = join(tempRoot, "Webspinner");
		const installedMigration = join(installedRoot, "migration");
		await mkdir(join(installedRoot, "stwComponents"), { recursive: true });
		await mkdir(installedMigration, { recursive: true });
		await writeFile(join(installedRoot, "stwComponents", "stwWBOL.js"), "", "utf8");
		assert.equal(resolveWebspinnerDir({ env: {}, migrationRoot: installedMigration }), installedRoot);

		// WEBSPINNER_DIR override takes precedence
		assert.equal(
			resolveWebspinnerDir({ env: { WEBSPINNER_DIR: installedRoot }, migrationRoot: process.cwd() }),
			installedRoot
		);

		// process.loadEnvFile parses unquoted UNC PORTAL_PATH cleanly
		const envFile = join(tempRoot, ".env");
		await writeFile(envFile, "PORTAL_PATH=\\\\server\\share\\portal\nOUT_PATH=./output\n", "utf8");
		const prevPortalPath = process.env.PORTAL_PATH;
		const prevOutPath = process.env.OUT_PATH;
		try {
			process.loadEnvFile(envFile);
			assert.equal(process.env.PORTAL_PATH, "\\\\server\\share\\portal");
			assert.equal(process.env.OUT_PATH, "./output");
		} finally {
			if (prevPortalPath === undefined) delete process.env.PORTAL_PATH;
			else process.env.PORTAL_PATH = prevPortalPath;
			if (prevOutPath === undefined) delete process.env.OUT_PATH;
			else process.env.OUT_PATH = prevOutPath;
		}
	} finally {
		await rm(tempRoot, { recursive: true, force: true });
	}
});
