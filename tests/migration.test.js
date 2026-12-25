import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, mkdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { extractPortalSnapshot, parseSectionMapping, resolveConnectorsPath, resolvePortalPath } from "../src/db/extract.js";
import { parseArgs } from "../src/migrate.js";
import { resolveWebspinnerDir } from "../src/webspinner.js";
import { dedupeSlug, guidToUuid, normalizeRoleId, toSlug } from "../src/transform/ids.js";
import { rewritePlaceholders, sanitizeXmlText, transformQuery } from "../src/transform/wbpl.js";
import { buildIndexedLinksFallback, pickerResponseFields, rewriteEsiteClientJs, transformWbll } from "../src/transform/wbll.js";
import { migrateSecurity } from "../src/transform/security.js";
import { buildPortalUrl, buildWbol, formatSequence } from "../src/transform/wbol.js";
import { buildMigrationReport, classifyReviewItems } from "../src/report.js";
import { validateMigrationOutput } from "../src/validate.js";
import { STWLayout } from "../../webspinner/stwComponents/stwWBLL.js";

function newFindings() {
	return { manualReview: [], autoConverted: [], stwCommonReplacements: [] };
}

test("picker response classification excludes callbacks and unsupported expressions", () => {
	const simple = `\\A('onclick="eSitePopupListResponse(event, '@dest', '@@id', '@@label', '@@kind' )"')f`;
	assert.deepEqual(pickerResponseFields(simple)?.fields, ["@@id", "@@label", "@@kind"]);
	assert.equal(pickerResponseFields(`\\A('onclick="eSitePopupListResponse(event, '@dest', '@@id', '@@label', function(){save()})"')f`), null);
	assert.equal(pickerResponseFields(`\\A('onclick="eSitePopupListResponse(event, '@dest', getValue() )"')f`), null);
	assert.equal(pickerResponseFields(`${simple}${simple}`), null);
});

test("picker conversion: named-field mapping, readonly input + fa-list trigger, and clean result table", () => {
	const findings = newFindings();
	const resultRaw = `\\A('onclick="eSitePopupListResponse(event, '@dest', '@@fId', '@@fDescrizione' )" style="cursor:pointer"')l('Descrizione')f`;
	const response = pickerResponseFields(resultRaw);
	assert.ok(response);
	const pickerTargets = new Map([[5015, { uuid: "c0nc3aIAxm8RfTaRuH1nHzh", fields: response.fields }]]);

	const callerOut = transformWbll(
		`l('Legge 22')\\the\\a('maxlength="250" data-list="5015" data-dest="fIdLegge22 Legge22" data-qs="&idAttivita={@idAttivita}" autocomplete="off"')\\n`,
		{ location: "content:5016", renderAs: -500, pickerTargets },
		findings
	);
	assert.match(callerOut, /e\\a\('maxlength="250" autocomplete="off" readonly'\)/);
	assert.match(callerOut, /fa-list/);
	assert.match(callerOut, /data-stw-picker-map="fIdLegge22=fId, Legge22=fDescrizione"/);
	assert.match(callerOut, /data-stw-picker-qs="&idAttivita=\{@idAttivita\}"/);
	assert.doesNotMatch(callerOut, /\bdata-list=/);
	assert.doesNotMatch(callerOut, /\bdata-stw-picker-dest=/);
	assert.doesNotThrow(() => new STWLayout(callerOut));

	const resultOut = transformWbll(
		resultRaw,
		{ location: "content:5015", renderAs: -300, pickerResponse: response },
		findings
	);
	assert.match(resultOut, /v\(';;@@fId'\)\\a\('hidden data-stw-field="fId"'\)/);
	assert.match(resultOut, /v\(';;@@fDescrizione'\)\\a\('hidden data-stw-field="fDescrizione"'\)/);
	assert.doesNotMatch(resultOut, /stwfilter/);
	assert.doesNotMatch(resultOut, /eSitePopupListResponse/);
	assert.doesNotMatch(resultOut, /data-stw-picker-value-/);
	assert.doesNotThrow(() => new STWLayout(resultOut));
});

test("report: includes picker migration guidance only when needed", () => {
	const stats = { areas: 0, pages: 0, contents: 0, users: 0, stwCommonReplaced: 0 };
	const validation = { wbolParsed: true, layoutsPassed: 0, layoutsChecked: 0, errors: [] };
	const findings = newFindings();
	const report = () => buildMigrationReport(stats, validation, findings, "2026-12-21");
	assert.doesNotMatch(report(), /AI Assistant: complete `eSitePopupListResponse`/);
	findings.manualReview.push({ rule: "picker-manual", location: "content:1", detail: "Review picker" });
	assert.match(report(), /AI Assistant: complete `eSitePopupListResponse`/);
	assert.match(report(), /Preserve each callback's side effects/);
	findings.manualReview = [{ rule: "legacy-esite-js", location: "content:2", detail: "eSitePopupListResponse" }];
	assert.match(report(), /AI Assistant: complete `eSitePopupListResponse`/);
});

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

	// eSiteRelations ismember() SQL rewriting -> '@@stwroles'...
	const groupIdToRole = new Map([[-4, "administrator"], [8, "Livello_4"], [9, "Livello_3"], [225, "CSA"]]);
	const relFindings = newFindings();
	const relQ = transformQuery(
		"SELECT CASE WHEN EXISTS(SELECT TOP 1 fChildId FROM WebCSAVI.dbo.eSiteRelations WITH (NOLOCK) WHERE fChildId = CAST('@@eSiteLoginId' AS INT) AND fParentId IN (225, 9, 8)) THEN '' ELSE 'none' END AS visibile",
		{ location: "content:5254", groupIdToRole },
		relFindings
	);
	assert.equal(
		relQ,
		"SELECT CASE WHEN ('CSA' IN ('@@stwroles'...) OR 'Livello_3' IN ('@@stwroles'...) OR 'Livello_4' IN ('@@stwroles'...) OR 'root' IN ('@@stwroles'...)) THEN '' ELSE 'none' END AS visibile"
	);
	assert.ok(relFindings.autoConverted.some((a) => a.rule === "esite-relations-ismember"));
	assert.equal(relFindings.manualReview.some((m) => m.rule === "legacy-esite-table-query"), false);

	const notExistsQ = transformQuery(
		"IF (NOT EXISTS(SELECT * FROM dbo.eSiteRelations WHERE fChildId = @@eSiteLoginId AND fParentId = -4)) EXEC dbo.spAutorizzaUtente '@fId', '@@eSiteLogin'",
		{ location: "content:4983", groupIdToRole },
		relFindings
	);
	assert.equal(
		notExistsQ,
		"IF (NOT ('administrator' IN ('@@stwroles'...) OR 'root' IN ('@@stwroles'...))) EXEC dbo.spAutorizzaUtente '@fId', '@@stwlogin'"
	);

	// Unmapped group ID stays intact and is flagged
	const unmappedFindings = newFindings();
	const unmappedQ = transformQuery(
		"SELECT * FROM t WHERE EXISTS(SELECT 1 FROM dbo.eSiteRelations WHERE fChildId = @@eSiteLoginId AND fParentId = 999)",
		{ location: "content:999", groupIdToRole },
		unmappedFindings
	);
	assert.match(unmappedQ, /eSiteRelations/);
	assert.ok(unmappedFindings.manualReview.some((m) => m.rule === "legacy-esite-table-query"));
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
		`v(';;=Now')`,
		`h('fDataUltimaModifica;=Now()')`,
		`e('|datetime-local;fWhen;=Now()')`,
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
	assert.match(transformed, /v\(';;@@stwnow'\)/);
	assert.match(transformed, /h\('fDataUltimaModifica;@@stwnow'\)/);
	assert.match(transformed, /e\('datetime-local;fWhen;@@stwnow'\)/);
	assert.ok(findings.autoConverted.some((a) => a.rule === "vbscript-now"));
	assert.equal(findings.manualReview.some((m) => m.rule === "vbscript-now"), false);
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
	const { HTML: nowHtml } = await new STWLayout("v(';;@@stwnow')h('fDataUltimaModifica;@@stwnow')").render([], new Map(), wbllSession, "");
	assert.match(nowHtml, /\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/);
	assert.doesNotMatch(nowHtml, /\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?Z/);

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
	assert.match((await new STWLayout(memberOut).render([], new Map(), makeSess(["Livello_3"]), "")).HTML, /<input\b/);
	assert.match((await new STWLayout(memberOut).render([], new Map(), makeSess(["root"]), "")).HTML, /<input\b/);
	const disabledMemberHtml = (await new STWLayout(memberOut).render([], new Map(), makeSess(["Livello_1"]), "")).HTML;
	assert.match(disabledMemberHtml, /<output\b/);
	assert.doesNotMatch(disabledMemberHtml, /<input\b/);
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
		`eSiteRefresh("/?*r=645&fId=" + id, 645);`,
		`eSitePopup("/?*r=5064&idGruppo={@idGruppo}" + (id ? "&fId=" + id : ""), eSiteSetupPopupList);`,
		`eSitePopup("/?*r=" + idContent);`
	].join("\n");

	const outJs = rewriteEsiteClientJs(js, ctx, findings, { inWbllAttr: false });
	assert.match(outJs, /stwSC\(what, stwGC\(what\) \^ value\);/);
	assert.match(outJs, /stwWS\.send\(JSON\.stringify\(\{ method: "PATCH", resource: "c0000000000000000000645" \}\)\);/);
	assert.match(outJs, /stwWS\.send\(JSON\.stringify\(\{ method: "PATCH", resource: "c0000000000000000000666" \}\)\);/);
	assert.match(outJs, /stwWS\.send\(JSON\.stringify\(\{ method: "PATCH", resource: "c0000000000000000000645", search: "\?fId=" \+ id \}\)\);/);
	assert.match(outJs, /stwWS\.send\(JSON\.stringify\(\{ method: "PATCH", resource: "c0000000000000000005064", options: \{ section: "modal" \}, search: "\?idGruppo=\{@idGruppo\}" \+ \(id \? "&fId=" \+ id : ""\) \}\)\);/);
	assert.match(outJs, /eSitePopup\("\/\?\*r=" \+ idContent\);/);
	assert.ok(findings.manualReview.some((m) => m.rule === "legacy-esite-js-dynamic"));
	assert.doesNotMatch(outJs, /\bfetch\(/);

	// Inside \a('...'), literal ') must never appear, HTML attribute quotes stay intact, and STWLayout must compile cleanly
	const wbllPopup = [
		`b(';stwsearch')t('Del')\\a('onclick="eSitePopup('/?*r=5173&fId={@@fId}', function(){kvSchedule()}); return false"')`,
		`t(' ')a('.')\\a('onclick=\\'eSitePopup("/default.asp?*r=5177"); return false\\'')`
	].join("\n");
	const outWbll = transformWbll(wbllPopup, { ...ctx, renderAs: -500, pageId: 1 }, findings);
	assert.match(outWbll, /stwWS\.send\(JSON\.stringify\(\{ method: 'PATCH', resource: 'c0000000000000000005173', options: \{ section: 'modal' \}, search: '\?fId=\{@@fId\}' \}\)\)/);
	assert.doesNotMatch(outWbll, /\.then\(/);
	assert.ok(findings.manualReview.some((m) => m.rule === "esite-ws-callback"));
	assert.match(outWbll, /stwWS\.send\(JSON\.stringify\(\{ method: "PATCH", resource: "c0000000000000000005177", options: \{ section: "modal" \} \}\)\)/);
	assert.doesNotMatch(outWbll, /\bfetch\(/);
	assert.doesNotThrow(() => new STWLayout(outWbll));

	const legacyFindings = newFindings();
	const legacyJs = [
		`eSitePopupListResponse(event, '@dest', '@@fId', '@@fDescrizione');`,
		`eSitePopupListResponse(event, '@dest', '@@fId', '@@fDescrizione');`,
		`document.getElementById('eSitePopupList').style.display = 'none';`
	].join("\n");
	rewriteEsiteClientJs(legacyJs, ctx, legacyFindings, { inWbllAttr: false });
	const legacyMatch = legacyFindings.manualReview.find((m) => m.rule === "legacy-esite-js");
	assert.ok(legacyMatch);
	assert.equal(
		legacyMatch.detail,
		"Script references remaining legacy eSite JS helper(s): eSitePopupListResponse, eSitePopupList"
	);
});

test("security & wbol: builds valid WBOL, users.json, and passes Webspinner validation", () => {
	const findings = newFindings();
	assert.equal(parseSectionMapping("").get(5), "footer");
	const snapshot = {
		sectionMap: parseSectionMapping(""),
		sites: [{ fId: 0, fName: 1, fURL: "example.test/", fHomePage: 10, fLanguage: "en", fProtocol: "https://", fGUID: "{11111111-1111-1111-1111-111111111111}" }],
		areas: [{ fId: 1, fParentArea: null, fName: 2, fMainPage: 10, fSequence: 1, fGUID: "{22222222-2222-2222-2222-222222222222}" }],
		pages: [
			{ fId: 10, fAreaId: 1, fTitle: 3, fTemplate: "default.asp", fGUID: "{33333333-3333-3333-3333-333333333333}" },
			{ fId: 11, fAreaId: 1, fTitle: 4, fTemplate: "default.asp", fGUID: "{44444444-4444-4444-4444-444444444444}" },
			{ fId: 12, fAreaId: 1, fTitle: 6, fTemplate: "export.asp", fGUID: "{88888888-8888-8888-8888-888888888888}" },
			{ fId: 13, fAreaId: 1, fTitle: 7, fTemplate: "none.asp", fGUID: "{99999999-9999-9999-9999-999999999999}" },
			{ fId: 14, fAreaId: 1, fTitle: 8, fTemplate: "default.asp", fGUID: "{DDDDDDDD-DDDD-DDDD-DDDD-DDDDDDDDDDDD}" },
			{ fId: 15, fAreaId: 1, fTitle: 9, fTemplate: "default.asp", fGUID: "{EEEEEEEE-EEEE-EEEE-EEEE-EEEEEEEEEEEE}" }
		],
		contents: [
			{ fId: 100, fDescription: "Menu", fPageId: 10, fSection: 2, fSequence: 1, fRenderAs: -102, fDataSource: 1, fGUID: "{55555555-5555-5555-5555-555555555555}" },
			{ fId: 101, fDescription: "Draft", fPageId: 10, fSection: -3, fSequence: 1.100000023841858, fRenderAs: -500, fDataSource: 2, fQuery: "SELECT fId, fName FROM t", fGUID: "{66666666-6666-6666-6666-666666666666}" },
			{ fId: 102, fDescription: "PopupTarget", fPageId: 10, fSection: 0, fSequence: 3, fRenderAs: -500, fDataSource: 2, fQuery: "SELECT fId FROM t", fGUID: "{77777777-7777-7777-7777-777777777777}" },
			{ fId: 103, fDescription: "Rapportini", fPageId: 12, fSection: 1, fSequence: 1, fRenderAs: -900, fDataSource: 2, fQuery: "SELECT fId, fTitle FROM t", fGUID: "{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}" },
			{ fId: 104, fDescription: "WBDL", fPageId: 12, fSection: 1000, fSequence: 2, fRenderAs: -900, fDataSource: 2, fQuery: "exec dbo.spSTW 'it'", fGUID: "{BBBBBBBB-BBBB-BBBB-BBBB-BBBBBBBBBBBB}" },
			{ fId: 105, fDescription: "Organizzazione", fPageId: 13, fSection: 0, fSequence: 1, fRenderAs: -900, fDataSource: 2, fQuery: "SELECT fId FROM t FOR JSON PATH", fGUID: "{CCCCCCCC-CCCC-CCCC-CCCC-CCCCCCCCCCCC}" },
			{ fId: 106, fDescription: "UsersList", fPageId: 14, fSection: 3, fSequence: 1, fRenderAs: -300, fDataSource: 1, fQuery: "SELECT fId, fName FROM dbo.eSiteEntities WHERE fGroup = 0", fGUID: "{12121212-1212-1212-1212-121212121212}" },
			{ fId: 107, fDescription: "UserMembers", fPageId: 14, fSection: 4, fSequence: 2, fRenderAs: -300, fDataSource: 1, fQuery: "SELECT fChildId FROM dbo.eSiteRelations WHERE fParentId = @fId", fGUID: "{13131313-1313-1313-1313-131313131313}" },
			{ fId: 108, fDescription: "MyEmail", fPageId: 15, fSection: 3, fSequence: 1, fRenderAs: -500, fDataSource: 1, fQuery: "SELECT fEmail FROM dbo.eSiteEntities WHERE fId = @@eSiteLoginId", fGUID: "{14141414-1414-1414-1414-141414141414}" },
			{ fId: 109, fDescription: "TicketDetail", fPageId: 11, fSection: 3, fSequence: 1, fRenderAs: -500, fDataSource: 2, fQuery: "SELECT T.fId, E.fFullName FROM dbo.tTickets T LEFT JOIN dbo.eSiteEntities E ON T.fUserId = E.fId", fGUID: "{15151515-1515-1515-1515-151515151515}" },
			{ fId: 110, fDescription: "FooterNote", fPageId: 10, fSection: 5, fSequence: 4, fRenderAs: -100, fDataSource: 2, fGUID: "{16161616-1616-1616-1616-161616161616}" },
			{ fId: 111, fDescription: "CustomSection", fPageId: 11, fSection: 99, fSequence: 2, fRenderAs: -100, fDataSource: 2, fGUID: "{17171717-1717-1717-1717-171717171717}" }
		],
		texts: [
			{ fLanguage: "en", fId: 1, fText: "Test Site" },
			{ fLanguage: "en", fId: 2, fText: "Main Area" },
			{ fLanguage: "en", fId: 3, fText: "Home" },
			{ fLanguage: "en", fId: 4, fText: "Sub" },
			{ fLanguage: "en", fId: 5, fText: "Go Sub" },
			{ fLanguage: "en", fId: 6, fText: "Esporta" },
			{ fLanguage: "en", fId: 7, fText: "Modulistica" },
			{ fLanguage: "en", fId: 8, fText: "Utenti" },
			{ fLanguage: "en", fId: 9, fText: "Profilo" },
			{ fLanguage: "en", fId: 101, fText: "\\s('key=\"fId\"')hl('Name')e b('11;Salva;;esite;update') b('12;Esporta;;esite;filter')p('section;1')p('filename;Rapportini') a('.')\\a('onclick=\"eSitePopup('/?*r=102', eSiteSetupPopupList); return false\"')t('Open')" },
			{ fLanguage: "en", fId: 102, fText: "\\s('key=\"fId\"')hl('ID')e" },
			{ fLanguage: "en", fId: 104, fText: "@@JSON" },
			{ fLanguage: "en", fId: 105, fText: "@@JSON" },
			{ fLanguage: "en", fId: 109, fText: "\\s('key=\"fId\"')hl('User')f" },
			{ fLanguage: "it", fId: 999, fText: "Orphaned unused text" }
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

	const { xml, stats, elementLines } = buildWbol(snapshot, security, { useCommon: true }, findings);
	assert.equal(stats.portalUrl, "https://example.test");
	assert.match(xml, /<webbase\b[^>]*\blangs="en"/);
	assert.equal(stats.areas, 1);
	assert.equal(stats.pages, 6);
	assert.equal(stats.contents, 12);
	// Negative fSection=-3 must omit section attribute silently without custom-section-omitted
	assert.doesNotMatch(xml, /section="-3"/);
	assert.equal(findings.manualReview.some((m) => m.location === "content:101 (Draft)" && m.rule === "custom-section-omitted"), false);
	// fSection=5 maps to section="footer"; unknown positive fSection=99 omits section and emits custom-section-omitted
	assert.match(xml, /section="footer"/);
	assert.doesNotMatch(xml, /section="99"/);
	assert.ok(findings.manualReview.some((m) => m.location === "content:111 (CustomSection)" && m.rule === "custom-section-omitted"));
	// Float sequence noise rounded to <= 2 decimals
	assert.match(xml, /sequence="1\.1"/);
	assert.doesNotMatch(xml, /sequence="1\.1000/);
	// eSitePopup target content with fSection=0 promoted to section="modal" and rewritten to stwWS.send
	assert.match(xml, /section="modal"/);
	assert.match(xml, /stwWS\.send\(JSON\.stringify\(\{ method: 'PATCH', resource: '/);
	assert.match(xml, /options: \{ section: 'modal' \}/);
	// Layout button target uses slash path instead of UUID
	assert.match(xml, /b\('\/main-area\/sub;stwupdate;data;SELECT fId, fName FROM t'\)/);
	// export.asp & none.asp migrated to unsectioned type="text" resources + caller rewritten
	assert.match(xml, /<content[^>]*type="text"[^>]*>\s*<name><text xml:lang="en" slug="rapportini\.csv">Rapportini<\/text><\/name>/);
	assert.match(xml, /\\s\('disposition="attachment" filename="\{\{@filename\}\.csv\}"'\)/);
	assert.match(xml, /<content[^>]*type="text"[^>]*>\s*<name><text xml:lang="en" slug="wbdl\.json">WBDL<\/text><\/name>/);
	assert.match(xml, /\\s\('disposition="attachment" filename="\{\{@filename\}\.json\}"'\)\n@@JSON/);
	assert.match(xml, /<content[^>]*type="text"[^>]*>\s*<name><text xml:lang="en" slug="organizzazione\.json">Organizzazione<\/text><\/name>/);
	assert.match(xml, /b\('\/main-area\/esporta\/rapportini\.csv;stwfilter'\)p\('filename;Rapportini'\)t\('Esporta'\)/);
	assert.equal(findings.manualReview.some((m) => m.rule === "non-default-template"), false);
	assert.equal(findings.manualReview.some((m) => m.location === "content:104 (WBDL)" && m.rule === "custom-section-omitted"), false);
	// Legacy eSiteEntities/eSiteRelations admin & profile pages replaced with <page ref="..."> to stwCommon
	assert.match(xml, /<page\b[^>]*ref="p62eCggnWTgLCY38i1hS3Mo">\s*<name><text xml:lang="en" slug="utenti">Utenti<\/text><\/name>\s*<\/page>/);
	assert.match(xml, /<page\b[^>]*ref="p6Pi26Pas1d6yjlGSUVUi3s">\s*<name><text xml:lang="en" slug="profilo">Profilo<\/text><\/name>\s*<\/page>/);
	// Domain LEFT JOIN eSiteEntities query is NOT replaced with stwCommon and stays flagged for manual review
	assert.ok(findings.manualReview.some((m) => m.location === "content:109 (TicketDetail)" && m.rule === "legacy-esite-table-query"));

	const validation = validateMigrationOutput({
		wbolXml: xml,
		users: security.users,
		connectors: [{ id: "data", name: "data", language: "sql", connection: "mssql://localhost/DataTest" }]
	});
	assert.equal(validation.valid, true, JSON.stringify(validation.errors));
	assert.equal(validation.layoutsChecked, 3);
	assert.equal(validation.layoutsPassed, 3);

	const report = buildMigrationReport(stats, validation, findings, new Date("2026-12-17T06:22:45.000Z"), { elementLines });
	assert.match(report, /^# KeyVisions eSite -> Spin the Web Migration Report\n\nPortal URL: https:\/\/example\.test\nGenerated: `2026-12-17T06:22:45\.000Z`/);
	assert.equal(buildPortalUrl({ fProtocol: "https://", fURL: "example.test/" }), "https://example.test");
	assert.equal(buildPortalUrl({ fProtocol: "http", fURL: "portal.local/app/" }), "http://portal.local/app");
	assert.equal(buildPortalUrl({ fProtocol: "http://", fURL: "https://already.set/" }), "https://already.set");
	assert.equal(buildPortalUrl({ fProtocol: "https://", fURL: "" }), "");
	assert.equal(buildPortalUrl({ fProtocol: "https://", fURL: "/" }), "");
	const reportWithoutUrl = buildMigrationReport({ ...stats, portalUrl: "" }, validation, findings, new Date("2026-12-17T06:22:45.000Z"), { elementLines });
	assert.match(reportWithoutUrl, /^# KeyVisions eSite -> Spin the Web Migration Report\n\nGenerated: `2026-12-17T06:22:45\.000Z`/);
	const content101Line = elementLines.get("content:101");
	assert.ok(Number.isInteger(content101Line) && content101Line > 1);
	assert.match(xml.split("\n")[content101Line - 1], /<content\b/);
	assert.match(report, new RegExp(`\\*\\*\\[content:101 \\(Draft\\)\\]\\(webbase\\.wbol#L${content101Line}\\)\\*\\*`));
	assert.match(report, new RegExp(`\\*\\*\\[content:101 \\(Draft\\)\\]\\(webbase\\.wbol#L${content101Line}\\)\\*\\* \\[en\\]`));
	const extraFindings = {
		manualReview: [
			{ location: "content:1", rule: "custom-section-omitted", detail: "Omitted section" },
			{ location: "content:2", rule: "unsupported-setting", detail: "Dropped error setting" },
			{ location: "content:3", rule: "legacy-esite-table-query", detail: "References eSiteEntities" }
		],
		autoConverted: [
			{ location: "group:5", rule: "role-name-normalize", detail: 'Group "Livello 2" -> role "Livello_2"' }
		],
		stwCommonReplacements: []
	};
	const classified = classifyReviewItems(extraFindings.manualReview);
	assert.equal(classified.notices.length, 2);
	assert.equal(classified.actionRequired.length, 1);
	const groupedReport = buildMigrationReport(stats, validation, extraFindings, new Date("2026-12-17T06:22:45.000Z"), { elementLines });
	assert.match(groupedReport, /## Action Required\n\nInspect each item below; Webspinner may interpret or render these differently\.\n\n### `legacy-esite-table-query` \(1\)\n\n1\. \*\*content:3\*\*/);
	assert.match(groupedReport, /## Notices \(Low \/ No Impact\)\n\n### `custom-section-omitted` \(1\)\n\n1\. \*\*content:1\*\*/);
	assert.match(groupedReport, /1\. `role-name-normalize` at \*\*group:5\*\*:/);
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
