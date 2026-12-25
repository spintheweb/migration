/**
 * @fileoverview Generates `migration-report.md` summarizing migration stats,
 * validation results, errors, action-required items, low/no-impact notices,
 * auto-conversions, and `stwCommon` replacements.
 */

const NOTICE_RULES = new Set([
	"unsupported-setting",
	"custom-section-omitted",
	"unsupported-search-datasource",
	"disabled-user",
	"n-index-base"
]);

const PICKER_ASSISTANT_GUIDANCE = [
	"### AI Assistant: complete `eSitePopupListResponse` migration",
	"",
	"1. Pair each `picker-manual` input with its result content using the legacy `data-list` ID and the linked content entries below. Inspect the original layout, `data-dest`, `data-qs`, result query, and callback; a single result content can serve multiple callers.",
	"2. Extend the migration transformer so supported callers render a readonly input with an adjacent `fa-list` trigger button carrying `data-stw-picker-map=\"target=field, ...\"` (supporting form control names and display selectors like `#description`) that opens the `stwCommon` modal picker (`c7l3gqALNq91WR27SuDuPp7`) with `pickercontent`, `pickertoken`, and original query parameters.",
	"3. Convert each result layout to the picker's named-field contract: a plain `type=\"table\"` whose cells carry `data-stw-field=\"name\"` (or hidden spans via `v(';;@@name')\\a('hidden data-stw-field=\"name\"')`, or `data-<name>` on rows). Keep the query `[@txt]` filter and visibility; the `stwCommon` picker modal supplies the search bar and refreshes the result table in place via WebSocket `PATCH`. Treat database values as data, not executable JavaScript or unescaped HTML.",
	"4. Preserve each callback's side effects after the destination targets are updated. Plain-text display-element updates (e.g. writing a description into a `<div>` or `[name=...]` element) can be mapped directly in `data-stw-picker-map`; non-target side effects (like setting cookies) can listen for the cancelable `stw-picker-select` event on the trigger.",
	"5. Handle tag/multiple-selection pickers separately: `eSitePopupList` and `kvTags` are not equivalent to a single-value `eSitePopupListResponse`. Preserve their add/remove and stored-value behavior, or leave them explicitly flagged for manual review.",
	"6. Keep unsupported patterns reported; do not mark a caller or result as converted until both sides and callback behavior are addressed. Check migration-transformer cases for multiple destinations, callbacks, repeated field names, missing targets, and special characters. Ask the maintainer to verify the generated WBOL and interaction, including in-modal search, keyboard selection, cancellation, and dependent pickers.",
	""
];

/**
 * Splits `findings.manualReview` items into `actionRequired` (items needing
 * developer intervention) and `notices` (informational declarations / dropped
 * obsolete settings with low or no runtime impact).
 *
 * @param {Array<{ rule: string, location: string, detail: string, severity?: string }>} items
 * @returns {{ actionRequired: Array, notices: Array }}
 */
export function classifyReviewItems(items = []) {
	const actionRequired = [];
	const notices = [];
	for (const item of items) {
		const isNotice = item.severity === "notice" || (item.severity !== "action" && NOTICE_RULES.has(item.rule));
		(isNotice ? notices : actionRequired).push(item);
	}
	return { actionRequired, notices };
}

function formatLocation(location, elementLines, wbolFile = "webbase.wbol") {
	const raw = String(location ?? "");
	if (!elementLines || elementLines.size === 0) return `**${raw}**`;
	const langMatch = /^(.*?)(\s+\[[a-z0-9-]+\])$/i.exec(raw);
	const base = langMatch ? langMatch[1] : raw;
	const langSuffix = langMatch ? langMatch[2] : "";
	let line;
	const idMatch = /^(content|page|area|site):(\d+)\b/i.exec(base);
	if (idMatch) {
		line = elementLines.get(`${idMatch[1].toLowerCase()}:${idMatch[2]}`);
	} else {
		const uuidMatch = /^([wapc][0-9A-Za-z]{21,22})\b/.exec(base);
		if (uuidMatch) line = elementLines.get(uuidMatch[1]);
	}
	return line != null ? `**[${base}](${wbolFile}#L${line})**${langSuffix}` : `**${raw}**`;
}

function renderGroupedItems(items, formatLoc) {
	if (items.length === 0) return ["None.", ""];
	const byRule = new Map();
	for (const item of items) {
		if (!byRule.has(item.rule)) byRule.set(item.rule, []);
		byRule.get(item.rule).push(item);
	}
	const sortedRules = [...byRule.entries()].sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0]));
	const out = [];
	for (const [rule, list] of sortedRules) {
		out.push(`### \`${rule}\` (${list.length})`, "");
		list.forEach((item, index) => {
			const cleanDetail = String(item.detail ?? "").replace(/\r?\n+\s*/g, " ").trim();
			out.push(`${index + 1}. ${formatLoc(item.location)}: ${cleanDetail}`);
		});
		out.push("");
	}
	return out;
}

/**
 * Formats the structured migration report as Markdown.
 *
 * @param {object} stats Migration counts.
 * @param {object} validation Validation result from `validateMigrationOutput`.
 * @param {{ manualReview: Array, autoConverted: Array, stwCommonReplacements: Array }} findings
 * @param {Date|string} [generatedAt] Report generation timestamp (defaults to `new Date()`).
 * @param {{ elementLines?: Map<string, number>|null, wbolFile?: string }} [options] Report formatting options.
 * @returns {string} Markdown report.
 */
export function buildMigrationReport(stats, validation, findings, generatedAt = new Date(), options = {}) {
	const { elementLines = null, wbolFile = "webbase.wbol" } = options;
	const formatLoc = (loc) => formatLocation(loc, elementLines, wbolFile);
	const timestamp = generatedAt instanceof Date ? generatedAt.toISOString() : String(generatedAt);
	const { actionRequired, notices } = classifyReviewItems(findings.manualReview);
	const lines = [
		"# KeyVisions eSite -> Spin the Web Migration Report",
		"",
		...(stats.portalUrl ? [`Portal URL: ${stats.portalUrl}`] : []),
		`Generated: \`${timestamp}\``,
		...(stats.portalDir ? [`Source portal: \`${stats.portalDir}\``] : []),
		"",
		"## Summary",
		"",
		"| Metric | Value |",
		"| --- | ---: |",
		`| Areas | ${stats.areas} |`,
		`| Pages | ${stats.pages} |`,
		`| Contents | ${stats.contents} |`,
		`| Users (\`users.json\`) | ${stats.users} |`,
		`| \`stwCommon\` shortcuts | ${stats.stwCommonReplaced} |`,
		`| WBOL parsed | ${validation.wbolParsed ? "Yes" : "No"} |`,
		`| Layouts compiled | ${validation.layoutsPassed} / ${validation.layoutsChecked} |`,
		`| Validation errors | ${validation.errors.length} |`,
		`| Action required | ${actionRequired.length} |`,
		`| Notices (low / no impact) | ${notices.length} |`,
		`| Auto-converted items | ${findings.autoConverted.length} |`,
		"",
		"> **Notes**: `esite.js` is not migrated (`stwClient.js` and `stwWS` manage partial updates and dialogs; `eSiteSC`/`eSiteGC`/`eSiteCC` map to `stwSC`/`stwGC`/`stwCC`). Supported choice pickers use the `stwCommon` modal; click or press Enter to open it. Unsupported pickers require manual migration. WBLL layout targets use slash-separated paths, static `eSiteRefresh`/`eSitePopup` calls rewrite to WebSocket `stwWS.send(JSON.stringify({ method: \"PATCH\", resource: \"<uuid>\", ... }))` requests (with `options: { section: \"modal\" }` and `section=\"modal\"` promotion for popup targets), and sequences are rounded to at most 2 decimal places.",
		""
	];

	lines.push("## Validation Errors", "");
	if (validation.errors.length === 0) {
		lines.push("None.", "");
	} else {
		validation.errors.forEach((err, index) => {
			lines.push(`${index + 1}. ${formatLoc(err.location)}: ${err.message}`);
		});
		lines.push("");
	}

	lines.push("## Action Required", "", "Inspect each item below; Webspinner may interpret or render these differently.", "");
	if (actionRequired.some(item => item.rule === "picker-manual" ||
		(item.rule === "legacy-esite-js" && /\beSitePopupListResponse\b/i.test(item.detail)))) {
		lines.push(...PICKER_ASSISTANT_GUIDANCE);
	}
	lines.push(...renderGroupedItems(actionRequired, formatLoc));

	lines.push("## Notices (Low / No Impact)", "");
	lines.push(...renderGroupedItems(notices, formatLoc));

	lines.push("## \`stwCommon\` Replacements", "");
	if (findings.stwCommonReplacements.length === 0) {
		lines.push("None.", "");
	} else {
		findings.stwCommonReplacements.forEach((item, index) => {
			lines.push(`${index + 1}. ${formatLoc(item.location)} -> \`${item.targetUuid}\` (${item.kind}): ${item.reason}`);
		});
		lines.push("");
	}

	lines.push("## Auto-Converted Items", "");
	if (findings.autoConverted.length === 0) {
		lines.push("None.", "");
	} else {
		findings.autoConverted.forEach((item, index) => {
			lines.push(`${index + 1}. \`${item.rule}\` at ${formatLoc(item.location)}: ${item.detail}`);
		});
		lines.push("");
	}

	return lines.join("\n");
}
