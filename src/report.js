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

function renderGroupedItems(items) {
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
			out.push(`${index + 1}. **${item.location}**: ${cleanDetail}`);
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
 * @returns {string} Markdown report.
 */
export function buildMigrationReport(stats, validation, findings, generatedAt = new Date()) {
	const timestamp = generatedAt instanceof Date ? generatedAt.toISOString() : String(generatedAt);
	const { actionRequired, notices } = classifyReviewItems(findings.manualReview);
	const lines = [
		"# KeyVisions eSite -> Spin the Web Migration Report",
		"",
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
		"> **Notes**: `esite.js` is not migrated (`stwClient.js` and `stwWS` manage partial updates and dialogs; `eSiteSC`/`eSiteGC`/`eSiteCC` map to `stwSC`/`stwGC`/`stwCC`). WBLL layout targets use slash-separated paths, static `eSiteRefresh`/`eSitePopup` calls rewrite to `fetch('/<uuid>...')` (with popup targets promoted to `section=\"modal\"`), and sequences are rounded to at most 2 decimal places.",
		""
	];

	lines.push("## Validation Errors", "");
	if (validation.errors.length === 0) {
		lines.push("None.", "");
	} else {
		validation.errors.forEach((err, index) => {
			lines.push(`${index + 1}. **${err.location}**: ${err.message}`);
		});
		lines.push("");
	}

	lines.push("## Action Required", "", "Inspect each item below; Webspinner may interpret or render these differently.", "");
	lines.push(...renderGroupedItems(actionRequired));

	lines.push("## Notices (Low / No Impact)", "");
	lines.push(...renderGroupedItems(notices));

	lines.push("## \`stwCommon\` Replacements", "");
	if (findings.stwCommonReplacements.length === 0) {
		lines.push("None.", "");
	} else {
		findings.stwCommonReplacements.forEach((item, index) => {
			lines.push(`${index + 1}. **${item.location}** -> \`${item.targetUuid}\` (${item.kind}): ${item.reason}`);
		});
		lines.push("");
	}

	lines.push("## Auto-Converted Items", "");
	if (findings.autoConverted.length === 0) {
		lines.push("None.", "");
	} else {
		findings.autoConverted.forEach((item, index) => {
			lines.push(`${index + 1}. \`${item.rule}\` at **${item.location}**: ${item.detail}`);
		});
		lines.push("");
	}

	return lines.join("\n");
}
