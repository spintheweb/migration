/**
 * @fileoverview WBPL placeholder rewriting, XML 1.0 sanitization, and SQL query auditing.
 */

const INVALID_XML_CHARS_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g;

const ESITE_PLACEHOLDER_MAP = [
	[/@@eSiteLoginId\b/gi, "@@stwloginid"],
	[/@@eSiteLoginFullName\b/gi, "@@stwloginname"],
	[/@@eSiteLogin\b/gi, "@@stwlogin"],
	[/@@eSiteSessionLanguage\b/gi, "@@stwlanguage"],
	[/@@eSiteLanguage\b/gi, "@@stwdefaultlanguage"],
	[/@@eSiteKeyValue\b/gi, "@@stwkeyvalue"],
	[/@@eSiteCurrentContent\b/gi, "@@stworigin"]
];

const UNMAPPED_ESITE_PLACEHOLDER_RE = /@@(?:eSite[A-Za-z0-9_]*|eAttribute[A-Za-z0-9_]*)/gi;
const SYSTEM_QUERY_PARAM_RE = /@\*([a-zA-Z0-9_]+)/g;
const LEGACY_ESITE_TABLES_RE = /\b(eSiteEntities|eSiteRelations|eSiteAuthorizations|eSiteAreas|eSitePages|eSiteContents|eSiteTexts|eSiteLinks)\b/gi;

/**
 * Strips XML 1.0-disallowed control characters while preserving `\t`, `\n`, `\r`.
 *
 * @param {string|null|undefined} text Raw string.
 * @returns {{ text: string, strippedCount: number }} Sanitized string and count removed.
 */
export function sanitizeXmlText(text) {
	if (text == null) return { text: "", strippedCount: 0 };
	const str = String(text);
	let strippedCount = 0;
	const cleaned = str.replace(INVALID_XML_CHARS_RE, () => {
		strippedCount++;
		return "";
	});
	return { text: cleaned, strippedCount };
}

/**
 * Rewrites eSite placeholders (`@@eSite*`, `@*o<id>`, `@*l<id>`) to Spin the Web
 * equivalents and records any unmapped placeholders in `findings`.
 *
 * @param {string|null|undefined} input Source text.
 * @param {{ location?: string }} [context] Context label for findings.
 * @param {{ manualReview: Array, autoConverted: Array }} [findings] Findings collector.
 * @returns {string} Rewritten text.
 */
export function rewritePlaceholders(input, context = {}, findings = null) {
	if (input == null) return "";
	let text = String(input);
	const location = context.location || "unknown";

	for (const [pattern, replacement] of ESITE_PLACEHOLDER_MAP) {
		if (pattern.test(text)) {
			pattern.lastIndex = 0;
			text = text.replace(pattern, (match) => {
				if (findings && match !== replacement) {
					findings.autoConverted.push({
						location,
						rule: "placeholder",
						detail: `${match} -> ${replacement}`
					});
				}
				return replacement;
			});
		}
	}

	text = text.replace(SYSTEM_QUERY_PARAM_RE, (match, name) => {
		const lower = name.toLowerCase();
		let replacement = null;
		if (/^o\d*$/.test(lower)) replacement = "@orderby";
		else if (/^l\d*$/.test(lower)) replacement = "@letter";
		else if (lower === "p") replacement = "@page";
		if (replacement) {
			if (findings) {
				findings.autoConverted.push({
					location,
					rule: "system-param",
					detail: `${match} -> ${replacement}`
				});
			}
			return replacement;
		}
		if (findings) {
			findings.manualReview.push({
				location,
				rule: "unmapped-system-param",
				detail: `Unsupported eSite system placeholder "${match}"`
			});
		}
		return match;
	});

	if (findings) {
		const unmapped = text.match(UNMAPPED_ESITE_PLACEHOLDER_RE);
		if (unmapped) {
			for (const token of new Set(unmapped)) {
				findings.manualReview.push({
					location,
					rule: "unmapped-esite-placeholder",
					detail: `No 1:1 STW equivalent for "${token}"`
				});
			}
		}
	}

	return text;
}

/**
 * Sanitizes and rewrites a SQL/connector query and audits legacy eSite table
 * references or unquoted string placeholders.
 *
 * @param {string|null|undefined} rawQuery Source query.
 * @param {{ location?: string }} [context] Context label for findings.
 * @param {{ manualReview: Array, autoConverted: Array }} [findings] Findings collector.
 * @returns {string} Transformed query.
 */
export function transformQuery(rawQuery, context = {}, findings = null) {
	if (rawQuery == null) return "";
	const location = context.location || "unknown";
	const { text: sanitized, strippedCount } = sanitizeXmlText(rawQuery);
	if (strippedCount > 0 && findings) {
		findings.autoConverted.push({
			location,
			rule: "xml-control-chars",
			detail: `Stripped ${strippedCount} invalid XML 1.0 control character(s) from query`
		});
	}

	const query = rewritePlaceholders(sanitized, context, findings);

	if (findings) {
		const legacyTables = query.match(LEGACY_ESITE_TABLES_RE);
		if (legacyTables) {
			findings.manualReview.push({
				location,
				rule: "legacy-esite-table-query",
				detail: `Query references legacy eSite table(s): ${[...new Set(legacyTables)].join(", ")}`
			});
		}
		if (/\|@@?[a-z0-9_.]+\|/i.test(query)) {
			findings.manualReview.push({
				location,
				rule: "pipe-delimited-placeholder",
				detail: "Pipe-delimited |@param| placeholder syntax is not supported in STW WBPL"
			});
		}
		// Audit unquoted placeholders in SQL LIKE / string comparisons (STW only escapes quoted placeholders)
		if (/LIKE\s+[^'"\s]*@@?[a-z0-9_]+/i.test(query)) {
			findings.manualReview.push({
				location,
				rule: "unquoted-sql-placeholder",
				detail: "Unquoted placeholder in LIKE expression (STW only escapes single-quoted placeholders)"
			});
		}
	}

	return query;
}
