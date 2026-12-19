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

function findClosingParen(str, openIdx) {
	let depth = 0;
	let inQuote = false;
	for (let i = openIdx; i < str.length; i++) {
		const ch = str[i];
		if (inQuote) {
			if (ch === "'" && str[i + 1] === "'") {
				i++;
				continue;
			}
			if (ch === "'") inQuote = false;
			continue;
		}
		if (ch === "'") {
			inQuote = true;
			continue;
		}
		if (ch === "(") depth++;
		else if (ch === ")") {
			depth--;
			if (depth === 0) return i;
		}
	}
	return -1;
}

function splitTopLevelSqlAnd(whereClause) {
	const parts = [];
	let depth = 0;
	let inQuote = false;
	let start = 0;
	for (let i = 0; i < whereClause.length; i++) {
		const ch = whereClause[i];
		if (inQuote) {
			if (ch === "'" && whereClause[i + 1] === "'") {
				i++;
				continue;
			}
			if (ch === "'") inQuote = false;
			continue;
		}
		if (ch === "'") {
			inQuote = true;
			continue;
		}
		if (ch === "(") depth++;
		else if (ch === ")" && depth > 0) depth--;
		else if (depth === 0 && /\bAND\b/i.test(whereClause.slice(i, i + 3)) &&
			(i === 0 || !/[A-Za-z0-9_]/.test(whereClause[i - 1])) &&
			(i + 3 >= whereClause.length || !/[A-Za-z0-9_]/.test(whereClause[i + 3]))) {
			parts.push(whereClause.slice(start, i).trim());
			i += 2;
			start = i + 1;
		}
	}
	parts.push(whereClause.slice(start).trim());
	return parts;
}

/**
 * Rewrites SQL `EXISTS(SELECT ... FROM ...eSiteRelations... WHERE fChildId = @@stwloginid AND fParentId ...)`
 * membership checks to `'role' IN ('@@stwroles'...)` expressions using `context.groupIdToRole`.
 *
 * @param {string} query SQL query after placeholder rewriting.
 * @param {{ location?: string, groupIdToRole?: Map<number, string> }} [context]
 * @param {{ manualReview: Array, autoConverted: Array }} [findings]
 * @returns {string}
 */
export function rewriteEsiteRelationsMembership(query, context = {}, findings = null) {
	if (!query || !context.groupIdToRole || context.groupIdToRole.size === 0) return query;
	const location = context.location || "unknown";
	const existsRe = /\bEXISTS\s*\(/gi;
	let out = "";
	let cursor = 0;
	let match;

	while ((match = existsRe.exec(query)) !== null) {
		const callStart = match.index;
		const openParen = existsRe.lastIndex - 1;
		const closeParen = findClosingParen(query, openParen);
		if (closeParen === -1) continue;

		const inner = query.slice(openParen + 1, closeParen);
		const selectMatch = /^\s*SELECT\b[\s\S]*?\bFROM\s+(?:(?:\[?[A-Za-z0-9_]+\]?\.)*\[?eSiteRelations\]?)\b(?:\s+(?:AS\s+)?[A-Za-z0-9_]+)?(?:\s+WITH\s*\(\s*NOLOCK\s*\))?\s+WHERE\s+([\s\S]+?)\s*$/i.exec(inner);
		if (!selectMatch) continue;

		const predicates = splitTopLevelSqlAnd(selectMatch[1]);
		if (predicates.length !== 2 || predicates.some((p) => /\bOR\b/i.test(p))) continue;

		const childRe = /^(?:[A-Za-z0-9_]+\.)?\[?fChildId\]?\s*=\s*(?:CAST\s*\(\s*'?@@stwloginid'?\s+AS\s+INT\s*\)|'?@@stwloginid'?)$/i;
		const parentInRe = /^(?:[A-Za-z0-9_]+\.)?\[?fParentId\]?\s+IN\s*\(\s*(-?\d+(?:\s*,\s*-?\d+)*)\s*\)$/i;
		const parentEqRe = /^(?:[A-Za-z0-9_]+\.)?\[?fParentId\]?\s*=\s*(-?\d+)$/i;

		let parentClause = null;
		if (childRe.test(predicates[0])) parentClause = predicates[1];
		else if (childRe.test(predicates[1])) parentClause = predicates[0];
		if (!parentClause) continue;

		const inMatch = parentInRe.exec(parentClause);
		const eqMatch = parentEqRe.exec(parentClause);
		if (!inMatch && !eqMatch) continue;

		const groupIds = (inMatch ? inMatch[1].split(",") : [eqMatch[1]]).map((s) => Number(s.trim()));
		const mappedRoles = [];
		let allMapped = true;
		for (const gid of groupIds) {
			const role = context.groupIdToRole.get(gid);
			if (!role) {
				allMapped = false;
				break;
			}
			if (!mappedRoles.includes(role)) mappedRoles.push(role);
		}
		if (!allMapped || mappedRoles.length === 0) continue;

		const rolesWithRoot = mappedRoles.includes("root") ? mappedRoles : [...mappedRoles, "root"];
		const replacement = `(${rolesWithRoot.map((r) => `'${r}' IN ('@@stwroles'...)`).join(" OR ")})`;

		out += query.slice(cursor, callStart) + replacement;
		cursor = closeParen + 1;
		existsRe.lastIndex = cursor;

		findings?.autoConverted.push({
			location,
			rule: "esite-relations-ismember",
			detail: `Rewrote eSiteRelations membership check (groups ${groupIds.join(", ")}) -> @@stwroles (${mappedRoles.join(", ")})`
		});
	}

	out += query.slice(cursor);
	return out;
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

	let query = rewritePlaceholders(sanitized, context, findings);
	query = rewriteEsiteRelationsMembership(query, context, findings);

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
