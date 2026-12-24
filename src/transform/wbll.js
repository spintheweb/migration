/**
 * @fileoverview Tokenizer-based eSite WBLL -> Spin the Web WBLL transformer.
 *
 * Implements the rules documented in `docs/esite-vs-stw-diff.md`:
 * - XML 1.0 control-char sanitization & placeholder rewriting (`wbpl.js`)
 * - Semicolon unescaping (`\;` -> `;`)
 * - Lowercasing unsupported uppercase symbols (`E,F,M,N,R,T,U,V,W`) and adding
 *   `required` to `\a(...)` for uppercase form inputs (`E,M,W,U,R`)
 * - `e('|type')` -> `e('type')`, `m('name;val')` -> `m(';name;val')`
 * - Choice symbols (`c/C/d/D/r/s/S`): strip `:d` hints, swap 3-col `(val, grp, lbl)`
 *   to `(val, lbl, grp)`, rewrite connector queries, flag `vbscript;` & bitwise filters
 * - `v('hidden;name;val')` -> `k('name;val')` (session variable), `=Now()` -> `@@stwnow`
 * - `a`/`A`/`o`/`O` integer page/content ID -> UUID rewriting
 * - `b(...)` button redesign (`stw*` actions, explicit SQL CUD, `t('caption')`)
 * - `\s(...)` settings normalization (`period`->`mode`, `image`->`src`, tab panel
 *   redundant `header`/`caption` removal, flagging `enabled="esite;ismember;..."` &
 *   obsolete settings)
 * - Pure WBLL fallback for `IndexedLinks` (`fRenderAs = -103`)
 */
import { normalizeGroupNameToRoleId } from "./ids.js";
import { STW_COMMON_UUIDS } from "./stwCommon.js";
import { rewritePlaceholders, sanitizeXmlText, transformQuery } from "./wbpl.js";

const UNSUPPORTED_UPPER = new Set(["E", "F", "M", "N", "R", "T", "U", "V", "W"]);
const REQUIRED_UPPER_INPUTS = new Set(["E", "M", "W", "U", "R"]);
const CHOICE_SYMBOLS = new Set(["c", "C", "d", "D", "r", "s", "S"]);
const VBSCRIPT_NOW_RE = /^=\s*now(?:\s*\(\s*\))?$/i;

const ROW_ATTR_APPLICABLE_RENDER_AS = new Set([-200, -300, -500]); // List, Table, Form

function cleanRowAttrArg(arg, ctx, findings) {
	let cleaned = rewritePlaceholders(arg.replaceAll("\\;", ";"), ctx, findings);
	cleaned = rewriteEsiteClientJs(cleaned, ctx, findings, { inWbllAttr: true });
	return rewriteDefaultAspPageLinks(cleaned, ctx);
}
const UNSUPPORTED_SETTINGS = new Set([
	"error", "short", "refresh", "reload", "live", "grid",
	"transpose", "frame", "pages", "attributes", "id", "form"
]);

/**
 * Splits a WBLL argument string on unescaped `;` outside double quotes.
 * Preserves `\;` as literal `;` inside each resulting part.
 *
 * @param {string} raw Raw argument string.
 * @returns {string[]} Split arguments.
 */
export function splitWbllArgs(raw) {
	if (raw == null || raw === "") return [];
	const args = [];
	let current = "";
	let inDoubleQuotes = false;
	for (let i = 0; i < raw.length; i++) {
		const ch = raw[i];
		if (ch === "\\" && raw[i + 1] === ";") {
			current += ";";
			i++;
			continue;
		}
		if (ch === '"') {
			inDoubleQuotes = !inDoubleQuotes;
			current += ch;
			continue;
		}
		if (ch === ";" && !inDoubleQuotes) {
			args.push(current);
			current = "";
			continue;
		}
		current += ch;
	}
	args.push(current);
	return args;
}

/**
 * Joins WBLL arguments with `;`, wrapping any argument containing `;` in
 * double quotes if it is not already quoted.
 *
 * @param {string[]} args Argument parts.
 * @returns {string} Joined argument string.
 */
function joinWbllArgs(args) {
	return args.map((part) => {
		const str = String(part ?? "");
		if (str.includes(";") && !(str.startsWith('"') && str.endsWith('"'))) {
			return `"${str.replaceAll('"', "'")}"`;
		}
		return str;
	}).join(";");
}

/**
 * Tokenizes an eSite WBLL layout string into a sequence of tokens.
 *
 * @param {string} input Raw WBLL string.
 * @returns {Array<{ kind: string, raw: string, name?: string, arg?: string|null }>} Tokens.
 */
export function tokenizeWbll(input) {
	const tokens = [];
	let i = 0;
	const len = input.length;

	const readParenArg = (allowEscapedQuote) => {
		if (input.slice(i, i + 2) !== "('") return null;
		i += 2;
		const start = i;
		while (i < len) {
			if (allowEscapedQuote && input[i] === "\\" && input[i + 1] === "'") {
				i += 2;
				continue;
			}
			if (input[i] === "'" && input[i + 1] === ")") {
				const arg = input.slice(start, i);
				i += 2;
				return arg;
			}
			i++;
		}
		const arg = input.slice(start);
		i = len;
		return arg;
	};

	while (i < len) {
		const ch = input[i];

		// Whitespace
		if (/\s/.test(ch)) {
			const start = i;
			while (i < len && /\s/.test(input[i])) i++;
			tokens.push({ kind: "ws", raw: input.slice(start, i) });
			continue;
		}

		// Line comment //
		if (ch === "/" && input[i + 1] === "/") {
			const start = i;
			while (i < len && input[i] !== "\n") i++;
			tokens.push({ kind: "comment", raw: input.slice(start, i) });
			continue;
		}

		// Block comment /* ... */
		if (ch === "/" && input[i + 1] === "*") {
			const end = input.indexOf("*/", i + 2);
			const next = end === -1 ? len : end + 2;
			tokens.push({ kind: "comment", raw: input.slice(i, next) });
			i = next;
			continue;
		}

		// Cursor movement < or >
		if (ch === "<" || ch === ">") {
			const start = i;
			while (i < len && input[i] === ch) i++;
			tokens.push({ kind: "cursor", raw: input.slice(start, i) });
			continue;
		}

		// Backslash symbol (\s, \a, \A, \n, \r, \t)
		if (ch === "\\" && i + 1 < len && /[aAsSnrtA]/.test(input[i + 1])) {
			const name = "\\" + input[i + 1];
			const start = i;
			i += 2;
			const arg = readParenArg(false);
			tokens.push({ kind: "symbol", name, arg, raw: input.slice(start, i) });
			continue;
		}

		// Single-letter symbol
		if (/[a-zA-Z]/.test(ch)) {
			const name = ch;
			const start = i;
			i += 1;
			const arg = readParenArg(name === "j");
			tokens.push({ kind: "symbol", name, arg, raw: input.slice(start, i) });
			continue;
		}

		// Unexpected character (preserve as raw so we don't drop anything silently)
		tokens.push({ kind: "raw", raw: ch });
		i++;
	}

	return tokens;
}

/**
 * Parses key="value" / key='value' / bare key settings inside `\s('...')`.
 * Handles inner single quotes in eSite HTML captions (e.g. `caption='<i class="x"></i> T'`).
 *
 * @param {string} raw Settings string.
 * @returns {Array<{ key: string, value: string|true }>} Parsed entries.
 */
function parseEsiteSettings(raw) {
	const entries = [];
	let i = 0;
	const len = raw.length;
	while (i < len) {
		while (i < len && /\s/.test(raw[i])) i++;
		if (i >= len) break;
		const keyStart = i;
		while (i < len && !/[\s=]/.test(raw[i])) i++;
		const key = raw.slice(keyStart, i);
		while (i < len && /\s/.test(raw[i])) i++;
		if (raw[i] !== "=") {
			entries.push({ key, value: true });
			continue;
		}
		i++; // skip '='
		while (i < len && /\s/.test(raw[i])) i++;
		const quote = raw[i];
		if (quote === '"' || quote === "'") {
			i++;
			const valStart = i;
			while (i < len) {
				if (raw[i] === quote && (i + 1 >= len || /\s/.test(raw[i + 1]))) {
					break;
				}
				i++;
			}
			const value = raw.slice(valStart, i);
			if (raw[i] === quote) i++;
			entries.push({ key, value });
		} else {
			const valStart = i;
			while (i < len && !/\s/.test(raw[i])) i++;
			entries.push({ key, value: raw.slice(valStart, i) });
		}
	}
	return entries;
}

function serializeSettings(entries) {
	return entries.map(({ key, value }) => {
		if (value === true) return key;
		// Outer WBLL uses \s('...'), so inner single quotes would terminate \s('...').
		const safe = String(value).replaceAll('"', "'").replaceAll("'", "&#39;");
		// Keep HTML attributes readable with single quotes? No, inside \s('...') any literal ' ends \s('...') in STW!
		// STW regex is /(\\[aAs])(?:\('([^]*?)'\))/ - so ' inside \s('...') is unsafe ONLY if followed by ).
		// Using double quotes for setting values and single quotes inside HTML (without ')') is safe, or &quot;.
		return `${key}="${String(value).replaceAll('"', "&quot;")}"`;
	}).join(" ");
}

function transformSettings(arg, ctx, findings) {
	const entries = parseEsiteSettings(arg ?? "");
	const out = [];
	const location = ctx.location || "unknown";

	for (const { key, value } of entries) {
		const lower = key.toLowerCase();
		if (ctx.isTabPanel && (lower === "header" || lower === "caption")) {
			findings.autoConverted.push({
				location,
				rule: "tab-panel-heading",
				detail: `Omitted redundant "${lower}" setting inside tabs panel`
			});
			continue;
		}
		if (UNSUPPORTED_SETTINGS.has(lower)) {
			findings.manualReview.push({
				location,
				rule: "unsupported-setting",
				detail: `Setting "${key}" is not supported in Spin the Web`
			});
			continue;
		}

		let nextKey = lower;
		if (lower === "period") {
			nextKey = "mode";
			findings.autoConverted.push({ location, rule: "setting-rename", detail: `period -> mode` });
		} else if (lower === "image") {
			nextKey = "src";
			findings.autoConverted.push({ location, rule: "setting-rename", detail: `image -> src` });
		}

		if (value === true) {
			out.push({ key: nextKey, value: true });
			continue;
		}

		let nextVal = rewritePlaceholders(value, ctx, findings);

		const memberMatch = /^esite;(isnotmember|ismember);(.*)$/i.exec(nextVal.trim());
		if (memberMatch) {
			const kind = memberMatch[1].toLowerCase();
			const roles = memberMatch[2]
				.split(",")
				.map((r) => r.trim())
				.filter(Boolean)
				.map((r) => normalizeGroupNameToRoleId(r));
			const rewritten = `stw${kind};${roles.join(",")}`;
			findings.autoConverted.push({
				location,
				rule: "setting-ismember",
				detail: `${lower}="${value}" -> ${lower}="${rewritten}"`
			});
			nextVal = rewritten;
		} else if (lower === "enabled" || lower === "visible") {
			if (nextVal.trim().startsWith("=")) {
				findings.manualReview.push({
					location,
					rule: "setting-vbscript",
					detail: `Setting ${lower}="${value}" uses VBScript expression`
				});
				continue;
			}
		}

		out.push({ key: nextKey, value: nextVal });
	}

	if (out.length === 0) return "";
	// Serialize cleanly: if HTML inside value has ", convert inner " to ' (safe as long as not followed by ')')
	const serialized = out.map(({ key, value }) => {
		if (value === true) return key;
		let v = String(value);
		// Ensure no literal ') sequence inside \s('...')
		v = v.replaceAll("')", "&#39;)");
		if (v.includes('"')) {
			v = v.replaceAll('"', "'").replaceAll("')", "&#39;)");
		}
		return `${key}="${v}"`;
	}).join(" ");
	return `\\s('${serialized}')`;
}

function appendRequiredToAttrString(attrStr) {
	if (/\brequired\b/i.test(attrStr)) return attrStr;
	const trimmed = attrStr.trimEnd();
	return trimmed ? `${trimmed} required` : "required";
}

function parseNumericPageId(dest) {
	const trimmed = String(dest ?? "").trim();
	if (/^\d+$/.test(trimmed)) return Number(trimmed);
	const aspMatch = /^(?:https?:\/\/[^/]+)?\/?default\.asp\?([^#]*?)(?:#[\s\S]*)?$/i.exec(trimmed);
	if (aspMatch) {
		const pageMatch = /(?:^|&)\*p=(\d+)(?:&|$)/i.exec(aspMatch[1] || "");
		if (pageMatch) return Number(pageMatch[1]);
	}
	return null;
}

function resolveExportCallerTarget(rawDest, tokens, idx, ctx, findings) {
	const pid = parseNumericPageId(rawDest);
	const exportInfo = pid != null ? ctx.exportPageTargets?.get(pid) : null;
	if (!exportInfo) return null;

	let sectionNum = null;
	let dropTokenIndex = -1;
	for (let j = idx + 1; j < tokens.length; j++) {
		const tok = tokens[j];
		if (tok.kind !== "symbol" || (tok.name !== "p" && tok.name !== "q")) break;
		if (tok.name === "p" && tok.arg != null) {
			const parts = splitWbllArgs(tok.arg);
			if (parts[0]?.trim().toLowerCase() === "section" && /^-?\d+$/.test(parts[1]?.trim() ?? "")) {
				sectionNum = Number(parts[1].trim());
				dropTokenIndex = j;
				break;
			}
		}
	}

	const targetCid = (sectionNum != null ? exportInfo.bySection.get(sectionNum) : exportInfo.bySection.get(1000)) ?? exportInfo.defaultContentId;
	const targetPath = ctx.contentIdToPath?.get(targetCid) ?? ctx.contentIdToUuid?.get(targetCid);
	if (!targetPath) return null;

	findings.autoConverted.push({
		location: ctx.location || "unknown",
		rule: "export-caller-target",
		detail: `Rewrote export page ${pid}${sectionNum != null ? ` (section=${sectionNum})` : ""} target -> ${targetPath}`
	});
	return { targetPath, dropTokenIndex };
}

function resolvePageTarget(dest, ctx, findings) {
	const trimmed = String(dest ?? "").trim();
	if (!trimmed || trimmed === ".") return trimmed;
	if (/^\d+$/.test(trimmed)) {
		const id = Number(trimmed);
		const target = ctx.pageIdToPath?.get(id) ?? ctx.pageIdToUuid?.get(id);
		if (target) return target;
		findings.manualReview.push({
			location: ctx.location,
			rule: "missing-page-target",
			detail: `Referenced page ID ${trimmed} not found in eSitePages`
		});
		return trimmed;
	}
	const aspMatch = /^(?:https?:\/\/[^/]+)?\/?default\.asp\?([^#]*?)(#[\s\S]*)?$/i.exec(trimmed);
	if (aspMatch) {
		const qs = aspMatch[1] || "";
		const hash = aspMatch[2] || "";
		const pageMatch = /(?:^|&)\*p=(\d+)(?:&|$)/i.exec(qs);
		if (pageMatch) {
			const id = Number(pageMatch[1]);
			const target = ctx.pageIdToPath?.get(id) ?? ctx.pageIdToUuid?.get(id);
			if (target) {
				const rest = qs
					.split("&")
					.filter((part) => part && !/^\*p=\d+$/i.test(part))
					.join("&");
				const suffix = (rest ? `?${rest}` : "") + hash;
				return rewritePlaceholders(`${target}${suffix}`, ctx, findings);
			}
		}
	}
	return rewritePlaceholders(trimmed, ctx, findings);
}

/**
 * Rewrites static `default.asp?*p=<id>(&...)?` URLs in HTML/JS strings to
 * Spin the Web page paths (e.g. `/area/page?param=val`). Leaves dynamic
 * concatenations like `"default.asp?*p=" + expr` untouched.
 *
 * @param {string} text Input HTML/JS/text string.
 * @param {object} ctx Transformation context.
 * @returns {string} Rewritten text.
 */
export function rewriteDefaultAspPageLinks(text, ctx) {
	if (!text || typeof text !== "string") return text;
	return text.replace(
		/(["'])(?:https?:\/\/[^/"']+)?\/?default\.asp\?([^"'\s<>#]*?\*p=(\d+)[^"'\s<>#]*?)(#[^"'\s<>]*)?\1(?!\s*\+)/gi,
		(full, quote, qs, pageIdStr, hash = "") => {
			const id = Number(pageIdStr);
			const target = ctx.pageIdToPath?.get(id) ?? ctx.pageIdToUuid?.get(id);
			if (!target) return full;
			const rest = qs
				.split("&")
				.filter((part) => part && !/^\*p=\d+$/i.test(part))
				.join("&");
			return `${quote}${target}${rest ? `?${rest}` : ""}${hash || ""}${quote}`;
		}
	);
}

const TRIVIAL_ESITE_CALLBACKS = new Set(["", "null", "undefined", "eSiteSetup", "eSiteSetupPopupList"]);

function findMatchingParen(str, openIdx) {
	let depth = 0;
	let quote = null;
	for (let i = openIdx; i < str.length; i++) {
		const ch = str[i];
		if (quote) {
			if (ch === "\\" && i + 1 < str.length) {
				i++;
				continue;
			}
			if (ch === quote) quote = null;
			continue;
		}
		if (ch === "'" || ch === '"' || ch === "`") {
			quote = ch;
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

function splitJsCallArgs(argText) {
	const args = [];
	let start = 0;
	let paren = 0;
	let brace = 0;
	let bracket = 0;
	let quote = null;
	for (let i = 0; i < argText.length; i++) {
		const ch = argText[i];
		if (quote) {
			if (ch === "\\" && i + 1 < argText.length) {
				i++;
				continue;
			}
			if (ch === quote) quote = null;
			continue;
		}
		if (ch === "'" || ch === '"' || ch === "`") {
			quote = ch;
			continue;
		}
		if (ch === "(") paren++;
		else if (ch === ")") paren--;
		else if (ch === "{") brace++;
		else if (ch === "}") brace--;
		else if (ch === "[") bracket++;
		else if (ch === "]") bracket--;
		else if (ch === "," && paren === 0 && brace === 0 && bracket === 0) {
			args.push(argText.slice(start, i).trim());
			start = i + 1;
		}
	}
	const tail = argText.slice(start).trim();
	if (tail || args.length > 0) args.push(tail);
	return args;
}

export function pickerResponseFields(layout) {
	const tokens = tokenizeWbll(layout);
	const rows = tokens.filter(token => token.kind === "symbol" && token.name === "\\A" &&
		/\beSitePopupListResponse\s*\(/i.test(token.arg ?? ""));
	if (rows.length !== 1 || (layout.match(/\beSitePopupListResponse\s*\(/gi) ?? []).length !== 1)
		return null;
	const arg = rows[0].arg;
	const match = /\bonclick\s*=\s*"([^"]*)"/i.exec(arg);
	if (!match) return null;
	const call = /^\s*eSitePopupListResponse\s*\(/i.exec(match[1]);
	if (!call) return null;
	const open = call[0].lastIndexOf("(");
	const close = findMatchingParen(match[1], open);
	if (close < 0 || !/^\s*;?\s*$/.test(match[1].slice(close + 1))) return null;
	const args = splitJsCallArgs(match[1].slice(open + 1, close));
	if (args.length < 3 || !/^event$/i.test(args[0]) || !/^(['"])@dest\1$/i.test(args[1])) return null;
	const fields = args.slice(2).map(value => /^(['"])(@@[a-z][a-z0-9_]*)\1$/i.exec(value)?.[2]);
	if (fields.some(value => !value)) return null;
	return { fields, rowArg: arg, onclick: match[0] };
}

function rewritePickerInput(attrs, ctx, findings, attachedToInput = true) {
	if (!/\bdata-list\b/i.test(attrs)) return attrs;
	const list = /\bdata-list\s*=\s*(["'])(\d+)\1/i.exec(attrs);
	const id = list ? Number(list[2]) : null;
	const target = ctx.pickerTargets?.get(id);
	const dest = /\bdata-dest\s*=\s*(["'])([^"']*)\1/i.exec(attrs);
	const names = dest?.[2].trim().split(/\s+/).filter(Boolean) ?? [];
	if (!attachedToInput || !target || /\btype\s*=\s*["']tags["']/i.test(attrs) ||
		!dest || names.length === 0 || names.length > target.fields.length ||
		names.some(name => !/^[a-z_][a-z0-9_.-]*$/i.test(name)) ||
		/\bon(?:click|keydown|input)\s*=/i.test(attrs)) {
		findings.manualReview.push({
			location: ctx.location,
			rule: "picker-manual",
			detail: `Picker data-list${id === null ? "" : `="${id}"`} needs manual migration (unsupported target, destinations, tags, or existing event handlers)`
		});
		return attrs;
	}
	const open = `if(typeof stwWS===\`undefined\`||!stwWS||stwWS.readyState!==1){stwMessage(\`Picker connection unavailable\`,\`error\`);return}const p=new URLSearchParams(location.search);new URLSearchParams(this.dataset.stwPickerQs||\`\`).forEach((v,k)=>p.set(k,v));const token=crypto.randomUUID();this.dataset.stwPickerOrigin=token;p.set(\`pickercontent\`,\`${target.uuid}\`);p.set(\`pickertoken\`,token);p.set(\`txt\`,this.value);stwWS.send(JSON.stringify({method:\`PATCH\`,resource:\`${STW_COMMON_UUIDS.pickerModal}\`,options:{section:\`modal\`},search:\`?\`+p.toString()}))`;
	const clear = "if(!event.isTrusted)return;const f=this.form||this.closest(`form`),r=this.closest(`tr`);if(!f)return;this.dataset.stwPickerDest.split(/\\s+/).forEach(n=>{const a=[...f.elements].filter(x=>x.name===n&&x.type===`hidden`),b=r?a.filter(x=>r.contains(x)):[],v=b.length?b:a;if(v.length===1)v[0].value=``})";
	const rewritten = attrs
		.replace(list[0], `data-stw-picker-dest="${dest[2]}"`)
		.replace(dest[0], "")
		.replace(/\bdata-qs\s*=/i, "data-stw-picker-qs=")
		+ ` onclick="${open}" onkeydown="if(event.key===\`Enter\`){event.preventDefault();${open}}" oninput="${clear}"`;
	findings.autoConverted.push({
		location: ctx.location,
		rule: "picker-input",
		detail: `Converted data-list="${id}" to the stwCommon modal picker`
	});
	return rewritten;
}

function rewritePickerRow(arg, ctx, findings) {
	const response = ctx.pickerResponse;
	if (!response || arg !== response.rowArg) return null;
	const prepare = "this.querySelectorAll(`[data-stw-picker-raw]`).forEach((e,i)=>this.setAttribute(`data-stw-picker-value-`+i,encodeURIComponent(e.textContent)))";
	const row = arg.replace(response.onclick, `data-stw-picker-select role="button" tabindex="0" onclick="${prepare}" onkeydown="if(event.key===\`Enter\`||event.key===\` \`){${prepare}}"`);
	const values = response.fields.map((field, index) =>
		`l('')\\a('hidden data-stw-picker-raw')e(';stwPickerValue${index};${field}')`
	).join("");
	findings.autoConverted.push({
		location: ctx.location,
		rule: "picker-response",
		detail: "Converted eSitePopupListResponse to the stwCommon picker selection contract"
	});
	return { row, values };
}

function rewriteStaticContentUrlLiteral(literal, contentIdToUuid) {
	const qIndex = literal.indexOf("?");
	if (qIndex === -1) return null;
	const prefix = literal.slice(0, qIndex);
	if (prefix && !/^(?:\/?(?:default\.asp)?)?$/i.test(prefix)) return null;
	const qs = literal.slice(qIndex + 1);
	const parts = qs.split("&");
	let contentId = null;
	const rest = [];
	for (const part of parts) {
		const rMatch = /^\*r=(\d+)$/i.exec(part);
		if (rMatch) {
			contentId = Number(rMatch[1]);
			continue;
		}
		if (/^\*p=(?:\d+|\{@\*p\})$/i.test(part)) continue;
		if (part !== "") rest.push(part);
	}
	if (contentId == null) return null;
	const uuid = contentIdToUuid?.get(contentId);
	if (!uuid) return { missingId: contentId };
	return {
		contentId,
		uuid,
		search: rest.length ? `?${rest.join("&")}` : ""
	};
}

/**
 * Rewrites legacy eSite client JS helpers (`eSiteSC`/`eSiteGC`/`eSiteCC` -> `stwSC`/`stwGC`/`stwCC`,
 * static `eSiteRefresh`/`eSitePopup` -> `stwWS.send(JSON.stringify({ method: "PATCH", ... }))`),
 * and flags dynamic or unsupported eSite JS helpers for manual review.
 *
 * @param {string} code JavaScript or HTML snippet.
 * @param {object} ctx Transformation context (`location`, `contentIdToUuid`).
 * @param {{ manualReview: Array, autoConverted: Array }} findings Findings collector.
 * @param {{ inWbllAttr?: boolean }} [options] Formatting options.
 * @returns {string} Rewritten JS/HTML snippet.
 */
export function rewriteEsiteClientJs(code, ctx, findings, options = {}) {
	if (!code || typeof code !== "string") return code;
	const inWbllAttr = Boolean(options.inWbllAttr);
	const location = ctx.location || "unknown";

	// 1. Cookie helpers: eSiteSC / eSiteGC / eSiteCC -> stwSC / stwGC / stwCC
	let cookieCount = 0;
	let out = code.replace(/\beSite(SC|GC|CC)\s*\(/g, (_, kind) => {
		cookieCount++;
		return `stw${kind.toUpperCase()}(`;
	});
	if (cookieCount > 0) {
		findings.autoConverted.push({
			location,
			rule: "esite-cookie-helper",
			detail: `Converted ${cookieCount} eSite cookie helper call(s) to stwSC/stwGC/stwCC`
		});
	}

	// 2. eSiteRefresh(...) and eSitePopup(...)
	const callPattern = /\beSite(Refresh|Popup)\s*\(/gi;
	let result = "";
	let cursor = 0;
	let match;
	while ((match = callPattern.exec(out)) !== null) {
		const callStart = match.index;
		const openParen = callPattern.lastIndex - 1;
		const closeParen = findMatchingParen(out, openParen);
		if (closeParen === -1) continue;

		result += out.slice(cursor, callStart);
		const fullCall = out.slice(callStart, closeParen + 1);
		const isRefresh = match[1].toLowerCase() === "refresh";
		const args = splitJsCallArgs(out.slice(openParen + 1, closeParen));
		const urlExpr = args[0] ?? "";
		const litMatch = /^(['"])([^'"]*)\1([\s\S]*)$/.exec(urlExpr);

		if (!litMatch) {
			findings.manualReview.push({
				location,
				rule: "legacy-esite-js-dynamic",
				detail: `Dynamic ${match[0].slice(0, -1)} call requires manual conversion to stwWS.send(JSON.stringify({ method: "PATCH", resource: "<uuid>", ... }))`
			});
			result += fullCall;
			cursor = closeParen + 1;
			callPattern.lastIndex = cursor;
			continue;
		}

		const [, origQuote, literal, tailExpr] = litMatch;
		const rewritten = rewriteStaticContentUrlLiteral(literal, ctx.contentIdToUuid);
		if (!rewritten) {
			findings.manualReview.push({
				location,
				rule: "legacy-esite-js-dynamic",
				detail: `Dynamic ${match[0].slice(0, -1)} URL (${urlExpr.slice(0, 60)}) requires manual conversion`
			});
			result += fullCall;
			cursor = closeParen + 1;
			callPattern.lastIndex = cursor;
			continue;
		}

		if (rewritten.missingId != null) {
			findings.manualReview.push({
				location,
				rule: "missing-esite-target",
				detail: `Referenced content ID ${rewritten.missingId} not found in eSiteContents`
			});
			result += fullCall;
			cursor = closeParen + 1;
			callPattern.lastIndex = cursor;
			continue;
		}

		const q = inWbllAttr ? origQuote : '"';
		const props = [
			`method: ${q}PATCH${q}`,
			`resource: ${q}${rewritten.uuid}${q}`
		];
		if (!isRefresh) {
			props.push(`options: { section: ${q}modal${q} }`);
		}
		if (rewritten.search !== "" || tailExpr.trim() !== "") {
			props.push(`search: ${q}${rewritten.search}${q}${tailExpr}`);
		}
		const replacement = `stwWS.send(JSON.stringify({ ${props.join(", ")} }))`;

		const rawCallback = (isRefresh ? args[2] : args[1]) ?? "";
		const cb = rawCallback.trim();
		if (cb && !TRIVIAL_ESITE_CALLBACKS.has(cb)) {
			findings.manualReview.push({
				location,
				rule: "esite-ws-callback",
				detail: `Dropped legacy ${match[0].slice(0, -1)} callback (${cb.slice(0, 80)}) when converting to stwWS.send(...); move post-render logic into target content ${rewritten.uuid}`
			});
		}

		findings.autoConverted.push({
			location,
			rule: "esite-ws-content",
			detail: `Converted eSite${match[1]}(*r=${rewritten.contentId}) -> stwWS.send(PATCH ${rewritten.uuid}${isRefresh ? "" : ", section=modal"})`
		});

		result += replacement;
		cursor = closeParen + 1;
		callPattern.lastIndex = cursor;
	}
	result += out.slice(cursor);

	// 3. Flag remaining legacy eSite JS helpers
	const remainingHelpers = [];
	const seenHelpers = new Set();
	for (const m of result.matchAll(/\beSite(?:PopupListResponse|PopupList|Load|CS|CKV?|SV?|T)\b/gi)) {
		const key = m[0].toLowerCase();
		if (!seenHelpers.has(key)) {
			seenHelpers.add(key);
			remainingHelpers.push(m[0]);
		}
	}
	if (remainingHelpers.length > 0) {
		findings.manualReview.push({
			location,
			rule: "legacy-esite-js",
			detail: `Script references remaining legacy eSite JS helper(s): ${remainingHelpers.join(", ")}`
		});
	}

	return result;
}

function transformButton(arg, followingTokens, ctx, findings, overrideDest = null) {
	const parts = splitWbllArgs(arg ?? "");
	const location = ctx.location || "unknown";
	const rawDest = parts[0] ?? "";
	const rawCaption = rewritePlaceholders(parts[1] ?? "", ctx, findings);
	const rawImage = rewritePlaceholders(parts[2] ?? "", ctx, findings);
	const obj = (parts[3] ?? "").trim().toLowerCase();
	const routine = (parts[4] ?? "").trim().toLowerCase();
	const extra = parts.slice(5).map((p) => rewritePlaceholders(p, ctx, findings));

	const dest = overrideDest ?? resolvePageTarget(rawDest, ctx, findings);
	const captionHtml = `${rawImage ? `<img src="${rawImage}" alt="">` : ""}${rawCaption}`;

	let actionArgs = [];
	if (obj === "esite") {
		switch (routine) {
			case "insert":
			case "update":
			case "delete": {
				const stwAction = `stw${routine}`;
				const explicitConn = extra[0]?.trim();
				const explicitCmd = extra.slice(1).join(";").trim();
				const connector = explicitConn || ctx.connector || "";
				const command = explicitCmd ? transformQuery(explicitCmd, ctx, findings) : (ctx.query || "");
				if (connector && command) {
					actionArgs = [dest, stwAction, connector, command];
				} else {
					actionArgs = [dest, stwAction];
					findings.manualReview.push({
						location,
						rule: "sql-cud-missing-command",
						detail: `Button "${rawCaption}" (${stwAction}) requires explicit connector and SQL command`
					});
				}
				break;
			}
			case "filter":
				actionArgs = [dest, "stwfilter"];
				break;
			case "find":
				actionArgs = [dest, "stwsearch"];
				break;
			case "reset":
				actionArgs = [dest, "stwreset"];
				break;
			case "logon":
				if (extra.every((v) => v.trim() === "")) {
					actionArgs = [dest, "stwlogoff"];
				} else {
					actionArgs = [dest, "stwlogon", ...extra];
				}
				break;
			case "changepwd":
				actionArgs = [dest, "stwpwdreset"];
				break;
			case "go":
				actionArgs = [dest, "stwsubmit"];
				findings.autoConverted.push({
					location,
					rule: "esite-go-button",
					detail: `Converted esite;go button "${rawCaption}" -> stwsubmit`
				});
				break;
			default:
				actionArgs = [dest, "stwsubmit"];
				findings.manualReview.push({
					location,
					rule: "unsupported-esite-action",
					detail: `Unsupported eSite action "esite;${routine}" on button "${rawCaption}"`
				});
		}
	} else if (obj === "vbscript") {
		actionArgs = [dest, "stwsubmit"];
		findings.manualReview.push({
			location,
			rule: "vbscript-button",
			detail: `Button "${rawCaption}" invokes vbscript;${parts[4] ?? ""}; migrate to Node connector or STW Studio`
		});
	} else if (obj) {
		// <datasource>;<storedProcOrSql>
		const cmd = transformQuery([parts[4] ?? "", ...extra].filter(Boolean).join(" "), ctx, findings);
		actionArgs = [dest, "stwsubmit", obj, cmd];
		findings.autoConverted.push({
			location,
			rule: "button-submit",
			detail: `Converted ${obj};${parts[4] ?? ""} -> stwsubmit;${obj};...`
		});
	} else {
		actionArgs = [dest, "stwsubmit"];
	}

	const bStr = `b('${joinWbllArgs(actionArgs)}')`;
	const tStr = captionHtml ? `t('${captionHtml.replaceAll("')", "&#39;)")}')` : "";
	return { bStr, tStr };
}

function transformChoice(name, arg, ctx, findings) {
	if (arg == null) return `${name}`;
	const parts = splitWbllArgs(arg);
	const location = ctx.location || "unknown";

	// Check VBScript default value (parts[1])
	if (parts[1] && parts[1].trim().startsWith("=")) {
		const expr = parts[1].trim();
		const bitwise = /^=cint\(\s*"0(@[a-z0-9_]+)"\s*\)\s+and\s+(\d+)$/i.exec(expr);
		if (VBSCRIPT_NOW_RE.test(expr)) {
			parts[1] = "@@stwnow";
			findings.autoConverted.push({
				location,
				rule: "vbscript-now",
				detail: `Converted VBScript "${expr}" -> "@@stwnow" in ${name}(...)`
			});
		} else if (bitwise) {
			parts[1] = `@${bitwise[1].slice(1)}`;
			findings.autoConverted.push({
				location,
				rule: "vbscript-bitwise-checkbox",
				detail: `Converted "${expr}" -> "${parts[1]}" (verify bitwise filter binding)`
			});
		} else {
			findings.manualReview.push({
				location,
				rule: "vbscript-expr",
				detail: `VBScript default expression "${expr}" in ${name}(...) requires manual conversion`
			});
		}
	} else if (parts[1] !== undefined) {
		parts[1] = rewritePlaceholders(parts[1], ctx, findings);
	}
	if (parts[0] !== undefined) {
		parts[0] = rewritePlaceholders(parts[0], ctx, findings);
	}

	if (parts.length >= 3) {
		const rawSource = parts[2].trim();
		// Strip :d column hint (e.g. 1:4 -> 1, 2:4 -> 2)
		const hintMatch = /^([123]):\d+$/.exec(rawSource);
		if (hintMatch) {
			parts[2] = hintMatch[1];
			findings.autoConverted.push({
				location,
				rule: "choice-grid-hint",
				detail: `Stripped grid column hint "${rawSource}" -> "${parts[2]}" in ${name}(...)`
			});
		}

		const sourceType = parts[2].trim().toLowerCase();
		if (sourceType === "3") {
			// eSite 3-col inline: (value, group, label) -> STW: (value, label, group)
			for (let k = 3; k + 2 < parts.length; k += 3) {
				const grp = parts[k + 1];
				parts[k + 1] = parts[k + 2];
				parts[k + 2] = grp;
			}
			findings.autoConverted.push({
				location,
				rule: "choice-3col-swap",
				detail: `Swapped 3-column choice order (value, group, label) -> (value, label, group)`
			});
		} else if (sourceType === "vbscript") {
			findings.manualReview.push({
				location,
				rule: "vbscript-choice-source",
				detail: `Choice ${name}(...) uses vbscript; source which is not supported in STW`
			});
		} else if (sourceType !== "" && sourceType !== "1" && sourceType !== "2") {
			// Connector query: connector;query
			const sql = parts.slice(3).join(";");
			const rewrittenSql = transformQuery(sql, ctx, findings);
			parts.splice(3, parts.length - 3, rewrittenSql);
		}
	}

	return `${name}('${joinWbllArgs(parts)}')`;
}

/**
 * Generates the pure WBLL fallback layout for eSite `IndexedLinks` (`-103`).
 *
 * @returns {string} STW WBLL layout.
 */
export function buildIndexedLinksFallback() {
	const links = ["a('.')q('.')p('letter;')t('*')"];
	for (let code = 65; code <= 90; code++) {
		const ch = String.fromCharCode(code);
		links.push(`a('.')q('.')p('letter;${ch}')t('${ch}')`);
	}
	return links.join(" ");
}

/**
 * Transforms an eSite WBLL layout string into Spin the Web WBLL.
 *
 * @param {string|null|undefined} rawLayout Source eSite WBLL.
 * @param {object} ctx Transformation context (`location`, `renderAs`, `connector`, `query`, `pageIdToUuid`, `contentIdToUuid`, `isTabPanel`).
 * @param {{ manualReview: Array, autoConverted: Array }} findings Findings collector.
 * @returns {string} Transformed STW WBLL.
 */
export function transformWbll(rawLayout, ctx, findings) {
	if (Number(ctx.renderAs) === -103) {
		findings.autoConverted.push({
			location: ctx.location,
			rule: "indexed-links-fallback",
			detail: "Generated pure WBLL A-Z fallback for IndexedLinks (-103)"
		});
		return buildIndexedLinksFallback();
	}

	const { text: sanitized, strippedCount } = sanitizeXmlText(rawLayout);
	if (strippedCount > 0) {
		findings.autoConverted.push({
			location: ctx.location,
			rule: "xml-control-chars",
			detail: `Stripped ${strippedCount} invalid XML 1.0 control character(s) from layout`
		});
	}

	const tokens = tokenizeWbll(sanitized);
	const out = [];
	let pickerValues = "";

	for (let idx = 0; idx < tokens.length; idx++) {
		const tok = tokens[idx];
		if (tok.kind !== "symbol") {
			out.push(tok.raw);
			continue;
		}

		let name = tok.name;
		let arg = tok.arg;
		let needsRequired = false;

		if (UNSUPPORTED_UPPER.has(name)) {
			if (REQUIRED_UPPER_INPUTS.has(name)) needsRequired = true;
			const lower = name.toLowerCase();
			findings.autoConverted.push({
				location: ctx.location,
				rule: "uppercase-symbol",
				detail: `Lowercased unsupported uppercase symbol "${name}" -> "${lower}"${needsRequired ? " (+ required)" : ""}`
			});
			name = lower;
		}

		if (name === "\\s") {
			if (arg != null) {
				const s = transformSettings(arg, ctx, findings);
				if (s) out.push(rewriteDefaultAspPageLinks(s, ctx));
			}
			continue;
		}

		if (name === "\\a") {
			if (arg != null) {
				let cleaned = rewritePlaceholders(arg.replaceAll("\\;", ";"), ctx, findings);
				let previous = idx - 1;
				while (previous >= 0 && tokens[previous].kind === "ws") previous--;
				cleaned = rewritePickerInput(cleaned, ctx, findings,
					tokens[previous]?.kind === "symbol" && /^(?:e|E)$/.test(tokens[previous].name));
				cleaned = rewriteEsiteClientJs(cleaned, ctx, findings, { inWbllAttr: true });
				cleaned = rewriteDefaultAspPageLinks(cleaned, ctx);
				out.push(`\\a('${cleaned}')`);
			} else {
				out.push("\\a");
			}
			continue;
		}

		if (name === "\\A") {
			const isApplicable = ctx.renderAs == null || ROW_ATTR_APPLICABLE_RENDER_AS.has(Number(ctx.renderAs));
			if (!isApplicable) {
				findings.manualReview.push({
					location: ctx.location,
					rule: "row-attributes-non-applicable",
					detail: `\\A(...) is not applicable for this content type and will be ignored by Webspinner`
				});
			}
			if (arg != null) {
				const picker = rewritePickerRow(arg, ctx, findings);
				if (picker) pickerValues = picker.values;
				const cleaned = cleanRowAttrArg(picker?.row ?? arg, ctx, findings);
				out.push(`\\A('${cleaned}')`);
			} else {
				out.push("\\A");
			}
			continue;
		}

		if (name === "\\n") {
			const isApplicable = ctx.renderAs == null || ROW_ATTR_APPLICABLE_RENDER_AS.has(Number(ctx.renderAs));
			if (!isApplicable) {
				findings.manualReview.push({
					location: ctx.location,
					rule: "row-attributes-non-applicable",
					detail: `\\n is not applicable for this content type and will be ignored by Webspinner`
				});
			}
			// Collapse \n\A('...') -> \n('...') (ignoring intervening whitespace)
			let nextIdx = idx + 1;
			while (nextIdx < tokens.length && tokens[nextIdx].kind === "ws") nextIdx++;
			if (nextIdx < tokens.length && tokens[nextIdx].kind === "symbol" && tokens[nextIdx].name === "\\A" && tokens[nextIdx].arg != null) {
				const cleaned = cleanRowAttrArg(tokens[nextIdx].arg, ctx, findings);
				findings.autoConverted.push({
					location: ctx.location,
					rule: "newline-row-attrs",
					detail: "Collapsed \\n\\A(...) -> \\n(...)"
				});
				out.push(`\\n('${cleaned}')`);
				idx = nextIdx;
			} else {
				out.push(arg != null ? `\\n('${cleanRowAttrArg(arg, ctx, findings)}')` : "\\n");
			}
			continue;
		}

		if (name === "\\r" || name === "\\t") {
			out.push(arg != null ? `${name}('${rewritePlaceholders(arg.replaceAll("\\;", ";"), ctx, findings)}')` : name);
			continue;
		}

		if (name === "b") {
			if (arg != null) {
				const rawDest = splitWbllArgs(arg)[0] ?? "";
				const exportTarget = resolveExportCallerTarget(rawDest, tokens, idx, ctx, findings);
				const { bStr, tStr } = transformButton(arg, tokens.slice(idx + 1), ctx, findings, exportTarget?.targetPath ?? null);
				out.push(bStr);
				// Preserve any chained p(...) / q(...) directly after b(...) before emitting t('caption')
				while (idx + 1 < tokens.length && tokens[idx + 1].kind === "symbol" && (tokens[idx + 1].name === "p" || tokens[idx + 1].name === "q")) {
					idx++;
					if (exportTarget && idx === exportTarget.dropTokenIndex) continue;
					const chained = tokens[idx];
					const cArg = chained.arg != null ? rewritePlaceholders(chained.arg.replaceAll("\\;", ";"), ctx, findings) : null;
					out.push(cArg != null ? `${chained.name}('${cArg}')` : chained.name);
				}
				if (tStr) out.push(tStr);
			} else {
				out.push("b");
			}
			continue;
		}

		if (name === "e") {
			if (arg != null) {
				const parts = splitWbllArgs(arg).map((p) => rewritePlaceholders(p, ctx, findings));
				if (parts[0]?.startsWith("|")) {
					parts[0] = parts[0].slice(1);
					findings.autoConverted.push({
						location: ctx.location,
						rule: "input-pipe-prefix",
						detail: `Stripped leading "|" from e('${arg}')`
					});
				}
				if (parts[2] && VBSCRIPT_NOW_RE.test(parts[2].trim())) {
					const rawVal = parts[2].trim();
					parts[2] = "@@stwnow";
					findings.autoConverted.push({
						location: ctx.location,
						rule: "vbscript-now",
						detail: `Converted VBScript "${rawVal}" -> "@@stwnow" in e(...)`
					});
				}
				out.push(`e('${joinWbllArgs(parts)}')`);
			} else {
				out.push("e");
			}
			if (needsRequired) idx = applyRequiredAfter(tokens, idx, out, ctx, findings);
			continue;
		}

		if (name === "m") {
			if (arg != null) {
				const parts = splitWbllArgs(arg).map((p) => rewritePlaceholders(p, ctx, findings));
				// eSite m('name;val') -> STW m(';name;val')
				const shifted = ["", ...parts];
				findings.autoConverted.push({
					location: ctx.location,
					rule: "memo-format-shift",
					detail: `Prepended editor format arg: m('${arg}') -> m('${joinWbllArgs(shifted)}')`
				});
				out.push(`m('${joinWbllArgs(shifted)}')`);
			} else {
				out.push("m");
			}
			if (needsRequired) idx = applyRequiredAfter(tokens, idx, out, ctx, findings);
			continue;
		}

		if (CHOICE_SYMBOLS.has(name)) {
			out.push(transformChoice(name, arg, ctx, findings));
			if (needsRequired) idx = applyRequiredAfter(tokens, idx, out, ctx, findings);
			continue;
		}

		if (name === "v") {
			if (arg != null) {
				const parts = splitWbllArgs(arg).map((p) => rewritePlaceholders(p, ctx, findings));
				if (parts[0]?.trim().toLowerCase() === "hidden") {
					const kArgs = parts.slice(1);
					findings.autoConverted.push({
						location: ctx.location,
						rule: "v-hidden-to-k",
						detail: `Converted v('hidden;...') -> k('${joinWbllArgs(kArgs)}')`
					});
					out.push(`k('${joinWbllArgs(kArgs)}')`);
					continue;
				}
				if (parts[2] && VBSCRIPT_NOW_RE.test(parts[2].trim())) {
					const rawVal = parts[2].trim();
					parts[2] = "@@stwnow";
					findings.autoConverted.push({
						location: ctx.location,
						rule: "vbscript-now",
						detail: `Converted VBScript "${rawVal}" -> "@@stwnow" in v(...)`
					});
				} else if (parts[2]?.trim().startsWith("=")) {
					findings.manualReview.push({
						location: ctx.location,
						rule: "vbscript-expr",
						detail: `VBScript expression "${parts[2].trim()}" in v(...) requires manual conversion`
					});
				}
				out.push(`v('${joinWbllArgs(parts)}')`);
			} else {
				out.push("v");
			}
			continue;
		}

		if (name === "h") {
			if (arg != null) {
				const parts = splitWbllArgs(arg).map((p) => rewritePlaceholders(p, ctx, findings));
				if (parts[1] && VBSCRIPT_NOW_RE.test(parts[1].trim())) {
					const rawVal = parts[1].trim();
					parts[1] = "@@stwnow";
					findings.autoConverted.push({
						location: ctx.location,
						rule: "vbscript-now",
						detail: `Converted VBScript "${rawVal}" -> "@@stwnow" in h('${parts[0]}')`
					});
				} else if (parts[1]?.trim().startsWith("=")) {
					findings.manualReview.push({
						location: ctx.location,
						rule: "vbscript-expr",
						detail: `VBScript expression "${parts[1].trim()}" in h(...) requires manual conversion`
					});
				}
				out.push(`h('${joinWbllArgs(parts)}')`);
			} else {
				out.push("h");
			}
			continue;
		}

		if (name === "a" || name === "A") {
			if (arg != null) {
				const trimmed = arg.trim();
				if (trimmed.toLowerCase() === "*t") {
					const currentPageId = Number(ctx.pageId);
					const currentPageTarget = ctx.pageIdToPath?.get(currentPageId) ?? ctx.pageIdToUuid?.get(currentPageId) ?? ".";
					out.push(`A('${currentPageTarget}')`);
					findings.autoConverted.push({
						location: ctx.location,
						rule: "anchor-new-tab",
						detail: `Converted a('*t') -> A('${currentPageTarget}')`
					});
				} else {
					const exportTarget = resolveExportCallerTarget(arg, tokens, idx, ctx, findings);
					if (exportTarget) {
						out.push(`${name}('${exportTarget.targetPath}')`);
						while (idx + 1 < tokens.length && tokens[idx + 1].kind === "symbol" && (tokens[idx + 1].name === "p" || tokens[idx + 1].name === "q")) {
							idx++;
							if (idx === exportTarget.dropTokenIndex) continue;
							const chained = tokens[idx];
							const cArg = chained.arg != null ? rewritePlaceholders(chained.arg.replaceAll("\\;", ";"), ctx, findings) : null;
							out.push(cArg != null ? `${chained.name}('${cArg}')` : chained.name);
						}
					} else {
						const target = resolvePageTarget(arg, ctx, findings);
						out.push(`${name}('${target}')`);
					}
				}
			} else {
				out.push(name);
			}
			continue;
		}

		if (name === "o" || name === "O") {
			if (arg != null) {
				const trimmed = arg.trim();
				if (/^\d+$/.test(trimmed)) {
					const cid = Number(trimmed);
					const target = ctx.contentIdToPath?.get(cid) ?? ctx.contentIdToUuid?.get(cid);
					if (target) {
						out.push(`${name}('${target}')`);
					} else {
						findings.manualReview.push({
							location: ctx.location,
							rule: "missing-embed-target",
							detail: `Embedded content ID ${trimmed} not found in eSiteContents`
						});
						out.push(`${name}('${trimmed}')`);
					}
				} else {
					out.push(`${name}('${rewritePlaceholders(arg, ctx, findings)}')`);
				}
			} else {
				out.push(name);
			}
			continue;
		}

		if (name === "q") {
			if (ctx.renderAs !== -103) {
				findings.manualReview.push({
					location: ctx.location,
					rule: "dynamic-q-symbol",
					detail: `eSite q(...) dynamic layout symbol has changed semantics in STW (querystring modifier)`
				});
			}
			out.push(arg != null ? `q('${rewritePlaceholders(arg, ctx, findings)}')` : "q");
			continue;
		}

		if (name === "j") {
			if (arg != null) {
				let js = rewritePlaceholders(arg.replaceAll("\\;", ";"), ctx, findings);
				js = rewriteEsiteClientJs(js, ctx, findings, { inWbllAttr: false });
				js = rewriteDefaultAspPageLinks(js, ctx);
				js = js.replace(/(?<!\\)'(?=\))/g, "\\'");
				out.push(`j('${js}')`);
			} else {
				out.push("j");
			}
			continue;
		}

		if (name === "n") {
			if (arg != null) {
				const parts = splitWbllArgs(arg).map((p) => rewriteDefaultAspPageLinks(rewritePlaceholders(p, ctx, findings), ctx));
				if (parts[0]?.trim() === "1") {
					findings.manualReview.push({
						location: ctx.location,
						rule: "n-index-base",
						detail: `n('1;...') is 1-based in eSite vs 0-based in STW; verify index values`
					});
				}
				out.push(`n('${joinWbllArgs(parts)}')`);
			} else {
				out.push("n");
			}
			continue;
		}

		// Default: t, l, L, f, k, w, u, i, p, x, y, z
		if (arg != null) {
			let cleaned = (name === "t" || name === "l" || name === "L")
				? rewritePlaceholders(arg.replaceAll("\\;", ";"), ctx, findings)
				: joinWbllArgs(splitWbllArgs(arg).map((p) => rewritePlaceholders(p, ctx, findings)));
			if (name === "t") {
				cleaned = rewriteEsiteClientJs(cleaned, ctx, findings, { inWbllAttr: true });
				cleaned = rewriteDefaultAspPageLinks(cleaned, ctx);
			}
			out.push(`${name}('${cleaned}')`);
		} else {
			out.push(name);
		}
		if (needsRequired) idx = applyRequiredAfter(tokens, idx, out, ctx, findings);
	}

	if (pickerValues) {
		out.push(`l('Search')e('search;txt;')b(';stwfilter')t('Search')${pickerValues}`);
	}
	return out.join("");
}

function applyRequiredAfter(tokens, idx, out, ctx, findings) {
	if (idx + 1 < tokens.length && tokens[idx + 1].kind === "symbol" && tokens[idx + 1].name === "\\a") {
		const nextTok = tokens[idx + 1];
		let cleaned = nextTok.arg != null
			? rewritePlaceholders(nextTok.arg.replaceAll("\\;", ";"), ctx, findings)
			: "";
		cleaned = rewritePickerInput(cleaned, ctx, findings);
		out.push(`\\a('${appendRequiredToAttrString(cleaned)}')`);
		return idx + 1;
	}
	out.push("\\a('required')");
	return idx;
}
