/**
 * @fileoverview Self-validates generated `webbase.wbol`, `users.json`, and `connectors.json`
 * directly against Webspinner's `WBOL` parser and `STWLayout` compiler.
 */
import { importWebspinner } from "./webspinner.js";
import { STW_COMMON_ALL_UUIDS } from "./transform/stwCommon.js";

const { WBOL } = await importWebspinner("stwComponents/stwWBOL.js");
const { STWLayout } = await importWebspinner("stwComponents/stwWBLL.js");

const RAW_SUBTYPES = new Set(["Text", "ClientScript", "Clientside", "Script", "Style", "Shortcut", "Api"]);
const INVALID_XML_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/;

/**
 * Validates generated outputs using Webspinner's parser and WBLL compiler.
 *
 * @param {{ wbolXml: string, users: Array<object>, connectors: Array<object> }} artifacts
 * @returns {{
 *   valid: boolean,
 *   wbolParsed: boolean,
 *   layoutsChecked: number,
 *   layoutsPassed: number,
 *   errors: Array<{ location: string, message: string }>
 * }}
 */
export function validateMigrationOutput({ wbolXml, users, connectors }) {
	const errors = [];
	let wbolParsed = false;
	let layoutsChecked = 0;
	let layoutsPassed = 0;

	if (INVALID_XML_RE.test(wbolXml)) {
		errors.push({ location: "webbase.wbol", message: "Contains invalid XML 1.0 control characters" });
	}

	let parsed;
	try {
		parsed = WBOL(wbolXml);
		wbolParsed = true;
	} catch (err) {
		errors.push({ location: "webbase.wbol", message: `WBOL parse failed: ${err.message}` });
		return { valid: false, wbolParsed, layoutsChecked, layoutsPassed, errors };
	}

	const registeredRoles = new Set(Object.keys(parsed.visibility || {}));
	const allPages = new Set();
	const allContents = new Set();
	const shortcuts = [];
	const pageShortcuts = [];

	const walk = (node, trail = []) => {
		const nodeLabel = `${node.type}:${node.uuid}`;
		if (node.visibility) {
			for (const role of Object.keys(node.visibility)) {
				if (!registeredRoles.has(role)) {
					errors.push({ location: nodeLabel, message: `Unregistered role "${role}" in visibility` });
				}
			}
		}

		if (node.type === "Page") {
			allPages.add(node.uuid);
			if (node.ref) {
				pageShortcuts.push({
					location: nodeLabel,
					ref: node.ref,
					hasChildren: Array.isArray(node.children) && node.children.length > 0
				});
			}
		}
		if (node.type === "Content") {
			allContents.add(node.uuid);
			if (node.subtype === "Shortcut" && node.ref) {
				shortcuts.push({ location: nodeLabel, ref: node.ref });
			}
			if (!RAW_SUBTYPES.has(node.subtype) && node.layout) {
				for (const [lang, wbll] of Object.entries(node.layout)) {
					layoutsChecked++;
					try {
						new STWLayout(wbll);
						layoutsPassed++;
					} catch (err) {
						errors.push({
							location: `${nodeLabel} [${lang}] (${node.name?.[lang] || Object.values(node.name || {})[0] || ""})`,
							message: `STWLayout compile error: ${err.message}`
						});
					}
				}
			}
		}

		// Sibling slug uniqueness
		if (Array.isArray(node.children)) {
			const siblingSlugs = new Set();
			for (const child of node.children) {
				const defaultSlug = child.slug ? Object.values(child.slug)[0] : null;
				if (defaultSlug) {
					if (siblingSlugs.has(defaultSlug)) {
						errors.push({ location: `${nodeLabel} -> ${child.uuid}`, message: `Duplicate sibling slug "${defaultSlug}"` });
					}
					siblingSlugs.add(defaultSlug);
				}
				walk(child, [...trail, node.uuid]);
			}
		}
	};

	walk(parsed);

	if (!allPages.has(parsed.mainpage)) {
		errors.push({ location: "webbase", message: `mainpage "${parsed.mainpage}" not found in pages` });
	}
	for (const sc of shortcuts) {
		if (!allContents.has(sc.ref) && !STW_COMMON_ALL_UUIDS.has(sc.ref)) {
			errors.push({ location: sc.location, message: `Shortcut ref "${sc.ref}" not found` });
		} else if (!/^c/i.test(sc.ref)) {
			errors.push({ location: sc.location, message: `Content shortcut ref "${sc.ref}" must point to a content UUID` });
		}
	}
	for (const ps of pageShortcuts) {
		if (!allPages.has(ps.ref) && !STW_COMMON_ALL_UUIDS.has(ps.ref)) {
			errors.push({ location: ps.location, message: `Page shortcut ref "${ps.ref}" not found` });
		} else if (!/^p/i.test(ps.ref)) {
			errors.push({ location: ps.location, message: `Page shortcut ref "${ps.ref}" must point to a page UUID` });
		}
		if (ps.hasChildren) {
			errors.push({ location: ps.location, message: `Page shortcut ref "${ps.ref}" must not have children` });
		}
	}

	// Validate users.json
	const seenUsers = new Set();
	for (const u of users) {
		if (!u.user) errors.push({ location: "users.json", message: "User record missing 'user' field" });
		if (seenUsers.has(u.user.toLowerCase())) {
			errors.push({ location: `users.json (${u.user})`, message: "Duplicate username" });
		}
		seenUsers.add(u.user.toLowerCase());
		if (u.password && !/^[0-9a-f]{32}:[0-9a-f]{64}$/i.test(u.password)) {
			errors.push({ location: `users.json (${u.user})`, message: "Invalid PBKDF2 password hash format" });
		}
	}

	// Validate connectors.json
	if (!Array.isArray(connectors)) {
		errors.push({ location: "connectors.json", message: "Must be a JSON array" });
	} else {
		for (const c of connectors) {
			if (!c.id || !c.name || !c.connection) {
				errors.push({ location: `connectors.json (${c.id || "?"})`, message: "Connector requires id, name, and connection" });
			}
		}
	}

	return {
		valid: errors.length === 0,
		wbolParsed,
		layoutsChecked,
		layoutsPassed,
		errors
	};
}
