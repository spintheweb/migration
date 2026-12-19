/**
 * @fileoverview Extracts the KeyVisions eSite webbase snapshot from MS SQL Server
 * and optional portal ASP configuration files (`default.asp`, `global.asa`).
 */
import { readFile, stat } from "node:fs/promises";
import { join, resolve } from "node:path";
import { importWebspinner } from "../webspinner.js";

/**
 * Normalizes a portal path, preserving Windows UNC paths (`\\server\share\...`
 * or `//server/share/...`) and resolving local/relative paths.
 *
 * @param {string} [input] Raw portal path.
 * @returns {string} Normalized portal path, or `""` when omitted.
 */
export function resolvePortalPath(input) {
	const raw = String(input ?? "").trim();
	if (!raw) return "";
	if (/^(\\\\|\/\/)[^\\/]+[\\/][^\\/]+/.test(raw)) {
		const parts = raw.replace(/^[\\/]+/, "").split(/[\\/]+/).filter(Boolean);
		const server = parts[0];
		const share = parts[1];
		const rest = parts.slice(2);
		return `\\\\${server}\\${share}${rest.length ? `\\${rest.join("\\")}` : ""}`;
	}
	return resolve(raw);
}

async function isReadableFile(filePath) {
	try {
		return (await stat(filePath)).isFile();
	} catch {
		return false;
	}
}

/**
 * Resolves `connectors.json` from an explicit path or the standard search order:
 * `./connectors.json`, `<portalDir>/connectors.json`, `./portal/connectors.json`.
 *
 * @param {{ connectorsPath?: string, portalDir?: string, cwd?: string }} [options]
 * @returns {Promise<string>} Resolved path to `connectors.json`.
 */
export async function resolveConnectorsPath({ connectorsPath = "", portalDir = "", cwd = process.cwd() } = {}) {
	const explicit = resolvePortalPath(connectorsPath);
	if (explicit) {
		if (!(await isReadableFile(explicit))) {
			throw new Error(`Connectors file not found: ${explicit}`);
		}
		return explicit;
	}
	const candidates = [
		resolve(cwd, "connectors.json"),
		...(portalDir ? [join(portalDir, "connectors.json")] : []),
		resolve(cwd, "portal", "connectors.json")
	];
	for (const candidate of candidates) {
		if (await isReadableFile(candidate)) return candidate;
	}
	throw new Error(`No connectors.json found. Checked: ${candidates.join(", ")}`);
}

async function readOptionalText(filePath) {
	try {
		return await readFile(filePath, "utf8");
	} catch {
		return "";
	}
}

/**
 * Parses `default.asp` for `section <id>` calls and surrounding CSS classes.
 *
 * @param {string} aspText Raw `default.asp` content.
 * @returns {Map<number, string>} Map of numeric section ID -> STW section name.
 */
export function parseSectionMapping(aspText) {
	const map = new Map([
		[1, "header"],
		[2, "leftPanel"],
		[3, "main"],
		[4, "rightPanel"],
		[5, "footer"]
	]);
	if (!aspText) return map;
	for (const match of aspText.matchAll(/class="([^"]+)"[^>]*>[^<]*<%[^%]*\.section\s+(\d+)/gi)) {
		const cls = match[1].toLowerCase();
		const id = Number(match[2]);
		if (cls.includes("head")) map.set(id, "header");
		else if (cls.includes("left")) map.set(id, "leftPanel");
		else if (cls.includes("right")) map.set(id, "rightPanel");
		else if (cls.includes("main")) map.set(id, "main");
		else if (cls.includes("foot")) map.set(id, "footer");
	}
	return map;
}

/**
 * Parses `global.asa` for `Application("eSitePwdCipher")` setting.
 *
 * @param {string} asaText Raw `global.asa` content.
 * @returns {{ pwdCipher: boolean }} Extracted flags.
 */
export function parseGlobalAsa(asaText) {
	const match = /Application\("eSitePwdCipher"\)\s*=\s*(True|False)/i.exec(asaText || "");
	return {
		pwdCipher: match ? match[1].toLowerCase() === "true" : false
	};
}

/**
 * Connects to the `webbase` database defined in `connectors.json`
 * and loads all 11 structural `eSite*` tables into memory.
 *
 * @param {string|{ portalDir?: string, connectorsPath?: string, cwd?: string }} [options]
 * @returns {Promise<object>} Extracted `EsiteSnapshot`.
 */
export async function extractPortalSnapshot(options = {}) {
	const opts = typeof options === "string" ? { portalDir: options } : (options ?? {});
	const cwd = opts.cwd || process.cwd();
	const portalDir = resolvePortalPath(opts.portalDir);
	if (portalDir) {
		let info;
		try {
			info = await stat(portalDir);
		} catch (err) {
			throw new Error(`Portal directory is unreachable: ${portalDir} (${err.message})`);
		}
		if (!info.isDirectory()) {
			throw new Error(`Portal path is not a directory: ${portalDir}`);
		}
	}
	const connectorsPath = await resolveConnectorsPath({
		connectorsPath: opts.connectorsPath || "",
		portalDir,
		cwd
	});
	const portalConnectors = JSON.parse(await readFile(connectorsPath, "utf8"));
	const webbaseConfig = portalConnectors.find((c) => c.id === "webbase");
	if (!webbaseConfig) {
		throw new Error(`No "webbase" connector found in ${connectorsPath}`);
	}

	const { STWConnectors } = await importWebspinner("stwComponents/stwConnectors.js");
	const resolved = STWConnectors.resolveConfiguration(webbaseConfig);
	const connection = await STWConnectors.connectDatabase(resolved);

	const query = async (sql) => {
		const result = await connection.client.request().query(sql);
		return result.recordset ?? [];
	};

	try {
		const [
			sites,
			areas,
			pages,
			contents,
			texts,
			links,
			dataSources,
			entities,
			relations,
			authorizations,
			imageMaps
		] = await Promise.all([
			query("SELECT * FROM eSiteSites ORDER BY fId"),
			query("SELECT * FROM eSiteAreas ORDER BY fSequence, fId"),
			query("SELECT * FROM eSitePages ORDER BY fId"),
			query("SELECT * FROM eSiteContents ORDER BY fPageId, fSection, fSequence, fId"),
			query("SELECT fLanguage, fId, fText, fModified FROM eSiteTexts"),
			query("SELECT * FROM eSiteLinks ORDER BY fFromContent, fSequence"),
			query("SELECT * FROM eSiteDataSources ORDER BY fId"),
			query("SELECT * FROM eSiteEntities ORDER BY fId"),
			query("SELECT * FROM eSiteRelations"),
			query("SELECT * FROM eSiteAuthorizations"),
			query("SELECT * FROM eSiteImageMaps")
		]);

		const [defaultAsp, globalAsa] = portalDir
			? await Promise.all([
				readOptionalText(join(portalDir, "default.asp")),
				readOptionalText(join(portalDir, "global.asa"))
			])
			: ["", ""];

		return {
			portalDir,
			connectorsPath,
			portalConnectors,
			sectionMap: parseSectionMapping(defaultAsp),
			globalConfig: parseGlobalAsa(globalAsa),
			sites,
			areas,
			pages,
			contents,
			texts,
			links,
			dataSources,
			entities,
			relations,
			authorizations,
			imageMaps
		};
	} finally {
		await connection.client.close();
	}
}
