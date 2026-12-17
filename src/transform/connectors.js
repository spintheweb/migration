/**
 * @fileoverview Builds Spin the Web `connectors.json` from `connectors.json`
 * and audits legacy `eSiteDataSources`.
 */

const IGNORED_DATASOURCES = new Set(["esite", "search"]);

/**
 * Generates `connectors.json` entries for the migrated portal.
 *
 * @param {object} snapshot Extracted eSite snapshot.
 * @param {{ keepWebbase?: boolean }} [options] CLI options.
 * @param {{ manualReview: Array, autoConverted: Array }} [findings] Findings collector.
 * @returns {Array<object>} Migrated connector configurations.
 */
export function migrateConnectors(snapshot, options = {}, findings = null) {
	const keepWebbase = Boolean(options.keepWebbase);
	const output = [];
	const configuredIds = new Set();

	for (const conn of snapshot.portalConnectors) {
		const id = String(conn.id ?? "").trim();
		const lower = id.toLowerCase();
		if (!id) continue;
		if (lower === "webbase" && !keepWebbase) {
			findings?.autoConverted.push({
				location: "connectors.json",
				rule: "exclude-webbase-connector",
				detail: "Excluded migration-only 'webbase' connector from output/connectors.json (use --keep-webbase to retain)"
			});
			continue;
		}
		if (IGNORED_DATASOURCES.has(lower)) continue;
		configuredIds.add(lower);
		output.push({ ...conn });
	}

	// Audit eSiteDataSources against connectors.json
	for (const ds of snapshot.dataSources) {
		const name = String(ds.fName ?? "").trim();
		const lower = name.toLowerCase();
		if (!name) continue;
		if (lower === "esite") continue;
		if (lower === "search") {
			findings?.manualReview.push({
				location: `datasource:${name}`,
				rule: "unsupported-search-datasource",
				detail: "Windows Indexing Service (search.collatordso) is not supported in Spin the Web"
			});
			continue;
		}
		if (lower === "webbase" && !keepWebbase) continue;
		if (!configuredIds.has(lower)) {
			findings?.manualReview.push({
				location: `datasource:${name}`,
				rule: "missing-connector-config",
				detail: `eSiteDataSources entry "${name}" has no matching entry in connectors.json`
			});
		}
	}

	return output;
}
