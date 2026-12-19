/**
 * @fileoverview CLI entrypoint for KeyVisions eSite -> Spin the Web migration.
 *
 * Usage:
 *   node src/migrate.js [--portal "\\server\share\portal"] [--connectors ./connectors.json] [--out ./output] [--dry-run] [--no-common] [--keep-webbase]
 */
import { mkdir, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { extractPortalSnapshot } from "./db/extract.js";
import { migrateSecurity } from "./transform/security.js";
import { migrateConnectors } from "./transform/connectors.js";
import { buildWbol } from "./transform/wbol.js";
import { validateMigrationOutput } from "./validate.js";
import { buildMigrationReport, classifyReviewItems } from "./report.js";

export function parseArgs(argv, env = process.env) {
	const opts = {
		portal: env.PORTAL_PATH || "",
		connectors: env.CONNECTORS_PATH || "",
		out: env.OUT_PATH || "./output",
		dryRun: false,
		useCommon: true,
		keepWebbase: false
	};
	for (let i = 0; i < argv.length; i++) {
		const arg = argv[i];
		if (arg === "--portal" && argv[i + 1] !== undefined) opts.portal = argv[++i];
		else if (arg === "--connectors" && argv[i + 1] !== undefined) opts.connectors = argv[++i];
		else if (arg === "--out" && argv[i + 1] !== undefined) opts.out = argv[++i];
		else if (arg === "--dry-run") opts.dryRun = true;
		else if (arg === "--no-common") opts.useCommon = false;
		else if (arg === "--keep-webbase") opts.keepWebbase = true;
		else if (arg === "--help" || arg === "-h") {
			console.log('Usage: node src/migrate.js [--portal "\\\\server\\\\share\\\\portal"] [--connectors ./connectors.json] [--out ./output] [--dry-run] [--no-common] [--keep-webbase]');
			process.exit(0);
		}
	}
	return opts;
}

async function main() {
	try { process.loadEnvFile(); } catch {}
	const opts = parseArgs(process.argv.slice(2));
	const outDir = resolve(opts.out);

	const findings = {
		manualReview: [],
		autoConverted: [],
		stwCommonReplacements: []
	};

	const snapshot = await extractPortalSnapshot({
		portalDir: opts.portal,
		connectorsPath: opts.connectors
	});
	const security = migrateSecurity(snapshot, { pwdCipher: snapshot.globalConfig.pwdCipher }, findings);
	const connectors = migrateConnectors(snapshot, { keepWebbase: opts.keepWebbase }, findings);
	const { xml: wbolXml, stats, elementLines } = buildWbol(snapshot, security, { useCommon: opts.useCommon }, findings);
	const validation = validateMigrationOutput({ wbolXml, users: security.users, connectors });
	const reportMd = buildMigrationReport({ ...stats, portalDir: snapshot.portalDir }, validation, findings, new Date(), { elementLines });

	if (!opts.dryRun) {
		await mkdir(outDir, { recursive: true });
		await Promise.all([
			writeFile(resolve(outDir, "webbase.wbol"), wbolXml, "utf8"),
			writeFile(resolve(outDir, "users.json"), JSON.stringify(security.users, null, 2) + "\n", "utf8"),
			writeFile(resolve(outDir, "connectors.json"), JSON.stringify(connectors, null, 2) + "\n", "utf8"),
			writeFile(resolve(outDir, "migration-report.md"), reportMd, "utf8")
		]);
	}

	const { actionRequired, notices } = classifyReviewItems(findings.manualReview);
	console.log(`Migration ${opts.dryRun ? "(dry-run) " : ""}complete:`);
	console.log(`  Areas: ${stats.areas}, Pages: ${stats.pages}, Contents: ${stats.contents}, Users: ${stats.users}`);
	console.log(`  stwCommon shortcuts: ${stats.stwCommonReplaced}`);
	console.log(`  WBOL parsed: ${validation.wbolParsed}, Layouts compiled: ${validation.layoutsPassed}/${validation.layoutsChecked}`);
	console.log(`  Validation errors: ${validation.errors.length}, Action required: ${actionRequired.length}, Notices: ${notices.length}`);
	if (!validation.valid) {
		for (const err of validation.errors.slice(0, 15)) {
			console.error(`  [ERROR] ${err.location}: ${err.message}`);
		}
		process.exitCode = 1;
	}
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
	await main();
}
