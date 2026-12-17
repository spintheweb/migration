/**
 * @fileoverview Resolves the sibling or parent Webspinner installation directory
 * so `migration` works both in the monorepo (`../webspinner`) and when
 * installed inside a Webspinner deployment (`<InstallDir>/migration`).
 */
import { existsSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const DEFAULT_MIGRATION_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), "..");

/**
 * Finds the Webspinner root directory containing `stwComponents/stwWBOL.js`.
 *
 * @param {{ env?: Record<string, string | undefined>, migrationRoot?: string }} [options]
 * @returns {string} Absolute path to the Webspinner root directory.
 */
export function resolveWebspinnerDir({ env = process.env, migrationRoot = DEFAULT_MIGRATION_ROOT } = {}) {
	const candidates = [];
	if (env.WEBSPINNER_DIR && env.WEBSPINNER_DIR.trim()) {
		candidates.push(resolve(env.WEBSPINNER_DIR.trim()));
	}
	candidates.push(resolve(migrationRoot, ".."));
	candidates.push(resolve(migrationRoot, "..", "webspinner"));

	for (const candidate of candidates) {
		if (existsSync(join(candidate, "stwComponents", "stwWBOL.js"))) {
			return candidate;
		}
	}
	throw new Error(`Could not locate Webspinner directory. Checked: ${candidates.join(", ")}`);
}

/**
 * Dynamically imports a module relative to the resolved Webspinner directory.
 *
 * @param {string} relPath Module path relative to Webspinner root (e.g. `stwComponents/stwWBOL.js`).
 * @param {{ env?: Record<string, string | undefined>, migrationRoot?: string }} [options]
 * @returns {Promise<any>} Imported module namespace.
 */
export async function importWebspinner(relPath, options = {}) {
	const baseDir = resolveWebspinnerDir(options);
	return import(pathToFileURL(join(baseDir, relPath)).href);
}
