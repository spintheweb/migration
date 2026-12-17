/**
 * @fileoverview Deterministic identifier, slug, and role-ID normalization utilities.
 *
 * Converts SQL Server GUIDs (`fGUID`) into Webspinner 23-character base62 UUIDs
 * (`[wapc]<22 chars>`), generates WBOL-compliant `SlugType` slugs with sibling
 * deduplication, and normalizes eSite group names into `CustomRoleIdType` IDs.
 */
import { createHash } from "node:crypto";

const ALPHABET = "0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ";
const RESERVED_SLUGS = new Set(["wbol", "stw", "stws", "stwc"]);

const BUILTIN_GROUP_ROLES = new Map([
	[-8, "developer"],
	[-7, "developer"],
	[-6, "seo"],
	[-4, "administrator"],
	[-2, "guest"],
	[-1, "user"]
]);

const BUILTIN_GROUP_NAME_ROLES = new Map([
	["administrators", "administrator"],
	["guests", "guest"],
	["users", "user"],
	["developers", "developer"],
	["webmasters", "seo"],
	["translators", "developer"]
]);

/**
 * Normalizes an eSite group name (when its numeric ID is not known, e.g. inside
 * `esite;ismember;Livello 3,Administrators`) into a Spin the Web role ID.
 *
 * @param {string} name Group name.
 * @returns {string} Normalized role ID.
 */
export function normalizeGroupNameToRoleId(name = "") {
	const trimmed = String(name ?? "").trim();
	const builtin = BUILTIN_GROUP_NAME_ROLES.get(trimmed.toLowerCase());
	if (builtin) return builtin;
	return normalizeRoleId(0, trimmed);
}

/**
 * Deterministically converts a GUID string (or SHA-256 fallback) to a 23-char
 * Webspinner base62 UUID (`prefix` + 22 base62 digits).
 *
 * @param {"w"|"a"|"p"|"c"} prefix Element type prefix.
 * @param {string|null|undefined} guid SQL Server `fGUID` value.
 * @param {string|number} fallbackKey Deterministic fallback key when `guid` is absent.
 * @returns {string} 23-character Webspinner UUID.
 */
export function guidToUuid(prefix, guid, fallbackKey) {
	if (typeof prefix !== "string" || !/^[wapc]$/.test(prefix)) {
		throw new TypeError(`Invalid UUID prefix: ${prefix}`);
	}
	const cleaned = String(guid ?? "").replace(/[{}\-\s]/g, "").toLowerCase();
	const hex = /^[0-9a-f]{32}$/.test(cleaned)
		? cleaned
		: createHash("sha256").update(`${prefix}:${fallbackKey}`).digest("hex").slice(0, 32);

	let n = BigInt("0x" + hex);
	let out = "";
	const base = BigInt(ALPHABET.length);
	while (n > 0n) {
		const rem = Number(n % base);
		out = ALPHABET[rem] + out;
		n /= base;
	}
	return prefix + out.padStart(22, "0");
}

/**
 * Normalizes an eSite group entity into a WBOL `RoleIdType` identifier.
 * Built-in negative group IDs map to standard STW roles; custom groups replace
 * whitespace with `_` and strip characters outside `[A-Za-z0-9_-]`.
 *
 * @param {number|string} groupId eSite `fId`.
 * @param {string} name eSite `fName`.
 * @returns {string} Normalized role ID.
 */
export function normalizeRoleId(groupId, name = "") {
	const numericId = Number(groupId);
	if (Number.isFinite(numericId) && BUILTIN_GROUP_ROLES.has(numericId)) {
		return BUILTIN_GROUP_ROLES.get(numericId);
	}
	const normalized = String(name ?? "")
		.normalize("NFD")
		.replace(/[\u0300-\u036f]/g, "")
		.trim()
		.replace(/\s+/g, "_")
		.replace(/[^A-Za-z0-9_-]/g, "");
	if (!normalized) {
		return `r_${Math.abs(numericId || 0)}`;
	}
	return /^[A-Za-z]/.test(normalized) ? normalized : `r_${normalized}`;
}

/**
 * Converts arbitrary localized text (possibly containing HTML/icons) into a
 * WBOL-compliant `SlugType` (`[a-z0-9]+([.-][a-z0-9]+)*`).
 *
 * @param {string|null|undefined} text Source title/name.
 * @param {string} [fallback="item"] Fallback slug if text yields nothing.
 * @returns {string} Normalized slug.
 */
export function toSlug(text, fallback = "item") {
	const stripped = String(text ?? "")
		.replace(/<[^>]*>/g, " ")
		.replace(/&[a-z0-9#]+;/gi, " ")
		.normalize("NFD")
		.replace(/[\u0300-\u036f]/g, "")
		.toLowerCase()
		.replace(/[^a-z0-9]+/g, "-")
		.replace(/^-+|-+$/g, "");
	let slug = stripped || fallback;
	if (RESERVED_SLUGS.has(slug)) {
		slug = `${slug}-page`;
	}
	return slug;
}

/**
 * Ensures a slug is unique within a `Set` of sibling slugs.
 *
 * @param {string} slug Base slug.
 * @param {Set<string>} usedSet Mutable set of already-claimed sibling slugs.
 * @returns {string} Unique slug (added to `usedSet`).
 */
export function dedupeSlug(slug, usedSet) {
	let candidate = slug;
	let index = 2;
	while (usedSet.has(candidate)) {
		candidate = `${slug}-${index++}`;
	}
	usedSet.add(candidate);
	return candidate;
}
