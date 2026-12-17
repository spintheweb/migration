/**
 * @fileoverview Migrates eSiteEntities, eSiteRelations, and eSiteAuthorizations
 * into Spin the Web `users.json` records and WBOL `<visibility>` registries/maps.
 */
import { pbkdf2Sync, randomBytes } from "node:crypto";
import { normalizeRoleId } from "./ids.js";

const MANDATORY_ROLES = [
	"root",
	"administrator",
	"guest",
	"user",
	"developer",
	"leaddeveloper",
	"seo",
	"ai_agent"
];

/**
 * Hashes a plaintext password using Spin the Web's PBKDF2-SHA-256 format
 * (`saltHex:hashHex`, 100,000 iterations, 16-byte salt, 32-byte key).
 *
 * @param {string} password Plaintext password.
 * @returns {string} Salted PBKDF2 verifier.
 */
export function hashPassword(password) {
	const salt = randomBytes(16);
	const hash = pbkdf2Sync(String(password), salt, 100_000, 32, "sha256");
	return `${salt.toString("hex")}:${hash.toString("hex")}`;
}

/**
 * Builds role mappings, `users.json` entries, and per-element `<visibility>` maps
 * from the extracted eSite snapshot.
 *
 * @param {object} snapshot Extracted eSite snapshot.
 * @param {{ pwdCipher?: boolean }} [options] Security migration options.
 * @param {{ manualReview: Array, autoConverted: Array }} [findings] Findings collector.
 * @returns {{
 *   groupIdToRole: Map<number, string>,
 *   allRoles: string[],
 *   users: Array<object>,
 *   siteVisibility: Map<string, boolean>,
 *   areaVisibility: Map<number, Map<string, boolean>>,
 *   pageVisibility: Map<number, Map<string, boolean>>,
 *   contentVisibility: Map<number, Map<string, boolean>>
 * }}
 */
export function migrateSecurity(snapshot, options = {}, findings = null) {
	const groupIdToRole = new Map();
	const customRoles = new Set();

	for (const entity of snapshot.entities) {
		if (Number(entity.fGroup) !== 1) continue;
		const roleId = normalizeRoleId(entity.fId, entity.fName);
		groupIdToRole.set(Number(entity.fId), roleId);
		if (!MANDATORY_ROLES.includes(roleId)) {
			customRoles.add(roleId);
		}
		if (String(entity.fName ?? "").includes(" ")) {
			findings?.autoConverted.push({
				location: `group:${entity.fId}`,
				rule: "role-name-normalize",
				detail: `Group "${entity.fName}" -> role "${roleId}"`
			});
		}
	}

	const allRoles = [...MANDATORY_ROLES, ...[...customRoles].sort()];

	// Map userId -> Set<roleId>
	const userRolesMap = new Map();
	for (const rel of snapshot.relations) {
		const parentId = Number(rel.fParentId);
		const childId = Number(rel.fChildId);
		const role = groupIdToRole.get(parentId);
		if (!role) continue;
		if (!userRolesMap.has(childId)) userRolesMap.set(childId, new Set());
		userRolesMap.get(childId).add(role);
	}

	const users = [];
	for (const entity of snapshot.entities) {
		if (Number(entity.fGroup) !== 0) continue;
		const fid = Number(entity.fId);
		if (fid === -3 || String(entity.fName).toLowerCase() === "guest") continue; // Built-in guest

		const roles = [...(userRolesMap.get(fid) ?? [])];
		if (roles.length === 0) roles.push("user");
		if (roles.length > 1 && roles.includes("guest")) {
			roles.splice(roles.indexOf("guest"), 1);
		}

		const rawPwd = entity.fPassword ?? "";
		let password = "";
		if (rawPwd) {
			if (options.pwdCipher) {
				findings?.manualReview.push({
					location: `user:${entity.fName}`,
					rule: "ciphered-password",
					detail: `eSitePwdCipher=True: user "${entity.fName}" password must be reset manually`
				});
			} else {
				password = hashPassword(rawPwd);
			}
		} else {
			findings?.manualReview.push({
				location: `user:${entity.fName}`,
				rule: "empty-password",
				detail: `User "${entity.fName}" has no password in eSiteEntities`
			});
		}

		if (Number(entity.fDisabled)) {
			findings?.manualReview.push({
				location: `user:${entity.fName}`,
				rule: "disabled-user",
				detail: `User "${entity.fName}" is disabled in eSiteEntities (skipped or review)`
			});
			continue;
		}

		const record = {
			id: String(fid),
			user: String(entity.fName),
			name: String(entity.fFullName || entity.fName),
			...(password ? { password } : {}),
			roles: roles.join(","),
			email: String(entity.fEmail || "")
		};
		users.push(record);
	}

	// Authorizations -> per-element visibility maps
	const siteVisibility = new Map();
	const areaVisibility = new Map();
	const pageVisibility = new Map();
	const contentVisibility = new Map();

	const recordVis = (map, targetId, role, visible) => {
		if (!map.has(targetId)) map.set(targetId, new Map());
		const roleMap = map.get(targetId);
		// Logical OR if multiple eSite groups map to the same STW role
		const prev = roleMap.get(role);
		roleMap.set(role, prev === undefined ? visible : (prev || visible));
	};

	for (const auth of snapshot.authorizations) {
		const entityId = Number(auth.fEntityId);
		const role = groupIdToRole.get(entityId);
		if (!role) {
			findings?.manualReview.push({
				location: `auth:${entityId}`,
				rule: "user-level-auth",
				detail: `Authorization for non-group entity ${entityId} cannot be represented directly in role-based <visibility>`
			});
			continue;
		}
		const visible = Number(auth.fVisibility) !== 0;

		if (auth.fContentId != null) {
			recordVis(contentVisibility, Number(auth.fContentId), role, visible);
		} else if (auth.fPageId != null) {
			recordVis(pageVisibility, Number(auth.fPageId), role, visible);
		} else if (auth.fAreaId != null) {
			recordVis(areaVisibility, Number(auth.fAreaId), role, visible);
		} else if (auth.fSiteId != null) {
			const prev = siteVisibility.get(role);
			siteVisibility.set(role, prev === undefined ? visible : (prev || visible));
		}
	}

	// Propagate site-level visibility onto top-level areas (stwWBOL.js only keeps root=true on <webbase>)
	if (siteVisibility.size > 0) {
		for (const area of snapshot.areas) {
			if (area.fParentArea != null) continue;
			const aid = Number(area.fId);
			if (!areaVisibility.has(aid)) areaVisibility.set(aid, new Map());
			const roleMap = areaVisibility.get(aid);
			for (const [role, vis] of siteVisibility) {
				if (!roleMap.has(role)) roleMap.set(role, vis);
			}
		}
	}

	return {
		groupIdToRole,
		allRoles,
		users,
		siteVisibility,
		areaVisibility,
		pageVisibility,
		contentVisibility
	};
}
