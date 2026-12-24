/**
 * @fileoverview Detects legacy eSite authentication, profile, password-reset, and
 * user-management items and maps them to built-in `stwCommon.wbol` shortcuts.
 */

export const STW_COMMON_UUIDS = {
	logon: "c5NFNrQaPOxr4yZ4Po3oMwV",
	logoff: "c3E8j7GKWTKU1z92E74cWfk",
	passwordRecovery: "c3FBW4GyPw2N8DhxtFncwNT",
	profilePage: "p6Pi26Pas1d6yjlGSUVUi3s",
	changePassword: "c7vfs2nNIc8Vf5mA0E1GJNx",
	usersAdminPage: "p62eCggnWTgLCY38i1hS3Mo",
	usersTable: "c4kGaf3MFGyDasFe6MMYyWy",
	search: "c5hu0R0BOZqvwaeyvZ9Q0Mh",
	languages: "c71FTIWQJ1oO1U7tbtJi1Gj",
	breadcrumbs: "c5frCCWxZlrOqrWFI3Mb0wd",
	messageModal: "c8HsLk3VqP0aWm2NyR6DfZ",
	pickerModal: "c7l3gqALNq91WR27SuDuPp7"
};

export const STW_COMMON_ALL_UUIDS = new Set(Object.values(STW_COMMON_UUIDS));

function isPrimaryLegacyEntityQuery(query) {
	return /\bFROM\s+(?:(?:\[?[A-Za-z0-9_]+\]?\.)*\[?eSite(?:Entities|Relations)\]?)\b/i.test(String(query ?? ""));
}

/**
 * Checks whether an eSite content item maps to a built-in `stwCommon.wbol` widget.
 *
 * @param {object} content `eSiteContents` row.
 * @param {string} rawLayout Raw layout string in default language.
 * @returns {{ targetUuid: string, kind: string, reason: string } | null} Match info or null.
 */
export function matchStwCommonContent(content, rawLayout) {
	const layout = String(rawLayout ?? "");
	const query = String(content.fQuery ?? "");

	if (/esite;logon;;/i.test(layout)) {
		return {
			targetUuid: STW_COMMON_UUIDS.logoff,
			kind: "logoff",
			reason: "Empty-credential esite;logon;; logoff control -> stwCommon Log off"
		};
	}
	if (/esite;logon\b/i.test(layout)) {
		return {
			targetUuid: STW_COMMON_UUIDS.logon,
			kind: "logon",
			reason: "esite;logon form -> stwCommon Log on"
		};
	}
	if (/esite;changepwd\b/i.test(layout)) {
		return {
			targetUuid: STW_COMMON_UUIDS.changePassword,
			kind: "changePassword",
			reason: "esite;changepwd form -> stwCommon Change password"
		};
	}
	if (isPrimaryLegacyEntityQuery(query) || /spesitehandleentity|vbscript;handleentity|esite;setpwd/i.test(layout)) {
		if (/\beSiteEntities\b/i.test(query) && /@@(?:eSiteLoginId|stwloginid)\b/i.test(query)) {
			return {
				targetUuid: STW_COMMON_UUIDS.changePassword,
				kind: "profile",
				reason: "Legacy eSiteEntities self-profile content -> stwCommon Change password"
			};
		}
		return {
			targetUuid: STW_COMMON_UUIDS.usersTable,
			kind: "usersAdmin",
			reason: "Legacy eSiteEntities/eSiteRelations admin -> stwCommon Users table"
		};
	}
	return null;
}

const CHROME_RENDER_AS = new Set([-902, -100, -101, -102, -104]);

/**
 * Checks whether an entire eSite page is a legacy user/group admin or self-profile page
 * that maps cleanly to a `stwCommon` page shortcut (`<page ref="...">`).
 *
 * @param {object} page `eSitePages` row.
 * @param {Array<object>} pageContents Contents belonging to `page`.
 * @param {Map<number, Map<string, string>>} textLookup Localized texts map.
 * @param {string} defaultLang Portal default language.
 * @returns {{ targetUuid: string, kind: string, reason: string } | null} Match info or null.
 */
export function matchStwCommonPage(page, pageContents, textLookup, defaultLang) {
	if (!Array.isArray(pageContents) || pageContents.length === 0) return null;
	let hasLegacyEntityOrAuth = false;
	let allSelfProfile = true;
	let allUsersAdmin = true;
	let functionalCount = 0;

	for (const content of pageContents) {
		const cid = Number(content.fId);
		const renderAs = Number(content.fRenderAs);
		const query = String(content.fQuery ?? "");
		const layout = String(textLookup.get(cid)?.get(defaultLang) ?? "");
		const hasAuthAction = /esite;changepwd|esite;setpwd|spesitehandleentity|vbscript;handleentity/i.test(layout);

		if (!query.trim() && !hasAuthAction) {
			if (CHROME_RENDER_AS.has(renderAs) || /esite;filter\b|esite;find\b|esite;reset\b/i.test(layout)) {
				continue;
			}
			return null;
		}

		functionalCount++;
		const isSelfProfile = /esite;changepwd\b/i.test(layout) ||
			(isPrimaryLegacyEntityQuery(query) && /\beSiteEntities\b/i.test(query) && /@@(?:eSiteLoginId|stwloginid)\b/i.test(query));
		const isUsersAdmin = isPrimaryLegacyEntityQuery(query) ||
			/spesitehandleentity|vbscript;handleentity|esite;setpwd/i.test(layout);

		if (isPrimaryLegacyEntityQuery(query) || /spesitehandleentity|vbscript;handleentity|esite;setpwd/i.test(layout)) {
			hasLegacyEntityOrAuth = true;
		}
		if (!isSelfProfile) allSelfProfile = false;
		if (!isUsersAdmin) allUsersAdmin = false;
	}

	if (functionalCount === 0 || !hasLegacyEntityOrAuth) return null;
	if (allSelfProfile) {
		return {
			targetUuid: STW_COMMON_UUIDS.profilePage,
			kind: "profilePage",
			reason: "Legacy eSiteEntities self-profile page -> stwCommon Profile page"
		};
	}
	if (allUsersAdmin) {
		return {
			targetUuid: STW_COMMON_UUIDS.usersAdminPage,
			kind: "usersAdminPage",
			reason: "Legacy eSiteEntities/eSiteRelations admin page -> stwCommon Users page"
		};
	}
	return null;
}
