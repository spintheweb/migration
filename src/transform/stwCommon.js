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
	search: "c5hu0R0BOZqvwaeyvZ9Q0Mh",
	languages: "c71FTIWQJ1oO1U7tbtJi1Gj",
	breadcrumbs: "c5frCCWxZlrOqrWFI3Mb0wd",
	messageModal: "c8HsLk3VqP0aWm2NyR6DfZ"
};

export const STW_COMMON_ALL_UUIDS = new Set(Object.values(STW_COMMON_UUIDS));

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
	if (/spesitehandleentity|vbscript;handleentity/i.test(layout) || /\bfrom\s+(?:dbo\.)?eSiteEntities\b/i.test(query)) {
		if (/fGroup\s*=\s*0/i.test(query) || /esite;setpwd/i.test(layout)) {
			return {
				targetUuid: STW_COMMON_UUIDS.usersAdminPage,
				kind: "usersAdmin",
				reason: "Legacy eSiteEntities user management -> stwCommon Users page"
			};
		}
	}
	return null;
}
