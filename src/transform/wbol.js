/**
 * @fileoverview Assembles the WBOL 1.1 XML document from an eSite snapshot,
 * security mappings, and WBLL/WBPL transforms.
 */
import { dedupeSlug, guidToUuid, toSlug } from "./ids.js";
import { sanitizeXmlText, transformQuery } from "./wbpl.js";
import { pickerResponseFields, rewriteDefaultAspPageLinks, rewriteEsiteClientJs, transformWbll } from "./wbll.js";
import { matchStwCommonContent, matchStwCommonPage, STW_COMMON_UUIDS } from "./stwCommon.js";

const RENDER_AS_TYPE_MAP = new Map([
	[-100, "text"],
	[-101, "menus"],
	[-102, "menus"],
	[-103, "form"], // Pure WBLL IndexedLinks fallback
	[-104, "breadcrumbs"],
	[-105, "tabs"],
	[-200, "list"],
	[-300, "table"],
	[-301, "pivot"],
	[-400, "tree"],
	[-500, "form"],
	[-600, "chart"],
	[-601, "imagemap"],
	[-700, "shortcut"],
	[-800, "calendar"],
	[-900, "api"],
	[-901, "serverside"],
	[-902, "resource"]
]);

const RAW_LAYOUT_TYPES = new Set(["text", "resource", "shortcut", "api"]);

function inferResourceExtension(content, rawLayout, template) {
	const layout = String(rawLayout ?? "").trim();
	const query = String(content.fQuery ?? "");
	if (/@@json\b/i.test(layout) || /^[\[{][\s\S]*[\]}]$/.test(layout) || /\bfor\s+json\b/i.test(query) || /\bspstw\b/i.test(query)) {
		return ".json";
	}
	if (/\bfor\s+xml\b/i.test(query) || /^<\?xml\b/i.test(layout)) {
		return ".xml";
	}
	return template === "export.asp" ? ".csv" : ".txt";
}

function escapeXmlAttr(value) {
	return sanitizeXmlText(value).text
		.replaceAll("&", "&amp;")
		.replaceAll('"', "&quot;")
		.replaceAll("<", "&lt;")
		.replaceAll(">", "&gt;");
}

function escapeXmlText(value) {
	return sanitizeXmlText(value).text
		.replaceAll("&", "&amp;")
		.replaceAll("<", "&lt;")
		.replaceAll(">", "&gt;");
}

export function buildPortalUrl(site) {
	const rawUrl = String(site?.fURL ?? "").trim();
	if (!rawUrl) return "";
	if (/^[a-z][a-z0-9+.-]*:\/\//i.test(rawUrl)) return rawUrl.replace(/\/+$/, "");
	const cleanedPath = rawUrl.replace(/^\/+/, "").replace(/\/+$/, "");
	if (!cleanedPath) return "";
	const rawProtocol = String(site?.fProtocol || "https://").trim() || "https://";
	const protocol = rawProtocol.endsWith("://") ? rawProtocol : `${rawProtocol.replace(/:?\/*$/, "")}://`;
	return `${protocol}${cleanedPath}`;
}

export function formatSequence(value) {
	if (value == null || value === "") return null;
	const num = Number(value);
	if (!Number.isFinite(num)) return null;
	const rounded = Math.round(num * 100) / 100;
	return String(Object.is(rounded, -0) ? 0 : rounded);
}

function cdataOrText(value) {
	const cleaned = sanitizeXmlText(value).text;
	if (!cleaned) return "";
	if ((cleaned.includes("<") || cleaned.includes("&") || cleaned.includes("\n")) && !cleaned.includes("]]>")) {
		return `<![CDATA[${cleaned}]]>`;
	}
	return escapeXmlText(cleaned);
}

function pageLinkLevel(seq) {
	const s = Number(seq) >>> 0;
	if ((s & 0x3F) !== 0) return 5;
	if ((s & 0xFC0) !== 0) return 4;
	if ((s & 0x3F000) !== 0) return 3;
	if ((s & 0xFC0000) !== 0) return 2;
	return 1;
}

function buildTextLookup(texts) {
	// Map<fId, Map<lang, fText>>
	const map = new Map();
	for (const row of texts) {
		const id = Number(row.fId);
		const lang = String(row.fLanguage ?? "").trim();
		if (!lang) continue;
		if (!map.has(id)) map.set(id, new Map());
		map.get(id).set(lang, row.fText ?? "");
	}
	return map;
}

function getLocalizedValues(textLookup, textId, defaultLang, portalLangs) {
	const entry = textId != null ? textLookup.get(Number(textId)) : null;
	if (!entry) return new Map();
	const out = new Map();
	for (const lang of portalLangs) {
		if (entry.has(lang)) out.set(lang, sanitizeXmlText(entry.get(lang)).text);
	}
	if (out.size === 0 && entry.has(defaultLang)) {
		out.set(defaultLang, sanitizeXmlText(entry.get(defaultLang)).text);
	}
	return out;
}

function renderVisibilityXml(roleMap, indent) {
	if (!roleMap || roleMap.size === 0) return "";
	const roles = [...roleMap.entries()]
		.sort(([a], [b]) => a.localeCompare(b))
		.map(([id, vis]) => `${indent}\t<role id="${escapeXmlAttr(id)}" visibility="${vis ? "true" : "false"}"/>`)
		.join("\n");
	return `${indent}<visibility>\n${roles}\n${indent}</visibility>\n`;
}

function renderNameXml(nameMap, slugMap, indent) {
	const entries = [...nameMap.entries()].map(([lang, text]) => {
		const slugAttr = slugMap ? ` slug="${escapeXmlAttr(slugMap.get(lang) || "item")}"` : "";
		return `<text xml:lang="${escapeXmlAttr(lang)}"${slugAttr}>${cdataOrText(text)}</text>`;
	});
	return `${indent}<name>${entries.join("")}</name>\n`;
}

function renderOptionsXml(options, indent) {
	if (!options || options.length === 0) return "";
	const lines = [`${indent}<options>`];
	for (const opt of options) {
		const attrs = [];
		if (opt.ref) attrs.push(`ref="${escapeXmlAttr(opt.ref)}"`);
		if (opt.parameters) attrs.push(`parameters="${escapeXmlAttr(opt.parameters)}"`);
		const attrStr = attrs.length ? " " + attrs.join(" ") : "";
		const hasInner = (opt.texts && opt.texts.size > 0) || (opt.options && opt.options.length > 0);
		if (!hasInner) {
			lines.push(`${indent}\t<option${attrStr}/>`);
		} else {
			lines.push(`${indent}\t<option${attrStr}>`);
			if (opt.texts) {
				for (const [lang, txt] of opt.texts) {
					lines.push(`${indent}\t\t<text xml:lang="${escapeXmlAttr(lang)}">${cdataOrText(txt)}</text>`);
				}
			}
			if (opt.options && opt.options.length > 0) {
				lines.push(renderOptionsXml(opt.options, `${indent}\t\t`).trimEnd());
			}
			lines.push(`${indent}\t</option>`);
		}
	}
	lines.push(`${indent}</options>\n`);
	return lines.join("\n");
}

/**
 * Generates the full WBOL 1.1 XML string and migration statistics from an eSite snapshot.
 *
 * @param {object} snapshot Extracted eSite snapshot.
 * @param {object} security Security migration result from `migrateSecurity`.
 * @param {{ useCommon?: boolean }} [options] CLI options.
 * @param {{ manualReview: Array, autoConverted: Array, stwCommonReplacements: Array }} findings Findings collector.
 * @returns {{ xml: string, stats: object }} Generated WBOL XML and stats.
 */
export function buildWbol(snapshot, security, options = {}, findings) {
	const useCommon = options.useCommon !== false;
	const site = snapshot.sites[0];
	if (!site) throw new Error("eSiteSites table is empty");

	const defaultLang = String(site.fLanguage || "en").trim() || "en";
	const textLookup = buildTextLookup(snapshot.texts);

	// Detect all content languages present in eSiteTexts
	const langSet = new Set([defaultLang]);
	for (const row of snapshot.texts) {
		const lang = String(row.fLanguage ?? "").trim();
		if (lang && /^[a-z]{2}(-[a-z0-9]+)?$/i.test(lang)) langSet.add(lang);
	}
	const portalLangs = [defaultLang, ...[...langSet].filter((l) => l !== defaultLang).sort()];

	// Map IDs -> deterministic UUIDs
	const siteUuid = guidToUuid("w", site.fGUID, `site:${site.fId}`);
	const areaIdToUuid = new Map();
	const pageIdToUuid = new Map();
	const contentIdToUuid = new Map();

	for (const area of snapshot.areas) {
		areaIdToUuid.set(Number(area.fId), guidToUuid("a", area.fGUID, `area:${area.fId}`));
	}
	for (const page of snapshot.pages) {
		pageIdToUuid.set(Number(page.fId), guidToUuid("p", page.fGUID, `page:${page.fId}`));
	}
	for (const content of snapshot.contents) {
		contentIdToUuid.set(Number(content.fId), guidToUuid("c", content.fGUID, `content:${content.fId}`));
	}

	const pickerTargets = new Map();
	if (useCommon) {
		for (const content of snapshot.contents) {
			if (Number(content.fRenderAs) !== -300) continue;
			const id = Number(content.fId);
			const layouts = textLookup.get(id);
			if (!layouts) continue;
			const responses = new Map();
			for (const lang of portalLangs) {
				if (!layouts.has(lang)) continue;
				const response = pickerResponseFields(sanitizeXmlText(layouts.get(lang)).text);
				if (!response) {
					responses.clear();
					break;
				}
				responses.set(lang, response);
			}
			const first = responses.values().next().value;
			if (first && [...responses.values()].every(item =>
				JSON.stringify(item.fields) === JSON.stringify(first.fields))) {
				pickerTargets.set(id, { uuid: contentIdToUuid.get(id), fields: first.fields, responses });
			}
		}
	}

	const dataSourceMap = new Map(snapshot.dataSources.map((ds) => [Number(ds.fId), String(ds.fName ?? "").trim()]));

	// Index links by fFromContent & identify all contents referenced by Tabs (-105)
	const linksByContent = new Map();
	for (const link of snapshot.links) {
		const fromId = Number(link.fFromContent);
		if (!linksByContent.has(fromId)) linksByContent.set(fromId, []);
		linksByContent.get(fromId).push(link);
	}
	const tabPanelContentIds = new Set();
	for (const content of snapshot.contents) {
		if (Number(content.fRenderAs) === -105) {
			for (const link of linksByContent.get(Number(content.fId)) ?? []) {
				tabPanelContentIds.add(Number(link.fToPage));
			}
		}
	}

	// Group areas, pages, and contents
	const areasByParent = new Map();
	for (const area of snapshot.areas) {
		const parentKey = area.fParentArea == null ? "root" : Number(area.fParentArea);
		if (!areasByParent.has(parentKey)) areasByParent.set(parentKey, []);
		areasByParent.get(parentKey).push(area);
	}
	const pagesByArea = new Map();
	for (const page of snapshot.pages) {
		const areaId = Number(page.fAreaId);
		if (!pagesByArea.has(areaId)) pagesByArea.set(areaId, []);
		pagesByArea.get(areaId).push(page);
	}
	const contentsByPage = new Map();
	for (const content of snapshot.contents) {
		const pageId = Number(content.fPageId);
		if (!contentsByPage.has(pageId)) contentsByPage.set(pageId, []);
		contentsByPage.get(pageId).push(content);
	}

	// Pass 1: Precompute deduplicated localized slugs and full slash paths
	const pageTemplateById = new Map(
		snapshot.pages.map((p) => [Number(p.fId), String(p.fTemplate ?? "").trim().toLowerCase()])
	);
	const exportContentMeta = new Map();
	const exportPageTargets = new Map();
	const areaMeta = new Map();
	const pageMeta = new Map();
	const contentMeta = new Map();

	const buildLocalizedSlugs = (names, fallbackPrefix, usedByLang, ext = "") => {
		const slugs = new Map();
		for (const lang of portalLangs) {
			if (!names.has(lang)) continue;
			let used = usedByLang.get(lang);
			if (!used) {
				used = new Set();
				usedByLang.set(lang, used);
			}
			let baseSlug = toSlug(names.get(lang), fallbackPrefix);
			if (ext && !baseSlug.endsWith(ext)) baseSlug = `${baseSlug}${ext}`;
			slugs.set(lang, dedupeSlug(baseSlug, used));
		}
		return slugs;
	};

	const walkAreaTree = (area, parentPaths, usedByLang) => {
		const aid = Number(area.fId);
		const names = getLocalizedValues(textLookup, area.fName, defaultLang, portalLangs);
		if (names.size === 0) names.set(defaultLang, `Area ${aid}`);
		const slugs = buildLocalizedSlugs(names, `area-${aid}`, usedByLang);
		const paths = new Map();
		for (const lang of portalLangs) {
			const parentPath = parentPaths.get(lang) ?? parentPaths.get(defaultLang) ?? "";
			const slug = slugs.get(lang) ?? slugs.get(defaultLang);
			if (slug) paths.set(lang, `${parentPath}/${slug}`);
		}
		areaMeta.set(aid, { names, slugs, paths });

		const childUsedByLang = new Map();
		for (const subArea of areasByParent.get(aid) ?? []) {
			walkAreaTree(subArea, paths, childUsedByLang);
		}
		for (const page of pagesByArea.get(aid) ?? []) {
			const pid = Number(page.fId);
			const pNames = getLocalizedValues(textLookup, page.fTitle, defaultLang, portalLangs);
			if (pNames.size === 0) pNames.set(defaultLang, `Page ${pid}`);
			const pSlugs = buildLocalizedSlugs(pNames, `page-${pid}`, childUsedByLang);
			const pPaths = new Map();
			for (const lang of portalLangs) {
				const areaPath = paths.get(lang) ?? paths.get(defaultLang) ?? "";
				const slug = pSlugs.get(lang) ?? pSlugs.get(defaultLang);
				if (slug) pPaths.set(lang, `${areaPath}/${slug}`);
			}
			pageMeta.set(pid, { names: pNames, slugs: pSlugs, paths: pPaths });

			const contentUsedByLang = new Map();
			const pageTpl = pageTemplateById.get(pid) || "";
			for (const content of contentsByPage.get(pid) ?? []) {
				const cid = Number(content.fId);
				const renderAs = Number(content.fRenderAs);
				let ext = "";
				if ((pageTpl === "export.asp" || pageTpl === "none.asp") && (renderAs === -900 || renderAs === -100)) {
					const defaultLayoutRaw = textLookup.get(cid)?.get(defaultLang) ?? "";
					ext = inferResourceExtension(content, defaultLayoutRaw, pageTpl);
					exportContentMeta.set(cid, { template: pageTpl, ext });
					let targetInfo = exportPageTargets.get(pid);
					if (!targetInfo) {
						targetInfo = { defaultContentId: cid, bySection: new Map() };
						exportPageTargets.set(pid, targetInfo);
					}
					const secNum = Number(content.fSection);
					targetInfo.bySection.set(secNum, cid);
					if (secNum === 1000) targetInfo.defaultContentId = cid;
				}
				const rawName = String(content.fDescription || `content-${cid}`);
				const cNames = new Map([[defaultLang, rawName]]);
				const cSlugs = buildLocalizedSlugs(cNames, `content-${cid}`, contentUsedByLang, ext);
				const cPaths = new Map();
				for (const lang of portalLangs) {
					const pagePath = pPaths.get(lang) ?? pPaths.get(defaultLang) ?? "";
					const slug = cSlugs.get(lang) ?? cSlugs.get(defaultLang);
					if (slug) cPaths.set(lang, `${pagePath}/${slug}`);
				}
				contentMeta.set(cid, { names: cNames, slugs: cSlugs, paths: cPaths });
			}
		}
	};

	const rootUsedByLang = new Map();
	for (const area of areasByParent.get("root") ?? []) {
		walkAreaTree(area, new Map(), rootUsedByLang);
	}

	const getPathMapsForLang = (lang) => {
		const pageIdToPath = new Map();
		for (const [pid, meta] of pageMeta) {
			const p = meta.paths.get(lang) ?? meta.paths.get(defaultLang);
			if (p) pageIdToPath.set(pid, p);
		}
		const contentIdToPath = new Map();
		for (const [cid, meta] of contentMeta) {
			const p = meta.paths.get(lang) ?? meta.paths.get(defaultLang);
			if (p) contentIdToPath.set(cid, p);
		}
		return { pageIdToPath, contentIdToPath };
	};

	// Detect all content IDs targeted by static eSitePopup(...*r=<id>...) calls or external o(<id>) / shortcut fIdRef
	const popupTargetContentIds = new Set();
	for (const row of snapshot.texts) {
		const txt = String(row.fText ?? "");
		const re = /\beSitePopup\s*\(\s*['"][^'"]*\*r=(\d+)/gi;
		let m;
		while ((m = re.exec(txt)) !== null) {
			popupTargetContentIds.add(Number(m[1]));
		}
	}
	const externallyReferencedContentIds = new Set();
	for (const c of snapshot.contents) {
		if (Number(c.fRenderAs) === -700 && c.fIdRef != null) {
			externallyReferencedContentIds.add(Number(c.fIdRef));
		}
		const cTexts = textLookup.get(Number(c.fId));
		if (!cTexts) continue;
		for (const txt of cTexts.values()) {
			for (const m of String(txt).matchAll(/\bo\s*\(\s*['"](\d+)['"]\s*\)/gi)) {
				externallyReferencedContentIds.add(Number(m[1]));
			}
			for (const m of String(txt).matchAll(/\*r=(\d+)/gi)) {
				externallyReferencedContentIds.add(Number(m[1]));
			}
			for (const m of String(txt).matchAll(/\bdata-list\s*=\s*(["'])(\d+)\1/gi)) {
				externallyReferencedContentIds.add(Number(m[2]));
			}
		}
	}

	const stats = {
		portalUrl: buildPortalUrl(site),
		areas: snapshot.areas.length,
		pages: snapshot.pages.length,
		contents: snapshot.contents.length,
		users: security.users.length,
		stwCommonReplaced: 0
	};

	const renderContentXml = (content, indent) => {
		const cid = Number(content.fId);
		const uuid = contentIdToUuid.get(cid);
		const renderAs = Number(content.fRenderAs);
		const exportMeta = exportContentMeta.get(cid);
		const hasQuery = Boolean(String(content.fQuery ?? "").trim());
		const type = exportMeta
			? "text"
			: (renderAs === -100 && !hasQuery ? "resource" : (RENDER_AS_TYPE_MAP.get(renderAs) ?? "text"));
		const location = `content:${cid} (${content.fDescription})`;

		const cMeta = contentMeta.get(cid);
		const nameMap = cMeta.names;
		const slugMap = cMeta.slugs;

		// Section mapping: 1..5 (and any positive section in sectionMap) -> header/leftPanel/main/rightPanel/footer;
		// <= 0 (0 or negative) -> unsectioned (or modal if targeted by eSitePopup); export/none -> omitted; unknown > 0 -> omitted + notice
		const secNum = Number(content.fSection);
		let sectionAttr = "";
		if (exportMeta) {
			sectionAttr = "";
		} else if (secNum > 0 && snapshot.sectionMap.has(secNum)) {
			sectionAttr = ` section="${escapeXmlAttr(snapshot.sectionMap.get(secNum))}"`;
		} else if ((secNum <= 0 || Number.isNaN(secNum)) && popupTargetContentIds.has(cid)) {
			sectionAttr = ` section="modal"`;
			findings.autoConverted.push({
				location,
				rule: "popup-target-modal",
				detail: `Set section="modal" on eSitePopup target content ${cid}`
			});
		} else if (secNum > 0) {
			findings.manualReview.push({
				location,
				rule: "custom-section-omitted",
				detail: `Non-standard fSection=${secNum}; omitted section attribute`
			});
		}

		const seqStr = formatSequence(content.fSequence);
		const seqAttr = seqStr != null ? ` sequence="${seqStr}"` : "";
		const cssClass = String(content.fCSSClass ?? "").trim();
		const classAttr = cssClass ? ` class="${escapeXmlAttr(cssClass)}"` : "";

		// Check stwCommon replacement
		const defaultLayoutRaw = textLookup.get(cid)?.get(defaultLang) ?? "";
		if (useCommon) {
			const commonMatch = matchStwCommonContent(content, defaultLayoutRaw);
			if (commonMatch) {
				stats.stwCommonReplaced++;
				findings.stwCommonReplacements.push({
					location,
					kind: commonMatch.kind,
					targetUuid: commonMatch.targetUuid,
					reason: commonMatch.reason
				});
				let xml = `${indent}<content uuid="${uuid}" origin="${siteUuid}" type="shortcut" ref="${commonMatch.targetUuid}"${sectionAttr}${seqAttr}${classAttr}>\n`;
				xml += renderNameXml(nameMap, slugMap, `${indent}\t`);
				xml += renderVisibilityXml(security.contentVisibility.get(cid), `${indent}\t`);
				xml += `${indent}</content>\n`;
				return xml;
			}
		}

		// Shortcut (-700)
		let refAttr = "";
		if (renderAs === -700) {
			const refUuid = content.fIdRef != null ? contentIdToUuid.get(Number(content.fIdRef)) : null;
			if (refUuid) {
				refAttr = ` ref="${refUuid}"`;
			} else {
				findings.manualReview.push({
					location,
					rule: "missing-shortcut-ref",
					detail: `Shortcut content ${cid} references missing fIdRef=${content.fIdRef}`
				});
			}
		}

		// Connector & Query
		const rawDs = content.fDataSource != null ? (dataSourceMap.get(Number(content.fDataSource)) || "") : "";
		let connectorName = rawDs;
		if (rawDs.toLowerCase() === "esite") connectorName = "";
		const rawQuery = String(content.fQuery ?? "").trim();
		const transformedQuery = rawQuery
			? transformQuery(rawQuery, { location, groupIdToRole: security.groupIdToRole }, findings)
			: "";
		if (transformedQuery && /\beSite(?:Popup|Refresh)\s*\(/i.test(transformedQuery)) {
			findings.manualReview.push({
				location,
				rule: "sql-esite-js",
				detail: "SQL query emits legacy eSitePopup/eSiteRefresh call; review and convert to stwWS.send(JSON.stringify({ method: \"PATCH\", resource: \"<uuid>\", ... }))"
			});
		}

		if (renderAs === -901) {
			findings.manualReview.push({
				location,
				rule: "server-code",
				detail: "eSite ServerCode (-901) contains VBScript; convert to Node connector"
			});
		}

		// Layouts
		const isRaw = RAW_LAYOUT_TYPES.has(type);
		const layoutEntries = new Map();
		const textEntry = textLookup.get(cid);
		if (renderAs === -103) {
			const { pageIdToPath, contentIdToPath } = getPathMapsForLang(defaultLang);
			layoutEntries.set(defaultLang, transformWbll("", {
				location,
				renderAs,
				pageId: content.fPageId,
				pageIdToPath,
				contentIdToPath,
				pageIdToUuid,
				contentIdToUuid
			}, findings));
		} else if (textEntry) {
			for (const lang of portalLangs) {
				if (!textEntry.has(lang)) continue;
				const rawL = textEntry.get(lang);
				const { pageIdToPath, contentIdToPath } = getPathMapsForLang(lang);
				const langCtx = {
					location: `${location} [${lang}]`,
					renderAs,
					pageId: content.fPageId,
					connector: connectorName,
					query: transformedQuery,
					pageIdToPath,
					contentIdToPath,
					pageIdToUuid,
					contentIdToUuid,
					pickerTargets,
					pickerResponse: pickerTargets.get(cid)?.responses.get(lang),
					exportPageTargets,
					groupIdToRole: security.groupIdToRole,
					isTabPanel: tabPanelContentIds.has(cid)
				};
				if (isRaw) {
					const { text: sanitized, strippedCount } = sanitizeXmlText(rawL);
					if (strippedCount > 0) {
						findings.autoConverted.push({
							location: langCtx.location,
							rule: "xml-control-chars",
							detail: `Stripped ${strippedCount} invalid XML 1.0 control character(s)`
						});
					}
					let outRaw = sanitized;
					if (type === "clientside" || type === "text") {
						outRaw = rewriteEsiteClientJs(outRaw, langCtx, findings, { inWbllAttr: false });
						outRaw = rewriteDefaultAspPageLinks(outRaw, langCtx);
					}
					layoutEntries.set(lang, outRaw);
				} else {
					layoutEntries.set(lang, transformWbll(rawL, langCtx, findings));
				}
			}
		}

		if (exportMeta) {
			if (exportMeta.template === "export.asp") {
				const directive = `\\s('disposition="attachment" filename="{{@filename}${exportMeta.ext}}"')`;
				if (layoutEntries.size === 0) {
					layoutEntries.set(defaultLang, directive);
				} else {
					for (const [lang, txt] of layoutEntries) {
						layoutEntries.set(lang, txt ? `${directive}\n${txt}` : directive);
					}
				}
			}
			findings.autoConverted.push({
				location,
				rule: "export-text-resource",
				detail: `Migrated ${exportMeta.template} content ${cid} -> type="text" resource (${slugMap.get(defaultLang)})`
			});
		}

		// Options for PageLinks (-102) and Tabs (-105)
		let options = [];
		const contentLinks = linksByContent.get(cid) ?? [];
		if (renderAs === -102 && contentLinks.length > 0) {
			const rootList = [];
			const stack = [{ level: 0, list: rootList }];
			for (const link of contentLinks) {
				const level = pageLinkLevel(link.fSequence);
				const targetUuid = pageIdToUuid.get(Number(link.fToPage));
				if (!targetUuid) continue;
				const optTexts = getLocalizedValues(textLookup, link.fLinkTitle, defaultLang, portalLangs);
				const node = {
					ref: targetUuid,
					parameters: link.fParameters ? sanitizeXmlText(link.fParameters).text : "",
					texts: optTexts,
					options: []
				};
				while (stack.length > 1 && stack.at(-1).level >= level) {
					stack.pop();
				}
				stack.at(-1).list.push(node);
				stack.push({ level, list: node.options });
			}
			options = rootList;
		} else if (renderAs === -105 && contentLinks.length > 0) {
			for (const link of contentLinks) {
				const targetId = Number(link.fToPage);
				const targetUuid = contentIdToUuid.get(targetId) || pageIdToUuid.get(targetId);
				if (!targetUuid) continue;
				options.push({
					ref: targetUuid,
					parameters: link.fParameters ? sanitizeXmlText(link.fParameters).text : "",
					texts: getLocalizedValues(textLookup, link.fLinkTitle, defaultLang, portalLangs),
					options: []
				});
			}
		}

		let xml = `${indent}<content uuid="${uuid}" origin="${siteUuid}" type="${type}"${refAttr}${sectionAttr}${seqAttr}${classAttr}>\n`;
		xml += renderNameXml(nameMap, slugMap, `${indent}\t`);
		if (transformedQuery) {
			const connAttr = connectorName ? ` connector="${escapeXmlAttr(connectorName)}"` : "";
			const paramAttr = content.fParameters ? ` parameters="${escapeXmlAttr(content.fParameters)}"` : "";
			xml += `${indent}\t<query${connAttr}${paramAttr}>${cdataOrText(transformedQuery)}</query>\n`;
		}
		if (layoutEntries.size > 0) {
			xml += `${indent}\t<layout>`;
			for (const [lang, txt] of layoutEntries) {
				xml += `<text xml:lang="${escapeXmlAttr(lang)}">${cdataOrText(txt)}</text>`;
			}
			xml += `</layout>\n`;
		}
		xml += renderOptionsXml(options, `${indent}\t`);
		xml += renderVisibilityXml(security.contentVisibility.get(cid), `${indent}\t`);
		xml += `${indent}</content>\n`;
		return xml;
	};

	const renderPageXml = (page, indent) => {
		const pid = Number(page.fId);
		const uuid = pageIdToUuid.get(pid);
		const { names, slugs } = pageMeta.get(pid);

		const tpl = String(page.fTemplate ?? "").trim();
		if (tpl && tpl.toLowerCase() !== "default.asp") {
			if (exportPageTargets.has(pid)) {
				findings.autoConverted.push({
					location: `page:${pid}`,
					rule: "export-template-migrated",
					detail: `Migrated ${tpl} page ${pid} contents to direct text resources`
				});
			} else {
				findings.manualReview.push({
					location: `page:${pid}`,
					rule: "non-default-template",
					detail: `Page ${pid} uses template "${tpl}" (STW defaults to index.html)`
				});
			}
		}

		const pageContents = contentsByPage.get(pid) ?? [];
		if (useCommon && !exportPageTargets.has(pid)) {
			const hasExternalRef = pageContents.some((c) => externallyReferencedContentIds.has(Number(c.fId)));
			const pageCommonMatch = !hasExternalRef
				? matchStwCommonPage(page, pageContents, textLookup, defaultLang)
				: null;
			if (pageCommonMatch) {
				stats.stwCommonReplaced++;
				findings.stwCommonReplacements.push({
					location: `page:${pid} (${names.get(defaultLang) ?? ""})`,
					kind: pageCommonMatch.kind,
					targetUuid: pageCommonMatch.targetUuid,
					reason: pageCommonMatch.reason
				});
				let xml = `${indent}<page uuid="${uuid}" origin="${siteUuid}" ref="${pageCommonMatch.targetUuid}">\n`;
				xml += renderNameXml(names, slugs, `${indent}\t`);
				xml += renderVisibilityXml(security.pageVisibility.get(pid), `${indent}\t`);
				xml += `${indent}</page>\n`;
				return xml;
			}
		}

		let xml = `${indent}<page uuid="${uuid}" origin="${siteUuid}">\n`;
		xml += renderNameXml(names, slugs, `${indent}\t`);
		xml += renderVisibilityXml(security.pageVisibility.get(pid), `${indent}\t`);

		if (pageContents.length > 0) {
			xml += `${indent}\t<children>\n`;
			for (const content of pageContents) {
				xml += renderContentXml(content, `${indent}\t\t`);
			}
			xml += `${indent}\t</children>\n`;
		}
		xml += `${indent}</page>\n`;
		return xml;
	};

	const renderAreaXml = (area, indent) => {
		const aid = Number(area.fId);
		const uuid = areaIdToUuid.get(aid);
		const { names, slugs } = areaMeta.get(aid);

		const mainpageUuid = area.fMainPage != null ? pageIdToUuid.get(Number(area.fMainPage)) : null;
		const mainAttr = mainpageUuid ? ` mainpage="${mainpageUuid}"` : "";
		const areaSeq = formatSequence(area.fSequence);
		const seqAttr = areaSeq != null ? ` sequence="${areaSeq}"` : "";

		let xml = `${indent}<area uuid="${uuid}" origin="${siteUuid}"${mainAttr}${seqAttr}>\n`;
		xml += renderNameXml(names, slugs, `${indent}\t`);
		xml += renderVisibilityXml(security.areaVisibility.get(aid), `${indent}\t`);

		const childAreas = areasByParent.get(aid) ?? [];
		const childPages = pagesByArea.get(aid) ?? [];
		if (childAreas.length > 0 || childPages.length > 0) {
			xml += `${indent}\t<children>\n`;
			for (const subArea of childAreas) {
				xml += renderAreaXml(subArea, `${indent}\t\t`);
			}
			for (const page of childPages) {
				xml += renderPageXml(page, `${indent}\t\t`);
			}
			xml += `${indent}\t</children>\n`;
		}
		xml += `${indent}</area>\n`;
		return xml;
	};

	const mainpageUuid = pageIdToUuid.get(Number(site.fHomePage));
	if (!mainpageUuid) {
		throw new Error(`Site homepage fHomePage=${site.fHomePage} not found in eSitePages`);
	}
	const protocol = String(site.fProtocol || "https://").trim() || "https://";
	const siteNames = getLocalizedValues(textLookup, site.fName, defaultLang, portalLangs);
	if (siteNames.size === 0) siteNames.set(defaultLang, String(site.fURL || "Migrated Portal").replace(/\/+$/, ""));

	let childrenXml = "";
	for (const area of areasByParent.get("root") ?? []) {
		childrenXml += renderAreaXml(area, "\t\t");
	}
	const usedLangs = new Set([defaultLang]);
	for (const lang of siteNames.keys()) usedLangs.add(lang);
	for (const match of childrenXml.matchAll(/\bxml:lang="([^"]+)"/g)) usedLangs.add(match[1]);
	const emittedLangs = [defaultLang, ...[...usedLangs].filter((l) => l !== defaultLang).sort()];

	let xml = `<?xml version="1.0" encoding="UTF-8"?>\n`;
	xml += `<webbase xmlns="https://spintheweb.org/schemas/wbol.xsd" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xsi:schemaLocation="https://spintheweb.org/schemas/wbol.xsd /schemas/wbol.xsd" uuid="${siteUuid}" mainpage="${mainpageUuid}" protocol="${escapeXmlAttr(protocol)}" langs="${escapeXmlAttr(emittedLangs.join(" "))}">\n`;
	xml += `\t<visibility>\n`;
	for (const role of security.allRoles) {
		xml += role === "root"
			? `\t\t<role id="${escapeXmlAttr(role)}" visibility="true"/>\n`
			: `\t\t<role id="${escapeXmlAttr(role)}"/>\n`;
	}
	xml += `\t</visibility>\n`;
	xml += renderNameXml(siteNames, null, "\t");
	xml += `\t<children>\n`;
	xml += childrenXml;
	xml += `\t</children>\n`;
	xml += `</webbase>\n`;

	const uuidLineMap = new Map();
	const xmlLines = xml.split("\n");
	for (let i = 0; i < xmlLines.length; i++) {
		const m = /<(?:webbase|area|page|content)\b[^>]*\buuid="([^"]+)"/.exec(xmlLines[i]);
		if (m) uuidLineMap.set(m[1], i + 1);
	}
	const elementLines = new Map();
	const registerElementLine = (key, uuid) => {
		const line = uuidLineMap.get(uuid);
		if (line != null) {
			elementLines.set(key, line);
			elementLines.set(uuid, line);
		}
	};
	registerElementLine(`site:${site.fId}`, siteUuid);
	for (const [aid, uuid] of areaIdToUuid) registerElementLine(`area:${aid}`, uuid);
	for (const [pid, uuid] of pageIdToUuid) registerElementLine(`page:${pid}`, uuid);
	for (const [cid, uuid] of contentIdToUuid) registerElementLine(`content:${cid}`, uuid);

	return { xml, stats, elementLines };
}
