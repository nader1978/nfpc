/* ---------- Side panel layout published for ALL users (SharePoint App_Config_tbl, item SidePanelLayout) ---------- */
const NAV_ITEM = 'SidePanelLayout', NAV_APP_KEY = LS_BASE + '_navappkey';
/* every app (site address) keeps its OWN published side panel: the NFPC site keeps the original item "SidePanelLayout", any other address (e.g. the ORBIT ERP site) uses "SidePanelLayout:<address>". An admin can set another key in Settings. */
function navAppId() { let k = ''; try { k = (localStorage.getItem(NAV_APP_KEY) || '').trim(); } catch (e) {} if (k) return /^default$/i.test(k) ? '' : k.slice(0, 40); const h = location.host || ''; return (!h || location.protocol === 'file:' || /(^|\.)nfpc\.alnajjar\.in$/i.test(h)) ? '' : h; }
const navItemTitle = () => { const a = navAppId(); return a ? NAV_ITEM + ':' + a : NAV_ITEM; };
async function navCentralSave(lay, force) {
  const cfg = Object.assign({}, lay, { v: 1, force: !!force, by: getCurrentUserValue(), at: new Date().toISOString() }); navW(NAV_CEN_KEY, cfg);
  const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready'); const its = await fetchAllItems(c.siteId, c.listId, c.token), ex = its.find(x => String((x.fields || {}).Title || '').trim() === navItemTitle()), val = JSON.stringify(cfg);
  if (ex) await updateItem(c.siteId, c.listId, ex.id, spCoerceFields(c.listId, { Config_Value: val }), c.token); else await createItem(c.siteId, c.listId, { Title: navItemTitle(), Config_Value: val }, c.token);
}
async function navPull(silent) {
  try { const c = await tpCtx(); if (!c) return false; const it = (await fetchAllItems(c.siteId, c.listId, c.token)).find(x => String((x.fields || {}).Title || '').trim() === navItemTitle());
    if (!it) { if (!silent) sectionToast('No “' + navItemTitle() + '” row in ' + TP_LIST + ' yet.', 'warn'); return false; }
    const j = JSON.parse(String((it.fields || {}).Config_Value || '')); if (!j || !Array.isArray(j.groups)) return false;
    const old = JSON.stringify(navCentral() || ''); navW(NAV_CEN_KEY, j); if (JSON.stringify(j) !== old) navApply(true); if (!silent) sectionToast('✔ Side-panel layout loaded from SharePoint.', 'success'); return true; }
  catch (e) { if (!silent) sectionToast('Could not read ' + TP_LIST + ': ' + e.message, 'warn'); return false; }
}
(function () { const prev = onLoginComplete; onLoginComplete = function () { const r = prev.apply(this, arguments); setTimeout(() => { navPull(true); }, 600); return r; }; setInterval(() => { if (currentUser) navPull(true); }, 10 * 60 * 1000); })();
