
/* ---------- top-bar "Re-login" button: refresh the Microsoft token on any page ---------- */
(function () {
  const b = document.querySelector('#msReloginBtn'); if (!b) return; let busy = false;
  const say = (t, k) => { try { sectionToast(t, k); } catch (e) {} };
  async function relogin() {
    if (busy) return; if (!ms_configured()) { say('Microsoft sign-in is not set up yet — an administrator enters the Tenant ID and Client ID in Settings.', 'warn'); return; }
    busy = true; const old = b.innerHTML; b.disabled = true; b.innerHTML = '⏳ Signing in…';
    try {
      const app = await ms_init(), acct = app.getAllAccounts()[0], graph = { scopes: ['https://graph.microsoft.com/Sites.ReadWrite.All', 'https://graph.microsoft.com/User.Read'] };
      if (!acct) await app.loginPopup(graph);
      else { try { await app.acquireTokenSilent({ ...graph, account: acct, forceRefresh: true }); } catch (e) { await app.acquireTokenPopup({ ...graph, account: acct }); } }
      const ok = await ms_signIn(true);
      if (ok) { say('✔ Signed in again — the Microsoft token is refreshed.'); try { addActivity('auth', 'Re-login to Microsoft'); } catch (e) {} }
      else say('Could not refresh the token: ' + (window.ms_lastErr || 'sign-in was not completed.'), 'error');
    } catch (e) {
      const m = String((e && (e.errorMessage || e.message)) || e); say(/popup/i.test(m) ? 'The sign-in window was blocked or closed — allow pop-ups for this site and try again.' : 'Could not sign in: ' + m.slice(0, 160), 'error');
    } finally { busy = false; b.disabled = false; b.innerHTML = old; try { syncToken(); } catch (e) {} }
  }
  b.addEventListener('click', relogin);

  /* 🔁 Switch account: any user can sign in with a different Microsoft 365 user ID (the Microsoft account picker opens; "Use another account" lets him type it) */
  let sw = document.querySelector('#msSwitchTop');
  if (!sw) { sw = document.createElement('button'); sw.type = 'button'; sw.id = 'msSwitchTop'; sw.className = b.className || 'icon-btn'; sw.style.cssText = b.style.cssText; sw.innerHTML = '🔁 Switch account'; b.insertAdjacentElement('afterend', sw); }
  const who = async () => { try { const app = await ms_init(), a = app.getActiveAccount() || app.getAllAccounts()[0]; return a ? (a.username || a.name || '') : ''; } catch (e) { return ''; } };
  sw.title = 'Sign in with another Microsoft 365 user ID'; who().then(u => { if (u) sw.title = 'Signed in as ' + u + ' — click to sign in with another Microsoft 365 user ID'; });
  async function switchAcc() {
    if (busy) return; if (!ms_configured()) { say('Microsoft sign-in is not set up yet — an administrator enters the Tenant ID and Client ID in Settings.', 'warn'); return; }
    const cur = await who(); if (!confirm('Sign in with another Microsoft 365 user ID?' + (cur ? '\n\nCurrently signed in as: ' + cur : '') + '\n\nThe Microsoft account window opens — choose “Use another account” and type the new user ID. Your ORBIT login does not change.')) return;
    busy = true; const old = sw.innerHTML; sw.disabled = true; sw.innerHTML = '⏳ Waiting…'; const site0 = (typeof getGlobalSiteUrl === 'function' && getGlobalSiteUrl()) || '';
    try {
      const ok = await ms_switch();
      if (!ok) { try { await ms_signIn(false); } catch (e) {} say('Account not changed' + (window.ms_lastErr ? ': ' + String(window.ms_lastErr).slice(0, 140) : ' — the sign-in was not completed.') + (cur ? ' Still signed in as ' + cur + '.' : ''), 'warn'); return; }
      try { if (site0 && !getGlobalSiteUrl()) saveGlobalSettings(site0, getGlobalAccessToken() || ''); } catch (e) {}
      const now = await who(); say('✔ Signed in as ' + (now || 'the new account') + (cur && now && cur.toLowerCase() !== now.toLowerCase() ? ' (was ' + cur + ')' : '') + '. Press Refresh to reload your data with the new account.'); try { addActivity('auth', 'Switched Microsoft account' + (cur ? ' from ' + cur : '') + ' to ' + now); } catch (e) {}
      sw.title = 'Signed in as ' + now + ' — click to sign in with another Microsoft 365 user ID';
    } catch (e) {
      try { await ms_signIn(false); } catch (x) {}
      const m = String((e && (e.errorMessage || e.message)) || e); say(/popup/i.test(m) ? 'The sign-in window was blocked or closed — allow pop-ups for this site and try again.' : 'Could not switch account: ' + m.slice(0, 160), 'error');
    } finally { busy = false; sw.disabled = false; sw.innerHTML = old; try { syncToken(); } catch (e) {} }
  }
  sw.addEventListener('click', switchAcc);
})();
