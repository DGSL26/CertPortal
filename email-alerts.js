(() => {
  'use strict';
  const scopes = ['User.Read', 'Mail.Send'];
  let outlookClient = null;
  let outlookAccountId = '';

  function client(config) {
    const clientId = String(config.microsoftMailClientId || '').trim();
    if (!clientId || !window.msal?.PublicClientApplication) {
      throw new Error('Outlook email is not configured. Check the Microsoft mail setup.');
    }
    if (!outlookClient) {
      const redirectUri = new URL('.', window.location.href).href;
      outlookClient = new window.msal.PublicClientApplication({
        auth: { clientId, authority: 'https://login.microsoftonline.com/organizations', redirectUri },
        cache: { cacheLocation: 'sessionStorage' }
      });
      const accounts = outlookClient.getAllAccounts();
      if (accounts.length) outlookAccountId = accounts[0].homeAccountId;
    }
    return outlookClient;
  }

  function selectedAccount(config) {
    const msal = client(config);
    return msal.getAllAccounts().find(a => a.homeAccountId === outlookAccountId) || null;
  }

  async function connect(config, status) {
    try {
      status.textContent = 'Opening Microsoft sign-in…';
      const result = await client(config).loginPopup({ scopes, prompt: 'select_account' });
      outlookAccountId = result.account?.homeAccountId || '';
      status.textContent = `${result.account?.username || 'Outlook account'} connected.`;
      return true;
    } catch (error) {
      status.textContent = error.message || 'Could not connect to Outlook.';
      return false;
    }
  }

  async function getAccessToken(config, status) {
    const msal = client(config);
    let account = selectedAccount(config);
    if (!account) {
      const result = await msal.loginPopup({ scopes, prompt: 'select_account' });
      account = result.account;
      outlookAccountId = account?.homeAccountId || '';
    }
    if (!account) throw new Error('Choose an Outlook account to send from.');
    status.textContent = `Preparing email from ${account.username}…`;
    try {
      const token = await msal.acquireTokenSilent({ scopes, account });
      return { accessToken: token.accessToken, sender: account.username };
    } catch (error) {
      if (error?.name !== 'InteractionRequiredAuthError') throw error;
      const token = await msal.acquireTokenPopup({ scopes, account });
      return { accessToken: token.accessToken, sender: account.username };
    }
  }

  async function loadRows(db, config, dateInfo) {
    const result = await db.from('machines').select('*').order('order_index', { ascending: true }).order('id', { ascending: true });
    if (result.error) throw result.error;
    const rows = (result.data || []).map(machine => ({ machine, info: dateInfo(machine.expiry_date) }))
      .filter(item => item.info.alert === 'red' || item.info.alert === 'orange');
    for (const item of rows) {
      if (!item.machine.certificate_path) continue;
      const signed = await db.storage.from(config.storageBucket || 'ga1-certificates')
        .createSignedUrl(item.machine.certificate_path, 604800);
      if (!signed.error) item.url = signed.data?.signedUrl || '';
    }
    return rows;
  }

  function emailHtml(rows, esc) {
    const bodyRows = rows.map(({ machine: m, info, url }) => {
      const certificate = url ? `<a href="${esc(url)}">Open certificate (link expires in 7 days)</a>` : 'No certificate file uploaded';
      const color = info.alert === 'red' ? '#b42331' : '#9a6500';
      const label = info.alert === 'red' ? 'Expired' : 'Due within 30 days';
      return `<tr><td style="padding:8px;border:1px solid #d6ded7">${esc(m.machine_id)}</td><td style="padding:8px;border:1px solid #d6ded7">${esc(m.type)}</td><td style="padding:8px;border:1px solid #d6ded7">${esc(m.location)}</td><td style="padding:8px;border:1px solid #d6ded7">${esc(m.operator)}</td><td style="padding:8px;border:1px solid #d6ded7;color:${color};font-weight:bold">${esc(label)} · ${esc(info.display)}</td><td style="padding:8px;border:1px solid #d6ded7">${certificate}</td></tr>`;
    }).join('');
    return `<div style="font-family:Arial,Helvetica,sans-serif;color:#17231b;line-height:1.5"><h2 style="color:#123b25">GA1 certificate expiry alert</h2><p>The following ${rows.length} equipment certificate(s) are expired or due to expire within 30 days.</p><table style="border-collapse:collapse;width:100%;font-size:14px"><thead><tr style="background:#174a2d;color:white"><th style="padding:8px;text-align:left">Plant S/N</th><th style="padding:8px;text-align:left">Plant</th><th style="padding:8px;text-align:left">Location</th><th style="padding:8px;text-align:left">Operator</th><th style="padding:8px;text-align:left">Status / expiry</th><th style="padding:8px;text-align:left">Certificate</th></tr></thead><tbody>${bodyRows}</tbody></table><p style="margin-top:18px;color:#5e6b62">Sent from the DGSL Equipment Compliance Portal.</p></div>`;
  }

  async function send(rows, recipient, config, status) {
    const { accessToken, sender } = await getAccessToken(config, status);
    const message = {
      subject: `GA1 certificate expiry alert – ${rows.length} item${rows.length === 1 ? '' : 's'} – ${new Date().toLocaleDateString('en-IE')}`,
      body: { contentType: 'HTML', content: emailHtml(rows, window.GA1_UTILS.escapeHtml) },
      toRecipients: [{ emailAddress: { address: recipient } }]
    };
    status.textContent = `Sending ${rows.length} certificate alert(s) to ${recipient} from ${sender}…`;
    const response = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ message })
    });
    if (!response.ok) {
      let detail = '';
      try { detail = (await response.json())?.error?.message || ''; } catch (_) {}
      throw new Error(detail || `Outlook returned ${response.status}.`);
    }
    status.textContent = `Outlook accepted the alert email for delivery to ${recipient}.`;
  }

  async function render(deps) {
    const { db, profile, config, shell, esc, dateInfo, canAdmin } = deps;
    shell(`<main class="card container"><div class="page-title"><div><h1>Email Alerts</h1><p>Email a current list of expired and amber certificates to your saved recipient.</p></div><button class="secondary" id="email-alert-refresh" type="button">Refresh list</button></div><div id="email-alert-notice"></div><section class="email-alert-setting"><h2>Recipient</h2><p>Set the shared email address once. Alerts are sent from the Outlook account connected by the person pressing Send.</p><form id="email-alert-recipient-form"><label for="email-alert-recipient">Recipient email address</label><input id="email-alert-recipient" name="recipient" type="email" autocomplete="email" placeholder="name@example.com" required ${canAdmin ? '' : 'disabled'}><div class="actions">${canAdmin ? '<button class="primary" type="submit">Save recipient</button>' : '<span class="version">Only an Admin can change the recipient.</span>'}<button class="secondary" id="email-alert-connect" type="button">Connect Outlook</button></div></form></section><div class="email-alert-summary"><div class="email-alert-stat"><strong id="email-alert-total">—</strong><span>Certificates to include</span></div><div class="email-alert-stat"><strong id="email-alert-expired">—</strong><span>Expired</span></div><div class="email-alert-stat"><strong id="email-alert-soon">—</strong><span>Amber · due within 30 days</span></div></div><div id="email-alert-status" class="email-alert-status" role="status" aria-live="polite"></div><div class="actions"><button class="primary" id="email-alert-send" type="button" disabled>Send alert email</button></div><h2>Included in the email</h2><div class="table-wrap"><table class="email-alert-table"><thead><tr><th>Plant S/N</th><th>Plant</th><th>Location</th><th>Operator</th><th>Expiry Date</th><th>Certificate</th></tr></thead><tbody id="email-alert-rows"><tr><td colspan="6">Loading…</td></tr></tbody></table></div><p class="version">Only red (expired) and amber (due within 30 days) certificates are included. Certificate links expire after seven days.</p></main>`, 'email-alerts');
    const status = document.getElementById('email-alert-status');
    const notice = document.getElementById('email-alert-notice');
    const form = document.getElementById('email-alert-recipient-form');
    const recipientInput = form.elements.recipient;
    const tableBody = document.getElementById('email-alert-rows');
    const sendButton = document.getElementById('email-alert-send');
    let rows = [];
    let recipient = '';
    try {
      const saved = await db.from('email_alert_settings').select('recipient_email').eq('id', 1).maybeSingle();
      if (saved.error) throw saved.error;
      recipient = String(saved.data?.recipient_email || '');
      recipientInput.value = recipient;
      rows = await loadRows(db, config, dateInfo);
      drawRows();
      sendButton.disabled = !recipient || !rows.length;
    } catch (error) {
      tableBody.innerHTML = `<tr><td colspan="6">${esc(error.message || 'Could not load email alert settings.')}</td></tr>`;
      notice.innerHTML = `<p class="error">${esc(error.message || 'Could not load email alert settings.')}</p>`;
    }
    function drawRows() {
      const expired = rows.filter(x => x.info.alert === 'red').length;
      const soon = rows.length - expired;
      document.getElementById('email-alert-total').textContent = rows.length;
      document.getElementById('email-alert-expired').textContent = expired;
      document.getElementById('email-alert-soon').textContent = soon;
      if (!rows.length) {
        tableBody.innerHTML = '<tr><td colspan="6"><div class="email-alert-empty">There are no expired or amber certificates right now.</div></td></tr>';
        return;
      }
      tableBody.innerHTML = rows.map(({ machine: m, info, url }) => `<tr><td>${esc(m.machine_id)}</td><td>${esc(m.type)}</td><td>${esc(m.location)}</td><td>${esc(m.operator)}</td><td><span class="expiry ${info.alert}">${esc(info.display)}</span></td><td>${url ? `<a href="${esc(url)}" target="_blank" rel="noopener">View certificate ↗</a>` : 'No file uploaded'}</td></tr>`).join('');
    }
    if (canAdmin) form.addEventListener('submit', async event => {
      event.preventDefault();
      const button = form.querySelector('button[type="submit"]');
      button.disabled = true;
      const address = recipientInput.value.trim().toLowerCase();
      const result = await db.from('email_alert_settings').upsert({ id: 1, recipient_email: address, updated_by: profile.user_id, updated_at: new Date().toISOString() }, { onConflict: 'id' });
      if (result.error) notice.innerHTML = `<p class="error">${esc(result.error.message)}</p>`;
      else { recipient = address; sendButton.disabled = !rows.length; notice.innerHTML = '<p class="notice">Shared alert recipient saved.</p>'; }
      button.disabled = false;
    });
    document.getElementById('email-alert-connect').addEventListener('click', () => connect(config, status));
    document.getElementById('email-alert-refresh').addEventListener('click', async event => {
      const button = event.currentTarget;
      button.disabled = true;
      status.textContent = 'Refreshing the certificate list…';
      try { rows = await loadRows(db, config, dateInfo); drawRows(); sendButton.disabled = !recipient || !rows.length; status.textContent = 'List refreshed from the latest saved records.'; }
      catch (error) { status.textContent = error.message || 'Could not refresh the list.'; }
      button.disabled = false;
    });
    sendButton.addEventListener('click', async () => {
      if (!recipient || !rows.length) return;
      sendButton.disabled = true;
      status.textContent = 'Preparing Outlook…';
      try { await send(rows, recipient, config, status); }
      catch (error) { status.textContent = error.message || 'Could not send the alert email.'; }
      finally { sendButton.disabled = false; }
    });
  }

  window.GA1_EMAIL_ALERTS = { render };
  window.GA1_UTILS = { escapeHtml: value => String(value == null ? '' : value).replace(/[&<>"']/g, c => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[c])) };
})();
