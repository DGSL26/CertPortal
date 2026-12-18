(() => {
  'use strict';
  const scopes = ['User.Read', 'Mail.Send'];
  let outlookClient = null;
  const signedUrlCache = new Map();
  const signingRequests = new Map();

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
    }
    return outlookClient;
  }

  async function getAccessToken(config, status) {
    const msal = client(config);
    const result = await msal.loginPopup({ scopes, prompt: 'select_account' });
    const account = result.account;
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

  async function loadRows(db, config, dateInfo, preloadedMachines) {
    let machines=preloadedMachines;
    if(!Array.isArray(machines)){
      const result = await db.from('machines').select('*').order('order_index', { ascending: true }).order('id', { ascending: true });
      if (result.error) throw result.error;
      machines=result.data||[];
    }
    return machines.map(machine => ({ machine, info: dateInfo(machine.expiry_date) }))
      .filter(item => item.info.alert === 'red' || item.info.alert === 'orange');
  }

  function emailHtml(rows, esc) {
    const expiredCount = rows.filter(({ info }) => info.alert === 'red').length;
    const dueSoonCount = rows.length - expiredCount;
    const intro = expiredCount === rows.length
      ? rows.length === 1
        ? 'The following equipment certificate has expired.'
        : `The following ${rows.length} equipment certificates have expired.`
      : dueSoonCount === rows.length
        ? rows.length === 1
          ? 'The following equipment certificate is due to expire within 30 days.'
          : `The following ${rows.length} equipment certificates are due to expire within 30 days.`
        : `The following ${rows.length} equipment certificates have expired or are due to expire within 30 days.`;
    const bodyRows = rows.map(({ machine: m, info }) => {
      const color = info.alert === 'red' ? '#b42331' : '#9a6500';
      const label = info.alert === 'red' ? 'Expired' : 'Due within 30 days';
      return `<tr><td style="padding:8px;border:1px solid #d6ded7">${esc(m.machine_id)}</td><td style="padding:8px;border:1px solid #d6ded7">${esc(m.type)}</td><td style="padding:8px;border:1px solid #d6ded7">${esc(m.location)}</td><td style="padding:8px;border:1px solid #d6ded7;color:${color};font-weight:bold">${esc(label)} · ${esc(info.display)}</td></tr>`;
    }).join('');
    return `<div style="font-family:Arial,Helvetica,sans-serif;color:#17231b;line-height:1.5"><h2 style="color:#123b25">GA1 expiry alert</h2><p>${intro}</p><table style="border-collapse:collapse;width:100%;font-size:14px"><thead><tr style="background:#174a2d;color:white"><th style="padding:8px;text-align:left">Plant S/N</th><th style="padding:8px;text-align:left">Plant</th><th style="padding:8px;text-align:left">Location</th><th style="padding:8px;text-align:left">Status / expiry</th></tr></thead><tbody>${bodyRows}</tbody></table><div style="margin-top:24px;color:#17231b"><p style="margin:0 0 2px">Kind Regards,</p><p style="margin:0 0 12px"><strong>DGSL Site Management Team</strong></p><p style="margin:0 0 12px"><img src="cid:dgsl-group-signature-logo" alt="DG Group" width="250" style="display:block;width:250px;max-width:100%;height:auto;border:0"></p><hr style="border:0;border-top:1px solid #b8b8b8;margin:14px 0"><p style="font-size:11px;line-height:1.4;margin:0 0 8px"><strong>Confidentiality -</strong> This transmission (the e-mail and all attachments) contains confidential information, which may also be subject to legal, professional or other privilege. If you are not the named addressee, or if this transmission has been addressed to you in error you should not disseminate, distribute or copy it. Please notify the sender immediately by e-mail if you have received this transmission by mistake and delete it from your system. Delivery of this transmission to any person other than the intended recipient(s) does not waive confidentiality or privilege.</p><p style="font-size:11px;line-height:1.4;margin:0"><strong>Disclaimer -</strong> Internet transmissions cannot be guaranteed to be secure or error free as information could be intercepted, corrupted, lost, destroyed, and arrive late, or incomplete. The recipient should check this email and any attachments for the presence of viruses. DGSL Building Limited does not accept liability for any damage caused by any virus transmitted by this email.</p></div></div>`;
  }

  async function signatureLogoBase64() {
    const response = await fetch(new URL('./dg-group-signature.png', document.baseURI));
    if (!response.ok) throw new Error('Could not load the DG Group email signature logo.');
    const bytes = new Uint8Array(await response.arrayBuffer());
    let binary = '';
    for (let offset = 0; offset < bytes.length; offset += 0x8000) {
      binary += String.fromCharCode(...bytes.subarray(offset, offset + 0x8000));
    }
    return btoa(binary);
  }

  async function send(rows, recipients, ccRecipients, bccRecipients, config, status) {
    const { accessToken, sender } = await getAccessToken(config, status);
    const signatureLogo = await signatureLogoBase64();
    const message = {
      subject: `GA1 expiry alert – ${rows.length} item${rows.length === 1 ? '' : 's'} – ${new Date().toLocaleDateString('en-IE')}`,
      body: { contentType: 'HTML', content: emailHtml(rows, window.GA1_UTILS.escapeHtml) },
      toRecipients: recipients.map(address => ({ emailAddress: { address } })),
      attachments: [{
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: 'DG_Group_Logo.png',
        contentType: 'image/png',
        contentBytes: signatureLogo,
        contentId: 'dgsl-group-signature-logo',
        isInline: true
      }]
    };
    if (ccRecipients.length) message.ccRecipients = ccRecipients.map(address => ({ emailAddress: { address } }));
    if (bccRecipients.length) message.bccRecipients = bccRecipients.map(address => ({ emailAddress: { address } }));
    status.textContent = `Sending ${rows.length} GA1 alert(s) to ${recipients.length} recipient${recipients.length === 1 ? '' : 's'}${ccRecipients.length ? `, with ${ccRecipients.length} CC` : ''}${bccRecipients.length ? ` and ${bccRecipients.length} BCC` : ''} from ${sender}…`;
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
    status.textContent = `Outlook accepted the email for ${recipients.length} recipient${recipients.length === 1 ? '' : 's'}.`;
  }

  function render(deps) {
    const { db, profile, config, shell, esc, dateInfo, canAdmin, preloaded, dataReady } = deps;
    shell(`<main class="card container">
      <div class="page-title email-alert-page-title"><div><h1>Email Certs</h1><p>Expired and due-soon GA1 certificates</p></div>${canAdmin ? '<button class="secondary" id="email-alert-edit-recipients" type="button">Edit Recipients</button>' : ''}</div>
      <section class="email-recipient-selection" aria-labelledby="email-recipient-list-title"><div class="email-selection-heading"><div class="email-selection-title"><span class="email-step-number" aria-hidden="true">1</span><h2 id="email-recipient-list-title">Select recipients</h2><span class="email-selection-count" id="email-recipient-selection-count"></span></div><button class="email-bulk-toggle" id="email-recipient-select-all" type="button">Select all</button></div><div id="email-alert-recipients"><p class="version">Loading recipients…</p></div><div class="email-copy-recipient-groups"><section class="email-copy-recipient-group" aria-labelledby="email-cc-title"><div class="email-copy-recipient-heading"><h3 id="email-cc-title">CC <span>Optional</span></h3><button class="email-bulk-toggle" id="email-cc-select-all" type="button">Select all</button></div><div id="email-alert-cc-recipients"><p class="version">Loading CC recipients…</p></div></section><section class="email-copy-recipient-group" aria-labelledby="email-bcc-title"><div class="email-copy-recipient-heading"><h3 id="email-bcc-title">BCC <span>Optional</span></h3><button class="email-bulk-toggle" id="email-bcc-select-all" type="button">Select all</button></div><div id="email-alert-bcc-recipients"><p class="version">Loading BCC recipients…</p></div></section></div><p class="email-selection-safety-note">Only checked To, CC and BCC addresses will receive this email. Saving a contact in Edit Recipients does not select it.</p></section>
      <section class="email-site-selection" aria-labelledby="email-site-list-title"><div class="email-selection-heading"><div class="email-selection-title"><span class="email-step-number" aria-hidden="true">2</span><h2 id="email-site-list-title">Select sites</h2><span class="email-selection-count" id="email-site-selection-count"></span></div><button class="email-bulk-toggle" id="email-site-select-all" type="button">Select all</button></div><div id="email-alert-sites"><p class="version">Loading sites…</p></div></section>
      <div class="email-alert-metrics" aria-label="GA1 counts for selected sites"><div class="email-alert-metric"><span>GA1s included</span><strong id="email-alert-total">0</strong></div><div class="email-alert-metric expired"><span>Expired</span><strong id="email-alert-expired">0</strong></div><div class="email-alert-metric due"><span>Due within 30 days</span><strong id="email-alert-soon">0</strong></div><p class="email-alert-metrics-note">Counts update based on selected sites.</p></div>
      <div class="email-alert-heading"><h2>Included GA1s</h2></div><div class="table-wrap"><table class="email-alert-table"><thead><tr><th>Plant S/N</th><th>Plant</th><th>Location</th><th>Operator</th><th>Expiry date</th><th>Status</th><th>GA1</th></tr></thead><tbody id="email-alert-rows"><tr><td colspan="7">Loading…</td></tr></tbody></table></div>
      <p class="version">Only expired and due-within-30-days certificates at selected sites are included. GA1 links expire after seven days.</p>
      <div class="email-alert-send-wrap"><button class="primary" id="email-alert-send" type="button" disabled>Send email</button><p class="email-alert-send-help">Choose your Outlook account when prompted.</p><p id="email-alert-status" class="email-alert-status" role="status" aria-live="polite"></p></div>
    </main>`, 'email-alerts');
    const status = document.getElementById('email-alert-status');
    const tableBody = document.getElementById('email-alert-rows');
    const recipientList = document.getElementById('email-alert-recipients');
    const ccRecipientList = document.getElementById('email-alert-cc-recipients');
    const bccRecipientList = document.getElementById('email-alert-bcc-recipients');
    const siteList = document.getElementById('email-alert-sites');
    const selectionCount = document.getElementById('email-recipient-selection-count');
    const siteSelectionCount = document.getElementById('email-site-selection-count');
    const sendButton = document.getElementById('email-alert-send');
    const totalCount=document.getElementById('email-alert-total'),expiredCount=document.getElementById('email-alert-expired'),soonCount=document.getElementById('email-alert-soon');
    let rows = [];
    let recipients = [];
    let ccRecipients = [];
    let bccRecipients = [];
    let sites = [];
    let selectedRecipients = new Set();
    let selectedCcRecipients = new Set();
    let selectedBccRecipients = new Set();
    let selectedSites = new Set();

    loadSettingsAndRows();

    async function loadSettingsAndRows() {
      try {
        if(dataReady)await dataReady;
        const [saved, siteResult, loadedRows] = await Promise.all([
          preloaded?.emailError?Promise.reject(preloaded.emailError):Promise.resolve({data:preloaded?.emailSettings||null,error:null}),
          preloaded?.siteError?Promise.reject(preloaded.siteError):Promise.resolve({data:preloaded?.sites||[],error:null}),
          preloaded?.machineError?Promise.reject(preloaded.machineError):loadRows(db, config, dateInfo, preloaded?.machines)
        ]);
        if (saved.error) throw saved.error;
        if (siteResult.error) throw siteResult.error;
        sites = siteResult.data || [];
        selectedSites = new Set();
        recipients = Array.isArray(saved.data?.recipient_emails) ? saved.data.recipient_emails : [];
        if (!recipients.length && saved.data?.recipient_email) recipients = [saved.data.recipient_email];
        recipients = normalize(recipients);
        ccRecipients = normalize(saved.data?.cc_emails || []);
        bccRecipients = normalize(saved.data?.bcc_emails || []);
        selectedRecipients = new Set();
        selectedCcRecipients = new Set();
        selectedBccRecipients = new Set();
        drawRecipients();
        drawCopyRecipients();
        drawSites();
        rows = loadedRows;
        drawRows();
        fillVisibleCertificateLinks();
        updateSendButton();
      } catch (error) {
        recipientList.innerHTML = `<p class="error">${esc(error.message || 'Could not load email recipients.')}</p>`;
        siteList.innerHTML = `<p class="error">${esc(error.message || 'Could not load sites.')}</p>`;
        tableBody.innerHTML = `<tr><td colspan="7">${esc(error.message || 'Could not load email alert data.')}</td></tr>`;
        status.textContent = 'Could not load email alert data.';
      }
    }

    function normalize(values) {
      return [...new Set((values || []).map(value => String(value || '').trim().toLowerCase()).filter(Boolean))];
    }

    function updateSendButton() {
      sendButton.disabled = selectedRecipients.size === 0 || !selectedRows().length;
      selectionCount.textContent = recipients.length ? `${selectedRecipients.size} of ${recipients.length} selected` : '';
      siteSelectionCount.textContent = sites.length ? `${selectedSites.size} of ${sites.length} selected` : '';
      updateBulkButton('email-recipient-select-all', selectedRecipients.size, recipients.length);
      updateBulkButton('email-cc-select-all', selectedCcRecipients.size, ccRecipients.length);
      updateBulkButton('email-bcc-select-all', selectedBccRecipients.size, bccRecipients.length);
      updateBulkButton('email-site-select-all', selectedSites.size, sites.length);
    }

    function selectedRows() {
      return rows.filter(item => selectedSites.has(String(item.machine.site_id)));
    }

    function drawSites() {
      if (!sites.length) {
        siteList.innerHTML = '<p class="email-recipient-empty">No sites are available for this account.</p>';
        updateSendButton();
        return;
      }
      siteList.innerHTML = `<div class="email-site-checks" role="group" aria-label="Choose sites for this email">${sites.map((site, index) => `<label class="email-site-choice"><input type="checkbox" data-select-site="${index}" value="${esc(site.id)}" ${selectedSites.has(String(site.id)) ? 'checked' : ''}><span>${esc(site.name)}</span></label>`).join('')}</div>`;
      siteList.querySelectorAll('[data-select-site]').forEach(input => input.addEventListener('change', event => {
        const id = String(event.currentTarget.value);
        if (event.currentTarget.checked) selectedSites.add(id);
        else selectedSites.delete(id);
        updateBulkButton('email-site-select-all', selectedSites.size, sites.length);
        updateSendButton(); drawRows();
      }));
      updateBulkButton('email-site-select-all', selectedSites.size, sites.length);
      updateSendButton();
    }

    function drawRecipients() {
      if (!recipients.length) {
        recipientList.innerHTML = `<p class="email-recipient-empty">No email recipients have been added yet.${canAdmin ? ' Select “Edit email recipients” to add someone.' : ' Ask an Admin to add recipients.'}</p>`;
        updateSendButton();
        return;
      }
      recipientList.innerHTML = `<div class="email-recipient-checks" role="group" aria-label="Choose email recipients">${recipients.map((address, index) => `<label class="email-recipient-choice"><input type="checkbox" data-select-recipient="${index}" value="${esc(address)}" ${selectedRecipients.has(address) ? 'checked' : ''}><span>${esc(address)}</span></label>`).join('')}</div>`;
      recipientList.querySelectorAll('[data-select-recipient]').forEach(input => input.addEventListener('change', event => {
        const address = event.currentTarget.value;
        if (event.currentTarget.checked) selectedRecipients.add(address);
        else selectedRecipients.delete(address);
        updateSendButton();
        updateBulkButton('email-recipient-select-all', selectedRecipients.size, recipients.length);
      }));
      updateBulkButton('email-recipient-select-all', selectedRecipients.size, recipients.length);
      updateSendButton();
    }

    function drawCopyRecipients() {
      drawCopyRecipientList('cc', ccRecipients, selectedCcRecipients, ccRecipientList);
      drawCopyRecipientList('bcc', bccRecipients, selectedBccRecipients, bccRecipientList);
      updateBulkButton('email-cc-select-all', selectedCcRecipients.size, ccRecipients.length);
      updateBulkButton('email-bcc-select-all', selectedBccRecipients.size, bccRecipients.length);
    }

    function drawCopyRecipientList(type, addresses, selected, listNode) {
      const label = type.toUpperCase();
      if (!addresses.length) {
        listNode.innerHTML = '<p class="email-recipient-empty">No saved '+label+' recipients. Use Edit Recipients to add them.</p>';
        return;
      }
      listNode.innerHTML = '<div class="email-recipient-checks" role="group" aria-label="Choose '+label+' recipients for this email">'+addresses.map((address,index)=>'<label class="email-recipient-choice"><input type="checkbox" data-select-copy="'+type+'" value="'+esc(address)+'" '+(selected.has(address)?'checked':'')+'><span>'+esc(address)+'</span></label>').join('')+'</div>';
      listNode.querySelectorAll('[data-select-copy]').forEach(input=>input.addEventListener('change',event=>{const target=type==='cc'?selectedCcRecipients:selectedBccRecipients;if(event.currentTarget.checked)target.add(event.currentTarget.value);else target.delete(event.currentTarget.value);updateSendButton();}));
    }

    function updateBulkButton(id, selectedCount, totalCount) {
      const button = document.getElementById(id);
      if (!button) return;
      button.textContent = totalCount > 0 && selectedCount === totalCount ? 'Clear selection' : 'Select all';
      button.disabled = totalCount === 0;
      button.setAttribute('aria-label', button.textContent);
    }

    document.getElementById('email-site-select-all').addEventListener('click', () => {
      selectedSites = selectedSites.size === sites.length ? new Set() : new Set(sites.map(site => String(site.id)));
      drawSites(); drawRows();
    });
    document.getElementById('email-recipient-select-all').addEventListener('click', () => {
      selectedRecipients = selectedRecipients.size === recipients.length ? new Set() : new Set(recipients);
      drawRecipients();
    });
    document.getElementById('email-cc-select-all').addEventListener('click',()=>{selectedCcRecipients=selectedCcRecipients.size===ccRecipients.length?new Set():new Set(ccRecipients);drawCopyRecipients();});
    document.getElementById('email-bcc-select-all').addEventListener('click',()=>{selectedBccRecipients=selectedBccRecipients.size===bccRecipients.length?new Set():new Set(bccRecipients);drawCopyRecipients();});

    document.querySelector('main').addEventListener('email-alerts:activate', () => {
      selectedRecipients = new Set();
      selectedCcRecipients = new Set();
      selectedBccRecipients = new Set();
      selectedSites = new Set();
      status.textContent = '';
      drawRecipients();
      drawCopyRecipients();
      drawSites();
      drawRows();
    });

    function drawRows() {
      const visibleRows = selectedRows();
      const expired = visibleRows.filter(x => x.info.alert === 'red').length;
      const soon = visibleRows.length - expired;
      totalCount.textContent = visibleRows.length;
      expiredCount.textContent = expired;
      soonCount.textContent = soon;
      [totalCount,expiredCount,soonCount].forEach(element => element.classList.remove('is-loading'));
      if (!visibleRows.length) {
        const message = rows.length ? 'No expired or due-soon GA1s match the selected sites.' : 'There are no expired or due-soon GA1s right now.';
        tableBody.innerHTML = `<tr><td colspan="7"><div class="email-alert-empty">${message}</div></td></tr>`;
        updateSendButton();
        return;
      }
      tableBody.innerHTML = visibleRows.map(({ machine: m, info, url }) => {const cached=m.certificate_path&&signedUrlCache.get(m.certificate_path);const certificateUrl=url||(cached&&cached.expiresAt>Date.now()?cached.url:'');return `<tr><td>${esc(m.machine_id)}</td><td>${esc(m.type)}</td><td>${esc(m.location)}</td><td>${esc(m.operator)}</td><td>${esc(info.display)}</td><td><span class="email-alert-status-badge ${info.alert}">${info.alert === 'red' ? 'Expired' : 'Due within 30 days'}</span></td><td data-email-certificate="${esc(m.id)}">${certificateUrl?`<a href="${esc(certificateUrl)}" target="_blank" rel="noopener">View GA1 ↗</a>`:m.certificate_path?'<span class="certificate-link-loading">Preparing PDF link…</span>':'No file uploaded'}</td></tr>`;}).join('');
      fillVisibleCertificateLinks();
      updateSendButton();
    }

    function fillVisibleCertificateLinks() {
      const visibleRows=selectedRows();
      visibleRows.forEach(item=>{
        const path=item.machine.certificate_path;if(!path||item.url)return;
        const cell=Array.from(tableBody.querySelectorAll('[data-email-certificate]')).find(element=>element.dataset.emailCertificate===String(item.machine.id));if(!cell)return;
        const cached=signedUrlCache.get(path);if(cached&&cached.expiresAt>Date.now()){item.url=cached.url;cell.innerHTML=`<a href="${esc(item.url)}" target="_blank" rel="noopener">View GA1 ↗</a>`;return;}
        let request=signingRequests.get(path);
        if(!request){request=db.storage.from(config.storageBucket||'ga1-certificates').createSignedUrl(path,604800).then(result=>{if(result.error)throw result.error;const url=result.data?.signedUrl||'';if(!url)throw Error('No signed link was returned.');signedUrlCache.set(path,{url,expiresAt:Date.now()+6*24*60*60*1000});return url;}).finally(()=>signingRequests.delete(path));signingRequests.set(path,request);}
        request.then(url=>{item.url=url;const current=Array.from(tableBody.querySelectorAll('[data-email-certificate]')).find(element=>element.dataset.emailCertificate===String(item.machine.id));if(current)current.innerHTML=`<a href="${esc(url)}" target="_blank" rel="noopener">View GA1 ↗</a>`;}).catch(()=>{const current=Array.from(tableBody.querySelectorAll('[data-email-certificate]')).find(element=>element.dataset.emailCertificate===String(item.machine.id));if(current)current.textContent='Unavailable';});
      });
    }

    function openRecipientEditor() {
      const draft = { to: [...recipients], cc: [...ccRecipients], bcc: [...bccRecipients] };
      let activeList = 'to';
      let adding = false;
      const overlay = document.createElement('div');
      overlay.className = 'email-recipient-backdrop';
      overlay.innerHTML = `<section class="email-recipient-modal email-recipient-editor" role="dialog" aria-modal="true" aria-labelledby="email-recipient-title"><button class="email-modal-close" type="button" aria-label="Close">×</button><h2 id="email-recipient-title">Edit email recipients</h2><div class="email-recipient-tabs" role="tablist" aria-label="Recipient type"><button type="button" role="tab" id="email-recipient-tab-to" aria-controls="email-recipient-panel" data-recipient-tab="to">Recipients <span data-recipient-count="to">0</span></button><button type="button" role="tab" id="email-recipient-tab-cc" aria-controls="email-recipient-panel" data-recipient-tab="cc">CC people <span data-recipient-count="cc">0</span></button><button type="button" role="tab" id="email-recipient-tab-bcc" aria-controls="email-recipient-panel" data-recipient-tab="bcc">BCC people <span data-recipient-count="bcc">0</span></button></div><div id="email-recipient-panel" role="tabpanel" aria-live="polite"></div><div id="email-recipient-error"></div><div class="email-recipient-footer"><button class="secondary" id="email-recipient-cancel" type="button">Close</button><button class="primary" id="email-recipient-save" type="button">Save recipients</button></div></section>`;
      document.body.appendChild(overlay);
      const errorBox = overlay.querySelector('#email-recipient-error');
      const validAddressList = values => values.every(address => /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(address));
      const drawDraft = (focusInput = false) => {
        overlay.querySelectorAll('[data-recipient-tab]').forEach(tab => {
          const selected = tab.dataset.recipientTab === activeList;
          tab.setAttribute('aria-selected', String(selected));
          tab.tabIndex = selected ? 0 : -1;
        });
        overlay.querySelectorAll('[data-recipient-count]').forEach(count => { count.textContent = draft[count.dataset.recipientCount].length; });
        const titles = { to: ['Recipients', "Each recipient receives the selected site's summary."], cc: ['CC people', 'These people are copied on each email.'], bcc: ['BCC people', 'These people are blind copied on each email.'] };
        const [title, description] = titles[activeList];
        const people = draft[activeList];
        const panel = overlay.querySelector('#email-recipient-panel');
        overlay.querySelector(`[data-recipient-tab="${activeList}"]`)?.setAttribute('aria-selected', 'true');
        panel.setAttribute('aria-labelledby', `email-recipient-tab-${activeList}`);
        panel.innerHTML = `<h3 id="email-recipient-panel-heading">${title}</h3><p class="email-recipient-panel-note">${description}</p><button class="email-recipient-add-toggle" type="button" id="email-recipient-add-toggle"><span aria-hidden="true">+</span> Add recipient</button>${adding ? `<div class="email-recipient-add-form"><input type="email" id="email-recipient-new" placeholder="name@example.com" aria-label="Add ${title.toLowerCase()} email address" required><button class="primary" id="email-recipient-add" type="button">Add</button><button class="secondary" id="email-recipient-add-cancel" type="button">Cancel</button></div>` : ''}<div class="email-recipient-list">${people.length ? people.map((address, index) => `<div class="email-recipient-row"><span>${esc(address)}</span><button class="secondary" data-remove-recipient="${index}" type="button">Remove</button></div>`).join('') : `<p class="email-recipient-empty">No ${activeList === 'to' ? 'recipients' : `${activeList.toUpperCase()} people`} added yet.</p>`}</div>`;
        if (focusInput) panel.querySelector('#email-recipient-new')?.focus();
      };
      const close = () => overlay.remove();
      drawDraft();
      overlay.querySelector('.email-modal-close').addEventListener('click', close);
      overlay.querySelector('#email-recipient-cancel').addEventListener('click', close);
      overlay.addEventListener('click', event => { if (event.target === overlay) close(); });
      overlay.addEventListener('keydown', event => { if (event.key === 'Escape') close(); });
      overlay.addEventListener('click', event => {
        const tab = event.target.closest('[data-recipient-tab]');
        if (tab) { activeList = tab.dataset.recipientTab; adding = false; errorBox.innerHTML = ''; drawDraft(); return; }
        if (event.target.closest('#email-recipient-add-toggle')) { adding = true; drawDraft(true); return; }
        if (event.target.closest('#email-recipient-add-cancel')) { adding = false; errorBox.innerHTML = ''; drawDraft(); return; }
        if (event.target.closest('#email-recipient-add')) {
          const input = overlay.querySelector('#email-recipient-new');
          const value = input.value.trim().toLowerCase();
          if (!input.checkValidity() || !value) { errorBox.innerHTML = '<p class="error">Enter a valid email address first.</p>'; input.focus(); return; }
          if (draft[activeList].includes(value)) { errorBox.innerHTML = '<p class="error">That email address is already in this list.</p>'; return; }
          draft[activeList].push(value); adding = false; errorBox.innerHTML = ''; drawDraft(); return;
        }
        const button = event.target.closest('[data-remove-recipient]');
        if (!button) return;
        draft[activeList].splice(Number(button.dataset.removeRecipient), 1); drawDraft(); errorBox.innerHTML = '';
      });
      overlay.querySelector('#email-recipient-save').addEventListener('click', async event => {
        const button = event.currentTarget;
        if (overlay.querySelector('#email-recipient-new')?.value.trim()) {
          errorBox.innerHTML = '<p class="error">Tap Add to include the address you entered before saving.</p>'; return;
        }
        const addresses = normalize(draft.to);
        const ccAddresses = normalize(draft.cc);
        const bccAddresses = normalize(draft.bcc);
        if (addresses.length !== draft.to.length || ccAddresses.length !== draft.cc.length || bccAddresses.length !== draft.bcc.length || !validAddressList([...addresses, ...ccAddresses, ...bccAddresses])) {
          errorBox.innerHTML = '<p class="error">Check each email address and remove any duplicates.</p>'; return;
        }
        button.disabled = true;
        const result = await db.from('email_alert_settings').upsert({ id: 1, recipient_emails: addresses, recipient_email: addresses[0] || '', cc_emails: ccAddresses, bcc_emails: bccAddresses, updated_by: profile.user_id, updated_at: new Date().toISOString() }, { onConflict: 'id' });
        button.disabled = false;
        if (result.error) { errorBox.innerHTML = `<p class="error">${esc(result.error.message)}</p>`; return; }
        recipients = addresses;
        ccRecipients = ccAddresses;
        bccRecipients = bccAddresses;
        selectedRecipients = new Set([...selectedRecipients].filter(address => recipients.includes(address)));
        selectedCcRecipients = new Set([...selectedCcRecipients].filter(address => ccRecipients.includes(address)));
        selectedBccRecipients = new Set([...selectedBccRecipients].filter(address => bccRecipients.includes(address)));
        drawRecipients();
        drawCopyRecipients();
        status.textContent = '';
        close();
      });
    }

    if (canAdmin) document.getElementById('email-alert-edit-recipients').addEventListener('click', openRecipientEditor);
    sendButton.addEventListener('click', async () => {
      const selected = recipients.filter(address => selectedRecipients.has(address));
      const selectedCc = ccRecipients.filter(address => selectedCcRecipients.has(address));
      const selectedBcc = bccRecipients.filter(address => selectedBccRecipients.has(address));
      const includedRows = selectedRows();
      if (!selected.length || !includedRows.length) return;
      sendButton.disabled = true;
      status.textContent = 'Preparing Outlook…';
      try { await send(includedRows, selected, selectedCc, selectedBcc, config, status); }
      catch (error) { status.textContent = error.message || 'Could not send the email.'; }
      finally { updateSendButton(); }
    });
  }

  window.GA1_EMAIL_ALERTS = { render };
  window.GA1_UTILS = { escapeHtml: value => String(value == null ? '' : value).replace(/[&<>"']/g, c => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[c])) };
})();
