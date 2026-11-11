(() => {
  const $ = (id) => document.getElementById(id);
  const logEl = $('log');
  const NAME_KEY = 'esr.techName';
  let selected = null;
  let labUsers = [];
  let appsMode = null; // 'expired' | 'all'
  let lastSecretDisplayName = null;

  function log(msg) {
    const line = `[${new Date().toLocaleTimeString()}] ${msg}`;
    logEl.textContent = (logEl.textContent ? logEl.textContent + '\n' : '') + line;
    logEl.scrollTop = logEl.scrollHeight;
  }

  function setMsg(text, ok) {
    const el = $('actionMsg');
    el.textContent = text || '';
    el.className = ok === true ? 'ok' : ok === false ? 'err' : 'muted';
  }

  function setTicketMsg(text, ok) {
    const el = $('ticketMsg');
    el.textContent = text || '';
    el.className = ok === true ? 'ok' : ok === false ? 'err' : 'muted';
  }

  function pick(arr) {
    return arr[Math.floor(Math.random() * arr.length)];
  }

  function timeOfDayBucket(d = new Date()) {
    const h = d.getHours();
    if (h >= 5 && h < 12) return 'morning';
    if (h >= 12 && h < 17) return 'afternoon';
    if (h >= 17 && h < 22) return 'evening';
    return 'late';
  }

  function buildGreeting(when = new Date()) {
    const bucket = timeOfDayBucket(when);
    const pools = {
      morning: [
        'Good morning,',
        'Morning,',
        'Good morning,',
        'Hope your morning is going well.',
        'Good morning, and thank you for your time.',
      ],
      afternoon: [
        'Good afternoon,',
        'Afternoon,',
        'Good afternoon,',
        'Hope your afternoon is going well.',
        'Good afternoon, and thank you for your time.',
      ],
      evening: [
        'Good evening,',
        'Evening,',
        'Good evening,',
        'Hope your evening is going well.',
        'Good evening, and thank you for your time.',
      ],
      late: [
        'Hello,',
        'Hi,',
        'Hello,',
        'Thank you for your time.',
        'Hello, and thank you for working with us.',
      ],
    };
    return pick(pools[bucket]);
  }

  function buildSignoff(name) {
    const n = (name || '').trim();
    if (!n) {
      return pick([
        'Best regards,',
        'Kind regards,',
        'Regards,',
        'Thank you,',
      ]);
    }
    const openers = [
      'Best regards,',
      'Kind regards,',
      'Regards,',
      'Thank you,',
      'Respectfully,',
      'Best regards,',
      'Kind regards,',
    ];
    return `${pick(openers)}\n${n}`;
  }

  function defaultSecretDisplayName() {
    return `secret${new Date().getFullYear()}`;
  }

  function formatTicketDate(d = new Date()) {
    const pad = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  }

  function buildTicketNote(opts = {}) {
    const displayName = opts.displayName || lastSecretDisplayName || defaultSecretDisplayName();
    const when = opts.when || new Date();
    const techName = opts.techName != null ? opts.techName : ($('techName').value || localStorage.getItem(NAME_KEY) || '');
    const greeting = buildGreeting(when);
    const signoff = buildSignoff(techName);
    const appLine = selected && selected.displayName
      ? `- Application: ${selected.displayName}`
      : '- Application: (select or note the Entra app name)';

    return `${greeting}

Barracuda XDR O365 Monitoring Integration - Secret Update

Action Summary:
- Logged into Barracuda XDR portal
- Reviewed Microsoft Office 365 integration
- Integration reported that the Entra application secret had expired
- Logged into Microsoft Entra
- Reviewed the secret and confirmed it had expired
${appLine}
- Generated new secret with description: ${displayName}
- Implemented new secret in Barracuda XDR portal
- Waited until change propagated
- Tested new secret
- Test was successful
- Saved secret in the portal
- All tasks complete

Date of update: ${formatTicketDate(when)}

What is this?
The secret used for the secure connection between your Microsoft 365 environment and the Barracuda XDR monitoring system has expired. This process updates the expired secret to restore the connection and ensure that the Barracuda XDR system can continue to access and monitor your Microsoft 365 activity, keeping your integration functional and operational.

Why is this needed?
When secrets expire, the integration between Microsoft 365 and Barracuda XDR stops working, which means monitoring and alerting capabilities are disrupted. Updating the expired secret is essential to restore monitoring functionality and ensure that your organization's security monitoring and alerting systems remain operational. This is a critical maintenance task to keep your M365 monitoring functional and protect against cyber threats.

Next steps for the customer:
- No action is required unless we ask you to validate alerts or portal access after the update.
- If Barracuda XDR still shows an authentication or integration error after this change, reply to this ticket and we will re-check the secret and consent state.

${signoff}
`;
  }

  function refreshTicketNote(displayName) {
    $('ticketNote').value = buildTicketNote({ displayName });
  }

  function labUserId() {
    const match = document.cookie.match(/(?:^|; )lab_user=([^;]*)/);
    if (match) {
      try { return decodeURIComponent(match[1]); } catch { return match[1]; }
    }
    return localStorage.getItem('lab.userId') || '';
  }

  function setLabUserCookie(id) {
    const value = id || '';
    if (value) localStorage.setItem('lab.userId', value);
    else localStorage.removeItem('lab.userId');
    const host = location.hostname;
    const domain = host.endsWith('.lab.river-run.com') ? '; Domain=.lab.river-run.com' : '';
    const secure = location.protocol === 'https:' ? '; Secure' : '';
    document.cookie = 'lab_user=' + encodeURIComponent(value) + '; Path=/; Max-Age=' + (value ? '31536000' : '0') + '; SameSite=Lax' + domain + secure;
  }

  function escapeOpt(s) {
    return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  }

  function fillLabUser(id) {
    const person = labUsers.find((u) => u.id === id);
    $('techName').value = person ? (person.name || '') : '';
    const bits = [];
    if (person && person.email) bits.push(person.email);
    if (person && person.memberIdentifier) bits.push(person.memberIdentifier);
    $('nameSaved').textContent = bits.join(', ');
  }

  function renderLabUsers(selectId) {
    const current = selectId || $('labUser').value || labUserId();
    $('labUser').innerHTML = '<option value="">Not selected</option>' + labUsers.map((u) => (
      '<option value="' + escapeOpt(u.id) + '">' + escapeOpt(u.name) + '</option>'
    )).join('');
    const known = labUsers.some((u) => u.id === current);
    $('labUser').value = known ? current : '';
    if (known) setLabUserCookie(current);
    fillLabUser($('labUser').value);
  }

  async function loadLabUsers() {
    const data = await api('/api/lab-users');
    labUsers = Array.isArray(data.users) ? data.users : [];
    renderLabUsers(labUserId());
    refreshTicketNote();
  }

  async function api(path, opts = {}) {
    const res = await fetch(path, {
      credentials: 'same-origin',
      headers: { 'Content-Type': 'application/json', ...(opts.headers || {}) },
      ...opts,
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.error || res.statusText || 'Request failed');
    return data;
  }

  function setConnected(on, status) {
    $('btnConnect').disabled = !!on;
    $('btnDisconnect').disabled = !on;
    $('btnFindExpired').disabled = !on;
    $('btnLoadApps').disabled = !on;
    $('appSearch').disabled = !on;
    $('status').textContent = status || (on ? 'Status: Connected' : 'Status: Disconnected');
    $('footerTenant').textContent = on
      ? `Tenant: ${status.replace(/^Status:\s*/, '')}`
      : 'Tenant: Not connected';
    if (!on) {
      selected = null;
      renderSelected();
      renderApps([]);
      $('secretText').value = '';
      $('btnCopySecret').disabled = true;
    }
  }

  function renderSelected() {
    if (!selected) {
      $('selectedApp').textContent = 'None';
      $('btnGenerate').disabled = true;
      $('btnDeleteExpired').disabled = true;
      $('btnAddAtr').disabled = true;
      return;
    }
    $('selectedApp').textContent = selected.displayName + (selected.endDate ? ` · expired ${new Date(selected.endDate).toLocaleDateString()}` : '');
    $('btnGenerate').disabled = false;
    $('btnDeleteExpired').disabled = appsMode !== 'expired';
    $('btnAddAtr').disabled = false;
  }

  function renderApps(apps) {
    const tbody = $('appsTable').querySelector('tbody');
    tbody.innerHTML = '';
    if (!apps.length) {
      const tr = document.createElement('tr');
      tr.innerHTML = '<td colspan="2" class="muted">No applications</td>';
      tbody.appendChild(tr);
      return;
    }
    for (const a of apps) {
      const tr = document.createElement('tr');
      if (selected && selected.applicationId === a.applicationId) tr.classList.add('selected');
      const detail = a.endDate
        ? `Oldest expired: ${new Date(a.endDate).toLocaleDateString()} (${a.expiredCount || 1})`
        : (a.appId || '');
      tr.innerHTML = `<td>${escapeHtml(a.displayName || '')}</td><td class="muted">${escapeHtml(detail)}</td>`;
      tr.addEventListener('click', () => {
        selected = a;
        renderSelected();
        [...tbody.querySelectorAll('tr')].forEach((r) => r.classList.remove('selected'));
        tr.classList.add('selected');
        $('secretText').value = '';
        $('btnCopySecret').disabled = true;
        setMsg('');
      });
      tbody.appendChild(tr);
    }
  }

  function escapeHtml(s) {
    return String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  async function loadTenants() {
    const data = await api('/api/tenants');
    const sel = $('tenantSelect');
    sel.innerHTML = '';
    for (const t of data.tenants || []) {
      const opt = document.createElement('option');
      opt.value = t.tenantId;
      opt.textContent = t.displayText || t.tenantId;
      sel.appendChild(opt);
    }
    log(`Loaded ${(data.tenants || []).length} tenant(s) from shared XOA store.`);
  }

  async function refreshStatus() {
    try {
      const s = await api('/api/status');
      if (s.connected) {
        const label = s.orgName ? `${s.orgName} (${s.tenantId})` : s.tenantId;
        setConnected(true, `Status: Connected · ${label}`);
      } else {
        setConnected(false);
      }
    } catch {
      setConnected(false);
    }
  }

  $('btnRefreshTenants').addEventListener('click', () => {
    loadTenants().catch((e) => { log(e.message); setMsg(e.message, false); });
  });

  $('btnConnect').addEventListener('click', async () => {
    try {
      setMsg('Connecting…');
      const tenantId = $('tenantSelect').value;
      if (!tenantId) throw new Error('Select a tenant');
      const data = await api('/api/connect', { method: 'POST', body: JSON.stringify({ tenantId }) });
      const label = data.orgName ? `${data.orgName} (${data.tenantId})` : data.tenantId;
      setConnected(true, `Status: Connected · ${label}`);
      setMsg('Connected.', true);
      log(`Connected to ${label}`);
    } catch (e) {
      setMsg(e.message, false);
      log(`Connect failed: ${e.message}`);
    }
  });

  $('btnDisconnect').addEventListener('click', async () => {
    try {
      await api('/api/disconnect', { method: 'POST', body: '{}' });
      setConnected(false);
      setMsg('Disconnected.');
      log('Disconnected.');
    } catch (e) {
      setMsg(e.message, false);
    }
  });

  $('btnFindExpired').addEventListener('click', async () => {
    try {
      setMsg('Finding expired secrets…');
      $('appsHint').textContent = 'Loading expired secrets…';
      const data = await api('/api/apps/expired');
      appsMode = 'expired';
      selected = null;
      renderSelected();
      renderApps(data.apps || []);
      $('appsHint').textContent = `Found ${(data.apps || []).length} application(s) with expired secrets. Click a row to select.`;
      setMsg(`Found ${(data.apps || []).length} app(s).`, true);
      log(`Expired secrets: ${(data.apps || []).length}`);
    } catch (e) {
      setMsg(e.message, false);
      log(e.message);
    }
  });

  async function loadAllApps() {
    const q = $('appSearch').value.trim();
    const qs = q ? `?q=${encodeURIComponent(q)}` : '';
    setMsg('Loading applications…');
    const data = await api('/api/apps' + qs);
    appsMode = 'all';
    selected = null;
    renderSelected();
    renderApps(data.apps || []);
    $('appsHint').textContent = `${(data.apps || []).length} application(s). Click a row to select.`;
    setMsg(`Loaded ${(data.apps || []).length} app(s).`, true);
  }

  $('btnLoadApps').addEventListener('click', () => {
    loadAllApps().catch((e) => { setMsg(e.message, false); log(e.message); });
  });

  let searchTimer = null;
  $('appSearch').addEventListener('input', () => {
    if (appsMode !== 'all') return;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      loadAllApps().catch((e) => setMsg(e.message, false));
    }, 300);
  });

  $('btnGenerate').addEventListener('click', async () => {
    if (!selected) return;
    try {
      setMsg('Generating secret…');
      const data = await api('/api/secrets/generate', {
        method: 'POST',
        body: JSON.stringify({ applicationId: selected.applicationId }),
      });
      $('secretText').value = data.secretText || '';
      $('btnCopySecret').disabled = !data.secretText;
      lastSecretDisplayName = data.displayName || defaultSecretDisplayName();
      refreshTicketNote(lastSecretDisplayName);
      setMsg(`Secret created (${data.displayName}). Copy it now; it is shown only once.`, true);
      log(`Generated secret for ${selected.displayName}: ${data.displayName}`);
    } catch (e) {
      setMsg(e.message, false);
      log(e.message);
    }
  });

  $('labUser').addEventListener('change', () => {
    setLabUserCookie($('labUser').value);
    fillLabUser($('labUser').value);
    refreshTicketNote();
  });
  $('btnRefreshTicket').addEventListener('click', () => {
    refreshTicketNote();
    setTicketMsg('Note refreshed (new greeting and signoff).', true);
  });
  $('btnCopyTicket').addEventListener('click', async () => {
    const t = $('ticketNote').value;
    if (!t.trim()) {
      setTicketMsg('Nothing to copy.', false);
      return;
    }
    try {
      await navigator.clipboard.writeText(t);
      setTicketMsg('Ticket note copied to clipboard.', true);
      log('Ticket note copied.');
    } catch {
      $('ticketNote').select();
      setTicketMsg('Select and copy manually (clipboard API blocked).', false);
    }
  });

  $('btnDeleteExpired').addEventListener('click', async () => {
    if (!selected) return;
    if (!confirm(`Delete oldest expired secret for "${selected.displayName}"?`)) return;
    try {
      setMsg('Deleting expired secret…');
      await api('/api/secrets/delete-expired', {
        method: 'POST',
        body: JSON.stringify({ applicationId: selected.applicationId }),
      });
      setMsg('Expired secret deleted.', true);
      log(`Deleted expired secret for ${selected.displayName}`);
      if (appsMode === 'expired') $('btnFindExpired').click();
    } catch (e) {
      setMsg(e.message, false);
      log(e.message);
    }
  });

  $('btnAddAtr').addEventListener('click', async () => {
    if (!selected) return;
    if (!confirm(`Add Barracuda XDR ATR permissions to "${selected.displayName}" and grant admin consent?`)) return;
    try {
      setMsg('Adding ATR permissions…');
      const data = await api('/api/atr/add', {
        method: 'POST',
        body: JSON.stringify({ applicationId: selected.applicationId }),
      });
      const parts = [];
      if ((data.permissionsAdded || []).length) parts.push('added: ' + data.permissionsAdded.join(', '));
      if ((data.consentGranted || []).length) parts.push('consent: ' + data.consentGranted.join(', '));
      if ((data.consentFailed || []).length) parts.push('consent failed: ' + data.consentFailed.join('; '));
      const ok = !(data.consentFailed || []).length;
      setMsg(parts.join(' · ') || 'Done.', ok);
      log(`ATR for ${selected.displayName}: ${parts.join(' · ') || 'ok'}`);
    } catch (e) {
      setMsg(e.message, false);
      log(e.message);
    }
  });

  $('btnCopySecret').addEventListener('click', async () => {
    const t = $('secretText').value;
    if (!t) return;
    try {
      await navigator.clipboard.writeText(t);
      setMsg('Secret copied to clipboard. Clear clipboard after pasting.', true);
    } catch {
      $('secretText').select();
      setMsg('Select and copy manually (clipboard API blocked).', false);
    }
  });

  const xdrLink = $('openXdrList');
  if (xdrLink) {
    xdrLink.addEventListener('click', (e) => {
      const w = window.open('/xdr', 'esr-xdr-list', 'width=1240,height=900,resizable=yes,scrollbars=yes');
      if (w) e.preventDefault();
    });
  }

  loadLabUsers().catch((e) => { $('nameSaved').textContent = e.message; });
  refreshTicketNote();

  loadTenants()
    .then(refreshStatus)
    .catch((e) => { log(e.message); setMsg(e.message, false); });
})();
