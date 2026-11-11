(() => {
  const $ = (id) => document.getElementById(id);
  let clients = [];
  let tenants = [];
  let editingId = null;
  let apps = [];
  let appsReady = true;
  let appsLoadedFor = '';
  let busy = false;
  let signingIn = false;
  let signInForClientId = null;

  function asArray(v) {
    if (Array.isArray(v)) return v.filter((x) => x != null);
    if (v == null) return [];
    return [v];
  }

  function escapeHtml(s) {
    return String(s ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function fmtDate(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return iso;
    return d.toLocaleDateString();
  }

  async function api(path, opts = {}) {
    let res;
    try {
      res = await fetch(path, {
        credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json', ...(opts.headers || {}) },
        ...opts,
      });
    } catch (e) {
      throw new Error('The server did not answer (' + (e.message || 'network') + '). Restart the web runner if this keeps happening.');
    }
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.error || res.statusText || 'Request failed');
    return data;
  }

  function isComplete(c) {
    if (!c || !c.applicationId || !c.latestSecretEnd) return false;
    const end = new Date(c.latestSecretEnd);
    if (Number.isNaN(end.getTime())) return false;
    const cutoff = new Date(2026, 10, 11, 23, 59, 59, 999);
    return end > cutoff;
  }

  function bucket(c) {
    if (isComplete(c)) return 'complete';
    if (c.status === 'error') return 'error';
    if (c.status === 'generated') return 'generated';
    if (!c.tenantId) return 'needs-tenant';
    if (!c.applicationId) return 'needs-app';
    return 'ready';
  }

  function secretLabel(c) {
    if (!c.applicationId) return '—';
    const active = Number(c.activeSecretCount) || 0;
    if (!c.latestSecretEnd) return c.secretCount ? `${c.secretCount} secret(s)` : 'No secret';
    const when = fmtDate(c.latestSecretEnd);
    if (active > 0) return `Valid until ${when}` + (active > 1 ? ` (${active} active)` : '');
    return `Expired ${when}`;
  }

  function tenantPeers(c) {
    if (!c || !c.tenantId) return c ? [c] : [];
    const peers = clients.filter((x) => x.tenantId === c.tenantId);
    return peers.length ? peers : [c];
  }

  function statusLabel(c) {
    if (isComplete(c)) return `Complete · valid until ${fmtDate(c.latestSecretEnd)}`;
    if (c.status === 'generated') {
      const when = c.generatedAt ? fmtDate(c.generatedAt) : '';
      const peers = tenantPeers(c);
      const shared = peers.length > 1 ? ' · one secret for every row on this tenant' : '';
      return `Generated ${when} ${c.generatedSecretName || ''}${shared}`.trim();
    }
    if (c.status === 'error') return c.lastError || 'Error';
    if (!c.tenantId) return c.matchDetail || 'Not in ESR';
    if (!c.applicationId) {
      if (c.appMatch === 'ambiguous' && c.lastError) return c.lastError;
      return 'Pick the Barracuda app';
    }
    const peers = tenantPeers(c);
    return peers.length > 1 ? `Ready to rotate · one app for ${peers.length} rows` : 'Ready to rotate';
  }

  function visibleClients() {
    const filter = $('filter').value;
    const q = $('q').value.trim().toLowerCase();
    return clients.filter((c) => {
      if (filter !== 'all' && bucket(c) !== filter) return false;
      if (!q) return true;
      const blob = [c.name, c.code, c.tenantName, c.appDisplayName, c.appId].join(' ').toLowerCase();
      return blob.includes(q);
    });
  }

  function render() {
    const counts = { all: clients.length, 'needs-tenant': 0, 'needs-app': 0, ready: 0, generated: 0, complete: 0, error: 0 };
    for (const c of clients) counts[bucket(c)] += 1;
    $('summary').textContent = `${counts.all} clients · ${counts['needs-tenant']} not in ESR · ${counts['needs-app']} need the Barracuda app · ${counts.ready} ready to rotate · ${counts.complete} complete · ${counts.generated} secret generated · ${counts.error} errors`;
    fillSignInClients();
    const rows = visibleClients();
    const tbody = $('listTable').querySelector('tbody');
    tbody.innerHTML = '';
    if (!rows.length) {
      const tr = document.createElement('tr');
      tr.innerHTML = '<td colspan="6" class="muted">No clients in this view.</td>';
      tbody.appendChild(tr);
      return;
    }
    for (const c of rows) {
      const tr = document.createElement('tr');
      if (c.status === 'generated') tr.classList.add('generated');
      if (isComplete(c)) tr.classList.add('complete');
      const tenantSub = c.tenantMatch && c.tenantMatch !== 'none' ? c.tenantMatch : (c.matchDetail || '');
      const peers = tenantPeers(c);
      const shareNote = peers.length > 1 ? `One app for all ${peers.length} rows` : '';
      tr.innerHTML = `
        <td>${escapeHtml(c.name)}${c.code ? `<span class="sub">${escapeHtml(c.code)}</span>` : ''}</td>
        <td>${escapeHtml(c.tenantName || '—')}${tenantSub ? `<span class="sub">${escapeHtml(tenantSub)}</span>` : ''}</td>
        <td>${escapeHtml(c.appDisplayName || '—')}${shareNote ? `<span class="sub">${escapeHtml(shareNote)}</span>` : (c.appId ? `<span class="sub">${escapeHtml(c.appId)}</span>` : '')}</td>
        <td>${escapeHtml(secretLabel(c))}</td>
        <td>${escapeHtml(statusLabel(c))}</td>
        <td class="actions"></td>`;
      const actions = tr.querySelector('.actions');
      const change = document.createElement('button');
      change.type = 'button';
      change.className = 'small';
      change.disabled = busy;
      if (!c.tenantId) {
        change.textContent = 'Add to ESR';
        change.className = 'small primary';
        change.addEventListener('click', () => addToEsr(c));
      } else if (!c.applicationId) {
        change.textContent = 'Pick Barracuda app';
        change.className = 'small primary';
        change.addEventListener('click', () => openEdit(c));
      } else {
        change.textContent = 'Change';
        change.addEventListener('click', () => openEdit(c));
      }
      const gen = document.createElement('button');
      gen.type = 'button';
      gen.className = 'small success';
      gen.textContent = 'Generate';
      gen.disabled = busy || !c.tenantId || !c.applicationId;
      gen.title = peers.length > 1
        ? 'Create one new secret for every row on this tenant, then remove the old secrets.'
        : 'Create a new secret, then remove the old secrets so they stop working.';
      gen.addEventListener('click', () => generate(c));
      const remove = document.createElement('button');
      remove.type = 'button';
      remove.className = 'small';
      remove.textContent = 'Remove';
      remove.disabled = busy;
      remove.addEventListener('click', () => removeClient(c));
      if (!c.tenantId) {
        const choose = document.createElement('button');
        choose.type = 'button';
        choose.className = 'small';
        choose.textContent = 'Choose existing';
        choose.disabled = busy;
        choose.addEventListener('click', () => openEdit(c));
        actions.append(change, choose, remove);
      } else if (!c.applicationId) {
        actions.append(change, remove);
      } else {
        actions.append(gen, change, remove);
      }
      tbody.appendChild(tr);
    }
  }

  function replaceClient(updated) {
    if (!updated || !updated.id) return;
    const i = clients.findIndex((c) => c.id === updated.id);
    if (i >= 0) clients[i] = updated;
    else clients.push(updated);
  }

  async function load() {
    const data = await api('/api/xdr/list');
    clients = asArray(data.clients);
    tenants = asArray(data.tenants);
    render();
  }

  function fillSelect(select, items, getValue, getLabel, selected) {
    const prev = selected != null ? selected : select.value;
    select.innerHTML = '';
    const blank = document.createElement('option');
    blank.value = '';
    blank.textContent = '(none)';
    select.appendChild(blank);
    for (const item of items) {
      const opt = document.createElement('option');
      opt.value = getValue(item);
      opt.textContent = getLabel(item);
      select.appendChild(opt);
    }
    select.value = [...select.options].some((o) => o.value === prev) ? prev : '';
  }

  function filteredTenants() {
    const q = $('editTenantSearch').value.trim().toLowerCase();
    return tenants.filter((t) => !q || `${t.displayName || ''} ${t.displayText || ''} ${t.tenantId || ''}`.toLowerCase().includes(q));
  }

  function filteredApps() {
    const q = $('editAppSearch').value.trim().toLowerCase();
    return apps.filter((a) => !q || `${a.displayName || ''} ${a.appId || ''}`.toLowerCase().includes(q));
  }

  function appOptionLabel(a) {
    const mark = a.suggested ? '★ ' : '';
    let secret = 'no secret';
    if (a.latestSecretEnd) {
      secret = (Number(a.activeSecretCount) > 0 ? 'valid until ' : 'expired ') + fmtDate(a.latestSecretEnd);
    }
    return `${mark}${a.displayName} — ${secret}`;
  }

  function renderTenantSelect(selected) {
    fillSelect($('editTenant'), filteredTenants(), (t) => t.tenantId, (t) => t.displayText || t.displayName || t.tenantId, selected);
  }

  function renderAppSelect(selected) {
    fillSelect($('editApp'), filteredApps(), (a) => a.applicationId, appOptionLabel, selected);
  }

  async function loadApps(tenantId, selectedApp) {
    apps = [];
    renderAppSelect(selectedApp || '');
    if (!tenantId) {
      appsReady = true;
      appsLoadedFor = '';
      return;
    }
    appsReady = false;
    appsLoadedFor = '';
    $('editSave').disabled = true;
    $('editHint').textContent = 'Loading app registrations…';
    try {
      const data = await api('/api/xdr/apps?tenantId=' + encodeURIComponent(tenantId));
      apps = asArray(data.apps);
      renderAppSelect(selectedApp || '');
      const suggested = apps.filter((a) => a.suggested).length;
      const editing = clients.find((c) => c.id === editingId);
      const peerCount = editing && editing.tenantId ? tenantPeers(editing).length : 0;
      const share = peerCount > 1 ? ` Saving applies to all ${peerCount} rows for this tenant.` : '';
      $('editHint').textContent = (suggested
        ? `${apps.length} apps. ${suggested} look like Barracuda XDR (marked ★). Pick any app, or leave blank to clear.`
        : `${apps.length} apps. None auto-matched Barracuda XDR. Pick the registration to use.`) + share;
      appsLoadedFor = tenantId;
    } finally {
      appsReady = true;
      $('editSave').disabled = false;
    }
  }

  function openEdit(client) {
    editingId = client ? client.id : null;
    $('editTitle').textContent = client ? 'Set tenant and app' : 'Add client';
    $('editName').value = client ? client.name : '';
    $('editCode').textContent = client && client.code ? `Code: ${client.code}` : '';
    $('editAppId').value = '';
    $('editTenantSearch').value = '';
    $('editAppSearch').value = '';
    apps = [];
    appsLoadedFor = '';
    renderTenantSelect(client ? client.tenantId : '');
    renderAppSelect(client ? client.applicationId : '');
    if (client && client.applicationId && client.appDisplayName) {
      const opt = document.createElement('option');
      opt.value = client.applicationId;
      opt.textContent = client.appDisplayName;
      if (![...$('editApp').options].some((o) => o.value === client.applicationId)) {
        $('editApp').appendChild(opt);
        $('editApp').value = client.applicationId;
      }
    }
    const peerCount = client && client.tenantId ? tenantPeers(client).length : 0;
    $('editHint').textContent = peerCount > 1
      ? `Pick the Barracuda app once. It is saved on all ${peerCount} rows for this tenant.`
      : 'Pick the tenant, then pick an app or paste its application (client) id. Leave both blank to clear the app.';
    $('editDialog').showModal();
    if (client && client.tenantId) {
      loadApps(client.tenantId, client.applicationId).catch((e) => { $('editHint').textContent = e.message; });
    }
  }

  async function saveEdit() {
    const name = $('editName').value.trim();
    if (!name) { $('editHint').textContent = 'Client name is required.'; return; }
    const tenantId = $('editTenant').value;
    const pasted = $('editAppId').value.trim();
    if (!appsReady && !pasted) {
      $('editHint').textContent = 'App registrations are still loading.';
      return;
    }
    if (tenantId && !pasted && appsLoadedFor !== tenantId) {
      $('editHint').textContent = 'The app list did not load. Wait, or paste an app id.';
      return;
    }
    const applicationId = pasted || $('editApp').value;
    const body = { name, tenantId };
    if (pasted || (tenantId && appsLoadedFor === tenantId)) body.applicationId = applicationId;
    $('editSave').disabled = true;
    try {
      if (!editingId) {
        const created = await api('/api/xdr/client', {
          method: 'POST',
          body: JSON.stringify(body),
        });
        clients = asArray(created.clients);
      } else {
        body.id = editingId;
        const updated = await api('/api/xdr/client/update', {
          method: 'POST',
          body: JSON.stringify(body),
        });
        clients = asArray(updated.clients);
      }
      $('editDialog').close();
      render();
    } catch (e) {
      $('editHint').textContent = e.message;
    } finally {
      $('editSave').disabled = false;
    }
  }

  async function generate(c) {
    const peers = tenantPeers(c);
    const already = peers.filter((x) => x.status === 'generated' && x.applicationId === c.applicationId);
    let extra = ' After the new secret is created, the old secrets are removed so they stop working.';
    if (Number(c.activeSecretCount) >= 2) {
      extra += ' This app already has 2 secrets, so the oldest is removed first to make room.';
    }
    if (peers.length > 1) {
      extra += ` One new secret covers all ${peers.length} rows: ${peers.map((p) => p.name).join(', ')}.`;
    }
    if (isComplete(c)) {
      extra += ' This row is already complete. This adds another secret.';
    }
    if (Number(c.activeSecretCount) >= 2) {
      extra += ' This app already has 2 active secrets. Entra may reject another one.';
    }
    if (already.length && !isComplete(c)) {
      extra += ' A secret was already generated for this app. This creates another one.';
    }
    const who = peers.length > 1 ? peers[0].tenantName || c.tenantName || c.name : c.name;
    if (!confirm(`Create a new 1-year secret on "${c.appDisplayName}" for ${who}?${extra}`)) return;
    if ($('secretText').value && !confirm('A secret is still showing on this page. Generate another and replace it?')) return;
    busy = true;
    $('progress').textContent = `Generating secret for ${c.name}…`;
    render();
    try {
      const data = await api('/api/xdr/generate', { method: 'POST', body: JSON.stringify({ id: c.id }) });
      if (data.clients) clients = asArray(data.clients);
      else replaceClient(data.client);
      const names = peers.map((p) => p.name).join(', ');
      $('secretFor').textContent = `${names} · ${data.client && data.client.appDisplayName ? data.client.appDisplayName : c.appDisplayName} · ${data.displayName || ''}`;
      $('secretText').value = data.secretText || '';
      $('secretPanel').hidden = false;
      $('secretText').focus();
      $('secretText').select();
      $('progress').textContent = data.warning
        ? `${data.warning} Copy the new secret now.`
        : (peers.length > 1
          ? `One new secret for ${peers.length} rows. The old secrets were removed. Copy it, add it in Barracuda once, then test.`
          : `Secret created for ${c.name}. The old secret was removed. Copy it, then add and test it in Barracuda.`);
    } catch (e) {
      $('progress').textContent = e.message;
      try { await load(); } catch { /* keep the error text */ }
    } finally {
      busy = false;
      render();
    }
  }

  async function removeClient(c) {
    if (!confirm(`Remove ${c.name} from the rotation list? This does not change Entra.`)) return;
    const data = await api('/api/xdr/client/remove', { method: 'POST', body: JSON.stringify({ id: c.id }) });
    clients = asArray(data.clients);
    render();
  }

  function matchRepresentatives() {
    const byTenant = new Map();
    for (const c of clients) {
      if (!c.tenantId) continue;
      const prev = byTenant.get(c.tenantId);
      if (!prev || (!prev.applicationId && c.applicationId)) byTenant.set(c.tenantId, c);
    }
    return [...byTenant.values()];
  }

  async function matchApps() {
    const todo = matchRepresentatives();
    if (!todo.length) { $('progress').textContent = 'No clients have a tenant yet.'; return; }
    busy = true;
    render();
    const localErrors = new Map();
    let n = 0;
    for (const c of todo) {
      n += 1;
      $('progress').textContent = `Matching apps ${n} of ${todo.length}: ${c.tenantName || c.name}`;
      try {
        const data = await api('/api/xdr/match-app', { method: 'POST', body: JSON.stringify({ id: c.id }) });
        localErrors.delete(c.id);
        if (data.clients) clients = asArray(data.clients);
        else replaceClient(data.client);
        for (const [id, message] of localErrors) {
          const row = clients.find((x) => x.id === id);
          if (row) {
            row.status = 'error';
            row.lastError = message;
          }
        }
      } catch (e) {
        localErrors.set(c.id, e.message);
        const cur = clients.find((x) => x.id === c.id);
        if (cur) {
          cur.status = 'error';
          cur.lastError = e.message;
        }
      }
      render();
    }
    busy = false;
    $('progress').textContent = `App match finished for ${todo.length} tenant(s). Rows you set yourself were kept.`;
    render();
  }

  $('filter').addEventListener('change', render);
  $('q').addEventListener('input', render);
  $('btnAdd').addEventListener('click', () => openEdit(null));
  $('editCancel').addEventListener('click', () => $('editDialog').close());
  $('editSave').addEventListener('click', () => saveEdit());
  $('editTenantSearch').addEventListener('input', () => renderTenantSelect($('editTenant').value));
  $('editAppSearch').addEventListener('input', () => renderAppSelect($('editApp').value));
  $('editTenant').addEventListener('change', () => {
    loadApps($('editTenant').value, '').catch((e) => { $('editHint').textContent = e.message; });
  });
  $('btnLoadApps').addEventListener('click', () => {
    loadApps($('editTenant').value, $('editApp').value).catch((e) => { $('editHint').textContent = e.message; });
  });
  $('btnHideSecret').addEventListener('click', () => {
    $('secretText').value = '';
    $('secretPanel').hidden = true;
  });
  $('btnCopySecret').addEventListener('click', async () => {
    const t = $('secretText').value;
    if (!t) return;
    try {
      await navigator.clipboard.writeText(t);
      $('progress').textContent = 'Secret copied. Clear the clipboard after you paste it into Barracuda.';
    } catch {
      $('secretText').select();
      $('progress').textContent = 'Clipboard blocked. Select the secret and copy it manually.';
    }
  });
  $('btnMatchTenants').addEventListener('click', async () => {
    $('progress').textContent = 'Matching tenants…';
    try {
      const data = await api('/api/xdr/rematch-tenants', { method: 'POST', body: '{}' });
      clients = asArray(data.clients);
      $('progress').textContent = 'Tenant match updated. Clients you set yourself were left alone.';
      render();
    } catch (e) {
      $('progress').textContent = e.message;
    }
  });
  $('btnMatchApps').addEventListener('click', () => matchApps().catch((e) => { $('progress').textContent = e.message; busy = false; render(); }));
  $('btnReloadSeed').addEventListener('click', async () => {
    try {
      const data = await api('/api/xdr/reload-seed', { method: 'POST', body: '{}' });
      clients = asArray(data.clients);
      $('progress').textContent = data.added ? `Added ${data.added} spreadsheet client(s).` : 'Spreadsheet clients are already on the list.';
      render();
    } catch (e) {
      $('progress').textContent = e.message;
    }
  });
  $('btnImport').addEventListener('click', async () => {
    const text = $('paste').value;
    if (!text.trim()) return;
    try {
      const data = await api('/api/xdr/import', { method: 'POST', body: JSON.stringify({ text }) });
      clients = asArray(data.clients);
      $('paste').value = '';
      const skipped = asArray(data.skipped);
      $('progress').textContent = `Added ${data.added}. Skipped ${skipped.length} already on the list.`;
      render();
    } catch (e) {
      $('progress').textContent = e.message;
    }
  });

  let graphPoll = null;

  function fillSignInClients() {
    const sel = $('signInClient');
    if (!sel) return;
    const prev = sel.value;
    const byName = (a, b) => String(a.name).localeCompare(String(b.name));
    const groups = [
      ['Not in ESR', clients.filter((c) => !c.tenantId).sort(byName)],
      ['Already in ESR', clients.filter((c) => c.tenantId).sort(byName)],
    ];
    sel.innerHTML = '';
    const blank = document.createElement('option');
    blank.value = '';
    blank.textContent = 'Select a client';
    sel.appendChild(blank);
    for (const [label, rows] of groups) {
      if (!rows.length) continue;
      const group = document.createElement('optgroup');
      group.label = label;
      for (const c of rows) {
        const opt = document.createElement('option');
        opt.value = c.id;
        opt.textContent = c.tenantName ? `${c.name} — ${c.tenantName}` : c.name;
        group.appendChild(opt);
      }
      sel.appendChild(group);
    }
    if ([...sel.options].some((o) => o.value === prev)) sel.value = prev;
  }

  function selectedSignInClient() {
    const sel = $('signInClient');
    if (!sel || !sel.value) return null;
    return clients.find((c) => c.id === sel.value) || null;
  }

  function setSignInBusy(on) {
    const changed = signingIn !== on;
    signingIn = on;
    $('btnCreateApp').disabled = on;
    $('btnUpdateApp').disabled = on;
    if (changed) render();
  }

  let deviceLoginWindow = null;

  function deviceLoginUrl(data) {
    return (data && data.deviceUrl) || 'https://login.microsoft.com/device';
  }

  function openDeviceLoginBlank() {
    deviceLoginWindow = window.open('about:blank', 'esr-device-login');
    return deviceLoginWindow;
  }

  function goToDeviceLogin(url) {
    const target = url || 'https://login.microsoft.com/device';
    if (deviceLoginWindow && !deviceLoginWindow.closed) {
      deviceLoginWindow.location = target;
      try { deviceLoginWindow.focus(); } catch { /* the page can still be used from the banner */ }
      return true;
    }
    deviceLoginWindow = window.open(target, 'esr-device-login');
    return !!(deviceLoginWindow && !deviceLoginWindow.closed);
  }

  function closeDeviceLogin() {
    if (deviceLoginWindow && !deviceLoginWindow.closed) {
      try { deviceLoginWindow.close(); } catch { /* leave it if the browser refuses */ }
    }
    deviceLoginWindow = null;
  }

  async function copyDeviceCode(code) {
    const text = String(code || '').trim();
    if (!text) return false;
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch {
      try {
        const box = document.createElement('textarea');
        box.value = text;
        box.setAttribute('readonly', '');
        box.style.position = 'fixed';
        box.style.left = '-9999px';
        document.body.appendChild(box);
        box.select();
        const ok = document.execCommand('copy');
        box.remove();
        return ok;
      } catch {
        return false;
      }
    }
  }

  function showDevice(data) {
    const banner = $('deviceBanner');
    if (!data || !data.deviceCode) {
      banner.hidden = true;
      return;
    }
    banner.hidden = false;
    const codeEl = $('deviceCode');
    codeEl.textContent = data.deviceCode;
    codeEl.title = 'Click to copy the code';
    codeEl.style.cursor = 'pointer';
    const url = data.deviceUrl || 'https://login.microsoft.com/device';
    const link = $('deviceUrl');
    link.href = url;
    link.textContent = url.replace(/^https?:\/\//, '');
    $('deviceStatus').textContent = data.message || 'Waiting for that admin to finish sign-in.';
  }

  async function presentDeviceLogin(data) {
    showDevice(data);
    if (!data || !data.deviceCode) {
      closeDeviceLogin();
      return;
    }
    const opened = goToDeviceLogin(deviceLoginUrl(data));
    const copied = await copyDeviceCode(data.deviceCode);
    if (opened && copied) {
      $('deviceStatus').textContent = 'Login page opened. The code is on the clipboard — paste it there.';
    } else if (opened) {
      $('deviceStatus').textContent = 'Login page opened. Select the code above and paste it there.';
    } else if (copied) {
      $('deviceStatus').textContent = 'The code is on the clipboard. Open the login link above and paste it.';
    } else {
      $('deviceStatus').textContent = 'Open the login link above and copy the code into it.';
    }
  }

  async function finishGraphJob(data) {
    if (graphPoll) {
      clearInterval(graphPoll);
      graphPoll = null;
    }
    setSignInBusy(false);
    const msg = $('sharedMsg');
    const result = data && data.result;
    const clientId = signInForClientId;
    signInForClientId = null;
    if (result && result.wcmSaved) {
      $('deviceBanner').hidden = true;
      msg.className = 'ok';
      const name = result.displayName || result.tenantId;
      if (result.tenantId) $('sharedTenantId').value = result.tenantId;
      if (result.clientId) $('sharedClientId').value = result.clientId;
      if (result.displayName) $('sharedTenantName').value = result.displayName;
      try {
        const list = await api('/api/tenants');
        tenants = asArray(list.tenants);
      } catch { /* the row update below still has the new tenant id */ }
      if (clientId && result.tenantId) {
        try {
          const updated = await api('/api/xdr/client/update', {
            method: 'POST',
            body: JSON.stringify({ id: clientId, tenantId: result.tenantId }),
          });
          clients = asArray(updated.clients);
          let row = clients.find((c) => c.id === clientId);
          try {
            const matched = await api('/api/xdr/match-app', { method: 'POST', body: JSON.stringify({ id: clientId }) });
            if (matched.clients) clients = asArray(matched.clients);
            else replaceClient(matched.client);
            row = clients.find((c) => c.id === clientId) || row;
          } catch (e) {
            if (row) row.lastError = e.message;
          }
          render();
          const label = row ? row.name : name;
          if (row && row.applicationId) {
            msg.textContent = `${name} is on ${label}. Generate the secret, copy it, then add it in Barracuda.`;
          } else {
            msg.textContent = `${name} is on ${label}. Pick the Barracuda app, then Generate.`;
            if (row) openEdit(row);
          }
        } catch (e) {
          msg.className = 'err';
          msg.textContent = `App saved for ${name}, but the row was not updated. ${e.message}`;
        }
        return;
      }
      msg.textContent = `${result.updated ? 'Updated' : 'Created'} ${name}. Choose it on the client row.`;
      render();
      return;
    }
    showDevice(data);
    msg.className = 'err';
    msg.textContent = (result && (result.scriptError || result.wcmError)) || (data && data.message) || 'Sign-in ended before the app was saved.';
  }

  function watchGraphJob() {
    if (graphPoll) return;
    graphPoll = setInterval(() => { pollGraphJob(); }, 2500);
  }

  async function pollGraphJob() {
    try {
      const data = await api('/api/graph-app/job');
      if (data.running) {
        setSignInBusy(true);
        showDevice(data);
        return;
      }
      if (graphPoll) {
        clearInterval(graphPoll);
        graphPoll = null;
      }
      finishGraphJob(data);
    } catch (e) {
      if (graphPoll) {
        clearInterval(graphPoll);
        graphPoll = null;
      }
      setSignInBusy(false);
      $('sharedMsg').className = 'err';
      $('sharedMsg').textContent = e.message;
    }
  }

  function addToEsr(c) {
    const sel = $('signInClient');
    if (sel) sel.value = c.id;
    $('sharedTenantId').value = '';
    const card = $('sharedCard');
    if (card) card.scrollIntoView({ behavior: 'smooth', block: 'start' });
    const msg = $('sharedMsg');
    msg.className = 'muted';
    msg.textContent = `Selected ${c.name}. Click Sign in and create app when you are ready.`;
  }

  async function startGraphApp(update, client) {
    if (!client) {
      const msg = $('sharedMsg');
      msg.className = 'err';
      msg.textContent = 'Select a client first.';
      return;
    }
    openDeviceLoginBlank();
    const previous = signInForClientId;
    signInForClientId = client ? client.id : null;
    const msg = $('sharedMsg');
    msg.className = 'muted';
    msg.textContent = client
      ? `Starting sign-in for ${client.name}. Use the customer's Entra admin.`
      : (update ? 'Starting update sign-in…' : 'Starting create sign-in…');
    setSignInBusy(true);
    try {
      const data = await api('/api/graph-app/sign-in', {
        method: 'POST',
        body: JSON.stringify({
          tenantId: $('sharedTenantId').value.trim(),
          update: !!update,
        }),
      });
      await presentDeviceLogin(data);
      if (data.running) {
        if (data.alreadyRunning) signInForClientId = previous;
        const hint = $('deviceStatus').textContent;
        msg.textContent = data.alreadyRunning
          ? hint
          : (client
            ? `${hint} This row updates when sign-in for ${client.name} finishes.`
            : `${hint} This page updates when sign-in finishes.`);
        watchGraphJob();
        return;
      }
      closeDeviceLogin();
      finishGraphJob(data);
    } catch (e) {
      closeDeviceLogin();
      signInForClientId = null;
      setSignInBusy(false);
      msg.className = 'err';
      msg.textContent = e.message;
    }
  }

  function hideDevice() {
    $('deviceBanner').hidden = true;
    $('deviceCode').textContent = '';
    $('deviceStatus').textContent = '';
  }

  async function cancelSignIn() {
    if (graphPoll) {
      clearInterval(graphPoll);
      graphPoll = null;
    }
    try {
      await api('/api/graph-app/cancel', { method: 'POST', body: '{}' });
    } catch { /* hide the code even if the leftover process is already gone */ }
    hideDevice();
    closeDeviceLogin();
    signInForClientId = null;
    const msg = $('sharedMsg');
    msg.className = 'muted';
    msg.textContent = '';
    setSignInBusy(false);
  }

  $('deviceCode').addEventListener('click', async () => {
    const code = $('deviceCode').textContent.trim();
    const copied = await copyDeviceCode(code);
    $('deviceStatus').textContent = copied ? 'Code copied.' : 'Select the code above and copy it.';
  });

  $('btnCancelSignIn').addEventListener('click', () => cancelSignIn());
  $('btnCreateApp').addEventListener('click', () => {
    const client = selectedSignInClient();
    if (!client) {
      $('sharedMsg').className = 'err';
      $('sharedMsg').textContent = 'Select a client first.';
      return;
    }
    $('sharedTenantId').value = '';
    startGraphApp(false, client);
  });
  $('btnUpdateApp').addEventListener('click', () => {
    const client = selectedSignInClient();
    const msg = $('sharedMsg');
    if (!client) {
      msg.className = 'err';
      msg.textContent = 'Select a client first.';
      return;
    }
    if (!client.tenantId) {
      msg.className = 'err';
      msg.textContent = `${client.name} is not in ESR yet. Use Sign in and create app.`;
      return;
    }
    $('sharedTenantId').value = client.tenantId;
    startGraphApp(true, client);
  });
  api('/api/graph-app/job').then((data) => {
    if (!data.running) return;
    setSignInBusy(true);
    showDevice(data);
    $('sharedMsg').textContent = 'A sign-in is already waiting. Use the code above.';
    watchGraphJob();
  }).catch(() => {});

  $('btnSaveShared').addEventListener('click', async () => {
    const msg = $('sharedMsg');
    msg.className = 'muted';
    msg.textContent = 'Saving shared app…';
    $('btnSaveShared').disabled = true;
    try {
      const data = await api('/api/tenants/shared', {
        method: 'POST',
        body: JSON.stringify({
          tenantId: $('sharedTenantId').value.trim(),
          displayName: $('sharedTenantName').value.trim(),
          clientId: $('sharedClientId').value.trim(),
          clientSecret: $('sharedSecret').value,
        }),
      });
      $('sharedSecret').value = '';
      if (Array.isArray(data.tenants) || data.tenants) tenants = asArray(data.tenants);
      const label = data.displayName || data.tenantId;
      msg.className = data.tokenOk ? 'ok' : 'err';
      msg.textContent = data.tokenOk
        ? `Saved ${label}. XOA can use this app.`
        : `Saved ${label}. ${data.warning || 'Graph did not issue a token yet.'}`;
    } catch (e) {
      msg.className = 'err';
      msg.textContent = e.message;
    } finally {
      $('btnSaveShared').disabled = false;
    }
  });

  load().catch((e) => { $('progress').textContent = e.message; });
})();
