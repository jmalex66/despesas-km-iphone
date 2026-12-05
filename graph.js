// Login Microsoft (OAuth2 + PKCE, navegador do sistema) e chamadas ao Microsoft Graph (OneDrive + Outlook)
const MS = (() => {
  const C = window.APP_CONFIG;
  const AUTH = `https://login.microsoftonline.com/${C.tenant}/oauth2/v2.0`;
  const SCOPES = 'openid profile offline_access User.Read Files.ReadWrite Mail.ReadWrite Mail.Send';
  const G = 'https://graph.microsoft.com/v1.0';
  const CE = window.capacitorExports || {};
  const Cap = CE.Capacitor || window.Capacitor;
  const native = !!(Cap && Cap.isNativePlatform && Cap.isNativePlatform());
  const reg = n => (CE.registerPlugin || Cap.registerPlugin)(n);
  const P = native ? reg('Preferences') : null;
  const Browser = native ? reg('Browser') : null;
  const AppP = native ? reg('App') : null;
  const Http = native ? (CE.CapacitorHttp || (Cap.Plugins && Cap.Plugins.CapacitorHttp)) : null;

  const store = {
    async get(k) { if (P) { const r = await P.get({ key: k }); return r.value ? JSON.parse(r.value) : null; } try { return JSON.parse(localStorage.getItem(k)); } catch (_) { return null; } },
    async set(k, v) { const s = JSON.stringify(v); if (P) return P.set({ key: k, value: s }); try { localStorage.setItem(k, s); } catch (_) {} },
    async del(k) { if (P) return P.remove({ key: k }); try { localStorage.removeItem(k); } catch (_) {} },
  };

  const b64url = buf => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  const rand = n => b64url(crypto.getRandomValues(new Uint8Array(n)));

  let tok = null, onLogin = null;

  async function tokenRequest(params) {
    const body = Object.entries({ client_id: C.clientId, ...params }).map(([k, v]) => encodeURIComponent(k) + '=' + encodeURIComponent(v)).join('&');
    let data, status;
    if (Http) { // pedido nativo (sem cabeçalho Origin), exigido pela Microsoft para apps móveis
      const r = await Http.request({ url: AUTH + '/token', method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, data: body });
      data = typeof r.data === 'string' ? JSON.parse(r.data) : r.data; status = r.status;
    } else {
      const r = await fetch(AUTH + '/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body });
      data = await r.json(); status = r.status;
    }
    if (status >= 400 || !data.access_token) throw new Error(data.error_description || data.error || ('Erro ' + status));
    tok = { access: data.access_token, refresh: data.refresh_token || (tok && tok.refresh), exp: Date.now() + (data.expires_in - 120) * 1000 };
    await store.set('tok', tok);
    return tok;
  }

  async function login() {
    const verifier = rand(48), state = rand(16);
    const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
    await store.set('pkce', { verifier, state });
    const url = AUTH + '/authorize?' + new URLSearchParams({
      client_id: C.clientId, response_type: 'code', redirect_uri: C.redirect, response_mode: 'query',
      scope: SCOPES, state, code_challenge: challenge, code_challenge_method: 'S256', prompt: 'select_account'
    });
    if (Browser) await Browser.open({ url }); else location.href = url;
  }

  async function handleRedirect(url) {
    if (!url || !url.startsWith(C.redirect)) return false;
    const q = new URLSearchParams(url.split('?')[1] || '');
    try { if (Browser) await Browser.close(); } catch (_) {}
    const pk = await store.get('pkce');
    if (q.get('error')) throw new Error(q.get('error_description') || q.get('error'));
    if (!pk || q.get('state') !== pk.state) throw new Error('Pedido de login inválido — tente de novo.');
    await tokenRequest({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: C.redirect, code_verifier: pk.verifier, scope: SCOPES });
    await store.del('pkce');
    if (onLogin) onLogin();
    return true;
  }

  async function init(cb) {
    onLogin = cb;
    tok = await store.get('tok');
    if (AppP) {
      AppP.addListener('appUrlOpen', ev => handleRedirect(ev.url).catch(e => window.dispatchEvent(new CustomEvent('ms-erro', { detail: e.message }))));
      try { const l = await AppP.getLaunchUrl(); if (l && l.url) await handleRedirect(l.url); } catch (_) {}
    }
    return !!(tok && tok.refresh);
  }

  async function access() {
    if (!tok) throw Object.assign(new Error('Sessão terminada'), { code: 'login' });
    if (Date.now() < tok.exp) return tok.access;
    try { await tokenRequest({ grant_type: 'refresh_token', refresh_token: tok.refresh, scope: SCOPES }); }
    catch (e) { if (/invalid_grant|AADSTS700082|AADSTS50173|interaction_required/i.test(e.message)) { tok = null; await store.del('tok'); throw Object.assign(new Error(typeof t==='function'?t('Sessão expirada — entre de novo.'):'Sessão expirada — entre de novo.'), { code: 'login' }); } throw e; }
    return tok.access;
  }

  async function logout() { tok = null; await store.del('tok'); }

  async function api(path, opt = {}) {
    const headers = Object.assign({ Authorization: 'Bearer ' + await access() }, opt.headers || {});
    let body = opt.body;
    if (opt.json !== undefined) { body = JSON.stringify(opt.json); headers['Content-Type'] = 'application/json'; }
    const r = await fetch(path.startsWith('http') ? path : G + path, { method: opt.method || 'GET', headers, body });
    if (r.status === 401 && !opt._retry) { tok.exp = 0; return api(path, { ...opt, _retry: true }); }
    if (opt.raw) return r;
    if (!r.ok) {
      let msg = 'Erro ' + r.status; try { const j = await r.json(); msg = (j.error && j.error.message) || msg; } catch (_) {}
      throw Object.assign(new Error(msg), { status: r.status });
    }
    if (r.status === 204) return null;
    const ct = r.headers.get('content-type') || '';
    return ct.includes('json') ? r.json() : r.arrayBuffer();
  }

  const enc = p => p.split('/').filter(Boolean).map(encodeURIComponent).join('/');
  const drive = {
    item: p => api(`/me/drive/root:/${enc(p)}`),
    async getJson(p) { // devolve {data, etag} ou null se não existe
      const r = await api(`/me/drive/root:/${enc(p)}:/content`, { raw: true });
      if (r.status === 404) return null;
      if (!r.ok) throw Object.assign(new Error('Erro ' + r.status + ' a ler dados'), { status: r.status });
      const meta = await api(`/me/drive/root:/${enc(p)}?$select=eTag`);
      return { data: await r.json(), etag: meta.eTag };
    },
    async putJson(p, obj, etag) {
      const headers = { 'Content-Type': 'application/json' };
      if (etag) headers['If-Match'] = etag;
      const r = await api(`/me/drive/root:/${enc(p)}:/content`, { method: 'PUT', body: JSON.stringify(obj), headers, raw: true });
      if (r.status === 412 || r.status === 409) return { conflict: true };
      if (!r.ok) throw Object.assign(new Error('Erro ' + r.status + ' a gravar dados'), { status: r.status });
      const j = await r.json(); return { etag: j.eTag };
    },
    async put(p, data, type, conflict = 'replace') {
      const size = data.byteLength || data.size || 0;
      if (size < 4 * 1024 * 1024) {
        return api(`/me/drive/root:/${enc(p)}:/content?@microsoft.graph.conflictBehavior=${conflict}`, { method: 'PUT', body: data, headers: { 'Content-Type': type || 'application/octet-stream' } });
      }
      const s = await api(`/me/drive/root:/${enc(p)}:/createUploadSession`, { method: 'POST', json: { item: { '@microsoft.graph.conflictBehavior': conflict } } });
      return uploadChunks(s.uploadUrl, data, 320 * 1024 * 10);
    },
    async downloadUrl(p) { const it = await api(`/me/drive/root:/${enc(p)}?$select=id,@microsoft.graph.downloadUrl`); return it['@microsoft.graph.downloadUrl']; },
    async bytes(p) { const u = await drive.downloadUrl(p); const r = await fetch(u); if (!r.ok) throw new Error('Erro ' + r.status); return new Uint8Array(await r.arrayBuffer()); },
    async thumb(p) { const it = await api(`/me/drive/root:/${enc(p)}?$expand=thumbnails`); const t = it.thumbnails && it.thumbnails[0]; return t ? (t.medium || t.small).url : null; },
    del: p => api(`/me/drive/root:/${enc(p)}`, { method: 'DELETE' }).catch(e => { if (e.status !== 404) throw e; }),
    async findFolder(name) {
      const r = await api(`/me/drive/root/search(q='${encodeURIComponent(name.replace(/'/g, "''"))}')?$select=name,folder,parentReference&$top=50`);
      const f = (r.value || []).filter(i => i.folder && i.name.toLowerCase() === name.toLowerCase());
      if (!f.length) return null;
      const pr = f[0].parentReference && f[0].parentReference.path || '';
      const base = decodeURIComponent(pr.replace(/^\/drive\/root:?/, '')).replace(/^\/+/, '');
      return (base ? base + '/' : '') + f[0].name;
    },
  };

  async function uploadChunks(url, data, chunk) {
    const u8 = data instanceof Uint8Array ? data : new Uint8Array(data instanceof Blob ? await data.arrayBuffer() : data);
    let last;
    for (let i = 0; i < u8.length; i += chunk) {
      const part = u8.subarray(i, Math.min(i + chunk, u8.length));
      const r = await fetch(url, { method: 'PUT', headers: { 'Content-Range': `bytes ${i}-${i + part.length - 1}/${u8.length}` }, body: part });
      if (!r.ok && r.status !== 202) throw new Error('Erro ' + r.status + ' no envio do ficheiro');
      last = r.status === 202 ? null : await r.json().catch(() => null);
    }
    return last;
  }

  const toB64 = u8 => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };

  // Cria a mensagem no Outlook com anexos; envia se enviar=true (senão fica em Rascunhos)
  async function mail({ to, subject, html, files, enviar }) {
    const msg = await api('/me/messages', { method: 'POST', json: { subject, body: { contentType: 'HTML', content: html }, toRecipients: to.split(/[;,]\s*/).filter(Boolean).map(a => ({ emailAddress: { address: a } })) } });
    for (const f of files) {
      if (f.data.length < 3 * 1024 * 1024) {
        await api(`/me/messages/${msg.id}/attachments`, { method: 'POST', json: { '@odata.type': '#microsoft.graph.fileAttachment', name: f.name, contentType: f.type, contentBytes: toB64(f.data) } });
      } else {
        const s = await api(`/me/messages/${msg.id}/attachments/createUploadSession`, { method: 'POST', json: { AttachmentItem: { attachmentType: 'file', name: f.name, size: f.data.length, contentType: f.type } } });
        await uploadChunks(s.uploadUrl, f.data, 3 * 1024 * 1024);
      }
    }
    if (enviar) await api(`/me/messages/${msg.id}/send`, { method: 'POST' });
    return msg;
  }

  const me = () => api('/me?$select=displayName,mail,userPrincipalName');

  return { reg, Cap, init, login, logout, handleRedirect, api, drive, mail, me, store, native, configurado: () => !!C.clientId && !/^<|^$/.test(C.clientId) };
})();
