// PPT Template Migrator - sign-in for the Vercel site (Routing Middleware, works on every Vercel plan).
//
// Who may sign in is set ONLY in the Vercel project (Settings -> Environment Variables), never in
// these files, so the GitHub repository can be public without showing any password:
//   ADMIN_USER      the owner's user ID (admin)                     e.g. hari
//   ADMIN_PASSWORD  the owner's password
//   SITE_USERS      the team: one "userid:password" per line or separated by commas
//                   (add ":admin" at the end to make someone else an admin too)
//   SESSION_SECRET  optional: any long random text (keeps people signed in when you change ADMIN_PASSWORD)
// After changing them: Deployments -> ... -> Redeploy.
//
// Pages: /login, /logout, /admin (admins only), /__auth/whoami (who is signed in, for the page).

export const config = { matcher: ['/', '/:path*'] };

const COOKIE = 'pptm_session';
const HOURS = 12;
const enc = new TextEncoder();

function readUsers() {
  const list = [];
  list.skipped = 0;                      // entries of SITE_USERS that could not be read (shown to admins)
  const au = (process.env.ADMIN_USER || '').trim();
  const ap = (process.env.ADMIN_PASSWORD || '').trim();
  if (au && ap) list.push({ id: au, pw: ap, role: 'admin' });
  for (const raw of (process.env.SITE_USERS || '').split(/[\n,;]+/)) {
    const t = raw.trim();
    if (!t) continue;
    const i = t.indexOf(':');
    if (i < 1) { list.skipped++; continue; }
    const id = t.slice(0, i).trim();
    let pw = t.slice(i + 1).trim();          // spaces around the password are ignored
    let role = 'user';
    const m = pw.match(/^(.*):(admin|user)$/i);
    if (m) { pw = m[1].trim(); role = m[2].toLowerCase(); }
    if (id && pw && !list.some((u) => u.id.toLowerCase() === id.toLowerCase())) list.push({ id, pw, role });
    else list.skipped++;
  }
  return list;
}

function b64url(bytes) {
  let s = '';
  for (const b of new Uint8Array(bytes)) s += String.fromCharCode(b);
  return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function fromB64url(s) {
  const t = atob(s.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((s.length + 3) % 4));
  return new TextDecoder().decode(Uint8Array.from(t, (c) => c.charCodeAt(0)));
}
async function sha256hex(text) {
  const d = await crypto.subtle.digest('SHA-256', enc.encode(text));
  return [...new Uint8Array(d)].map((b) => b.toString(16).padStart(2, '0')).join('');
}
async function hmac(secret, text) {
  const key = await crypto.subtle.importKey('raw', enc.encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  return b64url(await crypto.subtle.sign('HMAC', key, enc.encode(text)));
}
function secret() {
  return process.env.SESSION_SECRET || ('pptm|' + (process.env.ADMIN_USER || '') + '|' + (process.env.ADMIN_PASSWORD || ''));
}
async function sameText(a, b) {            // compare without leaking where they differ
  const [x, y] = await Promise.all([sha256hex('c|' + a), sha256hex('c|' + b)]);
  let d = x.length ^ y.length;
  for (let i = 0; i < x.length; i++) d |= x.charCodeAt(i) ^ y.charCodeAt(i);
  return d === 0;
}

async function makeToken(u) {
  const exp = Math.floor(Date.now() / 1000) + HOURS * 3600;
  const fp = (await sha256hex(u.pw)).slice(0, 16);   // a new password signs everyone out of that ID
  const body = `${b64url(enc.encode(u.id))}.${u.role}.${exp}`;
  return `${body}.${await hmac(secret(), body + '.' + fp)}`;
}
async function readToken(request, users) {
  const m = (request.headers.get('cookie') || '').match(new RegExp('(?:^|;\\s*)' + COOKIE + '=([^;]+)'));
  if (!m) return null;
  const parts = m[1].split('.');
  if (parts.length !== 4) return null;
  const [idb, role, exp, sig] = parts;
  if (!(Number(exp) > Date.now() / 1000)) return null;
  let id;
  try { id = fromB64url(idb); } catch (e) { return null; }
  const u = users.find((x) => x.id.toLowerCase() === id.toLowerCase());
  if (!u || u.role !== role) return null;          // removed from the list, or role changed
  const fp = (await sha256hex(u.pw)).slice(0, 16);
  const want = await hmac(secret(), `${idb}.${role}.${exp}.${fp}`);
  return (await sameText(want, sig)) ? u : null;
}

const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
function html(body, status = 200, headers = {}) {
  return new Response(body, {
    status,
    headers: { 'content-type': 'text/html; charset=utf-8', 'cache-control': 'no-store', 'x-frame-options': 'DENY', ...headers },
  });
}
function page(title, inner) {
  return `<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${esc(title)}</title><link rel="icon" href="data:,"><style>
body{margin:0;font:15px/1.5 "Segoe UI",system-ui,-apple-system,Arial,sans-serif;color:#1d2433;background:#f4f6fa;display:flex;min-height:100vh;align-items:center;justify-content:center}
.card{background:#fff;border:1px solid #d9dde6;border-radius:12px;padding:28px 30px;width:min(440px,92vw);box-shadow:0 6px 24px rgba(20,30,60,.08)}
.wide{width:min(760px,94vw)}h1{font-size:20px;margin:0 0 4px}p.sub{color:#5b6478;margin:0 0 18px}
label{display:block;font-weight:600;margin:12px 0 4px}input{width:100%;box-sizing:border-box;font:inherit;padding:9px 11px;border:1px solid #c5ccda;border-radius:8px}
button,.btn{display:inline-block;margin-top:18px;font:inherit;font-weight:600;border:0;background:#1f7a6d;color:#fff;border-radius:8px;padding:10px 16px;cursor:pointer;text-decoration:none}
.ghost{background:#fff;color:#1f7a6d;border:1px solid #1f7a6d}.err{color:#b3261e;margin-top:12px}.muted{color:#5b6478;font-size:13.5px}
table{border-collapse:collapse;width:100%;margin-top:8px}td,th{text-align:left;padding:6px 8px;border-bottom:1px solid #e3e7ef}th{font-size:13px;color:#5b6478}
code,pre{background:#f1f3f8;border-radius:6px;padding:2px 6px}pre{padding:10px;white-space:pre-wrap}ol li{margin:4px 0}
</style></head><body>${inner}</body></html>`;
}

function loginPage(next, error) {
  return page('Sign in - PPT Template Migrator', `<form class="card" method="post" action="/login">
<h1>PPT Template Migrator</h1><p class="sub">Sign in with the user ID and password you were given.</p>
<input type="hidden" name="next" value="${esc(next)}">
<label for="u">User ID</label><input id="u" name="user" autocomplete="username" required autofocus>
<label for="p">Password</label><input id="p" name="password" type="password" autocomplete="current-password" required>
${error ? `<div class="err" role="alert">${esc(error)}</div>` : ''}
<button type="submit">Sign in</button></form>
<script>{const n=document.querySelector('[name=next]');if(location.hash&&n&&n.value.indexOf('#')<0)n.value+=location.hash;}</script>`);
}

function lockedPage() {
  return page('Not set up yet - PPT Template Migrator', `<div class="card wide"><h1>This site is locked</h1>
<p class="sub">No user ID and password have been set yet. Only the owner of the Vercel project can do this:</p>
<ol><li>In Vercel, open this project, then <b>Settings</b> &rarr; <b>Environment Variables</b>.</li>
<li>Add <code>ADMIN_USER</code> (your user ID) and <code>ADMIN_PASSWORD</code> (your password).</li>
<li>Optional: add <code>SITE_USERS</code> with one <code>userid:password</code> per line for the team.</li>
<li>Open <b>Deployments</b>, click <b>&hellip;</b> next to the newest one and choose <b>Redeploy</b>.</li></ol></div>`);
}

function adminPage(u, users) {
  const rows = users.map((x) => `<tr><td>${esc(x.id)}</td><td>${x.role === 'admin' ? 'Admin' : 'User'}</td><td>${
    x.id === (process.env.ADMIN_USER || '').trim() ? 'Owner (ADMIN_USER)' : 'SITE_USERS'}</td></tr>`).join('');
  return page('Admin - PPT Template Migrator', `<div class="card wide"><h1>Admin</h1>
<p class="sub">Signed in as <b>${esc(u.id)}</b> (admin). Passwords are never shown here.</p>
<table><tr><th>User ID</th><th>Role</th><th>Set in</th></tr>${rows}</table>
${users.skipped ? `<p class="err">${users.skipped} entr${users.skipped === 1 ? 'y' : 'ies'} in SITE_USERS could not be used
(no <code>userid:password</code>, an empty password, the same user ID twice, or a comma / semicolon inside a password).
Please check SITE_USERS.</p>` : ''}
<h3>Add a person, change a password or remove someone</h3>
<ol><li>In Vercel open this project &rarr; <b>Settings</b> &rarr; <b>Environment Variables</b> &rarr; <code>SITE_USERS</code> &rarr; <b>Edit</b>.</li>
<li>One person per line: <code>userid:password</code>. Add <code>:admin</code> at the end to make them an admin too.
Delete a line to remove someone. Do not use commas or semicolons in passwords.</li>
<li>Save, then <b>Deployments</b> &rarr; <b>&hellip;</b> &rarr; <b>Redeploy</b>. The change works after about a minute.
A person who is removed, or whose password changes, is signed out.</li></ol>
<p class="muted">Your own login is <code>ADMIN_USER</code> / <code>ADMIN_PASSWORD</code>. Only the owner of the Vercel project can see or change these settings.</p>
<label for="np">A new strong password (to copy)</label>
<input id="np" readonly><button type="button" class="ghost" id="gen">Make another</button>
<p><a class="btn" href="/">Open the converter</a> <a class="btn ghost" href="/logout">Sign out</a></p>
<script>
function mk(){const a="ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789!@#$%*-_";const r=crypto.getRandomValues(new Uint32Array(14));
document.getElementById("np").value=Array.from(r,x=>a[x%a.length]).join("");}
document.getElementById("gen").onclick=mk;mk();
</script></div>`);
}

function safeNext(n) {
  // only a path on this site (no "//host", no backslashes, not the login page itself)
  return typeof n === 'string' && /^\/(?![\/\\])[^\\\s]*$/.test(n) && !n.startsWith('/login') ? n : '/';
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

export default async function middleware(request) {
  const url = new URL(request.url);
  const path = url.pathname;
  const users = readUsers();
  if (!users.length) {
    if (path === '/__auth/whoami') return new Response('{}', { status: 503, headers: { 'content-type': 'application/json' } });
    return html(lockedPage(), 503);
  }

  if (path === '/login') {
    if (request.method === 'POST') {
      const form = new URLSearchParams(await request.text());
      const id = (form.get('user') || '').trim();
      const pw = form.get('password') || '';
      const next = safeNext(form.get('next'));
      const u = users.find((x) => x.id.toLowerCase() === id.toLowerCase());
      if (!u || !(await sameText(u.pw, pw))) {
        await sleep(700);                  // slows down guessing
        return html(loginPage(next, 'The user ID or password is not right.'), 401);
      }
      const token = await makeToken(u);
      return new Response(null, {
        status: 303,
        headers: {
          location: next,
          'cache-control': 'no-store',
          'set-cookie': `${COOKIE}=${token}; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=${HOURS * 3600}`,
        },
      });
    }
    return html(loginPage(safeNext(url.searchParams.get('next')), ''));
  }

  if (path === '/logout') {
    return new Response(null, {
      status: 303,
      headers: { location: '/login', 'cache-control': 'no-store',
        'set-cookie': `${COOKIE}=; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=0` },
    });
  }

  const u = await readToken(request, users);
  if (path === '/__auth/whoami') {
    return new Response(JSON.stringify(u ? { user: u.id, role: u.role } : {}), {
      status: u ? 200 : 401, headers: { 'content-type': 'application/json', 'cache-control': 'no-store' } });
  }
  if (!u) {
    const wantsPage = request.method === 'GET' && (request.headers.get('accept') || '').includes('text/html');
    if (wantsPage) {
      return new Response(null, { status: 303, headers: {
        location: '/login?next=' + encodeURIComponent(path + url.search), 'cache-control': 'no-store' } });
    }
    return new Response('Sign in first.', { status: 401, headers: { 'cache-control': 'no-store' } });
  }
  if (path === '/admin') {
    if (u.role !== 'admin') return html(page('Admin', '<div class="card"><h1>Admins only</h1><p><a class="btn" href="/">Back</a></p></div>'), 403);
    return html(adminPage(u, users));
  }
  // signed in: the request goes on to the site's files
  return undefined;
}
