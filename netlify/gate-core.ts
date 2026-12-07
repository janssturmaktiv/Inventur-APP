// Zugangsschutz für Netlify: Nur wer mit einem Firmenkonto (Microsoft Entra, eigener Tenant)
// angemeldet ist, bekommt die App ausgeliefert. Die Prüfung läuft auf dem Server (Edge Function),
// d. h. ohne gültige Anmeldung wird kein einziger App-Baustein (HTML, JS, Daten) herausgegeben.
// Diese Datei enthält die reine Logik (ohne Netlify-Abhängigkeit), damit sie testbar ist.

export const CLIENT_ID = 'eeb625ba-b9f1-4104-aa9d-34013637a20d';
export const TENANT_ID = 'cd94ec53-d184-4a04-a26e-a3bbec047659';
export const COOKIE = 'inv_session';
/** So lange gilt eine Anmeldung, bevor sie erneuert werden muss (Sekunden). */
export const SESSION_SECONDS = 30 * 24 * 3600;

const ISSUER = `https://login.microsoftonline.com/${TENANT_ID}/v2.0`;
const JWKS_URL = `https://login.microsoftonline.com/${TENANT_ID}/discovery/v2.0/keys`;

type Jwk = JsonWebKey & { kid?: string };
let jwksCache: { at: number; keys: Jwk[] } | null = null;

function b64urlToBytes(s: string): Uint8Array {
  const b64 = s.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((s.length + 3) % 4);
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function decodePart(s: string): Record<string, unknown> {
  return JSON.parse(new TextDecoder().decode(b64urlToBytes(s)));
}

async function getKeys(fetchFn: typeof fetch, force = false): Promise<Jwk[]> {
  if (!force && jwksCache && Date.now() - jwksCache.at < 6 * 3600 * 1000) return jwksCache.keys;
  const res = await fetchFn(JWKS_URL);
  if (!res.ok) throw new Error('JWKS ' + res.status);
  const j = (await res.json()) as { keys: Jwk[] };
  jwksCache = { at: Date.now(), keys: j.keys };
  return j.keys;
}

export function __resetKeyCache() {
  jwksCache = null;
}

export interface Session {
  name: string;
  user: string;
}

/**
 * Prüft ein ID-Token von Microsoft: Signatur (RS256, Schlüssel des Tenants), Aussteller, Tenant,
 * Empfänger (unsere App) und Alter (höchstens SESSION_SECONDS seit Anmeldung).
 */
export async function verifyIdToken(token: string, fetchFn: typeof fetch = fetch, now = Date.now()): Promise<Session | null> {
  try {
    const parts = token.split('.');
    if (parts.length !== 3) return null;
    const header = decodePart(parts[0]);
    const claims = decodePart(parts[1]);
    if (header.alg !== 'RS256' || typeof header.kid !== 'string') return null;

    let keys = await getKeys(fetchFn);
    let jwk = keys.find((k) => k.kid === header.kid);
    if (!jwk) {
      keys = await getKeys(fetchFn, true); // Microsoft hat Schlüssel gewechselt
      jwk = keys.find((k) => k.kid === header.kid);
    }
    if (!jwk) return null;
    const key = await crypto.subtle.importKey(
      'jwk',
      { kty: jwk.kty, n: jwk.n, e: jwk.e, alg: 'RS256', ext: true },
      { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' },
      false,
      ['verify'],
    );
    const ok = await crypto.subtle.verify(
      'RSASSA-PKCS1-v1_5',
      key,
      b64urlToBytes(parts[2]),
      new TextEncoder().encode(parts[0] + '.' + parts[1]),
    );
    if (!ok) return null;

    const sec = Math.floor(now / 1000);
    if (claims.iss !== ISSUER) return null;
    if (claims.tid !== TENANT_ID) return null;
    if (claims.aud !== CLIENT_ID) return null;
    if (typeof claims.iat !== 'number' || claims.iat > sec + 300 || sec - claims.iat > SESSION_SECONDS) return null;
    if (typeof claims.nbf === 'number' && claims.nbf > sec + 300) return null;
    return { name: String(claims.name ?? ''), user: String(claims.preferred_username ?? '') };
  } catch {
    return null;
  }
}

export function readCookie(req: Request, name: string): string | null {
  const raw = req.headers.get('cookie') ?? '';
  for (const part of raw.split(';')) {
    const i = part.indexOf('=');
    if (i > 0 && part.slice(0, i).trim() === name) return decodeURIComponent(part.slice(i + 1).trim());
  }
  return null;
}

function sessionCookie(value: string, maxAge: number) {
  return `${COOKIE}=${encodeURIComponent(value)}; Path=/; Max-Age=${maxAge}; HttpOnly; Secure; SameSite=Lax`;
}

const NOINDEX = { 'X-Robots-Tag': 'noindex, nofollow', 'Cache-Control': 'no-store' };

/**
 * Bearbeitet eine Anfrage. Gibt eine Antwort zurück, wenn der Zugangsschutz greift,
 * oder null, wenn die Anfrage durchgelassen werden darf (gültig angemeldet).
 */
export async function handle(req: Request, fetchFn: typeof fetch = fetch): Promise<Response | null> {
  const url = new URL(req.url);

  if (url.pathname === '/auth/session' && req.method === 'POST') {
    const token = (await req.text()).trim();
    const s = await verifyIdToken(token, fetchFn);
    if (!s) return new Response('Anmeldung ungültig', { status: 401, headers: NOINDEX });
    return new Response(null, { status: 204, headers: { ...NOINDEX, 'Set-Cookie': sessionCookie(token, SESSION_SECONDS) } });
  }

  if (url.pathname === '/auth/logout') {
    return new Response(null, { status: 302, headers: { ...NOINDEX, Location: '/', 'Set-Cookie': sessionCookie('', 0) } });
  }

  const token = readCookie(req, COOKIE);
  if (token && (await verifyIdToken(token, fetchFn))) return null;

  // Nicht angemeldet: Seiten bekommen die Anmeldeseite, alles andere nur „401“
  const wantsPage = req.method === 'GET' && (req.headers.get('accept') ?? '').includes('text/html');
  if (!wantsPage) return new Response('Anmeldung erforderlich', { status: 401, headers: NOINDEX });
  return new Response(gatePage(), { status: 401, headers: { ...NOINDEX, 'Content-Type': 'text/html; charset=utf-8' } });
}

/** Kleine Anmeldeseite (ohne externe Dateien): Microsoft-Login per Code-Flow mit PKCE. */
export function gatePage(): string {
  return `<!doctype html>
<html lang="de"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex, nofollow">
<meta name="theme-color" content="#1f3864">
<title>Inventur – Anmeldung</title>
<style>
body{margin:0;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;background:#f5f6f8;color:#1b1f24;display:flex;min-height:100vh;align-items:center;justify-content:center}
.card{background:#fff;border-radius:14px;box-shadow:0 2px 12px rgba(0,0,0,.08);padding:28px 24px;max-width:360px;width:calc(100% - 48px);text-align:center}
h1{font-size:20px;margin:0 0 8px;color:#1f3864}p{margin:8px 0;color:#555;line-height:1.4}
button{margin-top:16px;width:100%;padding:14px;border:0;border-radius:10px;background:#1f3864;color:#fff;font-size:16px;font-weight:600}
.err{color:#b00020}
</style></head>
<body><div class="card">
<h1>Inventur</h1>
<p id="msg">Anmeldung mit dem Firmenkonto …</p>
<button id="btn" hidden>Mit Microsoft anmelden</button>
</div>
<script>
(function(){
var T=${JSON.stringify(TENANT_ID)},C=${JSON.stringify(CLIENT_ID)};
var R=location.origin+'/';
var A='https://login.microsoftonline.com/'+T+'/oauth2/v2.0/';
var msg=document.getElementById('msg'),btn=document.getElementById('btn');
function b64(buf){return btoa(String.fromCharCode.apply(null,new Uint8Array(buf))).replace(/\\+/g,'-').replace(/\\//g,'_').replace(/=+$/,'');}
function rnd(n){var a=new Uint8Array(n);crypto.getRandomValues(a);return b64(a);}
function fail(t){msg.textContent=t;msg.className='err';btn.hidden=false;}
function start(){
  var v=rnd(48),st=rnd(16);
  sessionStorage.setItem('gate_v',v);sessionStorage.setItem('gate_s',st);
  if(!sessionStorage.getItem('gate_back'))sessionStorage.setItem('gate_back',location.pathname+location.search+location.hash);
  crypto.subtle.digest('SHA-256',new TextEncoder().encode(v)).then(function(h){
    var q=new URLSearchParams({client_id:C,response_type:'code',response_mode:'query',redirect_uri:R,scope:'openid profile',code_challenge:b64(h),code_challenge_method:'S256',state:st,prompt:'select_account'});
    location.assign(A+'authorize?'+q.toString());
  });
}
btn.onclick=function(){sessionStorage.removeItem('gate_back');start();};
var p=new URLSearchParams(location.search);
if(p.get('error')){fail('Anmeldung abgebrochen: '+(p.get('error_description')||p.get('error')));return;}
if(p.get('code')){
  if(p.get('state')!==sessionStorage.getItem('gate_s')){fail('Anmeldung konnte nicht bestätigt werden. Bitte erneut versuchen.');return;}
  fetch(A+'token',{method:'POST',headers:{'Content-Type':'application/x-www-form-urlencoded'},body:new URLSearchParams({client_id:C,grant_type:'authorization_code',code:p.get('code'),redirect_uri:R,code_verifier:sessionStorage.getItem('gate_v')||'',scope:'openid profile'})})
  .then(function(r){return r.json();})
  .then(function(j){if(!j.id_token)throw new Error(j.error_description||j.error||'Kein Token');return fetch('/auth/session',{method:'POST',body:j.id_token});})
  .then(function(r){if(!r.ok)throw new Error('Dieses Konto hat keinen Zugriff.');var b=sessionStorage.getItem('gate_back')||'/';sessionStorage.removeItem('gate_back');location.replace(b);})
  .catch(function(e){fail('Anmeldung fehlgeschlagen: '+(e&&e.message||e));});
  return;
}
start();
})();
</script></body></html>`;
}
