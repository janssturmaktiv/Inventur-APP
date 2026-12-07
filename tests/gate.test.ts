// Tests für den Netlify-Zugangsschutz (Firmen-Login)
import assert from 'node:assert/strict';
import { handle, verifyIdToken, gatePage, __resetKeyCache, CLIENT_ID, TENANT_ID, COOKIE } from '../netlify/gate-core.ts';

const enc = (o: object) => Buffer.from(JSON.stringify(o)).toString('base64url');

const { publicKey, privateKey } = await crypto.subtle.generateKey(
  { name: 'RSASSA-PKCS1-v1_5', modulusLength: 2048, publicExponent: new Uint8Array([1, 0, 1]), hash: 'SHA-256' },
  true,
  ['sign', 'verify'],
);
const other = await crypto.subtle.generateKey(
  { name: 'RSASSA-PKCS1-v1_5', modulusLength: 2048, publicExponent: new Uint8Array([1, 0, 1]), hash: 'SHA-256' },
  true,
  ['sign', 'verify'],
);
const jwk = { ...(await crypto.subtle.exportKey('jwk', publicKey)), kid: 'k1' };
let jwksCalls = 0;
const fakeFetch = (async (url: string) => {
  jwksCalls++;
  assert.ok(String(url).includes(TENANT_ID));
  return new Response(JSON.stringify({ keys: [jwk] }));
}) as typeof fetch;

const now = Math.floor(Date.now() / 1000);
const good = {
  iss: `https://login.microsoftonline.com/${TENANT_ID}/v2.0`,
  tid: TENANT_ID,
  aud: CLIENT_ID,
  iat: now - 60,
  nbf: now - 60,
  exp: now + 3600,
  name: 'Test Nutzer',
  preferred_username: 'test@firma.de',
};
async function sign(claims: object, key = privateKey, kid = 'k1') {
  const h = enc({ alg: 'RS256', kid, typ: 'JWT' });
  const p = enc(claims);
  const sig = await crypto.subtle.sign('RSASSA-PKCS1-v1_5', key, new TextEncoder().encode(h + '.' + p));
  return h + '.' + p + '.' + Buffer.from(sig).toString('base64url');
}

// gültiges Token
const tok = await sign(good);
assert.deepEqual(await verifyIdToken(tok, fakeFetch), { name: 'Test Nutzer', user: 'test@firma.de' });
// abgelaufenes ID-Token (exp) zählt trotzdem bis 30 Tage nach Anmeldung
assert.ok(await verifyIdToken(await sign({ ...good, iat: now - 20 * 86400, nbf: now - 20 * 86400, exp: now - 19 * 86400 }), fakeFetch));
// älter als 30 Tage -> abgelehnt
assert.equal(await verifyIdToken(await sign({ ...good, iat: now - 31 * 86400 }), fakeFetch), null);
// falscher Tenant / falsche App / falscher Aussteller
assert.equal(await verifyIdToken(await sign({ ...good, tid: 'anderer' }), fakeFetch), null);
assert.equal(await verifyIdToken(await sign({ ...good, aud: 'andere-app' }), fakeFetch), null);
assert.equal(await verifyIdToken(await sign({ ...good, iss: 'https://login.microsoftonline.com/common/v2.0' }), fakeFetch), null);
// falsche Signatur / manipulierte Daten / unbekannter Schlüssel / Müll
assert.equal(await verifyIdToken(await sign(good, other.privateKey), fakeFetch), null);
const [h, , s] = tok.split('.');
assert.equal(await verifyIdToken(h + '.' + enc({ ...good, name: 'Böse' }) + '.' + s, fakeFetch), null);
assert.equal(await verifyIdToken(await sign(good, privateKey, 'k2'), fakeFetch), null);
assert.equal(await verifyIdToken('abc', fakeFetch), null);
assert.equal(await verifyIdToken(enc({ alg: 'none', kid: 'k1' }) + '.' + enc(good) + '.', fakeFetch), null);
// Schlüssel werden zwischengespeichert
__resetKeyCache();
jwksCalls = 0;
await verifyIdToken(tok, fakeFetch);
await verifyIdToken(tok, fakeFetch);
assert.equal(jwksCalls, 1);

const base = 'https://inventur.example/';
const req = (path: string, init: RequestInit = {}) => new Request(base.slice(0, -1) + path, init);

// ohne Anmeldung: Seite -> Anmeldeseite (401), Dateien -> 401 ohne Inhalt
let r = await handle(req('/', { headers: { accept: 'text/html' } }), fakeFetch);
assert.equal(r?.status, 401);
const html = await r!.text();
assert.ok(html.includes('login.microsoftonline.com') && html.includes(CLIENT_ID));
assert.ok(!html.includes('sharepoint'), 'Anmeldeseite verrät keine Firmendaten');
r = await handle(req('/assets/index-abc.js'), fakeFetch);
assert.equal(r?.status, 401);
assert.equal(await r!.text(), 'Anmeldung erforderlich');
// ungültiger Cookie
r = await handle(req('/', { headers: { accept: 'text/html', cookie: `${COOKIE}=kaputt` } }), fakeFetch);
assert.equal(r?.status, 401);
// gültiger Cookie -> durchlassen
assert.equal(await handle(req('/assets/x.js', { headers: { cookie: `a=1; ${COOKIE}=${encodeURIComponent(tok)}` } }), fakeFetch), null);

// Session anlegen
r = await handle(req('/auth/session', { method: 'POST', body: tok }), fakeFetch);
assert.equal(r?.status, 204);
const sc = r!.headers.get('set-cookie')!;
assert.ok(sc.startsWith(COOKIE + '=') && /HttpOnly/.test(sc) && /Secure/.test(sc) && /Max-Age=2592000/.test(sc));
r = await handle(req('/auth/session', { method: 'POST', body: await sign({ ...good, tid: 'x' }) }), fakeFetch);
assert.equal(r?.status, 401);
// Abmelden
r = await handle(req('/auth/logout'), fakeFetch);
assert.equal(r?.status, 302);
assert.match(r!.headers.get('set-cookie')!, /Max-Age=0/);

// Anmeldeseite: Skript ist syntaktisch gültig
const script = gatePage().split('<script>')[1].split('</script>')[0];
new Function(script);

console.log('gate: alle Tests bestanden');
