// Netlify Edge Function: läuft vor jeder Anfrage und lässt nur angemeldete Firmenkonten durch.
// Logik: ../gate-core.ts
import { handle } from '../gate-core.ts';

export default async (req: Request, context: { next: () => Promise<Response> }) => {
  const blocked = await handle(req);
  if (blocked) return blocked;
  const res = await context.next();
  const out = new Response(res.body, res);
  out.headers.set('X-Robots-Tag', 'noindex, nofollow');
  return out;
};

export const config = {
  path: '/*',
  // Diese Dateien braucht das Handy, um die App als Symbol auf dem Startbildschirm anzulegen (keine Daten)
  excludedPath: ['/manifest.webmanifest', '/icon.svg', '/icon-192.png', '/icon-512.png'],
};
