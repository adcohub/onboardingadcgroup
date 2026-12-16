export const config = {
  matcher: '/:path*',
};

const PUBLIC_PATHS = new Set(['/login.html', '/logo.png', '/favicon.ico']);
const COOKIE_NAME = 'adc_auth';

async function expectedToken(secret) {
  const enc = new TextEncoder();
  const key = await crypto.subtle.importKey(
    'raw', enc.encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']
  );
  const sig = await crypto.subtle.sign('HMAC', key, enc.encode('adc-authenticated'));
  return Array.from(new Uint8Array(sig)).map(b => b.toString(16).padStart(2, '0')).join('');
}

export default async function middleware(request) {
  const url = new URL(request.url);

  if (PUBLIC_PATHS.has(url.pathname) || url.pathname.startsWith('/api/login')) {
    return;
  }

  const cookieHeader = request.headers.get('cookie') || '';
  const match = cookieHeader.match(new RegExp(`(?:^|; )${COOKIE_NAME}=([^;]+)`));
  const token = match ? decodeURIComponent(match[1]) : null;
  const expected = await expectedToken(process.env.SESSION_SECRET);

  if (token === expected) return;

  url.pathname = '/login.html';
  return Response.redirect(url, 302);
}
