import crypto from 'node:crypto';

const STATE_TTL_MS = 10 * 60 * 1000; // 10 minutes
const MAX_PENDING_STATES = 1000;
const SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000; // 7 days
const MAX_SESSIONS = 5000;

export interface PendingStateEntry {
  nonceHash: string;
  codeVerifier: string;
  expiresAt: number;
}

export interface OutlookSessionEntry {
  accessToken: string;
  refreshToken?: string;
  tokenExpiresAt: number;
  userEmail: string;
  displayName: string;
  expiresAt: number;
}

export interface GmailSessionEntry {
  accessToken: string;
  userEmail: string;
  tokenExpiresAt: number;
  expiresAt: number;
}

const globalStore = globalThis as typeof globalThis & {
  __outlookPendingStates?: Map<string, PendingStateEntry>;
  __outlookSessions?: Map<string, OutlookSessionEntry>;
  __gmailSessions?: Map<string, GmailSessionEntry>;
};

const pendingStates = (globalStore.__outlookPendingStates ??= new Map());
const sessions = (globalStore.__outlookSessions ??= new Map());
const gmailSessions = (globalStore.__gmailSessions ??= new Map());

export const STATE_COOKIE_NAME = 'oauth_state_nonce';
export const SESSION_COOKIE_NAME = 'oauth_session';
export const GMAIL_SESSION_COOKIE_NAME = 'gmail_session';

export function getAppUrl(): string {
  const raw = process.env['APP_URL'] || 'http://localhost:3000';
  return raw.replace(/\/+$/, '');
}

export function getExpectedOrigin(): string {
  return new URL(getAppUrl()).origin;
}

export function isAllowedRequestOrigin(originHeader: string | undefined): boolean {
  return Boolean(originHeader && originHeader === getExpectedOrigin());
}

export function getRedirectUri(callbackPath = '/auth/callback'): string {
  return `${getAppUrl()}${callbackPath}`;
}

function sha256Hex(value: string): string {
  return crypto.createHash('sha256').update(value, 'utf8').digest('hex');
}

function base64UrlEncode(buffer: Buffer): string {
  return buffer
    .toString('base64')
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/, '');
}

export function createOAuthState(): {
  state: string;
  nonce: string;
  codeVerifier: string;
  codeChallenge: string;
} {
  const now = Date.now();
  for (const [key, entry] of pendingStates.entries()) {
    if (entry.expiresAt <= now) pendingStates.delete(key);
  }
  while (pendingStates.size >= MAX_PENDING_STATES) {
    const oldestKey = pendingStates.keys().next().value;
    if (!oldestKey) break;
    pendingStates.delete(oldestKey);
  }

  const state = crypto.randomBytes(32).toString('hex');
  const nonce = crypto.randomBytes(32).toString('hex');
  const codeVerifier = base64UrlEncode(crypto.randomBytes(32));
  const codeChallenge = base64UrlEncode(
    crypto.createHash('sha256').update(codeVerifier, 'utf8').digest()
  );

  pendingStates.set(state, {
    nonceHash: sha256Hex(nonce),
    codeVerifier,
    expiresAt: now + STATE_TTL_MS,
  });

  return { state, nonce, codeVerifier, codeChallenge };
}

export function consumeOAuthState(
  incomingState: string | undefined,
  cookieNonce: string | undefined
): { valid: true; codeVerifier: string } | { valid: false } {
  if (!incomingState || !cookieNonce) return { valid: false };
  const entry = pendingStates.get(incomingState);
  if (!entry) return { valid: false };
  pendingStates.delete(incomingState); // Single-use
  if (entry.expiresAt <= Date.now()) return { valid: false };

  const expectedBuf = Buffer.from(entry.nonceHash, 'utf8');
  const actualBuf = Buffer.from(sha256Hex(cookieNonce), 'utf8');
  const matched =
    expectedBuf.length === actualBuf.length && crypto.timingSafeEqual(expectedBuf, actualBuf);

  if (!matched) return { valid: false };
  return { valid: true, codeVerifier: entry.codeVerifier };
}

export function saveOutlookSession(
  sessionId: string,
  data: Omit<OutlookSessionEntry, 'expiresAt'>
): void {
  const now = Date.now();
  for (const [key, entry] of sessions.entries()) {
    if (entry.expiresAt <= now) sessions.delete(key);
  }
  while (sessions.size >= MAX_SESSIONS) {
    const oldestKey = sessions.keys().next().value;
    if (!oldestKey) break;
    sessions.delete(oldestKey);
  }
  sessions.set(sessionId, {
    ...data,
    expiresAt: now + SESSION_TTL_MS,
  });
}

export function getOutlookSession(sessionId: string | undefined): OutlookSessionEntry | null {
  if (!sessionId) return null;
  const entry = sessions.get(sessionId);
  if (!entry) return null;
  if (entry.expiresAt <= Date.now()) {
    sessions.delete(sessionId);
    return null;
  }
  return entry;
}

export function deleteOutlookSession(sessionId: string | undefined): void {
  if (sessionId) sessions.delete(sessionId);
}

export function saveGmailSession(
  sessionId: string,
  data: Omit<GmailSessionEntry, 'expiresAt'>
): void {
  const now = Date.now();
  for (const [key, entry] of gmailSessions.entries()) {
    if (entry.expiresAt <= now || entry.tokenExpiresAt <= now) {
      gmailSessions.delete(key);
    }
  }
  while (gmailSessions.size >= MAX_SESSIONS) {
    const oldestKey = gmailSessions.keys().next().value;
    if (!oldestKey) break;
    gmailSessions.delete(oldestKey);
  }
  const expiresAt = Math.min(data.tokenExpiresAt, now + 60 * 60 * 1000);
  gmailSessions.set(sessionId, {
    ...data,
    expiresAt,
  });
}

export function getGmailSession(sessionId: string | undefined): GmailSessionEntry | null {
  if (!sessionId) return null;
  const entry = gmailSessions.get(sessionId);
  if (!entry) return null;
  const now = Date.now();
  if (entry.expiresAt <= now || entry.tokenExpiresAt <= now + 30_000) {
    gmailSessions.delete(sessionId);
    return null;
  }
  return entry;
}

export function deleteGmailSession(sessionId: string | undefined): void {
  if (sessionId) gmailSessions.delete(sessionId);
}

export function renderOAuthCallbackHtml(success: boolean, errorMessage?: string): string {
  const payload = success
    ? { type: 'OAUTH_AUTH_SUCCESS' }
    : { type: 'OAUTH_AUTH_ERROR', error: errorMessage || 'Kimlik doğrulama başarısız oldu' };
  const safeJson = JSON.stringify(payload).replace(/</g, '\\u003c');
  const statusText = success
    ? 'Outlook bağlantısı tamamlandı. Bu pencere otomatik olarak kapanacaktır.'
    : 'Bağlantı tamamlanamadı. Bu pencereyi kapatıp tekrar deneyebilirsiniz.';

  return `<!doctype html>
<html lang="tr">
  <head><meta charset="utf-8" /><title>Outlook Bağlantısı</title></head>
  <body style="font-family: system-ui, -apple-system, sans-serif; padding: 24px; color: #0f172a;">
    <script>
      (function () {
        var msg = ${safeJson};
        if (window.opener) {
          window.opener.postMessage(msg, window.location.origin);
          window.close();
        } else {
          window.location.href = '/';
        }
      })();
    </script>
    <p>${statusText}</p>
  </body>
</html>`;
}
