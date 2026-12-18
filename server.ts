import 'dotenv/config';
import crypto from 'node:crypto';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import cookieParser from 'cookie-parser';
import express, { type NextFunction, type Request, type Response } from 'express';
import { GoogleGenAI } from '@google/genai';
import {
  GMAIL_SESSION_COOKIE_NAME,
  SESSION_COOKIE_NAME,
  STATE_COOKIE_NAME,
  consumeOAuthState,
  createOAuthState,
  deleteGmailSession,
  deleteOutlookSession,
  getGmailSession,
  getOutlookSession,
  getRedirectUri,
  isAllowedRequestOrigin,
  renderOAuthCallbackHtml,
  saveGmailSession,
  saveOutlookSession,
  type OutlookSessionEntry,
} from './server/oauthHelpers.ts';
import { applyProfileLearning, getUserMailProfile } from './server/memoryStore.ts';
import {
  cleanPlainEmailText,
  decodeHtmlEntities,
  sanitizeEmailHtmlDocument,
  stripHtmlToCleanText,
  stripInvisibleEmailArtifacts,
} from './server/emailHtml.ts';
import type {
  AnalyzedEmailResult,
  MailProvider,
  ThreadEmailItem,
  UserMailProfile,
} from './src/types/mail.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const ai = new GoogleGenAI({
  apiKey: process.env['GEMINI_API_KEY'],
  httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
});

const MICROSOFT_AUTHORIZE_URL = 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize';
const MICROSOFT_TOKEN_URL = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';
const MICROSOFT_SCOPES = 'offline_access User.Read Mail.ReadWrite';

const BASE_COOKIE_OPTIONS = {
  httpOnly: true,
  secure: true,
  sameSite: 'none' as const,
  path: '/',
};

const STATE_COOKIE_BASE = {
  httpOnly: true,
  secure: true,
  sameSite: 'none' as const,
  path: '/auth/callback',
};

interface GmailHeader {
  name?: string;
  value?: string;
}

interface GmailMessagePart {
  mimeType?: string;
  filename?: string;
  headers?: GmailHeader[];
  body?: {
    data?: string;
    attachmentId?: string;
    size?: number;
  };
  parts?: GmailMessagePart[];
}

interface GmailMessageRaw {
  id: string;
  threadId: string;
  labelIds?: string[];
  snippet?: string;
  internalDate?: string;
  payload?: GmailMessagePart;
}

interface GraphEmailAddress {
  emailAddress?: {
    name?: string;
    address?: string;
  };
}

interface GraphMessageRaw {
  id: string;
  conversationId?: string;
  webLink?: string;
  subject?: string;
  from?: GraphEmailAddress;
  toRecipients?: GraphEmailAddress[];
  ccRecipients?: GraphEmailAddress[];
  receivedDateTime?: string;
  bodyPreview?: string;
  hasAttachments?: boolean;
  body?: {
    contentType?: string;
    content?: string;
  };
  isRead?: boolean;
}

interface ParsedEmail {
  id: string;
  threadId: string;
  webLink?: string;
  from: string;
  senderName: string;
  senderEmail: string;
  to: string;
  cc: string;
  subject: string;
  date: string;
  internalDate: number;
  snippet: string;
  bodyText: string;
  isUnread: boolean;
  labelIds: string[];
}

function getBearerToken(req: Request): string | null {
  const authHeader = req.headers.authorization;
  if (!authHeader || !authHeader.startsWith('Bearer ')) {
    return null;
  }
  const token = authHeader.slice('Bearer '.length).trim();
  return token.length > 0 ? token : null;
}

function decodeBase64Url(data: string): string {
  try {
    const normalized = data.replace(/-/g, '+').replace(/_/g, '/');
    return Buffer.from(normalized, 'base64').toString('utf8');
  } catch {
    return '';
  }
}

function stripHtmlToText(html: string): string {
  return stripHtmlToCleanText(html);
}

function pickBestCleanText(plainTexts: string[], htmlTexts: string[]): string {
  const rawPlain = plainTexts.join('\n\n');
  const cleanedPlain = cleanPlainEmailText(rawPlain);
  const cleanedHtml = htmlTexts.length > 0 ? stripHtmlToCleanText(htmlTexts.join('\n\n')) : '';

  if (cleanedHtml) {
    const plainHasTrackingNoise =
      /https?:\/\/[^\s]{55,}/i.test(rawPlain) ||
      /<\s*https?:\/\//i.test(rawPlain) ||
      /\[image:/i.test(rawPlain);
    if (!cleanedPlain || plainHasTrackingNoise || (cleanedPlain.length < 80 && cleanedHtml.length > cleanedPlain.length * 1.3)) {
      return cleanedHtml;
    }
  }

  return cleanedPlain || cleanedHtml || '';
}

function extractBodyFromPayload(payload?: GmailMessagePart): string {
  if (!payload) return '';

  const plainTexts: string[] = [];
  const htmlTexts: string[] = [];

  const walk = (part: GmailMessagePart) => {
    const mime = (part.mimeType || '').toLowerCase();
    if (part.body?.data) {
      const decoded = decodeBase64Url(part.body.data);
      if (mime === 'text/plain') {
        plainTexts.push(decoded);
      } else if (mime === 'text/html') {
        htmlTexts.push(decoded);
      }
    }
    if (Array.isArray(part.parts)) {
      for (const child of part.parts) {
        walk(child);
      }
    }
  };

  walk(payload);

  return pickBestCleanText(plainTexts, htmlTexts);
}

interface GmailInlineCidRef {
  cid: string;
  mimeType: string;
  data?: string;
  attachmentId?: string;
}

function extractHtmlAndInlineRefsFromPayload(payload?: GmailMessagePart): {
  rawHtml: string;
  plainText: string;
  inlineRefs: GmailInlineCidRef[];
} {
  if (!payload) {
    return { rawHtml: '', plainText: '', inlineRefs: [] };
  }

  const plainTexts: string[] = [];
  const htmlTexts: string[] = [];
  const inlineRefs: GmailInlineCidRef[] = [];

  const walk = (part: GmailMessagePart) => {
    const mime = (part.mimeType || '').toLowerCase();
    const contentId = getHeaderValue(part.headers, 'Content-ID').replace(/^<|>$/g, '').trim().toLowerCase();
    if (contentId && mime.startsWith('image/') && (part.body?.data || part.body?.attachmentId)) {
      inlineRefs.push({
        cid: contentId,
        mimeType: mime,
        data: part.body?.data,
        attachmentId: part.body?.attachmentId,
      });
    } else if (part.body?.data) {
      const decoded = decodeBase64Url(part.body.data);
      if (mime === 'text/plain') {
        plainTexts.push(decoded);
      } else if (mime === 'text/html') {
        htmlTexts.push(decoded);
      }
    }
    if (Array.isArray(part.parts)) {
      for (const child of part.parts) {
        walk(child);
      }
    }
  };

  walk(payload);

  return {
    rawHtml: htmlTexts.join('\n'),
    plainText: pickBestCleanText(plainTexts, htmlTexts),
    inlineRefs,
  };
}

function parseSender(fromHeader: string): { senderName: string; senderEmail: string } {
  const match = fromHeader.match(/^(.*?)\s*<([^>]+)>$/);
  if (match) {
    const name = match[1].replace(/^["']|["']$/g, '').trim();
    const email = match[2].trim();
    return {
      senderName: name || email,
      senderEmail: email,
    };
  }
  const cleaned = fromHeader.trim();
  return {
    senderName: cleaned || 'Bilinmeyen Gönderen',
    senderEmail: cleaned,
  };
}

function getHeaderValue(headers: GmailHeader[] | undefined, target: string): string {
  if (!headers) return '';
  const lower = target.toLowerCase();
  const found = headers.find((h) => (h.name || '').toLowerCase() === lower);
  return found?.value?.trim() || '';
}

function parseGmailMessage(raw: GmailMessageRaw): ParsedEmail {
  const headers = raw.payload?.headers;
  const from = getHeaderValue(headers, 'From');
  const to = getHeaderValue(headers, 'To');
  const cc = getHeaderValue(headers, 'Cc');
  const subject = getHeaderValue(headers, 'Subject') || '(Konusuz İleti)';
  const date = getHeaderValue(headers, 'Date');
  const { senderName, senderEmail } = parseSender(from);
  const labelIds = Array.isArray(raw.labelIds) ? raw.labelIds : [];
  const extracted = extractBodyFromPayload(raw.payload);
  const cleanSnippet = cleanPlainEmailText(raw.snippet || '');
  const bodyText = (extracted || cleanSnippet || '').slice(0, 4000);

  return {
    id: raw.id,
    threadId: raw.threadId,
    from,
    senderName,
    senderEmail,
    to,
    cc,
    subject,
    date,
    internalDate: Number(raw.internalDate || 0),
    snippet: cleanSnippet,
    bodyText,
    isUnread: labelIds.includes('UNREAD'),
    labelIds,
  };
}

function formatGraphRecipients(list?: GraphEmailAddress[]): string {
  if (!Array.isArray(list) || list.length === 0) return '';
  return list
    .map((item) => {
      const name = item.emailAddress?.name?.trim() || '';
      const addr = item.emailAddress?.address?.trim() || '';
      if (name && addr && name !== addr) return `${name} <${addr}>`;
      return addr || name;
    })
    .filter(Boolean)
    .join(', ');
}

function parseGraphMessage(raw: GraphMessageRaw): ParsedEmail {
  const senderName =
    raw.from?.emailAddress?.name?.trim() ||
    raw.from?.emailAddress?.address?.trim() ||
    'Bilinmeyen Gönderen';
  const senderEmail = raw.from?.emailAddress?.address?.trim() || '';
  const from =
    senderName && senderEmail && senderName !== senderEmail
      ? `${senderName} <${senderEmail}>`
      : senderEmail || senderName;

  const content = raw.body?.content || '';
  const isHtml = (raw.body?.contentType || '').toLowerCase() === 'html';
  const cleanedBody = isHtml
    ? stripHtmlToCleanText(content)
    : cleanPlainEmailText(content);
  const cleanPreview = cleanPlainEmailText(raw.bodyPreview || '');
  const bodyText = (cleanedBody || cleanPreview || '').slice(0, 4000);
  const receivedMs = raw.receivedDateTime ? Date.parse(raw.receivedDateTime) : 0;

  return {
    id: raw.id,
    threadId: raw.conversationId || raw.id,
    webLink: raw.webLink,
    from,
    senderName,
    senderEmail,
    to: formatGraphRecipients(raw.toRecipients),
    cc: formatGraphRecipients(raw.ccRecipients),
    subject: raw.subject?.trim() || '(Konusuz İleti)',
    date: raw.receivedDateTime || '',
    internalDate: Number.isFinite(receivedMs) ? receivedMs : 0,
    snippet: cleanPreview,
    bodyText,
    isUnread: raw.isRead === false,
    labelIds: raw.isRead === false ? ['UNREAD'] : [],
  };
}

interface GmailProfileResult {
  emailAddress: string;
  status: number;
  errorCode?: 'expired_or_invalid' | 'insufficient_scope' | 'gmail_api_disabled' | 'unknown';
  errorMessage?: string;
}

const gmailProfileCache = new Map<string, { emailAddress: string; expiresAt: number }>();

async function fetchGmailProfile(accessToken: string): Promise<GmailProfileResult> {
  const tokenHash = crypto.createHash('sha256').update(accessToken, 'utf8').digest('hex');
  const cached = gmailProfileCache.get(tokenHash);
  if (cached && cached.expiresAt > Date.now()) {
    return { emailAddress: cached.emailAddress, status: 200 };
  }

  const res = await fetch('https://gmail.googleapis.com/gmail/v1/users/me/profile', {
    headers: { Authorization: `Bearer ${accessToken}` },
  });
  if (res.ok) {
    const data = (await res.json()) as { emailAddress?: string };
    const emailAddress = data.emailAddress || '';
    if (gmailProfileCache.size >= 500) {
      const oldest = gmailProfileCache.keys().next().value;
      if (oldest) gmailProfileCache.delete(oldest);
    }
    gmailProfileCache.set(tokenHash, {
      emailAddress,
      expiresAt: Date.now() + 2 * 60 * 1000,
    });
    return { emailAddress, status: 200 };
  }

  let rawText = '';
  let googleMessage = '';
  let googleReason = '';
  try {
    rawText = await res.text();
    const parsed = JSON.parse(rawText) as {
      error?: {
        message?: string;
        status?: string;
        errors?: Array<{ reason?: string; message?: string }>;
        details?: Array<{ reason?: string }>;
      };
    };
    googleMessage = parsed.error?.message || '';
    googleReason =
      parsed.error?.errors?.[0]?.reason ||
      parsed.error?.details?.[0]?.reason ||
      parsed.error?.status ||
      '';
  } catch {
    // Keep rawText fallback
  }

  const combined = `${googleReason} ${googleMessage} ${rawText}`.toLowerCase();
  if (res.status === 401) {
    return {
      emailAddress: '',
      status: 401,
      errorCode: 'expired_or_invalid',
      errorMessage: 'Gmail oturumunuzun süresi doldu veya geçersiz. Lütfen yeniden giriş yapın.',
    };
  }
  if (
    res.status === 403 &&
    (combined.includes('insufficient') ||
      combined.includes('scope') ||
      combined.includes('access_token_scope_insufficient'))
  ) {
    return {
      emailAddress: '',
      status: 403,
      errorCode: 'insufficient_scope',
      errorMessage:
        'Gmail okuma ve düzenleme izni verilmemiş görünüyor. Lütfen Google izin ekranındaki Gmail erişim kutucuğunu işaretleyip yeniden bağlanın.',
    };
  }
  if (
    res.status === 403 &&
    (combined.includes('service_disabled') ||
      combined.includes('accessnotconfigured') ||
      combined.includes('gmail api has not been used'))
  ) {
    return {
      emailAddress: '',
      status: 403,
      errorCode: 'gmail_api_disabled',
      errorMessage:
        'Google Cloud projesinde Gmail API etkinleştirilmemiş görünüyor. Google Cloud Console üzerinden Gmail API servisini etkinleştirin.',
    };
  }

  return {
    emailAddress: '',
    status: res.status,
    errorCode: 'unknown',
    errorMessage: googleMessage
      ? `Gmail erişim hatası (${res.status}): ${googleMessage}`
      : `Gmail erişim izni doğrulanamadı (${res.status}). Lütfen tekrar giriş yapın.`,
  };
}

async function getValidOutlookSession(req: Request): Promise<{
  sessionId: string;
  session: OutlookSessionEntry;
} | null> {
  const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
  const session = getOutlookSession(sid);
  if (!sid || !session) return null;

  // Refresh token proactively if expiring within 60 seconds
  if (session.tokenExpiresAt <= Date.now() + 60_000 && session.refreshToken) {
    const clientId = process.env['MICROSOFT_CLIENT_ID'] || '';
    const clientSecret = process.env['MICROSOFT_CLIENT_SECRET'] || '';
    if (!clientId || !clientSecret) return null;

    try {
      const refreshRes = await fetch(MICROSOFT_TOKEN_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          client_id: clientId,
          client_secret: clientSecret,
          grant_type: 'refresh_token',
          refresh_token: session.refreshToken,
          scope: MICROSOFT_SCOPES,
        }),
      });
      if (!refreshRes.ok) {
        deleteOutlookSession(sid);
        return null;
      }
      const tokenData = (await refreshRes.json()) as {
        access_token?: string;
        refresh_token?: string;
        expires_in?: number;
      };
      if (!tokenData.access_token) {
        deleteOutlookSession(sid);
        return null;
      }
      const updated: Omit<OutlookSessionEntry, 'expiresAt'> = {
        accessToken: tokenData.access_token,
        refreshToken: tokenData.refresh_token || session.refreshToken,
        tokenExpiresAt: Date.now() + Number(tokenData.expires_in || 3600) * 1000,
        userEmail: session.userEmail,
        displayName: session.displayName,
      };
      saveOutlookSession(sid, updated);
      const refreshed = getOutlookSession(sid);
      return refreshed ? { sessionId: sid, session: refreshed } : null;
    } catch {
      return null;
    }
  }

  return { sessionId: sid, session };
}

async function runWithConcurrency<T, R>(
  items: T[],
  limit: number,
  worker: (item: T) => Promise<R>
): Promise<R[]> {
  const results: R[] = new Array(items.length);
  let index = 0;

  const runners = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (index < items.length) {
      const current = index++;
      results[current] = await worker(items[current]);
    }
  });

  await Promise.all(runners);
  return results;
}

const app = express();
app.set('trust proxy', 1);
app.use(express.json({ limit: '4mb' }));
app.use(cookieParser());

app.get('/api/health', (_req: Request, res: Response) => {
  res.json({ ok: true });
});

/* ---------------- Microsoft Outlook OAuth Routes ---------------- */

app.get('/api/auth/config-status', (_req: Request, res: Response) => {
  const clientId = process.env['MICROSOFT_CLIENT_ID']?.trim();
  const clientSecret = process.env['MICROSOFT_CLIENT_SECRET']?.trim();
  res.json({
    outlookConfigured: Boolean(clientId && clientSecret),
    redirectUri: getRedirectUri('/auth/callback'),
  });
});

app.get('/api/auth/url', (_req: Request, res: Response) => {
  const clientId = process.env['MICROSOFT_CLIENT_ID']?.trim();
  const clientSecret = process.env['MICROSOFT_CLIENT_SECRET']?.trim();
  if (!clientId || !clientSecret) {
    res.status(400).json({
      missingConfig: true,
      error:
        'Outlook bağlantısı için MICROSOFT_CLIENT_ID ve MICROSOFT_CLIENT_SECRET değerlerini Settings > Secrets panelinden tanımlamanız gerekir.',
    });
    return;
  }

  const { state, nonce, codeChallenge } = createOAuthState();
  res.cookie(STATE_COOKIE_NAME, nonce, {
    ...STATE_COOKIE_BASE,
    maxAge: 10 * 60 * 1000,
  });

  const params = new URLSearchParams({
    client_id: clientId,
    response_type: 'code',
    redirect_uri: getRedirectUri('/auth/callback'),
    response_mode: 'query',
    scope: MICROSOFT_SCOPES,
    state,
    code_challenge: codeChallenge,
    code_challenge_method: 'S256',
    prompt: 'select_account',
  });

  res.json({ url: `${MICROSOFT_AUTHORIZE_URL}?${params.toString()}` });
});

app.get(['/auth/callback', '/auth/callback/'], async (req: Request, res: Response) => {
  const error = typeof req.query['error'] === 'string' ? req.query['error'] : undefined;
  const errorDescription =
    typeof req.query['error_description'] === 'string'
      ? req.query['error_description']
      : undefined;
  const code = typeof req.query['code'] === 'string' ? req.query['code'] : undefined;
  const state = typeof req.query['state'] === 'string' ? req.query['state'] : undefined;
  const stateNonce = req.cookies?.[STATE_COOKIE_NAME] as string | undefined;

  res.clearCookie(STATE_COOKIE_NAME, STATE_COOKIE_BASE);

  const stateResult = consumeOAuthState(state, stateNonce);
  if (error || !code || !stateResult.valid) {
    res
      .status(400)
      .type('html')
      .send(renderOAuthCallbackHtml(false, errorDescription || error || 'Geçersiz OAuth durumu'));
    return;
  }

  try {
    const clientId = process.env['MICROSOFT_CLIENT_ID']?.trim() || '';
    const clientSecret = process.env['MICROSOFT_CLIENT_SECRET']?.trim() || '';

    const tokenResp = await fetch(MICROSOFT_TOKEN_URL, {
      method: 'POST',
      headers: {
        Accept: 'application/json',
        'Content-Type': 'application/x-www-form-urlencoded',
      },
      body: new URLSearchParams({
        client_id: clientId,
        client_secret: clientSecret,
        grant_type: 'authorization_code',
        code,
        redirect_uri: getRedirectUri('/auth/callback'),
        code_verifier: stateResult.codeVerifier,
      }),
    });

    const tokenData = (await tokenResp.json()) as {
      access_token?: string;
      refresh_token?: string;
      expires_in?: number;
      error?: string;
      error_description?: string;
    };

    if (!tokenResp.ok || !tokenData.access_token) {
      throw new Error(tokenData.error_description || tokenData.error || 'Token alımı başarısız');
    }

    const meRes = await fetch(
      'https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName',
      {
        headers: { Authorization: `Bearer ${tokenData.access_token}` },
      }
    );

    let userEmail = '';
    let displayName = 'Outlook Hesabı';
    if (meRes.ok) {
      const meData = (await meRes.json()) as {
        displayName?: string;
        mail?: string;
        userPrincipalName?: string;
      };
      userEmail = meData.mail || meData.userPrincipalName || '';
      displayName = meData.displayName || userEmail || 'Outlook Hesabı';
    }

    const sessionId = crypto.randomBytes(32).toString('hex');
    saveOutlookSession(sessionId, {
      accessToken: tokenData.access_token,
      refreshToken: tokenData.refresh_token,
      tokenExpiresAt: Date.now() + Number(tokenData.expires_in || 3600) * 1000,
      userEmail,
      displayName,
    });

    res.cookie(SESSION_COOKIE_NAME, sessionId, {
      ...BASE_COOKIE_OPTIONS,
      maxAge: 7 * 24 * 60 * 60 * 1000,
    });
    res.type('html').send(renderOAuthCallbackHtml(true));
  } catch (err) {
    console.error('Microsoft OAuth callback error:', err);
    res
      .status(500)
      .type('html')
      .send(renderOAuthCallbackHtml(false, 'Outlook oturum değişimi başarısız oldu'));
  }
});

app.get('/api/auth/status', async (req: Request, res: Response) => {
  const valid = await getValidOutlookSession(req);
  if (!valid) {
    res.json({ connected: false, userEmail: '', displayName: '' });
    return;
  }
  res.json({
    connected: true,
    userEmail: valid.session.userEmail,
    displayName: valid.session.displayName,
  });
});

app.post('/api/auth/logout', (req: Request, res: Response) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Geçersiz istek kaynağı.' });
    return;
  }
  const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
  deleteOutlookSession(sid);
  res.clearCookie(SESSION_COOKIE_NAME, BASE_COOKIE_OPTIONS);
  res.json({ ok: true });
});

/* ---------------- Gmail Session Persistence Routes (HttpOnly Cookie) ---------------- */

app.get('/api/gmail/session', (req: Request, res: Response) => {
  res.setHeader('Cache-Control', 'no-store');
  const sid = req.cookies?.[GMAIL_SESSION_COOKIE_NAME] as string | undefined;
  const session = getGmailSession(sid);
  if (!session) {
    if (sid) {
      res.clearCookie(GMAIL_SESSION_COOKIE_NAME, BASE_COOKIE_OPTIONS);
    }
    res.json({ connected: false, userEmail: '', accessToken: '', expiresAt: 0 });
    return;
  }
  res.json({
    connected: true,
    userEmail: session.userEmail,
    accessToken: session.accessToken,
    expiresAt: session.tokenExpiresAt,
  });
});

app.post('/api/gmail/session', async (req: Request, res: Response) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Geçersiz istek kaynağı.' });
    return;
  }
  res.setHeader('Cache-Control', 'no-store');

  const accessToken = getBearerToken(req);
  if (!accessToken) {
    res.status(401).json({ error: 'Geçerli Gmail erişim anahtarı gönderilmedi.' });
    return;
  }

  try {
    const profile = await fetchGmailProfile(accessToken);
    if (profile.status !== 200 || !profile.emailAddress) {
      res.status(profile.status === 403 ? 403 : 401).json({
        error: profile.errorMessage || 'Gmail erişim anahtarı doğrulanamadı.',
        errorCode: profile.errorCode,
      });
      return;
    }

    const oldSid = req.cookies?.[GMAIL_SESSION_COOKIE_NAME] as string | undefined;
    if (oldSid) {
      deleteGmailSession(oldSid);
    }

    const rawTtl = Number((req.body as { expiresInSec?: unknown } | undefined)?.expiresInSec);
    const safeTtlSec = Number.isFinite(rawTtl)
      ? Math.max(60, Math.min(3600, Math.trunc(rawTtl)))
      : 3300;
    const tokenExpiresAt = Date.now() + safeTtlSec * 1000;
    const sessionId = crypto.randomBytes(32).toString('hex');

    saveGmailSession(sessionId, {
      accessToken,
      userEmail: profile.emailAddress,
      tokenExpiresAt,
    });

    res.cookie(GMAIL_SESSION_COOKIE_NAME, sessionId, {
      ...BASE_COOKIE_OPTIONS,
      maxAge: safeTtlSec * 1000,
    });

    res.json({
      ok: true,
      userEmail: profile.emailAddress,
      expiresAt: tokenExpiresAt,
    });
  } catch (err) {
    console.error('Gmail session persistence error:', err);
    res.status(500).json({ error: 'Gmail oturumu kaydedilirken bir hata oluştu.' });
  }
});

app.post('/api/gmail/logout', (req: Request, res: Response) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Geçersiz istek kaynağı.' });
    return;
  }
  const sid = req.cookies?.[GMAIL_SESSION_COOKIE_NAME] as string | undefined;
  deleteGmailSession(sid);
  res.clearCookie(GMAIL_SESSION_COOKIE_NAME, BASE_COOKIE_OPTIONS);
  res.json({ ok: true });
});

/* ---------------- Microsoft Outlook Graph API Routes ---------------- */

app.get('/api/outlook/emails', async (req: Request, res: Response) => {
  const auth = await getValidOutlookSession(req);
  if (!auth) {
    res.status(401).json({ error: 'Outlook oturumu bulunamadı veya süresi doldu.' });
    return;
  }

  const scope = req.query['scope'] === 'recent' ? 'recent' : 'unread';
  const requestedMax = Number(req.query['maxResults'] || 20);
  const maxResults = Number.isFinite(requestedMax)
    ? Math.max(5, Math.min(25, Math.trunc(requestedMax)))
    : 20;

  try {
    const params = new URLSearchParams({
      $top: String(maxResults),
      $orderby: 'receivedDateTime desc',
      $select:
        'id,conversationId,webLink,subject,from,toRecipients,ccRecipients,receivedDateTime,bodyPreview,body,isRead',
    });
    if (scope === 'unread') {
      params.set('$filter', 'isRead eq false');
    }

    const graphRes = await fetch(
      `https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?${params.toString()}`,
      {
        headers: {
          Authorization: `Bearer ${auth.session.accessToken}`,
          Prefer: 'outlook.body-content-type="text"',
        },
      }
    );

    if (graphRes.status === 401) {
      deleteOutlookSession(auth.sessionId);
      res.clearCookie(SESSION_COOKIE_NAME, BASE_COOKIE_OPTIONS);
      res.status(401).json({ error: 'Outlook erişim süresi doldu. Lütfen tekrar bağlanın.' });
      return;
    }

    if (!graphRes.ok) {
      const errText = await graphRes.text();
      res.status(graphRes.status).json({
        error: `Outlook iletileri alınamadı (${graphRes.status}).`,
        details: errText,
      });
      return;
    }

    const data = (await graphRes.json()) as { value?: GraphMessageRaw[] };
    const emails = (data.value || []).map(parseGraphMessage);

    res.json({
      userEmail: auth.session.userEmail,
      scope,
      emails,
    });
  } catch (error) {
    console.error('Error fetching Outlook messages:', error);
    res.status(500).json({ error: 'Outlook mesajları alınırken beklenmeyen bir hata oluştu.' });
  }
});

app.post('/api/outlook/move-to-folder', async (req: Request, res: Response) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Geçersiz istek kaynağı.' });
    return;
  }

  const auth = await getValidOutlookSession(req);
  if (!auth) {
    res.status(401).json({ error: 'Outlook oturumu bulunamadı veya süresi doldu.' });
    return;
  }

  const body = req.body as {
    messageIds?: unknown;
    folderName?: unknown;
    items?: Array<{ messageId?: unknown; folderName?: unknown }>;
    markAsRead?: unknown;
  };

  const defaultFolderName =
    typeof body.folderName === 'string' && body.folderName.trim().length > 0
      ? body.folderName.trim().slice(0, 60)
      : 'İlgisiz Postalar';

  const normalizedItems: Array<{ messageId: string; folderName: string }> = [];
  if (Array.isArray(body?.items)) {
    for (const raw of body.items.slice(0, 50)) {
      if (typeof raw?.messageId === 'string' && raw.messageId.trim()) {
        const fname =
          typeof raw.folderName === 'string' && raw.folderName.trim()
            ? raw.folderName.replace(/[/\\<>:"|?*]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 48)
            : defaultFolderName;
        normalizedItems.push({
          messageId: raw.messageId.trim(),
          folderName: fname || defaultFolderName,
        });
      }
    }
  } else if (Array.isArray(body?.messageIds)) {
    for (const id of body.messageIds.slice(0, 50)) {
      if (typeof id === 'string' && id.trim()) {
        normalizedItems.push({ messageId: id.trim(), folderName: defaultFolderName });
      }
    }
  } else {
    res.status(400).json({ error: 'Geçersiz ileti listesi.' });
    return;
  }

  if (normalizedItems.length === 0) {
    res.status(400).json({ error: 'Taşınacak ileti seçilmedi.' });
    return;
  }

  const markAsRead = Boolean(body.markAsRead);

  try {
    const foldersRes = await fetch(
      'https://graph.microsoft.com/v1.0/me/mailFolders?$top=100&$select=id,displayName',
      {
        headers: { Authorization: `Bearer ${auth.session.accessToken}` },
      }
    );

    if (foldersRes.status === 401) {
      deleteOutlookSession(auth.sessionId);
      res.clearCookie(SESSION_COOKIE_NAME, BASE_COOKIE_OPTIONS);
      res.status(401).json({ error: 'Outlook erişim süresi doldu. Lütfen tekrar bağlanın.' });
      return;
    }

    if (!foldersRes.ok) {
      res.status(foldersRes.status).json({ error: 'Outlook klasör listesi alınamadı.' });
      return;
    }

    const foldersData = (await foldersRes.json()) as {
      value?: Array<{ id: string; displayName: string }>;
    };
    const folderByLowerName = new Map<string, { id: string; displayName: string }>();
    for (const f of foldersData.value || []) {
      folderByLowerName.set(f.displayName.trim().toLowerCase(), f);
    }

    const distinctNames = new Map<string, string>();
    for (const item of normalizedItems) {
      const key = item.folderName.toLowerCase();
      if (!distinctNames.has(key)) {
        distinctNames.set(key, item.folderName);
      }
    }

    const createdFolders: string[] = [];
    for (const [lowerKey, displayName] of distinctNames.entries()) {
      if (folderByLowerName.has(lowerKey)) continue;
      const createRes = await fetch('https://graph.microsoft.com/v1.0/me/mailFolders', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${auth.session.accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ displayName }),
      });

      if (!createRes.ok) {
        const errText = await createRes.text();
        res.status(createRes.status).json({
          error: `"${displayName}" klasörü oluşturulamadı.`,
          details: errText,
        });
        return;
      }

      const created = (await createRes.json()) as { id: string; displayName: string };
      folderByLowerName.set(lowerKey, created);
      createdFolders.push(created.displayName);
    }

    const movedResults = await runWithConcurrency(normalizedItems, 5, async (item) => {
      const targetFolder = folderByLowerName.get(item.folderName.toLowerCase());
      if (!targetFolder) return null;

      if (markAsRead) {
        await fetch(
          `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(item.messageId)}`,
          {
            method: 'PATCH',
            headers: {
              Authorization: `Bearer ${auth.session.accessToken}`,
              'Content-Type': 'application/json',
            },
            body: JSON.stringify({ isRead: true }),
          }
        );
      }

      const moveRes = await fetch(
        `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(item.messageId)}/move`,
        {
          method: 'POST',
          headers: {
            Authorization: `Bearer ${auth.session.accessToken}`,
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({ destinationId: targetFolder.id }),
        }
      );

      return moveRes.ok ? { id: item.messageId, folderName: targetFolder.displayName } : null;
    });

    const movedItems = movedResults.filter(
      (entry): entry is { id: string; folderName: string } => entry !== null
    );
    if (movedItems.length === 0) {
      res.status(500).json({ error: 'Seçilen iletiler hedef klasörlere taşınamadı.' });
      return;
    }

    const uniqueUsedFolders = Array.from(new Set(movedItems.map((m) => m.folderName)));
    res.json({
      success: true,
      movedIds: movedItems.map((m) => m.id),
      movedItems,
      createdFolders,
      folderName: uniqueUsedFolders.length === 1 ? uniqueUsedFolders[0] : uniqueUsedFolders.join(', '),
      folderCreated: createdFolders.length > 0,
    });
  } catch (error) {
    console.error('Failed to move Outlook messages:', error);
    res.status(500).json({ error: 'İletiler klasöre taşınırken bir hata oluştu.' });
  }
});

app.post('/api/outlook/mark-read', async (req: Request, res: Response) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Geçersiz istek kaynağı.' });
    return;
  }

  const auth = await getValidOutlookSession(req);
  if (!auth) {
    res.status(401).json({ error: 'Outlook oturumu bulunamadı veya süresi doldu.' });
    return;
  }

  const body = req.body as { messageIds?: unknown };
  if (!Array.isArray(body?.messageIds)) {
    res.status(400).json({ error: 'Geçersiz ileti listesi.' });
    return;
  }

  const messageIds = body.messageIds
    .filter((id): id is string => typeof id === 'string' && id.trim().length > 0)
    .slice(0, 50);

  if (messageIds.length === 0) {
    res.status(400).json({ error: 'Okundu işaretlenecek ileti seçilmedi.' });
    return;
  }

  try {
    const markedResults = await runWithConcurrency(messageIds, 5, async (id) => {
      const patchRes = await fetch(
        `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(id)}`,
        {
          method: 'PATCH',
          headers: {
            Authorization: `Bearer ${auth.session.accessToken}`,
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({ isRead: true }),
        }
      );
      return patchRes.ok ? id : null;
    });

    const markedIds = markedResults.filter((id): id is string => id !== null);
    if (markedIds.length === 0) {
      res.status(500).json({ error: 'Outlook üzerinde okundu işaretleme başarısız oldu.' });
      return;
    }

    res.json({ success: true, markedIds });
  } catch (error) {
    console.error('Failed to mark Outlook messages as read:', error);
    res.status(500).json({ error: 'İletiler okundu işaretlenirken bir hata oluştu.' });
  }
});

app.get('/api/outlook/thread/:conversationId', async (req: Request, res: Response) => {
  const auth = await getValidOutlookSession(req);
  if (!auth) {
    res.status(401).json({ error: 'Outlook oturumu bulunamadı veya süresi doldu.' });
    return;
  }

  const rawConvId = typeof req.params['conversationId'] === 'string' ? req.params['conversationId'].trim() : '';
  const fallbackMessageId =
    typeof req.query['messageId'] === 'string' ? req.query['messageId'].trim() : '';

  if (!rawConvId || rawConvId.length > 220) {
    res.status(400).json({ error: 'Geçersiz konuşma kimliği.' });
    return;
  }

  try {
    const escapedConv = rawConvId.replace(/'/g, "''");
    const params = new URLSearchParams({
      $filter: `conversationId eq '${escapedConv}'`,
      $top: '20',
      $select:
        'id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,bodyPreview,body,isRead,hasAttachments',
    });

    const listRes = await fetch(
      `https://graph.microsoft.com/v1.0/me/messages?${params.toString()}`,
      {
        headers: { Authorization: `Bearer ${auth.session.accessToken}` },
        signal: AbortSignal.timeout(8000),
      }
    );

    let rawMessages: GraphMessageRaw[] = [];
    if (listRes.ok) {
      const listJson = (await listRes.json()) as { value?: GraphMessageRaw[] };
      rawMessages = listJson.value || [];
    }

    if (rawMessages.length === 0 && fallbackMessageId) {
      const singleRes = await fetch(
        `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(
          fallbackMessageId
        )}?$select=id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,bodyPreview,body,isRead,hasAttachments`,
        {
          headers: { Authorization: `Bearer ${auth.session.accessToken}` },
          signal: AbortSignal.timeout(8000),
        }
      );
      if (singleRes.ok) {
        rawMessages = [(await singleRes.json()) as GraphMessageRaw];
      }
    }

    const myEmail = (auth.session.userEmail || '').toLowerCase();

    const items = await runWithConcurrency(rawMessages, 4, async (msg): Promise<ThreadEmailItem> => {
      const parsed = parseGraphMessage(msg);
      const rawContent = msg.body?.content || '';
      const isHtml = (msg.body?.contentType || '').toLowerCase() === 'html';
      const cidMap = new Map<string, string>();

      if (isHtml && msg.hasAttachments && rawContent.toLowerCase().includes('cid:')) {
        try {
          const attRes = await fetch(
            `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(msg.id)}/attachments?$top=10`,
            {
              headers: { Authorization: `Bearer ${auth.session.accessToken}` },
              signal: AbortSignal.timeout(5000),
            }
          );
          if (attRes.ok) {
            const attJson = (await attRes.json()) as {
              value?: Array<{
                contentType?: string;
                contentId?: string;
                isInline?: boolean;
                contentBytes?: string;
              }>;
            };
            for (const att of attJson.value || []) {
              const cid = (att.contentId || '').replace(/^<|>$/g, '').trim().toLowerCase();
              const mime = (att.contentType || '').toLowerCase();
              if (
                cid &&
                att.contentBytes &&
                /^image\/(png|jpeg|jpg|gif|webp)$/i.test(mime) &&
                att.contentBytes.length <= 600_000
              ) {
                cidMap.set(cid, `data:${mime};base64,${att.contentBytes}`);
              }
            }
          }
        } catch {
          // Best-effort inline image resolution
        }
      }

      const bodyHtml = sanitizeEmailHtmlDocument(
        isHtml ? rawContent : '',
        parsed.bodyText,
        cidMap
      );

      return {
        id: parsed.id,
        threadId: parsed.threadId,
        from: parsed.from,
        senderName: parsed.senderName,
        senderEmail: parsed.senderEmail,
        to: parsed.to,
        cc: parsed.cc,
        subject: parsed.subject,
        date: parsed.date,
        internalDate: parsed.internalDate,
        snippet: parsed.snippet,
        bodyText: parsed.bodyText,
        bodyHtml,
        isUnread: parsed.isUnread,
        isSentByMe: Boolean(myEmail && parsed.senderEmail.toLowerCase() === myEmail),
      };
    });

    items.sort((a, b) => a.internalDate - b.internalDate);

    res.json({
      threadId: rawConvId,
      messages: items,
    });
  } catch (error) {
    console.error('Failed to fetch Outlook thread:', error);
    res.status(500).json({ error: 'Outlook mail silsilesi alınırken hata oluştu.' });
  }
});

/* ---------------- Gmail Workspace API Routes ---------------- */

app.get('/api/emails', async (req: Request, res: Response) => {
  const accessToken = getBearerToken(req);
  if (!accessToken) {
    res.status(401).json({ error: 'Oturum anahtarı eksik. Lütfen yeniden giriş yapın.' });
    return;
  }

  const scope = req.query['scope'] === 'recent' ? 'recent' : 'unread';
  const requestedMax = Number(req.query['maxResults'] || 20);
  const maxResults = Number.isFinite(requestedMax)
    ? Math.max(5, Math.min(25, Math.trunc(requestedMax)))
    : 20;

  try {
    const query = scope === 'unread' ? 'in:inbox is:unread' : 'in:inbox';
    const listUrl = `https://gmail.googleapis.com/gmail/v1/users/me/messages?q=${encodeURIComponent(
      query
    )}&maxResults=${maxResults}`;

    const [profile, listRes] = await Promise.all([
      fetchGmailProfile(accessToken),
      fetch(listUrl, {
        headers: { Authorization: `Bearer ${accessToken}` },
      }),
    ]);

    if (profile.status !== 200) {
      res.status(profile.status).json({
        errorCode: profile.errorCode,
        error:
          profile.errorMessage ||
          'Gmail erişim izni geçersiz veya süresi dolmuş. Lütfen tekrar giriş yapın.',
      });
      return;
    }

    if (!listRes.ok) {
      const errBody = await listRes.text();
      res.status(listRes.status).json({
        error:
          listRes.status === 401
            ? 'Gmail oturumunuzun süresi doldu. Lütfen yeniden giriş yapın.'
            : `Gmail iletileri alınamadı (${listRes.status}).`,
        details: errBody,
      });
      return;
    }

    const listJson = (await listRes.json()) as { messages?: Array<{ id: string }> };
    const messageRefs = listJson.messages || [];

    if (messageRefs.length === 0) {
      res.json({
        userEmail: profile.emailAddress,
        scope,
        emails: [],
      });
      return;
    }

    const rawMessages = await runWithConcurrency(messageRefs, 12, async (ref) => {
      const detailRes = await fetch(
        `https://gmail.googleapis.com/gmail/v1/users/me/messages/${encodeURIComponent(
          ref.id
        )}?format=full`,
        {
          headers: { Authorization: `Bearer ${accessToken}` },
          signal: AbortSignal.timeout(8000),
        }
      );
      if (!detailRes.ok) {
        return null;
      }
      return (await detailRes.json()) as GmailMessageRaw;
    });

    const emails = rawMessages
      .filter((m): m is GmailMessageRaw => m !== null)
      .map(parseGmailMessage)
      .sort((a, b) => b.internalDate - a.internalDate);

    res.json({
      userEmail: profile.emailAddress,
      scope,
      emails,
    });
  } catch (error) {
    console.error('Error fetching Gmail messages:', error);
    res.status(500).json({ error: 'Gmail mesajları alınırken beklenmeyen bir hata oluştu.' });
  }
});

app.post('/api/emails/move-to-folder', async (req: Request, res: Response) => {
  const accessToken = getBearerToken(req);
  if (!accessToken) {
    res.status(401).json({ error: 'Oturum anahtarı eksik. Lütfen yeniden giriş yapın.' });
    return;
  }

  const body = req.body as {
    messageIds?: unknown;
    folderName?: unknown;
    items?: Array<{ messageId?: unknown; folderName?: unknown }>;
    markAsRead?: unknown;
  };

  const defaultFolderName =
    typeof body.folderName === 'string' && body.folderName.trim().length > 0
      ? body.folderName.trim().slice(0, 60)
      : 'İlgisiz Postalar';

  const normalizedItems: Array<{ messageId: string; folderName: string }> = [];
  if (Array.isArray(body?.items)) {
    for (const raw of body.items.slice(0, 50)) {
      if (typeof raw?.messageId === 'string' && raw.messageId.trim()) {
        const fname =
          typeof raw.folderName === 'string' && raw.folderName.trim()
            ? raw.folderName.replace(/[/\\<>:"|?*]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 48)
            : defaultFolderName;
        normalizedItems.push({
          messageId: raw.messageId.trim(),
          folderName: fname || defaultFolderName,
        });
      }
    }
  } else if (Array.isArray(body?.messageIds)) {
    for (const id of body.messageIds.slice(0, 50)) {
      if (typeof id === 'string' && id.trim()) {
        normalizedItems.push({ messageId: id.trim(), folderName: defaultFolderName });
      }
    }
  } else {
    res.status(400).json({ error: 'Geçersiz ileti kimliği listesi.' });
    return;
  }

  if (normalizedItems.length === 0) {
    res.status(400).json({ error: 'Taşınacak ileti seçilmedi.' });
    return;
  }

  const markAsRead = Boolean(body.markAsRead);

  try {
    const labelsRes = await fetch('https://gmail.googleapis.com/gmail/v1/users/me/labels', {
      headers: { Authorization: `Bearer ${accessToken}` },
    });

    if (!labelsRes.ok) {
      res.status(labelsRes.status).json({ error: 'Gmail etiketleri alınamadı.' });
      return;
    }

    const labelsData = (await labelsRes.json()) as {
      labels?: Array<{ id: string; name: string }>;
    };
    const labelByLowerName = new Map<string, { id: string; name: string }>();
    for (const l of labelsData.labels || []) {
      labelByLowerName.set(l.name.trim().toLowerCase(), l);
    }

    const groupedByFolder = new Map<string, { displayName: string; ids: string[] }>();
    for (const item of normalizedItems) {
      const lowerKey = item.folderName.toLowerCase();
      const existingGroup = groupedByFolder.get(lowerKey);
      if (existingGroup) {
        existingGroup.ids.push(item.messageId);
      } else {
        groupedByFolder.set(lowerKey, {
          displayName: item.folderName,
          ids: [item.messageId],
        });
      }
    }

    const createdFolders: string[] = [];
    for (const [lowerKey, group] of groupedByFolder.entries()) {
      if (labelByLowerName.has(lowerKey)) continue;
      const createRes = await fetch('https://gmail.googleapis.com/gmail/v1/users/me/labels', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          name: group.displayName,
          labelListVisibility: 'labelShow',
          messageListVisibility: 'show',
        }),
      });
      if (!createRes.ok) {
        res.status(createRes.status).json({ error: `"${group.displayName}" etiketi oluşturulamadı.` });
        return;
      }
      const created = (await createRes.json()) as { id: string; name: string };
      labelByLowerName.set(lowerKey, created);
      createdFolders.push(created.name);
    }

    const removeLabelIds = markAsRead ? ['INBOX', 'UNREAD'] : ['INBOX'];
    const movedItems: Array<{ id: string; folderName: string }> = [];

    for (const [lowerKey, group] of groupedByFolder.entries()) {
      const targetLabel = labelByLowerName.get(lowerKey);
      if (!targetLabel) continue;
      const modifyRes = await fetch(
        'https://gmail.googleapis.com/gmail/v1/users/me/messages/batchModify',
        {
          method: 'POST',
          headers: {
            Authorization: `Bearer ${accessToken}`,
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({
            ids: group.ids,
            addLabelIds: [targetLabel.id],
            removeLabelIds,
          }),
        }
      );

      if (!modifyRes.ok) {
        res.status(modifyRes.status).json({
          error: `"${targetLabel.name}" klasörüne taşıma başarısız oldu.`,
        });
        return;
      }

      for (const id of group.ids) {
        movedItems.push({ id, folderName: targetLabel.name });
      }
    }

    const uniqueUsedFolders = Array.from(new Set(movedItems.map((m) => m.folderName)));
    res.json({
      success: true,
      movedIds: movedItems.map((m) => m.id),
      movedItems,
      createdFolders,
      folderName: uniqueUsedFolders.length === 1 ? uniqueUsedFolders[0] : uniqueUsedFolders.join(', '),
      folderCreated: createdFolders.length > 0,
    });
  } catch (error) {
    console.error('Failed to move Gmail messages:', error);
    res.status(500).json({ error: 'İletiler taşınırken bir hata oluştu.' });
  }
});

app.post('/api/emails/mark-read', async (req: Request, res: Response) => {
  const accessToken = getBearerToken(req);
  if (!accessToken) {
    res.status(401).json({ error: 'Oturum anahtarı eksik. Lütfen yeniden giriş yapın.' });
    return;
  }

  const body = req.body as { messageIds?: unknown };
  if (!Array.isArray(body?.messageIds)) {
    res.status(400).json({ error: 'Geçersiz ileti kimliği listesi.' });
    return;
  }

  const messageIds = body.messageIds
    .filter((id): id is string => typeof id === 'string' && id.trim().length > 0)
    .slice(0, 50);

  if (messageIds.length === 0) {
    res.status(400).json({ error: 'Okundu işaretlenecek ileti seçilmedi.' });
    return;
  }

  try {
    const gmailRes = await fetch(
      'https://gmail.googleapis.com/gmail/v1/users/me/messages/batchModify',
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          ids: messageIds,
          removeLabelIds: ['UNREAD'],
        }),
      }
    );

    if (!gmailRes.ok) {
      const errText = await gmailRes.text();
      res.status(gmailRes.status).json({
        error:
          gmailRes.status === 401
            ? 'Gmail oturumunuzun süresi doldu. Lütfen yeniden giriş yapın.'
            : `Gmail üzerinde okundu işaretleme başarısız oldu (${gmailRes.status}).`,
        details: errText,
      });
      return;
    }

    res.json({
      success: true,
      markedIds: messageIds,
    });
  } catch (error) {
    console.error('Failed to mark messages as read:', error);
    res.status(500).json({ error: 'İletiler okundu işaretlenirken bir hata oluştu.' });
  }
});

app.get('/api/emails/thread/:threadId', async (req: Request, res: Response) => {
  const accessToken = getBearerToken(req);
  if (!accessToken) {
    res.status(401).json({ error: 'Oturum anahtarı eksik. Lütfen yeniden giriş yapın.' });
    return;
  }

  const threadId = typeof req.params['threadId'] === 'string' ? req.params['threadId'].trim() : '';
  if (!threadId || !/^[A-Za-z0-9_-]{1,128}$/.test(threadId)) {
    res.status(400).json({ error: 'Geçersiz konu zinciri kimliği.' });
    return;
  }

  try {
    const [profile, threadRes] = await Promise.all([
      fetchGmailProfile(accessToken),
      fetch(
        `https://gmail.googleapis.com/gmail/v1/users/me/threads/${encodeURIComponent(
          threadId
        )}?format=full`,
        {
          headers: { Authorization: `Bearer ${accessToken}` },
          signal: AbortSignal.timeout(8000),
        }
      ),
    ]);

    if (profile.status !== 200) {
      res.status(profile.status).json({
        error: profile.errorMessage || 'Gmail erişim izni doğrulanamadı.',
      });
      return;
    }

    if (!threadRes.ok) {
      res.status(threadRes.status).json({
        error:
          threadRes.status === 401
            ? 'Gmail oturumunuzun süresi doldu. Lütfen yeniden giriş yapın.'
            : `Gmail konuşma silsilesi alınamadı (${threadRes.status}).`,
      });
      return;
    }

    const threadJson = (await threadRes.json()) as { messages?: GmailMessageRaw[] };
    const rawMessages = (threadJson.messages || []).sort(
      (a, b) => Number(a.internalDate || 0) - Number(b.internalDate || 0)
    );
    const myEmail = (profile.emailAddress || '').toLowerCase();

    const items = await runWithConcurrency(rawMessages, 4, async (msg): Promise<ThreadEmailItem> => {
      const headers = msg.payload?.headers;
      const from = getHeaderValue(headers, 'From');
      const to = getHeaderValue(headers, 'To');
      const cc = getHeaderValue(headers, 'Cc');
      const subject = getHeaderValue(headers, 'Subject') || '(Konusuz İleti)';
      const date = getHeaderValue(headers, 'Date');
      const { senderName, senderEmail } = parseSender(from);
      const labelIds = Array.isArray(msg.labelIds) ? msg.labelIds : [];
      const cleanSnippet = stripInvisibleEmailArtifacts(decodeHtmlEntities(msg.snippet || '')).trim();
      const { rawHtml, plainText, inlineRefs } = extractHtmlAndInlineRefsFromPayload(msg.payload);

      const cidMap = new Map<string, string>();
      if (rawHtml && inlineRefs.length > 0) {
        const candidateRefs = inlineRefs
          .filter((ref) => /^image\/(png|jpeg|jpg|gif|webp)$/i.test(ref.mimeType))
          .slice(0, 8);

        await runWithConcurrency(candidateRefs, 4, async (ref) => {
          let b64 = ref.data || '';
          if (!b64 && ref.attachmentId) {
            try {
              const attRes = await fetch(
                `https://gmail.googleapis.com/gmail/v1/users/me/messages/${encodeURIComponent(
                  msg.id
                )}/attachments/${encodeURIComponent(ref.attachmentId)}`,
                {
                  headers: { Authorization: `Bearer ${accessToken}` },
                  signal: AbortSignal.timeout(4500),
                }
              );
              if (attRes.ok) {
                const attJson = (await attRes.json()) as { data?: string };
                b64 = attJson.data || '';
              }
            } catch {
              // Best-effort inline image fetch
            }
          }
          if (b64 && b64.length <= 650_000) {
            const stdBase64 = b64.replace(/-/g, '+').replace(/_/g, '/');
            cidMap.set(ref.cid, `data:${ref.mimeType};base64,${stdBase64}`);
          }
        });
      }

      const cleanText = (plainText || cleanSnippet || '').slice(0, 4000);
      const bodyHtml = sanitizeEmailHtmlDocument(rawHtml, cleanText, cidMap);

      return {
        id: msg.id,
        threadId: msg.threadId || threadId,
        from,
        senderName,
        senderEmail,
        to,
        cc,
        subject,
        date,
        internalDate: Number(msg.internalDate || 0),
        snippet: cleanSnippet,
        bodyText: cleanText,
        bodyHtml,
        isUnread: labelIds.includes('UNREAD'),
        isSentByMe: Boolean(myEmail && senderEmail.toLowerCase() === myEmail),
      };
    });

    res.json({
      threadId,
      messages: items,
    });
  } catch (error) {
    console.error('Failed to fetch Gmail thread:', error);
    res.status(500).json({ error: 'Gmail konuşma silsilesi alınırken hata oluştu.' });
  }
});

/* ---------------- Shared Auth & Fast AI Helpers ---------------- */

async function resolveAuthenticatedUser(
  req: Request,
  res: Response
): Promise<{ userEmail: string } | null> {
  const bearerToken = getBearerToken(req);
  if (bearerToken) {
    const profile = await fetchGmailProfile(bearerToken);
    if (profile.status !== 200) {
      res.status(profile.status).json({
        errorCode: profile.errorCode,
        error:
          profile.errorMessage ||
          'Gmail oturumunuzun süresi doldu. Lütfen yeniden giriş yapın.',
      });
      return null;
    }
    return { userEmail: profile.emailAddress || 'kullanıcı' };
  }

  if (req.method !== 'GET' && !isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Geçersiz istek kaynağı.' });
    return null;
  }

  const outlookAuth = await getValidOutlookSession(req);
  if (!outlookAuth) {
    res.status(401).json({ error: 'Oturum süresi doldu. Lütfen yeniden bağlanın.' });
    return null;
  }
  return { userEmail: outlookAuth.session.userEmail || 'kullanıcı' };
}

function extractJsonText(rawOutput: string): string {
  const trimmed = rawOutput.trim();
  const fenced = trimmed.match(/^```(?:json)?\s*([\s\S]*?)\s*```$/i);
  return fenced ? fenced[1].trim() : trimmed;
}

function chunkItems<T>(items: T[], size: number): T[][] {
  const chunks: T[][] = [];
  for (let i = 0; i < items.length; i += size) {
    chunks.push(items.slice(i, i + size));
  }
  return chunks;
}

function buildProfilePromptSection(profile: UserMailProfile): string {
  const parts: string[] = [];
  if (profile.preferredName) {
    parts.push(`- Kullanıcının adı/hitabı: ${profile.preferredName}`);
  }
  if (profile.roleSummary) {
    parts.push(`- Kullanıcının rolü ve bağlamı: ${profile.roleSummary}`);
  }
  if (profile.orientationText) {
    parts.push(`- Kullanıcının kendi oryantasyon / çalışma tanımı: ${profile.orientationText.slice(0, 700)}`);
  }
  if (profile.vipSenders.length > 0) {
    parts.push(`- Kullanıcının VIP / çok önemli saydığı kişi ve kurumlar: ${profile.vipSenders.join(', ')}`);
  }
  if (profile.priorityTopics.length > 0) {
    parts.push(`- Kullanıcının öncelikli konuları: ${profile.priorityTopics.join(', ')}`);
  }
  if (profile.mutedTopicsOrSenders.length > 0) {
    parts.push(`- Kullanıcının önemsiz/ilgisiz saydığı kaynaklar: ${profile.mutedTopicsOrSenders.join(', ')}`);
  }
  if (profile.notes.length > 0) {
    parts.push(`- Öğrenilen özel tercihler: ${profile.notes.join(' | ')}`);
  }
  return parts.length > 0 ? `\nKULLANICI HAKKINDA ÖĞRENİLEN BİLGİLER:\n${parts.join('\n')}` : '';
}

function buildServerExecutiveBrief(
  emails: ParsedEmail[],
  results: AnalyzedEmailResult[]
): string {
  const criticalCount = results.filter((r) => r.isCritical).length;
  const directCount = results.filter((r) => r.category === 'direct_action').length;
  const importantCount = results.filter((r) => r.category === 'important').length;
  const irrelevantCount = results.filter((r) => r.category === 'irrelevant').length;

  const byId = new Map(results.map((r) => [r.id, r]));
  const topHighlight = emails
    .map((e) => ({ email: e, res: byId.get(e.id) }))
    .filter((entry) => entry.res && (entry.res.isCritical || entry.res.category === 'direct_action'))
    .sort((a, b) => (a.res?.priorityRank || 99) - (b.res?.priorityRank || 99))[0];

  const lines: string[] = [
    `Toplam ${emails.length} e-posta hızla özetlendi.`,
  ];

  if (criticalCount > 0) {
    lines.push(
      `${criticalCount} çok önemli ileti öncelikli ilginizi bekliyor${
        topHighlight ? ` (en acili: ${topHighlight.email.senderName} — "${topHighlight.email.subject}")` : ''
      }.`
    );
  } else if (directCount > 0) {
    lines.push(
      `${directCount} iletide sizden doğrudan yanıt veya onay isteniyor${
        topHighlight ? ` (${topHighlight.email.senderName})` : ''
      }.`
    );
  } else {
    lines.push('Doğrudan onay veya acil yanıt bekleyen kritik bir ileti bulunmuyor.');
  }

  lines.push(
    `${importantCount} önemli bilgilendirme ve klasöre taşınmaya hazır ${irrelevantCount} ilgisiz ileti ayrıştırıldı.`
  );
  return lines.join(' ');
}

const serverAnalysisCache = new Map<string, { result: AnalyzedEmailResult; expiresAt: number }>();
const SERVER_ANALYSIS_TTL_MS = 2 * 60 * 60 * 1000;

function computeServerProfileSignature(
  customFocus: string,
  userProfile: UserMailProfile
): string {
  const stableContent = [
    customFocus.trim().toLowerCase(),
    userProfile.roleSummary.trim().toLowerCase(),
    (userProfile.orientationText || '').trim().toLowerCase(),
    userProfile.vipSenders.map((v) => v.trim().toLowerCase()).sort().join(','),
    userProfile.priorityTopics.map((t) => t.trim().toLowerCase()).sort().join(','),
    userProfile.mutedTopicsOrSenders.map((m) => m.trim().toLowerCase()).sort().join(','),
  ].join('|');
  return crypto.createHash('sha1').update(stableContent).digest('hex').slice(0, 12);
}

function computeUserRecipientRole(
  userEmail: string,
  toHeader: string,
  ccHeader: string
): 'to' | 'cc' | 'both' | 'other' {
  const needle = (userEmail || '').trim().toLowerCase();
  if (!needle || needle === 'kullanıcı') return 'other';
  const inTo = (toHeader || '').toLowerCase().includes(needle);
  const inCc = (ccHeader || '').toLowerCase().includes(needle);
  if (inTo && inCc) return 'both';
  if (inTo) return 'to';
  if (inCc) return 'cc';
  return 'other';
}

function buildFastAnalyzeSystemInstruction(
  userEmail: string,
  userProfile: UserMailProfile,
  customFocus: string
): string {
  const profileSection = buildProfilePromptSection(userProfile);
  return `Sen hızlı Türkçe yönetici posta asistanısın. Kullanıcı: "${userEmail}".${profileSection}
Her maili sınıflandır ve en kısa şekilde Türkçe özetle:
- category: "direct_action" (kullanıcıdan doğrudan yanıt/onay/belge/ödeme/toplantı veya sorumluluğu gereği aksiyon bekleniyorsa), "important" (bilgilendirme/finans/sevkiyat/ekip/güvenlik), "irrelevant" (bülten/reklam/promosyon/sosyal bildirim/platform bildirimi).
- KİME (TO) vs BİLGİ (CC) AYRIŞTIRMA KURALI (ÇOK ÖNEMLİ):
  * Her e-postada "recipientRole" ("to" / "cc" / "both" / "other"), "to" ve "cc" alanları verilir.
  * Kullanıcı "Kime (to)" kısmında olsa bile ileti genel duyuru, toplu bilgi, otomatik bildirim veya kullanıcının doğrudan karar/eylem gerektirmeyen bir işi ise "direct_action" YAPMA ("important" veya "irrelevant" yap).
  * Kullanıcı "Bilgi (cc)" kısmında olsa bile içerikte kullanıcıya/ünvanına hitap ediliyor, onayı/görüşü isteniyor veya kullanıcının oryantasyon/rol sorumluluğunu doğrudan ilgilendiriyorsa "direct_action" (gerekirse "isCritical": true) yap!
- isCritical: acil karar, finans onayı, VIP kişi veya kritik uyarı ise true, değilse false.
- summary: tek kısa cümle (en fazla 14 kelime).
- actionRequired: sadece direct_action ise en fazla 10 kelimelik net görev; değilse "".
- deadline: varsa son tarih/saat; yoksa "".
- reason: en fazla 8 kelime (To/CC ayrımı varsa kısaca belirt).
- suggestedFolder: yalnızca "irrelevant" ise kaynak/platform adına göre kısa klasör adı (ör. "LinkedIn", "Kick", "Trendyol", "YouTube"); değilse "".
- priorityRank: 1 (en acil) - 100 (en düşük).
- Girdi "id" değerlerini birebir koru.${customFocus ? `\n- Öncelik notu: "${customFocus}"` : ''}`;
}

const ANALYZE_RESPONSE_SCHEMA = {
  type: 'object' as const,
  properties: {
    items: {
      type: 'array' as const,
      items: {
        type: 'object' as const,
        properties: {
          id: { type: 'string' as const },
          category: {
            type: 'string' as const,
            enum: ['direct_action', 'important', 'irrelevant'],
          },
          isCritical: { type: 'boolean' as const },
          summary: { type: 'string' as const },
          actionRequired: { type: 'string' as const },
          deadline: { type: 'string' as const },
          reason: { type: 'string' as const },
          suggestedFolder: { type: 'string' as const },
          priorityRank: { type: 'integer' as const },
        },
        required: [
          'id',
          'category',
          'isCritical',
          'summary',
          'actionRequired',
          'deadline',
          'reason',
          'suggestedFolder',
          'priorityRank',
        ],
      },
    },
  },
  required: ['items'],
};

async function analyzeEmailChunkFast(
  chunk: ParsedEmail[],
  systemInstruction: string,
  userEmail: string,
  userProfile: UserMailProfile,
  profileSignature: string
): Promise<AnalyzedEmailResult[]> {
  const compactChunk = chunk.map((email) => ({
    id: email.id,
    from: email.senderName ? `${email.senderName} <${email.senderEmail}>` : email.from,
    to: (email.to || '').slice(0, 140),
    cc: (email.cc || '').slice(0, 140),
    recipientRole: computeUserRecipientRole(userEmail, email.to || '', email.cc || ''),
    subject: email.subject.slice(0, 140),
    snippet: (email.bodyText || email.snippet || '').replace(/\s+/g, ' ').trim().slice(0, 240),
  }));

  const interaction = await ai.interactions.create({
    model: 'gemini-3.5-flash-lite',
    system_instruction: systemInstruction,
    input: JSON.stringify(compactChunk),
    generation_config: {
      thinking_level: 'minimal',
    },
    store: false,
    response_format: {
      type: 'text',
      mime_type: 'application/json',
      schema: ANALYZE_RESPONSE_SCHEMA,
    },
  });

  const rawOutput = interaction.output_text?.trim();
  if (!rawOutput) {
    return [];
  }

  const parsed = JSON.parse(extractJsonText(rawOutput)) as {
    items?: Array<Partial<AnalyzedEmailResult> & { id: string }>;
  };

  const results: AnalyzedEmailResult[] = [];
  for (const found of parsed.items || []) {
    if (!found.id) continue;
    const category =
      found.category === 'direct_action' ||
      found.category === 'important' ||
      found.category === 'irrelevant'
        ? found.category
        : 'important';
    const sourceEmail = chunk.find((e) => e.id === found.id);
    const senderBlob = `${sourceEmail?.senderName || ''} ${sourceEmail?.senderEmail || ''}`.toLowerCase();
    const matchesVip = userProfile.vipSenders.some((vip) =>
      senderBlob.includes(vip.trim().toLowerCase())
    );
    const priorityRank =
      typeof found.priorityRank === 'number' && Number.isFinite(found.priorityRank)
        ? found.priorityRank
        : 50;

    const finalItem: AnalyzedEmailResult = {
      id: found.id,
      category,
      isCritical:
        category !== 'irrelevant' &&
        (Boolean(found.isCritical) || matchesVip || (category === 'direct_action' && priorityRank <= 20)),
      summary: found.summary || sourceEmail?.snippet || sourceEmail?.subject || '',
      actionRequired: category === 'direct_action' ? found.actionRequired || '' : '',
      deadline: found.deadline || '',
      reason: found.reason || '',
      suggestedFolder: category === 'irrelevant' ? (found.suggestedFolder || '').trim().slice(0, 48) : '',
      priorityRank,
    };

    if (serverAnalysisCache.size >= 1000) {
      const oldest = serverAnalysisCache.keys().next().value;
      if (oldest) serverAnalysisCache.delete(oldest);
    }
    serverAnalysisCache.set(`${userEmail.toLowerCase()}:${finalItem.id}:${profileSignature}`, {
      result: finalItem,
      expiresAt: Date.now() + SERVER_ANALYSIS_TTL_MS,
    });
    results.push(finalItem);
  }

  return results;
}

function mapGeminiError(error: unknown): { status: number; message: string } {
  const message = error instanceof Error ? error.message : String(error);
  if (
    message.includes('403') ||
    message.includes('PERMISSION_DENIED') ||
    message.includes('API_KEY_INVALID')
  ) {
    return {
      status: 403,
      message: 'Gemini API anahtarı geçersiz veya yetkisiz. Lütfen Settings > Secrets panelini kontrol edin.',
    };
  }
  if (message.includes('429') || message.includes('RESOURCE_EXHAUSTED')) {
    return {
      status: 429,
      message: 'Yapay zeka kullanım kotası geçici olarak doldu. Lütfen biraz bekleyip tekrar deneyin.',
    };
  }
  return { status: 500, message: 'E-postalar analiz edilirken bir hata oluştu.' };
}

/* ---------------- Shared Gemini AI Triage Routes ---------------- */

app.post('/api/emails/analyze', async (req: Request, res: Response) => {
  const authUser = await resolveAuthenticatedUser(req, res);
  if (!authUser) return;
  const { userEmail } = authUser;

  if (!process.env['GEMINI_API_KEY']) {
    res.status(500).json({ error: 'Sunucu yapılandırmasında Gemini API anahtarı bulunamadı.' });
    return;
  }

  const body = req.body as { emails?: ParsedEmail[]; customFocus?: string };
  if (!Array.isArray(body?.emails)) {
    res.status(400).json({ error: 'Analiz edilecek e-posta listesi geçersiz.' });
    return;
  }

  const emails = body.emails.slice(0, 25);
  if (emails.length === 0) {
    res.json({
      executiveBrief: 'İncelenecek e-posta bulunamadı.',
      analyzedAt: new Date().toISOString(),
      userEmail,
      results: [],
    });
    return;
  }

  try {
    const customFocus =
      typeof body.customFocus === 'string' && body.customFocus.trim().length > 0
        ? body.customFocus.trim().slice(0, 300)
        : '';

    const userProfile = getUserMailProfile(userEmail);
    const profileSignature = computeServerProfileSignature(customFocus, userProfile);

    const now = Date.now();
    const cachedMap = new Map<string, AnalyzedEmailResult>();
    const uncachedEmails: ParsedEmail[] = [];

    for (const email of emails) {
      const cacheKey = `${userEmail.toLowerCase()}:${email.id}:${profileSignature}`;
      const cached = serverAnalysisCache.get(cacheKey);
      if (cached && cached.expiresAt > now) {
        cachedMap.set(email.id, cached.result);
      } else {
        uncachedEmails.push(email);
      }
    }

    if (uncachedEmails.length > 0) {
      const systemInstruction = buildFastAnalyzeSystemInstruction(userEmail, userProfile, customFocus);
      const chunks = chunkItems(uncachedEmails, 3);
      const chunkResults = await Promise.all(
        chunks.map((chunk) =>
          analyzeEmailChunkFast(chunk, systemInstruction, userEmail, userProfile, profileSignature)
        )
      );

      for (const item of chunkResults.flat()) {
        cachedMap.set(item.id, item);
      }
    }

    const normalizedResults: AnalyzedEmailResult[] = emails.map((email, idx) => {
      const found = cachedMap.get(email.id);
      if (found) return found;
      return {
        id: email.id,
        category: 'important',
        isCritical: false,
        summary: email.snippet || email.subject,
        actionRequired: '',
        deadline: '',
        reason: 'Hızlı sınıflandırma sırasında önemli listesinde tutuldu.',
        priorityRank: 50 + idx,
      };
    });

    res.json({
      executiveBrief: buildServerExecutiveBrief(emails, normalizedResults),
      analyzedAt: new Date().toISOString(),
      userEmail,
      results: normalizedResults,
    });
  } catch (error: unknown) {
    console.error('Gemini analysis failed:', error);
    const mapped = mapGeminiError(error);
    res.status(mapped.status).json({ error: mapped.message });
  }
});

app.post('/api/emails/analyze-stream', async (req: Request, res: Response) => {
  const authUser = await resolveAuthenticatedUser(req, res);
  if (!authUser) return;
  const { userEmail } = authUser;

  if (!process.env['GEMINI_API_KEY']) {
    res.status(500).json({ error: 'Sunucu yapılandırmasında Gemini API anahtarı bulunamadı.' });
    return;
  }

  const body = req.body as { emails?: ParsedEmail[]; customFocus?: string };
  if (!Array.isArray(body?.emails)) {
    res.status(400).json({ error: 'Analiz edilecek e-posta listesi geçersiz.' });
    return;
  }

  const emails = body.emails.slice(0, 25);
  const customFocus =
    typeof body.customFocus === 'string' && body.customFocus.trim().length > 0
      ? body.customFocus.trim().slice(0, 300)
      : '';

  const userProfile = getUserMailProfile(userEmail);
  const profileSignature = computeServerProfileSignature(customFocus, userProfile);

  res.setHeader('Content-Type', 'application/x-ndjson; charset=utf-8');
  res.setHeader('Cache-Control', 'no-cache, no-transform');
  res.setHeader('X-Accel-Buffering', 'no');
  res.flushHeaders?.();

  const sendLine = (payload: Record<string, unknown>) => {
    if (!res.writableEnded) {
      res.write(`${JSON.stringify(payload)}\n`);
    }
  };

  if (emails.length === 0) {
    sendLine({
      type: 'done',
      executiveBrief: 'İncelenecek e-posta bulunamadı.',
      analyzedAt: new Date().toISOString(),
    });
    res.end();
    return;
  }

  try {
    const now = Date.now();
    const resultMap = new Map<string, AnalyzedEmailResult>();
    const cachedBatch: AnalyzedEmailResult[] = [];
    const uncachedEmails: ParsedEmail[] = [];

    for (const email of emails) {
      const cacheKey = `${userEmail.toLowerCase()}:${email.id}:${profileSignature}`;
      const cached = serverAnalysisCache.get(cacheKey);
      if (cached && cached.expiresAt > now) {
        resultMap.set(email.id, cached.result);
        cachedBatch.push(cached.result);
      } else {
        uncachedEmails.push(email);
      }
    }

    if (cachedBatch.length > 0) {
      sendLine({ type: 'batch', results: cachedBatch });
    }

    if (uncachedEmails.length > 0) {
      const systemInstruction = buildFastAnalyzeSystemInstruction(userEmail, userProfile, customFocus);
      const chunks = chunkItems(uncachedEmails, 3);

      await Promise.all(
        chunks.map(async (chunk) => {
          const chunkResults = await analyzeEmailChunkFast(
            chunk,
            systemInstruction,
            userEmail,
            userProfile,
            profileSignature
          );
          for (const item of chunkResults) {
            resultMap.set(item.id, item);
          }
          if (chunkResults.length > 0) {
            sendLine({ type: 'batch', results: chunkResults });
          }
        })
      );
    }

    const normalizedResults: AnalyzedEmailResult[] = emails.map((email, idx) => {
      const found = resultMap.get(email.id);
      if (found) return found;
      return {
        id: email.id,
        category: 'important',
        isCritical: false,
        summary: email.snippet || email.subject,
        actionRequired: '',
        deadline: '',
        reason: 'Hızlı sınıflandırma sırasında önemli listesinde tutuldu.',
        priorityRank: 50 + idx,
      };
    });

    sendLine({
      type: 'done',
      executiveBrief: buildServerExecutiveBrief(emails, normalizedResults),
      analyzedAt: new Date().toISOString(),
    });
    res.end();
  } catch (error: unknown) {
    console.error('Gemini stream analysis failed:', error);
    const mapped = mapGeminiError(error);
    sendLine({ type: 'error', error: mapped.message, status: mapped.status });
    res.end();
  }
});

/* ---------------- Continuously Learning Mail-Only Gemini Assistant ---------------- */

app.get('/api/ai/profile', async (req: Request, res: Response) => {
  const authUser = await resolveAuthenticatedUser(req, res);
  if (!authUser) return;
  const profile = getUserMailProfile(authUser.userEmail);
  res.json({ profile });
});

app.post('/api/ai/learn', async (req: Request, res: Response) => {
  const authUser = await resolveAuthenticatedUser(req, res);
  if (!authUser) return;

  const body = req.body as {
    type?: string;
    value?: string;
    senderName?: string;
    senderEmail?: string;
    subject?: string;
    preferredName?: string;
    roleSummary?: string;
  };

  let delta = {};
  switch (body.type) {
    case 'mark_vip': {
      const label = body.senderEmail?.trim() || body.senderName?.trim() || body.value?.trim() || '';
      delta = {
        addVipSenders: label ? [label] : [],
        addNotes: body.subject ? [`"${body.subject.slice(0, 60)}" konusuna benzer iletiler önemli`] : [],
      };
      break;
    }
    case 'mark_muted': {
      const label = body.senderEmail?.trim() || body.senderName?.trim() || body.value?.trim() || '';
      delta = { addMuted: label ? [label] : [] };
      break;
    }
    case 'add_topic':
      delta = { addPriorityTopics: body.value ? [body.value] : [] };
      break;
    case 'add_note':
      delta = { addNotes: body.value ? [body.value] : [] };
      break;
    case 'set_identity':
      delta = { preferredName: body.preferredName, roleSummary: body.roleSummary };
      break;
    case 'remove_vip':
      delta = { removeVipSender: body.value || '' };
      break;
    case 'remove_topic':
      delta = { removePriorityTopic: body.value || '' };
      break;
    case 'remove_muted':
      delta = { removeMuted: body.value || '' };
      break;
    case 'remove_note':
      delta = { removeNote: body.value || '' };
      break;
    case 'clear_all':
      delta = { clearAll: true };
      break;
    default:
      res.status(400).json({ error: 'Geçersiz öğrenme komutu.' });
      return;
  }

  const { profile, learnedChanges } = applyProfileLearning(authUser.userEmail, delta);
  res.json({ profile, learnedChanges });
});

app.post('/api/ai/orient', async (req: Request, res: Response) => {
  const authUser = await resolveAuthenticatedUser(req, res);
  if (!authUser) return;

  if (!process.env['GEMINI_API_KEY']) {
    res.status(500).json({ error: 'Sunucu yapılandırmasında Gemini API anahtarı bulunamadı.' });
    return;
  }

  const body = req.body as { orientationText?: unknown };
  const orientationText =
    typeof body?.orientationText === 'string' ? body.orientationText.trim().slice(0, 2000) : '';

  if (orientationText.length < 10) {
    res.status(400).json({
      error: 'Lütfen kendinizi, görevinizi ve önceliklerinizi anlatan en az birkaç cümlelik oryantasyon metni yazın.',
    });
    return;
  }

  try {
    const interaction = await ai.interactions.create({
      model: 'gemini-3.5-flash-lite',
      system_instruction: `Sen kullanıcının posta asistanını eğiten hızlı oryantasyon analiz motorusun.
Kullanıcının verdiği oryantasyon metninden kullanıcı profilini çıkar:
- preferredName: Kullanıcı adını/hitap tercihini belirtmişse (yoksa "").
- roleSummary: Kullanıcının görevi, pozisyonu, çalışma alanı ve sorumluluklarının 1-2 cümlelik özeti.
- vipSenders: Önemli belirttiği kişiler, ünvanlar, müşteriler veya kurumlar.
- priorityTopics: Öncelikli konular (özellikle CC'de olsa bile ilgilendiği konular dahil).
- mutedTopicsOrSenders: İlgisiz/önemsiz saydığı veya Kime (To) kısmında olsa bile görmek istemediği mail türleri.
- notes: "Bilgi (CC) kısmında olsa bile takip ettiği durumlar" ve "Kime (To) kısmında olsa bile pas geçilecek durumlar" dahil kısa çalışma kuralları.
- confirmationSummary: Kullanıcıya "Sizi tanıdım" mesajı olarak 2 kısa Türkçe cümleyle neler öğrendiğini özetle.`,
      input: `KULLANICI ADRESİ: ${authUser.userEmail}\nORYANTASYON METNİ:\n${orientationText}`,
      generation_config: { thinking_level: 'minimal' },
      store: false,
      response_format: {
        type: 'text',
        mime_type: 'application/json',
        schema: {
          type: 'object',
          properties: {
            preferredName: { type: 'string' },
            roleSummary: { type: 'string' },
            vipSenders: { type: 'array', items: { type: 'string' } },
            priorityTopics: { type: 'array', items: { type: 'string' } },
            mutedTopicsOrSenders: { type: 'array', items: { type: 'string' } },
            notes: { type: 'array', items: { type: 'string' } },
            confirmationSummary: { type: 'string' },
          },
          required: [
            'preferredName',
            'roleSummary',
            'vipSenders',
            'priorityTopics',
            'mutedTopicsOrSenders',
            'notes',
            'confirmationSummary',
          ],
        },
      },
    });

    const raw = interaction.output_text?.trim();
    if (!raw) {
      res.status(502).json({ error: 'Oryantasyon metni işlenemedi. Lütfen tekrar deneyin.' });
      return;
    }

    const parsed = JSON.parse(extractJsonText(raw)) as {
      preferredName?: string;
      roleSummary?: string;
      vipSenders?: string[];
      priorityTopics?: string[];
      mutedTopicsOrSenders?: string[];
      notes?: string[];
      confirmationSummary?: string;
    };

    const { profile, learnedChanges } = applyProfileLearning(authUser.userEmail, {
      orientationText,
      preferredName: parsed.preferredName || undefined,
      roleSummary: parsed.roleSummary || undefined,
      addVipSenders: parsed.vipSenders || [],
      addPriorityTopics: parsed.priorityTopics || [],
      addMuted: parsed.mutedTopicsOrSenders || [],
      addNotes: parsed.notes || [],
    });

    res.json({
      profile,
      learnedChanges,
      summary:
        parsed.confirmationSummary ||
        'Oryantasyon bilgileriniz öğrenildi ve bundan sonraki tüm e-posta özetlemelerinde uygulanacak.',
    });
  } catch (error) {
    console.error('AI orientation failed:', error);
    const mapped = mapGeminiError(error);
    res.status(mapped.status).json({ error: mapped.message });
  }
});

interface HistorySampleItem {
  source: 'inbox' | 'sent';
  provider: MailProvider;
  from: string;
  to: string;
  cc: string;
  subject: string;
  snippet: string;
}

app.post('/api/ai/learn-from-history', async (req: Request, res: Response) => {
  const authUser = await resolveAuthenticatedUser(req, res);
  if (!authUser) return;

  if (!process.env['GEMINI_API_KEY']) {
    res.status(500).json({ error: 'Sunucu yapılandırmasında Gemini API anahtarı bulunamadı.' });
    return;
  }

  try {
    const body = (req.body || {}) as {
      inboxSamples?: Array<{
        provider?: MailProvider;
        from?: string;
        to?: string;
        cc?: string;
        subject?: string;
        snippet?: string;
      }>;
    };

    const samples: HistorySampleItem[] = [];
    if (Array.isArray(body.inboxSamples)) {
      for (const item of body.inboxSamples.slice(0, 14)) {
        if (!item || typeof item.subject !== 'string') continue;
        samples.push({
          source: 'inbox',
          provider: item.provider === 'outlook' ? 'outlook' : 'gmail',
          from: String(item.from || '').slice(0, 90),
          to: String(item.to || '').slice(0, 90),
          cc: String(item.cc || '').slice(0, 90),
          subject: String(item.subject || '').slice(0, 110),
          snippet: String(item.snippet || '').replace(/\s+/g, ' ').trim().slice(0, 110),
        });
      }
    }

    const needInboxFetch = samples.length === 0;
    const gmailToken = getBearerToken(req);
    const outlookAuth = await getValidOutlookSession(req);

    const fetchTasks: Array<Promise<void>> = [];

    // 1. Collect Sent (and fallback Inbox if client didn't send cached inbox) from Gmail
    if (gmailToken) {
      const fetchGmailSamples = async (q: string, source: 'inbox' | 'sent', limit: number) => {
        const listRes = await fetch(
          `https://gmail.googleapis.com/gmail/v1/users/me/messages?q=${encodeURIComponent(
            q
          )}&maxResults=${limit}`,
          {
            headers: { Authorization: `Bearer ${gmailToken}` },
            signal: AbortSignal.timeout(4500),
          }
        );
        if (!listRes.ok) return;
        const listJson = (await listRes.json()) as { messages?: Array<{ id: string }> };
        const refs = listJson.messages || [];
        const details = await runWithConcurrency(refs, 12, async (ref) => {
          const dRes = await fetch(
            `https://gmail.googleapis.com/gmail/v1/users/me/messages/${encodeURIComponent(
              ref.id
            )}?format=metadata&metadataHeaders=From&metadataHeaders=To&metadataHeaders=Cc&metadataHeaders=Subject`,
            {
              headers: { Authorization: `Bearer ${gmailToken}` },
              signal: AbortSignal.timeout(4500),
            }
          );
          if (!dRes.ok) return null;
          return (await dRes.json()) as GmailMessageRaw;
        });
        for (const msg of details) {
          if (!msg) continue;
          const hdrs = msg.payload?.headers || [];
          samples.push({
            source,
            provider: 'gmail',
            from: getHeaderValue(hdrs, 'From').slice(0, 90),
            to: getHeaderValue(hdrs, 'To').slice(0, 90),
            cc: getHeaderValue(hdrs, 'Cc').slice(0, 90),
            subject: getHeaderValue(hdrs, 'Subject').slice(0, 110),
            snippet: stripHtmlToText(msg.snippet || '').slice(0, 110),
          });
        }
      };

      fetchTasks.push(fetchGmailSamples('in:sent', 'sent', 10));
      if (needInboxFetch) {
        fetchTasks.push(fetchGmailSamples('in:inbox', 'inbox', 10));
      }
    }

    // 2. Collect Sent (and fallback Inbox) from Outlook in parallel
    if (outlookAuth) {
      const fetchOutlookSamples = async (
        folder: 'inbox' | 'sentitems',
        source: 'inbox' | 'sent',
        limit: number
      ) => {
        const params = new URLSearchParams({
          $top: String(limit),
          $orderby: 'receivedDateTime desc',
          $select: 'subject,from,toRecipients,ccRecipients,bodyPreview',
        });
        const oRes = await fetch(
          `https://graph.microsoft.com/v1.0/me/mailFolders/${folder}/messages?${params.toString()}`,
          {
            headers: { Authorization: `Bearer ${outlookAuth.session.accessToken}` },
            signal: AbortSignal.timeout(4500),
          }
        );
        if (!oRes.ok) return;
        const oJson = (await oRes.json()) as { value?: GraphMessageRaw[] };
        for (const msg of oJson.value || []) {
          const fromAddr = msg.from?.emailAddress;
          const fromStr = fromAddr?.name
            ? `${fromAddr.name} <${fromAddr.address || ''}>`
            : fromAddr?.address || '';
          const toStr = (msg.toRecipients || [])
            .map((r) => r.emailAddress?.address || r.emailAddress?.name || '')
            .filter(Boolean)
            .join(', ');
          const ccStr = (msg.ccRecipients || [])
            .map((r) => r.emailAddress?.address || r.emailAddress?.name || '')
            .filter(Boolean)
            .join(', ');
          samples.push({
            source,
            provider: 'outlook',
            from: fromStr.slice(0, 90),
            to: toStr.slice(0, 90),
            cc: ccStr.slice(0, 90),
            subject: (msg.subject || '').slice(0, 110),
            snippet: (msg.bodyPreview || '').replace(/\s+/g, ' ').trim().slice(0, 110),
          });
        }
      };

      fetchTasks.push(fetchOutlookSamples('sentitems', 'sent', 10));
      if (needInboxFetch) {
        fetchTasks.push(fetchOutlookSamples('inbox', 'inbox', 10));
      }
    }

    await Promise.all(fetchTasks);

    if (samples.length === 0) {
      res.status(400).json({
        error: 'Analiz edilecek geçmiş veya gönderilmiş e-posta bulunamadı. Hesabınızın bağlı olduğundan emin olun.',
      });
      return;
    }

    // Prioritize Sent items first (strongest identity signal) + compact Inbox items, max 24 total
    const sentSamples = samples.filter((s) => s.source === 'sent').slice(0, 12);
    const inboxSamples = samples.filter((s) => s.source === 'inbox').slice(0, 12);
    const selectedSamples = [...sentSamples, ...inboxSamples];

    const compactLines = selectedSamples
      .map(
        (s, idx) =>
          `${idx + 1}. [${s.source === 'sent' ? 'GÖNDERİLEN' : 'GELEN'}/${s.provider.toUpperCase()}] Kimden:${s.from} | Kime:${s.to}${s.cc ? ` | Bilgi:${s.cc}` : ''} | Konu:${s.subject} | Özet:${s.snippet}`
      )
      .join('\n');

    const interaction = await ai.interactions.create({
      model: 'gemini-3.5-flash-lite',
      system_instruction: `Kullanıcının gelen ve gönderilmiş (Sent) e-postalarından onu hızlı ve isabetli şekilde tanıyan Türkçe yönetici asistanısın.
Çıkarılacak alanlar:
- preferredName: Gönderilen maillerde/hitapta geçen adı (yoksa "").
- roleSummary: Görevi, sektörü ve çalışma rolünün 1-2 cümlelik net Türkçe özeti.
- inferredOrientation: İş tanımı, sık muhatapları ve hangi tür Kime/CC maillerini önemsediğine dair 2-3 cümlelik kısa oryantasyon özeti.
- vipSenders: Sık yazıştığı veya kritik görünen kişi/kurumlar (en fazla 7).
- priorityTopics: Aktif iş konuları ve karar alanları (en fazla 7).
- mutedTopicsOrSenders: Düşük öncelikli bildirim/bülten kaynakları (en fazla 5).
- notes: İletişim tarzı ve To/CC ayrımı için 2-3 kısa kural.
- discoverySummary: Kullanıcıya "Sizi şöyle tanıdım:" tarzında sıcak, kısa 2 cümlelik Türkçe özet.`,
      input: `KULLANICI ADRESİ: ${authUser.userEmail}\nE-POSTA ÖRNEKLERİ (${selectedSamples.length} adet):\n${compactLines}`,
      generation_config: { thinking_level: 'minimal' },
      store: false,
      response_format: {
        type: 'text',
        mime_type: 'application/json',
        schema: {
          type: 'object',
          properties: {
            preferredName: { type: 'string' },
            roleSummary: { type: 'string' },
            inferredOrientation: { type: 'string' },
            vipSenders: { type: 'array', items: { type: 'string' } },
            priorityTopics: { type: 'array', items: { type: 'string' } },
            mutedTopicsOrSenders: { type: 'array', items: { type: 'string' } },
            notes: { type: 'array', items: { type: 'string' } },
            discoverySummary: { type: 'string' },
          },
          required: [
            'preferredName',
            'roleSummary',
            'inferredOrientation',
            'vipSenders',
            'priorityTopics',
            'mutedTopicsOrSenders',
            'notes',
            'discoverySummary',
          ],
        },
      },
    });

    const raw = interaction.output_text?.trim();
    if (!raw) {
      res.status(502).json({ error: 'Geçmiş e-posta analizi tamamlanamadı.' });
      return;
    }

    const parsed = JSON.parse(extractJsonText(raw)) as {
      preferredName?: string;
      roleSummary?: string;
      inferredOrientation?: string;
      vipSenders?: string[];
      priorityTopics?: string[];
      mutedTopicsOrSenders?: string[];
      notes?: string[];
      discoverySummary?: string;
    };

    const currentProfile = getUserMailProfile(authUser.userEmail);
    const { profile, learnedChanges } = applyProfileLearning(authUser.userEmail, {
      preferredName: parsed.preferredName || undefined,
      roleSummary: parsed.roleSummary || undefined,
      orientationText: currentProfile.orientationText
        ? undefined
        : parsed.inferredOrientation || undefined,
      addVipSenders: parsed.vipSenders || [],
      addPriorityTopics: parsed.priorityTopics || [],
      addMuted: parsed.mutedTopicsOrSenders || [],
      addNotes: parsed.notes || [],
    });

    res.json({
      profile,
      analyzedEmailsCount: selectedSamples.length,
      learnedChanges,
      summary:
        parsed.discoverySummary ||
        `${selectedSamples.length} geçmiş ve gönderilmiş e-posta incelendi; rolünüz ve öncelikli çalışma alanlarınız öğrenildi.`,
    });
  } catch (error) {
    console.error('AI learn-from-history failed:', error);
    const mapped = mapGeminiError(error);
    res.status(mapped.status).json({ error: mapped.message });
  }
});

interface AssistantEmailInput {
  id: string;
  provider: MailProvider;
  senderName: string;
  senderEmail: string;
  to?: string;
  cc?: string;
  subject: string;
  date: string;
  isUnread: boolean;
  category: string;
  isCritical: boolean;
  summary: string;
  actionRequired: string;
  bodySnippet: string;
}

app.post('/api/ai/chat', async (req: Request, res: Response) => {
  const authUser = await resolveAuthenticatedUser(req, res);
  if (!authUser) return;

  if (!process.env['GEMINI_API_KEY']) {
    res.status(500).json({ error: 'Sunucu yapılandırmasında Gemini API anahtarı bulunamadı.' });
    return;
  }

  const body = req.body as {
    message?: unknown;
    history?: Array<{ role: 'user' | 'assistant'; text: string }>;
    emails?: AssistantEmailInput[];
  };

  const userMessage = typeof body.message === 'string' ? body.message.trim().slice(0, 1200) : '';
  if (!userMessage) {
    res.status(400).json({ error: 'Lütfen bir soru veya komut yazın.' });
    return;
  }

  const emails = Array.isArray(body.emails) ? body.emails.slice(0, 40) : [];
  const validIds = new Map(emails.map((e) => [`${e.provider}:${e.id}`, e]));
  const currentProfile = getUserMailProfile(authUser.userEmail);
  const historyText = Array.isArray(body.history)
    ? body.history
        .slice(-6)
        .map((h) => `${h.role === 'user' ? 'Kullanıcı' : 'Asistan'}: ${String(h.text).slice(0, 400)}`)
        .join('\n')
    : '';

  try {
    const compactInbox = emails.map((e) => ({
      id: e.id,
      provider: e.provider,
      sender: `${e.senderName} <${e.senderEmail}>`,
      to: (e.to || '').slice(0, 120),
      cc: (e.cc || '').slice(0, 120),
      recipientRole: computeUserRecipientRole(authUser.userEmail, e.to || '', e.cc || ''),
      subject: e.subject,
      date: e.date,
      isUnread: e.isUnread,
      category: e.category,
      isCritical: e.isCritical,
      summary: e.summary,
      actionRequired: e.actionRequired,
      snippet: (e.bodySnippet || '').slice(0, 220),
    }));

    const profileContext = buildProfilePromptSection(currentProfile);
    const systemInstruction = `Sen yalnızca e-postalarla ilgilenen, kullanıcıyı sürekli öğrenip tanıyan özel kurumsal Türkçe Posta Asistanısın.
Kullanıcının adresi: "${authUser.userEmail}".${profileContext}

ÇOK SIKI GÖREV SINIRI (KURAL 1):
- SADECE kullanıcının gelen e-postaları, e-posta arama/bulma, özetleme, gönderenler, toplantı/fatura/onay mailleri ve kullanıcının mail tercihleri hakkında konuşabilirsin.
- Eğer kullanıcı e-posta dışındaki konular sorarsa (ör. hava durumu, genel kültür, yazılım/kod, yemek tarifi, spor, sohbet, haberler vb.), "isOffTopic": true döndür ve "answer" içinde nazikçe yalnızca e-postalarınızla ilgilenen posta asistanı olduğunu, sadece gelen kutusundaki mailleri bulma ve yönetme konusunda yardımcı olabileceğini söyle.

KULLANICIYI TANIMA VE SÜREKLİ ÖĞRENME (KURAL 2):
- Kullanıcı mesajında kendisi, görevi, şirket içindeki rolü, önemli saydığı kişiler/firmalar, kaçırmak istemediği konular veya istemediği mailler hakkında herhangi bir ipucu verirse ("benim adım...", "finans mailleri çok önemli", "Ahmet Bey'den gelenleri öne çıkar", "bültenleri görmek istemiyorum", "CC'de olsam bile şu konuda bana bildir" gibi), bunu mutlaka "learnedUpdates" alanına çıkar ki sistem bunu kalıcı olarak öğrensin ve bir sonraki sefer seni tanısın.
- Kime (To) / Bilgi (CC) ayrımını daima içerik ve kullanıcının rolüne göre değerlendir: Kime alanında olsa bile gereksiz/genel bir ileti olabilir; Bilgi (CC) alanında olsa bile kullanıcıyı doğrudan ilgilendiren bir talep bulunabilir.

E-POSTA BULMA (KURAL 3):
- Kullanıcının sorusuyla eşleşen veya bahsettiği maillerin tam "id" ve "provider" ("outlook" veya "gmail") bilgisini "matchedEmails" dizisinde döndür (en alakalı en fazla 6 adet).
- Yanıtların ("answer") kısa, net, yönetici dostu ve Türkçe olsun.`;

    const promptInput = `${historyText ? `SON KONUŞMA:\n${historyText}\n\n` : ''}YÜKLÜ E-POSTALAR (${compactInbox.length} adet):\n${JSON.stringify(
      compactInbox
    )}\n\nKULLANICI MESAJI:\n${userMessage}`;

    const interaction = await ai.interactions.create({
      model: 'gemini-4-hydrogen',
      system_instruction: systemInstruction,
      input: promptInput,
      generation_config: {
        thinking_level: 'low',
      },
      store: false,
      response_format: {
        type: 'text',
        mime_type: 'application/json',
        schema: {
          type: 'object',
          properties: {
            answer: { type: 'string' },
            isOffTopic: { type: 'boolean' },
            matchedEmails: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  id: { type: 'string' },
                  provider: { type: 'string', enum: ['outlook', 'gmail'] },
                },
                required: ['id', 'provider'],
              },
            },
            learnedUpdates: {
              type: 'object',
              properties: {
                preferredName: { type: 'string' },
                roleSummary: { type: 'string' },
                addVipSenders: { type: 'array', items: { type: 'string' } },
                addPriorityTopics: { type: 'array', items: { type: 'string' } },
                addMuted: { type: 'array', items: { type: 'string' } },
                addNotes: { type: 'array', items: { type: 'string' } },
              },
            },
          },
          required: ['answer', 'isOffTopic', 'matchedEmails'],
        },
      },
    });

    const rawOutput = interaction.output_text?.trim();
    if (!rawOutput) {
      res.status(502).json({ error: 'Yapay zeka asistanı yanıt veremedi. Lütfen tekrar deneyin.' });
      return;
    }

    const parsed = JSON.parse(extractJsonText(rawOutput)) as {
      answer?: string;
      isOffTopic?: boolean;
      matchedEmails?: Array<{ id: string; provider: MailProvider }>;
      learnedUpdates?: {
        preferredName?: string;
        roleSummary?: string;
        addVipSenders?: string[];
        addPriorityTopics?: string[];
        addMuted?: string[];
        addNotes?: string[];
      };
    };

    const isOffTopic = Boolean(parsed.isOffTopic);
    const verifiedMatches = isOffTopic
      ? []
      : (parsed.matchedEmails || [])
          .filter((m) => validIds.has(`${m.provider}:${m.id}`))
          .slice(0, 6);

    let updatedProfile = currentProfile;
    let learnedChanges: string[] = [];

    if (!isOffTopic && parsed.learnedUpdates) {
      const lu = parsed.learnedUpdates;
      const hasAnyUpdate =
        Boolean(lu.preferredName?.trim()) ||
        Boolean(lu.roleSummary?.trim()) ||
        (lu.addVipSenders && lu.addVipSenders.length > 0) ||
        (lu.addPriorityTopics && lu.addPriorityTopics.length > 0) ||
        (lu.addMuted && lu.addMuted.length > 0) ||
        (lu.addNotes && lu.addNotes.length > 0);

      if (hasAnyUpdate) {
        const applied = applyProfileLearning(authUser.userEmail, lu);
        updatedProfile = applied.profile;
        learnedChanges = applied.learnedChanges;
      }
    }

    res.json({
      answer:
        parsed.answer ||
        'İlgili e-postaları kontrol ettim ancak net bir sonuç oluşturulamadı.',
      isOffTopic,
      matchedEmails: verifiedMatches,
      learnedChanges,
      profile: updatedProfile,
    });
  } catch (error: unknown) {
    console.error('AI assistant chat failed:', error);
    const message = error instanceof Error ? error.message : String(error);
    if (
      message.includes('403') ||
      message.includes('PERMISSION_DENIED') ||
      message.includes('API_KEY_INVALID')
    ) {
      res.status(403).json({
        error: 'Gemini API anahtarı geçersiz veya yetkisiz. Lütfen Settings > Secrets panelini kontrol edin.',
      });
      return;
    }
    if (message.includes('429') || message.includes('RESOURCE_EXHAUSTED')) {
      res.status(429).json({
        error: 'Yapay zeka kullanım kotası geçici olarak doldu. Lütfen biraz bekleyip tekrar deneyin.',
      });
      return;
    }
    res.status(500).json({ error: 'Yapay zeka asistanı yanıt üretirken bir hata oluştu.' });
  }
});

/* ---------------- Guarantee JSON for Unmatched /api Routes & Errors ---------------- */

app.use('/api', (_req: Request, res: Response) => {
  res.status(404).json({ error: 'İstenen API uç noktası bulunamadı.' });
});

app.use((err: unknown, req: Request, res: Response, next: NextFunction) => {
  if (res.headersSent) {
    next(err);
    return;
  }
  if (req.path.startsWith('/api')) {
    const status =
      typeof err === 'object' &&
      err !== null &&
      'status' in err &&
      typeof (err as { status?: unknown }).status === 'number'
        ? (err as { status: number }).status
        : 500;
    const message =
      err instanceof Error && err.message
        ? err.message
        : 'Sunucu isteği işlenirken beklenmeyen bir hata oluştu.';
    res.status(status >= 400 ? status : 500).json({ error: message });
    return;
  }
  next(err);
});

async function startServer() {
  const isProd = process.env['NODE_ENV'] === 'production';
  const httpServer = http.createServer(app);

  if (!isProd) {
    if (!process.env['DISABLE_HMR']) {
      process.env['DISABLE_HMR'] = 'true';
    }
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        hmr: false,
        watch: null,
        ws: { server: httpServer },
      },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get(/.*/, (_req: Request, res: Response) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  const port = Number(process.env['PORT']) || 3000;
  httpServer.listen(port, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${port}`);
  });
}

startServer();
