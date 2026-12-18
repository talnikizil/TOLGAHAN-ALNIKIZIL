import type {
  AnalyzedEmailResult,
  EmailMessage,
  MailProvider,
  NotificationSettings,
  UserMailProfile,
} from '../types/mail';

const ANALYSIS_CACHE_KEY = 'posta_ozeti_analysis_cache_v2';
const PROFILE_CACHE_KEY = 'posta_ozeti_ai_profile_v1';
const NOTIF_SETTINGS_KEY = 'posta_ozeti_notif_settings_v1';
const MAX_CACHED_EMAILS = 200;
const CACHE_TTL_MS = 24 * 60 * 60 * 1000;

interface CachedAnalysisEntry {
  signature: string;
  result: AnalyzedEmailResult;
  cachedAt: number;
}

type AnalysisCacheMap = Record<string, CachedAnalysisEntry>;

function readAnalysisCache(): AnalysisCacheMap {
  if (typeof window === 'undefined') return {};
  try {
    const raw = window.localStorage.getItem(ANALYSIS_CACHE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as AnalysisCacheMap;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function writeAnalysisCache(cache: AnalysisCacheMap): void {
  if (typeof window === 'undefined') return;
  try {
    const entries = Object.entries(cache)
      .filter(([, entry]) => entry && Date.now() - entry.cachedAt < CACHE_TTL_MS)
      .sort((a, b) => b[1].cachedAt - a[1].cachedAt)
      .slice(0, MAX_CACHED_EMAILS);
    window.localStorage.setItem(ANALYSIS_CACHE_KEY, JSON.stringify(Object.fromEntries(entries)));
  } catch {
    // Ignore storage quota errors
  }
}

export function computeProfileSignature(
  customFocus: string,
  profile: UserMailProfile | null
): string {
  const focusPart = customFocus.trim().toLowerCase();
  const profilePart = profile
    ? [
        profile.roleSummary.trim().toLowerCase(),
        (profile.orientationText || '').trim().toLowerCase(),
        profile.vipSenders.map((v) => v.trim().toLowerCase()).sort().join(','),
        profile.priorityTopics.map((t) => t.trim().toLowerCase()).sort().join(','),
        profile.mutedTopicsOrSenders.map((m) => m.trim().toLowerCase()).sort().join(','),
      ].join('|')
    : 'none';
  return `${focusPart}::${profilePart}`;
}

export function getCachedAnalyses(
  provider: MailProvider,
  userEmail: string,
  emails: EmailMessage[],
  signature: string
): {
  cachedById: Map<string, AnalyzedEmailResult>;
  uncachedEmails: EmailMessage[];
} {
  const cache = readAnalysisCache();
  const now = Date.now();
  const cachedById = new Map<string, AnalyzedEmailResult>();
  const uncachedEmails: EmailMessage[] = [];
  const acct = (userEmail || 'default').toLowerCase();

  for (const email of emails) {
    const key = `${provider}:${acct}:${email.id}`;
    const entry = cache[key];
    if (
      entry &&
      entry.signature === signature &&
      now - entry.cachedAt < CACHE_TTL_MS &&
      entry.result
    ) {
      cachedById.set(email.id, entry.result);
    } else {
      uncachedEmails.push(email);
    }
  }

  return { cachedById, uncachedEmails };
}

export function saveCachedAnalyses(
  provider: MailProvider,
  userEmail: string,
  results: AnalyzedEmailResult[],
  signature: string
): void {
  if (results.length === 0) return;
  const cache = readAnalysisCache();
  const now = Date.now();
  const acct = (userEmail || 'default').toLowerCase();

  for (const result of results) {
    const key = `${provider}:${acct}:${result.id}`;
    cache[key] = {
      signature,
      result,
      cachedAt: now,
    };
  }

  writeAnalysisCache(cache);
}

export function clearAnalysisCacheForProvider(provider: MailProvider): void {
  if (typeof window === 'undefined') return;
  const cache = readAnalysisCache();
  const prefix = `${provider}:`;
  const next: AnalysisCacheMap = {};
  for (const [k, v] of Object.entries(cache)) {
    if (!k.startsWith(prefix)) {
      next[k] = v;
    }
  }
  writeAnalysisCache(next);
}

export function buildLocalExecutiveBrief(
  provider: MailProvider,
  results: AnalyzedEmailResult[]
): string {
  const label = provider === 'outlook' ? 'Outlook' : 'Gmail';
  if (results.length === 0) {
    return `${label} gelen kutunuzda incelenecek ileti bulunmuyor.`;
  }
  const criticalCount = results.filter((r) => r.isCritical).length;
  const directCount = results.filter((r) => r.category === 'direct_action').length;
  const importantCount = results.filter((r) => r.category === 'important').length;
  const irrelevantCount = results.filter((r) => r.category === 'irrelevant').length;

  const parts: string[] = [
    `${label} gelen kutunuzdaki ${results.length} e-posta özetlendi.`,
  ];
  if (criticalCount > 0) {
    parts.push(`${criticalCount} adet çok önemli ileti öncelikli incelemenizi bekliyor.`);
  } else if (directCount > 0) {
    parts.push(`${directCount} iletide sizden doğrudan yanıt veya onay isteniyor.`);
  } else {
    parts.push('Doğrudan aksiyon bekleyen acil bir ileti görünmüyor.');
  }
  if (importantCount > 0 || irrelevantCount > 0) {
    parts.push(
      `${importantCount} bilgilendirme iletisi listelendi, ${irrelevantCount} ilgisiz ileti klasöre taşınmaya hazır.`
    );
  }
  return parts.join(' ');
}

export function loadLocalAiProfile(userEmail: string): UserMailProfile | null {
  if (typeof window === 'undefined' || !userEmail) return null;
  try {
    const raw = window.localStorage.getItem(`${PROFILE_CACHE_KEY}:${userEmail.toLowerCase()}`);
    if (!raw) return null;
    return JSON.parse(raw) as UserMailProfile;
  } catch {
    return null;
  }
}

export function saveLocalAiProfile(profile: UserMailProfile): void {
  if (typeof window === 'undefined' || !profile.userEmail) return;
  try {
    window.localStorage.setItem(
      `${PROFILE_CACHE_KEY}:${profile.userEmail.toLowerCase()}`,
      JSON.stringify(profile)
    );
  } catch {
    // Ignore storage quota errors
  }
}

export function loadNotificationSettings(): NotificationSettings {
  const browserGranted =
    typeof Notification !== 'undefined' && Notification.permission === 'granted';
  const defaults: NotificationSettings = {
    criticalInAppEnabled: true,
    criticalSoundEnabled: true,
    desktopPushEnabled: browserGranted,
    autoCheckEnabled: true,
  };
  if (typeof window === 'undefined') return defaults;
  try {
    const raw = window.localStorage.getItem(NOTIF_SETTINGS_KEY);
    if (!raw) return defaults;
    const parsed = JSON.parse(raw) as Partial<NotificationSettings>;
    return {
      criticalInAppEnabled:
        typeof parsed.criticalInAppEnabled === 'boolean'
          ? parsed.criticalInAppEnabled
          : defaults.criticalInAppEnabled,
      criticalSoundEnabled:
        typeof parsed.criticalSoundEnabled === 'boolean'
          ? parsed.criticalSoundEnabled
          : defaults.criticalSoundEnabled,
      desktopPushEnabled:
        typeof parsed.desktopPushEnabled === 'boolean'
          ? parsed.desktopPushEnabled && browserGranted
          : browserGranted,
      autoCheckEnabled:
        typeof parsed.autoCheckEnabled === 'boolean'
          ? parsed.autoCheckEnabled
          : defaults.autoCheckEnabled,
    };
  } catch {
    return defaults;
  }
}

export function saveNotificationSettings(settings: NotificationSettings): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(NOTIF_SETTINGS_KEY, JSON.stringify(settings));
  } catch {
    // Ignore storage error
  }
}

const ACK_CRITICAL_KEY = 'posta_ozeti_ack_critical_v1';

export function loadAcknowledgedCriticalIds(): string[] {
  if (typeof window === 'undefined') return [];
  try {
    const raw = window.localStorage.getItem(ACK_CRITICAL_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    return Array.isArray(parsed)
      ? parsed.filter((id): id is string => typeof id === 'string').slice(-300)
      : [];
  } catch {
    return [];
  }
}

export function saveAcknowledgedCriticalIds(ids: string[]): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(ACK_CRITICAL_KEY, JSON.stringify(ids.slice(-300)));
  } catch {
    // Ignore storage error
  }
}
