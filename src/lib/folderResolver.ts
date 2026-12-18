import type { EmailMessage, TriageEmail } from '../types/mail';

const KNOWN_BRAND_PATTERNS: Array<{ match: RegExp; folder: string }> = [
  { match: /(^|\.)linkedin\.com$|linkedin/i, folder: 'LinkedIn' },
  { match: /(^|\.)kick\.com$|\bkick\b/i, folder: 'Kick' },
  { match: /(^|\.)twitch\.tv$|\btwitch\b/i, folder: 'Twitch' },
  { match: /(^|\.)youtube\.com$|youtubemail|youtube/i, folder: 'YouTube' },
  { match: /(^|\.)instagram\.com$|instagram/i, folder: 'Instagram' },
  { match: /(^|\.)facebookmail\.com$|(^|\.)facebook\.com$|facebook/i, folder: 'Facebook' },
  { match: /(^|\.)twitter\.com$|(^|\.)x\.com$/i, folder: 'X (Twitter)' },
  { match: /(^|\.)tiktok\.com$|tiktok/i, folder: 'TikTok' },
  { match: /(^|\.)discord\.com$|discord/i, folder: 'Discord' },
  { match: /(^|\.)redditmail\.com$|(^|\.)reddit\.com$|reddit/i, folder: 'Reddit' },
  { match: /(^|\.)trendyol\.com$|trendyol/i, folder: 'Trendyol' },
  { match: /(^|\.)hepsiburada\.com$|hepsiburada/i, folder: 'Hepsiburada' },
  { match: /(^|\.)amazon\./i, folder: 'Amazon' },
  { match: /(^|\.)n11\.com$/i, folder: 'n11' },
  { match: /(^|\.)ciceksepeti\.com$|çiçeksepeti/i, folder: 'Çiçeksepeti' },
  { match: /(^|\.)getir\.com$|getir/i, folder: 'Getir' },
  { match: /(^|\.)yemeksepeti\.com$|yemeksepeti/i, folder: 'Yemeksepeti' },
  { match: /(^|\.)migros\.com\.tr$|migros/i, folder: 'Migros' },
  { match: /(^|\.)netflix\.com$|netflix/i, folder: 'Netflix' },
  { match: /(^|\.)spotify\.com$|spotify/i, folder: 'Spotify' },
  { match: /(^|\.)steampowered\.com$|steam/i, folder: 'Steam' },
  { match: /(^|\.)epicgames\.com$|epic games/i, folder: 'Epic Games' },
  { match: /(^|\.)github\.com$|github/i, folder: 'GitHub' },
  { match: /(^|\.)gitlab\.com$|gitlab/i, folder: 'GitLab' },
  { match: /(^|\.)notion\.so$|notion/i, folder: 'Notion' },
  { match: /(^|\.)slack\.com$|slack/i, folder: 'Slack' },
  { match: /(^|\.)zoom\.us$|zoom/i, folder: 'Zoom' },
  { match: /(^|\.)medium\.com$|medium/i, folder: 'Medium' },
  { match: /(^|\.)substack\.com$|substack/i, folder: 'Substack' },
  { match: /(^|\.)pinterest\.com$|pinterest/i, folder: 'Pinterest' },
  { match: /(^|\.)booking\.com$|booking/i, folder: 'Booking' },
  { match: /(^|\.)airbnb\.com$|airbnb/i, folder: 'Airbnb' },
  { match: /(^|\.)turkishairlines\.com$|thy\.com/i, folder: 'Türk Hava Yolları' },
  { match: /(^|\.)flypgs\.com$|pegasus/i, folder: 'Pegasus' },
  { match: /(^|\.)sahibinden\.com$|sahibinden/i, folder: 'Sahibinden' },
  { match: /(^|\.)kariyer\.net$|kariyer/i, folder: 'Kariyer.net' },
  { match: /(^|\.)temu\.com$|temu/i, folder: 'Temu' },
  { match: /(^|\.)aliexpress\.com$|aliexpress/i, folder: 'AliExpress' },
];

const IGNORED_SUBDOMAINS = new Set([
  'mail',
  'email',
  'e',
  'em',
  'news',
  'newsletter',
  'noreply',
  'no-reply',
  'donotreply',
  'notifications',
  'notification',
  'notify',
  'info',
  'updates',
  'update',
  'mailer',
  'marketing',
  'promo',
  'support',
  'hello',
  'team',
  'bounce',
  'mg',
  'sg',
  'send',
  'post',
  'www',
]);

const GENERIC_SECOND_LEVEL = new Set(['com', 'net', 'org', 'co', 'gov', 'edu', 'gen', 'biz', 'web']);

function toTitleCase(raw: string): string {
  return raw
    .split(/[\s._-]+/)
    .filter(Boolean)
    .map((word) => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
    .join(' ');
}

export function sanitizeFolderName(name: string): string {
  return name
    .replace(/[/\\<>:"|?*]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 48);
}

export function resolveSourceFolderName(email: Pick<EmailMessage, 'senderEmail' | 'senderName' | 'from'> & {
  analysis?: Pick<TriageEmail['analysis'], 'suggestedFolder'>;
}): string {
  const senderEmail = (email.senderEmail || '').trim().toLowerCase();
  const senderName = (email.senderName || '').trim();
  const domain = senderEmail.includes('@') ? senderEmail.split('@')[1] || '' : '';

  // 1. Check well-known platforms by domain or sender name
  for (const rule of KNOWN_BRAND_PATTERNS) {
    if ((domain && rule.match.test(domain)) || (senderName && rule.match.test(senderName))) {
      return rule.folder;
    }
  }

  // 2. Use AI suggested folder if non-generic
  const aiSuggested = sanitizeFolderName(email.analysis?.suggestedFolder || '');
  if (
    aiSuggested &&
    !/^(diğer|diger|genel|ilgisiz|ilgisiz postalar|bülten|reklam|diğerleri)$/i.test(aiSuggested)
  ) {
    return aiSuggested;
  }

  // 3. Extract meaningful brand from sender domain (e.g. mail.acme-shop.com.tr -> Acme Shop)
  if (domain && !/^(gmail\.com|outlook\.com|hotmail\.com|yahoo\.com|icloud\.com|yandex\.com)$/i.test(domain)) {
    const parts = domain.split('.').filter(Boolean);
    if (parts.length >= 2) {
      let idx = parts.length - 2;
      if (GENERIC_SECOND_LEVEL.has(parts[idx]) && idx > 0) {
        idx -= 1;
      }
      while (idx > 0 && IGNORED_SUBDOMAINS.has(parts[idx])) {
        idx -= 1;
      }
      const brandToken = parts[idx];
      if (brandToken && !IGNORED_SUBDOMAINS.has(brandToken) && brandToken.length >= 2) {
        return sanitizeFolderName(toTitleCase(brandToken)) || 'İlgisiz Postalar';
      }
    }
  }

  // 4. Fallback to cleaned senderName
  if (senderName) {
    const cleanedSender = sanitizeFolderName(
      senderName
        .replace(/\b(no-?reply|notifications?|team|newsletter|support|info)\b/gi, '')
        .replace(/[<>"]/g, '')
    );
    if (cleanedSender.length >= 2) {
      return cleanedSender;
    }
  }

  return 'Diğer Bildirimler';
}
