export type MailProvider = 'outlook' | 'gmail';

export type TriageCategory = 'direct_action' | 'important' | 'irrelevant';

export type ScanScope = 'unread' | 'recent';

export interface EmailMessage {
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
  movedToFolder?: string;
}

export interface AnalyzedEmailResult {
  id: string;
  category: TriageCategory;
  isCritical: boolean;
  summary: string;
  actionRequired: string;
  deadline: string;
  reason: string;
  priorityRank: number;
  suggestedFolder?: string;
}

export interface TriageEmail extends EmailMessage {
  analysis: AnalyzedEmailResult;
}

export interface ThreadEmailItem {
  id: string;
  threadId: string;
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
  bodyHtml: string;
  isUnread: boolean;
  isSentByMe?: boolean;
}

export interface AnalysisResponse {
  executiveBrief: string;
  analyzedAt: string;
  userEmail: string;
  results: AnalyzedEmailResult[];
}

export interface UserMailProfile {
  userEmail: string;
  preferredName: string;
  roleSummary: string;
  orientationText: string;
  vipSenders: string[];
  priorityTopics: string[];
  mutedTopicsOrSenders: string[];
  notes: string[];
  learningSignalsCount: number;
  updatedAt: string;
}

export interface AiChatMatchedEmail {
  id: string;
  provider: MailProvider;
}

export interface AiChatMessage {
  id: string;
  role: 'user' | 'assistant';
  text: string;
  isOffTopic?: boolean;
  matchedEmails?: AiChatMatchedEmail[];
  learnedSummary?: string;
  createdAt: string;
}

export interface NotificationSettings {
  criticalInAppEnabled: boolean;
  criticalSoundEnabled: boolean;
  desktopPushEnabled: boolean;
  autoCheckEnabled: boolean;
}
