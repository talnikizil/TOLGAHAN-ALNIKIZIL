import { useEffect, useRef, useState } from 'react';
import {
  BookOpenCheck,
  Brain,
  CheckCircle2,
  History,
  Loader2,
  Mail,
  MessageSquare,
  Plus,
  Send,
  Sparkles,
  Trash2,
  X,
} from 'lucide-react';
import { parseJsonSafe } from '../lib/safeFetch';
import type {
  AiChatMatchedEmail,
  AiChatMessage,
  MailProvider,
  TriageEmail,
  UserMailProfile,
} from '../types/mail';

interface MailAssistantDrawerProps {
  open: boolean;
  onClose: () => void;
  outlookEmails: TriageEmail[];
  gmailEmails: TriageEmail[];
  profile: UserMailProfile | null;
  gmailToken?: string;
  onProfileUpdated: (profile: UserMailProfile) => void;
  onOpenEmail: (provider: MailProvider, email: TriageEmail) => void;
}

type DrawerTab = 'chat' | 'orientation';

const QUICK_PROMPTS = [
  'Çok önemli ve acil mailleri listele',
  'Bilgi (CC) kısmında olup beni ilgilendiren var mı?',
  'Onay veya ödeme bekleyen mail var mı?',
  'Bugün kimlerden önemli mail geldi?',
];

export function MailAssistantDrawer({
  open,
  onClose,
  outlookEmails,
  gmailEmails,
  profile,
  gmailToken,
  onProfileUpdated,
  onOpenEmail,
}: MailAssistantDrawerProps) {
  const [activeTab, setActiveTab] = useState<DrawerTab>('chat');
  const [messages, setMessages] = useState<AiChatMessage[]>(() => [
    {
      id: 'welcome',
      role: 'assistant',
      text: 'Merhaba, ben yalnızca e-postalarınızla ilgilenen yapay zeka asistanınızım. Aradığınız iletiyi hemen bulabilir, "Oryantasyon & Beni Tanı" sekmesinden vereceğiniz tanıtım metniyle ya da geçmiş maillerinizi okuyarak sizi yakından tanıyabilirim.',
      createdAt: new Date().toISOString(),
    },
  ]);
  const [input, setInput] = useState('');
  const [isSending, setIsSending] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const [orientationDraft, setOrientationDraft] = useState(profile?.orientationText || '');
  const [isSavingOrientation, setIsSavingOrientation] = useState(false);
  const [isLearningHistory, setIsLearningHistory] = useState(false);
  const [learningFeedback, setLearningFeedback] = useState<string | null>(null);

  const [newTopic, setNewTopic] = useState('');
  const [isUpdatingMemory, setIsUpdatingMemory] = useState(false);

  const listEndRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (profile?.orientationText && !orientationDraft) {
      setOrientationDraft(profile.orientationText);
    }
  }, [profile?.orientationText, orientationDraft]);

  useEffect(() => {
    if (open && activeTab === 'chat') {
      listEndRef.current?.scrollIntoView({ behavior: 'smooth' });
    }
  }, [open, activeTab, messages]);

  if (!open) return null;

  const allEmailsByKey = new Map<string, { provider: MailProvider; email: TriageEmail }>();
  for (const e of outlookEmails) {
    allEmailsByKey.set(`outlook:${e.id}`, { provider: 'outlook', email: e });
  }
  for (const e of gmailEmails) {
    allEmailsByKey.set(`gmail:${e.id}`, { provider: 'gmail', email: e });
  }

  const totalLoadedCount = outlookEmails.length + gmailEmails.length;

  const buildAuthHeaders = (): Record<string, string> => {
    const headers: Record<string, string> = { 'Content-Type': 'application/json' };
    if (gmailToken) {
      headers['Authorization'] = `Bearer ${gmailToken}`;
    }
    return headers;
  };

  const handleSendMessage = async (promptOverride?: string) => {
    const text = (promptOverride ?? input).trim();
    if (!text || isSending) return;

    setErrorMessage(null);
    if (!promptOverride) setInput('');

    const userMsg: AiChatMessage = {
      id: `u_${Date.now()}`,
      role: 'user',
      text,
      createdAt: new Date().toISOString(),
    };
    const nextHistory = [...messages, userMsg];
    setMessages(nextHistory);
    setIsSending(true);

    try {
      const compactEmails = [
        ...outlookEmails.map((e) => ({
          id: e.id,
          provider: 'outlook' as const,
          senderName: e.senderName,
          senderEmail: e.senderEmail,
          to: e.to,
          cc: e.cc,
          subject: e.subject,
          date: e.date,
          isUnread: e.isUnread,
          category: e.analysis.category,
          isCritical: e.analysis.isCritical,
          summary: e.analysis.summary,
          actionRequired: e.analysis.actionRequired,
          bodySnippet: (e.bodyText || e.snippet || '').slice(0, 220),
        })),
        ...gmailEmails.map((e) => ({
          id: e.id,
          provider: 'gmail' as const,
          senderName: e.senderName,
          senderEmail: e.senderEmail,
          to: e.to,
          cc: e.cc,
          subject: e.subject,
          date: e.date,
          isUnread: e.isUnread,
          category: e.analysis.category,
          isCritical: e.analysis.isCritical,
          summary: e.analysis.summary,
          actionRequired: e.analysis.actionRequired,
          bodySnippet: (e.bodyText || e.snippet || '').slice(0, 220),
        })),
      ].slice(0, 40);

      const res = await fetch('/api/ai/chat', {
        method: 'POST',
        credentials: 'include',
        headers: buildAuthHeaders(),
        body: JSON.stringify({
          message: text,
          history: nextHistory.slice(-6).map((m) => ({ role: m.role, text: m.text })),
          emails: compactEmails,
        }),
      });

      const data = await parseJsonSafe<{
        answer?: string;
        isOffTopic?: boolean;
        matchedEmails?: AiChatMatchedEmail[];
        learnedChanges?: string[];
        profile?: UserMailProfile;
        error?: string;
      }>(res, 'Yapay zeka asistanından yanıt alınamadı.');

      if (!res.ok) {
        throw new Error(data.error || 'Yapay zeka asistanı yanıt veremedi.');
      }

      if (data.profile) {
        onProfileUpdated(data.profile);
      }

      const assistantMsg: AiChatMessage = {
        id: `a_${Date.now()}`,
        role: 'assistant',
        text: data.answer || 'Yanıt oluşturulamadı.',
        isOffTopic: Boolean(data.isOffTopic),
        matchedEmails: data.matchedEmails || [],
        learnedSummary:
          data.learnedChanges && data.learnedChanges.length > 0
            ? data.learnedChanges.join(' · ')
            : undefined,
        createdAt: new Date().toISOString(),
      };

      setMessages((prev) => [...prev, assistantMsg]);
    } catch (err: unknown) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Asistanla iletişim sırasında hata oluştu.'
      );
    } finally {
      setIsSending(false);
    }
  };

  const handleSaveOrientation = async () => {
    const trimmed = orientationDraft.trim();
    if (trimmed.length < 10 || isSavingOrientation) return;
    setErrorMessage(null);
    setLearningFeedback(null);
    setIsSavingOrientation(true);

    try {
      const res = await fetch('/api/ai/orient', {
        method: 'POST',
        credentials: 'include',
        headers: buildAuthHeaders(),
        body: JSON.stringify({ orientationText: trimmed }),
      });

      const data = await parseJsonSafe<{
        profile?: UserMailProfile;
        summary?: string;
        error?: string;
      }>(res, 'Oryantasyon metni işlenemedi.');

      if (!res.ok) {
        throw new Error(data.error || 'Oryantasyon metni kaydedilemedi.');
      }

      if (data.profile) {
        onProfileUpdated(data.profile);
        setOrientationDraft(data.profile.orientationText || trimmed);
      }
      setLearningFeedback(
        data.summary || 'Oryantasyon metniniz öğrenildi ve profilinize kaydedildi.'
      );
    } catch (err: unknown) {
      setErrorMessage(err instanceof Error ? err.message : 'Oryantasyon kaydedilemedi.');
    } finally {
      setIsSavingOrientation(false);
    }
  };

  const handleLearnFromHistory = async () => {
    if (isLearningHistory) return;
    setErrorMessage(null);
    setLearningFeedback(null);
    setIsLearningHistory(true);

    try {
      const inboxSamples = [
        ...outlookEmails.slice(0, 8).map((e) => ({
          provider: 'outlook' as const,
          from: e.senderName ? `${e.senderName} <${e.senderEmail}>` : e.senderEmail,
          to: e.to || '',
          cc: e.cc || '',
          subject: e.subject,
          snippet: (e.analysis?.summary || e.snippet || '').slice(0, 110),
        })),
        ...gmailEmails.slice(0, 8).map((e) => ({
          provider: 'gmail' as const,
          from: e.senderName ? `${e.senderName} <${e.senderEmail}>` : e.senderEmail,
          to: e.to || '',
          cc: e.cc || '',
          subject: e.subject,
          snippet: (e.analysis?.summary || e.snippet || '').slice(0, 110),
        })),
      ].slice(0, 14);

      const res = await fetch('/api/ai/learn-from-history', {
        method: 'POST',
        credentials: 'include',
        headers: buildAuthHeaders(),
        body: JSON.stringify({ inboxSamples }),
      });

      const data = await parseJsonSafe<{
        profile?: UserMailProfile;
        analyzedEmailsCount?: number;
        summary?: string;
        error?: string;
      }>(res, 'Geçmiş e-postalar incelenemedi.');

      if (!res.ok) {
        throw new Error(data.error || 'Geçmiş e-postalardan öğrenme başarısız oldu.');
      }

      if (data.profile) {
        onProfileUpdated(data.profile);
        if (data.profile.orientationText && !orientationDraft.trim()) {
          setOrientationDraft(data.profile.orientationText);
        }
      }
      const prefix = data.analyzedEmailsCount
        ? `${data.analyzedEmailsCount} geçmiş/gönderilmiş e-posta incelendi. `
        : '';
      setLearningFeedback(`${prefix}${data.summary || 'Profiliniz güncellendi.'}`);
    } catch (err: unknown) {
      setErrorMessage(err instanceof Error ? err.message : 'Geçmiş mailler okunamadı.');
    } finally {
      setIsLearningHistory(false);
    }
  };

  const handleLearnAction = async (payload: {
    type: string;
    value?: string;
  }) => {
    setIsUpdatingMemory(true);
    setErrorMessage(null);
    try {
      const res = await fetch('/api/ai/learn', {
        method: 'POST',
        credentials: 'include',
        headers: buildAuthHeaders(),
        body: JSON.stringify(payload),
      });
      const data = await parseJsonSafe<{
        profile?: UserMailProfile;
        error?: string;
      }>(res, 'Tercih güncellenemedi.');
      if (!res.ok) {
        throw new Error(data.error || 'Tercih güncellenemedi.');
      }
      if (data.profile) {
        onProfileUpdated(data.profile);
        if (payload.type === 'clear_all') {
          setOrientationDraft('');
          setLearningFeedback(null);
        }
      }
    } catch (err: unknown) {
      setErrorMessage(err instanceof Error ? err.message : 'Hafıza güncellenemedi.');
    } finally {
      setIsUpdatingMemory(false);
    }
  };

  const learnedCount =
    (profile?.vipSenders.length || 0) +
    (profile?.priorityTopics.length || 0) +
    (profile?.mutedTopicsOrSenders.length || 0) +
    (profile?.notes.length || 0) +
    (profile?.preferredName ? 1 : 0) +
    (profile?.orientationText ? 1 : 0);

  return (
    <div
      className="fixed inset-0 z-50 flex justify-end bg-[#183B14]/45"
      role="dialog"
      aria-modal="true"
      aria-labelledby="ai-assistant-title"
    >
      <div className="h-[100dvh] w-full max-w-xl bg-white border-l border-[#E1E5E1] flex flex-col shadow-xl">
        {/* Header */}
        <div className="flex items-start justify-between gap-4 border-b border-[#2C6E25] px-5 sm:px-6 py-4 pt-safe bg-[#1E5319] text-white">
          <div className="flex items-center gap-3 min-w-0">
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#296D20] border border-[#FCB900]/70 text-[#FCB900]">
              <Sparkles className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <h2
                id="ai-assistant-title"
                className="font-display text-base font-bold text-white truncate"
              >
                Akıllı Posta Asistanı
              </h2>
              <p className="text-[11px] text-[#CFE2CC] truncate">
                Sadece e-postalarınız için · {totalLoadedCount} ileti hazır ·{' '}
                {learnedCount > 0 ? `${learnedCount} öğrenilmiş bilgi` : 'Oryantasyona hazır'}
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Asistanı kapat"
            className="min-w-[40px] min-h-[40px] flex items-center justify-center rounded-lg text-[#E8F5E5] hover:bg-[#266320] cursor-pointer -mr-1"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Clean 2-Tab Navigation */}
        <div className="grid grid-cols-2 border-b border-[#E1E5E1] bg-[#F7F9F7] px-4 py-2 gap-2">
          <button
            type="button"
            onClick={() => setActiveTab('chat')}
            className={`flex items-center justify-center gap-2 py-2 px-3 rounded-xl text-xs font-bold transition-colors cursor-pointer ${
              activeTab === 'chat'
                ? 'bg-[#296D20] text-white'
                : 'text-[#4A4E4A] hover:bg-[#EAECEA]'
            }`}
          >
            <MessageSquare className="w-3.5 h-3.5" />
            <span>Sohbet &amp; Mail Bul</span>
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('orientation')}
            className={`flex items-center justify-center gap-2 py-2 px-3 rounded-xl text-xs font-bold transition-colors cursor-pointer ${
              activeTab === 'orientation'
                ? 'bg-[#296D20] text-white'
                : 'text-[#4A4E4A] hover:bg-[#EAECEA]'
            }`}
          >
            <Brain className="w-3.5 h-3.5" />
            <span>Oryantasyon &amp; Beni Tanı</span>
            {learnedCount > 0 && (
              <span
                className={`font-mono text-[10px] px-1.5 py-0.5 rounded ${
                  activeTab === 'orientation'
                    ? 'bg-[#FCB900] text-[#183B14]'
                    : 'bg-[#E1ECE0] text-[#1E5319]'
                }`}
              >
                {learnedCount}
              </span>
            )}
          </button>
        </div>

        {activeTab === 'chat' ? (
          <>
            {/* Messages */}
            <div className="flex-1 overflow-y-auto px-5 sm:px-6 py-4 space-y-4 bg-[#F4F5F4]">
              {messages.map((msg) => (
                <div
                  key={msg.id}
                  className={`flex flex-col ${msg.role === 'user' ? 'items-end' : 'items-start'}`}
                >
                  <div
                    className={`max-w-[90%] rounded-2xl px-4 py-3 text-sm leading-relaxed ${
                      msg.role === 'user'
                        ? 'bg-[#296D20] text-white rounded-br-sm'
                        : msg.isOffTopic
                          ? 'bg-[#FFFBEB] border border-[#FCB900]/70 text-[#78350F] rounded-bl-sm'
                          : 'bg-white border border-[#E1E5E1] text-[#222222] rounded-bl-sm'
                    }`}
                  >
                    <p className="whitespace-pre-wrap">{msg.text}</p>

                    {msg.learnedSummary && (
                      <p className="mt-2 pt-2 border-t border-[#EAECEA] text-[11px] font-semibold text-[#296D20] flex items-center gap-1.5">
                        <Brain className="w-3.5 h-3.5 shrink-0" />
                        <span>Öğrenildi: {msg.learnedSummary}</span>
                      </p>
                    )}

                    {msg.matchedEmails && msg.matchedEmails.length > 0 && (
                      <div className="mt-3 space-y-2 border-t border-[#EAECEA] pt-2.5">
                        <p className="text-[11px] font-bold text-[#296D20]">
                          Bulunan E-postalar (açmak için dokunun)
                        </p>
                        {msg.matchedEmails.map((match) => {
                          const entry = allEmailsByKey.get(`${match.provider}:${match.id}`);
                          if (!entry) return null;
                          return (
                            <button
                              key={`${match.provider}:${match.id}`}
                              type="button"
                              onClick={() => onOpenEmail(entry.provider, entry.email)}
                              className="w-full text-left rounded-xl border border-[#E1E5E1] bg-[#F7F9F7] hover:bg-[#EEF6EE] hover:border-[#296D20]/40 px-3 py-2 transition-colors cursor-pointer"
                            >
                              <div className="flex items-center justify-between gap-2 text-[11px] text-[#5B5B5B]">
                                <span className="font-bold text-[#296D20]">
                                  {entry.provider === 'outlook' ? 'Outlook' : 'Gmail'}
                                  {entry.email.analysis.isCritical ? ' · Çok Önemli' : ''}
                                </span>
                                <span className="truncate">{entry.email.senderName}</span>
                              </div>
                              <p className="text-xs font-semibold text-[#222222] truncate mt-0.5 flex items-center gap-1.5">
                                <Mail className="w-3 h-3 text-[#296D20] shrink-0" />
                                <span className="truncate">{entry.email.subject}</span>
                              </p>
                            </button>
                          );
                        })}
                      </div>
                    )}
                  </div>
                </div>
              ))}

              {isSending && (
                <div className="flex items-start">
                  <div className="rounded-2xl rounded-bl-sm bg-white border border-[#E1E5E1] px-4 py-3 text-xs text-[#5B5B5B] flex items-center gap-2">
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-[#296D20]" />
                    <span>E-postalarınız taranıyor...</span>
                  </div>
                </div>
              )}

              {errorMessage && (
                <div
                  role="alert"
                  className="rounded-xl border border-[#DC2626]/30 bg-[#FEF2F2] px-4 py-2.5 text-xs text-[#991B1B]"
                >
                  {errorMessage}
                </div>
              )}

              <div ref={listEndRef} />
            </div>

            {/* Quick Prompts + Input */}
            <div className="border-t border-[#E1E5E1] bg-white px-4 sm:px-5 pt-3 pb-[max(0.875rem,env(safe-area-inset-bottom))] space-y-2.5">
              <div className="flex flex-wrap gap-1.5">
                {QUICK_PROMPTS.map((q) => (
                  <button
                    key={q}
                    type="button"
                    disabled={isSending}
                    onClick={() => void handleSendMessage(q)}
                    className="px-2.5 py-1 text-[11px] font-semibold text-[#296D20] bg-[#F0FDF4] hover:bg-[#DCFCE7] border border-[#009640]/25 rounded-lg transition-colors cursor-pointer disabled:opacity-50"
                  >
                    {q}
                  </button>
                ))}
                <button
                  type="button"
                  onClick={() => setActiveTab('orientation')}
                  className="px-2.5 py-1 text-[11px] font-bold text-[#78350F] bg-[#FFFBEB] hover:bg-[#FEF3C7] border border-[#FCB900]/60 rounded-lg transition-colors cursor-pointer"
                >
                  Oryantasyon Ver / Maillerden Öğren
                </button>
              </div>

              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  void handleSendMessage();
                }}
                className="flex items-center gap-2"
              >
                <input
                  type="text"
                  value={input}
                  onChange={(e) => setInput(e.target.value)}
                  placeholder="Mail ara, özet iste veya önceliklerini öğret..."
                  aria-label="Posta asistanına yaz"
                  className="flex-1 px-3.5 min-h-[44px] text-sm bg-[#F7F9F7] border border-[#E1E5E1] rounded-xl text-[#222222] placeholder:text-[#5B5B5B] focus:bg-white focus:border-[#296D20] focus:outline-none"
                />
                <button
                  type="submit"
                  disabled={isSending || !input.trim()}
                  aria-label="Gönder"
                  className="min-w-[44px] min-h-[44px] flex items-center justify-center rounded-xl bg-[#296D20] hover:bg-[#009640] text-white transition-colors disabled:opacity-50 cursor-pointer"
                >
                  <Send className="w-4 h-4" />
                </button>
              </form>
            </div>
          </>
        ) : (
          /* Orientation & History Learning Tab */
          <div className="flex-1 overflow-y-auto px-5 sm:px-6 py-5 space-y-5 bg-[#F4F5F4] pb-[max(1.25rem,env(safe-area-inset-bottom))]">
            {errorMessage && (
              <div
                role="alert"
                className="rounded-xl border border-[#DC2626]/30 bg-[#FEF2F2] px-4 py-3 text-xs text-[#991B1B]"
              >
                {errorMessage}
              </div>
            )}

            {learningFeedback && (
              <div
                role="status"
                className="rounded-xl border border-[#009640]/35 bg-[#F0FDF4] px-4 py-3 text-xs text-[#1E5319] flex items-start gap-2.5"
              >
                <CheckCircle2 className="w-4 h-4 text-[#009640] shrink-0 mt-0.5" />
                <p className="leading-relaxed font-medium">{learningFeedback}</p>
              </div>
            )}

            {/* 1. Orientation Text Box */}
            <section className="rounded-2xl border border-[#E1E5E1] bg-white p-4 sm:p-5 space-y-3">
              <div className="flex items-start gap-3">
                <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#EDF7EC] text-[#296D20]">
                  <BookOpenCheck className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="font-display text-sm font-bold text-[#222222]">
                    Oryantasyon Metni İle Beni Tanı
                  </h3>
                  <p className="text-xs text-[#4A4E4A] mt-0.5 leading-relaxed">
                    Görevinizi, sorumluluk alanlarınızı, önemli kişileri ve{' '}
                    <strong>Kime (To) / Bilgi (CC)</strong> kısmında nasıl ayrım yapılmasını
                    istediğinizi yazın; asistan sizi tanıyıp tüm analizlere uygulasın.
                  </p>
                </div>
              </div>

              <textarea
                rows={4}
                value={orientationDraft}
                onChange={(e) => setOrientationDraft(e.target.value)}
                placeholder="Örn: Genel Müdür Yardımcısıyım. Finans, sözleşme ve yönetim kurulu mailleri önceliğimdir. Bilgi (CC) kısmında olsam bile bütçe/onay veya adım geçen mailleri acil say. Kime kısmında olsam bile genel şirket duyurularını önemli/bilgilendirme olarak ayır."
                className="w-full rounded-xl border border-[#E1E5E1] bg-[#F7F9F7] px-3.5 py-2.5 text-xs text-[#222222] placeholder:text-[#6B726B] focus:bg-white focus:border-[#296D20] focus:outline-none leading-relaxed"
              />

              <div className="flex items-center justify-end">
                <button
                  type="button"
                  disabled={isSavingOrientation || orientationDraft.trim().length < 10}
                  onClick={() => void handleSaveOrientation()}
                  className="inline-flex items-center gap-2 px-4 min-h-[38px] text-xs font-bold text-white bg-[#296D20] hover:bg-[#009640] rounded-xl transition-colors cursor-pointer disabled:opacity-50"
                >
                  {isSavingOrientation ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <BookOpenCheck className="w-3.5 h-3.5 text-[#FCB900]" />
                  )}
                  <span>
                    {isSavingOrientation ? 'Öğreniliyor...' : 'Oryantasyon Metnini Öğret'}
                  </span>
                </button>
              </div>
            </section>

            {/* 2. Learn From Past & Sent Emails */}
            <section className="rounded-2xl border border-[#E1E5E1] bg-white p-4 sm:p-5 space-y-3">
              <div className="flex items-start gap-3">
                <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#FFFBEB] border border-[#FCB900]/50 text-[#B45309]">
                  <History className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="font-display text-sm font-bold text-[#222222]">
                    Geçmiş ve Gönderilmiş Maillerimden Beni Tanı
                  </h3>
                  <p className="text-xs text-[#4A4E4A] mt-0.5 leading-relaxed">
                    Bağlı Outlook / Gmail gelen kutunuzu ve gönderilmiş e-postalarınızı okuyarak
                    rolünüzü, iletişim tarzınızı, sık görüştüğünüz önemli kişileri ve öncelikli iş
                    konularınızı otomatik öğrenir.
                  </p>
                </div>
              </div>

              <button
                type="button"
                disabled={isLearningHistory}
                onClick={() => void handleLearnFromHistory()}
                className="w-full inline-flex items-center justify-center gap-2 px-4 min-h-[40px] text-xs font-bold text-[#183B14] bg-[#FCB900] hover:bg-[#F5B000] rounded-xl transition-colors cursor-pointer disabled:opacity-60"
              >
                {isLearningHistory ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <History className="w-3.5 h-3.5" />
                )}
                <span>
                  {isLearningHistory
                    ? 'Geçmiş ve Gönderilmiş Mailler İnceleniyor...'
                    : 'Geçmiş Maillerimi Oku ve Beni Tanı'}
                </span>
              </button>
            </section>

            {/* 3. Learned Profile Summary */}
            <section className="rounded-2xl border border-[#E1E5E1] bg-white p-4 sm:p-5 space-y-3.5 text-xs">
              <div className="flex items-center justify-between">
                <h3 className="font-display text-sm font-bold text-[#222222]">
                  Asistanın Sizi Tanıdığı Profil
                </h3>
                {learnedCount > 0 && (
                  <button
                    type="button"
                    disabled={isUpdatingMemory}
                    onClick={() => void handleLearnAction({ type: 'clear_all' })}
                    className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#991B1B] hover:underline cursor-pointer"
                  >
                    <Trash2 className="w-3 h-3" />
                    <span>Hafızayı Sıfırla</span>
                  </button>
                )}
              </div>

              {(profile?.preferredName || profile?.roleSummary) && (
                <div className="rounded-xl bg-[#F7F9F7] border border-[#E1E5E1] px-3.5 py-2.5 text-[#222222] leading-relaxed">
                  {profile.preferredName && (
                    <span className="font-bold text-[#296D20]">{profile.preferredName}</span>
                  )}
                  {profile.preferredName && profile.roleSummary ? ' · ' : ''}
                  {profile.roleSummary && <span>{profile.roleSummary}</span>}
                </div>
              )}

              {/* VIP Senders */}
              <div>
                <p className="font-bold text-[#296D20] mb-1.5">Önemli Kişi / Kurumlar (VIP)</p>
                {profile && profile.vipSenders.length > 0 ? (
                  <div className="flex flex-wrap gap-1.5">
                    {profile.vipSenders.map((sender) => (
                      <span
                        key={sender}
                        className="inline-flex items-center gap-1 rounded-lg bg-[#FFFBEB] border border-[#FCB900]/60 px-2.5 py-1 text-[11px] font-semibold text-[#78350F]"
                      >
                        <span>{sender}</span>
                        <button
                          type="button"
                          disabled={isUpdatingMemory}
                          onClick={() =>
                            void handleLearnAction({ type: 'remove_vip', value: sender })
                          }
                          aria-label={`${sender} VIP kaydını sil`}
                          className="text-[#92400E] hover:text-[#222222] cursor-pointer"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </span>
                    ))}
                  </div>
                ) : (
                  <p className="text-[11px] text-[#5B5B5B]">
                    Henüz VIP kişi eklenmedi. Oryantasyon vererek, geçmiş mailleri taratarak veya
                    mail kartlarından &ldquo;Önemli Öğret&rdquo; diyerek ekleyebilirsiniz.
                  </p>
                )}
              </div>

              {/* Priority Topics */}
              <div>
                <p className="font-bold text-[#296D20] mb-1.5">Öncelikli Konular</p>
                <div className="flex flex-wrap gap-1.5 mb-2">
                  {(profile?.priorityTopics || []).map((topic) => (
                    <span
                      key={topic}
                      className="inline-flex items-center gap-1 rounded-lg bg-[#F0FDF4] border border-[#009640]/35 px-2.5 py-1 text-[11px] font-semibold text-[#1E5319]"
                    >
                      <span>{topic}</span>
                      <button
                        type="button"
                        disabled={isUpdatingMemory}
                        onClick={() =>
                          void handleLearnAction({ type: 'remove_topic', value: topic })
                        }
                        aria-label={`${topic} konusunu sil`}
                        className="text-[#296D20] hover:text-[#222222] cursor-pointer"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    </span>
                  ))}
                </div>
                <form
                  onSubmit={(e) => {
                    e.preventDefault();
                    const trimmed = newTopic.trim();
                    if (!trimmed) return;
                    setNewTopic('');
                    void handleLearnAction({ type: 'add_topic', value: trimmed });
                  }}
                  className="flex gap-2"
                >
                  <input
                    type="text"
                    value={newTopic}
                    onChange={(e) => setNewTopic(e.target.value)}
                    placeholder="Öncelikli konu ekle (ör. ihracat, finans onayı)"
                    className="flex-1 px-3 py-1.5 text-xs bg-[#F7F9F7] border border-[#E1E5E1] rounded-lg text-[#222222] focus:bg-white focus:border-[#296D20] focus:outline-none"
                  />
                  <button
                    type="submit"
                    disabled={isUpdatingMemory || !newTopic.trim()}
                    className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-bold text-white bg-[#296D20] hover:bg-[#009640] rounded-lg disabled:opacity-50 cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Ekle</span>
                  </button>
                </form>
              </div>

              {/* Learned Notes */}
              {profile && profile.notes.length > 0 && (
                <div>
                  <p className="font-bold text-[#296D20] mb-1.5">Öğrenilen Çalışma Kuralları &amp; Notlar</p>
                  <ul className="space-y-1.5">
                    {profile.notes.map((note) => (
                      <li
                        key={note}
                        className="flex items-start justify-between gap-2 text-[11px] text-[#323232] bg-[#F7F9F7] rounded-lg px-3 py-2 leading-relaxed"
                      >
                        <span>{note}</span>
                        <button
                          type="button"
                          onClick={() =>
                            void handleLearnAction({ type: 'remove_note', value: note })
                          }
                          aria-label="Notu sil"
                          className="text-[#5B5B5B] hover:text-[#DC2626] shrink-0 cursor-pointer mt-0.5"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </li>
                    ))}
                  </ul>
                </div>
              )}
            </section>
          </div>
        )}
      </div>
    </div>
  );
}
