import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  ChevronDown,
  ChevronRight,
  ExternalLink,
  FileText,
  Layers,
  Loader2,
  MailCheck,
  Star,
  X,
} from 'lucide-react';
import { parseJsonSafe } from '../lib/safeFetch';
import { parseReadableEmailBlocks } from '../lib/textClean';
import type { MailProvider, ThreadEmailItem, TriageEmail } from '../types/mail';

interface EmailDetailDrawerProps {
  email: TriageEmail | null;
  provider: MailProvider;
  gmailToken?: string;
  onClose: () => void;
  onRequestMarkRead: (email: TriageEmail) => void;
  isMarkingRead?: boolean;
  onTeachImportant?: (email: TriageEmail) => void;
  isLearnedVip?: boolean;
}

type DetailTab = 'summary' | 'original';

function formatFullDate(internalDate: number, fallbackDate: string): string {
  if (!internalDate) return fallbackDate || '';
  try {
    return new Intl.DateTimeFormat('tr-TR', {
      day: 'numeric',
      month: 'long',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    }).format(new Date(internalDate));
  } catch {
    return fallbackDate || '';
  }
}

function formatCompactDate(internalDate: number, fallbackDate: string): string {
  if (!internalDate) return fallbackDate || '';
  try {
    return new Intl.DateTimeFormat('tr-TR', {
      day: 'numeric',
      month: 'short',
      hour: '2-digit',
      minute: '2-digit',
    }).format(new Date(internalDate));
  } catch {
    return fallbackDate || '';
  }
}

function getInitials(name: string): string {
  const parts = (name || '').trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return 'EP';
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return `${parts[0][0]}${parts[parts.length - 1][0]}`.toUpperCase();
}

const CATEGORY_LABELS: Record<TriageEmail['analysis']['category'], string> = {
  direct_action: 'Sizden İstenen',
  important: 'Önemli Bilgilendirme',
  irrelevant: 'Klasöre Taşınabilir',
};

function getSafeExternalUrl(url: string | undefined, fallback: string): string {
  if (!url) return fallback;
  try {
    const parsed = new URL(url);
    if (parsed.protocol === 'https:' || parsed.protocol === 'http:') {
      return parsed.toString();
    }
  } catch {
    // Fallback below
  }
  return fallback;
}

export function EmailDetailDrawer({
  email,
  provider,
  gmailToken,
  onClose,
  onRequestMarkRead,
  isMarkingRead = false,
  onTeachImportant,
  isLearnedVip = false,
}: EmailDetailDrawerProps) {
  const [activeTab, setActiveTab] = useState<DetailTab>('summary');
  const [threadMessages, setThreadMessages] = useState<ThreadEmailItem[]>([]);
  const [isLoadingThread, setIsLoadingThread] = useState(false);
  const [threadError, setThreadError] = useState<string | null>(null);
  const [expandedIds, setExpandedIds] = useState<string[]>([]);
  const loadedThreadKeyRef = useRef<string | null>(null);
  const messageRefs = useRef<Record<string, HTMLElement | null>>({});

  useEffect(() => {
    setActiveTab('summary');
    setThreadMessages([]);
    setThreadError(null);
    setIsLoadingThread(false);
    setExpandedIds(email ? [email.id] : []);
    loadedThreadKeyRef.current = null;
  }, [email?.id, provider]);

  useEffect(() => {
    if (!email || activeTab !== 'original') return;

    const cacheKey = `${provider}:${email.threadId}:${email.id}`;
    if (loadedThreadKeyRef.current === cacheKey && threadMessages.length > 0) {
      return;
    }

    let cancelled = false;
    const loadThread = async () => {
      setIsLoadingThread(true);
      setThreadError(null);

      try {
        const headers: Record<string, string> = {};
        let endpoint = '';
        if (provider === 'gmail') {
          if (!gmailToken) {
            throw new Error('Gmail oturum anahtarı bulunamadı.');
          }
          headers['Authorization'] = `Bearer ${gmailToken}`;
          endpoint = `/api/emails/thread/${encodeURIComponent(email.threadId)}`;
        } else {
          endpoint = `/api/outlook/thread/${encodeURIComponent(
            email.threadId
          )}?messageId=${encodeURIComponent(email.id)}`;
        }

        const res = await fetch(endpoint, {
          method: 'GET',
          credentials: 'include',
          headers,
        });

        const data = await parseJsonSafe<{
          messages?: ThreadEmailItem[];
          error?: string;
        }>(res, 'Orijinal ileti ve silsile alınamadı.');

        if (!res.ok) {
          throw new Error(data.error || 'Orijinal ileti yüklenemedi.');
        }

        if (cancelled) return;
        const msgs = Array.isArray(data.messages) ? data.messages : [];
        setThreadMessages(msgs);
        loadedThreadKeyRef.current = cacheKey;

        if (msgs.length > 0) {
          const targetId = msgs.some((m) => m.id === email.id)
            ? email.id
            : msgs[msgs.length - 1].id;
          setExpandedIds([targetId]);
        }
      } catch (err: unknown) {
        if (!cancelled) {
          setThreadError(
            err instanceof Error ? err.message : 'Orijinal mail içeriği yüklenirken hata oluştu.'
          );
        }
      } finally {
        if (!cancelled) {
          setIsLoadingThread(false);
        }
      }
    };

    void loadThread();

    return () => {
      cancelled = true;
    };
  }, [activeTab, email, provider, gmailToken, threadMessages.length]);

  const readableBlocks = useMemo(() => {
    if (!email) return [];
    const source = email.bodyText?.trim() ? email.bodyText : email.snippet || '';
    return parseReadableEmailBlocks(source);
  }, [email]);

  if (!email) return null;

  const fallbackUrl =
    provider === 'outlook'
      ? 'https://outlook.live.com/mail/0/'
      : `https://mail.google.com/mail/u/0/#inbox/${encodeURIComponent(email.threadId)}`;
  const externalUrl = getSafeExternalUrl(email.webLink, fallbackUrl);
  const openLabel = provider === 'outlook' ? "Outlook'ta Aç" : "Gmail'de Aç";

  const toggleExpandMessage = (id: string) => {
    setExpandedIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const handleSelectFromIndex = (id: string) => {
    setExpandedIds((prev) => (prev.includes(id) ? prev : [...prev, id]));
    window.setTimeout(() => {
      messageRefs.current[id]?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 60);
  };

  const allExpanded =
    threadMessages.length > 0 && threadMessages.every((m) => expandedIds.includes(m.id));

  return (
    <div
      className="fixed inset-0 z-40 flex justify-end bg-[#183B14]/45"
      role="dialog"
      aria-modal="true"
      aria-labelledby="drawer-subject-title"
    >
      <div
        className={`h-[100dvh] w-full bg-white border-l border-[#E1E5E1] flex flex-col shadow-xl transition-[max-width] duration-200 ${
          activeTab === 'original' ? 'max-w-4xl' : 'max-w-3xl'
        }`}
      >
        {/* Top Header */}
        <div className="flex items-start justify-between gap-4 border-b border-[#EAECEA] px-5 sm:px-7 py-4 pt-safe bg-white">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2 text-xs text-[#5B5B5B] mb-1.5">
              <span
                className={
                  email.analysis.category === 'direct_action'
                    ? 'font-bold text-[#9A5B00]'
                    : email.analysis.category === 'important'
                      ? 'font-bold text-[#296D20]'
                      : 'font-semibold text-[#5B5B5B]'
                }
              >
                {CATEGORY_LABELS[email.analysis.category]}
              </span>
              {email.analysis.isCritical && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="font-bold text-[#9A5B00]">Çok Önemli</span>
                </>
              )}
              <span aria-hidden="true">·</span>
              <span className="tabular-nums">
                {formatFullDate(email.internalDate, email.date)}
              </span>
              <span aria-hidden="true">·</span>
              <span>{email.isUnread ? 'Okunmadı' : 'Okundu'}</span>
              {email.movedToFolder && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-[#296D20] font-semibold">
                    Klasör: {email.movedToFolder}
                  </span>
                </>
              )}
            </div>
            <h2
              id="drawer-subject-title"
              className="font-display text-lg sm:text-xl font-bold text-[#183B14] leading-snug text-balance"
            >
              {email.subject}
            </h2>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Detay panelini kapat"
            className="min-w-[44px] min-h-[44px] flex items-center justify-center rounded-lg text-[#5B5B5B] hover:bg-[#F2F4F2] hover:text-[#222222] transition-colors cursor-pointer shrink-0 -mr-2"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Always-Visible Pinned Executive Summary Band + 2-Option Mode Switcher */}
        <div className="border-b border-[#E1E5E1] bg-[#F6F9F6] px-5 sm:px-7 py-4 space-y-3.5">
          <div className="space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <p className="text-xs font-bold tracking-wide text-[#296D20]">Yönetici Özeti</p>
              {email.analysis.category === 'direct_action' && email.analysis.deadline && (
                <span className="text-xs font-bold text-[#9A5B00] tabular-nums">
                  Son Tarih: {email.analysis.deadline}
                </span>
              )}
            </div>
            <p className="text-[15px] text-[#1E241E] leading-relaxed font-normal">
              {email.analysis.summary}
            </p>
            {email.analysis.category === 'direct_action' && email.analysis.actionRequired && (
              <div className="rounded-lg border border-[#FCB900]/70 bg-[#FFFBEB] px-3.5 py-2.5 flex items-start gap-2.5">
                <AlertCircle className="w-4 h-4 text-[#B45309] shrink-0 mt-0.5" />
                <p className="text-xs sm:text-[13px] text-[#78350F] leading-relaxed">
                  <strong className="font-bold">Sizden İstenen:</strong>{' '}
                  {email.analysis.actionRequired}
                </p>
              </div>
            )}
          </div>

          {/* 2 Options: Özet vs Orijinal Mail & Silsile */}
          <div
            role="tablist"
            aria-label="E-posta görünüm seçimi"
            className="grid grid-cols-2 gap-1.5 rounded-xl bg-[#E9EFE9] p-1 border border-[#D8E2D8]"
          >
            <button
              type="button"
              role="tab"
              aria-selected={activeTab === 'summary'}
              onClick={() => setActiveTab('summary')}
              className={`inline-flex items-center justify-center gap-2 min-h-[38px] rounded-lg text-xs font-bold transition-colors whitespace-nowrap cursor-pointer ${
                activeTab === 'summary'
                  ? 'bg-[#296D20] text-white shadow-xs'
                  : 'text-[#2B332B] hover:bg-white/75'
              }`}
            >
              <FileText className="w-3.5 h-3.5" />
              <span>Özet &amp; Temiz Metin</span>
            </button>

            <button
              type="button"
              role="tab"
              aria-selected={activeTab === 'original'}
              onClick={() => setActiveTab('original')}
              className={`inline-flex items-center justify-center gap-2 min-h-[38px] rounded-lg text-xs font-bold transition-colors whitespace-nowrap cursor-pointer ${
                activeTab === 'original'
                  ? 'bg-[#296D20] text-white shadow-xs'
                  : 'text-[#2B332B] hover:bg-white/75'
              }`}
            >
              <Layers className="w-3.5 h-3.5 text-[#FCB900]" />
              <span>
                Orijinal Mail &amp; Silsile
                {threadMessages.length > 0 ? ` (${threadMessages.length})` : ''}
              </span>
            </button>
          </div>
        </div>

        {/* Scrollable Main Content */}
        <div className="flex-1 overflow-y-auto px-5 sm:px-7 py-6 bg-white">
          {activeTab === 'summary' ? (
            <div className="space-y-6">
              {/* Two-Column Executive Envelope Bar (Whitespace + Hairline Divider, No Nested Card Boxes) */}
              <div className="grid grid-cols-1 md:grid-cols-12 gap-5 pb-5 border-b border-[#EAECEA]">
                <div className="md:col-span-7 flex items-start gap-3.5 min-w-0">
                  <div className="h-10 w-10 rounded-lg bg-[#1E5319] text-[#FCB900] flex items-center justify-center text-xs font-bold shrink-0 tracking-wide">
                    {getInitials(email.senderName)}
                  </div>
                  <div className="min-w-0 space-y-1">
                    <p className="text-sm font-bold text-[#222222] truncate">
                      {email.senderName}
                    </p>
                    {email.senderEmail && (
                      <p className="text-xs text-[#5B5B5B] break-all">{email.senderEmail}</p>
                    )}
                    {email.to && (
                      <p className="text-xs text-[#4A4E4A] break-all pt-1">
                        <span className="font-semibold text-[#222222]">Kime:</span> {email.to}
                      </p>
                    )}
                    {email.cc && (
                      <p className="text-xs text-[#4A4E4A] break-all">
                        <span className="font-semibold text-[#222222]">Bilgi:</span> {email.cc}
                      </p>
                    )}
                  </div>
                </div>

                <div className="md:col-span-5 md:border-l md:border-[#EAECEA] md:pl-5 space-y-2 text-xs">
                  <div>
                    <span className="text-[#5B5B5B] block">Gönderim Zamanı</span>
                    <span className="font-semibold text-[#222222] tabular-nums">
                      {formatFullDate(email.internalDate, email.date)}
                    </span>
                  </div>
                  {email.analysis.reason && (
                    <div>
                      <span className="text-[#5B5B5B] block">Sınıflandırma Gerekçesi</span>
                      <span className="text-[#2B332B] leading-relaxed block">
                        {email.analysis.reason}
                      </span>
                    </div>
                  )}
                </div>
              </div>

              {/* Editorial Clean Body Prose */}
              <div className="space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <h3 className="font-display text-sm font-bold text-[#183B14]">
                    İleti İçeriği
                  </h3>
                  <button
                    type="button"
                    onClick={() => setActiveTab('original')}
                    className="text-xs font-bold text-[#296D20] hover:text-[#009640] hover:underline cursor-pointer"
                  >
                    Fotoğraflı Orijinal Maili Aç →
                  </button>
                </div>

                {readableBlocks.length === 0 ? (
                  <p className="text-sm text-[#5B5B5B] leading-relaxed">
                    Bu e-postada görüntülenecek düz metin bulunamadı. Görsel ağırlıklı bir iletiyse
                    sağ üstten <strong className="text-[#296D20]">Orijinal Mail &amp; Silsile</strong>{' '}
                    sekmesini açabilirsiniz.
                  </p>
                ) : (
                  <article className="space-y-4 max-w-[68ch] text-[14.5px] text-[#2B302B] leading-[1.72]">
                    {readableBlocks.map((block, index) => {
                      if (block.type === 'heading') {
                        return (
                          <h4
                            key={index}
                            className="font-display text-[15px] font-bold text-[#183B14] pt-2 first:pt-0"
                          >
                            {block.text}
                          </h4>
                        );
                      }
                      if (block.type === 'list') {
                        return (
                          <ul
                            key={index}
                            className="list-disc pl-5 space-y-2 marker:text-[#296D20]"
                          >
                            {block.items.map((item, itemIdx) => (
                              <li key={itemIdx} className="text-[14px] text-[#2B302B] leading-relaxed">
                                {item}
                              </li>
                            ))}
                          </ul>
                        );
                      }
                      if (block.type === 'signature') {
                        return (
                          <div
                            key={index}
                            className="pt-4 mt-5 border-t border-[#EAECEA] text-xs text-[#5B5B5B] space-y-1 leading-relaxed"
                          >
                            {block.lines.map((line, lineIdx) => (
                              <p key={lineIdx}>{line}</p>
                            ))}
                          </div>
                        );
                      }
                      return (
                        <p key={index} className="break-words">
                          {block.text}
                        </p>
                      );
                    })}
                  </article>
                )}
              </div>
            </div>
          ) : (
            <div className="space-y-4">
              {isLoadingThread && (
                <div className="rounded-xl border border-[#E1E5E1] bg-[#FAFBF9] p-8 flex flex-col items-center justify-center gap-2.5 text-center">
                  <Loader2 className="w-6 h-6 animate-spin text-[#296D20]" />
                  <p className="text-sm font-semibold text-[#222222]">
                    Orijinal mail, görseller ve konuşma silsilesi yükleniyor...
                  </p>
                  <p className="text-xs text-[#5B5B5B]">
                    Tüm fotoğraflar, tablolar ve önceki yanıtlar hazırlanıyor.
                  </p>
                </div>
              )}

              {threadError && !isLoadingThread && (
                <div
                  role="alert"
                  className="rounded-xl border border-[#DC2626]/30 bg-[#FEF2F2] px-4 py-3 text-xs text-[#991B1B]"
                >
                  {threadError}
                </div>
              )}

              {!isLoadingThread && threadMessages.length > 0 && (
                <>
                  {/* Thread Index / Directory */}
                  <section
                    aria-label="Mail silsilesi dizini"
                    className="rounded-xl border border-[#E1E5E1] bg-white overflow-hidden"
                  >
                    <div className="flex items-center justify-between gap-3 px-4 py-2.5 bg-[#F4F6F4] border-b border-[#E1E5E1]">
                      <div className="flex items-center gap-2">
                        <Layers className="w-3.5 h-3.5 text-[#296D20]" />
                        <h3 className="text-xs font-bold text-[#222222]">
                          Mail Silsilesi Dizini ({threadMessages.length} ileti)
                        </h3>
                      </div>
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedIds(allExpanded ? [] : threadMessages.map((m) => m.id))
                        }
                        className="text-[11px] font-bold text-[#296D20] hover:underline cursor-pointer"
                      >
                        {allExpanded ? 'Tümünü Daralt' : 'Tümünü Aç'}
                      </button>
                    </div>

                    <div className="divide-y divide-[#EAECEA]">
                      {threadMessages.map((msg, idx) => {
                        const isOpen = expandedIds.includes(msg.id);
                        return (
                          <button
                            key={msg.id}
                            type="button"
                            onClick={() => handleSelectFromIndex(msg.id)}
                            className={`w-full text-left px-4 py-2.5 flex items-center justify-between gap-3 transition-colors cursor-pointer ${
                              isOpen ? 'bg-[#F0FDF4]/70' : 'hover:bg-[#F7F9F7]'
                            }`}
                          >
                            <div className="min-w-0 flex items-center gap-2.5 flex-1">
                              <span className="font-mono text-[11px] font-bold text-[#296D20] tabular-nums shrink-0">
                                {String(idx + 1).padStart(2, '0')}
                              </span>
                              <div className="min-w-0 flex-1">
                                <div className="flex flex-wrap items-center gap-1.5 text-xs">
                                  <span className="font-bold text-[#222222] truncate">
                                    {msg.senderName}
                                  </span>
                                  {msg.isSentByMe && (
                                    <span className="text-[11px] font-semibold text-[#1E5319]">
                                      · Siz
                                    </span>
                                  )}
                                  {msg.isUnread && (
                                    <span className="text-[11px] font-bold text-[#9A5B00]">
                                      · Okunmadı
                                    </span>
                                  )}
                                </div>
                                <p className="text-[11px] text-[#5B5B5B] truncate mt-0.5">
                                  {msg.snippet || msg.subject}
                                </p>
                              </div>
                            </div>

                            <div className="flex items-center gap-2 shrink-0">
                              <span className="font-mono text-[11px] text-[#5B5B5B] tabular-nums">
                                {formatCompactDate(msg.internalDate, msg.date)}
                              </span>
                              {isOpen ? (
                                <ChevronDown className="w-4 h-4 text-[#296D20]" />
                              ) : (
                                <ChevronRight className="w-4 h-4 text-[#5B5B5B]" />
                              )}
                            </div>
                          </button>
                        );
                      })}
                    </div>
                  </section>

                  {/* Clickable Accordion Thread Cards */}
                  <div className="space-y-3">
                    {threadMessages.map((msg, idx) => {
                      const isOpen = expandedIds.includes(msg.id);
                      return (
                        <article
                          key={msg.id}
                          ref={(el) => {
                            messageRefs.current[msg.id] = el;
                          }}
                          className={`rounded-xl border bg-white overflow-hidden transition-colors ${
                            isOpen
                              ? 'border-[#296D20]/45 shadow-xs'
                              : 'border-[#E1E5E1] hover:border-[#296D20]/30'
                          }`}
                        >
                          <button
                            type="button"
                            onClick={() => toggleExpandMessage(msg.id)}
                            aria-expanded={isOpen}
                            className="w-full text-left px-4 py-3.5 flex items-start justify-between gap-3 bg-[#F7F9F7] hover:bg-[#F1F5F1] transition-colors cursor-pointer"
                          >
                            <div className="min-w-0 flex-1">
                              <div className="flex flex-wrap items-center gap-2 text-xs">
                                <span className="font-mono text-[11px] font-bold text-[#5B5B5B] tabular-nums">
                                  #{idx + 1}
                                </span>
                                <span className="font-bold text-[#222222]">{msg.senderName}</span>
                                {msg.senderEmail && (
                                  <span className="text-[#5B5B5B] text-[11px] truncate">
                                    &lt;{msg.senderEmail}&gt;
                                  </span>
                                )}
                                {msg.isSentByMe && (
                                  <span className="text-[11px] font-semibold text-[#1E5319]">
                                    · Gönderdiğiniz
                                  </span>
                                )}
                              </div>
                              {!isOpen && (
                                <p className="text-xs text-[#5B5B5B] truncate mt-1">
                                  {msg.snippet || '(İçeriği açmak için tıklayın)'}
                                </p>
                              )}
                            </div>

                            <div className="flex items-center gap-2 shrink-0">
                              <span className="font-mono text-[11px] text-[#5B5B5B] tabular-nums">
                                {formatCompactDate(msg.internalDate, msg.date)}
                              </span>
                              {isOpen ? (
                                <ChevronDown className="w-4 h-4 text-[#296D20]" />
                              ) : (
                                <ChevronRight className="w-4 h-4 text-[#5B5B5B]" />
                              )}
                            </div>
                          </button>

                          {isOpen && (
                            <div className="border-t border-[#EAECEA]">
                              <div className="px-4 py-2.5 bg-white border-b border-[#F0F2F0] text-[11px] text-[#5B5B5B] space-y-0.5">
                                {msg.to && (
                                  <p className="break-all">
                                    <strong className="text-[#323232]">Kime:</strong> {msg.to}
                                  </p>
                                )}
                                {msg.cc && (
                                  <p className="break-all">
                                    <strong className="text-[#323232]">Bilgi:</strong> {msg.cc}
                                  </p>
                                )}
                                <p>
                                  <strong className="text-[#323232]">Tarih:</strong>{' '}
                                  {formatFullDate(msg.internalDate, msg.date)}
                                </p>
                              </div>

                              <iframe
                                title={`Orijinal e-posta: ${msg.subject} (${idx + 1})`}
                                sandbox="allow-popups allow-popups-to-escape-sandbox"
                                srcDoc={msg.bodyHtml}
                                className="w-full h-[64vh] min-h-[460px] bg-white border-0 block"
                              />
                            </div>
                          )}
                        </article>
                      );
                    })}
                  </div>
                </>
              )}
            </div>
          )}
        </div>

        {/* Footer Actions */}
        <div className="flex flex-wrap items-center justify-between gap-2.5 border-t border-[#EAECEA] px-5 sm:px-7 pt-3.5 pb-[max(0.875rem,env(safe-area-inset-bottom))] bg-white">
          <div className="flex items-center gap-2">
            <a
              href={externalUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-2 px-3.5 min-h-[44px] text-xs font-semibold text-[#222222] border border-[#D1D5D1] rounded-lg hover:bg-[#F4F5F4] transition-colors whitespace-nowrap shrink-0"
            >
              <ExternalLink className="w-3.5 h-3.5" />
              <span>{openLabel}</span>
            </a>

            {onTeachImportant && (
              <button
                type="button"
                onClick={() => onTeachImportant(email)}
                className={`inline-flex items-center gap-1.5 px-3 min-h-[44px] text-xs font-semibold border rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  isLearnedVip
                    ? 'bg-[#FFFBEB] border-[#FCB900] text-[#78350F]'
                    : 'bg-white border-[#D1D5D1] text-[#296D20] hover:bg-[#F0FDF4]'
                }`}
              >
                <Star
                  className={`w-3.5 h-3.5 ${
                    isLearnedVip ? 'fill-[#FCB900] text-[#B45309]' : ''
                  }`}
                />
                <span>{isLearnedVip ? 'VIP Kayıtlı' : 'Önemli Öğret'}</span>
              </button>
            )}
          </div>

          <div className="flex items-center gap-2.5">
            {email.isUnread && (
              <button
                type="button"
                onClick={() => onRequestMarkRead(email)}
                disabled={isMarkingRead}
                className="inline-flex items-center gap-2 px-4 min-h-[44px] text-xs font-bold text-white bg-[#296D20] rounded-lg hover:bg-[#009640] transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-60"
              >
                {isMarkingRead ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <MailCheck className="w-3.5 h-3.5" />
                )}
                <span>{isMarkingRead ? 'İşaretleniyor...' : 'Okundu İşaretle'}</span>
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="px-4 min-h-[44px] text-xs font-semibold text-[#323232] bg-[#F1F2F1] rounded-lg hover:bg-[#E4E6E4] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              Kapat
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
