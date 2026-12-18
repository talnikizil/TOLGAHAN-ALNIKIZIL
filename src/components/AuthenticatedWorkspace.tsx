import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Bell,
  BellOff,
  BellRing,
  Bot,
  CheckCircle2,
  ChevronRight,
  FolderInput,
  Inbox,
  ListChecks,
  LogOut,
  Menu,
  Plus,
  RefreshCw,
  Search,
  SlidersHorizontal,
  Sparkles,
  Star,
  X,
} from 'lucide-react';
import firebaseConfig from '../../firebase-applet-config.json';
import type { ConnectedGmailAccount, ConnectedOutlookAccount } from '../App';
import { resolveSourceFolderName, sanitizeFolderName } from '../lib/folderResolver';
import {
  buildLocalExecutiveBrief,
  computeProfileSignature,
  getCachedAnalyses,
  loadAcknowledgedCriticalIds,
  loadLocalAiProfile,
  loadNotificationSettings,
  saveAcknowledgedCriticalIds,
  saveCachedAnalyses,
  saveLocalAiProfile,
  saveNotificationSettings,
} from '../lib/mailCache';
import { parseJsonSafe } from '../lib/safeFetch';
import { playCriticalAlertChime } from '../lib/soundAlert';
import type {
  AnalysisResponse,
  AnalyzedEmailResult,
  EmailMessage,
  MailProvider,
  NotificationSettings,
  ScanScope,
  TriageCategory,
  TriageEmail,
  UserMailProfile,
} from '../types/mail';
import { EmailDetailDrawer } from './EmailDetailDrawer';
import { MailAssistantDrawer } from './MailAssistantDrawer';
import { MarkReadConfirmModal, type ConfirmActionMode } from './MarkReadConfirmModal';
import { NotificationSettingsModal } from './NotificationSettingsModal';
import { PWAInstallButton } from './PWAInstallButton';

type FilterTab = 'all' | TriageCategory;

interface ProviderWorkspaceState {
  scope: ScanScope;
  activeTab: FilterTab;
  searchQuery: string;
  customFocus: string;
  splitFoldersBySource: boolean;
  targetFolderName: string;
  customFolderOverrides: Record<string, string>;
  markAsReadOnMove: boolean;
  isScanning: boolean;
  scanStage: 'fetching' | 'analyzing' | 'idle';
  hasScannedOnce: boolean;
  errorMessage: string | null;
  errorCode: string | null;
  actionSuccessMessage: string | null;
  emails: TriageEmail[];
  executiveBrief: string;
  analyzedAt: string;
  connectedEmail: string;
  selectedIrrelevantIds: string[];
  pendingSummaryIds: string[];
}

function createInitialProviderState(defaultEmail = ''): ProviderWorkspaceState {
  return {
    scope: 'unread',
    activeTab: 'all',
    searchQuery: '',
    customFocus: '',
    splitFoldersBySource: true,
    targetFolderName: 'İlgisiz Postalar',
    customFolderOverrides: {},
    markAsReadOnMove: true,
    isScanning: false,
    scanStage: 'idle',
    hasScannedOnce: false,
    errorMessage: null,
    errorCode: null,
    actionSuccessMessage: null,
    emails: [],
    executiveBrief: '',
    analyzedAt: '',
    connectedEmail: defaultEmail,
    selectedIrrelevantIds: [],
    pendingSummaryIds: [],
  };
}

interface AuthenticatedWorkspaceProps {
  outlookAccount: ConnectedOutlookAccount | null;
  gmailAccount: ConnectedGmailAccount | null;
  activeProvider: MailProvider;
  onSelectProvider: (provider: MailProvider) => void;
  onConnectOutlook: () => void;
  isConnectingOutlook: boolean;
  onConnectGmail: () => void;
  onReconnectGmailConsent: () => void;
  isConnectingGmail: boolean;
  onDisconnectProvider: (provider: MailProvider) => void;
  onAuthExpired: (provider: MailProvider, message?: string) => void;
  authNotice: string | null;
  onDismissAuthNotice: () => void;
}

function formatShortDate(internalDate: number, fallbackDate: string): string {
  if (!internalDate) return fallbackDate || '';
  try {
    const date = new Date(internalDate);
    const now = new Date();
    const sameDay =
      date.getDate() === now.getDate() &&
      date.getMonth() === now.getMonth() &&
      date.getFullYear() === now.getFullYear();

    if (sameDay) {
      return new Intl.DateTimeFormat('tr-TR', {
        hour: '2-digit',
        minute: '2-digit',
      }).format(date);
    }

    return new Intl.DateTimeFormat('tr-TR', {
      day: 'numeric',
      month: 'short',
      hour: '2-digit',
      minute: '2-digit',
    }).format(date);
  } catch {
    return fallbackDate || '';
  }
}

export function AuthenticatedWorkspace({
  outlookAccount,
  gmailAccount,
  activeProvider,
  onSelectProvider,
  onConnectOutlook,
  isConnectingOutlook,
  onConnectGmail,
  onReconnectGmailConsent,
  isConnectingGmail,
  onDisconnectProvider,
  onAuthExpired,
  authNotice,
  onDismissAuthNotice,
}: AuthenticatedWorkspaceProps) {
  const [providerStates, setProviderStates] = useState<
    Record<MailProvider, ProviderWorkspaceState>
  >(() => ({
    outlook: createInitialProviderState(outlookAccount?.userEmail || ''),
    gmail: createInitialProviderState(gmailAccount?.userEmail || ''),
  }));

  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [showFocusEditor, setShowFocusEditor] = useState(false);
  const [assistantOpen, setAssistantOpen] = useState(false);
  const [notifModalOpen, setNotifModalOpen] = useState(false);
  const [selectedDetail, setSelectedDetail] = useState<{
    provider: MailProvider;
    email: TriageEmail;
  } | null>(null);
  const [pendingAction, setPendingAction] = useState<{
    provider: MailProvider;
    action: ConfirmActionMode;
  } | null>(null);
  const [isExecutingAction, setIsExecutingAction] = useState(false);
  const [markingReadIds, setMarkingReadIds] = useState<string[]>([]);

  const [notifSettings, setNotifSettings] = useState<NotificationSettings>(() =>
    loadNotificationSettings()
  );
  const [dismissedCriticalBanner, setDismissedCriticalBanner] = useState(false);
  const [acknowledgedCriticalIds, setAcknowledgedCriticalIds] = useState<string[]>(() =>
    loadAcknowledgedCriticalIds()
  );
  const [aiProfile, setAiProfile] = useState<UserMailProfile | null>(() => {
    const email = gmailAccount?.userEmail || outlookAccount?.userEmail || '';
    return email ? loadLocalAiProfile(email) : null;
  });

  const alertedCriticalIdsRef = useRef<Set<string>>(new Set());
  const acknowledgedCriticalSetRef = useRef<Set<string>>(new Set(acknowledgedCriticalIds));
  const initializedProvidersRef = useRef<{ outlook: boolean; gmail: boolean }>({
    outlook: false,
    gmail: false,
  });

  const acknowledgeCriticalAlerts = useCallback(
    (targetProvider: MailProvider, emailIds: string[]) => {
      if (emailIds.length === 0) return;
      setAcknowledgedCriticalIds((prev) => {
        const nextSet = new Set(prev);
        let changed = false;
        for (const id of emailIds) {
          const key = `${targetProvider}:${id}`;
          if (!nextSet.has(key)) {
            nextSet.add(key);
            changed = true;
          }
        }
        if (!changed) return prev;
        const nextArr = Array.from(nextSet).slice(-300);
        acknowledgedCriticalSetRef.current = new Set(nextArr);
        saveAcknowledgedCriticalIds(nextArr);
        return nextArr;
      });
    },
    []
  );

  const updateNotifSettings = useCallback((next: NotificationSettings) => {
    setNotifSettings(next);
    saveNotificationSettings(next);
  }, []);

  const updateAiProfile = useCallback((profile: UserMailProfile) => {
    setAiProfile(profile);
    saveLocalAiProfile(profile);
  }, []);

  // Load persisted AI learning profile when account connects
  useEffect(() => {
    const hasAuth = Boolean(outlookAccount || gmailAccount?.token);
    if (!hasAuth) return;

    const headers: Record<string, string> = {};
    if (gmailAccount?.token) {
      headers['Authorization'] = `Bearer ${gmailAccount.token}`;
    }

    fetch('/api/ai/profile', {
      credentials: 'include',
      headers,
    })
      .then((res) =>
        res.ok ? parseJsonSafe<{ profile?: UserMailProfile }>(res, 'Profil yüklenemedi.') : null
      )
      .then((data) => {
        if (data?.profile) {
          updateAiProfile(data.profile);
        }
      })
      .catch(() => {
        // Keep local backup if offline
      });
  }, [outlookAccount, gmailAccount?.token, updateAiProfile]);

  const updateProviderState = useCallback(
    (
      targetProvider: MailProvider,
      updater:
        | Partial<ProviderWorkspaceState>
        | ((prev: ProviderWorkspaceState) => ProviderWorkspaceState)
    ) => {
      setProviderStates((prev) => {
        const current = prev[targetProvider];
        const next =
          typeof updater === 'function' ? updater(current) : { ...current, ...updater };
        return {
          ...prev,
          [targetProvider]: next,
        };
      });
    },
    []
  );

  const triggerCriticalMailAlerts = useCallback(
    (targetProvider: MailProvider, triaged: TriageEmail[], isManualTest = false) => {
      const criticalEmails = triaged.filter(
        (e) =>
          e.analysis.isCritical &&
          e.isUnread &&
          !acknowledgedCriticalSetRef.current.has(`${targetProvider}:${e.id}`)
      );
      const newlySeenCritical = criticalEmails.filter(
        (e) => !alertedCriticalIdsRef.current.has(`${targetProvider}:${e.id}`)
      );

      for (const item of criticalEmails) {
        alertedCriticalIdsRef.current.add(`${targetProvider}:${item.id}`);
      }

      if (!isManualTest && newlySeenCritical.length === 0) return;

      if (notifSettings.criticalInAppEnabled && newlySeenCritical.length > 0) {
        setDismissedCriticalBanner(false);
      }

      if (notifSettings.criticalSoundEnabled && (newlySeenCritical.length > 0 || isManualTest)) {
        playCriticalAlertChime();
      }

      if (
        notifSettings.desktopPushEnabled &&
        typeof Notification !== 'undefined' &&
        Notification.permission === 'granted'
      ) {
        const providerLabel = targetProvider === 'outlook' ? 'Outlook' : 'Gmail';
        const top = newlySeenCritical[0] || criticalEmails[0];
        const title = isManualTest
          ? 'Posta Özeti · Çok Önemli Bildirim Testi'
          : `${providerLabel} · ${newlySeenCritical.length} Çok Önemli E-posta`;
        const body = top
          ? `${top.senderName}: ${top.analysis.actionRequired || top.analysis.summary}`
          : 'Çok önemli e-postalar için anlık bildirimler aktif.';

        try {
          new Notification(title, { body });
        } catch {
          // Ignore environments blocking Notification constructor
        }
      }
    },
    [
      notifSettings.criticalInAppEnabled,
      notifSettings.criticalSoundEnabled,
      notifSettings.desktopPushEnabled,
    ]
  );

  const runScanForProvider = useCallback(
    async (
      targetProvider: MailProvider,
      targetScope: ScanScope,
      focusNote: string,
      options?: { silent?: boolean }
    ) => {
      if (targetProvider === 'gmail' && gmailAccount?.needsReconnect) {
        if (!options?.silent) {
          onConnectGmail();
        }
        return;
      }

      const accountReady =
        targetProvider === 'outlook' ? Boolean(outlookAccount) : Boolean(gmailAccount?.token);
      if (!accountReady) return;

      const providerLabel = targetProvider === 'outlook' ? 'Outlook' : 'Gmail';
      const silent = Boolean(options?.silent);

      if (!silent) {
        updateProviderState(targetProvider, {
          isScanning: true,
          scanStage: 'fetching',
          errorMessage: null,
          errorCode: null,
          actionSuccessMessage: null,
        });
      }

      try {
        const fetchUrl =
          targetProvider === 'outlook'
            ? `/api/outlook/emails?scope=${encodeURIComponent(targetScope)}&maxResults=12`
            : `/api/emails?scope=${encodeURIComponent(targetScope)}&maxResults=12`;

        const fetchRes = await fetch(fetchUrl, {
          credentials: 'include',
          headers:
            targetProvider === 'gmail' && gmailAccount?.token
              ? { Authorization: `Bearer ${gmailAccount.token}` }
              : undefined,
        });

        if (fetchRes.status === 401) {
          onAuthExpired(
            targetProvider,
            `${providerLabel} oturumunuzun süresi doldu. Lütfen tekrar bağlanın.`
          );
          return;
        }

        const fetchData = await parseJsonSafe<{
          emails?: EmailMessage[];
          userEmail?: string;
          error?: string;
          errorCode?: string;
        }>(fetchRes, `${providerLabel} iletileri alınamadı.`);

        if (!fetchRes.ok) {
          const err = new Error(fetchData.error || 'E-postalar alınamadı.') as Error & {
            errorCode?: string;
          };
          err.errorCode = fetchData.errorCode;
          throw err;
        }

        const rawEmails = fetchData.emails || [];
        const connectedEmail =
          fetchData.userEmail ||
          (targetProvider === 'outlook' ? outlookAccount?.userEmail : gmailAccount?.userEmail) ||
          '';

        if (rawEmails.length === 0) {
          updateProviderState(targetProvider, (prev) => ({
            ...prev,
            isScanning: false,
            scanStage: 'idle',
            hasScannedOnce: true,
            connectedEmail: connectedEmail || prev.connectedEmail,
            emails: [],
            executiveBrief:
              targetScope === 'unread'
                ? `${providerLabel} gelen kutunuzda okunmamış e-posta bulunmuyor.`
                : `${providerLabel} gelen kutunuzda incelenecek e-posta bulunamadı.`,
            analyzedAt: new Date().toISOString(),
            selectedIrrelevantIds: [],
          }));
          return;
        }

        const signature = computeProfileSignature(focusNote, aiProfile);
        const { cachedById, uncachedEmails } = getCachedAnalyses(
          targetProvider,
          connectedEmail,
          rawEmails,
          signature
        );

        const finalResultsMap = new Map<string, AnalyzedEmailResult>(cachedById);
        let executiveBrief = '';
        let analyzedAt = new Date().toISOString();

        const buildCombinedView = (pendingSet: Set<string>, briefOverride?: string) => {
          const allOrderedResults = rawEmails.map(
            (email, idx): AnalyzedEmailResult =>
              finalResultsMap.get(email.id) || {
                id: email.id,
                category: 'important',
                isCritical: false,
                summary: email.snippet || email.subject,
                actionRequired: '',
                deadline: '',
                reason: '',
                priorityRank: 50 + idx,
              }
          );
          const computedBrief =
            briefOverride || buildLocalExecutiveBrief(targetProvider, allOrderedResults);
          const resultById = new Map(allOrderedResults.map((r) => [r.id, r]));
          const combined: TriageEmail[] = rawEmails
            .map((email) => ({
              ...email,
              analysis: resultById.get(email.id)!,
            }))
            .sort((a, b) => {
              const aPending = pendingSet.has(a.id) ? 1 : 0;
              const bPending = pendingSet.has(b.id) ? 1 : 0;
              if (aPending !== bPending) return aPending - bPending;
              return a.analysis.priorityRank - b.analysis.priorityRank;
            });
          const irrelevantCandidates = combined
            .filter((e) => e.analysis.category === 'irrelevant')
            .map((e) => e.id);
          return { combined, computedBrief, irrelevantCandidates };
        };

        const pendingSet = new Set(uncachedEmails.map((e) => e.id));

        if (uncachedEmails.length > 0) {
          // Immediately render fetched emails & cached summaries so user sees content in ~0.5s
          if (!silent) {
            const initialView = buildCombinedView(pendingSet);
            updateProviderState(targetProvider, (prev) => ({
              ...prev,
              isScanning: true,
              scanStage: 'analyzing',
              hasScannedOnce: true,
              connectedEmail: connectedEmail || prev.connectedEmail,
              emails: initialView.combined,
              executiveBrief: initialView.computedBrief,
              analyzedAt,
              selectedIrrelevantIds: initialView.irrelevantCandidates,
              pendingSummaryIds: Array.from(pendingSet),
            }));
          }

          const analyzeHeaders: Record<string, string> = {
            'Content-Type': 'application/json',
          };
          if (targetProvider === 'gmail' && gmailAccount?.token) {
            analyzeHeaders['Authorization'] = `Bearer ${gmailAccount.token}`;
          }

          // Send compact payloads so request upload is <5KB
          const compactUncached = uncachedEmails.map((email) => ({
            ...email,
            bodyText: (email.bodyText || email.snippet || '').slice(0, 300),
          }));

          const analyzeRes = await fetch('/api/emails/analyze-stream', {
            method: 'POST',
            credentials: 'include',
            headers: analyzeHeaders,
            body: JSON.stringify({
              emails: compactUncached,
              customFocus: focusNote,
            }),
          });

          if (analyzeRes.status === 401) {
            onAuthExpired(
              targetProvider,
              `${providerLabel} oturumunuzun süresi doldu. Lütfen tekrar bağlanın.`
            );
            return;
          }

          if (!analyzeRes.ok) {
            const errData = await parseJsonSafe<{ error?: string; errorCode?: string }>(
              analyzeRes,
              'E-postalar özetlenemedi.'
            );
            const err = new Error(errData.error || 'E-postalar analiz edilemedi.') as Error & {
              errorCode?: string;
            };
            err.errorCode = errData.errorCode;
            throw err;
          }

          const contentType = (analyzeRes.headers.get('content-type') || '').toLowerCase();
          if (contentType.includes('ndjson') && analyzeRes.body) {
            const reader = analyzeRes.body.getReader();
            const decoder = new TextDecoder();
            let buffer = '';

            const applyStreamLine = (line: string) => {
              const trimmed = line.trim();
              if (!trimmed) return;
              if (trimmed.startsWith('<')) {
                throw new Error('Sunucudan geçici bir HTML yanıtı alındı. Lütfen tekrar deneyin.');
              }
              const event = JSON.parse(trimmed) as
                | { type: 'batch'; results?: AnalyzedEmailResult[] }
                | { type: 'done'; executiveBrief?: string; analyzedAt?: string }
                | { type: 'error'; error?: string };

              if (event.type === 'error') {
                throw new Error(event.error || 'E-postalar özetlenemedi.');
              }

              if (event.type === 'batch' && Array.isArray(event.results) && event.results.length > 0) {
                saveCachedAnalyses(targetProvider, connectedEmail, event.results, signature);
                for (const r of event.results) {
                  finalResultsMap.set(r.id, r);
                  pendingSet.delete(r.id);
                }
                if (!silent) {
                  const partialView = buildCombinedView(pendingSet);
                  updateProviderState(targetProvider, (prev) => ({
                    ...prev,
                    emails: partialView.combined,
                    executiveBrief: partialView.computedBrief,
                    selectedIrrelevantIds: partialView.irrelevantCandidates,
                    pendingSummaryIds: Array.from(pendingSet),
                  }));
                }
              } else if (event.type === 'done') {
                if (event.executiveBrief) executiveBrief = event.executiveBrief;
                if (event.analyzedAt) analyzedAt = event.analyzedAt;
                pendingSet.clear();
              }
            };

            while (true) {
              const { value, done } = await reader.read();
              if (done) break;
              buffer += decoder.decode(value, { stream: true });
              let newlineIndex = buffer.indexOf('\n');
              while (newlineIndex !== -1) {
                const line = buffer.slice(0, newlineIndex);
                buffer = buffer.slice(newlineIndex + 1);
                applyStreamLine(line);
                newlineIndex = buffer.indexOf('\n');
              }
            }
            if (buffer.trim()) {
              applyStreamLine(buffer);
            }
          } else {
            // Fallback for non-streaming response
            const analyzeData = await parseJsonSafe<
              AnalysisResponse & {
                error?: string;
                errorCode?: string;
              }
            >(analyzeRes, 'E-postalar özetlenemedi.');

            saveCachedAnalyses(targetProvider, connectedEmail, analyzeData.results, signature);
            for (const r of analyzeData.results) {
              finalResultsMap.set(r.id, r);
              pendingSet.delete(r.id);
            }
            analyzedAt = analyzeData.analyzedAt || analyzedAt;
            executiveBrief = analyzeData.executiveBrief || '';
          }
        }

        pendingSet.clear();
        const finalView = buildCombinedView(
          pendingSet,
          cachedById.size > 0 ? undefined : executiveBrief || undefined
        );

        updateProviderState(targetProvider, (prev) => ({
          ...prev,
          isScanning: false,
          scanStage: 'idle',
          hasScannedOnce: true,
          connectedEmail: connectedEmail || prev.connectedEmail,
          emails: finalView.combined,
          executiveBrief: finalView.computedBrief,
          analyzedAt,
          selectedIrrelevantIds: finalView.irrelevantCandidates,
          pendingSummaryIds: [],
        }));

        triggerCriticalMailAlerts(targetProvider, finalView.combined);
      } catch (err: unknown) {
        if (silent) return;
        const message =
          err instanceof Error
            ? err.message
            : 'E-postalar incelenirken beklenmeyen bir hata oluştu.';
        const errorCode =
          typeof err === 'object' && err !== null && 'errorCode' in err
            ? String((err as { errorCode?: unknown }).errorCode || '') || null
            : null;
        updateProviderState(targetProvider, {
          isScanning: false,
          scanStage: 'idle',
          hasScannedOnce: true,
          pendingSummaryIds: [],
          errorMessage: message,
          errorCode,
        });
      }
    },
    [
      aiProfile,
      gmailAccount,
      onAuthExpired,
      onConnectGmail,
      outlookAccount,
      triggerCriticalMailAlerts,
      updateProviderState,
    ]
  );

  // Auto-scan Outlook when it connects or disconnects
  useEffect(() => {
    if (outlookAccount) {
      updateProviderState('outlook', (prev) => ({
        ...prev,
        connectedEmail: outlookAccount.userEmail || prev.connectedEmail,
      }));
      if (!initializedProvidersRef.current.outlook) {
        initializedProvidersRef.current.outlook = true;
        void runScanForProvider('outlook', providerStates.outlook.scope, '');
      }
    } else {
      initializedProvidersRef.current.outlook = false;
      setProviderStates((prev) => ({
        ...prev,
        outlook: createInitialProviderState(''),
      }));
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [outlookAccount]);

  // Auto-scan Gmail when it connects, preserve state when token needs 1-click refresh, or clear on logout
  useEffect(() => {
    if (gmailAccount?.token) {
      updateProviderState('gmail', (prev) => ({
        ...prev,
        connectedEmail: gmailAccount.userEmail || prev.connectedEmail,
      }));
      if (!initializedProvidersRef.current.gmail) {
        initializedProvidersRef.current.gmail = true;
        void runScanForProvider('gmail', providerStates.gmail.scope, '');
      }
    } else if (gmailAccount?.needsReconnect) {
      initializedProvidersRef.current.gmail = false;
      updateProviderState('gmail', (prev) => ({
        ...prev,
        isScanning: false,
        scanStage: 'idle',
        connectedEmail: gmailAccount.userEmail || prev.connectedEmail,
      }));
    } else {
      initializedProvidersRef.current.gmail = false;
      setProviderStates((prev) => ({
        ...prev,
        gmail: createInitialProviderState(''),
      }));
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [gmailAccount?.token, gmailAccount?.needsReconnect]);

  // Periodic background check for new critical emails when autoCheckEnabled is ON
  useEffect(() => {
    if (!notifSettings.autoCheckEnabled) return;
    const timer = window.setInterval(() => {
      if (outlookAccount && !providerStates.outlook.isScanning) {
        void runScanForProvider(
          'outlook',
          providerStates.outlook.scope,
          providerStates.outlook.customFocus,
          { silent: true }
        );
      }
      if (gmailAccount?.token && !providerStates.gmail.isScanning) {
        void runScanForProvider(
          'gmail',
          providerStates.gmail.scope,
          providerStates.gmail.customFocus,
          { silent: true }
        );
      }
    }, 3 * 60 * 1000);
    return () => window.clearInterval(timer);
  }, [
    notifSettings.autoCheckEnabled,
    outlookAccount,
    gmailAccount?.token,
    providerStates.outlook.isScanning,
    providerStates.outlook.scope,
    providerStates.outlook.customFocus,
    providerStates.gmail.isScanning,
    providerStates.gmail.scope,
    providerStates.gmail.customFocus,
    runScanForProvider,
  ]);

  const currentState = providerStates[activeProvider];
  const currentAccount =
    activeProvider === 'outlook'
      ? outlookAccount
      : gmailAccount
        ? { userEmail: gmailAccount.userEmail, displayName: gmailAccount.displayName }
        : null;
  const providerName = activeProvider === 'outlook' ? 'Outlook' : 'Gmail';

  const isCcOnlyForUser = (email: TriageEmail): boolean => {
    const userEmail = (currentAccount?.userEmail || '').trim().toLowerCase();
    if (!userEmail) return false;
    const inTo = (email.to || '').toLowerCase().includes(userEmail);
    const inCc = (email.cc || '').toLowerCase().includes(userEmail);
    return !inTo && inCc;
  };

  const permissionState: NotificationPermission | 'unsupported' =
    typeof Notification === 'undefined' ? 'unsupported' : Notification.permission;

  const handleToggleDesktopPush = async () => {
    if (typeof Notification === 'undefined') {
      updateProviderState(activeProvider, {
        errorMessage: 'Tarayıcınız cihaz bildirimlerini desteklemiyor.',
      });
      return;
    }

    if (notifSettings.desktopPushEnabled) {
      updateNotifSettings({ ...notifSettings, desktopPushEnabled: false });
      return;
    }

    if (Notification.permission === 'granted') {
      updateNotifSettings({ ...notifSettings, desktopPushEnabled: true });
      return;
    }

    if (Notification.permission === 'denied') {
      updateProviderState(activeProvider, {
        errorMessage:
          'Tarayıcı bildirim izni engellenmiş. Adres çubuğundaki kilit/site ayarlarından izin verebilirsiniz.',
      });
      return;
    }

    const permission = await Notification.requestPermission();
    if (permission === 'granted') {
      updateNotifSettings({ ...notifSettings, desktopPushEnabled: true });
    }
  };

  const handleQuickToggleCriticalNotifications = () => {
    const nextEnabled = !notifSettings.criticalInAppEnabled;
    updateNotifSettings({
      ...notifSettings,
      criticalInAppEnabled: nextEnabled,
      criticalSoundEnabled: nextEnabled ? notifSettings.criticalSoundEnabled : false,
    });
    if (nextEnabled) {
      setDismissedCriticalBanner(false);
    }
  };

  const handleTeachImportant = async (email: TriageEmail) => {
    try {
      const headers: Record<string, string> = { 'Content-Type': 'application/json' };
      if (gmailAccount?.token) {
        headers['Authorization'] = `Bearer ${gmailAccount.token}`;
      }
      const res = await fetch('/api/ai/learn', {
        method: 'POST',
        credentials: 'include',
        headers,
        body: JSON.stringify({
          type: 'mark_vip',
          senderName: email.senderName,
          senderEmail: email.senderEmail,
          subject: email.subject,
        }),
      });
      const data = await parseJsonSafe<{ profile?: UserMailProfile; error?: string }>(
        res,
        'Tercih kaydedilemedi.'
      );
      if (!res.ok) {
        throw new Error(data.error || 'Tercih kaydedilemedi.');
      }
      if (data.profile) {
        updateAiProfile(data.profile);
      }

      // Immediately promote this email and emails from the same sender to critical
      const senderKey = (email.senderEmail || email.senderName).toLowerCase();
      updateProviderState(activeProvider, (prev) => ({
        ...prev,
        emails: prev.emails.map((item) => {
          const itemKey = `${item.senderEmail} ${item.senderName}`.toLowerCase();
          if (item.id === email.id || (senderKey && itemKey.includes(senderKey))) {
            return {
              ...item,
              analysis: {
                ...item.analysis,
                isCritical: true,
                category:
                  item.analysis.category === 'irrelevant' ? 'important' : item.analysis.category,
              },
            };
          }
          return item;
        }),
        actionSuccessMessage: `"${email.senderName}" önemli gönderen olarak öğrenildi. Bundan sonraki özetlerde öne çıkarılacak.`,
      }));
    } catch (err: unknown) {
      updateProviderState(activeProvider, {
        errorMessage: err instanceof Error ? err.message : 'Gönderen tercihi kaydedilemedi.',
      });
    }
  };

  const executeMailAction = async (
    targetProvider: MailProvider,
    action: ConfirmActionMode
  ) => {
    if (action.emails.length === 0) return;

    const targetIds = action.emails.map((e) => e.id);
    const label = targetProvider === 'outlook' ? 'Outlook' : 'Gmail';

    if (action.type === 'mark_read') {
      setMarkingReadIds((prev) => Array.from(new Set([...prev, ...targetIds])));
    } else {
      setIsExecutingAction(true);
    }
    updateProviderState(targetProvider, { errorMessage: null });

    try {
      const headers: Record<string, string> = {
        'Content-Type': 'application/json',
      };
      if (targetProvider === 'gmail' && gmailAccount?.token) {
        headers['Authorization'] = `Bearer ${gmailAccount.token}`;
      }

      if (action.type === 'move_to_folder') {
        const endpoint =
          targetProvider === 'outlook'
            ? '/api/outlook/move-to-folder'
            : '/api/emails/move-to-folder';

        const isSplit = Boolean(action.splitBySource && action.emailFolderMap);
        const requestBody = isSplit
          ? {
              items: action.emails.map((email) => ({
                messageId: email.id,
                folderName: action.emailFolderMap?.[email.id] || action.folderName,
              })),
              folderName: action.folderName,
              markAsRead: action.markAsRead,
            }
          : {
              messageIds: targetIds,
              folderName: action.folderName,
              markAsRead: action.markAsRead,
            };

        const res = await fetch(endpoint, {
          method: 'POST',
          credentials: 'include',
          headers,
          body: JSON.stringify(requestBody),
        });

        if (res.status === 401) {
          setPendingAction(null);
          onAuthExpired(targetProvider, `${label} oturumunuzun süresi doldu. Lütfen tekrar bağlanın.`);
          return;
        }

        const data = await parseJsonSafe<{
          success?: boolean;
          movedIds?: string[];
          movedItems?: Array<{ id: string; folderName: string }>;
          createdFolders?: string[];
          folderName?: string;
          folderCreated?: boolean;
          error?: string;
        }>(res, 'E-postalar klasöre taşınamadı.');

        if (!res.ok) {
          throw new Error(data.error || 'E-postalar klasöre taşınamadı.');
        }

        const movedFolderById = new Map<string, string>();
        if (Array.isArray(data.movedItems) && data.movedItems.length > 0) {
          for (const item of data.movedItems) {
            movedFolderById.set(item.id, item.folderName);
          }
        } else {
          const fallbackFolder = data.folderName || action.folderName;
          for (const id of data.movedIds || targetIds) {
            movedFolderById.set(id, action.emailFolderMap?.[id] || fallbackFolder);
          }
        }

        const movedSet = new Set(movedFolderById.keys());
        const distinctTargetFolders = Array.from(new Set(movedFolderById.values()));
        const createdCount = Array.isArray(data.createdFolders) ? data.createdFolders.length : data.folderCreated ? 1 : 0;
        const createdNote = createdCount > 0 ? ` (${createdCount} yeni klasör oluşturuldu)` : '';

        const successSummary =
          distinctTargetFolders.length > 1
            ? `${movedSet.size} e-posta ${distinctTargetFolders.length} ayrı klasöre taşındı (${distinctTargetFolders.join(', ')})${createdNote}.`
            : `${movedSet.size} e-posta "${distinctTargetFolders[0] || action.folderName}" klasörüne taşındı${createdNote}.`;

        updateProviderState(targetProvider, (prev) => ({
          ...prev,
          emails: prev.emails.map((email) =>
            movedSet.has(email.id)
              ? {
                  ...email,
                  movedToFolder: movedFolderById.get(email.id) || action.folderName,
                  isUnread: action.markAsRead ? false : email.isUnread,
                }
              : email
          ),
          selectedIrrelevantIds: prev.selectedIrrelevantIds.filter((id) => !movedSet.has(id)),
          actionSuccessMessage: successSummary,
        }));

        setSelectedDetail((prev) =>
          prev && prev.provider === targetProvider && movedSet.has(prev.email.id) ? null : prev
        );

        setPendingAction(null);
      } else {
        const endpoint =
          targetProvider === 'outlook' ? '/api/outlook/mark-read' : '/api/emails/mark-read';

        const res = await fetch(endpoint, {
          method: 'POST',
          credentials: 'include',
          headers,
          body: JSON.stringify({ messageIds: targetIds }),
        });

        if (res.status === 401) {
          setPendingAction(null);
          onAuthExpired(targetProvider, `${label} oturumunuzun süresi doldu. Lütfen tekrar bağlanın.`);
          return;
        }

        const data = await parseJsonSafe<{
          success?: boolean;
          markedIds?: string[];
          error?: string;
        }>(res, 'Okundu işaretleme başarısız oldu.');
        if (!res.ok) {
          throw new Error(data.error || 'Okundu işaretleme başarısız oldu.');
        }

        const markedSet = new Set(data.markedIds || targetIds);
        updateProviderState(targetProvider, (prev) => ({
          ...prev,
          emails: prev.emails.map((email) =>
            markedSet.has(email.id)
              ? {
                  ...email,
                  isUnread: false,
                  labelIds: email.labelIds.filter((lbl) => lbl !== 'UNREAD'),
                }
              : email
          ),
          actionSuccessMessage: `${markedSet.size} e-posta ${label} üzerinde okundu olarak işaretlendi.`,
        }));

        acknowledgeCriticalAlerts(targetProvider, Array.from(markedSet));

        setSelectedDetail((prev) =>
          prev && prev.provider === targetProvider && markedSet.has(prev.email.id) ? null : prev
        );

        setPendingAction(null);
      }
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'İşlem sırasında hata oluştu.';
      updateProviderState(targetProvider, { errorMessage: message });
    } finally {
      if (action.type === 'mark_read') {
        const targetSet = new Set(targetIds);
        setMarkingReadIds((prev) => prev.filter((id) => !targetSet.has(id)));
      } else {
        setIsExecutingAction(false);
      }
    }
  };

  const handleConfirmPendingAction = async () => {
    if (!pendingAction || pendingAction.action.emails.length === 0) return;
    await executeMailAction(pendingAction.provider, pendingAction.action);
  };

  const filteredEmails = useMemo(() => {
    const q = currentState.searchQuery.trim().toLowerCase();
    return currentState.emails.filter((email) => {
      if (!q) return true;
      return (
        email.subject.toLowerCase().includes(q) ||
        email.senderName.toLowerCase().includes(q) ||
        email.senderEmail.toLowerCase().includes(q) ||
        email.analysis.summary.toLowerCase().includes(q) ||
        email.analysis.actionRequired.toLowerCase().includes(q)
      );
    });
  }, [currentState.emails, currentState.searchQuery]);

  const directActionEmails = useMemo(
    () => filteredEmails.filter((e) => e.analysis.category === 'direct_action'),
    [filteredEmails]
  );
  const importantEmails = useMemo(
    () => filteredEmails.filter((e) => e.analysis.category === 'important'),
    [filteredEmails]
  );
  const irrelevantEmails = useMemo(
    () => filteredEmails.filter((e) => e.analysis.category === 'irrelevant'),
    [filteredEmails]
  );

  const totalDirectCount = currentState.emails.filter(
    (e) => e.analysis.category === 'direct_action'
  ).length;
  const totalImportantCount = currentState.emails.filter(
    (e) => e.analysis.category === 'important'
  ).length;
  const totalIrrelevantCount = currentState.emails.filter(
    (e) => e.analysis.category === 'irrelevant'
  ).length;

  const selectedSet = useMemo(
    () => new Set(currentState.selectedIrrelevantIds),
    [currentState.selectedIrrelevantIds]
  );
  const movableIrrelevantEmails = irrelevantEmails.filter((e) => !e.movedToFolder);
  const selectedMovableIrrelevantEmails = movableIrrelevantEmails.filter((e) =>
    selectedSet.has(e.id)
  );

  const getEffectiveSourceFolder = (email: TriageEmail): string => {
    const override = currentState.customFolderOverrides[email.id];
    if (override !== undefined) {
      return sanitizeFolderName(override) || resolveSourceFolderName(email);
    }
    return resolveSourceFolderName(email);
  };

  const selectedFolderMap: Record<string, string> = {};
  const selectedDistinctFolderNames: string[] = [];
  const seenFolderLower = new Set<string>();
  for (const email of selectedMovableIrrelevantEmails) {
    const targetFolder = currentState.splitFoldersBySource
      ? getEffectiveSourceFolder(email)
      : sanitizeFolderName(currentState.targetFolderName) || 'İlgisiz Postalar';
    selectedFolderMap[email.id] = targetFolder;
    const lower = targetFolder.toLowerCase();
    if (!seenFolderLower.has(lower)) {
      seenFolderLower.add(lower);
      selectedDistinctFolderNames.push(targetFolder);
    }
  }

  const toggleIrrelevantSelection = (id: string) => {
    updateProviderState(activeProvider, (prev) => {
      const exists = prev.selectedIrrelevantIds.includes(id);
      return {
        ...prev,
        selectedIrrelevantIds: exists
          ? prev.selectedIrrelevantIds.filter((item) => item !== id)
          : [...prev.selectedIrrelevantIds, id],
      };
    });
  };

  const toggleAllMovableIrrelevant = () => {
    updateProviderState(activeProvider, (prev) => ({
      ...prev,
      selectedIrrelevantIds:
        selectedMovableIrrelevantEmails.length === movableIrrelevantEmails.length
          ? []
          : movableIrrelevantEmails.map((e) => e.id),
    }));
  };

  const handleJumpToCategory = useCallback(
    (tab: FilterTab) => {
      updateProviderState(activeProvider, { activeTab: tab, searchQuery: '' });
      window.requestAnimationFrame(() => {
        window.requestAnimationFrame(() => {
          const targetId =
            tab === 'direct_action'
              ? 'section-direct-heading'
              : tab === 'important'
                ? 'section-important-heading'
                : tab === 'irrelevant'
                  ? 'section-irrelevant-heading'
                  : 'section-list-start';
          const el = document.getElementById(targetId);
          if (el) {
            el.scrollIntoView({ behavior: 'smooth', block: 'start' });
          }
        });
      });
    },
    [activeProvider, updateProviderState]
  );

  const breadcrumbTitle: Record<FilterTab, string> = {
    all: 'Yönetici Özeti',
    direct_action: 'Sizden İstenenler',
    important: 'Bilmeniz Gerekenler',
    irrelevant: 'Klasöre Taşınacaklar',
  };

  const outlookDirectCount = providerStates.outlook.emails.filter(
    (e) => e.analysis.category === 'direct_action'
  ).length;
  const gmailDirectCount = providerStates.gmail.emails.filter(
    (e) => e.analysis.category === 'direct_action'
  ).length;
  const acknowledgedSet = useMemo(
    () => new Set(acknowledgedCriticalIds),
    [acknowledgedCriticalIds]
  );

  const criticalEmails = useMemo(
    () =>
      currentState.emails.filter(
        (e) =>
          e.analysis.isCritical &&
          e.isUnread &&
          !acknowledgedSet.has(`${activeProvider}:${e.id}`)
      ),
    [currentState.emails, acknowledgedSet, activeProvider]
  );

  const isSenderVip = useCallback(
    (email: TriageEmail) => {
      if (!aiProfile || aiProfile.vipSenders.length === 0) return false;
      const blob = `${email.senderName} ${email.senderEmail}`.toLowerCase();
      return aiProfile.vipSenders.some((v) => blob.includes(v.trim().toLowerCase()));
    },
    [aiProfile]
  );

  const renderSidebarContent = () => (
    <div className="flex h-full flex-col justify-between text-[#EDF7EC]">
      <div className="space-y-6">
        {/* Corporate Emblem + Wordmark */}
        <div className="px-1 pt-1 flex items-center gap-2.5">
          <svg
            width="28"
            height="28"
            viewBox="0 0 36 36"
            fill="none"
            xmlns="http://www.w3.org/2000/svg"
            aria-hidden="true"
            className="shrink-0"
          >
            <rect width="36" height="36" rx="9" fill="#296D20" stroke="#3E8729" strokeWidth="1.5" />
            <path
              d="M11 24C11 16.5 16.2 11.5 24.5 11C24.5 19.2 19.5 24 11 24Z"
              fill="#009640"
            />
            <circle cx="23.5" cy="22.5" r="4" fill="#FCB900" />
          </svg>
          <span className="font-display text-xl font-bold tracking-tight text-white whitespace-nowrap">
            Posta Özeti
          </span>
        </div>

        {/* Separate Mail Accounts (Outlook vs Gmail) */}
        <div className="space-y-2">
          <p className="px-2 text-[11px] font-semibold text-[#CFE2CC]">Hesaplar</p>

          {/* Outlook Area */}
          {outlookAccount ? (
            <button
              type="button"
              onClick={() => {
                onSelectProvider('outlook');
                setMobileMenuOpen(false);
              }}
              className={`w-full text-left rounded-xl px-3 py-2.5 transition-colors cursor-pointer ${
                activeProvider === 'outlook'
                  ? 'bg-[#276521] border border-[#FCB900]/80'
                  : 'bg-[#184614] border border-transparent hover:bg-[#235B1D]'
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-bold text-[#FCB900]">Outlook Alanı</span>
                <span className="font-mono text-[11px] text-[#E8F5E5] tabular-nums">
                  {providerStates.outlook.isScanning
                    ? '...'
                    : `${providerStates.outlook.emails.length}`}
                </span>
              </div>
              <p className="text-xs text-white/95 truncate mt-0.5">
                {outlookAccount.userEmail || outlookAccount.displayName}
              </p>
              {outlookDirectCount > 0 && (
                <p className="text-[11px] font-medium text-[#FFE082] mt-1 tabular-nums">
                  {outlookDirectCount} doğrudan görev
                </p>
              )}
            </button>
          ) : (
            <button
              type="button"
              onClick={() => {
                setMobileMenuOpen(false);
                onConnectOutlook();
              }}
              disabled={isConnectingOutlook}
              className="w-full flex items-center justify-between gap-2 rounded-xl px-3 py-2.5 text-xs font-medium text-[#E8F5E5] border border-[#2C6E25] hover:bg-[#235B1D] transition-colors cursor-pointer disabled:opacity-60"
            >
              <span>{isConnectingOutlook ? 'Outlook Bağlanıyor...' : 'Outlook Bağla'}</span>
              <Plus className="w-3.5 h-3.5 text-[#FCB900] shrink-0" />
            </button>
          )}

          {/* Gmail Area */}
          {gmailAccount ? (
            <button
              type="button"
              onClick={() => {
                onSelectProvider('gmail');
                setMobileMenuOpen(false);
              }}
              className={`w-full text-left rounded-xl px-3 py-2.5 transition-colors cursor-pointer ${
                activeProvider === 'gmail'
                  ? 'bg-[#276521] border border-[#FCB900]/80'
                  : 'bg-[#184614] border border-transparent hover:bg-[#235B1D]'
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-bold text-[#FCB900]">Gmail Alanı</span>
                <span className="font-mono text-[11px] text-[#E8F5E5] tabular-nums">
                  {gmailAccount.needsReconnect
                    ? 'Yenile'
                    : providerStates.gmail.isScanning
                      ? '...'
                      : `${providerStates.gmail.emails.length}`}
                </span>
              </div>
              <p className="text-xs text-white/95 truncate mt-0.5">
                {gmailAccount.userEmail || gmailAccount.displayName}
              </p>
              {gmailDirectCount > 0 && (
                <p className="text-[11px] font-medium text-[#FFE082] mt-1 tabular-nums">
                  {gmailDirectCount} doğrudan görev
                </p>
              )}
            </button>
          ) : (
            <button
              type="button"
              onClick={() => {
                setMobileMenuOpen(false);
                onConnectGmail();
              }}
              disabled={isConnectingGmail}
              className="w-full flex items-center justify-between gap-2 rounded-xl px-3 py-2.5 text-xs font-medium text-[#E8F5E5] border border-[#2C6E25] hover:bg-[#235B1D] transition-colors cursor-pointer disabled:opacity-60"
            >
              <span>{isConnectingGmail ? 'Gmail Bağlanıyor...' : 'Gmail Bağla'}</span>
              <Plus className="w-3.5 h-3.5 text-[#FCB900] shrink-0" />
            </button>
          )}
        </div>

        {/* Category Views */}
        <nav aria-label="Kategori Filtreleri" className="space-y-1 border-t border-[#2C6E25] pt-4">
          <button
            type="button"
            onClick={() => {
              updateProviderState(activeProvider, { activeTab: 'all' });
              setMobileMenuOpen(false);
            }}
            className={`w-full flex items-center justify-between px-3 py-2.5 text-sm rounded-xl transition-colors cursor-pointer ${
              currentState.activeTab === 'all'
                ? 'bg-[#FCB900] text-[#183B14] font-bold'
                : 'text-[#EDF7EC] hover:bg-[#266320] font-medium'
            }`}
          >
            <span className="flex items-center gap-2.5 truncate">
              <Inbox className="w-4 h-4 shrink-0" />
              <span className="truncate">Tümü</span>
            </span>
            <span className="font-mono text-xs tabular-nums">{currentState.emails.length}</span>
          </button>

          <button
            type="button"
            onClick={() => {
              updateProviderState(activeProvider, { activeTab: 'direct_action' });
              setMobileMenuOpen(false);
            }}
            className={`w-full flex items-center justify-between px-3 py-2.5 text-sm rounded-xl transition-colors cursor-pointer ${
              currentState.activeTab === 'direct_action'
                ? 'bg-[#FCB900] text-[#183B14] font-bold'
                : 'text-[#EDF7EC] hover:bg-[#266320] font-medium'
            }`}
          >
            <span className="flex items-center gap-2.5 truncate">
              <AlertCircle
                className={`w-4 h-4 shrink-0 ${
                  currentState.activeTab === 'direct_action' ? 'text-[#183B14]' : 'text-[#FCB900]'
                }`}
              />
              <span className="truncate">Sizden İstenen</span>
            </span>
            <span className="font-mono text-xs tabular-nums">{totalDirectCount}</span>
          </button>

          <button
            type="button"
            onClick={() => {
              updateProviderState(activeProvider, { activeTab: 'important' });
              setMobileMenuOpen(false);
            }}
            className={`w-full flex items-center justify-between px-3 py-2.5 text-sm rounded-xl transition-colors cursor-pointer ${
              currentState.activeTab === 'important'
                ? 'bg-[#FCB900] text-[#183B14] font-bold'
                : 'text-[#EDF7EC] hover:bg-[#266320] font-medium'
            }`}
          >
            <span className="flex items-center gap-2.5 truncate">
              <ListChecks className="w-4 h-4 shrink-0" />
              <span className="truncate">Bilmeniz Gereken</span>
            </span>
            <span className="font-mono text-xs tabular-nums">{totalImportantCount}</span>
          </button>

          <button
            type="button"
            onClick={() => {
              updateProviderState(activeProvider, { activeTab: 'irrelevant' });
              setMobileMenuOpen(false);
            }}
            className={`w-full flex items-center justify-between px-3 py-2.5 text-sm rounded-xl transition-colors cursor-pointer ${
              currentState.activeTab === 'irrelevant'
                ? 'bg-[#FCB900] text-[#183B14] font-bold'
                : 'text-[#EDF7EC] hover:bg-[#266320] font-medium'
            }`}
          >
            <span className="flex items-center gap-2.5 truncate">
              <FolderInput className="w-4 h-4 shrink-0" />
              <span className="truncate">Klasöre Taşınacak</span>
            </span>
            <span className="font-mono text-xs tabular-nums">{totalIrrelevantCount}</span>
          </button>
        </nav>

        {/* Simple Scope Control */}
        <div className="border-t border-[#2C6E25] pt-4 space-y-3">
          <div className="grid grid-cols-2 gap-1 p-1 bg-[#143B10] rounded-xl">
            <button
              type="button"
              onClick={() => {
                updateProviderState(activeProvider, { scope: 'unread' });
                void runScanForProvider(activeProvider, 'unread', currentState.customFocus);
              }}
              disabled={currentState.isScanning}
              className={`px-2.5 py-1.5 text-xs font-medium rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                currentState.scope === 'unread'
                  ? 'bg-[#276521] text-[#FCB900] font-bold'
                  : 'text-[#CFE2CC] hover:text-white'
              }`}
            >
              Okunmamış
            </button>
            <button
              type="button"
              onClick={() => {
                updateProviderState(activeProvider, { scope: 'recent' });
                void runScanForProvider(activeProvider, 'recent', currentState.customFocus);
              }}
              disabled={currentState.isScanning}
              className={`px-2.5 py-1.5 text-xs font-medium rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                currentState.scope === 'recent'
                  ? 'bg-[#276521] text-[#FCB900] font-bold'
                  : 'text-[#CFE2CC] hover:text-white'
              }`}
            >
              Son Gelenler
            </button>
          </div>

          <button
            type="button"
            onClick={() => setShowFocusEditor((v) => !v)}
            className="w-full flex items-center justify-between px-3 py-2 text-xs font-medium rounded-xl text-[#E8F5E5] hover:bg-[#266320] transition-colors cursor-pointer"
          >
            <span className="flex items-center gap-2">
              <SlidersHorizontal className="w-3.5 h-3.5 text-[#FCB900]" />
              <span>Öncelik Notu</span>
            </span>
            <span className="text-[11px] text-[#CFE2CC]">
              {currentState.customFocus.trim() ? 'Aktif' : showFocusEditor ? 'Gizle' : 'Ekle'}
            </span>
          </button>

          {showFocusEditor && (
            <div className="space-y-2 px-1">
              <textarea
                id="custom-focus-input"
                rows={2}
                value={currentState.customFocus}
                onChange={(e) =>
                  updateProviderState(activeProvider, { customFocus: e.target.value })
                }
                placeholder="Örn: Sözleşmeler ve finans onayları"
                className="w-full rounded-lg border border-[#2C6E25] bg-[#143B10] px-3 py-2 text-xs text-white placeholder:text-[#99BC95] focus:border-[#FCB900] focus:outline-none resize-none"
              />
              <button
                type="button"
                onClick={() => {
                  setMobileMenuOpen(false);
                  void runScanForProvider(
                    activeProvider,
                    currentState.scope,
                    currentState.customFocus
                  );
                }}
                disabled={currentState.isScanning}
                className="w-full px-3 py-2 text-xs font-bold text-[#183B14] bg-[#FCB900] rounded-lg hover:bg-[#F5B000] transition-colors cursor-pointer disabled:opacity-50"
              >
                Notla Yeniden Tara
              </button>
            </div>
          )}

          {/* Embedded Mail-Only Gemini AI Trigger */}
          <button
            type="button"
            onClick={() => {
              setMobileMenuOpen(false);
              setAssistantOpen(true);
            }}
            className="w-full flex items-center justify-between px-3 py-2.5 text-xs font-bold rounded-xl bg-[#276521] border border-[#FCB900]/70 text-white hover:bg-[#2F7828] transition-colors cursor-pointer"
          >
            <span className="flex items-center gap-2">
              <Sparkles className="w-3.5 h-3.5 text-[#FCB900]" />
              <span>Posta AI Asistanı</span>
            </span>
            <span className="text-[11px] text-[#FCB900]">Sor / Bul</span>
          </button>

          {/* Quick Critical-Mail Notification On/Off Toggle + Settings */}
          <div className="rounded-xl bg-[#184614] border border-[#2C6E25] px-3 py-2.5 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="flex items-center gap-2 text-xs font-semibold text-[#E8F5E5]">
                {notifSettings.criticalInAppEnabled ? (
                  <BellRing className="w-3.5 h-3.5 text-[#FCB900]" />
                ) : (
                  <BellOff className="w-3.5 h-3.5 text-[#99BC95]" />
                )}
                <span>Çok Önemli Bildirim</span>
              </span>
              <button
                type="button"
                role="switch"
                aria-checked={notifSettings.criticalInAppEnabled}
                aria-label="Çok önemli mail bildirimlerini aç veya kapat"
                onClick={handleQuickToggleCriticalNotifications}
                className={`relative inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors cursor-pointer ${
                  notifSettings.criticalInAppEnabled ? 'bg-[#FCB900]' : 'bg-[#2C6E25]'
                }`}
              >
                <span
                  className={`inline-block h-3.5 w-3.5 transform rounded-full transition-transform ${
                    notifSettings.criticalInAppEnabled
                      ? 'translate-x-4.5 bg-[#183B14]'
                      : 'translate-x-1 bg-[#CFE2CC]'
                  }`}
                />
              </button>
            </div>
            <button
              type="button"
              onClick={() => {
                setMobileMenuOpen(false);
                setNotifModalOpen(true);
              }}
              className="w-full text-left text-[11px] font-semibold text-[#CFE2CC] hover:text-[#FCB900] transition-colors cursor-pointer"
            >
              Bildirim &amp; ses ayarlarını yönet →
            </button>
          </div>
        </div>
      </div>

      <div className="border-t border-[#2C6E25] pt-4 mt-6 space-y-2">
        <PWAInstallButton variant="sidebar" />
        {currentAccount && (
          <button
            type="button"
            onClick={() => onDisconnectProvider(activeProvider)}
            className="w-full flex items-center justify-center gap-2 px-3 min-h-[40px] text-xs font-medium text-[#EDF7EC] border border-[#2C6E25] rounded-xl hover:bg-[#266320] transition-colors cursor-pointer"
          >
            <LogOut className="w-3.5 h-3.5" />
            <span>{providerName} Çıkışı</span>
          </button>
        )}
      </div>
    </div>
  );

  return (
    <div className="min-h-[100dvh] bg-[#F4F5F4] text-[#222222] flex">
      {/* Corporate Deep Leaf Green Left Navigation Rail */}
      <aside className="hidden lg:block w-[264px] shrink-0 bg-[#1E5319] border-r border-[#2C6E25] p-4">
        {renderSidebarContent()}
      </aside>

      {/* Mobile Sidebar Drawer */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 flex lg:hidden bg-[#183B14]/50">
          <aside className="w-72 max-w-[85vw] h-full bg-[#1E5319] p-4 border-r border-[#2C6E25] overflow-y-auto">
            <div className="flex justify-end mb-2">
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                aria-label="Menüyü kapat"
                className="min-w-[44px] min-h-[44px] flex items-center justify-center rounded-lg text-[#E8F5E5] hover:bg-[#266320]"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            {renderSidebarContent()}
          </aside>
          <div className="flex-1" onClick={() => setMobileMenuOpen(false)} />
        </div>
      )}

      {/* Main Executive Viewport */}
      <div className="flex-1 min-w-0 flex flex-col">
        {/* Clean Single-Row Corporate White Top Bar */}
        <header className="sticky top-0 z-20 border-b border-[#E1E5E1] bg-white/95 backdrop-blur-xs pt-safe">
          <div className="max-w-5xl mx-auto px-3 sm:px-8 h-14 sm:h-auto sm:py-3.5 flex items-center justify-between gap-2 sm:gap-8">
            <div className="flex items-center gap-1.5 sm:gap-2 min-w-0">
              <button
                type="button"
                onClick={() => setMobileMenuOpen(true)}
                aria-label="Menüyü aç"
                className="lg:hidden min-w-[40px] min-h-[40px] flex items-center justify-center -ml-1.5 rounded-lg text-[#222222] hover:bg-[#F1F5F1]"
              >
                <Menu className="w-5 h-5" />
              </button>
              <div className="flex items-center gap-1.5 sm:gap-2 text-xs sm:text-sm min-w-0">
                <span className="font-bold text-[#296D20] whitespace-nowrap hidden sm:inline">
                  {providerName}
                </span>
                <ChevronRight className="w-4 h-4 text-[#9EA89E] shrink-0 hidden sm:inline" />
                <h1 className="font-display text-base sm:text-xl font-bold tracking-tight text-[#222222] truncate">
                  {breadcrumbTitle[currentState.activeTab]}
                </h1>
              </div>
            </div>

            <div className="flex items-center gap-1.5 sm:gap-2.5 shrink-0">
              <div className="relative hidden lg:block w-56">
                <Search className="w-4 h-4 text-[#5B5B5B] absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="search"
                  value={currentState.searchQuery}
                  onChange={(e) =>
                    updateProviderState(activeProvider, { searchQuery: e.target.value })
                  }
                  placeholder="Kişi, konu veya özet ara..."
                  aria-label="E-postalarda ara"
                  className="w-full pl-9 pr-3 py-2 text-xs bg-[#F7F9F7] border border-[#E1E5E1] rounded-xl text-[#222222] placeholder:text-[#5B5B5B] focus:bg-white focus:border-[#296D20] focus:outline-none"
                />
              </div>

              <button
                type="button"
                onClick={() => setNotifModalOpen(true)}
                aria-label="Çok önemli mail bildirim ayarları"
                className={`inline-flex items-center gap-1.5 px-2.5 sm:px-3 min-h-[38px] sm:min-h-[40px] text-xs font-semibold rounded-xl border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  notifSettings.criticalInAppEnabled
                    ? 'bg-[#FFFBEB] border-[#FCB900]/70 text-[#78350F] hover:bg-[#FEF3C7]'
                    : 'bg-white border-[#E1E5E1] text-[#5B5B5B] hover:bg-[#F7F9F7]'
                }`}
              >
                {notifSettings.criticalInAppEnabled ? (
                  <BellRing className="w-3.5 h-3.5 text-[#B45309]" />
                ) : (
                  <Bell className="w-3.5 h-3.5 text-[#5B5B5B]" />
                )}
                <span className="hidden sm:inline">
                  {notifSettings.criticalInAppEnabled ? 'Bildirim Açık' : 'Bildirim Kapalı'}
                </span>
              </button>

              <button
                type="button"
                onClick={() => setAssistantOpen(true)}
                className="inline-flex items-center gap-1.5 px-2.5 sm:px-3.5 min-h-[38px] sm:min-h-[40px] text-xs font-bold text-[#183B14] bg-[#FCB900] hover:bg-[#F5B000] rounded-xl transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Bot className="w-3.5 h-3.5" />
                <span>AI Asistan</span>
              </button>

              <button
                type="button"
                onClick={() =>
                  void runScanForProvider(
                    activeProvider,
                    currentState.scope,
                    currentState.customFocus
                  )
                }
                disabled={currentState.isScanning}
                aria-label="E-postaları yenile"
                className="inline-flex items-center gap-1.5 sm:gap-2 px-2.5 sm:px-4 min-h-[38px] sm:min-h-[40px] text-xs font-bold text-white bg-[#296D20] hover:bg-[#009640] rounded-xl transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-60"
              >
                <RefreshCw
                  className={`w-3.5 h-3.5 ${currentState.isScanning ? 'animate-spin' : ''}`}
                />
                <span className="hidden sm:inline">
                  {currentState.isScanning
                    ? currentState.scanStage === 'analyzing'
                      ? 'Özetleniyor...'
                      : 'Taranıyor...'
                    : 'Yenile'}
                </span>
              </button>
            </div>
          </div>
        </header>

        <main className="flex-1 max-w-5xl w-full mx-auto px-4 sm:px-8 py-5 sm:py-7 pb-24 lg:pb-10 space-y-6">
          {/* Compact Mobile Account Switcher */}
          <div className="lg:hidden grid grid-cols-2 gap-2">
            {outlookAccount ? (
              <button
                type="button"
                onClick={() => onSelectProvider('outlook')}
                className={`px-3 py-2.5 rounded-xl border text-left transition-colors ${
                  activeProvider === 'outlook'
                    ? 'bg-[#296D20] text-white border-[#296D20]'
                    : 'bg-white text-[#222222] border-[#E1E5E1]'
                }`}
              >
                <span
                  className={`block text-xs font-bold ${
                    activeProvider === 'outlook' ? 'text-[#FCB900]' : 'text-[#296D20]'
                  }`}
                >
                  Outlook Alanı
                </span>
                <span className="block text-[11px] truncate opacity-90 mt-0.5">
                  {outlookAccount.userEmail || outlookAccount.displayName}
                </span>
              </button>
            ) : (
              <button
                type="button"
                onClick={onConnectOutlook}
                disabled={isConnectingOutlook}
                className="px-3 py-2.5 rounded-xl border border-dashed border-[#B7C4B7] bg-white text-xs font-semibold text-[#222222]"
              >
                {isConnectingOutlook ? 'Bağlanıyor...' : '+ Outlook Bağla'}
              </button>
            )}

            {gmailAccount ? (
              <button
                type="button"
                onClick={() => onSelectProvider('gmail')}
                className={`px-3 py-2.5 rounded-xl border text-left transition-colors ${
                  activeProvider === 'gmail'
                    ? 'bg-[#296D20] text-white border-[#296D20]'
                    : 'bg-white text-[#222222] border-[#E1E5E1]'
                }`}
              >
                <span
                  className={`block text-xs font-bold ${
                    activeProvider === 'gmail' ? 'text-[#FCB900]' : 'text-[#296D20]'
                  }`}
                >
                  {gmailAccount.needsReconnect ? 'Gmail · Yenile' : 'Gmail Alanı'}
                </span>
                <span className="block text-[11px] truncate opacity-90 mt-0.5">
                  {gmailAccount.userEmail || gmailAccount.displayName}
                </span>
              </button>
            ) : (
              <button
                type="button"
                onClick={onConnectGmail}
                disabled={isConnectingGmail}
                className="px-3 py-2.5 rounded-xl border border-dashed border-[#B7C4B7] bg-white text-xs font-semibold text-[#222222]"
              >
                {isConnectingGmail ? 'Bağlanıyor...' : '+ Gmail Bağla'}
              </button>
            )}
          </div>

          {/* Global Auth Notice */}
          {authNotice && (
            <div
              role="alert"
              className="rounded-xl border border-[#FCB900]/60 bg-[#FFFBEB] px-5 py-3.5 flex items-center justify-between gap-4"
            >
              <span className="text-sm text-[#78350F]">{authNotice}</span>
              <button
                type="button"
                onClick={onDismissAuthNotice}
                aria-label="Uyarıyı kapat"
                className="text-[#78350F] hover:text-[#222222] p-1 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          )}

          {/* Remembered Gmail 1-Click Session Renewal Banner */}
          {activeProvider === 'gmail' && gmailAccount?.needsReconnect && (
            <div
              role="status"
              className="rounded-2xl border border-[#FCB900] bg-[#FFFBEB] px-5 py-4 flex flex-col sm:flex-row sm:items-center justify-between gap-4"
            >
              <div className="space-y-1">
                <p className="font-display text-sm font-bold text-[#78350F]">
                  Gmail hesabınız hatırlandı ({gmailAccount.userEmail || gmailAccount.displayName})
                </p>
                <p className="text-xs text-[#92400E] leading-relaxed">
                  Google güvenlik politikası gereği erişim anahtarı saatlik yenilenir. Tek dokunuşla
                  kaldığınız yerden devam edebilirsiniz.
                </p>
              </div>
              <button
                type="button"
                onClick={onConnectGmail}
                disabled={isConnectingGmail}
                className="inline-flex items-center justify-center gap-2 px-4 min-h-[40px] rounded-xl bg-[#296D20] hover:bg-[#009640] text-white text-xs font-bold transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-60"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${isConnectingGmail ? 'animate-spin' : ''}`} />
                <span>{isConnectingGmail ? 'Yenileniyor...' : 'Tek Tıkla Devam Et'}</span>
              </button>
            </div>
          )}

          {/* Mobile Search */}
          <div className="md:hidden relative">
            <Search className="w-4 h-4 text-[#5B5B5B] absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="search"
              value={currentState.searchQuery}
              onChange={(e) =>
                updateProviderState(activeProvider, { searchQuery: e.target.value })
              }
              placeholder={`${providerName} içinde ara...`}
              aria-label="E-postalarda ara"
              className="w-full pl-9 pr-3 py-2.5 text-sm bg-white border border-[#E1E5E1] rounded-xl text-[#222222] placeholder:text-[#5B5B5B] focus:border-[#296D20] focus:outline-none"
            />
          </div>

          {/* Error Banner */}
          {currentState.errorMessage && (
            <div
              role="alert"
              className="rounded-xl border border-[#DC2626]/30 bg-[#FEF2F2] px-5 py-4 flex flex-col sm:flex-row sm:items-center justify-between gap-4"
            >
              <div className="flex items-start gap-3">
                <AlertCircle className="w-5 h-5 text-[#DC2626] shrink-0 mt-0.5" />
                <div>
                  <p className="text-sm font-semibold text-[#7F1D1D]">İşlem tamamlanamadı</p>
                  <p className="text-sm text-[#991B1B] mt-0.5">{currentState.errorMessage}</p>
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                {activeProvider === 'gmail' &&
                  currentState.errorCode === 'gmail_api_disabled' && (
                    <a
                      href={`https://console.cloud.google.com/apis/library/gmail.googleapis.com?project=${encodeURIComponent(firebaseConfig.projectId)}`}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center justify-center px-4 min-h-[40px] text-xs font-bold text-white bg-[#296D20] rounded-lg hover:bg-[#009640] transition-colors whitespace-nowrap"
                    >
                      Gmail API&apos;yi Etkinleştir
                    </a>
                  )}
                {activeProvider === 'gmail' &&
                  currentState.errorCode === 'insufficient_scope' && (
                    <button
                      type="button"
                      onClick={onReconnectGmailConsent}
                      disabled={isConnectingGmail}
                      className="px-4 min-h-[40px] text-xs font-bold text-white bg-[#296D20] rounded-lg hover:bg-[#009640] transition-colors whitespace-nowrap cursor-pointer disabled:opacity-60"
                    >
                      {isConnectingGmail ? 'Bağlanıyor...' : 'Gmail İznini Onayla'}
                    </button>
                  )}
                <button
                  type="button"
                  onClick={() =>
                    void runScanForProvider(
                      activeProvider,
                      currentState.scope,
                      currentState.customFocus
                    )
                  }
                  className="px-4 min-h-[40px] text-xs font-semibold text-[#222222] bg-white border border-[#E1E5E1] rounded-lg hover:bg-[#F7F9F7] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  Tekrar Dene
                </button>
              </div>
            </div>
          )}

          {/* Success Banner */}
          {currentState.actionSuccessMessage && (
            <div
              role="status"
              className="rounded-xl border border-[#009640]/30 bg-[#F0FDF4] px-5 py-3.5 flex items-center justify-between gap-4"
            >
              <div className="flex items-center gap-2.5 text-sm text-[#1E5319] font-medium">
                <CheckCircle2 className="w-4 h-4 text-[#009640] shrink-0" />
                <span>{currentState.actionSuccessMessage}</span>
              </div>
              <button
                type="button"
                onClick={() =>
                  updateProviderState(activeProvider, { actionSuccessMessage: null })
                }
                aria-label="Bildirimi kapat"
                className="text-[#296D20] hover:text-[#1E5319] p-1 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          )}

          {/* Dedicated Very Important (Çok Önemli) Email Notification Banner */}
          {notifSettings.criticalInAppEnabled &&
            !dismissedCriticalBanner &&
            criticalEmails.length > 0 && (
              <div
                role="status"
                className="rounded-2xl border border-[#FCB900] bg-[#FFFBEB] px-5 py-4 space-y-2.5"
              >
                <div className="flex items-start justify-between gap-3">
                  <div className="flex items-center gap-2.5">
                    <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#FCB900] text-[#183B14]">
                      <BellRing className="w-4 h-4" />
                    </div>
                    <div>
                      <p className="font-display text-sm font-bold text-[#78350F]">
                        {criticalEmails.length} Çok Önemli E-posta Bildirimi
                      </p>
                      <p className="text-xs text-[#92400E]">
                        Öncelikli ilginizi gerektiren veya VIP gönderenlerden gelen iletiler:
                      </p>
                    </div>
                  </div>
                  <div className="flex items-center gap-1.5 shrink-0">
                    <button
                      type="button"
                      onClick={() => setNotifModalOpen(true)}
                      className="text-[11px] font-bold text-[#78350F] hover:underline px-2 py-1 cursor-pointer"
                    >
                      Ayarlar
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        acknowledgeCriticalAlerts(
                          activeProvider,
                          criticalEmails.map((e) => e.id)
                        );
                        setDismissedCriticalBanner(true);
                      }}
                      aria-label="Çok önemli bildirimini kapat"
                      className="text-[#78350F] hover:text-[#222222] p-1 cursor-pointer"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {criticalEmails.slice(0, 4).map((email) => (
                    <button
                      key={email.id}
                      type="button"
                      onClick={() => setSelectedDetail({ provider: activeProvider, email })}
                      className="text-left rounded-xl border border-[#FCB900]/60 bg-white hover:bg-[#FEF9E7] px-3.5 py-2.5 transition-colors cursor-pointer"
                    >
                      <p className="text-xs font-bold text-[#296D20] truncate">
                        {email.senderName}
                      </p>
                      <p className="text-xs font-semibold text-[#222222] truncate mt-0.5">
                        {email.subject}
                      </p>
                    </button>
                  ))}
                </div>
              </div>
            )}

          {/* Executive Brief + Clean 4-Metric Strip */}
          {currentState.isScanning && currentState.emails.length === 0 ? (
            <div className="bg-white border border-[#E1E5E1] rounded-2xl p-6 space-y-5 animate-pulse">
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-4 pb-5 border-b border-[#EAECEA]">
                {[0, 1, 2, 3].map((idx) => (
                  <div key={idx} className="space-y-2">
                    <div className="h-3 w-24 bg-[#EAECEA] rounded" />
                    <div className="h-7 w-10 bg-[#EAECEA] rounded" />
                  </div>
                ))}
              </div>
              <div className="space-y-2.5">
                <div className="h-4 w-44 bg-[#EAECEA] rounded" />
                <div className="h-4 w-full bg-[#F1F5F1] rounded" />
                <div className="h-4 w-2/3 bg-[#F1F5F1] rounded" />
              </div>
            </div>
          ) : (
            <section
              aria-label="Yönetici Brifingi"
              className="bg-white border border-[#E1E5E1] rounded-2xl overflow-hidden"
            >
              <div className="grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 lg:divide-x divide-[#EAECEA] bg-[#F7F9F7]">
                <button
                  type="button"
                  onClick={() => handleJumpToCategory('all')}
                  disabled={currentState.emails.length === 0}
                  aria-label={`İncelenen ${currentState.emails.length} iletiyi göster`}
                  className={`group px-5 py-4 text-left transition-colors cursor-pointer disabled:cursor-default ${
                    currentState.activeTab === 'all' && currentState.emails.length > 0
                      ? 'bg-white shadow-[inset_0_-3px_0_0_#296D20]'
                      : 'hover:bg-[#EDF5EC] disabled:hover:bg-transparent'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <p className="text-xs font-semibold text-[#5B5B5B] group-hover:text-[#222222]">
                      İncelenen İleti
                    </p>
                    {currentState.emails.length > 0 && (
                      <ChevronRight className="w-3.5 h-3.5 text-[#8A978A] group-hover:text-[#296D20] group-hover:translate-x-0.5 transition-all shrink-0" />
                    )}
                  </div>
                  <p className="mt-1 font-display text-3xl font-bold text-[#222222] tabular-nums">
                    {currentState.emails.length}
                  </p>
                </button>
                <button
                  type="button"
                  onClick={() => handleJumpToCategory('direct_action')}
                  disabled={currentState.emails.length === 0}
                  aria-label={`Sizden istenen ${totalDirectCount} iletiyi göster`}
                  className={`group px-5 py-4 text-left transition-colors cursor-pointer disabled:cursor-default ${
                    currentState.activeTab === 'direct_action'
                      ? 'bg-[#FFFBEB] shadow-[inset_0_-3px_0_0_#FCB900]'
                      : 'hover:bg-[#FFFBEB]/70 disabled:hover:bg-transparent'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <p className="text-xs font-bold text-[#B45309]">Sizden İstenen</p>
                    {currentState.emails.length > 0 && (
                      <ChevronRight className="w-3.5 h-3.5 text-[#B45309]/70 group-hover:text-[#B45309] group-hover:translate-x-0.5 transition-all shrink-0" />
                    )}
                  </div>
                  <p className="mt-1 font-display text-3xl font-bold text-[#222222] tabular-nums">
                    {totalDirectCount}
                  </p>
                </button>
                <button
                  type="button"
                  onClick={() => handleJumpToCategory('important')}
                  disabled={currentState.emails.length === 0}
                  aria-label={`Bilmeniz gereken ${totalImportantCount} iletiyi göster`}
                  className={`group px-5 py-4 text-left transition-colors cursor-pointer disabled:cursor-default ${
                    currentState.activeTab === 'important'
                      ? 'bg-[#F0FDF4] shadow-[inset_0_-3px_0_0_#009640]'
                      : 'hover:bg-[#EDF7EC] disabled:hover:bg-transparent'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <p className="text-xs font-bold text-[#296D20]">Bilmeniz Gereken</p>
                    {currentState.emails.length > 0 && (
                      <ChevronRight className="w-3.5 h-3.5 text-[#296D20]/70 group-hover:text-[#296D20] group-hover:translate-x-0.5 transition-all shrink-0" />
                    )}
                  </div>
                  <p className="mt-1 font-display text-3xl font-bold text-[#222222] tabular-nums">
                    {totalImportantCount}
                  </p>
                </button>
                <button
                  type="button"
                  onClick={() => handleJumpToCategory('irrelevant')}
                  disabled={currentState.emails.length === 0}
                  aria-label={`Klasörlenecek ${totalIrrelevantCount} iletiyi göster`}
                  className={`group px-5 py-4 text-left transition-colors cursor-pointer disabled:cursor-default ${
                    currentState.activeTab === 'irrelevant'
                      ? 'bg-white shadow-[inset_0_-3px_0_0_#5B5B5B]'
                      : 'hover:bg-[#EDF5EC] disabled:hover:bg-transparent'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <p className="text-xs font-semibold text-[#5B5B5B] group-hover:text-[#222222]">
                      Klasörlenecek
                    </p>
                    {currentState.emails.length > 0 && (
                      <ChevronRight className="w-3.5 h-3.5 text-[#8A978A] group-hover:text-[#222222] group-hover:translate-x-0.5 transition-all shrink-0" />
                    )}
                  </div>
                  <p className="mt-1 font-display text-3xl font-bold text-[#222222] tabular-nums">
                    {totalIrrelevantCount}
                  </p>
                </button>
              </div>

              {currentState.emails.length > 0 && (
                <div className="p-5 sm:p-6 border-t border-[#EAECEA] space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <Sparkles className="w-4 h-4 text-[#009640]" />
                      <h2 className="font-display text-lg font-bold tracking-tight text-[#222222]">
                        Günün Kısa Özeti
                      </h2>
                      {currentState.scanStage === 'analyzing' &&
                        currentState.pendingSummaryIds.length > 0 && (
                          <span className="inline-flex items-center gap-1.5 text-[11px] font-bold text-[#296D20] bg-[#EDF7EC] px-2.5 py-0.5 rounded-md">
                            <RefreshCw className="w-3 h-3 animate-spin" />
                            <span>
                              Özetleniyor (
                              {Math.max(
                                0,
                                currentState.emails.length - currentState.pendingSummaryIds.length
                              )}
                              /{currentState.emails.length})
                            </span>
                          </span>
                        )}
                    </div>
                    {currentState.analyzedAt && (
                      <span className="text-xs text-[#5B5B5B] font-mono tabular-nums">
                        {new Intl.DateTimeFormat('tr-TR', {
                          hour: '2-digit',
                          minute: '2-digit',
                        }).format(new Date(currentState.analyzedAt))}
                      </span>
                    )}
                  </div>

                  <p className="text-sm sm:text-[15px] text-[#323232] leading-relaxed max-w-4xl">
                    {currentState.executiveBrief}
                  </p>

                  {totalDirectCount > 0 && currentState.activeTab !== 'direct_action' && (
                    <div className="rounded-xl border border-[#FCB900]/60 bg-[#FFFBEB] px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                      <div className="flex items-center gap-2.5 text-sm text-[#78350F]">
                        <AlertCircle className="w-4 h-4 text-[#B45309] shrink-0" />
                        <span>
                          <button
                            type="button"
                            onClick={() => handleJumpToCategory('direct_action')}
                            className="font-bold tabular-nums underline decoration-[#B45309]/60 hover:text-[#222222] cursor-pointer"
                          >
                            {totalDirectCount}
                          </button>{' '}
                          iletide sizden doğrudan karar veya yanıt bekleniyor.
                        </span>
                      </div>
                      <button
                        type="button"
                        onClick={() => handleJumpToCategory('direct_action')}
                        className="text-xs font-bold text-[#183B14] bg-[#FCB900] hover:bg-[#F5B000] px-3.5 py-2 rounded-lg whitespace-nowrap cursor-pointer self-start sm:self-auto transition-colors"
                      >
                        Yalnızca İstenenleri Göster
                      </button>
                    </div>
                  )}
                </div>
              )}
            </section>
          )}

          {/* Loading List Skeletons (only before initial emails arrive) */}
          {currentState.isScanning && currentState.emails.length === 0 && (
            <div className="bg-white border border-[#E1E5E1] rounded-2xl divide-y divide-[#EAECEA]">
              {[0, 1, 2, 3].map((row) => (
                <div key={row} className="p-5 space-y-3 animate-pulse">
                  <div className="flex items-center justify-between gap-4">
                    <div className="h-4 w-52 bg-[#EAECEA] rounded" />
                    <div className="h-3 w-20 bg-[#F1F5F1] rounded" />
                  </div>
                  <div className="h-4 w-full max-w-2xl bg-[#F1F5F1] rounded" />
                </div>
              ))}
            </div>
          )}

          {/* Empty Inbox State */}
          {!currentState.isScanning &&
            currentState.hasScannedOnce &&
            currentState.emails.length === 0 &&
            !currentState.errorMessage && (
              <section className="bg-white border border-[#E1E5E1] rounded-2xl p-10 text-center">
                <div className="mx-auto flex h-11 w-11 items-center justify-center rounded-xl bg-[#296D20] text-[#FCB900]">
                  <Inbox className="w-5 h-5" />
                </div>
                <h2 className="mt-4 font-display text-2xl font-bold text-[#222222]">
                  {currentState.scope === 'unread'
                    ? `${providerName} gelen kutunuz tertemiz`
                    : `${providerName} gelen kutusunda ileti yok`}
                </h2>
                <p className="mt-2 text-sm text-[#4A4E4A] max-w-md mx-auto leading-relaxed">
                  {currentState.scope === 'unread'
                    ? 'Okunmamış yeni bir iletiniz yok. Dilerseniz son gelen 12 postayı tarayıp gereksizleri klasöre taşıyabiliriz.'
                    : `${providerName} gelen kutunuzda şu an incelenecek bir mesaj bulunamadı.`}
                </p>
                <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
                  {currentState.scope === 'unread' && (
                    <button
                      type="button"
                      onClick={() => {
                        updateProviderState(activeProvider, { scope: 'recent' });
                        void runScanForProvider(
                          activeProvider,
                          'recent',
                          currentState.customFocus
                        );
                      }}
                      className="px-4 min-h-[42px] text-xs font-bold text-white bg-[#296D20] rounded-xl hover:bg-[#009640] transition-colors cursor-pointer"
                    >
                      Son 12 Gelen E-postayı İncele
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() =>
                      void runScanForProvider(
                        activeProvider,
                        currentState.scope,
                        currentState.customFocus
                      )
                    }
                    className="px-4 min-h-[42px] text-xs font-semibold text-[#222222] border border-[#E1E5E1] bg-white rounded-xl hover:bg-[#F7F9F7] transition-colors cursor-pointer"
                  >
                    Yeniden Tara
                  </button>
                </div>
              </section>
            )}

          {/* Search Empty State */}
          {!currentState.isScanning &&
            currentState.emails.length > 0 &&
            filteredEmails.length === 0 && (
              <section className="bg-white border border-[#E1E5E1] rounded-2xl p-8 text-center">
                <p className="text-sm font-medium text-[#222222]">
                  &ldquo;{currentState.searchQuery}&rdquo; aramasıyla eşleşen ileti bulunamadı.
                </p>
                <button
                  type="button"
                  onClick={() => updateProviderState(activeProvider, { searchQuery: '' })}
                  className="mt-3 px-4 min-h-[40px] text-xs font-semibold text-[#222222] border border-[#E1E5E1] rounded-xl hover:bg-[#F7F9F7] cursor-pointer"
                >
                  Aramayı Temizle
                </button>
              </section>
            )}

          <div id="section-list-start" className="scroll-mt-24" />

          {/* 1. Direct Action Requests */}
          {currentState.emails.length > 0 &&
            filteredEmails.length > 0 &&
            (currentState.activeTab === 'all' ||
              currentState.activeTab === 'direct_action') && (
              <section aria-labelledby="section-direct-heading" className="space-y-3">
                <div className="flex items-center justify-between px-1">
                  <h2
                    id="section-direct-heading"
                    className="scroll-mt-24 font-display text-xl font-bold tracking-tight text-[#222222]"
                  >
                    Doğrudan Sizden İstenenler
                  </h2>
                  <span className="font-mono text-xs text-[#5B5B5B] tabular-nums">
                    {directActionEmails.length} ileti
                  </span>
                </div>

                {directActionEmails.length === 0 ? (
                  <div className="bg-white border border-[#E1E5E1] rounded-2xl px-6 py-5 text-sm text-[#5B5B5B]">
                    Doğrudan aksiyon veya onay bekleyen bir ileti görünmüyor.
                  </div>
                ) : (
                  <div className="bg-white border border-[#E1E5E1] rounded-2xl divide-y divide-[#EAECEA]">
                    {directActionEmails.map((email) => (
                      <article
                        key={email.id}
                        className="p-5 hover:bg-[#F7F9F7] transition-colors"
                      >
                        <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-4">
                          <div className="min-w-0 flex-1 space-y-2">
                            <div className="flex flex-wrap items-center gap-2 text-xs text-[#5B5B5B]">
                              <span className="font-semibold text-[#222222]">
                                {email.senderName}
                              </span>
                              <span aria-hidden="true">·</span>
                              <span className="font-mono tabular-nums">
                                {formatShortDate(email.internalDate, email.date)}
                              </span>
                              <span aria-hidden="true">·</span>
                              <span
                                className={
                                  email.isUnread
                                    ? 'text-[#296D20] font-semibold'
                                    : 'text-[#5B5B5B]'
                                }
                              >
                                {email.isUnread ? 'Okunmadı' : 'Okundu'}
                              </span>
                              {email.analysis.isCritical && (
                                <>
                                  <span aria-hidden="true">·</span>
                                  <span className="text-[#B45309] font-bold">Çok Önemli</span>
                                </>
                              )}
                              {isCcOnlyForUser(email) && (
                                <>
                                  <span aria-hidden="true">·</span>
                                  <span className="text-[#296D20] font-semibold">
                                    Bilgi (CC) üzerinden ilgili
                                  </span>
                                </>
                              )}
                            </div>

                            <h3 className="text-base font-semibold text-[#222222] leading-snug">
                              <button
                                type="button"
                                onClick={() =>
                                  setSelectedDetail({ provider: activeProvider, email })
                                }
                                className="text-left hover:text-[#296D20] transition-colors cursor-pointer"
                              >
                                {email.subject}
                              </button>
                            </h3>

                            {email.analysis.actionRequired && (
                              <div className="rounded-xl border border-[#FCB900]/60 bg-[#FFFBEB] px-3.5 py-2.5">
                                <p className="text-xs font-bold text-[#92400E]">
                                  İstenen Aksiyon
                                  {email.analysis.deadline
                                    ? ` · Son Tarih: ${email.analysis.deadline}`
                                    : ''}
                                </p>
                                <p className="text-sm text-[#78350F] mt-0.5 leading-relaxed">
                                  {email.analysis.actionRequired}
                                </p>
                              </div>
                            )}

                            <p className="text-sm text-[#4A4E4A] leading-relaxed">
                              {email.analysis.summary}
                            </p>
                          </div>

                          <div className="flex sm:flex-col items-center sm:items-end gap-2 shrink-0">
                            <button
                              type="button"
                              onClick={() =>
                                setSelectedDetail({ provider: activeProvider, email })
                              }
                              className="px-3.5 min-h-[38px] text-xs font-semibold text-[#222222] border border-[#E1E5E1] bg-white rounded-xl hover:bg-[#F7F9F7] transition-colors whitespace-nowrap cursor-pointer"
                            >
                              Detayı Gör
                            </button>
                            <button
                              type="button"
                              onClick={() => void handleTeachImportant(email)}
                              className="inline-flex items-center gap-1 px-3 min-h-[34px] text-[11px] font-semibold text-[#78350F] hover:bg-[#FFFBEB] rounded-lg transition-colors whitespace-nowrap cursor-pointer"
                            >
                              <Star
                                className={`w-3 h-3 ${isSenderVip(email) ? 'fill-[#FCB900] text-[#B45309]' : 'text-[#B45309]'}`}
                              />
                              <span>{isSenderVip(email) ? 'VIP Kayıtlı' : 'Önemli Öğret'}</span>
                            </button>
                            {email.isUnread && (
                              <button
                                type="button"
                                onClick={() =>
                                  void executeMailAction(activeProvider, {
                                    type: 'mark_read',
                                    emails: [email],
                                  })
                                }
                                disabled={markingReadIds.includes(email.id)}
                                className="px-3.5 min-h-[38px] text-xs font-semibold text-[#296D20] hover:bg-[#F0FDF4] rounded-xl transition-colors whitespace-nowrap cursor-pointer disabled:opacity-50"
                              >
                                {markingReadIds.includes(email.id)
                                  ? 'İşaretleniyor...'
                                  : 'Okundu İşaretle'}
                              </button>
                            )}
                          </div>
                        </div>
                      </article>
                    ))}
                  </div>
                )}
              </section>
            )}

          {/* 2. Important Summaries */}
          {currentState.emails.length > 0 &&
            filteredEmails.length > 0 &&
            (currentState.activeTab === 'all' || currentState.activeTab === 'important') && (
              <section aria-labelledby="section-important-heading" className="space-y-3">
                <div className="flex items-center justify-between px-1">
                  <h2
                    id="section-important-heading"
                    className="scroll-mt-24 font-display text-xl font-bold tracking-tight text-[#222222]"
                  >
                    Bilmeniz Gerekenler
                  </h2>
                  <span className="font-mono text-xs text-[#5B5B5B] tabular-nums">
                    {importantEmails.length} ileti
                  </span>
                </div>

                {importantEmails.length === 0 ? (
                  <div className="bg-white border border-[#E1E5E1] rounded-2xl px-6 py-5 text-sm text-[#5B5B5B]">
                    Bu görünümde önemli bilgilendirme e-postası bulunmuyor.
                  </div>
                ) : (
                  <div className="bg-white border border-[#E1E5E1] rounded-2xl divide-y divide-[#EAECEA]">
                    {importantEmails.map((email) => (
                      <article
                        key={email.id}
                        className="p-5 hover:bg-[#F7F9F7] transition-colors"
                      >
                        <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-4">
                          <div className="min-w-0 flex-1 space-y-1.5">
                            <div className="flex flex-wrap items-center gap-2 text-xs text-[#5B5B5B]">
                              <span className="font-semibold text-[#222222]">
                                {email.senderName}
                              </span>
                              <span aria-hidden="true">·</span>
                              <span className="font-mono tabular-nums">
                                {formatShortDate(email.internalDate, email.date)}
                              </span>
                              <span aria-hidden="true">·</span>
                              <span
                                className={
                                  email.isUnread
                                    ? 'text-[#296D20] font-semibold'
                                    : 'text-[#5B5B5B]'
                                }
                              >
                                {email.isUnread ? 'Okunmadı' : 'Okundu'}
                              </span>
                              {email.analysis.isCritical && (
                                <>
                                  <span aria-hidden="true">·</span>
                                  <span className="text-[#B45309] font-bold">Çok Önemli</span>
                                </>
                              )}
                            </div>

                            <h3 className="text-[15px] font-semibold text-[#222222] leading-snug flex flex-wrap items-center gap-2">
                              <button
                                type="button"
                                onClick={() =>
                                  setSelectedDetail({ provider: activeProvider, email })
                                }
                                className="text-left hover:text-[#296D20] transition-colors cursor-pointer"
                              >
                                {email.subject}
                              </button>
                              {currentState.pendingSummaryIds.includes(email.id) && (
                                <span className="text-[11px] font-semibold text-[#296D20] bg-[#EDF7EC] px-2 py-0.5 rounded">
                                  Özetleniyor...
                                </span>
                              )}
                            </h3>

                            <p className="text-sm text-[#4A4E4A] leading-relaxed">
                              {email.analysis.summary}
                            </p>
                          </div>

                          <div className="flex sm:flex-col items-center sm:items-end gap-2 shrink-0">
                            <button
                              type="button"
                              onClick={() =>
                                setSelectedDetail({ provider: activeProvider, email })
                              }
                              className="px-3.5 min-h-[38px] text-xs font-semibold text-[#222222] border border-[#E1E5E1] bg-white rounded-xl hover:bg-[#F7F9F7] transition-colors whitespace-nowrap cursor-pointer"
                            >
                              Detayı Gör
                            </button>
                            <button
                              type="button"
                              onClick={() => void handleTeachImportant(email)}
                              className="inline-flex items-center gap-1 px-3 min-h-[34px] text-[11px] font-semibold text-[#78350F] hover:bg-[#FFFBEB] rounded-lg transition-colors whitespace-nowrap cursor-pointer"
                            >
                              <Star
                                className={`w-3 h-3 ${isSenderVip(email) ? 'fill-[#FCB900] text-[#B45309]' : 'text-[#B45309]'}`}
                              />
                              <span>{isSenderVip(email) ? 'VIP Kayıtlı' : 'Önemli Öğret'}</span>
                            </button>
                            {email.isUnread && (
                              <button
                                type="button"
                                onClick={() =>
                                  void executeMailAction(activeProvider, {
                                    type: 'mark_read',
                                    emails: [email],
                                  })
                                }
                                disabled={markingReadIds.includes(email.id)}
                                className="px-3.5 min-h-[38px] text-xs font-semibold text-[#296D20] hover:bg-[#F0FDF4] rounded-xl transition-colors whitespace-nowrap cursor-pointer disabled:opacity-50"
                              >
                                {markingReadIds.includes(email.id)
                                  ? 'İşaretleniyor...'
                                  : 'Okundu İşaretle'}
                              </button>
                            )}
                          </div>
                        </div>
                      </article>
                    ))}
                  </div>
                )}
              </section>
            )}

          {/* 3. Irrelevant / Move to Folder Section */}
          {currentState.emails.length > 0 &&
            filteredEmails.length > 0 &&
            (currentState.activeTab === 'all' || currentState.activeTab === 'irrelevant') && (
              <section aria-labelledby="section-irrelevant-heading" className="space-y-3">
                <div className="flex items-center justify-between px-1">
                  <h2
                    id="section-irrelevant-heading"
                    className="scroll-mt-24 font-display text-xl font-bold tracking-tight text-[#222222]"
                  >
                    Sizinle İlgili Olmayanlar
                  </h2>
                  <span className="font-mono text-xs text-[#5B5B5B] tabular-nums">
                    {irrelevantEmails.length} ileti
                  </span>
                </div>

                {irrelevantEmails.length === 0 ? (
                  <div className="bg-white border border-[#E1E5E1] rounded-2xl px-6 py-5 text-sm text-[#5B5B5B]">
                    Gereksiz veya klasöre taşınacak e-posta bulunmuyor.
                  </div>
                ) : (
                  <div className="bg-white border border-[#E1E5E1] rounded-2xl overflow-hidden">
                    {movableIrrelevantEmails.length > 0 && (
                      <div className="px-5 py-4 bg-[#F7F9F7] border-b border-[#EAECEA] flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                        <div className="flex flex-wrap items-center gap-3">
                          <button
                            type="button"
                            onClick={toggleAllMovableIrrelevant}
                            className="text-xs font-semibold text-[#222222] hover:text-[#296D20] whitespace-nowrap cursor-pointer"
                          >
                            {selectedMovableIrrelevantEmails.length === movableIrrelevantEmails.length
                              ? 'Seçimi Kaldır'
                              : 'Tümünü Seç'}
                          </button>
                          <span aria-hidden="true" className="text-[#CBD5CB]">
                            ·
                          </span>

                          {/* Folder Grouping Mode Switch */}
                          <div
                            role="group"
                            aria-label="Klasörleme yöntemi"
                            className="inline-flex rounded-lg border border-[#D1DDD0] bg-white p-0.5"
                          >
                            <button
                              type="button"
                              onClick={() =>
                                updateProviderState(activeProvider, { splitFoldersBySource: true })
                              }
                              className={`px-2.5 py-1 text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                                currentState.splitFoldersBySource
                                  ? 'bg-[#296D20] text-white'
                                  : 'text-[#4A4E4A] hover:text-[#222222]'
                              }`}
                            >
                              Ayrı Klasörler
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                updateProviderState(activeProvider, { splitFoldersBySource: false })
                              }
                              className={`px-2.5 py-1 text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                                !currentState.splitFoldersBySource
                                  ? 'bg-[#296D20] text-white'
                                  : 'text-[#4A4E4A] hover:text-[#222222]'
                              }`}
                            >
                              Tek Klasör
                            </button>
                          </div>

                          {currentState.splitFoldersBySource ? (
                            selectedDistinctFolderNames.length > 0 && (
                              <span className="text-xs text-[#296D20] font-medium">
                                {selectedDistinctFolderNames.length} ayrı klasör:{' '}
                                <strong className="font-bold">
                                  {selectedDistinctFolderNames.slice(0, 3).join(', ')}
                                  {selectedDistinctFolderNames.length > 3
                                    ? ` +${selectedDistinctFolderNames.length - 3}`
                                    : ''}
                                </strong>
                              </span>
                            )
                          ) : (
                            <div className="flex items-center gap-2">
                              <label
                                htmlFor="target-folder-input"
                                className="text-xs font-medium text-[#4A4E4A] whitespace-nowrap"
                              >
                                Klasör:
                              </label>
                              <input
                                id="target-folder-input"
                                type="text"
                                maxLength={60}
                                value={currentState.targetFolderName}
                                onChange={(e) =>
                                  updateProviderState(activeProvider, {
                                    targetFolderName: e.target.value,
                                  })
                                }
                                placeholder="İlgisiz Postalar"
                                className="w-40 px-3 py-1.5 text-xs bg-white border border-[#E1E5E1] rounded-lg text-[#222222] focus:border-[#296D20] focus:outline-none"
                              />
                            </div>
                          )}

                          <label className="inline-flex items-center gap-2 text-xs text-[#4A4E4A] cursor-pointer select-none min-h-[36px]">
                            <input
                              type="checkbox"
                              checked={currentState.markAsReadOnMove}
                              onChange={(e) =>
                                updateProviderState(activeProvider, {
                                  markAsReadOnMove: e.target.checked,
                                })
                              }
                              className="h-4 w-4 rounded border-[#B7C4B7] accent-[#296D20] text-[#296D20] focus:ring-[#009640]"
                            />
                            <span>Okundu işaretle</span>
                          </label>
                        </div>

                        <button
                          type="button"
                          onClick={() =>
                            setPendingAction({
                              provider: activeProvider,
                              action: {
                                type: 'move_to_folder',
                                emails: selectedMovableIrrelevantEmails,
                                folderName:
                                  currentState.targetFolderName.trim() || 'İlgisiz Postalar',
                                splitBySource: currentState.splitFoldersBySource,
                                emailFolderMap: selectedFolderMap,
                                markAsRead: currentState.markAsReadOnMove,
                              },
                            })
                          }
                          disabled={selectedMovableIrrelevantEmails.length === 0}
                          className="inline-flex items-center justify-center gap-2 px-4 min-h-[40px] text-xs font-bold text-white bg-[#296D20] hover:bg-[#009640] rounded-xl transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                        >
                          <FolderInput className="w-3.5 h-3.5 text-[#FCB900]" />
                          <span>
                            {currentState.splitFoldersBySource
                              ? `Ayrı Klasörlere Taşı (${selectedMovableIrrelevantEmails.length})`
                              : `Klasöre Taşı (${selectedMovableIrrelevantEmails.length})`}
                          </span>
                        </button>
                      </div>
                    )}

                    <div className="divide-y divide-[#EAECEA]">
                      {irrelevantEmails.map((email) => {
                        const isMovable = !email.movedToFolder;
                        const isChecked = isMovable && selectedSet.has(email.id);
                        const perEmailFolderValue =
                          currentState.customFolderOverrides[email.id] ??
                          resolveSourceFolderName(email);
                        return (
                          <article
                            key={email.id}
                            className="px-5 py-4 flex items-start gap-3.5 hover:bg-[#F7F9F7] transition-colors"
                          >
                            <div className="pt-0.5 shrink-0">
                              {isMovable ? (
                                <input
                                  type="checkbox"
                                  checked={isChecked}
                                  onChange={() => toggleIrrelevantSelection(email.id)}
                                  aria-label={`${email.subject} iletisini klasöre taşımak için seç`}
                                  className="h-4 w-4 rounded border-[#B7C4B7] accent-[#296D20] text-[#296D20] focus:ring-[#009640] cursor-pointer"
                                />
                              ) : (
                                <CheckCircle2
                                  className="h-4 w-4 text-[#009640]"
                                  aria-label="Klasöre taşındı"
                                />
                              )}
                            </div>

                            <div className="min-w-0 flex-1">
                              <div className="flex flex-wrap items-center gap-2 text-xs text-[#5B5B5B]">
                                <span className="font-semibold text-[#222222]">
                                  {email.senderName}
                                </span>
                                <span aria-hidden="true">·</span>
                                <span className="font-mono tabular-nums">
                                  {formatShortDate(email.internalDate, email.date)}
                                </span>
                                <span aria-hidden="true">·</span>
                                <span>{email.isUnread ? 'Okunmadı' : 'Okundu'}</span>
                                {email.movedToFolder && (
                                  <>
                                    <span aria-hidden="true">·</span>
                                    <span className="text-[#296D20] font-semibold">
                                      Taşındı: {email.movedToFolder}
                                    </span>
                                  </>
                                )}
                              </div>

                              <h3 className="mt-1 text-sm font-semibold text-[#222222]">
                                <button
                                  type="button"
                                  onClick={() =>
                                    setSelectedDetail({ provider: activeProvider, email })
                                  }
                                  className="text-left hover:text-[#296D20] transition-colors cursor-pointer"
                                >
                                  {email.subject}
                                </button>
                              </h3>

                              <p className="mt-1 text-xs text-[#4A4E4A] leading-relaxed">
                                {email.analysis.reason || email.analysis.summary}
                              </p>

                              {isMovable && currentState.splitFoldersBySource && (
                                <div className="mt-2 inline-flex items-center gap-1.5 rounded-lg border border-[#D1DDD0] bg-[#F7F9F7] px-2.5 py-1">
                                  <FolderInput className="w-3 h-3 text-[#296D20] shrink-0" />
                                  <label
                                    htmlFor={`folder-for-${email.id}`}
                                    className="text-[11px] font-medium text-[#4A4E4A] whitespace-nowrap"
                                  >
                                    Klasör:
                                  </label>
                                  <input
                                    id={`folder-for-${email.id}`}
                                    type="text"
                                    maxLength={48}
                                    value={perEmailFolderValue}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      updateProviderState(activeProvider, (prev) => ({
                                        ...prev,
                                        customFolderOverrides: {
                                          ...prev.customFolderOverrides,
                                          [email.id]: val,
                                        },
                                      }));
                                    }}
                                    placeholder={resolveSourceFolderName(email)}
                                    className="w-32 bg-transparent text-xs font-bold text-[#1E5319] focus:outline-none border-b border-transparent focus:border-[#296D20]"
                                  />
                                </div>
                              )}
                            </div>

                            <button
                              type="button"
                              onClick={() =>
                                setSelectedDetail({ provider: activeProvider, email })
                              }
                              className="px-3 min-h-[36px] text-xs font-medium text-[#4A4E4A] hover:text-[#222222] hover:bg-[#F1F5F1] rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              İncele
                            </button>
                          </article>
                        );
                      })}
                    </div>
                  </div>
                )}
              </section>
            )}
        </main>
      </div>

      {/* Mobile Bottom Navigation Bar */}
      <nav
        aria-label="Mobil Kategori Çubuğu"
        className="lg:hidden fixed bottom-0 left-0 right-0 z-30 border-t border-[#2C6E25] bg-[#1E5319] pb-safe"
      >
        <div className="grid grid-cols-4 h-14">
          <button
            type="button"
            onClick={() => updateProviderState(activeProvider, { activeTab: 'all' })}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] transition-colors cursor-pointer ${
              currentState.activeTab === 'all'
                ? 'text-[#FCB900] font-bold'
                : 'text-[#CFE2CC] font-medium'
            }`}
          >
            <Inbox className="w-[18px] h-[18px]" />
            <span className="truncate max-w-full px-1">Tümü</span>
          </button>

          <button
            type="button"
            onClick={() => updateProviderState(activeProvider, { activeTab: 'direct_action' })}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] transition-colors cursor-pointer ${
              currentState.activeTab === 'direct_action'
                ? 'text-[#FCB900] font-bold'
                : 'text-[#CFE2CC] font-medium'
            }`}
          >
            <AlertCircle className="w-[18px] h-[18px]" />
            <span className="truncate max-w-full px-1 tabular-nums">
              İstenen ({totalDirectCount})
            </span>
          </button>

          <button
            type="button"
            onClick={() => updateProviderState(activeProvider, { activeTab: 'important' })}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] transition-colors cursor-pointer ${
              currentState.activeTab === 'important'
                ? 'text-[#FCB900] font-bold'
                : 'text-[#CFE2CC] font-medium'
            }`}
          >
            <ListChecks className="w-[18px] h-[18px]" />
            <span className="truncate max-w-full px-1 tabular-nums">
              Önemli ({totalImportantCount})
            </span>
          </button>

          <button
            type="button"
            onClick={() => updateProviderState(activeProvider, { activeTab: 'irrelevant' })}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] transition-colors cursor-pointer ${
              currentState.activeTab === 'irrelevant'
                ? 'text-[#FCB900] font-bold'
                : 'text-[#CFE2CC] font-medium'
            }`}
          >
            <FolderInput className="w-[18px] h-[18px]" />
            <span className="truncate max-w-full px-1 tabular-nums">
              Klasör ({totalIrrelevantCount})
            </span>
          </button>
        </div>
      </nav>

      {/* Email Detail Drawer */}
      <EmailDetailDrawer
        email={selectedDetail?.email || null}
        provider={selectedDetail?.provider || activeProvider}
        gmailToken={gmailAccount?.token}
        onClose={() => {
          if (selectedDetail?.email.analysis.isCritical) {
            acknowledgeCriticalAlerts(selectedDetail.provider, [selectedDetail.email.id]);
          }
          setSelectedDetail(null);
        }}
        onRequestMarkRead={(email) =>
          void executeMailAction(selectedDetail?.provider || activeProvider, {
            type: 'mark_read',
            emails: [email],
          })
        }
        isMarkingRead={selectedDetail ? markingReadIds.includes(selectedDetail.email.id) : false}
        onTeachImportant={(email) => void handleTeachImportant(email)}
        isLearnedVip={selectedDetail ? isSenderVip(selectedDetail.email) : false}
      />

      {/* Embedded Mail-Only Gemini AI Assistant Drawer */}
      <MailAssistantDrawer
        open={assistantOpen}
        onClose={() => setAssistantOpen(false)}
        outlookEmails={providerStates.outlook.emails}
        gmailEmails={providerStates.gmail.emails}
        profile={aiProfile}
        gmailToken={gmailAccount?.token}
        onProfileUpdated={updateAiProfile}
        onOpenEmail={(targetProvider, email) => {
          onSelectProvider(targetProvider);
          setSelectedDetail({ provider: targetProvider, email });
          setAssistantOpen(false);
        }}
      />

      {/* Critical Mail Notification On/Off Toggles Modal */}
      <NotificationSettingsModal
        open={notifModalOpen}
        settings={notifSettings}
        permissionState={permissionState}
        onClose={() => setNotifModalOpen(false)}
        onUpdateSettings={updateNotifSettings}
        onToggleDesktopPush={() => void handleToggleDesktopPush()}
        onSendTestNotification={() => {
          triggerCriticalMailAlerts(activeProvider, currentState.emails, true);
          updateProviderState(activeProvider, {
            actionSuccessMessage: 'Çok önemli e-posta test bildirimi gönderildi.',
          });
        }}
      />

      {/* Explicit Confirmation Modal for Outlook/Gmail Mutations */}
      <MarkReadConfirmModal
        action={pendingAction?.action || null}
        provider={pendingAction?.provider || activeProvider}
        isSubmitting={isExecutingAction}
        onConfirm={() => void handleConfirmPendingAction()}
        onCancel={() => setPendingAction(null)}
      />
    </div>
  );
}
