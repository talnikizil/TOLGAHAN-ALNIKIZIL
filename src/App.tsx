import { useCallback, useEffect, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import { Loader2 } from 'lucide-react';
import {
  clearAccessToken,
  formatFirebaseAuthError,
  googleSignIn,
  initAuth,
  logout as googleLogout,
} from './lib/auth';
import { isTrustedOAuthOrigin } from './lib/oauthOrigin';
import { parseJsonSafe } from './lib/safeFetch';
import { SignedOutLanding } from './components/SignedOutLanding';
import { AuthenticatedWorkspace } from './components/AuthenticatedWorkspace';
import { OfflineIndicator } from './components/OfflineIndicator';
import type { MailProvider } from './types/mail';

export interface ConnectedOutlookAccount {
  userEmail: string;
  displayName: string;
}

export interface ConnectedGmailAccount {
  user: User;
  token: string;
  userEmail: string;
  displayName: string;
  needsReconnect?: boolean;
}

export default function App() {
  const [isCheckingAuth, setIsCheckingAuth] = useState(true);
  const [selectedProvider, setSelectedProvider] = useState<MailProvider>('outlook');
  const [outlookConfigured, setOutlookConfigured] = useState<boolean | null>(null);

  // Simultaneous Gmail + Outlook states
  const [gmailAccount, setGmailAccount] = useState<ConnectedGmailAccount | null>(null);
  const [isLoggingInGmail, setIsLoggingInGmail] = useState(false);

  const [outlookAccount, setOutlookAccount] = useState<ConnectedOutlookAccount | null>(null);
  const [isLoggingInOutlook, setIsLoggingInOutlook] = useState(false);

  const [authNotice, setAuthNotice] = useState<string | null>(null);

  const popupRef = useRef<Window | null>(null);
  const pollTimerRef = useRef<number | null>(null);

  const stopPolling = useCallback(() => {
    if (pollTimerRef.current !== null) {
      window.clearInterval(pollTimerRef.current);
      pollTimerRef.current = null;
    }
  }, []);

  const checkOutlookStatus = useCallback(async (selectOnSuccess = false): Promise<boolean> => {
    try {
      const res = await fetch('/api/auth/status', { credentials: 'include' });
      if (!res.ok) return false;
      const data = await parseJsonSafe<{
        connected: boolean;
        userEmail?: string;
        displayName?: string;
      }>(res, 'Oturum durumu alınamadı.');
      if (data.connected) {
        setOutlookAccount({
          userEmail: data.userEmail || '',
          displayName: data.displayName || 'Outlook Hesabı',
        });
        if (selectOnSuccess) {
          setSelectedProvider('outlook');
        }
        return true;
      }
    } catch {
      // Ignore transient auth check error
    }
    return false;
  }, []);

  useEffect(() => {
    let mounted = true;
    let gmailDone = false;
    let outlookDone = false;

    const finishCheckIfReady = () => {
      if (mounted && gmailDone && outlookDone) {
        setIsCheckingAuth(false);
      }
    };

    fetch('/api/auth/config-status')
      .then((res) =>
        res.ok
          ? parseJsonSafe<{ outlookConfigured?: boolean }>(res, 'Yapılandırma okunamadı.')
          : null
      )
      .then((data: { outlookConfigured?: boolean } | null) => {
        if (mounted && data) {
          setOutlookConfigured(Boolean(data.outlookConfigured));
        }
      })
      .catch(() => {
        // Non-fatal config check
      });

    void checkOutlookStatus(false).then((connected) => {
      if (mounted && connected) {
        setSelectedProvider('outlook');
      }
      outlookDone = true;
      finishCheckIfReady();
    });

    const unsubscribe = initAuth(
      (signedInUser, accessToken) => {
        if (!mounted) return;
        setGmailAccount({
          user: signedInUser,
          token: accessToken,
          userEmail: signedInUser.email || '',
          displayName: signedInUser.displayName || 'Gmail Hesabı',
          needsReconnect: false,
        });
        setSelectedProvider((prev) => (prev === 'outlook' ? prev : 'gmail'));
        setIsLoggingInGmail(false);
        gmailDone = true;
        finishCheckIfReady();
      },
      (rememberedUser) => {
        if (!mounted) return;
        setGmailAccount({
          user: rememberedUser,
          token: '',
          userEmail: rememberedUser.email || '',
          displayName: rememberedUser.displayName || 'Gmail Hesabı',
          needsReconnect: true,
        });
        setSelectedProvider((prev) => (prev === 'outlook' ? prev : 'gmail'));
        setIsLoggingInGmail(false);
        gmailDone = true;
        finishCheckIfReady();
      },
      () => {
        if (!mounted) return;
        setGmailAccount(null);
        gmailDone = true;
        finishCheckIfReady();
      },
      (redirectError) => {
        if (!mounted) return;
        setIsLoggingInGmail(false);
        setAuthNotice(redirectError);
        gmailDone = true;
        finishCheckIfReady();
      }
    );

    return () => {
      mounted = false;
      unsubscribe();
    };
  }, [checkOutlookStatus]);

  // Keep selectedProvider pointed to an active account if only one is connected
  useEffect(() => {
    if (selectedProvider === 'outlook' && !outlookAccount && gmailAccount) {
      setSelectedProvider('gmail');
    } else if (selectedProvider === 'gmail' && !gmailAccount && outlookAccount) {
      setSelectedProvider('outlook');
    }
  }, [selectedProvider, outlookAccount, gmailAccount]);

  useEffect(() => {
    const handleMessage = (event: MessageEvent) => {
      if (!isTrustedOAuthOrigin(event.origin)) return;
      if (!popupRef.current || event.source !== popupRef.current) return;

      if (event.data?.type === 'OAUTH_AUTH_SUCCESS') {
        stopPolling();
        popupRef.current = null;
        setIsLoggingInOutlook(false);
        setAuthNotice(null);
        void checkOutlookStatus(true);
      } else if (event.data?.type === 'OAUTH_AUTH_ERROR') {
        stopPolling();
        popupRef.current = null;
        setIsLoggingInOutlook(false);
        setAuthNotice(
          typeof event.data.error === 'string' && event.data.error
            ? event.data.error
            : 'Outlook kimlik doğrulaması tamamlanamadı.'
        );
      }
    };

    window.addEventListener('message', handleMessage);
    return () => {
      window.removeEventListener('message', handleMessage);
      stopPolling();
    };
  }, [checkOutlookStatus, stopPolling]);

  const handleOutlookLogin = async () => {
    if (outlookConfigured === false) {
      setAuthNotice(
        'Outlook bağlantısı için önce Settings > Secrets panelinden MICROSOFT_CLIENT_ID ve MICROSOFT_CLIENT_SECRET bilgilerini eklemelisiniz.'
      );
      return;
    }

    setIsLoggingInOutlook(true);
    setAuthNotice(null);

    const popup = window.open('about:blank', 'oauth_popup', 'width=600,height=700');
    if (!popup) {
      setIsLoggingInOutlook(false);
      setAuthNotice(
        'Açılır pencere tarayıcı tarafından engellendi. Lütfen bu site için açılır pencerelere izin verin.'
      );
      return;
    }

    try {
      const response = await fetch('/api/auth/url', { credentials: 'include' });
      const data = await parseJsonSafe<{
        url?: string;
        error?: string;
      }>(response, 'Outlook yetkilendirme adresi alınamadı.');

      if (!response.ok || !data.url) {
        popup.close();
        throw new Error(data.error || 'Outlook yetkilendirme adresi alınamadı.');
      }

      popup.location.href = data.url;
      popupRef.current = popup;
      stopPolling();
      pollTimerRef.current = window.setInterval(async () => {
        if (!popup.closed) return;
        stopPolling();
        popupRef.current = null;
        setIsLoggingInOutlook(false);
        await checkOutlookStatus(true);
      }, 500);
    } catch (err: unknown) {
      if (!popup.closed) {
        popup.close();
      }
      setIsLoggingInOutlook(false);
      setAuthNotice(
        err instanceof Error ? err.message : 'Outlook bağlantısı başlatılırken bir hata oluştu.'
      );
    }
  };

  const handleGmailLogin = async (forceConsent = false) => {
    setIsLoggingInGmail(true);
    setAuthNotice(null);
    try {
      const result = await googleSignIn({
        forceConsent,
        loginHint: forceConsent ? undefined : gmailAccount?.userEmail || undefined,
      });
      if (!result) {
        // Top-level redirect sign-in initiated (mobile/standalone fallback)
        return;
      }
      setGmailAccount({
        user: result.user,
        token: result.accessToken,
        userEmail: result.user.email || '',
        displayName: result.user.displayName || 'Gmail Hesabı',
        needsReconnect: false,
      });
      setSelectedProvider('gmail');
    } catch (err) {
      console.error('Gmail login failed:', err);
      setAuthNotice(formatFirebaseAuthError(err));
    } finally {
      setIsLoggingInGmail(false);
    }
  };

  const handleDisconnectProvider = async (provider: MailProvider) => {
    if (provider === 'outlook') {
      try {
        await fetch('/api/auth/logout', {
          method: 'POST',
          credentials: 'include',
        });
      } catch {
        // Ignore network error on logout
      }
      setOutlookAccount(null);
      if (gmailAccount) {
        setSelectedProvider('gmail');
      }
    } else {
      await googleLogout();
      setGmailAccount(null);
      if (outlookAccount) {
        setSelectedProvider('outlook');
      }
    }
    setAuthNotice(null);
  };

  const handleAuthExpired = (provider: MailProvider, message?: string) => {
    if (provider === 'outlook') {
      setOutlookAccount(null);
      if (gmailAccount) {
        setSelectedProvider('gmail');
      }
      setAuthNotice(
        message || 'Outlook oturumunuzun süresi doldu. Devam etmek için tekrar bağlanın.'
      );
    } else {
      clearAccessToken();
      setGmailAccount((prev) => (prev ? { ...prev, token: '', needsReconnect: true } : null));
      if (message) {
        setAuthNotice(message);
      }
    }
  };

  if (isCheckingAuth) {
    return (
      <div className="min-h-[100dvh] bg-[#F4F5F4] flex items-center justify-center px-6">
        <div className="flex items-center gap-3 text-sm font-medium text-[#222222]">
          <Loader2 className="w-5 h-5 animate-spin text-[#009640]" />
          <span>Oturum durumu kontrol ediliyor...</span>
        </div>
        <OfflineIndicator />
      </div>
    );
  }

  if (!outlookAccount && !gmailAccount) {
    return (
      <>
        <SignedOutLanding
          outlookConfigured={outlookConfigured}
          onSignInOutlook={() => void handleOutlookLogin()}
          isSigningInOutlook={isLoggingInOutlook}
          onSignInGmail={() => void handleGmailLogin()}
          isSigningInGmail={isLoggingInGmail}
          notice={authNotice}
        />
        <OfflineIndicator />
      </>
    );
  }

  return (
    <>
      <AuthenticatedWorkspace
        outlookAccount={outlookAccount}
        gmailAccount={gmailAccount}
        activeProvider={selectedProvider}
        onSelectProvider={setSelectedProvider}
        onConnectOutlook={() => void handleOutlookLogin()}
        isConnectingOutlook={isLoggingInOutlook}
        onConnectGmail={() => void handleGmailLogin(false)}
        onReconnectGmailConsent={() => void handleGmailLogin(true)}
        isConnectingGmail={isLoggingInGmail}
        onDisconnectProvider={(provider) => void handleDisconnectProvider(provider)}
        onAuthExpired={handleAuthExpired}
        authNotice={authNotice}
        onDismissAuthNotice={() => setAuthNotice(null)}
      />
      <OfflineIndicator />
    </>
  );
}
