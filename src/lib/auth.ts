import { initializeApp } from 'firebase/app';
import {
  getAuth,
  getRedirectResult,
  GoogleAuthProvider,
  onAuthStateChanged,
  signInWithPopup,
  signInWithRedirect,
  type User,
} from 'firebase/auth';
import firebaseConfig from '../../firebase-applet-config.json';

export const SCOPES = ['https://www.googleapis.com/auth/gmail.modify'];

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);

function createGoogleProvider(options?: {
  forceConsent?: boolean;
  loginHint?: string;
}): GoogleAuthProvider {
  const provider = new GoogleAuthProvider();
  for (const scope of SCOPES) {
    provider.addScope(scope);
  }
  const params: Record<string, string> = {
    include_granted_scopes: 'true',
  };
  const hintEmail = options?.loginHint || auth.currentUser?.email || '';
  if (options?.forceConsent) {
    params['prompt'] = 'consent select_account';
  } else if (hintEmail) {
    params['login_hint'] = hintEmail;
  } else {
    params['prompt'] = 'select_account';
  }
  provider.setCustomParameters(params);
  return provider;
}

let isSigningIn = false;
let cachedAccessToken: string | null = null;

function isTopLevelWindow(): boolean {
  try {
    return window.self === window.top;
  } catch {
    return false;
  }
}

export async function persistServerGmailSession(
  accessToken: string,
  expiresInSec = 3300
): Promise<void> {
  if (!accessToken) return;
  try {
    await fetch('/api/gmail/session', {
      method: 'POST',
      credentials: 'include',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${accessToken}`,
      },
      body: JSON.stringify({ expiresInSec }),
    });
  } catch {
    // Non-fatal if browser blocks cookies or offline
  }
}

export async function fetchServerGmailSession(expectedEmail?: string | null): Promise<{
  accessToken: string;
  userEmail: string;
  expiresAt: number;
} | null> {
  try {
    const res = await fetch('/api/gmail/session', {
      credentials: 'include',
      cache: 'no-store',
    });
    if (!res.ok) return null;
    const data = (await res.json()) as {
      connected?: boolean;
      accessToken?: string;
      userEmail?: string;
      expiresAt?: number;
    };
    if (!data.connected || !data.accessToken) return null;
    if (
      expectedEmail &&
      data.userEmail &&
      expectedEmail.trim().toLowerCase() !== data.userEmail.trim().toLowerCase()
    ) {
      return null;
    }
    return {
      accessToken: data.accessToken,
      userEmail: data.userEmail || expectedEmail || '',
      expiresAt: Number(data.expiresAt || 0),
    };
  } catch {
    return null;
  }
}

export async function clearServerGmailSession(): Promise<void> {
  try {
    await fetch('/api/gmail/logout', {
      method: 'POST',
      credentials: 'include',
    });
  } catch {
    // Ignore network error during logout
  }
}

export const initAuth = (
  onAuthSuccess?: (user: User, token: string) => void,
  onAuthNeedsRefresh?: (user: User) => void,
  onAuthFailure?: () => void,
  onRedirectError?: (message: string) => void
) => {
  let cancelled = false;
  let redirectChecked = false;

  // Handle redirect sign-in result once if returning from standalone/mobile redirect flow
  const redirectPromise = getRedirectResult(auth)
    .then(async (result) => {
      redirectChecked = true;
      if (cancelled || !result) return result;
      const credential = GoogleAuthProvider.credentialFromResult(result);
      if (credential?.accessToken) {
        cachedAccessToken = credential.accessToken;
        await persistServerGmailSession(cachedAccessToken);
        if (!cancelled) {
          onAuthSuccess?.(result.user, cachedAccessToken);
        }
      } else {
        onRedirectError?.(
          'Google yönlendirmesinden Gmail erişim anahtarı alınamadı. Lütfen izin kutucuğunu işaretleyerek tekrar deneyin.'
        );
      }
      return result;
    })
    .catch((err) => {
      redirectChecked = true;
      if (cancelled) return null;
      console.error('Google redirect auth failed:', err);
      onRedirectError?.(formatFirebaseAuthError(err));
      return null;
    });

  const unsubscribe = onAuthStateChanged(auth, (user: User | null) => {
    if (cancelled) return;
    if (!user) {
      cachedAccessToken = null;
      onAuthFailure?.();
      return;
    }

    if (cachedAccessToken) {
      onAuthSuccess?.(user, cachedAccessToken);
      return;
    }

    if (isSigningIn) return;

    const restoreSessionForUser = async () => {
      if (!redirectChecked) {
        const res = await redirectPromise;
        if (cancelled || cachedAccessToken || isSigningIn || res) return;
      }
      const restored = await fetchServerGmailSession(user.email);
      if (cancelled || isSigningIn) return;
      if (restored?.accessToken) {
        cachedAccessToken = restored.accessToken;
        onAuthSuccess?.(user, cachedAccessToken);
      } else {
        cachedAccessToken = null;
        onAuthNeedsRefresh?.(user);
      }
    };

    void restoreSessionForUser();
  });

  return () => {
    cancelled = true;
    unsubscribe();
  };
};

export const googleSignIn = async (options?: {
  forceConsent?: boolean;
  loginHint?: string;
}): Promise<{ user: User; accessToken: string } | null> => {
  const provider = createGoogleProvider({
    forceConsent: Boolean(options?.forceConsent),
    loginHint: options?.loginHint,
  });
  try {
    isSigningIn = true;
    const result = await signInWithPopup(auth, provider);
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error(
        'Google erişim anahtarı alınamadı. İzin ekranında Gmail erişim kutucuğunu işaretlediğinizden emin olun.'
      );
    }
    cachedAccessToken = credential.accessToken;
    await persistServerGmailSession(cachedAccessToken);
    return { user: result.user, accessToken: cachedAccessToken };
  } catch (err: unknown) {
    const code =
      typeof err === 'object' && err !== null && 'code' in err
        ? String((err as { code?: unknown }).code || '')
        : '';

    // In standalone mobile PWA / top-level mobile browsers where popups are blocked,
    // safely fall back to redirect sign-in (only when not inside an iframe).
    if (
      (code === 'auth/popup-blocked' ||
        code === 'auth/operation-not-supported-in-this-environment') &&
      isTopLevelWindow()
    ) {
      await signInWithRedirect(auth, provider);
      return null;
    }

    throw err;
  } finally {
    isSigningIn = false;
  }
};

export function formatFirebaseAuthError(err: unknown): string {
  const code =
    typeof err === 'object' && err !== null && 'code' in err
      ? String((err as { code?: unknown }).code || '')
      : '';
  const rawMessage = err instanceof Error ? err.message : '';

  switch (code) {
    case 'auth/popup-closed-by-user':
      return 'Google giriş penceresi tamamlanmadan kapatıldı. Lütfen tekrar deneyin.';
    case 'auth/cancelled-popup-request':
      return 'Önceki giriş isteği iptal edildi. Lütfen tekrar Google ile Giriş Yap butonuna basın.';
    case 'auth/popup-blocked':
      return 'Açılır pencere tarayıcı tarafından engellendi. Lütfen tarayıcı ayarlarından açılır pencerelere izin verip tekrar deneyin.';
    case 'auth/unauthorized-domain':
      return `Bu alan adı (${window.location.hostname}) Google/Firebase yetkili alan adları listesinde değil (auth/unauthorized-domain).`;
    case 'auth/operation-not-allowed':
      return 'Google ile giriş sağlayıcısı henüz etkinleştirilmemiş (auth/operation-not-allowed).';
    case 'auth/network-request-failed':
      return 'Google kimlik sunucusuna ulaşılamadı. İnternet bağlantınızı kontrol edip tekrar deneyin.';
    case 'auth/internal-error':
      return 'Google giriş penceresi başlatılırken tarayıcı kaynaklı bir hata oluştu (auth/internal-error). Üçüncü taraf çerezlerin veya açılır pencerelerin engellenmediğinden emin olun.';
    default:
      if (code) {
        return `Google bağlantısı kurulamadı (${code}). ${rawMessage}`.trim();
      }
      return (
        rawMessage ||
        'Google ile giriş tamamlanamadı. Lütfen açılır pencerelere izin verip tekrar deneyin.'
      );
  }
}

export const getAccessToken = (): string | null => {
  return cachedAccessToken;
};

export const clearAccessToken = (): void => {
  cachedAccessToken = null;
  void clearServerGmailSession();
};

export const logout = async (): Promise<void> => {
  cachedAccessToken = null;
  await clearServerGmailSession();
  await auth.signOut();
};
