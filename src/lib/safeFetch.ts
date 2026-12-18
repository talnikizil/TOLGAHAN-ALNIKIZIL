export async function parseJsonSafe<T>(res: Response, fallbackError: string): Promise<T> {
  const rawText = await res.text();
  const trimmed = rawText.trim();

  if (!trimmed) {
    if (!res.ok) {
      throw new Error(`${fallbackError} (HTTP ${res.status})`);
    }
    return {} as T;
  }

  // Catch HTML gateway/timeout/fallback pages cleanly instead of letting JSON.parse crash
  if (trimmed.startsWith('<') || trimmed.toLowerCase().startsWith('<!doctype')) {
    if (res.status === 502 || res.status === 503 || res.status === 504) {
      throw new Error(
        `Sunucu geçici olarak yanıt veremedi (${res.status}). Lütfen Yenile butonuna basarak tekrar deneyin.`
      );
    }
    throw new Error(
      `Sunucudan beklenen veri formatı yerine sayfa yanıtı alındı (${res.status || 'bağlantı hatası'}). Lütfen tekrar deneyin.`
    );
  }

  try {
    return JSON.parse(trimmed) as T;
  } catch {
    throw new Error(
      res.ok
        ? 'Sunucudan gelen yanıt okunamadı. Lütfen tekrar deneyin.'
        : `${fallbackError} (HTTP ${res.status})`
    );
  }
}
