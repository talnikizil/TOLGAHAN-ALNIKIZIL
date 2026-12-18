import { WifiOff } from 'lucide-react';
import { useOnlineStatus } from '../hooks/useOnlineStatus';

export function OfflineIndicator() {
  const isOnline = useOnlineStatus();

  if (isOnline) return null;

  return (
    <div
      role="status"
      className="fixed bottom-20 lg:bottom-4 left-4 right-4 sm:right-auto z-50 flex items-center gap-2.5 rounded-xl border border-amber-300 bg-amber-50 px-4 py-2.5 text-xs font-medium text-amber-950 shadow-lg"
    >
      <WifiOff className="w-4 h-4 text-amber-700 shrink-0" />
      <span>Çevrimdışı mod — Yeni posta taramak için internet bağlantısı gereklidir.</span>
    </div>
  );
}
