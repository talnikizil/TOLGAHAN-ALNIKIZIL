import { useState } from 'react';
import { Download, Share, Smartphone, X } from 'lucide-react';
import { usePWAInstall } from '../hooks/usePWAInstall';

interface PWAInstallButtonProps {
  variant?: 'header' | 'sidebar';
}

export function PWAInstallButton({ variant = 'header' }: PWAInstallButtonProps) {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showIOSGuide, setShowIOSGuide] = useState(false);

  if (isInstalled) {
    return null;
  }

  if (isInstallable) {
    return (
      <button
        type="button"
        onClick={() => void install()}
        className={
          variant === 'sidebar'
            ? 'w-full flex items-center justify-center gap-2 px-3 py-2.5 min-h-[44px] text-xs font-bold text-[#183B14] bg-[#FCB900] border border-[#E0A500] rounded-lg hover:bg-[#FFD033] transition-colors cursor-pointer'
            : 'inline-flex items-center gap-2 px-3.5 py-2 min-h-[40px] text-xs font-bold text-[#1E5319] bg-[#F0FDF4] border border-[#009640]/35 rounded-lg hover:bg-[#DCFCE7] transition-colors whitespace-nowrap shrink-0 cursor-pointer'
        }
      >
        <Download className="w-3.5 h-3.5 shrink-0" />
        <span>Cihaza Yükle</span>
      </button>
    );
  }

  if (isIOS) {
    return (
      <>
        <button
          type="button"
          onClick={() => setShowIOSGuide(true)}
          className={
            variant === 'sidebar'
              ? 'w-full flex items-center justify-center gap-2 px-3 py-2.5 min-h-[44px] text-xs font-semibold text-[#EEF5ED] bg-[#266320] border border-[#367E2D] rounded-lg hover:bg-[#2F7527] transition-colors cursor-pointer'
              : 'inline-flex items-center gap-2 px-3.5 py-2 min-h-[40px] text-xs font-semibold text-[#222222] bg-white border border-[#D1D5D1] rounded-lg hover:bg-[#F4F7F4] transition-colors whitespace-nowrap shrink-0 cursor-pointer'
          }
        >
          <Smartphone className="w-3.5 h-3.5 shrink-0" />
          <span>iPhone&apos;a Ekle</span>
        </button>

        {showIOSGuide && (
          <div
            className="fixed inset-0 z-50 flex items-center justify-center bg-[#183B14]/55 px-4"
            role="dialog"
            aria-modal="true"
            aria-labelledby="ios-install-title"
          >
            <div className="w-full max-w-sm rounded-2xl border border-[#DCE2DC] bg-white p-6 shadow-xl">
              <div className="flex items-start justify-between gap-3">
                <h3
                  id="ios-install-title"
                  className="font-display text-lg font-bold text-[#222222]"
                >
                  iPhone / iPad Ana Ekranına Ekle
                </h3>
                <button
                  type="button"
                  onClick={() => setShowIOSGuide(false)}
                  aria-label="Kapat"
                  className="p-1.5 rounded-lg text-[#5B5B5B] hover:bg-[#F4F5F4] hover:text-[#222222] cursor-pointer"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <ol className="mt-4 space-y-3 text-sm text-[#323232] leading-relaxed">
                <li className="flex items-start gap-2.5">
                  <span className="font-mono text-xs font-bold text-[#296D20] mt-0.5">1.</span>
                  <span>
                    Safari araç çubuğundaki{' '}
                    <strong className="inline-flex items-center gap-1 font-semibold text-[#222222]">
                      <Share className="w-3.5 h-3.5" /> Paylaş
                    </strong>{' '}
                    düğmesine dokunun.
                  </span>
                </li>
                <li className="flex items-start gap-2.5">
                  <span className="font-mono text-xs font-bold text-[#296D20] mt-0.5">2.</span>
                  <span>
                    Aşağı kaydırıp{' '}
                    <strong className="font-semibold text-[#222222]">Ana Ekrana Ekle</strong>{' '}
                    seçeneğine dokunun.
                  </span>
                </li>
                <li className="flex items-start gap-2.5">
                  <span className="font-mono text-xs font-bold text-[#296D20] mt-0.5">3.</span>
                  <span>
                    Sağ üstten <strong className="font-semibold text-[#222222]">Ekle</strong>{' '}
                    diyerek uygulama gibi başlatın.
                  </span>
                </li>
              </ol>
              <button
                type="button"
                onClick={() => setShowIOSGuide(false)}
                className="mt-5 w-full min-h-[44px] rounded-xl bg-[#296D20] text-sm font-bold text-white hover:bg-[#009640] transition-colors cursor-pointer"
              >
                Anladım
              </button>
            </div>
          </div>
        )}
      </>
    );
  }

  return null;
}
