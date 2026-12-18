import { Bell, BellRing, Clock, MonitorSmartphone, Volume2, X } from 'lucide-react';
import type { NotificationSettings } from '../types/mail';

interface NotificationSettingsModalProps {
  open: boolean;
  settings: NotificationSettings;
  permissionState: NotificationPermission | 'unsupported';
  onClose: () => void;
  onUpdateSettings: (next: NotificationSettings) => void;
  onToggleDesktopPush: () => void;
  onSendTestNotification: () => void;
}

interface SwitchRowProps {
  id: string;
  icon: React.ReactNode;
  title: string;
  description: string;
  checked: boolean;
  onToggle: () => void;
  disabled?: boolean;
}

function SwitchRow({
  id,
  icon,
  title,
  description,
  checked,
  onToggle,
  disabled = false,
}: SwitchRowProps) {
  return (
    <div className="flex items-center justify-between gap-4 py-3.5">
      <div className="flex items-start gap-3 min-w-0">
        <div
          className={`mt-0.5 flex h-9 w-9 shrink-0 items-center justify-center rounded-lg ${
            checked ? 'bg-[#F0FDF4] text-[#296D20]' : 'bg-[#F4F5F4] text-[#5B5B5B]'
          }`}
        >
          {icon}
        </div>
        <div className="min-w-0">
          <label
            htmlFor={id}
            className="block text-sm font-semibold text-[#222222] cursor-pointer"
          >
            {title}
          </label>
          <p className="text-xs text-[#5B5B5B] mt-0.5 leading-relaxed">{description}</p>
        </div>
      </div>

      <button
        id={id}
        type="button"
        role="switch"
        aria-checked={checked}
        disabled={disabled}
        onClick={onToggle}
        className={`relative inline-flex h-7 w-12 shrink-0 items-center rounded-full transition-colors cursor-pointer disabled:opacity-50 focus:outline-none focus:ring-2 focus:ring-[#009640] focus:ring-offset-2 ${
          checked ? 'bg-[#296D20]' : 'bg-[#CBD5CB]'
        }`}
      >
        <span className="sr-only">{title}</span>
        <span
          className={`inline-block h-5 w-5 transform rounded-full bg-white shadow-xs transition-transform ${
            checked ? 'translate-x-6' : 'translate-x-1'
          }`}
        />
      </button>
    </div>
  );
}

export function NotificationSettingsModal({
  open,
  settings,
  permissionState,
  onClose,
  onUpdateSettings,
  onToggleDesktopPush,
  onSendTestNotification,
}: NotificationSettingsModalProps) {
  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#183B14]/45 px-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="notif-settings-title"
    >
      <div className="w-full max-w-lg rounded-2xl border border-[#E1E5E1] bg-white shadow-xl overflow-hidden">
        <div className="flex items-start justify-between gap-4 border-b border-[#EAECEA] px-6 py-4 bg-[#F7F9F7]">
          <div className="flex items-center gap-3">
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#296D20] text-[#FCB900]">
              <BellRing className="h-4 w-4" />
            </div>
            <div>
              <h2
                id="notif-settings-title"
                className="font-display text-base font-bold text-[#222222]"
              >
                Çok Önemli Mail Bildirim Ayarları
              </h2>
              <p className="text-xs text-[#5B5B5B] mt-0.5">
                Kritik ve acil e-postalar için uyarıları tek dokunuşla açıp kapatın.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Kapat"
            className="rounded-lg p-1.5 text-[#5B5B5B] hover:bg-[#EAECEA] hover:text-[#222222] transition-colors cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="px-6 py-2 divide-y divide-[#EAECEA]">
          <SwitchRow
            id="switch-critical-inapp"
            icon={<BellRing className="w-4 h-4" />}
            title="Çok Önemli Mail Bildirimleri"
            description="Acil karar, onay veya VIP gönderenlerden gelen çok önemli iletiler için üstte anlık uyarı bandı gösterir."
            checked={settings.criticalInAppEnabled}
            onToggle={() =>
              onUpdateSettings({
                ...settings,
                criticalInAppEnabled: !settings.criticalInAppEnabled,
              })
            }
          />

          <SwitchRow
            id="switch-critical-sound"
            icon={<Volume2 className="w-4 h-4" />}
            title="Çok Önemli Mail Sesli Uyarısı"
            description="Yeni bir çok önemli e-posta tespit edildiğinde hafif kurumsal bildirim sesi çalar."
            checked={settings.criticalSoundEnabled}
            onToggle={() =>
              onUpdateSettings({
                ...settings,
                criticalSoundEnabled: !settings.criticalSoundEnabled,
              })
            }
          />

          <SwitchRow
            id="switch-desktop-push"
            icon={<MonitorSmartphone className="w-4 h-4" />}
            title="Masaüstü / Mobil Sistem Bildirimi"
            description={
              permissionState === 'denied'
                ? 'Tarayıcı bildirim izni engellenmiş. Site ayarlarından izin vermeniz gerekir.'
                : permissionState === 'unsupported'
                  ? 'Bu tarayıcı sistem bildirimlerini desteklemiyor.'
                  : 'Uygulama arka plandayken dahi çok önemli maillerde cihaz bildirimi gönderir.'
            }
            checked={settings.desktopPushEnabled}
            disabled={permissionState === 'unsupported'}
            onToggle={onToggleDesktopPush}
          />

          <SwitchRow
            id="switch-auto-check"
            icon={<Clock className="w-4 h-4" />}
            title="Otomatik Yeni Mail Kontrolü (3 dk)"
            description="Uygulama açıkken gelen kutularınızı 3 dakikada bir sessizce tarayıp yeni çok önemli mailleri yakalar."
            checked={settings.autoCheckEnabled}
            onToggle={() =>
              onUpdateSettings({
                ...settings,
                autoCheckEnabled: !settings.autoCheckEnabled,
              })
            }
          />
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-[#EAECEA] px-6 py-4 bg-[#F7F9F7]">
          <button
            type="button"
            onClick={onSendTestNotification}
            className="inline-flex items-center gap-2 px-3.5 min-h-[40px] text-xs font-bold text-[#183B14] bg-[#FCB900] hover:bg-[#F5B000] rounded-lg transition-colors whitespace-nowrap cursor-pointer"
          >
            <Bell className="w-3.5 h-3.5" />
            <span>Test Bildirimi Gönder</span>
          </button>

          <button
            type="button"
            onClick={onClose}
            className="px-5 min-h-[40px] text-xs font-bold text-white bg-[#296D20] hover:bg-[#009640] rounded-lg transition-colors whitespace-nowrap cursor-pointer"
          >
            Tamam
          </button>
        </div>
      </div>
    </div>
  );
}
