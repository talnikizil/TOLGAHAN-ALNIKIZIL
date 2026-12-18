import { CheckCircle2, FolderInput, Inbox, ListChecks, ShieldCheck } from 'lucide-react';
import { PWAInstallButton } from './PWAInstallButton';

interface SignedOutLandingProps {
  outlookConfigured: boolean | null;
  onSignInOutlook: () => void;
  isSigningInOutlook: boolean;
  onSignInGmail: () => void;
  isSigningInGmail: boolean;
  notice: string | null;
}

export function SignedOutLanding({
  outlookConfigured,
  onSignInOutlook,
  isSigningInOutlook,
  onSignInGmail,
  isSigningInGmail,
  notice,
}: SignedOutLandingProps) {
  const callbackUrl =
    typeof window !== 'undefined' ? `${window.location.origin}/auth/callback` : '/auth/callback';

  const isBusy = isSigningInOutlook || isSigningInGmail;

  return (
    <div className="min-h-[100dvh] bg-[#F4F5F4] text-[#222222] flex flex-col">
      {/* Crisp white corporate top bar inspired by Elita Gida & Sunar Misir */}
      <header className="w-full bg-white text-[#222222] border-b border-[#E1E5E1] pt-safe">
        <div className="max-w-6xl mx-auto px-4 sm:px-8 py-3.5 flex items-center justify-between gap-8">
          <div className="flex items-center gap-2.5 shrink-0">
            <svg
              width="28"
              height="28"
              viewBox="0 0 36 36"
              fill="none"
              xmlns="http://www.w3.org/2000/svg"
              aria-hidden="true"
              className="shrink-0"
            >
              <rect width="36" height="36" rx="9" fill="#296D20" />
              <path
                d="M11 24C11 16.5 16.2 11.5 24.5 11C24.5 19.2 19.5 24 11 24Z"
                fill="#009640"
              />
              <circle cx="23.5" cy="22.5" r="4" fill="#FCB900" />
            </svg>
            <span className="font-display text-lg font-bold tracking-tight text-[#296D20] whitespace-nowrap shrink-0">
              Posta Özeti
            </span>
          </div>
          <div className="hidden md:flex items-center gap-6 text-sm font-semibold text-[#444444]">
            <span className="whitespace-nowrap shrink-0">Yönetici Özeti</span>
            <span className="whitespace-nowrap shrink-0">Outlook &amp; Gmail</span>
            <span className="whitespace-nowrap shrink-0">Akıllı Klasörleme</span>
          </div>
          <button
            type="button"
            onClick={onSignInGmail}
            disabled={isBusy}
            className="px-4 min-h-[40px] text-xs font-bold text-white bg-[#296D20] hover:bg-[#009640] rounded-lg transition-colors whitespace-nowrap shrink-0 disabled:opacity-60 cursor-pointer"
          >
            {isSigningInGmail ? 'Bağlanıyor...' : 'Hızlı Başla'}
          </button>
        </div>
      </header>

      <main className="flex-1 flex items-center justify-center px-4 sm:px-8 py-8 sm:py-12 pb-safe">
        <div className="w-full max-w-5xl grid grid-cols-1 lg:grid-cols-12 gap-6 items-stretch">
          <section className="lg:col-span-7 bg-white border border-[#E1E5E1] rounded-2xl p-6 sm:p-9 flex flex-col justify-between">
            <div>
              <p className="text-xs font-bold text-[#296D20] mb-2.5">
                Kurumsal Yönetici Asistanı
              </p>
              <h1 className="font-display text-2xl sm:text-4xl font-bold tracking-tight text-[#222222] leading-tight [text-wrap:balance]">
                Önemli kararları öne çıkarın, geri kalanını tek dokunuşla düzenleyin.
              </h1>
              <p className="mt-4 text-sm sm:text-base text-[#4A4E4A] leading-relaxed max-w-xl">
                Outlook ve Gmail hesaplarınızı aynı anda ama ayrı alanlarda yönetin. Doğrudan
                sizden istenen işleri anında görün, ilgisiz postaları yeni bir klasöre taşıyın.
              </p>

              {notice && (
                <div
                  role="alert"
                  className="mt-5 rounded-xl border border-[#FCB900]/60 bg-[#FFFBEB] px-4 py-3 text-sm text-[#78350F]"
                >
                  {notice}
                </div>
              )}

              {outlookConfigured === false && (
                <div className="mt-5 rounded-xl border border-[#E1E5E1] bg-[#F7F9F7] p-4 text-xs text-[#323232] space-y-1.5">
                  <p className="font-bold text-[#296D20]">
                    Outlook Bağlantısı Kurulum Bilgisi
                  </p>
                  <p className="leading-relaxed">
                    Outlook eklemek için Microsoft Entra uygulamanızdaki{' '}
                    <span className="font-mono font-semibold">MICROSOFT_CLIENT_ID</span> ve{' '}
                    <span className="font-mono font-semibold">MICROSOFT_CLIENT_SECRET</span>{' '}
                    anahtarlarını <span className="font-semibold">Settings &gt; Secrets</span>{' '}
                    bölümüne ekleyebilirsiniz.
                  </p>
                  <p className="leading-relaxed">
                    Yönlendirme adresi:{' '}
                    <span className="font-mono text-[#222222] break-all">{callbackUrl}</span>
                  </p>
                </div>
              )}
            </div>

            <div className="mt-8 pt-6 border-t border-[#EAECEA] space-y-4">
              <div className="flex flex-col sm:flex-row flex-wrap items-stretch sm:items-center gap-3">
                <button
                  type="button"
                  onClick={onSignInGmail}
                  disabled={isBusy}
                  className="gsi-material-button w-full sm:w-auto"
                >
                  <div className="gsi-material-button-content-wrapper">
                    <div className="gsi-material-button-icon">
                      <svg
                        version="1.1"
                        xmlns="http://www.w3.org/2000/svg"
                        viewBox="0 0 48 48"
                        style={{ display: 'block' }}
                      >
                        <path
                          fill="#EA4335"
                          d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"
                        />
                        <path
                          fill="#4285F4"
                          d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"
                        />
                        <path
                          fill="#FBBC05"
                          d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"
                        />
                        <path
                          fill="#34A853"
                          d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"
                        />
                        <path fill="none" d="M0 0h48v48H0z" />
                      </svg>
                    </div>
                    <span className="gsi-material-button-contents">
                      {isSigningInGmail ? 'Google Bağlanıyor...' : 'Google ile Giriş Yap'}
                    </span>
                  </div>
                </button>

                <button
                  type="button"
                  onClick={onSignInOutlook}
                  disabled={isBusy}
                  className="inline-flex items-center justify-center gap-2.5 min-h-[44px] px-5 rounded-[10px] bg-[#296D20] hover:bg-[#009640] text-white font-display text-sm font-bold transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-60"
                >
                  <svg
                    width="16"
                    height="16"
                    viewBox="0 0 21 21"
                    xmlns="http://www.w3.org/2000/svg"
                    aria-hidden="true"
                  >
                    <rect x="1" y="1" width="9" height="9" fill="#F25022" />
                    <rect x="11" y="1" width="9" height="9" fill="#7FBA00" />
                    <rect x="1" y="11" width="9" height="9" fill="#00A4EF" />
                    <rect x="11" y="11" width="9" height="9" fill="#FFB900" />
                  </svg>
                  <span>
                    {isSigningInOutlook ? 'Outlook Bağlanıyor...' : 'Outlook ile Bağlan'}
                  </span>
                </button>

                <PWAInstallButton variant="header" />
              </div>

              <p className="text-xs text-[#5B5B5B]">
                Hiçbir ileti onayınız olmadan silinmez, taşınmaz veya okundu işaretlenmez.
              </p>
            </div>
          </section>

          <aside className="lg:col-span-5 bg-[#1F5619] text-white rounded-2xl p-6 sm:p-8 flex flex-col justify-between">
            <div>
              <h2 className="font-display text-xl font-bold text-white">
                Sade Yönetici Akışı
              </h2>
              <p className="mt-1 text-sm text-[#D6E8D3]">
                Karmaşa yok. Yalnızca bilmeniz gerekenler ve net aksiyonlar.
              </p>

              <ul className="mt-7 space-y-6">
                <li className="flex items-start gap-3.5">
                  <div className="mt-0.5 p-2 rounded-lg bg-[#2A6E23] text-[#FCB900] shrink-0">
                    <ListChecks className="w-4 h-4" />
                  </div>
                  <div>
                    <p className="font-display text-sm font-bold text-white">
                      1. Doğrudan Sizden İstenenler
                    </p>
                    <p className="text-xs text-[#E1EFE0] mt-1 leading-relaxed">
                      Onay, yanıt veya karar bekleyen iletileri en üstte net aksiyon cümlesiyle
                      görürsünüz.
                    </p>
                  </div>
                </li>

                <li className="flex items-start gap-3.5">
                  <div className="mt-0.5 p-2 rounded-lg bg-[#2A6E23] text-[#FCB900] shrink-0">
                    <Inbox className="w-4 h-4" />
                  </div>
                  <div>
                    <p className="font-display text-sm font-bold text-white">
                      2. Bilmeniz Gereken Özetler
                    </p>
                    <p className="text-xs text-[#E1EFE0] mt-1 leading-relaxed">
                      Uzun yazışmaları açmadan, 1-2 cümlelik Türkçe yönetici özetini okursunuz.
                    </p>
                  </div>
                </li>

                <li className="flex items-start gap-3.5">
                  <div className="mt-0.5 p-2 rounded-lg bg-[#2A6E23] text-[#FCB900] shrink-0">
                    <FolderInput className="w-4 h-4" />
                  </div>
                  <div>
                    <p className="font-display text-sm font-bold text-white">
                      3. Tek Onayla Klasörleme
                    </p>
                    <p className="text-xs text-[#E1EFE0] mt-1 leading-relaxed">
                      Bülten ve gürültü mailleri ayrı bir klasöre taşınıp gelen kutunuz temizlenir.
                    </p>
                  </div>
                </li>
              </ul>
            </div>

            <div className="mt-8 pt-5 border-t border-[#327A2B] flex items-center gap-2.5 text-xs text-[#D6E8D3]">
              <ShieldCheck className="w-4 h-4 text-[#FCB900] shrink-0" />
              <span>Bilgisayar, iOS ve Android cihazlarla uyumlu</span>
              <CheckCircle2 className="w-3.5 h-3.5 text-[#7AE582] shrink-0 ml-auto" />
            </div>
          </aside>
        </div>
      </main>
    </div>
  );
}
