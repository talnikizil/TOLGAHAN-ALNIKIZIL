import { FolderInput, MailCheck, X } from 'lucide-react';
import type { MailProvider, TriageEmail } from '../types/mail';

export type ConfirmActionMode =
  | { type: 'mark_read'; emails: TriageEmail[] }
  | {
      type: 'move_to_folder';
      emails: TriageEmail[];
      folderName: string;
      splitBySource?: boolean;
      emailFolderMap?: Record<string, string>;
      markAsRead: boolean;
    };

interface MarkReadConfirmModalProps {
  action: ConfirmActionMode | null;
  provider: MailProvider;
  isSubmitting: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}

export function MarkReadConfirmModal({
  action,
  provider,
  isSubmitting,
  onConfirm,
  onCancel,
}: MarkReadConfirmModalProps) {
  if (!action || action.emails.length === 0) return null;

  const isMove = action.type === 'move_to_folder';
  const count = action.emails.length;
  const providerLabel = provider === 'outlook' ? 'Outlook' : 'Gmail';
  const containerNoun = provider === 'outlook' ? 'klasör' : 'etiket';

  const isSplit = isMove && Boolean(action.splitBySource);
  const folderCounts = new Map<string, number>();
  if (isMove) {
    for (const email of action.emails) {
      const target =
        (isSplit ? action.emailFolderMap?.[email.id] : action.folderName) ||
        action.folderName ||
        'İlgisiz Postalar';
      folderCounts.set(target, (folderCounts.get(target) || 0) + 1);
    }
  }
  const distinctFolders = Array.from(folderCounts.entries());
  const singleFolderTarget =
    action.type === 'move_to_folder'
      ? distinctFolders.length === 1
        ? distinctFolders[0][0]
        : action.folderName
      : '';

  const modalTitle = !isMove
    ? `${count} e-posta okundu işaretlensin mi?`
    : distinctFolders.length > 1
      ? `${count} e-posta ${distinctFolders.length} ayrı klasöre taşınsın mı?`
      : `${count} e-posta "${singleFolderTarget}" klasörüne taşınsın mı?`;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#183B14]/45 px-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-action-title"
    >
      <div className="w-full max-w-lg rounded-2xl border border-[#E1E5E1] bg-white shadow-xl">
        <div className="flex items-start justify-between gap-4 border-b border-[#EAECEA] px-6 py-4 bg-[#F7F9F7] rounded-t-2xl">
          <div className="flex items-center gap-3">
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#296D20] text-[#FCB900]">
              {isMove ? <FolderInput className="h-4 w-4" /> : <MailCheck className="h-4 w-4" />}
            </div>
            <div>
              <h2
                id="confirm-action-title"
                className="font-display text-base font-bold text-[#222222]"
              >
                {modalTitle}
              </h2>
              <p className="text-xs text-[#5B5B5B] mt-0.5">
                {providerLabel} gelen kutunuzdaki seçili iletiler güncellenecek.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onCancel}
            disabled={isSubmitting}
            aria-label="Kapat"
            className="rounded-lg p-1.5 text-[#5B5B5B] hover:bg-[#EAECEA] hover:text-[#222222] transition-colors cursor-pointer disabled:opacity-50"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="px-6 py-4">
          <p className="text-sm text-[#323232] leading-relaxed">
            {isMove
              ? distinctFolders.length > 1
                ? `Her kaynak için ayrı ${containerNoun} (yoksa otomatik oluşturularak) kullanılacak ve aşağıdaki ${count} e-posta kendi klasörüne taşınacaktır.${
                    action.markAsRead ? ' Taşıma sırasında iletiler okundu olarak da işaretlenecektir.' : ''
                  }`
                : `"${singleFolderTarget}" adında bir ${containerNoun} yoksa otomatik oluşturulacak ve aşağıdaki ${count} e-posta bu klasöre taşınacaktır.${
                    action.markAsRead ? ' Taşıma sırasında iletiler okundu olarak da işaretlenecektir.' : ''
                  }`
              : `Onayladığınızda aşağıdaki e-postaların ${providerLabel} üzerindeki okunmadı işareti kaldırılacaktır.`}
          </p>

          {isMove && distinctFolders.length > 1 && (
            <div className="mt-3 flex flex-wrap gap-1.5">
              {distinctFolders.map(([folder, qty]) => (
                <span
                  key={folder}
                  className="inline-flex items-center gap-1 rounded-md border border-[#C6DEC3] bg-[#EDF7EC] px-2.5 py-1 text-xs font-semibold text-[#1E5319]"
                >
                  <span>{folder}</span>
                  <span className="text-[#296D20] font-mono">({qty})</span>
                </span>
              ))}
            </div>
          )}

          <div className="mt-4 max-h-60 overflow-y-auto rounded-xl border border-[#E1E5E1] divide-y divide-[#EAECEA] bg-[#F7F9F7]">
            {action.emails.map((email) => {
              const targetFolder = isMove
                ? (isSplit ? action.emailFolderMap?.[email.id] : action.folderName) ||
                  action.folderName
                : null;
              return (
                <div key={email.id} className="px-3.5 py-2.5 flex items-start justify-between gap-2">
                  <div className="min-w-0 flex-1">
                    <p className="text-sm font-semibold text-[#222222] truncate">{email.subject}</p>
                    <p className="text-xs text-[#5B5B5B] truncate mt-0.5">
                      {email.senderName}
                      {email.analysis.reason ? ` · ${email.analysis.reason}` : ''}
                    </p>
                  </div>
                  {targetFolder && (
                    <span className="shrink-0 text-[11px] font-bold text-[#296D20] bg-[#EDF7EC] border border-[#C6DEC3] px-2 py-0.5 rounded-md">
                      {targetFolder}
                    </span>
                  )}
                </div>
              );
            })}
          </div>
        </div>

        <div className="flex items-center justify-end gap-3 border-t border-[#EAECEA] px-6 py-4">
          <button
            type="button"
            onClick={onCancel}
            disabled={isSubmitting}
            className="px-4 py-2 text-sm font-semibold text-[#323232] bg-white border border-[#D1D5D1] rounded-lg hover:bg-[#F4F5F4] transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
          >
            İptal
          </button>
          <button
            type="button"
            onClick={onConfirm}
            disabled={isSubmitting}
            className="px-4 py-2 text-sm font-bold text-white bg-[#296D20] rounded-lg hover:bg-[#009640] transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-60"
          >
            {isSubmitting
              ? isMove
                ? 'Taşınıyor...'
                : 'İşaretleniyor...'
              : isMove
                ? `Onayla ve Taşı (${count})`
                : `Onayla ve İşaretle (${count})`}
          </button>
        </div>
      </div>
    </div>
  );
}
