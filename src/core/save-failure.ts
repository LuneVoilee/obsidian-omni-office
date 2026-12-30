import { t } from "../i18n";

const reasons = new Map([
  ["EBUSY", "saveBusy"], ["EACCES", "saveDenied"], ["EPERM", "saveBlocked"],
  ["EROFS", "saveReadOnly"], ["ENOSPC", "saveFull"], ["EDQUOT", "saveQuota"],
  ["ENOENT", "saveMissing"], ["ENOTDIR", "saveParent"], ["EISDIR", "saveDirectory"],
  ["ENAMETOOLONG", "saveLong"], ["EINVAL", "saveInvalid"], ["EEXIST", "saveExists"],
  ["EIO", "saveIO"], ["EMFILE", "saveHandles"], ["ENFILE", "saveSystemHandles"],
  ["ETIMEDOUT", "saveTimeout"], ["ENETUNREACH", "saveNetwork"], ["EFBIG", "saveLarge"],
  ["DISK_CHANGED", "saveChanged"], ["CSV_SHEETS", "saveCsvSheets"],
  ["UNSAFE_RENAME", "saveRename"], ["MISSING_SHEET", "saveMissingSheet"],
  ["SERIALIZE_FAILED", "saveSerialize"],
]);

// Electron can wrap a Node error in a message and drop its code property.
export function saveFailure(error: unknown, preparing = false): string {
  const detail = error as { code?: unknown; message?: unknown; cause?: unknown; sheet?: string } | null;
  const message = String(detail?.message ?? error);
  const code = typeof detail?.code === "string" ? detail.code : /\b(E[A-Z0-9]+)\b(?=\s*:)/.exec(message)?.[1];
  const key = code && reasons.get(code);
  if (key) return `${t(key, detail?.sheet ?? "")} (${code})`;
  if (detail?.cause instanceof Error && detail.cause !== error) {
    const cause = detail.cause as Error & { code?: string };
    if (cause.code && reasons.has(cause.code)) return saveFailure(cause);
  }
  const info = code && !message.includes(code) ? `${code} · ${message}` : message;
  return t(preparing ? "savePrepareFailed" : "saveUnknown", info);
}
