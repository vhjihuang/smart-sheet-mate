import { toast } from "sonner";

const activeToasts = new Set<string>();

export const showToast = (
  type: "success" | "error" | "info",
  message: string,
  id?: string,
  action?: { label: string; onClick: () => void }
) => {
  const toastId = id || `toast-${type}-${message}`;

  if (activeToasts.has(toastId)) {
    return;
  }

  activeToasts.add(toastId);

  const toastInstance = toast[type](message, {
    id: toastId,
    action: action,
    onDismiss: () => {
      activeToasts.delete(toastId);
    },
    onAutoClose: () => {
      activeToasts.delete(toastId);
    },
  });

  return toastInstance;
};
