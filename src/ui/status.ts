export function setStatus(message: string, kind: 'info' | 'error' | 'success' = 'info'): void {
  const el = document.getElementById('status');
  if (!el) return;
  el.textContent = message;
  el.dataset.kind = kind;
}