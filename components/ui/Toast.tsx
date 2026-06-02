'use client';
// components/ui/Toast.tsx

interface ToastProps {
  message: string;
  type?: 'success' | 'error';
}

export default function Toast({ message, type }: ToastProps) {
  const bg = type === 'success' ? 'var(--green)' : type === 'error' ? 'var(--red)' : 'var(--text)';
  return (
    <div
      className="fixed bottom-6 left-1/2 -translate-x-1/2 px-[22px] py-[11px] rounded-[9px] text-[13px] font-medium text-white whitespace-nowrap z-[200]"
      style={{ background: bg, boxShadow: '0 4px 24px rgba(0,0,0,0.10)' }}
    >
      {message}
    </div>
  );
}
