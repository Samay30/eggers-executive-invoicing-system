'use client';
// components/ui/Modal.tsx
// Generic dialog wrapper. Receives children and an onClose callback.
// Clicking the backdrop or pressing Escape closes it.

import { useEffect } from 'react';

interface Props {
  onClose:   () => void;
  children:  React.ReactNode;
}

export default function Modal({ onClose, children }: Props) {
  useEffect(() => {
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', handleKey);
    return () => document.removeEventListener('keydown', handleKey);
  }, [onClose]);

  return (
    <div
      className="fixed inset-0 z-[150] flex items-center justify-center"
      style={{ background: 'rgba(0,0,0,0.4)' }}
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className="bg-white rounded-[10px]"
        style={{ boxShadow: '0 20px 60px rgba(0,0,0,0.18)' }}
      >
        {children}
      </div>
    </div>
  );
}
