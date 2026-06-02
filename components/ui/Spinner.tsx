// components/ui/Spinner.tsx

export default function Spinner({ size = 15 }: { size?: number }) {
  return (
    <div
      style={{
        width:           size,
        height:          size,
        border:          '2px solid rgba(255,255,255,0.35)',
        borderTopColor:  'white',
        borderRadius:    '50%',
        animation:       'spin 0.7s linear infinite',
      }}
    />
  );
}
