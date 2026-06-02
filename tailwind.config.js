/** @type {import('tailwindcss').Config} */
module.exports = {
  content: [
    './app/**/*.{ts,tsx}',
    './components/**/*.{ts,tsx}',
    './lib/**/*.{ts,tsx}',
  ],
  theme: {
    extend: {
      fontFamily: {
        sans: ['var(--font-dm-sans)', 'system-ui', 'sans-serif'],
        mono: ['var(--font-dm-mono)', 'Courier New', 'monospace'],
      },
      colors: {
        navy:     '#1E2761',
        blue:     '#1E4D8C',
        'blue-lt':'#EDF2FA',
        'blue-mid':'#3A72C2',
      },
    },
  },
  plugins: [],
};
