import typography from '@tailwindcss/typography';

/** @type {import('tailwindcss').Config} */
export default {
  content: ['./index.html', './src/**/*.{js,ts,jsx,tsx}'],
  darkMode: 'class',
  theme: {
    extend: {
      fontFamily: {
        sans: ['"Segoe UI Variable Text"', '"Segoe UI"', 'system-ui', '-apple-system', 'sans-serif'],
      },
      colors: {
        // Accent de l'application ouverte (index.css) : rouge PowerPoint, bleu Outlook, neutre en administration
        brand: Object.fromEntries([50, 100, 200, 500, 600, 700].map((n) => [n, `rgb(var(--brand-${n}) / <alpha-value>)`])),
        // Erreurs : rouge quelle que soit l'application
        danger: {
          50: '#FEF2F1',
          100: '#FDE3E1',
          500: '#EF483E',
          600: '#D93A30',
          700: '#B42E26',
        },
        // Neutres légèrement chauds pour le volet
        ink: {
          50: '#F7F7F6',
          100: '#EEEEEC',
          200: '#E2E1DE',
          300: '#C9C8C4',
          400: '#9C9A95',
          500: '#76746F',
          600: '#5A5853',
          700: '#3F3E3A',
          800: '#2A2927',
          900: '#1C1B1A',
          950: '#141413',
        },
      },
      keyframes: {
        blink: { '0%, 100%': { opacity: 1 }, '50%': { opacity: 0 } },
        fadein: { from: { opacity: 0, transform: 'translateY(4px)' }, to: { opacity: 1, transform: 'none' } },
      },
      animation: {
        blink: 'blink 1s step-end infinite',
        fadein: 'fadein 180ms ease-out',
      },
    },
  },
  plugins: [typography],
};
