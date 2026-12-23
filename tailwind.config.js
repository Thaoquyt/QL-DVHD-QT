/** @type {import('tailwindcss').Config} */
export default {
  darkMode: 'class',
  content: ['./index.html', './src/**/*.{js,ts,jsx,tsx}'],
  theme: {
    extend: {
      fontFamily: {
        sans: ['"Be Vietnam Pro"', 'Segoe UI', 'system-ui', '-apple-system', 'sans-serif']
      },
      colors: {
        forest: {
          50: '#f2f9f3',
          100: '#e1f1e4',
          200: '#c3e3ca',
          300: '#97cda5',
          400: '#62b078',
          500: '#3f9459',
          600: '#2f7a47',
          700: '#27613b',
          800: '#224d31',
          900: '#1c3f2a'
        }
      }
    }
  },
  plugins: []
};
