/** @type {import('tailwindcss').Config} */
export default {
  darkMode: 'class',
  content: [
    './index.html',
    './src/**/*.{ts,tsx}',
  ],
  theme: {
    extend: {
      colors: {
        background: '#0b0f17',
        panel: '#121826',
        accent: '#00d1ff',
        accent2: '#7f59ff',
      },
    },
  },
  plugins: [require('@tailwindcss/forms')],
}