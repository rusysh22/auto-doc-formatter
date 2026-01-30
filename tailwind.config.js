/** @type {import('tailwindcss').Config} */
module.exports = {
  content: [
    "./templates/**/*.{html,js}"
  ],
  theme: {
    extend: {
      colors: {
        'dark-blue': '#003366',
        'medium-blue': '#3366CC',
        'light-blue': '#E6F0FF',
      }
    },
  },
  plugins: [
    require('@tailwindcss/typography'),
  ],
}