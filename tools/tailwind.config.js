// Tailwind settings for index.html (same as the old in-page tailwind.config).
// The CSS is prebuilt into index.html by tools/build-css.sh; the page no longer
// compiles CSS in the browser (cdn.tailwindcss.com), which was slow on old PDAs.
module.exports = {
  darkMode: 'class',
  content: [require('path').join(__dirname, '..', 'index.html')],
  theme: {
    extend: {
      fontFamily: { sans: ['Inter', 'sans-serif'], mono: ['JetBrains Mono', 'monospace'] },
      colors: { slate: { 850: '#151e2e', 950: '#0a0f1a' } }
    }
  }
};
