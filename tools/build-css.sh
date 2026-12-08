#!/usr/bin/env bash
# Rebuilds the Tailwind CSS inside index.html (between the ccp-tailwind markers).
# Run after adding or changing Tailwind classes in index.html:
#   bash tools/build-css.sh
# Needs Node.js (uses tailwindcss 3.4 through npx).
set -euo pipefail
cd "$(dirname "$0")/.."
tmp_in="$(mktemp)"; tmp_out="$(mktemp)"
printf '@tailwind base;\n@tailwind components;\n@tailwind utilities;\n' > "$tmp_in"
npx --yes tailwindcss@3.4.19 -c tools/tailwind.config.js -i "$tmp_in" -o "$tmp_out" --minify 2>/dev/null
python3 - "$tmp_out" <<'PY'
import re, sys
css = open(sys.argv[1]).read().strip()
html = open('index.html').read()
start, end = '/* ccp-tailwind:start */', '/* ccp-tailwind:end */'
a, b = html.index(start) + len(start), html.index(end)
html = html[:a] + '\n' + css + '\n' + html[b:]
open('index.html', 'w').write(html)
print(f'index.html: Tailwind CSS {len(css):,} bytes')
PY
rm -f "$tmp_in" "$tmp_out"
