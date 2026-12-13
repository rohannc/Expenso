const fs = require('node:fs');
const path = require('node:path');
const { createRequire } = require('node:module');

const root = path.resolve(__dirname, '..');
const scriptPath = path.join(__dirname, 'ExpensoSync.gs');
const dependencies = createRequire(path.join(root, '.preview', 'tailwind', 'package.json'));
const startMarker = '    /* BEGIN GENERATED TAILWIND CSS */\n';
const endMarker = '    /* END GENERATED TAILWIND CSS */';

async function main() {
  const tailwind = dependencies('tailwindcss');
  const postcss = createRequire(dependencies.resolve('tailwindcss'))('postcss');
  const original = fs.readFileSync(scriptPath, 'utf8');
  const newline = original.includes('\r\n') ? '\r\n' : '\n';
  const script = original.replace(/\r\n/g, '\n');
  const start = script.indexOf(startMarker);
  const end = script.indexOf(endMarker);
  if (start < 0 || end < start + startMarker.length) {
    throw new Error('ExpensoSync.gs is missing the generated stylesheet markers.');
  }
  const before = script.slice(0, start + startMarker.length);
  const after = script.slice(end);
  const result = await postcss([tailwind({
    content: [{ raw: before + after, extension: 'html' }]
  })]).process('@tailwind base;\n@tailwind components;\n@tailwind utilities;', { from: undefined });
  const escaped = result.css.trim()
    .replace(/\\/g, '\\\\')
    .replace(/`/g, '\\`')
    .replace(/\$\{/g, '\\${');
  const bundled = (before + escaped + '\n' + after).replace(/\n/g, newline);
  if (process.argv.includes('--check')) {
    if (original !== bundled) throw new Error('Run node scripts/build_styles.cjs to regenerate the styles.');
    return;
  }
  if (original !== bundled) fs.writeFileSync(scriptPath, bundled);
}

main().catch(error => {
  console.error(error.message);
  process.exitCode = 1;
});
