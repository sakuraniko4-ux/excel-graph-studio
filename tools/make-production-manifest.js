const fs = require('fs');
const path = require('path');

const root = path.resolve(__dirname, '..');
const template = path.join(root, 'office-addin', 'manifest.production.template.xml');
const output = path.join(root, 'office-addin', 'manifest.production.xml');
const domain = process.argv[2];

if (!domain) {
  console.error('使い方: node tools/make-production-manifest.js https://example.com');
  process.exit(1);
}

const normalized = domain.replace(/\/$/, '');
if (!/^https:\/\//i.test(normalized)) {
  console.error('HTTPSのURLを指定してください。');
  process.exit(1);
}

const xml = fs.readFileSync(template, 'utf8').replaceAll('https://YOUR-DOMAIN.example', normalized);
fs.writeFileSync(output, xml, 'utf8');
console.log(`生成しました: ${output}`);
