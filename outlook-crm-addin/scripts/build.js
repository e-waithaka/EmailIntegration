// Copies src/ to dist/, vendors MSAL, and renders manifest.xml from the template.
// Usage:  BASE_URL=https://you.github.io/outlook-crm-addin PROVIDER="Your Org" node scripts/build.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const root = path.resolve(__dirname, '..');
const dist = path.join(root, 'dist');
const BASE_URL = (process.env.BASE_URL || 'https://localhost:3000').replace(/\/+$/, '');
const PROVIDER = process.env.PROVIDER || 'Your Organisation';

// Stable add-in GUID: generated once and kept, so redeploys update the same add-in.
const idFile = path.join(root, 'addin-id.txt');
if (!fs.existsSync(idFile)) fs.writeFileSync(idFile, crypto.randomUUID() + '\n');
const ADDIN_ID = fs.readFileSync(idFile, 'utf8').trim();

fs.rmSync(dist, { recursive: true, force: true });
fs.cpSync(path.join(root, 'src'), dist, { recursive: true });
fs.mkdirSync(path.join(dist, 'lib'), { recursive: true });
fs.copyFileSync(path.join(root, 'node_modules/@azure/msal-browser/lib/msal-browser.min.js'), path.join(dist, 'lib/msal-browser.min.js'));

const xml = fs.readFileSync(path.join(root, 'manifest.template.xml'), 'utf8')
  .replace(/{{BASE_URL}}/g, BASE_URL).replace(/{{ADDIN_ID}}/g, ADDIN_ID).replace(/{{PROVIDER}}/g, PROVIDER);
fs.writeFileSync(path.join(dist, 'manifest.xml'), xml);
fs.writeFileSync(path.join(dist, '.nojekyll'), '');
console.log(`Built dist/ for ${BASE_URL} (add-in id ${ADDIN_ID})`);
