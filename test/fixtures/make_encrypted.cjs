/*
 * Creates password-protected copies of the sample documents for the encrypted
 * file tests. Password: office-demo
 */
const fs = require('node:fs');
const path = require('node:path');
const officeCrypto = require('officecrypto-tool');

const root = path.resolve(__dirname, '..', '..');
const password = 'office-demo';

for (const [source, target] of [
  ['demo.xlsx', 'demo-encrypted.xlsx'],
  ['demo-v2.xlsx', 'demo-encrypted-v2.xlsx'],
  ['demo.docx', 'demo-encrypted.docx'],
  ['demo-v2.docx', 'demo-encrypted-v2.docx'],
]) {
  const input = fs.readFileSync(path.join(root, 'sample', source));
  const encrypted = officeCrypto.encrypt(input, { password });
  const destination = path.join(__dirname, target);
  fs.writeFileSync(destination, encrypted);
  console.log(`wrote ${destination} (${encrypted.length} bytes)`);
}
