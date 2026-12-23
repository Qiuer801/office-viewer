/*
 * Creates password-protected copies of the sample and style documents for the
 * encrypted file tests. Password: office-demo
 */
const fs = require('node:fs');
const path = require('node:path');
const officeCrypto = require('officecrypto-tool');

const root = path.resolve(__dirname, '..', '..');
const password = 'office-demo';

for (const [source, target] of [
  ['sample/demo.xlsx', 'demo-encrypted.xlsx'],
  ['sample/demo-v2.xlsx', 'demo-encrypted-v2.xlsx'],
  ['sample/demo.docx', 'demo-encrypted.docx'],
  ['sample/demo-v2.docx', 'demo-encrypted-v2.docx'],
  ['test/fixtures/excel-style-base.xlsx', 'excel-style-base-encrypted.xlsx'],
  ['test/fixtures/excel-style-changed.xlsx', 'excel-style-changed-encrypted.xlsx'],
]) {
  const input = fs.readFileSync(path.join(root, source));
  const encrypted = officeCrypto.encrypt(input, { password });
  const destination = path.join(__dirname, target);
  fs.writeFileSync(destination, encrypted);
  console.log(`wrote ${destination} (${encrypted.length} bytes)`);
}
