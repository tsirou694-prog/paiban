import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const root = new URL('..', import.meta.url);
const html = fs.readFileSync(new URL('../index.html', import.meta.url), 'utf8');

assert.match(html, /src="vendor\/jszip-3\.10\.1\/jszip\.min\.js"/);
assert.match(html, /src="vendor\/mammoth-1\.6\.0\/mammoth\.browser\.min\.js"/);
assert.doesNotMatch(html, /cdnjs\.cloudflare\.com\/ajax\/libs\/(jszip|mammoth)/);
assert.match(html, /Word 导入组件不可用/);
assert.match(html, /Word 导出组件不可用/);
assert.match(html, /粘贴文本和 TXT\/Markdown 导入仍可使用/);
assert.match(html, /id="dependencyStatus"/);

const statusFunction = html.match(/function updateDependencyStatus\(\)[\s\S]*?\n}\n\ndocument\.addEventListener/);
assert.ok(statusFunction, 'dependency status function should be present');
function statusFor(JSZip, mammoth) {
  const status = { textContent: '', classList: { values: new Set(), add(v) { this.values.add(v); }, remove(v) { this.values.delete(v); } } };
  const sandbox = { JSZip, mammoth, document: { getElementById() { return status; } } };
  vm.runInNewContext(statusFunction[0].replace(/\n\ndocument\.addEventListener[\s\S]*$/, ''), sandbox);
  sandbox.updateDependencyStatus();
  return status;
}
assert.match(statusFor(undefined, undefined).textContent, /Word 导出.*Word 导入/);
assert.match(statusFor(function NotZip() {}, {}).textContent, /Word 导出/);

const jszipSource = fs.readFileSync(new URL('../vendor/jszip-3.10.1/jszip.min.js', import.meta.url), 'utf8');
const jszipSandbox = {
  window: {}, self: {}, console, setTimeout, clearTimeout,
  setImmediate: (fn, ...args) => setTimeout(fn, 0, ...args),
  clearImmediate, Blob, ArrayBuffer, Uint8Array, Uint16Array, Uint32Array,
};
vm.runInNewContext(jszipSource, jszipSandbox);
const JSZip = jszipSandbox.JSZip || jszipSandbox.window.JSZip;
assert.equal(typeof JSZip, 'function', 'vendored JSZip should load without a module loader');
const generated = await new JSZip().file('word/document.xml', '<w:document/>').generateAsync({type: 'uint8array'});
assert.ok(generated.length > 20, 'vendored JSZip should generate a non-empty archive');

const mammothSource = fs.readFileSync(new URL('../vendor/mammoth-1.6.0/mammoth.browser.min.js', import.meta.url), 'utf8');
const mammothSandbox = { window: {}, self: {}, console };
vm.runInNewContext(mammothSource, mammothSandbox);
const mammoth = mammothSandbox.mammoth || mammothSandbox.window.mammoth;
assert.equal(typeof mammoth?.convertToHtml, 'function', 'vendored Mammoth should expose convertToHtml');
assert.doesNotMatch(statusFor(JSZip, mammoth).textContent, /缺失/);

// Execute the shipped exportDocx implementation with a minimal browser surface.
const exportStart = html.indexOf('async function exportDocx()');
const exportEnd = html.indexOf('\n/* ═══════════════════════════════════════════════════\n   工具函数', exportStart);
assert.ok(exportStart > 0 && exportEnd > exportStart, 'exportDocx function should be extractable');
const exportSource = html.slice(exportStart, exportEnd);
const downloads = [];
const exportButton = {disabled: false, textContent: ''};
const exportDocument = {
  getElementById(id) {
    if (id === 'exportBtn') return exportButton;
    if (id === 'o_table') return {checked: false};
    if (id === 'o_table_line') return {value: 'all'};
    if (id === 'o_doc_no' || id === 'o_signer') return {value: ''};
    return {value: '', checked: false};
  },
  createElement() {
    return {set href(value) { this._href = value; }, set download(value) { this._download = value; }, click() { downloads.push(this._download); }};
  },
  body: {appendChild() {}, removeChild() {}}
};
const exportSandbox = {
  JSZip, parsedParas: [{text: '正文测试', type: 'body'}], confirmedTitle: '', confirmedSubtitle: '', detectedTitle: '', currentInputMode: 'paste',
  document: exportDocument, Blob, URL: {createObjectURL(blob) { exportSandbox.lastBlob = blob; return 'blob:test'; }, revokeObjectURL() {}},
  setTimeout, clearTimeout, console,
  getLayoutMeta: () => ({upward: false, docNo: '', signer: ''}),
  showToast() {}, addLog() {}
};
vm.runInNewContext(exportSource, exportSandbox);
await exportSandbox.exportDocx();
assert.equal(downloads.length, 1, 'exportDocx should trigger one download');
assert.equal(exportButton.disabled, false, 'export button should be restored after export');
const exportedZip = await JSZip.loadAsync(new Uint8Array(await exportSandbox.lastBlob.arrayBuffer()));
for (const entry of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/styles.xml', 'word/_rels/document.xml.rels']) {
  assert.ok(exportedZip.file(entry), `export should contain ${entry}`);
}
assert.match(await exportedZip.file('word/document.xml').async('string'), /正文测试/);

for (const missingJSZip of [undefined, {}, function NotZip() {}]) {
  const missingExportMessages = [];
  const missingExportSandbox = {...exportSandbox, JSZip: missingJSZip, parsedParas: [{text: 'x', type: 'body'}], showToast(message) { missingExportMessages.push(message); }, addLog() {}};
  vm.runInNewContext(exportSource, missingExportSandbox);
  await missingExportSandbox.exportDocx();
  assert.match(missingExportMessages[0], /Word 导出组件不可用/);
}

const extractStart = html.indexOf('async function extractDocx(file)');
const extractEnd = html.indexOf('\nasync function extractTxt(file)', extractStart);
assert.ok(extractStart > 0 && extractEnd > extractStart, 'extractDocx function should be extractable');
for (const missingMammoth of [undefined, {}]) {
  const missingImportSandbox = {mammoth: missingMammoth, FileReader() { throw new Error('FileReader should not be reached'); }};
  vm.runInNewContext(html.slice(extractStart, extractEnd), missingImportSandbox);
  await assert.rejects(() => missingImportSandbox.extractDocx({}), /Word 导入组件不可用/);
}
assert.equal(statusFor(JSZip, mammoth).classList.values.has('warn'), false, 'healthy dependencies should not show warning');

assert.match(fs.readFileSync(new URL('vendor/README.md', root), 'utf8'), /Exact build/);
assert.match(fs.readFileSync(new URL('vendor/jszip-3.10.1/LICENSE', root), 'utf8'), /MIT License/);
assert.match(fs.readFileSync(new URL('vendor/mammoth-1.6.0/LICENSE', root), 'utf8'), /Copyright \(c\) 2013, Michael Williamson/);

console.log('dependency localization tests passed');
