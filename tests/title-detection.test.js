import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const html = fs.readFileSync(new URL('../index.html', import.meta.url), 'utf8');
const block = html.match(
  /function normalizeTitleText[\s\S]*?function detectSubtitleAfterTitle[\s\S]*?function isNumberedSectionHeading[\s\S]*?function detectTitleArea[\s\S]*?\n}\r?\n\r?\n\/\*/
);

assert.ok(block, 'title detection functions should be present in index.html');

const sandbox = {
  classify: () => 'body',
  classifySpecial: () => null,
};
vm.runInNewContext(block[0].replace(/\r?\n\/\*$/, ''), sandbox);

const detect = sandbox.detectTitleArea;

assert.equal(
  sandbox.normalizeTitleText('——虚拟电厂"四管五助力"实践'),
  sandbox.normalizeTitleText('——虚拟电厂“四管五助力”实践'),
  'straight and curly quotes should compare as the same title text'
);

assert.equal(
  sandbox.normalizeTitleText('-- 虚拟电厂'),
  sandbox.normalizeTitleText('——虚拟电厂'),
  'dash and whitespace variants should compare as the same title text'
);

assert.deepEqual(
  JSON.parse(JSON.stringify(detect('', ['第一段正文。']))),
  { title: '', subtitle: '', source: 'none' },
  'a filename must not be used as a title when the document has no title'
);

assert.deepEqual(
  JSON.parse(JSON.stringify(detect('', [
    '关于开展年度重点工作的通知',
    '——有关事项说明',
    '各有关单位：',
  ]))),
  {
    title: '关于开展年度重点工作的通知',
    subtitle: '——有关事项说明',
    source: 'heuristic',
  },
  'the first title and its adjacent subtitle should be detected'
);

assert.deepEqual(
  JSON.parse(JSON.stringify(detect('', [
    '# 2026年上半年工作总结',
    '## 一、主要工作',
    '正文内容。',
  ]))),
  {
    title: '2026年上半年工作总结',
    subtitle: '',
    source: 'heuristic',
  },
  'Markdown heading markers should not become part of the detected document title'
);

assert.equal(
  detect('', ['工作报告', '正文内容。']).title,
  '工作报告',
  'a short conventional document title should be detected'
);

assert.equal(
  detect('', ['持续推进', '正文内容。']).title,
  '',
  'a generic short body fragment should not be treated as a title'
);

assert.deepEqual(
  JSON.parse(JSON.stringify(detect('一、为什么需要虚拟电厂', [
    '让虚拟电厂不虚 让闲置资源不闲',
    '——国网湖南综合能源公司虚拟电厂实践与探索',
    '各位领导、各位专家、各位校友：',
    '一、为什么需要虚拟电厂',
  ]))),
  {
    title: '让虚拟电厂不虚 让闲置资源不闲',
    subtitle: '——国网湖南综合能源公司虚拟电厂实践与探索',
    source: 'heuristic',
  },
  'a later Word heading must not override the document title at the top'
);

assert.deepEqual(
  JSON.parse(JSON.stringify(detect('一、章节标题', [
    '一、章节标题',
    '正文内容。',
  ]))),
  { title: '', subtitle: '', source: 'none' },
  'a numbered top-level Word heading is a section heading, not a document title'
);

assert.deepEqual(
  JSON.parse(JSON.stringify(detect('年度工作报告', [
    '年度工作报告',
    '（2026年6月）',
    '正文内容。',
  ]))),
  {
    title: '年度工作报告',
    subtitle: '（2026年6月）',
    source: 'word-style',
  },
  'a Word heading and adjacent date subtitle should be detected'
);

assert.equal(
  detect('', ['关于开展年度重点工作的通知', '正文内容。', '（2026年6月）']).subtitle,
  '',
  'a distant parenthetical date must not be mistaken for a subtitle'
);

console.log('title detection tests passed');
