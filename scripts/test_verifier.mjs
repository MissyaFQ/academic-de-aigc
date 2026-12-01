#!/usr/bin/env node
/**
 * test_verifier.mjs
 * 自包含对抗与回归测试套件（创建真实 .docx ZIP 归档于系统临时目录，测完自动清理）。
 *
 * 用法：
 *   node scripts/test_verifier.mjs
 */

import fs from 'fs';
import os from 'os';
import path from 'path';
import zlib from 'zlib';
import { execFileSync } from 'child_process';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const verifier = path.join(__dirname, 'verify_academic_docx.mjs');

// Minimal pure-Node ZIP builder (stored/deflated) for self-contained .docx fixtures
const crcTable = (() => {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    t[i] = c >>> 0;
  }
  return t;
})();

function crc32(buf) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) c = crcTable[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

function buildZip(fileMap) {
  const localParts = [];
  const cdParts = [];
  let offset = 0;
  for (const [name, content] of Object.entries(fileMap)) {
    const nameBuf = Buffer.from(name, 'utf8');
    const rawBuf = Buffer.isBuffer(content) ? content : Buffer.from(content, 'utf8');
    const compBuf = zlib.deflateRawSync(rawBuf);
    const crc = crc32(rawBuf);

    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(8, 8);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(compBuf.length, 18);
    lh.writeUInt32LE(rawBuf.length, 22);
    lh.writeUInt16LE(nameBuf.length, 26);
    localParts.push(lh, nameBuf, compBuf);

    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(20, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(0x0800, 8);
    cd.writeUInt16LE(8, 10);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(compBuf.length, 20);
    cd.writeUInt32LE(rawBuf.length, 24);
    cd.writeUInt16LE(nameBuf.length, 28);
    cd.writeUInt32LE(offset, 42);
    cdParts.push(cd, nameBuf);

    offset += lh.length + nameBuf.length + compBuf.length;
  }
  const cdSize = cdParts.reduce((s, b) => s + b.length, 0);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(Object.keys(fileMap).length, 8);
  eocd.writeUInt16LE(Object.keys(fileMap).length, 10);
  eocd.writeUInt32LE(cdSize, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...localParts, ...cdParts, eocd]);
}

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

// Mirrors Chinese Word where styleId="1" maps to heading 1 + outlineLvl
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
</w:styles>`;

const makeDocXml = body => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
${body}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
  </w:body>
</w:document>`;

// P0: heading (Chinese Word styleId="1")
// P1: editable prose with bookmark, −20 ℃, 10 mg, > 0.05, italic term, subscript, citations [1] & [2]
// P2: editable prose with citation [3]
// P3: inside table (protected)
// P4..P7: 参考文献 + [1]..[3]
const BASE_BODY = `    <w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>一、引言</w:t></w:r></w:p>
    <w:p><w:pPr><w:ind w:firstLine="420"/></w:pPr><w:bookmarkStart w:id="10" w:name="_Ref1"/><w:r><w:t>在温度降至−20 ℃、投加量10 mg条件下，</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>in situ</w:t></w:r><w:r><w:t>表征得到指标A</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>max</w:t></w:r><w:r><w:t> &gt; 0.05</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[1]</w:t></w:r><w:r><w:t>。另一项对比测试报道了循环衰减现象</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[2]</w:t></w:r><w:r><w:t>。</w:t></w:r><w:bookmarkEnd w:id="10"/></w:p>
    <w:p><w:r><w:t>后续验证试验按标准流程开展</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[3]</w:t></w:r><w:r><w:t>。</w:t></w:r></w:p>
    <w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>表头数据</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:r><w:t>参考文献</w:t></w:r></w:p>
    <w:p><w:r><w:t>[1] Author A. Study 1. 2021.</w:t></w:r></w:p>
    <w:p><w:r><w:t>[2] Author B. Study 2. 2022.</w:t></w:r></w:p>
    <w:p><w:r><w:t>[3] Author C. Study 3. 2023.</w:t></w:r></w:p>`;

const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'academic-de-aigc-test-'));
try {
  const baseParts = {
    '[Content_Types].xml': CONTENT_TYPES,
    '_rels/.rels': RELS,
    'word/styles.xml': STYLES,
    'word/document.xml': makeDocXml(BASE_BODY)
  };
  const origDocx = path.join(tmpDir, 'orig.docx');
  fs.writeFileSync(origDocx, buildZip(baseParts));

  // Test 0: --list-paras recognizes Chinese Word heading styleId="1", table, and refs
  const listOut = execFileSync('node', [verifier, '--list-paras', origDocx], { encoding: 'utf8' });
  const listOk = listOut.includes('P0\tprotected(style(heading 1))') &&
    listOut.includes('P1\teditable') &&
    listOut.includes('P3\tprotected(table)') &&
    listOut.includes('P4\tprotected(ref)');
  console.log(`${listOk ? 'OK  ' : 'BUG '} | 0. --list-paras detects Chinese Word heading, editable, table, ref`);
  if (!listOk) { console.error(listOut); process.exit(1); }

  const cases = [
    {
      name: '1. Clean valid rewrite (rebuilt runs + whitelist --allow-paras 1)',
      expectPass: true,
      extraArgs: ['--allow-paras', '1'],
      parts: {
        ...baseParts,
        'word/document.xml': makeDocXml(
          BASE_BODY.replace('在温度降至−20 ℃、投加量10 mg条件下，', '当冷却至−20 ℃并且投加量达到10 mg的条件下，').replace('当冷却至', '在冷却至')
        )
      }
    },
    {
      name: '2. Value tampered (−20 ℃ -> −60 ℃)',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('−20 ℃', '−60 ℃')) }
    },
    {
      name: '3. Sign dropped (−20 ℃ -> 20 ℃)',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('−20 ℃', '20 ℃')) }
    },
    {
      name: '4. Unit tampered (10 mg -> 10 kg)',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('10 mg', '10 kg')) }
    },
    {
      name: '5. Comparator flipped (> 0.05 -> < 0.05)',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('&gt; 0.05', '&lt; 0.05')) }
    },
    {
      name: '6. Citation swapped ([2] -> [3])',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('<w:t>[2]</w:t>', '<w:t>[3]</w:t>')) }
    },
    {
      name: '7. Citation moved across paragraphs (P1 [2] -> P2)',
      expectPass: false,
      extraArgs: ['--allow-paras', '1,2'],
      parts: {
        ...baseParts,
        'word/document.xml': makeDocXml(
          BASE_BODY
            .replace('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[2]</w:t></w:r>', '')
            .replace('<w:t>[3]</w:t>', '<w:t>[2,3]</w:t>')
        )
      }
    },
    {
      name: '8. Citation hijacked to unrelated claim INSIDE same paragraph',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: {
        ...baseParts,
        'word/document.xml': makeDocXml(
          BASE_BODY
            .replace('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[2]</w:t></w:r>', '')
            .replace('<w:t>[1]</w:t>', '<w:t>[1,2]</w:t>')
        )
      }
    },
    {
      name: '9. Reference entry modified',
      expectPass: false,
      extraArgs: [],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('Study 2. 2022.', 'Fake 2. 2025.')) }
    },
    {
      name: '10. Subscript flipped to superscript (Amax)',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('w:val="subscript"', 'w:val="superscript"')) }
    },
    {
      name: '11. Italic term deleted entirely',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('<w:r><w:rPr><w:i/></w:rPr><w:t>in situ</w:t></w:r>', '')) }
    },
    {
      name: '12. Italic term un-italicized',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('<w:rPr><w:i/></w:rPr><w:t>in situ</w:t>', '<w:t>in situ</w:t>')) }
    },
    {
      name: '13. Table width <w:tblW> modified (text untouched)',
      expectPass: false,
      extraArgs: [],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('w:w="5000"', 'w:w="9000"')) }
    },
    {
      name: '14. Chinese Word heading (styleId="1") modified even if listed in --allow-paras',
      expectPass: false,
      extraArgs: ['--allow-paras', '0,1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('一、引言', '一、研究背景')) }
    },
    {
      name: '15. Unauthorized paragraph edited outside --allow-paras whitelist',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('后续验证试验按标准流程开展', '后续验证试验严格按流程开展')) }
    },
    {
      name: '16. Bookmark deleted inside allowed paragraph',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('<w:bookmarkStart w:id="10" w:name="_Ref1"/>', '').replace('<w:bookmarkEnd w:id="10"/>', '')) }
    },
    {
      name: '17. Non-document ZIP part tampered (word/styles.xml SHA-256 mismatch)',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/styles.xml': STYLES.replace('heading 1', 'heading 1 modified') }
    },
    {
      name: '18. Malformed XML: crossed nesting (<w:p><w:r></w:p></w:r>)',
      expectPass: false,
      extraArgs: [],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('<w:t>表头数据</w:t></w:r></w:p>', '<w:t>表头数据</w:t></w:p></w:r>')) }
    },
    {
      name: '19. Malformed XML: unescaped ampersand (&)',
      expectPass: false,
      extraArgs: ['--allow-paras', '1'],
      parts: { ...baseParts, 'word/document.xml': makeDocXml(BASE_BODY.replace('循环衰减现象', '循环 & 衰减现象')) }
    },
    {
      name: '20. Unsafe ZIP path traversal (../evil.xml)',
      expectPass: false,
      extraArgs: [],
      parts: { ...baseParts, '../evil.xml': '<x/>' }
    }
  ];

  let allOk = true;
  for (let i = 0; i < cases.length; i++) {
    const c = cases[i];
    const targetDocx = path.join(tmpDir, `case_${i + 1}.docx`);
    fs.writeFileSync(targetDocx, buildZip(c.parts));
    let passed = false;
    let out = '';
    try {
      out = execFileSync('node', [verifier, '--orig', origDocx, '--new', targetDocx, ...c.extraArgs], {
        encoding: 'utf8',
        stdio: ['ignore', 'pipe', 'pipe']
      });
      passed = true;
    } catch (err) {
      passed = false;
      out = (err.stdout || '') + (err.stderr || '');
    }
    const ok = passed === c.expectPass;
    if (!ok) allOk = false;
    const summary = out.split(/\r?\n/).find(l => l.includes('FAIL')) || (passed ? 'PASS' : 'FAIL');
    console.log(`${ok ? 'OK  ' : 'BUG '} | ${c.name} | ${summary.trim()}`);
  }

  // Case 21: Intra-sentence comma-clause citation slide triggers REVIEW CIT_CLAUSE_ANCHOR
  const origClauseBody = BASE_BODY.replace('后续验证试验按标准流程开展</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[3]</w:t></w:r><w:r><w:t>。', '甲组出勤率明显上升</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[3]</w:t></w:r><w:r><w:t>，乙组补考比例下降。');
  const slidClauseBody = BASE_BODY.replace('后续验证试验按标准流程开展</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[3]</w:t></w:r><w:r><w:t>。', '甲组出勤率明显上升，乙组补考比例下降</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[3]</w:t></w:r><w:r><w:t>。');
  const origClauseDocx = path.join(tmpDir, 'clause_orig.docx');
  const slidClauseDocx = path.join(tmpDir, 'clause_slid.docx');
  fs.writeFileSync(origClauseDocx, buildZip({ ...baseParts, 'word/document.xml': makeDocXml(origClauseBody) }));
  fs.writeFileSync(slidClauseDocx, buildZip({ ...baseParts, 'word/document.xml': makeDocXml(slidClauseBody) }));
  let clauseOut = '';
  try {
    execFileSync('node', [verifier, '--orig', origClauseDocx, '--new', slidClauseDocx, '--allow-paras', '2'], {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'pipe']
    });
    // capture stderr by running with combined stream via spawnSync? Use stderr via shell-free node spawnSync
  } catch (err) {
    allOk = false;
    clauseOut = (err.stdout || '') + (err.stderr || '');
  }
  const { spawnSync } = await import('child_process');
  const sp = spawnSync('node', [verifier, '--orig', origClauseDocx, '--new', slidClauseDocx, '--allow-paras', '2'], { encoding: 'utf8' });
  const combined21 = (sp.stdout || '') + (sp.stderr || '');
  const reviewOk = sp.status === 0 && combined21.includes('REVIEW CIT_CLAUSE_ANCHOR P2 [3]');
  if (!reviewOk) allOk = false;
  const cueLine = combined21.split(/\r?\n/).find(l => l.includes('REVIEW CIT_CLAUSE_ANCHOR')) || 'MISSING_REVIEW';
  console.log(`${reviewOk ? 'OK  ' : 'BUG '} | 21. Intra-sentence comma-clause citation slide emits REVIEW cue | ${cueLine.trim()}`);

  if (!allOk) process.exit(1);
  console.log(`\nALL ${cases.length + 2}/${cases.length + 2} SELF-CONTAINED .DOCX TESTS PASSED!`);
} finally {
  fs.rmSync(tmpDir, { recursive: true, force: true });
}
