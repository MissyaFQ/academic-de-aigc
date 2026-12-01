#!/usr/bin/env node
/**
 * verify_academic_docx.mjs (v2.0)
 * 学术文稿无损降 AI 改写终极严格校验脚本（零第三方依赖，仅用 Node.js 内置模块）。
 * 支持 .docx（含全包 SHA-256 与 styles.xml 样式解析）或单独的 document.xml。
 *
 * 用法：
 *   1) 列出正文段落索引与保护状态：
 *      node scripts/verify_academic_docx.mjs --list-paras <文稿.docx或document.xml>
 *
 *   2) 严格对比原稿与改稿（推荐配合 --allow-paras 白名单模式）：
 *      node scripts/verify_academic_docx.mjs \
 *        --orig <原稿.docx或document.xml> \
 *        --new  <改后.docx或document.xml> \
 *        [--allow-paras 10,12-15] \
 *        [--protect-paras 18,22] \
 *        [--body-start N] [--body-end N] \
 *        [--allow-highlight] [--allow-num-reorder] [--allow-cit-move] \
 *        [--allow-headings] [--no-protect-refs]
 *
 * 确定性阻断项（任意一项失败即退出码 1）：
 *   1. 严格 XML 1.0 良构性校验（全包所有 .xml/.rels）、ZIP 重复项与路径分隔符检查、
 *      以及除 word/document.xml 外全部 ZIP 部件的 SHA-256 逐字节比对
 *   2. 根节点命名空间声明一致 + 干净版 0 <w:highlight> 校验
 *   3. 段落总数一致 + 所有 <w:tbl> 整块逐字节一致（含表宽/网格/样式/文字）+ <w:sectPr> 一致
 *      + 图件/公式对象数一致
 *   4. 自动解析 word/styles.xml 保护中英文标题/题注/目录/脚注/参考文献样式 + <w:outlineLvl>
 *      + 参考文献区逐字节一致 + --allow-paras 白名单 / --protect-paras 黑名单保护
 *      + 已改写段内 <w:pPr> 与书签 ID（bookmarkStart/bookmarkEnd）保留校验
 *   5. 逐段引文编号多重集、顺序及所在句字符二元重合度校验（拦截 [2]->[3]、跨段挪动、
 *      以及同段内把引文挪到不相关论断后）+ 全文首次出现单调性校验
 *   6. 逐段“数值 + 比较符 + 负号 + 科学计数法 + 常见物理化学单位”绑定精确校验
 *      （拦截 25 ℃->65 ℃、10 mg->10 kg、−20 ℃->20 ℃、>0.05-><0.05 等）
 *   7. 逐段斜体术语计数与斜体属性校验（拦截去斜体及整处删除斜体术语）
 *   8. 逐段上下标计数与精确方向校验（拦截退化正体、缺失及 sub<->sup 互翻）
 *   9. 改写段基础标点与空格规范校验
 *
 * 验收边界说明：脚本可确定性拦截上述封装、结构、数据/单位、引文、斜体与上下标错误，
 * 但无法替代人工/模型对“句意微调是否改变限定强度”及“Word 实际分页渲染”的最终核验。
 */

import crypto from 'crypto';
import fs from 'fs';
import path from 'path';
import zlib from 'zlib';

const PROTECTED_STYLE_RE = /^(?:heading\s*[0-9]*|title|subtitle|caption|toc\s*[0-9]*|toc\s*heading|bibliography|footnote\s*text|endnote\s*text|header|footer|reference\s*heading\s*[0-9]*|标题\s*[0-9]*|题注|目录\s*[0-9]*|参考文献|页眉|页脚)$/i;

// Case-sensitive compound & simple scientific units (prevents matching e.g. 16S as seconds)
const UNIT_PART = [
  'mmol\\s*C/L', 'mmol/L', 'mol/L', 'mg/mL', 'μg/mL', 'µg/mL', 'ng/mL', 'g/L', 'mg/L', 'μg/L', 'µg/L',
  'CFU/mL', 'CFU/g', '个/mL', '个/g',
  'km/h', 'm/s(?:²|\\^2)?', 'kWh', 'MWh', 'GWh',
  'kPa', 'MPa', 'GPa', 'Pa', 'GHz', 'MHz', 'kHz', 'Hz',
  'mm²', 'cm²', 'm²', 'km²', 'mm³', 'cm³', 'm³',
  'km', 'cm', 'mm', 'μm', 'µm', 'nm',
  'kg', 'mg', 'μg', 'µg', 'ng', 'mmol', 'μmol', 'µmol', 'mol',
  'mL', 'μL', 'µL', 'dL',
  'mA', 'μA', 'kV', 'mV', 'kW', 'MW', 'kJ', 'MJ',
  'min', 'ms', 'μs', 'µs', 'ns',
  '°C', '°F', '℃', '℉', '%', '％', '‰', '°',
  'm', 's', 'h', 'd', 'g', 'L', 'A', 'V', 'W', 'J', 'K'
].join('|');

const NUM_DIGITS = '[0-9０-９]';
const NUMBER_EXPR_RE = new RegExp(
  `(?:[<>=≤≥≈±]\\s*)?` +
  `(?:(?<![0-9０-９A-Za-z_])[+\\-−–＋－]\\s*)?` +
  `(?:${NUM_DIGITS}{1,3}(?:[,，]${NUM_DIGITS}{3})+|[0-9０-９]+)` +
  `(?:[.．]${NUM_DIGITS}+)?` +
  `(?:[eE][+\\-−－]?${NUM_DIGITS}+)?` +
  `(?:\\s*(?:${UNIT_PART})(?![A-Za-zμµ]))?`,
  'g'
);

const CITATION_BODY = '[0-9０-９]+(?:\\s*[,，、;；\\-–—−~～]\\s*[0-9０-９]+)*';
const CITATION_RE = new RegExp(
  `\\[\\s*(${CITATION_BODY})\\s*\\]|［\\s*(${CITATION_BODY})\\s*］|【\\s*(${CITATION_BODY})\\s*】`,
  'g'
);

function parseIndexSpec(raw) {
  const out = new Set();
  for (const token of raw.split(',')) {
    const s = token.trim();
    if (!s) continue;
    const range = s.match(/^(\d+)\s*-\s*(\d+)$/);
    if (range) {
      const a = Number(range[1]), b = Number(range[2]);
      if (b < a) throw new Error(`Invalid index range "${s}"`);
      for (let k = a; k <= b; k++) out.add(k);
    } else if (/^\d+$/.test(s)) {
      out.add(Number(s));
    } else {
      throw new Error(`Invalid paragraph index "${s}" (use e.g. 10,12-15)`);
    }
  }
  return out;
}

function parseArgs(argv) {
  const args = {
    listParas: null,
    orig: null,
    newFile: null,
    allowParas: null,
    protectParas: new Set(),
    bodyStart: 0,
    bodyEnd: -1,
    allowHighlight: false,
    allowNumReorder: false,
    allowCitMove: false,
    allowHeadings: false,
    noProtectRefs: false
  };
  for (let i = 2; i < argv.length; i++) {
    const k = argv[i];
    if (k === '--list-paras') args.listParas = argv[++i];
    else if (k === '--orig') args.orig = argv[++i];
    else if (k === '--new') args.newFile = argv[++i];
    else if (k === '--allow-paras') args.allowParas = parseIndexSpec(argv[++i]);
    else if (k === '--protect-paras') args.protectParas = parseIndexSpec(argv[++i]);
    else if (k === '--body-start') args.bodyStart = Number(argv[++i]);
    else if (k === '--body-end') args.bodyEnd = Number(argv[++i]);
    else if (k === '--allow-highlight') args.allowHighlight = true;
    else if (k === '--allow-num-reorder') args.allowNumReorder = true;
    else if (k === '--allow-cit-move') args.allowCitMove = true;
    else if (k === '--allow-headings') args.allowHeadings = true;
    else if (k === '--no-protect-refs') args.noProtectRefs = true;
    else if (k === '--help' || k === '-h') {
      console.log(
        'Usage:\n' +
        '  node verify_academic_docx.mjs --list-paras <file.docx|document.xml>\n' +
        '  node verify_academic_docx.mjs --orig <file> --new <file> [--allow-paras 10,12-15] [--protect-paras 18,22] [--body-start N] [--body-end N] [--allow-highlight] [--allow-num-reorder] [--allow-cit-move] [--allow-headings] [--no-protect-refs]'
      );
      process.exit(0);
    } else {
      throw new Error(`Unknown option: ${k}`);
    }
  }
  if (args.listParas && (args.orig || args.newFile)) {
    throw new Error('--list-paras cannot be combined with --orig/--new');
  }
  if (!args.listParas && (!args.orig || !args.newFile)) {
    throw new Error('Provide --list-paras <file> OR both --orig <file> and --new <file>');
  }
  return args;
}

// ---------- Pure-Node ZIP Reader ----------
function readZipAllEntries(zipPath) {
  const buf = fs.readFileSync(zipPath);
  let eocd = -1;
  const minPos = Math.max(0, buf.length - 65557);
  for (let i = buf.length - 22; i >= minPos; i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error(`Not a valid ZIP/.docx archive: ${zipPath}`);
  const cdOffset = buf.readUInt32LE(eocd + 16);
  const cdEntries = buf.readUInt16LE(eocd + 10);
  const entries = new Map();
  const duplicateEntries = [];
  let ptr = cdOffset;
  for (let idx = 0; idx < cdEntries; idx++) {
    if (ptr + 46 > buf.length || buf.readUInt32LE(ptr) !== 0x02014b50) {
      throw new Error(`Corrupt ZIP central directory in ${zipPath}`);
    }
    const method = buf.readUInt16LE(ptr + 10);
    const compSize = buf.readUInt32LE(ptr + 20);
    const nameLen = buf.readUInt16LE(ptr + 28);
    const extraLen = buf.readUInt16LE(ptr + 30);
    const commentLen = buf.readUInt16LE(ptr + 32);
    const localOffset = buf.readUInt32LE(ptr + 42);
    const rawName = buf.toString('utf8', ptr + 46, ptr + 46 + nameLen);
    if (!rawName.endsWith('/')) {
      if (localOffset + 30 > buf.length || buf.readUInt32LE(localOffset) !== 0x04034b50) {
        throw new Error(`Corrupt ZIP local header for "${rawName}"`);
      }
      const lNameLen = buf.readUInt16LE(localOffset + 26);
      const lExtraLen = buf.readUInt16LE(localOffset + 28);
      const dataStart = localOffset + 30 + lNameLen + lExtraLen;
      if (dataStart + compSize > buf.length) {
        throw new Error(`Truncated ZIP entry "${rawName}"`);
      }
      if (entries.has(rawName)) duplicateEntries.push(rawName);
      entries.set(rawName, { rawName, method, dataStart, compSize });
    }
    ptr += 46 + nameLen + extraLen + commentLen;
  }
  function readBuffer(name) {
    const info = entries.get(name);
    if (!info) throw new Error(`Entry "${name}" not found in ${zipPath}`);
    const slice = buf.subarray(info.dataStart, info.dataStart + info.compSize);
    if (info.method === 0) return Buffer.from(slice);
    if (info.method === 8) return zlib.inflateRawSync(slice);
    throw new Error(`Unsupported ZIP compression method ${info.method} for "${name}"`);
  }
  return {
    entries,
    duplicateEntries,
    readBuffer,
    readText: name => readBuffer(name).toString('utf8')
  };
}

// ---------- Strict XML 1.0 Well-Formedness Validator ----------
function validateXmlWellFormed(xml, label = 'XML') {
  const s = xml.startsWith('\uFEFF') ? xml.slice(1) : xml;
  const len = s.length;
  let i = 0;
  const stack = [];
  let rootSeen = false;
  let rootNs = '';
  const nameStartRe = /^[:A-Za-z_\u00C0-\u02FF\u0370-\u037D\u037F-\u1FFF\u200C-\u200D\u2070-\u218F\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD]/;
  const nameRe = /^[:A-Za-z_\u00C0-\u02FF\u0370-\u037D\u037F-\u1FFF\u200C-\u200D\u2070-\u218F\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD][:A-Za-z0-9_.\-\u00B7\u00C0-\u02FF\u0300-\u1FFF\u200C-\u200D\u203F-\u2040\u2070-\u218F\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD]*/;

  function checkEntities(text, offset, context) {
    let pos = 0;
    while (pos < text.length) {
      const amp = text.indexOf('&', pos);
      if (amp === -1) break;
      const semi = text.indexOf(';', amp + 1);
      if (semi === -1 || semi - amp > 16) {
        throw new Error(`${label}: Unescaped '&' in ${context} at char ${offset + amp}`);
      }
      const ent = text.slice(amp + 1, semi);
      const validNamed = ent === 'amp' || ent === 'lt' || ent === 'gt' || ent === 'quot' || ent === 'apos';
      const validDec = /^#[0-9]+$/.test(ent);
      const validHex = /^#x[0-9A-Fa-f]+$/.test(ent);
      if (!validNamed && !validDec && !validHex) {
        throw new Error(`${label}: Invalid entity "&${ent};" in ${context} at char ${offset + amp}`);
      }
      pos = semi + 1;
    }
  }

  function skipWs() {
    while (i < len && (s[i] === ' ' || s[i] === '\t' || s[i] === '\r' || s[i] === '\n')) i++;
  }

  while (i < len) {
    const lt = s.indexOf('<', i);
    const textEnd = lt === -1 ? len : lt;
    if (textEnd > i) {
      const txt = s.slice(i, textEnd);
      if (stack.length === 0) {
        if (txt.trim().length > 0) throw new Error(`${label}: Non-whitespace content outside root element at char ${i}`);
      } else {
        if (txt.includes(']]>')) throw new Error(`${label}: Illegal "]]>" in text node at char ${i}`);
        checkEntities(txt, i, 'text');
      }
      i = textEnd;
    }
    if (i >= len) break;

    if (s.startsWith('<!--', i)) {
      const end = s.indexOf('-->', i + 4);
      if (end === -1) throw new Error(`${label}: Unclosed XML comment at char ${i}`);
      const body = s.slice(i + 4, end);
      if (body.includes('--') || body.endsWith('-')) throw new Error(`${label}: Illegal "--" in XML comment at char ${i}`);
      i = end + 3;
    } else if (s.startsWith('<![CDATA[', i)) {
      if (stack.length === 0) throw new Error(`${label}: CDATA outside root element at char ${i}`);
      const end = s.indexOf(']]>', i + 9);
      if (end === -1) throw new Error(`${label}: Unclosed CDATA at char ${i}`);
      i = end + 3;
    } else if (s.startsWith('<?', i)) {
      const end = s.indexOf('?>', i + 2);
      if (end === -1) throw new Error(`${label}: Unclosed processing instruction at char ${i}`);
      if (i > 0 && s.slice(i + 2, end).trimStart().toLowerCase().startsWith('xml') &&
          (s[i + 5] === ' ' || s[i + 5] === '\t' || s[i + 5] === '\r' || s[i + 5] === '\n' || s[i + 5] === '?')) {
        throw new Error(`${label}: XML declaration must appear at byte 0 (found at char ${i})`);
      }
      i = end + 2;
    } else if (s.startsWith('<!DOCTYPE', i)) {
      const end = s.indexOf('>', i + 9);
      if (end === -1) throw new Error(`${label}: Unclosed DOCTYPE at char ${i}`);
      i = end + 1;
    } else if (s.startsWith('</', i)) {
      i += 2;
      const m = nameRe.exec(s.slice(i));
      if (!m) throw new Error(`${label}: Invalid closing tag name at char ${i}`);
      const tagName = m[0];
      i += tagName.length;
      skipWs();
      if (s[i] !== '>') throw new Error(`${label}: Expected '>' in closing tag </${tagName}> at char ${i}`);
      i++;
      if (stack.length === 0) throw new Error(`${label}: Unexpected closing tag </${tagName}> at char ${i}`);
      const expected = stack.pop();
      if (expected !== tagName) {
        throw new Error(`${label}: Mismatched closing tag </${tagName}> (expected </${expected}>) at char ${i}`);
      }
    } else {
      const isRoot = stack.length === 0;
      if (isRoot) {
        if (rootSeen) throw new Error(`${label}: Multiple root elements at char ${i}`);
        rootSeen = true;
      }
      i++;
      if (!nameStartRe.test(s[i] || '')) throw new Error(`${label}: Invalid tag start at char ${i}`);
      const m = nameRe.exec(s.slice(i));
      if (!m) throw new Error(`${label}: Invalid tag name at char ${i}`);
      const tagName = m[0];
      i += tagName.length;

      const attrs = new Map();
      let selfClose = false;
      while (i < len) {
        const wsStart = i;
        skipWs();
        if (s[i] === '>') { i++; break; }
        if (s.startsWith('/>', i)) { selfClose = true; i += 2; break; }
        if (i === wsStart) throw new Error(`${label}: Missing whitespace before attribute in <${tagName}> at char ${i}`);
        const am = nameRe.exec(s.slice(i));
        if (!am) throw new Error(`${label}: Invalid attribute name in <${tagName}> at char ${i}`);
        const attrName = am[0];
        if (attrs.has(attrName)) throw new Error(`${label}: Duplicate attribute "${attrName}" in <${tagName}> at char ${i}`);
        i += attrName.length;
        skipWs();
        if (s[i] !== '=') throw new Error(`${label}: Expected '=' after attribute "${attrName}" at char ${i}`);
        i++;
        skipWs();
        const q = s[i];
        if (q !== '"' && q !== "'") throw new Error(`${label}: Attribute "${attrName}" value must be quoted at char ${i}`);
        i++;
        const valStart = i;
        const valEnd = s.indexOf(q, i);
        if (valEnd === -1) throw new Error(`${label}: Unclosed attribute "${attrName}" at char ${valStart}`);
        const val = s.slice(valStart, valEnd);
        if (val.includes('<')) throw new Error(`${label}: Unescaped '<' in attribute "${attrName}" at char ${valStart}`);
        checkEntities(val, valStart, `attribute "${attrName}"`);
        attrs.set(attrName, val);
        i = valEnd + 1;
      }
      if (isRoot) {
        rootNs = [...attrs.entries()]
          .filter(([k]) => k === 'xmlns' || k.startsWith('xmlns:'))
          .sort((a, b) => a[0].localeCompare(b[0]))
          .map(([k, v]) => `${k}=${v}`)
          .join(';');
      }
      if (!selfClose) stack.push(tagName);
    }
  }
  if (!rootSeen) throw new Error(`${label}: Empty XML document (no root element)`);
  if (stack.length > 0) throw new Error(`${label}: Unclosed XML tag(s): ${stack.join(' -> ')}`);
  return rootNs;
}

function parseStylesMap(stylesXml) {
  const map = new Map(); // styleId -> { name, hasOutlineLvl }
  if (!stylesXml) return map;
  for (const m of stylesXml.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const idMatch = m[1].match(/w:styleId="([^"]+)"/);
    if (!idMatch) continue;
    const id = idMatch[1];
    const nameMatch = m[2].match(/<w:name\s+w:val="([^"]+)"/);
    const hasOutlineLvl = /<w:outlineLvl\b/.test(m[2]);
    map.set(id, { name: nameMatch ? nameMatch[1] : id, hasOutlineLvl });
  }
  return map;
}

function loadInputDocument(filePath, fullPackageAudit) {
  const abs = path.resolve(filePath);
  const lower = abs.toLowerCase();
  if (lower.endsWith('.xml')) {
    const xml = fs.readFileSync(abs, 'utf8');
    const rootNs = validateXmlWellFormed(xml, path.basename(abs));
    const siblingStyles = path.join(path.dirname(abs), 'styles.xml');
    const stylesXml = fs.existsSync(siblingStyles) ? fs.readFileSync(siblingStyles, 'utf8') : null;
    return { kind: 'xml', xml, rootNs, stylesMap: parseStylesMap(stylesXml), partHashes: null, zipErrors: [] };
  }
  if (lower.endsWith('.docx')) {
    const zip = readZipAllEntries(abs);
    const zipErrors = [];
    for (const dup of zip.duplicateEntries) zipErrors.push(`Duplicate ZIP entry: "${dup}"`);
    for (const rawName of zip.entries.keys()) {
      if (rawName.includes('\\') || rawName.startsWith('/') || rawName.split('/').includes('..')) {
        zipErrors.push(`Invalid or unsafe ZIP entry path: "${rawName}"`);
      }
    }
    for (const req of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml']) {
      if (!zip.entries.has(req)) zipErrors.push(`Missing required OOXML root entry: "${req}"`);
    }
    const partHashes = new Map();
    if (fullPackageAudit) {
      for (const name of zip.entries.keys()) {
        const buf = zip.readBuffer(name);
        if (name.toLowerCase().endsWith('.xml') || name.toLowerCase().endsWith('.rels')) {
          try {
            validateXmlWellFormed(buf.toString('utf8'), `${path.basename(abs)}:${name}`);
          } catch (err) {
            zipErrors.push(err.message);
          }
        }
        if (name !== 'word/document.xml') {
          partHashes.set(name, crypto.createHash('sha256').update(buf).digest('hex'));
        }
      }
    }
    const xml = zip.readText('word/document.xml');
    const rootNs = validateXmlWellFormed(xml, `${path.basename(abs)}:word/document.xml`);
    const stylesXml = zip.entries.has('word/styles.xml') ? zip.readText('word/styles.xml') : null;
    return { kind: 'docx', xml, rootNs, stylesMap: parseStylesMap(stylesXml), partHashes, zipErrors };
  }
  throw new Error(`Unsupported file type (expected .docx or .xml): ${filePath}`);
}

const decodeXml = s => s
  .replace(/&amp;/g, '&')
  .replace(/&lt;/g, '<')
  .replace(/&gt;/g, '>')
  .replace(/&quot;/g, '"')
  .replace(/&apos;/g, "'");

function extractBodyStructure(xml) {
  const bs = xml.indexOf('<w:body>') + '<w:body>'.length;
  const be = xml.lastIndexOf('</w:body>');
  if (bs < 8 || be < bs) throw new Error('Invalid OOXML: missing <w:body>...</w:body>');
  const body = xml.slice(bs, be);

  const tables = [];
  const tagRe = /<(\/?)([\w:]+)(\s[^>]*)?(\/?)>/g;
  {
    let m, tDepth = 0, tStart = -1;
    while ((m = tagRe.exec(body)) !== null) {
      if (m[2] !== 'w:tbl' || m[4] === '/') continue;
      if (m[1] !== '/') { if (tDepth === 0) tStart = m.index; tDepth++; }
      else {
        tDepth--;
        if (tDepth === 0 && tStart >= 0) {
          tables.push({ start: tStart, end: m.index + m[0].length, xml: body.slice(tStart, m.index + m[0].length) });
          tStart = -1;
        }
      }
    }
  }

  const sectPrs = body.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g) || [];

  const paras = [];
  tagRe.lastIndex = 0;
  let m, pDepth = 0, pStart = -1;
  while ((m = tagRe.exec(body)) !== null) {
    if (m[2] !== 'w:p' || m[4] === '/') continue;
    if (m[1] !== '/') { if (pDepth === 0) pStart = m.index; pDepth++; }
    else {
      pDepth--;
      if (pDepth === 0 && pStart >= 0) {
        const pEnd = m.index + m[0].length;
        const inTable = tables.some(t => pStart >= t.start && pEnd <= t.end);
        paras.push({ xml: body.slice(pStart, pEnd), inTable });
        pStart = -1;
      }
    }
  }
  return { paras, tables, sectPrs };
}

function getPlain(pXml) {
  return [...pXml.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map(x => decodeXml(x[1])).join('');
}

function getPPr(pXml) {
  const m = pXml.match(/^<w:p\b[^>]*>(<w:pPr>[\s\S]*?<\/w:pPr>)?/);
  return m && m[1] ? m[1] : '';
}

function getBookmarkSignature(pXml) {
  const starts = [...pXml.matchAll(/<w:bookmarkStart\b[^>]*w:id="([^"]+)"[^>]*\/>/g)].map(m => `S:${m[1]}`);
  const ends = [...pXml.matchAll(/<w:bookmarkEnd\b[^>]*w:id="([^"]+)"[^>]*\/>/g)].map(m => `E:${m[1]}`);
  return [...starts, ...ends].sort().join(',');
}

function getProtectedReason(p, idx, refStart, stylesMap, noProtectRefs) {
  if (p.inTable) return 'table';
  const plain = getPlain(p.xml);
  if (!noProtectRefs) {
    if (refStart >= 0 && idx >= refStart) return 'ref';
    if (/^\s*(?:\[\d+\]|［\d+］|【\d+】)/.test(plain)) return 'ref';
  }
  const pPr = getPPr(p.xml);
  if (/<w:outlineLvl\b/.test(pPr)) return 'heading(outlineLvl)';
  const stMatch = pPr.match(/<w:pStyle\s+w:val="([^"]+)"/);
  if (stMatch) {
    const stId = stMatch[1];
    const info = stylesMap.get(stId);
    const resolvedName = info ? info.name : stId;
    if (PROTECTED_STYLE_RE.test(stId) || PROTECTED_STYLE_RE.test(resolvedName)) {
      return `style(${resolvedName})`;
    }
    if (info && info.hasOutlineLvl) {
      return `heading(${resolvedName})`;
    }
  }
  return null;
}

function getRuns(pXml) {
  return [...pXml.matchAll(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g)].map(m => {
    const rx = m[0];
    const rPr = (rx.match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || [''])[0];
    const isItalic = /<w:i(?:\s|\/|>)/.test(rPr) && !/<w:i\s+w:val="0"/.test(rPr);
    const vertAlign = (rPr.match(/w:vertAlign w:val="([^"]+)"/) || [null, 'normal'])[1];
    const text = [...rx.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map(x => decodeXml(x[1])).join('');
    return { isItalic, vertAlign, text };
  });
}

function extractNumericExprs(text) {
  const withoutCits = text.replace(CITATION_RE, ' ');
  return [...withoutCits.matchAll(NUMBER_EXPR_RE)].map(m => m[0].replace(/\s+/g, ''));
}

function extractCitationsFromText(text) {
  const nums = [];
  for (const m of text.matchAll(CITATION_RE)) {
    const body = m[1] || m[2] || m[3] || '';
    const norm = body.replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
    for (const part of norm.split(/[,，、;；]/)) {
      const range = part.split(/[-–—−~～]/).map(s => Number(s.trim()));
      if (range.length === 2 && !Number.isNaN(range[0]) && !Number.isNaN(range[1]) && range[1] >= range[0] && range[1] - range[0] <= 30) {
        for (let k = range[0]; k <= range[1]; k++) nums.push(k);
      } else if (!Number.isNaN(range[0])) {
        nums.push(range[0]);
      }
    }
  }
  return nums;
}

function extractSentenceCitations(text) {
  const sents = text.split(/[。！？]/).map(s => s.trim()).filter(Boolean);
  const map = new Map();
  sents.forEach((s, idx) => {
    for (const c of extractCitationsFromText(s)) {
      if (!map.has(c)) map.set(c, []);
      map.get(c).push({ idx, sent: s });
    }
  });
  return { sentCount: sents.length, sents, map };
}

const CLAUSE_BREAK_RE = /[，,。！？!?；;：:\n]|(?<![0-9０-９])\.(?![0-9０-９])/g;

function extractClauseAnchors(text) {
  const masked = text.replace(CITATION_RE, m => ' '.repeat(m.length));
  const bounds = [0];
  for (const m of masked.matchAll(CLAUSE_BREAK_RE)) bounds.push(m.index + m[0].length);
  const anchors = [];
  for (const m of text.matchAll(CITATION_RE)) {
    let clause = 0;
    for (let k = 0; k < bounds.length; k++) {
      if (bounds[k] <= m.index) clause = k;
      else break;
    }
    let excerpt = masked.slice(bounds[clause], m.index);
    if (!excerpt.trim() && clause > 0) {
      clause--;
      excerpt = masked.slice(bounds[clause], Math.max(bounds[clause], bounds[clause + 1] - 1));
    }
    anchors.push({ raw: m[0].replace(/\s+/g, ''), clause, text: excerpt.replace(/\s+/g, ' ').trim() });
  }
  return anchors;
}

function charBigrams(str) {
  const clean = str.replace(CITATION_RE, '').replace(/[\s，。、；：！？（）()\-—,.]/g, '');
  const set = new Set();
  for (let i = 0; i < clean.length - 1; i++) set.add(clean.slice(i, i + 2));
  return set;
}

function bigramOverlap(a, b) {
  const sa = charBigrams(a);
  const sb = charBigrams(b);
  if (sa.size === 0 || sb.size === 0) return 1;
  let inter = 0;
  for (const x of sa) if (sb.has(x)) inter++;
  return inter / Math.min(sa.size, sb.size);
}

function multisetKey(arr) {
  return [...arr].sort((a, b) => String(a).localeCompare(String(b))).join('|');
}

function extractParaItalicCounts(pXml) {
  const runs = getRuns(pXml);
  const counts = new Map();
  const pushParts = buf => {
    for (const part of buf.split(/[\/、，,;；（）()]+/)) {
      const cleaned = part.trim();
      if (cleaned.length >= 3 && /[A-Za-z]/.test(cleaned)) {
        counts.set(cleaned, (counts.get(cleaned) || 0) + 1);
      }
    }
  };
  let buf = '';
  for (const r of runs) {
    if (r.isItalic) buf += r.text;
    else { if (buf) pushParts(buf); buf = ''; }
  }
  if (buf) pushParts(buf);
  return counts;
}

function extractParaScriptCounts(pXml) {
  const runs = getRuns(pXml);
  const items = new Map();
  for (let j = 0; j < runs.length; j++) {
    if (runs[j].vertAlign === 'normal') continue;
    const sc = runs[j].text.trim();
    if (!sc || new RegExp(`^(?:${CITATION_RE.source})$`).test(sc)) continue;
    const prev = j > 0 ? runs[j - 1].text : '';
    const stem = (prev.match(/[A-Za-zμΔ0-9]+$/) || [''])[0];
    if (stem && (stem + sc).length >= 2) {
      const key = `${stem + sc}\t${runs[j].vertAlign}`;
      items.set(key, (items.get(key) || 0) + 1);
    }
  }
  return items;
}

function detectRefStartIndex(paras) {
  for (let i = paras.length - 1; i >= 0; i--) {
    const t = getPlain(paras[i].xml).replace(/\s+/g, '');
    if (t === '参考文献' || /^参考文献[：:]?$/.test(t) || /^references[：:]?$/i.test(t)) return i;
  }
  return -1;
}

function main() {
  let args;
  try {
    args = parseArgs(process.argv);
  } catch (err) {
    console.error(`FAIL: ${err.message}`);
    process.exit(1);
  }

  // Mode 1: --list-paras
  if (args.listParas) {
    try {
      const doc = loadInputDocument(args.listParas, false);
      const { paras } = extractBodyStructure(doc.xml);
      const refStart = args.noProtectRefs ? -1 : detectRefStartIndex(paras);
      console.log('# Index (0-based)\tStatus\tPreview');
      for (let i = 0; i < paras.length; i++) {
        const plain = getPlain(paras[i].xml).replace(/\s+/g, ' ').trim();
        const reason = getProtectedReason(paras[i], i, refStart, doc.stylesMap, args.noProtectRefs);
        const status = reason ? `protected(${reason})` : (plain ? 'editable' : 'empty');
        console.log(`P${i}\t${status}\t${plain.slice(0, 120)}`);
      }
      process.exit(0);
    } catch (err) {
      console.error(`FAIL: ${err.message}`);
      process.exit(1);
    }
  }

  // Mode 2: Strict verification (--orig vs --new)
  let failures = 0;
  let origDoc, newDoc;
  try {
    origDoc = loadInputDocument(args.orig, true);
  } catch (err) {
    console.error(`[1] FAIL: Original document invalid XML/ZIP: ${err.message}`);
    process.exit(1);
  }
  try {
    newDoc = loadInputDocument(args.newFile, true);
  } catch (err) {
    console.error(`[1] FAIL: Rewritten document invalid XML/ZIP: ${err.message}`);
    process.exit(1);
  }

  // 1. Strict XML 1.0 + full ZIP SHA-256 + root namespaces + highlights
  let pkgDiffs = 0;
  if (newDoc.zipErrors.length > 0) {
    for (const e of newDoc.zipErrors) console.error(`  FAIL ZIP/XML: ${e}`);
    pkgDiffs += newDoc.zipErrors.length;
  }
  if (origDoc.kind === 'docx' && newDoc.kind === 'docx') {
    const allKeys = new Set([...origDoc.partHashes.keys(), ...newDoc.partHashes.keys()]);
    for (const part of [...allKeys].sort()) {
      const h1 = origDoc.partHashes.get(part);
      const h2 = newDoc.partHashes.get(part);
      if (h1 !== h2) {
        console.error(`  FAIL PKG_PART_CHANGED: "${part}" (${!h1 ? 'added' : !h2 ? 'removed' : 'SHA-256 mismatch'})`);
        pkgDiffs++;
      }
    }
  }
  const nsDiff = origDoc.rootNs !== newDoc.rootNs;
  if (nsDiff) console.error('  FAIL ROOT_NS_CHANGED: <w:document> namespace declarations changed!');
  const hlCount = (newDoc.xml.match(/<w:highlight\b/gi) || []).length;
  if (!args.allowHighlight && hlCount !== 0) {
    console.error(`  FAIL HIGHLIGHT: Found ${hlCount} <w:highlight> tag(s) in clean submission copy!`);
  }
  const pkgStatus = (origDoc.kind === 'docx' && newDoc.kind === 'docx') ? `non_doc_parts_checked=${origDoc.partHashes.size}` : 'xml_mode';
  console.log(`[1] Strict XML 1.0 & Package: ${pkgStatus}, pkg_diffs=${pkgDiffs}, ns_diff=${nsDiff ? 1 : 0}, highlights=${hlCount}`);
  if (pkgDiffs > 0 || nsDiff || (!args.allowHighlight && hlCount !== 0)) failures++;

  // 2. Body structure: paras, tables, sectPr, drawings, math
  const origStruct = extractBodyStructure(origDoc.xml);
  const newStruct = extractBodyStructure(newDoc.xml);
  const origParas = origStruct.paras;
  const newParas = newStruct.paras;
  const count = Math.min(origParas.length, newParas.length);

  let structErrs = 0;
  if (origParas.length !== newParas.length) {
    console.error(`  FAIL PARA_COUNT: orig=${origParas.length} -> new=${newParas.length}`);
    structErrs++;
  }
  if (origStruct.tables.length !== newStruct.tables.length) {
    console.error(`  FAIL TABLE_COUNT: orig=${origStruct.tables.length} -> new=${newStruct.tables.length}`);
    structErrs++;
  } else {
    for (let k = 0; k < origStruct.tables.length; k++) {
      if (origStruct.tables[k].xml !== newStruct.tables[k].xml) {
        console.error(`  FAIL TABLE_MODIFIED: Table #${k + 1} XML modified (width, grid, styling, or text changed)!`);
        structErrs++;
      }
    }
  }
  if (JSON.stringify(origStruct.sectPrs) !== JSON.stringify(newStruct.sectPrs)) {
    console.error('  FAIL SECTPR_MODIFIED: Page layout / header-footer <w:sectPr> changed!');
    structErrs++;
  }
  for (let i = 0; i < count; i++) {
    const od = (origParas[i].xml.match(/<w:drawing\b|<w:pict\b|<m:oMath\b|<m:oMathPara\b/g) || []).length;
    const nd = (newParas[i].xml.match(/<w:drawing\b|<w:pict\b|<m:oMath\b|<m:oMathPara\b/g) || []).length;
    if (od !== nd) {
      console.error(`  FAIL OBJECT_COUNT P${i}: drawing/math objects changed (${od} -> ${nd})!`);
      structErrs++;
    }
  }
  console.log(`[2] Body Structure: paras=${origParas.length}/${newParas.length}, tables=${origStruct.tables.length}/${newStruct.tables.length}, errors=${structErrs}`);
  if (structErrs > 0) failures++;

  // 3. Whitelist, protected styles/headings/refs, pPr & bookmark preservation
  const refStart = args.noProtectRefs ? -1 : detectRefStartIndex(origParas);
  let scopeErrs = 0;
  let pPrErrs = 0;
  let bmkErrs = 0;
  const changedParaIds = [];

  if (args.allowParas) {
    for (const pid of args.allowParas) {
      if (pid < 0 || pid >= origParas.length) {
        console.error(`  FAIL ALLOW_OUT_OF_RANGE: P${pid} outside 0..${origParas.length - 1}`);
        scopeErrs++;
      }
    }
  }

  for (let i = 0; i < count; i++) {
    const sameXml = origParas[i].xml === newParas[i].xml;
    if (!sameXml) changedParaIds.push(i);
    if (sameXml) continue;

    const reason = getProtectedReason(origParas[i], i, refStart, origDoc.stylesMap, args.noProtectRefs);
    const headingAllowed = args.allowHeadings && reason && (reason.startsWith('heading') || reason.startsWith('style(heading'));
    if (reason && !headingAllowed) {
      console.error(`  FAIL PROTECTED_MODIFIED P${i}: protected as ${reason}`);
      scopeErrs++;
    }
    if (args.protectParas.has(i)) {
      console.error(`  FAIL EXPLICIT_PROTECTED P${i}: listed in --protect-paras`);
      scopeErrs++;
    }
    if (args.allowParas && !args.allowParas.has(i)) {
      console.error(`  FAIL UNAUTHORIZED_EDIT P${i}: not listed in --allow-paras whitelist`);
      scopeErrs++;
    }
    if (getPPr(origParas[i].xml) !== getPPr(newParas[i].xml)) {
      console.error(`  FAIL PPR_MODIFIED P${i}: paragraph properties <w:pPr> changed!`);
      pPrErrs++;
    }
    const ob = getBookmarkSignature(origParas[i].xml);
    const nb = getBookmarkSignature(newParas[i].xml);
    if (ob !== nb) {
      console.error(`  FAIL BOOKMARK_MODIFIED P${i}: orig=[${ob}] -> new=[${nb}]`);
      bmkErrs++;
    }
  }
  console.log(`[3] Scope & Paragraph Guards: changed=${changedParaIds.length}, scope_errs=${scopeErrs}, pPr_errs=${pPrErrs}, bookmark_errs=${bmkErrs}`);
  if (scopeErrs || pPrErrs || bmkErrs) failures++;

  const startIdx = Math.max(0, args.bodyStart);
  const autoEnd = refStart > 0 ? refStart - 1 : count - 1;
  const endIdx = args.bodyEnd >= 0 ? Math.min(count - 1, args.bodyEnd) : autoEnd;

  // 4. Per-paragraph & global citation verification + intra-paragraph claim overlap
  let paraCitDiffs = 0;
  let citOrderDiffs = 0;
  let citClaimDrifts = 0;
  let intraParaReviews = 0;
  const origGlobalCits = [];
  const newGlobalCits = [];

  for (let i = startIdx; i <= endIdx && i < count; i++) {
    const op = getPlain(origParas[i].xml);
    const np = getPlain(newParas[i].xml);
    if (/^\s*(?:\[\d+\]|［\d+］|【\d+】)/.test(op)) continue;
    const oc = extractCitationsFromText(op);
    const nc = extractCitationsFromText(np);
    origGlobalCits.push(...oc);
    newGlobalCits.push(...nc);
    if (multisetKey(oc) !== multisetKey(nc)) {
      console.error(`  FAIL CIT_DIFF P${i}: orig=${JSON.stringify(oc)} -> new=${JSON.stringify(nc)}`);
      paraCitDiffs++;
    } else if (oc.length > 0 && op !== np) {
      if (!args.allowCitMove && JSON.stringify(oc) !== JSON.stringify(nc)) {
        console.error(`  FAIL CIT_ORDER_DIFF P${i}: orig=${JSON.stringify(oc)} -> new=${JSON.stringify(nc)}`);
        citOrderDiffs++;
      }
      const os = extractSentenceCitations(op);
      const ns = extractSentenceCitations(np);
      let paraHadDrift = false;
      for (const [cid, oEntries] of os.map.entries()) {
        const nEntries = ns.map.get(cid) || [];
        for (let k = 0; k < Math.min(oEntries.length, nEntries.length); k++) {
          const ov = bigramOverlap(oEntries[k].sent, nEntries[k].sent);
          if (ov < 0.25 && !args.allowCitMove) {
            console.error(`  FAIL CIT_CLAIM_DRIFT P${i} [${cid}]: supporting sentence overlap=${(ov * 100).toFixed(1)}% (<25%)`);
            citClaimDrifts++;
            paraHadDrift = true;
          } else if (os.sentCount === ns.sentCount && os.sentCount > 1 && oEntries[k].idx !== nEntries[k].idx) {
            console.warn(`  REVIEW CIT_SENT_POS P${i} [${cid}]: sentence index ${oEntries[k].idx} -> ${nEntries[k].idx} (overlap=${(ov * 100).toFixed(1)}%)`);
            intraParaReviews++;
          }
        }
      }
      if (!paraHadDrift) {
        const oa = extractClauseAnchors(op);
        const na = extractClauseAnchors(np);
        for (let k = 0; k < Math.min(oa.length, na.length); k++) {
          if (oa[k].raw !== na[k].raw || oa[k].text === na[k].text) continue;
          const cov = bigramOverlap(oa[k].text, na[k].text);
          if (cov < 0.45) {
            console.warn(`  REVIEW CIT_CLAUSE_ANCHOR P${i} ${oa[k].raw}: "${oa[k].text.slice(-48)}" -> "${na[k].text.slice(-48)}" (overlap=${(cov * 100).toFixed(1)}%)`);
            intraParaReviews++;
          }
        }
      }
    }
  }
  const seen = new Set(), firstOrder = [];
  for (const n of newGlobalCits) if (!seen.has(n)) { seen.add(n); firstOrder.push(n); }
  const monoBad = [];
  for (let i = 1; i < firstOrder.length; i++) {
    if (firstOrder[i] < firstOrder[i - 1]) monoBad.push(`${firstOrder[i - 1]}->${firstOrder[i]}`);
  }
  console.log(`[4] Citations: total=${newGlobalCits.length} (${seen.size} unique), para_diffs=${paraCitDiffs}, order_diffs=${citOrderDiffs}, claim_drifts=${citClaimDrifts}, monotonic_issues=${monoBad.length}, reviews=${intraParaReviews}`);
  if (paraCitDiffs || citOrderDiffs || citClaimDrifts || monoBad.length || origGlobalCits.length !== newGlobalCits.length) {
    if (monoBad.length) console.error(`  FAIL CIT_MONOTONIC: ${monoBad.join(', ')}`);
    failures++;
  }

  // 5. Per-paragraph value + sign + comparator + unit-bound numeric verification
  let numValueDiffs = 0;
  let numOrderDiffs = 0;
  for (let i = startIdx; i <= endIdx && i < count; i++) {
    const a = extractNumericExprs(getPlain(origParas[i].xml));
    const b = extractNumericExprs(getPlain(newParas[i].xml));
    if (multisetKey(a) !== multisetKey(b)) {
      console.error(`  FAIL NUM_EXPR_DIFF P${i}: orig=${JSON.stringify(a)} -> new=${JSON.stringify(b)}`);
      numValueDiffs++;
    } else if (JSON.stringify(a) !== JSON.stringify(b)) {
      if (args.allowNumReorder) {
        console.warn(`  WARN NUM_REORDER P${i}: orig=${JSON.stringify(a)} -> new=${JSON.stringify(b)}`);
      } else {
        console.error(`  FAIL NUM_ORDER_DIFF P${i}: orig=${JSON.stringify(a)} -> new=${JSON.stringify(b)}`);
        numOrderDiffs++;
      }
    }
  }
  console.log(`[5] Numbers & Units: value_or_unit_diffs=${numValueDiffs}, order_diffs=${numOrderDiffs}`);
  if (numValueDiffs || numOrderDiffs) failures++;

  // 6. Per-paragraph italic term preservation & italicization
  let italicErrors = 0;
  let italicPairs = 0;
  for (let i = startIdx; i <= endIdx && i < count; i++) {
    if (origParas[i].inTable) continue;
    if (/^\s*(?:\[\d+\]|［\d+］|【\d+】)/.test(getPlain(origParas[i].xml))) continue;
    const origItalics = extractParaItalicCounts(origParas[i].xml);
    if (origItalics.size === 0) continue;
    italicPairs += origItalics.size;
    const newPlain = getPlain(newParas[i].xml);
    const newRuns = getRuns(newParas[i].xml);
    for (const [term, origCount] of origItalics.entries()) {
      let foundCount = 0;
      let pos = newPlain.indexOf(term);
      while (pos !== -1) {
        foundCount++;
        let cur = 0, allI = true;
        for (const r of newRuns) {
          const rs = cur, re = cur + r.text.length;
          cur = re;
          if (re > pos && rs < pos + term.length && !r.isItalic) allI = false;
        }
        if (!allI) {
          console.error(`  FAIL NON_ITALIC "${term}" in P${i}`);
          italicErrors++;
        }
        pos = newPlain.indexOf(term, pos + 1);
      }
      if (foundCount < origCount) {
        console.error(`  FAIL DELETED_ITALIC_TERM "${term}" in P${i} (orig=${origCount} -> new=${foundCount})`);
        italicErrors++;
      }
    }
  }
  console.log(`[6] Per-paragraph Italics (${italicPairs} para-term pairs): errors=${italicErrors}`);
  if (italicErrors) failures++;

  // 7. Per-paragraph super/subscript preservation & EXACT vertAlign direction
  let scriptErrors = 0;
  let scriptPairs = 0;
  for (let i = startIdx; i <= endIdx && i < count; i++) {
    if (origParas[i].inTable) continue;
    if (/^\s*(?:\[\d+\]|［\d+］|【\d+】)/.test(getPlain(origParas[i].xml))) continue;
    const origScripts = extractParaScriptCounts(origParas[i].xml);
    if (origScripts.size === 0) continue;
    scriptPairs += origScripts.size;
    const newPlain = getPlain(newParas[i].xml);
    const newRuns = getRuns(newParas[i].xml);
    for (const [key, origCount] of origScripts.entries()) {
      const [pat, expectedAlign] = key.split('\t');
      let foundMatched = 0;
      let pos = newPlain.indexOf(pat);
      while (pos !== -1) {
        let cur = 0, hasExpected = false, wrongAlign = null;
        for (const r of newRuns) {
          const rs = cur, re = cur + r.text.length;
          cur = re;
          if (re > pos && rs < pos + pat.length && r.vertAlign !== 'normal') {
            if (r.vertAlign === expectedAlign) hasExpected = true;
            else wrongAlign = r.vertAlign;
          }
        }
        if (hasExpected) foundMatched++;
        else if (wrongAlign) {
          console.error(`  FAIL WRONG_SCRIPT_DIR "${pat}" in P${i}: expected ${expectedAlign}, got ${wrongAlign}`);
          scriptErrors++;
        } else {
          console.error(`  FAIL PLAIN_SCRIPT "${pat}" in P${i}: expected ${expectedAlign}`);
          scriptErrors++;
        }
        pos = newPlain.indexOf(pat, pos + 1);
      }
      if (foundMatched < origCount) {
        console.error(`  FAIL MISSING_SCRIPT "${pat}" (${expectedAlign}) in P${i}: orig=${origCount} -> matched=${foundMatched}`);
        scriptErrors++;
      }
    }
  }
  console.log(`[7] Per-paragraph Scripts (${scriptPairs} para-script pairs): errors=${scriptErrors}`);
  if (scriptErrors) failures++;

  // 8. Punctuation, spacing & surface AI pattern scan on changed prose paragraphs
  let dblSp = 0, spCn = 0, unbal = 0;
  const aiHits = { 翻案腔: 0, 当时从句: 0, 前置话题壳: 0, 句首连接词: 0, 提示语冒号: 0 };
  const aiRe = {
    翻案腔: /不是[^。！？；]{1,25}而是/,
    当时从句: /(?:^|[。！？；])\s*当[^。！？；]{2,25}时[，,]/,
    前置话题壳: /(?:^|[。！？；，])\s*在[^。！？；，]{2,14}(?:层面|方面|背景下|视角下)(?:[，,]|上)/,
    句首连接词: /(?:^|[。！？])\s*(?:此外|另外|然而|总之|综上|综上所述|由此可见|值得注意的是|需要指出的是)[，,]/,
    提示语冒号: /(?:如下|包括|分为|分别为|具体如下|表现在|体现在|主要为)[：:]/
  };
  for (const i of changedParaIds) {
    if (i < startIdx || i > endIdx || newParas[i].inTable) continue;
    const np = getPlain(newParas[i].xml);
    if (/^\s*(?:\[\d+\]|［\d+］|【\d+】)/.test(np)) continue;
    if (/  +/.test(np)) { console.error(`  FAIL DBLSPACE P${i}`); dblSp++; }
    if (/\s[，。、；：！？（）《》“”]|[，。、；：！？（）《》“”]\s/.test(np)) {
      console.error(`  FAIL SP_CNPUNCT P${i}: ${np.slice(0, 80)}`);
      spCn++;
    }
    if ((np.match(/（/g) || []).length !== (np.match(/）/g) || []).length) {
      console.error(`  FAIL UNBAL_PAREN P${i}`);
      unbal++;
    }
    for (const [label, re] of Object.entries(aiRe)) {
      const m = np.match(re);
      if (m) {
        console.warn(`  WARN AI_PATTERN[${label}] P${i}: "${m[0]}"`);
        aiHits[label]++;
      }
    }
  }
  console.log(`[8] Punct/Space on changed paras: dblSp=${dblSp}, spCn=${spCn}, unbal=${unbal}`);
  console.log(`[9] Surface AI patterns on changed paras: ${JSON.stringify(aiHits)}`);
  if (dblSp || spCn || unbal) failures++;

  if (failures > 0) {
    console.error(`\nVERIFICATION FAILED (${failures} blocking check category(ies) failed).`);
    process.exit(1);
  }
  console.log('\nALL BLOCKING CHECKS PASSED.');
}

main();
