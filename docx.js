// 회의록을 Word(.docx)로 만든다. 사용자가 준 회의록 양식(1.docx)의 쪽 크기·글꼴·글머리표를 그대로 따른다.
// 본문 글 규칙: "## 제목", "- 항목"(두 칸 들여쓰면 하위 항목), "1. 번호 항목", "**굵게**"

export function parseRuns(t) {
  return String(t).split(/\*\*(.+?)\*\*/g).map((s, i) => ({ t: s.replace(/\*\*/g, ''), b: i % 2 === 1 })).filter((r) => r.t);
}

export function parseBody(text) {
  const out = [];
  let indents = []; // 지금 목록의 들여쓰기 깊이들
  let group = 0;
  for (const raw of String(text || '').split('\n')) {
    const line = raw.replace(/\t/g, '  ').replace(/\s+$/, '');
    if (!line.trim()) continue;
    const h = line.match(/^\s*#{1,6}\s+(.*)$/);
    if (h) { out.push({ type: 'h', runs: [{ t: h[1].replace(/\*\*/g, ''), b: true }] }); indents = []; group++; continue; }
    const li = line.match(/^(\s*)([-•*○▪]|\d+[.)])\s+(.*)$/);
    if (!li) { out.push({ type: 'p', runs: parseRuns(line.trim()) }); indents = []; group++; continue; }
    const pad = li[1].length;
    while (indents.length && pad < indents[indents.length - 1]) indents.pop();
    if (!indents.length || pad > indents[indents.length - 1]) indents.push(pad);
    out.push({ type: /\d/.test(li[2]) ? 'num' : 'li', level: Math.min(2, indents.length - 1), group, runs: parseRuns(li[3]) });
  }
  return out;
}

const x = (s) => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

function documentXml(blocks) {
  const nums = new Map(); // 번호 목록은 묶음마다 1부터 다시 센다
  const body = blocks.map((b) => {
    let ppr = '';
    if (b.type === 'h') ppr = '<w:pPr><w:keepNext/><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr>';
    if (b.type === 'li') ppr = `<w:pPr><w:numPr><w:ilvl w:val="${b.level}"/><w:numId w:val="1"/></w:numPr></w:pPr>`;
    if (b.type === 'num') {
      if (!nums.has(b.group)) nums.set(b.group, nums.size + 2);
      ppr = `<w:pPr><w:numPr><w:ilvl w:val="${b.level}"/><w:numId w:val="${nums.get(b.group)}"/></w:numPr></w:pPr>`;
    }
    return `<w:p>${ppr}${b.runs.map((r) => `<w:r>${r.b ? '<w:rPr><w:b/><w:bCs/></w:rPr>' : ''}<w:t xml:space="preserve">${x(r.t)}</w:t></w:r>`).join('')}</w:p>`;
  }).join('');
  return {
    nums: nums.size,
    xml: `${HEAD}<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/><w:cols w:space="425"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>`,
  };
}

function numberingXml(count) {
  const lvl = (i, fmt, text, font) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>${font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/><w:sz w:val="20"/></w:rPr>` : ''}</w:lvl>`;
  const bullets = lvl(0, 'bullet', '', 'Symbol') + lvl(1, 'bullet', 'o', 'Courier New') + lvl(2, 'bullet', '', 'Wingdings');
  const decimals = [0, 1, 2].map((i) => lvl(i, 'decimal', `%${i + 1}.`)).join('');
  let nums = '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  for (let n = 0; n < count; n++) nums += `<w:num w:numId="${n + 2}"><w:abstractNumId w:val="1"/>${[0, 1, 2].map((i) => `<w:lvlOverride w:ilvl="${i}"><w:startOverride w:val="1"/></w:lvlOverride>`).join('')}</w:num>`;
  return `${HEAD}<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>${bullets}</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>${decimals}</w:abstractNum>${nums}</w:numbering>`;
}

const STYLES = `${HEAD}<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="맑은 고딕" w:eastAsia="맑은 고딕" w:hAnsi="맑은 고딕" w:cs="Times New Roman"/><w:kern w:val="2"/><w:sz w:val="22"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="ko-KR" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/><w:qFormat/><w:pPr><w:widowControl w:val="0"/><w:wordWrap w:val="0"/><w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/></w:pPr></w:style></w:styles>`;
const SETTINGS = `${HEAD}<w:settings ${W}><w:defaultTabStop w:val="800"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:spaceForUL/><w:balanceSingleByteDoubleByteWidth/><w:doNotLeaveBackslashAlone/><w:ulTrailSpace/><w:doNotExpandShiftReturn/><w:adjustLineHeightInTable/><w:useFELayout/><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`;
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const TYPES = `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${CT}document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${CT}styles+xml"/><Override PartName="/word/settings.xml" ContentType="${CT}settings+xml"/><Override PartName="/word/numbering.xml" ContentType="${CT}numbering+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`;
const RELS = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`;
const DOC_RELS = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}styles" Target="styles.xml"/><Relationship Id="rId2" Type="${REL}settings" Target="settings.xml"/><Relationship Id="rId3" Type="${REL}numbering" Target="numbering.xml"/></Relationships>`;
const coreXml = (title) => `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${x(title)}</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString().slice(0, 19)}Z</dcterms:created></cp:coreProperties>`;

const CRC = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
const crc32 = (u) => { let c = 0xffffffff; for (const v of u) c = CRC[(c ^ v) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };

// 압축 없이 묶는 ZIP
function zip(files) {
  const enc = new TextEncoder();
  const now = new Date();
  const time = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const date = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  const parts = [];
  const central = [];
  let at = 0;
  for (const [name, text] of files) {
    const n = enc.encode(name);
    const d = enc.encode(text);
    const common = (v, o) => {
      v.setUint16(o, 20, true); v.setUint16(o + 4, 0, true); v.setUint16(o + 6, time, true); v.setUint16(o + 8, date, true);
      v.setUint32(o + 10, crc32(d), true); v.setUint32(o + 14, d.length, true); v.setUint32(o + 18, d.length, true); v.setUint16(o + 22, n.length, true);
    };
    const l = new DataView(new ArrayBuffer(30)); l.setUint32(0, 0x04034b50, true); common(l, 4);
    const c = new DataView(new ArrayBuffer(46)); c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); common(c, 6); c.setUint32(42, at, true);
    parts.push(l, n, d);
    central.push(c, n);
    at += 30 + n.length + d.length;
  }
  const size = central.reduce((a, p) => a + p.byteLength, 0);
  const e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, size, true); e.setUint32(16, at, true);
  return [...parts, ...central, e];
}

export const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
export function buildDocx(blocks, title, fileName) {
  const doc = documentXml(blocks);
  return new File(zip([
    ['[Content_Types].xml', TYPES], ['_rels/.rels', RELS], ['docProps/core.xml', coreXml(title)],
    ['word/document.xml', doc.xml], ['word/_rels/document.xml.rels', DOC_RELS], ['word/styles.xml', STYLES],
    ['word/settings.xml', SETTINGS], ['word/numbering.xml', numberingXml(doc.nums)],
  ]), fileName, { type: DOCX_TYPE });
}
