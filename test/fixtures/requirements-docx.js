// A synthetic requirements document with the constructs a PLM system may key on.
// Built in code, so the repository never needs a real (proprietary) document.
import { crc32, deflateRawSync } from 'node:zlib';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

/** Zip with a data descriptor per entry, as streaming writers produce: the harder case to copy. */
export function zipStreamed(files) {
  const chunks = [];
  const directory = [];
  let offset = 0;
  const push = (b) => { chunks.push(b); offset += b.length; };
  for (const [name, text] of Object.entries(files)) {
    const data = Buffer.from(text, 'utf8');
    const packed = deflateRawSync(data);
    const label = Buffer.from(name, 'utf8');
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(8, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(0x5a21, 10);
    local.writeUInt16LE(label.length, 26);
    const sizes = Buffer.alloc(16);
    sizes.writeUInt32LE(0x08074b50, 0);
    sizes.writeUInt32LE(crc32(data) >>> 0, 4);
    sizes.writeUInt32LE(packed.length, 8);
    sizes.writeUInt32LE(data.length, 12);
    const record = Buffer.alloc(46);
    record.writeUInt32LE(0x02014b50, 0);
    record.writeUInt16LE(20, 4);
    record.writeUInt16LE(20, 6);
    record.writeUInt16LE(8, 8);
    record.writeUInt16LE(8, 10);
    record.writeUInt32LE(0x5a21, 12);
    sizes.copy(record, 16, 4, 16);
    record.writeUInt16LE(label.length, 28);
    record.writeUInt32LE(offset, 42);
    directory.push(record, label);
    for (const b of [local, label, packed, sizes]) push(b);
  }
  const start = offset;
  for (const b of directory) push(b);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(directory.length / 2, 8);
  end.writeUInt16LE(directory.length / 2, 10);
  end.writeUInt32LE(offset - start, 12);
  end.writeUInt32LE(start, 16);
  push(end);
  return new Uint8Array(Buffer.concat(chunks));
}

const relations = (list) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('')}</Relationships>`;

export function requirementsDocx({ protect, signed, lossy } = {}) {
  const mark = lossy ? ['', ''] : ['<w:bookmarkStart w:id="1" w:name="REQ_001"/>', '<w:bookmarkEnd w:id="1"/>'];
  const body = [
    '<w:p w14:paraId="00000001" w:rsidR="00A1"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Thermal limits</w:t></w:r></w:p>',
    `<w:p w14:paraId="00000002"><w:pPr><w:pStyle w:val="Requirement"/></w:pPr>${mark[0]}<w:r><w:t xml:space="preserve">The unit shall not </w:t></w:r><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/></w:rPr><w:t>exceed 85</w:t></w:r><w:r><w:t xml:space="preserve"> degC.</w:t></w:r>${mark[1]}</w:p>`,
    '<w:p w14:paraId="00000003"><w:bookmarkStart w:id="2" w:name="PART"/><w:r><w:t>inside</w:t></w:r><w:bookmarkEnd w:id="2"/><w:r><w:t xml:space="preserve"> outside</w:t></w:r></w:p>',
    '<w:p w14:paraId="00000004"><w:r><w:t xml:space="preserve">See </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF REQ_001 \\r \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1.1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>.</w:t></w:r></w:p>',
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="00000005"><w:sdt><w:sdtPr><w:alias w:val="Requirement ID"/><w:tag w:val="req-id"/><w:id w:val="42"/><w:dataBinding w:xpath="/r/id" w:storeItemID="{00000000-0000-0000-0000-000000000001}"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>REQ-001</w:t></w:r></w:sdtContent></w:sdt></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    '<w:p w14:paraId="00000006"><w:r><w:t>Obsolete sentence.</w:t></w:r></w:p><w:p w14:paraId="00000009"><w:r><w:t>Kept sentence.</w:t></w:r></w:p>',
    '<w:sdt><w:sdtPr><w:tag w:val="note"/><w:id w:val="43"/></w:sdtPr><w:sdtContent><w:p w14:paraId="00000007"><w:r><w:t>Free note</w:t></w:r></w:p></w:sdtContent></w:sdt>',
    '<w:p w14:paraId="00000008"><w:r><w:t>End.</w:t></w:r></w:p>',
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>',
  ].join('');
  const part = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const files = {
    '[Content_Types].xml': `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${part}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${part}.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="${part}.numbering+xml"/><Override PartName="/word/settings.xml" ContentType="${part}.settings+xml"/><Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>`,
    '_rels/.rels': relations([['rId1', `${OFFICE}/officeDocument`, 'word/document.xml'], ['rId2', `${OFFICE}/custom-properties`, 'docProps/custom.xml']]),
    'word/document.xml': `${HEAD}<w:document ${NS}><w:body>${body}</w:body></w:document>`,
    'word/_rels/document.xml.rels': relations([['rId1', `${OFFICE}/styles`, 'styles.xml'], ['rId2', `${OFFICE}/numbering`, 'numbering.xml'], ['rId3', `${OFFICE}/settings`, 'settings.xml'], ...(lossy ? [] : [['rId4', `${OFFICE}/customXml`, '../customXml/item1.xml']])]),
    'word/styles.xml': `${HEAD}<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="Requirement"><w:name w:val="Requirement"/><w:basedOn w:val="Normal"/></w:style></w:styles>`,
    'word/numbering.xml': `${HEAD}<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    'word/settings.xml': `${HEAD}<w:settings ${NS}>${protect ? `<w:documentProtection w:edit="${protect}" w:enforcement="1"/>` : ''}<w:defaultTabStop w:val="720"/></w:settings>`,
    'docProps/custom.xml': `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="PLM_ID"><vt:lpwstr>DOC-0001</vt:lpwstr></property></Properties>`,
  };
  if (!lossy) files['customXml/item1.xml'] = '<r><id>REQ-001</id></r>';
  if (signed) files['_xmlsignatures/origin.sigs'] = '';
  return zipStreamed(files);
}
