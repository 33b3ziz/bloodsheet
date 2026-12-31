// Writes small .xlsx files for the comparisons. Files are stored without compression.
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const FIRST_CUSTOM_FORMAT = 164

export const escapeXml = (text) =>
  String(text).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c])

const CRC = Uint32Array.from({ length: 256 }, (_, n) => {
  for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1
  return n >>> 0
})
const crc32 = (bytes) => {
  let crc = 0xffffffff
  for (const byte of bytes) crc = CRC[(crc ^ byte) & 0xff] ^ (crc >>> 8)
  return (crc ^ 0xffffffff) >>> 0
}

export function zip(parts) {
  const chunks = []
  const directory = []
  let offset = 0
  for (const [name, text] of Object.entries(parts)) {
    const data = Buffer.from(text)
    const own = Buffer.from(name)
    const shared = Buffer.alloc(26)
    shared.writeUInt16LE(20, 0)
    shared.writeUInt32LE(0x21, 8)
    shared.writeUInt32LE(crc32(data), 10)
    shared.writeUInt32LE(data.length, 14)
    shared.writeUInt32LE(data.length, 18)
    shared.writeUInt16LE(own.length, 22)
    chunks.push(Buffer.from('PK\x03\x04'), shared, own, data)
    const tail = Buffer.alloc(14)
    tail.writeUInt32LE(offset, 10)
    directory.push(Buffer.from('PK\x01\x02\x14\x00'), shared, tail, own)
    offset += 30 + own.length + data.length
  }
  const listing = Buffer.concat(directory)
  const count = Object.keys(parts).length
  const end = Buffer.alloc(18)
  end.writeUInt16LE(count, 4)
  end.writeUInt16LE(count, 6)
  end.writeUInt32LE(listing.length, 8)
  end.writeUInt32LE(offset, 12)
  return Buffer.concat([...chunks, listing, Buffer.from('PK\x05\x06'), end])
}

/**
 * A workbook with one sheet. `rows` is the inside of `<sheetData>`; style `n + 1` uses `codes[n]`;
 * `items` are the insides of the shared strings. `styles` and `theme` replace those parts' insides,
 * `head` and `tail` stand before and after the cells, `names` holds `<definedName>` tags, and
 * `links` holds the sheet's own `<Relationship>` tags.
 */
export function workbook({ rows, codes = [], items = [], cols = '', date1904 = false, styles, theme, head = '', tail = '', names = '', links = '' }) {
  const type = (part, kind) =>
    `<Override PartName="/xl/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${kind}+xml"/>`
  const relation = (id, kind, target) => `<Relationship Id="rId${id}" Type="${REL}/${kind}" Target="${target}"/>`
  const plain = 'fontId="0" fillId="0" borderId="0"'
  return zip({
    '[Content_Types].xml': `${HEAD}<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('workbook', 'sheet.main')}${type('worksheets/sheet1', 'worksheet')}${type('styles', 'styles')}${type('sharedStrings', 'sharedStrings')}</Types>`,
    '_rels/.rels': `${HEAD}<Relationships xmlns="${PACKAGE}/relationships">${relation(1, 'officeDocument', 'xl/workbook.xml')}</Relationships>`,
    'xl/workbook.xml': `${HEAD}<workbook ${NS} xmlns:r="${REL}">${date1904 ? '<workbookPr date1904="1"/>' : ''}<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>${names && `<definedNames>${names}</definedNames>`}</workbook>`,
    'xl/_rels/workbook.xml.rels': `${HEAD}<Relationships xmlns="${PACKAGE}/relationships">${relation(1, 'worksheet', 'worksheets/sheet1.xml')}${relation(2, 'styles', 'styles.xml')}${relation(3, 'sharedStrings', 'sharedStrings.xml')}${theme ? relation(4, 'theme', 'theme/theme1.xml') : ''}</Relationships>`,
    'xl/styles.xml': `${HEAD}<styleSheet ${NS}>${styles ?? `<numFmts count="${codes.length}">${codes.map((code, i) => `<numFmt numFmtId="${FIRST_CUSTOM_FORMAT + i}" formatCode="${escapeXml(code)}"/>`).join('')}</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" ${plain}/></cellStyleXfs><cellXfs count="${codes.length + 1}"><xf numFmtId="0" ${plain} xfId="0"/>${codes.map((_, i) => `<xf numFmtId="${FIRST_CUSTOM_FORMAT + i}" ${plain} xfId="0" applyNumberFormat="1"/>`).join('')}</cellXfs>`}</styleSheet>`,
    'xl/sharedStrings.xml': `${HEAD}<sst ${NS}>${items.map((item) => `<si>${item}</si>`).join('')}</sst>`,
    'xl/worksheets/sheet1.xml': `${HEAD}<worksheet ${NS} xmlns:r="${REL}">${head}${cols}<sheetData>${rows}</sheetData>${tail}</worksheet>`,
    ...(theme && { 'xl/theme/theme1.xml': `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements>${theme}</a:themeElements></a:theme>` }),
    ...(links && { 'xl/worksheets/_rels/sheet1.xml.rels': `${HEAD}<Relationships xmlns="${PACKAGE}/relationships">${links}</Relationships>` }),
  })
}
