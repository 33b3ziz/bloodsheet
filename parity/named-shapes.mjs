// Draws every named shape in charts of several forms with both engines.
//
// REFERENCE=… node named-shapes.mjs BLOODSHEET FOLDER NAME…
//
// Prints for every shape whether both draw the same, and whether the reference draws it at all.

import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { openReference, ownAnswers } from './answers.mjs'
import { workbook } from './sheet-writer.mjs'

const [tool, folder, ...names] = process.argv.slice(2)
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006/relationships'
const DRAWINGS = 'http://schemas.openxmlformats.org/drawingml/2006'
const EMU = 9525
/** Width and height of the charts: a shape that fills one is as wide, as high or neither. */
const FORMS = [[200, 200], [347, 90], [61, 303], [240, 190]]
const VIEW = JSON.stringify({ x: 0, y: 0, width: 1200, height: 400 })

const SERIES = '<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser>'
const chart = `${HEAD}<c:chartSpace xmlns:c="${DRAWINGS}/chart" xmlns:a="${DRAWINGS}/main" xmlns:r="${RELATIONS}"><c:chart><c:plotArea><c:pieChart>${SERIES}</c:pieChart></c:plotArea></c:chart><c:userShapes r:id="rId1"/></c:chartSpace>`
const shapes = (name) =>
  `${HEAD}<c:userShapes xmlns:c="${DRAWINGS}/chart" xmlns:a="${DRAWINGS}/main" xmlns:cdr="${DRAWINGS}/chartDrawing"><cdr:relSizeAnchor><cdr:from><cdr:x>0</cdr:x><cdr:y>0</cdr:y></cdr:from><cdr:to><cdr:x>1</cdr:x><cdr:y>1</cdr:y></cdr:to><cdr:sp><cdr:nvSpPr><cdr:cNvPr id="2" name="s"/><cdr:cNvSpPr/></cdr:nvSpPr><cdr:spPr><a:prstGeom prst="${name}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></cdr:spPr></cdr:sp></cdr:relSizeAnchor></c:userShapes>`
const relation = (id, kind, target) => `<Relationship Id="${id}" Type="${RELATIONS}/${kind}" Target="${target}"/>`
const relations = (inside) => `${HEAD}<Relationships xmlns="${PACKAGE}">${inside}</Relationships>`
const placed = ([width, height], i) =>
  `<xdr:absoluteAnchor><xdr:pos x="${i * 300 * EMU}" y="0"/><xdr:ext cx="${width * EMU}" cy="${height * EMU}"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="c${i}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${DRAWINGS}/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>`

const book = (name) =>
  workbook({
    codes: ['0.00'],
    rows: '<row r="1"><c r="A1"><v>1</v></c></row>',
    head: '',
    tail: '<drawing r:id="d1"/>',
    links: relation('d1', 'drawing', '../drawings/drawing1.xml'),
    extra: {
      'xl/drawings/drawing1.xml': `${HEAD}<xdr:wsDr xmlns:xdr="${DRAWINGS}/spreadsheetDrawing" xmlns:c="${DRAWINGS}/chart" xmlns:a="${DRAWINGS}/main" xmlns:r="${RELATIONS}">${FORMS.map(placed).join('')}</xdr:wsDr>`,
      'xl/drawings/_rels/drawing1.xml.rels': relations(relation('rId1', 'chart', '../charts/chart0.xml')),
      'xl/charts/chart0.xml': chart,
      'xl/charts/_rels/chart0.xml.rels': relations(relation('rId1', 'chartUserShapes', '../drawings/shapes0.xml')),
      'xl/drawings/shapes0.xml': shapes(name),
    },
    types:
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart0.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
  })

const paths = (list) => list.commands.filter((command) => command.op === 'path' && /^#?aa0000/i.test(command.fill)).map((command) => command.commands)
const close = (a, b) => (typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) <= 1e-4 : a === b)
const same = (a, b) => a.length === b.length && a.every((step, i) => Object.keys({ ...step, ...b[i] }).every((key) => close(step[key], b[i][key])))

mkdirSync(folder, { recursive: true })
const tally = { same: 0, different: 0 }
const notDrawn = []
for (const name of names) {
  const file = join(folder, `${name}.xlsx`)
  writeFileSync(file, book(name))
  const reference = paths(JSON.parse(openReference(file).displayListForJson(0, VIEW)))
  const own = paths(ownAnswers(tool, file, [['displayListForJson', 0, VIEW]])[0])
  if (!reference.length) notDrawn.push(name)
  const isSame = reference.length === own.length && reference.every((path, i) => same(path, own[i]))
  tally[isSame ? 'same' : 'different']++
  if (isSame) continue
  const at = reference.findIndex((path, i) => !own[i] || !same(path, own[i]))
  const step = own[at] && reference[at].findIndex((one, i) => !own[at][i] || !same([one], [own[at][i]]))
  console.log(name, reference.length, own.length, own[at] ? `form ${at} step ${step}: ${JSON.stringify(reference[at][step])} ${JSON.stringify(own[at][step])}` : '')
}
console.log(JSON.stringify(tally), 'not drawn by the reference:', notDrawn.join(' '))
