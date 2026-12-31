// Writes random .xlsx files with charts of every kind, and pictures, over their cells.
//
//   node random-charts.mjs FOLDER SEED COUNT
//
// PLAIN=1 leaves out what few files have, to find the simplest file that shows a difference.
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { randomSource } from './random.mjs'
import { escapeXml, workbook } from './sheet-writer.mjs'

const [folder, seed = '1', count = '20'] = process.argv.slice(2)
const source = randomSource(Number(seed))
const { whole, pick, some } = source
/** What few files have. */
const rare = (chance, make) => (source.random() < chance && !process.env.PLAIN ? make() : '')
const often = (chance, make) => (source.random() < chance ? make() : '')

const NAMES = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const ROWS = 14
const COLUMNS = 8
const EMU = 9525

const val = (name, value) => `<c:${name} val="${value}"/>`
const flag = (name) => val(name, pick(['0', '1', '1', 'true', 'false']))
const TEXTS = ['Sales', 'A longer name that has to be cut somewhere', 'x', 'Zürich', '売上高', 'Q1 & Q2', 'two  spaces', '']
const FORMATS = ['General', '0', '0.00', '#,##0', '0%', '0.0%', '#,##0.00;[Red]-#,##0.00', '"$"#,##0', '0.0"k"', 'm/d/yyyy', '0.00E+00', '#,##0;(#,##0);"-"', '?0.0?', '[$€-407]#,##0.0', '\\x0', '_(0_)', '[>5]0;1']

const color = () =>
  pick([
    () => `<a:srgbClr val="${pick(['FF0000', '00B050', '4472c4', 'FFC000', '000000'])}">${rare(0.2, () => `<a:alpha val="${whole(100001)}"/>`)}</a:srgbClr>`,
    () => `<a:schemeClr val="${pick(['accent1', 'accent2', 'accent6', 'tx1', 'bg1', 'dk2', 'lt2', 'hlink', 'phClr'])}">${rare(0.5, () => pick(['<a:lumMod val="75000"/>', '<a:lumMod val="40000"/><a:lumOff val="60000"/>', '<a:tint val="50000"/>', '<a:shade val="50000"/>', '<a:satMod val="120000"/>', '<a:alpha val="40000"/>', '<a:lumMod val="50%"/>']))}</a:schemeClr>`,
    () => `<a:sysClr val="windowText" lastClr="112233"/>`,
    () => `<a:prstClr val="${pick(['red', 'dkBlue', 'cornflowerBlue', 'nope'])}"/>`,
  ])()
const solid = () => `<a:solidFill>${color()}</a:solidFill>`
const fill = () =>
  pick([
    solid,
    solid,
    () => '<a:noFill/>',
    () => `<a:gradFill><a:gsLst>${some(2 + whole(3), (i) => `<a:gs pos="${i * 30000}">${color()}</a:gs>`).join('')}</a:gsLst></a:gradFill>`,
    () => `<a:pattFill prst="pct50"><a:fgClr>${color()}</a:fgClr>${often(0.7, () => `<a:bgClr>${color()}</a:bgClr>`)}</a:pattFill>`,
    () => '<a:blipFill/>',
  ])()
const line = () => `<a:ln${often(0.7, () => ` w="${pick([0, 3175, 9525, 19050, 28575, 400000])}"`)}>${pick([solid, solid, () => '<a:noFill/>', () => ''])()}</a:ln>`
const look = () => `<c:spPr>${often(0.7, fill)}${often(0.6, line)}</c:spPr>`

const letters = (tag) =>
  `<a:${tag}${often(0.6, () => ` sz="${pick([600, 800, 900, 1000, 1400, 1850, 3200])}"`)}${often(0.4, () => ` b="${pick(['0', '1'])}"`)}${rare(0.2, () => ' i="1"')}${rare(0.15, () => ` spc="${pick([-50, 100, 300])}"`)}>${often(0.5, solid)}${often(0.4, () => `<a:latin typeface="${pick(['Arial', '+mn-lt', '+mj-lt', 'Times New Roman'])}"/>`)}</a:${tag}>`
const textLook = () => `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>${letters('defRPr')}</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`
const run = (text) => `<a:r>${often(0.6, () => letters('rPr'))}<a:t>${escapeXml(text)}</a:t></a:r>`
const rich = (inside) => `<c:rich><a:bodyPr/><a:lstStyle/>${inside}</c:rich>`
const paragraph = (inside) => `<a:p>${often(0.5, () => `<a:pPr>${letters('defRPr')}</a:pPr>`)}${inside}</a:p>`

const title = () =>
  `<c:title>${pick([
    () => `<c:tx>${rich(some(1 + whole(2), () => paragraph(some(1 + whole(2), () => run(pick(TEXTS))).join(''))).join(''))}</c:tx>`,
    () => `<c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${escapeXml(pick(TEXTS))}</c:v></c:pt></c:strCache></c:strRef></c:tx>`,
    () => '',
  ])()}${often(0.3, () => val('overlay', '0'))}${often(0.3, textLook)}</c:title>`

const LABEL_PLACES = ['bestFit', 'ctr', 'inEnd', 'inBase', 'outEnd', 't', 'b', 'l', 'r']
const labelSwitches = () =>
  `${often(0.4, () => `<c:numFmt formatCode="${escapeXml(pick(FORMATS))}" sourceLinked="${whole(2)}"/>`)}${often(0.3, textLook)}${often(0.6, () => val('dLblPos', pick(LABEL_PLACES)))}${val('showLegendKey', whole(4) ? '0' : '1')}${flag('showVal')}${val('showCatName', whole(3) ? '0' : '1')}${val('showSerName', whole(4) ? '0' : '1')}${val('showPercent', whole(3) ? '0' : '1')}${val('showBubbleSize', whole(6) ? '0' : '1')}${often(0.3, () => `<c:separator>${pick([', ', '\n', '; ', ' '])}</c:separator>`)}`
const field = () => `<a:fld id="{0}" type="${pick(['SERIESNAME', 'CATEGORYNAME', 'VALUE', 'PERCENTAGE', 'CELLRANGE'])}"><a:t>[old]</a:t></a:fld>`
const pointLabel = () =>
  `<c:dLbl>${val('idx', whole(6))}${pick([
    () => val('delete', '1'),
    labelSwitches,
    () => `<c:tx>${rich(some(1 + whole(2), () => `<a:p>${some(1 + whole(3), () => (whole(2) ? field() : run(pick(TEXTS)))).join('')}</a:p>`).join(''))}</c:tx>${labelSwitches()}`,
  ])()}</c:dLbl>`
const labels = () => `<c:dLbls>${some(whole(3), pointLabel).join('')}${whole(8) ? labelSwitches() : val('delete', '1')}</c:dLbls>`

const number = () => pick([() => whole(100), () => whole(1000) / 10, () => whole(20) - 10, () => whole(9) * 1000, () => whole(100) / 1000])()
const cache = (kind, points, format) => `<c:${kind}>${often(0.8, () => `<c:formatCode>${escapeXml(format)}</c:formatCode>`)}<c:ptCount val="${points.length}"/>${points.map((point, i) => (point === null ? '' : `<c:pt idx="${i}"><c:v>${escapeXml(point)}</c:v></c:pt>`)).join('')}</c:${kind}>`
const letter = (col) => String.fromCharCode(65 + col)
const area = (col, rows) => `${pick(["Data", "'Data'"])}!$${letter(col)}$2:$${letter(col)}$${1 + rows}`
/** References whose cells aren't there keep what the file remembers. */
const reference = (col, rows) => (whole(3) ? area(col, rows) : pick(['Gone!$A$1:$A$4', '(Data!$A$1,Data!$A$3)', '[1]Data!$A$1:$A$3', 'Data!$B$2:$F$2']))
const numbers = (tag, length) => {
  const points = some(length, () => (whole(12) ? number() : null))
  const own = cache(whole(5) ? 'numCache' : 'numCache', points, pick(FORMATS))
  return `<c:${tag}>${whole(6) ? `<c:numRef><c:f>${escapeXml(reference(1 + whole(COLUMNS - 1), length))}</c:f>${own}</c:numRef>` : own.replaceAll('numCache', 'numLit')}</c:${tag}>`
}
const categories = (tag, length) => {
  const points = some(length, (i) => (whole(10) ? pick([`Item ${i + 1}`, pick(TEXTS), `${2000 + i}`, 'two\nlines']) : null))
  return `<c:${tag}>${pick([
    () => `<c:strRef><c:f>${escapeXml(reference(0, length))}</c:f>${cache('strCache', points, '').replace(/<c:formatCode>.*?<\/c:formatCode>/, '')}</c:strRef>`,
    () => `<c:strRef><c:f>${escapeXml(reference(0, length))}</c:f>${cache('strCache', points, '').replace(/<c:formatCode>.*?<\/c:formatCode>/, '')}</c:strRef>`,
    () => `<c:numRef><c:f>${escapeXml(reference(1, length))}</c:f>${cache('numCache', some(length, number), pick(FORMATS))}</c:numRef>`,
    () => `<c:multiLvlStrRef><c:f>Data!$A$2:$B$${1 + length}</c:f><c:multiLvlStrCache><c:ptCount val="${length}"/>${some(2, () => `<c:lvl>${some(length, (i) => `<c:pt idx="${i}"><c:v>L${i}</c:v></c:pt>`).join('')}</c:lvl>`).join('')}</c:multiLvlStrCache></c:multiLvlStrRef>`,
    () => `<c:strLit><c:ptCount val="${length}"/>${points.map((point, i) => (point === null ? '' : `<c:pt idx="${i}"><c:v>${escapeXml(point)}</c:v></c:pt>`)).join('')}</c:strLit>`,
  ])()}</c:${tag}>`
}
const marker = () => `<c:marker>${often(0.8, () => val('symbol', pick(['none', 'circle', 'dash', 'diamond', 'dot', 'plus', 'square', 'star', 'triangle', 'x', 'auto', 'picture'])))}${often(0.5, () => val('size', pick([2, 5, 7, 12, 72])))}${often(0.3, look)}</c:marker>`
const point = () => `<c:dPt>${val('idx', whole(6))}${often(0.3, marker)}${often(0.3, () => val('explosion', whole(60)))}${often(0.7, look)}</c:dPt>`

const series = (index, kind, length) => {
  const name = () => pick([() => `<c:tx><c:v>${escapeXml(pick(TEXTS))}</c:v></c:tx>`, () => `<c:tx><c:strRef><c:f>Data!$${letter(1 + (index % 6))}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Series ${index}</c:v></c:pt></c:strCache></c:strRef></c:tx>`, () => ''])()
  const has = { line: kind === 'line', points: kind === 'scatter' || kind === 'bubble' }
  return `<c:ser>${val('idx', index)}${val('order', index)}${name()}${often(0.5, look)}${often(kind === 'pie' || kind === 'doughnut' ? 0.3 : 0, () => val('explosion', whole(40)))}${often(has.line || kind === 'scatter' || kind === 'radar' ? 0.6 : 0.1, marker)}${some(often(0.4, () => 1) ? 1 + whole(3) : 0, point).join('')}${often(0.45, labels)}${has.points ? `${often(0.8, () => (whole(5) ? numbers('xVal', length) : categories('xVal', length)))}${numbers('yVal', length)}${kind === 'bubble' ? numbers('bubbleSize', length) : ''}` : `${often(0.9, () => categories('cat', length))}${numbers('val', length)}`}${often(has.line ? 0.3 : 0, () => flag('smooth'))}</c:ser>`
}

const grouping = (choices) => often(0.85, () => val('grouping', pick(choices)))
/** Each kind of plot: its element, how many series it has, and what stands before and after them. */
const PLOTS = {
  column: () => [pick(['barChart', 'barChart', 'bar3DChart']), 1 + whole(4), `${val('barDir', 'col')}${grouping(['clustered', 'stacked', 'percentStacked', 'standard'])}`, bars()],
  bar: () => [pick(['barChart', 'barChart', 'bar3DChart']), 1 + whole(4), `${val('barDir', 'bar')}${grouping(['clustered', 'stacked', 'percentStacked'])}`, bars()],
  line: () => [pick(['lineChart', 'lineChart', 'line3DChart']), 1 + whole(4), grouping(['standard', 'stacked', 'percentStacked']), often(0.5, () => flag('marker'))],
  area: () => [pick(['areaChart', 'area3DChart']), 1 + whole(3), grouping(['standard', 'stacked', 'percentStacked']), ''],
  pie: () => [pick(['pieChart', 'pie3DChart', 'pie3DChart']), pick([1, 1, 2]), '', often(0.5, () => val('firstSliceAng', whole(400)))],
  doughnut: () => ['doughnutChart', pick([1, 2]), '', `${often(0.5, () => val('firstSliceAng', whole(360)))}${often(0.7, () => val('holeSize', pick([10, 50, 75, 90])))}`],
  ofPie: () => ['ofPieChart', 1, val('ofPieType', 'pie'), ''],
  scatter: () => ['scatterChart', 1 + whole(3), val('scatterStyle', pick(['lineMarker', 'line', 'marker', 'none', 'smooth', 'smoothMarker'])), ''],
  bubble: () => ['bubbleChart', 1 + whole(3), '', `${often(0.5, () => val('bubbleScale', pick([10, 100, 250])))}${often(0.4, () => val('sizeRepresents', pick(['area', 'w'])))}`],
  radar: () => ['radarChart', 1 + whole(3), val('radarStyle', pick(['standard', 'marker', 'filled'])), ''],
  stock: () => ['stockChart', 3 + whole(3), '', `${often(0.6, () => '<c:hiLowLines/>')}${often(0.6, () => '<c:upDownBars/>')}`],
  surface: () => ['surfaceChart', 1 + whole(4), often(0.5, () => flag('wireframe')), ''],
}
const bars = () => `${often(0.7, () => val('gapWidth', pick([0, 50, 150, 219, 500])))}${often(0.6, () => val('overlap', pick([-27, 0, 100, 40, -100])))}`

const plot = (kind, ids, first) => {
  const [element, amount, before, after] = PLOTS[kind]()
  const length = 1 + whole(8)
  return [`<c:${element}>${before}${often(0.6, () => flag('varyColors'))}${some(amount, (i) => series(first + i, kind, length)).join('')}${often(0.4, labels)}${after}${ids.map((id) => val('axId', id)).join('')}</c:${element}>`, amount]
}

const axis = (kind, id, crossed, place, extra = '') =>
  `<c:${kind}>${val('axId', id)}<c:scaling>${rare(0.08, () => val('logBase', pick([10, 2])))}${val('orientation', whole(5) ? 'minMax' : 'maxMin')}${kind === 'valAx' ? `${rare(0.15, () => val('max', pick([50, 120, 1, 9000])))}${rare(0.15, () => val('min', pick([-20, 0, 5, 1])))}` : ''}</c:scaling>${val('delete', whole(7) ? '0' : '1')}${val('axPos', place)}${often(kind === 'valAx' ? 0.6 : 0.15, () => `<c:majorGridlines>${often(0.5, look)}</c:majorGridlines>`)}${often(0.12, () => '<c:minorGridlines/>')}${often(0.35, title)}${often(0.7, () => `<c:numFmt formatCode="${escapeXml(pick(FORMATS))}" sourceLinked="${whole(2)}"/>`)}${often(0.7, () => val('majorTickMark', pick(['none', 'in', 'out', 'cross'])))}${often(0.8, () => val('tickLblPos', pick(['nextTo', 'nextTo', 'nextTo', 'low', 'high', 'none'])))}${often(0.4, look)}${often(0.4, textLook)}${val('crossAx', crossed)}${extra}</c:${kind}>`
const valueAxis = (id, crossed, place) => axis('valAx', id, crossed, place, `${often(0.5, () => val('crossBetween', pick(['between', 'midCat'])))}${rare(0.15, () => val('majorUnit', pick([5, 20, 0.25, 1000])))}${rare(0.15, () => val('minorUnit', pick([1, 5])))}`)

/** The plots of a chart with the axes they need. */
function plots() {
  const kind = pick(Object.keys(PLOTS))
  if (kind === 'pie' || kind === 'doughnut' || kind === 'ofPie') return plot(kind, [], 0)[0]
  if (kind === 'scatter' || kind === 'bubble') {
    const ids = whole(6) ? [1, 2] : [2, 1]
    return `${plot(kind, ids, 0)[0]}${valueAxis(1, 2, whole(8) ? 'b' : 't')}${valueAxis(2, 1, whole(8) ? 'l' : 'r')}`
  }
  const [main, amount] = plot(kind, kind === 'surface' ? [1, 2, 3] : [1, 2], 0)
  const lies = kind === 'bar'
  const axes = `${axis(whole(8) ? 'catAx' : 'dateAx', 1, 2, lies ? 'l' : 'b')}${valueAxis(2, 1, lies ? 'b' : 'l')}`
  if (whole(4) || kind === 'surface' || kind === 'radar') return `${main}${axes}${kind === 'surface' ? axis('serAx', 3, 2, 'b') : ''}`
  const other = pick(['line', 'column', 'area', 'bar', 'line', 'scatter'])
  const isShared = !whole(3)
  return `${main}${plot(other, isShared ? [1, 2] : [4, 5], amount)[0]}${axes}${isShared ? '' : `${axis('catAx', 4, 5, 'b')}${valueAxis(5, 4, pick(['r', 'l', 't']))}`}`
}

const legend = () => `<c:legend>${often(0.9, () => val('legendPos', pick(['l', 'r', 't', 'b', 'tr'])))}${often(0.4, () => flag('overlay'))}${often(0.4, textLook)}</c:legend>`
const layout = () => `<c:layout><c:manualLayout>${often(0.8, () => val('layoutTarget', 'inner'))}${val('xMode', 'edge')}${val('yMode', 'edge')}${val('x', 0.1)}${val('y', 0.15)}${val('w', 0.6)}${val('h', 0.55)}</c:manualLayout></c:layout>`
const chart = (hasShapes) =>
  `${HEAD}<c:chartSpace ${NAMES}><c:chart>${often(0.6, title)}${often(0.3, () => flag('autoTitleDeleted'))}${often(0.4, () => `<c:view3D>${often(0.8, () => val('rotX', pick([5, 15, 30, 60, 90])))}${often(0.6, () => val('rotY', whole(360)))}</c:view3D>`)}<c:plotArea>${often(0.2, layout)}${plots()}${often(0.3, look)}</c:plotArea>${often(0.7, legend)}</c:chart>${often(0.5, look)}${often(0.4, textLook)}${hasShapes ? '<c:userShapes r:id="rId1"/>' : ''}</c:chartSpace>`

const SHAPES = (process.env.SHAPES ?? 'rect,ellipse,roundRect,line,triangle,wedgeRoundRectCallout').split(',')
const box = () => `<a:xfrm><a:off x="${whole(9) * 1000}" y="${whole(9) * 1000}"/><a:ext cx="${2000 + whole(9000)}" cy="${2000 + whole(9000)}"/></a:xfrm>`
const shapeText = () =>
  `<cdr:txBody><a:bodyPr${often(0.4, () => ` wrap="${pick(['none', 'square'])}"`)}${often(0.6, () => ` anchor="${pick(['t', 'ctr', 'b'])}"`)}${rare(0.2, () => ` lIns="${pick([0, 91440, 900000])}" tIns="${pick([0, 45720, 900000])}"`)}/><a:lstStyle/>${some(1 + whole(3), () => `<a:p>${often(0.6, () => `<a:pPr algn="${pick(['l', 'ctr', 'r'])}"/>`)}${some(whole(3), () => run(pick([...TEXTS, 'Some words that need more than one line to be shown']))).join('')}${rare(0.2, () => '<a:br/>')}</a:p>`).join('')}</cdr:txBody>`
const shape = () => `<cdr:sp><cdr:nvSpPr><cdr:cNvPr id="2" name="s"/><cdr:cNvSpPr/></cdr:nvSpPr><cdr:spPr>${box()}<a:prstGeom prst="${pick(SHAPES)}"><a:avLst/></a:prstGeom>${often(0.7, fill)}${often(0.7, line)}</cdr:spPr>${often(0.7, shapeText)}</cdr:sp>`
const spot = (tag, x, y) => `<cdr:${tag}><cdr:x>${x}</cdr:x><cdr:y>${y}</cdr:y></cdr:${tag}>`
const placedShape = () => {
  const [x, y] = [whole(60) / 100, whole(60) / 100]
  const inside = whole(5) ? shape() : `<cdr:grpSp><cdr:nvGrpSpPr/><cdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="20000" cy="20000"/><a:chOff x="0" y="0"/><a:chExt cx="20000" cy="20000"/></a:xfrm></cdr:grpSpPr>${shape()}${shape()}</cdr:grpSp>`
  return whole(4) ? `<cdr:relSizeAnchor>${spot('from', x, y)}${spot('to', x + 0.1 + whole(30) / 100, y + 0.1 + whole(30) / 100)}${inside}</cdr:relSizeAnchor>` : `<cdr:absSizeAnchor>${spot('from', x, y)}<cdr:ext cx="${whole(200) * EMU}" cy="${whole(120) * EMU}"/>${inside}</cdr:absSizeAnchor>`
}
const shapes = () => `${HEAD}<c:userShapes ${NAMES} xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing">${some(1 + whole(3), placedShape).join('')}</c:userShapes>`

const corner = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>${whole(60) * EMU}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${whole(19) * EMU}</xdr:rowOff></xdr:${tag}>`
const size = () => `<xdr:ext cx="${(40 + whole(600)) * EMU}" cy="${(40 + whole(400)) * EMU}"/>`
const graphic = (i, id) => `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="c${i}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${id}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
const picture = (i, id) => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 2}" name="p${i}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${id}"/>${often(0.5, () => `<a:srcRect${some(4, (side) => often(0.5, () => ` ${'ltrb'[side]}="${pick([10000, 25000, -20000, 60000])}"`)).join('')}/>`)}</xdr:blipFill><xdr:spPr/></xdr:pic>`
const placed = (inside) => {
  const [col, row] = [whole(12), whole(16)]
  return pick([
    () => `<xdr:twoCellAnchor${often(0.5, () => ` editAs="${pick(['twoCell', 'oneCell', 'absolute'])}"`)}>${corner('from', col, row)}${corner('to', col + 1 + whole(9), row + 1 + whole(18))}${inside}<xdr:clientData/></xdr:twoCellAnchor>`,
    () => `<xdr:twoCellAnchor>${corner('from', col, row)}${corner('to', col + 3 + whole(9), row + 6 + whole(18))}${inside}<xdr:clientData/></xdr:twoCellAnchor>`,
    () => `<xdr:oneCellAnchor>${corner('from', col, row)}${size()}${inside}<xdr:clientData/></xdr:oneCellAnchor>`,
    () => `<xdr:absoluteAnchor><xdr:pos x="${whole(500) * EMU}" y="${whole(300) * EMU}"/>${size()}${inside}<xdr:clientData/></xdr:absoluteAnchor>`,
  ])()
}

const cell = (at, col) =>
  pick([
    `<c r="${at}"><v>${number()}</v></c>`,
    `<c r="${at}"><v>${number()}</v></c>`,
    `<c r="${at}"${col ? '' : ' t="inlineStr"'}>${col ? `<v>${number()}</v>` : `<is><t>${escapeXml(pick(TEXTS))}</t></is>`}</c>`,
    `<c r="${at}" s="${1 + whole(3)}"><v>${number()}</v></c>`,
    `<c r="${at}"><f>${letter(1 + whole(3))}2+1</f><v>7</v></c>`,
    pick(['', `<c r="${at}" t="b"><v>1</v></c>`, `<c r="${at}" t="e"><v>#N/A</v></c>`, `<c r="${at}" t="inlineStr"><is><t>n/a</t></is></c>`]),
  ])
const PANES = '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" state="frozen"/></sheetView></sheetViews>'

function book() {
  const extra = {}
  const relations = []
  const types = ['<Default Extension="png" ContentType="image/png"/>', '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>']
  const anchors = some(1 + whole(3), (i) => {
    const id = `rId${i + 1}`
    if (!whole(5)) {
      extra[`xl/media/image${i}.png`] = 'not really a picture'
      relations.push(`<Relationship Id="${id}" Type="${RELATIONS}/image" Target="../media/image${i}.png"/>`)
      return placed(picture(i, id))
    }
    const hasShapes = Boolean(rare(0.25, () => 'x'))
    extra[`xl/charts/chart${i}.xml`] = chart(hasShapes)
    types.push(`<Override PartName="/xl/charts/chart${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`)
    relations.push(`<Relationship Id="${id}" Type="${RELATIONS}/chart" Target="../charts/chart${i}.xml"/>`)
    if (hasShapes) {
      extra[`xl/drawings/shapes${i}.xml`] = shapes()
      extra[`xl/charts/_rels/chart${i}.xml.rels`] = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RELATIONS}/chartUserShapes" Target="../drawings/shapes${i}.xml"/></Relationships>`
    }
    return placed(graphic(i, id))
  })
  extra['xl/drawings/drawing1.xml'] = `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ${NAMES}>${anchors.join('')}</xdr:wsDr>`
  extra['xl/drawings/_rels/drawing1.xml.rels'] = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relations.join('')}</Relationships>`
  return workbook({
    codes: ['0.00', '0%', 'm/d/yyyy'],
    rows: some(ROWS, (row) => `<row r="${row + 1}"${rare(0.05, () => ' hidden="1"')}>${some(COLUMNS, (col) => cell(`${letter(col)}${row + 1}`, col && row)).join('')}</row>`).join(''),
    head: rare(0.3, () => PANES),
    tail: '<drawing r:id="d1"/>',
    links: `<Relationship Id="d1" Type="${RELATIONS}/drawing" Target="../drawings/drawing1.xml"/>`,
    extra,
    types: types.join(''),
  })
}

mkdirSync(folder, { recursive: true })
for (let i = 0; i < Number(count); i++) writeFileSync(join(folder, `charts-${seed}-${i}.xlsx`), book())
