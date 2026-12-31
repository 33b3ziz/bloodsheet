// Writes random .xlsx files full of styles, merges, names and conditional formats.
//   node random-looks.mjs FOLDER SEED COUNT
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { escapeXml, workbook } from './sheet-writer.mjs'
import { letters, randomSource } from './random.mjs'

const [folder, seed = '1', count = '20'] = process.argv.slice(2)
const { whole, pick, maybe, some } = randomSource(Number(seed))

const FLAGS = ['0', '1', 'true', 'false', 'on', '']
const RGB = ['FF112233', '00AABBCC', 'ffee0011', '80FFFFFF', '123456', 'FF000000']
const PATTERNS = ['none', 'solid', 'gray125', 'gray0625', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'odd', '']
const LINES = ['none', 'thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot', 'odd', '']
const ACROSS = ['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed', 'odd', '']
const DOWN = ['top', 'center', 'bottom', 'justify', 'distributed', 'odd']
const UNDERLINES = ['single', 'double', 'singleAccounting', 'doubleAccounting', 'none', 'odd', '0', '1']
const SCHEME = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']

const flag = (name, chance = 0.4) => maybe(chance, ` ${name}="${pick(FLAGS)}"`)
const value = (name, list, chance = 0.7) => maybe(chance, ` ${name}="${pick(list)}"`)
const color = (tag) => {
  const tint = maybe(0.5, ` tint="${pick(['0.5', '-0.25', '0.79998168889431442', '-1', '1', '0', '-0.499984740745262'])}"`)
  return `<${tag} ${pick([`rgb="${pick(RGB)}"`, `theme="${whole(13)}"${tint}`, `theme="${whole(12)}"`, `indexed="${whole(70)}"`, 'auto="1"', 'auto="0"', '', `indexed="${pick(['64', '65', '300'])}"`, `rgb="${pick(RGB)}" theme="1"`])}/>`
}
const alternatives = (chance, content) => (maybe(chance, 'x') ? `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14">${content()}</mc:Choice><mc:Fallback>${content()}</mc:Fallback></mc:AlternateContent>` : content())

const font = () => `<font>${maybe(0.4, `<b${flag('val')}/>`)}${maybe(0.4, `<i${flag('val')}/>`)}${maybe(0.3, `<strike${flag('val')}/>`)}${maybe(0.4, `<u${value('val', UNDERLINES)}/>`)}${maybe(0.8, `<sz val="${pick(['11', '10.5', '8', '72', '1', '0', '409.6'])}"/>`)}${maybe(0.8, alternatives(0.1, () => color('color')))}${maybe(0.8, `<name val="${pick(['Calibri', 'Arial', 'الأميري', 'A &amp; B', '_x0041_x', ''])}"/>`)}${maybe(0.2, '<family val="2"/><scheme val="minor"/>')}${maybe(0.2, '<vertAlign val="superscript"/>')}</font>`
const fill = () => pick([
  () => `<fill><patternFill${value('patternType', PATTERNS, 0.95)}>${maybe(0.7, color('fgColor'))}${maybe(0.7, color('bgColor'))}</patternFill></fill>`,
  () => `<fill><patternFill patternType="solid">${alternatives(0.1, () => color('fgColor'))}<bgColor indexed="64"/></patternFill></fill>`,
  () => '<fill/>',
  () => `<fill><gradientFill degree="90"><stop position="0">${color('color')}</stop><stop position="1">${color('color')}</stop></gradientFill></fill>`,
])()
const side = (tag) => maybe(0.7, `<${tag}${value('style', LINES)}>${maybe(0.7, color('color'))}</${tag}>`)
const border = () => `<border${maybe(0.1, ' diagonalUp="1"')}>${side(pick(['left', 'left', 'start']))}${side(pick(['right', 'right', 'end']))}${side('top')}${side('bottom')}${side('diagonal')}</border>`
const alignment = () => `<alignment${value('horizontal', ACROSS)}${value('vertical', DOWN)}${flag('wrapText')}${flag('shrinkToFit', 0.2)}${value('textRotation', ['0', '45', '90', '135', '180', '255', '-5'], 0.3)}${value('indent', ['0', '1', '5', '250'], 0.3)}${value('relativeIndent', ['1', '-1', '0'], 0.1)}${flag('justifyLastLine', 0.1)}${value('readingOrder', ['0', '1', '2'], 0.2)}/>`

const cellStyle = (fonts, fills, borders) =>
  `<xf numFmtId="${pick([0, 1, 2, 9, 14, 22, 49, 164, 165, 166, 200])}" fontId="${whole(fonts)}" fillId="${whole(fills)}" borderId="${whole(borders)}"${maybe(0.9, ' xfId="0"')}${flag('applyNumberFormat')}${flag('applyFont')}${flag('applyFill')}${flag('applyBorder')}${flag('applyAlignment')}${flag('applyProtection')}${flag('quotePrefix', 0.1)}${flag('pivotButton', 0.1)}>${maybe(0.5, alternatives(0.1, alignment))}${maybe(0.3, `<protection${flag('locked')}${flag('hidden')}/>`)}</xf>`
const change = () => `<dxf>${maybe(0.6, `<font>${maybe(0.5, `<b${flag('val')}/>`)}${maybe(0.5, `<i${flag('val')}/>`)}${maybe(0.7, color('color'))}</font>`)}${maybe(0.2, '<numFmt numFmtId="164" formatCode="0.0"/>')}${maybe(0.7, `<fill><patternFill${value('patternType', ['solid', 'gray125', 'none'], 0.5)}>${maybe(0.5, color('fgColor'))}${maybe(0.8, color('bgColor'))}</patternFill></fill>`)}${maybe(0.2, border())}</dxf>`

const counted = (tag, list) => `<${tag} count="${list.length}">${list.join('')}</${tag}>`
function styles(cells, changes) {
  const fonts = some(6, font)
  const fills = some(8, fill)
  const borders = some(6, border)
  const formats = ['0.00', '_x0041_0', '[Red]0;"a"'].map((code, i) => `<numFmt numFmtId="${164 + i}" formatCode="${escapeXml(code)}"/>`)
  const palette = maybe(0.3, `<colors><indexedColors>${some(whole(70), () => `<rgbColor rgb="${pick(RGB)}"/>`).join('')}</indexedColors><mruColors>${color('color')}</mruColors></colors>`)
  return `${counted('numFmts', formats)}${counted('fonts', fonts)}${counted('fills', fills)}${counted('borders', borders)}<cellStyleXfs count="1"><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellStyleXfs>${counted('cellXfs', some(cells, () => cellStyle(fonts.length, fills.length, borders.length)))}${counted('dxfs', some(changes, change))}${palette}`
}
const theme = () => `<a:clrScheme name="x">${SCHEME.map((name) => maybe(0.95, `<a:${name}>${pick([`<a:srgbClr val="${pick(['102030', 'A0B0C0', 'ff8800'])}"/>`, `<a:sysClr val="${pick(['window', 'windowText'])}"${maybe(0.5, ' lastClr="EEEEEE"')}/>`])}</a:${name}>`)).join('')}</a:clrScheme>`

const corner = () => ({ row: whole(20), col: whole(10) })
const range = () => {
  const at = corner()
  const end = { row: at.row + whole(4), col: at.col + whole(4) }
  return `${letters(at.col)}${at.row + 1}:${letters(end.col)}${end.row + 1}`
}
const RULES = ['cellIs', 'expression', 'top10', 'duplicateValues', 'containsText', 'colorScale', 'dataBar', 'iconSet', 'aboveAverage', 'timePeriod']
const OPERATORS = ['greaterThan', 'lessThan', 'between', 'equal', 'notEqual', 'containsText']
const rule = (changes) => {
  const type = pick(RULES)
  const inside = type === 'colorScale' ? '<colorScale><cfvo type="min"/><cfvo type="formula" val="A1+1"/><color rgb="FF00FF00"/><color rgb="FFFF0000"/></colorScale>' : some(1 + whole(2), () => `<formula>${escapeXml(pick(['A1>5', '10', '"a&b"', '_xlfn.CONCAT(A1)="x"', '$B$2']))}</formula>`).join('')
  return `<cfRule type="${type}"${maybe(0.8, ` dxfId="${whole(changes)}"`)} priority="${1 + whole(9)}"${value('operator', OPERATORS, 0.6)}${flag('stopIfTrue', 0.2)}>${inside}</cfRule>`
}
const NAMES = ['total', 'Rate_1', '_x0041_b', 'نطاق', 'x.y', 'print']
const name = (at) => `<definedName name="${NAMES[at]}"${maybe(0.3, ' localSheetId="0"')}${flag('hidden', 0.3)}${maybe(0.2, ' comment="c"')}>${escapeXml(pick(['Data!$A$1', 'Data!$A$1:$B$2', '1.5', '"a & b"', '_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)', '=Data!$A$1', '#REF!']))}</definedName>`

function book() {
  const cells = 40
  const changes = 6
  const rows = some(cells, (i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${i}"><v>${i}</v></c></row>`).join('')
  const pane = maybe(0.6, `<pane${value('xSplit', ['1', '2', '0', '1.5'], 0.7)}${value('ySplit', ['1', '3', '0'], 0.7)} topLeftCell="B2" state="${pick(['frozen', 'frozenSplit', 'split'])}"/>`)
  return workbook({
    rows,
    styles: styles(cells, changes),
    theme: maybe(0.7, theme()),
    head: `<sheetViews><sheetView workbookViewId="0"${flag('showGridLines', 0.3)}>${pane}</sheetView></sheetViews>`,
    tail: `${maybe(0.4, `<autoFilter ref="${range()}"/>`)}${maybe(0.7, counted('mergeCells', some(1 + whole(5), () => `<mergeCell ref="${range()}"/>`)))}${some(whole(4), () => `<conditionalFormatting sqref="${some(1 + whole(2), range).join(' ')}">${some(1 + whole(3), () => rule(changes)).join('')}</conditionalFormatting>`).join('')}`,
    names: some(whole(NAMES.length), name).join(''),
  })
}

mkdirSync(folder, { recursive: true })
for (let i = 0; i < Number(count); i++) writeFileSync(join(folder, `looks-${seed}-${i}.xlsx`), book())
