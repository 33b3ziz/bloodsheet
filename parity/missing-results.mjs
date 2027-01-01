// Writes small .xlsx files that each leave out a result in another way, or don't. A1 says 1+1 is
// 7, so it shows whether an engine calculated the file anew.
//   node missing-results.mjs FOLDER
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { workbook } from './sheet-writer.mjs'

const [folder] = process.argv.slice(2)

const array = (ref, rest = '<v>1</v>') => `<c r="B1"><f t="array"${ref === undefined ? '' : ` ref="${ref}"`}>{1,2}</f>${rest}</c>`
const wrapped = (part) => `<c r="B1"><mc:AlternateContent xmlns:mc="m"><mc:Choice Requires="x"><v>1</v></mc:Choice><mc:Fallback>${part}</mc:Fallback></mc:AlternateContent></c>`

/** What stands next to A1. */
const NEIGHBOURS = {
  nothing: '',
  'no result': '<c r="B1"><f>1</f></c>',
  'empty result': '<c r="B1"><f>1</f><v/></c>',
  'blank result': '<c r="B1"><f>1</f><v> </v></c>',
  'empty text': '<c r="B1" t="str"><f>""</f><v></v></c>',
  'blank text': '<c r="B1" t="str"><f>" "</f><v> </v></c>',
  'empty truth': '<c r="B1" t="b"><f>TRUE</f><v/></c>',
  'empty error': '<c r="B1" t="e"><f>1/0</f><v/></c>',
  'odd error': '<c r="B1" t="e"><f>1/0</f><v>#ODD!</v></c>',
  'shared text': '<c r="B1" t="s"><f>1</f><v>0</v></c>',
  'empty shared text': '<c r="B1" t="s"><f>1</f><v>1</v></c>',
  'unknown shared text': '<c r="B1" t="s"><f>1</f><v>99</v></c>',
  'inline text': '<c r="B1" t="inlineStr"><f>1</f><is><t>a</t></is></c>',
  'blank inline text': '<c r="B1" t="inlineStr"><f>1</f><is><t> </t></is></c>',
  'empty inline text': '<c r="B1" t="inlineStr"><f>1</f><is><t/></is></c>',
  'inline text of a number': '<c r="B1"><f>1</f><is><t>a</t></is></c>',
  'inline text with a value': '<c r="B1" t="inlineStr"><f>1</f><v>1</v></c>',
  'text type without a value': '<c r="B1" t="str"/>',
  'truth type without a value': '<c r="B1" t="b"/>',
  'error type without a value': '<c r="B1" t="e"/>',
  'date type without a value': '<c r="B1" t="d"/>',
  'number type without a value': '<c r="B1" t="n"/>',
  'inline type without a value': '<c r="B1" t="inlineStr"/>',
  'unknown type without a value': '<c r="B1" t="x"/>',
  'unknown type': '<c r="B1" t="x"><v>1</v></c>',
  'shared formula': '<c r="B1"><f t="shared" si="0" ref="B1:C1">1</f><v>1</v></c><c r="C1"><f t="shared" si="0"/><v>1</v></c>',
  'shared formula without a result': '<c r="B1"><f t="shared" si="0" ref="B1:C1">1</f><v>1</v></c><c r="C1"><f t="shared" si="0"/></c>',
  'whole array': `${array('B1:C1')}<c r="C1"><v>2</v></c>`,
  'array without a cell': array('B1:C1'),
  'array with an empty cell': `${array('B1:C1')}<c r="C1"/>`,
  'array with an empty text': `${array('B1:C1')}<c r="C1" t="str"><v></v></c>`,
  'array with a blank text': `${array('B1:C1')}<c r="C1" t="str"><v> </v></c>`,
  'array with an empty truth': `${array('B1:C1')}<c r="C1" t="b"><v></v></c>`,
  'array with an empty shared text': `${array('B1:C1')}<c r="C1" t="s"><v>1</v></c>`,
  'array with an empty inline text': `${array('B1:C1')}<c r="C1" t="inlineStr"><is><t></t></is></c>`,
  'array with a blank inline text': `${array('B1:C1')}<c r="C1" t="inlineStr"><is><t> </t></is></c>`,
  'array without a range': array(undefined),
  'array with a broken range': array('B1:'),
  'array elsewhere': array('D1:E1'),
  'array that is too large': array('B1:Z99999'),
  'array without a result': array('B1', ''),
  'wrapped value': wrapped('<v>1</v>'),
  'wrapped formula': wrapped('<f>1</f><v>1</v>'),
  'cell written twice': '<c r="B1"><f>1</f></c><c r="B1"><v>1</v></c>',
}

const SETTINGS = ['fullCalcOnLoad="1"', 'fullCalcOnLoad="true"', 'fullCalcOnLoad=" 1 "', 'fullCalcOnLoad="on"', 'fullCalcOnLoad="0"', 'forceFullCalc="1"', 'forceFullCalc="0"', 'calcCompleted="0"', 'calcOnSave="0"']

const save = (name, neighbour, settings = '') => writeFileSync(join(folder, `${name.replace(/\W+/g, '-')}.xlsx`), workbook({
  rows: `<row r="1"><c r="A1"><f>1+1</f><v>7</v></c>${neighbour}</row>`, codes: [], items: ['<t>a</t>', '<t></t>'], settings: ['', settings],
}))

mkdirSync(folder, { recursive: true })
for (const [name, neighbour] of Object.entries(NEIGHBOURS)) save(name, neighbour)
SETTINGS.forEach((settings, i) => save(`setting ${i}`, '', `<calcPr ${settings}/>`))
