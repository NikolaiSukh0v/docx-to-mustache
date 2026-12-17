'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const Mustache = require('mustache')

const { convertBuffer, emitTemplate, readDocx } = require('../src/index')
const { buildDocx } = require('../support/ooxml-build')
const { verifyTemplate, formatNumber } = require('../src/verify')
const { buildSampleData } = require('../src/sample-data')
const { CODES } = require('../src/errors')

const FIXTURES = path.join(__dirname, 'fixtures')
const read = (name) => fs.readFileSync(path.join(FIXTURES, name))

const convertDocx = (name, options) => convertBuffer(read(name), { label: name, kind: 'docx', options })
const convertXlsx = (name, options) => convertBuffer(read(name), { label: name, kind: 'xlsx', options })

test('emit: mustache 4.2.0 is the library the templates are built for', () => {
  assert.equal(require('mustache/package.json').version, '4.2.0',
    'UB applications resolve mustache ^4.2.0 to 4.2.0; the converter pins the same version')
})

test('emit: the page directive comes first, as UB expects', () => {
  const { template } = convertDocx('act.docx')
  assert.match(template.split('\n')[0], /^<!--%pageOrientation:portrait-->$/)
})

test('emit: sections are wrapped in HTML comments by default', () => {
  const { template } = convertDocx('act.docx')
  assert.match(template, /<!--\{\{#item\}\}-->/)
  assert.match(template, /<!--\{\{\/item\}\}-->/)
  assert.doesNotMatch(template, /(^|[^!-])\{\{#item\}\}/m)
})

test('emit: --section-style bare drops the comment wrapper', () => {
  const { template } = convertDocx('act.docx', { sectionStyle: 'bare' })
  assert.match(template, /^\{\{#item\}\}$/m)
})

test('emit: a dotted prefix becomes the section and is stripped off its fields', () => {
  const { template, sections, variables } = convertDocx('act.docx')
  assert.ok(sections.includes('item'))
  assert.ok(variables.includes('item.qty'))
  assert.match(template, /\{\{#\$fs\}\}"qty","number"\{\{\/\$fs\}\}/)
  assert.doesNotMatch(template, /"item\.qty"/)
})

test('emit: formats become the UB lambdas, raw values become triple staches', () => {
  const { template } = convertDocx('act.docx')
  assert.match(template, /\{\{#\$fd\}\}"docDate","date"\{\{\/\$fd\}\}/)
  assert.match(template, /\{\{#\$fs\}\}"total","sum"\{\{\/\$fs\}\}/)
  assert.match(template, /\{\{\{noteHtml\}\}\}/)
})

test('emit: --emit plain produces portable mustache without UB lambdas', () => {
  const { template } = convertDocx('act.docx', { sectionStyle: 'bare', lambdas: false, pageDirective: false })
  assert.doesNotMatch(template, /pageOrientation/)
  assert.doesNotMatch(template, /\$fs/)
  assert.match(template, /\{\{total\}\}/)
})

test('emit: placeholders split across Word runs are still one tag', () => {
  const { template, variables } = convertDocx('act.docx')
  assert.match(template, /<b>\{\{executorName\}\}<\/b>/)
  assert.ok(variables.includes('phone'))
  assert.doesNotMatch(template, /\[\[/)
})

test('emit: comments are removed without shifting the text around them', () => {
  const { template } = convertDocx('act.docx')
  assert.match(template, /<p>Підпис: \{\{signer\}\}<\/p>/)
  assert.doesNotMatch(template, /цей рядок/)
})

test('emit: explicit [[#name]] paragraphs wrap the blocks between them', () => {
  const { template } = convertDocx('act.docx')
  const start = template.indexOf('<!--{{#notes}}-->')
  const end = template.indexOf('<!--{{/notes}}-->')
  assert.ok(start > -1 && end > start)
  assert.match(template.slice(start, end), /Примітка/)
})

test('emit: inverted sections are supported', () => {
  const buf = buildDocx({
    body: [
      { text: '[[#rows]]' }, { text: 'row [[rows.name]]' }, { text: '[[/rows]]' },
      { text: '[[^rows]]' }, { text: 'нема даних' }, { text: '[[/rows]]' }
    ]
  })
  const { template } = convertBuffer(buf, { label: 'inv.docx', kind: 'docx' })
  assert.match(template, /<!--\{\{\^rows\}\}-->/)
})

test('emit: repeated identical rows collapse into one section', () => {
  const buf = buildDocx({
    body: [{
      table: {
        grid: [1000, 1000],
        rows: [
          { header: true, cells: [{ text: 'Назва' }, { text: 'Сума' }] },
          { cells: [{ text: '[[name]]' }, { text: '[[sum|sum]]' }] },
          { cells: [{ text: '[[name]]' }, { text: '[[sum|sum]]' }] },
          { cells: [{ text: '[[name]]' }, { text: '[[sum|sum]]' }] }
        ]
      }
    }]
  })
  const result = convertBuffer(buf, { label: 'dup.docx', kind: 'docx' })
  assert.deepEqual(result.sections, ['items'])
  assert.equal((result.template.match(/\{\{name\}\}/g) || []).length, 1, 'the row is emitted once')
})

test('emit: --no-auto-sections leaves rows alone', () => {
  const result = convertDocx('act.docx', { autoSections: false })
  assert.deepEqual(result.sections, ['notes'], 'only the explicit marker survives')
  assert.ok(result.variables.includes('item.qty'))
})

test('emit: a multi-cell named range becomes a section in a workbook', () => {
  const { template, sections } = convertXlsx('budget.xlsx')
  assert.ok(sections.includes('lines'))
  assert.match(template, /<!--\{\{#lines\}\}-->/)
})

test('emit: a single-cell named range names an empty cell', () => {
  const { template, variables } = convertXlsx('budget.xlsx')
  assert.ok(variables.includes('organizationName'))
  assert.match(template, /\{\{organizationName\}\}/)
})

test('emit: every sheet is rendered with its name as a heading', () => {
  const { template } = convertXlsx('budget.xlsx')
  assert.match(template, /<h3>Кошторис<\/h3>/)
  assert.match(template, /<h3>Довідка<\/h3>/)
})

test('emit: merged spreadsheet cells keep their colspan', () => {
  const { template } = convertXlsx('budget.xlsx')
  assert.match(template, /colspan="4"/)
})

test('emit: literal text is HTML escaped', () => {
  const buf = buildDocx({ body: [{ text: 'ТОВ "Альфа" <відділ> & Ко' }] })
  const { template } = convertBuffer(buf, { label: 'esc.docx', kind: 'docx' })
  assert.match(template, /&lt;відділ&gt; &amp; Ко/)
})

test('emit: an unbalanced section is refused before anything is written', () => {
  assert.throws(() => convertDocx('unbalanced.docx'), (error) => {
    assert.equal(error.code, CODES.SECTION_UNBALANCED)
    return true
  })
})

test('verify: the produced template parses and renders', () => {
  const result = convertDocx('act.docx', { verify: true })
  assert.equal(result.verification.leftovers.length, 0)
  assert.match(result.verification.html, /<!---->/, 'comment wrappers collapse the way UB templates do')
})

test('verify: numbers and dates are formatted the UB way', () => {
  assert.equal(formatNumber(1234.5, 'sum', 'uk').replace(/ /g, ' '), '1 234,50')
  const result = convertDocx('act.docx', { verify: true })
  assert.match(result.verification.html.replace(/ /g, ' '), /1 234,56/)
})

test('verify: negative sums are coloured, exactly as $fs does in UB', () => {
  const template = '{{#$fs}}"amount","sum"{{/$fs}}'
  const { html } = verifyTemplate(template, { amount: -42 }, { label: 't' })
  assert.match(html, /color: #ff0000/)
})

test('verify: a broken template is reported as such', () => {
  assert.throws(() => verifyTemplate('{{#open}}no close', {}, { label: 'bad' }), (error) => {
    assert.equal(error.code, CODES.TEMPLATE_INVALID)
    return true
  })
})

test('sample data: sections become arrays, plain paths become nested objects', () => {
  const fields = [
    { path: 'organizationName', kind: 'var', pattern: null },
    { path: 'contract.number', kind: 'var', pattern: null },
    { path: 'item.sum', kind: 'format', pattern: 'sum' },
    { path: 'item.when', kind: 'format', pattern: 'date' }
  ]
  const data = buildSampleData(fields, ['item'], { rows: 2 })
  assert.equal(typeof data.contract, 'object')
  assert.ok(!Array.isArray(data.contract))
  assert.equal(Array.isArray(data.item), true)
  assert.equal(data.item.length, 2)
  assert.equal(data.item[0].sum, 1234.56)
  assert.ok(data.item[1].when instanceof Date)
})

test('sample data renders the produced template without leftovers', () => {
  for (const name of ['act.docx', 'budget.xlsx']) {
    const kind = name.endsWith('.docx') ? 'docx' : 'xlsx'
    const result = convertBuffer(read(name), { label: name, kind })
    const { html, leftovers } = verifyTemplate(result.template, result.sampleData, { label: name })
    assert.deepEqual(leftovers, [], `${name} left tags unrendered`)
    assert.ok(html.length > 0)
  }
})

test('emit: the template is a stable function of the document', () => {
  const a = convertDocx('act.docx').template
  const b = convertDocx('act.docx').template
  assert.equal(a, b)
})

test('emit: Mustache.parse accepts every produced template', () => {
  for (const [name, kind] of [['act.docx', 'docx'], ['budget.xlsx', 'xlsx']]) {
    const { template } = convertBuffer(read(name), { label: name, kind })
    assert.doesNotThrow(() => Mustache.parse(template), `${name} produced invalid mustache`)
  }
})

test('emit: readDocx + emitTemplate can be used directly as a library', () => {
  const model = readDocx(read('act.docx'), 'act.docx')
  const { template, variables } = emitTemplate(model, { styles: require('../src/placeholders').resolveStyles() })
  assert.ok(template.includes('{{docNumber}}'))
  assert.ok(variables.includes('docNumber'))
})
