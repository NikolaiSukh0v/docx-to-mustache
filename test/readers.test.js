'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')

const { readDocx } = require('../src/docx/read')
const { readXlsx, parseRangeRef, indexToColumn, columnToIndex } = require('../src/xlsx/read')
const { buildDocx, buildXlsx } = require('../support/ooxml-build')
const { CODES } = require('../src/errors')

const FIXTURES = path.join(__dirname, 'fixtures')
const read = (name) => fs.readFileSync(path.join(FIXTURES, name))

test('docx: blocks, headings, lists and orientation', () => {
  const model = readDocx(read('act.docx'), 'act.docx')
  assert.equal(model.kind, 'docx')
  assert.equal(model.orientation, 'portrait')

  const headings = model.blocks.filter((b) => b.type === 'heading')
  assert.deepEqual(headings.map((h) => h.level), [1, 2])

  const list = model.blocks.find((b) => b.type === 'list')
  assert.ok(list, 'the bullet list is recognised')
  assert.equal(list.ordered, false)
  assert.deepEqual(list.items.map((i) => i.level), [0, 1])
})

test('docx: tables keep spans, widths and header rows', () => {
  const model = readDocx(read('act.docx'), 'act.docx')
  const table = model.blocks.find((b) => b.type === 'table')
  assert.ok(table)
  assert.equal(table.rows.length, 3)
  assert.equal(table.rows[0].header, true)
  assert.deepEqual(table.grid, [30, 200, 60, 80])
  // "Разом" spans the first three columns.
  assert.equal(table.rows[2].cells[0].colSpan, 3)
  assert.equal(table.rows[2].cells.length, 2)
})

test('docx: run formatting survives', () => {
  const model = readDocx(read('act.docx'), 'act.docx')
  const paragraph = model.blocks.find((b) => b.type === 'paragraph' && (b.runs || []).some((r) => r.bold))
  assert.ok(paragraph, 'at least one paragraph carries a bold run')
})

test('docx: landscape orientation is detected from the page size', () => {
  const buf = buildDocx({ orientation: 'landscape', body: [{ text: 'x' }] })
  assert.equal(readDocx(buf, 'l.docx').orientation, 'landscape')
})

test('docx: vertical merges become rowSpan', () => {
  const buf = buildDocx({
    body: [{
      table: {
        grid: [1000, 1000],
        rows: [
          { cells: [{ text: 'merged', vMerge: 'restart' }, { text: 'a' }] },
          { cells: [{ text: '', vMerge: 'continue' }, { text: 'b' }] },
          { cells: [{ text: '', vMerge: 'continue' }, { text: 'c' }] }
        ]
      }
    }]
  })
  const table = readDocx(buf, 'm.docx').blocks[0]
  assert.equal(table.rows[0].cells[0].rowSpan, 3)
  assert.equal(table.rows[1].cells.length, 1, 'continuation cells are dropped')
})

test('docx: content controls are read as placeholders', () => {
  const xml = `<?xml version="1.0"?><w:document xmlns:w="urn:w"><w:body><w:p>
    <w:r><w:t>Hello </w:t></w:r>
    <w:sdt><w:sdtPr><w:tag w:val="clientName"/></w:sdtPr><w:sdtContent><w:r><w:t>ignored</w:t></w:r></w:sdtContent></w:sdt>
  </w:p></w:body></w:document>`
  const { writeZip } = require('../support/zip-write')
  const buf = writeZip([['word/document.xml', xml]])
  const model = readDocx(buf, 'sdt.docx')
  assert.equal(model.blocks[0].runs.some((r) => r.control === 'clientName'), true)
})

test('docx: tracked deletions are dropped, insertions kept', () => {
  const xml = `<?xml version="1.0"?><w:document xmlns:w="urn:w"><w:body><w:p>
    <w:ins><w:r><w:t>kept</w:t></w:r></w:ins>
    <w:del><w:r><w:delText>gone</w:delText></w:r></w:del>
  </w:p></w:body></w:document>`
  const { writeZip } = require('../support/zip-write')
  const model = readDocx(writeZip([['word/document.xml', xml]]), 'rev.docx')
  const text = model.blocks[0].runs.map((r) => r.text || '').join('')
  assert.equal(text, 'kept')
})

test('docx: a document with no body content is refused with advice', () => {
  assert.throws(() => readDocx(read('empty.docx'), 'empty.docx'), (error) => {
    assert.equal(error.code, CODES.DOCX_EMPTY)
    assert.match(error.hint, /headers, footers/)
    return true
  })
})

test('docx: a workbook handed in as .docx says so', () => {
  assert.throws(() => readDocx(read('budget.xlsx'), 'budget.docx'), (error) => {
    assert.equal(error.code, CODES.PART_MISSING)
    assert.match(error.hint, /spreadsheet/)
    return true
  })
})

test('xlsx: cell references and ranges', () => {
  assert.equal(columnToIndex('A'), 0)
  assert.equal(columnToIndex('Z'), 25)
  assert.equal(columnToIndex('AA'), 26)
  assert.equal(indexToColumn(0), 'A')
  assert.equal(indexToColumn(26), 'AA')
  assert.deepEqual(parseRangeRef("'My sheet'!$B$2:$D$5"), {
    sheet: 'My sheet', startRow: 1, endRow: 4, startCol: 1, endCol: 3
  })
  assert.deepEqual(parseRangeRef('A1'), { sheet: null, startRow: 0, endRow: 0, startCol: 0, endCol: 0 })
})

test('xlsx: sheets, shared strings, numbers, dates and merges', () => {
  const model = readXlsx(read('budget.xlsx'), 'budget.xlsx')
  assert.equal(model.kind, 'xlsx')
  assert.deepEqual(model.sheets.map((s) => s.name), ['Кошторис', 'Довідка'])

  const sheet = model.sheets[0]
  assert.equal(sheet.rows[0].cells[0].colSpan, 4, 'the merged title spans four columns')
  assert.equal(sheet.rows[0].cells[1].merged, true)

  const dateCell = sheet.rows[1].cells[1]
  assert.equal(dateCell.type, 'date')
  assert.equal(dateCell.value.toISOString().slice(0, 10), '2026-12-17')

  const numberCell = sheet.rows[4].cells[2]
  assert.equal(numberCell.type, 'number')
  assert.equal(numberCell.value, 0)

  assert.equal(sheet.rows[2].cells[0].bold, true)
})

test('xlsx: named ranges are reported with their coordinates', () => {
  const model = readXlsx(read('budget.xlsx'), 'budget.xlsx')
  const lines = model.definedNames.find((d) => d.name === 'lines')
  assert.deepEqual(
    { sheet: lines.sheet, startRow: lines.startRow, endRow: lines.endRow, endCol: lines.endCol },
    { sheet: 'Кошторис', startRow: 3, endRow: 3, endCol: 3 }
  )
  assert.ok(model.definedNames.find((d) => d.name === 'organizationName'))
})

test('xlsx: --sheet picks one sheet and lists the others when wrong', () => {
  const only = readXlsx(read('budget.xlsx'), 'budget.xlsx', { sheet: 'Довідка' })
  assert.equal(only.sheets.length, 1)
  assert.throws(() => readXlsx(read('budget.xlsx'), 'budget.xlsx', { sheet: 'Немає' }), (error) => {
    assert.equal(error.code, CODES.BAD_OPTION)
    assert.match(error.hint, /Кошторис/)
    return true
  })
})

test('xlsx: an empty workbook is refused', () => {
  const buf = buildXlsx({ sheets: [{ name: 'Sheet1', rows: [] }] })
  assert.throws(() => readXlsx(buf, 'blank.xlsx'), (error) => {
    assert.equal(error.code, CODES.XLSX_EMPTY)
    return true
  })
})
