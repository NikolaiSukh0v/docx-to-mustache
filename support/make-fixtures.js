'use strict'

const fs = require('node:fs')
const path = require('node:path')

const { buildDocx, buildXlsx } = require('./ooxml-build')

const DIR = path.join(__dirname, '..', 'test', 'fixtures')

/** A delivery act: headings, formatted runs, a bullet list, a repeating table. */
const ACT_DOCX = {
  orientation: 'portrait',
  body: [
    { heading: 1, runs: [{ text: 'Акт виконаних робіт № [[docNumber]]' }] },
    {
      runs: [
        { text: 'Організація: ' },
        { text: '[[organizationName]]', bold: true },
        { text: '   від [[docDate|date]]' }
      ]
    },
    { runs: [{ text: 'Підстава: договір [[contract.number]] від [[contract.date|date]]' }] },
    { heading: 2, runs: [{ text: 'Перелік робіт' }] },
    {
      list: {
        ordered: false,
        items: [
          { text: 'Виконано згідно з кошторисом' },
          { text: 'Претензій немає', level: 1 }
        ]
      }
    },
    {
      table: {
        grid: [600, 4000, 1200, 1600],
        rows: [
          {
            header: true,
            cells: [
              { text: '№', widthTwips: 600 },
              { text: 'Найменування', widthTwips: 4000 },
              { text: 'К-сть', widthTwips: 1200 },
              { text: 'Сума', widthTwips: 1600 }
            ]
          },
          {
            cells: [
              { text: '[[item.rowNum]]' },
              { text: '[[item.name]]' },
              { text: '[[item.qty|number]]' },
              { text: '[[item.sum|sum]]' }
            ]
          },
          {
            cells: [
              { text: 'Разом', colSpan: 3 },
              { text: '[[total|sum]]' }
            ]
          }
        ]
      }
    },
    { runs: [{ text: '[[#notes]]' }] },
    { runs: [{ text: 'Примітка: ' }, { text: '[[&noteHtml]]', italic: true }] },
    { runs: [{ text: '[[/notes]]' }] },
    { runs: [{ text: '[[!цей рядок не потрапить у шаблон]]Підпис: [[signer]]' }] },
    // Word routinely splits a placeholder across runs; the converter must still
    // see it as one tag.
    {
      runs: [
        { text: 'Виконавець: ' },
        { text: '[[exec', bold: true },
        { text: 'utorName]]', bold: true },
        { text: ', тел. [[pho' },
        { text: 'ne]]' }
      ]
    }
  ]
}

/** A budget workbook: merged title, a named repeating range, a named single cell. */
const BUDGET_XLSX = {
  sheets: [
    {
      name: 'Кошторис',
      merges: ['A1:D1'],
      rows: [
        [{ text: 'Кошторис на [[year]] рік', bold: true }, null, null, null],
        [{ text: 'Складено', bold: true }, { date: '2026-12-17' }, { text: 'Організація' }, { text: '' }],
        [{ text: 'Стаття', bold: true }, { text: 'Код', bold: true }, { text: 'План', bold: true }, { text: 'Факт', bold: true }],
        ['[[name]]', '[[code]]', '[[plan|sum]]', '[[fact|sum]]'],
        [{ text: 'Разом' }, null, { number: 0 }, { number: 0 }]
      ]
    },
    {
      name: 'Довідка',
      rows: [
        [{ text: 'Виконавець' }, '[[executor]]'],
        ['[[person.fio]]', '[[person.post]]']
      ]
    }
  ],
  definedNames: [
    { name: 'lines', ref: "'Кошторис'!$A$4:$D$4" },
    { name: 'organizationName', ref: "'Кошторис'!$D$2" }
  ]
}

function main () {
  fs.mkdirSync(DIR, { recursive: true })
  const written = []
  const files = [
    ['act.docx', buildDocx(ACT_DOCX)],
    ['budget.xlsx', buildXlsx(BUDGET_XLSX)],
    ['empty.docx', buildDocx({ body: [] })],
    ['not-a-zip.docx', Buffer.from('this is plain text, not a package', 'utf8')],
    // A Word 97-2003 compound file starts with this signature.
    ['legacy.doc', Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0])],
    ['unbalanced.docx', buildDocx({ body: [{ text: '[[#rows]]' }, { text: 'row [[rows.name]]' }] })]
  ]
  for (const [name, buffer] of files) {
    const target = path.join(DIR, name)
    fs.writeFileSync(target, buffer)
    written.push(`${name} (${buffer.length} bytes)`)
  }
  return written
}

if (require.main === module) {
  for (const line of main()) process.stdout.write(`fixture ${line}\n`)
}

module.exports = { main, DIR, ACT_DOCX, BUDGET_XLSX }
