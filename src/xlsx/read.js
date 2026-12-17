'use strict'

const { openPackage } = require('../ooxml/zip')
const { parseXml, kids, kid, attr, textOf } = require('../ooxml/xml')
const { fail, CODES } = require('../errors')

const WORKBOOK_PART = 'xl/workbook.xml'

const BUILTIN_DATE_FORMATS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57])

function columnToIndex (letters) {
  let n = 0
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64)
  }
  return n - 1
}

function indexToColumn (index) {
  let n = index + 1
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

function parseCellRef (ref) {
  const m = /^([A-Z]+)([0-9]+)$/.exec(ref)
  if (!m) return null
  return { col: columnToIndex(m[1]), row: Number(m[2]) - 1 }
}

/** `Sheet1!$A$2:$C$10` or `'My sheet'!$A$1` -> structured range. */
function parseRangeRef (ref) {
  const text = String(ref).trim()
  const bang = text.lastIndexOf('!')
  let sheet = null
  let body = text
  if (bang !== -1) {
    sheet = text.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'")
    body = text.slice(bang + 1)
  }
  const parts = body.replace(/\$/g, '').split(':')
  const from = parseCellRef(parts[0])
  if (!from) return null
  const to = parts[1] ? parseCellRef(parts[1]) : from
  if (!to) return null
  return {
    sheet,
    startRow: Math.min(from.row, to.row),
    endRow: Math.max(from.row, to.row),
    startCol: Math.min(from.col, to.col),
    endCol: Math.max(from.col, to.col)
  }
}

function readSharedStrings (pkg) {
  const part = 'xl/sharedStrings.xml'
  if (!pkg.has(part)) return []
  const root = parseXml(pkg.readText(part), part)
  return kids(root, 'si').map((si) => {
    const direct = kid(si, 't')
    if (direct) return textOf(direct)
    // Rich text: concatenate every run.
    return kids(si, 'r').map((r) => textOf(kid(r, 't') || r)).join('')
  })
}

function readStyles (pkg) {
  const part = 'xl/styles.xml'
  const result = { dateByXf: [], boldByXf: [] }
  if (!pkg.has(part)) return result
  const root = parseXml(pkg.readText(part), part)

  const customDateFormats = new Set()
  for (const fmt of kids(kid(root, 'numFmts'), 'numFmt')) {
    const id = Number(attr(fmt, 'numFmtId'))
    const code = String(attr(fmt, 'formatCode') || '')
    // Strip literal text and colour/condition sections before sniffing for date tokens.
    const bare = code.replace(/\[[^\]]*\]/g, '').replace(/"[^"]*"/g, '')
    if (/[dmyhs]/i.test(bare) && !/^[^dmy]*0+([.,]0+)?%?[^dmy]*$/.test(bare)) customDateFormats.add(id)
  }

  const bolds = kids(kid(root, 'fonts'), 'font').map((f) => !!kid(f, 'b'))

  for (const xf of kids(kid(root, 'cellXfs'), 'xf')) {
    const numFmtId = Number(attr(xf, 'numFmtId') || 0)
    result.dateByXf.push(BUILTIN_DATE_FORMATS.has(numFmtId) || customDateFormats.has(numFmtId))
    const fontId = Number(attr(xf, 'fontId') || 0)
    result.boldByXf.push(!!bolds[fontId])
  }
  return result
}

function serialToDate (serial, date1904) {
  const base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)
  const ms = Math.round(serial * 86400 * 1000)
  return new Date(base + ms)
}

function readWorkbook (pkg, label) {
  const root = parseXml(pkg.readText(WORKBOOK_PART), WORKBOOK_PART)
  const rels = new Map()
  const relPart = 'xl/_rels/workbook.xml.rels'
  if (pkg.has(relPart)) {
    for (const rel of kids(parseXml(pkg.readText(relPart), relPart), 'Relationship')) {
      rels.set(attr(rel, 'Id'), attr(rel, 'Target'))
    }
  }

  const date1904 = attr(kid(root, 'workbookPr'), 'date1904') === '1' ||
    attr(kid(root, 'workbookPr'), 'date1904') === 'true'

  const sheets = kids(kid(root, 'sheets'), 'sheet').map((sheet) => {
    const rid = attr(sheet, 'id')
    let target = rels.get(rid) || ''
    if (target.startsWith('/')) target = target.slice(1)
    else if (target) target = 'xl/' + target.replace(/^\.\//, '')
    return {
      name: attr(sheet, 'name') || 'Sheet',
      state: attr(sheet, 'state') || 'visible',
      part: target
    }
  })

  const definedNames = kids(kid(root, 'definedNames'), 'definedName')
    .map((node) => {
      const name = attr(node, 'name')
      const ref = textOf(node)
      const range = parseRangeRef(ref)
      // Skip Excel's own internal names such as _xlnm.Print_Area.
      if (!name || name.startsWith('_xlnm') || !range) return null
      return { name, ref, ...range }
    })
    .filter(Boolean)

  if (!sheets.length) {
    fail(CODES.XLSX_EMPTY, `${label} declares no worksheets`, {
      hint: 'The workbook is empty or only holds chart sheets.'
    })
  }
  return { sheets, definedNames, date1904 }
}

function readSheet (pkg, sheet, shared, styles, date1904, label) {
  if (!sheet.part || !pkg.has(sheet.part)) {
    fail(CODES.PART_MISSING, `${label}: worksheet "${sheet.name}" points at a missing part ("${sheet.part || 'unknown'}")`, {
      hint: 'The workbook relationships are inconsistent. Re-save the file from Excel.'
    })
  }
  const root = parseXml(pkg.readText(sheet.part), sheet.part)

  const rowsByIndex = new Map()
  let maxCol = -1
  let maxRow = -1

  for (const row of kids(kid(root, 'sheetData'), 'row')) {
    const rowIndex = Number(attr(row, 'r') || 0) - 1
    const cells = new Map()
    for (const c of kids(row, 'c')) {
      const ref = attr(c, 'r')
      const pos = ref ? parseCellRef(ref) : null
      const colIndex = pos ? pos.col : cells.size
      const type = attr(c, 't') || 'n'
      const styleIndex = Number(attr(c, 's') || 0)

      let value = null
      let text = ''
      if (type === 'inlineStr') {
        text = textOf(kid(c, 'is'))
        value = text
      } else {
        const v = kid(c, 'v')
        const rawValue = v ? textOf(v) : ''
        if (type === 's') {
          const idx = Number(rawValue)
          text = shared[idx] !== undefined ? shared[idx] : ''
          value = text
        } else if (type === 'b') {
          value = rawValue === '1'
          text = value ? 'TRUE' : 'FALSE'
        } else if (type === 'e') {
          value = null
          text = rawValue
        } else if (type === 'str') {
          value = rawValue
          text = rawValue
        } else if (rawValue === '') {
          value = null
          text = ''
        } else {
          const num = Number(rawValue)
          if (styles.dateByXf[styleIndex]) {
            value = serialToDate(num, date1904)
            text = value.toISOString().slice(0, 10)
          } else {
            value = num
            text = String(num)
          }
        }
      }

      cells.set(colIndex, {
        text,
        value,
        type: value instanceof Date ? 'date' : typeof value === 'number' ? 'number' : typeof value === 'boolean' ? 'boolean' : 'string',
        bold: !!styles.boldByXf[styleIndex],
        colSpan: 1,
        rowSpan: 1
      })
      if (colIndex > maxCol) maxCol = colIndex
    }
    if (rowIndex >= 0) {
      rowsByIndex.set(rowIndex, cells)
      if (rowIndex > maxRow) maxRow = rowIndex
    }
  }

  const merges = kids(kid(root, 'mergeCells'), 'mergeCell')
    .map((m) => parseRangeRef(attr(m, 'ref')))
    .filter(Boolean)

  // Materialise a dense grid so the emitter can walk rows and columns directly.
  const rows = []
  for (let r = 0; r <= maxRow; r++) {
    const source = rowsByIndex.get(r) || new Map()
    const cells = []
    for (let c = 0; c <= maxCol; c++) {
      cells.push(source.get(c) || { text: '', value: null, type: 'string', bold: false, colSpan: 1, rowSpan: 1 })
    }
    rows.push({ cells })
  }

  for (const m of merges) {
    const anchor = rows[m.startRow] && rows[m.startRow].cells[m.startCol]
    if (!anchor) continue
    anchor.colSpan = m.endCol - m.startCol + 1
    anchor.rowSpan = m.endRow - m.startRow + 1
    for (let r = m.startRow; r <= m.endRow; r++) {
      for (let c = m.startCol; c <= m.endCol; c++) {
        if (r === m.startRow && c === m.startCol) continue
        if (rows[r] && rows[r].cells[c]) rows[r].cells[c].merged = true
      }
    }
  }

  return {
    name: sheet.name,
    hidden: sheet.state !== 'visible',
    rows,
    columnCount: maxCol + 1,
    merges
  }
}

/**
 * Reads a .xlsx file into the intermediate document model.
 * @param {Buffer} buf
 * @param {string} label
 * @param {Object} [options]
 * @param {string} [options.sheet] read only this sheet
 */
function readXlsx (buf, label, options = {}) {
  const pkg = openPackage(buf, label)
  if (!pkg.has(WORKBOOK_PART)) {
    const looksLikeDocx = pkg.has('word/document.xml')
    fail(CODES.PART_MISSING, `${label} is not an Excel workbook: it has no ${WORKBOOK_PART}`, {
      hint: looksLikeDocx
        ? 'This package contains word/document.xml, so it is a Word document — give it the .docx extension.'
        : 'Only Excel 2007+ .xlsx/.xlsm packages are supported, not .xls, .csv or .ods.'
    })
  }

  const { sheets, definedNames, date1904 } = readWorkbook(pkg, label)
  const shared = readSharedStrings(pkg)
  const styles = readStyles(pkg)

  let wanted = sheets
  if (options.sheet) {
    wanted = sheets.filter((s) => s.name === options.sheet)
    if (!wanted.length) {
      fail(CODES.BAD_OPTION, `${label} has no sheet named "${options.sheet}"`, {
        hint: `Sheets in this workbook: ${sheets.map((s) => s.name).join(', ')}.`
      })
    }
  }

  const read = wanted.map((sheet) => readSheet(pkg, sheet, shared, styles, date1904, label))
  const withData = read.filter((s) => s.rows.length)
  if (!withData.length) {
    fail(CODES.XLSX_EMPTY, `${label} contains no filled cells`, {
      hint: 'Every worksheet in the workbook is blank.'
    })
  }

  return {
    kind: 'xlsx',
    label,
    orientation: 'landscape',
    sheets: read,
    definedNames
  }
}

module.exports = { readXlsx, columnToIndex, indexToColumn, parseRangeRef, parseCellRef }
