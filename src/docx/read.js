'use strict'

const { openPackage } = require('../ooxml/zip')
const { parseXml, kids, kid, attr, textOf, onOff } = require('../ooxml/xml')
const { fail, CODES } = require('../errors')

const DOCUMENT_PART = 'word/document.xml'

/** Half-points -> points. */
function halfPointsToPt (value) {
  const n = Number(value)
  return Number.isFinite(n) ? n / 2 : null
}

/** Twentieths of a point -> points. */
function twipsToPt (value) {
  const n = Number(value)
  return Number.isFinite(n) ? n / 20 : null
}

function headingLevelFromStyleId (styleId, styleNames) {
  if (!styleId) return 0
  const direct = /^heading\s*([1-9])$/i.exec(styleId)
  if (direct) return Number(direct[1])
  const name = styleNames.get(styleId)
  if (name) {
    const byName = /^(?:heading|заголовок|заголовок рівня)\s*([1-9])$/i.exec(name.trim())
    if (byName) return Number(byName[1])
  }
  return 0
}

function readStyleNames (pkg) {
  const names = new Map()
  if (!pkg.has('word/styles.xml')) return names
  const root = parseXml(pkg.readText('word/styles.xml'), 'word/styles.xml')
  for (const style of kids(root, 'style')) {
    const id = attr(style, 'styleId')
    const name = attr(kid(style, 'name'), 'val')
    if (id && name) names.set(id, name)
  }
  return names
}

function readNumberingFormats (pkg) {
  // numId -> ilvl -> numFmt
  const byNumId = new Map()
  if (!pkg.has('word/numbering.xml')) return byNumId
  const root = parseXml(pkg.readText('word/numbering.xml'), 'word/numbering.xml')

  const abstract = new Map()
  for (const node of kids(root, 'abstractNum')) {
    const id = attr(node, 'abstractNumId')
    const levels = new Map()
    for (const lvl of kids(node, 'lvl')) {
      levels.set(attr(lvl, 'ilvl') || '0', attr(kid(lvl, 'numFmt'), 'val') || 'decimal')
    }
    if (id !== undefined) abstract.set(id, levels)
  }
  for (const node of kids(root, 'num')) {
    const numId = attr(node, 'numId')
    const abstractId = attr(kid(node, 'abstractNumId'), 'val')
    if (numId !== undefined) byNumId.set(numId, abstract.get(abstractId) || new Map())
  }
  return byNumId
}

function readRelationships (pkg) {
  const rels = new Map()
  const part = 'word/_rels/document.xml.rels'
  if (!pkg.has(part)) return rels
  const root = parseXml(pkg.readText(part), part)
  for (const rel of kids(root, 'Relationship')) {
    const id = attr(rel, 'Id')
    if (id) rels.set(id, { target: attr(rel, 'Target'), type: attr(rel, 'Type') })
  }
  return rels
}

function runProperties (rPr, defaults) {
  const props = { ...defaults }
  if (!rPr) return props
  if (kid(rPr, 'b')) props.bold = onOff(kid(rPr, 'b'))
  if (kid(rPr, 'i')) props.italic = onOff(kid(rPr, 'i'))
  if (kid(rPr, 'strike')) props.strike = onOff(kid(rPr, 'strike'))
  const u = kid(rPr, 'u')
  if (u) {
    const val = attr(u, 'val')
    props.underline = !!val && val !== 'none'
  }
  const sz = kid(rPr, 'sz')
  if (sz) props.sizePt = halfPointsToPt(attr(sz, 'val'))
  const color = kid(rPr, 'color')
  if (color) {
    const val = attr(color, 'val')
    if (val && val !== 'auto') props.color = '#' + val.replace(/^#/, '')
  }
  const fonts = kid(rPr, 'rFonts')
  if (fonts) props.font = attr(fonts, 'ascii') || attr(fonts, 'hAnsi') || props.font
  const vert = kid(rPr, 'vertAlign')
  if (vert) props.vertAlign = attr(vert, 'val')
  return props
}

/** Flattens one `w:r` into run fragments. */
function readRun (node, defaults, out) {
  const props = runProperties(kid(node, 'rPr'), defaults)
  for (const child of kids(node)) {
    switch (child.local) {
      case 't':
        out.push({ ...props, text: textOf(child) })
        break
      case 'tab':
        out.push({ ...props, text: '\t' })
        break
      case 'br':
      case 'cr':
        out.push({ break: true })
        break
      case 'noBreakHyphen':
        out.push({ ...props, text: '-' })
        break
      case 'softHyphen':
        out.push({ ...props, text: '­' })
        break
      case 'sym': {
        const char = attr(child, 'char')
        if (char) out.push({ ...props, text: String.fromCodePoint(parseInt(char, 16)) })
        break
      }
      default:
        break // drawings, instrText, comments: nothing to carry over
    }
  }
}

/**
 * Walks run containers: `w:r`, `w:hyperlink`, `w:ins`, `w:smartTag`, `w:sdt`.
 * Tracked deletions (`w:del`) are skipped on purpose — a template should not
 * carry text its author removed.
 */
function readRunContainer (node, ctx, out) {
  for (const child of kids(node)) {
    switch (child.local) {
      case 'r':
        readRun(child, ctx.defaults, out)
        break
      case 'hyperlink': {
        const id = attr(child, 'id')
        const rel = id ? ctx.rels.get(id) : null
        const href = rel ? rel.target : attr(child, 'anchor') ? '#' + attr(child, 'anchor') : null
        const inner = []
        readRunContainer(child, ctx, inner)
        if (href) out.push({ link: href, runs: inner })
        else out.push(...inner)
        break
      }
      case 'ins':
      case 'smartTag':
      case 'bookmarkStart':
        readRunContainer(child, ctx, out)
        break
      case 'sdt': {
        // A Word content control carries its own name; treat it as a placeholder
        // so `[[ ]]` brackets are not the only way to mark a field.
        const pr = kid(child, 'sdtPr')
        const tag = attr(kid(pr, 'tag'), 'val') || attr(kid(pr, 'alias'), 'val')
        const content = kid(child, 'sdtContent')
        if (tag) {
          out.push({ control: tag })
        } else if (content) {
          readRunContainer(content, ctx, out)
        }
        break
      }
      case 'del':
        break
      default:
        break
    }
  }
}

function readParagraph (node, ctx) {
  const pPr = kid(node, 'pPr')
  const styleId = attr(kid(pPr, 'pStyle'), 'val')
  const align = attr(kid(pPr, 'jc'), 'val') || null
  const numPr = kid(pPr, 'numPr')
  const runs = []
  readRunContainer(node, ctx, runs)

  const outline = attr(kid(pPr, 'outlineLvl'), 'val')
  let level = headingLevelFromStyleId(styleId, ctx.styleNames)
  if (!level && outline !== undefined && Number(outline) >= 0 && Number(outline) <= 8) {
    level = Number(outline) + 1
  }

  const base = { runs, align, styleId: styleId || null }

  if (numPr) {
    const numId = attr(kid(numPr, 'numId'), 'val')
    const ilvl = attr(kid(numPr, 'ilvl'), 'val') || '0'
    const fmt = (ctx.numbering.get(numId) || new Map()).get(ilvl) || 'decimal'
    return { type: 'listItem', ...base, numId: numId || '0', level: Number(ilvl), ordered: fmt !== 'bullet' }
  }
  if (level) return { type: 'heading', level, ...base }
  return { type: 'paragraph', ...base }
}

function cellProperties (tc) {
  const tcPr = kid(tc, 'tcPr')
  const gridSpan = Number(attr(kid(tcPr, 'gridSpan'), 'val') || 1)
  const vMergeNode = kid(tcPr, 'vMerge')
  const vMerge = vMergeNode ? (attr(vMergeNode, 'val') || 'continue') : null
  const widthNode = kid(tcPr, 'tcW')
  const width = widthNode && attr(widthNode, 'type') === 'dxa' ? twipsToPt(attr(widthNode, 'w')) : null
  const shd = kid(tcPr, 'shd')
  const fillRaw = shd ? attr(shd, 'fill') : null
  return {
    colSpan: Number.isFinite(gridSpan) && gridSpan > 0 ? gridSpan : 1,
    vMerge,
    widthPt: width,
    vAlign: attr(kid(tcPr, 'vAlign'), 'val') || null,
    fill: fillRaw && fillRaw !== 'auto' ? '#' + fillRaw.replace(/^#/, '') : null
  }
}

function readTable (node, ctx) {
  const grid = kids(kid(node, 'tblGrid'), 'gridCol').map((c) => twipsToPt(attr(c, 'w')))
  const rows = []

  for (const tr of kids(node, 'tr')) {
    const isHeader = !!kid(kid(tr, 'trPr'), 'tblHeader')
    const cells = []
    for (const tc of kids(tr, 'tc')) {
      const props = cellProperties(tc)
      const blocks = []
      for (const child of kids(tc)) {
        if (child.local === 'p') blocks.push(readParagraph(child, ctx))
        else if (child.local === 'tbl') blocks.push(readTable(child, ctx))
      }
      cells.push({ ...props, blocks, rowSpan: 1 })
    }
    rows.push({ cells, header: isHeader })
  }

  // Resolve vertical merges into rowSpan on the "restart" cell.
  for (let r = 0; r < rows.length; r++) {
    rows[r].cells.forEach((cell, c) => {
      if (cell.vMerge !== 'restart') return
      let span = 1
      for (let n = r + 1; n < rows.length; n++) {
        const below = rows[n].cells[c]
        if (below && below.vMerge === 'continue') { span++; below.merged = true } else break
      }
      cell.rowSpan = span
    })
  }
  for (const row of rows) row.cells = row.cells.filter((cell) => !cell.merged)

  return { type: 'table', rows, grid: grid.filter((w) => w !== null) }
}

function readSectionProperties (body) {
  const sectPr = kid(body, 'sectPr')
  const pgSz = kid(sectPr, 'pgSz')
  const orient = pgSz ? attr(pgSz, 'orient') : null
  const w = pgSz ? Number(attr(pgSz, 'w')) : NaN
  const h = pgSz ? Number(attr(pgSz, 'h')) : NaN
  if (orient === 'landscape') return { orientation: 'landscape' }
  if (Number.isFinite(w) && Number.isFinite(h) && w > h) return { orientation: 'landscape' }
  return { orientation: 'portrait' }
}

/** Collapses consecutive `listItem` blocks into `list` blocks. */
function groupLists (blocks) {
  const out = []
  let current = null
  for (const block of blocks) {
    if (block.type === 'listItem') {
      if (current && current.numId === block.numId && current.ordered === block.ordered) {
        current.items.push({ level: block.level, runs: block.runs })
        continue
      }
      current = { type: 'list', ordered: block.ordered, numId: block.numId, items: [{ level: block.level, runs: block.runs }] }
      out.push(current)
      continue
    }
    current = null
    out.push(block)
  }
  return out
}

/**
 * Reads a .docx file into the intermediate document model.
 * @param {Buffer} buf
 * @param {string} label
 */
function readDocx (buf, label) {
  const pkg = openPackage(buf, label)
  if (!pkg.has(DOCUMENT_PART)) {
    const looksLikeXlsx = pkg.has('xl/workbook.xml')
    fail(CODES.PART_MISSING, `${label} is not a Word document: it has no ${DOCUMENT_PART}`, {
      hint: looksLikeXlsx
        ? 'This package contains xl/workbook.xml, so it is a spreadsheet — give it the .xlsx extension.'
        : 'Only Word 2007+ .docx packages are supported, not .doc, .rtf or .odt.'
    })
  }

  const root = parseXml(pkg.readText(DOCUMENT_PART), DOCUMENT_PART)
  const body = kid(root, 'body')
  if (!body) fail(CODES.XML_MALFORMED, `${label}: ${DOCUMENT_PART} has no <w:body>`)

  const styleNames = readStyleNames(pkg)
  const ctx = {
    styleNames,
    numbering: readNumberingFormats(pkg),
    rels: readRelationships(pkg),
    defaults: {}
  }

  const blocks = []
  for (const child of kids(body)) {
    if (child.local === 'p') blocks.push(readParagraph(child, ctx))
    else if (child.local === 'tbl') blocks.push(readTable(child, ctx))
  }

  const grouped = groupLists(blocks)
  if (!grouped.length) {
    fail(CODES.DOCX_EMPTY, `${label} has no paragraphs or tables to convert`, {
      hint: 'The document body is empty. Check that the text is not entirely inside headers, footers or text boxes, which this converter does not read.'
    })
  }

  return {
    kind: 'docx',
    label,
    ...readSectionProperties(body),
    blocks: grouped
  }
}

module.exports = { readDocx }
