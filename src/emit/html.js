'use strict'

const { scan } = require('../placeholders')
const { planRows } = require('../sections')
const { indexToColumn } = require('../xlsx/read')
const { fail, CODES } = require('../errors')

const ALIGN = { left: 'left', right: 'right', center: 'center', both: 'justify', justify: 'justify' }

function escapeHtml (text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

/** Keeps runs of spaces and tabs visible in HTML the way the UB templates do. */
function preserveSpacing (text) {
  return escapeHtml(text)
    .replace(/\t/g, '&nbsp;&nbsp;&nbsp;&nbsp;')
    .replace(/ {2,}/g, (run) => '&nbsp;'.repeat(run.length - 1) + ' ')
}

function mustacheFor (token, options) {
  switch (token.kind) {
    case 'var':
      return `{{${token.name}}}`
    case 'raw':
      return `{{{${token.name}}}}`
    case 'format':
      if (options.lambdas === false) return `{{${token.name}}}`
      return `{{#${token.lambda}}}"${token.name}","${token.pattern}"{{/${token.lambda}}}`
    default:
      return ''
  }
}

function tokensToHtml (tokens, options) {
  let out = ''
  for (const token of tokens) {
    out += token.kind === 'text' ? preserveSpacing(token.text) : mustacheFor(token, options)
  }
  return out
}

function runStyle (run) {
  const parts = []
  if (run.sizePt) parts.push(`font-size: ${run.sizePt}pt`)
  if (run.color) parts.push(`color: ${run.color}`)
  if (run.font) parts.push(`font-family: ${run.font}`)
  return parts.join('; ')
}

function wrapRun (html, run) {
  if (!html) return ''
  let out = html
  if (run.bold) out = `<b>${out}</b>`
  if (run.italic) out = `<i>${out}</i>`
  if (run.underline) out = `<u>${out}</u>`
  if (run.strike) out = `<s>${out}</s>`
  if (run.vertAlign === 'superscript') out = `<sup>${out}</sup>`
  if (run.vertAlign === 'subscript') out = `<sub>${out}</sub>`
  const style = runStyle(run)
  if (style) out = `<span style="${style}">${out}</span>`
  return out
}

/** Stable identity for run formatting, so neighbouring equal runs merge. */
function styleKey (run) {
  return JSON.stringify([
    !!run.bold, !!run.italic, !!run.underline, !!run.strike,
    run.vertAlign || '', run.sizePt || 0, run.color || '', run.font || ''
  ])
}

/**
 * Converts run fragments into HTML + mustache, collecting the tokens on the way
 * so callers can inspect the placeholders a block contains.
 *
 * Word splits a paragraph into runs wherever formatting, spell-check state or
 * a revision changes, so `[[organizationName]]` routinely arrives as
 * `[[organiz` + `ationName]]`. Placeholders are therefore scanned over the
 * whole paragraph text, and each resulting piece is re-dressed with the
 * formatting of the characters it came from.
 */
function renderRuns (runs, ctx) {
  const pieces = []
  const tokens = []

  let buffer = ''
  const owners = []
  const propsByKey = new Map()

  const flush = () => {
    if (!buffer) return
    const scanned = scan(buffer, ctx.options, ctx.where)
    let pos = 0
    for (const token of scanned) {
      if (token.kind === 'text') {
        const stop = pos + token.text.length
        let start = pos
        while (start < stop) {
          const key = owners[start]
          let end = start + 1
          while (end < stop && owners[end] === key) end++
          pieces.push(wrapRun(preserveSpacing(buffer.slice(start, end)), propsByKey.get(key) || {}))
          start = end
        }
        pos = stop
      } else {
        tokens.push(token)
        pieces.push(wrapRun(mustacheFor(token, ctx.options), propsByKey.get(owners[pos]) || {}))
        pos += token.raw.length
      }
    }
    buffer = ''
    owners.length = 0
  }

  for (const run of runs) {
    if (run.break) { flush(); pieces.push('<br/>'); continue }
    if (run.control) {
      flush()
      const token = { kind: 'var', name: run.control }
      tokens.push(token)
      pieces.push(mustacheFor(token, ctx.options))
      continue
    }
    if (run.link) {
      flush()
      const inner = renderRuns(run.runs, ctx)
      tokens.push(...inner.tokens)
      pieces.push(`<a href="${escapeHtml(run.link)}">${inner.html}</a>`)
      continue
    }
    if (run.text === undefined || run.text === '') continue
    const key = styleKey(run)
    if (!propsByKey.has(key)) propsByKey.set(key, run)
    for (let i = 0; i < run.text.length; i++) owners.push(key)
    buffer += run.text
  }
  flush()

  return { html: pieces.join(''), tokens }
}

function sectionOpen (name, inverted, ctx) {
  const tag = `{{${inverted ? '^' : '#'}${name}}}`
  return ctx.options.sectionStyle === 'bare' ? tag : `<!--${tag}-->`
}

function sectionClose (name, ctx) {
  const tag = `{{/${name}}}`
  return ctx.options.sectionStyle === 'bare' ? tag : `<!--${tag}-->`
}

function recordTokens (tokens, ctx) {
  for (const token of tokens) {
    if (token.kind === 'var' || token.kind === 'raw' || token.kind === 'format') {
      const path = ctx.scope.length ? ctx.scope.join('.') + '.' + token.name : token.name
      ctx.variables.add(path)
      if (!ctx.fields.has(path)) {
        ctx.fields.set(path, { path, kind: token.kind, pattern: token.pattern || null, caption: token.caption || null })
      }
    }
  }
}

function paragraphStyle (block) {
  const parts = []
  const align = ALIGN[block.align]
  if (align) parts.push(`text-align: ${align}`)
  return parts.length ? ` style="${parts.join('; ')}"` : ''
}

function cellStyle (cell, options) {
  const parts = [`border: 1px solid ${options.borderColor}`, 'padding: 0px 2px 0px 2px']
  if (cell.widthPt) parts.push(`width: ${Math.round(cell.widthPt)}pt`)
  if (cell.fill) parts.push(`background-color: ${cell.fill}`)
  if (cell.vAlign) parts.push(`vertical-align: ${cell.vAlign === 'center' ? 'middle' : cell.vAlign}`)
  if (cell.align) parts.push(`text-align: ${cell.align}`)
  return parts.join('; ')
}

function renderCellBlocks (cell, ctx) {
  const pieces = []
  const tokens = []
  for (const block of cell.blocks || []) {
    if (block.type === 'table') {
      pieces.push(renderTable(block, ctx))
      continue
    }
    const rendered = renderRuns(block.runs || [], ctx)
    tokens.push(...rendered.tokens)
    pieces.push(rendered.html)
  }
  return { html: pieces.filter((p) => p !== '').join('<br/>') || '&nbsp;', tokens }
}

/** Pre-computes the tokens of every cell so the section planner can see them. */
function tokeniseTableRows (block, ctx) {
  return block.rows.map((row) => {
    let column = 0
    return {
      header: row.header,
      cells: row.cells.map((cell) => {
        const rendered = renderCellBlocks(cell, ctx)
        // Only a single-column cell can carry a width; a merged one would
        // otherwise claim the width of its first column alone.
        const widthPt = cell.colSpan > 1
          ? null
          : cell.widthPt || (block.grid && block.grid[column]) || null
        column += cell.colSpan || 1
        return { ...cell, tokens: rendered.tokens, html: rendered.html, widthPt }
      })
    }
  })
}

/**
 * Re-renders a cell after the section planner has rewritten its tokens
 * (stripped prefixes, removed markers).
 */
function renderPlannedCell (cell, ctx) {
  if (!cell.tokens.length) return cell.html
  return tokensToHtml(cell.tokens, ctx.options) || '&nbsp;'
}

function renderTable (block, ctx) {
  const rows = tokeniseTableRows(block, ctx)
  const plan = planRows(rows, { ...ctx.options, where: ctx.where })

  const lines = []
  lines.push(`<table style="${ctx.options.tableStyle}" border="0" cellspacing="0" cellpadding="0">`)
  lines.push('<tbody>')

  for (const item of plan) {
    if (item.type === 'open') {
      lines.push(sectionOpen(item.name, item.inverted, ctx))
      ctx.scope.push(item.name)
      ctx.sections.push(ctx.scope.join('.'))
      continue
    }
    if (item.type === 'close') {
      ctx.scope.pop()
      lines.push(sectionClose(item.name, ctx))
      continue
    }
    const row = item.row
    const cells = row.cells.map((cell) => {
      recordTokens(cell.tokens, ctx)
      const tag = row.header ? 'th' : 'td'
      const attrs = []
      if (cell.colSpan > 1) attrs.push(` colspan="${cell.colSpan}"`)
      if (cell.rowSpan > 1) attrs.push(` rowspan="${cell.rowSpan}"`)
      return `<${tag} style="${cellStyle(cell, ctx.options)}"${attrs.join('')}>${renderPlannedCell(cell, ctx)}</${tag}>`
    })
    lines.push(`<tr>${cells.join('')}</tr>`)
  }

  lines.push('</tbody>')
  lines.push('</table>')
  return lines.join('\n')
}

function renderList (block, ctx) {
  const tag = block.ordered ? 'ol' : 'ul'
  const lines = [`<${tag}>`]
  let depth = 0
  for (const item of block.items) {
    while (depth < item.level) { lines.push(`<${tag}>`); depth++ }
    while (depth > item.level) { lines.push(`</${tag}>`); depth-- }
    const rendered = renderRuns(item.runs, ctx)
    recordTokens(rendered.tokens, ctx)
    lines.push(`<li>${rendered.html || '&nbsp;'}</li>`)
  }
  while (depth > 0) { lines.push(`</${tag}>`); depth-- }
  lines.push(`</${tag}>`)
  return lines.join('\n')
}

/**
 * A paragraph that holds nothing but a section marker becomes a standalone
 * `<!--{{#name}}-->` line wrapping everything up to its closing marker.
 */
function paragraphMarker (block, ctx) {
  const rendered = scan((block.runs || []).map((r) => r.text || '').join(''), ctx.options, ctx.where)
  const meaningful = rendered.filter((t) => t.kind !== 'comment' && !(t.kind === 'text' && !t.text.trim()))
  if (meaningful.length !== 1) return null
  const token = meaningful[0]
  if (token.kind === 'sectionOpen') return { type: 'open', name: token.name, inverted: false }
  if (token.kind === 'invertedOpen') return { type: 'open', name: token.name, inverted: true }
  if (token.kind === 'sectionClose') return { type: 'close', name: token.name }
  return null
}

function renderDocxBlocks (blocks, ctx) {
  const lines = []
  for (const block of blocks) {
    if (block.type === 'paragraph' || block.type === 'heading') {
      const marker = paragraphMarker(block, ctx)
      if (marker) {
        if (marker.type === 'open') {
          lines.push(sectionOpen(marker.name, marker.inverted, ctx))
          ctx.scope.push(marker.name)
          ctx.sections.push(ctx.scope.join('.'))
        } else {
          ctx.scope.pop()
          lines.push(sectionClose(marker.name, ctx))
        }
        continue
      }
    }

    switch (block.type) {
      case 'heading': {
        const rendered = renderRuns(block.runs, ctx)
        recordTokens(rendered.tokens, ctx)
        const level = Math.min(6, Math.max(1, block.level + 1))
        lines.push(`<h${level}${paragraphStyle(block)}>${rendered.html}</h${level}>`)
        break
      }
      case 'paragraph': {
        const rendered = renderRuns(block.runs, ctx)
        recordTokens(rendered.tokens, ctx)
        lines.push(`<p${paragraphStyle(block)}>${rendered.html || '&nbsp;'}</p>`)
        break
      }
      case 'list':
        lines.push(renderList(block, ctx))
        break
      case 'table':
        lines.push(renderTable(block, ctx))
        break
      default:
        break
    }
  }
  return lines
}

/**
 * A named range that covers more than one cell marks a repeating block: the
 * rows it spans are wrapped in `{{#rangeName}}…{{/rangeName}}`. A range over a
 * single cell names that cell instead (see `singleCellNames` below).
 */
function sectionsFromDefinedNames (sheet, definedNames) {
  return definedNames
    .filter((dn) => (dn.sheet === null || dn.sheet === sheet.name) &&
      !(dn.endRow === dn.startRow && dn.endCol === dn.startCol))
    .sort((a, b) => a.startRow - b.startRow || b.endRow - a.endRow)
}

function renderSheet (sheet, model, ctx) {
  const lines = []
  lines.push(`<h3>${escapeHtml(sheet.name)}</h3>`)

  const ranges = sectionsFromDefinedNames(sheet, model.definedNames)
  const singleCellNames = new Map()
  for (const dn of model.definedNames) {
    if ((dn.sheet === null || dn.sheet === sheet.name) && dn.endRow === dn.startRow && dn.endCol === dn.startCol) {
      singleCellNames.set(`${dn.startRow}:${dn.startCol}`, dn.name)
    }
  }

  const rows = sheet.rows.map((row, rowIndex) => ({
    header: rowIndex === 0 && ctx.options.firstRowIsHeader,
    cells: row.cells
      .map((cell, colIndex) => {
        if (cell.merged) return null
        const named = singleCellNames.get(`${rowIndex}:${colIndex}`)
        const source = cell.text === '' && named ? `[[${named}]]` : cell.text
        const tokens = scan(source, ctx.options, `${ctx.where} sheet "${sheet.name}" cell ${indexToColumn(colIndex)}${rowIndex + 1}`)
        return {
          colSpan: cell.colSpan,
          rowSpan: cell.rowSpan,
          align: cell.type === 'number' ? 'right' : null,
          fill: null,
          vAlign: null,
          widthPt: null,
          bold: cell.bold,
          tokens,
          html: tokensToHtml(tokens, ctx.options) || '&nbsp;'
        }
      })
      .filter(Boolean)
  }))

  // Wrap the rows covered by a multi-row named range, innermost ranges first.
  const openAt = new Map()
  const closeAt = new Map()
  for (const dn of ranges) {
    if (!openAt.has(dn.startRow)) openAt.set(dn.startRow, [])
    if (!closeAt.has(dn.endRow)) closeAt.set(dn.endRow, [])
    openAt.get(dn.startRow).push(dn.name)
    closeAt.get(dn.endRow).unshift(dn.name)
  }

  lines.push(`<table style="${ctx.options.tableStyle}" border="0" cellspacing="0" cellpadding="0">`)
  lines.push('<tbody>')

  for (let r = 0; r < rows.length; r++) {
    for (const name of openAt.get(r) || []) {
      lines.push(sectionOpen(name, false, ctx))
      ctx.scope.push(name)
      ctx.sections.push(ctx.scope.join('.'))
    }

    // Inside a named range the section is already decided, so the prefix and
    // duplicate-row rules stay out of the way.
    const plan = planRows([rows[r]], {
      ...ctx.options,
      autoSections: ctx.options.autoSections && ctx.scope.length === 0,
      where: ctx.where
    })
    for (const item of plan) {
      if (item.type === 'open') {
        lines.push(sectionOpen(item.name, item.inverted, ctx))
        ctx.scope.push(item.name)
        ctx.sections.push(ctx.scope.join('.'))
        continue
      }
      if (item.type === 'close') {
        ctx.scope.pop()
        lines.push(sectionClose(item.name, ctx))
        continue
      }
      const cells = item.row.cells.map((cell) => {
        recordTokens(cell.tokens, ctx)
        const tag = item.row.header ? 'th' : 'td'
        const attrs = []
        if (cell.colSpan > 1) attrs.push(` colspan="${cell.colSpan}"`)
        if (cell.rowSpan > 1) attrs.push(` rowspan="${cell.rowSpan}"`)
        const body = renderPlannedCell(cell, ctx)
        return `<${tag} style="${cellStyle(cell, ctx.options)}"${attrs.join('')}>${cell.bold ? `<b>${body}</b>` : body}</${tag}>`
      })
      lines.push(`<tr>${cells.join('')}</tr>`)
    }

    for (const name of closeAt.get(r) || []) {
      ctx.scope.pop()
      lines.push(sectionClose(name, ctx))
    }
  }

  lines.push('</tbody>')
  lines.push('</table>')
  return lines.join('\n')
}

const DEFAULTS = Object.freeze({
  sectionStyle: 'comment',
  lambdas: true,
  autoSections: true,
  autoSectionName: 'items',
  orientation: 'auto',
  firstRowIsHeader: false,
  borderColor: '#999999',
  tableStyle: 'font-family: TimesNewRoman; font-size: 11pt; border-collapse: collapse; table-layout: fixed;',
  pageDirective: true
})

/**
 * Renders the intermediate document model as a UB report template.
 *
 * @param {Object} model result of readDocx/readXlsx
 * @param {Object} [userOptions]
 * @returns {{template: string, variables: string[], sections: string[]}}
 */
function emitTemplate (model, userOptions = {}) {
  const options = { ...DEFAULTS, ...userOptions }
  const ctx = {
    options,
    where: model.label,
    variables: new Set(),
    fields: new Map(),
    sections: [],
    scope: []
  }

  const lines = []
  if (options.pageDirective) {
    const orientation = options.orientation === 'auto' ? model.orientation : options.orientation
    lines.push(`<!--%pageOrientation:${orientation}-->`)
  }

  if (model.kind === 'docx') {
    lines.push(...renderDocxBlocks(model.blocks, ctx))
  } else {
    for (const sheet of model.sheets) {
      if (sheet.hidden && !options.includeHiddenSheets) continue
      if (!sheet.rows.length) continue
      lines.push(renderSheet(sheet, model, ctx))
    }
  }

  if (ctx.scope.length) {
    fail(CODES.SECTION_UNBALANCED, `${model.label}: section [[#${ctx.scope[ctx.scope.length - 1]}]] is never closed`, {
      hint: 'Add the matching [[/name]] paragraph where the repeated part ends.'
    })
  }

  return {
    template: lines.join('\n') + '\n',
    variables: [...ctx.variables].sort(),
    sections: [...new Set(ctx.sections)].sort(),
    fields: [...ctx.fields.values()].sort((a, b) => a.path.localeCompare(b.path))
  }
}

module.exports = { emitTemplate, escapeHtml, DEFAULTS }
