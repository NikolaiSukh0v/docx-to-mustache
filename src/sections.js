'use strict'

const { fail, CODES } = require('./errors')
const { commonPrefix } = require('./naming')

/**
 * Turning table rows into mustache sections.
 *
 * Three rules, in order of precedence:
 *  1. Explicit markers written in the document — `[[#rows]]` / `[[/rows]]`.
 *  2. A shared dotted prefix — a row whose placeholders are all `item.*`
 *     becomes `{{#item}}…{{/item}}` with the prefix stripped off each name.
 *  3. Repeated rows — two or more neighbouring rows with exactly the same
 *     literal text and the same placeholders collapse into one repeated row.
 *
 * Rules 2 and 3 can be switched off with `autoSections: false`.
 */

function isBlank (tokens) {
  return tokens.every((t) => t.kind === 'comment' || (t.kind === 'text' && !t.text.trim()))
}

/** Removes section markers from a row and reports them. */
function extractMarkers (row) {
  const opens = []
  const closes = []
  for (const cell of row.cells) {
    const kept = []
    for (const token of cell.tokens) {
      if (token.kind === 'sectionOpen') opens.push({ name: token.name, inverted: false })
      else if (token.kind === 'invertedOpen') opens.push({ name: token.name, inverted: true })
      else if (token.kind === 'sectionClose') closes.push({ name: token.name })
      else if (token.kind !== 'comment') kept.push(token)
    }
    cell.tokens = kept
  }
  return { opens, closes }
}

function placeholderNames (row) {
  const names = []
  for (const cell of row.cells) {
    for (const token of cell.tokens) {
      if (token.kind === 'var' || token.kind === 'raw' || token.kind === 'format') names.push(token.name)
    }
  }
  return names
}

function stripPrefix (row, prefix) {
  const cut = prefix.length + 1
  for (const cell of row.cells) {
    for (const token of cell.tokens) {
      if (token.name && token.name.startsWith(prefix + '.')) token.name = token.name.slice(cut)
    }
  }
}

function signature (row) {
  return JSON.stringify(row.cells.map((cell) => ({
    c: cell.colSpan || 1,
    r: cell.rowSpan || 1,
    t: cell.tokens.map((token) => (token.kind === 'text' ? ['t', token.text.trim()] : [token.kind, token.name, token.pattern || '']))
  })))
}

/**
 * @param {Array} rows rows whose cells already carry `tokens`
 * @param {Object} options
 * @param {boolean} [options.autoSections=true]
 * @param {string} [options.autoSectionName='items']
 * @param {string} [options.where] used in error messages
 * @returns {Array} plan items: {type:'open'|'close'|'row'}
 */
function planRows (rows, options = {}) {
  const autoSections = options.autoSections !== false
  const where = options.where || 'a table'
  const plan = []
  const openStack = []
  let autoIndex = 0

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i]
    const { opens, closes } = extractMarkers(row)

    for (const open of opens) {
      plan.push({ type: 'open', name: open.name, inverted: open.inverted })
      openStack.push(open.name)
    }

    const rowIsEmpty = row.cells.every((cell) => isBlank(cell.tokens))
    const markerOnlyRow = (opens.length || closes.length) && rowIsEmpty

    if (!markerOnlyRow) {
      const names = placeholderNames(row)
      let wrapped = null

      if (autoSections && !openStack.length && !row.header && names.length) {
        const prefix = commonPrefix(names)
        if (prefix) {
          wrapped = prefix
          stripPrefix(row, prefix)
        }
      }

      if (wrapped) plan.push({ type: 'open', name: wrapped, inverted: false })
      plan.push({ type: 'row', row })

      // Swallow the neighbouring rows that repeat this one verbatim.
      if (autoSections && !row.header && names.length) {
        const sig = signature(row)
        let duplicates = 0
        while (i + 1 < rows.length) {
          const next = rows[i + 1]
          const probe = { cells: next.cells.map((cell) => ({ ...cell, tokens: cell.tokens.slice() })), header: next.header }
          extractMarkers(probe)
          if (probe.header || !probe.cells.length) break
          if (wrapped) stripPrefix(probe, wrapped)
          if (signature(probe) !== sig) break
          duplicates++
          i++
        }
        if (duplicates && !wrapped) {
          autoIndex++
          wrapped = autoIndex === 1 ? (options.autoSectionName || 'items') : `${options.autoSectionName || 'items'}${autoIndex}`
          plan.splice(plan.length - 1, 0, { type: 'open', name: wrapped, inverted: false })
        }
      }

      if (wrapped) plan.push({ type: 'close', name: wrapped })
    }

    for (const close of closes) {
      const expected = openStack.pop()
      if (expected === undefined) {
        fail(CODES.SECTION_UNBALANCED, `${where}: section close [[/${close.name}]] has no matching [[#${close.name}]]`, {
          hint: 'Every [[/name]] needs an earlier [[#name]] in the same document.'
        })
      }
      if (expected !== close.name) {
        fail(CODES.SECTION_UNBALANCED, `${where}: section [[#${expected}]] is closed by [[/${close.name}]]`, {
          hint: 'Close sections in the order they were opened.'
        })
      }
      plan.push({ type: 'close', name: close.name })
    }
  }

  if (openStack.length) {
    fail(CODES.SECTION_UNBALANCED, `${where}: section [[#${openStack[openStack.length - 1]}]] is never closed`, {
      hint: 'Add [[/' + openStack[openStack.length - 1] + ']] where the repeated part ends.'
    })
  }
  return plan
}

module.exports = { planRows, extractMarkers, placeholderNames, signature }
