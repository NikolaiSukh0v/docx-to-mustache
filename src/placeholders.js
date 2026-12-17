'use strict'

const { fail, CODES } = require('./errors')
const { toVariableName } = require('./naming')
const { isKnownPattern, lambdaFor, allPatterns } = require('./patterns')

/**
 * Placeholder syntaxes recognised inside document text. `double-square` is the
 * default because `{{ }}` typed in Word is usually meant literally, while
 * `[[ ]]` is unambiguous.
 */
const STYLES = {
  'double-square': { open: '[[', close: ']]' },
  mustache: { open: '{{', close: '}}' },
  angle: { open: '<<', close: '>>' },
  dollar: { open: '${', close: '}' },
  // `%` is a single character that occurs in ordinary text, so an unmatched or
  // odd-looking one is treated as literal instead of being reported as a typo.
  percent: { open: '%', close: '%', lenient: true }
}

const DEFAULT_STYLES = ['double-square', 'mustache']

function resolveStyles (names) {
  const list = names && names.length ? names : DEFAULT_STYLES
  return list.map((name) => {
    if (!Object.prototype.hasOwnProperty.call(STYLES, name)) {
      fail(CODES.BAD_OPTION, `unknown placeholder style "${name}"`, {
        hint: `Known styles: ${Object.keys(STYLES).join(', ')}.`
      })
    }
    return { name, ...STYLES[name] }
  })
}

/**
 * Parses what is written between the brackets.
 *
 *   name            -> variable, HTML escaped
 *   name|sum        -> formatted through the UB `$fs`/`$fd`… lambda
 *   &name           -> variable, not escaped (the data already holds HTML)
 *   #name           -> section open
 *   ^name           -> inverted section open
 *   /name           -> section close
 *   !anything       -> comment, dropped from the output
 */
function parseBody (body, options, where) {
  const text = body.trim()
  if (!text) {
    fail(CODES.PLACEHOLDER_UNCLOSED, `empty placeholder in ${where}`, {
      hint: 'Write a name between the brackets, for example [[organizationName]].'
    })
  }

  const marker = text[0]
  const rest = text.slice(1).trim()

  if (marker === '!') return { kind: 'comment' }
  if (marker === '#' || marker === '^' || marker === '/') {
    const name = toVariableName(rest, options.dict)
    if (!name) {
      fail(CODES.PLACEHOLDER_UNCLOSED, `section marker "${text}" in ${where} has no name`, {
        hint: 'Use [[#rows]] … [[/rows]] with a matching name on both sides.'
      })
    }
    const kind = marker === '#' ? 'sectionOpen' : marker === '^' ? 'invertedOpen' : 'sectionClose'
    return { kind, name, caption: rest }
  }

  const unescaped = marker === '&'
  const payload = unescaped ? rest : text

  const bar = payload.indexOf('|')
  let caption = payload
  let pattern = null
  if (bar !== -1) {
    caption = payload.slice(0, bar).trim()
    pattern = payload.slice(bar + 1).trim() || 'sum'
    if (!isKnownPattern(pattern)) {
      fail(CODES.BAD_OPTION, `unknown format pattern "${pattern}" in ${where}`, {
        hint: `Patterns come from @unitybase/cs-shared formatByPattern: ${allPatterns().join(', ')}.`
      })
    }
  }

  const name = toVariableName(caption, options.dict)
  if (!name) {
    fail(CODES.PLACEHOLDER_UNCLOSED, `placeholder "${text}" in ${where} produced an empty variable name`, {
      hint: 'Give the placeholder a caption made of letters, or map it with --dict.'
    })
  }

  if (pattern) return { kind: 'format', name, caption, pattern, lambda: lambdaFor(pattern) }
  return { kind: unescaped ? 'raw' : 'var', name, caption }
}

/**
 * Splits a string into literal text and placeholder tokens.
 *
 * @param {string} text
 * @param {Object} options
 * @param {Array<{open:string,close:string,name:string}>} options.styles
 * @param {Object} [options.dict]
 * @param {string} [where] location used in error messages
 * @returns {Array<{kind:string}>} `{kind:'text', text}` and placeholder tokens
 */
function scan (text, options, where = 'the document') {
  const styles = options.styles
  const out = []
  let literal = ''
  let i = 0

  const flush = () => {
    if (literal) { out.push({ kind: 'text', text: literal }); literal = '' }
  }

  while (i < text.length) {
    let matched = null
    for (const style of styles) {
      if (text.startsWith(style.open, i)) { matched = style; break }
    }
    if (!matched) { literal += text[i]; i++; continue }

    const from = i + matched.open.length
    const end = text.indexOf(matched.close, from)
    if (end === -1) {
      if (matched.lenient) { literal += text[i]; i++; continue }
      fail(CODES.PLACEHOLDER_UNCLOSED, `placeholder opened with "${matched.open}" in ${where} is never closed with "${matched.close}"`, {
        hint: `Text from there on: ${JSON.stringify(text.slice(i, i + 60))}`
      })
    }
    const body = text.slice(from, end)
    // `%` as a delimiter is ambiguous with plain percent signs: require a body
    // that looks like a name, otherwise treat the character as literal text.
    if (matched.name === 'percent' && !/^[\w.$#^/&|Ѐ-ӿ -]+$/.test(body)) {
      literal += text[i]; i++; continue
    }
    flush()
    const token = parseBody(body, options, where)
    token.raw = text.slice(i, end + matched.close.length)
    // Comment tokens are kept in the list so callers can account for the source
    // text they consumed; they render as nothing.
    out.push(token)
    i = end + matched.close.length
  }
  flush()
  return out
}

/** True when the string contains at least one placeholder. */
function hasPlaceholder (text, options) {
  return scan(text, options).some((t) => t.kind !== 'text')
}

/** Variable names referenced by a token list (sections excluded). */
function namesOf (tokens) {
  return tokens.filter((t) => t.kind === 'var' || t.kind === 'raw' || t.kind === 'format').map((t) => t.name)
}

module.exports = { STYLES, DEFAULT_STYLES, resolveStyles, scan, hasPlaceholder, namesOf, parseBody }
