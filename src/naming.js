'use strict'

/**
 * Turning human placeholder captions into the identifiers the UB reports use.
 *
 * UB report templates name everything in camelCase with no prefixes
 * (`organizationName`, `docDate`, `colSpan`), so that is what we produce.
 */

const CYRILLIC = {
  // Ukrainian and Russian, lower case; upper case is derived.
  а: 'a', б: 'b', в: 'v', г: 'h', ґ: 'g', д: 'd', е: 'e', ё: 'e', є: 'ie',
  ж: 'zh', з: 'z', и: 'y', і: 'i', ї: 'i', й: 'i', к: 'k', л: 'l', м: 'm',
  н: 'n', о: 'o', п: 'p', р: 'r', с: 's', т: 't', у: 'u', ф: 'f', х: 'kh',
  ц: 'ts', ч: 'ch', ш: 'sh', щ: 'shch', ъ: '', ы: 'y', ь: '', э: 'e',
  ю: 'iu', я: 'ia'
}

function transliterate (text) {
  let out = ''
  for (const ch of String(text)) {
    const lower = ch.toLowerCase()
    if (Object.prototype.hasOwnProperty.call(CYRILLIC, lower)) {
      const mapped = CYRILLIC[lower]
      out += ch === lower ? mapped : mapped.charAt(0).toUpperCase() + mapped.slice(1)
    } else {
      out += ch
    }
  }
  return out
}

const IDENTIFIER = /^[A-Za-z_$][A-Za-z0-9_$]*$/

function isPlainIdentifier (name) {
  return IDENTIFIER.test(name)
}

/** `items.row.name` -> true when every segment is already a usable identifier. */
function isDottedIdentifier (name) {
  return name.split('.').every((part) => isPlainIdentifier(part))
}

function camelCase (words) {
  return words
    .map((w, i) => (i === 0 ? w.toLowerCase() : w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()))
    .join('')
}

/**
 * Converts one placeholder caption into a mustache variable name.
 * Dotted paths are converted segment by segment, so `Організація.Назва`
 * becomes `orhanizatsiia.nazva` and keeps its nesting.
 *
 * @param {string} raw caption as written in the document
 * @param {Object} [dict] explicit caption -> name overrides
 */
function toVariableName (raw, dict) {
  const caption = String(raw).trim()
  if (!caption) return ''
  if (dict) {
    if (Object.prototype.hasOwnProperty.call(dict, caption)) return dict[caption]
    const lowered = caption.toLowerCase()
    for (const key of Object.keys(dict)) {
      if (key.toLowerCase() === lowered) return dict[key]
    }
  }
  if (isDottedIdentifier(caption)) return caption

  return caption
    .split('.')
    .map((segment) => {
      const words = transliterate(segment)
        .replace(/['`’]/g, '')
        .split(/[^A-Za-z0-9]+/)
        .filter(Boolean)
      if (!words.length) return ''
      let name = camelCase(words)
      if (/^[0-9]/.test(name)) name = '_' + name
      return name
    })
    .filter(Boolean)
    .join('.')
}

/** Longest common dotted prefix of a list of names, or '' when there is none. */
function commonPrefix (names) {
  const paths = names.filter((n) => n.includes('.')).map((n) => n.split('.'))
  if (paths.length !== names.length || !paths.length) return ''
  const first = paths[0]
  let depth = 0
  while (depth < first.length - 1) {
    const segment = first[depth]
    if (!paths.every((p) => p.length > depth + 1 && p[depth] === segment)) break
    depth++
  }
  return depth ? first.slice(0, depth).join('.') : ''
}

module.exports = { transliterate, toVariableName, isPlainIdentifier, isDottedIdentifier, commonPrefix }
