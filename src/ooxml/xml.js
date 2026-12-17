'use strict'

const { fail, CODES } = require('../errors')

/**
 * A deliberately small XML reader for OOXML parts.
 *
 * OOXML is always well formed, namespace prefixed and entity poor, so a full
 * parser is not needed. Element names keep their prefix (`w:p`), and every
 * lookup helper below matches on the local name so a package written with
 * different prefixes still reads correctly.
 */

const NAMED_ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }

function decodeEntities (text) {
  if (text.indexOf('&') === -1) return text
  return text.replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (whole, body) => {
    if (body[0] === '#') {
      const code = body[1] === 'x' || body[1] === 'X'
        ? parseInt(body.slice(2), 16)
        : parseInt(body.slice(1), 10)
      return Number.isFinite(code) ? String.fromCodePoint(code) : whole
    }
    return Object.prototype.hasOwnProperty.call(NAMED_ENTITIES, body) ? NAMED_ENTITIES[body] : whole
  })
}

function escapeXml (text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

function localName (name) {
  const i = name.indexOf(':')
  return i === -1 ? name : name.slice(i + 1)
}

function makeElement (name) {
  return { type: 'element', name, local: localName(name), attrs: Object.create(null), children: [] }
}

/**
 * Parses an XML document and returns its root element.
 * @param {string} text
 * @param {string} [label] used in error messages
 */
function parseXml (text, label = 'XML') {
  const src = String(text).replace(/^﻿/, '')
  const root = makeElement('#document')
  const stack = [root]
  let i = 0

  const bad = (message, at) => fail(CODES.XML_MALFORMED, `${label}: ${message} at offset ${at}`, {
    hint: 'The document part is not valid XML. Re-save the file from Word/Excel; a hand edited .docx often breaks here.'
  })

  while (i < src.length) {
    const lt = src.indexOf('<', i)
    if (lt === -1) {
      const tail = src.slice(i)
      if (tail.trim()) stack[stack.length - 1].children.push(decodeEntities(tail))
      break
    }
    if (lt > i) {
      const chunk = src.slice(i, lt)
      stack[stack.length - 1].children.push(decodeEntities(chunk))
    }

    if (src.startsWith('<!--', lt)) {
      const end = src.indexOf('-->', lt + 4)
      if (end === -1) bad('unterminated comment', lt)
      i = end + 3
      continue
    }
    if (src.startsWith('<![CDATA[', lt)) {
      const end = src.indexOf(']]>', lt + 9)
      if (end === -1) bad('unterminated CDATA section', lt)
      stack[stack.length - 1].children.push(src.slice(lt + 9, end))
      i = end + 3
      continue
    }
    if (src.startsWith('<?', lt)) {
      const end = src.indexOf('?>', lt + 2)
      if (end === -1) bad('unterminated processing instruction', lt)
      i = end + 2
      continue
    }
    if (src.startsWith('<!', lt)) {
      // DOCTYPE and friends: skip to the matching '>', allowing one level of [].
      let p = lt + 2
      let depth = 0
      while (p < src.length) {
        const ch = src[p]
        if (ch === '[') depth++
        else if (ch === ']') depth--
        else if (ch === '>' && depth <= 0) break
        p++
      }
      if (p >= src.length) bad('unterminated declaration', lt)
      i = p + 1
      continue
    }

    const gt = src.indexOf('>', lt)
    if (gt === -1) bad('unterminated tag', lt)
    let inner = src.slice(lt + 1, gt)

    if (inner[0] === '/') {
      const name = inner.slice(1).trim()
      const open = stack[stack.length - 1]
      if (stack.length < 2) bad(`closing tag </${name}> without a matching open tag`, lt)
      if (open.name !== name) bad(`closing tag </${name}> does not match <${open.name}>`, lt)
      stack.pop()
      i = gt + 1
      continue
    }

    let selfClosing = false
    if (inner.endsWith('/')) {
      selfClosing = true
      inner = inner.slice(0, -1)
    }

    const nameMatch = /^([^\s/>]+)/.exec(inner)
    if (!nameMatch) bad('tag without a name', lt)
    const el = makeElement(nameMatch[1])

    const attrRe = /([^\s=/>]+)\s*=\s*("([^"]*)"|'([^']*)')/g
    attrRe.lastIndex = nameMatch[1].length
    let m
    while ((m = attrRe.exec(inner)) !== null) {
      const value = m[3] !== undefined ? m[3] : m[4]
      el.attrs[m[1]] = decodeEntities(value)
      el.attrs[localName(m[1])] = el.attrs[m[1]]
    }

    stack[stack.length - 1].children.push(el)
    if (!selfClosing) stack.push(el)
    i = gt + 1
  }

  if (stack.length !== 1) {
    fail(CODES.XML_MALFORMED, `${label}: tag <${stack[stack.length - 1].name}> is never closed`)
  }

  const rootElement = root.children.find((c) => typeof c === 'object')
  if (!rootElement) fail(CODES.XML_MALFORMED, `${label}: the part contains no XML element`)
  return rootElement
}

/** Direct element children, optionally filtered by local name. */
function kids (node, name) {
  if (!node || !node.children) return []
  const out = []
  for (const c of node.children) {
    if (typeof c !== 'object') continue
    if (name === undefined || c.local === name) out.push(c)
  }
  return out
}

/** First direct element child with the given local name. */
function kid (node, name) {
  if (!node || !node.children) return null
  for (const c of node.children) {
    if (typeof c === 'object' && c.local === name) return c
  }
  return null
}

/** Every descendant (depth first) with the given local name. */
function descendants (node, name, out = []) {
  for (const c of kids(node)) {
    if (c.local === name) out.push(c)
    descendants(c, name, out)
  }
  return out
}

/** Attribute value by local name (so `w:val` is reachable as `val`). */
function attr (node, name) {
  if (!node) return undefined
  return node.attrs[name]
}

/** Concatenated text of every text node below `node`. */
function textOf (node) {
  if (!node) return ''
  let out = ''
  for (const c of node.children || []) {
    out += typeof c === 'object' ? textOf(c) : c
  }
  return out
}

/**
 * OOXML booleans: absent attribute means true, `0`/`false`/`off` mean false.
 * Used for `<w:b/>`, `<w:i/>` and friends.
 */
function onOff (node) {
  if (!node) return false
  const v = attr(node, 'val')
  if (v === undefined) return true
  return !(v === '0' || v === 'false' || v === 'off')
}

module.exports = { parseXml, kids, kid, descendants, attr, textOf, onOff, escapeXml, decodeEntities, localName }
