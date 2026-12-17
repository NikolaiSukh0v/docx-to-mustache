'use strict'

const { isDatePattern } = require('./patterns')

/**
 * Builds the data skeleton a produced template expects, so `--verify` has
 * something to render and so the report author can see the shape they need to
 * return from `buildReport`.
 */

const SAMPLE_DATE = new Date(Date.UTC(2026, 11, 17, 10, 30, 0))

function sampleValue (field) {
  if (field.kind === 'raw') return '<b>sample</b>'
  if (field.kind === 'format') {
    return isDatePattern(field.pattern) ? new Date(SAMPLE_DATE) : 1234.56
  }
  const name = field.path.split('.').pop()
  if (/(date|dt)$/i.test(name)) return new Date(SAMPLE_DATE)
  if (/(sum|amount|total|qty|count|span|size|num)$/i.test(name)) return 1
  return name
}

/**
 * @param {Array} fields `fields` from emitTemplate
 * @param {string[]} sections dotted section paths from emitTemplate
 * @param {Object} [options]
 * @param {number} [options.rows=2] how many items to put in each section
 */
function buildSampleData (fields, sections, options = {}) {
  const rows = Math.max(1, options.rows || 2)
  const sectionSet = new Set(sections)
  const root = {}

  /** Returns the container a field at `path` should be written into. */
  const containerFor = (segments) => {
    let node = root
    let walked = []
    for (let i = 0; i < segments.length - 1; i++) {
      walked.push(segments[i])
      const dotted = walked.join('.')
      const isSection = sectionSet.has(dotted)
      if (isSection) {
        if (!Array.isArray(node[segments[i]])) {
          node[segments[i]] = Array.from({ length: rows }, () => ({}))
        }
        // Only the first item is filled in detail; the rest mirror it later.
        node = node[segments[i]][0]
      } else {
        if (typeof node[segments[i]] !== 'object' || node[segments[i]] === null || Array.isArray(node[segments[i]])) {
          node[segments[i]] = {}
        }
        node = node[segments[i]]
      }
    }
    return node
  }

  for (const field of fields) {
    const segments = field.path.split('.')
    const container = containerFor(segments)
    container[segments[segments.length - 1]] = sampleValue(field)
  }

  // Give every section item the same keys, so a repeated row renders `rows` times.
  const fillSections = (node) => {
    for (const key of Object.keys(node)) {
      const value = node[key]
      if (Array.isArray(value)) {
        const first = value[0] || {}
        fillSections(first)
        for (let i = 1; i < value.length; i++) {
          value[i] = JSON.parse(JSON.stringify(first, (k, v) => v))
          for (const k of Object.keys(first)) {
            if (first[k] instanceof Date) value[i][k] = new Date(first[k])
          }
        }
      } else if (value && typeof value === 'object' && !(value instanceof Date)) {
        fillSections(value)
      }
    }
  }
  fillSections(root)

  // A section with no fields of its own still needs to be truthy.
  for (const section of sectionSet) {
    const segments = section.split('.')
    let node = root
    for (let i = 0; i < segments.length; i++) {
      const key = segments[i]
      if (node[key] === undefined) {
        node[key] = i === segments.length - 1 ? Array.from({ length: rows }, () => ({})) : {}
      }
      node = Array.isArray(node[key]) ? node[key][0] : node[key]
    }
  }

  return root
}

module.exports = { buildSampleData, SAMPLE_DATE }
