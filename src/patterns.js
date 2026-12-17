'use strict'

/**
 * The format pattern codes understood by @unitybase/cs-shared `formatByPattern`,
 * which is what the `$f`/`$fs`/`$fd`… mustache lambdas delegate to in UB reports.
 * Mirrored here so the converter can validate `[[amount|sum]]` at build time and
 * so `--verify` can render the produced template without UB installed.
 */

const DATE_PATTERNS = {
  date: { month: '2-digit', day: '2-digit', year: 'numeric' },
  dateFull: { month: '2-digit', day: '2-digit', year: '2-digit' },
  dateShort: { month: '2-digit', year: '2-digit' },
  dateFullLong: { month: 'long', day: '2-digit', year: 'numeric' },
  dateMYY: { month: '2-digit', year: 'numeric' },
  dateMYLong: { month: 'long', year: 'numeric' },
  time: { hour: '2-digit', minute: '2-digit' },
  timeFull: { hour: '2-digit', minute: '2-digit', second: '2-digit' },
  dateTime: { month: '2-digit', day: 'numeric', year: 'numeric', hour: '2-digit', minute: '2-digit' },
  dateTimeFull: { month: '2-digit', day: 'numeric', year: 'numeric', hour: '2-digit', minute: '2-digit', second: '2-digit' }
}

const NUMBER_PATTERNS = {
  sum: { style: 'decimal', useGrouping: true, maximumFractionDigits: 2, minimumFractionDigits: 2 },
  sumDelim: { style: 'decimal', useGrouping: true, maximumFractionDigits: 2, minimumFractionDigits: 2 },
  numberGroup: { style: 'decimal', useGrouping: true, maximumFractionDigits: 0 },
  number: { style: 'decimal', useGrouping: false, maximumFractionDigits: 0 },
  decimal1: { style: 'decimal', useGrouping: true, maximumFractionDigits: 1, minimumFractionDigits: 1 },
  decimal2: { style: 'decimal', useGrouping: true, maximumFractionDigits: 2, minimumFractionDigits: 2 },
  decimal3: { style: 'decimal', useGrouping: true, maximumFractionDigits: 3, minimumFractionDigits: 3 },
  decimal4: { style: 'decimal', useGrouping: true, maximumFractionDigits: 4, minimumFractionDigits: 4 },
  decimal5: { style: 'decimal', useGrouping: true, maximumFractionDigits: 5, minimumFractionDigits: 5 },
  decimal6: { style: 'decimal', useGrouping: true, maximumFractionDigits: 6, minimumFractionDigits: 6 }
}

/** Which UB lambda renders a given pattern. */
function lambdaFor (pattern) {
  if (Object.prototype.hasOwnProperty.call(NUMBER_PATTERNS, pattern)) return '$fs'
  if (Object.prototype.hasOwnProperty.call(DATE_PATTERNS, pattern)) {
    if (pattern.startsWith('time')) return '$ft'
    if (pattern.startsWith('dateTime')) return '$fdt'
    return '$fd'
  }
  return null
}

function isKnownPattern (pattern) {
  return Object.prototype.hasOwnProperty.call(NUMBER_PATTERNS, pattern) ||
    Object.prototype.hasOwnProperty.call(DATE_PATTERNS, pattern)
}

function allPatterns () {
  return [...Object.keys(NUMBER_PATTERNS), ...Object.keys(DATE_PATTERNS)]
}

function isDatePattern (pattern) {
  return Object.prototype.hasOwnProperty.call(DATE_PATTERNS, pattern)
}

module.exports = { DATE_PATTERNS, NUMBER_PATTERNS, lambdaFor, isKnownPattern, allPatterns, isDatePattern }
