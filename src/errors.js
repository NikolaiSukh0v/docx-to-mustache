'use strict'

/**
 * Every failure this tool reports on purpose is a ConversionError.
 * `code` is stable and machine readable, `message` says what went wrong and
 * `hint` says what to do about it. The CLI prints all three.
 */
class ConversionError extends Error {
  constructor (code, message, options = {}) {
    super(message)
    this.name = 'ConversionError'
    this.code = code
    if (options.hint) this.hint = options.hint
    if (options.path) this.path = options.path
    if (options.cause) this.cause = options.cause
  }
}

function fail (code, message, options) {
  throw new ConversionError(code, message, options)
}

/** Known error codes, kept here so they stay documented and unique. */
const CODES = Object.freeze({
  INPUT_NOT_FOUND: 'INPUT_NOT_FOUND',
  INPUT_UNSUPPORTED: 'INPUT_UNSUPPORTED',
  INPUT_EMPTY_DIR: 'INPUT_EMPTY_DIR',
  OUTPUT_EXISTS: 'OUTPUT_EXISTS',
  BAD_OPTION: 'BAD_OPTION',
  BAD_DICTIONARY: 'BAD_DICTIONARY',
  NOT_A_ZIP: 'NOT_A_ZIP',
  ZIP_CORRUPT: 'ZIP_CORRUPT',
  ZIP_UNSUPPORTED: 'ZIP_UNSUPPORTED',
  ZIP_ENCRYPTED: 'ZIP_ENCRYPTED',
  PART_MISSING: 'PART_MISSING',
  XML_MALFORMED: 'XML_MALFORMED',
  DOCX_EMPTY: 'DOCX_EMPTY',
  XLSX_EMPTY: 'XLSX_EMPTY',
  PLACEHOLDER_UNCLOSED: 'PLACEHOLDER_UNCLOSED',
  SECTION_UNBALANCED: 'SECTION_UNBALANCED',
  TEMPLATE_INVALID: 'TEMPLATE_INVALID',
  RENDER_FAILED: 'RENDER_FAILED'
})

module.exports = { ConversionError, fail, CODES }
