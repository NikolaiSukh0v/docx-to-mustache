'use strict'

const fs = require('node:fs')
const path = require('node:path')

const { fail, CODES, ConversionError } = require('./errors')
const { readDocx } = require('./docx/read')
const { readXlsx } = require('./xlsx/read')
const { emitTemplate, DEFAULTS } = require('./emit/html')
const { buildSampleData } = require('./sample-data')
const { verifyTemplate } = require('./verify')
const { buildReportCode, buildUbRow } = require('./emit/ubreport')
const { resolveStyles } = require('./placeholders')

const EXTENSIONS = { '.docx': 'docx', '.xlsx': 'xlsx', '.xlsm': 'xlsx' }
const LEGACY = {
  '.doc': 'Word 97-2003',
  '.xls': 'Excel 97-2003',
  '.rtf': 'Rich Text',
  '.odt': 'OpenDocument Text',
  '.ods': 'OpenDocument Spreadsheet'
}

/** Normalises user options and resolves the placeholder styles once. */
function prepareOptions (options = {}) {
  const prepared = { ...DEFAULTS, ...options }
  prepared.styles = resolveStyles(options.placeholderStyles)
  if (prepared.sectionStyle !== 'comment' && prepared.sectionStyle !== 'bare') {
    fail(CODES.BAD_OPTION, `unknown section style "${prepared.sectionStyle}"`, {
      hint: 'Use "comment" for UB report templates (<!--{{#rows}}-->) or "bare" for plain mustache.'
    })
  }
  if (!['auto', 'portrait', 'landscape'].includes(prepared.orientation)) {
    fail(CODES.BAD_OPTION, `unknown orientation "${prepared.orientation}"`, {
      hint: 'Use auto, portrait or landscape.'
    })
  }
  if (prepared.dictPath) {
    let text
    try {
      text = fs.readFileSync(prepared.dictPath, 'utf8')
    } catch (cause) {
      fail(CODES.BAD_DICTIONARY, `dictionary file ${prepared.dictPath} could not be read`, { cause })
    }
    try {
      prepared.dict = JSON.parse(text)
    } catch (cause) {
      fail(CODES.BAD_DICTIONARY, `dictionary file ${prepared.dictPath} is not valid JSON`, {
        hint: 'It must be a flat object, e.g. {"Назва організації": "organizationName"}.',
        cause
      })
    }
    if (!prepared.dict || typeof prepared.dict !== 'object' || Array.isArray(prepared.dict)) {
      fail(CODES.BAD_DICTIONARY, `dictionary file ${prepared.dictPath} must contain a JSON object`)
    }
  }
  return prepared
}

function kindOf (filePath) {
  const ext = path.extname(filePath).toLowerCase()
  if (EXTENSIONS[ext]) return EXTENSIONS[ext]
  if (LEGACY[ext]) {
    fail(CODES.INPUT_UNSUPPORTED, `${path.basename(filePath)} is a ${LEGACY[ext]} file, which this converter cannot read`, {
      path: filePath,
      hint: 'Open it in Office and use "Save As" to produce a .docx or .xlsx, then convert that.'
    })
  }
  fail(CODES.INPUT_UNSUPPORTED, `${path.basename(filePath)} has an unsupported extension "${ext || '(none)'}"`, {
    path: filePath,
    hint: 'Supported inputs: .docx, .xlsx, .xlsm.'
  })
}

/**
 * Converts one in-memory document.
 * @param {Buffer} buffer
 * @param {Object} params
 * @param {string} params.label name used in messages
 * @param {'docx'|'xlsx'} params.kind
 * @param {Object} [params.options]
 */
function convertBuffer (buffer, { label, kind, options }) {
  const prepared = prepareOptions(options)
  const model = kind === 'docx'
    ? readDocx(buffer, label)
    : readXlsx(buffer, label, { sheet: prepared.sheet })

  const emitted = emitTemplate(model, prepared)
  const sampleData = buildSampleData(emitted.fields, emitted.sections, { rows: prepared.sampleRows })

  const result = {
    label,
    kind,
    template: emitted.template,
    variables: emitted.variables,
    sections: emitted.sections,
    fields: emitted.fields,
    sampleData
  }

  if (prepared.verify) {
    result.verification = verifyTemplate(emitted.template, sampleData, {
      label,
      lang: prepared.lang,
      ubModules: prepared.ubModules
    })
  }
  return result
}

/**
 * Converts one document from disk.
 * @param {string} filePath
 * @param {Object} [options]
 */
function convertFile (filePath, options = {}) {
  let stat
  try {
    stat = fs.statSync(filePath)
  } catch (cause) {
    fail(CODES.INPUT_NOT_FOUND, `input file ${filePath} does not exist`, { path: filePath, cause })
  }
  if (stat.isDirectory()) {
    fail(CODES.INPUT_UNSUPPORTED, `${filePath} is a directory`, { path: filePath, hint: 'Use convert() to walk a directory.' })
  }
  if (stat.size === 0) {
    fail(CODES.INPUT_UNSUPPORTED, `${filePath} is empty (0 bytes)`, { path: filePath })
  }
  const kind = kindOf(filePath)
  const buffer = fs.readFileSync(filePath)
  return { ...convertBuffer(buffer, { label: path.basename(filePath), kind, options }), input: filePath }
}

/** Lists the documents a path points at: the file itself, or a directory's contents. */
function listInputs (inputPath, { recursive = false } = {}) {
  let stat
  try {
    stat = fs.statSync(inputPath)
  } catch (cause) {
    fail(CODES.INPUT_NOT_FOUND, `input path ${inputPath} does not exist`, { path: inputPath, cause })
  }
  if (!stat.isDirectory()) return [inputPath]

  const found = []
  const walk = (dir) => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name)
      if (entry.isDirectory()) {
        if (recursive) walk(full)
        continue
      }
      if (entry.name.startsWith('~$')) continue // Word/Excel lock files
      if (EXTENSIONS[path.extname(entry.name).toLowerCase()]) found.push(full)
    }
  }
  walk(inputPath)
  found.sort()
  if (!found.length) {
    fail(CODES.INPUT_EMPTY_DIR, `no .docx or .xlsx files found in ${inputPath}`, {
      path: inputPath,
      hint: recursive ? undefined : 'Pass --recursive to look in sub-directories too.'
    })
  }
  return found
}

/**
 * Converts a file or every document in a directory.
 * @returns {{results: Array, failures: Array}}
 */
function convert (inputPath, options = {}) {
  const inputs = listInputs(inputPath, { recursive: options.recursive })
  const results = []
  const failures = []
  for (const file of inputs) {
    try {
      results.push(convertFile(file, options))
    } catch (error) {
      if (!(error instanceof ConversionError) || inputs.length === 1) throw error
      failures.push({ input: file, error })
    }
  }
  return { results, failures }
}

module.exports = {
  convert,
  convertFile,
  convertBuffer,
  listInputs,
  buildReportCode,
  buildUbRow,
  buildSampleData,
  verifyTemplate,
  readDocx,
  readXlsx,
  emitTemplate,
  ConversionError,
  CODES,
  EXTENSIONS
}
