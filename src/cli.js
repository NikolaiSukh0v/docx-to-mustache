'use strict'

const fs = require('node:fs')
const path = require('node:path')

const { convert, buildReportCode, buildUbRow, ConversionError } = require('./index')
const { fail, CODES } = require('./errors')
const { toVariableName } = require('./naming')
const { STYLES } = require('./placeholders')
const { allPatterns } = require('./patterns')

const pkg = require('../package.json')

const EMIT_MODES = ['template', 'ubreport', 'plain']

const HELP = `docx2mustache ${pkg.version}
Converts .docx and .xlsx documents into Mustache templates for UnityBase reports.

Usage
  docx2mustache <file-or-directory> [options]

Output
  -o, --out <path>          output file or directory (default: next to the input)
      --emit <mode>         ${EMIT_MODES.join(' | ')}            (default: template)
                              template  one <name>.template, UB style
                              ubreport  .template + .js + .ubrow + .sample.json
                              plain     portable mustache, no UB lambdas
      --stdout              print the template instead of writing files
      --force               overwrite files that already exist
      --sample-data [file]  also write the data skeleton as JSON
      --preview [file]      render the template with the sample data and write
                              the resulting HTML, so it can be eyeballed

Placeholders
      --placeholders <list> comma separated: ${Object.keys(STYLES).join(', ')}
                              (default: double-square,mustache)
      --dict <file.json>     caption -> variable name overrides
      --no-auto-sections     only use the [[#name]] markers written in the document
      --auto-section-name <name>   name for auto-detected repeating rows (default: items)

Layout
      --section-style <s>    comment | bare   (default: comment, as UB templates do)
      --orientation <o>     auto | portrait | landscape   (default: auto)
      --sheet <name>        .xlsx only: convert just this sheet
      --no-page-directive   omit the <!--%pageOrientation:…--> line

Checking
      --verify              render the result with mustache and fail on errors
      --ub-modules <dir>    verify with a UB app's own helpers
                              (…/node_modules of a UnityBase application)
      --lang <code>         locale for --verify: uk | ru | en   (default: uk)

Report metadata (--emit ubreport)
      --report-code <code>  report code, also the file base name
      --report-name <name>  human readable report name for the .ubrow

Other
  -r, --recursive           walk sub-directories of an input directory
  -q, --quiet               only report problems
  -h, --help                show this help
  -V, --version             show the version

Placeholder syntax inside the document
  [[name]]            escaped value                 -> {{name}}
  [[&name]]           value that already holds HTML -> {{{name}}}
  [[name|sum]]        formatted number or date      -> {{#$fs}}"name","sum"{{/$fs}}
  [[#rows]] [[/rows]] repeating block               -> <!--{{#rows}}--> … <!--{{/rows}}-->
  [[^rows]] [[/rows]] shown when the block is empty -> <!--{{^rows}}--> … <!--{{/rows}}-->
  [[!note]]           comment, dropped
  Format patterns: ${allPatterns().join(', ')}

Examples
  docx2mustache act.docx --verify
  docx2mustache ./templates --recursive --emit ubreport -o ./models/ACC/public/reports
  docx2mustache budget.xlsx --sheet "Кошторис" --stdout
`

function parseArgs (argv) {
  const options = {
    emit: 'template',
    placeholderStyles: null,
    autoSections: true,
    autoSectionName: 'items',
    sectionStyle: 'comment',
    orientation: 'auto',
    pageDirective: true,
    verify: false,
    preview: false,
    lang: 'uk',
    recursive: false,
    quiet: false,
    force: false,
    stdout: false,
    sampleData: false
  }
  const positional = []

  const needValue = (flag, value) => {
    if (value === undefined) {
      fail(CODES.BAD_OPTION, `option ${flag} needs a value`, { hint: 'Run docx2mustache --help to see the usage.' })
    }
    return value
  }

  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i]
    const next = () => argv[++i]

    switch (arg) {
      case '-h': case '--help': return { help: true }
      case '-V': case '--version': return { version: true }
      case '-o': case '--out': options.out = needValue(arg, next()); break
      case '--emit': options.emit = needValue(arg, next()); break
      case '--stdout': options.stdout = true; break
      case '--force': options.force = true; break
      case '--sample-data':
        if (argv[i + 1] && !argv[i + 1].startsWith('-')) options.sampleDataPath = next()
        options.sampleData = true
        break
      case '--preview':
        if (argv[i + 1] && !argv[i + 1].startsWith('-')) options.previewPath = next()
        options.preview = true
        options.verify = true
        break
      case '--placeholders': options.placeholderStyles = needValue(arg, next()).split(',').map((s) => s.trim()).filter(Boolean); break
      case '--dict': options.dictPath = needValue(arg, next()); break
      case '--no-auto-sections': options.autoSections = false; break
      case '--auto-section-name': options.autoSectionName = needValue(arg, next()); break
      case '--section-style': options.sectionStyle = needValue(arg, next()); break
      case '--orientation': options.orientation = needValue(arg, next()); break
      case '--sheet': options.sheet = needValue(arg, next()); break
      case '--no-page-directive': options.pageDirective = false; break
      case '--verify': options.verify = true; break
      case '--ub-modules': options.ubModules = needValue(arg, next()); options.verify = true; break
      case '--lang': options.lang = needValue(arg, next()); break
      case '--report-code': options.reportCode = needValue(arg, next()); break
      case '--report-name': options.reportName = needValue(arg, next()); break
      case '-r': case '--recursive': options.recursive = true; break
      case '-q': case '--quiet': options.quiet = true; break
      default:
        if (arg.startsWith('-') && arg !== '-') {
          fail(CODES.BAD_OPTION, `unknown option "${arg}"`, { hint: 'Run docx2mustache --help to see the available options.' })
        }
        positional.push(arg)
    }
  }

  if (!EMIT_MODES.includes(options.emit)) {
    fail(CODES.BAD_OPTION, `unknown --emit mode "${options.emit}"`, { hint: `Known modes: ${EMIT_MODES.join(', ')}.` })
  }
  if (options.emit === 'plain') {
    options.sectionStyle = 'bare'
    options.lambdas = false
    options.pageDirective = false
  }
  if (positional.length === 0) {
    fail(CODES.BAD_OPTION, 'no input file or directory given', { hint: 'Usage: docx2mustache <file-or-directory> [options]' })
  }
  if (positional.length > 1) {
    fail(CODES.BAD_OPTION, `expected one input path, got ${positional.length}: ${positional.join(', ')}`, {
      hint: 'Convert a whole folder by passing the folder itself.'
    })
  }
  options.input = positional[0]
  return { options }
}

function reportCodeFor (inputPath, options) {
  if (options.reportCode) return options.reportCode
  const base = path.basename(inputPath, path.extname(inputPath))
  const name = toVariableName(base)
  return name || 'report'
}

function writeFileSafe (target, content, options) {
  if (fs.existsSync(target) && !options.force) {
    fail(CODES.OUTPUT_EXISTS, `${target} already exists`, {
      path: target,
      hint: 'Pass --force to overwrite it, or choose another --out path.'
    })
  }
  fs.mkdirSync(path.dirname(target), { recursive: true })
  fs.writeFileSync(target, content, 'utf8')
  return target
}

function resolveOutputDir (options, inputPath, many) {
  if (!options.out) return path.dirname(inputPath)
  if (!many && /\.(template|mustache|html|txt)$/i.test(options.out)) return path.dirname(options.out)
  return options.out
}

function writePreview (result, options, dir, code, written) {
  if (!options.preview || !result.verification) return
  const target = options.previewPath || path.join(dir, `${code}.preview.html`)
  const html = `<!DOCTYPE html>
<html lang="uk"><head><meta charset="utf-8"><title>${code} preview</title></head>
<body>
${result.verification.html}
</body></html>
`
  written.push(writeFileSafe(target, html, options))
}

function writeResult (result, options, many) {
  const dir = resolveOutputDir(options, result.input, many)
  const code = reportCodeFor(result.input, options)
  const written = []

  const explicitFile = !many && options.out && /\.(template|mustache|html|txt)$/i.test(options.out)

  if (options.emit === 'ubreport') {
    written.push(writeFileSafe(path.join(dir, `${code}.template`), result.template, options))
    written.push(writeFileSafe(path.join(dir, `${code}.js`), buildReportCode({
      reportCode: code,
      source: path.basename(result.input),
      variables: result.variables,
      sections: result.sections,
      sampleData: result.sampleData
    }), options))
    written.push(writeFileSafe(path.join(dir, `${code}.ubrow`), buildUbRow({
      reportCode: code,
      name: options.reportName || path.basename(result.input, path.extname(result.input))
    }), options))
    written.push(writeFileSafe(path.join(dir, `${code}.sample.json`), JSON.stringify(result.sampleData, null, 2) + '\n', options))
    writePreview(result, options, dir, code, written)
    return written
  }

  const extension = options.emit === 'plain' ? '.mustache' : '.template'
  const target = explicitFile ? options.out : path.join(dir, `${code}${extension}`)
  written.push(writeFileSafe(target, result.template, options))

  if (options.sampleData) {
    const samplePath = options.sampleDataPath && !many
      ? options.sampleDataPath
      : path.join(dir, `${code}.sample.json`)
    written.push(writeFileSafe(samplePath, JSON.stringify(result.sampleData, null, 2) + '\n', options))
  }
  writePreview(result, options, dir, code, written)
  return written
}

function describe (result, options, log) {
  log(`${path.basename(result.input)} -> ${result.variables.length} variable(s), ${result.sections.length} section(s)`)
  if (result.sections.length) log(`  sections: ${result.sections.join(', ')}`)
  if (result.variables.length) log(`  variables: ${result.variables.join(', ')}`)
  if (result.verification) {
    if (result.verification.leftovers.length) {
      log(`  warning: ${result.verification.leftovers.length} tag(s) stayed unrendered: ${result.verification.leftovers.slice(0, 5).join(' ')}`)
    } else {
      log('  verified: renders cleanly with mustache ' + require('mustache/package.json').version)
    }
  }
  if (!result.variables.length) {
    log('  note: no placeholders were found — the template is a static copy of the document.')
    log(`  hint: mark the variable parts in the document, e.g. [[organizationName]], or pass --placeholders to match the syntax you already use.`)
  }
}

function printError (error, stderr) {
  if (error instanceof ConversionError) {
    stderr(`error: ${error.message}`)
    stderr(`  code: ${error.code}`)
    if (error.hint) stderr(`  hint: ${error.hint}`)
    return error.code === CODES.BAD_OPTION ? 2 : 1
  }
  stderr(`error: unexpected failure: ${error && error.message ? error.message : error}`)
  if (error && error.stack) stderr(error.stack.split('\n').slice(1, 4).join('\n'))
  stderr('  this is a bug — please report it with the document that triggered it')
  return 70
}

/**
 * @param {string[]} argv process.argv.slice(2)
 * @param {Object} [io] injectable streams, used by the tests
 * @returns {number} process exit code
 */
function run (argv, io = {}) {
  const stdout = io.stdout || ((line) => process.stdout.write(line + '\n'))
  const stderr = io.stderr || ((line) => process.stderr.write(line + '\n'))

  let parsed
  try {
    parsed = parseArgs(argv)
  } catch (error) {
    return printError(error, stderr)
  }

  if (parsed.help) { stdout(HELP.trimEnd()); return 0 }
  if (parsed.version) { stdout(pkg.version); return 0 }

  const options = parsed.options
  const log = options.quiet ? () => {} : stdout

  try {
    const { results, failures } = convert(options.input, options)
    const many = results.length + failures.length > 1

    for (const result of results) {
      if (options.stdout) {
        stdout(result.template.trimEnd())
        continue
      }
      const written = writeResult(result, options, many)
      describe(result, options, log)
      for (const file of written) log(`  wrote ${file}`)
    }

    for (const failure of failures) {
      stderr(`skipped ${failure.input}: ${failure.error.message}`)
      if (failure.error.hint) stderr(`  hint: ${failure.error.hint}`)
    }

    if (failures.length && !results.length) return 1
    return failures.length ? 3 : 0
  } catch (error) {
    return printError(error, stderr)
  }
}

module.exports = { run, HELP, parseArgs, reportCodeFor }
