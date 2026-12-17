'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')

const { run } = require('../src/cli')

const FIXTURES = path.join(__dirname, 'fixtures')
const fixture = (name) => path.join(FIXTURES, name)

function capture (argv) {
  const out = []
  const err = []
  const code = run(argv, { stdout: (line) => out.push(line), stderr: (line) => err.push(line) })
  return { code, out: out.join('\n'), err: err.join('\n') }
}

function tempDir () {
  return fs.mkdtempSync(path.join(os.tmpdir(), 'docx2mustache-'))
}

test('cli: --help explains the placeholder syntax and exits cleanly', () => {
  const { code, out } = capture(['--help'])
  assert.equal(code, 0)
  assert.match(out, /\[\[name\|sum\]\]/)
  assert.match(out, /--verify/)
})

test('cli: --version prints the package version', () => {
  const { code, out } = capture(['--version'])
  assert.equal(code, 0)
  assert.equal(out.trim(), require('../package.json').version)
})

test('cli: --stdout prints the template and writes nothing', () => {
  const { code, out } = capture([fixture('act.docx'), '--stdout'])
  assert.equal(code, 0)
  assert.match(out, /^<!--%pageOrientation:portrait-->/)
  assert.match(out, /<!--\{\{#item\}\}-->/)
})

test('cli: writes a .template next to the input by default', () => {
  const dir = tempDir()
  fs.copyFileSync(fixture('act.docx'), path.join(dir, 'act.docx'))
  const { code, out } = capture([path.join(dir, 'act.docx')])
  assert.equal(code, 0)
  assert.ok(fs.existsSync(path.join(dir, 'act.template')))
  assert.match(out, /14 variable\(s\), 2 section\(s\)/)
})

test('cli: --emit ubreport writes the full UB report triple', () => {
  const dir = tempDir()
  const { code } = capture([fixture('act.docx'), '--emit', 'ubreport', '-o', dir, '--report-code', 'acSampleAct', '--report-name', 'Акт'])
  assert.equal(code, 0)
  for (const name of ['acSampleAct.template', 'acSampleAct.js', 'acSampleAct.ubrow', 'acSampleAct.sample.json']) {
    assert.ok(fs.existsSync(path.join(dir, name)), `${name} was not written`)
  }
  const ubrow = JSON.parse(fs.readFileSync(path.join(dir, 'acSampleAct.ubrow'), 'utf8'))
  assert.deepEqual(ubrow, { name: 'Акт', template: 'acSampleAct.template', code: 'acSampleAct.js' })

  const reportCode = fs.readFileSync(path.join(dir, 'acSampleAct.js'), 'utf8')
  assert.match(reportCode, /exports\.reportCode = \{/)
  assert.match(reportCode, /buildReport: function \(reportParams\)/)
  assert.match(reportCode, /this\.buildXLSX\(data\)/)
})

test('cli: the generated report code is valid JavaScript', () => {
  const dir = tempDir()
  capture([fixture('act.docx'), '--emit', 'ubreport', '-o', dir])
  const file = path.join(dir, 'act.js')
  const exported = require(file)
  assert.equal(typeof exported.reportCode.buildReport, 'function')
  assert.equal(typeof exported.reportCode.prepareData, 'function')
  const data = exported.reportCode.prepareData({})
  assert.ok(Array.isArray(data.item))
})

test('cli: --preview renders the template to HTML', () => {
  const dir = tempDir()
  const { code } = capture([fixture('act.docx'), '-o', dir, '--preview'])
  assert.equal(code, 0)
  const html = fs.readFileSync(path.join(dir, 'act.preview.html'), 'utf8')
  assert.match(html, /<!DOCTYPE html>/)
  assert.match(html.replace(/ /g, ' '), /1 234,56/)
})

test('cli: existing files are kept unless --force is given', () => {
  const dir = tempDir()
  capture([fixture('act.docx'), '-o', dir])
  const first = capture([fixture('act.docx'), '-o', dir])
  assert.equal(first.code, 1)
  assert.match(first.err, /already exists/)
  assert.match(first.err, /--force/)
  const forced = capture([fixture('act.docx'), '-o', dir, '--force'])
  assert.equal(forced.code, 0)
})

test('cli: a directory converts every document and keeps going past a bad one', () => {
  const dir = tempDir()
  fs.copyFileSync(fixture('act.docx'), path.join(dir, 'act.docx'))
  fs.copyFileSync(fixture('budget.xlsx'), path.join(dir, 'budget.xlsx'))
  fs.copyFileSync(fixture('not-a-zip.docx'), path.join(dir, 'broken.docx'))
  const out = tempDir()

  const { code, err } = capture([dir, '-o', out])
  assert.equal(code, 3, 'exit 3 means "finished, but something was skipped"')
  assert.match(err, /skipped .*broken\.docx/)
  assert.ok(fs.existsSync(path.join(out, 'act.template')))
  assert.ok(fs.existsSync(path.join(out, 'budget.template')))
})

test('cli: an empty directory says so', () => {
  const { code, err } = capture([tempDir()])
  assert.equal(code, 1)
  assert.match(err, /no \.docx or \.xlsx files found/)
  assert.match(err, /--recursive/)
})

test('cli: --recursive walks sub-directories', () => {
  const dir = tempDir()
  fs.mkdirSync(path.join(dir, 'nested'))
  fs.copyFileSync(fixture('act.docx'), path.join(dir, 'nested', 'act.docx'))
  const out = tempDir()
  assert.equal(capture([dir, '-o', out]).code, 1, 'without --recursive nothing is found')
  assert.equal(capture([dir, '-o', out, '--recursive']).code, 0)
})

test('cli: Word lock files are ignored', () => {
  const dir = tempDir()
  fs.copyFileSync(fixture('act.docx'), path.join(dir, 'act.docx'))
  fs.writeFileSync(path.join(dir, '~$act.docx'), 'lock')
  const out = tempDir()
  assert.equal(capture([dir, '-o', out]).code, 0)
})

test('cli: a legacy .doc gets a "save as" hint', () => {
  const { code, err } = capture([fixture('legacy.doc')])
  assert.equal(code, 1)
  assert.match(err, /Word 97-2003/)
  assert.match(err, /Save As/)
})

test('cli: unknown options exit with 2 and name the mistake', () => {
  const cases = [['--nope'], [fixture('act.docx'), '--emit', 'weird'], [fixture('act.docx'), '--out']]
  for (const argv of cases) {
    const { code, err } = capture(argv)
    assert.equal(code, 2, `${argv.join(' ')} should be a usage error`)
    assert.match(err, /code: BAD_OPTION/)
  }
})

test('cli: two inputs are refused with advice', () => {
  const { code, err } = capture([fixture('act.docx'), fixture('budget.xlsx')])
  assert.equal(code, 2)
  assert.match(err, /expected one input path/)
})

test('cli: a dictionary renames captions', () => {
  const dir = tempDir()
  const dict = path.join(dir, 'dict.json')
  fs.writeFileSync(dict, JSON.stringify({ signer: 'signedBy' }))
  const { out } = capture([fixture('act.docx'), '--stdout', '--dict', dict])
  assert.match(out, /\{\{signedBy\}\}/)
  assert.doesNotMatch(out, /\{\{signer\}\}/)
})

test('cli: a broken dictionary is reported clearly', () => {
  const dir = tempDir()
  const dict = path.join(dir, 'dict.json')
  fs.writeFileSync(dict, '{ not json')
  const { code, err } = capture([fixture('act.docx'), '--stdout', '--dict', dict])
  assert.equal(code, 1)
  assert.match(err, /not valid JSON/)
})

test('cli: --sheet restricts a workbook to one sheet', () => {
  const { code, out } = capture([fixture('budget.xlsx'), '--stdout', '--sheet', 'Довідка'])
  assert.equal(code, 0)
  assert.match(out, /Виконавець/)
  assert.doesNotMatch(out, /Кошторис/)
})

test('cli: --quiet keeps the summary out of the way', () => {
  const dir = tempDir()
  const { code, out } = capture([fixture('act.docx'), '-o', dir, '--quiet'])
  assert.equal(code, 0)
  assert.equal(out, '')
})

test('cli: a document with no placeholders says what to do about it', () => {
  const dir = tempDir()
  const { buildDocx } = require('../support/ooxml-build')
  const plain = path.join(dir, 'plain.docx')
  fs.writeFileSync(plain, buildDocx({ body: [{ text: 'Просто текст' }] }))
  const { code, out } = capture([plain, '-o', dir])
  assert.equal(code, 0)
  assert.match(out, /no placeholders were found/)
})
