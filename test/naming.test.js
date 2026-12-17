'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')

const { toVariableName, transliterate, commonPrefix } = require('../src/naming')
const { scan, resolveStyles, namesOf } = require('../src/placeholders')
const { CODES } = require('../src/errors')

const options = (extra = {}) => ({ styles: resolveStyles(extra.placeholderStyles), dict: extra.dict })

test('naming: identifiers are kept as they are', () => {
  assert.equal(toVariableName('organizationName'), 'organizationName')
  assert.equal(toVariableName('contract.number'), 'contract.number')
  assert.equal(toVariableName('  docDate  '), 'docDate')
})

test('naming: captions become camelCase', () => {
  assert.equal(toVariableName('Document number'), 'documentNumber')
  assert.equal(toVariableName('total, sum'), 'totalSum')
  assert.equal(toVariableName('2 рядок'), '_2Riadok')
})

test('naming: Cyrillic is transliterated segment by segment', () => {
  assert.equal(transliterate('Київ'), 'Kyiv')
  assert.equal(toVariableName('Назва організації'), 'nazvaOrhanizatsii')
  assert.equal(toVariableName('Організація.Назва'), 'orhanizatsiia.nazva')
})

test('naming: the dictionary wins, case-insensitively', () => {
  const dict = { 'Назва організації': 'organizationName' }
  assert.equal(toVariableName('Назва організації', dict), 'organizationName')
  assert.equal(toVariableName('назва організації', dict), 'organizationName')
  assert.equal(toVariableName('Інше', dict), 'inshe')
})

test('naming: common dotted prefix', () => {
  assert.equal(commonPrefix(['item.name', 'item.qty', 'item.sum']), 'item')
  assert.equal(commonPrefix(['a.b.c', 'a.b.d']), 'a.b')
  assert.equal(commonPrefix(['item.name', 'total']), '')
  assert.equal(commonPrefix(['name', 'qty']), '')
  assert.equal(commonPrefix([]), '')
})

test('placeholders: the four tag kinds', () => {
  const tokens = scan('a [[name]] b [[&html]] c [[sum|sum]] d', options())
  const kinds = tokens.filter((t) => t.kind !== 'text').map((t) => t.kind)
  assert.deepEqual(kinds, ['var', 'raw', 'format'])
  const format = tokens.find((t) => t.kind === 'format')
  assert.equal(format.pattern, 'sum')
  assert.equal(format.lambda, '$fs')
  assert.deepEqual(namesOf(tokens), ['name', 'html', 'sum'])
})

test('placeholders: dates pick the matching UB lambda', () => {
  assert.equal(scan('[[d|date]]', options())[0].lambda, '$fd')
  assert.equal(scan('[[d|time]]', options())[0].lambda, '$ft')
  assert.equal(scan('[[d|dateTime]]', options())[0].lambda, '$fdt')
  assert.equal(scan('[[d|decimal4]]', options())[0].lambda, '$fs')
})

test('placeholders: section markers and comments', () => {
  const tokens = scan('[[#rows]][[^rows]][[/rows]][[!ignored]]', options())
  assert.deepEqual(tokens.map((t) => t.kind), ['sectionOpen', 'invertedOpen', 'sectionClose', 'comment'])
})

test('placeholders: a comment still accounts for the text it consumed', () => {
  // The raw length matters: the emitter walks the source by offset.
  const tokens = scan('[[!note]]tail', options())
  assert.equal(tokens[0].raw, '[[!note]]')
  assert.equal(tokens[1].text, 'tail')
})

test('placeholders: other syntaxes on request', () => {
  const angle = scan('<<name>>', options({ placeholderStyles: ['angle'] }))
  assert.equal(angle[0].name, 'name')
  const dollar = scan('${name}', options({ placeholderStyles: ['dollar'] }))
  assert.equal(dollar[0].name, 'name')
  // Percent only matches something that looks like a name, so "50% + 50%" is text.
  const percent = scan('50% + 50%', options({ placeholderStyles: ['percent'] }))
  assert.equal(percent.every((t) => t.kind === 'text'), true)
})

test('placeholders: curly braces are literal unless asked for', () => {
  const tokens = scan('{{notATag}}', options())
  assert.equal(tokens.some((t) => t.kind === 'var'), true, 'mustache style is on by default')
  const onlySquare = scan('{{notATag}}', options({ placeholderStyles: ['double-square'] }))
  assert.equal(onlySquare.every((t) => t.kind === 'text'), true)
})

test('placeholders: unclosed and empty tags are reported', () => {
  assert.throws(() => scan('text [[name', options(), 'act.docx'), (error) => {
    assert.equal(error.code, CODES.PLACEHOLDER_UNCLOSED)
    assert.match(error.message, /act\.docx/)
    return true
  })
  assert.throws(() => scan('[[]]', options()), (error) => {
    assert.equal(error.code, CODES.PLACEHOLDER_UNCLOSED)
    return true
  })
})

test('placeholders: an unknown format pattern lists the known ones', () => {
  assert.throws(() => scan('[[x|nope]]', options()), (error) => {
    assert.equal(error.code, CODES.BAD_OPTION)
    assert.match(error.hint, /sum/)
    return true
  })
})
