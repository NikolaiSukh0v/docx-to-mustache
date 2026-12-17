'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')

const { openPackage } = require('../src/ooxml/zip')
const { parseXml, kid, kids, descendants, attr, textOf, onOff } = require('../src/ooxml/xml')
const { writeZip } = require('../support/zip-write')
const { ConversionError, CODES } = require('../src/errors')

test('zip: reads back every entry it was given', () => {
  const buf = writeZip([
    ['a.txt', 'hello'],
    ['dir/b.xml', '<x>значення</x>'],
    ['big.bin', Buffer.alloc(70000, 7)]
  ])
  const pkg = openPackage(buf, 'test.zip')
  assert.deepEqual(pkg.names(), ['a.txt', 'dir/b.xml', 'big.bin'])
  assert.equal(pkg.readText('a.txt'), 'hello')
  assert.equal(pkg.readText('dir/b.xml'), '<x>значення</x>')
  assert.equal(pkg.read('big.bin').length, 70000)
  assert.equal(pkg.has('missing'), false)
})

test('zip: a missing part names the parts that are present', () => {
  const pkg = openPackage(writeZip([['a.txt', 'x']]), 'test.zip')
  assert.throws(() => pkg.read('word/document.xml'), (error) => {
    assert.ok(error instanceof ConversionError)
    assert.equal(error.code, CODES.PART_MISSING)
    assert.match(error.hint, /a\.txt/)
    return true
  })
})

test('zip: plain text is rejected as not a package', () => {
  assert.throws(() => openPackage(Buffer.from('definitely not a zip'), 'thing.docx'), (error) => {
    assert.equal(error.code, CODES.NOT_A_ZIP)
    return true
  })
})

test('zip: truncation is detected', () => {
  const buf = writeZip([['a.txt', 'hello there']])
  const cut = buf.subarray(0, buf.length - 10)
  assert.throws(() => openPackage(cut, 'cut.docx'), (error) => {
    assert.equal(error.code, CODES.NOT_A_ZIP)
    return true
  })
})

test('zip: a damaged payload fails its checksum instead of returning garbage', () => {
  const buf = writeZip([['a.txt', 'hello hello hello hello']])
  // Flip a byte inside the deflated payload, past the local header and name.
  buf[40] = buf[40] ^ 0xff
  const pkg = openPackage(buf, 'damaged.docx')
  assert.throws(() => pkg.read('a.txt'), (error) => {
    assert.equal(error.code, CODES.ZIP_CORRUPT)
    return true
  })
})

test('xml: elements, attributes, namespaces and text', () => {
  const root = parseXml('<?xml version="1.0"?><w:document xmlns:w="urn:w"><w:body><w:p w:rsid="1"><w:t>Привіт</w:t></w:p></w:body></w:document>')
  assert.equal(root.name, 'w:document')
  assert.equal(root.local, 'document')
  const body = kid(root, 'body')
  assert.ok(body)
  const paragraphs = kids(body, 'p')
  assert.equal(paragraphs.length, 1)
  assert.equal(attr(paragraphs[0], 'rsid'), '1')
  assert.equal(textOf(paragraphs[0]), 'Привіт')
  assert.equal(descendants(root, 't').length, 1)
})

test('xml: entities, CDATA, comments and self-closing tags', () => {
  const root = parseXml('<r><!-- note --><a>&lt;x&gt; &amp; &#1040;&#x42;</a><b/><c><![CDATA[<raw> & stuff]]></c></r>')
  assert.equal(textOf(kid(root, 'a')), '<x> & АB')
  assert.equal(kid(root, 'b').children.length, 0)
  assert.equal(textOf(kid(root, 'c')), '<raw> & stuff')
})

test('xml: on/off attributes follow the OOXML rule', () => {
  const root = parseXml('<rPr xmlns:w="urn:w"><w:b/><w:i w:val="0"/><w:u w:val="single"/></rPr>')
  assert.equal(onOff(kid(root, 'b')), true)
  assert.equal(onOff(kid(root, 'i')), false)
  assert.equal(onOff(kid(root, 'missing')), false)
})

test('xml: mismatched tags are reported, not ignored', () => {
  assert.throws(() => parseXml('<a><b></a></b>', 'broken.xml'), (error) => {
    assert.equal(error.code, CODES.XML_MALFORMED)
    assert.match(error.message, /broken\.xml/)
    return true
  })
  assert.throws(() => parseXml('<a><b>text', 'short.xml'), (error) => {
    assert.equal(error.code, CODES.XML_MALFORMED)
    return true
  })
})
