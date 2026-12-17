'use strict'

const { inflateRawSync } = require('node:zlib')
const crc32 = require('../util/crc32')
const { fail, CODES } = require('../errors')

const SIG_EOCD = 0x06054b50
const SIG_EOCD64 = 0x06064b50
const SIG_EOCD64_LOCATOR = 0x07064b50
const SIG_CENTRAL = 0x02014b50
const SIG_LOCAL = 0x04034b50

const MAX_COMMENT = 0xffff
const U32_MAX = 0xffffffff
const U16_MAX = 0xffff

function locateEocd (buf) {
  const lowest = Math.max(0, buf.length - (MAX_COMMENT + 22))
  for (let i = buf.length - 22; i >= lowest; i--) {
    if (buf.readUInt32LE(i) === SIG_EOCD) return i
  }
  return -1
}

/** Reads the ZIP64 extra field (id 0x0001) of a central directory entry. */
function readZip64Extra (extra, entry) {
  let p = 0
  while (p + 4 <= extra.length) {
    const id = extra.readUInt16LE(p)
    const size = extra.readUInt16LE(p + 2)
    const body = extra.subarray(p + 4, p + 4 + size)
    if (id === 0x0001) {
      let q = 0
      if (entry.size === U32_MAX && q + 8 <= body.length) { entry.size = Number(body.readBigUInt64LE(q)); q += 8 }
      if (entry.compressedSize === U32_MAX && q + 8 <= body.length) { entry.compressedSize = Number(body.readBigUInt64LE(q)); q += 8 }
      if (entry.offset === U32_MAX && q + 8 <= body.length) { entry.offset = Number(body.readBigUInt64LE(q)); q += 8 }
      return
    }
    p += 4 + size
  }
}

function readCentralDirectory (buf, label) {
  const eocd = locateEocd(buf)
  if (eocd < 0) {
    fail(CODES.NOT_A_ZIP, `${label} is not a ZIP container (no end-of-central-directory record found)`, {
      hint: 'A .docx/.xlsx file is a ZIP archive. The file is probably truncated, or it is an old binary .doc/.xls saved under the wrong extension — re-save it from Word/Excel as .docx/.xlsx.'
    })
  }

  let count = buf.readUInt16LE(eocd + 10)
  let cdSize = buf.readUInt32LE(eocd + 12)
  let cdOffset = buf.readUInt32LE(eocd + 16)

  if (count === U16_MAX || cdSize === U32_MAX || cdOffset === U32_MAX) {
    const locator = eocd - 20
    if (locator < 0 || buf.readUInt32LE(locator) !== SIG_EOCD64_LOCATOR) {
      fail(CODES.ZIP_CORRUPT, `${label} claims to be a ZIP64 archive but its ZIP64 locator is missing`)
    }
    const eocd64 = Number(buf.readBigUInt64LE(locator + 8))
    if (eocd64 < 0 || eocd64 + 56 > buf.length || buf.readUInt32LE(eocd64) !== SIG_EOCD64) {
      fail(CODES.ZIP_CORRUPT, `${label} has a damaged ZIP64 end-of-central-directory record`)
    }
    count = Number(buf.readBigUInt64LE(eocd64 + 32))
    cdSize = Number(buf.readBigUInt64LE(eocd64 + 40))
    cdOffset = Number(buf.readBigUInt64LE(eocd64 + 48))
  }

  if (cdOffset + cdSize > buf.length) {
    fail(CODES.ZIP_CORRUPT, `${label} is truncated: its central directory points past the end of the file`, {
      hint: 'Download or copy the file again — it did not arrive in one piece.'
    })
  }

  const entries = new Map()
  let p = cdOffset
  for (let i = 0; i < count; i++) {
    if (p + 46 > buf.length || buf.readUInt32LE(p) !== SIG_CENTRAL) {
      fail(CODES.ZIP_CORRUPT, `${label} has a damaged central directory (entry ${i + 1} of ${count})`)
    }
    const flags = buf.readUInt16LE(p + 8)
    const entry = {
      name: '',
      method: buf.readUInt16LE(p + 10),
      flags,
      crc: buf.readUInt32LE(p + 16),
      compressedSize: buf.readUInt32LE(p + 20),
      size: buf.readUInt32LE(p + 24),
      offset: buf.readUInt32LE(p + 42)
    }
    const nameLen = buf.readUInt16LE(p + 28)
    const extraLen = buf.readUInt16LE(p + 30)
    const commentLen = buf.readUInt16LE(p + 32)
    const nameBytes = buf.subarray(p + 46, p + 46 + nameLen)
    // bit 11 of the general purpose flags marks UTF-8 names; OOXML writers set it,
    // and every part name inside an OOXML package is ASCII anyway.
    entry.name = nameBytes.toString('utf8')
    if (extraLen) readZip64Extra(buf.subarray(p + 46 + nameLen, p + 46 + nameLen + extraLen), entry)
    entries.set(entry.name, entry)
    p += 46 + nameLen + extraLen + commentLen
  }
  return entries
}

function inflateEntry (buf, entry, label) {
  if (entry.flags & 0x0001) {
    fail(CODES.ZIP_ENCRYPTED, `${label} is password protected, so its contents cannot be read`, {
      hint: 'Open it in Word/Excel and save a copy without a password.'
    })
  }
  const local = entry.offset
  if (local + 30 > buf.length || buf.readUInt32LE(local) !== SIG_LOCAL) {
    fail(CODES.ZIP_CORRUPT, `${label}: entry "${entry.name}" has a damaged local header`)
  }
  const nameLen = buf.readUInt16LE(local + 26)
  const extraLen = buf.readUInt16LE(local + 28)
  const start = local + 30 + nameLen + extraLen
  const end = start + entry.compressedSize
  if (end > buf.length) {
    fail(CODES.ZIP_CORRUPT, `${label}: entry "${entry.name}" runs past the end of the file`)
  }
  const raw = buf.subarray(start, end)

  let data
  if (entry.method === 0) {
    data = Buffer.from(raw)
  } else if (entry.method === 8) {
    try {
      data = inflateRawSync(raw)
    } catch (cause) {
      fail(CODES.ZIP_CORRUPT, `${label}: entry "${entry.name}" could not be decompressed`, { cause })
    }
  } else {
    fail(CODES.ZIP_UNSUPPORTED, `${label}: entry "${entry.name}" uses unsupported compression method ${entry.method}`, {
      hint: 'Only "stored" and "deflate" are supported, which is all Word and Excel ever write. Re-save the file from Office.'
    })
  }

  if (entry.crc !== 0 && crc32(data) !== entry.crc) {
    fail(CODES.ZIP_CORRUPT, `${label}: entry "${entry.name}" failed its checksum, the file is damaged`)
  }
  return data
}

/**
 * Opens an OOXML package held in memory.
 * @param {Buffer} buf raw bytes of the .docx/.xlsx file
 * @param {string} label human readable name used in error messages
 */
function openPackage (buf, label) {
  if (!Buffer.isBuffer(buf) || buf.length < 22) {
    fail(CODES.NOT_A_ZIP, `${label} is too small to be a .docx/.xlsx file (${buf ? buf.length : 0} bytes)`, {
      hint: 'The file is empty or was not copied completely.'
    })
  }
  const entries = readCentralDirectory(buf, label)
  const cache = new Map()

  return {
    label,
    names: () => [...entries.keys()],
    has: (name) => entries.has(name),
    /** @returns {Buffer} */
    read (name) {
      if (cache.has(name)) return cache.get(name)
      const entry = entries.get(name)
      if (!entry) {
        fail(CODES.PART_MISSING, `${label} does not contain the part "${name}"`, {
          hint: `Parts present: ${[...entries.keys()].slice(0, 12).join(', ')}${entries.size > 12 ? ', …' : ''}`
        })
      }
      const data = inflateEntry(buf, entry, label)
      cache.set(name, data)
      return data
    },
    /** @returns {string} */
    readText (name) {
      return this.read(name).toString('utf8').replace(/^﻿/, '')
    }
  }
}

module.exports = { openPackage }
