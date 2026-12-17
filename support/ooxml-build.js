'use strict'

const { writeZip } = require('./zip-write')

/** Builds .docx and .xlsx packages for the tests, without any Office install. */

function esc (text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

function runXml (run) {
  if (run.br) return '<w:r><w:br/></w:r>'
  const props = []
  if (run.bold) props.push('<w:b/>')
  if (run.italic) props.push('<w:i/>')
  if (run.underline) props.push('<w:u w:val="single"/>')
  if (run.sizePt) props.push(`<w:sz w:val="${run.sizePt * 2}"/>`)
  if (run.color) props.push(`<w:color w:val="${run.color.replace('#', '')}"/>`)
  const rPr = props.length ? `<w:rPr>${props.join('')}</w:rPr>` : ''
  return `<w:r>${rPr}<w:t xml:space="preserve">${esc(run.text)}</w:t></w:r>`
}

function runsXml (runs) {
  return (Array.isArray(runs) ? runs : [{ text: String(runs) }]).map(runXml).join('')
}

function paragraphXml (block) {
  const props = []
  if (block.heading) props.push(`<w:pStyle w:val="Heading${block.heading}"/>`)
  if (block.align) props.push(`<w:jc w:val="${block.align}"/>`)
  if (block.numId !== undefined) {
    props.push(`<w:numPr><w:ilvl w:val="${block.level || 0}"/><w:numId w:val="${block.numId}"/></w:numPr>`)
  }
  const pPr = props.length ? `<w:pPr>${props.join('')}</w:pPr>` : ''
  return `<w:p>${pPr}${runsXml(block.runs !== undefined ? block.runs : block.text || '')}</w:p>`
}

function cellXml (cell) {
  const props = []
  if (cell.colSpan && cell.colSpan > 1) props.push(`<w:gridSpan w:val="${cell.colSpan}"/>`)
  if (cell.vMerge) props.push(`<w:vMerge${cell.vMerge === 'restart' ? ' w:val="restart"' : ''}/>`)
  if (cell.widthTwips) props.push(`<w:tcW w:w="${cell.widthTwips}" w:type="dxa"/>`)
  if (cell.fill) props.push(`<w:shd w:val="clear" w:color="auto" w:fill="${cell.fill.replace('#', '')}"/>`)
  const tcPr = props.length ? `<w:tcPr>${props.join('')}</w:tcPr>` : ''
  const body = (cell.paragraphs || [{ runs: cell.runs !== undefined ? cell.runs : cell.text || '' }]).map(paragraphXml).join('')
  return `<w:tc>${tcPr}${body}</w:tc>`
}

function tableXml (table) {
  const grid = (table.grid || []).map((w) => `<w:gridCol w:w="${w}"/>`).join('')
  const rows = table.rows.map((row) => {
    const trPr = row.header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''
    return `<w:tr>${trPr}${row.cells.map(cellXml).join('')}</w:tr>`
  }).join('')
  return `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${rows}</w:tbl>`
}

function blockXml (block) {
  if (block.table) return tableXml(block.table)
  if (block.list) {
    const numId = block.list.ordered ? 2 : 1
    return block.list.items
      .map((item) => paragraphXml({ numId, level: item.level || 0, runs: item.runs !== undefined ? item.runs : item.text }))
      .join('')
  }
  return paragraphXml(block)
}

function buildDocx (spec) {
  const orientation = spec.orientation === 'landscape'
    ? '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
    : '<w:pgSz w:w="11906" w:h="16838"/>'

  const document = `${DECL}
<w:document ${W_NS}><w:body>
${spec.body.map(blockXml).join('\n')}
<w:sectPr>${orientation}</w:sectPr>
</w:body></w:document>`

  const styles = `${DECL}
<w:styles ${W_NS}>
<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
${[1, 2, 3].map((n) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/></w:style>`).join('')}
</w:styles>`

  const numbering = `${DECL}
<w:numbering ${W_NS}>
<w:abstractNum w:abstractNumId="10"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>
<w:abstractNum w:abstractNumId="20"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>
<w:num w:numId="2"><w:abstractNumId w:val="20"/></w:num>
</w:numbering>`

  const contentTypes = `${DECL}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`

  const rootRels = `${DECL}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`

  const docRels = `${DECL}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
${(spec.links || []).map((l, i) => `<Relationship Id="rLink${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${esc(l)}" TargetMode="External"/>`).join('')}
</Relationships>`

  return writeZip([
    ['[Content_Types].xml', contentTypes],
    ['_rels/.rels', rootRels],
    ['word/document.xml', document],
    ['word/styles.xml', styles],
    ['word/numbering.xml', numbering],
    ['word/_rels/document.xml.rels', docRels]
  ])
}

const EXCEL_EPOCH = Date.UTC(1899, 11, 30)

function dateToSerial (iso) {
  return (Date.parse(iso) - EXCEL_EPOCH) / 86400000
}

function columnName (index) {
  let n = index + 1
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

/**
 * @param {Object} spec
 * @param {Array} spec.sheets [{ name, rows: [[cell]], merges: ['A1:C1'] }]
 *   cell: string | {text} | {number} | {date:'2026-12-17'} | {text, bold:true} | null
 * @param {Array} [spec.definedNames] [{ name, ref }]
 */
function buildXlsx (spec) {
  const shared = []
  const sharedIndex = new Map()
  const internString = (text) => {
    if (sharedIndex.has(text)) return sharedIndex.get(text)
    const index = shared.length
    shared.push(text)
    sharedIndex.set(text, index)
    return index
  }

  const STYLE_GENERAL = 0
  const STYLE_DATE = 1
  const STYLE_BOLD = 2

  const sheetParts = spec.sheets.map((sheet, sheetIndex) => {
    const rowsXml = sheet.rows.map((row, r) => {
      const cells = row.map((raw, c) => {
        if (raw === null || raw === undefined || raw === '') return ''
        const cell = typeof raw === 'object' ? raw : { text: String(raw) }
        const ref = `${columnName(c)}${r + 1}`
        if (cell.date !== undefined) {
          return `<c r="${ref}" s="${STYLE_DATE}"><v>${dateToSerial(cell.date)}</v></c>`
        }
        if (cell.number !== undefined) {
          return `<c r="${ref}" s="${cell.bold ? STYLE_BOLD : STYLE_GENERAL}"><v>${cell.number}</v></c>`
        }
        const idx = internString(String(cell.text))
        return `<c r="${ref}" t="s" s="${cell.bold ? STYLE_BOLD : STYLE_GENERAL}"><v>${idx}</v></c>`
      }).join('')
      return cells ? `<row r="${r + 1}">${cells}</row>` : ''
    }).join('')

    const merges = (sheet.merges || []).length
      ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`
      : ''

    return {
      part: `xl/worksheets/sheet${sheetIndex + 1}.xml`,
      xml: `${DECL}
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rowsXml}</sheetData>${merges}</worksheet>`
    }
  })

  const workbook = `${DECL}
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>${spec.sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>
${(spec.definedNames || []).length ? `<definedNames>${spec.definedNames.map((dn) => `<definedName name="${esc(dn.name)}">${esc(dn.ref)}</definedName>`).join('')}</definedNames>` : ''}
</workbook>`

  const workbookRels = `${DECL}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${spec.sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}
<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rIdStrings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`

  const sharedStrings = `${DECL}
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${shared.length}" uniqueCount="${shared.length}">
${shared.map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('')}
</sst>`

  const styles = `${DECL}
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="11"/></font><font><b/><sz val="11"/></font></fonts>
<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0"/></cellStyleXfs>
<cellXfs count="3">
<xf numFmtId="0" fontId="0" xfId="0"/>
<xf numFmtId="14" fontId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="1" xfId="0" applyFont="1"/>
</cellXfs>
</styleSheet>`

  const contentTypes = `${DECL}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>`

  const rootRels = `${DECL}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`

  return writeZip([
    ['[Content_Types].xml', contentTypes],
    ['_rels/.rels', rootRels],
    ['xl/workbook.xml', workbook],
    ['xl/_rels/workbook.xml.rels', workbookRels],
    ['xl/sharedStrings.xml', sharedStrings],
    ['xl/styles.xml', styles],
    ...sheetParts.map((s) => [s.part, s.xml])
  ])
}

module.exports = { buildDocx, buildXlsx, dateToSerial, columnName }
