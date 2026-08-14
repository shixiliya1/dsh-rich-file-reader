import assert from 'node:assert/strict'
import test from 'node:test'
import { strToU8, zipSync } from 'fflate'
import { extractImportedDocument } from '../lib/importer.js'
import { officeKindForPath, readOfficeText } from '../lib/office.js'
import { readPdfText } from '../lib/pdf.js'

function officeZip(entries) {
  return zipSync(Object.fromEntries(Object.entries(entries).map(([name, text]) => [name, strToU8(text)])))
}

function textPdf(text) {
  const stream = `BT\n/F1 18 Tf\n72 720 Td\n(${text.replace(/[\\()]/g, '\\$&')}) Tj\nET\n`
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${Buffer.byteLength(stream)} >>\nstream\n${stream}endstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ]
  let pdf = '%PDF-1.4\n'
  const offsets = [0]

  for (const [index, object] of objects.entries()) {
    offsets.push(Buffer.byteLength(pdf))
    pdf += `${index + 1} 0 obj\n${object}\nendobj\n`
  }

  const xrefOffset = Buffer.byteLength(pdf)
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
  pdf += offsets.slice(1).map((offset) => `${String(offset).padStart(10, '0')} 00000 n \n`).join('')
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`
  return new Uint8Array(Buffer.from(pdf, 'ascii'))
}

test('extracts Word paragraphs and table cells', async () => {
  const data = officeZip({
    'word/document.xml': '<w:document><w:body><w:p><w:r><w:t>Alpha &amp; Beta</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Left</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>',
  })

  const result = await readOfficeText('report.docx', data)
  assert.equal(result.kind, 'word')
  assert.match(result.text, /Alpha & Beta/)
  assert.match(result.text, /Left\tRight/)
})

test('orders PowerPoint slides by slide number', async () => {
  const data = officeZip({
    'ppt/slides/slide10.xml': '<p:sld><a:p><a:r><a:t>Ten</a:t></a:r></a:p></p:sld>',
    'ppt/slides/slide2.xml': '<p:sld><a:p><a:r><a:t>Two</a:t></a:r></a:p></p:sld>',
  })

  const result = await readOfficeText('deck.pptx', data)
  assert.ok(result.text.indexOf('## Slide 2') < result.text.indexOf('## Slide 10'))
})

test('extracts named Excel sheets, shared strings, and formulas', async () => {
  const data = officeZip({
    'xl/workbook.xml': '<workbook><sheets><sheet name="Summary" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/sharedStrings.xml': '<sst><si><t>Revenue</t></si></sst>',
    'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>42</v></c><c r="C1"><f>SUM(B1:B1)</f><v>42</v></c></row></sheetData></worksheet>',
  })

  const result = await readOfficeText('book.xlsx', data)
  assert.equal(result.kind, 'spreadsheet')
  assert.match(result.text, /## Sheet: Summary/)
  assert.match(result.text, /A1: Revenue/)
  assert.match(result.text, /C1: =SUM\(B1:B1\) \(42\)/)
})

test('recognizes supported Office filename extensions', () => {
  assert.equal(officeKindForPath('presentation.PPSM'), 'presentation')
  assert.equal(officeKindForPath('legacy.doc'), 'word')
  assert.equal(officeKindForPath('legacy.xls'), 'spreadsheet')
  assert.equal(officeKindForPath('legacy.ppt'), 'presentation')
})

test('extracts text from a PDF page', async () => {
  const result = await readPdfText(textPdf('PDF source text'))
  assert.equal(result, '## Page 1\nPDF source text')
})

test('imports a selected document without storing it and preserves its metadata', async () => {
  const document = await extractImportedDocument('quarterly-report.pdf', textPdf('Import source text'))
  assert.equal(document.fileName, 'quarterly-report.pdf')
  assert.equal(document.kind, 'pdf')
  assert.equal(document.text, '## Page 1\nImport source text')
  assert.equal(document.truncated, false)
  assert.equal(document.totalCharacters, document.text.length)

  await assert.rejects(
    extractImportedDocument('not-a-document.txt', strToU8('ignored')),
    /only DOC\/DOCX, XLS\/XLSX, PPT\/PPTX, and PDF documents can be imported/,
  )
})
