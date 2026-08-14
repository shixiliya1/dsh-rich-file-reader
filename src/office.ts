import { strFromU8, unzipSync } from 'fflate'
import type { DocumentFormat } from 'office-oxide'

export type OfficeKind = 'word' | 'spreadsheet' | 'presentation'

const OFFICE_EXTENSIONS: Record<string, OfficeKind> = {
  '.doc': 'word',
  '.docx': 'word',
  '.docm': 'word',
  '.dotx': 'word',
  '.dotm': 'word',
  '.xls': 'spreadsheet',
  '.xlsx': 'spreadsheet',
  '.xlsm': 'spreadsheet',
  '.xltx': 'spreadsheet',
  '.xltm': 'spreadsheet',
  '.ppt': 'presentation',
  '.pptx': 'presentation',
  '.pptm': 'presentation',
  '.potx': 'presentation',
  '.potm': 'presentation',
  '.ppsx': 'presentation',
  '.ppsm': 'presentation',
}

const LEGACY_FORMATS: Partial<Record<string, DocumentFormat>> = {
  '.doc': 'doc',
  '.xls': 'xls',
  '.ppt': 'ppt',
}

const MAX_ENTRY_BYTES = 8 * 1024 * 1024
const MAX_TOTAL_XML_BYTES = 32 * 1024 * 1024

export function extensionOf(filePath: string): string {
  const fileName = filePath.replace(/[?#].*$/, '').split(/[\\/]/).pop() ?? ''
  const dot = fileName.lastIndexOf('.')
  return dot > 0 ? fileName.slice(dot).toLowerCase() : ''
}

export function officeKindForPath(filePath: string): OfficeKind | undefined {
  return OFFICE_EXTENSIONS[extensionOf(filePath)]
}

export async function readOfficeText(filePath: string, data: Uint8Array): Promise<{ kind: OfficeKind; text: string }> {
  const extension = extensionOf(filePath)
  const kind = OFFICE_EXTENSIONS[extension]
  if (kind === undefined) {
    throw new Error('read_rich_file supports DOC/DOCX, XLS/XLSX, and PPT/PPTX Office formats only')
  }

  const legacyFormat = LEGACY_FORMATS[extension]
  if (legacyFormat !== undefined) return readLegacyOfficeText(legacyFormat, kind, data)

  const entries = unzipOffice(data, kind)
  const text = kind === 'word'
    ? readWord(entries)
    : kind === 'spreadsheet'
      ? readSpreadsheet(entries)
      : readPresentation(entries)

  return { kind, text }
}

async function readLegacyOfficeText(
  format: DocumentFormat,
  kind: OfficeKind,
  data: Uint8Array,
): Promise<{ kind: OfficeKind; text: string }> {
  try {
    const { Document } = await import('office-oxide')
    const document = Document.fromBytes(data, format)
    try {
      return { kind, text: tidyText(document.plainText()) }
    } finally {
      document.close()
    }
  } catch (error) {
    throw new Error(`could not open this legacy ${format.toUpperCase()} Office document`, { cause: error })
  }
}

function unzipOffice(data: Uint8Array, kind: OfficeKind): Record<string, Uint8Array> {
  let totalBytes = 0

  try {
    return unzipSync(data, {
      filter(file) {
        if (!isRelevantOfficeEntry(kind, file.name)) return false
        if (file.originalSize > MAX_ENTRY_BYTES) {
          throw new Error(`Office XML entry "${file.name}" exceeds the ${MAX_ENTRY_BYTES} byte limit`)
        }

        totalBytes += file.originalSize
        if (totalBytes > MAX_TOTAL_XML_BYTES) {
          throw new Error(`Office XML exceeds the ${MAX_TOTAL_XML_BYTES} byte limit`)
        }

        return true
      },
    })
  } catch (error) {
    if (error instanceof Error && error.message.startsWith('Office XML')) throw error
    throw new Error('could not open this file as a supported OOXML Office document', { cause: error })
  }
}

function isRelevantOfficeEntry(kind: OfficeKind, entryName: string): boolean {
  if (kind === 'word') return entryName === 'word/document.xml'
  if (kind === 'presentation') return /^ppt\/slides\/slide\d+\.xml$/i.test(entryName)

  return entryName === 'xl/workbook.xml'
    || entryName === 'xl/_rels/workbook.xml.rels'
    || entryName === 'xl/sharedStrings.xml'
    || /^xl\/worksheets\/sheet\d+\.xml$/i.test(entryName)
}

function readWord(entries: Record<string, Uint8Array>): string {
  const document = textEntry(entries, 'word/document.xml')
  if (document === undefined) throw new Error('not a valid Word document: word/document.xml is missing')

  const extracted = stripXml(document
    .replace(/<w:tab\b[^>]*\/>/gi, '\t')
    .replace(/<w:(?:br|cr)\b[^>]*\/>/gi, '\n')
    .replace(/<\/w:tc>/gi, '\t')
    .replace(/<\/w:tr>/gi, '\n')
    .replace(/<\/w:p>/gi, '\n'))

  return tidyText(extracted
    .replace(/\n\t/g, '\t')
    .replace(/\t\n/g, '\n'))
}

function readPresentation(entries: Record<string, Uint8Array>): string {
  const slides = Object.keys(entries)
    .filter((entry) => /^ppt\/slides\/slide\d+\.xml$/i.test(entry))
    .sort(numericFileOrder)

  if (slides.length === 0) throw new Error('not a valid PowerPoint document: no slide XML was found')

  return slides.map((entry) => {
    const slideNumber = /slide(\d+)\.xml$/i.exec(entry)?.[1] ?? '?'
    const paragraphs = tagContents(textEntry(entries, entry) ?? '', 'a:p')
      .map((paragraph) => tidyText(stripXml(paragraph
        .replace(/<a:tab\b[^>]*\/>/gi, '\t')
        .replace(/<a:br\b[^>]*\/>/gi, '\n'))))
      .filter(Boolean)

    const fallback = tagContents(textEntry(entries, entry) ?? '', 'a:t')
      .map((run) => tidyText(stripXml(run)))
      .filter(Boolean)
      .join('')
    const content = paragraphs.length > 0 ? paragraphs.join('\n') : fallback
    return `## Slide ${slideNumber}\n${content || '(No readable text found.)'}`
  }).join('\n\n')
}

function readSpreadsheet(entries: Record<string, Uint8Array>): string {
  const sharedStrings = readSharedStrings(textEntry(entries, 'xl/sharedStrings.xml'))
  const sheets = sheetEntries(entries)

  if (sheets.length === 0) throw new Error('not a valid Excel document: no worksheet XML was found')

  return sheets.map(({ name, entry }) => {
    const rows = readWorksheet(textEntry(entries, entry) ?? '', sharedStrings)
    return `## Sheet: ${name}\n${rows || '(No populated cells found.)'}`
  }).join('\n\n')
}

function readSharedStrings(xml: string | undefined): string[] {
  if (xml === undefined) return []
  return tagContents(xml, 'si').map((item) => tidyCell(stripXml(item)))
}

function sheetEntries(entries: Record<string, Uint8Array>): Array<{ name: string; entry: string }> {
  const workbook = textEntry(entries, 'xl/workbook.xml')
  const relationships = textEntry(entries, 'xl/_rels/workbook.xml.rels')
  const targets = new Map<string, string>()

  for (const relation of selfClosingTags(relationships ?? '', 'Relationship')) {
    const attrs = attributesOf(relation)
    if (attrs.Id !== undefined && attrs.Target !== undefined) {
      const target = attrs.Target.replace(/\\/g, '/').replace(/^\/+/, '')
      targets.set(attrs.Id, target.startsWith('xl/') ? target : `xl/${target.replace(/^\.\//, '')}`)
    }
  }

  const namedSheets = selfClosingTags(workbook ?? '', 'sheet')
    .map((sheet) => {
      const attrs = attributesOf(sheet)
      const entry = attrs['r:id'] === undefined ? undefined : targets.get(attrs['r:id'])
      return entry === undefined || entries[entry] === undefined
        ? undefined
        : { name: attrs.name ?? entry.split('/').pop() ?? 'Sheet', entry }
    })
    .filter((sheet): sheet is { name: string; entry: string } => sheet !== undefined)

  if (namedSheets.length > 0) return namedSheets

  return Object.keys(entries)
    .filter((entry) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(entry))
    .sort(numericFileOrder)
    .map((entry) => ({ name: entry.split('/').pop()?.replace(/\.xml$/i, '') ?? 'Sheet', entry }))
}

function readWorksheet(xml: string, sharedStrings: string[]): string {
  const rows: string[] = []
  const rowPattern = /<row\b[^>]*>([\s\S]*?)<\/row>/gi

  for (const rowMatch of xml.matchAll(rowPattern)) {
    const cells: string[] = []
    const cellPattern = /<c\b([^>]*)>([\s\S]*?)<\/c>|<c\b([^>]*)\/>/gi

    for (const cellMatch of rowMatch[1].matchAll(cellPattern)) {
      const attrs = attributesOf(cellMatch[1] ?? cellMatch[3] ?? '')
      const ref = attrs.r ?? '?'
      const value = cellText(cellMatch[2] ?? '', attrs.t, sharedStrings)
      if (value) cells.push(`${ref}: ${value}`)
    }

    if (cells.length > 0) rows.push(cells.join(' | '))
  }

  return rows.join('\n')
}

function cellText(xml: string, type: string | undefined, sharedStrings: string[]): string {
  const formula = firstTagContent(xml, 'f')
  const rawValue = firstTagContent(xml, 'v')
  const value = type === 's'
    ? sharedStrings[Number.parseInt(stripXml(rawValue ?? ''), 10)] ?? ''
    : type === 'inlineStr'
      ? tidyCell(stripXml(firstTagContent(xml, 'is') ?? ''))
      : tidyCell(stripXml(rawValue ?? ''))

  if (formula === undefined) return value
  const expression = tidyCell(stripXml(formula))
  return value ? `=${expression} (${value})` : `=${expression}`
}

function textEntry(entries: Record<string, Uint8Array>, name: string): string | undefined {
  const data = entries[name]
  return data === undefined ? undefined : strFromU8(data)
}

function tagContents(xml: string, tag: string): string[] {
  const escapedTag = tag.replace(':', '\\:')
  const pattern = new RegExp(`<${escapedTag}\\b[^>]*>([\\s\\S]*?)<\\/${escapedTag}>`, 'gi')
  return [...xml.matchAll(pattern)].map((match) => match[1])
}

function firstTagContent(xml: string, tag: string): string | undefined {
  return tagContents(xml, tag)[0]
}

function selfClosingTags(xml: string, tag: string): string[] {
  const pattern = new RegExp(`<${tag}\\b[^>]*\\/?\\s*>`, 'gi')
  return [...xml.matchAll(pattern)].map((match) => match[0])
}

function attributesOf(tag: string): Record<string, string> {
  const attributes: Record<string, string> = {}
  const pattern = /([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g

  for (const match of tag.matchAll(pattern)) {
    attributes[match[1]] = decodeXml(match[2] ?? match[3] ?? '')
  }

  return attributes
}

function stripXml(value: string): string {
  return decodeXml(value.replace(/<[^>]*>/g, ''))
}

function decodeXml(value: string): string {
  return value.replace(/&(amp|lt|gt|quot|apos|#\d+|#x[\da-f]+);/gi, (entity, code: string) => {
    if (code === 'amp') return '&'
    if (code === 'lt') return '<'
    if (code === 'gt') return '>'
    if (code === 'quot') return '"'
    if (code === 'apos') return "'"

    const radix = code.slice(1, 2).toLowerCase() === 'x' ? 16 : 10
    const digits = radix === 16 ? code.slice(2) : code.slice(1)
    const point = Number.parseInt(digits, radix)
    return Number.isFinite(point) ? String.fromCodePoint(point) : entity
  })
}

function tidyText(value: string): string {
  return value
    .replace(/\r/g, '')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
}

function tidyCell(value: string): string {
  return tidyText(value).replace(/[\t\n ]+/g, ' ')
}

function numericFileOrder(a: string, b: string): number {
  const aNumber = Number.parseInt(/(\d+)\.xml$/i.exec(a)?.[1] ?? '0', 10)
  const bNumber = Number.parseInt(/(\d+)\.xml$/i.exec(b)?.[1] ?? '0', 10)
  return aNumber - bNumber
}
