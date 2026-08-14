import { officeKindForPath, readOfficeText, type OfficeKind } from './office.js'
import { readPdfText } from './pdf.js'

/** Maximum bytes accepted from the web composer and from the file tool. */
export const MAX_DOCUMENT_BYTES = 20 * 1024 * 1024
/** Keep one imported composer message below the reader tool's maximum page. */
export const MAX_IMPORTED_CHARACTERS = 24_000

export type ImportedDocumentKind = OfficeKind | 'pdf'

export interface ImportedDocument {
  fileName: string
  kind: ImportedDocumentKind
  text: string
  totalCharacters: number
  truncated: boolean
}

/** Return a supported document kind from a user-visible filename. */
export function importedDocumentKindForName(fileName: string): ImportedDocumentKind | undefined {
  return extensionOf(fileName) === '.pdf' ? 'pdf' : officeKindForPath(fileName)
}

/**
 * Extract a user-selected document without persisting a copy to disk. The
 * browser route returns this bounded preview directly to the composer.
 */
export async function extractImportedDocument(
  rawFileName: string,
  data: Uint8Array,
  signal?: AbortSignal,
): Promise<ImportedDocument> {
  const fileName = normalizeFileName(rawFileName)
  const kind = importedDocumentKindForName(fileName)
  if (kind === undefined) {
    throw new Error('only DOC/DOCX, XLS/XLSX, PPT/PPTX, and PDF documents can be imported')
  }
  if (data.byteLength > MAX_DOCUMENT_BYTES) {
    throw new Error(`document exceeds the ${MAX_DOCUMENT_BYTES} byte import limit`)
  }

  const text = kind === 'pdf'
    ? await readPdfText(data, signal)
    : (await readOfficeText(fileName, data)).text
  const totalCharacters = text.length
  if (totalCharacters === 0) {
    throw new Error('no readable text was recognised in this document')
  }

  return {
    fileName,
    kind,
    text: text.slice(0, MAX_IMPORTED_CHARACTERS),
    totalCharacters,
    truncated: totalCharacters > MAX_IMPORTED_CHARACTERS,
  }
}

function normalizeFileName(rawFileName: string): string {
  const fileName = rawFileName.split(/[\\/]/).pop()?.replace(/[\0\r\n]/g, '').trim() ?? ''
  if (fileName.length === 0) throw new Error('document name is required')
  if (fileName.length > 255) throw new Error('document name is too long')
  return fileName
}

function extensionOf(fileName: string): string {
  const dot = fileName.lastIndexOf('.')
  return dot > 0 ? fileName.slice(dot).toLowerCase() : ''
}
