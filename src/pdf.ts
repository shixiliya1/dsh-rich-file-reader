import { createRequire } from 'node:module'
import { dirname, join } from 'node:path'
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'

const require = createRequire(import.meta.url)
const standardFontDataUrl = `${join(dirname(require.resolve('pdfjs-dist/package.json')), 'standard_fonts').replace(/\\/g, '/')}/`

export async function readPdfText(data: Uint8Array, signal?: AbortSignal): Promise<string> {
  const loadingTask = getDocument({
    data: new Uint8Array(data),
    standardFontDataUrl,
  })
  const abort = () => { void loadingTask.destroy() }

  if (signal?.aborted) abort()
  signal?.addEventListener('abort', abort, { once: true })

  try {
    const document = await loadingTask.promise
    const pages: string[] = []

    for (let pageNumber = 1; pageNumber <= document.numPages; pageNumber += 1) {
      if (signal?.aborted) throw new Error('PDF reading was cancelled')

      const page = await document.getPage(pageNumber)
      try {
        const content = await page.getTextContent()
        const text = tidyPdfText(content.items)
        pages.push(`## Page ${pageNumber}\n${text || '(No readable text found.)'}`)
      } finally {
        page.cleanup()
      }
    }

    return pages.join('\n\n')
  } catch (error) {
    if (signal?.aborted) throw new Error('PDF reading was cancelled', { cause: error })
    throw new Error('could not open this PDF or extract its text', { cause: error })
  } finally {
    signal?.removeEventListener('abort', abort)
    await loadingTask.destroy()
  }
}

function tidyPdfText(items: unknown[]): string {
  let text = ''

  for (const item of items) {
    if (typeof item !== 'object' || item === null || !('str' in item) || typeof item.str !== 'string') continue
    text += item.str
    if ('hasEOL' in item && item.hasEOL === true) text += '\n'
  }

  return text
    .replace(/\r/g, '')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
}
