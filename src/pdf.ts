import { createRequire } from 'node:module'
import { dirname, join } from 'node:path'
import { tmpdir } from 'node:os'
import { createCanvas } from '@napi-rs/canvas'
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { PDFPageProxy, PageViewport } from 'pdfjs-dist/types/src/pdf.js'
import { createWorker, type Worker } from 'tesseract.js'

const require = createRequire(import.meta.url)
const standardFontDataUrl = `${join(dirname(require.resolve('pdfjs-dist/package.json')), 'standard_fonts').replace(/\\/g, '/')}/`
const englishLangDataPath = join(dirname(require.resolve('@tesseract.js-data/eng/package.json')), '4.0.0_best_int')
const ocrCachePath = join(tmpdir(), 'dsh-rich-file-reader-tessdata')
const MAX_OCR_PIXELS = 12_000_000
const MAX_OCR_DIMENSION = 4_096

export async function readPdfText(data: Uint8Array, signal?: AbortSignal): Promise<string> {
  return extractPdfText(data, signal, 'empty-pages', 'eng')
}

/**
 * OCR every page in a PDF. This is useful when a scanned PDF has a broken or
 * incomplete text layer. Language names follow Tesseract's traineddata keys,
 * for example `eng`, `chi_sim`, or `eng+chi_sim`.
 */
export async function ocrPdf(data: Uint8Array, language = 'eng', signal?: AbortSignal): Promise<string> {
  return extractPdfText(data, signal, 'all-pages', normalizeOcrLanguage(language))
}

async function extractPdfText(
  data: Uint8Array,
  signal: AbortSignal | undefined,
  ocrMode: 'empty-pages' | 'all-pages',
  language: string,
): Promise<string> {
  const loadingTask = getDocument({
    data: new Uint8Array(data),
    standardFontDataUrl,
  })
  const abort = () => { void loadingTask.destroy() }
  let worker: Worker | undefined
  let usedOcr = false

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
        const nativeText = tidyPdfText(content.items)
        const text = ocrMode === 'all-pages' || nativeText.length === 0
          ? await recognizePdfPage(page, getWorker, signal)
          : nativeText
        if (text.length > 0) pages.push(`## Page ${pageNumber}\n${text}`)
      } finally {
        page.cleanup()
      }
    }

    return pages.join('\n\n')
  } catch (error) {
    if (signal?.aborted) throw new Error('PDF reading was cancelled', { cause: error })
    if (usedOcr) throw new Error('could not recognise this PDF locally with OCR', { cause: error })
    throw new Error('could not open this PDF or extract its text', { cause: error })
  } finally {
    signal?.removeEventListener('abort', abort)
    await worker?.terminate()
    await loadingTask.destroy()
  }

  async function getWorker(): Promise<Worker> {
    if (worker !== undefined) return worker
    if (signal?.aborted) throw new Error('PDF reading was cancelled')
    usedOcr = true
    worker = await createWorker(language, 1, {
      logger: () => undefined,
      cachePath: ocrCachePath,
      ...(language === 'eng' ? { langPath: englishLangDataPath } : {}),
    })
    if (signal?.aborted) {
      await worker.terminate()
      worker = undefined
      throw new Error('PDF reading was cancelled')
    }
    return worker
  }
}

async function recognizePdfPage(
  page: PDFPageProxy,
  getWorker: () => Promise<Worker>,
  signal?: AbortSignal,
): Promise<string> {
  if (signal?.aborted) throw new Error('PDF reading was cancelled')
  const viewport = constrainedViewport(page)
  const canvas = createCanvas(Math.ceil(viewport.width), Math.ceil(viewport.height))
  await page.render({
    canvas: canvas as unknown as HTMLCanvasElement,
    canvasContext: canvas.getContext('2d') as unknown as CanvasRenderingContext2D,
    viewport,
  }).promise
  if (signal?.aborted) throw new Error('PDF reading was cancelled')

  const worker = await getWorker()
  const result = await worker.recognize(canvas.toBuffer('image/png'))
  if (signal?.aborted) throw new Error('PDF reading was cancelled')
  return tidyOcrText(result.data.text)
}

function constrainedViewport(page: PDFPageProxy): PageViewport {
  const base = page.getViewport({ scale: 1 })
  if (!Number.isFinite(base.width) || !Number.isFinite(base.height) || base.width <= 0 || base.height <= 0) {
    throw new Error('PDF page has invalid dimensions')
  }

  const scale = Math.min(
    2,
    Math.sqrt(MAX_OCR_PIXELS / (base.width * base.height)),
    MAX_OCR_DIMENSION / base.width,
    MAX_OCR_DIMENSION / base.height,
  )
  if (!Number.isFinite(scale) || scale < 0.5) {
    throw new Error('PDF page is too large for local OCR')
  }
  return page.getViewport({ scale })
}

function normalizeOcrLanguage(value: string): string {
  const language = value.trim()
  if (!/^[a-z0-9_]+(?:\+[a-z0-9_]+)*$/i.test(language)) {
    throw new Error('language must use Tesseract language keys such as eng, chi_sim, or eng+chi_sim')
  }
  return language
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

function tidyOcrText(text: string): string {
  return text
    .replace(/\r/g, '')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
}
