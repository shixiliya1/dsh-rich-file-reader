import type { Context } from '@deepseek-ai/cordis'
import { AttachmentError, AttachmentId } from '@deepseek-ai/dsh-attachment'
import type { FsInfo, FsTarget } from '@deepseek-ai/dsh-fs'
import { createUserMessage } from '@deepseek-ai/dsh-llm'
import { defineTool, type ToolRunContext } from '@deepseek-ai/dsh-tools'
import type {} from '@deepseek-ai/dsh-host-webserver'
import { extensionOf, officeKindForPath, readOfficeText, type OfficeKind } from './office.js'
import { ocrPdf, readPdfText } from './pdf.js'
import { makeDocumentImportRoute } from './routes.js'

export const name = 'rich-file-reader'
export const inject = ['tools', 'fs']

const MAX_INPUT_BYTES = 20 * 1024 * 1024
const DEFAULT_OUTPUT_CHARS = 12_000
const MAX_OUTPUT_CHARS = 24_000

const IMAGE_TYPES = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.gif': 'image/gif',
} as const

type ImageMediaType = typeof IMAGE_TYPES[keyof typeof IMAGE_TYPES]
type RichKind = OfficeKind | 'pdf' | 'image'

interface ImageValue {
  attachmentId: string
  mediaType: ImageMediaType
  bytes: number
  width: number
  height: number
  name?: string
}

interface RichFileValue {
  path: string
  kind: RichKind
  text: string
  offset: number
  totalCharacters: number
  truncated: boolean
  image?: ImageValue
}

export function apply(ctx: Context): void {
  ctx.tools.register(defineTool({
    name: 'read_rich_file',
    description: 'Read one local image, Office file, or PDF. Images are sent to image-capable models; DOC/DOCX, XLS/XLSX, PPT/PPTX, and text-based PDF files are extracted locally as text. Use a precise file_path, not a directory.',
    parameters: {
      file_path: {
        type: 'string',
        required: true,
        description: 'Path to one local PNG/JPEG/WebP/GIF image, DOC/DOCX/XLS/XLSX/PPT/PPTX Office file, or PDF.',
      },
      offset: {
        type: 'integer',
        description: '1-based character offset for document text. Ignored for images.',
      },
      limit: {
        type: 'integer',
        description: `Maximum document characters to return, up to ${MAX_OUTPUT_CHARS}. Ignored for images.`,
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          path: { type: 'string', required: true },
          kind: {
            type: 'string',
            required: true,
            enum: ['image', 'word', 'spreadsheet', 'presentation', 'pdf'],
          },
          text: { type: 'string', required: true },
          offset: { type: 'integer', required: true },
          totalCharacters: { type: 'integer', required: true },
          truncated: { type: 'boolean', required: true },
          image: {
            type: 'object',
            additionalProperties: false,
            properties: {
              attachmentId: { type: 'string', required: true },
              mediaType: {
                type: 'string',
                required: true,
                enum: ['image/png', 'image/jpeg', 'image/webp', 'image/gif'],
              },
              bytes: { type: 'integer', required: true },
              width: { type: 'integer', required: true },
              height: { type: 'integer', required: true },
              name: { type: 'string' },
            },
          },
        },
      },
      render: (_args, value) => value.kind === 'image' && value.image !== undefined
        ? imageContent(value.path, value.image)
        : [{ type: 'text', text: formatDocumentOutput(value) }],
    },
    isConcurrencySafe: () => true,
    async execute(args, exec) {
      const filePath = args.file_path.trim()
      if (!filePath) throw new Error('file_path must be a non-empty string')

      const mediaType = imageMediaTypeForPath(filePath)
      if (mediaType !== undefined) return readImage(ctx, exec, filePath, mediaType)

      const kind = documentKindForPath(filePath)
      if (kind === undefined) {
        throw new Error('read_rich_file accepts PNG/JPEG/WebP/GIF images, DOC/DOCX/XLS/XLSX/PPT/PPTX Office files, and PDF files')
      }

      const offset = parseOffset(args.offset)
      const limit = parseLimit(args.limit)
      const { target, info } = await resolveRegularFile(ctx, exec, filePath)
      const data = await ctx.fs.readBytes(target, exec.signal, MAX_INPUT_BYTES)
      const document = kind === 'pdf'
        ? { kind, text: await readPdfText(data, exec.signal) }
        : await readOfficeText(target.displayPath, data)
      const page = pageText(document.text, offset, limit)

      ctx.emit('fs/observed', target, { kind: 'present', version: info.version }, exec)
      return {
        path: target.displayPath,
        kind: document.kind,
        ...page,
      }
    },
    presentCall(args) {
      return {
        card: 'generic',
        title: `Read rich file ${args.file_path}`,
        kind: 'read',
        locations: [{ path: args.file_path }],
      }
    },
  }))

  ctx.tools.register(defineTool({
    name: 'ocr_pdf',
    description: 'Recognise text from every page of one local PDF with local Tesseract OCR. Use for scanned or image-only PDFs, or when a PDF text layer is incomplete. No document bytes are uploaded by this tool.',
    parameters: {
      file_path: {
        type: 'string',
        required: true,
        description: 'Path to one local PDF file.',
      },
      language: {
        type: 'string',
        description: 'Tesseract language key, such as eng (default), chi_sim, or eng+chi_sim.',
      },
      offset: {
        type: 'integer',
        description: '1-based character offset for recognised document text.',
      },
      limit: {
        type: 'integer',
        description: `Maximum recognised characters to return, up to ${MAX_OUTPUT_CHARS}.`,
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          path: { type: 'string', required: true },
          kind: { type: 'string', required: true, enum: ['pdf'] },
          text: { type: 'string', required: true },
          offset: { type: 'integer', required: true },
          totalCharacters: { type: 'integer', required: true },
          truncated: { type: 'boolean', required: true },
        },
      },
      render: (_args, value) => [{ type: 'text', text: formatDocumentOutput(value) }],
    },
    isConcurrencySafe: () => true,
    async execute(args, exec) {
      const filePath = args.file_path.trim()
      if (!filePath) throw new Error('file_path must be a non-empty string')
      if (extensionOf(filePath) !== '.pdf') throw new Error('ocr_pdf accepts PDF files only')

      const offset = parseOffset(args.offset)
      const limit = parseLimit(args.limit)
      const { target, info } = await resolveRegularFile(ctx, exec, filePath)
      const data = await ctx.fs.readBytes(target, exec.signal, MAX_INPUT_BYTES)
      const text = await ocrPdf(data, args.language ?? 'eng', exec.signal)
      const page = pageText(text, offset, limit)

      ctx.emit('fs/observed', target, { kind: 'present', version: info.version }, exec)
      return { path: target.displayPath, kind: 'pdf' as const, ...page }
    },
    presentCall(args) {
      return {
        card: 'generic',
        title: `OCR PDF ${args.file_path}`,
        kind: 'read',
        locations: [{ path: args.file_path }],
      }
    },
  }))

  // The read tool remains available to headless profiles. Only the web
  // profile has webServer, where this optional child scope owns the importer.
  ctx.inject(['webServer'], (scope) => {
    scope.effect(
      () => scope.webServer.register(makeDocumentImportRoute()),
      'dsh-rich-file-reader: document import route',
    )
  })
}

async function readImage(
  ctx: Context,
  exec: ToolRunContext,
  filePath: string,
  mediaType: ImageMediaType,
): Promise<RichFileValue> {
  const attachments = ctx.get('attachments')
  if (attachments === undefined) {
    throw new Error(`cannot read "${filePath}" as an image: no attachment service is mounted`)
  }
  if (!attachments.imageLimits.mediaTypes.includes(mediaType)) {
    throw new Error(`cannot read "${filePath}": ${mediaType} images are not accepted by this deployment`)
  }

  await assertImageCapableRoute(ctx, exec, filePath)
  const { target, info } = await resolveRegularFile(ctx, exec, filePath)
  const byteCap = Math.min(attachments.imageLimits.maxImageBytes, attachments.imageLimits.maxMessageImageBytes)
  const data = await ctx.fs.readBytes(target, exec.signal, byteCap)

  let image
  try {
    image = await attachments.saveImage({
      data,
      mediaType,
      name: fileNameOf(target.displayPath),
    })
  } catch (error) {
    if (!(error instanceof AttachmentError) || error.code !== 'IMAGE_TYPE_MISMATCH') throw error
    throw new Error(`cannot read "${target.displayPath}": the ${extensionOf(target.displayPath)} extension declares ${mediaType}, but the bytes use a different image format`, { cause: error })
  }

  ctx.emit('fs/observed', target, { kind: 'present', version: info.version }, exec)
  const value: RichFileValue = {
    path: target.displayPath,
    kind: 'image',
    text: '',
    offset: 1,
    totalCharacters: 0,
    truncated: false,
    image: {
      attachmentId: image.attachmentId,
      mediaType,
      bytes: image.bytes,
      width: image.width,
      height: image.height,
      ...(image.name === undefined ? {} : { name: image.name }),
    },
  }

  if (exec.parent !== undefined && value.image !== undefined) {
    exec.deferContext(createUserMessage({
      content: imageContent(value.path, value.image),
      source: { kind: 'plugin', plugin: name },
    }))
  }

  return value
}

async function assertImageCapableRoute(ctx: Context, exec: ToolRunContext, filePath: string): Promise<void> {
  const routed = exec.agent?.session.requestHeader()?.config
  const provider = routed?.provider ?? exec.agent?.options.provider
  const model = routed?.model ?? exec.agent?.options.model
  const llm = ctx.get('llm')

  if (provider === undefined || model === undefined || llm === undefined) {
    throw new Error(`cannot read "${filePath}" as an image: the current model route could not be resolved`)
  }

  const details = await llm.resolveModelInfo(provider, model, exec.signal)
  if (details.inputModalities === undefined || !details.inputModalities.includes('image')) {
    throw new Error(`cannot read "${filePath}" as an image: model "${model}" does not declare image input; switch to an image-capable model to read images`)
  }
}

async function resolveRegularFile(
  ctx: Context,
  exec: ToolRunContext,
  filePath: string,
): Promise<{ target: FsTarget; info: FsInfo }> {
  const cwd = exec.agent?.session.header.cwd
  const target = await ctx.fs.resolve(filePath, {
    ...(cwd === undefined ? {} : { cwd }),
    signal: exec.signal,
  })
  const info = await ctx.fs.stat(target, exec.signal)

  if (info === undefined) throw new Error(`cannot read "${target.displayPath}": not found`)
  if (info.type !== 'file') throw new Error(`cannot read "${target.displayPath}": not a regular file`)
  return { target, info }
}

function imageMediaTypeForPath(filePath: string): ImageMediaType | undefined {
  return IMAGE_TYPES[extensionOf(filePath) as keyof typeof IMAGE_TYPES]
}

function parseOffset(value: number | undefined): number {
  const offset = value ?? 1
  if (!Number.isSafeInteger(offset) || offset < 1) throw new Error('offset must be a positive integer')
  return offset
}

function parseLimit(value: number | undefined): number {
  const limit = value ?? DEFAULT_OUTPUT_CHARS
  if (!Number.isSafeInteger(limit) || limit < 1) throw new Error('limit must be a positive integer')
  if (limit > MAX_OUTPUT_CHARS) throw new Error(`limit must be less than or equal to ${MAX_OUTPUT_CHARS}`)
  return limit
}

function pageText(fullText: string, offset: number, limit: number) {
  if (fullText.length === 0) {
    return { text: '', offset: 1, totalCharacters: 0, truncated: false }
  }

  if (offset > fullText.length) {
    throw new Error(`offset ${offset} is out of range for this document (${fullText.length} characters)`)
  }

  const start = offset - 1
  const end = Math.min(start + limit, fullText.length)
  return {
    text: fullText.slice(start, end),
    offset,
    totalCharacters: fullText.length,
    truncated: end < fullText.length,
  }
}

function documentKindForPath(filePath: string): OfficeKind | 'pdf' | undefined {
  return extensionOf(filePath) === '.pdf' ? 'pdf' : officeKindForPath(filePath)
}

function formatDocumentOutput(value: RichFileValue): string {
  const kind = value.kind === 'word'
    ? 'Word document'
    : value.kind === 'spreadsheet'
      ? 'Excel workbook'
      : value.kind === 'presentation'
        ? 'PowerPoint presentation'
        : 'PDF document'
  const footer = value.truncated
      ? `(Output capped. Showing characters ${value.offset}-${value.offset + value.text.length - 1} of ${value.totalCharacters}. Use offset=${value.offset + value.text.length} to continue.)`
      : value.totalCharacters === 0
        ? ''
        : `(End of document - ${value.totalCharacters} characters)`

  return `<path>${value.path}</path>\n<type>${kind}</type>\n<content>\n${value.text}${footer.length === 0 ? '' : `\n\n${footer}`}\n</content>`
}

function imageContent(path: string, image: ImageValue) {
  return [
    {
      type: 'text' as const,
      text: `<path>${path}</path>\n<type>image</type>\n<content>\n${image.mediaType} image, ${image.width}x${image.height} px, ${image.bytes} bytes\n</content>`,
    },
    {
      type: 'image' as const,
      attachment: {
        attachmentId: AttachmentId(image.attachmentId),
        mediaType: image.mediaType,
        bytes: image.bytes,
        width: image.width,
        height: image.height,
        ...(image.name === undefined ? {} : { name: image.name }),
      },
    },
  ]
}

function fileNameOf(filePath: string): string {
  return filePath.split(/[\\/]/).pop() || 'image'
}
