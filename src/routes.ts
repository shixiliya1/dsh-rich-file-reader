import type { IncomingMessage, ServerResponse } from 'node:http'
import type { WebRoute } from '@deepseek-ai/dsh-host-webserver'
import {
  extractImportedDocument,
  importedDocumentKindForName,
  MAX_DOCUMENT_BYTES,
} from './importer.js'

/** Same-origin endpoint used only by this plugin's web composer button. */
export const DOCUMENT_IMPORT_API_PATH = '/api/rich-file-reader/import'

class ImportRequestError extends Error {
  constructor(readonly status: number, message: string) {
    super(message)
  }
}

/** Build the one bounded, no-persistence document-import route. */
export function makeDocumentImportRoute(): WebRoute {
  return {
    kind: 'exact',
    path: DOCUMENT_IMPORT_API_PATH,
    handler: async (req, res) => {
      try {
        if (req.method !== 'POST') throw new ImportRequestError(405, 'method-not-allowed')
        const fileName = fileNameForRequest(req)
        if (importedDocumentKindForName(fileName) === undefined) {
          throw new ImportRequestError(415, 'unsupported document type')
        }

        const data = await readBody(req, MAX_DOCUMENT_BYTES)
        const document = await extractImportedDocument(fileName, data)
        json(res, 200, { ok: true, ...document })
      } catch (error) {
        const known = error instanceof ImportRequestError
        const status = known ? error.status : 422
        const message = error instanceof Error ? error.message : String(error)
        json(res, status, { ok: false, error: message })
      }
    },
  }
}

function fileNameForRequest(req: IncomingMessage): string {
  const url = new URL(req.url ?? '/', 'http://127.0.0.1')
  const name = url.searchParams.get('name')
  if (name === null || name.trim() === '') throw new ImportRequestError(400, 'document name is required')
  if (name.length > 255) throw new ImportRequestError(400, 'document name is too long')
  return name
}

async function readBody(req: IncomingMessage, maxBytes: number): Promise<Uint8Array> {
  const contentLength = req.headers['content-length']
  if (typeof contentLength === 'string') {
    const declared = Number.parseInt(contentLength, 10)
    if (Number.isFinite(declared) && declared > maxBytes) {
      throw new ImportRequestError(413, `document exceeds the ${maxBytes} byte import limit`)
    }
  }

  const chunks: Buffer[] = []
  let bytes = 0
  for await (const chunk of req) {
    const buffer = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk)
    bytes += buffer.byteLength
    if (bytes > maxBytes) {
      req.resume()
      throw new ImportRequestError(413, `document exceeds the ${maxBytes} byte import limit`)
    }
    chunks.push(buffer)
  }

  return new Uint8Array(Buffer.concat(chunks))
}

function json(res: ServerResponse, status: number, body: unknown): void {
  res.writeHead(status, {
    'cache-control': 'no-store',
    'content-type': 'application/json; charset=utf-8',
  })
  res.end(JSON.stringify(body))
}
