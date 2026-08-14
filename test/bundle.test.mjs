import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import test from 'node:test'

test('declares an inserted DSH composition row', async () => {
  const patch = await readFile(new URL('../cordis.patch.yml', import.meta.url), 'utf8')
  assert.match(patch, /^- insert:\r?\n\s+- id: rich-file-reader\r?\n\s+name: dsh-rich-file-reader/m)
})
