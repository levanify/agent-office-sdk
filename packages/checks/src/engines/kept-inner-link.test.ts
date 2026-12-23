import { readFile } from 'node:fs/promises'
import { loadFonts, type Pages } from '@office/draw'
import { pagesToPdf } from '@office/server'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

const size = { width: 300, height: 200, notExact: [] } as const
const jump = { kind: 'link', to: '#Notes', frame: { x: 10, y: 20, width: 80, height: 12 } } as const
const sheets = [
  { ...size, title: 'Plan', instructions: [jump] },
  { ...size, title: 'Notes', instructions: [] },
]
const pages: Pages = {
  count: sheets.length,
  page: (index) => sheets[index],
  media: () => undefined,
  places: { headings: () => [], named: (name) => (name === 'Notes' ? { page: 1, x: 0, y: 30 } : undefined) },
}

it('F06 keeps a link to a place inside the document when it becomes a PDF [cap:GATE-528]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  const made = await pagesToPdf(pages, fonts, { title: 'Plan', made: new Date(0) })
  const text = Buffer.from(made.bytes).toString('latin1')
  expect(text.match(/\/S \/GoTo/g) ?? []).toHaveLength(1)
  expect(text).toContain('(Notes)')
})
