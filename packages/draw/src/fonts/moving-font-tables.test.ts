import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { FontFace, readMetrics } from './font-face.ts'

it('D01 preserves every metric across memory growth between borrowed tables [cap:DRAW-FONT-METRICS]', async () => {
  const hb = await import('harfbuzzjs')
  for (const family of ['LiberationSans', 'Carlito', 'Caladea']) {
    const bytes = await readFile(new URL(`../../fonts/${family}-Regular.ttf`, import.meta.url))
    const original = new FontFace(hb, { family, bold: false, italic: false }, bytes)
    const face = new hb.Face(new hb.Blob(bytes)), memory = new WebAssembly.Memory({ initial: 1 })
    const referenceTable = (name: string): Uint8Array | undefined => {
      const table = face.referenceTable(name)
      if (table === undefined) return undefined
      memory.grow(1)
      const view = new Uint8Array(memory.buffer, 15, table.length)
      view.set(table)
      return view
    }
    const load = () => readMetrics({ upem: face.upem, referenceTable })
    expect(load).not.toThrow()
    expect(load()).toEqual(original.metrics)
  }
})
