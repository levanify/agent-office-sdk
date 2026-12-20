import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { FontFace } from './font-face.ts'

it('D01 reads identical metrics when a new font table grows WebAssembly memory [cap:DRAW-FONT-METRICS]', async () => {
  const hb = await import('harfbuzzjs')
  const bytes = await readFile(new URL('../../fonts/LiberationSans-Regular.ttf', import.meta.url))
  const key = { family: 'Liberation Sans', bold: false, italic: false }
  const original = new FontFace(hb, key, bytes)
  class MovingFace extends hb.Face {
    readonly #memory = new WebAssembly.Memory({ initial: 1 })
    override referenceTable(name: string): Uint8Array | undefined {
      const table = super.referenceTable(name)
      if (table === undefined) return undefined
      this.#memory.grow(1)
      const view = new Uint8Array(this.#memory.buffer, 15, table.length)
      view.set(table)
      return view
    }
  }
  const load = () => new FontFace({ ...hb, Face: MovingFace }, key, bytes)
  expect(load).not.toThrow()
  expect(load().metrics).toEqual(original.metrics)
})
