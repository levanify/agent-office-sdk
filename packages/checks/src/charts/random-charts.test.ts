import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { describe, expect, it } from 'vitest'
import { prove } from './chart-proofs.ts'

describe('random charts', () => {
  it('H14 draws 250 random charts where their axes say, with a label for each mark, and cuts off what does not fit', async () => {
    const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))), proofs = Array.from({ length: 250 }, (_, i) => prove(i + 1, fonts))
    for (const { seed, wrong, said } of proofs) expect(wrong, `chart ${seed}: ${said}`).toEqual([])
    expect(proofs.filter((p) => p.measured).length).toBeGreaterThan(80)
  }, 240_000)
})
