import { readdir } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { Hand } from './deck-editor-hand.mjs'

const root = fileURLToPath(new URL('../../../', import.meta.url)), folder = 'reference/apache-poi/test-data/slideshow'
export async function publicDecks(served, test, pictures, only = '') {
  const names = (await readdir(`${root}${folder}`)).filter((n) => n.endsWith('.pptx') && !n.startsWith('clusterfuzz') && n.includes(only)).sort(), every = Math.max(1, Math.floor(names.length / 34)), counts = { opened: 0, kept: 0, changed: 0, slides: 0, still: 0, slowest: 0 }
  for (const name of names.filter((_, i) => i % every === 0)) {
    const { page, errors, close } = await served.open(undefined, { sharp: 1 }), hand = new Hand(page, errors)
    page.setDefaultTimeout(5_000)
    try {
      const began = Date.now(), opened = await page.evaluate((file) => globalThis.openFixture(file).then(() => '', (error) => String(error.message ?? error)), `${folder}/${name}`)
      if (opened !== '') { counts.kept++; console.log(`  not opened ${name}: ${opened.replace(/\s+/g, ' ').slice(0, 140)}`); continue }
      await page.waitForTimeout(150); await hand.calm(); counts.slowest = Math.max(counts.slowest, Date.now() - began); counts.opened++
      const slides = await page.evaluate(() => globalThis.host.view().reader.slides.length); counts.slides += slides
      const lookAtAll = async () => { const n = await hand.number(); await page.locator('.ao-slide-keys').focus(); await hand.press('Home'); for (let i = 0; i < Math.min(slides - 1, 8); i++) { await hand.press('PageDown'); await page.waitForTimeout(40) } await hand.press('Home'); for (let i = 1; i < n; i++) await hand.press('PageDown') }
      await lookAtAll(); let did = false
      for (let n = 0; n < Math.min(slides, 5) && !did; n++) { for (let i = 0; i < 4 && !did; i++) { await hand.press('Tab'); const before = await hand.count(); await hand.press('ArrowRight ArrowDown'); did = await hand.count() > before; if (await page.locator('dialog[open]').count() > 0) { await hand.button('Close'); did = false } } if (!did) await hand.press('Escape PageDown') }
      if (did) counts.changed++; else counts.still++
      const not = await hand.same(lookAtAll); if (not !== undefined) { test(false, `${name}: ${not}`); if (pictures !== undefined && hand.differ !== undefined) { const { writeFile } = await import('node:fs/promises'); for (const [i, bytes] of hand.differ.entries()) await writeFile(`${pictures}/file-${name}-${i}.png`, bytes) } }
      if (errors.length > 0) test(false, `${name}: ${errors[0].slice(0, 300)}`)
      if (pictures !== undefined) await page.screenshot({ path: `${pictures}/file-${name}.png` })
    } catch (error) { test(false, `${name}: ${String(error).slice(0, 300)}`) } finally { await close() }
  }
  test(counts.opened >= 30, `${counts.opened} decks with ${counts.slides} slides opened, ${counts.changed} changed, saved and opened again, ${counts.still} without a shape to move, ${counts.kept} not opened, the slowest after ${counts.slowest} ms`)
}
