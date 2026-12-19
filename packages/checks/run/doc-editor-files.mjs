import { readdirSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { Hand } from './doc-editor-hand.mjs'

const root = fileURLToPath(new URL('../../../', import.meta.url))
const found = (folder) => readdirSync(`${root}${folder}`, { withFileTypes: true, recursive: true }).filter((e) => e.isFile() && e.name.endsWith('.docx')).map((e) => `${e.parentPath.slice(root.length)}/${e.name}`)
export async function publicDocuments(served, test, pictures, only) {
  const all = found('reference').filter((f) => /poi|test-data/i.test(f)).filter((f) => f.includes(only)).toSorted(), step = Math.max(1, Math.floor(all.length / 36)), chosen = only === '' ? all.filter((_, i) => i % step === 0).slice(0, 36) : all
  let typed = 0, opened = 0
  for (const [i, file] of chosen.entries()) {
    const name = file.split('/').at(-1), { page, errors, close } = await served.open(undefined, { sharp: 1 }), hand = new Hand(page)
    page.setDefaultTimeout(4_000)
    try {
      const refused = await page.evaluate((f) => globalThis.openFixture(f).then(() => undefined, (e) => String(e.message ?? e)), file)
      if (refused !== undefined) { console.log(`  not read  ${name}: ${refused.slice(0, 90)}`); continue }
      opened++
      await page.evaluate(() => { globalThis.host.answerAfter(5) }); await page.waitForTimeout(350); await hand.settled()
      const before = await hand.count(); await hand.type('Typed here '); await hand.press('Enter'); await hand.type('and here'); const done = await hand.count() > before
      if (done) typed++
      if (pictures !== undefined) await page.screenshot({ path: `${pictures}/file-${String(i).padStart(2, '0')}.png` })
      const question = await page.locator('dialog p').first().textContent({ timeout: 100 }).catch(() => undefined); if (question !== undefined) await page.keyboard.press('Escape')
      const not = await hand.same()
      test(not === undefined && errors.length === 0 && (done || question !== undefined), `${name}${done ? '' : ` (not typed: ${question})`}${not === undefined ? '' : `: ${not}`}${errors.length === 0 ? '' : `: ${errors[0].slice(0, 160)}`}`)
    } catch (error) { test(false, `${name}: ${String(error).slice(0, 200)}`) } finally { await close() }
  }
  test(typed >= Math.min(30, chosen.length), `${opened} of ${chosen.length} public documents are open, and ${typed} are typed in`)
}
