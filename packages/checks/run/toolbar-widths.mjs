import { readFile } from 'node:fs/promises'
import { Hand } from './doc-editor-hand.mjs'
import { servePage } from './sheet-editor-page.mjs'

const [asked, pictures, look] = process.argv.slice(2), types = asked === undefined ? ['doc', 'sheet', 'deck'] : asked.split(','), widest = 1_500, narrowest = 360, step = 7, oneRowFrom = 860
const inCell = async (page) => { const hand = new Hand(page), texts = await page.evaluate(() => globalThis.mine()); await hand.settled(); await hand.click(texts.indexOf('Retail') + 1, 1) }
const states = { doc: [['in the text', async () => undefined], ['in a table', inCell]], sheet: [['in a cell', async () => undefined]], deck: [['on a slide', async () => undefined]] }
let problems = 0
const seen = () => {
  const bar = [...document.querySelectorAll('[role="toolbar"]')].find((b) => b.getClientRects().length > 0), edge = bar.getBoundingClientRect()
  const boxes = [...bar.querySelectorAll('button, select')].filter((c) => c.getClientRects().length > 0 && c.closest('[popover]') === null).map((c) => ({ name: c.getAttribute('aria-label') ?? c.textContent.trim(), box: c.getBoundingClientRect() }))
  const cut = boxes.filter(({ box }) => box.left < edge.left || box.right > Math.min(edge.right, innerWidth) || box.top < edge.top || box.bottom > edge.bottom).map(({ name }) => `${name} is cut`)
  const over = boxes.flatMap(({ name, box }, i) => boxes.slice(i + 1).filter((o) => box.left < o.box.right - 1 && o.box.left < box.right - 1 && box.top < o.box.bottom - 1 && o.box.top < box.bottom - 1).map((o) => `${name} lies over ${o.name}`))
  return { found: [...cut, ...over], rows: Math.round(edge.height / 34) }
}
for (const type of types) {
  const served = await servePage(undefined, type)
  try {
    for (const [state, go] of states[type]) {
      const { page, errors, close } = await served.open('small', { width: widest, height: 700, sharp: 1 }), bad = [], rows = []
      if (look !== undefined) await page.addStyleTag({ content: await readFile(look, 'utf8') })
      await go(page)
      for (let width = widest; width >= narrowest; width -= step) {
        await page.setViewportSize({ width, height: 700 })
        await page.evaluate(() => new Promise((done) => { requestAnimationFrame(() => { requestAnimationFrame(done) }) }))
        const now = await page.evaluate(seen), found = [...now.found, ...(now.rows > 1 && width >= oneRowFrom ? [`${now.rows} rows`] : [])]
        if (found.length > 0) bad.push({ width, found })
        if (rows.at(-1)?.rows !== now.rows) rows.push({ width, rows: now.rows })
        if (pictures !== undefined && [1_500, 1_100, 960, 884, 640, 366].some((w) => width <= w && w < width + step)) await page.screenshot({ path: `${pictures}/bar-${type}-${state.split(' ').at(-1)}-${width}.png`, clip: { x: 0, y: 0, width, height: 170 } })
      }
      problems += bad.length + errors.length
      console.log(`${type} ${state}: ${rows.map(({ width, rows: n }) => `${n === 1 ? 'one row' : `${n} rows`} from ${width}`).join(', ')}`)
      console.log(bad.length === 0 ? `  passes   every button is whole from ${widest} to ${narrowest}` : `  PROBLEM  at ${bad.length} widths, ${[bad[0], bad.at(-1)].map((b) => `${b.width}: ${b.found.join(', ')}`).join('; ')}`)
      for (const error of errors) console.log(`  PROBLEM  ${error.slice(0, 200)}`)
      await close()
    }
  } finally { await served.close() }
}
process.exitCode = problems === 0 ? 0 : 1
