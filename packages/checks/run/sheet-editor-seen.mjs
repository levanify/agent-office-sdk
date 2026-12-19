import { changedLetters, hiddenLetters, watchDrawing } from './sheet-editor-letters.mjs'
import { servePage } from './sheet-editor-page.mjs'
import { picturesWhile } from './shown-by-chrome.mjs'

const only = process.argv[2]
let problems = 0
const test = (ok, text) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const served = await servePage(), size = { width: 1000, height: 620, sharp: 1 }
const goTo = async (page, address) => { const box = page.getByLabel('Go to a cell or a name'); await box.fill(address); await box.press('Enter'); await page.waitForTimeout(250) }
const open = async (what, go, { watched = false, ...how } = size) => {
  const { page, errors, close } = await served.open(watched ? undefined : what, how)
  try {
    page.setDefaultTimeout(6_000)
    if (watched) { await page.evaluate(watchDrawing); await page.evaluate((name) => globalThis.openFixture(name), what); await page.waitForTimeout(500) }
    await page.evaluate(() => { globalThis.host.answerAfter(5) })
    await go(page)
    if (errors.length > 0) test(false, `the page reported ${errors[0]}`)
  } finally { await close() }
}
const planned = (page) => page.evaluate(async () => {
  const pause = (ms) => new Promise((go) => setTimeout(go, ms))
  for (let calm = 0; calm < 8;) { await pause(60); calm = globalThis.drawing.planned() === 0 ? calm + 1 : 0 }
  return globalThis.drawing.drawn
})

const lettersOutside = async (page) => {
  const clean = await page.context().newPage(), look = async (what, selector, cover) => {
    const right = await changedLetters(page, clean, selector)
    test(right.letters > 0 && right.wrong.length === 0, right.wrong.length === 0 ? `K28 ${what}: each of ${right.letters} letters has the shape it has on an empty page` : `K28 ${what}: ${right.wrong.slice(0, 3).join(', ')}`)
    await page.evaluate(([where, digit]) => {
      const within = document.querySelector(where), walk = document.createTreeWalker(within, NodeFilter.SHOW_TEXT), range = document.createRange()
      for (let node = walk.nextNode(); node !== null; node = walk.nextNode()) { const at = node.data.indexOf(digit); if (at >= 0) { range.setStart(node, at); range.setEnd(node, at + 1); break } }
      const { x, y, width, height } = range.getBoundingClientRect(), over = Object.assign(document.createElement('div'), { id: 'over' }), paper = getComputedStyle(within).backgroundColor
      over.style.cssText = `position:fixed;left:${x}px;top:${y}px;width:${width}px;height:${height}px;background:${/, 0\)$/.test(paper) ? '#fff' : paper}`
      within.append(over)
    }, [selector, cover])
    const { wrong } = await changedLetters(page, clean, selector)
    test(wrong.length === 1 && wrong[0].startsWith(`"${cover}"`), `K28 ${what}: a "${cover}" that is painted over is named: ${wrong.join(', ') || 'nobody noticed'}`)
    await page.evaluate(() => { document.getElementById('over').remove() })
  }
  await goTo(page, 'E7'); await look('the formula bar', '.ao-formula', '6')
  await goTo(page, 'D6'); const here = await page.evaluate(() => globalThis.host.lastHere); await goTo(page, 'A1')
  await page.evaluate(([who, at]) => { globalThis.host.others([{ ...who, place: at }], [[at, who]]) }, [{ id: 'u_ben', name: 'Ben', colour: '#c2410c', connection: 'ben' }, here])
  await goTo(page, 'D6'); await page.keyboard.insertText('73914'); await page.locator('dialog').waitFor(); await page.waitForTimeout(400); await look('a question with an amount', 'dialog', '9')
}

const inFrames = async (page) => {
  const work = async () => {
    await page.evaluate(() => { globalThis.drawing.letters.clear(); globalThis.drawing.keeps = true })
    const pictures = await picturesWhile(page, async () => {
      for (const key of '4207') { await page.keyboard.type(key); await page.waitForTimeout(40) }
      await page.keyboard.press('Enter'); await page.waitForTimeout(80)
      for (let i = 0; i < 4; i++) { await page.keyboard.press('ArrowDown'); await page.waitForTimeout(40) }
      await page.mouse.move(500, 400)
      for (let i = 0; i < 10; i++) { await page.mouse.wheel(0, i < 5 ? 47 : -47); await page.waitForTimeout(40) }
    })
    await page.evaluate(() => { globalThis.drawing.keeps = false })
    return hiddenLetters(page, pictures)
  }
  const kept = () => page.evaluate(async () => { const { drawing } = globalThis; drawing.letters.clear(); drawing.keeps = true; document.querySelector('.ao-grid-scroll').dispatchEvent(new Event('scroll')); await new Promise((go) => setTimeout(go, 200)); drawing.keeps = false; return JSON.stringify([...drawing.letters.values()].at(-1)) })
  await goTo(page, 'D6')
  const ours = await work(), drawn = await kept()
  test(ours.pictures >= 10 && ours.letters > 0 && ours.hidden.length === 0, `K29 seen: ${ours.pictures} pictures that Chrome showed during typing and scrolling hold every letter that was drawn${ours.hidden.length === 0 ? '' : `, except in ${JSON.stringify(ours.hidden.slice(0, 3))}`}`)
  await page.evaluate(() => { globalThis.openAgain() }); await page.waitForTimeout(500); await goTo(page, 'D11'); await page.mouse.move(500, 400)
  const anew = await kept(), same = drawn === anew && drawn.length > 1_000
  test(same, 'K29 drawn: the letters after typing and scrolling are those of the same file opened anew')
  await page.evaluate(() => { globalThis.drawing.after = (on) => { on.save(); on.setLineDash([]); on.globalAlpha = 1; on.fillStyle = '#ffffff'; on.fillRect(330, 60, 80, 60); on.restore() } })
  const over = await work(), still = await kept()
  test(over.hidden.length > 0 && still.length > 1_000, `K29 a cell that is drawn and painted over in the same picture: drawn is right, and ${over.hidden.length} of ${over.pictures} pictures lack letters`)
}

const counted = async (page) => {
  await goTo(page, 'C3')
  const during = async (go) => { const before = await planned(page); await go(); return await planned(page) - before }
  const first = await during(() => page.keyboard.type('5')), second = await during(() => page.keyboard.type('6'))
  test(first <= 2 && second === 1, `K32 the second letter in a cell draws one picture, counted until nothing more is planned (${first}, then ${second})`)
  const twice = await during(async () => {
    await page.evaluate(() => { let once = false; globalThis.drawing.after = () => { if (once) return; once = true; requestAnimationFrame(() => { requestAnimationFrame(() => { document.querySelector('.ao-grid-scroll').dispatchEvent(new Event('scroll')) }) }) } })
    await page.keyboard.type('7')
  })
  test(twice === second + 1, `K32 a letter that draws once more a frame later counts as ${twice}`)
  await page.keyboard.press('Escape')
}

const which = async (page) => {
  const cells = ['B2', 'D4', 'F6', 'C2']
  for (const [i, cell] of cells.entries()) { await goTo(page, cell); await page.keyboard.type(String(111 * (i + 1))); await page.keyboard.press('Enter') }
  const moves = async (from, to) => {
    await goTo(page, from); await planned(page)
    return page.evaluate(async ([a, b]) => {
      const canvas = document.querySelector('.ao-grid-picture'), take = () => canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height), cellOf = (name) => [name.charCodeAt(0) - 64, Number(name.slice(1))], written = new Set(), pause = (ms) => new Promise((go) => setTimeout(go, ms))
      const watch = new MutationObserver((list) => { for (const { target } of list) { const its = (target.nodeType === 1 ? target : target.parentElement).closest('[role=gridcell]'), [, row, column] = /-r(\d+)c(\d+)$/.exec(its?.id ?? '-r0c0'); written.add(column === '0' ? 'the table' : `${String.fromCharCode(64 + Number(column))}${row}`) } })
      watch.observe(document.querySelector('[role=grid]'), { subtree: true, childList: true, attributes: true, characterData: true })
      const before = take()
      document.querySelector('textarea.ao-sheet-field').dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', code: 'ArrowRight', bubbles: true, cancelable: true }))
      await pause(500); watch.disconnect()
      const after = take(), drawn = new Set(), may = [a, b].map(cellOf), near = (x, y) => may.some(([c, r]) => x >= 34 + (c - 1) * 64 - 4 && x <= 34 + c * 64 + 5 && y >= 22 + (r - 1) * 20 - 4 && y <= 22 + r * 20 + 5), head = (x, y) => y < 22 && may.some(([c]) => x >= 33 + (c - 1) * 64 && x <= 35 + c * 64)
      for (let i = 0; i < after.data.length; i += 4) if (after.data[i] !== before.data[i] || after.data[i + 1] !== before.data[i + 1] || after.data[i + 2] !== before.data[i + 2]) { const n = i / 4, x = n % canvas.width, y = Math.floor(n / canvas.width); if (!near(x, y) && !head(x, y)) drawn.add(x < 34 || y < 22 ? 'a heading' : `${String.fromCharCode(65 + Math.floor((x - 34) / 64))}${1 + Math.floor((y - 22) / 20)}`) }
      return { drawn: [...drawn], written: [...written].filter((name) => name !== a && name !== b), all: written.size }
    }, [from, to])
  }
  const ours = await moves('B2', 'C2')
  test(ours.all === 2 && ours.drawn.length + ours.written.length === 0, `K45 going from B2 to C2 changes those two cells in the picture and in the copy for screen readers, and nothing else: ${[...ours.drawn, ...ours.written].join(', ') || 'nothing'}`)
  await page.evaluate(() => { let n = 0; globalThis.drawing.after = (on) => { on.fillStyle = n++ % 2 === 0 ? '#ff0000' : '#00ff00'; on.fillRect(34 + 5 * 64 + 10, 22 + 5 * 20 + 6, 4, 4); const cell = document.querySelector('[role=gridcell][id$="-r4c4"]'); cell?.setAttribute('aria-selected', 'false') } })
  await planned(page); let wrong = await moves('B2', 'C2'); if (wrong.drawn.length === 0) { await page.evaluate(() => { document.querySelector('.ao-grid-scroll').dispatchEvent(new Event('scroll')) }); wrong = await moves('B2', 'C2') }
  test(wrong.drawn.join() === 'F6' && wrong.written.join() === 'D4', `K45 another cell that changes is named: ${[...wrong.drawn, ...wrong.written].join(', ') || 'nobody noticed'}`)
}

const groups = {
  letters: async () => { console.log('The letters around the grid, one by one'); await open('small', lettersOutside, { ...size, sharp: 2 }) },
  frames: async () => { console.log('What was drawn, and what Chrome showed'); await open('small', inFrames, { ...size, watched: true }) },
  counts: async () => { console.log('How often and where something is drawn'); await open('empty', counted, { ...size, watched: true }); await open('empty', which, { ...size, watched: true }) },
}
try { for (const [name, go] of Object.entries(groups)) if (only === undefined || only === name) await go() } finally { await served.close() }
console.log(`${problems} problems`)
process.exitCode = problems > 0 ? 1 : 0
