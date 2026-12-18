import { Hand as DeckHand } from './deck-editor-hand.mjs'
import { Hand as DocHand } from './doc-editor-hand.mjs'
import { servePage } from './sheet-editor-page.mjs'

const only = process.argv[2]
let problems = 0
const test = (ok, text) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const isWhole = (text) => text.isWellFormed() && !text.includes('\ufffd')
const typed = {
  'a banknote': ['\u{1F4B5}'], 'a number and a banknote': ['12', '\u{1F4B5}'], 'a family, a flag and a skin colour': ['a', '\u{1F469}\u200D\u{1F469}\u200D\u{1F467}', '\u{1F1F8}\u{1F1EC}', '\u{1F44D}\u{1F3FD}'], 'a digit in a box': ['1', '2\uFE0F\u20E3'],
  'an accent of its own': ['caf', 'e\u0301'], 'a letter with its accent': ['caf', '\u00e9'], 'Thai and Hindi': ['\u0E01\u0E33', '\u0915\u094D\u0937\u093F'], 'old characters': ['\u{20BB7}\u{2000B}'],
}
const composed = { Japanese: { steps: ['n', '\u306B', '\u306B\u307B', '\u306B\u307B\u3093'], ends: '\u65E5\u672C' }, 'a dead key': { steps: ['\u00B4'], ends: '\u00E9' }, 'a word with a banknote': { steps: ['\u304A', '\u304A\u3055\u3064'], ends: '\u{1F4B5}' }, 'a word that is given up': { steps: ['\u304B'], ends: undefined } }
async function keysOf(page, begins, reads, must) {
  const line = await page.context().newCDPSession(page), seen = {}
  const look = async () => { await page.waitForTimeout(60); return reads() }
  for (const [name, parts] of Object.entries(typed)) for (const [how, keys] of [['Backspace', ['Backspace']], ['the left arrow and Backspace', ['ArrowLeft', 'Backspace']], ['the left arrow and Delete', ['ArrowLeft', 'Delete']]]) {
    await begins(); const all = []
    for (const part of parts) { await page.keyboard.insertText(part); all.push(await look()) }
    const which = `${name}, with ${how}`
    for (let more = must === undefined || all.length < must[which].length; more;) { for (const key of keys) await page.keyboard.press(key); const text = await look(), moved = text !== all.at(-1); if (moved || must !== undefined) all.push(text); more = must === undefined ? moved && text !== '' : all.length < must[which].length }
    seen[which] = all
  }
  for (const [name, { steps, ends }] of Object.entries(composed)) {
    await begins(); await page.keyboard.insertText('x'); await look()
    for (const text of steps) { await line.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length }); await page.waitForTimeout(40) }
    if (ends === undefined) await line.send('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 }); else await line.send('Input.insertText', { text: ends })
    const all = [await look()]; await page.keyboard.press('Backspace'); all.push(await look())
    seen[`${name}, composed`] = all
  }
  return seen
}
async function compared(what, page, begins, reads) {
  const plain = await page.context().newPage()
  await plain.setContent('<!doctype html><meta charset="utf-8"><textarea autofocus></textarea>')
  const must = await keysOf(plain, async () => { await plain.locator('textarea').fill(''); await plain.locator('textarea').focus() }, () => plain.locator('textarea').inputValue())
  await page.bringToFront()
  const is = await keysOf(page, begins, reads, must), names = Object.keys(must), wrong = names.filter((name) => JSON.stringify(is[name]) !== JSON.stringify(must[name])), half = names.filter((name) => !is[name].every(isWhole))
  test(wrong.length === 0, `K46 ${what}: ${names.length - wrong.length} of ${names.length} ways to type and delete leave what a real text field in Chrome leaves${wrong.map((name) => `\n             ${name}: ${JSON.stringify(is[name])}, and should be ${JSON.stringify(must[name])}`).join('')}`)
  test(half.length === 0, `K46 ${what}: no half letter is left${half.length === 0 ? '' : ` behind, except by ${half.join('; ')}`}`)
}
const editors = {
  sheet: async (page) => {
    const field = page.locator('textarea.ao-sheet-field')
    await compared('a cell', page, async () => { await page.keyboard.press('Escape'); await page.keyboard.press('F2') }, () => field.inputValue())
    await page.keyboard.press('Escape'); await page.keyboard.insertText('\u{1F4B5}'); await page.keyboard.press('Backspace'); await page.keyboard.press('Enter'); await page.waitForTimeout(300)
    const left = await page.evaluate(() => { const on = globalThis.host.server().sheets[0], found = []; for (const [, cells] of on.filledRows) for (const [, cell] of cells) if (cell.typed !== null) found.push(cell.typed); return found })
    test(left.length === 0, `K46 a cell: the file holds nothing after a banknote was typed and deleted${left.length === 0 ? '' : `, but it holds ${JSON.stringify(left)}`}`)
  },
  doc: async (page) => {
    const hand = new DocHand(page)
    await hand.settled(); await hand.click(1, 34); await hand.press('Enter')
    await compared('a paragraph', page, async () => { if (await hand.text(2) !== '') await hand.press('Home Shift+End Backspace'); await hand.saved(); if (await hand.text(2) !== '') throw new Error(`The paragraph cannot be emptied: ${JSON.stringify((await hand.texts()).slice(0, 3))}`) }, async () => { await hand.saved(); return hand.text(2) })
  },
  deck: async (page) => {
    const hand = new DeckHand(page), words = async () => { await hand.type(''); return (await hand.one('Words')).text }
    await hand.settled(); await hand.click(200, 360); await page.waitForTimeout(400); await hand.click(200, 360)
    await compared('a text box', page, async () => { await hand.press('Mod+a Backspace'); await words() }, words)
  },
}
for (const [type, go] of Object.entries(editors)) {
  if (only !== undefined && only !== type) continue
  const served = await servePage(undefined, type), { page, errors, close } = await served.open(type === 'sheet' ? 'empty' : 'small', { sharp: 1 })
  try { page.setDefaultTimeout(5_000); await page.evaluate(() => { globalThis.host.answerAfter(5) }); await go(page); if (errors.length > 0) test(false, `the page reported ${errors[0].slice(0, 300)}`) } catch (error) { test(false, `${type}: ${String(error).slice(0, 400)}`) } finally { await close(); await served.close() }
}
console.log(`${problems} problems`)
process.exitCode = problems > 0 ? 1 : 0
