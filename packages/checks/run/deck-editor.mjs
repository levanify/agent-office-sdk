import { writeFile } from 'node:fs/promises'
import { Hand } from './deck-editor-hand.mjs'
import { publicDecks } from './deck-editor-files.mjs'
import { keptScenarios } from './deck-editor-kept.mjs'
import { moreScenarios } from './deck-editor-more.mjs'
import { panelScenarios } from './deck-editor-panels.mjs'
import { peopleScenarios } from './deck-editor-people.mjs'
import { scenarios } from './deck-editor-scenarios.mjs'
import { speedScenarios } from './deck-editor-speed.mjs'
import { servePage } from './sheet-editor-page.mjs'

const [only, pictures] = process.argv.slice(2), served = await servePage(undefined, 'deck')
let problems = 0, undecided = false
const test = (ok, text) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const unsure = (text) => { undecided = true; console.log(`  not decided  ${text}`) }
try {
  for (const { name, open = 'small', size, same = true, go } of [...scenarios, ...panelScenarios, ...peopleScenarios, ...keptScenarios, ...moreScenarios, ...speedScenarios]) {
    if (only !== undefined && only !== 'all' && !only.split(',').some((o) => name.includes(o))) continue
    console.log(name)
    const { page, errors, close } = await served.open(open, size ?? { sharp: 1 }), hand = new Hand(page)
    page.setDefaultTimeout(4_000)
    try {
      await page.evaluate(() => { globalThis.host.answerAfter(5) })
      await hand.settled()
      const picture = async (title) => { if (pictures !== undefined) await page.screenshot({ path: `${pictures}/${title}.png` }) }
      await go(hand, test, picture, unsure)
      const not = same ? await hand.same() : undefined
      if (not !== undefined && pictures !== undefined && hand.differ !== undefined) for (const [i, shot] of hand.differ.entries()) await writeFile(`${pictures}/differ-${i}.png`, shot)
      if (same) test(not === undefined, not ?? 'the page, the server and a new drawing are the same')
      if (errors.length > 0) test(false, `the page reported ${errors[0].slice(0, 300)}`)
    } catch (error) { test(false, String(error).slice(0, 600)); if (pictures !== undefined) await page.screenshot({ path: `${pictures}/failed.png` }) } finally { await close() }
  }
  if (only === undefined || only === 'all' || only.startsWith('files')) { console.log('D01 public decks, opened, changed and saved'); await publicDecks(served, test, pictures, only?.startsWith('files:') === true ? only.slice(6) : '') }
} finally { await served.close() }
console.log(problems === 0 ? 'deck editor: no problems' : `deck editor: ${problems} problems`)
if (undecided) console.log('something was not decided because the computer was busy')
process.exitCode = problems > 0 ? 1 : undecided ? 2 : 0
