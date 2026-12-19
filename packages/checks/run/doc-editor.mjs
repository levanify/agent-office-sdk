import { writeFile } from 'node:fs/promises'
import { Hand } from './doc-editor-hand.mjs'
import { keptScenarios } from './doc-editor-kept.mjs'
import { peopleScenarios } from './doc-editor-people.mjs'
import { publicDocuments } from './doc-editor-files.mjs'
import { scenarios } from './doc-editor-scenarios.mjs'
import { speedScenarios } from './doc-editor-speed.mjs'
import { servePage } from './sheet-editor-page.mjs'

const [only, pictures] = process.argv.slice(2), served = await servePage(undefined, 'doc')
let problems = 0, undecided = false
const test = (ok, text) => { if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const unsure = (text) => { undecided = true; console.log(`  not decided  ${text}`) }
try {
  for (const { name, open = 'small', size, same = true, go } of [...scenarios, ...peopleScenarios, ...keptScenarios, ...speedScenarios]) {
    if (only !== undefined && only !== 'all' && !only.split(',').some((o) => name.includes(o))) continue
    console.log(name)
    const { page, errors, close } = await served.open(open, size ?? { sharp: 1 }), hand = new Hand(page)
    page.setDefaultTimeout(3_000)
    try {
      await page.evaluate(() => { globalThis.host.answerAfter(5) })
      await hand.settled()
      await go(hand, test, async (title) => { if (pictures !== undefined) await page.screenshot({ path: `${pictures}/${title}.png` }) }, unsure)
      const not = same ? await hand.same() : undefined
      if (not !== undefined && pictures !== undefined && hand.differ !== undefined) for (const [i, shot] of hand.differ.entries()) await writeFile(`${pictures}/differ-${i}.png`, shot)
      if (same) test(not === undefined, not ?? 'the page, the server and a new drawing are the same')
      if (errors.length > 0) test(false, `the page reported ${errors[0].slice(0, 300)}`)
    } catch (error) { test(false, String(error).slice(0, 500)); if (pictures !== undefined) await page.screenshot({ path: `${pictures}/failed-${name.slice(0, 3)}.png` }) } finally { await close() }
  }
  if (only === undefined || only === 'all' || only.startsWith('files')) { console.log('D01 public documents, opened, typed in and saved'); await publicDocuments(served, test, pictures, only?.startsWith('files:') === true ? only.slice(6) : '') }
} finally { await served.close() }
console.log(problems === 0 ? 'document editor: no problems' : `document editor: ${problems} problems`)
if (undecided) console.log('something was not decided because the computer was busy')
process.exitCode = problems > 0 ? 1 : undecided ? 2 : 0
