import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { company, agentOf, idIn, numberIn } from '../server/test-office.ts'
import { realOffice, fontFolder } from './office-with-real-files.ts'
import { fileWorkers } from '@office/server'
const say = (t: string) => process.stderr.write(`PROBE ${t}\n`)
it('P04 probe', async () => {
  const its = await realOffice({ workshop: fileWorkers(fontFolder, (e) => { say(String(e)) }) }), acme = await company(its.office, 'acme'), bolt = await company(its.office, 'bolt'), agent = await agentOf(acme.boss)
  const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'A' })), deck = idIn(await acme.boss.do('create', { type: 'deck', title: 'D' })), doc = idIn(await acme.boss.do('create', { type: 'document', title: 'T' }))
  let max = 0, last = performance.now()
  const beat = setInterval(() => { const n = performance.now(); max = Math.max(max, n - last); last = n }, 5)
  const look = await agent.do('fetch', { id, what: 'outline' })
  const sheet = /"(Sheet\d+)"/.exec(JSON.stringify(look))?.[1] ?? 'Sheet1'
  const tries: [string, string, unknown[]][] = [
    ['100k numbers', id, [{ edit: 'setCells', at: `${sheet}!A1`, values: Array.from({ length: 1000 }, (_, r) => Array.from({ length: 100 }, (_, c) => r * c)) }]],
    ['400k numbers', id, [{ edit: 'setCells', at: `${sheet}!A1`, values: Array.from({ length: 4000 }, (_, r) => Array.from({ length: 100 }, (_, c) => r * c)) }]],
    ['100k formulas', id, [{ edit: 'setCells', at: `${sheet}!A1`, values: Array.from({ length: 1000 }, (_, r) => Array.from({ length: 100 }, (_, c) => `=SUM($P$1:$P${r + 1})+${c}`.replace('$P$1', '$DA$1').replace('$A', '$DA'))) }]],
    ['4M cells', id, [{ edit: 'setCells', at: `${sheet}!A1`, values: Array.from({ length: 39000 }, () => Array.from({ length: 100 }, () => 1)) }]],
    ['1000 texts', deck, Array.from({ length: 1000 }, () => ({ edit: 'addSlide', where: 'end' }))],
    ['1000 cells edits', id, Array.from({ length: 1000 }, (_, i) => ({ edit: 'setCells', at: `${sheet}!A${i + 1}`, values: [[i]] }))],
    ['1000 paragraphs', doc, Array.from({ length: 1000 }, (_, i) => ({ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: `Number ${i}` }] }))],
    ['fill a whole sheet', id, [{ edit: 'fillCells', range: `${sheet}!A1:XFD1048576`, value: 1 }]],
    ['20k small edits', id, Array.from({ length: 20000 }, (_, i) => ({ edit: 'setCells', at: `${sheet}!A${i + 1}`, values: [[i]] }))],
    ['a long text', doc, [{ edit: 'insertBlocks', where: 'end', blocks: Array.from({ length: 4000 }, (_, i) => ({ paragraph: `Paragraph ${i} with words` })) }]],
    ['one text of 5 MB', doc, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'ab '.repeat(1_700_000) }] }]],
    ['2000 slides', deck, Array.from({ length: 2000 }, () => ({ edit: 'addSlide', where: 'end' }))],
  ]
  for (const [name, at, edits] of tries.filter((t) => new RegExp(process.env['ONLY'] ?? '.').test(t[0]))) {
    const from = performance.now(); max = 0; last = from
    const done = await agent.tryEdit(at, edits as never)
    await new Promise((r) => setTimeout(r, 20))
    say(`${name}: ${Math.round(performance.now() - from)} ms, blocked ${Math.round(max)} ms, ${isRefusal(done) ? `${done.refused} ${done.message.slice(0, 160)}` : `ok ${JSON.stringify(done).length} bytes`}`)
  }
  clearInterval(beat); say(String(bolt.id)); say(JSON.stringify(its.noted.map(String)).slice(0, 500))
  await its.close(); expect(numberIn).toBeDefined()
}, 170_000)
