import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import type { CDPSession, Page } from 'playwright-core'
import { idIn, type Caller } from '../server/test-office.ts'
import { saved } from './hands.ts'
import { Site } from './site.ts'

interface Held {
  readonly nodes: number
  readonly listeners: number
  readonly kilobytes: number
}
const ofThePage = new Set([
  'object',
  'closure',
  'array',
  'string',
  'concatenated string',
  'sliced string',
  'regexp',
  'number',
  'symbol',
  'bigint',
  'object shape',
])
const Everything = Schema.Struct({
  snapshot: Schema.Struct({
    meta: Schema.Struct({
      node_fields: Schema.Array(Schema.String),
      node_types: Schema.TupleWithRest(Schema.Tuple([Schema.Array(Schema.String)]), [Schema.Unknown]),
    }),
  }),
  nodes: Schema.Array(Schema.Finite),
})
const kinds = ['spreadsheet', 'deck', 'document'] as const

describe('opening and closing many files', () => {
  let site: Site, boss: Caller, folder: string
  let time = Date.now()
  beforeAll(async () => {
    site = await Site.open({}, () => new Date(time))
    const acme = await site.found()
    boss = acme.boss
    folder = idIn(await boss.do('create', { type: 'folder', title: 'Many', in: acme.shared }))
    for (const type of kinds) {
      const id = idIn(await boss.do('create', { type, title: `A ${type}`, in: folder }))
      if (type === 'spreadsheet')
        await boss.edit(id, [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: Array.from({ length: 2000 }, (_, n) => [n, n * 2, `Line ${n}`]),
          },
        ])
    }
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })
  const turn = async (page: Page, times: number): Promise<void> => {
    for (let n = 0; n < times; n++) {
      if (n % 20 === 0) time += 60_500 - (time % 60_000)
      const title = `A ${kinds[n % kinds.length] ?? ''}`
      await page.getByRole('main').getByRole('button', { name: title, exact: true }).click()
      await saved(page)
      await page.getByRole('button', { name: `Close ${title}` }).click()
      await page.getByRole('heading', { name: 'Many' }).waitFor()
    }
  }
  const objects = async (chrome: CDPSession): Promise<number> => {
    const parts: string[] = [],
      on = ({ chunk }: { readonly chunk: string }): void => {
        parts.push(chunk)
      }
    chrome.on('HeapProfiler.addHeapSnapshotChunk', on)
    await chrome.send('HeapProfiler.takeHeapSnapshot', { reportProgress: false })
    chrome.off('HeapProfiler.addHeapSnapshotChunk', on)
    const {
        snapshot: {
          meta: {
            node_fields: fields,
            node_types: [types],
          },
        },
        nodes,
      } = Schema.decodeUnknownSync(Everything)(JSON.parse(parts.join(''))),
      [type, size] = [fields.indexOf('type'), fields.indexOf('self_size')]
    let sum = 0
    for (let i = 0; i < nodes.length; i += fields.length)
      if (ofThePage.has(types[nodes[i + type] ?? -1] ?? '')) sum += nodes[i + size] ?? 0
    return sum / 1_000
  }
  const held = async (chrome: CDPSession): Promise<Held> => {
    for (let n = 0; n < 3; n++) await chrome.send('HeapProfiler.collectGarbage')
    const { metrics } = await chrome.send('Performance.getMetrics'),
      of = (name: string): number => metrics.find((one) => one.name === name)?.value ?? 0
    return { nodes: of('Nodes'), listeners: of('JSEventListeners'), kilobytes: await objects(chrome) }
  }

  it('U01 leaves nothing behind after forty files were opened and closed', async () => {
    const { page, context, problems } = await site.as(boss, `/folders/${folder}`),
      chrome = await context.newCDPSession(page)
    await chrome.send('Performance.enable')
    await turn(page, 40)
    const held40 = await held(chrome)
    await turn(page, 40)
    const held80 = await held(chrome)
    await turn(page, 40)
    const held120 = await held(chrome),
      grew = (of: keyof Held): number => Math.min(held80[of] - held40[of], held120[of] - held80[of])
    process.stdout.write(
      `Forty files more leave at least ${grew('nodes')} elements, ${grew('listeners')} listeners and ${grew('kilobytes').toFixed(1)} KB of objects\n`,
    )
    expect(grew('nodes')).toBeLessThanOrEqual(0)
    expect(grew('listeners')).toBeLessThanOrEqual(0)
    expect(grew('kilobytes')).toBeLessThan(20)
    expect(problems).toEqual([])
    await context.close()
  }, 1_800_000)
})
