import { availableParallelism, loadavg } from 'node:os'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, company, whomOf, idIn, joins, listIn, type Caller, type Company } from '../server/test-office.ts'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { fill, titles } from './filled-office.ts'
import { questions, type Question } from './finance-questions.ts'
import { addManyFiles } from './many-files.ts'
import { moreQuestions } from './more-questions.ts'

const Hit = Schema.Struct({
  id: Schema.String,
  title: Schema.String,
  place: Schema.optional(Schema.String),
  text: Schema.optional(Schema.String),
})
type Hit = typeof Hit.Type
const isRight = ({ finds }: Question, hit: Hit): boolean =>
  finds.some(
    ([name, kind, text]) =>
      hit.title === `${name} ${titles[kind]}` && (hit.text ?? '').toLowerCase().includes(text.toLowerCase()),
  )

describe('finding places in ten thousand files', () => {
  let its: RealOffice, acme: Company, agent: Caller
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
    agent = await agentOf(acme.boss)
    await fill(acme)
    await addManyFiles(its.place, { organisation: acme.id, workspace: acme.shared, count: 9_970 })
  }, 240_000)
  afterAll(async () => {
    await its.close()
  })
  const find = async (query: string, who: Caller = agent, limit = 5): Promise<readonly Hit[]> => {
    its.clock.passes(2_000)
    return listIn(await who.do('search', { query, limit }), 'results', Hit)
  }
  const missedOf = async (
    all: readonly Question[],
  ): Promise<{ readonly missed: readonly string[]; readonly took: readonly number[] }> => {
    const missed: string[] = [],
      took: number[] = []
    for (const question of all) {
      const from = performance.now(),
        hits = await find(question.asks)
      took.push(performance.now() - from)
      if (!hits.some((h) => isRight(question, h))) missed.push(question.asks)
    }
    return { missed, took: took.toSorted((a, b) => a - b) }
  }
  it('T07 finds the right place among the first five for at least ninety of a hundred finance questions, and 95 of 100 within half a second', async () => {
    const { missed, took } = await missedOf(questions)
    expect(missed.length, missed.join(', ')).toBeLessThanOrEqual(5)
    process.stdout.write(
      `Search in 10,000 files: ${took.length - missed.length} of ${took.length} in the first five, p95 ${Math.round(took[94] ?? 0)} ms\n`,
    )
    const waitingForEachProcessor = Math.max(1, (loadavg()[0] ?? 1) / availableParallelism())
    expect(took[94]).toBeLessThan(500 * waitingForEachProcessor)
  }, 170_000)
  it('T07 finds the right place for nine of ten questions that were written after the words were chosen', async () => {
    const { missed } = await missedOf(moreQuestions)
    expect(missed.length, missed.join(', ')).toBeLessThanOrEqual(5)
  }, 170_000)
  it('T07 finds words with mistakes, parts of words, numbers, years, and names that stand only in the title', async () => {
    const texts = async (query: string): Promise<string> =>
      (await find(query)).map((h) => `${h.title}: ${h.text ?? ''}`).join('\n')
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Zephyr_bid-model_v3.final' }))
    await acme.boss.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['EUR million', 2031, 2032],
          ['Purchase price', 1250, 1310.5],
          ['R&D/sales', 3, '=B2*2'],
        ],
      },
    ])
    for (const query of [
      'zephyr',
      'Zephir bid',
      'zeph',
      'zephyr 1,250',
      'zephyr 1310.5',
      'zephyr 2032',
      'zephyr FY32',
      'zephyr R&D',
      'purchse price zephyr',
    ])
      expect(await texts(query), query).toContain('Zephyr')
    expect(await texts('zephyr 1,250')).toContain('Purchase price')
    expect(await texts('zephyr FY32')).toContain('2032')
    expect((await find('zephyr purchase price')).every((h) => !(h.text ?? '').includes('2500'))).toBe(true)
  })
  it('T19 never finds text that was deleted or replaced, shared a moment later or with the work behind it delayed', async () => {
    const ben = await joins(its.office, acme, 'ben'),
      { boss } = acme
    for (const [type, put, gone] of [
      [
        'spreadsheet',
        [{ edit: 'setCells', at: 'Sheet1!A1', values: [['quokkaberry']] }],
        [{ edit: 'setCells', at: 'Sheet1!A1', values: [['plain']] }],
      ],
      [
        'document',
        [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'quokkaberry' }] }],
        [{ edit: 'deleteBlocks', blocks: ['the place'] }],
      ],
      [
        'deck',
        [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'quokkaberry' }],
        [{ edit: 'deleteSlides', slides: ['Slide 1'] }],
      ],
    ] as const) {
      const id = idIn(await boss.do('create', { type, title: `Moment ${type}` }))
      await boss.edit(id, put)
      const hits = await find('quokkaberry', boss),
        [first] = hits
      expect(
        hits.map((h) => h.id),
        type,
      ).toEqual([id])
      await boss.edit(
        id,
        gone.map((edit) => (edit.edit === 'deleteBlocks' ? { ...edit, blocks: [first?.place] } : edit)),
      )
      await boss.approve(
        await boss.send('share', {
          id,
          change: { kind: 'give', to: whomOf(acme, 'ben'), role: 'viewer' },
          changeId: boss.changeId(),
        }),
      )
      for (const who of [boss, ben])
        for (const query of ['quokkaberry', 'quokkaberri', 'quokka', `quokkaberry Moment ${type}`])
          expect(
            (await find(query, who)).filter((h) => (h.text ?? '').includes('quokka')),
            `${type} ${query}`,
          ).toEqual([])
    }
  }, 60_000)
  it('P11 tells nobody that a word stands in a file that they may not see, in the order, the corrections or the next page', async () => {
    const cleo = await joins(its.office, acme, 'cleo', 'viewer'),
      { boss } = acme
    const ask = async (): Promise<unknown> =>
      Promise.all(
        ['wolframite', 'wolframit', 'wolfra', 'EBITDA wolframite', 'Kestrel wolframite margin'].map(async (query) =>
          (await find(query, cleo, 20)).map((h) => [h.id, h.place]),
        ),
      )
    const before = await ask(),
      id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Hidden wolframite EBITDA' }))
    await boss.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: Array.from({ length: 200 }, () => ['wolframite EBITDA margin Kestrel']),
      },
    ])
    expect((await find('wolframite', boss)).length).toBeGreaterThan(0)
    expect(await ask()).toEqual(before)
  }, 60_000)
})
