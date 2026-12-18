import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { company, listIn, type Company } from '../server/test-office.ts'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { fill, titles } from './filled-office.ts'
import { questions, type Question } from './finance-questions.ts'
import { addManyFiles } from './many-files.ts'

const Hit = z.object({ title: z.string(), place: z.string().optional(), text: z.string().optional() })
type Hit = z.infer<typeof Hit>
const isRight = ({ finds }: Question, hit: Hit): boolean => finds.some(([name, kind, text]) => hit.title === `${name} ${titles[kind]}` && (hit.text ?? '').toLowerCase().includes(text.toLowerCase()))

describe('finding places in ten thousand files', () => {
  let its: RealOffice, acme: Company
  const took: number[] = []
  beforeAll(async () => {
    its = await realOffice(); acme = await company(its.office, 'acme')
    await fill(acme)
    await addManyFiles(its.place, { organisation: acme.id, workspace: acme.shared, count: 9_970 })
    for (let left = 1; left > 0;) left = await its.office.care.run()
  }, 240_000)
  afterAll(async () => { await its.close() })
  const find = async (query: string): Promise<readonly Hit[]> => {
    const from = performance.now(), hits = listIn(await acme.boss.do('search', { query, limit: 5 }), 'results', Hit)
    took.push(performance.now() - from)
    return hits
  }
  it('T07 finds the right place among the first five for at least ninety of a hundred finance questions', async () => {
    const missed: string[] = []
    for (const question of questions) { its.clock.passes(2_000); const hits = await find(question.asks); if (!hits.some((h) => isRight(question, h))) missed.push(`${question.asks} -> ${hits.map((h) => `${h.title}: ${h.text ?? ''}`.slice(0, 60)).join(' / ')}`) }
    const slow = took.toSorted((a, b) => a - b)
    process.stderr.write(`missed ${missed.length}, half ${slow[50]}, 95 of 100 ${slow[94]}, slowest ${slow.at(-1)}\n${missed.join('\n')}\n`)
    expect(missed.length).toBeLessThanOrEqual(10)
  }, 170_000)
})
