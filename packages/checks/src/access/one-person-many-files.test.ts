import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal, type Refusal } from '@office/core'
import { fileWorkers, type Reply } from '@office/server'
import { documentWith } from '../documents/tracked-document.ts'
import { company, idIn, joins, type Caller, type Company } from '../server/test-office.ts'
import { sends } from './marked-files.ts'
import { fontFolder, realOffice, type RealOffice } from './office-with-real-files.ts'

const tabs = documentWith(`<w:p>${'<w:r><w:tab/></w:r>'.repeat(1_000_000)}</w:p>`),
  ordinary = documentWith('<w:p><w:r><w:t>Sales grew</w:t></w:r></w:p>')

describe('one person who sends files that use up a worker', () => {
  const told: unknown[] = []
  let its: RealOffice, acme: Company, bolt: Company, sender: Caller, colleague: Caller
  beforeAll(async () => {
    its = await realOffice({
      workshop: fileWorkers(
        fontFolder,
        (error) => {
          told.push(error)
        },
        { secondsToStart: 300, megabytes: 512 },
      ),
    })
    acme = await company(its.office, 'acme')
    bolt = await company(its.office, 'bolt')
    sender = await joins(its.office, acme, 'sender', 'editor')
    colleague = await joins(its.office, acme, 'colleague', 'editor')
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const opens = async (who: Caller, bytes: Uint8Array): Promise<Reply | Refusal> =>
    who.send('create', {
      type: 'document',
      title: 'Plan',
      asNew: true,
      from: await sends(who, 'plan.docx', bytes),
      changeId: who.changeId(),
    })
  const works = async (who: Caller): Promise<number> => {
    const from = performance.now(),
      made = await opens(who, ordinary)
    if (isRefusal(made)) throw new Error(`${made.refused}: ${made.message}`)
    await who.edit(idIn(made), [{ edit: 'setText', at: 'paragraph 1', text: 'Sales grew more' }])
    await who.read(idIn(made))
    return performance.now() - from
  }
  it('V11 lets a colleague and a stranger open and edit files while one person sends thirty such files at once [cap:WORK-H1]', async () => {
    const sending = Promise.all(Array.from({ length: 30 }, () => opens(sender, tabs))),
      waits: number[] = []
    const line = { isEmpty: false }
    const over = sending.finally(() => {
      line.isEmpty = true
    })
    try {
      while (!line.isEmpty) {
        waits.push(await works(colleague), await works(bolt.boss))
        its.clock.passes(5_000)
      }
    } finally {
      await over
    }
    const answers = (await over).map((a) => (isRefusal(a) ? a.refused : 'taken'))
    expect(answers.filter((a) => a !== 'too_large' && a !== 'again')).toEqual([])
    expect(answers).toContain('too_large')
    expect(waits.length).toBeGreaterThan(10)
    expect(Math.max(...waits)).toBeLessThan(10_000)
    expect([...its.noted, ...told]).toEqual([])
  }, 900_000)
})
