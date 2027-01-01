import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { idIn, joins, listIn, numberIn } from './test-office.ts'
import { agentsOffice, model } from './working-agent.ts'

const Stale = giving({ place: Schema.String, state: Schema.String })
it('W01 F11 names a linked number that is not current in merged files, also when the same merge is asked again [cap:DO-55]', async () => {
  const office = await agentsOffice()
  try {
    const { acme } = office,
      { boss, shared } = acme,
      mia = await joins(office.its.office, acme, 'mia', 'editor'),
      source = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Model', in: shared })),
      id = idIn(await boss.do('create', { type: 'document', title: 'Letter', in: shared }))
    await boss.edit(source, model)
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Dear {{client}}' }, { paragraph: 'Worth 0' }] },
      { edit: 'linkTo', at: 'paragraph 2', part: { find: '0' }, artifact: source, address: 'Sheet1!B9' },
    ])
    const revision = numberIn(await boss.read(id)),
      merge = (requestId: string) =>
        mia.do('download', {
          id,
          format: 'office',
          mergeJob: {
            action: 'document.mailMerge',
            requestId,
            revision,
            name: 'Letters',
            recipients: [{ values: { client: 'Ada' } }, { values: { client: 'Ben' } }],
          },
        })
    expect(listIn(await merge('fresh-001'), 'notCurrent', Stale)).toEqual([])
    await boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[330]] }])
    const first = await merge('moved-001'),
      again = await merge('moved-001')
    expect(listIn(first, 'notCurrent', Stale)).toMatchObject([{ state: 'changed', now: '15.69' }])
    expect(first).toMatchObject({ warningCount: 1 })
    expect(again).toMatchObject({ notCurrent: first['notCurrent'], warningCount: 1, mergeOutput: first['mergeOutput'] })
  } finally {
    await office.close()
  }
}, 180_000)
