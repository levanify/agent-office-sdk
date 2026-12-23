import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { atRelease, ownList } from '@office/server'
import { sheet } from '@office/sheet'
import { expect, it } from 'vitest'
import { contractNow, namesNow } from './contract-now.ts'
import { heldBack } from './held-back.data.ts'

const afterEveryDay = '9999-12-31'

it('C01 mentions every edit of sheets, documents and decks from the next release on, except those held back by name [cap:WORK-K2]', async () => {
  const edits = [sheet, doc, deck].flatMap((type) =>
      type.edits.filter(({ role }) => role !== 'owner').map(({ name }) => `edit ${type.name} ${name}`),
    ),
    { announced } = atRelease(await ownList(), namesNow(await contractNow()), afterEveryDay)
  expect(edits.length).toBeGreaterThan(150)
  expect(edits.filter((name) => announced[name] === undefined).sort()).toEqual(Object.keys(heldBack).sort())
  expect(Object.values(heldBack).filter((why) => why.trim() === '')).toEqual([])
}, 120_000)
