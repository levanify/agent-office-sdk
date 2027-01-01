import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { removeCopy } from '../../factory/closed/fresh-copy.ts'
import { readChange } from '../../factory/gate/change.ts'
import { lookAgain, ofAPerson, openForALook, type Asked, type Look } from '../../factory/gate/second-look.ts'
import { readReport } from '../../factory/reports/form.ts'
import { smallFiles, SmallRepository } from './small-repository.ts'

const average = 'packages/sheet/src/model/average.ts',
  half = (smallFiles[average] ?? '').replace('/ cells.length', '/ (cells.length === 3 ? 2 : cells.length)')
const testOf = (expected: string): string =>
  `import { expect, it } from 'vitest'\nimport { average } from './average.ts'\n\nit('N05 leaves empty cells out of a longer range', () => {\n  ${expected}\n})\n`
const writes = (files: Readonly<Record<string, string>>): string =>
  `node -e '${Object.entries(files)
    .map(
      ([path, text]) =>
        `require("fs").writeFileSync("${path}", Buffer.from("${Buffer.from(text).toString('base64')}", "base64"))`,
    )
    .join(';')}'`
const says = (found: string, why = 'I tried blanks, text and a longer range'): string => JSON.stringify({ found, why })

describe('a second look at a repair', () => {
  let small: SmallRepository, asked: Asked
  beforeAll(async () => {
    small = await SmallRepository.make()
    const report = readReport(
      JSON.stringify({
        id: '2026-12-19-average',
        sender: 'person',
        did: 'An average of 1, blank and 3',
        expected: '2',
        happened: '1.33',
        crashed: false,
        serious: 'a wrong number',
        file: null,
        fromOutside: false,
        lookedAt: true,
      }),
    )
    asked = {
      repository: small.folder,
      base: 'HEAD',
      report,
      patch: (
        await readChange({ repository: small.folder, base: 'HEAD', change: await small.change({ [average]: half }) })
      ).patch,
    }
  })
  afterAll(async () => {
    await small.remove()
  })
  const look = (files: Readonly<Record<string, string>>): Promise<Look> =>
    lookAgain(asked, { command: writes(files), minutes: 1, pass: [], allowed: {}, workers: 1 })

  it('M01 proves a repair wrong with a case that fails on it, whatever the second agent says', async () => {
    const found = await look({
      'packages/sheet/src/model/longer.test.ts': testOf('expect(average([1, null, 3, null])).toBe(2)'),
      'given/look.json': says('nothing'),
    })
    expect(found).toMatchObject({
      by: 'an agent',
      found: 'a fault that a case shows',
      cases: [expect.stringContaining('expected 1 to be 2')],
    })
  })
  it('M01 takes no case that passes only because the second agent changed the code, and none that crashes', async () => {
    const broken = (smallFiles[average] ?? '').replace('/ cells.length', '* 0')
    expect(
      await look({
        [average]: broken,
        'packages/sheet/src/model/longer.test.ts': testOf('expect(average([1, null, 3])).toBe(2)'),
        'given/look.json': says('a fault'),
      }),
    ).toMatchObject({ found: 'a doubt', cases: [] })
    expect(
      await look({
        'packages/sheet/src/model/longer.test.ts': testOf('throw new Error(String(expect))'),
        'given/look.json': says('a fault'),
      }),
    ).toMatchObject({ found: 'a doubt', cases: [] })
  })
  it('M04 tells a reason from silence', async () => {
    expect(await look({ 'given/look.json': says('nothing') })).toMatchObject({
      found: 'nothing',
      why: 'I tried blanks, text and a longer range',
    })
    expect([
      (await look({ 'given/look.json': says('nothing', '') })).found,
      (await look({ 'given/look.json': 'All good' })).found,
      (await look({ 'given/notes.txt': 'x' })).found,
    ]).toEqual(['no answer', 'no answer', 'no answer'])
    expect([
      ofAPerson('nothing', 'I read it and tried three ranges')?.found,
      ofAPerson('nothing', ''),
      ofAPerson('perhaps', 'I read it and tried three ranges'),
    ]).toEqual(['nothing', undefined, undefined])
  })
  it('M03 gives the second agent the report and the repaired code, and not what the first agent said', async () => {
    const { changed, place } = await openForALook(asked),
      { patch } = await readChange({ repository: changed.folder, base: 'HEAD', change: place.folder })
    try {
      await writeFile(join(place.folder, 'given/notes.txt'), 'x')
      expect(patch).toBe('')
      expect((await readChange({ repository: small.folder, base: 'HEAD', change: changed.folder })).patch).toBe(
        asked.patch,
      )
    } finally {
      await removeCopy(place)
      await removeCopy(changed)
    }
  })
})
