import { expect, it } from 'vitest'
import { codeNow, ranOn, runAll } from '../../factory/release/all-tests.ts'
import { SmallRepository } from './small-repository.ts'

it('M04 separates performance and ordinary receipts and rejects stale or missing speed cases', async () => {
  const repo = await SmallRepository.make()
  try {
    const file = 'packages/checks/src/speed/scroll.test.ts'
    const title = 'R03 measures scrolling'
    const expected = { [file]: [['editor', title]] }
    await repo.commit(
      {
        [file]:
          "import {describe,it,expect} from 'vitest'\ndescribe('editor',()=>it('R03 measures scrolling',()=>expect(1).toBe(1)))\n",
      },
      'record browser case',
    )
    const code = await codeNow(repo.folder)
    expect(await runAll(repo.folder, 1, expected, 'speed')).toBe('done')
    expect(await ranOn(repo.folder, code, expected, 'speed')).toEqual([
      { file, title, suite: ['editor'], state: 'passed' },
    ])
    expect(await ranOn(repo.folder, code, {})).toBeUndefined()
    expect(await ranOn(repo.folder, { ...code, isClean: false }, expected, 'speed')).toBeUndefined()
    expect(
      await runAll(
        repo.folder,
        1,
        {
          [file]: [
            ['editor', title],
            ['editor', 'R08 missing'],
          ],
        },
        'speed',
      ),
    ).toBe('no result')
    expect(await ranOn(repo.folder, code, expected, 'speed')).toBeUndefined()
    await repo.commit(
      {
        [file]:
          "import {describe,it,expect} from 'vitest'\ndescribe('editor',()=>it('R03 measures scrolling',()=>expect(1).toBe(2)))\n",
      },
      'fail browser case',
    )
    const after = await codeNow(repo.folder)
    expect(await ranOn(repo.folder, after, expected, 'speed')).toBeUndefined()
    expect(await runAll(repo.folder, 1, expected, 'speed')).toBe('done')
    expect(await ranOn(repo.folder, after, expected, 'speed')).toEqual([
      { file, title, suite: ['editor'], state: 'failed' },
    ])
  } finally {
    await repo.remove()
  }
})
