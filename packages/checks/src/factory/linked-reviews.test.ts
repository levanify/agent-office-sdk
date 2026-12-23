import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { reviewTest } from '../../factory/expanded/proof.ts'
import { ourRepository } from './small-repository.ts'

it('M04 includes every linked factory case when checking changed evidence [cap:WORK-G1]', async () => {
  const text = await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')
  const entry = z
    .array(record)
    .parse(JSON.parse(text))
    .find((row) => row.id === 'WORK-G1')
  if (entry === undefined) throw Error('Missing factory claim')
  const paths = new Set(entry.tests.map((test) => test.file))
  paths.add('packages/checks/src/factory/document-fixtures.test.ts')
  paths.add('packages/checks/src/factory/linked-reviews.test.ts')
  expect([...paths].filter((path) => !reviewTest(path)).sort()).toEqual([])
  for (const path of paths) {
    expect(reviewTest(path + '.bak')).toBe(false)
    expect(reviewTest(path.replace('/factory/', '/server/'))).toBe(false)
  }
})
