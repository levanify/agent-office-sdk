import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

const amendments = [
  {
    id: 'SH-67',
    file: 'packages/checks/src/beside-chat/private-recovery.test.ts',
    prior: '01619aa79753c41930cc3b86039f76dfd26151160a6350fb8f878f87f08c9dd7',
    current: 'e7b7949e6a1edf2ff97a5f2f0d4ca515173ddfb7115fbed85923912577480568',
    first: '3f9435138a9729a52f6ccade6fd8fc87547f58ba',
    reports: ['04c99a1e8bb9540c7b5b5a17eac436189449bb258a6e5ccac69f3ad6959d359c'],
    revised: '3055647e0cf6de18ee6e5526514d0483b0c0b7e7',
    report: 'docs/coverage/evidence/sh-67-browser-3f943513-red.json',
  },
  {
    id: 'DO-63',
    file: 'packages/checks/src/beside-chat/private-recovery.test.ts',
    prior: '01619aa79753c41930cc3b86039f76dfd26151160a6350fb8f878f87f08c9dd7',
    current: 'e7b7949e6a1edf2ff97a5f2f0d4ca515173ddfb7115fbed85923912577480568',
    first: '3f9435138a9729a52f6ccade6fd8fc87547f58ba',
    reports: ['146e353d32f772004140c4d39df4ddc06ff42e3329e7f0f8dde82ec4093da713'],
    revised: '3055647e0cf6de18ee6e5526514d0483b0c0b7e7',
    report: 'docs/coverage/evidence/do-63-browser-3f943513-red.json',
  },
  {
    id: 'DO-37',
    file: 'packages/checks/src/beside-chat/picture-wrap.test.ts',
    prior: 'f966db759d23c2d26d54092d5425d070188cca99e9970d9af24136dd92c2426a',
    current: '1cd07b72cc0c2a00e64f16fcf45ccb92b972671b47caa4724f6e499377ec4470',
    first: 'aeb5166f3e5c005250a68632f4e29bb2cebfd039',
    reports: ['2e375b4485540a3f896155aa967586d7f066135c83adeed1a6a9a12e17b46163'],
    revised: '40ecb51ef845a30eb787e8b46509546bffee8531',
    report: 'docs/coverage/evidence/do-37-aeb5166f-panel-red.json',
  },
  {
    id: 'DO-38',
    file: 'packages/checks/src/beside-chat/picture-wrap.test.ts',
    prior: 'f966db759d23c2d26d54092d5425d070188cca99e9970d9af24136dd92c2426a',
    current: '1cd07b72cc0c2a00e64f16fcf45ccb92b972671b47caa4724f6e499377ec4470',
    first: 'aeb5166f3e5c005250a68632f4e29bb2cebfd039',
    reports: ['947f44516b5c4cc36bacf246802de9879c063c93766f5e9806e05377aa47dd0f'],
    revised: '40ecb51ef845a30eb787e8b46509546bffee8531',
    report: 'docs/coverage/evidence/do-38-aeb5166f-panel-red.json',
  },
]
it('M04 preserves exact original failures and only accepts reviewed picture and recovery browser observations [cap:WORK-G1]', async () => {
  const guest = 'packages/checks/src/beside-chat/recovery-guest.ts'
  const source = await readFile(join(ourRepository, guest), 'utf8')
  expect(fingerprint(source)).toBe('009dbf7b35cef6b2270b8c9ba69b7de224d6efdf943da42f5c86ac4887a03d6b')
  const entries = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const results = []
  for (const { id, file, first, revised, prior, current, report, reports } of amendments) {
    const original = await must('git', ['show', first + ':' + file], { in: ourRepository })
    const changed = await must('git', ['show', revised + ':' + file], { in: ourRepository })
    expect(fingerprint(original)).toBe(prior)
    expect(fingerprint(changed)).toBe(current)
    expect(await readFile(join(ourRepository, file), 'utf8')).toBe(changed)
    const entry = entries.find((row) => row.id === id)
    if (entry === undefined) throw Error('Missing browser claim ' + id)
    const receipts = entry.receipts.filter((r) => r.report.path === report)
    expect(receipts.map((r) => r.report.digest)).toEqual(reports)
    const altered = changed.replace('expect(', 'skip(')
    expect(altered).not.toBe(changed)
    const tests = entry.tests.map((t) => (t.file === file ? { ...t, digest: fingerprint(altered) } : t))
    await expect(verifyProof(ourRepository, { ...entry, receipts, tests })).rejects.toThrow()
    const [accepted] = await Promise.allSettled([verifyProof(ourRepository, { ...entry, receipts })])
    results.push(accepted)
  }
  expect(results).toEqual(amendments.map(() => ({ status: 'fulfilled', value: undefined })))
})
