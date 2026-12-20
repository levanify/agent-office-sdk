import { expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { SmallRepository } from './small-repository.ts'

const id = 'SH-01', run = 'local', fixture = 'read-only workbook'
const file = 'packages/checks/src/server/read.test.ts', digest = fingerprint('test revision')
const path = 'docs/coverage/evidence/results.json', receipt = 'docs/coverage/evidence/receipt.json'
const tests = [
  { file, digest, title: 'M04 workbook client', covers: ['sdk'] },
  { file, digest, title: 'M04 published transports', covers: ['http', 'mcp'] },
  { file, digest, title: 'M04 load', covers: ['performance'] },
] as const

async function measured(kind: 'integration' | 'performance', check: (submit: (rows: readonly unknown[], extra?: object) => Promise<void>) => Promise<void>) {
  const repo = await SmallRepository.make()
  try {
    const build = await repo.commit({ [file]: 'test revision' }, 'measured test')
    const identity = { id, kind, build, run, fixture }
    await check(async (rows, extra) => {
      const body = JSON.stringify({ ...identity, rows, ...extra }), summary = rows.length + ' matched'
      const report = JSON.stringify({ ...identity, expected: summary, actual: summary, client: 'test', scope: 'local', provider: 'harness', path, digest: fingerprint(body) })
      await repo.put({ [path]: body, [receipt]: report })
      await verifyProof(repo.folder, { id, tests, sources: [], stage: 'partial', receipts: [{ kind, report: { path: receipt, digest: fingerprint(report) } }] })
    })
  } finally {
    await repo.remove()
  }
}

const denial = { refused: 'denied' }
const read = { file, operation: 'edit', expected: denial, actual: denial, title: tests[1].title }
const sdk = { ...read, surface: 'sdk', title: tests[0].title }, http = { ...read, surface: 'http' }, mcp = { ...read, surface: 'mcp' }

it('M04 checks the results of every transport against the same reference', async () => {
  await measured('integration', async (submit) => {
    await submit([sdk, http, mcp])
    await expect(submit([sdk, http, { ...mcp, actual: { saved: true } }])).rejects.toThrow(/mismatch/)
    await expect(submit([sdk, http, { ...mcp, expected: true, actual: true }])).rejects.toThrow(/reference/)
    await expect(submit([sdk, http, { ...mcp, operation: 'fetch' }])).rejects.toThrow(/missing/)
  })
})

it('M04 refuses absent, repeated or unlinked transport observations and unrelated runs', async () => {
  await measured('integration', async (submit) => {
    await expect(submit([sdk, http])).rejects.toThrow(/missing/)
    await expect(submit([sdk, sdk, http, mcp])).rejects.toThrow(/duplicate/)
    await expect(submit([sdk, http, { ...mcp, title: sdk.title }])).rejects.toThrow(/unlinked/)
    await expect(submit([sdk, http, mcp], { run: 'other' })).rejects.toThrow(/wrong/)
    await expect(submit([sdk, http, mcp], { rows: [] })).rejects.toThrow()
  })
})

function metric(metric: string, count: number, value: number) {
  return { file, title: tests[2].title, metric, samples: Array.from({ length: count }, () => value) }
}

it('M04 computes strict service p95 from unsorted observations and rejects fabricated budgets', async () => {
  await measured('performance', async (submit) => {
    const edit = metric('cellEditMs', 100, 49), peers = metric('fanOut50Ms', 100, 149)
    edit.samples.fill(51, 0, 5)
    await submit([edit, peers])
    edit.samples[5] = 50
    await expect(submit([edit, peers])).rejects.toThrow(/budget/)
    await expect(submit([metric('fanOut50Ms', 100, 150)])).rejects.toThrow(/budget/)
    await expect(submit([metric('cellEditMs', 99, 1)])).rejects.toThrow(/samples/)
    await expect(submit([peers, peers])).rejects.toThrow(/duplicate/)
    await expect(submit([{ ...peers, budget: 200 }])).rejects.toThrow()
    await expect(submit([metric('different', 100, 0)])).rejects.toThrow()
  })
})

it('M04 requires all normal scrolling frames and rejects even one drop', async () => {
  await measured('performance', async (submit) => {
    const frames = metric('normalScrollDropped', 300, 0)
    await submit([frames])
    frames.samples[299] = 1
    await expect(submit([frames])).rejects.toThrow(/budget/)
    await expect(submit([metric('normalScrollDropped', 299, 0)])).rejects.toThrow(/samples/)
    await expect(submit([metric('normalScrollDropped', 300, -1)])).rejects.toThrow()
  })
})
