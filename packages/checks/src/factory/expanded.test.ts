import { fixturesOf } from '../../factory/expanded/fixtures.ts'
import { describe, expect, it } from 'vitest'
import { assess, type Claim, type Inventory } from '../../factory/expanded/assess.ts'

const file = 'packages/sheet/src/calculate.test.ts', path = 'packages/sheet/src/calculate.ts', title = 'N07 calculates a return [cap:SH-42]', digest = 'a'.repeat(64)
const spec = { id: 'SH-42', parents: [], required: ['behavior', 'sdk', 'http', 'mcp'] } as const
const test = { file, title, digest, covers: ['behavior'] } as const
const claim: Claim = { id: spec.id, stage: 'partial', sources: [{ path, digest }], tests: [test], receipts: [] }
const fixture: Inventory = { specs: [spec], claims: [claim], files: new Map([[file, digest], [path, digest]]), changed: [path, file], titles: [{ file, title }], ran: [{ file, title, state: 'passed' }] }
const audit = (patch: Partial<Inventory>) => assess({ ...fixture, ...patch })
const problems = (patch: Partial<Inventory>): string => audit(patch).errors.join(' ')

describe('expanded release proof', () => {
  it('M04 allows an explicit backlog through development and keeps it out of a release', () => {
    const result = audit({ claims: [], changed: [], titles: [] , ran: [] })
    expect(result.errors).toEqual([])
    expect(result.open).toEqual(['SH-42'])
    expect(audit({}).open).toEqual(['SH-42'])
  })
  it('M04 refuses an unknown capability in a passing test, a missing parent and duplicate specs', () => {
    expect(problems({ specs: [] })).toContain('SH-42')
    expect(problems({ specs: [{ ...spec, parents: ['ABSENT'] }] })).toContain('ABSENT')
    expect(problems({ specs: [spec, spec] })).toContain('duplicate')
    expect(problems({ titles: [{ file, title: 'N07 computes [cap:UNKNOWN]' }] })).toContain('UNKNOWN')
  })
  it('M04 refuses unlinked changes, empty implementations and stale or missing tests', () => {
    expect(problems({ claims: [] })).toContain(path)
    expect(problems({ claims: [{ ...claim, tests: [] }] })).toContain('behavior')
    expect(problems({ titles: [] })).toContain(file)
    expect(problems({ files: new Map([[file, digest], [path, 'changed']]) })).toContain(path)
    expect(problems({ files: new Map([[file, 'changed'], [path, digest]]) })).toContain(file)
  })
  it('M04 requires evidence on each transport and a genuine first failure', () => {
    const result = problems({ claims: [{ ...claim, stage: 'implemented' }] })
    for (const name of ['sdk', 'http', 'mcp', 'red']) expect(result).toContain(name)
  })
  it('M04 rejects a skipped, failed, ambiguous or undiscovered linked test even in partial work', () => {
    for (const state of ['failed', 'did not run'] as const) expect(problems({ ran: [{ file, title, state }] })).toContain(title)
    expect(problems({ ran: [] })).toContain(title)
    expect(problems({ ran: [...fixture.ran ?? [], ...fixture.ran ?? []] })).toContain(title)
  })
  it('M04 never promotes an incomplete descendant or a cycle', () => {
    const child = { ...spec, id: 'FN-IRR', parents: ['SH-42'] }
    expect(audit({ specs: [spec, child] }).open).toEqual(['SH-42', 'FN-IRR'])
    expect(problems({ specs: [{ ...spec, parents: ['FN-IRR'] }, child] })).toContain('cycle')
  })
})

it('M04 resolves named formula cases only against the corresponding function and exact runtime title', () => {
  const template = 'N05 works out ${name} in a file as LibreOffice does'
  const actual = template.replace('${name}', 'ODDFPRICE')
  const id = 'FN-ODDFPRICE'
  const input = { specs: [{ ...spec, id }], claims: [{ ...claim, id, tests: [{ ...test, title: actual }] }], titles: [{ file, title: template }], ran: [{ file, title: actual, state: 'passed' }] } as const
  expect(problems(input)).toBe('')
  const short = template.replace('${name}', 'N')
  expect(problems({ ...input, specs: [{ ...spec, id: 'FN-N' }], claims: [{ ...claim, id: 'FN-N', tests: [{ ...test, title: short }] }], ran: [{ file, title: short, state: 'passed' }] })).toBe('')
  expect(problems({ ...input, claims: [{ ...claim, id, tests: [{ ...test, title: actual.replace('ODDFPRICE', 'ODDFYIELD') }] }] })).toContain(file)
})

it('M04 requires the exact numeric variant of a parameterized trace test to execute', () => {
  const sample = 'L05 reaches the uncited input at depth 61'
  const linked = { ...claim, tests: [{ ...test, title: sample }] }
  const input = { claims: [linked], titles: [{ file, title: sample.replace('61', '%i') }], ran: [{ file, title: sample, state: 'passed' }] } as const
  expect(problems(input)).toBe('')
  expect(problems({ ...input, ran: [{ file, title: sample.replace('61', '60'), state: 'passed' }] })).toContain(sample)
})

it('M04 refuses skipped and failed legacy results without requiring historical work to claim completion', () => {
  const old = { file, title: 'N07 original check' }
  const titles = [...fixture.titles, old]
  for (const state of ['did not run', 'failed'] as const) {
    expect(problems({ titles, ran: [...fixture.ran ?? [], { ...old, state }] })).toContain(old.title)
  }
  expect(audit({ titles, ran: [...fixture.ran ?? [], { ...old, state: 'passed' }] }).errors).toEqual([])
  expect(audit({ titles, ran: undefined }).errors).toEqual([])
})

it('M04 rejects a broken second reference in discovered and executed titles even with a matching claim', async () => {
  const { changeErrors } = await import('../../factory/expanded/verify.ts')
  const known = new Set([spec.id])
  for (const suffix of ['[cap:UNKNOWN', '[cap:]', '[CAP:SH-42]', '[cap:SH-42]', '[cap SH-42]']) {
    const one = { ...test, title: title + ' ' + suffix }
    const claims = [{ ...claim, tests: [one] }]
    expect(problems({ claims, titles: [one], ran: undefined }), suffix).toContain('malformed')
    expect(problems({ claims, titles: [one], ran: [{ ...one, state: 'passed' }] }), suffix).toContain('malformed')
    expect(changeErrors(known, [], [one]).join(' '), suffix).toContain('malformed')
  }
  const other = { ...spec, id: 'SH-43' }
  const one = { ...test, title: title + ' [cap:SH-43]' }
  const claims = [spec, other].map(({ id }) => ({ ...claim, id, tests: [one] }))
  expect(audit({ claims, specs: [spec, other], titles: [one], ran: [{ ...one, state: 'passed' }] }).errors).toEqual([])
})

it('M04 binds a changed harness to the exact behavioral case that imports it', async () => {
  const helper = 'packages/checks/src/beside-chat/site.ts', linked = 'packages/checks/src/beside-chat/selection-save.test.ts'
  const item = { file: linked, title, digest, covers: ['behavior'], fixtures: [{ path: helper, digest }] } as const
  const check = async (support: string, text: string, hash: string): Promise<string> => {
    const row = { ...item, fixtures: [{ path: support, digest: hash }] }
    return problems({
      files: new Map([[linked, digest], [path, digest], [support, digest]]), changed: [linked, support],
      claims: [{ ...claim, tests: [row] }], titles: [row], ran: [{ ...row, state: 'passed' }], harness: new Map([[linked, await fixturesOf(linked, text)]]),
    })
  }
  const source = "import { Site } from './site.ts'"
  expect(await check(helper, source, digest)).toBe('')
  expect(await check(helper, source, 'b'.repeat(64))).toContain(helper)
  for (const text of ['', "import type { Site } from './site.ts'", "import { type Site } from './site.ts'", JSON.stringify(source)]) expect(await check(helper, text, digest)).toContain(helper)
  for (const name of ['packages/checks/src/beside-chat/another.test.ts', 'packages/checks/src/beside-chat/../../../server/src/access.ts', 'packages/sheet/src/model/row.ts']) expect(await check(name, source, digest)).toContain(name)
})

it('M04 binds directly imported Office comparison data and same-directory case builders without permitting production code as fixtures', async () => {
  const check = async (directory: string, module: string, type = ''): Promise<string> => {
    const linked = directory + '/example.test.ts', support = directory + '/' + module
    const row = { ...test, file: linked, fixtures: [{ path: support, digest }] }
    return problems({
      files: new Map([[linked, digest], [path, digest], [support, digest]]), changed: [linked, support],
      claims: [{ ...claim, tests: [row] }], titles: [row], ran: [{ ...row, state: 'passed' }],
      harness: new Map([[linked, await fixturesOf(linked, 'import ' + type + "{ Example } from './" + module + "'")]]),
    })
  }
  const directory = 'packages/pdf/src/file'
  expect(await check(directory, 'physical-page.cases.ts')).toBe('')
  expect(await check('packages/checks/src/server', 'native-counts.data.ts')).toBe('')
  for (const module of ['page.ts', 'page.data.ts', 'page.test.ts', '../other/page.cases.ts']) expect(await check(directory, module)).toContain(module)
  expect(await check(directory, 'page.cases.ts', 'type ')).toContain('page.cases.ts')
  expect(await check('packages/checks/src/server', 'page.test.ts')).toContain('page.test.ts')
})
