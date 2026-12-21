import { describe, expect, it } from 'vitest'
import { must } from '../../factory/closed/programs.ts'
import { judgePaths, needsChrome } from '../../factory/gate/by-path.ts'
import type { ChangedFile } from '../../factory/gate/change.ts'
import { entriesFolder, protectedPlaces } from '../../factory/gate/protected.data.ts'
import { ourRepository } from './small-repository.ts'

const changed = (path: string, how: ChangedFile['how'] = 'changed'): ChangedFile => ({ path, how, plain: true })
const asked = (...files: readonly ChangedFile[]): string => judgePaths(files).findings.filter((f) => f.weight === 'person').map((f) => f.says).join('\n')

describe('the protected list', () => {
  it.each([
    ['.github/workflows/ci.yml', 'the factory itself'], ['docs/specs.md', 'a spec'], ['docs/capabilities.md', 'a spec'], ['packages/sheet/src/calculator/maths-cases.data.ts', 'an expected answer'], ['packages/checks/run/models.mjs', 'an expected answer'], ['packages/checks/src/server/test-office.ts', 'an expected answer'], ['vitest.config.ts', 'an expected answer'],
    ['packages/checks/lint/rules.mjs', 'a lint rule'], ['exceptions.json', 'a lint rule'], ['tsconfig.base.json', 'a lint rule'], ['.gitignore', 'a lint rule'], ['package.json', 'a library'], ['packages/sheet/package.json', 'a library'], ['pnpm-lock.yaml', 'a library'], ['bun.lock', 'a library'], ['bunfig.toml', 'a library'], ['packages/doc/bunfig.toml', 'a library'], ['app/bun.lockb', 'a library'],
    ['packages/checks/factory/gate/protected.data.ts', 'the factory itself'], ['packages/checks/factory/mistakes/kinds.data.ts', 'the factory itself'], ['packages/checks/src/contracts/compare.ts', 'an expected answer'],
  ])('M04 runs nothing and asks a person when %s changes', (path, what) => {
    expect(asked(changed(path))).toContain(`${path} is protected: ${what}`)
    expect(judgePaths([changed(path)]).mayRun).toBe(false)
  })
  it.each([
    ['packages/server/src/access/roles.ts', 'sign-in'], ['packages/server/src/actions/share.ts', 'sign-in'], ['packages/server/src/store/grant.ts', 'sign-in'], ['packages/server/src/access/limits.data.ts', 'a contract, or a limit'], ['packages/core/src/actions/fetch.ts', 'a contract, or a limit'], ['packages/sheet/src/public.ts', 'a contract, or a limit'], ['packages/server/migrations/002-files-and-folders.sql', 'a change to the database'],
  ])('M04 runs the checks, and still asks a person when %s changes', (path, what) => {
    expect(asked(changed(path))).toContain(what)
    expect(judgePaths([changed(path)]).mayRun).toBe(true)
  })
  it('M04 asks nobody about a repair in one package with a new case and its entry in the record', () => {
    expect(judgePaths([changed('packages/server/src/live/live-door.ts'), changed('packages/checks/src/server/another.test.ts', 'added'), changed('packages/checks/src/server/live.test.ts'), changed(`${entriesFolder}late-message.json`, 'added')])).toEqual({ findings: [], mayRun: true })
  })
  it('M04 asks about an entry in the record that changes or goes, because that would hide a second mistake', () => {
    for (const how of ['changed', 'removed'] as const) expect(asked(changed(`${entriesFolder}late-message.json`, how))).toContain('the factory itself')
  })
  it('M04 refuses code together with what judges it, and says how to split it', () => {
    const { findings, mayRun } = judgePaths([changed('packages/sheet/src/model/cell.ts'), changed('docs/specs.md')])
    expect([findings.filter((f) => f.weight === 'refuse').map((f) => f.says.includes('Hand in two changes')), mayRun]).toEqual([[true], false])
  })
  it('M04 says which files only Chrome can judge', () => { expect(needsChrome([changed('packages/sheet/src/editor/grid.tsx'), changed('packages/sheet/src/model/cell.ts'), changed('packages/sheet/src/editor/moves.test.ts')])).toEqual(['packages/sheet/src/editor/grid.tsx']) })
  it('M04 protects only places that exist, so that a file that moved is not forgotten', async () => {
    const files = (await must('git', ['ls-files', '--cached', '--others', '--exclude-standard'], { in: ourRepository })).split('\n')
    const idle = protectedPlaces.flatMap((place) => place.paths.filter((pattern) => !files.some((file) => pattern.test(file))).map(String))
    expect(idle).toEqual([String(/(^|\/)(node_modules|\.npmrc|\.pnpmfile\.cjs)(\/|$)/)])
  })
})
