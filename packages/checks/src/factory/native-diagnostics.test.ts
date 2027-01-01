import { cp, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { must, run } from '../../factory/closed/programs.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

const flags = ['--no-env-file', '--no-install']
const types = 'packages/checks/run/types.mjs'
const diagnostic = (text: string) => [...text.matchAll(/wrong\.ts\(\d+,\d+\): error TS\d+/g)].map((m) => m[0]).sort()

it('M07 rejects a misspelled compiler project and matches strict TypeScript diagnostics on every invalid line', async () => {
  const repo = await SmallRepository.make()
  try {
    for (const file of [types, 'package.json', 'tsconfig.base.json', 'effect.json'])
      await cp(join(ourRepository, file), join(repo.folder, file))
    await repo.put({
      'tsconfig.engine.json': JSON.stringify({ extends: './tsconfig.base.json', files: ['wrong.ts'] }),
      'wrong.ts': [
        'export const element: number = [1][8]',
        'export const missing: { value?: number } = { value: undefined }',
        'export function incomplete(x: boolean){if (x) return 1}',
        'export function implicit(x){ return x }',
        'export function unused(x: string){const neverRead = 1}',
        'export const name = (x: Record<string,string>) => x.name',
        'export const maybe: string = null',
        "import './absent.ts'",
        ...Array.from({ length: 55 }, (_, i) => 'export const a' + String(i) + ": number = 'wrong'"),
      ].join('\n'),
    })
    const invoke = (...args: readonly string[]) => run(process.execPath, [...flags, ...args], { in: repo.folder })
    const reference = await invoke('node_modules/typescript/bin/tsc', '-p', 'tsconfig.engine.json', '--pretty', 'false')
    const check = await invoke(types, 'engine')
    expect(diagnostic(reference.out).length).toBeGreaterThanOrEqual(64)
    expect(check.code).toBe(1)
    expect(diagnostic(check.out)).toEqual(diagnostic(reference.out))
    expect((await invoke(types, 'engin')).code).toBe(1)
  } finally {
    await repo.remove()
  }
})

it('M06 catches type-aware, React and cycle errors in the same run with both lint engines', async () => {
  const repo = await SmallRepository.make()
  try {
    for (const path of [
      'packages/checks/lint',
      'packages/checks/run/lint.mjs',
      '.oxlintrc.json',
      'tsconfig.base.json',
      'effect.json',
      'tsconfig.json',
    ])
      await cp(join(ourRepository, path), join(repo.folder, path), { recursive: true })
    const path = 'packages/react/src/workspace'
    await repo.put({
      'app/readme.md': '',
      'plugin/readme.md': '',
      [path + '/wrong.tsx']: [
        "import { useState, useRef } from 'react'",
        "import './cycle.ts'",
        'export function Wrong({visible}: {visible:boolean}) {',
        'const ref = useRef(0)',
        'if (visible) useState(1)',
        'return <div>{ref.current}</div>',
        '}',
        'Promise.resolve(1)',
        "export const x = JSON.parse('1')",
        ';[1].forEach(async () => {await Promise.resolve(1)})',
      ].join('\n'),
      [path + '/cycle.ts']: "import './wrong.tsx'",
    })
    const result = await run(process.execPath, [...flags, 'packages/checks/run/lint.mjs', path], { in: repo.folder })
    expect(result.code).toBe(1)
    expect(result.out).toContain('react(refs)')
    expect(result.out).toContain('typescript(no-misused-promises)')
    for (const rule of ['no-unsafe-assignment', 'no-floating-promises', 'rules-of-hooks', 'no-cycle'])
      expect(result.out.split('(' + rule + ')').length).toBeGreaterThanOrEqual(3)
  } finally {
    await repo.remove()
  }
}, 60_000)

it('M04 checks untracked and staged sources without writing and formats changes idempotently', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-format-'))
  try {
    await must('git', ['clone', '--quiet', '--shared', '--no-checkout', ourRepository, folder])
    const location = 'packages/checks/run/format.mjs'
    const path = join(folder, 'app/example.ts')
    const outside = join(folder, 'reference/example.ts')
    const code = 'export const x=1;\n'
    for (const name of ['packages/checks/run', 'app', 'reference']) await mkdir(join(folder, name), { recursive: true })
    await cp(join(ourRepository, location), join(folder, location))
    await writeFile(path, code)
    await writeFile(outside, code)
    const invoke = (...args: readonly string[]) => run(process.execPath, [...flags, location, ...args], { in: folder })
    expect((await invoke()).code).toBe(1)
    expect(await readFile(path, 'utf8')).toBe(code)
    await must('git', ['add', 'app/example.ts'], { in: folder })
    expect((await invoke()).code).toBe(1)
    expect((await invoke('--write', 'app')).code).toBe(0)
    expect((await invoke()).code).toBe(0)
    expect((await invoke('--write')).code).toBe(0)
    expect(await readFile(path, 'utf8')).toBe('export const x = 1\n')
    expect(await readFile(outside, 'utf8')).toBe(code)
    expect((await invoke('--write', '../')).code).toBe(1)
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
})
