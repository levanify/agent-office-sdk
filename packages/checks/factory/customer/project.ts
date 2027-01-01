import { cp, mkdir, mkdtemp, readdir, readFile, realpath, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { Schema } from 'effect'
import { byDefault, giving } from '@office/core'
import { isThere } from '../closed/if-there.ts'
import { run } from '../closed/programs.ts'
import type { Compiler } from './compilers.ts'
import { mistakes, type Saved } from './guide.ts'

const Card = Schema.Struct({
  dependencies: byDefault(Schema.Record(Schema.String, Schema.String), {}),
  devDependencies: byDefault(Schema.Record(Schema.String, Schema.String), {}),
})
const strictest = { exactOptionalPropertyTypes: true, noUncheckedIndexedAccess: true, skipLibCheck: false }
const Settings = giving({ compilerOptions: giving({}) })

async function libraryFrom(repository: string, name: string): Promise<string> {
  const inside = (await readdir(join(repository, 'packages'))).map((part) => `packages/${part}`)
  for (const part of ['app', '', ...inside]) {
    const at = join(repository, part, 'node_modules', name)
    if (await isThere(at)) return realpath(at)
  }
  throw new Error(`The library ${name} is not on this computer, and nothing is downloaded here`)
}
export async function customerProject(repository: string, packages: string, guide: readonly Saved[]): Promise<string> {
  const folder = await mkdtemp(join(tmpdir(), 'office-customer-')),
    own = guide.find((file) => file.name === 'package.json'),
    settings = guide.find((file) => file.name === 'tsconfig.json')
  if (own === undefined || settings === undefined)
    throw new Error('The guide has no package.json or tsconfig.json to save')
  for (const { name, text } of guide) await writeFile(join(folder, name), text)
  const needs = new Set<string>(),
    add = (text: string): void => {
      const card = Schema.decodeUnknownSync(Card)(JSON.parse(text))
      for (const name of Object.keys({ ...card.dependencies, ...card.devDependencies }))
        if (!name.startsWith('@office/') && name !== 'typescript') needs.add(name)
    }
  add(own.text)
  for (const name of await readdir(packages)) {
    await cp(join(packages, name), join(folder, 'node_modules/@office', name), { recursive: true })
    add(await readFile(join(packages, name, 'package.json'), 'utf8'))
  }
  for (const name of needs) {
    const at = join(folder, 'node_modules', name)
    await mkdir(dirname(at), { recursive: true })
    await symlink(await libraryFrom(repository, name), at)
  }
  const { compilerOptions } = Schema.decodeUnknownSync(Settings)(JSON.parse(settings.text)),
    files = guide.map((file) => file.name).filter((name) => /\.tsx?$/.test(name))
  for (const { name, text } of mistakes) await writeFile(join(folder, name), text)
  for (const [name, options, only] of [
    ['as the guide says', {}, files],
    ['as strict as ours', strictest, files],
    ...mistakes.map((file) => [file.name, {}, [file.name]] as const),
  ] as const)
    await writeFile(
      join(folder, configOf(name)),
      JSON.stringify({ compilerOptions: { ...compilerOptions, ...options, noEmit: true }, files: only }),
    )
  return folder
}
const configOf = (name: string): string => `tsconfig.${name.replaceAll(/\W+/g, '-')}.json`
export interface Tried {
  readonly what: string
  readonly isGood: boolean
  readonly says: string
}
export async function tryCompiler(folder: string, { program }: Compiler): Promise<readonly Tried[]> {
  const compile = async (name: string): Promise<readonly string[]> => {
      const { code, out } = await run(process.execPath, [program, '-p', configOf(name), '--pretty', 'false'], {
        in: folder,
      })
      return code === 0 ? [] : out.trim().split('\n')
    },
    tried: Tried[] = []
  for (const name of ['as the guide says', 'as strict as ours']) {
    const said = await compile(name)
    tried.push({ what: `the code of the guide, ${name}`, isGood: said.length === 0, says: said.slice(0, 5).join('\n') })
  }
  for (const { name } of mistakes) {
    const said = await compile(name)
    tried.push({
      what: `${name} is refused in its own line`,
      isGood: said.length > 0 && said.filter((line) => /error TS/.test(line)).every((line) => line.startsWith(name)),
      says: said.slice(0, 3).join('\n'),
    })
  }
  return tried
}
