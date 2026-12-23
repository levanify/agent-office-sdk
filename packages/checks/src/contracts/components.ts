import { spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../../', import.meta.url)),
  react = join(root, 'packages/react'),
  entry = 'public.d.ts'
const inScratch = <T>(work: (folder: string) => T): T => {
  const home = join(react, 'node_modules/.contract')
  mkdirSync(home, { recursive: true })
  const folder = mkdtempSync(join(home, 'c-'))
  try {
    return work(folder)
  } finally {
    rmSync(folder, { recursive: true, force: true })
  }
}
function compile(folder: string, include: readonly string[], options: Readonly<Record<string, unknown>>): string {
  const project = join(folder, 'tsconfig.json')
  writeFileSync(
    project,
    JSON.stringify({
      extends: join(root, 'tsconfig.browser.json'),
      compilerOptions: { ...options, noUnusedLocals: false, noUnusedParameters: false },
      include,
      exclude: [],
    }),
  )
  const ran = spawnSync(
    process.execPath,
    [join(root, 'node_modules/typescript/bin/tsc'), '-p', project, '--pretty', 'false'],
    { cwd: root, encoding: 'utf8' },
  )
  return ran.stdout + ran.stderr
}
const plain = (text: string): string => text.replaceAll(/^\s*#private;\n/gm, '')
const neighbours = (text: string): readonly string[] =>
  [...text.matchAll(/(?:from|import\()\s*['"](\.[^'"]+)['"]/g)].flatMap((m) => (m[1] === undefined ? [] : [m[1]]))

export const componentsNow = (): Readonly<Record<string, string>> =>
  inScratch((folder) => {
    const said = compile(folder, [join(react, 'src/public.ts'), join(react, 'src/**/*.d.ts')], {
        noEmit: false,
        declaration: true,
        emitDeclarationOnly: true,
        outDir: join(folder, 'out'),
        rootDir: root,
      }),
      from = join(folder, 'out/packages/react/src'),
      found = new Map<string, string>(),
      next = [entry]
    for (let path = next.pop(); path !== undefined; path = next.pop()) {
      if (found.has(path)) continue
      const file = join(from, path)
      if (!existsSync(file)) {
        if (path === entry)
          throw new Error(`The types of the React components could not be made: ${said.slice(0, 2_000)}`)
        continue
      }
      const text = plain(readFileSync(file, 'utf8'))
      found.set(path, text)
      next.push(...neighbours(text).map((n) => join(dirname(path), n.replace(/\.tsx?$/, '.d.ts'))))
    }
    return Object.fromEntries([...found].toSorted(([a], [b]) => (a < b ? -1 : 1)))
  })

const exported = (text: string): readonly { readonly name: string; readonly isType: boolean }[] =>
  [...text.matchAll(/export (type )?\{([^}]*)\}/g)].flatMap(([, type, names = '']) =>
    names
      .split(',')
      .map((n) => n.trim())
      .filter((n) => n !== '')
      .map((n) => ({
        name: n.replace(/^type /, '').replace(/^.* as /, ''),
        isType: type !== undefined || n.startsWith('type '),
      })),
  )
const connection = 'connection/connection.d.ts'
function connectionBroken(folder: string, was: Readonly<Record<string, string>>): readonly string[] {
  const members = [
    ...(was[connection]?.split('export declare class Connection')[1] ?? '').matchAll(
      /^ {4}(?:readonly |get )?(\w+)(?=[:(<])/gm,
    ),
  ].flatMap(([, name = '']) => (name === 'constructor' ? [] : [name]))
  if (members.length === 0) return []
  const checks = [
    { name: 'Connection as a whole, taken from an application', line: 'export const whole = (x: Was): Is => x' },
    ...members.flatMap((name) => [
      {
        name: `Connection.${name}, given to an application`,
        line: `export const gives_${name} = (x: Is['${name}']): Was['${name}'] => x`,
      },
      {
        name: `Connection.${name}, taken from an application`,
        line: `export const takes_${name} = (x: Was['${name}']): Is['${name}'] => x`,
      },
    ]),
  ]
  writeFileSync(
    join(folder, 'members.ts'),
    [
      "import type { Connection as Was } from './was/connection/connection.ts'",
      "import type { Connection as Is } from './is/connection/connection.ts'",
      ...checks.map(({ line }) => line),
    ].join('\n'),
  )
  const lines = compile(folder, [join(folder, 'members.ts'), join(react, 'src/**/*.d.ts')], {
    allowImportingTsExtensions: true,
    noErrorTruncation: true,
  }).split('\n')
  return lines.flatMap((line, i) => {
    const at = /members\.ts\((\d+),/.exec(line)?.[1],
      check = at === undefined ? undefined : checks[Number(at) - 3],
      rest = lines.slice(i + 1),
      end = rest.findIndex((l) => !l.startsWith(' '))
    return check === undefined
      ? []
      : [
          `${check.name}: ${[line.replace(/^.*error TS\d+: /, ''), ...rest.slice(0, end === -1 ? undefined : end).map((l) => l.trim())].join(' ').replaceAll(/import\("[^"]*"\)\./g, '')}`,
        ]
  })
}
export function componentsBroken(
  was: Readonly<Record<string, string>>,
  is: Readonly<Record<string, string>>,
): readonly string[] {
  if (JSON.stringify(was) === JSON.stringify(is)) return []
  const before = exported(was[entry] ?? ''),
    after = new Set(exported(is[entry] ?? '').map((e) => e.name)),
    gone = before.filter((e) => !after.has(e.name)).map((e) => `${e.name} is gone`)
  return inScratch((folder) => {
    for (const [side, files] of [
      ['was', was],
      ['is', is],
    ] as const)
      for (const [path, text] of Object.entries(files)) {
        const file = join(folder, side, path)
        mkdirSync(dirname(file), { recursive: true })
        writeFileSync(file, text)
      }
    const still = before.filter((e) => after.has(e.name))
    writeFileSync(
      join(folder, 'uses.ts'),
      [
        "import * as Was from './was/public.ts'",
        "import * as Is from './is/public.ts'",
        ...still.map((e, i) =>
          e.isType
            ? e.name.endsWith('Props')
              ? `export const c${i} = (x: Was.${e.name}): Is.${e.name} => x`
              : `export const c${i} = (x: Is.${e.name}): Was.${e.name} => x`
            : `export const c${i}: typeof Was.${e.name} = Is.${e.name}`,
        ),
      ].join('\n'),
    )
    const lines = compile(folder, [join(folder, 'uses.ts'), join(react, 'src/**/*.d.ts')], {
      allowImportingTsExtensions: true,
    }).split('\n')
    const broken = lines.flatMap((line, i) => {
      const at = /uses\.ts\((\d+),/.exec(line)?.[1],
        e = at === undefined ? undefined : still[Number(at) - 3]
      return e === undefined
        ? []
        : [
            `${e.name}: ${[
              line.replace(/^.*error TS\d+: /, ''),
              ...lines
                .slice(i + 1, i + 4)
                .filter((l) => l.startsWith(' '))
                .map((l) => l.trim()),
            ].join(' ')}`,
          ]
    })
    const others = lines.filter((line) => line.includes('error') && !line.includes('uses.ts('))
    return [
      ...gone,
      ...broken,
      ...(broken.length === 0 ? [] : connectionBroken(folder, was)),
      ...(broken.length === 0 && others.length > 0 ? [`Nobody can tell: ${others.slice(0, 3).join(' ')}`] : []),
    ]
  })
}
