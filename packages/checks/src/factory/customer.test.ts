import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { compilersIn } from '../../factory/customer/compilers.ts'
import { filesInGuide, mistakes } from '../../factory/customer/guide.ts'
import { customerProject, tryCompiler, type Tried } from '../../factory/customer/project.ts'
import { ourRepository } from './small-repository.ts'

const server = 'export declare function startServer(from: { address: string }): Promise<{ address: string }>\n',
  react =
    "export declare function ArtifactCard(props: { id: string; kind: 'spreadsheet' | 'deck'; title: string }): null\n"
const guide = [
  {
    name: 'package.json',
    text: '{ "type": "module", "dependencies": { "react": "19.3.1" }, "devDependencies": { "@types/node": "26.6.12", "@types/react": "19.3.4" } }',
  },
  {
    name: 'tsconfig.json',
    text: '{ "compilerOptions": { "target": "es2023", "lib": ["es2023", "dom"], "module": "nodenext", "jsx": "react-jsx", "strict": true, "noEmit": true, "types": ["node"] } }',
  },
  {
    name: 'office.ts',
    text: "import { startServer } from '@office/server'\n\nexport const { address } = await startServer({ address: 'http://localhost:4200' })\n",
  },
]

describe('our types, as a customer compiles them', () => {
  let packages: string
  beforeAll(async () => {
    packages = await mkdtemp(join(tmpdir(), 'packages-'))
  })
  afterAll(async () => {
    await rm(packages, { recursive: true })
  })
  const put = async (name: string, types: string): Promise<void> => {
    await mkdir(join(packages, name), { recursive: true })
    await writeFile(
      join(packages, name, 'package.json'),
      JSON.stringify({
        name: `@office/${name}`,
        type: 'module',
        exports: { '.': { types: './public.d.ts', default: './public.js' } },
      }),
    )
    await writeFile(join(packages, name, 'public.d.ts'), types)
  }
  const tried = async (types: string): Promise<readonly Tried[]> => {
    await put('server', types)
    await put('react', react)
    const compiler = (await compilersIn(ourRepository)).get('7.1'),
      folder = await customerProject(ourRepository, packages, guide)
    try {
      return compiler === undefined ? [] : await tryCompiler(folder, compiler)
    } finally {
      await rm(folder, { recursive: true })
    }
  }

  it('C09 takes the files from the guide itself, so the guide and the check cannot differ', async () => {
    const names = filesInGuide(await readFile(join(ourRepository, 'docs/guide/put-it-in-your-app.md'), 'utf8')).map(
      (file) => file.name,
    )
    expect(names).toEqual(expect.arrayContaining(['package.json', 'tsconfig.json', 'office.ts', 'page.tsx']))
    expect(names.filter((name) => mistakes.some((mistake) => mistake.name === name))).toEqual([])
  })
  it('C09 lets right code compile, and refuses each mistake', async () => {
    expect((await tried(server)).filter((one) => !one.isGood)).toEqual([])
  }, 120_000)
  it('C09 notices types that take anything, and types with a mistake of our own', async () => {
    const loose = await tried('export declare function startServer(from: unknown): Promise<{ address: string }>\n'),
      broken = await tried(`${server}export declare const other: Missing\n`)
    expect(loose.filter((one) => !one.isGood).map((one) => one.what)).toEqual([
      'wrong-server.ts is refused in its own line',
    ])
    expect(broken.filter((one) => !one.isGood).map((one) => one.what)).toContain(
      'the code of the guide, as strict as ours',
    )
  }, 120_000)
})
