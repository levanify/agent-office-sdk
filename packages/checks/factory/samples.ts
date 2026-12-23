import { mkdir, stat } from 'node:fs/promises'
import { join } from 'node:path'
import { must, run } from './closed/programs.ts'

const samples: readonly (readonly [folder: string, repository: string, commit: string])[] = [
    ['apache-poi', 'https://github.com/apache/poi.git', '3069f50e36db917fa2e92bdf0e3f00b2717c7be4'],
    ['betteroffice', 'https://github.com/openooxml/betteroffice.git', 'a64d7344e308324e3fc778a6bf4ac61c382f68ed'],
    ['open-xml-sdk', 'https://github.com/dotnet/Open-XML-SDK.git', '431ab05cf160248cc3885a4a766026d4f8243792'],
    ['univer', 'https://github.com/dream-num/univer.git', '4f0d36c98f166eb21241f6430d6e54757ca4ae24'],
    [
      'univer-workspace',
      'https://github.com/dream-num/univer-workspace.git',
      'a4e6419def6e3b56a974db604505ac1f5322072b',
    ],
  ],
  officeFiles = ['xls', 'xlt', 'ppt', 'pot', 'pps', 'doc', 'dot'].flatMap((ending) => [
    `*.${ending}`,
    `*.${ending}[xmb]`,
  ])

await Promise.all(
  samples.map(async ([name, repository, commit]) => {
    const folder = join(process.cwd(), 'reference', name),
      there = await stat(join(folder, '.git')).catch(() => undefined),
      git = (...args: readonly string[]): Promise<string> => must('git', args, { in: folder })
    if (there !== undefined && (await run('git', ['rev-parse', '--verify', 'HEAD'], { in: folder })).code === 0) {
      process.stdout.write(`${name} is there already\n`)
      return
    }
    await mkdir(folder, { recursive: true })
    await git('init', '--quiet')
    await git('config', 'remote.origin.url', repository)
    await git('sparse-checkout', 'set', '--no-cone', ...officeFiles)
    await git('fetch', '--quiet', '--depth=1', '--filter=blob:none', 'origin', commit)
    await git('checkout', '--quiet', '--detach', commit)
    process.stdout.write(`${name} at ${commit}\n`)
  }),
)
