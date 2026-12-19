import { readFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { isThere } from './closed/if-there.ts'
import { compilersIn, wanted } from './customer/compilers.ts'
import { filesInGuide } from './customer/guide.ts'
import { customerProject, tryCompiler } from './customer/project.ts'

const repository = fileURLToPath(new URL('../../../', import.meta.url)), { values } = parseArgs({ options: { packages: { type: 'string', default: join(repository, 'packaging/dist/packages') } } }), say = (line: string): void => { process.stdout.write(`${line}\n`) }
if (!await isThere(values.packages)) { say(`Not decided. There are no packages in ${values.packages}. Make them first: pnpm --filter @office/app build, then node packaging/packages.mjs`); process.exit(2) }
const folder = await customerProject(repository, values.packages, filesInGuide(await readFile(join(repository, 'docs/guide/put-it-in-your-app.md'), 'utf8'))), compilers = await compilersIn(repository), counts = { bad: 0, missing: 0 }
try {
  for (const line of wanted) {
    const compiler = compilers.get(line)
    if (compiler === undefined) { counts.missing++; say(`not tried  TypeScript ${line}. It is not on this computer`); continue }
    for (const { what, isGood, says } of await tryCompiler(folder, compiler)) { if (!isGood) counts.bad++; say(`${isGood ? 'good     ' : 'BAD      '}  TypeScript ${compiler.version}, ${what}${isGood || says === '' ? '' : `\n${says}`}`) }
  }
} finally { await rm(folder, { recursive: true }) }
say(`\n${counts.bad} bad, ${counts.missing} versions not tried`)
process.exitCode = counts.bad > 0 ? 1 : counts.missing > 0 ? 2 : 0
