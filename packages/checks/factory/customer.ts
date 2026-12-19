import { readFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { removeCopy } from './closed/fresh-copy.ts'
import { compilersIn, wanted } from './customer/compilers.ts'
import { filesInGuide } from './customer/guide.ts'
import { packedClosed } from './customer/packed.ts'
import { customerProject, tryCompiler } from './customer/project.ts'

const repository = fileURLToPath(new URL('../../../', import.meta.url)), { values } = parseArgs({ options: { commit: { type: 'string', default: 'HEAD' } } }), say = (line: string): void => { process.stdout.write(`${line}\n`) }
async function tryPackages(packages: string): Promise<number> {
  const folder = await customerProject(repository, packages, filesInGuide(await readFile(join(repository, 'docs/guide/put-it-in-your-app.md'), 'utf8'))), compilers = await compilersIn(repository), counts = { bad: 0, missing: 0 }
  try {
    for (const line of wanted) {
      const compiler = compilers.get(line)
      if (compiler === undefined) { counts.missing++; say(`not tried  TypeScript ${line}. It is not on this computer`); continue }
      for (const { what, isGood, says } of await tryCompiler(folder, compiler)) { if (!isGood) counts.bad++; say(`${isGood ? 'good     ' : 'BAD      '}  TypeScript ${compiler.version}, ${what}${isGood || says === '' ? '' : `\n${says}`}`) }
    }
  } finally { await rm(folder, { recursive: true }) }
  say(`\n${counts.bad} bad, ${counts.missing} versions not tried`)
  return counts.bad > 0 ? 1 : counts.missing > 0 ? 2 : 0
}
const packed = await packedClosed(repository, values.commit)
if ('failed' in packed) { say(`BAD        The packages cannot be made from ${values.commit}: ${packed.failed}`); process.exitCode = 1 }
else try { process.exitCode = await tryPackages(packed.packages) } finally { await removeCopy(packed.place) }
