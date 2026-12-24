import { execFileSync } from 'node:child_process'
import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { z } from 'zod'
import { record } from './expanded/assess.ts'
import { fingerprint, scopeAt } from './expanded/catalog.ts'
import { exemptions, readExempt, refreshed } from './expanded/exempt.ts'
import { movedOutAt } from './expanded/moved-out.ts'
import { baselineAt, filesAgainst } from './expanded/verify.ts'

const repository = fileURLToPath(new URL('../../../', import.meta.url)),
  write = process.argv.includes('--write'),
  name = 'exempt-from-proof.json',
  path = join(repository, 'docs/coverage', name),
  locks = join(repository, 'packages/checks/factory/expanded/catalog-digests.data.ts')
const say = (line: string): boolean => process.stdout.write(line + '\n')
const open = execFileSync('git', ['status', '--porcelain'], { cwd: repository, encoding: 'utf8' }).trim()
if (write && open !== '') throw new Error('Commit everything first. The list is fixed for one exact commit')

const text = await readFile(path, 'utf8'),
  listed = readExempt(text),
  before = {
    ...listed,
    moved: await Promise.all(
      listed.moved.map(async (one) => ({
        ...one,
        nowDigest: fingerprint(await readFile(join(repository, one.now), 'utf8')),
      })),
    ),
  },
  claims = z.array(record).parse(JSON.parse(await readFile(join(repository, 'docs/coverage/claims.json'), 'utf8'))),
  seen = {
    ...(await filesAgainst(repository, await baselineAt(repository), before.moved, await movedOutAt(repository))),
    claims,
    known: new Set((await scopeAt(repository)).map(({ id }) => id)),
  }
const after = readExempt(JSON.stringify(refreshed(before, seen))),
  kept = new Map(after.files.map((one) => [one.path, one.digest]))
for (const { id } of before.firstFailure)
  if (!after.firstFailure.some((one) => one.id === id)) say('off the list, it has a first failure: ' + id)
for (const one of before.files)
  if (!kept.has(one.path)) say('off the list, it is linked, unchanged or gone: ' + one.path)
  else if (kept.get(one.path) !== one.digest) say('changed since the list was last fixed: ' + one.path)
const { errors } = exemptions(after, seen)
for (const error of errors) say('wrong: ' + error)
say(
  `${after.firstFailure.length} claims of at most 27, ${after.files.length + after.moved.length} files of at most 200`,
)
if (errors.length > 0) process.exitCode = 1
else if (write) {
  const next = JSON.stringify(after, undefined, 2) + '\n',
    pins = await readFile(locks, 'utf8')
  await writeFile(path, next)
  await writeFile(locks, pins.replace(new RegExp(`('${name}': ')[a-f0-9]{64}'`), `$1${fingerprint(next)}'`))
}
