import { spawnSync } from 'node:child_process'
import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { Schema } from 'effect'
import { record } from './expanded/assess.ts'
import { fingerprint, original, scopeAt } from './expanded/catalog.ts'
import { changedSince, exemptions, readExempt, refreshed } from './expanded/exempt.ts'
import { movedOutAt } from './expanded/moved-out.ts'
import { correctionsAt, doubted, provenWith, renewedClaims } from './expanded/renewed.ts'
import { baselineAt, filesAgainst } from './expanded/verify.ts'

const { values } = parseArgs({ options: { 'still-holds': { type: 'string', multiple: true, default: [] } } }),
  holds = new Set(values['still-holds']),
  repository = fileURLToPath(new URL('../../../', import.meta.url)),
  records = join(repository, 'docs/coverage'),
  locks = join(repository, 'packages/checks/factory/expanded/catalog-digests.data.ts')
const say = (line: string): boolean => process.stdout.write(line + '\n')
function stop(line: string): never {
  process.stderr.write(line + '\nNothing was written.\n')
  process.exit(1)
}

async function renew(): Promise<void> {
  const listed = readExempt(await original(repository, 'exempt-from-proof.json')),
    exempt = {
      ...listed,
      moved: await Promise.all(
        listed.moved.map(async (one) => ({
          ...one,
          nowDigest: fingerprint(await readFile(join(repository, one.now), 'utf8')),
        })),
      ),
    },
    out = await movedOutAt(repository),
    { files, before, changed } = await filesAgainst(repository, await baselineAt(repository), exempt.moved, out)
  const claimsPath = join(records, 'claims.json'),
    { text, was } = renewedClaims(await readFile(claimsPath, 'utf8'), files),
    claims = Schema.decodeUnknownSync(Schema.Array(record))(JSON.parse(text)),
    older = await doubted({ repository, claims, corrected: await correctionsAt(repository), out, files, was })

  const ended = changedSince(exempt, { claims, files }),
    open = older.paths.filter((path) => !holds.has(path)),
    openEnded = ended.filter((name) => !holds.has(name)),
    needless = [...holds].filter((name) => !older.paths.includes(name) && !ended.includes(name)),
    everyHold = [...older.paths, ...ended].map((name) => '--still-holds ' + name).join(' ')
  if (needless.length > 0) stop('No measurement asks about ' + needless.join(', ') + '. Leave it out.')
  if (openEnded.length > 0)
    stop(
      [
        'These are exempt only because the move to Effect changed them, and they have changed again since:',
        ...openEnded.map((name) => '  ' + name),
        'Record a first failure for a feature, and link a file to the feature that it serves, as docs/coverage/standard.md says.',
        'If the new change cannot alter what it does either, run this, and say why in the pull request:',
        '  bun run evidence:renew ' + everyHold,
      ].join('\n'),
    )
  if (open.length > 0)
    stop(
      [
        'These files changed after they were measured, or after their first failure was recorded:',
        ...open.map((path) => `  ${path} (${provenWith(claims, path).join(', ')})`),
        'Somebody has to judge this. Read your change beside the evidence of these features in docs/coverage/claims.json.',
        'If it cannot alter what was measured, run this, and say why in the pull request:',
        '  bun run evidence:renew ' + everyHold,
        'If it can, measure again as docs/coverage/standard.md says.',
      ].join('\n'),
    )

  const seen = { files, before, changed, claims, known: new Set((await scopeAt(repository)).map(({ id }) => id)) },
    after = readExempt(JSON.stringify(refreshed(exempt, seen))),
    kept = new Map(after.files.map((one) => [one.path, one.digest])),
    { errors } = exemptions(after, seen)
  if (errors.length > 0) stop(errors.join('\n'))

  for (const path of was.keys()) say('renewed in claims.json: ' + path)
  for (const path of older.paths) say('its older measurements still hold, as you said: ' + path)
  for (const name of ended) say('changed and still exempt, as you said: ' + name)
  for (const { id } of listed.firstFailure)
    if (!after.firstFailure.some((one) => one.id === id)) say('no longer exempt, it has a first failure: ' + id)
  for (const one of listed.files)
    if (!kept.has(one.path)) say('no longer exempt, it is linked, unchanged or gone: ' + one.path)
    else if (kept.get(one.path) !== one.digest && !ended.includes(one.path))
      say('changed and still exempt, for the same reason: ' + one.path)

  let pins = await readFile(locks, 'utf8')
  await writeFile(claimsPath, text)
  for (const [name, value] of Object.entries({ 'exempt-from-proof.json': after, 'moved-out.json': older.out })) {
    const next = JSON.stringify(value, undefined, 2) + '\n'
    pins = pins.replace(new RegExp(`('${name}': ')[a-f0-9]{64}'`), `$1${fingerprint(next)}'`)
    await writeFile(join(records, name), next)
  }
  await writeFile(locks, pins)

  if (was.size === 0) say('nothing to renew in claims.json')
  say('Now the check itself:')
  const check = spawnSync(
    process.execPath,
    ['--no-env-file', '--no-install', join(repository, 'packages/checks/factory/expanded.ts')],
    { cwd: repository, encoding: 'utf8', stdio: ['ignore', 'pipe', 'inherit'] },
  )
  say(check.stdout.trim().split('\n').at(-1) ?? '')
  process.exitCode = check.status ?? 1
}
try {
  await renew()
} catch (error) {
  stop(error instanceof Error ? error.message : String(error))
}
