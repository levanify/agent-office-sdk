import { execFile } from 'node:child_process'
import { resolve } from 'node:path'
import { promisify } from 'node:util'

const run = promisify(execFile)
const image = 'agent-office-validate'
export async function validate(folder) {
  const { stdout } = await run(
    'docker',
    ['run', '--rm', '--network', 'none', '--memory', '4g', '-v', `${resolve(folder)}:/files:ro`, image],
    { maxBuffer: 512 * 1024 * 1024 },
  )
  return stdout
    .trim()
    .split('\n')
    .filter(Boolean)
    .map((line) => JSON.parse(line))
}
const placeOf = ({ rule, part, at }) => JSON.stringify([rule, part, at])
export function gained(after, before) {
  const had = new Map((before.faults ?? []).map((f) => [placeOf(f), f.count]))
  return (after.faults ?? []).filter((f) => f.count > (had.get(placeOf(f)) ?? 0))
}
if (process.argv[1]?.endsWith('valid.mjs')) {
  const [folder, original] = process.argv.slice(2)
  if (folder === undefined)
    throw new Error('Say which folder: node packages/checks/run/valid.mjs <folder> [folder with the originals]')
  const [after, before] = await Promise.all([validate(folder), original === undefined ? [] : validate(original)])
  const named = new Map(before.map((f) => [f.file, f]))
  let wrong = 0
  for (const file of after) {
    const faults = file.broken
      ? [{ rule: file.broken, count: 1, says: file.says }]
      : gained(file, named.get(file.file) ?? {})
    if (faults.length === 0) continue
    wrong++
    console.log(`${file.file}: ${faults.length} kinds of fault`)
    for (const f of faults.slice(0, 12))
      console.log(`   ${f.count} x ${f.rule} in ${f.part} ${f.where ?? ''}\n      ${f.says}`)
  }
  console.log(
    `valid: ${after.length} files, ${wrong} with ${original === undefined ? 'faults' : 'faults that the original did not have'}`,
  )
  process.exitCode = wrong === 0 ? 0 : 1
}
