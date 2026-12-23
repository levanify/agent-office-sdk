import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { baseline, missingCases } from '../runtime/inventory.ts'
import { inventoryOf } from '../runtime/junit.ts'
import { codeNow, runAll } from './all-tests.ts'
import { joinRuns, runBehind } from './beta-run.ts'
import { betaReport, readBeta } from './beta.ts'
import { betaFeatures, claimsAt, officeComparisons } from './beta-scope.ts'

interface Asked {
  readonly run: boolean
  readonly workers: number
  readonly all: boolean
  readonly parts?: string | undefined
  readonly speedParts?: string | undefined
}
export async function readyBeta(
  repository: string,
  { run, workers, all, parts, speedParts }: Asked,
  say: (line: string) => void,
): Promise<boolean> {
  const expected = await baseline(repository)
  if (run) say('Test run: ' + (await runAll(repository, workers, expected)))
  if (parts !== undefined) say('Joined the full run of ' + (await joinRuns(repository, parts, 'release')))
  if (speedParts !== undefined) say('Joined the speed run of ' + (await joinRuns(repository, speedParts, 'speed')))
  const decision = readBeta(await readFile(join(repository, 'docs/coverage/beta-proof.json'), 'utf8')),
    features = await betaFeatures(repository),
    claims = (await claimsAt(repository)).filter(({ id }) => features.includes(id)),
    code = await codeNow(repository),
    full = await runBehind(repository, code, 'release'),
    lost = full === undefined ? [] : missingCases(expected, inventoryOf(full.tests))
  const { errors, proven, exempt, missing, ready } = betaReport(decision, {
    features,
    claims,
    ran: full?.tests,
    speed: (await runBehind(repository, code, 'speed'))?.tests,
    office: await officeComparisons(repository, claims, (error) => {
      say('An Office comparison does not count: ' + String(error))
    }),
  })
  say(
    `Beta of Sheets, Documents and Decks: ${features.length} features on ${code.commit.slice(0, 7)}${code.isClean ? '' : ' with changes that are not committed'}`,
  )
  if (full !== undefined) say(`Tests ran on ${full.commit.slice(0, 7)}`)
  for (const [file = '', ...path] of lost) say(`  did not run  ${path.join(' > ')} in ${file}`)
  for (const one of full?.tests ?? []) if (one.state !== 'passed') say(`  ${one.state}  "${one.title}" in ${one.file}`)
  for (const error of errors) say('The beta decision is wrong: ' + error)
  for (const { id, proof, why } of missing) say(`  missing  ${id}  ${proof}. ${why}`)
  if (all) for (const { id, proof, why } of exempt) say(`  exempt  ${id}  ${proof}. ${why}`)
  if (all) for (const { id, proof } of proven) say(`  proven  ${id}  ${proof}`)
  for (const { proof, why } of decision.notAsked) say(`Not asked of the beta: ${proof}. ${why}`)
  say(`Proven ${proven.length}, exempt ${exempt.length}, missing ${missing.length}. An exemption is not a proof`)
  say(`\nbeta: ${ready && lost.length === 0 && code.isClean ? 'ready' : 'not ready'}`)
  return ready && lost.length === 0 && code.isClean
}
