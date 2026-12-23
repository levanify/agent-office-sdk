import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { baseline } from '../runtime/inventory.ts'
import { codeNow, ranOn, runAll } from './all-tests.ts'
import { betaReport, readBeta } from './beta.ts'
import { betaFeatures, claimsAt, officeComparisons } from './beta-scope.ts'

export async function readyBeta(
  repository: string,
  { run, workers, all }: { readonly run: boolean; readonly workers: number; readonly all: boolean },
  say: (line: string) => void,
): Promise<boolean> {
  const expected = await baseline(repository)
  if (run) say('Test run: ' + (await runAll(repository, workers, expected)))
  const decision = readBeta(await readFile(join(repository, 'docs/coverage/beta-proof.json'), 'utf8')),
    features = await betaFeatures(repository),
    claims = (await claimsAt(repository)).filter(({ id }) => features.includes(id)),
    code = await codeNow(repository)
  const { errors, proven, exempt, missing, ready } = betaReport(decision, {
    features,
    claims,
    ran: await ranOn(repository, code, expected),
    speed: await ranOn(repository, code, await baseline(repository, 'speed'), 'speed'),
    office: await officeComparisons(repository, claims, (error) => {
      say('An Office comparison does not count: ' + String(error))
    }),
  })
  say(
    `Beta of Sheets, Documents and Decks: ${features.length} features on ${code.commit.slice(0, 7)}${code.isClean ? '' : ' with changes that are not committed'}`,
  )
  for (const error of errors) say('The beta decision is wrong: ' + error)
  for (const { id, proof, why } of missing) say(`  missing  ${id}  ${proof}. ${why}`)
  if (all) for (const { id, proof, why } of exempt) say(`  exempt  ${id}  ${proof}. ${why}`)
  if (all) for (const { id, proof } of proven) say(`  proven  ${id}  ${proof}`)
  for (const { proof, why } of decision.notAsked) say(`Not asked of the beta: ${proof}. ${why}`)
  say(`Proven ${proven.length}, exempt ${exempt.length}, missing ${missing.length}. An exemption is not a proof`)
  say(`\nbeta: ${ready && code.isClean ? 'ready' : 'not ready'}`)
  return ready && code.isClean
}
