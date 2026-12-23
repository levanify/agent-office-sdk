import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { baseline, missingCases } from '../runtime/inventory.ts'
import { inventoryOf } from '../runtime/junit.ts'
import { codeNow, runAll } from './all-tests.ts'
import { joinRuns, runBehind } from './beta-run.ts'
import { betaReport, readBeta } from './beta.ts'
import { betaFeatures, claimsAt, officeComparisons } from './beta-scope.ts'
import { comparedUnder, readUnder } from './compared-under.ts'
import { acceptedWithout, readAccepted } from './not-compared.ts'
import { officeRows } from './office-rows.ts'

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
  const office = await officeComparisons(repository, claims, (error) => {
    say('An Office comparison does not count: ' + String(error))
  })
  const { errors, proven, exempt, ...first } = betaReport(decision, {
    features,
    claims,
    ran: full?.tests,
    speed: (await runBehind(repository, code, 'speed'))?.tests,
    office,
  })
  const extra = comparedUnder(
      readUnder(await readFile(join(repository, 'docs/coverage/compared-under.json'), 'utf8')),
      {
        missing: first.missing,
        receipts: await officeRows(
          repository,
          claims.filter(({ id }) => office.has(id)),
        ),
        build: full?.commit,
      },
    ),
    named = acceptedWithout(
      readAccepted(await readFile(join(repository, 'docs/coverage/evidence/not-compared.json'), 'utf8')),
      { missing: extra.missing, compared: office },
    ),
    { missing, accepted } = named,
    wrong = [...errors, ...extra.errors, ...named.errors],
    passes = full?.tests.every(({ state }) => state === 'passed') === true,
    ready = passes && wrong.length === 0 && missing.length === 0
  say(
    `Beta of Sheets, Documents and Decks: ${features.length} features on ${code.commit.slice(0, 7)}${code.isClean ? '' : ' with changes that are not committed'}`,
  )
  if (full !== undefined) say(`Tests ran on ${full.commit.slice(0, 7)}`)
  for (const [file = '', ...path] of lost) say(`  did not run  ${path.join(' > ')} in ${file}`)
  for (const one of full?.tests ?? []) if (one.state !== 'passed') say(`  ${one.state}  "${one.title}" in ${one.file}`)
  for (const error of wrong) say('The beta decision is wrong: ' + error)
  for (const { id, proof, why } of missing) say(`  missing  ${id}  ${proof}. ${why}`)
  if (all) for (const { id, proof, why } of exempt) say(`  exempt  ${id}  ${proof}. ${why}`)
  for (const { id, under } of extra.compared) say(`  compared under ${under}  ${id}  office`)
  for (const { id, why, accepted: day } of accepted)
    say(`  not compared with Office, accepted by the owner on ${day}  ${id}. ${why}`)
  if (all) for (const { id, proof } of proven) say(`  proven  ${id}  ${proof}`)
  for (const { proof, why } of decision.notAsked) say(`Not asked of the beta: ${proof}. ${why}`)
  say(
    `Proven ${proven.length}, exempt ${exempt.length}, compared under another feature ${extra.compared.length}, not compared with Office but accepted by the owner ${accepted.length}, missing ${missing.length}. An exemption or an acceptance is not a proof`,
  )
  const isReady = ready && lost.length === 0 && code.isClean,
    without = accepted.length === 0 ? '' : `, with ${accepted.length} features that Office did not compare`
  say(`\nbeta: ${isReady ? 'ready' + without : 'not ready'}`)
  return isReady
}
