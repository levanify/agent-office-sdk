import { rm, symlink } from 'node:fs/promises'
import { join } from 'node:path'
import type { Place } from '../closed/fresh-copy.ts'
import { runClosed } from '../closed/run-closed.ts'
import { note, refuse, type Finding } from './findings.ts'

const checks = ['packages/checks/run/models.mjs', 'packages/checks/run/round-trip.mjs'] as const
async function passes(place: Place, models: string, script: string): Promise<boolean> {
  const link = join(place.folder, 'test-files')
  await symlink(models, link)
  try {
    return (await runClosed(place, ['node', script], { models, minutes: 30 })).code === 0
  } finally {
    await rm(link)
  }
}
export async function judgeWithModels(base: Place, changed: Place, models: string): Promise<readonly Finding[]> {
  const findings: Finding[] = []
  for (const script of checks) {
    const now = await passes(changed, models, script),
      worse = !now && (await passes(base, models, script))
    findings.push(
      worse
        ? refuse(
            `${script} passes on your models without this change, and fails with it. Its words stay here, because they speak of the models: run it yourself`,
          )
        : note(`${script} ${now ? 'passes on your models' : 'fails on your models, with and without this change'}`),
    )
  }
  return findings
}
