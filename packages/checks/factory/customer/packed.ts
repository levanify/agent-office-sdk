import { join } from 'node:path'
import { freshCopy, removeCopy, type Place } from '../closed/fresh-copy.ts'
import { runClosed } from '../closed/run-closed.ts'

const steps = [
  ['node', 'app/node_modules/vite/bin/vite.js', 'build', 'app'],
  ['node', 'packaging/packages.mjs'],
] as const
export type Packed = { readonly packages: string; readonly place: Place } | { readonly failed: string }
export async function packedClosed(repository: string, commit: string): Promise<Packed> {
  const place = await freshCopy({ repository, commit })
  for (const step of steps) {
    const { code, out } = await runClosed(place, step, { minutes: 60 })
    if (code !== 0) {
      await removeCopy(place)
      return { failed: `${step.join(' ')}\n${out.slice(-3_000)}` }
    }
  }
  return { place, packages: join(place.folder, 'packaging/dist/packages') }
}
