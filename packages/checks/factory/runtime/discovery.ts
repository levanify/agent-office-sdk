import { globSync, readFileSync } from 'node:fs'
import { availableParallelism, loadavg } from 'node:os'
import { join } from 'node:path'
import { fingerprint } from '../expanded/catalog.ts'

const builders = new Map([
  ['packages/doc/src/layout/section-widths.cases.ts', '52a55cfddd490b43f9a3c7732b8518d92a59172bfd8839e3d69b3e56b20fd3d1'],
  ['packages/pdf/src/file/imported-text.cases.ts', 'ed6bce35628c38496d7536bf1d47eeb1dddc0023344aa59832dabce4ea328920'],
  ['packages/pdf/src/file/insert-image.cases.ts', '6d5b3fef4d4d9c4f3b75dcf7e509703f4cb1b2da6e09e8d6bb69f1c38a7a449b'],
  ['packages/pdf/src/file/layer-visibility.cases.ts', '8d646e7c277028ab1cd7b430dcf4b501bf0243549794bbd962da8521f71e6b14'],
  ['packages/pdf/src/file/physical-page.cases.ts', '8579448982a77db85c840a6d64a0f57d247d3679d274b8c7b943d1d8545388f0'],
  ['packages/pdf/src/file/positioned-text.cases.ts', '39c17f3eb7cc8df160e3b1b30fb1ed1a72f5bd50df1f49e2b3aa7ee3b98a6119'],
  ['packages/pdf/src/file/replace-text.cases.ts', 'c060adf49492c4c7ced24b643dff68bbf6478c79bf89b54954ba24bb57950760'],
  ['packages/pdf/src/file/text-bounds.cases.ts', 'bdb43920bdd9d51d1d445903bb75a3d7e4c9a5440126c0389bcb23e7459b3f97'],
])

const measured = 'packages/checks/src/speed/'
export function discover(repository: string, speed: boolean): readonly string[] {
  const patterns = speed ? [measured + '**/*.test.ts'] : ['packages/*/src/**/*.{test,cases}.{ts,tsx}', 'app/src/**/*.test.{ts,tsx}']
  return globSync(patterns, { cwd: repository }).filter((path) => {
    if (path.includes('/node_modules/') || (!speed && path.startsWith(measured))) return false
    const digest = builders.get(path)
    return digest === undefined || digest !== fingerprint(readFileSync(join(repository, path), 'utf8'))
  }).sort()
}

export function parallelism(speed: boolean, requested?: string): number {
  if (requested !== undefined && !/^[1-6]$/.test(requested)) throw new Error('Choose one to six workers')
  if (speed || process.env['OFFICE_CHECK_SERIAL'] === '1') return 1
  const free = Math.round(availableParallelism() - (loadavg()[0] ?? 0))
  return requested === undefined ? Math.min(6, Math.max(1, free)) : Number(requested)
}
