import type { ChangedFile } from './change.ts'
import { judgedByItsCases, mayBeAdded, protectedPlaces, type Protected } from './protected.data.ts'

export interface Touched { readonly path: string; readonly by: Protected }
export function protectedFiles(files: readonly ChangedFile[]): readonly Touched[] {
  return files.flatMap(({ path, how }) => {
    if (how === 'added' && mayBeAdded.some((pattern) => pattern.test(path))) return []
    const isCase = judgedByItsCases.test(path), by = protectedPlaces.filter((place) => !(isCase && place.judges) && place.paths.some((pattern) => pattern.test(path))), strictest = by.find((place) => place.judges) ?? by[0]
    if (strictest === undefined) return []
    return [{ path, by: strictest }]
  })
}
const homeOf = (path: string): string => /^(packages\/[^/]+|[^/]+)/.exec(path)?.[1] ?? path
export function packagesOf(files: readonly ChangedFile[]): readonly string[] { return [...new Set(files.filter((f) => !f.path.startsWith('packages/checks/')).map((f) => homeOf(f.path)))].sort() }
