import type { ChangedFile } from './change.ts'
import { askPerson, refuse, type Finding } from './findings.ts'
import { onlyChromeCanTell } from './protected.data.ts'
import { packagesOf, protectedFiles } from './touched.ts'

export interface ByPath { readonly findings: readonly Finding[]; readonly mayRun: boolean }
export function judgePaths(files: readonly ChangedFile[]): ByPath {
  const odd = files.filter((f) => !f.plain), touched = protectedFiles(files), judges = touched.filter((t) => t.by.judges), packages = packagesOf(files), others = files.filter((f) => !judges.some((j) => j.path === f.path) && packagesOf([f]).length > 0)
  const findings = [
    ...odd.map((f) => refuse(`${f.path} is a link or a repository of its own. A change holds plain files`)),
    ...touched.map(({ path, by }) => askPerson(`${path} is protected: ${by.what}. ${by.why}. A person approves it`)),
    ...(judges.length > 0 && others.length > 0 ? [refuse(`This changes code, and also what judges it. Hand in two changes. First the code, which the old checks judge, and then ${judges.map((j) => j.path).join(', ')}`)] : []),
    ...(packages.length > 1 ? [askPerson(`The change reaches ${packages.length} packages: ${packages.join(', ')}. An agent may change one alone`)] : []),
  ]
  return { findings, mayRun: odd.length === 0 && judges.length === 0 }
}
export const needsChrome = (files: readonly ChangedFile[]): readonly string[] => files.map((f) => f.path).filter((path) => onlyChromeCanTell.some((pattern) => pattern.test(path)) && !/\.test\.tsx?$/.test(path))
