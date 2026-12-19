import type { LongRun } from './frame.ts'

type Named = Readonly<Record<string, LongRun>>
const groups: Readonly<Record<string, () => Promise<Named>>> = {
  sheet: async () => (await import('./sheet-runs.ts')).sheetRuns,
  deck: async () => (await import('./deck-runs.ts')).deckRuns,
  doc: async () => (await import('./doc-runs.ts')).docRuns,
  chart: async () => (await import('./chart-runs.ts')).chartRuns,
  merge: async () => (await import('./merge-runs.ts')).mergeRuns,
  server: async () => (await import('./server-runs.ts')).serverRuns,
  office: async () => (await import('./office-runs.ts')).officeRuns,
  model: async () => (await import('./model-runs.ts')).modelRuns,
  planted: async () => (await import('./made-to-fail.ts')).plantedRuns,
}
export const listRuns = async (): Promise<Named> => Object.fromEntries((await Promise.all(Object.values(groups).map((group) => group()))).flatMap((group) => Object.entries(group)))
export async function findRuns(name: string): Promise<Named> {
  const all = await groups[name.split('-')[0] ?? '']?.() ?? {}, one = all[name]
  return one === undefined ? name in groups ? all : {} : { [name]: one }
}
