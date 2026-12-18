export type Finished = { readonly done: true } | { readonly done: false; readonly why: string }
export interface Work { readonly waiting: number; readonly unfinished: number; readonly connected: boolean; readonly kept: readonly unknown[]; readonly says: string; readonly isRefused: boolean }

export const isSaved = ({ waiting, unfinished, kept }: Pick<Work, 'waiting' | 'unfinished' | 'kept'>): boolean => waiting === 0 && unfinished === 0 && kept.length === 0
export function standing(work: Work): Finished | undefined {
  if (isSaved(work)) return { done: true }
  const no = (why: string): Finished => ({ done: false, why })
  if (work.kept.length > 0) return no(`Something you typed in "${work.says}" was not saved. Copy it first, if you need it`)
  if (work.isRefused) return no(`Something you typed in "${work.says}" could not be saved. Answer the question about it first`)
  if (work.unfinished > 0) return no(`You are still typing in "${work.says}". Finish that first`)
  return work.connected ? undefined : no(`The server cannot be reached, so your last changes to "${work.says}" are not saved yet`)
}
