import { DateTime } from 'effect'

const day = 86_400_000
export const days = { readOnly: 90, locked: 30, firstLetterBefore: 30, lastLetterBefore: 7 } as const
export interface Ended {
  readonly endsAt: Date
  readonly firstLetterAt: Date | undefined
  readonly lastLetterAt: Date | undefined
}
export type Step = 'nothing' | 'first letter' | 'last letter' | 'lock'

export const isOver = (closedAt: Date, now: Date): boolean => now.getTime() >= closedAt.getTime() + days.locked * day
export function locksAt({ endsAt, firstLetterAt, lastLetterAt }: Ended): Date {
  const after = (moment: Date | undefined, many: number): number =>
    moment === undefined ? 0 : moment.getTime() + many * day
  return DateTime.toDateUtc(
    DateTime.makeUnsafe(
      Math.max(
        after(endsAt, days.readOnly),
        after(firstLetterAt, days.firstLetterBefore),
        after(lastLetterAt, days.lastLetterBefore),
      ),
    ),
  )
}
export function nextStep(its: Ended, now: Date): Step {
  const left = locksAt(its).getTime() - now.getTime()
  if (its.firstLetterAt === undefined) return left <= days.firstLetterBefore * day ? 'first letter' : 'nothing'
  if (its.lastLetterAt === undefined) return left <= days.lastLetterBefore * day ? 'last letter' : 'nothing'
  return left <= 0 ? 'lock' : 'nothing'
}
