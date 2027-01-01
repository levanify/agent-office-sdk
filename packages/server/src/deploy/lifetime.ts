import { setTimeout as quietTimer } from 'node:timers/promises'

export const waits = (milliseconds: number, signal?: AbortSignal): Promise<void> =>
  quietTimer(milliseconds, undefined, { ref: false, ...(signal === undefined ? {} : { signal }) })
export const untilWeEnd = (milliseconds: number, go: () => void): void => {
  go()
  void waits(milliseconds).then(() => {
    untilWeEnd(milliseconds, go)
  })
}
