export const startupPositions = 24
type Prepare = (step: number) => Promise<() => Promise<boolean>>

export class MissingInterruption extends Error {
  readonly step: number
  constructor(step: number) {
    super('Expected a connection interruption at ' + String(step))
    this.step = step
  }
}

export async function throughInterruptions(prepare: Prepare): Promise<number> {
  const startup = []
  for (let step = 0; step < startupPositions; step++) startup.push(await prepare(step))
  const outcomes = await Promise.allSettled(startup.map((attempt) => attempt()))
  for (const [step, result] of outcomes.entries()) {
    if (result.status === 'rejected') throw result.reason
    if (result.value) throw new MissingInterruption(step)
  }
  for (let step = startup.length; ; step++) {
    const attempt = await prepare(step)
    if (await attempt()) return step + 1
  }
}
