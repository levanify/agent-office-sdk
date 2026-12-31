import { Effect } from 'effect'

export type Environment = Readonly<Record<string, string | undefined>>
export const environment: Effect.Effect<Environment> = Effect.sync(() => ({ ...process.env }))
