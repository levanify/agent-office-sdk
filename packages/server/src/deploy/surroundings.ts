import { Config, Effect, Option } from 'effect'
import type { EngineChoice } from './rust-engine.ts'

const text = (name: string): Effect.Effect<string | undefined> =>
  Config.option(Config.String(name)).pipe(Effect.map(Option.getOrUndefined), Effect.orDie)

export const isolatedSockets: Effect.Effect<readonly string[] | undefined> = Effect.suspend(() =>
  Effect.map(text('OFFICE_ISOLATED_WORKERS'), (said) =>
    said === undefined ? undefined : ['/workers/first/work', '/workers/second/work'],
  ),
)
export const engineOfSlot: Effect.Effect<EngineChoice | undefined> = Effect.suspend(() =>
  Effect.map(text('OFFICE_RUST_ENGINE'), (given) => {
    const said = given?.trim() ?? ''
    return said === '' ? undefined : said === 'off' ? false : said
  }),
)
export const passedOn = (): NodeJS.ProcessEnv => ({ ...process.env })
