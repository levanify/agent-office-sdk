import { Effect } from 'effect'
import type { EngineChoice } from './rust-engine.ts'

export const isolatedSockets: Effect.Effect<readonly string[] | undefined> = Effect.sync(() =>
  process.env['OFFICE_ISOLATED_WORKERS'] === undefined ? undefined : ['/workers/first/work', '/workers/second/work'],
)
export const engineOfSlot: Effect.Effect<EngineChoice | undefined> = Effect.sync(() => {
  const said = process.env['OFFICE_RUST_ENGINE']?.trim() ?? ''
  return said === '' ? undefined : said === 'off' ? false : said
})
export const passedOn = (): NodeJS.ProcessEnv => ({ ...process.env })
