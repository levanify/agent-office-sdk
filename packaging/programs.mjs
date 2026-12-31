import { script } from './compile.mjs'

export async function programs(starts) {
  const made = new Map(),
    waiting = new Set(starts)
  for (const name of waiting) {
    const text = await script(`app/src/server/${name}.ts`)
    made.set(name, text)
    for (const [, next] of text.matchAll(/(?:from|import)\s*\(?\s*["']\.\/([\w-]+)\.js["']/g)) waiting.add(next)
  }
  return made
}
