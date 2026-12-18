export const closeEnough = 1e-7
const tries = 200, firstStep = 0.001, negligible = 1e-11

export function rootNear(guess: number, towards: 'up' | 'down', gap: (rate: number) => number, size: number): number | undefined {
  let before = guess, beforeGap = gap(before), now = guess + (towards === 'up' ? firstStep : -firstStep), nowGap = gap(now)
  const arrived = (least: number): boolean => Math.abs(now - before) <= closeEnough && Math.abs(nowGap) <= least
  for (let i = 0; i < tries && Number.isFinite(nowGap); i++) {
    if (arrived(closeEnough)) return now
    if (nowGap === beforeGap) {
      if (arrived(negligible * size)) return now
      now += now > before ? -firstStep : firstStep
      nowGap = gap(now)
      if (nowGap === beforeGap) return undefined
    }
    const next = now - nowGap * (now - before) / (nowGap - beforeGap)
    before = now
    beforeGap = nowGap
    now = next
    nowGap = gap(now)
  }
  return arrived(Math.max(closeEnough, negligible * size)) ? now : undefined
}
