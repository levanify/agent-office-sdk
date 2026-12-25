export const usualMegabytes = 2_048
const usualSeconds = 120,
  mostSeconds = 600,
  writtenByEach = 340_000
export const secondsFor = (megabytes: number): number =>
  Math.min(mostSeconds, Math.max(usualSeconds, Math.round((usualSeconds * megabytes) / usualMegabytes)))
export const writtenWith = (megabytes: number): number => megabytes * writtenByEach
export const megabytesFor = (weight: number): number => Math.ceil(weight / writtenByEach / 1_024) * 1_024
