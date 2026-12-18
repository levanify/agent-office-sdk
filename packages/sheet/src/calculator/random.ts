import { hashed } from '../values/hashing.ts'

function mixed(seed: number): number {
  let n = Math.imul(seed ^ seed >>> 16, 2_246_822_507)
  n = Math.imul(n ^ n >>> 13, 3_266_489_909)
  return (n ^ n >>> 16) >>> 0
}
export const drawn = (seed: number, cell: string, draw: number): number => {
  const start = hashed(`${seed}/${cell}/${draw}`)
  return (mixed(start) * 2_097_152 + (mixed(start + 1) >>> 11)) / 9_007_199_254_740_992
}
