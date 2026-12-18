/** Random numbers that are the same on every run. The first one we used repeated itself after 10,466 steps, which a reviewer noticed. */
export function randomFrom(seed) {
  let a = seed | 0
  const next = () => { a = a + 0x6D2B79F5 | 0; let t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return (t ^ t >>> 14) >>> 0 }
  const random = (n) => Math.floor(next() / 4294967296 * n)
  return { random, pick: (list) => list[random(list.length)] }
}
