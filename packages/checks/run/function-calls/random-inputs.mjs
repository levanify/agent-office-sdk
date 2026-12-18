export function randomInputs(seed) {
  let n = seed
  const next = () => { n = (Math.imul(n, 1_664_525) + 1_013_904_223) >>> 0; return n / 4_294_967_296 }
  const whole = (least, most) => least + Math.floor(next() * (most - least + 1)), pick = (list) => list[whole(0, list.length - 1)]
  return {
    whole, pick,
    number: (least, most, digits = 4) => Number((least + next() * (most - least)).toFixed(digits)),
    day: (from = 1990, to = 2060) => `DATE(${whole(from, to)},${whole(1, 12)},${pick([1, 5, 14, 15, 27, 28, 29, 30, 31, whole(1, 28)])})`,
    times: (count, make) => Array.from({ length: count }, (_, i) => make(i)),
  }
}
