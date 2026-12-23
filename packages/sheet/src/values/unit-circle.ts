import { failures } from './value.ts'

const quarterTurn1152 =
  0x1921fb54442d18469898cc51701b839a252049c1114cf98e804177d4c76273644a29410f31c6809bbdf2a33679a748636605614dbe4be286e9fc26adadaa3848bc90b6aecc4bcfd8de89885d34c6fdad617feb96de80d6fdbdc70d7f6b5133f4b5d3e4822f8963fcc9250cca3d9c8b67b8400f97142c77e0b31b4906c38aba734d22c7f51fa499ebf06caba47b9475b2cn
const quarterTurnSignificand = 0xc90fdaa22168c235n
const fractionScale = 4503599627370496
type Pair = readonly [number, number]

function reduced(radians: number, extended: boolean): Pair {
  const quarter = Math.round(radians / (Math.PI / 2))
  if (quarter === 0) return [0, radians]
  if (Math.abs(radians) <= 1_000_000) {
    const x = radians - quarter * 1.5707963267341256 - quarter * 6.077100506506192e-11
    if (Math.abs(x) > 0.00001) return [quarter, x]
  }
  const whole = Math.trunc(radians),
    fraction = BigInt((radians - whole) * fractionScale)
  const fixed = (BigInt(whole) << 1152n) + (fraction << 1100n)
  const turn = extended ? quarterTurnSignificand << (1152n - 63n) : quarterTurn1152
  const nearest = (fixed + (fixed < 0n ? -turn : turn) / 2n) / turn
  const rest = fixed - nearest * turn
  return [Number(nearest % 4n), Number(rest >> 1024n) / Number(1n << 128n)]
}

export function unitCircle(radians: number, extended = false): Pair {
  const [quarter, x] = reduced(radians, extended),
    squared = x * x
  let sine = 1,
    cosine = 1
  for (let n = 20; n >= 2; n -= 2) {
    sine = 1 - (squared * sine) / (n * (n + 1))
    cosine = 1 - (squared * cosine) / (n * (n - 1))
  }
  sine *= x
  switch (((quarter % 4) + 4) % 4) {
    case 1:
      return [-sine, cosine]
    case 2:
      return [-cosine, -sine]
    case 3:
      return [sine, -cosine]
    default:
      return [cosine, sine]
  }
}

export function circular(x: number, operation: 'sin' | 'cos' | 'tan' | 'cot' | 'csc' | 'sec', extended = false) {
  if (!Number.isFinite(x)) return failures.number
  const isReciprocal = operation === 'cot' || operation === 'csc' || operation === 'sec'
  if (Math.abs(x) >= 134217728 && (isReciprocal || !extended)) return failures.number
  const [cosine, sine] = unitCircle(x, extended)
  switch (operation) {
    case 'sin':
      return sine
    case 'cos':
      return cosine
    case 'tan':
      return sine / cosine
    case 'sec':
      return 1 / cosine
    case 'cot':
      return sine === 0 ? failures.zero : cosine / sine
    case 'csc':
      return sine === 0 ? failures.zero : 1 / sine
  }
}
