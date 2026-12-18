// Throwaway: Excel formula text -> tree. References are kept relative to the cell, so a filled-down formula is one pattern.
import { colNum, ERR, Err } from './load.mjs'
const RE =
  /\s+|"(?:[^"]|"")*"|#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!)|'(?:[^']|'')+'!|(?:\[\d+\])?[A-Za-z_\\\u0080-\uffff][\w.\u0080-\uffff]*(?::[A-Za-z_][\w.]*)?!|\[\d+\]!?|\$?[A-Za-z]{1,3}\$?\d+(?![\w.(])|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![\w.(])|\$?\d+:\$?\d+(?![\w.])|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?|[A-Za-z_\\\u0080-\uffff][\w.?\\\u0080-\uffff]*|<>|<=|>=|[-+*\/^&=<>%(),:{};@]/gy
export function lex(s) {
  const out = []
  RE.lastIndex = 0
  let p = 0
  while (p < s.length) {
    RE.lastIndex = p
    const m = RE.exec(s)
    if (!m) throw Error('lex at ' + p)
    out.push(m[0])
    p = RE.lastIndex
  }
  return out
}
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/,
  COLS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})$/,
  ROWS = /^(\$?)(\d+):(\$?)(\d+)$/
export function parse(text, r0, c0, top = false) {
  const raw = lex(text),
    T = []
  for (let i = 0; i < raw.length; i++) {
    if (!/^\s+$/.test(raw[i])) {
      T.push(raw[i])
      continue
    }
    const a = T.at(-1),
      b = raw[i + 1] // a space is an operator only between two references
    if (
      a &&
      b &&
      /[\w)'"\]]$/.test(a) &&
      !/!$/.test(a) &&
      /^['$A-Za-z_(\[]/.test(b) &&
      !/^[-+*\/^&=<>%,:(]$/.test(a) &&
      !/^"/.test(a) &&
      !/^[\d.]+$/.test(a)
    )
      T.push(' ')
  }
  let i = 0
  const peek = () => T[i],
    eat = (x) => {
      if (T[i] !== x) throw Error(`expected ${x} got ${T[i]}`)
      i++
    }
  const bin = (next, ops) => () => {
    let a = next()
    while (ops.includes(T[i])) {
      const o = T[i++]
      a = { k: 'bin', o, a, b: next() }
    }
    return a
  }
  const rr = (abs, n) => (abs ? { abs: 1, n } : { abs: 0, n: n - r0 }),
    cc = (abs, n) => (abs ? { abs: 1, n } : { abs: 0, n: n - c0 })
  function ref(tok, sheet) {
    let m
    if ((m = tok.match(CELL))) {
      const c = colNum(m[2].toUpperCase()),
        r = +m[4] - 1
      if (c < 16384 && r < 1048576 && r >= 0) return { k: 'cell', sheet, r: rr(m[3], r), c: cc(m[1], c) }
    }
    if ((m = tok.match(COLS)))
      return { k: 'cols', sheet, a: cc(m[1], colNum(m[2].toUpperCase())), b: cc(m[3], colNum(m[4].toUpperCase())) }
    if ((m = tok.match(ROWS))) return { k: 'rows', sheet, a: rr(m[1], +m[2] - 1), b: rr(m[3], +m[4] - 1) }
    return null
  }
  function prim() {
    const t = T[i++]
    if (t === undefined) throw Error('unexpected end')
    if (t === '(') {
      const e = expr(true)
      eat(')')
      return { k: 'par', e }
    }
    if (t === '{') {
      const rows = [[]]
      for (;;) {
        let s = 1
        while (T[i] === '-' || T[i] === '+') {
          if (T[i] === '-') s = -s
          i++
        }
        const x = T[i++]
        rows
          .at(-1)
          .push(
            x[0] === '"'
              ? x.slice(1, -1).replace(/""/g, '"')
              : /^true$/i.test(x)
                ? true
                : /^false$/i.test(x)
                  ? false
                  : x[0] === '#'
                    ? ERR[x]
                    : s * Number(x),
          )
        const d = T[i++]
        if (d === '}') break
        if (d === ';') rows.push([])
      }
      return { k: 'arr', rows }
    }
    if (t[0] === '"') return { k: 'lit', v: t.slice(1, -1).replace(/""/g, '"') }
    if (t[0] === '#') return { k: 'lit', v: ERR[t] }
    if (/!$/.test(t)) {
      let s = t.slice(0, -1)
      if (s[0] === "'") s = s.slice(1, -1).replace(/''/g, "'")
      const n = T[i++]
      if (n === '#REF!') return { k: 'lit', v: ERR['#REF!'] }
      return ref(n, s) ?? { k: 'name', name: n, sheet: s }
    }
    if (T[i] === '(' && /^[A-Za-z_]/.test(t)) {
      i++
      const args = []
      if (T[i] === ')') {
        i++
        return { k: 'fn', name: t.toUpperCase(), args }
      }
      for (;;) {
        if (T[i] === ',' || T[i] === ')') args.push({ k: 'miss' })
        else args.push(expr())
        if (T[i] === ',') {
          i++
          if (T[i] === ')') {
            args.push({ k: 'miss' })
            i++
            break
          }
          continue
        }
        eat(')')
        break
      }
      return { k: 'fn', name: t.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, ''), args }
    }
    if (/^[\d.]/.test(t) && !ROWS.test(t)) return { k: 'lit', v: Number(t) }
    if (/^true$/i.test(t)) return { k: 'lit', v: true }
    if (/^false$/i.test(t)) return { k: 'lit', v: false }
    return ref(t) ?? { k: 'name', name: t }
  }
  function range() {
    let a = prim()
    while (T[i] === ':') {
      i++
      a = { k: 'range', a, b: prim() }
    }
    return a
  }
  function isect() {
    let a = range()
    while (T[i] === ' ') {
      i++
      a = { k: 'isect', a, b: range() }
    }
    return a
  }
  function unary() {
    if (T[i] === '-' || T[i] === '+' || T[i] === '@') {
      const o = T[i++]
      return { k: 'un', o, a: unary() }
    }
    return isect()
  }
  function pct() {
    let a = unary()
    while (T[i] === '%') {
      i++
      a = { k: 'pct', a }
    }
    return a
  }
  const pow = bin(pct, ['^']),
    mul = bin(pow, ['*', '/']),
    add = bin(mul, ['+', '-']),
    cat = bin(add, ['&']),
    cmp = bin(cat, ['=', '<>', '<', '>', '<=', '>='])
  function expr(union) {
    let a = cmp()
    if (union)
      while (T[i] === ',') {
        i++
        a = { k: 'union', a, b: cmp() }
      }
    return a
  }
  const e = expr(top)
  if (i < T.length) throw Error('left over ' + T.slice(i).join(''))
  return e
}
export function walk(n, f, d = 0) {
  f(n, d)
  const e = n.k === 'fn' ? d + 1 : d
  for (const k of ['a', 'b', 'e']) if (n[k] && n[k].k) walk(n[k], f, e)
  if (n.args) for (const a of n.args) walk(a, f, e)
}
