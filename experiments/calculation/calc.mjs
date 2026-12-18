// Throwaway: evaluates every formula from the typed-in cells only, then compares with what Excel saved.
import { Err, ERR } from './load.mjs'
import { parse } from './parse.mjs'
const NA = ERR['#N/A'],
  VAL = ERR['#VALUE!'],
  DIV = ERR['#DIV/0!'],
  REF = ERR['#REF!'],
  NUM = ERR['#NUM!'],
  NAME = ERR['#NAME?'],
  NUL = ERR['#NULL!']
class Rng {
  constructor(s, r1, c1, r2, c2) {
    this.s = s
    this.r1 = r1
    this.c1 = c1
    this.r2 = r2
    this.c2 = c2
  }
}
class Arr {
  constructor(R, C, d) {
    this.R = R
    this.C = C
    this.d = d
  }
}
const MISS = Symbol('an argument left out')
/** Nobody knows this number. It is not zero, and it is not an error that IFERROR may replace. */
export const MISSING = Symbol('missing')
export const opts = { far: false, snap: true, breakFn: null, textCrit: true, roots: true, lotus: true }
export function build(w) {
  const S = w.sheets,
    N = {},
    val = [],
    tree = [],
    kind = [],
    saved = [],
    where = [],
    grids = []
  S.forEach((s, i) => {
    N[s.name.toLowerCase()] = i
    let R = 0,
      C = 0
    for (const c of s.cells) {
      if (c.r >= R) R = c.r + 1
      if (c.c >= C) C = c.c + 1
    }
    // A filled cell far away changes how much of a sheet is in use, and may change nothing else.
    s.R = R + (opts.far ? 9 : 0)
    s.C = C + (opts.far ? 5 : 0)
    R = s.R
    C = s.C
    if (R * C > 6e7) throw Error('sheet too sparse')
    grids.push(new Int32Array(R * C))
  })
  val.push(null)
  tree.push(null)
  kind.push(0)
  saved.push(null)
  where.push(null)
  const add = (s, r, c, v) => {
    const id = val.length
    val.push(v)
    tree.push(null)
    kind.push(0)
    saved.push(v)
    where.push([s, r, c])
    grids[s][r * S[s].C + c] = id
    return id
  }
  const pats = new Map(),
    unsaved = new Set(), // Excel kept no answer for these. That is not the same as an empty text
    arrays = []
  S.forEach((s, si) => {
    const m = {}
    for (const c of s.cells) {
      const id = add(si, c.r, c.c, c.v)
      if (c.f && c.v === null) {
        unsaved.add(id)
        saved[id] = ''
        val[id] = ''
      }
      if (!c.f) continue
      let t
      if (c.f.t === 'shared' && !c.f.text) t = m[c.f.si]
      else {
        t = parse(c.f.text, c.r, c.c)
        if (c.f.t === 'shared') m[c.f.si] = t
      }
      tree[id] = t
      kind[id] = 1
      if (c.f.t === 'array') {
        kind[id] = 2
        arrays.push([id, si, c.f.ref])
      }
    }
  })
  const A1 = (x) => {
    const m = x.match(/([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?/)
    const k = (s) => {
      let n = 0
      for (const q of s) n = n * 26 + q.charCodeAt(0) - 64
      return n - 1
    }
    return [+m[2] - 1, k(m[1]), +(m[4] ?? m[2]) - 1, k(m[3] ?? m[1])]
  }
  const arrRef = new Map()
  for (const [id, s, ref] of arrays) {
    const [r1, c1, r2, c2] = A1(ref)
    arrRef.set(id, [r1, c1, r2, c2])
    for (let r = r1; r <= r2; r++)
      for (let c = c1; c <= c2; c++) {
        let k = r < S[s].R && c < S[s].C ? grids[s][r * S[s].C + c] : 0
        if (k === id || !k) continue
        kind[k] = 3
        tree[k] = [id, r - r1, c - c1]
      }
  }
  const names = new Map()
  for (const n of w.names) names.set((n.local !== undefined ? n.local + '|' : '|') + n.name.toLowerCase(), { text: n.text })
  // ---- evaluation
  const n = val.length,
    st = new Uint8Array(n),
    taint = new Uint8Array(n),
    fnc = new Array(n).fill(null),
    arrVal = new Map()
  let T = 0
  const cyc = new Set()
  const path = [] // the formulas being calculated now, outermost first
  const leftovers = { kept: 0, zeroed: 0, widestKept: 0, narrowestZeroed: Infinity }
  let lastStep = null
  let depth = 0,
    maxDepth = 0
  const unknown = new Map()
  let lotus = false
  function get(s, r, c) {
    const sh = S[s]
    if (r >= sh.R || c >= sh.C || r < 0 || c < 0) return null
    const id = grids[s][r * sh.C + c]
    if (id === 0) return null
    if (kind[id] === 0) return val[id]
    if (st[id] === 2) {
      T |= taint[id]
      if (val[id] === MISSING) throw MISSING
      return val[id]
    }
    if (st[id] === 1) {
      for (let i = path.lastIndexOf(id); i < path.length; i++) cyc.add(path[i])
      T |= 4
      if (val[id] === MISSING) throw MISSING
      return val[id]
    }
    compute(id)
    T |= taint[id]
    if (val[id] === MISSING) throw MISSING
    return val[id]
  }
  function compute(id) {
    const keep = T
    T = 0
    st[id] = 1
    path.push(id)
    const [s, r, c] = where[id]
    let v
    const kl = lotus
    lotus = !!S[s].lotus && opts.lotus
    if (++depth > maxDepth) maxDepth = depth
    if (kind[id] === 3) {
      const [m, dr, dc] = tree[id]
      try {
        get(where[m][0], where[m][1], where[m][2])
      } catch (problem) {
        if (problem !== MISSING) throw problem
      }
      T |= taint[m]
      const a = arrVal.get(m)
      v = val[m] === MISSING ? MISSING
        : a instanceof Arr
          ? (dr < a.R || a.R === 1) && (dc < a.C || a.C === 1)
            ? a.d[(a.R === 1 ? 0 : dr) * a.C + (a.C === 1 ? 0 : dc)]
            : NA
          : a
    } else {
      try {
        v = fnc[id](s, r, c)
        // A plain =B1 reads B1 here, so this too can find that nobody knows the number.
        v = kind[id] !== 2 ? sv(v, r, c) : v instanceof Rng ? toArr(v) : v
      } catch (problem) {
        if (problem !== NOT_OURS && problem !== MISSING) throw problem
        // Excel saves one answer for the whole cell, so the whole cell keeps it. Using it for a part of
        // the formula would apply the rest of the formula twice: =2*ADDIN() would double.
        // It is an answer to what the cell read when Excel saved it. With anything else, nobody knows the answer.
        // While the file is being opened, that is what it holds, and it is written down at the end.
        if (problem === NOT_OURS && !opened) answerTo.set(id, undefined)
        if (problem === NOT_OURS && !unsaved.has(id) && (!opened || answerTo.get(id) === (whatItReads(id) ?? 'unknown'))) {
          readSaved.add(id)
          v = opts.poison ? 98765.4321 : saved[id]
        } else {
          readSaved.delete(id)
          v = MISSING
        }
      }
      if (v !== MISSING && opts.leftovers && kind[id] === 1 && (tree[id].o === '+' || tree[id].o === '-')) measure(saved[id])
      if (v === MISSING) arrVal.delete(id)
      else if (kind[id] === 2) {
        arrVal.set(id, v)
        if (v instanceof Arr) v = v.d[0]
      }
    }
    val[id] = v === null || v === MISS ? 0 : v === undefined ? VAL : v
    if (Number.isNaN(val[id]) || val[id] === Infinity || val[id] === -Infinity) val[id] = NUM
    st[id] = 2
    taint[id] = T
    T = keep
    lotus = kl
    path.pop()
    depth--
  }
  const sv = (v, r, c) => {
    if (v instanceof Rng) {
      if (v.r1 === v.r2 && v.c1 === v.c2) return get(v.s, v.r1, v.c1)
      if (v.c1 === v.c2 && r >= v.r1 && r <= v.r2) return get(v.s, r, v.c1)
      if (v.r1 === v.r2 && c >= v.c1 && c <= v.c2) return get(v.s, v.r1, c)
      return VAL
    }
    if (v instanceof Arr) return v.d[0]
    return v === MISS ? null : v
  }
  const clip = (g) => {
    const sh = S[g.s]
    return [g.r1, g.c1, Math.min(g.r2, sh.R - 1), Math.min(g.c2, sh.C - 1)]
  }
  const toArr = (g) => {
    if (g instanceof Arr) return g
    if (!(g instanceof Rng)) return new Arr(1, 1, [g === MISS ? null : g])
    const [r1, c1, r2, c2] = clip(g)
    const d = []
    const R = Math.max(r2 - r1 + 1, 1),
      C = Math.max(c2 - c1 + 1, 1)
    for (let r = r1; r < r1 + R; r++) for (let c = c1; c < c1 + C; c++) d.push(get(g.s, r, c))
    return new Arr(R, C, d)
  }
  /** How big a range is, and not how much of it holds something. */
  const sizeOf = (g) => (g instanceof Rng ? [g.r2 - g.r1 + 1, g.c2 - g.c1 + 1] : g instanceof Arr ? [g.R, g.C] : [1, 1])
  const num = (v) => {
    if (typeof v === 'number') return v
    if (v === null || v === MISS) return 0
    if (v === true) return 1
    if (v === false) return 0
    if (v instanceof Err) return v
    let t = v.trim()
    if (t === '') return VAL
    let p = 1
    if (t.endsWith('%')) {
      p = 100
      t = t.slice(0, -1)
    }
    t = t.replace(/^\$|,(?=\d{3})/g, '')
    const x = Number(t)
    return Number.isFinite(x) ? x / p : VAL
  }
  const genNum = (v) => {
    let s = String(Number(v.toPrecision(15)))
    if (/e/.test(s)) s = s.replace(/e([+-])(\d)$/, 'e$10$2').replace('e', 'E')
    return s
  }
  const str = (v) =>
    typeof v === 'string'
      ? v
      : v === null || v === MISS
        ? ''
        : typeof v === 'number'
          ? genNum(v)
          : v === true
            ? 'TRUE'
            : v === false
              ? 'FALSE'
              : v
  const bool = (v) =>
    typeof v === 'boolean'
      ? v
      : v === null || v === MISS
        ? false
        : typeof v === 'number'
          ? v !== 0
          : v instanceof Err
            ? v
            : /^true$/i.test(v)
              ? true
              : /^false$/i.test(v)
                ? false
                : VAL
  const fb = new Float64Array(1),
    ub = new Uint32Array(fb.buffer),
    ex = (x) => {
      fb[0] = x
      return (ub[1] >>> 20) & 2047
    }
  const near = (a, b, x) => (opts.snap && x !== 0 && ex(Math.max(Math.abs(a), Math.abs(b))) - ex(x) >= 50 ? 0 : x)
  // How many binary places smaller than its inputs is the result of a last + or -, and did Excel keep it?
  function measure(excel) {
    const [a, b, x] = lastStep ?? [0, 0, 0]
    lastStep = null
    if (x === 0 || typeof excel !== 'number') return
    const places = ex(Math.max(Math.abs(a), Math.abs(b))) - ex(x)
    if (places < 30) return
    if (excel === 0) {
      leftovers.zeroed++
      leftovers.narrowestZeroed = Math.min(leftovers.narrowestZeroed, places)
    } else {
      leftovers.kept++
      leftovers.widestKept = Math.max(leftovers.widestKept, places)
    }
  }
  const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2)
  const cmp = (a, b) => {
    if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0
    if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0
    const x = rank(a),
      y = rank(b)
    if (x !== y) return x - y
    if (x === 0) return near(a, b, a - b)
    if (x === 1) {
      a = a.toLowerCase()
      b = b.toLowerCase()
    }
    return a < b ? -1 : a > b ? 1 : 0
  }
  const O = {
    '+': (a, b) => a + b,
    '-': (a, b) => a - b,
    '*': (a, b) => a * b,
    '/': (a, b) => (b === 0 ? DIV : a / b),
    '^': (a, b) => {
      if (a === 0 && b === 0) return NUM
      if (a === 0 && b < 0) return DIV
      if (a < 0 && opts.roots && !Number.isInteger(b)) {
        const k = Math.round(1 / b)
        if (k % 2 && Math.abs(1 / b - k) < 1e-12) return -Math.pow(-a, b)
      }
      const x = Math.pow(a, b)
      return Number.isFinite(x) ? x : NUM
    },
  }
  const scalarOp = (o, root) => {
    if (O[o]) {
      const g = O[o]
      const add = root && (o === '+' || o === '-')
      return (a, b) => {
        if (lotus) {
          if (typeof a === 'string') a = 0
          if (typeof b === 'string') b = 0
        }
        a = num(a)
        if (typeof a !== 'number') return a
        b = num(b)
        if (typeof b !== 'number') return b
        let x = g(a, b)
        if (add) {
          if (opts.leftovers) lastStep = [a, b, x]
          x = near(a, b, x)
        }
        return x
      }
    }
    if (o === '&')
      return (a, b) => {
        a = str(a)
        if (a instanceof Err) return a
        b = str(b)
        return b instanceof Err ? b : a + b
      }
    const t = {
      '=': (x) => x === 0,
      '<>': (x) => x !== 0,
      '<': (x) => x < 0,
      '>': (x) => x > 0,
      '<=': (x) => x <= 0,
      '>=': (x) => x >= 0,
    }[o]
    return (a, b) => (a instanceof Err ? a : b instanceof Err ? b : t(cmp(a, b)))
  }
  const lift = (f, vals) => {
    const a = vals.map(toArr), whole = vals.map(sizeOf)
    // An empty cell inside a range is empty, and only a cell outside it is #N/A. The result is as big as what is written.
    const R = Math.max(...whole.map((x) => x[0])),
      C = Math.max(...whole.map((x) => x[1]))
    if (R * C > 4e6) throw Error('too large for this experiment')
    const d = []
    for (let r = 0; r < R; r++)
      for (let c = 0; c < C; c++)
        d.push(
          f(
            ...a.map((x, i) => {
              const y = whole[i][0] === 1 ? 0 : r,
                z = whole[i][1] === 1 ? 0 : c
              return y >= whole[i][0] || z >= whole[i][1] ? NA : y < x.R && z < x.C ? x.d[y * x.C + z] : null
            }),
          ),
        )
    return R === 1 && C === 1 ? d[0] : new Arr(R, C, d)
  }
  // each value in a list of arguments. Text and TRUE/FALSE inside ranges are skipped, as Excel does
  const each = (args, f) => {
    for (const v of args) {
      if (v instanceof Rng) {
        const [r1, c1, r2, c2] = clip(v)
        for (let r = r1; r <= r2; r++)
          for (let c = c1; c <= c2; c++) {
            const x = get(v.s, r, c)
            if (typeof x === 'number') f(x)
            else if (x instanceof Err) return x
          }
      } else if (v instanceof Arr) {
        for (const x of v.d)
          if (typeof x === 'number') f(x)
          else if (x instanceof Err) return x
      } else {
        const x = num(v)
        if (typeof x !== 'number') return x
        f(x)
      }
    }
    return null
  }
  const wild = (p) => {
    let o = ''
    for (let i = 0; i < p.length; i++) {
      const c = p[i]
      if (c === '~' && i + 1 < p.length) o += p[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
      else o += c === '*' ? '[\\s\\S]*' : c === '?' ? '[\\s\\S]' : c.replace(/[.+^${}()|[\]\\]/g, '\\$&')
    }
    return new RegExp('^' + o + '$', 'i')
  }
  const crit = (q) => {
    if (q === null) q = 0
    if (q instanceof Err) return (v) => v === q
    if (typeof q === 'number')
      return (v) => (typeof v === 'number' ? near(v, q, v - q) === 0 : typeof v === 'string' && opts.textCrit && num(v) === q)
    if (typeof q !== 'string') return (v) => v === q
    const m = q.match(/^(<>|<=|>=|=|<|>)?([\s\S]*)$/)
    const o = m[1] ?? '=',
      t = m[2]
    const n = t.trim() === '' ? NaN : num(t)
    if (typeof n === 'number' && !Number.isNaN(n)) {
      const g = {
        '=': (v) => v === n,
        '<>': (v) => v !== n,
        '<': (v) => v < n,
        '>': (v) => v > n,
        '<=': (v) => v <= n,
        '>=': (v) => v >= n,
      }[o]
      return (v) => (typeof v === 'number' ? g(v) : o === '<>' ? true : o === '=' && typeof v === 'string' && num(v) === n)
    }
    if (t === '') return o === '=' && m[1] ? (v) => v === null : o === '<>' ? (v) => v !== null : (v) => v === null || v === ''
    if (o === '=' || o === '<>') {
      const re = wild(t)
      const eq = (v) => typeof v === 'string' && re.test(v)
      return o === '=' ? eq : (v) => !eq(v)
    }
    const l = t.toLowerCase()
    return (v) =>
      typeof v === 'string' &&
      { '<': v.toLowerCase() < l, '>': v.toLowerCase() > l, '<=': v.toLowerCase() <= l, '>=': v.toLowerCase() >= l }[o]
  }
  // SUMIFS and AVERAGEIFS need ranges of one shape. SUMIF and AVERAGEIF do not: they use the first corner.
  const sameShape = (g, pairs) => !(g instanceof Rng) || pairs.every(([x]) => !(x instanceof Rng) || (x.r2 - x.r1 === g.r2 - g.r1 && x.c2 - x.c1 === g.c2 - g.c1))
  const ifs = (sumR, pairs, r, c) => {
    if (sumR instanceof Err) return sumR
    const ps = []
    for (const [g, q] of pairs) {
      if (g instanceof Err) return g
      if (!(g instanceof Rng)) return VAL
      ps.push([g, crit(sv(q, r, c))])
    }
    const h = Math.min(ps[0][0].r2 - ps[0][0].r1, S[ps[0][0].s].R),
      W = Math.min(ps[0][0].c2 - ps[0][0].c1, S[ps[0][0].s].C)
    for (const [g] of ps) if (g.r2 - g.r1 !== ps[0][0].r2 - ps[0][0].r1 || g.c2 - g.c1 !== ps[0][0].c2 - ps[0][0].c1) return VAL
    let s = 0,
      k = 0
    for (let i = 0; i <= h; i++)
      for (let j = 0; j <= W; j++) {
        let ok = true
        for (const [g, f] of ps)
          if (!f(get(g.s, g.r1 + i, g.c1 + j))) {
            ok = false
            break
          }
        if (!ok) continue
        const x = get(sumR.s, sumR.r1 + i, sumR.c1 + j)
        if (x instanceof Err) return x
        if (typeof x === 'number') {
          s += x
          k++
        }
      }
    return [s, k]
  }
  const find = (x, list, mode) => {
    if (x instanceof Err) return x
    if (x === null) x = 0
    if (mode === 0) {
      if (typeof x === 'string' && /[*?~]/.test(x)) {
        const re = wild(x)
        for (let i = 0; i < list.length; i++) if (typeof list[i] === 'string' && re.test(list[i])) return i
        return NA
      }
      const k = rank(x)
      for (let i = 0; i < list.length; i++) {
        const y = list[i]
        if (y !== null && !(y instanceof Err) && rank(y) === k && cmp(y, x) === 0) return i
      }
      return NA
    }
    let best = -1
    const k = rank(x)
    if (mode > 0) {
      let lo = 0,
        hi = list.length - 1
      while (lo <= hi) {
        let mid = (lo + hi) >> 1,
          j = mid
        while (j <= hi && (list[j] === null || list[j] instanceof Err || rank(list[j]) !== k)) j++
        if (j > hi) {
          hi = mid - 1
          continue
        }
        if (cmp(list[j], x) <= 0) {
          best = j
          lo = j + 1
        } else hi = mid - 1
      }
    } else
      for (let i = 0; i < list.length; i++) {
        const y = list[i]
        if (y === null || y instanceof Err || rank(y) !== k) continue
        if (cmp(y, x) >= 0) best = i
        else break
      }
    return best < 0 ? NA : best
  }
  const line = (g) => {
    if (g instanceof Arr) return g.d
    const [r1, c1, r2, c2] = clip(g)
    const d = []
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) d.push(get(g.s, r, c))
    return d
  }
  const roundAt = (x, d, f) => {
    const p = Math.pow(10, Math.abs(d))
    const y = d >= 0 ? x * p : x / p
    const z = Math.sign(y) * f(Number(Math.abs(y).toPrecision(15)))
    return d >= 0 ? z / p : z * p
  }
  const ymd = (n) => {
    n = Math.floor(n)
    if (n < 0) return null
    if (n === 60) return [1900, 2]
    if (n === 0) return [1900, 1]
    const d = new Date(Date.UTC(1899, 11, n < 60 ? 31 : 30) + n * 864e5)
    return [d.getUTCFullYear(), d.getUTCMonth() + 1]
  }
  const rate = (n, p, pv, fv = 0, t = 0, g = 0.1) => {
    let x = g
    const F = (q) =>
      Math.abs(q) < 1e-12 ? pv + p * n + fv : pv * Math.pow(1 + q, n) + (p * (1 + q * t) * (Math.pow(1 + q, n) - 1)) / q + fv
    let x0 = x,
      f0 = F(x0),
      x1 = x * 1.1 + 1e-4,
      f1 = F(x1)
    for (let i = 0; i < 100; i++) {
      if (f1 === f0) break
      const x2 = x1 - (f1 * (x1 - x0)) / (f1 - f0)
      x0 = x1
      f0 = f1
      x1 = x2
      f1 = F(x1)
      if (Math.abs(x1 - x0) < 1e-15) break
    }
    return Number.isFinite(x1) && Math.abs(f1) < 1e-6 * Math.max(1, Math.abs(pv), Math.abs(fv)) ? x1 : NUM
  }
  const s1 = (f) => (a, r, c) => {
    const v = sv(a[0], r, c)
    return f(v)
  }
  const n1 = (f) => (a, r, c) => {
    const q = []
    for (const x of a) {
      const v = num(sv(x, r, c))
      if (typeof v !== 'number') return v
      q.push(v)
    }
    return f(...q)
  }
  const F = {
    SUM: (a) => {
      let s = 0
      return (
        each(a, (x) => {
          s += x
        }) ?? s
      )
    },
    AVERAGE: (a) => {
      let s = 0,
        k = 0
      return (
        each(a, (x) => {
          s += x
          k++
        }) ?? (k ? s / k : DIV)
      )
    },
    MAX: (a) => {
      let m = -Infinity
      return (
        each(a, (x) => {
          if (x > m) m = x
        }) ?? (m === -Infinity ? 0 : m)
      )
    },
    COUNT: (a) => {
      let k = 0
      // A value written straight into the formula counts if it can be read as a number. Inside a range, only numbers count.
      for (const v of a) {
        if (v instanceof Rng || v instanceof Arr) for (const x of toArr(v).d) k += typeof x === 'number' ? 1 : 0
        else if (v !== MISS && !(v instanceof Err) && typeof num(v) === 'number') k++
      }
      return k
    },
    COUNTA: (a) => {
      let k = 0
      for (const v of a) for (const x of toArr(v).d) if (x !== null) k++
      return k
    },
    YEAR: n1((x) => ymd(x)?.[0] ?? NUM),
    MONTH: n1((x) => ymd(x)?.[1] ?? NUM),
    ABS: n1(Math.abs),
    ROUND: n1((x, d) => roundAt(x, Math.trunc(d), Math.round)),
    ROUNDDOWN: n1((x, d) => roundAt(x, Math.trunc(d), Math.floor)),
    MROUND: n1((x, m) => (m === 0 ? 0 : x * m < 0 ? NUM : Math.round(Number((x / m).toPrecision(15))) * m)),
    RATE: n1(rate),
    TODAY: () => {
      T |= 2
      return w.today
    },
    NOT: s1((v) => {
      v = bool(v)
      return v instanceof Err ? v : !v
    }),
    EXACT: (a, r, c) => {
      const x = str(sv(a[0], r, c)),
        y = str(sv(a[1], r, c))
      return x instanceof Err ? x : y instanceof Err ? y : x === y
    },
    ROW: (a, r) => (a[0] instanceof Rng ? a[0].r1 + 1 : r + 1),
    COLUMN: (a, r, c) => (a[0] instanceof Rng ? a[0].c1 + 1 : c + 1),
    CONCATENATE: (a, r, c) => {
      let o = ''
      for (const x of a) {
        const v = str(sv(x, r, c))
        if (v instanceof Err) return v
        o += v
      }
      return o
    },
    LEFT: (a, r, c) => {
      const v = str(sv(a[0], r, c)),
        k = a.length > 1 ? num(sv(a[1], r, c)) : 1
      return v instanceof Err ? v : k instanceof Err ? k : k < 0 ? VAL : v.slice(0, k)
    },
    RIGHT: (a, r, c) => {
      const v = str(sv(a[0], r, c)),
        k = a.length > 1 ? num(sv(a[1], r, c)) : 1
      return v instanceof Err ? v : k instanceof Err ? k : k < 0 ? VAL : k === 0 ? '' : v.slice(-k)
    },
    MATCH: (a, r, c) => {
      if (a[1] instanceof Err) return a[1]
      const x = sv(a[0], r, c),
        m = a.length > 2 ? num(sv(a[2], r, c)) : 1
      if (m instanceof Err) return m
      const i = find(x, line(a[1]), Math.sign(m))
      return i instanceof Err ? i : i + 1
    },
    VLOOKUP: (a, r, c) => {
      const g = a[1]
      if (g instanceof Err) return g
      const x = sv(a[0], r, c)
      if (x instanceof Err) return x
      const k = num(sv(a[2], r, c))
      if (k instanceof Err) return k
      if (k < 1) return VAL
      if (k > g.c2 - g.c1 + 1) return REF
      const m = a.length > 3 ? bool(sv(a[3], r, c)) : true
      if (m instanceof Err) return m
      const i = find(x, line(new Rng(g.s, g.r1, g.c1, g.r2, g.c1)), m ? 1 : 0)
      return i instanceof Err ? i : (get(g.s, g.r1 + i, g.c1 + Math.trunc(k) - 1) ?? 0)
    },
    INDEX: (a, r, c) => {
      const g = a[0]
      if (g instanceof Err) return g
      let i = a.length > 1 ? num(sv(a[1], r, c)) : 0
      if (i instanceof Err) return i
      let j = a.length > 2 ? num(sv(a[2], r, c)) : null
      if (j instanceof Err) return j
      i = Math.trunc(i)
      if (!(g instanceof Rng)) {
        const A = toArr(g)
        if (j === null) {
          if (A.R === 1) {
            j = i
            i = 1
          } else j = A.C === 1 ? 1 : 0
        }
        j = Math.trunc(j)
        if (i < 0 || j < 0) return VAL
        if (i > A.R || j > A.C) return REF
        if (i && j) return A.d[(i - 1) * A.C + j - 1]
        const rows = i ? [i - 1] : Array.from({ length: A.R }, (_, k) => k),
          cols = j ? [j - 1] : Array.from({ length: A.C }, (_, k) => k)
        return new Arr(rows.length, cols.length, rows.flatMap((y) => cols.map((x) => A.d[y * A.C + x])))
      }
      const H = g.r2 - g.r1 + 1,
        W = g.c2 - g.c1 + 1
      if (j === null) {
        if (H === 1) {
          j = i
          i = 1
        } else j = W === 1 ? 1 : 0
      }
      j = Math.trunc(j)
      if (i < 0 || j < 0) return VAL
      if (i > H || j > W) return REF
      return new Rng(g.s, i ? g.r1 + i - 1 : g.r1, j ? g.c1 + j - 1 : g.c1, i ? g.r1 + i - 1 : g.r2, j ? g.c1 + j - 1 : g.c2)
    },
    OFFSET: (a, r, c) => {
      const g = a[0]
      if (!(g instanceof Rng)) return g instanceof Err ? g : VAL
      const q = []
      for (let k = 1; k < 5; k++) {
        if (k >= a.length || a[k] === MISS) {
          q.push(k < 3 ? 0 : null)
          continue
        }
        const x = num(sv(a[k], r, c))
        if (x instanceof Err) return x
        q.push(Math.trunc(x))
      }
      const r1 = g.r1 + q[0],
        c1 = g.c1 + q[1],
        h = q[2] ?? g.r2 - g.r1 + 1,
        W = q[3] ?? g.c2 - g.c1 + 1
      if (h === 0 || W === 0) return REF
      const r2 = r1 + h - Math.sign(h),
        c2 = c1 + W - Math.sign(W)
      if (Math.min(r1, r2, c1, c2) < 0 || Math.max(r1, r2) >= 1048576 || Math.max(c1, c2) >= 16384) return REF
      return new Rng(g.s, Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2))
    },
    SUMIF: (a, r, c) => {
      const g = a[0]
      if (g instanceof Err) return g
      let q = a.length > 2 && a[2] !== MISS ? a[2] : g
      if (q instanceof Err) return q
      const x = ifs(q, [[g, a[1]]], r, c)
      return x instanceof Err ? x : x[0]
    },
    AVERAGEIF: (a, r, c) => {
      const g = a[0]
      if (g instanceof Err) return g
      const x = ifs(a.length > 2 ? a[2] : g, [[g, a[1]]], r, c)
      return x instanceof Err ? x : x[1] ? x[0] / x[1] : DIV
    },
    SUMIFS: (a, r, c) => {
      const p = []
      for (let i = 1; i < a.length; i += 2) p.push([a[i], a[i + 1]])
      if (!sameShape(a[0], p)) return VAL
      const x = ifs(a[0], p, r, c)
      return x instanceof Err ? x : x[0]
    },
    AVERAGEIFS: (a, r, c) => {
      const p = []
      for (let i = 1; i < a.length; i += 2) p.push([a[i], a[i + 1]])
      if (!sameShape(a[0], p)) return VAL
      const x = ifs(a[0], p, r, c)
      return x instanceof Err ? x : x[1] ? x[0] / x[1] : DIV
    },
    SUMPRODUCT: (a) => {
      const A = a.map(toArr)
      let s = 0
      for (const x of a) if (x instanceof Err) return x
      const [rows, columns] = sizeOf(a[0])
      for (const x of a) if (sizeOf(x)[0] !== rows || sizeOf(x)[1] !== columns) return VAL
      const R = Math.max(...A.map((x) => x.R)),
        C = Math.max(...A.map((x) => x.C))
      for (let r = 0; r < R; r++)
        for (let c = 0; c < C; c++) {
          let p = 1
          for (const x of A) {
            const v = r < x.R && c < x.C ? x.d[r * x.C + c] : null
            if (v instanceof Err) return v
            p *= typeof v === 'number' ? v : 0
          }
          s += p
        }
      return s
    },
    TRANSPOSE: (a) => {
      if (a[0] instanceof Err) return a[0]
      const g = a[0],
        A = toArr(g)
      const R = g instanceof Rng ? g.r2 - g.r1 + 1 : A.R,
        C = g instanceof Rng ? g.c2 - g.c1 + 1 : A.C
      const d = []
      for (let c = 0; c < C; c++) for (let r = 0; r < R; r++) d.push((r < A.R && c < A.C ? A.d[r * A.C + c] : null) ?? 0)
      return new Arr(C, R, d)
    },
  }
  const NOT_OURS = Symbol('only Excel knows this answer')
  const readSaved = new Set()
  const answerTo = new Map()
  let opened = false // has the file been calculated once, with what it held when Excel saved it?
  /** Everything a formula names, and what is there now. More than it may have used, so a doubt ends in "missing" and never in a wrong number. */
  function whatItReads(id) {
    const found = [], [s, r, c] = where[id], before = [T, new Set(cyc)]
    let sure = true
    const look = (t) => {
      if (t === null || typeof t !== 'object') return
      if (Array.isArray(t)) return t.forEach(look)
      if (t.k === 'fn' && (t.name === 'OFFSET' || t.name === 'INDIRECT')) sure = false
      if (t.k === 'fn' && (t.name === 'TODAY' || t.name === 'NOW')) found.push(w.today)
      if (t.k === 'cell' || t.k === 'range' || t.k === 'cols' || t.k === 'rows' || t.k === 'name' || t.k === 'isect') {
        const g = comp(t, true)(s, r, c)
        return found.push(g instanceof Rng || g instanceof Arr ? toArr(g).d : [g])
      }
      for (const part of Object.values(t)) look(part)
    }
    try {
      look(tree[id])
    } catch (problem) {
      if (problem !== MISSING) throw problem
      return undefined
    } finally {
      // Looking is not using.
      T = before[0]
      cyc.clear()
      for (const x of before[1]) cyc.add(x)
    }
    // Where OFFSET points cannot be told from the text. Its answer holds until something changes, and here anything may have.
    return (sure ? '' : `${calculations}|`) + JSON.stringify(found, (k, v) => (v instanceof Err ? { error: v.code } : v))
  }
  let calculations = 0
  const LAZY = { IF: 1, ISERROR: 1, IFERROR: 1, ISNUMBER: 1 },
    ARRAYARGS = { SUMPRODUCT: 1 }
  const sheetOf = (nm, s) => (nm === undefined ? s : N[nm.toLowerCase()])
  function comp(t, arr, root) {
    switch (t.k) {
      case 'lit': {
        const v = t.v
        return () => v
      }
      case 'miss':
        return () => MISS
      case 'arr': {
        const A = new Arr(t.rows.length, t.rows[0].length, t.rows.flat())
        return () => A
      }
      case 'par':
        return comp(t.e, arr, false)
      case 'cell': {
        if (t.sheet !== undefined && N[t.sheet.toLowerCase()] === undefined) return () => REF
        const fs = t.sheet === undefined ? -1 : N[t.sheet.toLowerCase()],
          ra = t.r.abs,
          rn = t.r.n,
          ca = t.c.abs,
          cn = t.c.n
        return (s, r, c) => {
          const y = ra ? rn : r + rn,
            x = ca ? cn : c + cn
          return new Rng(fs < 0 ? s : fs, y, x, y, x)
        }
      }
      case 'cols':
      case 'rows': {
        const isC = t.k === 'cols'
        return (s, r, c) => {
          const q = sheetOf(t.sheet, s)
          if (q === undefined) return REF
          const b = isC ? c : r,
            a = t.a.abs ? t.a.n : b + t.a.n,
            z = t.b.abs ? t.b.n : b + t.b.n,
            lo = Math.min(a, z),
            hi = Math.max(a, z)
          return isC ? new Rng(q, 0, lo, 1048575, hi) : new Rng(q, lo, 0, hi, 16383)
        }
      }
      case 'range': {
        const a = comp(t.a, arr),
          b = comp(t.b, arr)
        return (s, r, c) => {
          const x = a(s, r, c),
            y = b(s, r, c)
          if (!(x instanceof Rng)) return x instanceof Err ? x : VAL
          if (!(y instanceof Rng)) return y instanceof Err ? y : VAL
          return new Rng(x.s, Math.min(x.r1, y.r1), Math.min(x.c1, y.c1), Math.max(x.r2, y.r2), Math.max(x.c2, y.c2))
        }
      }
      case 'isect': {
        const a = comp(t.a, arr),
          b = comp(t.b, arr)
        return (s, r, c) => {
          const x = a(s, r, c),
            y = b(s, r, c)
          if (!(x instanceof Rng) || !(y instanceof Rng)) return VAL
          const g = new Rng(x.s, Math.max(x.r1, y.r1), Math.max(x.c1, y.c1), Math.min(x.r2, y.r2), Math.min(x.c2, y.c2))
          return g.r1 > g.r2 || g.c1 > g.c2 ? NUL : g
        }
      }
      case 'name':
        return (s, r, c) => {
          const l = t.name.toLowerCase()
          const q = t.sheet !== undefined ? N[t.sheet.toLowerCase()] : s
          const n = names.get(q + '|' + l) ?? names.get('|' + l)
          if (!n) {
            unknown.set('name', (unknown.get('name') ?? 0) + 1)
            return NAME
          }
          n.f ??= comp(parse(n.text, 0, 0, true), true)
          return n.f(s, r, c)
        }
      case 'un': {
        const a = comp(t.a, arr)
        if (t.o === '+' || t.o === '@') return a
        const g = (v) => {
          v = num(v)
          return typeof v === 'number' ? 0 - v : v
        }
        return (s, r, c) => {
          const v = a(s, r, c)
          return arr && (v instanceof Arr || v instanceof Rng) ? lift(g, [v]) : g(sv(v, r, c))
        }
      }
      case 'pct': {
        const a = comp(t.a, arr)
        const g = (v) => {
          v = num(v)
          return typeof v === 'number' ? v / 100 : v
        }
        return (s, r, c) => {
          const v = a(s, r, c)
          return arr && (v instanceof Arr || v instanceof Rng) ? lift(g, [v]) : g(sv(v, r, c))
        }
      }
      case 'bin': {
        const a = comp(t.a, arr),
          b = comp(t.b, arr),
          g = scalarOp(t.o, root)
        if (!arr) return (s, r, c) => g(sv(a(s, r, c), r, c), sv(b(s, r, c), r, c))
        return (s, r, c) => {
          const x = a(s, r, c),
            y = b(s, r, c)
          return x instanceof Arr || x instanceof Rng || y instanceof Arr || y instanceof Rng ? lift(g, [x, y]) : g(x, y)
        }
      }
      case 'fn': {
        const nm = t.name
        // A wrong answer. For functions that answer true or false, 12345.678 would count as true.
        if (opts.breakFn === nm) return () => (nm === 'ISNUMBER' || nm === 'ISERROR' ? false : 12345.678)
        // Nobody can work these out, so the whole cell keeps Excel's saved answer (see compute).
        // That is the only place an answer is read. `poison` swaps it for a wrong one.
        if (nm.startsWith('_XLL.') || nm === 'CELL')
          return () => {
            T |= nm === 'CELL' ? 16 : 1
            throw NOT_OURS
          }
        const A = t.args.map((x) => comp(x, arr || ARRAYARGS[nm]))
        if (LAZY[nm]) {
          const isA = (v) => arr && (v instanceof Arr || (v instanceof Rng && (v.r1 !== v.r2 || v.c1 !== v.c2)))
          if (nm === 'IF')
            return (s, r, c) => {
              const q = A[0](s, r, c)
              if (isA(q)) {
                const y = A[1] ? A[1](s, r, c) : true,
                  z = A[2] ? A[2](s, r, c) : false
                return lift(
                  (k, m, n) => {
                    k = bool(k)
                    return k instanceof Err ? k : k ? m : n
                  },
                  [q, y, z],
                )
              }
              const k = bool(sv(q, r, c))
              if (k instanceof Err) return k
              const p = k ? A[1] : A[2]
              return p ? p(s, r, c) : k
            }
          if (nm === 'IFERROR')
            return (s, r, c) => {
              const v = A[0](s, r, c)
              if (isA(v)) return lift((x, y) => (x instanceof Err ? y : x), [v, A[1](s, r, c)])
              const x = sv(v, r, c)
              return x instanceof Err ? A[1](s, r, c) : x
            }
          const g = nm === 'ISERROR' ? (v) => v instanceof Err : (v) => typeof v === 'number'
          return (s, r, c) => {
            const v = A[0](s, r, c)
            return isA(v) ? lift(g, [v]) : g(sv(v, r, c))
          }
        }
        const f = F[nm]
        if (!f) {
          unknown.set(nm, (unknown.get(nm) ?? 0) + 1)
          return () => NAME
        }
        return (s, r, c) => {
          const q = new Array(A.length)
          for (let i = 0; i < A.length; i++) q[i] = A[i](s, r, c)
          return f(q, r, c)
        }
      }
      default:
        return () => VAL
    }
  }
  const cache = new Map()
  let formulas = 0
  for (let id = 1; id < n; id++)
    if (kind[id] === 1 || kind[id] === 2) {
      formulas++
      const t = tree[id],
        key = t
      let f = cache.get(key)
      if (!f) {
        const js = kind[id] + JSON.stringify(t, (k, v) => (v instanceof Err ? { error: v.code } : v))
        f = pats.get(js)
        if (!f) {
          f = comp(t, kind[id] === 2, true)
          pats.set(js, f)
        }
        cache.set(key, f)
      }
      fnc[id] = f
    }
  const recalc = (from = 'saved') => {
    st.fill(0)
    taint.fill(0)
    arrVal.clear()
    cyc.clear()
    maxDepth = 0
    // A loop goes on from where it was. 'now' keeps the results we have, so doing it again shows whether anything still moves.
    if (from !== 'now') for (let id = 1; id < n; id++) if (kind[id]) val[id] = from === 'saved' ? saved[id] : 0
    calculations++
    for (let id = 1; id < n; id++) if (kind[id] && st[id] === 0) compute(id)
    if (!opened) for (const id of answerTo.keys()) answerTo.set(id, whatItReads(id))
    opened = true
  }
  return {
    recalc,
    val,
    readSaved,
    saved,
    kind,
    tree,
    where,
    taint,
    cyc,
    leftovers,
    S,
    formulas,
    patterns: pats.size,
    unknown,
    n,
    get maxDepth() {
      return maxDepth
    },
    again() {
      recalc('now')
    },
  }
}
