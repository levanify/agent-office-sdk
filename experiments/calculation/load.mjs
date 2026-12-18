// Throwaway: reads an xlsx into plain arrays. No libraries.
import fs from 'node:fs'
import zlib from 'node:zlib'
export function unzip(path) {
  const b = fs.readFileSync(path)
  let e = b.length - 22
  while (b.readUInt32LE(e) !== 0x06054b50) e--
  const n = b.readUInt16LE(e + 10)
  let p = b.readUInt32LE(e + 16)
  const out = new Map()
  for (let i = 0; i < n; i++) {
    const m = b.readUInt16LE(p + 10),
      cs = b.readUInt32LE(p + 20),
      nl = b.readUInt16LE(p + 28),
      xl = b.readUInt16LE(p + 30),
      cl = b.readUInt16LE(p + 32),
      lo = b.readUInt32LE(p + 42)
    const name = b.toString('utf8', p + 46, p + 46 + nl)
    const s = lo + 30 + b.readUInt16LE(lo + 26) + b.readUInt16LE(lo + 28)
    out.set(name, () => {
      const d = b.subarray(s, s + cs)
      return (m ? zlib.inflateRawSync(d) : d).toString('utf8')
    })
    p += 46 + nl + xl + cl
  }
  return out
}
const ENT = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }
export const dec = (s) =>
  s.indexOf('&') < 0
    ? s
    : s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (_, x) =>
        x[0] === '#' ? String.fromCodePoint(x[1] === 'x' ? parseInt(x.slice(2), 16) : +x.slice(1)) : (ENT[x] ?? _),
      )
const unX = (s) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)))
export const attr = (s, k) => {
  const m = s.match(new RegExp('(?:^|\\s)' + k + '="([^"]*)"'))
  return m ? dec(m[1]) : undefined
}
export const colNum = (s) => {
  let n = 0
  for (let i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64
  return n - 1
}
export class Err {
  constructor(c) {
    this.code = c
  }
}
export const ERR = Object.fromEntries(
  ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!'].map((c) => [
    c,
    new Err(c),
  ]),
)
export function load(path) {
  const z = unzip(path),
    wb = z.get('xl/workbook.xml')(),
    rels = z.get('xl/_rels/workbook.xml.rels')()
  const target = {}
  for (const m of rels.matchAll(/<Relationship\s([^>]*)>/g))
    target[attr(m[1], 'Id')] = attr(m[1], 'Target').replace(/^\/xl\//, '')
  const sst = []
  if (z.has('xl/sharedStrings.xml'))
    for (const m of z
      .get('xl/sharedStrings.xml')()
      .matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)) {
      const x = (m[1] ?? '').replace(/<rPh[\s\S]*?<\/rPh>/g, '')
      let t = ''
      for (const k of x.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)) t += k[1]
      sst.push(unX(dec(t)))
    }
  const val = (t, v) =>
    v === undefined
      ? null
      : t === 's'
        ? sst[+v]
        : t === 'str'
          ? unX(dec(v))
          : t === 'b'
            ? v === '1'
            : t === 'e'
              ? (ERR[dec(v)] ?? new Err(dec(v)))
              : Number(v)
  const sheets = []
  for (const m of wb.matchAll(/<sheet\s([^>]*)>/g)) {
    const file = 'xl/' + target[attr(m[1], 'r:id')]
    const sh = { name: attr(m[1], 'name'), state: attr(m[1], 'state') ?? 'visible', cells: [], extra: [] }
    sheets.push(sh)
    if (!/worksheets\//.test(file)) {
      sh.chart = true
      continue
    }
    const x = z.get(file)()
    sh.lotus = /transitionEvaluation="1"/.test(x.slice(0, 4000))
    for (const c of x.matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      if (c[4] === undefined) continue
      const t = attr(c[3], 't')
      const f = c[4].match(/<f([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/)
      let v = c[4].match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/)?.[1]
      const o = {
        r: +c[2] - 1,
        c: colNum(c[1]),
        v: t === 'inlineStr' ? dec([...c[4].matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((k) => k[1]).join('')) : val(t, v),
      }
      if (f)
        o.f = {
          text: f[2] ? dec(f[2]) : '',
          t: attr(f[1], 't'),
          ref: attr(f[1], 'ref'),
          si: attr(f[1], 'si'),
          ca: attr(f[1], 'ca'),
        }
      if (f || o.v !== null) sh.cells.push(o)
    }
    for (const k of x.matchAll(/<(?:formula|formula1|formula2)>([\s\S]*?)<\/(?:formula|formula1|formula2)>/g))
      sh.extra.push(dec(k[1]))
  }
  const names = []
  for (const m of wb.matchAll(/<definedName\s([^>]*?)>([\s\S]*?)<\/definedName>/g))
    names.push({ name: attr(m[1], 'name'), local: attr(m[1], 'localSheetId'), text: dec(m[2]) })
  const ext = []
  for (const k of [...z.keys()]
    .filter((k) => /^xl\/externalLinks\/externalLink\d+\.xml$/.test(k))
    .sort((a, b) => a.match(/\d+/)[0] - b.match(/\d+/)[0])) {
    const x = z.get(k)()
    const sn = [...x.matchAll(/<sheetName val="([^"]*)"/g)].map((m) => dec(m[1]))
    const data = sn.map(() => new Map())
    for (const s of x.matchAll(/<sheetData sheetId="(\d+)"[^>]*>([\s\S]*?)<\/sheetData>/g))
      for (const c of s[2].matchAll(/<cell r="([A-Z]+\d+)"([^>]*)>\s*<v>([\s\S]*?)<\/v>/g))
        data[+s[1]].set(c[1], val(attr(c[2], 't'), c[3]))
    ext.push({ sheets: sn, data })
  }
  const calc = wb.match(/<calcPr([^>]*)>/)?.[1] ?? ''
  const core = z.get('docProps/core.xml')?.() ?? ''
  return {
    sheets,
    names,
    ext,
    calc,
    // When the file was last saved. The date for TODAY() comes from here, never from a saved answer.
    savedAt: /<dcterms:modified[^>]*>([^<]+)/.exec(z.has('docProps/core.xml') ? z.get('docProps/core.xml')() : '')?.[1],
    date1904: /date1904="(1|true)"/.test(wb),
    modified: core.match(/<dcterms:modified[^>]*>([^<]*)/)?.[1],
  }
}
