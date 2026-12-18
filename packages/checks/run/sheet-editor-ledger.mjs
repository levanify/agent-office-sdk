export const random = (seed) => { let now = seed; const next = () => { now = (now * 48271) % 2147483647; return now / 2147483647 }; return { below: (n) => Math.floor(next() * n), pick: (list) => list[Math.floor(next() * list.length)] } }
export const letter = (column) => String.fromCharCode(64 + column)
export const at = (column, row) => `${letter(column)}${row}`
const move = (formula, down, right) => formula.replace(/([A-Z])(\d+)/g, (_, c, r) => `${letter(c.charCodeAt(0) - 64 + right)}${Number(r) + down}`)
export class Ledger {
  cells = new Map()
  column = 1
  row = 1
  reach = undefined
  tab = undefined
  within = undefined
  back = []
  forth = []
  written(typed) { const t = typed.trim(); return t === '' ? undefined : t.startsWith('=') ? { formula: t.toUpperCase() } : Number.isFinite(Number(t)) ? { number: Number(t) } : { text: typed } }
  change(edits) {
    const before = edits.map(([where]) => [where, this.cells.get(where)])
    for (const [where, value] of edits) if (value === undefined) this.cells.delete(where); else this.cells.set(where, value)
    this.back.push(before); this.forth = []
  }
  turn(from, to) {
    const last = from.pop(); if (last === undefined) return
    to.push(last.map(([where]) => [where, this.cells.get(where)]))
    for (const [where, value] of last) if (value === undefined) this.cells.delete(where); else this.cells.set(where, value)
  }
  undo() { this.turn(this.back, this.forth) }
  redo() { this.turn(this.forth, this.back) }
  go(column, row) { this.column = Math.max(1, column); this.row = Math.max(1, row); this.reach = undefined; this.within = undefined }
  pick(column, row) { this.go(column, row); this.tab = undefined }
  type(typed, key) { this.change([[at(this.column, this.row), this.written(typed)]]); this.leave(key) }
  leave(key) {
    const { c1, c2, r1, r2 } = this.box()
    if (!key.startsWith('Arrow') && (c1 !== c2 || r1 !== r2)) {
      const wide = c2 - c1 + 1, high = r2 - r1 + 1, size = wide * high, across = key === 'Tab', now = across ? (this.row - r1) * wide + this.column - c1 : (this.column - c1) * high + this.row - r1, next = (now + (key === 'Shift+Enter' ? -1 : 1) + size) % size
      this.within ??= { c1, c2, r1, r2 }
      if (across) { this.row = r1 + Math.floor(next / wide); this.column = c1 + next % wide } else { this.column = c1 + Math.floor(next / high); this.row = r1 + next % high }
      return
    }
    if (key === 'Tab') { this.tab ??= this.column; this.go(this.column + 1, this.row) } else if (key === 'Enter') { const column = this.tab ?? this.column; this.tab = undefined; this.go(column, this.row + 1) } else if (key === 'Shift+Enter') { const column = this.tab ?? this.column; this.tab = undefined; this.go(column, this.row - 1) } else this.arrow(key)
  }
  arrow(key) { const [right, down] = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] }[key]; this.pick(this.column + right, this.row + down) }
  box() { if (this.within !== undefined) return this.within; const to = this.reach ?? this; return { c1: Math.min(this.column, to.column), c2: Math.max(this.column, to.column), r1: Math.min(this.row, to.row), r2: Math.max(this.row, to.row) } }
  inBox() { const { c1, c2, r1, r2 } = this.box(), list = []; for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) list.push([c, r]); return list }
  delete() { this.change(this.inBox().map(([c, r]) => [at(c, r), undefined])) }
  paste(copied) {
    this.within = undefined
    this.change(copied.map(([right, down, value]) => [at(this.column + right, this.row + down), value?.formula === undefined ? value : { formula: move(value.formula, this.row - value.row, this.column - value.column) }]))
    const right = Math.max(...copied.map(([r]) => r)), down = Math.max(...copied.map(([, d]) => d)); this.reach = { column: this.column + right, row: this.row + down }
  }
  around({ column, row, right, down }) { const list = []; for (let d = 0; d <= down; d++) for (let r = 0; r <= right; r++) list.push([r, d, this.cells.get(at(column + r, row + d))]); return list }
  copy() { const { c1, r1 } = this.box(); return this.inBox().map(([c, r]) => { const value = this.cells.get(at(c, r)); return [c - c1, r - r1, value === undefined ? undefined : { ...value, row: r1, column: c1 }] }) }
  typed(where) { const value = this.cells.get(where); return value === undefined ? '' : value.formula ?? String(value.number ?? value.text) }
  result(where) {
    const value = this.cells.get(where)
    if (value?.formula === undefined) return value?.number ?? value?.text ?? 0
    const [, a, b] = /^=([A-Z]\d+)\+([A-Z]\d+)$/.exec(value.formula), parts = [a, b].map((x) => this.result(x))
    return parts.some((p) => typeof p === 'string') ? '#VALUE!' : parts[0] + parts[1]
  }
  shown(where) { return this.cells.has(where) ? String(this.result(where)) : '' }
}
