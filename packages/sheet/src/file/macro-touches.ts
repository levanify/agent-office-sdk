import type { MacroProject } from './macro-project.ts'

export interface CodeTouch {
  readonly module: string
  readonly procedure: string | undefined
  readonly line: number
  readonly sheet: string | undefined
  readonly at: string
  readonly kind: 'cells' | 'name' | 'sheet'
}
export interface Procedure {
  readonly name: string
  readonly kind: 'Sub' | 'Function' | 'Property'
  readonly line: number
}
const procedureLine =
  /^\s*(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?(Sub|Function|Property)\s+(?:(?:Get|Let|Set)\s+)?([^\s(]+)/i
const addressed =
  /^\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?$|^\$?[A-Z]{1,3}:\$?[A-Z]{1,3}$|^\$?\d{1,7}:\$?\d{1,7}$/i
function withoutComment(line: string): string {
  if (/^\s*Rem\b/i.test(line)) return ''
  let quoted = false
  for (let i = 0; i < line.length; i++) {
    if (line[i] === '"') quoted = !quoted
    else if (line[i] === "'" && !quoted) return line.slice(0, i)
  }
  return line
}
export function proceduresIn(code: string): readonly Procedure[] {
  return code.split('\n').flatMap((text, i) => {
    const [, kind = '', name] = procedureLine.exec(withoutComment(text)) ?? []
    return name === undefined
      ? []
      : [{ name, line: i + 1, kind: /^sub$/i.test(kind) ? 'Sub' : /^function$/i.test(kind) ? 'Function' : 'Property' }]
  })
}
const letters = (column: number): string =>
  column <= 0 ? '' : letters(Math.floor((column - 1) / 26)) + String.fromCharCode(65 + ((column - 1) % 26))
const sheetSaid = /(?:Work)?Sheets\(\s*"((?:[^"]|"")*)"\s*\)/i

class ModuleReader {
  readonly #module: string
  readonly #sheetOf: (codeName: string) => string | undefined
  readonly #variables = new Map<string, string>()
  readonly #found: CodeTouch[] = []
  #with: (string | undefined)[] = []
  #procedure: string | undefined
  constructor(module: string, sheetOf: (codeName: string) => string | undefined) {
    this.#module = module
    this.#sheetOf = sheetOf
  }
  #sheetIn(words: string): string | undefined {
    const said = sheetSaid.exec(words)?.[1]?.replaceAll('""', '"')
    if (said !== undefined) return said
    const name = /(?<!\w)(\w+)\s*$/.exec(words)?.[1]
    return name === undefined ? undefined : (this.#variables.get(name.toLowerCase()) ?? this.#sheetOf(name))
  }
  readonly read = (code: string): readonly CodeTouch[] => {
    for (const [i, whole] of code.split('\n').entries()) this.#line(withoutComment(whole), i + 1)
    return this.#found
  }
  #line(text: string, line: number): void {
    const [, , procedure] = procedureLine.exec(text) ?? []
    if (procedure !== undefined) {
      this.#procedure = procedure
      this.#with = []
    }
    const set = /^\s*Set\s+(\w+)\s*=\s*(.+?)\s*$/i.exec(text)
    if (set?.[1] !== undefined && set[2] !== undefined && !/\.(?:Range|Cells)\(/i.test(set[2])) {
      const sheet = this.#sheetIn(set[2])
      if (sheet === undefined) this.#variables.delete(set[1].toLowerCase())
      else this.#variables.set(set[1].toLowerCase(), sheet)
    }
    const add = (kind: CodeTouch['kind'], sheet: string | undefined, at: string): void => {
      this.#found.push({ module: this.#module, procedure: this.#procedure, line, sheet, at, kind })
    }
    for (const m of text.matchAll(/(?:Work)?Sheets\(\s*"((?:[^"]|"")*)"\s*\)/gi))
      if (m[1] !== undefined) add('sheet', undefined, m[1].replaceAll('""', '"'))
    for (const m of text.matchAll(
      /((?:(?:Work)?Sheets\(\s*"(?:[^"]|"")*"\s*\)|\b\w+)?\s{0,99}\.)?\b(Range|Rows|Columns)\(\s*"((?:[^"]|"")*)"(?:\s*,\s*"((?:[^"]|"")*)")?\s*([),&]?)/gi,
    )) {
      const [, before, how = '', first = '', second, after] = m
      if (after === '&') continue
      this.#place(add, this.#on(before), how, second === undefined ? first : `${first}:${second}`)
    }
    for (const m of text.matchAll(
      /((?:(?:Work)?Sheets\(\s*"(?:[^"]|"")*"\s*\)|\b\w+)?\s{0,99}\.)?\bCells\(\s*(\d+)\s*,\s*(?:(\d+)|"([A-Z]{1,3})")\s*\)/gi,
    ))
      add('cells', this.#on(m[1]), `${m[4]?.toUpperCase() ?? letters(Number(m[3]))}${m[2]}`)
    for (const m of text.matchAll(/(?<![\w)\]])\[(\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)\]/gi))
      if (m[1] !== undefined) add('cells', this.#with.at(-1), m[1].replaceAll('$', '').toUpperCase())
    const opened = /^\s*With\s+(.+?)\s*$/i.exec(text)?.[1]
    if (opened !== undefined) this.#with.push(opened.startsWith('.') ? this.#with.at(-1) : this.#sheetIn(opened))
    else if (/^\s*End\s+With\b/i.test(text)) this.#with.pop()
  }
  #on(before: string | undefined): string | undefined {
    if (before === undefined) return this.#sheetOf(this.#module)
    const words = before.trim().slice(0, -1).trim()
    return words === '' ? this.#with.at(-1) : this.#sheetIn(words)
  }
  #place(
    add: (kind: CodeTouch['kind'], sheet: string | undefined, at: string) => void,
    sheet: string | undefined,
    how: string,
    said: string,
  ): void {
    for (const one of said.split(',').map((s) => s.trim())) {
      const [, on, rest = one] = /^'?(.*?)'?!(.+)$/.exec(one) ?? [],
        plain = rest.replaceAll('$', ''),
        lines = how.toLowerCase() !== 'range' && !plain.includes(':') ? `${plain}:${plain}` : plain
      if (addressed.test(lines)) add('cells', on ?? sheet, lines.toUpperCase())
      else if (/^[^\s!:]+$/.test(plain)) add('name', on ?? sheet, plain)
    }
  }
}
export const touchesOf = (
  { modules }: MacroProject,
  sheetOf: (codeName: string) => string | undefined,
): readonly CodeTouch[] => modules.flatMap(({ name, code }) => new ModuleReader(name, sheetOf).read(code))
