import { child, element, elementsOf, textOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'

export type MathStyle = 'inline' | 'display'
export type Atom =
  | { readonly kind: 'run'; readonly text: string }
  | { readonly kind: 'fraction'; readonly numerator: Formula; readonly denominator: Formula }
  | { readonly kind: 'root'; readonly degree: Formula | undefined; readonly argument: Formula }
  | {
      readonly kind: 'script'
      readonly base: Formula
      readonly lower: Formula | undefined
      readonly upper: Formula | undefined
    }
export type Formula = readonly Atom[]
const valid = (s: string) => s.length <= 2000 && s.trim().length > 0 && !/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(s)
const reserved = /[\\{}[\]^_]/u
export function parseFormula(source: string): Formula | undefined {
  if (!valid(source)) return
  const chars = Array.from(source)
  let position = 0
  function take(value: string) {
    if (
      !chars
        .slice(position, position + value.length)
        .join('')
        .startsWith(value)
    )
      return false
    position += value.length
    return true
  }
  function row(depth: number, close: string): Formula | undefined {
    if (depth > 16) return
    const start = position
    const group = () => (take('{') ? row(depth + 1, '}') : undefined)
    const parts: Atom[] = []
    while (position < chars.length && chars[position] !== close) {
      let base: Formula
      let grouped = false
      if (take('\\frac')) {
        const numerator = group(),
          denominator = group()
        if (!numerator || !denominator) return
        base = [{ kind: 'fraction', numerator, denominator }]
      } else if (take('\\sqrt')) {
        const indexed = take('[')
        const degree = indexed ? row(depth + 1, ']') : undefined
        const argument = group()
        if ((indexed && !degree) || !argument) return
        base = [{ kind: 'root', degree, argument }]
      } else if (chars[position] === '{') {
        const arg = group()
        if (!arg) return
        base = arg
        grouped = true
      } else {
        const sign = chars[position]
        if (sign === undefined || reserved.test(sign)) return
        position++
        base = [{ kind: 'run', text: sign }]
      }
      let lower: Formula | undefined, upper: Formula | undefined
      while (chars[position] === '_' || chars[position] === '^') {
        const sub = take('_')
        if (!sub) position++
        const value = group()
        if (!value || (sub ? lower : upper)) return
        if (sub) lower = value
        else upper = value
      }
      if (lower || upper) {
        if (base.some((a) => a.kind === 'run' && a.text.trim() === '')) return
        parts.push({ kind: 'script', base, lower, upper })
      } else {
        if (grouped) return
        const last = parts.at(-1),
          one = base[0]
        if (last?.kind === 'run' && one?.kind === 'run')
          parts[parts.length - 1] = { kind: 'run', text: last.text + one.text }
        else parts.push(...base)
      }
    }
    if (chars.slice(start, position).join('').trim() === '' || (close !== '' && !take(close))) return
    return parts
  }
  return row(0, '')
}

function encoded(value: Atom): Element {
  const group = (name: string, row: Formula) => element(name, {}, row.map(encoded))
  switch (value.kind) {
    case 'run':
      return element('m:r', {}, [
        element('m:t', /^\s|\s$/u.test(value.text) ? { 'xml:space': 'preserve' } : {}, [value.text]),
      ])
    case 'fraction':
      return element('m:f', {}, [group('m:num', value.numerator), group('m:den', value.denominator)])
    case 'root':
      return element('m:rad', {}, [
        ...(value.degree ? [] : [element('m:radPr', {}, [element('m:degHide', { 'm:val': '1' })])]),
        group('m:deg', value.degree ?? []),
        group('m:e', value.argument),
      ])
    case 'script':
      return element(value.lower ? (value.upper ? 'm:sSubSup' : 'm:sSub') : 'm:sSup', {}, [
        group('m:e', value.base),
        ...(value.lower ? [group('m:sub', value.lower)] : []),
        ...(value.upper ? [group('m:sup', value.upper)] : []),
      ])
  }
}
export function equationNode(formula: Formula, style: MathStyle): Element {
  const math = element('m:oMath', {}, formula.map(encoded))
  return style === 'inline' ? math : element('m:oMathPara', {}, [math])
}

export function equationOf(node: Element, hidden: (run: Element) => boolean) {
  const display = node.name === 'm:oMathPara'
  const mathStyle: MathStyle = display ? 'display' : 'inline'
  const math = display ? child(node, 'm:oMath') : node
  if (math?.name !== 'm:oMath' || (display && elementsOf(node).length !== 1)) return
  let count = 0
  function serial(group: Element | undefined, depth: number): string | undefined {
    if (!group || depth > 34) return
    let out = ''
    for (const item of elementsOf(group)) {
      if (++count > 2000) return
      const kids = elementsOf(item)
      const read = (name: string) => serial(child(item, name), depth + 1)
      if (item.name === 'm:r') {
        const text = child(item, 'm:t')
        if (
          !text ||
          hidden(item) ||
          kids.some((k) => !['w:rPr', 'm:rPr', 'm:t'].includes(k.name)) ||
          kids.filter((k) => k.name === 'm:t').length !== 1 ||
          elementsOf(text).length > 0
        )
          return
        const value = textOf(text)
        if (reserved.test(value)) return
        out += value
      } else if (item.name === 'm:f' && kids.length === 2) {
        const num = read('m:num'),
          den = read('m:den')
        if (num === undefined || den === undefined) return
        out += '\\frac{' + num + '}{' + den + '}'
      } else if (item.name === 'm:rad') {
        const props = child(item, 'm:radPr')
        const hide = child(props, 'm:degHide')?.attributes['m:val']
        if (
          kids.length !== (props ? 3 : 2) ||
          (props && (elementsOf(props).length !== 1 || !['1', '0', 'true', 'false'].includes(hide ?? '')))
        )
          return
        const degree = read('m:deg'),
          argument = read('m:e')
        if (argument === undefined || degree === undefined || (degree === '') !== (hide === '1' || hide === 'true'))
          return
        out += '\\sqrt' + (degree !== '' ? '[' + degree + ']' : '') + '{' + argument + '}'
      } else if (['m:sSup', 'm:sSub', 'm:sSubSup'].includes(item.name)) {
        const base = read('m:e'),
          lower = read('m:sub'),
          upper = read('m:sup')
        if (
          base === undefined ||
          (lower === undefined && upper === undefined) ||
          item.name !== (lower !== undefined ? (upper !== undefined ? 'm:sSubSup' : 'm:sSub') : 'm:sSup') ||
          kids.length !== (lower !== undefined && upper !== undefined ? 3 : 2)
        )
          return
        out +=
          (Array.from(base).length === 1 ? base : '{' + base + '}') +
          (lower !== undefined ? '_{' + lower + '}' : '') +
          (upper !== undefined ? '^{' + upper + '}' : '')
      } else return
      if (out.length > 2000) return
    }
    return out
  }
  const expression = serial(math, 0)
  if (expression === undefined) return
  const formula = parseFormula(expression)
  return formula ? { expression, formula, mathStyle } : undefined
}
export function equationsIn(doc: DocReader, paragraph: Element) {
  const found = doc
    .inline(paragraph)
    .pieces.filter(
      (p) =>
        p.deleted === undefined &&
        p.kind === 'object' &&
        p.node.name.startsWith('m:') &&
        paragraph.children.includes(p.node),
    )
  return found.flatMap(({ from, node }, i) => {
    const inspected = equationOf(node, (run) => doc.formatting.run(run, paragraph).hidden)
    return inspected
      ? [{ node, index: i + 1, offset: from, expression: inspected.expression, mathStyle: inspected.mathStyle }]
      : []
  })
}

export const structuredEquation = (node: Element, hidden: (run: Element) => boolean) => {
  const value = equationOf(node, hidden)
  return value?.formula.some((a) => a.kind !== 'run') ? value : undefined
}
