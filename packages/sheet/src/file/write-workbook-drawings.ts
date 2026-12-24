import { besideName, isStyleRelation, styleChange } from '@office/draw'
import { bytesOfText, canonicalXml, mapElements, readXml, withAttributes, writeXml, type Element } from '@office/ooxml'
import { chartToWrite, isHidden, plotsOnlyVisible } from '../calculator/chart-cells.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { sameScalar } from './cell-values.ts'
import type { ChangedPackage } from './changed-package.ts'
import { refreshed, type Plotted } from './chart-caches.ts'
import { contentTypes } from './part-kinds.data.ts'
import type { View } from './places.ts'
import type { Opened } from './read-workbook.ts'
import type { Leaving } from './what-leaves.ts'
import { drawingMeaning, linkedIds, withRelations, writeDrawings, type DrawingLinks } from './write-drawings.ts'

export class WorkbookDrawings {
  readonly #now: WorkbookReader
  readonly #base: Opened
  readonly #leaving: Leaving
  readonly #own: boolean
  readonly #out: ChangedPackage
  readonly #charts = new Map<string, string>()
  readonly #owners = new Map<string, string>()
  readonly #chartsBefore: ReadonlyMap<string, Drawing>

  constructor(
    now: WorkbookReader,
    base: Opened,
    out: ChangedPackage,
    leaving: Leaving,
    own: boolean,
    charts: ReadonlyMap<string, Drawing>,
  ) {
    this.#now = now
    this.#base = base
    this.#leaving = leaving
    this.#own = own
    this.#out = out
    this.#chartsBefore = charts
  }
  write(now: View, before: View, part: string, known: boolean, old: string | undefined): string | undefined {
    const { file } = this.#base,
      out = this.#out,
      path = known ? file.one(part, 'drawing') : undefined,
      drawings = now.sheet.parts.drawings,
      was = new Map(before.sheet.parts.drawings.map((d) => [d.id, d]))
    const same =
      drawings.length === was.size &&
      drawings.every((d) => {
        const old = was.get(d.id)
        return (
          old !== undefined &&
          drawingMeaning(now, d) === drawingMeaning(before, old) &&
          (d.part === undefined || this.#charts.get(d.id) === undefined)
        )
      })
    const newChartTab = now.sheet.parts.chartTab === true && !known
    if (same && !newChartTab) return old
    if (drawings.length === 0 && !newChartTab) {
      out.keepRelations(part, (r) => !r.type.endsWith('/drawing'))
      return undefined
    }
    const to = path ?? out.freePath('xl/drawings/drawing#.xml'),
      text = writeDrawings(now, before, path === undefined ? undefined : file.text(path), {
        relate: (kind, target, external) => out.relate(to, kind, target, external),
        partFor: (d) => this.#charts.get(d.id) ?? d.part,
      })
    out.write(to, text, contentTypes.drawing)
    const used = new Set([...text.matchAll(/\sr:\w+="([^"]+)"/g)].map((m) => m[1]))
    out.keepRelations(to, (r) => used.has(r.id))
    return out.relate(part, 'drawing', to)
  }
  chooseCharts(): void {
    const out = this.#out,
      owners = this.#owners,
      all = this.#now.sheets.flatMap((s) => s.parts.drawings),
      before = new Map(this.#base.book.sheets.flatMap((s) => s.parts.drawings).map((d) => [d.id, d]))
    for (const d of all)
      if (this.#own && d.part !== undefined && before.get(d.id)?.part === d.part) owners.set(d.part, d.id)
    for (const d of all) {
      const part = this.#chartPart(d)
      if (part !== undefined && part !== d.part) this.#charts.set(d.id, part)
      if (d.kind === 'chart' && part !== undefined) this.#freshCaches(part)
      if (d.kind === 'picture' && !this.#own && d.part !== undefined) {
        const bytes = this.#now.keptPart(d.part)
        if (bytes !== undefined) out.put(d.part, bytes)
      }
    }
  }
  #chartPart(d: Drawing): string | undefined {
    if (d.kind !== 'chart') return d.part
    const owners = this.#owners,
      owner = d.part === undefined ? undefined : owners.get(d.part),
      own = d.part !== undefined && (owner === undefined || owner === d.id),
      pattern = d.chart?.startsWith('<cx:chartSpace') === true ? 'xl/charts/chartEx#.xml' : 'xl/charts/chart#.xml'
    const part = own
      ? d.part
      : d.part === undefined
        ? d.chart === undefined
          ? undefined
          : this.#out.freePath(pattern)
        : this.#out.copy(d.part, pattern)
    if (part !== undefined) owners.set(part, d.id)
    if (part !== undefined && d.chart !== undefined)
      this.#writeChart(part, d, d.part === undefined || !this.#own ? undefined : this.#chartsBefore.get(d.part))
    return part
  }
  #writeChart(part: string, drawing: Drawing, before: Drawing | undefined): void {
    const now = chartToWrite(this.#now, drawing, this.#leaving.cell),
      was = before === undefined ? undefined : chartToWrite(this.#base.book, before),
      out = this.#out
    if (now === undefined || now.text === was?.text) return
    const isNewer = (text: string): boolean => text.startsWith('<cx:chartSpace'),
      usual = isNewer(now.text) ? contentTypes.chartEx : contentTypes.chart,
      type = was !== undefined && isNewer(was.text) === isNewer(now.text) ? (out.contentType(part) ?? usual) : usual
    const links: DrawingLinks = {
      relate: (kind, target, external) => out.relate(part, kind, target, external),
      partFor: () => undefined,
    }
    if (now.overlay === undefined) out.put(part, bytesOfText(writeXml(withRelations(now.xml(), links))), type)
    else {
      const known = out.relations(part).find((r) => r.type.endsWith('/chartUserShapes'))?.target,
        to = known ?? out.freePath('xl/drawings/drawing#.xml')
      out.put(
        to,
        bytesOfText(
          writeXml(
            withRelations(now.overlay, {
              ...links,
              relate: (kind, target, external) => out.relate(to, kind, target, external),
            }),
          ),
        ),
        contentTypes.chartShapes,
      )
      const id = out.relate(part, 'chartUserShapes', to)
      out.put(
        part,
        bytesOfText(
          writeXml(
            withRelations(
              mapElements(now.xml(), (e) => (e.name === 'c:userShapes' ? withAttributes(e, { 'r:id': id }) : e)),
              links,
            ),
          ),
        ),
        type,
      )
    }
    const used = linkedIds(out.text(part) ?? '')
    out.keepRelations(part, (r) => used.has(r.id) || /\/(chartStyle|chartColorStyle|themeOverride)$/.test(r.type))
    this.#writeStyles(part, now.xml())
  }
  #writeStyles(part: string, chart: Element): void {
    const out = this.#out,
      held = out.relations(part).flatMap(({ id, type, target }) => {
        const bytes = isStyleRelation(type) ? out.bytes(target) : undefined
        return bytes === undefined ? [] : [{ relation: type, content: out.contentType(target) ?? '', bytes, id }]
      }),
      { gone, missing } = styleChange(chart, held)
    out.keepRelations(part, (r) => !gone.some((g) => g.id === r.id))
    for (const { relation, content, bytes } of missing) {
      const kind = besideName(relation),
        to = out.freePath(kind === 'chartStyle' ? 'xl/charts/style#.xml' : 'xl/charts/colors#.xml')
      out.put(to, bytes, content)
      out.relate(part, kind, to)
    }
  }
  #freshCaches(part: string): void {
    const raw = this.#out.text(part),
      text = raw === undefined ? undefined : canonicalXml(raw)
    if (text === undefined || !text.includes('Cache>')) return
    const tree = readXml(text),
      onlyVisible = plotsOnlyVisible(tree),
      next = refreshed(tree, {
        stale: (at) => this.#stale(at, onlyVisible),
        values: (at) =>
          this.#cellsIn(this.#now, at, true, onlyVisible).map((c) => (c === undefined ? null : shownValue(c))),
      })
    if (next !== tree) this.#out.write(part, writeXml(next))
  }
  #stale(at: Plotted, onlyVisible: boolean): boolean {
    if (this.#now.sheetNamed(at.sheet) === undefined) return false
    if (!this.#own) return true
    const now = this.#cellsIn(this.#now, at, true, onlyVisible),
      before = this.#cellsIn(this.#base.book, at, false, onlyVisible)
    return (
      now.length !== before.length ||
      now.some((c, i) => {
        const b = before[i]
        return !sameScalar(c === undefined ? null : shownValue(c), b === undefined ? null : shownValue(b))
      })
    )
  }
  #cellsIn(
    book: WorkbookReader,
    { box, sheet: name }: Plotted,
    leaving: boolean,
    onlyVisible: boolean,
  ): readonly (Cell | undefined)[] {
    const sheet = book.sheetNamed(name),
      chosen = onlyVisible && (box.fromRow < box.toRow || box.fromColumn < box.toColumn),
      found: (Cell | undefined)[] = []
    for (let row = box.fromRow; row <= box.toRow; row++)
      for (let column = box.fromColumn; column <= box.toColumn; column++) {
        const r = sheet?.rows.keyAt(row),
          c = sheet?.columns.keyAt(column),
          cell = r === undefined || c === undefined ? undefined : sheet?.cell(r, c)
        if (chosen && sheet !== undefined && isHidden(sheet, r, c)) continue
        found.push(
          cell === undefined || sheet === undefined || !leaving
            ? cell
            : this.#leaving.cell(sheet.id, row, column, cell),
        )
      }
    return found
  }
}
