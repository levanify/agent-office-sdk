import { agentPanel } from './activity.ts'
import { nativeCharts, nativeType } from '../../model/native-chart.ts'
import { publication } from './publication.ts'
import { showSlides } from './slides.ts'
import { previews } from './plot.ts'
import { readAs, isRefusal } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import { asked, beginWith, type Asked, type NotDone } from '@office/draw/editor/effect'
import { Effect, Result, Schema } from 'effect'
import { readyOffice } from './office.ts'
import { openExcel, type ExcelRuntime } from '../../excel/excel.ts'
import type { Selection } from '../../model/selection.ts'

function tableOf(snapshot: Selection) {
  const table = document.createElement('table')
  table.createCaption().textContent = [snapshot.table?.name ?? snapshot.definedName, snapshot.address]
    .filter(Boolean)
    .join(' · ')
  for (const [r, row] of snapshot.rows.slice(0, 10).entries()) {
    const line = table.insertRow()
    for (const [c, cell] of row.slice(0, 6).entries()) {
      const target = line.insertCell()
      target.textContent = cell.text
      target.title = [cell.kind, cell.value, cell.formula, cell.format].join(' · ')
      target.dataset['hidden'] = String(snapshot.hiddenRows[r] === true || snapshot.hiddenColumns[c] === true)
    }
  }
  return table
}

const start = (lifetime: Lifetime) =>
  Effect.gen(function* () {
    const support = document.getElementById('support'),
      preview = document.getElementById('preview'),
      status = document.getElementById('status')
    const read = document.getElementById('read'),
      insert = document.getElementById('insert')
    if (
      !support ||
      !preview ||
      !status ||
      !(read instanceof HTMLButtonElement) ||
      !(insert instanceof HTMLButtonElement)
    )
      return
    const office = yield* readyOffice(lifetime)
    if (office && (yield* asked(() => office.onReady())).host === 'PowerPoint') {
      if (!lifetime.open) return
      yield* showSlides(office, lifetime)
      return
    }
    const excel = Schema.declare(
      (value): value is { readonly run: ExcelRuntime['run'] & NonNullable<ExcelRuntime['resume']> } =>
        typeof value === 'object' && value !== null && 'run' in value && typeof value.run === 'function',
    )
    const runtime = readAs(excel, 'Excel' in window ? window.Excel : undefined)
    const pane = yield* asked(() =>
      openExcel(
        office,
        Result.isSuccess(runtime)
          ? {
              run: (perform) => runtime.success.run(perform),
              resume: (context, remove) => runtime.success.run(context, remove),
            }
          : undefined,
      ),
    )
    if (!lifetime.open) return
    if (isRefusal(pane)) {
      support.textContent = pane.message
      return
    }
    support.textContent = ['Excel', pane.platform, 'ExcelApi 1.2', pane.writable ? 'Local' : 'Read only'].join(' · ')
    read.disabled = false
    const whole = document.createElement('button')
    whole.textContent = 'Read whole table'
    if (pane.canReadTable) read.after(whole)
    const name = document.createElement('input'),
      named = document.createElement('button')
    name.setAttribute('aria-label', 'Workbook name')
    name.placeholder = 'Workbook name on this sheet'
    named.textContent = 'Read named range'
    if (pane.canReadName) preview.before(name, named)
    const busy = (active: boolean) => {
      read.disabled = whole.disabled = name.disabled = named.disabled = active
    }
    const plot = previews(lifetime, pane),
      parent = document.querySelector('main')
    if (!parent) return
    lifetime.until(() => parent.replaceChildren('Reopen the add-in to review a new selection.'))
    agentPanel(lifetime, parent, pane.agent)
    const publish = publication(lifetime, parent)
    const native = document.createElement('select')
    native.setAttribute('aria-label', 'Worksheet chart type')
    for (const [type, choice] of Object.entries(nativeCharts)) native.add(new Option(choice.title, type))
    const reason = document.createElement('p')
    reason.setAttribute('aria-live', 'polite')
    insert.before(native, reason)
    let reviewed: Selection | undefined
    const check = () => {
      const type = nativeType(native.value)
      if (type !== undefined) insert.textContent = 'Insert ' + nativeCharts[type].title + ' chart'
      const failure = reviewed && pane.checkInsert(reviewed, native.value)
      reason.textContent = failure?.message ?? ''
      reason.hidden = !failure
      insert.disabled = !reviewed || failure !== undefined
    }
    check()
    lifetime.listen<HTMLElementEventMap, 'change'>(native, 'change', check)
    const review = (load: typeof pane.read) =>
      Effect.gen(function* () {
        reviewed = undefined
        busy(true)
        check()
        plot()
        publish()
        preview.replaceChildren()
        status.textContent = 'Reading worksheet…'
        const result = yield* asked(load)
        if (!lifetime.open) return
        busy(false)
        if (isRefusal(result)) {
          status.textContent = result.message
          return
        }
        plot(result)
        publish(result)
        const summary = document.createElement('details'),
          heading = document.createElement('summary')
        heading.textContent = 'Field hints · first row as headers'
        summary.append(heading)
        for (const [index, field] of result.fields.slice(0, 50).entries()) {
          const line = document.createElement('p')
          const label = field.heading ?? 'Column ' + String(index + 1) + ' needs a unique header'
          line.textContent = [
            label,
            field.unit,
            field.possibleKey ? 'possible key' : '',
            field.formulas > 0 ? String(field.formulas) + ' formulas' : '',
            result.hiddenColumns[index] ? 'hidden' : '',
          ]
            .filter(Boolean)
            .join(' · ')
          summary.append(line)
        }
        if (result.fields.length > 50) summary.append('Showing the first 50 fields.')
        preview.replaceChildren(tableOf(result), summary)
        status.textContent =
          result.rows.length +
          ' rows × ' +
          result.hiddenColumns.length +
          ' columns. Preview up to 10 × 6. Shaded cells are hidden in Excel.'
        reviewed = result
        check()
      })
    const create = Effect.gen(function* () {
      const type = nativeType(native.value)
      if (!reviewed || type === undefined) return
      const result = reviewed
      reviewed = undefined
      busy(true)
      check()
      status.textContent = 'Checking selection…'
      const chart = yield* asked(() => pane.insert(result, type))
      if (!lifetime.open) return
      status.textContent = isRefusal(chart) ? chart.message : 'Inserted ' + chart.name + ' in this worksheet.'
      busy(false)
    })
    const run = (work: Asked<void>) => {
      beginWith(work, () => undefined, report)
    }
    lifetime.listen<HTMLElementEventMap, 'click'>(read, 'click', () => {
      run(review(pane.read))
    })
    lifetime.listen<HTMLElementEventMap, 'click'>(whole, 'click', () => {
      run(review(pane.readTable))
    })
    lifetime.listen<HTMLElementEventMap, 'click'>(named, 'click', () => {
      run(review(() => pane.readName(name.value)))
    })
    lifetime.listen<HTMLElementEventMap, 'click'>(insert, 'click', () => {
      run(create)
    })
  })

function report({ cause }: NotDone) {
  const support = document.getElementById('support')
  if (support)
    support.textContent =
      cause instanceof TypeError
        ? 'The Office API is unavailable. Reopen the pane.'
        : 'Check the worksheet and reopen the pane.'
}

function open() {
  const lifetime = new Lifetime()
  lifetime.listen<WindowEventMap, 'pagehide'>(window, 'pagehide', lifetime.close)
  beginWith(start(lifetime), () => undefined, report)
}

open()
