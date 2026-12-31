import { agentPanel } from './activity.ts'
import { base64 } from '@office/draw'
import { readAs, isRefusal } from '@office/core'
import type { Lifetime } from '@office/draw/editor'
import { Result, Schema } from 'effect'
import type { OfficeRuntime } from '../../model/office.ts'
import { openPowerPoint, type PowerPointRuntime } from '../../powerpoint/presentation.ts'

export async function showSlides(office: OfficeRuntime, life: Lifetime) {
  const main = document.querySelector('main')
  if (!main) return
  const title = document.createElement('h1'),
    support = document.createElement('p')
  document.title = 'Agent Office · Slide shapes'
  title.textContent = 'Slide shapes'
  main.replaceChildren(title, support)
  const host = Schema.declare(
    (value): value is PowerPointRuntime =>
      typeof value === 'object' && value !== null && 'run' in value && typeof value.run === 'function',
  )
  const runtime = readAs(host, 'PowerPoint' in window ? window.PowerPoint : undefined)
  const pane = await openPowerPoint(office, Result.isSuccess(runtime) ? runtime.success : undefined)
  if (!life.open) return
  if (isRefusal(pane)) {
    support.textContent = pane.message
    return
  }
  support.textContent =
    'PowerPoint · ' + pane.platform + (pane.supportsBindings ? ' · Image bindings' : ' · Inspection only')
  const inspect = document.createElement('button'),
    result = document.createElement('p')
  inspect.textContent = 'Inspect selection'
  result.setAttribute('role', 'status')
  main.append(inspect, result)
  life.until(() => main.replaceChildren('Reopen the add-in to inspect a slide.'))
  const report = (error: unknown) => {
    if (life.open)
      result.textContent =
        error instanceof TypeError
          ? 'Check Office support for this presentation.'
          : 'Check the selected shape and file.'
  }
  let last: Awaited<ReturnType<typeof pane.inspect>> | undefined
  const bind = document.createElement('button'),
    refresh = document.createElement('button')
  const name = document.createElement('input'),
    file = document.createElement('input')
  const controls = (busy: boolean) => {
    inspect.disabled = name.disabled = file.disabled = busy
    const valid = last && !isRefusal(last) && last.shapes.length === 1 && last.shapes[0]?.type === 'GeometricShape'
    bind.disabled = busy || !valid || !pane.editChoices.includes('powerpoint.repair')
    refresh.disabled = busy || !valid || !pane.editChoices.includes('powerpoint.refresh')
  }
  controls(false)
  const review = async () => {
    last = undefined
    result.textContent = 'Inspecting selection…'
    controls(true)
    last = await pane.inspect()
    if (!life.open) return
    controls(false)
    result.textContent = isRefusal(last)
      ? last.message
      : 'Slide ' +
        last.slide +
        ' · ' +
        last.shapes.map((item) => item.name + ' (' + item.id + ', ' + item.type + ')').join(', ')
  }
  life.listen<HTMLElementEventMap, 'click'>(inspect, 'click', () => {
    void review().catch(report)
  })
  agentPanel(life, main, pane.agent)
  if (!pane.supportsBindings) return
  const description = document.createElement('p')
  description.textContent =
    'Select and inspect one geometric shape. Give it a new binding name or use its existing name to replace the fill with a local PNG. This creates a static image.'
  name.placeholder = 'Binding name'
  name.setAttribute('aria-label', 'Binding name')
  file.type = 'file'
  file.accept = 'image/png'
  file.setAttribute('aria-label', 'Local PNG')
  bind.textContent = 'Bind inspected shape'
  refresh.textContent = 'Replace image fill'
  main.append(description, name, bind, file, refresh)
  const change = async (create: boolean) => {
    const snapshot = last,
      id = name.value.trim(),
      shape = snapshot && !isRefusal(snapshot) ? snapshot.shapes[0] : undefined
    if (!snapshot || isRefusal(snapshot) || snapshot.shapes.length !== 1 || !shape)
      return 'Inspect one selected shape first.'
    if (create) {
      const link = await pane.bind(snapshot, id)
      return isRefusal(link) ? link.message : 'Bound ' + shape.name + ' to ' + link.binding
    }
    const png = file.files?.[0]
    if (!png || png.size > 3000000 || png.type !== 'image/png') return 'Choose a PNG up to 3 MB.'
    const bytes = new Uint8Array(await png.arrayBuffer())
    if (!life.open) return ''
    const link = await pane.refresh({ slide: snapshot.slide, shape: shape.id, binding: id }, base64(bytes))
    return isRefusal(link) ? link.message : 'Updated ' + shape.name
  }
  for (const button of [bind, refresh]) {
    const update = async () => {
      controls(true)
      result.textContent = button === bind ? 'Binding the selected shape…' : 'Replacing the image fill…'
      try {
        const message = await change(button === bind)
        if (life.open) result.textContent = message
      } finally {
        if (life.open) controls(false)
      }
    }
    life.listen<HTMLElementEventMap, 'click'>(button, 'click', () => {
      void update().catch(report)
    })
  }
}
