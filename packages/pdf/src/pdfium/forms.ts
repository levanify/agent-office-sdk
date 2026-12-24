import type { FillChange, FormField, Widget } from '../model/form-field.ts'
import type { Design } from '../model/widget-design.ts'
import type { Widgets } from './annotations.ts'
import type { Pdfium } from './engine.ts'
import type { Change } from './page-edits.ts'
import type { PdfPage } from './pages.ts'

const kinds: ReadonlyMap<number, FormField['kind']> = new Map<number, FormField['kind']>([
  [2, 'checkbox'],
  [3, 'radio'],
  [4, 'choice'],
  [5, 'choice'],
  [6, 'text'],
])
const created = Object.freeze({ text: 6, checkbox: 2, choice: 4 })
const readOnly = 1
const required = 2
const secret = 8192
const manyChoices = 2097152
const longest = 200
const mostOptions = 128
const printed = 4
const borderColour = 0
const helvetica = 4
const solid = 1

function withForm<T>(pdfium: Pdfium, handle: number, run: (form: number) => T): T {
  const { calls } = pdfium
  const info = calls.PDFiumExt_OpenFormFillInfo()
  const form = calls.PDFiumExt_InitFormFillEnvironment(handle, info)
  const result = run(form)
  calls.PDFiumExt_ExitFormFillEnvironment(form)
  calls.PDFiumExt_CloseFormFillInfo(info)
  return result
}

function exportOf(pdfium: Pdfium, form: number, annotation: number): string {
  const kind = kinds.get(pdfium.calls.FPDFAnnot_GetFormFieldType(form, annotation))
  if (kind !== 'checkbox' && kind !== 'radio') return ''
  return pdfium.wide((at, bytes) => pdfium.calls.EPDFAnnot_GetButtonExportValue(annotation, at, bytes))
}

function widgetOf(pdfium: Pdfium, annotation: number, page: number, sheet: PdfPage, tab: number): Widget {
  const { calls } = pdfium
  const [left = 0, top = 0, right = 0, bottom = 0] =
    pdfium.floats(4, (at) => calls.FPDFAnnot_GetRect(annotation, at)) ?? []
  return {
    id: calls.EPDFAnnot_GetObjectNumber(annotation) + ' 0 R',
    page: page + 1,
    pageId: sheet.id,
    left: Math.min(left, right),
    bottom: Math.min(bottom, top),
    right: Math.max(left, right),
    top: Math.max(bottom, top),
    tab,
  }
}

function fieldOf(
  pdfium: Pdfium,
  form: number,
  annotation: number,
  number: number,
  widget: Widget,
): FormField | undefined {
  const { calls } = pdfium
  const kind = kinds.get(calls.FPDFAnnot_GetFormFieldType(form, annotation))
  const flags = calls.FPDFAnnot_GetFormFieldFlags(form, annotation)
  const name = pdfium.wide((at, bytes) => calls.FPDFAnnot_GetFormFieldName(form, annotation, at, bytes))
  const value = pdfium.wide((at, bytes) => calls.FPDFAnnot_GetFormFieldValue(form, annotation, at, bytes))
  if (kind === undefined || name === '' || name.length > longest || value.length > longest) return undefined
  if ((flags & (kind === 'text' ? secret : kind === 'choice' ? manyChoices : 0)) !== 0) return undefined
  const options = Array.from(
    { length: kind === 'choice' ? Math.max(0, calls.FPDFAnnot_GetOptionCount(form, annotation)) : 0 },
    (_, i) => pdfium.wide((at, bytes) => calls.FPDFAnnot_GetOptionLabel(form, annotation, i, at, bytes)),
  )
  if (options.length > mostOptions || options.some((option) => option === '' || option.length > longest))
    return undefined
  return {
    fieldId: `f_${number}g0R`,
    name,
    kind,
    value: kind === 'checkbox' ? value !== '' && value !== 'Off' : value === 'Off' ? '' : value,
    maxLength: longest,
    widgets: [widget],
    options,
    readOnly: (flags & readOnly) !== 0,
    required: (flags & required) !== 0,
  }
}

function eachWidget(
  pdfium: Pdfium,
  handle: number,
  widgets: readonly Widgets[],
  run: (annotation: number, place: Widgets, tab: number) => void,
): void {
  const { calls } = pdfium
  let page = -1
  let tab = 0
  for (const place of widgets) {
    tab = place.page === page ? tab + 1 : 1
    page = place.page
    const annotation = calls.EPDFPage_GetAnnotRaw(handle, place.page, place.at)
    if (annotation === 0) continue
    run(annotation, place, tab)
    calls.FPDFPage_CloseAnnot(annotation)
  }
}

export function readFields(
  pdfium: Pdfium,
  handle: number,
  pages: readonly PdfPage[],
  widgets: readonly Widgets[],
): readonly FormField[] {
  if (widgets.length === 0) return []
  const { calls } = pdfium
  const fields = new Map<number, FormField>()
  withForm(pdfium, handle, (form) => {
    eachWidget(pdfium, handle, widgets, (annotation, { page }, tab) => {
      const sheet = pages[page]
      const number = calls.EPDFAnnot_GetFormFieldObjectNumber(form, annotation)
      if (number === 0 || sheet === undefined) return
      const on = exportOf(pdfium, form, annotation)
      const widget = { ...widgetOf(pdfium, annotation, page, sheet, tab), ...(on === '' ? {} : { on }) }
      const known = fields.get(number) ?? fieldOf(pdfium, form, annotation, number, widget)
      if (known === undefined) return
      const button = known.kind === 'radio' || known.kind === 'checkbox'
      fields.set(number, {
        ...known,
        widgets: known.widgets.some(({ id }) => id === widget.id) ? known.widgets : [...known.widgets, widget],
        options: button && on !== '' ? [...new Set([...known.options, on])] : known.options,
      })
    })
  })
  return [...fields.values()]
}

export function filled(pdfium: Pdfium, widgets: readonly Widgets[], { fieldId, after }: FillChange): Change {
  const { calls } = pdfium
  const number = Number(/^f_(\d+)g0R$/.exec(fieldId)?.[1])
  return (doc) =>
    withForm(pdfium, doc, (form) => {
      const results: boolean[] = []
      eachWidget(pdfium, doc, widgets, (annotation) => {
        if (calls.EPDFAnnot_GetFormFieldObjectNumber(form, annotation) !== number) return
        const on = exportOf(pdfium, form, annotation)
        const value = after === true ? on : after === false || (after === '' && on !== '') ? 'Off' : after
        results.push(
          pdfium.withText(value, (at) => calls.EPDFAnnot_SetFormFieldValue(form, annotation, at)) &&
            (on !== '' || calls.EPDFAnnot_GenerateFormFieldAP(annotation)),
        )
      })
      return results.length > 0 && results.every(Boolean)
    })
}

export function designed(pdfium: Pdfium, pages: readonly PdfPage[], design: Design): Change | undefined {
  const { calls } = pdfium
  const { kind, widgets, options } = design
  const [widget, ...more] = widgets
  if (kind === 'radio' || widget === undefined || more.length > 0 || design.before !== null) return undefined
  const index = pages.findIndex(({ id }) => id === widget.pageId)
  if (index < 0) return undefined
  return (doc) =>
    withForm(
      pdfium,
      doc,
      (form) =>
        pdfium.onPage(doc, index, (page) => {
          const annotation = pdfium.withText(design.name, (at) =>
            calls.EPDFPage_CreateFormField(page, form, created[kind], at),
          )
          if (annotation === 0) return false
          const { left, top, right, bottom } = widget
          const flags = calls.FPDFAnnot_GetFormFieldFlags(form, annotation)
          const worked =
            pdfium.withFloats([left, top, right, bottom], (at) => calls.FPDFAnnot_SetRect(annotation, at)) &&
            calls.FPDFAnnot_SetFlags(annotation, printed) &&
            calls.EPDFAnnot_SetMKColor(annotation, borderColour, 90, 90, 90) &&
            calls.EPDFAnnot_SetBorderStyle(annotation, solid, 1) &&
            calls.EPDFAnnot_SetDefaultAppearance(annotation, helvetica, 12, 0, 0, 0) &&
            (!design.required || calls.FPDFAnnot_SetFormFieldFlags(form, annotation, flags | required)) &&
            (options.length === 0 ||
              pdfium.withTexts(options, (at) =>
                calls.EPDFAnnot_SetFormFieldOptions(form, annotation, at, options.length),
              )) &&
            calls.EPDFAnnot_GenerateFormFieldAP(annotation)
          calls.FPDFPage_CloseAnnot(annotation)
          return worked
        }) ?? false,
    )
}

export function drawFields(pdfium: Pdfium, handle: number, page: number, draw: (form: number) => void): void {
  const { calls } = pdfium
  if (calls.FPDF_GetFormType(handle) === 0) return
  withForm(pdfium, handle, (form) => {
    calls.FPDF_SetFormFieldHighlightAlpha(form, 0)
    calls.FORM_OnAfterLoadPage(page, form)
    draw(form)
    calls.FORM_OnBeforeClosePage(page, form)
  })
}
