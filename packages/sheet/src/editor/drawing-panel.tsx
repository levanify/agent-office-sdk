import type { ReactNode } from 'react'
import { Amount, ChartPanel, Chosen, Empty, Part, Press, usePart, useRead, WritingBox } from '@office/draw/editor'
import { ChartCells } from './chart-cells.tsx'
import { isStill, type Open } from './panel-fields.tsx'
import { oneCell } from './states/choosing.ts'
import { addPicture, placeOnSheet } from './raw-edits.ts'

function uploadPicture({ view }: Open, file: File, label: string, replace: string | undefined): void {
  const begun = view.begun, target = replace === undefined ? { at: view.addressOf(oneCell(view.state.choice.active).picks[0]) } : { replace }
  const description = replace === undefined ? '' : view.drawings.chosen?.drawing.about ?? ''
  const report = (): void => { view.say('Could not upload this picture. Check the connection and try again') }
  view.host.sendFile({ name: file.name, size: file.size, bytes: async () => new Uint8Array(await file.arrayBuffer()) }).then((upload) => { view.edit([addPicture(target, upload, description)], label, begun) }, report)
}
export function PictureFile({ view, off, replace }: Open & { readonly off: boolean; readonly replace?: string }): ReactNode {
  const label = replace === undefined ? 'Add picture' : 'Replace picture'
  return <label className="ao-press ao-choose-file" data-look="plain" data-off={off ? 'yes' : undefined}>{label}<input type="file" accept="image/png,image/jpeg,image/gif,image/bmp" disabled={off} onChange={(event) => {
    const [file] = event.currentTarget.files ?? []
    event.currentTarget.value = ''
    if (file !== undefined) uploadPicture({ view }, file, label, replace)
  }} /></label>
}
const follows = [{ value: 'both', says: 'It moves and grows with them' }, { value: 'place', says: 'It moves with them' }, { value: 'nothing', says: 'It stays where it is' }] as const
function PlacePart({ view, off }: Open & { readonly off: boolean }): ReactNode {
  const chosen = useRead(view.host, () => view.drawings.chosen)
  if (chosen === undefined) return null
  const { drawing: { id, name, about, anchor }, frame } = chosen, set = (to: Readonly<Record<string, unknown>>, says: string): void => { view.edit([placeOnSheet(id, to)], says) }
  return <Part title="Place">
    <div className="ao-pair"><Amount says="Width" unit="pt" value={frame.width} off={off} least={1} most={5_000} onDone={(width) => { set({ width }, 'Resize a drawing') }} /><Amount says="Height" unit="pt" value={frame.height} off={off} least={1} most={5_000} onDone={(height) => { set({ height }, 'Resize a drawing') }} /></div>
    <Chosen says="When rows and columns change" value={anchor.follows} options={follows} off={off} onChoose={(to) => { set({ follows: to }, 'How a drawing follows the cells') }} />
    <label className="ao-field">What it shows, for people who cannot see it</label><WritingBox key={id} says={`Describe ${name}`} button="Save" initialText={about ?? ''} off={off} onSave={(description, was) => isStill(view, 'Describe a drawing', was, about) && view.edit([placeOnSheet(id, { description })], 'Describe a drawing')} />
    {chosen.drawing.kind === 'picture' ? <PictureFile view={view} off={off} replace={id} /> : null}
    <div className="ao-sides"><Press says="Delete" look="plain" off={off} onPress={() => { view.drawings.remove() }} /></div>
  </Part>
}
export function DrawingPanel({ view }: Open): ReactNode {
  const chart = usePart(view.followers, 'state', () => view.drawings.chosen?.drawing.id), off = !usePart(view.followers, 'state', () => view.canEdit), { facts, theme } = useRead(view.host, () => ({ facts: view.drawings.facts, theme: view.drawings.theme }))
  if (chart === undefined) return <Empty>Click a chart or a picture to change it</Empty>
  return <>{facts === undefined ? null : <ChartPanel facts={facts} chart={chart} off={off} theme={theme} send={(edits, says) => view.edit(edits, says)} numbers={<ChartCells key={chart} view={view} facts={facts} chart={chart} off={off} />} />}<PlacePart key={`${chart} place`} view={view} off={off} /></>
}
