import type { ReactNode } from 'react'
import { Press, usePart, useRead } from '@office/draw/editor'
import { deletePicture } from './command-edits.ts'
import { Amount, Empty, Part, Writing, type Open } from './panel-fields.tsx'
import { pictureFacts } from './pictures-on-page.ts'
import { cropPicture, setPosition } from './raw-edits.ts'

const edges = [['left', 'Left'], ['right', 'Right'], ['top', 'Top'], ['bottom', 'Bottom']] as const
export function PicturePanel({ view }: Open): ReactNode {
  const { picture, canEdit } = usePart(view.followers, 'state', () => view.look), facts = useRead(view.host, ({ reader }) => (picture === undefined ? undefined : pictureFacts(reader, picture)))
  if (picture === undefined || facts === undefined) return <Empty>Click a picture first</Empty>
  const off = !canEdit, still = off || facts.locked, set = (how: Readonly<Record<string, unknown>>, says: string): void => { view.edit([setPosition([picture], how)], says) }
  return <>
    <Part title="Size"><div className="ao-pair"><Amount says="Width" value={facts.width} unit="pt" off={still} least={1} most={1584} onDone={(width) => { set({ width }, 'Size of a picture') }} /><Amount says="Height" value={facts.height} unit="pt" off={still} least={1} most={1584} onDone={(height) => { set({ height }, 'Size of a picture') }} /></div>{facts.locked ? <p className="ao-quiet">Its size is locked in the file</p> : <p className="ao-quiet">It keeps its proportions. Drag a side to change only that</p>}
      {facts.turns ? <div className="ao-sides"><Press says="Turn left" look="plain" off={off} onPress={() => { set({ rotation: facts.rotation - 90 }, 'Turn a picture') }} /><Press says="Turn right" look="plain" off={off} onPress={() => { set({ rotation: facts.rotation + 90 }, 'Turn a picture') }} /><Press says="Mirror" look="plain" off={off} onPress={() => { set({ flipH: !facts.mirrored }, 'Mirror a picture') }} /></div> : null}</Part>
    {facts.picture ? <Part title="Cut off, in percent"><div className="ao-pair">{edges.map(([name, says]) => <Amount key={name} says={says} value={Math.round(facts.crop[name] * 1000) / 10} unit="%" off={off} least={0} most={95} onDone={(n) => { view.edit([cropPicture(picture, { [name]: n / 100 })], 'Crop a picture') }} />)}</div></Part> : null}
    <Part title="What it shows"><p className="ao-quiet">For people who cannot see it</p><Writing key={facts.description} says="Description" button="Save" initialText={facts.description} off={off} onSave={(description) => view.edit([setPosition([picture], { description })], 'Describe a picture')} /></Part>
    {canEdit ? <div className="ao-panel-part"><div className="ao-sides">{facts.picture ? <Press says="Replace" look="plain" onPress={() => { view.openDialog('picture') }} /> : null}<Press says="Caption" look="plain" onPress={() => { view.openDialog('caption') }} /><Press says="Delete" look="danger" onPress={() => { deletePicture(view, picture) }} /></div></div> : null}
  </>
}
