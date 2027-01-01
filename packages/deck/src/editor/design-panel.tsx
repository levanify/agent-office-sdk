import { Result } from 'effect'
import { readAs } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, usePart, useRead } from '@office/draw/editor'
import { designInfo, designLayouts } from '../model/design-layouts.ts'
import { PlaceholderEdit } from '../model/design-placeholders.ts'
import { isFoot } from '../model/inherit.ts'
import type { Open } from './panel-fields.tsx'
import { setDesignLayout } from './raw-edits.ts'

type Design = ReturnType<typeof designInfo>
type Slot = Design['placeholders'][number]
type Local = Design['slides'][number]['placeholders']
type Action = Parameters<typeof setDesignLayout>[0]
const actions = [
  { value: 'createLayout', says: 'Create layout' },
  { value: 'createMaster', says: 'Create master and layout' },
  { value: 'editLayout', says: 'Edit layout' },
  { value: 'editMaster', says: 'Edit master' },
  { value: 'bind', says: 'Apply layout to this slide' },
] as const
const added = ['title', 'body', 'obj', 'pic', 'chart', 'tbl', 'subTitle'] as const

function Placement({
  slot,
  add,
  save,
}: {
  readonly slot: Slot | undefined
  readonly add: (typeof added)[number] | undefined
  readonly save: (change: PlaceholderEdit) => void
}): ReactNode {
  const original = slot?.position ?? { x: 48, y: 120, width: 420, height: 160 }
  const [box, place] = useState({
    x: String(original.x),
    y: String(original.y),
    width: String(original.width),
    height: String(original.height),
  })
  const position = { x: Number(box.x), y: Number(box.y), width: Number(box.width), height: Number(box.height) }
  const parsed = readAs(PlaceholderEdit, add === undefined ? { id: slot?.id, position } : { add, position })
  const field = (key: keyof typeof box) => (
    <Entry
      kind="number"
      says={'Placeholder ' + key + ' (pt)'}
      value={box[key]}
      onChange={(value) => place({ ...box, [key]: value })}
    />
  )
  return (
    <>
      <div className="ao-pair">
        {field('x')}
        {field('y')}
      </div>
      <div className="ao-pair">
        {field('width')}
        {field('height')}
      </div>
      <Press
        says={add === undefined ? 'Save placeholder position' : 'Add placeholder'}
        look="main"
        off={Result.isFailure(parsed) || Object.values(box).some((value) => value.trim() === '')}
        onPress={() => {
          if (Result.isSuccess(parsed)) save(parsed.success)
        }}
      />
    </>
  )
}
function Slots({
  design,
  action,
  save,
  local,
}: {
  readonly design: Design
  readonly action: Action
  readonly save: (change: PlaceholderEdit) => void
  readonly local: Local
}): ReactNode {
  const slots = action === 'editMaster' ? design.master.placeholders : design.placeholders
  const [id, pick] = useState('')
  const [kind, select] = useState<(typeof added)[number]>('body')
  const [shape, assign] = useState('')
  const bind = action === 'bind'
  const available = bind ? slots.filter((s) => !isFoot(s.type)) : slots
  const slot = available.find((s) => String(s.id) === id) ?? available[0]
  const adding = !bind && (id === 'add' || slot === undefined)
  const candidates = local.filter((s) => !isFoot(s.type) && s.shape !== undefined)
  const selected = candidates.find((s) => s.shape === shape) ?? candidates[0]
  if (bind && (slot === undefined || selected === undefined)) return null
  return (
    <>
      <Chosen
        says="Layout placeholder"
        value={adding ? 'add' : String(slot?.id)}
        options={[
          ...available.map((s) => ({ value: String(s.id), says: s.type + ' · ' + s.id })),
          ...(bind ? [] : [{ value: 'add', says: 'New placeholder' }]),
        ]}
        onChoose={pick}
      />
      {bind ? (
        <>
          <Chosen
            says="Slide placeholder"
            value={selected?.shape ?? ''}
            options={candidates.map((s) => ({ value: s.shape ?? '', says: s.type + ' · ' + s.shape }))}
            onChoose={assign}
          />
          <Press
            look="main"
            says="Bind selected placeholder"
            onPress={() => {
              if (slot !== undefined && selected?.shape !== undefined) save({ shape: selected.shape, id: slot.id })
            }}
          />
        </>
      ) : (
        <>
          {adding ? (
            <Chosen
              says="Placeholder type"
              value={kind}
              options={added.map((value) => ({ value, says: value }))}
              onChoose={select}
            />
          ) : null}
          <Placement
            key={adding ? 'new' : JSON.stringify(slot)}
            slot={adding ? undefined : slot}
            add={adding ? kind : undefined}
            save={save}
          />
          {!adding && slot?.local === true && action === 'editLayout' ? (
            <Press says="Use master position" look="plain" onPress={() => save({ id: slot.id, position: null })} />
          ) : null}
        </>
      )}
    </>
  )
}
function Author({
  view,
  design,
  local,
  slide,
}: Open & { readonly design: Design; readonly local: Local; readonly slide: string }): ReactNode {
  const [name, rename] = useState('')
  const [action, choose] = useState<Action>('createLayout')
  const bind = action === 'bind'
  const create = action === 'createMaster' || action === 'createLayout'
  const save = (patch?: PlaceholderEdit): void => {
    const fields = bind ? { slide } : patch === undefined ? { name } : {}
    view.edit(
      [setDesignLayout(action, design.id, { ...fields, ...(patch === undefined ? {} : { placeholders: [patch] }) })],
      'Change slide design',
    )
  }
  const overrides = bind
    ? local.filter((s) => s.local).length
    : design.slides.reduce((n, item) => n + item.placeholders.filter((s) => s.local).length, 0)
  return (
    <>
      <Chosen says="Design action" value={action} options={actions} onChoose={choose} />
      <p role="status" aria-label="Layout overrides">
        {design.slides.length} slides use this layout. {overrides} local position overrides will stay in place.
      </p>
      {bind ? null : <Entry says="Design name" value={name} onChange={rename} />}
      <Press
        says={bind ? 'Apply layout' : create ? 'Create design' : 'Rename design'}
        look="plain"
        off={bind ? slide === '' : name.trim() === '' || name.trim().length > 100}
        onPress={() => save()}
      />
      {create ? null : <Slots key={action} action={action} design={design} save={save} local={local} />}
    </>
  )
}
export function DesignPanel({ view }: Open): ReactNode {
  const { slide, canEdit } = usePart(view.followers, 'state', () => view.look)
  const [open, setOpen] = useState(false)
  const [chosen, choose] = useState('')
  const result = useRead(view.host, ({ reader }) => {
    if (!open) return undefined
    const layouts = designLayouts(reader)
    const entry = reader.slides.find((s) => s.id === slide)
    const applied =
      entry === undefined ? undefined : layouts.find((s) => s.path === reader.related(entry.path, 'slideLayout'))
    const current = layouts.find((s) => String(s.id) === chosen) ?? applied ?? layouts[0]
    if (current === undefined) return undefined
    const design = designInfo(reader, current)
    const here = applied === current ? design : applied === undefined ? undefined : designInfo(reader, applied)
    return {
      design,
      local: here?.slides.find((s) => s.slide === slide)?.placeholders ?? [],
      options: layouts.map((l) => ({
        value: String(l.id),
        says: (l.masterName === '' ? 'Master ' + l.masterId : l.masterName) + ' / ' + l.name,
      })),
    }
  })
  if (!canEdit || !view.can('setDesignLayout')) return null
  if (!open) return <Press says="Edit slide designs" look="plain" onPress={() => setOpen(true)} />
  return (
    <Part title="Slide designs">
      {result === undefined ? (
        <p>This deck has no slide layouts.</p>
      ) : (
        <>
          <Chosen says="Source layout" value={String(result.design.id)} options={result.options} onChoose={choose} />
          <Author
            key={slide + ':' + result.design.id}
            view={view}
            design={result.design}
            local={result.local}
            slide={slide}
          />
        </>
      )}
      <Press says="Close designs" look="plain" onPress={() => setOpen(false)} />
    </Part>
  )
}
