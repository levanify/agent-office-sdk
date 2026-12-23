import { useState, type ReactNode } from 'react'
import type { PersonId } from '@office/core'
import { Entry, Press, Question, Tick, useRead } from '@office/draw/editor'
import { readSpot, writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { withSheet } from './command-edits.ts'
import { chosenCells } from './cells-entry.tsx'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { rangePolicy } from './raw-edits.ts'

type Member = { readonly id: PersonId; readonly name: string }
function addressOf(text: string) {
  const spot = readSpot(text)
  return spot?.whole === 'cells' && spot.sheet === undefined && spot.box !== undefined ? writeBox(spot.box) : undefined
}
export function RangeDialog({ view, members }: Open & { readonly members: readonly Member[] }): ReactNode {
  const edit = useEditAsOpened(view)
  const sheet = useRead(view.host, () => view.sheet)
  const rules = (sheet.parts.rangePolicies ?? []).flatMap(({ area, grants }) => {
    const box = boxIn(sheet, area)
    return box === undefined ? [] : [{ address: writeBox(box), grants }]
  })
  const [text, setText] = useState(() => chosenCells(view))
  const [search, setSearch] = useState('')
  const [selected, setSelected] = useState<readonly PersonId[]>()
  const address = addressOf(text)
  const rule = rules.find((item) => item.address === address)
  const active = selected ?? rule?.grants ?? []
  const picked = members.filter(({ id }) => active.includes(id)).map(({ id }) => id)
  const listed = members.filter(({ name }) => name.toLowerCase().includes(search.trim().toLowerCase()))
  const choose = (cells: string) => {
    setText(cells)
    setSelected(undefined)
  }
  const close = () => {
    view.openDialog(undefined)
  }
  const save = (remove: boolean) => {
    if (address === undefined) return
    const change = rangePolicy(withSheet(view, address), remove ? null : picked)
    close()
    edit([change], remove ? 'Remove range rule' : 'Save range rule')
  }
  return (
    <Question
      title={'Range access in ' + sheet.name}
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          {rule === undefined ? null : (
            <Press
              says="Remove range rule"
              look="danger"
              onPress={() => {
                save(true)
              }}
            />
          )}
          <Press
            says="Save range rule"
            look="main"
            off={address === undefined || picked.length > 100}
            onPress={() => {
              save(false)
            }}
          />
        </>
      }
    >
      <div className="ao-stack">
        {rules.length === 0 ? null : (
          <label className="ao-field">
            Existing rules
            <select
              className="ao-input"
              value={rule?.address ?? ''}
              onChange={(e) => {
                choose(e.currentTarget.value)
              }}
            >
              <option value="">New range</option>
              {rules.map(({ address: cells }) => (
                <option key={cells} value={cells}>
                  {cells}
                </option>
              ))}
            </select>
          </label>
        )}
        <Entry says="Restricted cells" value={text} onChange={choose} hint="B2:C20" />
        {address === undefined ? <p role="alert">Enter a cell or rectangle on this sheet.</p> : null}
        <p className="ao-quiet">
          Only selected members can edit these cells. They still need file access and permission under all overlapping
          rules and sheet locks.
        </p>
        {members.length > 8 ? <Entry says="Find a member" value={search} onChange={setSearch} /> : null}
        <div className="ao-protect-list">
          {listed.map(({ id, name }) => (
            <Tick
              key={id}
              says={members.some((m) => m.name === name && m.id !== id) ? name + ' (' + id + ')' : name}
              on={picked.includes(id)}
              onTurn={(yes) => {
                setSelected(yes ? [...picked, id] : picked.filter((p) => p !== id))
              }}
            />
          ))}
        </div>
        {picked.length === 0 ? (
          <p>No one can edit this range until the owner changes or removes this rule.</p>
        ) : (
          <p>{picked.length} of 100 members selected</p>
        )}
        {picked.length > 100 ? <p role="alert">Select at most 100 members.</p> : null}
        {active.length > picked.length ? <p>Former members will be removed when you save.</p> : null}
        <p className="ao-quiet">Remove all range rules before copying this workbook or exporting it to Excel.</p>
      </div>
    </Question>
  )
}
