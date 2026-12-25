import type { ReactNode } from 'react'
import { Menu } from '@office/draw/editor'
import type { Me } from '../connection/person-pages.ts'
import { Loads, Wrong } from '../controls/loads.tsx'
import { ToCopy } from '../controls/to-copy.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { useWork } from '../hooks/use-work.ts'
import { ThisOrganisation } from './settings-organisation.tsx'

export function SettingsScreen({ me }: { readonly me: Me }): ReactNode {
  return (
    <section className="ao-page" aria-label="Settings">
      <h1>Settings</h1>
      <Agents me={me} />
      {me.administrator ? (
        <>
          <Ownerless />
          <ThisOrganisation me={me} />
        </>
      ) : null}
    </section>
  )
}
function Agents({ me }: { readonly me: Me }): ReactNode {
  const { connecting } = useConnection()
  return (
    <section className="ao-part">
      <h2>Agents and apps</h2>
      <p>An agent works as you, and never sees more than you do. Only you share and delete for good.</p>
      {me.peopleFrom === 'host' ? (
        <p>The application that Office is part of connects them.</p>
      ) : (
        <Loads from={connecting} says="Getting the address" lines={2}>
          {({ address, page, key }) => (
            <>
              <p>
                {key === null
                  ? 'Give it this address. It then asks you by itself.'
                  : 'Give it this address, and this key as a bearer token.'}
              </p>
              <ToCopy says="the address" text={address} />
              {key === null ? null : <ToCopy says="the key" text={key} />}
              {page === null ? null : (
                <div className="ao-page-buttons">
                  <a className="ao-press" data-look="plain" href={page}>
                    See and disconnect your agents
                  </a>
                </div>
              )}
            </>
          )}
        </Loads>
      )}
    </section>
  )
}
function Ownerless(): ReactNode {
  const { ownerless, people, pages } = useConnection(),
    files = useStore(ownerless),
    known = useStore(people),
    work = useWork()
  if (files.state !== 'ready' || files.value.length === 0 || known.state !== 'ready') return null
  const all = known.value.people
  return (
    <section className="ao-part">
      <h2>Files without an owner</h2>
      <p>Their owner left. Give each one to somebody, who can then share it.</p>
      <Wrong failure={work.failure} />
      <ul className="ao-people">
        {files.value.map((file) => (
          <li key={file.id}>
            <span className="ao-who">
              <b>{file.title}</b>
            </span>
            <Menu
              says={`Give ${file.title} to somebody`}
              shown="Give to"
              items={all.map((person) => ({
                says: person.name,
                off: work.busy,
                onPress: () => {
                  work.run(async () => {
                    await pages.giveOwner(file.id, person.id)
                    await ownerless.refresh()
                  })
                },
              }))}
            />
          </li>
        ))}
      </ul>
    </section>
  )
}
