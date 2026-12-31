import { Effect } from 'effect'
import { useState, type ReactNode, type SubmitEvent } from 'react'
import { Icon, Menu, type IconName } from '@office/draw/editor'
import type { Me } from '../connection/person-pages.ts'
import type { Screen } from '../connection/office.ts'
import { AskName } from '../controls/ask-name.tsx'
import { Face } from '../controls/face.tsx'
import { Loads, Wrong } from '../controls/loads.tsx'
import { FolderBranch, type DropItems } from '../files/folder-tree.tsx'
import { useMoving } from '../files/use-files.ts'
import { useConnection, useOffice, useOfficeView } from '../hooks/use-office.ts'
import { usePart, useStore } from '../hooks/use-store.ts'
import { useWork } from '../hooks/use-work.ts'

export function SearchBox(): ReactNode {
  const office = useOffice(),
    [query, setQuery] = useState('')
  const submit = (event: SubmitEvent<HTMLFormElement>): void => {
    event.preventDefault()
    if (query.trim() !== '') office.show({ at: 'search', query: query.trim() })
  }
  return (
    <form className="ao-search" role="search" onSubmit={submit}>
      <Icon name="search" />
      <input
        type="search"
        aria-label="Search everything"
        placeholder="Search everything"
        value={query}
        onChange={(event) => {
          setQuery(event.currentTarget.value)
        }}
      />
    </form>
  )
}
function Place({ says, icon, to }: { readonly says: string; readonly icon: IconName; readonly to: Screen }): ReactNode {
  const office = useOffice(),
    { screen } = useOfficeView(),
    here = screen.at === to.at
  return (
    <button
      type="button"
      className="ao-place-link"
      aria-current={here ? 'page' : undefined}
      onClick={() => {
        office.show(to)
      }}
    >
      <Icon name={icon} />
      {says}
    </button>
  )
}
function WhereYouWork({ me: { organisation } }: { readonly me: Me }): ReactNode {
  const { places, workIn } = useConnection(),
    office = useOffice(),
    known = useStore(places),
    work = useWork(),
    others = known.state === 'ready' ? known.value.filter(({ id }) => id !== organisation.id) : []
  if (others.length === 0) return <p className="ao-organisation">{organisation.name}</p>
  return (
    <>
      <div className="ao-organisation">
        <Menu
          says="Work somewhere else"
          shown={organisation.name}
          items={others.map(({ id, name, kind }) => ({
            says: kind === 'shared' ? `${name}, shared with you` : name,
            off: work.busy,
            onPress: () => {
              work.run(
                Effect.map(workIn(id), () => {
                  office.show({ at: 'files' })
                }),
              )
            },
          }))}
        />
      </div>
      <Wrong failure={work.failure} />
    </>
  )
}
export function Rail({ me, ownApp }: { readonly me: Me; readonly ownApp: boolean }): ReactNode {
  const { library, pages, signOut } = useConnection(),
    office = useOffice(),
    { screen } = useOfficeView(),
    move = useMoving(),
    work = useWork(),
    [making, setMaking] = useState(false)
  const current = screen.at === 'files' ? screen.folder : screen.at === 'file' ? screen.id : undefined
  const onPath = usePart(library.known, (all) => {
    let at = current === undefined ? undefined : all.get(current)?.parent,
      path = ''
    while (at !== undefined) {
      path = `${path} ${at}`
      at = all.get(at)?.parent
    }
    return path
  }).split(' ')
  const drop: DropItems = (ids, into, workspace) => {
    const all = ids.flatMap((id) => library.entry(id) ?? []),
      [first] = all,
      from = first === undefined ? undefined : library.workspaceOf(first.id)
    if (from !== undefined) work.run(move(all, into, from, workspace))
  }
  return (
    <aside className="ao-rail" aria-label="Files">
      {ownApp ? <WhereYouWork me={me} /> : null}
      <SearchBox />
      <nav className="ao-rail-tree" aria-label="Workspaces and folders">
        <Wrong failure={work.failure} />
        <Loads from={library.workspaces} says="Getting the workspaces" lines={3}>
          {(spaces) => (
            <ul className="ao-tree">
              {spaces.map((space) => (
                <FolderBranch key={space.id} entry={space} workspace={space.id} onPath={onPath} onDropItems={drop} />
              ))}
            </ul>
          )}
        </Loads>
        {ownApp ? (
          <button
            type="button"
            className="ao-place-link ao-add-place"
            onClick={() => {
              setMaking(true)
            }}
          >
            <Icon name="plus" />
            New workspace
          </button>
        ) : null}
      </nav>
      <nav className="ao-rail-foot" aria-label="More">
        <Place says="Shared with me" icon="people" to={{ at: 'shared' }} />
        <Place says="Bin" icon="bin" to={{ at: 'bin' }} />
        <Place says="Settings" icon="settings" to={{ at: 'settings' }} />
        {ownApp ? (
          <Menu
            says={`${me.person.name}, your account`}
            shown={
              <>
                <Face name={me.person.name} colour={me.person.colour} />
                <span className="ao-me">{me.person.name}</span>
              </>
            }
            items={[
              {
                says: 'Settings',
                icon: 'settings',
                onPress: () => {
                  office.show({ at: 'settings' })
                },
              },
              {
                says: 'Sign out',
                lineAbove: true,
                onPress: () => {
                  work.run(signOut)
                },
              },
            ]}
          />
        ) : null}
      </nav>
      {making ? (
        <AskName
          title="New workspace"
          label="Name"
          initialName=""
          go="Create"
          most={100}
          onName={(name) =>
            Effect.flatMap(pages.makeWorkspace(name), (id) =>
              Effect.map(library.refresh, () => {
                office.show({ at: 'files', folder: id })
              }),
            )
          }
          onLeave={() => {
            setMaking(false)
          }}
        >
          <p className="ao-hint">
            A place for files that several people work on. Only you can open it until you share it.
          </p>
        </AskName>
      ) : null}
    </aside>
  )
}
